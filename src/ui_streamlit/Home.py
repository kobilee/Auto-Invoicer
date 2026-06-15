import os
import sys
import tempfile

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))

import streamlit as st

import src.backend.constants as c
from src.backend.invoices import InvoiceProcessor
from src.backend.statements import StatementProcessor
from src.config.config import load_settings
from src.email.factory import get_email_sender
from src.ui_streamlit.state import get_repos, reset_processing_state

st.set_page_config(page_title="Auto-Invoicer", page_icon=":receipt:")
st.title("Auto-Invoicer")

client_repo, settings_repo, history_repo = get_repos()

if "stage" not in st.session_state:
    reset_processing_state(st.session_state)


def build_processor(doc_type, config):
    email_sender = get_email_sender(config)
    if doc_type == "invoice":
        return InvoiceProcessor(config, client_repo, email_sender, history_repo)
    return StatementProcessor(config, client_repo, email_sender, history_repo)


def row_label(item):
    return item.get(c.STATEMENT_KEY, item.get(c.INVOICE_KEY, ""))


def upload_stage():
    doc_type = st.radio("Document type", ["invoice", "statement"], horizontal=True)
    uploaded_files = st.file_uploader("Upload PDF(s)", type=["pdf"], accept_multiple_files=True)

    if st.button("Process Documents", disabled=not uploaded_files):
        config = load_settings(settings_repo, doc_type)
        processor = build_processor(doc_type, config)
        processor.load_client_data()

        input_dir = tempfile.mkdtemp()
        temp_dir = tempfile.mkdtemp()

        for uploaded_file in uploaded_files:
            file_path = os.path.join(input_dir, uploaded_file.name)
            with open(file_path, "wb") as f:
                f.write(uploaded_file.getbuffer())

            result = processor.pdf(file_path, temp_dir)
            if result == "Error":
                st.error(
                    "Failed to process one or more PDFs. The expected text could not be "
                    "found - check the document type and the PDF anchor strings in Settings."
                )
                return

        processor.find_client()

        st.session_state.doc_type = doc_type
        st.session_state.processor = processor
        st.session_state.config = config
        st.session_state.input_dir = input_dir
        st.session_state.temp_dir = temp_dir
        st.session_state.final_list = list(processor.final_list)
        st.session_state.unmatched = list(processor.unmatched)
        st.session_state.stage = "unmatched" if processor.unmatched else "review"
        st.rerun()


def unmatched_stage():
    st.subheader("Unmatched Documents")
    st.write("These customer numbers were not found in the client database. Add an email to include them.")

    config = st.session_state.config
    unmatched = st.session_state.unmatched

    rows = [
        {
            "Customer Number": item[c.CUSTOMER_KEY],
            "Date / Invoice #": row_label(item),
            "Total": item[c.TOTAL_KEY],
            "Email": "",
            "Send": item[c.SEND_KEY],
        }
        for item in unmatched
    ]

    column_config = {
        "Customer Number": st.column_config.TextColumn(disabled=True),
        "Date / Invoice #": st.column_config.TextColumn(disabled=True),
        "Total": st.column_config.TextColumn(disabled=True),
        "Email": st.column_config.TextColumn(help="Comma-separate multiple emails"),
        "Send": st.column_config.CheckboxColumn(disabled=not config["send_email"]),
    }

    edited = st.data_editor(rows, column_config=column_config, hide_index=True, key="unmatched_editor")

    if st.button("Continue"):
        for item, row in zip(unmatched, edited):
            emails = [e.strip() for e in row["Email"].split(",") if e.strip()]
            if not emails:
                continue
            client_repo.set_emails(item[c.CUSTOMER_KEY], emails)
            item[c.EMAIL_KEY] = emails
            item[c.SEND_KEY] = row["Send"]
            st.session_state.final_list.append(item)

        st.session_state.stage = "review"
        st.rerun()


def review_stage():
    st.subheader("Review")

    config = st.session_state.config
    final_list = st.session_state.final_list

    if not final_list:
        st.info("No documents to send.")
    else:
        rows = [
            {
                "Customer Number": item[c.CUSTOMER_KEY],
                "Email": ", ".join(item[c.EMAIL_KEY]),
                "Date / Invoice #": row_label(item),
                "Total": item[c.TOTAL_KEY],
                "Send": item[c.SEND_KEY],
            }
            for item in final_list
        ]

        column_config = {
            "Customer Number": st.column_config.TextColumn(disabled=True),
            "Email": st.column_config.TextColumn(disabled=True),
            "Date / Invoice #": st.column_config.TextColumn(disabled=True),
            "Total": st.column_config.TextColumn(disabled=True),
            "Send": st.column_config.CheckboxColumn(disabled=not config["send_email"]),
        }

        edited = st.data_editor(rows, column_config=column_config, hide_index=True, key="review_editor")

        for item, row in zip(final_list, edited):
            item[c.SEND_KEY] = row["Send"]

    if st.session_state.doc_type == "statement":
        processor = st.session_state.processor
        processor.final_list = final_list
        processor.create_report()
        report_path = os.path.join(config["report"], "statement_report.xlsx")
        if os.path.exists(report_path):
            with open(report_path, "rb") as f:
                st.download_button(
                    "Download Statement Report",
                    data=f.read(),
                    file_name="statement_report.xlsx",
                )

    if st.button("Proceed"):
        processor = st.session_state.processor
        processor.final_list = final_list

        emails_sent, emails_failed = 0, 0
        if config["send_email"]:
            emails_sent, emails_failed = processor.check_and_send_documents(
                final_list, st.session_state.temp_dir
            )

        if st.session_state.doc_type == "invoice":
            processor.log_invoice_run(
                st.session_state.input_dir, st.session_state.temp_dir, emails_sent, emails_failed
            )
        else:
            processor.clear_directory(st.session_state.temp_dir)

        if config["clear_inputs"]:
            processor.clear_directory(st.session_state.input_dir)

        st.session_state.summary = {
            "emails_sent": emails_sent,
            "emails_failed": emails_failed,
            "send_email": config["send_email"],
        }
        st.session_state.stage = "done"
        st.rerun()


def done_stage():
    st.subheader("Done")
    summary = st.session_state.summary
    if summary["send_email"]:
        st.success(f"Emails sent: {summary['emails_sent']}, failed: {summary['emails_failed']}")
    else:
        st.success("Processing complete. Email sending is disabled in Settings.")

    if st.button("Process more documents"):
        reset_processing_state(st.session_state)
        st.rerun()


stage = st.session_state.stage
if stage == "upload":
    upload_stage()
elif stage == "unmatched":
    unmatched_stage()
elif stage == "review":
    review_stage()
elif stage == "done":
    done_stage()
