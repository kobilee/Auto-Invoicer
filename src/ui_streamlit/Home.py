import datetime
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))

import streamlit as st

import src.backend.constants as c
from src.backend.invoices import InvoiceProcessor
from src.backend.statements import StatementProcessor
from src.config.config import load_settings
from src.email.factory import get_email_sender
from src.paths import DB_PATH
from src.ui_streamlit.branding import page_setup, steps
from src.ui_streamlit.state import get_repos, get_send_log_repo, reset_processing_state

page_setup(
    "Send invoices & statements",
    "Upload PDFs, match each one to a client, review, and email them out.",
    layout="wide",
)

STEPS = ["Upload", "Match clients", "Review", "Done"]

client_repo, settings_repo, history_repo = get_repos()
send_log_repo = get_send_log_repo()

if "stage" not in st.session_state:
    reset_processing_state(st.session_state)


def build_processor(doc_type, config):
    email_sender = get_email_sender(config)
    if doc_type == "invoice":
        return InvoiceProcessor(config, client_repo, email_sender, history_repo, send_log_repo)
    return StatementProcessor(config, client_repo, email_sender, history_repo, send_log_repo)


def row_label(item):
    return item.get(c.STATEMENT_KEY, item.get(c.INVOICE_KEY, ""))


def local_time(utc_text):
    """SQLite datetime('now') values are UTC; show them in local time."""
    if not utc_text:
        return ""
    try:
        utc = datetime.datetime.strptime(utc_text, "%Y-%m-%d %H:%M:%S").replace(tzinfo=datetime.timezone.utc)
    except ValueError:
        return utc_text
    return utc.astimezone().strftime("%Y-%m-%d %H:%M")


def render_sidebar():
    with st.sidebar:
        for doc_type, label in (("invoice", "Invoices"), ("statement", "Statements")):
            st.subheader(f"Last {label.lower()} sent")
            last_run = history_repo.get_last_run(doc_type)
            if not last_run:
                st.caption("No runs recorded yet.")
                continue
            st.caption(
                f"Last run {local_time(last_run['run_timestamp'])} - "
                f"sent {last_run['emails_sent']}, failed {last_run['emails_failed']}"
            )
            documents = [d for d in (last_run.get("documents") or "").split(", ") if d]
            if documents:
                last = documents[-1]
                more = f" (+{len(documents) - 1} more in this run)" if len(documents) > 1 else ""
                noun = "invoice" if doc_type == "invoice" else "statement"
                st.markdown(f"Last {noun}: **{last}**{more}")
                if len(documents) > 1:
                    with st.expander(f"All {len(documents)} {noun}s in last run"):
                        st.write(", ".join(documents))
        st.divider()
        st.caption(f"Database: `{DB_PATH}`")


def send_with_progress(processor, jobs):
    """Sends jobs while showing a live progress bar. Returns the list of SendResults."""
    results = []
    if not jobs:
        return results
    total = len(jobs)
    bar = st.progress(0.0, text=f"Sending 0 of {total}...")
    for i, result in enumerate(processor.send_jobs(jobs), start=1):
        results.append(result)
        failed = sum(1 for r in results if not r.ok)
        bar.progress(i / total, text=f"Sending {i} of {total} - sent {i - failed}, failed {failed}")
    bar.empty()
    return results


def default_send(item):
    try:
        return float(str(item[c.TOTAL_KEY]).replace(",", "")) > 0
    except (KeyError, ValueError):
        return False


def refresh_from_db():
    """
    Re-reads settings and client emails so edits made on the Settings or Clients pages
    after uploading show up on the Unmatched/Review screens.
    """
    config = load_settings(settings_repo, st.session_state.doc_type)
    if config != st.session_state.config:
        processor = st.session_state.processor
        processor.config = config
        processor.email_sender = get_email_sender(config)
        st.session_state.config = config
        st.session_state.report_ready = False

    emails_by_customer = {cl["customer_number"]: cl["emails"] for cl in client_repo.get_all()}

    for item in st.session_state.final_list:
        item[c.EMAIL_KEY] = emails_by_customer.get(item[c.CUSTOMER_KEY], [])

    # Customers given an email on the Clients page since upload are no longer unmatched.
    still_unmatched = []
    for item in st.session_state.unmatched:
        emails = emails_by_customer.get(item[c.CUSTOMER_KEY])
        if emails:
            item[c.EMAIL_KEY] = emails
            item[c.SEND_KEY] = default_send(item)
            st.session_state.final_list.append(item)
            st.session_state.report_ready = False
        else:
            still_unmatched.append(item)
    st.session_state.unmatched = still_unmatched


def show_email_settings(config):
    if not config["send_email"]:
        st.caption("Email sending is **off** - turn it on in Settings to send.")
        return
    provider = config.get("email_provider", "outlook")
    parts = [f"Email sending is **on** via **{provider}**"]
    if provider == "smtp":
        parts.append(f"from **{config.get('smtp_from_address') or config.get('smtp_username') or '(no username)'}**")
    if (config.get("cc") or "").strip():
        parts.append(f"CC **{config['cc']}**")
    st.caption(" ".join(parts) + ".")
    if provider == "smtp" and not (config.get("smtp_username") and config.get("smtp_password")):
        st.warning("SMTP username or password is blank in Settings - sending will fail until they're filled in.")


def failure_rows(results):
    return [
        {
            "Customer Number": r.job.meta.get("customer_number"),
            "Document": r.job.meta.get("document_number"),
            "Email": r.job.to,
            "Error": r.error,
        }
        for r in results if not r.ok
    ]


def back_to_upload_button():
    """Lets the user abandon this batch (e.g. the wrong PDF was uploaded) and pick files again."""
    names = st.session_state.get("uploaded_names") or []
    col_info, col_back = st.columns([3, 1])
    if names:
        col_info.caption(f"Processing **{st.session_state.doc_type}**: {', '.join(names)}")
    if col_back.button("Back to upload", key="back_to_upload", help="Discard these files and upload different ones. Nothing has been sent yet."):
        reset_processing_state(st.session_state)
        st.rerun()


def upload_stage():
    steps(STEPS, 0)
    doc_type = st.radio("Document type", ["invoice", "statement"], horizontal=True)
    uploaded_files = st.file_uploader("Upload PDF(s)", type=["pdf"], accept_multiple_files=True)

    if st.button("Process documents", type="primary", disabled=not uploaded_files):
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
        st.session_state.uploaded_names = [f.name for f in uploaded_files]
        st.session_state.final_list = list(processor.final_list)
        st.session_state.unmatched = list(processor.unmatched)
        st.session_state.stage = "unmatched" if processor.unmatched else "review"
        st.rerun()


def unmatched_stage():
    steps(STEPS, 1)
    st.subheader("Unmatched documents")
    back_to_upload_button()
    st.write("These customer numbers were not found in the client database. Add an email to include them.")

    refresh_from_db()
    if not st.session_state.unmatched:
        st.session_state.stage = "review"
        st.rerun()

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

    # Inside a form, edits don't rerun the page until Continue is pressed.
    with st.form("unmatched_form"):
        edited = st.data_editor(rows, column_config=column_config, hide_index=True, key="unmatched_editor")
        continue_clicked = st.form_submit_button("Continue", type="primary")

    if continue_clicked:
        for item, row in zip(unmatched, edited):
            emails = [e.strip() for e in (row["Email"] or "").split(",") if e.strip()]
            if not emails:
                continue
            client_repo.set_emails(item[c.CUSTOMER_KEY], emails)
            item[c.EMAIL_KEY] = emails
            item[c.SEND_KEY] = row["Send"]
            st.session_state.final_list.append(item)

        st.session_state.stage = "review"
        st.rerun()


def review_stage():
    steps(STEPS, 2)
    st.subheader("Review")
    back_to_upload_button()

    refresh_from_db()
    config = st.session_state.config
    show_email_settings(config)
    missing = [item[c.CUSTOMER_KEY] for item in st.session_state.final_list if not item[c.EMAIL_KEY]]
    if missing:
        st.warning(
            f"No email on file for {', '.join(missing)} - add one on the Clients page, "
            "or these documents will be counted as failed."
        )
    final_list = st.session_state.final_list
    processor = st.session_state.processor

    if not final_list:
        st.info("No documents to send.")
        proceed = st.button("Proceed", type="primary")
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

        # Inside a form, checkbox clicks don't rerun the page until a button is pressed.
        with st.form("review_form"):
            edited = st.data_editor(rows, column_config=column_config, hide_index=True, key="review_editor")
            col_apply, col_proceed = st.columns(2)
            apply = col_apply.form_submit_button("Apply changes")
            proceed = col_proceed.form_submit_button("Proceed", type="primary")

        if apply or proceed:
            for item, row in zip(final_list, edited):
                item[c.SEND_KEY] = row["Send"]
            st.session_state.report_ready = False

    # The statement report is rebuilt only when the table is first shown or changes are applied.
    if st.session_state.doc_type == "statement" and not proceed:
        if not st.session_state.get("report_ready"):
            processor.final_list = final_list
            processor.create_report()
            st.session_state.report_ready = True
        report_path = os.path.join(config["report"], "statement_report.xlsx")
        if os.path.exists(report_path):
            with open(report_path, "rb") as f:
                st.download_button(
                    "Download Statement Report",
                    data=f.read(),
                    file_name="statement_report.xlsx",
                )

    if proceed:
        processor.final_list = final_list

        results = []
        if config["send_email"]:
            jobs, prefailed = processor.build_email_jobs(final_list, st.session_state.temp_dir)
            results = prefailed + send_with_progress(processor, jobs)

        processor.record_run(
            st.session_state.input_dir, results,
            documents=[processor.document_label(item) for item in final_list],
        )

        if config["clear_inputs"]:
            processor.clear_directory(st.session_state.input_dir)

        # Keep the split PDFs only while there is something to resend.
        failed_jobs = [r.job for r in results if not r.ok and r.job.to]
        if not failed_jobs:
            shutil.rmtree(st.session_state.temp_dir, ignore_errors=True)

        st.session_state.failed_jobs = failed_jobs
        st.session_state.summary = {
            "emails_sent": sum(1 for r in results if r.ok),
            "emails_failed": sum(1 for r in results if not r.ok),
            "failures": failure_rows(results),
            "send_email": config["send_email"],
        }
        st.session_state.stage = "done"
        st.rerun()


def done_stage():
    steps(STEPS, 3)
    st.subheader("Done")
    summary = st.session_state.summary
    if summary["send_email"]:
        st.success(f"Emails sent: {summary['emails_sent']}, failed: {summary['emails_failed']}")
        if summary["failures"]:
            st.warning("These documents were not sent (details in logs/app.log):")
            st.dataframe(summary["failures"], hide_index=True)
    else:
        st.success("Processing complete. Email sending is disabled in Settings.")

    failed_jobs = st.session_state.get("failed_jobs") or []
    if failed_jobs and st.button(f"Resend failed ({len(failed_jobs)})", type="primary"):
        processor = st.session_state.processor
        results = send_with_progress(processor, failed_jobs)
        processor.record_run(
            None, results, notes="Resend of failed emails",
            documents=[r.job.meta.get("document_number") for r in results],
        )

        resent_docs = {r.job.meta.get("document_number") for r in results if r.ok}
        still_failed = {r.job.meta.get("document_number"): r for r in results if not r.ok}
        summary["emails_sent"] += len(resent_docs)
        summary["emails_failed"] -= len(resent_docs)
        summary["failures"] = [f for f in summary["failures"] if f["Document"] not in resent_docs]
        for f in summary["failures"]:
            if f["Document"] in still_failed:
                f["Error"] = still_failed[f["Document"]].error
        st.session_state.failed_jobs = [r.job for r in still_failed.values()]
        st.rerun()

    if st.button("Process more documents"):
        reset_processing_state(st.session_state)
        st.rerun()


render_sidebar()

stage = st.session_state.stage
if stage == "upload":
    upload_stage()
elif stage == "unmatched":
    unmatched_stage()
elif stage == "review":
    review_stage()
elif stage == "done":
    done_stage()
