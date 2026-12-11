import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..")))

import streamlit as st

from src.ui_streamlit.branding import page_setup

from src.config.config import load_settings, save_settings
from src.ui_streamlit.state import get_repos

page_setup("Settings", "Folders, PDF reading, and how emails are sent.")

_, settings_repo, _ = get_repos()
config = load_settings(settings_repo)

with st.form("settings_form"):
    st.subheader("Paths")
    input_invoices = st.text_input("Invoice input folder", config["input_invoices"])
    input_statements = st.text_input("Statement input folder", config["input_statements"])
    report = st.text_input("Report output folder", config["report"])

    st.subheader("PDF Anchor Strings")
    pdf_invoice = st.text_input("Invoice number label", config["pdf_invoice"])
    pdf_invoice_customer = st.text_input("Invoice customer number label", config["pdf_invoice_customer"])
    pdf_statement = st.text_input("Statement date label", config["pdf_statement"])
    pdf_statement_customer = st.text_input("Statement customer number label", config["pdf_statement_customer"])

    st.subheader("Behavior")
    send_email = st.checkbox("Send emails", value=config["send_email"])
    clear_inputs = st.checkbox("Clear input files after processing", value=config["clear_inputs"])
    cc = st.text_input("CC address", config["cc"])

    st.subheader("Email Provider")
    email_provider = st.selectbox(
        "Provider", ["outlook", "smtp"],
        index=["outlook", "smtp"].index(config["email_provider"]),
    )

    smtp_host = st.text_input("SMTP host", config["smtp_host"])
    smtp_port = st.number_input("SMTP port", value=int(config["smtp_port"]), step=1)
    smtp_username = st.text_input("SMTP username", config["smtp_username"])
    smtp_password = st.text_input("SMTP password", config["smtp_password"], type="password")
    smtp_use_tls = st.checkbox("Use TLS", value=config["smtp_use_tls"])
    smtp_from_address = st.text_input("SMTP from address (optional)", config["smtp_from_address"])

    st.subheader("Email Body Template")
    st.caption("Use {doc_type} as a placeholder for 'invoice' or 'statement'.")
    email_body_template = st.text_area("Body template", config["email_body_template"], height=200)

    submitted = st.form_submit_button("Save settings", type="primary")

if submitted:
    config.update({
        "input_invoices": input_invoices,
        "input_statements": input_statements,
        "report": report,
        "pdf_invoice": pdf_invoice,
        "pdf_invoice_customer": pdf_invoice_customer,
        "pdf_statement": pdf_statement,
        "pdf_statement_customer": pdf_statement_customer,
        "send_email": send_email,
        "clear_inputs": clear_inputs,
        "cc": cc,
        "email_provider": email_provider,
        "smtp_host": smtp_host,
        "smtp_port": int(smtp_port),
        "smtp_username": smtp_username,
        "smtp_password": smtp_password,
        "smtp_use_tls": smtp_use_tls,
        "smtp_from_address": smtp_from_address,
        "email_body_template": email_body_template,
    })
    save_settings(settings_repo, config)
    st.success("Settings saved.")
