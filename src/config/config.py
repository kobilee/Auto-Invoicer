import os

from src.email.templates import DEFAULT_EMAIL_BODY_TEMPLATE
from src.paths import PROJECT_ROOT

DEFAULT_CONFIG = {
    "input_statements": "pdf/statements",
    "input_invoices": "pdf/invoices",
    "report": os.path.join(PROJECT_ROOT, "pdf", "reports"),
    "pdf_invoice": "Invoice #",
    "pdf_invoice_customer": "Customer #",
    "pdf_statement": "Stmt Date",
    "pdf_statement_customer": "Customer No.",
    "send_email": False,
    "clear_inputs": False,
    "cc": "",
    "email_provider": "outlook",
    "smtp_host": "",
    "smtp_port": 587,
    "smtp_username": "",
    "smtp_password": "",
    "smtp_use_tls": True,
    "smtp_from_address": "",
    # Microsoft 365 limits: 3 concurrent connections, 30 messages/minute per mailbox.
    "smtp_max_workers": 3,
    "smtp_rate_per_minute": 30,
    "email_body_template": DEFAULT_EMAIL_BODY_TEMPLATE,
}


def load_settings(settings_repo, document_type=None):
    config = {**DEFAULT_CONFIG, **settings_repo.get_all()}

    base_dir = PROJECT_ROOT

    if document_type == "invoice":
        config["input"] = os.path.join(base_dir, config["input_invoices"])
    elif document_type == "statement":
        config["input"] = os.path.join(base_dir, config["input_statements"])

    if not os.path.exists(config["report"]):
        os.makedirs(config["report"], exist_ok=True)

    return config


def save_settings(settings_repo, config):
    editable = {k: v for k, v in config.items() if k not in ("input",)}
    settings_repo.set_many(editable)
