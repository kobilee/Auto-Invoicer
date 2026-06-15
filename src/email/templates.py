DEFAULT_EMAIL_BODY_TEMPLATE = """Please see attached {doc_type}.

Due to the postal strike, please send e-transfers to payments@portamini.com or contact us for other electronic transfer options.

Regards,

Rob Lee
PortaMini Storage
www.portamini.com
Phone: 416-221-6660
"""


def render_subject(doc_type, document_num, client_num):
    return f'PortaMini {doc_type} {document_num if doc_type == "invoice" else ""} {client_num}'.strip()


def render_body(config, doc_type):
    template = config.get("email_body_template", DEFAULT_EMAIL_BODY_TEMPLATE)
    return template.format(doc_type=doc_type)
