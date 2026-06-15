import os
import smtplib
from email.message import EmailMessage

from src.email.base import EmailSender
from src.logging_config import get_logger

logger = get_logger(__name__)


class SmtpEmailSender(EmailSender):
    def __init__(self, host, port, username, password, use_tls, from_address):
        self.host = host
        self.port = port
        self.username = username
        self.password = password
        self.use_tls = use_tls
        self.from_address = from_address or username

    def send(self, to, cc, subject, body, attachment_path):
        try:
            msg = EmailMessage()
            msg["From"] = self.from_address
            msg["To"] = to
            if cc:
                msg["Cc"] = ", ".join(cc)
            msg["Subject"] = subject
            msg.set_content(body)

            with open(attachment_path, "rb") as f:
                msg.add_attachment(
                    f.read(),
                    maintype="application",
                    subtype="pdf",
                    filename=os.path.basename(attachment_path),
                )

            recipients = [to] + (cc or [])
            with smtplib.SMTP(self.host, self.port) as server:
                if self.use_tls:
                    server.starttls()
                server.login(self.username, self.password)
                server.send_message(msg, to_addrs=recipients)

            logger.info(f"Email sent to {to} (cc: {cc}) with document {attachment_path}.")
            return True
        except FileNotFoundError:
            logger.exception(
                f"Email to {to} (cc: {cc}, subject: '{subject}') failed: attachment not found at {attachment_path}."
            )
            return False
        except smtplib.SMTPAuthenticationError:
            logger.exception(
                f"Email to {to} (cc: {cc}) failed: SMTP authentication failed for user '{self.username}' on {self.host}:{self.port}. "
                "Check the SMTP username/password in Settings."
            )
            return False
        except smtplib.SMTPRecipientsRefused as e:
            logger.exception(
                f"Email to {to} (cc: {cc}) failed: server refused recipients {e.recipients}."
            )
            return False
        except (smtplib.SMTPConnectError, smtplib.SMTPServerDisconnected, OSError):
            logger.exception(
                f"Email to {to} (cc: {cc}) failed: could not connect to SMTP server {self.host}:{self.port}."
            )
            return False
        except Exception:
            logger.exception(
                f"Email to {to} (cc: {cc}, subject: '{subject}') failed to send. Please send document {attachment_path} manually."
            )
            return False
