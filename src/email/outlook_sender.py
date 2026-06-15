import win32com.client as win32

from src.email.base import EmailSender
from src.logging_config import get_logger

logger = get_logger(__name__)


class OutlookEmailSender(EmailSender):
    def send(self, to, cc, subject, body, attachment_path):
        try:
            outlook = win32.Dispatch('outlook.application')
            mail = outlook.CreateItem(0)
            mail.To = to
            if cc:
                mail.CC = "; ".join(cc)
            mail.Subject = subject
            mail.Body = body
            mail.Attachments.Add(attachment_path)
            mail.Send()
            logger.info(f"Email sent to {to} (cc: {cc}) with document {attachment_path}.")
            return True
        except FileNotFoundError:
            logger.exception(
                f"Email to {to} (cc: {cc}, subject: '{subject}') failed: attachment not found at {attachment_path}."
            )
            return False
        except Exception:
            logger.exception(
                f"Email to {to} (cc: {cc}, subject: '{subject}') failed to send via Outlook. "
                f"Please send document {attachment_path} manually. Is Outlook running and configured?"
            )
            return False
