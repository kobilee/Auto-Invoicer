import os
import smtplib
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from email.message import EmailMessage

from src.email.base import EmailSender, SendResult
from src.logging_config import get_logger

logger = get_logger(__name__)


class SmtpLoginError(Exception):
    """Logging in to the SMTP server failed (missing or rejected credentials)."""


class RateLimiter:
    """Spaces calls evenly so no more than `per_minute` happen in any minute, across threads."""

    def __init__(self, per_minute):
        self.interval = 60.0 / per_minute if per_minute and per_minute > 0 else 0.0
        self._lock = threading.Lock()
        self._next_slot = 0.0

    def wait(self):
        if not self.interval:
            return
        with self._lock:
            now = time.monotonic()
            slot = max(now, self._next_slot)
            self._next_slot = slot + self.interval
        delay = slot - now
        if delay > 0:
            time.sleep(delay)


class SmtpEmailSender(EmailSender):
    def __init__(self, host, port, username, password, use_tls, from_address,
                 max_workers=3, rate_per_minute=30):
        self.host = host
        self.port = port
        self.username = username
        self.password = password
        self.use_tls = use_tls
        self.from_address = from_address or username
        # Microsoft 365 allows 3 concurrent connections and 30 messages/minute per mailbox.
        self.max_workers = max(1, int(max_workers))
        self.rate_per_minute = rate_per_minute

    # ---- building blocks -------------------------------------------------

    def _build_message(self, to, cc, subject, body, attachment_path):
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
        return msg

    def _connect(self):
        if not self.username or not self.password:
            raise SmtpLoginError("SMTP username or password is blank - fill them in on the Settings page")
        server = smtplib.SMTP(self.host, self.port, timeout=60)
        if self.use_tls:
            server.starttls()
        try:
            server.login(self.username, self.password)
        except smtplib.SMTPServerDisconnected as e:
            # Gmail and others drop the connection instead of replying when credentials are rejected.
            raise SmtpLoginError(
                f"{self.host} closed the connection during login for '{self.username}' - check the "
                "SMTP username and app password in Settings"
            ) from e
        return server

    def _deliver(self, server, to, cc, subject, body, attachment_path, before_send=None):
        """
        Sends one message on an open connection. Returns None on success, else an error description.
        `before_send` (e.g. a rate limiter) runs after the message is built, right before sending.
        """
        try:
            msg = self._build_message(to, cc, subject, body, attachment_path)
            if before_send:
                before_send()
            server.send_message(msg, to_addrs=[to] + (cc or []))
            logger.info(f"Email sent to {to} (cc: {cc}) with document {attachment_path}.")
            return None
        except Exception as e:
            return self._log_failure(e, to, cc, subject, attachment_path)

    def _log_failure(self, e, to, cc, subject, attachment_path):
        if isinstance(e, SmtpLoginError):
            reason = str(e)
        elif isinstance(e, FileNotFoundError):
            reason = f"attachment not found at {attachment_path}"
        elif isinstance(e, smtplib.SMTPAuthenticationError):
            reason = (f"SMTP authentication failed for user '{self.username}' on {self.host}:{self.port}. "
                      "Check the SMTP username/password in Settings")
        elif isinstance(e, smtplib.SMTPRecipientsRefused):
            reason = f"server refused recipients {e.recipients}"
        elif isinstance(e, (smtplib.SMTPConnectError, smtplib.SMTPServerDisconnected, OSError)):
            reason = f"could not connect to SMTP server {self.host}:{self.port}"
        else:
            reason = f"{type(e).__name__}: {e}"
        logger.error(
            f"Email to {to} (cc: {cc}, subject: '{subject}') failed: {reason}. "
            f"Please send document {attachment_path} manually.",
            exc_info=e,
        )
        return reason

    # ---- public API ------------------------------------------------------

    def send(self, to, cc, subject, body, attachment_path):
        try:
            server = self._connect()
        except Exception as e:
            self._log_failure(e, to, cc, subject, attachment_path)
            return False
        try:
            return self._deliver(server, to, cc, subject, body, attachment_path) is None
        finally:
            try:
                server.quit()
            except Exception:
                pass

    def send_batch(self, jobs):
        """
        Sends jobs on up to `max_workers` reused, logged-in connections, paced by a shared
        rate limiter. Yields SendResults in completion order in the caller's thread.
        """
        jobs = list(jobs)
        if not jobs:
            return

        limiter = RateLimiter(self.rate_per_minute)
        local = threading.local()
        open_servers = []
        servers_lock = threading.Lock()

        def get_server():
            server = getattr(local, "server", None)
            if server is not None:
                try:
                    server.noop()  # the connection may have idled out between messages
                    return server
                except Exception:
                    local.server = None
            server = self._connect()
            local.server = server
            with servers_lock:
                open_servers.append(server)
            return server

        def work(job):
            try:
                server = get_server()
            except Exception as e:
                return SendResult(job, False, self._log_failure(e, job.to, job.cc, job.subject, job.attachment_path))
            error = self._deliver(server, job.to, job.cc, job.subject, job.body, job.attachment_path,
                                  before_send=limiter.wait)
            if error is not None:
                local.server = None  # don't reuse a connection that just failed
            return SendResult(job, error is None, error)

        executor = ThreadPoolExecutor(max_workers=min(self.max_workers, len(jobs)))
        try:
            futures = [executor.submit(work, job) for job in jobs]
            for future in as_completed(futures):
                yield future.result()
        finally:
            executor.shutdown(wait=True, cancel_futures=True)
            for server in open_servers:
                try:
                    server.quit()
                except Exception:
                    pass
