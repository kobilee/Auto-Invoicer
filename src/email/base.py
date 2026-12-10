from abc import ABC, abstractmethod
from dataclasses import dataclass, field


@dataclass
class EmailJob:
    """One document email. `meta` carries caller data (document/customer numbers) through to the result."""
    to: str
    cc: list
    subject: str
    body: str
    attachment_path: str
    meta: dict = field(default_factory=dict)


@dataclass
class SendResult:
    job: EmailJob
    ok: bool
    error: str = None


class EmailSender(ABC):
    @abstractmethod
    def send(self, to, cc, subject, body, attachment_path):
        """Send an email with an attachment to `to`, cc'ing every address in the `cc` list. Returns True on success, False on failure."""

    def send_batch(self, jobs):
        """
        Sends every job and yields a SendResult for each as it completes (order not guaranteed).
        Runs in the caller's thread, so the caller can update progress between results.
        Subclasses override this to reuse connections or send in parallel.
        """
        for job in jobs:
            ok = self.send(job.to, job.cc, job.subject, job.body, job.attachment_path)
            yield SendResult(job, ok, None if ok else "Send failed - see logs/app.log")
