from abc import ABC, abstractmethod


class EmailSender(ABC):
    @abstractmethod
    def send(self, to, cc, subject, body, attachment_path):
        """Send an email with an attachment to `to`, cc'ing every address in the `cc` list. Returns True on success, False on failure."""
