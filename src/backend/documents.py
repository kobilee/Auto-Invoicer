import os
import json
import shutil
import datetime
import pandas as pd

import src.backend.constants as c
from src.email.base import EmailJob, SendResult
from src.email.templates import render_subject, render_body
from src.logging_config import get_logger

logger = get_logger(__name__)


class DocumentProcessor:
    """
    Parent class for processing documents (invoices or statements) and sending them via email.

    Attributes:
        config (dict): A dictionary that stores the configuration data.
        client_repo (ClientRepository): Repository for looking up/updating client emails.
        email_sender (EmailSender): Strategy used to send document emails.
        run_history_repo (RunHistoryRepository): Repository for recording processing runs.
        send_log_repo (SendLogRepository): Repository for recording each document email.
        data_list (list): A list to store the document data.
        client_data (list): A list to store the client data.
        final_list (list): A list to store the final document and client data.
    """

    def __init__(self, config, client_repo, email_sender, run_history_repo=None, send_log_repo=None):
        self.config = config
        self.client_repo = client_repo
        self.email_sender = email_sender
        self.run_history_repo = run_history_repo
        self.send_log_repo = send_log_repo
        self.data_list = []
        self.client_data = []
        self.final_list = []
        self.unmatched = []
        self.doc_type = ""

    def create_report(self):
        report_dir = self.config["report"]
        os.makedirs(report_dir, exist_ok=True)

        df = pd.DataFrame(self.final_list)
        report_path = os.path.join(report_dir, "statement_report.xlsx")

        try:
            df.to_excel(report_path, sheet_name="Statements", index=False)
            print(f"Report saved successfully at {report_path}")
        except Exception as e:
            print(f"Failed to save the report: {e}")

    def load_client_data(self):
        """
        Loads the client lookup data (customer number -> emails) from the database.
        """
        self.client_data = self.client_repo.get_all()

    def build_email_jobs(self, dicts_list, directory_path):
        """
        Turns the reviewed document list into email jobs.

        Args:
            dicts_list (list): A list of dictionaries containing document and client data.
            directory_path (str): The directory path where the document PDFs are stored.

        Returns:
            tuple[list[EmailJob], list[SendResult]]: Jobs to send, and documents marked to send
            that cannot be (no email on file) recorded as failed results.
        """
        jobs, failures = [], []
        config_cc = [e.strip() for e in (self.config.get('cc') or "").split(",") if e.strip()]

        for dictionary in dicts_list:
            document_number = dictionary.get(c.FILE_KEY)
            customer_number = dictionary.get(c.CUSTOMER_KEY)
            document_path = os.path.join(directory_path, f'{document_number}.pdf')
            meta = {"document_number": self.document_label(dictionary), "customer_number": customer_number}

            if not os.path.exists(document_path):
                logger.warning(f"File {document_path} not found for document {document_number}. Email not sent.")
                continue

            if not dictionary.get(c.SEND_KEY):
                logger.info(f"Email NOT sent to {customer_number} (Send unchecked for document {document_number}).")
                continue

            emails = dictionary.get(c.EMAIL_KEY, [])
            if not emails:
                logger.warning(
                    f"No email address on file for customer {customer_number} (document {document_number}). Email not sent."
                )
                failures.append(SendResult(
                    EmailJob(to="", cc=[], subject="", body="", attachment_path=document_path, meta=meta),
                    False, "No email address on file",
                ))
                continue

            jobs.append(EmailJob(
                to=emails[0],
                cc=list(emails[1:]) + config_cc,
                subject=render_subject(self.doc_type, document_number, customer_number),
                body=render_body(self.config, self.doc_type),
                attachment_path=document_path,
                meta=meta,
            ))

        return jobs, failures

    def send_jobs(self, jobs):
        """Sends the jobs, yielding a SendResult as each email completes."""
        yield from self.email_sender.send_batch(jobs)

    def document_label(self, dictionary):
        """How a document is identified to the user: invoice number, or statement date and customer."""
        if self.doc_type == "invoice":
            return str(dictionary.get(c.INVOICE_KEY) or dictionary.get(c.FILE_KEY) or "")
        return f"{dictionary.get(c.STATEMENT_KEY, '')} #{dictionary.get(c.CUSTOMER_KEY, '')}".strip()

    def record_run(self, input_path, results, notes=None, documents=None):
        """
        Records the run in run_history and each email attempt in send_log.

        Args:
            input_path (str): The input directory that was processed (its file names are recorded).
            results (list[SendResult]): Outcome of every email attempted in this run.
            notes (str): Optional note, e.g. that this was a resend.
            documents (list[str]): Invoice numbers / statement labels processed in this run.

        Returns:
            int | None: The run_history id.
        """
        emails_sent = sum(1 for r in results if r.ok)
        emails_failed = len(results) - emails_sent
        run_id = None
        if self.run_history_repo:
            files = ", ".join(sorted(os.listdir(input_path))) if input_path and os.path.isdir(input_path) else ""
            run_id = self.run_history_repo.add_run(
                document_type=self.doc_type,
                send_email=self.config['send_email'],
                clear_inputs=self.config['clear_inputs'],
                cc=self.config.get('cc'),
                files=files,
                documents=", ".join(documents or []),
                emails_sent=emails_sent,
                emails_failed=emails_failed,
                notes=notes,
            )
        if self.send_log_repo and results:
            self.send_log_repo.add_many(run_id, self.doc_type, [
                {
                    "document_number": r.job.meta.get("document_number"),
                    "customer_number": r.job.meta.get("customer_number"),
                    "recipient": r.job.to,
                    "status": "sent" if r.ok else "failed",
                    "error": r.error,
                }
                for r in results
            ])
        return run_id

    def copy_directory_with_timestamp(self, source_dir, dest_dir, doc_type):
        """
        Copies the contents of a directory to a new directory with a timestamp and returns the new directory name.

        Args:
            source_dir (str): The path of the directory to be copied.
            dest_dir (str): The path of the directory where the copied directory with timestamp will be created.

        Returns:
            str: The name of the new directory created with timestamp.
        """
        now = datetime.datetime.now()
        timestamp = now.strftime('%Y-%m-%d')
        new_dir = os.path.join(dest_dir, doc_type + '_' + timestamp)
        if not os.path.isdir(new_dir):
            shutil.copytree(source_dir, new_dir)
        return new_dir

    def clear_directory(self, directory):
        """
        Clears the contents of a directory.

        Args:
            directory (str): The path of the directory to be cleared.
        """
        for filename in os.listdir(directory):
            file_path = os.path.join(directory, filename)
            try:
                if os.path.isfile(file_path) or os.path.islink(file_path):
                    os.unlink(file_path)
                elif os.path.isdir(file_path):
                    shutil.rmtree(file_path)
            except Exception as e:
                print(f"Failed to delete {file_path}. Reason: {e}")

    def find_client(self):
        """
        Matches customer numbers from the document data to the client data and stores the final data in a list.
        """

        client_data_hash = {entry["customer_number"]: entry for entry in self.client_data}
        for entry in self.data_list:
            ccustno = entry[c.CUSTOMER_KEY]
            if ccustno in client_data_hash:
                match = entry
                match[c.EMAIL_KEY] = client_data_hash[ccustno]["emails"]
                total_str = match[c.TOTAL_KEY]
                total_float = float(total_str.replace(",", ""))
                match[c.SEND_KEY] = True if total_float > 0 else False
                self.final_list.append(match)
            else:
                unmatched = match = entry
                match[c.EMAIL_KEY] = []
                match[c.SEND_KEY] = False
                self.unmatched.append(unmatched)

        print("The following documents will be sent:")
        for item in self.final_list:
            print(json.dumps(item, indent=4))

        print("\nThe following documents will not be sent due to Customer codes not have an email in the client database:")
        for item in self.unmatched:
            print(json.dumps(item, indent=4))
