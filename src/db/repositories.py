import json

from src.db.database import get_connection
from src.paths import DB_PATH


class ClientRepository:
    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path

    def get_all(self):
        conn = get_connection(self.db_path)
        try:
            rows = conn.execute(
                """
                SELECT c.customer_number, c.name, e.email
                FROM clients c
                LEFT JOIN client_emails e ON e.client_id = c.id
                ORDER BY c.customer_number, e.id
                """
            ).fetchall()
            result = {}
            for row in rows:
                client = result.setdefault(
                    row["customer_number"],
                    {"customer_number": row["customer_number"], "name": row["name"], "emails": []},
                )
                if row["email"] is not None:
                    client["emails"].append(row["email"])
            return list(result.values())
        finally:
            conn.close()

    def find_by_customer_number(self, customer_number):
        conn = get_connection(self.db_path)
        try:
            client = conn.execute(
                "SELECT id, customer_number, name FROM clients WHERE customer_number = ?",
                (customer_number,),
            ).fetchone()
            if not client:
                return None
            emails = conn.execute(
                "SELECT email FROM client_emails WHERE client_id = ? ORDER BY id",
                (client["id"],),
            ).fetchall()
            return {
                "customer_number": client["customer_number"],
                "name": client["name"],
                "emails": [row["email"] for row in emails],
            }
        finally:
            conn.close()

    def add_client(self, customer_number, emails=None, name=None):
        conn = get_connection(self.db_path)
        try:
            conn.execute(
                "INSERT OR IGNORE INTO clients (customer_number, name) VALUES (?, ?)",
                (customer_number, name),
            )
            conn.commit()
            self._set_emails(conn, customer_number, emails or [])
        finally:
            conn.close()

    def set_emails(self, customer_number, emails):
        conn = get_connection(self.db_path)
        try:
            conn.execute(
                "INSERT OR IGNORE INTO clients (customer_number) VALUES (?)",
                (customer_number,),
            )
            conn.commit()
            self._set_emails(conn, customer_number, emails)
        finally:
            conn.close()

    def _set_emails(self, conn, customer_number, emails):
        client = conn.execute(
            "SELECT id FROM clients WHERE customer_number = ?", (customer_number,)
        ).fetchone()
        client_id = client["id"]
        conn.execute("DELETE FROM client_emails WHERE client_id = ?", (client_id,))
        for email in emails:
            email = email.strip()
            if email:
                conn.execute(
                    "INSERT OR IGNORE INTO client_emails (client_id, email) VALUES (?, ?)",
                    (client_id, email),
                )
        conn.execute(
            "UPDATE clients SET updated_at = datetime('now') WHERE id = ?", (client_id,)
        )
        conn.commit()

    def delete_client(self, customer_number):
        conn = get_connection(self.db_path)
        try:
            conn.execute("DELETE FROM clients WHERE customer_number = ?", (customer_number,))
            conn.commit()
        finally:
            conn.close()


class SettingsRepository:
    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path

    def get_all(self):
        conn = get_connection(self.db_path)
        try:
            rows = conn.execute("SELECT key, value FROM settings").fetchall()
            return {row["key"]: json.loads(row["value"]) for row in rows}
        finally:
            conn.close()

    def get(self, key, default=None):
        conn = get_connection(self.db_path)
        try:
            row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
            if row is None:
                return default
            return json.loads(row["value"])
        finally:
            conn.close()

    def set(self, key, value):
        self.set_many({key: value})

    def set_many(self, values):
        conn = get_connection(self.db_path)
        try:
            for key, value in values.items():
                conn.execute(
                    """
                    INSERT INTO settings (key, value, updated_at)
                    VALUES (?, ?, datetime('now'))
                    ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = datetime('now')
                    """,
                    (key, json.dumps(value)),
                )
            conn.commit()
        finally:
            conn.close()


class RunHistoryRepository:
    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path

    def add_run(self, document_type, send_email, clear_inputs, cc, files,
                 emails_sent=0, emails_failed=0, notes=None, run_timestamp=None, documents=None):
        conn = get_connection(self.db_path)
        try:
            if run_timestamp:
                cursor = conn.execute(
                    """
                    INSERT INTO run_history
                        (run_timestamp, document_type, send_email, clear_inputs, cc, files, documents,
                         emails_sent, emails_failed, notes)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (run_timestamp, document_type, int(send_email), int(clear_inputs), cc, files, documents,
                     emails_sent, emails_failed, notes),
                )
            else:
                cursor = conn.execute(
                    """
                    INSERT INTO run_history
                        (document_type, send_email, clear_inputs, cc, files, documents,
                         emails_sent, emails_failed, notes)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (document_type, int(send_email), int(clear_inputs), cc, files, documents,
                     emails_sent, emails_failed, notes),
                )
            conn.commit()
            return cursor.lastrowid
        finally:
            conn.close()

    def get_all(self, document_type=None, limit=100):
        conn = get_connection(self.db_path)
        try:
            if document_type:
                rows = conn.execute(
                    "SELECT * FROM run_history WHERE document_type = ? ORDER BY run_timestamp DESC LIMIT ?",
                    (document_type, limit),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM run_history ORDER BY run_timestamp DESC LIMIT ?", (limit,)
                ).fetchall()
            return [dict(row) for row in rows]
        finally:
            conn.close()

    def get_last_run(self, document_type):
        conn = get_connection(self.db_path)
        try:
            row = conn.execute(
                "SELECT * FROM run_history WHERE document_type = ? ORDER BY run_timestamp DESC LIMIT 1",
                (document_type,),
            ).fetchone()
            return dict(row) if row else None
        finally:
            conn.close()


class SendLogRepository:
    """Per-document record of every email the app tried to send."""

    def __init__(self, db_path=DB_PATH):
        self.db_path = db_path

    def add_many(self, run_id, document_type, entries):
        """entries: iterable of dicts with document_number, customer_number, recipient, status, error."""
        conn = get_connection(self.db_path)
        try:
            conn.executemany(
                """
                INSERT INTO send_log
                    (run_id, document_type, document_number, customer_number, recipient, status, error)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """,
                [
                    (run_id, document_type, e.get("document_number"), e.get("customer_number"),
                     e.get("recipient"), e["status"], e.get("error"))
                    for e in entries
                ],
            )
            conn.commit()
        finally:
            conn.close()

    def get_recent(self, document_type, limit=5):
        conn = get_connection(self.db_path)
        try:
            rows = conn.execute(
                "SELECT * FROM send_log WHERE document_type = ? ORDER BY sent_at DESC, id DESC LIMIT ?",
                (document_type, limit),
            ).fetchall()
            return [dict(row) for row in rows]
        finally:
            conn.close()
