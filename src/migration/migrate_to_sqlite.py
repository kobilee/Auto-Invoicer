import json
import os
import re

import pandas as pd

from src.db.database import init_db, DB_PATH
from src.db.repositories import ClientRepository, SettingsRepository, RunHistoryRepository
from src.config.config import DEFAULT_CONFIG
from src.email.templates import DEFAULT_EMAIL_BODY_TEMPLATE

LOG_PATTERN = re.compile(
    r"(?P<ts>[\d-]+ [\d:]+) - send_email: (?P<send>\w+) - "
    r"clear_inputs: (?P<clear>\w+) - cc: (?P<cc>[^-]*) - (?P<files>.*)"
)


def migrate_clients(xlsx_path, client_repo):
    if not os.path.exists(xlsx_path):
        print(f"No client file found at {xlsx_path}, skipping client migration.")
        return

    df = pd.read_excel(xlsx_path)
    count = 0
    for _, row in df.iterrows():
        customer_number = str(row["Customer #"]).strip()
        raw_email = row.get("Email", "")
        emails = [e.strip() for e in str(raw_email).split(",") if e.strip()]
        client_repo.add_client(customer_number, emails)
        count += 1
    print(f"Migrated {count} clients from {xlsx_path}.")


def migrate_settings(settings_json_path, settings_repo):
    if os.path.exists(settings_json_path):
        with open(settings_json_path, "r") as f:
            old_config = json.load(f)
        old_config.pop("excel", None)
        old_config.pop("excel_email", None)
        old_config.pop("excel_customer", None)
        old_config.pop("database_dir", None)
        old_config.pop("database_filename", None)
        old_config.setdefault("email_provider", "outlook")
        old_config.setdefault("email_body_template", DEFAULT_EMAIL_BODY_TEMPLATE)
        merged = {**DEFAULT_CONFIG, **old_config}
        settings_repo.set_many(merged)
        print(f"Migrated settings from {settings_json_path}.")
    else:
        settings_repo.set_many(DEFAULT_CONFIG)
        print("No settings.json found, seeded default settings.")


def migrate_run_history(log_path, history_repo):
    if not os.path.exists(log_path):
        print(f"No log file found at {log_path}, skipping run history migration.")
        return

    count = 0
    with open(log_path, "r") as f:
        for line in f:
            match = LOG_PATTERN.match(line.strip())
            if not match:
                continue
            history_repo.add_run(
                document_type="invoice",
                send_email=(match["send"] == "True"),
                clear_inputs=(match["clear"] == "True"),
                cc=match["cc"].strip(),
                files=match["files"].strip(),
                run_timestamp=match["ts"].strip(),
            )
            count += 1
    print(f"Migrated {count} run history entries from {log_path}.")


def migrate(
    xlsx_path="database/emailfile.xlsx",
    settings_json_path="src/config/setting.json",
    log_path="logs/invoice_runs.log",
    db_path=DB_PATH,
):
    init_db(db_path)

    client_repo = ClientRepository(db_path)
    settings_repo = SettingsRepository(db_path)
    history_repo = RunHistoryRepository(db_path)

    migrate_clients(xlsx_path, client_repo)
    migrate_settings(settings_json_path, settings_repo)
    migrate_run_history(log_path, history_repo)

    print(f"Migration complete. Database at {db_path}")


if __name__ == "__main__":
    migrate()
