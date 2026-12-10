import datetime
import glob
import os
import re
import sqlite3

from src.logging_config import get_logger
from src.paths import BACKUP_DIR, DB_PATH, LEGACY_DB_PATH

SCHEMA_PATH = os.path.join(os.path.dirname(__file__), "schema.sql")
BACKUP_RETENTION_DAYS = 365

logger = get_logger(__name__)


def get_connection(db_path=DB_PATH):
    os.makedirs(os.path.dirname(db_path), exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def _copy_db(src_path, dest_path):
    """Consistent copy of a SQLite file using the online backup API."""
    os.makedirs(os.path.dirname(dest_path), exist_ok=True)
    src = sqlite3.connect(src_path)
    dest = sqlite3.connect(dest_path)
    try:
        src.backup(dest)
    finally:
        dest.close()
        src.close()


def seed_from_legacy(db_path=DB_PATH, legacy_path=LEGACY_DB_PATH):
    """On first run on a machine, copy the old in-repo database into the data folder."""
    if os.path.exists(db_path) or not os.path.exists(legacy_path):
        return False
    _copy_db(legacy_path, db_path)
    logger.info(f"Copied legacy database {legacy_path} to {db_path}.")
    return True


def init_db(db_path=DB_PATH):
    if db_path == DB_PATH:
        seed_from_legacy(db_path)
    conn = get_connection(db_path)
    try:
        with open(SCHEMA_PATH, "r") as f:
            conn.executescript(f.read())
        _migrate(conn)
        conn.commit()
    finally:
        conn.close()
    logger.info(f"Using database at {db_path}.")


def _migrate(conn):
    """Adds columns introduced after a database was first created."""
    run_columns = {row["name"] for row in conn.execute("PRAGMA table_info(run_history)")}
    if "documents" not in run_columns:
        conn.execute("ALTER TABLE run_history ADD COLUMN documents TEXT")


_BACKUP_NAME = re.compile(r"app-(\d{4})Q([1-4])-(\d{8})\.db$")


def backup_quarterly(db_path=DB_PATH, backup_dir=BACKUP_DIR, today=None):
    """
    Makes one backup per calendar quarter (the first time this runs in a new quarter)
    and deletes backups older than BACKUP_RETENTION_DAYS. Returns the new backup path or None.
    """
    today = today or datetime.date.today()
    if not os.path.exists(db_path):
        return None

    os.makedirs(backup_dir, exist_ok=True)
    quarter = (today.month - 1) // 3 + 1
    created = None
    if not glob.glob(os.path.join(backup_dir, f"app-{today.year}Q{quarter}-*.db")):
        created = os.path.join(backup_dir, f"app-{today.year}Q{quarter}-{today:%Y%m%d}.db")
        _copy_db(db_path, created)
        logger.info(f"Quarterly database backup written to {created}.")

    cutoff = today - datetime.timedelta(days=BACKUP_RETENTION_DAYS)
    for path in os.listdir(backup_dir):
        match = _BACKUP_NAME.match(path)
        if not match:
            continue
        made_on = datetime.datetime.strptime(match.group(3), "%Y%m%d").date()
        if made_on < cutoff:
            os.remove(os.path.join(backup_dir, path))
            logger.info(f"Deleted database backup {path} (older than {BACKUP_RETENTION_DAYS} days).")

    return created
