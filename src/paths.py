"""Absolute locations used by the app, independent of the folder it is launched from."""
import os

PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))


def _default_data_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.join(os.path.expanduser("~"), "AppData", "Local")
    return os.path.join(base, "AutoInvoicer")


# Per-machine data folder that survives git pulls, re-clones and launching from another folder.
# AUTOINVOICER_DATA_DIR overrides it (useful for testing).
DATA_DIR = os.environ.get("AUTOINVOICER_DATA_DIR") or _default_data_dir()
DB_PATH = os.path.join(DATA_DIR, "app.db")
BACKUP_DIR = os.path.join(DATA_DIR, "backups")

# Where the database lived before it moved to DATA_DIR; copied over once on first run.
LEGACY_DB_PATH = os.path.join(PROJECT_ROOT, "database", "app.db")

LOG_DIR = os.path.join(PROJECT_ROOT, "logs")
