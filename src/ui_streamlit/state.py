import shutil

from src.db.database import backup_quarterly, init_db
from src.db.repositories import ClientRepository, SettingsRepository, RunHistoryRepository, SendLogRepository
from src.logging_config import get_logger

logger = get_logger(__name__)

_initialized = False


def _ensure_initialized():
    global _initialized
    if not _initialized:
        init_db()
        try:
            backup_quarterly()
        except Exception:
            logger.exception("Quarterly database backup failed.")
        _initialized = True


def get_repos():
    _ensure_initialized()
    return ClientRepository(), SettingsRepository(), RunHistoryRepository()


def get_send_log_repo():
    _ensure_initialized()
    return SendLogRepository()


def reset_processing_state(session_state):
    # Temp folders are kept through the Done stage so failed emails can be resent.
    for key in ("input_dir", "temp_dir"):
        path = session_state.get(key)
        if path:
            shutil.rmtree(path, ignore_errors=True)
    for key in ("stage", "doc_type", "processor", "input_dir", "temp_dir",
                "final_list", "unmatched", "summary", "failed_jobs", "report_ready",
                "uploaded_names"):
        session_state.pop(key, None)
    session_state["stage"] = "upload"
