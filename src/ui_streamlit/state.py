from src.db.database import init_db
from src.db.repositories import ClientRepository, SettingsRepository, RunHistoryRepository

_initialized = False


def get_repos():
    global _initialized
    if not _initialized:
        init_db()
        _initialized = True
    return ClientRepository(), SettingsRepository(), RunHistoryRepository()


def reset_processing_state(session_state):
    for key in ("stage", "doc_type", "processor", "input_dir", "temp_dir",
                "final_list", "unmatched", "summary"):
        session_state.pop(key, None)
    session_state["stage"] = "upload"
