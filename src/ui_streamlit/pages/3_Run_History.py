import datetime
import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..")))

import pandas as pd
import streamlit as st

from src.ui_streamlit.branding import page_setup

from src.ui_streamlit.state import get_repos


def local_time(utc_text):
    """Stored times are UTC; convert each one with its own date's DST offset."""
    try:
        utc = datetime.datetime.strptime(utc_text, "%Y-%m-%d %H:%M:%S").replace(tzinfo=datetime.timezone.utc)
    except (TypeError, ValueError):
        return utc_text
    return utc.astimezone().strftime("%Y-%m-%d %H:%M")

page_setup("Run history", "Every processing run, with how many emails were sent or failed.", layout="wide")

_, _, history_repo = get_repos()

doc_type = st.selectbox("Document type", ["All", "invoice", "statement"])
filter_type = None if doc_type == "All" else doc_type

runs = history_repo.get_all(document_type=filter_type)

if not runs:
    st.info("No runs recorded yet.")
else:
    df = pd.DataFrame(runs)
    df["run_timestamp"] = df["run_timestamp"].map(local_time)
    df["documents"] = df["documents"].fillna("")
    df["notes"] = df["notes"].fillna("")
    df = df.rename(columns={
        "run_timestamp": "Run time",
        "document_type": "Type",
        "documents": "Invoice # / Statement",
        "emails_sent": "Sent",
        "emails_failed": "Failed",
        "files": "Uploaded files",
        "send_email": "Email on",
        "clear_inputs": "Cleared inputs",
        "cc": "CC",
        "notes": "Notes",
    })
    columns = ["Run time", "Type", "Invoice # / Statement", "Sent", "Failed", "Notes",
               "Uploaded files", "CC", "Email on", "Cleared inputs"]
    st.dataframe(df[[col for col in columns if col in df.columns]], hide_index=True)
