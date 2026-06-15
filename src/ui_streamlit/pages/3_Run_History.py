import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..")))

import pandas as pd
import streamlit as st

from src.ui_streamlit.state import get_repos

st.set_page_config(page_title="Run History - Auto-Invoicer", page_icon=":scroll:")
st.title("Run History")

_, _, history_repo = get_repos()

doc_type = st.selectbox("Document type", ["All", "invoice", "statement"])
filter_type = None if doc_type == "All" else doc_type

runs = history_repo.get_all(document_type=filter_type)

if not runs:
    st.info("No runs recorded yet.")
else:
    st.dataframe(pd.DataFrame(runs), hide_index=True)
