import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..")))

import streamlit as st

from src.ui_streamlit.state import get_repos

st.set_page_config(page_title="Clients - Auto-Invoicer", page_icon=":busts_in_silhouette:")
st.title("Clients")
st.caption(
    "Manage the customer number to email mapping used to match documents. "
    "Changes save as soon as you press **Enter** (or click out of the cell)."
)

client_repo, _, _ = get_repos()

# Bumped after each save so the editor reloads from the database instead of
# re-applying edits that are already saved.
if "clients_editor_version" not in st.session_state:
    st.session_state.clients_editor_version = 0

if st.session_state.pop("clients_saved", False):
    st.toast("Clients saved.")

clients = client_repo.get_all()
saved = {client["customer_number"]: client["emails"] for client in clients}
rows = [
    {"Customer Number": client["customer_number"], "Emails": ", ".join(client["emails"])}
    for client in clients
]

edited = st.data_editor(
    rows,
    num_rows="dynamic",
    hide_index=True,
    key=f"clients_editor_{st.session_state.clients_editor_version}",
)

# Rows without a customer number are still being filled in; leave them alone.
wanted = {}
for row in edited:
    customer_number = (row.get("Customer Number") or "").strip()
    if not customer_number:
        continue
    wanted[customer_number] = [e.strip() for e in (row.get("Emails") or "").split(",") if e.strip()]

if wanted != saved:
    for customer_number, emails in wanted.items():
        if saved.get(customer_number) != emails:
            client_repo.set_emails(customer_number, emails)
    for customer_number in saved:
        if customer_number not in wanted:
            client_repo.delete_client(customer_number)

    st.session_state.clients_editor_version += 1
    st.session_state.clients_saved = True
    st.rerun()
