import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..")))

import streamlit as st

from src.ui_streamlit.state import get_repos

st.set_page_config(page_title="Clients - Auto-Invoicer", page_icon=":busts_in_silhouette:")
st.title("Clients")
st.caption("Manage the customer number to email mapping used to match documents.")

client_repo, _, _ = get_repos()

if "clients_snapshot" not in st.session_state:
    st.session_state.clients_snapshot = [c["customer_number"] for c in client_repo.get_all()]

clients = client_repo.get_all()
rows = [
    {"Customer Number": client["customer_number"], "Emails": ", ".join(client["emails"])}
    for client in clients
]

edited = st.data_editor(rows, num_rows="dynamic", hide_index=True, key="clients_editor")

if st.button("Save changes"):
    edited_customer_numbers = set()

    for row in edited:
        customer_number = row["Customer Number"].strip()
        if not customer_number:
            continue
        emails = [e.strip() for e in row["Emails"].split(",") if e.strip()]
        client_repo.set_emails(customer_number, emails)
        edited_customer_numbers.add(customer_number)

    for customer_number in st.session_state.clients_snapshot:
        if customer_number not in edited_customer_numbers:
            client_repo.delete_client(customer_number)

    st.session_state.clients_snapshot = list(edited_customer_numbers)
    st.success("Clients saved.")
    st.rerun()
