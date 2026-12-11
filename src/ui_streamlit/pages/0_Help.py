import os
import sys

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "..")))

import streamlit as st

from src.ui_streamlit.branding import page_setup

page_setup("Help", "How the app works, and how to fix common problems.")

st.markdown("""
## How it works

1. **Settings** – configure your input/output folders, how the PDFs are read, and how
   emails are sent. You only need to do this once, or whenever something changes.
2. **Clients** – maintain the list of customer numbers and the email address(es) each
   customer should receive documents at.
3. **Home** – upload your PDFs (invoices or statements). Auto-Invoicer reads each PDF,
   matches it to a customer number, lets you review/edit who it will be sent to, and
   (if email sending is enabled) sends the document by email.
4. **Run History** – a log of past processing runs, including how many emails were sent
   or failed.

If you ever need to convert XPS files to PDF first, use https://xpstopdf.com/ and place
the downloaded PDFs in your input folder.
""")

st.markdown("---")

st.header("Processing a batch of documents")
st.markdown("""
1. Go to **Home** and choose the document type: **invoice** or **statement**.
2. Upload one or more PDF files.
3. Click **Process Documents**. Auto-Invoicer extracts the customer number and totals
   from each PDF using the anchor strings configured in Settings.
4. **Unmatched documents** – if a customer number from a PDF isn't in the Clients list,
   you'll be asked to enter an email address for it on the spot (comma-separate if there
   are multiple). This also saves the email to the Clients list for next time.
5. **Review** – check the customer number, email(s), and total for each document. Untick
   **Send** for anything you don't want emailed (e.g. documents with a zero/negative
   total are unticked by default).
6. Click **Proceed**. If "Send emails" is enabled in Settings, each ticked document is
   emailed and the temporary files are cleaned up. For statements, a report
   (`statement_report.xlsx`) is also generated and offered as a download.
""")

st.markdown("---")

st.header("How emails are sent")
st.markdown("""
- Each document is sent as **one email per customer**, not one per email address.
- The **first** email address on file for a customer is used as the **To** address.
- Any **additional** email addresses for that customer, plus the global **CC address**
  from Settings, are added as **CC** on the same email.
- A document is only sent if the **Send** checkbox is ticked *and* the customer has at
  least one email address on file.
""")

st.markdown("---")

st.header("Settings reference")

st.subheader("Paths")
st.markdown("""
- **Invoice input folder** / **Statement input folder** – default folders Auto-Invoicer
  looks in for PDFs of each document type.
- **Report output folder** – where the statement report (`statement_report.xlsx`) is saved.
""")

st.subheader("PDF Anchor Strings")
st.markdown("""
These tell Auto-Invoicer where to find key values on the page. They should match the
label text that appears immediately before the value in your PDFs:

- **Invoice number label** – the text that precedes the invoice number (e.g. `Invoice #`).
- **Invoice customer number label** – the text that precedes the customer number on
  invoices (e.g. `Customer #`).
- **Statement date label** – the text that precedes the statement date (e.g. `Stmt Date`).
- **Statement customer number label** – the text that precedes the customer number on
  statements (e.g. `Customer No.`).

If processing fails with an error about expected text not being found, double-check
these labels against the actual PDF layout.
""")

st.subheader("Behavior")
st.markdown("""
- **Send emails** – master switch. If unticked, documents are still processed and a
  report can still be generated, but no emails are sent.
- **Clear input files after processing** – deletes the uploaded PDFs from the input
  folder once processing is complete.
- **CC address** – one or more email addresses (comma-separated) that should be CC'd on
  *every* outgoing email, in addition to any extra addresses configured for the customer.
""")

st.subheader("Email Provider")
st.markdown("""
- **Provider** – choose how emails are sent:
  - **outlook** – uses the desktop Outlook application installed on this computer. Pick
    this if you normally send email through the Outlook *app* (not just a website).
    Outlook must be open and signed in on this computer when you process documents.
  - **smtp** – sends emails directly over the internet using your email account's
    server settings, without needing Outlook to be open. Pick this if you use Gmail,
    Yahoo, Office 365 (web), or another webmail provider.

If you're not sure which to pick, try **outlook** first — if Outlook is installed and
you're signed in, it's the simplest option. Otherwise use **smtp**.
""")

st.markdown("#### Setting up SMTP (step by step)")
st.markdown("""
SMTP lets the app send email using your existing email account, the same way your phone
or Outlook app does. You'll need four things from your email provider: a **host**, a
**port**, your **username**, and a **password** (often a special "app password" — see
below).

1. **Find your provider's settings.** Common ones:

| Provider | SMTP host | Port | Use TLS | Username |
|---|---|---|---|---|
| Gmail | `smtp.gmail.com` | `587` | Yes | your full Gmail address |
| Outlook.com / Office 365 | `smtp.office365.com` | `587` | Yes | your full email address |
| Yahoo Mail | `smtp.mail.yahoo.com` | `587` | Yes | your full Yahoo address |

   If your provider isn't listed, search "[your provider] SMTP settings" — every
   provider publishes these.

2. **Create an "app password" if your account uses 2-factor authentication (most do).**
   Most providers (Gmail, Yahoo, Office 365) will **not** accept your normal login
   password for apps like this one. Instead, you generate a separate "app password":
   - **Gmail**: Go to your Google Account → Security → turn on "2-Step Verification" →
     then go to "App passwords". Create one (e.g. name it "Auto-Invoicer") and copy the
     16-character password it gives you.

     **If you don't see "App passwords":**
     - Try going directly to `myaccount.google.com/apppasswords` while signed in — it's
       sometimes missing from the Security menu even when available.
     - Make sure 2-Step Verification shows no outstanding warnings (e.g. add an
       Authenticator app, not just a phone prompt) — Google can hide App Passwords until
       2FA is "fully" set up.
     - If this is a work/school Google account (Workspace), your IT admin must enable
       App Passwords for your organization.
     - Some newer Google accounts don't offer App Passwords at all. If so, switch the
       **Provider** setting to **outlook** instead (requires Outlook desktop, installed
       and signed in) rather than using Gmail SMTP.
   - **Outlook.com / Office 365**: Go to account security settings → "App passwords" →
     create a new one. (Some Office 365 work/school accounts disable this — ask your IT
     admin for SMTP credentials if so.)
   - **Yahoo**: Account Security → "Generate app password".

   If your account does **not** use 2-factor authentication, you can usually use your
   normal email password instead — but turning on 2FA and using an app password is more
   secure and recommended.

3. **Fill in the Settings page:**
   - **SMTP host** – from the table above (e.g. `smtp.gmail.com`).
   - **SMTP port** – usually `587`.
   - **SMTP username** – your full email address.
   - **SMTP password** – the app password from step 2 (or your normal password if you
     don't have 2FA).
   - **Use TLS** – leave this ticked.
   - **SMTP from address (optional)** – leave blank; it will default to your username.

4. **Save**, then process a small test document with **Send emails** enabled and check
   that it arrives. If it fails, open `logs/app.log` — it will tell you exactly what
   went wrong (e.g. "authentication failed" usually means the password is wrong or you
   need an app password).
""")

st.subheader("Email Body Template")
st.markdown("""
The text used as the body of every email. Use `{doc_type}` anywhere you want the word
"invoice" or "statement" to be inserted automatically.
""")

st.markdown("---")

st.header("Clients page")
st.markdown("""
- Each row is one customer: a **Customer Number** and a comma-separated list of
  **Emails**.
- Add a row for a new customer, edit emails for an existing one, or delete a row to
  remove a customer entirely.
- Click **Save changes** to apply edits. Removed rows delete that customer (and its
  emails) from the database.
""")

st.markdown("---")

st.header("Run History page")
st.markdown("""
Shows a record of each processing run: document type, whether emails were sent, how many
succeeded/failed, the CC address used at the time, and which files were processed.
""")

st.markdown("---")

st.header("Troubleshooting")
st.markdown("""
- **"Failed to process one or more PDFs"** – the PDF anchor strings in Settings don't
  match the text in your PDF. Open the PDF and check the exact label text/spacing.
- **Emails failing to send** – check `logs/app.log` in the application folder for the
  full error, including the address(es) involved and the reason (e.g. authentication
  failure, missing attachment, Outlook not running).
- **A customer's documents are never sent** – make sure the customer has at least one
  email address on the Clients page and that **Send** is ticked during Review.
""")
