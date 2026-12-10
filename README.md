## Auto-Invoicer

This project is a tool that helps automate the invoicing process. It allows the user to send invoices/statements to clients via email and back up the documents once sent.
This tool does not convert xps to pdf, to do this use https://xpstopdf.com/ and move the downloaded pdf's to the input directory.

# Setup

To set up Auto-Invoicer on a new machine, follow these steps:

1. Clone the repository to your local machine.
2. Create a virtual environment using Python 3.13 and activate it:
   - `py -3.13 -m venv .venv`
   - `.venv\Scripts\activate`
3. Install the required dependencies by running the command `pip install -r requirements.txt`.
4. If migrating from an older installation that used `database/emailfile.xlsx`, `src/config/setting.json`, and `logs/invoice_runs.log`, run the one-time migration:
   - `python -m src.migration.migrate_to_sqlite`

   This populates the database with your clients, settings, and run history.

# Database

The database lives outside the project folder, at `%LOCALAPPDATA%\AutoInvoicer\app.db`
(e.g. `C:\Users\<you>\AppData\Local\AutoInvoicer\app.db`), so it survives `git pull`,
re-cloning, and starting the app from any folder. The path in use is shown at the bottom of the
Home page sidebar.

- **First run:** if that file doesn't exist yet but an older `database/app.db` exists in the
  project folder, it is copied over once.
- **Backups:** the first time the app starts in each calendar quarter it writes
  `%LOCALAPPDATA%\AutoInvoicer\backups\app-<year>Q<n>-<date>.db`. Backups older than one year
  are deleted automatically. To restore, close the app and copy a backup over `app.db`.
5. Start the app (see Usage below) and open the **Settings** page to configure your
   folders, PDF anchor strings, and email provider before processing any documents.

# Usage

1. Open a terminal and navigate to the Auto-Invoicer directory.
2. Activate the virtual environment: `.venv\Scripts\activate`
3. Start the web app: `streamlit run src/ui_streamlit/Home.py`
4. The app opens in your browser with the following pages (left-hand sidebar):
   - **Help** – step-by-step instructions for using the app and an explanation of every
     setting.
   - **Home** – process documents: upload PDFs, review the matched clients/emails, and
     send the documents.
   - **Settings** – configure input/output folders, PDF anchor strings, email provider
     (Outlook or SMTP), CC address, and the email body template.
   - **Clients** – manage customer numbers and their associated email address(es).
   - **Run History** – review past processing runs and how many emails were sent/failed.

For a full walkthrough of the workflow and what each setting does, see the **Help** page
inside the app.

# Logging

Detailed logs (including the reason any email failed to send) are written to
`logs/app.log` in the project folder, in addition to the terminal.
