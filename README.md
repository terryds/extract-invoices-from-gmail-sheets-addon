# Extract Invoices from Gmail (Sheets Add-on)

A Google Apps Script + Sheets sidebar that searches your Gmail inbox for invoice or receipt emails, extracts key fields with OpenAI, and lets you insert the structured data or download it as CSV.

## Features
- Gmail date-range search (invoice or receipt subjects).
- OpenAI-powered parsing for date, vendor, description, amount, and currency.
- Save & reuse your OpenAI API key via `UserProperties`.
- Insert results directly into the active sheet or download a CSV.
- Built entirely with Apps Script, so nothing to deploy outside Google Workspace.

## Prerequisites
- A Google account with access to Gmail and Google Sheets.
- An OpenAI API key with access to `gpt-4o-mini` (or compatible) chat completions.
- (Optional) [`@google/clasp`](https://github.com/google/clasp) CLI if you prefer local development.

## Option A: Copy the Ready-to-Use Sheet (Fastest)
1. Open this copyable spreadsheet: https://docs.google.com/spreadsheets/d/1eUvtunh2jXUbpDb29a-eotm9JR7lEZIzlwtI2lfDTe8/copy
2. Click **Make a copy**. Google Sheets will duplicate the file into your Drive, including the bound Apps Script project.
3. Refresh the sheet, then allow the add-on to run when prompted (first run requires OAuth scopes for Gmail/Sheets).
4. Open **Extensions → Gmail Invoice Parser → Open Gmail Invoice Parser** to launch the sidebar.
5. Enter your OpenAI API key once and click **Save API Key**, then run your first extraction.

## Option B: Deploy with `clasp` (For Local Editing)
1. Clone this repo and install clasp if you have not already:
   ```bash
   git clone <your-fork-or-clone-url>
   cd extract-invoices-from-gmail-sheets-addon
   npm install -g @google/clasp   # optional if already installed
   clasp login
   ```
2. Create a new Sheets-bound script container (automatically spins up a new spreadsheet) and link it:
   ```bash
   clasp create-script --type sheets
   ```
3. Push the local sources to the Apps Script project:
   ```bash
   clasp push
   ```
4. Open the linked sheet (`clasp open` or via the Apps Script editor) and authorize the script the first time it runs.
5. Edit `Code.gs` / `Sidebar.html` locally and run `clasp push` whenever you want to update the remote project. Use `clasp pull` if you edit in the online editor.

## Using the Sidebar
1. In Sheets, go to **Extensions → Gmail Invoice Parser → Open Gmail Invoice Parser**.
2. Pick a date range and either paste a fresh OpenAI API key or reuse the one you saved earlier.
3. Click **Process Invoices**. After processing you can:
   - Click **Insert to Sheets** to append rows in the active sheet.
   - Use **Download CSV** for an offline copy.
4. Status updates explain how many threads/emails were scanned, how many invoices were extracted, and any errors encountered.

## Development Notes
- `Code.gs` contains all server-side Apps Script functions, including Gmail search, OpenAI calls, CSV generation, and property storage helpers.
- `Sidebar.html` defines the UI, loader, and client-side handlers that call into server functions via `google.script.run`.
- `appsscript.json` holds the manifest (scopes, runtime settings). Update scopes if you add new services.
- Run unit tests (if added later) or manual flows from the Apps Script editor’s **Run** menu before pushing changes.

## Support
Questions or ideas? Email [einvoiceparser@terrydjony.com](mailto:einvoiceparser@terrydjony.com).

