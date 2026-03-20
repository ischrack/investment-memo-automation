# Investment Memo Automation

A Google Apps Script that automates generation of investment memo Google Docs
for portfolio companies. Reads company data from two Google Sheets, merges it
into a Doc template, and saves one output Doc per company to a specified Drive
folder — all within Google Workspace, with no external dependencies or installs.

---

## How it works

1. A user adds company names to a **Company List** Google Sheet
2. They click a **Generate Memos** button linked to the script
3. For each company, the script:
   - Looks up the company's data across two source sheets
   - Copies a Google Doc template
   - Fills in all placeholder tags with the company's data
   - Highlights fields that require manual analyst input in yellow
   - Saves the finished Doc to a configured output folder
   - Writes a clickable link back to the sheet

Same-day re-runs append `-V2`, `-V3`, etc. to avoid overwriting prior output.

---

## Files

| File | Purpose |
|---|---|
| `InvestmentMemo.gs` | The complete Apps Script — paste this into the script editor |
| `SETUP.md` | Step-by-step setup instructions for non-technical users |

---

## Data sources

The script reads from two Google Sheets configured in a **Config** tab:

- **Source sheet 1** — exported CRM data (joined on company name)
- **Source sheet 2** — survey/form responses (joined on company name; deduplicated by most recent submission timestamp)

All configuration (sheet IDs, tab names, template Doc ID, output folder ID)
lives in the Config tab — no credentials or sensitive values are hardcoded in
the script.

---

## Setup

See **SETUP.md** for full instructions. The short version:

1. Open the Company List Google Sheet → **Extensions → Apps Script**
2. Paste the contents of `InvestmentMemo.gs` and save
3. Fill in the **Config** tab with your sheet/doc/folder IDs
4. Draw a button and assign it to `runMemoGeneration`

Full URL and bare ID formats are both accepted in the Config tab.

---

## Requirements

- A Google account with access to the source sheets, template Doc, and output folder
- No installs, no APIs to enable, no service account keys — standard Google Workspace permissions only

---

## Notes

- The script uses only Google Workspace APIs (Sheets, Docs, Drive) and runs entirely under the credentials of whoever clicks the button
- No data leaves Google's infrastructure
- The template, source sheets, and output folder are referenced by ID only — swap them out in the Config tab to adapt the script to a different use case
