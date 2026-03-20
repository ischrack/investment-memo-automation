# Investment Memo Automation — Setup Guide

This script generates Investment Memo Google Docs for Discovery Capital Ignite
portfolio companies. It reads company data from two Google Sheets, merges it
into a template Doc, and saves one output Doc per company to a Drive folder.

Everything runs inside Google Workspace — no Python, no installs, no Colab.

---

## Before You Start

You will need the following things ready. Gather their URLs before beginning:

| Thing needed | Where to get it |
|---|---|
| The **Salesforce data sheet** | A Google Sheet with Salesforce export data |
| The **Google Forms responses sheet** | A Google Sheet with survey form responses |
| The **Investment Memo template Doc** | The Google Doc used as the memo template |
| The **output folder** | A Google Drive folder where finished memos will be saved |
| The **Company List sheet** | The Google Sheet where you will run the script from |

---

## One-Time Setup

### Step 1 — Open the Company List Sheet

Open the Google Sheet that will serve as your control center. This is the
sheet where you type company names and click the button to generate memos.

### Step 2 — Create the Config tab

At the bottom of the sheet, click the **+** button to add a new tab.
Name it exactly: `Config`

In the Config tab, set up two columns like this:

| Column A (do not edit) | Column B (fill in your values) |
|---|---|
| `SALESFORCE_SHEET_ID` | *(paste Salesforce sheet URL or ID)* |
| `SALESFORCE_TAB_NAME` | *(name of the tab in that sheet, e.g. Sheet1)* |
| `FORMS_SHEET_ID` | *(paste Forms responses sheet URL or ID)* |
| `FORMS_TAB_NAME` | *(name of the tab, often "Form Responses 1")* |
| `TEMPLATE_DOC_ID` | *(paste template Doc URL or ID)* |
| `OUTPUT_FOLDER_ID` | *(paste output folder URL or ID)* |

**Do not edit Column A.** Only fill in Column B values.

The script accepts both full URLs and bare IDs — either one works.

#### How to find the IDs

- **Google Sheet ID:** Open the sheet. Copy the URL. The ID is the long string
  between `/d/` and `/edit`:
  `docs.google.com/spreadsheets/d/`**`THIS_PART`**`/edit`

- **Google Doc ID:** Open the Doc. Copy the URL. Same pattern:
  `docs.google.com/document/d/`**`THIS_PART`**`/edit`

- **Google Drive folder ID:** Open the folder in Drive. Copy the URL.
  The ID is the string after `/folders/`:
  `drive.google.com/drive/folders/`**`THIS_PART`**

### Step 3 — Create the Company List tab

Rename the first tab (or create a new one) and name it exactly: `Company List`

In row 1, add these headers across columns A through F:

| A | B | C | D | E | F |
|---|---|---|---|---|---|
| Company Name | Output File | Last Run By | Timestamp | Last Run: | *(auto-filled)* |

Row 1 is the header row. Company names go in Column A starting at row 2.
Columns B, C, D, and F are filled automatically by the script — do not edit them.

### Step 4 — Add the script

1. In the Company List sheet, click **Extensions** → **Apps Script**
2. A new tab opens with a code editor. Delete any existing code in the editor.
3. Open the file `InvestmentMemo.gs` (provided alongside this guide).
4. Select all the code and paste it into the Apps Script editor.
5. Click the **Save** button (floppy disk icon) at the top.
6. Close the Apps Script tab to return to your sheet.

### Step 5 — Add the Run button

1. In the Company List sheet, click **Insert** → **Drawing**
2. Draw a rectangle shape and type `Generate Memos` inside it
3. Click **Save and Close** — the drawing appears in the sheet
4. Click the three dots (⋮) on the drawing → **Assign script**
5. Type `runMemoGeneration` (exactly as written) and click **OK**

The button is now set up.

---

## Running the Script

### Each time you want to generate memos

1. Open the Company List sheet
2. In Column A (starting at row 2), type one company name per row
3. Company names must match the **Account Name** column in the Salesforce sheet
   exactly (matching is case-insensitive, so capitalization does not matter)
4. Click the **Generate Memos** button

**First time only:** Google will show a permissions popup asking you to authorize
the script. Click **Review permissions** → choose your Google account → click
**Allow**. This only happens once.

5. Wait for the script to finish — a summary popup will appear showing how many
   memos succeeded, were skipped, or had errors
6. Finished memos appear in the output folder you configured
7. Column B in the sheet becomes a clickable link to each generated Doc

---

## Config Tab Reference

| Parameter | What to put here |
|---|---|
| `SALESFORCE_SHEET_ID` | URL or ID of the Google Sheet containing your Salesforce export. The script uses the **Account Name** column to match companies. |
| `SALESFORCE_TAB_NAME` | The exact name of the tab (worksheet) inside that sheet. Check the tab at the bottom of the spreadsheet. |
| `FORMS_SHEET_ID` | URL or ID of the Google Sheet containing Google Forms survey responses. The script uses the **Company Name** column to match companies. If a company has multiple submissions, the most recent one (by Timestamp) is used. |
| `FORMS_TAB_NAME` | The exact name of the tab inside the Forms sheet. Often "Form Responses 1" — check the tab at the bottom. |
| `TEMPLATE_DOC_ID` | URL or ID of the Investment Memo Google Doc template. The script copies this Doc for each company and fills in the placeholders. |
| `OUTPUT_FOLDER_ID` | URL or ID of the Google Drive folder where finished memos are saved. The folder must already exist. |

---

## What the Script Does (overview)

For each company name in Column A, the script:

1. Looks up that company's data in the Salesforce sheet (by Account Name)
2. Looks up the most recent survey response in the Forms sheet (by Company Name)
3. Makes a copy of the template Doc named `CompanyName_Investment_Memo_YYYY-MM-DD`
4. Fills in all the placeholder tags with real data
5. Highlights any fields that still need manual analyst input in yellow
6. Saves the finished Doc to the output folder
7. Writes a link to the Doc in Column B of the Company List sheet

If the same company is run again on the same day, the output file gets a `-V2`,
`-V3`, etc. suffix to avoid overwriting the earlier version.

---

## Troubleshooting

**Column B shows "ERROR: Not found in Salesforce"**
The company name in Column A does not match any Account Name in the Salesforce
sheet. Check spelling. The match is case-insensitive but must otherwise be exact
(no extra spaces, no punctuation differences).

**Permissions error / "You do not have access"**
Re-run the script and re-approve the permissions popup, or check that:
- The template Doc is shared with your Google account (at least View access)
- The output folder is shared with your Google account (at least Edit access)
- The Salesforce and Forms sheets are accessible to your account

**"Tab 'Form Responses 1' not found"** (or similar)
The tab name in your Config does not match the actual tab name in the sheet.
Open the relevant sheet and look at the tab names at the bottom. Copy the name
exactly (including capitalization and spaces) into the Config tab.

**"Sheet 'Config' not found"**
Create the Config tab as described in Step 2 above. The tab name must be
exactly `Config` (capital C).

**Memos are generating but some fields show "N/A"**
The column name in the sheet does not match what the script expects. Column
names in the Salesforce and Forms sheets must match exactly (including
capitalization, spacing, and special characters). Compare against the mapping
table in CLAUDE.md.

**The script seems to hang / takes a long time**
This is normal for large company lists — each memo requires copying a Doc and
making several API calls. Google Apps Script has a 6-minute execution limit.
If you have many companies, run them in batches by leaving some rows blank
between runs.
