# %%
# ── CELL 4: USER CONFIGURATION ───────────────────────────────────────────────
# ════════════════════════════════════════════════════════════════════════════════
# USER CONFIGURATION — Edit these values, then run this cell
# ════════════════════════════════════════════════════════════════════════════════
#
# HOW TO FIND YOUR FILE PATHS
# ─────────────────────────────────────────────────────────────────────────────
# 1. After running Cell 3, click the 📁 Files icon in the left sidebar.
# 2. Navigate to drive > MyDrive to browse your Google Drive.
# 3. Right-click any file and choose "Copy path".
# 4. Paste the copied path into the matching variable below.
#
# SUPPORTED FILE TYPES
# ─────────────────────────────────────────────────────────────────────────────
# Google-native files work directly — no downloading or converting needed:
#   .gsheet  →  read via Google Sheets API (gspread)
#   .gdoc    →  exported to .docx via Drive API automatically
#   .xlsx / .txt  →  read directly from Drive as usual
# ════════════════════════════════════════════════════════════════════════════════

# Path to the Salesforce data file on your Google Drive.
# Accepts: .gsheet (Google Sheet) or .xlsx
# 📁 Right-click the file in the Files panel → "Copy path" → paste here.
SALESFORCE_FILE = '/content/drive/MyDrive/'

# Path to the Word template on your Google Drive.
# Accepts: .gdoc (Google Doc) or .docx
# 📁 Right-click the file in the Files panel → "Copy path" → paste here.
TEMPLATE_FILE = '/content/drive/MyDrive/'

# Folder where output .docx files will be saved.
# 📁 Right-click the folder in the Files panel → "Copy path" → paste here.
# The folder will be created automatically if it does not exist yet.
OUTPUT_FOLDER = '/content/drive/MyDrive/'

# Path to the company list file on your Google Drive.
# Accepts: .gsheet (Google Sheet), .xlsx, or .txt (one company per line)
# 📁 Right-click the file in the Files panel → "Copy path" → paste here.
COMPANY_LIST_FILE = '/content/drive/MyDrive/'

# Google Forms responses sheet. Two options:
#   Option A — paste a path to the .gsheet file, same as above
#   Option B — paste the raw Sheet ID from the URL:
#              docs.google.com/spreadsheets/d/ <<<PASTE_THIS_PART>>> /edit
GOOGLE_SHEET_ID = 'YOUR_GOOGLE_SHEET_ID_OR_GSHEET_PATH_HERE'

# Name of the worksheet tab inside that Google Sheet (check the tab at the
# bottom of the spreadsheet — it is often "Form Responses 1").
GOOGLE_SHEET_TAB = 'Form Responses 1'

# ════════════════════════════════════════════════════════════════════════════════
