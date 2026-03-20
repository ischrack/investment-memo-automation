import os
import re
import copy
import json
import pandas as pd
from datetime import date
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from googleapiclient.discovery import build

# %%
# ── CELL 4: USER CONFIGURATION ───────────────────────────────────────────────
SALESFORCE_FILE    = '/content/drive/MyDrive/Resources/Gems/Jackies Project/TestRun/Hypothetical_Salesforce_Data.gsheet'
TEMPLATE_FILE      = '/content/drive/MyDrive/Resources/Gems/Jackies Project/TestRun/Investment Memo Gemini Output: Discovery Capital Ignite.gdoc'
OUTPUT_FOLDER      = '/content/drive/MyDrive/Resources/Gems/Jackies Project/TestRun/TestOutput'
COMPANY_LIST_FILE  = '/content/drive/MyDrive/Resources/Gems/Jackies Project/TestRun/Company List.gsheet'
GOOGLE_SHEET_ID    = '/content/drive/MyDrive/Resources/Gems/Jackies Project/TestRun/Hypothetical_Startup_Application_Data.gsheet'
GOOGLE_SHEET_TAB   = 'Hypothetical_Startup_Application_Data'

# %%
# ── CELL 4b: Path Validation ──────────────────────────────────────────────────
# Checks that every required file exists and is reachable before loading data.
# Fix any ✗ lines before proceeding.

_errors = []

# File types accepted per variable
_ACCEPTED = {
    'SALESFORCE_FILE':   ['.gsheet', '.xlsx', '.xls'],
    'TEMPLATE_FILE':     ['.gdoc',   '.docx'],
    'COMPANY_LIST_FILE': ['.gsheet', '.xlsx', '.xls', '.txt'],
}

def _drive_id_from_path(mounted_path):
    """
    Resolve a Colab-mounted Drive path to a Google Drive file ID using the
    Drive API.  Works for any file type (.gsheet, .gdoc, .xlsx, etc.).

    Colab's FUSE driver presents Google Workspace files as opaque placeholder
    files — their on-disk content is not reliably readable JSON.  The only
    robust way to obtain the underlying Drive ID is to traverse the folder
    hierarchy via the API.

    Path format expected:  /content/drive/MyDrive/Folder/Sub/Filename.ext
    The filename in Drive is the basename *without* the mounted extension.
    """
    drive_svc = build('drive', 'v3', credentials=creds)

    prefix = '/content/drive/MyDrive/'
    if not mounted_path.startswith(prefix):
        raise ValueError(f"Path must start with {prefix!r}")
    rel_path = mounted_path[len(prefix):]

    parts        = rel_path.split('/')
    folder_parts = parts[:-1]
    # Drive stores the file under its display name (no .gsheet / .gdoc suffix)
    file_display_name = os.path.splitext(parts[-1])[0]

    # Walk down the folder hierarchy
    parent_id = 'root'
    for folder_name in folder_parts:
        esc = folder_name.replace("'", "\\'")
        res = drive_svc.files().list(
            q=(f"name='{esc}' and '{parent_id}' in parents and "
               f"mimeType='application/vnd.google-apps.folder' and trashed=false"),
            fields='files(id)',
            pageSize=10,
        ).execute()
        items = res.get('files', [])
        if not items:
            raise FileNotFoundError(f"Drive folder not found: '{folder_name}'")
        parent_id = items[0]['id']

    # Find the file in the deepest folder
    esc_name = file_display_name.replace("'", "\\'")
    res = drive_svc.files().list(
        q=f"name='{esc_name}' and '{parent_id}' in parents and trashed=false",
        fields='files(id, name, mimeType)',
        pageSize=10,
    ).execute()
    items = res.get('files', [])
    if not items:
        raise FileNotFoundError(f"File not found in Drive: '{file_display_name}'")
    return items[0]['id']


def _check_file(label, path):
    ext      = os.path.splitext(path)[1].lower()
    accepted = _ACCEPTED.get(label, [])

    if not os.path.exists(path):
        print(f"  ✗  {label} NOT FOUND: {path}")
        _errors.append(label)
        return

    if accepted and ext not in accepted:
        print(f"  ✗  {label}: unsupported file type '{ext}'")
        print(f"       Expected one of: {accepted}")
        _errors.append(label)
        return

    if ext in ('.gsheet', '.gdoc'):
        try:
            file_id = _drive_id_from_path(path)
            kind = 'Google Sheet' if ext == '.gsheet' else 'Google Doc'
            print(f"  ✓  {label}: {path}")
            print(f"       ({kind}, Drive ID: {file_id[:12]}...)")
        except Exception as e:
            print(f"  ✗  {label}: could not find file in Drive — {e}")
            _errors.append(label)
        return

    print(f"  ✓  {label}: {path}")


def _check_sheet_id(label, value):
    """Accept either a raw Sheet ID string or a path to a .gsheet file."""
    if value.startswith('/'):
        ext = os.path.splitext(value)[1].lower()
        if ext != '.gsheet':
            print(f"  ✗  {label}: path must point to a .gsheet file (got '{ext}')")
            _errors.append(label)
            return
        if not os.path.exists(value):
            print(f"  ✗  {label} NOT FOUND: {value}")
            _errors.append(label)
            return
        try:
            file_id = _drive_id_from_path(value)
            print(f"  ✓  {label}: {value}")
            print(f"       (Google Sheet, Drive ID: {file_id[:12]}...)")
        except Exception as e:
            print(f"  ✗  {label}: could not find file in Drive — {e}")
            _errors.append(label)
    else:
        if len(value) < 20 or 'YOUR_GOOGLE' in value:
            print(f"  ✗  {label}: looks like a placeholder — paste your real Sheet ID or .gsheet path")
            _errors.append(label)
            return
        print(f"  ✓  {label}: {value[:12]}... (raw Sheet ID)")


def _check_folder(label, path):
    if os.path.exists(path):
        print(f"  ✓  {label}: {path}")
    else:
        try:
            os.makedirs(path, exist_ok=True)
            print(f"  ✓  {label}: created {path}")
        except Exception as e:
            print(f"  ✗  {label} could not be created: {path}  ({e})")
            _errors.append(label)


print("Validating configuration...")
print()
_check_file    ("SALESFORCE_FILE",   SALESFORCE_FILE)
_check_file    ("TEMPLATE_FILE",     TEMPLATE_FILE)
_check_file    ("COMPANY_LIST_FILE", COMPANY_LIST_FILE)
_check_sheet_id("GOOGLE_SHEET_ID",   GOOGLE_SHEET_ID)
_check_folder  ("OUTPUT_FOLDER",     OUTPUT_FOLDER)

print()
if _errors:
    raise ValueError(
        f"Configuration error — fix the item(s) above and re-run Cell 4 + 4b: {_errors}"
    )
else:
    print("All paths OK. Ready to run Cell 5 onward.")

# %%
# ── CELL 5: Load data ────────────────────────────────────────────────────────

# ── Helper functions for Google-native file formats ───────────────────────────
# _drive_id_from_path() is defined in Cell 4b and available here.

def _resolve_sheet_id(value):
    """
    Return a usable Google Sheet ID from either:
      - a path to a .gsheet pointer file  (starts with '/')
      - a raw Sheet ID string
    """
    if value.startswith('/'):
        return _drive_id_from_path(value)
    return value

def _load_spreadsheet_as_df(path, worksheet_index=0):
    """
    Load a spreadsheet into a DataFrame regardless of format.
      .gsheet  →  Drive API lookup → gspread
      .xlsx / .xls  →  pandas read_excel
    """
    ext = os.path.splitext(path)[1].lower()
    if ext == '.gsheet':
        sheet_id = _drive_id_from_path(path)
        ws = gc.open_by_key(sheet_id).get_worksheet(worksheet_index)
        return pd.DataFrame(ws.get_all_records())
    else:
        return pd.read_excel(path, dtype=str)

def _load_company_list(path):
    """
    Load company names from:
      .gsheet  →  first column of first worksheet via Drive API + gspread
      .xlsx    →  first column via pandas
      .txt     →  one name per line
    """
    ext = os.path.splitext(path)[1].lower()
    if ext == '.txt':
        with open(path) as f:
            return [line.strip() for line in f if line.strip()]
    elif ext == '.gsheet':
        sheet_id = _drive_id_from_path(path)
        ws = gc.open_by_key(sheet_id).get_worksheet(0)
        records = ws.get_all_values()  # list of rows as lists
        if not records:
            return []
        col = [row[0].strip() for row in records if row]
        if col and col[0].lower() in ('company name', 'company', 'name'):
            col = col[1:]
        return [name for name in col if name]
    else:
        df = pd.read_excel(path, header=None, dtype=str)
        col = df.iloc[:, 0].str.strip()
        if col.iloc[0].lower() in ('company name', 'company', 'name'):
            col = col.iloc[1:]
        return col.dropna().tolist()

def _export_gdoc_to_tmp_docx(path):
    """
    Export a .gdoc to a temporary .docx via the Google Drive API.
    Returns the local /tmp path of the exported file.
    """
    doc_id = _drive_id_from_path(path)
    drive_svc = build('drive', 'v3', credentials=creds)
    content = drive_svc.files().export_media(
        fileId=doc_id,
        mimeType='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    ).execute()
    tmp_path = '/tmp/investment_memo_template.docx'
    with open(tmp_path, 'wb') as f:
        f.write(content)
    return tmp_path

# ── Load Salesforce data ───────────────────────────────────────────────────────
print("Loading Salesforce data...")
sf_df = _load_spreadsheet_as_df(SALESFORCE_FILE)
sf_df = sf_df.astype(str).fillna('N/A')
sf_df['Account Name'] = sf_df['Account Name'].str.strip()
print(f"  Loaded {len(sf_df)} Salesforce rows.")

# ── Load Google Forms data ─────────────────────────────────────────────────────
print("Loading Google Forms data...")
forms_sheet_id = _resolve_sheet_id(GOOGLE_SHEET_ID)
forms_ws = gc.open_by_key(forms_sheet_id).worksheet(GOOGLE_SHEET_TAB)
forms_df = pd.DataFrame(forms_ws.get_all_records())
forms_df['Timestamp'] = pd.to_datetime(forms_df['Timestamp'], errors='coerce')
# Deduplicate: keep most recent submission per company
forms_df = forms_df.sort_values('Timestamp', ascending=False)
forms_df = forms_df.drop_duplicates(subset='Company Name', keep='first')
forms_df = forms_df.astype(str).fillna('N/A')
forms_df['Company Name'] = forms_df['Company Name'].str.strip()
print(f"  Loaded {len(forms_df)} unique Google Forms rows (after dedup).")

# ── Load company list ──────────────────────────────────────────────────────────
print("Loading company list...")
company_list = _load_company_list(COMPANY_LIST_FILE)
print(f"  Loaded {len(company_list)} companies to process.")

# ── Resolve template to a local .docx path ────────────────────────────────────
# If TEMPLATE_FILE is a .gdoc, export it once to /tmp before the loop.
# The loop opens a fresh Document() from this path for each company.
print("Resolving template...")
_tmpl_ext = os.path.splitext(TEMPLATE_FILE)[1].lower()
if _tmpl_ext == '.gdoc':
    template_local_path = _export_gdoc_to_tmp_docx(TEMPLATE_FILE)
    print(f"  Exported Google Doc template → {template_local_path}")
else:
    template_local_path = TEMPLATE_FILE
    print(f"  Template: {template_local_path}")

# %%
# ── CELL 6: Core replacement functions ───────────────────────────────────────

HIGHLIGHT_TAG = '[Insert recent accomplishments and traction]'


def _fmt_currency(val):
    """
    Format a numeric value as a dollar amount (e.g. 800000 → $800,000).
    Returns the original string unchanged if the value cannot be parsed as a
    number (e.g. 'N/A', empty string).
    """
    try:
        return f"${int(float(str(val).replace(',', ''))):,}"
    except (ValueError, TypeError):
        return str(val)


def replace_in_paragraph(paragraph, replacement_map):
    """
    Safely replace placeholder tags in a paragraph, handling tags split across runs.
    Copies font properties from the first run of the paragraph.

    NOTE: HIGHLIGHT_TAG is intentionally excluded from replacement_map — it is
    handled by apply_yellow_highlight_to_remaining_tags() as a separate pass.
    """
    # Concatenate all run texts to get the full paragraph text
    full_text = ''.join(run.text for run in paragraph.runs)

    # Check for any matching placeholder
    replaced = False
    for tag, value in replacement_map.items():
        if tag in full_text:
            full_text = full_text.replace(tag, str(value))
            replaced = True

    if not replaced:
        return

    # Save font properties from first run (if any)
    first_run   = paragraph.runs[0] if paragraph.runs else None
    font_name   = first_run.font.name  if first_run else None
    font_size   = first_run.font.size  if first_run else None
    font_bold   = first_run.bold       if first_run else None
    font_italic = first_run.italic     if first_run else None
    font_color  = None
    if first_run and first_run.font.color and first_run.font.color.type:
        try:
            font_color = first_run.font.color.rgb
        except Exception:
            pass

    # Clear all runs by setting their text to empty
    for run in paragraph.runs:
        run.text = ''

    # Write replacement text into the first run (or add a new run if none exist)
    if paragraph.runs:
        target_run = paragraph.runs[0]
        target_run.text = full_text
    else:
        target_run = paragraph.add_run(full_text)

    # Restore font properties
    if font_name:
        target_run.font.name = font_name
    if font_size:
        target_run.font.size = font_size
    if font_bold is not None:
        target_run.bold = font_bold
    if font_italic is not None:
        target_run.italic = font_italic
    if font_color:
        target_run.font.color.rgb = font_color


def apply_replacements(doc, replacement_map):
    """Apply replacements to all paragraphs and table cells in the document."""
    # Top-level paragraphs
    for para in doc.paragraphs:
        replace_in_paragraph(para, replacement_map)

    # Table cells
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    replace_in_paragraph(para, replacement_map)


def _insert_para_after(ref_para, text, copy_fmt_from=None):
    """
    Insert a new paragraph immediately after ref_para in the XML tree.
    Optionally copies paragraph formatting (pPr, including numPr bullet style)
    from copy_fmt_from (a Paragraph object).
    Returns the new paragraph's XML element.
    """
    new_p = OxmlElement('w:p')
    if copy_fmt_from is not None:
        src_pPr = copy_fmt_from._element.find(qn('w:pPr'))
        if src_pPr is not None:
            new_p.append(copy.deepcopy(src_pPr))
    new_r = OxmlElement('w:r')
    new_t = OxmlElement('w:t')
    new_t.text = text
    new_r.append(new_t)
    new_p.append(new_r)
    ref_para._element.addnext(new_p)
    return new_p


def _insert_para_before(ref_para, text='', copy_fmt_from=None):
    """
    Insert a new paragraph immediately before ref_para in the XML tree.
    Optionally copies paragraph formatting (pPr) from copy_fmt_from.
    text defaults to empty string (blank paragraph).
    """
    new_p = OxmlElement('w:p')
    if copy_fmt_from is not None:
        src_pPr = copy_fmt_from._element.find(qn('w:pPr'))
        if src_pPr is not None:
            new_p.append(copy.deepcopy(src_pPr))
    if text:
        new_r = OxmlElement('w:r')
        new_t = OxmlElement('w:t')
        new_t.text = text
        new_r.append(new_t)
        new_p.append(new_r)
    ref_para._element.addprevious(new_p)


def apply_financing_blocks(doc, sf_row, forms_row):
    """
    Write the three multi-field financing blocks as real paragraphs in the
    document, one line per paragraph.

    Each block tag is located in a table cell.  The tag paragraph's text is
    replaced with the first line of the block (with bullet formatting applied);
    subsequent lines are inserted as new paragraphs immediately after it, also
    with bullet formatting.  A blank plain paragraph is inserted before the
    second and third blocks for visual separation.

    This runs AFTER apply_replacements() so that all other substitutions are
    already complete, and BEFORE remove_template_artifacts() so the old bullet
    placeholder labels are still present and usable as formatting sources.
    """
    def sf(col): return str(sf_row.get(col, 'N/A'))
    def gf(col): return str(forms_row.get(col, 'N/A'))

    blocks = [
        (
            '[Insert the following from survey]',
            [
                f"Total Funding to Date: {_fmt_currency(sf('Total Funding to Date (Survey)'))}",
                f"Dilutive Funding: {_fmt_currency(sf('Dilutive Funding (Survey)'))}",
                f"Latest Round Information: {sf('Latest Round Information (Survey)')}",
                f"Non-Dilutive Funding: {_fmt_currency(sf('Non-Dilutive Funding (Survey)'))}",
                f"Non-Dilutive Funding Sources: {sf('Non-Dilutive Funding Sources (Survey)')}",
            ],
        ),
        (
            '[Insert Current Funding Round Name, Target Current Round Size, '
            'Use of Funds: How will the total capital raised in this round be used?, '
            'Lead Investor, Committed Investors, Investment Terms]',
            [
                f"Current Funding Round Name: {gf('Current Funding Round Name')}",
                f"Target Current Round Size: {_fmt_currency(gf('Target Current Round Size'))}",
                f"Use of Funds: {gf('Use of Funds: How will the total capital raised in this round be used?')}",
                f"Lead Investor: {gf('Lead Investor')}",
                f"Committed Investors: {gf('Committed Investors')}",
                f"Investment Terms: {gf('Investment Terms')}",
            ],
        ),
        (
            '[Insert the following current round info from Survey]',
            [
                f"Currently Fundraising: {sf('Currently Fundraising? (Survey)')}",
                f"Round Name: {sf('Round Name (Survey)')}",
                f"Min Raise Amount: {_fmt_currency(sf('Min Raise Amount (Survey)'))}",
                f"Max Raise Amount: {_fmt_currency(sf('Max Raise Amount (Survey)'))}",
                f"Use of Funds: {sf('Use of Funds (Survey)')}",
                f"Additional Fundraising Info: {sf('Additional Fundraising Info (Survey)')}",
            ],
        ),
    ]

    for block_idx, (tag, lines) in enumerate(blocks):
        # Locate the paragraph containing this tag inside any table cell
        tag_para = None
        tag_cell = None
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        if tag in ''.join(r.text for r in para.runs):
                            tag_para = para
                            tag_cell = cell
                            break
                    if tag_para:
                        break
                if tag_para:
                    break
            if tag_para:
                break

        if tag_para is None:
            print(f"  WARNING: financing block tag not found: '{tag[:60]}...'")
            continue

        # Find a sibling paragraph in the same cell with bullet (numPr) formatting
        # to use as the formatting template for all lines in this block.
        fmt_source = None
        if tag_cell is not None:
            for para in tag_cell.paragraphs:
                if para is tag_para:
                    continue
                pPr = para._element.find(qn('w:pPr'))
                if pPr is not None and pPr.find(qn('w:numPr')) is not None:
                    fmt_source = para
                    break

        # Insert a blank plain paragraph before blocks 2 and 3 for visual separation
        if block_idx > 0:
            _insert_para_before(tag_para)

        # Copy bullet numPr formatting onto tag_para so the first line is also
        # a bullet (not plain text like the original tag paragraph).
        if fmt_source is not None:
            src_pPr = fmt_source._element.find(qn('w:pPr'))
            if src_pPr is not None:
                existing_pPr = tag_para._element.find(qn('w:pPr'))
                if existing_pPr is not None:
                    tag_para._element.remove(existing_pPr)
                tag_para._element.insert(0, copy.deepcopy(src_pPr))

        # Replace the tag paragraph's text with the first line of the block
        for run in tag_para.runs:
            run.text = ''
        if tag_para.runs:
            tag_para.runs[0].text = lines[0]
        else:
            tag_para.add_run(lines[0])

        # Insert remaining lines as new paragraphs in reverse order.
        # Because addnext() places each new element immediately after tag_para,
        # iterating in reverse produces the correct final reading order.
        for line in reversed(lines[1:]):
            _insert_para_after(tag_para, line, copy_fmt_from=fmt_source)


def apply_tech_comm_block(doc, sf_row):
    """
    For each Tech Comm entry (TPM, TLO, VC), locate the placeholder tag,
    replace it with a plain Name line, then insert a yellow-highlighted
    Comments line immediately after it as a second paragraph.
    """
    def sf(col): return str(sf_row.get(col, 'N/A'))

    entries = [
        ('[Insert Primary TPM here]', f"TPM Name: {sf('Primary TPM')}",  'TPM Comments:'),
        ('[Insert Primary TLO here]', f"TLO Name: {sf('Primary TLO')}",  'TLO Comments:'),
        ('[Insert Primary VC here]',  f"VC Name: {sf('Primary VC')}",    'VC Comments:'),
    ]

    def _highlight_p_elem(p_elem):
        """Apply yellow highlight to all runs in a w:p XML element."""
        for r_elem in p_elem.findall(qn('w:r')):
            rPr = r_elem.find(qn('w:rPr'))
            if rPr is None:
                rPr = OxmlElement('w:rPr')
                r_elem.insert(0, rPr)
            hl = OxmlElement('w:highlight')
            hl.set(qn('w:val'), 'yellow')
            rPr.append(hl)

    for tag, name_line, comments_line in entries:
        # Locate the paragraph containing this tag in any table cell
        tag_para = None
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        if tag in ''.join(r.text for r in para.runs):
                            tag_para = para
                            break
                    if tag_para:
                        break
                if tag_para:
                    break
            if tag_para:
                break

        if tag_para is None:
            print(f"  WARNING: Tech Comm tag not found: '{tag}'")
            continue

        # Replace tag text with the plain Name line
        for run in tag_para.runs:
            run.text = ''
        if tag_para.runs:
            tag_para.runs[0].text = name_line
        else:
            tag_para.add_run(name_line)

        # Insert Comments line after Name line and apply yellow highlight
        new_p_elem = _insert_para_after(tag_para, comments_line)
        _highlight_p_elem(new_p_elem)


def apply_yellow_highlight_to_remaining_tags(doc):
    """
    Find any paragraph still containing the accomplishments placeholder tag
    and apply a yellow highlight to the run(s) containing it.

    The tag text is intentionally left in place — only the highlight is added.
    Because the tag may be split across runs, we use the same run-merging
    approach: if the tag is found anywhere in the paragraph, we rebuild the
    paragraph text into a single run and apply the highlight to that run.
    """
    def highlight_para(para):
        full_text = ''.join(r.text for r in para.runs)
        if HIGHLIGHT_TAG not in full_text:
            return

        # Save font props from first run
        first_run   = para.runs[0] if para.runs else None
        font_name   = first_run.font.name  if first_run else None
        font_size   = first_run.font.size  if first_run else None
        font_bold   = first_run.bold       if first_run else None
        font_italic = first_run.italic     if first_run else None
        font_color  = None
        if first_run and first_run.font.color and first_run.font.color.type:
            try:
                font_color = first_run.font.color.rgb
            except Exception:
                pass

        # Collapse all runs into one
        for run in para.runs:
            run.text = ''
        if para.runs:
            target_run = para.runs[0]
            target_run.text = full_text
        else:
            target_run = para.add_run(full_text)

        # Restore font + apply yellow highlight
        if font_name:
            target_run.font.name = font_name
        if font_size:
            target_run.font.size = font_size
        if font_bold is not None:
            target_run.bold = font_bold
        if font_italic is not None:
            target_run.italic = font_italic
        if font_color:
            target_run.font.color.rgb = font_color
        target_run.font.highlight_color = WD_COLOR_INDEX.YELLOW

    for para in doc.paragraphs:
        highlight_para(para)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    highlight_para(para)


def highlight_manual_entry_placeholders(doc):
    """
    Scan all table cell paragraphs for any remaining [Text] style placeholders
    and apply yellow highlight to every run in those paragraphs.

    Text and bullet formatting are preserved — only the highlight XML attribute
    is added.  Runs are NOT merged.  Operates only on table cells (manual-fill
    placeholders in this template are always inside tables).
    """
    _PLACEHOLDER_RE = re.compile(r'\[.+?\]')

    def _highlight_para(para):
        full_text = ''.join(r.text for r in para.runs)
        if not _PLACEHOLDER_RE.search(full_text):
            return
        for run in para.runs:
            rPr = run._element.find(qn('w:rPr'))
            if rPr is None:
                rPr = OxmlElement('w:rPr')
                run._element.insert(0, rPr)
            # Avoid duplicate highlight elements
            if rPr.find(qn('w:highlight')) is None:
                hl = OxmlElement('w:highlight')
                hl.set(qn('w:val'), 'yellow')
                rPr.append(hl)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _highlight_para(para)


# Paragraphs to delete after replacement — bullet placeholder labels left
# behind in financing table cells after the data block is inserted above them,
# plus stray author notes that should never appear in output memos.
PARAGRAPHS_TO_DELETE = {
    # Financing table bullet labels (residual after financing blocks are written)
    'Total Funding to Date (Survey)',
    'Dilutive Funding (Survey)',
    'Latest Round Information (Survey)',
    'Non-Dilutive Funding (Survey)',
    'Non-Dilutive Funding Sources (Survey)',
    'Currently Fundraising? (Survey)',
    'Round Name (Survey)',
    'Min Raise Amount (Survey)',
    'Max Raise Amount (Survey)',
    'Use of Funds (Survey)',
    'Additional Fundraising Info (Survey)',
    # Template author note
    'Maybe we have Gemini create a single version from the two different summaries we obtain?',
}


def remove_template_artifacts(doc):
    """
    Delete paragraphs whose text exactly matches an entry in PARAGRAPHS_TO_DELETE.
    Strips leading/trailing whitespace and tabs before comparing.
    Scans both top-level paragraphs and all table cells.
    """
    def _delete_if_match(para):
        if para.text.strip().strip('\t') in PARAGRAPHS_TO_DELETE:
            p = para._element
            p.getparent().remove(p)

    for para in doc.paragraphs:
        _delete_if_match(para)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _delete_if_match(para)


def fill_company_name_header(doc, company_name):
    """
    Find the 'Company Name' label cell in the header table and fill the
    adjacent cell with the company name. Does NOT overwrite the label itself.
    """
    if not doc.tables:
        return
    header_table = doc.tables[0]
    for row in header_table.rows:
        cells = row.cells
        for i, cell in enumerate(cells):
            if cell.text.strip().lower() == 'company name':
                # Fill the next cell in the same row
                if i + 1 < len(cells):
                    target = cells[i + 1]
                    if target.paragraphs:
                        target.paragraphs[0].clear()
                        target.paragraphs[0].add_run(company_name)
                return


# %%
# ── CELL 7: Main processing loop ─────────────────────────────────────────────

results   = {'succeeded': [], 'skipped': [], 'failed': []}
today_str = date.today().strftime('%Y-%m-%d')

for company_name in company_list:
    print(f"\n{'='*60}")
    print(f"Processing: {company_name}")

    try:
        # ── Look up Salesforce row ─────────────────────────────────────────────
        sf_match = sf_df[sf_df['Account Name'].str.lower() == company_name.strip().lower()]
        if sf_match.empty:
            print(f"  WARNING: '{company_name}' not found in Salesforce data. Skipping.")
            results['skipped'].append(company_name)
            continue
        sf_row = sf_match.iloc[0].to_dict()

        # ── Look up Google Forms row ───────────────────────────────────────────
        forms_match = forms_df[forms_df['Company Name'].str.lower() == company_name.strip().lower()]
        if forms_match.empty:
            print(f"  WARNING: '{company_name}' not found in Google Forms data. Form fields will be N/A.")
            forms_row = {}
        else:
            forms_row = forms_match.iloc[0].to_dict()

        # Convenience accessors (return 'N/A' for missing keys)
        def sf(col): return str(sf_row.get(col, 'N/A'))
        def gf(col): return str(forms_row.get(col, 'N/A'))

        # ── Build replacement map ──────────────────────────────────────────────
        # Every placeholder tag from the CLAUDE.md mapping table is listed here.
        # HIGHLIGHT_TAG is intentionally omitted — handled by a separate pass.
        # The three financing block tags are intentionally omitted — handled by
        # apply_financing_blocks() which writes them as real paragraphs.
        replacement_map = {
            # Salesforce fields
            '[Insert Website (Survey)]':
                sf('Website'),
            '[Insert HQ City (Survey)]':
                sf('HQ City (Survey)'),
            '[Insert HQ State (Survey)]':
                sf('HQ State (Survey)'),
            '[Insert Launch Date_Year (Survey)]':
                sf('Launch Date_Year'),
            '[Insert Last Survey Submitted Date (survey)]':
                sf('Last Survey Submitted Date'),
            '[Insert Company Description (Survey)]':
                sf('Company Description (Survey)'),
            '[Insert Jobs Created (Survey)]':
                sf('Jobs Created (Survey)'),
            '[Insert Total Revenue to Date (Survey)]':
                _fmt_currency(sf('Total Revenue to Date (Survey)')),
            '[Insert Regulatory Approval Status (Survey)]':
                sf('Regulatory Approval Status (Survey)'),
            '[Insert Biggest Current Challenge (Survey)]':
                sf('Biggest Current Challenge (Survey)'),
            '[Insert News to Share with Team (Survey)]':
                sf('News to Share with Team (Survey)'),

            # Google Forms fields
            '[Insert Company Summary here]':
                gf('Company Summary'),
            '[Insert Use of Discovery Capital Ignite Funds here]':
                gf('Use of Discovery Capital Ignite Funds ($50K - $100K)'),
            '[Insert the answer to the question \u201cManagement Team: What makes your management team uniquely suited to build this company?\u201d]':
                gf('Management Team: What makes your management team uniquely suited to build this company?'),
            '[Insert The Problem here]':
                gf('The Problem'),
            '[Insert Product/Service description here]':
                gf('Product/Service'),
            '[Insert the Technology Readiness here]':
                gf('Technology Readiness: Has the core functionality or technical feasibility been demonstrated through early prototyping, modeling, lab results, or pilot work?'),
            '[Insert IP]':
                gf('IP and Competitive Advantage'),
            '[Insert Competitive Advantage here]':
                gf('IP and Competitive Advantage'),
            '[Insert Competitive Landscape here]':
                gf('Competitive Landscape'),
            '[Insert your Market Opportunity here]':
                gf('Market Opportunity'),
            '[Insert \u201cWho are your ideal customers?\u201d here]':
                gf('Who are your ideal customers?'),
            '[Insert your Business Model here]':
                gf('Business Model: How does/will your company make money?'),
            '[Insert your Go-to-Market strategy here]':
                gf('Go-to-Market: What is your sales and marketing strategy?'),
            '[Insert your Regulatory Considerations here]':
                gf('Regulatory Considerations'),
            '[Insert Neart-Term Capital Strategy here]':
                gf('Near-Term Capital Strategy: Describe the company\u2019s next financing rounds.'),
            '[Insert Comparables here]':
                gf('Comparables'),
            '[Insert Exit Perspective here]':
                gf('Exit Perspective: Describe your long-term vision for the company.'),

            # Date
            '[Month [XX], 2024':
                date.today().strftime('%B %d, %Y'),
        }

        # ── Open a fresh copy of the template ─────────────────────────────────
        doc = Document(template_local_path)

        # ── Apply all simple text replacements ────────────────────────────────
        apply_replacements(doc, replacement_map)

        # ── Write financing blocks as real paragraphs ──────────────────────────
        apply_financing_blocks(doc, sf_row, forms_row)

        # ── Write Tech Comm (TPM / TLO / VC) two-line blocks ──────────────────
        apply_tech_comm_block(doc, sf_row)

        # ── Remove residual bullet labels and template author notes ────────────
        remove_template_artifacts(doc)

        # ── Apply yellow highlight to accomplishments tag (left as-is) ─────────
        apply_yellow_highlight_to_remaining_tags(doc)

        # ── Apply yellow highlight to remaining [Text] manual-entry fields ─────
        highlight_manual_entry_placeholders(doc)

        # ── Fill Company Name header cell ──────────────────────────────────────
        fill_company_name_header(doc, sf_row.get('Account Name', company_name))

        # ── Save output file ───────────────────────────────────────────────────
        # Strip characters that are invalid in filenames
        safe_name   = re.sub(r'[<>:"/\\|?*]', '', company_name).replace(' ', '_')
        output_path = os.path.join(OUTPUT_FOLDER, f"{safe_name}_Investment_Memo_{today_str}.docx")

        if os.path.exists(output_path):
            print(f"  WARNING: Output file already exists — overwriting: {output_path}")

        doc.save(output_path)
        print(f"  Saved: {output_path}")
        results['succeeded'].append(company_name)

    except Exception as e:
        import traceback
        print(f"  ERROR processing '{company_name}': {e}")
        traceback.print_exc()
        results['failed'].append(company_name)

# %%
# ── CELL 8: Summary report ────────────────────────────────────────────────────
print(f"\n{'='*60}")
print("SUMMARY")
print(f"  Total companies in list : {len(company_list)}")
print(f"  Succeeded               : {len(results['succeeded'])}")
print(f"  Skipped (no SF match)   : {len(results['skipped'])}")
print(f"  Failed (error)          : {len(results['failed'])}")

if results['skipped']:
    print(f"\n  Skipped companies:")
    for name in results['skipped']:
        print(f"    - {name}")

if results['failed']:
    print(f"\n  Failed companies:")
    for name in results['failed']:
        print(f"    - {name}")

print(f"\n{'='*60}")
