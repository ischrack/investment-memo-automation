// ============================================================
// Investment Memo Automation — Google Apps Script
// Discovery Capital Ignite
// ============================================================
// Entry point: runMemoGeneration()
// Assign this function to the "Generate Memos" button on the
// Company List sheet. See SETUP.md for full instructions.
// ============================================================


// ── Constants ─────────────────────────────────────────────────────────────────

const PARAGRAPHS_TO_DELETE = [
  // Financing table bullet labels — residual after data blocks are written above them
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
  // Template author note
  'Maybe we have Gemini create a single version from the two different summaries we obtain?',
];


// ═══════════════════════════════════════════════════════════════════════════════
// ENTRY POINT
// ═══════════════════════════════════════════════════════════════════════════════

function runMemoGeneration() {
  const config = loadConfig();

  Logger.log('Loading Salesforce data...');
  const sfData = loadSheetAsObjects(config.salesforceSheetId, config.salesforceTabName);
  Logger.log('  Loaded ' + sfData.length + ' Salesforce rows.');

  Logger.log('Loading Google Forms data...');
  const formsDataRaw = loadSheetAsObjects(config.formsSheetId, config.formsTabName);
  const formsData = deduplicateByCompany(formsDataRaw);
  Logger.log('  Loaded ' + formsData.length + ' unique Forms rows (after dedup).');

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const listSheet = ss.getSheetByName('Company List');
  if (!listSheet) throw new Error("Sheet 'Company List' not found.");

  const lastRow = listSheet.getLastRow();

  // Update last-run summary cells (E1 = label, F1 = timestamp)
  listSheet.getRange('E1').setValue('Last Run:');
  listSheet.getRange('F1').setValue(new Date());

  const results = { succeeded: [], skipped: [], failed: [] };

  // Row 1 is the frozen header row; data starts at row 2
  for (let row = 2; row <= lastRow; row++) {
    const companyName = listSheet.getRange(row, 1).getValue().toString().trim();
    if (!companyName) continue; // skip blank rows silently

    Logger.log('\nProcessing: ' + companyName);

    try {
      // ── Salesforce lookup ─────────────────────────────────────────────────
      const sfRow = findRowByCompanyName(sfData, companyName);
      if (!sfRow) {
        listSheet.getRange(row, 2).setValue('ERROR: Not found in Salesforce');
        listSheet.getRange(row, 3).setValue('');
        listSheet.getRange(row, 4).setValue(new Date());
        results.skipped.push(companyName);
        continue;
      }

      // ── Forms lookup (optional — proceed with N/A if missing) ─────────────
      const formsRow = findRowByCompanyName(formsData, companyName) || {};
      if (Object.keys(formsRow).length === 0) {
        Logger.log('  WARNING: not found in Forms data — form fields will be N/A.');
      }

      // ── Generate memo ─────────────────────────────────────────────────────
      const { docName, docUrl } = generateMemo(
        companyName, sfRow, formsRow,
        config.templateDocId, config.outputFolderId
      );

      // Col B: hyperlink to generated Doc | Col C: runner email | Col D: timestamp
      listSheet.getRange(row, 2).setFormula(`=HYPERLINK("${docUrl}","${docName}")`);
      listSheet.getRange(row, 3).setValue(Session.getActiveUser().getEmail());
      listSheet.getRange(row, 4).setValue(new Date());
      results.succeeded.push(companyName);
      Logger.log('  Saved: ' + docName);

    } catch (e) {
      Logger.log('  ERROR processing "' + companyName + '": ' + e.message + '\n' + e.stack);
      listSheet.getRange(row, 2).setValue('ERROR: ' + e.message);
      listSheet.getRange(row, 4).setValue(new Date());
      results.failed.push(companyName);
    }
  }

  showSummaryPopup(results);
}


// ═══════════════════════════════════════════════════════════════════════════════
// CONFIG LOADING
// ═══════════════════════════════════════════════════════════════════════════════

function loadConfig() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const configSheet = ss.getSheetByName('Config');
  if (!configSheet) {
    throw new Error("Sheet 'Config' not found. Follow SETUP.md to create it.");
  }

  const data = configSheet.getDataRange().getValues();
  const cfg = {};
  data.forEach(row => {
    if (row[0]) cfg[row[0].toString().trim()] = row[1] != null ? row[1].toString().trim() : '';
  });

  const required = [
    'SALESFORCE_SHEET_ID', 'SALESFORCE_TAB_NAME',
    'FORMS_SHEET_ID',      'FORMS_TAB_NAME',
    'TEMPLATE_DOC_ID',     'OUTPUT_FOLDER_ID',
  ];
  required.forEach(key => {
    if (!cfg[key]) throw new Error('Missing or empty Config value: ' + key);
  });

  return {
    salesforceSheetId: extractId(cfg['SALESFORCE_SHEET_ID']),
    salesforceTabName: cfg['SALESFORCE_TAB_NAME'],
    formsSheetId:      extractId(cfg['FORMS_SHEET_ID']),
    formsTabName:      cfg['FORMS_TAB_NAME'],
    templateDocId:     extractId(cfg['TEMPLATE_DOC_ID']),
    outputFolderId:    extractId(cfg['OUTPUT_FOLDER_ID']),
  };
}

// Accepts a bare Drive ID or any full Google URL and returns just the ID portion.
function extractId(urlOrId) {
  if (!urlOrId) return urlOrId;
  const match = urlOrId.match(/[-\w]{25,}/);
  return match ? match[0] : urlOrId;
}


// ═══════════════════════════════════════════════════════════════════════════════
// DATA LOADING
// ═══════════════════════════════════════════════════════════════════════════════

// Returns an array of row objects keyed by the header row values.
function loadSheetAsObjects(sheetId, tabName) {
  const ss = SpreadsheetApp.openById(sheetId);
  const sheet = ss.getSheetByName(tabName);
  if (!sheet) throw new Error(`Tab '${tabName}' not found in spreadsheet ${sheetId}`);
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const [headers, ...rows] = values;
  return rows.map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      if (row[i] instanceof Date) {
        // Format Date objects as M/d/yyyy — avoids raw .toString() timezone strings
        obj[h.toString().trim()] = Utilities.formatDate(row[i], Session.getScriptTimeZone(), 'M/d/yyyy');
      } else {
        obj[h.toString().trim()] = (row[i] !== '' && row[i] !== null && row[i] !== undefined)
          ? row[i] : 'N/A';
      }
    });
    return obj;
  });
}

// Keeps the most-recent-Timestamp row per unique Company Name.
function deduplicateByCompany(rows) {
  const map = {};
  rows.forEach(row => {
    const name = (row['Company Name'] || '').toString().trim();
    if (!name) return;
    const ts = new Date(row['Timestamp'] || 0);
    if (!map[name] || ts > new Date(map[name]['Timestamp'] || 0)) {
      map[name] = row;
    }
  });
  return Object.values(map);
}

// Case-insensitive, trimmed match on Account Name (Salesforce) or Company Name (Forms).
function findRowByCompanyName(data, companyName) {
  const target = companyName.trim().toLowerCase();
  return data.find(row => {
    const key = (row['Account Name'] || row['Company Name'] || '').toString().trim().toLowerCase();
    return key === target;
  }) || null;
}


// ═══════════════════════════════════════════════════════════════════════════════
// CORE MEMO GENERATION
// ═══════════════════════════════════════════════════════════════════════════════

function generateMemo(companyName, sfRow, formsRow, templateDocId, outputFolderId) {
  const folder = DriveApp.getFolderById(outputFolderId);
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  // Output filename: strip invalid chars, spaces → underscores, append date
  const baseName = companyName
    .replace(/[^\w\s-]/g, '')
    .replace(/\s+/g, '_') +
    '_Investment_Memo_' + today;

  const versionSuffix = getVersionSuffix(folder, baseName);
  const docName = baseName + versionSuffix;

  // Copy template into output folder and open it
  const templateFile = DriveApp.getFileById(templateDocId);
  const newFile = templateFile.makeCopy(docName, folder);
  const doc = DocumentApp.openById(newFile.getId());
  const body = doc.getBody();

  // ── 1. Simple find-and-replace (entire body incl. tables) ─────────────────
  applyReplacements(body, buildReplacementMap(sfRow, formsRow));

  // ── 2. Delete residual bullet labels before inserting financing data ────────
  // Must run before applyFinancingBlocks so the labels are removed while the
  // cell still has its original structure (before new list items are inserted).
  removeTemplateArtifacts(body);

  // ── 3. Multi-line financing data blocks ────────────────────────────────────
  applyFinancingBlocks(body, sfRow, formsRow);

  // ── 4. Tech Comm two-line blocks (TPM / TLO / VC) ─────────────────────────
  applyTechCommBlock(body, sfRow);

  // ── 5. Fill Company Name in the header table ───────────────────────────────
  fillCompanyNameHeader(body, sfRow['Account Name'] || companyName);

  // ── 6. Yellow-highlight all remaining manual-entry placeholders ────────────
  highlightManualEntryTags(body);

  doc.saveAndClose();
  return { docName, docUrl: newFile.getUrl() };
}


// ═══════════════════════════════════════════════════════════════════════════════
// REPLACEMENT MAP
// ═══════════════════════════════════════════════════════════════════════════════

// Format a numeric value as $X,XXX. Returns the original string if not numeric.
function fmtCurrency(val) {
  const n = parseFloat(String(val).replace(/[^0-9.]/g, ''));
  if (isNaN(n)) return String(val);
  return '$' + Math.round(n).toLocaleString('en-US');
}

function buildReplacementMap(sfRow, formsRow) {
  // Accessor helpers: return the column value or 'N/A' for blank/missing.
  const sf = col => {
    const v = sfRow[col];
    return (v != null && String(v).trim() !== '') ? String(v) : 'N/A';
  };
  const gf = col => {
    const v = formsRow[col];
    return (v != null && String(v).trim() !== '') ? String(v) : 'N/A';
  };

  return {
    // ── Salesforce fields ────────────────────────────────────────────────────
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
    '[Insert Regulatory Approval Status (Survey)]':
        sf('Regulatory Approval Status (Survey)'),
    '[Insert Biggest Current Challenge (Survey)]':
        sf('Biggest Current Challenge (Survey)'),
    '[Insert News to Share with Team (Survey)]':
        sf('News to Share with Team (Survey)'),
    '[Insert Jobs Created (Survey)]':
        sf('Jobs Created (Survey)'),
    '[Insert Total Revenue to Date (Survey)]':
        fmtCurrency(sf('Total Revenue to Date (Survey)')),

    // ── Google Forms fields ───────────────────────────────────────────────────
    '[Insert Company Summary here]':
        gf('Company Summary'),
    '[Insert Use of Discovery Capital Ignite Funds here]':
        gf('Use of Discovery Capital Ignite Funds ($50K - $100K)'),
    // Note: curly quotes (\u201c / \u201d) must match the template exactly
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
    // Note: curly quotes match the template
    '[Insert \u201cWho are your ideal customers?\u201d here]':
        gf('Who are your ideal customers?'),
    '[Insert your Business Model here]':
        gf('Business Model: How does/will your company make money?'),
    '[Insert your Go-to-Market strategy here]':
        gf('Go-to-Market: What is your sales and marketing strategy?'),
    '[Insert your Regulatory Considerations here]':
        gf('Regulatory Considerations'),
    // Note: "Neart" is a typo in the template — preserved intentionally
    '[Insert Neart-Term Capital Strategy here]':
        gf('Near-Term Capital Strategy: Describe the company\u2019s next financing rounds.'),
    '[Insert Comparables here]':
        gf('Comparables'),
    '[Insert Exit Perspective here]':
        gf('Exit Perspective: Describe your long-term vision for the company.'),

    // ── Manual-entry placeholder — left as-is, highlighted yellow later ───────
    '[Insert recent accomplishments and traction]':
        '[Insert recent accomplishments and traction]',

    // ── Date — NOTE: tag has NO closing bracket; this matches the template exactly
    '[Month [XX], 2024':
        Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'MMMM dd, yyyy'),
  };
}


// ═══════════════════════════════════════════════════════════════════════════════
// APPLY REPLACEMENTS
// ═══════════════════════════════════════════════════════════════════════════════
//
// body.replaceText() covers the entire document including all table cells, so
// no manual table iteration is required here.
//
// Two escaping steps are needed:
//
//   Tag (search pattern): escape all regex metacharacters so literal brackets,
//     parentheses, dots, etc. in the tag are matched literally.
//
//   Replacement value: Apps Script's replaceText() follows Java's
//     Matcher.replaceAll() semantics. A bare $ in the replacement string is
//     treated as a literal $ — no escaping is needed for currency values or
//     free-text fields that contain $.

function applyReplacements(body, replacementMap) {
  Object.entries(replacementMap).forEach(([tag, value]) => {
    // Escape the tag for use as a literal regex pattern
    const escapedTag = tag.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

    // replaceText() uses Java Matcher.replaceAll() semantics where a lone $ is
    // a special character. Escape it by doubling: JS .replace() with '$$' as
    // the replacement string outputs a literal '$', which replaceText() then
    // interprets as one literal dollar sign.
    const safeValue = String(value != null ? value : 'N/A')
      .replace(/\$/g, '$$');

    body.replaceText(escapedTag, safeValue);
  });
}


// ═══════════════════════════════════════════════════════════════════════════════
// APPLY FINANCING BLOCKS
// ═══════════════════════════════════════════════════════════════════════════════
//
// Handles three multi-line data blocks that cannot be done with simple
// find-and-replace. Each block's placeholder paragraph is located by plain
// string match (no regex, avoiding escaping complexity), then:
//   • All data lines are inserted as bullet list items in reverse order at
//     the tag paragraph's index (so they appear in correct reading order).
//   • The original tag paragraph is removed after insertion.
//   • A blank separator paragraph is inserted after blocks 1 and 2.

function applyFinancingBlocks(body, sfRow, formsRow) {
  const sf = col => {
    const v = sfRow[col];
    return (v != null && String(v).trim() !== '') ? String(v) : 'N/A';
  };
  const gf = col => {
    const v = formsRow[col];
    return (v != null && String(v).trim() !== '') ? String(v) : 'N/A';
  };

  const blocks = [
    // Block 1: Funding history from Salesforce
    {
      tag: '[Insert the following from survey]',
      lines: [
        'Total Funding to Date: '        + fmtCurrency(sf('Total Funding to Date (Survey)')),
        'Dilutive Funding: '             + fmtCurrency(sf('Dilutive Funding (Survey)')),
        'Latest Round Information: '     + sf('Latest Round Information (Survey)'),
        'Non-Dilutive Funding: '         + fmtCurrency(sf('Non-Dilutive Funding (Survey)')),
        'Non-Dilutive Funding Sources: ' + sf('Non-Dilutive Funding Sources (Survey)'),
      ],
    },
    // Block 2: Current round info from Google Forms
    {
      tag: '[Insert Current Funding Round Name, Target Current Round Size, ' +
           'Use of Funds: How will the total capital raised in this round be used?, ' +
           'Lead Investor, Committed Investors, Investment Terms]',
      lines: [
        'Current Funding Round Name: ' + gf('Current Funding Round Name'),
        'Target Current Round Size: '  + fmtCurrency(gf('Target Current Round Size')),
        'Use of Funds: '               + gf('Use of Funds: How will the total capital raised in this round be used?'),
        'Lead Investor: '              + gf('Lead Investor'),
        'Committed Investors: '        + gf('Committed Investors'),
        'Investment Terms: '           + gf('Investment Terms'),
      ],
    },
    // Block 3: Current round info from Salesforce
    {
      tag: '[Insert the following current round info from Survey]',
      lines: [
        'Currently Fundraising: '       + sf('Currently Fundraising? (Survey)'),
        'Round Name: '                  + sf('Round Name (Survey)'),
        'Min Raise Amount: '            + fmtCurrency(sf('Min Raise Amount (Survey)')),
        'Max Raise Amount: '            + fmtCurrency(sf('Max Raise Amount (Survey)')),
        'Use of Funds: '                + sf('Use of Funds (Survey)'),
        'Additional Fundraising Info: ' + sf('Additional Fundraising Info (Survey)'),
      ],
    },
  ];

  blocks.forEach((block, blockIdx) => {
    const para = findParagraphContaining(body, block.tag);
    if (!para) {
      Logger.log('WARNING: financing block tag not found: ' + block.tag.substring(0, 70) + '...');
      return;
    }

    const parent = para.getParent();
    const tagIndex = parent.getChildIndex(para);

    // Insert all lines as bullet list items in reverse order at tagIndex so
    // they appear in correct reading order (first item ends up on top).
    for (let i = block.lines.length - 1; i >= 0; i--) {
      const item = parent.insertListItem(tagIndex, block.lines[i]);
      item.setGlyphType(DocumentApp.GlyphType.BULLET);
    }

    // Delete the original tag paragraph (now shifted down by block.lines.length)
    parent.removeChild(para);

    // Blank separator paragraph after blocks 1 and 2 (not after block 3).
    // The last list item is now at tagIndex + block.lines.length - 1.
    if (blockIdx < blocks.length - 1) {
      const separatorIndex = tagIndex + block.lines.length;
      parent.insertParagraph(separatorIndex, '');
    }
  });
}


// ═══════════════════════════════════════════════════════════════════════════════
// APPLY TECH COMM BLOCK
// ═══════════════════════════════════════════════════════════════════════════════
//
// Each of TPM / TLO / VC becomes two paragraphs:
//   Line 1: "{Role} Name: {value}"  — plain text (data filled in)
//   Line 2: "{Role} Comments:"      — yellow highlight (manual entry by analyst)

function applyTechCommBlock(body, sfRow) {
  const sf = col => {
    const v = sfRow[col];
    return (v != null && String(v).trim() !== '') ? String(v) : 'N/A';
  };

  const entries = [
    {
      tag:          '[Insert Primary TPM here]',
      nameLine:     'TPM Name: ' + sf('Primary TPM'),
      commentsLine: 'TPM Comments:',
    },
    {
      tag:          '[Insert Primary TLO here]',
      nameLine:     'TLO Name: ' + sf('Primary TLO'),
      commentsLine: 'TLO Comments:',
    },
    {
      tag:          '[Insert Primary VC here]',
      nameLine:     'VC Name: '  + sf('Primary VC'),
      commentsLine: 'VC Comments:',
    },
  ];

  entries.forEach((entry, entryIdx) => {
    const para = findParagraphContaining(body, entry.tag);
    if (!para) {
      Logger.log('WARNING: Tech Comm tag not found: ' + entry.tag);
      return;
    }

    const parent = para.getParent();
    const paraIdx = parent.getChildIndex(para);

    // Remove any preceding "Primary X Comments:" label paragraph that the
    // template may have as a separate element above the tag paragraph.
    // This handles the case where the exported .gdoc splits the label and tag
    // onto two separate paragraphs rather than keeping them on one line.
    if (paraIdx > 0) {
      const prevChild = parent.getChild(paraIdx - 1);
      const prevType = prevChild.getType();
      const prevText = (prevType === DocumentApp.ElementType.PARAGRAPH)
        ? prevChild.asParagraph().getText().trim()
        : (prevType === DocumentApp.ElementType.LIST_ITEM)
          ? prevChild.asListItem().getText().trim()
          : '';
      if (prevText.includes('Primary TPM Comments') ||
          prevText.includes('Primary TLO Comments') ||
          prevText.includes('Primary VC Comments')) {
        parent.removeChild(prevChild);
        // para has shifted down by 1, but its reference is still valid
      }
    }

    // Insert a blank spacer before TLO and VC (not before TPM — it is first in the cell).
    // Do this before setText so the insertion doesn't affect para's reference.
    if (entryIdx > 0) {
      const currentIdx = parent.getChildIndex(para);
      parent.insertParagraph(currentIdx, '');
      // para has shifted down by 1; its reference is still valid but getChildIndex
      // will now return currentIdx + 1, which is correct for the insertions below.
    }

    // Replace tag text with the plain name line, then strip any bold the template
    // may have applied to that paragraph (prevents inconsistent formatting across
    // TPM / TLO / VC).
    para.setText(entry.nameLine);
    para.editAsText().setBold(false);
    para.editAsText().setForegroundColor('#000000');

    // Insert the Comments line immediately after, then highlight it yellow
    const nameIdx = parent.getChildIndex(para);
    const commentsPara = parent.insertParagraph(nameIdx + 1, entry.commentsLine);
    commentsPara.editAsText().setBackgroundColor(0, entry.commentsLine.length - 1, '#FFFF00');
  });
}


// ═══════════════════════════════════════════════════════════════════════════════
// FILL COMPANY NAME HEADER
// ═══════════════════════════════════════════════════════════════════════════════

function fillCompanyNameHeader(body, companyName) {
  const tables = body.getTables();
  if (!tables.length) return;
  const headerTable = tables[0];
  for (let r = 0; r < headerTable.getNumRows(); r++) {
    const row = headerTable.getRow(r);
    for (let c = 0; c < row.getNumCells(); c++) {
      if (row.getCell(c).getText().trim().toLowerCase() === 'company name') {
        if (c + 1 < row.getNumCells()) {
          row.getCell(c + 1).setText(companyName);
        }
        return;
      }
    }
  }
}


// ═══════════════════════════════════════════════════════════════════════════════
// REMOVE TEMPLATE ARTIFACTS
// ═══════════════════════════════════════════════════════════════════════════════

function removeTemplateArtifacts(body) {
  body.getTables().forEach(table => {
    for (let r = 0; r < table.getNumRows(); r++) {
      for (let c = 0; c < table.getRow(r).getNumCells(); c++) {
        const cell = table.getCell(r, c);
        // Iterate backwards so removing a child doesn't shift later indices
        for (let p = cell.getNumChildren() - 1; p >= 0; p--) {
          const child = cell.getChild(p);
          const type = child.getType();
          if (type === DocumentApp.ElementType.PARAGRAPH ||
              type === DocumentApp.ElementType.LIST_ITEM) {
            const text = (type === DocumentApp.ElementType.LIST_ITEM)
              ? child.asListItem().getText().trim()
              : child.asParagraph().getText().trim();
            if (PARAGRAPHS_TO_DELETE.includes(text)) {
              cell.removeChild(child);
            }
          }
        }
      }
    }
  });
}


// ═══════════════════════════════════════════════════════════════════════════════
// HIGHLIGHT MANUAL ENTRY TAGS
// ═══════════════════════════════════════════════════════════════════════════════
//
// After all replacements have run, yellow-highlight any paragraph that:
//   • Still contains "[Insert"  — an unfilled or intentionally kept placeholder
//   • Has trimmed text "[Text]" — a manual-entry bullet placeholder
//
// IMPORTANT: must scan both top-level paragraphs AND all table cells.
// Most content in this template lives inside table cells; getParagraphs()
// alone would miss them.

function highlightManualEntryTags(body) {
  function highlightIfMatch(para) {
    const text = para.getText();
    if (text.includes('[Insert') || text.trim() === '[Text]') {
      if (text.trim().length > 0) {
        para.editAsText().setBackgroundColor(0, text.length - 1, '#FFFF00');
      }
    }
  }

  // Top-level paragraphs (body content outside tables)
  body.getParagraphs().forEach(para => highlightIfMatch(para));

  // All table cell paragraphs
  body.getTables().forEach(table => {
    for (let r = 0; r < table.getNumRows(); r++) {
      for (let c = 0; c < table.getRow(r).getNumCells(); c++) {
        const cell = table.getCell(r, c);
        for (let p = 0; p < cell.getNumChildren(); p++) {
          const child = cell.getChild(p);
          if (child.getType() === DocumentApp.ElementType.PARAGRAPH) {
            highlightIfMatch(child.asParagraph());
          }
        }
      }
    }
  });
}


// ═══════════════════════════════════════════════════════════════════════════════
// HELPERS
// ═══════════════════════════════════════════════════════════════════════════════

// Returns the first paragraph in the body (top-level or inside a table cell)
// whose text contains searchText via plain string match. Returns null if not found.
// Used by applyFinancingBlocks and applyTechCommBlock to avoid regex escaping
// complexity for long, bracket-heavy block tags.
function findParagraphContaining(body, searchText) {
  // Check top-level children (paragraphs and list items)
  for (let i = 0; i < body.getNumChildren(); i++) {
    const child = body.getChild(i);
    const type = child.getType();
    if (type === DocumentApp.ElementType.PARAGRAPH) {
      const para = child.asParagraph();
      if (para.getText().includes(searchText)) return para;
    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      const item = child.asListItem();
      if (item.getText().includes(searchText)) return item;
    }
  }

  // Check all table cell children (paragraphs and list items)
  const tables = body.getTables();
  for (const table of tables) {
    for (let r = 0; r < table.getNumRows(); r++) {
      for (let c = 0; c < table.getRow(r).getNumCells(); c++) {
        const cell = table.getCell(r, c);
        for (let p = 0; p < cell.getNumChildren(); p++) {
          const child = cell.getChild(p);
          const type = child.getType();
          if (type === DocumentApp.ElementType.PARAGRAPH) {
            const para = child.asParagraph();
            if (para.getText().includes(searchText)) return para;
          } else if (type === DocumentApp.ElementType.LIST_ITEM) {
            const item = child.asListItem();
            if (item.getText().includes(searchText)) return item;
          }
        }
      }
    }
  }

  return null;
}

// Returns "" for a new filename, "-V2" if baseName already exists, "-V3" if
// both baseName and baseName-V2 exist, and so on.
function getVersionSuffix(folder, baseName) {
  const files = folder.getFilesByName(baseName);
  if (!files.hasNext()) return '';
  let version = 2;
  while (folder.getFilesByName(baseName + '-V' + version).hasNext()) {
    version++;
  }
  return '-V' + version;
}

function showSummaryPopup(results) {
  const lines = [
    '✓ Succeeded: '                    + results.succeeded.length,
    '⚠ Skipped (not in Salesforce): ' + results.skipped.length,
    '✗ Failed (error): '               + results.failed.length,
  ];
  if (results.skipped.length) lines.push('\nSkipped:\n' + results.skipped.join('\n'));
  if (results.failed.length)  lines.push('\nFailed:\n'  + results.failed.join('\n'));
  SpreadsheetApp.getUi().alert(
    'Memo Generation Complete',
    lines.join('\n'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}
