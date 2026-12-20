// ─────────────────────────────────────────────────────────────────────────────
// Expense Tracker: Google Apps Script backend (one copy per yearly workbook)
//
// This file is the full backend. It replaces all code in the workbook's
// Apps Script project (Extensions > Apps Script).
//
// What it does on each entry from the app:
//   1. Checks the date (DD/MM/YYYY, a real date, in THIS workbook's year)
//   2. Optionally checks for a duplicate (same date and amount in that month)
//      and asks the app to confirm before writing
//   3. Inserts the row in date order in the month's tab (columns B:F)
//   4. Saves the receipt photo to Drive "Expense Receipts/<year>" or the
//      exact wording, in column G ("Raw Input")
//   5. Re-reads the row and only then replies "ok" to the app
//
// PASSPHRASE (version 4): the app sends the passphrase from its Settings with
// every entry. Set the same word in each workbook's Script Properties:
//   Apps Script > Project Settings (gear icon) > Script Properties >
//   Add script property > Property: PASSPHRASE, Value: your word > Save
// It is never written in this file, so it never reaches the public repository.
// If no PASSPHRASE is set, entries are still accepted, with a warning.
//
// The workbook's year is read from its file name ("2026 Monthly Expenses"
// -> 2026), so a copy renamed "2027 Monthly Expenses" needs no code change.
//
// TO UPDATE AN EXISTING DEPLOYMENT (URL stays the same):
//   1. Apps Script > select all code in Code.gs > replace with this file > Save
//   2. Deploy > Manage deployments > pencil icon > Version: New version > Deploy
//
// ONE-OFF FUNCTIONS (pick in the function dropdown at the top, then ▷ Run):
//   previewMoveReceipts / moveReceiptsIntoYearFolders
//       sort existing receipt photos into year subfolders
//   previewPrepareNewYear / prepareNewYear
//       ONLY in a fresh copy for a new year: clears last year's entries
//   addRawInputHeaders   (already run in 2026; safe to run again)
// ─────────────────────────────────────────────────────────────────────────────

const MONTH_NAMES = [
  'January','February','March','April','May','June',
  'July','August','September','October','November','December'
];

const FIRST_ENTRY_ROW      = 41; // Row where expense entries begin (row 40 is the blank spacer)
const HEADER_ROW           = 39;
const RAW_INPUT_COL        = 7;  // Column G
const RECEIPTS_FOLDER_NAME = 'Expense Receipts';
const BACKEND_VERSION      = 4;
const PASSPHRASE_PROPERTY  = 'PASSPHRASE'; // Script Properties key (the value is never in the code)

// ── Pay-cycle months ──────────────────────────────────────────────────────────
// From CYCLE_FROM on, a "month" runs from the CYCLE_START_DAY to the day before
// it in the next month: 22 Dec - 21 Jan is "January", 22 Jan - 21 Feb is
// "February", and so on. So 22-31 December belong to January of the NEXT
// year's workbook. Dates before CYCLE_FROM use calendar months.
// The app (index.html) has the same two settings; change both together.
const CYCLE_START_DAY = 22;
const CYCLE_FROM      = new Date(2026, 11, 22); // 22 December 2026 (months count from 0)

// "at a Glance" tab: income, savings and running-balance rows
const GLANCE_INCOME_ROW  = 32;
const GLANCE_OPENING_CELL = 'C36'; // named range StartingBalance
const GLANCE_PREV_ID_CELL = 'C37'; // previous year's workbook ID

// Leave null to read the year from the file name. Set e.g. 2026 to force it.
const WORKBOOK_YEAR_OVERRIDE = null;

// ── Main handler ──────────────────────────────────────────────────────────────
function doPost(e) {
  const body = (e && e.postData) ? e.postData.contents : 'no body';
  const lock = LockService.getScriptLock();
  let locked = false;
  let authorised = false; // until the passphrase is checked, failures are not logged in full
  try {
    const data = JSON.parse(body);

    // ── 0. Passphrase, before anything else is looked at ─────────────────────
    const expected = getPassphrase_();
    if (expected && String(data.passphrase || '').trim() !== expected) {
      logPassphraseRejection_();
      return reply_({ status: 'error', success: false, code: 'passphrase',
        message: 'Wrong or missing passphrase. Check Settings > Web App passphrase in the app: ' +
                 'it must match the PASSPHRASE in this workbook\'s Script Properties.' });
    }
    authorised = true;

    // ── 1. Check the date. No silent fallback to today: a wrong date is an error
    const expenseDate = parseDmy_(data.date);
    if (!expenseDate) {
      return reject_('Invalid date "' + data.date + '". Use DD/MM/YYYY.', body);
    }
    const year = getWorkbookYear_();
    const bm = budgetMonth_(expenseDate);
    if (bm.year !== year) {
      return reject_('This is the ' + year + ' workbook, but an entry dated ' + data.date +
        ' belongs to ' + MONTH_NAMES[bm.month] + ' ' + bm.year +
        '. Check the workbook URLs in the app\'s Settings.', body);
    }

    const amount = parseFloat(String(data.amount).replace(/[^0-9.-]/g, ''));
    if (isNaN(amount)) {
      return reject_('Invalid amount "' + data.amount + '".', body);
    }

    // ── 2. Route to the correct monthly sheet ────────────────────────────────
    const monthName = MONTH_NAMES[bm.month];
    const sheet     = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(monthName);
    if (!sheet) {
      throw new Error('Sheet not found: "' + monthName + '". Check that the tab is named exactly "' + monthName + '".');
    }

    // One entry at a time, so two quick taps can't pick the same row
    lock.waitLock(20000);
    locked = true;

    // ── 3. Duplicate check (the app resends with check_duplicates false to confirm)
    if (data.check_duplicates) {
      const dups = findDuplicates_(sheet, expenseDate, amount);
      if (dups.length) return reply_({ status: 'duplicate', matches: dups.slice(0, 10) });
    }

    // ── 4. Find the row for chronological insertion and write B:F ────────────
    const { row, insertMode } = findInsertionRow_(sheet, expenseDate);
    if (insertMode) sheet.insertRowBefore(row);

    sheet.getRange(row, 2, 1, 5).setValues([[
      expenseDate,
      amount,
      data.description    || '',
      data.category       || 'zOther',
      data.payment_method || 'Cash'
    ]]);
    sheet.getRange(row, 2).setNumberFormat('DD/MM/YYYY');

    // ── 5. Photo link or exact wording in column G (never blocks the row) ────
    const rawWarning = writeRawInput_(sheet, row, data, expenseDate);

    // ── 6. Confirm: read the row back before telling the app it worked ───────
    SpreadsheetApp.flush();
    const check = sheet.getRange(row, 2, 1, 2).getValues()[0];
    const ok = check[0] instanceof Date && sameDay_(check[0], expenseDate) &&
               Math.abs(Number(check[1]) - amount) < 0.005;
    if (!ok) {
      throw new Error('Row ' + row + ' in ' + monthName + ' did not contain the entry after writing.');
    }

    const res = { status: 'ok', success: true, sheet: monthName, row: row, year: year };
    const warnings = [];
    if (rawWarning) warnings.push(rawWarning);
    if (!expected) warnings.push('No passphrase is set on the ' + year + ' workbook yet, so anyone with its URL can add entries. ' +
                                 'Add PASSPHRASE in its Script Properties.');
    if (warnings.length) res.warning = warnings.join(' ');
    return reply_(res);

  } catch (err) {
    // A request that never got past the passphrase (e.g. not even valid JSON)
    // is treated like a wrong passphrase when one is set: logged at most hourly.
    if (!authorised && getPassphrase_()) logPassphraseRejection_();
    else logError_(err.toString(), body);
    return reply_({ status: 'error', success: false, message: err.toString() });
  } finally {
    if (locked) lock.releaseLock();
  }
}

/** Rejection: logged in the Errors tab too, so it is visible even if the app can't read the reply. */
function reject_(message, body) {
  logError_('Rejected: ' + message, body);
  return reply_({ status: 'error', success: false, message: message });
}

/** The passphrase from Script Properties, or '' if none is set. */
function getPassphrase_() {
  try {
    return String(PropertiesService.getScriptProperties().getProperty(PASSPHRASE_PROPERTY) || '').trim();
  } catch (_) { return ''; }
}

/**
 * Wrong passphrase: noted in the Errors tab at most once an hour, without the
 * request, so repeated attempts cannot fill the sheet.
 */
function logPassphraseRejection_() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache.get('pp_rejected')) return;
    cache.put('pp_rejected', '1', 3600);
    logError_('Rejected: wrong or missing passphrase (further attempts in the next hour are not logged)', '(not logged)');
  } catch (_) {}
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── Dates and year ────────────────────────────────────────────────────────────
/** "D/M/YYYY" -> Date at local midnight, or null if not a real date. */
function parseDmy_(str) {
  const m = String(str || '').trim().match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (!m) return null;
  const d = +m[1], mo = +m[2], y = +m[3];
  const date = new Date(y, mo - 1, d);
  if (date.getFullYear() !== y || date.getMonth() !== mo - 1 || date.getDate() !== d) return null;
  return date;
}

/**
 * The tracking month a date belongs to: { year, month } (month 0-11).
 * Calendar month before CYCLE_FROM; pay-cycle month from then on.
 */
function budgetMonth_(d) {
  if (d < CYCLE_FROM || d.getDate() < CYCLE_START_DAY) return { year: d.getFullYear(), month: d.getMonth() };
  return d.getMonth() === 11 ? { year: d.getFullYear() + 1, month: 0 }
                             : { year: d.getFullYear(), month: d.getMonth() + 1 };
}

function sameDay_(a, b) {
  return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
}

/** The year this workbook is for: from WORKBOOK_YEAR_OVERRIDE or the file name. */
function getWorkbookYear_() {
  if (WORKBOOK_YEAR_OVERRIDE) return WORKBOOK_YEAR_OVERRIDE;
  const name = SpreadsheetApp.getActiveSpreadsheet().getName();
  const m = name.match(/(?:^|\D)(20\d\d)(?:\D|$)/);
  if (!m) {
    throw new Error('Cannot tell this workbook\'s year from its name "' + name +
      '". Put the year in the file name (e.g. 2027 Monthly Expenses) or set WORKBOOK_YEAR_OVERRIDE.');
  }
  return Number(m[1]);
}

// ── Duplicate check ───────────────────────────────────────────────────────────
/** Entries in this month's tab with the same date and amount. */
function findDuplicates_(sheet, expenseDate, amount) {
  const last = sheet.getLastRow();
  if (last < FIRST_ENTRY_ROW) return [];
  const tz = Session.getScriptTimeZone();
  const rows = sheet.getRange(FIRST_ENTRY_ROW, 2, last - FIRST_ENTRY_ROW + 1, 5).getValues(); // B:F
  const out = [];
  rows.forEach((r, i) => {
    if (!(r[0] instanceof Date) || r[1] === '') return;
    if (!sameDay_(r[0], expenseDate)) return;
    if (Math.abs(Number(r[1]) - amount) >= 0.005) return;
    out.push({
      sheet: sheet.getName(),
      row: FIRST_ENTRY_ROW + i,
      date: Utilities.formatDate(r[0], tz, 'dd/MM/yyyy'),
      amount: Number(r[1]),
      description: String(r[2]),
      category: String(r[3]),
      method: String(r[4])
    });
  });
  return out;
}

// ── Raw Input column ──────────────────────────────────────────────────────────
/**
 * Writes either a clickable link to the saved receipt photo, or the exact
 * original text/voice wording, into column G of the given row.
 * A failure here is logged and returned as a warning, but does not stop the
 * expense itself from being saved.
 */
function writeRawInput_(sheet, row, data, expenseDate) {
  try {
    if (data.raw_type === 'photo' && data.raw_image_data) {
      const url = saveReceiptImage_(data.raw_image_data, data.description, expenseDate);
      sheet.getRange(row, RAW_INPUT_COL).setFormula('=HYPERLINK("' + url + '","View receipt")');
    } else if (data.raw_type === 'text' && data.raw_text) {
      // Prefix with ' if the wording starts with = + - @ so Sheets keeps it as text
      const txt = /^[=+\-@]/.test(data.raw_text) ? "'" + data.raw_text : data.raw_text;
      sheet.getRange(row, RAW_INPUT_COL).setValue(txt);
    }
    return null;
  } catch (err) {
    const safe = Object.assign({}, data, { raw_image_data: undefined, passphrase: undefined }); // never log these
    logError_('Raw input write failed: ' + err.toString(), JSON.stringify(safe).slice(0, 500));
    return 'The expense was saved, but the receipt photo / original wording could not be stored (' + err.message + ').';
  }
}

/**
 * Saves a base64-encoded JPEG to "Expense Receipts/<year>" in Drive, named
 * with the expense date, the submission time (for uniqueness) and a sanitised
 * description. Returns the file's URL. The file is private to you.
 */
function saveReceiptImage_(base64Data, description, expenseDate) {
  const folder  = getReceiptsFolder_(expenseDate.getFullYear());
  const tz      = Session.getScriptTimeZone();
  const dateStr = Utilities.formatDate(expenseDate, tz, 'yyyyMMdd');
  const timeStr = Utilities.formatDate(new Date(), tz, 'HHmmss');

  const safeDesc = (description || 'expense')
    .replace(/[^a-zA-Z0-9 _-]/g, '')
    .trim()
    .replace(/\s+/g, '_')
    .substring(0, 30) || 'expense';

  const filename = dateStr + '_' + timeStr + '_' + safeDesc + '.jpg';
  const blob = Utilities.newBlob(Utilities.base64Decode(base64Data), 'image/jpeg', filename);
  return folder.createFile(blob).getUrl();
}

/** "Expense Receipts" in My Drive, created if missing. */
function getParentReceiptsFolder_() {
  const folders = DriveApp.getFoldersByName(RECEIPTS_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(RECEIPTS_FOLDER_NAME);
}

/** "Expense Receipts/<year>", created if missing. */
function getReceiptsFolder_(year) {
  const parent = getParentReceiptsFolder_();
  const sub = parent.getFoldersByName(String(year));
  if (sub.hasNext()) return sub.next();
  return parent.createFolder(String(year));
}

// ── Chronological row finder ──────────────────────────────────────────────────
/**
 * Returns the row where a new expense belongs in date order: just before the
 * first entry with a later date, or after the last used row. Blank rows between
 * entries and cells that are not dates (notes, typos) are skipped, and dates
 * more than 62 days away (typos such as 2022 for 2026) are ignored for
 * ordering, so they cannot pull new entries to the wrong place. (A pay-cycle
 * "January" holds late-December dates too, so this is not a same-year test.)
 */
function findInsertionRow_(sheet, expenseDate) {
  const expTime = new Date(expenseDate);
  expTime.setHours(0, 0, 0, 0);

  const last = sheet.getLastRow();
  if (last < FIRST_ENTRY_ROW) return { row: FIRST_ENTRY_ROW, insertMode: false };

  const vals = sheet.getRange(FIRST_ENTRY_ROW, 2, last - FIRST_ENTRY_ROW + 1, 6).getValues(); // B:G
  let lastUsed = -1;
  for (let i = 0; i < vals.length; i++) {
    if (!vals[i].some(v => v !== '' && v !== null)) continue; // blank row
    lastUsed = i;
    const d = vals[i][0];
    if (!(d instanceof Date)) continue;
    const t = new Date(d);
    t.setHours(0, 0, 0, 0);
    if (Math.abs(t - expTime) > 62 * 86400000) continue;
    if (t > expTime) return { row: FIRST_ENTRY_ROW + i, insertMode: true };
  }
  return { row: FIRST_ENTRY_ROW + lastUsed + 1, insertMode: false };
}

// ── Health check (GET) ────────────────────────────────────────────────────────
// Open the Web App URL in a browser to check it: shows the year and version.
function doGet(e) {
  let year = null, yearError = null;
  try { year = getWorkbookYear_(); } catch (err) { yearError = err.message; }
  const cycle = { startDay: CYCLE_START_DAY, from: Utilities.formatDate(CYCLE_FROM, Session.getScriptTimeZone(), 'dd/MM/yyyy') };
  return reply_({
    status  : 'ok',
    version : BACKEND_VERSION,
    passphrase: getPassphrase_() ? 'required' : 'not set',
    year    : year,
    yearError: yearError,
    cycle   : cycle,
    file    : SpreadsheetApp.getActiveSpreadsheet().getName(),
    sheets  : SpreadsheetApp.getActiveSpreadsheet().getSheets().map(s => s.getName())
  });
}

// ── One-time: sort existing receipts into year subfolders ─────────────────────
// Moves photos sitting directly in "Expense Receipts" into "Expense Receipts/<year>",
// using the yyyyMMdd at the start of each file name. "View receipt" links in
// the sheet keep working: a Drive link points to the file, not the folder.
function previewMoveReceipts()        { moveReceipts_(true); }
function moveReceiptsIntoYearFolders() { moveReceipts_(false); }

function moveReceipts_(dryRun) {
  const parent = getParentReceiptsFolder_();
  const files = parent.getFiles();
  const counts = {}, skipped = [];
  while (files.hasNext()) {
    const f = files.next();
    const m = f.getName().match(/^(20\d\d)\d{4}_/);
    if (!m) { skipped.push(f.getName()); continue; }
    counts[m[1]] = (counts[m[1]] || 0) + 1;
    if (!dryRun) f.moveTo(getReceiptsFolder_(Number(m[1])));
  }
  const lines = Object.keys(counts).sort().map(y => (dryRun ? 'Would move ' : 'Moved ') + counts[y] + ' file(s) into ' + RECEIPTS_FOLDER_NAME + '/' + y);
  if (!lines.length) lines.push('No receipt photos found directly in "' + RECEIPTS_FOLDER_NAME + '".');
  if (skipped.length) lines.push('Left in place (name does not start with a date): ' + skipped.join(', '));
  lines.forEach(l => Logger.log(l));
}

// ── One-time: prepare a fresh copy for a new year ─────────────────────────────
// Run ONLY in the new copy (e.g. "2027 Monthly Expenses"), never in the live one.
// It clears entries (B:G from row 41 down) in all 12 month tabs, keeping every
// formula, format and dropdown above row 41, deletes the Errors tab, renames
// tabs named after last year ("2026 at a Glance" -> "2027 at a Glance"), and
// lists any cells that still mention last year so you can check them.
// It also clears the Income row and links the opening balance to last year's
// closing balance (see WorkbookUpdates.gs).
// Safety: it refuses to run if any entry already belongs to the workbook's own
// year, which would mean it is the live workbook.
function previewPrepareNewYear() { prepareNewYear_(true); }
function prepareNewYear()        { prepareNewYear_(false); }

function prepareNewYear_(dryRun) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const year = getWorkbookYear_();
  const prev = year - 1;
  const log = [(dryRun ? 'PREVIEW, nothing changed. ' : 'APPLYING. ') + 'Workbook year (from file name): ' + year];

  // Safety check first, across all tabs
  const plan = [];
  for (const name of MONTH_NAMES) {
    const sh = ss.getSheetByName(name);
    if (!sh) { log.push(name + ': tab not found'); continue; }
    const last = sh.getLastRow();
    if (last < FIRST_ENTRY_ROW) { log.push(name + ': no entries'); continue; }
    const dates = sh.getRange(FIRST_ENTRY_ROW, 2, last - FIRST_ENTRY_ROW + 1, 1).getValues();
    const own = dates.filter(r => r[0] instanceof Date && budgetMonth_(r[0]).year === year).length;
    if (own) {
      log.push('STOPPED: ' + name + ' already has ' + own + ' entr(ies) belonging to ' + year +
               '. This looks like the live workbook, so nothing was cleared. ' +
               'If this IS the new copy, rename the file to the new year first (e.g. 2027 Monthly Expenses).');
      log.forEach(l => Logger.log(l));
      return;
    }
    const n = dates.filter(r => r[0] !== '').length;
    plan.push({ sh, last, n });
  }

  plan.forEach(p => {
    log.push(p.sh.getName() + ': ' + (dryRun ? 'would clear ' : 'cleared ') + p.n + ' entr(ies), rows ' + FIRST_ENTRY_ROW + '-' + p.last);
    if (!dryRun) {
      // Clear values only: row count, formats, dropdowns and every formula
      // range that points at the entry area stay exactly as they are.
      p.sh.getRange(FIRST_ENTRY_ROW, 2, p.last - FIRST_ENTRY_ROW + 1, 6).clearContent();
    }
  });

  ss.getSheets().forEach(sh => {
    const n = sh.getName();
    if (n.indexOf(String(prev)) === -1) return;
    const nn = n.split(String(prev)).join(String(year));
    log.push((dryRun ? 'Would rename tab "' : 'Renamed tab "') + n + '" to "' + nn + '"');
    if (!dryRun) sh.setName(nn); // formulas that point at it follow the new name
  });

  const errors = ss.getSheetByName('Errors');
  if (errors) {
    log.push(dryRun ? 'Would delete the Errors tab' : 'Deleted the Errors tab');
    if (!dryRun) ss.deleteSheet(errors);
  }

  // Anything above the entries or on other tabs that still says last year
  const hits = ss.createTextFinder(String(prev)).findAll()
    .filter(r => !(MONTH_NAMES.indexOf(r.getSheet().getName()) !== -1 && r.getRow() >= FIRST_ENTRY_ROW))
    .filter(r => !(r.getValue() instanceof Date) && !/TODAY\(\)/i.test(r.getFormula())) // dates like TODAY() are not hard-coded years
    .map(r => r.getSheet().getName() + '!' + r.getA1Notation() + ' = "' + String(r.getDisplayValue()).slice(0, 60) + '"');
  if (hits.length) {
    log.push('Cells that mention ' + prev + ' (check whether they should say ' + year + '):');
    hits.slice(0, 50).forEach(h => log.push('  ' + h));
    if (hits.length > 50) log.push('  …and ' + (hits.length - 50) + ' more');
  } else {
    log.push('No other cells mention ' + prev + '.');
  }
  linkOpeningBalance_(ss, year, prev, dryRun, log);
  log.forEach(l => Logger.log(l));
}

/**
 * New-year copy only: clears last year's income figures and makes the opening
 * balance read last year's closing balance from the previous workbook.
 */
function linkOpeningBalance_(ss, year, prev, dryRun, log) {
  const glance = ss.getSheets().filter(s => /at a glance/i.test(s.getName()))[0];
  if (!glance || String(glance.getRange(GLANCE_INCOME_ROW, 2).getValue()).trim() !== 'Income') {
    log.push('No Income / Balance rows on the "at a Glance" tab (run applyWorkbookUpdates in last year\'s workbook first). ' +
             'Type the monthly income figures in by hand.');
    return;
  }
  log.push((dryRun ? 'Would clear' : 'Cleared') + ' last year\'s income figures (C' + GLANCE_INCOME_ROW + ':N' + GLANCE_INCOME_ROW + '). Type ' + year + '\'s as they come in.');
  if (!dryRun) glance.getRange(GLANCE_INCOME_ROW, 3, 1, 12).clearContent();

  const prevName = ss.getName().split(String(year)).join(String(prev));
  const found = [];
  const it = DriveApp.getFilesByName(prevName);
  while (it.hasNext()) {
    const f = it.next();
    if (f.getMimeType() === MimeType.GOOGLE_SHEETS && !f.isTrashed() && f.getId() !== ss.getId()) found.push(f);
  }
  if (!found.length) {
    log.push('Could not find last year\'s workbook "' + prevName + '". Type the opening balance into ' + GLANCE_OPENING_CELL + ' by hand.');
    return;
  }
  found.sort((a, b) => b.getLastUpdated() - a.getLastUpdated());
  if (found.length > 1) log.push('Note: ' + found.length + ' files are named "' + prevName + '"; using the most recently changed one.');
  log.push((dryRun ? 'Would link' : 'Linked') + ' the opening balance (' + GLANCE_OPENING_CELL + ') to the closing balance of "' + prevName + '".');
  if (!dryRun) {
    glance.getRange(GLANCE_PREV_ID_CELL).setValue(found[0].getId());
    glance.getRange(GLANCE_OPENING_CELL).setFormula('=IMPORTRANGE(' + GLANCE_PREV_ID_CELL + ',"ClosingBalance")');
    log.push('ONE MANUAL STEP: open the "at a Glance" tab, tap cell ' + GLANCE_OPENING_CELL +
             ' (it shows #REF!), and tap "Allow access". Google asks this once, to let this file read last year\'s.');
  }
}

// ── One-time setup: run manually once ─────────────────────────────────────────
/**
 * Adds a "Raw Input" header to column G, row 39, of every monthly sheet
 * that doesn't already have one. Safe to run more than once.
 */
function addRawInputHeaders() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let added = 0, already = 0, missing = [];

  MONTH_NAMES.forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) { missing.push(name); return; }

    const cell = sheet.getRange(HEADER_ROW, RAW_INPUT_COL);
    if (cell.getValue() === '' || cell.getValue() === null) {
      cell.setValue('Raw Input');
      added++;
    } else {
      already++;
    }
  });

  let msg = 'Added "Raw Input" header to ' + added + ' sheet(s). ' +
            already + ' already had it.';
  if (missing.length) msg += ' Sheets not found: ' + missing.join(', ');

  Logger.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (_) {} // no popup when run from the editor
}

// ── Error logger ──────────────────────────────────────────────────────────────
function logError_(msg, body) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let errSheet = ss.getSheetByName('Errors');
    if (!errSheet) {
      errSheet = ss.insertSheet('Errors');
      errSheet.appendRow(['Timestamp', 'Error', 'Request body']);
    }
    // Drop the photo data (huge, not useful) and never store the passphrase
    const short = String(body)
      .replace(/"raw_image_data"\s*:\s*"[^"]*"/, '"raw_image_data":"(omitted)"')
      .replace(/"passphrase"\s*:\s*"(?:[^"\\]|\\.)*"/g, '"passphrase":"(omitted)"')
      .slice(0, 2000);
    errSheet.appendRow([new Date().toISOString(), msg, short]);
  } catch (_) {}
}
