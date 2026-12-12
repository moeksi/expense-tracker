/**
 * STATUS: DRAFT. Written from the brief's description of the layout, not
 * from the workbook itself. Do not run addEducationCategory until the
 * layout has been checked against the real 2026 workbook.
 *
 * One-time script: adds the "Education" category to every tab of the
 * expense workbook (Masterlist, all monthly tabs, past months included, and
 * any other tab with a category list).
 *
 * HOW TO RUN
 *   0. Make a backup first: File > Make a copy. This script changes the
 *      structure of every tab and was written without seeing the sheet.
 *   1. Paste this file into the Apps Script editor as a new script file.
 *   2. Run  previewEducationCategory  . It changes nothing; open
 *      View > Execution log to see what it found and what it would do.
 *   3. If the plan looks right, run  addEducationCategory  .
 *   4. Check the log, then check one monthly tab: Education should appear
 *      between Dry Cleaning and Entertainment, totals should be unchanged,
 *      and the Date header should still be on row 39.
 *   Running it twice is safe: tabs that already have Education are skipped.
 *
 * WHAT IT DOES
 *   It looks for a category list: a cell "Entertainment" directly below
 *   "Dry Cleaning" (alphabetical order, as in the app). Education is inserted
 *   between them, so every range that covers the list (dropdown sources,
 *   SUM / SUMIF ranges, named ranges) grows to include it automatically.
 *   The new row copies the formulas of the Dry Cleaning row (so a SUMIF
 *   pointing at its own label works for Education) but not its typed-in
 *   numbers such as a budget, which are left blank for you to fill in.
 *
 *   Monthly tabs: the entry area must stay at header row 39 / first entry row
 *   41, because the logging script writes there. So a full row is inserted in
 *   the summary and one completely empty row between the summary and row 39
 *   is removed. If there is no empty row to remove, that tab is skipped and
 *   reported instead of shifting your entries.
 *
 *   Category dropdowns on entry rows (column E): if they use a typed list of
 *   items, Education is added to it; if they point at a range (e.g. the
 *   Masterlist), the log confirms whether Education is now inside that range.
 */

var NEW_CAT     = 'Education';
var CAT_ABOVE   = 'Dry Cleaning';
var CAT_BELOW   = 'Entertainment';
var HEADER_ROW  = 39; // Date / Amount / ... header row on monthly tabs
var FIRST_ROW   = 41; // first entry row on monthly tabs
var CAT_COL     = 5;  // column E = Category on entry rows
var MONTHLY_LAST_COL = 7; // monthly tabs: only look in B:G. H:K hold an unused
                          // budget table that may repeat the category names.

function previewEducationCategory() { runAddCategory_(true); }
function addEducationCategory()     { runAddCategory_(false); }

function runAddCategory_(dryRun) {
  var ss = SpreadsheetApp.getActive();
  var log = [];
  log.push(dryRun ? '=== PREVIEW: nothing will be changed ===' : '=== APPLYING CHANGES ===');

  // Monthly tabs first: other tabs (Overview) may copy formulas that point at
  // monthly rows, and those must already be in their final position.
  var all = ss.getSheets().filter(function (sh) { return sh.getName() !== 'Errors'; });
  var sheets = all.filter(isMonthlyTab_).concat(all.filter(function (sh) { return !isMonthlyTab_(sh); }));

  // Pass 1: insert Education into every category list
  sheets.forEach(function (sh) {
    try {
      log.push('[' + sh.getName() + '] ' + addToSheet_(sh, isMonthlyTab_(sh), dryRun).join(' | '));
    } catch (err) {
      log.push('[' + sh.getName() + '] ERROR: ' + err);
    }
  });

  // Pass 2: check the entry-row dropdowns, now that the Masterlist is updated
  if (!dryRun) SpreadsheetApp.flush();
  sheets.filter(isMonthlyTab_).forEach(function (sh) {
    try {
      log.push('[' + sh.getName() + '] dropdown: ' + fixValidation_(sh, dryRun));
    } catch (err) {
      log.push('[' + sh.getName() + '] dropdown ERROR: ' + err);
    }
  });

  log.forEach(function (l) { Logger.log(l); });
  return log.join('\n');
}

function isMonthlyTab_(sh) {
  if (sh.getMaxRows() < HEADER_ROW) return false;
  var h = String(sh.getRange(HEADER_ROW, 2).getDisplayValue()).toLowerCase();
  return h.indexOf('date') !== -1;
}

function addToSheet_(sh, monthly, dryRun) {
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (!lastRow || !lastCol) return ['empty tab, skipped'];

  // On monthly tabs only look above the entry area: entry rows can contain
  // "Dry Cleaning" followed by "Entertainment" by coincidence.
  var scanRows = monthly ? Math.min(lastRow, HEADER_ROW - 1) : lastRow;
  var scanCols = monthly ? Math.min(lastCol, MONTHLY_LAST_COL) : lastCol;
  var vals = sh.getRange(1, 1, scanRows, lastCol).getDisplayValues();

  var hits = [], already = 0;
  for (var r = 1; r < scanRows; r++) {
    for (var c = 0; c < scanCols; c++) {
      if (vals[r][c].trim() !== CAT_BELOW) continue;
      var above = vals[r - 1][c].trim();
      if (above === CAT_ABOVE) hits.push({ row: r + 1, col: c + 1 });
      else if (above === NEW_CAT) already++;
    }
  }
  if (!hits.length) {
    return [already ? 'already has ' + NEW_CAT + ', skipped'
                    : 'no "' + CAT_ABOVE + '" > "' + CAT_BELOW + '" list found, nothing to do'];
  }

  var out = [];
  // Bottom-up, so inserting one list does not move the next one's position
  hits.sort(function (a, b) { return b.row - a.row; });
  hits.forEach(function (h) {
    out.push(monthly ? insertMonthly_(sh, h, vals, dryRun) : insertInTable_(sh, h, vals, dryRun));
  });
  return out;
}

/** Monthly tab: insert a full row in the summary, remove one empty spacer row. */
function insertMonthly_(sh, hit, vals, dryRun) {
  var lastCol = sh.getLastColumn();
  var where = colLetter_(hit.col) + hit.row;

  // End of the category list in this column
  var end = hit.row;
  while (end < vals.length && vals[end][hit.col - 1].trim() !== '') end++;

  // Deepest completely empty row between the list and the header row
  var formulas = sh.getRange(1, 1, HEADER_ROW - 1, lastCol).getFormulas();
  var allVals = sh.getRange(1, 1, HEADER_ROW - 1, lastCol).getDisplayValues();
  var spacer = -1;
  for (var r = HEADER_ROW - 1; r > end; r--) {
    var empty = allVals[r - 1].every(function (v) { return v === ''; }) &&
                formulas[r - 1].every(function (f) { return f === ''; });
    if (empty) { spacer = r; break; }
  }
  if (spacer === -1) {
    return 'SKIPPED list at ' + where + ': no empty row between the summary and row ' +
           HEADER_ROW + ', so adding a row would move the entry area. Add ' + NEW_CAT + ' here by hand.';
  }
  if (dryRun) {
    return 'would insert ' + NEW_CAT + ' at row ' + hit.row + ' (list at ' + where +
           ') and remove empty row ' + spacer + ' to keep the header on row ' + HEADER_ROW;
  }

  var headerBefore = sh.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0].join('|');
  sh.insertRowBefore(hit.row);
  fillNewRow_(sh, hit.row, 1, lastCol, hit.col);
  sh.deleteRow(spacer + 1); // it moved down by one
  var headerAfter = sh.getRange(HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0].join('|');

  return 'inserted ' + NEW_CAT + ' at row ' + hit.row + ', removed empty row ' + spacer +
         (headerBefore === headerAfter ? ', header still on row ' + HEADER_ROW
                                       : ' — WARNING: row ' + HEADER_ROW + ' changed, check this tab');
}

/** Other tabs (Masterlist, summaries): shift only this table's columns down. */
function insertInTable_(sh, hit, vals, dryRun) {
  var row = vals[hit.row - 1];
  var c0 = hit.col - 1, c1 = hit.col - 1;
  while (c0 - 1 >= 0 && row[c0 - 1].trim() !== '') c0--;
  while (c1 + 1 < row.length && row[c1 + 1].trim() !== '') c1++;
  var width = c1 - c0 + 1;
  var span = colLetter_(c0 + 1) + ':' + colLetter_(c1 + 1);

  if (dryRun) {
    return 'would insert ' + NEW_CAT + ' at row ' + hit.row + ' in columns ' + span +
           ' (cells below shift down, other columns untouched)';
  }
  sh.getRange(hit.row, c0 + 1, 1, width).insertCells(SpreadsheetApp.Dimension.ROWS);
  fillNewRow_(sh, hit.row, c0 + 1, width, hit.col);
  return 'inserted ' + NEW_CAT + ' at row ' + hit.row + ' in columns ' + span;
}

/**
 * Copies the row above (Dry Cleaning) into the new row: formats and formulas,
 * not typed-in numbers. Then writes the label.
 */
function fillNewRow_(sh, rowNum, col, width, labelCol) {
  var src = sh.getRange(rowNum - 1, col, 1, width);
  var dst = sh.getRange(rowNum, col, 1, width);
  src.copyTo(dst); // formulas shift by one row, so SUMIF(…, B12, …) points at the new label
  var f = dst.getFormulas()[0];
  for (var i = 0; i < width; i++) {
    if (!f[i]) dst.getCell(1, i + 1).clearContent();
  }
  sh.getRange(rowNum, labelCol).setValue(NEW_CAT);
}

/** Makes sure the Category dropdown on entry rows accepts Education. */
function fixValidation_(sh, dryRun) {
  var cell = sh.getRange(FIRST_ROW, CAT_COL);
  var rule = cell.getDataValidation();
  if (!rule) return 'no dropdown on ' + colLetter_(CAT_COL) + FIRST_ROW + ', nothing to do';

  var type = rule.getCriteriaType();
  var args = rule.getCriteriaValues();

  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    var items = args[0].slice();
    if (items.indexOf(NEW_CAT) !== -1) return 'typed list already has ' + NEW_CAT;
    if (dryRun) return 'would add ' + NEW_CAT + ' to the typed list';
    var i = items.indexOf(CAT_BELOW);
    if (i === -1) items.push(NEW_CAT); else items.splice(i, 0, NEW_CAT);
    var newRule = rule.copy().requireValueInList(items, args[1]).build();
    sh.getRange(FIRST_ROW, CAT_COL, sh.getMaxRows() - FIRST_ROW + 1, 1).setDataValidation(newRule);
    return 'added ' + NEW_CAT + ' to the typed list';
  }

  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) {
    var range = args[0];
    var found = range.getDisplayValues().some(function (r) {
      return r.some(function (v) { return v.trim() === NEW_CAT; });
    });
    var a1 = range.getSheet().getName() + '!' + range.getA1Notation();
    if (found) return 'points at ' + a1 + ', which includes ' + NEW_CAT;
    return (dryRun ? 'points at ' + a1 + '; it should include ' + NEW_CAT + ' once the Masterlist is updated'
                   : 'WARNING: points at ' + a1 + ', which does NOT include ' + NEW_CAT + '. Widen that range by hand.');
  }
  return 'dropdown type ' + type + ', not changed';
}

function colLetter_(n) {
  var s = '';
  while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
