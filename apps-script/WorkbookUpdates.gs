/**
 * One-time workbook updates for "2026 Monthly Expenses" (and any copy of it).
 * Written after inspecting the real workbook layout on 12 December 2026.
 *
 * WHAT IT CHANGES (no rows or columns are inserted or deleted):
 *
 *   1. Masterlist: adds "Education" to the category list (A3:A25) in
 *      alphabetical order, between "Dry Cleaning" and "Entertainment".
 *      Every monthly tab reads its category labels from the Masterlist by
 *      position (B12 = Masterlist!A3 … B34 = Masterlist!A25) and totals each
 *      category with SUMIF on that label, so all 12 months, past ones
 *      included, pick up Education automatically. The Category dropdown on
 *      entry rows already covers Masterlist!A3:A25, so it includes Education.
 *
 *   2. Monthly tabs, column G (%): extends the share-of-total formula to the
 *      spare rows 32-34 (it stopped at row 31) and shows a blank instead of
 *      #DIV/0! in months with no spending yet.
 *
 *   3. "… at a Glance" tab:
 *      - Category names now come from the Masterlist (they were typed in, so
 *        they would have pointed at the wrong rows once Education was added).
 *      - Rows 6-28 cover all 23 category slots; spare ones stay blank.
 *      - FIXES A BUG: the yearly total column (O) summed March-December only
 *        (=SUM(E6:N6)), leaving out January and February. It now sums C:N.
 *      - The header "2025 Totals" becomes "Year Total", so it is right in
 *        every year's copy.
 *
 *   4. Checks (read-only, written to the log): for each month, the category
 *      total vs the Visa + Cash total, and entries that look wrong (date in
 *      another year, text in the date column, missing amount, blank rows
 *      between entries). Nothing is changed for these; fix them by hand.
 *
 * HOW TO RUN
 *   0. Back up first: File > Make a copy (name it e.g. "BACKUP 2026 Monthly
 *      Expenses before Education").
 *   1. Extensions > Apps Script > + (Add a file) > Script, name it
 *      WorkbookUpdates, paste this file, Save.
 *   2. Function dropdown: previewWorkbookUpdates > ▷ Run. Nothing changes.
 *      Read View > Execution log.
 *   3. If the plan looks right: applyWorkbookUpdates > ▷ Run.
 *   4. Check the "at a Glance" tab: Education appears after Dry Cleaning, and
 *      the Year Total column now includes January and February.
 *   Running it again is safe: finished steps are reported as "already done".
 */

var WU_NEW_CATEGORY = 'Education';
var WU_MONTHS = ['January','February','March','April','May','June',
                 'July','August','September','October','November','December'];
var WU_MASTER_FIRST = 3, WU_MASTER_LAST = 25;  // Masterlist!A3:A25 (23 slots)
var WU_MONTH_CAT_FIRST = 12;                    // monthly B12:B34 <- Masterlist A3:A25
var WU_GLANCE_FIRST = 6;                        // Glance rows 6-28 <- monthly rows 12-34
var WU_GLANCE_TOTAL_ROW = 30;
var WU_ENTRY_FIRST = 41;

function previewWorkbookUpdates() { runWorkbookUpdates_(true); }
function applyWorkbookUpdates()   { runWorkbookUpdates_(false); }

function runWorkbookUpdates_(dryRun) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = [dryRun ? '=== PREVIEW: nothing will be changed ===' : '=== APPLYING ==='];
  var slots = WU_MASTER_LAST - WU_MASTER_FIRST + 1;

  // ── 1. Masterlist ──────────────────────────────────────────────────────────
  var master = ss.getSheetByName('Masterlist');
  if (!master) throw new Error('No "Masterlist" tab found.');
  var listRange = master.getRange(WU_MASTER_FIRST, 1, slots, 1);
  var cats = listRange.getValues().map(function (r) { return String(r[0]).trim(); }).filter(String);
  if (cats.indexOf(WU_NEW_CATEGORY) !== -1) {
    log.push('Masterlist: already has ' + WU_NEW_CATEGORY);
  } else {
    if (cats.length >= slots) throw new Error('Masterlist A3:A25 is full; no free slot for ' + WU_NEW_CATEGORY + '.');
    // Insert before the first name that sorts after it; keeps the existing order otherwise
    var at = cats.length;
    for (var i = 0; i < cats.length; i++) {
      if (cats[i].toLowerCase().localeCompare(WU_NEW_CATEGORY.toLowerCase()) > 0) { at = i; break; }
    }
    var updated = cats.slice(0, at).concat([WU_NEW_CATEGORY], cats.slice(at));
    log.push('Masterlist: ' + (dryRun ? 'would add ' : 'added ') + WU_NEW_CATEGORY + ' at A' + (WU_MASTER_FIRST + at) +
             ' (between "' + (cats[at - 1] || '-') + '" and "' + (cats[at] || '-') + '"). New list: ' + updated.join(', '));
    if (!dryRun) {
      var out = [];
      for (var k = 0; k < slots; k++) out.push([updated[k] || '']);
      listRange.setValues(out);
    }
  }

  // ── 2. Monthly tabs: % column ──────────────────────────────────────────────
  WU_MONTHS.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) { log.push(name + ': tab not found, skipped'); return; }
    var check = sh.getRange(WU_MONTH_CAT_FIRST, 2).getFormula();
    if (check.replace(/\s/g, '') !== '=Masterlist!A' + WU_MASTER_FIRST) {
      log.push(name + ': B12 is "' + check + '", not =Masterlist!A3. Layout differs, skipped');
      return;
    }
    var formulas = [];
    for (var r = WU_MONTH_CAT_FIRST; r < WU_MONTH_CAT_FIRST + slots; r++) {
      formulas.push(['=IF(OR($B' + r + '="",$E$5=0),"",E' + r + '/$E$5)']);
    }
    var g = sh.getRange(WU_MONTH_CAT_FIRST, 7, slots, 1);
    var same = g.getFormulas().every(function (f, idx) { return f[0] === formulas[idx][0]; });
    if (same) { log.push(name + ': % column already done'); return; }
    log.push(name + ': ' + (dryRun ? 'would set' : 'set') + ' % formulas in G12:G34');
    if (!dryRun) {
      g.setFormulas(formulas);
      sh.getRange('G12').copyTo(sh.getRange('G13:G34'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      sh.getRange('D31').copyTo(sh.getRange('D32:D34'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    }
  });

  // ── 3. "at a Glance" tab ───────────────────────────────────────────────────
  var glance = ss.getSheets().filter(function (s) { return /at a glance/i.test(s.getName()); })[0];
  if (!glance) {
    log.push('No "… at a Glance" tab found, skipped');
  } else {
    var gname = glance.getName();
    var rows = [];
    for (var s = 0; s < slots; s++) {
      var gr = WU_GLANCE_FIRST + s, mr = WU_MONTH_CAT_FIRST + s, ml = WU_MASTER_FIRST + s;
      var row = ['=IF(Masterlist!A' + ml + '="","",Masterlist!A' + ml + ')', ''];
      WU_MONTHS.forEach(function (m) { row.push("='" + m + "'!E" + mr); });
      row.push('=SUM(C' + gr + ':N' + gr + ')');
      rows.push(row);
    }
    var lastG = WU_GLANCE_FIRST + slots - 1; // 28
    var totals = [];
    for (var c = 0; c < 12; c++) {
      var col = String.fromCharCode(67 + c); // C..N
      totals.push('=SUM(' + col + WU_GLANCE_FIRST + ':' + col + (WU_GLANCE_TOTAL_ROW - 1) + ')');
    }
    totals.push('=SUM(C' + WU_GLANCE_TOTAL_ROW + ':N' + WU_GLANCE_TOTAL_ROW + ')');

    var oldO6 = glance.getRange('O6').getFormula(), oldO30 = glance.getRange('O30').getFormula();
    log.push(gname + ': ' + (dryRun ? 'would set' : 'set') + ' rows ' + WU_GLANCE_FIRST + '-' + lastG +
             ' (names from Masterlist, month columns, Year Total = SUM(C:N)), totals row ' + WU_GLANCE_TOTAL_ROW +
             '. Year Total was ' + oldO6 + ' / ' + oldO30 + ', which left out January and February.');
    log.push(gname + ': ' + (dryRun ? 'would rename' : 'renamed') + ' O5 "' + glance.getRange('O5').getDisplayValue() + '" to "Year Total"');
    if (!dryRun) {
      glance.getRange(WU_GLANCE_FIRST, 1, slots, 15).setFormulas(rows);
      glance.getRange(WU_GLANCE_TOTAL_ROW, 3, 1, 13).setFormulas([totals]);
      glance.getRange('O5').setValue('Year Total');
      // Formats for the newly used rows: same as the last original category row (25)
      glance.getRange('A25:O25').copyTo(glance.getRange('A26:O' + lastG), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    }
  }

  if (!dryRun) SpreadsheetApp.flush();

  // ── 4. Checks (read-only) ──────────────────────────────────────────────────
  log.push('--- Checks (nothing changed) ---');
  WU_MONTHS.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var catTotal = Number(sh.getRange('E10').getValue()) || 0;
    var payTotal = Number(sh.getRange('E5').getValue()) || 0;
    if (Math.abs(catTotal - payTotal) > 0.005) {
      log.push(name + ': category total ' + catTotal.toFixed(2) + ' vs Visa+Cash total ' + payTotal.toFixed(2) +
               '. Some entry has a category or method that is not on the list, or a missing amount.');
    }
    wuEntryIssues_(sh, ss).forEach(function (l) { log.push(name + ': ' + l); });
  });

  log.forEach(function (l) { Logger.log(l); });
}

/** Lists entries that look wrong. Read-only. */
function wuEntryIssues_(sh, ss) {
  var last = sh.getLastRow();
  if (last < WU_ENTRY_FIRST) return [];
  var m = ss.getName().match(/(?:^|\D)(20\d\d)(?:\D|$)/);
  var year = m ? Number(m[1]) : null;
  var tz = ss.getSpreadsheetTimeZone();
  var vals = sh.getRange(WU_ENTRY_FIRST, 2, last - WU_ENTRY_FIRST + 1, 6).getValues(); // B:G
  var used = [], issues = [];
  vals.forEach(function (r, i) {
    var row = WU_ENTRY_FIRST + i;
    var any = r.some(function (v) { return v !== '' && v !== null; });
    if (!any) return;
    used.push(row);
    var d = r[0], amt = r[1];
    if (!(d instanceof Date)) issues.push('row ' + row + ': date column contains "' + d + '" (' + r[2] + ')');
    else if (year && d.getFullYear() !== year) issues.push('row ' + row + ': dated ' + Utilities.formatDate(d, tz, 'dd/MM/yyyy') + ', not ' + year + ' (' + r[2] + ')');
    if (amt === '' || amt === null) issues.push('row ' + row + ': no amount (' + r[2] + ')');
  });
  if (used.length) {
    var gaps = [];
    for (var x = used[0]; x <= used[used.length - 1]; x++) if (used.indexOf(x) === -1) gaps.push(x);
    if (gaps.length) issues.push('blank rows between entries: ' + gaps.join(', '));
  }
  return issues;
}
