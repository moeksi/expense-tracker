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
 *   4. "… at a Glance" tab, income and balance (rows 32-37):
 *      - Each month's income was typed inside its Savings formula
 *        (e.g. =if(N30>0, 18715-N30, "")). It moves to its own "Income" row
 *        (row 32), as typed, so it is easy to see and change.
 *      - Savings (row 33) = Income - Total Expenses, shown once a month has
 *        both. Same result as before for every month that has an income.
 *      - New "Balance" row (34): opening balance plus savings so far. The
 *        Year Total column shows the closing balance (named ClosingBalance).
 *      - New "Opening balance" cell C36 (named StartingBalance, replacing the
 *        broken name of the same name). Starts at 0: type your real balance
 *        on 1 January 2026 there. From 2027 on, prepareNewYear links it to
 *        the previous year's ClosingBalance automatically.
 *
 *   5. Checks (read-only, written to the log): for each month, the category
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

    // Already done? Compare ignoring quotes, spaces and letter case (Sheets
    // stores ='January'!E12 as =January!E12)
    var norm = function (f) { return String(f).replace(/['\s]/g, '').toUpperCase(); };
    var haveRows = glance.getRange(WU_GLANCE_FIRST, 1, slots, 15).getFormulas();
    var haveTot = glance.getRange(WU_GLANCE_TOTAL_ROW, 3, 1, 13).getFormulas()[0];
    var done = rows.every(function (row, i) { return row.every(function (f, j) { return norm(f) === norm(haveRows[i][j]); }); }) &&
               totals.every(function (f, j) { return norm(f) === norm(haveTot[j]); }) &&
               glance.getRange('O5').getDisplayValue() === 'Year Total';
    if (done) { log.push(gname + ': category rows, totals and Year Total already done'); }
    else {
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
  }

  // ── 4. Income, savings and balance ─────────────────────────────────────────
  if (glance) {
    wuIncomeAndBalance_(ss, glance, dryRun, log);
    wuBalanceNames_(ss, glance, dryRun, log);
  }

  if (!dryRun) SpreadsheetApp.flush();

  // ── 5. Checks (read-only) ──────────────────────────────────────────────────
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

/** Step 4: Income row, Savings from it, running Balance, opening/closing balance. */
function wuIncomeAndBalance_(ss, glance, dryRun, log) {
  var gname = glance.getName();
  if (String(glance.getRange('B32').getValue()).trim() === 'Income') {
    log.push(gname + ': Income / Balance rows already done');
    return;
  }
  // The rows used must be free (row 33 holds the current Savings row)
  var busy = [];
  [32, 34, 35, 36, 37].forEach(function (r) {
    var v = glance.getRange(r, 1, 1, 15).getValues()[0], f = glance.getRange(r, 1, 1, 15).getFormulas()[0];
    if (v.some(function (x) { return x !== ''; }) || f.some(String)) busy.push(r);
  });
  if (busy.length) { log.push(gname + ': rows ' + busy.join(', ') + ' are not empty, so the Income / Balance step was skipped'); return; }
  if (String(glance.getRange('B33').getValue()).trim() !== 'Savings') {
    log.push(gname + ': B33 is not "Savings", so the Income / Balance step was skipped'); return;
  }

  // Pull each month's income out of its Savings formula, e.g. =if(D30>0, 19493.5+500+500-D30,"")
  var savingF = glance.getRange(33, 3, 1, 12).getFormulas()[0];
  var income = [], unread = [];
  savingF.forEach(function (f, i) {
    var col = String.fromCharCode(67 + i);
    var m = f.replace(/\s+/g, '').match(new RegExp('^=if\\(' + col + '30>0,(.+)-' + col + '30,""\\)$', 'i'));
    if (!f) income.push('');
    else if (m) income.push(/^[0-9.]+$/.test(m[1]) ? Number(m[1]) : '=' + m[1]);
    else { income.push(''); unread.push(col + '33: ' + f); }
  });
  if (unread.length) { log.push(gname + ': could not read the income from ' + unread.join('; ') + '. Step skipped, nothing changed.'); return; }

  var cols = 'CDEFGHIJKLMN'.split('');
  var savings = cols.map(function (c) { return '=IF(OR(' + c + '30=0,' + c + '32=""),"",' + c + '32-' + c + '30)'; });
  log.push(gname + ': ' + (dryRun ? 'would move' : 'moved') + ' the monthly incomes into row 32: ' +
           income.map(function (x, i) { return cols[i] + '=' + (x === '' ? '-' : x); }).join(', '));
  log.push(gname + ': ' + (dryRun ? 'would add' : 'added') + ' Savings = Income - Expenses (row 33), Balance (row 34), ' +
           'Opening balance C36 = 0 (named StartingBalance; type your 1 Jan 2026 balance there), closing balance O34 (named ClosingBalance)');
  if (dryRun) return;

  glance.getRange('B32').setValue('Income');
  glance.getRange(32, 3, 1, 12).setValues([income.map(function (x) { return typeof x === 'string' && x.charAt(0) === '=' ? '' : x; })]);
  income.forEach(function (x, i) { if (typeof x === 'string' && x.charAt(0) === '=') glance.getRange(32, 3 + i).setFormula(x); });
  glance.getRange('O32').setFormula('=SUM(C32:N32)');
  glance.getRange(33, 3, 1, 12).setFormulas([savings]);
  glance.getRange('O33').setFormula('=IF(COUNT(C33:N33)=0,"",SUM(C33:N33))');
  glance.getRange('B34').setValue('Balance'); // its formulas are written by wuBalanceNames_
  glance.getRange('B36').setValue('Opening balance');
  glance.getRange('C36').setValue(0);
  glance.getRange('B37').setValue('Previous year file ID');

  // Formats: copy the Savings row's look (incl. red/green colouring)
  glance.getRange('B33:O33').copyTo(glance.getRange('B32:O32'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  glance.getRange('B33:O33').copyTo(glance.getRange('B34:O34'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  glance.getRange('B33').copyTo(glance.getRange('B36:B37'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  glance.getRange('C33').copyTo(glance.getRange('C36'), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
}

/**
 * Step 4b: named ranges StartingBalance (C36) and ClosingBalance (O34), then the
 * Balance formulas that use them. Runs every time and only fixes what is
 * missing, so it also repairs a workbook where step 4 stopped halfway.
 * Names are created BEFORE the formulas: a formula that names a range that
 * does not exist yet is turned into #REF! by Sheets.
 */
function wuBalanceNames_(ss, glance, dryRun, log) {
  var gname = glance.getName();
  if (String(glance.getRange('B34').getValue()).trim() !== 'Balance') return; // step 4 not applied yet

  var want = { StartingBalance: 'C36', ClosingBalance: 'O34' };
  var existing = {};
  ss.getNamedRanges().forEach(function (nr) { existing[nr.getName()] = nr; });
  var todo = Object.keys(want).filter(function (n) {
    var nr = existing[n];
    if (!nr) return true;
    try {
      var r = nr.getRange();
      return !(r.getSheet().getName() === gname && r.getA1Notation() === want[n]);
    } catch (e) { return true; } // name points at a deleted range
  });

  var cols = 'CDEFGHIJKLMN'.split('');
  var balance = cols.map(function (c) { return '=IF(' + c + '33="","",StartingBalance+SUM($C$33:' + c + '33))'; });
  balance.push('=StartingBalance+SUM(C33:N33)');
  var current = glance.getRange(34, 3, 1, 13).getFormulas()[0];
  var formulasOk = current.every(function (f, i) { return f.replace(/\s/g, '') === balance[i]; });

  if (!todo.length && formulasOk) { log.push(gname + ': balance names and formulas already done'); return; }
  todo.forEach(function (n) {
    log.push(gname + ': ' + (dryRun ? 'would point' : 'pointed') + ' the name ' + n + ' at ' + want[n] + (existing[n] ? '' : ' (new)'));
  });
  if (!formulasOk) log.push(gname + ': ' + (dryRun ? 'would write' : 'wrote') + ' the Balance formulas (C34:O34)');
  if (dryRun) return;

  todo.forEach(function (n) {
    var range = glance.getRange(want[n]);
    if (existing[n]) existing[n].setRange(range);
    else ss.setNamedRange(n, range);
  });
  SpreadsheetApp.flush(); // names must exist before the formulas that use them
  glance.getRange(34, 3, 1, 13).setFormulas([balance]);
}

// ─────────────────────────────────────────────────────────────────────────────
// CHART FIX: make the category charts read every category slot.
//
// The 12 "<Month> Summary" doughnuts read B12:B31 / E12:E31 (20 rows), and the
// "at a Glance" line chart reads rows 6-22, so since Education was added they
// leave out the last categories. This extends them to all 23 slots
// (monthly rows 12-34, "at a Glance" rows 6-28), so a category added to the
// Masterlist later appears in the charts with no further change.
// Chart type, colours, titles, options and position are kept.
//
//   previewChartFixes: lists every chart's current data ranges and the plan.
//                      Changes nothing.
//   applyChartFixes:   applies the plan. Running it again is safe.
//
// If the "at a Glance" chart then shows empty legend entries for the unused
// slots, set CF_GLANCE_ALL_SLOTS to false and run applyChartFixes again: the
// chart then stops at the last category in use.
// To undo: File > Version history, or rerun with different settings.
// ─────────────────────────────────────────────────────────────────────────────

var CF_MONTH_FIRST = 12, CF_MONTH_LAST = 34;   // monthly category rows
var CF_GLANCE_FIRST = 6, CF_GLANCE_LAST = 28;  // "at a Glance" category rows
var CF_GLANCE_ALL_SLOTS = true;

function previewChartFixes() { runChartFixes_(true); }
function applyChartFixes()   { runChartFixes_(false); }

function runChartFixes_(dryRun) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var log = [dryRun ? '=== CHARTS PREVIEW: nothing will be changed ===' : '=== CHARTS: APPLYING ==='];
  ss.getSheets().forEach(function (sh) {
    var name = sh.getName();
    var monthly = WU_MONTHS.indexOf(name) !== -1;
    var glance = /at a glance/i.test(name);
    if (!monthly && !glance) return;

    var first = monthly ? CF_MONTH_FIRST : CF_GLANCE_FIRST;
    var last = monthly ? CF_MONTH_LAST : (CF_GLANCE_ALL_SLOTS ? CF_GLANCE_LAST : cfLastUsedRow_(sh));

    sh.getCharts().forEach(function (chart, i) {
      var ranges = chart.getRanges();
      var before = ranges.map(function (r) { return r.getA1Notation(); }).join(', ');
      var label = name + ', chart ' + (i + 1) + ' (' + cfType_(chart) + ', ' + ranges.length + ' range(s))';
      var plan = cfPlan_(sh, ranges, first, last, glance);
      if (!plan) { log.push(label + ': ' + before + '  ->  not a category chart, left as is'); return; }
      var after = plan.map(function (r) { return r.getA1Notation(); }).join(', ');
      if (after === before) { log.push(label + ': ' + before + '  ->  already covers rows ' + first + '-' + last); return; }
      log.push(label + ': ' + before + '  ->  ' + (dryRun ? 'would read ' : 'now reads ') + after);
      if (dryRun) return;
      var b = chart.modify().clearRanges();
      plan.forEach(function (r) { b = b.addRange(r); });
      sh.updateChart(b.build());
    });
  });
  log.forEach(function (l) { Logger.log(l); });
}

/**
 * New ranges for a chart, or null if it does not read the category rows.
 * Block ranges that cover the first category row get their bottom row set to
 * `last`. If the chart instead has one range per category row (a series per
 * row), rows are added or removed to match, copying the columns of the
 * existing per-row ranges. Other ranges (headers, Visa/Cash) are kept.
 */
function cfPlan_(sh, ranges, first, last, allowPerRow) {
  var isBlock = function (r) { return r.getRow() <= first && r.getLastRow() >= first && r.getNumRows() > 1; };
  var isRowRange = function (r) { return r.getNumRows() === 1 && r.getRow() >= first && r.getRow() <= Math.max(last, CF_GLANCE_LAST); };

  if (ranges.some(isBlock)) {
    return ranges.map(function (r) {
      return isBlock(r) ? sh.getRange(r.getRow(), r.getColumn(), last - r.getRow() + 1, r.getNumColumns()) : r;
    });
  }
  if (!allowPerRow) return null;
  var rowRanges = ranges.filter(isRowRange);
  if (!rowRanges.length) return null;

  // Columns used on each category row, e.g. A:B (name) and C:N (values)
  var maxRow = Math.max.apply(null, rowRanges.map(function (r) { return r.getRow(); }));
  var pattern = rowRanges.filter(function (r) { return r.getRow() === maxRow; });
  var kept = ranges.filter(function (r) { return !isRowRange(r) || r.getRow() <= last; });
  for (var row = maxRow + 1; row <= last; row++) {
    pattern.forEach(function (p) { kept.push(sh.getRange(row, p.getColumn(), 1, p.getNumColumns())); });
  }
  return kept;
}

/** Last "at a Glance" category row that has a name. */
function cfLastUsedRow_(sh) {
  var names = sh.getRange(CF_GLANCE_FIRST, 1, CF_GLANCE_LAST - CF_GLANCE_FIRST + 1, 1).getDisplayValues();
  var lastRow = CF_GLANCE_FIRST;
  names.forEach(function (n, i) { if (String(n[0]).trim()) lastRow = CF_GLANCE_FIRST + i; });
  return lastRow;
}

function cfType_(chart) {
  try { return String(chart.modify().getChartType()).toLowerCase(); } catch (e) { return 'chart'; }
}
