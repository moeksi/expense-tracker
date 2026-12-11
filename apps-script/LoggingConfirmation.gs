/**
 * Logging confirmation + duplicate check for the Expense Tracker app.
 *
 * Adds two things around the existing write logic, without changing it:
 *   1. Duplicate check: before writing, looks for an entry with the same date
 *      and amount in any monthly tab. If found, replies "duplicate" and writes
 *      nothing; the app asks you, then resends with check_duplicates = false.
 *   2. Real confirmation: after the existing code runs, re-reads the sheet and
 *      only replies "ok" if the new row is actually there.
 *
 * INSTALL (one time):
 *   1. In the Apps Script editor, find your existing  function doPost(e)
 *      and rename it to  function legacyDoPost_(e)  . Change nothing else.
 *   2. Add a new script file (+ > Script), name it LoggingConfirmation, and
 *      paste this whole file into it. Save.
 *   3. Deploy > Manage deployments > pencil icon on your current deployment >
 *      Version: "New version" > Deploy. Editing the existing deployment keeps
 *      the same URL, so the app needs no change. (A brand-new deployment would
 *      give a new URL that you would have to paste into the app's Settings.)
 */

var EXP_HEADER_ROW  = 39;                      // row with Date / Amount / ... headers
var EXP_FIRST_ROW   = 41;                      // first entry row
var EXP_SKIP_SHEETS = ['Masterlist', 'Errors']; // tabs that never hold entries

function doPost(e) {
  var data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ status: 'error', message: 'Could not read the request: ' + err });
  }

  try {
    if (data.check_duplicates) {
      var dups = findMatches_(data.date, data.amount);
      if (dups.length) return json_({ status: 'duplicate', matches: dups.slice(0, 10) });
    }

    var before = countBySheet_(findMatches_(data.date, data.amount));

    legacyDoPost_(e); // the original write logic, unchanged
    SpreadsheetApp.flush();

    var afterMatches = findMatches_(data.date, data.amount);
    var after = countBySheet_(afterMatches);
    var sheetName = null;
    Object.keys(after).forEach(function (name) {
      if (after[name] > (before[name] || 0)) sheetName = name;
    });

    if (!sheetName) {
      return json_({
        status: 'error',
        message: 'The entry was not found in the sheet after writing. Check the "Errors" tab.'
      });
    }

    // Report the row: prefer the one whose description matches exactly
    var inSheet = afterMatches.filter(function (m) { return m.sheet === sheetName; });
    var desc = String(data.description || '').trim();
    var exact = inSheet.filter(function (m) { return m.description === desc; });
    var hit = (exact.length ? exact : inSheet).pop();
    return json_({ status: 'ok', sheet: sheetName, row: hit ? hit.row : null });

  } catch (err) {
    return json_({ status: 'error', message: String(err && err.message || err) });
  }
}

/** All entries, in any monthly tab, with the same date and amount. */
function findMatches_(dateStr, amount) {
  var ss = SpreadsheetApp.getActive();
  var tz = ss.getSpreadsheetTimeZone();
  var wantDate = normDate_(dateStr, tz);
  var wantAmt = num_(amount);
  var out = [];
  if (!wantDate || isNaN(wantAmt)) return out;

  ss.getSheets().forEach(function (sh) {
    var name = sh.getName();
    if (EXP_SKIP_SHEETS.indexOf(name) !== -1) return;
    var last = sh.getLastRow();
    if (last < EXP_FIRST_ROW) return;
    // Only tabs laid out like the monthly template (Date header in B39)
    var header = String(sh.getRange(EXP_HEADER_ROW, 2).getDisplayValue()).toLowerCase();
    if (header.indexOf('date') === -1) return;

    var rows = sh.getRange(EXP_FIRST_ROW, 2, last - EXP_FIRST_ROW + 1, 5).getValues(); // B:F
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (r[0] === '' || r[1] === '') continue;
      if (normDate_(r[0], tz) !== wantDate) continue;
      if (Math.abs(num_(r[1]) - wantAmt) >= 0.005) continue;
      out.push({
        sheet: name,
        row: EXP_FIRST_ROW + i,
        date: normDate_(r[0], tz),
        amount: num_(r[1]),
        description: String(r[2]).trim(),
        category: String(r[3]),
        method: String(r[4])
      });
    }
  });
  return out;
}

function countBySheet_(matches) {
  var c = {};
  matches.forEach(function (m) { c[m.sheet] = (c[m.sheet] || 0) + 1; });
  return c;
}

/** Any date cell or "D/M/YYYY" text -> "DD/MM/YYYY". */
function normDate_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'dd/MM/yyyy');
  var m = String(v).trim().match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (!m) return String(v).trim();
  return ('0' + m[1]).slice(-2) + '/' + ('0' + m[2]).slice(-2) + '/' + m[3];
}

function num_(v) {
  if (typeof v === 'number') return v;
  return parseFloat(String(v).replace(/[^0-9.\-]/g, ''));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
