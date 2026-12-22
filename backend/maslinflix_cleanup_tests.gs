// ============================================================
// MASLINFLIX+ — ONE-TIME TEST CLEANUP  ·  2026-12-22
// Removes test entries created while testing the Gemini instant-add.
// "Thunderbolts" is treated as the LAST REAL entry: anything newer in
// Watched / Add list / Watchlist / Additions is removed.
//
// HOW TO USE (nothing here is deployed — these just run in the editor):
//   1. Paste this whole block at the BOTTOM of your backend script
//      (or into a new file in the same Apps Script project), Save.
//   2. Run  previewCleanup()  → View → Execution log. It DELETES NOTHING,
//      it just lists what would be removed. Paste that log to Claude.
//   3. Once it looks right, run  runCleanup()  to actually delete.
//   4. (Optional) delete this block afterward.
//
// TIP: before step 3 you can snapshot the sheet with File → Make a copy,
// or run your existing backupWeekly() once, so you have a restore point.
// ============================================================

var CLEANUP_ANCHOR = 'thunderbolt';   // title of the last REAL entry (case-insensitive, partial match)

// Tab names + which column holds the title (must match the backend).
var _CLEAN_TABS = [
  { name: 'Watched',   titleCol: 2, hasTs: true  },   // Timestamp, MID, Title, Date, Who, Format
  { name: 'Add list',  titleCol: 1, hasTs: true  },   // Timestamp, Title, Format, Owner, Note, Status, ...
  { name: 'Watchlist', titleCol: 2, hasTs: true  },   // Timestamp, MID, Title, Who, Since, Removed
  { name: 'Additions', titleCol: 1, hasTs: false }    // 16 catalog cols (Movie Title = col 1), NO timestamp
];

function _cleanDate_(v) { return (v instanceof Date) ? v : new Date(v); }

// Work out, per tab, exactly which rows would be deleted.
function _cleanupPlan_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var plan = { cutoff: null, cutoffFrom: '', tabs: [] };

  // 1) Cutoff = the latest timestamp of any "Thunderbolts" row in a timestamped tab.
  _CLEAN_TABS.forEach(function (t) {
    if (!t.hasTs) return;
    var sh = ss.getSheetByName(t.name); if (!sh) return;
    var v = sh.getDataRange().getValues();
    for (var i = 1; i < v.length; i++) {
      if (new RegExp(CLEANUP_ANCHOR, 'i').test(String(v[i][t.titleCol] || ''))) {
        var ts = _cleanDate_(v[i][0]);
        if (!isNaN(ts) && (!plan.cutoff || ts > plan.cutoff)) { plan.cutoff = ts; plan.cutoffFrom = t.name; }
      }
    }
  });

  // 2) Per tab, list the rows to delete.
  _CLEAN_TABS.forEach(function (t) {
    var sh = ss.getSheetByName(t.name);
    var entry = { name: t.name, exists: !!sh, rows: [], note: '' };
    if (!sh) { plan.tabs.push(entry); return; }
    var v = sh.getDataRange().getValues();

    if (t.hasTs) {
      if (!plan.cutoff) { entry.note = 'no cutoff found — skipped'; plan.tabs.push(entry); return; }
      for (var i = 1; i < v.length; i++) {
        var ts = _cleanDate_(v[i][0]);
        if (!isNaN(ts) && ts > plan.cutoff) entry.rows.push({ row: i + 1, ts: ts, title: String(v[i][t.titleCol] || '') });
      }
    } else {
      // Additions has no timestamp. If "Thunderbolts" is present, delete rows BELOW it
      // (sheet rows are in append order). If it is NOT present, every row here is a
      // Gemini-catalogued test movie (the tab is emptied nightly), so remove them all.
      var anchorRow = -1;
      for (var k = 1; k < v.length; k++) {
        if (new RegExp(CLEANUP_ANCHOR, 'i').test(String(v[k][t.titleCol] || ''))) anchorRow = k;
      }
      var startIdx = (anchorRow >= 0) ? anchorRow + 1 : 1;   // 0-based row index to start deleting from
      entry.note = (anchorRow >= 0)
        ? 'anchored on Thunderbolts at row ' + (anchorRow + 1) + ' — deleting rows after it'
        : 'Thunderbolts not in this tab — ALL rows here are test movies';
      for (var m = startIdx; m < v.length; m++) {
        entry.rows.push({ row: m + 1, ts: null, title: String(v[m][t.titleCol] || '') + '  [MID ' + String(v[m][15] || '') + ']' });
      }
    }
    plan.tabs.push(entry);
  });

  return plan;
}

// SAFE: logs what WOULD be deleted. Deletes nothing.
function previewCleanup() {
  Logger.log('=== PREVIEW (nothing deleted) ===');
  var p = _cleanupPlan_();
  if (!p.cutoff) {
    Logger.log('Could not find a "' + CLEANUP_ANCHOR + '" row in Watched / Add list / Watchlist.');
    Logger.log('Nothing will be deleted. If Thunderbolts is spelled differently, edit CLEANUP_ANCHOR and re-run.');
    return;
  }
  Logger.log('Cutoff = last "' + CLEANUP_ANCHOR + '" entry: ' +
    Utilities.formatDate(p.cutoff, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') + '  (from ' + p.cutoffFrom + ')');
  var total = 0;
  p.tabs.forEach(function (t) {
    if (!t.exists) { Logger.log('\n[' + t.name + '] tab not found'); return; }
    Logger.log('\n[' + t.name + '] ' + t.rows.length + ' row(s) to delete' + (t.note ? '  (' + t.note + ')' : ''));
    t.rows.forEach(function (r) {
      Logger.log('   row ' + r.row + (r.ts ? '  ' + Utilities.formatDate(r.ts, Session.getScriptTimeZone(), 'MM-dd HH:mm') : '') + '  ' + r.title);
    });
    total += t.rows.length;
  });
  Logger.log('\n=== Would delete ' + total + ' row(s). Run runCleanup() to do it. ===');
}

// DELETES the rows previewCleanup() listed.
function runCleanup() {
  var p = _cleanupPlan_();
  if (!p.cutoff) { Logger.log('No "' + CLEANUP_ANCHOR + '" cutoff found — nothing deleted.'); return; }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var total = 0;
  p.tabs.forEach(function (t) {
    if (!t.exists || !t.rows.length) return;
    var sh = ss.getSheetByName(t.name);
    t.rows.map(function (r) { return r.row; }).sort(function (a, b) { return b - a; })   // bottom-up
      .forEach(function (rowNum) { sh.deleteRow(rowNum); total++; });
    Logger.log('Deleted ' + t.rows.length + ' row(s) from ' + t.name);
  });
  Logger.log('Done — removed ' + total + ' test row(s). Refresh the app to see it clean.');
}
