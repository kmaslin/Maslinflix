// ============================================================
// MASLINFLIX+ BACKEND · v18 · 2026-12-29 03:40 CT
// Adds a Runtime column (whole minutes) as the 17th catalog column.
// Gemini now also returns "runtime" (integer minutes) for newly
// catalogued films, and the Additions bridge carries it through to the
// viewer. The nightly sweep verifies/backfills runtime for the rest.
// (Prior header below.)
// ----- v17 · 2026-12-26 04:50 CT
// Gemini now returns one or more SIMPLE genre tags (comma-separated,
// never slash-combined), uses Animation/Family as separate tags, and
// always tags Christmas/holiday films with "Christmas". (Prior header below.)
// ----- v16 · 2026-12-22 16:20 CT
// Faster deferred-add pickup: after the nightly sweep writes resolved.json,
// the backend now (1) reads resolved.json + the catalog from GitHub's raw
// endpoint WITH a cache-buster so it's never stale, (2) auto-processes at
// most once per 60s (was 15 min) so a swipe-to-refresh logs the watch and
// clears the pending row within ~a minute, and (3) caches the catalog for
// 120s (was 600s) so a just-swept movie is recognized sooner. Keeps v15
// (safe instant-add), v13 (no future films), v12 (unwatch fix), v11 (grounding).
// Needs Script Property GEMINI_KEY (free key from aistudio.google.com).
// ============================================================
var SCRIPT_VERSION = 'v18 · 2026-12-29 03:40';

/************************************************************************
 * Maslinflix+ — Watch & Lending log backend (Google Apps Script)
 *
 * This turns a Google Sheet into the shared database for the viewer.
 * Anyone with the viewer link can mark a film "watched", lend/return it,
 * add it to the watchlist, or submit a new movie; this script records it
 * in the Sheet. No Google account needed for the people using the viewer.
 *
 * WATCHES are keyed by a stable hidden movie ID (MID) shared by every
 * copy/format of a film. A watch follows the movie across all copies and
 * a streamed entry, survives deleting any row, and survives renaming the
 * title or changing the year.
 *
 * ---- SETUP ON THE NEW SHEET ("Maslinflix Backend") ----
 *  1. Open the "Maslinflix Backend" Google Sheet.
 *  2. Extensions -> Apps Script.  (This creates a script attached to THIS
 *     sheet, so getActiveSpreadsheet() points at the right place.)
 *  3. Delete any starter code, paste ALL of this file in, Save.
 *  4. Family password (stops casual viewers from changing the catalog):
 *     Project Settings (gear icon) -> Script Properties -> Add script property
 *       Property: FAMILY_PASSWORD   Value: your password
 *     Save. Reading stays open; only changes need it. Each family device asks
 *     for it once. To change it later, edit the value here and redeploy.
 *  5. Deploy -> New deployment -> gear icon -> Web app.
 *       Execute as:      Me
 *       Who has access:  Anyone
 *     Deploy, authorize when prompted, and COPY the Web app URL (it ends
 *     in /exec).  This is a NEW URL — send it to Claude so the viewer's
 *     CONFIG.api gets pointed at it.
 *
 * The four tabs (Watched, Lending, Add list, Watchlist) are created
 * automatically with the right headers the first time each is used, so an
 * empty sheet is fine. Copy your old data into tabs of the same name to
 * keep history.
 *
 * UPDATE (Dec 2026): (1) 'doneadd' action marks a processed Add-list row
 * done via the API; (2) date cells return as clean 'YYYY-MM-DD' (ymd_);
 * (3) 'unwatch' action removes a logged watch (powers the viewer's remove-a-
 * watch control); (4) backupWeekly() mirrors the catalog into a "Catalog"
 * tab and saves dated full-sheet backups (see the WEEKLY BACKUP section).
 * After pasting this version in, redeploy: Deploy -> Manage deployments ->
 * edit (pencil) -> Version: New version -> Deploy (the /exec URL stays the
 * same, so the viewer needs no change). Then add the weekly trigger for
 * backupWeekly as described in the WEEKLY BACKUP section below.
 ************************************************************************/

// Family password lives in Project Settings -> Script Properties (property name
// FAMILY_PASSWORD). It is NOT in this code or in the public viewer, so nobody can
// read it from GitHub. Reading the collection stays open; only CHANGES must carry
// it. If the property is unset, changes are allowed (so nothing breaks before you
// set it).
function familyPw_(){ return PropertiesService.getScriptProperties().getProperty('FAMILY_PASSWORD'); }

var WATCH_TAB = 'Watched';
var LOAN_TAB  = 'Lending';
var ADD_TAB   = 'Add list';
var WATCHLIST_TAB = 'Watchlist';
var ADDITIONS_TAB = 'Additions';   // Gemini-catalogued movies, merged by the app, folded into the HTML catalog nightly
// Same column order as the embedded catalog in index.html, so additions merge straight in.
var CATALOG_COLS = ['Series', 'Movie Title', 'Year', 'Genre', 'Rating', 'Director', 'Main Cast',
  'Metascore', 'RT Tomatometer', 'Owner', 'Type', 'Brief Summary', 'Location', 'Audience Score', 'ID', 'MID', 'Runtime'];

function sheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(headers); sh.setFrozenRows(1); }
  return sh;
}
function watchSheet_() { return sheet_(WATCH_TAB, ['Timestamp', 'MID', 'Title', 'Date', 'Who', 'Format']); }
function loanSheet_()  { return sheet_(LOAN_TAB,  ['Timestamp', 'ID', 'Title', 'Borrower', 'Since', 'Returned']); }
function addSheet_()   { return sheet_(ADD_TAB,   ['Timestamp', 'Title', 'Format', 'Owner', 'Note', 'Status', 'Watched', 'WatchedWho', 'WatchlistWho']); }
function watchlistSheet_() { return sheet_(WATCHLIST_TAB, ['Timestamp', 'MID', 'Title', 'Who', 'Since', 'Removed']); }
function additionsSheet_() { return sheet_(ADDITIONS_TAB, CATALOG_COLS); }
// Rows (with a MID) the app merges into the catalog on load.
function additionsRows_() {
  var v = additionsSheet_().getDataRange().getValues(), out = [];
  for (var i = 1; i < v.length; i++) { if (String(v[i][15] || '').trim()) out.push(v[i].slice(0, 17)); }
  return out;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Normalize a date cell to a clean 'YYYY-MM-DD' string. Sheets often coerces a
// date typed as text into a real Date value, which String() would render as
// "Sat Dec 05 2026 ...". This keeps the output tidy; plain-text cells pass
// through unchanged.
function ymd_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v || '');
}

// Normalize any stored date cell to a 'YYYY-MM-DD' string the SAME way the
// viewer's toISO() does, so date comparisons line up: a Date object, an ISO
// string, or a non-ISO string (e.g. "12/20/2026") all collapse to ISO. Used
// by 'unwatch' so the viewer's x-to-remove actually matches the stored row.
function isoDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var s = String(v || '').trim(); if (!s) return '';
  var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s); if (m) return m[1] + '-' + m[2] + '-' + m[3];
  var d = new Date(s); if (!isNaN(d)) return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return s;
}

/* ---- READ: current state ---- */
function doGet(e) {
  // Reads now require the family password too (the app gates behind a login screen).
  var pw = familyPw_();
  if (pw && String((e && e.parameter && e.parameter.pass) || '') !== pw) {
    return json_({ ok: false, locked: true, error: 'Family password needed.', script: SCRIPT_VERSION });
  }
  try { maybeProcess_(); } catch (err) { /* never let processing break a read */ }
  return json_(buildState_());
}

// Opportunistic auto-process: kicked off when someone opens/syncs the viewer, so
// newly added movies get logged within minutes instead of waiting for the daily
// trigger. Rate-limited to once per PROCESS_MIN_MS and lock-guarded so concurrent
// opens don't double-run. processPending() itself bails cheaply when nothing is
// pending, so an open with an empty queue costs almost nothing.
var PROCESS_MIN_MS = 60 * 1000;   // at most once every 60s — a swipe-to-refresh picks up a deferred add within ~a minute
function maybeProcess_() {
  var props = PropertiesService.getScriptProperties();
  var now = Date.now();
  if (now - Number(props.getProperty('LAST_PROCESS') || 0) < PROCESS_MIN_MS) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(200)) return;        // another open is already handling it
  try {
    if (now - Number(props.getProperty('LAST_PROCESS') || 0) < PROCESS_MIN_MS) return;
    props.setProperty('LAST_PROCESS', String(now));   // claim the slot before working
    processPending();
  } finally { lock.releaseLock(); }
}

function buildState_() {
  var watched = {};   // MID -> [{date, who:[...]}]
  var ws = watchSheet_().getDataRange().getValues();
  for (var i = 1; i < ws.length; i++) {
    var mid = String(ws[i][1]); if (!mid) continue;
    (watched[mid] = watched[mid] || []).push({
      date: ymd_(ws[i][3]),
      who: String(ws[i][4] || '').split(',').map(function (s) { return s.trim(); }).filter(String),
      format: String(ws[i][5] || '')
    });
  }
  var loans = {};     // id -> {borrower, since}  (only currently out)
  var ls = loanSheet_().getDataRange().getValues();
  for (var j = 1; j < ls.length; j++) {
    var lid = String(ls[j][1]); if (!lid) continue;
    if (String(ls[j][5] || '').trim()) { delete loans[lid]; }
    else { loans[lid] = { borrower: String(ls[j][3]), since: ymd_(ls[j][4]) }; }
  }
  var pending = [];   // movies submitted via the viewer, not yet marked done
  var as = addSheet_().getDataRange().getValues();
  for (var k = 1; k < as.length; k++) {
    if (!String(as[k][1]).trim()) continue;
    if (String(as[k][5] || '').trim().toLowerCase() === 'done') continue;
    pending.push({ ts: (as[k][0] instanceof Date ? as[k][0].toISOString() : String(as[k][0])), title: String(as[k][1]), format: String(as[k][2] || ''), owner: String(as[k][3] || ''), note: String(as[k][4] || ''), watchedDate: ymd_(as[k][6]), watchedWho: String(as[k][7] || ''), status: String(as[k][5] || '').trim().toLowerCase() });
  }
  var watchlist = {};   // MID -> {who:[...], since}  (only films currently on the list)
  var wls = watchlistSheet_().getDataRange().getValues();
  for (var q = 1; q < wls.length; q++) {
    var wmid = String(wls[q][1]); if (!wmid) continue;
    if (String(wls[q][5] || '').trim()) { delete watchlist[wmid]; }
    else { watchlist[wmid] = { who: String(wls[q][3] || '').split(',').map(function (s) { return s.trim(); }).filter(String), since: ymd_(wls[q][4]) }; }
  }
  return { ok: true, watched: watched, loans: loans, pending: pending, watchlist: watchlist,
           additions: additionsRows_(), script: SCRIPT_VERSION };
}

/* ---- WRITE: watch / lend / return / add / watchlist ---- */
function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad json' }); }
  var pw = familyPw_();
  if (pw && String(body.pass || '') !== pw) { return json_({ ok: false, locked: true, error: 'Family password needed to make changes.' }); }

  var action = body.action, now = new Date();

  // Login screen: the password guard above already rejected a wrong password,
  // so reaching here means it's correct (or none is set).
  if (action === 'checkpw') return json_({ ok: true });

  if (action === 'watch') {
    var who = Array.isArray(body.who) ? body.who.join(', ') : String(body.who || '');
    var wdt = String(body.date || '') || ymd_(new Date());   // never store a blank date
    watchSheet_().appendRow([now, String(body.mid || ''), String(body.title || ''), wdt, who, String(body.format || '')]);
  } else if (action === 'lend') {
    loanSheet_().appendRow([now, String(body.id || ''), String(body.title || ''), String(body.borrower || ''), String(body.date || ''), '']);
  } else if (action === 'return') {
    var id = String(body.id || ''), sh = loanSheet_(), v = sh.getDataRange().getValues();
    for (var i = v.length - 1; i >= 1; i--) {
      if (String(v[i][1]) === id && !String(v[i][5] || '').trim()) { sh.getRange(i + 1, 6).setValue(String(body.date || '')); break; }
    }
  } else if (action === 'add') {
    var awho = Array.isArray(body.watchedWho) ? body.watchedWho.join(', ') : String(body.watchedWho || '');
    var wlw = Array.isArray(body.watchlistWho) ? body.watchlistWho.join(', ') : String(body.watchlistWho || '');
    var ash = addSheet_();
    ash.appendRow([now, String(body.title || ''), String(body.format || ''), String(body.owner || ''), String(body.note || ''), 'pending', String(body.watchedDate || ''), awho, wlw]);
    // Try to resolve it right now (catalog match, or Gemini identify+fill) so it
    // appears instantly. On any failure the row just stays pending for the sweep.
    var addInfo = { status: 'pending' };
    try {
      var rowIdx = ash.getLastRow();
      var rv = ash.getRange(rowIdx, 1, 1, 9).getValues()[0];
      addInfo = resolveAddRow_(rv, rowIdx, ash, makeCtx_());
    } catch (addErr) { addInfo = { status: 'pending', error: String(addErr) }; }
    var st = buildState_(); st.added = addInfo; return json_(st);
  } else if (action === 'watchlist') {
    var wlwho = Array.isArray(body.who) ? body.who.join(', ') : String(body.who || '');
    watchlistSheet_().appendRow([now, String(body.mid || ''), String(body.title || ''), wlwho, String(body.date || ''), '']);
  } else if (action === 'unwatchlist') {
    var wlid = String(body.mid || ''), wlsh = watchlistSheet_(), wlv = wlsh.getDataRange().getValues();
    for (var w = wlv.length - 1; w >= 1; w--) {
      if (String(wlv[w][1]) === wlid && !String(wlv[w][5] || '').trim()) { wlsh.getRange(w + 1, 6).setValue(String(body.date || 'removed')); break; }
    }
  } else if (action === 'doneadd') {
    // Mark a pending "Add list" row as processed. Matches on the row's
    // timestamp (body.ts, the ISO string from doGet's pending output); falls
    // back to title when no ts is given. Sets Status (col F) to 'done', which
    // drops it from the pending list the viewer reads.
    var dts = String(body.ts || ''), dtitle = String(body.title || '').trim();
    var dsh = addSheet_(), dv = dsh.getDataRange().getValues();
    for (var d = 1; d < dv.length; d++) {
      if (String(dv[d][5] || '').trim().toLowerCase() === 'done') continue;
      var rowTs = (dv[d][0] instanceof Date) ? dv[d][0].toISOString() : String(dv[d][0]);
      var match = dts ? (rowTs === dts) : (String(dv[d][1]).trim() === dtitle);
      if (match) { dsh.getRange(d + 1, 6).setValue('done'); break; }
    }
  } else if (action === 'unwatch') {
    // Remove a logged watch: deletes every Watched row matching this MID and
    // this date (body.date, a 'YYYY-MM-DD' string). Used by the "remove" (x)
    // control in the viewer's Watched dialog to undo a mistaken watch.
    var uwMid = String(body.mid || ''), uwDate = isoDate_(body.date);
    if (uwMid) {   // match on normalized date (incl. both blank) so Date-objects / odd strings still delete
      var uwsh = watchSheet_(), uwv = uwsh.getDataRange().getValues();
      for (var u = uwv.length - 1; u >= 1; u--) {
        if (String(uwv[u][1]) === uwMid && isoDate_(uwv[u][3]) === uwDate) { uwsh.deleteRow(u + 1); }
      }
    }
  } else {
    return json_({ ok: false, error: 'unknown action' });
  }
  return json_(buildState_());
}

/************************************************************************
 * WEEKLY BACKUP  (run by a time-driven trigger — see setup note below)
 *
 * backupWeekly() does two things:
 *   1. refreshCatalogTab_(): pulls the full movie catalog from the live
 *      viewer and mirrors it into a "Catalog" tab in THIS sheet, so the
 *      backend sheet holds a complete, human-browsable copy of the catalog
 *      alongside the watch/loan/watchlist data.
 *   2. snapshotSheet_(): saves a dated copy of the whole sheet (all tabs,
 *      including Catalog) into a "Maslinflix Backups" folder in your Drive,
 *      keeping the most recent 8 as point-in-time restore files.
 *
 * ONE-TIME TRIGGER SETUP (in the Apps Script editor):
 *   Clock icon (Triggers) -> Add Trigger ->
 *     Function: backupWeekly
 *     Event source: Time-driven
 *     Type: Week timer -> pick a day/time
 *   Save, and authorize the new permissions (Drive + external fetch) when
 *   prompted. You can also click Run on backupWeekly once to test it.
 ************************************************************************/

// Read from GitHub's RAW endpoint (reflects a push immediately, no Pages rebuild
// wait) and add a cache-buster at each fetch so the backend never reads a stale
// copy right after the nightly sweep pushes.
var VIEWER_URL    = 'https://raw.githubusercontent.com/kmaslin/Maslinflix/main/index.html';
var RESOLVED_URL  = 'https://raw.githubusercontent.com/kmaslin/Maslinflix/main/resolved.json';
function cacheBust_(url) { return url + (url.indexOf('?') < 0 ? '?' : '&') + 'cb=' + Date.now(); }
var BACKUP_FOLDER = 'Maslinflix Backups';
var BACKUP_KEEP   = 8;

function backupWeekly() {
  try { refreshCatalogTab_(); } catch (err) { /* keep going even if the mirror fails */ }
  snapshotSheet_();
}

function refreshCatalogTab_() {
  var html = UrlFetchApp.fetch(cacheBust_(VIEWER_URL), { muteHttpExceptions: true }).getContentText();
  var m = html.match(/<script id="DATA"[^>]*>([\s\S]*?)<\/script>/);
  if (!m) return false;
  var data = JSON.parse(m[1]);
  var cols = data.columns, rows = data.rows || [];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('Catalog'); if (!sh) sh = ss.insertSheet('Catalog');
  sh.clearContents();
  var out = [cols].concat(rows.map(function (r) {
    r = r.slice(0, cols.length);
    while (r.length < cols.length) r.push('');
    return r;
  }));
  sh.getRange(1, 1, out.length, cols.length).setValues(out);
  sh.setFrozenRows(1);
  return true;
}

function snapshotSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var file = DriveApp.getFileById(ss.getId());
  var folder = getBackupFolder_();
  var name = 'Maslinflix Backend — ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  file.makeCopy(name, folder);
  pruneBackups_(folder, BACKUP_KEEP);
}

function getBackupFolder_() {
  var it = DriveApp.getFoldersByName(BACKUP_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER);
}

function pruneBackups_(folder, keep) {
  var files = [], it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  for (var i = keep; i < files.length; i++) { files[i].setTrashed(true); }
}

/************************************************************************
 * AUTO-PROCESS THE ADD LIST  (run by a daily time-driven trigger)
 *
 * processPending() looks at every Add-list row that isn't 'done' and:
 *   1. If Claude has resolved it (resolved.json in the repo, matched by the
 *      typed title) -> use that: either discard it, or log the watch against
 *      the resolved MID.
 *   2. Else if the typed title clearly matches a movie already in the catalog
 *      -> log the watch from the who/date already on the row.
 *   3. Else -> flag the row 'review' (waiting for an in-person Claude pass).
 * Rows with no watcher just get marked done once matched/cataloged.
 * All reads are from the live viewer + resolved.json, so nothing here needs
 * the family password or a browser.
 *
 * ONE-TIME TRIGGER SETUP (Apps Script editor): clock icon (Triggers) ->
 *   Add Trigger -> Function: processPending, Event source: Time-driven,
 *   Type: Day timer. Save (authorize if asked). You can click Run once to test.
 ************************************************************************/

function processPending() {
  // First, drop any Additions rows the nightly sweep has already folded into the HTML catalog.
  reconcileAdditions_();

  var sh = addSheet_(), v = sh.getDataRange().getValues();
  // Cheap gate: if nothing is waiting, skip the catalog fetch entirely.
  var hasWork = false;
  for (var g = 1; g < v.length; g++) {
    if (String(v[g][1] || '').trim() && String(v[g][5] || '').trim().toLowerCase() !== 'done') { hasWork = true; break; }
  }
  if (!hasWork) return;

  var ctx = makeCtx_();
  for (var i = 1; i < v.length; i++) {
    if (String(v[i][5] || '').trim().toLowerCase() === 'done') continue;
    if (!String(v[i][1] || '').trim()) continue;
    try { resolveAddRow_(v[i], i + 1, sh, ctx); } catch (e) { /* leave this row for next time */ }
  }
}

// Remove Additions rows whose MID now lives in the HTML catalog (the sweep folded
// them in overnight), so a film is never shown twice and the tab stays small.
function reconcileAdditions_() {
  try {
    var mids = catalogIndex_().mids || {};
    var sh = additionsSheet_(), v = sh.getDataRange().getValues();
    for (var i = v.length - 1; i >= 1; i--) { if (mids[String(v[i][15] || '')]) sh.deleteRow(i + 1); }
  } catch (e) {}
}

function norm_(t) {
  return String(t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9]+/g, ' ').replace(/^(the|a|an) /, '').replace(/ 1$/, '').trim();
}

// Strict key: case/punctuation/accent-insensitive, but keeps leading articles
// and numbers. Used to confirm a loose catalog match is really the same title.
function normStrict_(t) {
  return String(t || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z0-9]+/g, '').trim();
}

function loadCatalog_() {
  var map = {};
  try {
    var html = UrlFetchApp.fetch(cacheBust_(VIEWER_URL), { muteHttpExceptions: true }).getContentText();
    var m = html.match(/<script id="DATA"[^>]*>([\s\S]*?)<\/script>/);
    if (!m) return map;
    var data = JSON.parse(m[1]);
    var ti = data.columns.indexOf('Movie Title'), mi = data.columns.indexOf('MID');
    (data.rows || []).forEach(function (row) {
      var n = norm_(row[ti]); if (n && !map[n]) map[n] = { mid: row[mi], title: row[ti] };
    });
  } catch (e) {}
  return map;
}

function loadResolved_() {
  try {
    var t = UrlFetchApp.fetch(cacheBust_(RESOLVED_URL), { muteHttpExceptions: true }).getContentText();
    var j = JSON.parse(t); return (j && j.resolutions) || [];
  } catch (e) { return []; }
}

function findResolved_(list, title) {
  var n = norm_(title);
  for (var i = 0; i < list.length; i++) { if (norm_(String(list[i].match)) === n) return list[i]; }
  return null;
}

/************************************************************************
 * INSTANT CATALOGING VIA GEMINI
 * A newly added movie that isn't already in the catalog is identified and
 * filled in by Gemini (cast, summary, director, genre — NO critic scores),
 * minted a MID, and written to the Additions tab, so it appears in seconds.
 * The nightly Claude sweep folds it into the permanent HTML catalog, web-
 * searches the real scores, and QAs the write-up.
 ************************************************************************/

function midNum_(x) { var m = /^f(\d+)$/.exec(String(x || '')); return m ? parseInt(m[1], 10) : 0; }
function idNum_(x)  { var m = /^mv(\d+)$/.exec(String(x || '')); return m ? parseInt(m[1], 10) : 0; }
function pad4_(n)   { n = String(n); while (n.length < 4) n = '0' + n; return n; }

// The embedded HTML catalog as {normTitle -> {mid,title}}, a MID set, and the
// highest MID/ID numbers. Cached ~2 min so repeated adds stay fast but a just-swept movie is seen soon.
function catalogIndex_() {
  var cache = CacheService.getScriptCache(), hit = null;
  try { hit = cache && cache.get('catIdx'); } catch (e) {}
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var map = {}, mids = {}, maxMid = 0, maxId = 0;
  try {
    var html = UrlFetchApp.fetch(cacheBust_(VIEWER_URL), { muteHttpExceptions: true }).getContentText();
    var m = html.match(/<script id="DATA"[^>]*>([\s\S]*?)<\/script>/);
    if (m) {
      var data = JSON.parse(m[1]);
      var ti = data.columns.indexOf('Movie Title'), mi = data.columns.indexOf('MID'), idi = data.columns.indexOf('ID');
      (data.rows || []).forEach(function (row) {
        var n = norm_(row[ti]); if (n && !map[n]) map[n] = { mid: row[mi], title: row[ti] };
        mids[String(row[mi])] = 1;
        var mn = midNum_(row[mi]); if (mn > maxMid) maxMid = mn;
        var dn = idNum_(row[idi]); if (dn > maxId) maxId = dn;
      });
    }
  } catch (e) {}
  var res = { map: map, mids: mids, maxMid: maxMid, maxId: maxId };
  try { if (cache) cache.put('catIdx', JSON.stringify(res), 120); } catch (e) {}
  return res;
}

// The Additions tab as {normTitle -> {mid,title}} plus its max MID/ID.
function additionsIndex_() {
  var sh = additionsSheet_(), v = sh.getDataRange().getValues();
  var map = {}, maxMid = 0, maxId = 0;
  for (var i = 1; i < v.length; i++) {
    var mid = String(v[i][15] || ''); if (!mid) continue;
    var n = norm_(v[i][1]); if (n && !map[n]) map[n] = { mid: mid, title: String(v[i][1]) };
    var mn = midNum_(mid); if (mn > maxMid) maxMid = mn;
    var dn = idNum_(v[i][14]); if (dn > maxId) maxId = dn;
  }
  return { map: map, maxMid: maxMid, maxId: maxId, sheet: sh };
}

// Shared context for resolving one or many Add-list rows in a run.
function makeCtx_() {
  var cat = catalogIndex_(), add = additionsIndex_();
  return {
    cat: cat.map, add: add.map, ash: add.sheet,
    nextMid: Math.max(cat.maxMid, add.maxMid) + 1,
    nextId: Math.max(cat.maxId, add.maxId) + 1,
    resolved: loadResolved_(),
    wsh: watchSheet_(), wlsh: watchlistSheet_()
  };
}

// ---- Gemini (same approach as the Maslin Garage photo reader) ----
var GEMINI_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.1-flash-lite', 'gemini-3.6-flash'];
// Models used for the grounded (live Google Search) identify call. Google blocks
// Search grounding on the FREE tier for these 3.x models, so on a free key the
// grounded call fails (429) and we fall back to the conservative memory match;
// enabling billing on the key's Google Cloud project turns grounding on with a
// large free monthly allowance. (The old 2.5 models are gone — they 404 now.)
// Override with a GROUNDING_MODEL Script Property if you want a specific model.
var GROUNDING_MODELS = ['gemini-3.5-flash-lite', 'gemini-3.6-flash'];
var THINK = { 'gemini-3.6-flash': 'minimal', 'gemini-3-flash-preview': 'minimal' };
function geminiKey_() { return PropertiesService.getScriptProperties().getProperty('GEMINI_KEY'); }

// opts.grounded = true adds the Google Search tool (live web search) so the model
// can identify current/recent releases instead of answering from stale training.
// Structured-JSON output can't be forced alongside search, so we parse JSON out of
// the text. A model that rejects the tool (400) just falls through to the next one.
function gemini_(parts, opts) {
  opts = opts || {};
  var key = geminiKey_(); if (!key) throw new Error('no Gemini key');
  var props = PropertiesService.getScriptProperties();
  var models = opts.grounded
    ? [props.getProperty('GROUNDING_MODEL')].concat(GROUNDING_MODELS).filter(Boolean)
    : [props.getProperty('GEMINI_MODEL')].concat(GEMINI_MODELS).filter(Boolean);
  var last = '';
  for (var i = 0; i < models.length; i++) {
    var r, code, txt;
    for (var low = 1; low >= 0; low--) {
      var cfg = { temperature: opts.grounded ? 1 : 0 };   // Google recommends temp 1.0 when grounding
      if (!opts.grounded) cfg.responseMimeType = 'application/json';   // JSON mode can't combine with search
      if (low) cfg.thinkingConfig = { thinkingLevel: THINK[models[i]] || 'low' };
      var payload = { contents: [{ parts: parts }], generationConfig: cfg };
      if (opts.grounded) payload.tools = [{ google_search: {} }];
      r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + models[i] + ':generateContent', {
        method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
        payload: JSON.stringify(payload)
      });
      code = r.getResponseCode(); txt = r.getContentText();
      if (!(low && code === 400 && /thinking/i.test(txt))) break;
    }
    if (code === 200) {
      var j = JSON.parse(txt), c = (j.candidates && j.candidates[0]) || {}, out = '';
      ((c.content && c.content.parts) || []).forEach(function (p) { if (p.text && !p.thought) out += p.text; });
      var q = (c.groundingMetadata && c.groundingMetadata.webSearchQueries) || [];
      return { data: parseJsonLoose_(out), searchRan: q.length > 0 };   // searchRan = live web search actually fired
    }
    last = models[i] + ' ' + code + ': ' + txt.slice(0, 160);
    if (code === 401 || code === 403 || code === 429) break;   // auth/quota/tier: another model won't help (429 = free tier blocks grounding)
  }
  throw new Error('Gemini: ' + last);
}

// Pull a JSON object out of model text whether it's bare, fenced, or wrapped in prose.
function parseJsonLoose_(s) {
  s = String(s || '').replace(/^```(json)?|```$/g, '').trim();
  try { return JSON.parse(s || '{}'); } catch (e) {}
  var a = s.indexOf('{'), b = s.lastIndexOf('}');
  if (a >= 0 && b > a) { try { return JSON.parse(s.slice(a, b + 1)); } catch (e2) {} }
  return {};
}

function moviePrompt_(title, format) {
  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return 'You identify movies and TV series for a home movie collection. Today is ' + today + '. ' +
    'When the guess says "new", "latest" or "recent", or could refer to a recently released title, SEARCH to find the correct current film — "new" means the newest title ALREADY RELEASED as of today, NOT the newest in your training and NOT an announced or upcoming one. Never substitute an older entry in a franchise for a newer one you are unsure about. ' +
    'The film or series MUST have already had its public release (in theaters, streaming, or on disc) ON OR BEFORE today. If the best match is unreleased, announced, upcoming, or has a first release date after today, set found=false — someone cannot have watched or own a film that is not out yet. ' +
    'Given the person\'s best-guess title, reply with ONLY a JSON object (no other text), exactly these keys:\n' +
    '{"found":boolean,"released":boolean,"title":string,"year":number|null,"genre":string,"rating":string,"director":string,"cast":string,"summary":string,"series":string,"runtime":number|null}\n' +
    'found=false if you cannot confidently identify the SPECIFIC real, released film or series the person means (including when a relative title like "the new X" stays ambiguous even after searching) — never guess. released=true ONLY if it was publicly released on or before today.\n' +
    'title = correct canonical title. year = release year (start year for a series). ' +
    'genre = one or more SIMPLE genre tags, comma-separated (e.g. "Action, Comedy" or "Comedy, Christmas"); never combine with a slash, and use "Animation" and "Family" as separate tags, not "Animation/Family". Add a second tag only when it clearly applies. ALWAYS include "Christmas" as a tag for Christmas/holiday films. Draw from: Action, Adventure, Animation, Christmas, Comedy, Crime, Documentary, Drama, Family, Fantasy, Horror, Musical, Sci-Fi, Superhero, Thriller, War, Western, TV Series. ' +
    'rating = US MPAA rating (G, PG, PG-13, R, NC-17) for a film, or a TV rating (e.g. TV-14) for a series; "" if genuinely unknown. ' +
    'director = director(s), or the creator for a series. cast = 3 to 4 main cast members, comma-separated. ' +
    'summary = exactly ONE concise, neutral, encyclopedic sentence (no spoilers, no marketing language). ' +
    'series = if part of a franchise, "<Franchise> #<N>" by release order (e.g. "Dune #3", "John Wick #4"); otherwise "-". ' +
    'runtime = the main theatrical/standard running time in WHOLE minutes as an integer (e.g. 142), or null if genuinely unknown; for a TV series use null. ' +
    'Do NOT include any critic scores, percentages, Metascore, Rotten Tomatoes or audience numbers. ' +
    'The person is logging a ' + (format || 'movie') + '. Best-guess title: "' + String(title) + '"';
}

function tryResolve_(prompt, grounded) {
  try { return gemini_([{ text: prompt }], { grounded: grounded }); } catch (e) { return null; }
}

// Identify a movie and return full details EXCEPT scores (the nightly sweep web-
// searches the real scores). We only instant-catalog when we're SURE:
//   1) live Google Search actually ran -> trust the result (subject to release guard);
//   2) otherwise (memory only) -> accept ONLY if the typed title clearly matches the
//      film returned. A vague/relative/mismatched guess returns null so the row
//      defers to the nightly sweep (which has real web search) instead of adding
//      the wrong movie.
function resolveMovie_(title, format) {
  if (!geminiKey_()) return null;   // no key -> review/nightly path
  var prompt = moviePrompt_(title, format);

  var g = tryResolve_(prompt, true);                              // 1) grounded (live web search)
  if (g && g.searchRan && g.data && typeof g.data.found !== 'undefined') return acceptMovie_(g.data);

  var g2 = tryResolve_(prompt, false);                           // 2) no live search -> conservative memory match
  var d2 = g2 && g2.data;
  if (d2 && d2.found && titleMatches_(title, d2.title)) return acceptMovie_(d2);
  return null;                                                   // not sure -> nightly sweep
}

// Significant words of a title: lowercase, punctuation-stripped, with filler and
// relative words removed so "the new X movie" compares on its real words only.
function sigTokens_(s) {
  var STOP = { the:1, a:1, an:1, of:1, and:1, movie:1, film:1, new:1, newest:1, latest:1, recent:1, part:1, chapter:1, vol:1, volume:1 };
  return String(s || '').toLowerCase().replace(/[^a-z0-9 ]+/g, ' ').split(/\s+/)
    .filter(function (w) { return w && !STOP[w]; });
}

// True only when the user's typed title clearly names the film the model returned,
// so memory-only guesses (no live search) can't instant-add the wrong movie. Needs
// most of BOTH sides' significant words to overlap; vague inputs ("the new dune
// movie" vs "Dune: Part Two") and mismatches ("red bag" vs "Sabotage") fail this.
function titleMatches_(input, title) {
  var A = sigTokens_(input), B = sigTokens_(title);
  if (!A.length || !B.length) return false;
  var setB = {}; B.forEach(function (w) { setB[w] = 1; });
  var common = A.filter(function (w) { return setB[w]; }).length;
  return common >= Math.ceil(A.length * 0.6) && common >= Math.ceil(B.length * 0.6);
}

// Gate a Gemini result before we instant-catalog it. Returns the movie only if
// it's a confident, already-RELEASED match; otherwise null so the row falls to
// 'review' (the nightly sweep). You can't watch or own a film that isn't out yet,
// so an unreleased/future title must never be added instantly.
function acceptMovie_(g) {
  if (!g || !g.found) return null;
  if (g.released === false) return null;                         // explicitly flagged not-yet-released
  var y = parseInt(g.year, 10);
  var curY = parseInt(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy'), 10);
  if (y && y > curY) return null;                                // release year is in the future
  return g;
}

// Resolve ONE Add-list row: resolved.json -> catalog match -> additions match ->
// Gemini identify+catalog. Logs the watch/watchlist and marks the row done, or
// leaves it 'review' if nothing could identify it. rowVals is 0-based; rowIdx 1-based.
function resolveAddRow_(rowVals, rowIdx, addSh, ctx) {
  var title = String(rowVals[1] || '').trim(); if (!title) return { status: 'skip' };
  var fmt = String(rowVals[2] || ''), addOwner = String(rowVals[3] || '');
  var who = String(rowVals[7] || '').trim(), wlwho = String(rowVals[8] || '').trim();
  var wdate = ymd_(rowVals[6]) || ymd_(new Date());
  var mid = null, canon = title, discard = false, isNew = false;

  var r = findResolved_(ctx.resolved, title);
  if (r) { if (r.action === 'discard') discard = true; else if (r.mid) { mid = r.mid; canon = r.title || title; } }

  if (!mid && !discard) { var c = ctx.cat[norm_(title)]; if (c && normStrict_(title) === normStrict_(c.title)) { mid = c.mid; canon = c.title; } }
  if (!mid && !discard) { var a = ctx.add[norm_(title)]; if (a && normStrict_(title) === normStrict_(a.title)) { mid = a.mid; canon = a.title; } }

  if (!mid && !discard) {
    var g = resolveMovie_(title, fmt);
    if (g) {
      canon = String(g.title || title);
      var ex = ctx.cat[norm_(canon)] || ctx.add[norm_(canon)];   // dedup against the canonical title Gemini returned
      if (ex && normStrict_(canon) === normStrict_(ex.title)) { mid = ex.mid; canon = ex.title; }
      else {
        mid = 'f' + pad4_(ctx.nextMid); var newId = 'mv' + pad4_(ctx.nextId); ctx.nextMid++; ctx.nextId++;
        var typ = fmt || 'Stream', physical = !(typ === 'Stream' || typ === 'Theater');
        var rt = parseInt(g.runtime, 10); if (!rt || isNaN(rt) || rt <= 0) rt = '';
        var row = [String(g.series || '-'), canon, (g.year || ''), String(g.genre || ''), String(g.rating || ''),
          String(g.director || ''), String(g.cast || ''), '', '', (physical ? addOwner : ''), typ,
          String(g.summary || ''), (physical ? 'Shelf' : ''), '', newId, mid, rt];
        ctx.ash.appendRow(row);
        ctx.add[norm_(canon)] = { mid: mid, title: canon };   // a duplicate later in the same run reuses it
        isNew = true;
      }
    }
  }

  if (discard) { addSh.getRange(rowIdx, 6).setValue('done'); return { status: 'done' }; }
  if (mid) {
    if (who) ctx.wsh.appendRow([new Date(), mid, canon, wdate, who, fmt]);
    if (wlwho) {
      var warr = who.split(',').map(function (s) { return s.trim().toLowerCase(); });
      var wl = wlwho.split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s && warr.indexOf(s.toLowerCase()) < 0; });
      if (wl.length) ctx.wlsh.appendRow([new Date(), mid, canon, wl.join(', '), ymd_(new Date()), '']);
    }
    addSh.getRange(rowIdx, 6).setValue('done');
    return { status: 'done', catalogued: { title: canon, mid: mid, isNew: isNew } };
  }
  addSh.getRange(rowIdx, 6).setValue('review');
  return { status: 'review' };
}

/** Run once from the editor to check the key AND whether live-search grounding works
 *  (look in the log). "recent" should resolve to the CURRENT newest Dune, not Part Two. */
function testGemini() {
  Logger.log('Script ' + SCRIPT_VERSION);
  Logger.log('known:    ' + JSON.stringify(resolveMovie_('the matrix', 'Stream')));
  Logger.log('recent:   ' + JSON.stringify(resolveMovie_('the newest dune movie', 'Theater')));
  Logger.log('unreleased(should be null): ' + JSON.stringify(resolveMovie_('the next avatar movie', 'Theater')));
}

/** Diagnostic: proves whether Google Search grounding actually RAN. For each
 *  grounding model it logs the HTTP status and whether the reply carried
 *  groundingMetadata / webSearchQueries (present = search really fired). If every
 *  model shows a non-200 (e.g. 429 / "not available on free tier"), the key can't
 *  ground on that model and recent-movie IDs will fall back to memory. */
function testGrounding() {
  Logger.log('Script ' + SCRIPT_VERSION);
  var key = geminiKey_(); if (!key) { Logger.log('NO GEMINI_KEY set'); return; }
  var props = PropertiesService.getScriptProperties();
  var models = [props.getProperty('GROUNDING_MODEL')].concat(GROUNDING_MODELS).filter(Boolean);
  var payload = {
    contents: [{ parts: [{ text: 'Use Google Search. What movie released in December 2026 stars Arnold Schwarzenegger as Santa Claus? Reply with just the title.' }] }],
    tools: [{ google_search: {} }], generationConfig: { temperature: 1 }
  };
  models.forEach(function (m) {
    var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent', {
      method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
      payload: JSON.stringify(payload)
    });
    var code = r.getResponseCode(), txt = r.getContentText();
    if (code !== 200) { Logger.log(m + ' -> HTTP ' + code + ': ' + txt.slice(0, 220)); return; }
    var j = JSON.parse(txt), c = (j.candidates || [])[0] || {}, out = '';
    ((c.content && c.content.parts) || []).forEach(function (p) { if (p.text && !p.thought) out += p.text; });
    var gm = c.groundingMetadata || {}, q = gm.webSearchQueries || [];
    Logger.log(m + ' -> HTTP 200 | searchRan=' + (q.length > 0) + ' | queries=' + JSON.stringify(q) + ' | answer=' + out.trim().slice(0, 120));
  });
}
