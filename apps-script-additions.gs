/* ===========================================================================
 * My Daily 66 - JSON API for the phone web app (additions to the existing Code.gs)
 *
 * WHAT THIS DOES
 *   Lets the new home-screen app (hosted on GitHub Pages) read and update the same
 *   "Daily Log" row the old tracker used, over plain fetch() - no Google sign-in on the phone.
 *   The script still runs as Alicia (executeAs USER_DEPLOYING), so only this code can touch the sheet.
 *
 * SAFETY RULES BUILT IN
 *   - Every request needs the secret token below (the web app asks for it once on the phone).
 *   - Taps are ADDED to the live cell value (read-modify-write under a script lock), so
 *     entries made by Keys or anyone else are never overwritten.
 *   - Only the count columns C:R and journal columns AM:AQ can be written. S:AK, AL (Source Notes)
 *     and AR are not in the whitelist, so they cannot be written.
 *   - Rows before 2026-12-02 are locked. Only today and the last 7 days can be changed.
 *   - Each tap carries a unique id. A retry after a dropped connection is ignored if it
 *     was already applied, so a tap can't be double-counted.
 *   - Journal text is only overwritten if the cell still holds what the phone last saw;
 *     otherwise the phone is told and merges the two versions.
 *
 * HOW TO INSTALL (Alicia, on the laptop) - see README-SETUP.md. In short:
 *   1. In the script editor, in Code.gs, rename the existing `function doGet() {` to
 *      `function doGetPage_() {`   (that keeps the old page working).
 *   2. Paste this whole file at the bottom of Code.gs.
 *   3. Change D66_TOKEN below to your token.
 *   4. Deploy > Manage deployments > pencil > Version: New version > Deploy (same URL).
 * =========================================================================== */

var D66_TOKEN = 'PASTE-YOUR-TOKEN-HERE';
var D66_SHEET_ID = '1szVTB3Lzcq6yZYF3OtY7rde1IetzP2mdv84w0cYoca0';
var D66_TAB = 'Daily Log';
var D66_TZ = 'America/Indianapolis';
var D66_MIN_DATE = '2026-12-02';   // rows before this date are never written
var D66_MAX_BACK_DAYS = 7;         // oldest day the app may still change
var D66_MAX_OPS = 50;

// key -> {col, type, pts, cap}. This is the ONLY set of cells the API can write (cols C:R).
var D66_ACTS = {
  out:  {col: 3,  type: 'per',    pts: 1, cap: 39},
  fu:   {col: 4,  type: 'per',    pts: 3},
  note: {col: 5,  type: 'per',    pts: 5},
  soc:  {col: 6,  type: 'per',    pts: 10},
  hud:  {col: 7,  type: 'toggle', pts: 5},
  off:  {col: 8,  type: 'per',    pts: 10},
  acc:  {col: 9,  type: 'per',    pts: 20},
  clo:  {col: 10, type: 'per',    pts: 20},
  oh:   {col: 11, type: 'per',    pts: 10},
  net:  {col: 12, type: 'per',    pts: 10},
  host: {col: 13, type: 'per',    pts: 25},
  bc:   {col: 14, type: 'per',    pts: 20},
  sa:   {col: 15, type: 'per',    pts: 40},
  role: {col: 16, type: 'role'},
  show: {col: 17, type: 'show'},
  pop:  {col: 18, type: 'per',    pts: 5}
};
// journal prompts (cols AM:AQ = 39..43). The ONLY text cells the API can write.
var D66_JOURNAL = {j1: 39, j2: 40, j3: 41, j4: 42, j5: 43};
var D66_PROP_SEEN = 'd66_seen_ops';

/** Entry point for GET. ?api=... is the JSON API; anything else is the old page. */
function doGet(e) {
  if (e && e.parameter && e.parameter.api) return d66Respond_(d66Route_(e.parameter, null));
  return doGetPage_();
}

/** Entry point for POST (JSON sent as text/plain so the browser needs no CORS preflight). */
function doPost(e) {
  var body = null;
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return d66Respond_({ok: false, error: 'bad-json'}); }
  return d66Respond_(d66Route_({api: body.api || 'ops', t: body.t}, body));
}

function d66Respond_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function d66Route_(p, body) {
  try {
    if (!D66_TOKEN || D66_TOKEN === 'PASTE-YOUR-TOKEN-HERE') return {ok: false, error: 'not-configured'};
    if (String(p.t || '') !== D66_TOKEN) return {ok: false, error: 'bad-token'};
    if (p.api === 'ping') return {ok: true, today: d66DayKey_(0)};
    if (p.api === 'day') return d66ApiDay_(String(p.date || ''));
    if (p.api === 'ops') {
      var payload = body;
      if (!payload) { try { payload = JSON.parse(String(p.p || '{}')); } catch (err) { return {ok: false, error: 'bad-json'}; } }
      return d66ApiOps_(payload.ops);
    }
    return {ok: false, error: 'unknown-api'};
  } catch (err) {
    return {ok: false, error: 'server: ' + String(err && err.message || err)};
  }
}

/** Own-property lookup only, so keys like 'constructor' or '__proto__' can never match. */
function d66Own_(map, key) {
  return Object.prototype.hasOwnProperty.call(map, key) ? map[key] : null;
}

function d66Sheet_() { return SpreadsheetApp.openById(D66_SHEET_ID).getSheetByName(D66_TAB); }

function d66DayKey_(offsetDays) {
  return Utilities.formatDate(new Date(Date.now() + offsetDays * 86400000), D66_TZ, 'yyyy-MM-dd');
}

function d66CellKey_(v) {
  if (v && typeof v.getTime === 'function') return Utilities.formatDate(v, D66_TZ, 'yyyy-MM-dd');
  if (typeof v === 'number') return Utilities.formatDate(new Date(Math.round((v - 25569) * 86400000)), 'GMT', 'yyyy-MM-dd');
  if (typeof v === 'string' && v) { var d = new Date(v); if (!isNaN(d.getTime())) return Utilities.formatDate(d, D66_TZ, 'yyyy-MM-dd'); }
  return '';
}

function d66FindRow_(sh, key) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  var vals = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < vals.length; i++) { if (d66CellKey_(vals[i][0]) === key) return i + 2; }
  return 0;
}

function d66Pts_(a, c) {
  c = Number(c) || 0;
  if (a.type === 'per') { var p = c * a.pts; return a.cap ? Math.min(p, a.cap) : p; }
  if (a.type === 'toggle') return c >= 1 ? a.pts : 0;
  if (a.type === 'role') return 5 * Math.floor(c / 15);
  if (a.type === 'show') return c >= 4 ? 10 : (c >= 1 ? 5 : 0);
  return 0;
}

function d66Snapshot_(sh, row, key) {
  var vals = sh.getRange(row, 1, 1, 43).getValues()[0];
  var counts = {}, total = 0, journal = {};
  Object.keys(D66_ACTS).forEach(function (k) {
    var c = Number(vals[D66_ACTS[k].col - 1]) || 0;
    counts[k] = c; total += d66Pts_(D66_ACTS[k], c);
  });
  Object.keys(D66_JOURNAL).forEach(function (k) { journal[k] = String(vals[D66_JOURNAL[k] - 1] || ''); });
  return {date: key, row: row, editable: key >= D66_MIN_DATE, counts: counts, total: total, journal: journal};
}

/** Read-only: one day's counts + journal. */
function d66ApiDay_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return {ok: false, error: 'bad-date'};
  var sh = d66Sheet_();
  var row = d66FindRow_(sh, date);
  if (!row) return {ok: false, error: 'no-row', date: date};
  return {ok: true, day: d66Snapshot_(sh, row, date)};
}

function d66SeenLoad_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(D66_PROP_SEEN) || '[]'); }
  catch (e) { return []; }
}
function d66SeenSave_(list) {
  PropertiesService.getScriptProperties().setProperty(D66_PROP_SEEN, JSON.stringify(list.slice(-400)));
}

/**
 * Apply a batch of ops. Op shapes:
 *   {id, date, type:'add',     key, delta}          add/subtract on the live cell value
 *   {id, date, type:'set',     key, value}          toggles only (huddle): 0 or 1
 *   {id, date, type:'journal', key, text, base}     journal prompt text (base = text the phone last saw)
 * Returns {ok, results:[{id, ok, dup?, error?, retry?, conflict?, current?}], days:{date:snapshot}}
 */
function d66ApiOps_(ops) {
  if (!ops || !ops.length) return {ok: true, results: [], days: {}};
  if (ops.length > D66_MAX_OPS) return {ok: false, error: 'too-many-ops'};
  var today = d66DayKey_(0), oldest = d66DayKey_(-D66_MAX_BACK_DAYS);
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  var seen = d66SeenLoad_(), seenSet = {};
  seen.forEach(function (id) { seenSet[id] = 1; });
  var results = [], touched = {}, rows = {};
  try {
    var sh = d66Sheet_();
    ops.forEach(function (op) {
      var id = String(op && op.id || '');
      if (!/^[A-Za-z0-9_-]{6,64}$/.test(id)) { results.push({id: id, ok: false, error: 'bad-id'}); return; }
      if (seenSet[id]) { results.push({id: id, ok: true, dup: true}); touched[String(op.date || '')] = 1; return; }
      var date = String(op.date || '');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) { results.push({id: id, ok: false, error: 'bad-date'}); return; }
      if (date < D66_MIN_DATE) { results.push({id: id, ok: false, error: 'locked-day'}); return; }
      if (date > today || date < oldest) { results.push({id: id, ok: false, error: 'date-out-of-range'}); return; }
      if (!(date in rows)) rows[date] = d66FindRow_(sh, date);
      var row = rows[date];
      if (!row) { results.push({id: id, ok: false, retry: true, error: 'no-row'}); return; }
      var res = {id: id, ok: true};
      if (op.type === 'add' || op.type === 'set') {
        var a = d66Own_(D66_ACTS, op.key);
        if (!a) { results.push({id: id, ok: false, error: 'unknown-key'}); return; }
        var cell = sh.getRange(row, a.col);
        var cur = Number(cell.getValue()) || 0, next;
        if (op.type === 'set' && a.type !== 'toggle') { results.push({id: id, ok: false, error: 'set-not-allowed'}); return; }
        if (a.type === 'toggle') {
          next = Number(op.type === 'set' ? op.value : op.delta) > 0 ? 1 : 0;
        } else {
          var d = Math.round(Number(op.delta));
          if (!isFinite(d) || d === 0 || Math.abs(d) > 100) { results.push({id: id, ok: false, error: 'bad-delta'}); return; }
          next = Math.max(0, cur + d);
        }
        if (next !== cur) cell.setValue(next);
      } else if (op.type === 'journal') {
        var col = d66Own_(D66_JOURNAL, op.key);
        if (!col) { results.push({id: id, ok: false, error: 'unknown-key'}); return; }
        var jc = sh.getRange(row, col);
        var now = String(jc.getValue() || ''), text = String(op.text || '').slice(0, 5000);
        if (op.base !== undefined && now !== String(op.base) && now !== text) {
          res = {id: id, ok: false, conflict: true, current: now};
        } else if (now !== text) {
          jc.setValue(/^[=+@-]/.test(text) ? "'" + text : text);
        }
      } else { results.push({id: id, ok: false, error: 'unknown-type'}); return; }
      if (res.ok) { seenSet[id] = 1; seen.push(id); }
      touched[date] = 1;
      results.push(res);
    });
    SpreadsheetApp.flush();
    var days = {};
    Object.keys(touched).forEach(function (date) {
      if (!(date in rows)) rows[date] = d66FindRow_(sh, date);
      if (rows[date]) days[date] = d66Snapshot_(sh, rows[date], date);
    });
    return {ok: true, results: results, days: days};
  } finally {
    d66SeenSave_(seen);
    lock.releaseLock();
  }
}
