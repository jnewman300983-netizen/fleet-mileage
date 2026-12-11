/**
 * Fleet Mileage – Google Sheets backend (Google Apps Script web app)
 * -------------------------------------------------------------------
 * Paste this whole file into Extensions › Apps Script of your fleet Google Sheet
 * (the one with the "Settings" and "Log" sheets). In a blank spreadsheet it creates
 * both sheets with the right headers on first use.
 *
 * Deploy › New deployment › type "Web app" › Execute as: Me › Who has access: Anyone
 * then paste the Web app URL (ending in /exec) into the Fleet Mileage app › Fleet & Setup.
 *
 * Requests: POST, Content-Type text/plain, body = JSON {action, pin, driverCode, payload}.
 * Every reply is JSON {ok:true,...} or {ok:false, code, error}.
 */

// ===== ACCESS CONTROL – CHANGE THESE BEFORE YOU DEPLOY =====
// Admin PIN: needed to see the full log, edit/delete readings and manage vehicles.
// CHANGE '1234' to your own PIN (6+ digits recommended). '' would leave admin open to anyone with the link.
var ADMIN_PIN = '1234';
// Driver code: leave '' so anyone with the driver link can submit mileage,
// or set a short code (e.g. 'FLEET7') that drivers enter once on their phone.
var DRIVER_CODE = '';
// ============================================================

var SETTINGS_SHEET = 'Settings';
var LOG_SHEET = 'Log';
var SETTINGS_HEADERS = ['Vehicle ID', 'Make/Model', 'Service Interval (km)', 'End-of-Life Target (km)', 'Starting Odometer (km)', 'Notes'];
var LOG_HEADERS = ['Date', 'Vehicle ID', 'Odometer (km)', 'Notes'];
var MAX_PIN_FAILS = 10;         // wrong admin PINs allowed per 10 minutes before admin is locked for 10 minutes
var LOCK_WAIT_MS = 15000;

function doGet(e) {
  // GET is only a health check, so no fleet data is ever exposed through a plain link.
  return json_(handle_({ action: 'ping' }));
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e && e.postData && e.postData.contents || ''); }
  catch (err) { return json_({ ok: false, code: 'BAD_REQUEST', error: 'Request body must be JSON.' }); }
  return json_(handle_(req || {}));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function fail_(code, msg) { var e = new Error(msg); e.code = code; throw e; }

function handle_(req) {
  try {
    var p = req.payload || {};
    switch (req.action) {
      case 'ping': return ping_();
      case 'getVehicles': checkDriver_(req); return { ok: true, vehicles: driverVehicles_() };
      case 'submitMileage': checkDriver_(req); return withLock_(function () { return submitMileage_(p); });
      case 'getAdminData': checkAdmin_(req); return adminData_();
      case 'updateLogEntry': checkAdmin_(req); return withLock_(function () { return updateLogEntry_(p); });
      case 'deleteLogEntry': checkAdmin_(req); return withLock_(function () { return deleteLogEntry_(p); });
      case 'saveVehicle': checkAdmin_(req); return withLock_(function () { return saveVehicle_(p); });
      case 'deleteVehicle': checkAdmin_(req); return withLock_(function () { return deleteVehicle_(p); });
      default: fail_('BAD_REQUEST', 'Unknown action.');
    }
  } catch (err) {
    return { ok: false, code: err.code || 'ERROR', error: String(err && err.message || err) };
  }
}

function ping_() {
  return { ok: true, app: 'fleet-mileage', version: 1, requiresDriverCode: DRIVER_CODE !== '', hasAdminPin: ADMIN_PIN !== '',
    sheetName: SpreadsheetApp.getActiveSpreadsheet().getName(), serverDate: today_() };
}

// ---------- access ----------
function checkDriver_(req) {
  if (DRIVER_CODE !== '' && String(req.driverCode || '').trim().toUpperCase() !== String(DRIVER_CODE).trim().toUpperCase())
    fail_('DRIVER_CODE', 'Driver code required or incorrect.');
}
function checkAdmin_(req) {
  if (ADMIN_PIN === '') return;
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('pinFails') || 0);
  if (fails >= MAX_PIN_FAILS) fail_('LOCKED_OUT', 'Too many wrong PINs. Admin is locked for 10 minutes.');
  if (String(req.pin == null ? '' : req.pin) !== String(ADMIN_PIN)) {
    cache.put('pinFails', String(fails + 1), 600);
    fail_('BAD_PIN', 'Wrong admin PIN.');
  }
}
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(LOCK_WAIT_MS); } catch (e) { fail_('BUSY', 'The sheet is busy. Please try again.'); }
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------- sheet helpers ----------
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function tz_() { return ss_().getSpreadsheetTimeZone() || 'Etc/UTC'; }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function norm_(h) { return String(h == null ? '' : h).toLowerCase().replace(/\s+/g, ' ').trim(); }
function key_(v) { return String(v == null ? '' : v).trim().toUpperCase(); }
function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (typeof v === 'string' && v.trim() !== '') { var n = Number(v.replace(/[, ]/g, '')); return isFinite(n) ? n : null; }
  return null;
}
function sheet_(name, headers) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function colMap_(sh, spec) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(norm_), map = {};
  Object.keys(spec).forEach(function (k) {
    map[k] = -1;
    for (var n = 0; n < spec[k].length && map[k] < 0; n++)
      for (var i = 0; i < head.length; i++) if (head[i] && head[i].indexOf(spec[k][n]) >= 0) { map[k] = i; break; }
  });
  map.width = lastCol;
  return map;
}
var SET_SPEC = { id: ['vehicle id'], make: ['make', 'model'], interval: ['service interval'], eol: ['end-of-life', 'end of life', 'eol'], start: ['starting odometer'], notes: ['notes'] };
var LOG_SPEC = { date: ['date'], vid: ['vehicle id'], odo: ['odometer'], notes: ['notes'] };
function rows_(sh, width) {
  var n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, width).getValues() : [];
}
function isoDate_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  if (typeof v === 'number' && v > 0) return Utilities.formatDate(new Date(Math.round((v - 25569) * 864e5)), 'Etc/UTC', 'yyyy-MM-dd');
  var s = String(v == null ? '' : v).trim(), m;
  if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) return validIso_(+m[1], +m[2], +m[3]);
  if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/.exec(s))) return validIso_(+m[3] < 100 ? +m[3] + 2000 : +m[3], +m[2], +m[1]);
  return '';
}
function validIso_(y, mo, d) {
  var t = new Date(Date.UTC(y, mo - 1, d));
  if (t.getUTCFullYear() !== y || t.getUTCMonth() !== mo - 1 || t.getUTCDate() !== d) return '';
  return y + '-' + (mo < 10 ? '0' : '') + mo + '-' + (d < 10 ? '0' : '') + d;
}
function sheetDate_(iso) { return Utilities.parseDate(iso, tz_(), 'yyyy-MM-dd'); } // midnight in the sheet's time zone
function safeText_(s) {
  s = String(s == null ? '' : s).replace(/[\r\n\t]+/g, ' ').trim().slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s; // never let a note become a formula
}
function isService_(n) { return /service/i.test(String(n || '')); }

function readSettings_() {
  var sh = sheet_(SETTINGS_SHEET, SETTINGS_HEADERS), c = colMap_(sh, SET_SPEC);
  if (c.id < 0) fail_('SETUP', 'The Settings sheet needs a "Vehicle ID" column.');
  var out = [];
  rows_(sh, c.width).forEach(function (r, i) {
    if (key_(r[c.id]) === '') return;
    out.push({ row: i + 2, raw: r[c.id], id: String(r[c.id]).trim(), makeModel: c.make >= 0 ? String(r[c.make]).trim() : '',
      serviceInterval: c.interval >= 0 ? num_(r[c.interval]) : null, eolTarget: c.eol >= 0 ? num_(r[c.eol]) : null,
      startOdometer: c.start >= 0 ? num_(r[c.start]) : null, notes: c.notes >= 0 ? String(r[c.notes]).trim() : '' });
  });
  return { sheet: sh, cols: c, vehicles: out };
}
function readLog_() {
  var sh = sheet_(LOG_SHEET, LOG_HEADERS), c = colMap_(sh, LOG_SPEC);
  if (c.date < 0 || c.vid < 0 || c.odo < 0) fail_('SETUP', 'The Log sheet needs Date, Vehicle ID and Odometer (km) columns.');
  var out = [];
  rows_(sh, c.width).forEach(function (r, i) {
    if (key_(r[c.vid]) === '' && num_(r[c.odo]) == null) return;
    out.push({ row: i + 2, date: isoDate_(r[c.date]), vid: String(r[c.vid]).trim(), odo: num_(r[c.odo]), notes: c.notes >= 0 ? String(r[c.notes]) : '' });
  });
  return { sheet: sh, cols: c, entries: out };
}
function findVehicle_(vehicles, id) {
  var k = key_(id);
  for (var i = 0; i < vehicles.length; i++) if (key_(vehicles[i].id) === k) return vehicles[i];
  return null;
}

// ---------- driver ----------
function driverVehicles_() {
  var set = readSettings_().vehicles, log = readLog_().entries, latest = {};
  log.forEach(function (e) {
    var k = key_(e.vid); if (e.odo == null) return;
    var cur = latest[k];
    if (!cur || e.odo > cur.odo || (e.odo === cur.odo && e.date > cur.date)) latest[k] = e;
  });
  return set.map(function (v) {
    var l = latest[key_(v.id)];
    return { id: v.id, makeModel: v.makeModel, currentKm: l ? l.odo : null, lastDate: l ? l.date : '' };
  });
}

function submitMileage_(p) {
  var cache = CacheService.getScriptCache();
  if (p.submissionId) {
    var prev = cache.get('sub:' + p.submissionId);
    if (prev) { var r = JSON.parse(prev); r.duplicate = true; return r; } // retried after a lost reply – don't log twice
  }
  var set = readSettings_(), v = findVehicle_(set.vehicles, p.vehicleId);
  if (!v) fail_('VALIDATION', 'Unknown vehicle: ' + String(p.vehicleId || '').slice(0, 40));
  var odo = num_(p.odometer);
  if (odo == null || odo < 0 || odo > 9999999) fail_('VALIDATION', 'Odometer must be a number of kilometres.');
  var date = p.date ? isoDate_(p.date) : today_();
  if (!date) fail_('VALIDATION', 'Invalid date.');
  var notes = String(p.notes == null ? '' : p.notes).trim();
  if (p.serviced && !isService_(notes)) notes = notes ? 'Service – ' + notes : 'Service';
  var lg = readLog_(), c = lg.cols, row = new Array(c.width);
  for (var i = 0; i < c.width; i++) row[i] = '';
  row[c.date] = sheetDate_(date); row[c.vid] = v.raw; row[c.odo] = odo;
  if (c.notes >= 0) row[c.notes] = safeText_(notes);
  var at = lg.sheet.getLastRow() + 1;
  lg.sheet.getRange(at, 1, 1, c.width).setValues([row]);
  lg.sheet.getRange(at, c.date + 1, 1, 1).setNumberFormat('yyyy-mm-dd');
  var res = { ok: true, rowIndex: at, entry: { date: date, vehicleId: v.id, odometer: odo, notes: notes } };
  if (p.submissionId) cache.put('sub:' + p.submissionId, JSON.stringify(res), 21600);
  return res;
}

// ---------- admin ----------
function adminData_() {
  var set = readSettings_(), lg = readLog_();
  return { ok: true, sheetName: ss_().getName(), serverDate: today_(),
    vehicles: set.vehicles.map(function (v) { return { row: v.row, id: v.id, makeModel: v.makeModel, serviceInterval: v.serviceInterval, eolTarget: v.eolTarget, startOdometer: v.startOdometer, notes: v.notes }; }),
    log: lg.entries };
}
function sameEntry_(e, x) { return e && x && key_(e.vid) === key_(x.vid) && num_(e.odo) === num_(x.odo) && String(e.date || '') === String(x.date || ''); }
/** Find the row the admin saw. Rows can shift if someone else deleted a row, so re-check and re-locate. */
function locate_(lg, p) {
  var exp = p.expect || {};
  var at = lg.entries.filter(function (e) { return e.row === Number(p.row); })[0];
  if (sameEntry_(at, exp)) return at;
  var matches = lg.entries.filter(function (e) { return sameEntry_(e, exp); });
  if (matches.length === 1) return matches[0];
  fail_('CONFLICT', 'That reading changed in the sheet. Refresh and try again.');
}
function updateLogEntry_(p) {
  var lg = readLog_(), e = locate_(lg, p), n = p.entry || {}, c = lg.cols, set = readSettings_();
  var odo = num_(n.odometer), date = isoDate_(n.date);
  if (odo == null || odo < 0) fail_('VALIDATION', 'Odometer must be a number of kilometres.');
  if (!date) fail_('VALIDATION', 'Invalid date.');
  var v = findVehicle_(set.vehicles, n.vehicleId);
  var vidVal = v ? v.raw : String(n.vehicleId || '').trim();
  if (!vidVal && vidVal !== 0) fail_('VALIDATION', 'Vehicle ID is required.');
  var row = lg.sheet.getRange(e.row, 1, 1, c.width).getValues()[0];
  row[c.date] = sheetDate_(date); row[c.vid] = vidVal; row[c.odo] = odo;
  if (c.notes >= 0) row[c.notes] = safeText_(n.notes);
  lg.sheet.getRange(e.row, 1, 1, c.width).setValues([row]);
  return { ok: true, row: e.row };
}
function deleteLogEntry_(p) {
  var lg = readLog_(), e = locate_(lg, p);
  lg.sheet.deleteRow(e.row);
  return { ok: true, row: e.row };
}
function saveVehicle_(p) {
  var v = p.vehicle || {}, set = readSettings_(), c = set.cols, id = String(v.id == null ? '' : v.id).trim();
  if (!id) fail_('VALIDATION', 'Vehicle ID is required.');
  ['serviceInterval', 'eolTarget', 'startOdometer'].forEach(function (k) {
    if (v[k] !== '' && v[k] != null && num_(v[k]) == null) fail_('VALIDATION', k + ' must be a number.');
  });
  var orig = p.originalId != null && p.originalId !== '' ? findVehicle_(set.vehicles, p.originalId) : null;
  if (p.originalId != null && p.originalId !== '' && !orig) fail_('NOT_FOUND', 'Vehicle not found. Refresh and try again.');
  var clash = findVehicle_(set.vehicles, id);
  if (clash && clash !== orig) fail_('VALIDATION', 'Vehicle ' + id + ' already exists.');
  var idVal = /^\d{1,12}$/.test(id) ? Number(id) : id;
  var row = orig ? set.sheet.getRange(orig.row, 1, 1, c.width).getValues()[0] : new Array(c.width).join('|').split('|').map(function () { return ''; });
  var put = function (k, val) { if (c[k] >= 0) row[c[k]] = val; };
  put('id', idVal); put('make', safeText_(v.makeModel)); put('interval', num_(v.serviceInterval) == null ? '' : num_(v.serviceInterval));
  put('eol', num_(v.eolTarget) == null ? '' : num_(v.eolTarget)); put('start', num_(v.startOdometer) == null ? '' : num_(v.startOdometer)); put('notes', safeText_(v.notes));
  var at = orig ? orig.row : set.sheet.getLastRow() + 1;
  set.sheet.getRange(at, 1, 1, c.width).setValues([row]);
  var renamed = 0;
  if (orig && key_(orig.id) !== key_(id) && p.renameLogs !== false) {
    var lg = readLog_();
    lg.entries.forEach(function (e) {
      if (key_(e.vid) === key_(orig.id)) { lg.sheet.getRange(e.row, lg.cols.vid + 1, 1, 1).setValues([[idVal]]); renamed++; }
    });
  }
  return { ok: true, row: at, created: !orig, renamedLogRows: renamed };
}
function deleteVehicle_(p) {
  var set = readSettings_(), v = findVehicle_(set.vehicles, p.id);
  if (!v) fail_('NOT_FOUND', 'Vehicle not found. Refresh and try again.');
  var removed = 0;
  if (p.deleteLogs) {
    var lg = readLog_();
    lg.entries.filter(function (e) { return key_(e.vid) === key_(v.id); }).sort(function (a, b) { return b.row - a.row; })
      .forEach(function (e) { lg.sheet.deleteRow(e.row); removed++; });
  }
  set.sheet.deleteRow(v.row);
  return { ok: true, deletedLogRows: removed };
}
