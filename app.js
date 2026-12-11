/* Fleet Mileage – pure calculation core. Mirrors the Excel "Dashboard" formulas exactly. No personal data. */
(function (root) {
  'use strict';
  var DAY = 864e5, EPOCH = 25569; // Excel serial of 1970-01-01

  function key(v) { return v == null ? '' : String(v).trim().toUpperCase(); }
  function num(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    if (typeof v === 'string' && v.trim() !== '') { var n = Number(v.replace(/[, ]/g, '')); return isFinite(n) ? n : null; }
    return null;
  }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function isoFromParts(y, m, d) {
    var dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
    return y + '-' + pad(m) + '-' + pad(d);
  }
  function toSerial(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v));
    if (!m) return null;
    return Date.UTC(+m[1], +m[2] - 1, +m[3]) / DAY + EPOCH;
  }
  function fromSerial(s) {
    var d = new Date(Math.round((Math.floor(s + 1e-9) - EPOCH) * DAY));
    return d.toISOString().slice(0, 10);
  }
  /** Parse whatever a spreadsheet cell gives us into YYYY-MM-DD (AU day-first for slashed text). */
  function parseDate(v) {
    if (v == null || v === '') return null;
    if (typeof v === 'number') return v > 0 && v < 2958466 ? fromSerial(v) : null;
    if (v instanceof Date) return isNaN(v) ? null : isoFromParts(v.getFullYear(), v.getMonth() + 1, v.getDate());
    var s = String(v).trim(), m;
    if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s))) return isoFromParts(+m[1], +m[2], +m[3]);
    if ((m = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/.exec(s))) { var y = +m[3]; if (y < 100) y += 2000; return isoFromParts(y, +m[2], +m[1]); }
    if (/^\d+(\.\d+)?$/.test(s)) return parseDate(Number(s));
    return null;
  }
  function todayISO(d) { d = d || new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  /** Excel ROUND (half away from zero). */
  function xround(x, d) {
    var f = Math.pow(10, d), y = Number((Math.abs(x) * f).toPrecision(15));
    return (x < 0 ? -1 : 1) * Math.round(y) / f;
  }
  function isServiceNote(n) { return typeof n === 'string' && /service/i.test(n); } // Excel: Notes like "*service*"

  var DUE_SOON_KM = 1000, DEFAULT_INTERVAL = 10000, DEFAULT_EOL = 300000;
  function status(kmToService) { return kmToService < 0 ? 'OVERDUE!' : kmToService < DUE_SOON_KM ? 'Due Soon' : 'On Schedule'; }

  /**
   * One Dashboard row per Settings vehicle, column-for-column with the workbook:
   * A id, B make, C currentKm, D totalDriven, E trips, F avgPerTrip, G daysTracked, H avgDaily, I projectedAnnual,
   * J lastService, K serviceInterval, L nextServiceDue, M kmUntilService, N status, O eolTarget, P kmUntilEol,
   * Q yearsLeft, R projectedEolSerial (Excel serial; "" when blank). Blank Excel results are "".
   */
  function computeDashboard(vehicles, log, todaySerial) {
    if (todaySerial == null) todaySerial = toSerial(todayISO());
    var by = Object.create(null);
    (log || []).forEach(function (e) { var k = key(e.vid); if (!k) return; (by[k] || (by[k] = [])).push(e); });
    var firstById = Object.create(null);
    (vehicles || []).forEach(function (v) { var k = key(v.id); if (k && !(k in firstById)) firstById[k] = v; });
    return (vehicles || []).filter(function (v) { return key(v.id) !== ''; }).map(function (v) {
      var k = key(v.id), s = firstById[k], L = by[k] || [];
      var odos = L.map(function (e) { return num(e.odo); }).filter(function (n) { return n != null; });
      var C = odos.length ? Math.max.apply(null, odos) : 0;                       // MAXIFS -> 0 when none
      var start = num(s.start); if (start == null) start = 0;                     // VLOOKUP of blank -> 0
      var D = C - start;
      var E = L.length - 1;                                                       // COUNTIFS - 1
      var F = E === 0 ? '' : D / E;
      var ds = L.map(function (e) { return toSerial(e.date); }).filter(function (n) { return n != null; });
      var G = ds.length ? Math.max.apply(null, ds) - Math.min.apply(null, ds) : 0;
      var H = G === 0 ? '' : D / G;
      var I = H === '' ? '' : H * 365;
      var svc = L.filter(function (e) { return isServiceNote(e.notes); }).map(function (e) { return num(e.odo); }).filter(function (n) { return n != null; });
      var J = svc.length ? Math.max.apply(null, svc) : 0;                         // MAXIFS(..., "*service*") -> 0 when none
      var K = num(s.interval); if (K == null) K = 0;
      var Ln = J + K, M = Ln - C, N = status(M);
      var O = num(s.eol); if (O == null) O = 0;
      var P = O - C;
      var Q = I === '' ? '' : (I === 0 ? 'N/A' : xround(P / I, 1));
      var R = typeof Q === 'number' ? todaySerial + Q * 365 : '';
      return { id: v.id, make: s.make == null ? '' : s.make, currentKm: C, totalDriven: D, trips: E, avgPerTrip: F,
        daysTracked: G, avgDaily: H, projectedAnnual: I, lastService: J, serviceInterval: K, nextServiceDue: Ln,
        kmUntilService: M, status: N, eolTarget: O, kmUntilEol: P, yearsLeft: Q, projectedEol: R,
        hasServiceLog: svc.length > 0, readings: L.length };
    });
  }

  function summary(rows) {
    var s = { total: rows.length, overdue: 0, dueSoon: 0, onSchedule: 0 };
    rows.forEach(function (r) { if (r.status === 'OVERDUE!') s.overdue++; else if (r.status === 'Due Soon') s.dueSoon++; else s.onSchedule++; });
    return s;
  }
  /** Latest reading for a vehicle (highest odometer, then latest date). */
  function latestReading(log, vid) {
    var k = key(vid), best = null;
    (log || []).forEach(function (e) {
      if (key(e.vid) !== k || num(e.odo) == null) return;
      if (!best || e.odo > best.odo || (e.odo === best.odo && String(e.date) > String(best.date))) best = e;
    });
    return best;
  }

  var api = { key: key, num: num, toSerial: toSerial, fromSerial: fromSerial, parseDate: parseDate, todayISO: todayISO,
    xround: xround, isServiceNote: isServiceNote, status: status, computeDashboard: computeDashboard, summary: summary,
    latestReading: latestReading, DUE_SOON_KM: DUE_SOON_KM, DEFAULT_INTERVAL: DEFAULT_INTERVAL, DEFAULT_EOL: DEFAULT_EOL };
  if (typeof module === 'object' && module.exports) module.exports = api; else root.FleetCore = api;
})(typeof self !== 'undefined' ? self : this);

/* Fleet Mileage – on-device .xlsx / CSV / JSON import & export (SheetJS, bundled locally). */
(function (root) {
  'use strict';
  var C = root.FleetCore || (typeof require === 'function' ? require('./core.js') : null);
  function norm(h) { return h == null ? '' : String(h).toLowerCase().replace(/\s+/g, ' ').trim(); }
  function sheetRows(XLSX, ws) { return XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false }); }
  function findHeader(rows, need, avoid) {
    for (var i = 0; i < Math.min(rows.length, 15); i++) {
      var h = (rows[i] || []).map(norm);
      var hasAll = need.every(function (n) { return h.some(function (c) { return c.indexOf(n) >= 0; }); });
      var bad = (avoid || []).some(function (n) { return h.some(function (c) { return c.indexOf(n) >= 0; }); });
      if (hasAll && !bad) return { index: i, header: h };
    }
    return null;
  }
  function col(header, names) {
    for (var n = 0; n < names.length; n++) for (var i = 0; i < header.length; i++) if (header[i].indexOf(names[n]) >= 0) return i;
    return -1;
  }
  function pickSheet(XLSX, wb, name, need, avoid) {
    var order = wb.SheetNames.slice().sort(function (a, b) { return (norm(b) === name) - (norm(a) === name); });
    for (var i = 0; i < order.length; i++) {
      var rows = sheetRows(XLSX, wb.Sheets[order[i]]), h = findHeader(rows, need, avoid);
      if (h) return { name: order[i], rows: rows, h: h };
    }
    return null;
  }
  function idOf(v) { if (v == null) return ''; if (typeof v === 'number') return String(v); return String(v).trim(); }
  function text(v) { return v == null ? '' : String(v).trim(); }

  /** Read Settings + Log sheets from the original workbook or one of our exports. */
  function importWorkbook(XLSX, data) {
    var wb = XLSX.read(data, { type: data instanceof ArrayBuffer || (typeof Uint8Array !== 'undefined' && data instanceof Uint8Array) ? 'array' : 'buffer', cellDates: false });
    var warnings = [];
    var st = pickSheet(XLSX, wb, 'settings', ['vehicle id', 'service interval'], ['current km']);
    var lg = pickSheet(XLSX, wb, 'log', ['date', 'vehicle id', 'odometer'], ['current km']);
    if (!st && !lg) throw new Error('No "Settings" or "Log" sheet with the expected columns was found in this workbook.');
    var vehicles = [], log = [], seen = Object.create(null);
    if (st) {
      var h = st.h.header, ci = { id: col(h, ['vehicle id']), make: col(h, ['make', 'model']), interval: col(h, ['service interval']),
        eol: col(h, ['end-of-life', 'end of life', 'eol']), start: col(h, ['starting odometer', 'start']), notes: col(h, ['notes']) };
      st.rows.slice(st.h.index + 1).forEach(function (r) {
        var id = idOf(r[ci.id]); if (!id) return;
        if (seen[C.key(id)]) { warnings.push('Duplicate vehicle ' + id + ' in Settings ignored'); return; }
        seen[C.key(id)] = 1;
        vehicles.push({ id: id, make: ci.make >= 0 ? text(r[ci.make]) : '', interval: ci.interval >= 0 ? C.num(r[ci.interval]) : null,
          eol: ci.eol >= 0 ? C.num(r[ci.eol]) : null, start: ci.start >= 0 ? C.num(r[ci.start]) : null, notes: ci.notes >= 0 ? text(r[ci.notes]) : '' });
      });
    } else warnings.push('No Settings sheet found – vehicles were created from the Log.');
    if (lg) {
      var g = lg.h.header, li = { date: col(g, ['date']), vid: col(g, ['vehicle id']), odo: col(g, ['odometer']), notes: col(g, ['notes']) };
      lg.rows.slice(lg.h.index + 1).forEach(function (r, i) {
        var vid = idOf(r[li.vid]), odo = C.num(r[li.odo]), date = C.parseDate(r[li.date]);
        if (!vid && odo == null && r[li.date] == null) return;
        if (!vid || odo == null) { warnings.push('Log row ' + (lg.h.index + i + 2) + ' skipped (missing vehicle or odometer)'); return; }
        if (!date) warnings.push('Log row ' + (lg.h.index + i + 2) + ' has no valid date');
        log.push({ date: date || '', vid: vid, odo: odo, notes: li.notes >= 0 ? text(r[li.notes]) : '' });
        if (!st && !seen[C.key(vid)]) { seen[C.key(vid)] = 1; vehicles.push({ id: vid, make: '', interval: C.DEFAULT_INTERVAL, eol: C.DEFAULT_EOL, start: null, notes: '' }); }
      });
    } else warnings.push('No Log sheet found – only vehicles were imported.');
    return { vehicles: vehicles, log: log, warnings: warnings };
  }

  function xid(id) { return /^\d+$/.test(id) && id.length < 15 ? Number(id) : id; } // keep numeric IDs numeric, like the original
  function cell(v, f, z) {
    var c = v === '' || v == null ? { t: 's', v: '' } : typeof v === 'number' ? { t: 'n', v: v } : { t: 's', v: String(v) };
    if (f) c.f = f; if (z) c.z = z; return c;
  }
  var DASH_HEAD = ['Vehicle ID', 'Make/Model', 'Current Km', 'Total Driven (km)', 'Trips', 'Avg per Trip (km)', 'Days Tracked', 'Avg Daily (km)',
    'Projected Annual (km)', 'Last Service (km)', 'Service Interval (km)', 'Next Service Due (km)', 'Km Until Service', 'Status',
    'EOL Target (km)', 'Km Until EOL', 'Years Left', 'Projected EOL Date'];
  var SET_HEAD = ['Vehicle ID', 'Make/Model', 'Service Interval (km)', 'End-of-Life Target (km)', 'Starting Odometer (km)', 'Notes'];
  var LOG_HEAD = ['Date', 'Vehicle ID', 'Odometer (km)', 'Notes'];
  var DATE_FMT = 'm/d/yy'; // Excel built-in short date (shows in the device's local date order)
  function dashFormulas(r) {
    var A = 'A' + r, VL = function (n) { return 'VLOOKUP(' + A + ',Settings!$A:$F,' + n + ',FALSE)'; };
    var LA = 'Log!$A:$A', LB = 'Log!$B:$B', LC = 'Log!$C:$C', LD = 'Log!$D:$D';
    return [null, 'IFERROR(' + VL(2) + ',"Check Settings")', '_xlfn.MAXIFS(' + LC + ',' + LB + ',' + A + ')', 'C' + r + '-IFERROR(' + VL(5) + ',0)',
      'COUNTIFS(' + LB + ',' + A + ')-1', 'IF(E' + r + '=0,"",D' + r + '/E' + r + ')',
      'IFERROR(_xlfn.MAXIFS(' + LA + ',' + LB + ',' + A + ')-_xlfn.MINIFS(' + LA + ',' + LB + ',' + A + '),"")',
      'IF(G' + r + '=0,"",D' + r + '/G' + r + ')', 'IFERROR(H' + r + '*365,"")',
      'IFERROR(_xlfn.MAXIFS(' + LC + ',' + LB + ',' + A + ',' + LD + ',"*service*"),' + VL(5) + ')',
      'IFERROR(' + VL(3) + ',10000)', 'J' + r + '+K' + r, 'L' + r + '-C' + r,
      'IF(M' + r + '<0,"OVERDUE!",IF(M' + r + '<1000,"Due Soon","On Schedule"))', 'IFERROR(' + VL(4) + ',300000)', 'O' + r + '-C' + r,
      'IFERROR(IF(I' + r + '=0,"N/A",ROUND(P' + r + '/I' + r + ',1)),"")', 'IFERROR(IF(Q' + r + '="N/A","",TODAY()+Q' + r + '*365),"")'];
  }
  function setRef(XLSX, ws, rows, cols) { ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(rows - 1, 0), c: cols - 1 } }); }

  /** Build a workbook with Dashboard (live formulas + cached values), Settings and Log sheets, like the original. */
  function buildWorkbook(XLSX, state, todaySerial) {
    var wb = XLSX.utils.book_new(), rows = C.computeDashboard(state.vehicles, state.log, todaySerial);
    var dash = {}; DASH_HEAD.forEach(function (h, c) { dash[XLSX.utils.encode_cell({ r: 1, c: c })] = cell(h); });
    var keys = ['id', 'make', 'currentKm', 'totalDriven', 'trips', 'avgPerTrip', 'daysTracked', 'avgDaily', 'projectedAnnual', 'lastService',
      'serviceInterval', 'nextServiceDue', 'kmUntilService', 'status', 'eolTarget', 'kmUntilEol', 'yearsLeft', 'projectedEol'];
    rows.forEach(function (d, i) {
      var r = i + 3, f = dashFormulas(r);
      keys.forEach(function (k, c) { var v = c === 0 ? xid(String(d.id)) : d[k]; dash[XLSX.utils.encode_cell({ r: r - 1, c: c })] = cell(v, f[c], c === 17 ? DATE_FMT : (c === 5 || c === 7 || c === 8 ? '0' : null)); });
    });
    setRef(XLSX, dash, rows.length + 2, DASH_HEAD.length);
    dash['!cols'] = DASH_HEAD.map(function (h, i) { return { wch: i === 1 ? 22 : Math.max(10, h.length + 2) }; });
    var set = XLSX.utils.aoa_to_sheet([SET_HEAD].concat(state.vehicles.map(function (v) {
      return [xid(String(v.id)), v.make || '', v.interval == null ? '' : v.interval, v.eol == null ? '' : v.eol, v.start == null ? '' : v.start, v.notes || ''];
    })));
    set['!cols'] = [{ wch: 12 }, { wch: 24 }, { wch: 20 }, { wch: 22 }, { wch: 22 }, { wch: 30 }];
    var sorted = state.log.slice().sort(function (a, b) { return String(a.date).localeCompare(String(b.date)); });
    var lg = XLSX.utils.aoa_to_sheet([LOG_HEAD].concat(sorted.map(function (e) { return [C.toSerial(e.date) == null ? '' : C.toSerial(e.date), xid(String(e.vid)), e.odo, e.notes || '']; })));
    sorted.forEach(function (e, i) { var a = lg['A' + (i + 2)]; if (a && a.t === 'n') a.z = DATE_FMT; });
    lg['!cols'] = [{ wch: 12 }, { wch: 12 }, { wch: 15 }, { wch: 30 }];
    XLSX.utils.book_append_sheet(wb, dash, 'Dashboard');
    XLSX.utils.book_append_sheet(wb, set, 'Settings');
    XLSX.utils.book_append_sheet(wb, lg, 'Log');
    return wb;
  }
  function exportWorkbook(XLSX, state, todaySerial) { return XLSX.write(buildWorkbook(XLSX, state, todaySerial), { type: 'array', bookType: 'xlsx', compression: true }); }

  function csvField(v) { var s = v == null ? '' : String(v); if (/^[=+\-@\t\r]/.test(s) && !/^-?\d/.test(s)) s = "'" + s; return /[",\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }
  function logCSV(log) {
    var sorted = log.slice().sort(function (a, b) { return String(a.date).localeCompare(String(b.date)); });
    return [LOG_HEAD].concat(sorted.map(function (e) { return [e.date, e.vid, e.odo, e.notes]; })).map(function (r) { return r.map(csvField).join(','); }).join('\r\n') + '\r\n';
  }
  function backupJSON(state) { return JSON.stringify({ app: 'fleet-mileage', version: 1, exported: new Date().toISOString(), vehicles: state.vehicles, log: state.log }, null, 1); }
  function parseBackup(txt) {
    var o = JSON.parse(txt);
    if (!o || o.app !== 'fleet-mileage' || !Array.isArray(o.vehicles) || !Array.isArray(o.log)) throw new Error('This is not a Fleet Mileage backup file.');
    return {
      vehicles: o.vehicles.filter(function (v) { return v && idOf(v.id); }).map(function (v) { return { id: idOf(v.id), make: text(v.make), interval: C.num(v.interval), eol: C.num(v.eol), start: C.num(v.start), notes: text(v.notes) }; }),
      log: o.log.filter(function (e) { return e && idOf(e.vid) && C.num(e.odo) != null; }).map(function (e) { return { uid: e.uid, date: C.parseDate(e.date) || '', vid: idOf(e.vid), odo: C.num(e.odo), notes: text(e.notes) }; })
    };
  }
  var api = { importWorkbook: importWorkbook, buildWorkbook: buildWorkbook, exportWorkbook: exportWorkbook, logCSV: logCSV, backupJSON: backupJSON,
    parseBackup: parseBackup, DASH_HEAD: DASH_HEAD, SET_HEAD: SET_HEAD, LOG_HEAD: LOG_HEAD };
  if (typeof module === 'object' && module.exports) module.exports = api; else root.FleetIO = api;
})(typeof self !== 'undefined' ? self : this);

/* Fleet Mileage – UI. Local mode keeps everything in this browser; Sheets mode talks only to your own Apps Script web app. */
(function () {
  'use strict';
  var C = window.FleetCore, IO = window.FleetIO;
  var KEY = 'fleetMileage.v1', BKEY = 'fleetMileage.backend', QKEY = 'fleetMileage.queue', VKEY = 'fleetMileage.driverVehicles', PKEY = 'fleetMileage.pin';
  var CODE_GS = "/**\n * Fleet Mileage – Google Sheets backend (Google Apps Script web app)\n * -------------------------------------------------------------------\n * Paste this whole file into Extensions › Apps Script of your fleet Google Sheet\n * (the one with the \"Settings\" and \"Log\" sheets). In a blank spreadsheet it creates\n * both sheets with the right headers on first use.\n *\n * Deploy › New deployment › type \"Web app\" › Execute as: Me › Who has access: Anyone\n * then paste the Web app URL (ending in /exec) into the Fleet Mileage app › Fleet & Setup.\n *\n * Requests: POST, Content-Type text/plain, body = JSON {action, pin, driverCode, payload}.\n * Every reply is JSON {ok:true,...} or {ok:false, code, error}.\n */\n\n// ===== ACCESS CONTROL – CHANGE THESE BEFORE YOU DEPLOY =====\n// Admin PIN: needed to see the full log, edit/delete readings and manage vehicles.\n// CHANGE '1234' to your own PIN (6+ digits recommended). '' would leave admin open to anyone with the link.\nvar ADMIN_PIN = '1234';\n// Driver code: leave '' so anyone with the driver link can submit mileage,\n// or set a short code (e.g. 'FLEET7') that drivers enter once on their phone.\nvar DRIVER_CODE = '';\n// ============================================================\n\nvar SETTINGS_SHEET = 'Settings';\nvar LOG_SHEET = 'Log';\nvar SETTINGS_HEADERS = ['Vehicle ID', 'Make/Model', 'Service Interval (km)', 'End-of-Life Target (km)', 'Starting Odometer (km)', 'Notes'];\nvar LOG_HEADERS = ['Date', 'Vehicle ID', 'Odometer (km)', 'Notes'];\nvar MAX_PIN_FAILS = 10;         // wrong admin PINs allowed per 10 minutes before admin is locked for 10 minutes\nvar LOCK_WAIT_MS = 15000;\n\nfunction doGet(e) {\n  // GET is only a health check, so no fleet data is ever exposed through a plain link.\n  return json_(handle_({ action: 'ping' }));\n}\n\nfunction doPost(e) {\n  var req;\n  try { req = JSON.parse(e && e.postData && e.postData.contents || ''); }\n  catch (err) { return json_({ ok: false, code: 'BAD_REQUEST', error: 'Request body must be JSON.' }); }\n  return json_(handle_(req || {}));\n}\n\nfunction json_(obj) {\n  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);\n}\n\nfunction fail_(code, msg) { var e = new Error(msg); e.code = code; throw e; }\n\nfunction handle_(req) {\n  try {\n    var p = req.payload || {};\n    switch (req.action) {\n      case 'ping': return ping_();\n      case 'getVehicles': checkDriver_(req); return { ok: true, vehicles: driverVehicles_() };\n      case 'submitMileage': checkDriver_(req); return withLock_(function () { return submitMileage_(p); });\n      case 'getAdminData': checkAdmin_(req); return adminData_();\n      case 'updateLogEntry': checkAdmin_(req); return withLock_(function () { return updateLogEntry_(p); });\n      case 'deleteLogEntry': checkAdmin_(req); return withLock_(function () { return deleteLogEntry_(p); });\n      case 'saveVehicle': checkAdmin_(req); return withLock_(function () { return saveVehicle_(p); });\n      case 'deleteVehicle': checkAdmin_(req); return withLock_(function () { return deleteVehicle_(p); });\n      default: fail_('BAD_REQUEST', 'Unknown action.');\n    }\n  } catch (err) {\n    return { ok: false, code: err.code || 'ERROR', error: String(err && err.message || err) };\n  }\n}\n\nfunction ping_() {\n  return { ok: true, app: 'fleet-mileage', version: 1, requiresDriverCode: DRIVER_CODE !== '', hasAdminPin: ADMIN_PIN !== '',\n    sheetName: SpreadsheetApp.getActiveSpreadsheet().getName(), serverDate: today_() };\n}\n\n// ---------- access ----------\nfunction checkDriver_(req) {\n  if (DRIVER_CODE !== '' && String(req.driverCode || '').trim().toUpperCase() !== String(DRIVER_CODE).trim().toUpperCase())\n    fail_('DRIVER_CODE', 'Driver code required or incorrect.');\n}\nfunction checkAdmin_(req) {\n  if (ADMIN_PIN === '') return;\n  var cache = CacheService.getScriptCache();\n  var fails = Number(cache.get('pinFails') || 0);\n  if (fails >= MAX_PIN_FAILS) fail_('LOCKED_OUT', 'Too many wrong PINs. Admin is locked for 10 minutes.');\n  if (String(req.pin == null ? '' : req.pin) !== String(ADMIN_PIN)) {\n    cache.put('pinFails', String(fails + 1), 600);\n    fail_('BAD_PIN', 'Wrong admin PIN.');\n  }\n}\nfunction withLock_(fn) {\n  var lock = LockService.getScriptLock();\n  try { lock.waitLock(LOCK_WAIT_MS); } catch (e) { fail_('BUSY', 'The sheet is busy. Please try again.'); }\n  try { return fn(); } finally { lock.releaseLock(); }\n}\n\n// ---------- sheet helpers ----------\nfunction ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }\nfunction tz_() { return ss_().getSpreadsheetTimeZone() || 'Etc/UTC'; }\nfunction today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }\nfunction norm_(h) { return String(h == null ? '' : h).toLowerCase().replace(/\\s+/g, ' ').trim(); }\nfunction key_(v) { return String(v == null ? '' : v).trim().toUpperCase(); }\nfunction num_(v) {\n  if (typeof v === 'number') return isFinite(v) ? v : null;\n  if (typeof v === 'string' && v.trim() !== '') { var n = Number(v.replace(/[, ]/g, '')); return isFinite(n) ? n : null; }\n  return null;\n}\nfunction sheet_(name, headers) {\n  var ss = ss_(), sh = ss.getSheetByName(name);\n  if (!sh) sh = ss.insertSheet(name);\n  if (sh.getLastRow() === 0) {\n    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');\n    sh.setFrozenRows(1);\n  }\n  return sh;\n}\nfunction colMap_(sh, spec) {\n  var lastCol = Math.max(sh.getLastColumn(), 1);\n  var head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(norm_), map = {};\n  Object.keys(spec).forEach(function (k) {\n    map[k] = -1;\n    for (var n = 0; n < spec[k].length && map[k] < 0; n++)\n      for (var i = 0; i < head.length; i++) if (head[i] && head[i].indexOf(spec[k][n]) >= 0) { map[k] = i; break; }\n  });\n  map.width = lastCol;\n  return map;\n}\nvar SET_SPEC = { id: ['vehicle id'], make: ['make', 'model'], interval: ['service interval'], eol: ['end-of-life', 'end of life', 'eol'], start: ['starting odometer'], notes: ['notes'] };\nvar LOG_SPEC = { date: ['date'], vid: ['vehicle id'], odo: ['odometer'], notes: ['notes'] };\nfunction rows_(sh, width) {\n  var n = sh.getLastRow() - 1;\n  return n > 0 ? sh.getRange(2, 1, n, width).getValues() : [];\n}\nfunction isoDate_(v) {\n  if (v instanceof Date) return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');\n  if (typeof v === 'number' && v > 0) return Utilities.formatDate(new Date(Math.round((v - 25569) * 864e5)), 'Etc/UTC', 'yyyy-MM-dd');\n  var s = String(v == null ? '' : v).trim(), m;\n  if ((m = /^(\\d{4})-(\\d{1,2})-(\\d{1,2})/.exec(s))) return validIso_(+m[1], +m[2], +m[3]);\n  if ((m = /^(\\d{1,2})[\\/.\\-](\\d{1,2})[\\/.\\-](\\d{2,4})$/.exec(s))) return validIso_(+m[3] < 100 ? +m[3] + 2000 : +m[3], +m[2], +m[1]);\n  return '';\n}\nfunction validIso_(y, mo, d) {\n  var t = new Date(Date.UTC(y, mo - 1, d));\n  if (t.getUTCFullYear() !== y || t.getUTCMonth() !== mo - 1 || t.getUTCDate() !== d) return '';\n  return y + '-' + (mo < 10 ? '0' : '') + mo + '-' + (d < 10 ? '0' : '') + d;\n}\nfunction sheetDate_(iso) { return Utilities.parseDate(iso, tz_(), 'yyyy-MM-dd'); } // midnight in the sheet's time zone\nfunction safeText_(s) {\n  s = String(s == null ? '' : s).replace(/[\\r\\n\\t]+/g, ' ').trim().slice(0, 500);\n  return /^[=+\\-@]/.test(s) ? \"'\" + s : s; // never let a note become a formula\n}\nfunction isService_(n) { return /service/i.test(String(n || '')); }\n\nfunction readSettings_() {\n  var sh = sheet_(SETTINGS_SHEET, SETTINGS_HEADERS), c = colMap_(sh, SET_SPEC);\n  if (c.id < 0) fail_('SETUP', 'The Settings sheet needs a \"Vehicle ID\" column.');\n  var out = [];\n  rows_(sh, c.width).forEach(function (r, i) {\n    if (key_(r[c.id]) === '') return;\n    out.push({ row: i + 2, raw: r[c.id], id: String(r[c.id]).trim(), makeModel: c.make >= 0 ? String(r[c.make]).trim() : '',\n      serviceInterval: c.interval >= 0 ? num_(r[c.interval]) : null, eolTarget: c.eol >= 0 ? num_(r[c.eol]) : null,\n      startOdometer: c.start >= 0 ? num_(r[c.start]) : null, notes: c.notes >= 0 ? String(r[c.notes]).trim() : '' });\n  });\n  return { sheet: sh, cols: c, vehicles: out };\n}\nfunction readLog_() {\n  var sh = sheet_(LOG_SHEET, LOG_HEADERS), c = colMap_(sh, LOG_SPEC);\n  if (c.date < 0 || c.vid < 0 || c.odo < 0) fail_('SETUP', 'The Log sheet needs Date, Vehicle ID and Odometer (km) columns.');\n  var out = [];\n  rows_(sh, c.width).forEach(function (r, i) {\n    if (key_(r[c.vid]) === '' && num_(r[c.odo]) == null) return;\n    out.push({ row: i + 2, date: isoDate_(r[c.date]), vid: String(r[c.vid]).trim(), odo: num_(r[c.odo]), notes: c.notes >= 0 ? String(r[c.notes]) : '' });\n  });\n  return { sheet: sh, cols: c, entries: out };\n}\nfunction findVehicle_(vehicles, id) {\n  var k = key_(id);\n  for (var i = 0; i < vehicles.length; i++) if (key_(vehicles[i].id) === k) return vehicles[i];\n  return null;\n}\n\n// ---------- driver ----------\nfunction driverVehicles_() {\n  var set = readSettings_().vehicles, log = readLog_().entries, latest = {};\n  log.forEach(function (e) {\n    var k = key_(e.vid); if (e.odo == null) return;\n    var cur = latest[k];\n    if (!cur || e.odo > cur.odo || (e.odo === cur.odo && e.date > cur.date)) latest[k] = e;\n  });\n  return set.map(function (v) {\n    var l = latest[key_(v.id)];\n    return { id: v.id, makeModel: v.makeModel, currentKm: l ? l.odo : null, lastDate: l ? l.date : '' };\n  });\n}\n\nfunction submitMileage_(p) {\n  var cache = CacheService.getScriptCache();\n  if (p.submissionId) {\n    var prev = cache.get('sub:' + p.submissionId);\n    if (prev) { var r = JSON.parse(prev); r.duplicate = true; return r; } // retried after a lost reply – don't log twice\n  }\n  var set = readSettings_(), v = findVehicle_(set.vehicles, p.vehicleId);\n  if (!v) fail_('VALIDATION', 'Unknown vehicle: ' + String(p.vehicleId || '').slice(0, 40));\n  var odo = num_(p.odometer);\n  if (odo == null || odo < 0 || odo > 9999999) fail_('VALIDATION', 'Odometer must be a number of kilometres.');\n  var date = p.date ? isoDate_(p.date) : today_();\n  if (!date) fail_('VALIDATION', 'Invalid date.');\n  var notes = String(p.notes == null ? '' : p.notes).trim();\n  if (p.serviced && !isService_(notes)) notes = notes ? 'Service – ' + notes : 'Service';\n  var lg = readLog_(), c = lg.cols, row = new Array(c.width);\n  for (var i = 0; i < c.width; i++) row[i] = '';\n  row[c.date] = sheetDate_(date); row[c.vid] = v.raw; row[c.odo] = odo;\n  if (c.notes >= 0) row[c.notes] = safeText_(notes);\n  var at = lg.sheet.getLastRow() + 1;\n  lg.sheet.getRange(at, 1, 1, c.width).setValues([row]);\n  lg.sheet.getRange(at, c.date + 1, 1, 1).setNumberFormat('yyyy-mm-dd');\n  var res = { ok: true, rowIndex: at, entry: { date: date, vehicleId: v.id, odometer: odo, notes: notes } };\n  if (p.submissionId) cache.put('sub:' + p.submissionId, JSON.stringify(res), 21600);\n  return res;\n}\n\n// ---------- admin ----------\nfunction adminData_() {\n  var set = readSettings_(), lg = readLog_();\n  return { ok: true, sheetName: ss_().getName(), serverDate: today_(),\n    vehicles: set.vehicles.map(function (v) { return { row: v.row, id: v.id, makeModel: v.makeModel, serviceInterval: v.serviceInterval, eolTarget: v.eolTarget, startOdometer: v.startOdometer, notes: v.notes }; }),\n    log: lg.entries };\n}\nfunction sameEntry_(e, x) { return e && x && key_(e.vid) === key_(x.vid) && num_(e.odo) === num_(x.odo) && String(e.date || '') === String(x.date || ''); }\n/** Find the row the admin saw. Rows can shift if someone else deleted a row, so re-check and re-locate. */\nfunction locate_(lg, p) {\n  var exp = p.expect || {};\n  var at = lg.entries.filter(function (e) { return e.row === Number(p.row); })[0];\n  if (sameEntry_(at, exp)) return at;\n  var matches = lg.entries.filter(function (e) { return sameEntry_(e, exp); });\n  if (matches.length === 1) return matches[0];\n  fail_('CONFLICT', 'That reading changed in the sheet. Refresh and try again.');\n}\nfunction updateLogEntry_(p) {\n  var lg = readLog_(), e = locate_(lg, p), n = p.entry || {}, c = lg.cols, set = readSettings_();\n  var odo = num_(n.odometer), date = isoDate_(n.date);\n  if (odo == null || odo < 0) fail_('VALIDATION', 'Odometer must be a number of kilometres.');\n  if (!date) fail_('VALIDATION', 'Invalid date.');\n  var v = findVehicle_(set.vehicles, n.vehicleId);\n  var vidVal = v ? v.raw : String(n.vehicleId || '').trim();\n  if (!vidVal && vidVal !== 0) fail_('VALIDATION', 'Vehicle ID is required.');\n  var row = lg.sheet.getRange(e.row, 1, 1, c.width).getValues()[0];\n  row[c.date] = sheetDate_(date); row[c.vid] = vidVal; row[c.odo] = odo;\n  if (c.notes >= 0) row[c.notes] = safeText_(n.notes);\n  lg.sheet.getRange(e.row, 1, 1, c.width).setValues([row]);\n  return { ok: true, row: e.row };\n}\nfunction deleteLogEntry_(p) {\n  var lg = readLog_(), e = locate_(lg, p);\n  lg.sheet.deleteRow(e.row);\n  return { ok: true, row: e.row };\n}\nfunction saveVehicle_(p) {\n  var v = p.vehicle || {}, set = readSettings_(), c = set.cols, id = String(v.id == null ? '' : v.id).trim();\n  if (!id) fail_('VALIDATION', 'Vehicle ID is required.');\n  ['serviceInterval', 'eolTarget', 'startOdometer'].forEach(function (k) {\n    if (v[k] !== '' && v[k] != null && num_(v[k]) == null) fail_('VALIDATION', k + ' must be a number.');\n  });\n  var orig = p.originalId != null && p.originalId !== '' ? findVehicle_(set.vehicles, p.originalId) : null;\n  if (p.originalId != null && p.originalId !== '' && !orig) fail_('NOT_FOUND', 'Vehicle not found. Refresh and try again.');\n  var clash = findVehicle_(set.vehicles, id);\n  if (clash && clash !== orig) fail_('VALIDATION', 'Vehicle ' + id + ' already exists.');\n  var idVal = /^\\d{1,12}$/.test(id) ? Number(id) : id;\n  var row = orig ? set.sheet.getRange(orig.row, 1, 1, c.width).getValues()[0] : new Array(c.width).join('|').split('|').map(function () { return ''; });\n  var put = function (k, val) { if (c[k] >= 0) row[c[k]] = val; };\n  put('id', idVal); put('make', safeText_(v.makeModel)); put('interval', num_(v.serviceInterval) == null ? '' : num_(v.serviceInterval));\n  put('eol', num_(v.eolTarget) == null ? '' : num_(v.eolTarget)); put('start', num_(v.startOdometer) == null ? '' : num_(v.startOdometer)); put('notes', safeText_(v.notes));\n  var at = orig ? orig.row : set.sheet.getLastRow() + 1;\n  set.sheet.getRange(at, 1, 1, c.width).setValues([row]);\n  var renamed = 0;\n  if (orig && key_(orig.id) !== key_(id) && p.renameLogs !== false) {\n    var lg = readLog_();\n    lg.entries.forEach(function (e) {\n      if (key_(e.vid) === key_(orig.id)) { lg.sheet.getRange(e.row, lg.cols.vid + 1, 1, 1).setValues([[idVal]]); renamed++; }\n    });\n  }\n  return { ok: true, row: at, created: !orig, renamedLogRows: renamed };\n}\nfunction deleteVehicle_(p) {\n  var set = readSettings_(), v = findVehicle_(set.vehicles, p.id);\n  if (!v) fail_('NOT_FOUND', 'Vehicle not found. Refresh and try again.');\n  var removed = 0;\n  if (p.deleteLogs) {\n    var lg = readLog_();\n    lg.entries.filter(function (e) { return key_(e.vid) === key_(v.id); }).sort(function (a, b) { return b.row - a.row; })\n      .forEach(function (e) { lg.sheet.deleteRow(e.row); removed++; });\n  }\n  set.sheet.deleteRow(v.row);\n  return { ok: true, deletedLogRows: removed };\n}\n";
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }
  var nf0 = new Intl.NumberFormat('en-AU', { maximumFractionDigits: 0 }), nf1 = new Intl.NumberFormat('en-AU', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  function km(n) { return typeof n !== 'number' ? '—' : nf0.format(n) + ' km'; }
  function n0(n) { return typeof n !== 'number' ? '—' : nf0.format(n); }
  function n1(n) { return typeof n !== 'number' ? '—' : nf1.format(n); }
  function dAU(iso) { if (!iso) return 'no date'; var p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
  function dLong(iso) { if (!iso) return 'No date'; var p = iso.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]).toLocaleDateString('en-AU', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }); }
  function serialAU(s) { return typeof s === 'number' ? dAU(C.fromSerial(s)) : '—'; }
  function timeAU(t) { return t ? new Date(t).toLocaleTimeString('en-AU', { hour: 'numeric', minute: '2-digit' }) : 'never'; }
  function parseKm(v) { var s = String(v == null ? '' : v).replace(/[^\d.]/g, ''); if (s === '') return null; var n = Number(s); return isFinite(n) ? n : null; }
  function cls(st) { return st === 'OVERDUE!' ? 'red' : st === 'Due Soon' ? 'amber' : 'green'; }
  function label(st) { return st === 'OVERDUE!' ? 'OVERDUE' : st; }
  function readJSON(k, d) { try { var v = JSON.parse(localStorage.getItem(k)); return v == null ? d : v; } catch (e) { return d; } }
  function writeJSON(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { toast('Could not save – storage is full or blocked'); } }

  /* ---------- state ---------- */
  var S = load();                                   // local-mode data
  var B = readJSON(BKEY, null) || { api: '', driverCode: '', role: 'admin', info: null }; // backend config
  var Q = readJSON(QKEY, []);                       // offline submission queue
  var DV = readJSON(VKEY, { vehicles: [], at: 0 }); // driver vehicle list (Sheets mode)
  var R = null;                                     // admin data from the Sheet (memory only)
  var ui = { tab: 'dash', filter: 'all', q: '', sort: 'service', open: {}, logVid: '', hist: { vid: '', from: '', to: '', q: '' }, done: null, unlockErr: '', flushing: false };
  function blank() { return { vehicles: [], log: [], prefs: { theme: 'auto', recent: [] } }; }
  function load() {
    var o = readJSON(KEY, null);
    if (o && Array.isArray(o.vehicles) && Array.isArray(o.log)) { o.prefs = o.prefs || { theme: 'auto', recent: [] }; o.prefs.recent = o.prefs.recent || []; return o; }
    return blank();
  }
  function save() {
    writeJSON(KEY, S);
    if (S.log.length && navigator.storage && navigator.storage.persist && !save.asked) { save.asked = true; navigator.storage.persist().catch(function () {}); }
  }
  function saveB() { writeJSON(BKEY, B); }
  function saveQ() { writeJSON(QKEY, Q); }
  function remote() { return !!B.api; }
  function pin() { try { return sessionStorage.getItem(PKEY) || ''; } catch (e) { return ''; } }
  function setPin(p) { try { if (p) sessionStorage.setItem(PKEY, p); else sessionStorage.removeItem(PKEY); } catch (e) {} }
  function needsPin() { return remote() && !(B.info && B.info.hasAdminPin === false); }
  function adminLocked() { return remote() && (!R || (needsPin() && !pin())); }
  function D() { return remote() ? (R || { vehicles: [], log: [] }) : S; }
  function findV(id, list) { var k = C.key(id), vs = list || D().vehicles; for (var i = 0; i < vs.length; i++) if (C.key(vs[i].id) === k) return vs[i]; return null; }
  function dash() { return C.computeDashboard(D().vehicles, D().log, C.toSerial(C.todayISO())); }
  function touchRecent(id) { var r = S.prefs.recent.filter(function (x) { return C.key(x) !== C.key(id); }); r.unshift(id); S.prefs.recent = r.slice(0, 6); save(); }
  function ensureUids() { S.log.forEach(function (e) { if (!e.uid) e.uid = uid(); }); }

  /* ---------- links: ?mode=driver&api=… or #driver&api=… ---------- */
  function validApi(u) {
    try { var x = new URL(u); } catch (e) { return false; }
    if (x.origin === location.origin) return true; // self-hosted / test backends
    return x.protocol === 'https:' && (x.hostname === 'script.google.com' || x.hostname === 'script.googleusercontent.com');
  }
  (function parseLink() {
    var q = new URLSearchParams(location.search), h = new URLSearchParams(location.hash.replace(/^#/, ''));
    var mode = q.get('mode') || h.get('mode') || (h.has('driver') ? 'driver' : h.has('admin') ? 'admin' : '');
    var api = q.get('api') || h.get('api'), code = q.get('code') || h.get('code');
    var touched = false;
    if (api && validApi(api)) { if (api !== B.api) { B.api = api; B.info = null; DV = { vehicles: [], at: 0 }; writeJSON(VKEY, DV); } touched = true; }
    if (code) { B.driverCode = code; touched = true; }
    if (mode === 'driver' || mode === 'admin') { B.role = mode; touched = true; }
    if (h.has('log')) ui.tab = 'log';
    if (touched) { saveB(); try { history.replaceState(null, '', location.pathname); } catch (e) {} }
  })();

  /* ---------- Apps Script API (text/plain JSON POST → no CORS preflight) ---------- */
  function err(code, msg) { var e = new Error(msg); e.code = code; return e; }
  function call(action, payload, opts) {
    if (!B.api && !(opts && opts.url)) return Promise.reject(err('NO_BACKEND', 'No Google Sheets backend connected.'));
    var url = (opts && opts.url) || B.api, ctl = typeof AbortController === 'function' ? new AbortController() : null;
    var timer = ctl && setTimeout(function () { ctl.abort(); }, 25000);
    return fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, cache: 'no-store', credentials: 'omit', redirect: 'follow',
      signal: ctl ? ctl.signal : undefined, body: JSON.stringify({ action: action, pin: (opts && opts.pin != null) ? opts.pin : pin(), driverCode: B.driverCode || '', payload: payload || {} }) })
      .then(function (r) { return r.text().then(function (t) { return { status: r.status, text: t }; }); }, function () { throw err('NETWORK', 'No connection to the Google Sheet.'); })
      .then(function (r) {
        clearTimeout(timer);
        var j; try { j = JSON.parse(r.text); } catch (e) { throw err('BAD_RESPONSE', 'The backend did not answer with JSON. Check the web app is deployed with access set to "Anyone".'); }
        if (!j || j.ok !== true) throw err((j && j.code) || 'ERROR', (j && j.error) || 'Request failed.');
        return j;
      }, function (e) { clearTimeout(timer); throw e; });
  }
  function ping(url) { return call('ping', {}, { url: url }); }
  function mapAdmin(j) {
    return { sheetName: j.sheetName, at: Date.now(),
      vehicles: j.vehicles.map(function (v) { return { id: String(v.id), make: v.makeModel || '', interval: v.serviceInterval, eol: v.eolTarget, start: v.startOdometer, notes: v.notes || '', row: v.row }; }),
      log: j.log.map(function (e) { return { uid: 'r' + e.row, row: e.row, date: e.date, vid: String(e.vid), odo: e.odo, notes: e.notes || '' }; }) };
  }
  function loadAdmin(p) {
    return call('getAdminData', {}, p != null ? { pin: p } : null).then(function (j) {
      if (p != null) setPin(p);
      R = mapAdmin(j); B.info = B.info || {}; B.info.sheetName = j.sheetName; saveB(); ui.unlockErr = ''; return R;
    });
  }
  function refreshDriverVehicles() {
    return call('getVehicles').then(function (j) {
      DV = { at: Date.now(), vehicles: j.vehicles.map(function (v) { return { id: String(v.id), make: v.makeModel || '', currentKm: v.currentKm, lastDate: v.lastDate || '' }; }) };
      writeJSON(VKEY, DV); return DV;
    });
  }
  function handleErr(e, quiet) {
    var c = e && e.code;
    if (c === 'BAD_PIN' || c === 'LOCKED_OUT') { setPin(''); R = null; ui.unlockErr = e.message; render(); toast(e.message); return; }
    if (c === 'DRIVER_CODE') { B.driverCode = ''; saveB(); askDriverCode().then(function () { boot(); }); return; }
    if (c === 'CONFLICT') { toast(e.message); refreshAdmin(); return; }
    if (quiet) return;
    if (c === 'NETWORK') toast('No connection – try again when you have signal');
    else alertBox('Google Sheet error', esc(e && e.message || String(e)));
  }
  function refreshAdmin() {
    if (!remote() || (needsPin() && !pin())) { render(); return Promise.resolve(); }
    ui.syncing = true; render();
    return loadAdmin().then(function () { ui.syncing = false; render(); }, function (e) { ui.syncing = false; render(); handleErr(e); });
  }

  /* ---------- offline queue ---------- */
  function retryable(e) { return e && (e.code === 'NETWORK' || e.code === 'BUSY'); }
  function bumpDriverKm(vid, odo, date) {
    var v = findV(vid, DV.vehicles); if (!v) return;
    if (v.currentKm == null || odo > v.currentKm || (odo === v.currentKm && date > v.lastDate)) { v.currentKm = odo; v.lastDate = date; writeJSON(VKEY, DV); }
  }
  function flushQueue(manual) {
    if (ui.flushing || !remote()) return Promise.resolve(0);
    var todo = Q.filter(function (x) { return !x.error; });
    if (!todo.length) { if (manual) toast('Nothing waiting to sync'); return Promise.resolve(0); }
    ui.flushing = true; var sent = 0;
    var step = function (i) {
      if (i >= todo.length) return Promise.resolve();
      var it = todo[i];
      return call('submitMileage', it).then(function (j) {
        Q = Q.filter(function (x) { return x.submissionId !== it.submissionId; }); saveQ(); sent++;
        bumpDriverKm(it.vehicleId, it.odometer, j.entry && j.entry.date || it.date);
        return step(i + 1);
      }, function (e) {
        if (retryable(e)) throw e;
        if (e.code === 'DRIVER_CODE' || e.code === 'BAD_RESPONSE') throw e;
        it.error = e.message; saveQ(); return step(i + 1);
      });
    };
    return step(0).then(function () { return null; }, function (e) { return e; }).then(function (e) {
      ui.flushing = false;
      if (sent) { toast('Synced ' + sent + ' offline reading' + (sent > 1 ? 's' : '')); if (R) refreshAdmin(); }
      else if (manual && e) handleErr(e);
      else if (e && e.code === 'DRIVER_CODE') handleErr(e);
      render(); return sent;
    });
  }
  function queueBanner() {
    if (!Q.length) return '';
    var waiting = Q.filter(function (x) { return !x.error; }).length, failed = Q.length - waiting;
    return '<div class="banner" data-test="queue-banner"><div><b>' + (waiting ? waiting + ' reading' + (waiting > 1 ? 's' : '') + ' saved offline' : 'Submission problem') + '</b><br><small>' +
      (waiting ? 'Will sync automatically when you\'re back online.' : '') + (failed ? ' ' + failed + ' couldn\'t be submitted: ' + esc(Q.filter(function (x) { return x.error; })[0].error) : '') + '</small></div>' +
      '<div class="bbtns">' + (waiting ? '<button class="btn small" data-act="sync" data-test="sync-now">Sync now</button>' : '') + (failed ? '<button class="btn small danger" data-act="dropfailed">Discard failed</button>' : '') + '</div></div>';
  }

  /* ---------- toast & modal ---------- */
  var tt;
  function toast(msg) { var t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(tt); tt = setTimeout(function () { t.classList.remove('show'); }, 2800); }
  var modal = $('#modal'), mform = $('#modalForm');
  function openModal(html, onSubmit) {
    mform.innerHTML = html;
    mform.onsubmit = function (ev) { var v = ev.submitter && ev.submitter.value; if (v === 'cancel') return; if (onSubmit && onSubmit(v, ev) === false) ev.preventDefault(); };
    if (modal.open) modal.close();
    if (typeof modal.showModal === 'function') modal.showModal(); else modal.setAttribute('open', '');
    var f = mform.querySelector('[autofocus]'); if (f) setTimeout(function () { f.focus(); }, 30);
  }
  function choose(title, msg, options) {
    return new Promise(function (res) {
      openModal('<h2>' + esc(title) + '</h2><p class="small">' + msg + '</p><div class="stack">' +
        options.map(function (o) { return '<button class="btn block ' + (o.cls || '') + '" value="' + esc(o.value) + '">' + esc(o.label) + '</button>'; }).join('') +
        '<button class="btn block" value="cancel" data-test="choose-cancel">Cancel</button></div>', function (v) { res(v); });
      modal.addEventListener('close', function h() { modal.removeEventListener('close', h); res(modal.returnValue || 'cancel'); });
    });
  }
  function alertBox(title, html) { openModal('<h2>' + esc(title) + '</h2><div class="small">' + html + '</div><button class="btn primary block" value="ok" style="margin-top:12px">OK</button>'); }
  function askDriverCode() {
    return new Promise(function (res) {
      openModal('<h2>Driver code</h2><p class="small">Your fleet manager set a driver code. Enter it once and this phone will remember it.</p>' +
        '<input name="code" autocapitalize="characters" autocomplete="off" autofocus data-test="driver-code"><button class="btn primary block" value="ok" style="margin-top:12px" data-test="driver-code-save">Save</button>', function () {
        var c = mform.elements.code.value.trim(); if (!c) return false; B.driverCode = c; saveB(); res(c);
      });
    });
  }

  /* ---------- layout / tabs ---------- */
  function go(tab) {
    ui.tab = tab; ui.done = null;
    if (tab === 'dash' && remote() && pin() && (!R || Date.now() - R.at > 60000)) { refreshAdmin(); window.scrollTo(0, 0); return; }
    render(); window.scrollTo(0, 0);
  }
  $$('.tabbar button').forEach(function (b) { b.addEventListener('click', function () { go(b.dataset.tab); }); });
  function header() {
    var driver = B.role === 'driver', h = '';
    if (driver) h = '<button class="hdrbtn" data-act="toadmin" data-test="admin-btn" title="Admin">🔒 Admin</button>';
    else {
      h = '<button class="hdrbtn" data-act="todriver" data-test="driver-btn">Driver</button>';
      if (remote() && pin()) h += '<button class="hdrbtn" data-act="lock" data-test="lock-btn">Lock</button>';
    }
    $('#hdrActions').innerHTML = h;
    var d = D();
    $('#subtitle').textContent = driver ? (remote() ? 'Submit mileage · ' + ((B.info && B.info.sheetName) || 'Google Sheet') : 'Submit mileage · this phone only')
      : remote() ? (R ? d.vehicles.length + ' vehicles · ' + d.log.length + ' readings · Sheet' : 'Google Sheet · locked')
      : (S.vehicles.length ? S.vehicles.length + ' vehicles · ' + S.log.length + ' readings · this phone' : 'Odometer log & service tracker');
  }
  function render() {
    var driver = B.role === 'driver';
    document.body.classList.toggle('driver', driver);
    header();
    if (driver) {
      $$('.tab').forEach(function (s) { s.hidden = s.id !== 'tab-log'; });
      renderSubmit($('#tab-log'), true); return;
    }
    $$('.tabbar button').forEach(function (b) { b.classList.toggle('on', b.dataset.tab === ui.tab); });
    $$('.tab').forEach(function (s) { s.hidden = s.id !== 'tab-' + ui.tab; });
    if (ui.tab === 'fleet') return renderFleet();
    if (ui.tab === 'log') return renderSubmit($('#tab-log'), false);
    if (adminLocked()) return renderUnlock($('#tab-' + ui.tab));
    if (ui.tab === 'dash') renderDash(); else renderHist();
  }

  /* ---------- admin unlock ---------- */
  function renderUnlock(el) {
    var needs = needsPin();
    el.innerHTML = '<div class="card empty" data-test="unlock"><div class="big" aria-hidden="true">🔒</div><h2>Admin</h2><p>Connected to the Google Sheet' + (B.info && B.info.sheetName ? ' “' + esc(B.info.sheetName) + '”' : '') + '. ' +
      (needs ? 'Enter the admin PIN set in Code.gs.' : 'Load the latest data.') + '</p><form id="unlockForm" class="stack">' +
      (needs ? '<input id="pinIn" type="password" inputmode="numeric" autocomplete="current-password" placeholder="Admin PIN" aria-label="Admin PIN" data-test="pin-input">' : '') +
      (ui.unlockErr ? '<div class="warn" data-test="pin-error">' + esc(ui.unlockErr) + '</div>' : '') +
      '<button class="btn primary big block" data-test="unlock-btn">' + (needs ? 'Unlock' : 'Load data') + '</button></form></div>';
    var f = $('#unlockForm');
    f.addEventListener('submit', function (ev) {
      ev.preventDefault(); var p = needs ? $('#pinIn').value.trim() : '';
      if (needs && !p) { $('#pinIn').focus(); return; }
      f.querySelector('button').disabled = true; f.querySelector('button').textContent = 'Checking…';
      loadAdmin(p).then(function () { toast('Unlocked'); render(); }, function (e) {
        if (e.code === 'BAD_PIN' || e.code === 'LOCKED_OUT') { ui.unlockErr = e.code === 'BAD_PIN' ? 'Wrong PIN. Try again.' : e.message; setPin(''); render(); }
        else { ui.unlockErr = e.message; render(); }
      });
    });
    if (needs) setTimeout(function () { var i = $('#pinIn'); if (i) i.focus(); }, 50);
  }

  /* ---------- empty state ---------- */
  function emptyCard() {
    if (remote()) return '<div class="card empty" data-test="empty"><div class="big" aria-hidden="true">🚙</div><h2>No vehicles in the sheet yet</h2><p>Add vehicles in Setup, or add rows to the Settings sheet.</p><button class="btn primary block" data-act="addveh">Add a vehicle</button></div>';
    return '<div class="card empty" data-test="empty"><div class="big" aria-hidden="true">🚙</div><h2>Start your fleet log</h2>' +
      '<p>Load your existing Excel workbook (read on this phone, never uploaded), or connect a Google Sheet in Setup so drivers can submit mileage.</p><div class="stack">' +
      '<button class="btn primary big block" data-act="import" data-test="import-xlsx">Import your Excel workbook (.xlsx)</button>' +
      '<button class="btn block" data-act="demo" data-test="load-demo">Load demo fleet</button>' +
      '<button class="btn block" data-act="gosetup">Connect Google Sheet</button></div></div>';
  }

  /* ---------- dashboard ---------- */
  function syncBar() {
    if (!remote()) return '';
    return '<div class="syncbar" data-test="syncbar"><span>Live from <b>' + esc((R && R.sheetName) || 'Google Sheet') + '</b> · ' + (ui.syncing ? 'syncing…' : 'synced ' + timeAU(R && R.at)) + '</span>' +
      '<button class="btn small" data-act="refresh" data-test="refresh">↻ Refresh</button></div>';
  }
  function renderDash() {
    var el = $('#tab-dash'), d = D();
    if (!d.vehicles.length) { el.innerHTML = queueBanner() + syncBar() + emptyCard(); return; }
    var rows = dash(), sm = C.summary(rows), q = ui.q.trim().toLowerCase();
    var list = rows.filter(function (r) { return (ui.filter === 'all' || r.status === ui.filter) && (!q || (String(r.id) + ' ' + r.make).toLowerCase().indexOf(q) >= 0); });
    var rank = { 'OVERDUE!': 0, 'Due Soon': 1, 'On Schedule': 2 };
    list.sort(function (a, b) {
      if (ui.sort === 'id') return String(a.id).localeCompare(String(b.id), undefined, { numeric: true });
      if (ui.sort === 'eol') return a.kmUntilEol - b.kmUntilEol;
      if (ui.sort === 'km') return b.currentKm - a.currentKm;
      return (rank[a.status] - rank[b.status]) || (a.kmUntilService - b.kmUntilService);
    });
    var known = {}; d.vehicles.forEach(function (v) { known[C.key(v.id)] = 1; });
    var orphans = {}; d.log.forEach(function (e) { if (!known[C.key(e.vid)]) orphans[e.vid] = (orphans[e.vid] || 0) + 1; });
    var orphanIds = Object.keys(orphans);
    var kpi = function (f, n, t, c, test) { return '<button class="kpi ' + c + '" data-filter="' + f + '" aria-pressed="' + (ui.filter === f) + '" data-test="' + test + '"><b>' + n + '</b><span>' + t + '</span></button>'; };
    el.innerHTML = queueBanner() + syncBar() + '<div class="kpis">' + kpi('all', sm.total, 'Vehicles', '', 'kpi-total') + kpi('OVERDUE!', sm.overdue, 'Overdue', 'red', 'kpi-overdue') +
      kpi('Due Soon', sm.dueSoon, 'Due soon', 'amber', 'kpi-due') + kpi('On Schedule', sm.onSchedule, 'On schedule', 'green', 'kpi-ok') + '</div>' +
      '<div class="toolbar"><input type="search" id="dq" placeholder="Search vehicle or model" value="' + esc(ui.q) + '" aria-label="Search vehicles">' +
      '<select id="dsort" aria-label="Sort"><option value="service">Most urgent</option><option value="id">Vehicle ID</option><option value="km">Highest km</option><option value="eol">Closest to EOL</option></select></div>' +
      (orphanIds.length ? '<div class="warn" style="margin-bottom:10px">' + orphanIds.length + ' vehicle ID' + (orphanIds.length > 1 ? 's' : '') + ' in the log aren\'t in Fleet settings (' + esc(orphanIds.slice(0, 4).join(', ')) + (orphanIds.length > 4 ? '…' : '') + '), so they aren\'t on the dashboard, just like the spreadsheet.</div>' : '') +
      '<div class="stack" id="vlist">' + (list.length ? list.map(vehCard).join('') : '<div class="card small">No vehicles match.</div>') + '</div>' +
      '<p class="hint">Status follows the spreadsheet: <b>OVERDUE</b> when past the next service km, <b>Due soon</b> within ' + n0(C.DUE_SOON_KM) + ' km. A service is any reading whose notes contain "service".</p>';
    $('#dsort').value = ui.sort;
    $('#dq').addEventListener('input', function (e) { ui.q = e.target.value; var pos = e.target.selectionStart; renderDash(); var i = $('#dq'); i.focus(); try { i.setSelectionRange(pos, pos); } catch (x) {} });
    $('#dsort').addEventListener('change', function (e) { ui.sort = e.target.value; renderDash(); });
    $$('.kpi', el).forEach(function (b) { b.addEventListener('click', function () { ui.filter = ui.filter === b.dataset.filter ? 'all' : b.dataset.filter; renderDash(); }); });
    $$('details.veh', el).forEach(function (dd) { dd.addEventListener('toggle', function () { ui.open[dd.dataset.id] = dd.open; }); });
  }
  function vehCard(r) {
    var c = cls(r.status), pct = r.serviceInterval > 0 ? Math.max(0, Math.min(100, (r.kmUntilService / r.serviceInterval) * 100)) : 0;
    var head = r.status === 'OVERDUE!' ? 'Overdue by ' + km(-r.kmUntilService) : 'Service in ' + km(r.kmUntilService);
    var st = function (t, v) { return '<div><dt>' + t + '</dt><dd>' + v + '</dd></div>'; };
    return '<details class="card veh s-' + c + '" data-id="' + esc(r.id) + '" data-test="veh-card"' + (ui.open[r.id] ? ' open' : '') + '><summary>' +
      '<div><div class="id">' + esc(r.id) + '</div><div class="mk">' + esc(r.make || '—') + '</div></div>' +
      '<span class="pill ' + c + '" data-test="status">' + label(r.status) + '</span>' +
      '<div class="meter" aria-hidden="true"><i style="width:' + pct.toFixed(1) + '%"></i></div>' +
      '<div class="sub"><span>' + head + '</span><span data-test="current-km">' + km(r.currentKm) + '</span></div></summary>' +
      '<dl class="stats" style="margin:0">' + st('Current km', km(r.currentKm)) + st('Total driven', km(r.totalDriven)) + st('Trips', n0(r.trips)) +
      st('Avg per trip', km(r.avgPerTrip)) + st('Days tracked', n0(r.daysTracked)) + st('Avg daily', km(r.avgDaily)) + st('Projected annual', km(r.projectedAnnual)) +
      st('Last service', km(r.lastService)) + st('Service interval', km(r.serviceInterval)) + st('Next service due', km(r.nextServiceDue)) +
      st('Km until service', km(r.kmUntilService)) + st('EOL target', km(r.eolTarget)) + st('Km until EOL', km(r.kmUntilEol)) +
      st('Years left', r.yearsLeft === 'N/A' ? 'N/A' : n1(r.yearsLeft)) + st('Projected EOL date', serialAU(r.projectedEol)) + '</dl>' +
      (!r.hasServiceLog ? '<p class="hint" style="padding:0 14px">No service logged yet, so (like the spreadsheet) last service counts as 0 km. Log a reading with the Service switch on to set it.</p>' : '') +
      '<div class="acts"><button class="btn primary" data-act="logfor" data-id="' + esc(r.id) + '">＋ Log reading</button><button class="btn" data-act="histfor" data-id="' + esc(r.id) + '">History</button></div></details>';
  }

  /* ---------- submit mileage (driver view + admin "Log km") ---------- */
  function submitVehicles() {
    // [{id, make, currentKm, lastDate}] for the form
    var list;
    if (remote()) {
      list = (R && B.role !== 'driver') ? R.vehicles.map(function (v) { var l = C.latestReading(R.log, v.id); return { id: v.id, make: v.make, currentKm: l ? l.odo : null, lastDate: l ? l.date : '' }; })
        : DV.vehicles.map(function (v) { return { id: v.id, make: v.make, currentKm: v.currentKm, lastDate: v.lastDate }; });
      Q.forEach(function (it) { var v = findV(it.vehicleId, list); if (v && (v.currentKm == null || it.odometer > v.currentKm)) { v.currentKm = it.odometer; v.lastDate = it.date; v.pending = true; } });
    } else list = S.vehicles.map(function (v) { var l = C.latestReading(S.log, v.id); return { id: v.id, make: v.make, currentKm: l ? l.odo : null, lastDate: l ? l.date : '' }; });
    return list.sort(function (a, b) { return String(a.id).localeCompare(String(b.id), undefined, { numeric: true }); });
  }
  function renderSubmit(el, driver) {
    var vs = submitVehicles();
    var top = queueBanner() + (driver && remote() && !navigator.onLine ? '<div class="warn" style="margin-bottom:10px" data-test="offline-note">You\'re offline. Submissions are saved on this phone and sent when you have signal.</div>' : '');
    if (ui.done) { el.innerHTML = top + doneCard(ui.done) + '<div id="logResult"></div>'; return; }
    if (!vs.length) {
      el.innerHTML = '<h2>' + (driver ? 'Submit mileage' : 'Log a reading') + '</h2>' + top + (remote() ? '<div class="card empty" data-test="no-vehicles"><div class="big" aria-hidden="true">🚙</div><h2>' + (DV.at || R ? 'No vehicles yet' : 'Loading vehicles…') + '</h2><p>' +
        (DV.at || R ? 'Ask your fleet manager to add vehicles to the sheet.' : 'Connecting to the Google Sheet. You need signal the first time.') + '</p><button class="btn block" data-act="reloadveh">Try again</button></div>'
        : (driver ? '<div class="card empty"><h2>No vehicles on this phone</h2><p>Open the driver link from your fleet manager, or switch to Admin to add vehicles.</p></div>' : emptyCard()));
      return;
    }
    if (!ui.logVid || !findV(ui.logVid, vs)) ui.logVid = S.prefs.recent.filter(function (id) { return findV(id, vs); })[0] || '';
    var recent = S.prefs.recent.filter(function (id) { return findV(id, vs); });
    var opts = function (filter) { var f = (filter || '').toLowerCase(); return '<option value="">Choose a vehicle…</option>' + vs.filter(function (v) { return !f || (v.id + ' ' + v.make).toLowerCase().indexOf(f) >= 0 || C.key(v.id) === C.key(ui.logVid); }).map(function (v) { return '<option value="' + esc(v.id) + '"' + (C.key(v.id) === C.key(ui.logVid) ? ' selected' : '') + '>' + esc(v.id) + (v.make ? ' – ' + esc(v.make) : '') + '</option>'; }).join(''); };
    el.innerHTML = '<h2>' + (driver ? 'Submit mileage' : 'Log a reading') + '</h2>' + top + '<form id="logForm" class="card stack" novalidate autocomplete="off">' +
      (recent.length ? '<div><span class="small">Recent</span><div class="chips" id="recent">' + recent.map(function (id) { return '<button type="button" class="chip' + (C.key(id) === C.key(ui.logVid) ? ' on' : '') + '" data-vid="' + esc(id) + '">' + esc(id) + '</button>'; }).join('') + '</div></div>' : '') +
      '<label class="f"><span>Vehicle</span>' + (vs.length > 6 ? '<input type="search" id="lvq" placeholder="Search vehicle ID or model" aria-label="Search vehicles" style="margin-bottom:8px">' : '') +
      '<select id="lv" required data-test="log-vehicle">' + opts('') + '</select></label>' +
      '<label class="f"><span>Odometer (km)</span><input id="lo" class="odo" inputmode="numeric" enterkeyhint="done" placeholder="e.g. 152 400" data-test="log-odo"></label>' +
      '<div class="lastread" id="lastread"></div><div id="odowarn"></div>' +
      '<label class="f"><span>Date</span><input id="ld" type="date" value="' + C.todayISO() + '" data-test="log-date"></label>' +
      '<div class="svc"><div><b>Serviced</b><small id="svchint">Turn on if the vehicle was serviced at this reading</small></div><label class="switch"><input type="checkbox" id="ls" data-test="log-service" aria-label="Serviced"><i></i></label></div>' +
      '<label class="f"><span>Notes</span><input id="ln" placeholder="Optional" maxlength="200" data-test="log-notes"></label>' +
      '<div id="submitErr"></div><button class="btn primary big block" type="submit" data-test="log-save">' + (driver || remote() ? 'Submit Mileage' : 'Save reading') + '</button></form><div id="logResult"></div>';
    var lv = $('#lv'), lo = $('#lo'), ld = $('#ld'), ls = $('#ls'), ln = $('#ln'), lvq = $('#lvq');
    function refresh() {
      ui.logVid = lv.value;
      $$('#recent .chip').forEach(function (c) { c.classList.toggle('on', C.key(c.dataset.vid) === C.key(lv.value)); });
      var v = findV(lv.value, vs), odo = parseKm(lo.value), w = '';
      var last = v && v.currentKm != null ? v : null;
      $('#lastread').innerHTML = !lv.value ? '' : last ? '<span>Last logged: <b data-test="last-odo">' + km(last.currentKm) + '</b> on ' + dAU(last.lastDate) + (last.pending ? ' (pending)' : '') + '</span><span>' + (odo != null && odo >= last.currentKm ? '+' + km(odo - last.currentKm) : '') + '</span>' : '<span>No readings yet for this vehicle</span>';
      if (last && odo != null && odo < last.currentKm) w = '<div class="warn" data-test="odo-warn">Lower than the last reading (' + km(last.currentKm) + '). It\'ll be saved as a backdated entry and won\'t change current km.</div>';
      if (ld.value && ld.value > C.todayISO()) w += '<div class="warn" style="margin-top:8px">This date is in the future.</div>';
      if (last && odo != null && odo - last.currentKm > 5000) w += '<div class="warn" style="margin-top:8px">That\'s ' + km(odo - last.currentKm) + ' more than the last reading. Double-check the number.</div>';
      $('#odowarn').innerHTML = w;
      $('#svchint').textContent = !ls.checked && C.isServiceNote(ln.value) ? 'Notes mention "service", so this already counts as a service' : 'Turn on if the vehicle was serviced at this reading';
    }
    if (lvq) lvq.addEventListener('input', function () {
      lv.innerHTML = opts(lvq.value);
      var real = $$('option', lv).filter(function (o) { return o.value; });
      if (real.length === 1) lv.value = real[0].value;
      refresh();
    });
    lv.addEventListener('change', refresh); lo.addEventListener('input', refresh); ld.addEventListener('input', refresh);
    ln.addEventListener('input', function () { if (C.isServiceNote(ln.value)) ls.checked = true; refresh(); }); ls.addEventListener('change', refresh);
    $$('#recent .chip').forEach(function (c) { c.addEventListener('click', function () { lv.value = c.dataset.vid; refresh(); lo.focus(); }); });
    $('#logForm').addEventListener('submit', function (ev) {
      ev.preventDefault();
      var odo = parseKm(lo.value);
      if (!lv.value) { toast('Choose a vehicle'); lv.focus(); return; }
      if (odo == null) { toast('Enter the odometer reading'); lo.focus(); return; }
      if (!ld.value) { toast('Enter a date'); ld.focus(); return; }
      var v = findV(lv.value, vs), notes = ln.value.trim(), serviced = ls.checked;
      if (serviced && !C.isServiceNote(notes)) notes = notes ? 'Service – ' + notes : 'Service';
      var item = { submissionId: uid(), vehicleId: v.id, odometer: odo, date: ld.value, notes: notes, serviced: serviced, queuedAt: Date.now() };
      var before = v.currentKm;
      touchRecent(v.id);
      if (!remote()) {
        S.log.push({ uid: uid(), date: item.date, vid: v.id, odo: odo, notes: notes }); save();
        var r = dash().filter(function (x) { return C.key(x.id) === C.key(v.id); })[0];
        ui.done = { kind: 'local', id: v.id, odo: odo, nowKm: Math.max(before == null ? -Infinity : before, odo), row: r, driver: driver };
        renderSubmit(el, driver); toast('Saved ' + v.id + ' · ' + km(odo)); return;
      }
      var btn = $('[data-test=log-save]'); btn.disabled = true; btn.textContent = 'Submitting…';
      var queueIt = function () { Q.push(item); saveQ(); ui.done = { kind: 'queued', id: v.id, odo: odo, nowKm: Math.max(before == null ? -Infinity : before, odo), driver: driver }; renderSubmit(el, driver); };
      if (!navigator.onLine) { queueIt(); return; }
      call('submitMileage', item).then(function (j) {
        bumpDriverKm(v.id, odo, j.entry.date);
        ui.done = { kind: 'sent', id: v.id, odo: odo, nowKm: Math.max(before == null ? -Infinity : before, odo), driver: driver, notes: j.entry.notes };
        if (R) loadAdmin().then(function () { if (B.role !== 'driver' && ui.tab !== 'log') render(); }, function () {});
        renderSubmit(el, driver);
      }, function (e) {
        if (retryable(e)) { queueIt(); return; }
        if (e.code === 'DRIVER_CODE') { handleErr(e); return; }
        btn.disabled = false; btn.textContent = 'Submit Mileage';
        $('#submitErr').innerHTML = '<div class="warn" data-test="submit-error">' + esc(e.message) + '</div>';
      });
    });
    refresh();
  }
  function doneCard(d) {
    var title = d.kind === 'queued' ? 'Saved offline — will sync when online' : d.kind === 'sent' ? 'Mileage submitted' : 'Reading saved';
    var icon = d.kind === 'queued' ? '⏳' : '✅';
    var extra = d.row && !d.driver ? '<p class="small" style="margin:8px 0 0"><span class="pill ' + cls(d.row.status) + '">' + label(d.row.status) + '</span> next service at ' + km(d.row.nextServiceDue) + ' (' + (d.row.kmUntilService < 0 ? 'overdue by ' + km(-d.row.kmUntilService) : km(d.row.kmUntilService) + ' to go') + ')</p>' : '';
    return '<div class="card done ' + (d.kind === 'queued' ? 'q' : '') + '" data-test="log-result"><div class="big" aria-hidden="true">' + icon + '</div><h2 data-test="done-title">' + title + '</h2>' +
      '<p data-test="done-text">' + esc(d.id) + ' now at <b>' + km(d.nowKm) + '</b>' + (d.nowKm !== d.odo ? ' (backdated reading ' + km(d.odo) + ' logged)' : '') + '</p>' + extra +
      (d.kind === 'queued' ? '<button class="btn block" data-act="sync" style="margin-top:12px">Sync now</button>' : '') +
      '<button class="btn primary big block" data-act="another" data-test="log-another" style="margin-top:10px">Log another</button></div>';
  }

  /* ---------- history ---------- */
  function renderHist() {
    var el = $('#tab-hist'), h = ui.hist, d = D();
    if (!d.log.length) { el.innerHTML = '<h2>History</h2>' + syncBar() + (d.vehicles.length ? '<div class="card small">No readings yet.</div>' : emptyCard()); return; }
    var allIds = {}; d.log.forEach(function (e) { allIds[e.vid] = 1; }); d.vehicles.forEach(function (v) { allIds[v.id] = 1; });
    var ids = Object.keys(allIds).sort(function (a, b) { return a.localeCompare(b, undefined, { numeric: true }); });
    var prev = {}, delta = {};
    d.log.slice().sort(function (a, b) { return String(a.date).localeCompare(String(b.date)) || a.odo - b.odo; }).forEach(function (e) { var k = C.key(e.vid); if (prev[k] != null) delta[e.uid] = e.odo - prev[k]; prev[k] = e.odo; });
    var q = h.q.trim().toLowerCase();
    var list = d.log.filter(function (e) {
      return (!h.vid || C.key(e.vid) === C.key(h.vid)) && (!h.from || e.date >= h.from) && (!h.to || e.date <= h.to) &&
        (!q || (e.vid + ' ' + (e.notes || '') + ' ' + e.odo).toLowerCase().indexOf(q) >= 0);
    }).sort(function (a, b) { return String(b.date).localeCompare(String(a.date)) || b.odo - a.odo; });
    var html = '<h2>History</h2>' + syncBar() + '<div class="card stack"><select id="hv" aria-label="Vehicle" data-test="hist-vehicle"><option value="">All vehicles</option>' +
      ids.map(function (id) { return '<option value="' + esc(id) + '"' + (C.key(id) === C.key(h.vid) ? ' selected' : '') + '>' + esc(id) + '</option>'; }).join('') + '</select>' +
      '<div class="row2"><label class="f"><span>From</span><input type="date" id="hf" value="' + esc(h.from) + '"></label><label class="f"><span>To</span><input type="date" id="ht" value="' + esc(h.to) + '"></label></div>' +
      '<input type="search" id="hq" placeholder="Search notes, km…" value="' + esc(h.q) + '" aria-label="Search history"></div>' +
      '<p class="small" style="margin:10px 4px" data-test="hist-count">' + list.length + ' of ' + d.log.length + ' readings' + (h.vid || h.from || h.to || h.q ? ' · <a href="#" id="hclear">Clear filters</a>' : '') + '</p>';
    var day = null, open = false, shown = list.slice(0, 400);
    shown.forEach(function (e) {
      if (e.date !== day) { if (open) html += '</div>'; day = e.date; html += '<div class="day">' + esc(dLong(e.date)) + '</div><div class="card list">'; open = true; }
      var dl = delta[e.uid];
      html += '<button class="li" data-uid="' + esc(e.uid) + '" data-test="hist-item"><span class="a">' + esc(e.vid) + (C.isServiceNote(e.notes) ? '<span class="tag">SERVICE</span>' : '') + '</span>' +
        '<span class="b">' + km(e.odo) + '</span><span class="c">' + esc(e.notes || '') + '</span><span class="d">' + (dl == null ? 'first reading' : (dl >= 0 ? '+' : '') + n0(dl) + ' km') + '</span></button>';
    });
    if (open) html += '</div>';
    if (list.length > shown.length) html += '<p class="hint">Showing the latest 400. Narrow the filters to see older readings.</p>';
    el.innerHTML = html;
    var upd = function () { h.vid = $('#hv').value; h.from = $('#hf').value; h.to = $('#ht').value; h.q = $('#hq').value; };
    $('#hv').addEventListener('change', function () { upd(); renderHist(); });
    $('#hf').addEventListener('change', function () { upd(); renderHist(); });
    $('#ht').addEventListener('change', function () { upd(); renderHist(); });
    $('#hq').addEventListener('input', function () { upd(); renderHist(); var i = $('#hq'); i.focus(); i.setSelectionRange(i.value.length, i.value.length); });
    var hc = $('#hclear'); if (hc) hc.addEventListener('click', function (ev) { ev.preventDefault(); ui.hist = { vid: '', from: '', to: '', q: '' }; renderHist(); });
    $$('.li', el).forEach(function (b) { b.addEventListener('click', function () { editEntry(b.dataset.uid); }); });
  }
  function vehicleOptions(sel) {
    var ids = D().vehicles.map(function (v) { return v.id; });
    if (sel && !findV(sel)) ids.push(sel);
    ids.sort(function (a, b) { return String(a).localeCompare(String(b), undefined, { numeric: true }); });
    return ids.map(function (id) { var v = findV(id); return '<option value="' + esc(id) + '"' + (C.key(id) === C.key(sel) ? ' selected' : '') + '>' + esc(id) + (v && v.make ? ' – ' + esc(v.make) : '') + '</option>'; }).join('');
  }
  function syncing(p, okMsg) {
    toast('Saving to Google Sheet…');
    return p.then(function () { return loadAdmin(); }).then(function () { toast(okMsg); render(); }, function (e) { handleErr(e); });
  }
  function editEntry(id) {
    var e = D().log.filter(function (x) { return x.uid === id; })[0]; if (!e) return;
    openModal('<h2>Edit reading</h2><div class="stack">' +
      '<label class="f"><span>Vehicle</span><select name="vid">' + vehicleOptions(e.vid) + '</select></label>' +
      '<label class="f"><span>Odometer (km)</span><input name="odo" class="odo" inputmode="numeric" value="' + esc(e.odo) + '" data-test="edit-odo"></label>' +
      '<label class="f"><span>Date</span><input name="date" type="date" value="' + esc(e.date) + '"></label>' +
      '<label class="f"><span>Notes</span><input name="notes" maxlength="200" value="' + esc(e.notes || '') + '" data-test="edit-notes"></label>' +
      '<p class="hint">Notes containing "service" mark this reading as a service.' + (remote() ? ' Changes are saved to the Google Sheet.' : '') + '</p>' +
      '<div class="btns"><button class="btn" value="cancel">Cancel</button><button class="btn primary" value="save" data-test="edit-save">Save</button></div>' +
      '<button class="btn danger block" value="delete" data-test="edit-delete">Delete reading</button></div>', function (v) {
      var expect = { date: e.date, vid: e.vid, odo: e.odo };
      if (v === 'delete') {
        if (!confirm('Delete this reading?')) return false;
        if (remote()) { syncing(call('deleteLogEntry', { row: e.row, expect: expect }), 'Reading deleted'); return; }
        S.log = S.log.filter(function (x) { return x.uid !== id; }); save(); toast('Reading deleted'); setTimeout(render); return;
      }
      var f = mform.elements, odo = parseKm(f.odo.value);
      if (odo == null) { toast('Enter the odometer reading'); return false; }
      if (remote()) { if (!f.date.value) { toast('Enter a date'); return false; } syncing(call('updateLogEntry', { row: e.row, expect: expect, entry: { date: f.date.value, vehicleId: f.vid.value, odometer: odo, notes: f.notes.value.trim() } }), 'Reading updated'); return; }
      e.vid = f.vid.value; e.odo = odo; e.date = f.date.value || ''; e.notes = f.notes.value.trim(); save(); toast('Reading updated'); setTimeout(render);
    });
  }

  /* ---------- fleet & setup ---------- */
  function driverLink() { return location.origin + location.pathname + '#driver&api=' + encodeURIComponent(B.api); }
  function backendCard() {
    var steps = '<ol class="steps"><li>In Google Drive, open your fleet workbook with <b>Google Sheets</b> and choose <b>File › Save as Google Sheets</b>.</li>' +
      '<li>In that sheet open <b>Extensions › Apps Script</b>, delete the sample code and paste <b>Code.gs</b> (button below). Change <code>ADMIN_PIN</code> (and optionally <code>DRIVER_CODE</code>), then Save.</li>' +
      '<li><b>Deploy › New deployment</b> › type <b>Web app</b> › Execute as <b>Me</b> › Who has access <b>Anyone</b> › Deploy, then authorise with your Google account.</li>' +
      '<li>Copy the <b>Web app URL</b> (ends in <code>/exec</code>), paste it here and tap <b>Connect</b>, then unlock with your PIN.</li>' +
      '<li>Share the <b>Driver link</b> or QR code. Drivers tap it and start submitting, with no setup. (After editing Code.gs, use Manage deployments › Edit › New version to keep the same URL.)</li></ol>';
    var codeBtns = '<div class="btns"><button class="btn" data-act="copycode" data-test="copy-code">Copy Apps Script (Code.gs)</button><button class="btn" data-act="viewcode">View code</button></div>';
    if (!remote()) return '<h3>Google Sheets backend</h3><div class="card stack" data-test="backend-card"><div><span class="pill amber">Local only</span> <span class="small">Data stays on this phone.</span></div>' +
      '<label class="f"><span>Apps Script web app URL</span><input id="apiUrl" type="url" inputmode="url" placeholder="https://script.google.com/macros/s/…/exec" data-test="api-url"></label>' +
      '<div class="btns"><button class="btn" data-act="testapi" data-test="test-api">Test connection</button><button class="btn primary" data-act="connect" data-test="connect-api">Connect</button></div><div id="pingResult"></div>' +
      '<details class="guide" open><summary><b>Set up in 5 steps</b></summary>' + steps + '</details>' + codeBtns + '</div>';
    var link = driverLink();
    return '<h3>Google Sheets backend</h3><div class="card stack" data-test="backend-card"><div><span class="pill green">Connected</span> <span class="small">' + esc((B.info && B.info.sheetName) || 'Google Sheet') + (B.info && B.info.requiresDriverCode ? ' · driver code on' : '') + '</span></div>' +
      '<p class="small url" style="margin:0">' + esc(B.api) + '</p><div class="btns"><button class="btn" data-act="testapi" data-test="test-api">Test connection</button><button class="btn danger" data-act="disconnect" data-test="disconnect">Disconnect</button></div><div id="pingResult"></div>' +
      '<h4>Driver link</h4><p class="small" style="margin:0">Drivers open this on their phone and go straight to <b>Submit mileage</b>. Your admin PIN is never in the link.</p>' +
      '<input id="drvLink" readonly value="' + esc(link) + '" data-test="driver-link" aria-label="Driver link">' +
      '<div class="btns"><button class="btn primary" data-act="copylink" data-test="copy-link">Copy link</button><button class="btn" data-act="sharelink">Share…</button></div>' +
      '<div class="qrbox" id="qrPrint"><canvas id="qr" width="10" height="10" data-test="qr" aria-label="QR code for the driver link"></canvas><div class="qrcap"><b>Scan to submit mileage</b><span>Fleet Mileage driver link</span></div></div>' +
      '<div class="btns"><button class="btn" data-act="qrpng" data-test="qr-png">Save QR image</button><button class="btn" data-act="print">Print QR</button></div>' +
      '<details class="guide"><summary><b>Setup steps</b></summary>' + steps + '</details>' + codeBtns + '</div>';
  }
  function drawQR(canvas, text) {
    var qr = window.qrcode(0, 'M'); qr.addData(text); qr.make();
    var n = qr.getModuleCount(), margin = 4, scale = Math.max(2, Math.floor(640 / (n + margin * 2))), size = (n + margin * 2) * scale;
    canvas.width = size; canvas.height = size;
    var x = canvas.getContext('2d'); x.fillStyle = '#ffffff'; x.fillRect(0, 0, size, size); x.fillStyle = '#000000';
    for (var r = 0; r < n; r++) for (var c = 0; c < n; c++) if (qr.isDark(r, c)) x.fillRect((c + margin) * scale, (r + margin) * scale, scale, scale);
    canvas.dataset.modules = n;
  }
  function renderFleet() {
    var el = $('#tab-fleet'), th = S.prefs.theme || 'auto', locked = adminLocked();
    var vs = D().vehicles.slice().sort(function (a, b) { return String(a.id).localeCompare(String(b.id), undefined, { numeric: true }); });
    var vehicles = locked ? '<h3>Vehicles</h3><div class="card small">Unlock admin on the Dashboard to manage vehicles. <button class="btn small" data-act="godash">Unlock</button></div>' :
      '<div style="display:flex;justify-content:space-between;align-items:center"><h3 style="margin:18px 2px 8px">Vehicles (' + vs.length + ')</h3><button class="btn primary" data-act="addveh" data-test="add-vehicle">＋ Add vehicle</button></div>' +
      '<div class="card list">' + (vs.length ? vs.map(function (v) {
        return '<div class="vrow" data-test="fleet-row"><div><b>' + esc(v.id) + '</b> <span class="m">' + esc(v.make || '') + '</span><div class="m">Service every ' + km(v.interval) + ' · EOL ' + km(v.eol) + ' · start ' + km(v.start) + '</div></div><button class="btn" data-act="editveh" data-id="' + esc(v.id) + '">Edit</button></div>';
      }).join('') : '<div class="vrow small">No vehicles yet.</div>') + '</div>';
    var io = '<h3>Import &amp; export</h3><div class="card stack">' +
      (remote() ? '<p class="small" style="margin:0">Connected to Google Sheets: export works from the live sheet data. To bring in an existing workbook, open it in Google Sheets (step 1 of the setup).</p>'
        : '<button class="btn primary block" data-act="import" data-test="import-xlsx">Import Excel workbook (.xlsx)</button>') +
      (locked ? '' : '<div class="btns"><button class="btn" data-act="exportx" data-test="export-xlsx">Export .xlsx</button><button class="btn" data-act="exportcsv" data-test="export-csv">Export log CSV</button></div>') +
      (remote() ? '' : '<div class="btns"><button class="btn" data-act="backup" data-test="backup">Backup (JSON)</button><button class="btn" data-act="restore" data-test="restore">Restore backup</button></div>') +
      '<p class="hint">Export writes Dashboard (live formulas), Settings and Log sheets in the same layout as the original workbook.</p></div>';
    el.innerHTML = '<h2>Fleet &amp; Setup</h2>' + backendCard() + vehicles + io +
      '<h3>Appearance</h3><div class="seg" role="group" aria-label="Theme"><button data-theme="auto" class="' + (th === 'auto' ? 'on' : '') + '">Auto</button><button data-theme="light" class="' + (th === 'light' ? 'on' : '') + '">Light</button><button data-theme="dark" class="' + (th === 'dark' ? 'on' : '') + '">Dark</button></div>' +
      '<h3>Privacy</h3><div class="card"><p class="small" style="margin:0 0 10px">' + (remote() ? 'Readings go only to your own Google Sheet through your Apps Script web app. The admin PIN is kept for this session only.' :
        'Everything you enter or import stays in this browser on this device. Nothing is uploaded. Clearing site data or uninstalling removes it, so export a backup now and then.') + '</p>' +
      (remote() ? '' : '<div class="btns"><button class="btn" data-act="demo" data-test="load-demo">Load demo fleet</button><button class="btn danger" data-act="erase" data-test="erase">Erase all data</button></div>') + '</div>' +
      '<p class="hint" style="text-align:center;margin:16px 0">Fleet Mileage · works offline</p>';
    $$('.seg button', el).forEach(function (b) { b.addEventListener('click', function () { S.prefs.theme = b.dataset.theme; save(); applyTheme(); renderFleet(); }); });
    var q = $('#qr'); if (q && remote()) { try { drawQR(q, driverLink()); } catch (e) { q.replaceWith(document.createTextNode('QR unavailable: ' + e.message)); } }
  }
  function vehicleForm(v) {
    var isNew = !v; v = v || { id: '', make: '', interval: C.DEFAULT_INTERVAL, eol: C.DEFAULT_EOL, start: 0, notes: '' };
    var oldId = v.id, nLogs = isNew ? 0 : D().log.filter(function (e) { return C.key(e.vid) === C.key(oldId); }).length;
    var val = function (x) { return x == null ? '' : esc(x); };
    openModal('<h2>' + (isNew ? 'Add vehicle' : 'Edit ' + esc(v.id)) + '</h2><div class="stack">' +
      '<label class="f"><span>Vehicle ID</span><input name="id" value="' + val(v.id) + '" required autocapitalize="characters" ' + (isNew ? 'autofocus ' : '') + 'data-test="veh-id"></label>' +
      '<label class="f"><span>Make/Model</span><input name="make" value="' + val(v.make) + '" data-test="veh-make"></label>' +
      '<div class="row2"><label class="f"><span>Service interval (km)</span><input name="interval" inputmode="numeric" value="' + val(v.interval) + '" data-test="veh-interval"></label>' +
      '<label class="f"><span>End-of-life target (km)</span><input name="eol" inputmode="numeric" value="' + val(v.eol) + '" data-test="veh-eol"></label></div>' +
      '<label class="f"><span>Starting odometer (km)</span><input name="start" inputmode="numeric" value="' + val(v.start) + '" data-test="veh-start"></label>' +
      '<label class="f"><span>Notes</span><input name="notes" value="' + val(v.notes) + '"></label>' +
      '<div class="btns"><button class="btn" value="cancel">Cancel</button><button class="btn primary" value="save" data-test="veh-save">Save</button></div>' +
      (isNew ? '' : '<button class="btn danger block" value="delete" data-test="veh-delete">Remove vehicle</button>') + '</div>', function (act) {
      var f = mform.elements;
      if (act === 'delete') {
        setTimeout(function () {
          choose('Remove ' + oldId + '?', nLogs ? 'It has ' + nLogs + ' log reading' + (nLogs > 1 ? 's' : '') + '.' : 'It has no log readings.',
            nLogs ? [{ value: 'keep', label: 'Remove vehicle, keep its readings' }, { value: 'all', label: 'Remove vehicle and its ' + nLogs + ' readings', cls: 'danger' }] : [{ value: 'keep', label: 'Remove vehicle', cls: 'danger' }]).then(function (c) {
            if (c === 'cancel') return;
            if (remote()) { syncing(call('deleteVehicle', { id: oldId, deleteLogs: c === 'all' }), oldId + ' removed'); return; }
            S.vehicles = S.vehicles.filter(function (x) { return C.key(x.id) !== C.key(oldId); });
            if (c === 'all') S.log = S.log.filter(function (e) { return C.key(e.vid) !== C.key(oldId); });
            save(); toast(oldId + ' removed'); render();
          });
        }, 50);
        return;
      }
      var id = f.id.value.trim();
      if (!id) { toast('Vehicle ID is required'); return false; }
      var clash = findV(id); if (clash && (isNew || C.key(id) !== C.key(oldId))) { toast(id + ' already exists'); return false; }
      var nums = {}, bad = false;
      ['interval', 'eol', 'start'].forEach(function (k) { var x = f[k].value.trim(); nums[k] = x === '' ? null : parseKm(x); if (x !== '' && nums[k] == null) bad = true; });
      if (bad) { toast('Kilometre fields must be numbers'); return false; }
      var rec = { id: id, make: f.make.value.trim(), interval: nums.interval, eol: nums.eol, start: nums.start, notes: f.notes.value.trim() };
      if (remote()) {
        syncing(call('saveVehicle', { originalId: isNew ? '' : oldId, renameLogs: true, vehicle: { id: rec.id, makeModel: rec.make, serviceInterval: rec.interval, eolTarget: rec.eol, startOdometer: rec.start, notes: rec.notes } }), isNew ? id + ' added' : id + ' saved');
        return;
      }
      if (isNew) S.vehicles.push(rec);
      else {
        var i = S.vehicles.indexOf(findV(oldId)); S.vehicles[i] = rec;
        if (id !== oldId) { S.log.forEach(function (e) { if (C.key(e.vid) === C.key(oldId)) e.vid = id; }); S.prefs.recent = S.prefs.recent.map(function (x) { return C.key(x) === C.key(oldId) ? id : x; }); }
      }
      save(); toast(isNew ? id + ' added' : id + ' saved'); setTimeout(render);
    });
  }

  /* ---------- import / export (local) ---------- */
  function download(name, data, type) {
    var blob = data instanceof Blob ? data : new Blob([data], { type: type });
    var url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }
  function copyText(t) {
    if (navigator.clipboard && window.isSecureContext) return navigator.clipboard.writeText(t).catch(function () { return legacyCopy(t); });
    return Promise.resolve(legacyCopy(t));
  }
  function legacyCopy(t) { var a = document.createElement('textarea'); a.value = t; a.setAttribute('readonly', ''); a.style.position = 'fixed'; a.style.opacity = '0'; document.body.appendChild(a); a.select(); try { document.execCommand('copy'); } catch (e) {} a.remove(); }
  function mergeIn(data, mode) {
    if (mode === 'replace') { S.vehicles = data.vehicles; S.log = data.log; S.prefs.recent = []; }
    else {
      data.vehicles.forEach(function (v) { var ex = findV(v.id, S.vehicles); if (ex) Object.assign(ex, v); else S.vehicles.push(v); });
      var seen = {}; S.log.forEach(function (e) { seen[[e.date, C.key(e.vid), e.odo, e.notes || ''].join('|')] = 1; });
      data.log.forEach(function (e) { var k = [e.date, C.key(e.vid), e.odo, e.notes || ''].join('|'); if (!seen[k]) { seen[k] = 1; S.log.push(e); } });
    }
    ensureUids(); save();
  }
  function askMode() {
    if (!S.vehicles.length && !S.log.length) return Promise.resolve('replace');
    return choose('You already have data', 'Replace everything on this phone with the file, or merge the file in (duplicate readings are skipped)?',
      [{ value: 'merge', label: 'Merge into existing data' }, { value: 'replace', label: 'Replace all data', cls: 'danger' }]);
  }
  $('#fileXlsx').addEventListener('change', function (ev) {
    var file = ev.target.files[0]; ev.target.value = ''; if (!file) return;
    file.arrayBuffer().then(function (buf) {
      var res;
      try { res = IO.importWorkbook(XLSX, new Uint8Array(buf)); } catch (e) { alertBox('Import failed', esc(e.message || String(e))); return; }
      askMode().then(function (mode) {
        if (mode === 'cancel') return;
        mergeIn(res, mode);
        toast('Imported ' + res.vehicles.length + ' vehicles and ' + res.log.length + ' readings');
        go('dash');
        if (res.warnings.length) alertBox('Imported with notes', '<ul>' + res.warnings.slice(0, 8).map(function (w) { return '<li>' + esc(w) + '</li>'; }).join('') + '</ul>' + (res.warnings.length > 8 ? '<p>…and ' + (res.warnings.length - 8) + ' more.</p>' : ''));
      });
    });
  });
  $('#fileJson').addEventListener('change', function (ev) {
    var file = ev.target.files[0]; ev.target.value = ''; if (!file) return;
    file.text().then(function (t) {
      var data; try { data = IO.parseBackup(t); } catch (e) { alertBox('Restore failed', esc(e.message || 'Unreadable file')); return; }
      askMode().then(function (mode) { if (mode === 'cancel') return; mergeIn(data, mode); toast('Backup restored'); go('dash'); });
    });
  });
  function demoFleet() {
    var t = C.toSerial(C.todayISO());
    var specs = [
      ['DEMO-01', 'Demo Ute', 10000, 400000, 42000, 110, 3], ['DEMO-02', 'Demo Wagon', 15000, 350000, 18000, 85, 6],
      ['DEMO-03', 'Demo Van', 5000, 300000, 96000, 60, 2], ['DEMO-04', 'Demo Hatch', 12000, 300000, 7000, 40, 9],
      ['DEMO-05', 'Demo 4WD', 10000, 500000, 150000, 70, 8], ['DEMO-06', 'Demo People Mover', 15000, 450000, 61000, 95, 10]];
    var vehicles = [], log = [];
    specs.forEach(function (s, k) {
      vehicles.push({ id: s[0], make: s[1], interval: s[2], eol: s[3], start: s[4], notes: 'Demo vehicle' });
      var odo = s[4];
      for (var i = 0; i <= 15; i++) {
        if (i > 0) odo += Math.round(s[5] * 7 * (1 + (((i * 37 + k * 11) % 9) - 4) / 50));
        log.push({ uid: uid(), date: C.fromSerial(t - (15 - i) * 7 - k), vid: s[0], odo: odo, notes: i === s[6] ? 'Service' : (i === 0 ? 'Opening reading' : '') });
      }
    });
    return { vehicles: vehicles, log: log };
  }

  /* ---------- actions ---------- */
  function apiInput() { var i = $('#apiUrl'); return i ? i.value.trim() : B.api; }
  function showPing(html) { var p = $('#pingResult'); if (p) p.innerHTML = html; }
  document.addEventListener('click', function (ev) {
    var b = ev.target.closest('[data-act]'); if (!b) return;
    var a = b.dataset.act;
    if (a === 'import') $('#fileXlsx').click();
    else if (a === 'restore') $('#fileJson').click();
    else if (a === 'demo') askMode().then(function (mode) { if (mode === 'cancel') return; mergeIn(demoFleet(), mode); toast('Demo fleet loaded (fictional vehicles)'); go('dash'); });
    else if (a === 'addveh') vehicleForm(null);
    else if (a === 'editveh') vehicleForm(findV(b.dataset.id));
    else if (a === 'logfor') { ui.logVid = b.dataset.id; go('log'); }
    else if (a === 'histfor') { ui.hist = { vid: b.dataset.id, from: '', to: '', q: '' }; go('hist'); }
    else if (a === 'another') { ui.done = null; render(); var o = $('#lo'); if (o) o.focus(); }
    else if (a === 'sync') flushQueue(true);
    else if (a === 'dropfailed') { Q = Q.filter(function (x) { return !x.error; }); saveQ(); render(); }
    else if (a === 'refresh') refreshAdmin();
    else if (a === 'reloadveh') boot();
    else if (a === 'gosetup') go('fleet');
    else if (a === 'godash') go('dash');
    else if (a === 'toadmin') { B.role = 'admin'; saveB(); ui.tab = 'dash'; ui.done = null; render(); if (remote() && pin()) refreshAdmin(); }
    else if (a === 'todriver') { B.role = 'driver'; saveB(); ui.done = null; render(); if (remote()) refreshDriverVehicles().then(render, function () {}); }
    else if (a === 'lock') { setPin(''); R = null; B.role = 'driver'; saveB(); ui.done = null; toast('Admin locked'); render(); }
    else if (a === 'testapi' || a === 'connect') {
      var url = apiInput();
      if (!validApi(url)) { showPing('<div class="warn">Paste the Apps Script web app URL. It looks like https://script.google.com/macros/s/…/exec</div>'); return; }
      showPing('<div class="small">Testing…</div>');
      ping(url).then(function (j) {
        showPing('<div class="ok" data-test="ping-ok">Connected to “' + esc(j.sheetName) + '”' + (j.requiresDriverCode ? ' · driver code required' : '') + (j.hasAdminPin ? '' : ' · ⚠ no admin PIN set in Code.gs') + '</div>');
        if (a === 'connect') {
          B.api = url; B.info = { requiresDriverCode: j.requiresDriverCode, hasAdminPin: j.hasAdminPin, sheetName: j.sheetName }; R = null; setPin(''); saveB();
          toast('Google Sheet connected'); ui.tab = 'dash'; render();
          if (!j.hasAdminPin) refreshAdmin();
        }
      }, function (e) { showPing('<div class="warn" data-test="ping-fail">' + esc(e.message) + '</div>'); });
    } else if (a === 'disconnect') {
      choose('Disconnect the Google Sheet?', 'This phone goes back to local-only mode. The sheet itself is not changed.' + (Q.length ? ' <b>' + Q.length + ' unsent reading(s) will be discarded.</b>' : ''), [{ value: 'yes', label: 'Disconnect', cls: 'danger' }]).then(function (c) {
        if (c !== 'yes') return; B.api = ''; B.info = null; R = null; setPin(''); Q = []; saveQ(); DV = { vehicles: [], at: 0 }; writeJSON(VKEY, DV); saveB(); toast('Disconnected'); render();
      });
    }
    else if (a === 'copylink') copyText(driverLink()).then(function () { toast('Driver link copied'); });
    else if (a === 'sharelink') { if (navigator.share) navigator.share({ title: 'Fleet Mileage – submit mileage', url: driverLink() }).catch(function () {}); else copyText(driverLink()).then(function () { toast('Driver link copied'); }); }
    else if (a === 'copycode') copyText(CODE_GS).then(function () { toast('Code.gs copied – paste it into Apps Script'); });
    else if (a === 'viewcode') openModal('<h2>Code.gs</h2><pre class="code" data-test="code-view">' + esc(CODE_GS) + '</pre><div class="btns"><button class="btn" value="ok">Close</button><button class="btn primary" type="button" data-act="copycode">Copy</button></div>');
    else if (a === 'qrpng') { var cv = $('#qr'); if (cv) cv.toBlob(function (bl) { download('fleet-mileage-driver-qr.png', bl); }); }
    else if (a === 'print') window.print();
    else if (a === 'exportx') {
      if (!D().vehicles.length) { toast('Nothing to export yet'); return; }
      download('fleet-mileage-' + C.todayISO() + '.xlsx', new Blob([IO.exportWorkbook(XLSX, D(), C.toSerial(C.todayISO()))], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      toast('Excel workbook exported');
    } else if (a === 'exportcsv') { if (!D().log.length) { toast('No readings to export'); return; } download('fleet-mileage-log-' + C.todayISO() + '.csv', IO.logCSV(D().log), 'text/csv'); toast('Log CSV exported'); }
    else if (a === 'backup') { download('fleet-mileage-backup-' + C.todayISO() + '.json', IO.backupJSON(S), 'application/json'); toast('Backup saved'); }
    else if (a === 'erase') {
      choose('Erase all data?', 'This deletes every vehicle and reading stored on this device. Export a backup first if you might need it.', [{ value: 'erase', label: 'Erase everything', cls: 'danger' }]).then(function (c) {
        if (c !== 'erase') return; var th = S.prefs.theme; S = blank(); S.prefs.theme = th; save(); toast('All data erased'); go('dash');
      });
    }
  });

  /* ---------- theme ---------- */
  function applyTheme() { var t = S.prefs.theme || 'auto'; if (t === 'auto') document.documentElement.removeAttribute('data-theme'); else document.documentElement.setAttribute('data-theme', t); }
  $('#themeBtn').addEventListener('click', function () {
    var dark = matchMedia('(prefers-color-scheme: dark)').matches, cur = S.prefs.theme || 'auto';
    var isDark = cur === 'dark' || (cur === 'auto' && dark);
    S.prefs.theme = isDark ? 'light' : 'dark'; save(); applyTheme(); if (ui.tab === 'fleet' && B.role !== 'driver') renderFleet();
  });
  window.addEventListener('storage', function (e) { if (e.key === KEY) { S = load(); render(); } });
  window.addEventListener('online', function () { flushQueue(); if (B.role === 'driver') { refreshDriverVehicles().then(render, function () {}); } render(); });
  window.addEventListener('offline', function () { render(); });
  document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'visible' && Q.length && navigator.onLine) flushQueue(); });

  /* ---------- boot ---------- */
  function boot() {
    render();
    if (!remote()) return;
    ping().then(function (j) {
      B.info = { requiresDriverCode: j.requiresDriverCode, hasAdminPin: j.hasAdminPin, sheetName: j.sheetName }; saveB();
      if (j.requiresDriverCode && !B.driverCode) return askDriverCode().then(boot);
      return Promise.all([
        refreshDriverVehicles().catch(function (e) { if (e.code === 'DRIVER_CODE') throw e; }),
        B.role !== 'driver' && (pin() || !j.hasAdminPin) ? loadAdmin().catch(function (e) { handleErr(e, true); }) : null
      ]).then(function () { render(); return flushQueue(); });
    }).catch(function (e) { if (e && e.code === 'DRIVER_CODE') handleErr(e); else render(); });
  }
  ensureUids(); applyTheme(); boot();
  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function () {}); });
  window.__fleet = { state: function () { return S; }, queue: function () { return Q; }, backend: function () { return B; }, admin: function () { return R; } };
})();
