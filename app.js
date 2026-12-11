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

/* Fleet Mileage – UI. All data stays in this browser (localStorage). No network calls. */
(function () {
  'use strict';
  var C = window.FleetCore, IO = window.FleetIO;
  var KEY = 'fleetMileage.v1';
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }
  var nf0 = new Intl.NumberFormat('en-AU', { maximumFractionDigits: 0 }), nf1 = new Intl.NumberFormat('en-AU', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  function km(n) { return n === '' || n == null || typeof n !== 'number' ? '—' : nf0.format(n) + ' km'; }
  function n0(n) { return n === '' || n == null || typeof n !== 'number' ? '—' : nf0.format(n); }
  function n1(n) { return n === '' || n == null || typeof n !== 'number' ? '—' : nf1.format(n); }
  function dAU(iso) { if (!iso) return 'No date'; var p = iso.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
  function dLong(iso) { if (!iso) return 'No date'; var p = iso.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]).toLocaleDateString('en-AU', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' }); }
  function serialAU(s) { return typeof s === 'number' ? dAU(C.fromSerial(s)) : '—'; }
  function parseKm(v) { var s = String(v == null ? '' : v).replace(/[^\d.]/g, ''); if (s === '') return null; var n = Number(s); return isFinite(n) ? n : null; }
  function cls(st) { return st === 'OVERDUE!' ? 'red' : st === 'Due Soon' ? 'amber' : 'green'; }
  function label(st) { return st === 'OVERDUE!' ? 'OVERDUE' : st; }

  /* ---------- state ---------- */
  var S = load();
  var ui = { tab: 'dash', filter: 'all', q: '', sort: 'service', open: {}, logVid: '', hist: { vid: '', from: '', to: '', q: '' } };
  function blank() { return { vehicles: [], log: [], prefs: { theme: 'auto', recent: [] } }; }
  function load() {
    try { var o = JSON.parse(localStorage.getItem(KEY)); if (o && Array.isArray(o.vehicles) && Array.isArray(o.log)) { o.prefs = o.prefs || { theme: 'auto', recent: [] }; o.prefs.recent = o.prefs.recent || []; return o; } } catch (e) {}
    return blank();
  }
  function save() {
    try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { toast('Could not save – storage is full or blocked'); }
    if (S.log.length && navigator.storage && navigator.storage.persist && !save.asked) { save.asked = true; navigator.storage.persist().catch(function () {}); }
  }
  function findV(id) { var k = C.key(id); for (var i = 0; i < S.vehicles.length; i++) if (C.key(S.vehicles[i].id) === k) return S.vehicles[i]; return null; }
  function dash() { return C.computeDashboard(S.vehicles, S.log, C.toSerial(C.todayISO())); }
  function rowFor(id) { var k = C.key(id); return dash().filter(function (r) { return C.key(r.id) === k; })[0]; }
  function touchRecent(id) { var r = S.prefs.recent.filter(function (x) { return C.key(x) !== C.key(id); }); r.unshift(id); S.prefs.recent = r.slice(0, 6); }
  function ensureUids() { S.log.forEach(function (e) { if (!e.uid) e.uid = uid(); }); }

  /* ---------- toast & modal ---------- */
  var tt;
  function toast(msg) { var t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(tt); tt = setTimeout(function () { t.classList.remove('show'); }, 2600); }
  var modal = $('#modal'), mform = $('#modalForm');
  function openModal(html, onSubmit) {
    mform.innerHTML = html;
    mform.onsubmit = function (ev) { var v = ev.submitter && ev.submitter.value; if (v === 'cancel') return; if (onSubmit && onSubmit(v, ev) === false) ev.preventDefault(); };
    if (typeof modal.showModal === 'function') modal.showModal(); else modal.setAttribute('open', '');
    var f = mform.querySelector('[autofocus]'); if (f) setTimeout(function () { f.focus(); }, 30);
  }
  function closeModal() { if (modal.open) modal.close(); }
  function choose(title, msg, options) {
    return new Promise(function (res) {
      openModal('<h2>' + esc(title) + '</h2><p class="small">' + msg + '</p><div class="stack">' +
        options.map(function (o) { return '<button class="btn block ' + (o.cls || '') + '" value="' + esc(o.value) + '">' + esc(o.label) + '</button>'; }).join('') +
        '<button class="btn block" value="cancel" data-test="choose-cancel">Cancel</button></div>', function (v) { res(v); });
      modal.addEventListener('close', function h() { modal.removeEventListener('close', h); res(modal.returnValue || 'cancel'); });
    });
  }

  /* ---------- tabs ---------- */
  function go(tab) {
    ui.tab = tab;
    $$('.tabbar button').forEach(function (b) { b.classList.toggle('on', b.dataset.tab === tab); });
    $$('.tab').forEach(function (s) { s.hidden = s.id !== 'tab-' + tab; });
    render(); window.scrollTo(0, 0);
  }
  $$('.tabbar button').forEach(function (b) { b.addEventListener('click', function () { go(b.dataset.tab); }); });

  function render() {
    $('#subtitle').textContent = S.vehicles.length ? S.vehicles.length + ' vehicle' + (S.vehicles.length === 1 ? '' : 's') + ' · ' + S.log.length + ' reading' + (S.log.length === 1 ? '' : 's') : 'Odometer log & service tracker';
    if (ui.tab === 'dash') renderDash(); else if (ui.tab === 'log') renderLog(); else if (ui.tab === 'hist') renderHist(); else renderFleet();
  }

  /* ---------- empty state ---------- */
  function emptyCard() {
    return '<div class="card empty" data-test="empty"><div class="big" aria-hidden="true">🚙</div><h2>Start your fleet log</h2>' +
      '<p>Load your existing Excel workbook. It\'s read on this phone and never uploaded anywhere.</p><div class="stack">' +
      '<button class="btn primary big block" data-act="import" data-test="import-xlsx">Import your Excel workbook (.xlsx)</button>' +
      '<button class="btn block" data-act="demo" data-test="load-demo">Load demo fleet</button>' +
      '<button class="btn block" data-act="addveh">Add a vehicle manually</button></div></div>';
  }

  /* ---------- dashboard ---------- */
  function renderDash() {
    var el = $('#tab-dash');
    if (!S.vehicles.length) { el.innerHTML = emptyCard(); return; }
    var rows = dash(), sm = C.summary(rows);
    var q = ui.q.trim().toLowerCase();
    var list = rows.filter(function (r) { return (ui.filter === 'all' || r.status === ui.filter) && (!q || (String(r.id) + ' ' + r.make).toLowerCase().indexOf(q) >= 0); });
    var rank = { 'OVERDUE!': 0, 'Due Soon': 1, 'On Schedule': 2 };
    list.sort(function (a, b) {
      if (ui.sort === 'id') return String(a.id).localeCompare(String(b.id), undefined, { numeric: true });
      if (ui.sort === 'eol') return a.kmUntilEol - b.kmUntilEol;
      if (ui.sort === 'km') return b.currentKm - a.currentKm;
      return (rank[a.status] - rank[b.status]) || (a.kmUntilService - b.kmUntilService);
    });
    var known = {}; S.vehicles.forEach(function (v) { known[C.key(v.id)] = 1; });
    var orphans = {}; S.log.forEach(function (e) { if (!known[C.key(e.vid)]) orphans[e.vid] = (orphans[e.vid] || 0) + 1; });
    var orphanIds = Object.keys(orphans);
    var kpi = function (f, n, t, c, test) { return '<button class="kpi ' + c + '" data-filter="' + f + '" aria-pressed="' + (ui.filter === f) + '" data-test="' + test + '"><b>' + n + '</b><span>' + t + '</span></button>'; };
    el.innerHTML = '<div class="kpis">' + kpi('all', sm.total, 'Vehicles', '', 'kpi-total') + kpi('OVERDUE!', sm.overdue, 'Overdue', 'red', 'kpi-overdue') +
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
    $$('details.veh', el).forEach(function (d) { d.addEventListener('toggle', function () { ui.open[d.dataset.id] = d.open; }); });
  }
  function vehCard(r) {
    var c = cls(r.status), pct = r.serviceInterval > 0 ? Math.max(0, Math.min(100, (r.kmUntilService / r.serviceInterval) * 100)) : 0;
    var head = r.status === 'OVERDUE!' ? 'Overdue by ' + km(-r.kmUntilService) : 'Service in ' + km(r.kmUntilService);
    var st = function (t, v) { return '<div><dt>' + t + '</dt><dd>' + v + '</dd></div>'; };
    return '<details class="card veh s-' + c + '" data-id="' + esc(r.id) + '" data-test="veh-card"' + (ui.open[r.id] ? ' open' : '') + '><summary>' +
      '<div><div class="id">' + esc(r.id) + '</div><div class="mk">' + esc(r.make || '—') + '</div></div>' +
      '<span class="pill ' + c + '" data-test="status">' + label(r.status) + '</span>' +
      '<div class="meter" aria-hidden="true"><i style="width:' + pct.toFixed(1) + '%"></i></div>' +
      '<div class="sub"><span>' + head + '</span><span>' + km(r.currentKm) + '</span></div></summary>' +
      '<dl class="stats" style="margin:0">' + st('Current km', km(r.currentKm)) + st('Total driven', km(r.totalDriven)) + st('Trips', n0(r.trips)) +
      st('Avg per trip', km(r.avgPerTrip)) + st('Days tracked', n0(r.daysTracked)) + st('Avg daily', km(r.avgDaily)) + st('Projected annual', km(r.projectedAnnual)) +
      st('Last service', km(r.lastService)) + st('Service interval', km(r.serviceInterval)) + st('Next service due', km(r.nextServiceDue)) +
      st('Km until service', km(r.kmUntilService)) + st('EOL target', km(r.eolTarget)) + st('Km until EOL', km(r.kmUntilEol)) +
      st('Years left', r.yearsLeft === 'N/A' ? 'N/A' : n1(r.yearsLeft)) + st('Projected EOL date', serialAU(r.projectedEol)) + '</dl>' +
      (!r.hasServiceLog ? '<p class="hint" style="padding:0 14px">No service logged yet, so (like the spreadsheet) last service counts as 0 km. Log a reading with the Service switch on to set it.</p>' : '') +
      '<div class="acts"><button class="btn primary" data-act="logfor" data-id="' + esc(r.id) + '">＋ Log reading</button><button class="btn" data-act="histfor" data-id="' + esc(r.id) + '">History</button></div></details>';
  }

  /* ---------- quick log ---------- */
  function vehicleOptions(sel, includeId) {
    var ids = S.vehicles.map(function (v) { return v.id; });
    if (includeId && !findV(includeId)) ids.push(includeId);
    ids.sort(function (a, b) { return String(a).localeCompare(String(b), undefined, { numeric: true }); });
    return ids.map(function (id) { var v = findV(id); return '<option value="' + esc(id) + '"' + (C.key(id) === C.key(sel) ? ' selected' : '') + '>' + esc(id) + (v && v.make ? ' – ' + esc(v.make) : '') + '</option>'; }).join('');
  }
  function renderLog() {
    var el = $('#tab-log');
    if (!S.vehicles.length) { el.innerHTML = '<h2>Log a reading</h2>' + emptyCard(); return; }
    if (!ui.logVid || !findV(ui.logVid)) ui.logVid = S.prefs.recent.filter(findV)[0] || '';
    var recent = S.prefs.recent.filter(findV);
    el.innerHTML = '<h2>Log a reading</h2><form id="logForm" class="card stack" novalidate autocomplete="off">' +
      (recent.length ? '<div><span class="small">Recent</span><div class="chips" id="recent">' + recent.map(function (id) { return '<button type="button" class="chip' + (C.key(id) === C.key(ui.logVid) ? ' on' : '') + '" data-vid="' + esc(id) + '">' + esc(id) + '</button>'; }).join('') + '</div></div>' : '') +
      '<label class="f"><span>Vehicle</span><select id="lv" required data-test="log-vehicle"><option value="">Choose a vehicle…</option>' + vehicleOptions(ui.logVid) + '</select></label>' +
      '<label class="f"><span>Odometer (km)</span><input id="lo" class="odo" inputmode="numeric" enterkeyhint="done" placeholder="e.g. 152 400" data-test="log-odo"></label>' +
      '<div class="lastread" id="lastread"></div><div id="odowarn"></div>' +
      '<label class="f"><span>Date</span><input id="ld" type="date" value="' + C.todayISO() + '" data-test="log-date"></label>' +
      '<div class="svc"><div><b>Service</b><small id="svchint">Turn on if the vehicle was serviced at this reading</small></div><label class="switch"><input type="checkbox" id="ls" data-test="log-service" aria-label="Service event"><i></i></label></div>' +
      '<label class="f"><span>Notes</span><input id="ln" placeholder="Optional" maxlength="200" data-test="log-notes"></label>' +
      '<button class="btn primary big block" type="submit" data-test="log-save">Save reading</button></form><div id="logResult"></div>';
    var lv = $('#lv'), lo = $('#lo'), ld = $('#ld'), ls = $('#ls'), ln = $('#ln');
    function refresh() {
      ui.logVid = lv.value;
      $$('#recent .chip').forEach(function (c) { c.classList.toggle('on', C.key(c.dataset.vid) === C.key(lv.value)); });
      var last = lv.value ? C.latestReading(S.log, lv.value) : null, v = parseKm(lo.value), w = '';
      $('#lastread').innerHTML = !lv.value ? '' : last ? '<span>Latest: <b data-test="last-odo">' + km(last.odo) + '</b> on ' + dAU(last.date) + '</span><span>' + (v != null && v >= last.odo ? '+' + km(v - last.odo) : '') + '</span>' : '<span>No readings yet for this vehicle</span>';
      if (last && v != null && v < last.odo) w = '<div class="warn" data-test="odo-warn">Lower than the latest reading (' + km(last.odo) + '). It\'ll be saved as a backdated entry and won\'t change Current km.</div>';
      if (ld.value && ld.value > C.todayISO()) w += '<div class="warn" style="margin-top:8px">This date is in the future.</div>';
      if (last && v != null && v - last.odo > 5000) w += '<div class="warn" style="margin-top:8px">That\'s ' + km(v - last.odo) + ' more than the last reading. Double-check the number.</div>';
      $('#odowarn').innerHTML = w;
      $('#svchint').textContent = !ls.checked && C.isServiceNote(ln.value) ? 'Notes mention "service", so this already counts as a service' : 'Turn on if the vehicle was serviced at this reading';
    }
    lv.addEventListener('change', refresh); lo.addEventListener('input', refresh); ld.addEventListener('input', refresh);
    ln.addEventListener('input', function () { if (C.isServiceNote(ln.value)) ls.checked = true; refresh(); }); ls.addEventListener('change', refresh);
    $$('#recent .chip').forEach(function (c) { c.addEventListener('click', function () { lv.value = c.dataset.vid; refresh(); lo.focus(); }); });
    $('#logForm').addEventListener('submit', function (ev) {
      ev.preventDefault();
      var v = parseKm(lo.value);
      if (!lv.value) { toast('Choose a vehicle'); lv.focus(); return; }
      if (v == null) { toast('Enter the odometer reading'); lo.focus(); return; }
      if (!ld.value) { toast('Enter a date'); ld.focus(); return; }
      var notes = ln.value.trim();
      if (ls.checked && !C.isServiceNote(notes)) notes = notes ? 'Service – ' + notes : 'Service';
      var vid = findV(lv.value).id;
      S.log.push({ uid: uid(), date: ld.value, vid: vid, odo: v, notes: notes }); touchRecent(vid); save();
      var r = rowFor(vid);
      toast('Saved ' + vid + ' · ' + km(v));
      ui.logVid = vid; renderLog();
      $('#logResult').innerHTML = '<div class="card" style="margin-top:10px" data-test="log-result"><div style="display:flex;justify-content:space-between;align-items:center"><b>' + esc(vid) + '</b><span class="pill ' + cls(r.status) + '">' + label(r.status) + '</span></div>' +
        '<p class="small" style="margin:6px 0 0">Current ' + km(r.currentKm) + ' · next service at ' + km(r.nextServiceDue) + ' (' + (r.kmUntilService < 0 ? 'overdue by ' + km(-r.kmUntilService) : km(r.kmUntilService) + ' to go') + ')</p></div>';
    });
    refresh();
    if (ui.logVid) setTimeout(function () { lo.focus(); }, 50);
  }

  /* ---------- history ---------- */
  function renderHist() {
    var el = $('#tab-hist'), h = ui.hist;
    if (!S.log.length) { el.innerHTML = '<h2>History</h2>' + (S.vehicles.length ? '<div class="card small">No readings yet. Use <b>Log km</b> to add one.</div>' : emptyCard()); return; }
    var allIds = {}; S.log.forEach(function (e) { allIds[e.vid] = 1; }); S.vehicles.forEach(function (v) { allIds[v.id] = 1; });
    var ids = Object.keys(allIds).sort(function (a, b) { return a.localeCompare(b, undefined, { numeric: true }); });
    // distance since previous reading of the same vehicle
    var prev = {}, delta = {};
    S.log.slice().sort(function (a, b) { return String(a.date).localeCompare(String(b.date)) || a.odo - b.odo; }).forEach(function (e) { var k = C.key(e.vid); if (prev[k] != null) delta[e.uid] = e.odo - prev[k]; prev[k] = e.odo; });
    var q = h.q.trim().toLowerCase();
    var list = S.log.filter(function (e) {
      return (!h.vid || C.key(e.vid) === C.key(h.vid)) && (!h.from || e.date >= h.from) && (!h.to || e.date <= h.to) &&
        (!q || (e.vid + ' ' + (e.notes || '') + ' ' + e.odo).toLowerCase().indexOf(q) >= 0);
    }).sort(function (a, b) { return String(b.date).localeCompare(String(a.date)) || b.odo - a.odo; });
    var html = '<h2>History</h2><div class="card stack"><select id="hv" aria-label="Vehicle" data-test="hist-vehicle"><option value="">All vehicles</option>' +
      ids.map(function (id) { return '<option value="' + esc(id) + '"' + (C.key(id) === C.key(h.vid) ? ' selected' : '') + '>' + esc(id) + '</option>'; }).join('') + '</select>' +
      '<div class="row2"><label class="f"><span>From</span><input type="date" id="hf" value="' + esc(h.from) + '"></label><label class="f"><span>To</span><input type="date" id="ht" value="' + esc(h.to) + '"></label></div>' +
      '<input type="search" id="hq" placeholder="Search notes, km…" value="' + esc(h.q) + '" aria-label="Search history"></div>' +
      '<p class="small" style="margin:10px 4px" data-test="hist-count">' + list.length + ' of ' + S.log.length + ' readings' + (h.vid || h.from || h.to || h.q ? ' · <a href="#" id="hclear">Clear filters</a>' : '') + '</p>';
    var day = null, open = false, shown = list.slice(0, 400);
    shown.forEach(function (e) {
      if (e.date !== day) { if (open) html += '</div>'; day = e.date; html += '<div class="day">' + esc(dLong(e.date)) + '</div><div class="card list">'; open = true; }
      var d = delta[e.uid];
      html += '<button class="li" data-uid="' + esc(e.uid) + '" data-test="hist-item"><span class="a">' + esc(e.vid) + (C.isServiceNote(e.notes) ? '<span class="tag">SERVICE</span>' : '') + '</span>' +
        '<span class="b">' + km(e.odo) + '</span><span class="c">' + esc(e.notes || '') + '</span><span class="d">' + (d == null ? 'first reading' : (d >= 0 ? '+' : '') + n0(d) + ' km') + '</span></button>';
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
  function editEntry(id) {
    var e = S.log.filter(function (x) { return x.uid === id; })[0]; if (!e) return;
    openModal('<h2>Edit reading</h2><div class="stack">' +
      '<label class="f"><span>Vehicle</span><select name="vid">' + vehicleOptions(e.vid, e.vid) + '</select></label>' +
      '<label class="f"><span>Odometer (km)</span><input name="odo" class="odo" inputmode="numeric" value="' + esc(e.odo) + '" data-test="edit-odo"></label>' +
      '<label class="f"><span>Date</span><input name="date" type="date" value="' + esc(e.date) + '"></label>' +
      '<label class="f"><span>Notes</span><input name="notes" maxlength="200" value="' + esc(e.notes || '') + '" data-test="edit-notes"></label>' +
      '<p class="hint">Notes containing "service" mark this reading as a service.</p>' +
      '<div class="btns"><button class="btn" value="cancel">Cancel</button><button class="btn primary" value="save" data-test="edit-save">Save</button></div>' +
      '<button class="btn danger block" value="delete" data-test="edit-delete">Delete reading</button></div>', function (v) {
      if (v === 'delete') { if (!confirm('Delete this reading?')) return false; S.log = S.log.filter(function (x) { return x.uid !== id; }); save(); toast('Reading deleted'); setTimeout(render); return; }
      var f = mform.elements, odo = parseKm(f.odo.value);
      if (odo == null) { toast('Enter the odometer reading'); return false; }
      e.vid = f.vid.value; e.odo = odo; e.date = f.date.value || ''; e.notes = f.notes.value.trim(); save(); toast('Reading updated'); setTimeout(render);
    });
  }

  /* ---------- fleet settings ---------- */
  function renderFleet() {
    var el = $('#tab-fleet'), th = S.prefs.theme || 'auto';
    var vs = S.vehicles.slice().sort(function (a, b) { return String(a.id).localeCompare(String(b.id), undefined, { numeric: true }); });
    el.innerHTML = '<h2>Fleet</h2>' +
      '<div style="display:flex;justify-content:space-between;align-items:center"><h3 style="margin:8px 2px">Vehicles (' + vs.length + ')</h3><button class="btn primary" data-act="addveh" data-test="add-vehicle">＋ Add vehicle</button></div>' +
      '<div class="card list" style="margin-top:8px">' + (vs.length ? vs.map(function (v) {
        return '<div class="vrow" data-test="fleet-row"><div><b>' + esc(v.id) + '</b> <span class="m">' + esc(v.make || '') + '</span><div class="m">Service every ' + km(v.interval) + ' · EOL ' + km(v.eol) + ' · start ' + km(v.start) + '</div></div><button class="btn" data-act="editveh" data-id="' + esc(v.id) + '">Edit</button></div>';
      }).join('') : '<div class="vrow small">No vehicles yet.</div>') + '</div>' +
      '<h3>Import &amp; export</h3><div class="card stack">' +
      '<button class="btn primary block" data-act="import" data-test="import-xlsx">Import Excel workbook (.xlsx)</button>' +
      '<div class="btns"><button class="btn" data-act="exportx" data-test="export-xlsx">Export .xlsx</button><button class="btn" data-act="exportcsv" data-test="export-csv">Export log CSV</button></div>' +
      '<div class="btns"><button class="btn" data-act="backup" data-test="backup">Backup (JSON)</button><button class="btn" data-act="restore" data-test="restore">Restore backup</button></div>' +
      '<p class="hint">Import reads the <b>Settings</b> and <b>Log</b> sheets of your fleet workbook. Export writes Dashboard (live formulas), Settings and Log sheets in the same layout, ready for Excel or Google Drive.</p></div>' +
      '<h3>Appearance</h3><div class="seg" role="group" aria-label="Theme"><button data-theme="auto" class="' + (th === 'auto' ? 'on' : '') + '">Auto</button><button data-theme="light" class="' + (th === 'light' ? 'on' : '') + '">Light</button><button data-theme="dark" class="' + (th === 'dark' ? 'on' : '') + '">Dark</button></div>' +
      '<h3>Privacy</h3><div class="card"><p class="small" style="margin:0 0 10px">Everything you enter or import stays in this browser on this device. Nothing is uploaded and the app makes no network requests. Clearing site data or uninstalling removes it, so export a backup now and then.</p>' +
      '<div class="btns"><button class="btn" data-act="demo" data-test="load-demo">Load demo fleet</button><button class="btn danger" data-act="erase" data-test="erase">Erase all data</button></div></div>' +
      '<p class="hint" style="text-align:center;margin:16px 0">Fleet Mileage · works offline</p>';
    $$('.seg button', el).forEach(function (b) { b.addEventListener('click', function () { S.prefs.theme = b.dataset.theme; save(); applyTheme(); renderFleet(); }); });
  }
  function vehicleForm(v) {
    var isNew = !v; v = v || { id: '', make: '', interval: C.DEFAULT_INTERVAL, eol: C.DEFAULT_EOL, start: 0, notes: '' };
    var oldId = v.id, nLogs = isNew ? 0 : S.log.filter(function (e) { return C.key(e.vid) === C.key(oldId); }).length;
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
        setTimeout(function () { choose('Remove ' + oldId + '?', nLogs ? 'It has ' + nLogs + ' log reading' + (nLogs > 1 ? 's' : '') + '.' : 'It has no log readings.',
          nLogs ? [{ value: 'keep', label: 'Remove vehicle, keep its readings' }, { value: 'all', label: 'Remove vehicle and its ' + nLogs + ' readings', cls: 'danger' }] : [{ value: 'keep', label: 'Remove vehicle', cls: 'danger' }]).then(function (c) {
          if (c === 'cancel') return;
          S.vehicles = S.vehicles.filter(function (x) { return C.key(x.id) !== C.key(oldId); });
          if (c === 'all') S.log = S.log.filter(function (e) { return C.key(e.vid) !== C.key(oldId); });
          save(); toast(oldId + ' removed'); render();
        }); }, 50);
        return;
      }
      var id = f.id.value.trim();
      if (!id) { toast('Vehicle ID is required'); return false; }
      var clash = findV(id); if (clash && (isNew || C.key(id) !== C.key(oldId))) { toast(id + ' already exists'); return false; }
      var nums = {}, bad = false;
      ['interval', 'eol', 'start'].forEach(function (k) { var x = f[k].value.trim(); nums[k] = x === '' ? null : parseKm(x); if (x !== '' && nums[k] == null) bad = true; });
      if (bad) { toast('Kilometre fields must be numbers'); return false; }
      var rec = { id: id, make: f.make.value.trim(), interval: nums.interval, eol: nums.eol, start: nums.start, notes: f.notes.value.trim() };
      if (isNew) S.vehicles.push(rec);
      else {
        var i = S.vehicles.indexOf(findV(oldId)); S.vehicles[i] = rec;
        if (C.key(id) !== C.key(oldId)) { S.log.forEach(function (e) { if (C.key(e.vid) === C.key(oldId)) e.vid = id; }); S.prefs.recent = S.prefs.recent.map(function (x) { return C.key(x) === C.key(oldId) ? id : x; }); }
        else if (id !== oldId) S.log.forEach(function (e) { if (C.key(e.vid) === C.key(oldId)) e.vid = id; });
      }
      save(); toast(isNew ? id + ' added' : id + ' saved'); setTimeout(render);
    });
  }

  /* ---------- import / export ---------- */
  function download(name, data, type) {
    var blob = data instanceof Blob ? data : new Blob([data], { type: type });
    var url = URL.createObjectURL(blob), a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }
  function stamp() { return C.todayISO(); }
  function mergeIn(data, mode) {
    if (mode === 'replace') { S.vehicles = data.vehicles; S.log = data.log; S.prefs.recent = []; }
    else {
      data.vehicles.forEach(function (v) { var ex = findV(v.id); if (ex) Object.assign(ex, v); else S.vehicles.push(v); });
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
  function alertBox(title, html) { openModal('<h2>' + esc(title) + '</h2><div class="small">' + html + '</div><button class="btn primary block" value="ok" style="margin-top:12px">OK</button>'); }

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

  document.addEventListener('click', function (ev) {
    var b = ev.target.closest('[data-act]'); if (!b) return;
    var a = b.dataset.act;
    if (a === 'import') $('#fileXlsx').click();
    else if (a === 'restore') $('#fileJson').click();
    else if (a === 'demo') {
      askMode().then(function (mode) { if (mode === 'cancel') return; mergeIn(demoFleet(), mode); toast('Demo fleet loaded (fictional vehicles)'); go('dash'); });
    } else if (a === 'addveh') vehicleForm(null);
    else if (a === 'editveh') vehicleForm(findV(b.dataset.id));
    else if (a === 'logfor') { ui.logVid = b.dataset.id; go('log'); }
    else if (a === 'histfor') { ui.hist = { vid: b.dataset.id, from: '', to: '', q: '' }; go('hist'); }
    else if (a === 'exportx') {
      if (!S.vehicles.length) { toast('Nothing to export yet'); return; }
      download('fleet-mileage-' + stamp() + '.xlsx', new Blob([IO.exportWorkbook(XLSX, S, C.toSerial(C.todayISO()))], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
      toast('Excel workbook exported');
    } else if (a === 'exportcsv') { if (!S.log.length) { toast('No readings to export'); return; } download('fleet-mileage-log-' + stamp() + '.csv', IO.logCSV(S.log), 'text/csv'); toast('Log CSV exported'); }
    else if (a === 'backup') { download('fleet-mileage-backup-' + stamp() + '.json', IO.backupJSON(S), 'application/json'); toast('Backup saved'); }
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
    S.prefs.theme = isDark ? 'light' : 'dark'; save(); applyTheme(); if (ui.tab === 'fleet') renderFleet();
  });
  window.addEventListener('storage', function (e) { if (e.key === KEY) { S = load(); render(); } });

  ensureUids(); applyTheme();
  var start = (location.hash || '').replace('#', '');
  go(['dash', 'log', 'hist', 'fleet'].indexOf(start) >= 0 ? start : 'dash');
  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) window.addEventListener('load', function () { navigator.serviceWorker.register('sw.js').catch(function () {}); });
  window.__fleet = { state: function () { return S; } };
})();
