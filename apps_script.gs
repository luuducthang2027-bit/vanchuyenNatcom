/**
 * Transport2026 - Google Apps Script backend for the "Monthly Partner Transport Statement" tool.
 *
 * SETUP (once):
 * 1. Open the Google Sheet "Transport2026" -> Extensions -> Apps Script.
 * 2. Replace the whole code with this file and Save.
 * 3. Deploy -> Manage deployments -> pencil (Edit) -> Version: "New version" -> Deploy.
 *    (First time: Deploy -> New deployment -> type "Web app" -> Execute as: Me ->
 *     Who has access: Anyone -> Deploy -> authorize.)
 * 4. The /exec URL stays the same when you only publish a "New version" of the same deployment.
 *
 * ACCESS: people signed in on AssetHome with the right "Thanh toán vận chuyển". Optional second way:
 *   Project Settings -> Script properties -> KEY = access code (12+ characters). Never write it in this file (public repo).
 *
 * Sheets used (created automatically):
 *   Trips   - every trip (one row per trip) = data of CONTROL sheet "2026 DETAIL"
 *   Monthly - one summary row per month (trips, total, cash, check)
 */
const TRIPS = 'Trips', MONTHLY = 'Monthly';
const COLS = ['year', 'month', 'date', 'dateSerial', 'type', 'frm', 'to', 'branch', 'qty', 'price', 'km', 'kmprice',
  'fee', 'ticket', 'total', 'desc', 'plan', 'partner', 'pay', 'note', 'kmParts'];
const HEAD = ['Year', 'Month', 'Date', 'DateSerial', 'Type', 'From', 'To', 'Branch', 'Qty', 'Price', 'Km over', 'Km price',
  'Fee on the way', 'Ticket', 'Total', 'Description', 'Plan / Decision', 'Partner', 'Type payment', 'Note', 'KmParts'];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

function ss_() {
  const a = SpreadsheetApp.getActiveSpreadsheet();
  if (a) return a;
  const f = DriveApp.getFilesByName('Transport2026');
  if (f.hasNext()) return SpreadsheetApp.open(f.next());
  throw new Error('Spreadsheet "Transport2026" not found');
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet_(name) { const s = ss_(); return s.getSheetByName(name) || s.insertSheet(name); }
function fmtDate_(serial) {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(serial) * 86400000);
  return Utilities.formatDate(d, 'UTC', 'dd/MM/yyyy');
}
function safe_(v) { return (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v; }

function readTrips_() {
  const sh = ss_().getSheetByName(TRIPS);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(1, 1, sh.getLastRow(), HEAD.length).getValues();
  return v.slice(1).filter(r => r[1] !== '' && r[3] !== '').map(r => {
    const o = {};
    COLS.forEach((c, i) => { o[c] = r[i]; });
    delete o.date;
    o.kmParts = o.kmParts ? JSON.parse(o.kmParts) : [];
    o.note = o.note === '' ? null : String(o.note);
    o.branch = o.branch === '' ? null : String(o.branch);
    o.desc = String(o.desc); o.plan = String(o.plan);
    return o;
  });
}

function save_(rows) {
  const months = {};
  rows.forEach(r => { months[r.year + '|' + r.month] = 1; });
  const kept = readTrips_().filter(r => !months[r.year + '|' + r.month]);
  const all = kept.concat(rows).sort((a, b) => a.dateSerial - b.dateSerial);
  if (!rows.length) throw new Error('No trips to save');
  const sh = sheet_(TRIPS), old = sh.getLastRow(); // write first, clear only the leftover rows at the end
  const data = [HEAD].concat(all.map(r => COLS.map(c => {
    if (c === 'date') return fmtDate_(r.dateSerial);
    if (c === 'kmParts') return JSON.stringify(r.kmParts || []);
    const x = r[c];
    return x === null || x === undefined ? '' : safe_(x);
  })));
  sh.getRange(1, 1, data.length, HEAD.length).setValues(data);
  SpreadsheetApp.flush();
  if (old > data.length) sh.getRange(data.length + 1, 1, old - data.length, HEAD.length).clearContent();
  sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  // monthly summary
  const m = {};
  all.forEach(r => {
    const k = r.year + '|' + r.month;
    const x = m[k] || (m[k] = { year: r.year, month: r.month, trips: 0, total: 0, cash: 0, check: 0 });
    x.trips++; x.total += Number(r.total) || 0;
    if (r.pay === 'Cash') x.cash += Number(r.total) || 0; else if (r.pay === 'Check') x.check += Number(r.total) || 0;
  });
  const list = Object.keys(m).map(k => m[k]).sort((a, b) => a.year - b.year || MONTHS.indexOf(a.month) - MONTHS.indexOf(b.month));
  const ms = sheet_(MONTHLY);
  ms.clearContents();
  const md = [['Year', 'Month', 'Trips', 'Total (HTG)', 'Cash (HTG)', 'Check (HTG)', 'Saved at']]
    .concat(list.map(x => [x.year, x.month, x.trips, Math.round(x.total * 100) / 100, Math.round(x.cash * 100) / 100, Math.round(x.check * 100) / 100, new Date()]));
  ms.getRange(1, 1, md.length, 7).setValues(md);
  ms.getRange(1, 1, 1, 7).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
  ms.getRange(2, 4, Math.max(md.length - 1, 1), 3).setNumberFormat('#,##0.00');
  ms.setFrozenRows(1);
  return { saved: rows.length, total: all.length, months: Object.keys(months).length };
}

// Kiểm tra mã truy cập; sai quá 20 lần trong 15 phút thì tạm khóa
function needKey_(k) {
  const want = PropertiesService.getScriptProperties().getProperty('KEY');
  if (!want || want.length < 12 || !k) return false; // no KEY set: only AssetHome users can read or write
  const c = CacheService.getScriptCache(), n = Number(c.get('fail') || 0);
  if (n >= 20) throw new Error('Too many wrong codes, try again in 15 minutes');
  if (String(k || '') === want) return true;
  c.put('fail', String(n + 1), 900);
  return false;
}

function doGet(e) {
  try {
    const a = (e && e.parameter && e.parameter.action) || 'ping';
    if (a === 'ping') return out_({ ok: true, name: 'Transport API' });
    return out_({ ok: false, error: 'Unknown action' });
  } catch (err) { return out_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'ping') return out_({ ok: true, name: 'Transport API' });
    if (!qlts_(b.tk, 'vanchuyen') && !needKey_(b.key)) return out_({ ok: false, error: 'LOGIN' });
    if (b.action === 'load') return out_({ ok: true, rows: readTrips_() });
    if (b.action === 'save') return out_(Object.assign({ ok: true }, save_(b.rows || [])));
    return out_({ ok: false, error: 'Unknown action' });
  } catch (err) { return out_({ ok: false, error: String(err) }); }
  finally { try { lock.releaseLock(); } catch (x) { } }
}

/* ===== Kiểm tra phiên đăng nhập trang chủ AssetHome (24/12/2026) =====
   Tool chỉ trả dữ liệu cho người đã đăng nhập trang chủ và được cấp quyền tool này.
   Đọc thẳng Google Sheet "Home Web" (cùng tài khoản chủ), không cần khóa bí mật trong mã. */
var QLTS_HOME = '1pU9gkyYcVsawNL8U0Ck2kvjwCp6wwWr9C7cMMxWSodM';
function qlts_(token, app) {
  token = String(token || '');
  if (token.length < 40 || token.length > 120) return null;
  var c = CacheService.getScriptCache(), k = 'ql_' + token, raw = c.get(k), u = null;
  if (raw) u = JSON.parse(raw);
  else {
    var ss = SpreadsheetApp.openById(QLTS_HOME), s = ss.getSheetByName('Sessions').getDataRange().getValues(), name = '';
    for (var i = 1; i < s.length; i++) if (s[i][0] === token && new Date(s[i][3]) > new Date()) { name = String(s[i][1]).toLowerCase(); break; }
    if (!name) return null;
    ss.getSheetByName('Users').getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[0]).toLowerCase() === name && !(r[7] === false || String(r[7]).toUpperCase() === 'FALSE')) u = { user: name, name: String(r[3] || name), role: String(r[4]), apps: String(r[5] || ''), canImport: r[6] === true || String(r[6]).toUpperCase() === 'TRUE' };
    });
    if (!u) return null;
    c.put(k, JSON.stringify(u), 300);
  }
  return u.role === 'admin' || u.apps === '*' || u.apps.split(',').indexOf(app) >= 0 ? u : null;
}
