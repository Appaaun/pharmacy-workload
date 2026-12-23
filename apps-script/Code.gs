/**
 * ภาระงานเภสัชกรรายวัน : ส่วนเก็บข้อมูลบน Google Sheet
 * วิธีติดตั้งอยู่ในไฟล์ README.md
 */
var SH_REC = 'บันทึก';       // ข้อมูลหลัก 1 แถว = 1 คน 1 จุดงาน 1 เวร (ห้ามแก้มือ)
var SH_LONG = 'รายการ';      // 1 แถว = 1 รายการงาน ใช้ต่อ Looker Studio หรือ Pivot
var SH_CASE = 'เคสระดับ E';  // 1 แถว = 1 เคส ใช้ติดตาม RCA (แก้ผ่านหน้าเว็บ)
var SH_CAUSE = 'สาเหตุ';     // 1 แถว = 1 สาเหตุของความคลาดเคลื่อนหรือความเสี่ยง (แก้ผ่านหน้าเว็บ)
var TYPES = { me_rx: 'Prescribing', me_tr: 'Transcribing', me_pre: 'Pre-dispensing', me_dis: 'Dispensing', me_ad: 'Administration' };
var RCA = ['ยังไม่เริ่ม', 'กำลังทำ', 'เสร็จแล้ว'];
var SH_USER = 'เภสัชกร';
var SH_CFG = 'ตั้งค่า';
var AREAS = { opd: 'OPD', ipd: 'IPD', stk: 'คลังยา', mini: 'มินิธัญญารักษ์' };
var SHIFTS = { 'เช้า/BD': 0, 'On-call': 2 }; // เลขเวรในรหัสรายการ ห้ามเปลี่ยน
var SESSION_SEC = 21600; // 6 ชั่วโมง

function onOpen() {
  SpreadsheetApp.getUi().createMenu('ภาระงาน')
    .addItem('เพิ่มเภสัชกร หรือออก PIN ใหม่', 'menuAddUser')
    .addItem('เพิ่มหัวหน้างาน (แก้ของทุกคนได้)', 'menuAddAdmin')
    .addToUi();
}

function setup() {
  sheet_(SH_REC, ['id', 'วันที่', 'เดือน', 'จุดงาน', 'เวร', 'เภสัชกร', 'ชั่วโมงงาน', 'หมายเหตุ', 'บันทึกเมื่อ', 'ข้อมูล']);
  sheet_(SH_LONG, ['id', 'วันที่', 'จุดงาน', 'เวร', 'เภสัชกร', 'รหัสรายการ', 'จำนวน', 'ชื่อรายการ', 'หน่วย']);
  sheet_(SH_CASE, ['id', 'วันที่', 'จุดงาน', 'เวร', 'ผู้ลงข้อมูล', 'ระดับ', 'ขั้นตอน', 'ยา', 'เกิดอะไรขึ้น', 'ผลต่อผู้ป่วยและการรักษา', 'สาเหตุและการป้องกัน', 'สถานะ RCA']);
  sheet_(SH_CAUSE, ['id', 'วันที่', 'จุดงาน', 'เวร', 'ผู้ลงข้อมูล', 'รายการ', 'สาเหตุ', 'จำนวน', 'รายละเอียด']);
  sheet_(SH_USER, ['ชื่อ', 'บทบาท', 'salt', 'pin_hash', 'ใช้งาน']);
  sheet_(SH_CFG, ['key', 'value']);
}

function sheet_(name, head) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name);
    s.getRange(1, 1, s.getMaxRows(), head.length).setNumberFormat('@');
    if (name === SH_LONG) { s.getRange(2, 2, s.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd'); s.getRange(2, 7, s.getMaxRows() - 1, 1).setNumberFormat('0.##'); }
    if (name === SH_CAUSE) s.getRange(2, 8, s.getMaxRows() - 1, 1).setNumberFormat('0');
    s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}
function tab_(name) {
  var s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) throw new Error('ยังไม่ได้เรียกใช้ฟังก์ชัน setup');
  return s;
}
function rows_(name, w) {
  var s = tab_(name), n = s.getLastRow();
  return n < 2 ? [] : s.getRange(2, 1, n - 1, w).getValues();
}
function safe_(t) { t = String(t == null ? '' : t); return /^[=+\-@]/.test(t) ? "'" + t : t; }
function norm_(t) { return String(t == null ? '' : t).trim().replace(/\s+/g, ' '); }

// หน้าเว็บอยู่บน GitHub Pages และเรียกใช้ผ่าน doPost เรียกได้เฉพาะฟังก์ชันในรายการนี้
var API = { apiLogin: apiLogin, apiMe: apiMe, apiLogout: apiLogout, apiMonth: apiMonth, apiSave: apiSave, apiDelete: apiDelete, apiCfg: apiCfg, apiSaveCfg: apiSaveCfg, apiUsers: apiUsers, apiUserPut: apiUserPut, apiUserActive: apiUserActive, apiUserRole: apiUserRole };
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(API, q.fn) || !Array.isArray(q.args)) throw new Error('คำขอไม่ถูกต้อง');
    out = { result: API[q.fn].apply(null, q.args) };
  } catch (x) {
    out = { error: String(x && x.message || x) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return ContentService.createTextOutput('ระบบภาระงานเภสัชกรพร้อมใช้งาน เปิดผ่านหน้าเว็บของโรงพยาบาล');
}

// ---------- ผู้ใช้ ----------
function menuAddUser() { addUser_('เภสัชกร'); }
function menuAddAdmin() { addUser_('หัวหน้างาน'); }
function addUser_(role) {
  var ui = SpreadsheetApp.getUi(), r = ui.prompt('ชื่อที่ใช้เข้าสู่ระบบ', 'ถ้ามีชื่อนี้อยู่แล้ว ระบบจะออก PIN ใหม่ให้', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var name = norm_(r.getResponseText());
  if (!name || /^[=+\-@']/.test(name)) { ui.alert('ชื่อไม่ถูกต้อง'); return; }
  ui.alert('PIN ของ ' + name + ' คือ ' + setUser_(name, role, '') + '\n\nจดไว้ตอนนี้ ระบบจะไม่แสดงอีก');
}
function setUser_(name, role, fixed) {
  setup();
  var hex = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid()), n = 0;
  for (var i = 0; i < 4; i++) n = n * 256 + (hex[i] & 255);
  var pin = fixed || ('000000' + (n % 1000000)).slice(-6), salt = Utilities.getUuid();
  var s = tab_(SH_USER), all = rows_(SH_USER, 5), at = -1;
  for (var k = 0; k < all.length; k++) if (norm_(all[k][0]) === name) at = k + 2;
  if (at < 0) at = s.getLastRow() + 1;
  s.getRange(at, 1, 1, 5).setNumberFormat('@').setValues([[name, role, salt, hash_(salt, pin), 'ใช่']]);
  CacheService.getScriptCache().remove('fail_' + key_(name));
  return pin;
}
function hash_(salt, pin) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin)); }
function key_(t) { return hash_('k', encodeURIComponent(t)); }
function findUser_(name) {
  var all = rows_(SH_USER, 5);
  for (var i = 0; i < all.length; i++) if (norm_(all[i][0]) === name && String(all[i][4]) === 'ใช่') return all[i];
  return null;
}
function apiLogin(name, pin) {
  name = norm_(name);
  var c = CacheService.getScriptCache(), fk = 'fail_' + key_(name), fail = Number(c.get(fk) || 0);
  if (fail >= 5) throw new Error('ใส่รหัสผิดเกิน 5 ครั้ง รอ 15 นาทีแล้วลองใหม่');
  var u = findUser_(name);
  if (!u || hash_(String(u[2]), String(pin)) !== String(u[3])) {
    c.put(fk, String(fail + 1), 900);
    throw new Error('ชื่อหรือรหัส PIN ไม่ถูกต้อง');
  }
  c.remove(fk);
  var token = Utilities.getUuid() + Utilities.getUuid();
  c.put('tok_' + token, name + '\n' + u[3], SESSION_SEC);
  return JSON.stringify({ token: token, user: { name: name, admin: u[1] === 'หัวหน้างาน' } });
}
function auth_(token) {
  // ผูก session กับ PIN ปัจจุบัน: เอาคนออกหรือออก PIN ใหม่แล้ว session เดิมใช้ไม่ได้ทันที
  var c = CacheService.getScriptCache(), v = token ? c.get('tok_' + token) : null, p = v ? v.split('\n') : [], name = p[0], u = name ? findUser_(name) : null;
  if (!u || String(u[3]) !== p[1]) throw new Error('SESSION');
  c.put('tok_' + token, v, SESSION_SEC);
  return { name: name, admin: u[1] === 'หัวหน้างาน' };
}
function apiMe(token) { return JSON.stringify(auth_(token)); }
function apiLogout(token) { CacheService.getScriptCache().remove('tok_' + token); return 'null'; }

// จัดการคนจากหน้าเว็บ (เฉพาะหัวหน้างาน)
function head_(token) { var u = auth_(token); if (!u.admin) throw new Error('เฉพาะหัวหน้างานจัดการรายชื่อได้'); return u; }
function apiUsers(token) {
  head_(token);
  return JSON.stringify(rows_(SH_USER, 5).filter(function (r) { return r[0]; }).map(function (r) { return { name: norm_(r[0]), admin: r[1] === 'หัวหน้างาน', on: String(r[4]) === 'ใช่' }; }));
}
function apiUserPut(token, name, admin, pin) {
  var u = head_(token);
  name = norm_(name); pin = String(pin || '');
  if (!name || name.length > 60 || /^[=+\-@']/.test(name)) throw new Error('ชื่อไม่ถูกต้อง');
  if (pin && !/^\d{6}$/.test(pin)) throw new Error('PIN ต้องเป็นตัวเลข 6 หลัก');
  if (name === u.name && !admin) throw new Error('ลดสิทธิ์ตัวเองไม่ได้');
  return lock_(function () {
    var p = setUser_(name, admin ? 'หัวหน้างาน' : 'เภสัชกร', pin);
    if (name === u.name) CacheService.getScriptCache().put('tok_' + token, name + '\n' + findUser_(name)[3], SESSION_SEC);
    return JSON.stringify(p);
  });
}
function apiUserActive(token, name, on) { return setCol_(token, name, 5, on ? 'ใช่' : 'ไม่'); }
function apiUserRole(token, name, admin) { return setCol_(token, name, 2, admin ? 'หัวหน้างาน' : 'เภสัชกร'); }
function setCol_(token, name, col, val) {
  var u = head_(token);
  name = norm_(name);
  if (name === u.name) throw new Error('แก้ของตัวเองไม่ได้ ให้หัวหน้างานคนอื่นทำ');
  return lock_(function () {
    var all = rows_(SH_USER, 5);
    for (var i = 0; i < all.length; i++) if (norm_(all[i][0]) === name) tab_(SH_USER).getRange(i + 2, col, 1, 1).setValues([[val]]);
    return 'null';
  });
}

// ---------- บันทึกงาน ----------
function apiMonth(token, month) {
  auth_(token);
  return JSON.stringify(rows_(SH_REC, 10).filter(function (r) { return String(r[2]) === month; }).map(function (r) { return JSON.parse(r[9]); }));
}
function lock_(fn) {
  var l = LockService.getScriptLock();
  if (!l.tryLock(15000)) throw new Error('มีคนกำลังบันทึกอยู่ ลองใหม่อีกครั้ง');
  try { var r = fn(); SpreadsheetApp.flush(); return r; } finally { l.releaseLock(); }
}
// ให้มีแถวว่างพอเสมอ ชีตใหม่มี 1,000 แถว
function room_(s, n) {
  var need = s.getLastRow() + n + 5 - s.getMaxRows();
  if (need > 0) s.insertRowsAfter(s.getMaxRows(), need + 500);
}
function findRow_(s, id) {
  var n = s.getLastRow();
  if (n < 2) return null;
  return s.getRange(2, 1, n - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
}
function clearRows_(name, id) {
  var s = tab_(name), n = s.getLastRow();
  if (n < 2) return;
  var hit = s.getRange(2, 1, n - 1, 1).createTextFinder(id).matchEntireCell(true).findAll().map(function (r) { return r.getRow(); }).sort(function (a, b) { return b - a; });
  room_(s, 1);
  for (var i = 0; i < hit.length;) {
    var j = i;
    while (j + 1 < hit.length && hit[j + 1] === hit[j] - 1) j++;
    s.deleteRows(hit[j], j - i + 1);
    i = j + 1;
  }
}
function apiSave(token, json) {
  var u = auth_(token), e = JSON.parse(json), by = norm_(e.by), lab = e.lab || {}, v = {}, k;
  if (!u.admin && by !== u.name) throw new Error('แก้ได้เฉพาะรายการของตัวเอง');
  if (!by || !/^20\d\d-\d\d-\d\d$/.test(e.date) || !AREAS[e.area] || !(e.shift in SHIFTS)) throw new Error('ข้อมูลไม่ครบ');
  if (e.date > Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd')) throw new Error('ลงข้อมูลล่วงหน้าไม่ได้');
  if (!/^[\w-]{10,80}$/.test(e.id) || e.id.indexOf(e.date + '_' + e.area + '_' + SHIFTS[e.shift] + '_') !== 0) throw new Error('รหัสรายการไม่ถูกต้อง');
  for (k in e.v) {
    if (!/^\w{1,30}$/.test(k) || typeof e.v[k] !== 'number' || !isFinite(e.v[k]) || e.v[k] < 0) throw new Error('ตัวเลขไม่ถูกต้อง');
    v[k] = e.v[k];
  }
  var ne = v.me_e || 0, ev = Array.isArray(e.ev) ? e.ev : [];
  if (ne > 20 || ne % 1) throw new Error('จำนวนเคสระดับ E ขึ้นไปไม่ถูกต้อง');
  if (ev.length > ne) ev = ev.slice(0, ne);
  ev = ev.map(function (x) {
    x = x || {};
    var t = function (q, n) { return String(q == null ? '' : q).trim().slice(0, n); };
    var o = { lv: t(x.lv, 1), ty: t(x.ty, 10), dr: t(x.dr, 150), wh: t(x.wh, 1500), ef: t(x.ef, 1500), fx: t(x.fx, 1500), rca: RCA.indexOf(x.rca) < 0 ? RCA[0] : x.rca };
    if (!/^[E-I]$/.test(o.lv) || !TYPES[o.ty] || !o.dr || !o.wh || !o.ef) throw new Error('รายละเอียดเคสระดับ E ขึ้นไปไม่ครบ');
    return o;
  });
  if (ev.length < ne) throw new Error('ต้องใส่รายละเอียดเคสระดับ E ขึ้นไปให้ครบทุกเคส');
  var cz = {}, crow = [];
  for (k in e.cz || {}) {
    if (!/^\w{1,30}$/.test(k) || !(v[k] > 0) || !Array.isArray(e.cz[k])) continue;
    var sum = 0;
    cz[k] = e.cz[k].slice(0, 30).map(function (x) {
      var o = { c: String(x.c || '').trim().slice(0, 120), n: Number(x.n), d: String(x.d || '').trim().slice(0, 300) };
      if (!o.c || !(o.n >= 1) || o.n % 1) throw new Error('ข้อมูลสาเหตุไม่ครบ');
      if (o.n > v[k]) throw new Error('จำนวนตามสาเหตุมากกว่ายอดรวม');
      sum += o.n;
      crow.push([lab[k] ? String(lab[k][0]).slice(0, 120) : k, o.c, o.n, o.d]);
      return o;
    });
    if (sum > v[k] && k !== 'had_inc') throw new Error('จำนวนตามสาเหตุมากกว่ายอดรวม');
  }
  var h = e.hours == null ? null : Number(e.hours);
  if (h !== null && !(h >= 0 && h <= 24)) throw new Error('ชั่วโมงงานไม่ถูกต้อง');
  var rec = { id: e.id, date: e.date, month: e.date.slice(0, 7), area: e.area, shift: e.shift, by: by, hours: h, v: v, note: String(e.note || '').slice(0, 1000), ev: ev, cz: cz, at: new Date().toISOString() };
  if (JSON.stringify(rec).length > 49000) throw new Error('รายละเอียดยาวเกินไป ลดข้อความแล้วบันทึกใหม่');
  return lock_(function () {
    var s = tab_(SH_REC), hit = findRow_(s, rec.id), row = hit ? hit.getRow() : s.getLastRow() + 1;
    // รายการเดิมต้องเป็นของคนเดียวกัน กันเขียนทับข้ามคน
    if (hit && !u.admin && JSON.parse(s.getRange(row, 10).getValue()).by !== u.name) throw new Error('แก้ได้เฉพาะรายการของตัวเอง');
    room_(s, 1);
    s.getRange(row, 1, 1, 10).setNumberFormat('@').setValues([[rec.id, rec.date, rec.month, AREAS[rec.area], rec.shift, safe_(by), h === null ? '' : String(h), safe_(rec.note), rec.at, JSON.stringify(rec)]]);
    clearRows_(SH_LONG, rec.id);
    clearRows_(SH_CASE, rec.id);
    clearRows_(SH_CAUSE, rec.id);
    var out = Object.keys(v).map(function (k) { return [rec.id, rec.date, AREAS[rec.area], rec.shift, safe_(by), k, v[k], safe_(String(lab[k] ? lab[k][0] : k).slice(0, 120)), safe_(String(lab[k] ? lab[k][1] : '').slice(0, 40))]; });
    if (out.length) { var L = tab_(SH_LONG); room_(L, out.length); L.getRange(L.getLastRow() + 1, 1, out.length, 9).setValues(out); }
    if (crow.length) {
      var Z = tab_(SH_CAUSE); room_(Z, crow.length);
      Z.getRange(Z.getLastRow() + 1, 1, crow.length, 9).setValues(crow.map(function (x) {
        return [rec.id, rec.date, AREAS[rec.area], rec.shift, safe_(by), safe_(x[0]), safe_(x[1]), x[2], safe_(x[3])];
      }));
    }
    if (ev.length) {
      var C = tab_(SH_CASE); room_(C, ev.length);
      C.getRange(C.getLastRow() + 1, 1, ev.length, 12).setNumberFormat('@').setValues(ev.map(function (x) {
        return [rec.id, rec.date, AREAS[rec.area], rec.shift, safe_(by), x.lv, TYPES[x.ty], safe_(x.dr), safe_(x.wh), safe_(x.ef), safe_(x.fx), x.rca];
      }));
    }
    return 'null';
  });
}
function apiDelete(token, id) {
  var u = auth_(token);
  return lock_(function () {
    var s = tab_(SH_REC), hit = findRow_(s, String(id));
    if (!hit) return 'null';
    if (!u.admin && JSON.parse(s.getRange(hit.getRow(), 10).getValue()).by !== u.name) throw new Error('ลบได้เฉพาะรายการของตัวเอง');
    room_(s, 1);
    s.deleteRows(hit.getRow(), 1);
    clearRows_(SH_LONG, String(id));
    clearRows_(SH_CASE, String(id));
    clearRows_(SH_CAUSE, String(id));
    return 'null';
  });
}

// ---------- ตั้งค่ารายการงาน ----------
function apiCfg(token) {
  auth_(token);
  var r = rows_(SH_CFG, 2);
  return r.length && r[0][1] ? String(r[0][1]) : '{"off":[],"extra":[]}';
}
function apiSaveCfg(token, json) {
  if (!auth_(token).admin) throw new Error('เฉพาะหัวหน้างานแก้การตั้งค่าได้');
  var c = JSON.parse(json);
  if (!Array.isArray(c.off) || !Array.isArray(c.extra) || json.length > 45000) throw new Error('การตั้งค่าไม่ถูกต้อง');
  return lock_(function () { tab_(SH_CFG).getRange(2, 1, 1, 2).setNumberFormat('@').setValues([['items', JSON.stringify(c)]]); return 'null'; });
}
