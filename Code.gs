/** Faculty Practice Dashboard — RSON
 *  Sheets: Data | People | Branches | Projects | Types | Years | Settings | Log
 */
const SS = () => SpreadsheetApp.getActive();
const COLS = ['ID','รหัสบุคคล','ชื่อ นามสกุล','สาขา','TaskDate','เวลาเริ่ม','เวลาสิ้นสุด','จำนวนชั่วโมง','โครงการ','ผู้รับผิดชอบโครงการ','ปีงบประมาณ','ประเภทโครงการ','สถานะตรวจสอบ','ปีการศึกษา'];
const M = {
  person:  { sh: 'People',   head: ['รหัสบุคคล', 'ชื่อ นามสกุล', 'สาขา', 'สถานะ', 'ชื่อเดิม', 'อีเมล'], col: 1, label: 'อาจารย์' },
  branch:  { sh: 'Branches', head: ['สาขา', 'สถานะ'], col: 3, label: 'สาขา' },
  project: { sh: 'Projects', head: ['โครงการ', 'ประเภทโครงการ', 'ผู้รับผิดชอบโครงการ', 'สถานะ', 'รหัสโครงการ', 'ปีการศึกษา', 'ชื่ออื่น'], col: 8, label: 'โครงการ' },
  type:    { sh: 'Types',    head: ['ประเภทโครงการ', 'FPTypeDesc'], col: 11, label: 'ประเภทโครงการ' },
  year:    { sh: 'Years',    head: ['ปีการศึกษา', 'วันเริ่ม', 'วันสิ้นสุด', 'สถานะ', 'หมายเหตุ'], col: 13, label: 'ปีการศึกษา' }
};

/** หน้าแรก (แบบฟอร์ม) = ลิงก์หลัก · ?f=391|413|412 เปิดฟอร์มนั้นทันที · ?p=exec / ?p=admin = แดชบอร์ด (ต้องเข้าสู่ระบบ) */
function doGet(e) {
  const p = (e && e.parameter) || {}, url = ScriptApp.getService().getUrl();
  const dash = p.p === 'exec' || p.p === 'admin' || p.p === 'me';
  const t = HtmlService.createTemplateFromFile(dash ? 'index' : 'Landing');
  t.APP_URL = url; t.PORTAL = dash ? p.p : ''; t.OPEN_FORM = /^(391|412|413)$/.test(p.f || '') ? p.f : '';
  return t.evaluate()
    .setTitle(dash ? 'Faculty Practice Dashboard' : 'แบบฟอร์ม Faculty Practice · โรงเรียนพยาบาลรามาธิบดี')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }

/* ---------- helpers ---------- */
function sh_(n) { return SS().getSheetByName(n); }
function tz_() { return SS().getSpreadsheetTimeZone(); }
function d_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'yyyy-MM-dd') : String(v || '').slice(0, 10); }
function t_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), 'HH:mm') : String(v || '').slice(0, 5); }
function rows_(n) { const s = sh_(n); if (!s) return []; const r = s.getLastRow(); return r < 2 ? [] : s.getRange(2, 1, r - 1, s.getLastColumn()).getValues(); }
function years_() { return rows_('Years').filter(r => r[0] !== '').map(r => ({ y: Number(r[0]), s: d_(r[1]), e: d_(r[2]), st: String(r[3] || 'เปิด'), note: r[4] || '' })); }
/** ปีการศึกษา = 1 ส.ค. – 31 ก.ค. เสมอ (คำนวณจากวันที่ ไม่อ่านช่วงวันที่จากชีต Years) */
function ay_(ds) {
  ds = d_(ds); if (!ds) return '';
  const y = +ds.slice(0, 4), m = +ds.slice(5, 7); return y + 543 - (m < 8 ? 1 : 0);
}
function fy_(ds) { ds = d_(ds); if (!ds) return ''; const y = +ds.slice(0, 4), m = +ds.slice(5, 7); return y + 543 + (m >= 10 ? 1 : 0); }
function log_(act, detail) { const s = sh_('Log'); if (s) s.appendRow([new Date(), 'admin', act, detail]); bump_(); }
/* ---------- realtime: every write bumps a version; clients poll getVersion() ---------- */
const PROPS = () => PropertiesService.getScriptProperties();
function bump_() { PROPS().setProperty('ver', String(Date.now())); }
function getVersion() { return PROPS().getProperty('ver') || '0'; }
function locked_(ds, Y) {
  const y = ay_(ds, Y), f = (Y || years_()).find(x => x.y === y);
  if (f && f.st === 'ปิด') throw new Error('ปีการศึกษา ' + y + ' ปิดการบันทึกแล้ว (ปลดล็อกได้ที่ ข้อมูลหลัก > ปีการศึกษา)');
}
function lock_(fn) { const l = LockService.getScriptLock(); l.waitLock(30000); try { return fn(); } finally { l.releaseLock(); } }

/** Rewrite Data in one pass. fn(row) → null = delete, true = changed (mutate row), falsy = unchanged */
function rewriteData_(fn) {
  const s = sh_('Data'), n = s.getLastRow(); if (n < 2) return 0;
  const rng = s.getRange(2, 1, n - 1, COLS.length), v = rng.getValues(), out = []; let ch = 0;
  v.forEach(r => {
    if (r[0] === '') return;
    r[4] = d_(r[4]); r[5] = t_(r[5]); r[6] = t_(r[6]);
    const x = fn(r); if (x === null) { ch++; return; } if (x) ch++; out.push(r);
  });
  if (!ch) return 0;
  rng.clearContent();
  if (out.length) { s.getRange(2, 5, out.length, 3).setNumberFormat('@'); s.getRange(2, 1, out.length, COLS.length).setValues(out); }
  return ch;
}
function write_(s, row, vals) {
  s.getRange(row, 5, vals.length, 3).setNumberFormat('@');
  s.getRange(row, 1, vals.length, COLS.length).setValues(vals);
}

/* ---------- setup (idempotent, safe to re-run) ---------- */
function setupSheet() {
  const ss = SS();
  Object.keys(M).concat(['Settings', 'Log']).forEach(k => {
    const def = M[k] || { sh: k, head: k === 'Settings' ? ['key', 'value'] : ['เวลา', 'ผู้ใช้', 'การกระทำ', 'รายละเอียด'] };
    let s = sh_(def.sh); if (!s) s = ss.insertSheet(def.sh);
    s.getRange(1, 1, 1, def.head.length).setValues([def.head]).setFontWeight('bold'); s.setFrozenRows(1);
  });
  sh_('Data').getRange('E:G').setNumberFormat('@'); sh_('Data').setFrozenRows(1);
  sh_('Years').getRange('B:C').setNumberFormat('@');
  if (!sh_('Users')) ss.insertSheet('Users');
  sh_('Users').getRange(1, 1, 1, 5).setValues([['ชื่อผู้ใช้', 'รหัสผ่าน (hash)', 'บทบาท', 'ชื่อ', 'สถานะ']]).setFontWeight('bold'); sh_('Users').setFrozenRows(1);
  if (!rows_('Users').length) {
    const ah = rows_('Settings').find(r => r[0] === 'ADMIN_PASS_HASH'), au = rows_('Settings').find(r => r[0] === 'ADMIN_USER');
    sh_('Users').appendRow([au ? String(au[1]) : 'admin', ah ? String(ah[1]) : hash_('Rson@123'), 'admin', 'ผู้ดูแลระบบ', 'ใช้งาน']);
    sh_('Users').appendRow(['exec', hash_('Exec@2569'), 'exec', 'ผู้บริหาร', 'ใช้งาน']);
  }
  const st = rows_('Settings');
  if (!st.some(r => r[0] === 'ADMIN_USER')) sh_('Settings').appendRow(['ADMIN_USER', 'admin']);
  if (!st.some(r => r[0] === 'ADMIN_PASS_HASH')) sh_('Settings').appendRow(['ADMIN_PASS_HASH', hash_('Rson@123')]);
  const pi = rows_('Settings').findIndex(r => r[0] === 'ADMIN_PIN'); if (pi >= 0) sh_('Settings').deleteRow(pi + 2);
  const D = rows_('Data');
  // fill status columns
  [['People', 4], ['Projects', 4]].forEach(([n, c]) => { const s = sh_(n), k = s.getLastRow(); if (k > 1) { const r = s.getRange(2, c, k - 1, 1), v = r.getValues().map(x => [x[0] || 'ใช้งาน']); r.setValues(v); } });
  if (!rows_('Branches').length) {
    const b = [...new Set(D.map(r => r[3]).concat(rows_('People').map(r => r[2])).filter(String))].sort();
    if (b.length) sh_('Branches').getRange(2, 1, b.length, 2).setValues(b.map(x => [x, 'ใช้งาน']));
  }
  if (!rows_('Years').length) {
    const ys = [...new Set(D.map(r => ay_(r[4], [])).filter(Boolean))].sort();
    const now = new Date(), cy = now.getFullYear() + 543 - (now.getMonth() < 7 ? 1 : 0);
    if (ys.indexOf(cy) < 0) ys.push(cy);
    sh_('Years').getRange(2, 1, ys.length, 5).setValues(ys.map(y => [y, (y - 543) + '-08-01', (y - 542) + '-07-31', 'เปิด', '']));
  }
  setupForms();
  return 'ok';
}

/* ---------- accounts (sheet Users: username, SHA-256 hash, role admin|exec, name, status) · token 8 h ---------- */
function hash_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function setting_(k) { const r = rows_('Settings').find(x => x[0] === k); return r ? String(r[1]) : ''; }
function setSetting_(k, v) { const s = sh_('Settings'), i = rows_('Settings').findIndex(r => r[0] === k); if (i >= 0) s.getRange(i + 2, 2).setValue(v); else s.appendRow([k, v]); }
const ROLE_TH = { admin: 'ผู้ดูแลระบบ', exec: 'ผู้บริหาร' };
/* ---------- ประวัติการเข้าใช้งาน (ชีต LoginLog) ---------- */
const LOGIN_HEAD = ['เวลา', 'ประตู', 'ผู้ใช้ / อีเมล / รหัสบุคคล', 'ชื่อ', 'ผลลัพธ์', 'อุปกรณ์'];
const PORTAL_TH = { admin: 'ผู้ดูแลระบบ', exec: 'ผู้บริหาร', teacher: 'อาจารย์ (แดชบอร์ด)', form: 'อาจารย์ (แบบฟอร์ม)' };
function dev_(ua) {
  ua = String(ua || ''); if (!ua) return '-';
  const os = /iPhone|iPad|iPod/.test(ua) ? 'iOS' : /Android/.test(ua) ? 'Android' : /Windows/.test(ua) ? 'Windows' : /Mac OS/.test(ua) ? 'Mac' : /Linux|CrOS/.test(ua) ? 'Linux' : '';
  const br = /Edg\//.test(ua) ? 'Edge' : /CriOS|Chrome\//.test(ua) ? 'Chrome' : /FxiOS|Firefox\//.test(ua) ? 'Firefox' : /Safari\//.test(ua) ? 'Safari' : '';
  return [os, br].filter(Boolean).join(' · ') || '-';
}
function loginLog_(portal, user, name, result, ua) {
  try {
    let s = sh_('LoginLog');
    if (!s) { s = SS().insertSheet('LoginLog'); s.getRange(1, 1, 1, LOGIN_HEAD.length).setValues([LOGIN_HEAD]).setFontWeight('bold'); s.setFrozenRows(1); }
    s.appendRow([new Date(), PORTAL_TH[portal] || portal, String(user || '').slice(0, 120), String(name || ''), result, dev_(ua)]);
  } catch (e) { console.warn('loginLog: ' + e.message); }
}
/** ผู้ดูแลระบบ: ประวัติการเข้าใช้งานล่าสุด (สูงสุด 1,000 รายการ) */
function loginLogList(tok) {
  checkPin(tok); const s = sh_('LoginLog'); if (!s || s.getLastRow() < 2) return [];
  const n = s.getLastRow() - 1, k = Math.min(n, 1000);
  return s.getRange(n - k + 2, 1, k, 6).getValues().reverse().map(r => [r[0] instanceof Date ? Utilities.formatDate(r[0], tz_(), 'yyyy-MM-dd HH:mm:ss') : String(r[0]), r[1], r[2], r[3], r[4], r[5]]);
}
/** สร้างชีต Users อัตโนมัติถ้ายังไม่มี (ไม่ต้องรอรัน setupSheet) · ย้ายรหัส admin เดิมจาก Settings มาใช้ */
function ensureUsers_() {
  let s = sh_('Users'); if (s && s.getLastRow() >= 2) return;
  if (!s) s = SS().insertSheet('Users');
  s.getRange(1, 1, 1, 5).setValues([['ชื่อผู้ใช้', 'รหัสผ่าน (hash)', 'บทบาท', 'ชื่อ', 'สถานะ']]).setFontWeight('bold'); s.setFrozenRows(1);
  const ah = rows_('Settings').find(r => r[0] === 'ADMIN_PASS_HASH'), au = rows_('Settings').find(r => r[0] === 'ADMIN_USER');
  s.appendRow([au ? String(au[1]) : 'admin', ah ? String(ah[1]) : hash_('Rson@123'), 'admin', 'ผู้ดูแลระบบ', 'ใช้งาน']);
  s.appendRow(['exec', hash_('Exec@2569'), 'exec', 'ผู้บริหาร', 'ใช้งาน']);
}
function users_() { ensureUsers_(); return rows_('Users').filter(r => r[0] !== '').map(r => ({ u: String(r[0]).trim(), h: String(r[1]), role: String(r[2]), name: String(r[3] || ''), st: String(r[4] || 'ใช้งาน') })); }
/** portal = 'admin' | 'exec' — an account can only sign in through its own portal */
function login(user, pass, portal, ua) {
  Utilities.sleep(300);
  portal = portal === 'exec' ? 'exec' : 'admin';
  const acc = users_().find(x => x.u === String(user).trim());
  if (!acc || acc.h !== hash_(pass) || acc.st === 'ปิดใช้งาน') {
    loginLog_(portal, user, acc ? acc.name : '', !acc ? 'ไม่สำเร็จ: ไม่พบชื่อผู้ใช้' : acc.st === 'ปิดใช้งาน' ? 'ไม่สำเร็จ: บัญชีถูกปิด' : 'ไม่สำเร็จ: รหัสผ่านผิด', ua);
    throw new Error('ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง');
  }
  if (acc.role !== portal) { loginLog_(portal, acc.u, acc.name, 'ไม่สำเร็จ: เข้าผิดประตู (บัญชี' + ROLE_TH[acc.role] + ')', ua); throw new Error(portal === 'exec' ? 'บัญชีนี้ไม่ใช่บัญชีผู้บริหาร' : 'บัญชีนี้ไม่มีสิทธิ์ผู้ดูแลระบบ'); }
  loginLog_(portal, acc.u, acc.name, 'สำเร็จ', ua);
  const p = PROPS(), now = Date.now(), all = p.getProperties();
  Object.keys(all).forEach(k => { if (k.indexOf('tok_') === 0) { const v = sess_(all[k]); if (v.exp < now) p.deleteProperty(k); } });
  const tok = Utilities.getUuid(), exp = now + 8 * 3600 * 1000;
  p.setProperty('tok_' + tok, JSON.stringify({ exp, role: acc.role, u: acc.u }));
  const s = sh_('Log'); if (s) s.appendRow([new Date(), acc.u, 'เข้าสู่ระบบ (' + ROLE_TH[acc.role] + ')', '']);
  return { token: tok, exp, role: acc.role, user: acc.u, name: acc.name || acc.u };
}
function logout(tok) {
  const v = tok && PROPS().getProperty('tok_' + tok);
  if (v) { const o = sess_(v); loginLog_(o.role, o.u, '', 'ออกจากระบบ', ''); }
  PROPS().deleteProperty('tok_' + tok); return true;
}
function sess_(v) { try { const o = JSON.parse(v); if (o && o.exp) return o; } catch (e) { } return { exp: +v || 0, role: 'admin', u: 'admin' }; }
function who_(tok) {
  const v = tok && PROPS().getProperty('tok_' + tok), o = v ? sess_(v) : null;
  if (!o || o.exp < Date.now()) throw new Error('AUTH: กรุณาเข้าสู่ระบบใหม่');
  return o;
}
/** kept name for compatibility: every write function calls checkPin(token) → admin only */
function checkPin(tok) { const o = who_(tok); if (o.role !== 'admin') throw new Error(o.role === 'exec' ? 'บัญชีผู้บริหารดูข้อมูลได้อย่างเดียว แก้ไขไม่ได้' : 'AUTH: ไม่มีสิทธิ์ทำรายการนี้'); return true; }
function checkView(tok) { const o = who_(tok); if (o.role !== 'admin' && o.role !== 'exec') throw new Error('AUTH: ไม่มีสิทธิ์ดูข้อมูลส่วนนี้'); return o; }
function changePassword(tok, oldPass, newPass) {
  const o = who_(tok), list = users_(), i = list.findIndex(x => x.u === o.u);
  if (i < 0 || list[i].h !== hash_(oldPass)) throw new Error('รหัสผ่านเดิมไม่ถูกต้อง');
  if (String(newPass).length < 8) throw new Error('รหัสผ่านใหม่ต้องมีอย่างน้อย 8 ตัวอักษร');
  sh_('Users').getRange(i + 2, 2).setValue(hash_(newPass)); log_('เปลี่ยนรหัสผ่าน', o.u); return true;
}
function usersList(tok) { checkPin(tok); return users_().map(x => ({ u: x.u, role: x.role, name: x.name, st: x.st })); }
/** o = {u, name, role, st, pass?, isNew} */
function userSave(tok, o) {
  checkPin(tok); const me = who_(tok);
  const u = String(o.u || '').trim(); if (!/^[A-Za-z0-9._-]{3,30}$/.test(u)) throw new Error('ชื่อผู้ใช้ใช้ตัวอักษรอังกฤษ ตัวเลข . _ - (3–30 ตัว)');
  if (['admin', 'exec'].indexOf(o.role) < 0) throw new Error('เลือกบทบาท');
  const s = sh_('Users'), list = users_(), i = list.findIndex(x => x.u === u);
  if (o.isNew && i >= 0) throw new Error('ชื่อผู้ใช้นี้มีอยู่แล้ว');
  if (!o.isNew && i < 0) throw new Error('ไม่พบบัญชี');
  if (o.pass && String(o.pass).length < 8) throw new Error('รหัสผ่านต้องมีอย่างน้อย 8 ตัวอักษร');
  if (o.isNew && !o.pass) throw new Error('ตั้งรหัสผ่านเริ่มต้น');
  const st = o.st === 'ปิดใช้งาน' ? 'ปิดใช้งาน' : 'ใช้งาน';
  if (u === me.u && (o.role !== 'admin' || st !== 'ใช้งาน')) throw new Error('เปลี่ยนบทบาทหรือปิดบัญชีของตัวเองไม่ได้');
  const row = [u, o.pass ? hash_(o.pass) : list[i].h, o.role, String(o.name || '').trim(), st];
  if (i >= 0) s.getRange(i + 2, 1, 1, 5).setValues([row]); else s.appendRow(row);
  if (st === 'ปิดใช้งาน' || o.pass) { const p = PROPS(), all = p.getProperties(); Object.keys(all).forEach(k => { if (k.indexOf('tok_') === 0 && sess_(all[k]).u === u && u !== me.u) p.deleteProperty(k); }); }
  log_(o.isNew ? 'เพิ่มบัญชี' : 'แก้ไขบัญชี', u + ' · ' + ROLE_TH[o.role] + (o.pass ? ' · ตั้งรหัสผ่านใหม่' : '') + ' · ' + st); return true;
}
function userDelete(tok, u) {
  checkPin(tok); const me = who_(tok); if (u === me.u) throw new Error('ลบบัญชีของตัวเองไม่ได้');
  const list = users_(), i = list.findIndex(x => x.u === u); if (i < 0) throw new Error('ไม่พบบัญชี');
  if (list[i].role === 'admin' && list.filter(x => x.role === 'admin' && x.st !== 'ปิดใช้งาน').length < 2) throw new Error('ต้องมีผู้ดูแลระบบอย่างน้อย 1 บัญชี');
  sh_('Users').deleteRow(i + 2); log_('ลบบัญชี', u); return true;
}
/** rows = [[pid, email], …] — bulk set instructor e-mails (used for OTP) */
function importEmails(tok, rows) {
  checkPin(tok); const s = sh_('People'), n = s.getLastRow(); if (n < 2) return { updated: 0 };
  const map = {}, bad = []; rows.forEach(r => { const pid = String(r[0]).trim(), em = String(r[1] || '').trim().toLowerCase(); if (!pid) return; if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) bad.push(pid); else map[pid] = em; });
  const rng = s.getRange(2, 1, n - 1, 6), v = rng.getValues(); let c = 0;
  v.forEach(x => { const k = String(x[0]); if (k in map && x[5] !== map[k]) { x[5] = map[k]; c++; } }); rng.setValues(v);
  log_('นำเข้าอีเมลอาจารย์', c + ' คน'); return { updated: c, bad, notFound: Object.keys(map).filter(k => !v.some(x => String(x[0]) === k)) };
}

/** Run once from the editor: rebuilds Years (1 Aug – 31 Jul, correct พ.ศ.) from the dates in Data,
 *  keeps each year's status/note, drops years with no data, and recalculates ปีการศึกษา in Data. */
function fixYears() {
  const old = {}; years_().forEach(x => old[x.y] = x);
  const D = rows_('Data'), now = new Date(), cur = now.getFullYear() + 543 - (now.getMonth() < 7 ? 1 : 0);
  const ys = [...new Set(D.map(r => ay_(r[4], [])).filter(Boolean).concat([cur]))].sort();
  const s = sh_('Years'); if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, 5).clearContent();
  s.getRange('B:C').setNumberFormat('@');
  s.getRange(2, 1, ys.length, 5).setValues(ys.map(y => [y, (y - 543) + '-08-01', (y - 542) + '-07-31', old[y] ? old[y].st : 'เปิด', old[y] ? old[y].note : '']));
  const Y = years_(), n = rewriteData_(r => { const a = ay_(r[4], Y); if (a === r[13]) return; r[13] = a; return true; });
  log_('ซ่อมปีการศึกษา', ys.join(', ') + ` (ปรับข้อมูล ${n} รายการ)`);
  return 'ปีการศึกษา: ' + ys.join(', ') + ' · ปรับข้อมูล ' + n + ' รายการ';
}
/* ---------- read (ต้องเข้าสู่ระบบ: ผู้บริหารหรือ admin) ---------- */
function getData(tok) {
  const me = who_(tok), isAdm = me.role === 'admin';
  const EM = {}; if (isAdm) rows_('People').forEach(r => { if (r[0] !== '') EM[Number(r[0])] = String(r[5] || ''); });
  const P = rows_('People').filter(r => r[0] !== '').map(r => [Number(r[0]), r[1], r[2], r[3] || 'ใช้งาน', String(r[4] || '')]);
  const J = rows_('Projects').filter(r => r[0] !== '').map(r => [r[0], r[1], r[2] || '', r[3] || 'ใช้งาน', String(r[4] || ''), String(r[5] || ''), String(r[6] || '')]);
  const BS = rows_('Branches').filter(r => r[0] !== '').map(r => [r[0], r[1] || 'ใช้งาน']);
  const types = rows_('Types').filter(r => r[0] !== '').map(r => [r[0], r[1] || '']);
  const Y = years_().map(x => [x.y, x.s, x.e, x.st, x.note]);
  const pi = {}, ji = {}, bi = {}, ti = {};
  P.forEach((r, i) => pi[r[0]] = i); J.forEach((r, i) => ji[r[0]] = i);
  const B = BS.map(r => r[0]); B.forEach((b, i) => bi[b] = i);
  const T = types.map(r => r[0]); T.forEach((t, i) => ti[t] = i);
  const R = rows_('Data').filter(r => r[0] !== '').map(r => {
    const b = r[3]; if (bi[b] === undefined) { bi[b] = B.length; B.push(b); BS.push([b, 'ใช้งาน']); }
    if (pi[r[1]] === undefined) { pi[r[1]] = P.length; P.push([Number(r[1]), r[2], b, 'ใช้งาน']); }
    if (ji[r[8]] === undefined) { ji[r[8]] = J.length; J.push([r[8], r[11], r[9], 'ใช้งาน', '', '', '']); }
    if (ti[r[11]] === undefined) { ti[r[11]] = T.length; T.push(r[11]); types.push([r[11], '']); }
    return [Number(r[0]), pi[r[1]], ji[r[8]], d_(r[4]), t_(r[5]), t_(r[6]), Number(r[7]) || 0, r[12], bi[b], ti[r[11]], r[10]];
  });
  const AL = {}; rows_('Data').forEach(r => { if (r[0] === '') return; const i = pi[r[1]]; (AL[i] || (AL[i] = new Set())).add(String(r[2])); });
  P.forEach((p, i) => { const s = new Set(String(p[4] || '').split('|').filter(Boolean)); if (AL[i]) AL[i].forEach(n => s.add(n)); s.delete(p[1]); p[4] = [...s].join('|'); });  // ชื่ออื่น/ชื่อเดิม (ไว้ค้นหาและจับคู่ PS17)
  if (isAdm) P.forEach(p => p[5] = EM[p[0]] || '');
  const TH = {}; thAll_().forEach(e => { const i = pi[e[0]]; if (i === undefined) return; (TH[i] || (TH[i] = [])).push([e[2], e[1], e[3], e[4], e[5]]); });
  Object.keys(TH).forEach(i => TH[i].sort((x, y) => x[0].localeCompare(y[0])));
  if (me.role === 'teacher') {  // อาจารย์: ส่งเฉพาะแถวของตัวเอง (กรองที่เซิร์ฟเวอร์)
    const own = P.findIndex(p => String(p[0]) === String(me.pid)), jm = {}, J2 = [];
    const R2 = own < 0 ? [] : R.filter(r => r[1] === own).map(r => { const x = r.slice(); if (jm[x[2]] === undefined) { jm[x[2]] = J2.length; J2.push(J[x[2]]); } x[2] = jm[x[2]]; x[1] = 0; return x; });
    const pp = person_(me.pid) || {}, P2 = [own >= 0 ? P[own] : [Number(me.pid), pp.name || '', pp.branch || '', 'ใช้งาน', '']];
    return JSON.stringify({ P: P2, J: J2, B, BS, T, R: R2, types, Y, TH: own >= 0 && TH[own] ? { 0: TH[own] } : {}, ver: getVersion(), me: { role: 'teacher', u: me.u, pid: me.pid } });
  }
  return JSON.stringify({ P, J, B, BS, T, R, types, Y, TH, ver: getVersion(), me: { role: me.role, u: me.u } });
}
function getLog(pin) { checkPin(pin); return JSON.stringify(rows_('Log').slice(-300).reverse().map(r => [Utilities.formatDate(new Date(r[0]), tz_(), 'yyyy-MM-dd HH:mm'), r[1], r[2], r[3]])); }

/* ---------- records ---------- */
function toRow_(o, Y) {
  const date = d_(o.date);
  return [o.id, Number(o.pid), o.name, o.branch, date, o.start || '', o.end || '', Number(o.hours) || 0,
    o.project, o.owner || '', o.fy || fy_(date), o.type, o.status || 'บันทึกใหม่', ay_(date, Y)];
}
function upsertMasters_(list) {
  const ps = sh_('People'), js = sh_('Projects'), bs = sh_('Branches');
  const pm = {}, jm = {}, bm = {};
  rows_('People').forEach((r, i) => pm[r[0]] = i + 2); rows_('Projects').forEach(r => jm[r[0]] = 1); rows_('Branches').forEach(r => bm[r[0]] = 1);
  const newP = [], newJ = [], newB = [];
  list.forEach(o => {
    if (pm[o.pid] > 0) ps.getRange(pm[o.pid], 2, 1, 2).setValues([[o.name, o.branch]]);
    else if (!pm[o.pid]) { pm[o.pid] = -1; newP.push([Number(o.pid), o.name, o.branch, 'ใช้งาน']); }
    if (!jm[o.project]) { jm[o.project] = 1; newJ.push([o.project, o.type, o.owner || '', 'ใช้งาน']); }
    if (!bm[o.branch]) { bm[o.branch] = 1; newB.push([o.branch, 'ใช้งาน']); }
  });
  if (newP.length) ps.getRange(ps.getLastRow() + 1, 1, newP.length, 4).setValues(newP);
  if (newJ.length) js.getRange(js.getLastRow() + 1, 1, newJ.length, 4).setValues(newJ);
  if (newB.length) bs.getRange(bs.getLastRow() + 1, 1, newB.length, 2).setValues(newB);
}
/* ---------- ทะเบียนโครงการ: ต้องเลือกจาก Projects (ชื่อหลัก หรือชื่ออื่นที่เก็บไว้) ---------- */
function pjKey_(s) { return String(s || '').trim().replace(/^(ชื่อ)?\s*โครงการ/, '').replace(/[\s:.\/,\-–"“”‘’'()]/g, '').toLowerCase(); }
function pjMap_() {
  const m = {}; rows_('Projects').forEach(r => { if (r[0] === '') return; [r[0]].concat(String(r[6] || '').split('|')).forEach(n => { const k = pjKey_(n); if (k && !m[k]) m[k] = r; }); });
  return m;
}
/** ชื่อโครงการ → ชื่อหลักใน Projects · ไม่พบ = error (ไม่สร้างโครงการใหม่จากการพิมพ์เอง) */
function pjResolve_(list) {
  const m = pjMap_(), bad = [];
  list.forEach(o => { const r = m[pjKey_(o.project)]; if (!r) { if (bad.indexOf(o.project) < 0) bad.push(o.project); return; } o.project = r[0]; if (!o.type) o.type = r[1]; if (!o.owner) o.owner = r[2] || ''; });
  if (bad.length) throw new Error('ไม่พบโครงการในข้อมูลหลัก (เพิ่มที่ ข้อมูลหลัก › โครงการ ก่อน): ' + bad.slice(0, 5).join(' · ') + (bad.length > 5 ? ` และอีก ${bad.length - 5} ชื่อ` : ''));
}
function pjCode_() { const n = rows_('Projects').map(r => +(String(r[4] || '').match(/^FP(\d+)$/) || [0, 0])[1]); return 'FP' + String(Math.max(0, ...n) + 1).padStart(3, '0'); }

function nextId_() {
  const s = sh_('Data'), n = s.getLastRow(); if (n < 2) return 1;
  return Math.max.apply(null, s.getRange(2, 1, n - 1, 1).getValues().map(r => Number(r[0]) || 0)) + 1;
}
function find_(id) { return sh_('Data').getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext(); }

function saveRecord(o, pin) {
  checkPin(pin);
  if (!o.pid || !o.name || !o.branch || !o.date || !o.project) throw new Error('กรอกข้อมูลที่จำเป็นให้ครบ');
  pjResolve_([o]); if (!o.type) throw new Error('กรอกข้อมูลที่จำเป็นให้ครบ');
  const s = sh_('Data'), Y = years_(), isNew = !o.id; locked_(o.date, Y);
  const res = lock_(() => {
    let row;
    if (o.id) {
      const f = find_(o.id); if (!f) throw new Error('ไม่พบรายการ ID ' + o.id);
      locked_(s.getRange(f.getRow(), 5).getValue(), Y);
      row = toRow_(o, Y); write_(s, f.getRow(), [row]);
    } else { o.id = nextId_(); row = toRow_(o, Y); write_(s, s.getLastRow() + 1, [row]); }
    upsertMasters_([o]); return { id: o.id, ay: row[13], fy: row[10] };
  });
  log_(isNew ? 'เพิ่มรายการ' : 'แก้ไขรายการ', `ID ${res.id} ${o.name} ${o.date} ${o.hours} ชม.`);
  return res;
}
function deleteRecord(id, pin) {
  checkPin(pin);
  return lock_(() => {
    const f = find_(id); if (!f) throw new Error('ไม่พบรายการ');
    const r = sh_('Data').getRange(f.getRow(), 1, 1, COLS.length).getValues()[0];
    locked_(r[4]); sh_('Data').deleteRow(f.getRow());
    log_('ลบรายการ', `ID ${id} ${r[2]} ${d_(r[4])} ${r[7]} ชม.`); return true;
  });
}
function importRows(list, pin) {
  checkPin(pin);
  const Y = years_(); list.forEach(o => locked_(o.date, Y)); pjResolve_(list);
  return lock_(() => {
    const s = sh_('Data'); let id = nextId_(); const first = id;
    write_(s, s.getLastRow() + 1, list.map(o => { o.id = id++; return toRow_(o, Y); }));
    upsertMasters_(list); log_('นำเข้าข้อมูล', `${list.length} รายการ (ID ${first}–${id - 1})`);
    return { count: list.length, firstId: first };
  });
}

/** Bulk rename (e.g. sync titles from PS17.1): list = [{pid, name}] → People + every Data row of that person */
function renamePeople(tok, list) {
  checkPin(tok);
  const map = {}; list.forEach(x => { const n = String(x.name || '').replace(/\s+/g, ' ').trim(); if (x.pid && n) map[String(x.pid)] = n; });
  if (!Object.keys(map).length) throw new Error('ไม่มีรายชื่อที่จะเปลี่ยน');
  return lock_(() => {
    const s = sh_('People'), n = s.getLastRow(); let people = 0;
    if (n > 1) { const r = s.getRange(2, 1, n - 1, 5), v = r.getValues(); v.forEach(x => { const k = String(x[0]); if (map[k] && x[1] !== map[k]) { x[4] = addAlias_(x[4], x[1], map[k]); x[1] = map[k]; people++; } }); r.setValues(v); }
    const rows = rewriteData_(r => { const k = String(r[1]); if (!map[k] || r[2] === map[k]) return; r[2] = map[k]; return true; });
    log_('เปลี่ยนชื่อตาม PS17.1', `${people} คน · ${rows} รายการ`);
    return { people, rows };
  });
}

/* ---------- master data: add / edit / delete ---------- */
function usage(kind, key) {
  const Y = years_(), c = M[kind].col;
  return rows_('Data').filter(r => kind === 'year' ? ay_(r[4], Y) === Number(key) : String(r[c]) === String(key)).length;
}

/** o = field array in sheet order; oldKey = '' for new; opt = {cascadeBranch, cascadeType, cascadeOwner} */
function saveMaster(kind, oldKey, o, pin, opt) {
  checkPin(pin); opt = opt || {};
  const m = M[kind]; if (!m) throw new Error('ประเภทข้อมูลไม่ถูกต้อง');
  o = o.map(v => typeof v === 'string' ? v.trim() : v);
  if (o[0] === '' || o[0] == null) throw new Error('กรอก' + m.head[0]);
  if (kind === 'person') { o[0] = Number(o[0]); if (!o[1] || !o[2]) throw new Error('กรอกชื่อและสาขา'); }
  if (kind === 'project' && !o[1]) throw new Error('เลือกประเภทโครงการ');
  if (kind === 'project') { while (o.length < 7) o.push(undefined); o[5] = o[5] === undefined ? undefined : String(o[5] || '').split(/[^0-9]+/).filter(y => /^25\d\d$/.test(y)).join(','); }
  if (kind === 'year') {
    o[0] = Number(o[0]); if (!(o[0] > 2500)) throw new Error('ปีการศึกษาต้องเป็น พ.ศ. เช่น 2570');
    o[1] = (o[0] - 543) + '-08-01'; o[2] = (o[0] - 542) + '-07-31';
    if (!o[1] || !o[2] || o[1] > o[2]) throw new Error('ช่วงวันที่ไม่ถูกต้อง');
    const clash = years_().find(x => x.y !== Number(oldKey) && x.y !== o[0] && !(o[2] < x.s || o[1] > x.e));
    if (clash) throw new Error('ช่วงวันที่ทับกับปีการศึกษา ' + clash.y);
  }
  return lock_(() => {
    const s = sh_(m.sh), all = rows_(m.sh);
    const idx = oldKey === '' || oldKey == null ? -1 : all.findIndex(r => String(r[0]) === String(oldKey));
    if (oldKey !== '' && oldKey != null && idx < 0) throw new Error('ไม่พบ ' + m.label + ' เดิม');
    if (all.some((r, i) => i !== idx && String(r[0]) === String(o[0]))) throw new Error(m.label + ' "' + o[0] + '" มีอยู่แล้ว');
    const old = idx >= 0 ? all[idx] : null;
    if (kind === 'person') {
      o[4] = addAlias_(old ? old[4] : '', old ? old[1] : '', o[1]);  // เก็บชื่อเดิมอัตโนมัติ
      const em = o[5] === undefined ? (old ? String(old[5] || '') : '') : String(o[5] || '').trim().toLowerCase();
      if (em && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง');
      o[5] = em; o.length = 6;
    }
    if (kind === 'project') {
      [4, 5, 6].forEach(i => { if (o[i] === undefined) o[i] = old ? String(old[i] || '') : ''; });
      o[4] = String(o[4] || '').trim().toUpperCase() || pjCode_();
      if (all.some((r, i) => i !== idx && String(r[4] || '').toUpperCase() === o[4])) throw new Error('รหัสโครงการ "' + o[4] + '" มีอยู่แล้ว');
      o[6] = addAlias_(String(o[6] || '').split(/\n|\|/).map(x => x.trim()).filter(Boolean).join('|'), old ? old[0] : '', o[0]);  // เก็บชื่อเดิมไว้เป็นชื่ออื่น
      const k0 = pjKey_(o[0]), dup = all.find((r, i) => i !== idx && [r[0]].concat(String(r[6] || '').split('|')).some(n => pjKey_(n) === k0));
      if (dup) throw new Error('ชื่อนี้ตรงกับโครงการ "' + dup[0] + '" อยู่แล้ว');
      o.length = 7;
    }
    if (idx >= 0) s.getRange(idx + 2, 1, 1, m.head.length).setValues([o]); else s.appendRow(o);
    let n = 0;
    if (old) {
      const renamed = String(old[0]) !== String(o[0]);
      if (kind === 'person' && (renamed || old[1] !== o[1] || (opt.cascadeBranch && old[2] !== o[2])))
        n = rewriteData_(r => { if (String(r[1]) !== String(old[0])) return; r[1] = o[0]; r[2] = o[1]; if (opt.cascadeBranch) r[3] = o[2]; return true; });
      if (kind === 'branch' && renamed) {
        n = rewriteData_(r => { if (r[3] !== old[0]) return; r[3] = o[0]; return true; });
        replaceCol_('People', 3, old[0], o[0]);
      }
      if (kind === 'project' && (renamed || (opt.cascadeType && old[1] !== o[1]) || (opt.cascadeOwner && old[2] !== o[2])))
        n = rewriteData_(r => { if (r[8] !== old[0]) return; r[8] = o[0]; if (opt.cascadeType) r[11] = o[1]; if (opt.cascadeOwner) r[9] = o[2]; return true; });
      if (kind === 'type' && renamed) {
        n = rewriteData_(r => { if (r[11] !== old[0]) return; r[11] = o[0]; return true; });
        replaceCol_('Projects', 2, old[0], o[0]);
      }
    }
    if (kind === 'year') { const Y = years_(); n = rewriteData_(r => { const a = ay_(r[4], Y); if (a === r[13]) return; r[13] = a; return true; }); }
    log_((old ? 'แก้ไข' : 'เพิ่ม') + m.label, (old ? old[0] + ' → ' : '') + o.join(' | ') + (n ? ` (ปรับข้อมูล ${n} รายการ)` : ''));
    return { updated: n };
  });
}
function addAlias_(list, oldName, newName) { const s = new Set(String(list || '').split('|').filter(Boolean)); if (oldName && oldName !== newName) s.add(oldName); s.delete(newName); return [...s].join('|'); }
function replaceCol_(sheet, col, from, to) {
  const s = sh_(sheet), n = s.getLastRow(); if (n < 2) return;
  const r = s.getRange(2, col, n - 1, 1), v = r.getValues(); let ch = 0;
  v.forEach(x => { if (x[0] === from) { x[0] = to; ch++; } }); if (ch) r.setValues(v);
}
function delMasterRow_(m, key) {
  const i = rows_(m.sh).findIndex(r => String(r[0]) === String(key)); if (i >= 0) sh_(m.sh).deleteRow(i + 2);
}

/** mode: 'only' (must be unused) | 'merge' (move records to target) | 'cascade' (delete records too) */
function deleteMaster(kind, key, mode, target, pin) {
  checkPin(pin);
  const m = M[kind]; if (!m) throw new Error('ประเภทข้อมูลไม่ถูกต้อง');
  return lock_(() => {
    const Y = years_(), used = usage(kind, key); let n = 0;
    if (kind === 'year' && Y.find(x => x.y === Number(key) && x.st === 'ปิด') && used) throw new Error('ปีนี้ปิดการบันทึกอยู่ ปลดล็อกก่อนลบ');
    if (mode === 'only' && used) throw new Error(`ยังมีข้อมูลใช้อยู่ ${used} รายการ — เลือก "ย้ายไป" หรือ "ลบพร้อมข้อมูล"`);
    if (kind === 'branch' && mode !== 'merge' && rows_('People').some(r => r[2] === key)) throw new Error('ยังมีอาจารย์อยู่ในสาขานี้ — ใช้ "ย้ายไปสาขาอื่น" หรือย้ายอาจารย์ก่อน');
    if (kind === 'type' && mode !== 'merge' && rows_('Projects').some(r => r[1] === key) && mode !== 'cascade') throw new Error('ยังมีโครงการในประเภทนี้');
    if (mode === 'merge') {
      if (kind === 'year') throw new Error('ปีการศึกษาย้ายข้อมูลไม่ได้ — ให้แก้ช่วงวันที่แทน');
      const t = rows_(m.sh).find(r => String(r[0]) === String(target));
      if (!t || String(target) === String(key)) throw new Error('เลือกปลายทางให้ถูกต้อง');
      if (kind === 'person') n = rewriteData_(r => { if (String(r[1]) !== String(key)) return; r[1] = t[0]; r[2] = t[1]; return true; });
      if (kind === 'branch') { n = rewriteData_(r => { if (r[3] !== key) return; r[3] = t[0]; return true; }); replaceCol_('People', 3, key, t[0]); }
      if (kind === 'project') {
        n = rewriteData_(r => { if (r[8] !== key) return; r[8] = t[0]; r[11] = t[1]; r[9] = t[2]; return true; });
        const src = rows_('Projects').find(r => String(r[0]) === String(key)) || [], ti = rows_('Projects').findIndex(r => String(r[0]) === String(target));
        let al = String(t[6] || ''); [key].concat(String(src[6] || '').split('|')).forEach(x => al = addAlias_(al, x, t[0]));  // ชื่อที่ถูกรวม → ชื่ออื่นของปลายทาง
        sh_('Projects').getRange(ti + 2, 7).setValue(al);
      }
      if (kind === 'type') { n = rewriteData_(r => { if (r[11] !== key) return; r[11] = t[0]; return true; }); replaceCol_('Projects', 2, key, t[0]); }
    }
    if (mode === 'cascade') {
      n = rewriteData_(r => (kind === 'year' ? ay_(r[4], Y) === Number(key) : String(r[m.col]) === String(key)) ? null : undefined);
      if (kind === 'type') { const js = rows_('Projects'); for (let i = js.length - 1; i >= 0; i--) if (js[i][1] === key) sh_('Projects').deleteRow(i + 2); }
    }
    delMasterRow_(m, key);
    log_('ลบ' + m.label, `${key} (${mode === 'merge' ? 'ย้ายไป ' + target : mode === 'cascade' ? 'ลบข้อมูล' : 'ไม่มีข้อมูล'} ${n} รายการ)`);
    return { affected: n };
  });
}

/** รวมชื่อโครงการตามชีต ProjectMap (เฉพาะแถวที่คอลัมน์ "ยืนยัน" มี ✓) — รันจาก Apps Script editor · สำรองไฟล์ก่อนรัน
 *  คอลัมน์: A ชื่อในระบบ(เดิม) | B ชื่อมาตรฐาน | C รหัสโครงการ | D ความมั่นใจ | E ปีการศึกษา | F ชม. | G รายการ | H ผู้รับผิดชอบ | I ประเภท | J ยืนยัน */
function applyProjectMap() {
  const mp = rows_('ProjectMap').filter(r => String(r[0]).trim() && String(r[1]).trim() && /✓|✔|^(y|yes|ok|1|true)$/i.test(String(r[9]).trim()));
  if (!mp.length) throw new Error('ไม่มีแถวที่ยืนยัน (ใส่ ✓ ในคอลัมน์ J ของชีต ProjectMap)');
  return lock_(() => {
    const ps = sh_('Projects'), head = M.project.head; ps.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    const nk = x => { x = String(x == null ? '' : x).trim(); return ['', 'NULL', '(ไม่ระบุโครงการ)'].indexOf(x) >= 0 ? 'NULL' : x; };  // แถวที่ไม่มีชื่อโครงการ
    const to = {}; mp.forEach(r => to[nk(r[0])] = r);
    const all = rows_('Projects'), keep = {}, std = {};
    mp.forEach(r => {
      const nm = String(r[1]).trim(), e = std[nm] || (std[nm] = { code: '', ays: new Set(), al: new Set(), type: '', owner: '' });
      if (String(r[2]).trim()) e.code = String(r[2]).trim().toUpperCase();
      String(r[4] || '').split(/[^0-9]+/).filter(y => /^25\d\d$/.test(y)).forEach(y => e.ays.add(y));
      if (String(r[0]).trim() !== nm && nk(r[0]) !== 'NULL') e.al.add(String(r[0]).trim());
      if (!e.type && r[8]) e.type = String(r[8]).trim(); if (!e.owner && r[7]) e.owner = String(r[7]).trim();
    });
    // ปรับ/สร้างแถวชื่อมาตรฐาน
    Object.keys(std).forEach(nm => {
      const e = std[nm], i = all.findIndex(r => String(r[0]).trim() === nm), old = i >= 0 ? all[i] : null;
      const src = all.filter(r => e.al.has(String(r[0]).trim()) || (nk(r[0]) === 'NULL' && to.NULL && String(to.NULL[1]).trim() === nm));
      src.forEach(r => String(r[6] || '').split('|').filter(Boolean).forEach(x => e.al.add(x)));
      String(old ? old[6] || '' : '').split('|').filter(Boolean).forEach(x => e.al.add(x)); e.al.delete(nm);
      const ays = new Set(String(old ? old[5] || '' : '').split(',').filter(Boolean).concat([...e.ays]));
      const row = [nm, (old && old[1]) || e.type || (src[0] || [])[1] || '', (old && old[2]) || e.owner || '', (old && old[3]) || 'ใช้งาน', e.code || (old && old[4]) || '', [...ays].sort().join(','), [...e.al].join('|')];
      if (!row[4]) row[4] = pjCode_();
      if (i >= 0) ps.getRange(i + 2, 1, 1, 7).setValues([row]); else ps.appendRow(row);
      keep[nm] = 1;
    });
    // แก้ชื่อใน Data
    const n = rewriteData_(r => { const m = to[nk(r[8])]; if (!m || String(m[1]).trim() === r[8]) return; r[8] = String(m[1]).trim(); return true; });
    // ลบแถวชื่อเดิมที่ถูกรวมแล้ว (ชื่อเดิมยังเก็บอยู่ในคอลัมน์ "ชื่ออื่น")
    const cur = rows_('Projects'); let del = 0;
    for (let i = cur.length - 1; i >= 0; i--) { const k = String(cur[i][0]).trim(); if (to[nk(k)] && !keep[k]) { ps.deleteRow(i + 2); del++; } }
    log_('รวมชื่อโครงการ (ProjectMap)', `${mp.length} ชื่อ → ${Object.keys(std).length} โครงการ · ปรับข้อมูล ${n} รายการ · ลบชื่อซ้ำ ${del}`);
    return { names: mp.length, projects: Object.keys(std).length, rows: n, removed: del };
  });
}

/* ---------- ย้ายรายการออกจาก Data ไปเก็บใน DataArchive (ไม่ลบทิ้ง · กู้คืนได้) ----------
 *  ชีต ArchiveList: A รหัสบุคคล | B วันที่ (yyyy-mm-dd) | C เวลาเริ่ม | D เวลาสิ้นสุด | E ชม. | F โครงการ | G เหตุผล
 *  รัน applyArchiveList() จาก Apps Script editor · 1 แถวในรายการ = ย้าย 1 รายการ (ข้อมูลซ้ำ 2 แถว ใส่ 1 แถว = ย้ายออก 1 เหลือ 1) */
const ARCH_HEAD = COLS.concat(['เหตุผลที่ย้ายออก', 'วันที่ย้าย', 'กู้คืน (ใส่ ✓ แล้วรัน restoreArchive)']);
function hm_(v) { const s = String(v == null ? '' : v).trim(); if (!s || /^null$/i.test(s)) return ''; const m = s.match(/^(\d{1,2}):(\d{2})/); return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : t_(v); }
function sameProj_(a, b, pm) { const ka = pjKey_(a), kb = pjKey_(b); if (ka === kb) return true; const ra = pm[ka], rb = pm[kb]; return !!(ra && rb && ra[0] === rb[0]); }
function applyArchiveList() {
  const L = rows_('ArchiveList').filter(r => String(r[0]).trim() !== '');
  if (!L.length) throw new Error('ชีต ArchiveList ว่าง');
  return lock_(() => {
    let A = sh_('DataArchive'); if (!A) { A = SS().insertSheet('DataArchive'); A.getRange(1, 1, 1, ARCH_HEAD.length).setValues([ARCH_HEAD]).setFontWeight('bold'); A.setFrozenRows(1); }
    const pm = pjMap_(), used = {}, moved = [], miss = [], done = [], aUsed = {};
    const av = A.getLastRow() > 1 ? A.getRange(2, 1, A.getLastRow() - 1, COLS.length).getValues() : [];  // ย้ายไว้แล้วจากรอบก่อน → ข้าม (รันซ้ำได้)
    const s = sh_('Data'), n = s.getLastRow(), v = n > 1 ? s.getRange(2, 1, n - 1, COLS.length).getValues() : [];
    L.forEach(l => {
      const pid = String(Number(l[0])), dt = d_(l[1]), st = hm_(l[2]), en = hm_(l[3]), h = Number(l[4]) || 0;
      const j = av.findIndex((r, k) => !aUsed[k] && String(Number(r[1])) === pid && d_(r[4]) === dt && hm_(r[5]) === st && hm_(r[6]) === en && Math.abs((Number(r[7]) || 0) - h) < 0.01 && sameProj_(r[8], l[5], pm));
      if (j >= 0) { aUsed[j] = 1; done.push(1); return; }  // ย้ายไว้แล้ว (ตรวจก่อน กันย้ายแถวซ้ำอีกแถวออกตอนรันซ้ำ)
      const i = v.findIndex((r, k) => !used[k] && r[0] !== '' && String(Number(r[1])) === pid && d_(r[4]) === dt && hm_(r[5]) === st && hm_(r[6]) === en && Math.abs((Number(r[7]) || 0) - h) < 0.01 && sameProj_(r[8], l[5], pm));
      if (i < 0) {
        miss.push(`${pid} ${dt} ${st}-${en} ${h} ชม. ${String(l[5]).slice(0, 40)}`); return; }
      used[i] = 1; const r = v[i].slice(); r[4] = d_(r[4]); r[5] = t_(r[5]); r[6] = t_(r[6]);
      moved.push(r.concat([String(l[6] || ''), Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'), '']));
    });
    if (miss.length) throw new Error(`หาไม่พบ ${miss.length} รายการ (ยังไม่ได้ย้ายอะไรเลย):\n` + miss.join('\n'));
    if (!moved.length) return { moved: 0, hours: 0, already: done.length };
    const ids = {}; moved.forEach(r => ids[r[0]] = 1);
    A.getRange(A.getLastRow() + 1, 1, moved.length, ARCH_HEAD.length).setValues(moved);
    const k = rewriteData_(r => ids[r[0]] ? null : undefined);
    log_('ย้ายรายการไปเก็บ (DataArchive)', `${k} รายการ · ${moved.reduce((t, r) => t + (Number(r[7]) || 0), 0)} ชม.`);
    return { moved: k, hours: moved.reduce((t, r) => t + (Number(r[7]) || 0), 0), already: done.length };
  });
}
/** กู้คืนแถวใน DataArchive ที่คอลัมน์ "กู้คืน" มี ✓ กลับเข้า Data (ID เดิม) */
function restoreArchive() {
  return lock_(() => {
    const A = sh_('DataArchive'); if (!A) throw new Error('ยังไม่มีชีต DataArchive');
    const all = rows_('DataArchive'), c = COLS.length + 2, back = [];
    for (let i = all.length - 1; i >= 0; i--) if (/✓|✔|^(y|yes|1|true)$/i.test(String(all[i][c]).trim())) { back.push(all[i].slice(0, COLS.length)); A.deleteRow(i + 2); }
    if (!back.length) throw new Error('ไม่มีแถวที่ใส่ ✓ ในคอลัมน์ กู้คืน');
    const s = sh_('Data'); write_(s, s.getLastRow() + 1, back.reverse());
    log_('กู้คืนจาก DataArchive', `${back.length} รายการ`); return { restored: back.length };
  });
}

/* ---------- ประวัติคำนำหน้า/ตำแหน่ง (TitleHistory) · รายการแต่ละแถวแสดงชื่อที่มีผล ณ วันที่ปฏิบัติงาน ---------- */
const TH_HEAD = ['รหัสบุคคล', 'ชื่อ (คำนำหน้า/ตำแหน่ง + ชื่อ นามสกุล)', 'มีผลตั้งแต่', 'เลขที่คำสั่ง/หมายเหตุ', 'บันทึกเมื่อ', 'โดย'];
function thSheet_() { let s = sh_('TitleHistory'); if (!s) { s = SS().insertSheet('TitleHistory'); s.getRange(1, 1, 1, TH_HEAD.length).setValues([TH_HEAD]).setFontWeight('bold'); s.setFrozenRows(1); s.getRange('C:C').setNumberFormat('@'); } return s; }
function thAll_() { return rows_('TitleHistory').filter(r => r[0] !== '' && String(r[1]).trim() !== '').map(r => [Number(r[0]), String(r[1]).trim(), d_(r[2]), String(r[3] || ''), r[4] ? Utilities.formatDate(new Date(r[4]), tz_(), 'yyyy-MM-dd HH:mm') : '', String(r[5] || '')]); }
function thPeople_(pid) {  // ชื่อใน People = รายการล่าสุดของประวัติ (ไม่แก้ชีต Data)
  const h = thAll_().filter(e => String(e[0]) === String(Number(pid))).sort((a, b) => a[2].localeCompare(b[2])); if (!h.length) return;
  const ps = sh_('People'), all = rows_('People'), i = all.findIndex(r => String(Number(r[0])) === String(Number(pid)));
  if (i >= 0 && String(all[i][1]) !== h[h.length - 1][1]) ps.getRange(i + 2, 2).setValue(h[h.length - 1][1]);
}
function titleSave(tok, pid, name, eff, note) {
  const o = checkPin(tok) || who_(tok); name = String(name || '').replace(/\s+/g, ' ').trim(); eff = d_(eff);
  if (!pid || !name) throw new Error('กรอกชื่อพร้อมคำนำหน้า/ตำแหน่ง');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(eff)) throw new Error('ระบุวันที่มีผล');
  return lock_(() => {
    if (thAll_().some(e => String(e[0]) === String(Number(pid)) && e[2] === eff)) throw new Error('มีรายการที่มีผลวันที่ ' + eff + ' อยู่แล้ว');
    const s = thSheet_(); s.appendRow([Number(pid), name, eff, String(note || ''), new Date(), o.u || 'admin']);
    thPeople_(pid); log_('เพิ่มประวัติตำแหน่ง', `${pid} · ${name} · มีผล ${eff}`); return true;
  });
}
function titleDelete(tok, pid, eff) {
  checkPin(tok); eff = d_(eff);
  return lock_(() => {
    const s = thSheet_(), all = rows_('TitleHistory'), i = all.findIndex(r => String(Number(r[0])) === String(Number(pid)) && d_(r[2]) === eff);
    if (i < 0) throw new Error('ไม่พบรายการ'); const nm = all[i][1]; s.deleteRow(i + 2);
    thPeople_(pid); log_('ลบประวัติตำแหน่ง', `${pid} · ${nm} · มีผล ${eff}`); return true;
  });
}
/** สร้างประวัติเริ่มต้นจากชื่อในชีต Data (ชื่อที่ใช้มากที่สุดในแต่ละปีการศึกษา) — รันครั้งเดียวจาก Apps Script editor · แก้/ลบรายการที่ไม่ถูกได้ในหน้าแอดมิน */
function seedTitleHistory() {
  const s = thSheet_(); if (s.getLastRow() > 1) throw new Error('ชีต TitleHistory มีข้อมูลแล้ว (ล้างก่อนถ้าต้องการสร้างใหม่)');
  const nz = x => String(x || '').replace(/\s+/g, ' ').replace(/\.\s+/g, '.').trim();
  const by = {}; rows_('Data').forEach(r => { if (r[0] === '') return; const d = d_(r[4]); if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return; const a = ay_(d); if (!a) return;
    const p = String(Number(r[1])), n = nz(r[2]); ((by[p] || (by[p] = {}))[a] || (by[p][a] = {}))[n] = ((by[p][a] || {})[n] || 0) + 1; });
  const ppl = {}; rows_('People').forEach(r => { if (r[0] !== '') ppl[String(Number(r[0]))] = nz(r[1]); });
  const out = [], now = new Date(), today = Utilities.formatDate(now, tz_(), 'yyyy-MM-dd');
  Object.keys(by).forEach(p => {
    let last = null; Object.keys(by[p]).map(Number).sort((a, b) => a - b).forEach(a => {
      const m = by[p][a], n = Object.keys(m).sort((x, y) => m[y] - m[x])[0];
      if (n !== last) { out.push([Number(p), n, (a - 543) + '-08-01', 'สร้างจากข้อมูลเดิม (ชื่อที่ใช้มากที่สุดในปีการศึกษา ' + a + ')', now, 'ระบบ']); last = n; }
    });
    if (ppl[p] && ppl[p] !== last) out.push([Number(p), ppl[p], today, 'ชื่อปัจจุบันในทะเบียนอาจารย์', now, 'ระบบ']);
  });
  if (out.length) s.getRange(2, 1, out.length, TH_HEAD.length).setValues(out);
  log_('สร้างประวัติตำแหน่งเริ่มต้น', `${out.length} รายการ · ${Object.keys(by).length} คน`); return { rows: out.length, people: Object.keys(by).length };
}
