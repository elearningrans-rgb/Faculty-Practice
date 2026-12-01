/** ระบบแบบฟอร์ม F-391 / F-413 / F-412
 *  Sheets: Forms | FormHistory  ·  Settings: FORM_AY, ANNOUNCE, OPEN_391, OPEN_413, OPEN_412, ADMIN_EMAIL, FORM_FOLDER
 *  ผู้กรอกยืนยันตัวตนด้วย รหัสบุคคล + OTP ทางอีเมล (People คอลัมน์ F) → session 30 นาที
 */
const FORM_NAME = { '391': 'F-391 แบบเสนอแผนการปฏิบัติการพยาบาลของอาจารย์', '413': 'F-413 แผนและผลการปฏิบัติการพยาบาลรายบุคคล', '412': 'F-412 รายงานผลลัพธ์การปฏิบัติการพยาบาล' };
const FORM_HEAD = ['ID', 'แบบฟอร์ม', 'รหัสบุคคล', 'ชื่อ นามสกุล', 'สาขา', 'ปีการศึกษา', 'ชื่อเรื่อง', 'สถานะ', 'สร้างเมื่อ', 'แก้ไขล่าสุด', 'ส่งเมื่อ', 'ไฟล์แนบ', 'ข้อมูล', 'หมายเหตุจากผู้ดูแล'];
const FST = { draft: 'ร่าง', sent: 'ส่งแล้ว', back: 'ส่งกลับแก้ไข', done: 'รับเอกสารเซ็นแล้ว' };
const CACHE = () => CacheService.getScriptCache();

/* ---------- setup (เรียกจาก setupSheet หรือรันเองครั้งเดียว) ---------- */
function setupForms() {
  const ss = SS();
  [['Forms', FORM_HEAD], ['FormHistory', ['เวลา', 'ID', 'ผู้ทำรายการ', 'การกระทำ', 'ข้อมูลก่อนแก้']]].forEach(([n, h]) => {
    let s = sh_(n); if (!s) s = ss.insertSheet(n);
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold'); s.setFrozenRows(1);
  });
  const now = new Date(), ay = now.getFullYear() + 543 - (now.getMonth() < 7 ? 1 : 0);
  const def = { FORM_AY: ay, ANNOUNCE: '', OPEN_391: 'เปิด', OPEN_413: 'เปิด', OPEN_412: 'เปิด', ADMIN_EMAIL: Session.getEffectiveUser().getEmail(), APP_URL: '' };
  const st = rows_('Settings'); Object.keys(def).forEach(k => { if (!st.some(r => r[0] === k)) sh_('Settings').appendRow([k, def[k]]); });
  folder_(); return 'ok';
}
function folder_() {
  const id = setting_('FORM_FOLDER');
  if (id) try { return DriveApp.getFolderById(id); } catch (e) { }
  const f = DriveApp.createFolder('FP แบบฟอร์ม · ไฟล์แนบ (ห้ามแชร์สาธารณะ)'); setSetting_('FORM_FOLDER', f.getId()); return f;
}

/* ---------- helpers ---------- */
function fRows_() { const s = sh_('Forms'); if (!s || s.getLastRow() < 2) return []; return s.getRange(2, 1, s.getLastRow() - 1, FORM_HEAD.length).getValues(); }
function fFind_(id) { const r = fRows_(), i = r.findIndex(x => String(x[0]) === String(id)); if (i < 0) throw new Error('ไม่พบแบบฟอร์ม'); return { i, row: r[i], rn: i + 2 }; }
function fObj_(r, full) {
  const o = { id: String(r[0]), f: String(r[1]), pid: String(r[2]), name: r[3], branch: r[4], ay: String(r[5]), title: r[6], st: r[7], created: iso_(r[8]), updated: iso_(r[9]), sent: iso_(r[10]), files: jp_(r[11], []), note: r[13] || '' };
  if (full) o.data = jp_(r[12], {}); return o;
}
/** ลิงก์ในอีเมล: ใช้ลิงก์แอป GitHub Pages ถ้าตั้งไว้ (Settings: APP_URL) ไม่งั้นใช้ลิงก์ Apps Script */
function appUrl_() { return setting_('APP_URL') || ScriptApp.getService().getUrl(); }
function iso_(v) { return v instanceof Date ? Utilities.formatDate(v, tz_(), "yyyy-MM-dd'T'HH:mm") : String(v || ''); }
function jp_(s, d) { try { return s ? JSON.parse(s) : d; } catch (e) { return d; } }
function person_(pid) { const r = rows_('People').find(x => String(x[0]) === String(pid).trim()); return r ? { pid: String(r[0]), name: String(r[1]), branch: String(r[2]), st: String(r[3] || 'ใช้งาน'), email: String(r[5] || '').trim() } : null; }
function mask_(em) { const [u, d] = em.split('@'); return u.slice(0, 2) + '•••' + (u.length > 4 ? u.slice(-1) : '') + '@' + d; }
function fHist_(id, by, act, before) { sh_('FormHistory').appendRow([new Date(), id, by, act, before ? JSON.stringify(before).slice(0, 49000) : '']); }
function title_(f, d) { return String((f === '412' ? d.project : f === '391' ? (d.title || d.activity) : 'แผนและผลรายบุคคล ปี ' + (d.ay || '')) || '').slice(0, 200); }
function mail_(to, subj, html) { if (!to) return; try { MailApp.sendEmail({ to, subject: subj, htmlBody: html, name: 'FP Forms · RSON' }); } catch (e) { console.warn('mail: ' + e.message); } }
function docName_(f, d, who) { return ('F-' + f + '_' + (who || '').replace(/\s+/g, '') + '_' + (d.ay || '')).replace(/[\\/:*?"<>|]/g, '') + '.docx'; }

/* ---------- public ---------- */
function fpPublicInfo() {
  const r = fRows_(), ay = setting_('FORM_AY');
  const cnt = {}; ['391', '413', '412'].forEach(f => cnt[f] = r.filter(x => String(x[1]) === f && String(x[5]) === String(ay) && x[7] !== FST.draft).length);
  return { ay, announce: setting_('ANNOUNCE'), open: { '391': setting_('OPEN_391') !== 'ปิด', '413': setting_('OPEN_413') !== 'ปิด', '412': setting_('OPEN_412') !== 'ปิด' }, cnt, people: rows_('People').filter(x => x[0] !== '' && x[3] !== 'ไม่ใช้งาน').length, names: FORM_NAME };
}
function fpBlank(f) { if (!TPL_BLANK[f]) throw new Error('ไม่พบแบบฟอร์ม'); return { b64: TPL_BLANK[f], name: FORM_NAME[f] + ' (ฟอร์มเปล่า).docx' }; }

/* ---------- OTP ---------- */
function fpRequestOtp(pid) {
  pid = String(pid || '').trim(); if (!/^\d{1,10}$/.test(pid)) throw new Error('กรอกรหัสบุคคลเป็นตัวเลข');
  const c = CACHE(); if (c.get('otplock_' + pid)) throw new Error('ขอรหัสผิดหลายครั้ง กรุณารอ 15 นาที');
  const p = person_(pid);
  if (!p || p.st === 'ไม่ใช้งาน') { Utilities.sleep(600); throw new Error('ไม่พบรหัสบุคคลนี้ในระบบ หรือยังไม่ได้ลงทะเบียน กรุณาติดต่อผู้ดูแลระบบ'); }
  if (!p.email) throw new Error('ยังไม่มีอีเมลของท่านในระบบ กรุณาติดต่อผู้ดูแลระบบเพื่อเพิ่มอีเมล');
  const old = jp_(c.get('otp_' + pid), null);
  if (old && Date.now() - old.sent < 60000) throw new Error('ส่งรหัสไปแล้ว ขอใหม่ได้ในอีก ' + Math.ceil((60000 - (Date.now() - old.sent)) / 1000) + ' วินาที');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  c.put('otp_' + pid, JSON.stringify({ h: hash_(code + pid), exp: Date.now() + 600000, tries: 0, sent: Date.now() }), 600);
  MailApp.sendEmail({
    to: p.email, name: 'FP Forms · RSON', subject: 'รหัสยืนยัน ' + code + ' · แบบฟอร์ม Faculty Practice',
    htmlBody: '<div style="font-family:Tahoma,sans-serif;max-width:480px"><p>เรียน ' + p.name + '</p><p>รหัสยืนยันตัวตนสำหรับระบบแบบฟอร์ม Faculty Practice ของท่านคือ</p><p style="font-size:30px;letter-spacing:8px;font-weight:bold;color:#4f46e5">' + code + '</p><p>รหัสนี้ใช้ได้ 10 นาที และใช้ได้ครั้งเดียว<br>หากท่านไม่ได้ขอรหัสนี้ โปรดเพิกเฉยต่ออีเมลฉบับนี้และแจ้งผู้ดูแลระบบ</p><p style="color:#888;font-size:12px">โรงเรียนพยาบาลรามาธิบดี · ระบบ Faculty Practice</p></div>'
  });
  return { name: p.name, email: mask_(p.email) };
}
function fpVerifyOtp(pid, code, ua) {
  pid = String(pid || '').trim();
  try { otpCheck_(pid, code); } catch (e) { const q = person_(pid); loginLog_('form', pid, q ? q.name : '', 'ไม่สำเร็จ: ' + e.message, ua); throw e; }
  const s = Utilities.getUuid(); CACHE().put('fs_' + s, pid, 1800);
  const p = person_(pid); loginLog_('form', pid, p.name, 'สำเร็จ', ua); return { stok: s, pid, name: p.name, branch: p.branch };
}
function otpCheck_(pid, code) {
  const c = CACHE(), o = jp_(c.get('otp_' + pid), null);
  if (!o || o.exp < Date.now()) throw new Error('รหัสหมดอายุ กรุณาขอรหัสใหม่');
  if (o.h !== hash_(String(code).trim() + pid)) {
    o.tries++; Utilities.sleep(400);
    if (o.tries >= 5) { c.remove('otp_' + pid); c.put('otplock_' + pid, '1', 900); throw new Error('ใส่รหัสผิด 5 ครั้ง ระบบล็อก 15 นาที'); }
    c.put('otp_' + pid, JSON.stringify(o), Math.max(1, Math.round((o.exp - Date.now()) / 1000)));
    throw new Error('รหัสไม่ถูกต้อง (เหลือ ' + (5 - o.tries) + ' ครั้ง)');
  }
  c.remove('otp_' + pid); return true;
}
function fs_(stok) {
  const c = CACHE(); let pid = stok && c.get('fs_' + stok);
  if (!pid && stok) { const v = PROPS().getProperty('tok_' + stok), o = v ? sess_(v) : null; if (o && o.role === 'teacher' && o.exp > Date.now()) return person_(o.pid); }
  if (!pid) throw new Error('AUTH: หมดเวลาใช้งาน กรุณายืนยันตัวตนด้วย OTP อีกครั้ง');
  c.put('fs_' + stok, pid, 1800); return person_(pid);
}
function fpLogout(stok) { CACHE().remove('fs_' + stok); return true; }

/* ---------- ผู้กรอก ---------- */
function fpMine(stok) { const p = fs_(stok); return fRows_().filter(r => String(r[2]) === p.pid).map(r => fObj_(r)).sort((a, b) => b.updated < a.updated ? -1 : 1); }
function fpGet(stok, id) { const p = fs_(stok), x = fFind_(id); if (String(x.row[2]) !== p.pid) throw new Error('ไม่มีสิทธิ์เปิดแบบฟอร์มนี้'); return fObj_(x.row, true); }
/** mode = 'draft' | 'submit' · id = '' สำหรับฟอร์มใหม่ */
function fpSave(stok, f, id, data, mode) {
  const p = fs_(stok); if (!FORM_NAME[f]) throw new Error('ไม่พบแบบฟอร์ม');
  return lock_(() => {
    data = data || {}; const ay = String(data.ay || setting_('FORM_AY')); data.ay = ay;
    const s = sh_('Forms'), now = new Date(), js = JSON.stringify(data);
    if (js.length > 48000) throw new Error('ข้อมูลยาวเกินไป กรุณาย่อข้อความบางส่วน');
    let x = null;
    if (id) { x = fFind_(id); if (String(x.row[2]) !== p.pid) throw new Error('ไม่มีสิทธิ์แก้ไขแบบฟอร์มนี้'); if (x.row[7] === FST.done) throw new Error('แบบฟอร์มนี้ถูกล็อกแล้ว (รับเอกสารเซ็นแล้ว) หากต้องแก้ไขกรุณาติดต่อผู้ดูแลระบบ'); }
    else {
      if (setting_('OPEN_' + f) === 'ปิด') throw new Error('แบบฟอร์มนี้ปิดรับชั่วคราว');
      if (f === '413') { const dup = fRows_().find(r => String(r[1]) === '413' && String(r[2]) === p.pid && String(r[5]) === ay); if (dup) throw new Error('ท่านมี F-413 ของปีการศึกษา ' + ay + ' แล้ว กรุณาเปิดจาก "ฟอร์มของฉัน"'); }
    }
    const st = mode === 'submit' ? FST.sent : (x && x.row[7] !== FST.draft ? x.row[7] : FST.draft);
    const fid = id || ('F' + f + '-' + Utilities.formatDate(now, tz_(), 'yyMMdd') + '-' + Utilities.getUuid().slice(0, 4).toUpperCase());
    const row = [fid, f, p.pid, p.name, p.branch, ay, title_(f, data), st, x ? x.row[8] : now, now, mode === 'submit' ? now : (x ? x.row[10] : ''), x ? x.row[11] : '[]', js, x ? x.row[13] : ''];
    if (x) { fHist_(fid, p.name, mode === 'submit' ? 'ส่ง/แก้ไขหลังส่ง' : 'บันทึกร่าง', jp_(x.row[12], {})); s.getRange(x.rn, 1, 1, row.length).setValues([row]); }
    else { s.appendRow(row); fHist_(fid, p.name, 'สร้าง', null); }
    bump_();
    if (mode === 'submit') {
      const url = appUrl_() + '?p=admin';
      mail_(setting_('ADMIN_EMAIL'), (x && x.row[10] ? '[แก้ไข] ' : '[ส่งใหม่] ') + 'F-' + f + ' · ' + p.name,
        '<div style="font-family:Tahoma,sans-serif"><p><b>' + p.name + '</b> (' + p.pid + ', ' + p.branch + ') ' + (x && x.row[10] ? 'แก้ไข' : 'ส่ง') + 'แบบฟอร์ม</p><p>' + FORM_NAME[f] + '<br>ปีการศึกษา ' + ay + '<br>เรื่อง: ' + (row[6] || '-') + '<br>รหัสแบบฟอร์ม: ' + fid + '</p><p><a href="' + url + '">เปิดระบบผู้ดูแล</a></p></div>');
    }
    return fObj_(row);
  });
}
function fpUpload(stok, id, name, mime, b64) {
  const p = fs_(stok), x = fFind_(id); if (String(x.row[2]) !== p.pid) throw new Error('ไม่มีสิทธิ์');
  if (x.row[7] === FST.done) throw new Error('แบบฟอร์มถูกล็อกแล้ว');
  return addFile_(x, name, mime, b64, p.name);
}
function fpRemoveFile(stok, id, fileId) {
  const p = fs_(stok), x = fFind_(id); if (String(x.row[2]) !== p.pid) throw new Error('ไม่มีสิทธิ์');
  if (x.row[7] === FST.done) throw new Error('แบบฟอร์มถูกล็อกแล้ว');
  return rmFile_(x, fileId, p.name);
}
function addFile_(x, name, mime, b64, by) {
  const ok = /^(application\/pdf|image\/(png|jpeg|jpg|gif|webp)|application\/(msword|vnd\.openxmlformats-officedocument\.(wordprocessingml\.document|spreadsheetml\.sheet|presentationml\.presentation)|vnd\.ms-excel))$/;
  if (!ok.test(mime)) throw new Error('รับเฉพาะ PDF รูปภาพ Word Excel PowerPoint');
  const bytes = Utilities.base64Decode(b64); if (bytes.length > 10 * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกิน 10 MB');
  const files = jp_(x.row[11], []); if (files.length >= 15) throw new Error('แนบได้สูงสุด 15 ไฟล์');
  const safe = String(name).replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  const file = folder_().createFile(Utilities.newBlob(bytes, mime, x.row[0] + '_' + safe));
  files.push({ id: file.getId(), name: safe, size: bytes.length, at: iso_(new Date()) });
  sh_('Forms').getRange(x.rn, 12).setValue(JSON.stringify(files)); fHist_(x.row[0], by, 'แนบไฟล์ ' + safe, null); bump_();
  return files;
}
function rmFile_(x, fileId, by) {
  const files = jp_(x.row[11], []), f = files.find(z => z.id === fileId); if (!f) throw new Error('ไม่พบไฟล์');
  try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) { }
  const rest = files.filter(z => z.id !== fileId);
  sh_('Forms').getRange(x.rn, 12).setValue(JSON.stringify(rest)); fHist_(x.row[0], by, 'ลบไฟล์ ' + f.name, null); bump_();
  return rest;
}
function file_(x, fileId) {
  if (!jp_(x.row[11], []).some(z => z.id === fileId)) throw new Error('ไม่พบไฟล์');
  const b = DriveApp.getFileById(fileId).getBlob(); return { b64: Utilities.base64Encode(b.getBytes()), name: b.getName().replace(/^[^_]+_/, ''), mime: b.getContentType() };
}
function fpFile(stok, id, fileId) { const p = fs_(stok), x = fFind_(id); if (String(x.row[2]) !== p.pid) throw new Error('ไม่มีสิทธิ์'); return file_(x, fileId); }
function word_(f, data, who) {
  const blob = fillDocx_(Utilities.newBlob(Utilities.base64Decode(TPL_FILL[f]), 'application/zip', 't.docx'), data, docName_(f, data, who));
  return { b64: Utilities.base64Encode(blob.getBytes()), name: docName_(f, data, who) };
}
function fpWord(stok, id) { const o = fpGet(stok, id); return word_(o.f, o.data, o.name); }
/** ชั่วโมงจริงจากแดชบอร์ด ของปีการศึกษา ay แยกตามโครงการ */
function fpMyHours(stok, ay) {
  const p = fs_(stok); ay = Number(ay || setting_('FORM_AY'));
  const m = {}; rows_('Data').forEach(r => { if (String(r[1]) === p.pid && ay_(r[4]) === ay) { const k = String(r[8] || '-'); m[k] = (m[k] || 0) + (Number(r[7]) || 0); } });
  return Object.keys(m).map(k => ({ project: k, hours: Math.ceil(Math.round(m[k] * 1000) / 500) / 2 })).sort((a, b) => b.hours - a.hours);
}

/* ---------- ผู้ดูแล / ผู้บริหาร ---------- */
function fpAdminList(tok) {
  checkView(tok); const r = fRows_(), ay = setting_('FORM_AY');
  const has = new Set(r.filter(x => String(x[1]) === '413' && String(x[5]) === String(ay) && x[7] !== FST.draft).map(x => String(x[2])));
  const missing = rows_('People').filter(x => x[0] !== '' && x[3] !== 'ไม่ใช้งาน' && !has.has(String(x[0]))).map(x => ({ pid: String(x[0]), name: x[1], branch: x[2], hasEmail: !!String(x[5] || '').trim() }));
  return { rows: r.map(x => fObj_(x)), missing, ay, settings: fpSettings_() };
}
function fpAdminGet(tok, id) { checkView(tok); return fObj_(fFind_(id).row, true); }
function fpAdminWord(tok, id) { checkView(tok); const o = fObj_(fFind_(id).row, true); return word_(o.f, o.data, o.name); }
function fpAdminFile(tok, id, fileId) { checkView(tok); return file_(fFind_(id), fileId); }
function fpAdminSave(tok, id, data) {
  checkPin(tok); return lock_(() => {
    const x = fFind_(id), js = JSON.stringify(data || {}); if (js.length > 48000) throw new Error('ข้อมูลยาวเกินไป');
    fHist_(id, who_(tok).u + ' (ผู้ดูแล)', 'แก้ไขโดยผู้ดูแล', jp_(x.row[12], {}));
    const s = sh_('Forms'); s.getRange(x.rn, 6, 1, 2).setValues([[String(data.ay || x.row[5]), title_(String(x.row[1]), data)]]); s.getRange(x.rn, 10).setValue(new Date()); s.getRange(x.rn, 13).setValue(js);
    bump_(); return fObj_(fFind_(id).row, true);
  });
}
/** st = ร่าง | ส่งแล้ว | ส่งกลับแก้ไข | รับเอกสารเซ็นแล้ว (ล็อก) · ปลดล็อก = เปลี่ยนเป็นสถานะอื่น */
function fpAdminStatus(tok, id, st, note) {
  checkPin(tok); if (Object.values(FST).indexOf(st) < 0) throw new Error('สถานะไม่ถูกต้อง');
  const x = fFind_(id), s = sh_('Forms');
  s.getRange(x.rn, 8).setValue(st); s.getRange(x.rn, 14).setValue(String(note || '')); s.getRange(x.rn, 10).setValue(new Date());
  fHist_(id, who_(tok).u + ' (ผู้ดูแล)', 'สถานะ: ' + x.row[7] + ' → ' + st + (note ? ' · ' + note : ''), null); bump_();
  if (st === FST.back || st === FST.done) {
    const p = person_(x.row[2]);
    if (p && p.email) mail_(p.email, (st === FST.back ? 'ขอให้แก้ไข ' : 'รับเอกสารแล้ว ') + 'F-' + x.row[1] + ' · ' + (x.row[6] || ''),
      '<div style="font-family:Tahoma,sans-serif"><p>เรียน ' + p.name + '</p><p>แบบฟอร์ม ' + FORM_NAME[x.row[1]] + ' (' + x.row[0] + ')<br>สถานะ: <b>' + st + '</b>' + (note ? '<br>หมายเหตุ: ' + note : '') + '</p><p><a href="' + appUrl_() + '">เปิดระบบแบบฟอร์ม → ฟอร์มของฉัน</a></p></div>');
  }
  return fObj_(fFind_(id).row);
}
function fpAdminDelete(tok, id) {
  checkPin(tok); return lock_(() => {
    const x = fFind_(id); fHist_(id, who_(tok).u + ' (ผู้ดูแล)', 'ลบแบบฟอร์ม', fObj_(x.row, true));
    jp_(x.row[11], []).forEach(f => { try { DriveApp.getFileById(f.id).setTrashed(true); } catch (e) { } });
    sh_('Forms').deleteRow(x.rn); bump_(); return true;
  });
}
function fpAdminUpload(tok, id, name, mime, b64) { checkPin(tok); return addFile_(fFind_(id), name, mime, b64, who_(tok).u + ' (ผู้ดูแล)'); }
function fpAdminRemoveFile(tok, id, fileId) { checkPin(tok); return rmFile_(fFind_(id), fileId, who_(tok).u + ' (ผู้ดูแล)'); }
function fpAdminHistory(tok, id) {
  checkView(tok); const s = sh_('FormHistory'); if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, 5).getValues().map((r, i) => ({ rn: i + 2, at: iso_(r[0]), id: String(r[1]), by: r[2], act: r[3], snap: !!r[4] })).filter(h => h.id === String(id)).reverse();
}
function fpAdminRestore(tok, id, rn) {
  checkPin(tok); const h = sh_('FormHistory').getRange(rn, 1, 1, 5).getValues()[0];
  if (String(h[1]) !== String(id) || !h[4]) throw new Error('ไม่พบข้อมูลย้อนหลัง');
  const d = jp_(h[4], null); if (!d) throw new Error('ข้อมูลย้อนหลังเสียหาย');
  return fpAdminSave(tok, id, d.data && d.f ? d.data : d);
}
function fpSettings_() { return { FORM_AY: setting_('FORM_AY'), ANNOUNCE: setting_('ANNOUNCE'), OPEN_391: setting_('OPEN_391') || 'เปิด', OPEN_413: setting_('OPEN_413') || 'เปิด', OPEN_412: setting_('OPEN_412') || 'เปิด', ADMIN_EMAIL: setting_('ADMIN_EMAIL'), APP_URL: setting_('APP_URL') }; }
function fpSettingsSave(tok, o) {
  checkPin(tok);
  if (o.ADMIN_EMAIL && !String(o.ADMIN_EMAIL).split(',').every(e => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e.trim()))) throw new Error('อีเมลผู้ดูแลไม่ถูกต้อง');
  if (!/^25\d\d$/.test(String(o.FORM_AY))) throw new Error('ปีการศึกษาไม่ถูกต้อง');
  if (o.APP_URL && !/^https:\/\/\S+$/.test(String(o.APP_URL).trim())) throw new Error('ลิงก์แอปต้องขึ้นต้นด้วย https://');
  Object.keys(fpSettings_()).forEach(k => { if (k in o) setSetting_(k, String(o[k]).trim()); });
  log_('ตั้งค่าแบบฟอร์ม', JSON.stringify(o).slice(0, 300)); return fpSettings_();
}

/* ---------- แดชบอร์ดส่วนตัวของอาจารย์: เข้าด้วยอีเมล + OTP (เห็นเฉพาะข้อมูลตัวเอง) ---------- */
function pidByEmail_(email) {
  email = String(email || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('กรอกอีเมลให้ถูกต้อง');
  const m = rows_('People').filter(r => r[0] !== '' && String(r[5] || '').trim().toLowerCase() === email && r[3] !== 'ไม่ใช้งาน');
  if (!m.length) { Utilities.sleep(600); throw new Error('ไม่พบอีเมลนี้ในระบบ กรุณาใช้อีเมลที่ลงทะเบียนไว้ หรือติดต่อผู้ดูแลระบบ'); }
  if (m.length > 1) throw new Error('อีเมลนี้ผูกกับอาจารย์มากกว่า 1 คน กรุณาติดต่อผู้ดูแลระบบ');
  return String(m[0][0]);
}
function meRequestOtp(email, ua) {
  try { const r = fpRequestOtp(pidByEmail_(email)); return { name: r.name, email: r.email }; }
  catch (e) { loginLog_('teacher', email, '', 'ไม่สำเร็จ (ขอ OTP): ' + e.message, ua); throw e; }
}
function meVerifyOtp(email, code, ua) {
  const pid = pidByEmail_(email);
  try { otpCheck_(pid, code); } catch (e) { loginLog_('teacher', email, (person_(pid) || {}).name, 'ไม่สำเร็จ: ' + e.message, ua); throw e; }
  loginLog_('teacher', email, (person_(pid) || {}).name, 'สำเร็จ', ua);
  const p = person_(pid), tok = Utilities.getUuid(), exp = Date.now() + 4 * 3600 * 1000;
  PROPS().setProperty('tok_' + tok, JSON.stringify({ exp, role: 'teacher', u: p.email, pid }));
  const s = sh_('Log'); if (s) s.appendRow([new Date(), p.email, 'เข้าดูแดชบอร์ดส่วนตัว (' + p.name + ')', '']);
  return { token: tok, exp, role: 'teacher', user: p.email, name: p.name, pid };
}
