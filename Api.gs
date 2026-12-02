/** API สำหรับแอปบน GitHub Pages (PWA)
 *  หน้าเว็บส่ง POST (Content-Type: text/plain) body = {"fn":"ชื่อฟังก์ชัน","a":[อาร์กิวเมนต์]}
 *  ตอบกลับ {"v": ผลลัพธ์} หรือ {"e": "ข้อความผิดพลาด"}
 *  เรียกได้เฉพาะฟังก์ชันในรายการด้านล่าง · สิทธิ์ยังตรวจในแต่ละฟังก์ชันเหมือนเดิม (checkPin / checkView / OTP)
 */
const API_FN = {
  // บัญชีและข้อมูลแดชบอร์ด
  login, logout, changePassword, usersList, userSave, userDelete, importEmails, getData, getVersion, getLog,
  saveRecord, deleteRecord, importRows, renamePeople, saveMaster, deleteMaster, usage,
  // แบบฟอร์ม (ผู้กรอก)
  fpPublicInfo, fpBlank, fpRequestOtp, fpVerifyOtp, fpLogout, fpMine, fpGet, fpSave, fpUpload, fpRemoveFile, fpFile, fpWord, fpMyHours,
  // แบบฟอร์ม (ผู้บริหาร / ผู้ดูแล)
  fpAdminList, fpAdminGet, fpAdminWord, fpAdminFile, fpAdminSave, fpAdminStatus, fpAdminDelete, fpAdminUpload, fpAdminRemoveFile,
  fpAdminHistory, fpAdminRestore, fpSettingsSave,
  // แดชบอร์ดส่วนตัวของอาจารย์
  meRequestOtp, meVerifyOtp,
  // ประวัติการเข้าใช้งาน (ผู้ดูแลระบบ)
  loginLogList, titleSave, titleDelete
};
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}'), fn = String(req.fn || '');
    if (!Object.prototype.hasOwnProperty.call(API_FN, fn)) throw new Error('ไม่พบคำสั่ง ' + fn);
    out = { v: API_FN[fn].apply(null, Array.isArray(req.a) ? req.a : []) };
  } catch (err) { out = { e: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
