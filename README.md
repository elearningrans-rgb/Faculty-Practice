# Faculty Practice · RSON (แอป PWA)

แบบฟอร์ม F-391 / F-413 / F-412 และแดชบอร์ดชั่วโมง Faculty Practice โรงเรียนพยาบาลรามาธิบดี
หน้าเว็บอยู่บน **GitHub Pages** (ติดตั้งเป็นแอปบนมือถือ/คอมได้) · ข้อมูลอยู่ใน **Google Sheet** ผ่าน **Apps Script** (`gas/`)

| ลิงก์ | ใช้สำหรับ |
|---|---|
| `https://<บัญชี>.github.io/<repo>/` | หน้าแรก แบบฟอร์ม (อาจารย์ทุกคน) · `?f=391` `?f=413` `?f=412` เปิดฟอร์มนั้นทันที |
| `.../dashboard.html?p=me` | อาจารย์ดูชั่วโมงของตัวเอง (อีเมล + OTP) |
| `.../dashboard.html?p=exec` | ผู้บริหาร (ดูอย่างเดียว) |
| `.../dashboard.html?p=admin` | ผู้ดูแลระบบ |

## ติดตั้งครั้งแรก
1. **Apps Script** — วางไฟล์ทั้งหมดในโฟลเดอร์ `gas/` (รวม `Api.gs`) → รัน `setupSheet` 1 ครั้ง
2. Deploy > New deployment > Web app · Execute as: **Me** · Who has access: **Anyone** → คัดลอก URL ที่ลงท้าย `/exec`
3. แก้ไฟล์ `config.js` ใส่ URL นั้น → commit
4. GitHub repo > Settings > Pages > Source: **Deploy from a branch** · Branch: `main` / `(root)` → Save
5. ในแดชบอร์ดผู้ดูแล เมนู แบบฟอร์ม > ตั้งค่า > ใส่ "ลิงก์แอป GitHub Pages" (ให้ลิงก์ในอีเมลชี้มาที่แอป)

## อัปเดตโค้ด
- แก้ไฟล์ใน `gas/` → วางใน Apps Script → Manage deployments > แก้ไข > **New version** (URL เดิม ไม่ต้องแก้ config.js)
- สร้างหน้าแอปใหม่จากไฟล์ `gas/`: `python3 tools/build_pages.py` (แก้ตัวแปร `SRC`/`OUT` ในไฟล์ให้ตรงเครื่อง) แล้ว commit

## ความปลอดภัย
- หน้าเว็บเรียกได้เฉพาะคำสั่งที่อยู่ในรายการ `API_FN` (`gas/Api.gs`) · สิทธิ์ตรวจที่ Apps Script ทุกคำสั่ง
- `setupSheet`, `fixYears`, `setupForms` เรียกจากเว็บไม่ได้ (รันจาก editor เท่านั้น)
- Service worker แคชเฉพาะหน้าเว็บและไอคอน ไม่แคชข้อมูลจาก Google Sheet
