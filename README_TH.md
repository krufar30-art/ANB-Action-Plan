# ANB School Action Plan — Render Edition

เว็บแอปต้นแบบสำหรับระบบแผนปฏิบัติการประจำปี โรงเรียนอนุบาลจอมบึง ปีการศึกษา ๒๕๖๙

## สถาปัตยกรรม
- Hosting: Render Web Service (Node.js + Express)
- Database: Google Sheets API
- Evidence files: Google Drive API
- Authentication: อีเมล/รหัสผ่าน, bcrypt password hash, JWT ใน HttpOnly cookie
- Roles: `admin`, `teacher`, `planner`, `deputy`, `director`
- Seed data: โครงการ ๑๓ โครงการ พร้อมงบประมาณเฉพาะรายการที่อ่านยืนยันได้จากเอกสาร

## ก่อน Deploy
1. สร้าง Google Cloud Project และเปิดใช้งาน Google Sheets API กับ Google Drive API
2. สร้าง Service Account และสร้าง JSON key (เก็บเป็นความลับ ห้าม commit ลง GitHub)
3. สร้าง Google Spreadsheet เปล่า 1 ไฟล์ แล้วแชร์ให้ Service Account email ด้วยสิทธิ์ Editor
4. สร้างโฟลเดอร์ Google Drive สำหรับเก็บหลักฐาน แล้วแชร์ให้ Service Account email ด้วยสิทธิ์ Editor
5. จด Spreadsheet ID จาก URL และ Folder ID จาก URL

เมื่อแอปเริ่มทำงานครั้งแรก จะสร้างแท็บ `Users`, `Projects`, `Activities`, `Expenses`, `KPIs`, `Logs` และหัวตารางให้อัตโนมัติ พร้อมเติมโครงการ ๑๓ โครงการ หากแท็บ Projects ยังไม่มีข้อมูล และสร้าง Admin เมื่อแท็บ Users ยังว่างและตั้งค่า ADMIN_EMAIL/ADMIN_PASSWORD แล้ว

## Deploy บน Render
1. แตก ZIP แล้วอัปโหลดโฟลเดอร์นี้เข้า GitHub repository
2. Render > New > Web Service > เลือก repository
3. Build Command: `npm install`
4. Start Command: `npm start`
5. เพิ่ม Environment Variables ตาม `.env.example`:
   - `NODE_ENV=production`
   - `JWT_SECRET` เป็นค่าสุ่มยาวอย่างน้อย 32 ตัวอักษร
   - `GOOGLE_SERVICE_ACCOUNT_JSON` เป็น JSON key ทั้งก้อน (วางเป็นค่า secret)
   - `GOOGLE_SHEET_ID` เป็น Spreadsheet ID
   - `GOOGLE_DRIVE_FOLDER_ID` เป็น Folder ID
   - `ADMIN_EMAIL`, `ADMIN_NAME`, `ADMIN_PASSWORD`
6. กด Deploy และตรวจสอบ `/health`

## รันในเครื่อง
```bash
npm install
cp .env.example .env
# กรอกค่าใน .env
npm start
```
เปิด `http://localhost:10000`

## สิทธิ์และ Workflow
- `teacher`: เข้าใช้งานและเสนอรายการโครงการ (ต้นแบบนี้ยังต้องเพิ่มการจำกัดข้อมูลตามเจ้าของโครงการ)
- `planner`: จัดการงานแผนและส่งออกรายงาน
- `deputy`: ตรวจสอบรายการ
- `director`: อนุมัติรายการ
- `admin`: ดูแลระบบ

## ข้อจำกัดสำคัญก่อนใช้จริง
นี่คือ Render migration starter ไม่ใช่ระบบ production ที่ผ่านการตรวจสอบแล้ว ต้องพัฒนาต่อและทดสอบก่อนใช้ข้อมูลจริง ได้แก่
- หน้าจอจัดการผู้ใช้และการกำหนดสิทธิ์ รวมถึงการเปลี่ยนรหัสผ่าน/ปิดบัญชี
- หน้าจอแก้ไขรายละเอียดโครงการ กิจกรรม และ KPI (ขณะนี้มีหน้า dashboard/บันทึกรายจ่าย/ส่งอนุมัติเป็นหลัก)
- การบังคับ workflow ให้ครูเสนอ → รองผู้อำนวยการตรวจสอบ → ผู้อำนวยการอนุมัติอย่างเคร่งครัด (ตัวอย่าง API ยังต้องเพิ่มการตรวจ role/state รายขั้น)
- การตรวจสอบสิทธิ์ระดับแถว, validation, audit log ที่ครอบคลุม, CSRF protection, backup และการทดสอบความปลอดภัย
- การสร้าง PDF ภาษาไทยต้องฝังฟอนต์ไทยในไฟล์ PDF; PDF endpoint ใน starter นี้ยังเป็นตัวอย่างและอาจไม่แสดงอักษรไทยถูกต้อง
- การอัปโหลดจำกัด 10 MB ต่อไฟล์; ควรตรวจชนิดไฟล์และนโยบายสิทธิ์ Drive เพิ่มเติม
- Render Free อาจ spin down เมื่อไม่มีการใช้งาน และไม่ควรเก็บข้อมูลถาวรบน filesystem ของ Render; ไฟล์หลักฐานเก็บใน Drive เท่านั้น

ห้ามเผยแพร่ Service Account JSON, JWT_SECRET หรือรหัสผ่าน Admin ใน GitHub หรือส่งต่อในแชตสาธารณะ
