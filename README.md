# บันทึกงาน พขร. / รถ (เวอร์ชัน Python + Supabase + Vercel)

เว็บแอปบันทึกวันทำงานของ พขร. สถานะรถ (หัว/หาง) ปฏิทิน แดชบอร์ด Driver ratio บัตรหมดอายุ
และแก้ไขข้อมูลคน/รถ — ย้ายมาจาก Google Apps Script เดิม (โค้ดเดิมเก็บไว้ที่ `original-apps-script/`)

## ทำงานอย่างไร

```
ผู้ใช้ ──► เว็บแอป (Vercel, Python Flask) ──► Supabase (ฐานข้อมูลหลัก: อ่าน/เขียนเร็ว)
                                     └──► Google Sheet เดิม (ส่งการแก้ไขตามไปให้อัตโนมัติ)
```

- **เปิดแอป / บันทึก** อ่านเขียนที่ Supabase จึงเร็วกว่าเดิมมาก
- **ทุกการบันทึก/แก้ไข** ถูกใส่คิวไว้ แล้วส่งไปแก้ใน Google Sheet ให้ทันทีเบื้องหลัง
  (ป้าย "Sheet: ✓ ตรงกัน / รอส่ง / ส่งไม่สำเร็จ" ที่หัวเว็บบอกสถานะ ถ้าส่งไม่สำเร็จข้อมูลไม่หาย กดป้ายเพื่อลองใหม่)
- **ปุ่ม ⬇ Excel** ดาวน์โหลดข้อมูลทั้งหมดเป็นไฟล์ .xlsx (เลือกช่วงวันที่ได้)
- **หน้า ⚙ ผู้ดูแล** (`/admin`) ดึงข้อมูลทั้งหมดจากชีตเข้าระบบ / ส่งรายการค้าง / ข้ามรายการที่ติด

---

## วิธีติดตั้ง (ทำครั้งเดียว)

### ขั้นที่ 1: สร้างฐานข้อมูล Supabase (ฟรี)
1. ไปที่ https://supabase.com → **Start your project** → สมัครด้วย GitHub
2. กด **New project** ตั้งชื่ออะไรก็ได้ ตั้ง **Database Password** (จดไว้!) เลือก Region **Southeast Asia (Singapore)**
3. รอสร้างเสร็จ แล้วกดปุ่ม **Connect** ด้านบน → แท็บ **Connection string** → เลือก **Transaction pooler**
4. คัดลอกข้อความที่ขึ้นต้นด้วย `postgresql://...:6543/postgres` แล้วแทน `[YOUR-PASSWORD]` ด้วยรหัสผ่านจากข้อ 2
   → นี่คือค่า **`DATABASE_URL`**

> ไม่ต้องสร้างตารางเอง แอปสร้างให้อัตโนมัติตอนเปิดครั้งแรก

### ขั้นที่ 2: สร้าง "บัญชีบริการ" Google ให้แอปแก้ชีตได้
1. ไปที่ https://console.cloud.google.com → ด้านบนกด **เลือกโปรเจกต์ → New Project** → ตั้งชื่อ → Create
2. ค้นหา **Google Sheets API** ในช่องค้นหาด้านบน → กด **Enable**
3. ไปที่เมนู **IAM & Admin → Service Accounts** → **Create service account** → ตั้งชื่อ (เช่น `people-car`) → Done
4. กดเข้าไปที่บัญชีที่สร้าง → แท็บ **Keys** → **Add key → Create new key → JSON** → จะได้ไฟล์ .json มา 1 ไฟล์
   (เก็บไฟล์นี้เป็นความลับ ห้ามอัปโหลดขึ้น GitHub)
5. เปิดไฟล์ .json ด้วย Notepad → คัดลอก **ข้อความทั้งหมด** → นี่คือค่า **`GOOGLE_SERVICE_ACCOUNT_JSON`**
6. ในไฟล์มีบรรทัด `"client_email": "xxx@xxx.iam.gserviceaccount.com"` → คัดลอกอีเมลนี้
7. เปิด Google Sheet เดิม → กด **แชร์** → วางอีเมลจากข้อ 6 → ให้สิทธิ์ **ผู้แก้ไข (Editor)** → ส่ง

### ขั้นที่ 3: นำขึ้น Vercel
1. ไปที่ https://vercel.com → สมัครด้วย GitHub
2. **Add New → Project** → เลือก repo `people-car-information` → **Import**
3. เปิดหัวข้อ **Environment Variables** แล้วเพิ่มทีละตัว (ดูตัวอย่างใน `.env.example`):

| ชื่อ | ใส่อะไร |
|---|---|
| `DATABASE_URL` | จากขั้นที่ 1 |
| `GOOGLE_SERVICE_ACCOUNT_JSON` | ข้อความทั้งไฟล์ .json จากขั้นที่ 2 |
| `SPREADSHEET_ID` | รหัสชีต (ส่วนในลิงก์ระหว่าง `/d/` กับ `/edit`) |
| `SECRET_KEY` | พิมพ์ตัวอักษรมั่วๆ ยาวๆ 40 ตัวขึ้นไป |
| `APP_USERS` | ผู้ใช้และรหัสผ่าน เช่น `admin:รหัส1,สาขา1:รหัส2,สาขา2:รหัส3` |
| `ADMIN_USERS` | ชื่อผู้ดูแล เช่น `admin` |
| `CRON_SECRET` | ตัวอักษรมั่วๆ อีกชุด (ใช้ส่งรายการค้างอัตโนมัติวันละครั้ง) |

4. กด **Deploy** รอ 1-2 นาที จะได้ลิงก์เว็บ เช่น `https://people-car-information.vercel.app`

### ขั้นที่ 4: นำข้อมูลเดิมเข้าระบบ
1. เปิดลิงก์เว็บ → เข้าสู่ระบบด้วยผู้ใช้ผู้ดูแล
2. กดปุ่ม **⚙** มุมขวาบน → กด **ดึงข้อมูลทั้งหมดจาก Google Sheet**
3. เสร็จแล้ว กลับหน้าหลัก ใช้งานได้เลย

---

## ใช้งานประจำวัน
- ใช้งานเหมือนเดิมทุกอย่าง (บันทึกวันทำงาน, สถานะรถ, ปฏิทิน, แดชบอร์ด, ข้อมูลคน/รถ)
- **ถ้าไปแก้ในชีตโดยตรง** (เช่น เรียงแถวใหม่ เพิ่มคอลัมน์ พิมพ์แก้ในชีต) ให้เข้าหน้า ⚙ แล้วกด
  "ดึงข้อมูลทั้งหมดจาก Google Sheet" เพื่อให้แอปเห็นข้อมูลล่าสุด
- **ถ้าป้ายขึ้น "Sheet: ส่งไม่สำเร็จ"** มักเป็นเพราะมีคนเรียงแถวในชีตระหว่างนั้น เข้าหน้า ⚙ ดูข้อความ
  แล้วเลือก "ข้ามรายการแรก" (ข้อมูลในแอปยังอยู่) หรือ "ดึงทับ"
- เพิ่ม/เปลี่ยนรหัสผ่านผู้ใช้: แก้ `APP_USERS` ใน Vercel → Settings → Environment Variables แล้ว Redeploy

---

## สำหรับนักพัฒนา

```
api/index.py        จุดเริ่มต้นบน Vercel
app/main.py         หน้าเว็บ + API (/api/call/<ชื่อฟังก์ชัน> แทน google.script.run)
app/service.py      ตรรกะหลัก (แปลงจาก Code.js) อ่าน/เขียน Supabase
app/sync.py         ดึงจากชีต / ส่งคิวไปชีต (Google Sheets API)
app/excel.py        สร้างไฟล์ Excel
templates/          หน้าเว็บ (มาจาก Index/App/Styles.html เดิม)
tests/              ทดสอบด้วย PostgreSQL จริง + Google Sheet จำลอง
```

รันในเครื่อง:
```bash
pip install -r requirements.txt pytest
export DATABASE_URL=postgresql://... APP_USERS=admin:1234 SECRET_KEY=dev
flask --app api/index.py run
TEST_DATABASE_URL=postgresql://.../ฐานข้อมูลทดสอบ pytest -q   # ⚠ ล้างฐานข้อมูลที่ระบุทุกครั้ง
```
