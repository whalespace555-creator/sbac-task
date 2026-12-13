# คู่มือการติดตั้ง LINE Photo Stamp (Option A — เชื่อมตรงฐานข้อมูล SBAC เดิม)

ระบบ **LINE Photo Stamp (LIFF)** เวอร์ชันรวมฐานข้อมูลเดียวกับ **SBAC Task** ช่วยให้ช่างและหัวหน้างานถ่ายรูป/เลือกรูป, ดู **ภาพตัวอย่างที่ประทับตรา พ.ศ. + พิกัด + รหัสงานทันที (Live Preview)** และกดซูมเต็มจอได้ก่อนส่ง โดยส่งตรงเข้าสู่ Google Sheet (`MainTasks`, `SubTasks`, `TaskLogs`, `Attendance`, `PhotoStampLog`) และโฟลเดอร์ Google Drive ของแต่ละงานหลักโดยอัตโนมัติ ไม่ต้องส่งภาพเข้าอัลบั้มแยก

---

## จุดเด่นที่เชื่อมกับระบบเดิมโดยตรง
- **ดึงข้อมูลสด (Real-Time) จาก Google Sheet เดิม:** รายการ **งานหลัก (`MainTasks`)**, งานย่อยที่เปิดอยู่ (`SubTasks`), สถานที่ (`PRESET_LOCATIONS`), รายชื่อช่างที่ผูก LINE แล้ว (`Staff`) และทีมประจำ (`Teams`)
- **4 โหมดในหน้าเดียว:**
  1. `🔧 อัปเดตความก้าวหน้า` — เลือกงานย่อยที่เปิดอยู่แล้วเปลี่ยนสถานะ (ซ่อนปุ่ม `ปิดงาน`/`ยกเลิกงาน` สำหรับช่างอัตโนมัติ)
  2. `➕ เปิดงานใหม่` — เลือกจาก **งานหลักในฐานข้อมูลเดิม** หรือพิมพ์เพิ่มงานหลักใหม่ พร้อมเลือกสถานที่และมอบหมายทีมช่างได้เลย
  3. `🕒 ลงเวลาทำงาน` — มา / กลับ / ลาป่วย / ลากิจ / อื่นๆ บันทึกลงชีต `Attendance` + โฟลเดอร์ `00_ClockIn_ClockOut`
  4. `💰 เบิกเงิน/ซื้อของ` — ผูกกับงานหรือเบิกทั่วไป/เติมน้ำมัน (ซ่อนปุ่มอนุมัติ/โอนเงินสำหรับช่างอัตโนมัติ)
- **Live Stamped Preview + ซูมเต็มจอ:** แสดงรูปที่ประทับตรา พ.ศ. แบบ Timemark ทันทีที่เลือกรูป และแตะที่รูปเพื่อขยายเต็มจอก่อนกดส่ง
- **เก็บรูปลงโฟลเดอร์งานหลักเดิมอัตโนมัติ** และแสดงในแกลเลอรีของ Web App + รายงาน PDF ได้ทันที พร้อมบันทึกหลักฐานตรวจสอบ (SHA-256, EXIF, GPS, `TIME_GAP`) ลงชีต `PhotoStampLog`

---

## ทดลองดูภาพตัวอย่าง (Preview Mode) ได้ทันทีก่อนติดตั้ง
คุณสามารถดับเบิลคลิกเปิดไฟล์ `photostamp/index.html` ในเบราว์เซอร์ (Chrome / Edge) บนคอมพิวเตอร์หรือมือถือได้ทันที (หรือเปิด URL พร้อมต่อท้าย `?demo=1`)
- ระบบจะเข้าสู่ **โหมดทดลองตัวอย่าง (Preview Mode)** ด้วยข้อมูลจำลองอัตโนมัติเมื่อยังไม่ได้กรอก `LIFF_ID`
- ลองเลือกรูปถ่าย → เปลี่ยนโหมด / เปลี่ยนสถานะ / เปลี่ยนงานหลัก → ดูภาพที่ประทับตรา พ.ศ. อัปเดตแบบสดๆ และแตะรูปเพื่อขยายเต็มจอได้เลย

---

## ขั้นตอนการติดตั้งใช้งานจริง (6 ขั้นตอน)

### ขั้นตอนที่ 1: อัปเดตโค้ดใน Google Apps Script โปรเจกต์ SBAC เดิม
*(ใช้โปรเจกต์ Google Sheet + Apps Script เดิม ไม่ต้องสร้างชีตหรือโปรเจกต์ใหม่)*

1. เปิด Google Sheet ระบบงานเดิม → เมนู **Extensions (ส่วนขยาย) → Apps Script**
2. เพิ่มไฟล์สคริปต์ใหม่กด `+` → **Script** ตั้งชื่อ **`PhotoStampApi`** แล้วคัดลอกโค้ดทั้งหมดจาก `gas_project/PhotoStampApi.gs` มาวาง
3. อัปเดตโค้ดในไฟล์เดิมให้เป็นเวอร์ชันล่าสุด:
   - `gas_project/Code.gs` (เพิ่ม `?health=1` และคีย์ตั้งค่า LIFF)
   - `gas_project/LineBot.gs` (เชื่อมต่อ `psAction` ใน `doPost` และปุ่มเปิดกล้อง LIFF ใน `เมนู`)
   - `gas_project/Index.html` (เพิ่มช่องกรอก `LINE Login Channel ID` และ `Photo Stamp LIFF ID` ในหน้าตั้งค่า)
4. กดบันทึก (**Ctrl+S**)
5. กด **Deploy → Manage deployments → กดรูปดินสอ (Edit) → Version: `New version` → Deploy**
   *(ใช้การ Edit เพื่อคง URL `/exec` เดิมไว้ ไม่ต้องเปลี่ยน Webhook ใน LINE OA)*
6. ทดสอบเปิดลิงก์ `<WEB_APP_URL>?health=1` ในเบราว์เซอร์ ต้องเห็น JSON:
   `{"ok":true,"service":"sbac-photo-stamp","serverTime":"..."}`

---

### ขั้นตอนที่ 2: สร้าง LINE Login Channel และ LIFF App
1. เข้า [LINE Developers Console](https://developers.line.biz/console/) และเข้า **Provider เดียวกับ LINE OA ของคุณ**
2. กด **Create a new channel → LINE Login** *(ห้ามสร้าง LIFF ใน Messaging API Channel)*
   - ตั้งชื่อ เช่น `SBAC Photo Stamp` → ติ๊ก App types: **Web app** → กด **Create**
   - ในหน้า **Basic settings**: เปลี่ยนสถานะจาก **Developing** เป็น **Published**
   - คัดลอก **Channel ID** เก็บไว้ (ตัวเลข 10 หลัก)
3. ไปที่แท็บ **LIFF → กด Add**
   - **LIFF app name:** `Photo Stamp ส่งงาน`
   - **Size:** `Full`
   - **Endpoint URL:** ใส่ `https://example.com` ชั่วคราวก่อน (จะกลับมาแก้ในขั้นตอนที่ 5)
   - **Scopes:** ติ๊กเลือก **`openid`** และ **`profile`**
   - กด **Add** → คัดลอก **LIFF ID** เก็บไว้ (รูปแบบ `200xxxxxxx-xxxxxxxx`)

---

### ขั้นตอนที่ 3: กรอกค่าในหน้า "⚙️ ตั้งค่า & ทีมงาน" ของ Web App เดิม
1. เปิด Web App ระบบงานเดิมด้วยสิทธิ์ **Admin** → กดปุ่ม **⚙️ ตั้งค่า & ทีมงาน**
2. เลื่อนลงไปที่ส่วน **LINE Photo Stamp (LIFF)** แล้วกรอก 2 ช่อง:
   - **LINE Login Channel ID:** วาง Channel ID จากขั้นตอนที่ 2
   - **Photo Stamp LIFF ID:** วาง LIFF ID จากขั้นตอนที่ 2
3. กด **บันทึกการตั้งค่า**
   *(เมื่อกรอกแล้ว ปุ่ม `📷 ถ่ายรูปประทับตรา / ส่งงาน (LIFF)` จะปรากฏขึ้นอัตโนมัติเมื่อพิมพ์คำว่า `เมนู` ใน LINE OA)*

---

### ขั้นตอนที่ 4: ตั้งค่า `photostamp/index.html` และเปิดใช้งาน GitHub Pages
1. เปิดไฟล์ `photostamp/index.html` แล้วแก้ค่า 2 บรรทัดใน `CONFIG` ด้านบนของ `<script>`:
   ```js
   const CONFIG = {
     LIFF_ID: "200xxxxxxx-xxxxxxxx",
     API_URL: "https://script.google.com/macros/s/xxxxx/exec"
   };
   ```
   *(ไม่มีการเก็บ Secret หรือ Token ใดๆ ในไฟล์นี้ ปลอดภัยสำหรับ Public GitHub Pages)*
2. นำขึ้น GitHub Pages (เลือกวิธีใดวิธีหนึ่ง):
   - **วิธี A (ใช้ Repo `sbac-task` ที่มีอยู่แล้ว):** ไปที่ GitHub → Repo `sbac-task` → **Settings → Pages** → Source: `Deploy from a branch`, Branch: `main` / `/ (root)` → กด **Save**
     จะได้ URL: `https://<github-username>.github.io/sbac-task/photostamp/`
   - **วิธี B (สร้าง Repo Public แยกเฉพาะหน้า LIFF):** สร้าง Repo Public ใหม่ อัปโหลดเฉพาะไฟล์ `index.html` ไว้ที่ Root → เปิด Pages ที่ `main` / `/ (root)`
     จะได้ URL: `https://<github-username>.github.io/<repo-name>/`

---

### ขั้นตอนที่ 5: ใส่ Endpoint URL ใน LINE Developers Console
1. กลับไปที่ **LINE Developers Console → LINE Login Channel → แท็บ LIFF**
2. กดแก้ไข LIFF App → เปลี่ยน **Endpoint URL** เป็นลิงก์ GitHub Pages (HTTPS) จากขั้นตอนที่ 4 → กด **Update**

---

### ขั้นตอนที่ 6: ทดสอบบนมือถือจริงใน LINE
1. พิมพ์คำว่า **`เมนู`** ในแชท LINE OA ของระบบ → กดปุ่ม **`📷 ถ่ายรูปประทับตรา / ส่งงาน (LIFF)`** (หรือเปิดลิงก์ `https://liff.line.me/<PHOTO_STAMP_LIFF_ID>`)
2. ตรวจสอบรายการต่อไปนี้:
   - เข้าสู่ระบบอัตโนมัติด้วยบัญชี LINE และดึงรายชื่อ **งานหลัก / งานย่อย / สถานที่ / ช่าง** จาก Google Sheet จริงได้ครบ
   - ถ่ายภาพสดหรือเลือกรูปจากเครื่อง → เห็นภาพประทับตรา **พ.ศ. + เวลา + GPS + รหัสงาน** ขึ้นทันที และแตะเพื่อซูมเต็มจอได้
   - กดส่งข้อมูล → รูปถูกเก็บลงโฟลเดอร์งานหลักใน Google Drive เดิม, อัปเดตสถานะใน `SubTasks` / `TaskLogs` / `Attendance`, บันทึกค่าตรวจสอบลง `PhotoStampLog` และแจ้งเตือนผ่าน LINE Flex สำเร็จ
   - เปิดดูงานใน Web App → รูปปรากฏในแกลเลอรีและรายงาน PDF ได้ทันที

---

### ขั้นตอนที่ 7: ติดตั้ง LINE Rich Menu (1 คลิกจากหน้า Web App)
1. ใน Web App ด้วยสิทธิ์ **Admin** → เปิด **⚙️ ตั้งค่า & ทีมงาน**
2. เลือก **🎨 โหมด LINE Rich Menu (6 ปุ่ม)**:
   - **แยกตามสิทธิ์อัตโนมัติ (แนะนำ):** หัวหน้างานเห็นแถว 2 เป็น `ส่งแผนงานล่วงหน้า / งานด่วน / งานเกินกำหนด` ส่วนช่างเห็นแถว 2 เป็น `งานของฉัน / งานด่วนของฉัน / เกินกำหนดของฉัน`
   - **ชุดเดียว 6 ปุ่มเหมือนกันทุกคน:** เห็น 6 ปุ่มเหมือนกันแต่ล็อกสิทธิ์แถว 2 เฉพาะหัวหน้างานบนเซิร์ฟเวอร์
3. กดปุ่ม **`🎨 ดูตัวอย่าง & ติดตั้ง Rich Menu ขึ้น LINE OA`** → ตรวจสอบภาพตัวอย่าง → กด **`🚀 ติดตั้งขึ้น LINE OA ทันที`** *(เมื่อเพิ่ม/แก้ไขตำแหน่งช่างในอนาคต ระบบจะสลับ Rich Menu ให้พนักงานคนนั้นโดยอัตโนมัติ)*
