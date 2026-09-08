# Performance NQM — Daily KPI

ระบบติดตามงานราย User ของทีม Optimize: อ่านข้อมูลดิบจาก Excel Online → ตรวจ **job/day เทียบเป้า**
→ ส่ง **Adaptive Card** เข้า Microsoft Teams ผ่าน Power Automate วันละ 2 รอบ (เช้า/ค่ำ)

```
Recurrence 08:00 ─┐
                  ├─► Run script (Build_NQM_DailyKPI_Card) ─► Post adaptive card in a chat or channel
Recurrence 18:30 ─┘
```

| ไฟล์ | หน้าที่ |
| --- | --- |
| `Build_NQM_DailyKPI_Card.ts` | **สคริปต์หลัก** — Office Script อ่านข้อมูลดิบ คำนวณ KPI แล้วคืน Adaptive Card JSON |
| `dashboard/NQM_Daily_KPI_Dashboard.html` | Dashboard สำหรับปุ่ม 📊 บนการ์ด — เปิดในเบราว์เซอร์ ลากไฟล์ .xlsx มาวาง |
| `sample/card-morning.json` / `sample/card-evening.json` | ตัวอย่างการ์ดจริง เอาไปวางดูที่ [adaptivecards.io/designer](https://adaptivecards.io/designer) |
| `tools/` | เครื่องมือตรวจสคริปต์บนเครื่อง (typecheck / self-test / สร้างไฟล์ตัวอย่าง) |
| `Build_PA_AdaptiveCard_Direct.ts` | สคริปต์เดิม ใช้กับชีต `PA_Summary` ที่มีตารางสรุปไว้แล้ว — เก็บไว้อ้างอิง |

> สคริปต์เดิมอ่านจากตารางสรุป (`tbl_KPI`, `tbl_Zone`, …) ในชีต `PA_Summary`
> ส่วนคอนเซ็ปต์ใหม่นี้อ่าน **ข้อมูลดิบ 5 คอลัมน์โดยตรง** จึงแยกเป็นสคริปต์ใหม่
> ไม่ต้องเตรียมตารางสรุปหรือ PivotTable ล่วงหน้าอีก

---

## 1. แหล่งข้อมูล

ชีตใดก็ได้ในไฟล์ ขอให้มีหัวตาราง 5 คอลัมน์นี้ (สคริปต์ไล่หาเองใน 20 แถวแรกของทุกชีต)

| คอลัมน์ | ใช้ทำอะไร |
| --- | --- |
| `PROVINCE` | จัดกลุ่มสรุปราย Province |
| `STATUS Update` | ตัวชี้วัดหลัก — Completed / In Progress |
| `Job ID` | ระบุงานรายชิ้น และใช้เทียบว่าปิดงานใหม่วันนี้กี่ job |
| `Priority` | เรียงลำดับความด่วน + แสดงเป็นคำอธิบายของ Job |
| `Assign_to_user` | ผู้รับผิดชอบ เช่น `Optimize (M) \| Nqmoptleinlpxwarut` |

สคริปต์จัดการข้อมูลไม่สะอาดให้อัตโนมัติ

- `In Progress` กับ `In progress` นับรวมเป็นสถานะเดียวกัน
- `PROVINCE` ที่ว่างหรือเป็น `#N/A` จัดเข้ากลุ่ม **ไม่ระบุจังหวัด**
- `Priority` เป็นตัวเลข → `P1`–`P4` (ยิ่งน้อยยิ่งด่วน) • เป็นข้อความ เช่น `WR CUT`, `อ้างอิง JB26-…` → แสดงเป็นคำอธิบาย
- แถวที่ `Job ID` + `Assign_to_user` + สถานะ ซ้ำกัน นับให้ครั้งเดียว และรายงานจำนวนไว้ท้ายการ์ด
- แถวที่ไม่มี `Assign_to_user` ไม่ถูกนับเข้า KPI (ข้อมูลจริงมีลักษณะนี้ราว 96%) แต่รายงานจำนวนไว้ให้ทราบ

## 2. เป้าหมาย job/day

| ทีม | เป้าหมาย |
| --- | --- |
| Optimize (M) | ไม่ต่ำกว่า **4 job/day** ต่อคน |
| Optimize (L) | ไม่ต่ำกว่า **2 job/day** ต่อคน |

ปรับได้จากพารามิเตอร์ `targetM` / `targetL` ใน Flow โดยไม่ต้องแก้สคริปต์

## 3. job/day คำนวณอย่างไร (สำคัญ)

ข้อมูลดิบ **ไม่มีคอลัมน์วันที่** จึงนับ job/day จากส่วนต่างของ Job ID ที่ Completed ระหว่างวัน

| รอบ | สคริปต์ทำอะไร | การ์ดแสดง |
| --- | --- | --- |
| 🌅 **เช้า** (ก่อนเริ่มงาน) | บันทึก Job ID ที่ Completed อยู่แล้วลงชีต `KPI_Baseline` | ทุกทีมเริ่มที่ **0/target** + คิวงานที่ต้องปิดวันนี้ |
| 🌙 **ค่ำ** (หลังเลิกงาน) | เทียบ Completed ปัจจุบันกับ baseline ตอนเช้า | **ปิดได้จริง/target** ราย User พร้อม ✅/❌ |

```
job/day ของ user = จำนวน Job ID ที่ STATUS Update = Completed ตอนนี้
                   แต่ยังไม่มีอยู่ใน KPI_Baseline ของเช้าวันนี้
```

เก็บเป็น **รายการ Job ID** ไม่ใช่แค่ตัวเลข งานที่ถูกเปิดกลับมาแล้วปิดใหม่จึงไม่ถูกนับซ้ำ

ชีตที่สคริปต์สร้างให้เอง (ไม่ต้องสร้างล่วงหน้า และไม่ต้องแก้ด้วยมือ)

- **`KPI_Baseline`** — snapshot ของรอบเช้า เขียนทับทุกเช้า
- **`KPI_History`** — log ผลราย User ต่อท้ายทุกรอบค่ำ (Date, Team, User, Target, DoneToday, Result, …) ใช้ทำกราฟย้อนหลังใน Dashboard

ถ้ารอบเช้าไม่ได้รัน รอบค่ำจะยังรายงานได้ แต่ขึ้นเตือนว่าเทียบกับ baseline ของวันไหน

## 4. สูตรคำนวณ

```
Assign_to_user  →  Scan ทุกแถวของ user นั้น
                →  แยกตาม STATUS Update
                →  แสดง Job ID + Priority + จังหวัด
```

## 5. หน้าตาการ์ด

| ส่วน | รอบเช้า | รอบค่ำ |
| --- | --- | --- |
| ① ภาพรวมประจำวัน | งานทั้งหมด / Completed / In Progress / %สำเร็จ / **0 ต่อเป้ารวม** | เหมือนกัน แต่แสดงยอดปิดจริง |
| ② เป้าหมาย job/day ราย Team | แถบความคืบหน้าของทีม M และ L | เหมือนกัน |
| ③ Check list ราย User | ⬜ ทุกคนที่ `0/target` | ✅ ผ่าน / ❌ ขาดอีกกี่ job |
| ④ | 📋 คิวงานที่ต้องปิดวันนี้ | 🎉 งานที่ปิดได้วันนี้ |
| ⑤ | 🗺️ สรุปราย Province | 📋 งานคงค้างยกไปวันถัดไป |
| ⑥ | — | 🗺️ สรุปราย Province |
| ท้ายการ์ด | จำนวนแถวที่อ่าน • baseline ที่ใช้เทียบ • คำเตือนคุณภาพข้อมูล | เหมือนกัน |

ส่วน ⑤/⑥ สรุปแต่ละจังหวัดพร้อมแยกย่อยตาม User (จำนวนงาน / ✅ / ⏳ / 🎉 ที่ปิดวันนี้)

การ์ดวัดขนาดตัวเองหลัง escape แล้วย่อรายละเอียดอัตโนมัติเป็นขั้น ๆ ถ้าใกล้ชนลิมิต 28 KB ของ Teams
โดย **Check list ราย User จะถูกเก็บไว้จนถึงขั้นสุดท้าย** — ด้วยข้อมูลชุดปัจจุบัน (846 แถวที่มีผู้รับผิดชอบ,
10 users, 11 จังหวัด) การ์ดรอบค่ำอยู่ที่ราว 18.6 KB จึงแสดงครบทุกส่วน

---

## ตั้งค่า Power Automate

### 1) ติดตั้งสคริปต์

Excel Online → เปิดไฟล์ → **Automate → New Script** → วางเนื้อหา `Build_NQM_DailyKPI_Card.ts` ทั้งไฟล์ → ตั้งชื่อ `Build_NQM_DailyKPI_Card` → Save

> ไฟล์ต้องไม่ถูกเปิดแบบอ่านอย่างเดียว เพราะสคริปต์ต้องเขียนชีต `KPI_Baseline` / `KPI_History`

### 2) สร้าง Flow (ทำ 2 อัน หรืออันเดียวที่มี 2 Recurrence)

**Trigger — Recurrence**

| รอบ | เวลา | Time zone |
| --- | --- | --- |
| เช้า | 08:00 จันทร์–เสาร์ | SE Asia Standard Time |
| ค่ำ | 18:30 จันทร์–เสาร์ | SE Asia Standard Time |

**Action — Run script** (Excel Online (Business))

| พารามิเตอร์ | รอบเช้า | รอบค่ำ |
| --- | --- | --- |
| `session` | `morning` | `evening` |
| `runAtThai` | `formatDateTime(convertFromUtc(utcNow(),'SE Asia Standard Time'),'dd/MM/yyyy HH:mm')` | เหมือนกัน |
| `dashboardUrl` | ลิงก์ Dashboard | เหมือนกัน |
| `sourceUrl` | ลิงก์ไฟล์ Excel ต้นทาง | เหมือนกัน |
| `targetM` | `4` | `4` |
| `targetL` | `2` | `2` |
| `jobsPerUser` | `5` | `5` |

- `session` ปล่อยว่างได้ — สคริปต์จะดูจากเวลาใน `runAtThai` (ก่อนเที่ยง = เช้า)
- `targetM` / `targetL` ใส่ `0` จะใช้ค่าเริ่มต้น 4 / 2
- `jobsPerUser` = จำนวน Job ID ที่แสดงต่อ 1 คน (1–20)

**Action — Post adaptive card in a chat or channel**

- Post as: **Flow bot** • Post in: Channel หรือ Group chat ที่ต้องการ
- Adaptive Card: `@{body('Run_script')?['result']}` (ผลลัพธ์เป็น JSON string อยู่แล้ว)

---

## Dashboard

เปิด `dashboard/NQM_Daily_KPI_Dashboard.html` ด้วยเบราว์เซอร์ แล้วลากไฟล์ `.xlsx` มาวาง

- อ่านไฟล์ในเครื่องล้วน ๆ ด้วย SheetJS — **ข้อมูลไม่ถูกอัปโหลดไปที่ไหน**
- ถ้าไฟล์มีชีต `KPI_Baseline` จะคำนวณ job/day ให้ตรงกับการ์ด • ถ้ามี `KPI_History` จะวาดกราฟแนวโน้มให้ด้วย
- ปรับเป้า M/L ได้ทันทีเพื่อดูผลกระทบ
- ปุ่ม 🖨️ **บันทึก PDF** (html2pdf.js) • ปุ่ม 🌗 สลับโหมดสว่าง/มืด
- มีทั้งกราฟและตาราง ทุกค่าที่สื่อด้วยสีมีตัวเลข/ไอคอนกำกับเสมอ

ใช้ไลบรารีจาก cdnjs (SheetJS, Chart.js, html2pdf.js) — เครื่องที่เปิดอินเทอร์เน็ตไม่ได้
ให้ดาวน์โหลด 3 ไฟล์นี้มาไว้ข้าง ๆ แล้วแก้ `src` ใน `<script>` ให้ชี้ไฟล์ในเครื่อง

---

## ตรวจสคริปต์ก่อนใช้งานจริง

ต้องมี Node.js และ `pip install openpyxl`

```bash
npm install --no-save typescript          # ครั้งแรกครั้งเดียว

# 1) typecheck
npx tsc Build_NQM_DailyKPI_Card.ts tools/excelscript.d.ts \
        --target es2018 --lib es2018 --strict false --noEmit

# 2) ชุดทดสอบ 25 เคส (รอบเช้า/ค่ำ, ไม่มี baseline, baseline ข้ามวัน, ข้อมูลผิดรูป, ฯลฯ)
node tools/selftest.mjs

# 3) สร้างไฟล์ตัวอย่างการ์ดจากข้อมูลจริง พร้อมรายงานขนาด payload
node tools/preview.mjs /path/to/Performance_NQM_Daily_KPI.xlsx
```

`tools/mock-excelscript.mjs` จำลอง `ExcelScript.Workbook` ทำให้รันสคริปต์ตัวจริงบนเครื่องได้
โดยไม่ต้องอัปโหลดขึ้น Excel Online ก่อน

## แก้ปัญหาที่พบบ่อย

| อาการ | สาเหตุ / วิธีแก้ |
| --- | --- |
| `RequestEntityTooLarge` ตอน Post card | payload เกิน 28 KB — ลด `jobsPerUser` หรือลดค่า `MAX_TEAMS_PAYLOAD_BYTES` ในสคริปต์ (26500 → 24000) |
| การ์ดขึ้น “ไม่พบชีตข้อมูล” | ไม่มีชีตที่มีหัวตารางครบ 5 คอลัมน์ — ตรวจการสะกดหัวคอลัมน์ |
| รอบค่ำขึ้น “ยังไม่มี baseline” | รอบเช้ายังไม่เคยรัน — สั่ง Run ด้วย `session=morning` หนึ่งครั้ง |
| job/day เป็นยอดสะสมหลายวัน | baseline เป็นของวันเก่า (รอบเช้าไม่ได้รัน) — ตรวจ Flow รอบเช้า |
| การ์ดขึ้น “ถูกย่อรายละเอียดบางส่วน” | ข้อมูลยาวกว่าปกติ — ลด `jobsPerUser` หรือดูฉบับเต็มที่ Dashboard |
| เขียนชีต `KPI_Baseline` ไม่สำเร็จ | ไฟล์ถูกเปิดแบบอ่านอย่างเดียว หรือ connection ไม่มีสิทธิ์เขียน |
