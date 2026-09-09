# Performance NQM — Daily KPI (Adaptive Card ผ่าน Power Automate)

รีโปนี้เก็บ Office Script ที่สร้าง **Adaptive Card JSON สำเร็จรูป** คืนกลับเป็น string ให้ Power Automate
ส่งเข้า Microsoft Teams ได้ทันที — Flow ไม่ต้องมี `Parse JSON`, ไม่ต้องมี template, ไม่ต้องมี `Apply to each`

| สคริปต์ | แหล่งข้อมูล | ใช้เมื่อไหร่ |
| --- | --- | --- |
| `getDailyProgress.ts` | ชีต `Sum_progress` (ข้อมูลดิบราย job) + `PA_Summary!A28:D46` | รายงานรายวัน เช้า/เย็น ราย User × Team + งานค้างอัปเดตสถานะ |
| `Build_PA_AdaptiveCard_Direct.ts` | ตารางสรุปในชีต `PA_Summary` (`tbl_KPI`, `tbl_Zone`, …) | รายงาน KPI ภาพรวม + Day Time รายกลุ่ม |

**Flow เหมือนกันทั้งสองตัว มีแค่ 3 ขั้น**

```
Recurrence  →  Run script  →  Post adaptive card in a chat or channel
```

ช่อง **Adaptive Card** ใส่ `@{body('Run_script')?['result']}` (ผลลัพธ์ของ Run script เป็น JSON string อยู่แล้ว)

---

# 1) `getDailyProgress.ts` — Daily Progress ราย User × Team

## แหล่งข้อมูล

| ที่ | คอลัมน์ / ช่วง | ใช้ทำอะไร |
| --- | --- | --- |
| `Sum_progress` | `T` ZONE code | จัดกลุ่มตามโซน (RC2-NMA / RC2-UBN / RC3-KKN / RC3-UDN) |
| `Sum_progress` | `AH` STATUS Update | Completed / In Progress (คำว่า Cancel และ Not Completed ถูกคัดออก) |
| `Sum_progress` | `BY` Job ID • `BZ` Priority | รายการ Job ค้างรายคน (ส่วนซ่อน/แสดง) |
| `Sum_progress` | `CD` Assign_to_user | จับคู่กับ master • ถ้าไม่พบจะนับเป็น `N/A` หรือ `Unassigned` |
| `Sum_progress` | `CK` Completedd_date | นับ "ปิดวันนี้" และใช้ตรวจงานค้างอัปเดต |
| `PA_Summary` | `A28:D46` = User / Team / Group / TargetPerDay | รายชื่อทีมทั้งหมด + 🎯 Target ราย User |
| `PA_Summary` | `B8` | SLA % (รองรับทั้ง `80` และเซลล์ที่จัดรูปแบบ % เป็น `0.8`) |

## พารามิเตอร์ของ Run script (เว้นว่างได้ทั้งหมด)

| พารามิเตอร์ | ตัวอย่าง | หมายเหตุ |
| --- | --- | --- |
| `shift` | `Morning` / `Evening` | เปลี่ยนหัวการ์ดและลำดับการเรียง (เช้าเน้นงานค้าง เย็นเน้นงานที่ปิดได้) |
| `reportDate` | `formatDateTime(convertFromUtc(utcNow(),'SE Asia Standard Time'),'yyyy-MM-dd')` | เว้นว่าง = วันนี้ตามเวลาไทย |
| `dashboardUrl` | ลิงก์ Dashboard | เว้นว่าง = ไม่แสดงปุ่ม |
| `sourceUrl` | ลิงก์ไฟล์ต้นทาง | เว้นว่าง = ไม่แสดงปุ่ม |

## สิ่งที่การ์ดแสดง

1. **① KPI ภาพรวม** — 📦 งานทั้งหมด • ✅ Completed • ⏳ In progress • 🎯 ปิดวันนี้ • 🚨 ค้างอัปเดต
   (จอแคบสลับเป็น 3 แถว × 2 ช่อง อัตโนมัติด้วย `targetWidth`) พร้อมบรรทัดสรุป
   % สำเร็จสะสม • 🎯 Target team รวม • จำนวนคน/ทีม • จำนวนคนที่ผ่านเป้าวันนี้
2. **② 🚨 Affected Users Missing Update "Sum_progress"** — ตัวชี้วัดหลัก
   - ตัวเลขใหญ่ 3 ค่า: **Total Diff** • **Completed → Open** • **In Progress → Completed**
   - กราฟ Top ผู้ที่ค้างอัปเดตมากที่สุด (`Chart.HorizontalBar`)
   - ตาราง 4 คอลัมน์ `User / Owner • Diff • C→O • IP→C` สำหรับอันดับต้น ๆ
     และ FactSet ต่อท้ายให้เห็น **ครบทุก Owner** รวม `N/A` / `Unassigned`
   - แถวรวมท้ายตารางเหมือนรายงานที่ทีมใช้อยู่
3. **③ 🎯 Target Team** — ราย "ทีม/กลุ่ม" จาก master: จำนวนสมาชิก • ปิดวันนี้ / Target รวมของทีม •
   % ต่อ Target • จำนวนคนที่ผ่าน • งานค้างอัปเดตของทีม
4. **④ 👥 ราย User ทั้งหมด** — แยกหัวข้อรายทีม และแสดง **ครบทุกคนใน master เสมอ**
   (ปิดวันนี้/Target, %, ⏳ งานค้าง, 🚨 ค้างอัปเดต, โซนที่ทำงานมากสุด)
5. **⑤ 🗺️ ภาพรวมตามโซน** — เสร็จ/ทั้งหมด (%) • ⏳ ค้าง • 🎯 ปิดวันนี้ • 👤 คนที่ผ่าน • 🚨 ค้างอัปเดต
   (กดปุ่มซ่อน/แสดงได้)
6. **🧾 Job ค้างรายคน** — ซ่อนไว้ กดปุ่มเพื่อดู (แสดงเมื่อขนาดการ์ดยังเหลือพอ)

## นิยาม "ค้างอัปเดต" (Missing Update)

ค่าเริ่มต้นใช้ **วันปิดงาน `CK` เทียบกับสถานะ `AH`** เพราะไม่ต้องเพิ่มคอลัมน์ใด ๆ ในชีต

| ทิศทาง | เงื่อนไข | ความหมาย |
| --- | --- | --- |
| **In Progress → Completed** | `AH` = In Progress แต่ `CK` มีวันปิดงานแล้ว | ปิดงานจริงแล้วแต่ยังไม่อัปเดตสถานะ — ตัวเลขที่ทีมต้องเคลียร์ |
| **Completed → Open** | `AH` = Completed แต่ `CK` ว่าง | ปิดงานไม่สมบูรณ์ ต้องย้อนกลับไปกรอกวันปิด |

ถ้าชีตมี **คอลัมน์สถานะจากระบบต้นทาง** อยู่แล้ว ให้เทียบกับคอลัมน์นั้นตรง ๆ แทน:
เปิดสคริปต์แล้วแก้บรรทัดเดียว

```ts
const COL_REF_STATUS: string = "AI";   // ใส่ตัวอักษรคอลัมน์สถานะต้นทาง ("" = ใช้กติกาจากวันปิดงาน)
```

เมื่อกำหนดค่านี้ การ์ดจะเปลี่ยนคำอธิบายเกณฑ์ให้อัตโนมัติ และนับ Diff จากการเทียบสองคอลัมน์แทน

## การย่อการ์ดอัตโนมัติ (กัน `RequestEntityTooLarge`)

Teams รับการ์ดได้ราว 28 KB และ Power Automate ส่งการ์ดเป็น JSON string ซ้อนอีกชั้น
ทุก `"` จึงถูก escape เพิ่มอีก 1 byte สคริปต์วัดขนาด **หลัง escape** และตั้งเพดานไว้ที่
`MAX_TEAMS_PAYLOAD_BYTES = 26500`

ลำดับการย่อ 10 ระดับ ยึดหลัก **ลดรูปแบบก่อน แล้วค่อยลดข้อมูลเป็นทางเลือกสุดท้าย**

| tier | สิ่งที่ถูกลด |
| --- | --- |
| 0–1 | ตัดรายการ 🧾 Job ค้างรายคน |
| 2 | ราย User เปลี่ยนจากตาราง 3 คอลัมน์ เป็น FactSet (ยังครบทุกคน) |
| 3–5 | ลดจำนวนแถว "ตาราง" ค้างอัปเดต 12 → 8 → 0 (ที่เหลือย้ายไป FactSet — Owner ยังครบ) |
| 6–7 | ตัดกราฟ แล้วย่อรายชื่อ User เป็นข้อความรวมรายทีม |
| 8–9 | เริ่มตัดจำนวน Owner ที่แสดง (40 → 20) |
| สุดท้าย | การ์ดแบบย่อ สรุปตัวเลขล้วน + ปุ่มเปิดไฟล์ต้นทาง |

ทุกครั้งที่รัน สคริปต์จะ log บรรทัดเดียว เช่น `Adaptive Card: tier 3 • 26022/26500 bytes`
ทำให้รู้ว่าการ์ดถูกย่อระดับไหน — บรรทัดนี้เห็นได้ตอนกด Run ในตัวแก้ไข Office Scripts (Automate → Code Editor)
ส่วนใน Power Automate จะไม่แสดง `console.log` ให้ดูผลลัพธ์จริงที่ output ของ Run script แทน

## ตั้งค่า Flow

1. **Recurrence** — เช่น ทุกวัน 08:00 และ 17:00 (Time zone: `SE Asia Standard Time`)
2. **Run script** (Excel Online (Business)) — เลือกไฟล์ที่มีชีต `Sum_progress` + `PA_Summary`
   แล้วเลือกสคริปต์ `getDailyProgress` ใส่พารามิเตอร์ตามตารางด้านบน
3. **Post adaptive card in a chat or channel**
   - Post as: `Flow bot` • Post in: Channel/Chat ที่ต้องการ
   - Adaptive Card: `@{body('Run_script')?['result']}`

> เดิมที่ Flow มีขั้น `Parse JSON` (ไฟล์ `Parse_JSON_Schema`) — **ลบทิ้งได้เลย**
> สคริปต์คืนการ์ดสำเร็จรูปมาแล้ว จึงไม่มี `ValidationFailed` จาก schema อีก

## ตรวจสอบก่อนใช้งานจริง

- ทดสอบหน้าตาการ์ดได้ที่ https://adaptivecards.io/designer (Host app: Microsoft Teams)
  โดยวาง `sample/daily-progress-card-preview.json` ซึ่งสร้างจากสคริปต์นี้ด้วยข้อมูลตัวอย่าง 19 คน / 22 Owner
  (`Chart.HorizontalBar` เป็นส่วนขยายของ Teams — ใน designer จะเห็นเป็นข้อความ fallback ซึ่งถูกต้องแล้ว)
- ถ้าการ์ดขึ้นแถบแดง "ตรวจสอบโครงสร้างชีตก่อนใช้ตัวเลข" แปลว่าหัวตารางของ `Sum_progress` เลื่อน
  ให้ตรวจคอลัมน์ `T / AH / BY / BZ / CD / CK` ว่ายังตรงเดิมหรือไม่
- ถ้ายังเจอ `RequestEntityTooLarge` ที่ขั้น Post card ให้ลด `MAX_TEAMS_PAYLOAD_BYTES` (เช่น 26500 → 24000)
  แล้วบันทึกสคริปต์ใหม่ — ไม่ต้องแก้ Flow
- ตัวเลขบนการ์ดคำนวณจากแถวที่สถานะเป็น Completed หรือ In Progress เท่านั้น
  (Cancel / Not Completed ถูกคัดออกด้วย `EXCLUDE_STATUS`)

---

# 2) `Build_PA_AdaptiveCard_Direct.ts` — KPI ภาพรวมจาก `PA_Summary`

## แหล่งข้อมูล

| ตาราง | ใช้ทำอะไร |
| --- | --- |
| `tbl_KPI` | KPI ภาพรวม (TotalJob / CompleteJob / InProgress / PctComplete / NewEntry14d) |
| `tbl_Zone` | สรุปตามโซน (Local Base) |
| `tbl_Group` | Performance Team M/L เทียบ capacity |
| `tbl_GroupUser11` | ผลงานราย User (+ คอลัมน์ `YTD` ในชีตสำหรับจำนวนวันทำงาน) |
| `tbl_TeamDayUser` | Day Time ราย User |
| `tbl_TeamDayGroup` | Day Time รวมตามกลุ่ม |

ค่าคุมใน `PA_Summary`: `B4` วันที่รอบข้อมูล • `B5` จำนวนวัน • `B6` Target (M) • `B7` Target (L) • `B8` SLA %

## จุดเด่นของสคริปต์นี้

1. **① KPI ภาพรวม** ใส่ icon emoji ทุกช่อง: 📦 งานทั้งหมด • ✅ Completed • ⏳ In progress • 🎯 อัตราสำเร็จ
   และ **🆕 งานเข้าใหม่** (14 วันล่าสุด) อยู่ในแถวเดียวกัน
2. แทน `Chart.Donut` ด้วยบรรทัดสรุปสัดส่วนสถานะงาน
3. แสดงราย User ได้ถึง 40 คน (active) / 20 คน (idle) พร้อมกลุ่ม "User ที่ยังไม่มีผลงาน"
4. **④ Day Time ราย User แสดงครบทุกคน** โดยรวมเป็น TextBlock เดียวเพื่อประหยัดขนาด
5. ย่อการ์ด 7 ระดับ วัดขนาดหลัง escape ที่ `MAX_TEAMS_PAYLOAD_BYTES = 26500`

## ตั้งค่า Flow

1. **Recurrence** — เช่น ทุกวัน 08:00 (Time zone: SE Asia Standard Time)
2. **Run script** (Excel Online (Business)) — ไฟล์ที่มีชีต `PA_Summary` • Script: `Build_PA_AdaptiveCard_Direct`

   | พารามิเตอร์ | แนะนำ | หมายเหตุ |
   | --- | --- | --- |
   | `runAtThai` | `formatDateTime(convertFromUtc(utcNow(),'SE Asia Standard Time'),'dd/MM/yyyy HH:mm')` | เวลาที่รัน |
   | `dashboardUrl` | ลิงก์ Dashboard | ใช้ในการ์ดแบบย่อ |
   | `sourceUrl` | ลิงก์ไฟล์ต้นทาง | ใช้ในการ์ดแบบย่อ |
   | `maxActiveUsers` | `30` | ใส่ 0 หรือ ≤ 10 จะใช้ค่าเริ่มต้น 30 |
   | `maxIdleUsers` | `12` | ใส่ 0 จะใช้ค่าเริ่มต้น 12 |
   | `maxDayUsers` | `12` | Day Time แสดงครบทุกคนเสมอ ค่านี้คือจำนวนขั้นต่ำที่คงไว้เมื่อการ์ดต้องย่อ |

3. **Post adaptive card in a chat or channel** — Adaptive Card: `@{body('Run_script')?['result']}`

## ตรวจสอบก่อนใช้งานจริง

- พรีวิวการ์ดได้จาก `sample/adaptive-card-preview.json` (ข้อมูลตัวอย่าง 11 คน)
- ถ้าขึ้น `RequestEntityTooLarge` ให้ลด `MAX_TEAMS_PAYLOAD_BYTES` ท้ายไฟล์สคริปต์
- ถ้าเห็นแถบสีแดง "พบสูตรหรือ Workbook Link ที่ยังไม่พร้อม" ให้แก้ `#REF!` / `#NAME?` ใน `PA_Summary`
  แล้วบันทึกไฟล์ก่อนรัน Flow ใหม่
