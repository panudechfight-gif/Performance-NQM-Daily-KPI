# Performance NQM — Daily KPI (Adaptive Card ผ่าน Power Automate)

Office Script `Build_PA_AdaptiveCard_Direct.ts` อ่านข้อมูลจากชีต **PA_Summary** แล้วสร้าง
**Adaptive Card JSON** สำเร็จรูปคืนกลับเป็น string ให้ Power Automate ส่งเข้า Microsoft Teams
โดย Flow ไม่ต้องมี template หรือ expression เพิ่มเติม

```
Recurrence  →  Run script (Build_PA_AdaptiveCard_Direct)  →  Post adaptive card in a chat or channel
```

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

## สิ่งที่อัปเดตรอบนี้

1. **แสดง User ครบทุกคน เป็นค่าเริ่มต้น** — ทั้ง 3 รายการ (✅ มีผลงาน / ⚪ ไม่มีผลงาน / 📅 Day Time ราย User)
   ไม่มีการตัดจำนวนคนออกล่วงหน้าอีกแล้ว (เดิม Day Time ตัดเหลือ 8/19 และ active ตัดที่ 30–40 คน)
   - รายชื่อถูกรวมเป็น TextBlock เดียวต่อกลุ่ม (คั่นบรรทัดด้วย `\n\n`) ประหยัดขนาดราว 5 เท่าต่อคน
   - ราย User ที่มีผลงานยังคงแสดงเป็น **แถวการ์ดเต็ม** (ไอคอน • ชื่อ • ✓/⧗ • job/day • %) เท่าที่ขนาดการ์ดรับไหว
     สคริปต์หาจำนวนแถวเต็มสูงสุดด้วย binary search ส่วนคนที่เหลือแสดงเป็นรายการข้อความ → **ยังครบทุกคน**
   - ทดสอบแล้ว: ~80 คน (ชื่อไทยความยาวปกติ) ยังแสดงครบทั้งหมดภายในลิมิตของ Teams
2. **เมนูซ่อน/แสดง 2 ปุ่ม** ที่ท้ายการ์ด และ **ซ่อนไว้เป็นค่าเริ่มต้นทั้งคู่** เพื่อให้การ์ดสั้น อ่านง่าย
   - `⚪ ซ่อน/แสดง User ไม่มีผลงาน (n คน)` → `Action.ToggleVisibility` ที่ container `idleUsers`
   - `📅 ซ่อน/แสดง Day Time ราย User (n คน)` → `Action.ToggleVisibility` ที่ container `dayUsers`
   - จำนวนคนในชื่อปุ่มอัปเดตตามข้อมูลจริงทุกครั้งที่รัน
3. **พารามิเตอร์ `maxActiveUsers` / `maxIdleUsers` / `maxDayUsers` เปลี่ยนความหมาย**
   เป็น “จำนวนขั้นต่ำที่ต้องคงไว้” เมื่อการ์ดใหญ่เกินลิมิตของ Teams เท่านั้น (ค่าเริ่มต้น 16 / 8 / 12)
   — **ไม่ต้องแก้ค่าใน Flow เดิม** ใส่ 0 หรือค่าว่างก็ได้
4. **ลำดับการย่อการ์ดเมื่อข้อมูลยาวมาก** (ทำงานอัตโนมัติ ไม่ต้องตั้งค่า)
   1) แถวการ์ดเต็มทุกคน → 2) แถวเต็มเท่าที่รับไหว + ที่เหลือเป็นรายการข้อความ (ยังครบทุกคน) →
   3) ค่อย ๆ ลดจำนวนคนทีละ ~10% โดยตัด “มีผลงาน” ก่อน ตามด้วย “ไม่มีผลงาน” และ **ตัด Day Time ราย User เป็นลำดับสุดท้าย** →
   4) การ์ดแบบย่อ (`buildCompactCard`) เป็นทางเลือกสุดท้าย
5. **คงการแก้ `RequestEntityTooLarge` ไว้** — `payloadByteLength()` วัดขนาด**หลัง escape** ของ Power Automate
   และเพดาน `MAX_TEAMS_PAYLOAD_BYTES = 26500` (ต่ำกว่าลิมิตจริงของ Teams ที่ 28 KB)
6. **หน้าตาการ์ดตามสคริปต์ที่ใช้งานจริง** — ชื่อรายงาน `📊Performance NQM — Daily KPI📊`, ไอคอนหัวการ์ด 🛠️,
   หัวข้อ `📊 KPI Overview` / `📍ภาพรวมตามโซน (Local Base)` / `👤 Performance Team (M/L)` /
   `👤 ราย User` / `👤 Team Day Time (OPT)` และแถว KPI 5 ช่อง:
   📦 Total Job • ✅ Completed • ⏳ In progress • 🎯 Progress • 🆕 งานเข้าใหม่

โครงสร้างและสูตรคำนวณของฟังก์ชันอื่นทั้งหมด (การอ่านตาราง / โซน / กลุ่ม M-L / Day Time รวมตามกลุ่ม /
YTD / การตรวจ `#REF!` `#NAME?` / Chart.HorizontalBar / Chart.HorizontalBar.Stacked / การ์ดแบบย่อ)
คงไว้ตามเดิมทุกประการ

## ตั้งค่า Flow

1. **Recurrence** — เช่น ทุกวัน 08:00 (Time zone: SE Asia Standard Time)
2. **Run script** (Excel Online (Business))
   - Location / Document Library / File: ไฟล์ที่มีชีต `PA_Summary`
   - Script: `Build_PA_AdaptiveCard_Direct`
   - พารามิเตอร์

     | พารามิเตอร์ | แนะนำ | หมายเหตุ |
     | --- | --- | --- |
     | `runAtThai` | `formatDateTime(convertFromUtc(utcNow(),'SE Asia Standard Time'),'dd/MM/yyyy HH:mm')` | เวลาที่รัน |
     | `dashboardUrl` | ลิงก์ Dashboard | ใช้ในการ์ดแบบย่อ |
     | `sourceUrl` | ลิงก์ไฟล์ต้นทาง | ใช้ในการ์ดแบบย่อ |
     | `maxActiveUsers` | `0` (หรือคงค่าเดิม) | ปกติแสดงครบทุกคน ค่านี้คือ **จำนวนขั้นต่ำ** ที่คงไว้เมื่อการ์ดต้องย่อ (ว่าง/0 = 16) |
     | `maxIdleUsers` | `0` (หรือคงค่าเดิม) | จำนวนขั้นต่ำของ User ไม่มีผลงานเมื่อการ์ดต้องย่อ (ว่าง/0 = 8) |
     | `maxDayUsers` | `0` (หรือคงค่าเดิม) | จำนวนขั้นต่ำของ Day Time ราย User เมื่อการ์ดต้องย่อ (ว่าง/0 = 12) |

3. **Post adaptive card in a chat or channel**
   - Post as: Flow bot • Post in: Channel/Chat ที่ต้องการ
   - Adaptive Card: `@{body('Run_script')?['result']}` (ผลลัพธ์ของ Run script เป็น JSON string อยู่แล้ว)

## ตรวจสอบก่อนใช้งานจริง

- ทดสอบหน้าตาการ์ดได้ที่ https://adaptivecards.io/designer (Host app: Microsoft Teams) โดยวาง
  `sample/adaptive-card-preview.json` ซึ่งสร้างจากสคริปต์นี้ด้วยข้อมูลตัวอย่าง 19 คน (มีผลงาน 14 • ไม่มีผลงาน 5)
- ถ้าขั้นตอน **Post card** ขึ้น `RequestEntityTooLarge` แปลว่า payload ยังเกิน 28 KB ของ Teams
  ให้ลด `MAX_TEAMS_PAYLOAD_BYTES` ท้ายไฟล์สคริปต์ (เช่น 26500 → 24000) แล้วบันทึกสคริปต์ใหม่ ไม่ต้องแก้ Flow
- ถ้าการ์ดขึ้นเตือน “ถูกย่ออัตโนมัติ” แปลว่าข้อมูลยาวมากจนต้องใช้การ์ดแบบย่อ — ลดจำนวนขั้นต่ำใน `maxActiveUsers` / `maxIdleUsers` / `maxDayUsers`
- ปุ่ม `⚪ ซ่อน/แสดง User ไม่มีผลงาน` และ `📅 ซ่อน/แสดง Day Time ราย User` ต้องกดในการ์ดที่ส่งเข้า Teams จริง
  (บาง client เก่ามาก ๆ ที่ไม่รองรับ `Action.ToggleVisibility` จะเห็นเป็นการ์ดที่ซ่อนสองส่วนนี้ไว้)
- ถ้าเห็นแถบสีแดง “พบสูตรหรือ Workbook Link ที่ยังไม่พร้อม” ให้แก้ `#REF!` / `#NAME?` ใน `PA_Summary` แล้วบันทึกไฟล์ก่อนรัน Flow ใหม่
