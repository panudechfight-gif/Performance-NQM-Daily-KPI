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

1. **① KPI ภาพรวม** — ใส่ icon emoji ตามหัวข้อทุกช่อง: 📦 งานทั้งหมด • ✅ Completed • ⏳ In progress • 🎯 อัตราสำเร็จ
   (หัวข้อส่วนเป็น `📊 ① KPI ภาพรวม`) และบรรทัดสรุปเพิ่ม 👷 ทีมทั้งหมด / 🎯 SLA
2. **🆕 งานเข้าใหม่** ย้ายขึ้นมาอยู่ในแถว KPI ภาพรวม (ทั้งจอกว้าง 5 ช่อง และจอแคบ 3 แถว × 2 ช่อง)
3. **ลบ `type: "Chart.Donut"`** ออกทั้งหมด — แทนด้วยบรรทัดสรุปสัดส่วนสถานะงาน
   `🥧 สัดส่วนสถานะงาน — ✅ Completed • … ⏳ In progress • … ⚪ อื่น ๆ • …`
   (ฟังก์ชัน `buildOverviewChart()` และการคำนวณสัดส่วนยังทำงานเหมือนเดิม)
4. **แสดงราย User ได้มากกว่า 10/10 คน**
   - เพดานใหม่: active สูงสุด 40 คน (ค่าเริ่มต้น 30), idle สูงสุด 20 คน (ค่าเริ่มต้น 12)
   - กลุ่ม “User ที่ยังไม่มีผลงาน” แสดงให้เห็นทันที (ปุ่ม Toggle ยังใช้ซ่อน/แสดงได้)
   - บรรทัดนับคนแสดงยอดรวมจริง: `👥 แสดง 11/11 คน (✅ มีผลงาน 10/10 • ⚪ ยังไม่มีผลงาน 1/1)`
5. **④ Day Time ราย User แสดงครบทุกคน** (เดิมตัดเหลือ 8/19)
   - รายชื่อถูกรวมเป็น TextBlock เดียว ประหยัดขนาดลงราว 5 เท่าต่อคน จึงใส่ได้ครบโดยไม่ชนลิมิต Teams
   - `maxDayUsers` เปลี่ยนความหมายเป็น “จำนวนขั้นต่ำที่ต้องคงไว้” เมื่อการ์ดใหญ่เกินลิมิตเท่านั้น — **ไม่ต้องแก้ค่าใน Flow**
6. **แก้ `RequestEntityTooLarge` ที่ขั้นตอน Post card** — สาเหตุคือ Power Automate ส่งการ์ดเป็น JSON string ซ้อนอีกชั้น
   ทุก `"` จึงถูก escape เพิ่มอีก 1 byte ทำให้ payload จริงใหญ่กว่าที่สคริปต์วัดไว้ราว 9%
   - เพิ่ม `payloadByteLength()` วัดขนาด**หลัง escape** และตั้งเพดานที่ `MAX_TEAMS_PAYLOAD_BYTES = 26500`
     (ต่ำกว่าลิมิตจริงของ Teams ที่ 28 KB) — ถ้ายังเจอ error ให้ลดค่าคงที่นี้ที่ท้ายไฟล์สคริปต์
   - ลำดับการย่อการ์ด 7 ระดับ: ตัดรายชื่อ User ที่มีผลงานก่อน → ถ้ายังไม่พอ เปลี่ยนรายชื่อ User
     เป็นรายการข้อความ (ยังครบทุกคน) → ค่อยตัดจำนวนคนเป็นทางเลือกสุดท้าย โดย Day Time ราย User คงครบไว้ตลอด
   - ตัดกราฟ Top User เหลือ 10 แท่ง (รายชื่อด้านล่างยังแสดงครบ) และตัด `wrap` ที่ไม่จำเป็นออกจากช่องตัวเลข

โครงสร้างและสูตรคำนวณของฟังก์ชันอื่นทั้งหมด (โซน / กลุ่ม M-L / Day Time / การตรวจ `#REF!` `#NAME?` /
Chart.HorizontalBar / การ์ดแบบย่อ) คงไว้ตามเดิม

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
     | `maxActiveUsers` | `30` | ใส่ 0 หรือ ≤ 10 จะใช้ค่าเริ่มต้น 30 |
     | `maxIdleUsers` | `12` | ใส่ 0 จะใช้ค่าเริ่มต้น 12 |
     | `maxDayUsers` | `12` | Day Time แสดงครบทุกคนเสมอ ค่านี้คือจำนวนขั้นต่ำที่คงไว้เมื่อการ์ดต้องย่อ |

3. **Post adaptive card in a chat or channel**
   - Post as: Flow bot • Post in: Channel/Chat ที่ต้องการ
   - Adaptive Card: `@{body('Run_script')?['result']}` (ผลลัพธ์ของ Run script เป็น JSON string อยู่แล้ว)

## ตรวจสอบก่อนใช้งานจริง

- ทดสอบหน้าตาการ์ดได้ที่ https://adaptivecards.io/designer (Host app: Microsoft Teams) โดยวาง
  `sample/adaptive-card-preview.json` ซึ่งสร้างจากสคริปต์นี้ด้วยข้อมูลตัวอย่าง 11 คน
- ถ้าขั้นตอน **Post card** ขึ้น `RequestEntityTooLarge` แปลว่า payload ยังเกิน 28 KB ของ Teams
  ให้ลด `MAX_TEAMS_PAYLOAD_BYTES` ท้ายไฟล์สคริปต์ (เช่น 26500 → 24000) แล้วบันทึกสคริปต์ใหม่ ไม่ต้องแก้ Flow
- ถ้าการ์ดขึ้นเตือน “ถูกย่ออัตโนมัติ” แปลว่าข้อมูลยาวมากจนต้องใช้การ์ดแบบย่อ — ลด `maxActiveUsers`
- ถ้าเห็นแถบสีแดง “พบสูตรหรือ Workbook Link ที่ยังไม่พร้อม” ให้แก้ `#REF!` / `#NAME?` ใน `PA_Summary` แล้วบันทึกไฟล์ก่อนรัน Flow ใหม่
