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

1. **ลบแถบแจ้งเตือน Error บนการ์ด** — เดิมเมื่อพบ `#REF!`/`#NAME?`/Formula Error ใน `PA_Summary` การ์ดจะขึ้นแถบสีแดง
   `⚠️ พบสูตรหรือ Workbook Link ที่ยังไม่พร้อม` พร้อมข้อความจำนวนจุดที่พบ ตอนนี้ **ตัดการแสดงผลแถบนี้ออก**
   เพื่อเพิ่มพื้นที่ให้เนื้อหาหลักของการ์ด (KPI / Zone / Group / User / Day Time)
   - การตรวจนับ Formula Error (`countFormulaErrors`), การเก็บ `warnings[]` และ `buildQuality()`
     (`data.quality`, `data.showWarning`) ยังคงทำงานและคำนวณค่าไว้ครบเหมือนเดิมในตัวสคริปต์
     เผื่อกลับมาใช้แสดงผลในอนาคต — ไม่มีผลกับสูตร/ตัวเลขของ KPI, Zone, Group, User หรือ Day Time แต่อย่างใด
   - ข้อความแนะนำแก้ `#REF!`/`#NAME?` ในสถานะ **ไม่พบข้อมูลเลย** (`showEmptyState`) ยังคงอยู่ตามเดิม
     เพราะเป็นคนละกรณีกับแถบแจ้งเตือนที่ถูกลบ

โครงสร้างและสูตรคำนวณของฟังก์ชันอื่นทั้งหมด (KPI / Zone / Group M-L / ราย User / Day Time /
Chart.HorizontalBar / การ์ดแบบย่อ) คงไว้ตามเดิมและยังทำงานได้สมบูรณ์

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
     | `maxActiveUsers` | `16` | แสดง User มีผลงานครบทุกคนเป็นค่าเริ่มต้น ค่านี้คือจำนวนขั้นต่ำที่คงไว้เมื่อการ์ดต้องย่อ (ว่าง/0 ใช้ค่าเริ่มต้น 16) |
     | `maxIdleUsers` | `8` | แสดง User ไม่มีผลงานครบทุกคนเป็นค่าเริ่มต้น ค่านี้คือจำนวนขั้นต่ำที่คงไว้เมื่อการ์ดต้องย่อ (ว่าง/0 ใช้ค่าเริ่มต้น 8) |
     | `maxDayUsers` | `12` | Day Time แสดงครบทุกคนเป็นค่าเริ่มต้น ค่านี้คือจำนวนขั้นต่ำที่คงไว้เมื่อการ์ดต้องย่อ (ว่าง/0 ใช้ค่าเริ่มต้น 12) |

3. **Post adaptive card in a chat or channel**
   - Post as: Flow bot • Post in: Channel/Chat ที่ต้องการ
   - Adaptive Card: `@{body('Run_script')?['result']}` (ผลลัพธ์ของ Run script เป็น JSON string อยู่แล้ว)

## ตรวจสอบก่อนใช้งานจริง

- ทดสอบหน้าตาการ์ดได้ที่ https://adaptivecards.io/designer (Host app: Microsoft Teams) โดยวาง
  `sample/adaptive-card-preview.json` ซึ่งสร้างจากสคริปต์นี้ด้วยข้อมูลตัวอย่าง 11 คน
- ถ้าขั้นตอน **Post card** ขึ้น `RequestEntityTooLarge` แปลว่า payload ยังเกิน 28 KB ของ Teams
  ให้ลด `MAX_TEAMS_PAYLOAD_BYTES` ท้ายไฟล์สคริปต์ (เช่น 26500 → 24000) แล้วบันทึกสคริปต์ใหม่ ไม่ต้องแก้ Flow
- ถ้าการ์ดขึ้นเตือน “ถูกย่ออัตโนมัติ” แปลว่าข้อมูลยาวมากจนต้องใช้การ์ดแบบย่อ — ลด `maxActiveUsers`
- การ์ดไม่แสดงแถบแจ้งเตือน Error ของ `PA_Summary` อีกต่อไป (ดูหัวข้อ “สิ่งที่อัปเดตรอบนี้”) จึงควรตรวจ
  `#REF!` / `#NAME?` ในชีต `PA_Summary` เองเป็นระยะ แล้วแก้ workbook links [1]/[2] ก่อนบันทึกไฟล์และรัน Flow ใหม่
