/**
 * getDailyProgress.ts — Office Script for Power Automate (v2 · Direct Adaptive Card)
 * 3BB OSP Improvement | Daily job tracking ราย User × Team × ZONE
 *
 * Flow สั้นที่สุด (3 ขั้น ไม่มี Parse JSON / ไม่มี Apply to each):
 *   Recurrence  →  Run script (getDailyProgress)  →  Post adaptive card in a chat or channel
 *   ช่อง Adaptive Card ใส่:  @{body('Run_script')?['result']}
 *
 * Source sheet : Sum_progress  (T=ZONE code, AH=STATUS Update, BY=Job ID, BZ=Priority,
 *                               CD=Assign_to_user, CK=Completedd_date)
 * Master sheet : PA_Summary    (A28:D46 = User / Team / Group / TargetPerDay, B8 = SLA%)
 * Input        : shift, reportDate, dashboardUrl, sourceUrl  (เว้นว่างได้ทั้งหมด)
 * Output       : string = Adaptive Card JSON พร้อมส่งเข้า Teams
 *
 * ── สิ่งที่เพิ่มจากเวอร์ชันเดิม ────────────────────────────────────────────────
 *  1. คืน "การ์ดสำเร็จรูป" เป็น string แทน typed JSON  → Flow ไม่ต้องมี Parse JSON อีกต่อไป
 *  2. 🎯 Target Team — รวม target ราย "ทีม/กลุ่ม" จาก master (Σ TargetPerDay ของสมาชิก)
 *     พร้อม % ต่อ target, จำนวนคนที่ผ่าน และงานค้างอัปเดตของทีม
 *  3. 🚨 Affected Users Missing Update — ตัวชี้วัดใหม่ 2 ทิศทาง
 *       • In Progress → Completed : งานปิดจริงแล้ว แต่สถานะยังเป็น In Progress (ต้องรีบอัปเดต)
 *       • Completed → Open        : สถานะ Completed แต่ยังไม่มีวันปิดงาน (ปิดไม่สมบูรณ์)
 *     นับรวม owner ที่ไม่มีใน master ด้วย (N/A / Unassigned) เหมือนตารางที่ทีมใช้อยู่
 *  4. การ์ดแสดง User ครบทุกคนของทุกทีม (ไม่ตัดชื่อ) + แยกหัวข้อรายทีม
 *  5. ย่อการ์ดอัตโนมัติ 10 ระดับ วัดขนาด "หลัง escape" กัน RequestEntityTooLarge (Teams ~28 KB)
 *     โดยลด "รูปแบบ" ก่อน แล้วค่อยลด "ข้อมูล" เป็นทางเลือกสุดท้าย
 * ─────────────────────────────────────────────────────────────────────────────
 *
 * ── FIX LOG ที่ยกมาจากเวอร์ชันเดิม (ยังคงไว้ทั้งหมด) ─────────────────────────
 *  • lastRow = rowIndex + rowCount (ไม่ใช่ rowCount เฉย ๆ)
 *  • cellToSerial() รองรับ serial+เวลา, YYYY-MM-DD, DD/MM/YYYY และปี พ.ศ.
 *  • จับคู่ Assign_to_user แบบ exact ก่อน แล้วค่อย substring โดยเรียงคีย์ยาวสุดก่อน + cache
 *  • slaPct normalize เป็น 0–100 เสมอ (เซลล์ % จะได้ 0.8 ไม่ใช่ 80)
 *  • EXCLUDE_STATUS คัด Cancel / Not Completed ออกจากการนับ
 * ─────────────────────────────────────────────────────────────────────────────
 */

// ── CONFIG: ชีตและคอลัมน์ ────────────────────────────────────────────────────
const SHEET_DATA: string = "Sum_progress";
const SHEET_MASTER: string = "PA_Summary";
const MASTER_RANGE: string = "A28:D46";   // User / Team / Group / TargetPerDay
const CELL_SLA: string = "B8";            // SLA %

const ZONES: string[] = ["RC2-NMA", "RC2-UBN", "RC3-KKN", "RC3-UDN"];

const COL_ZONE: string = "T";             // ZONE code
const COL_STATUS: string = "AH";          // STATUS Update  (สถานะที่ทีมกรอกใน Sum_progress)
const COL_JOBID: string = "BY";           // Job ID
const COL_PRIORITY: string = "BZ";        // Priority
const COL_USER: string = "CD";            // Assign_to_user
const COL_DONE: string = "CK";            // Completedd_date

/**
 * คอลัมน์ "สถานะจริงจากระบบต้นทาง" ใช้เทียบกับ AH เพื่อหางานที่ค้างอัปเดต
 * เว้นว่าง ("") = ใช้กติกาสำรองจากวันปิดงาน CK แทน:
 *    • In Progress + มีวันปิดงาน  → ต้องอัปเดตเป็น Completed
 *    • Completed  + ไม่มีวันปิดงาน → ปิดงานไม่สมบูรณ์ (ย้อนกลับเป็น Open)
 * ถ้าชีตมีคอลัมน์สถานะต้นทาง เช่น "AI" ให้ใส่ตัวอักษรคอลัมน์ตรงนี้ได้เลย
 */
const COL_REF_STATUS: string = "";

// ── CONFIG: กติกาการนับ ──────────────────────────────────────────────────────
const EXCLUDE_STATUS: string[] = ["cancel", "not complet"];  // สถานะที่ไม่นับ
const TZ_OFFSET_HOURS: number = 7;        // ใช้เฉพาะตอน reportDate ว่าง (Asia/Bangkok)
const MAX_JOBS_PER_USER: number = 6;      // จำนวน Job ID ค้าง ที่โชว์ต่อคน (ในส่วนซ่อน/แสดง)
const MAX_JOBS_TEXT: number = 180;        // ความยาวข้อความ job สูงสุดต่อคน

// ── CONFIG: ขนาดการ์ด ────────────────────────────────────────────────────────
/**
 * Teams รับ Adaptive Card ได้ ~28 KB ต่อข้อความ และ Power Automate ส่งการ์ดเป็น JSON string
 * ซ้อนอีกชั้น ทุก " และ \ จึงถูก escape เพิ่ม 1 byte — ต้องวัดขนาดหลัง escape
 * ถ้ายังเจอ RequestEntityTooLarge ให้ลดค่านี้ (เช่น 26500 → 24000)
 */
const MAX_TEAMS_PAYLOAD_BYTES: number = 26500;
const MISS_CHART_POINTS: number = 8;      // จำนวนแท่งในกราฟ Top ค้างอัปเดต
const LINE_SEP: string = "\n\n";          // ตัวคั่นบรรทัดที่ Teams รองรับแน่นอน

// ── TYPES ────────────────────────────────────────────────────────────────────
type CellValue = string | number | boolean;

interface UserRow {
  user: string;          // ชื่อที่ใช้แสดง (master คอลัมน์ A)
  team: string;          // Assign_to_user ตามที่ระบบใช้ (master คอลัมน์ B)
  group: string;         // กลุ่ม M / L (master คอลัมน์ C)
  teamKey: string;       // คีย์ทีมที่ใช้จัดกลุ่มบนการ์ด
  zone: string;          // โซนที่มีงานมากที่สุด
  target: number;        // TargetPerDay (master คอลัมน์ D)
  complete: number;      // งานที่ปิดแล้วสะสม
  doneToday: number;     // ปิดได้ในวันที่รายงาน
  inProgress: number;    // งานที่ยัง In Progress
  pct: number;           // doneToday / target
  pass: boolean;
  result: string;
  jobs: string;          // Job ID ค้าง (ข้อความสั้น)
  missTotal: number;     // งานค้างอัปเดตทั้งหมดของคนนี้
  missToClose: number;   // In Progress → Completed
  missToOpen: number;    // Completed → Open
}

interface TeamRow {
  team: string;          // ชื่อทีม/กลุ่ม
  members: number;       // จำนวนคนในทีม
  target: number;        // 🎯 Target team = Σ TargetPerDay ของสมาชิก
  doneToday: number;
  complete: number;
  inProgress: number;
  pct: number;           // doneToday / target
  passCount: number;
  missTotal: number;
  missToClose: number;
  icon: string;
  color: string;
  userIndex: number[];   // ตำแหน่งสมาชิกใน users[]
}

interface MissRow {
  owner: string;         // User / Owner ตามที่ปรากฏในชีต (รวม N/A, Unassigned)
  total: number;         // Total Diff
  toOpen: number;        // Completed → Open
  toClose: number;       // In Progress → Completed
  known: boolean;        // true = จับคู่กับ master ได้
}

interface ZoneRow {
  zone: string;
  total: number;
  complete: number;
  inProgress: number;
  pctComplete: number;
  doneToday: number;
  missToClose: number;
  usersPass: string;
  icon: string;
  color: string;
}

interface CardModel {
  title: string;
  shift: string;
  reportDate: string;
  generatedAt: string;
  slaPct: number;
  missRule: string;
  dashboardUrl: string;
  sourceUrl: string;
  warnings: string[];

  total: number;
  complete: number;
  inProgress: number;
  pctComplete: number;
  doneToday: number;

  targetAll: number;
  passCount: number;
  usersTotal: number;
  teamsTotal: number;

  missTotal: number;
  missToOpen: number;
  missToClose: number;
  missOwners: number;
  missUnknown: number;

  zones: ZoneRow[];
  teams: TeamRow[];
  users: UserRow[];
  miss: MissRow[];
}

/** ระดับรายละเอียดของการ์ด ใช้ตอนย่อให้พอดีลิมิต Teams */
interface CardOpt {
  showJobs: boolean;     // ส่วนซ่อน/แสดง "Job ค้างรายคน"
  showCharts: boolean;   // Chart.HorizontalBar
  missLimit: number;     // จำนวน Owner ที่แสดงในส่วนค้างอัปเดต (ตัดข้อมูล = ทางเลือกสุดท้าย)
  missTop: number;       // กี่อันดับแรกที่แสดงเป็นตาราง 4 คอลัมน์ (ที่เหลือแสดงเป็น FactSet)
  userMode: number;      // 0 = ตารางเต็ม, 1 = FactSet รายคน, 2 = ข้อความรวมรายทีม
}

// ── DATE HELPERS ─────────────────────────────────────────────────────────────
function pad2(n: number): string {
  return ("0" + n).slice(-2);
}

/** วันที่/เวลา ณ โซนเวลาที่กำหนด (script runtime เป็น UTC เสมอ) */
function localParts(offsetHours: number): Date {
  const now: Date = new Date();
  return new Date(now.getTime() + offsetHours * 3600000);
}

function todayISO(offsetHours: number): string {
  const d: Date = localParts(offsetHours);
  return d.getUTCFullYear() + "-" + pad2(d.getUTCMonth() + 1) + "-" + pad2(d.getUTCDate());
}

function nowHHMM(offsetHours: number): string {
  const d: Date = localParts(offsetHours);
  return pad2(d.getUTCHours()) + ":" + pad2(d.getUTCMinutes());
}

/** Excel serial (ระบบ 1900) จากวันที่ YYYY-MM-DD */
function isoToSerial(iso: string): number {
  const p: string[] = iso.split("-");
  const y: number = parseInt(p[0], 10);
  const m: number = parseInt(p[1], 10);
  const d: number = parseInt(p[2], 10);
  if (isNaN(y) || isNaN(m) || isNaN(d)) { return -1; }
  return Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569;
}

/** วันที่ที่เก็บเป็นข้อความ: YYYY-MM-DD, DD/MM/YYYY, รองรับปี พ.ศ. */
function textDateToSerial(raw: string): number {
  let y: number = 0;
  let m: number = 0;
  let d: number = 0;

  if (raw.indexOf("-") > 0) {
    const p: string[] = raw.split("-");
    if (p.length < 3) { return -1; }
    y = parseInt(p[0], 10);
    m = parseInt(p[1], 10);
    d = parseInt(p[2].substring(0, 2), 10);
  } else if (raw.indexOf("/") > 0) {
    const p: string[] = raw.split("/");
    if (p.length < 3) { return -1; }
    d = parseInt(p[0], 10);
    m = parseInt(p[1], 10);
    y = parseInt(p[2].substring(0, 4), 10);
  } else {
    return -1;
  }

  if (isNaN(y) || isNaN(m) || isNaN(d)) { return -1; }
  if (y > 2400) { y = y - 543; }   // พ.ศ. -> ค.ศ.
  return Math.round(Date.UTC(y, m - 1, d) / 86400000) + 25569;
}

/** normalize ค่าในเซลล์วันที่ให้เป็น serial แบบตัดเวลาออก (-1 = ไม่ใช่วันที่) */
function cellToSerial(v: CellValue): number {
  if (v === null || v === undefined || v === "") { return -1; }
  if (typeof v === "number") { return Math.floor(v); }
  if (typeof v === "boolean") { return -1; }

  const s: string = String(v).trim();
  if (!s) { return -1; }

  const asNum: number = Number(s);
  if (!isNaN(asNum) && asNum > 0) { return Math.floor(asNum); }

  return textDateToSerial(s);
}

// ── SHEET HELPERS ────────────────────────────────────────────────────────────
/** แถวสุดท้ายจริง (1-based) — getRowCount() คือ "จำนวนแถว" ไม่ใช่เลขแถวสุดท้าย */
function lastRowOf(sh: ExcelScript.Worksheet): number {
  const used: ExcelScript.Range = sh.getUsedRange(true);
  if (!used) { return 0; }
  return used.getRowIndex() + used.getRowCount();
}

function readCol(sh: ExcelScript.Worksheet, letter: string, lastRow: number): CellValue[] {
  const out: CellValue[] = [];
  if (!letter || lastRow < 2) { return out; }
  const values: CellValue[][] = sh.getRange(letter + "2:" + letter + lastRow).getValues();
  for (let i: number = 0; i < values.length; i++) {
    out.push(values[i][0]);
  }
  return out;
}

/** เลขคอลัมน์จากตัวอักษร (A=1) ใช้ตรวจหัวตาราง */
function colNum(letter: string): number {
  let n: number = 0;
  const s: string = letter.toUpperCase();
  for (let i: number = 0; i < s.length; i++) {
    n = n * 26 + (s.charCodeAt(i) - 64);
  }
  return n;
}

// ── CLASSIFIERS ──────────────────────────────────────────────────────────────
/** "" = ไม่นับ | "done" = ปิดงานแล้ว | "wip" = กำลังทำ */
function classifyStatus(raw: string): string {
  const s: string = raw.trim().toLowerCase();
  if (!s) { return ""; }
  for (let i: number = 0; i < EXCLUDE_STATUS.length; i++) {
    if (s.indexOf(EXCLUDE_STATUS[i]) >= 0) { return ""; }
  }
  if (s.indexOf("complet") >= 0) { return "done"; }
  if (s.indexOf("progress") >= 0) { return "wip"; }
  return "";
}

/** สถานะจากระบบต้นทาง (COL_REF_STATUS): "done" = ปิดแล้ว | "open" = ยังไม่ปิด | "" = ไม่ทราบ */
function classifyRef(raw: string): string {
  const s: string = raw.trim().toLowerCase();
  if (!s) { return ""; }
  if (s.indexOf("cancel") >= 0) { return ""; }
  if (s.indexOf("not complet") >= 0) { return "open"; }
  if (s.indexOf("complet") >= 0 || s.indexOf("close") >= 0 || s.indexOf("done") >= 0) { return "done"; }
  if (s.indexOf("open") >= 0 || s.indexOf("progress") >= 0 || s.indexOf("pending") >= 0 ||
    s.indexOf("new") >= 0 || s.indexOf("wip") >= 0) { return "open"; }
  return "";
}

/**
 * ย่อชื่อ Owner ให้สั้นแต่ยังชี้ตัวคนได้ เช่น
 *   "Optimize (L) | Nqmoptnmaxtianchai"  ->  "(L) Nqmoptnmaxtianchai"
 * ทำให้ตารางค้างอัปเดตแสดงได้ครบทุกคนโดยไม่ชนลิมิตขนาดการ์ด
 */
function compactOwner(raw: string): string {
  const s: string = String(raw || "").trim();
  const bar: number = s.indexOf("|");
  if (bar < 0) { return s; }
  const left: string = s.substring(0, bar);
  const right: string = s.substring(bar + 1).trim();
  const open: number = left.indexOf("(");
  const close: number = left.indexOf(")");
  const tag: string = (open >= 0 && close > open) ? left.substring(open, close + 1) : "";
  if (!right) { return tag ? tag : s; }
  return tag ? tag + " " + right : right;
}

/** ชื่อทีมสำหรับแสดงผล — กลุ่มที่เป็นรหัสสั้น (M / L) เติมคำว่า Team ให้อ่านง่าย */
function teamLabel(key: string): string {
  const k: string = String(key || "").trim();
  if (k.length <= 2) { return "Team " + k.toUpperCase(); }
  return k;
}

function normKey(raw: string): string {
  const i: number = raw.indexOf("|");
  return (i >= 0 ? raw.substring(i + 1) : raw).trim().toLowerCase();
}

/** ป้ายชื่อ owner สำหรับตารางค้างอัปเดต — ค่าว่าง = Unassigned, N/A = N/A */
function ownerLabel(raw: string): string {
  const s: string = String(raw || "").trim();
  if (!s) { return "Unassigned"; }
  const low: string = s.toLowerCase();
  if (low === "n/a" || low === "na" || low === "-" || low === "unassigned") {
    return low === "unassigned" ? "Unassigned" : "N/A";
  }
  return s;
}

function joinJobs(list: string[], wipTotal: number): string {
  if (list.length === 0) { return "-"; }
  let text: string = list.join(" | ");
  const hidden: number = wipTotal - list.length;
  if (hidden > 0) { text = text + " (+" + hidden + " more)"; }
  if (text.length > MAX_JOBS_TEXT) { text = text.substring(0, MAX_JOBS_TEXT - 1) + "…"; }
  return text;
}

// ── FORMAT HELPERS ───────────────────────────────────────────────────────────
function formatInt(value: number): string {
  const neg: boolean = value < 0;
  let head: string = String(Math.round(Math.abs(value)));
  let tail: string = "";
  while (head.length > 3) {
    tail = "," + head.substring(head.length - 3) + tail;
    head = head.substring(0, head.length - 3);
  }
  return (neg ? "-" : "") + head + tail;
}

function percent(numerator: number, denominator: number): number {
  if (denominator <= 0) { return 0; }
  return Math.round((numerator / denominator) * 1000) / 10;
}

function formatPct(value: number): string {
  return String(Math.round(value * 10) / 10) + "%";
}

/** ไอคอน/สีตามระดับผลงานเทียบ SLA */
function markPct(pct: number, sla: number): string[] {
  if (pct >= sla) { return ["🟢", "Good"]; }
  if (pct >= sla - 20) { return ["🟡", "Warning"]; }
  return ["🔴", "Attention"]; 
}

function shortName(s: string, max: number): string {
  const t: string = String(s || "").trim();
  if (t.length <= max) { return t; }
  return t.substring(0, max - 1) + "…";
}

// ── MAIN ─────────────────────────────────────────────────────────────────────
function main(
  workbook: ExcelScript.Workbook,
  shift: string = "Morning",
  reportDate: string = "",
  dashboardUrl: string = "",
  sourceUrl: string = ""
): string {

  const warnings: string[] = [];

  const isEvening: boolean = String(shift || "").trim().toLowerCase().indexOf("even") >= 0;
  const shiftName: string = isEvening ? "Evening" : "Morning";

  const date: string = (reportDate && reportDate.length === 10) ? reportDate : todayISO(TZ_OFFSET_HOURS);
  const serial: number = isoToSerial(date);
  if (serial < 0) { throw new Error("reportDate ไม่ถูกต้อง ต้องเป็นรูปแบบ YYYY-MM-DD : " + reportDate); }

  const sp: ExcelScript.Worksheet = workbook.getWorksheet(SHEET_DATA);
  const pa: ExcelScript.Worksheet = workbook.getWorksheet(SHEET_MASTER);
  if (!sp) { throw new Error("ไม่พบชีต " + SHEET_DATA); }
  if (!pa) { throw new Error("ไม่พบชีต " + SHEET_MASTER); }

  const lastRow: number = lastRowOf(sp);
  if (lastRow < 2) { throw new Error("ชีต " + SHEET_DATA + " ไม่มีข้อมูล"); }

  // เตือน (ไม่ throw) ถ้าหัวตารางเลื่อนจากที่คาดไว้ — ขึ้นเป็นแถบสีบนการ์ดด้วย
  const headRow: CellValue[][] = sp.getRange(COL_ZONE + "1:" + COL_DONE + "1").getValues();
  const headBase: number = colNum(COL_ZONE);
  const headAt = (letter: string): string => {
    const idx: number = colNum(letter) - headBase;
    if (idx < 0 || idx >= headRow[0].length) { return ""; }
    return String(headRow[0][idx] || "").trim().toLowerCase();
  };
  const expectHead: string[][] = [
    [COL_ZONE, "zone"], [COL_STATUS, "status"], [COL_JOBID, "job"],
    [COL_PRIORITY, "priority"], [COL_USER, "assign"], [COL_DONE, "complet"]
  ];
  for (let h: number = 0; h < expectHead.length; h++) {
    const actual: string = headAt(expectHead[h][0]);
    if (actual && actual.indexOf(expectHead[h][1]) < 0) {
      const msg: string = "คอลัมน์ " + expectHead[h][0] + " หัวตารางคือ \"" + actual +
        "\" (คาดว่าจะมีคำว่า \"" + expectHead[h][1] + "\")";
      console.log("⚠️ " + msg);
      warnings.push(msg);
    }
  }

  // ── อ่านข้อมูลทีละคอลัมน์ (อ่านเฉพาะที่ใช้ ลดปริมาณเซลล์) ──
  const zoneV: CellValue[] = readCol(sp, COL_ZONE, lastRow);
  const statV: CellValue[] = readCol(sp, COL_STATUS, lastRow);
  const jobV: CellValue[] = readCol(sp, COL_JOBID, lastRow);
  const priV: CellValue[] = readCol(sp, COL_PRIORITY, lastRow);
  const userV: CellValue[] = readCol(sp, COL_USER, lastRow);
  const doneV: CellValue[] = readCol(sp, COL_DONE, lastRow);
  const refV: CellValue[] = COL_REF_STATUS ? readCol(sp, COL_REF_STATUS, lastRow) : [];
  const useRef: boolean = refV.length > 0;

  const missRule: string = useRef
    ? "เทียบสถานะใน " + SHEET_DATA + " (" + COL_STATUS + ") กับสถานะต้นทาง (" + COL_REF_STATUS + ")"
    : "In Progress ที่มีวันปิดงานแล้ว = ต้องอัปเดตเป็น Completed • Completed ที่ยังไม่มีวันปิดงาน = ปิดไม่สมบูรณ์";

  // ── master: user / team / group / target ──
  const master: CellValue[][] = pa.getRange(MASTER_RANGE).getValues();

  let slaPct: number = Number(pa.getRange(CELL_SLA).getValue());
  if (isNaN(slaPct) || slaPct <= 0) { slaPct = 80; }
  if (slaPct <= 1) { slaPct = slaPct * 100; }   // เซลล์จัดรูปแบบ % จะได้ 0.8 ไม่ใช่ 80
  slaPct = Math.round(slaPct);

  const users: UserRow[] = [];
  for (let r: number = 0; r < master.length; r++) {
    const name: string = String(master[r][0] || "").trim();
    const team: string = String(master[r][1] || "").trim();
    if (!name || !team) { continue; }
    const group: string = String(master[r][2] || "").trim();
    const target: number = Number(master[r][3]) || 0;
    users.push({
      user: name,
      team: team,
      group: group,
      teamKey: group ? group : team,   // จัดกลุ่มบนการ์ดด้วย Group (M/L) ถ้ามี
      zone: "-",
      target: target,
      complete: 0,
      doneToday: 0,
      inProgress: 0,
      pct: 0,
      pass: false,
      result: "",
      jobs: "",
      missTotal: 0,
      missToClose: 0,
      missToOpen: 0
    });
  }
  if (users.length === 0) { throw new Error("ไม่พบรายชื่อใน " + SHEET_MASTER + "!" + MASTER_RANGE); }

  // ── ตารางคีย์สำหรับจับคู่ Assign_to_user (คีย์ยาวสุดก่อน กัน MINI-1 ชน MINI-11) ──
  const keyList: string[] = [];
  const keyOwner: number[] = [];
  for (let i: number = 0; i < users.length; i++) {
    const tk: string = normKey(users[i].team);
    const uk: string = users[i].user.trim().toLowerCase();
    if (tk.length >= 2) { keyList.push(tk); keyOwner.push(i); }
    if (uk.length >= 2 && uk !== tk) { keyList.push(uk); keyOwner.push(i); }
  }
  for (let a: number = 0; a < keyList.length; a++) {
    for (let b: number = a + 1; b < keyList.length; b++) {
      if (keyList[b].length > keyList[a].length) {
        const tk: string = keyList[a]; keyList[a] = keyList[b]; keyList[b] = tk;
        const to: number = keyOwner[a]; keyOwner[a] = keyOwner[b]; keyOwner[b] = to;
      }
    }
  }

  const userCache: { [raw: string]: number } = {};
  const resolveUser = (raw: string): number => {
    const v: string = String(raw || "").trim().toLowerCase();
    if (!v) { return -1; }
    if (userCache[v] !== undefined) { return userCache[v]; }

    let found: number = -1;
    for (let k: number = 0; k < keyList.length; k++) {
      if (v === keyList[k]) { found = keyOwner[k]; break; }
    }
    if (found < 0) {
      for (let k: number = 0; k < keyList.length; k++) {
        if (v.indexOf(keyList[k]) >= 0) { found = keyOwner[k]; break; }
      }
    }
    userCache[v] = found;
    return found;
  };

  const zoneCache: { [raw: string]: number } = {};
  const resolveZone = (raw: string): number => {
    const v: string = String(raw || "").trim().toUpperCase();
    if (!v) { return -1; }
    if (zoneCache[v] !== undefined) { return zoneCache[v]; }

    let found: number = -1;
    for (let z: number = 0; z < ZONES.length; z++) {
      if (v === ZONES[z]) { found = z; break; }
    }
    if (found < 0) {
      for (let z: number = 0; z < ZONES.length; z++) {
        const parts: string[] = ZONES[z].split("-");
        const suffix: string = parts.length > 1 ? parts[1] : ZONES[z];
        if (suffix.length >= 2 && v.indexOf(suffix) >= 0) { found = z; break; }
      }
    }
    zoneCache[v] = found;
    return found;
  };

  // ── ตัวสะสม ──
  const zoneAgg: ZoneRow[] = [];
  for (let z: number = 0; z < ZONES.length; z++) {
    zoneAgg.push({
      zone: ZONES[z], total: 0, complete: 0, inProgress: 0,
      pctComplete: 0, doneToday: 0, missToClose: 0, usersPass: "0/0",
      icon: "⚪", color: "Default"
    });
  }

  const zoneHit: number[][] = [];
  const jobsOf: string[][] = [];
  for (let i: number = 0; i < users.length; i++) {
    const row: number[] = [];
    for (let z: number = 0; z < ZONES.length; z++) { row.push(0); }
    zoneHit.push(row);
    jobsOf.push([]);
  }

  // ตารางค้างอัปเดต (เก็บตาม owner ที่ปรากฏจริงในชีต รวมคนที่ไม่มีใน master)
  const missIndex: { [owner: string]: number } = {};
  const missRows: MissRow[] = [];
  const missAdd = (owner: string, known: boolean, toClose: number, toOpen: number): void => {
    let idx: number = missIndex[owner] === undefined ? -1 : missIndex[owner];
    if (idx < 0) {
      idx = missRows.length;
      missIndex[owner] = idx;
      missRows.push({ owner: owner, total: 0, toOpen: 0, toClose: 0, known: known });
    }
    missRows[idx].toClose += toClose;
    missRows[idx].toOpen += toOpen;
    missRows[idx].total += toClose + toOpen;
  };

  // ── สแกนครั้งเดียว ──
  for (let i: number = 0; i < statV.length; i++) {
    const kind: string = classifyStatus(String(statV[i] || ""));
    if (!kind) { continue; }

    const isDone: boolean = kind === "done";
    const isWip: boolean = kind === "wip";
    const doneSerial: number = cellToSerial(doneV[i]);
    const hasDoneDate: boolean = doneSerial > 0;
    const doneToday: boolean = isDone && doneSerial === serial;

    // งานค้างอัปเดต 2 ทิศทาง
    let toClose: number = 0;   // In Progress → Completed
    let toOpen: number = 0;    // Completed → Open
    if (useRef) {
      const ref: string = classifyRef(String(refV[i] || ""));
      if (isWip && ref === "done") { toClose = 1; }
      if (isDone && ref === "open") { toOpen = 1; }
    } else {
      if (isWip && hasDoneDate) { toClose = 1; }
      if (isDone && !hasDoneDate) { toOpen = 1; }
    }

    const zi: number = resolveZone(String(zoneV[i] || ""));
    if (zi >= 0) {
      zoneAgg[zi].total++;
      if (isDone) { zoneAgg[zi].complete++; }
      if (isWip) { zoneAgg[zi].inProgress++; }
      if (doneToday) { zoneAgg[zi].doneToday++; }
      zoneAgg[zi].missToClose += toClose;
    }

    const ui: number = resolveUser(String(userV[i] || ""));

    if (toClose > 0 || toOpen > 0) {
      const label: string = ui >= 0
        ? compactOwner(users[ui].team)
        : compactOwner(ownerLabel(String(userV[i] || "")));
      missAdd(label, ui >= 0, toClose, toOpen);
    }

    if (ui < 0) { continue; }

    if (zi >= 0) { zoneHit[ui][zi]++; }

    users[ui].missToClose += toClose;
    users[ui].missToOpen += toOpen;
    users[ui].missTotal += toClose + toOpen;

    if (isDone) {
      users[ui].complete++;
      if (doneToday) { users[ui].doneToday++; }
    }
    if (isWip) {
      users[ui].inProgress++;
      if (jobsOf[ui].length < MAX_JOBS_PER_USER) {
        const jid: string = String(jobV[i] || "-").trim();
        const pri: string = String(priV[i] || "-").trim();
        jobsOf[ui].push(jid + " [" + pri + "]");
      }
    }
  }

  // ── สรุปผลราย user ──
  let passCount: number = 0;
  for (let i: number = 0; i < users.length; i++) {
    const u: UserRow = users[i];

    let best: number = -1;
    let bestV: number = 0;
    for (let z: number = 0; z < ZONES.length; z++) {
      if (zoneHit[i][z] > bestV) { bestV = zoneHit[i][z]; best = z; }
    }
    u.zone = best >= 0 ? ZONES[best] : "-";

    u.pct = u.target > 0 ? Math.round((u.doneToday / u.target) * 100) : 0;
    u.pass = u.target > 0 && u.doneToday >= u.target;
    u.jobs = joinJobs(jobsOf[i], u.inProgress);

    if (u.missToClose > 0) {
      u.result = "🚨 ค้างอัปเดต " + u.missToClose + " job";
    } else if (!isEvening) {
      u.result = u.inProgress === 0
        ? "⛔ ไม่มีงานรอปิด"
        : "🔵 " + u.doneToday + "/" + u.target + " (ค้าง " + u.inProgress + ")";
    } else {
      u.result = u.pass
        ? "✅ Pass " + u.doneToday + "/" + u.target
        : (u.doneToday === 0 ? "⛔ 0/" + u.target : "⚠️ Below " + u.doneToday + "/" + u.target);
    }

    if (u.pass) { passCount++; }
  }

  // ── สรุปราย team (Target team = Σ TargetPerDay ของสมาชิก) ──
  const teamIndex: { [key: string]: number } = {};
  const teams: TeamRow[] = [];
  for (let i: number = 0; i < users.length; i++) {
    const key: string = users[i].teamKey;
    let ti: number = teamIndex[key] === undefined ? -1 : teamIndex[key];
    if (ti < 0) {
      ti = teams.length;
      teamIndex[key] = ti;
      teams.push({
        team: key, members: 0, target: 0, doneToday: 0, complete: 0, inProgress: 0,
        pct: 0, passCount: 0, missTotal: 0, missToClose: 0,
        icon: "⚪", color: "Default", userIndex: []
      });
    }
    const t: TeamRow = teams[ti];
    t.members++;
    t.target += users[i].target;
    t.doneToday += users[i].doneToday;
    t.complete += users[i].complete;
    t.inProgress += users[i].inProgress;
    t.missTotal += users[i].missTotal;
    t.missToClose += users[i].missToClose;
    if (users[i].pass) { t.passCount++; }
    t.userIndex.push(i);
  }
  for (let t: number = 0; t < teams.length; t++) {
    teams[t].pct = percent(teams[t].doneToday, teams[t].target);
    const mark: string[] = markPct(teams[t].pct, slaPct);
    teams[t].icon = mark[0];
    teams[t].color = mark[1];
    // เรียงสมาชิกในทีม: ค้างอัปเดตมากสุดก่อน → งานค้าง → ผลงานวันนี้
    teams[t].userIndex.sort((a: number, b: number): number => {
      if (users[b].missToClose !== users[a].missToClose) { return users[b].missToClose - users[a].missToClose; }
      if (!isEvening && users[b].inProgress !== users[a].inProgress) { return users[b].inProgress - users[a].inProgress; }
      if (users[b].doneToday !== users[a].doneToday) { return users[b].doneToday - users[a].doneToday; }
      return users[a].user < users[b].user ? -1 : (users[a].user > users[b].user ? 1 : 0);
    });
  }

  // ── สรุปราย zone ──
  for (let z: number = 0; z < ZONES.length; z++) {
    let inZone: number = 0;
    let passInZone: number = 0;
    for (let i: number = 0; i < users.length; i++) {
      if (users[i].zone === ZONES[z]) {
        inZone++;
        if (users[i].pass) { passInZone++; }
      }
    }
    zoneAgg[z].usersPass = passInZone + "/" + inZone;
    zoneAgg[z].pctComplete = percent(zoneAgg[z].complete, zoneAgg[z].total);
    const mark: string[] = markPct(zoneAgg[z].pctComplete, slaPct);
    zoneAgg[z].icon = mark[0];
    zoneAgg[z].color = mark[1];
  }

  // ── ยอดรวม ──
  let total: number = 0;
  let complete: number = 0;
  let wip: number = 0;
  let doneTodayAll: number = 0;
  for (let z: number = 0; z < ZONES.length; z++) {
    total += zoneAgg[z].total;
    complete += zoneAgg[z].complete;
    wip += zoneAgg[z].inProgress;
    doneTodayAll += zoneAgg[z].doneToday;
  }

  let targetAll: number = 0;
  for (let i: number = 0; i < users.length; i++) { targetAll += users[i].target; }

  // เรียงตารางค้างอัปเดต: Total Diff มากสุดก่อน แล้วค่อย In Progress → Completed
  missRows.sort((a: MissRow, b: MissRow): number => {
    if (b.total !== a.total) { return b.total - a.total; }
    if (b.toClose !== a.toClose) { return b.toClose - a.toClose; }
    return a.owner < b.owner ? -1 : (a.owner > b.owner ? 1 : 0);
  });

  let missTotal: number = 0;
  let missToOpen: number = 0;
  let missToClose: number = 0;
  let missUnknown: number = 0;
  for (let m: number = 0; m < missRows.length; m++) {
    missTotal += missRows[m].total;
    missToOpen += missRows[m].toOpen;
    missToClose += missRows[m].toClose;
    if (!missRows[m].known) { missUnknown += missRows[m].total; }
  }

  // เรียงทีม: ทีมที่ค้างอัปเดตมากสุดขึ้นก่อน แล้วค่อยตาม % ที่ต่ำสุด
  teams.sort((a: TeamRow, b: TeamRow): number => {
    if (b.missToClose !== a.missToClose) { return b.missToClose - a.missToClose; }
    if (a.pct !== b.pct) { return a.pct - b.pct; }
    return a.team < b.team ? -1 : (a.team > b.team ? 1 : 0);
  });

  const model: CardModel = {
    title: isEvening
      ? "🌙 สรุปผลเย็น — OSP Improvement NER"
      : "🌅 แผนงานเช้า — OSP Improvement NER",
    shift: shiftName,
    reportDate: date,
    generatedAt: nowHHMM(TZ_OFFSET_HOURS),
    slaPct: slaPct,
    missRule: missRule,
    dashboardUrl: String(dashboardUrl || "").trim(),
    sourceUrl: String(sourceUrl || "").trim(),
    warnings: warnings,

    total: total,
    complete: complete,
    inProgress: wip,
    pctComplete: percent(complete, total),
    doneToday: doneTodayAll,

    targetAll: targetAll,
    passCount: passCount,
    usersTotal: users.length,
    teamsTotal: teams.length,

    missTotal: missTotal,
    missToOpen: missToOpen,
    missToClose: missToClose,
    missOwners: missRows.length,
    missUnknown: missUnknown,

    zones: zoneAgg,
    teams: teams,
    users: users,
    miss: missRows
  };

  return buildAdaptiveCardJson(model);
}

// ── CARD: ตัวเลือกการย่อขนาด ─────────────────────────────────────────────────
/**
 * ไล่ระดับจาก "ละเอียดสุด" ไป "ย่อสุด" แล้วเลือกอันแรกที่ขนาดไม่เกินลิมิต Teams
 * หลักการ: ลด "รูปแบบ" ก่อนเสมอ แล้วค่อยลด "ข้อมูล" เป็นทางเลือกสุดท้าย
 *   tier 0-1 : ตัดรายการ Job ค้างรายคนออก
 *   tier 2   : ราย User เปลี่ยนจากตาราง 3 คอลัมน์ เป็น FactSet (ยังครบทุกคน)
 *   tier 3-5 : ลดจำนวนแถวตารางค้างอัปเดต 12 → 8 → 0 (ที่เหลือย้ายไป FactSet ครบทุก Owner)
 *   tier 6-7 : ตัดกราฟ แล้วย่อ User เป็นข้อความรวมรายทีม
 *   tier 8-9 : เริ่มตัดจำนวน Owner ที่แสดง (40 → 20)
 *   สุดท้าย  : การ์ดแบบย่อ (สรุปตัวเลขล้วน)
 */
function buildAdaptiveCardJson(data: CardModel): string {
  const all: number = data.miss.length;
  const tiers: CardOpt[] = [
    { showJobs: true, showCharts: true, missLimit: all, missTop: all, userMode: 0 },
    { showJobs: false, showCharts: true, missLimit: all, missTop: all, userMode: 0 },
    { showJobs: false, showCharts: true, missLimit: all, missTop: all, userMode: 1 },
    { showJobs: false, showCharts: true, missLimit: all, missTop: 12, userMode: 1 },
    { showJobs: false, showCharts: true, missLimit: all, missTop: 8, userMode: 1 },
    { showJobs: false, showCharts: true, missLimit: all, missTop: 0, userMode: 1 },
    { showJobs: false, showCharts: false, missLimit: all, missTop: 0, userMode: 1 },
    { showJobs: false, showCharts: false, missLimit: all, missTop: 0, userMode: 2 },
    { showJobs: false, showCharts: false, missLimit: 40, missTop: 0, userMode: 2 },
    { showJobs: false, showCharts: false, missLimit: 20, missTop: 0, userMode: 2 }
  ];

  for (let i: number = 0; i < tiers.length; i++) {
    const json: string = JSON.stringify(buildAdaptiveCard(data, tiers[i]));
    const bytes: number = payloadByteLength(json);
    if (bytes <= MAX_TEAMS_PAYLOAD_BYTES) {
      console.log("Adaptive Card: tier " + i + " • " + bytes + "/" + MAX_TEAMS_PAYLOAD_BYTES + " bytes");
      return json;
    }
  }

  const compact: string = JSON.stringify(buildCompactCard(data));
  console.log("Adaptive Card: compact fallback • " + payloadByteLength(compact) + " bytes");
  return compact;
}

// ── CARD: โครงหลัก ───────────────────────────────────────────────────────────
function buildAdaptiveCard(data: CardModel, opt: CardOpt): object {
  const body: object[] = [];

  appendHeader(body, data);
  appendWarning(body, data);
  appendKpi(body, data);
  appendMissing(body, data, opt);
  appendTeams(body, data, opt);
  appendUsers(body, data, opt);
  appendZones(body, data);
  if (opt.showJobs) { appendJobs(body, data); }

  body.push(cardText("🔗 ที่มา: " + SHEET_DATA + " (" + COL_STATUS + "/" + COL_USER + "/" + COL_DONE +
    ") • Target จาก " + SHEET_MASTER + "!" + MASTER_RANGE,
    { size: "Small", isSubtle: true, separator: true, spacing: "Medium" }));

  const actions: object[] = [];
  if (opt.showJobs) {
    actions.push({ type: "Action.ToggleVisibility", title: "🧾 Job ค้างรายคน", targetElements: ["jobsDetail"] });
  }
  actions.push({ type: "Action.ToggleVisibility", title: "🗺️ ซ่อน/แสดงโซน", targetElements: ["zoneDetail"] });
  if (data.dashboardUrl) {
    actions.push({ type: "Action.OpenUrl", title: "📊 Dashboard", url: data.dashboardUrl });
  }
  if (data.sourceUrl) {
    actions.push({ type: "Action.OpenUrl", title: "📁 ไฟล์ต้นทาง", url: data.sourceUrl });
  }

  return {
    $schema: "https://adaptivecards.io/schemas/adaptive-card.json",
    type: "AdaptiveCard",
    version: "1.5",
    fallbackText: "Daily KPI OSP Improvement NER — กรุณาเปิดด้วย Microsoft Teams เวอร์ชันล่าสุด",
    msteams: { width: "Full" },
    body: body,
    actions: actions
  };
}

function appendHeader(body: object[], data: CardModel): void {
  body.push({
    type: "Container",
    style: "emphasis",
    bleed: true,
    items: [{
      type: "ColumnSet",
      columns: [
        cardColumn("auto", [cardValue(data.shift === "Evening" ? "🌙" : "🌅", { size: "ExtraLarge", spacing: "None" })]),
        cardColumn("stretch", [
          cardText(data.title, { size: "Large", weight: "Bolder", spacing: "None" }),
          cardText("รอบข้อมูล " + data.reportDate + " • กะ " + data.shift + " • อัปเดต " + data.generatedAt +
            " น. • SLA ≥ " + data.slaPct + "%", { size: "Small", isSubtle: true, spacing: "None" })
        ])
      ]
    }]
  });
}

function appendWarning(body: object[], data: CardModel): void {
  if (data.warnings.length === 0) { return; }
  const lines: string[] = [];
  for (let i: number = 0; i < data.warnings.length && i < 3; i++) { lines.push("• " + data.warnings[i]); }
  if (data.warnings.length > 3) { lines.push("• และอีก " + (data.warnings.length - 3) + " รายการ"); }
  body.push({
    type: "Container",
    style: "attention",
    bleed: true,
    items: [
      cardText("⚠️ ตรวจสอบโครงสร้างชีตก่อนใช้ตัวเลข", { weight: "Bolder", color: "Attention" }),
      cardText(lines.join(LINE_SEP), { size: "Small", spacing: "Small" })
    ]
  });
}

// ① KPI ภาพรวม
function appendKpi(body: object[], data: CardModel): void {
  const totalText: string = formatInt(data.total);
  const completeText: string = formatInt(data.complete);
  const wipText: string = formatInt(data.inProgress);
  const doneTodayText: string = formatInt(data.doneToday);
  const missText: string = formatInt(data.missToClose);

  body.push({
    type: "Container",
    items: [
      cardText("📊 ① KPI ภาพรวม", { weight: "Bolder", color: "Accent", size: "Medium" }),
      {
        type: "ColumnSet",
        targetWidth: "atLeast:standard",
        columns: [
          metricColumn("📦 งานทั้งหมด", totalText, "Default"),
          metricColumn("✅ Completed", completeText, "Good"),
          metricColumn("⏳ In progress", wipText, "Warning"),
          metricColumn("🎯 ปิดวันนี้", doneTodayText, "Accent"),
          metricColumn("🚨 ค้างอัปเดต", missText, "Attention")
        ]
      },
      {
        type: "Container",
        targetWidth: "atMost:narrow",
        items: [
          { type: "ColumnSet", columns: [metricColumn("📦 งานทั้งหมด", totalText, "Default"), metricColumn("✅ Completed", completeText, "Good")] },
          { type: "ColumnSet", columns: [metricColumn("⏳ In progress", wipText, "Warning"), metricColumn("🎯 ปิดวันนี้", doneTodayText, "Accent")] },
          { type: "ColumnSet", columns: [metricColumn("🚨 ค้างอัปเดต", missText, "Attention"), metricColumn("📈 % Complete", formatPct(data.pctComplete), "Accent")] }
        ]
      },
      cardText("📈 อัตราสำเร็จสะสม " + formatPct(data.pctComplete) +
        " • 🎯 Target team รวม " + formatInt(data.targetAll) + " job/วัน" +
        " • 👥 " + formatInt(data.usersTotal) + " คน / " + formatInt(data.teamsTotal) + " ทีม" +
        " • ✅ ผ่านเป้าวันนี้ " + data.passCount + "/" + data.usersTotal + " คน",
        { size: "Small", isSubtle: true, spacing: "Small" })
    ]
  });
}

// ② 🚨 Affected Users Missing Update — ตัวชี้วัดหลักที่ทีมขอ
//    อันดับต้น ๆ แสดงเป็นตาราง 4 คอลัมน์ (User/Owner • Diff • C→O • IP→C) เหมือนรายงานที่ทีมใช้
//    ที่เหลือแสดงเป็น FactSet ซึ่งประหยัดขนาดกว่าตารางราว 7 เท่า จึงใส่ได้ครบทุก Owner
function appendMissing(body: object[], data: CardModel, opt: CardOpt): void {
  const rows: object[] = [
    cardText("🚨 ② Affected Users Missing Update \"" + SHEET_DATA + "\"",
      { weight: "Bolder", color: "Attention", size: "Medium", separator: true, spacing: "Medium" }),
    {
      type: "ColumnSet",
      columns: [
        metricColumn("⚠️ Total Diff", formatInt(data.missTotal), "Attention"),
        metricColumn("🔵 Completed → Open", formatInt(data.missToOpen), "Accent"),
        metricColumn("🔴 In Progress → Completed", formatInt(data.missToClose), "Attention")
      ]
    },
    cardText("👥 กระทบ " + formatInt(data.missOwners) + " Owner" +
      (data.missUnknown > 0 ? " • ⛔ ไม่มีเจ้าของใน master " + formatInt(data.missUnknown) + " job" : "") +
      " • เกณฑ์: " + data.missRule,
      { size: "Small", isSubtle: true, spacing: "Small" })
  ];

  if (data.miss.length === 0) {
    rows.push(cardText("🎉 ไม่มีงานค้างอัปเดตสถานะในรอบนี้", { size: "Small", color: "Good", spacing: "Small" }));
    body.push({ type: "Container", items: rows });
    return;
  }

  if (opt.showCharts) {
    const points: object[] = [];
    for (let i: number = 0; i < data.miss.length && i < MISS_CHART_POINTS; i++) {
      if (data.miss[i].toClose <= 0) { continue; }
      points.push({ x: shortName(data.miss[i].owner, 20) + " · " + data.miss[i].toClose, y: data.miss[i].toClose });
    }
    if (points.length > 0) {
      rows.push({
        type: "Chart.HorizontalBar",
        title: "Top ค้างอัปเดต In Progress → Completed",
        xAxisTitle: "จำนวน job",
        colorSet: "categorical",
        targetWidth: "atLeast:standard",
        data: points,
        fallback: cardValue("ดูรายชื่อด้านล่าง", { size: "Small", isSubtle: true })
      });
    }
  }

  const shown: number = Math.min(data.miss.length, opt.missLimit);
  const tableRows: number = Math.min(shown, opt.missTop);

  if (tableRows > 0) {
    rows.push({
      type: "ColumnSet",
      separator: true,
      spacing: "Small",
      columns: [
        cardColumn(46, [cardValue("User / Owner", { size: "Small", weight: "Bolder", isSubtle: true })]),
        cardColumn(18, [cardValue("Diff", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })]),
        cardColumn(18, [cardValue("C→O", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })]),
        cardColumn(18, [cardValue("IP→C", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })])
      ]
    });
    for (let i: number = 0; i < tableRows; i++) {
      const m: MissRow = data.miss[i];
      rows.push({
        type: "ColumnSet",
        columns: [
          cardColumn(46, [cardValue((m.known ? "👤 " : "⛔ ") + shortName(m.owner, 26), { size: "Small", weight: "Bolder" })]),
          cardColumn(18, [cardValue(formatInt(m.total), { size: "Small", weight: "Bolder", horizontalAlignment: "Right" })]),
          cardColumn(18, [cardValue(m.toOpen > 0 ? formatInt(m.toOpen) : "-", { size: "Small", horizontalAlignment: "Right", color: "Accent" })]),
          cardColumn(18, [cardValue(m.toClose > 0 ? formatInt(m.toClose) : "-", { size: "Small", horizontalAlignment: "Right", color: "Attention" })])
        ]
      });
    }
  }

  if (shown > tableRows) {
    const facts: object[] = [];
    for (let i: number = tableRows; i < shown; i++) {
      const m: MissRow = data.miss[i];
      facts.push(fact((m.known ? "👤 " : "⛔ ") + shortName(m.owner, 26),
        formatInt(m.total) + " · " + m.toOpen + " · " + m.toClose));
    }
    if (tableRows === 0) {
      rows.push(cardText("รายชื่อ Owner • ตัวเลข = Diff · C→O · IP→C",
        { size: "Small", weight: "Bolder", isSubtle: true, separator: true, spacing: "Small" }));
    } else {
      rows.push(cardText("Owner ที่เหลือ • ตัวเลข = Diff · C→O · IP→C",
        { size: "Small", isSubtle: true, separator: true, spacing: "Small" }));
    }
    rows.push({ type: "FactSet", spacing: "Small", facts: facts });
  }

  if (shown < data.miss.length) {
    rows.push(cardText("… และอีก " + (data.miss.length - shown) + " Owner (ดูรายละเอียดในไฟล์ต้นทาง)",
      { size: "Small", isSubtle: true, spacing: "Small" }));
  }

  rows.push({
    type: "ColumnSet",
    separator: true,
    spacing: "Small",
    columns: [
      cardColumn(46, [cardValue("รวมทั้งหมด", { size: "Small", weight: "Bolder" })]),
      cardColumn(18, [cardValue(formatInt(data.missTotal), { size: "Small", weight: "Bolder", horizontalAlignment: "Right" })]),
      cardColumn(18, [cardValue(formatInt(data.missToOpen), { size: "Small", weight: "Bolder", horizontalAlignment: "Right", color: "Accent" })]),
      cardColumn(18, [cardValue(formatInt(data.missToClose), { size: "Small", weight: "Bolder", horizontalAlignment: "Right", color: "Attention" })])
    ]
  });

  body.push({ type: "Container", items: rows });
}

// ③ 🎯 Target Team
function appendTeams(body: object[], data: CardModel, opt: CardOpt): void {
  const rows: object[] = [
    cardText("🎯 ③ Target Team — ปิดวันนี้เทียบ Target รวมของทีม",
      { weight: "Bolder", color: "Accent", size: "Medium", separator: true, spacing: "Medium" })
  ];

  if (opt.showCharts && data.teams.length > 0) {
    const points: object[] = [];
    for (let t: number = 0; t < data.teams.length; t++) {
      points.push({
        x: shortName(teamLabel(data.teams[t].team), 16) + " · " + data.teams[t].doneToday + "/" + data.teams[t].target,
        y: data.teams[t].pct
      });
    }
    rows.push({
      type: "Chart.HorizontalBar",
      title: "% ต่อ Target team",
      xAxisTitle: "% Target",
      colorSet: "categorical",
      targetWidth: "atLeast:standard",
      data: points,
      fallback: cardValue("ดูผลรายทีมด้านล่าง", { size: "Small", isSubtle: true })
    });
  }

  rows.push({
    type: "ColumnSet",
    separator: true,
    spacing: "Small",
    columns: [
      cardColumn(34, [cardValue("ทีม", { size: "Small", weight: "Bolder", isSubtle: true })]),
      cardColumn(24, [cardValue("ปิดวันนี้ / Target", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })]),
      cardColumn(16, [cardValue("%", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })]),
      cardColumn(26, [cardValue("ผ่าน • ค้างอัปเดต", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })])
    ]
  });

  for (let t: number = 0; t < data.teams.length; t++) {
    const tm: TeamRow = data.teams[t];
    rows.push({
      type: "ColumnSet",
      columns: [
        cardColumn(34, [
          cardValue(tm.icon + " " + shortName(teamLabel(tm.team), 22), { size: "Small", weight: "Bolder" }),
          cardValue("👥 " + tm.members + " คน • ⏳ ค้าง " + formatInt(tm.inProgress), { size: "Small", isSubtle: true, spacing: "None" })
        ]),
        cardColumn(24, [cardValue(formatInt(tm.doneToday) + " / " + formatInt(tm.target), { size: "Small", weight: "Bolder", horizontalAlignment: "Right" })]),
        cardColumn(16, [cardValue(formatPct(tm.pct), { size: "Small", weight: "Bolder", color: tm.color, horizontalAlignment: "Right" })]),
        cardColumn(26, [cardValue("✅ " + tm.passCount + "/" + tm.members + " • 🚨 " + formatInt(tm.missToClose), { size: "Small", horizontalAlignment: "Right", color: tm.missToClose > 0 ? "Attention" : "Default" })])
      ]
    });
  }

  body.push({ type: "Container", items: rows });
}

// ④ 👥 ราย User ทั้งหมด (แยกตามทีม — แสดงครบทุกคนในทุกระดับการย่อ)
function appendUsers(body: object[], data: CardModel, opt: CardOpt): void {
  const rows: object[] = [
    cardText("👥 ④ ราย User ทั้งหมด — แยกตามทีม (" + formatInt(data.usersTotal) + " คน)",
      { weight: "Bolder", color: "Accent", size: "Medium", separator: true, spacing: "Medium" }),
    cardText("🟢 ถึงเป้า • 🟡 ใกล้เป้า • 🔴 ต่ำกว่าเป้า • 🚨 = ต้องอัปเดต In Progress → Completed" +
      (opt.userMode === 0 ? "" : " • ตัวเลข = ปิดวันนี้/Target (%) · ⏳ ค้าง · 🚨 ค้างอัปเดต"),
      { size: "Small", isSubtle: true, spacing: "None" })
  ];

  for (let t: number = 0; t < data.teams.length; t++) {
    const tm: TeamRow = data.teams[t];
    rows.push(cardText(tm.icon + " " + teamLabel(tm.team) + " — 🎯 Target " + formatInt(tm.target) + " job/วัน • ปิดวันนี้ " +
      formatInt(tm.doneToday) + " (" + formatPct(tm.pct) + ") • 👥 " + tm.members + " คน",
      { size: "Small", weight: "Bolder", separator: true, spacing: "Small" }));

    if (opt.userMode === 0) {
      for (let k: number = 0; k < tm.userIndex.length; k++) {
        const u: UserRow = data.users[tm.userIndex[k]];
        const mark: string[] = markPct(u.pct, data.slaPct);
        rows.push({
          type: "ColumnSet",
          columns: [
            cardColumn(54, [
              cardValue((u.missToClose > 0 ? "🚨 " : mark[0] + " ") + shortName(u.user, 24) +
                (u.missToClose > 0 ? " · ค้างอัปเดต " + formatInt(u.missToClose) : ""), { size: "Small", weight: "Bolder" }),
              cardValue(u.zone + " • ⏳ " + formatInt(u.inProgress) + " • ✅ " + formatInt(u.complete), { size: "Small", isSubtle: true, spacing: "None" })
            ]),
            cardColumn(28, [cardValue(formatInt(u.doneToday) + " / " + formatInt(u.target), { size: "Small", weight: "Bolder", horizontalAlignment: "Right" })]),
            cardColumn(18, [cardValue(u.pct + "%", { size: "Small", weight: "Bolder", color: mark[1], horizontalAlignment: "Right" })])
          ]
        });
      }
    } else if (opt.userMode === 1) {
      const facts: object[] = [];
      for (let k: number = 0; k < tm.userIndex.length; k++) {
        const u: UserRow = data.users[tm.userIndex[k]];
        const mark: string[] = markPct(u.pct, data.slaPct);
        facts.push(fact((u.missToClose > 0 ? "🚨 " : mark[0] + " ") + shortName(u.user, 22) + " · " + u.zone,
          u.doneToday + "/" + u.target + " (" + u.pct + "%) · ⏳" + u.inProgress +
          (u.missToClose > 0 ? " · 🚨" + u.missToClose : "")));
      }
      if (facts.length > 0) { rows.push({ type: "FactSet", spacing: "Small", facts: facts }); }
    } else {
      const lines: string[] = [];
      for (let k: number = 0; k < tm.userIndex.length; k++) {
        const u: UserRow = data.users[tm.userIndex[k]];
        lines.push(shortName(u.user, 18) + " " + u.doneToday + "/" + u.target +
          (u.missToClose > 0 ? " 🚨" + u.missToClose : ""));
      }
      if (lines.length > 0) { rows.push(cardText(lines.join(" • "), { size: "Small", spacing: "Small" })); }
    }
  }

  body.push({ type: "Container", items: rows });
}

// ⑤ 🗺️ ภาพรวมตามโซน (ซ่อน/แสดงได้ — FactSet ประหยัดขนาดและยังเรียงเป็นคอลัมน์)
function appendZones(body: object[], data: CardModel): void {
  const facts: object[] = [];
  for (let z: number = 0; z < data.zones.length; z++) {
    const zr: ZoneRow = data.zones[z];
    if (zr.total === 0) { continue; }   // ซ่อนโซนที่ไม่มีงานเลย
    facts.push(fact(zr.icon + " " + zr.zone,
      formatInt(zr.complete) + "/" + formatInt(zr.total) + " (" + formatPct(zr.pctComplete) + ")" +
      " · ⏳" + formatInt(zr.inProgress) +
      " · 🎯" + formatInt(zr.doneToday) +
      " · 👤" + zr.usersPass +
      (zr.missToClose > 0 ? " · 🚨" + formatInt(zr.missToClose) : "")));
  }
  if (facts.length === 0) { return; }

  body.push({
    type: "Container",
    id: "zoneDetail",
    isVisible: true,
    separator: true,
    spacing: "Medium",
    items: [
      cardText("🗺️ ⑤ ภาพรวมตามโซน — เสร็จ/ทั้งหมด (%) · ⏳ ค้าง · 🎯 ปิดวันนี้ · 👤 ผ่าน · 🚨 ค้างอัปเดต",
        { size: "Small", weight: "Bolder", color: "Accent" }),
      { type: "FactSet", spacing: "Small", facts: facts }
    ]
  });
}

// 🧾 Job ค้างรายคน (ซ่อนไว้ กดปุ่มเพื่อดู)
function appendJobs(body: object[], data: CardModel): void {
  const lines: string[] = [];
  for (let i: number = 0; i < data.users.length; i++) {
    const u: UserRow = data.users[i];
    if (u.inProgress === 0) { continue; }
    lines.push("• " + shortName(u.user, 20) + " (" + u.zone + ") — " + u.jobs);
  }
  if (lines.length === 0) { return; }
  body.push({
    type: "Container",
    id: "jobsDetail",
    isVisible: false,
    separator: true,
    spacing: "Medium",
    items: [
      cardText("🧾 Job ที่ยัง In Progress (แสดงสูงสุด " + MAX_JOBS_PER_USER + " job/คน)", { size: "Small", weight: "Bolder" }),
      cardText(lines.join(LINE_SEP), { size: "Small", spacing: "Small" })
    ]
  });
}

// ── CARD: แบบย่อสุด (ใช้เมื่อข้อมูลยาวมากจริง ๆ) ─────────────────────────────
function buildCompactCard(data: CardModel): object {
  const teamLine: string[] = [];
  for (let t: number = 0; t < data.teams.length && t < 6; t++) {
    teamLine.push(data.teams[t].icon + " " + shortName(teamLabel(data.teams[t].team), 14) + " " +
      data.teams[t].doneToday + "/" + data.teams[t].target);
  }
  const missLine: string[] = [];
  for (let m: number = 0; m < data.miss.length && m < 8; m++) {
    if (data.miss[m].toClose <= 0) { continue; }
    missLine.push(shortName(data.miss[m].owner, 18) + " " + data.miss[m].toClose);
  }
  const actions: object[] = [];
  if (data.dashboardUrl) { actions.push({ type: "Action.OpenUrl", title: "📊 Dashboard", url: data.dashboardUrl }); }
  if (data.sourceUrl) { actions.push({ type: "Action.OpenUrl", title: "📁 ไฟล์ต้นทาง", url: data.sourceUrl }); }

  return {
    $schema: "https://adaptivecards.io/schemas/adaptive-card.json",
    type: "AdaptiveCard",
    version: "1.5",
    msteams: { width: "Full" },
    body: [
      cardText(data.title, { size: "Large", weight: "Bolder", color: "Accent" }),
      cardText("รอบข้อมูล " + data.reportDate + " • กะ " + data.shift + " • " + data.generatedAt + " น.", { size: "Small", isSubtle: true }),
      cardText("📦 " + formatInt(data.total) + " • ✅ " + formatInt(data.complete) + " • ⏳ " + formatInt(data.inProgress) +
        " • 🎯 ปิดวันนี้ " + formatInt(data.doneToday) + "/" + formatInt(data.targetAll), { weight: "Bolder" }),
      cardText("🚨 ค้างอัปเดต " + formatInt(data.missTotal) + " job (IP→C " + formatInt(data.missToClose) +
        " • C→O " + formatInt(data.missToOpen) + ") จาก " + formatInt(data.missOwners) + " Owner", { color: "Attention" }),
      cardText("🎯 " + teamLine.join(" • "), { size: "Small" }),
      cardText(missLine.length > 0 ? "🚨 Top: " + missLine.join(" • ") : "🎉 ไม่มีงานค้างอัปเดต", { size: "Small" }),
      cardText("⚠️ การ์ดถูกย่ออัตโนมัติเพื่อให้ส่งเข้า Teams ได้ — เปิดไฟล์ต้นทางเพื่อดูรายละเอียดครบ", { size: "Small", color: "Warning" })
    ],
    actions: actions
  };
}

// ── CARD: helper ─────────────────────────────────────────────────────────────
function cardText(text: string, options: object): object {
  return Object.assign({ type: "TextBlock", text: text, wrap: true }, options);
}

function cardValue(text: string, options: object): object {
  return Object.assign({ type: "TextBlock", text: text }, options);
}

/** 1 แถวของ FactSet — ประหยัดไบต์กว่า ColumnSet ราว 7 เท่า และยังเรียงเป็น 2 คอลัมน์ให้อัตโนมัติ */
function fact(title: string, value: string): object {
  return { title: title, value: value };
}

function cardColumn(width: string | number, items: object[]): object {
  return { type: "Column", width: width, items: items };
}

function metricColumn(label: string, value: string, color: string): object {
  return cardColumn("stretch", [
    cardText(label, { size: "Small", isSubtle: true, spacing: "None" }),
    cardValue(value, { size: "Large", weight: "Bolder", color: color, spacing: "None" })
  ]);
}

/** ขนาด payload จริงหลังถูก escape เป็น JSON string อีกชั้นโดย Power Automate */
function payloadByteLength(value: string): number {
  let escaped: number = 0;
  for (let index: number = 0; index < value.length; index += 1) {
    const char: string = value.charAt(index);
    if (char === "\"" || char === "\\") { escaped += 1; }
  }
  return utf8ByteLength(value) + escaped;
}

function utf8ByteLength(value: string): number {
  let bytes: number = 0;
  for (let index: number = 0; index < value.length; index += 1) {
    const code: number = value.charCodeAt(index);
    if (code < 0x80) { bytes += 1; }
    else if (code < 0x800) { bytes += 2; }
    else if (code >= 0xD800 && code <= 0xDBFF && index + 1 < value.length) {
      bytes += 4;
      index += 1;
    } else { bytes += 3; }
  }
  return bytes;
}
