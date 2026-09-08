/**
* Office Script: Build_NQM_DailyKPI_Card
* ------------------------------------------------------------------
* วัตถุประสงค์ : Check job/day/user เทียบคอลัมน์ "STATUS Update" เพื่อ tracking progress
*                ของทีม Optimize (M) และ Optimize (L) แล้วส่งเป็น Adaptive Card เข้า
*                Microsoft Teams ผ่าน Power Automate
*
* แหล่งข้อมูล  : ชีตข้อมูลดิบ 5 คอลัมน์
*                PROVINCE | STATUS Update | Job ID | Priority | Assign_to_user
*
* สูตรคำนวณ    : Assign_to_user  →  Scan  →  STATUS Update  →  Show (Job ID + Priority)
*
* เป้าหมาย     : Optimize (M) ไม่ต่ำกว่า 4 Job/day
*                Optimize (L) ไม่ต่ำกว่า 2 Job/day
*
* รอบรายงาน    : morning (ก่อนเริ่มงาน)  — ทุกทีมเริ่มที่ 0/target และบันทึก baseline ของวัน
*                evening (หลังเลิกงาน)   — เทียบกับ baseline เพื่อหา "จำนวน Job ที่ปิดได้วันนี้"
*
* ชีตที่สคริปต์สร้าง/ใช้เอง (สร้างให้อัตโนมัติถ้ายังไม่มี)
*                KPI_Baseline — snapshot Job ID ที่ Completed ณ ต้นวัน
*                KPI_History  — log ผลราย User ทุกรอบเย็น ไว้ดูย้อนหลัง/ทำ Dashboard
*
* คืนค่า        : Adaptive Card JSON (string) พร้อมส่งให้ action
*                "Post adaptive card in a chat or channel" ได้ทันที
*/

type CellValue = string | number | boolean;

/* ========================= ค่าคงที่ปรับได้ ========================= */

/** ชื่อชีตข้อมูลดิบที่จะลองหาก่อน ถ้าไม่เจอจะไล่สแกนทุกชีตหาหัวตารางเอง */
const DATA_SHEET_CANDIDATES = ["NQM_Data", "Data", "RAW", "Sheet1"];
const BASELINE_SHEET = "KPI_Baseline";
const HISTORY_SHEET = "KPI_History";

/** เป้าหมายเริ่มต้นเมื่อไม่ได้ส่งค่ามาจาก Flow */
const DEFAULT_TARGET_M = 4;
const DEFAULT_TARGET_L = 2;

/** จำนวน Job ID ที่โชว์ต่อ 1 User (ค่าเริ่มต้น) */
const DEFAULT_JOBS_PER_USER = 5;

/**
* Teams รับ Adaptive Card ได้ราว 28 KB ต่อข้อความ และ Power Automate ส่งการ์ดเป็น JSON string
* ซ้อนอีกชั้น ทำให้ทุก " และ \ ถูก escape เพิ่มอีก 1 byte จึงต้องวัดขนาดหลัง escape
* ถ้ายังเจอ RequestEntityTooLarge ให้ลดค่านี้ลง (เช่น 26500 → 24000)
*/
const MAX_TEAMS_PAYLOAD_BYTES = 26500;

/** อ่านข้อมูลทีละกี่แถว (กันหน่วยความจำและลิมิตของ Office Scripts) */
const READ_CHUNK_ROWS = 5000;

/** ข้อความแทนค่าว่าง/ค่าผิดพลาดในคอลัมน์ PROVINCE */
const UNKNOWN_PROVINCE = "ไม่ระบุจังหวัด";

/* ============================= โครงข้อมูล ============================= */

interface JobRow {
    province: string;
    statusRaw: string;
    statusKey: string;      // completed | inprogress | other
    statusLabel: string;    // Completed | In Progress | ข้อความเดิม
    jobId: string;
    priorityText: string;   // P1..P4 หรือหมายเหตุ เช่น WR CUT / อ้างอิง ...
    prioritySort: number;   // เลขน้อย = ด่วนกว่า, 900 = ข้อความ, 999 = ว่าง
    userKey: string;
    userName: string;
    userFull: string;
    team: string;           // M | L | -
}

interface UserStat {
    userKey: string;
    userName: string;
    userFull: string;
    team: string;
    target: number;
    total: number;
    completed: number;
    inProgress: number;
    other: number;
    pctComplete: number;
    doneToday: number;
    passed: boolean;
    gap: number;
    provinces: string[];
    completedIds: string[];
    completedJobs: JobRow[];
    openJobs: JobRow[];
    doneJobs: JobRow[];
}

interface TeamStat {
    team: string;              // M | L
    label: string;             // Optimize (M)
    target: number;
    users: number;
    usersPassed: number;
    total: number;
    completed: number;
    inProgress: number;
    doneToday: number;
    targetTotal: number;       // target × จำนวน user
    pctComplete: number;
    pctTarget: number;
}

interface ProvinceUserStat {
    userName: string;
    team: string;
    total: number;
    completed: number;
    inProgress: number;
    doneToday: number;
}

interface ProvinceStat {
    province: string;
    total: number;
    completed: number;
    inProgress: number;
    pctComplete: number;
    users: ProvinceUserStat[];
}

interface BaselineEntry {
    userKey: string;
    completed: number;
    ids: string[];
}

interface BaselineData {
    found: boolean;
    sameDay: boolean;
    dateKey: string;
    dateText: string;
    session: string;
    savedAt: string;
    entries: BaselineEntry[];
}

interface RunStamp {
    dateKey: string;      // yyyy-MM-dd ใช้เทียบวัน
    dateText: string;     // dd/MM/yyyy
    timeText: string;     // HH:mm
    hour: number;
    display: string;      // dd/MM/yyyy HH:mm
}

interface QualityData {
    rowsRead: number;
    rowsAssigned: number;
    rowsUnassigned: number;
    duplicateJobs: number;
    badProvince: number;
    badStatus: number;
    warnings: string[];
}

interface MetaData {
    title: string;
    session: string;          // morning | evening
    sessionLabel: string;
    sessionIcon: string;
    sessionNote: string;
    reportDate: string;
    runAt: string;
    targetM: number;
    targetL: number;
    sourceLabel: string;
    dashboardUrl: string;
    sourceUrl: string;
    baselineLabel: string;
}

interface OverviewData {
    totalJob: number;
    completed: number;
    inProgress: number;
    pctComplete: number;
    doneToday: number;
    targetToday: number;
    usersTotal: number;
    usersPassed: number;
    provinces: number;
}

interface CardData {
    meta: MetaData;
    overview: OverviewData;
    teams: TeamStat[];
    users: UserStat[];
    provinces: ProvinceStat[];
    quality: QualityData;
    hasData: boolean;
}

/* =============================== main =============================== */

function main(
    workbook: ExcelScript.Workbook,
    session: string,
    runAtThai: string,
    dashboardUrl: string,
    sourceUrl: string,
    targetM: number,
    targetL: number,
    jobsPerUser: number
): string {
    const warnings: string[] = [];

    const goalM = positiveNumber(targetM, DEFAULT_TARGET_M);
    const goalL = positiveNumber(targetL, DEFAULT_TARGET_L);
    const jobLimit = clampLimit(jobsPerUser, DEFAULT_JOBS_PER_USER, 1, 20);

    const stamp = parseRunStamp(runAtThai);
    const mode = resolveSession(session, stamp.hour);

    // ---- 1) อ่านข้อมูลดิบ ----------------------------------------------
    const sheet = findDataSheet(workbook, warnings);
    if (!sheet) {
        return JSON.stringify(buildErrorCard(
            "ไม่พบชีตข้อมูล",
            "สคริปต์หาไม่เจอชีตที่มีหัวตาราง PROVINCE / STATUS Update / Job ID / Priority / Assign_to_user",
            stamp
        ));
    }
    const rows = readJobRows(sheet, warnings);

    // ---- 2) รวมยอดตามสูตร Assign_to_user > Scan > STATUS Update --------
    const assigned = rows.filter((row) => row.userKey.length > 0);
    const unique = dedupeAssigned(assigned);
    const userStats = buildUserStats(unique.rows, goalM, goalL);
    const baseline = readBaseline(workbook, stamp);

    applyDoneToday(userStats, baseline, mode, warnings);

    const teams = buildTeamStats(userStats, goalM, goalL);
    const provinces = buildProvinceStats(unique.rows, userStats);
    const quality = buildQuality(rows, assigned, unique, warnings);

    // ---- 3) เขียน baseline / history -----------------------------------
    if (mode === "morning") {
        writeBaseline(workbook, userStats, stamp, warnings);
    } else {
        appendHistory(workbook, userStats, stamp, warnings);
    }

    // ---- 4) ประกอบการ์ด ------------------------------------------------
    const usersSorted = userStats.slice().sort(compareUsers);
    const data: CardData = {
        meta: buildMeta(mode, stamp, goalM, goalL, dashboardUrl, sourceUrl, baseline, sheet.getName()),
        overview: buildOverview(userStats, teams, provinces),
        teams,
        users: usersSorted,
        provinces,
        quality,
        hasData: assigned.length > 0
    };

    return buildAdaptiveCardJson(data, jobLimit);
}

/* ======================= อ่าน / ทำความสะอาดข้อมูล ======================= */

/** ตัวคั่นคีย์ผสม ใช้กันคีย์ชนกันเวลาเอาหลายค่ามาต่อกัน */
const KEY_SEP = " >> ";

/** หาชีตข้อมูล: ลองจากชื่อที่กำหนดก่อน แล้วค่อยสแกนทุกชีตหาหัวตารางที่ตรงเงื่อนไข */
function findDataSheet(workbook: ExcelScript.Workbook, warnings: string[]): ExcelScript.Worksheet | null {
    const candidates: ExcelScript.Worksheet[] = [];
    DATA_SHEET_CANDIDATES.forEach((name) => {
        const sheet = workbook.getWorksheet(name);
        if (sheet) candidates.push(sheet);
    });
    workbook.getWorksheets().forEach((sheet) => {
        const name = sheet.getName();
        if (name === BASELINE_SHEET || name === HISTORY_SHEET) return;
        if (candidates.indexOf(sheet) < 0) candidates.push(sheet);
    });
    for (let index = 0; index < candidates.length; index += 1) {
        if (headerRowOf(candidates[index]) >= 0) return candidates[index];
    }
    warnings.push("ไม่พบชีตที่มีหัวตารางครบ 5 คอลัมน์");
    return null;
}

/** หาแถวหัวตารางใน 20 แถวแรกของ used range คืน index แบบ 0-based ถ้าไม่เจอคืน -1 */
function headerRowOf(sheet: ExcelScript.Worksheet): number {
    const used = sheet.getUsedRange();
    if (!used) return -1;
    const rowCount = Math.min(used.getRowCount(), 20);
    const colCount = Math.min(used.getColumnCount(), 30);
    if (rowCount <= 0 || colCount <= 0) return -1;
    const startRow = used.getRowIndex();
    const startCol = used.getColumnIndex();
    const head = sheet.getRangeByIndexes(startRow, startCol, rowCount, colCount).getValues();
    for (let index = 0; index < head.length; index += 1) {
        if (mapColumns(head[index]).ok) return startRow + index;
    }
    return -1;
}

interface ColumnMap {
    ok: boolean;
    province: number;
    status: number;
    jobId: number;
    priority: number;
    user: number;
}

/** จับคู่หัวตารางกับตำแหน่งคอลัมน์ (ไม่สนตัวพิมพ์ใหญ่เล็ก เว้นวรรค หรือ _) */
function mapColumns(headerRow: CellValue[]): ColumnMap {
    const map: ColumnMap = { ok: false, province: -1, status: -1, jobId: -1, priority: -1, user: -1 };
    for (let index = 0; index < headerRow.length; index += 1) {
        const key = normalizeKey(headerRow[index]);
        if (key === "province" && map.province < 0) map.province = index;
        else if ((key === "statusupdate" || key === "status") && map.status < 0) map.status = index;
        else if ((key === "jobid" || key === "job") && map.jobId < 0) map.jobId = index;
        else if (key === "priority" && map.priority < 0) map.priority = index;
        else if ((key === "assigntouser" || key === "assignuser" || key === "user") && map.user < 0) map.user = index;
    }
    map.ok = map.province >= 0 && map.status >= 0 && map.jobId >= 0 && map.priority >= 0 && map.user >= 0;
    return map;
}

/** อ่านข้อมูลทั้งชีตเป็น JobRow โดยอ่านทีละ chunk กันชนลิมิตของ Office Scripts */
function readJobRows(sheet: ExcelScript.Worksheet, warnings: string[]): JobRow[] {
    const rows: JobRow[] = [];
    const used = sheet.getUsedRange();
    if (!used) return rows;

    const headerIndex = headerRowOf(sheet);
    if (headerIndex < 0) return rows;

    const startCol = used.getColumnIndex();
    const colCount = used.getColumnCount();
    const header = sheet.getRangeByIndexes(headerIndex, startCol, 1, colCount).getValues()[0];
    const map = mapColumns(header);

    const firstDataRow = headerIndex + 1;
    const lastRow = used.getRowIndex() + used.getRowCount();
    const totalRows = lastRow - firstDataRow;
    if (totalRows <= 0) {
        warnings.push("ชีตข้อมูลมีเฉพาะหัวตาราง ยังไม่มีข้อมูล");
        return rows;
    }

    for (let offset = 0; offset < totalRows; offset += READ_CHUNK_ROWS) {
        const take = Math.min(READ_CHUNK_ROWS, totalRows - offset);
        const block = sheet.getRangeByIndexes(firstDataRow + offset, startCol, take, colCount).getValues();
        for (let index = 0; index < block.length; index += 1) {
            const row = toJobRow(block[index], map);
            if (row) rows.push(row);
        }
    }
    return rows;
}

/** แปลง 1 แถวดิบเป็น JobRow คืน null ถ้าเป็นแถวว่างทั้งแถว */
function toJobRow(raw: CellValue[], map: ColumnMap): JobRow | null {
    const jobId = cleanText(pick(raw, map.jobId));
    const userFull = cleanText(pick(raw, map.user));
    const statusRaw = cleanText(pick(raw, map.status));
    const provinceRaw = cleanText(pick(raw, map.province));
    if (!jobId && !userFull && !statusRaw && !provinceRaw) return null;

    const status = classifyStatus(statusRaw);
    const priority = classifyPriority(pick(raw, map.priority));
    const user = splitUser(userFull);

    return {
        province: cleanProvince(provinceRaw),
        statusRaw,
        statusKey: status.key,
        statusLabel: status.label,
        jobId,
        priorityText: priority.text,
        prioritySort: priority.sort,
        userKey: user.key,
        userName: user.name,
        userFull,
        team: user.team
    };
}

function pick(raw: CellValue[], index: number): CellValue {
    return index >= 0 && index < raw.length ? raw[index] : "";
}

/**
* รวมสถานะที่พิมพ์ต่างกันให้เป็นค่าเดียว
* ข้อมูลจริงมีทั้ง "In Progress" และ "In progress" ต้องนับรวมเป็นสถานะเดียวกัน
*/
function classifyStatus(value: string): { key: string; label: string } {
    const key = value.toLowerCase().replace(/[\s_-]+/g, "");
    if (key === "completed" || key === "complete" || key === "done" || key === "closed") {
        return { key: "completed", label: "Completed" };
    }
    if (key === "inprogress" || key === "progress" || key === "wip" || key === "ongoing") {
        return { key: "inprogress", label: "In Progress" };
    }
    return { key: "other", label: value || "ไม่ระบุสถานะ" };
}

/**
* Priority มีทั้งตัวเลข 1-4 และข้อความหมายเหตุ เช่น "WR CUT" หรือ "อ้างอิง JB26-..."
* ตัวเลขใช้จัดลำดับความด่วน ส่วนข้อความเก็บไว้แสดงเป็นคำอธิบายของ Job
*/
function classifyPriority(value: CellValue): { text: string; sort: number } {
    if (value === null || value === undefined || value === "") return { text: "-", sort: 999 };
    if (typeof value === "number") {
        const rounded = Math.round(value);
        return { text: "P" + rounded, sort: rounded };
    }
    const text = cleanText(value);
    if (!text) return { text: "-", sort: 999 };
    if (/^\d+(\.0+)?$/.test(text)) {
        const num = Math.round(Number(text));
        return { text: "P" + num, sort: num };
    }
    return { text, sort: 900 };
}

/** "Optimize (M) | Nqmoptleinlpxwarut" ให้ team = M และชื่อสั้น = Nqmoptleinlpxwarut */
function splitUser(value: string): { key: string; name: string; team: string } {
    const full = cleanText(value);
    if (!full || full.charAt(0) === "#" || full === "0") return { key: "", name: "", team: "-" };

    let team = "-";
    const teamMatch = full.match(/optimize\s*\(\s*([ML])\s*\)/i);
    if (teamMatch) team = teamMatch[1].toUpperCase();

    const parts = full.split("|");
    const name = cleanText(parts[parts.length - 1]) || full;
    return { key: full, name, team };
}

function cleanProvince(value: string): string {
    const text = cleanText(value);
    if (!text || text.charAt(0) === "#" || text === "0") return UNKNOWN_PROVINCE;
    return text;
}

/* =========================== รวมยอดราย User =========================== */

interface DedupeResult {
    rows: JobRow[];
    duplicates: number;
}

/**
* ตัดแถวซ้ำออกครั้งเดียวก่อนรวมยอด (user + Job ID + สถานะ เดียวกัน)
* ถ้าไปตัดแยกกันในแต่ละฟังก์ชัน ยอดราย User กับยอดราย Province จะไม่ตรงกัน
*/
function dedupeAssigned(rows: JobRow[]): DedupeResult {
    const seen: { [key: string]: boolean } = {};
    const unique: JobRow[] = [];
    let duplicates = 0;

    rows.forEach((row) => {
        if (!row.jobId) {
            unique.push(row);
            return;
        }
        const key = row.userKey + KEY_SEP + row.jobId + KEY_SEP + row.statusKey;
        if (seen[key]) {
            duplicates += 1;
            return;
        }
        seen[key] = true;
        unique.push(row);
    });

    return { rows: unique, duplicates };
}

/** สูตร: Assign_to_user > Scan > STATUS Update > เก็บ Job ID + Priority ไว้แสดง */
function buildUserStats(rows: JobRow[], goalM: number, goalL: number): UserStat[] {
    const order: string[] = [];
    const byKey: { [key: string]: UserStat } = {};
    const seenProvince: { [key: string]: boolean } = {};

    rows.forEach((row) => {
        let stat = byKey[row.userKey];
        if (!stat) {
            stat = {
                userKey: row.userKey,
                userName: row.userName,
                userFull: row.userFull,
                team: row.team,
                target: row.team === "M" ? goalM : goalL,
                total: 0,
                completed: 0,
                inProgress: 0,
                other: 0,
                pctComplete: 0,
                doneToday: 0,
                passed: false,
                gap: 0,
                provinces: [],
                completedIds: [],
                completedJobs: [],
                openJobs: [],
                doneJobs: []
            };
            byKey[row.userKey] = stat;
            order.push(row.userKey);
        }

        stat.total += 1;
        if (row.statusKey === "completed") {
            stat.completed += 1;
            stat.completedJobs.push(row);
            if (row.jobId) stat.completedIds.push(row.jobId);
        } else if (row.statusKey === "inprogress") {
            stat.inProgress += 1;
            stat.openJobs.push(row);
        } else {
            stat.other += 1;
            stat.openJobs.push(row);
        }

        const provinceKey = row.userKey + KEY_SEP + row.province;
        if (!seenProvince[provinceKey]) {
            seenProvince[provinceKey] = true;
            stat.provinces.push(row.province);
        }
    });

    return order.map((key) => {
        const stat = byKey[key];
        stat.pctComplete = percent(stat.completed, stat.total);
        // งานคงค้างเรียงตามความด่วนก่อน แล้วค่อยตาม Job ID
        stat.openJobs.sort((a, b) => a.prioritySort - b.prioritySort || compareText(a.jobId, b.jobId));
        stat.provinces.sort(compareText);
        return stat;
    });
}

function buildTeamStats(users: UserStat[], goalM: number, goalL: number): TeamStat[] {
    const teams: TeamStat[] = [];
    const groups = [
        { team: "M", label: "Optimize (M)", target: goalM },
        { team: "L", label: "Optimize (L)", target: goalL },
        { team: "-", label: "ไม่ระบุทีม", target: goalL }
    ];

    groups.forEach((group) => {
        const members = users.filter((item) => item.team === group.team);
        if (members.length === 0) return;
        const stat: TeamStat = {
            team: group.team,
            label: group.label,
            target: group.target,
            users: members.length,
            usersPassed: members.filter((item) => item.passed).length,
            total: sumBy(members, (item) => item.total),
            completed: sumBy(members, (item) => item.completed),
            inProgress: sumBy(members, (item) => item.inProgress),
            doneToday: sumBy(members, (item) => item.doneToday),
            targetTotal: group.target * members.length,
            pctComplete: 0,
            pctTarget: 0
        };
        stat.pctComplete = percent(stat.completed, stat.total);
        stat.pctTarget = percent(stat.doneToday, stat.targetTotal);
        teams.push(stat);
    });
    return teams;
}

/** สรุปภาพรวมประจำวันแต่ละ Province แยกตาม User */
function buildProvinceStats(rows: JobRow[], users: UserStat[]): ProvinceStat[] {
    const order: string[] = [];
    const byProvince: { [key: string]: ProvinceStat } = {};
    const userIndex: { [key: string]: ProvinceUserStat } = {};

    rows.forEach((row) => {
        let stat = byProvince[row.province];
        if (!stat) {
            stat = { province: row.province, total: 0, completed: 0, inProgress: 0, pctComplete: 0, users: [] };
            byProvince[row.province] = stat;
            order.push(row.province);
        }
        stat.total += 1;
        if (row.statusKey === "completed") stat.completed += 1;
        else if (row.statusKey === "inprogress") stat.inProgress += 1;

        const key = row.province + KEY_SEP + row.userKey;
        let member = userIndex[key];
        if (!member) {
            member = { userName: row.userName, team: row.team, total: 0, completed: 0, inProgress: 0, doneToday: 0 };
            userIndex[key] = member;
            stat.users.push(member);
        }
        member.total += 1;
        if (row.statusKey === "completed") member.completed += 1;
        else if (row.statusKey === "inprogress") member.inProgress += 1;
    });

    // กระจายยอด "ปิดได้วันนี้" ของแต่ละ user ลงจังหวัดที่ปิดงานจริง
    users.forEach((user) => {
        user.doneJobs.forEach((job) => {
            const member = userIndex[job.province + KEY_SEP + user.userKey];
            if (member) member.doneToday += 1;
        });
    });

    return order.map((key) => {
        const stat = byProvince[key];
        stat.pctComplete = percent(stat.completed, stat.total);
        stat.users.sort((a, b) => b.total - a.total || compareText(a.userName, b.userName));
        return stat;
    }).sort((a, b) => b.total - a.total || compareText(a.province, b.province));
}

function buildOverview(users: UserStat[], teams: TeamStat[], provinces: ProvinceStat[]): OverviewData {
    const totalJob = sumBy(users, (item) => item.total);
    const completed = sumBy(users, (item) => item.completed);
    return {
        totalJob,
        completed,
        inProgress: sumBy(users, (item) => item.inProgress),
        pctComplete: percent(completed, totalJob),
        doneToday: sumBy(users, (item) => item.doneToday),
        targetToday: sumBy(teams, (item) => item.targetTotal),
        usersTotal: users.length,
        usersPassed: users.filter((item) => item.passed).length,
        provinces: provinces.length
    };
}

function buildQuality(rows: JobRow[], assigned: JobRow[], unique: DedupeResult, warnings: string[]): QualityData {
    const duplicateJobs = unique.duplicates;
    let badProvince = 0;
    let badStatus = 0;

    unique.rows.forEach((row) => {
        if (row.province === UNKNOWN_PROVINCE) badProvince += 1;
        if (row.statusKey === "other") badStatus += 1;
    });

    if (duplicateJobs > 0) warnings.push("Job ID ซ้ำของ user เดิม " + formatInt(duplicateJobs) + " รายการ (นับให้ครั้งเดียว)");
    if (badProvince > 0) warnings.push("PROVINCE ว่างหรือ #N/A " + formatInt(badProvince) + " แถว จัดเข้ากลุ่ม " + UNKNOWN_PROVINCE);
    if (badStatus > 0) warnings.push("STATUS Update ไม่ใช่ Completed/In Progress " + formatInt(badStatus) + " แถว");

    return {
        rowsRead: rows.length,
        rowsAssigned: unique.rows.length,
        rowsUnassigned: rows.length - assigned.length,
        duplicateJobs,
        badProvince,
        badStatus,
        warnings
    };
}

/* ==================== รอบรายงาน / baseline / history ==================== */

/**
* ไม่มีคอลัมน์วันที่ในข้อมูลดิบ จึงนับ "job/day" จากส่วนต่างของ Job ID ที่ Completed
* เทียบกับ snapshot ที่บันทึกไว้ตอนเช้า (KPI_Baseline)
*   รอบเช้า  = บันทึก baseline ใหม่ และรายงานทุกทีมที่ 0/target
*   รอบค่ำ   = Completed ปัจจุบัน ลบด้วย baseline ตอนเช้า = จำนวน Job ที่ปิดได้วันนี้
*/
function resolveSession(session: string, hour: number): string {
    const key = cleanText(session).toLowerCase();
    if (key === "morning" || key === "am" || key === "เช้า") return "morning";
    if (key === "evening" || key === "pm" || key === "ค่ำ" || key === "เย็น") return "evening";
    return hour < 12 ? "morning" : "evening";
}

/** รับค่าเวลาแบบ dd/MM/yyyy HH:mm จาก Power Automate ถ้าไม่ส่งมาจะใช้เวลาเครื่อง */
function parseRunStamp(runAtThai: string): RunStamp {
    const raw = cleanText(runAtThai);
    const match = raw.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:[ T](\d{1,2}):(\d{2}))?/);
    if (match) {
        const day = Number(match[1]);
        const month = Number(match[2]);
        const year = Number(match[3]);
        const hour = match[4] === undefined ? 8 : Number(match[4]);
        const minute = match[5] === undefined ? 0 : Number(match[5]);
        return {
            dateKey: year + "-" + pad2(month) + "-" + pad2(day),
            dateText: pad2(day) + "/" + pad2(month) + "/" + year,
            timeText: pad2(hour) + ":" + pad2(minute),
            hour,
            display: pad2(day) + "/" + pad2(month) + "/" + year + " " + pad2(hour) + ":" + pad2(minute)
        };
    }
    const now = new Date();
    const day = now.getDate();
    const month = now.getMonth() + 1;
    const year = now.getFullYear();
    const hour = now.getHours();
    const minute = now.getMinutes();
    return {
        dateKey: year + "-" + pad2(month) + "-" + pad2(day),
        dateText: pad2(day) + "/" + pad2(month) + "/" + year,
        timeText: pad2(hour) + ":" + pad2(minute),
        hour,
        display: pad2(day) + "/" + pad2(month) + "/" + year + " " + pad2(hour) + ":" + pad2(minute) + " (UTC)"
    };
}

/** อ่าน snapshot ล่าสุดจากชีต KPI_Baseline */
function readBaseline(workbook: ExcelScript.Workbook, stamp: RunStamp): BaselineData {
    const empty: BaselineData = {
        found: false, sameDay: false, dateKey: "", dateText: "-",
        session: "", savedAt: "", entries: []
    };
    const sheet = workbook.getWorksheet(BASELINE_SHEET);
    if (!sheet) return empty;
    const used = sheet.getUsedRange();
    if (!used) return empty;

    const values = used.getValues();
    let headerIndex = -1;
    for (let index = 0; index < values.length; index += 1) {
        if (normalizeKey(values[index][0]) === "user") { headerIndex = index; break; }
    }
    if (headerIndex < 0) return empty;

    const dateKey = cleanText(values.length > 1 ? values[1][1] : "");
    const entries: BaselineEntry[] = [];
    for (let index = headerIndex + 1; index < values.length; index += 1) {
        const userKey = cleanText(values[index][0]);
        if (!userKey) continue;
        const idsText = cleanText(values[index].length > 3 ? values[index][3] : "");
        const ids = idsText ? idsText.split("|").filter((item) => item.length > 0) : [];
        entries.push({
            userKey,
            completed: numberFrom(values[index].length > 2 ? values[index][2] : 0),
            ids
        });
    }

    return {
        found: entries.length > 0,
        sameDay: dateKey === stamp.dateKey,
        dateKey,
        dateText: dateKey ? thaiDate(dateKey) : "-",
        session: cleanText(values.length > 1 ? values[1][3] : ""),
        savedAt: cleanText(values.length > 2 ? values[2][1] : ""),
        entries
    };
}

/**
* หา "จำนวน Job ที่ปิดได้วันนี้" ราย user
* รอบเช้า ทุกคนเริ่มที่ 0/target ตามที่กำหนดไว้ในเงื่อนไขข้อ 2.3
*/
function applyDoneToday(users: UserStat[], baseline: BaselineData, mode: string, warnings: string[]): void {
    const baseIndex: { [key: string]: BaselineEntry } = {};
    baseline.entries.forEach((entry) => { baseIndex[entry.userKey] = entry; });

    if (mode === "morning") {
        users.forEach((user) => {
            user.doneToday = 0;
            user.doneJobs = [];
            user.passed = false;
            user.gap = user.target;
        });
        return;
    }

    if (!baseline.found) {
        warnings.push("ยังไม่มี baseline ในชีต " + BASELINE_SHEET + " จึงยังนับ job/day ไม่ได้ ให้รันรอบเช้าก่อน");
    } else if (!baseline.sameDay) {
        warnings.push("baseline เป็นของวันที่ " + baseline.dateText + " ไม่ใช่วันนี้ ตัวเลข job/day จึงเป็นยอดสะสมตั้งแต่วันนั้น");
    }

    const newUsers: string[] = [];

    users.forEach((user) => {
        const entry = baseIndex[user.userKey];

        // user ที่ยังไม่มีใน baseline = เพิ่งถูก assign หลังรอบเช้า
        // ถ้านับตรง ๆ งาน Completed เก่าทั้งหมดจะถูกนับเป็นผลงานวันนี้ จึงต้องกันไว้
        if (baseline.found && !entry) {
            newUsers.push(user.userName);
            user.doneJobs = [];
            user.doneToday = 0;
            user.passed = false;
            user.gap = user.target;
            return;
        }

        const known: { [key: string]: boolean } = {};
        if (entry) entry.ids.forEach((id) => { known[id] = true; });

        // งานที่ปิดวันนี้ = Job ที่ STATUS Update = Completed ตอนนี้ แต่ยังไม่มีใน baseline
        const doneJobs: JobRow[] = [];
        const seen: { [key: string]: boolean } = {};
        user.completedJobs.forEach((job) => {
            if (!job.jobId || known[job.jobId] || seen[job.jobId]) return;
            seen[job.jobId] = true;
            doneJobs.push(job);
        });
        doneJobs.sort((a, b) => a.prioritySort - b.prioritySort || compareText(a.jobId, b.jobId));

        user.doneJobs = baseline.found ? doneJobs : [];
        user.doneToday = user.doneJobs.length;
        user.passed = user.doneToday >= user.target;
        user.gap = Math.max(user.target - user.doneToday, 0);
    });

    if (newUsers.length > 0) {
        warnings.push("ยังนับ job/day ของ " + newUsers.join(", ") +
            " ไม่ได้ เพราะเพิ่งมีชื่อหลัง baseline รอบเช้า");
    }
}

/** เขียน snapshot ของรอบเช้าลงชีต KPI_Baseline */
function writeBaseline(workbook: ExcelScript.Workbook, users: UserStat[], stamp: RunStamp, warnings: string[]): void {
    try {
        let sheet = workbook.getWorksheet(BASELINE_SHEET);
        if (!sheet) sheet = workbook.addWorksheet(BASELINE_SHEET);
        const used = sheet.getUsedRange();
        if (used) used.clear(ExcelScript.ClearApplyTo.contents);

        const head: CellValue[][] = [
            ["NQM Daily KPI Baseline", "", "", "สคริปต์เขียนอัตโนมัติ ห้ามแก้ด้วยมือ"],
            ["BaselineDate", stamp.dateKey, "Session", "morning"],
            ["SavedAt", stamp.display, "Users", users.length],
            ["User", "Team", "CompletedCount", "CompletedJobIDs"]
        ];
        sheet.getRangeByIndexes(0, 0, head.length, 4).setValues(head);

        if (users.length > 0) {
            const body: CellValue[][] = users.map((user) => [
                user.userKey,
                user.team,
                user.completed,
                user.completedIds.join("|")
            ]);
            sheet.getRangeByIndexes(head.length, 0, body.length, 4).setValues(body);
        }
        sheet.getRange("A4:D4").getFormat().getFont().setBold(true);
    } catch (error) {
        warnings.push("เขียนชีต " + BASELINE_SHEET + " ไม่สำเร็จ (ไฟล์อาจเปิดแบบอ่านอย่างเดียว)");
    }
}

/** ต่อท้าย log ผลรอบค่ำลงชีต KPI_History ไว้ดูย้อนหลังและทำ Dashboard */
function appendHistory(workbook: ExcelScript.Workbook, users: UserStat[], stamp: RunStamp, warnings: string[]): void {
    if (users.length === 0) return;
    try {
        let sheet = workbook.getWorksheet(HISTORY_SHEET);
        let nextRow = 0;
        if (!sheet) {
            sheet = workbook.addWorksheet(HISTORY_SHEET);
            const header: CellValue[][] = [[
                "Date", "Session", "Team", "User", "Target", "DoneToday",
                "Result", "TotalAssigned", "Completed", "InProgress", "PctComplete", "SavedAt"
            ]];
            sheet.getRangeByIndexes(0, 0, 1, 12).setValues(header);
            sheet.getRange("A1:L1").getFormat().getFont().setBold(true);
            nextRow = 1;
        } else {
            const used = sheet.getUsedRange();
            nextRow = used ? used.getRowIndex() + used.getRowCount() : 1;
            if (nextRow < 1) nextRow = 1;
        }

        const body: CellValue[][] = users.map((user) => [
            stamp.dateKey,
            "evening",
            user.team,
            user.userName,
            user.target,
            user.doneToday,
            user.passed ? "PASS" : "MISS",
            user.total,
            user.completed,
            user.inProgress,
            user.pctComplete,
            stamp.display
        ]);
        sheet.getRangeByIndexes(nextRow, 0, body.length, 12).setValues(body);
    } catch (error) {
        warnings.push("เขียนชีต " + HISTORY_SHEET + " ไม่สำเร็จ (ไฟล์อาจเปิดแบบอ่านอย่างเดียว)");
    }
}

function buildMeta(
    mode: string,
    stamp: RunStamp,
    goalM: number,
    goalL: number,
    dashboardUrl: string,
    sourceUrl: string,
    baseline: BaselineData,
    sheetName: string
): MetaData {
    const morning = mode === "morning";
    let baselineLabel: string;
    if (morning) {
        baselineLabel = "บันทึก baseline ของวันนี้แล้ว ทุกทีมเริ่มที่ 0/target";
    } else if (!baseline.found) {
        baselineLabel = "ยังไม่มี baseline ให้เทียบ (ให้รันรอบเช้าก่อน)";
    } else if (baseline.sameDay) {
        baselineLabel = "เทียบกับ baseline เช้าวันนี้ " + baseline.savedAt;
    } else {
        baselineLabel = "เทียบกับ baseline วันที่ " + baseline.dateText + " (ยอดสะสม)";
    }

    return {
        title: "📡 NQM Daily KPI — Optimize Team",
        session: mode,
        sessionLabel: morning ? "รอบเช้า ก่อนเริ่มงาน" : "รอบค่ำ หลังเลิกงาน",
        sessionIcon: morning ? "🌅" : "🌙",
        sessionNote: morning
            ? "เริ่มวันใหม่ที่ 0/target — รายการด้านล่างคือคิวงานที่ต้องปิดวันนี้"
            : "สรุปผลจริงเทียบเป้า job/day ของแต่ละ User",
        reportDate: stamp.dateText,
        runAt: stamp.display,
        targetM: goalM,
        targetL: goalL,
        sourceLabel: "Excel Online • ชีต " + sheetName,
        dashboardUrl: cleanText(dashboardUrl) || "https://www.office.com/launch/excel",
        sourceUrl: cleanText(sourceUrl) || "https://www.office.com/launch/excel",
        baselineLabel
    };
}

/* ========================= ประกอบ Adaptive Card ========================= */

interface RenderOptions {
    jobsPerUser: number;
    maxProvinces: number;
    showProvinceUsers: boolean;
    showDoneJobs: boolean;
    showOpenJobs: boolean;
    showProvinces: boolean;
}

/**
* สร้างการ์ดแล้ววัดขนาดจริงหลัง escape ถ้าเกินลิมิตของ Teams จะค่อย ๆ ย่อรายละเอียด
* ตามลำดับ โดยรักษาส่วน Checklist ราย User (หัวใจของรายงาน) ไว้จนถึงขั้นสุดท้าย
*/
function buildAdaptiveCardJson(data: CardData, jobsPerUser: number): string {
    const plans: RenderOptions[] = [
        { jobsPerUser, maxProvinces: 25, showProvinceUsers: true, showDoneJobs: true, showOpenJobs: true, showProvinces: true },
        { jobsPerUser, maxProvinces: 15, showProvinceUsers: true, showDoneJobs: true, showOpenJobs: true, showProvinces: true },
        { jobsPerUser, maxProvinces: 12, showProvinceUsers: false, showDoneJobs: true, showOpenJobs: true, showProvinces: true },
        { jobsPerUser: 3, maxProvinces: 10, showProvinceUsers: false, showDoneJobs: true, showOpenJobs: true, showProvinces: true },
        { jobsPerUser: 2, maxProvinces: 8, showProvinceUsers: false, showDoneJobs: false, showOpenJobs: true, showProvinces: true },
        { jobsPerUser: 1, maxProvinces: 6, showProvinceUsers: false, showDoneJobs: false, showOpenJobs: true, showProvinces: true },
        { jobsPerUser: 0, maxProvinces: 6, showProvinceUsers: false, showDoneJobs: false, showOpenJobs: false, showProvinces: true },
        { jobsPerUser: 0, maxProvinces: 0, showProvinceUsers: false, showDoneJobs: false, showOpenJobs: false, showProvinces: false }
    ];

    let json = "";
    for (let index = 0; index < plans.length; index += 1) {
        json = JSON.stringify(buildCard(data, plans[index], index > 0));
        if (payloadByteLength(json) <= MAX_TEAMS_PAYLOAD_BYTES) return json;
    }
    const compact = JSON.stringify(buildCompactCard(data));
    return payloadByteLength(compact) <= MAX_TEAMS_PAYLOAD_BYTES ? compact : json;
}

function buildCard(data: CardData, options: RenderOptions, trimmed: boolean): object {
    const body: object[] = [];
    buildHeader(body, data);

    if (!data.hasData) {
        body.push(cardText(
            "ไม่พบแถวที่มีค่า Assign_to_user ในชีตข้อมูล จึงยังคำนวณ job/day ไม่ได้",
            { color: "Attention", weight: "Bolder" }
        ));
    } else {
        buildOverviewSection(body, data);
        buildTeamSection(body, data);
        buildChecklistSection(body, data);
        if (options.showDoneJobs && data.meta.session === "evening") buildDoneJobSection(body, data, options);
        if (options.showOpenJobs) buildOpenJobSection(body, data, options);
        if (options.showProvinces) buildProvinceSection(body, data, options);
    }

    buildFooter(body, data, options, trimmed);

    return {
        $schema: "https://adaptivecards.io/schemas/adaptive-card.json",
        type: "AdaptiveCard",
        version: "1.5",
        fallbackText: "NQM Daily KPI — กรุณาเปิดด้วย Microsoft Teams เวอร์ชันล่าสุด",
        msteams: { width: "Full" },
        body,
        actions: [
            { type: "Action.OpenUrl", title: "📊 Dashboard", url: data.meta.dashboardUrl },
            { type: "Action.OpenUrl", title: "📁 ไฟล์ต้นทาง", url: data.meta.sourceUrl }
        ]
    };
}

function buildHeader(body: object[], data: CardData): void {
    const meta = data.meta;
    body.push({
        type: "Container",
        style: "emphasis",
        bleed: true,
        items: [
            {
                type: "ColumnSet",
                columns: [
                    cardColumn("stretch", [
                        cardText(meta.title, { size: "Large", weight: "Bolder", color: "Accent", spacing: "None" }),
                        cardText(
                            meta.sessionIcon + " " + meta.sessionLabel + " • รอบข้อมูล " + meta.reportDate,
                            { size: "Small", isSubtle: true, spacing: "None" }
                        )
                    ]),
                    cardColumn("auto", [
                        cardValue("🎯 M ≥ " + meta.targetM + " • L ≥ " + meta.targetL, {
                            size: "Small", weight: "Bolder", color: "Good", horizontalAlignment: "Right"
                        }),
                        cardValue("⏱ " + meta.runAt, {
                            size: "Small", isSubtle: true, horizontalAlignment: "Right", spacing: "None"
                        })
                    ])
                ]
            },
            cardText(meta.sessionNote, { size: "Small", spacing: "Small" })
        ]
    });
}

function buildOverviewSection(body: object[], data: CardData): void {
    const view = data.overview;
    const morning = data.meta.session === "morning";
    const dayValue = morning
        ? "0/" + formatInt(view.targetToday)
        : formatInt(view.doneToday) + "/" + formatInt(view.targetToday);

    body.push({
        type: "Container",
        separator: true,
        spacing: "Medium",
        items: [
            cardText("📊 ① ภาพรวมประจำวัน", { weight: "Bolder", color: "Accent" }),
            {
                type: "ColumnSet",
                columns: [
                    metricColumn("📦 งานทั้งหมด", formatInt(view.totalJob), "Default"),
                    metricColumn("✅ Completed", formatInt(view.completed), "Good"),
                    metricColumn("⏳ In Progress", formatInt(view.inProgress), "Warning"),
                    metricColumn("🎯 %สำเร็จ", formatPct(view.pctComplete), "Accent")
                ]
            },
            cardValue(
                (morning ? "🌅" : "🏁") + " Job/day วันนี้ **" + dayValue + "**  •  👥 ผ่านเป้า **" +
                formatInt(view.usersPassed) + "/" + formatInt(view.usersTotal) + " คน**  •  🗺️ " +
                formatInt(view.provinces) + " จังหวัด",
                { spacing: "Small", color: morning ? "Default" : "Good" }
            ),
            cardValue("🧮 สูตร: Assign_to_user → Scan → STATUS Update → Job ID + Priority",
                { size: "Small", isSubtle: true, spacing: "Small" })
        ]
    });
}

function buildTeamSection(body: object[], data: CardData): void {
    const morning = data.meta.session === "morning";
    const items: object[] = [cardText("🏷️ ② เป้าหมาย job/day ราย Team", { weight: "Bolder", color: "Accent" })];

    data.teams.forEach((team) => {
        const done = morning ? 0 : team.doneToday;
        const passed = morning ? 0 : team.usersPassed;
        items.push({
            type: "ColumnSet",
            separator: true,
            spacing: "Small",
            columns: [
                cardColumn(46, [cardValue(teamIcon(team.team) + " **" + team.label + "**\n\nเป้า " +
                    team.target + " job/day • " + team.users + " คน", { size: "Small" })]),
                cardColumn(30, [cardValue(progressBar(done, team.targetTotal) + "\n\n**" +
                    formatInt(done) + "/" + formatInt(team.targetTotal) + "** job", {
                        size: "Small", horizontalAlignment: "Right",
                        color: done >= team.targetTotal ? "Good" : (done > 0 ? "Warning" : "Default")
                    })]),
                cardColumn(24, [cardValue("ผ่านเป้า\n\n**" + passed + "/" + team.users + " คน**", {
                    size: "Small", horizontalAlignment: "Right",
                    color: passed >= team.users ? "Good" : "Warning"
                })])
            ]
        });
    });

    body.push({ type: "Container", separator: true, spacing: "Medium", items });
}

/**
* ③ Check list ราย User ว่าทำได้ตาม target หรือไม่
* รวมทุกคนในทีมเดียวกันไว้ใน TextBlock เดียว ประหยัดขนาด payload ราว 5 เท่าเทียบกับ
* การแยก ColumnSet ต่อคน ทำให้ใส่รายละเอียดส่วนอื่นได้ครบโดยไม่ชนลิมิตของ Teams
*/
function buildChecklistSection(body: object[], data: CardData): void {
    const morning = data.meta.session === "morning";
    const items: object[] = [
        cardText("✅ ③ Check list ราย User เทียบเป้า job/day", { weight: "Bolder", color: "Accent" }),
        cardValue(morning
            ? "เริ่มวันที่ 0/target ทุกคน — ติดตามผลอีกครั้งในรอบค่ำ"
            : "ผลจริงวันนี้เทียบเป้าหมายของแต่ละทีม",
            { size: "Small", isSubtle: true, spacing: "None" })
    ];

    ["M", "L", "-"].forEach((team) => {
        const members = data.users.filter((item) => item.team === team);
        if (members.length === 0) return;
        const passed = morning ? 0 : members.filter((item) => item.passed).length;

        const lines = [teamIcon(team) + " **" + teamLabel(team) + "** — เป้า " + members[0].target +
            " job/day — ผ่าน " + passed + "/" + members.length + " คน"];

        members.forEach((user) => {
            const done = morning ? 0 : user.doneToday;
            const ok = !morning && user.passed;
            const icon = morning ? "⬜" : (ok ? "✅" : "❌");
            const note = morning
                ? "รอผลรอบค่ำ"
                : (ok
                    ? (done > user.target ? "ผ่าน +" + formatInt(done - user.target) : "ถึงเป้าพอดี")
                    : "ขาดอีก " + formatInt(user.gap));
            lines.push(icon + " " + user.userName + " **" + formatInt(done) + "/" + formatInt(user.target) +
                "** " + progressBar(done, user.target) + " " + note);
        });

        items.push(cardText(lines.join("\n\n"), { size: "Small", spacing: "Small", separator: true }));
    });

    body.push({ type: "Container", separator: true, spacing: "Medium", items });
}

/** งานที่ปิดได้วันนี้ (เฉพาะรอบค่ำ) — แสดง Job ID + Priority ตามสูตรข้อ 4 */
function buildDoneJobSection(body: object[], data: CardData, options: RenderOptions): void {
    const active = data.users.filter((user) => user.doneJobs.length > 0);
    const items: object[] = [
        cardText("🎉 ④ งานที่ปิดได้วันนี้ (Completed ใหม่)", { weight: "Bolder", color: "Good" })
    ];

    if (active.length === 0) {
        items.push(cardValue("ยังไม่มี Job ที่เปลี่ยนเป็น Completed เพิ่มจาก baseline ของเช้านี้",
            { size: "Small", isSubtle: true, spacing: "None" }));
    } else {
        active.forEach((user) => {
            const lines = ["👤 **" + user.userName + "** (" + user.team + ") — ปิดได้ " +
                formatInt(user.doneToday) + "/" + formatInt(user.target) + " job"];
            appendJobLines(lines, user.doneJobs, options.jobsPerUser);
            items.push(cardText(lines.join("\n\n"), { size: "Small", spacing: "Small" }));
        });
    }

    body.push({ type: "Container", separator: true, spacing: "Medium", items });
}

/** งานคงค้าง: Assign_to_user → STATUS Update = In Progress → แสดง Job ID + Priority */
function buildOpenJobSection(body: object[], data: CardData, options: RenderOptions): void {
    const morning = data.meta.session === "morning";
    const index = morning ? "④" : "⑤";
    const items: object[] = [
        cardText(morning
            ? "📋 " + index + " คิวงานที่ต้องปิดวันนี้ (In Progress)"
            : "📋 " + index + " งานคงค้างยกไปวันถัดไป (In Progress)",
            { weight: "Bolder", color: "Accent" }),
        cardValue("เรียงตาม Priority • รูปแบบ: Job ID — Priority — จังหวัด",
            { size: "Small", isSubtle: true, spacing: "None" })
    ];

    const active = data.users.filter((user) => user.openJobs.length > 0);
    if (active.length === 0) {
        items.push(cardValue("ไม่มีงานค้าง ทุก Job อยู่ในสถานะ Completed 🎉",
            { size: "Small", color: "Good", spacing: "None" }));
    } else {
        active.forEach((user) => {
            const lines = ["👤 **" + user.userName + "** (" + user.team + ") • ⏳ " +
                formatInt(user.openJobs.length) + " งาน • " + provinceLabel(distinctProvinces(user.openJobs))];
            appendJobLines(lines, user.openJobs, options.jobsPerUser);
            items.push(cardText(lines.join("\n\n"), { size: "Small", spacing: "Small" }));
        });
    }

    body.push({ type: "Container", separator: true, spacing: "Medium", items });
}

/** ⑤/⑥ สรุปภาพรวมประจำวันแต่ละ Province แยกตาม User */
function buildProvinceSection(body: object[], data: CardData, options: RenderOptions): void {
    const index = data.meta.session === "morning" ? "⑤" : "⑥";
    const shown = options.maxProvinces > 0 ? data.provinces.slice(0, options.maxProvinces) : [];
    const items: object[] = [
        cardText("🗺️ " + index + " สรุปราย Province แยกตาม User", { weight: "Bolder", color: "Accent" }),
        cardValue("แสดง " + shown.length + "/" + data.provinces.length + " จังหวัด • งาน / ✅ Completed / ⏳ In Progress",
            { size: "Small", isSubtle: true, spacing: "None" })
    ];

    const lines: string[] = [];
    shown.forEach((province) => {
        lines.push("📍 **" + province.province + "** " + formatInt(province.total) + " งาน • ✅ " +
            formatInt(province.completed) + " • ⏳ " + formatInt(province.inProgress) + " • " +
            formatPct(province.pctComplete));
        if (options.showProvinceUsers) {
            lines.push("↳ " + province.users.map((user) =>
                user.userName + "(" + user.team + ") " + formatInt(user.total) +
                " ✅" + formatInt(user.completed) + " ⏳" + formatInt(user.inProgress) +
                (user.doneToday > 0 ? " 🎉" + formatInt(user.doneToday) : "")
            ).join(" · "));
        }
    });
    if (lines.length > 0) items.push(cardText(lines.join("\n\n"), { size: "Small", spacing: "Small" }));

    body.push({ type: "Container", separator: true, spacing: "Medium", items });
}

function buildFooter(body: object[], data: CardData, options: RenderOptions, trimmed: boolean): void {
    const quality = data.quality;
    const items: object[] = [];

    items.push(cardText(
        "🗂️ อ่าน " + formatInt(quality.rowsRead) + " แถว • มีผู้รับผิดชอบ " + formatInt(quality.rowsAssigned) +
        " แถว • ไม่ระบุผู้รับผิดชอบ " + formatInt(quality.rowsUnassigned) + " แถว",
        { size: "Small", isSubtle: true, spacing: "None" }
    ));
    items.push(cardText("🧷 " + data.meta.baselineLabel, { size: "Small", isSubtle: true, spacing: "None" }));

    if (quality.warnings.length > 0) {
        items.push(cardText("⚠️ ข้อควรตรวจสอบ: " + quality.warnings.join(" • "), {
            size: "Small", color: "Warning", spacing: "Small"
        }));
    }
    if (trimmed) {
        items.push(cardText("ℹ️ การ์ดถูกย่อรายละเอียดบางส่วนให้พอดีลิมิตของ Teams — ดูฉบับเต็มได้ที่ Dashboard", {
            size: "Small", color: "Warning", spacing: "Small"
        }));
    }
    items.push(cardText(data.meta.sourceLabel, { size: "Small", isSubtle: true, spacing: "Small" }));

    body.push({ type: "Container", separator: true, spacing: "Medium", items });
}

/** การ์ดแบบย่อ ใช้เมื่อข้อมูลยาวจนย่อแบบปกติแล้วยังเกินลิมิต */
function buildCompactCard(data: CardData): object {
    const morning = data.meta.session === "morning";
    const teamLine = data.teams.map((team) =>
        teamIcon(team.team) + " " + (morning ? 0 : team.doneToday) + "/" + team.targetTotal
    ).join(" • ");

    return {
        $schema: "https://adaptivecards.io/schemas/adaptive-card.json",
        type: "AdaptiveCard",
        version: "1.5",
        msteams: { width: "Full" },
        body: [
            cardText(data.meta.title, { size: "Large", weight: "Bolder", color: "Accent" }),
            cardText(data.meta.sessionIcon + " " + data.meta.sessionLabel + " • " + data.meta.runAt, { size: "Small", isSubtle: true }),
            cardText("① 📦 " + formatInt(data.overview.totalJob) + " | ✅ " + formatInt(data.overview.completed) +
                " | ⏳ " + formatInt(data.overview.inProgress) + " | " + formatPct(data.overview.pctComplete), { weight: "Bolder" }),
            cardText("② Job/day: " + teamLine, { size: "Small" }),
            cardText("③ ผ่านเป้า " + data.overview.usersPassed + "/" + data.overview.usersTotal + " คน", { size: "Small" }),
            cardText("⚠️ การ์ดถูกย่ออัตโนมัติเพื่อให้ส่งเข้า Teams ได้ กรุณาเปิด Dashboard เพื่อดูรายละเอียดเต็ม",
                { size: "Small", color: "Warning" })
        ],
        actions: [
            { type: "Action.OpenUrl", title: "📊 Dashboard", url: data.meta.dashboardUrl },
            { type: "Action.OpenUrl", title: "📁 ไฟล์ต้นทาง", url: data.meta.sourceUrl }
        ]
    };
}

function buildErrorCard(title: string, detail: string, stamp: RunStamp): object {
    return {
        $schema: "https://adaptivecards.io/schemas/adaptive-card.json",
        type: "AdaptiveCard",
        version: "1.5",
        msteams: { width: "Full" },
        body: [
            cardText("📡 NQM Daily KPI", { size: "Large", weight: "Bolder", color: "Accent" }),
            cardText("⛔ " + title, { weight: "Bolder", color: "Attention" }),
            cardText(detail, { size: "Small" }),
            cardText("⏱ " + stamp.display, { size: "Small", isSubtle: true })
        ]
    };
}

/** ต่อรายการ Job (Job ID + Priority + จังหวัด) เข้าไปในบรรทัดของ user คนนั้น */
function appendJobLines(lines: string[], jobs: JobRow[], limit: number): void {
    if (limit <= 0 || jobs.length === 0) return;
    const shown = jobs.slice(0, limit);
    shown.forEach((job) => {
        const priority = job.priorityText === "-" ? "" : job.priorityText + " — ";
        lines.push("• " + (job.jobId || "ไม่มี Job ID") + " — " + priority + job.province);
    });
    if (jobs.length > shown.length) {
        lines.push("• … อีก " + formatInt(jobs.length - shown.length) + " งาน");
    }
}

/** รายชื่อจังหวัดที่ไม่ซ้ำจากชุดงานที่ส่งเข้ามา (เรียงตามจำนวนงานมากไปน้อย) */
function distinctProvinces(jobs: JobRow[]): string[] {
    const counts: { [key: string]: number } = {};
    const order: string[] = [];
    jobs.forEach((job) => {
        if (counts[job.province] === undefined) {
            counts[job.province] = 0;
            order.push(job.province);
        }
        counts[job.province] += 1;
    });
    return order.sort((a, b) => counts[b] - counts[a] || compareText(a, b));
}

function provinceLabel(provinces: string[]): string {
    if (provinces.length === 0) return "-";
    if (provinces.length <= 3) return provinces.join(", ");
    return provinces.slice(0, 3).join(", ") + " +" + (provinces.length - 3);
}

function teamIcon(team: string): string {
    if (team === "M") return "🅼";
    if (team === "L") return "🅻";
    return "▫️";
}

function teamLabel(team: string): string {
    if (team === "M") return "Optimize (M)";
    if (team === "L") return "Optimize (L)";
    return "ไม่ระบุทีม";
}

/** แถบความคืบหน้า 5 ช่อง อ่านง่ายบนมือถือและไม่กินขนาด payload */
function progressBar(done: number, target: number): string {
    const slots = 5;
    if (target <= 0) return "▱▱▱▱▱";
    const filled = Math.max(0, Math.min(slots, Math.round((done / target) * slots)));
    let bar = "";
    for (let index = 0; index < slots; index += 1) bar += index < filled ? "▰" : "▱";
    return bar;
}

/* ============================== ตัวช่วยทั่วไป ============================== */

function cardText(text: string, options: object): object {
    return Object.assign({ type: "TextBlock", text, wrap: true }, options);
}

function cardValue(text: string, options: object): object {
    return Object.assign({ type: "TextBlock", text }, options);
}

function cardColumn(width: string | number, items: object[]): object {
    return { type: "Column", width, items };
}

function metricColumn(label: string, value: string, color: string): object {
    return cardColumn("stretch", [
        cardText(label, { size: "Small", isSubtle: true, spacing: "None" }),
        cardValue(value, { size: "Large", weight: "Bolder", color, spacing: "None" })
    ]);
}

function cleanText(value: CellValue): string {
    if (value === null || value === undefined) return "";
    return String(value).replace(/[\r\n\t]+/g, " ").trim();
}

/** ตัดช่องว่าง _ - และตัวพิมพ์ใหญ่เล็กออก เพื่อเทียบชื่อหัวคอลัมน์ */
function normalizeKey(value: CellValue): string {
    return cleanText(value).toLowerCase().replace(/[\s_\-.]+/g, "");
}

function numberFrom(value: CellValue): number {
    if (typeof value === "number") return isFinite(value) ? value : 0;
    const text = cleanText(value).replace(/,/g, "");
    if (!text) return 0;
    const num = Number(text);
    return isFinite(num) ? num : 0;
}

function positiveNumber(value: number, fallback: number): number {
    const num = numberFrom(value);
    return num > 0 ? num : fallback;
}

function clampLimit(value: number, fallback: number, min: number, max: number): number {
    const num = Math.round(numberFrom(value));
    if (num < min) return fallback;
    return Math.min(num, max);
}

function percent(part: number, total: number): number {
    if (!total || total <= 0) return 0;
    return Math.round((part / total) * 1000) / 10;
}

function formatInt(value: number): string {
    const rounded = Math.round(numberFrom(value));
    const text = String(Math.abs(rounded));
    let out = "";
    for (let index = 0; index < text.length; index += 1) {
        if (index > 0 && (text.length - index) % 3 === 0) out += ",";
        out += text.charAt(index);
    }
    return (rounded < 0 ? "-" : "") + out;
}

function formatPct(value: number): string {
    return String(Math.round(numberFrom(value))) + "%";
}

function pad2(value: number): string {
    return value < 10 ? "0" + value : String(value);
}

/** yyyy-MM-dd เป็น dd/MM/yyyy */
function thaiDate(dateKey: string): string {
    const parts = dateKey.split("-");
    if (parts.length !== 3) return dateKey;
    return parts[2] + "/" + parts[1] + "/" + parts[0];
}

function sumBy<T>(items: T[], selector: (item: T) => number): number {
    let total = 0;
    items.forEach((item) => { total += selector(item); });
    return total;
}

function compareText(a: string, b: string): number {
    if (a === b) return 0;
    return a < b ? -1 : 1;
}

/** เรียง M ก่อน L แล้วเรียงคนที่ทำได้มากที่สุดขึ้นก่อน */
function compareUsers(a: UserStat, b: UserStat): number {
    const rank = (team: string) => (team === "M" ? 0 : (team === "L" ? 1 : 2));
    return rank(a.team) - rank(b.team)
        || b.doneToday - a.doneToday
        || b.pctComplete - a.pctComplete
        || compareText(a.userName, b.userName);
}

/**
* Power Automate ส่งการ์ดเป็น JSON string ซ้อนอีกชั้น ทำให้ทุก " และ \ ถูก escape เพิ่ม 1 byte
* จึงต้องวัดขนาดหลัง escape เพื่อไม่ให้ชน RequestEntityTooLarge ตอน Post card
*/
function payloadByteLength(value: string): number {
    let escaped = 0;
    for (let index = 0; index < value.length; index += 1) {
        const char = value.charAt(index);
        if (char === "\"" || char === "\\") escaped += 1;
    }
    return utf8ByteLength(value) + escaped;
}

function utf8ByteLength(value: string): number {
    let bytes = 0;
    for (let index = 0; index < value.length; index += 1) {
        const code = value.charCodeAt(index);
        if (code < 0x80) bytes += 1;
        else if (code < 0x800) bytes += 2;
        else if (code >= 0xD800 && code <= 0xDBFF && index + 1 < value.length) {
            bytes += 4;
            index += 1;
        } else bytes += 3;
    }
    return bytes;
}
