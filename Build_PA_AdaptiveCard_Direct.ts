/**
* Office Script: Build_PA_AdaptiveCard_Direct
* ใช้กับ Excel Online > Automate > New Script แล้วเรียกจาก Power Automate ด้วย Run script.
*
* แหล่งข้อมูล: ชีต PA_Summary และตาราง
*   tbl_KPI, tbl_Zone, tbl_Group, tbl_GroupUser11,
*   tbl_TeamDayUser, tbl_TeamDayGroup
*
* สคริปต์สร้าง Adaptive Card JSON สำเร็จรูปและคืนเป็น string ให้ Power Automate โดยตรง.
* Flow ใช้เพียง Recurrence → Run_script → Post Adaptive Card.
*
* สีแท่งกราฟ Chart.HorizontalBar
*   - Group / User : ไล่ระดับตาม % Progress 🟢 good ≥ SLA (ค่าเริ่มต้น 80%) • 🟡 warning 50–79% • 🔴 attention < 50%
*   - Zone         : แยกสี "ตาม Zone" เท่านั้น ไม่อ้างอิง SLA (ZONE_CHART_COLORS หมุนตามลำดับ Zone)
*   - คำอธิบายเกณฑ์สี (legend) แสดงจุดเดียวในบรรทัด SLA ของ KPI Overview
*
* การแสดงราย User
*   - แสดงครบทุกคนเป็นค่าเริ่มต้น ทั้ง ✅ มีผลงาน / ⚪ ไม่มีผลงาน / 📅 Day Time ราย User
*   - "⚪ User ไม่มีผลงาน" และ "📅 Day Time ราย User" ซ่อนไว้ใต้ปุ่ม Action.ToggleVisibility ท้ายการ์ด
*   - maxActiveUsers / maxIdleUsers / maxDayUsers = จำนวนขั้นต่ำที่ต้องคงไว้เมื่อการ์ดใหญ่เกินลิมิต Teams
*     (ไม่ใช่เพดานอีกต่อไป — ใส่ 0 หรือค่าว่างจะใช้ค่าเริ่มต้น 16 / 8 / 12)
*
* คุณภาพข้อมูล (Formula Error #REF!/#NAME? ฯลฯ)
*   - ยังคงตรวจนับและเก็บเป็น warnings/quality ไว้ตามเดิมเพื่อไม่ให้เสียโครงสร้างระบบ
*   - แต่ "ไม่แสดง" เป็นแถบแจ้งเตือนบนการ์ดอีกต่อไป เพื่อเพิ่มพื้นที่ให้เนื้อหาการ์ดหลัก
*/

type CellValue = string | number | boolean;

interface TableData {
    name: string;
    headers: string[];
    values: CellValue[][];
    texts: string[][];
    dataStartRow: number;
}

interface MetaData {
    title: string;
    dataSet: string;
    reportDate: string;
    runAt: string;
    windowDays: number;
    slaTarget: number;
    zoneTargetPct: number;
    targetM: number;
    targetL: number;
    sourceLabel: string;
    dashboardUrl: string;
    sourceUrl: string;
}

interface KpiData {
    totalJob: number;
    totalJobText: string;
    completeJob: number;
    completeJobText: string;
    inProgress: number;
    inProgressText: string;
    pctComplete: number;
    pctCompleteText: string;
    newEntry14d: number;
    newEntry14dText: string;
}

interface ZoneData {
    zone: string;
    total: number;
    totalText: string;
    complete: number;
    completeText: string;
    inProgress: number;
    inProgressText: string;
    pctComplete: number;
    pctCompleteText: string;
    icon: string;
    color: string;
}

interface GroupData {
    group: string;
    shortGroup: string;
    teams: number;
    teamsText: string;
    capacityPerDay: number;
    capacityText: string;
    complete: number;
    completeText: string;
    jobPerDay: number;
    jobPerDayText: string;
    pctComplete: number;
    pctCompleteText: string;
    sla: string;
    icon: string;
    color: string;
}

interface UserData {
    user: string;
    team: string;
    group: string;
    targetPerDay: number;
    targetText: string;
    complete: number;
    completeText: string;
    inProgress: number;
    inProgressText: string;
    jobPerDay: number;
    jobPerDayText: string;
    pctComplete: number;
    pctCompleteText: string;
    sla: string;
    icon: string;
    color: string;
    ytd: number;
    ytdText: string;
}

interface DayUserData {
    user: string;
    team: string;
    group: string;
    remainingDay: number;
    remainingText: string;
    dayOff: number;
    dayOffText: string;
    workingDay: number;
    workingText: string;
    icon: string;
    color: string;
}

interface DayGroupData {
    group: string;
    title: string;
    remainingDay: number;
    remainingText: string;
    dayOff: number;
    dayOffText: string;
    workingDay: number;
    workingText: string;
}

interface DonutPoint {
    legend: string;
    value: number;
    color: string;
}

interface XYPoint {
    x: string;
    y: number;
    color: string;
}

interface DayChartPoint {
    title: string;
    remainingDay: number;
    dayOff: number;
    workingDay: number;
}

interface ChartData {
    overview: DonutPoint[];
    zones: XYPoint[];
    groups: XYPoint[];
    users: XYPoint[];
    dayTime: DayChartPoint[];
}

interface CountData {
    rowsTotal: number;
    usersActive: number;
    usersIdle: number;
    zonesTotal: number;
    teamsTotal: number;
    dayUsersTotal: number;
    activeShown: number;
    idleShown: number;
    dayUsersShown: number;
}

interface QualityData {
    level: string;
    title: string;
    message: string;
    formulaErrorCount: number;
    warnings: string[];
}

interface CardData {
    showContent: boolean;
    showEmptyState: boolean;
    showWarning: boolean;
    meta: MetaData;
    kpi: KpiData;
    counts: CountData;
    quality: QualityData;
    zones: ZoneData[];
    groups: GroupData[];
    usersActive: UserData[];
    usersIdle: UserData[];
    dayGroups: DayGroupData[];
    dayUsers: DayUserData[];
    charts: ChartData;
}

function main(
    workbook: ExcelScript.Workbook,
    runAtThai: string,
    dashboardUrl: string,
    sourceUrl: string,
    maxActiveUsers: number,
    maxIdleUsers: number,
    maxDayUsers: number
): string {
    const sourceSheetName = "PA_Summary";
    const summary = workbook.getWorksheet(sourceSheetName);

    if (!summary) {
        throw new Error(`ไม่พบชีต ${sourceSheetName}`);
    }
    const warnings: string[] = [];
    const tableNames = [
        "tbl_KPI",
        "tbl_Zone",
        "tbl_Group",
        "tbl_GroupUser11",
        "tbl_TeamDayUser",
        "tbl_TeamDayGroup"
    ];
    const found: string[] = [];
    const missing: string[] = [];
    const tables: TableData[] = [];

    tableNames.forEach((name) => {
        const table = workbook.getTable(name);
        if (table) {
            found.push(name);
            tables.push(readTable(table));
        } else {
            missing.push(name);
            warnings.push(`ไม่พบตาราง ${name}`);
        }
    });

    const kpiTable = getTableData(tables, "tbl_KPI");
    const zoneTable = getTableData(tables, "tbl_Zone");
    const groupTable = getTableData(tables, "tbl_Group");
    const userTable = getTableData(tables, "tbl_GroupUser11");
    const dayUserTable = getTableData(tables, "tbl_TeamDayUser");
    const dayGroupTable = getTableData(tables, "tbl_TeamDayGroup");

    const windowDays = positiveNumber(summary.getRange("B5").getValue(), 7);
    const targetM = positiveNumber(summary.getRange("B6").getValue(), 4);
    const targetL = positiveNumber(summary.getRange("B7").getValue(), 2);
    const slaTarget = positiveNumber(summary.getRange("B8").getValue(), 80);
    const zoneTargetPct = 5;

    const kpi = buildKpi(kpiTable, warnings);
    const zones = buildZones(zoneTable, zoneTargetPct, warnings);
    const groups = buildGroups(groupTable, slaTarget, warnings);
    const ytdValues = readYtd(summary, userTable);
    const allUsers = buildUsers(userTable, ytdValues, targetM, targetL, slaTarget, warnings);
    const allDayUsers = buildDayUsers(dayUserTable, warnings);
    const dayGroups = buildDayGroups(dayGroupTable, warnings);

    const activeAll = allUsers
        .filter((item) => item.complete > 0 || item.jobPerDay > 0)
        .sort((a, b) => b.pctComplete - a.pctComplete || a.user.localeCompare(b.user));
    const idleAll = allUsers
        .filter((item) => item.complete <= 0 && item.jobPerDay <= 0)
        .sort((a, b) => a.group.localeCompare(b.group) || a.user.localeCompare(b.user));
    const daySorted = allDayUsers
        .slice()
        .sort((a, b) => b.workingDay - a.workingDay || a.user.localeCompare(b.user));

    // แสดง User ครบทุกคนเป็นค่าเริ่มต้น (ทั้งกลุ่มมีผลงาน / ไม่มีผลงาน / Day Time ราย User)
    // พารามิเตอร์ maxActiveUsers, maxIdleUsers, maxDayUsers จาก Flow ไม่ตัดคนออกอีกต่อไป
    // แต่ใช้เป็น "จำนวนขั้นต่ำที่ต้องคงไว้" เมื่อการ์ดใหญ่เกินลิมิตของ Teams เท่านั้น
    // (ไม่ต้องแก้พารามิเตอร์เดิมใน Flow — ค่าว่างหรือ 0 จะใช้ค่าเริ่มต้นด้านล่าง)
    const activeFloor = clampLimit(maxActiveUsers, 16, 1, 200);
    const idleFloor = clampLimit(maxIdleUsers, 8, 1, 200);
    const dayFloor = clampLimit(maxDayUsers, 12, 1, 200);
    const usersActive = activeAll.slice();
    const usersIdle = idleAll.slice();
    const dayUsers = daySorted.slice();

    const formulaErrorCount = countFormulaErrors(summary);
    if (formulaErrorCount > 0) {
        warnings.unshift(
            `พบค่า #REF!/#NAME? หรือ Formula Error ${formatInt(formulaErrorCount)} จุดใน PA_Summary; ตรวจ workbook links [1]/[2] ก่อนใช้ตัวเลข`
        );
    }

    const hasData = kpi.totalJob > 0 || zones.length > 0 || groups.length > 0 || allUsers.length > 0 || allDayUsers.length > 0;
    const teamsTotal = groups.reduce((sum, item) => sum + item.teams, 0);
    const quality = buildQuality(warnings, formulaErrorCount);
    const runAt = cleanText(runAtThai) || "Power Automate (UTC)";
    const reportDate = readReportDate(kpiTable, summary);

    const data: CardData = {
        showContent: hasData,
        showEmptyState: !hasData,
        // เก็บสถานะ/ข้อความคุณภาพข้อมูลไว้ตามเดิม (ไม่ทำลายโครงสร้าง) แต่ไม่ใช้เพื่อแสดงแถบแจ้งเตือนบนการ์ดอีกต่อไป
        showWarning: warnings.length > 0,
        meta: {
            title: "📊Performance NQM — Daily KPI📊",
            dataSet: "Optimize Hiring & MA (OPT)",
            reportDate,
            runAt,
            windowDays,
            slaTarget,
            zoneTargetPct,
            targetM,
            targetL,
            sourceLabel: "Excel Online (SharePoint) • PA_Summary",
            dashboardUrl: cleanText(dashboardUrl) || "https://www.office.com/launch/excel",
            sourceUrl: cleanText(sourceUrl) || "https://www.office.com/launch/excel"
        },
        kpi,
        counts: {
            rowsTotal: allUsers.length,
            usersActive: activeAll.length,
            usersIdle: idleAll.length,
            zonesTotal: zones.length,
            teamsTotal,
            dayUsersTotal: allDayUsers.length,
            activeShown: usersActive.length,
            idleShown: usersIdle.length,
            dayUsersShown: dayUsers.length
        },
        quality,
        zones,
        groups,
        usersActive,
        usersIdle,
        dayGroups,
        dayUsers,
        charts: {
            overview: buildOverviewChart(kpi),
            zones: zones.map((item, index) => ({
                x: barChartLabel(item.zone, item.completeText, item.pctCompleteText, 16),
                y: item.pctComplete,
                color: zoneChartColor(index)
            })),
            groups: groups.map((item) => ({
                x: barChartLabel(item.shortGroup, item.jobPerDayText + "/" + item.capacityText, item.pctCompleteText, 12),
                y: item.pctComplete,
                color: chartColorForPercent(item.pctComplete, slaTarget)
            })),
            users: usersActive.slice(0, USER_CHART_POINTS).map((item) => ({
                x: barChartLabel(item.user, item.jobPerDayText + "/" + item.targetText, item.pctCompleteText, 14),
                y: item.pctComplete,
                color: chartColorForPercent(item.pctComplete, slaTarget)
            })),
            dayTime: dayGroups.map((item) => ({
                title: item.title,
                remainingDay: item.remainingDay,
                dayOff: item.dayOff,
                workingDay: item.workingDay
            }))
        }
    };

    return buildAdaptiveCardJson(data, activeFloor, idleFloor, dayFloor);
}

function readTable(table: ExcelScript.Table): TableData {
    const body = table.getRangeBetweenHeaderAndTotal();
    return {
        name: table.getName(),
        headers: table.getHeaderRowRange().getTexts()[0].map((item) => cleanText(item)),
        values: body.getValues(),
        texts: body.getTexts(),
        dataStartRow: body.getRowIndex()
    };
}

function getTableData(tables: TableData[], name: string): TableData | null {
    const match = tables.find((table) => table.name === name);
    return match || null;
}

function columnIndex(table: TableData, header: string): number {
    const key = normalizeKey(header);
    return table.headers.findIndex((item) => normalizeKey(item) === key);
}

function cell(table: TableData | null, rowIndex: number, header: string, preferText: boolean): CellValue {
    if (!table || rowIndex < 0 || rowIndex >= table.values.length) return "";
    const col = columnIndex(table, header);
    if (col < 0) return "";
    return preferText ? table.texts[rowIndex][col] : table.values[rowIndex][col];
}

function buildKpi(table: TableData | null, warnings: string[]): KpiData {
    if (!table || table.values.length === 0) {
        warnings.push("tbl_KPI ไม่มีข้อมูล");
    }
    const totalJob = numberFrom(cell(table, 0, "TotalJob", false), warnings, "KPI.TotalJob");
    const completeJob = numberFrom(cell(table, 0, "CompleteJob", false), warnings, "KPI.CompleteJob");
    const inProgress = numberFrom(cell(table, 0, "InProgress", false), warnings, "KPI.InProgress");
    const pctRaw = numberFrom(cell(table, 0, "PctComplete", false), warnings, "KPI.PctComplete");
    const pctComplete = pctRaw > 0 ? pctRaw : percent(completeJob, totalJob);
    const newEntry14d = numberFrom(cell(table, 0, "NewEntry14d", false), warnings, "KPI.NewEntry14d");
    return {
        totalJob,
        totalJobText: formatInt(totalJob),
        completeJob,
        completeJobText: formatInt(completeJob),
        inProgress,
        inProgressText: formatInt(inProgress),
        pctComplete,
        pctCompleteText: formatPct(pctComplete),
        newEntry14d,
        newEntry14dText: formatInt(newEntry14d)
    };
}

function buildZones(table: TableData | null, targetPct: number, warnings: string[]): ZoneData[] {
    if (!table) return [];
    return table.values.map((row, index) => {
        const zone = cleanText(cell(table, index, "Zone", true));
        const total = numberFrom(cell(table, index, "Total", false), warnings, `Zone.${zone}.Total`);
        const complete = numberFrom(cell(table, index, "Complete", false), warnings, `Zone.${zone}.Complete`);
        const inProgress = numberFrom(cell(table, index, "InProgress", false), warnings, `Zone.${zone}.InProgress`);
        const pctRaw = numberFrom(cell(table, index, "PctComplete", false), warnings, `Zone.${zone}.PctComplete`);
        const pctComplete = pctRaw > 0 ? pctRaw : percent(complete, total);
        const state = stateForPercent(pctComplete, targetPct, 2);
        return {
            zone: zone || `Zone ${index + 1}`,
            total,
            totalText: formatInt(total),
            complete,
            completeText: formatInt(complete),
            inProgress,
            inProgressText: formatInt(inProgress),
            pctComplete,
            pctCompleteText: formatPct(pctComplete),
            icon: state.icon,
            color: state.color
        };
    }).filter((item) => item.zone !== "");
}

function buildGroups(table: TableData | null, slaTarget: number, warnings: string[]): GroupData[] {
    if (!table) return [];
    return table.values.map((row, index) => {
        const group = cleanText(cell(table, index, "Group", true));
        const teams = numberFrom(cell(table, index, "Teams", false), warnings, `Group.${group}.Teams`);
        const capacityPerDay = numberFrom(cell(table, index, "CapacityPerDay", false), warnings, `Group.${group}.CapacityPerDay`);
        const complete = numberFrom(cell(table, index, "Complete", false), warnings, `Group.${group}.Complete`);
        const jobPerDay = numberFrom(cell(table, index, "JobPerDay", false), warnings, `Group.${group}.JobPerDay`);
        const pctRaw = numberFrom(cell(table, index, "PctComplete", false), warnings, `Group.${group}.PctComplete`);
        const pctComplete = pctRaw > 0 ? pctRaw : percent(jobPerDay, capacityPerDay);
        const state = stateForPercent(pctComplete, slaTarget, 50);
        return {
            group: group || `Group ${index + 1}`,
            shortGroup: group.indexOf("(M)") >= 0 ? "M" : group.indexOf("(L)") >= 0 ? "L" : compactLabel(group, 12),
            teams,
            teamsText: formatInt(teams),
            capacityPerDay,
            capacityText: formatDecimal(capacityPerDay),
            complete,
            completeText: formatInt(complete),
            jobPerDay,
            jobPerDayText: formatDecimal(jobPerDay),
            pctComplete,
            pctCompleteText: formatPct(pctComplete),
            sla: pctComplete >= slaTarget ? "PASS" : "FAIL",
            icon: state.icon,
            color: state.color
        };
    }).filter((item) => item.group !== "");
}

function buildUsers(
    table: TableData | null,
    ytdValues: number[],
    targetM: number,
    targetL: number,
    slaTarget: number,
    warnings: string[]
): UserData[] {
    if (!table) return [];
    return table.values.map((row, index) => {
        const team = cleanText(cell(table, index, "Team", true));
        const rawUser = cleanText(cell(table, index, "User", true));
        const user = displayUser(rawUser, team, index);
        const groupRaw = cleanText(cell(table, index, "Group", true)).toUpperCase();
        const group = groupRaw.indexOf("L") >= 0 ? "L" : groupRaw.indexOf("M") >= 0 ? "M" : "-";
        const targetValue = numberFrom(cell(table, index, "TargetPerDay", false), warnings, `User.${user}.TargetPerDay`);
        const targetPerDay = targetValue > 0 ? targetValue : group === "M" ? targetM : group === "L" ? targetL : 0;
        const complete = numberFrom(cell(table, index, "Complete", false), warnings, `User.${user}.Complete`);
        const inProgress = numberFrom(cell(table, index, "InProgress", false), warnings, `User.${user}.InProgress`);
        const ytd = index < ytdValues.length ? ytdValues[index] : 0;
        const jobValue = numberFrom(cell(table, index, "JobPerDay", false), warnings, `User.${user}.JobPerDay`);
        const jobPerDay = jobValue > 0 ? jobValue : ytd > 0 ? round(complete / ytd, 2) : 0;
        const pctValue = numberFrom(cell(table, index, "PctComplete", false), warnings, `User.${user}.PctComplete`);
        const pctComplete = pctValue > 0 ? pctValue : percent(jobPerDay, targetPerDay);
        const state = stateForPercent(pctComplete, slaTarget, 50);
        return {
            user,
            team,
            group,
            targetPerDay,
            targetText: formatDecimal(targetPerDay),
            complete,
            completeText: formatInt(complete),
            inProgress,
            inProgressText: formatInt(inProgress),
            jobPerDay,
            jobPerDayText: formatDecimal(jobPerDay),
            pctComplete,
            pctCompleteText: formatPct(pctComplete),
            sla: pctComplete >= slaTarget ? "PASS" : "FAIL",
            icon: state.icon,
            color: state.color,
            ytd,
            ytdText: formatInt(ytd)
        };
    }).filter((item) => item.team !== "" || item.user !== "ไม่ระบุชื่อ");
}

function buildDayUsers(table: TableData | null, warnings: string[]): DayUserData[] {
    if (!table) return [];
    return table.values.map((row, index) => {
        const team = cleanText(cell(table, index, "Team", true));
        const rawUser = cleanText(cell(table, index, "User", true));
        const user = displayUser(rawUser, team, index);
        const groupRaw = cleanText(cell(table, index, "Group", true)).toUpperCase();
        const group = groupRaw.indexOf("L") >= 0 ? "L" : groupRaw.indexOf("M") >= 0 ? "M" : "-";
        const remainingDay = numberFrom(cell(table, index, "RemainingDay", false), warnings, `DayUser.${user}.RemainingDay`);
        const dayOff = numberFrom(cell(table, index, "DayOff", false), warnings, `DayUser.${user}.DayOff`);
        const workingDay = numberFrom(cell(table, index, "WorkingDay", false), warnings, `DayUser.${user}.WorkingDay`);
        return {
            user,
            team,
            group,
            remainingDay,
            remainingText: formatInt(remainingDay),
            dayOff,
            dayOffText: formatInt(dayOff),
            workingDay,
            workingText: formatInt(workingDay),
            icon: workingDay > 0 ? "🟢" : "⚪",
            color: workingDay > 0 ? "Good" : "Attention"
        };
    }).filter((item) => item.team !== "" || item.user !== "ไม่ระบุชื่อ");
}

function buildDayGroups(table: TableData | null, warnings: string[]): DayGroupData[] {
    if (!table) return [];
    return table.values.map((row, index) => {
        const groupRaw = cleanText(cell(table, index, "Group", true)).toUpperCase();
        const group = groupRaw.indexOf("L") >= 0 ? "L" : groupRaw.indexOf("M") >= 0 ? "M" : groupRaw || "-";
        const remainingDay = numberFrom(cell(table, index, "RemainingDay", false), warnings, `DayGroup.${group}.RemainingDay`);
        const dayOff = numberFrom(cell(table, index, "DayOff", false), warnings, `DayGroup.${group}.DayOff`);
        const workingDay = numberFrom(cell(table, index, "WorkingDay", false), warnings, `DayGroup.${group}.WorkingDay`);
        return {
            group,
            title: group === "M" ? "Optimize (M)" : group === "L" ? "Optimize (L)" : group,
            remainingDay,
            remainingText: formatInt(remainingDay),
            dayOff,
            dayOffText: formatInt(dayOff),
            workingDay,
            workingText: formatInt(workingDay)
        };
    }).filter((item) => item.group !== "-");
}

function readYtd(sheet: ExcelScript.Worksheet, table: TableData | null): number[] {
    if (!table || table.values.length === 0) return [];
    const headerRow = Math.max(0, table.dataStartRow - 1);
    const used = sheet.getUsedRange(true);
    if (!used) return [];
    const headerTexts = sheet.getRangeByIndexes(headerRow, 0, 1, used.getColumnCount()).getTexts()[0];
    const ytdColumn = headerTexts.findIndex((item) => normalizeKey(item) === "ytd");
    if (ytdColumn < 0) return [];
    return sheet
        .getRangeByIndexes(table.dataStartRow, ytdColumn, table.values.length, 1)
        .getValues()
        .map((row) => safeNumber(row[0]));
}

function readReportDate(table: TableData | null, sheet: ExcelScript.Worksheet): string {
    const fromTable = cleanText(cell(table, 0, "ReportDate", true));
    if (fromTable && !isFormulaError(fromTable)) return fromTable;
    const fallback = cleanText(sheet.getRange("B4").getText());
    return fallback && !isFormulaError(fallback) ? fallback : "ไม่ระบุวันที่";
}

function countFormulaErrors(sheet: ExcelScript.Worksheet): number {
    const used = sheet.getUsedRange(true);
    if (!used) return 0;
    let count = 0;
    used.getTexts().forEach((row) => row.forEach((value) => {
        if (isFormulaError(value)) count += 1;
    }));
    return count;
}

function buildOverviewChart(kpi: KpiData): DonutPoint[] {
    const accounted = kpi.completeJob + kpi.inProgress;
    const other = Math.max(0, kpi.totalJob - accounted);
    const chartTotal = accounted + other;
    const points: DonutPoint[] = [
        {
            legend: "✅ Completed • " + kpi.completeJobText + " (" + formatPct(percent(kpi.completeJob, chartTotal)) + ")",
            value: kpi.completeJob,
            color: "good"
        },
        {
            legend: "⏳ In progress • " + kpi.inProgressText + " (" + formatPct(percent(kpi.inProgress, chartTotal)) + ")",
            value: kpi.inProgress,
            color: "warning"
        }
    ];
    if (other > 0) {
        points.push({
            legend: "⚪ อื่น ๆ • " + formatInt(other) + " (" + formatPct(percent(other, chartTotal)) + ")",
            value: other,
            color: "neutral"
        });
    }
    return points;
}

function buildQuality(warnings: string[], formulaErrors: number): QualityData {
    const unique = warnings.filter((item, index, array) => array.indexOf(item) === index).slice(0, 8);
    if (formulaErrors > 0) {
        return {
            level: "Attention",
            title: "⚠️ พบสูตรหรือ Workbook Link ที่ยังไม่พร้อม",
            message: unique.join(" • "),
            formulaErrorCount: formulaErrors,
            warnings: unique
        };
    }
    if (unique.length > 0) {
        return {
            level: "Warning",
            title: "🟡 โปรดตรวจสอบคุณภาพข้อมูล",
            message: unique.join(" • "),
            formulaErrorCount: formulaErrors,
            warnings: unique
        };
    }
    return {
        level: "Good",
        title: "🟢 ข้อมูลพร้อมใช้งาน",
        message: "ตรวจพบตารางและค่าที่จำเป็นครบ",
        formulaErrorCount: 0,
        warnings: []
    };
}

function numberFrom(value: CellValue, warnings: string[], label: string): number {
    if (typeof value === "string" && isFormulaError(value)) {
        warnings.push(`${label} = ${value}`);
        return 0;
    }
    return safeNumber(value);
}

function displayUser(rawUser: string, team: string, index: number): string {
    if (rawUser && !isFormulaError(rawUser) && rawUser.toLowerCase() !== "xxx") return rawUser;
    const parts = team.split("|");
    const suffix = parts.length > 1 ? cleanText(parts[parts.length - 1]) : cleanText(team);
    if (suffix && suffix.toLowerCase() !== "xxx") return suffix;
    return suffix || `ไม่ระบุชื่อ ${index + 1}`;
}

function stateForPercent(value: number, goodAt: number, warningAt: number): { icon: string; color: string } {
    if (value >= goodAt) return { icon: "🟢", color: "Good" };
    if (value >= warningAt) return { icon: "🟡", color: "Warning" };
    return { icon: "🔴", color: "Attention" };
}

/**
* สีของแท่งกราฟ Chart.HorizontalBar ไล่ระดับตาม % Progress
*   🟢 good      = >= goodAt (ค่าเริ่มต้น 80% หรือค่า SLA จาก PA_Summary!B8)
*   🟡 warning   = 50% ถึงต่ำกว่า goodAt
*   🔴 attention = < 50%
*/
function chartColorForPercent(value: number, goodAt: number): string {
    const greenAt = goodAt > 0 ? goodAt : CHART_GOOD_AT;
    const yellowAt = Math.min(CHART_WARNING_AT, greenAt);
    if (value >= greenAt) return "good";
    if (value >= yellowAt) return "warning";
    return "attention";
}

/**
* สีแท่งกราฟ "Overview by Zone" — แยกสีตาม Zone เท่านั้น (ไม่ผูกกับ SLA / % Complete)
* หมุนสีตามลำดับ Zone ในตาราง tbl_Zone จึงได้สีคงที่และไม่ซ้ำกันสูงสุด 10 Zone
* หาก Teams เวอร์ชันเก่าไม่รองรับชุดสี categorical* ให้เปลี่ยนค่าใน ZONE_CHART_COLORS (ดูหมายเหตุท้ายไฟล์)
*/
function zoneChartColor(index: number): string {
    const palette = ZONE_CHART_COLORS;
    const position = index % palette.length;
    return palette[position < 0 ? position + palette.length : position];
}

function chartLegendText(goodAt: number): string {
    const greenAt = goodAt > 0 ? goodAt : CHART_GOOD_AT;
    const yellowAt = Math.min(CHART_WARNING_AT, greenAt);
    if (greenAt <= yellowAt) return "🟢 ≥ " + formatPct(greenAt) + " • 🔴 < " + formatPct(greenAt);
    return "🟢 ≥ " + formatPct(greenAt) + " • 🟡 " + formatPct(yellowAt).replace("%", "") + "–" + formatPct(greenAt - 1) + " • 🔴 < " + formatPct(yellowAt);
}

function normalizeKey(value: string): string {
    return cleanText(value).toLowerCase().replace(/[^a-z0-9ก-๙]/g, "");
}

function cleanText(value: CellValue): string {
    return value === null ? "" : String(value).replace(/\s+/g, " ").trim();
}

function isFormulaError(value: string): boolean {
    return /^#(ref!|name\?|value!|n\/a|div\/0!|num!|null!)/i.test(cleanText(value));
}

function safeNumber(value: CellValue): number {
    if (typeof value === "number") return Number.isFinite(value) ? value : 0;
    if (typeof value === "boolean") return value ? 1 : 0;
    const cleaned = cleanText(value).replace(/,/g, "").replace(/%$/, "");
    if (!cleaned || isFormulaError(cleaned)) return 0;
    const parsed = Number(cleaned);
    return Number.isFinite(parsed) ? parsed : 0;
}

function positiveNumber(value: CellValue, fallback: number): number {
    const parsed = safeNumber(value);
    return parsed > 0 ? parsed : fallback;
}

function percent(numerator: number, denominator: number): number {
    return denominator > 0 ? round((numerator / denominator) * 100, 1) : 0;
}

function round(value: number, digits: number): number {
    const factor = Math.pow(10, digits);
    return Math.round(value * factor) / factor;
}

function formatInt(value: number): string {
    return Math.round(value).toLocaleString("en-US");
}

function formatDecimal(value: number): string {
    return round(value, 2).toFixed(2).replace(/\.00$/, "").replace(/(\.\d)0$/, "$1");
}

function formatPct(value: number): string {
    return `${round(value, 1).toFixed(1).replace(/\.0$/, "")}%`;
}

function clampLimit(value: number, fallback: number, min: number, max: number): number {
    const parsed = Math.round(safeNumber(value));
    if (parsed < min) return fallback;
    return Math.min(max, parsed);
}

function compactLabel(value: string, maxLength: number): string {
    const text = cleanText(value);
    return text.length <= maxLength ? text : `${text.slice(0, maxLength - 1)}…`;
}

function barChartLabel(label: string, valueText: string, pctText: string, maxLabelLength: number): string {
    return compactLabel(label, maxLabelLength) + " • " + valueText + " (" + pctText + ")";
}


/* ==================== DIRECT ADAPTIVE CARD BUILDER ==================== */

/**
* สร้าง JSON ของการ์ดโดยพยายาม "แสดง User ครบทุกคน" ให้ได้มากที่สุด
* ลำดับความพยายาม
*   1) แถวการ์ดเต็มทุกคน (สวยที่สุด)
*   2) แถวการ์ดเต็มเท่าที่ขนาดการ์ดรับไหว (หาจำนวนสูงสุดด้วย binary search)
*      ส่วนคนที่เหลือแสดงเป็นรายการข้อความ → ยังครบทุกคนเหมือนเดิม
*   3) ถ้ายังใหญ่เกิน ค่อย ๆ ลดจำนวนคนทีละ ~10% โดยตัดกลุ่ม "มีผลงาน" ก่อน
*      ตามด้วย "ไม่มีผลงาน" และตัด Day Time ราย User เป็นลำดับสุดท้าย
*   4) ถ้ายังไม่พอดีจริง ๆ จึงส่งการ์ดแบบย่อ (buildCompactCard)
*/
function buildAdaptiveCardJson(data: CardData, activeFloor: number, idleFloor: number, dayFloor: number): string {
    const activeOriginal = data.usersActive.slice();
    const idleOriginal = data.usersIdle.slice();
    const dayOriginal = data.dayUsers.slice();
    const activeTotal = activeOriginal.length;
    const idleTotal = idleOriginal.length;
    const dayTotal = dayOriginal.length;
    const minActive = Math.min(activeFloor, activeTotal);
    const minIdle = Math.min(idleFloor, idleTotal);
    const minDay = Math.min(dayFloor, dayTotal);

    let json = renderCard(data, activeOriginal, idleOriginal, dayOriginal, activeTotal, idleTotal, dayTotal, activeTotal);
    if (fitsTeams(json)) return json;

    // หาจำนวน "แถวการ์ดเต็ม" ที่มากที่สุดที่ยังส่งเข้า Teams ได้ โดยยังแสดง User ครบทุกคน
    let best = "";
    let low = 0;
    let high = activeTotal - 1;
    while (low <= high) {
        const middle = Math.floor((low + high) / 2);
        json = renderCard(data, activeOriginal, idleOriginal, dayOriginal, activeTotal, idleTotal, dayTotal, middle);
        if (fitsTeams(json)) {
            best = json;
            low = middle + 1;
        } else {
            high = middle - 1;
        }
    }
    if (best !== "") return best;

    // ยังใหญ่เกินไปแม้ใช้รายการข้อความล้วน → เริ่มลดจำนวนคนทีละขั้น
    let activeCount = activeTotal;
    let idleCount = idleTotal;
    let dayCount = dayTotal;
    for (let step = 0; step < MAX_SHRINK_STEPS; step += 1) {
        if (activeCount > minActive) activeCount = shrinkCount(activeCount, minActive);
        else if (idleCount > minIdle) idleCount = shrinkCount(idleCount, minIdle);
        else if (dayCount > minDay) dayCount = shrinkCount(dayCount, minDay);
        else break;
        json = renderCard(data, activeOriginal, idleOriginal, dayOriginal, activeCount, idleCount, dayCount, 0);
        if (fitsTeams(json)) return json;
    }

    return JSON.stringify(buildCompactCard(data));
}

/** วาดการ์ดตามจำนวนแถวที่กำหนด พร้อมอัปเดตตัวเลข "แสดง x/y" และกราฟ Top User ให้ตรงกัน */
function renderCard(
    data: CardData,
    activeAll: UserData[],
    idleAll: UserData[],
    dayAll: DayUserData[],
    activeCount: number,
    idleCount: number,
    dayCount: number,
    fullRowCount: number
): string {
    data.usersActive = activeAll.slice(0, activeCount);
    data.usersIdle = idleAll.slice(0, idleCount);
    data.dayUsers = dayAll.slice(0, dayCount);
    data.counts.activeShown = data.usersActive.length;
    data.counts.idleShown = data.usersIdle.length;
    data.counts.dayUsersShown = data.dayUsers.length;
    data.charts.users = data.usersActive.slice(0, USER_CHART_POINTS).map((item) => ({
        x: barChartLabel(item.user, item.jobPerDayText + "/" + item.targetText, item.pctCompleteText, 14),
        y: item.pctComplete,
        color: chartColorForPercent(item.pctComplete, data.meta.slaTarget)
    }));
    return JSON.stringify(buildAdaptiveCard(data, fullRowCount));
}

function fitsTeams(json: string): boolean {
    return payloadByteLength(json) <= MAX_TEAMS_PAYLOAD_BYTES;
}

/** ลดจำนวนแถวลงราว 10% ต่อรอบ (อย่างน้อยรอบละ 2 แถว) แต่ไม่ต่ำกว่าจำนวนขั้นต่ำ */
function shrinkCount(current: number, minimum: number): number {
    const step = Math.max(2, Math.round(current * 0.1));
    return Math.max(minimum, current - step);
}

function buildAdaptiveCard(data: CardData, fullRowCount: number): object {
    const body: object[] = [];
    body.push({
        type: "Container",
        style: "emphasis",
        bleed: true,
        items: [{
            type: "ColumnSet",
            columns: [
                cardColumn("auto", [cardText("🛠️", { size: "ExtraLarge", spacing: "None" })]),
                cardColumn("stretch", [
                    cardText(data.meta.title, { size: "Large", weight: "Bolder", spacing: "None" }),
                    cardText(data.meta.dataSet + " • Data " + data.meta.reportDate , { size: "Small", isSubtle: true, spacing: "None" }),
                ])
            ]
        }]
    });

    // หมายเหตุ: เดิมมีแถบแจ้งเตือน Error (Formula #REF!/#NAME? ฯลฯ) แสดงตรงนี้เมื่อ data.showWarning เป็น true
    // ตัดออกตามคำขอ เพื่อเพิ่มพื้นที่ให้เนื้อหาการ์ดหลัก — data.quality / data.showWarning ยังคงคำนวณไว้ครบ
    // เผื่อกลับมาใช้งานในอนาคต ไม่กระทบการทำงานของฟังก์ชันอื่น

    if (data.showEmptyState) {
        body.push({
            type: "Container",
            verticalContentAlignment: "Center",
            minHeight: "180px",
            items: [
                cardText("🗂️ ไม่พบข้อมูลในรอบนี้", { size: "Large", weight: "Bolder", horizontalAlignment: "Center" }),
                cardText("ตรวจสอบว่า PA_Summary ถูกคำนวณและมีข้อมูลใน Table แล้ว", { size: "Small", isSubtle: true, horizontalAlignment: "Center" }),
                cardText("หากพบ #REF! หรือ #NAME? ให้แก้ Workbook Link [1]/[2] และบันทึกไฟล์ก่อนรัน Flow ใหม่", { size: "Small", color: "Attention", horizontalAlignment: "Center" })
            ]
        });
    }

    if (data.showContent) {
        appendKpi(body, data);
        appendZones(body, data);
        appendGroups(body, data);
        appendUsers(body, data, fullRowCount);
        appendDayTime(body, data);
    }

    return {
        $schema: "https://adaptivecards.io/schemas/adaptive-card.json",
        type: "AdaptiveCard",
        version: "1.5",
        fallbackText: "รายงาน Performance NQM — Daily KPI — กรุณาเปิดด้วย Microsoft Teams เวอร์ชันล่าสุด",
        msteams: { width: "Full" },
        body,
        actions: [
            {
                type: "Action.ToggleVisibility",
                title: "⬆️ Hide/Show User ไม่มีผลงาน (" + data.counts.idleShown + " คน)",
                targetElements: ["idleUsers"]
            },
            {
                type: "Action.ToggleVisibility",
                title: "⬆️ Hide/Show Day Time ราย User (" + data.counts.dayUsersShown + " คน)",
                targetElements: ["dayUsers"]
            }
        ]
    };
}

function appendKpi(body: object[], data: CardData): void {
    body.push({
        type: "Container",
        items: [
            cardText("⚙️KPI Overview", { weight: "Bolder", color: "Accent", size: "Medium" }),
            {
                type: "ColumnSet",
                targetWidth: "atLeast:standard",
                columns: [
                    metricColumn("📦 Total Job", data.kpi.totalJobText, "Default"),
                    metricColumn("✅ Completed", data.kpi.completeJobText, "Good"),
                    metricColumn("⏳ In progress", data.kpi.inProgressText, "Warning"),
                    metricColumn("📈 Progress", data.kpi.pctCompleteText, "Accent"),
                    metricColumn("🆕 New task", data.kpi.newEntry14dText, "Accent")
                ]
            },
            {
                type: "Container",
                targetWidth: "atMost:narrow",
                items: [
                    { type: "ColumnSet", columns: [metricColumn("📦 TotalJob", data.kpi.totalJobText, "Default"), metricColumn("✅ Completed", data.kpi.completeJobText, "Good")] },
                    { type: "ColumnSet", columns: [metricColumn("⏳ In progress", data.kpi.inProgressText, "Warning"), metricColumn("🆕 New task", data.kpi.newEntry14dText, "Accent")] },
                    { type: "ColumnSet", columns: [metricColumn("📈 Progress", data.kpi.pctCompleteText, "Accent"), metricColumn("👷 ทีมทั้งหมด", formatInt(data.counts.teamsTotal), "Default")] }
                ]
            },
	    cardText("👷 ทีมทั้งหมด " + formatInt(data.counts.teamsTotal) + " ทีม • 🎯 SLA ≥ " + data.meta.slaTarget + "% • [" + chartLegendText(data.meta.slaTarget) + "] • 🆕 New task : Last 14 days", { size: "Small", isSubtle: true, spacing: "Small" }),
        ]
    });
}

function appendZones(body: object[], data: CardData): void {
    const rows: object[] = [
        cardText("📍Overview by Zone ", { weight: "Bolder", color: "Accent", separator: true, spacing: "Medium"}),
        {
            type: "Chart.HorizontalBar",
            title: "% Complete ตามZone",
            xAxisTitle: "% Complete",
            targetWidth: "atLeast:standard",
            data: data.charts.zones,
            fallback: cardText("ดูรายละเอียดตามZoneด้านล่าง", { size: "Small", isSubtle: true })
        },
        {
            type: "ColumnSet",
            separator: true,
            spacing: "Small",
            columns: [
                cardColumn(38, [cardText("Zone", { size: "Small", weight: "Bolder", isSubtle: true })]),
                cardColumn(20, [cardText("Total Job", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })]),
                cardColumn(20, [cardText("Completed", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })]),
                cardColumn(22, [cardText("%", { size: "Small", weight: "Bolder", isSubtle: true, horizontalAlignment: "Right" })])
            ]
        }
    ];
    data.zones.forEach((item) => rows.push({
        type: "ColumnSet",
        spacing: "Small",
        columns: [
            cardColumn(38, [cardText(item.icon + " " + item.zone, { size: "Small", weight: "Bolder" })]),
            cardColumn(20, [cardValue(item.totalText, { size: "Small", horizontalAlignment: "Right" })]),
            cardColumn(20, [cardValue(item.completeText, { size: "Small", horizontalAlignment: "Right", color: "Good" })]),
            cardColumn(22, [cardValue(item.pctCompleteText, { size: "Small", horizontalAlignment: "Right", color: item.color, weight: "Bolder" })])
        ]
    }));
    body.push({ type: "Container", items: rows });
}

function appendGroups(body: object[], data: CardData): void {
    const rows: object[] = [
        cardText("👷 Performance Team (M/L) — SLA ≥ " + data.meta.slaTarget + "% ของ Capacity JobPerDay", { weight: "Bolder", color: "Accent", separator: true, spacing: "Medium" }),
        {
            type: "Chart.HorizontalBar",
            title: "% ต่อ Capacity รายกลุ่ม",
            xAxisTitle: "% Capacity",
            targetWidth: "atLeast:standard",
            data: data.charts.groups,
            fallback: cardText("ดูผลรายกลุ่มด้านล่าง", { size: "Small", isSubtle: true })
        }
    ];
    data.groups.forEach((item) => rows.push({
        type: "ColumnSet",
        separator: true,
        spacing: "Small",
        columns: [
            cardColumn(46, [
                cardText(item.icon + " " + item.group, { size: "Small", weight: "Bolder" }),
                cardText(item.teamsText + " ทีม • Complete " + item.completeText, { size: "Small", isSubtle: true, spacing: "None" })
            ]),
            cardColumn(28, [cardValue(item.jobPerDayText + " / " + item.capacityText, { size: "Small", weight: "Bolder", horizontalAlignment: "Right" })]),
            cardColumn(26, [cardValue(item.pctCompleteText, { size: "Small", weight: "Bolder", color: item.color, horizontalAlignment: "Right" })])
        ]
    }));
    body.push({ type: "Container", items: rows });
}

/**
* ราย User ที่มีผลงาน: แสดงเป็นแถวการ์ดเต็ม fullRowCount คนแรก
* ส่วนที่เหลือแสดงเป็นรายการข้อความ (ประหยัดขนาดราว 5 เท่า) จึงยังคงแสดงครบทุกคน
*/
function appendUsers(body: object[], data: CardData, fullRowCount: number): void {
    const rows: object[] = [
        cardText("👷 User — Completed JobPerDay เทียบ Target ของกลุ่ม", { weight: "Bolder", color: "Accent", separator: true, spacing: "Medium" }),
        cardText("👥 Show " + (data.counts.activeShown + data.counts.idleShown) + "/" + data.counts.rowsTotal + " User (✅ มีผลงาน " + data.counts.activeShown + "/" + data.counts.usersActive + " • 🚨 ยังไม่มีผลงาน " + data.counts.idleShown + "/" + data.counts.usersIdle + ")", { size: "Small", isSubtle: true, spacing: "None" }),
        {
            type: "Chart.HorizontalBar",
            title: "Top User ตาม % Target",
            xAxisTitle: "% Target",
            targetWidth: "atLeast:standard",
            data: data.charts.users,
            fallback: cardText("ดูผลงานราย User ด้านล่าง", { size: "Small", isSubtle: true })
        }
    ];
    const fullRows = Math.max(0, Math.min(fullRowCount, data.usersActive.length));
    data.usersActive.slice(0, fullRows).forEach((item) => rows.push({
        type: "ColumnSet",
        separator: true,
        spacing: "Small",
        columns: [
            cardColumn(48, [
                cardText(item.icon + " " + item.user, { size: "Small", weight: "Bolder" }),
                cardText("(" + item.group + ") ✓" + item.completeText + " ⧗" + item.inProgressText + " • Working " + item.ytdText + " วัน", { size: "Small", isSubtle: true, spacing: "None" })
            ]),
            cardColumn(27, [cardValue(item.jobPerDayText + " / " + item.targetText, { size: "Small", weight: "Bolder", horizontalAlignment: "Right" })]),
            cardColumn(25, [cardValue(item.pctCompleteText, { size: "Small", weight: "Bolder", color: item.color, horizontalAlignment: "Right" })])
        ]
    }));
    const activeLines = data.usersActive.slice(fullRows).map((item) => item.icon + " " + item.user + " (" + item.group + ") — " + item.jobPerDayText + "/" + item.targetText + " = " + item.pctCompleteText + " • ✓" + item.completeText + " ⧗" + item.inProgressText);
    if (activeLines.length > 0) rows.push(cardText(activeLines.join("\n\n"), { size: "Small", separator: true, spacing: "Small" }));
    const idleItems: object[] = [cardText("⚪ ยังไม่มีผลงาน — แสดง " + data.counts.idleShown + "/" + data.counts.usersIdle + " คน", { size: "Small", weight: "Bolder", color: "Attention" })];
    const idleLines = data.usersIdle.map((item) => "• " + item.user + " (" + item.group + ") — target " + item.targetText + "/วัน");
    if (idleLines.length > 0) idleItems.push(cardText(idleLines.join("\n\n"), { size: "Small", color: "Attention", spacing: "None" }));
    // ซ่อนไว้เป็นค่าเริ่มต้น → กดปุ่ม "⚪ ซ่อน/แสดง User ไม่มีผลงาน" ด้านล่างการ์ดเพื่อเปิดดู
    rows.push({ type: "Container", id: "idleUsers", isVisible: false, separator: true, items: idleItems });
    body.push({ type: "Container", items: rows });
}

function appendDayTime(body: object[], data: CardData): void {
    const chartData: object[] = data.dayGroups.map((item) => {
        const totalDay = item.remainingDay + item.dayOff + item.workingDay;
        return {
            title: item.title,
            data: [
                {
                    legend: "Remaining • " + item.remainingText + " (" + formatPct(percent(item.remainingDay, totalDay)) + ")",
                    value: item.remainingDay,
                    color: "neutral"
                },
                {
                    legend: "Day Off • " + item.dayOffText + " (" + formatPct(percent(item.dayOff, totalDay)) + ")",
                    value: item.dayOff,
                    color: "warning"
                },
                {
                    legend: "Working • " + item.workingText + " (" + formatPct(percent(item.workingDay, totalDay)) + ")",
                    value: item.workingDay,
                    color: "good"
                }
            ]
        };
    });
    const rows: object[] = [
        cardText("👷 Team Day Time (OPT)", { weight: "Bolder", color: "Accent", separator: true, spacing: "Medium" }),
        {
            type: "Chart.HorizontalBar.Stacked",
            title: "Day Time รวมตามกลุ่ม (M/L)",
            targetWidth: "atLeast:standard",
            data: chartData,
            fallback: cardText("ดูยอดรวม Day Time ด้านล่าง", { size: "Small", isSubtle: true })
        }
    ];
    data.dayGroups.forEach((item) => rows.push({
        type: "ColumnSet",
        separator: true,
        spacing: "Small",
        columns: [
            cardColumn(34, [cardText((item.group === "M" ? "🅼 " : "🅻 ") + item.title, { size: "Small", weight: "Bolder" })]),
            cardColumn(22, [cardValue("R " + item.remainingText, { size: "Small", color: "Accent", horizontalAlignment: "Right" })]),
            cardColumn(22, [cardValue("Off " + item.dayOffText, { size: "Small", color: "Warning", horizontalAlignment: "Right" })]),
            cardColumn(22, [cardValue("Work " + item.workingText, { size: "Small", color: "Good", weight: "Bolder", horizontalAlignment: "Right" })])
        ]
    }));
    const dayItems: object[] = [cardText("👥 ราย User — Remaining / Day Off / Working (แสดง " + data.counts.dayUsersShown + "/" + data.counts.dayUsersTotal + " คน)", { size: "Small", weight: "Bolder" })];
    const dayLines = data.dayUsers.map((item) => item.icon + " " + item.user + " (" + item.group + ") — " + item.remainingText + " / " + item.dayOffText + " / " + item.workingText);
    if (dayLines.length > 0) dayItems.push(cardText(dayLines.join("\n\n"), { size: "Small", spacing: "None" }));
    // ซ่อนไว้เป็นค่าเริ่มต้น → กดปุ่ม "📅 ซ่อน/แสดง Day Time ราย User" ด้านล่างการ์ดเพื่อเปิดดู
    rows.push({ type: "Container", id: "dayUsers", isVisible: false, separator: true, items: dayItems });
    body.push({ type: "Container", items: rows });
}

function buildCompactCard(data: CardData): object {
    return {
        $schema: "https://adaptivecards.io/schemas/adaptive-card.json",
        type: "AdaptiveCard",
        version: "1.5",
        msteams: { width: "Full" },
        body: [
            cardText(data.meta.title, { size: "Large", weight: "Bolder", color: "Accent" }),
            cardText("Report" + data.meta.reportDate , { size: "Small", isSubtle: true }),
            cardText("① งานทั้งหมด " + data.kpi.totalJobText + " | ✅ " + data.kpi.completeJobText + " | ⏳ " + data.kpi.inProgressText + " | " + data.kpi.pctCompleteText, { weight: "Bolder" }),
            cardText("③ M/L: " + data.groups.map((item) => item.shortGroup + " " + item.jobPerDayText + "/" + item.capacityText + " (" + item.pctCompleteText + ")").join(" • "), { size: "Small" }),
            cardText("⚠️ Card ถูกย่ออัตโนมัติเพื่อให้ส่งเข้า Teams ได้ กรุณาเปิด Dashboard เพื่อดูรายละเอียดเต็ม", { size: "Small", color: "Warning" })
        ],
        actions: [
            { type: "Action.OpenUrl", title: "📊 Dashboard", url: data.meta.dashboardUrl },
            { type: "Action.OpenUrl", title: "📁 ไฟล์ต้นทาง", url: data.meta.sourceUrl }
        ]
    };
}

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

/**
* Teams รับ Adaptive Card ได้ประมาณ 28 KB ต่อข้อความ
* Power Automate ส่งการ์ดเป็น JSON string ซ้อนอีกชั้น ทำให้ทุก " และ \\ ถูก escape เพิ่ม 1 byte
* จึงต้องคิดขนาดหลัง escape และเผื่อ envelope ของ connector ไว้ด้วย มิฉะนั้นจะเจอ RequestEntityTooLarge
*/
const MAX_TEAMS_PAYLOAD_BYTES = 26500;

/** เกณฑ์สีของแท่งกราฟ Group / User: 🟢 ≥ 80% • 🟡 50–79% • 🔴 < 50% (80% จะถูกแทนด้วยค่า SLA จาก PA_Summary!B8 ถ้ามี) */
const CHART_GOOD_AT = 80;
const CHART_WARNING_AT = 50;

/** ชุดสีของกราฟ Overview by Zone — 1 Zone = 1 สี ไม่อ้างอิง SLA */
const ZONE_CHART_COLORS = [
    "categoricalBlue",
    "categoricalGreen",
    "categoricalPurple",
    "categoricalMarigold",
    "categoricalTeal",
    "categoricalRed",
    "categoricalLightBlue",
    "categoricalLime",
    "categoricalLavender",
    "categoricalGray"
];

/** สำรอง: หาก Teams ไม่แสดงสีชุด categorical* ให้เปลี่ยนค่าใน ZONE_CHART_COLORS เป็น
*  ["accent", "good", "warning", "attention", "neutral"] ซึ่งยังแยกสีตาม Zone เหมือนกัน */

/** กราฟ Top User แสดงสูงสุดกี่แท่ง (รายชื่อด้านล่างยังแสดงครบตามจำนวนที่ตั้งไว้) */
const USER_CHART_POINTS = 10;

/** จำนวนรอบสูงสุดที่ยอมให้ลดจำนวนแถวลง เพื่อไม่ให้สคริปต์ทำงานนานเกินไป */
const MAX_SHRINK_STEPS = 60;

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
