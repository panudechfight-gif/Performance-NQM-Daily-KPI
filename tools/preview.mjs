/**
 * สร้างไฟล์ตัวอย่าง Adaptive Card จากข้อมูลจริง เพื่อเอาไปวางดูที่ adaptivecards.io/designer
 *
 *   node tools/preview.mjs <path/to/Performance_NQM_Daily_KPI.xlsx>
 *
 * ขั้นตอน: compile Build_NQM_DailyKPI_Card.ts -> รันบน mock ExcelScript -> เขียนไฟล์ลง sample/
 * รอบเช้าเขียน KPI_Baseline แล้วรอบค่ำอ่าน baseline นั้นต่อ จึงเห็นค่าที่ปิดได้จริงระหว่างวัน
 */
import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync, mkdirSync, rmSync } from "node:fs";
import { dirname, resolve, join } from "node:path";
import { fileURLToPath } from "node:url";
import { MockWorkbook, ClearApplyTo } from "./mock-excelscript.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, "..");
const source = process.argv[2];
if (!source) {
    console.error("ใช้: node tools/preview.mjs <ไฟล์ .xlsx>");
    process.exit(1);
}

/* ---------- 1) แปลง xlsx เป็นตาราง 2 มิติ ---------- */
const rowsJsonPath = join(here, ".rows.json");
execFileSync("python3", [join(here, "xlsx_to_json.py"), source, rowsJsonPath], { stdio: "inherit" });
const grid = JSON.parse(readFileSync(rowsJsonPath, "utf8"));
rmSync(rowsJsonPath, { force: true });

/* ---------- 2) compile TypeScript แล้วโหลด main() ---------- */
const outDir = join(here, ".build");
execFileSync("npx", [
    "tsc", join(root, "Build_NQM_DailyKPI_Card.ts"), join(here, "excelscript.d.ts"),
    "--target", "es2018", "--lib", "es2018", "--strict", "false", "--outDir", outDir
], { stdio: "inherit", cwd: root });

const compiled = readFileSync(join(outDir, "Build_NQM_DailyKPI_Card.js"), "utf8");
rmSync(outDir, { recursive: true, force: true });
const loadMain = new Function("ExcelScript", compiled + "\nreturn main;");
const main = loadMain({ ClearApplyTo });

/* ---------- 3) รันรอบเช้าและรอบค่ำบน workbook จำลอง ---------- */
const workbook = new MockWorkbook([{ name: "Sheet1", grid }]);
const dashboardUrl = "https://www.office.com/launch/excel";
const sourceUrl = "https://www.office.com/launch/excel";

const morning = main(workbook, "morning", "08/09/2026 08:00", dashboardUrl, sourceUrl, 4, 2, 5);

// จำลองความคืบหน้าระหว่างวัน: ย้ายงาน In Progress บางส่วนของแต่ละ user เป็น Completed
simulateProgress(grid, { Nqmoptleinlpxwarut: 5, NqmoptubnacrxSutthisak: 4, Nqmoptsskystxnaruenart: 2,
    NqmoptksnxNathapong: 3, Nqmoptsnkxkritsada: 6, Nqmoptnmaxtianchai: 3, NqmoptsnkxChettha: 1,
    Nqmoptleinlpxtaweesak: 2, NqmoptsskystxWarawut: 2, NqmoptnmacpmxKittisak: 1 });

const evening = main(workbook, "evening", "08/09/2026 18:30", dashboardUrl, sourceUrl, 4, 2, 5);

/* ---------- 4) เขียนไฟล์ตัวอย่าง ---------- */
mkdirSync(join(root, "sample"), { recursive: true });
report("morning", morning, "sample/card-morning.json");
report("evening", evening, "sample/card-evening.json");

function report(label, json, target) {
    const bytes = payloadBytes(json);
    writeFileSync(join(root, target), JSON.stringify(JSON.parse(json), null, 2) + "\n", "utf8");
    const flag = bytes <= 26500 ? "OK" : "เกินลิมิต";
    console.log(`${label.padEnd(8)} payload ${String(bytes).padStart(6)} bytes  ${flag}  -> ${target}`);
}

function payloadBytes(value) {
    let escaped = 0;
    for (const ch of value) if (ch === '"' || ch === "\\") escaped += 1;
    return Buffer.byteLength(value, "utf8") + escaped;
}

/** เปลี่ยน STATUS Update ของงานคงค้างเป็น Completed ตามจำนวนที่กำหนดต่อ user */
function simulateProgress(sheet, plan) {
    const budget = Object.assign({}, plan);
    for (let index = 1; index < sheet.length; index += 1) {
        const row = sheet[index];
        if (!row) continue;
        const status = String(row[1] || "").trim().toLowerCase();
        const user = String(row[4] || "");
        if (status !== "in progress") continue;
        const name = user.includes("|") ? user.split("|").pop().trim() : user;
        if (budget[name] > 0) {
            row[1] = "Completed";
            budget[name] -= 1;
        }
    }
}
