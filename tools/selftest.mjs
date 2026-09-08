/**
 * ชุดทดสอบสคริปต์ด้วยข้อมูลจำลอง ครอบคลุมเคสที่เจอจริงหน้างาน
 *
 *   node tools/selftest.mjs
 */
import { execFileSync } from "node:child_process";
import { readFileSync, rmSync } from "node:fs";
import { dirname, resolve, join } from "node:path";
import { fileURLToPath } from "node:url";
import { MockWorkbook, ClearApplyTo } from "./mock-excelscript.mjs";

const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, "..");
const outDir = join(here, ".build-test");

execFileSync("npx", [
    "tsc", join(root, "Build_NQM_DailyKPI_Card.ts"), join(here, "excelscript.d.ts"),
    "--target", "es2018", "--lib", "es2018", "--strict", "false", "--outDir", outDir
], { stdio: "inherit", cwd: root });
const compiled = readFileSync(join(outDir, "Build_NQM_DailyKPI_Card.js"), "utf8");
rmSync(outDir, { recursive: true, force: true });
const main = new Function("ExcelScript", compiled + "\nreturn main;")({ ClearApplyTo });

const HEADER = ["PROVINCE", "STATUS Update", "Job ID", "Priority", "Assign_to_user"];
const M1 = "Optimize (M) | NqmA";
const L1 = "Optimize (L) | NqmB";

let failed = 0;
function check(name, condition, detail) {
    const mark = condition ? "PASS" : "FAIL";
    if (!condition) failed += 1;
    console.log(`  [${mark}] ${name}${condition ? "" : "  <- " + detail}`);
}
function texts(json) {
    const out = [];
    (function walk(node) {
        if (Array.isArray(node)) node.forEach(walk);
        else if (node && typeof node === "object") {
            if (node.type === "TextBlock") out.push(node.text);
            Object.values(node).forEach(walk);
        }
    })(JSON.parse(json));
    return out.join("\n");
}

/* ---------- 1) รอบเช้าเริ่มที่ 0/target และเขียน baseline ---------- */
console.log("1) รอบเช้า: ทุกทีมเริ่มที่ 0/target");
{
    const grid = [HEADER,
        ["เลย", "Completed", "J1", 1, M1],
        ["เลย", "In Progress", "J2", 2, M1],
        ["เลย", "In progress", "J3", "WR CUT", L1]
    ];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    const card = texts(main(wb, "morning", "08/09/2026 08:00", "", "", 4, 2, 5));
    check("แสดง 0/4 สำหรับทีม M", card.includes("**0/4**"), card.slice(0, 200));
    check("แสดง 0/2 สำหรับทีม L", card.includes("**0/2**"), "");
    check("ยังไม่ตัดสินผ่าน/ไม่ผ่าน", card.includes("รอผลรอบค่ำ"), "");
    const baseline = wb.dump("KPI_Baseline");
    check("เขียนชีต KPI_Baseline", Array.isArray(baseline) && baseline.length >= 5, String(baseline));
    check("baseline เก็บ Job ID ที่ Completed", JSON.stringify(baseline).includes("J1"), JSON.stringify(baseline));
    check("ไม่เขียน KPI_History ในรอบเช้า", wb.dump("KPI_History") === null, "");
}

/* ---------- 2) รอบค่ำ: นับเฉพาะงานที่ปิดเพิ่มจาก baseline ---------- */
console.log("2) รอบค่ำ: job/day = Completed ใหม่เทียบ baseline");
{
    const grid = [HEADER,
        ["เลย", "Completed", "J1", 1, M1],
        ["เลย", "In Progress", "J2", 2, M1],
        ["เลย", "In Progress", "J3", 3, M1],
        ["เลย", "In progress", "J4", 1, L1],
        ["เลย", "In Progress", "J5", 2, L1]
    ];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    main(wb, "morning", "08/09/2026 08:00", "", "", 4, 2, 5);

    // ระหว่างวัน: M ปิดเพิ่ม 2 (ยังไม่ถึงเป้า 4), L ปิดเพิ่ม 2 (ถึงเป้า)
    grid[2][1] = "Completed";
    grid[3][1] = "Completed";
    grid[4][1] = "Completed";
    grid[5][1] = "Completed";

    const card = texts(main(wb, "evening", "08/09/2026 18:30", "", "", 4, 2, 5));
    check("M ได้ 2/4 และยังไม่ผ่าน", card.includes("**2/4**") && card.includes("ขาดอีก 2"), card.slice(0, 400));
    check("L ได้ 2/2 และผ่านพอดี", card.includes("**2/2**") && card.includes("ถึงเป้าพอดี"), "");
    check("ไม่นับ J1 ที่ Completed ตั้งแต่เช้า", !card.includes("J1 —"), "");
    check("แสดง Job ที่ปิดวันนี้", card.includes("J2") && card.includes("J4"), "");
    check("เขียน KPI_History", JSON.stringify(wb.dump("KPI_History") || []).includes("MISS"), "");
}

/* ---------- 3) รอบค่ำที่ยังไม่มี baseline ---------- */
console.log("3) รอบค่ำที่ยังไม่เคยรันรอบเช้า");
{
    const grid = [HEADER, ["เลย", "Completed", "J1", 1, M1]];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    const card = texts(main(wb, "evening", "08/09/2026 18:30", "", "", 4, 2, 5));
    check("เตือนว่ายังไม่มี baseline", card.includes("ยังไม่มี baseline"), card.slice(0, 300));
    check("ไม่แสดงตัวเลขมั่ว (0/4)", card.includes("**0/4**"), "");
}

/* ---------- 4) baseline ข้ามวัน ---------- */
console.log("4) baseline เป็นของวันก่อนหน้า");
{
    const grid = [HEADER, ["เลย", "In Progress", "J1", 1, M1]];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    main(wb, "morning", "07/09/2026 08:00", "", "", 4, 2, 5);
    grid[1][1] = "Completed";
    const card = texts(main(wb, "evening", "08/09/2026 18:30", "", "", 4, 2, 5));
    check("เตือนว่า baseline คนละวัน", card.includes("07/09/2026"), card.slice(0, 400));
}

/* ---------- 5) เลือกรอบอัตโนมัติจากเวลา ---------- */
console.log("5) เลือกรอบอัตโนมัติเมื่อไม่ได้ส่ง session");
{
    const grid = [HEADER, ["เลย", "Completed", "J1", 1, M1]];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    check("09:00 = รอบเช้า", texts(main(wb, "", "08/09/2026 09:00", "", "", 4, 2, 5)).includes("รอบเช้า"), "");
    check("19:00 = รอบค่ำ", texts(main(wb, "", "08/09/2026 19:00", "", "", 4, 2, 5)).includes("รอบค่ำ"), "");
}

/* ---------- 6) ข้อมูลผิดรูป ---------- */
console.log("6) ข้อมูลไม่สมบูรณ์");
{
    const grid = [HEADER,
        ["", "Completed", "J1", "", M1],
        ["#N/A", "In Progress", "J2", "", M1],
        ["เลย", "", "J3", "", M1],
        ["เลย", "Completed", "J1", "", M1],
        ["เลย", "In Progress", "J9", 2, ""],
        ["เลย", "In Progress", "J8", 2, "#N/A"]
    ];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    const card = texts(main(wb, "morning", "08/09/2026 08:00", "", "", 4, 2, 5));
    check("จัดจังหวัดว่าง/#N/A เข้ากลุ่มเดียว", card.includes("ไม่ระบุจังหวัด"), "");
    check("แจ้ง Job ID ซ้ำ", card.includes("Job ID ซ้ำ"), card.slice(-500));
    check("แจ้งสถานะนอกเหนือ Completed/In Progress", card.includes("STATUS Update ไม่ใช่"), "");
    check("ข้ามแถวที่ไม่มีผู้รับผิดชอบ", card.includes("ไม่ระบุผู้รับผิดชอบ 2 แถว"), "");
}

/* ---------- 6b) user ที่เพิ่งมีชื่อหลัง baseline ---------- */
console.log("6b) user ใหม่ที่ยังไม่มีใน baseline");
{
    const grid = [HEADER, ["เลย", "Completed", "J1", 1, M1]];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    main(wb, "morning", "08/09/2026 08:00", "", "", 4, 2, 5);

    // ระหว่างวันมี user ใหม่โผล่มาพร้อมงานเก่าที่ Completed อยู่แล้ว 9 job
    for (let i = 0; i < 9; i += 1) grid.push(["เลย", "Completed", "K" + i, 1, L1]);

    const card = texts(main(wb, "evening", "08/09/2026 18:30", "", "", 4, 2, 5));
    check("ไม่นับงานเก่าเป็นผลงานวันนี้", !card.includes("**9/2**"), card.slice(0, 500));
    check("รายงาน user ใหม่ที่ 0/2", card.includes("**0/2**"), "");
    check("เตือนว่าเพิ่งมีชื่อหลัง baseline", card.includes("เพิ่งมีชื่อหลัง baseline"), "");
}

/* ---------- 7) ไม่พบชีตข้อมูล ---------- */
console.log("7) ไม่พบชีตข้อมูล");
{
    const wb = new MockWorkbook([{ name: "Sheet1", grid: [["a", "b"], [1, 2]] }]);
    const card = texts(main(wb, "morning", "08/09/2026 08:00", "", "", 4, 2, 5));
    check("คืนการ์ดแจ้งเตือนแทนการ throw", card.includes("ไม่พบชีตข้อมูล"), card.slice(0, 200));
}

/* ---------- 8) หัวตารางไม่ได้อยู่แถวแรก ---------- */
console.log("8) หัวตารางอยู่แถวที่ 3");
{
    const grid = [["รายงาน NQM"], [], HEADER, ["เลย", "Completed", "J1", 1, M1]];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    const card = texts(main(wb, "morning", "08/09/2026 08:00", "", "", 4, 2, 5));
    check("หาหัวตารางเจอ", card.includes("Check list ราย User"), card.slice(0, 200));
}

/* ---------- 9) เป้าหมายที่ส่งมาจาก Flow ---------- */
console.log("9) เป้าหมายกำหนดเองจาก Flow");
{
    const grid = [HEADER, ["เลย", "In Progress", "J1", 1, M1], ["เลย", "In Progress", "J2", 1, L1]];
    const wb = new MockWorkbook([{ name: "Sheet1", grid }]);
    const card = texts(main(wb, "morning", "08/09/2026 08:00", "", "", 6, 3, 5));
    check("ใช้เป้า M=6 L=3", card.includes("**0/6**") && card.includes("**0/3**"), card.slice(0, 300));
    const fallback = texts(main(wb, "morning", "08/09/2026 08:00", "", "", 0, 0, 0));
    check("ค่า 0 ใช้ค่าเริ่มต้น 4/2", fallback.includes("**0/4**") && fallback.includes("**0/2**"), "");
}

console.log(failed === 0 ? "\nผ่านทั้งหมด" : `\nไม่ผ่าน ${failed} ข้อ`);
process.exit(failed === 0 ? 0 : 1);
