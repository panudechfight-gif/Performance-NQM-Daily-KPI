/**
 * Mock ของ ExcelScript.Workbook สำหรับรัน Build_NQM_DailyKPI_Card.ts บนเครื่อง
 * ใช้ตรวจผลลัพธ์ / สร้างไฟล์ตัวอย่างการ์ด ก่อนเอาสคริปต์ไปวางใน Excel Online
 */

export const ClearApplyTo = {
    all: "All",
    contents: "Contents",
    formats: "Formats",
    hyperlinks: "Hyperlinks",
    removeHyperlinks: "RemoveHyperlinks"
};

class MockRange {
    constructor(sheet, startRow, startCol, rowCount, colCount) {
        this.sheet = sheet;
        this.startRow = startRow;
        this.startCol = startCol;
        this.rowCount = rowCount;
        this.colCount = colCount;
    }
    getRowIndex() { return this.startRow; }
    getColumnIndex() { return this.startCol; }
    getRowCount() { return this.rowCount; }
    getColumnCount() { return this.colCount; }
    getFormat() { return { getFont: () => ({ setBold() {} }) }; }
    getValues() {
        const out = [];
        for (let r = 0; r < this.rowCount; r += 1) {
            const row = [];
            for (let c = 0; c < this.colCount; c += 1) {
                row.push(this.sheet.read(this.startRow + r, this.startCol + c));
            }
            out.push(row);
        }
        return out;
    }
    setValues(values) {
        for (let r = 0; r < values.length; r += 1) {
            for (let c = 0; c < values[r].length; c += 1) {
                this.sheet.write(this.startRow + r, this.startCol + c, values[r][c]);
            }
        }
    }
    clear() {
        for (let r = 0; r < this.rowCount; r += 1) {
            for (let c = 0; c < this.colCount; c += 1) {
                this.sheet.write(this.startRow + r, this.startCol + c, "");
            }
        }
    }
}

class MockWorksheet {
    constructor(name, grid) {
        this.name = name;
        this.grid = grid || [];
    }
    getName() { return this.name; }
    read(row, col) {
        const line = this.grid[row];
        if (!line) return "";
        const value = line[col];
        return value === undefined || value === null ? "" : value;
    }
    write(row, col, value) {
        while (this.grid.length <= row) this.grid.push([]);
        const line = this.grid[row];
        while (line.length <= col) line.push("");
        line[col] = value;
    }
    getUsedRange() {
        let lastRow = -1;
        let lastCol = -1;
        for (let r = 0; r < this.grid.length; r += 1) {
            const line = this.grid[r] || [];
            for (let c = 0; c < line.length; c += 1) {
                if (line[c] !== "" && line[c] !== null && line[c] !== undefined) {
                    if (r > lastRow) lastRow = r;
                    if (c > lastCol) lastCol = c;
                }
            }
        }
        if (lastRow < 0) return undefined;
        return new MockRange(this, 0, 0, lastRow + 1, lastCol + 1);
    }
    getRangeByIndexes(startRow, startCol, rowCount, colCount) {
        return new MockRange(this, startRow, startCol, rowCount, colCount);
    }
    getRange(address) {
        const match = String(address).match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/);
        if (!match) throw new Error("mock: ไม่รองรับ address " + address);
        const col = (letters) => {
            let n = 0;
            for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
            return n - 1;
        };
        const c1 = col(match[1]);
        const r1 = Number(match[2]) - 1;
        const c2 = match[3] ? col(match[3]) : c1;
        const r2 = match[4] ? Number(match[4]) - 1 : r1;
        return new MockRange(this, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
    }
}

export class MockWorkbook {
    constructor(sheets) {
        this.sheets = sheets.map((sheet) => new MockWorksheet(sheet.name, sheet.grid));
    }
    getWorksheet(name) { return this.sheets.find((sheet) => sheet.name === name); }
    getWorksheets() { return this.sheets.slice(); }
    addWorksheet(name) {
        const sheet = new MockWorksheet(name || "Sheet" + (this.sheets.length + 1), []);
        this.sheets.push(sheet);
        return sheet;
    }
    dump(name) {
        const sheet = this.getWorksheet(name);
        return sheet ? sheet.grid : null;
    }
}
