/**
 * ประกาศ type ของ ExcelScript เท่าที่สคริปต์นี้ใช้
 * ไฟล์นี้มีไว้เพื่อ typecheck / รัน preview บนเครื่องเท่านั้น
 * ตอนวางสคริปต์ลง Excel Online > Automate ไม่ต้องใช้ไฟล์นี้
 */
declare namespace ExcelScript {
    enum ClearApplyTo {
        all = "All",
        contents = "Contents",
        formats = "Formats",
        hyperlinks = "Hyperlinks",
        removeHyperlinks = "RemoveHyperlinks"
    }

    interface Font {
        setBold(bold: boolean): void;
    }

    interface RangeFormat {
        getFont(): Font;
    }

    interface Range {
        getValues(): (string | number | boolean)[][];
        setValues(values: (string | number | boolean)[][]): void;
        getRowCount(): number;
        getColumnCount(): number;
        getRowIndex(): number;
        getColumnIndex(): number;
        getFormat(): RangeFormat;
        clear(applyTo?: ClearApplyTo): void;
    }

    interface Worksheet {
        getName(): string;
        getUsedRange(): Range | undefined;
        getRange(address: string): Range;
        getRangeByIndexes(startRow: number, startColumn: number, rowCount: number, columnCount: number): Range;
    }

    interface Workbook {
        getWorksheet(name: string): Worksheet | undefined;
        getWorksheets(): Worksheet[];
        addWorksheet(name?: string): Worksheet;
    }
}
