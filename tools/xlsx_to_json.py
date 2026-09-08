"""แปลงชีตแรกของไฟล์ .xlsx เป็น JSON ตาราง 2 มิติ ให้ tools/preview.mjs เอาไปป้อน mock workbook

    python3 tools/xlsx_to_json.py <input.xlsx> <output.json>

ต้องมี openpyxl:  pip install openpyxl
"""
import json
import sys

import openpyxl


def main() -> int:
    if len(sys.argv) < 3:
        print("ใช้: python3 tools/xlsx_to_json.py <input.xlsx> <output.json>", file=sys.stderr)
        return 1

    source, target = sys.argv[1], sys.argv[2]
    workbook = openpyxl.load_workbook(source, data_only=True, read_only=True)
    sheet = workbook[workbook.sheetnames[0]]

    grid = []
    for row in sheet.iter_rows(values_only=True):
        line = []
        for cell in row:
            if cell is None:
                line.append("")
            elif isinstance(cell, (int, float, bool, str)):
                line.append(cell)
            else:
                line.append(str(cell))
        grid.append(line)

    with open(target, "w", encoding="utf-8") as handle:
        json.dump(grid, handle, ensure_ascii=False)

    print(f"อ่าน {len(grid)} แถวจากชีต {sheet.title}", file=sys.stderr)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
