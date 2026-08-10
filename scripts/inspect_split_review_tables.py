import os
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
BASE = Path(os.environ.get("DASHBOARD_LEGACY_RESULT_DIR", ROOT / "data-output" / "legacy-results")).resolve()
FILES = [
    "新品复盘第二版.xlsx",
    "集采品复盘（老版分工）.xlsx",
    "集采品复盘（按城市）.xlsx",
    "地采品复盘（按城市）.xlsx",
]


for filename in FILES:
    path = BASE / filename
    wb = load_workbook(path, read_only=True, data_only=False)
    print(f"\nFILE {filename}")
    print("sheets:", wb.sheetnames)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(" ", sheet_name, "max", ws.max_row, ws.max_column)
        row2 = [ws.cell(2, col).value for col in range(1, min(ws.max_column, 20) + 1)]
        print("  row2:", row2)
        if filename != "新品复盘第二版.xlsx":
            print("  A3:A12:", [ws.cell(row, 1).value for row in range(3, 13)])
        else:
            row1 = [ws.cell(1, col).value for col in range(1, min(ws.max_column, 20) + 1)]
            print("  row1:", row1)
