import os
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
BASE = Path(os.environ.get("DASHBOARD_LEGACY_RESULT_DIR", ROOT / "data-output" / "legacy-results")).resolve()
FILES = ["集采品复盘（按城市）_更新版.xlsx", "地采品复盘（按城市）_更新版.xlsx"]
SHEETS = ["2-3月", "4月", "5月", "6月", "运动式补品", "汇总"]


def number(value):
    if isinstance(value, (int, float)):
        return float(value)
    return 0.0


for filename in FILES:
    workbook = load_workbook(BASE / filename, read_only=True, data_only=False)
    print(f"FILE={filename}")
    for sheet_name in SHEETS:
        worksheet = workbook[sheet_name]
        totals = {}
        for column, name in [(2, "B"), (3, "C"), (4, "D"), (6, "F"), (8, "H"), (9, "I"), (11, "K"), (12, "L"), (14, "N")]:
            total = sum(number(worksheet.cell(row, column).value) for row in range(3, 14))
            totals[name] = int(total) if total.is_integer() else round(total, 8)
        e = 0 if totals["C"] == 0 else round(totals["D"] / totals["C"], 4)
        g = 0 if totals["D"] == 0 else round(totals["F"] / totals["D"], 4)
        j = 0 if totals["H"] == 0 else round(totals["I"] / totals["H"], 4)
        m = 0 if totals["I"] == 0 else round(totals["K"] / totals["I"], 4)
        print(f"{sheet_name}: totals={totals}; E={e}; G={g}; J={j}; M={m}")
    workbook.close()
