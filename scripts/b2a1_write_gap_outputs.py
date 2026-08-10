from __future__ import annotations

import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def style(path: Path) -> None:
    wb = load_workbook(path)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            max_len = 0
            for cell in col:
                value = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, min(len(value), 80))
            ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 45)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
    wb.save(path)


def main() -> None:
    audit = json.loads((ROOT / "data-output" / "b2a1_gmv_field_audit.json").read_text(encoding="utf-8"))
    df = pd.DataFrame(audit)
    summary = pd.DataFrame([
        {
            "检查项": "GMV含一盘货",
            "结果": "存在",
            "字段映射": "总销售额 -> gmv_including_yipan",
            "候选计算": "可用",
        },
        {
            "检查项": "GMV剔除一盘货",
            "结果": "不存在",
            "字段映射": "未找到总销售额_剔除一盘货或等价字段",
            "候选计算": "阻断",
        },
        {
            "检查项": "毛利额",
            "结果": "存在",
            "字段映射": "总毛利额 -> gross_profit_amount",
            "候选计算": "需等待GMV剔除一盘货字段后才能计算确认口径毛利率",
        },
    ])
    required = pd.DataFrame([
        {"需补充字段": "总销售额_剔除一盘货", "标准字段": "gmv_excluding_yipan", "要求": "1—6月销售文件均需提供；不得用总销售额替代；不得按销量比例推算"},
    ])
    path = ROOT / "data-output" / "B2A1_GMV字段缺口核验.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary.to_excel(writer, index=False, sheet_name="结论")
        df.to_excel(writer, index=False, sheet_name="逐月字段核验")
        required.to_excel(writer, index=False, sheet_name="需补充字段")
    style(path)
    print(path)


if __name__ == "__main__":
    main()
