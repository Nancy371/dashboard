from __future__ import annotations

import json
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import pandas as pd

from backend.app.services import import_service

BATCH = ROOT / "data-staging" / "batch_20260622_194831"


def non_empty_rate(series: pd.Series) -> float:
    text = series.astype(str).str.strip()
    missing = series.isna() | text.isin({"", "nan", "NaN", "None", "none", "null", "NULL"})
    return float((~missing).mean()) if len(series) else 0.0


def main() -> None:
    manifest = json.loads((BATCH / "file_manifest.json").read_text(encoding="utf-8"))
    rows: list[dict[str, object]] = []
    candidates = {
        "gmv_including_yipan": ["总销售额_含一盘货", "总销售额含一盘货", "含一盘货销售额", "总销售额"],
        "gmv_excluding_yipan": ["总销售额_剔除一盘货", "总销售额剔除一盘货", "剔除一盘货销售额", "销售额_剔除一盘货", "总销售额（剔除一盘货）"],
        "gross_profit_amount": ["总毛利额"],
    }
    for item in manifest:
        if not item["slot"].startswith("sales_"):
            continue
        path = BATCH / "files" / item["stored_filename"]
        sheets, _ = import_service._excel_info(path)
        sheet, columns, df, _ = import_service._select_sheet(path, item["slot"], sheets)
        col_map = {str(col): idx + 1 for idx, col in enumerate(columns)}
        for standard_field, aliases in candidates.items():
            matched = [alias for alias in aliases if alias in col_map]
            if matched:
                raw_field = matched[0]
                series = df[raw_field]
                numeric = pd.to_numeric(series, errors="coerce")
                rows.append({
                    "slot": item["slot"],
                    "file": item["original_filename"],
                    "worksheet": str(sheet),
                    "standard_field": standard_field,
                    "raw_field": raw_field,
                    "column_index": col_map[raw_field],
                    "dtype": str(series.dtype),
                    "non_empty_rate": non_empty_rate(series),
                    "sum_value": float(numeric.sum()) if numeric.notna().any() else None,
                    "aliases_found": "；".join(matched),
                    "stable_for_candidate": "是",
                })
            else:
                rows.append({
                    "slot": item["slot"],
                    "file": item["original_filename"],
                    "worksheet": str(sheet),
                    "standard_field": standard_field,
                    "raw_field": "",
                    "column_index": "",
                    "dtype": "",
                    "non_empty_rate": 0.0,
                    "sum_value": None,
                    "aliases_found": "",
                    "stable_for_candidate": "否",
                })
    output = ROOT / "data-output" / "b2a1_gmv_field_audit.json"
    output.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(rows, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
