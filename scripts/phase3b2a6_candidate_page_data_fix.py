from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data-output"
VERSIONS = ROOT / "versions"
PREVIOUS_ID = "candidate_20260623_150948"
FORMAL_EXPECTED = [1388, 1074, 171, 57, 228, 328, 583]
FORMAL_KEYS = [
    "sku_count",
    "valid_stock_rate_sku_count",
    "zero_stock_rate_sku_count",
    "positive_low_stock_rate_sku_count",
    "low_stock_rate_total_sku_count",
    "has_stock_no_recent_sales_sku_count",
    "gz_sz_inventory_pending_sku_count",
]


def read_csv(path: Path) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def norm_sku(value: Any) -> str:
    return str(value or "").replace("'", "").strip()


def split_people(value: Any) -> list[str]:
    text = str(value or "").strip()
    if not text:
        return ["未填写"]
    parts = re.split(r"[；;,，、/\n\r]+", text)
    names = []
    for part in parts:
        name = part.strip()
        if name and name not in names:
            names.append(name)
    return names or ["未填写"]


def standard_procurement(raw: Any) -> str:
    return "集采" if str(raw or "").strip() == "集采" else "地采"


def num_series(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.replace({"": None, "数据暂缺": None}), errors="coerce")


def style_workbook(path: Path) -> None:
    wb = load_workbook(path)
    fill = PatternFill("solid", fgColor="1F4E78")
    font = Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            width = 10
            for cell in col[:400]:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                width = max(width, min(len("" if cell.value is None else str(cell.value)) + 2, 55))
            ws.column_dimensions[letter].width = width
    wb.save(path)


def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet, df in sheets.items():
            df.to_excel(writer, sheet_name=sheet[:31], index=False)
    style_workbook(path)


def grouped(df: pd.DataFrame, col: str) -> pd.DataFrame:
    work = df.copy()
    work[col] = work[col].replace("", "未填写").fillna("未填写")
    total_gmv = num_series(work["gmv"]).fillna(0).sum() if "gmv" in work else 0
    total_gp = num_series(work["gross_profit_amount"]).fillna(0).sum() if "gross_profit_amount" in work else 0
    out = work.groupby(col, as_index=False).agg(
        sku_count=("sku_code_norm", "nunique"),
        row_count=("sku_code_norm", "size"),
        gmv=("gmv", lambda s: num_series(s).fillna(0).sum()),
        gross_profit_amount=("gross_profit_amount", lambda s: num_series(s).fillna(0).sum()),
    )
    out["gmv_contribution_rate"] = out["gmv"] / total_gmv if total_gmv else pd.NA
    out["gross_margin_rate"] = out["gross_profit_amount"] / out["gmv"].replace({0: pd.NA})
    out["gross_profit_contribution_rate"] = out["gross_profit_amount"] / total_gp if total_gp else pd.NA
    return out


def normalize_candidate(sku: pd.DataFrame, detail: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    sku = sku.copy()
    detail = detail.copy()
    for df in [sku, detail]:
        if "sku_code_norm" not in df.columns:
            df["sku_code_norm"] = df["sku_code"].map(norm_sku)
        else:
            df["sku_code_norm"] = df["sku_code_norm"].map(norm_sku)
    conflict_mask = sku["procurement_type_standard"].astype(str).str.contains(r"[；;,，、/]") | sku["procurement_type_raw"].astype(str).str.contains(r"[；;,，、/]")
    conflict = sku[conflict_mask][["sku_code", "product_name", "procurement_type_raw", "procurement_type_standard"]].copy()
    conflict["final_procurement_type_standard"] = conflict["procurement_type_raw"].map(standard_procurement)
    conflict["judgement_source"] = "原始采购类型精确等于集采则集采，否则地采"
    sku["procurement_type_conflict_flag"] = conflict_mask.map(lambda x: "true" if x else "false")
    sku["procurement_type_standard"] = sku["procurement_type_raw"].map(standard_procurement)
    sku["purchaser_raw"] = sku["purchaser"]
    sku["purchaser_names"] = sku["purchaser_raw"].map(lambda v: json.dumps(split_people(v), ensure_ascii=False))
    sku["purchaser_display"] = sku["purchaser_raw"].map(lambda v: "、".join(split_people(v)))
    mapping = sku[["sku_code_norm", "procurement_type_standard", "procurement_type_conflict_flag", "purchaser_raw", "purchaser_names", "purchaser_display"]].drop_duplicates("sku_code_norm")
    drop_cols = [c for c in ["procurement_type_standard", "procurement_type_conflict_flag", "purchaser_raw", "purchaser_names", "purchaser_display"] if c in detail.columns]
    detail = detail.drop(columns=drop_cols, errors="ignore").merge(mapping, on="sku_code_norm", how="left")
    detail["procurement_type_standard"] = detail["procurement_type_standard"].fillna(detail.get("procurement_type_raw", "").map(standard_procurement))
    detail["purchaser_raw"] = detail["purchaser_raw"].fillna(detail.get("purchaser", ""))
    detail["purchaser_names"] = detail["purchaser_names"].fillna(detail["purchaser_raw"].map(lambda v: json.dumps(split_people(v), ensure_ascii=False)))
    detail["purchaser_display"] = detail["purchaser_display"].fillna(detail["purchaser_raw"].map(lambda v: "、".join(split_people(v))))
    return sku, detail, conflict


def main() -> None:
    previous_dir = VERSIONS / PREVIOUS_ID
    manifest = json.loads((previous_dir / "candidate_manifest.json").read_text(encoding="utf-8"))
    manifest["status"] = "superseded_for_candidate_page_data_correction"
    manifest["superseded_for"] = "B2A.6候选页面筛选项、采购字段与销量字段修正"
    (previous_dir / "candidate_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    sku, detail, conflicts = normalize_candidate(
        read_csv(previous_dir / "candidate_sku_summary.csv"),
        read_csv(previous_dir / "candidate_sku_region_detail.csv"),
    )
    metrics = json.loads((previous_dir / "candidate_metrics.json").read_text(encoding="utf-8"))
    candidate_id = "candidate_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate_dir = VERSIONS / candidate_id
    candidate_dir.mkdir(parents=True, exist_ok=False)
    files = {
        "candidate_sku_summary.csv": sku,
        "candidate_sku_region_detail.csv": detail,
        "candidate_region_summary.csv": grouped(detail, "region_standard"),
        "candidate_purchaser_summary.csv": grouped(sku.assign(purchaser=sku["purchaser_display"]), "purchaser"),
        "candidate_approval_month_summary.csv": grouped(sku, "approval_month"),
        "candidate_procurement_summary.csv": grouped(sku, "procurement_type_standard"),
        "candidate_gmv_profit_summary.csv": pd.DataFrame([{
            "gmv": metrics["gmv"],
            "gross_profit_amount": metrics["gross_profit_amount"],
            "gross_margin_rate": metrics["gross_margin_rate"],
        }]),
        "candidate_problem_products.csv": detail[
            detail.get("overall_issue_level", "").astype(str).isin(["严重", "中等"])
            | detail.get("coverage_issue_tags", "").astype(str).ne("")
            | detail.get("business_issue_tags", "").astype(str).ne("")
        ],
    }
    for name, df in files.items():
        df.to_csv(candidate_dir / name, index=False, encoding="utf-8-sig")
    for name in ["business_scope_overrides.json", "b2a5_result.json", "b2a5_test_result.json"]:
        src = previous_dir / name
        if src.exists():
            (candidate_dir / name).write_bytes(src.read_bytes())
    manifest_new = {
        "candidate_id": candidate_id,
        "status": "unpublished",
        "source_batch_id": "batch_20260622_194831",
        "supersedes": PREVIOUS_ID,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "fix_scope": "B2A.6候选页面筛选项、采购字段与销量字段修正",
    }
    (candidate_dir / "candidate_manifest.json").write_text(json.dumps(manifest_new, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "candidate_metrics.json").write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    formal = json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8"))
    audit = {
        "candidate_id": candidate_id,
        "previous_candidate_id": PREVIOUS_ID,
        "procurement_type_counts": sku["procurement_type_standard"].value_counts().to_dict(),
        "procurement_conflict_count": int(len(conflicts)),
        "raw_purchaser_unique_count": int(sku["purchaser_raw"].nunique()),
        "split_purchaser_unique_count": int(len({name for names in sku["purchaser_raw"].map(split_people) for name in names})),
        "sales_fields_present": all(c in sku.columns for c in ["sales_qty_including_yipan", "sales_qty_excluding_yipan"]),
        "formal_metrics_unchanged": [formal.get(k) for k in FORMAL_KEYS] == FORMAL_EXPECTED,
        "candidate_status": "unpublished",
    }
    (candidate_dir / "b2a6_result.json").write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "calculation_log.txt").write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
    write_xlsx(DATA / "B2A6候选页面字段与筛选验收.xlsx", {
        "修复摘要": pd.DataFrame([audit]),
        "采购类型冲突审计": conflicts,
        "采购负责人拆分": sku[["sku_code", "product_name", "purchaser_raw", "purchaser_names", "purchaser_display"]].drop_duplicates(),
        "SKU字段样例": sku.head(200),
    })
    print(json.dumps(audit, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
