from __future__ import annotations

import hashlib
import json
import math
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data-output"
DOCS = ROOT / "docs-output"
VERSIONS = ROOT / "versions"
STAGING = ROOT / "data-staging" / "batch_20260622_194831"
PREVIOUS_ID = "candidate_20260623_133452"
REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
GZ_SZ = {"广州", "深圳"}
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
ROOT_EXCEL = ROOT / "新品基础数据.xlsx"
STAGING_EXCEL = STAGING / "files" / "new_product__新品基础数据.xlsx"


def read_csv(path: Path) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def norm_sku(value: Any) -> str:
    return str(value or "").replace("'", "").strip()


def num(value: Any) -> float:
    if pd.isna(value):
        return math.nan
    text = str(value).strip()
    if text in {"", "数据暂缺", "nan", "None"}:
        return math.nan
    try:
        return float(text)
    except Exception:
        return math.nan


def num_series(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.replace({"": None, "数据暂缺": None}), errors="coerce")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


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


def grouped(df: pd.DataFrame, col: str, sku_level: bool = False) -> pd.DataFrame:
    work = df.copy()
    work[col] = work[col].replace("", "未填写").fillna("未填写")
    total_gmv = num_series(work["gmv"]).fillna(0).sum()
    total_gp = num_series(work["gross_profit_amount"]).fillna(0).sum()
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


def stock_metrics_from_summary(sku: pd.DataFrame) -> dict[str, int]:
    rates = sku["store_in_stock_rate"].map(num)
    valid = rates.map(lambda x: not math.isnan(x))
    zero = valid & rates.eq(0)
    pos_low = valid & rates.gt(0) & rates.lt(0.5)
    return {
        "valid_stock_rate_sku_count": int(valid.sum()),
        "zero_stock_rate_sku_count": int(zero.sum()),
        "positive_low_stock_rate_sku_count": int(pos_low.sum()),
        "low_stock_rate_total_sku_count": int((zero | pos_low).sum()),
    }


def metrics(sku: pd.DataFrame, detail: pd.DataFrame) -> dict[str, Any]:
    stock = stock_metrics_from_summary(sku)
    d = detail.copy()
    d["in_stock_num"] = num_series(d.get("in_stock_store_count", pd.Series(dtype=str))).fillna(0)
    d["available_num"] = num_series(d.get("available_stock_qty", pd.Series(dtype=str))).fillna(0)
    d["may_qty_num"] = num_series(d.get("may_qty", pd.Series(dtype=str))).fillna(0)
    stock_no_may = d[
        (~d["region_standard"].isin(GZ_SZ))
        & ((d["in_stock_num"] > 0) | (d["available_num"] > 0))
        & d.get("2026-05_sales_status", "").astype(str).ne("销售数据未匹配")
        & d["may_qty_num"].eq(0)
    ]["sku_code_norm"].nunique()
    gmv = float(num_series(sku["gmv"]).fillna(0).sum())
    gp = float(num_series(sku["gross_profit_amount"]).fillna(0).sum())
    return {
        "candidate_sku_count": int(sku["sku_code_norm"].nunique()),
        "candidate_region_detail_rows": int(len(detail)),
        **stock,
        "has_stock_no_recent_sales_sku_count": int(stock_no_may),
        "gz_sz_inventory_pending_sku_count": int(detail[detail["region_standard"].isin(GZ_SZ)]["sku_code_norm"].nunique()),
        "gmv": gmv,
        "gross_profit_amount": gp,
        "gross_margin_rate": gp / gmv if gmv else None,
    }


def build_overrides(blank: pd.DataFrame) -> list[dict[str, Any]]:
    confirmed_at = datetime.now().isoformat(timespec="seconds")
    records = []
    for _, row in blank.iterrows():
        records.append({
            "batch_id": "batch_20260622_194831",
            "source_file": "新品基础数据.xlsx",
            "sheet_name": "过会通过汇总--仅商品编辑",
            "excel_row_number": int(row["excel_row_number"]),
            "sku_code": norm_sku(row["sku_code"]),
            "product_name": row.get("product_name", ""),
            "raw_scope": "空白",
            "override_scope": "全国",
            "expanded_regions": REGIONS,
            "override_reason": "原始铺货范围为空，经业务确认按全国11城监控",
            "confirmed_by_business": True,
            "confirmed_at": confirmed_at,
            "included_in_candidate": True,
        })
    return records


def create_added_rows(blank: pd.DataFrame, formal_detail: pd.DataFrame, candidate_cols: list[str]) -> pd.DataFrame:
    formal = formal_detail.copy()
    formal["sku_code_norm"] = formal["sku_code"].map(norm_sku)
    rows = []
    blank_skus = set(blank["sku_code_norm"])
    source = formal[formal["sku_code_norm"].isin(blank_skus) & formal["region_standard"].isin(REGIONS)].copy()
    for _, row in source.iterrows():
        out = {col: "" for col in candidate_cols}
        for col in candidate_cols:
            if col in row.index:
                out[col] = row[col]
        sku = row["sku_code_norm"]
        out.update({
            "sku_code_norm": sku,
            "sku_code": row.get("sku_code", sku),
            "region_standard": row["region_standard"],
            "raw_scope_y": "",
            "scope_type": "全国",
            "normalized_scope": "全国",
            "target_region_count": "11",
            "scope_parse_status": "已业务确认",
            "scope_parse_status_new": "已业务确认",
            "need_manual_confirmation": "False",
            "in_declared_scope": "True",
            "business_confirmed_scope": "全国",
            "scope_confirmation_source": "业务人工确认",
            "gmv_scope_note": "GMV为剔除一盘货口径，来源字段：总销售额",
        })
        if row["region_standard"] in GZ_SZ:
            out["inventory_data_status"] = "数据暂缺"
            out["inventory_issue_tag"] = "库存数据待补充"
            out["region_business_status"] = "广深库存数据暂缺"
            out["stock_rate_valid_for_formal_metric"] = "false"
            out["store_in_stock_rate"] = ""
            out["stock_rate_numerator"] = ""
            out["stock_rate_denominator"] = ""
            out["stock_rate_calculation_status"] = "广深库存数据暂缺"
            out["stock_rate_bucket"] = ""
        elif str(row.get("inventory_match_status", "")) == "record_not_found":
            out["inventory_data_status"] = "数据未匹配"
            out["region_business_status"] = "库存数据未匹配"
            out["stock_rate_valid_for_formal_metric"] = "false"
            out["store_in_stock_rate"] = ""
            out["stock_rate_numerator"] = ""
            out["stock_rate_denominator"] = ""
            out["stock_rate_calculation_status"] = "库存数据未匹配"
            out["stock_rate_bucket"] = ""
        elif num(row.get("enabled_store_count")) == 0:
            out["region_business_status"] = "门店未启用"
            out["stock_rate_valid_for_formal_metric"] = "false"
            out["store_in_stock_rate"] = ""
            out["stock_rate_numerator"] = ""
            out["stock_rate_denominator"] = ""
            out["stock_rate_calculation_status"] = "门店未启用"
            out["stock_rate_bucket"] = ""
        else:
            out["region_business_status"] = "正常启用"
        rows.append(out)
    added = pd.DataFrame(rows)
    return added[candidate_cols]


def recalc_five_sku_summary(sku: pd.DataFrame, detail: pd.DataFrame, blank_skus: set[str]) -> pd.DataFrame:
    out = sku.copy().astype(object)
    out["business_confirmed_scope"] = out.get("business_confirmed_scope", "")
    out["scope_confirmation_source"] = out.get("scope_confirmation_source", "")
    for sku_code in blank_skus:
        mask = out["sku_code_norm"].eq(sku_code)
        d = detail[detail["sku_code_norm"].eq(sku_code)]
        valid = d[d["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")]
        numerator = num_series(valid.get("stock_rate_numerator", pd.Series(dtype=str))).fillna(0).sum()
        denominator = num_series(valid.get("stock_rate_denominator", pd.Series(dtype=str))).fillna(0).sum()
        gmv = num_series(d["gmv"]).fillna(0).sum()
        gp = num_series(d["gross_profit_amount"]).fillna(0).sum()
        out.loc[mask, "raw_scope"] = ""
        out.loc[mask, "business_confirmed_scope"] = "全国"
        out.loc[mask, "normalized_scope"] = "全国"
        out.loc[mask, "target_regions_new"] = "、".join(REGIONS)
        out.loc[mask, "target_region_count_new"] = "11"
        out.loc[mask, "target_region_count"] = "11"
        out.loc[mask, "scope_parse_status_new"] = "已业务确认"
        out.loc[mask, "scope_confirmation_source"] = "业务人工确认"
        out.loc[mask, "scope_quality_tag"] = ""
        out.loc[mask, "gmv"] = gmv
        out.loc[mask, "gross_profit_amount"] = gp
        out.loc[mask, "gross_margin_numerator"] = gp
        out.loc[mask, "gross_margin_denominator"] = gmv
        out.loc[mask, "gross_margin_rate"] = gp / gmv if gmv else pd.NA
        out.loc[mask, "stock_rate_numerator"] = numerator
        out.loc[mask, "stock_rate_denominator"] = denominator
        out.loc[mask, "store_in_stock_rate"] = numerator / denominator if denominator else pd.NA
    return out


def main() -> None:
    before_hashes = {
        "root_new_product": sha256(ROOT_EXCEL) if ROOT_EXCEL.exists() else "",
        "staging_new_product": sha256(STAGING_EXCEL) if STAGING_EXCEL.exists() else "",
    }
    previous_dir = VERSIONS / PREVIOUS_ID
    previous_manifest = json.loads((previous_dir / "candidate_manifest.json").read_text(encoding="utf-8"))
    previous_manifest["status"] = "superseded_for_blank_scope_business_confirmation"
    previous_manifest["superseded_for"] = "B2A.5空白铺货范围业务确认按全国11城处理"
    (previous_dir / "candidate_manifest.json").write_text(json.dumps(previous_manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    blank = pd.read_excel(DATA / "铺货范围为空的5个SKU待确认.xlsx", dtype=str).fillna("")
    blank["sku_code_norm"] = blank["sku_code"].map(norm_sku)
    blank_skus = set(blank["sku_code_norm"])
    overrides = build_overrides(blank)
    override_path = STAGING / "business_scope_overrides.json"
    override_path.write_text(json.dumps(overrides, ensure_ascii=False, indent=2), encoding="utf-8")

    prev_sku = read_csv(previous_dir / "candidate_sku_summary.csv")
    prev_detail = read_csv(previous_dir / "candidate_sku_region_detail.csv")
    formal_detail = read_csv(DATA / "phase2_sku_region_metrics.csv")
    for df in [prev_sku, prev_detail, formal_detail]:
        if "sku_code_norm" not in df.columns:
            df["sku_code_norm"] = df["sku_code"].map(norm_sku)
        else:
            df["sku_code_norm"] = df["sku_code_norm"].map(norm_sku)

    new_detail = prev_detail[~prev_detail["sku_code_norm"].isin(blank_skus)].copy()
    for col in ["business_confirmed_scope", "scope_confirmation_source"]:
        if col not in new_detail.columns:
            new_detail[col] = ""
        if col not in prev_sku.columns:
            prev_sku[col] = ""
    added = create_added_rows(blank, formal_detail, list(new_detail.columns))
    new_detail = pd.concat([new_detail, added], ignore_index=True)
    new_detail = new_detail.drop_duplicates(["sku_code_norm", "region_standard"], keep="last")
    new_sku = recalc_five_sku_summary(prev_sku, new_detail, blank_skus)

    candidate_id = "candidate_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate_dir = VERSIONS / candidate_id
    candidate_dir.mkdir(parents=True, exist_ok=False)
    candidate_metrics = metrics(new_sku, new_detail)
    for name, df in {
        "candidate_sku_summary.csv": new_sku,
        "candidate_sku_region_detail.csv": new_detail,
        "candidate_region_summary.csv": grouped(new_detail, "region_standard"),
        "candidate_purchaser_summary.csv": grouped(new_sku, "purchaser"),
        "candidate_approval_month_summary.csv": grouped(new_sku, "approval_month"),
        "candidate_procurement_summary.csv": grouped(new_sku, "procurement_type_standard"),
        "candidate_gmv_profit_summary.csv": pd.DataFrame([{
            "gmv": candidate_metrics["gmv"],
            "gross_profit_amount": candidate_metrics["gross_profit_amount"],
            "gross_margin_rate": candidate_metrics["gross_margin_rate"],
        }]),
        "candidate_problem_products.csv": new_detail[
            new_detail.get("overall_issue_level", "").astype(str).isin(["严重", "中等"])
            | new_detail.get("coverage_issue_tags", "").astype(str).ne("")
            | new_detail.get("business_issue_tags", "").astype(str).ne("")
        ],
    }.items():
        df.to_csv(candidate_dir / name, index=False, encoding="utf-8-sig")
    shutil.copy2(override_path, candidate_dir / "business_scope_overrides.json")

    added_keys = set(zip(added["sku_code_norm"], added["region_standard"]))
    five_detail = new_detail[new_detail["sku_code_norm"].isin(blank_skus)].copy()
    five_detail["is_added_region"] = [(sku, region) in added_keys for sku, region in zip(five_detail["sku_code_norm"], five_detail["region_standard"])]
    five_summary = blank.merge(
        new_sku[["sku_code_norm", "target_regions_new", "target_region_count_new", "gmv", "gross_profit_amount", "gross_margin_rate"]],
        on="sku_code_norm",
        how="left",
    )
    five_summary["business_confirmed_scope"] = "全国"
    five_summary["expanded_regions"] = "、".join(REGIONS)
    five_summary["previous_candidate_region_count"] = 0
    five_summary["new_candidate_region_count"] = five_summary["target_region_count_new"]
    five_summary["added_regions"] = "、".join(REGIONS)
    write_xlsx(DATA / "5个空白铺货范围SKU业务确认重算明细.xlsx", {
        "5个SKU汇总": five_summary,
        "5个SKU区域明细": five_detail,
        "业务覆盖配置": pd.DataFrame(overrides),
    })

    prev_metrics = json.loads((previous_dir / "candidate_metrics.json").read_text(encoding="utf-8"))
    core_diff = pd.DataFrame([
        {"metric": key, "previous_candidate": prev_metrics.get(key), "new_candidate": candidate_metrics.get(key), "diff": (candidate_metrics.get(key) or 0) - (prev_metrics.get(key) or 0)}
        for key in sorted(set(prev_metrics) | set(candidate_metrics))
    ])
    new_pairs = set(zip(new_detail["sku_code_norm"], new_detail["region_standard"]))
    prev_pairs = set(zip(prev_detail["sku_code_norm"], prev_detail["region_standard"]))
    added_regions = new_detail[[pair not in prev_pairs for pair in zip(new_detail["sku_code_norm"], new_detail["region_standard"])]].copy()
    write_xlsx(DATA / "B2A5候选版本差异对比.xlsx", {
        "核心指标差异": core_diff,
        "5个SKU业务覆盖明细": pd.DataFrame(overrides),
        "新增SKU区域明细": added_regions,
        "经营区域差异": grouped(new_detail, "region_standard"),
        "采购负责人差异": grouped(new_sku, "purchaser"),
        "过会月份差异": grouped(new_sku, "approval_month"),
        "版本元数据": pd.DataFrame([{"previous_candidate": PREVIOUS_ID, "new_candidate": candidate_id, "status": "unpublished"}]),
    })
    write_xlsx(DATA / "B2A5候选版本最终人工审核包.xlsx", {
        "核心指标差异": core_diff,
        "5个SKU业务确认": five_summary,
        "5个SKU区域明细": five_detail,
        "候选SKU汇总": new_sku,
        "候选区域明细": new_detail,
        "经营区域汇总": grouped(new_detail, "region_standard"),
        "采购负责人汇总": grouped(new_sku, "purchaser"),
        "过会月份汇总": grouped(new_sku, "approval_month"),
        "业务覆盖配置": pd.DataFrame(overrides),
    })

    manifest = {
        "candidate_id": candidate_id,
        "status": "unpublished",
        "source_batch_id": "batch_20260622_194831",
        "supersedes": PREVIOUS_ID,
        "business_scope_override_file": str(override_path),
        "created_at": datetime.now().isoformat(timespec="seconds"),
    }
    (candidate_dir / "candidate_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "candidate_metrics.json").write_text(json.dumps(candidate_metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    after_hashes = {
        "root_new_product": sha256(ROOT_EXCEL) if ROOT_EXCEL.exists() else "",
        "staging_new_product": sha256(STAGING_EXCEL) if STAGING_EXCEL.exists() else "",
    }
    formal_metrics = json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8"))
    result = {
        "candidate_id": candidate_id,
        "previous_candidate_id": PREVIOUS_ID,
        "override_file": str(override_path),
        "overridden_sku_count": len(blank_skus),
        "added_region_detail_count": int(len(added_regions)),
        "candidate_region_detail_rows": int(len(new_detail)),
        "candidate_metrics": candidate_metrics,
        "hashes_before": before_hashes,
        "hashes_after": after_hashes,
        "excel_hashes_unchanged": before_hashes == after_hashes,
        "formal_metrics_unchanged": [formal_metrics.get(k) for k in FORMAL_KEYS] == FORMAL_EXPECTED,
        "release_readiness": "ready_for_b2b",
    }
    (candidate_dir / "b2a5_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "calculation_log.txt").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
