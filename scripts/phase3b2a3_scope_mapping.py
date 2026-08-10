from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data-output"
DOCS = ROOT / "docs-output"
VERSIONS = ROOT / "versions"
PREVIOUS_CANDIDATE_ID = "candidate_20260623_122615"
SCOPE_LOSS_CANDIDATE_ID = "candidate_20260623_113947"
REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
GZ_SZ = {"广州", "深圳"}
FORMAL_KEYS = [
    "sku_count",
    "valid_stock_rate_sku_count",
    "zero_stock_rate_sku_count",
    "positive_low_stock_rate_sku_count",
    "low_stock_rate_total_sku_count",
    "has_stock_no_recent_sales_sku_count",
    "gz_sz_inventory_pending_sku_count",
]
FORMAL_EXPECTED = [1388, 1074, 171, 57, 228, 328, 583]


def read_csv(path: Path) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, keep_default_na=False)


def norm_sku(series: pd.Series) -> pd.Series:
    return series.astype(str).str.replace("'", "", regex=False).str.strip()


def num(series: pd.Series | None) -> pd.Series:
    if series is None:
        return pd.Series(dtype=float)
    return pd.to_numeric(series, errors="coerce")


def safe_rate(numerator: float, denominator: float) -> float | None:
    if denominator == 0 or pd.isna(denominator):
        return None
    return float(numerator) / float(denominator)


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
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            max_len = 0
            for cell in col[:300]:
                value = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, min(len(value), 80))
            ws.column_dimensions[letter].width = min(max(max_len + 2, 10), 45)
    wb.save(path)


def write_book(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=name[:31])
    style_workbook(path)


def split_scope_tokens(text: str) -> list[str]:
    cleaned = re.sub(r"[，,、/;；\s]+", "、", text.strip())
    return [token for token in cleaned.split("、") if token]


def normalize_region_token(token: str) -> str | None:
    token = token.strip()
    mapping = {
        "武汉": "湖北",
        "湖北": "湖北",
        "杭州": "杭州",
        "成都": "成都",
        "重庆": "重庆",
        "广州": "广州",
        "深圳": "深圳",
        "北京": "北京",
        "上海": "上海",
        "天津": "天津",
        "南京": "南京",
        "长丰": "长丰",
    }
    for key, value in mapping.items():
        if key in token:
            return value
    return None


def parse_scope(raw_scope: str) -> dict[str, Any]:
    raw = "" if pd.isna(raw_scope) else str(raw_scope).strip()
    normalized = re.sub(r"\s+", "", raw)
    normalized = normalized.replace("（", "(").replace("）", ")")
    if not normalized:
        return {
            "scope_type": "空白",
            "normalized_scope": "",
            "target_regions": [],
            "parse_status": "待人工确认",
            "need_manual_confirmation": True,
        }
    if normalized in {"全国", "全国集采"}:
        return {
            "scope_type": "全国",
            "normalized_scope": "全国",
            "target_regions": REGIONS.copy(),
            "parse_status": "已解析",
            "need_manual_confirmation": False,
        }
    exclude_match = re.match(r"^全国\((?:除|剔)(.+)\)$", normalized)
    if exclude_match:
        excluded_text = exclude_match.group(1)
        excluded_regions = []
        for token in split_scope_tokens(excluded_text):
            region = normalize_region_token(token)
            if region and region not in excluded_regions:
                excluded_regions.append(region)
        if excluded_regions:
            return {
                "scope_type": "全国剔除",
                "normalized_scope": f"全国剔除{'、'.join(excluded_regions)}",
                "target_regions": [region for region in REGIONS if region not in excluded_regions],
                "excluded_regions": excluded_regions,
                "parse_status": "已解析",
                "need_manual_confirmation": False,
            }
    if normalized == "广深" or normalized in {"广州深圳", "广州、深圳"}:
        return {
            "scope_type": "广深",
            "normalized_scope": "广深",
            "target_regions": ["广州", "深圳"],
            "parse_status": "已解析",
            "need_manual_confirmation": False,
        }
    parsed = []
    for token in split_scope_tokens(normalized):
        region = normalize_region_token(token)
        if region and region not in parsed:
            parsed.append(region)
    if parsed:
        return {
            "scope_type": "具体城市",
            "normalized_scope": "、".join(parsed),
            "target_regions": parsed,
            "parse_status": "已解析",
            "need_manual_confirmation": False,
        }
    return {
        "scope_type": "无法解析",
        "normalized_scope": normalized,
        "target_regions": [],
        "parse_status": "待人工确认",
        "need_manual_confirmation": True,
    }


def add_base_fields(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["sku_code_norm"] = norm_sku(out["sku_code"])
    out["gmv_scope_note"] = "GMV为剔除一盘货口径，来源字段：总销售额"
    if "approval_date" in out.columns:
        out["approval_month"] = pd.to_datetime(out["approval_date"], errors="coerce").dt.strftime("%Y-%m").fillna("")
    else:
        out["approval_month"] = ""
    return out


def monthly_sales() -> pd.DataFrame:
    sales = read_csv(DATA / "monthly_sales_cleaned.csv")
    sales["sku_code_norm"] = norm_sku(sales["sku_code"])
    sales["qty_excluding"] = num(sales["总销量_剔除一盘货"]).fillna(0)
    sales["qty_including"] = num(sales["总销量_含一盘货"]).fillna(0)
    sales["gmv"] = num(sales["总销售额"]).fillna(0)
    sales["gross_profit_amount"] = num(sales["总毛利额"]).fillna(0)
    return sales


def sales_pair_totals(sales: pd.DataFrame) -> pd.DataFrame:
    return sales.groupby(["sku_code_norm", "region_standard"], as_index=False).agg(
        sales_qty_excluding_yipan=("qty_excluding", "sum"),
        sales_qty_including_yipan=("qty_including", "sum"),
        gmv=("gmv", "sum"),
        gross_profit_amount=("gross_profit_amount", "sum"),
    )


def apply_status_rules(detail: pd.DataFrame) -> pd.DataFrame:
    out = detail.copy()
    enabled = num(out.get("enabled_store_count")).fillna(0)
    inv_match = out.get("inventory_match_status", "").astype(str)
    is_gzsz = out["region_standard"].isin(GZ_SZ)
    out["region_business_status"] = np.select(
        [
            out.get("scope_parse_status", "").astype(str).eq("待人工确认"),
            is_gzsz,
            inv_match.eq("record_not_found"),
            enabled.eq(0),
            enabled.gt(0),
        ],
        ["铺货范围待确认", "广深库存数据暂缺", "库存数据未匹配", "门店未启用", "正常启用"],
        default="其他",
    )
    valid_stock = (
        enabled.gt(0)
        & (~is_gzsz)
        & (~inv_match.eq("record_not_found"))
        & out.get("stock_rate_valid_for_formal_metric", "").astype(str).str.lower().eq("true")
    )
    for col in ["stock_rate_numerator", "stock_rate_denominator", "store_in_stock_rate"]:
        if col in out.columns:
            out.loc[~valid_stock, col] = np.nan
    out["stock_rate_valid_for_formal_metric"] = np.where(valid_stock, "true", "false")
    out["stock_rate_calculation_status"] = np.where(valid_stock, "可计算", out["region_business_status"])
    out["stock_rate_bucket"] = np.where(valid_stock, out.get("stock_rate_bucket", ""), "")
    out.loc[is_gzsz, "inventory_data_status"] = "数据暂缺"
    out.loc[is_gzsz, "inventory_issue_tag"] = "库存数据待补充"
    return out


def build_target_detail(formal_detail: pd.DataFrame, formal_summary: pd.DataFrame, sales: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    formal_detail = add_base_fields(formal_detail)
    formal_summary = add_base_fields(formal_summary)
    parse_rows = []
    for _, row in formal_summary.iterrows():
        parsed = parse_scope(row.get("target_regions", "") if row.get("raw_scope", "") == "" else row.get("raw_scope", ""))
        if row.get("raw_scope", ""):
            parsed = parse_scope(row.get("raw_scope", ""))
        parse_rows.append({
            "sku_code_norm": row["sku_code_norm"],
            "raw_scope": row.get("raw_scope", ""),
            "scope_type": parsed["scope_type"],
            "normalized_scope": parsed["normalized_scope"],
            "target_regions": parsed["target_regions"],
            "target_region_count": len(parsed["target_regions"]),
            "scope_parse_status_new": parsed["parse_status"],
            "need_manual_confirmation": parsed["need_manual_confirmation"],
        })
    parse_df = pd.DataFrame(parse_rows)
    all_rows = []
    for _, item in parse_df.iterrows():
        for region in item["target_regions"]:
            all_rows.append({"sku_code_norm": item["sku_code_norm"], "region_standard": region})
    target_pairs = pd.DataFrame(all_rows)
    if target_pairs.empty:
        target_pairs = pd.DataFrame(columns=["sku_code_norm", "region_standard"])
    universe = formal_detail.drop_duplicates(["sku_code_norm", "region_standard"]).copy()
    target = target_pairs.merge(universe, on=["sku_code_norm", "region_standard"], how="left")
    missing_cols = [c for c in universe.columns if c not in target.columns]
    for col in missing_cols:
        target[col] = ""
    # Fill rows absent from the old detail universe from SKU summary.
    sku_cols = [
        "sku_code", "product_name", "specification", "manufacturer", "brand", "purchaser",
        "procurement_type_raw", "procurement_type_standard", "approval_date", "approval_month",
        "formal_analysis_eligible", "sku_code_norm",
    ]
    sku_base = formal_summary[[c for c in sku_cols if c in formal_summary.columns]].drop_duplicates("sku_code_norm")
    target = target.drop(columns=[c for c in sku_base.columns if c in target.columns and c != "sku_code_norm"], errors="ignore").merge(sku_base, on="sku_code_norm", how="left")
    target = target.merge(parse_df.drop(columns=["target_regions"]), on="sku_code_norm", how="left")
    target["scope_parse_status"] = target["scope_parse_status_new"].fillna(target.get("scope_parse_status", ""))
    target["in_declared_scope"] = True
    sales_totals = sales_pair_totals(sales)
    target = target.drop(columns=[c for c in ["gmv", "gross_profit_amount", "sales_qty_excluding_yipan", "sales_qty_including_yipan"] if c in target.columns]).merge(
        sales_totals, on=["sku_code_norm", "region_standard"], how="left"
    )
    for col in ["gmv", "gross_profit_amount", "sales_qty_excluding_yipan", "sales_qty_including_yipan"]:
        target[col] = num(target[col]).fillna(0)
    target["gross_margin_numerator"] = target["gross_profit_amount"]
    target["gross_margin_denominator"] = target["gmv"]
    target["gross_margin_rate"] = np.where(target["gmv"] != 0, target["gross_profit_amount"] / target["gmv"], np.nan)
    target = apply_status_rules(target)
    unresolved = parse_df[parse_df["need_manual_confirmation"]].copy()
    return target, unresolved


def build_sku_summary(formal_summary: pd.DataFrame, detail: pd.DataFrame, unresolved: pd.DataFrame) -> pd.DataFrame:
    base = add_base_fields(formal_summary)
    agg = detail.groupby("sku_code_norm", as_index=False).agg(
        gmv=("gmv", "sum"),
        gross_profit_amount=("gross_profit_amount", "sum"),
        sales_qty_excluding_yipan=("sales_qty_excluding_yipan", "sum"),
        sales_qty_including_yipan=("sales_qty_including_yipan", "sum"),
        target_regions_new=("region_standard", lambda x: "、".join(sorted(set(map(str, x))))),
        target_region_count_new=("region_standard", "nunique"),
    )
    valid = detail[detail["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")].copy()
    valid["stock_num"] = num(valid.get("stock_rate_numerator")).fillna(0)
    valid["stock_den"] = num(valid.get("stock_rate_denominator")).fillna(0)
    stock = valid.groupby("sku_code_norm", as_index=False).agg(
        stock_rate_numerator=("stock_num", "sum"),
        stock_rate_denominator=("stock_den", "sum"),
    )
    out = base.merge(agg, on="sku_code_norm", how="left").merge(stock, on="sku_code_norm", how="left")
    for col in ["gmv", "gross_profit_amount", "sales_qty_excluding_yipan", "sales_qty_including_yipan", "target_region_count_new", "stock_rate_numerator", "stock_rate_denominator"]:
        out[col] = num(out[col]).fillna(0)
    out["target_regions_new"] = out["target_regions_new"].fillna("")
    unresolved_set = set(unresolved["sku_code_norm"])
    out["scope_parse_status_new"] = np.where(out["sku_code_norm"].isin(unresolved_set), "待人工确认", "已解析")
    out["scope_quality_tag"] = np.where(out["sku_code_norm"].isin(unresolved_set), "铺货范围待确认", "")
    out["store_in_stock_rate"] = np.where(out["stock_rate_denominator"] != 0, out["stock_rate_numerator"] / out["stock_rate_denominator"], np.nan)
    out["gross_margin_numerator"] = out["gross_profit_amount"]
    out["gross_margin_denominator"] = out["gmv"]
    out["gross_margin_rate"] = np.where(out["gmv"] != 0, out["gross_profit_amount"] / out["gmv"], np.nan)
    out["gmv_scope_note"] = "GMV为剔除一盘货口径，来源字段：总销售额"
    return out


def grouped(df: pd.DataFrame, group_col: str, label: str) -> pd.DataFrame:
    work = df.copy()
    work[group_col] = work[group_col].replace("", "未填写").fillna("未填写")
    total_gmv = num(work["gmv"]).fillna(0).sum()
    total_gp = num(work["gross_profit_amount"]).fillna(0).sum()
    out = work.groupby(group_col, as_index=False).agg(
        sku_count=("sku_code_norm", "nunique"),
        detail_rows=("sku_code_norm", "size"),
        gmv=("gmv", lambda s: num(s).fillna(0).sum()),
        gross_profit_amount=("gross_profit_amount", lambda s: num(s).fillna(0).sum()),
    )
    out["gmv_contribution_rate"] = np.where(total_gmv != 0, out["gmv"] / total_gmv, np.nan)
    out["gross_margin_rate"] = np.where(out["gmv"] != 0, out["gross_profit_amount"] / out["gmv"], np.nan)
    out["gross_profit_contribution_rate"] = np.where(total_gp != 0, out["gross_profit_amount"] / total_gp, np.nan)
    out["group_dimension"] = label
    return out


def metrics(sku: pd.DataFrame, detail: pd.DataFrame) -> dict[str, Any]:
    valid = sku[sku["stock_rate_denominator"].fillna(0) > 0]
    d = detail.copy()
    d["in_stock_num"] = num(d.get("in_stock_store_count")).fillna(0)
    d["available_num"] = num(d.get("available_stock_qty")).fillna(0)
    d["may_qty_num"] = num(d.get("may_qty")).fillna(0)
    has_stock_no_may = d[
        (~d["region_standard"].isin(GZ_SZ))
        & ((d["in_stock_num"] > 0) | (d["available_num"] > 0))
        & d.get("2026-05_sales_status", "").astype(str).ne("销售数据未匹配")
        & d["may_qty_num"].eq(0)
    ]["sku_code_norm"].nunique()
    return {
        "candidate_sku_count": int(len(sku)),
        "candidate_region_detail_rows": int(len(detail)),
        "valid_stock_rate_sku_count": int(valid["sku_code_norm"].nunique()),
        "zero_stock_rate_sku_count": int(valid[valid["store_in_stock_rate"].eq(0)]["sku_code_norm"].nunique()),
        "positive_low_stock_rate_sku_count": int(valid[(valid["store_in_stock_rate"] > 0) & (valid["store_in_stock_rate"] < 0.5)]["sku_code_norm"].nunique()),
        "low_stock_rate_total_sku_count": int(valid[valid["store_in_stock_rate"] < 0.5]["sku_code_norm"].nunique()),
        "has_stock_no_recent_sales_sku_count": int(has_stock_no_may),
        "gz_sz_inventory_pending_sku_count": int(detail[detail["region_standard"].isin(GZ_SZ)]["sku_code_norm"].nunique()),
        "gmv": float(sku["gmv"].sum()),
        "gross_profit_amount": float(sku["gross_profit_amount"].sum()),
        "gross_margin_rate": safe_rate(float(sku["gross_profit_amount"].sum()), float(sku["gmv"].sum())),
    }


def main() -> None:
    formal_detail = add_base_fields(read_csv(DATA / "phase2_sku_region_metrics.csv"))
    formal_summary = add_base_fields(read_csv(DATA / "phase2_sku_summary_metrics.csv"))
    fill_cols = {}
    if "raw_scope" not in formal_summary.columns:
        fill_cols["raw_scope"] = ("raw_scope", "first")
    if "approval_date" not in formal_summary.columns:
        fill_cols["approval_date"] = ("approval_date", "first")
    if fill_cols:
        fill_df = formal_detail.groupby("sku_code_norm", as_index=False).agg(**fill_cols)
        formal_summary = formal_summary.merge(fill_df, on="sku_code_norm", how="left")
        formal_summary = add_base_fields(formal_summary)
    sales = monthly_sales()
    previous_dir = VERSIONS / PREVIOUS_CANDIDATE_ID
    previous_manifest = json.loads((previous_dir / "candidate_manifest.json").read_text(encoding="utf-8"))
    previous_manifest["status"] = "superseded_for_scope_mapping_correction"
    previous_manifest["superseded_for"] = "B2A.3原始铺货范围解析修正"
    (previous_dir / "candidate_manifest.json").write_text(json.dumps(previous_manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    detail, unresolved = build_target_detail(formal_detail, formal_summary, sales)
    sku = build_sku_summary(formal_summary, detail, unresolved)
    candidate_id = "candidate_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate_dir = VERSIONS / candidate_id
    candidate_dir.mkdir(parents=True, exist_ok=False)

    out_metrics = metrics(sku, detail)
    for name, df in {
        "candidate_sku_summary.csv": sku,
        "candidate_sku_region_detail.csv": detail,
        "candidate_region_summary.csv": grouped(detail, "region_standard", "经营区域"),
        "candidate_purchaser_summary.csv": grouped(sku, "purchaser", "采购负责人"),
        "candidate_approval_month_summary.csv": grouped(sku, "approval_month", "过会月份"),
        "candidate_procurement_summary.csv": grouped(sku, "procurement_type_standard", "采购类型"),
        "candidate_gmv_profit_summary.csv": pd.DataFrame([{
            "gmv": out_metrics["gmv"],
            "gross_profit_amount": out_metrics["gross_profit_amount"],
            "gross_margin_rate": out_metrics["gross_margin_rate"],
            "gmv_scope_note": "GMV为剔除一盘货口径，来源字段：总销售额",
        }]),
        "candidate_problem_products.csv": detail[
            detail.get("overall_issue_level", "").astype(str).isin(["严重", "中等"])
            | detail.get("coverage_issue_tags", "").astype(str).ne("")
            | detail.get("business_issue_tags", "").astype(str).ne("")
            | detail.get("scope_parse_status", "").astype(str).eq("待人工确认")
        ],
        "unresolved_scope_skus.csv": unresolved,
    }.items():
        df.to_csv(candidate_dir / name, index=False, encoding="utf-8-sig")

    old_47 = read_csv(DATA / "候选版本未保留的47个SKU核验.xlsx") if False else None
    previous_removed = read_csv(VERSIONS / PREVIOUS_CANDIDATE_ID / "removed_invalid_central_regions.csv")
    previous_removed["sku_code_norm"] = norm_sku(previous_removed["sku_code"])
    declared_pairs = set(zip(detail["sku_code_norm"], detail["region_standard"]))
    previous_removed["in_declared_scope"] = [
        (sku_code, region) in declared_pairs
        for sku_code, region in zip(previous_removed["sku_code_norm"], previous_removed["region_standard"])
    ]
    previous_removed["重新判定结果"] = np.where(previous_removed["in_declared_scope"], "恢复区域明细", "不在铺货范围内")
    write_book(DATA / "2396条区域记录按铺货范围重新判定.xlsx", {
        "重新判定明细": previous_removed,
        "汇总": previous_removed.groupby("重新判定结果").size().reset_index(name="记录数"),
    })

    formal_set = set(formal_summary["sku_code_norm"])
    previous_sku = read_csv(VERSIONS / SCOPE_LOSS_CANDIDATE_ID / "candidate_sku_summary.csv")
    previous_sku["sku_code_norm"] = norm_sku(previous_sku["sku_code"])
    missing_47 = formal_summary[~formal_summary["sku_code_norm"].isin(set(previous_sku["sku_code_norm"]))].copy()
    scope_rows = []
    for _, row in missing_47.iterrows():
        parsed = parse_scope(row.get("raw_scope", ""))
        old_count = 0
        new_count = len(parsed["target_regions"])
        scope_rows.append({
            "sku_code": row.get("sku_code", ""),
            "product_name": row.get("product_name", ""),
            "procurement_type_raw": row.get("procurement_type_raw", ""),
            "raw_scope": row.get("raw_scope", ""),
            "scope_type": parsed["scope_type"],
            "normalized_scope": parsed["normalized_scope"],
            "target_regions": "、".join(parsed["target_regions"]),
            "target_region_count": new_count,
            "old_candidate_region_count": old_count,
            "new_candidate_region_count": new_count,
            "added_regions": "、".join(parsed["target_regions"]),
            "need_manual_confirmation": parsed["need_manual_confirmation"],
        })
    scope_47 = pd.DataFrame(scope_rows)
    write_book(DATA / "47个集采SKU铺货范围重算明细.xlsx", {
        "47个SKU重算明细": scope_47,
        "铺货范围类型统计": scope_47.groupby("scope_type").size().reset_index(name="SKU数"),
    })

    removed_summary = previous_removed.groupby("重新判定结果").size().reset_index(name="记录数")
    scope_type_rows = detail[["sku_code_norm", "scope_type"]].drop_duplicates().groupby("scope_type").size().reset_index(name="SKU数")
    diff_core = pd.DataFrame([
        {"指标": "候选新品SKU数", "候选值": out_metrics["candidate_sku_count"]},
        {"指标": "SKU×区域明细行数", "候选值": out_metrics["candidate_region_detail_rows"]},
        {"指标": "有效计算现货率SKU数", "候选值": out_metrics["valid_stock_rate_sku_count"]},
        {"指标": "现货率为0SKU数", "候选值": out_metrics["zero_stock_rate_sku_count"]},
        {"指标": "0<现货率<50%SKU数", "候选值": out_metrics["positive_low_stock_rate_sku_count"]},
        {"指标": "低现货率SKU总数", "候选值": out_metrics["low_stock_rate_total_sku_count"]},
        {"指标": "广深库存待补充SKU数", "候选值": out_metrics["gz_sz_inventory_pending_sku_count"]},
        {"指标": "GMV", "候选值": out_metrics["gmv"]},
        {"指标": "毛利额", "候选值": out_metrics["gross_profit_amount"]},
        {"指标": "毛利率", "候选值": out_metrics["gross_margin_rate"]},
    ])
    write_book(DATA / "集采铺货范围规则修正候选差异.xlsx", {
        "核心指标": diff_core,
        "47个SKU铺货范围统计": scope_47.groupby("scope_type").size().reset_index(name="SKU数"),
        "2396条重新判定汇总": removed_summary,
        "铺货范围类型行数": scope_type_rows,
        "候选区域汇总": grouped(detail, "region_standard", "经营区域"),
    })

    manifest = {
        "candidate_id": candidate_id,
        "status": "unpublished",
        "source_batch_id": "batch_20260622_194831",
        "supersedes": PREVIOUS_CANDIDATE_ID,
        "scope_mapping_rule": "原始铺货范围 -> 标准化解析规则 -> 目标经营区域",
        "gmv_mapping": {"raw_field": "总销售额", "standard_field": "gmv", "scope": "剔除一盘货口径"},
        "created_at": datetime.now().isoformat(timespec="seconds"),
    }
    (candidate_dir / "candidate_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "candidate_metrics.json").write_text(json.dumps(out_metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    result = {
        "candidate_id": candidate_id,
        "previous_candidate_id": PREVIOUS_CANDIDATE_ID,
        "metrics": out_metrics,
        "scope_47_type_counts": scope_47["scope_type"].value_counts().to_dict(),
        "rejudge_2396_counts": previous_removed["重新判定结果"].value_counts().to_dict(),
        "formal_metrics_unchanged": [json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8")).get(k) for k in FORMAL_KEYS] == FORMAL_EXPECTED,
    }
    (candidate_dir / "b2a3_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "calculation_log.txt").write_text(
        f"candidate_id={candidate_id}\nstatus=unpublished\nsupersedes={PREVIOUS_CANDIDATE_ID}\nformal_overwritten=no\n",
        encoding="utf-8",
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
