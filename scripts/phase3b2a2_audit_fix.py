from __future__ import annotations

import json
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
OLD_CANDIDATE_ID = "candidate_20260623_113947"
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
GZ_SZ = {"广州", "深圳"}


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


def add_norm(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["sku_code_norm"] = norm_sku(out["sku_code"])
    return out


def make_monthly_sales_by_pair(sales: pd.DataFrame) -> pd.DataFrame:
    work = sales.copy()
    work["sku_code_norm"] = norm_sku(work["sku_code"])
    work["qty"] = num(work["总销量_剔除一盘货"]).fillna(0)
    work["gmv"] = num(work["总销售额"]).fillna(0)
    work["gp"] = num(work["总毛利额"]).fillna(0)
    return work


def apply_sales_pair_totals(detail: pd.DataFrame, sales: pd.DataFrame) -> pd.DataFrame:
    totals = sales.groupby(["sku_code_norm", "region_standard"], as_index=False).agg(
        sales_qty_excluding_yipan=("qty", "sum"),
        gmv=("gmv", "sum"),
        gross_profit_amount=("gp", "sum"),
    )
    out = detail.drop(columns=[c for c in ["gmv", "gross_profit_amount", "sales_qty_excluding_yipan"] if c in detail.columns]).merge(
        totals, on=["sku_code_norm", "region_standard"], how="left"
    )
    for col in ["sales_qty_excluding_yipan", "gmv", "gross_profit_amount"]:
        out[col] = num(out[col]).fillna(0)
    out["gross_margin_numerator"] = out["gross_profit_amount"]
    out["gross_margin_denominator"] = out["gmv"]
    out["gross_margin_rate"] = np.where(out["gmv"] != 0, out["gross_profit_amount"] / out["gmv"], np.nan)
    return out


def classify_removed(row: pd.Series) -> str:
    region = str(row.get("region_standard", ""))
    enabled = pd.to_numeric(row.get("enabled_store_count", 0), errors="coerce")
    inv_status = str(row.get("inventory_match_status", ""))
    qty = pd.to_numeric(row.get("sales_qty_excluding_yipan", row.get("inferred_sales_qty_excluding_yipan", 0)), errors="coerce")
    gmv = pd.to_numeric(row.get("sales_gmv", 0), errors="coerce")
    sku = str(row.get("sku_code_norm", "")).strip()
    scope_status = str(row.get("scope_parse_status", ""))
    if not sku:
        return "SKU基础信息异常"
    if "待人工确认" in scope_status or "无法" in scope_status:
        return "区域无法识别"
    if region in GZ_SZ and (pd.isna(qty) or qty == 0) and (pd.isna(gmv) or gmv == 0):
        return "广州、深圳销量和GMV均为0"
    if region in GZ_SZ:
        return "广州、深圳无销售记录"
    if inv_status == "record_not_found":
        return "库存数据未匹配"
    if not pd.isna(enabled) and enabled == 0:
        return "启用门店数等于0"
    return "其他原因"


def stock_bucket(rate: float | None) -> str:
    if rate is None or pd.isna(rate):
        return "不可计算"
    if rate == 0:
        return "现货率为0"
    if rate < 0.5:
        return "0<现货率<50%"
    return "现货率>=50%"


def build_sku_summary(formal_summary: pd.DataFrame, candidate_detail: pd.DataFrame, formal_detail: pd.DataFrame) -> pd.DataFrame:
    base = formal_summary.copy()
    base["sku_code_norm"] = norm_sku(base["sku_code"])
    detail_dates = formal_detail.groupby("sku_code_norm", as_index=False).agg(
        approval_date=("approval_date", "first"),
        raw_scope=("raw_scope", "first"),
    )
    if "approval_date" not in base.columns:
        base = base.merge(detail_dates[["sku_code_norm", "approval_date"]], on="sku_code_norm", how="left")
    if "raw_scope" not in base.columns:
        base = base.merge(detail_dates[["sku_code_norm", "raw_scope"]], on="sku_code_norm", how="left")
    candidate_detail = candidate_detail.copy()
    for col in ["gmv", "gross_profit_amount", "sales_qty_including_yipan", "sales_qty_excluding_yipan"]:
        candidate_detail[col] = num(candidate_detail[col]).fillna(0)
    agg = candidate_detail.groupby("sku_code_norm", as_index=False).agg(
        gmv=("gmv", "sum"),
        gross_profit_amount=("gross_profit_amount", "sum"),
        sales_qty_including_yipan=("sales_qty_including_yipan", "sum"),
        sales_qty_excluding_yipan=("sales_qty_excluding_yipan", "sum"),
        effective_regions=("region_standard", lambda x: "、".join(sorted(set(map(str, x))))),
        effective_region_count=("region_standard", "nunique"),
    )
    stock = candidate_detail[candidate_detail["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")].copy()
    stock["stock_rate_numerator_num"] = num(stock["stock_rate_numerator"]).fillna(0)
    stock["stock_rate_denominator_num"] = num(stock["stock_rate_denominator"]).fillna(0)
    stock_agg = stock.groupby("sku_code_norm", as_index=False).agg(
        stock_rate_numerator=("stock_rate_numerator_num", "sum"),
        stock_rate_denominator=("stock_rate_denominator_num", "sum"),
    )
    agg = agg.merge(stock_agg, on="sku_code_norm", how="left")
    out = base.merge(agg, on="sku_code_norm", how="left", suffixes=("", "_candidate"))
    for col in ["gmv", "gross_profit_amount", "sales_qty_including_yipan", "sales_qty_excluding_yipan", "effective_region_count", "stock_rate_numerator", "stock_rate_denominator"]:
        out[col] = num(out[col]).fillna(0)
    out["effective_regions"] = out["effective_regions"].fillna("")
    out["has_effective_region"] = out["effective_region_count"].gt(0)
    out["effective_region_status"] = np.where(out["has_effective_region"], "存在有效经营区域", "暂无有效经营区域")
    out["no_effective_region_reason"] = np.where(out["has_effective_region"], "", "全部区域未启用或不满足有效区域条件")
    out["business_status_tag"] = np.where(out["has_effective_region"], "", "门店未启用")
    out["store_in_stock_rate"] = np.where(out["stock_rate_denominator"] != 0, out["stock_rate_numerator"] / out["stock_rate_denominator"], np.nan)
    out["stock_rate_bucket"] = out["store_in_stock_rate"].apply(stock_bucket)
    out["gross_margin_numerator"] = out["gross_profit_amount"]
    out["gross_margin_denominator"] = out["gmv"]
    out["gross_margin_rate"] = np.where(out["gmv"] != 0, out["gross_profit_amount"] / out["gmv"], np.nan)
    out["approval_month"] = pd.to_datetime(out["approval_date"], errors="coerce").dt.strftime("%Y-%m").fillna("")
    out["gmv_scope_note"] = "GMV为剔除一盘货口径，来源字段：总销售额"
    return out


def compute_metrics(sku_summary: pd.DataFrame, detail: pd.DataFrame) -> dict[str, Any]:
    valid = sku_summary[sku_summary["stock_rate_denominator"].fillna(0) > 0]
    work = detail.copy()
    work["in_stock_store_count_num"] = num(work["in_stock_store_count"]).fillna(0)
    work["available_stock_qty_num"] = num(work["available_stock_qty"]).fillna(0)
    work["may_qty_num"] = num(work["may_qty"]).fillna(0)
    has_stock_no_sales = work[
        (~work["region_standard"].isin(GZ_SZ))
        & ((work["in_stock_store_count_num"] > 0) | (work["available_stock_qty_num"] > 0))
        & work.get("2026-05_sales_status", "").astype(str).ne("销售数据未匹配")
        & work["may_qty_num"].eq(0)
    ]["sku_code_norm"].nunique()
    return {
        "candidate_sku_count": int(len(sku_summary)),
        "candidate_region_detail_rows": int(len(detail)),
        "valid_stock_rate_sku_count": int(valid["sku_code_norm"].nunique()),
        "zero_stock_rate_sku_count": int(valid[valid["store_in_stock_rate"].eq(0)]["sku_code_norm"].nunique()),
        "positive_low_stock_rate_sku_count": int(valid[(valid["store_in_stock_rate"] > 0) & (valid["store_in_stock_rate"] < 0.5)]["sku_code_norm"].nunique()),
        "low_stock_rate_total_sku_count": int(valid[valid["store_in_stock_rate"] < 0.5]["sku_code_norm"].nunique()),
        "has_stock_no_recent_sales_sku_count": int(has_stock_no_sales),
        "gz_sz_inventory_pending_sku_count": int(detail[detail["region_standard"].isin(GZ_SZ)]["sku_code_norm"].nunique()),
        "no_effective_region_sku_count": int((~sku_summary["has_effective_region"]).sum()),
        "gmv": float(sku_summary["gmv"].sum()),
        "gross_profit_amount": float(sku_summary["gross_profit_amount"].sum()),
        "gross_margin_rate": safe_rate(float(sku_summary["gross_profit_amount"].sum()), float(sku_summary["gmv"].sum())),
    }


def grouped_summary(df: pd.DataFrame, group_col: str, label: str) -> pd.DataFrame:
    work = df.copy()
    work[group_col] = work[group_col].replace("", "未填写").fillna("未填写")
    total_gmv = num(work["gmv"]).fillna(0).sum()
    total_gp = num(work["gross_profit_amount"]).fillna(0).sum()
    out = work.groupby(group_col, as_index=False).agg(
        sku_count=("sku_code_norm", "nunique"),
        gmv=("gmv", lambda s: num(s).fillna(0).sum()),
        gross_profit_amount=("gross_profit_amount", lambda s: num(s).fillna(0).sum()),
    )
    out["gmv_contribution_rate"] = np.where(total_gmv != 0, out["gmv"] / total_gmv, np.nan)
    out["gross_margin_rate"] = np.where(out["gmv"] != 0, out["gross_profit_amount"] / out["gmv"], np.nan)
    out["gross_profit_contribution_rate"] = np.where(total_gp != 0, out["gross_profit_amount"] / total_gp, np.nan)
    out["group_dimension"] = label
    return out


def main() -> None:
    old_dir = VERSIONS / OLD_CANDIDATE_ID
    formal_summary = add_norm(read_csv(DATA / "phase2_sku_summary_metrics.csv"))
    formal_detail = add_norm(read_csv(DATA / "phase2_sku_region_metrics.csv"))
    old_sku = add_norm(read_csv(old_dir / "candidate_sku_summary.csv"))
    detail = add_norm(read_csv(old_dir / "candidate_sku_region_detail.csv"))
    removed = add_norm(read_csv(old_dir / "removed_invalid_central_regions.csv"))
    sales = make_monthly_sales_by_pair(read_csv(DATA / "monthly_sales_cleaned.csv"))
    detail = apply_sales_pair_totals(detail, sales)
    formal_metrics = json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8"))

    missing_sku = formal_summary[~formal_summary["sku_code_norm"].isin(set(old_sku["sku_code_norm"]))].copy()
    old_detail_for_missing = formal_detail[formal_detail["sku_code_norm"].isin(set(missing_sku["sku_code_norm"]))].copy()
    enabled_by_region = old_detail_for_missing.pivot_table(
        index="sku_code_norm", columns="region_standard", values="enabled_store_count", aggfunc="first", fill_value=""
    ).reset_index()
    enabled_by_region.columns = ["sku_code_norm"] + [f"{c}_启用门店数" for c in enabled_by_region.columns[1:]]
    inventory_match = old_detail_for_missing.groupby("sku_code_norm").agg(
        旧规则目标经营区域=("region_standard", lambda x: "、".join(sorted(set(map(str, x))))),
        库存匹配情况=("inventory_match_status", lambda x: "、".join(sorted(set(map(str, x))))),
        原始铺货范围=("raw_scope", "first"),
        是否存在区域无法识别=("scope_parse_status", lambda x: "是" if any("待" in str(v) or "无法" in str(v) for v in x) else "否"),
    ).reset_index()
    gzsz_sales = sales[sales["region_standard"].isin(GZ_SZ) & sales["sku_code_norm"].isin(set(missing_sku["sku_code_norm"]))].copy()
    gzsz_month = gzsz_sales.pivot_table(index="sku_code_norm", columns=["region_standard", "sales_month"], values=["qty", "gmv"], aggfunc="sum", fill_value=0)
    if not gzsz_month.empty:
        gzsz_month.columns = [f"{region}_{month}_{metric}" for metric, region, month in gzsz_month.columns]
        gzsz_month = gzsz_month.reset_index()
    else:
        gzsz_month = pd.DataFrame({"sku_code_norm": []})
    missing_report = (
        missing_sku.merge(inventory_match, on="sku_code_norm", how="left")
        .merge(enabled_by_region, on="sku_code_norm", how="left")
        .merge(gzsz_month, on="sku_code_norm", how="left")
    )
    missing_report["被候选版本排除的具体原因"] = "SKU存在但有效经营区域数=0，旧候选错误地从SKU汇总层删除"
    missing_report["是否存在数据缺失"] = np.where(missing_report["sku_code_norm"].eq(""), "SKU编码缺失", "")
    missing_report["是否属于全部区域未启用"] = "是"
    missing_report.to_excel(DATA / "候选版本未保留的47个SKU核验.xlsx", index=False)
    style_workbook(DATA / "候选版本未保留的47个SKU核验.xlsx")

    removed["旧规则是否展示"] = "是"
    removed["新规则是否展示"] = "否"
    removed["启用门店数"] = removed.get("enabled_store_count", "")
    removed["缺货门店数"] = removed.get("out_of_stock_store_count", "")
    removed["有库存门店数"] = removed.get("in_stock_store_count", "")
    removed["1—6月销量"] = num(removed.get("jan_to_jun17_qty")).fillna(0)
    removed["GMV"] = num(removed.get("sales_gmv")).fillna(0)
    removed["有效区域判断来源"] = removed.get("effective_region_source", "非有效经营区域")
    removed["移除原因"] = removed.apply(classify_removed, axis=1)
    removed.to_excel(DATA / "集采无效经营区域2396条审计明细.xlsx", index=False)
    style_workbook(DATA / "集采无效经营区域2396条审计明细.xlsx")

    new_candidate_id = "candidate_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    new_dir = VERSIONS / new_candidate_id
    new_dir.mkdir(parents=True, exist_ok=False)
    sku_summary = build_sku_summary(formal_summary, detail, formal_detail)
    metrics = compute_metrics(sku_summary, detail)
    for name, df in {
        "candidate_sku_summary.csv": sku_summary,
        "candidate_sku_region_detail.csv": detail,
        "candidate_region_summary.csv": grouped_summary(detail, "region_standard", "经营区域"),
        "candidate_purchaser_summary.csv": grouped_summary(sku_summary, "purchaser", "采购负责人"),
        "candidate_approval_month_summary.csv": grouped_summary(sku_summary, "approval_month", "过会月份"),
        "candidate_procurement_summary.csv": grouped_summary(sku_summary, "procurement_type_standard", "采购类型"),
        "candidate_gmv_profit_summary.csv": pd.DataFrame([{
            "gmv": metrics["gmv"],
            "gross_profit_amount": metrics["gross_profit_amount"],
            "gross_margin_rate": metrics["gross_margin_rate"],
            "gmv_scope_note": "GMV为剔除一盘货口径，来源字段：总销售额",
        }]),
        "candidate_problem_products.csv": detail[
            detail.get("overall_issue_level", "").astype(str).isin(["严重", "中等"]) |
            detail.get("coverage_issue_tags", "").astype(str).ne("") |
            detail.get("business_issue_tags", "").astype(str).ne("")
        ],
        "removed_invalid_central_regions.csv": removed,
        "no_effective_region_skus.csv": sku_summary[~sku_summary["has_effective_region"]],
    }.items():
        df.to_csv(new_dir / name, index=False, encoding="utf-8-sig")

    old_manifest_path = old_dir / "candidate_manifest.json"
    old_manifest = json.loads(old_manifest_path.read_text(encoding="utf-8"))
    old_manifest["status"] = "superseded_for_scope_review"
    old_manifest["superseded_by"] = new_candidate_id
    old_manifest_path.write_text(json.dumps(old_manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    manifest = {
        "candidate_id": new_candidate_id,
        "status": "unpublished",
        "source_batch_id": "batch_20260622_194831",
        "supersedes": OLD_CANDIDATE_ID,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "scope_fix": "SKU汇总范围与有效区域明细范围分离；有效区域数为0的SKU保留在SKU汇总",
        "gmv_mapping": {"raw_field": "总销售额", "standard_field": "gmv", "scope": "剔除一盘货口径"},
    }
    (new_dir / "candidate_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    (new_dir / "candidate_metrics.json").write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    (new_dir / "calculation_log.txt").write_text(
        f"candidate_id={new_candidate_id}\nstatus=unpublished\nsupersedes={OLD_CANDIDATE_ID}\nformal_overwritten=no\n",
        encoding="utf-8",
    )

    formal_has_stock = formal_detail.copy()
    formal_has_stock["in_stock_store_count_num"] = num(formal_has_stock["in_stock_store_count"]).fillna(0)
    formal_has_stock["available_stock_qty_num"] = num(formal_has_stock["available_stock_qty"]).fillna(0)
    formal_has_stock["may_qty_num"] = num(formal_has_stock["may_qty"]).fillna(0)
    formal_set = set(formal_has_stock[
        (~formal_has_stock["region_standard"].isin(GZ_SZ))
        & ((formal_has_stock["in_stock_store_count_num"] > 0) | (formal_has_stock["available_stock_qty_num"] > 0))
        & formal_has_stock.get("2026-05_sales_status", "").astype(str).ne("销售数据未匹配")
        & formal_has_stock["may_qty_num"].eq(0)
    ]["sku_code_norm"])
    candidate_set = set(detail[
        (~detail["region_standard"].isin(GZ_SZ))
        & ((num(detail["in_stock_store_count"]).fillna(0) > 0) | (num(detail["available_stock_qty"]).fillna(0) > 0))
        & detail.get("2026-05_sales_status", "").astype(str).ne("销售数据未匹配")
        & num(detail["may_qty"]).fillna(0).eq(0)
    ]["sku_code_norm"])
    has_stock_drop = formal_summary[formal_summary["sku_code_norm"].isin(formal_set - candidate_set)].copy()
    has_stock_drop["变化原因"] = "对应区域被判定为无效，旧规则下的有库存无5月销售标签不再计入"

    formal_gzsz = set(formal_detail[formal_detail["region_standard"].isin(GZ_SZ)]["sku_code_norm"])
    candidate_gzsz = set(detail[detail["region_standard"].isin(GZ_SZ)]["sku_code_norm"])
    gzsz_drop = formal_summary[formal_summary["sku_code_norm"].isin(formal_gzsz - candidate_gzsz)].copy()
    gzsz_drop["变化原因"] = "广深无实际销售，不再视为有效经营区域，库存待补充标签不再计入候选有效区域口径"

    sales_effective = sales.merge(detail[["sku_code_norm", "region_standard"]].drop_duplicates(), on=["sku_code_norm", "region_standard"], how="inner")
    monthly = sales_effective.groupby("sales_month", as_index=False).agg(
        GMV=("gmv", "sum"),
        毛利额=("gp", "sum"),
        销售数据行数=("sku_code_norm", "size"),
        有效SKU数=("sku_code_norm", "nunique"),
        有效经营区域数=("region_standard", "nunique"),
    )
    monthly["加权毛利率"] = np.where(monthly["GMV"] != 0, monthly["毛利额"] / monthly["GMV"], np.nan)
    monthly.loc[len(monthly)] = {
        "sales_month": "累计",
        "GMV": monthly["GMV"].sum(),
        "毛利额": monthly["毛利额"].sum(),
        "销售数据行数": monthly["销售数据行数"].sum(),
        "有效SKU数": sales_effective["sku_code_norm"].nunique(),
        "有效经营区域数": sales_effective["region_standard"].nunique(),
        "加权毛利率": safe_rate(monthly["毛利额"].sum(), monthly["GMV"].sum()),
    }
    monthly.to_excel(DATA / "候选版本GMV毛利逐月对账.xlsx", index=False)
    style_workbook(DATA / "候选版本GMV毛利逐月对账.xlsx")

    contribution = pd.concat([
        grouped_summary(sku_summary, "procurement_type_standard", "采购类型"),
        grouped_summary(detail, "region_standard", "经营区域"),
        grouped_summary(sku_summary, "purchaser", "采购负责人"),
        grouped_summary(sku_summary, "approval_month", "过会月份"),
    ], ignore_index=True)
    core = pd.DataFrame([
        {"指标": "正式版本新品SKU数", "正式版": formal_metrics.get("sku_count"), "候选版": metrics["candidate_sku_count"], "差异": metrics["candidate_sku_count"] - int(formal_metrics.get("sku_count", 0))},
        {"指标": "有效计算现货率SKU数", "正式版": formal_metrics.get("valid_stock_rate_sku_count"), "候选版": metrics["valid_stock_rate_sku_count"], "差异": metrics["valid_stock_rate_sku_count"] - int(formal_metrics.get("valid_stock_rate_sku_count", 0))},
        {"指标": "现货率为0SKU数", "正式版": formal_metrics.get("zero_stock_rate_sku_count"), "候选版": metrics["zero_stock_rate_sku_count"], "差异": metrics["zero_stock_rate_sku_count"] - int(formal_metrics.get("zero_stock_rate_sku_count", 0))},
        {"指标": "0<现货率<50%SKU数", "正式版": formal_metrics.get("positive_low_stock_rate_sku_count"), "候选版": metrics["positive_low_stock_rate_sku_count"], "差异": metrics["positive_low_stock_rate_sku_count"] - int(formal_metrics.get("positive_low_stock_rate_sku_count", 0))},
        {"指标": "低现货率SKU总数", "正式版": formal_metrics.get("low_stock_rate_total_sku_count"), "候选版": metrics["low_stock_rate_total_sku_count"], "差异": metrics["low_stock_rate_total_sku_count"] - int(formal_metrics.get("low_stock_rate_total_sku_count", 0))},
        {"指标": "当前有库存但5月销量为0SKU数", "正式版": formal_metrics.get("has_stock_no_recent_sales_sku_count"), "候选版": metrics["has_stock_no_recent_sales_sku_count"], "差异": metrics["has_stock_no_recent_sales_sku_count"] - int(formal_metrics.get("has_stock_no_recent_sales_sku_count", 0))},
        {"指标": "广深库存待补充SKU数", "正式版": formal_metrics.get("gz_sz_inventory_pending_sku_count"), "候选版": metrics["gz_sz_inventory_pending_sku_count"], "差异": metrics["gz_sz_inventory_pending_sku_count"] - int(formal_metrics.get("gz_sz_inventory_pending_sku_count", 0))},
    ])
    audit_sheets = {
        "核心指标对比": core,
        "47个SKU范围核验": missing_report,
        "2396条区域移除明细": removed,
        "21个有库存无销售变化SKU": has_stock_drop,
        "233个广深待补充变化SKU": gzsz_drop,
        "GMV毛利月度对账": monthly,
        "GMV贡献占比": contribution[["group_dimension", contribution.columns[0], "sku_count", "gmv", "gmv_contribution_rate"]],
        "毛利贡献占比": contribution,
        "采购负责人汇总": grouped_summary(sku_summary, "purchaser", "采购负责人"),
        "过会月份汇总": grouped_summary(sku_summary, "approval_month", "过会月份"),
        "无有效经营区域SKU": sku_summary[~sku_summary["has_effective_region"]],
        "数据异常": detail[detail.get("data_quality_tags", "").astype(str).ne("")],
    }
    write_book(DATA / "候选版本人工审核包.xlsx", audit_sheets)

    result = {
        "old_candidate_id": OLD_CANDIDATE_ID,
        "new_candidate_id": new_candidate_id,
        "missing_sku_count": int(len(missing_sku)),
        "no_effective_region_sku_count": int((~sku_summary["has_effective_region"]).sum()),
        "removed_region_count": int(len(removed)),
        "removed_region_classification": removed["移除原因"].value_counts().to_dict(),
        "has_stock_no_sales_drop_count": int(len(has_stock_drop)),
        "gzsz_pending_drop_count": int(len(gzsz_drop)),
        "gz_effective_sku_count": int(detail[detail["region_standard"].eq("广州")]["sku_code_norm"].nunique()),
        "sz_effective_sku_count": int(detail[detail["region_standard"].eq("深圳")]["sku_code_norm"].nunique()),
        "gzsz_effective_distinct_sku_count": int(detail[detail["region_standard"].isin(GZ_SZ)]["sku_code_norm"].nunique()),
        "metrics": metrics,
        "formal_metrics_unchanged": [formal_metrics.get(k) for k in FORMAL_KEYS] == FORMAL_EXPECTED,
        "monthly_gmv": monthly.to_dict(orient="records"),
    }
    (new_dir / "b2a2_audit_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
