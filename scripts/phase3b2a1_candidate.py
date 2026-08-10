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
BATCH_ID = "batch_20260622_194831"
FORMAL_METRIC_KEYS = [
    "sku_count",
    "valid_stock_rate_sku_count",
    "zero_stock_rate_sku_count",
    "positive_low_stock_rate_sku_count",
    "low_stock_rate_total_sku_count",
    "has_stock_no_recent_sales_sku_count",
    "gz_sz_inventory_pending_sku_count",
]
FORMAL_EXPECTED = [1388, 1074, 171, 57, 228, 328, 583]
GZ_SZ = {"广州", "深圳"}


def read_csv(name: str) -> pd.DataFrame:
    return pd.read_csv(DATA / name, dtype=str, keep_default_na=False)


def norm_sku(series: pd.Series) -> pd.Series:
    return series.astype(str).str.replace("'", "", regex=False).str.strip()


def to_num(series: pd.Series | None) -> pd.Series:
    if series is None:
        return pd.Series(dtype=float)
    return pd.to_numeric(series, errors="coerce")


def safe_div(num: float, den: float) -> float | None:
    if den is None or pd.isna(den) or den == 0:
        return None
    return float(num) / float(den)


def status_from_rate(rate: float | None) -> str:
    if rate is None or pd.isna(rate):
        return "不可计算"
    if rate == 0:
        return "现货率为0"
    if rate < 0.5:
        return "0<现货率<50%"
    return "现货率>=50%"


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


def add_money_profit_fields(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["gmv"] = to_num(out.get("累计_总销售额")).fillna(0)
    out["gross_profit_amount"] = to_num(out.get("累计_总毛利额")).fillna(0)
    out["gross_margin_numerator"] = out["gross_profit_amount"]
    out["gross_margin_denominator"] = out["gmv"]
    out["gross_margin_rate"] = np.where(out["gmv"] != 0, out["gross_profit_amount"] / out["gmv"], np.nan)
    out["sales_qty_including_yipan"] = to_num(out.get("累计_总销量_含一盘货")).fillna(0)
    out["sales_qty_excluding_yipan"] = to_num(out.get("累计_总销量_剔除一盘货")).fillna(0)
    out["approval_date"] = out.get("approval_date", "").astype(str).str.strip()
    approval_dt = pd.to_datetime(out["approval_date"], errors="coerce")
    out["approval_month"] = approval_dt.dt.strftime("%Y-%m").fillna("")
    out["approval_date_parse_status"] = np.where(out["approval_date"].eq(""), "缺失", np.where(approval_dt.notna(), "正常", "异常"))
    out["gmv_scope_note"] = "GMV为剔除一盘货口径，来源字段：总销售额"
    return out


def compute_effective_region(detail: pd.DataFrame, sales: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    df = detail.copy()
    sales = sales.copy()
    sales["sku_code_norm"] = norm_sku(sales["sku_code"])
    sales["region_standard"] = sales["region_standard"].astype(str)
    sales["qty_ex"] = to_num(sales.get("总销量_剔除一盘货")).fillna(0)
    sales["gmv"] = to_num(sales.get("总销售额")).fillna(0)
    sales_effective = sales.groupby(["sku_code_norm", "region_standard"], as_index=False).agg(
        inferred_sales_qty_excluding_yipan=("qty_ex", "sum"),
        sales_gmv=("gmv", "sum"),
    )
    sales_effective["has_actual_sales"] = (sales_effective["inferred_sales_qty_excluding_yipan"] > 0) | (sales_effective["sales_gmv"] > 0)
    df = df.merge(
        sales_effective[["sku_code_norm", "region_standard", "has_actual_sales", "inferred_sales_qty_excluding_yipan", "sales_gmv"]],
        on=["sku_code_norm", "region_standard"],
        how="left",
    )
    df["has_actual_sales"] = df["has_actual_sales"].fillna(False)
    df["enabled_store_count_num"] = to_num(df.get("enabled_store_count")).fillna(0)
    is_central = df["procurement_type_standard"].eq("集采")
    is_gzsz = df["region_standard"].isin(GZ_SZ)
    inventory_enabled = df["enabled_store_count_num"] > 0
    gzsz_sales_inferred = is_gzsz & df["has_actual_sales"]
    keep_central = (~is_central) | ((~is_gzsz) & inventory_enabled) | (is_central & gzsz_sales_inferred)
    df["effective_region_flag"] = np.where(is_central, keep_central, True)
    df["effective_region_source"] = np.select(
        [
            ~is_central,
            is_central & (~is_gzsz) & inventory_enabled,
            is_central & gzsz_sales_inferred,
            is_central & (~keep_central),
        ],
        ["提报经营区域", "库存启用门店", "广深销售推断", "非有效经营区域"],
        default="非有效经营区域",
    )
    removed = df[is_central & (~df["effective_region_flag"])].copy()
    kept = df[df["effective_region_flag"]].copy()
    return kept, removed


def aggregate_sku(candidate_detail: pd.DataFrame) -> pd.DataFrame:
    keys = ["sku_code_norm"]
    first_cols = [
        "sku_code", "product_name", "specification", "manufacturer", "brand", "purchaser",
        "procurement_type_raw", "procurement_type_standard", "approval_date", "approval_month",
        "formal_analysis_eligible", "gmv_scope_note",
    ]
    first_cols = [c for c in first_cols if c in candidate_detail.columns]
    agg_map: dict[str, Any] = {c: (c, "first") for c in first_cols}
    sum_cols = [
        "gmv", "gross_profit_amount", "sales_qty_including_yipan", "sales_qty_excluding_yipan",
        "jan_qty", "feb_qty", "mar_qty", "apr_qty", "may_qty", "jun_until_17_qty",
    ]
    for c in sum_cols:
        if c in candidate_detail.columns:
            agg_map[c] = (c, "sum")
    sku = candidate_detail.groupby(keys, as_index=False).agg(**agg_map)
    regions = candidate_detail.groupby("sku_code_norm")["region_standard"].agg(lambda x: "、".join(sorted(set(map(str, x)))))
    sku = sku.merge(regions.rename("effective_regions"), on="sku_code_norm", how="left")
    sku["effective_region_count"] = sku["effective_regions"].apply(lambda x: len([v for v in str(x).split("、") if v]))

    valid = candidate_detail[candidate_detail["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")].copy()
    valid["stock_rate_numerator_num"] = to_num(valid.get("stock_rate_numerator")).fillna(0)
    valid["stock_rate_denominator_num"] = to_num(valid.get("stock_rate_denominator")).fillna(0)
    stock = valid.groupby("sku_code_norm", as_index=False).agg(
        stock_rate_numerator=("stock_rate_numerator_num", "sum"),
        stock_rate_denominator=("stock_rate_denominator_num", "sum"),
    )
    stock["store_in_stock_rate"] = np.where(stock["stock_rate_denominator"] != 0, stock["stock_rate_numerator"] / stock["stock_rate_denominator"], np.nan)
    sku = sku.merge(stock, on="sku_code_norm", how="left")
    sku["stock_rate_bucket"] = sku["store_in_stock_rate"].apply(status_from_rate)
    sku["gross_margin_numerator"] = sku["gross_profit_amount"]
    sku["gross_margin_denominator"] = sku["gmv"]
    sku["gross_margin_rate"] = np.where(sku["gmv"] != 0, sku["gross_profit_amount"] / sku["gmv"], np.nan)
    return sku


def grouped_summary(df: pd.DataFrame, group_col: str, name: str) -> pd.DataFrame:
    work = df.copy()
    work[group_col] = work[group_col].replace("", "未填写").fillna("未填写")
    total_gmv = work["gmv"].sum()
    total_gp = work["gross_profit_amount"].sum()
    out = work.groupby(group_col, as_index=False).agg(
        sku_count=("sku_code_norm", "nunique"),
        region_detail_rows=("sku_code_norm", "size"),
        gmv=("gmv", "sum"),
        gross_profit_amount=("gross_profit_amount", "sum"),
        stock_rate_numerator=("stock_rate_numerator", lambda s: to_num(s).sum()),
        stock_rate_denominator=("stock_rate_denominator", lambda s: to_num(s).sum()),
    )
    out["gmv_contribution_rate"] = np.where(total_gmv != 0, out["gmv"] / total_gmv, np.nan)
    out["gross_margin_rate"] = np.where(out["gmv"] != 0, out["gross_profit_amount"] / out["gmv"], np.nan)
    out["gross_profit_contribution_rate"] = np.where(total_gp != 0, out["gross_profit_amount"] / total_gp, np.nan)
    out["group_dimension"] = name
    return out


def compute_candidate_metrics(detail: pd.DataFrame, sku: pd.DataFrame) -> dict[str, Any]:
    valid_sku = sku[sku["stock_rate_denominator"].fillna(0) > 0].copy()
    zero = valid_sku[valid_sku["store_in_stock_rate"].eq(0)]
    positive_low = valid_sku[(valid_sku["store_in_stock_rate"] > 0) & (valid_sku["store_in_stock_rate"] < 0.5)]
    low_total = valid_sku[valid_sku["store_in_stock_rate"] < 0.5]
    work = detail.copy()
    work["in_stock_store_count_num"] = to_num(work.get("in_stock_store_count")).fillna(0)
    work["available_stock_qty_num"] = to_num(work.get("available_stock_qty")).fillna(0)
    work["may_qty_num"] = to_num(work.get("may_qty")).fillna(0)
    may_status = work.get("2026-05_sales_status", "").astype(str)
    has_stock_no_may_sales = work[
        (~work["region_standard"].isin(GZ_SZ))
        & ((work["in_stock_store_count_num"] > 0) | (work["available_stock_qty_num"] > 0))
        & may_status.ne("销售数据未匹配")
        & work["may_qty_num"].eq(0)
    ]["sku_code_norm"].nunique()
    gzsz_pending = work[work["region_standard"].isin(GZ_SZ)]["sku_code_norm"].nunique()
    return {
        "candidate_sku_count": int(sku["sku_code_norm"].nunique()),
        "candidate_region_detail_rows": int(len(detail)),
        "valid_stock_rate_sku_count": int(valid_sku["sku_code_norm"].nunique()),
        "zero_stock_rate_sku_count": int(zero["sku_code_norm"].nunique()),
        "positive_low_stock_rate_sku_count": int(positive_low["sku_code_norm"].nunique()),
        "low_stock_rate_total_sku_count": int(low_total["sku_code_norm"].nunique()),
        "has_stock_no_recent_sales_sku_count": int(has_stock_no_may_sales),
        "gz_sz_inventory_pending_sku_count": int(gzsz_pending),
        "gmv": float(detail["gmv"].sum()),
        "gross_profit_amount": float(detail["gross_profit_amount"].sum()),
        "gross_margin_rate": safe_div(float(detail["gross_profit_amount"].sum()), float(detail["gmv"].sum())),
    }


def mark_legacy_gap_outputs() -> None:
    gap = DOCS / "gmv-excluding-yipan-field-gap.md"
    if gap.exists():
        text = gap.read_text(encoding="utf-8")
        marker = "\n\n## 后续业务口径更正\n\n该字段缺口结论已被后续业务口径更正，不再构成字段缺口，也不再阻止B2A.1候选计算。最终口径为：`总销售额` 统一映射为 `gmv`，且GMV为剔除一盘货口径。\n"
        if "后续业务口径更正" not in text:
            gap.write_text(text + marker, encoding="utf-8")


def write_excel_report(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=name[:31])
    style_workbook(path)


def main() -> None:
    formal_metrics = json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8"))
    formal_values = [formal_metrics.get(k) for k in FORMAL_METRIC_KEYS]
    started_at = datetime.now()
    candidate_id = "candidate_" + started_at.strftime("%Y%m%d_%H%M%S")
    candidate_dir = VERSIONS / candidate_id
    candidate_dir.mkdir(parents=True, exist_ok=False)

    detail = read_csv("phase2_sku_region_metrics.csv")
    sales = read_csv("monthly_sales_cleaned.csv")
    detail["sku_code_norm"] = norm_sku(detail["sku_code"])
    detail = detail[detail["sku_code_norm"].ne("") & detail["sku_code_norm"].str.lower().ne("nan")].copy()
    detail["purchaser"] = detail.get("purchaser", "").replace("", "未填写").fillna("未填写")
    detail = add_money_profit_fields(detail)
    candidate_detail, removed = compute_effective_region(detail, sales)

    for col in ["stock_rate_numerator", "stock_rate_denominator"]:
        if col not in candidate_detail.columns:
            candidate_detail[col] = np.nan

    sku = aggregate_sku(candidate_detail)
    region_summary = grouped_summary(candidate_detail, "region_standard", "经营区域")
    purchaser_summary = grouped_summary(candidate_detail, "purchaser", "采购负责人")
    approval_month_summary = grouped_summary(candidate_detail, "approval_month", "过会月份")
    procurement_summary = grouped_summary(candidate_detail, "procurement_type_standard", "采购类型")
    metrics = compute_candidate_metrics(candidate_detail, sku)

    old_central_rows = int((detail["procurement_type_standard"].eq("集采")).sum())
    new_central_rows = int((candidate_detail["procurement_type_standard"].eq("集采")).sum())
    diff_core = pd.DataFrame([
        {"指标": "正式新品SKU数", "正式版": formal_metrics.get("sku_count"), "候选版": metrics["candidate_sku_count"], "差异": metrics["candidate_sku_count"] - int(formal_metrics.get("sku_count", 0))},
        {"指标": "有效计算现货率SKU数", "正式版": formal_metrics.get("valid_stock_rate_sku_count"), "候选版": metrics["valid_stock_rate_sku_count"], "差异": metrics["valid_stock_rate_sku_count"] - int(formal_metrics.get("valid_stock_rate_sku_count", 0))},
        {"指标": "现货率为0SKU数", "正式版": formal_metrics.get("zero_stock_rate_sku_count"), "候选版": metrics["zero_stock_rate_sku_count"], "差异": metrics["zero_stock_rate_sku_count"] - int(formal_metrics.get("zero_stock_rate_sku_count", 0))},
        {"指标": "0<现货率<50%SKU数", "正式版": formal_metrics.get("positive_low_stock_rate_sku_count"), "候选版": metrics["positive_low_stock_rate_sku_count"], "差异": metrics["positive_low_stock_rate_sku_count"] - int(formal_metrics.get("positive_low_stock_rate_sku_count", 0))},
        {"指标": "低现货率SKU总数", "正式版": formal_metrics.get("low_stock_rate_total_sku_count"), "候选版": metrics["low_stock_rate_total_sku_count"], "差异": metrics["low_stock_rate_total_sku_count"] - int(formal_metrics.get("low_stock_rate_total_sku_count", 0))},
        {"指标": "当前有库存但5月销量为0SKU数", "正式版": formal_metrics.get("has_stock_no_recent_sales_sku_count"), "候选版": metrics["has_stock_no_recent_sales_sku_count"], "差异": metrics["has_stock_no_recent_sales_sku_count"] - int(formal_metrics.get("has_stock_no_recent_sales_sku_count", 0))},
        {"指标": "广深库存待补充SKU数", "正式版": formal_metrics.get("gz_sz_inventory_pending_sku_count"), "候选版": metrics["gz_sz_inventory_pending_sku_count"], "差异": metrics["gz_sz_inventory_pending_sku_count"] - int(formal_metrics.get("gz_sz_inventory_pending_sku_count", 0))},
    ])
    central_diff = pd.DataFrame([
        {"指标": "旧规则集采SKU×区域行数", "数值": old_central_rows},
        {"指标": "新规则保留集采SKU×区域行数", "数值": new_central_rows},
        {"指标": "被移除无效集采SKU×区域行数", "数值": int(len(removed))},
        {"指标": "广深销售推断有效区域行数", "数值": int((candidate_detail["effective_region_source"].eq("广深销售推断")).sum())},
    ])
    gmv_summary = pd.DataFrame([
        {
            "GMV": metrics["gmv"],
            "gross_profit_amount": metrics["gross_profit_amount"],
            "gross_margin_rate": metrics["gross_margin_rate"],
            "gmv_scope_note": "GMV为剔除一盘货口径，来源字段：总销售额",
        }
    ])
    problem_products = candidate_detail[
        candidate_detail.get("overall_issue_level", "").astype(str).isin(["严重", "中等"]) |
        candidate_detail.get("coverage_issue_tags", "").astype(str).ne("") |
        candidate_detail.get("business_issue_tags", "").astype(str).ne("")
    ].copy()
    anomaly = candidate_detail[
        candidate_detail.get("data_quality_tags", "").astype(str).ne("")
    ].copy()

    candidate_detail.to_csv(candidate_dir / "candidate_sku_region_detail.csv", index=False, encoding="utf-8-sig")
    sku.to_csv(candidate_dir / "candidate_sku_summary.csv", index=False, encoding="utf-8-sig")
    region_summary.to_csv(candidate_dir / "candidate_region_summary.csv", index=False, encoding="utf-8-sig")
    purchaser_summary.to_csv(candidate_dir / "candidate_purchaser_summary.csv", index=False, encoding="utf-8-sig")
    approval_month_summary.to_csv(candidate_dir / "candidate_approval_month_summary.csv", index=False, encoding="utf-8-sig")
    procurement_summary.to_csv(candidate_dir / "candidate_procurement_summary.csv", index=False, encoding="utf-8-sig")
    gmv_summary.to_csv(candidate_dir / "candidate_gmv_profit_summary.csv", index=False, encoding="utf-8-sig")
    problem_products.to_csv(candidate_dir / "candidate_problem_products.csv", index=False, encoding="utf-8-sig")
    removed.to_csv(candidate_dir / "removed_invalid_central_regions.csv", index=False, encoding="utf-8-sig")

    manifest = {
        "candidate_id": candidate_id,
        "status": "unpublished",
        "source_batch_id": BATCH_ID,
        "created_at": started_at.isoformat(timespec="seconds"),
        "gmv_mapping": {"raw_field": "总销售额", "standard_field": "gmv", "scope": "剔除一盘货口径"},
        "qty_fields": {
            "sales_qty_including_yipan": "总销量_含一盘货",
            "sales_qty_excluding_yipan": "总销量_剔除一盘货",
        },
        "formal_metrics_before": dict(zip(FORMAL_METRIC_KEYS, formal_values)),
        "outputs": sorted(p.name for p in candidate_dir.iterdir()),
    }
    (candidate_dir / "candidate_metrics.json").write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "candidate_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    (candidate_dir / "calculation_log.txt").write_text(
        "\n".join([
            f"candidate_id={candidate_id}",
            "status=unpublished",
            "GMV raw field=总销售额",
            "GMV standard field=gmv",
            "GMV scope=剔除一盘货口径",
            f"removed_invalid_central_region_rows={len(removed)}",
            "formal data overwritten=no",
        ]),
        encoding="utf-8",
    )

    report_path = DATA / "新增需求候选版本差异对比.xlsx"
    write_excel_report(report_path, {
        "核心指标差异": diff_core,
        "集采有效区域差异": central_diff,
        "被移除集采区域": removed.head(5000),
        "GMV汇总": gmv_summary,
        "GMV贡献占比_区域": region_summary[["region_standard", "gmv", "gmv_contribution_rate"]],
        "毛利率结果_区域": region_summary[["region_standard", "gross_profit_amount", "gross_margin_rate", "gross_profit_contribution_rate"]],
        "采购负责人汇总": purchaser_summary,
        "过会月份汇总": approval_month_summary,
        "明细新增字段核验": candidate_detail[[
            "sku_code", "region_standard", "specification", "manufacturer", "approval_date", "approval_month",
            "gmv", "gross_profit_amount", "gross_margin_rate", "effective_region_flag", "effective_region_source",
        ]].head(5000),
        "数据异常": anomaly.head(5000),
    })

    mark_legacy_gap_outputs()
    formal_after = json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8"))
    formal_after_values = [formal_after.get(k) for k in FORMAL_METRIC_KEYS]
    result = {
        "candidate_id": candidate_id,
        "candidate_dir": str(candidate_dir),
        "metrics": metrics,
        "old_central_rows": old_central_rows,
        "new_central_rows": new_central_rows,
        "removed_invalid_central_region_rows": int(len(removed)),
        "formal_metrics_unchanged": formal_after_values == FORMAL_EXPECTED == formal_values,
        "formal_metrics_after": dict(zip(FORMAL_METRIC_KEYS, formal_after_values)),
        "report_path": str(report_path),
    }
    (candidate_dir / "run_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
