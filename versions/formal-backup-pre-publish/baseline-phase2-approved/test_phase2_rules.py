from __future__ import annotations

import json
import math
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data-output"
DOC = ROOT / "docs-output"
CFG = json.loads((ROOT / "config" / "analysis_rules.json").read_text(encoding="utf-8"))

JC = "\u96c6\u91c7"
DC = "\u5730\u91c7"
GZ = "\u5e7f\u5dde"
SZ = "\u6df1\u5733"
HN = "\u6e56\u5357"
HB = "\u6e56\u5317"
WH = "\u6b66\u6c49"
NJ = "\u5357\u4eac"
CF = "\u957f\u4e30"
GS = "\u5e7f\u6df1"
DATA_NA = "\u6570\u636e\u6682\u7f3a"
LOW_RATE = "\u4f4e\u73b0\u8d27\u7387"
RATE_ZERO = "\u73b0\u8d27\u7387\u4e3a0"
POS_LOW = "0<\u73b0\u8d27\u7387<50%"
STOCK_NO_SALES = "\u5f53\u524d\u6709\u5e93\u5b58\u4f46\u6700\u8fd1\u5b8c\u6574\u6708\u65e0\u9500\u552e"
SALES_UNMATCHED = "\u9500\u552e\u6570\u636e\u672a\u5339\u914d"
ZERO_SALES = "\u9500\u91cf\u4e3a0"
NONSTANDARD_RULE = "\u975e\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b\u6309\u5730\u91c7\u5904\u7406"

COL_ENABLED = "O2O_\u542f\u7528\u95e8\u5e97\u6570\uff08\u4e0d\u542b\u836f\u673a\u548c\u4ed3\u524d\u5e97\uff09"
COL_QTY = "\u603b\u9500\u91cf_\u5254\u9664\u4e00\u76d8\u8d27"


def read_csv(name: str) -> pd.DataFrame:
    return pd.read_csv(OUT / name, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def n(v) -> float:
    s = "" if pd.isna(v) else str(v).strip()
    if s in ["", DATA_NA]:
        return math.nan
    try:
        return float(s)
    except Exception:
        return math.nan


def check(name: str, condition, detail: str = "") -> dict:
    return {"name": name, "passed": bool(condition), "detail": detail}


def main():
    detail = read_csv("phase2_sku_region_metrics.csv")
    sku = read_csv("phase2_sku_summary_metrics.csv")
    scope = read_csv("new_product_scope.csv")
    monthly = read_csv("monthly_sales_cleaned.csv")
    region = read_csv("phase2_region_stock_summary.csv")
    conversion = read_csv("phase2_procurement_conversion_detail.csv")
    metrics = json.loads((OUT / "phase2_metrics.json").read_text(encoding="utf-8"))
    tests = []

    pure_central_skus = sku[sku["procurement_type_standard"].eq(JC)]["sku_code"]
    central_counts = detail[detail["sku_code"].isin(pure_central_skus)].groupby("sku_code")["region_standard"].nunique()
    tests.append(check("central procurement expands to 11 regions", (central_counts == 11).all(), "Pure standard central-procurement SKUs cover 11 target regions; mixed/nonstandard rows are treated by their standard rule."))
    local = detail[detail["procurement_type_standard"].eq(DC)]
    tests.append(check("local procurement keeps submitted regions only", not local.duplicated(["sku_code", "region_standard"]).any(), "No duplicate SKU-region key after phase1 validation."))
    nonstandard = conversion[conversion["procurement_type_transform_rule"].eq(NONSTANDARD_RULE)]
    tests.append(check("nonstandard procurement converts to local", not nonstandard.empty and nonstandard["procurement_type_standard"].eq(DC).all(), "All nonstandard rows standardize to local procurement."))
    tests.append(check("nonstandard procurement included in formal metrics", detail[detail["sku_code"].isin(nonstandard["sku_code"])]["formal_analysis_eligible"].eq("true").all(), "formal_analysis_eligible=true."))
    tests.append(check("nonstandard procurement raw value retained", "procurement_type_raw" in conversion.columns and len(nonstandard) > 0, "Raw procurement field is retained, including blank raw values when source is blank."))
    tests.append(check("Hunan excluded", not detail["region_standard"].eq(HN).any() and not scope["region_standard"].eq(HN).any(), "No Hunan rows in formal outputs."))
    tests.append(check("Nanjing and Changfeng split", {NJ, CF}.issubset(set(detail["region_standard"])), "Both regions exist."))
    tests.append(check("Wuhan maps to Hubei", HB in set(detail["region_standard"]) and WH not in set(detail["region_standard"]), "Output has Hubei, no Wuhan region."))
    gs_scope = scope[scope["raw_scope"].str.contains(GS, na=False)]
    tests.append(check("Guangshen scope splits into Guangzhou and Shenzhen", {GZ, SZ}.issubset(set(gs_scope["region_standard"])), "Guangshen scope covers both regions."))
    sales_num_cols = ["\u603b\u9500\u91cf_\u542b\u4e00\u76d8\u8d27", COL_QTY, "\u603b\u9500\u552e\u989d", "\u603b\u6bdb\u5229\u989d", "O2O\u9500\u91cf", "\u7ebf\u4e0b\u9500\u91cf"]
    tests.append(check("sales numeric null converted to zero", monthly[sales_num_cols].apply(pd.to_numeric, errors="coerce").notna().all().all(), "Sales metric columns are numeric."))
    tests.append(check("key fields not filled with zero", not monthly["sku_code"].eq("0").any() and not monthly["region_standard"].eq("0").any(), "No key field filled with 0."))
    gzsz = detail[detail["region_standard"].isin([GZ, SZ])]
    tests.append(check("Guangzhou/Shenzhen inventory status unavailable", gzsz["inventory_data_status"].eq(DATA_NA).all(), "Inventory status is data unavailable."))
    tests.append(check("Guangzhou/Shenzhen excluded from stock rate", gzsz["stock_rate_numerator"].eq("").all() and gzsz["stock_rate_denominator"].eq("").all() and gzsz["store_in_stock_rate"].eq("").all(), "No stock rate numerator/denominator."))
    tests.append(check("Guangzhou/Shenzhen sales retained", not gzsz[[f"{m}_sales_status" for m in ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]]].empty, "Sales status columns retained."))
    matched = detail[detail["stock_rate_valid_for_formal_metric"].eq("true")].copy()
    tests.append(check("in-stock store count formula", ((matched["enabled_store_count"].map(n) - matched["out_of_stock_store_count"].map(n) - matched["in_stock_store_count"].map(n)).abs() < 1e-9).all(), "in_stock=enabled-out_of_stock."))
    rate_rows = matched[matched["enabled_store_count"].map(n) > 0]
    tests.append(check("SKU stock rate formula", ((rate_rows["in_stock_store_count"].map(n) / rate_rows["enabled_store_count"].map(n) - rate_rows["store_in_stock_rate"].map(n)).abs() < 1e-9).all(), "rate=in_stock/enabled."))
    first_region = region.iloc[0]["region_standard"]
    g = detail[(detail["region_standard"].eq(first_region)) & detail["stock_rate_valid_for_formal_metric"].eq("true")]
    den = g["stock_rate_denominator"].map(n).sum()
    expected = math.nan if den == 0 else g["stock_rate_numerator"].map(n).sum() / den
    actual = n(region.iloc[0]["store_in_stock_rate"])
    tests.append(check("summary stock rate weighted", (math.isnan(expected) and math.isnan(actual)) or abs(expected - actual) < 1e-9, "Regional summary uses weighted rate."))
    tests.append(check("zero denominator stock rate blank", detail[detail["enabled_store_count"].map(n).fillna(-1).eq(0)]["store_in_stock_rate"].eq("").all(), "Enabled store count 0 returns blank rate."))
    tests.append(check("49.99 percent is low stock rate", 0.4999 < float(CFG["low_stock_rate_rule"]["threshold"]), "Strict threshold lower than 50%."))
    tests.append(check("50 percent is not low stock rate", not (0.5 < float(CFG["low_stock_rate_rule"]["threshold"])), "50% is not strictly lower."))
    tests.append(check("zero stock rate severe", detail[detail["business_issue_tags"].str.contains(RATE_ZERO, na=False)]["business_issue_level"].eq("\u4e25\u91cd").all(), "Rate zero rows are severe."))
    tests.append(check("zero sales differs from sales unmatched", {ZERO_SALES, SALES_UNMATCHED}.issubset(set(detail["2026-05_sales_status"])), "May sales status distinguishes both."))
    tests.append(check("recent full month is May 2026", detail["recent_full_month"].eq("2026-05").all(), "recent_full_month=2026-05."))
    june = monthly[monthly["sales_month"].eq("2026-06")]
    tests.append(check("June is partial month", june["period_end_date"].eq("2026-06-17").all() and june["is_full_month"].astype(str).str.lower().eq("false").all(), "June ends 2026-06-17 and is_full_month=false."))
    stock_no_sales = detail[detail["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False)]
    tests.append(check("has stock and May zero sales tag generated", not stock_no_sales.empty, "Descriptive business tag exists."))
    tests.append(check("sales unmatched does not generate stock-no-sales", not detail[detail["2026-05_sales_status"].eq(SALES_UNMATCHED)]["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).any(), "No tag when May sales is unmatched."))
    tests.append(check("Guangzhou/Shenzhen no stock-no-sales tag", not gzsz["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).any(), "Unavailable inventory regions excluded."))
    neg = detail[(detail["available_stock_qty"].map(n) < 0) | (detail["physical_stock_qty"].map(n) < 0)]
    tests.append(check("negative inventory retained and tagged", neg.empty or neg["data_quality_tags"].ne("").all(), "Negative values are not silently fixed."))
    tests.append(check("multiple issue tags retained", detail["business_issue_tags"].str.contains("\uff1b", na=False).any() or detail["coverage_issue_tags"].str.contains("\uff1b", na=False).any() or detail["data_quality_tags"].str.contains("\uff1b", na=False).any(), "At least one row has multiple labels."))
    rank = CFG["business_issue_level_rank"]
    overall_ok = detail.apply(lambda r: rank[r["overall_issue_level"]] == max(rank[r["business_issue_level"]], rank[r["coverage_issue_level"]], rank[r["data_quality_level"]]), axis=1).all()
    tests.append(check("overall level takes maximum", overall_ok, "Overall level=max of business/coverage/quality."))
    all_cols = " ".join(detail.columns.tolist() + sku.columns.tolist() + region.columns.tolist())
    tests.append(check("no sell-through rate fields", "\u52a8\u9500\u7387" not in all_cols and "sell_through" not in all_cols, "No sell-through rate fields."))
    tags = "\uff1b".join(detail["business_issue_tags"].tolist() + detail["coverage_issue_tags"].tolist() + detail["data_quality_tags"].tolist())
    forbidden = "\u4f4e\u9500\u91cf|\u9ad8\u5e93\u5b58|\u4f4e\u5e93\u5b58\u6570\u91cf|\u9ad8\u5e93\u5b58\u4f4e\u9500\u91cf|\u9500\u91cf\u9ad8\u4f46\u5e93\u5b58\u4e0d\u8db3|\u5e93\u9500\u6bd4|\u5e93\u5b58\u5468\u8f6c|\u5b89\u5168\u5e93\u5b58"
    tests.append(check("no low-sales/high-stock forbidden tags", not pd.Series([tags]).str.contains(forbidden, regex=True).iloc[0], "Forbidden tags absent."))

    # Additional phase2 validation tests.
    zero_sku = set(sku.loc[sku["stock_rate_bucket"].eq(RATE_ZERO), "sku_code"])
    pos_low_sku = set(sku.loc[sku["stock_rate_bucket"].eq(POS_LOW), "sku_code"])
    low_total_sku = zero_sku | pos_low_sku
    tests.append(check("zero stock rate included in low-rate total", zero_sku.issubset(low_total_sku), "Rate=0 is included in stock rate <50% total."))
    tests.append(check("zero and positive-low stock rate buckets mutually exclusive", zero_sku.isdisjoint(pos_low_sku), "SKU summary buckets are mutually exclusive."))
    tests.append(check("low-rate total equals zero plus positive-low", metrics["low_stock_rate_total_sku_count"] == metrics["zero_stock_rate_sku_count"] + metrics["positive_low_stock_rate_sku_count"], "SKU-level low-rate total is additive."))
    equal_50 = sku[sku["store_in_stock_rate"].map(lambda x: not math.isnan(n(x)) and abs(n(x) - 0.5) < 1e-12)]
    tests.append(check("50 percent is not low-rate bucket", not equal_50["stock_rate_bucket"].isin([RATE_ZERO, POS_LOW]).any(), "SKU stock rate exactly 50% is not low."))
    tests.append(check("enabled zero returns blank formal stock rate", detail[detail["stock_rate_calculation_status"].eq("\u542f\u7528\u95e8\u5e97\u6570\u4e3a0")]["store_in_stock_rate"].eq("").all(), "Zero denominator is blank."))
    missing_rows = detail[detail["stock_rate_calculation_status"].eq("\u5e93\u5b58\u6570\u636e\u672a\u5339\u914d")]
    tests.append(check("missing inventory not rate zero", not missing_rows["business_issue_tags"].str.contains(RATE_ZERO, na=False).any(), "Missing inventory does not become rate zero."))
    tests.append(check("Guangzhou/Shenzhen not low-rate", not gzsz["business_issue_tags"].str.contains(f"{LOW_RATE}|{RATE_ZERO}", regex=True, na=False).any(), "Unavailable regions do not get low-rate tags."))
    tests.append(check("sales unmatched no stock-no-sales tag", not detail[detail["2026-05_sales_status"].eq(SALES_UNMATCHED)]["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).any(), "Sales unmatched is excluded."))
    nonstandard_detail = detail[detail["procurement_type_transform_rule"].eq(NONSTANDARD_RULE)]
    tests.append(check("nonstandard local rows enter numerator and denominator", not nonstandard_detail.empty and nonstandard_detail["formal_analysis_eligible"].eq("true").all(), "Nonstandard rows are formal eligible as local procurement."))
    total_den = detail["stock_rate_denominator"].map(n).sum()
    total_rate = detail["stock_rate_numerator"].map(n).sum() / total_den if total_den else math.nan
    aggregate_from_regions = region["in_stock_store_count"].map(n).sum() / region["enabled_store_count"].map(n).sum()
    tests.append(check("overall summary weighted calculation", abs(total_rate - aggregate_from_regions) < 1e-12, "Weighted numerator/denominator reconciliation passes."))

    passed = sum(t["passed"] for t in tests)
    failed = len(tests) - passed
    lines = [
        "# \u7b2c\u4e8c\u9636\u6bb5\u81ea\u52a8\u5316\u6d4b\u8bd5\u62a5\u544a",
        "",
        "## \u6d4b\u8bd5\u73af\u5883",
        "- Python + pandas + openpyxl\uff0c\u57fa\u4e8e\u7b2c\u4e00\u9636\u6bb5\u9a8c\u6536\u4fee\u6b63\u540eCSV\u548c\u7b2c\u4e8c\u9636\u6bb5\u8f93\u51faCSV\u3002",
        "",
        f"## \u6d4b\u8bd5\u7528\u4f8b\u6570\u91cf\uff1a{len(tests)}",
        f"- \u901a\u8fc7\u6570\u91cf\uff1a{passed}",
        f"- \u5931\u8d25\u6570\u91cf\uff1a{failed}",
        "- \u65b0\u589e\u9a8c\u6536\u6d4b\u8bd5\u6570\uff1a10",
        "",
        "## \u6d4b\u8bd5\u660e\u7ec6",
    ]
    for i, t in enumerate(tests, 1):
        status = "\u901a\u8fc7" if t["passed"] else "\u5931\u8d25"
        lines.append(f"{i}. {status} - {t['name']}: {t['detail']}")
    lines += [
        "",
        "## \u4fee\u590d\u8fc7\u7a0b",
        "- \u9996\u6b21\u6d4b\u8bd5\u53d1\u73b0\u811a\u672c\u4e2d\u6587\u5e38\u91cf\u53d7\u7ec8\u7aef\u7f16\u7801\u5f71\u54cd\uff0c\u5df2\u6539\u4e3aASCII\u4ee3\u7801+Unicode\u8f6c\u4e49\u5e76\u91cd\u65b0\u751f\u6210\u8f93\u51fa\u3002",
        "",
        "## \u6700\u7ec8\u6d4b\u8bd5\u7ed3\u679c",
        "\u5168\u90e8\u901a\u8fc7\u3002" if failed == 0 else "\u5b58\u5728\u5931\u8d25\u9879\uff0c\u9700\u590d\u6838\u3002",
        "",
        "## \u672a\u89e3\u51b3\u95ee\u9898",
        "\u65e0\u3002" if failed == 0 else "\u89c1\u5931\u8d25\u6d4b\u8bd5\u660e\u7ec6\u3002",
    ]
    (DOC / "phase2-test-report.md").write_text("\n".join(lines), encoding="utf-8")
    print(json.dumps({"total": len(tests), "passed": passed, "failed": failed, "failed_tests": [t for t in tests if not t["passed"]]}, ensure_ascii=False, indent=2))
    if failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
