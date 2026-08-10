from __future__ import annotations

import json
import math
from pathlib import Path
from typing import Iterable

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data-output"
DOC = ROOT / "docs-output"
CFG_PATH = ROOT / "config" / "analysis_rules.json"

JC = "\u96c6\u91c7"
DC = "\u5730\u91c7"
DATA_NA = "\u6570\u636e\u6682\u7f3a"
NORMAL = "\u6b63\u5e38"
WATCH = "\u5173\u6ce8"
MEDIUM = "\u4e2d\u7b49"
SEVERE = "\u4e25\u91cd"
GZ = "\u5e7f\u5dde"
SZ = "\u6df1\u5733"
HN = "\u6e56\u5357"

COL_ENABLED = "O2O_\u542f\u7528\u95e8\u5e97\u6570\uff08\u4e0d\u542b\u836f\u673a\u548c\u4ed3\u524d\u5e97\uff09"
COL_OOS = "O2O_\u7f3a\u8d27\u95e8\u5e97\u6570\uff08\u4e0d\u542b\u836f\u673a\u548c\u4ed3\u524d\u5e97\uff09"
COL_PHYSICAL = "\u95e8\u5e97\u73b0\u8d27\u5e93\u5b58"
COL_AVAILABLE = "\u95e8\u5e97\u53ef\u7528\u5e93\u5b58"
COL_QTY = "\u603b\u9500\u91cf_\u5254\u9664\u4e00\u76d8\u8d27"

MONTHS = ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]


def j(name: str) -> str:
    names = {
        "raw_is_jc": "\u539f\u59cb\u503c\u4e3a\u96c6\u91c7",
        "raw_is_dc": "\u539f\u59cb\u503c\u4e3a\u5730\u91c7",
        "nonstandard_to_dc": "\u975e\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b\u6309\u5730\u91c7\u5904\u7406",
        "matched": "\u5df2\u5339\u914d",
        "not_matched": "\u672a\u5339\u914d",
        "has_sales": "\u6709\u9500\u552e",
        "zero_sales": "\u9500\u91cf\u4e3a0",
        "sales_unmatched": "\u9500\u552e\u6570\u636e\u672a\u5339\u914d",
        "rate_zero": "\u73b0\u8d27\u7387\u4e3a0",
        "low_rate": "\u4f4e\u73b0\u8d27\u7387",
        "positive_low_rate": "0<\u73b0\u8d27\u7387<50%",
        "low_rate_total": "\u73b0\u8d27\u7387<50%\u603b\u6570",
        "all_oos": "\u5f53\u524d\u5168\u90e8\u7f3a\u8d27",
        "stock_no_sales": "\u5f53\u524d\u6709\u5e93\u5b58\u4f46\u6700\u8fd1\u5b8c\u6574\u6708\u65e0\u9500\u552e",
        "inventory_pending": "\u5e93\u5b58\u6570\u636e\u5f85\u8865\u5145",
        "inventory_unmatched": "\u5e93\u5b58\u6570\u636e\u672a\u5339\u914d",
        "scope_pending": "\u65b0\u54c1\u94fa\u8d27\u8303\u56f4\u5f85\u786e\u8ba4",
        "sku_empty": "SKU\u7f16\u7801\u4e3a\u7a7a",
        "scope_unresolved": "\u65b0\u54c1\u94fa\u8d27\u8303\u56f4\u65e0\u6cd5\u89e3\u6790",
        "dup_key_fixed": "\u91cd\u590d\u4e1a\u52a1\u4e3b\u952e\u5df2\u4fee\u590d",
        "enabled_lt_oos": "\u542f\u7528\u95e8\u5e97\u6570\u5c0f\u4e8e\u7f3a\u8d27\u95e8\u5e97\u6570",
        "instock_negative": "\u5f53\u524d\u6709\u5e93\u5b58\u95e8\u5e97\u6570\u5c0f\u4e8e0",
        "physical_negative": "\u95e8\u5e97\u73b0\u8d27\u5e93\u5b58\u4e3a\u8d1f",
        "available_negative": "\u95e8\u5e97\u53ef\u7528\u5e93\u5b58\u4e3a\u8d1f",
        "nonstandard_note": "\u539f\u59cb\u91c7\u8d2d\u7c7b\u578b\u975e\u6807\u51c6\uff0c\u5df2\u6309\u5730\u91c7\u5904\u7406",
        "valid_rate": "\u73b0\u8d27\u7387\u6709\u6548",
        "rate_unavailable_region": "\u5e93\u5b58\u533a\u57df\u6570\u636e\u6682\u7f3a",
        "rate_inventory_unmatched": "\u5e93\u5b58\u6570\u636e\u672a\u5339\u914d",
        "rate_zero_denominator": "\u542f\u7528\u95e8\u5e97\u6570\u4e3a0",
        "rate_invalid_numeric": "\u542f\u7528\u6216\u7f3a\u8d27\u95e8\u5e97\u6570\u975e\u6709\u6548\u6570\u503c",
        "rate_quality_invalid": "\u6570\u636e\u8d28\u91cf\u5f02\u5e38\uff0c\u4e0d\u8fdb\u5165\u6b63\u5f0f\u73b0\u8d27\u7387",
    }
    return names[name]


def cfg() -> dict:
    return json.loads(CFG_PATH.read_text(encoding="utf-8"))


def read_csv(name: str) -> pd.DataFrame:
    return pd.read_csv(OUT / name, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def num(v) -> float:
    s = "" if pd.isna(v) else str(v).strip()
    if s in ["", DATA_NA, "nan", "NaN", "None"]:
        return math.nan
    try:
        return float(s)
    except Exception:
        return math.nan


def blank_num(v):
    n = num(v)
    return "" if math.isnan(n) else n


def sum_num(values: Iterable) -> float:
    total = 0.0
    for v in values:
        n = num(v)
        if not math.isnan(n):
            total += n
    return total


def first(values: Iterable) -> str:
    for v in values:
        s = "" if pd.isna(v) else str(v).strip()
        if s:
            return s
    return ""


def join(values: Iterable, sep: str = "\uff1b") -> str:
    out = []
    for v in values:
        s = "" if pd.isna(v) else str(v).strip()
        if s and s not in out:
            out.append(s)
    return sep.join(out)


def level_max(levels: Iterable[str], config: dict) -> str:
    rank = config["business_issue_level_rank"]
    vals = [x for x in levels if x]
    return max(vals, key=lambda x: rank.get(x, 0)) if vals else NORMAL


def proc_standard(raw) -> tuple[str, str]:
    raw = "" if pd.isna(raw) else str(raw).strip()
    if raw == JC:
        return JC, j("raw_is_jc")
    if raw == DC:
        return DC, j("raw_is_dc")
    return DC, j("nonstandard_to_dc")


def qty_col(month: str) -> str:
    return f"{month}_{COL_QTY}"


def match_col(month: str) -> str:
    return f"{month}_sales_match_status"


def get_sales_status(match_status: str, qty) -> str:
    if match_status not in ["matched_zero", "matched_nonzero"]:
        return j("sales_unmatched")
    q = num(qty)
    return j("has_sales") if not math.isnan(q) and q > 0 else j("zero_sales")


def prepare_detail(config: dict) -> pd.DataFrame:
    d = read_csv("sku_region_detail.csv")
    unavailable = set(config["inventory_unavailable_regions"])
    recent = config["recent_full_month"]
    previous = config["recent_full_month_previous"]
    threshold = float(config["low_stock_rate_rule"]["threshold"])

    d["procurement_type_raw"] = d["procurement_type"]
    converted = d["procurement_type_raw"].map(proc_standard)
    d["procurement_type_standard"] = converted.map(lambda x: x[0])
    d["procurement_type_transform_rule"] = converted.map(lambda x: x[1])
    d["formal_analysis_eligible"] = "true"

    d["inventory_data_status"] = d.apply(
        lambda r: DATA_NA if r["region_standard"] in unavailable else (j("matched") if r["inventory_match_status"] in ["matched_zero", "matched_nonzero"] else j("not_matched")),
        axis=1,
    )
    d["enabled_store_count"] = d[COL_ENABLED].map(blank_num)
    d["out_of_stock_store_count"] = d[COL_OOS].map(blank_num)
    d["in_stock_store_count"] = d["current_stock_store_count"].map(blank_num)
    d["physical_stock_qty"] = d[COL_PHYSICAL].map(blank_num)
    d["available_stock_qty"] = d[COL_AVAILABLE].map(blank_num)

    for idx, row in d.iterrows():
        if row["region_standard"] in unavailable:
            for col in ["enabled_store_count", "out_of_stock_store_count", "in_stock_store_count", "physical_stock_qty", "available_stock_qty"]:
                d.at[idx, col] = DATA_NA

    def audit_rate(row):
        den = num(row["enabled_store_count"])
        numerator = num(row["in_stock_store_count"])
        if math.isnan(den) or den == 0 or math.isnan(numerator):
            return ""
        return numerator / den

    def rate_status(row):
        if row["region_standard"] in unavailable:
            return j("rate_unavailable_region")
        if row["inventory_match_status"] not in ["matched_zero", "matched_nonzero"]:
            return j("rate_inventory_unmatched")
        enabled = num(row["enabled_store_count"])
        oos = num(row["out_of_stock_store_count"])
        in_stock = num(row["in_stock_store_count"])
        if math.isnan(enabled) or math.isnan(oos) or math.isnan(in_stock):
            return j("rate_invalid_numeric")
        if enabled == 0:
            return j("rate_zero_denominator")
        if enabled < 0 or oos < 0 or in_stock < 0 or oos > enabled or in_stock > enabled:
            return j("rate_quality_invalid")
        return j("valid_rate")

    d["audit_store_in_stock_rate"] = d.apply(audit_rate, axis=1)
    d["stock_rate_calculation_status"] = d.apply(rate_status, axis=1)
    d["stock_rate_valid_for_formal_metric"] = d["stock_rate_calculation_status"].eq(j("valid_rate")).map(lambda x: "true" if x else "false")
    d["store_in_stock_rate"] = d.apply(lambda r: r["audit_store_in_stock_rate"] if r["stock_rate_valid_for_formal_metric"] == "true" else "", axis=1)
    d["stock_rate_numerator"] = d.apply(lambda r: r["in_stock_store_count"] if r["stock_rate_valid_for_formal_metric"] == "true" else "", axis=1)
    d["stock_rate_denominator"] = d.apply(lambda r: r["enabled_store_count"] if r["stock_rate_valid_for_formal_metric"] == "true" else "", axis=1)

    for m in MONTHS:
        d[f"{m}_sales_status"] = d.apply(lambda r, mm=m: get_sales_status(r.get(match_col(mm), ""), r.get(qty_col(mm), "")), axis=1)
    month_alias = {"2026-01": "jan_qty", "2026-02": "feb_qty", "2026-03": "mar_qty", "2026-04": "apr_qty", "2026-05": "may_qty", "2026-06": "jun_until_17_qty"}
    for m, alias in month_alias.items():
        d[alias] = d[qty_col(m)].map(blank_num)
    d["jan_to_may_qty"] = d[[qty_col(m) for m in MONTHS[:5]]].apply(sum_num, axis=1)
    d["jan_to_jun17_qty"] = d[[qty_col(m) for m in MONTHS]].apply(sum_num, axis=1)
    d["recent_full_month"] = recent
    d["recent_full_month_qty"] = d[qty_col(recent)].map(blank_num)
    d["previous_full_month_qty"] = d[qty_col(previous)].map(blank_num)
    d["may_daily_qty"] = d[qty_col("2026-05")].map(lambda x: "" if math.isnan(num(x)) else num(x) / 31)
    d["jun_until_17_daily_qty"] = d[qty_col("2026-06")].map(lambda x: "" if math.isnan(num(x)) else num(x) / 17)

    business_tags, coverage_tags, quality_tags = [], [], []
    business_levels, coverage_levels, quality_levels = [], [], []
    for _, r in d.iterrows():
        bt, ct, qt = [], [], []
        bl, cl, ql = NORMAL, NORMAL, NORMAL
        region = r["region_standard"]
        inv_ok = r["inventory_match_status"] in ["matched_zero", "matched_nonzero"] and region not in unavailable
        current_stock_judgable = inv_ok and r["stock_rate_calculation_status"] in [j("valid_rate"), j("rate_zero_denominator")]
        enabled = num(r["enabled_store_count"])
        oos = num(r["out_of_stock_store_count"])
        in_stock = num(r["in_stock_store_count"])
        available = num(r["available_stock_qty"])
        physical = num(r["physical_stock_qty"])
        stock_rate = num(r["store_in_stock_rate"])
        may_qty = num(r["recent_full_month_qty"])

        if inv_ok and not math.isnan(enabled) and enabled > 0 and not math.isnan(stock_rate):
            if stock_rate == 0:
                bt.append(j("rate_zero"))
                bl = SEVERE
            elif 0 < stock_rate < threshold:
                bt.append(j("low_rate"))
                bl = level_max([bl, MEDIUM], config)
            if not math.isnan(in_stock) and in_stock == 0:
                bt.append(j("all_oos"))
                bl = SEVERE
        if current_stock_judgable and ((not math.isnan(in_stock) and in_stock > 0) or (not math.isnan(available) and available > 0)):
            if r[f"{recent}_sales_status"] == j("zero_sales"):
                bt.append(j("stock_no_sales"))
                bl = level_max([bl, WATCH], config)

        if region in unavailable:
            ct.append(j("inventory_pending"))
            cl = WATCH
        elif r["inventory_match_status"] == "record_not_found":
            ct.append(j("inventory_unmatched"))
            cl = MEDIUM
        if r[f"{recent}_sales_status"] == j("sales_unmatched"):
            ct.append(j("sales_unmatched"))
            cl = level_max([cl, MEDIUM], config)
        if "\u5f85\u4eba\u5de5\u786e\u8ba4" in str(r.get("scope_parse_status", "")):
            ct.append(j("scope_pending"))
            cl = level_max([cl, WATCH], config)

        if r["procurement_type_transform_rule"] == j("nonstandard_to_dc"):
            qt.append(j("nonstandard_note"))
        if not str(r.get("sku_code", "")).strip():
            qt.append(j("sku_empty"))
            ql = SEVERE
        if "\u65e0\u6cd5" in str(r.get("scope_parse_status", "")):
            qt.append(j("scope_unresolved"))
            ql = level_max([ql, MEDIUM], config)
        if str(r.get("duplicate_fix_note", "")).strip():
            qt.append(j("dup_key_fixed"))
            ql = level_max([ql, MEDIUM], config)
        if not math.isnan(enabled) and not math.isnan(oos) and oos > enabled:
            qt.append(j("enabled_lt_oos"))
            ql = SEVERE
        if not math.isnan(in_stock) and in_stock < 0:
            qt.append(j("instock_negative"))
            ql = SEVERE
        if not math.isnan(physical) and physical < 0:
            qt.append(j("physical_negative"))
            ql = SEVERE
        if not math.isnan(available) and available < 0:
            qt.append(j("available_negative"))
            ql = SEVERE

        business_tags.append(join(bt))
        coverage_tags.append(join(ct))
        quality_tags.append(join(qt))
        business_levels.append(bl)
        coverage_levels.append(cl)
        quality_levels.append(ql)

    d["business_issue_tags"] = business_tags
    d["coverage_issue_tags"] = coverage_tags
    d["data_quality_tags"] = quality_tags
    d["business_issue_level"] = business_levels
    d["coverage_issue_level"] = coverage_levels
    d["data_quality_level"] = quality_levels
    d["overall_issue_level"] = d.apply(lambda r: level_max([r["business_issue_level"], r["coverage_issue_level"], r["data_quality_level"]], config), axis=1)
    def bucket(row):
        rate_value = num(row["store_in_stock_rate"])
        if math.isnan(rate_value):
            return ""
        if rate_value == 0:
            return j("rate_zero")
        if 0 < rate_value < threshold:
            return j("positive_low_rate")
        return "\u73b0\u8d27\u7387>=50%"
    d["stock_rate_bucket"] = d.apply(bucket, axis=1)
    return d


def weighted_rate(nums: Iterable, dens: Iterable):
    den = sum_num(dens)
    return "" if den == 0 else sum_num(nums) / den


def sku_summary(detail: pd.DataFrame, config: dict) -> pd.DataFrame:
    rows = []
    for sku, g in detail.groupby("sku_code", dropna=False):
        row = {
            "sku_code": sku,
            "product_name": first(g["product_name"]),
            "specification": first(g["specification"]),
            "manufacturer": first(g["manufacturer"]),
            "brand": first(g["brand"]),
            "purchaser": join(g["purchaser"]),
            "procurement_type_raw": join(g["procurement_type_raw"]),
            "procurement_type_standard": join(g["procurement_type_standard"]),
            "procurement_type_transform_rule": join(g["procurement_type_transform_rule"]),
            "formal_analysis_eligible": "true",
            "target_region_count": g["region_standard"].nunique(),
            "inventory_matched_region_count": int(g["inventory_match_status"].isin(["matched_zero", "matched_nonzero"]).sum()),
            "enabled_store_count": sum_num(g["stock_rate_denominator"]),
            "in_stock_store_count": sum_num(g["stock_rate_numerator"]),
            "store_in_stock_rate": weighted_rate(g["stock_rate_numerator"], g["stock_rate_denominator"]),
            "jan_qty": sum_num(g["jan_qty"]),
            "feb_qty": sum_num(g["feb_qty"]),
            "mar_qty": sum_num(g["mar_qty"]),
            "apr_qty": sum_num(g["apr_qty"]),
            "may_qty": sum_num(g["may_qty"]),
            "jun_until_17_qty": sum_num(g["jun_until_17_qty"]),
            "jan_to_may_qty": sum_num(g["jan_to_may_qty"]),
            "jan_to_jun17_qty": sum_num(g["jan_to_jun17_qty"]),
            "business_issue_tags": join(g["business_issue_tags"]),
            "coverage_issue_tags": join(g["coverage_issue_tags"]),
            "data_quality_tags": join(g["data_quality_tags"]),
            "business_issue_level": level_max(g["business_issue_level"], config),
            "coverage_issue_level": level_max(g["coverage_issue_level"], config),
            "data_quality_level": level_max(g["data_quality_level"], config),
        }
        row["inventory_coverage_rate"] = row["inventory_matched_region_count"] / row["target_region_count"] if row["target_region_count"] else ""
        rate_value = num(row["store_in_stock_rate"])
        if math.isnan(rate_value):
            row["stock_rate_bucket"] = ""
        elif rate_value == 0:
            row["stock_rate_bucket"] = j("rate_zero")
        elif 0 < rate_value < float(config["low_stock_rate_rule"]["threshold"]):
            row["stock_rate_bucket"] = j("positive_low_rate")
        else:
            row["stock_rate_bucket"] = "\u73b0\u8d27\u7387>=50%"
        row["overall_issue_level"] = level_max([row["business_issue_level"], row["coverage_issue_level"], row["data_quality_level"]], config)
        rows.append(row)
    return pd.DataFrame(rows)


def group_summary(detail: pd.DataFrame, group_cols: list[str], config: dict) -> pd.DataFrame:
    rows = []
    for key, g in detail[detail["formal_analysis_eligible"].eq("true")].groupby(group_cols, dropna=False):
        if not isinstance(key, tuple):
            key = (key,)
        row = dict(zip(group_cols, key))
        row.update({
            "sku_count": g["sku_code"].nunique(dropna=False),
            "region_detail_count": len(g),
            "enabled_store_count": sum_num(g["stock_rate_denominator"]),
            "in_stock_store_count": sum_num(g["stock_rate_numerator"]),
            "store_in_stock_rate": weighted_rate(g["stock_rate_numerator"], g["stock_rate_denominator"]),
            "inventory_matched_region_count": int(g["inventory_match_status"].isin(["matched_zero", "matched_nonzero"]).sum()),
            "inventory_unavailable_region_count": int(g["region_standard"].isin(config["inventory_unavailable_regions"]).sum()),
            "may_qty": sum_num(g["may_qty"]),
            "jun_until_17_qty": sum_num(g["jun_until_17_qty"]),
            "jan_to_jun17_qty": sum_num(g["jan_to_jun17_qty"]),
            "business_issue_sku_count": g.loc[g["business_issue_tags"].ne(""), "sku_code"].nunique(dropna=False),
            "coverage_issue_sku_count": g.loc[g["coverage_issue_tags"].ne(""), "sku_code"].nunique(dropna=False),
            "data_quality_issue_sku_count": g.loc[g["data_quality_tags"].ne(""), "sku_code"].nunique(dropna=False),
        })
        rows.append(row)
    return pd.DataFrame(rows)


def conversion_detail(detail: pd.DataFrame) -> pd.DataFrame:
    return detail[[
        "sku_code", "product_name", "purchaser", "raw_scope", "region_standard",
        "procurement_type_raw", "procurement_type_standard", "procurement_type_transform_rule",
        "formal_analysis_eligible", "data_quality_tags",
    ]].drop_duplicates()


def write_excel(df: pd.DataFrame, path: Path):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="\u6570\u636e", index=False)
    wb = load_workbook(path)
    ws = wb.active
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    fill = PatternFill("solid", fgColor="DDEBF7")
    headers = [c.value for c in ws[1]]
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
    for idx, header in enumerate(headers, start=1):
        h = str(header)
        if "sku" in h.lower() or "SKU" in h:
            for col in ws.iter_cols(min_col=idx, max_col=idx, min_row=2):
                for cell in col:
                    cell.number_format = "@"
        if "rate" in h.lower() or "\u7387" in h:
            for col in ws.iter_cols(min_col=idx, max_col=idx, min_row=2):
                for cell in col:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = "0.00%"
        sample = [h] + [str(v) for v in df.iloc[:200, idx - 1].tolist()]
        ws.column_dimensions[get_column_letter(idx)].width = min(max(max(len(x) for x in sample) + 2, 10), 48)
    wb.save(path)


def write_rule_doc(detail, summary, conversion):
    nonstandard = conversion.loc[conversion["procurement_type_transform_rule"].eq(j("nonstandard_to_dc")), "sku_code"].nunique(dropna=False)
    lines = [
        "# \u7b2c\u4e8c\u9636\u6bb5\u73b0\u8d27\u6307\u6807\u3001\u9500\u552e\u5c55\u793a\u53ca\u95ee\u9898\u8bc6\u522b\u89c4\u5219",
        "",
        "\u672c\u9636\u6bb5\u57fa\u4e8e\u7b2c\u4e00\u9636\u6bb5\u9a8c\u6536\u4fee\u6b63\u540e\u7684CSV\u751f\u6210\uff0c\u672a\u5f00\u53d1\u7f51\u9875\uff0c\u672a\u4fee\u6539\u539f\u59cbExcel\u3002",
        "",
        "## \u91c7\u8d2d\u7c7b\u578b\u6807\u51c6\u5316\u89c4\u5219",
        "- \u539f\u59cb\u503c\u4e3a\u96c6\u91c7\uff1a\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b=\u96c6\u91c7\u3002",
        "- \u539f\u59cb\u503c\u4e3a\u5730\u91c7\uff1a\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b=\u5730\u91c7\u3002",
        "- \u5176\u4ed6\u975e\u6807\u51c6\u503c\uff1a\u7edf\u4e00\u6309\u5730\u91c7\u5904\u7406\uff0c\u4fdd\u7559\u539f\u59cb\u503c\u3002",
        f"- \u975e\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b\u6309\u5730\u91c7\u5904\u7406SKU\u6570\uff1a{nonstandard}",
        "",
        "## SKU\u7edf\u8ba1",
        f"- \u65b0\u54c1SKU\u6570\uff1a{len(summary)}",
        f"- \u96c6\u91c7SKU\u6570\uff1a{int(summary['procurement_type_standard'].eq(JC).sum())}",
        f"- \u5730\u91c7SKU\u6570\uff1a{int(summary['procurement_type_standard'].str.contains(DC, na=False).sum())}",
        f"- \u975e\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b\u8f6c\u5730\u91c7SKU\u6570\uff1a{nonstandard}",
        "",
        "## \u73b0\u8d27\u7387\u8ba1\u7b97\u516c\u5f0f",
        "- \u6709\u5e93\u5b58\u95e8\u5e97\u6570 = \u542f\u7528\u95e8\u5e97\u6570 - \u7f3a\u8d27\u95e8\u5e97\u6570\u3002",
        "- \u73b0\u8d27\u7387 = \u6709\u5e93\u5b58\u95e8\u5e97\u6570 / \u542f\u7528\u95e8\u5e97\u6570\u3002",
        "- \u6c47\u603b\u73b0\u8d27\u7387 = SUM(\u6709\u5e93\u5b58\u95e8\u5e97\u6570) / SUM(\u542f\u7528\u95e8\u5e97\u6570)\uff0c\u7981\u6b62\u7b80\u5355\u5e73\u5747\u3002",
        "- \u73b0\u8d27\u7387=0\u5355\u72ec\u8bb0\u5f55\uff1b0<\u73b0\u8d27\u7387<50%\u5355\u72ec\u8bb0\u5f55\uff1b\u73b0\u8d27\u7387<50%\u603b\u6570\u4e3a\u4e24\u8005\u5408\u8ba1\u53bb\u91cdSKU\u6570\u3002",
        "",
        "## \u5e7f\u5dde\u3001\u6df1\u5733\u5904\u7406",
        "- \u5e93\u5b58\u72b6\u6001\u4e3a\u6570\u636e\u6682\u7f3a\uff0c\u8986\u76d6\u95ee\u9898\u6807\u7b7e\u4e3a\u5e93\u5b58\u6570\u636e\u5f85\u8865\u5145\u3002",
        "- \u4e0d\u53c2\u4e0e\u73b0\u8d27\u7387\u5206\u5b50\u548c\u5206\u6bcd\uff0c\u4e0d\u751f\u6210\u4f4e\u73b0\u8d27\u7387\u3001\u5168\u90e8\u7f3a\u8d27\u6216\u6709\u5e93\u5b58\u65e0\u9500\u552e\u6807\u7b7e\u3002",
        "",
        "## \u9500\u552e\u5c55\u793a\u53e3\u5f84",
        "- \u9ed8\u8ba4\u9500\u91cf\u53e3\u5f84\u4e3a\u603b\u9500\u91cf_\u5254\u9664\u4e00\u76d8\u8d27\u3002",
        "- \u4fdd\u75591\u20146\u6708\u5404\u6708\u9500\u91cf\u30011\u20145\u6708\u7d2f\u8ba1\u30011\u6708\u81f36\u670817\u65e5\u7d2f\u8ba1\u30015\u6708\u65e5\u5747\u548c6\u670817\u65e5\u65e5\u5747\u9500\u91cf\u3002",
        "- \u65e5\u5747\u9500\u91cf\u4ec5\u5c55\u793a\uff0c\u4e0d\u751f\u6210\u4f4e\u9500\u91cf\u95ee\u9898\u3002",
        "",
        "## \u672c\u9636\u6bb5\u672a\u8ba1\u7b97",
        "- \u4e0d\u8ba1\u7b97\u95e8\u5e97\u52a8\u9500\u7387\u3001SKU\u52a8\u9500\u7387\u3001\u533a\u57df\u52a8\u9500\u7387\u3001\u57ce\u5e02\u52a8\u9500\u7387\u3002",
        "- \u4e0d\u542f\u7528\u4f4e\u9500\u91cf\u3001\u9ad8\u5e93\u5b58\u3001\u4f4e\u5e93\u5b58\u6570\u91cf\u3001\u5e93\u5b58\u5468\u8f6c\u3001\u5b89\u5168\u5e93\u5b58\u7b49\u89c4\u5219\u3002",
        "",
        "## \u4ecd\u9700\u4e1a\u52a1\u786e\u8ba4",
        "- \u4f4e\u5e93\u5b58/\u9ad8\u5e93\u5b58/\u4f4e\u9500\u91cf\u7b49\u7edd\u5bf9\u9608\u503c\u5c1a\u672a\u786e\u8ba4\uff0c\u5f53\u524d\u4fdd\u6301\u505c\u7528\u3002",
        "- \u5e7f\u5dde\u3001\u6df1\u5733\u540e\u7eed\u8865\u5145\u5e93\u5b58\u6570\u636e\u540e\u9700\u91cd\u7b97\u73b0\u8d27\u7387\u3002",
    ]
    (DOC / "phase2-stock-and-sales-rules.md").write_text("\n".join(lines), encoding="utf-8")


def main():
    config = cfg()
    detail = prepare_detail(config)
    summary = sku_summary(detail, config)
    low_stock = detail[detail["business_issue_tags"].str.contains(f"{j('rate_zero')}|{j('low_rate')}", regex=True, na=False)].copy()
    problem = detail[(detail["business_issue_tags"].ne("")) | (detail["coverage_issue_tags"].ne("")) | (detail["data_quality_tags"].ne(""))].copy()
    region_summary = group_summary(detail, ["region_standard"], config)
    purchaser_summary = group_summary(detail, ["purchaser"], config)
    conversion = conversion_detail(detail)

    detail.to_csv(OUT / "phase2_sku_region_metrics.csv", index=False, encoding="utf-8-sig")
    summary.to_csv(OUT / "phase2_sku_summary_metrics.csv", index=False, encoding="utf-8-sig")
    low_stock.to_csv(OUT / "phase2_low_stock_rate_products.csv", index=False, encoding="utf-8-sig")
    problem.to_csv(OUT / "phase2_problem_products.csv", index=False, encoding="utf-8-sig")
    region_summary.to_csv(OUT / "phase2_region_stock_summary.csv", index=False, encoding="utf-8-sig")
    purchaser_summary.to_csv(OUT / "phase2_purchaser_stock_summary.csv", index=False, encoding="utf-8-sig")
    conversion.to_csv(OUT / "phase2_procurement_conversion_detail.csv", index=False, encoding="utf-8-sig")

    excel_outputs = {
        "\u65b0\u54c1\u73b0\u8d27\u53ca\u9500\u552e\u6307\u6807_\u7b2c\u4e8c\u9636\u6bb5.xlsx": detail,
        "\u4f4e\u73b0\u8d27\u7387\u95ee\u9898\u5546\u54c1_\u7b2c\u4e8c\u9636\u6bb5.xlsx": low_stock,
        "\u95ee\u9898\u5546\u54c1\u8bc6\u522b_\u7b2c\u4e8c\u9636\u6bb5.xlsx": problem,
        "\u7ecf\u8425\u533a\u57df\u73b0\u8d27\u6307\u6807\u6c47\u603b_\u7b2c\u4e8c\u9636\u6bb5.xlsx": region_summary,
        "\u91c7\u8d2d\u8d1f\u8d23\u4eba\u73b0\u8d27\u6307\u6807\u6c47\u603b_\u7b2c\u4e8c\u9636\u6bb5.xlsx": purchaser_summary,
        "\u91c7\u8d2d\u7c7b\u578b\u8f6c\u6362\u660e\u7ec6_\u7b2c\u4e8c\u9636\u6bb5.xlsx": conversion,
    }
    for filename, df in excel_outputs.items():
        write_excel(df, OUT / filename)

    write_rule_doc(detail, summary, conversion)
    metrics = {
        "sku_count": len(summary),
        "central_procurement_sku_count": int(summary["procurement_type_standard"].eq(JC).sum()),
        "local_procurement_sku_count": int(summary["procurement_type_standard"].str.contains(DC, na=False).sum()),
        "nonstandard_to_local_sku_count": int(conversion.loc[conversion["procurement_type_transform_rule"].eq(j("nonstandard_to_dc")), "sku_code"].nunique(dropna=False)),
        "positive_low_stock_rate_sku_count": int(summary["stock_rate_bucket"].eq(j("positive_low_rate")).sum()),
        "zero_stock_rate_sku_count": int(summary["stock_rate_bucket"].eq(j("rate_zero")).sum()),
        "low_stock_rate_total_sku_count": int(summary["stock_rate_bucket"].isin([j("positive_low_rate"), j("rate_zero")]).sum()),
        "valid_stock_rate_sku_count": int(detail.loc[detail["stock_rate_valid_for_formal_metric"].eq("true"), "sku_code"].nunique(dropna=False)),
        "has_stock_no_recent_sales_sku_count": int(detail.loc[detail["business_issue_tags"].str.contains(j("stock_no_sales"), na=False), "sku_code"].nunique(dropna=False)),
        "gz_sz_inventory_pending_sku_count": int(detail.loc[detail["region_standard"].isin([GZ, SZ]), "sku_code"].nunique(dropna=False)),
        "problem_rows": len(problem),
    }
    (OUT / "phase2_metrics.json").write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(metrics, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
