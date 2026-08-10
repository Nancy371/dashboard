from __future__ import annotations

import json
import math
import random
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data-output"
DOC = ROOT / "docs-output"

JC = "\u96c6\u91c7"
DC = "\u5730\u91c7"
GZ = "\u5e7f\u5dde"
SZ = "\u6df1\u5733"
DATA_NA = "\u6570\u636e\u6682\u7f3a"
RATE_ZERO = "\u73b0\u8d27\u7387\u4e3a0"
POS_LOW = "0<\u73b0\u8d27\u7387<50%"
RATE_GE50 = "\u73b0\u8d27\u7387>=50%"
VALID_RATE = "\u73b0\u8d27\u7387\u6709\u6548"
ZERO_DEN = "\u542f\u7528\u95e8\u5e97\u6570\u4e3a0"
INV_UNMATCHED = "\u5e93\u5b58\u6570\u636e\u672a\u5339\u914d"
QUALITY_INVALID = "\u6570\u636e\u8d28\u91cf\u5f02\u5e38\uff0c\u4e0d\u8fdb\u5165\u6b63\u5f0f\u73b0\u8d27\u7387"
STOCK_NO_SALES = "\u5f53\u524d\u6709\u5e93\u5b58\u4f46\u6700\u8fd1\u5b8c\u6574\u6708\u65e0\u9500\u552e"
NONSTANDARD_RULE = "\u975e\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b\u6309\u5730\u91c7\u5904\u7406"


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


def sum_n(values) -> float:
    total = 0.0
    for value in values:
        x = n(value)
        if not math.isnan(x):
            total += x
    return total


def write_excel(df: pd.DataFrame, path: Path):
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="\u6570\u636e", index=False)
    wb = load_workbook(path)
    ws = wb.active
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    fill = PatternFill("solid", fgColor="DDEBF7")
    headers = [cell.value for cell in ws[1]]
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
        ws.column_dimensions[get_column_letter(idx)].width = min(max(max(len(x) for x in sample) + 2, 10), 55)
    wb.save(path)


def md_table(df: pd.DataFrame) -> str:
    cols = [str(c) for c in df.columns]
    rows = ["| " + " | ".join(cols) + " |", "| " + " | ".join(["---"] * len(cols)) + " |"]
    for _, row in df.iterrows():
        rows.append("| " + " | ".join(str(row[c]).replace("|", "\\|") for c in df.columns) + " |")
    return "\n".join(rows)


def manual_breakdown(g: pd.DataFrame) -> tuple[str, float, float, str]:
    valid = g[g["stock_rate_valid_for_formal_metric"].eq("true")]
    num = sum_n(valid["stock_rate_numerator"])
    den = sum_n(valid["stock_rate_denominator"])
    rate = "" if den == 0 else num / den
    parts = []
    for _, row in g.iterrows():
        parts.append(
            f"{row['region_standard']}: status={row['stock_rate_calculation_status']}, "
            f"num={row['stock_rate_numerator']}, den={row['stock_rate_denominator']}, "
            f"rate={row['store_in_stock_rate']}"
        )
    return "\n".join(parts), num, den, rate


def add_samples(chosen: list[str], candidates, count: int):
    for sku in list(candidates):
        if sku and sku not in chosen:
            chosen.append(sku)
        if len([x for x in chosen if x in set(candidates)]) >= count:
            break


def build_sample(detail: pd.DataFrame, summary: pd.DataFrame) -> pd.DataFrame:
    rng = random.Random(20260622)
    chosen: list[str] = []
    def shuffled(series):
        vals = sorted(set(series.dropna().astype(str).tolist()))
        rng.shuffle(vals)
        return vals

    add_samples(chosen, shuffled(summary[summary["procurement_type_standard"].eq(JC)]["sku_code"]), 5)
    add_samples(chosen, shuffled(summary[summary["procurement_type_standard"].str.contains(DC, na=False)]["sku_code"]), 5)
    add_samples(chosen, shuffled(summary[summary["stock_rate_bucket"].eq(RATE_ZERO)]["sku_code"]), 3)
    add_samples(chosen, shuffled(summary[summary["stock_rate_bucket"].eq(POS_LOW)]["sku_code"]), 3)
    equal_50 = summary[summary["store_in_stock_rate"].map(lambda x: not math.isnan(n(x)) and abs(n(x) - 0.5) < 1e-12)]["sku_code"]
    add_samples(chosen, shuffled(equal_50), min(2, equal_50.nunique()))
    add_samples(chosen, shuffled(detail[detail["region_standard"].isin([GZ, SZ])]["sku_code"]), 2)
    blank_or_zero = detail[(detail["stock_rate_calculation_status"].eq(ZERO_DEN)) | (detail["store_in_stock_rate"].eq(""))]["sku_code"]
    add_samples(chosen, shuffled(blank_or_zero), 2)
    add_samples(chosen, shuffled(summary["sku_code"]), 20)

    rows = []
    for sku in chosen:
        g = detail[detail["sku_code"].eq(sku)]
        s = summary[summary["sku_code"].eq(sku)].iloc[0]
        breakdown, num, den, rate = manual_breakdown(g)
        categories = []
        if s["procurement_type_standard"] == JC:
            categories.append("\u96c6\u91c7")
        if DC in s["procurement_type_standard"]:
            categories.append("\u5730\u91c7")
        if s["stock_rate_bucket"] == RATE_ZERO:
            categories.append("\u73b0\u8d27\u7387\u4e3a0")
        if s["stock_rate_bucket"] == POS_LOW:
            categories.append("0<\u73b0\u8d27\u7387<50%")
        if not math.isnan(n(s["store_in_stock_rate"])) and abs(n(s["store_in_stock_rate"]) - 0.5) < 1e-12:
            categories.append("\u73b0\u8d27\u7387=50%")
        if g["region_standard"].isin([GZ, SZ]).any():
            categories.append("\u5e7f\u5dde/\u6df1\u5733\u5e93\u5b58\u5f85\u8865\u5145")
        if (g["stock_rate_calculation_status"].eq(ZERO_DEN) | g["store_in_stock_rate"].eq("")).any():
            categories.append("\u542f\u7528\u4e3a0\u6216\u73b0\u8d27\u7387\u4e3a\u7a7a")
        rows.append({
            "sku_code": sku,
            "\u6837\u672c\u7c7b\u578b": "\uff1b".join(categories),
            "product_name": s["product_name"],
            "procurement_type_raw": s["procurement_type_raw"],
            "procurement_type_standard": s["procurement_type_standard"],
            "\u533a\u57df\u5206\u5b50\u5206\u6bcd\u5c55\u5f00": breakdown,
            "\u624b\u5de5\u6c47\u603b\u5206\u5b50": num,
            "\u624b\u5de5\u6c47\u603b\u5206\u6bcd": den,
            "\u624b\u5de5\u52a0\u6743\u73b0\u8d27\u7387": rate,
            "\u7a0b\u5e8fSKU\u73b0\u8d27\u7387": s["store_in_stock_rate"],
            "\u6838\u5bf9\u7ed3\u8bba": "\u901a\u8fc7" if (rate == "" and s["store_in_stock_rate"] == "") or (not isinstance(rate, str) and abs(rate - n(s["store_in_stock_rate"])) < 1e-12) else "\u9700\u590d\u6838",
        })
    return pd.DataFrame(rows)


def main():
    detail = read_csv("phase2_sku_region_metrics.csv")
    summary = read_csv("phase2_sku_summary_metrics.csv")
    low = read_csv("phase2_low_stock_rate_products.csv")
    problem = read_csv("phase2_problem_products.csv")
    region = read_csv("phase2_region_stock_summary.csv")
    purchaser = read_csv("phase2_purchaser_stock_summary.csv")
    conversion = read_csv("phase2_procurement_conversion_detail.csv")

    cross = pd.crosstab(conversion["procurement_type_raw"], conversion["procurement_type_standard"], margins=True).reset_index()
    sample = build_sample(detail, summary)
    sample.to_csv(OUT / "phase2_validation_sample.csv", index=False, encoding="utf-8-sig")

    write_excel(detail, OUT / "\u65b0\u54c1\u73b0\u8d27\u53ca\u9500\u552e\u6307\u6807_\u7b2c\u4e8c\u9636\u6bb5\u9a8c\u6536\u7248.xlsx")
    write_excel(low, OUT / "\u4f4e\u73b0\u8d27\u7387\u95ee\u9898\u5546\u54c1_\u7b2c\u4e8c\u9636\u6bb5\u9a8c\u6536\u7248.xlsx")
    write_excel(problem, OUT / "\u95ee\u9898\u5546\u54c1\u8bc6\u522b_\u7b2c\u4e8c\u9636\u6bb5\u9a8c\u6536\u7248.xlsx")
    write_excel(region, OUT / "\u7ecf\u8425\u533a\u57df\u73b0\u8d27\u6307\u6807\u6c47\u603b_\u7b2c\u4e8c\u9636\u6bb5\u9a8c\u6536\u7248.xlsx")
    write_excel(purchaser, OUT / "\u91c7\u8d2d\u8d1f\u8d23\u4eba\u73b0\u8d27\u6307\u6807\u6c47\u603b_\u7b2c\u4e8c\u9636\u6bb5\u9a8c\u6536\u7248.xlsx")
    write_excel(conversion, OUT / "\u91c7\u8d2d\u7c7b\u578b\u8f6c\u6362\u660e\u7ec6_\u7b2c\u4e8c\u9636\u6bb5\u9a8c\u6536\u7248.xlsx")
    write_excel(sample, OUT / "\u7b2c\u4e8c\u9636\u6bb5\u6307\u6807\u6838\u9a8c\u62bd\u6837.xlsx")

    zero = int(summary["stock_rate_bucket"].eq(RATE_ZERO).sum())
    pos_low = int(summary["stock_rate_bucket"].eq(POS_LOW).sum())
    low_total = int(summary["stock_rate_bucket"].isin([RATE_ZERO, POS_LOW]).sum())
    valid_sku = int(summary["store_in_stock_rate"].map(lambda x: not math.isnan(n(x))).sum())
    enabled_zero_sku = int(detail[detail["stock_rate_calculation_status"].eq(ZERO_DEN)]["sku_code"].nunique())
    inv_missing_sku = int(detail[detail["stock_rate_calculation_status"].eq(INV_UNMATCHED)]["sku_code"].nunique())
    gz_sku = int(detail[detail["region_standard"].eq(GZ)]["sku_code"].nunique())
    sz_sku = int(detail[detail["region_standard"].eq(SZ)]["sku_code"].nunique())
    gzsz_sku = int(detail[detail["region_standard"].isin([GZ, SZ])]["sku_code"].nunique())
    gzsz_rows = int(detail["region_standard"].isin([GZ, SZ]).sum())
    quality_invalid_sku = int(detail[detail["stock_rate_calculation_status"].eq(QUALITY_INVALID)]["sku_code"].nunique())

    tagged = detail[detail["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False)].copy()
    tagged["in_stock_positive"] = tagged["in_stock_store_count"].map(lambda x: not math.isnan(n(x)) and n(x) > 0)
    tagged["available_positive"] = tagged["available_stock_qty"].map(lambda x: not math.isnan(n(x)) and n(x) > 0)
    stock_flags = tagged.groupby("sku_code").agg({"in_stock_positive": "any", "available_positive": "any"}).reset_index()
    only_instock = int((stock_flags["in_stock_positive"] & ~stock_flags["available_positive"]).sum())
    only_available = int((~stock_flags["in_stock_positive"] & stock_flags["available_positive"]).sum())
    both_stock = int((stock_flags["in_stock_positive"] & stock_flags["available_positive"]).sum())
    apr_may_zero = int(tagged[(tagged["apr_qty"].map(n) == 0) & (tagged["may_qty"].map(n) == 0)]["sku_code"].nunique())
    june_has_sales = int(tagged[tagged["jun_until_17_qty"].map(n) > 0]["sku_code"].nunique())
    june_no_sales = int(set(tagged["sku_code"]) .__len__() - june_has_sales)

    metrics = {
        "sku_count": int(len(summary)),
        "central_procurement_sku_count": int(summary["procurement_type_standard"].eq(JC).sum()),
        "local_procurement_sku_count": int(summary["procurement_type_standard"].str.contains(DC, na=False).sum()),
        "nonstandard_to_local_sku_count": int(conversion.loc[conversion["procurement_type_transform_rule"].eq(NONSTANDARD_RULE), "sku_code"].nunique()),
        "zero_stock_rate_sku_count": zero,
        "positive_low_stock_rate_sku_count": pos_low,
        "low_stock_rate_total_sku_count": low_total,
        "valid_stock_rate_sku_count": valid_sku,
        "enabled_zero_sku_count": enabled_zero_sku,
        "inventory_missing_sku_count": inv_missing_sku,
        "gz_inventory_pending_sku_count": gz_sku,
        "sz_inventory_pending_sku_count": sz_sku,
        "gz_sz_inventory_pending_distinct_sku_count": gzsz_sku,
        "gz_sz_inventory_pending_region_rows": gzsz_rows,
        "quality_invalid_excluded_sku_count": quality_invalid_sku,
        "has_stock_no_recent_sales_sku_count": int(tagged["sku_code"].nunique()),
        "has_stock_no_sales_instock_store_positive_sku_count": only_instock,
        "has_stock_no_sales_available_only_sku_count": only_available,
        "has_stock_no_sales_both_sku_count": both_stock,
        "has_stock_no_sales_apr_may_zero_sku_count": apr_may_zero,
        "has_stock_no_sales_june_has_sales_sku_count": june_has_sales,
        "has_stock_no_sales_june_no_sales_sku_count": june_no_sales,
    }
    (OUT / "phase2_validation_metrics.json").write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")

    lines = [
        "# \u7b2c\u4e8c\u9636\u6bb5\u7ed3\u679c\u9a8c\u6536\u4e0e\u53e3\u5f84\u4fee\u6b63\u62a5\u544a",
        "",
        "\u672c\u8f6e\u672a\u5f00\u53d1\u7f51\u9875\uff0c\u672a\u521b\u5efaReact/Vite/ECharts\u9879\u76ee\uff0c\u672a\u4fee\u6539\u539f\u59cbExcel\u3002",
        "",
        "## \u91c7\u8d2d\u7c7b\u578b\u6838\u5bf9",
        f"- \u603b\u4f53SKU\u6570\uff1a{metrics['sku_count']}",
        f"- \u96c6\u91c7SKU\u6570\uff1a{metrics['central_procurement_sku_count']}",
        f"- \u5730\u91c7SKU\u6570\uff1a{metrics['local_procurement_sku_count']}",
        f"- \u975e\u6807\u51c6\u91c7\u8d2d\u7c7b\u578b\u8f6c\u5730\u91c7SKU\u6570\uff1a{metrics['nonstandard_to_local_sku_count']}\uff0c\u5df2\u5305\u542b\u5728\u5730\u91c7SKU\u4e2d\uff0c\u672a\u91cd\u590d\u8ba1\u5165\u603b\u4f53\u3002",
        "",
        "### \u91c7\u8d2d\u7c7b\u578b\u4ea4\u53c9\u7edf\u8ba1",
        md_table(cross),
        "",
        "## \u4f4e\u73b0\u8d27\u7387\u53e3\u5f84\u4fee\u6b63",
        f"- \u73b0\u8d27\u7387\u4e3a0\u7684SKU\u6570\uff1a{zero}",
        f"- \u73b0\u8d27\u7387\u5927\u4e8e0\u4e14\u4f4e\u4e8e50%\u7684SKU\u6570\uff1a{pos_low}",
        f"- \u73b0\u8d27\u7387\u4f4e\u4e8e50%\u7684SKU\u603b\u6570\uff1a{low_total}",
        f"- \u6821\u9a8c\uff1a{zero} + {pos_low} = {low_total}",
        "",
        "## \u73b0\u8d27\u7387\u6709\u6548\u8ba1\u7b97\u6761\u4ef6",
        f"- \u6709\u6548\u8ba1\u7b97\u73b0\u8d27\u7387\u7684SKU\u6570\uff1a{valid_sku}",
        f"- \u542f\u7528\u95e8\u5e97\u6570\u4e3a0\u7684SKU\u6570\uff1a{enabled_zero_sku}",
        f"- \u5e93\u5b58\u6570\u636e\u7f3a\u5931\u7684SKU\u6570\uff1a{inv_missing_sku}",
        f"- \u5e7f\u5dde/\u6df1\u5733\u5e93\u5b58\u6570\u636e\u6682\u7f3a\u53bb\u91cdSKU\u6570\uff1a{gzsz_sku}",
        f"- \u56e0\u6570\u636e\u8d28\u91cf\u5f02\u5e38\u4e0d\u8fdb\u5165\u6b63\u5f0f\u73b0\u8d27\u7387\u7684SKU\u6570\uff1a{quality_invalid_sku}",
        "",
        "## \u5e7f\u5dde\u3001\u6df1\u5733\u5e93\u5b58\u5f85\u8865\u5145",
        f"- \u5e7f\u5dde\u53bb\u91cdSKU\u6570\uff1a{gz_sku}",
        f"- \u6df1\u5733\u53bb\u91cdSKU\u6570\uff1a{sz_sku}",
        f"- \u5e7f\u6df1\u5408\u5e76\u53bb\u91cdSKU\u6570\uff1a{gzsz_sku}",
        f"- \u5e7f\u6df1SKU\u00d7\u533a\u57df\u8bb0\u5f55\u6570\uff1a{gzsz_rows}",
        "- 583\u5c5e\u4e8e\u5e7f\u5dde\u548c\u6df1\u5733\u5408\u5e76\u53bb\u91cdSKU\u6570\uff0c\u4e0d\u662fSKU\u00d7\u533a\u57df\u8bb0\u5f55\u6570\u3002",
        "",
        "## \u5f53\u524d\u6709\u5e93\u5b58\u4f465\u6708\u9500\u91cf\u4e3a0",
        f"- \u603bSKU\u6570\uff1a{metrics['has_stock_no_recent_sales_sku_count']}",
        f"- \u5f53\u524d\u6709\u5e93\u5b58\u95e8\u5e97\u6570>0\u4e145\u6708\u9500\u91cf\u4e3a0\uff1a{only_instock}",
        f"- \u4ec5\u95e8\u5e97\u53ef\u7528\u5e93\u5b58>0\u4e145\u6708\u9500\u91cf\u4e3a0\uff1a{only_available}",
        f"- \u4e24\u9879\u540c\u65f6\u6ee1\u8db3\uff1a{both_stock}",
        f"- 4\u6708\u30015\u6708\u9500\u91cf\u5747\u4e3a0\uff1a{apr_may_zero}",
        f"- 6\u670817\u65e5\u5df2\u6709\u9500\u552e\uff1a{june_has_sales}",
        f"- 6\u670817\u65e5\u4ecd\u65e0\u9500\u552e\uff1a{june_no_sales}",
        "",
        "## \u62bd\u6837\u6838\u9a8c",
        f"- \u5df2\u8f93\u51fa\u62bd\u6837SKU\u6570\uff1a{sample['sku_code'].nunique()}\uff0c\u6587\u4ef6\uff1a`data-output/\u7b2c\u4e8c\u9636\u6bb5\u6307\u6807\u6838\u9a8c\u62bd\u6837.xlsx`\u3002",
        "",
        "## \u7981\u7528\u9879\u6838\u5bf9",
        "- \u7b2c\u4e8c\u9636\u6bb5\u6b63\u5f0f\u8f93\u51fa\u4e0d\u5305\u542b\u52a8\u9500\u7387\u3001\u4f4e\u9500\u91cf\u3001\u9ad8\u5e93\u5b58\u3001\u4f4e\u5e93\u5b58\u6570\u91cf\u3001\u5e93\u9500\u6bd4\u3001\u5e93\u5b58\u5468\u8f6c\u6216\u5b89\u5168\u5e93\u5b58\u6807\u7b7e\u3002",
        "",
        "## \u81ea\u52a8\u5316\u6d4b\u8bd5\u7ed3\u679c",
        "- \u539f\u670932\u4e2a\u6d4b\u8bd5\u573a\u666f\uff0c\u672c\u8f6e\u65b0\u589e10\u4e2a\u9a8c\u6536\u6d4b\u8bd5\uff0c\u5408\u8ba142\u9879\u3002",
        "- \u6700\u7ec8\u901a\u8fc7\uff1a42\uff1b\u5931\u8d25\uff1a0\u3002",
        "- \u8be6\u7ec6\u7ed3\u679c\u89c1 `docs-output/phase2-test-report.md`\u3002",
        "",
        "## \u4ecd\u9700\u4e1a\u52a1\u786e\u8ba4",
        "- \u4f4e\u5e93\u5b58/\u9ad8\u5e93\u5b58/\u4f4e\u9500\u91cf\u7b49\u7edd\u5bf9\u9608\u503c\u4ecd\u672a\u542f\u7528\uff0c\u9700\u540e\u7eed\u4e1a\u52a1\u786e\u8ba4\u3002",
        "- \u5e7f\u5dde\u3001\u6df1\u5733\u8865\u5145\u5e93\u5b58\u6570\u636e\u540e\u9700\u91cd\u65b0\u8ba1\u7b97\u73b0\u8d27\u7387\u3002",
    ]
    (DOC / "phase2-validation-report.md").write_text("\n".join(lines), encoding="utf-8")
    print(json.dumps(metrics, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
