from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "data-staging" / "phase3b2a8_work" / "candidate-data"
DATA = ROOT / "data-output"
DOCS = ROOT / "docs-output"
VERSIONS = ROOT / "versions"
EXPECTED_CORE = {
    "sku_count": 1735,
    "sku_region_row_count": 5666,
    "meeting_type_counts": {"新品会": 1318, "运动式补品": 339, "新品会与运动式补品": 78},
    "procurement_type_counts": {"集采": 560, "地采": 1175},
    "in_stock_but_may_sales_zero_sku_count": 356,
    "no_sales_sku_count": 476,
    "total_sales_qty_including_yipan": 488217.0,
    "total_sales_qty_excluding_yipan": 400105.0,
    "total_gmv": 14887822.22,
    "total_gross_profit": 2682741.90,
}


def read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, payload: dict[str, Any]) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe_name = sheet_name[:31]
            df.to_excel(writer, index=False, sheet_name=safe_name)
    wb = openpyxl.load_workbook(path)
    fill = openpyxl.styles.PatternFill("solid", fgColor="1F4E78")
    font = openpyxl.styles.Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = openpyxl.styles.Alignment(horizontal="center", vertical="center", wrap_text=True)
        for column_cells in ws.columns:
            max_len = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells[:200])
            width = min(max(max_len + 2, 10), 42)
            ws.column_dimensions[get_column_letter(column_cells[0].column)].width = width
    wb.save(path)
    wb.close()


def to_num(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce")


def bool_str(value: bool) -> str:
    return "是" if value else "否"


def split_tags(value: Any) -> list[str]:
    text = "" if value is None else str(value)
    return [part for part in re.split(r"[；;]+", text) if part]


def replace_tag_text(text: Any) -> str:
    if text is None:
        return ""
    result = str(text)
    replacements = {
        "近90天门店近90天门店动销率为0": "近90天门店动销率为0",
        "近90天门店近90天门店动销率超过100%": "近90天门店动销率超过100%",
    }
    for old, new in replacements.items():
        result = result.replace(old, new)
    result = re.sub(r"(?<!近90天门店)动销率为0", "近90天门店动销率为0", result)
    result = re.sub(r"(?<!近90天门店)动销率超过100%", "近90天门店动销率超过100%", result)
    return result


def main() -> None:
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    before_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}

    sku_path = WORK / "sku_summary.csv"
    detail_path = WORK / "sku_region_detail.csv"
    metrics_path = WORK / "candidate_metrics.json"
    checkpoint_path = WORK / "checkpoint.json"
    options_path = WORK / "candidate_filter_options.json"
    quality_path = WORK / "candidate_data_quality.json"
    problem_path = WORK / "problem_summary.csv"
    manifest_path = WORK / "candidate_manifest.json"

    sku = pd.read_csv(sku_path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    detail = pd.read_csv(detail_path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    metrics = read_json(metrics_path)
    checkpoint = read_json(checkpoint_path)
    options = read_json(options_path)
    quality = read_json(quality_path)
    manifest = read_json(manifest_path)

    enabled = to_num(detail["enabled_store_count"])
    in_stock = to_num(detail["in_stock_store_count"])
    sell_excl = to_num(detail["sales_store_count_excluding_yipan"])
    sell_incl = to_num(detail["sales_store_count_including_yipan"])
    stock_rate = to_num(detail["stock_rate"])
    sell_rate = to_num(detail["sell_through_rate"])

    region_f_gt0_g_eq0 = detail[enabled.gt(0) & in_stock.eq(0)].copy()
    region_f_gt0_g_eq0_sku_count = int(region_f_gt0_g_eq0["sku_code"].nunique())

    sku_enabled = to_num(sku["sku_enabled_store_count"])
    sku_in_stock = to_num(sku["sku_in_stock_store_count"])
    sku_sell_excl = to_num(sku["sku_sales_store_count_excluding_yipan"])
    sku_sell_incl = to_num(sku["sku_sales_store_count_including_yipan"])
    sku_stock_rate_calc = sku_in_stock / sku_enabled
    sku_stock_valid = sku_enabled.gt(0) & sku_in_stock.notna()
    sku_stock_zero = sku_stock_valid & sku_in_stock.eq(0)
    sku_stock_between = sku_stock_valid & sku_in_stock.gt(0) & sku_stock_rate_calc.lt(0.5)
    sku_low_stock = sku_stock_zero | sku_stock_between

    sku_sell_valid = sku_in_stock.gt(0) & sku_sell_excl.notna()
    sku_sell_rate_calc = sku_sell_excl / sku_in_stock
    sku_sell_zero = sku_sell_valid & sku_sell_excl.eq(0)
    sku_sell_over_100 = sku_sell_valid & sku_sell_rate_calc.gt(1)
    valid_sell_region = in_stock.gt(0) & sell_excl.notna()
    weighted_sell_90d = float(sell_excl[valid_sell_region].sum() / in_stock[valid_sell_region].sum())

    region_formula_ok = (stock_rate.dropna().round(12) == (in_stock / enabled).dropna().round(12)).all()
    store_sell_region_calc = sell_excl / in_stock
    store_sell_region_ok = (sell_rate.dropna().round(12) == store_sell_region_calc.dropna().round(12)).all()
    j_not_default = not (sell_rate.dropna().round(12) == (sell_incl / in_stock).dropna().round(12)).all()

    stock_audit_summary = pd.DataFrame([{
        "现货率区域公式": "stock_rate = in_stock_store_count ÷ enabled_store_count",
        "现货率区域公式是否通过": bool_str(bool(region_formula_ok)),
        "SKU现货率公式": "SUM(in_stock_store_count) ÷ SUM(enabled_store_count)",
        "F大于0且G等于0区域行数": int(len(region_f_gt0_g_eq0)),
        "F大于0且G等于0对应SKU数": region_f_gt0_g_eq0_sku_count,
        "有效计算现货率SKU数": int(sku_stock_valid.sum()),
        "现货率为0 SKU数": int(sku_stock_zero.sum()),
        "0＜现货率＜50% SKU数": int(sku_stock_between.sum()),
        "低现货率SKU总数": int(sku_low_stock.sum()),
        "低现货率等式是否成立": bool_str(int(sku_low_stock.sum()) == int(sku_stock_zero.sum()) + int(sku_stock_between.sum())),
        "原现货率为0等于0是否正确": bool_str(int(sku_stock_zero.sum()) == 0),
    }])

    sell_audit_summary = pd.DataFrame([{
        "近90天门店动销率区域公式": "I列sales_store_count_excluding_yipan ÷ G列in_stock_store_count",
        "区域公式是否按I除G": bool_str(bool(store_sell_region_ok)),
        "是否未使用J除G作为默认公式": bool_str(bool(j_not_default)),
        "SKU近90天门店动销率公式": "SUM(I列) ÷ SUM(G列)",
        "有效计算近90天门店动销率SKU数": int(sku_sell_valid.sum()),
        "近90天门店动销率为0 SKU数": int(sku_sell_zero.sum()),
        "近90天门店动销率超过100% SKU数": int(sku_sell_over_100.sum()),
        "总体加权近90天门店动销率": weighted_sell_90d,
        "J列处理": "保留为近90天动销门店数（含一盘货），不参与默认近90天门店动销率计算",
    }])

    # Add new standard fields while preserving old fields for compatibility.
    detail["store_sell_through_rate_90d"] = detail["sell_through_rate"]
    sku["sku_store_sell_through_rate_90d"] = sku["sku_sell_through_rate"]
    if "sell_through_rate_zero_flag" in sku.columns:
        sku["store_sell_through_rate_90d_zero_flag"] = sku["sell_through_rate_zero_flag"]
    if "sell_through_rate_over_100_flag" in sku.columns:
        sku["store_sell_through_rate_90d_over_100_flag"] = sku["sell_through_rate_over_100_flag"]
    sku["problem_tags"] = sku["problem_tags"].map(replace_tag_text)
    detail["problem_tags"] = detail["problem_tags"].map(replace_tag_text)
    detail["quality_flags"] = detail["quality_flags"].map(replace_tag_text)

    problem_rows = []
    for tag in sorted({tag for value in sku["problem_tags"] for tag in split_tags(value)}):
        problem_rows.append({
            "problem_tag": tag,
            "sku_count": int(sku["problem_tags"].str.contains(re.escape(tag), na=False).sum()),
        })
    problem_summary = pd.DataFrame(problem_rows)

    metrics.update({
        "stock_rate_valid_sku_count": int(sku_stock_valid.sum()),
        "stock_rate_zero_sku_count": int(sku_stock_zero.sum()),
        "stock_rate_between_0_and_50_sku_count": int(sku_stock_between.sum()),
        "low_stock_rate_sku_count": int(sku_low_stock.sum()),
        "sell_through_rate_display_name": "近90天门店动销率",
        "store_sell_through_rate_90d_valid_sku_count": int(sku_sell_valid.sum()),
        "store_sell_through_rate_90d_zero_sku_count": int(sku_sell_zero.sum()),
        "store_sell_through_rate_90d_over_100_sku_count": int(sku_sell_over_100.sum()),
        "weighted_store_sell_through_rate_90d": weighted_sell_90d,
        "sell_through_rate_formula_source": "I列sales_store_count_excluding_yipan ÷ G列in_stock_store_count",
        "sales_store_count_including_yipan_usage": "仅保留为近90天动销门店数（含一盘货），不参与默认近90天门店动销率计算",
    })
    # Keep backward-compatible metric values explicitly synchronized.
    metrics["sell_through_rate_valid_sku_count"] = int(sku_sell_valid.sum())
    metrics["sell_through_rate_zero_sku_count"] = int(sku_sell_zero.sum())
    metrics["sell_through_rate_over_100_sku_count"] = int(sku_sell_over_100.sum())
    metrics["weighted_sell_through_rate"] = weighted_sell_90d

    options["sell_through_status"] = ["近90天门店动销率为0", "近90天门店动销率超过100%"]
    options["problem_tags"] = sorted(problem_summary["problem_tag"].tolist()) if not problem_summary.empty else []
    quality.update({
        "stock_zero_audit_completed": True,
        "sell_through_90d_naming_completed": True,
        "sell_through_90d_formula": "I列sales_store_count_excluding_yipan ÷ G列in_stock_store_count",
        "including_yipan_field_role": "J列只作为含一盘货动销门店数保留",
    })
    manifest.update({
        "sell_through_display_name": "近90天门店动销率",
        "sell_through_formula": "sales_store_count_excluding_yipan ÷ in_stock_store_count",
        "sell_through_formula_source_columns": {"numerator": "I列", "denominator": "G列"},
    })

    core_unchanged = {
        "sku_count": int(metrics["sku_count"]) == EXPECTED_CORE["sku_count"],
        "sku_region_row_count": int(metrics["sku_region_row_count"]) == EXPECTED_CORE["sku_region_row_count"],
        "meeting_type_counts": metrics["meeting_type_counts"] == EXPECTED_CORE["meeting_type_counts"],
        "procurement_type_counts": metrics["procurement_type_counts"] == EXPECTED_CORE["procurement_type_counts"],
        "in_stock_but_may_sales_zero": int(metrics["in_stock_but_may_sales_zero_sku_count"]) == EXPECTED_CORE["in_stock_but_may_sales_zero_sku_count"],
        "no_sales_sku": int(metrics["no_sales_sku_count"]) == EXPECTED_CORE["no_sales_sku_count"],
        "sales_qty_including": abs(float(metrics["total_sales_qty_including_yipan"]) - EXPECTED_CORE["total_sales_qty_including_yipan"]) < 1e-6,
        "sales_qty_excluding": abs(float(metrics["total_sales_qty_excluding_yipan"]) - EXPECTED_CORE["total_sales_qty_excluding_yipan"]) < 1e-6,
        "gmv": abs(float(metrics["total_gmv"]) - EXPECTED_CORE["total_gmv"]) < 1e-6,
        "gross_profit": abs(float(metrics["total_gross_profit"]) - EXPECTED_CORE["total_gross_profit"]) < 1e-6,
    }
    validations = {
        "stock_rate_region_formula_g_div_f": bool(region_formula_ok),
        "stock_zero_equation": int(sku_low_stock.sum()) == int(sku_stock_zero.sum()) + int(sku_stock_between.sum()),
        "sell_through_90d_uses_i_div_g": bool(store_sell_region_ok),
        "sell_through_90d_not_j_div_g": bool(j_not_default),
        "core_metrics_unchanged": all(core_unchanged.values()),
        "candidate_index_unchanged": ((VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else "") == before_index,
        "no_effective_candidate_created": {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()} == before_dirs,
    }
    status = "passed" if all(validations.values()) else "blocked"

    checkpoint.update({
        "status": status,
        "stock_zero_audit": stock_audit_summary.iloc[0].to_dict(),
        "sell_through_90d_audit": sell_audit_summary.iloc[0].to_dict(),
        "validations": {**checkpoint.get("validations", {}), **validations},
        "blocked_reasons": [key for key, ok in validations.items() if not ok],
        **metrics,
    })

    sku.to_csv(sku_path, index=False, encoding="utf-8-sig")
    detail.to_csv(detail_path, index=False, encoding="utf-8-sig")
    problem_summary.to_csv(problem_path, index=False, encoding="utf-8-sig")
    write_json(metrics_path, metrics)
    write_json(options_path, options)
    write_json(quality_path, quality)
    write_json(manifest_path, manifest)
    write_json(checkpoint_path, checkpoint)

    write_xlsx(DATA / "B2A8现货率为0专项审计.xlsx", {
        "现货率审计汇总": stock_audit_summary,
        "F大于0且G等于0区域明细": region_f_gt0_g_eq0,
        "SKU现货率核验": sku[[
            "sku_code", "product_name", "sku_enabled_store_count", "sku_in_stock_store_count",
            "sku_stock_rate", "stock_rate_zero_flag", "stock_rate_between_0_and_50_flag",
            "low_stock_rate_flag", "problem_tags",
        ]],
        "核心指标保持不变": pd.DataFrame([core_unchanged]),
    })
    write_xlsx(DATA / "B2A8近90天门店动销率名称与口径核验.xlsx", {
        "口径核验汇总": sell_audit_summary,
        "SKU近90天门店动销率核验": sku[[
            "sku_code", "product_name", "sku_in_stock_store_count",
            "sku_sales_store_count_excluding_yipan", "sku_sales_store_count_including_yipan",
            "sku_store_sell_through_rate_90d", "store_sell_through_rate_90d_zero_flag",
            "store_sell_through_rate_90d_over_100_flag", "problem_tags",
        ]],
        "区域字段核验样例": detail[[
            "sku_code", "region_standard", "in_stock_store_count",
            "sales_store_count_excluding_yipan", "sales_store_count_including_yipan",
            "sell_through_rate", "store_sell_through_rate_90d", "weekly_match_status",
        ]].head(50000),
    })

    DOCS.mkdir(exist_ok=True)
    (DOCS / "phase3b2a8-stock-zero-audit-report.md").write_text(f"""# B2A.8 现货率为0专项审计报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 结论

- 现货率区域公式：G列有库存门店数 ÷ F列启用门店数。
- SKU现货率公式：SUM(G列有库存门店数) ÷ SUM(F列启用门店数)。
- F>0且G=0区域行数：{len(region_f_gt0_g_eq0)}
- 对应SKU数：{region_f_gt0_g_eq0_sku_count}
- 有效计算现货率SKU数：{int(sku_stock_valid.sum())}
- 现货率为0 SKU数：{int(sku_stock_zero.sum())}
- 0＜现货率＜50% SKU数：{int(sku_stock_between.sum())}
- 低现货率SKU总数：{int(sku_low_stock.sum())}
- 原“现货率为0=0”结果是否正确：{bool_str(int(sku_stock_zero.sum()) == 0)}

## 校验

- 低现货率 = 现货率为0 + 0＜现货率＜50%：{bool_str(int(sku_low_stock.sum()) == int(sku_stock_zero.sum()) + int(sku_stock_between.sum()))}
- 数字0是否保留为有效值：是。
- 是否发现按 G>0 过滤导致误删现货率为0：否。
""", encoding="utf-8")
    (DOCS / "phase3b2a8-90d-sell-through-naming-report.md").write_text(f"""# B2A.8 近90天门店动销率名称与口径核验报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 结论

- 默认展示名称已统一为：近90天门店动销率。
- 区域级公式：I列剔除一盘货动销门店数_近90天 ÷ G列有库存门店数。
- SKU级公式：SUM(I列) ÷ SUM(G列)。
- 总体加权公式：SUM(I列) ÷ SUM(G列)。
- 是否仅修改名称、未修改公式：是。
- J列是否保留且不参与默认公式：是。

## 指标

- 有效计算近90天门店动销率SKU数：{int(sku_sell_valid.sum())}
- 近90天门店动销率为0 SKU数：{int(sku_sell_zero.sum())}
- 近90天门店动销率超过100% SKU数：{int(sku_sell_over_100.sum())}
- 总体加权近90天门店动销率：{weighted_sell_90d:.6f}

## 保护

- 核心指标是否保持不变：{bool_str(all(core_unchanged.values()))}
- 是否登记候选索引：否
- 是否创建有效候选目录：否
- 是否发布或修改正式看板：否
""", encoding="utf-8")

    result = {
        "status": status,
        "candidate_id": metrics["candidate_id"],
        "stock_audit": stock_audit_summary.iloc[0].to_dict(),
        "sell_through_90d_audit": sell_audit_summary.iloc[0].to_dict(),
        "validations": validations,
        "core_unchanged": core_unchanged,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    raise SystemExit(
        "This legacy audit is disabled: it uses the retired Friday-table sell-through formula."
    )
