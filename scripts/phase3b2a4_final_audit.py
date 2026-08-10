from __future__ import annotations

import json
import math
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
DOCS = ROOT / "docs-output"
VERSIONS = ROOT / "versions"
CANDIDATE_ID = "candidate_20260623_133452"
PREVIOUS_ID = "candidate_20260623_122615"
SCOPE_LOSS_ID = "candidate_20260623_113947"

REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
EXCLUDE_CF = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京"]
EXCLUDE_HZ_WH = ["成都", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
GZ_SZ = {"广州", "深圳"}
FORMAL_EXPECTED = {
    "sku_count": 1388,
    "valid_stock_rate_sku_count": 1074,
    "zero_stock_rate_sku_count": 171,
    "positive_low_stock_rate_sku_count": 57,
    "low_stock_rate_total_sku_count": 228,
    "has_stock_no_recent_sales_sku_count": 328,
    "gz_sz_inventory_pending_sku_count": 583,
}


def read_csv(path: Path) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def norm_sku(value: Any) -> str:
    return str(value or "").replace("'", "").strip()


def num(value: Any) -> float:
    text = str(value or "").strip()
    if text in {"", "数据暂缺", "nan", "None"}:
        return math.nan
    try:
        return float(text)
    except Exception:
        return math.nan


def num_series(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.replace({"": None, "数据暂缺": None}), errors="coerce")


def split_tokens(text: str) -> list[str]:
    normalized = re.sub(r"[\s,，、/;；]+", "、", text.strip())
    return [token for token in normalized.split("、") if token]


def region_from_token(token: str) -> str | None:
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


def parse_scope(raw_scope: Any) -> dict[str, Any]:
    raw = str(raw_scope or "").strip()
    normalized = re.sub(r"\s+", "", raw).replace("（", "(").replace("）", ")")
    if not normalized:
        return {
            "scope_type": "空白",
            "exclude_subtype": "",
            "normalized_scope": "",
            "target_regions": [],
            "parse_status": "待人工确认",
        }
    if normalized in {"全国", "全国集采"}:
        return {
            "scope_type": "全国",
            "exclude_subtype": "",
            "normalized_scope": "全国",
            "target_regions": REGIONS.copy(),
            "parse_status": "已解析",
        }
    match = re.match(r"^全国\((除|剔)(.+)\)$", normalized)
    if match:
        verb, excluded_text = match.groups()
        excluded = []
        for token in split_tokens(excluded_text):
            region = region_from_token(token)
            if region and region not in excluded:
                excluded.append(region)
        targets = [region for region in REGIONS if region not in excluded]
        if verb == "除" and excluded == ["长丰"]:
            subtype = "全国（除长丰）"
        elif verb == "剔" and excluded == ["长丰"]:
            subtype = "全国（剔长丰）"
        elif verb == "剔" and set(excluded) == {"杭州", "湖北"}:
            subtype = "全国（剔杭州、武汉）"
        else:
            subtype = "其他全国剔除表达"
        return {
            "scope_type": "全国剔除",
            "exclude_subtype": subtype,
            "normalized_scope": f"全国剔除{'、'.join(excluded)}",
            "target_regions": targets,
            "parse_status": "已解析" if excluded else "待人工确认",
        }
    if normalized in {"广深", "广州深圳", "广州、深圳"}:
        return {
            "scope_type": "广深",
            "exclude_subtype": "",
            "normalized_scope": "广深",
            "target_regions": ["广州", "深圳"],
            "parse_status": "已解析",
        }
    parsed = []
    for token in split_tokens(normalized):
        region = region_from_token(token)
        if region and region not in parsed:
            parsed.append(region)
    if parsed:
        return {
            "scope_type": "具体城市",
            "exclude_subtype": "",
            "normalized_scope": "、".join(parsed),
            "target_regions": parsed,
            "parse_status": "已解析",
        }
    return {
        "scope_type": "无法解析",
        "exclude_subtype": "",
        "normalized_scope": normalized,
        "target_regions": [],
        "parse_status": "待人工确认",
    }


def style_workbook(path: Path) -> None:
    wb = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            max_len = 10
            for cell in col[:500]:
                text = "" if cell.value is None else str(cell.value)
                max_len = max(max_len, min(len(text) + 2, 55))
                cell.alignment = Alignment(vertical="top", wrap_text=True)
            ws.column_dimensions[letter].width = max_len
    wb.save(path)


def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, df in sheets.items():
            safe = sheet_name[:31]
            df.to_excel(writer, sheet_name=safe, index=False)
    style_workbook(path)


def load_base() -> dict[str, pd.DataFrame]:
    current_dir = VERSIONS / CANDIDATE_ID
    previous_dir = VERSIONS / PREVIOUS_ID
    loss_dir = VERSIONS / SCOPE_LOSS_ID
    return {
        "candidate_sku": read_csv(current_dir / "candidate_sku_summary.csv"),
        "candidate_detail": read_csv(current_dir / "candidate_sku_region_detail.csv"),
        "previous_sku": read_csv(previous_dir / "candidate_sku_summary.csv"),
        "previous_detail": read_csv(previous_dir / "candidate_sku_region_detail.csv"),
        "removed": read_csv(previous_dir / "removed_invalid_central_regions.csv"),
        "loss_sku": read_csv(loss_dir / "candidate_sku_summary.csv"),
        "formal_sku": read_csv(DATA / "phase2_sku_summary_metrics.csv"),
        "formal_detail": read_csv(DATA / "phase2_sku_region_metrics.csv"),
        "sales": read_csv(DATA / "monthly_sales_cleaned.csv"),
    }


def add_norm(df: pd.DataFrame, col: str = "sku_code") -> pd.DataFrame:
    out = df.copy()
    out["sku_code_norm"] = out[col].map(norm_sku) if col in out.columns else out["sku_code_norm"].map(norm_sku)
    return out


def with_formal_scope(formal_sku: pd.DataFrame, formal_detail: pd.DataFrame) -> pd.DataFrame:
    formal_sku = add_norm(formal_sku)
    formal_detail = add_norm(formal_detail)
    extra = formal_detail.groupby("sku_code_norm", as_index=False).agg(
        raw_scope=("raw_scope", "first"),
        approval_date=("approval_date", "first"),
    )
    if "raw_scope" not in formal_sku.columns:
        formal_sku = formal_sku.merge(extra, on="sku_code_norm", how="left")
    return formal_sku


def missing_47(formal_sku: pd.DataFrame, loss_sku: pd.DataFrame) -> pd.DataFrame:
    loss_set = set(add_norm(loss_sku)["sku_code_norm"])
    out = formal_sku[~formal_sku["sku_code_norm"].isin(loss_set)].copy()
    parsed_rows = []
    for _, row in out.iterrows():
        parsed = parse_scope(row.get("raw_scope", ""))
        parsed_rows.append({
            "sku_code": norm_sku(row.get("sku_code")),
            "sku_code_norm": norm_sku(row.get("sku_code")),
            "product_name": row.get("product_name", ""),
            "specification": row.get("specification", ""),
            "manufacturer": row.get("manufacturer", ""),
            "brand": row.get("brand", ""),
            "purchaser": row.get("purchaser", ""),
            "procurement_type_raw": row.get("procurement_type_raw", ""),
            "procurement_type_standard": row.get("procurement_type_standard", ""),
            "approval_date": row.get("approval_date", ""),
            "raw_scope": row.get("raw_scope", ""),
            "scope_type": parsed["scope_type"],
            "exclude_subtype": parsed["exclude_subtype"] or parsed["scope_type"],
            "normalized_scope": parsed["normalized_scope"],
            "target_regions": "、".join(parsed["target_regions"]),
            "target_region_count": len(parsed["target_regions"]),
            "parse_status": parsed["parse_status"],
        })
    return pd.DataFrame(parsed_rows)


def inspect_blank_scope_rows(blank_47: pd.DataFrame, candidate_detail: pd.DataFrame, formal_detail: pd.DataFrame, sales: pd.DataFrame) -> pd.DataFrame:
    src = ROOT / "data-staging" / "batch_20260622_194831" / "files" / "new_product__新品基础数据.xlsx"
    if not src.exists():
        src = ROOT / "新品基础数据.xlsx"
    wb = load_workbook(src, read_only=False, data_only=True)
    ws = wb["过会通过汇总--仅商品编辑"]
    header_row = 1
    headers = [str(cell.value or "").strip() for cell in ws[header_row]]
    col_map = {name: idx + 1 for idx, name in enumerate(headers) if name}
    sku_col = next((col_map.get(name) for name in ["编码", "SKU编码", "商品编码", "商品id", "sku"] if col_map.get(name)), None)
    city_col = next((col_map.get(name) for name in ["城市", "战区", "经营区域"] if col_map.get(name)), None)
    merged_ranges = list(ws.merged_cells.ranges)
    rows = []
    detail = add_norm(candidate_detail)
    formal_detail = add_norm(formal_detail)
    sales = add_norm(sales)
    for _, item in blank_47.iterrows():
        sku = norm_sku(item["sku_code"])
        excel_row = ""
        raw_values = {}
        city_value = ""
        merged = "否"
        inherit_possible = "否"
        previous_city = ""
        if sku_col:
            for row_idx in range(2, ws.max_row + 1):
                if norm_sku(ws.cell(row_idx, sku_col).value) == sku:
                    excel_row = row_idx
                    raw_values = {h: ws.cell(row_idx, c).value for h, c in col_map.items()}
                    if city_col:
                        city_cell = ws.cell(row_idx, city_col)
                        city_value = "" if city_cell.value is None else str(city_cell.value)
                        merged = "是" if any(city_cell.coordinate in rng for rng in merged_ranges) else "否"
                        previous_city = "" if ws.cell(row_idx - 1, city_col).value is None else str(ws.cell(row_idx - 1, city_col).value)
                        inherit_possible = "是" if not city_value.strip() and previous_city.strip() else "否"
                    break
        inv_regions = "、".join(sorted(set(formal_detail[(formal_detail["sku_code_norm"] == sku) & (formal_detail["inventory_match_status"].ne("record_not_found"))]["region_standard"])))
        sales_regions = "、".join(sorted(set(sales[(sales["sku_code_norm"] == sku) & (num_series(sales["总销售额"]).fillna(0) != 0)]["region_standard"])))
        old_regions = "、".join(sorted(set(formal_detail[formal_detail["sku_code_norm"] == sku]["region_standard"])))
        rows.append({
            **item.to_dict(),
            "excel_row_number": excel_row,
            "scope_cell_raw_value": city_value,
            "related_raw_values_json": json.dumps(raw_values, ensure_ascii=False, default=str),
            "scope_cell_merged": merged,
            "may_inherit_previous_row_scope": inherit_possible,
            "previous_row_scope_value": previous_city,
            "old_version_generated_regions": old_regions,
            "inventory_regions_present": inv_regions,
            "sales_regions_present": sales_regions,
            "audit_conclusion": "源数据铺货范围为空，保留SKU汇总，目标区域待人工确认；不根据库存或销售自动确认范围。",
        })
    return pd.DataFrame(rows)


def audit_removed(removed: pd.DataFrame, candidate_detail: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    removed = add_norm(removed)
    detail = add_norm(candidate_detail)
    declared_pairs = set(zip(detail["sku_code_norm"], detail["region_standard"]))
    rows = []
    for _, row in removed.iterrows():
        sku = row["sku_code_norm"]
        region = row["region_standard"]
        parsed = parse_scope(row.get("raw_scope", ""))
        in_scope = (sku, region) in declared_pairs
        restored_detail = detail[(detail["sku_code_norm"] == sku) & (detail["region_standard"] == region)]
        drow = restored_detail.iloc[0].to_dict() if len(restored_detail) else {}
        enabled = num(drow.get("enabled_store_count", row.get("enabled_store_count", "")))
        inv_status = str(drow.get("inventory_data_status", row.get("inventory_data_status", "")))
        inv_match = str(drow.get("inventory_match_status", row.get("inventory_match_status", "")))
        qty = num(drow.get("sales_qty_excluding_yipan", row.get("sales_qty_excluding_yipan", row.get("1—6月销量", ""))))
        gmv = num(drow.get("gmv", row.get("gmv", row.get("GMV", ""))))
        gp = num(drow.get("gross_profit_amount", row.get("gross_profit_amount", "")))
        if in_scope:
            if not math.isnan(enabled) and enabled == 0:
                reason = "启用门店数为0但属于铺货范围"
            elif inv_match == "record_not_found" or inv_status in {"未匹配", ""}:
                reason = "库存数据未匹配但属于铺货范围"
            elif region in GZ_SZ and (math.isnan(qty) or qty == 0):
                reason = "广深无销量但属于铺货范围"
            else:
                reason = "其他"
            current_status = drow.get("region_business_status", "")
            stock_rate_empty_ok = drow.get("store_in_stock_rate", "") == ""
            low_flag_ok = drow.get("stock_rate_bucket", "") == ""
        else:
            reason = "经营区域不属于原始铺货范围"
            current_status = ""
            stock_rate_empty_ok = True
            low_flag_ok = True
        rows.append({
            "sku_code": row.get("sku_code", ""),
            "sku_code_norm": sku,
            "product_name": row.get("product_name", ""),
            "raw_scope": row.get("raw_scope", ""),
            "normalized_scope": parsed["normalized_scope"],
            "target_regions": "、".join(parsed["target_regions"]),
            "region_standard": region,
            "in_declared_scope": in_scope,
            "rejudge_result": "恢复区域明细" if in_scope else "不在铺货范围内",
            "reason": reason,
            "enabled_store_count": enabled if not math.isnan(enabled) else "",
            "inventory_status": inv_status,
            "sales_qty_excluding_yipan": qty if not math.isnan(qty) else 0,
            "gmv": gmv if not math.isnan(gmv) else 0,
            "gross_profit_amount": gp if not math.isnan(gp) else 0,
            "restore_basis": "经营区域属于原始铺货范围解析结果" if in_scope else "",
            "current_region_business_status": current_status,
            "stock_rate_empty_or_excluded_ok": stock_rate_empty_ok,
            "not_zero_or_low_stock_rate_ok": low_flag_ok,
            "excluded_region_has_sales": (not math.isnan(qty)) and qty != 0,
            "excluded_region_gmv": gmv if not math.isnan(gmv) else 0,
            "excluded_region_gross_profit": gp if not math.isnan(gp) else 0,
        })
    all_rows = pd.DataFrame(rows)
    return all_rows, all_rows[all_rows["in_declared_scope"]].copy(), all_rows[~all_rows["in_declared_scope"]].copy()


def stock_metric_audit(formal_sku: pd.DataFrame, candidate_sku: pd.DataFrame, formal_detail: pd.DataFrame, candidate_detail: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, int]]:
    formal_sku = add_norm(formal_sku)
    candidate_sku = add_norm(candidate_sku)
    formal_detail = add_norm(formal_detail)
    candidate_detail = add_norm(candidate_detail)
    f = formal_sku[["sku_code_norm", "sku_code", "product_name", "store_in_stock_rate", "stock_rate_bucket"]].copy()
    c = candidate_sku[["sku_code_norm", "store_in_stock_rate", "stock_rate_bucket", "stock_rate_numerator", "stock_rate_denominator", "target_regions_new"]].copy()
    merged = f.merge(c, on="sku_code_norm", how="outer", suffixes=("_formal", "_candidate"))
    merged["formal_rate_value"] = merged["store_in_stock_rate_formal"].map(num)
    merged["candidate_rate_value"] = merged["store_in_stock_rate_candidate"].map(num)
    merged["formal_rate_valid"] = merged["formal_rate_value"].map(lambda x: not math.isnan(x))
    merged["candidate_rate_valid"] = merged["candidate_rate_value"].map(lambda x: not math.isnan(x))
    merged["formal_zero"] = merged["formal_rate_valid"] & merged["formal_rate_value"].eq(0)
    merged["candidate_zero"] = merged["candidate_rate_valid"] & merged["candidate_rate_value"].eq(0)
    merged["formal_pos_low"] = merged["formal_rate_valid"] & merged["formal_rate_value"].gt(0) & merged["formal_rate_value"].lt(0.5)
    merged["candidate_pos_low"] = merged["candidate_rate_valid"] & merged["candidate_rate_value"].gt(0) & merged["candidate_rate_value"].lt(0.5)
    merged["formal_low"] = merged["formal_zero"] | merged["formal_pos_low"]
    merged["candidate_low"] = merged["candidate_zero"] | merged["candidate_pos_low"]
    interesting = merged[
        (merged["formal_rate_valid"] & ~merged["candidate_rate_valid"])
        | (merged["formal_zero"] & ~merged["candidate_zero"])
        | (merged["formal_pos_low"] & ~merged["candidate_pos_low"])
        | (merged["formal_low"] & ~merged["candidate_low"])
    ].copy()
    formal_calc = formal_detail[formal_detail["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")].copy()
    cand_calc = candidate_detail[candidate_detail["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")].copy()
    f_regions = formal_calc.groupby("sku_code_norm").agg(
        formal_calc_regions=("region_standard", lambda x: "、".join(sorted(set(x)))),
        formal_numerator=("stock_rate_numerator", lambda s: num_series(s).fillna(0).sum()),
        formal_denominator=("stock_rate_denominator", lambda s: num_series(s).fillna(0).sum()),
    ).reset_index()
    c_regions = cand_calc.groupby("sku_code_norm").agg(
        candidate_calc_regions=("region_standard", lambda x: "、".join(sorted(set(x)))),
        candidate_numerator=("stock_rate_numerator", lambda s: num_series(s).fillna(0).sum()),
        candidate_denominator=("stock_rate_denominator", lambda s: num_series(s).fillna(0).sum()),
    ).reset_index()
    target_regions = candidate_detail.groupby("sku_code_norm").agg(
        candidate_target_regions=("region_standard", lambda x: "、".join(sorted(set(x)))),
    ).reset_index()
    interesting = interesting.merge(f_regions, on="sku_code_norm", how="left").merge(c_regions, on="sku_code_norm", how="left").merge(target_regions, on="sku_code_norm", how="left")
    interesting["change_reason"] = "目标铺货区域范围修正"
    counts = {
        "no_longer_valid": int((merged["formal_rate_valid"] & ~merged["candidate_rate_valid"]).sum()),
        "zero_reduced": int((merged["formal_zero"] & ~merged["candidate_zero"]).sum()),
        "positive_low_reduced": int((merged["formal_pos_low"] & ~merged["candidate_pos_low"]).sum()),
        "low_total_reduced": int((merged["formal_low"] & ~merged["candidate_low"]).sum()),
    }
    return interesting, counts


def gmv_diff_audit(previous_detail: pd.DataFrame, candidate_detail: pd.DataFrame, sales: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
    prev = add_norm(previous_detail)
    cand = add_norm(candidate_detail)
    prev_pairs = set(zip(prev["sku_code_norm"], prev["region_standard"]))
    cand_pairs = set(zip(cand["sku_code_norm"], cand["region_standard"]))
    removed_pairs = prev_pairs - cand_pairs
    sales = add_norm(sales)
    sales["gmv_num"] = num_series(sales["总销售额"]).fillna(0)
    sales["gp_num"] = num_series(sales["总毛利额"]).fillna(0)
    rows = []
    for sku, region in removed_pairs:
        s = sales[(sales["sku_code_norm"] == sku) & (sales["region_standard"] == region)]
        prev_row = prev[(prev["sku_code_norm"] == sku) & (prev["region_standard"] == region)].head(1)
        raw_scope = prev_row.iloc[0].get("raw_scope", "") if len(prev_row) else ""
        parsed = parse_scope(raw_scope)
        if parsed["scope_type"] == "空白":
            reason = "铺货范围为空，暂不纳入区域计算"
        elif region not in parsed["target_regions"]:
            reason = "销售区域不在原始铺货范围内"
        elif "武汉" in str(raw_scope):
            reason = "武汉映射湖北"
        else:
            reason = "其他"
        rows.append({
            "sku_code_norm": sku,
            "region_standard": region,
            "raw_scope": raw_scope,
            "normalized_scope": parsed["normalized_scope"],
            "target_regions": "、".join(parsed["target_regions"]),
            "diff_reason": reason,
            "sales_record_count": int(len(s)),
            "gmv_excluded": float(s["gmv_num"].sum()),
            "gross_profit_excluded": float(s["gp_num"].sum()),
        })
    removed_sales = pd.DataFrame(rows)
    if removed_sales.empty:
        removed_sales = pd.DataFrame(columns=["diff_reason", "gmv_excluded", "gross_profit_excluded", "sales_record_count", "sku_code_norm", "region_standard"])
    summary = removed_sales.groupby("diff_reason", as_index=False).agg(
        sku_count=("sku_code_norm", "nunique"),
        region_count=("region_standard", "nunique"),
        sales_record_count=("sales_record_count", "sum"),
        gmv_excluded=("gmv_excluded", "sum"),
        gross_profit_excluded=("gross_profit_excluded", "sum"),
    )
    prev_gmv = float(num_series(prev["gmv"]).fillna(0).sum())
    prev_gp = float(num_series(prev["gross_profit_amount"]).fillna(0).sum())
    cand_gmv = float(num_series(cand["gmv"]).fillna(0).sum())
    cand_gp = float(num_series(cand["gross_profit_amount"]).fillna(0).sum())
    candidate_pairs = pd.DataFrame(list(cand_pairs), columns=["sku_code_norm", "region_standard"])
    proof = sales.merge(candidate_pairs, on=["sku_code_norm", "region_standard"], how="inner")
    proof_gmv = float(proof["gmv_num"].sum())
    proof_gp = float(proof["gp_num"].sum())
    meta = {
        "previous_gmv": prev_gmv,
        "candidate_gmv": cand_gmv,
        "gmv_change": cand_gmv - prev_gmv,
        "previous_gross_profit": prev_gp,
        "candidate_gross_profit": cand_gp,
        "gross_profit_change": cand_gp - prev_gp,
        "previous_margin": prev_gp / prev_gmv if prev_gmv else None,
        "candidate_margin": cand_gp / cand_gmv if cand_gmv else None,
        "margin_change": (cand_gp / cand_gmv if cand_gmv else 0) - (prev_gp / prev_gmv if prev_gmv else 0),
        "involved_sku_count": int(removed_sales["sku_code_norm"].nunique()),
        "involved_region_count": int(removed_sales["region_standard"].nunique()),
        "involved_sales_record_count": int(removed_sales["sales_record_count"].sum()),
        "proof_candidate_gmv_from_sales": proof_gmv,
        "proof_candidate_gross_profit_from_sales": proof_gp,
        "proof_gmv_matches": abs(proof_gmv - cand_gmv) < 0.01,
        "proof_gp_matches": abs(proof_gp - cand_gp) < 0.01,
    }
    return removed_sales, summary, meta


def summary_tables(candidate_sku: pd.DataFrame, candidate_detail: pd.DataFrame) -> dict[str, pd.DataFrame]:
    sku = add_norm(candidate_sku)
    detail = add_norm(candidate_detail)
    def group(df: pd.DataFrame, col: str) -> pd.DataFrame:
        return df.assign(**{col: df[col].replace("", "未填写")}).groupby(col, as_index=False).agg(
            sku_count=("sku_code_norm", "nunique"),
            detail_rows=("sku_code_norm", "size") if col in detail.columns else ("sku_code_norm", "size"),
            gmv=("gmv", lambda s: num_series(s).fillna(0).sum()),
            gross_profit_amount=("gross_profit_amount", lambda s: num_series(s).fillna(0).sum()),
        )
    return {
        "采购负责人汇总": group(sku, "purchaser"),
        "过会月份汇总": group(sku, "approval_month"),
        "区域业务状态汇总": detail.groupby("region_business_status", as_index=False).agg(
            sku_count=("sku_code_norm", "nunique"),
            detail_rows=("sku_code_norm", "size"),
            gmv=("gmv", lambda s: num_series(s).fillna(0).sum()),
            gross_profit_amount=("gross_profit_amount", lambda s: num_series(s).fillna(0).sum()),
        ),
    }


def main() -> None:
    frames = load_base()
    formal_sku = with_formal_scope(frames["formal_sku"], frames["formal_detail"])
    missing = missing_47(formal_sku, frames["loss_sku"])
    exclude_detail = missing[missing["scope_type"] == "全国剔除"].copy()
    exclude_summary = exclude_detail.groupby("exclude_subtype", as_index=False).agg(
        sku_count=("sku_code_norm", "nunique"),
        target_region_counts=("target_region_count", lambda s: "、".join(map(str, sorted(set(s))))),
    )
    blank_scope = inspect_blank_scope_rows(missing[missing["scope_type"] == "空白"].copy(), frames["candidate_detail"], frames["formal_detail"], frames["sales"])
    removed_all, restored, excluded = audit_removed(frames["removed"], frames["candidate_detail"])
    gmv_removed, gmv_summary, gmv_meta = gmv_diff_audit(frames["previous_detail"], frames["candidate_detail"], frames["sales"])
    stock_changes, stock_counts = stock_metric_audit(formal_sku, frames["candidate_sku"], frames["formal_detail"], frames["candidate_detail"])
    summaries = summary_tables(frames["candidate_sku"], frames["candidate_detail"])
    formal_metrics = json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8"))
    candidate_metrics = json.loads((VERSIONS / CANDIDATE_ID / "candidate_metrics.json").read_text(encoding="utf-8"))

    scope_class_file = DATA / "47个集采SKU铺货范围分类复核.xlsx"
    blank_file = DATA / "铺货范围为空的5个SKU待确认.xlsx"
    gmv_file = DATA / "候选版本GMV毛利范围差异审计.xlsx"
    pack_file = DATA / "B2A4候选版本最终人工审核包.xlsx"

    write_xlsx(scope_class_file, {
        "全国剔除子类型汇总": exclude_summary,
        "全国剔除SKU清单": exclude_detail,
        "47个SKU完整分类": missing,
    })
    write_xlsx(blank_file, {"5个空白范围SKU": blank_scope})
    write_xlsx(gmv_file, {
        "差异摘要": pd.DataFrame([gmv_meta]),
        "原因拆分": gmv_summary,
        "被排除销售区域明细": gmv_removed,
    })

    core_compare = pd.DataFrame([
        {"指标": "新品SKU数", "正式版本": formal_metrics["sku_count"], "候选版本": candidate_metrics["candidate_sku_count"]},
        {"指标": "有效计算现货率SKU数", "正式版本": formal_metrics["valid_stock_rate_sku_count"], "候选版本": candidate_metrics["valid_stock_rate_sku_count"]},
        {"指标": "现货率为0SKU数", "正式版本": formal_metrics["zero_stock_rate_sku_count"], "候选版本": candidate_metrics["zero_stock_rate_sku_count"]},
        {"指标": "0＜现货率＜50%SKU数", "正式版本": formal_metrics["positive_low_stock_rate_sku_count"], "候选版本": candidate_metrics["positive_low_stock_rate_sku_count"]},
        {"指标": "低现货率SKU总数", "正式版本": formal_metrics["low_stock_rate_total_sku_count"], "候选版本": candidate_metrics["low_stock_rate_total_sku_count"]},
        {"指标": "GMV", "正式版本": "", "候选版本": candidate_metrics["gmv"]},
        {"指标": "毛利额", "正式版本": "", "候选版本": candidate_metrics["gross_profit_amount"]},
        {"指标": "毛利率", "正式版本": "", "候选版本": candidate_metrics["gross_margin_rate"]},
    ])
    pending = pd.concat([
        blank_scope[["sku_code", "product_name", "raw_scope", "audit_conclusion"]],
        frames["candidate_sku"][frames["candidate_sku"]["scope_parse_status_new"].eq("待人工确认")][["sku_code", "product_name", "raw_scope"]].assign(audit_conclusion="铺货范围待人工确认"),
    ], ignore_index=True).drop_duplicates()

    write_xlsx(pack_file, {
        "核心指标对比": core_compare,
        "47个SKU铺货范围分类": missing,
        "5个空白范围SKU": blank_scope,
        "1339条恢复区域明细": restored,
        "1057条排除区域明细": excluded,
        "GMV毛利差异": pd.concat([pd.DataFrame([gmv_meta]), gmv_summary], ignore_index=True),
        "现货指标变化SKU": stock_changes,
        "采购负责人汇总": summaries["采购负责人汇总"],
        "过会月份汇总": summaries["过会月份汇总"],
        "区域业务状态汇总": summaries["区域业务状态汇总"],
        "待确认问题": pending,
    })

    block_conditions = {
        "全国剔除规则已细分": bool(set(exclude_detail["exclude_subtype"]) <= {"全国（除长丰）", "全国（剔长丰）", "全国（剔杭州、武汉）", "其他全国剔除表达"}),
        "全国剔杭州武汉为9城": bool(exclude_detail[exclude_detail["exclude_subtype"].eq("全国（剔杭州、武汉）")]["target_region_count"].isin([9]).all()),
        "5个空白铺货范围需人工确认": int(len(blank_scope)) == 5,
        "1339条恢复记录均属于铺货范围": int(len(restored)) == 1339 and bool(restored["in_declared_scope"].all()),
        "1057条排除记录均不属于铺货范围": int(len(excluded)) == 1057 and bool((~excluded["in_declared_scope"]).all()),
        "GMV减少可由范围过滤解释": bool(gmv_meta["proof_gmv_matches"] and gmv_meta["proof_gp_matches"]),
        "正式看板数据未修改": all(formal_metrics.get(k) == v for k, v in FORMAL_EXPECTED.items()),
    }
    pass_ready = all(v for k, v in block_conditions.items() if k != "5个空白铺货范围需人工确认") and len(blank_scope) == 0
    audit_result = {
        "candidate_id": CANDIDATE_ID,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "exclude_subtype_counts": exclude_detail["exclude_subtype"].value_counts().to_dict(),
        "blank_scope_sku_count": int(len(blank_scope)),
        "restored_count": int(len(restored)),
        "excluded_count": int(len(excluded)),
        "restored_reason_counts": restored["reason"].value_counts().to_dict(),
        "excluded_reason_counts": excluded["reason"].value_counts().to_dict(),
        "gmv_diff": gmv_meta,
        "stock_change_counts": stock_counts,
        "candidate_metrics": candidate_metrics,
        "formal_metrics_unchanged": block_conditions["正式看板数据未修改"],
        "block_conditions": block_conditions,
        "ready_for_publish": pass_ready,
        "outputs": {
            "scope_classification": str(scope_class_file),
            "blank_scope": str(blank_file),
            "gmv_diff": str(gmv_file),
            "audit_pack": str(pack_file),
        },
    }
    (VERSIONS / CANDIDATE_ID / "b2a4_audit_result.json").write_text(json.dumps(audit_result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(audit_result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
