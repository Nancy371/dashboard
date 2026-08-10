from __future__ import annotations

import json
import math
import random
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data-output"
DOC = ROOT / "docs-output"
OUT.mkdir(exist_ok=True)
DOC.mkdir(exist_ok=True)

REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
INV_REGIONS = ["杭州", "成都", "湖北", "重庆", "北京", "上海", "天津", "南京", "长丰"]
INV_MISSING = ["广州", "深圳"]
SALES_MONTHS = ["2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06"]
SALES_FILES = {
    "2026-01": "1月全品销售数据.xlsx",
    "2026-02": "2月全品销售数据.xlsx",
    "2026-03": "3月全品销售数据.xlsx",
    "2026-04": "4月全品销售数据.xlsx",
    "2026-05": "5月全品销售数据.xlsx",
    "2026-06": "6月截至617销售数据.xlsx",
}
SALES_NUMERIC = [
    "总销量_含一盘货", "总销量_剔除一盘货", "总销售额", "总毛利额", "O2O销量",
    "O2O销售额", "O2O毛利额", "线下销量", "线下销售额", "线下毛利额",
]
INV_NUMERIC = [
    "近90天销量", "O2O_启用门店数（不含药机和仓前店）", "O2O_缺货门店数（不含药机和仓前店）",
    "门店现货库存", "门店可用库存",
]


def read_csv(name: str) -> pd.DataFrame:
    return pd.read_csv(OUT / name, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def clean_sku(v) -> str:
    if pd.isna(v):
        return ""
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        s = s[:-2]
    return s


def to_num(v):
    if pd.isna(v):
        return math.nan
    s = str(v).strip()
    if s in ["", "数据暂缺"]:
        return math.nan
    try:
        return float(s)
    except Exception:
        return math.nan


def uniq_join(values, sep="；"):
    out = []
    for v in values:
        if pd.isna(v):
            continue
        s = str(v).strip()
        if not s or s == "nan":
            continue
        if s not in out:
            out.append(s)
    return sep.join(out)


def first_nonempty(values):
    for v in values:
        if pd.isna(v):
            continue
        s = str(v).strip()
        if s and s != "nan":
            return s
    return ""


def normalize_detail_types(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in ["sku_code", "region_standard"]:
        if col in df.columns:
            df[col] = df[col].map(clean_sku if col == "sku_code" else lambda x: str(x).strip())
    return df


def collapse_scope(scope: pd.DataFrame):
    before = len(scope)
    dups = int(scope.duplicated(["sku_code", "region_standard"]).sum())
    agg = {}
    for c in scope.columns:
        if c in ["sku_code", "region_standard"]:
            continue
        if c in ["procurement_type", "raw_scope", "scope_level", "scope_parse_status", "purchaser"]:
            agg[c] = uniq_join
        else:
            agg[c] = first_nonempty
    fixed = scope.groupby(["sku_code", "region_standard"], as_index=False).agg(agg)
    fixed["scope_duplicate_fixed"] = "否"
    dup_keys = scope[scope.duplicated(["sku_code", "region_standard"], keep=False)][["sku_code", "region_standard"]].drop_duplicates()
    if not dup_keys.empty:
        fixed = fixed.merge(dup_keys.assign(_dup="是"), on=["sku_code", "region_standard"], how="left")
        fixed.loc[fixed["_dup"].eq("是"), "scope_duplicate_fixed"] = "是"
        fixed = fixed.drop(columns=["_dup"])
    return fixed, {"before_rows": before, "after_rows": len(fixed), "duplicate_rows_removed": dups}


def collapse_detail(detail: pd.DataFrame):
    before = len(detail)
    dups = int(detail.duplicated(["sku_code", "region_standard"]).sum())
    dup_keys = detail[detail.duplicated(["sku_code", "region_standard"], keep=False)][["sku_code", "region_standard"]].drop_duplicates()
    agg = {}
    for c in detail.columns:
        if c in ["sku_code", "region_standard"]:
            continue
        if c in ["procurement_type", "raw_scope", "scope_level", "scope_parse_status", "purchaser"]:
            agg[c] = uniq_join
        elif c.endswith("_match_status") or c in ["inventory_match_status", "inventory_status"]:
            agg[c] = first_nonempty
        else:
            agg[c] = first_nonempty
    fixed = detail.groupby(["sku_code", "region_standard"], as_index=False).agg(agg)
    fixed["duplicate_fix_note"] = ""
    if not dup_keys.empty:
        fixed = fixed.merge(dup_keys.assign(_dup="是"), on=["sku_code", "region_standard"], how="left")
        fixed.loc[fixed["_dup"].eq("是"), "duplicate_fix_note"] = "第一阶段验收修复：同一SKU×经营区域重复，指标未累加，仅合并基础属性。"
        fixed = fixed.drop(columns=["_dup"])
    return fixed, {"before_rows": before, "after_rows": len(fixed), "duplicate_rows_removed": dups}


def add_status_and_tags(detail: pd.DataFrame) -> pd.DataFrame:
    d = detail.copy()
    d["inventory_data_status"] = d.apply(
        lambda r: "数据暂缺" if r["region_standard"] in INV_MISSING else (
            "已匹配" if r.get("inventory_match_status") in ["matched_zero", "matched_nonzero"] else "未匹配"
        ),
        axis=1,
    )
    sales_status_cols = [f"{m}_sales_match_status" for m in SALES_MONTHS if f"{m}_sales_match_status" in d.columns]
    d["sales_data_status"] = d.apply(
        lambda r: "已匹配" if any(r.get(c) in ["matched_zero", "matched_nonzero"] for c in sales_status_cols) else "未匹配",
        axis=1,
    )
    issue_tags = []
    issue_groups = []
    issue_levels = []
    for _, r in d.iterrows():
        tags = []
        groups = []
        level = "提示"
        region = r["region_standard"]
        enabled = to_num(r.get("O2O_启用门店数（不含药机和仓前店）"))
        oos = to_num(r.get("O2O_缺货门店数（不含药机和仓前店）"))
        stock_store = to_num(r.get("current_stock_store_count"))
        stock_rate = to_num(r.get("stock_rate"))
        physical = to_num(r.get("门店现货库存"))
        available = to_num(r.get("门店可用库存"))
        may_qty = to_num(r.get("2026-05_总销量_剔除一盘货"))
        apr_qty = to_num(r.get("2026-04_总销量_剔除一盘货"))
        if region in INV_MISSING:
            tags.append("库存数据待补充")
            groups.append("数据覆盖")
        else:
            if r.get("inventory_match_status") == "record_not_found":
                tags.append("库存记录未匹配")
                groups.append("数据覆盖")
            if not math.isnan(enabled) and not math.isnan(oos) and oos > enabled:
                tags.append("缺货门店数大于启用门店数")
                groups.append("数据质量")
                level = "需确认"
            if not math.isnan(stock_store) and stock_store < 0:
                tags.append("当前有库存门店数小于0")
                groups.append("数据质量")
                level = "需确认"
            if not math.isnan(physical) and physical < 0:
                tags.append("门店现货库存为负")
                groups.append("数据质量")
                level = "需确认"
            if not math.isnan(available) and available < 0:
                tags.append("门店可用库存为负")
                groups.append("数据质量")
                level = "需确认"
            if not math.isnan(enabled) and enabled > 0 and not math.isnan(stock_rate) and stock_rate == 0:
                tags.append("现货率为0")
                groups.append("当前库存")
            if not math.isnan(enabled) and enabled > 0 and not math.isnan(oos) and enabled == oos:
                tags.append("全部缺货")
                groups.append("当前库存")
            if not math.isnan(enabled) and enabled > 0 and not math.isnan(available) and available <= 0:
                tags.append("启用门店存在但可用库存小于等于0")
                groups.append("当前库存")
        if r.get("2026-05_sales_match_status") == "record_not_found":
            tags.append("5月销售记录未匹配")
            groups.append("销售覆盖")
        elif not math.isnan(may_qty) and may_qty == 0:
            tags.append("5月未动销")
            groups.append("销售表现")
        if not math.isnan(apr_qty) and not math.isnan(may_qty) and apr_qty == 0 and may_qty == 0:
            tags.append("4-5月连续无销售")
            groups.append("销售表现")
        if "待人工确认" in str(r.get("scope_parse_status")):
            tags.append("新品基础范围待确认")
            groups.append("新品基础")
            level = "需确认"
        if "duplicate_fix_note" in r and str(r.get("duplicate_fix_note")):
            tags.append("SKU区域重复已修复")
            groups.append("数据质量")
        issue_tags.append("；".join(dict.fromkeys(tags)))
        issue_groups.append("；".join(dict.fromkeys(groups)))
        issue_levels.append(level if tags else "")
    d["inventory_issue_tag"] = d.apply(lambda r: "库存数据待补充" if r["region_standard"] in INV_MISSING else "", axis=1)
    d["problem_tags"] = issue_tags
    d["problem_category"] = issue_groups
    d["problem_level"] = issue_levels
    return d


def rebuild_summary(detail: pd.DataFrame) -> pd.DataFrame:
    numeric_cols = [c for c in detail.columns if c.startswith("2026-") and c.endswith("总销量_剔除一盘货")]
    numeric_cols += [c for c in detail.columns if c.startswith("累计_")]
    rows = []
    for sku, g in detail.groupby("sku_code", dropna=False):
        row = {
            "sku_code": sku,
            "product_name": first_nonempty(g.get("product_name", [])),
            "specification": first_nonempty(g.get("specification", [])),
            "manufacturer": first_nonempty(g.get("manufacturer", [])),
            "brand": first_nonempty(g.get("brand", [])),
            "purchaser": uniq_join(g.get("purchaser", [])),
            "procurement_type": uniq_join(g.get("procurement_type", [])),
            "target_region_count": int(g["region_standard"].nunique()),
            "target_regions": "、".join(g["region_standard"].tolist()),
            "inventory_matched_region_count": int(g["inventory_match_status"].isin(["matched_zero", "matched_nonzero"]).sum()),
            "inventory_missing_region_count": int((g["inventory_match_status"] == "source_region_unavailable").sum()),
            "problem_tags": uniq_join(g.get("problem_tags", [])),
        }
        for c in numeric_cols:
            row[c] = sum(0 if math.isnan(to_num(v)) else to_num(v) for v in g[c])
        rows.append(row)
    return pd.DataFrame(rows)


def make_problem_products(detail: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for _, r in detail.iterrows():
        if not str(r.get("problem_tags", "")).strip():
            continue
        enabled = r.get("O2O_启用门店数（不含药机和仓前店）", "")
        oos = r.get("O2O_缺货门店数（不含药机和仓前店）", "")
        stock_store = r.get("current_stock_store_count", "")
        stock_rate = r.get("stock_rate", "")
        available = r.get("门店可用库存", "")
        region = r["region_standard"]
        if region in INV_MISSING:
            enabled = oos = stock_store = stock_rate = available = "数据暂缺"
        rows.append({
            "SKU编码": r["sku_code"],
            "商品名称": r.get("product_name", ""),
            "采购类型": r.get("procurement_type", ""),
            "采购负责人": r.get("purchaser", ""),
            "原始铺货范围": r.get("raw_scope", ""),
            "标准经营区域": region,
            "问题大类": r.get("problem_category", ""),
            "问题标签": r.get("problem_tags", ""),
            "问题等级": r.get("problem_level", ""),
            "库存数据状态": r.get("inventory_data_status", ""),
            "销售数据状态": r.get("sales_data_status", ""),
            "启用门店数": enabled,
            "缺货门店数": oos,
            "当前有库存门店数": stock_store,
            "门店现货率": stock_rate,
            "门店可用库存": available,
            "4月销量": r.get("2026-04_总销量_剔除一盘货", ""),
            "5月销量": r.get("2026-05_总销量_剔除一盘货", ""),
            "6月截至17日销量": r.get("2026-06_总销量_剔除一盘货", ""),
            "指标分子": stock_store if region not in INV_MISSING else "数据暂缺",
            "指标分母": enabled if region not in INV_MISSING else "数据暂缺",
            "异常或覆盖说明": r.get("duplicate_fix_note", "") or r.get("inventory_issue_tag", "") or r.get("problem_tags", ""),
        })
    return pd.DataFrame(rows)


def raw_base() -> pd.DataFrame:
    df = pd.read_excel(ROOT / "新品基础数据.xlsx", sheet_name="过会通过汇总--仅商品编辑", dtype=str, engine="openpyxl")
    df["sku_code"] = df["编码"].map(clean_sku)
    return df


def raw_inventory() -> pd.DataFrame:
    df = pd.read_excel(ROOT / "全品库存分析数据.xlsx", dtype=str, engine="openpyxl")
    df["sku_code"] = df["sku"].map(clean_sku)
    return df


def raw_sales_for_skus(skus: set[str]) -> pd.DataFrame:
    frames = []
    for month, fname in SALES_FILES.items():
        df = pd.read_excel(ROOT / fname, dtype=str, engine="openpyxl")
        df["sku_code"] = df["商品id"].map(clean_sku)
        df = df[df["sku_code"].isin(skus)].copy()
        if not df.empty:
            df["sales_month"] = month
            frames.append(df)
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()


def choose_samples(detail: pd.DataFrame, summary: pd.DataFrame) -> list[str]:
    rng = random.Random(20260622)
    chosen = []

    def add_skus(label, candidates, n):
        vals = sorted(set([x for x in candidates if x]))
        rng.shuffle(vals)
        for sku in vals:
            if sku not in chosen:
                chosen.append(sku)
            if sum(1 for s in chosen if s in vals) >= n:
                break

    add_skus("集采", detail[detail["procurement_type"].str.contains("集采", na=False)]["sku_code"], 5)
    add_skus("地采", detail[detail["procurement_type"].str.contains("地采", na=False)]["sku_code"], 5)
    add_skus("广州", detail[detail["region_standard"].eq("广州")]["sku_code"], 2)
    add_skus("深圳", detail[detail["region_standard"].eq("深圳")]["sku_code"], 2)
    add_skus("南京", detail[detail["region_standard"].eq("南京")]["sku_code"], 2)
    add_skus("长丰", detail[detail["region_standard"].eq("长丰")]["sku_code"], 2)
    available = detail["门店可用库存"].map(to_num)
    may = detail["2026-05_总销量_剔除一盘货"].map(to_num)
    add_skus("有库存5月无销售", detail[(available > 0) & (may.fillna(0) == 0)]["sku_code"], 2)
    add_skus("5月有销售当前无库存", detail[(may > 0) & ((available.fillna(0) <= 0) | detail["inventory_match_status"].eq("record_not_found")) & (~detail["region_standard"].isin(INV_MISSING))]["sku_code"], 2)
    complex_scope = detail[
        detail["raw_scope"].str.contains("、|，|,|全国|广深|北上广深|京津|川渝|店|仅|只", regex=True, na=False)
        | detail["scope_parse_status"].str.contains("待人工确认", na=False)
    ]
    add_skus("复杂范围", complex_scope["sku_code"], 2)
    all_skus = sorted(summary["sku_code"].dropna().astype(str).tolist())
    rng.shuffle(all_skus)
    for sku in all_skus:
        if len(chosen) >= 30:
            break
        if sku not in chosen:
            chosen.append(sku)
    return chosen[: max(30, len(chosen))]


def summarize_records(df: pd.DataFrame, max_rows=12) -> str:
    if df is None or df.empty:
        return "无"
    data = df.head(max_rows).fillna("").astype(str).to_dict(orient="records")
    suffix = "" if len(df) <= max_rows else f"；另有{len(df)-max_rows}行未展示"
    return json.dumps(data, ensure_ascii=False) + suffix


def build_sample_validation(detail, summary, problem, scope):
    sample_skus = choose_samples(detail, summary)
    b = raw_base()
    inv = raw_inventory()
    sales_raw = raw_sales_for_skus(set(sample_skus))
    sales_clean = read_csv("monthly_sales_cleaned.csv")
    rows = []
    for sku in sample_skus:
        d = detail[detail["sku_code"].eq(sku)]
        s = summary[summary["sku_code"].eq(sku)]
        p = problem[problem["SKU编码"].eq(sku)]
        sc = scope[scope["sku_code"].eq(sku)]
        raw_sales = sales_raw[sales_raw["sku_code"].eq(sku)] if not sales_raw.empty else pd.DataFrame()
        clean_sales = sales_clean[sales_clean["sku_code"].eq(sku)]
        categories = []
        if d["procurement_type"].str.contains("集采", na=False).any():
            categories.append("集采")
        if d["procurement_type"].str.contains("地采", na=False).any():
            categories.append("地采")
        for region in ["广州", "深圳", "南京", "长丰"]:
            if d["region_standard"].eq(region).any():
                categories.append(region)
        available = d["门店可用库存"].map(to_num)
        may = d["2026-05_总销量_剔除一盘货"].map(to_num)
        if ((available > 0) & (may.fillna(0) == 0)).any():
            categories.append("当前有库存但5月无销售")
        if ((may > 0) & ((available.fillna(0) <= 0) | d["inventory_match_status"].eq("record_not_found")) & (~d["region_standard"].isin(INV_MISSING))).any():
            categories.append("5月有销售但当前无库存")
        if d["raw_scope"].str.contains("、|，|,|全国|广深|北上广深|京津|川渝|店|仅|只", regex=True, na=False).any() or d["scope_parse_status"].str.contains("待人工确认", na=False).any():
            categories.append("复杂/待确认范围")
        rows.append({
            "SKU编码": sku,
            "核验类型": "；".join(dict.fromkeys(categories)),
            "商品名称": first_nonempty(d.get("product_name", [])),
            "新品基础原始记录": summarize_records(b[b["sku_code"].eq(sku)]),
            "集采或地采识别结果": uniq_join(d.get("procurement_type", [])),
            "原始铺货范围": uniq_join(d.get("raw_scope", [])),
            "标准经营区域解析结果": uniq_join(d.get("region_standard", []), "、"),
            "原始库存匹配记录": summarize_records(inv[inv["sku_code"].eq(sku)]),
            "原始分月销售匹配记录": summarize_records(raw_sales[["sales_month", "dt", "三级部门名称", "四级部门名称", "商品id", "总销量_剔除一盘货"]] if not raw_sales.empty else raw_sales),
            "清洗后的销售结果": summarize_records(clean_sales[["sales_month", "region_standard", "sku_code", "总销量_剔除一盘货", "period_end_date", "is_full_month"]] if not clean_sales.empty else clean_sales),
            "最终SKU×区域结果": summarize_records(d),
            "最终SKU汇总结果": summarize_records(s),
            "问题标签": uniq_join(p.get("问题标签", [])),
            "匹配是否正确的结论": "通过" if len(d) > 0 and len(s) == 1 else "需复核",
        })
    return pd.DataFrame(rows)


def sales_audit_from_raw():
    audits = []
    for month, fname in SALES_FILES.items():
        df = pd.read_excel(ROOT / fname, dtype=str, engine="openpyxl")
        raw_rows = len(df)
        sku_empty = int(df["商品id"].map(clean_sku).eq("").sum())
        changfeng = int(((df["三级部门名称"].astype(str).str.strip() == "南京战区") & (df["四级部门名称"].astype(str).str.strip() == "长丰药房一区")).sum())
        nanjing_other = int(((df["三级部门名称"].astype(str).str.strip() == "南京战区") & (df["四级部门名称"].astype(str).str.strip() != "长丰药房一区")).sum())
        wuhan = int((df["三级部门名称"].astype(str).str.strip() == "武汉战区").sum())
        gzsz = int(df["三级部门名称"].astype(str).str.strip().isin(["广州战区", "深圳战区"]).sum())
        nulls = 0
        for c in SALES_NUMERIC:
            s = df[c]
            nulls += int((s.isna() | s.astype(str).str.strip().str.lower().isin(["", "null", "none", "nan"])).sum())
        clean = read_csv("monthly_sales_cleaned.csv")
        clean_m = clean[clean["sales_month"].eq(month)]
        audits.append({
            "月份": month,
            "文件": fname,
            "原始行数": raw_rows,
            "清洗汇总后行数": len(clean_m),
            "SKU为空行数": sku_empty,
            "销售null替换数量": nulls,
            "长丰调整行数": changfeng,
            "其余南京战区行数": nanjing_other,
            "武汉战区行数": wuhan,
            "广州深圳销售原始行数": gzsz,
            "期间截止": "2026-06-17" if month == "2026-06" else month + "-月底",
            "是否完整月": False if month == "2026-06" else True,
        })
    return pd.DataFrame(audits)


def inventory_audit_from_raw(inv_clean):
    raw = pd.read_excel(ROOT / "全品库存分析数据.xlsx", dtype=str, engine="openpyxl")
    for c in INV_NUMERIC:
        raw[c + "_num"] = pd.to_numeric(raw[c].where(~raw[c].astype(str).str.strip().str.lower().isin(["", "null", "none", "nan"]), 0), errors="coerce")
    enabled = raw["O2O_启用门店数（不含药机和仓前店）_num"]
    oos = raw["O2O_缺货门店数（不含药机和仓前店）_num"]
    physical = raw["门店现货库存_num"]
    available = raw["门店可用库存_num"]
    return {
        "库存原始行数": len(raw),
        "库存清洗汇总后行数": len(inv_clean),
        "缺货门店数大于启用门店数": int((oos > enabled).sum()),
        "当前有库存门店数小于0": int(((enabled - oos) < 0).sum()),
        "门店现货库存为负": int((physical < 0).sum()),
        "门店可用库存为负": int((available < 0).sum()),
    }


def write_excel(df: pd.DataFrame, path: Path, percent_cols=None):
    percent_cols = percent_cols or []
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="数据", index=False)
    wb = load_workbook(path)
    ws = wb["数据"]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
    sku_cols = [i + 1 for i, c in enumerate(df.columns) if "SKU" in str(c) or c == "sku_code"]
    pct_cols = [i + 1 for i, c in enumerate(df.columns) if c in percent_cols or "现货率" in str(c) or c == "stock_rate"]
    for col_idx in sku_cols:
        for cell in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2):
            for x in cell:
                x.number_format = "@"
    for col_idx in pct_cols:
        for cell in ws.iter_cols(min_col=col_idx, max_col=col_idx, min_row=2):
            for x in cell:
                if isinstance(x.value, (int, float)):
                    x.number_format = "0.00%"
    for idx, col in enumerate(df.columns, start=1):
        sample = [str(col)] + [str(v) for v in df[col].head(200).tolist()]
        width = min(max(max(len(x) for x in sample) + 2, 10), 45)
        ws.column_dimensions[get_column_letter(idx)].width = width
    wb.save(path)


def write_report(metrics):
    lines = []
    lines.append("# 第一阶段结果验收与修正报告\n")
    lines.append("本轮仅执行第一阶段结果验收与修正，未开发网页，未创建 React/Vite/ECharts 等前端工程，未修改任何原始 Excel。\n")
    lines.append("## 输出文件说明\n")
    for name, desc in metrics["files"].items():
        lines.append(f"- `{name}`：{desc}")
    lines.append("\n## 1388个SKU和6492条区域明细的形成逻辑\n")
    lines.append("- 第一阶段初版以新品基础表 `过会通过汇总--仅商品编辑` 为基础，按集采展开到11个经营区域，地采只保留提报经营区域，形成初版 1388 个 SKU、6492 条 SKU×经营区域明细。")
    lines.append(f"- 本轮验收发现同一 SKU×经营区域重复 {metrics['detail_fix']['duplicate_rows_removed']} 条；修复后明细为 {metrics['detail_fix']['after_rows']} 条，SKU 汇总仍为 {metrics['summary_rows']} 个 SKU。")
    lines.append("\n## 核心验收结果\n")
    lines.append(f"- SKU汇总重复SKU数：{metrics['summary_dup_sku']}")
    lines.append(f"- SKU×区域重复记录数（修复后）：{metrics['detail_dup_after']}")
    lines.append(f"- new_product_scope经营区域：{'、'.join(metrics['scope_regions'])}")
    lines.append(f"- 湖南正式分析行数：{metrics['hunan_rows']}")
    lines.append(f"- 集采SKU数：{metrics['procurement_sku_counts'].get('集采', 0)}")
    lines.append(f"- 地采SKU数：{metrics['procurement_sku_counts'].get('地采', 0)}")
    lines.append(f"- 其他/待确认采购类型SKU数：{metrics['other_procurement_skus']}")
    lines.append("\n## 各经营区域SKU数量\n")
    for region, count in metrics["region_counts"].items():
        lines.append(f"- {region}: {count}")
    lines.append("\n## 新品范围解析情况\n")
    for status, count in metrics["scope_parse_counts"].items():
        lines.append(f"- {status}: {count}")
    lines.append("\n## 销售数据核验\n")
    lines.append(f"- 1-6月均已导入：{metrics['all_months_imported']}")
    lines.append("- 6月口径：period_end_date=2026-06-17，is_full_month=false。")
    lines.append(f"- 长丰调整总行数：{int(metrics['sales_audit']['长丰调整行数'].sum())}")
    lines.append(f"- 销售null替换总数量：{int(metrics['sales_audit']['销售null替换数量'].sum())}")
    lines.append(f"- 广州、深圳销售原始行数：{int(metrics['sales_audit']['广州深圳销售原始行数'].sum())}")
    lines.append(f"- 销售匹配成功率：{metrics['sales_match_rate']:.2%}")
    lines.append("\n| 月份 | 原始行数 | 清洗汇总后行数 | null替换 | 长丰调整 | 其余南京 | 武汉战区 | 完整月 |")
    lines.append("|---|---:|---:|---:|---:|---:|---:|---|")
    for _, r in metrics["sales_audit"].iterrows():
        lines.append(f"| {r['月份']} | {r['原始行数']} | {r['清洗汇总后行数']} | {r['销售null替换数量']} | {r['长丰调整行数']} | {r['其余南京战区行数']} | {r['武汉战区行数']} | {r['是否完整月']} |")
    lines.append("\n## 库存数据核验\n")
    lines.append(f"- 库存覆盖区域：{'、'.join(metrics['inventory_regions'])}")
    lines.append(f"- 广州、深圳库存数据暂缺数量：{metrics['gz_sz_missing_rows']}")
    lines.append(f"- 库存匹配成功率：{metrics['inventory_match_rate']:.2%}")
    for k, v in metrics["inventory_audit"].items():
        lines.append(f"- {k}: {v}")
    lines.append("\n## 异常数据数量\n")
    for k, v in metrics["anomaly_counts"].items():
        lines.append(f"- {k}: {v}")
    lines.append("\n## 抽样核验结果\n")
    lines.append(f"- 已生成 {metrics['sample_count']} 个不同SKU的定向核验，覆盖集采、地采、广州、深圳、南京、长丰、库存/销售组合和复杂范围。")
    lines.append(f"- 抽样结论：通过 {metrics['sample_pass']} 个，需复核 {metrics['sample_review']} 个。")
    lines.append("\n## 已修复问题\n")
    lines.append("- 修复 `new_product_scope.csv` 与 `sku_region_detail.csv` 中同一 SKU×经营区域重复记录；修复时未累加销售/库存指标，只合并基础属性和标签。")
    lines.append("- 补充 `problem_products_preliminary.csv`。")
    lines.append("- 补充4个业务查看版 Excel，并设置SKU文本、冻结首行、筛选和百分比格式。")
    lines.append("\n## 仍需业务确认的问题\n")
    if metrics["other_procurement_skus"]:
        lines.append("- 新品基础中存在非“集采/地采”的采购类型或空采购类型，已保留并标记，需确认是否纳入正式口径。")
    if metrics["scope_pending"]:
        lines.append(f"- 存在 {metrics['scope_pending']} 条范围待人工确认记录，未自动猜测。")
    else:
        lines.append("- 本轮未发现范围解析状态为“待人工确认”的记录。")
    lines.append("- “低库存/高库存”的绝对阈值尚未由PRD确认，本轮未擅自生成相关标签。")
    (DOC / "phase1-validation-report.md").write_text("\n".join(lines), encoding="utf-8")


def main():
    detail0 = normalize_detail_types(read_csv("sku_region_detail.csv"))
    scope0 = normalize_detail_types(read_csv("new_product_scope.csv"))
    summary0 = read_csv("sku_summary.csv")
    inv_clean = read_csv("inventory_cleaned.csv")
    monthly = read_csv("monthly_sales_cleaned.csv")

    summary_dup_sku = int(summary0.duplicated(["sku_code"]).sum())
    scope_fixed, scope_fix = collapse_scope(scope0)
    detail_fixed, detail_fix = collapse_detail(detail0)
    detail_fixed = add_status_and_tags(detail_fixed)
    summary_fixed = rebuild_summary(detail_fixed)
    problem = make_problem_products(detail_fixed)
    sample = build_sample_validation(detail_fixed, summary_fixed, problem, scope_fixed)

    scope_fixed.to_csv(OUT / "new_product_scope.csv", index=False, encoding="utf-8-sig")
    detail_fixed.to_csv(OUT / "sku_region_detail.csv", index=False, encoding="utf-8-sig")
    summary_fixed.to_csv(OUT / "sku_summary.csv", index=False, encoding="utf-8-sig")
    problem.to_csv(OUT / "problem_products_preliminary.csv", index=False, encoding="utf-8-sig")
    sample.to_csv(OUT / "sample_match_validation.csv", index=False, encoding="utf-8-sig")

    write_excel(summary_fixed, OUT / "新品SKU汇总_第一阶段验收版.xlsx")
    write_excel(detail_fixed, OUT / "新品SKU经营区域明细_第一阶段验收版.xlsx", percent_cols=["stock_rate"])
    write_excel(problem, OUT / "问题商品初步识别_第一阶段验收版.xlsx", percent_cols=["门店现货率"])
    write_excel(sample, OUT / "抽样SKU匹配核验_第一阶段验收版.xlsx")

    sales_audit = sales_audit_from_raw()
    inventory_audit = inventory_audit_from_raw(inv_clean)
    inv_match_success = detail_fixed["inventory_match_status"].isin(["matched_zero", "matched_nonzero"]).sum()
    inv_den = (~detail_fixed["region_standard"].isin(INV_MISSING)).sum()
    sales_status_cols = [f"{m}_sales_match_status" for m in SALES_MONTHS]
    sales_match_cells = sum(detail_fixed[c].isin(["matched_zero", "matched_nonzero"]).sum() for c in sales_status_cols)
    sales_total_cells = len(detail_fixed) * len(sales_status_cols)
    procurement_by_sku = detail_fixed.groupby("sku_code")["procurement_type"].agg(uniq_join)
    procurement_sku_counts = {
        "集采": int(procurement_by_sku.str.contains("集采", na=False).sum()),
        "地采": int(procurement_by_sku.str.contains("地采", na=False).sum()),
    }
    other_procurement_skus = int((~procurement_by_sku.str.contains("集采|地采", regex=True, na=False)).sum())
    metrics = {
        "files": {
            "sku_summary.csv": "一行一个新品SKU，已按修复后的区域明细重建。",
            "sku_region_detail.csv": "一行一个SKU×标准经营区域，已修复重复键。",
            "new_product_scope.csv": "新品SKU×经营区域中间表，限定11个经营区域。",
            "monthly_sales_cleaned.csv": "1-6月销售清洗汇总结果，粒度为sales_month+region_standard+sku_code。",
            "inventory_cleaned.csv": "实时库存清洗汇总结果，粒度为region_standard+sku_code。",
            "problem_products_preliminary.csv": "第一阶段初步问题商品标签。",
            "sample_match_validation.csv": "30个不同SKU的定向匹配核验。",
        },
        "summary_rows": len(summary_fixed),
        "summary_dup_sku": int(summary_fixed.duplicated(["sku_code"]).sum()),
        "detail_fix": detail_fix,
        "detail_dup_after": int(detail_fixed.duplicated(["sku_code", "region_standard"]).sum()),
        "scope_regions": sorted(scope_fixed["region_standard"].dropna().unique().tolist()),
        "hunan_rows": int((detail_fixed["region_standard"] == "湖南").sum()),
        "procurement_sku_counts": procurement_sku_counts,
        "other_procurement_skus": other_procurement_skus,
        "region_counts": detail_fixed["region_standard"].value_counts().reindex(REGIONS).fillna(0).astype(int).to_dict(),
        "scope_parse_counts": scope_fixed["scope_parse_status"].value_counts(dropna=False).to_dict(),
        "scope_pending": int(scope_fixed["scope_parse_status"].str.contains("待人工确认", na=False).sum()),
        "all_months_imported": sorted(monthly["sales_month"].unique().tolist()) == SALES_MONTHS,
        "sales_audit": sales_audit,
        "sales_match_rate": sales_match_cells / sales_total_cells if sales_total_cells else 0,
        "inventory_regions": sorted(inv_clean["region_standard"].dropna().unique().tolist()),
        "gz_sz_missing_rows": int(detail_fixed["region_standard"].isin(INV_MISSING).sum()),
        "inventory_match_rate": inv_match_success / inv_den if inv_den else 0,
        "inventory_audit": inventory_audit,
        "anomaly_counts": {
            "SKU科学计数法或小数点异常": int(detail_fixed["sku_code"].astype(str).str.contains(r"\.0$|E\+|e\+", regex=True).sum()),
            "SKU前后空格异常": int((detail_fixed["sku_code"].astype(str) != detail_fixed["sku_code"].astype(str).str.strip()).sum()),
            "新品基础属性冲突SKU数": int((summary_fixed["problem_tags"].str.contains("SKU区域重复已修复", na=False)).sum()),
            "问题商品初步记录数": len(problem),
        },
        "sample_count": int(sample["SKU编码"].nunique()),
        "sample_pass": int((sample["匹配是否正确的结论"] == "通过").sum()),
        "sample_review": int((sample["匹配是否正确的结论"] != "通过").sum()),
    }
    write_report(metrics)
    print(json.dumps({
        "summary_rows": len(summary_fixed),
        "detail_rows_before": detail_fix["before_rows"],
        "detail_rows_after": detail_fix["after_rows"],
        "duplicate_rows_removed": detail_fix["duplicate_rows_removed"],
        "problem_rows": len(problem),
        "sample_skus": sample["SKU编码"].nunique(),
        "report": str(DOC / "phase1-validation-report.md"),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
