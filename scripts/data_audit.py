from __future__ import annotations

import json
import math
import random
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
SOURCE_DIR = RAW_DIR if RAW_DIR.exists() else ROOT
OUT_DIR = ROOT / "data-output"
DOC_OUT_DIR = ROOT / "docs-output"
OUT_DIR.mkdir(exist_ok=True)
DOC_OUT_DIR.mkdir(exist_ok=True)

REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
INVENTORY_REGIONS = ["杭州", "成都", "湖北", "重庆", "北京", "上海", "天津", "南京", "长丰"]
INVENTORY_MISSING_REGIONS = ["广州", "深圳"]
EXCLUDED_REGION = "湖南"

BASE_FILE = "新品基础数据.xlsx"
INVENTORY_FILE = "全品库存分析数据.xlsx"
SALES_FILES = [
    ("1月全品销售数据.xlsx", "2026-01", "2026-01-01", "2026-01-31", True),
    ("2月全品销售数据.xlsx", "2026-02", "2026-02-01", "2026-02-28", True),
    ("3月全品销售数据.xlsx", "2026-03", "2026-03-01", "2026-03-31", True),
    ("4月全品销售数据.xlsx", "2026-04", "2026-04-01", "2026-04-30", True),
    ("5月全品销售数据.xlsx", "2026-05", "2026-05-01", "2026-05-31", True),
    ("6月截至617销售数据.xlsx", "2026-06", "2026-06-01", "2026-06-17", False),
]

BASE_SHEET = "过会通过汇总--仅商品编辑"

BASE_REQUIRED = ["编码", "商品名称", "规格", "生产厂商", "品牌", "城市", "采购", "集地", "新品确认日期", "启用时间"]
SALES_REQUIRED = [
    "dt", "三级部门名称", "四级部门名称", "商品id", "总销量_含一盘货", "总销量_剔除一盘货",
    "总销售额", "总毛利额", "O2O销量", "O2O销售额", "O2O毛利额", "线下销量", "线下销售额", "线下毛利额",
]
SALES_NUMERIC = SALES_REQUIRED[4:]
INVENTORY_REQUIRED = [
    "药房名称（总部）", "sku", "商品通用名", "商品名称", "近90天销量",
    "O2O_启用门店数（不含药机和仓前店）", "O2O_缺货门店数（不含药机和仓前店）", "门店现货库存", "门店可用库存",
]
INV_NUMERIC = INVENTORY_REQUIRED[4:]

THIRD_REGION_MAP = {
    "北京战区": "北京",
    "上海战区": "上海",
    "广州战区": "广州",
    "深圳战区": "深圳",
    "杭州战区": "杭州",
    "天津战区": "天津",
    "武汉战区": "湖北",
    "成都战区": "成都",
    "重庆战区": "重庆",
    "南京战区": "南京",
    "湖南战区": "湖南",
}


def clean_text(v) -> str:
    if pd.isna(v):
        return ""
    return str(v).strip()


def clean_sku(v) -> str:
    if pd.isna(v):
        return ""
    s = str(v).strip()
    if re.fullmatch(r"\d+\.0", s):
        return s[:-2]
    return s


def normalize_date(v) -> str:
    if pd.isna(v) or v == "":
        return ""
    try:
        dt = pd.to_datetime(v)
        if pd.isna(dt):
            return ""
        return dt.strftime("%Y-%m-%d")
    except Exception:
        return str(v).strip()


def normalize_procurement(v) -> str:
    s = clean_text(v)
    if not s:
        return ""
    if "集" in s:
        return "集采"
    if "地" in s:
        return "地采"
    return s


def parse_scope(scope: str, procurement_type: str):
    raw = clean_text(scope)
    if procurement_type == "集采":
        return REGIONS.copy(), "全部经营区域", "已解析"
    if not raw:
        return [], "", "待人工确认"

    text = raw.replace("，", ",").replace("、", ",").replace("/", ",").replace("；", ",").replace(";", ",").replace(" ", "")
    if "全国" in text:
        return REGIONS.copy(), "全部经营区域", "已解析"

    regions = []
    def add(r):
        if r not in regions:
            regions.append(r)

    direct = {
        "杭州": "杭州", "成都": "成都", "湖北": "湖北", "武汉": "湖北", "武昌": "湖北",
        "重庆": "重庆", "广州": "广州", "广深": None, "深圳": "深圳", "北京": "北京",
        "上海": "上海", "天津": "天津", "南京": "南京", "长丰": "长丰", "湖南": "湖南",
    }
    if "北上广深" in text:
        for r in ["北京", "上海", "广州", "深圳"]:
            add(r)
    if "广深" in text:
        add("广州")
        add("深圳")
    if "京津" in text:
        add("北京")
        add("天津")
    if "川渝" in text:
        add("成都")
        add("重庆")
    for k, v in direct.items():
        if k in text and v:
            add(v)

    if not regions:
        return [], "", "待人工确认"
    status = "已解析"
    level = "指定门店" if any(x in raw for x in ["店", "药房", "仅", "只", "指定"]) else "经营区域"
    return [r for r in regions if r in REGIONS or r == EXCLUDED_REGION], level, status


def standardize_sales_region(row):
    third = clean_text(row.get("三级部门名称"))
    fourth = clean_text(row.get("四级部门名称"))
    if third == "南京战区" and fourth == "长丰药房一区":
        return "长丰"
    return THIRD_REGION_MAP.get(third, "")


def standardize_inventory_region(company: str) -> str:
    s = clean_text(company)
    if not s:
        return ""
    if "长丰" in s:
        return "长丰"
    if "武汉" in s or "湖北" in s:
        return "湖北"
    for r in ["杭州", "成都", "重庆", "北京", "上海", "天津", "南京", "广州", "深圳", "湖南"]:
        if r in s:
            return r
    return ""


def numeric_series(series: pd.Series):
    raw = series
    null_like = raw.isna() | raw.astype(str).str.strip().str.lower().isin(["", "null", "none", "nan"])
    converted = pd.to_numeric(raw.where(~null_like, 0), errors="coerce")
    bad = converted.isna() & ~null_like
    return converted.fillna(0), int(null_like.sum()), int(bad.sum())


def workbook_inventory():
    records = []
    for path in sorted(SOURCE_DIR.glob("*.xlsx")):
        xf = pd.ExcelFile(path, engine="openpyxl")
        for sheet in xf.sheet_names:
            df0 = pd.read_excel(path, sheet_name=sheet, nrows=0, engine="openpyxl")
            ws = xf.book[sheet]
            records.append({
                "file": path.name,
                "sheet": sheet,
                "rows": max(ws.max_row - 1, 0),
                "columns": list(map(str, df0.columns.tolist())),
                "column_count": len(df0.columns),
            })
    return records


def read_base():
    path = SOURCE_DIR / BASE_FILE
    df = pd.read_excel(path, sheet_name=BASE_SHEET, dtype=str, engine="openpyxl")
    original_rows = len(df)
    for col in BASE_REQUIRED:
        if col not in df.columns:
            df[col] = ""
    df["sku_code"] = df["编码"].map(clean_sku)
    df["product_name"] = df["商品名称"].map(clean_text)
    df["specification"] = df["规格"].map(clean_text)
    df["manufacturer"] = df["生产厂商"].map(clean_text)
    df["brand"] = df["品牌"].map(clean_text)
    df["raw_scope"] = df["城市"].map(clean_text)
    df["purchaser"] = df["采购"].map(clean_text)
    df["procurement_type"] = df["集地"].map(normalize_procurement)
    df["approval_date"] = df["新品确认日期"].map(normalize_date)
    df["enable_date"] = df["启用时间"].map(normalize_date)

    scope_rows = []
    unresolved = 0
    hunan_excluded = 0
    for _, row in df.iterrows():
        sku = row["sku_code"]
        procurement = row["procurement_type"]
        regions, level, status = parse_scope(row["raw_scope"], procurement)
        if status != "已解析":
            unresolved += 1
        for region in regions:
            if region == EXCLUDED_REGION:
                hunan_excluded += 1
                continue
            scope_rows.append({
                "procurement_type": procurement,
                "sku_code": sku,
                "region_standard": region,
                "raw_scope": row["raw_scope"],
                "scope_level": level,
                "scope_parse_status": status,
                "product_name": row["product_name"],
                "specification": row["specification"],
                "manufacturer": row["manufacturer"],
                "brand": row["brand"],
                "purchaser": row["purchaser"],
                "approval_date": row["approval_date"],
                "enable_date": row["enable_date"],
            })

    scope = pd.DataFrame(scope_rows)
    if not scope.empty:
        scope = scope.drop_duplicates(["procurement_type", "sku_code", "region_standard"])

    dup_records = int(df.duplicated(["sku_code"], keep=False).sum())
    attr_cols = ["product_name", "specification", "manufacturer", "brand", "raw_scope", "purchaser", "procurement_type"]
    conflicts = 0
    for sku, g in df[df["sku_code"] != ""].groupby("sku_code"):
        if len(g[attr_cols].drop_duplicates()) > 1:
            conflicts += 1

    audit = {
        "original_rows": original_rows,
        "valid_sku_count": int(df.loc[df["sku_code"] != "", "sku_code"].nunique()),
        "empty_sku_rows": int((df["sku_code"] == "").sum()),
        "procurement_type_counts": df.drop_duplicates("sku_code")["procurement_type"].value_counts(dropna=False).to_dict(),
        "procurement_type_abnormal_rows": int((~df["procurement_type"].isin(["集采", "地采"])).sum()),
        "scope_unresolved_rows": unresolved,
        "duplicate_sku_rows": dup_records,
        "attribute_conflict_sku_count": conflicts,
        "hunan_excluded_scope_rows": hunan_excluded,
        "scope_rows_after_expand": int(len(scope)),
    }
    return df, scope, audit


def read_sales():
    monthly_frames = []
    audits = []
    all_exceptions = []
    for filename, month, start, end, full in SALES_FILES:
        path = SOURCE_DIR / filename
        df = pd.read_excel(path, dtype=str, engine="openpyxl")
        raw_rows = len(df)
        for col in SALES_REQUIRED:
            if col not in df.columns:
                df[col] = ""
        df["sku_code"] = df["商品id"].map(clean_sku)
        df["region_standard"] = df.apply(standardize_sales_region, axis=1)
        changfeng_count = int(((df["三级部门名称"].map(clean_text) == "南京战区") & (df["四级部门名称"].map(clean_text) == "长丰药房一区")).sum())
        hunan_count = int((df["region_standard"] == EXCLUDED_REGION).sum())
        unknown_region = int((df["region_standard"] == "").sum())
        empty_sku = int((df["sku_code"] == "").sum())
        null_replacements = 0
        bad_numeric = 0
        for col in SALES_NUMERIC:
            df[col], n_null, n_bad = numeric_series(df[col])
            null_replacements += n_null
            bad_numeric += n_bad
        if bad_numeric:
            all_exceptions.append({"type": "销售数值无法转换", "file": filename, "count": bad_numeric})
        before_filter = len(df)
        df = df[(df["region_standard"].isin(REGIONS)) & (df["sku_code"] != "")]
        pre_agg_rows = len(df)
        grouped = df.groupby(["region_standard", "sku_code"], as_index=False)[SALES_NUMERIC].sum()
        grouped.insert(0, "sales_month", month)
        grouped["period_start_date"] = start
        grouped["period_end_date"] = end
        grouped["is_full_month"] = full
        monthly_frames.append(grouped)
        audits.append({
            "file": filename,
            "sales_month": month,
            "period_end_date": end,
            "is_full_month": full,
            "raw_rows": raw_rows,
            "null_replacements": null_replacements,
            "changfeng_adjusted_rows": changfeng_count,
            "hunan_excluded_rows": hunan_count,
            "unknown_region_rows": unknown_region,
            "empty_sku_rows": empty_sku,
            "rows_before_aggregation": pre_agg_rows,
            "rows_after_aggregation": len(grouped),
            "filtered_out_rows": before_filter - pre_agg_rows,
        })
    sales = pd.concat(monthly_frames, ignore_index=True) if monthly_frames else pd.DataFrame()
    return sales, audits, all_exceptions


def read_inventory():
    path = SOURCE_DIR / INVENTORY_FILE
    df = pd.read_excel(path, dtype=str, engine="openpyxl")
    raw_rows = len(df)
    for col in INVENTORY_REQUIRED:
        if col not in df.columns:
            df[col] = ""
    df["sku_code"] = df["sku"].map(clean_sku)
    df["region_standard"] = df["药房名称（总部）"].map(standardize_inventory_region)
    null_replacements = 0
    bad_numeric = 0
    for col in INV_NUMERIC:
        df[col], n_null, n_bad = numeric_series(df[col])
        null_replacements += n_null
        bad_numeric += n_bad
    df["current_stock_store_count"] = df["O2O_启用门店数（不含药机和仓前店）"] - df["O2O_缺货门店数（不含药机和仓前店）"]
    df["stock_rate"] = df.apply(
        lambda r: None if r["O2O_启用门店数（不含药机和仓前店）"] == 0 else r["current_stock_store_count"] / r["O2O_启用门店数（不含药机和仓前店）"],
        axis=1,
    )
    hunan_count = int((df["region_standard"] == EXCLUDED_REGION).sum())
    unknown_region = int((df["region_standard"] == "").sum())
    empty_sku = int((df["sku_code"] == "").sum())
    anomaly_enabled_lt_oos = int((df["O2O_启用门店数（不含药机和仓前店）"] < df["O2O_缺货门店数（不含药机和仓前店）"]).sum())
    neg_stock_rows = int(((df["门店现货库存"] < 0) | (df["门店可用库存"] < 0)).sum())
    df = df[(df["region_standard"].isin(INVENTORY_REGIONS)) & (df["sku_code"] != "")]
    agg_map = {
        "商品通用名": "first",
        "商品名称": "first",
        "近90天销量": "sum",
        "O2O_启用门店数（不含药机和仓前店）": "sum",
        "O2O_缺货门店数（不含药机和仓前店）": "sum",
        "current_stock_store_count": "sum",
        "门店现货库存": "sum",
        "门店可用库存": "sum",
    }
    grouped = df.groupby(["region_standard", "sku_code"], as_index=False).agg(agg_map)
    grouped["stock_rate"] = grouped.apply(
        lambda r: None if r["O2O_启用门店数（不含药机和仓前店）"] == 0 else r["current_stock_store_count"] / r["O2O_启用门店数（不含药机和仓前店）"],
        axis=1,
    )
    dup_pairs = int(df.duplicated(["region_standard", "sku_code"], keep=False).sum())
    audit = {
        "data_date": "2026-06-18",
        "raw_rows": raw_rows,
        "covered_regions": sorted(grouped["region_standard"].dropna().unique().tolist()),
        "missing_regions": INVENTORY_MISSING_REGIONS,
        "guangzhou_shenzhen_missing_note": "广州、深圳库存状态按PRD标记为数据暂缺，不补0。",
        "empty_sku_rows": empty_sku,
        "unknown_inventory_region_rows": unknown_region,
        "hunan_excluded_rows": hunan_count,
        "enabled_lt_out_of_stock_rows": anomaly_enabled_lt_oos,
        "negative_stock_rows": neg_stock_rows,
        "duplicate_sku_region_source_rows": dup_pairs,
        "rows_after_aggregation": len(grouped),
        "null_replacements": null_replacements,
        "bad_numeric_values": bad_numeric,
    }
    return grouped, audit


def status_from_match(found: bool, numeric_sum: float, unavailable: bool = False):
    if unavailable:
        return "source_region_unavailable"
    if not found:
        return "record_not_found"
    return "matched_nonzero" if numeric_sum != 0 else "matched_zero"


def build_outputs(scope, sales, inventory, base):
    detail = scope.copy()
    detail["inventory_status"] = detail["region_standard"].apply(
        lambda r: "数据暂缺" if r in INVENTORY_MISSING_REGIONS else ""
    )
    inv_cols = [
        "region_standard", "sku_code", "近90天销量", "O2O_启用门店数（不含药机和仓前店）",
        "O2O_缺货门店数（不含药机和仓前店）", "current_stock_store_count",
        "stock_rate", "门店现货库存", "门店可用库存",
    ]
    detail = detail.merge(inventory[inv_cols], on=["region_standard", "sku_code"], how="left", indicator="inventory_merge")
    inv_numeric = ["近90天销量", "O2O_启用门店数（不含药机和仓前店）", "O2O_缺货门店数（不含药机和仓前店）", "current_stock_store_count", "门店现货库存", "门店可用库存"]
    detail["inventory_match_status"] = detail.apply(
        lambda r: status_from_match(
            r["inventory_merge"] == "both",
            sum(0 if pd.isna(r[c]) else r[c] for c in inv_numeric),
            r["region_standard"] in INVENTORY_MISSING_REGIONS,
        ),
        axis=1,
    )
    for col in inv_numeric:
        detail[col] = detail.apply(lambda r: "数据暂缺" if r["region_standard"] in INVENTORY_MISSING_REGIONS else (0 if pd.isna(r[col]) else r[col]), axis=1)

    for month in [m for _, m, _, _, _ in SALES_FILES]:
        mdf = sales[sales["sales_month"] == month].copy()
        metric_col = f"{month}_总销量_剔除一盘货"
        mdf = mdf.rename(columns={"总销量_剔除一盘货": metric_col})
        detail = detail.merge(
            mdf[["region_standard", "sku_code", metric_col]],
            on=["region_standard", "sku_code"],
            how="left",
            indicator=f"sales_merge_{month}",
        )
        detail[f"{month}_sales_match_status"] = detail.apply(
            lambda r, mc=metric_col, mm=f"sales_merge_{month}": status_from_match(r[mm] == "both", 0 if pd.isna(r[mc]) else r[mc]),
            axis=1,
        )
        detail[metric_col] = detail[metric_col].fillna(0)

    sales_sum = sales.groupby(["region_standard", "sku_code"], as_index=False)[SALES_NUMERIC].sum()
    sales_sum = sales_sum.rename(columns={c: f"累计_{c}" for c in SALES_NUMERIC})
    detail = detail.merge(sales_sum, on=["region_standard", "sku_code"], how="left")
    for c in [f"累计_{x}" for x in SALES_NUMERIC]:
        detail[c] = detail[c].fillna(0)

    drop_cols = [c for c in detail.columns if c.startswith("sales_merge_") or c == "inventory_merge"]
    detail = detail.drop(columns=drop_cols)

    sku_agg_numeric = [c for c in detail.columns if c.startswith("2026-") and c.endswith("总销量_剔除一盘货")] + [f"累计_{x}" for x in SALES_NUMERIC]
    summary_rows = []
    for sku, g in detail.groupby("sku_code", dropna=False):
        row = {
            "sku_code": sku,
            "product_name": g["product_name"].iloc[0],
            "specification": g["specification"].iloc[0],
            "manufacturer": g["manufacturer"].iloc[0],
            "brand": g["brand"].iloc[0],
            "purchaser": g["purchaser"].iloc[0],
            "procurement_type": ",".join(sorted(set(g["procurement_type"].dropna().astype(str)))),
            "target_region_count": int(g["region_standard"].nunique()),
            "target_regions": "、".join(g["region_standard"].tolist()),
            "inventory_matched_region_count": int((g["inventory_match_status"].isin(["matched_zero", "matched_nonzero"])).sum()),
            "inventory_missing_region_count": int((g["inventory_match_status"] == "source_region_unavailable").sum()),
        }
        for c in sku_agg_numeric:
            row[c] = pd.to_numeric(g[c], errors="coerce").fillna(0).sum()
        summary_rows.append(row)
    summary = pd.DataFrame(summary_rows)
    return summary, detail


def sample_checks(detail, sales, inventory):
    random.seed(20260622)
    sku_list = sorted([x for x in detail["sku_code"].dropna().unique().tolist() if x])
    sample = random.sample(sku_list, min(20, len(sku_list)))
    rows = []
    for sku in sample:
        d = detail[detail["sku_code"] == sku]
        sales_hits = sales[sales["sku_code"] == sku]
        inv_hits = inventory[inventory["sku_code"] == sku]
        rows.append({
            "sku_code": sku,
            "product_name": d["product_name"].iloc[0],
            "procurement_type": d["procurement_type"].iloc[0],
            "target_regions": "、".join(d["region_standard"].tolist()),
            "detail_region_rows": len(d),
            "sales_month_region_matches": len(sales_hits),
            "inventory_region_matches": len(inv_hits),
            "inventory_statuses": "、".join(sorted(set(d["inventory_match_status"].astype(str)))),
            "sales_statuses": "、".join(sorted(set(d["2026-05_sales_match_status"].astype(str)))),
        })
    return pd.DataFrame(rows)


def write_markdown(path, inventory_records, base_audit, sales_audits, inv_audit, summary, detail, sample, exceptions, field_check):
    def markdown_table(df: pd.DataFrame) -> str:
        if df.empty:
            return "无"
        cols = [str(c) for c in df.columns]
        rows = ["| " + " | ".join(cols) + " |", "| " + " | ".join(["---"] * len(cols)) + " |"]
        for _, r in df.iterrows():
            vals = [str(r[c]).replace("|", "\\|").replace("\n", " ") for c in df.columns]
            rows.append("| " + " | ".join(vals) + " |")
        return "\n".join(rows)

    lines = []
    lines.append("# 数据审计和匹配结果\n")
    lines.append("本报告仅覆盖 PRD 第一阶段：数据审计和匹配。未开发正式看板页面，未修改原始 Excel 文件。\n")
    lines.append("## 原始路径说明\n")
    lines.append("- PRD 指定路径 `docs/PRD.md`、`data/raw/` 在当前项目中不存在；本轮按项目根目录中的 PRD 和 8 个 Excel 文件执行。")
    lines.append("- 输出目录：`data-output/` 和 `docs-output/`。\n")
    lines.append("## Excel 文件、工作表、字段和行数\n")
    for rec in inventory_records:
        lines.append(f"### {rec['file']} / {rec['sheet']}")
        lines.append(f"- 数据行数：{rec['rows']}")
        lines.append(f"- 字段数：{rec['column_count']}")
        lines.append(f"- 字段：{', '.join(rec['columns']) if rec['columns'] else '无表头字段'}\n")
    lines.append("## PRD 字段核对\n")
    for item in field_check:
        missing = "无" if not item["missing"] else "、".join(item["missing"])
        extra = "无" if not item["extra"] else "、".join(item["extra"])
        lines.append(f"- {item['name']}：缺失字段 {missing}；额外字段 {extra}。")
    lines.append("\n## 新品基础数据审计\n")
    for k, v in base_audit.items():
        lines.append(f"- {k}: {v}")
    lines.append("\n## 销售数据审计\n")
    for a in sales_audits:
        lines.append(
            f"- {a['file']}：月份 {a['sales_month']}，截止 {a['period_end_date']}，完整月 {a['is_full_month']}，"
            f"原始 {a['raw_rows']} 行，null转0 {a['null_replacements']} 个，长丰调整 {a['changfeng_adjusted_rows']} 行，"
            f"湖南剔除 {a['hunan_excluded_rows']} 行，区域无法识别 {a['unknown_region_rows']} 行，SKU为空 {a['empty_sku_rows']} 行，"
            f"汇总前 {a['rows_before_aggregation']} 行，汇总后 {a['rows_after_aggregation']} 行。"
        )
    lines.append("\n## 库存数据审计\n")
    for k, v in inv_audit.items():
        lines.append(f"- {k}: {v}")
    lines.append("\n## 输出表概览\n")
    lines.append(f"- SKU 汇总表：{len(summary)} 行，已输出 `data-output/sku_summary.csv`。")
    lines.append(f"- SKU×经营区域明细表：{len(detail)} 行，已输出 `data-output/sku_region_detail.csv`。")
    lines.append(f"- 20 SKU 抽样核对表：{len(sample)} 行，已输出 `data-output/sample_match_check.csv`。")
    lines.append("\n## 随机抽样核对（至少20个SKU）\n")
    lines.append(markdown_table(sample))
    lines.append("\n## 异常记录\n")
    if exceptions:
        for e in exceptions:
            lines.append(f"- {e}")
    else:
        lines.append("- 未发现数值字段无法转换异常。")
    lines.append("- 广州、深圳销售数据正常整理；库存状态按 PRD 标记为“数据暂缺”，未补 0。")
    lines.append("- 湖南已剔除，不纳入正式分析。")
    lines.append("\n## 待确认问题\n")
    lines.append("- 当前项目结构与 PRD 描述不一致：PRD 和 Excel 均位于项目根目录，不在 `docs/` 与 `data/raw/`。")
    lines.append("- 新品基础文件存在多个历史/辅助工作表；本轮按 PRD 使用 `过会通过汇总--仅商品编辑`。")
    if base_audit.get("scope_unresolved_rows", 0):
        lines.append(f"- 有 {base_audit['scope_unresolved_rows']} 行新品铺货范围无法按规则解析，需业务确认。")
    else:
        lines.append("- 新品铺货范围本轮均可按现有规则解析。")
    lines.append("- 库存区域根据 `药房名称（总部）` 文本识别，如存在公司名称不含标准区域字样的新增值，需要补充映射表。")
    path.write_text("\n".join(lines), encoding="utf-8")


def main():
    excel_inventory = workbook_inventory()
    base, scope, base_audit = read_base()
    sales, sales_audits, sales_exceptions = read_sales()
    inventory, inv_audit = read_inventory()
    summary, detail = build_outputs(scope, sales, inventory, base)
    sample = sample_checks(detail, sales, inventory)

    field_check = []
    base_cols = pd.read_excel(SOURCE_DIR / BASE_FILE, sheet_name=BASE_SHEET, nrows=0, engine="openpyxl").columns.astype(str).tolist()
    field_check.append({"name": "新品基础数据", "missing": [c for c in BASE_REQUIRED if c not in base_cols], "extra": [c for c in base_cols if c not in BASE_REQUIRED]})
    for filename, *_ in SALES_FILES:
        cols = pd.read_excel(SOURCE_DIR / filename, nrows=0, engine="openpyxl").columns.astype(str).tolist()
        field_check.append({"name": filename, "missing": [c for c in SALES_REQUIRED if c not in cols], "extra": [c for c in cols if c not in SALES_REQUIRED]})
    inv_cols = pd.read_excel(SOURCE_DIR / INVENTORY_FILE, nrows=0, engine="openpyxl").columns.astype(str).tolist()
    field_check.append({"name": "全品库存分析数据", "missing": [c for c in INVENTORY_REQUIRED if c not in inv_cols], "extra": [c for c in inv_cols if c not in INVENTORY_REQUIRED]})

    summary.to_csv(OUT_DIR / "sku_summary.csv", index=False, encoding="utf-8-sig")
    detail.to_csv(OUT_DIR / "sku_region_detail.csv", index=False, encoding="utf-8-sig")
    sales.to_csv(OUT_DIR / "monthly_sales_cleaned.csv", index=False, encoding="utf-8-sig")
    inventory.to_csv(OUT_DIR / "inventory_cleaned.csv", index=False, encoding="utf-8-sig")
    scope.to_csv(OUT_DIR / "new_product_scope.csv", index=False, encoding="utf-8-sig")
    sample.to_csv(OUT_DIR / "sample_match_check.csv", index=False, encoding="utf-8-sig")

    write_markdown(
        DOC_OUT_DIR / "data-audit.md",
        excel_inventory,
        base_audit,
        sales_audits,
        inv_audit,
        summary,
        detail,
        sample,
        sales_exceptions,
        field_check,
    )
    print(json.dumps({
        "summary_rows": len(summary),
        "detail_rows": len(detail),
        "sample_rows": len(sample),
        "audit_report": str(DOC_OUT_DIR / "data-audit.md"),
        "outputs": [
            str(OUT_DIR / "sku_summary.csv"),
            str(OUT_DIR / "sku_region_detail.csv"),
            str(OUT_DIR / "monthly_sales_cleaned.csv"),
            str(OUT_DIR / "inventory_cleaned.csv"),
            str(OUT_DIR / "new_product_scope.csv"),
            str(OUT_DIR / "sample_match_check.csv"),
        ],
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
