from __future__ import annotations

import json
import re
import unicodedata
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd
from backend.app.services import update_service as us


ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs" / "sku-audit-20260720"
OUT.mkdir(parents=True, exist_ok=True)


def s(v) -> str:
    if pd.isna(v):
        return ""
    return str(v).strip()


def norm_text(v) -> str:
    x = unicodedata.normalize("NFKC", s(v)).lower()
    return re.sub(r"[\s\u200b\u200c\u200d'’‘`]+", "", x)


def raw_code(v) -> str:
    x = unicodedata.normalize("NFKC", s(v)).strip()
    return x.lstrip("'’‘`").strip()


def digit_code(v) -> str:
    x = raw_code(v)
    hits = re.findall(r"(?<!\d)(\d{10,15})(?!\d)", x)
    if hits:
        return hits[0]
    if re.fullmatch(r"\d+\.0+", x):
        return x.split(".")[0]
    return x


def norm_date(v) -> str:
    x = s(v)
    if not x or x in {"--", "不适用", "nan", "NaT"}:
        return ""
    dt = pd.to_datetime(x, errors="coerce")
    return "" if pd.isna(dt) else dt.strftime("%Y-%m-%d")


def clean_city(v) -> str:
    x = norm_text(v)
    aliases = {"全国包含广深": "全国", "全国(包含广深)": "全国", "全国（包含广深）": "全国"}
    return aliases.get(x, x)


def similarity(a, b) -> float:
    a, b = norm_text(a), norm_text(b)
    if not a or not b:
        return 0.5 if a == b else 0.0
    if a in b or b in a:
        return min(len(a), len(b)) / max(len(a), len(b)) * 0.3 + 0.7
    return SequenceMatcher(None, a, b).ratio()


def has_common_bigram(a, b) -> bool:
    a = re.sub(r"[^\u4e00-\u9fffA-Za-z0-9]", "", s(a)).lower()
    b = re.sub(r"[^\u4e00-\u9fffA-Za-z0-9]", "", s(b)).lower()
    if len(a) < 2 or len(b) < 2:
        return False
    return any(a[i:i+2] in b for i in range(len(a)-1))


def read_csv_fallback(path: Path, **kwargs):
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return pd.read_csv(path, encoding=enc, **kwargs)
        except UnicodeDecodeError:
            pass
    raise UnicodeDecodeError("unknown", b"", 0, 1, str(path))


current_path = ROOT / "新品基础数据" / "sku底表.xlsx"
current = pd.read_excel(current_path, dtype=str)
current.columns = [s(c) for c in current.columns]

formal_summary = pd.read_csv(
    ROOT / "data-output/formal-current/phase2_sku_summary_metrics.csv",
    dtype=str, encoding="utf-8-sig", low_memory=False,
)
formal_detail = pd.read_csv(
    ROOT / "data-output/formal-current/phase2_sku_region_metrics.csv",
    dtype=str, encoding="utf-8-sig", low_memory=False,
)
candidate = pd.read_csv(
    ROOT / "versions/candidate_20260624_152752/candidate_sku_summary.csv",
    dtype=str, encoding="utf-8-sig", low_memory=False,
)
preview_detail = pd.read_csv(
    ROOT / "data-staging/formal-update/batch_20260720_175500/preview_detail.csv",
    dtype=str, encoding="utf-8-sig", low_memory=False,
)

# Current bottom-table canonical fields.
rename = {
    "编码": "current_sku", "商品名称": "product_name", "规格": "spec",
    "生产厂商": "manufacturer", "提报城市": "raw_city", "采购": "purchaser",
    "集地": "procurement", "类型": "meeting_type", "过会时间": "approval_date",
    "城市（标准化）": "scope",
}
cur = current.rename(columns=rename).copy()
for col in rename.values():
    if col not in cur.columns:
        cur[col] = ""
cur["source_row"] = range(2, len(cur) + 2)
cur["current_sku_raw"] = cur["current_sku"].map(raw_code)
cur["current_sku_digit"] = cur["current_sku"].map(digit_code)
cur["current_built"] = cur["current_sku_raw"].ne("") & ~cur["current_sku_raw"].str.contains("暂未建码", na=False)

# Candidate/formal business attributes.
old = candidate.rename(columns={
    "sku_code": "formal_sku", "specification": "spec", "raw_scope": "raw_city",
    "purchaser_display": "purchaser", "standard_procurement_type": "procurement",
    "normalized_scope": "scope",
}).copy()
old["formal_sku_raw"] = old["formal_sku"].map(raw_code)
old["formal_sku_digit"] = old["formal_sku"].map(digit_code)
old["formal_built"] = old["formal_sku_raw"].ne("")

key_fields = ["product_name", "spec", "manufacturer", "approval_date", "raw_city", "procurement"]
relaxed_fields = ["product_name", "spec", "manufacturer"]
for df in (cur, old):
    for c in key_fields:
        if c not in df.columns:
            df[c] = ""
    df["stable_key"] = df.apply(lambda r: "|".join([
        norm_text(r["product_name"]), norm_text(r["spec"]), norm_text(r["manufacturer"]),
        norm_date(r["approval_date"]), clean_city(r["raw_city"]), norm_text(r["procurement"]),
    ]), axis=1)
    df["product_key"] = df.apply(
        lambda r: "|".join(norm_text(r[c]) for c in relaxed_fields), axis=1
    )

old_by_stable = defaultdict(list)
old_by_product = defaultdict(list)
old_by_code = defaultdict(list)
for i, r in old.iterrows():
    old_by_stable[r["stable_key"]].append(i)
    old_by_product[r["product_key"]].append(i)
    old_by_code[r["formal_sku_digit"]].append(i)

cur_by_stable = defaultdict(list)
cur_by_product = defaultdict(list)
cur_by_code = defaultdict(list)
for i, r in cur.iterrows():
    cur_by_stable[r["stable_key"]].append(i)
    cur_by_product[r["product_key"]].append(i)
    if r["current_built"]:
        cur_by_code[r["current_sku_digit"]].append(i)

# Row audit of every current bottom-table row.
row_audit = []
for i, r in cur.iterrows():
    strict = old_by_stable.get(r["stable_key"], [])
    relaxed = old_by_product.get(r["product_key"], [])
    candidates = strict or relaxed
    match_level = "稳定业务主键完全匹配" if strict else ("商品名+规格+厂家匹配" if relaxed else "无正式业务记录匹配")
    old_codes = sorted({old.loc[j, "formal_sku_digit"] for j in candidates if old.loc[j, "formal_built"]})
    cur_code = r["current_sku_digit"] if r["current_built"] else ""
    same = bool(cur_code and cur_code in old_codes)
    owner_rows = old_by_code.get(cur_code, []) if cur_code else []
    owner_scored = [(
        0.5 * similarity(r["product_name"], old.loc[j, "product_name"])
        + 0.25 * similarity(r["spec"], old.loc[j, "spec"])
        + 0.25 * similarity(r["manufacturer"], old.loc[j, "manufacturer"]), j
    ) for j in owner_rows]
    owner_score, best_owner = max(owner_scored, default=(0.0, None))
    owner_malformed = bool(best_owner is not None and re.fullmatch(r"\d+", norm_text(old.loc[best_owner, "product_name"])))
    owner_product_related = bool(best_owner is not None and has_common_bigram(r["product_name"], old.loc[best_owner, "product_name"]))
    wrong_owner = bool(cur_code and owner_rows and owner_score < 0.45 and not owner_malformed and not owner_product_related)
    if owner_malformed:
        cls = "正式源字段错列"
    elif wrong_owner:
        cls = "粘贴错位（高风险）"
    elif cur_code and owner_rows and owner_score < 0.45 and owner_product_related:
        cls = "业务字段变化但SKU关系需复核"
    elif same:
        cls = "未变化"
    elif cur_code and owner_rows and owner_score >= 0.45:
        cls = "业务字段变化但SKU关系一致"
    elif not cur_code and old_codes:
        cls = "当前变为未建码"
    elif cur_code and not candidates:
        cls = "当前新增商品" if cur_code not in old_by_code else "粘贴错位"
    elif cur_code and old_codes:
        cls = "原错误编码被新编码替换"
    elif cur_code and not old_codes and candidates:
        cls = "未建码补充为已建码"
    else:
        cls = "暂时无法解释"
    row_audit.append({
        "current_row": int(r["source_row"]), "stable_key": r["stable_key"],
        "product_name": s(r["product_name"]), "spec": s(r["spec"]),
        "manufacturer": s(r["manufacturer"]), "approval_date": norm_date(r["approval_date"]),
        "raw_city": s(r["raw_city"]), "current_scope": s(r["scope"]),
        "procurement": s(r["procurement"]), "meeting_type": s(r["meeting_type"]),
        "formal_skus": ";".join(old_codes), "current_sku": s(r["current_sku_raw"]),
        "match_level": match_level, "change_class": cls,
        "sku_matches_formal_product": same, "sku_belongs_to_other_formal_product": wrong_owner,
        "sku_owner_business_similarity": round(owner_score, 4),
    })
row_audit_df = pd.DataFrame(row_audit)

# Exact set bookkeeping requested by the user (raw displayed identities, leading apostrophe removed only).
formal_original_codes = set(formal_summary["sku_code"].map(raw_code)) - {""}
formal_code_display = {digit_code(c): c for c in formal_original_codes}
formal_codes_raw = set(formal_code_display)
preview_code_col = "analysis_sku_id" if "analysis_sku_id" in preview_detail.columns else "sku_code_norm"
current_codes_raw = set(preview_detail[preview_code_col].map(digit_code)) - {""}
intersection = formal_codes_raw & current_codes_raw
removed = formal_codes_raw - current_codes_raw
added = current_codes_raw - formal_codes_raw

# Digit-normalized set, to identify pure formatting changes.
formal_raw_to_digit = {c: digit_code(formal_code_display.get(c, c)) for c in formal_codes_raw}
current_digits = {digit_code(c) for c in current_codes_raw}
format_replacements = {
    c for c in formal_codes_raw
    if formal_code_display.get(c, c) != c and c in current_digits
}

# Per-SKU business audit for the 405 removed and 162 added.
old_code_rows = defaultdict(list)
for i, r in old.iterrows():
    old_code_rows[raw_code(r["formal_sku"])].append(i)
cur_raw_code_rows = defaultdict(list)
for i, r in cur.iterrows():
    if r["current_built"]:
        cur_raw_code_rows[raw_code(r["current_sku_digit"])].append(i)

sku_change_rows = []
for code in sorted(removed):
    old_rows = old_code_rows.get(code, []) or old_by_code.get(digit_code(code), [])
    product_keys = {old.loc[i, "product_key"] for i in old_rows}
    matching_current = sorted({j for pk in product_keys for j in cur_by_product.get(pk, [])})
    current_alt_codes = sorted({cur.loc[j, "current_sku_digit"] for j in matching_current if cur.loc[j, "current_built"]})
    if code in format_replacements:
        cls = "编码格式变化"
    elif matching_current and len(current_alt_codes) == 1:
        cls = "原错误编码被新编码替换"
    elif matching_current and len(current_alt_codes) > 1:
        cls = "同一旧编码被拆分为多个新编码"
    elif matching_current and not current_alt_codes:
        cls = "当前变为未建码"
    else:
        cls = "商品记录确实从底表消失"
    rr = old.loc[old_rows[0]] if old_rows else pd.Series(dtype=object)
    sku_change_rows.append({
        "set_side": "正式版缺失", "stable_key": s(rr.get("stable_key")),
        "product_name": s(rr.get("product_name")), "spec": s(rr.get("spec")),
        "manufacturer": s(rr.get("manufacturer")), "approval_date": norm_date(rr.get("approval_date")),
        "raw_city": s(rr.get("raw_city")), "formal_sku": code,
        "current_sku": ";".join(current_alt_codes), "formal_status": "已建码",
        "current_status": "已建码" if current_alt_codes else ("未建码" if matching_current else "无记录"),
        "formal_scope": s(rr.get("scope")) or s(rr.get("raw_city")),
        "current_scope": ";".join(sorted({s(cur.loc[j, "scope"]) for j in matching_current})),
        "procurement_formal": s(rr.get("procurement")),
        "procurement_current": ";".join(sorted({s(cur.loc[j, "procurement"]) for j in matching_current})),
        "meeting_type_formal": s(rr.get("meeting_type")),
        "meeting_type_current": ";".join(sorted({s(cur.loc[j, "meeting_type"]) for j in matching_current})),
        "change_class": cls,
    })

for code in sorted(added):
    crs = cur_raw_code_rows.get(code, []) or cur_by_code.get(digit_code(code), [])
    rr = cur.loc[crs[0]] if crs else pd.Series(dtype=object)
    product_keys = {cur.loc[i, "product_key"] for i in crs}
    matching_old = sorted({j for pk in product_keys for j in old_by_product.get(pk, [])})
    old_alt_codes = sorted({old.loc[j, "formal_sku_digit"] for j in matching_old if old.loc[j, "formal_built"]})
    old_unbuilt = bool(matching_old and not old_alt_codes)
    if old_unbuilt:
        cls = "未建码补充为已建码"
    elif len(old_alt_codes) > 1:
        cls = "多个旧编码合并为一个新编码"
    elif len(old_alt_codes) == 1:
        cls = "原错误编码被新编码替换"
    elif digit_code(code) in {digit_code(x) for x in removed}:
        cls = "编码格式变化"
    elif matching_old:
        cls = "暂时无法解释"
    else:
        cls = "当前新增商品"
    sku_change_rows.append({
        "set_side": "当前版新增", "stable_key": s(rr.get("stable_key")),
        "product_name": s(rr.get("product_name")), "spec": s(rr.get("spec")),
        "manufacturer": s(rr.get("manufacturer")), "approval_date": norm_date(rr.get("approval_date")),
        "raw_city": s(rr.get("raw_city")), "formal_sku": ";".join(old_alt_codes),
        "current_sku": code, "formal_status": "已建码" if old_alt_codes else ("未建码" if matching_old else "无记录"),
        "current_status": "已建码", "formal_scope": ";".join(sorted({s(old.loc[j, "scope"]) or s(old.loc[j, "raw_city"]) for j in matching_old})),
        "current_scope": s(rr.get("scope")),
        "procurement_formal": ";".join(sorted({s(old.loc[j, "procurement"]) for j in matching_old})),
        "procurement_current": s(rr.get("procurement")),
        "meeting_type_formal": ";".join(sorted({s(old.loc[j, "meeting_type"]) for j in matching_old})),
        "meeting_type_current": s(rr.get("meeting_type")), "change_class": cls,
    })
sku_changes_df = pd.DataFrame(sku_change_rows)

# Duplicate current code audit.
dup_rows = []
for code, idxs in cur_by_code.items():
    if len(idxs) <= 1:
        continue
    products = sorted({" / ".join([s(cur.loc[i, "product_name"]), s(cur.loc[i, "spec"]), s(cur.loc[i, "manufacturer"])]) for i in idxs})
    dup_rows.append({
        "sku": code, "row_count": len(idxs), "distinct_product_count": len(products),
        "rows": ";".join(str(int(cur.loc[i, "source_row"])) for i in idxs),
        "products": " | ".join(products),
        "risk": "同一SKU对应多个商品" if len(products) > 1 else "同商品重复行",
    })
duplicates_df = pd.DataFrame(dup_rows)

# City pair reconciliation, using raw identity bookkeeping for exact 1330 intersection.
fd_code_col = "sku_code" if "sku_code" in formal_detail.columns else "编码"
fd_region_col = "region_standard" if "region_standard" in formal_detail.columns else "城市"
pd_region_col = "region_standard" if "region_standard" in preview_detail.columns else "城市"
old_pairs = {(digit_code(a), s(b)) for a, b in zip(formal_detail[fd_code_col], formal_detail[fd_region_col]) if digit_code(a) and s(b)}
new_pairs = {(digit_code(a), s(b)) for a, b in zip(preview_detail[preview_code_col], preview_detail[pd_region_col]) if digit_code(a) and s(b)}
old_removed_sku_pairs = {p for p in old_pairs if p[0] in removed}
new_added_sku_pairs = {p for p in new_pairs if p[0] in added}
shared_old = {p for p in old_pairs if p[0] in intersection}
shared_new = {p for p in new_pairs if p[0] in intersection}
shared_removed_pairs = shared_old - shared_new
shared_added_pairs = shared_new - shared_old

city_rows = []
for pair in sorted(old_removed_sku_pairs): city_rows.append({"sku": pair[0], "city": pair[1], "change": "SKU退出造成区域减少"})
for pair in sorted(shared_removed_pairs): city_rows.append({"sku": pair[0], "city": pair[1], "change": "共同SKU铺货范围变窄"})
for pair in sorted(new_added_sku_pairs): city_rows.append({"sku": pair[0], "city": pair[1], "change": "新增SKU带来区域增加"})
for pair in sorted(shared_added_pairs): city_rows.append({"sku": pair[0], "city": pair[1], "change": "共同SKU铺货范围扩大"})
city_diff_df = pd.DataFrame(city_rows)

# Duplicate SKU x city in current source before preview de-duplication.
def expand_cities(v):
    x = s(v)
    if not x:
        return []
    if "全国" in x:
        return ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
    parts = re.split(r"[,，、;；/|\s]+", x)
    return [p.strip() for p in parts if p.strip()]

source_pairs = []
for i, r in cur.iterrows():
    if not r["current_built"]:
        continue
    cities, _ = us._parse_scope_with_unknown(s(r["scope"]) or s(r["raw_city"]))
    for city in cities:
        source_pairs.append((r["current_sku_digit"], city, int(r["source_row"]), s(r["product_name"])))
sp = pd.DataFrame(source_pairs, columns=["sku", "city", "source_row", "product_name"])
if len(sp):
    d = sp.groupby(["sku", "city"], as_index=False).agg(
        occurrence_count=("source_row", "size"),
        source_rows=("source_row", lambda x: ";".join(map(str, x))),
        products=("product_name", lambda x: " | ".join(sorted(set(map(s, x))))),
    )
    source_pair_dups_df = d[d["occurrence_count"] > 1].copy()
else:
    source_pair_dups_df = pd.DataFrame()

# Random-but-deterministic 30 row spot check, prioritizing changed/mismatched rows.
spot_pool = row_audit_df.sort_values(["change_class", "current_row"]).copy()
changed = spot_pool[spot_pool["change_class"] != "未变化"]
unchanged = spot_pool[spot_pool["change_class"] == "未变化"]
spot = pd.concat([
    changed.sample(min(20, len(changed)), random_state=20260720),
    unchanged.sample(min(10, len(unchanged)), random_state=20260720),
], ignore_index=True)

# GMV audit.
formal_metrics = json.loads((ROOT / "data-output/formal-current/phase2_metrics.json").read_text(encoding="utf-8"))
candidate_metrics = json.loads((ROOT / "versions/candidate_20260624_152752/candidate_metrics.json").read_text(encoding="utf-8"))
preview = json.loads((ROOT / "data-staging/formal-update/batch_20260720_175500/preview_result.json").read_text(encoding="utf-8"))
preview_metrics = preview["preview_metrics"]
monthly = []
for month, key in [(1,"jan_qty"),(2,"feb_qty"),(3,"mar_qty"),(4,"apr_qty"),(5,"may_qty"),(6,"jun_until_17_qty"),(7,"jul_until_yesterday_qty")]:
    if key in preview_metrics:
        monthly.append({"month": month, "qty": preview_metrics.get(key, 0)})

# Controlled cross-run using the production reader and current production algorithm,
# changing only formal/current SKU×city scope. This creates no batch and writes no formal data.
sales_dfs = {}
for month in range(1, 8):
    files = sorted((ROOT / "销售数据").glob(f"{month}月*.csv"))
    if files:
        sales_dfs[month] = us._read_excel_safe(files[0], kind="sales")

formal_scope_detail = formal_detail.copy()
formal_scope_detail["sku_code_norm"] = formal_scope_detail[fd_code_col].map(digit_code)
formal_scope_detail["region_standard"] = formal_scope_detail[fd_region_col].map(s)
formal_scope_detail["is_unbuilt_sku"] = "false"
current_scope_detail = preview_detail.copy()
current_scope_detail["sku_code_norm"] = current_scope_detail[preview_code_col].map(digit_code)

formal_cross = us._compute_sales_metrics(sales_dfs, formal_scope_detail)
current_cross = us._compute_sales_metrics(sales_dfs, current_scope_detail)
cross_rows = []
for scope_name, m in (("正式范围+当前算法", formal_cross), ("当前范围+当前算法", current_cross)):
    cross_rows.append({
        "scope": scope_name, "qty": m.get("total_qty_excluding_yipan", 0),
        "gmv": m.get("gmv", 0), "gross_profit": m.get("gross_profit_amount", 0),
        "matched_sales_rows": m.get("sales_filter_audit", {}).get("sku_region_filtered_sales_rows", 0),
        "matched_unique_skus": m.get("sales_filter_audit", {}).get("gmv_unique_sku_count", 0),
        "matched_sku_regions": m.get("sales_filter_audit", {}).get("gmv_sku_region_count", 0),
    })
# Reproduce the old formal algorithm's observed behavior: aggregate all-product sales
# without applying the new-product SKU×city scope. Quantities still display Jan-Jun only.
all_qty_jan_jun = 0.0
all_gmv = 0.0
all_gp = 0.0
all_rows = 0
for month, sales in sales_dfs.items():
    mapping = us._field_mapping(sales.columns.tolist())
    qty_col = mapping.get("qty_without_yph")
    amount_col = mapping.get("sales_amount")
    profit_col = mapping.get("gross_profit")
    all_rows += len(sales)
    if month <= 6 and qty_col:
        all_qty_jan_jun += float(sales[qty_col].map(us._num).sum())
    if amount_col:
        all_gmv += float(sales[amount_col].map(us._num).sum())
    if profit_col:
        all_gp += float(sales[profit_col].map(us._num).sum())
cross_rows.append({
    "scope": "当前销售源+旧算法特征(全品未过滤)", "qty": all_qty_jan_jun,
    "gmv": all_gmv, "gross_profit": all_gp, "matched_sales_rows": all_rows,
    "matched_unique_skus": None, "matched_sku_regions": None,
})
cross_df = pd.DataFrame(cross_rows)
cross_totals = {
    scope: {k: (None if pd.isna(v) else v) for k, v in vals.items()}
    for scope, vals in cross_df.set_index("scope").to_dict("index").items()
}

summary = {
    "current_bottom_rows": len(cur),
    "current_valid_code_rows": int(cur["current_built"].sum()),
    "current_unbuilt_rows": int((~cur["current_built"]).sum()),
    "current_unique_built_codes": int(cur.loc[cur["current_built"], "current_sku_digit"].nunique()),
    "preview_unique_sku_count": preview_metrics.get("sku_count"),
    "formal_unique_sku_count": len(formal_codes_raw),
    "raw_intersection": len(intersection), "raw_removed": len(removed), "raw_added": len(added),
    "raw_net_change": len(added)-len(removed), "format_replacement_removed_count": len(format_replacements),
    "row_match_levels": row_audit_df["match_level"].value_counts().to_dict(),
    "row_change_classes": row_audit_df["change_class"].value_counts().to_dict(),
    "sku_change_classes": {
        f"{side}|{cls}": int(n)
        for (side, cls), n in sku_changes_df.groupby(["set_side","change_class"]).size().items()
    },
    "duplicate_code_count": int(len(duplicates_df)),
    "duplicate_code_cross_product_count": int((duplicates_df.get("distinct_product_count", pd.Series(dtype=int)) > 1).sum()),
    "source_duplicate_sku_city_pairs": int(len(source_pair_dups_df)),
    "source_duplicate_sku_city_extra_rows": int((source_pair_dups_df.get("occurrence_count", pd.Series(dtype=int)) - 1).sum()),
    "city_pairs": {
        "formal": len(old_pairs), "current": len(new_pairs),
        "removed_sku_region_loss": len(old_removed_sku_pairs),
        "shared_sku_scope_loss": len(shared_removed_pairs),
        "added_sku_region_gain": len(new_added_sku_pairs),
        "shared_sku_scope_gain": len(shared_added_pairs),
        "reconciled_net": len(new_added_sku_pairs)+len(shared_added_pairs)-len(old_removed_sku_pairs)-len(shared_removed_pairs),
    },
    "gmv": {
        "formal_current": formal_metrics.get("gmv"),
        "formal_candidate": candidate_metrics.get("total_gmv"),
        "current_preview": preview_metrics.get("gmv"),
        "formal_current_qty": formal_metrics.get("total_qty_excluding_yipan"),
        "formal_candidate_qty": candidate_metrics.get("total_sales_qty_excluding_yipan"),
        "current_preview_qty": preview_metrics.get("total_qty_excluding_yipan"),
        "current_monthly_qty": monthly,
        "current_monthly_qty_sum": sum(float(x["qty"] or 0) for x in monthly),
        "controlled_cross_run": cross_totals,
    },
}

row_audit_df.to_csv(OUT / "row_audit.csv", index=False, encoding="utf-8-sig")
sku_changes_df.to_csv(OUT / "sku_changes.csv", index=False, encoding="utf-8-sig")
duplicates_df.to_csv(OUT / "duplicate_codes.csv", index=False, encoding="utf-8-sig")
source_pair_dups_df.to_csv(OUT / "duplicate_sku_city.csv", index=False, encoding="utf-8-sig")
city_diff_df.to_csv(OUT / "city_diff.csv", index=False, encoding="utf-8-sig")
spot.to_csv(OUT / "spotcheck_30.csv", index=False, encoding="utf-8-sig")
cross_df.to_csv(OUT / "gmv_cross_run.csv", index=False, encoding="utf-8-sig")
(OUT / "audit_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
print(json.dumps(summary, ensure_ascii=False, indent=2, default=str))
