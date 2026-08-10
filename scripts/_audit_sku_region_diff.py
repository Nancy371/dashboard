"""逐SKU对比预览与正式SKU×区域差异 - 完整版"""
import pandas as pd
import json
import os
import sys
sys.stdout.reconfigure(encoding='utf-8')

# ---- 配置 ----
REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
JC = "集采"
DC = "地采"

# 加载scope_rules.json
with open("config/scope_rules.json", encoding="utf-8") as f:
    SCOPE_CFG = json.load(f)

def parse_scope(value: str) -> list[str]:
    text = str(value or "")
    if not text:
        return []
    all_regions = SCOPE_CFG.get("regions", REGIONS)
    national_kw = SCOPE_CFG.get("national_scope_keywords", ["全国", "集采"])
    if any(kw in text for kw in national_kw):
        return list(all_regions)
    out: list[str] = []
    for alias, cities in SCOPE_CFG.get("region_aliases", {}).items():
        if alias in text:
            for c in cities:
                if c not in out:
                    out.append(c)
    for city, store_names in SCOPE_CFG.get("city_store_names", {}).items():
        if any(sn in text for sn in store_names):
            if city not in out:
                out.append(city)
    for r in all_regions:
        if r in text and r not in out:
            out.append(r)
    for alias, target in SCOPE_CFG.get("region_name_aliases", {}).items():
        if alias in text and target not in out:
            out.append(target)
    return out

# ---- 1. 读取正式版本SKU×区域明细 ----
formal_path = "versions/candidate_20260624_152752/sku_region_detail.csv"
print(f"读取正式版本: {formal_path}")
formal_df = pd.read_csv(formal_path, dtype=str)
print(f"正式明细行数: {len(formal_df)}")
print(f"正式明细列: {formal_df.columns.tolist()[:10]}")

# 找SKU和区域列
sku_col_f = None
region_col_f = None
ptype_col_f = None
scope_col_f = None
for c in formal_df.columns:
    cl = str(c).lower().strip()
    if 'sku' in cl and 'code' in cl and sku_col_f is None:
        sku_col_f = c
    if c == 'region_standard' or (cl == 'region_standard'):
        region_col_f = c
    if 'procurement' in cl and 'type' in cl and ptype_col_f is None:
        ptype_col_f = c
    if 'scope' in cl and 'raw' in cl:
        scope_col_f = c

print(f"正式SKU列: {sku_col_f}, 区域列: {region_col_f}, 采购类型列: {ptype_col_f}, 铺货范围列: {scope_col_f}")

# 过滤有效SKU
mask_f = formal_df[sku_col_f].astype(str).str.strip().apply(lambda x: x not in ['', 'nan', 'None'])
formal_valid = formal_df[mask_f].copy()
formal_valid['sku_clean'] = formal_valid[sku_col_f].astype(str).str.strip()
formal_valid['region_clean'] = formal_valid[region_col_f].astype(str).str.strip()

formal_pairs = set(zip(formal_valid['sku_clean'], formal_valid['region_clean']))
print(f"正式有效SKU×区域对: {len(formal_pairs)}")
print(f"正式唯一SKU数: {formal_valid['sku_clean'].nunique()}")

# ---- 2. 从源文件重新计算预览SKU×区域明细 ----
# 使用与update_service相同的_read_excel_safe逻辑
# 但由于Excel格式复杂(合并单元格等)，直接使用正式版本的数据源
# 读取新品基础数据
np_path = "新品基础数据/新品基础数据.xlsx"
sp_path = "新品基础数据/运动式补品基础数据.xlsx"

# 直接使用backend的_read_excel_safe
sys.path.insert(0, '.')
# 先检查是否能导入
try:
    from backend.app.services.update_service import _read_excel_safe, _field_mapping
    print("成功导入_read_excel_safe")
    np_df = _read_excel_safe(np_path, kind="new_product")
    sp_df = _read_excel_safe(sp_path, kind="new_product")
except Exception as e:
    print(f"导入_read_excel_safe失败: {e}")
    print("使用pandas直接读取...")
    np_df = pd.read_excel(np_path, dtype=str)
    sp_df = pd.read_excel(sp_path, dtype=str)

print(f"新品行数: {len(np_df)}, 运动式补品行数: {len(sp_df)}")

# 字段映射
def find_col(cols, keywords):
    for c in cols:
        cl = str(c).lower().strip()
        for k in keywords:
            if k in cl:
                return c
    return None

np_cols = np_df.columns.tolist()
sp_cols = sp_df.columns.tolist()
np_mapping = _field_mapping(np_cols)
sp_mapping = _field_mapping(sp_cols)

# 标准化
for df, m in [(np_df, np_mapping), (sp_df, sp_mapping)]:
    df["sku_code_norm"] = df[m["sku_code"]].astype(str).str.strip() if m.get("sku_code") else ""
    df["raw_scope"] = df[m["region"]].astype(str).str.strip() if m.get("region") else ""
    df["ptype_raw"] = df[m["procurement_type"]].astype(str).str.strip() if m.get("procurement_type") else ""

np_df["__source__"] = "新品"
sp_df["__source__"] = "运动式补品"

combined = pd.concat([np_df, sp_df], ignore_index=True)
combined = combined.drop_duplicates(subset=["sku_code_norm"], keep="first")
combined = combined[combined["sku_code_norm"] != ""]
combined = combined[combined["sku_code_norm"] != "nan"]

combined["ptype_std"] = combined["ptype_raw"].apply(lambda x: JC if x == JC else DC)
combined["scope_parsed"] = combined["raw_scope"].map(parse_scope)

# 展开SKU×区域
preview_rows = []
for _, row in combined.iterrows():
    scope = row["scope_parsed"]
    sku = row["sku_code_norm"]
    if not scope:
        continue
    for r in scope:
        preview_rows.append({"sku_code": sku, "region": r, "ptype": row["ptype_std"], "raw_scope": row["raw_scope"]})

preview_detail = pd.DataFrame(preview_rows)
print(f"\n预览SKU×区域: {len(preview_detail)} 行, SKU数: {preview_detail['sku_code'].nunique()}")

preview_pairs = set(zip(preview_detail["sku_code"], preview_detail["region"]))
print(f"预览唯一SKU×区域对: {len(preview_pairs)}")

# ---- 3. 逐SKU×区域对比 ----
added = preview_pairs - formal_pairs
removed = formal_pairs - preview_pairs
common = formal_pairs & preview_pairs

print(f"\n{'='*60}")
print(f"逐SKU×区域对比结果")
print(f"{'='*60}")
print(f"正式SKU×区域数: {len(formal_pairs)}")
print(f"预览SKU×区域数: {len(preview_pairs)}")
print(f"共同: {len(common)}")
print(f"新增(预览有/正式无): {len(added)}")
print(f"减少(正式有/预览无): {len(removed)}")
print(f"净差异: +{len(added) - len(removed)}")

# ---- 4. 新增区域按SKU统计 ----
added_by_sku = {}
for sku, region in added:
    if sku not in added_by_sku:
        added_by_sku[sku] = []
    added_by_sku[sku].append(region)

print(f"\n--- 新增区域(预览有/正式无) ---")
print(f"涉及SKU数: {len(added_by_sku)}")

# 按新增区域数排序
sorted_added = sorted(added_by_sku.items(), key=lambda x: -len(x[1]))
for sku, regions in sorted_added[:30]:
    sku_row = combined[combined["sku_code_norm"] == sku]
    ptype = sku_row["ptype_std"].iloc[0] if len(sku_row) > 0 else "?"
    raw_scope = sku_row["raw_scope"].iloc[0] if len(sku_row) > 0 else "?"
    scope_parsed = parse_scope(raw_scope) if raw_scope and raw_scope != "nan" else []
    print(f"  SKU={sku[:20]}, ptype={ptype}, scope_parse={len(scope_parsed)}城, raw='{raw_scope[:50]}', 新增区域={sorted(regions)}")

# ---- 5. 减少区域按SKU统计 ----
removed_by_sku = {}
for sku, region in removed:
    if sku not in removed_by_sku:
        removed_by_sku[sku] = []
    removed_by_sku[sku].append(region)

print(f"\n--- 减少区域(正式有/预览无) ---")
print(f"涉及SKU数: {len(removed_by_sku)}")
sorted_removed = sorted(removed_by_sku.items(), key=lambda x: -len(x[1]))
for sku, regions in sorted_removed[:30]:
    sku_row = combined[combined["sku_code_norm"] == sku]
    ptype = sku_row["ptype_std"].iloc[0] if len(sku_row) > 0 else "?"
    raw_scope = sku_row["raw_scope"].iloc[0] if len(sku_row) > 0 else "?"
    scope_parsed = parse_scope(raw_scope) if raw_scope and raw_scope != "nan" else []
    print(f"  SKU={sku[:20]}, ptype={ptype}, scope_parse={len(scope_parsed)}城, raw='{raw_scope[:50]}', 减少区域={sorted(regions)}")

# ---- 6. 分类统计 ----
# 新增区域中：集采/地采分布
added_ptype_count = {"集采": 0, "地采": 0}
added_ptype_sku = {"集采": 0, "地采": 0}
for sku, regions in added_by_sku.items():
    sku_row = combined[combined["sku_code_norm"] == sku]
    ptype = sku_row["ptype_std"].iloc[0] if len(sku_row) > 0 else "?"
    if ptype in added_ptype_count:
        added_ptype_count[ptype] += len(regions)
        added_ptype_sku[ptype] += 1

print(f"\n--- 新增区域按采购类型分布 ---")
for pt in ["集采", "地采"]:
    print(f"  {pt}: {added_ptype_count[pt]} 条SKU×区域, {added_ptype_sku[pt]} 个SKU")

# 新增区域中：scope解析宽度分布
scope_width_dist = {}
for sku, regions in added_by_sku.items():
    w = len(regions)
    scope_width_dist[w] = scope_width_dist.get(w, 0) + 1
print(f"\n--- 新增区域按scope宽度分布 ---")
for w in sorted(scope_width_dist.keys()):
    print(f"  新增{w}城: {scope_width_dist[w]} 个SKU")

# 减少区域中：集采/地采分布
removed_ptype_count = {"集采": 0, "地采": 0}
removed_ptype_sku = {"集采": 0, "地采": 0}
for sku, regions in removed_by_sku.items():
    # 从正式数据获取采购类型
    f_rows = formal_valid[formal_valid['sku_clean'] == sku]
    if len(f_rows) > 0:
        ptype = str(f_rows[ptype_col_f].iloc[0]).strip() if ptype_col_f else "?"
    else:
        ptype = "?"
    # 简化：只看集采/地采
    if "集采" in ptype:
        removed_ptype_count["集采"] += len(regions)
        removed_ptype_sku["集采"] += 1
    elif "地采" in ptype:
        removed_ptype_count["地采"] += len(regions)
        removed_ptype_sku["地采"] += 1

print(f"\n--- 减少区域按采购类型分布 ---")
for pt in ["集采", "地采"]:
    print(f"  {pt}: {removed_ptype_count[pt]} 条SKU×区域, {removed_ptype_sku[pt]} 个SKU")

# ---- 7. 正式版本中集采SKU的区域分布 ----
jc_formal = formal_valid[formal_valid[ptype_col_f].astype(str).str.strip() == "集采"]
jc_formal_pairs = set(zip(jc_formal['sku_clean'], jc_formal['region_clean']))
print(f"\n--- 正式版本集采SKU×区域: {len(jc_formal_pairs)} ---")
jc_formal_by_sku = jc_formal.groupby('sku_clean').size()
print(f"集采SKU数: {jc_formal_by_sku.shape[0]}")
print(f"集采SKU区域数分布:")
print(jc_formal_by_sku.value_counts().sort_index().to_string())

# 正式版本中地采SKU
dc_formal = formal_valid[formal_valid[ptype_col_f].astype(str).str.strip() == "地采"]
dc_formal_pairs = set(zip(dc_formal['sku_clean'], dc_formal['region_clean']))
print(f"\n--- 正式版本地采SKU×区域: {len(dc_formal_pairs)} ---")
dc_formal_by_sku = dc_formal.groupby('sku_clean').size()
print(f"地采SKU数: {dc_formal_by_sku.shape[0]}")
print(f"地采SKU区域数分布:")
print(dc_formal_by_sku.value_counts().sort_index().head(20).to_string())

# ---- 8. 预览中集采/地采SKU的区域分布 ----
jc_preview = preview_detail[preview_detail["ptype"] == "集采"]
jc_preview_by_sku = jc_preview.groupby("sku_code").size()
print(f"\n--- 预览集采SKU×区域: {len(jc_preview)} ---")
print(f"集采SKU数: {jc_preview_by_sku.shape[0]}")
print(f"集采SKU区域数分布:")
print(jc_preview_by_sku.value_counts().sort_index().to_string())

dc_preview = preview_detail[preview_detail["ptype"] == "地采"]
dc_preview_by_sku = dc_preview.groupby("sku_code").size()
print(f"\n--- 预览地采SKU×区域: {len(dc_preview)} ---")
print(f"地采SKU数: {dc_preview_by_sku.shape[0]}")
print(f"地采SKU区域数分布:")
print(dc_preview_by_sku.value_counts().sort_index().head(20).to_string())

print(f"\n{'='*60}")
print(f"总结: 正式{len(formal_pairs)} → 预览{len(preview_pairs)}, 差异+{len(added)-len(removed)}")
print(f"新增{len(added)}条, 减少{len(removed)}条")
print(f"{'='*60}")