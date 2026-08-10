"""审计SKU×区域展开逻辑：统计集采/地采SKU展开区域数分布"""
import pandas as pd
import json
import sys
sys.path.insert(0, '.')
from backend.app.services.update_service import (
    _read_excel_safe, _field_mapping, _parse_scope, REGIONS, JC, DC
)

# 1. 读取新品基础数据
np_path = "新品基础数据/新品基础数据.xlsx"
np_df = _read_excel_safe(np_path, kind="new_product")
np_cols = np_df.columns.tolist()
np_mapping = _field_mapping(np_cols)
sku_col = np_mapping.get("sku_code")
scope_col = np_mapping.get("region")
ptype_col = np_mapping.get("procurement_type")

# 2. 读取运动式补品
sp_path = "新品基础数据/运动式补品基础数据.xlsx"
sp_df = _read_excel_safe(sp_path, kind="new_product")
sp_cols = sp_df.columns.tolist()
sp_mapping = _field_mapping(sp_cols)
sp_sku_col = sp_mapping.get("sku_code")
sp_scope_col = sp_mapping.get("region")
sp_ptype_col = sp_mapping.get("procurement_type")

# 3. 合并并去重(新品优先)
np_df["__source__"] = "新品"
sp_df["__source__"] = "运动式补品"

# 标准化列名
for df, m in [(np_df, np_mapping), (sp_df, sp_mapping)]:
    df["sku_code_norm"] = df[m["sku_code"]].astype(str).str.strip() if m.get("sku_code") else ""
    df["raw_scope"] = df[m["region"]].astype(str).str.strip() if m.get("region") else ""
    df["ptype_raw"] = df[m["procurement_type"]].astype(str).str.strip() if m.get("procurement_type") else ""

# 去重
combined = pd.concat([np_df, sp_df], ignore_index=True)
combined = combined.drop_duplicates(subset=["sku_code_norm"], keep="first")

# 标准化采购类型
combined["ptype_std"] = combined["ptype_raw"].apply(lambda x: JC if x == JC else DC)

# 解析铺货范围
combined["scope_parsed"] = combined["raw_scope"].map(_parse_scope)
combined["scope_count"] = combined["scope_parsed"].apply(len)

# 4. 统计
print("=" * 80)
print("SKU×区域展开逻辑审计")
print("=" * 80)
print(f"总SKU数: {len(combined)}")
print(f"集采SKU数: {int((combined['ptype_std']==JC).sum())}")
print(f"地采SKU数: {int((combined['ptype_std']==DC).sum())}")

# 5. 按展开区域数分布
print("\n--- 按scope解析结果分布(仅_parse_scope,不含集采强制11城) ---")
from collections import Counter
jc_scope_counts = Counter()
dc_scope_counts = Counter()
for _, row in combined.iterrows():
    cnt = row["scope_count"]
    if row["ptype_std"] == JC:
        jc_scope_counts[cnt] += 1
    else:
        dc_scope_counts[cnt] += 1

all_counts = sorted(set(list(jc_scope_counts.keys()) + list(dc_scope_counts.keys())))
print(f"{'展开区域数':>10s} | {'集采SKU数':>10s} | {'地采SKU数':>10s}")
print("-" * 40)
for cnt in all_counts:
    print(f"{cnt:10d} | {jc_scope_counts.get(cnt,0):10d} | {dc_scope_counts.get(cnt,0):10d}")

# 6. 集采SKU中scope解析为11城的占比
jc_11 = int(((combined["ptype_std"]==JC) & (combined["scope_count"]==11)).sum())
jc_total = int((combined["ptype_std"]==JC).sum())
jc_0 = int(((combined["ptype_std"]==JC) & (combined["scope_count"]==0)).sum())
print(f"\n集采SKU中scope解析=11城: {jc_11}/{jc_total} ({jc_11/jc_total*100:.1f}%)")
print(f"集采SKU中scope解析=0(无法解析): {jc_0}/{jc_total} ({jc_0/jc_total*100:.1f}%)")

# 7. 如果集采强制11城，SKU×区域总数
jc_sku_count = int((combined["ptype_std"]==JC).sum())
dc_rows = 0
for _, row in combined.iterrows():
    if row["ptype_std"] == DC:
        dc_rows += len(row["scope_parsed"])
forced_total = jc_sku_count * 11 + dc_rows
print(f"\n--- 当前update_service逻辑(集采强制11城) ---")
print(f"集采SKU×11城: {jc_sku_count} × 11 = {jc_sku_count * 11}")
print(f"地采SKU×解析区域: {dc_rows}")
print(f"强制展开总SKU×区域: {forced_total}")

# 8. 如果集采也按scope解析
jc_rows = 0
for _, row in combined.iterrows():
    if row["ptype_std"] == JC:
        jc_rows += len(row["scope_parsed"])
scope_only_total = jc_rows + dc_rows
print(f"\n--- 修正后逻辑(集采也按scope解析) ---")
print(f"集采SKU×scope解析区域: {jc_rows}")
print(f"地采SKU×解析区域: {dc_rows}")
print(f"scope解析总SKU×区域: {scope_only_total}")

# 9. 集采scope=0的SKU明细(这些是会被强制11城的)
print(f"\n--- 集采SKU中scope解析=0的明细 ---")
jc_unparsed = combined[(combined["ptype_std"]==JC) & (combined["scope_count"]==0)]
for _, row in jc_unparsed.iterrows():
    print(f"  SKU={row['sku_code_norm'][:15]}, scope='{row['raw_scope'][:40]}'")