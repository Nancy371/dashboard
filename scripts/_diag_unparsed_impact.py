"""检查3行地采不可修复行对SKU×区域的影响 + 79vs78重复SKU差异"""
import pandas as pd
import json
import sys
sys.path.insert(0, '.')
from backend.app.services.update_service import _read_excel_safe, _field_mapping, _parse_scope, REGIONS

# 1. 读取新品基础数据
np_path = "新品基础数据/新品基础数据.xlsx"
np_df = _read_excel_safe(np_path, kind="new_product")
np_cols = np_df.columns.tolist()
np_mapping = _field_mapping(np_cols)
sku_col_np = np_mapping.get("sku_code")
scope_col_np = np_mapping.get("region")
ptype_col_np = np_mapping.get("procurement_type")

# 2. 读取运动式补品
sp_path = "新品基础数据/运动式补品基础数据.xlsx"
sp_df = _read_excel_safe(sp_path, kind="new_product")
sp_cols = sp_df.columns.tolist()
sp_mapping = _field_mapping(sp_cols)
sku_col_sp = sp_mapping.get("sku_code")

# 3. 找出修复后仍无法解析的地采行
unparsed_dc_skus = []
for idx, row in np_df.iterrows():
    scope_val = str(row[scope_col_np]).strip() if scope_col_np else ""
    ptype_val = str(row[ptype_col_np]).strip() if ptype_col_np else ""
    if scope_val and scope_val != "nan" and len(_parse_scope(scope_val)) == 0:
        if "集采" not in ptype_val:  # 只看地采
            sku = str(row[sku_col_np]).strip() if sku_col_np else ""
            unparsed_dc_skus.append(sku)

print("=" * 80)
print("3行地采不可修复行对SKU×区域的影响分析")
print("=" * 80)
print(f"地采unparsed有效SKU: {[s for s in unparsed_dc_skus if s and s != 'nan']}")

# 4. 检查这些SKU是否在运动式补品中有有效铺货范围
sp_skus = set(sp_df[sku_col_sp].astype(str).str.strip().unique()) if sku_col_sp else set()
for sku in unparsed_dc_skus:
    if sku and sku != "nan":
        in_sp = sku in sp_skus
        print(f"  SKU {sku}: 在运动式补品中={'是' if in_sp else '否'}")

# 5. 检查这些SKU是否在预览结果中（通过周五数据匹配）
preview_path = "data-staging/formal-update/batch_20260629_114307/preview_result.json"
try:
    pr = json.load(open(preview_path, encoding='utf-8'))
    pm = pr.get("preview_metrics", {})
    print(f"\n预览指标:")
    print(f"  SKU数: {pm.get('sku_count')}")
    print(f"  SKU×区域数: {pm.get('sku_region_count')}")
    print(f"  铺货范围未识别SKU数: {pm.get('unresolved_scope_sku_count')}")
    print(f"  周五完全未匹配SKU数: {pm.get('weekly_unmatched_sku_count')}")
except:
    print("无法读取预览结果")

# 6. 79 vs 78 重复SKU差异分析
print("\n" + "=" * 80)
print("79 vs 78 重复SKU差异分析")
print("=" * 80)
np_skus = set(np_df[sku_col_np].astype(str).str.strip().unique()) if sku_col_np else set()
sp_skus = set(sp_df[sku_col_sp].astype(str).str.strip().unique()) if sku_col_sp else set()
current_overlap = np_skus & sp_skus
print(f"当前新品SKU数: {len(np_skus)}")
print(f"当前运动式补品SKU数: {len(sp_skus)}")
print(f"当前重合SKU数: {len(current_overlap)}")
print(f"历史基线重合SKU数: 78")
print(f"差异: {len(current_overlap) - 78}")

# 读取历史基线重合SKU
import os
baseline_path = "data-output/78个重复SKU属性优先级与冲突审计.xlsx"
if os.path.exists(baseline_path):
    bl_df = pd.read_excel(baseline_path)
    bl_sku_col = None
    for c in bl_df.columns:
        if 'sku' in str(c).lower() or '编码' in str(c) or '商品id' in str(c):
            bl_sku_col = c
            break
    if bl_sku_col:
        baseline_skus = set(bl_df[bl_sku_col].astype(str).str.strip().unique())
        new_skus = current_overlap - baseline_skus
        removed_skus = baseline_skus - current_overlap
        print(f"\n新增重合SKU ({len(new_skus)}个):")
        for s in sorted(new_skus):
            print(f"  {s}")
        if removed_skus:
            print(f"减少重合SKU ({len(removed_skus)}个):")
            for s in sorted(removed_skus):
                print(f"  {s}")
    else:
        print(f"基线文件列名: {bl_df.columns.tolist()}")
else:
    print("历史基线文件不存在，无法对比")