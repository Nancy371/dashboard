"""诊断18行铺货范围无法展开的明细"""
import pandas as pd
import sys
sys.path.insert(0, '.')
from backend.app.services.update_service import _read_excel_safe, _field_mapping, _parse_scope, _find_field, REGIONS

# 1. 读取新品基础数据
np_path = "新品基础数据/新品基础数据.xlsx"
np_df = _read_excel_safe(np_path, kind="new_product")
print(f"新品基础数据: {len(np_df)} 行, {len(np_df.columns)} 列")

# 2. 读取运动式补品
sp_path = "新品基础数据/运动式补品基础数据.xlsx"
sp_df = _read_excel_safe(sp_path, kind="new_product")
print(f"运动式补品: {len(sp_df)} 行, {len(sp_df.columns)} 列")

# 3. 找到字段映射
np_cols = np_df.columns.tolist()
sp_cols = sp_df.columns.tolist()

np_mapping = _field_mapping(np_cols)
sp_mapping = _field_mapping(sp_cols)

sku_col_np = np_mapping.get("sku_code")
name_col_np = np_mapping.get("product_name")
scope_col_np = np_mapping.get("region")
ptype_col_np = np_mapping.get("procurement_type")
purchaser_col_np = np_mapping.get("purchaser")

sku_col_sp = sp_mapping.get("sku_code")
name_col_sp = sp_mapping.get("product_name")
scope_col_sp = sp_mapping.get("region")
ptype_col_sp = sp_mapping.get("procurement_type")

print(f"\n新品字段映射: sku={sku_col_np}, name={name_col_np}, scope={scope_col_np}, ptype={ptype_col_np}, purchaser={purchaser_col_np}")
print(f"运动式补品字段映射: sku={sku_col_sp}, name={name_col_sp}, scope={scope_col_sp}, ptype={ptype_col_sp}")

# 4. 找出铺货范围无法解析的行
def find_unparsed(df, sku_col, name_col, scope_col, ptype_col, source_name):
    results = []
    if not scope_col:
        print(f"  {source_name}: 无铺货范围列")
        return results
    
    for idx, row in df.iterrows():
        scope_val = str(row[scope_col]).strip() if scope_col else ""
        if scope_val and scope_val != "nan" and len(_parse_scope(scope_val)) == 0:
            sku = str(row[sku_col]).strip() if sku_col else ""
            name = str(row[name_col]).strip() if name_col else ""
            ptype = str(row[ptype_col]).strip() if ptype_col else ""
            results.append({
                "sku_code": sku,
                "product_name": name,
                "procurement_type": ptype,
                "raw_scope": scope_val,
                "source": source_name,
                "row_index": idx + 2,  # Excel行号(1-based + header)
            })
    return results

print("\n=== 新品基础数据中无法解析的铺货范围 ===")
np_unparsed = find_unparsed(np_df, sku_col_np, name_col_np, scope_col_np, ptype_col_np, "新品基础数据")
print(f"  共 {len(np_unparsed)} 行")

print("\n=== 运动式补品中无法解析的铺货范围 ===")
sp_unparsed = find_unparsed(sp_df, sku_col_sp, name_col_sp, scope_col_sp, ptype_col_sp, "运动式补品")
print(f"  共 {len(sp_unparsed)} 行")

all_unparsed = np_unparsed + sp_unparsed
print(f"\n=== 合计: {len(all_unparsed)} 行 ===")

# 5. 输出明细
print("\n" + "=" * 120)
print("序号 | SKU编码 | 商品名称 | 采购类型 | 原始铺货范围 | 来源 | 行号 | 解析结果")
print("-" * 120)
for i, r in enumerate(all_unparsed, 1):
    parsed = _parse_scope(r["raw_scope"])
    print(f"{i:3d} | {r['sku_code'][:15]:15s} | {r['product_name'][:20]:20s} | {r['procurement_type']:6s} | {r['raw_scope'][:30]:30s} | {r['source']:8s} | {r['row_index']:4d} | {parsed}")

# 6. 按原始铺货范围文本归类
print("\n" + "=" * 80)
print("按原始铺货范围文本归类:")
print("-" * 80)
from collections import Counter
scope_texts = [r["raw_scope"] for r in all_unparsed]
scope_counter = Counter(scope_texts)
for text, count in scope_counter.most_common():
    parsed = _parse_scope(text)
    print(f"  [{count}次] '{text}' → 解析结果: {parsed}")

# 7. 检查重复SKU
print("\n" + "=" * 80)
print("重复SKU检查:")
print("-" * 80)
np_skus = set(np_df[sku_col_np].astype(str).str.strip().unique()) if sku_col_np else set()
sp_skus = set(sp_df[sku_col_sp].astype(str).str.strip().unique()) if sku_col_sp else set()
overlap = np_skus & sp_skus
print(f"新品SKU数: {len(np_skus)}")
print(f"运动式补品SKU数: {len(sp_skus)}")
print(f"重合SKU数: {len(overlap)}")

# 检查unparsed中是否有重合SKU
unparsed_skus = {r["sku_code"] for r in all_unparsed if r["sku_code"] and r["sku_code"] != "nan"}
overlap_in_unparsed = unparsed_skus & overlap
print(f"无法解析行中的SKU与重合SKU交集: {len(overlap_in_unparsed)}")
if overlap_in_unparsed:
    for sku in sorted(overlap_in_unparsed):
        np_scope = ""
        sp_scope = ""
        if sku_col_np and scope_col_np:
            np_rows = np_df[np_df[sku_col_np].astype(str).str.strip() == sku]
            if len(np_rows) > 0:
                np_scope = str(np_rows.iloc[0][scope_col_np]).strip()
        if sku_col_sp and scope_col_sp:
            sp_rows = sp_df[sp_df[sku_col_sp].astype(str).str.strip() == sku]
            if len(sp_rows) > 0:
                sp_scope = str(sp_rows.iloc[0][scope_col_sp]).strip()
        print(f"  SKU {sku}: 新品铺货范围='{np_scope}', 运动式补品铺货范围='{sp_scope}'")

# 8. 检查unparsed SKU在新品中是否有有效铺货范围
print("\n" + "=" * 80)
print("unparsed SKU是否在新品基础数据中有有效铺货范围:")
print("-" * 80)
for r in all_unparsed:
    sku = r["sku_code"]
    if r["source"] == "运动式补品" and sku_col_np and scope_col_np:
        np_rows = np_df[np_df[sku_col_np].astype(str).str.strip() == sku]
        if len(np_rows) > 0:
            np_scope_val = str(np_rows.iloc[0][scope_col_np]).strip()
            np_parsed = _parse_scope(np_scope_val)
            print(f"  SKU {sku}: 运动式补品铺货范围='{r['raw_scope']}'(无法解析), 新品铺货范围='{np_scope_val}' → {np_parsed}")
        else:
            print(f"  SKU {sku}: 运动式补品铺货范围='{r['raw_scope']}'(无法解析), 新品中不存在此SKU")

# 9. 历史正式基线重复SKU对比
print("\n" + "=" * 80)
print("重复SKU数量变化说明:")
print("-" * 80)
print(f"本次新品与运动式补品重复SKU = {len(overlap)}")
print(f"历史正式基线重复SKU = 78")
print(f"差异 = {len(overlap) - 78}")
# 找出新增的1个重合SKU
if len(overlap) > 78:
    print("需对比历史基线确认新增重合SKU")

# 10. 检查预览中是否被排除
print("\n" + "=" * 80)
print("预览影响分析:")
print("-" * 80)
# 读取预览结果
import json
import os
preview_path = None
batch_dir = "data-staging/formal-update"
if os.path.exists(batch_dir):
    for d in sorted(os.listdir(batch_dir)):
        bp = os.path.join(batch_dir, d)
        if os.path.isdir(bp) and d.startswith("batch_"):
            pp = os.path.join(bp, "preview_result.json")
            if os.path.exists(pp):
                preview_path = pp

if preview_path:
    pr = json.load(open(preview_path, encoding='utf-8'))
    pm = pr.get("preview_metrics", {})
    print(f"预览SKU数: {pm.get('sku_count')}")
    print(f"预览SKU×区域数: {pm.get('sku_region_count')}")
    print(f"铺货范围未识别SKU数: {pm.get('unresolved_scope_sku_count')}")
    print(f"周五完全未匹配SKU数: {pm.get('weekly_unmatched_sku_count')}")
else:
    print("无预览结果文件")