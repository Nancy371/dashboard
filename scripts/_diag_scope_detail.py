"""18行铺货范围明细：输出采购类型+是否影响SKU×区域"""
import pandas as pd
import sys
sys.path.insert(0, '.')
from backend.app.services.update_service import _read_excel_safe, _field_mapping, _parse_scope, REGIONS

# 读取新品基础数据
np_path = "新品基础数据/新品基础数据.xlsx"
np_df = _read_excel_safe(np_path, kind="new_product")
np_cols = np_df.columns.tolist()
np_mapping = _field_mapping(np_cols)

sku_col = np_mapping.get("sku_code")
name_col = np_mapping.get("product_name")
scope_col = np_mapping.get("region")
ptype_col = np_mapping.get("procurement_type")

# 找出铺货范围无法解析的行
unparsed = []
for idx, row in np_df.iterrows():
    scope_val = str(row[scope_col]).strip() if scope_col else ""
    if scope_val and scope_val != "nan" and len(_parse_scope(scope_val)) == 0:
        sku = str(row[sku_col]).strip() if sku_col else ""
        name = str(row[name_col]).strip() if name_col else ""
        ptype = str(row[ptype_col]).strip() if ptype_col else ""
        unparsed.append({
            "sku_code": sku,
            "product_name": name,
            "procurement_type": ptype,
            "raw_scope": scope_val,
            "row_index": idx + 2,
        })

# 按原因分类输出
print("=" * 100)
print(f"18行铺货范围无法解析明细 (全部来自新品基础数据)")
print("=" * 100)
jc_count = 0
dc_count = 0
for i, r in enumerate(unparsed, 1):
    ptype_label = "集采" if "集采" in r["procurement_type"] else "地采"
    if ptype_label == "集采":
        jc_count += 1
    else:
        dc_count += 1
    impact = "不影响(集采自动展开)" if ptype_label == "集采" else "影响(地采需解析scope)"
    print(f"{i:2d} | {r['sku_code'][:15]:15s} | {ptype_label} | {r['raw_scope'][:35]:35s} | {impact}")

print(f"\n集采行: {jc_count} (scope解析失败不影响结果)")
print(f"地采行: {dc_count} (scope解析失败影响SKU×区域)")

# 地采行中，格式变体可修复的
print("\n" + "=" * 100)
print("地采行分类:")
print("-" * 100)
fixable = 0
unfixable = 0
for r in unparsed:
    ptype_label = "集采" if "集采" in r["procurement_type"] else "地采"
    if ptype_label != "地采":
        continue
    scope = r["raw_scope"]
    if scope in ("京津", "广东", "川渝", "全仓"):
        fixable += 1
        print(f"  可修复(格式变体): SKU={r['sku_code'][:15]}, scope='{scope}'")
    else:
        unfixable += 1
        print(f"  不可修复(门店名/无意义文本): SKU={r['sku_code'][:15]}, scope='{scope[:30]}'")

print(f"\n地采可修复: {fixable}")
print(f"地采不可修复: {unfixable}")