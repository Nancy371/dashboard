"""验证预览6533中758条重复行来自79个重合SKU"""
import pandas as pd
import json
import sys
sys.stdout.reconfigure(encoding='utf-8')

# 1. 读取新品和运动式补品源数据
sys.path.insert(0, '.')
from backend.app.services.update_service import _read_excel_safe, _field_mapping

np_path = "新品基础数据/新品基础数据.xlsx"
sp_path = "新品基础数据/运动式补品基础数据.xlsx"

np_df = _read_excel_safe(np_path, kind="new_product")
sp_df = _read_excel_safe(sp_path, kind="new_product")

np_cols = np_df.columns.tolist()
sp_cols = sp_df.columns.tolist()
np_mapping = _field_mapping(np_cols)
sp_mapping = _field_mapping(sp_cols)

# 标准化SKU编码
np_sku_col = np_mapping.get("sku_code")
sp_sku_col = sp_mapping.get("sku_code")

np_skus = set(np_df[np_sku_col].astype(str).str.strip()) if np_sku_col else set()
sp_skus = set(sp_df[sp_sku_col].astype(str).str.strip()) if sp_sku_col else set()

# 去掉空值
np_skus = {s for s in np_skus if s and s != 'nan' and s != 'None'}
sp_skus = {s for s in sp_skus if s and s != 'nan' and s != 'None'}

overlap = np_skus & sp_skus
print(f"新品SKU数: {len(np_skus)}")
print(f"运动式补品SKU数: {len(sp_skus)}")
print(f"重合SKU数: {len(overlap)}")

# 2. 模拟update_service的合并逻辑(不去重)
combined = pd.concat([np_df, sp_df], ignore_index=True)
print(f"\n合并后总行数(不去重): {len(combined)}")

# 标准化
sku_col_combined = np_mapping.get("sku_code") or sp_mapping.get("sku_code")
combined["sku_code_norm"] = combined[sku_col_combined].astype(str).str.strip()
combined_valid = combined[combined["sku_code_norm"].apply(lambda x: x not in ['', 'nan', 'None'])]
print(f"有效SKU行数(不去重): {len(combined_valid)}")

# 检查重复SKU
sku_counts = combined_valid["sku_code_norm"].value_counts()
duplicates = sku_counts[sku_counts > 1]
print(f"重复SKU数: {len(duplicates)}")
print(f"重复行数: {duplicates.sum() - len(duplicates)}")  # 额外行数

# 3. 计算重复SKU的铺货范围
from backend.app.services.update_service import _parse_scope

region_col = np_mapping.get("region") or sp_mapping.get("region")
combined_valid_copy = combined_valid.copy()
combined_valid_copy["_scope_parsed"] = combined_valid_copy[region_col].astype(str).map(_parse_scope)

# 计算重复SKU的总区域行数
dup_skus = set(duplicates.index)
total_dup_rows = 0
total_dup_unique_rows = 0
for sku in dup_skus:
    sku_rows = combined_valid_copy[combined_valid_copy["sku_code_norm"] == sku]
    all_regions = []
    for _, row in sku_rows.iterrows():
        scope = row["_scope_parsed"]
        if scope:
            all_regions.extend(scope)
    total_dup_rows += len(all_regions)
    total_dup_unique_rows += len(set(all_regions))

print(f"\n重复SKU×区域总行数(不去重): {total_dup_rows}")
print(f"重复SKU×区域唯一行数(去重): {total_dup_unique_rows}")
print(f"重复导致的额外行数: {total_dup_rows - total_dup_unique_rows}")

# 4. 计算全部SKU×区域行数
all_rows = 0
all_unique_rows = 0
all_pairs = []
for _, row in combined_valid_copy.iterrows():
    scope = row["_scope_parsed"]
    sku = row["sku_code_norm"]
    if scope:
        for r in scope:
            all_pairs.append((sku, r))
            all_rows += 1

all_unique_pairs = set(all_pairs)
print(f"\n全部SKU×区域行数(不去重): {all_rows}")
print(f"全部SKU×区域唯一对数(去重): {len(all_unique_pairs)}")
print(f"重复导致的额外行数: {all_rows - len(all_unique_pairs)}")

# 5. 与预览6533对比
print(f"\n--- 与预览结果对比 ---")
print(f"计算的全部行数(不去重): {all_rows}")
print(f"预览sku_region_count: 6533")
print(f"差异: {6533 - all_rows}")
print(f"计算的唯一对数(去重): {len(all_unique_pairs)}")
print(f"正式sku_region_count: 5666")
print(f"唯一对差异: {len(all_unique_pairs) - 5666}")