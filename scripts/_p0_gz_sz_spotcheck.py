"""广深5项抽查脚本"""
import pandas as pd, os, json

base = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
detail_path = os.path.join(base, "versions", "candidate_20260624_152752", "candidate_sku_region_detail.csv")
df = pd.read_csv(detail_path)

print("=" * 60)
print("广深5项抽查")
print("=" * 60)

# 1. 广州有库存SKU (in_stock_store_count > 0)
gz_stock = df[(df["region_standard"] == "广州") & (df["in_stock_store_count"].notna()) & (df["in_stock_store_count"] > 0)]
print(f"\n--- 广州有库存SKU (共{len(gz_stock)}条) ---")
for _, r in gz_stock.head(3).iterrows():
    print(f"  SKU: {r['sku_code']}, 产品: {r.get('product_name','N/A')[:20]}")
    print(f"    现货率: {r.get('store_in_stock_rate','N/A')}, 动销率: {r.get('store_sell_through_rate_90d','N/A')}")
    print(f"    库存门店: {r.get('in_stock_store_count','N/A')}, 启用门店: {r.get('enabled_store_count','N/A')}")
    print(f"    inventory_data_status: {r.get('inventory_data_status','N/A')}")

# 2. 深圳有库存SKU (in_stock_store_count > 0)
sz_stock = df[(df["region_standard"] == "深圳") & (df["in_stock_store_count"].notna()) & (df["in_stock_store_count"] > 0)]
print(f"\n--- 深圳有库存SKU (共{len(sz_stock)}条) ---")
for _, r in sz_stock.head(3).iterrows():
    print(f"  SKU: {r['sku_code']}, 产品: {r.get('product_name','N/A')[:20]}")
    print(f"    现货率: {r.get('store_in_stock_rate','N/A')}, 动销率: {r.get('store_sell_through_rate_90d','N/A')}")
    print(f"    库存门店: {r.get('in_stock_store_count','N/A')}, 启用门店: {r.get('enabled_store_count','N/A')}")
    print(f"    inventory_data_status: {r.get('inventory_data_status','N/A')}")

# 3. 已匹配但库存为空 (inventory_data_status != "周五数据未匹配" 且 in_stock_store_count 为0或null)
gz_sz_matched_no_stock = df[
    (df["region_standard"].isin(["广州", "深圳"])) &
    (df["inventory_data_status"] != "周五数据未匹配") &
    ((df["in_stock_store_count"].isna()) | (df["in_stock_store_count"] == 0))
]
print(f"\n--- 广深已匹配但库存为空 (共{len(gz_sz_matched_no_stock)}条) ---")
if len(gz_sz_matched_no_stock) > 0:
    r = gz_sz_matched_no_stock.iloc[0]
    print(f"  SKU: {r['sku_code']}, 区域: {r['region_standard']}, 产品: {r.get('product_name','N/A')[:20]}")
    print(f"    现货率: {r.get('store_in_stock_rate','N/A')}, 动销率: {r.get('store_sell_through_rate_90d','N/A')}")
    print(f"    库存门店: {r.get('in_stock_store_count','N/A')}, 启用门店: {r.get('enabled_store_count','N/A')}")
    print(f"    inventory_data_status: {r.get('inventory_data_status','N/A')}")
else:
    print("  未找到符合条件的记录")

# 4. 完全未匹配 (inventory_data_status == "周五数据未匹配")
gz_sz_unmatched = df[
    (df["region_standard"].isin(["广州", "深圳"])) &
    (df["inventory_data_status"] == "周五数据未匹配")
]
print(f"\n--- 广深完全未匹配 (共{len(gz_sz_unmatched)}条) ---")
if len(gz_sz_unmatched) > 0:
    r = gz_sz_unmatched.iloc[0]
    print(f"  SKU: {r['sku_code']}, 区域: {r['region_standard']}, 产品: {r.get('product_name','N/A')[:20]}")
    print(f"    现货率: {r.get('store_in_stock_rate','N/A')}, 动销率: {r.get('store_sell_through_rate_90d','N/A')}")
    print(f"    inventory_data_status: {r.get('inventory_data_status','N/A')}")
else:
    print("  未找到符合条件的记录")

# 5. 广深关键统计
print(f"\n--- 广深关键统计 ---")
gz_all = df[df["region_standard"] == "广州"]
sz_all = df[df["region_standard"] == "深圳"]
print(f"  广州: SKU数={len(gz_all)}, 有库存={len(gz_stock)}, 库存为空/未匹配={len(gz_all)-len(gz_stock)}")
print(f"  深圳: SKU数={len(sz_all)}, 有库存={len(sz_stock)}, 库存为空/未匹配={len(sz_all)-len(sz_stock)}")
print(f"  广州 inventory_data_status分布:")
print(f"    {gz_all['inventory_data_status'].value_counts().to_dict()}")
print(f"  深圳 inventory_data_status分布:")
print(f"    {sz_all['inventory_data_status'].value_counts().to_dict()}")