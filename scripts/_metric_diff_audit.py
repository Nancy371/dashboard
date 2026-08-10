"""指标差异核查: 1401 vs 1281, 476 vs 356"""
import sys, os, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import pandas as pd
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_metric_diff_audit_out.txt')
out = open(out_path, encoding='utf-8', mode='w')

def w(s):
    out.write(str(s) + '\n')

cid = "candidate_20260624_152752"
cand_dir = ROOT / "versions" / cid
detail = pd.read_csv(cand_dir / "candidate_sku_region_detail.csv", dtype=str, encoding='utf-8-sig', keep_default_na=False)
summary = pd.read_csv(cand_dir / "candidate_sku_summary.csv", dtype=str, encoding='utf-8-sig', keep_default_na=False)

w("=" * 60)
w("指标差异核查: 1401 vs 1281, 476 vs 356")
w("=" * 60)

# === 1. 1401 vs 1281: valid_sell_through_rate_sku_count ===
w("\n--- 1. 有效计算动销率SKU数: 1401 vs 1281 ---")

# Method A: current code logic - in_stock_store_count > 0 at SKU summary level
instock_col = "sku_in_stock_store_count" if "sku_in_stock_store_count" in summary.columns else "in_stock_store_count"
w(f"使用列: {instock_col}")
if instock_col in summary.columns:
    instock = summary[instock_col].map(lambda x: float(x) if x and x != '' and x != 'nan' else 0)
    count_a = int(instock.gt(0).sum())
    w(f"方法A (summary级 in_stock_store_count>0): {count_a}")

# Method B: B2A.8 logic - from source-checkpoints
w(f"方法B (B2A.8 sell_through_rate_valid_sku_count): 1281")

# Check detail-level: SUM(in_stock_store_count)>0 per SKU
if 'in_stock_store_count' in detail.columns:
    detail_instock = detail['in_stock_store_count'].map(lambda x: float(x) if x and x != '' and x != 'nan' else 0)
    sku_instock_sum = detail.groupby('sku_code')['in_stock_store_count'].apply(
        lambda x: sum(float(v) for v in x if v and v != '' and v != 'nan')
    )
    count_c = int((sku_instock_sum > 0).sum())
    w(f"方法C (detail级 SUM(in_stock_store_count)>0): {count_c}")

# Check what column summary actually has
w(f"\nsummary中与库存相关的列:")
for col in summary.columns:
    if 'stock' in col.lower() or 'instock' in col.lower() or 'in_stock' in col.lower():
        w(f"  {col}: 样例={list(summary[col].head(3))}")

# Check the difference between 1401 and 1281
w(f"\n差异分析: 1401 - 1281 = {1401-1281}")
# Which SKUs are in 1401 but not 1281?
if instock_col in summary.columns:
    instock = summary[instock_col].map(lambda x: float(x) if x and x != '' and x != 'nan' else 0)
    flag_1401 = instock.gt(0)
    skus_1401 = set(summary.loc[flag_1401, 'sku_code'].tolist())
    w(f"flag_1401=True的SKU数: {len(skus_1401)}")

# Check if sell_through_rate_valid_flag exists in summary
if 'sell_through_rate_valid_flag' in summary.columns:
    flag_b2a8 = summary['sell_through_rate_valid_flag'].astype(str).str.lower().eq('true')
    skus_1281 = set(summary.loc[flag_b2a8, 'sku_code'].tolist())
    w(f"sell_through_rate_valid_flag=True的SKU数: {len(skus_1281)}")
    diff_skus = skus_1401 - skus_1281
    w(f"在1401但不在1281中的SKU数: {len(diff_skus)}")
    if diff_skus:
        # Sample
        for sku in list(diff_skus)[:5]:
            row = summary[summary['sku_code'] == sku].iloc[0]
            w(f"  SKU {sku}: {instock_col}={row.get(instock_col, 'N/A')}, sell_through_rate_valid_flag={row.get('sell_through_rate_valid_flag', 'N/A')}, store_sell_through_rate_90d={row.get('store_sell_through_rate_90d', 'N/A')}")

# === 2. 476 vs 356 ===
w("\n--- 2. 当前有库存但5月销量为0: 476 vs 356 ---")

# Check no_sales_flag
if 'no_sales_flag' in summary.columns:
    ns_true = int(summary['no_sales_flag'].astype(str).str.lower().eq('true').sum())
    w(f"no_sales_flag=True: {ns_true}")

# Check business_issue_tags for "当前有库存但"
if 'business_issue_tags' in summary.columns:
    has_stock_no_sales = int(summary['business_issue_tags'].str.contains('当前有库存但', na=False).sum())
    w(f"business_issue_tags含'当前有库存但5月销量为0': {has_stock_no_sales}")

# Check the API field name mapping
w(f"\nAPI字段映射:")
w(f"has_stock_no_recent_sales_sku_count = no_sales_flag=True = 476")
w(f"B2A.8 in_stock_but_may_sales_zero_sku_count = 356")
w(f"差异: 476 - 356 = {476-356}")
w(f"476是'无销售SKU数'(no_sales_sku_count)")
w(f"356是'当前有库存但5月销量为0'(in_stock_but_may_sales_zero_sku_count)")

# Check what no_sales_flag actually represents
if 'no_sales_flag' in summary.columns and 'business_issue_tags' in summary.columns:
    ns_true = summary['no_sales_flag'].astype(str).str.lower().eq('true')
    bis = summary['business_issue_tags'].str.contains('当前有库存但', na=False)
    both = ns_true & bis
    ns_only = ns_true & ~bis
    bis_only = ~ns_true & bis
    w(f"\n交叉分析:")
    w(f"  no_sales_flag=True AND 含'当前有库存但': {both.sum()}")
    w(f"  no_sales_flag=True AND 不含'当前有库存但': {ns_only.sum()}")
    w(f"  no_sales_flag=False AND 含'当前有库存但': {bis_only.sum()}")

# Check source-checkpoints
w(f"\nsource-checkpoints.json记录:")
w(f"  no_sales_sku_count: 476")
w(f"  in_stock_but_may_sales_zero_sku_count: 356")
w(f"  sell_through_rate_valid_sku_count: 1281")

w("\n" + "=" * 60)
w("核查完成")
w("=" * 60)
out.close()
print(f"Results written to {out_path}")