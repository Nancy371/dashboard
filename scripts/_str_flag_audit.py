"""核查sell_through_rate_valid_flag的B2A.8计算逻辑"""
import sys, os, json
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import pandas as pd
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_str_flag_audit_out.txt')
out = open(out_path, encoding='utf-8', mode='w')

def w(s):
    out.write(str(s) + '\n')

cid = "candidate_20260624_152752"
cand_dir = ROOT / "versions" / cid
summary = pd.read_csv(cand_dir / "candidate_sku_summary.csv", dtype=str, encoding='utf-8-sig', keep_default_na=False)

w("=" * 60)
w("sell_through_rate_valid_flag 差异分析")
w("=" * 60)

# Check the flag distribution
if 'sell_through_rate_valid_flag' in summary.columns:
    flag_dist = summary['sell_through_rate_valid_flag'].value_counts()
    w(f"\nsell_through_rate_valid_flag分布:\n{flag_dist.to_dict()}")

# The 120 SKUs that are in 1401 but not in 1281
# These have sku_in_stock_store_count > 0 but sell_through_rate_valid_flag = False
if 'sell_through_rate_valid_flag' in summary.columns and 'sku_in_stock_store_count' in summary.columns:
    instock = summary['sku_in_stock_store_count'].map(lambda x: float(x) if x and x != '' else 0)
    flag = summary['sell_through_rate_valid_flag'].astype(str).str.lower().eq('true')
    
    # 1401 = instock > 0
    # 1281 = flag = True
    # Diff = instock > 0 AND flag = False
    diff_mask = instock.gt(0) & ~flag
    diff_skus = summary.loc[diff_mask]
    w(f"\n差异SKU数 (instock>0 但 flag=False): {len(diff_skus)}")
    
    # Check what these SKUs have in common
    if 'store_sell_through_rate_90d' in diff_skus.columns:
        str_vals = diff_skus['store_sell_through_rate_90d']
        w(f"  store_sell_through_rate_90d空值数: {(str_vals == '').sum()}")
        w(f"  store_sell_through_rate_90d非空数: {(str_vals != '').sum()}")
    
    if 'weekly_match_status' in diff_skus.columns:
        wm_dist = diff_skus['weekly_match_status'].value_counts()
        w(f"  weekly_match_status分布:\n{wm_dist.to_dict()}")
    
    if 'sku_store_sell_through_rate_90d' in diff_skus.columns:
        str2 = diff_skus['sku_store_sell_through_rate_90d']
        w(f"  sku_store_sell_through_rate_90d空值数: {(str2 == '').sum()}")
        w(f"  sku_store_sell_through_rate_90d非空数: {(str2 != '').sum()}")
    
    # Check: does B2A.8 use a different condition?
    # sell_through_rate_valid_flag is set during B2A.8 processing
    # It likely uses: SUM(sales_store_count_excluding_yipan) > 0 OR some weekly match condition
    # Let's check the candidate processing code
    
    # Also check: what's the relationship between sell_through_rate_valid_flag and weekly_match_status
    w(f"\n--- sell_through_rate_valid_flag vs weekly_match_status ---")
    ct = pd.crosstab(summary['sell_through_rate_valid_flag'], summary['weekly_match_status'])
    w(ct.to_string())

    # Check sku_sales_store_count_excluding_yipan or similar columns
    for col in summary.columns:
        if 'sales' in col.lower() and 'store' in col.lower():
            w(f"\nFound column: {col}")
            vals = diff_skus[col] if col in diff_skus.columns else None
            if vals is not None:
                w(f"  差异SKU中空值数: {(vals == '').sum()}")
                w(f"  差异SKU中非空数: {(vals != '').sum()}")

# Check candidate_metrics.json for sell_through_rate_valid_sku_count
cm_path = cand_dir / "candidate_metrics.json"
if cm_path.exists():
    cm = json.loads(cm_path.read_text(encoding='utf-8'))
    w(f"\ncandidate_metrics.json:")
    for k, v in cm.items():
        if 'sell' in k.lower() or 'valid' in k.lower() or 'stock' in k.lower():
            w(f"  {k}: {v}")

w("\n" + "=" * 60)
out.close()
print(f"Results written to {out_path}")