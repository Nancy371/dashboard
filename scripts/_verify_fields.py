"""确认候选CSV中B2A.8预计算字段名"""
import pandas as pd
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
cid = "candidate_20260624_152752"
cand_dir = ROOT / "versions" / cid

summary = pd.read_csv(cand_dir / "candidate_sku_summary.csv", dtype=str, encoding='utf-8-sig', keep_default_na=False)

# Check key fields
fields = ['sell_through_rate_valid_flag', 'in_stock_but_may_sales_zero_flag',
          'no_sales_flag', 'sku_in_stock_store_count', 'in_stock_store_count',
          'sku_sell_through_rate', 'store_sell_through_rate_90d',
          'inventory_data_status', 'coverage_issue_tags']

for f in fields:
    exists = f in summary.columns
    if exists:
        vc = summary[f].value_counts().head(5)
        print(f"  {f}: EXISTS, top values: {vc.to_dict()}")
    else:
        print(f"  {f}: NOT FOUND")

# Also check detail CSV for inventory_data_status
detail = pd.read_csv(cand_dir / "candidate_sku_region_detail.csv", dtype=str, encoding='utf-8-sig', keep_default_na=False, nrows=5)
print(f"\ndetail columns with 'inventory': {[c for c in detail.columns if 'inventory' in c.lower()]}")
print(f"detail columns with 'coverage': {[c for c in detail.columns if 'coverage' in c.lower()]}")
print(f"detail columns with 'status': {[c for c in detail.columns if 'status' in c.lower()]}")