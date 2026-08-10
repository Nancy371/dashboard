"""P1: 检查sales_store_count_excluding_yipan空值分布"""
import pandas as pd
import math

df = pd.read_csv('versions/candidate_20260624_152752/candidate_sku_region_detail.csv',
                  dtype=str, encoding='utf-8-sig', keep_default_na=False)

col = 'sales_store_count_excluding_yipan'
if col not in df.columns:
    print(f'Column {col} not found')
    cols = [c for c in df.columns if 'sales' in c.lower() or 'excl' in c.lower() or 'yipan' in c.lower()]
    print(f'Related columns: {cols}')
else:
    total = len(df)
    nums = pd.to_numeric(df[col], errors='coerce')
    null_count = int(nums.isna().sum())
    print(f'Total rows: {total}')
    print(f'Null/empty I rows: {null_count}')
    print(f'Valid I rows: {total - null_count}')
    print()
    for region in sorted(df['region_standard'].unique()):
        rg = df[df['region_standard'] == region]
        rg_nums = pd.to_numeric(rg[col], errors='coerce')
        rg_null = int(rg_nums.isna().sum())
        rg_valid = len(rg) - rg_null
        # Check if all I are null but G > 0
        g_col = 'in_stock_store_count'
        g_nums = pd.to_numeric(rg[g_col], errors='coerce')
        g_sum = float(g_nums.sum()) if g_nums.notna().any() else 0
        all_i_null = rg_null == len(rg)
        risk = 'RISK: all I null but G>0' if all_i_null and g_sum > 0 else ''
        print(f'  {region}: {len(rg)} rows, I_valid={rg_valid}, I_null={rg_null}, G_sum={g_sum:.0f} {risk}')