"""快速审计正式SKU×区域数据"""
import pandas as pd

df = pd.read_csv('data-output/phase2_sku_region_metrics.csv', dtype=str)
print(f'Total rows: {len(df)}')

# Filter valid sku_code
mask = df['sku_code'].astype(str).str.strip().apply(lambda x: x not in ['', 'nan', 'None'])
valid = df[mask]
print(f'Valid rows (non-empty sku_code): {len(valid)}')

# Unique SKU×region pairs
pairs = set(zip(
    valid['sku_code'].astype(str).str.strip(),
    valid['region_standard'].astype(str).str.strip()
))
print(f'Unique SKU×region pairs: {len(pairs)}')
print(f'Unique SKUs: {valid["sku_code"].nunique()}')

# Procurement type distribution
print(f'\nProcurement type distribution:')
print(valid['procurement_type'].value_counts())

# Check the NaN sku_code rows
nan_rows = df[~mask]
print(f'\nNaN sku_code rows: {len(nan_rows)}')
if len(nan_rows) > 0:
    print(f'NaN rows procurement_type: {nan_rows["procurement_type"].value_counts().to_dict()}')
    print(f'NaN rows region_standard: {nan_rows["region_standard"].value_counts().to_dict()}')

# Check the formal version data
import json
try:
    with open('versions/formal-version.json', encoding='utf-8') as f:
        fv = json.load(f)
    print(f'\nformal-version.json sku_count: {fv.get("sku_count")}')
    print(f'formal-version.json sku_region_count: {fv.get("sku_region_count")}')
except Exception as e:
    print(f'Error reading formal-version.json: {e}')

# Check the candidate data
try:
    with open('versions/candidates.json', encoding='utf-8') as f:
        cd = json.load(f)
    print(f'\ncandidates.json entries: {len(cd) if isinstance(cd, list) else "dict"}')
except Exception as e:
    print(f'Error reading candidates.json: {e}')