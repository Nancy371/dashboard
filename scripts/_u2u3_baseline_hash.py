"""Record baseline hashes of formal data before U2+U3 acceptance test"""
import hashlib, os, json
from pathlib import Path

ROOT = str(Path(__file__).resolve().parents[1])

def sha256_file(filepath):
    h = hashlib.sha256()
    with open(filepath, 'rb') as f:
        for chunk in iter(lambda: f.read(8192), b''):
            h.update(chunk)
    return h.hexdigest()

def sha256_json(filepath):
    with open(filepath, 'r', encoding='utf-8') as f:
        content = f.read()
    return hashlib.sha256(content.encode('utf-8')).hexdigest()

results = {}

# Formal CSV files
csv_files = [
    'data-output/inventory_cleaned.csv',
    'data-output/monthly_sales_cleaned.csv',
    'data-output/new_product_scope.csv',
    'data-output/phase2_purchaser_stock_summary.csv',
    'data-output/phase2_region_stock_summary.csv',
    'data-output/phase2_sku_region_metrics.csv',
    'data-output/phase2_sku_summary_metrics.csv',
    'data-output/phase2_problem_products.csv',
    'data-output/phase2_low_stock_rate_products.csv',
    'data-output/phase2_procurement_conversion_detail.csv',
]
for f in csv_files:
    fp = os.path.join(ROOT, f)
    if os.path.exists(fp):
        results[f] = sha256_file(fp)
    else:
        results[f] = 'FILE_NOT_FOUND'

# Formal JSON files
json_files = [
    'data-output/phase2_metrics.json',
    'data-output/phase2_validation_metrics.json',
    'versions/formal-version.json',
    'versions/candidates.json',
]
for f in json_files:
    fp = os.path.join(ROOT, f)
    if os.path.exists(fp):
        results[f] = sha256_json(fp)
    else:
        results[f] = 'FILE_NOT_FOUND'

# Source Excel files
excel_files = [
    '新品基础数据/新品基础数据.xlsx',
    '新品基础数据/运动式补品基础数据.xlsx',
    '启用、库存、动销数据/静姐每周五销售明细数据.xlsx',
    '销售数据/1月全品销售数据.xlsx',
    '销售数据/2月全品销售数据.xlsx',
    '销售数据/3月全品销售数据.xlsx',
    '销售数据/4月全品销售数据.xlsx',
    '销售数据/5月全品销售数据.xlsx',
    '销售数据/6月截至617销售数据.xlsx',
]
for f in excel_files:
    fp = os.path.join(ROOT, f)
    if os.path.exists(fp):
        results[f] = sha256_file(fp)
    else:
        results[f] = 'FILE_NOT_FOUND'

out_path = os.path.join(ROOT, 'scripts', '_u2u3_baseline_hashes.json')
with open(out_path, 'w', encoding='utf-8') as f:
    json.dump(results, f, indent=2, ensure_ascii=False)
print(f"Baseline hashes saved to {out_path}")
print(f"Total files: {len(results)}")
for k, v in results.items():
    print(f"  {k}: {v[:16]}...")
