"""广深库存及指标异常只读核查脚本"""
import sys, os, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import pandas as pd
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_gz_sz_audit_out.txt')
out = open(out_path, 'w', encoding='utf-8')

def w(s):
    out.write(str(s) + '\n')

# === 1. 正式数据源路径确认 ===
w("=" * 60)
w("一、正式数据源路径核查")
w("=" * 60)
fv_path = ROOT / "versions" / "formal-version.json"
fv = json.loads(fv_path.read_text(encoding='utf-8'))
cid = fv.get('source_candidate_id', '')
w(f"formal-version.json: {json.dumps(fv, ensure_ascii=False, indent=2)}")
w(f"当前正式加载候选ID: {cid}")
cand_dir = ROOT / "versions" / cid
w(f"候选目录存在: {cand_dir.exists()}")
if cand_dir.exists():
    for f in sorted(cand_dir.glob("*.csv")):
        w(f"  {f.name}")

# === 2. 候选CSV广深数据核查 ===
w("\n" + "=" * 60)
w("二、候选CSV广深数据核查")
w("=" * 60)
detail_path = cand_dir / "candidate_sku_region_detail.csv"
summary_path = cand_dir / "candidate_sku_summary.csv"

detail = pd.read_csv(detail_path, dtype=str, encoding='utf-8-sig', keep_default_na=False)
summary = pd.read_csv(summary_path, dtype=str, encoding='utf-8-sig', keep_default_na=False)

w(f"detail总行数: {len(detail)}")
w(f"summary总行数: {len(summary)}")
w(f"detail列: {list(detail.columns)}")

# Check region_standard values
regions = detail['region_standard'].unique()
w(f"\n所有区域: {sorted(regions)}")

gz_detail = detail[detail['region_standard'].str.contains('广州', na=False)]
sz_detail = detail[detail['region_standard'].str.contains('深圳', na=False)]
w(f"\n广州记录数: {len(gz_detail)}")
w(f"深圳记录数: {len(sz_detail)}")

# Check enabled_store_count and in_stock_store_count for GZ/SZ
for city, df in [('广州', gz_detail), ('深圳', sz_detail)]:
    if len(df) > 0:
        esc = df['enabled_store_count']
        isc = df['in_stock_store_count']
        w(f"\n{city}:")
        w(f"  enabled_store_count非空非0: {(esc != '').sum()}/{len(esc)}")
        w(f"  enabled_store_count=0或空: {((esc == '') | (esc == '0')).sum()}")
        w(f"  in_stock_store_count非空非0: {(isc != '').sum()}/{len(isc)}")
        w(f"  in_stock_store_count=0或空: {((isc == '') | (isc == '0')).sum()}")
        # Sample
        w(f"  前5行enabled_store_count: {list(esc.head())}")
        w(f"  前5行in_stock_store_count: {list(isc.head())}")
    else:
        w(f"\n{city}: 无记录!")

# === 3. 逐层追踪5广+5深SKU ===
w("\n" + "=" * 60)
w("三、广深样例SKU逐层追踪")
w("=" * 60)

gz_skus = gz_detail['sku_code'].unique()[:5] if len(gz_detail) > 0 else []
sz_skus = sz_detail['sku_code'].unique()[:5] if len(sz_detail) > 0 else []

cols_to_check = ['sku_code', 'region_standard', 'enabled_store_count', 'in_stock_store_count',
                  'store_in_stock_rate', 'sales_store_count_excluding_yipan',
                  'store_sell_through_rate_90d', 'inventory_data_status',
                  'coverage_issue_tags', 'weekly_match_status']

for label, skus in [('广州', gz_skus), ('深圳', sz_skus)]:
    for sku in skus:
        rows = detail[detail['sku_code'] == sku]
        city_rows = rows[rows['region_standard'].str.contains(label[:2], na=False)]
        if len(city_rows) > 0:
            r = city_rows.iloc[0]
            w(f"\n--- {label} SKU: {sku} ---")
            for c in cols_to_check:
                if c in r.index:
                    w(f"  {c}: {r[c]}")

# === 4. 查找"数据暂缺"的SKU ===
w("\n" + "=" * 60)
w("四、库存数据状态/覆盖问题标签核查")
w("=" * 60)

if 'inventory_data_status' in detail.columns:
    w(f"inventory_data_status唯一值: {detail['inventory_data_status'].unique()[:20]}")
    gz_inv = gz_detail['inventory_data_status'].value_counts() if len(gz_detail) > 0 else pd.Series()
    sz_inv = sz_detail['inventory_data_status'].value_counts() if len(sz_detail) > 0 else pd.Series()
    w(f"广州inventory_data_status分布:\n{gz_inv.to_dict()}")
    w(f"深圳inventory_data_status分布:\n{sz_inv.to_dict()}")
else:
    w("inventory_data_status列不存在!")

if 'coverage_issue_tags' in detail.columns:
    w(f"\ncoverage_issue_tags唯一值(前20): {detail['coverage_issue_tags'].unique()[:20]}")
    gz_cov = gz_detail['coverage_issue_tags'].value_counts().head(10) if len(gz_detail) > 0 else pd.Series()
    sz_cov = sz_detail['coverage_issue_tags'].value_counts().head(10) if len(sz_detail) > 0 else pd.Series()
    w(f"广州coverage_issue_tags分布:\n{gz_cov.to_dict()}")
    w(f"深圳coverage_issue_tags分布:\n{sz_cov.to_dict()}")
else:
    w("coverage_issue_tags列不存在!")

# === 5. 原始周五文件核查 ===
w("\n" + "=" * 60)
w("五、原始周五文件核查")
w("=" * 60)

# Find the Friday Excel file
data_input = ROOT / "data-input"
if data_input.exists():
    for f in sorted(data_input.glob("*.xlsx")):
        w(f"找到Excel: {f.name} ({f.stat().st_size / 1024:.1f}KB)")
    for f in sorted(data_input.glob("*.csv")):
        w(f"找到CSV: {f.name} ({f.stat().st_size / 1024:.1f}KB)")
else:
    w("data-input目录不存在")

# Check source-checkpoints for file references
sc_path = cand_dir / "source-checkpoints.json"
if sc_path.exists():
    sc = json.loads(sc_path.read_text(encoding='utf-8'))
    w(f"\nsource-checkpoints.json:\n{json.dumps(sc, ensure_ascii=False, indent=2)[:2000]}")

# Check candidate_manifest for source files
cm_path = cand_dir / "candidate_manifest.json"
if cm_path.exists():
    cm = json.loads(cm_path.read_text(encoding='utf-8'))
    w(f"\ncandidate_manifest.json source_files:")
    for sf in cm.get('source_files', []):
        w(f"  {sf}")

# === 6. 旧版广深逻辑搜索 ===
w("\n" + "=" * 60)
w("六、代码中广深相关逻辑搜索")
w("=" * 60)

# Search in data_service.py for GZ/SZ related logic
ds_path = ROOT / "backend" / "app" / "services" / "data_service.py"
ds_text = ds_path.read_text(encoding='utf-8')
search_terms = ['广州', '深圳', 'Guangzhou', 'Shenzhen', '库存数据暂缺', '库存数据有效区域',
                'coverage_issue_tags', 'inventory_data_status', '广深', 'gz_sz', 'gz', 'sz']
for term in search_terms:
    lines = [(i+1, line.strip()) for i, line in enumerate(ds_text.split('\n')) if term in line]
    if lines:
        w(f"\n'{term}' in data_service.py ({len(lines)}处):")
        for ln, lt in lines[:5]:
            w(f"  L{ln}: {lt[:100]}")

# Search in frontend JS
js_path = ROOT / "frontend" / "src" / "static-dashboard.js"
if js_path.exists():
    js_text = js_path.read_text(encoding='utf-8')
    for term in ['广州', '深圳', '暂缺', '数据有效区域', 'coverage', 'inventory_data', '广深']:
        lines = [(i+1, line.strip()) for i, line in enumerate(js_text.split('\n')) if term in line]
        if lines:
            w(f"\n'{term}' in static-dashboard.js ({len(lines)}处):")
            for ln, lt in lines[:5]:
                w(f"  L{ln}: {lt[:100]}")

# Search in update-center files
for uc_file in ['update-center.js', 'update-center.html']:
    uc_path = ROOT / "frontend" / "src" / uc_file
    if uc_path.exists():
        uc_text = uc_path.read_text(encoding='utf-8')
        for term in ['广州', '深圳', '暂缺', '数据有效区域', '广深']:
            if term in uc_text:
                w(f"\n'{term}' found in {uc_file}!")

# === 7. 指标异常核查 ===
w("\n" + "=" * 60)
w("七、指标异常核查 (1401 vs 1281, 476 vs 356)")
w("=" * 60)

# Check valid_sell_through_rate calculation
if 'in_stock_store_count' in detail.columns:
    valid_str = detail[detail['in_stock_store_count'].apply(lambda x: x != '' and x != '0' and str(x) != 'nan')]
    w(f"detail中in_stock_store_count非0非空行数: {len(valid_str)}")
    valid_str_skus = valid_str['sku_code'].nunique()
    w(f"有效计算动销率SKU数(基于detail): {valid_str_skus}")

# Check summary level
if 'valid_sell_through_rate_flag' in summary.columns:
    flag_counts = summary['valid_sell_through_rate_flag'].value_counts()
    w(f"summary valid_sell_through_rate_flag分布:\n{flag_counts.to_dict()}")

# Check no_sales / has_stock_no_recent_sales
if 'no_sales_flag' in summary.columns:
    ns_counts = summary['no_sales_flag'].value_counts()
    w(f"summary no_sales_flag分布:\n{ns_counts.to_dict()}")

# Check business_issue_tags for "当前有库存但"
if 'business_issue_tags' in summary.columns:
    has_stock_no_sales = summary['business_issue_tags'].str.contains('当前有库存但', na=False).sum()
    w(f"summary中business_issue_tags含'当前有库存但': {has_stock_no_sales}")

# Check the actual API response
w("\n--- API实际返回值 ---")
try:
    import urllib.request
    resp = urllib.request.urlopen('http://localhost:8000/api/summary', timeout=5)
    api_data = json.loads(resp.read())
    w(f"valid_sell_through_rate_sku_count: {api_data.get('valid_sell_through_rate_sku_count')}")
    w(f"has_stock_no_recent_sales_sku_count: {api_data.get('has_stock_no_recent_sales_sku_count')}")
    w(f"zero_sell_through_rate_sku_count: {api_data.get('zero_sell_through_rate_sku_count')}")
    w(f"positive_low_sell_through_rate_sku_count: {api_data.get('positive_low_sell_through_rate_sku_count')}")
except Exception as e:
    w(f"API请求失败: {e}")

# Check the summary CSV directly for sell_through_rate_bucket
if 'sell_through_rate_bucket' in summary.columns:
    bucket_counts = summary['sell_through_rate_bucket'].value_counts()
    w(f"\nsummary sell_through_rate_bucket分布:\n{bucket_counts.to_dict()}")

# Check weekly_match_status distribution
if 'weekly_match_status' in summary.columns:
    wm_counts = summary['weekly_match_status'].value_counts()
    w(f"\nsummary weekly_match_status分布:\n{wm_counts.to_dict()}")

# Check enabled_store_count distribution
if 'enabled_store_count' in summary.columns:
    esc = summary['enabled_store_count']
    w(f"\nsummary enabled_store_count:")
    w(f"  非空非0: {((esc != '') & (esc != '0')).sum()}")
    w(f"  =0或空: {((esc == '') | (esc == '0')).sum()}")

w("\n" + "=" * 60)
w("核查完成")
w("=" * 60)
out.close()
print(f"Results written to {out_path}")