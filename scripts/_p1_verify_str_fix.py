"""P1验证: 区域动销率口径修复前后对比"""
import pandas as pd, math, json, urllib.request

df = pd.read_csv('versions/candidate_20260624_152752/candidate_sku_region_detail.csv',
                  dtype=str, encoding='utf-8-sig', keep_default_na=False)

def _num(v):
    text = "" if pd.isna(v) else str(v).strip()
    if text in {"", "N/A", "nan", "NaN"}: return math.nan
    try: return float(text)
    except: return math.nan

col_i = 'sales_store_count_excluding_yipan'
col_g = 'in_stock_store_count'

print("区域 | 旧口径SUM(I)/SUM(G全) | 新口径SUM(I)/SUM(G_I有效) | API值 | 差异")
print("-" * 90)

api_regions = json.loads(urllib.request.urlopen('http://localhost:8000/api/regions').read())
api_map = {r['region_standard']: r for r in api_regions}

for region in sorted(df['region_standard'].unique()):
    rg = df[df['region_standard'] == region]
    # 旧口径
    g_all = sum(x for x in rg[col_g].map(_num) if not math.isnan(x))
    i_sum = sum(x for x in rg[col_i].map(_num) if not math.isnan(x))
    old_rate = i_sum / g_all if g_all > 0 else None
    # 新口径
    i_nums = rg[col_i].map(_num)
    i_valid = ~i_nums.map(math.isnan)
    g_for_str = rg.loc[i_valid, col_g].map(_num) if i_valid.any() else pd.Series(dtype=float)
    g_valid_sum = sum(x for x in g_for_str if not math.isnan(x))
    new_rate = i_sum / g_valid_sum if g_valid_sum > 0 and i_valid.any() else None
    # API
    api_r = api_map.get(region, {})
    api_rate = float(api_r.get('store_sell_through_rate_90d', 0)) if api_r.get('store_sell_through_rate_90d') else None
    api_valid = api_r.get('sell_through_rate_valid', '')
    
    old_str = f"{old_rate:.6f}" if old_rate is not None else "--"
    new_str = f"{new_rate:.6f}" if new_rate is not None else "--"
    api_str = f"{api_rate:.6f}" if api_rate is not None else "--"
    match = "MATCH" if api_rate is not None and new_rate is not None and abs(api_rate - new_rate) < 0.0001 else "DIFF"
    
    print(f"{region} | {old_str} | {new_str} | {api_str} | {match} valid={api_valid}")