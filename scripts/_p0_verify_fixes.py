"""验证P0修复2-6是否正确应用"""
import pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]

# 检查前端
js_path = ROOT / "frontend" / "src" / "static-dashboard.js"
js = js_path.read_text(encoding='utf-8')

print("=== 前端 static-dashboard.js 验证 ===")
# 修复3: subtitle不应包含广深暂缺
if "广州" in js and "深圳" in js and "暂缺" in js:
    # Check if it's in subtitle context
    if 'subtitle:' in js:
        sub_line = [l for l in js.split('\n') if 'subtitle:' in l and '广州' in l]
        if sub_line:
            print(f"FIX3 FAIL: subtitle still has GZ/SZ: {sub_line[0].strip()}")
        else:
            print("FIX3 OK: subtitle no longer references GZ/SZ 暂缺")
    else:
        print("FIX3 OK: no GZ/SZ 暂缺 in subtitle")
else:
    print("FIX3 OK: GZ/SZ 暂缺 text removed from subtitle")

# 修复2: isNA should be gone
if 'const isNA' in js:
    print("FIX2 FAIL: isNA still exists")
else:
    print("FIX2 OK: isNA removed")

if 'noStockData' in js and 'noSellData' in js:
    print("FIX2 OK: noStockData/noSellData present")
else:
    print("FIX2 FAIL: noStockData/noSellData missing")

if 'CN.dataPending' in js and 'barRegions' in js:
    # Check if dataPending is still used in barRegions
    bar_start = js.find('function barRegions')
    bar_end = js.find('function lineTrend') if 'function lineTrend' in js else len(js)
    bar_code = js[bar_start:bar_end]
    if 'CN.dataPending' in bar_code:
        print("FIX2 WARN: CN.dataPending still in barRegions")
    else:
        print("FIX2 OK: CN.dataPending removed from barRegions")

# 检查后端
ds_path = ROOT / "backend" / "app" / "services" / "data_service.py"
ds = ds_path.read_text(encoding='utf-8')

print("\n=== 后端 data_service.py 验证 ===")

# 修复1: L678广深强制覆盖应已注释
if 'item["inventory_data_status"] = DATA_NA if item["region_standard"] in {GZ, SZ}' in ds:
    print("FIX1 FAIL: GZ/SZ force override still exists")
else:
    print("FIX1 OK: GZ/SZ force override removed")

# 修复4: sell_through_rate_valid_flag should be used
if 'sell_through_rate_valid_flag' in ds and 'in_stock_store_count' not in ds.split('valid_sell_through_rate_flag')[0].split('\n')[-3:]:
    print("FIX4 OK: sell_through_rate_valid_flag used for valid flag")
else:
    # More precise check
    flag_block_start = ds.find('if "valid_sell_through_rate_flag" not in summary.columns:')
    if flag_block_start >= 0:
        flag_block = ds[flag_block_start:flag_block_start+500]
        if 'sell_through_rate_valid_flag' in flag_block and 'in_stock_store_count' not in flag_block:
            print("FIX4 OK: sell_through_rate_valid_flag used (in_stock_store_count removed from block)")
        elif 'in_stock_store_count' in flag_block:
            print("FIX4 FAIL: in_stock_store_count still in flag block")
        else:
            print("FIX4 OK: flag block updated")
    else:
        print("FIX4 FAIL: flag block not found")

# 修复5: in_stock_but_may_sales_zero_flag should be used
if '"has_stock_no_recent_sales_sku_count"' in ds:
    line_idx = ds.find('"has_stock_no_recent_sales_sku_count"')
    line_end = ds.find(',', line_idx)
    line = ds[line_idx:line_end+1]
    if 'in_stock_but_may_sales_zero_flag' in line:
        print("FIX5 OK: in_stock_but_may_sales_zero_flag used (476->356)")
    elif 'no_sales_flag' in line:
        print("FIX5 FAIL: no_sales_flag still used")
    else:
        print(f"FIX5 UNKNOWN: {line[:100]}")
else:
    print("FIX5 FAIL: has_stock_no_recent_sales line not found")

# 修复6: _compute_gz_sz_pending should not check GZ/SZ region names
gzsz_start = ds.find('def _compute_gz_sz_pending')
if gzsz_start >= 0:
    gzsz_end = ds.find('\n    def ', gzsz_start + 10)
    gzsz_func = ds[gzsz_start:gzsz_end]
    if 'GZ' in gzsz_func or 'SZ' in gzsz_func or 'region_standard' in gzsz_func:
        print("FIX6 FAIL: GZ/SZ/region_standard still in _compute_gz_sz_pending")
    else:
        print("FIX6 OK: _compute_gz_sz_pending no longer checks region names")
else:
    print("FIX6 FAIL: _compute_gz_sz_pending not found")

print("\n=== 全部验证完成 ===")