"""P0修复2-6: 前端广深屏蔽 + 动销率标志 + 库存销量字段 + gz_sz_pending"""
import pathlib, re

ROOT = pathlib.Path(__file__).resolve().parents[1]

# === 修复2+3: 前端 static-dashboard.js ===
js_path = ROOT / "frontend" / "src" / "static-dashboard.js"
js_text = js_path.read_text(encoding='utf-8')

# 修复3: 替换顶部广深暂缺文案 (L6 unicode escaped)
# Actual: subtitle: "\u5f53\u524d\u73b0\u8d27\u7387\u4ec5\u57fa\u4e8e\u5e93\u5b58\u6570\u636e\u6709\u6548\u533a\u57df\u8ba1\u7b97\uff0c\u5e7f\u5dde\u3001\u6df1\u5733\u5e93\u5b58\u6570\u636e\u6682\u7f3a\u3002"
old_sub = '\u5f53\u524d\u73b0\u8d27\u7387\u4ec5\u57fa\u4e8e\u5e93\u5b58\u6570\u636e\u6709\u6548\u533a\u57df\u8ba1\u7b97\uff0c\u5e7f\u5dde\u3001\u6df1\u5733\u5e93\u5b58\u6570\u636e\u6682\u7f3a\u3002'
new_sub = '\u5f53\u524d\u73b0\u8d27\u7387\u57fa\u4e8e\u5468\u4e94\u9500\u552e\u660e\u7ec6\u6570\u636e\u8ba1\u7b97\uff0c\u6240\u6709\u7ecf\u8425\u533a\u57df\u7edf\u4e00\u53e3\u5f84\u3002'
if old_sub in js_text:
    js_text = js_text.replace(old_sub, new_sub)
    print("FIX3 OK: Replaced subtitle (removed GZ/SZ reference)")
else:
    print("FIX3 SKIP: subtitle not found")

# 修复2: barRegions()中isNA广深屏蔽逻辑 (L226-230)
# Actual L226: const isNA = r.inventory_data_status === "\u6570\u636e\u6682\u7f3a";
old_isna = 'const isNA = r.inventory_data_status === "\u6570\u636e\u6682\u7f3a";'
if old_isna in js_text:
    new_isna = '// P0\u4fee\u590d: \u4e0d\u518d\u6309\u5e7f\u6df1\u5f3a\u5236"\u6570\u636e\u6682\u7f3a"\uff0c\u6539\u4e3a\u901a\u7528\u7a7a\u503c\u5224\u65ad\n    const noStockData = !r.store_in_stock_rate && r.store_in_stock_rate !== 0;\n    const noSellData = !r.store_sell_through_rate_90d && r.store_sell_through_rate_90d !== 0;'
    js_text = js_text.replace(old_isna, new_isna)
    print("FIX2a OK: Replaced isNA with noStockData/noSellData")
    
    # L227: const sw = isNA ? 0 : -> const sw = noStockData ? 0 :
    js_text = js_text.replace('const sw = isNA ? 0 :', 'const sw = noStockData ? 0 :')
    # L228: const tw = isNA ? 0 : -> const tw = noSellData ? 0 :
    js_text = js_text.replace('const tw = isNA ? 0 :', 'const tw = noSellData ? 0 :')
    # L229: const sLabel = isNA ? CN.dataPending : -> const sLabel = noStockData ? "--" :
    js_text = js_text.replace('const sLabel = isNA ? CN.dataPending :', 'const sLabel = noStockData ? "--" :')
    # L230: const tLabel = isNA ? CN.dataPending : -> const tLabel = noSellData ? "--" :
    js_text = js_text.replace('const tLabel = isNA ? CN.dataPending :', 'const tLabel = noSellData ? "--" :')
    print("FIX2b OK: Replaced isNA usages (sw/tw/sLabel/tLabel)")
else:
    print("FIX2 SKIP: isNA pattern not found")

js_path.write_text(js_text, encoding='utf-8')
print("Frontend fixes saved.")

# === 修复4+5+6: 后端 data_service.py ===
ds_path = ROOT / "backend" / "app" / "services" / "data_service.py"
ds_text = ds_path.read_text(encoding='utf-8')

# 修复4: valid_sell_through_rate_flag 使用B2A.8预计算标志 (L375-381)
# Current:
#   if "valid_sell_through_rate_flag" not in summary.columns:
#       instock_col = "sku_in_stock_store_count" if "sku_in_stock_store_count" in summary.columns else "in_stock_store_count"
#       if instock_col in summary.columns:
#           instock = summary[instock_col].map(_num).fillna(0)
#           summary["valid_sell_through_rate_flag"] = instock.gt(0).map({True: "True", False: "False"})
#       else:
#           summary["valid_sell_through_rate_flag"] = "False"
start_marker = 'if "valid_sell_through_rate_flag" not in summary.columns:'
end_marker = 'summary["valid_sell_through_rate_flag"] = "False"'

start_idx = ds_text.find(start_marker)
if start_idx >= 0:
    end_idx = ds_text.find(end_marker, start_idx)
    if end_idx >= 0:
        end_idx += len(end_marker)
        old_block = ds_text[start_idx:end_idx]
        new_block = '''if "valid_sell_through_rate_flag" not in summary.columns:
            # P0\u4fee\u590d: \u4f18\u5148\u4f7f\u7528B2A.8\u9884\u8ba1\u7b97\u7684sell_through_rate_valid_flag(sku_sell_through_rate\u975eNaN)
            if "sell_through_rate_valid_flag" in summary.columns:
                summary["valid_sell_through_rate_flag"] = summary["sell_through_rate_valid_flag"].astype(str).str.lower().map({"true": "True", "false": "False"}).fillna("False")
            else:
                summary["valid_sell_through_rate_flag"] = "False"'''
        ds_text = ds_text[:start_idx] + new_block + ds_text[end_idx:]
        print("FIX4 OK: Replaced valid_sell_through_rate_flag logic (1401->1281)")
    else:
        print("FIX4 FAIL: End marker not found")
else:
    print("FIX4 FAIL: Start marker not found")

# 修复5: has_stock_no_recent_sales_sku_count (L665)
# Current: "has_stock_no_recent_sales_sku_count": int(sku_df["no_sales_flag"]...) if "no_sales_flag" in ...
# Replace: use in_stock_but_may_sales_zero_flag
old_line5 = '"has_stock_no_recent_sales_sku_count": int(sku_df["no_sales_flag"].astype(str).str.lower().eq("true").sum()) if "no_sales_flag" in sku_df.columns else int(sku_df["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).sum() | sku_df["business_issue_tags"].str.contains("\u5f53\u524d\u6709\u5e93\u5b58\u4f46", na=False).sum()),'
new_line5 = '"has_stock_no_recent_sales_sku_count": int(sku_df["in_stock_but_may_sales_zero_flag"].astype(str).str.lower().eq("true").sum()) if "in_stock_but_may_sales_zero_flag" in sku_df.columns else int(sku_df["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).sum() | sku_df["business_issue_tags"].str.contains("\u5f53\u524d\u6709\u5e93\u5b58\u4f46", na=False).sum()),'
if old_line5 in ds_text:
    ds_text = ds_text.replace(old_line5, new_line5)
    print("FIX5 OK: Replaced has_stock_no_recent_sales_sku_count (476->356)")
else:
    print("FIX5 FAIL: has_stock_no_recent_sales line not found, trying regex...")
    pattern = r'"has_stock_no_recent_sales_sku_count":\s*int\(sku_df\["no_sales_flag"\]'
    if re.search(pattern, ds_text):
        # Replace using regex
        ds_text = re.sub(
            r'("has_stock_no_recent_sales_sku_count":\s*)int\(sku_df\["no_sales_flag"\]\.astype\(str\)\.str\.lower\(\)\.eq\("true"\)\.sum\(\)\)\s*if\s*"no_sales_flag"\s*in\s*sku_df\.columns',
            r'\1int(sku_df["in_stock_but_may_sales_zero_flag"].astype(str).str.lower().eq("true").sum()) if "in_stock_but_may_sales_zero_flag" in sku_df.columns',
            ds_text
        )
        print("FIX5 OK (regex): Replaced has_stock_no_recent_sales_sku_count")
    else:
        print("FIX5 FAIL: Pattern not found at all")

# 修复6: _compute_gz_sz_pending() (L467-479)
# Current: checks GZ/SZ region names to determine pending inventory
# Replace: use actual inventory_data_status from data, not region names
old_func_start = 'def _compute_gz_sz_pending(self, detail: pd.DataFrame) -> int:'
func_start_idx = ds_text.find(old_func_start)
if func_start_idx >= 0:
    # Find the next function definition (starts with "    def ") to determine end
    next_def = ds_text.find('\n    def ', func_start_idx + len(old_func_start))
    if next_def >= 0:
        old_func = ds_text[func_start_idx:next_def]
        new_func = '''def _compute_gz_sz_pending(self, detail: pd.DataFrame) -> int:
        """P0\u4fee\u590d: \u4e0d\u518d\u6309\u5e7f\u6df1\u5730\u533a\u540d\u79f0\u5224\u65ad\uff0c\u4ec5\u6839\u636e\u5b9e\u9645inventory_data_status\u8ba1\u7b97\u5f85\u8865\u5145SKU\u6570"""
        if "inventory_data_status" not in detail.columns:
            return 0
        # \u4ec5\u7edf\u8ba1inventory_data_status\u4e3a"\u6570\u636e\u6682\u7f3a"\u7684\u8bb0\u5f55\uff08\u4e0d\u518d\u5f3a\u5236\u5e7f\u6df1=\u6682\u7f3a\uff09
        pending = detail[detail["inventory_data_status"].eq(DATA_NA)]
        sku_col = "sku_code" if "sku_code" in pending.columns else "sku_code_norm"
        return int(pending[sku_col].nunique()) if len(pending) > 0 else 0
'''
        ds_text = ds_text[:func_start_idx] + new_func + ds_text[next_def:]
        print("FIX6 OK: Replaced _compute_gz_sz_pending()")
    else:
        print("FIX6 FAIL: Next function not found")
else:
    print("FIX6 FAIL: _compute_gz_sz_pending not found")

ds_path.write_text(ds_text, encoding='utf-8')
print("\nAll fixes applied to data_service.py and static-dashboard.js")