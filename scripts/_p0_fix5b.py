"""P0修复5: has_stock_no_recent_sales改用in_stock_but_may_sales_zero_flag"""
import pathlib, re

ds_path = pathlib.Path(__file__).resolve().parents[1] / "backend" / "app" / "services" / "data_service.py"
ds = ds_path.read_text(encoding='utf-8')

# 用regex替换no_sales_flag为in_stock_but_may_sales_zero_flag
# 匹配整行
pattern = r'("has_stock_no_recent_sales_sku_count":\s*)int\(sku_df\["no_sales_flag"\]\.astype\(str\)\.str\.lower\(\)\.eq\("true"\)\.sum\(\)\)\s*if\s*"no_sales_flag"\s*in\s*sku_df\.columns'
replacement = r'\1int(sku_df["in_stock_but_may_sales_zero_flag"].astype(str).str.lower().eq("true").sum()) if "in_stock_but_may_sales_zero_flag" in sku_df.columns'

new_ds, count = re.subn(pattern, replacement, ds)
if count > 0:
    ds_path.write_text(new_ds, encoding='utf-8')
    print(f"FIX5 OK: Replaced {count} occurrence(s)")
else:
    print("FIX5 FAIL: regex pattern not matched")
    # Debug: show actual line
    for i, line in enumerate(ds.split('\n'), 1):
        if 'has_stock_no_recent_sales' in line:
            print(f"  L{i}: {repr(line[:300])}")