"""P0修复5: has_stock_no_recent_sales改用in_stock_but_may_sales_zero_flag"""
import pathlib

ds_path = pathlib.Path(__file__).resolve().parents[1] / "backend" / "app" / "services" / "data_service.py"
ds = ds_path.read_text(encoding='utf-8')

# L664: 替换no_sales_flag为in_stock_but_may_sales_zero_flag
old = '"has_stock_no_recent_sales_sku_count": int(sku_df["no_sales_flag"].astype(str).str.lower().eq("true").sum()) if "no_sales_flag" in sku_df.columns else int(sku_df["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).sum() | sku_df["business_issue_tags"].str.contains("当前有库存但", na=False).sum()),'
new = '"has_stock_no_recent_sales_sku_count": int(sku_df["in_stock_but_may_sales_zero_flag"].astype(str).str.lower().eq("true").sum()) if "in_stock_but_may_sales_zero_flag" in sku_df.columns else int(sku_df["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).sum() | sku_df["business_issue_tags"].str.contains("当前有库存但", na=False).sum()),'

if old in ds:
    ds = ds.replace(old, new)
    ds_path.write_text(ds, encoding='utf-8')
    print("FIX5 OK: no_sales_flag -> in_stock_but_may_sales_zero_flag (476->356)")
else:
    print("FIX5 FAIL: exact line not found")
    # Print the actual line for debugging
    for i, line in enumerate(ds.split('\n'), 1):
        if 'has_stock_no_recent_sales_sku_count' in line:
            print(f"  L{i}: {line[:200]}")