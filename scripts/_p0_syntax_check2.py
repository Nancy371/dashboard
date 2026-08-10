"""检查data_service.py语法和导入 - 使用绝对路径"""
import pathlib, sys, os

ROOT = pathlib.Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "backend"))

out_file = ROOT / "scripts" / "_p0_syntax_out.txt"

try:
    from app.services.data_service import DashboardData
    out_file.write_text("IMPORT OK\n", encoding='utf-8')
    
    ds = DashboardData()
    c = ds.center_page_metrics()
    lines = [
        "IMPORT OK",
        "INSTANCE OK",
        f"total_sku: {c.get('total_sku_count')}", 
        f"sell_through_valid: {c.get('valid_sell_through_rate_sku_count')}",
        f"has_stock_no_sales: {c.get('has_stock_no_recent_sales_sku_count')}",
        f"stock_rate_valid: {c.get('stock_rate_valid_sku_count')}",
        f"low_stock: {c.get('low_stock_rate_sku_count')}",
    ]
    
    # 广深验证
    r = ds.regions()
    gz = next((x for x in r if x.get('region_standard') == '\u5e7f\u5dde'), {})
    sz = next((x for x in r if x.get('region_standard') == '\u6df1\u5733'), {})
    lines.append(f"gz_status: {gz.get('inventory_data_status', 'N/A')}")
    lines.append(f"gz_stock_rate: {gz.get('store_in_stock_rate', 'N/A')}")
    lines.append(f"sz_status: {sz.get('inventory_data_status', 'N/A')}")
    lines.append(f"sz_stock_rate: {sz.get('store_in_stock_rate', 'N/A')}")
    
    out_file.write_text('\n'.join(lines) + '\n', encoding='utf-8')
except Exception as e:
    import traceback
    out_file.write_text(f"ERROR: {type(e).__name__}: {e}\n{traceback.format_exc()}\n", encoding='utf-8')
