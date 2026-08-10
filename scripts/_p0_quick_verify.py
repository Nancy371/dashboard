"""快速验证P0修复结果"""
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "backend"))
from app.services.data_service import DashboardData

try:
    ds = DashboardData()
    c = ds.center_page_metrics()
    r = ds.regions()
    
    out = []
    out.append(f"total_sku: {c.get('total_sku_count')}")
    out.append(f"stock_rate_valid: {c.get('stock_rate_valid_sku_count')}")
    out.append(f"sell_through_valid: {c.get('valid_sell_through_rate_sku_count')}")
    out.append(f"low_stock: {c.get('low_stock_rate_sku_count')}")
    out.append(f"has_stock_no_sales: {c.get('has_stock_no_recent_sales_sku_count')}")
    
    gz = next((x for x in r if x.get('region_standard') == '\u5e7f\u5dde'), {})
    sz = next((x for x in r if x.get('region_standard') == '\u6df1\u5733'), {})
    out.append(f"gz_status: {gz.get('inventory_data_status', 'N/A')}")
    out.append(f"gz_stock_rate: {gz.get('store_in_stock_rate', 'N/A')}")
    out.append(f"sz_status: {sz.get('inventory_data_status', 'N/A')}")
    out.append(f"sz_stock_rate: {sz.get('store_in_stock_rate', 'N/A')}")
    out.append(f"gz_sz_pending: {ds.validation_metrics.get('gz_sz_inventory_pending_distinct_sku_count', 'N/A')}")
    
    p = pathlib.Path(__file__).resolve().parents[1] / "scripts" / "_p0_verify_out.txt"
    p.write_text('\n'.join(out), encoding='utf-8')
except Exception as e:
    p = pathlib.Path(__file__).resolve().parents[1] / "scripts" / "_p0_verify_out.txt"
    p.write_text(f"ERROR: {e}", encoding='utf-8')