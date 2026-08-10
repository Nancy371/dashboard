"""P0修复API验证"""
import urllib.request, json, pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]

try:
    resp = urllib.request.urlopen("http://localhost:8000/api/center-page", timeout=10)
    data = json.loads(resp.read())
    
    out = []
    out.append(f"total_sku: {data.get('total_sku_count')}")
    out.append(f"stock_rate_valid: {data.get('stock_rate_valid_sku_count')}")
    out.append(f"sell_through_valid: {data.get('valid_sell_through_rate_sku_count')}")
    out.append(f"low_stock: {data.get('low_stock_rate_sku_count')}")
    out.append(f"has_stock_no_sales: {data.get('has_stock_no_recent_sales_sku_count')}")
    
    resp2 = urllib.request.urlopen("http://localhost:8000/api/regions", timeout=10)
    regions = json.loads(resp2.read())
    gz = next((x for x in regions if x.get('region_standard') == '\u5e7f\u5dde'), {})
    sz = next((x for x in regions if x.get('region_standard') == '\u6df1\u5733'), {})
    out.append(f"gz_status: {gz.get('inventory_data_status', 'N/A')}")
    out.append(f"gz_stock_rate: {gz.get('store_in_stock_rate', 'N/A')}")
    out.append(f"sz_status: {sz.get('inventory_data_status', 'N/A')}")
    out.append(f"sz_stock_rate: {sz.get('store_in_stock_rate', 'N/A')}")
    
    (ROOT / "scripts" / "_p0_verify_out.txt").write_text('\n'.join(out), encoding='utf-8')
except Exception as e:
    (ROOT / "scripts" / "_p0_verify_out.txt").write_text(f"ERROR: {e}", encoding='utf-8')