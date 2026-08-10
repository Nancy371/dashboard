import sys
import traceback

try:
    from backend.app.services.data_service import dashboard_data
    print("data_service import OK")
    s = dashboard_data.formal_update_status()
    print("formal_update_status OK")
    print("Keys:", list(s.keys()))
    m = s.get("formal_metrics", {})
    print("sku_count:", m.get("sku_count"))
    print("sku_region_count:", m.get("sku_region_count"))
    print("gmv:", m.get("gmv"))
    print("gross_margin_rate:", m.get("gross_margin_rate"))
    print("update_center_stage:", s.get("update_center_stage"))
except Exception as e:
    print("ERROR:", e)
    traceback.print_exc()

try:
    from backend.app import simple_server
    print("simple_server import OK")
except Exception as e:
    print("simple_server import ERROR:", e)
    traceback.print_exc()