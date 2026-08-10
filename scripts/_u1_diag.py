import sys
import os
import traceback

out = open('scripts/_u1_diag_out.txt', 'w', encoding='utf-8')

try:
    out.write("Step 1: basic import\n")
    out.flush()
    from backend.app.services.data_service import dashboard_data
    out.write("Step 2: data_service imported OK\n")
    out.flush()
    
    status = dashboard_data.formal_update_status()
    out.write(f"Step 3: formal_update_status() OK\n")
    out.write(f"Keys: {list(status.keys())}\n")
    m = status.get('formal_metrics', {})
    out.write(f"sku_count: {m.get('sku_count')}\n")
    out.write(f"sku_region_count: {m.get('sku_region_count')}\n")
    out.write(f"gmv: {m.get('gmv')}\n")
    out.write(f"gross_margin_rate: {m.get('gross_margin_rate')}\n")
    out.write(f"stage: {status.get('update_center_stage')}\n")
    out.flush()
except Exception as e:
    out.write(f"ERROR: {e}\n")
    traceback.print_exc(file=out)

try:
    out.write("\nStep 4: simple_server import\n")
    out.flush()
    from backend.app import simple_server
    out.write("simple_server imported OK\n")
    out.flush()
except Exception as e:
    out.write(f"simple_server ERROR: {e}\n")
    traceback.print_exc(file=out)

out.write("\nDONE\n")
out.close()