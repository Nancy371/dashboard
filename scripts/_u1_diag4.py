import sys, os, traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_u1_diag4_out.txt')
out = open(out_path, 'w', encoding='utf-8')
try:
    out.write("CWD: " + os.getcwd() + "\n")
    out.write("sys.path[0]: " + sys.path[0] + "\n")
    out.flush()
    from backend.app.services.data_service import dashboard_data
    out.write("data_service imported OK\n")
    out.flush()
    status = dashboard_data.formal_update_status()
    out.write("formal_update_status() OK\n")
    out.write("Keys: " + str(list(status.keys())) + "\n")
    m = status.get('formal_metrics', {})
    out.write("sku_count: " + str(m.get('sku_count')) + "\n")
    out.write("sku_region_count: " + str(m.get('sku_region_count')) + "\n")
    out.write("gmv: " + str(m.get('gmv')) + "\n")
    out.write("gross_margin_rate: " + str(m.get('gross_margin_rate')) + "\n")
    out.write("stage: " + str(status.get('update_center_stage')) + "\n")
    out.flush()
except Exception as e:
    out.write("ERROR: " + str(e) + "\n")
    traceback.print_exc(file=out)
out.write("\nDONE\n")
out.close()
