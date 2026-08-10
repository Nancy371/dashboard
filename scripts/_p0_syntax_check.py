"""检查data_service.py语法和导入"""
import pathlib, sys
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parents[1] / "backend"))

p = pathlib.Path(__file__).resolve().parents[1] / "scripts" / "_p0_syntax_out.txt"

try:
    from app.services.data_service import DashboardData
    p.write_text("IMPORT OK\n", encoding='utf-8')
    
    # 尝试实例化
    ds = DashboardData()
    p.write_text("IMPORT OK\nINSTANCE OK\n", encoding='utf-8')
    
    # 获取关键指标
    c = ds.center_page_metrics()
    out = [f"total_sku: {c.get('total_sku_count')}", 
           f"sell_through_valid: {c.get('valid_sell_through_rate_sku_count')}",
           f"has_stock_no_sales: {c.get('has_stock_no_recent_sales_sku_count')}"]
    p.write_text("IMPORT OK\nINSTANCE OK\n" + "\n".join(out) + "\n", encoding='utf-8')
except Exception as e:
    p.write_text(f"ERROR: {type(e).__name__}: {e}\n", encoding='utf-8')