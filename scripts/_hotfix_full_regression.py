"""热修复完整回归测试 - 基线指标 + 新增指标 + API端点 + 导出验证"""
import sys, os, json, math
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))

out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_hotfix_full_regression_out.txt')
out = open(out_path, 'w', encoding='utf-8')

PASS = 0
FAIL = 0

def check(name, actual, expected, tol=0.0001):
    global PASS, FAIL
    if isinstance(expected, float):
        ok = abs(actual - expected) < tol
    else:
        ok = actual == expected
    status = "PASS" if ok else "FAIL"
    if not ok:
        FAIL += 1
    else:
        PASS += 1
    out.write(f"  [{status}] {name}: 实际={actual}, 期望={expected}\n")
    return ok

# === Part 1: Backend data service direct check ===
out.write("=== Part 1: 后端数据服务直接验证 ===\n")
from backend.app.services.data_service import dashboard_data, _num, _sum, _rate

ds = dashboard_data
summary = ds.summary_cards()
products = ds.products({"page": 1, "page_size": 10})
regions = ds.regions()

# Baseline checks
out.write("--- 基线指标 ---\n")
check("SKU数", summary['sku_count'], 1735)
check("有效计算现货率SKU", summary['valid_stock_rate_sku_count'], 1330)
check("现货率为0", summary['zero_stock_rate_sku_count'], 0)
check("现货率低于50%总数", summary['low_stock_rate_total_sku_count'], 71)
# GMV and gross_margin_rate come from _update_center_summary, verify via API

# New metric checks
out.write("--- 新增指标 ---\n")
check("有效计算动销率SKU", summary['valid_sell_through_rate_sku_count'], 1401)
check("动销率低于50%总数", summary['low_sell_through_rate_total_sku_count'], 747)
check("提报成功数", summary['submission_success_count'], 1479)
check("提报总数", summary['submission_total_count'], 1735)
check("提报成功率", round(summary['submission_success_rate'] * 100, 2), 85.24)

jc = summary['by_procurement_type'].get('集采', {})
dc = summary['by_procurement_type'].get('地采', {})
check("集采成功数", jc.get('submission_success_count'), 494)
check("集采总数", jc.get('submission_total_count'), 560)
check("集采成功率", round(jc.get('submission_success_rate', 0) * 100, 2), 88.21)
check("地采成功数", dc.get('submission_success_count'), 985)
check("地采总数", dc.get('submission_total_count'), 1175)
check("地采成功率", round(dc.get('submission_success_rate', 0) * 100, 2), 83.83)

# Region checks
out.write("--- 区域指标 ---\n")
for r in regions[:3]:
    rn = r.get('region_standard', '')
    sr = r.get('store_in_stock_rate')
    str90 = r.get('store_sell_through_rate_90d')
    try:
        out.write(f"  {rn}: 现货率={float(sr):.4f}, 动销率={float(str90):.4f}\n")
    except (TypeError, ValueError):
        out.write(f"  {rn}: 现货率={sr}, 动销率={str90}\n")

# Approval months
out.write("--- 过会月份 ---\n")
months = ds.approval_months()
check("过会月份数", len(months), 9)
check("最早月份", months[0] if months else '', '2025-10')
check("最晚月份", months[-1] if months else '', '2026-06')

# Product detail checks
out.write("--- SKU明细字段 ---\n")
items = products.get('items', [])
if items:
    item = items[0]
    has_am = 'approval_month' in item
    has_ss = 'submission_success_status' in item
    check("approval_month字段存在", has_am, True)
    check("submission_success_status字段存在", has_ss, True)
    if has_ss:
        check("submission_success_status值域", item['submission_success_status'] in ['成功', '失败'], True)

# === Part 2: HTTP API checks ===
out.write("\n=== Part 2: HTTP API端点验证 ===\n")
import urllib.request

def fetch(path):
    try:
        resp = urllib.request.urlopen('http://localhost:8000' + path, timeout=5)
        return json.loads(resp.read())
    except Exception as e:
        out.write(f"  ERROR {path}: {e}\n")
        return None

# Summary API
out.write("--- /api/summary ---\n")
s = fetch('/api/summary')
if s:
    check("API-SKU数", s.get('sku_count'), 1735)
    check("API-动销率SKU", s.get('valid_sell_through_rate_sku_count'), 1401)
    check("API-成功率", round(s.get('submission_success_rate', 0) * 100, 2), 85.24)

# Regions API
out.write("--- /api/regions ---\n")
rg = fetch('/api/regions')
if rg and len(rg) > 0:
    has_str = 'store_sell_through_rate_90d' in rg[0]
    check("区域动销率字段存在", has_str, True)

# Approval months API
out.write("--- /api/approval-months ---\n")
am = fetch('/api/approval-months')
if am:
    check("API-过会月份数", len(am), 9)

# Products API
out.write("--- /api/products ---\n")
p = fetch('/api/products?page=1&page_size=1')
if p and p.get('items'):
    item = p['items'][0]
    check("API-approval_month存在", 'approval_month' in item, True)
    check("API-submission_success_status存在", 'submission_success_status' in item, True)

# Static files
out.write("--- 静态文件 ---\n")
for path in ['/', '/src/static-dashboard.js', '/src/styles.css']:
    try:
        resp = urllib.request.urlopen('http://localhost:8000' + path, timeout=5)
        check(f"HTTP {path}", resp.status, 200)
    except Exception as e:
        out.write(f"  ERROR {path}: {e}\n")
        FAIL += 1

# === Summary ===
out.write(f"\n=== 总结果: {PASS} PASS, {FAIL} FAIL ===\n")
if FAIL == 0:
    out.write("ALL PASS\n")
else:
    out.write(f"FAILURES DETECTED: {FAIL} checks failed\n")
out.close()
print(f"Results written to {out_path}: {PASS} PASS, {FAIL} FAIL")