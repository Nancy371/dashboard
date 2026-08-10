import urllib.request
import json
import os

out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_hotfix_http_test_out.txt')
out = open(out_path, 'w', encoding='utf-8')

base = 'http://localhost:8000'

# Test summary API
try:
    resp = urllib.request.urlopen(base + '/api/summary', timeout=5)
    data = json.loads(resp.read())
    out.write("=== /api/summary ===\n")
    out.write(f"sku_count: {data.get('sku_count')}\n")
    out.write(f"valid_stock_rate_sku_count: {data.get('valid_stock_rate_sku_count')}\n")
    out.write(f"valid_sell_through_rate_sku_count: {data.get('valid_sell_through_rate_sku_count')}\n")
    out.write(f"low_stock_rate_total_sku_count: {data.get('low_stock_rate_total_sku_count')}\n")
    out.write(f"low_sell_through_rate_total_sku_count: {data.get('low_sell_through_rate_sku_count')}\n")
    out.write(f"submission_success_rate: {data.get('submission_success_rate')}\n")
    out.write(f"submission_success_count: {data.get('submission_success_count')}\n")
    out.write(f"submission_total_count: {data.get('submission_total_count')}\n")
    jc = data.get('by_procurement_type', {}).get('\u96c6\u91c7', {})
    dc = data.get('by_procurement_type', {}).get('\u5730\u91c7', {})
    out.write(f"jc_submission_success_rate: {jc.get('submission_success_rate')}\n")
    out.write(f"jc_submission_success_count: {jc.get('submission_success_count')}\n")
    out.write(f"dc_submission_success_rate: {dc.get('submission_success_rate')}\n")
    out.write(f"dc_submission_success_count: {dc.get('submission_success_count')}\n")
except Exception as e:
    out.write(f"ERROR /api/summary: {e}\n")

# Test regions API
try:
    resp = urllib.request.urlopen(base + '/api/regions', timeout=5)
    data = json.loads(resp.read())
    out.write("\n=== /api/regions (first 3) ===\n")
    for r in data[:3]:
        out.write(f"  {r.get('region_standard')}: stock_rate={r.get('store_in_stock_rate')}, str_90d={r.get('store_sell_through_rate_90d')}\n")
except Exception as e:
    out.write(f"ERROR /api/regions: {e}\n")

# Test approval-months API
try:
    resp = urllib.request.urlopen(base + '/api/approval-months', timeout=5)
    data = json.loads(resp.read())
    out.write(f"\n=== /api/approval-months ===\n{data}\n")
except Exception as e:
    out.write(f"ERROR /api/approval-months: {e}\n")

# Test products API (check approval_month column)
try:
    resp = urllib.request.urlopen(base + '/api/products?page=1&page_size=2', timeout=5)
    data = json.loads(resp.read())
    out.write(f"\n=== /api/products (first item keys) ===\n")
    if data.get('items'):
        item = data['items'][0]
        out.write(f"  approval_month: {item.get('approval_month')}\n")
        out.write(f"  submission_success_status: {item.get('submission_success_status')}\n")
except Exception as e:
    out.write(f"ERROR /api/products: {e}\n")

# Test static files
for path in ['/', '/src/static-dashboard.js', '/src/styles.css']:
    try:
        resp = urllib.request.urlopen(base + path, timeout=5)
        out.write(f"\n{path}: HTTP {resp.status}, size={len(resp.read())}B\n")
    except Exception as e:
        out.write(f"\n{path}: ERROR {e}\n")

out.write("\nDONE\n")
out.close()