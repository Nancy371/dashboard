import urllib.request, json, os
out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_quick_verify_out.txt')
out = open(out_path, 'w', encoding='utf-8')
resp = urllib.request.urlopen('http://localhost:8000/api/summary', timeout=5)
data = json.loads(resp.read())
# Check key metrics
keys = ['sku_count', 'valid_stock_rate_sku_count', 'valid_sell_through_rate_sku_count',
        'low_stock_rate_total_sku_count', 'low_sell_through_rate_total_sku_count',
        'submission_success_rate', 'submission_success_count', 'submission_total_count']
for k in keys:
    out.write(f"{k}: {data.get(k)}\n")
out.write(f"\nby_procurement_type keys: {list(data.get('by_procurement_type', {}).keys())}\n")
jc = data.get('by_procurement_type', {}).get('集采', {})
dc = data.get('by_procurement_type', {}).get('地采', {})
out.write(f"JC: success={jc.get('submission_success_count')}, total={jc.get('submission_total_count')}, rate={jc.get('submission_success_rate')}\n")
out.write(f"DC: success={dc.get('submission_success_count')}, total={dc.get('submission_total_count')}, rate={dc.get('submission_success_rate')}\n")
out.write("\nDONE\n")
out.close()