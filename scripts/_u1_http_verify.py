import urllib.request
import json
import os

out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), '_u1_http_verify_out.txt')
out = open(out_path, 'w', encoding='utf-8')

base = 'http://localhost:8000'
endpoints = [
    '/update-center.html',
    '/src/update-center.js',
    '/src/update-center.css',
    '/src/styles.css',
    '/api/formal-update/status',
    '/api/health',
]

for ep in endpoints:
    url = base + ep
    try:
        req = urllib.request.Request(url)
        req.add_header('Accept', '*/*')
        resp = urllib.request.urlopen(req, timeout=5)
        status = resp.status
        body = resp.read()
        content_type = resp.headers.get('Content-Type', 'unknown')
        size = len(body)
        out.write(f"{ep}: HTTP {status}, Content-Type={content_type}, Size={size}B\n")
        
        if ep == '/api/formal-update/status':
            data = json.loads(body)
            m = data.get('formal_metrics', {})
            out.write(f"  sku_count: {m.get('sku_count')}\n")
            out.write(f"  sku_region_count: {m.get('sku_region_count')}\n")
            out.write(f"  gmv: {m.get('gmv')}\n")
            out.write(f"  gross_margin_rate: {m.get('gross_margin_rate')}\n")
            out.write(f"  stage: {data.get('update_center_stage')}\n")
            out.write(f"  keys: {list(data.keys())}\n")
        
        if ep == '/update-center.html':
            text = body.decode('utf-8', errors='replace')
            has_root = 'update-center-root' in text
            has_fallback = '页面正在加载' in text
            has_defer = 'defer' in text
            out.write(f"  has_root={has_root}, has_fallback={has_fallback}, has_defer={has_defer}\n")
            
    except Exception as e:
        out.write(f"{ep}: ERROR - {e}\n")

out.write("\nDONE\n")
out.close()