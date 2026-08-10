"""U1 HTTP测试：验证update-center页面和API"""
import urllib.request
import urllib.error
import json
import sys

def test_url(url, label):
    try:
        r = urllib.request.urlopen(url, timeout=10)
        data = r.read()
        ct = r.headers.get('Content-Type', '')
        print(f"[OK] {label}: status={r.status}, size={len(data)}, content-type={ct}")
        return data
    except urllib.error.HTTPError as e:
        body = e.read().decode('utf-8', errors='replace')[:500]
        print(f"[FAIL] {label}: status={e.code}, body={body}")
        return None
    except Exception as e:
        print(f"[FAIL] {label}: error={e}")
        return None

print("=== U1 HTTP测试 ===\n")

# 1. HTML
print("--- 1. HTML ---")
html = test_url("http://localhost:8000/update-center.html", "update-center.html")
if html:
    print(f"  Has root div: {b'update-center-root' in html}")
    print(f"  Has JS ref: {b'update-center.js' in html}")
    print(f"  Has CSS ref: {b'update-center.css' in html}")
    print(f"  Has title: {'正式数据更新中心'.encode('utf-8') in html}")

# 2. CSS
print("\n--- 2. CSS ---")
css = test_url("http://localhost:8000/src/update-center.css", "update-center.css")
if css:
    print(f"  Has .update-center: {b'.update-center' in css}")

# 3. JS
print("\n--- 3. JS ---")
js = test_url("http://localhost:8000/src/update-center.js", "update-center.js")
if js:
    print(f"  Has init: {b'init' in js}")
    print(f"  Has API: {b'/api' in js}")
    print(f"  Has formal-update/status: {b'formal-update/status' in js}")

# 4. API
print("\n--- 4. API ---")
api_data = test_url("http://localhost:8000/api/formal-update/status", "formal-update/status")
if api_data:
    try:
        j = json.loads(api_data)
        print(f"  Keys: {list(j.keys())}")
        print(f"  formal_version: {j.get('current_formal_version')}")
        print(f"  formal_metrics: {j.get('formal_metrics')}")
        print(f"  candidates count: {len(j.get('available_candidates', []))}")
    except Exception as e:
        print(f"  JSON parse error: {e}")

# 5. 主页正常
print("\n--- 5. 主页 ---")
test_url("http://localhost:8000/", "index.html")

# 6. 候选页正常
print("\n--- 6. 候选页 ---")
test_url("http://localhost:8000/candidate.html", "candidate.html")

print("\n=== 测试完成 ===")