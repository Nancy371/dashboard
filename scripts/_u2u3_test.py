"""U2+U3 smoke test: import check + API route check"""
import sys
import os
from pathlib import Path
os.chdir(Path(__file__).resolve().parents[1])
sys.path.insert(0, '.')

results = []

# 1. Import check
try:
    from backend.app.services import update_service
    results.append("PASS: update_service import OK")
    # Check key functions exist
    funcs = ['scan_source_files', 'list_batches', 'get_batch', 'delete_batch',
             'validate_source_files', 'compute_preview', 'start_scan',
             'start_validate', 'start_preview', 'get_task_status',
             'get_scan_result', 'get_validation_report', 'get_preview_result',
             'get_diff_detail', 'get_update_center_status']
    for fn in funcs:
        if hasattr(update_service, fn):
            results.append(f"  PASS: {fn} exists")
        else:
            results.append(f"  FAIL: {fn} MISSING")
except Exception as e:
    results.append(f"FAIL: update_service import error: {e}")

# 2. Simple server route check
try:
    with open('backend/app/simple_server.py', encoding='utf-8') as f:
        src = f.read()
    routes = [
        '/api/formal-update/scan',
        '/api/formal-update/batches',
        '/api/formal-update/batch/',
        '/api/formal-update/task/',
    ]
    for r in routes:
        if r in src:
            results.append(f"  PASS: route {r} found in simple_server.py")
        else:
            results.append(f"  FAIL: route {r} NOT found")
    if 'DELETE,OPTIONS' in src:
        results.append("  PASS: CORS DELETE header found")
    else:
        results.append("  FAIL: CORS DELETE header NOT found")
except Exception as e:
    results.append(f"FAIL: simple_server check error: {e}")

# 3. Frontend file check
try:
    with open('frontend/src/update-center.js', encoding='utf-8') as f:
        js = f.read()
    checks = ['doScan', 'doValidate', 'doPreview', 'doDeleteBatch', 'apiPost', 'apiDelete', 'startPolling']
    for c in checks:
        if c in js:
            results.append(f"  PASS: JS function {c} found")
        else:
            results.append(f"  FAIL: JS function {c} MISSING")
    if 'U2+U3' in js:
        results.append("  PASS: U2+U3 mode marker found")
    else:
        results.append("  FAIL: U2+U3 mode marker MISSING")
except Exception as e:
    results.append(f"FAIL: frontend check error: {e}")

# 4. Safety check: no write to formal data paths
try:
    with open('backend/app/services/update_service.py', encoding='utf-8') as f:
        svc = f.read()
    dangerous = ['data-output/phase2', 'data-output/new_product', 'data-output/inventory',
                 'data-output/monthly_sales', 'versions/formal-version.json']
    safe = True
    for d in dangerous:
        if d in svc:
            results.append(f"  WARN: found reference to formal path: {d}")
            safe = False
    if safe:
        results.append("  PASS: no direct write to formal data paths")
    # Check staging path
    if 'data-staging/formal-update' in svc:
        results.append("  PASS: staging path data-staging/formal-update found")
    else:
        results.append("  FAIL: staging path NOT found")
except Exception as e:
    results.append(f"FAIL: safety check error: {e}")

with open('scripts/_u2u3_test_out.txt', 'w', encoding='utf-8') as f:
    f.write('\n'.join(results))
print('\n'.join(results))
