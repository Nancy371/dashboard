import ast, sys, os
from pathlib import Path
os.chdir(Path(__file__).resolve().parents[1])
out = []
# Check simple_server syntax
try:
    ast.parse(open('backend/app/simple_server.py', encoding='utf-8').read())
    out.append('PASS: simple_server.py syntax OK')
except SyntaxError as e:
    out.append(f'FAIL: simple_server.py syntax error line {e.lineno}: {e.msg}')
# Check update_service syntax
try:
    ast.parse(open('backend/app/services/update_service.py', encoding='utf-8').read())
    out.append('PASS: update_service.py syntax OK')
except SyntaxError as e:
    out.append(f'FAIL: update_service.py syntax error line {e.lineno}: {e.msg}')
# Check update-center.js
try:
    js = open('frontend/src/update-center.js', encoding='utf-8').read()
    checks = ['doScan', 'doValidate', 'doPreview', 'UC.scan', 'apiPost', 'apiDelete', 'startPolling', 'renderMetricsDiff', 'renderPipeline', 'renderDatasource']
    for c in checks:
        out.append(f'  {"PASS" if c in js else "FAIL"}: JS {c}')
except Exception as e:
    out.append(f'FAIL: JS check error: {e}')
# Check CSS
try:
    css = open('frontend/src/update-center.css', encoding='utf-8').read()
    css_checks = ['status-ok', 'status-err', 'step-done', 'step-fail', 'task-bar', 'detail-diff', 'sku-chip', 'check-table']
    for c in css_checks:
        out.append(f'  {"PASS" if c in css else "FAIL"}: CSS {c}')
except Exception as e:
    out.append(f'FAIL: CSS check error: {e}')
# Safety check
try:
    svc = open('backend/app/services/update_service.py', encoding='utf-8').read()
    if 'data-staging/formal-update' in svc:
        out.append('PASS: staging path found')
    else:
        out.append('FAIL: staging path NOT found')
    dangerous = ['data-output/phase2', 'versions/formal-version.json']
    safe = True
    for d in dangerous:
        if ("open(" in svc and d in svc) or ("write(" in svc and d in svc):
            out.append(f'WARN: possible write to {d}')
            safe = False
    if safe:
        out.append('PASS: no direct write to formal data paths detected')
except Exception as e:
    out.append(f'FAIL: safety check error: {e}')
with open('scripts/_u2u3_smoke_out.txt', 'w', encoding='utf-8') as f:
    f.write('\n'.join(out))
