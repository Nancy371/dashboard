"""Quick syntax check for U4 changes - writes result to file."""
import ast
import sys
import os
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
os.chdir(ROOT)

files = [
    "backend/app/services/update_service.py",
    "backend/app/services/data_service.py",
    "backend/app/simple_server.py",
    "backend/tests/test_u4_snapshot_update_rollback.py",
]

results = []
all_ok = True
for f in files:
    try:
        with open(f, encoding="utf-8") as fh:
            ast.parse(fh.read())
        results.append(f"OK: {f}")
    except SyntaxError as e:
        results.append(f"FAIL: {f} - {e}")
        all_ok = False

results.append(f"\nAll passed: {all_ok}")

with open("backend/tests/_u4_check_result.txt", "w", encoding="utf-8") as out:
    out.write("\n".join(results))

print("\n".join(results))
