"""Quick syntax check for U4 changes."""
import ast
import sys

files = [
    "backend/app/services/update_service.py",
    "backend/app/services/data_service.py",
    "backend/app/simple_server.py",
    "backend/tests/test_u4_snapshot_update_rollback.py",
]

all_ok = True
for f in files:
    try:
        with open(f, encoding="utf-8") as fh:
            ast.parse(fh.read())
        print(f"OK: {f}")
    except SyntaxError as e:
        print(f"FAIL: {f} - {e}")
        all_ok = False

if all_ok:
    print("\nAll syntax checks passed!")
else:
    print("\nSome syntax checks failed!")
    sys.exit(1)