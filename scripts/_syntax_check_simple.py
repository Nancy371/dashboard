import ast, sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
try:
    with (ROOT / 'backend' / 'app' / 'simple_server.py').open(encoding='utf-8') as f:
        ast.parse(f.read())
    print("SIMPLE_SERVER_SYNTAX_OK")
    sys.exit(0)
except SyntaxError as e:
    print(f"SYNTAX_ERROR: {e}")
    sys.exit(1)
