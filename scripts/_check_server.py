import ast
import sys
import os
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
os.chdir(ROOT)
filepath = 'backend/app/simple_server.py'
with open(filepath, encoding='utf-8') as f:
    source = f.read()
try:
    ast.parse(source)
    result = "SIMPLE_SERVER_SYNTAX_OK"
except SyntaxError as e:
    result = f"SYNTAX_ERROR: line {e.lineno}: {e.msg}"
with open('scripts/_check_server_out.txt', 'w', encoding='utf-8') as out:
    out.write(result + "\n")
print(result)
