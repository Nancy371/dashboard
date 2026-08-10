"""P0修复1: 删除regions()中广深强制数据暂缺覆盖"""
import pathlib, re

fpath = pathlib.Path(__file__).resolve().parents[1] / "backend" / "app" / "services" / "data_service.py"
text = fpath.read_text(encoding='utf-8')

# Find and replace the line with regex
pattern = r'item\["inventory_data_status"\]\s*=\s*DATA_NA\s+if\s+item\["region_standard"\]\s+in\s+\{GZ,\s*SZ\}\s+else\s+"[^"]*"'
match = re.search(pattern, text)
if match:
    old_line = match.group()
    new_line = '# P0修复: 删除广深强制"数据暂缺"覆盖，使用_compute_region_summary实际计算值'
    text = text.replace(old_line, new_line)
    fpath.write_text(text, encoding='utf-8')
    print(f"FIX1 OK: Replaced line: {old_line[:80]}...")
else:
    print("FIX1 FAIL: Pattern not found")