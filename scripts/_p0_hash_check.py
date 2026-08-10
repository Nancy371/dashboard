"""验证正式数据哈希未变"""
import hashlib, pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]
formal = ROOT / "versions" / "formal-version.json"
candidate_summary = ROOT / "versions" / "candidate_20260624_152752" / "candidate_sku_summary.csv"
candidate_detail = ROOT / "versions" / "candidate_20260624_152752" / "candidate_sku_region_detail.csv"

out = []
for name, p in [("formal-version.json", formal), ("candidate_summary.csv", candidate_summary), ("candidate_detail.csv", candidate_detail)]:
    if p.exists():
        h = hashlib.md5(p.read_bytes()).hexdigest()[:16]
        out.append(f"{name}: {h}")
    else:
        out.append(f"{name}: NOT FOUND")

(ROOT / "scripts" / "_p0_hash_out.txt").write_text('\n'.join(out), encoding='utf-8')
