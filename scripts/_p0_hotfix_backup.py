"""P0热修复前备份和哈希记录"""
import hashlib, shutil, json, os
from pathlib import Path
from datetime import datetime

ROOT = Path(__file__).resolve().parents[1]
backup_dir = ROOT / "hotfix-backups" / f"p0_gz_sz_fix_{datetime.now().strftime('%Y%m%d')}"
backup_dir.mkdir(parents=True, exist_ok=True)

files_to_backup = [
    "backend/app/services/data_service.py",
    "backend/app/simple_server.py",
    "frontend/src/static-dashboard.js",
    "frontend/src/styles.css",
]

# Also hash critical data files (read-only verification)
data_files_to_hash = [
    "versions/formal-version.json",
    "versions/candidate_20260624_152752/candidate_sku_summary.csv",
    "versions/candidate_20260624_152752/candidate_sku_region_detail.csv",
    "versions/candidate_20260624_152752/candidate_metrics.json",
]

def file_hash(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(8192), b''):
            h.update(chunk)
    return h.hexdigest()[:16]

results = {"backup_time": datetime.now().isoformat(), "code_files": {}, "data_hashes_before": {}}

# Backup code files
for rel in files_to_backup:
    src = ROOT / rel
    if src.exists():
        dst = backup_dir / rel.replace("/", "_")
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        h = file_hash(src)
        results["code_files"][rel] = {"hash": h, "backup": str(dst.name)}
        print(f"  Backed up: {rel} (hash={h})")

# Hash data files (no backup, just record)
for rel in data_files_to_hash:
    src = ROOT / rel
    if src.exists():
        h = file_hash(src)
        results["data_hashes_before"][rel] = h
        print(f"  Data hash: {rel} = {h}")

# Save results
result_path = backup_dir / "backup_manifest.json"
with open(result_path, 'w', encoding='utf-8') as f:
    json.dump(results, f, ensure_ascii=False, indent=2)
print(f"\nBackup manifest: {result_path}")
print(f"Backup dir: {backup_dir}")