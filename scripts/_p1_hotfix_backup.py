"""P1热修复前备份和哈希记录 - 率板块/成功率/过会月份/口径文档"""
import hashlib, shutil, json, os
from pathlib import Path
from datetime import datetime

ROOT = Path(__file__).resolve().parents[1]
ts = datetime.now().strftime('%Y%m%d_%H%M%S')
backup_dir = ROOT / "hotfix-backups" / f"dashboard_metric_success_approval_month_{ts}"
backup_dir.mkdir(parents=True, exist_ok=True)

# Code files to backup
code_files = [
    "backend/app/services/data_service.py",
    "backend/app/simple_server.py",
    "frontend/src/static-dashboard.js",
    "frontend/src/styles.css",
    "config/metric_definitions.json",
]

# Data files to hash (read-only verification)
data_files = [
    "versions/formal-version.json",
    "versions/candidate_20260624_152752/candidate_sku_summary.csv",
    "versions/candidate_20260624_152752/candidate_sku_region_detail.csv",
    "versions/candidate_20260624_152752/candidate_metrics.json",
]

# Docs to backup
doc_files = [
    "docs-output/formal-dashboard-metric-definition.md",
]

def file_hash(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(8192), b''):
            h.update(chunk)
    return h.hexdigest()[:16]

results = {
    "backup_time": datetime.now().isoformat(),
    "hotfix_id": f"dashboard_metric_success_approval_month_{ts}",
    "prd_scope": "率板块调整/成功率计算/过会月份/口径文档更新",
    "code_files": {},
    "data_hashes_before": {},
    "doc_files": {},
    "baseline_metrics": {
        "sku_count": 1735,
        "sku_region_count": 5666,
        "valid_stock_rate_sku_count": 1330,
        "valid_sell_through_rate_sku_count": 1281,
        "low_stock_rate_total_sku_count": 71,
        "has_stock_no_recent_sales_sku_count": 356,
        "no_sales_sku_count": 476,
        "total_sales_qty_including_yipan": 488217,
        "total_sales_qty_excluding_yipan": 400105,
        "gmv": 14887822.22,
        "gross_profit_amount": 2682741.90,
        "weighted_gross_margin_rate": 0.180197,
    }
}

# Backup code files
for rel in code_files:
    src = ROOT / rel
    if src.exists():
        dst = backup_dir / rel.replace("/", "_")
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        h = file_hash(src)
        results["code_files"][rel] = {"hash": h, "backup": str(dst.name)}
        print(f"  Backed up: {rel} (hash={h})")
    else:
        print(f"  SKIP (not found): {rel}")

# Hash data files
for rel in data_files:
    src = ROOT / rel
    if src.exists():
        h = file_hash(src)
        results["data_hashes_before"][rel] = h
        print(f"  Hashed: {rel} (hash={h})")

# Backup doc files
for rel in doc_files:
    src = ROOT / rel
    if src.exists():
        dst = backup_dir / rel.replace("/", "_")
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        h = file_hash(src)
        results["doc_files"][rel] = {"hash": h, "backup": str(dst.name)}
        print(f"  Backed up: {rel} (hash={h})")

# Save manifest
manifest_path = backup_dir / "backup_manifest.json"
with open(manifest_path, 'w', encoding='utf-8') as f:
    json.dump(results, f, indent=2, ensure_ascii=False)

print(f"\nBackup complete: {backup_dir}")
print(f"Manifest: {manifest_path}")