#!/usr/bin/env python3
"""Verify formal data files were not modified during publish."""
import hashlib
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BACKUP = ROOT / "versions" / "formal-backup-pre-publish"
CURRENT = ROOT / "data-output"

FILES = [
    "phase2_sku_summary_metrics.csv",
    "phase2_sku_region_metrics.csv",
    "phase2_region_stock_summary.csv",
    "phase2_purchaser_stock_summary.csv",
    "phase2_metrics.json",
    "phase2_validation_metrics.json",
]

ok = 0
changed = 0
for f in FILES:
    bf = BACKUP / f
    cf = CURRENT / f
    if bf.exists() and cf.exists():
        bh = hashlib.sha256(bf.read_bytes()).hexdigest()[:16]
        ch = hashlib.sha256(cf.read_bytes()).hexdigest()[:16]
        if bh == ch:
            ok += 1
        else:
            changed += 1
            print(f"CHANGED: {f}")
    else:
        print(f"MISSING: {f}")

print(f"Formal data integrity: {ok}/{ok + changed} unchanged, {changed} changed")
if changed > 0:
    print("FAIL: Formal data files were modified!")
    exit(1)
else:
    print("PASS: All formal data files unchanged")