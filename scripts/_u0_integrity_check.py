#!/usr/bin/env python3
"""U0: Verify formal data files were not modified."""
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
            print(f"  OK: {f}")
        else:
            changed += 1
            print(f"  CHANGED: {f} (backup={bh}, current={ch})")
    else:
        print(f"  MISSING: {f} (backup_exists={bf.exists()}, current_exists={cf.exists()})")

print(f"\nResult: {ok} unchanged, {changed} changed out of {len(FILES)} files")
if changed == 0:
    print("CONFIRMED: Formal data has NOT been modified.")
else:
    print("WARNING: Formal data has been modified!")