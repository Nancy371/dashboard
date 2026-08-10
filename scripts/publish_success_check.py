#!/usr/bin/env python3
"""Final publish success condition check."""
import json
import urllib.request
from pathlib import Path
from datetime import datetime

ROOT = Path(__file__).resolve().parents[1]
API = "http://localhost:8000/api"

def api(path):
    return json.loads(urllib.request.urlopen(f"{API}{path}").read())

results = {}

# Condition 1: formal-version.json exists and points to correct candidate
fv_path = ROOT / "versions" / "formal-version.json"
if fv_path.exists():
    fv = json.loads(fv_path.read_text(encoding="utf-8"))
    results["formal_version_pointer"] = "PASS" if fv.get("source_candidate_id") == "candidate_20260624_152752" else "FAIL"
else:
    results["formal_version_pointer"] = "FAIL"

# Condition 2: Health API shows formal version
h = api("/health")
results["health_formal_version"] = "PASS" if h.get("data_version") == "formal:candidate_20260624_152752" else "FAIL"

# Condition 3: Summary shows 1735 SKU (not 1388)
s = api("/summary")
results["sku_count_1735"] = "PASS" if s["sku_count"] == 1735 else "FAIL"

# Condition 4: Weighted stock rate matches candidate metrics
results["weighted_rate_match"] = "PASS" if abs(s["weighted_stock_rate"] - 0.957) < 0.01 else "FAIL"

# Condition 5: Formal data files unchanged
import hashlib
backup = ROOT / "versions" / "formal-backup-pre-publish"
current = ROOT / "data-output"
files = ["phase2_sku_summary_metrics.csv", "phase2_sku_region_metrics.csv", "phase2_region_stock_summary.csv",
         "phase2_purchaser_stock_summary.csv", "phase2_metrics.json", "phase2_validation_metrics.json"]
all_unchanged = all(
    hashlib.sha256((backup / f).read_bytes()).hexdigest() == hashlib.sha256((current / f).read_bytes()).hexdigest()
    for f in files if (backup / f).exists() and (current / f).exists()
)
results["formal_data_unchanged"] = "PASS" if all_unchanged else "FAIL"

# Condition 6: Backup exists
results["backup_exists"] = "PASS" if backup.exists() else "FAIL"

# Condition 7: Candidate manifest shows published
manifest = json.loads((ROOT / "versions/candidate_20260624_152752/candidate_manifest.json").read_text(encoding="utf-8"))
results["manifest_published"] = "PASS" if manifest.get("status") == "published" and manifest.get("is_formal") == True else "FAIL"

# Condition 8: Candidate CSV files unchanged (34/35, manifest update expected)
fm = json.loads((ROOT / "versions/candidate_20260624_152752/file-manifest.json").read_text(encoding="utf-8"))
csv_pass = sum(1 for e in fm if e.get("relative_path", e.get("file", "")) != "candidate_manifest.json" and
               hashlib.sha256((ROOT / "versions/candidate_20260624_152752" / e.get("relative_path", e.get("file", ""))).read_bytes()).hexdigest().upper() == e["sha256"].upper())
results["candidate_csv_protected"] = "PASS" if csv_pass >= 34 else "FAIL"

# Condition 9: All API endpoints responding
endpoints = ["/health", "/summary", "/regions", "/purchasers", "/products?page=1&page_size=1", "/sales-trend"]
all_ok = True
for ep in endpoints:
    try:
        api(ep)
    except Exception:
        all_ok = False
        break
results["all_api_endpoints"] = "PASS" if all_ok else "FAIL"

# Print results
print("=" * 60)
print("PUBLISH SUCCESS CONDITIONS")
print("=" * 60)
all_pass = True
for name, status in results.items():
    print(f"  [{status}] {name}")
    if status == "FAIL":
        all_pass = False

print()
if all_pass:
    print("ALL CONDITIONS PASSED - PUBLISH SUCCESSFUL")
else:
    print("SOME CONDITIONS FAILED - REVIEW NEEDED")

# Save report
report = {
    "timestamp": datetime.now().isoformat(timespec="seconds"),
    "candidate_id": "candidate_20260624_152752",
    "conditions": results,
    "overall": "SUCCESS" if all_pass else "FAILED",
    "summary_metrics": {
        "sku_count": s["sku_count"],
        "weighted_stock_rate": s["weighted_stock_rate"],
        "valid_stock_rate_sku_count": s["valid_stock_rate_sku_count"],
    }
}
report_path = ROOT / "logs" / "publish-success-report.json"
report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
print(f"\nReport saved to: {report_path}")