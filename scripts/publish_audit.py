#!/usr/bin/env python3
"""Pre-release audit script for candidate_20260624_152752."""
from __future__ import annotations
import json, hashlib, sys
from pathlib import Path
from datetime import datetime

ROOT = Path(__file__).resolve().parents[1]
VERSIONS = ROOT / "versions"
CANDIDATE_ID = "candidate_20260624_152752"
CANDIDATE_DIR = VERSIONS / CANDIDATE_ID

REQUIRED_FILES = [
    "candidate_manifest.json",
    "candidate_metrics.json",
    "sku_summary.csv",
    "sku_region_detail.csv",
    "candidate_filter_options.json",
    "problem_summary.csv",
    "file-manifest.json",
    "finalize-checkpoint.json",
]

results = {}

# === 4.1 Candidate Version Check ===
print("=" * 60)
print("4.1 CANDIDATE VERSION CHECK")
print("=" * 60)

# Check required files exist
all_exist = True
for f in REQUIRED_FILES:
    # candidate_ prefix for CSV files in version dir
    version_path = CANDIDATE_DIR / f
    if not version_path.exists():
        version_path = CANDIDATE_DIR / ("candidate_" + f)
    exists = version_path.exists()
    status = "OK" if exists else "MISSING"
    print(f"  {f}: {status}")
    if not exists:
        all_exist = False

results["required_files_all_exist"] = all_exist

# Check JSON parseable
json_files = ["candidate_manifest.json", "candidate_metrics.json", "candidate_filter_options.json", "file-manifest.json", "finalize-checkpoint.json"]
json_ok = True
for jf in json_files:
    fp = CANDIDATE_DIR / jf
    if fp.exists():
        try:
            json.loads(fp.read_text(encoding="utf-8"))
            print(f"  {jf}: JSON OK")
        except Exception as e:
            print(f"  {jf}: JSON PARSE ERROR: {e}")
            json_ok = False
    else:
        print(f"  {jf}: MISSING")
        json_ok = False
results["json_parseable"] = json_ok

# Check CSV readable
csv_files = ["candidate_sku_summary.csv", "candidate_sku_region_detail.csv", "problem_summary.csv"]
csv_ok = True
for cf in csv_files:
    fp = CANDIDATE_DIR / cf
    if fp.exists():
        try:
            import pandas as pd
            df = pd.read_csv(fp, nrows=1, encoding="utf-8-sig")
            rows = sum(1 for _ in open(fp, encoding="utf-8-sig")) - 1
            print(f"  {cf}: CSV OK ({rows} rows)")
        except Exception as e:
            print(f"  {cf}: CSV ERROR: {e}")
            csv_ok = False
    else:
        print(f"  {cf}: MISSING")
        csv_ok = False
results["csv_readable"] = csv_ok

# Check files non-empty
non_empty = True
for f in REQUIRED_FILES:
    fp = CANDIDATE_DIR / f
    if not fp.exists():
        fp = CANDIDATE_DIR / ("candidate_" + f)
    if fp.exists() and fp.stat().st_size == 0:
        print(f"  {f}: EMPTY FILE")
        non_empty = False
results["files_non_empty"] = non_empty

# SHA256 hash check
manifest_path = CANDIDATE_DIR / "file-manifest.json"
if manifest_path.exists():
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    checked = 0
    passed = 0
    failed = []
    for entry in manifest:
        rp = entry["relative_path"]
        expected = entry.get("sha256", "")
        fp = CANDIDATE_DIR / rp
        if not fp.exists():
            print(f"  MISSING: {rp}")
            continue
        actual = hashlib.sha256(fp.read_bytes()).hexdigest()
        checked += 1
        if actual == expected:
            passed += 1
        else:
            failed.append(rp)
            print(f"  HASH FAIL: {rp}")
    print(f"  SHA256: {passed}/{checked} passed, {len(failed)} failed")
    results["sha256_passed"] = passed
    results["sha256_total"] = checked
    results["sha256_failed"] = failed
else:
    results["sha256_passed"] = 0
    results["sha256_total"] = 0
    results["sha256_failed"] = ["file-manifest.json missing"]

# Check candidate ID consistency
manifest_data = json.loads((CANDIDATE_DIR / "candidate_manifest.json").read_text(encoding="utf-8"))
metrics_data = json.loads((CANDIDATE_DIR / "candidate_metrics.json").read_text(encoding="utf-8"))
cid_manifest = manifest_data.get("candidate_id", "")
cid_metrics = metrics_data.get("candidate_id", "")
print(f"  candidate_id (manifest): {cid_manifest}")
print(f"  candidate_id (metrics): {cid_metrics}")
results["candidate_id_consistent"] = (cid_manifest == CANDIDATE_ID and cid_metrics == CANDIDATE_ID)

# Check candidate status
status = manifest_data.get("status", "")
publish_status = manifest_data.get("publish_status", manifest_data.get("candidate_status", ""))
is_formal = manifest_data.get("is_formal", False)
is_active = manifest_data.get("is_active", False)
print(f"  status: {status}")
print(f"  publish_status: {publish_status}")
print(f"  is_formal: {is_formal}")
print(f"  is_active: {is_active}")
results["status_unpublished"] = (status == "unpublished")
results["publish_status_not_published"] = (publish_status in ["not_published", "unpublished", None, ""])
results["not_yet_formal"] = (not is_formal)
results["not_yet_active"] = (not is_active)

# === 4.2 Test Gate ===
print()
print("=" * 60)
print("4.2 TEST GATE")
print("=" * 60)

test_path = CANDIDATE_DIR / "test_result.json"
if test_path.exists():
    test_data = json.loads(test_path.read_text(encoding="utf-8"))
    total = test_data.get("total", test_data.get("tests_total", 0))
    passed = test_data.get("passed", test_data.get("tests_passed", 0))
    failed = test_data.get("failed", test_data.get("tests_failed", 0))
    blocked = test_data.get("blocked", test_data.get("tests_blocked", 0))
    skipped = test_data.get("skipped", test_data.get("tests_skipped", 0))
    release_gate = test_data.get("release_gate_status", metrics_data.get("release_gate_status", ""))
    print(f"  tests_total: {total}")
    print(f"  tests_passed: {passed}")
    print(f"  tests_failed: {failed}")
    print(f"  tests_blocked: {blocked}")
    print(f"  tests_skipped: {skipped}")
    print(f"  release_gate_status: {release_gate}")
    results["tests_total"] = total
    results["tests_passed"] = passed
    results["tests_failed"] = failed
    results["tests_blocked"] = blocked
    results["tests_skipped"] = skipped
    results["release_gate_status"] = release_gate
    results["test_gate_passed"] = (total == 43 and passed == 43 and failed == 0 and blocked == 0 and skipped == 0)
else:
    print("  test_result.json: MISSING")
    results["test_gate_passed"] = False

# === 4.3 Formal Version Identification ===
print()
print("=" * 60)
print("4.3 FORMAL VERSION IDENTIFICATION")
print("=" * 60)

# Check formal-version pointer
formal_version_path = VERSIONS / "formal-version.json"
if formal_version_path.exists():
    fv = json.loads(formal_version_path.read_text(encoding="utf-8"))
    print(f"  formal-version.json exists: {json.dumps(fv, indent=2)}")
    results["formal_version_pointer"] = fv
else:
    print("  formal-version.json: NOT FOUND (no formal version pointer yet)")
    results["formal_version_pointer"] = None

# Check baseline manifest
baseline_manifest = ROOT / "baseline" / "phase2-approved" / "manifest.json"
if baseline_manifest.exists():
    bm = json.loads(baseline_manifest.read_text(encoding="utf-8-sig"))
    print(f"  baseline manifest: {json.dumps(bm, indent=2)[:200]}")
    results["baseline_manifest"] = bm
else:
    print("  baseline/phase2-approved/manifest.json: NOT FOUND")
    results["baseline_manifest"] = None

# Check formal data files
formal_data = ROOT / "data-output"
formal_csvs = [
    "phase2_sku_summary_metrics.csv",
    "phase2_sku_region_metrics.csv",
    "phase2_region_stock_summary.csv",
    "phase2_purchaser_stock_summary.csv",
    "phase2_metrics.json",
    "phase2_validation_metrics.json",
]
for fc in formal_csvs:
    fp = formal_data / fc
    exists = fp.exists()
    size = fp.stat().st_size if exists else 0
    print(f"  {fc}: {'OK' if exists else 'MISSING'} ({size} bytes)")

# Check formal metrics
formal_metrics_path = formal_data / "phase2_metrics.json"
if formal_metrics_path.exists():
    fm = json.loads(formal_metrics_path.read_text(encoding="utf-8"))
    print(f"  formal metrics: {json.dumps(fm, indent=2)[:300]}")
    results["formal_metrics"] = fm

formal_validation_path = formal_data / "phase2_validation_metrics.json"
if formal_validation_path.exists():
    fvm = json.loads(formal_validation_path.read_text(encoding="utf-8"))
    print(f"  formal validation metrics keys: {list(fvm.keys())}")
    results["formal_validation_metrics"] = fvm

# Check candidates.json for formal info
candidates_json = VERSIONS / "candidates.json"
if candidates_json.exists():
    candidates = json.loads(candidates_json.read_text(encoding="utf-8"))
    for c in candidates:
        if c.get("candidate_id") == CANDIDATE_ID:
            print(f"  candidates.json entry: {json.dumps(c, indent=2)}")
            results["candidate_entry"] = c
            break

# Print summary
print()
print("=" * 60)
print("AUDIT SUMMARY")
print("=" * 60)
gates = [
    ("Required files exist", results.get("required_files_all_exist")),
    ("JSON parseable", results.get("json_parseable")),
    ("CSV readable", results.get("csv_readable")),
    ("Files non-empty", results.get("files_non_empty")),
    ("SHA256 all pass", results.get("sha256_failed", ["check"]) == []),
    ("Candidate ID consistent", results.get("candidate_id_consistent")),
    ("Status unpublished", results.get("status_unpublished")),
    ("Publish status not_published", results.get("publish_status_not_published")),
    ("Not yet formal", results.get("not_yet_formal")),
    ("Not yet active", results.get("not_yet_active")),
    ("Test gate passed", results.get("test_gate_passed")),
]
all_pass = True
for name, val in gates:
    status = "PASS" if val else "FAIL"
    if not val:
        all_pass = False
    print(f"  [{status}] {name}")

print()
print(f"ALL GATES: {'PASSED' if all_pass else 'FAILED'}")
results["all_gates_passed"] = all_pass

# Save results
results["timestamp"] = datetime.now().isoformat()
results["candidate_id"] = CANDIDATE_ID
output_path = ROOT / "logs" / "pre-release-audit.json"
output_path.parent.mkdir(parents=True, exist_ok=True)
output_path.write_text(json.dumps(results, ensure_ascii=False, indent=2), encoding="utf-8")
print(f"\nResults saved to: {output_path}")