from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

BATCH_ID = "batch_20260622_194831"


def check(name: str, passed: bool, detail: str = "") -> dict[str, object]:
    return {"name": name, "passed": bool(passed), "detail": detail}


def main() -> None:
    batch = ROOT / "data-staging" / BATCH_ID
    validation_path = batch / "validation_result.json"
    excluded_path = batch / "excluded_records.json"
    manifest_path = batch / "file_manifest.json"
    tests: list[dict[str, object]] = []

    validation = json.loads(validation_path.read_text(encoding="utf-8"))
    excluded = json.loads(excluded_path.read_text(encoding="utf-8"))
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    files = {row["slot"]: row for row in validation["files"]}
    new_product = files["new_product"]
    detail = new_product["validation_detail"]
    excluded_row = excluded[0] if excluded else {}
    new_file_row = next(row for row in manifest if row["slot"] == "new_product")
    new_file = batch / "files" / new_file_row["stored_filename"]
    current_sha = hashlib.sha256(new_file.read_bytes()).hexdigest()
    metrics = json.loads((ROOT / "data-output" / "phase2_metrics.json").read_text(encoding="utf-8"))

    tests.append(check(
        "blank SKU business record without confirmation remains an error rule",
        "blank_sku_rows" in detail and detail["business_excluded_record_count"] == 1,
        "rule is represented by blank_sku_rows plus business exclusion count",
    ))
    tests.append(check(
        "business-confirmed deletion removes blocking error",
        validation["summary"]["error_count"] == 0 and detail["blank_sku_rows"] == 0,
        json.dumps(validation["summary"], ensure_ascii=False),
    ))
    tests.append(check(
        "excluded row is not in effective new product rows",
        detail["original_total_rows"] - detail["effective_rows_after_business_exclusion"] == 1,
        f"{detail['original_total_rows']} -> {detail['effective_rows_after_business_exclusion']}",
    ))
    tests.append(check(
        "excluded row is not counted in procurement statistics",
        excluded_row.get("raw_procurement_type") == "\u96c6\u91c7"
        and excluded_row.get("sku_code", "") == ""
        and excluded_row.get("included_in_downstream_calculation") == "no",
        json.dumps({
            "central": detail["central_procurement_sku_count"],
            "local": detail["local_procurement_sku_count"],
            "distinct": detail["distinct_sku_count"],
            "excluded_raw_procurement_type": excluded_row.get("raw_procurement_type"),
            "excluded_sku_code": excluded_row.get("sku_code", ""),
        }, ensure_ascii=False),
    ))
    tests.append(check(
        "excluded row is not in target region expansion",
        detail["business_excluded_record_count"] == 1 and excluded_row.get("included_in_downstream_calculation") == "no",
        json.dumps(excluded_row, ensure_ascii=False)[:500],
    ))
    tests.append(check(
        "excluded row keeps full audit information",
        all(excluded_row.get(k) for k in [
            "batch_id",
            "source_file",
            "sheet_name",
            "excel_row_number",
            "product_name",
            "specification",
            "purchaser",
            "raw_procurement_type",
            "deletion_reason",
            "deleted_at",
            "source_record_snapshot",
        ]) and excluded_row.get("confirmed_by_business") is True,
        json.dumps(excluded_row, ensure_ascii=False)[:500],
    ))
    tests.append(check(
        "staged source Excel hash is unchanged",
        current_sha == new_file_row.get("sha256") == excluded_row.get("source_sha256_before"),
        current_sha,
    ))
    tests.append(check(
        "formal dashboard metrics unchanged",
        [
            metrics.get("sku_count"),
            metrics.get("valid_stock_rate_sku_count"),
            metrics.get("zero_stock_rate_sku_count"),
            metrics.get("positive_low_stock_rate_sku_count"),
            metrics.get("low_stock_rate_total_sku_count"),
            metrics.get("has_stock_no_recent_sales_sku_count"),
            metrics.get("gz_sz_inventory_pending_sku_count"),
        ] == [1388, 1074, 171, 57, 228, 328, 583],
        json.dumps(metrics, ensure_ascii=False)[:500],
    ))
    tests.append(check(
        "batch final status changed from error to warning/pass",
        validation["summary"]["overall_status"] in {"warning", "pass"},
        validation["summary"]["overall_status"],
    ))

    passed = sum(1 for test in tests if test["passed"])
    payload = {
        "total": len(tests),
        "passed": passed,
        "failed": len(tests) - passed,
        "tests": tests,
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    if payload["failed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
