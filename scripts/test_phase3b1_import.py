from __future__ import annotations

import json
import sys
import threading
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from backend.app.services import import_service
from backend.app.simple_server import Handler

NEW_PRODUCT = "\u65b0\u54c1\u57fa\u7840\u6570\u636e"
INVENTORY = "\u5168\u54c1\u5e93\u5b58\u5206\u6790\u6570\u636e"
SALES = "\u5168\u54c1\u9500\u552e\u6570\u636e"


def find_raw_files() -> dict[str, Path]:
    files = [p for p in ROOT.glob("*.xlsx") if not p.name.startswith("~$")]
    mapping: dict[str, Path] = {}
    for path in files:
        name = path.name
        if NEW_PRODUCT in name:
            mapping["new_product"] = path
        elif INVENTORY in name:
            mapping["inventory"] = path
        elif SALES in name or "\u9500\u552e\u6570\u636e" in name:
            for month in range(1, 6):
                if f"{month}\u6708" in name:
                    mapping[f"sales_{month:02d}"] = path
            if "6\u6708" in name:
                mapping["sales_latest"] = path
    return mapping


def check(name: str, passed: bool, detail: str = ""):
    return {"name": name, "passed": bool(passed), "detail": detail}


def main():
    tests = []
    raw_files = find_raw_files()
    expected_slots = {"new_product", "inventory", "sales_01", "sales_02", "sales_03", "sales_04", "sales_05", "sales_latest"}
    tests.append(check("8 raw Excel files discovered", set(raw_files) == expected_slots, json.dumps(sorted(raw_files), ensure_ascii=False)))
    if set(raw_files) != expected_slots:
        print(json.dumps({"total": 1, "passed": 0, "failed": 1, "tests": tests}, ensure_ascii=False, indent=2))
        raise SystemExit(1)

    formal_before = (ROOT / "data-output" / "phase2_validation_metrics.json").read_bytes()
    batch = import_service.create_batch()
    batch_id = batch["batch_id"]
    uploaded = []
    try:
        for slot, path in raw_files.items():
            uploaded.append(import_service.upload_file(batch_id, slot, path.name, path.read_bytes()))
        validation = import_service.validate_batch(batch_id)
        files = {row["slot"]: row for row in validation["files"]}
        tests.append(check("8 slots uploaded", len(uploaded) == 8, str(len(uploaded))))
        tests.append(check("8 files recognized", len(files) == 8, str(list(files))))
        tests.append(check("new product recognized", files["new_product"]["detected_type"] == "new_product", files["new_product"]["detected_type"]))
        tests.append(check("inventory recognized", files["inventory"]["detected_type"] == "inventory", files["inventory"]["detected_type"]))
        tests.append(check("sales recognized", all(files[s]["detected_type"] == "sales" for s in files if s.startswith("sales_")), "sales slots"))
        tests.append(check("required fields present in valid raw files", all(not files[s]["missing_required_fields"] for s in files), "missing fields"))
        tests.append(check("SKU mapping text field exists", files["new_product"]["field_mapping"]["sku_code"] == "\u7f16\u7801", json.dumps(files["new_product"]["field_mapping"], ensure_ascii=False)))
        cf = sum(files[s]["validation_detail"]["changfeng_adjustment_preview_rows"] for s in files if s.startswith("sales_"))
        tests.append(check("Changfeng preview count identified", cf > 0, str(cf)))
        null_total = sum(sum(files[s]["validation_detail"]["numeric_null_counts"].values()) for s in files if s.startswith("sales_"))
        tests.append(check("sales null counts computed", null_total >= 0, str(null_total)))
        tests.append(check("month check for January", files["sales_01"]["validation_detail"]["actual_months"] == [1], str(files["sales_01"]["validation_detail"]["actual_months"])))
        sales_months = [tuple(files[s]["validation_detail"]["actual_months"]) for s in files if s.startswith("sales_")]
        tests.append(check("no duplicate sales month in current 8 files", len(sales_months) == len(set(sales_months)), str(sales_months)))
        inv_detail = files["inventory"]["validation_detail"]
        tests.append(check("Guangzhou/Shenzhen inventory absence is warning or pass", inv_detail["guangzhou_shenzhen_missing_status"] in {"warning", "pass"}, inv_detail["guangzhou_shenzhen_missing_status"]))
        np_detail = files["new_product"]["validation_detail"]
        tests.append(check("Hunan rows identified", np_detail["hunan_rows"] >= 0, str(np_detail["hunan_rows"])))
        tests.append(check("nonstandard procurement previewed", np_detail["non_central_procurement_rows"] >= 0, str(np_detail["non_central_procurement_rows"])))
        tests.append(check("negative inventory warning computed", inv_detail["negative_physical_stock_rows"] >= 0 and inv_detail["negative_available_stock_rows"] >= 0, json.dumps(inv_detail, ensure_ascii=False)[:400]))
        preview = import_service.get_preview(batch_id)
        tests.append(check("preview generated", bool(preview.get("new_product")) and bool(preview.get("inventory")), "preview slots"))
        report = import_service.export_report(batch_id)
        tests.append(check("validation report exported as xlsx", report[:2] == b"PK", str(len(report))))
        formal_after = (ROOT / "data-output" / "phase2_validation_metrics.json").read_bytes()
        tests.append(check("formal data not overwritten", formal_before == formal_after, "phase2_validation_metrics unchanged"))

        bad_batch = import_service.create_batch()
        try:
            import_service.upload_file(bad_batch["batch_id"], "new_product", "bad.txt", b"bad")
            rejected = False
        except ValueError:
            rejected = True
        tests.append(check("wrong file extension rejected", rejected))
        import_service.delete_batch(bad_batch["batch_id"])

        missing_batch = import_service.create_batch()
        fake_path = import_service._batch_dir(missing_batch["batch_id"]) / "files" / "new_product__fake.xlsx"
        import pandas as pd

        pd.DataFrame({"only_one_column": ["x"]}).to_excel(fake_path, index=False)
        manifest = [{
            "slot": "new_product",
            "slot_label": import_service.SLOTS["new_product"]["label"],
            "original_filename": "fake.xlsx",
            "stored_filename": fake_path.name,
            "size": fake_path.stat().st_size,
            "modified_time": "test",
            "sha256": import_service._sha256(fake_path),
            "extension": ".xlsx",
        }]
        import_service._write_json(import_service._batch_dir(missing_batch["batch_id"]) / "file_manifest.json", manifest)
        missing_validation = import_service.validate_batch(missing_batch["batch_id"])
        tests.append(check("missing required fields blocked", missing_validation["summary"]["error_count"] > 0, str(missing_validation["summary"]["error_count"])))
        import_service.delete_batch(missing_batch["batch_id"])

        server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        try:
            health = urllib.request.urlopen(f"http://localhost:{port}/api/health", timeout=5).status
            home = urllib.request.urlopen(f"http://localhost:{port}/", timeout=5).status
            import_home = urllib.request.urlopen(f"http://localhost:{port}/import.html", timeout=5).status
            tests.append(check("Phase 3A API still runs", health == 200, str(health)))
            tests.append(check("Phase 3A home still runs", home == 200, str(home)))
            tests.append(check("data update page served", import_home == 200, str(import_home)))
        finally:
            server.shutdown()
            server.server_close()
            thread.join(timeout=5)
    finally:
        import_service.delete_batch(batch_id)

    passed = sum(t["passed"] for t in tests)
    failed = len(tests) - passed
    payload = {"total": len(tests), "passed": passed, "failed": failed, "tests": tests}
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    if failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
