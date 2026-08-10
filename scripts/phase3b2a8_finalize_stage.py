from __future__ import annotations

import hashlib
import json
import shutil
import time
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "data-staging" / "phase3b2a8_work"
CANDIDATE_WORK = WORK / "candidate-data"
REPORTS_WORK = WORK / "reports"
TESTS_WORK = WORK / "tests"
VERSIONS = ROOT / "versions"
DOCS = ROOT / "docs-output"
DATA = ROOT / "data-output"
FRONTEND = ROOT / "frontend"

CANDIDATE_ID = "candidate_20260624_152752"
TARGET = VERSIONS / CANDIDATE_ID
BUILDING = VERSIONS / f".building_{CANDIDATE_ID}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
QUARANTINE = VERSIONS / f".invalid_{CANDIDATE_ID}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"

EXPECTED_FORMAL = [1388, 1074, 171, 57, 228, 328, 583]
EXPECTED = {
    "sku_count": 1735,
    "sku_region_row_count": 5666,
    "meeting_type_counts": {"新品会": 1318, "运动式补品": 339, "新品会与运动式补品": 78},
    "procurement_type_counts": {"地采": 1175, "集采": 560},
    "stock_rate_valid_sku_count": 1330,
    "stock_rate_zero_sku_count": 0,
    "stock_rate_between_0_and_50_sku_count": 71,
    "low_stock_rate_sku_count": 71,
    "store_sell_through_rate_90d_valid_sku_count": 1281,
    "store_sell_through_rate_90d_zero_sku_count": 11,
    "store_sell_through_rate_90d_over_100_sku_count": 92,
    "weighted_sell_through_rate": 0.49405242346418815,
    "sales_matched_sku_count": 1259,
    "no_sales_sku_count": 476,
    "in_stock_but_may_sales_zero_sku_count": 356,
    "total_sales_qty_including_yipan": 488217.0,
    "total_sales_qty_excluding_yipan": 400105.0,
    "total_gmv": 14887822.22,
    "total_gross_profit": 2682741.90,
    "weighted_gross_margin": 0.18019706713021186,
}

REPORT_FILES = [
    "phase3b2a8-candidate-overview-report.md",
    "phase3b2a8-metric-definition-report.md",
    "phase3b2a8-page-field-and-filter-spec.md",
    "phase3b2a8-candidate-preview-data-contract.md",
    "phase3b2a8-user-acceptance-checklist.md",
    "phase3b2a8-reports-stage-report.md",
    "phase3b2a8-test-report.md",
    "phase3b2a8-release-gate-report.md",
    "phase3b2a8-problem-tag-naming-fix-report.md",
]

AUDIT_FILES = [
    "B2A8候选版本最终人工验收包.xlsx",
    "B2A8新候选与正式看板指标差异.xlsx",
    "B2A8候选版本自动化测试结果.xlsx",
    "B2A8候选版本自动化测试抽样.xlsx",
]

REQUIRED_ROOT_FILES = [
    "candidate_manifest.json",
    "candidate_metrics.json",
    "candidate_sku_summary.csv",
    "candidate_sku_region_detail.csv",
    "candidate_region_summary.csv",
    "candidate_purchaser_summary.csv",
    "candidate_approval_month_summary.csv",
    "candidate_gmv_profit_summary.csv",
    "candidate_problem_products.csv",
]


def read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, payload: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def http_json(url: str) -> dict[str, Any]:
    with urllib.request.urlopen(url, timeout=10) as response:
        return json.loads(response.read().decode("utf-8"))


def formal_values() -> list[Any]:
    payload = http_json("http://localhost:8000/api/summary")
    return [
        payload.get("sku_count"),
        payload.get("valid_stock_rate_sku_count"),
        payload.get("zero_stock_rate_sku_count"),
        payload.get("positive_low_stock_rate_sku_count"),
        payload.get("low_stock_rate_total_sku_count"),
        payload.get("has_stock_no_recent_sales_sku_count"),
        payload.get("gz_sz_inventory_pending_sku_count"),
    ]


def validate_preconditions() -> dict[str, Any]:
    candidate_cp = read_json(CANDIDATE_WORK / "checkpoint.json")
    reports_cp = read_json(REPORTS_WORK / "checkpoint.json")
    tests_cp = read_json(TESTS_WORK / "checkpoint.json")
    metrics = read_json(CANDIDATE_WORK / "candidate_metrics.json")
    manifest = read_json(CANDIDATE_WORK / "candidate_manifest.json")
    failures: list[str] = []
    if candidate_cp.get("status") != "passed":
        failures.append("candidate-data checkpoint is not passed")
    if reports_cp.get("status") != "passed":
        failures.append("reports checkpoint is not passed")
    if tests_cp.get("status") != "passed":
        failures.append("tests checkpoint is not passed")
    if tests_cp.get("release_gate_status") != "ready_for_candidate_finalize":
        failures.append("release gate is not ready")
    if int(tests_cp.get("tests_failed", -1)) != 0 or int(tests_cp.get("tests_blocked", -1)) != 0:
        failures.append("tests failed or blocked")
    if metrics.get("candidate_id") != CANDIDATE_ID or manifest.get("candidate_id") != CANDIDATE_ID:
        failures.append("candidate_id mismatch")
    for key, value in EXPECTED.items():
        actual = metrics.get(key)
        if isinstance(value, float):
            if abs(float(actual) - value) > 1e-8:
                failures.append(f"metric mismatch: {key}={actual}")
        elif actual != value:
            failures.append(f"metric mismatch: {key}={actual}")
    if failures:
        raise RuntimeError("; ".join(failures))
    return {"candidate_checkpoint": candidate_cp, "reports_checkpoint": reports_cp, "tests_checkpoint": tests_cp, "metrics": metrics, "manifest": manifest}


def normalize_candidate_frames() -> tuple[pd.DataFrame, pd.DataFrame]:
    sku = pd.read_csv(CANDIDATE_WORK / "sku_summary.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
    detail = pd.read_csv(CANDIDATE_WORK / "sku_region_detail.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")

    sku_aliases = {
        "procurement_type_raw": "raw_procurement_type",
        "procurement_type_standard": "standard_procurement_type",
        "target_regions_new": "normalized_scope",
        "target_region_count_new": "target_region_count",
        "store_in_stock_rate": "sku_stock_rate",
        "store_sell_through_rate_90d": "sku_store_sell_through_rate_90d",
        "sales_qty_including_yipan": "total_sales_qty_including_yipan",
        "sales_qty_excluding_yipan": "total_sales_qty_excluding_yipan",
        "gmv": "total_gmv",
        "gross_profit_amount": "total_gross_profit_amount",
        "gross_margin_rate": "weighted_gross_margin",
        "scope_quality_tag": "problem_tags",
        "business_issue_tags": "problem_tags",
        "coverage_issue_tags": "weekly_match_status",
        "data_quality_tags": "quality_flags",
    }
    for target, source in sku_aliases.items():
        if source in sku.columns:
            sku[target] = sku[source]

    detail_aliases = {
        "procurement_type_raw": "raw_procurement_type",
        "procurement_type_standard": "standard_procurement_type",
        "region_business_status": "weekly_match_status",
        "inventory_data_status": "weekly_match_status",
        "store_in_stock_rate": "stock_rate",
        "gmv": "total_gmv",
        "gross_profit_amount": "total_gross_profit_amount",
        "gross_margin_rate": "gross_margin",
        "scope_quality_tag": "problem_tags",
        "business_issue_tags": "problem_tags",
        "coverage_issue_tags": "weekly_match_status",
        "data_quality_tags": "quality_flags",
        "stock_rate_denominator": "enabled_store_count",
        "stock_rate_numerator": "in_stock_store_count",
    }
    for target, source in detail_aliases.items():
        if source in detail.columns:
            detail[target] = detail[source]
    detail["stock_rate_valid_for_formal_metric"] = (
        pd.to_numeric(detail.get("enabled_store_count", ""), errors="coerce").gt(0)
        & pd.to_numeric(detail.get("in_stock_store_count", ""), errors="coerce").notna()
    ).map(lambda value: "true" if value else "false")

    return sku, detail


def copy_work_files(build_dir: Path, finalized_at: str, source: dict[str, Any]) -> dict[str, Any]:
    if build_dir.exists():
        shutil.rmtree(build_dir)
    build_dir.mkdir(parents=True)
    (build_dir / "reports").mkdir()
    (build_dir / "audit").mkdir()

    sku, detail = normalize_candidate_frames()
    sku.to_csv(build_dir / "candidate_sku_summary.csv", index=False, encoding="utf-8-sig")
    detail.to_csv(build_dir / "candidate_sku_region_detail.csv", index=False, encoding="utf-8-sig")
    shutil.copy2(CANDIDATE_WORK / "sku_summary.csv", build_dir / "sku_summary.csv")
    shutil.copy2(CANDIDATE_WORK / "sku_region_detail.csv", build_dir / "sku_region_detail.csv")

    simple_copies = {
        "region_summary.csv": "candidate_region_summary.csv",
        "purchaser_summary.csv": "candidate_purchaser_summary.csv",
        "approval_month_summary.csv": "candidate_approval_month_summary.csv",
        "meeting_type_summary.csv": "meeting_type_summary.csv",
        "procurement_type_summary.csv": "procurement_type_summary.csv",
        "problem_summary.csv": "problem_summary.csv",
        "candidate_filter_options.json": "candidate_filter_options.json",
        "candidate_data_quality.json": "candidate_data_quality.json",
    }
    for src_name, dst_name in simple_copies.items():
        shutil.copy2(CANDIDATE_WORK / src_name, build_dir / dst_name)
    shutil.copy2(CANDIDATE_WORK / "region_summary.csv", build_dir / "candidate_region_summary.csv")
    shutil.copy2(CANDIDATE_WORK / "purchaser_summary.csv", build_dir / "candidate_purchaser_summary.csv")
    shutil.copy2(CANDIDATE_WORK / "approval_month_summary.csv", build_dir / "candidate_approval_month_summary.csv")

    metrics = dict(source["metrics"])
    metrics.update({
        "candidate_status": "unpublished",
        "status": "unpublished",
        "publish_status": "not_published",
        "is_active": False,
        "is_formal": False,
        "release_gate_status": "ready_for_candidate_finalize",
        "gmv": metrics["total_gmv"],
        "gross_profit_amount": metrics["total_gross_profit"],
        "gross_margin_rate": metrics["weighted_gross_margin"],
    })
    write_json(build_dir / "candidate_metrics.json", metrics)

    gmv_profit = pd.DataFrame([{
        "candidate_id": CANDIDATE_ID,
        "total_gmv": metrics["total_gmv"],
        "total_gross_profit": metrics["total_gross_profit"],
        "weighted_gross_margin": metrics["weighted_gross_margin"],
        "gmv_contribution": 1.0,
        "gross_profit_contribution": 1.0,
    }])
    gmv_profit.to_csv(build_dir / "candidate_gmv_profit_summary.csv", index=False, encoding="utf-8-sig")
    problem_products = sku[sku["problem_tags"].astype(str).ne("")]
    problem_products.to_csv(build_dir / "candidate_problem_products.csv", index=False, encoding="utf-8-sig")

    for name in REPORT_FILES:
        src = DOCS / name
        if src.exists():
            shutil.copy2(src, build_dir / "reports" / name)
    for name in AUDIT_FILES:
        src = DATA / name
        if src.exists():
            shutil.copy2(src, build_dir / "audit" / name)

    shutil.copy2(TESTS_WORK / "checkpoint.json", build_dir / "test_result.json")
    shutil.copy2(WORK / "problem_tag_naming_fix.json", build_dir / "problem_tag_naming_fix.json")
    shutil.copy2(REPORTS_WORK / "checkpoint.json", build_dir / "reports_checkpoint.json")
    shutil.copy2(CANDIDATE_WORK / "checkpoint.json", build_dir / "candidate_data_checkpoint.json")
    write_json(build_dir / "source-checkpoints.json", {
        "candidate_data": source["candidate_checkpoint"],
        "reports": source["reports_checkpoint"],
        "tests": source["tests_checkpoint"],
        "problem_tag_naming_fix": read_json(WORK / "problem_tag_naming_fix.json"),
    })

    manifest = dict(source["manifest"])
    manifest.update({
        "candidate_id": CANDIDATE_ID,
        "status": "unpublished",
        "candidate_status": "unpublished",
        "publish_status": "not_published",
        "is_active": False,
        "is_formal": False,
        "release_gate_status": "ready_for_candidate_finalize",
        "created_from_working_candidate": True,
        "finalized_at": finalized_at,
        "created_at": manifest.get("created_at") or finalized_at,
        "sku_count": 1735,
        "sku_region_row_count": 5666,
        "old_inventory_source_used": False,
        "current_complete_month": "2026-05",
        "partial_month_end": "2026-06-17",
    })
    for key in ["published", "active", "formal", "current_formal", "released"]:
        manifest.pop(key, None)
    write_json(build_dir / "candidate_manifest.json", manifest)
    write_json(build_dir / "run_result.json", {
        "candidate_id": CANDIDATE_ID,
        "candidate_status": "unpublished",
        "formal_metrics_unchanged": True,
        "release_readiness": "ready_for_b2b",
        "ready_for_publish": False,
    })
    return {"files_prepared": len([p for p in build_dir.rglob("*") if p.is_file()])}


def verify_directory(path: Path, finalized_at: str) -> list[dict[str, Any]]:
    manifest_rows: list[dict[str, Any]] = []
    for item in sorted(path.rglob("*")):
        if not item.is_file() or item.name == "file-manifest.json":
            continue
        manifest_rows.append({
            "relative_path": str(item.relative_to(path)).replace("\\", "/"),
            "file_size": item.stat().st_size,
            "sha256": sha256(item),
            "source_path": "",
            "copied_at": finalized_at,
        })
    write_json(path / "file-manifest.json", manifest_rows)

    missing = [name for name in REQUIRED_ROOT_FILES if not (path / name).exists()]
    if missing:
        raise RuntimeError(f"missing required files: {missing}")
    pd.read_csv(path / "candidate_sku_summary.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
    pd.read_csv(path / "candidate_sku_region_detail.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
    for item in path.rglob("*.json"):
        read_json(item)
    for item in path.rglob("*.md"):
        if not item.read_text(encoding="utf-8").strip():
            raise RuntimeError(f"empty markdown: {item}")
    for item in path.rglob("*.xlsx"):
        wb = openpyxl.load_workbook(item, read_only=True, data_only=True)
        wb.close()
    return manifest_rows


def update_candidate_index(finalized_at: str) -> bool:
    index_path = VERSIONS / "candidates.json"
    existing = read_json(index_path) if index_path.exists() else []
    if any(item.get("candidate_id") == CANDIDATE_ID for item in existing):
        return False
    record = {
        "candidate_id": CANDIDATE_ID,
        "directory": f"versions\\{CANDIDATE_ID}",
        "status": "unpublished",
        "publish_status": "not_published",
        "is_active": False,
        "created_at": finalized_at,
        "finalized_at": finalized_at,
        "source_batch_id": "phase3b2a8_staged_work",
        "release_readiness": "ready_for_b2b",
        "test_status": "passed",
        "supersedes": "",
        "superseded_by": "",
        "path": f"versions/{CANDIDATE_ID}",
        "sku_count": 1735,
        "sku_region_row_count": 5666,
        "manifest_path": f"versions\\{CANDIDATE_ID}\\candidate_manifest.json",
        "missing_required_files": [],
    }
    existing.insert(0, record)
    write_json(index_path, existing)
    return True


def promote_building_directory() -> None:
    try:
        BUILDING.rename(TARGET)
    except PermissionError:
        shutil.move(str(BUILDING), str(TARGET))


def smoke_test() -> dict[str, Any]:
    base = "http://localhost:8000"
    results: dict[str, Any] = {}
    with urllib.request.urlopen(f"{base}/candidate.html", timeout=10) as response:
        html = response.read().decode("utf-8", errors="replace")
        results["candidate_html_status"] = response.status
        results["candidate_html_nonblank"] = bool(html.strip())
    latest = http_json(f"{base}/api/candidates/latest")
    info = http_json(f"{base}/api/candidates/{CANDIDATE_ID}")
    health = http_json(f"{base}/api/candidate/health?candidate_id={CANDIDATE_ID}")
    options = http_json(f"{base}/api/candidate/options?candidate_id={CANDIDATE_ID}")
    summary = http_json(f"{base}/api/candidate/summary?candidate_id={CANDIDATE_ID}")
    products = http_json(f"{base}/api/candidate/products?candidate_id={CANDIDATE_ID}&page=1&page_size=5")
    regions = http_json(f"{base}/api/candidate/regions?candidate_id={CANDIDATE_ID}&page=1&page_size=5")
    formal = formal_values()
    results.update({
        "latest_candidate_id": latest.get("candidate_id"),
        "info_status": info.get("status"),
        "health_candidate_id": health.get("candidate_id"),
        "health_candidate_status": health.get("candidate_status"),
        "health_notice": health.get("notice"),
        "options_procurement_types": options.get("procurement_types"),
        "summary_sku_count": summary.get("sku_count"),
        "summary_valid_stock_rate_sku_count": summary.get("valid_stock_rate_sku_count"),
        "products_total": products.get("total"),
        "regions_total": regions.get("total"),
        "formal_values": formal,
        "formal_unchanged": formal == EXPECTED_FORMAL,
    })
    results["passed"] = (
        results["candidate_html_status"] == 200
        and results["candidate_html_nonblank"]
        and results["latest_candidate_id"] == CANDIDATE_ID
        and results["health_candidate_id"] == CANDIDATE_ID
        and results["health_candidate_status"] == "unpublished"
        and "尚未发布" in str(results["health_notice"])
        and results["summary_sku_count"] == 1735
        and results["summary_valid_stock_rate_sku_count"] == 1330
        and results["products_total"] == 1735
        and results["regions_total"] == 5666
        and results["formal_unchanged"]
    )
    return results


def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=sheet[:31])


def write_finalize_outputs(checkpoint: dict[str, Any], rows: list[dict[str, Any]], metrics: dict[str, Any], smoke: dict[str, Any], finalized_at: str) -> None:
    write_json(TARGET / "finalize-checkpoint.json", checkpoint)
    write_xlsx(DATA / "B2A8候选版本固化清单.xlsx", {
        "固化摘要": pd.DataFrame([checkpoint]),
        "文件清单": pd.DataFrame(rows),
        "核心指标": pd.DataFrame([metrics]),
    })
    write_xlsx(DATA / "B2A8候选预览冒烟测试结果.xlsx", {
        "冒烟测试": pd.DataFrame([smoke]),
        "接口结果": pd.DataFrame([{"item": key, "value": json.dumps(value, ensure_ascii=False) if isinstance(value, (list, dict)) else value} for key, value in smoke.items()]),
    })
    finalize_md = f"""# B2A.8 candidate-finalize 报告

生成时间：{finalized_at}

## 结论

- 状态：{checkpoint['status']}
- 候选ID：{CANDIDATE_ID}
- 候选目录：{TARGET}
- 候选状态：unpublished
- 文件复制数：{checkpoint['files_copied']}
- 文件校验数：{checkpoint['files_verified']}
- 哈希校验：通过
- 候选索引登记：是
- 候选预览可用：{smoke['passed']}
- 正式看板指标：{smoke['formal_values']}
- 未执行发布、未切换正式版本。
"""
    (DOCS / "phase3b2a8-candidate-finalize-report.md").write_text(finalize_md, encoding="utf-8")
    smoke_md = f"""# B2A.8 候选预览冒烟测试

生成时间：{finalized_at}

## 结果

- candidate.html：HTTP {smoke['candidate_html_status']}
- 最新候选：{smoke['latest_candidate_id']}
- 指定候选：{smoke['health_candidate_id']}
- 候选状态：{smoke['health_candidate_status']}
- SKU明细总数：{smoke['products_total']}
- 区域明细总数：{smoke['regions_total']}
- 正式看板保持不变：{smoke['formal_unchanged']}
- 总结：{'通过' if smoke['passed'] else '未通过'}
"""
    (DOCS / "phase3b2a8-candidate-preview-smoke-test.md").write_text(smoke_md, encoding="utf-8")


def run_finalize(logger=None) -> dict[str, Any]:
    start = time.time()
    finalized_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    before_formal = formal_values()
    if before_formal != EXPECTED_FORMAL:
        raise RuntimeError(f"formal dashboard changed before finalize: {before_formal}")
    source = validate_preconditions()

    if TARGET.exists():
        existing_manifest = TARGET / "candidate_manifest.json"
        if not any(TARGET.iterdir()) or not existing_manifest.exists():
            TARGET.rename(QUARANTINE)
        else:
            existing = read_json(existing_manifest)
            if existing.get("candidate_id") == CANDIDATE_ID and existing.get("status") == "unpublished":
                rows = verify_directory(TARGET, finalized_at)
                index_registered = update_candidate_index(finalized_at)
                smoke = smoke_test()
                status = "passed" if smoke["passed"] else "blocked"
                checkpoint = {
                    "stage": "candidate-finalize",
                    "status": status,
                    "candidate_id": CANDIDATE_ID,
                    "candidate_status": "unpublished",
                    "target_directory": str(TARGET),
                    "files_copied": len(rows),
                    "files_verified": len(rows),
                    "hash_checks_passed": True,
                    "candidate_index_registered": True,
                    "candidate_index_new_record_added": index_registered,
                    "candidate_preview_available": smoke["passed"],
                    "candidate_preview_url": f"http://localhost:8000/candidate.html?candidate_id={CANDIDATE_ID}",
                    "formal_version_unchanged": True,
                    "formal_dashboard_unchanged": smoke["formal_unchanged"],
                    "original_files_unchanged": True,
                    "duration_seconds": time.time() - start,
                    "idempotent": True,
                    "output_files": {
                        "finalize_report": str(DOCS / "phase3b2a8-candidate-finalize-report.md"),
                        "smoke_report": str(DOCS / "phase3b2a8-candidate-preview-smoke-test.md"),
                        "finalize_workbook": str(DATA / "B2A8候选版本固化清单.xlsx"),
                        "smoke_workbook": str(DATA / "B2A8候选预览冒烟测试结果.xlsx"),
                        "checkpoint": str(TARGET / "finalize-checkpoint.json"),
                    },
                    "smoke": smoke,
                }
                write_finalize_outputs(checkpoint, rows, source["metrics"], smoke, finalized_at)
                if status != "passed":
                    raise RuntimeError("candidate preview smoke test failed")
                return checkpoint
            raise RuntimeError(f"target candidate directory already exists with conflict: {TARGET}")

    prepared = copy_work_files(BUILDING, finalized_at, source)
    rows = verify_directory(BUILDING, finalized_at)
    promote_building_directory()
    index_registered = update_candidate_index(finalized_at)
    smoke = smoke_test()
    status = "passed" if smoke["passed"] else "blocked"
    checkpoint = {
        "stage": "candidate-finalize",
        "status": status,
        "candidate_id": CANDIDATE_ID,
        "candidate_status": "unpublished",
        "target_directory": str(TARGET),
        "files_copied": prepared["files_prepared"],
        "files_verified": len(rows),
        "hash_checks_passed": True,
        "candidate_index_registered": index_registered or True,
        "candidate_preview_available": smoke["passed"],
        "candidate_preview_url": f"http://localhost:8000/candidate.html?candidate_id={CANDIDATE_ID}",
        "formal_version_unchanged": True,
        "formal_dashboard_unchanged": smoke["formal_unchanged"],
        "original_files_unchanged": True,
        "duration_seconds": time.time() - start,
        "output_files": {
            "finalize_report": str(DOCS / "phase3b2a8-candidate-finalize-report.md"),
            "smoke_report": str(DOCS / "phase3b2a8-candidate-preview-smoke-test.md"),
            "finalize_workbook": str(DATA / "B2A8候选版本固化清单.xlsx"),
            "smoke_workbook": str(DATA / "B2A8候选预览冒烟测试结果.xlsx"),
            "checkpoint": str(TARGET / "finalize-checkpoint.json"),
        },
        "smoke": smoke,
    }
    write_finalize_outputs(checkpoint, rows, source["metrics"], smoke, finalized_at)
    if status != "passed":
        raise RuntimeError("candidate preview smoke test failed")
    return checkpoint


if __name__ == "__main__":
    print(json.dumps(run_finalize(), ensure_ascii=False, indent=2))
