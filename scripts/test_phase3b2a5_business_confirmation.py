from __future__ import annotations

import hashlib
import json
import sys
import threading
import urllib.parse
import urllib.request
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from backend.app.services.data_service import dashboard_data
from backend.app.simple_server import HOST, Handler, ThreadingHTTPServer
from scripts.phase3b2a3_scope_mapping import parse_scope

CANDIDATE_ID = "candidate_20260623_150948"
PREVIOUS_ID = "candidate_20260623_133452"
REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
FORMAL_EXPECTED = [1388, 1074, 171, 57, 228, 328, 583]
FORMAL_KEYS = [
    "sku_count",
    "valid_stock_rate_sku_count",
    "zero_stock_rate_sku_count",
    "positive_low_stock_rate_sku_count",
    "low_stock_rate_total_sku_count",
    "has_stock_no_recent_sales_sku_count",
    "gz_sz_inventory_pending_sku_count",
]


def read_csv(path: Path) -> pd.DataFrame:
    return pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def ok(name: str, condition: bool, detail: str = "") -> dict:
    return {"name": name, "passed": bool(condition), "detail": detail}


def http_check() -> tuple[bool, str]:
    server = ThreadingHTTPServer((HOST, 0), Handler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        base = f"http://localhost:{port}"
        for path in [
            "/candidate.html",
            "/src/candidate.js",
            "/api/candidate/health",
            "/api/candidate/summary",
            "/api/candidate/products?page=1&page_size=5",
            "/api/candidate/regions?page=1&page_size=5",
            "/api/health",
        ]:
            with urllib.request.urlopen(base + path, timeout=10) as response:
                if response.status != 200:
                    return False, f"{path}={response.status}"
        sku = urllib.parse.quote("100149247461")
        with urllib.request.urlopen(base + f"/api/candidate/products?keyword={sku}", timeout=10) as response:
            payload = json.loads(response.read().decode("utf-8"))
        return payload["total"] >= 1, str(payload["total"])
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=5)


def main() -> None:
    candidate_dir = ROOT / "versions" / CANDIDATE_ID
    result = json.loads((candidate_dir / "b2a5_result.json").read_text(encoding="utf-8"))
    overrides = json.loads((ROOT / "data-staging" / "batch_20260622_194831" / "business_scope_overrides.json").read_text(encoding="utf-8"))
    sku = read_csv(candidate_dir / "candidate_sku_summary.csv")
    detail = read_csv(candidate_dir / "candidate_sku_region_detail.csv")
    previous_manifest = json.loads((ROOT / "versions" / PREVIOUS_ID / "candidate_manifest.json").read_text(encoding="utf-8"))
    blank_skus = {str(item["sku_code"]) for item in overrides}
    five_sku = sku[sku["sku_code"].isin(blank_skus)]
    five_detail = detail[detail["sku_code"].isin(blank_skus)]
    region_counts = five_detail.groupby("sku_code")["region_standard"].nunique().to_dict()
    duplicate_count = int(detail.duplicated(["sku_code_norm", "region_standard"]).sum())
    formal_metrics = json.loads((ROOT / "data-output" / "phase2_metrics.json").read_text(encoding="utf-8"))
    http_ok, http_detail = http_check()
    export_bytes = len(dashboard_data.candidate_export({"keyword": next(iter(blank_skus))}))
    fields = " ".join(list(sku.columns) + list(detail.columns))
    root_hash_now = sha256(ROOT / "新品基础数据.xlsx")
    staging_hash_now = sha256(ROOT / "data-staging" / "batch_20260622_194831" / "files" / "new_product__新品基础数据.xlsx")
    tests = [
        ok("5个指定记录业务确认状态正确", len(overrides) == 5 and all(item["confirmed_by_business"] for item in overrides)),
        ok("原始铺货范围仍为空", (five_sku["raw_scope"].fillna("").eq("").all())),
        ok("业务确认铺货范围为全国", five_sku["business_confirmed_scope"].eq("全国").all()),
        ok("每个SKU展开11城", len(region_counts) == 5 and all(v == 11 for v in region_counts.values()), str(region_counts)),
        ok("5个SKU新增55条区域明细", result["added_region_detail_count"] == 55),
        ok("不生成湖南", "湖南" not in set(five_detail["region_standard"])),
        ok("不重复生成SKU×区域", duplicate_count == 0, str(duplicate_count)),
        ok("启用门店数为0区域仍保留", (five_detail["region_business_status"].eq("门店未启用")).any()),
        ok("启用门店数为0时现货率为空", five_detail[five_detail["region_business_status"].eq("门店未启用")]["store_in_stock_rate"].fillna("").eq("").all()),
        ok("库存未匹配区域仍保留", (five_detail["region_business_status"].eq("库存数据未匹配")).any()),
        ok("广州深圳区域保留", {"广州", "深圳"}.issubset(set(five_detail["region_standard"]))),
        ok("广深不计算现货率", five_detail[five_detail["region_standard"].isin(["广州", "深圳"])]["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("false").all()),
        ok("原始Excel哈希不变", result["hashes_before"]["root_new_product"] == root_hash_now),
        ok("暂存Excel哈希不变", result["hashes_before"]["staging_new_product"] == staging_hash_now),
        ok("正式看板未被覆盖", [formal_metrics.get(k) for k in FORMAL_KEYS] == FORMAL_EXPECTED),
        ok("原铺货范围规则不受影响", len(parse_scope("全国")["target_regions"]) == 11 and len(parse_scope("全国(剔杭州、武汉)")["target_regions"]) == 9),
        ok("GMV和毛利口径不变", abs(result["candidate_metrics"]["gross_margin_rate"] - result["candidate_metrics"]["gross_profit_amount"] / result["candidate_metrics"]["gmv"]) < 1e-10),
        ok("页面和导出不出现动销率字段", "动销率" not in fields),
        ok("新候选状态为unpublished", dashboard_data.candidate_health()["candidate_status"] == "unpublished"),
        ok("旧候选保留且正确标记", previous_manifest["status"] == "superseded_for_blank_scope_business_confirmation"),
        ok("候选页面和API可访问", http_ok, http_detail),
        ok("候选导出正常", export_bytes > 1000, str(export_bytes)),
        ok("候选SKU总数保持1388", result["candidate_metrics"]["candidate_sku_count"] == 1388),
        ok("release_readiness为ready_for_b2b", result["release_readiness"] == "ready_for_b2b"),
    ]
    output = {
        "candidate_id": CANDIDATE_ID,
        "total": len(tests),
        "passed": sum(1 for test in tests if test["passed"]),
        "failed": sum(1 for test in tests if not test["passed"]),
        "tests": tests,
    }
    (candidate_dir / "b2a5_test_result.json").write_text(json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(output, ensure_ascii=False, indent=2))
    if output["failed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
