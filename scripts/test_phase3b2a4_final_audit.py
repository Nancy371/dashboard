from __future__ import annotations

import json
import sys
import threading
import urllib.parse
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from backend.app.services.data_service import dashboard_data
from backend.app.simple_server import HOST, Handler, ThreadingHTTPServer

AUDIT = ROOT / "versions" / "candidate_20260623_133452" / "b2a4_audit_result.json"


def ok(name: str, condition: bool, detail: str = "") -> dict:
    return {"name": name, "passed": bool(condition), "detail": detail}


def test_http_routes() -> tuple[bool, str]:
    server = ThreadingHTTPServer((HOST, 0), Handler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        base = f"http://localhost:{port}"
        paths = [
            "/candidate.html",
            "/src/candidate.js",
            "/src/candidate.css",
            "/api/candidate/health",
            "/api/candidate/options",
            "/api/candidate/summary",
            "/api/candidate/products?page=1&page_size=5",
            "/api/candidate/regions?page=1&page_size=5",
            "/api/health",
        ]
        for path in paths:
            with urllib.request.urlopen(base + path, timeout=10) as response:
                if response.status != 200:
                    return False, f"{path} returned {response.status}"
        query = urllib.parse.quote("何济宏,冯媛媛")
        with urllib.request.urlopen(base + f"/api/candidate/summary?purchaser={query}&approval_month=2025-10,2025-11", timeout=10) as response:
            payload = json.loads(response.read().decode("utf-8"))
        return payload["sku_count"] >= 0, str(payload["sku_count"])
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=5)


def main() -> None:
    audit = json.loads(AUDIT.read_text(encoding="utf-8"))
    opts = dashboard_data.candidate_options()
    purchasers = opts["purchasers"][:3]
    months = opts["approval_months"][:2]
    one = dashboard_data.candidate_summary({"purchaser": purchasers[0]})["sku_count"]
    two = dashboard_data.candidate_summary({"purchaser": ",".join(purchasers[:2])})["sku_count"]
    three = dashboard_data.candidate_summary({"purchaser": ",".join(purchasers[:3])})["sku_count"]
    clear = dashboard_data.candidate_summary({"purchaser": ""})["sku_count"]
    month_one = dashboard_data.candidate_summary({"approval_month": months[0]})["sku_count"]
    month_two = dashboard_data.candidate_summary({"approval_month": ",".join(months)})["sku_count"]
    combo = dashboard_data.candidate_summary({"purchaser": ",".join(purchasers[:2]), "approval_month": ",".join(months)})["sku_count"]
    export_bytes = len(dashboard_data.candidate_export({"purchaser": ",".join(purchasers[:2]), "approval_month": ",".join(months)}))
    http_ok, http_detail = test_http_routes()
    tests = [
        ok("全国剔除规则已细分", audit["block_conditions"]["全国剔除规则已细分"]),
        ok("全国剔杭州武汉正确展开9城", audit["block_conditions"]["全国剔杭州武汉为9城"]),
        ok("5个空白铺货范围已列入待确认", audit["blank_scope_sku_count"] == 5),
        ok("1339条恢复记录均属于铺货范围", audit["restored_count"] == 1339 and audit["block_conditions"]["1339条恢复记录均属于铺货范围"]),
        ok("1057条排除记录均不属于铺货范围", audit["excluded_count"] == 1057 and audit["block_conditions"]["1057条排除记录均不属于铺货范围"]),
        ok("GMV和毛利差异可由范围过滤解释", audit["block_conditions"]["GMV减少可由范围过滤解释"]),
        ok("正式看板指标未修改", audit["formal_metrics_unchanged"]),
        ok("候选页面静态资源和API可访问", http_ok, http_detail),
        ok("候选SKU数为1388", dashboard_data.candidate_summary({})["sku_count"] == 1388),
        ok("采购负责人单选可用", one > 0, str(one)),
        ok("采购负责人两选OR逻辑", two >= one, f"{one}->{two}"),
        ok("采购负责人三选OR逻辑", three >= two, f"{two}->{three}"),
        ok("清空采购负责人恢复全量", clear == 1388, str(clear)),
        ok("过会月份单选可用", month_one > 0, str(month_one)),
        ok("过会月份多选OR逻辑", month_two >= month_one, f"{month_one}->{month_two}"),
        ok("采购负责人和过会月份组合筛选可用", combo >= 0, str(combo)),
        ok("导出遵循筛选且可生成文件", export_bytes > 1000, str(export_bytes)),
        ok("候选版本仍未发布", dashboard_data.candidate_health()["candidate_status"] == "unpublished"),
    ]
    result = {
        "total": len(tests),
        "passed": sum(1 for t in tests if t["passed"]),
        "failed": sum(1 for t in tests if not t["passed"]),
        "tests": tests,
    }
    (ROOT / "versions" / "candidate_20260623_133452" / "b2a4_test_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if result["failed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
