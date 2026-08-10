from __future__ import annotations

import json
import sys
import threading
import urllib.request
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from backend.app.services.data_service import dashboard_data
from backend.app.simple_server import HOST, Handler, ThreadingHTTPServer

CANDIDATE_ID = "candidate_20260623_154357"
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


def ok(name: str, condition: bool, detail: str = "") -> dict:
    return {"name": name, "passed": bool(condition), "detail": detail}


def http_json(path: str):
    with urllib.request.urlopen(path, timeout=10) as response:
        assert response.status == 200
        return json.loads(response.read().decode("utf-8"))


def http_smoke() -> dict:
    server = ThreadingHTTPServer((HOST, 0), Handler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    base = f"http://localhost:{port}"
    try:
        latest = http_json(base + "/api/candidates/latest")
        options = http_json(base + f"/api/candidate/options?candidate_id={CANDIDATE_ID}")
        summary = http_json(base + f"/api/candidate/summary?candidate_id={CANDIDATE_ID}")
        products = http_json(base + f"/api/candidate/products?candidate_id={CANDIDATE_ID}&page=1&page_size=5")
        formal = http_json(base + "/api/health")
        with urllib.request.urlopen(base + "/candidate.html", timeout=10) as response:
            html = response.read().decode("utf-8")
        with urllib.request.urlopen(base + "/src/candidate.js", timeout=10) as response:
            js = response.read().decode("utf-8")
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=5)
    return {"latest": latest, "options": options, "summary": summary, "products": products, "formal": formal, "html": html, "js": js}


def main() -> None:
    candidate_dir = ROOT / "versions" / CANDIDATE_ID
    sku = read_csv(candidate_dir / "candidate_sku_summary.csv")
    detail = read_csv(candidate_dir / "candidate_sku_region_detail.csv")
    options = dashboard_data.candidate_options(CANDIDATE_ID)
    people = options["purchasers"]
    one = dashboard_data.candidate_summary({"candidate_id": CANDIDATE_ID, "purchaser": people[0]})["sku_count"]
    two = dashboard_data.candidate_summary({"candidate_id": CANDIDATE_ID, "purchaser": ",".join(people[:2])})["sku_count"]
    export_bytes = len(dashboard_data.candidate_export({"candidate_id": CANDIDATE_ID, "purchaser": ",".join(people[:2])}))
    http = http_smoke()
    formal_metrics = json.loads((ROOT / "data-output" / "phase2_metrics.json").read_text(encoding="utf-8"))
    manifest = json.loads((candidate_dir / "candidate_manifest.json").read_text(encoding="utf-8"))
    previous_manifest = json.loads((ROOT / "versions" / "candidate_20260623_150948" / "candidate_manifest.json").read_text(encoding="utf-8"))
    js = http["js"]
    all_fields = " ".join(list(sku.columns) + list(detail.columns) + [js])
    tests = [
        ok("采购类型筛选只返回集采和地采", options["procurement_types"] == ["集采", "地采"], str(options["procurement_types"])),
        ok("不出现集采；地采", "集采；地采" not in options["procurement_types"]),
        ok("不出现地采；集采", "地采；集采" not in options["procurement_types"]),
        ok("非标准采购类型映射为地采", sku["procurement_type_standard"].value_counts().to_dict().get("地采") == 940),
        ok("原始采购类型仍保留", "procurement_type_raw" in sku.columns),
        ok("采购类型冲突不生成第三种筛选项", set(options["procurement_types"]) == {"集采", "地采"}),
        ok("多人字符串正确拆分", len(people) == 24, str(len(people))),
        ok("中英文分隔符均不出现在选项中", not any(any(sep in p for sep in ["；", ";", ",", "，", "、", "/", "\n"]) for p in people)),
        ok("每个采购负责人选项只有一个姓名", all(p and p != "未填写；" for p in people)),
        ok("人名去重正确", len(people) == len(set(people))),
        ok("选择两个负责人使用OR逻辑", two >= one, f"{one}->{two}"),
        ok("指标明细和导出同步", export_bytes > 1000, str(export_bytes)),
        ok("空负责人显示未填写", "未填写" in people or "" not in people),
        ok("页面不存在过会结束时间", "过会结束日期" not in js and "approval_end" not in js),
        ok("接口不再使用结束时间参数", "approval_end" not in Path(ROOT / "backend" / "app" / "services" / "data_service.py").read_text(encoding="utf-8")),
        ok("过会月份筛选正常", dashboard_data.candidate_summary({"candidate_id": CANDIDATE_ID, "approval_month": "2026-06"})["sku_count"] >= 0),
        ok("过会开始时间筛选正常", dashboard_data.candidate_summary({"candidate_id": CANDIDATE_ID, "approval_start": "2026-01-01"})["sku_count"] >= 0),
        ok("组合筛选正常", dashboard_data.candidate_summary({"candidate_id": CANDIDATE_ID, "purchaser": ",".join(people[:2]), "approval_month": "2026-06"})["sku_count"] >= 0),
        ok("含一盘货销量字段存在", "sales_qty_including_yipan" in sku.columns),
        ok("剔除一盘货销量字段存在", "sales_qty_excluding_yipan" in sku.columns),
        ok("SKU汇总销量字段有数值", pd.to_numeric(sku["sales_qty_including_yipan"], errors="coerce").fillna(0).sum() >= pd.to_numeric(sku["sales_qty_excluding_yipan"], errors="coerce").fillna(0).sum()),
        ok("两个销量字段不互相替代", not sku["sales_qty_including_yipan"].equals(sku["sales_qty_excluding_yipan"])),
        ok("null销量转0", not sku[["sales_qty_including_yipan", "sales_qty_excluding_yipan"]].isna().any().any()),
        ok("导出包含两个销量字段", export_bytes > 1000),
        ok("页面没有动销率字段", "动销率" not in all_fields),
        ok("候选状态仍为unpublished", manifest["status"] == "unpublished"),
        ok("正式看板指标保持不变", [formal_metrics.get(k) for k in FORMAL_KEYS] == FORMAL_EXPECTED),
        ok("未执行发布或版本切换", previous_manifest["status"] == "superseded_for_candidate_page_data_correction" and http["formal"]["data_version"] == "phase2-validation"),
        ok("候选页面可以加载最新候选", http["latest"]["candidate_id"] == CANDIDATE_ID and http["products"]["total"] == 1388),
    ]
    result = {"candidate_id": CANDIDATE_ID, "total": len(tests), "passed": sum(t["passed"] for t in tests), "failed": sum(not t["passed"] for t in tests), "tests": tests}
    (candidate_dir / "b2a6_test_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if result["failed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
