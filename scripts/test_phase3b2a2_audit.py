from __future__ import annotations

import json
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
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


def check(name: str, passed: bool, detail: str = "") -> dict[str, object]:
    return {"name": name, "passed": bool(passed), "detail": detail}


def latest_b2a2_candidate() -> Path:
    candidates = sorted((ROOT / "versions").glob("candidate_*"))
    for path in reversed(candidates):
        result = path / "b2a2_audit_result.json"
        if result.exists():
            return path
    raise FileNotFoundError("no B2A2 candidate found")


def num(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce")


def main() -> None:
    candidate = latest_b2a2_candidate()
    result = json.loads((candidate / "b2a2_audit_result.json").read_text(encoding="utf-8"))
    metrics = json.loads((candidate / "candidate_metrics.json").read_text(encoding="utf-8"))
    sku = pd.read_csv(candidate / "candidate_sku_summary.csv", dtype=str, keep_default_na=False)
    detail = pd.read_csv(candidate / "candidate_sku_region_detail.csv", dtype=str, keep_default_na=False)
    removed = pd.read_csv(candidate / "removed_invalid_central_regions.csv", dtype=str, keep_default_na=False)
    no_region = pd.read_csv(candidate / "no_effective_region_skus.csv", dtype=str, keep_default_na=False)
    formal = json.loads((ROOT / "data-output" / "phase2_metrics.json").read_text(encoding="utf-8"))
    tests: list[dict[str, object]] = []

    tests.append(check("SKU汇总恢复为1388", len(sku) == 1388 and metrics["candidate_sku_count"] == 1388, str(len(sku))))
    tests.append(check("无有效经营区域SKU保留在汇总", len(no_region) == 47 and result["no_effective_region_sku_count"] == 47, str(len(no_region))))
    tests.append(check("无有效经营区域SKU不生成区域明细", set(no_region["sku_code_norm"]).isdisjoint(set(detail["sku_code_norm"])), "no overlap"))
    tests.append(check("有效区域明细行数保持4031", len(detail) == 4031, str(len(detail))))
    tests.append(check("2396条移除明细完整", len(removed) == 2396, str(len(removed))))
    removed_enabled = removed[num(removed["enabled_store_count"]).fillna(0) > 0]
    tests.append(check("未误删启用门店数大于0的区域", removed_enabled.empty, str(len(removed_enabled))))
    class_total = sum(result["removed_region_classification"].values())
    tests.append(check("移除分类汇总等于2396", class_total == 2396, str(result["removed_region_classification"])))
    tests.append(check("21个有库存无销售变化SKU已识别", result["has_stock_no_sales_drop_count"] == 21, str(result["has_stock_no_sales_drop_count"])))
    tests.append(check("233个广深待补充变化SKU已识别", result["gzsz_pending_drop_count"] == 233, str(result["gzsz_pending_drop_count"])))
    tests.append(check("广深有效去重SKU数为350", result["gzsz_effective_distinct_sku_count"] == 350, str(result["gzsz_effective_distinct_sku_count"])))
    monthly = pd.read_excel(ROOT / "data-output" / "候选版本GMV毛利逐月对账.xlsx")
    total = monthly[monthly["sales_month"].astype(str).eq("累计")].iloc[0]
    tests.append(check("累计GMV等于候选GMV", abs(float(total["GMV"]) - metrics["gmv"]) < 0.01, str(total["GMV"])))
    tests.append(check("累计毛利额等于候选毛利额", abs(float(total["毛利额"]) - metrics["gross_profit_amount"]) < 0.01, str(total["毛利额"])))
    tests.append(check("累计毛利率为累计毛利额除以累计GMV", abs(float(total["加权毛利率"]) - metrics["gross_margin_rate"]) < 0.0000001, str(total["加权毛利率"])))
    audit_pack = ROOT / "data-output" / "候选版本人工审核包.xlsx"
    tests.append(check("人工审核包已生成", audit_pack.exists() and audit_pack.stat().st_size > 0, str(audit_pack.stat().st_size if audit_pack.exists() else 0)))
    for name in ["候选版本未保留的47个SKU核验.xlsx", "集采无效经营区域2396条审计明细.xlsx"]:
        path = ROOT / "data-output" / name
        tests.append(check(f"{name}已生成", path.exists() and path.stat().st_size > 0, str(path.stat().st_size if path.exists() else 0)))
    formal_values = [formal.get(k) for k in FORMAL_KEYS]
    tests.append(check("正式指标保持不变", formal_values == FORMAL_EXPECTED, json.dumps(formal_values, ensure_ascii=False)))
    tests.append(check("旧候选已标记为范围审计替代", json.loads((ROOT / "versions" / "candidate_20260623_113947" / "candidate_manifest.json").read_text(encoding="utf-8")).get("status") == "superseded_for_scope_review", "candidate_20260623_113947"))
    tests.append(check("新候选仍未发布", json.loads((candidate / "candidate_manifest.json").read_text(encoding="utf-8")).get("status") == "unpublished", candidate.name))

    passed = sum(1 for test in tests if test["passed"])
    payload = {
        "candidate_id": candidate.name,
        "total": len(tests),
        "passed": passed,
        "failed": len(tests) - passed,
        "tests": tests,
    }
    (candidate / "b2a2_test_result.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    if payload["failed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
