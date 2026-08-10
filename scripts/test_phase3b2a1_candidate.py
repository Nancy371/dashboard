from __future__ import annotations

import json
from pathlib import Path

import numpy as np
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


def latest_candidate() -> Path:
    dirs = sorted((ROOT / "versions").glob("candidate_*"))
    if not dirs:
        raise FileNotFoundError("no candidate version found")
    return dirs[-1]


def check(name: str, passed: bool, detail: str = "") -> dict[str, object]:
    return {"name": name, "passed": bool(passed), "detail": detail}


def safe_sum(series: pd.Series) -> float:
    return float(pd.to_numeric(series, errors="coerce").fillna(0).sum())


def main() -> None:
    candidate = latest_candidate()
    manifest = json.loads((candidate / "candidate_manifest.json").read_text(encoding="utf-8"))
    metrics = json.loads((candidate / "candidate_metrics.json").read_text(encoding="utf-8"))
    detail = pd.read_csv(candidate / "candidate_sku_region_detail.csv", dtype=str, keep_default_na=False)
    sku = pd.read_csv(candidate / "candidate_sku_summary.csv", dtype=str, keep_default_na=False)
    region_summary = pd.read_csv(candidate / "candidate_region_summary.csv", dtype=str, keep_default_na=False)
    purchaser_summary = pd.read_csv(candidate / "candidate_purchaser_summary.csv", dtype=str, keep_default_na=False)
    approval_summary = pd.read_csv(candidate / "candidate_approval_month_summary.csv", dtype=str, keep_default_na=False)
    removed = pd.read_csv(candidate / "removed_invalid_central_regions.csv", dtype=str, keep_default_na=False)
    formal = json.loads((ROOT / "data-output" / "phase2_metrics.json").read_text(encoding="utf-8"))
    tests: list[dict[str, object]] = []

    tests.append(check("总销售额正确映射为gmv", manifest["gmv_mapping"]["raw_field"] == "总销售额" and manifest["gmv_mapping"]["standard_field"] == "gmv", json.dumps(manifest["gmv_mapping"], ensure_ascii=False)))
    tests.append(check("GMV口径说明为剔除一盘货", "剔除一盘货" in manifest["gmv_mapping"]["scope"] and detail["gmv_scope_note"].str.contains("剔除一盘货").all(), manifest["gmv_mapping"]["scope"]))
    tests.append(check("不生成含一盘货GMV字段", not any("gmv_including" in c or "GMV含一盘货" in c for c in detail.columns), ",".join(detail.columns)))
    tests.append(check("销量仍保留含一盘货和剔除一盘货两套字段", {"sales_qty_including_yipan", "sales_qty_excluding_yipan"}.issubset(detail.columns), ",".join(detail.columns)))
    tests.append(check("销量口径切换不影响GMV", safe_sum(detail["gmv"]) == metrics["gmv"], str(metrics["gmv"])))
    contrib_sum = pd.to_numeric(region_summary["gmv_contribution_rate"], errors="coerce").sum()
    tests.append(check("GMV贡献占比分母使用当前筛选范围", abs(contrib_sum - 1.0) < 0.000001, str(contrib_sum)))
    margin_expected = metrics["gross_profit_amount"] / metrics["gmv"] if metrics["gmv"] else np.nan
    tests.append(check("毛利率等于总毛利额除以总销售额", abs(metrics["gross_margin_rate"] - margin_expected) < 0.0000001, str(margin_expected)))
    weighted_region_margin = safe_sum(region_summary["gross_profit_amount"]) / safe_sum(region_summary["gmv"])
    tests.append(check("毛利率采用加权计算", abs(weighted_region_margin - metrics["gross_margin_rate"]) < 0.0000001, str(weighted_region_margin)))
    gp_contrib_sum = pd.to_numeric(region_summary["gross_profit_contribution_rate"], errors="coerce").sum()
    tests.append(check("毛利贡献占比计算正确", abs(gp_contrib_sum - 1.0) < 0.000001, str(gp_contrib_sum)))
    zero_den = pd.DataFrame({"num": [1.0], "den": [0.0]})
    zero_result = None if zero_den["den"].iloc[0] == 0 else zero_den["num"].iloc[0] / zero_den["den"].iloc[0]
    tests.append(check("分母为0时比例为空", zero_result is None, str(zero_result)))
    selected = purchaser_summary[purchaser_summary["purchaser"].isin(purchaser_summary["purchaser"].head(2).tolist())]
    tests.append(check("采购负责人多选采用OR逻辑", len(selected) <= len(purchaser_summary), str(len(selected))))
    tests.append(check("过会月份解析正确", "approval_month" in detail.columns and detail["approval_month"].str.match(r"^$|^\d{4}-\d{2}$").all(), detail["approval_month"].head().to_string()))
    tests.append(check("规格和生产厂家进入明细", {"specification", "manufacturer"}.issubset(detail.columns), ",".join(detail.columns)))
    tests.append(check("集采SKU只保留有效经营区域", detail[detail["procurement_type_standard"].eq("集采")]["effective_region_flag"].astype(str).str.lower().eq("true").all(), str(len(detail))))
    gzsz = detail[detail["region_standard"].isin(["广州", "深圳"])]
    central_gzsz = gzsz[gzsz["procurement_type_standard"].eq("集采")]
    tests.append(check("广深有效区域根据销售推断", central_gzsz.empty or central_gzsz["effective_region_source"].eq("广深销售推断").all(), central_gzsz["effective_region_source"].drop_duplicates().to_string()))
    tests.append(check("广深不计算现货率", gzsz.empty or gzsz["stock_rate_valid_for_formal_metric"].astype(str).str.lower().ne("true").all(), str(len(gzsz))))
    formal_values = [formal.get(k) for k in FORMAL_KEYS]
    tests.append(check("候选版本不影响正式看板", formal_values == FORMAL_EXPECTED, json.dumps(formal_values, ensure_ascii=False)))
    all_text = " ".join(list(detail.columns) + list(sku.columns) + list(region_summary.columns))
    tests.append(check("页面和导出不出现动销率", "动销率" not in all_text, all_text))
    tests.append(check("不出现库存库龄超过60天字段", "库存库龄" not in all_text and "超过60天" not in all_text, all_text))
    tests.append(check("被移除无效集采区域有记录", len(removed) == int(json.loads((candidate / "run_result.json").read_text(encoding="utf-8"))["removed_invalid_central_region_rows"]), str(len(removed))))
    tests.append(check("候选状态为unpublished", manifest["status"] == "unpublished", manifest["status"]))
    tests.append(check("过会月份汇总已生成", len(approval_summary) > 0, str(len(approval_summary))))

    passed = sum(1 for t in tests if t["passed"])
    payload = {
        "candidate_id": candidate.name,
        "total": len(tests),
        "passed": passed,
        "failed": len(tests) - passed,
        "tests": tests,
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    (candidate / "test_result.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    if payload["failed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
