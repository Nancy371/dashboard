from __future__ import annotations

import json
from pathlib import Path

import pandas as pd

from phase3b2a3_scope_mapping import FORMAL_EXPECTED, FORMAL_KEYS, parse_scope

ROOT = Path(__file__).resolve().parents[1]


def check(name: str, passed: bool, detail: str = "") -> dict[str, object]:
    return {"name": name, "passed": bool(passed), "detail": detail}


def latest_b2a3_candidate() -> Path:
    for path in reversed(sorted((ROOT / "versions").glob("candidate_*"))):
        if (path / "b2a3_result.json").exists():
            return path
    raise FileNotFoundError("no B2A3 candidate")


def norm(series: pd.Series) -> pd.Series:
    return series.astype(str).str.replace("'", "", regex=False).str.strip()


def main() -> None:
    candidate = latest_b2a3_candidate()
    result = json.loads((candidate / "b2a3_result.json").read_text(encoding="utf-8"))
    detail = pd.read_csv(candidate / "candidate_sku_region_detail.csv", dtype=str, keep_default_na=False)
    sku = pd.read_csv(candidate / "candidate_sku_summary.csv", dtype=str, keep_default_na=False)
    previous_removed = pd.read_excel(ROOT / "data-output" / "2396条区域记录按铺货范围重新判定.xlsx", sheet_name="重新判定明细")
    scope_47 = pd.read_excel(ROOT / "data-output" / "47个集采SKU铺货范围重算明细.xlsx", sheet_name="47个SKU重算明细")
    formal = json.loads((ROOT / "data-output" / "phase2_metrics.json").read_text(encoding="utf-8"))
    tests: list[dict[str, object]] = []

    tests.append(check("全国展开为11个区域", len(parse_scope("全国")["target_regions"]) == 11))
    tests.append(check("全国(除长丰)展开为10个区域", len(parse_scope("全国(除长丰)")["target_regions"]) == 10 and "长丰" not in parse_scope("全国(除长丰)")["target_regions"]))
    tests.append(check("全国(剔长丰)展开为10个区域", len(parse_scope("全国(剔长丰)")["target_regions"]) == 10 and "长丰" not in parse_scope("全国(剔长丰)")["target_regions"]))
    parsed_ex = parse_scope("全国(剔杭州、武汉)")["target_regions"]
    tests.append(check("全国(剔杭州、武汉)展开为9个区域", len(parsed_ex) == 9 and "杭州" not in parsed_ex and "湖北" not in parsed_ex, "、".join(parsed_ex)))
    tests.append(check("武汉映射为湖北", parse_scope("武汉")["target_regions"] == ["湖北"]))
    tests.append(check("广深展开为广州深圳", parse_scope("广深")["target_regions"] == ["广州", "深圳"]))
    tests.append(check("具体城市只生成具体城市", parse_scope("北京")["target_regions"] == ["北京"]))
    tests.append(check("多城市正确拆分并去重", parse_scope("南京/长丰、武汉、武汉")["target_regions"] == ["南京", "长丰", "湖北"]))
    tests.append(check("空白范围不默认全国", parse_scope("")["target_regions"] == [] and parse_scope("")["parse_status"] == "待人工确认"))
    tests.append(check("无法解析范围标记待确认", parse_scope("华东大区")["target_regions"] == [] and parse_scope("华东大区")["parse_status"] == "待人工确认"))
    tests.append(check("启用门店数为0的范围内区域仍保留", detail["region_business_status"].eq("门店未启用").any()))
    tests.append(check("库存未匹配的范围内区域仍保留", detail["region_business_status"].eq("库存数据未匹配").any()))
    gzsz_zero = detail[
        detail["region_standard"].isin(["广州", "深圳"])
        & pd.to_numeric(detail["gmv"], errors="coerce").fillna(0).eq(0)
        & pd.to_numeric(detail["sales_qty_excluding_yipan"], errors="coerce").fillna(0).eq(0)
    ]
    tests.append(check("广深无销售时仍保留广深区域", not gzsz_zero.empty, str(len(gzsz_zero))))
    kept_pairs = set(zip(norm(detail["sku_code"]), detail["region_standard"].astype(str)))
    excluded = previous_removed[previous_removed["in_declared_scope"].astype(str).str.lower().eq("false")]
    excluded_pairs = set(zip(norm(excluded["sku_code"]), excluded["region_standard"].astype(str)))
    tests.append(check("不在原始铺货范围内的区域不生成", kept_pairs.isdisjoint(excluded_pairs), str(len(excluded_pairs))))
    tests.append(check(
        "47个集采SKU按新规则恢复到SKU汇总",
        len(scope_47) == 47 and len(sku) == 1388 and scope_47["scope_type"].astype(str).ne("").all(),
        str(len(scope_47)),
    ))
    tests.append(check("SKU汇总数保持1388", len(sku) == 1388 and result["metrics"]["candidate_sku_count"] == 1388, str(len(sku))))
    disabled = detail[detail["region_business_status"].eq("门店未启用")]
    tests.append(check("现货率分母不包含启用门店数为0区域", disabled["stock_rate_valid_for_formal_metric"].astype(str).str.lower().ne("true").all(), str(len(disabled))))
    missing = detail[detail["region_business_status"].eq("库存数据未匹配")]
    tests.append(check("数据缺失不判定为现货率为0", missing["stock_rate_valid_for_formal_metric"].astype(str).str.lower().ne("true").all(), str(len(missing))))
    formal_values = [formal.get(k) for k in FORMAL_KEYS]
    tests.append(check("正式看板未被覆盖", formal_values == FORMAL_EXPECTED, json.dumps(formal_values, ensure_ascii=False)))
    tests.append(check("GMV和毛利口径保持不变", "gmv" in detail.columns and "gross_profit_amount" in detail.columns and abs(result["metrics"]["gross_margin_rate"] - result["metrics"]["gross_profit_amount"] / result["metrics"]["gmv"]) < 1e-10))
    all_text = " ".join(detail.columns)
    tests.append(check("页面和导出不出现动销率字段", "动销率" not in all_text, all_text))

    passed = sum(1 for item in tests if item["passed"])
    payload = {
        "candidate_id": candidate.name,
        "total": len(tests),
        "passed": passed,
        "failed": len(tests) - passed,
        "tests": tests,
    }
    (candidate / "b2a3_test_result.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    if payload["failed"]:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
