"""Read-only sell-through delta diagnosis for two staged preview batches.

This does not call update/approve/formal-generation APIs and does not change
any business input.  It emits an auditable CSV and JSON alongside data-output.
"""
from __future__ import annotations

import hashlib
import json
from collections import Counter
from pathlib import Path

import pandas as pd

from backend.app.services.update_service import _num, _standardize_sell_through_region


ROOT = Path(__file__).resolve().parents[1]
STAGING = ROOT / "data-staging" / "formal-update"
OLD_BATCH = "batch_20260724_151026"
NEW_BATCH = "batch_20260727_105251"
OUTPUT = ROOT / "data-output" / "sell-through-diagnosis-20260727"


def load_preview(batch: str) -> pd.DataFrame:
    return pd.read_csv(
        STAGING / batch / "preview_detail.csv",
        dtype=str,
        encoding="utf-8-sig",
        keep_default_na=False,
    )


def scan_sell_file(batch: str) -> dict:
    scan = json.loads((STAGING / batch / "scan_result.json").read_text(encoding="utf-8-sig"))
    return next(item for item in scan["files"] if item.get("file_type") == "sell_through_data")


def source_stages(source: Path, scope: pd.DataFrame) -> tuple[dict, pd.DataFrame]:
    src = pd.read_csv(source, dtype=str, encoding="gbk", keep_default_na=False)
    work = src.iloc[:, [0, 1, 2, 3, 6, 7, 8]].copy()
    work.columns = ["city_raw", "department_raw", "store_key", "sku_key", "stock_days", "available_stock", "qty"]
    work["sku_key"] = work["sku_key"].astype(str).str.strip()
    work["store_key"] = work["store_key"].astype(str).str.strip()
    work["region_standard"] = work.apply(
        lambda row: _standardize_sell_through_region(row["city_raw"], row["department_raw"]), axis=1
    )
    for field in ("stock_days", "available_stock", "qty"):
        work[field] = work[field].map(_num)
    work = work[
        ~work["sku_key"].str.lower().isin(["", "nan", "none", "null"])
        & ~work["store_key"].str.lower().isin(["", "nan", "none", "null"])
        & work["region_standard"].ne("")
    ].copy()
    before_dedup = len(work)
    work = work.drop_duplicates(["region_standard", "store_key", "sku_key"], keep="first")
    work["eligible"] = work["stock_days"].ge(60) & work["available_stock"].gt(0)
    grouped = work.groupby(["region_standard", "sku_key"], as_index=False).agg(
        eligible_store_count=("eligible", "sum"),
        sell_store_count=("qty", lambda s: int((work.loc[s.index, "eligible"] & s.gt(0)).sum())),
    )
    grouped["eligible_store_count"] = grouped["eligible_store_count"].astype(int)
    grouped["sell_store_count"] = grouped["sell_store_count"].astype(int)
    scope_keys = set(
        zip(
            scope["region_standard"].astype(str).str.strip(),
            scope["sku_code_norm"].astype(str).str.strip(),
        )
    )
    grouped["in_scope"] = grouped.apply(lambda r: (r["region_standard"], r["sku_key"]) in scope_keys, axis=1)
    scope_groups = grouped[grouped["in_scope"]]
    stages = {
        "source_raw_rows": len(src),
        "source_nonempty_key_rows": before_dedup,
        "source_dedup_city_sku_store_rows": len(work),
        "stock_days_ge_60_store_rows": int(work["stock_days"].ge(60).sum()),
        "eligible_store_rows": int(work["eligible"].sum()),
        "source_city_sku_groups": len(grouped),
        "source_effective_city_sku_groups": int(grouped["eligible_store_count"].gt(0).sum()),
        "scope_matched_city_sku_groups": int(scope_groups.shape[0]),
        "scope_effective_city_sku_groups": int(scope_groups["eligible_store_count"].gt(0).sum()),
        "scope_numerator_sum": int(scope_groups["sell_store_count"].sum()),
        "scope_denominator_sum": int(scope_groups["eligible_store_count"].sum()),
    }
    return stages, grouped


def main() -> None:
    OUTPUT.mkdir(exist_ok=True)
    old, new = load_preview(OLD_BATCH), load_preview(NEW_BATCH)
    source_old, source_new = scan_sell_file(OLD_BATCH), scan_sell_file(NEW_BATCH)
    source = Path(source_new["path"])
    stages, source_groups = source_stages(source, new)

    key = ["region_standard", "sku_code_norm"]
    keep = key + [
        "product_name", "is_unbuilt_sku", "in_stock_store_count",
        "effective_calculation_store_90d_count",
        "sell_through_store_90d_with_yipan_count",
        "store_sell_through_rate_90d_with_yipan",
        "sell_through_rate_with_yipan_valid_flag",
        "sell_through_with_yipan_match_status",
    ]
    old = old[[c for c in keep if c in old]].copy()
    new = new[[c for c in keep if c in new]].copy()
    old = old.rename(columns={c: f"old_{c}" for c in old.columns if c not in key})
    new = new.rename(columns={c: f"new_{c}" for c in new.columns if c not in key})
    merged = old.merge(new, on=key, how="outer", validate="one_to_one")
    real = merged.get("new_is_unbuilt_sku", merged.get("old_is_unbuilt_sku", "false")).astype(str).str.lower().ne("true")
    old_valid = merged["old_sell_through_rate_with_yipan_valid_flag"].astype(str).str.lower().eq("true")
    new_valid = merged["new_sell_through_rate_with_yipan_valid_flag"].astype(str).str.lower().eq("true")
    old_valid_skus = set(merged.loc[real & old_valid, "sku_code_norm"])
    new_valid_skus = set(merged.loc[real & new_valid, "sku_code_norm"])
    lost_skus = old_valid_skus - new_valid_skus
    # At the requested SKU grain, a SKU is lost only when it had at least one
    # valid old city and has no valid new city at all.
    lost_rows = merged[real & old_valid & merged["sku_code_norm"].isin(lost_skus)].copy()

    # The requested 485 count is SKU grain.  Choose one representative lost
    # city per SKU, preferring an unmatched source key over a matched zero-denom key.
    match_status = lost_rows["new_sell_through_with_yipan_match_status"].astype(str)
    lost_rows["failure_reason"] = "新品动销率表已匹配，但有货天数≥60且可用库存>0的门店数为0"
    lost_rows.loc[match_status.ne("已匹配新品动销率数据"), "failure_reason"] = "新品动销率表城市×SKU关联未命中"
    lost_rows["join_failure_step"] = "新品动销率城市×SKU标准化关联"
    lost_rows["_priority"] = lost_rows["failure_reason"].eq("新品动销率表城市×SKU关联未命中").astype(int)
    sku_delta = (
        lost_rows.sort_values(["sku_code_norm", "_priority"], ascending=[True, False])
        .drop_duplicates("sku_code_norm", keep="first")
        .copy()
    )
    sku_delta["old_effective_store_count"] = "字段缺失（旧预览未输出专用分母）"
    sku_delta["new_effective_store_count"] = sku_delta.get("new_effective_calculation_store_90d_count", "0")
    sku_delta["old_sell_store_count"] = sku_delta.get("old_sell_through_store_90d_with_yipan_count", "")
    sku_delta["new_sell_store_count"] = sku_delta.get("new_sell_through_store_90d_with_yipan_count", "")
    sku_delta["old_sell_rate"] = sku_delta.get("old_store_sell_through_rate_90d_with_yipan", "")
    sku_delta["new_sell_rate"] = sku_delta.get("new_store_sell_through_rate_90d_with_yipan", "")
    report_columns = [
        "region_standard", "sku_code_norm", "old_product_name", "new_product_name",
        "old_effective_store_count", "new_effective_store_count",
        "old_sell_store_count", "new_sell_store_count", "old_sell_rate", "new_sell_rate",
        "failure_reason", "join_failure_step", "old_in_stock_store_count",
        "new_in_stock_store_count", "new_sell_through_with_yipan_match_status",
    ]
    sku_delta[[c for c in report_columns if c in sku_delta]].to_csv(
        OUTPUT / "lost-485-sku.csv", index=False, encoding="utf-8-sig"
    )

    old_metrics = json.loads((STAGING / OLD_BATCH / "preview_result.json").read_text(encoding="utf-8-sig"))["preview_metrics"]
    new_metrics = json.loads((STAGING / NEW_BATCH / "preview_result.json").read_text(encoding="utf-8-sig"))["preview_metrics"]
    details = {
        "batches": {"old": OLD_BATCH, "new": NEW_BATCH},
        "source_old": source_old,
        "source_new": source_new,
        "source_hash_equal": source_old["sha256"] == source_new["sha256"],
        "source_columns": list(pd.read_csv(source, nrows=0, encoding="gbk").columns),
        "source_stages_recomputed_from_unchanged_source": stages,
        "preview_valid_sku_counts": {
            "old": old_metrics.get("valid_sell_through_rate_sku_count"),
            "new": new_metrics.get("valid_sell_through_rate_sku_count"),
            "lost_sku_count": int(len(lost_skus)),
            "lost_city_sku_row_count": int(len(lost_rows)),
        },
        "lost_reason_counts_at_sku_grain": dict(Counter(sku_delta["failure_reason"])),
        "old_preview_has_source_denominator": "effective_calculation_store_90d_count" in load_preview(OLD_BATCH).columns,
        "new_preview_has_source_denominator": "effective_calculation_store_90d_count" in load_preview(NEW_BATCH).columns,
        "preview_city_sku_valid_counts": {
            "old": int(old_valid[real].sum()), "new": int(new_valid[real].sum())
        },
    }
    (OUTPUT / "summary.json").write_text(json.dumps(details, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(details, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
