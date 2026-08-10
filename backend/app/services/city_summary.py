from __future__ import annotations

import math
from typing import Any

import pandas as pd
try:
    from .stock_rate import stock_rate
except ImportError:
    from backend.app.services.stock_rate import stock_rate


CITY_SUMMARY_COLUMNS = [
    "region_standard",
    "city_sku_count",
    "coded_sku_count",
    "enabled_sku_count",
    "in_stock_sku_count",
    "sku_stock_rate",
    "sell_through_sku_count",
    "sku_sell_through_rate",
    "enabled_store_sum",
    "in_stock_store_sum",
    "store_stock_rate",
    "effective_calculation_store_90d_sum",
    "sell_through_store_90d_with_yipan_sum",
    "sell_through_store_90d_excluding_yipan_sum",
    "store_sell_through_rate_90d_with_yipan",
    "store_sell_through_rate_90d_excluding_yipan",
    "not_enabled_sku_count",
]

CITY_SUMMARY_EXPORT_COLUMNS = {
    "region_standard": "城市",
    "city_sku_count": "过会SKU数量 / 城市×SKU过会数",
    "coded_sku_count": "已建码",
    "in_stock_sku_count": "有现货",
    "sku_stock_rate": "SKU现货率",
    "sell_through_sku_count": "已动销",
    "sku_sell_through_rate": "SKU动销率",
    "enabled_store_sum": "已启用门店",
    "in_stock_store_sum": "有库存门店",
    "store_stock_rate": "门店现货率",
    "sell_through_store_90d_with_yipan_sum": "含一盘货近90天动销门店数",
    "store_sell_through_rate_90d_with_yipan": "含一盘货近90天门店动销率",
    "not_enabled_sku_count": "未启用",
}

_DATA_NA_VALUES = {"", "数据暂缺", "nan", "NaN", "None"}


def _num(value: Any) -> float:
    text = "" if pd.isna(value) else str(value).strip()
    if text in _DATA_NA_VALUES:
        return math.nan
    try:
        return float(text)
    except Exception:
        return math.nan


def _num_series(df: pd.DataFrame, col: str) -> pd.Series:
    if col not in df.columns:
        return pd.Series([math.nan] * len(df), index=df.index)
    return df[col].map(_num)


def _sum_nonblank(series: pd.Series) -> float:
    nums = series.map(_num)
    valid = nums[~nums.map(math.isnan)]
    return float(valid.sum()) if len(valid) else 0.0


def _rate(num: float, den: float) -> float | None:
    return None if den == 0 or math.isnan(den) else num / den


def _truthy_series(df: pd.DataFrame, col: str) -> pd.Series:
    if col not in df.columns:
        return pd.Series([False] * len(df), index=df.index)
    return df[col].astype(str).str.lower().isin(["true", "1", "yes"])


def _first_existing_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    for col in candidates:
        if col in df.columns:
            return col
    return None


def _clean_row(row: dict[str, Any]) -> dict[str, Any]:
    clean: dict[str, Any] = {}
    for key, value in row.items():
        if isinstance(value, float) and math.isnan(value):
            clean[key] = None
        else:
            clean[key] = value
    return clean


def compute_city_summary_frame(detail: pd.DataFrame | None) -> pd.DataFrame:
    if detail is None or len(detail) == 0 or "region_standard" not in detail.columns:
        return pd.DataFrame(columns=CITY_SUMMARY_COLUMNS)

    df = detail.copy()
    unbuilt = _truthy_series(df, "is_unbuilt_sku")
    sku_code = df.get("sku_code_norm", df.get("sku_code", pd.Series("", index=df.index))).astype(str).str.strip()
    source_id = df.get("analysis_sku_id", pd.Series(df.index, index=df.index)).astype(str).str.strip()
    df["_city_sku_key"] = sku_code.where(~unbuilt, "UNBUILT_ROW_" + source_id)
    df["_city_sku_key"] = df["_city_sku_key"].where(df["_city_sku_key"].ne(""), "ROW_" + source_id)
    # The formal detail is expected to be city × SKU grain, but enforce that grain here
    # so repeated submissions can never inflate either SKU or store-level city totals.
    numeric_status_cols = [
        "enabled_store_count",
        "in_stock_store_count",
        "sell_through_store_90d_with_yipan_count",
    ]
    for col in numeric_status_cols:
        if col in df.columns:
            df[col] = df[col].map(_num)
    aggregate: dict[str, str] = {
        col: "first" for col in df.columns
        if col not in {"region_standard", "_city_sku_key"}
    }
    for col in numeric_status_cols:
        if col in aggregate:
            aggregate[col] = "max"
    df = (
        df.groupby(["region_standard", "_city_sku_key"], as_index=False, sort=False)
        .agg(aggregate)
    )
    unbuilt = _truthy_series(df, "is_unbuilt_sku")
    real_df = df[~unbuilt].copy()
    denominator_col = _first_existing_col(df, ["effective_calculation_store_90d_count"])
    sell_with_yipan_col = _first_existing_col(df, ["sell_through_store_90d_with_yipan_count"])
    sell_excluding_yipan_col = _first_existing_col(df, ["sell_through_store_90d_excluding_yipan_count"])

    rows: list[dict[str, Any]] = []
    region_order = [r for r in df["region_standard"].dropna().astype(str).drop_duplicates().tolist() if r]
    for region in region_order:
        group = df[df["region_standard"].astype(str).eq(region)]
        real_group = real_df[real_df["region_standard"].astype(str).eq(region)]
        enabled = _num_series(real_group, "enabled_store_count")
        in_stock = _num_series(real_group, "in_stock_store_count")
        sell_with_yipan = _num_series(real_group, sell_with_yipan_col) if sell_with_yipan_col else pd.Series([math.nan] * len(real_group), index=real_group.index)
        sell_excluding_yipan = _num_series(real_group, sell_excluding_yipan_col) if sell_excluding_yipan_col else pd.Series([math.nan] * len(real_group), index=real_group.index)
        effective_stores = _num_series(real_group, denominator_col) if denominator_col else pd.Series([math.nan] * len(real_group), index=real_group.index)

        city_sku_count = int(len(group))
        coded_sku_count = int(len(real_group))
        enabled_sku = enabled.fillna(0).gt(0)
        in_stock_sku = in_stock.fillna(0).gt(0)
        sold_sku = sell_with_yipan.fillna(0).gt(0) & in_stock_sku
        enabled_sku_count = int(enabled_sku.sum())
        in_stock_sku_count = int(in_stock_sku.sum())
        sell_through_sku_count = int(sold_sku.sum())
        enabled_sum = _sum_nonblank(real_group.get("enabled_store_count", pd.Series(dtype=str)))
        in_stock_sum = _sum_nonblank(real_group.get("in_stock_store_count", pd.Series(dtype=str)))
        sell_with_yipan_sum = float(sell_with_yipan[~sell_with_yipan.map(math.isnan)].sum()) if len(sell_with_yipan) else 0.0
        sell_excluding_yipan_sum = float(sell_excluding_yipan[~sell_excluding_yipan.map(math.isnan)].sum()) if len(sell_excluding_yipan) else 0.0
        effective_store_sum = float(effective_stores[~effective_stores.map(math.isnan)].sum()) if len(effective_stores) else 0.0
        status = real_group.get("inventory_data_status", pd.Series([""] * len(real_group), index=real_group.index)).astype(str).str.strip()
        weekly_unmatched = status.isin(_DATA_NA_VALUES)
        enabled_missing = enabled.map(math.isnan)
        not_enabled = weekly_unmatched | enabled_missing | enabled.eq(0)

        rows.append({
            "region_standard": region,
            "city_sku_count": city_sku_count,
            "coded_sku_count": coded_sku_count,
            "enabled_sku_count": enabled_sku_count,
            "in_stock_sku_count": in_stock_sku_count,
            "sku_stock_rate": stock_rate(in_stock_sku_count, enabled_sku_count),
            "sell_through_sku_count": sell_through_sku_count,
            "sku_sell_through_rate": _rate(sell_through_sku_count, in_stock_sku_count),
            "enabled_store_sum": enabled_sum,
            "in_stock_store_sum": in_stock_sum,
            "store_stock_rate": stock_rate(in_stock_sum, enabled_sum),
            "effective_calculation_store_90d_sum": effective_store_sum,
            "sell_through_store_90d_with_yipan_sum": sell_with_yipan_sum,
            "sell_through_store_90d_excluding_yipan_sum": sell_excluding_yipan_sum,
            "store_sell_through_rate_90d_with_yipan": _rate(sell_with_yipan_sum, effective_store_sum),
            "store_sell_through_rate_90d_excluding_yipan": _rate(sell_excluding_yipan_sum, effective_store_sum),
            "not_enabled_sku_count": int(not_enabled.sum()),
        })

    if rows:
        total = {"region_standard": "总计"}
        for col in [
            "city_sku_count", "coded_sku_count", "enabled_sku_count",
            "in_stock_sku_count", "sell_through_sku_count",
            "enabled_store_sum", "in_stock_store_sum", "effective_calculation_store_90d_sum",
            "sell_through_store_90d_with_yipan_sum", "sell_through_store_90d_excluding_yipan_sum",
            "not_enabled_sku_count",
        ]:
            total[col] = sum(float(row.get(col) or 0) for row in rows)
        total["sku_stock_rate"] = stock_rate(total["in_stock_sku_count"], total["enabled_sku_count"])
        total["sku_sell_through_rate"] = _rate(total["sell_through_sku_count"], total["in_stock_sku_count"])
        total["store_stock_rate"] = stock_rate(total["in_stock_store_sum"], total["enabled_store_sum"])
        total["store_sell_through_rate_90d_with_yipan"] = _rate(
            total["sell_through_store_90d_with_yipan_sum"],
            total["effective_calculation_store_90d_sum"],
        )
        total["store_sell_through_rate_90d_excluding_yipan"] = _rate(
            total["sell_through_store_90d_excluding_yipan_sum"],
            total["effective_calculation_store_90d_sum"],
        )
        rows.append(total)

    return pd.DataFrame([_clean_row(row) for row in rows], columns=CITY_SUMMARY_COLUMNS)
