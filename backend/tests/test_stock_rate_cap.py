import io
import math

import pandas as pd

from app.services.city_summary import compute_city_summary_frame
from app.services.data_service import dashboard_data
from app.services.stock_rate import cap_stock_rate, stock_rate


def test_stock_rate_cap_preserves_valid_negative_and_uncomputable_values():
    assert stock_rate(0, 5) == 0
    assert stock_rate(52.36, 100) == 0.5236
    assert stock_rate(100, 100) == 1
    assert stock_rate(100.01, 100) == 1
    assert stock_rate(200, 100) == 1
    assert stock_rate(-1, 10) == -0.1
    assert stock_rate(1, 0) is None
    assert math.isnan(cap_stock_rate(math.nan))


def test_city_stock_rates_and_totals_are_capped_without_changing_counts():
    detail = pd.DataFrame([
        {"region_standard": "城市A", "sku_code_norm": "A", "enabled_store_count": "2", "in_stock_store_count": "5", "sell_through_store_90d_with_yipan_count": "5", "inventory_data_status": "已匹配"},
        {"region_standard": "城市B", "sku_code_norm": "B", "enabled_store_count": "0", "in_stock_store_count": "3", "sell_through_store_90d_with_yipan_count": "0", "inventory_data_status": "已匹配"},
    ])
    rows = compute_city_summary_frame(detail).set_index("region_standard")
    assert rows.loc["城市A", "store_stock_rate"] == 1
    assert rows.loc["城市A", "sku_stock_rate"] == 1
    assert pd.isna(rows.loc["城市B", "store_stock_rate"])
    assert rows.loc["总计", "store_stock_rate"] == 1
    assert rows.loc["城市A", "in_stock_store_sum"] == 5
    assert rows.loc["城市A", "enabled_store_sum"] == 2


def test_dashboard_stock_rates_filters_and_export_use_capped_values():
    detail_rates = dashboard_data.detail["store_in_stock_rate"].map(lambda value: float(value) if str(value).strip() else math.nan)
    assert (detail_rates.dropna() <= 1).all()
    assert all(
        row["store_stock_rate"] is None or row["store_stock_rate"] <= 1
        for row in dashboard_data.city_summary({})
    )
    assert dashboard_data.summary_cards({})["weighted_stock_rate"] <= 1

    exported = pd.read_excel(io.BytesIO(dashboard_data.export({}, "sku_detail")))
    rates = pd.to_numeric(exported["门店现货率"], errors="coerce").dropna()
    assert (rates <= 1).all()
