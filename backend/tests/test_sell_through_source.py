import pandas as pd
import pytest

from app.services.city_summary import compute_city_summary_frame
from app.services.update_service import _merge_sell_through_data


def _source(rows):
    return pd.DataFrame(rows, columns=list("ABCDEFGHIJ"))


def _detail(in_stock):
    return pd.DataFrame([{
        "sku_code_norm": "1001",
        "region_standard": "南京",
        "in_stock_store_count": str(in_stock),
        "enabled_store_count": "9",
        "is_unbuilt_sku": "false",
    }])


def test_sell_through_is_fully_independent_from_weekly_inventory():
    source = _source([
        ["南京战区", "", "店A", "1001", "", "", 60, 1, 1, 1],
        ["南京战区", "", "店B", "1001", "", "", 60, 1, 0, 1],
        ["南京战区", "", "店C", "1001", "", "", 60, 1, 1, 0],
        ["南京战区", "", "店D", "1001", "", "", 59, 1, 1, 1],
        ["南京战区", "", "店E", "1001", "", "", 60, 0, 1, 1],
        ["南京战区", "", "", "1001", "", "", 60, 1, 1, 1],
    ])
    before = _merge_sell_through_data(_detail(1), source).iloc[0]
    after = _merge_sell_through_data(_detail(999), source).iloc[0]

    for field in [
        "effective_calculation_store_90d_count",
        "sell_through_store_90d_with_yipan_count",
        "sell_through_store_90d_excluding_yipan_count",
        "store_sell_through_rate_90d_with_yipan",
        "store_sell_through_rate_90d_excluding_yipan",
    ]:
        assert before[field] == after[field]
    assert before["effective_calculation_store_90d_count"] == "3"
    assert before["sell_through_store_90d_with_yipan_count"] == "2"
    assert before["sell_through_store_90d_excluding_yipan_count"] == "2"
    assert float(before["store_sell_through_rate_90d_with_yipan"]) == pytest.approx(2 / 3)
    assert float(before["store_sell_through_rate_90d_excluding_yipan"]) == pytest.approx(2 / 3)


def test_duplicate_store_sku_rows_are_deduplicated_and_conflicts_blocked():
    duplicate = _source([
        ["南京战区", "", "店A", "1001", "", "", 60, 1, 1, 1],
        ["南京战区", "", "店A", "1001", "", "", 60, 1, 1, 1],
    ])
    row = _merge_sell_through_data(_detail(5), duplicate).iloc[0]
    assert row["effective_calculation_store_90d_count"] == "1"

    conflict = duplicate.copy()
    conflict.loc[1, "I"] = 0
    with pytest.raises(ValueError, match="冲突记录"):
        _merge_sell_through_data(_detail(5), conflict)


def test_city_summary_uses_source_denominator_not_weekly_stock():
    detail = pd.DataFrame([{
        "region_standard": "南京", "sku_code_norm": "1001", "is_unbuilt_sku": "false",
        "enabled_store_count": "10", "in_stock_store_count": "1",
        "effective_calculation_store_90d_count": "4",
        "sell_through_store_90d_with_yipan_count": "3",
        "sell_through_store_90d_excluding_yipan_count": "2",
        "inventory_data_status": "已匹配周五数据",
    }])
    row = compute_city_summary_frame(detail).set_index("region_standard").loc["南京"]
    assert row["store_sell_through_rate_90d_with_yipan"] == pytest.approx(0.75)
    assert row["store_sell_through_rate_90d_excluding_yipan"] == pytest.approx(0.5)
