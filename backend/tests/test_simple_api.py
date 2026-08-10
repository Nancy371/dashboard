import math

from app.services.data_service import DATA_NA, SALES_MONTH_OPTIONS, _latest_sales_cutoff_date, dashboard_data


def test_summary_contract():
    summary = dashboard_data.summary_cards({})
    assert summary["sku_count"] == dashboard_data.summary["sku_code"].nunique()
    # 集采/地采卡片按城市明细分别去重；同一 SKU 跨城市采购类型不同
    # 时可同时计入两张卡片，不能以两卡相加等于全局 SKU 数为前提。
    detail = dashboard_data.detail
    assert summary["central_procurement_sku_count"] == detail.loc[
        detail["procurement_type_standard"].eq("集采"), "sku_code"
    ].nunique()
    assert summary["local_procurement_sku_count"] == detail.loc[
        detail["procurement_type_standard"].eq("地采"), "sku_code"
    ].nunique()
    assert summary["zero_stock_rate_sku_count"] + summary["positive_low_stock_rate_sku_count"] == summary["low_stock_rate_total_sku_count"]
    assert 0 <= summary["low_stock_rate_total_sku_count"] <= summary["valid_stock_rate_sku_count"] <= summary["sku_region_count"]


def test_gz_sz_regions():
    regions = {r["region_standard"]: r for r in dashboard_data.regions()}
    for city in ["\u5e7f\u5dde", "\u6df1\u5733"]:
        assert city in regions
        detail = dashboard_data.detail[dashboard_data.detail["region_standard"].eq(city)]
        unavailable = int(detail["inventory_data_status"].eq(DATA_NA).sum())
        assert 0 <= unavailable <= len(detail)
        enabled = float(regions[city]["enabled_store_sum"])
        in_stock = float(regions[city]["in_stock_store_sum"])
        expected_rate = None if enabled == 0 else min(in_stock / enabled, 1)
        assert regions[city]["store_in_stock_rate"] == expected_rate


def test_products_pagination_and_export():
    products = dashboard_data.products({"procurement_type": "\u96c6\u91c7", "page": 1, "page_size": 5})
    assert products["total"] > 0
    assert len(products["items"]) <= 5
    assert all(item["procurement_type_standard"] == "\u96c6\u91c7" for item in products["items"])
    assert dashboard_data.export({}, "low_stock_rate")[:2] == b"PK"


def test_sales_trend_channel_contract_and_reconciliation():
    all_channel = dashboard_data.sales_trend({})
    o2o = dashboard_data.sales_trend({"sales_channel": "o2o"})
    offline = dashboard_data.sales_trend({"sales_channel": "offline"})
    assert all_channel["channel"] == "all"
    assert len(all_channel["records"]) == len(o2o["records"]) == len(offline["records"]) == len(SALES_MONTH_OPTIONS)
    for total, online, store in zip(all_channel["records"], o2o["records"], offline["records"]):
        assert math.isclose(total["gmv"], online["gmv"] + store["gmv"], abs_tol=1e-6)
        assert math.isclose(total["gross_profit_amount"], online["gross_profit_amount"] + store["gross_profit_amount"], abs_tol=1e-6)
        expected_rate = 0 if not total["gmv"] else total["gross_profit_amount"] / total["gmv"]
        assert math.isclose(total["gross_margin_rate"], expected_rate, abs_tol=1e-12)


def test_sku_sales_detail_respects_trend_channel():
    payload = dashboard_data.sku_sales_detail({"selected_sales_month": "2026-07", "sales_channel": "o2o", "page_size": 10})
    assert payload["sales_channel"] == "o2o"
    assert all(item["gmv"] == item["o2o_gmv"] for item in payload["items"])


def test_monthly_new_sales_artifact_has_cutoff_and_city_mapping():
    audit = dashboard_data._monthly_new_product_sales_audit()
    assert audit["salesCutoffDate"] == _latest_sales_cutoff_date() == "2026-08-02"
    assert audit["july_city_mapping_check"]["wuhan_to_hubei_matched_rows"] > 0
    assert audit["july_city_mapping_check"]["hefei_to_changfeng_matched_rows"] > 0
    assert audit["channels"]["all"][-1]["salesAmount"] > 0
