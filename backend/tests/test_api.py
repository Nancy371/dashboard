from fastapi.testclient import TestClient

from app import auth
from app.main import app
from app.services.data_service import DATA_NA, dashboard_data

client = TestClient(app)
test_erp = auth.local_dev_admin_erp() or next(iter(sorted(auth.whitelist())))
test_user = auth.get_or_create_whitelisted_user(test_erp)
assert test_user is not None
client.cookies.set(auth.SESSION_COOKIE_NAME, auth.create_session_value(test_user))


def test_health():
    data = client.get("/api/health").json()
    assert data["status"] == "ok"
    assert data["data_loaded"] is True


def test_summary_numbers():
    data = client.get("/api/summary").json()
    assert data["sku_count"] == dashboard_data.summary["sku_code"].nunique()
    # Procurement counts are independently de-duplicated by type across city
    # detail. A SKU assigned to central procurement in one city and local
    # procurement in another is intentionally included in both cards.
    detail = dashboard_data.detail
    assert data["central_procurement_sku_count"] == detail.loc[
        detail["procurement_type_standard"].eq("集采"), "sku_code"
    ].nunique()
    assert data["local_procurement_sku_count"] == detail.loc[
        detail["procurement_type_standard"].eq("地采"), "sku_code"
    ].nunique()
    assert data["zero_stock_rate_sku_count"] + data["positive_low_stock_rate_sku_count"] == data["low_stock_rate_total_sku_count"]
    assert 0 <= data["low_stock_rate_total_sku_count"] <= data["valid_stock_rate_sku_count"] <= data["sku_region_count"]


def test_regions_gz_sz_blank_rate():
    rows = client.get("/api/regions").json()
    targets = {r["region_standard"]: r for r in rows if r["region_standard"] in ["\u5e7f\u5dde", "\u6df1\u5733"]}
    assert set(targets) == {"\u5e7f\u5dde", "\u6df1\u5733"}
    for city, row in targets.items():
        detail = dashboard_data.detail[dashboard_data.detail["region_standard"].eq(city)]
        unavailable = int(detail["inventory_data_status"].eq(DATA_NA).sum())
        assert 0 <= unavailable <= len(detail)
        enabled = float(row["enabled_store_sum"])
        in_stock = float(row["in_stock_store_sum"])
        expected_rate = None if enabled == 0 else min(in_stock / enabled, 1)
        assert row.get("store_in_stock_rate") == expected_rate


def test_products_filter_pagination():
    data = client.get("/api/products", params={"procurement_type": "\u96c6\u91c7", "page": 1, "page_size": 5}).json()
    assert data["page"] == 1
    assert len(data["items"]) <= 5
    assert data["total"] > 0
    assert all(item["procurement_type_standard"] == "\u96c6\u91c7" for item in data["items"])


def test_export_opens():
    resp = client.get("/api/export", params={"export_type": "low_stock_rate"})
    assert resp.status_code == 200
    assert resp.content[:2] == b"PK"
