import csv

import pytest
from openpyxl import Workbook

from backend.app.services import inventory_service as service


def test_sku_normalization_preserves_full_code():
    assert service.normalize_sku("1.00000058818E11") == "100000058818"
    assert service.normalize_sku(" 001234 ") == "001234"


def test_timestamped_inventory_sheet_accepts_header_aliases(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "总部库存分析t1数据_20260731093715"
    headers = list(service.REQUIRED_SOURCE_HEADERS)
    headers[headers.index("连锁仓可用库存")] = "仓可用库存"
    headers[headers.index("sku")] = "SKU"
    sheet.append(headers)
    sheet.append(["总部药房", "100000000001", "测试商品", "启用", "采购员", "15", "3", "2", "1", "4", "2026-07-31 09:37:15"])
    path = tmp_path / "总部库存分析t1数据.xlsx"
    workbook.save(path)

    name, rows, diagnostics = service._sheet_rows(path, include_diagnostics=True)
    assert name == sheet.title
    assert next(rows)["连锁仓可用库存"] == "15"
    assert diagnostics["candidate_count"] == 1
    assert diagnostics["sheets"][0]["matched_aliases"]["连锁仓可用库存"] == "仓可用库存"
    rows.close()


def test_inventory_sheet_error_reports_missing_fields_per_sheet(tmp_path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "总部库存分析t1数据_20260731093715"
    sheet.append(["药房名称（总部）", "sku", "商品名称"])
    path = tmp_path / "总部库存分析t1数据.xlsx"
    workbook.save(path)

    with pytest.raises(ValueError, match=r"逐Sheet诊断.*缺少.*连锁仓可用库存"):
        service._sheet_rows(path)


def test_arrival_boundaries_do_not_treat_blank_or_negative_as_zero():
    assert service._arrival_fields(1, 0) == ("", "关注到货", "")
    assert service._arrival_fields(1, 2) == ("", "", "")
    assert service._arrival_fields(0, 0) == ("", "", "关注到货")
    assert service._arrival_fields(0, 2) == ("", "", "关注到货")
    assert service._arrival_fields(None, 0) == ("", "", "")
    assert service._arrival_fields(-1, 0) == ("", "", "")


def test_arrival_acceptance_matrix_and_date_boundaries():
    # 连锁仓>0、门店=0：始终只关注门店到货。
    assert service._arrival_fields(1, 0, "2026-06-30") == ("", "关注到货", "")
    # 特殊场景：两个库存均为0且日期达到阈值，只能关注门店到货。
    assert service._arrival_fields(0, 0, "2026-07-01") == ("", "关注到货", "")
    assert service._arrival_fields(0, 0, "2026-07-02 08:30:00") == ("", "关注到货", "")
    # 阈值前、空白或无法解析日期不满足时间条件，仍关注仓到货。
    assert service._arrival_fields(0, 0, "2026-06-30 23:59:59") == ("", "", "关注到货")
    assert service._arrival_fields(0, 0, "") == ("", "", "关注到货")
    assert service._arrival_fields(0, 0, "not-a-date") == ("", "", "关注到货")
    # 门店有库存、内配日期有效时，不受仓库存或日期阈值限制，且优先于任何提醒。
    assert service._arrival_fields(0, 2, "2025-12-31") == ("门店已到货", "", "")
    assert service._arrival_fields(10, 2, "2025-12-31") == ("门店已到货", "", "")
    assert service._arrival_fields(0, 2, "2026-07-01") == ("门店已到货", "", "")
    assert service._arrival_fields(10, 2, "2026-07-01") == ("门店已到货", "", "")
    # Real-world regression: a positive warehouse balance must not mask store
    # arrival when the internal transfer time and store stock are both valid.
    assert service._arrival_fields(1590, 863, "2026-07-27 16:02:15") == ("门店已到货", "", "")
    # Blank/malformed times and non-positive/non-numeric store stock do not
    # enter the new rule.
    assert service._arrival_fields(0, 2, "") == ("", "", "关注到货")
    assert service._arrival_fields(0, 2, "not-a-date") == ("", "", "关注到货")
    assert service._arrival_fields(0, 0, "2026-07-01") == ("", "关注到货", "")
    assert service._arrival_fields(0, None, "2026-07-01") == ("", "", "关注到货")
    # 空白、负库存不按0处理。
    assert service._arrival_fields(None, None, "2026-07-01") == ("", "", "")
    assert service._arrival_fields(0, None, "2026-07-01") == ("", "", "关注到货")
    assert service._arrival_fields(-1, 0, "2026-07-01") == ("", "关注到货", "")


def test_arrival_statuses_are_mutually_exclusive_in_reminder_filters():
    row = {
        "城市": "上海", "线下商品池经营状态": "经营", "即时零售采购员": "测试采购",
        "过会时间": "2026-07-01", "SKU编码": "100000000001", "商品名": "测试商品",
        "门店已到货": "门店已到货", "关注门店到货": "", "关注仓到货": "",
    }
    cache = service._build_query_cache([row])
    assert cache["reminder_indexes"]["门店已到货"] == {0}
    assert cache["reminder_indexes"]["关注门店到货"] == set()
    assert cache["reminder_indexes"]["关注仓到货"] == set()
    assert cache["reminder_indexes"]["无需关注"] == set()


def test_store_arrived_reminder_filter_only_returns_the_new_status(monkeypatch):
    rows = [
        {"城市": "上海", "SKU编码": "1", "商品名": "已到货", "即时零售采购员": "甲", "门店已到货": "门店已到货", "关注门店到货": "", "关注仓到货": ""},
        {"城市": "上海", "SKU编码": "2", "商品名": "门店提醒", "即时零售采购员": "甲", "门店已到货": "", "关注门店到货": "关注到货", "关注仓到货": ""},
        {"城市": "上海", "SKU编码": "3", "商品名": "仓提醒", "即时零售采购员": "甲", "门店已到货": "", "关注门店到货": "", "关注仓到货": "关注到货"},
    ]
    monkeypatch.setattr(service, "_load_query_cache", lambda: service._build_query_cache(rows))
    result = service.inventory_query({"all": ["1"], "reminder": ["门店已到货"]})
    assert [row["SKU编码"] for row in result["items"]] == ["1"]
    assert result["options"]["reminders"] == service.REMINDER_STATUSES


def test_cache_rebuild_recalculates_legacy_arrival_fields_for_api_and_export(tmp_path, monkeypatch):
    """A rollback/legacy formal CSV must not retain its old reminder outcome."""
    detail_path = tmp_path / "inventory_detail.csv"
    with detail_path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=service.HEADERS)
        writer.writeheader()
        writer.writerow({
            "城市": "上海", "SKU编码": "legacy-1", "商品名": "旧快照记录",
            "连锁仓可用库存": "10", "门店可用库存": "5",
            "末次内配出时间": "2026-06-20 08:00:00",
            # Stale columns represent the rule before this change.
            "门店已到货": "", "关注门店到货": "", "关注仓到货": "",
        })
    monkeypatch.setattr(service, "DETAIL_CSV", detail_path)
    monkeypatch.setattr(service, "FORMAL_POINTER", tmp_path / "missing-pointer.json")
    monkeypatch.setattr(service, "_cache", None)

    result = service.inventory_query({"all": ["1"], "reminder": ["门店已到货"]})
    assert result["filtered"] == 1
    row = result["items"][0]
    assert (row["门店已到货"], row["关注门店到货"], row["关注仓到货"]) == ("门店已到货", "", "")
    exported = service.inventory_export_csv({"reminder": ["门店已到货"]}).decode("utf-8-sig")
    assert "门店已到货" in exported


def test_attention_dates_and_formal_data_contract(tmp_path, monkeypatch):
    # 回归测试不得覆盖真实 formal-current；产物仅写入 pytest 临时目录。
    detail_path = tmp_path / "inventory_detail.csv"
    report_path = tmp_path / "inventory_validation.json"
    monkeypatch.setattr(service, "DETAIL_CSV", detail_path)
    monkeypatch.setattr(service, "REPORT_JSON", report_path)
    monkeypatch.setattr(service, "_cache", None)
    report = service.build_inventory_detail(output_csv=detail_path, report_path=report_path)
    rows = service.load_inventory()
    assert report["source_path"].endswith("总部库存分析t1数据.xlsx")
    assert report["source_sheet"].startswith("总部库存分析t1数据_")
    assert report["raw_rows"] > 0
    assert 0 <= report["excluded_headquarters_rows"] < report["raw_rows"]
    assert report["final_rows"] == len(rows) > 0
    assert report["unmapped_warehouses"] == {}
    assert report["duplicate_city_sku_count"] == 0
    assert len({(row["城市"], row["SKU编码"]) for row in rows}) == len(rows)
    assert all(row["城市"] not in {"广州", "深圳", "武汉"} for row in rows)
    assert list(rows[0]) == service.HEADERS
    assert report["approval_date_matched_rows"] + report["approval_date_unmatched_rows"] == len(rows)
    assert report["abnormal_date_count"] == 0
    assert all(not row["过会时间"] or len(row["过会时间"]) == 10 for row in rows)
    store_attention = [row for row in rows if row["关注门店到货"] == "关注到货"]
    assert len(store_attention) == report["store_arrival_attention_rows"]
    assert all(
        float(row["门店可用库存"]) == 0
        and (
            float(row["连锁仓可用库存"]) > 0
            or service._internal_transfer_on_or_after_cutoff(row["末次内配出时间"])
        )
        for row in store_attention
    )
    warehouse_attention = [row for row in rows if row["关注仓到货"] == "关注到货"]
    assert len(warehouse_attention) == report["warehouse_arrival_attention_rows"]
    assert all(
        row["连锁仓可用库存"] != ""
        and float(row["连锁仓可用库存"]) == 0
        and not (
            row["门店可用库存"] != ""
            and float(row["门店可用库存"]) == 0
            and service._internal_transfer_on_or_after_cutoff(row["末次内配出时间"])
        )
        for row in warehouse_attention
    )
    store_arrived = [row for row in rows if row["门店已到货"] == "门店已到货"]
    assert len(store_arrived) == report["store_arrived_rows"]
    assert all(
        service._internal_transfer_date(row["末次内配出时间"]) is not None
        and float(row["门店可用库存"]) > 0
        and not row["关注门店到货"] and not row["关注仓到货"]
        for row in store_arrived
    )
    assert not any(sum(bool(row[field]) for field in ("门店已到货", "关注门店到货", "关注仓到货")) > 1 for row in rows)
    assert report["no_attention_rows"] == sum(not row["门店已到货"] and not row["关注门店到货"] and not row["关注仓到货"] for row in rows)
    _skus, approval_by_pair, _unresolved, _abnormal, _guangdong_merges = service._sku_city_pairs()
    for row in [item for item in rows if item["过会时间"]][:10]:
        assert row["过会时间"] == approval_by_pair[(row["SKU编码"], row["城市"])]


def test_inventory_filters_sort_and_query_source():
    result = service.inventory_query({"page": ["1"], "page_size": ["20"]})
    # Formal inventory is refreshed over time. Validate the API against the
    # active normalized detail rather than a historical fixed row count.
    assert result["total"] == len(service.load_inventory())
    assert result["options"]["cities"] == service.INVENTORY_CITY_ORDER
    assert result["options"]["reminders"] == service.REMINDER_STATUSES
    assert result["source_excel_parsed"] is False
    assert result["data_source"] == "normalized_inventory_detail"

    combined = service.inventory_query({
        "city": ["上海,北京"],
        "reminder": ["关注门店到货,关注仓到货"],
        "page": ["1"],
        "page_size": ["500"],
    })
    assert combined["filtered"] > 0
    assert all(row["城市"] in {"上海", "北京"} for row in combined["items"])
    assert all(row["关注门店到货"] or row["关注仓到货"] for row in combined["items"])

    sorted_dates = service.inventory_query({"sort": ["approval_asc"], "page_size": ["500"]})["items"]
    visible_dates = [row["过会时间"] for row in sorted_dates if row["过会时间"]]
    assert visible_dates == sorted(visible_dates)

    exported = service.inventory_export_csv({"city": ["上海"]}).decode("utf-8-sig")
    assert exported.splitlines()[0].split(",") == service.HEADERS


def test_inventory_all_rows_and_every_field_typed_sort():
    all_rows = service.inventory_query({"all": ["1"]})
    assert len(all_rows["items"]) == all_rows["filtered"] == len(service.load_inventory())
    assert all_rows["source_excel_parsed"] is False

    for field, field_type in service.SORT_FIELD_TYPES.items():
        for order in ("asc", "desc"):
            result = service.inventory_query({
                "all": ["1"], "sort_field": [field], "sort_order": [order],
            })["items"]
            values = [service._sort_value(row[field], field_type) for row in result]
            first_blank = next((index for index, value in enumerate(values) if value is None), len(values))
            assert all(value is None for value in values[first_blank:]), (field, order, "blank values must be last")
            populated = values[:first_blank]
            expected = sorted(populated, reverse=order == "desc")
            assert populated == expected, (field, order)


def test_attention_priority_is_primary_and_keeps_secondary_sort():
    rows = service.inventory_query({
        "all": ["1"],
        "attention_first": ["1"],
        "sort_field": ["连锁仓可用库存"],
        "sort_order": ["asc"],
    })["items"]
    priorities = [service._attention_priority(row) for row in rows]
    assert priorities == sorted(priorities)
    assert priorities.count(0) == sum(row["门店已到货"] == "门店已到货" for row in rows)
    assert priorities.count(1) == sum(row["关注门店到货"] == "关注到货" for row in rows)
    assert priorities.count(2) == sum(row["关注仓到货"] == "关注到货" for row in rows)
    for priority in (0, 1, 2, 3):
        group = [service._sort_value(row["连锁仓可用库存"], "number") for row in rows if service._attention_priority(row) == priority]
        populated = [value for value in group if value is not None]
        assert populated == sorted(populated)
        assert group[len(populated):] == [None] * (len(group) - len(populated))


def test_approval_month_options_filters_combinations_and_export_are_dynamic():
    rows = service.load_inventory()
    expected_months = sorted({row["过会时间"][:7] for row in rows if row["过会时间"]}, reverse=True)
    unmatched_count = sum(not row["过会时间"] for row in rows)
    expected_options = expected_months + ([service.UNMATCHED_APPROVAL_MONTH] if unmatched_count else [])

    base = service.inventory_query({"all": ["1"]})
    assert base["options"]["approval_months"] == expected_options
    assert base["options"]["approval_months"][:-1] == sorted(expected_months, reverse=True)

    latest = expected_months[0]
    latest_result = service.inventory_query({"all": ["1"], "approval_month": [latest]})
    assert latest_result["filtered"] == sum(row["过会时间"].startswith(latest) for row in rows)
    assert all(row["过会时间"].startswith(latest) for row in latest_result["items"])

    selected = expected_months[:2]
    multi = service.inventory_query({"all": ["1"], "approval_month": selected})
    assert multi["filtered"] == sum(row["过会时间"][:7] in selected for row in rows if row["过会时间"])
    assert {row["过会时间"][:7] for row in multi["items"]} <= set(selected)

    combined = service.inventory_query({
        "all": ["1"], "approval_month": [latest], "city": ["上海"], "reminder": ["关注仓到货"],
    })
    assert all(
        row["过会时间"].startswith(latest) and row["城市"] == "上海" and row["关注仓到货"] == "关注到货"
        for row in combined["items"]
    )

    unmatched = service.inventory_query({"all": ["1"], "approval_month": [service.UNMATCHED_APPROVAL_MONTH]})
    assert unmatched["filtered"] == unmatched_count
    assert all(not row["过会时间"] for row in unmatched["items"])

    exported = service.inventory_export_csv({"approval_month": [latest]}).decode("utf-8-sig").splitlines()
    assert len(exported) - 1 == latest_result["filtered"]

    future_row = dict(rows[0])
    future_row["过会时间"] = "2026-09-03"
    future_cache = service._build_query_cache(rows + [future_row])
    assert future_cache["options"]["approval_months"][0] == "2026-09"
