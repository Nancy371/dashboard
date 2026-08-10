from __future__ import annotations

import csv
import json
import math
import re
import time
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from functools import cmp_to_key
from pathlib import Path
from typing import Any, Iterator
from xml.etree.ElementTree import iterparse
from zipfile import ZipFile

from openpyxl import load_workbook
try:
    from .classification_service import OWNER_SOURCE, SELL_THROUGH_SOURCE, load_mapping
except ImportError:
    from backend.app.services.classification_service import OWNER_SOURCE, SELL_THROUGH_SOURCE, load_mapping

ROOT = Path(__file__).resolve().parents[3]
SOURCE = ROOT / "启用、库存、动销数据" / "总部库存分析t1数据.xlsx"
SKU_TABLE = ROOT / "新品基础数据" / "sku底表.xlsx"
FORMAL_DIR = ROOT / "data-output" / "formal-current"
DETAIL_CSV = FORMAL_DIR / "inventory_detail.csv"
REPORT_JSON = FORMAL_DIR / "inventory_validation.json"
FORMAL_POINTER = ROOT / "data-output" / "formal-current-pointer.json"

HEADERS = ["城市", "SKU编码", "商品名", "一级分类", "二级分类", "品类负责人", "品类采购负责人", "过会时间", "线下商品池经营状态", "即时零售采购员", "连锁仓可用库存",
           "门店可用库存", "启用门店数（不含仓前店）", "28日日均销量", "连锁仓周转天数", "末次内配出时间",
           "门店已到货", "关注门店到货", "关注仓到货"]
REQUIRED_SOURCE_HEADERS = ["药房名称（总部）", "sku", "商品名称", "线下商品池经营状态", "即时零售采购员",
                           "连锁仓可用库存", "门店可用库存", "启用门店数（不含仓前店）", "28日日均销量",
                           "数量周转天数（28天日销）", "末次内配出时间"]
# Incoming inventory extracts occasionally vary only in punctuation/case or
# use an earlier warehouse-stock label.  Keep one canonical internal key so
# downstream inventory and reminder calculations remain unchanged.
SOURCE_HEADER_ALIASES = {
    "药房名称（总部）": ("药房名称（总部）", "药房名称(总部)", "总部药房名称"),
    "sku": ("sku", "SKU", "SKU编码"),
    "商品名称": ("商品名称",),
    "线下商品池经营状态": ("线下商品池经营状态",),
    "即时零售采购员": ("即时零售采购员",),
    "连锁仓可用库存": ("连锁仓可用库存", "仓可用库存", "仓使可用库存"),
    "门店可用库存": ("门店可用库存",),
    "启用门店数（不含仓前店）": ("启用门店数（不含仓前店）", "启用门店数(不含仓前店)"),
    "28日日均销量": ("28日日均销量",),
    "数量周转天数（28天日销）": ("数量周转天数（28天日销）", "数量周转天数(28天日销)"),
    "末次内配出时间": ("末次内配出时间",),
}
WAREHOUSE_CITY = {
    "京东秒送大药房连锁(上海)有限公司": "上海", "京东大药房(北京)有限公司": "北京",
    "长丰京东大药房连锁有限公司": "长丰", "京东秒送大药房连锁(南京)有限公司": "南京",
    "京东秒送大药房(重庆)连锁有限公司": "重庆", "京东大药房(广东)药业连锁有限公司": "广东",
    "京东大药房连锁(湖北)有限公司": "湖北", "成都京东天新医药供应链管理有限公司": "成都",
    "京东秒送大药房连锁(天津)有限公司": "天津", "京东元健大药房(杭州)有限公司": "杭州",
}
EXCLUDED_WAREHOUSE = "京东大药房连锁(江苏)有限公司"
ALL_CITIES = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
INVENTORY_CITY_ORDER = ["上海", "北京", "南京", "天津", "广东", "成都", "杭州", "湖北", "重庆", "长丰"]
REMINDER_STATUSES = ["门店已到货", "关注门店到货", "关注仓到货", "无需关注"]
UNMATCHED_APPROVAL_MONTH = "__unmatched_approval_month__"
INTERNAL_TRANSFER_ATTENTION_CUTOFF = date(2026, 7, 1)


def normalize_sku(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if not text or text.lower() in {"nan", "none", "null"}:
        return ""
    if re.fullmatch(r"[+-]?\d+", text):
        return text.lstrip("+")
    try:
        if re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?", text):
            number = Decimal(text)
            if number == number.to_integral_value():
                return format(number.quantize(Decimal(1)), "f")
    except InvalidOperation:
        pass
    return text


def _clean_text(value: Any) -> str:
    text = unicodedata.normalize("NFKC", str(value or ""))
    return re.sub(r"[\s\u200b-\u200f\u202a-\u202e\u2060\ufeff]+", "", text).strip()


def _scope_cities(value: Any) -> set[str]:
    text = _clean_text(value)
    if not text:
        return set()
    if "全国" in text:
        cities = set(ALL_CITIES)
        if any(x in text for x in ("除", "剔", "不含")):
            for city in ALL_CITIES:
                aliases = [city]
                if city == "湖北": aliases.append("武汉")
                if any(alias in text for alias in aliases): cities.discard(city)
        return cities
    cities: set[str] = set()
    if "广深" in text or "广东" in text:
        cities.update(("广州", "深圳"))
    aliases = {"武汉": "湖北", "武汉市": "湖北", "湖北省": "湖北"}
    for city in ALL_CITIES:
        if city in text: cities.add(city)
    for alias, city in aliases.items():
        if alias in text: cities.add(city)
    return cities


def _inventory_city(city: str) -> str:
    return "广东" if city in {"广州", "深圳"} else ("湖北" if city in {"武汉", "湖北"} else city)


def _approval_date(value: Any) -> tuple[str, datetime | None, bool]:
    """复用正式新品数据的日期语义：有效日期规范为 YYYY-MM-DD，空值保持空白。"""
    if value is None or value == "":
        return "", None, False
    if isinstance(value, datetime):
        parsed = value
    elif isinstance(value, date):
        parsed = datetime.combine(value, datetime.min.time())
    else:
        text = str(value).strip()
        if not text or text.lower() in {"nan", "none", "null", "nat"}:
            return "", None, False
        try:
            if re.fullmatch(r"\d+(?:\.\d+)?", text):
                parsed = datetime(1899, 12, 30) + timedelta(days=float(text))
            else:
                parsed = datetime.fromisoformat(text.replace("Z", "+00:00")).replace(tzinfo=None)
        except (ValueError, OverflowError):
            return "", None, True
    return parsed.strftime("%Y-%m-%d"), parsed, False


def _sku_city_pairs() -> tuple[set[str], dict[tuple[str, str], str], list[str], int, int]:
    """按正式新品数据规则展开城市×SKU，并以最早有效过会时间去重。"""
    wb = load_workbook(SKU_TABLE, read_only=True, data_only=True)
    ws = wb.active
    rows = ws.iter_rows(values_only=True)
    headers = [str(x or "").strip() for x in next(rows)]
    sku_i = headers.index("编码")
    scope_i = headers.index("城市（标准化）")
    approval_i = headers.index("过会时间")
    skus: set[str] = set()
    selected: dict[tuple[str, str], tuple[tuple[bool, datetime, int], str]] = {}
    unresolved: list[str] = []
    abnormal_date_count = 0
    guangdong_pair_occurrences: Counter[tuple[str, str]] = Counter()
    for source_row, row in enumerate(rows, 2):
        sku = normalize_sku(row[sku_i] if sku_i < len(row) else None)
        if not sku: continue
        skus.add(sku)
        scope = row[scope_i] if scope_i < len(row) else ""
        cities = _scope_cities(scope)
        if not cities:
            unresolved.append(str(scope or ""))
        approval, parsed, abnormal = _approval_date(row[approval_i] if approval_i < len(row) else None)
        abnormal_date_count += int(abnormal)
        for city in cities:
            key = (sku, _inventory_city(city))
            if key[1] == "广东":
                guangdong_pair_occurrences[key] += 1
            sort_key = (parsed is None, parsed or datetime.max, source_row)
            if key not in selected or sort_key < selected[key][0]:
                selected[key] = (sort_key, approval)
    wb.close()
    approval_by_pair = {key: value[1] for key, value in selected.items()}
    guangdong_duplicate_merges = sum(max(0, count - 1) for count in guangdong_pair_occurrences.values())
    return skus, approval_by_pair, sorted(set(unresolved)), abnormal_date_count, guangdong_duplicate_merges


def _cell_value(cell, shared_strings: list[str] | None = None) -> Any:
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    if cell.get("t") == "inlineStr":
        return "".join(t.text or "" for t in cell.iter(ns + "t"))
    value = cell.find(ns + "v")
    if value is None:
        return ""
    if cell.get("t") == "s" and shared_strings is not None:
        try:
            return shared_strings[int(value.text or "")]
        except (IndexError, ValueError):
            return ""
    return value.text


def _header_key(value: Any) -> str:
    return _clean_text(value).casefold()


def _canonical_source_header(value: Any) -> str | None:
    key = _header_key(value)
    for canonical, aliases in SOURCE_HEADER_ALIASES.items():
        if key in {_header_key(alias) for alias in aliases}:
            return canonical
    return None


def _load_shared_strings(zf: ZipFile) -> list[str]:
    """Read XLSX shared strings so header detection works for standard exports."""
    path = "xl/sharedStrings.xml"
    if path not in zf.namelist():
        return []
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    values: list[str] = []
    with zf.open(path) as stream:
        for _, elem in iterparse(stream, events=("end",)):
            if elem.tag == ns + "si":
                values.append("".join(t.text or "" for t in elem.iter(ns + "t")))
                elem.clear()
    return values


def _inventory_sheet_name_matches(name: str) -> bool:
    """Accept the standard inventory sheet name with an optional timestamp suffix."""
    normalized = _clean_text(name).casefold()
    return bool(re.fullmatch(r"总部库存分析t1数据(?:[_-]?\d{8,})?", normalized))


def _sheet_rows(path: Path, *, include_diagnostics: bool = False) -> tuple[Any, ...]:
    zf = ZipFile(path)
    workbook = load_workbook(path, read_only=True, data_only=True)
    sheets = [(sheet.title, sheet._worksheet_path) for sheet in workbook.worksheets]
    workbook.close()
    candidates: list[tuple[str, str, dict[str, str]]] = []
    diagnostics: list[dict[str, Any]] = []
    shared_strings = _load_shared_strings(zf)
    for name, xml_name in sheets:
        if xml_name not in zf.namelist(): continue
        with zf.open(xml_name) as stream:
            for _, elem in iterparse(stream, events=("end",)):
                if elem.tag.endswith("}row"):
                    headers = {}
                    for cell in elem:
                        if not cell.tag.endswith("}c"): continue
                        ref = cell.get("r", "")
                        col = re.match(r"[A-Z]+", ref)
                        if col: headers[col.group()] = str(_cell_value(cell, shared_strings)).strip()
                    elem.clear()
                    if len(headers) >= 2:
                        matched_aliases = {
                            canonical: value for value in headers.values()
                            if (canonical := _canonical_source_header(value)) is not None
                        }
                        canonical_headers = set(matched_aliases)
                        missing = [header for header in REQUIRED_SOURCE_HEADERS if header not in canonical_headers]
                        name_matches = _inventory_sheet_name_matches(name)
                        diagnostics.append({
                            "name": name,
                            "name_matches": name_matches,
                            "header_count": len(headers),
                            "headers_first_20": list(headers.values())[:20],
                            "normalized_headers_first_20": [_header_key(value) for value in list(headers.values())[:20]],
                            "missing": missing,
                            "matched_aliases": matched_aliases,
                        })
                        if name_matches and not missing:
                            candidates.append((name, xml_name, headers))
                        break
    if len(candidates) != 1:
        zf.close()
        details = "; ".join(
            f"{item['name']}（名称{'匹配' if item['name_matches'] else '不匹配'}，"
            f"缺少：{'、'.join(item['missing']) if item['missing'] else '无'}）"
            for item in diagnostics
        ) or "未读取到第1行表头"
        raise ValueError(
            f"无法唯一识别库存数据sheet，命中{len(candidates)}个。"
            f"要求：Sheet名称匹配“总部库存分析t1数据”或其时间戳后缀，"
            f"且包含字段：{'、'.join(REQUIRED_SOURCE_HEADERS)}。"
            f"逐Sheet诊断：{details}"
        )
    sheet_name, xml_name, header_by_col = candidates[0]
    wanted = {
        col: canonical for col, header in header_by_col.items()
        if (canonical := _canonical_source_header(header)) is not None
    }

    def iterator():
        try:
            with zf.open(xml_name) as stream:
                for _, elem in iterparse(stream, events=("end",)):
                    if not elem.tag.endswith("}row"): continue
                    if elem.get("r") == "1":
                        elem.clear(); continue
                    record = {}
                    for cell in elem:
                        if not cell.tag.endswith("}c"): continue
                        ref = cell.get("r", "")
                        col_match = re.match(r"[A-Z]+", ref)
                        if col_match and col_match.group() in wanted:
                            record[wanted[col_match.group()]] = _cell_value(cell, shared_strings)
                    elem.clear()
                    if record: yield record
        finally:
            zf.close()
    sheet_diagnostics = {
        "shared_strings_parsed": bool(shared_strings),
        "shared_string_count": len(shared_strings),
        "required_fields": REQUIRED_SOURCE_HEADERS,
        "sheet_name_rule": "总部库存分析t1数据，可选 _ 或 - 时间戳后缀（至少8位）",
        "sheets": diagnostics,
        "candidate_count": len(candidates),
    }
    if include_diagnostics:
        return sheet_name, iterator(), sheet_diagnostics
    return sheet_name, iterator()


def _number(value: Any) -> float | None:
    text = str(value or "").replace(",", "").strip()
    if not text: return None
    try:
        n = float(text)
        return n if math.isfinite(n) else None
    except ValueError:
        return None


def _date(value: Any) -> str:
    text = str(value or "").strip()
    if not text: return ""
    try:
        if re.fullmatch(r"\d+(?:\.\d+)?", text):
            return (datetime(1899, 12, 30) + timedelta(days=float(text))).strftime("%Y-%m-%d %H:%M:%S")
        return datetime.fromisoformat(text.replace("Z", "+00:00")).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return text


def _internal_transfer_date(value: Any) -> date | None:
    """Return a real parsed internal-transfer date; blanks and malformed values stay unknown."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    elif isinstance(value, date):
        return value
    else:
        text = str(value).strip()
        if not text or text.lower() in {"nan", "none", "null", "nat"}:
            return None
        try:
            if re.fullmatch(r"\d+(?:\.\d+)?", text):
                return (datetime(1899, 12, 30) + timedelta(days=float(text))).date()
            else:
                return datetime.fromisoformat(text.replace("Z", "+00:00")).date()
        except (ValueError, OverflowError):
            return None


def _internal_transfer_on_or_after_cutoff(value: Any) -> bool:
    """Only a parsed date on/after the existing cutoff satisfies the legacy reminder rule."""
    parsed = _internal_transfer_date(value)
    return parsed is not None and parsed >= INTERNAL_TRANSFER_ATTENTION_CUTOFF


def _arrival_fields(chain: float | None, store: float | None, last_internal_transfer: Any = None) -> tuple[str, str, str]:
    """Calculate mutually exclusive arrival states in business priority order."""
    if (
        _internal_transfer_date(last_internal_transfer) is not None
        and store is not None and store > 0
    ):
        return "门店已到货", "", ""
    recent_internal_transfer = _internal_transfer_on_or_after_cutoff(last_internal_transfer)
    store_attention_condition = store is not None and store == 0 and (
        (chain is not None and chain > 0) or recent_internal_transfer
    )
    # Store attention has priority. The recent-transfer special case must not also
    # enter warehouse attention when both inventories are exactly zero.
    warehouse_excluded = store is not None and store == 0 and recent_internal_transfer
    store_attention = "关注到货" if store_attention_condition else ""
    warehouse_attention = "关注到货" if chain is not None and chain == 0 and not warehouse_excluded else ""
    return "", store_attention, warehouse_attention


def build_inventory_detail(output_csv: Path = DETAIL_CSV, report_path: Path = REPORT_JSON) -> dict[str, Any]:
    if not SOURCE.exists(): raise FileNotFoundError(str(SOURCE))
    allowed_skus, approval_by_pair, unresolved_scopes, abnormal_date_count, guangdong_duplicate_merges = _sku_city_pairs()
    category_mapping = load_mapping()
    allowed_pairs = set(approval_by_pair)
    sheet_name, rows, sheet_diagnostics = _sheet_rows(SOURCE, include_diagnostics=True)
    raw_count = excluded_count = matched_sku_count = 0
    unmapped = Counter()
    unmatched_skus: set[str] = set()
    selected: dict[tuple[str, str], dict[str, Any]] = {}
    conflicts: list[dict[str, Any]] = []
    abnormal_skus: set[str] = set()
    for source_row, raw in enumerate(rows, 2):
        raw_count += 1
        warehouse = _clean_text(raw.get("药房名称（总部）"))
        if warehouse == EXCLUDED_WAREHOUSE:
            excluded_count += 1; continue
        city = WAREHOUSE_CITY.get(warehouse)
        if not city:
            unmapped[warehouse or "（空白）"] += 1; continue
        sku = normalize_sku(raw.get("sku"))
        if not sku:
            abnormal_skus.add(f"第{source_row}行空白SKU"); continue
        if re.search(r"[Ee][+-]?\d+", sku) or "." in sku:
            abnormal_skus.add(sku)
        if sku not in allowed_skus:
            unmatched_skus.add(sku); continue
        matched_sku_count += 1
        if (sku, city) not in allowed_pairs: continue
        chain = _number(raw.get("连锁仓可用库存"))
        store = _number(raw.get("门店可用库存"))
        last_internal_transfer = raw.get("末次内配出时间")
        store_arrived, store_attention, warehouse_attention = _arrival_fields(chain, store, last_internal_transfer)
        category = category_mapping.lookup(sku)
        record = {
            "城市": city, "SKU编码": sku, "商品名": str(raw.get("商品名称") or "").strip(),
            "一级分类": category.first_category, "二级分类": category.second_category, "品类负责人": category.category_owner, "品类采购负责人": category.category_purchase_owner,
            "过会时间": approval_by_pair.get((sku, city), ""),
            "线下商品池经营状态": str(raw.get("线下商品池经营状态") or "").strip(),
            "即时零售采购员": str(raw.get("即时零售采购员") or "").strip(),
            "连锁仓可用库存": chain, "门店可用库存": store,
            "启用门店数（不含仓前店）": _number(raw.get("启用门店数（不含仓前店）")),
            "28日日均销量": _number(raw.get("28日日均销量")),
            "连锁仓周转天数": _number(raw.get("数量周转天数（28天日销）")),
            "末次内配出时间": _date(last_internal_transfer),
            "门店已到货": store_arrived, "关注门店到货": store_attention, "关注仓到货": warehouse_attention,
        }
        key = (city, sku)
        if key in selected and selected[key] != record:
            conflicts.append({"城市": city, "SKU编码": sku, "原记录": selected[key], "冲突记录": record})
        else:
            selected[key] = record
    blocking = bool(unmapped or conflicts or raw_count < 2)
    report = {
        "source_path": str(SOURCE.resolve()), "source_sheet": sheet_name,
        "source_sheet_diagnostics": sheet_diagnostics,
        "source_dimension_compatibility": "忽略错误dimension ref，流式解析worksheet XML实际row/cell",
        "raw_rows": raw_count, "excluded_headquarters_rows": excluded_count,
        "rows_after_headquarters_exclusion": raw_count - excluded_count, "matched_new_sku_rows": matched_sku_count,
        "final_rows": len(selected), "unmatched_new_sku_count": len(unmatched_skus),
        "unmapped_warehouses": dict(unmapped), "duplicate_city_sku_count": len(conflicts),
        "conflicts": conflicts[:100], "abnormal_skus": sorted(abnormal_skus)[:100], "unresolved_sku_scopes": unresolved_scopes,
        "approval_date_matched_rows": sum(bool(r["过会时间"]) for r in selected.values()),
        "approval_date_unmatched_rows": sum(not r["过会时间"] for r in selected.values()),
        "store_arrived_rows": sum(r["门店已到货"] == "门店已到货" for r in selected.values()),
        "store_arrival_attention_rows": sum(r["关注门店到货"] == "关注到货" for r in selected.values()),
        "warehouse_arrival_attention_rows": sum(r["关注仓到货"] == "关注到货" for r in selected.values()),
        "no_attention_rows": sum(not r["门店已到货"] and not r["关注门店到货"] and not r["关注仓到货"] for r in selected.values()),
        "guangdong_duplicate_merge_count": guangdong_duplicate_merges,
        "abnormal_date_count": abnormal_date_count,
        "city_counts": dict(sorted(Counter(r["城市"] for r in selected.values()).items())), "blocking": blocking,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
    }
    if blocking:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        raise ValueError("库存数据关键校验失败，未覆盖正式库存明细")
    output_csv.parent.mkdir(parents=True, exist_ok=True)
    temp = output_csv.with_suffix(".tmp")
    with temp.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=HEADERS)
        writer.writeheader(); writer.writerows(selected.values())
    temp.replace(output_csv)
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return report


_cache: tuple[tuple[float, float, float], dict[str, Any]] | None = None

SORT_FIELD_TYPES = {
    "城市": "text",
    "SKU编码": "sku",
    "商品名": "text",
    "一级分类": "text",
    "二级分类": "text",
    "品类负责人": "text", "品类采购负责人": "text",
    "过会时间": "date",
    "线下商品池经营状态": "text",
    "即时零售采购员": "text",
    "连锁仓可用库存": "number",
    "门店可用库存": "number",
    "启用门店数（不含仓前店）": "number",
    "28日日均销量": "number",
    "连锁仓周转天数": "number",
    "末次内配出时间": "datetime",
    "门店已到货": "text",
    "关注门店到货": "text",
    "关注仓到货": "text",
}


def _build_query_cache(rows: list[dict[str, str]]) -> dict[str, Any]:
    indexes: dict[str, defaultdict[str, set[int]]] = {
        field: defaultdict(set) for field in ("城市", "线下商品池经营状态", "即时零售采购员", "一级分类", "二级分类", "品类负责人", "品类采购负责人")
    }
    reminder_indexes: defaultdict[str, set[int]] = defaultdict(set)
    approval_month_indexes: defaultdict[str, set[int]] = defaultdict(set)
    haystacks: list[str] = []
    for index, row in enumerate(rows):
        row.setdefault("门店已到货", "")
        for field, field_index in indexes.items():
            field_index[row.get(field, "").strip()].add(index)
        if row.get("关注门店到货") == "关注到货":
            reminder_indexes["关注门店到货"].add(index)
        if row.get("关注仓到货") == "关注到货":
            reminder_indexes["关注仓到货"].add(index)
        if row.get("门店已到货") == "门店已到货":
            reminder_indexes["门店已到货"].add(index)
        if not row.get("门店已到货") and not row.get("关注门店到货") and not row.get("关注仓到货"):
            reminder_indexes["无需关注"].add(index)
        approval_month_indexes[_approval_month_key(row.get("过会时间"))].add(index)
        haystacks.append(" ".join(str(row.get(k, "")) for k in ("城市", "SKU编码", "商品名", "一级分类", "二级分类", "品类负责人", "品类采购负责人", "即时零售采购员")).lower())
    city_values = set(indexes["城市"])
    return {
        "rows": rows,
        "indexes": indexes,
        "reminder_indexes": reminder_indexes,
        "approval_month_indexes": approval_month_indexes,
        "haystacks": haystacks,
        "options": {
            "cities": [city for city in INVENTORY_CITY_ORDER if city in city_values],
            "statuses": sorted(value for value in indexes["线下商品池经营状态"] if value),
            "purchasers": sorted(value for value in indexes["即时零售采购员"] if value),
            "first_categories": sorted(value for value in indexes["一级分类"] if value) + (["未匹配"] if "" in indexes["一级分类"] else []),
            "second_categories": sorted(value for value in indexes["二级分类"] if value) + (["未匹配"] if "" in indexes["二级分类"] else []),
            "category_owners": sorted(value for value in indexes["品类负责人"] if value) + (["未匹配"] if "" in indexes["品类负责人"] else []),
            "category_purchase_owners": sorted(value for value in indexes["品类采购负责人"] if value),
            "reminders": REMINDER_STATUSES,
            "approval_months": sorted(
                (value for value in approval_month_indexes if value != UNMATCHED_APPROVAL_MONTH), reverse=True,
            ) + ([UNMATCHED_APPROVAL_MONTH] if approval_month_indexes.get(UNMATCHED_APPROVAL_MONTH) else []),
        },
    }


def _load_query_cache() -> dict[str, Any]:
    global _cache
    detail_path = DETAIL_CSV
    try:
        pointer = json.loads(FORMAL_POINTER.read_text(encoding="utf-8")) if FORMAL_POINTER.exists() else {}
        active_dir = str(pointer.get("active_dir") or "").strip()
        if active_dir:
            candidate = ROOT / active_dir / "inventory_detail.csv"
            if candidate.exists():
                detail_path = candidate
    except (OSError, ValueError, json.JSONDecodeError):
        pass
    if not detail_path.exists():
        return _build_query_cache([])
    stamp = (detail_path.stat().st_mtime, SELL_THROUGH_SOURCE.stat().st_mtime, OWNER_SOURCE.stat().st_mtime)
    if _cache and _cache[0] == stamp:
        return _cache[1]
    with detail_path.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    # Existing formal inventory files remain untouched until a user-approved
    # regeneration, while the API still derives the three display fields from
    # the same shared mapping used by the next generated file.
    category_mapping = load_mapping()
    for row in rows:
        category = category_mapping.lookup(row.get("SKU编码"))
        row["一级分类"] = category.first_category
        row["二级分类"] = category.second_category
        row["品类负责人"] = category.category_owner
        row["品类采购负责人"] = category.category_purchase_owner
        # Older formal files used the same semantic field under this former
        # display header.  Remove it from the API/export row after enriching so
        # the new header is the sole visible category-owner field.
        row.pop("采购品类负责人", None)
        # Formal files and snapshots can have been generated under an older
        # reminder rule. Recalculate the mutually-exclusive display fields at
        # read time so startup, cache rebuild, rollback, API, and export use
        # the same current rule without mutating the stored source artifact.
        store_arrived, store_attention, warehouse_attention = _arrival_fields(
            _number(row.get("连锁仓可用库存")),
            _number(row.get("门店可用库存")),
            row.get("末次内配出时间"),
        )
        row["门店已到货"] = store_arrived
        row["关注门店到货"] = store_attention
        row["关注仓到货"] = warehouse_attention
    cache = _build_query_cache(rows)
    _cache = (stamp, cache)
    return cache


def load_inventory() -> list[dict[str, str]]:
    return _load_query_cache()["rows"]


def _approval_month_key(value: Any) -> str:
    text = str(value or "").strip()
    if re.fullmatch(r"\d{4}-(0[1-9]|1[0-2])-\d{2}", text):
        return text[:7]
    return UNMATCHED_APPROVAL_MONTH


def _sort_value(value: Any, field_type: str) -> Any | None:
    text = str(value or "").strip()
    if not text:
        return None
    if field_type == "number":
        try:
            return Decimal(text)
        except InvalidOperation:
            return None
    if field_type == "sku":
        return (len(text), text) if text.isdigit() else (10_000, unicodedata.normalize("NFKC", text).casefold())
    if field_type in {"date", "datetime"}:
        try:
            datetime.fromisoformat(text.replace("Z", "+00:00"))
        except ValueError:
            return None
        return text
    return unicodedata.normalize("NFKC", text).casefold()


def _attention_priority(row: dict[str, str]) -> int:
    if row.get("门店已到货") == "门店已到货":
        return 0
    if row.get("关注门店到货") == "关注到货":
        return 1
    if row.get("关注仓到货") == "关注到货":
        return 2
    return 3


def _sort_rows(rows: list[dict[str, str]], field: str, order: str, attention_first: bool) -> list[dict[str, str]]:
    field_type = SORT_FIELD_TYPES.get(field)
    direction = -1 if order == "desc" else 1

    def compare(left: dict[str, str], right: dict[str, str]) -> int:
        if attention_first:
            priority_result = _attention_priority(left) - _attention_priority(right)
            if priority_result:
                return priority_result
        if not field_type or order not in {"asc", "desc"}:
            return 0
        left_value = _sort_value(left.get(field), field_type)
        right_value = _sort_value(right.get(field), field_type)
        if left_value is None and right_value is None:
            return 0
        if left_value is None:
            return 1
        if right_value is None:
            return -1
        result = (left_value > right_value) - (left_value < right_value)
        return result * direction

    return sorted(rows, key=cmp_to_key(compare))


def inventory_query(query: dict[str, list[str]]) -> dict[str, Any]:
    started = time.perf_counter()
    cache = _load_query_cache()
    rows = cache["rows"]
    total = len(rows)
    def raw(name: str) -> str: return (query.get(name, [""])[0] or "").strip()
    def q(name: str) -> str: return (query.get(name, [""])[0] or "").strip().lower()
    keyword, sku, product = q("keyword"), q("sku"), q("product")
    cities = set(x for v in query.get("city", []) for x in v.split(",") if x)
    statuses = set(x for v in query.get("status", []) for x in v.split(",") if x)
    purchasers = set(x for v in query.get("purchaser", []) for x in v.split(",") if x)
    first_categories = set(x for v in query.get("first_category", []) for x in v.split(",") if x)
    second_categories = set(x for v in query.get("second_category", []) for x in v.split(",") if x)
    category_owners = set(x for v in query.get("category_owner", []) for x in v.split(",") if x)
    reminders = set(x for v in query.get("reminder", []) for x in v.split(",") if x)
    approval_months = set(x for v in query.get("approval_month", []) for x in v.split(",") if x)
    candidate_ids = set(range(total))
    category_purchase_owners = set(x for v in query.get("category_purchase_owner", []) for x in v.split(",") if x)
    for field, values in (("城市", cities), ("线下商品池经营状态", statuses), ("即时零售采购员", purchasers), ("一级分类", first_categories), ("二级分类", second_categories), ("品类负责人", category_owners), ("品类采购负责人", category_purchase_owners)):
        if values:
            matching: set[int] = set()
            for value in values:
                if value == "未匹配":
                    matching.update(cache["indexes"][field].get("", set()))
                else:
                    matching.update(cache["indexes"][field].get(value, set()))
            candidate_ids.intersection_update(matching)
    if reminders:
        matching = set()
        for value in reminders:
            matching.update(cache["reminder_indexes"].get(value, set()))
        candidate_ids.intersection_update(matching)
    if approval_months:
        matching = set()
        for value in approval_months:
            matching.update(cache["approval_month_indexes"].get(value, set()))
        candidate_ids.intersection_update(matching)
    filtered = []
    for row_index in sorted(candidate_ids):
        row = rows[row_index]
        if keyword and keyword not in cache["haystacks"][row_index]: continue
        if sku and sku not in row.get("SKU编码", "").lower(): continue
        if product and product not in row.get("商品名", "").lower(): continue
        filtered.append(row)
    sort = q("sort")
    sort_field, sort_order = raw("sort_field"), q("sort_order")
    attention_first = q("attention_first") in {"1", "true", "yes"} or sort == "reminder"
    if not sort_field and sort in {"approval_asc", "approval_desc"}:
        sort_field, sort_order = "过会时间", sort.removeprefix("approval_")
    filtered = _sort_rows(filtered, sort_field, sort_order, attention_first)
    page = max(1, int(q("page") or 1)); page_size = min(5000, max(10, int(q("page_size") or 50)))
    return_all = q("all") in {"1", "true", "yes"}
    if return_all:
        page, page_size = 1, max(1, len(filtered))
    start = (page - 1) * page_size
    elapsed_ms = (time.perf_counter() - started) * 1000
    return {"items": filtered[start:start + page_size], "page": page, "page_size": page_size,
            "filtered": len(filtered), "total": total, "pages": max(1, math.ceil(len(filtered) / page_size)),
            "options": cache["options"], "query_ms": round(elapsed_ms, 3),
            "data_source": "normalized_inventory_detail", "source_excel_parsed": False}


def inventory_export_csv(query: dict[str, list[str]]) -> bytes:
    export_query = {key: list(value) for key, value in query.items()}
    export_query["page"] = ["1"]
    export_query["page_size"] = ["500"]
    first = inventory_query(export_query)
    rows = list(first["items"])
    for page in range(2, first["pages"] + 1):
        export_query["page"] = [str(page)]
        rows.extend(inventory_query(export_query)["items"])
    import io
    stream = io.StringIO()
    writer = csv.DictWriter(stream, fieldnames=HEADERS)
    writer.writeheader(); writer.writerows(rows)
    return ("\ufeff" + stream.getvalue()).encode("utf-8")
