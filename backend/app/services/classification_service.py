"""Shared SKU-to-category enrichment for the new-product dashboard.

Both dashboard detail endpoints consume this module so a SKU can never acquire
different category values in the sales and inventory views.
"""
from __future__ import annotations

import csv
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[3]
SELL_THROUGH_SOURCE = ROOT / "启用、库存、动销数据" / "新品动销率.csv"
# Keep the fallback source explicit.  It currently resolves to the same
# authoritative extract as the historic category feed, but is deliberately
# loaded independently so the fallback is applied only to missing categories.
FALLBACK_CATEGORY_SOURCE = ROOT / "启用、库存、动销数据" / "新品动销率.csv"
# This is deliberately separate from the submitting purchaser field.  The
# workbook is the authoritative source for the procurement-category owner.
PROCUREMENT_OWNER_SOURCE = ROOT / "新品基础数据" / "采购分工表.xlsx"
BUSINESS_OWNER_SOURCE = ROOT / "新品基础数据" / "商品部人员分工表.xlsx"
# Compatibility alias: inventory_service imports this name to cache the source
# modification time.  Do not point it to the legacy 商品部人员分工表.xlsx.
OWNER_SOURCE = PROCUREMENT_OWNER_SOURCE
CATEGORY_OWNER_EXCEPTION_HEADERS = ("SKU", "商品名称", "一级类目", "二级类目", "实际匹配类目", "异常原因")


def normalize_text(value: Any) -> str:
    """Exact-match key: normalize whitespace/width only; do not fuzzy-match."""
    text = unicodedata.normalize("NFKC", str(value or ""))
    return re.sub(r"[\s\u200b-\u200f\u202a-\u202e\u2060\ufeff]+", "", text).strip()


def normalize_sku(value: Any) -> str:
    text = str(value or "").strip()
    if not text or text.casefold() in {"nan", "none", "null"}:
        return ""
    # Preserve genuine text codes (including leading zeroes), while accepting
    # Excel numeric/scientific rendering without a trailing .0.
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


@dataclass(frozen=True)
class CategoryResult:
    first_category: str = ""
    second_category: str = ""
    # Existing business-owner field.  It must remain independent of the new
    # category procurement owner.
    category_owner: str = ""
    category_purchase_owner: str = ""
    status: str = "未匹配分类"
    reason: str = ""


class CategoryMapping:
    def __init__(self, sku_categories: dict[str, CategoryResult], category_conflicts: dict[str, list[tuple[str, str]]], owner_map: dict[str, str], owner_conflicts: dict[str, list[str]], blank_owner_keys: set[str] | None = None, fallback_sku_categories: dict[str, CategoryResult] | None = None, fallback_category_conflicts: dict[str, list[tuple[str, str]]] | None = None, business_owner_map: dict[str, str] | None = None, business_owner_conflicts: dict[str, list[str]] | None = None):
        self.sku_categories = sku_categories
        self.category_conflicts = category_conflicts
        self.owner_map = owner_map
        self.owner_conflicts = owner_conflicts
        self.blank_owner_keys = blank_owner_keys or set()
        self.fallback_sku_categories = fallback_sku_categories or {}
        self.fallback_category_conflicts = fallback_category_conflicts or {}
        # Backward compatibility for direct callers that previously supplied
        # only one owner map; production passes the independent business map.
        self.business_owner_map = business_owner_map if business_owner_map is not None else owner_map
        self.business_owner_conflicts = business_owner_conflicts or {}

    def _category_with_fallback(self, key: str) -> CategoryResult | None:
        """Use 新品动销率 only to fill absent category values, never replace them."""
        if key in self.category_conflicts:
            return None
        category = self.sku_categories.get(key)
        fallback = None if key in self.fallback_category_conflicts else self.fallback_sku_categories.get(key)
        if not category:
            return fallback
        if not fallback:
            return category
        first = category.first_category or fallback.first_category
        second = category.second_category or fallback.second_category
        return CategoryResult(first, second)

    def lookup(self, sku: Any) -> CategoryResult:
        key = normalize_sku(sku)
        if not key:
            return CategoryResult(reason="SKU编码为空")
        if key in self.category_conflicts:
            return CategoryResult(status="待核对", reason="同一SKU出现一级或二级类目冲突")
        category = self._category_with_fallback(key)
        if not category:
            return CategoryResult(reason="SKU未在类目源中找到")
        first_key = normalize_text(category.first_category)
        match_key = ("second:" + normalize_text(category.second_category)) if first_key == normalize_text("中西成药") else ("first:" + first_key)
        business_owner = "" if match_key in self.business_owner_conflicts else self.business_owner_map.get(match_key, "")
        if not first_key:
            return CategoryResult(category.first_category, category.second_category, business_owner, "", "待核对", "一级类目为空")
        if first_key == normalize_text("中西成药") and not normalize_text(category.second_category):
            return CategoryResult(category.first_category, category.second_category, business_owner, "", "待核对", "中西成药SKU的二级类目为空")
        if match_key in self.owner_conflicts:
            return CategoryResult(category.first_category, category.second_category, business_owner, "", "待核对", "同一标准化品类出现多个负责人")
        if match_key in self.blank_owner_keys:
            return CategoryResult(category.first_category, category.second_category, business_owner, "", "待核对", "采购分工表存在空白负责人")
        purchase_owner = self.owner_map.get(match_key, "")
        return CategoryResult(category.first_category, category.second_category, business_owner, purchase_owner, "已匹配" if purchase_owner else "负责人未匹配", "" if purchase_owner else "类目未在采购分工表中找到")


def _read_csv_rows(path: Path):
    last_error = None
    for encoding in ("utf-8-sig", "gb18030"):
        try:
            with path.open(encoding=encoding, newline="") as stream:
                yield from csv.DictReader(stream)
            return
        except UnicodeDecodeError as error:
            last_error = error
    raise last_error or ValueError(f"无法读取 {path}")


def _category_rows_from_sell_through(path: Path) -> tuple[dict[str, CategoryResult], dict[str, list[tuple[str, str]]]]:
    """Read 商品编码 + E/F categories with header recognition, not column offsets."""
    rows = list(_read_csv_rows(path))
    if not rows:
        return {}, {}
    headers = list(rows[0])
    sku_header = next((header for header in headers if normalize_text(header) in {normalize_text("商品编码"), normalize_text("SKU编码"), normalize_text("sku")}), None)
    first_header = next((header for header in headers if normalize_text(header) == normalize_text("即时零售_商品一级分类名称")), None)
    second_header = next((header for header in headers if normalize_text(header) == normalize_text("即时零售_商品二级分类名称")), None)
    if not sku_header or not first_header or not second_header:
        raise ValueError("新品动销率缺少SKU编码、一级类目或二级类目字段")
    categories: dict[str, set[tuple[str, str]]] = defaultdict(set)
    for row in rows:
        sku = normalize_sku(row.get(sku_header))
        if sku:
            categories[sku].add((str(row.get(first_header) or "").strip(), str(row.get(second_header) or "").strip()))
    return (
        {sku: CategoryResult(*next(iter(values))) for sku, values in categories.items() if len(values) == 1},
        {sku: sorted(values) for sku, values in categories.items() if len(values) > 1},
    )


def _header_index(headers: list[Any], required: str) -> int:
    """Find a workbook field by normalized header text, never by column index."""
    target = normalize_text(required)
    for index, header in enumerate(headers):
        if normalize_text(header) == target:
            return index
    raise ValueError(f"采购分工表缺少字段：{required}")


def _load_business_owner_mapping() -> tuple[dict[str, str], dict[str, list[str]]]:
    """Restore the independent legacy 品类负责人 mapping unchanged."""
    owners: dict[str, set[str]] = defaultdict(set)
    workbook = load_workbook(BUSINESS_OWNER_SOURCE, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = list(next(rows))
        first_i = _header_index(headers, "一级类目")
        second_i = _header_index(headers, "二级类目")
        owner_i = _header_index(headers, "品类负责人")
        inherited_first = ""
        for row in rows:
            first = str(row[first_i] or "").strip() if first_i < len(row) else ""
            second = str(row[second_i] or "").strip() if second_i < len(row) else ""
            owner = str(row[owner_i] or "").strip() if owner_i < len(row) else ""
            inherited_first = first or inherited_first
            if not owner:
                continue
            if inherited_first and normalize_text(inherited_first) != normalize_text("中西成药"):
                owners["first:" + normalize_text(inherited_first)].add(owner)
            if second:
                owners["second:" + normalize_text(second)].add(owner)
    finally:
        workbook.close()
    conflicts = {key: sorted(values) for key, values in owners.items() if len(values) > 1}
    return ({key: next(iter(values)) for key, values in owners.items() if len(values) == 1}, conflicts)


def load_mapping() -> CategoryMapping:
    sku_categories, conflicts = _category_rows_from_sell_through(SELL_THROUGH_SOURCE)
    fallback_sku_categories, fallback_conflicts = _category_rows_from_sell_through(FALLBACK_CATEGORY_SOURCE)

    owners: dict[str, set[str]] = defaultdict(set)
    blank_owner_keys: set[str] = set()
    workbook = load_workbook(PROCUREMENT_OWNER_SOURCE, read_only=True, data_only=True)
    try:
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = list(next(rows))
        category_i = _header_index(headers, "品类")
        owner_i = _header_index(headers, "07月采购品类分工")
        for row in rows:
            category = str(row[category_i] or "") if category_i < len(row) else ""
            owner = str(row[owner_i] or "") if owner_i < len(row) else ""
            category_key = normalize_text(category)
            if not category_key:
                continue
            # A category may be used as a second category for 中西成药 or as a
            # first category everywhere else.  Store both exact keys; lookup
            # selects one based solely on the SKU's first category.
            for key in ("first:" + category_key, "second:" + category_key):
                if normalize_text(owner):
                    owners[key].add(str(owner).strip())
                else:
                    blank_owner_keys.add(key)
    finally:
        workbook.close()
    owner_conflicts = {key: sorted(values) for key, values in owners.items() if len(values) > 1}
    owner_map = {key: next(iter(values)) for key, values in owners.items() if len(values) == 1}
    business_owner_map, business_owner_conflicts = _load_business_owner_mapping()
    return CategoryMapping(sku_categories, conflicts, owner_map, owner_conflicts, blank_owner_keys, fallback_sku_categories, fallback_conflicts, business_owner_map, business_owner_conflicts)


def category_owner_exception_rows(records: list[dict[str, Any]], mapping: CategoryMapping | None = None) -> list[dict[str, str]]:
    """Return auditable unmatched/conflict rows without inventing an owner."""
    mapping = mapping or load_mapping()
    exceptions: list[dict[str, str]] = []
    seen: set[str] = set()
    for record in records:
        sku = normalize_sku(record.get("sku") or record.get("sku_code"))
        if not sku or sku in seen:
            continue
        seen.add(sku)
        category = mapping.lookup(sku)
        if category.category_purchase_owner:
            continue
        first, second = category.first_category, category.second_category
        match_category = second if normalize_text(first) == normalize_text("中西成药") else first
        exceptions.append({
            "SKU": sku,
            "商品名称": str(record.get("product_name") or record.get("商品名称") or "").strip(),
            "一级类目": first,
            "二级类目": second,
            "实际匹配类目": match_category,
            "异常原因": category.reason or "采购品类负责人未匹配",
        })
    return exceptions


def write_category_owner_exception_report(records: list[dict[str, Any]], output_path: Path, mapping: CategoryMapping | None = None) -> dict[str, int]:
    rows = category_owner_exception_rows(records, mapping)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with output_path.open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.DictWriter(stream, fieldnames=CATEGORY_OWNER_EXCEPTION_HEADERS)
        writer.writeheader()
        writer.writerows(rows)
    return {"exception_count": len(rows), "sku_count": len({normalize_sku(r.get("sku") or r.get("sku_code")) for r in records if normalize_sku(r.get("sku") or r.get("sku_code"))})}
