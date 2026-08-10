"""Shared column-header normalization and field alias resolution."""
from __future__ import annotations

from collections.abc import Iterable, Mapping
from decimal import Decimal, InvalidOperation

import pandas as pd


GROSS_PROFIT_ALIASES = ("商品毛利额", "毛利额", "总毛利额")


def normalize_column_name(value: object) -> str:
    """Remove a UTF-8 BOM and surrounding whitespace from a source header."""
    return str(value).replace("\ufeff", "").strip()


def normalize_frame_columns(frame: pd.DataFrame) -> pd.DataFrame:
    """Return a frame with normalized source headers, before field validation."""
    normalized = frame.copy()
    normalized.columns = [normalize_column_name(column) for column in normalized.columns]
    return normalized


def resolve_field_aliases(
    columns: Iterable[object], aliases: Mapping[str, Iterable[str]],
) -> dict[str, str | None]:
    """Resolve canonical fields against normalized headers without changing values."""
    available = [normalize_column_name(column) for column in columns]
    return {
        standard: next((name for name in names if name in available), None)
        for standard, names in aliases.items()
    }


def normalize_sku_code(value: object) -> str:
    """Preserve SKU text while expanding scientific-notation exports exactly."""
    text = str(value or "").strip()
    if not text:
        return ""
    try:
        if "e" in text.lower():
            decimal_value = Decimal(text)
            if decimal_value == decimal_value.to_integral_value():
                return format(decimal_value.quantize(Decimal("1")), "f")
    except (InvalidOperation, ValueError):
        pass
    return text[:-2] if text.endswith(".0") else text
