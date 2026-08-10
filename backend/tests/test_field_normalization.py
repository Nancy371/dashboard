import pandas as pd

from backend.app.services.field_normalization import (
    GROSS_PROFIT_ALIASES,
    normalize_frame_columns,
    normalize_sku_code,
    resolve_field_aliases,
)


def test_product_gross_profit_header_is_resolved_after_cleanup():
    frame = pd.DataFrame([["102"]], columns=["\ufeff 商品毛利额 "])

    cleaned = normalize_frame_columns(frame)
    mapping = resolve_field_aliases(cleaned.columns, {"gross_profit": GROSS_PROFIT_ALIASES})

    assert list(cleaned.columns) == ["商品毛利额"]
    assert mapping == {"gross_profit": "商品毛利额"}


def test_scientific_notation_sku_is_expanded_without_numeric_rounding():
    assert normalize_sku_code("1.00003E+11") == "100003000000"
    assert normalize_sku_code("3772941") == "3772941"
