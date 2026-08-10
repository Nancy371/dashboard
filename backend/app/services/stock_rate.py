"""Shared guardrail for user-facing stock availability rates."""
from __future__ import annotations

import math


def cap_stock_rate(rate: float | None) -> float | None:
    """Return the final stock rate without changing the underlying counts.

    Empty/uncomputable values and negative values intentionally retain the
    caller's existing handling.  Only finite values above 1 (100%) are capped.
    """
    if rate is None or math.isnan(rate) or math.isinf(rate):
        return rate
    return min(rate, 1.0)


def stock_rate(numerator: float, denominator: float) -> float | None:
    """Calculate a stock rate and apply the display/export upper bound."""
    if denominator == 0 or math.isnan(denominator):
        return None
    return cap_stock_rate(numerator / denominator)
