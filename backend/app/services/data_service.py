from __future__ import annotations

import io
import json
import logging
import math
import os
import re
import subprocess
import sys
import threading
from datetime import datetime
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
try:
    from .classification_service import load_mapping, write_category_owner_exception_report
    from .city_summary import CITY_SUMMARY_EXPORT_COLUMNS, compute_city_summary_frame
    from .field_normalization import GROSS_PROFIT_ALIASES, normalize_frame_columns, normalize_sku_code, resolve_field_aliases
    from .stock_rate import cap_stock_rate, stock_rate
except ImportError:
    from backend.app.services.classification_service import load_mapping, write_category_owner_exception_report
    from backend.app.services.city_summary import CITY_SUMMARY_EXPORT_COLUMNS, compute_city_summary_frame
    from backend.app.services.field_normalization import GROSS_PROFIT_ALIASES, normalize_frame_columns, normalize_sku_code, resolve_field_aliases
    from backend.app.services.stock_rate import cap_stock_rate, stock_rate

ROOT = Path(__file__).resolve().parents[3]
DATA = ROOT / "data-output"
FORMAL_CURRENT = DATA / "formal-current"
FORMAL_POINTER = DATA / "formal-current-pointer.json"
DOCS = ROOT / "docs-output"
CONFIG = ROOT / "config" / "analysis_rules.json"
VERSIONS = ROOT / "versions"
_FALLBACK_CANDIDATE_ID = "candidate_20260624_152752"
_FORMAL_VERSION_PATH = VERSIONS / "formal-version.json"
_cached_default_candidate_id: str | None = None


def _resolve_default_candidate_id() -> str:
    """按优先级解析默认候选ID：
    1. 环境变量 DEFAULT_CANDIDATE_ID
    2. candidates.json 中最新 unpublished 候选
    3. 兼容性默认值 candidate_20260624_152752
    """
    global _cached_default_candidate_id
    if _cached_default_candidate_id is not None:
        return _cached_default_candidate_id
    # 1. 环境变量
    env_val = os.environ.get("DEFAULT_CANDIDATE_ID", "").strip()
    if env_val:
        _cached_default_candidate_id = env_val
        return env_val
    # 2. candidates.json 中最新 unpublished 候选
    try:
        candidates_path = VERSIONS / "candidates.json"
        if candidates_path.exists():
            records = json.loads(candidates_path.read_text(encoding="utf-8"))
            preferred = [
                item for item in records
                if item.get("status") == "unpublished"
                and item.get("release_readiness") == "ready_for_b2b"
                and not item.get("superseded_by")
                and not item.get("missing_required_files")
            ]
            if not preferred:
                preferred = [
                    item for item in records
                    if item.get("status") == "unpublished"
                    and not item.get("superseded_by")
                    and not item.get("missing_required_files")
                ]
            if preferred:
                preferred.sort(key=lambda x: (x.get("created_at") or "", x.get("candidate_id")), reverse=True)
                _cached_default_candidate_id = preferred[0]["candidate_id"]
                return _cached_default_candidate_id
    except Exception:
        pass
    # 3. 兼容性默认值
    _cached_default_candidate_id = _FALLBACK_CANDIDATE_ID
    return _FALLBACK_CANDIDATE_ID


# 向后兼容：模块级常量，供外部引用（如需动态值请调用 _resolve_default_candidate_id）
DEFAULT_CANDIDATE_ID = _FALLBACK_CANDIDATE_ID
CANDIDATE_REQUIRED_FILES = [
    "candidate_manifest.json",
    "candidate_metrics.json",
    "candidate_sku_summary.csv",
    "candidate_sku_region_detail.csv",
    "candidate_region_summary.csv",
    "candidate_purchaser_summary.csv",
    "candidate_approval_month_summary.csv",
    "candidate_gmv_profit_summary.csv",
    "candidate_problem_products.csv",
]

GZ = "\u5e7f\u5dde"
SZ = "\u6df1\u5733"
DATA_NA = "\u6570\u636e\u6682\u7f3a"
JC = "\u96c6\u91c7"
DC = "\u5730\u91c7"
RATE_ZERO = "\u73b0\u8d27\u7387\u4e3a0"
POS_LOW = "0<\u73b0\u8d27\u7387<50%"
STOCK_NO_SALES = "\u5f53\u524d\u6709\u5e93\u5b58\u4f46\u6700\u8fd1\u5b8c\u6574\u6708\u65e0\u9500\u552e"
INV_PENDING = "\u5e93\u5b58\u6570\u636e\u5f85\u8865\u5145"
# 近90天门店动销率分桶
STR_ZERO = "\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387\u4e3a0"
STR_LOW = "0<\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387<50%"
# 提报新品成功状态
SUBMISSION_SUCCESS = "\u6210\u529f"
SUBMISSION_FAIL = "\u5931\u8d25"
WEEKLY_UNMATCHED = "\u5468\u4e94\u6570\u636e\u672a\u5339\u914d"
ENABLED_ZERO = "\u542f\u7528\u95e8\u5e97\u6570\u4e3a0"

SALES_DATA_DIR = ROOT / "\u9500\u552e\u6570\u636e"
MONTHLY_SALES_CONFIG = ROOT / "config" / "monthly_sales_config.json"

def _monthly_sales_settings() -> dict[str, Any]:
    return json.loads(MONTHLY_SALES_CONFIG.read_text(encoding="utf-8")) if MONTHLY_SALES_CONFIG.exists() else {}

def _discover_sales_month_options() -> dict[int, dict[str, Any]]:
    settings = _monthly_sales_settings(); year = int(settings.get("sales_year") or datetime.now().year)
    cutoffs = settings.get("cutoff_dates") or {}; full = {str(item) for item in (settings.get("full_months") or [])}
    discovered: dict[int, list[Path]] = {}
    for path in [*SALES_DATA_DIR.glob("*.csv"), *SALES_DATA_DIR.glob("*.xlsx")]:
        match = re.search(r"(?<!\d)(1[0-2]|[1-9])月.*全品销售数据", path.stem)
        if match: discovered.setdefault(int(match.group(1)), []).append(path)
    result: dict[int, dict[str, Any]] = {}
    for month, paths in sorted(discovered.items()):
        selected = max(paths, key=lambda item: (item.stat().st_mtime, item.name)); value = f"{year:04d}-{month:02d}"
        result[month] = {"value": value, "label": f"{month}月", "file_name": selected.stem, "display_period": f"{month}月", "sales_end_date": str(cutoffs.get(value) or ""), "is_mtd": value not in full, "candidate_file_count": len(paths)}
    return result

MONTH_FIELDS = ["jan_qty", "feb_qty", "mar_qty", "apr_qty", "may_qty", "jun_until_17_qty"]
SALES_MONTH_OPTIONS = _discover_sales_month_options()
DEFAULT_SALES_MONTH = next(reversed(SALES_MONTH_OPTIONS.values()))["value"]
FROZEN_SALES_MONTHS = {str(item) for item in (_monthly_sales_settings().get("frozen_months") or [])}
def _latest_sales_cutoff_date() -> str:
    return str(next(reversed(SALES_MONTH_OPTIONS.values())).get("sales_end_date") or "")

MONTHLY_NEW_SALES_FILE = DATA / "monthly_new_product_sales_aggregated.csv"
MONTHLY_NEW_SALES_AUDIT_FILE = DATA / "monthly_new_product_sales_audit.json"
WEEKLY_DATA_DIR = ROOT / "\u542f\u7528\u3001\u5e93\u5b58\u3001\u52a8\u9500\u6570\u636e"
SELL_THROUGH_SOURCE = WEEKLY_DATA_DIR / "\u65b0\u54c1\u52a8\u9500\u7387.csv"
LOGGER = logging.getLogger(__name__)
FORMAL_REGIONS = ["\u5e7f\u5dde", "\u6df1\u5733", "\u4e0a\u6d77", "\u5317\u4eac", "\u5357\u4eac", "\u5929\u6d25", "\u6210\u90fd", "\u676d\u5dde", "\u6e56\u5317", "\u91cd\u5e86", "\u957f\u4e30"]
_REPORT_SCOPE_WORDS = ["\u5168\u56fd", "\u5168\u4ed3", "\u91c7\u9500\u6c9f\u901a", "\u66ff\u6362", "\u95e8\u5e97\u6e05\u5355", "\u9664", "\u5254"]
_REPORT_CITY_ALIASES = {
    "\u6b66\u6c49": "\u6e56\u5317",
    "\u6e56\u5317": "\u6e56\u5317",
    "\u5e7f\u6df1": "\u5e7f\u5dde,\u6df1\u5733",
    "\u6df1\u5e7f": "\u5e7f\u5dde,\u6df1\u5733",
    "\u5ddd\u6e1d": "\u6210\u90fd,\u91cd\u5e86",
    "\u4eac\u6d25": "\u5317\u4eac,\u5929\u6d25",
    "\u5317\u4e0a\u5e7f\u6df1": "\u5317\u4eac,\u4e0a\u6d77,\u5e7f\u5dde,\u6df1\u5733",
}


def _read_csv(name: str) -> pd.DataFrame:
    return pd.read_csv(DATA / name, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def _read_version_csv(candidate_id: str, name: str) -> pd.DataFrame:
    return pd.read_csv(VERSIONS / candidate_id / name, dtype=str, encoding="utf-8-sig", keep_default_na=False)


def _num(value: Any) -> float:
    text = "" if pd.isna(value) else str(value).strip()
    if text in {"", DATA_NA, "nan", "NaN"}:
        return math.nan
    try:
        return float(text)
    except Exception:
        return math.nan


def _sum(series: pd.Series) -> float:
    return float(sum(x for x in series.map(_num) if not math.isnan(x)))


def _rate(num: float, den: float) -> float | None:
    return None if den == 0 else num / den


def _clean_record(record: dict[str, Any]) -> dict[str, Any]:
    out: dict[str, Any] = {}
    for key, value in record.items():
        if isinstance(value, float) and math.isnan(value):
            out[key] = None
        elif value == "":
            out[key] = None
        else:
            out[key] = value
    return out


def _csv_list(value: Any) -> list[str]:
    if value is None:
        return []
    values = value if isinstance(value, list) else str(value).split(",")
    return [str(v).strip() for v in values if str(v).strip()]


def _is_unbuilt(value: Any) -> bool:
    return str(value or "").strip().lower() == "true"


def _api_blank(value: Any) -> str:
    if value is None:
        return "-"
    if isinstance(value, float) and math.isnan(value):
        return "-"
    text = str(value).strip()
    return "-" if text in {"", DATA_NA, "--", "None", "NaN", "nan", "null", "undefined", "\u6682\u65e0\u6570\u636e"} else text


def _api_number(value: Any, *, blank: str = "-") -> float | str:
    n = _num(value)
    if math.isnan(n):
        return blank
    return n


def _api_rate(num: Any, den: Any) -> float | str:
    n = _num(num)
    d = _num(den)
    if math.isnan(n) or math.isnan(d) or d == 0:
        return "-"
    return n / d


def _api_stock_rate(num: Any, den: Any) -> float | str:
    n = _num(num)
    d = _num(den)
    if math.isnan(n) or math.isnan(d) or d == 0:
        return "-"
    return stock_rate(n, d)


def _cap_stock_rate_cell(value: Any) -> Any:
    """Normalize legacy CSV values while retaining blanks/unparseable text."""
    rate = _num(value)
    if math.isnan(rate):
        return value
    capped = cap_stock_rate(rate)
    return str(capped) if isinstance(value, str) else capped


def _normalize_stock_rate_frame(frame: pd.DataFrame, field: str = "store_in_stock_rate") -> None:
    """Cap legacy rate values and restore blanks for zero/missing denominators."""
    if field not in frame.columns:
        return
    if {"in_stock_store_count", "enabled_store_count"}.issubset(frame.columns):
        numerators = frame["in_stock_store_count"].map(_num)
        denominators = frame["enabled_store_count"].map(_num)
        frame[field] = [
            "" if math.isnan(num) or math.isnan(den) or den == 0 else str(stock_rate(num, den))
            for num, den in zip(numerators, denominators)
        ]
        return
    frame[field] = frame[field].map(_cap_stock_rate_cell)


def _parse_sales_month(value: Any) -> str:
    text = str(value or "").strip()
    if not text:
        return DEFAULT_SALES_MONTH
    if text in {v["value"] for v in SALES_MONTH_OPTIONS.values()}:
        return text
    for month, meta in SALES_MONTH_OPTIONS.items():
        if text in {str(month), meta["label"], meta["file_hint"]}:
            return meta["value"]
    if text.endswith("_qty"):
        mapping = dict(zip(MONTH_FIELDS, [m["value"] for m in SALES_MONTH_OPTIONS.values()]))
        return mapping.get(text, DEFAULT_SALES_MONTH)
    return DEFAULT_SALES_MONTH


def _standard_region_from_sales(value: Any) -> str:
    text = str(value or "")
    if "\u957f\u4e30" in text:
        return "\u957f\u4e30"
    if "\u6b66\u6c49" in text or "\u6e56\u5317" in text:
        return "\u6e56\u5317"
    mapping = {
        "\u5317\u4eac": "\u5317\u4eac",
        "\u4e0a\u6d77": "\u4e0a\u6d77",
        "\u5e7f\u5dde": "\u5e7f\u5dde",
        "\u6df1\u5733": "\u6df1\u5733",
        "\u5929\u6d25": "\u5929\u6d25",
        "\u676d\u5dde": "\u676d\u5dde",
        "\u6210\u90fd": "\u6210\u90fd",
        "\u91cd\u5e86": "\u91cd\u5e86",
        "\u5357\u4eac": "\u5357\u4eac",
        "\u5408\u80a5": "\u957f\u4e30",
    }
    for key, region in mapping.items():
        if key in text:
            return region
    return text.strip()


def _standard_region_from_h1_sales(value: Any) -> str:
    """Normalize the H1 all-product city field to the dashboard's 11 regions."""
    text = str(value or "").strip()
    if "\u5408\u80a5" in text or "\u957f\u4e30" in text:
        return "\u957f\u4e30"
    return _standard_region_from_sales(text)


def _standard_sales_channel(value: Any) -> str:
    text = str(value or "").strip().lower()
    if "o2o" in text:
        return "o2o"
    if "\u5e97\u5185" in text or "\u7ebf\u4e0b" in text or any(word in text for word in ["\u95e8\u5e97", "\u96f6\u552e", "\u67dc\u53f0"]):
        return "offline"
    return ""


def _report_city_regions(value: Any) -> set[str]:
    text = str(value or "").strip()
    if not text or text in {"-", "--", DATA_NA, "nan", "NaN", "None"}:
        return set()
    if any(word in text for word in _REPORT_SCOPE_WORDS):
        return set()
    normalized = text
    for alias, replacement in _REPORT_CITY_ALIASES.items():
        normalized = normalized.replace(alias, replacement)
    return {region for region in FORMAL_REGIONS if region in normalized}


def _city_issue_masks(df: pd.DataFrame) -> tuple[dict[str, pd.Series], pd.Series]:
    """Current mutually-exclusive issue rules at city × SKU grain."""
    if df is None or len(df) == 0:
        empty = pd.Series(dtype=bool)
        return {key: empty for key in ("unbuilt", "not_enabled", "no_stock", "no_sell_through")}, pd.Series(dtype=object)
    is_unbuilt = df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)
    real = ~is_unbuilt
    enabled = df.get("enabled_store_count", pd.Series("", index=df.index)).map(_num)
    instock = df.get("in_stock_store_count", pd.Series("", index=df.index)).map(_num)
    source_denominator = df.get("effective_calculation_store_90d_count", pd.Series("", index=df.index)).map(_num)
    sell_raw = df.get("sell_through_store_90d_with_yipan_count", pd.Series("", index=df.index))
    sell = sell_raw.map(_num).fillna(0)
    inv_status = df.get("inventory_data_status", pd.Series("", index=df.index)).astype(str).str.strip()
    unmatched = inv_status.eq("") | inv_status.eq(DATA_NA)
    enabled_missing = enabled.map(math.isnan)
    not_enabled = real & (unmatched | enabled_missing | enabled.eq(0))
    no_stock = real & ~not_enabled & enabled.gt(0) & instock.fillna(0).eq(0)
    no_sell_through = real & source_denominator.gt(0) & sell.eq(0)
    reasons = pd.Series("", index=df.index, dtype=object)
    reasons.loc[is_unbuilt] = "SKU编码为空"
    reasons.loc[not_enabled & unmatched] = "周五数据未匹配"
    reasons.loc[not_enabled & ~unmatched & enabled_missing] = "启用门店数为空"
    reasons.loc[not_enabled & ~unmatched & ~enabled_missing & enabled.eq(0)] = "启用门店数=0"
    reasons.loc[no_stock] = "已启用但有库存门店数=0"
    reasons.loc[no_sell_through] = "有库存但含一盘货近90天动销门店数=0"
    return {
        "unbuilt": is_unbuilt,
        "not_enabled": not_enabled,
        "no_stock": no_stock,
        "no_sell_through": no_sell_through,
    }, reasons


def _problem_distribution_from_detail(df: pd.DataFrame, inventory_lookup: dict[tuple[str, str], Any] | None = None) -> dict[str, int]:
    masks, _ = _city_issue_masks(df)
    return {
        "unbuilt_issue_count": int(masks["unbuilt"].sum()),
        "not_enabled_issue_count": int(masks["not_enabled"].sum()),
        "no_stock_issue_count": int(masks["no_stock"].sum()),
        "no_sell_through_issue_count": int(masks["no_sell_through"].sum()),
    }


def _issue_summary_from_detail(df: pd.DataFrame) -> dict[str, dict[str, int]]:
    city_masks, _ = _city_issue_masks(df)
    city_summary = {key: int(mask.sum()) for key, mask in city_masks.items()}
    if df is None or df.empty:
        return {"sku": {key: 0 for key in city_summary}, "city_sku": city_summary}

    is_unbuilt = df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)
    code = df.get("sku_code_norm", df.get("sku_code", pd.Series("", index=df.index))).astype(str).str.strip()
    source_id = df.get("analysis_sku_id", pd.Series(df.index, index=df.index)).astype(str).str.strip()
    key = code.where(~is_unbuilt, "UNBUILT_ROW_" + source_id)
    key = key.where(key.ne(""), "ROW_" + source_id)
    work = df.assign(_issue_key=key, _issue_unbuilt=is_unbuilt)
    sku_summary = {key: 0 for key in city_summary}
    for _, group in work.groupby("_issue_key", sort=False):
        if bool(group["_issue_unbuilt"].iloc[0]):
            sku_summary["unbuilt"] += 1
            continue
        enabled = group.get("enabled_store_count", pd.Series("", index=group.index)).map(_num)
        instock = group.get("in_stock_store_count", pd.Series("", index=group.index)).map(_num)
        source_denominator = group.get("effective_calculation_store_90d_count", pd.Series("", index=group.index)).map(_num)
        sell = group.get("sell_through_store_90d_with_yipan_count", pd.Series("", index=group.index)).map(_num)
        has_enabled = bool(enabled.gt(0).any())
        has_stock = bool(instock.gt(0).any())
        has_sell = bool(sell.gt(0).any())
        if not has_enabled:
            sku_summary["not_enabled"] += 1
        elif not has_stock:
            sku_summary["no_stock"] += 1
        elif bool(source_denominator.gt(0).any()) and not has_sell:
            sku_summary["no_sell_through"] += 1
    return {"sku": sku_summary, "city_sku": city_summary}


def _sku_issue_preview_frame(df: pd.DataFrame) -> pd.DataFrame:
    """Build one row per SKU using whole-report-city issue state."""
    if df is None or df.empty:
        return df.copy()
    is_unbuilt = df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)
    code = df.get("sku_code_norm", df.get("sku_code", pd.Series("", index=df.index))).astype(str).str.strip()
    source_id = df.get("analysis_sku_id", pd.Series(df.index, index=df.index)).astype(str).str.strip()
    key = code.where(~is_unbuilt, "UNBUILT_ROW_" + source_id)
    key = key.where(key.ne(""), "ROW_" + source_id)
    work = df.assign(_issue_key=key, _issue_unbuilt=is_unbuilt)
    rows: list[pd.Series] = []
    for _, group in work.groupby("_issue_key", sort=False):
        row = group.iloc[0].copy()
        raw_cities: list[str] = []
        for value in group.get("report_city_raw", pd.Series("", index=group.index)).astype(str):
            value = value.strip()
            if value and value not in {"-", "--", "nan", "None"} and value not in raw_cities:
                raw_cities.append(value)
        row["report_city_raw"] = "；".join(raw_cities) if raw_cities else "-"
        if bool(group["_issue_unbuilt"].iloc[0]):
            row["issue_type"] = "unbuilt"
            row["issue_reason"] = "SKU编码为空"
            rows.append(row)
            continue
        enabled = group.get("enabled_store_count", pd.Series("", index=group.index)).map(_num)
        instock = group.get("in_stock_store_count", pd.Series("", index=group.index)).map(_num)
        source_denominator = group.get("effective_calculation_store_90d_count", pd.Series("", index=group.index)).map(_num)
        sell = group.get("sell_through_store_90d_with_yipan_count", pd.Series("", index=group.index)).map(_num)
        if not bool(enabled.gt(0).any()):
            row["issue_type"] = "not_enabled"
            row["issue_reason"] = "所有提报城市均未启用"
        elif not bool(instock.gt(0).any()):
            row["issue_type"] = "no_stock"
            row["issue_reason"] = "至少一个提报城市已启用，但全部提报城市无现货"
        elif bool(source_denominator.gt(0).any()) and not bool(sell.gt(0).any()):
            row["issue_type"] = "no_sell_through"
            row["issue_reason"] = "至少一个提报城市有现货，但全部提报城市无动销"
        else:
            continue
        rows.append(row)
    return pd.DataFrame(rows) if rows else work.iloc[0:0].copy()


def _split_people(value: Any) -> list[str]:
    text = str(value or "").strip()
    if not text:
        return ["未填写"]
    import re
    parts = re.split(r"[；;,，、/\n\r]+", text)
    names: list[str] = []
    for part in parts:
        name = part.strip()
        if name and name not in names:
            names.append(name)
    return names or ["未填写"]


def _has_any_person(value: Any, selected: set[str]) -> bool:
    return bool(set(_split_people(value)) & selected)


def _candidate_test_status(path: Path) -> str:
    for pattern in ["b2a5_test_result.json", "b2a4_test_result.json", "b2a3_test_result.json", "b2a2_test_result.json", "test_result.json"]:
        item = path / pattern
        if item.exists():
            try:
                payload = json.loads(item.read_text(encoding="utf-8"))
                return "passed" if int(payload.get("failed", 0)) == 0 else "failed"
            except Exception:
                return "unknown"
    return "unknown"


def _candidate_release_readiness(path: Path) -> str:
    for name in ["b2a6_result.json", "b2a5_result.json", "b2a4_audit_result.json", "b2a3_result.json", "b2a2_audit_result.json", "run_result.json"]:
        item = path / name
        if item.exists():
            try:
                payload = json.loads(item.read_text(encoding="utf-8"))
                if payload.get("candidate_status") == "unpublished" and payload.get("formal_metrics_unchanged"):
                    return "ready_for_b2b"
                return payload.get("release_readiness") or ("ready_for_b2b" if payload.get("ready_for_publish") else "")
            except Exception:
                return ""
    return ""


def _repair_sell_through_metrics_from_source(detail: pd.DataFrame) -> pd.DataFrame:
    """Restore the source-backed sell-through fields when an old formal file lost them.

    This is deliberately a repair of the formal-file transport boundary, not an
    alternative calculation.  The denominator is rebuilt only from the
    store-level 新品动销率 source: stock days >= 60 and available stock > 0.
    """
    required = {
        "effective_calculation_store_90d_count",
        "sell_through_store_90d_with_yipan_count",
        "store_sell_through_rate_90d_with_yipan",
    }
    missing = sorted(required - set(detail.columns))
    def numeric_column(name: str) -> pd.Series:
        return detail[name].map(_num) if name in detail.columns else pd.Series(math.nan, index=detail.index)

    denominator = numeric_column("effective_calculation_store_90d_count")
    numerator = numeric_column("sell_through_store_90d_with_yipan_count")
    rate = numeric_column("store_sell_through_rate_90d_with_yipan")
    invalid_reasons: list[str] = []
    if missing:
        invalid_reasons.append(f"missing fields: {missing}")
    if len(detail) and (denominator.isna() | denominator.eq(0)).all():
        invalid_reasons.append("all denominators are blank or zero")
    if (numerator.gt(0) & (denominator.isna() | denominator.le(0))).any():
        invalid_reasons.append("positive numerator has blank or zero denominator")
    if (denominator.gt(0) & rate.isna()).any():
        invalid_reasons.append("positive denominator has invalid rate")
    if not invalid_reasons:
        return detail
    LOGGER.error("sell-through formal fields invalid (%s); rebuilding from %s", "; ".join(invalid_reasons), SELL_THROUGH_SOURCE)
    if not SELL_THROUGH_SOURCE.exists():
        LOGGER.error("sell-through rebuild blocked: source file is missing: %s", SELL_THROUGH_SOURCE)
        return detail
    try:
        source = None
        for encoding in ("utf-8-sig", "gbk", "utf-8"):
            try:
                source = pd.read_csv(SELL_THROUGH_SOURCE, dtype=str, keep_default_na=False, encoding=encoding)
                break
            except UnicodeDecodeError:
                continue
        if source is None or len(source.columns) < 10:
            LOGGER.error("sell-through rebuild blocked: required columns A/B/C/D/G/H/I/J are unavailable")
            return detail
        src = source.iloc[:, [0, 1, 2, 3, 6, 7, 8]].copy()
        src.columns = ["city", "department", "store", "sku", "stock_days", "available_stock", "qty_with_yipan"]
        src["sku_key"] = src["sku"].astype(str).str.strip()
        src["store_key"] = src["store"].astype(str).str.strip()
        src["region_standard"] = src.apply(
            lambda row: "\u957f\u4e30" if "\u957f\u4e30" in str(row["department"] or "") else _standard_region_from_sales(str(row["city"] or "")), axis=1
        )
        for col in ["stock_days", "available_stock", "qty_with_yipan"]:
            src[col] = src[col].map(_num)
        src = src[(src["sku_key"].ne("")) & (src["store_key"].ne("")) & (src["region_standard"].ne(""))].copy()
        key_cols = ["region_standard", "store_key", "sku_key"]
        if src.duplicated(key_cols, keep=False).any():
            conflicts = src.groupby(key_cols)[["stock_days", "available_stock", "qty_with_yipan"]].nunique(dropna=False).gt(1).any(axis=1)
            if conflicts.any():
                LOGGER.error("sell-through rebuild blocked: conflicting city/store/SKU records: %s", conflicts[conflicts].index.tolist()[:5])
                return detail
            src = src.drop_duplicates(key_cols, keep="first")
        src["eligible"] = src["stock_days"].ge(60) & src["available_stock"].gt(0)
        grouped = src.groupby(["region_standard", "sku_key"], sort=False).agg(
            effective_calculation_store_90d_count=("eligible", "sum"),
            sell_through_store_90d_with_yipan_count=("qty_with_yipan", lambda s: int((src.loc[s.index, "eligible"] & s.gt(0)).sum())),
        ).reset_index()
        grouped["effective_calculation_store_90d_count"] = grouped["effective_calculation_store_90d_count"].astype(int)
        grouped["store_sell_through_rate_90d_with_yipan"] = grouped.apply(
            lambda row: row["sell_through_store_90d_with_yipan_count"] / row["effective_calculation_store_90d_count"]
            if row["effective_calculation_store_90d_count"] > 0 else math.nan,
            axis=1,
        )
        result = detail.copy()
        sku_col = "sku_code_norm" if "sku_code_norm" in result.columns else "sku_code"
        result["_sell_sku_key"] = result.get(sku_col, pd.Series("", index=result.index)).astype(str).str.strip()
        result = result.merge(grouped, how="left", left_on=["region_standard", "_sell_sku_key"], right_on=["region_standard", "sku_key"], suffixes=("", "_source"))
        for col in required:
            source_col = f"{col}_source" if f"{col}_source" in result.columns else col
            if source_col in result.columns:
                result[col] = result[source_col].map(lambda value: "" if pd.isna(value) else str(value))
        result["sell_through_rate_with_yipan_valid_flag"] = result["effective_calculation_store_90d_count"].map(_num).gt(0).map({True: "true", False: "false"})
        result["sell_through_with_yipan_match_status"] = result["effective_calculation_store_90d_count"].map(
            lambda value: "\u5df2\u5339\u914d\u65b0\u54c1\u52a8\u9500\u7387\u6570\u636e" if not math.isnan(_num(value)) else DATA_NA
        )
        result = result.drop(columns=[col for col in ["_sell_sku_key", "sku_key", *[f"{col}_source" for col in required]] if col in result.columns])
        LOGGER.warning("sell-through formal fields rebuilt from source for %d city-SKU rows", int(result["effective_calculation_store_90d_count"].map(_num).notna().sum()))
        return result
    except Exception:
        LOGGER.exception("sell-through source rebuild failed")
        return detail


class DashboardData:
    def __init__(self) -> None:
        self._response_cache_lock = threading.RLock()
        self.load()

    def load(self) -> None:
        # Request-result caches contain derived display rows only. They are reset
        # whenever the active formal source is reloaded and never alter source data.
        self._sku_detail_rows_cache = {}
        self._sku_sales_rows_cache = {}
        self._issue_preview_rows_cache = {}
        self._summary_response_cache = {}
        self._trend_response_cache = {}
        for cache_name in ["_weekly_inventory_cache", "_monthly_all_sales_cache", "_monthly_new_sales_cache", "_monthly_cleaned_gmv_cache", "_monthly_cleaned_profit_cache"]:
            if hasattr(self, cache_name):
                delattr(self, cache_name)
        self.config = json.loads(CONFIG.read_text(encoding="utf-8"))
        # One shared mapping is rebuilt whenever dashboard data is reloaded.
        self.category_mapping = load_mapping()
        pointer_dir = self._resolve_pointer_dir()
        if pointer_dir:
            self._load_from_phase2_dir(pointer_dir)
            self._write_category_owner_exceptions()
            return
        fv = self._read_formal_version()
        if fv and fv.get("source_candidate_id"):
            candidate_id = fv["source_candidate_id"]
            candidate_dir = VERSIONS / candidate_id
            if candidate_dir.exists():
                self._load_from_candidate(candidate_id, fv)
                self._write_category_owner_exceptions()
                return
        self._load_from_phase2()
        self._write_category_owner_exceptions()

    def _write_category_owner_exceptions(self) -> None:
        """Refresh the reviewable exception file alongside the active formal data."""
        if not hasattr(self, "detail"):
            return
        records = self.detail[[column for column in ("sku_code", "product_name") if column in self.detail.columns]].to_dict(orient="records")
        output_dir = getattr(self, "_active_formal_data_dir", FORMAL_CURRENT)
        self.category_owner_exception_summary = write_category_owner_exception_report(
            records, output_dir / "品类采购负责人异常明细.csv", self.category_mapping,
        )

    def _read_formal_version(self) -> dict[str, Any] | None:
        try:
            if _FORMAL_VERSION_PATH.exists():
                return json.loads(_FORMAL_VERSION_PATH.read_text(encoding="utf-8"))
        except Exception:
            pass
        return None

    def _resolve_pointer_dir(self) -> Path | None:
        try:
            if not FORMAL_POINTER.exists():
                return None
            pointer = json.loads(FORMAL_POINTER.read_text(encoding="utf-8"))
            active = str(pointer.get("active_dir") or "").strip()
            if not active:
                return None
            active_path = (ROOT / active).resolve() if not Path(active).is_absolute() else Path(active).resolve()
            data_root = DATA.resolve()
            if active_path != data_root and data_root not in active_path.parents:
                return None
            if active_path.exists() and all((active_path / name).exists() for name in [
                "phase2_sku_region_metrics.csv",
                "phase2_sku_summary_metrics.csv",
                "phase2_region_stock_summary.csv",
                "phase2_purchaser_stock_summary.csv",
                "phase2_metrics.json",
            ]):
                return active_path
        except Exception:
            return None
        return None

    def _load_from_phase2(self) -> None:
        """加载正式数据：优先从formal-current读取，回退到data-output。"""
        # U4: 优先从formal-current读取
        if FORMAL_CURRENT.exists() and any(FORMAL_CURRENT.iterdir()):
            self._load_from_phase2_dir(FORMAL_CURRENT)
        else:
            self._load_from_phase2_dir(DATA)

    def _load_from_phase2_dir(self, source_dir: Path) -> None:
        self._active_formal_data_dir = source_dir
        self.detail = self._read_phase2_csv(source_dir, "phase2_sku_region_metrics.csv")
        self.detail = _repair_sell_through_metrics_from_source(self.detail)
        self.summary = self._read_phase2_csv(source_dir, "phase2_sku_summary_metrics.csv")
        self.region = self._read_phase2_csv(source_dir, "phase2_region_stock_summary.csv")
        self.purchaser = self._read_phase2_csv(source_dir, "phase2_purchaser_stock_summary.csv")
        # Existing formal files can predate the cap. Normalize their displayed
        # stock rates at the read boundary without modifying source counts/files.
        for frame in [self.detail, self.summary, self.region, self.purchaser]:
            _normalize_stock_rate_frame(frame)
        metrics_path = source_dir / "phase2_metrics.json"
        if metrics_path.exists():
            self.metrics = json.loads(metrics_path.read_text(encoding="utf-8"))
        else:
            self.metrics = json.loads((DATA / "phase2_metrics.json").read_text(encoding="utf-8"))
        if "weighted_stock_rate" in self.metrics:
            self.metrics["weighted_stock_rate"] = cap_stock_rate(_num(self.metrics["weighted_stock_rate"]))
        self.validation_metrics = json.loads((DATA / "phase2_validation_metrics.json").read_text(encoding="utf-8"))
        self.loaded_at = datetime.now().isoformat(timespec="seconds")
        self._active_manifest: dict[str, Any] = {}
        manifest_path = source_dir / "manifest.json"
        if manifest_path.exists():
            try:
                self._active_manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
            except Exception:
                self._active_manifest = {}
        self._formal_version_info: dict[str, Any] | None = None

    def _read_phase2_csv(self, source_dir: Path, name: str) -> pd.DataFrame:
        path = source_dir / name
        if path.exists():
            return pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
        return _read_csv(name)

    def _read_formal_current_csv(self, name: str) -> pd.DataFrame:
        """从formal-current读取CSV，若不存在则回退到data-output。"""
        fc_path = FORMAL_CURRENT / name
        if fc_path.exists():
            return pd.read_csv(fc_path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
        return _read_csv(name)

    def _load_from_candidate(self, candidate_id: str, fv: dict[str, Any]) -> None:
        cand_summary = _read_version_csv(candidate_id, "candidate_sku_summary.csv")
        cand_detail = _read_version_csv(candidate_id, "candidate_sku_region_detail.csv")
        cand_metrics = json.loads((VERSIONS / candidate_id / "candidate_metrics.json").read_text(encoding="utf-8"))
        detail = self._adapt_detail(cand_detail)
        summary = self._adapt_summary(cand_summary, detail)
        region = self._compute_region_summary(detail)
        purchaser = self._compute_purchaser_summary(detail)
        metrics = {
            "sku_count": cand_metrics.get("sku_count", 0),
            "central_procurement_sku_count": int(summary["procurement_type_standard"].str.contains(JC, na=False).sum()),
            "local_procurement_sku_count": int(summary["procurement_type_standard"].str.contains(DC, na=False).sum()),
            "weighted_stock_rate": cap_stock_rate(_num(cand_metrics.get("weighted_stock_rate", 0))),
        }
        validation_metrics = {
            "gz_sz_inventory_pending_distinct_sku_count": self._compute_gz_sz_pending(detail),
            "sku_count": cand_metrics.get("sku_count", 0),
            "central_procurement_sku_count": int(summary["procurement_type_standard"].str.contains(JC, na=False).sum()),
            "local_procurement_sku_count": int(summary["procurement_type_standard"].str.contains(DC, na=False).sum()),
            "nonstandard_to_local_sku_count": 0,
            "zero_stock_rate_sku_count": int(summary["stock_rate_bucket"].eq(RATE_ZERO).sum()),
            "positive_low_stock_rate_sku_count": int(summary["stock_rate_bucket"].eq(POS_LOW).sum()),
            "low_stock_rate_total_sku_count": int(summary["stock_rate_bucket"].isin([RATE_ZERO, POS_LOW]).sum()),
            "valid_stock_rate_sku_count": cand_metrics.get("stock_rate_valid_sku_count", 0),
        }
        self.detail = detail
        self.summary = summary
        self.region = region
        self.purchaser = purchaser
        self.metrics = metrics
        self.validation_metrics = validation_metrics
        self.loaded_at = datetime.now().isoformat(timespec="seconds")
        self._formal_version_info = fv

    def _adapt_detail(self, cand_detail: pd.DataFrame) -> pd.DataFrame:
        detail = cand_detail.copy()
        _normalize_stock_rate_frame(detail)
        if "purchaser_raw" in detail.columns and "purchaser" not in detail.columns:
            detail = detail.rename(columns={"purchaser_raw": "purchaser"})
        if "procurement_type_standard" in detail.columns and "procurement_type" not in detail.columns:
            detail["procurement_type"] = detail["procurement_type_standard"]
        if "stock_rate_bucket" not in detail.columns:
            detail["stock_rate_bucket"] = ""
            if "stock_rate_zero_flag" in detail.columns:
                detail.loc[detail["stock_rate_zero_flag"].astype(str).str.lower().eq("true"), "stock_rate_bucket"] = RATE_ZERO
            if "stock_rate_between_0_and_50_flag" in detail.columns:
                detail.loc[detail["stock_rate_between_0_and_50_flag"].astype(str).str.lower().eq("true"), "stock_rate_bucket"] = POS_LOW
            elif "store_in_stock_rate" in detail.columns:
                rates = detail["store_in_stock_rate"].map(_num)
                detail.loc[rates.eq(0) & detail["stock_rate_bucket"].eq(""), "stock_rate_bucket"] = RATE_ZERO
                detail.loc[rates.gt(0) & rates.lt(0.5) & detail["stock_rate_bucket"].eq(""), "stock_rate_bucket"] = POS_LOW
        if "overall_issue_level" not in detail.columns:
            detail["overall_issue_level"] = ""
            has_severe = False
            if "business_issue_tags" in detail.columns:
                has_severe = detail["business_issue_tags"].str.contains(RATE_ZERO, na=False) | detail["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False)
                detail.loc[has_severe, "overall_issue_level"] = "\u9ad8"
            has_moderate = False
            if "business_issue_tags" in detail.columns:
                has_moderate = (~has_severe) & detail["business_issue_tags"].str.strip().ne("")
            if "coverage_issue_tags" in detail.columns:
                has_moderate = has_moderate | ((~has_severe) & detail["coverage_issue_tags"].str.strip().ne(""))
            detail.loc[has_moderate, "overall_issue_level"] = "\u4e2d"
        month_rename = {}
        for i, month_key in enumerate(["jan", "feb", "mar", "apr", "may"], 1):
            cand_col = f"2026-{i:02d}_sales_qty_excluding_yipan"
            if cand_col in detail.columns and month_key + "_qty" not in detail.columns:
                month_rename[cand_col] = month_key + "_qty"
        if "2026-06_sales_qty_excluding_yipan" in detail.columns and "jun_until_17_qty" not in detail.columns:
            month_rename["2026-06_sales_qty_excluding_yipan"] = "jun_until_17_qty"
        if month_rename:
            detail = detail.rename(columns=month_rename)
        # 提报新品成功状态（区域级）
        if "submission_success_status" not in detail.columns:
            wms = detail.get("weekly_match_status", pd.Series("", index=detail.index))
            enabled = detail.get("enabled_store_count", pd.Series("", index=detail.index)).map(_num).fillna(0) if "enabled_store_count" in detail.columns else pd.Series(0, index=detail.index)
            is_matched = wms.eq("\u5df2\u5339\u914d\u5468\u4e94\u6570\u636e")
            is_enabled = enabled > 0
            is_success = is_matched & is_enabled
            detail["submission_success_status"] = np.where(is_success, SUBMISSION_SUCCESS, SUBMISSION_FAIL)
            reasons = []
            for idx in detail.index:
                parts = []
                if not is_matched.loc[idx]:
                    parts.append(WEEKLY_UNMATCHED)
                if not is_enabled.loc[idx]:
                    parts.append(ENABLED_ZERO)
                reasons.append("\uff1b".join(parts) if parts else "")
            detail["submission_failure_reasons"] = reasons
        return detail

    def _adapt_summary(self, cand_summary: pd.DataFrame, detail: pd.DataFrame) -> pd.DataFrame:
        summary = cand_summary.copy()
        _normalize_stock_rate_frame(summary)
        if "purchaser_raw" in summary.columns and "purchaser" not in summary.columns:
            summary = summary.rename(columns={"purchaser_raw": "purchaser"})
        if "stock_rate_bucket" not in summary.columns:
            summary["stock_rate_bucket"] = ""
            if "stock_rate_zero_flag" in summary.columns:
                summary.loc[summary["stock_rate_zero_flag"].astype(str).str.lower().eq("true"), "stock_rate_bucket"] = RATE_ZERO
            if "stock_rate_between_0_and_50_flag" in summary.columns:
                summary.loc[summary["stock_rate_between_0_and_50_flag"].astype(str).str.lower().eq("true"), "stock_rate_bucket"] = POS_LOW
            elif "store_in_stock_rate" in summary.columns:
                rates = summary["store_in_stock_rate"].map(_num)
                summary.loc[rates.eq(0) & summary["stock_rate_bucket"].eq(""), "stock_rate_bucket"] = RATE_ZERO
                summary.loc[rates.gt(0) & rates.lt(0.5) & summary["stock_rate_bucket"].eq(""), "stock_rate_bucket"] = POS_LOW
        if "overall_issue_level" not in summary.columns:
            summary["overall_issue_level"] = ""
            has_severe = pd.Series(False, index=summary.index)
            if "business_issue_tags" in summary.columns:
                has_severe = summary["business_issue_tags"].str.contains(RATE_ZERO, na=False) | summary["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False)
                summary.loc[has_severe, "overall_issue_level"] = "\u9ad8"
            has_moderate = (~has_severe)
            if "business_issue_tags" in summary.columns:
                has_moderate = has_moderate & summary["business_issue_tags"].str.strip().ne("")
            if "coverage_issue_tags" in summary.columns:
                has_moderate = has_moderate | ((~has_severe) & summary["coverage_issue_tags"].str.strip().ne(""))
            summary.loc[has_moderate, "overall_issue_level"] = "\u4e2d"
        if "sku_enabled_store_count" in summary.columns and "enabled_store_count" not in summary.columns:
            summary = summary.rename(columns={"sku_enabled_store_count": "enabled_store_count"})
        if "sku_in_stock_store_count" in summary.columns and "in_stock_store_count" not in summary.columns:
            summary = summary.rename(columns={"sku_in_stock_store_count": "in_stock_store_count"})
        if "inventory_matched_region_count" not in summary.columns:
            sku_col = "sku_code_norm" if "sku_code_norm" in summary.columns else "sku_code"
            inv_count = detail[detail["inventory_data_status"].ne(DATA_NA)].groupby(sku_col).size()
            summary["inventory_matched_region_count"] = summary[sku_col].map(inv_count).fillna(0).astype(int).astype(str)
        for col in ["procurement_type_transform_rule", "formal_analysis_eligible",
                     "business_issue_level", "coverage_issue_level", "data_quality_level",
                     "inventory_coverage_rate", "procurement_type_raw"]:
            if col not in summary.columns:
                summary[col] = ""
        # 提报新品成功状态
        if "submission_success_status" not in summary.columns:
            wms = summary.get("weekly_match_status", pd.Series("", index=summary.index))
            enabled_col = "sku_enabled_store_count" if "sku_enabled_store_count" in summary.columns else "enabled_store_count"
            enabled = summary[enabled_col].map(_num).fillna(0) if enabled_col in summary.columns else pd.Series(0, index=summary.index)
            is_matched = wms.ne("\u5468\u4e94\u6570\u636e\u672a\u5339\u914d") & wms.ne("")
            is_enabled = enabled > 0
            is_success = is_matched & is_enabled
            summary["submission_success_status"] = np.where(is_success, SUBMISSION_SUCCESS, SUBMISSION_FAIL)
            reasons = []
            for idx in summary.index:
                parts = []
                if not is_matched.loc[idx]:
                    parts.append(WEEKLY_UNMATCHED)
                if not is_enabled.loc[idx]:
                    parts.append(ENABLED_ZERO)
                reasons.append("\uff1b".join(parts) if parts else "")
            summary["submission_failure_reasons"] = reasons
        # 有效计算近90天门店动销率SKU标记
        if "valid_sell_through_rate_flag" not in summary.columns:
            # P0修复: 优先使用B2A.8预计算的sell_through_rate_valid_flag(sku_sell_through_rate非NaN)
            if "sell_through_rate_valid_flag" in summary.columns:
                summary["valid_sell_through_rate_flag"] = summary["sell_through_rate_valid_flag"].astype(str).str.lower().map({"true": "True", "false": "False"}).fillna("False")
            else:
                summary["valid_sell_through_rate_flag"] = "False"
        # 近90天门店动销率分桶
        if "sell_through_rate_bucket" not in summary.columns:
            str_col = "store_sell_through_rate_90d" if "store_sell_through_rate_90d" in summary.columns else "sku_store_sell_through_rate_90d"
            if str_col in summary.columns and "valid_sell_through_rate_flag" in summary.columns:
                rates = summary[str_col].map(_num)
                valid = summary["valid_sell_through_rate_flag"].astype(str).str.lower().eq("true")
                bucket = pd.Series("", index=summary.index)
                bucket[valid & rates.eq(0)] = STR_ZERO
                bucket[valid & rates.gt(0) & rates.lt(0.5)] = STR_LOW
                summary["sell_through_rate_bucket"] = bucket
            else:
                summary["sell_through_rate_bucket"] = ""
        return summary

    def _compute_region_summary(self, detail: pd.DataFrame) -> pd.DataFrame:
        rows = []
        for region, group in detail.groupby("region_standard", sort=False):
            sku_col = "sku_code" if "sku_code" in group.columns else "sku_code_norm"
            sku_count = group[sku_col].nunique()
            enabled = _sum(group.get("enabled_store_count", pd.Series(dtype=str)))
            in_stock = _sum(group.get("in_stock_store_count", pd.Series(dtype=str)))
            rate = stock_rate(in_stock, enabled) if enabled and not math.isnan(enabled) else None
            # P1修复: 近90天剔除一盘货门店动销率 — 口径一致，分母只统计I列有值记录的G
            # Legacy Friday G/I calculation is deliberately isolated.  Only the
            # source-backed fields below are allowed to determine sell-through.
            if False and "sales_store_count_excluding_yipan" in group.columns:
                i_nums = group["sales_store_count_excluding_yipan"].map(_num)
                i_valid_mask = ~i_nums.map(math.isnan)
                sales_excl = float(i_nums[i_valid_mask].sum()) if i_valid_mask.any() else 0
                # 分母：只取I列有值记录对应的in_stock_store_count
                g_for_str = group.loc[i_valid_mask, "in_stock_store_count"].map(_num) if "in_stock_store_count" in group.columns else pd.Series(dtype=float)
                in_stock_for_str = float(g_for_str[~g_for_str.map(math.isnan)].sum()) if len(g_for_str) > 0 else 0
                i_has_valid = i_valid_mask.any() and sales_excl > 0
            else:
                sales_excl = 0
                in_stock_for_str = 0
                i_has_valid = False
            # 动销率有效条件：区域内至少有一条I列有值记录 且 对应G合计>0
            str_rate = _rate(sales_excl, in_stock_for_str) if i_has_valid and in_stock_for_str > 0 else None
            str_valid = "true" if (i_has_valid and in_stock_for_str > 0) else "false"
            source_num = _sum(group.get("sell_through_store_90d_with_yipan_count", pd.Series(dtype=str)))
            source_den = _sum(group.get("effective_calculation_store_90d_count", pd.Series(dtype=str)))
            str_rate = _rate(source_num, source_den) if source_den > 0 else None
            str_valid = "true" if source_den > 0 else "false"
            inv_matched = int(group.get("inventory_data_status", pd.Series(dtype=str)).ne(DATA_NA).sum())
            inv_unavail = int(group.get("inventory_data_status", pd.Series(dtype=str)).eq(DATA_NA).sum())
            may_qty = _sum(group.get("may_qty", pd.Series(dtype=str))) if "may_qty" in group.columns else 0
            jun_qty = _sum(group.get("jun_until_17_qty", pd.Series(dtype=str))) if "jun_until_17_qty" in group.columns else 0
            jan_jun = _sum(group.get("jan_to_jun17_qty", pd.Series(dtype=str))) if "jan_to_jun17_qty" in group.columns else 0
            biz = int(group.get("business_issue_tags", pd.Series(dtype=str)).str.strip().ne("").sum())
            cov = int(group.get("coverage_issue_tags", pd.Series(dtype=str)).str.strip().ne("").sum())
            dq = int(group.get("data_quality_tags", pd.Series(dtype=str)).str.strip().ne("").sum())
            rows.append({
                "region_standard": region, "sku_count": str(sku_count),
                "region_detail_count": str(len(group)),
                "enabled_store_count": str(int(enabled)) if not math.isnan(enabled) else "0",
                "in_stock_store_count": str(int(in_stock)) if not math.isnan(in_stock) else "0",
                "store_in_stock_rate": str(rate) if rate is not None else "",
                "store_sell_through_rate_90d_with_yipan": str(str_rate) if str_rate is not None else "",
                "stock_rate_valid": "true" if (enabled and not math.isnan(enabled) and enabled > 0) else "false",
                "sell_through_rate_valid": str_valid,
                "inventory_matched_region_count": str(inv_matched),
                "inventory_unavailable_region_count": str(inv_unavail),
                "may_qty": str(int(may_qty)) if not math.isnan(may_qty) else "0",
                "jun_until_17_qty": str(int(jun_qty)) if not math.isnan(jun_qty) else "0",
                "jan_to_jun17_qty": str(int(jan_jun)) if not math.isnan(jan_jun) else "0",
                "business_issue_sku_count": str(biz),
                "coverage_issue_sku_count": str(cov),
                "data_quality_issue_sku_count": str(dq),
            })
        return pd.DataFrame(rows)

    def _compute_purchaser_summary(self, detail: pd.DataFrame) -> pd.DataFrame:
        p_col = "purchaser" if "purchaser" in detail.columns else "purchaser_raw"
        rows = []
        for purchaser, group in detail.groupby(p_col, sort=False):
            sku_col = "sku_code" if "sku_code" in group.columns else "sku_code_norm"
            sku_count = group[sku_col].nunique()
            enabled = _sum(group.get("enabled_store_count", pd.Series(dtype=str)))
            in_stock = _sum(group.get("in_stock_store_count", pd.Series(dtype=str)))
            rate = stock_rate(in_stock, enabled) if enabled and not math.isnan(enabled) else None
            inv_matched = int(group.get("inventory_data_status", pd.Series(dtype=str)).ne(DATA_NA).sum())
            inv_unavail = int(group.get("inventory_data_status", pd.Series(dtype=str)).eq(DATA_NA).sum())
            may_qty = _sum(group.get("may_qty", pd.Series(dtype=str))) if "may_qty" in group.columns else 0
            jun_qty = _sum(group.get("jun_until_17_qty", pd.Series(dtype=str))) if "jun_until_17_qty" in group.columns else 0
            jan_jun = _sum(group.get("jan_to_jun17_qty", pd.Series(dtype=str))) if "jan_to_jun17_qty" in group.columns else 0
            biz = int(group.get("business_issue_tags", pd.Series(dtype=str)).str.strip().ne("").sum())
            cov = int(group.get("coverage_issue_tags", pd.Series(dtype=str)).str.strip().ne("").sum())
            dq = int(group.get("data_quality_tags", pd.Series(dtype=str)).str.strip().ne("").sum())
            rows.append({
                "purchaser": purchaser, "sku_count": str(sku_count),
                "region_detail_count": str(len(group)),
                "enabled_store_count": str(int(enabled)) if not math.isnan(enabled) else "0",
                "in_stock_store_count": str(int(in_stock)) if not math.isnan(in_stock) else "0",
                "store_in_stock_rate": str(rate) if rate is not None else "",
                "inventory_matched_region_count": str(inv_matched),
                "inventory_unavailable_region_count": str(inv_unavail),
                "may_qty": str(int(may_qty)) if not math.isnan(may_qty) else "0",
                "jun_until_17_qty": str(int(jun_qty)) if not math.isnan(jun_qty) else "0",
                "jan_to_jun17_qty": str(int(jan_jun)) if not math.isnan(jan_jun) else "0",
                "business_issue_sku_count": str(biz),
                "coverage_issue_sku_count": str(cov),
                "data_quality_issue_sku_count": str(dq),
            })
        return pd.DataFrame(rows)

    def _compute_gz_sz_pending(self, detail: pd.DataFrame) -> int:
        """P0修复: 不再按广深地区名称判断，仅根据实际inventory_data_status计算待补充SKU数"""
        if "inventory_data_status" not in detail.columns:
            return 0
        # 仅统计inventory_data_status为"数据暂缺"的记录（不再强制广深=暂缺）
        pending = detail[detail["inventory_data_status"].eq(DATA_NA)]
        sku_col = "sku_code" if "sku_code" in pending.columns else "sku_code_norm"
        return int(pending[sku_col].nunique()) if len(pending) > 0 else 0

    def health(self) -> dict[str, Any]:
        latest_meta = list(SALES_MONTH_OPTIONS.values())[-1]
        latest_month = str(latest_meta.get("value") or "")
        sales_period_label = str(latest_meta.get("display_period") or latest_meta.get("label") or "")
        recent_full_month = latest_month
        if latest_meta.get("is_mtd") and len(latest_month) == 7:
            latest_year, latest_month_number = (int(part) for part in latest_month.split("-"))
            previous_year = latest_year if latest_month_number > 1 else latest_year - 1
            previous_month = latest_month_number - 1 if latest_month_number > 1 else 12
            recent_full_month = f"{previous_year:04d}-{previous_month:02d}"

        manifest = getattr(self, "_active_manifest", {}) or {}
        data_updated_at = str(manifest.get("updated_at") or manifest.get("created_at") or self.loaded_at)
        formal_date = data_updated_at[:10].replace("-", ".") if data_updated_at else ""
        is_pointer_formal = bool(manifest and getattr(self, "_active_formal_data_dir", None))
        version_label = f"正式版 {formal_date}" if is_pointer_formal and formal_date else "验证版"
        result = {
            "status": "ok",
            "data_loaded": True,
            "loaded_at": self.loaded_at,
            "data_updated_at": data_updated_at,
            "data_version": "formal" if is_pointer_formal else "validation",
            "data_version_label": version_label,
            "data_source_kind": "formal-current-pointer" if is_pointer_formal else "validation-fallback",
            "data_batch_id": str(manifest.get("source_batch_id") or manifest.get("update_batch_id") or ""),
            "recent_full_month": recent_full_month,
            "latest_sales_end_date": sales_period_label,
            "sales_cutoff_date": _latest_sales_cutoff_date(),
        }
        if getattr(self, "_formal_version_info", None):
            result["data_version"] = f"formal:{self._formal_version_info.get('source_candidate_id', 'unknown')}"
            result["formal_version"] = self._formal_version_info
        return result

    def formal_update_status(self) -> dict[str, Any]:
        """只读接口：返回正式数据更新中心状态概览，不修改任何正式数据。"""
        fv = self._read_formal_version()
        current_version = {
            "formal_version_id": fv.get("formal_version_id", "") if fv else "",
            "promoted_at": fv.get("promoted_at", "") if fv else "",
            "source_candidate_id": fv.get("source_candidate_id", "") if fv else "",
            "previous_formal_data_version": fv.get("previous_formal_data_version", "") if fv else "",
        }
        staging_dir = ROOT / "data-staging" / "formal-update"
        staging_batches: list[dict[str, Any]] = []
        if staging_dir.exists():
            for batch_path in sorted(staging_dir.iterdir()):
                if batch_path.is_dir():
                    meta_path = batch_path / "metadata.json"
                    meta = {}
                    if meta_path.exists():
                        try:
                            meta = json.loads(meta_path.read_text(encoding="utf-8"))
                        except Exception:
                            pass
                    staging_batches.append({
                        "batch_id": meta.get("batch_id", batch_path.name),
                        "status": meta.get("status", "unknown"),
                        "created_at": meta.get("created_at", ""),
                    })
        candidates = self.candidates()
        available_candidates = [
            {
                "candidate_id": c.get("candidate_id", ""),
                "status": c.get("status", ""),
                "release_readiness": c.get("release_readiness", ""),
                "test_status": c.get("test_status", ""),
                "created_at": c.get("created_at", ""),
            }
            for c in candidates
            if c.get("status") == "unpublished" and not c.get("superseded_by")
        ]
        snapshots_dir = ROOT / "snapshots"
        snapshots: list[dict[str, Any]] = []
        if snapshots_dir.exists():
            for snap in sorted(snapshots_dir.iterdir()):
                if snap.is_dir() and snap.name.startswith("update_"):
                    snapshots.append({"snapshot_id": snap.name})
        # 计算正式指标
        sku_count = int(self.summary["sku_code"].nunique()) if "sku_code" in self.summary.columns else self.metrics.get("sku_count", 0)
        sku_region_count = len(self.detail)
        gmv = float(self.metrics.get("gmv") or 0) if "gmv" in self.metrics else (_sum(self.summary["gmv"]) if "gmv" in self.summary.columns else 0)
        gross_profit = float(self.metrics.get("gross_profit_amount") or 0) if "gross_profit_amount" in self.metrics else (_sum(self.summary["gross_profit_amount"]) if "gross_profit_amount" in self.summary.columns else 0)
        gross_margin_rate = self.metrics.get("gross_margin_rate")
        if gross_margin_rate is None:
            gross_margin_rate = _rate(gross_profit, gmv)
        return {
            "current_formal_version": current_version,
            "staging_batches": staging_batches,
            "available_candidates": available_candidates,
            "snapshots": snapshots,
            "formal_metrics": {
                "sku_count": sku_count,
                "sku_region_count": sku_region_count,
                "gmv": gmv,
                "gross_profit_amount": gross_profit,
                "gross_margin_rate": gross_margin_rate,
                "weighted_stock_rate": cap_stock_rate(_num(self.metrics.get("weighted_stock_rate", 0))),
            },
            "update_center_stage": "U1",
            "source_scan_enabled": False,
            "validation_enabled": False,
            "formal_update_enabled": False,
            "rollback_enabled": False,
            "notice": "当前为只读状态概览，不涉及源文件扫描、数据校验、指标重算、快照或正式更新操作。",
        }

    def _filtered_detail(self, filters: dict[str, Any]) -> pd.DataFrame:
        df = self.detail.copy()
        procurement_types = _csv_list(filters.get("procurement_type"))
        if procurement_types:
            df = df[df["procurement_type_standard"].isin(procurement_types)]
        regions = _csv_list(filters.get("region"))
        if regions:
            df = df[df["region_standard"].isin(regions)]
        purchasers = _csv_list(filters.get("purchaser"))
        if purchasers:
            df = df[df["purchaser"].isin(purchasers)]
        category_purchase_owners = _csv_list(filters.get("category_purchase_owner"))
        if category_purchase_owners:
            owner_by_sku = {
                str(sku): self.category_mapping.lookup(sku).category_purchase_owner
                for sku in df["sku_code"].astype(str).unique()
            }
            df = df[df["sku_code"].astype(str).map(owner_by_sku).isin(category_purchase_owners)]
        if filters.get("brand"):
            df = df[df["brand"].eq(filters["brand"])]
        meeting_types = _csv_list(filters.get("meeting_type"))
        if meeting_types and "meeting_type" in df.columns:
            df = df[df["meeting_type"].isin(meeting_types)]
        approval_months = _csv_list(filters.get("approval_month"))
        if approval_months:
            df = df[df["approval_month"].isin(approval_months)]
        if filters.get("inventory_status"):
            df = df[df["inventory_data_status"].eq(filters["inventory_status"])]
        keyword = str(filters.get("sku_keyword") or filters.get("keyword") or "").strip().lower()
        if keyword:
            sku_text = df["sku_code"].astype(str).str.lower()
            product_text = df["product_name"].astype(str).str.lower()
            spec_text = df["specification"].astype(str).str.lower() if "specification" in df.columns else pd.Series("", index=df.index)
            df = df[sku_text.str.contains(keyword, na=False) | product_text.str.contains(keyword, na=False) | spec_text.str.contains(keyword, na=False)]
        issue = filters.get("issue_type")
        if issue == "unbuilt":
            df = df[df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)]
        elif issue == "not_enabled":
            is_unbuilt = df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)
            enabled = df.get("enabled_store_count", pd.Series("", index=df.index)).map(_num)
            inv_status = df.get("inventory_data_status", pd.Series("", index=df.index)).astype(str).str.strip()
            unmatched = inv_status.eq("") | inv_status.eq(DATA_NA)
            df = df[(~is_unbuilt) & (unmatched | enabled.map(math.isnan) | enabled.eq(0))]
        elif issue == "no_stock":
            is_unbuilt = df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)
            enabled = df.get("enabled_store_count", pd.Series("", index=df.index)).map(_num)
            inv_status = df.get("inventory_data_status", pd.Series("", index=df.index)).astype(str).str.strip()
            unmatched = inv_status.eq("") | inv_status.eq(DATA_NA)
            not_enabled = (~is_unbuilt) & (unmatched | enabled.map(math.isnan) | enabled.eq(0))
            instock = df.get("in_stock_store_count", pd.Series("", index=df.index)).map(_num)
            source_denominator = df.get("effective_calculation_store_90d_count", pd.Series("", index=df.index)).map(_num)
            df = df[(~is_unbuilt) & ~not_enabled & enabled.gt(0) & instock.fillna(0).eq(0)]
        elif issue == "no_sell_through":
            is_unbuilt = df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)
            enabled = df.get("enabled_store_count", pd.Series("", index=df.index)).map(_num)
            instock = df.get("in_stock_store_count", pd.Series("", index=df.index)).map(_num)
            sell_raw = df.get("sell_through_store_90d_with_yipan_count", pd.Series("", index=df.index))
            sell = sell_raw.map(_num).fillna(0)
            inv_status = df.get("inventory_data_status", pd.Series("", index=df.index)).astype(str).str.strip()
            unmatched = inv_status.eq("") | inv_status.eq(DATA_NA)
            not_enabled = (~is_unbuilt) & (unmatched | enabled.map(math.isnan) | enabled.eq(0))
            df = df[(~is_unbuilt) & source_denominator.gt(0) & sell.eq(0)]
        elif issue == "rate_zero":
            df = df[df["business_issue_tags"].str.contains(RATE_ZERO, na=False)]
        elif issue == "low_rate":
            df = df[df["stock_rate_bucket"].isin([RATE_ZERO, POS_LOW])]
        elif issue == "positive_low_rate":
            df = df[df["stock_rate_bucket"].eq(POS_LOW)]
        elif issue == "stock_no_sales":
            df = df[df["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False)]
        elif issue == "inventory_pending":
            df = df[df["coverage_issue_tags"].str.contains(INV_PENDING, na=False)]
        elif issue == "data_quality":
            df = df[df["data_quality_tags"].ne("")]
        rate_range = filters.get("stock_rate_range")
        if rate_range:
            rates = df["store_in_stock_rate"].map(_num)
            if rate_range == "blank":
                df = df[rates.map(math.isnan)]
            elif rate_range == "zero":
                df = df[rates.eq(0)]
            elif rate_range == "lt50":
                df = df[rates.lt(0.5)]
            elif rate_range == "gte50":
                df = df[rates.ge(0.5)]
        return df

    def _h1_all_sales_frame(self) -> tuple[pd.DataFrame, dict[str, Any]]:
        """Read the H1 all-product denominator once and retain its source metadata."""
        return self._monthly_all_sales_frame()

        cached = getattr(self, "_h1_all_sales_cache", None)
        if cached is not None:
            return cached
        if not H1_ALL_SALES_FILE.exists():
            raise ValueError("blocking: \u672a\u627e\u5230H1\u5168\u54c1\u9500\u552e\u6570\u636e.xlsx")
        try:
            raw = pd.read_excel(H1_ALL_SALES_FILE, sheet_name=0, usecols="A:E", dtype=str)
        except Exception as exc:
            raise ValueError(f"blocking: \u65e0\u6cd5\u8bfb\u53d6H1\u5168\u54c1\u9500\u552e\u6570\u636e: {exc}") from exc
        expected = {"\u57ce\u5e02\u540d\u79f0", "\u9500\u552e\u6e20\u9053\u7c7b\u578b\u540d\u79f0", "\u5546\u54c1\u7f16\u7801", "\u5546\u54c1\u9500\u552e\u989d", "\u6bdb\u5229\u989d"}
        if not expected.issubset(raw.columns):
            raise ValueError("blocking: H1\u5168\u54c1\u9500\u552e\u6570\u636e\u672a\u8bc6\u522b\u57ce\u5e02\u3001\u6e20\u9053\u3001GMV\u6216\u6bdb\u5229\u989d\u5b57\u6bb5")
        frame = pd.DataFrame({
            "region_standard": raw["\u57ce\u5e02\u540d\u79f0"].map(_standard_region_from_h1_sales),
            "channel_standard": raw["\u9500\u552e\u6e20\u9053\u7c7b\u578b\u540d\u79f0"].map(_standard_sales_channel),
            "sku_code": raw["\u5546\u54c1\u7f16\u7801"].fillna("").astype(str).str.replace(r"\.0$", "", regex=True).str.strip(),
            "gmv": pd.to_numeric(raw["\u5546\u54c1\u9500\u552e\u989d"], errors="coerce").fillna(0.0),
            "gross_profit": pd.to_numeric(raw["\u6bdb\u5229\u989d"], errors="coerce").fillna(0.0),
        })
        metadata = {
            "file_name": H1_ALL_SALES_FILE.name,
            "sheet_name": "0",
            "city_field": "\u57ce\u5e02\u540d\u79f0",
            "channel_field": "\u9500\u552e\u6e20\u9053\u7c7b\u578b\u540d\u79f0",
            "gmv_field": "\u5546\u54c1\u9500\u552e\u989d",
            "gross_profit_field": "\u6bdb\u5229\u989d",
            "row_count": int(len(frame)),
            "hefei_to_changfeng_count": int(raw["\u57ce\u5e02\u540d\u79f0"].fillna("").astype(str).str.contains("\u5408\u80a5").sum()),
            "wuhan_to_hubei_count": int(raw["\u57ce\u5e02\u540d\u79f0"].fillna("").astype(str).str.contains("\u6b66\u6c49").sum()),
            "offline_row_count": int(frame["channel_standard"].eq("offline").sum()),
            "o2o_row_count": int(frame["channel_standard"].eq("o2o").sum()),
            "unknown_channel_count": int(frame["channel_standard"].eq("").sum()),
        }
        self._h1_all_sales_cache = (frame, metadata)
        return self._h1_all_sales_cache

    def _sales_share_detail(self, filters: dict[str, Any], detail: pd.DataFrame) -> dict[str, Any]:
        """Calculate filtered new-product sales against H1 all-product sales by city/channel."""
        source_audit = self._monthly_new_product_sales_audit()
        h1 = pd.DataFrame(source_audit.get("all_sales_by_region_channel", []))
        source = source_audit.get("source", {})
        selected_regions = set(_csv_list(filters.get("region"))) or set(FORMAL_REGIONS)
        denominator = h1[(h1["region_standard"].isin(selected_regions)) & h1["channel_standard"].isin(["o2o", "offline"])]

        real_detail = detail[~detail.get("is_unbuilt_sku", pd.Series("false", index=detail.index)).map(_is_unbuilt)]
        allowed_pairs = set(zip(
            real_detail.get("sku_code", pd.Series("", index=real_detail.index)).astype(str).str.strip(),
            real_detail.get("region_standard", pd.Series("", index=real_detail.index)).astype(str).str.strip(),
        ))
        new_source = self._monthly_new_product_sales_frame()
        pair_key = new_source["sku_code"].astype(str).str.strip() + "\t" + new_source["region_standard"].astype(str).str.strip()
        allowed_keys = {f"{sku}\t{region}" for sku, region in allowed_pairs}
        new_sales = new_source[pair_key.isin(allowed_keys) & new_source["channel_standard"].isin(["o2o", "offline"])].copy()

        def total(frame: pd.DataFrame) -> dict[str, float]:
            return {
                "gmv": float(frame["gmv"].sum()),
                "gross_profit": float(frame["gross_profit"].sum()),
            }

        new_o2o = total(new_sales[new_sales["channel_standard"].eq("o2o")])
        new_offline = total(new_sales[new_sales["channel_standard"].eq("offline")])
        total_o2o = denominator[denominator["channel_standard"].eq("o2o")]
        total_offline = denominator[denominator["channel_standard"].eq("offline")]
        total_by_channel = {
            "o2o": {"gmv": float(total_o2o["gmv"].sum()), "gross_profit": float(total_o2o["gross_profit"].sum())},
            "offline": {"gmv": float(total_offline["gmv"].sum()), "gross_profit": float(total_offline["gross_profit"].sum())},
        }
        new_by_channel = {"o2o": new_o2o, "offline": new_offline}
        new_by_channel["all"] = {
            "gmv": new_o2o["gmv"] + new_offline["gmv"],
            "gross_profit": new_o2o["gross_profit"] + new_offline["gross_profit"],
        }
        total_by_channel["all"] = {
            "gmv": total_by_channel["o2o"]["gmv"] + total_by_channel["offline"]["gmv"],
            "gross_profit": total_by_channel["o2o"]["gross_profit"] + total_by_channel["offline"]["gross_profit"],
        }
        labels = {"all": "all", "o2o": "o2o", "offline": "offline"}
        gmv_detail = {}
        profit_detail = {}
        gmv_city_detail = {}
        profit_city_detail = {}
        for key in labels:
            new_values = new_by_channel[key]
            total_values = total_by_channel[key]
            gmv_detail[key] = {
                "new_product_gmv": new_values["gmv"],
                "total_gmv": total_values["gmv"],
                "rate": _rate(new_values["gmv"], total_values["gmv"]),
            }
            profit_detail[key] = {
                "new_product_gross_profit": new_values["gross_profit"],
                "total_gross_profit": total_values["gross_profit"],
                "rate": _rate(new_values["gross_profit"], total_values["gross_profit"]),
            }
            channel_names = ["o2o", "offline"] if key == "all" else [key]
            city_rows_gmv = []
            city_rows_profit = []
            for region in sorted(selected_regions):
                new_city = new_sales[
                    new_sales["region_standard"].eq(region)
                    & new_sales["channel_standard"].isin(channel_names)
                ]
                total_city = denominator[
                    denominator["region_standard"].eq(region)
                    & denominator["channel_standard"].isin(channel_names)
                ]
                new_gmv = float(new_city["gmv"].sum())
                total_gmv = float(total_city["gmv"].sum())
                new_profit = float(new_city["gross_profit"].sum())
                total_profit = float(total_city["gross_profit"].sum())
                city_rows_gmv.append({
                    "region": region,
                    "new_value": new_gmv,
                    "total_value": total_gmv,
                    "rate": _rate(new_gmv, total_gmv),
                })
                city_rows_profit.append({
                    "region": region,
                    "new_value": new_profit,
                    "total_value": total_profit,
                    "rate": _rate(new_profit, total_profit),
                })
            rate_sort = lambda row: (row["rate"] is not None, row["rate"] or 0)
            gmv_city_detail[key] = sorted(city_rows_gmv, key=rate_sort, reverse=True)
            profit_city_detail[key] = sorted(city_rows_profit, key=rate_sort, reverse=True)
        return {
            "gmv_share": {
                **{key: item["rate"] for key, item in gmv_detail.items()},
                "city_detail": gmv_city_detail,
            },
            "gross_profit_share": {
                **{key: item["rate"] for key, item in profit_detail.items()},
                "city_detail": profit_city_detail,
            },
            "gmv_share_detail": gmv_detail,
            "gross_profit_share_detail": profit_detail,
            "gmv_share_city_detail": gmv_city_detail,
            "gross_profit_share_city_detail": profit_city_detail,
            "all_sales_source": {**source, "selected_regions": sorted(selected_regions)},
        }

    def _low_rate_city_detail(self, detail: pd.DataFrame, metric: str, filters: dict[str, Any]) -> list[dict[str, Any]]:
        """Return filter-aware per-city low-rate counts without changing card metrics."""
        requested_regions = set(_csv_list(filters.get("region"))) or set(FORMAL_REGIONS)
        scoped = detail[detail["region_standard"].astype(str).isin(requested_regions)].copy()
        if metric == "stock":
            low = scoped.get("stock_rate_bucket", pd.Series("", index=scoped.index)).isin([RATE_ZERO, POS_LOW])
            scoped["_low_rate"] = scoped.get("store_in_stock_rate", pd.Series("", index=scoped.index)).map(_num)
        else:
            valid = scoped.get(
                "sell_through_rate_with_yipan_valid_flag", pd.Series("false", index=scoped.index)
            ).astype(str).str.lower().eq("true")
            scoped["_low_rate"] = scoped.get(
                "store_sell_through_rate_90d_with_yipan", pd.Series("", index=scoped.index)
            ).map(_num)
            low = valid & scoped["_low_rate"].lt(0.5)
        # A SKU can be low in more than one city. Attribute it once to its lowest-rate
        # city so the 11-city sum remains identical to the unique-SKU card metric.
        region_order = {region: index for index, region in enumerate(FORMAL_REGIONS)}
        low_rows = scoped[low].copy()
        low_rows["_region_order"] = low_rows["region_standard"].map(region_order).fillna(len(region_order))
        low_rows = low_rows.sort_values(["_low_rate", "_region_order"], na_position="last").drop_duplicates("sku_code")
        rows = []
        for region in FORMAL_REGIONS:
            if region not in requested_regions:
                continue
            group = low_rows[low_rows["region_standard"].astype(str).eq(region)]
            central = group[group["procurement_type_standard"].astype(str).str.contains(JC, na=False)]
            local = group[group["procurement_type_standard"].astype(str).str.contains(DC, na=False)]
            rows.append({
                "region": region,
                "total_count": int(group["sku_code"].nunique()),
                "central_procurement_count": int(central["sku_code"].nunique()),
                "local_procurement_count": int(local["sku_code"].nunique()),
            })
        return sorted(rows, key=lambda row: row["total_count"], reverse=True)

    def summary_cards(self, filters: dict[str, Any] | None = None) -> dict[str, Any]:
        normalized = filters or {}
        cache_key = json.dumps(normalized, ensure_ascii=False, sort_keys=True)
        with self._response_cache_lock:
            if cache_key not in self._summary_response_cache:
                self._summary_response_cache[cache_key] = self._summary_cards_uncached(normalized)
            return self._summary_response_cache[cache_key]

    def _summary_cards_uncached(self, filters: dict[str, Any] | None = None) -> dict[str, Any]:
        filters = filters or {}
        df = self._filtered_detail(filters)
        sku_df = self.summary
        if filters:
            sku_codes = set(df["sku_code"].unique())
            sku_df = sku_df[sku_df["sku_code"].isin(sku_codes)]
        # When candidate data has stock_rate_valid_for_formal_metric, filter detail for weighted rate
        if "stock_rate_valid_for_formal_metric" in df.columns:
            valid_df = df[df["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")]
        else:
            valid_df = df
        den = _sum(valid_df["stock_rate_denominator"])
        num = _sum(valid_df["stock_rate_numerator"])
        stock_bucket = sku_df.get("stock_rate_bucket", pd.Series("", index=sku_df.index))
        total_low = int(stock_bucket.isin([RATE_ZERO, POS_LOW]).sum())
        zero = int(stock_bucket.eq(RATE_ZERO).sum())
        pos_low = int(stock_bucket.eq(POS_LOW).sum())
        # 近90天门店动销率指标
        # 新口径：以明细中的含一盘货动销率有效标记按唯一SKU统计。
        detail_sell_valid = df.get("sell_through_rate_with_yipan_valid_flag", pd.Series("false", index=df.index)).astype(str).str.lower().eq("true")
        real_detail = df[~df.get("is_unbuilt_sku", pd.Series("false", index=df.index)).astype(str).str.lower().eq("true")]
        valid_str_count = int(real_detail[detail_sell_valid.reindex(real_detail.index, fill_value=False)]["sku_code"].nunique())
        rate_series = df.get("store_sell_through_rate_90d_with_yipan", pd.Series("", index=df.index)).map(_num)
        str_bucket = pd.Series("", index=df.index)
        str_bucket[detail_sell_valid & rate_series.eq(0)] = STR_ZERO
        str_bucket[detail_sell_valid & rate_series.gt(0) & rate_series.lt(0.5)] = STR_LOW
        sku_buckets = pd.DataFrame({"sku": real_detail["sku_code"], "bucket": str_bucket.reindex(real_detail.index, fill_value="")}).groupby("sku")["bucket"].agg(lambda x: STR_ZERO if STR_ZERO in x.unique() else (STR_LOW if STR_LOW in x.unique() else ""))
        low_str_total = int(sku_buckets.isin([STR_ZERO, STR_LOW]).sum())
        str_zero_count = int(sku_buckets.eq(STR_ZERO).sum())
        str_pos_low_count = int(sku_buckets.eq(STR_LOW).sum())
        # P1: 集采/地采成功率（基于weekly_match_status + enabled_store_count）
        sub_status = sku_df.get("submission_success_status", pd.Series("", index=sku_df.index))
        by_type = {}
        for ptype in [JC, DC]:
            part = sku_df[sku_df["procurement_type_standard"].str.contains(ptype, na=False)]
            detail_part = valid_df[valid_df["procurement_type_standard"].eq(ptype)]
            ptype_total = int(part["sku_code"].nunique())
            ptype_success = int(part[sub_status.reindex(part.index).eq(SUBMISSION_SUCCESS)].shape[0]) if ptype_total > 0 else 0
            by_type[ptype] = {
                "sku_count": ptype_total,
                "weighted_stock_rate": stock_rate(_sum(detail_part["stock_rate_numerator"]), _sum(detail_part["stock_rate_denominator"])),
                "low_stock_rate_total_sku_count": int(part.get("stock_rate_bucket", pd.Series("", index=part.index)).isin([RATE_ZERO, POS_LOW]).sum()),
                "success_sku_count": ptype_success,
                "total_sku_count": ptype_total,
                "rate": _rate(ptype_success, ptype_total),
            }
        # P1: 顶层集采/地采成功率结构
        jc_part = sku_df[sku_df["procurement_type_standard"].str.contains(JC, na=False)]
        dc_part = sku_df[sku_df["procurement_type_standard"].str.contains(DC, na=False)]
        jc_total = int(jc_part["sku_code"].nunique())
        dc_total = int(dc_part["sku_code"].nunique())
        jc_success = int(jc_part[sub_status.reindex(jc_part.index).eq(SUBMISSION_SUCCESS)].shape[0]) if jc_total > 0 else 0
        dc_success = int(dc_part[sub_status.reindex(dc_part.index).eq(SUBMISSION_SUCCESS)].shape[0]) if dc_total > 0 else 0
        total_sku = int(sku_df["sku_code"].nunique())
        real_df = df
        if "is_unbuilt_sku" in real_df.columns:
            real_df = real_df[real_df["is_unbuilt_sku"].astype(str).str.lower().ne("true")]
        if "stock_rate_valid_flag" in sku_df.columns:
            valid_stock_count = int(sku_df["stock_rate_valid_flag"].astype(str).str.lower().eq("true").sum())
        elif "valid_stock_rate_sku_count" in self.metrics and not filters:
            valid_stock_count = int(self.metrics.get("valid_stock_rate_sku_count") or 0)
        elif "stock_rate_valid_flag" in real_df.columns:
            valid_stock_count = int(real_df[real_df["stock_rate_valid_flag"].astype(str).str.lower().eq("true")]["sku_code"].nunique())
        elif "store_in_stock_rate" in sku_df.columns:
            valid_stock_count = int(sku_df["store_in_stock_rate"].map(lambda x: not math.isnan(_num(x))).sum())
        else:
            valid_stock_count = 0
        if not filters:
            valid_str_count = int(self.metrics.get("valid_sell_through_rate_sku_count", valid_str_count) or 0)
            low_str_total = int(self.metrics.get("low_sell_through_rate_total_sku_count", low_str_total) or 0)
            str_zero_count = int(self.metrics.get("zero_sell_through_rate_sku_count", str_zero_count) or 0)
            str_pos_low_count = int(self.metrics.get("positive_low_sell_through_rate_sku_count", str_pos_low_count) or 0)
            total_low = int(self.metrics.get("low_stock_rate_total_sku_count", total_low) or 0)
            zero = int(self.metrics.get("zero_stock_rate_sku_count", zero) or 0)
            pos_low = int(self.metrics.get("positive_low_stock_rate_sku_count", pos_low) or 0)
            jc_success = int(self.metrics.get("central_procurement_success_count", jc_success) or 0)
            dc_success = int(self.metrics.get("local_procurement_success_count", dc_success) or 0)
            jc_total = int(self.metrics.get("central_procurement_sku_count", jc_total) or 0)
            dc_total = int(self.metrics.get("local_procurement_sku_count", dc_total) or 0)
        has_stock_no_sales = 0
        if "in_stock_but_may_sales_zero_flag" in sku_df.columns:
            has_stock_no_sales = int(sku_df["in_stock_but_may_sales_zero_flag"].astype(str).str.lower().eq("true").sum())
        elif "business_issue_tags" in sku_df.columns:
            has_stock_no_sales = int(sku_df["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False).sum())
        elif not filters:
            has_stock_no_sales = int(self.metrics.get("has_stock_no_recent_sales_sku_count", 0) or 0)
        inventory_matched = int(sku_df["inventory_matched_region_count"].map(_num).sum()) if "inventory_matched_region_count" in sku_df.columns else 0
        target_regions = int(sku_df["target_region_count"].map(_num).sum()) if "target_region_count" in sku_df.columns else 0
        central_success_rate = self.metrics.get("central_procurement_success_rate") if not filters else None
        local_success_rate = self.metrics.get("local_procurement_success_rate") if not filters else None
        sales_shares = self._sales_share_detail(filters, df)
        filtered_gmv = sales_shares["gmv_share_detail"]["all"]["new_product_gmv"]
        filtered_profit = sales_shares["gross_profit_share_detail"]["all"]["new_product_gross_profit"]
        low_stock_detail = self._low_rate_city_detail(df, "stock", filters)
        low_sell_detail = self._low_rate_city_detail(df, "sell_through", filters)
        total_low = sum(row["total_count"] for row in low_stock_detail)
        low_str_total = sum(row["total_count"] for row in low_sell_detail)
        return {
            "sku_count": total_sku,
            "sku_region_count": len(df),
            "central_procurement_sku_count": jc_total,
            "local_procurement_sku_count": dc_total,
            **_problem_distribution_from_detail(df),
            "issue_summary": _issue_summary_from_detail(df),
            "valid_stock_rate_sku_count": valid_stock_count,
            "valid_sell_through_rate_sku_count": valid_str_count,
            "weighted_stock_rate": stock_rate(num, den),
            "zero_stock_rate_sku_count": zero,
            "positive_low_stock_rate_sku_count": pos_low,
            "low_stock_rate_total_sku_count": total_low,
            "low_sell_through_rate_total_sku_count": low_str_total,
            "zero_sell_through_rate_sku_count": str_zero_count,
            "positive_low_sell_through_rate_sku_count": str_pos_low_count,
            "low_rate_ratio_denominator": valid_stock_count,
            "has_stock_no_recent_sales_sku_count": has_stock_no_sales,
            "gz_sz_inventory_pending_sku_count": self.validation_metrics["gz_sz_inventory_pending_distinct_sku_count"],
            "inventory_coverage_rate": _rate(inventory_matched, target_regions),
            "gmv": self.metrics.get("gmv") if not filters else filtered_gmv,
            "gross_profit_amount": self.metrics.get("gross_profit_amount") if not filters else filtered_profit,
            "gross_margin_rate": self.metrics.get("gross_margin_rate") if not filters else _rate(filtered_profit, filtered_gmv),
            "top_cards": {
                "sku_count": total_sku,
                "gmv": self.metrics.get("gmv") if not filters else filtered_gmv,
                "gross_profit": self.metrics.get("gross_profit_amount") if not filters else filtered_profit,
                "gross_margin_rate": self.metrics.get("gross_margin_rate") if not filters else _rate(filtered_profit, filtered_gmv),
                "low_stock_rate_count": total_low,
                "low_sell_through_rate_count": low_str_total,
            },
            "low_stock_rate_detail": low_stock_detail,
            "low_sell_through_rate_detail": low_sell_detail,
            **sales_shares,
            "central_procurement_success": {
                "rate": central_success_rate if central_success_rate is not None else _rate(jc_success, jc_total),
                "success_sku_count": jc_success,
                "total_sku_count": jc_total,
            },
            "local_procurement_success": {
                "rate": local_success_rate if local_success_rate is not None else _rate(dc_success, dc_total),
                "success_sku_count": dc_success,
                "total_sku_count": dc_total,
            },
            "by_procurement_type": by_type,
        }

    def regions(self) -> list[dict[str, Any]]:
        # 区域双指标图与城市汇总表统一从当前城市×SKU明细聚合，避免读取废弃旧动销字段。
        city = compute_city_summary_frame(self.detail)
        rows = []
        for _, row in city.iterrows():
            if str(row.get("region_standard")) == "总计":
                continue
            item = row.to_dict()
            item["store_in_stock_rate"] = item.get("store_stock_rate")
            item["store_sell_through_rate_90d_with_yipan"] = item.get("store_sell_through_rate_90d_with_yipan")
            rows.append(_clean_record(item))
        return rows

    def city_summary(self, filters: dict[str, Any] | None = None) -> list[dict[str, Any]]:
        df = self._filtered_detail(filters or {})
        city_df = compute_city_summary_frame(df)
        return [_clean_record(r) for r in city_df.to_dict(orient="records")]

    def report_city_indicators(self, filters: dict[str, Any] | None = None) -> list[dict[str, Any]]:
        df = self._filtered_detail(filters or {}).copy()
        if df.empty:
            return []
        is_unbuilt = df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)
        real = df[~is_unbuilt].copy()
        rows: list[dict[str, Any]] = []
        for region in FORMAL_REGIONS:
            include = real.apply(
                lambda row: region in _report_city_regions(row.get("standard_city_scope") or row.get("report_city_raw") or row.get("raw_scope")),
                axis=1,
            )
            group = real[include & real["region_standard"].astype(str).eq(region)]
            enabled = group.get("enabled_store_count", pd.Series("", index=group.index)).map(_num)
            in_stock = group.get("in_stock_store_count", pd.Series("", index=group.index)).map(_num)
            sell_with_yipan = group.get("sell_through_store_90d_with_yipan_count", pd.Series("", index=group.index)).map(_num)
            effective_stores = group.get("effective_calculation_store_90d_count", pd.Series("", index=group.index)).map(_num)
            enabled_valid = enabled[~enabled.map(math.isnan)]
            in_stock_valid = in_stock[~in_stock.map(math.isnan)]
            sell_valid = sell_with_yipan[~sell_with_yipan.map(math.isnan)]
            enabled_sum = float(enabled_valid.sum()) if len(enabled_valid) else 0.0
            in_stock_sum = float(in_stock_valid.sum()) if len(in_stock_valid) else 0.0
            sell_sum = float(sell_valid.sum()) if len(sell_valid) else 0.0
            effective_valid = effective_stores[~effective_stores.map(math.isnan)]
            effective_sum = float(effective_valid.sum()) if len(effective_valid) else 0.0
            rows.append(_clean_record({
                "region_standard": region,
                "basis": "\u63d0\u62a5\u57ce\u5e02\u00d7SKU",
                "reported_city_sku_count": int(len(group)),
                "enabled_store_sum": enabled_sum,
                "in_stock_store_sum": in_stock_sum,
                "store_stock_rate": stock_rate(in_stock_sum, enabled_sum),
                "sell_through_store_90d_with_yipan_sum": sell_sum,
                "effective_calculation_store_90d_sum": effective_sum,
                "store_sell_through_rate_90d_with_yipan": _rate(sell_sum, effective_sum),
            }))
        return rows

    def purchasers(self) -> list[dict[str, Any]]:
        return [_clean_record(r) for r in self.purchaser.to_dict(orient="records")]

    def category_purchase_owners(self) -> list[str]:
        """Distinct nonblank options for the independent procurement-owner filter."""
        return sorted({
            self.category_mapping.lookup(sku).category_purchase_owner
            for sku in self.detail["sku_code"].astype(str).unique()
            if self.category_mapping.lookup(sku).category_purchase_owner
        })

    def approval_months(self) -> list[str]:
        """返回所有可用的过会月份列表，用于筛选器。"""
        if "approval_month" in self.detail.columns:
            months = sorted(self.detail["approval_month"].unique().tolist())
            # 过滤空值和不适用
            return [m for m in months if m and m != "\u4e0d\u9002\u7528"]
        return []

    def products(self, filters: dict[str, Any]) -> dict[str, Any]:
        df = self._filtered_detail(filters)
        sort_field = filters.get("sort_field") or "overall_issue_level"
        sort_order = filters.get("sort_order") or "descend"
        if sort_field in df.columns:
            df = df.sort_values(sort_field, ascending=(sort_order == "ascend"))
        page = max(int(filters.get("page") or 1), 1)
        page_size = min(max(int(filters.get("page_size") or 20), 1), 200)
        total = len(df)
        start = (page - 1) * page_size
        rows = df.iloc[start:start + page_size].to_dict(orient="records")
        return {"total": total, "page": page, "page_size": page_size, "items": [_clean_record(r) for r in rows]}

    def _paginate(self, df: pd.DataFrame, filters: dict[str, Any], page_size_cap: int = 500) -> tuple[pd.DataFrame, int, int, int]:
        page = max(int(filters.get("page") or 1), 1)
        page_size = min(max(int(filters.get("page_size") or 20), 1), page_size_cap)
        total = len(df)
        start = (page - 1) * page_size
        return df.iloc[start:start + page_size], total, page, page_size

    def _interactive_detail_frame(
        self,
        rows: list[dict[str, Any]],
        filters: dict[str, Any],
        field_types: dict[str, str],
    ) -> pd.DataFrame:
        """Apply UI column filters and stable typed sorting to the complete row set."""
        df = pd.DataFrame(rows)
        raw_filters = filters.get("column_filters") or "{}"
        try:
            column_filters = json.loads(raw_filters) if isinstance(raw_filters, str) else dict(raw_filters)
        except (TypeError, ValueError, json.JSONDecodeError):
            column_filters = {}

        def is_blank(value: Any) -> bool:
            if value is None or (isinstance(value, float) and math.isnan(value)):
                return True
            return str(value).strip() in {"", "-", "--", "None", "null", "undefined", "nan"}

        for field, query in column_filters.items():
            if field not in df.columns:
                continue
            needle = str(query or "").strip()
            if not needle:
                continue
            if needle == "-":
                df = df[df[field].map(is_blank)]
                continue
            kind = field_types.get(field, "text")
            if kind == "pct":
                normalized = needle.rstrip("%").replace(",", "").strip()
                display = df[field].map(
                    lambda value: "" if is_blank(value) else f"{float(value) * 100:g}"
                )
            elif kind in {"int", "num"}:
                normalized = needle.replace(",", "").strip()
                display = df[field].map(
                    lambda value: "" if is_blank(value) else f"{float(value):g}"
                )
            else:
                normalized = needle.casefold()
                display = df[field].map(lambda value: "" if is_blank(value) else str(value).casefold())
            df = df[display.str.contains(normalized, regex=False, na=False)]

        sort_field = str(filters.get("sort_field") or "").strip()
        sort_order = str(filters.get("sort_order") or "").strip()
        if sort_field in df.columns and sort_order in {"asc", "desc"}:
            kind = field_types.get(sort_field, "text")
            if kind in {"int", "num", "pct"}:
                sort_values = pd.to_numeric(df[sort_field], errors="coerce")
            elif kind == "date":
                sort_values = pd.to_datetime(df[sort_field], errors="coerce")
            else:
                sort_values = df[sort_field].map(
                    lambda value: None if is_blank(value) else str(value).casefold()
                )
            df = (
                df.assign(_interactive_sort=sort_values)
                .sort_values(
                    "_interactive_sort",
                    ascending=sort_order == "asc",
                    na_position="last",
                    kind="stable",
                )
                .drop(columns=["_interactive_sort"])
            )
        return df

    def _base_detail_record(self, row: pd.Series) -> dict[str, Any]:
        unbuilt = _is_unbuilt(row.get("is_unbuilt_sku"))
        sku = _api_blank(row.get("sku_code_display") or row.get("sku_code"))
        if unbuilt:
            sku = "\u672a\u5efa\u7801"
        category = self.category_mapping.lookup(row.get("sku_code_display") or row.get("sku_code"))
        return {
            "region_standard": _api_blank(row.get("region_standard")),
            "sku_code": sku,
            "product_name": _api_blank(row.get("product_name")),
            "specification": _api_blank(row.get("specification")),
            "manufacturer": _api_blank(row.get("manufacturer")),
            "first_category": category.first_category,
            "second_category": category.second_category,
            "category_owner": category.category_owner,
            "category_purchase_owner": category.category_purchase_owner,
            "procurement_type_standard": _api_blank(row.get("procurement_type_standard")),
            "purchaser": _api_blank(row.get("purchaser")),
            "meeting_type": _api_blank(row.get("meeting_type")),
            "approval_month": _api_blank(row.get("approval_month")),
            "report_city_raw": _api_blank(row.get("report_city_raw")),
            "is_unbuilt_sku": unbuilt,
        }

    def _sku_detail_rows(self, df: pd.DataFrame, *, include_weekly_inventory: bool = True) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        inventory_col = next((c for c in ["store_inventory_qty", "store_inventory_count", "store_inventory_sum", "inventory_store_count"] if c in df.columns), None)
        weekly_inventory = {} if inventory_col or not include_weekly_inventory else self._weekly_inventory_map()
        for _, row in df.iterrows():
            item = self._base_detail_record(row)
            if item["is_unbuilt_sku"]:
                item.update({
                    "store_inventory": "-",
                    "enabled_store_count": "-",
                    "in_stock_store_count": "-",
                    "store_in_stock_rate": "-",
                    "sell_through_store_90d_with_yipan_count": "-",
                    "store_sell_through_rate_90d_with_yipan": "-",
                })
            else:
                weekly_key = (str(row.get("sku_code") or row.get("sku_code_norm") or "").strip(), str(row.get("region_standard") or "").strip())
                inventory_value = row.get(inventory_col) if inventory_col else weekly_inventory.get(weekly_key, "-")
                item.update({
                    "store_inventory": _api_number(inventory_value),
                    "enabled_store_count": _api_number(row.get("enabled_store_count")),
                    "in_stock_store_count": _api_number(row.get("in_stock_store_count")),
                    "store_in_stock_rate": _api_stock_rate(row.get("in_stock_store_count"), row.get("enabled_store_count")),
                    "sell_through_store_90d_with_yipan_count": _api_number(row.get("sell_through_store_90d_with_yipan_count")),
                    "sell_through_store_90d_excluding_yipan_count": _api_number(row.get("sell_through_store_90d_excluding_yipan_count")),
                    "effective_calculation_store_90d_count": _api_number(row.get("effective_calculation_store_90d_count")),
                    "store_sell_through_rate_90d_with_yipan": _api_blank(row.get("store_sell_through_rate_90d_with_yipan")),
                    "store_sell_through_rate_90d_excluding_yipan": _api_blank(row.get("store_sell_through_rate_90d_excluding_yipan")),
                })
            if "issue_type" in row.index:
                issue_labels = {
                    "unbuilt": "未建码",
                    "not_enabled": "未启用",
                    "no_stock": "无现货",
                    "no_sell_through": "无动销",
                }
                item["issue_type"] = issue_labels.get(str(row.get("issue_type") or ""), _api_blank(row.get("issue_type")))
                item["issue_reason"] = _api_blank(row.get("issue_reason"))
            rows.append(item)
        return rows

    def sku_detail(self, filters: dict[str, Any]) -> dict[str, Any]:
        base_filters = {k: v for k, v in filters.items() if k not in {"page", "page_size", "sort_field", "sort_order", "column_filters"}}
        cache_key = json.dumps(base_filters, ensure_ascii=False, sort_keys=True)
        rows = self._sku_detail_rows_cache.get(cache_key)
        if rows is None:
            rows = self._sku_detail_rows(self._filtered_detail(base_filters))
            self._sku_detail_rows_cache[cache_key] = rows
        field_types = {
            "approval_month": "date", "store_inventory": "num",
            "enabled_store_count": "int", "in_stock_store_count": "int",
            "store_in_stock_rate": "pct",
            "sell_through_store_90d_with_yipan_count": "int",
            "store_sell_through_rate_90d_with_yipan": "pct",
        }
        df = self._interactive_detail_frame(rows, filters, field_types)
        if not filters.get("sort_field") and {"region_standard", "sku_code"}.issubset(df.columns):
            df = df.sort_values(["region_standard", "sku_code"], kind="stable")
        page_df, total, page, page_size = self._paginate(df, filters)
        return {"total": total, "page": page, "page_size": page_size, "items": page_df.to_dict(orient="records")}

    def issue_preview(self, filters: dict[str, Any]) -> dict[str, Any]:
        """Return issue previews at either whole-SKU or city-SKU grain."""
        dimension = str(filters.get("dimension") or "city_sku").strip()
        if dimension not in {"sku", "city_sku"}:
            raise ValueError("dimension must be sku or city_sku")
        issue_type = str(filters.get("issue_type") or "").strip()
        if issue_type not in {"unbuilt", "not_enabled", "no_stock", "no_sell_through"}:
            raise ValueError("issue_type must be a supported problem category")

        base_filters = {k: v for k, v in filters.items() if k not in {"issue_type", "dimension", "page", "page_size"}}
        source_df = self._filtered_detail(base_filters)
        issue_summary = _issue_summary_from_detail(source_df)
        cache_key = f"{issue_type}|{dimension}|{json.dumps(base_filters, ensure_ascii=False, sort_keys=True)}"
        rows = self._issue_preview_rows_cache.get(cache_key)
        if rows is None:
            if dimension == "city_sku":
                masks, reasons = _city_issue_masks(source_df)
                df = source_df[masks[issue_type]].copy()
                df["issue_type"] = issue_type
                df["issue_reason"] = reasons.loc[df.index]
            else:
                df = _sku_issue_preview_frame(source_df)
                df = df[df.get("issue_type", pd.Series("", index=df.index)).eq(issue_type)].copy()
            if "region_standard" in df.columns and dimension == "city_sku":
                df = df.sort_values(["region_standard", "sku_code"], kind="stable")
            elif "sku_code" in df.columns:
                df = df.sort_values(["sku_code"], kind="stable")
            rows = self._sku_detail_rows(df, include_weekly_inventory=False)
            self._issue_preview_rows_cache[cache_key] = rows
        page_df, total, page, page_size = self._paginate(pd.DataFrame(rows), filters, page_size_cap=200)
        return {
            "issue_type": issue_type,
            "dimension": dimension,
            "issue_summary": issue_summary,
            "total": total,
            "page": page,
            "page_size": page_size,
            "items": page_df.to_dict(orient="records"),
        }

    def _weekly_inventory_map(self) -> dict[tuple[str, str], Any]:
        cache = getattr(self, "_weekly_inventory_cache", None)
        if cache is not None:
            return cache
        result: dict[tuple[str, str], Any] = {}
        files = sorted(
            [p for p in [*WEEKLY_DATA_DIR.glob("*.csv"), *WEEKLY_DATA_DIR.glob("*.xlsx")] if p.name != "新品动销率.csv"],
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        if not files:
            self._weekly_inventory_cache = result
            return result
        try:
            try:
                from . import update_service
            except ImportError:
                from backend.app.services import update_service
            df = update_service._read_excel_safe(files[0], kind="weekly")
            if df is None or len(df) == 0:
                self._weekly_inventory_cache = result
                return result
            mapping = update_service._field_mapping(df.columns.tolist())
            sku_col = mapping.get("sku_code")
            region_col = mapping.get("region")
            inventory_col = mapping.get("physical_stock_qty")
            if not sku_col or not region_col or not inventory_col:
                self._weekly_inventory_cache = result
                return result
            work = pd.DataFrame({
                "sku_code": df[sku_col].astype(str).str.strip(),
                "region_standard": df[region_col].map(update_service._standardize_weekly_region),
                "store_inventory": df[inventory_col],
            })
            for (sku, region), group in work.groupby(["sku_code", "region_standard"], sort=False):
                nums = group["store_inventory"].map(_num)
                valid = nums[~nums.map(math.isnan)]
                if len(valid) > 0:
                    result[(str(sku), str(region))] = float(valid.sum())
        except Exception:
            result = {}
        self._weekly_inventory_cache = result
        return result

    def _monthly_all_sales_frame(self) -> tuple[pd.DataFrame, dict[str, Any]]:
        """Read only the seven supported monthly all-product files and normalize them once."""
        cached = getattr(self, "_monthly_all_sales_cache", None)
        if cached is not None:
            return cached
        candidates = sorted([*SALES_DATA_DIR.glob("*.csv"), *SALES_DATA_DIR.glob("*.xlsx")])
        by_stem: dict[str, list[Path]] = {}
        for path in candidates:
            by_stem.setdefault(path.stem, []).append(path)
        frames: list[pd.DataFrame] = []
        source_files: list[dict[str, Any]] = []
        ignored = [
            {"file_name": path.name, "status": "ignored", "reason": "不是1-7月指定的全品销售文件"}
            for path in candidates if path.stem not in {m["file_name"] for m in SALES_MONTH_OPTIONS.values()}
        ]
        aliases = {
            "region_raw": ["城市", "城市名称"],
            "channel_raw": ["销售渠道", "销售渠道类型名称"],
            "sku_code": ["SKU", "商品编码", "sku_id", "商品id"],
            "sales_qty": ["销量", "商品销量", "销售数量", "总销量_剔除一盘货"],
            "gmv": ["销售额", "商品销售额", "GMV", "总销售额"],
            "gross_profit": GROSS_PROFIT_ALIASES,
        }
        for month, meta in SALES_MONTH_OPTIONS.items():
            paths = by_stem.get(meta["file_name"], [])
            if len(paths) != 1:
                raise ValueError(f"blocking: {meta['file_name']} 文件{'缺失' if not paths else '重复'}")
            path = paths[0]
            if path.suffix.lower() == ".csv":
                try:
                    raw = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
                except UnicodeDecodeError:
                    raw = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="gbk")
            else:
                raw = pd.read_excel(path, dtype=str, keep_default_na=False)
            raw = normalize_frame_columns(raw)
            mapping = resolve_field_aliases(raw.columns, aliases)
            missing = [key for key, name in mapping.items() if not name]
            if missing:
                raise ValueError(f"blocking: {path.name} 缺少关键字段 {','.join(missing)}")
            def as_number(series: pd.Series) -> pd.Series:
                return pd.to_numeric(series.astype(str).str.replace(",", "", regex=False).replace({"": "0", "-": "0", "NULL": "0", "null": "0"}), errors="coerce").fillna(0.0)
            frame = pd.DataFrame({
                "sales_month": meta["value"],
                "region_raw": raw[mapping["region_raw"]].astype(str).str.strip(),
                "channel_raw": raw[mapping["channel_raw"]].astype(str).str.strip(),
                "sku_code": raw[mapping["sku_code"]].map(normalize_sku_code),
                "sales_qty": as_number(raw[mapping["sales_qty"]]),
                "gmv": as_number(raw[mapping["gmv"]]),
                "gross_profit": as_number(raw[mapping["gross_profit"]]),
            })
            frame["region_standard"] = frame["region_raw"].map(_standard_region_from_sales)
            frame["channel_standard"] = frame["channel_raw"].map(_standard_sales_channel)
            unknown_city = ~frame["region_standard"].isin(FORMAL_REGIONS)
            file_warnings = []
            if int(unknown_city.sum()):
                file_warnings.append({"type": "unknown_city", "count": int(unknown_city.sum())})
            if int(frame["channel_standard"].eq("").sum()):
                file_warnings.append({"type": "unknown_channel", "count": int(frame["channel_standard"].eq("").sum())})
            source_files.append({
                "month": meta["value"], "file_name": path.name, "row_count": int(len(frame)),
                "field_mapping": mapping, "status": "recognized",
                "unknown_city_count": int(unknown_city.sum()),
                "unknown_channel_count": int(frame["channel_standard"].eq("").sum()),
                "sales_end_date": meta.get("sales_end_date", ""),
                "warnings": file_warnings,
            })
            frames.append(frame)
        all_sales = pd.concat(frames, ignore_index=True)
        metadata = {"recognized_file_count": len(source_files), "files": source_files, "ignored": ignored}
        self._monthly_all_sales_cache = (all_sales, metadata)
        return self._monthly_all_sales_cache

    def refresh_monthly_new_product_sales_artifact(self) -> dict[str, Any]:
        """Build the compact, matched monthly sales source used by the trend and drill-down APIs.

        This is intentionally an update-stage operation: seven raw all-product files are
        read once, while the web dashboard subsequently reads only matched SKU-city rows.
        """
        all_sales, source = self._monthly_all_sales_frame()
        detail = self.detail
        real_detail = detail[~detail.get("is_unbuilt_sku", pd.Series("", index=detail.index)).map(_is_unbuilt)] if "is_unbuilt_sku" in detail.columns else detail
        allowed_pairs = set(zip(real_detail["sku_code"].astype(str).str.strip(), real_detail["region_standard"].astype(str).str.strip()))
        allowed_keys = {f"{sku}\t{region}" for sku, region in allowed_pairs}
        usable = all_sales[all_sales["channel_standard"].isin(["o2o", "offline"])].copy()
        usable["pair_key"] = usable["sku_code"] + "\t" + usable["region_standard"]
        matched = usable[usable["pair_key"].isin(allowed_keys)].copy()
        # Retain financial adjustments, but eliminate exact duplicate source rows before
        # collapsing the required month × city × SKU × channel grain.
        matched = matched.drop_duplicates(subset=["sales_month", "region_standard", "sku_code", "channel_standard", "sales_qty", "gmv", "gross_profit"])
        compact = (matched.groupby(["sales_month", "region_standard", "sku_code", "channel_standard"], as_index=False, sort=False)
            [["sales_qty", "gmv", "gross_profit"]].sum())
        # Confirmed history remains immutable when the current formal scope has
        # evolved.  The latest (non-frozen) month is still recomputed from the
        # same city×SKU×channel matching logic, so daily refreshes update August.
        if MONTHLY_NEW_SALES_FILE.exists() and FROZEN_SALES_MONTHS:
            previous = pd.read_csv(MONTHLY_NEW_SALES_FILE, dtype=str, keep_default_na=False, encoding="utf-8-sig")
            frozen = previous[previous["sales_month"].isin(FROZEN_SALES_MONTHS)].copy()
            compact = pd.concat([frozen, compact[~compact["sales_month"].isin(FROZEN_SALES_MONTHS)]], ignore_index=True)
        for field in ["sales_qty", "gmv", "gross_profit"]:
            compact[field] = pd.to_numeric(compact[field], errors="coerce").fillna(0.0)
        compact.to_csv(MONTHLY_NEW_SALES_FILE, index=False, encoding="utf-8-sig")

        audits = []
        for _, meta in SALES_MONTH_OPTIONS.items():
            month = meta["value"]
            raw_month = usable[usable["sales_month"].eq(month)]
            matched_month = matched[matched["sales_month"].eq(month)]
            unmatched = raw_month[~raw_month["pair_key"].isin(allowed_keys)]
            unmatched_skus = sorted({sku for sku in unmatched["sku_code"].astype(str) if sku})
            audits.append({
                "month": month,
                "matched_city_sku_count": int(matched_month[["region_standard", "sku_code"]].drop_duplicates().shape[0]),
                "matched_row_count": int(len(matched_month)),
                "unmatched_sku_count": int(len(unmatched_skus)),
                "unmatched_sku_examples": unmatched_skus[:20],
            })
        channels: dict[str, list[dict[str, Any]]] = {"all": [], "o2o": [], "offline": []}
        for _, meta in SALES_MONTH_OPTIONS.items():
            month = meta["value"]
            by_channel = compact[compact["sales_month"].eq(month)]
            totals: dict[str, tuple[float, float]] = {}
            for channel in ("o2o", "offline"):
                scoped = by_channel[by_channel["channel_standard"].eq(channel)]
                gmv, profit = float(scoped["gmv"].sum()), float(scoped["gross_profit"].sum())
                totals[channel] = (gmv, profit)
                channels[channel].append({"month": month, "salesAmount": gmv, "grossProfitAmount": profit, "grossProfitRate": 0.0 if gmv == 0 else profit / gmv})
            gmv = totals["o2o"][0] + totals["offline"][0]
            profit = totals["o2o"][1] + totals["offline"][1]
            channels["all"].append({"month": month, "salesAmount": gmv, "grossProfitAmount": profit, "grossProfitRate": 0.0 if gmv == 0 else profit / gmv})
        audit = {
            "salesCutoffDate": _latest_sales_cutoff_date(),
            "source": source,
            "months": audits,
            "channels": channels,
            "july_city_mapping_check": {
                "wuhan_to_hubei_matched_rows": int(matched[matched["sales_month"].eq("2026-07") & matched["region_raw"].str.contains("\u6b66\u6c49", na=False)].shape[0]),
                "hefei_to_changfeng_matched_rows": int(matched[matched["sales_month"].eq("2026-07") & matched["region_raw"].str.contains("\u5408\u80a5", na=False)].shape[0]),
            },
            "all_sales_by_region_channel": (usable.groupby(["region_standard", "channel_standard"], as_index=False)[["gmv", "gross_profit"]].sum().to_dict(orient="records")),
            "dedupe_grain": "month×region_standard×sku_code×channel_standard",
        }
        MONTHLY_NEW_SALES_AUDIT_FILE.write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
        self._monthly_new_sales_cache = compact
        return audit

    def _monthly_new_product_sales_frame(self) -> pd.DataFrame:
        cached = getattr(self, "_monthly_new_sales_cache", None)
        if cached is not None:
            return cached
        if not MONTHLY_NEW_SALES_FILE.exists():
            self.refresh_monthly_new_product_sales_artifact()
            return self._monthly_new_sales_cache
        frame = pd.read_csv(MONTHLY_NEW_SALES_FILE, dtype={"sales_month": str, "region_standard": str, "sku_code": str, "channel_standard": str}, keep_default_na=False, encoding="utf-8-sig")
        for field in ["sales_qty", "gmv", "gross_profit"]:
            frame[field] = pd.to_numeric(frame[field], errors="coerce").fillna(0.0)
        frame["sku_code"] = frame["sku_code"].map(normalize_sku_code)
        self._monthly_new_sales_cache = frame
        return frame

    def _monthly_new_product_sales_audit(self) -> dict[str, Any]:
        if not MONTHLY_NEW_SALES_AUDIT_FILE.exists():
            return self.refresh_monthly_new_product_sales_artifact()
        return json.loads(MONTHLY_NEW_SALES_AUDIT_FILE.read_text(encoding="utf-8"))

    def _sales_map_for_month(self, selected_month: str, allowed_pairs: set[tuple[str, str]]) -> dict[tuple[str, str], dict[str, float]]:
        all_sales = self._monthly_new_product_sales_frame()
        if not allowed_pairs:
            return {}
        allowed_keys = {f"{sku}\t{region}" for sku, region in allowed_pairs}
        work = all_sales[(all_sales["sales_month"].eq(selected_month)) & all_sales["channel_standard"].isin(["o2o", "offline"])].copy()
        pair_keys = work["sku_code"] + "\t" + work["region_standard"]
        work = work[pair_keys.isin(allowed_keys)]
        result = {}
        for (sku, region), group in work.groupby(["sku_code", "region_standard"], sort=False):
            def channel_values(channel: str) -> dict[str, float]:
                scoped = group[group["channel_standard"].eq(channel)]
                return {
                    "sales_qty": float(scoped["sales_qty"].sum()),
                    "gmv": float(scoped["gmv"].sum()),
                    "gross_profit_amount": float(scoped["gross_profit"].sum()),
                }
            o2o = channel_values("o2o")
            offline = channel_values("offline")
            result[(sku, region)] = {
                "sales_qty": o2o["sales_qty"] + offline["sales_qty"],
                "gmv": o2o["gmv"] + offline["gmv"],
                "gross_profit_amount": o2o["gross_profit_amount"] + offline["gross_profit_amount"],
                "o2o_sales_qty": o2o["sales_qty"], "o2o_gmv": o2o["gmv"], "o2o_gross_profit_amount": o2o["gross_profit_amount"],
                "offline_sales_qty": offline["sales_qty"], "offline_gmv": offline["gmv"], "offline_gross_profit_amount": offline["gross_profit_amount"],
            }
        return result

    def _monthly_cleaned_gmv_by_month(self, allowed_pairs: set[tuple[str, str]]) -> dict[str, float]:
        cache_key = (frozenset(allowed_pairs), str(getattr(self, "_active_formal_data_dir", "")))
        cache = getattr(self, "_monthly_cleaned_gmv_cache", {})
        if cache_key in cache:
            return cache[cache_key]
        path = DATA / "monthly_sales_cleaned.csv"
        if not path.exists() or not allowed_pairs:
            cache[cache_key] = {}
            self._monthly_cleaned_gmv_cache = cache
            return {}
        df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        sku_col = "sku_code"
        region_col = "region_standard"
        month_col = "sales_month"
        gmv_col = "\u603b\u9500\u552e\u989d" if "\u603b\u9500\u552e\u989d" in df.columns else "gmv"
        if not {sku_col, region_col, month_col, gmv_col}.issubset(df.columns):
            cache[cache_key] = {}
            self._monthly_cleaned_gmv_cache = cache
            return {}
        allowed_keys = {f"{sku}\t{region}" for sku, region in allowed_pairs}
        pair_keys = df[sku_col].astype(str).str.strip() + "\t" + df[region_col].astype(str).str.strip()
        work = df[pair_keys.isin(allowed_keys)].copy()
        work["_gmv"] = work[gmv_col].map(_num).fillna(0)
        result = {str(month): float(value) for month, value in work.groupby(month_col)["_gmv"].sum().to_dict().items()}
        cache[cache_key] = result
        self._monthly_cleaned_gmv_cache = cache
        return result

    def _monthly_cleaned_profit_by_month(self, allowed_pairs: set[tuple[str, str]]) -> dict[str, float]:
        """Aggregate the existing monthly gross-profit field for the filtered SKU-city scope."""
        cache_key = (frozenset(allowed_pairs), str(getattr(self, "_active_formal_data_dir", "")))
        cache = getattr(self, "_monthly_cleaned_profit_cache", {})
        if cache_key in cache:
            return cache[cache_key]
        path = DATA / "monthly_sales_cleaned.csv"
        if not path.exists() or not allowed_pairs:
            cache[cache_key] = {}
            self._monthly_cleaned_profit_cache = cache
            return {}
        df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        required = {"sku_code", "region_standard", "sales_month"}
        profit_col = "总毛利额" if "总毛利额" in df.columns else "gross_profit_amount"
        if not required.issubset(df.columns) or profit_col not in df.columns:
            cache[cache_key] = {}
            self._monthly_cleaned_profit_cache = cache
            return {}
        allowed_keys = {f"{sku}\t{region}" for sku, region in allowed_pairs}
        pair_keys = df["sku_code"].astype(str).str.strip() + "\t" + df["region_standard"].astype(str).str.strip()
        work = df[pair_keys.isin(allowed_keys)].copy()
        work["_profit"] = work[profit_col].map(_num).fillna(0)
        result = {str(month): float(value) for month, value in work.groupby("sales_month")["_profit"].sum().to_dict().items()}
        cache[cache_key] = result
        self._monthly_cleaned_profit_cache = cache
        return result

    def _sku_sales_rows(self, df: pd.DataFrame, selected_month: str) -> list[dict[str, Any]]:
        real_df = df[~df.get("is_unbuilt_sku", pd.Series("", index=df.index)).map(_is_unbuilt)] if "is_unbuilt_sku" in df.columns else df
        allowed_pairs = set(zip(real_df["sku_code"].astype(str).str.strip(), real_df["region_standard"].astype(str).str.strip()))
        sales_map = self._sales_map_for_month(selected_month, allowed_pairs)
        rows: list[dict[str, Any]] = []
        for _, row in df.iterrows():
            item = self._base_detail_record(row)
            item["selected_sales_month"] = selected_month
            if item["is_unbuilt_sku"]:
                item.update({"sales_qty": "-", "gmv": "-", "gross_profit_amount": "-", "gross_margin_rate": "-", "o2o_sales_qty": "-", "o2o_gmv": "-", "o2o_gross_profit_amount": "-", "o2o_gross_margin_rate": "-", "offline_sales_qty": "-", "offline_gmv": "-", "offline_gross_profit_amount": "-", "offline_gross_margin_rate": "-"})
            else:
                key = (str(row.get("sku_code") or "").strip(), str(row.get("region_standard") or "").strip())
                values = sales_map.get(key, {"sales_qty": 0.0, "gmv": 0.0, "gross_profit_amount": 0.0, "o2o_sales_qty": 0.0, "o2o_gmv": 0.0, "o2o_gross_profit_amount": 0.0, "offline_sales_qty": 0.0, "offline_gmv": 0.0, "offline_gross_profit_amount": 0.0})
                gmv = float(values["gmv"])
                profit = float(values["gross_profit_amount"])
                item.update({
                    "sales_qty": float(values["sales_qty"]),
                    "gmv": gmv,
                    "gross_profit_amount": profit,
                    "gross_margin_rate": "-" if gmv == 0 else profit / gmv,
                    "o2o_sales_qty": float(values["o2o_sales_qty"]),
                    "o2o_gmv": float(values["o2o_gmv"]),
                    "o2o_gross_profit_amount": float(values["o2o_gross_profit_amount"]),
                    "o2o_gross_margin_rate": "-" if values["o2o_gmv"] == 0 else values["o2o_gross_profit_amount"] / values["o2o_gmv"],
                    "offline_sales_qty": float(values["offline_sales_qty"]),
                    "offline_gmv": float(values["offline_gmv"]),
                    "offline_gross_profit_amount": float(values["offline_gross_profit_amount"]),
                    "offline_gross_margin_rate": "-" if values["offline_gmv"] == 0 else values["offline_gross_profit_amount"] / values["offline_gmv"],
                })
            rows.append(item)
        return rows

    def sku_sales_detail(self, filters: dict[str, Any]) -> dict[str, Any]:
        selected_month = _parse_sales_month(filters.get("selected_sales_month"))
        channel = str(filters.get("sales_channel") or "all").strip().lower()
        if channel not in {"all", "o2o", "offline"}:
            channel = "all"
        base_filters = {k: v for k, v in filters.items() if k not in {"page", "page_size", "sort_field", "sort_order", "column_filters", "selected_sales_month", "sales_channel"}}
        cache_key = f"{selected_month}|{json.dumps(base_filters, ensure_ascii=False, sort_keys=True)}"
        rows = self._sku_sales_rows_cache.get(cache_key)
        if rows is None:
            rows = self._sku_sales_rows(self._filtered_detail(base_filters), selected_month)
            self._sku_sales_rows_cache[cache_key] = rows
        if channel != "all":
            prefix = f"{channel}_"
            scoped_rows = []
            for source in rows:
                row = dict(source)
                sales_qty = _num(row.get(f"{prefix}sales_qty"))
                gmv = _num(row.get(f"{prefix}gmv"))
                gross_profit = _num(row.get(f"{prefix}gross_profit_amount"))
                sales_qty = 0.0 if math.isnan(sales_qty) else sales_qty
                gmv = 0.0 if math.isnan(gmv) else gmv
                gross_profit = 0.0 if math.isnan(gross_profit) else gross_profit
                if not (sales_qty or gmv or gross_profit):
                    continue
                row.update({
                    "sales_qty": sales_qty,
                    "gmv": gmv,
                    "gross_profit_amount": gross_profit,
                    "gross_margin_rate": 0.0 if not gmv else gross_profit / gmv,
                    "sales_channel": channel,
                })
                scoped_rows.append(row)
            rows = scoped_rows
        field_types = {
            "approval_month": "date", "sales_qty": "num", "gmv": "num",
            "gross_profit_amount": "num", "gross_margin_rate": "pct",
            "o2o_sales_qty": "num", "o2o_gmv": "num", "o2o_gross_profit_amount": "num", "o2o_gross_margin_rate": "pct",
            "offline_sales_qty": "num", "offline_gmv": "num", "offline_gross_profit_amount": "num", "offline_gross_margin_rate": "pct",
        }
        df = self._interactive_detail_frame(rows, filters, field_types)
        if not filters.get("sort_field") and {"region_standard", "sku_code"}.issubset(df.columns):
            df = df.sort_values(["region_standard", "sku_code"], kind="stable")
        page_df, total, page, page_size = self._paginate(df, filters)
        return {
            "total": total,
            "page": page,
            "page_size": page_size,
            "selected_sales_month": selected_month,
            "sales_channel": channel,
            "items": page_df.to_dict(orient="records"),
        }

    def product_regions(self, sku_code: str) -> list[dict[str, Any]]:
        df = self.detail[self.detail["sku_code"].eq(sku_code)]
        return [_clean_record(r) for r in df.to_dict(orient="records")]

    def sales_source_preview(self) -> dict[str, Any]:
        """Read-only validation report for the new monthly sales source."""
        all_sales, source = self._monthly_all_sales_frame()
        real_detail = self.detail[~self.detail.get("is_unbuilt_sku", pd.Series("", index=self.detail.index)).map(_is_unbuilt)]
        allowed_pairs = set(zip(real_detail["sku_code"].astype(str).str.strip(), real_detail["region_standard"].astype(str).str.strip()))
        allowed_skus = {sku for sku, _ in allowed_pairs}
        pair_keys = all_sales["sku_code"] + "\t" + all_sales["region_standard"]
        allowed_keys = {f"{sku}\t{region}" for sku, region in allowed_pairs}
        months = []
        for _, meta in SALES_MONTH_OPTIONS.items():
            frame = all_sales[all_sales["sales_month"].eq(meta["value"])]
            usable = frame[frame["channel_standard"].isin(["o2o", "offline"])]
            matched = usable[(usable["sku_code"] + "\t" + usable["region_standard"]).isin(allowed_keys)]
            months.append({
                "month": meta["value"], "sales_end_date": meta.get("sales_end_date", ""),
                "raw_row_count": int(len(frame)), "matched_row_count": int(len(matched)),
                "matched_unique_sku_count": int(matched["sku_code"].nunique()),
                "matched_sku_region_count": int((matched["sku_code"] + "\t" + matched["region_standard"]).nunique()),
                "unmatched_sku_count": int(usable.loc[~usable["sku_code"].isin(allowed_skus), "sku_code"].nunique()),
                "unmatched_reasons": {
                    "blank_sku": int(usable["sku_code"].eq("").sum()),
                    "unknown_city": int((~usable["region_standard"].isin(FORMAL_REGIONS)).sum()),
                    "sku_not_in_new_product_scope": int((~usable["sku_code"].isin(allowed_skus)).sum()),
                    "city_outside_sku_scope": int(usable[usable["sku_code"].isin(allowed_skus) & ~((usable["sku_code"] + "\t" + usable["region_standard"]).isin(allowed_keys))].shape[0]),
                },
                "new_product_sales_qty": float(matched["sales_qty"].sum()),
                "new_product_gmv": float(matched["gmv"].sum()),
                "new_product_gross_profit": float(matched["gross_profit"].sum()),
                "new_product_gross_margin_rate": _rate(float(matched["gross_profit"].sum()), float(matched["gmv"].sum())),
            })
        shares = self._sales_share_detail({}, self.detail)
        totals = {
            "new_product_sku_count": int(real_detail["sku_code"].nunique()),
            "sku_region_count": int(len(real_detail)),
            "sales_qty": float(sum(row["new_product_sales_qty"] for row in months)),
            "gmv": float(sum(row["new_product_gmv"] for row in months)),
            "gross_profit": float(sum(row["new_product_gross_profit"] for row in months)),
        }
        totals["gross_margin_rate"] = _rate(totals["gross_profit"], totals["gmv"])
        return {"source": source, "months": months, "totals": totals, "shares": shares}

    def sales_trend(self, filters: dict[str, Any]) -> dict[str, Any]:
        channel = str((filters or {}).get("sales_channel") or "all").strip().lower()
        if channel not in {"all", "o2o", "offline"}:
            channel = "all"
        scoped_filters = {k: v for k, v in (filters or {}).items() if k != "sales_channel"}
        cache_key = json.dumps({**scoped_filters, "sales_channel": channel}, ensure_ascii=False, sort_keys=True)
        with self._response_cache_lock:
            if cache_key not in self._trend_response_cache:
                self._trend_response_cache[cache_key] = (
                    self._sales_trend_from_artifact(channel)
                    if not scoped_filters else self._sales_trend_uncached(scoped_filters, channel)
                )
            return self._trend_response_cache[cache_key]

    def _sales_trend_from_artifact(self, channel: str) -> dict[str, Any]:
        """Return the default trend directly from the update-stage 21-row channel aggregate."""
        audit = self._monthly_new_product_sales_audit()
        rows = audit.get("channels", {}).get(channel)
        if not isinstance(rows, list) or len(rows) != len(SALES_MONTH_OPTIONS):
            raise ValueError(f"blocking: missing monthly trend aggregate for channel {channel}")
        labels = [meta["label"] for meta in SALES_MONTH_OPTIONS.values()]
        records = []
        for item, label in zip(rows, labels):
            gmv = float(item.get("salesAmount") or 0)
            gross_profit = float(item.get("grossProfitAmount") or 0)
            records.append({
                "month": item["month"], "label": label, "sales_qty": 0.0,
                "gmv": gmv, "gross_profit_amount": gross_profit,
                "gross_margin_rate": 0.0 if gmv == 0 else gross_profit / gmv,
            })
        return {
            "channel": channel, "metric": "销售额", "labels": labels,
            "values": [row["gmv"] for row in records],
            "sales_qty_values": [0.0] * len(records),
            "gmv_values": [row["gmv"] for row in records],
            "gross_profit_values": [row["gross_profit_amount"] for row in records],
            "gross_margin_rate_values": [row["gross_margin_rate"] for row in records],
            "records": records,
            "latest_sales_end_date": str(list(SALES_MONTH_OPTIONS.values())[-1].get("display_period") or ""),
            "sales_cutoff_date": str(audit.get("salesCutoffDate") or _latest_sales_cutoff_date()),
            "is_full_month": [not bool(meta.get("is_mtd")) for meta in SALES_MONTH_OPTIONS.values()],
        }

    def _sales_trend_uncached(self, filters: dict[str, Any], channel: str = "all") -> dict[str, Any]:
        labels = [meta["label"] for meta in SALES_MONTH_OPTIONS.values()]
        detail = self._filtered_detail(filters)
        real_detail = detail[~detail.get("is_unbuilt_sku", pd.Series("", index=detail.index)).map(_is_unbuilt)] if "is_unbuilt_sku" in detail.columns else detail
        allowed_pairs = set(zip(
            real_detail["sku_code"].astype(str).str.strip(),
            real_detail["region_standard"].astype(str).str.strip(),
        )) if {"sku_code", "region_standard"}.issubset(real_detail.columns) else set()
        records = []
        for _, meta in SALES_MONTH_OPTIONS.items():
            month_map = self._sales_map_for_month(meta["value"], allowed_pairs)
            prefix = "" if channel == "all" else f"{channel}_"
            sales_qty = float(sum(item[f"{prefix}sales_qty"] for item in month_map.values()))
            gmv = float(sum(item[f"{prefix}gmv"] for item in month_map.values()))
            gross_profit = float(sum(item[f"{prefix}gross_profit_amount"] for item in month_map.values()))
            records.append({
                "month": meta["value"], "label": meta["label"],
                "sales_qty": sales_qty,
                "gmv": gmv,
                "gross_profit_amount": gross_profit,
                "gross_margin_rate": _rate(gross_profit, gmv) if gmv else 0.0,
            })
        values = [row["gmv"] for row in records]
        return {
            "channel": channel,
            "metric": "销售额", "labels": labels, "values": values,
            "sales_qty_values": [row["sales_qty"] for row in records],
            "gmv_values": values,
            "gross_profit_values": [row["gross_profit_amount"] for row in records],
            "gross_margin_rate_values": [row["gross_margin_rate"] for row in records],
            "records": records, "latest_sales_end_date": str(list(SALES_MONTH_OPTIONS.values())[-1].get("display_period") or ""),
            "sales_cutoff_date": _latest_sales_cutoff_date(),
            "is_full_month": [not bool(meta.get("is_mtd")) for meta in SALES_MONTH_OPTIONS.values()],
        }

        labels = ["1\u6708", "2\u6708", "3\u6708", "4\u6708", "5\u6708", "6\u6708"]
        month_fields = {
            1: "jan_qty",
            2: "feb_qty",
            3: "mar_qty",
            4: "apr_qty",
            5: "may_qty",
            6: "jun_until_17_qty",
        }
        values: list[float] = []
        profit_values: list[float] = []
        qty_values: list[float] = []
        records: list[dict[str, Any]] = []
        detail = self._filtered_detail(filters)
        real_detail = detail
        if "is_unbuilt_sku" in real_detail.columns:
            real_detail = real_detail[~real_detail["is_unbuilt_sku"].map(_is_unbuilt)]
        allowed_pairs = set(zip(
            real_detail["sku_code"].astype(str).str.strip(),
            real_detail["region_standard"].astype(str).str.strip(),
        )) if {"sku_code", "region_standard"}.issubset(real_detail.columns) else set()
        cleaned_gmv_by_month = self._monthly_cleaned_gmv_by_month(allowed_pairs)
        cleaned_profit_by_month = self._monthly_cleaned_profit_by_month(allowed_pairs)
        for month, meta in SALES_MONTH_OPTIONS.items():
            if month == 6:
                month_map = self._sales_map_for_month(meta["value"], allowed_pairs)
                qty = float(sum(item.get("sales_qty", 0) for item in month_map.values()))
                gmv = float(sum(item.get("gmv", 0) for item in month_map.values()))
                profit = float(sum(item.get("gross_profit_amount", 0) for item in month_map.values()))
            else:
                qty = float(self.metrics.get(month_fields[month], 0) or 0)
                gmv = float(cleaned_gmv_by_month.get(meta["value"], 0) or 0)
                profit = float(cleaned_profit_by_month.get(meta["value"], 0) or 0)
            values.append(gmv)
            profit_values.append(profit)
            qty_values.append(qty)
            records.append({
                "month": meta["value"],
                "label": labels[month - 1],
                "sales_qty": qty,
                "gmv": gmv,
                "gross_profit_amount": profit,
            })
        return {
            "metric": "\u9500\u552e\u989d",
            "labels": labels,
            "values": values,
            "sales_qty_values": qty_values,
            "gmv_values": values,
            "gross_profit_values": profit_values,
            "records": records,
            "june_note": "6\u6708\u5b8c\u6574\u6708",
            "is_full_month": [True, True, True, True, True, True],
        }

    # 导出白名单：这些列不包含在用户导出文件中（内部兼容逻辑保留）
    _EXPORT_EXCLUDE_COLUMNS = {"coverage_issue_tags", "submission_failure_reasons"}

    def export(self, filters: dict[str, Any], export_type: str) -> bytes:
        if export_type == "low_stock_rate":
            df = self.detail[self.detail["stock_rate_bucket"].isin([RATE_ZERO, POS_LOW])]
        elif export_type == "rate_zero":
            df = self.detail[self.detail["stock_rate_bucket"].eq(RATE_ZERO)]
        elif export_type == "stock_no_sales":
            df = self.detail[self.detail["business_issue_tags"].str.contains(STOCK_NO_SALES, na=False)]
        elif export_type == "inventory_pending":
            df = self.detail[self.detail["coverage_issue_tags"].str.contains(INV_PENDING, na=False)]
        elif export_type == "regions":
            df = self.region
        elif export_type == "city_summary":
            df = compute_city_summary_frame(self._filtered_detail(filters))
            df = df.rename(columns=CITY_SUMMARY_EXPORT_COLUMNS)
            if "\u8fc7\u4f1aSKU\u6570\u91cf / \u57ce\u5e02\u00d7SKU\u8fc7\u4f1a\u6570" in df.columns:
                df = df.rename(columns={"\u8fc7\u4f1aSKU\u6570\u91cf / \u57ce\u5e02\u00d7SKU\u8fc7\u4f1a\u6570": "\u57ce\u5e02\u00d7SKU\u8fc7\u4f1a\u6570"})
            df = df[[
                "城市", "城市×SKU过会数", "已建码", "有现货", "SKU现货率", "已动销", "SKU动销率",
                "已启用门店", "有库存门店", "门店现货率", "含一盘货近90天动销门店数",
                "含一盘货近90天门店动销率", "未启用",
            ]]
        elif export_type == "sku_detail":
            rows = self._sku_detail_rows(self._filtered_detail(filters))
            df = self._interactive_detail_frame(rows, filters, {
                "approval_month": "date", "store_inventory": "num",
                "enabled_store_count": "int", "in_stock_store_count": "int",
                "store_in_stock_rate": "pct",
                "sell_through_store_90d_with_yipan_count": "int",
                "store_sell_through_rate_90d_with_yipan": "pct",
            }).drop(columns=["is_unbuilt_sku"], errors="ignore")
            df = df.rename(columns={
                "region_standard": "\u57ce\u5e02",
                "sku_code": "SKU\u7f16\u7801",
                "product_name": "\u5546\u54c1\u540d\u79f0",
                "specification": "\u89c4\u683c",
                "manufacturer": "\u751f\u4ea7\u5382\u5bb6",
                "first_category": "\u4e00\u7ea7\u5206\u7c7b",
                "second_category": "\u4e8c\u7ea7\u5206\u7c7b",
                "category_owner": "\u54c1\u7c7b\u8d1f\u8d23\u4eba",
                "category_purchase_owner": "\u54c1\u7c7b\u91c7\u8d2d\u8d1f\u8d23\u4eba",
                "procurement_type_standard": "\u91c7\u8d2d\u7c7b\u578b",
                "purchaser": "\u63d0\u62a5\u91c7\u8d2d",
                "meeting_type": "\u8fc7\u4f1a\u7c7b\u578b",
                "approval_month": "\u8fc7\u4f1a\u6708\u4efd",
                "store_inventory": "\u95e8\u5e97\u5e93\u5b58",
                "enabled_store_count": "\u5df2\u542f\u7528\u95e8\u5e97",
                "in_stock_store_count": "\u6709\u5e93\u5b58\u95e8\u5e97",
                "store_in_stock_rate": "\u95e8\u5e97\u73b0\u8d27\u7387",
                "sell_through_store_90d_with_yipan_count": "\u542b\u4e00\u76d8\u8d27\u8fd190\u5929\u52a8\u9500\u95e8\u5e97\u6570",
                "store_sell_through_rate_90d_with_yipan": "\u542b\u4e00\u76d8\u8d27\u8fd190\u5929\u95e8\u5e97\u52a8\u9500\u7387",
            })
            df = df[[
                "城市", "SKU编码", "商品名称", "规格", "生产厂家", "一级分类", "二级分类", "品类负责人", "品类采购负责人", "采购类型", "提报采购", "过会类型", "过会月份",
                "门店库存", "已启用门店", "有库存门店", "门店现货率", "含一盘货近90天动销门店数",
                "含一盘货近90天门店动销率",
            ]]
        elif export_type == "sku_sales_detail":
            selected_month = _parse_sales_month(filters.get("selected_sales_month"))
            rows = self._sku_sales_rows(self._filtered_detail(filters), selected_month)
            df = self._interactive_detail_frame(rows, filters, {
                "approval_month": "date", "sales_qty": "num", "gmv": "num",
                "gross_profit_amount": "num", "gross_margin_rate": "pct",
                "o2o_sales_qty": "num", "o2o_gmv": "num", "o2o_gross_profit_amount": "num", "o2o_gross_margin_rate": "pct",
                "offline_sales_qty": "num", "offline_gmv": "num", "offline_gross_profit_amount": "num", "offline_gross_margin_rate": "pct",
            }).drop(columns=["is_unbuilt_sku", "selected_sales_month"], errors="ignore")
            df = df.rename(columns={
                "region_standard": "\u57ce\u5e02",
                "sku_code": "SKU\u7f16\u7801",
                "product_name": "\u5546\u54c1\u540d\u79f0",
                "specification": "\u89c4\u683c",
                "manufacturer": "\u751f\u4ea7\u5382\u5bb6",
                "first_category": "\u4e00\u7ea7\u5206\u7c7b",
                "second_category": "\u4e8c\u7ea7\u5206\u7c7b",
                "category_owner": "\u54c1\u7c7b\u8d1f\u8d23\u4eba",
                "category_purchase_owner": "\u54c1\u7c7b\u91c7\u8d2d\u8d1f\u8d23\u4eba",
                "procurement_type_standard": "\u91c7\u8d2d\u7c7b\u578b",
                "purchaser": "\u63d0\u62a5\u91c7\u8d2d",
                "meeting_type": "\u8fc7\u4f1a\u7c7b\u578b",
                "approval_month": "\u8fc7\u4f1a\u6708\u4efd",
                "sales_qty": "\u9500\u91cf",
                "gmv": "\u9500\u552e\u989d",
                "gross_profit_amount": "\u6bdb\u5229\u989d",
                "gross_margin_rate": "\u6bdb\u5229\u7387",
                "o2o_sales_qty": "O2O\u9500\u91cf",
                "o2o_gmv": "O2O\u9500\u552e\u989d",
                "o2o_gross_profit_amount": "O2O\u6bdb\u5229\u989d",
                "o2o_gross_margin_rate": "O2O\u6bdb\u5229\u7387",
                "offline_sales_qty": "\u7ebf\u4e0b\u9500\u91cf",
                "offline_gmv": "\u7ebf\u4e0b\u9500\u552e\u989d",
                "offline_gross_profit_amount": "\u7ebf\u4e0b\u6bdb\u5229\u989d",
                "offline_gross_margin_rate": "\u7ebf\u4e0b\u6bdb\u5229\u7387",
            })
            df = df[[
                "城市", "SKU编码", "商品名称", "规格", "生产厂家", "一级分类", "二级分类", "品类负责人", "品类采购负责人", "采购类型", "提报采购", "过会类型", "过会月份",
                "销量", "销售额", "毛利额", "毛利率",
                "O2O销量", "O2O销售额", "O2O毛利额", "O2O毛利率",
                "线下销量", "线下销售额", "线下毛利额", "线下毛利率",
            ]]
        elif export_type == "purchasers":
            df = self.purchaser
        else:
            df = self._filtered_detail(filters)
        # 导出白名单过滤：移除用户无需看到的内部列
        exclude_cols = [c for c in self._EXPORT_EXCLUDE_COLUMNS if c in df.columns]
        if exclude_cols:
            df = df.drop(columns=exclude_cols)
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="data")
        buffer.seek(0)
        return buffer.read()

    def recalculate(self) -> dict[str, Any]:
        commands = [
            [sys.executable, str(ROOT / "scripts" / "phase2_stock_sales.py")],
            [sys.executable, str(ROOT / "scripts" / "test_phase2_rules.py")],
        ]
        logs = []
        for cmd in commands:
            proc = subprocess.run(cmd, cwd=ROOT, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=300)
            logs.append({"command": " ".join(cmd), "returncode": proc.returncode, "stdout": proc.stdout[-4000:], "stderr": proc.stderr[-4000:]})
            if proc.returncode != 0:
                return {"success": False, "message": "\u91cd\u65b0\u8ba1\u7b97\u672a\u901a\u8fc7\u6570\u636e\u6821\u9a8c\uff0c\u7ee7\u7eed\u5c55\u793a\u4e0a\u4e00\u4e2a\u6709\u6548\u6570\u636e\u7248\u672c\u3002", "logs": logs}
        self.load()
        return {"success": True, "updated_at": self.loaded_at, "logs": logs}

    def candidates(self) -> list[dict[str, Any]]:
        records: list[dict[str, Any]] = []
        superseded_by: dict[str, str] = {}
        for path in sorted(VERSIONS.glob("candidate_*")):
            manifest_path = path / "candidate_manifest.json"
            if not manifest_path.exists():
                continue
            try:
                manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
            except Exception:
                manifest = {}
            supersedes = manifest.get("supersedes")
            candidate_id = manifest.get("candidate_id") or path.name
            if supersedes:
                superseded_by[str(supersedes)] = candidate_id
            missing = [name for name in CANDIDATE_REQUIRED_FILES if not (path / name).exists()]
            records.append({
                "candidate_id": candidate_id,
                "directory": str(path.relative_to(ROOT)),
                "status": manifest.get("status", "unknown"),
                "created_at": manifest.get("created_at", ""),
                "source_batch_id": manifest.get("source_batch_id", ""),
                "release_readiness": _candidate_release_readiness(path),
                "test_status": _candidate_test_status(path),
                "supersedes": supersedes or "",
                "superseded_by": "",
                "manifest_path": str(manifest_path.relative_to(ROOT)),
                "missing_required_files": missing,
            })
        for record in records:
            record["superseded_by"] = superseded_by.get(record["candidate_id"], "")
        records = sorted(records, key=lambda item: (item.get("created_at") or "", item["candidate_id"]), reverse=True)
        (VERSIONS / "candidates.json").write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
        return records

    def latest_candidate(self) -> dict[str, Any]:
        candidates = self.candidates()
        preferred = [
            item for item in candidates
            if item["status"] == "unpublished"
            and item["release_readiness"] == "ready_for_b2b"
            and not item["superseded_by"]
            and not item["missing_required_files"]
        ]
        if not preferred:
            preferred = [
                item for item in candidates
                if item["status"] == "unpublished"
                and not item["superseded_by"]
                and not item["missing_required_files"]
            ]
        if not preferred:
            raise FileNotFoundError("未找到可用候选版本")
        return preferred[0]

    def candidate_info(self, candidate_id: str | None = None) -> dict[str, Any]:
        if not candidate_id:
            return self.latest_candidate()
        candidates = self.candidates()
        for item in candidates:
            if item["candidate_id"] == candidate_id:
                if item["missing_required_files"]:
                    raise FileNotFoundError(f"候选版本缺少必要文件: {', '.join(item['missing_required_files'])}")
                return item
        raise FileNotFoundError(f"候选版本不存在: {candidate_id}")

    def _candidate_frames(self, candidate_id: str | None = None) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
        if candidate_id is None:
            candidate_id = _resolve_default_candidate_id()
        candidate_id = self.candidate_info(candidate_id)["candidate_id"]
        sku = self._adapt_summary(_read_version_csv(candidate_id, "candidate_sku_summary.csv"), pd.DataFrame())
        detail = self._adapt_detail(_read_version_csv(candidate_id, "candidate_sku_region_detail.csv"))
        metrics = json.loads((VERSIONS / candidate_id / "candidate_metrics.json").read_text(encoding="utf-8"))
        if "weighted_stock_rate" in metrics:
            metrics["weighted_stock_rate"] = cap_stock_rate(_num(metrics["weighted_stock_rate"]))
        return sku, detail, metrics

    def _candidate_filter(self, filters: dict[str, Any]) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
        candidate_id = self.candidate_info(filters.get("candidate_id"))["candidate_id"]
        sku, detail, metrics = self._candidate_frames(candidate_id)
        if filters.get("procurement_type"):
            sku = sku[sku["procurement_type_standard"].eq(filters["procurement_type"])]
            detail = detail[detail["procurement_type_standard"].eq(filters["procurement_type"])]
        regions = _csv_list(filters.get("region"))
        if regions:
            detail = detail[detail["region_standard"].isin(regions)]
            sku = sku[sku["sku_code_norm"].isin(set(detail["sku_code_norm"]))]
        purchasers = _csv_list(filters.get("purchaser"))
        if purchasers:
            selected = set(purchasers)
            source_col = "purchaser_raw" if "purchaser_raw" in sku.columns else "purchaser"
            sku = sku[sku[source_col].map(lambda value: _has_any_person(value, selected))]
            detail = detail[detail["sku_code_norm"].isin(set(sku["sku_code_norm"]))]
        months = _csv_list(filters.get("approval_month"))
        if months:
            sku = sku[sku["approval_month"].isin(months)]
            detail = detail[detail["sku_code_norm"].isin(set(sku["sku_code_norm"]))]
        if filters.get("approval_start"):
            sku = sku[pd.to_datetime(sku["approval_date"], errors="coerce") >= pd.to_datetime(filters["approval_start"], errors="coerce")]
            detail = detail[detail["sku_code_norm"].isin(set(sku["sku_code_norm"]))]
        if filters.get("brand"):
            sku = sku[sku["brand"].eq(filters["brand"])]
            detail = detail[detail["sku_code_norm"].isin(set(sku["sku_code_norm"]))]
        statuses = _csv_list(filters.get("region_business_status"))
        if statuses:
            detail = detail[detail["region_business_status"].isin(statuses)]
            sku = sku[sku["sku_code_norm"].isin(set(detail["sku_code_norm"]))]
        inventory_statuses = _csv_list(filters.get("inventory_data_status"))
        if inventory_statuses:
            detail = detail[detail["inventory_data_status"].isin(inventory_statuses)]
            sku = sku[sku["sku_code_norm"].isin(set(detail["sku_code_norm"]))]
        keyword = str(filters.get("keyword") or "").strip().lower()
        if keyword:
            sku = sku[sku["sku_code"].str.lower().str.contains(keyword, na=False) | sku["product_name"].str.lower().str.contains(keyword, na=False)]
            detail = detail[detail["sku_code_norm"].isin(set(sku["sku_code_norm"]))]
        issue = str(filters.get("issue_type") or "").strip()
        if issue:
            issue_cols = [c for c in ["business_issue_tags", "coverage_issue_tags", "data_quality_tags", "scope_quality_tag"] if c in sku.columns]
            combined = sku[issue_cols].astype(str).agg("；".join, axis=1) if issue_cols else pd.Series([""] * len(sku), index=sku.index)
            sku = sku[combined.str.contains(issue, na=False)]
            detail = detail[detail["sku_code_norm"].isin(set(sku["sku_code_norm"]))]
        return sku, detail, metrics

    def candidate_health(self, candidate_id: str | None = None) -> dict[str, Any]:
        if candidate_id is None:
            candidate_id = _resolve_default_candidate_id()
        info = self.candidate_info(candidate_id)
        candidate_id = info["candidate_id"]
        manifest = json.loads((VERSIONS / candidate_id / "candidate_manifest.json").read_text(encoding="utf-8"))
        return {
            "status": "ok",
            "candidate_id": candidate_id,
            "candidate_status": manifest.get("status", "unpublished"),
            "release_readiness": info.get("release_readiness", ""),
            "test_status": info.get("test_status", ""),
            "notice": "当前展示候选版本，尚未发布",
            "formal_data_version": "phase2-validation",
        }

    def candidate_options(self, candidate_id: str | None = None) -> dict[str, Any]:
        if candidate_id is None:
            candidate_id = _resolve_default_candidate_id()
        candidate_id = self.candidate_info(candidate_id)["candidate_id"]
        sku, detail, _metrics = self._candidate_frames(candidate_id)
        def values(df: pd.DataFrame, col: str) -> list[str]:
            return sorted(v if v else "未填写" for v in df[col].dropna().astype(str).unique())
        purchaser_source = "purchaser_raw" if "purchaser_raw" in sku.columns else "purchaser"
        purchasers = sorted({name for value in sku[purchaser_source].dropna().astype(str) for name in _split_people(value)})
        procurement_types = [value for value in ["集采", "地采"] if value in set(sku["procurement_type_standard"].dropna().astype(str))]
        return {
            "candidate_id": candidate_id,
            "procurement_types": procurement_types,
            "regions": values(detail, "region_standard"),
            "purchasers": purchasers,
            "approval_months": values(sku, "approval_month"),
            "brands": values(sku, "brand"),
            "region_business_statuses": values(detail, "region_business_status"),
            "inventory_data_statuses": values(detail, "inventory_data_status"),
        }

    def candidate_summary(self, filters: dict[str, Any]) -> dict[str, Any]:
        sku, detail, metrics = self._candidate_filter(filters)
        valid_detail = detail[detail["stock_rate_valid_for_formal_metric"].astype(str).str.lower().eq("true")]
        den = _sum(valid_detail["stock_rate_denominator"]) if len(valid_detail) else 0
        numerator = _sum(valid_detail["stock_rate_numerator"]) if len(valid_detail) else 0
        rates = sku["store_in_stock_rate"].map(_num) if "store_in_stock_rate" in sku.columns else pd.Series(dtype=float)
        valid_rates = rates.map(lambda x: not math.isnan(x)).astype(bool)
        zero = (valid_rates & rates.eq(0)).astype(bool)
        pos_low = (valid_rates & rates.gt(0) & rates.lt(0.5)).astype(bool)
        gmv = _sum(sku["gmv"]) if "gmv" in sku.columns else 0
        gp = _sum(sku["gross_profit_amount"]) if "gross_profit_amount" in sku.columns else 0
        return {
            "candidate_id": filters.get("candidate_id") or _resolve_default_candidate_id(),
            "notice": "当前展示候选版本，尚未发布",
            "sku_count": int(sku["sku_code_norm"].nunique()),
            "valid_stock_rate_sku_count": int(valid_rates.sum()),
            "weighted_stock_rate": stock_rate(numerator, den),
            "zero_stock_rate_sku_count": int(zero.sum()),
            "positive_low_stock_rate_sku_count": int(pos_low.sum()),
            "low_stock_rate_total_sku_count": int((zero | pos_low).sum()),
            "gmv": gmv,
            "gmv_contribution_rate": _rate(gmv, float(metrics.get("gmv") or 0)),
            "gross_profit_amount": gp,
            "gross_margin_rate": _rate(gp, gmv),
            "gross_profit_contribution_rate": _rate(gp, float(metrics.get("gross_profit_amount") or 0)),
        }

    def candidate_products(self, filters: dict[str, Any]) -> dict[str, Any]:
        sku, _detail, _metrics = self._candidate_filter(filters)
        sort_field = filters.get("sort_field") or "gmv"
        sort_order = filters.get("sort_order") or "descend"
        if sort_field in sku.columns:
            if sort_field in {"gmv", "gross_profit_amount", "gross_margin_rate", "target_region_count_new"}:
                sku = sku.assign(_sort=sku[sort_field].map(_num)).sort_values("_sort", ascending=(sort_order == "ascend")).drop(columns=["_sort"])
            else:
                sku = sku.sort_values(sort_field, ascending=(sort_order == "ascend"))
        page = max(int(filters.get("page") or 1), 1)
        page_size = min(max(int(filters.get("page_size") or 20), 1), 200)
        rows = sku.iloc[(page - 1) * page_size:(page - 1) * page_size + page_size].to_dict(orient="records")
        return {"total": len(sku), "page": page, "page_size": page_size, "items": [_clean_record(r) for r in rows]}

    def candidate_regions(self, filters: dict[str, Any]) -> dict[str, Any]:
        _sku, detail, _metrics = self._candidate_filter(filters)
        page = max(int(filters.get("page") or 1), 1)
        page_size = min(max(int(filters.get("page_size") or 50), 1), 500)
        rows = detail.iloc[(page - 1) * page_size:(page - 1) * page_size + page_size].to_dict(orient="records")
        return {"total": len(detail), "page": page, "page_size": page_size, "items": [_clean_record(r) for r in rows]}

    def candidate_export(self, filters: dict[str, Any]) -> bytes:
        sku, detail, _metrics = self._candidate_filter(filters)
        # 导出白名单过滤：移除用户无需看到的内部列
        exclude_cols = [c for c in self._EXPORT_EXCLUDE_COLUMNS if c in sku.columns]
        if exclude_cols:
            sku = sku.drop(columns=exclude_cols)
        exclude_cols_detail = [c for c in self._EXPORT_EXCLUDE_COLUMNS if c in detail.columns]
        if exclude_cols_detail:
            detail = detail.drop(columns=exclude_cols_detail)
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            pd.DataFrame([{"filter_key": k, "filter_value": v} for k, v in filters.items()]).to_excel(writer, index=False, sheet_name="筛选条件")
            sku.to_excel(writer, index=False, sheet_name="SKU明细")
            detail.to_excel(writer, index=False, sheet_name="区域明细")
        buffer.seek(0)
        return buffer.read()


dashboard_data = DashboardData()
