"""U2+U3+U4 正式数据更新中心后端服务

U2: 源文件自动扫描 + 只读校验
U3: 新旧指标差异预览
U4: 正式更新、快照、回滚

保护边界：
- 不修改原始Excel
- 不修改versions/formal-version.json
- 不生成candidate_*版本
- 正式数据更新写入 data-output/formal-current/（原子切换）
- 快照写入 snapshots/update_<timestamp>/
"""
from __future__ import annotations

import hashlib
import json
import math
import re
import gc
import shutil
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
try:
    from .city_summary import compute_city_summary_frame
    from .classification_service import load_mapping
    from .field_normalization import GROSS_PROFIT_ALIASES, normalize_column_name, normalize_frame_columns, normalize_sku_code
    from .stock_rate import cap_stock_rate
    from . import inventory_service
except ImportError:
    from backend.app.services.city_summary import compute_city_summary_frame
    from backend.app.services.classification_service import load_mapping
    from backend.app.services.field_normalization import GROSS_PROFIT_ALIASES, normalize_column_name, normalize_frame_columns, normalize_sku_code
    from backend.app.services.stock_rate import cap_stock_rate
    from backend.app.services import inventory_service

ROOT = Path(__file__).resolve().parents[3]
STAGING_BASE = ROOT / "data-staging" / "formal-update"
LOGS = ROOT / "logs"
UPDATE_LOG = LOGS / "update-center.log"
UPDATE_ERR = LOGS / "update-center.err"

# 源文件目录
NEW_PRODUCT_DIR = ROOT / "新品基础数据"
WEEKLY_DATA_DIR = ROOT / "启用、库存、动销数据"
SALES_DATA_DIR = ROOT / "销售数据"
SKU_TABLE_FILENAME = "sku底表.xlsx"
SELL_THROUGH_DATA_FILENAME = "新品动销率.csv"

# 11城常量
REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
GZ = "广州"
SZ = "深圳"
HN = "湖南"
CF3 = "南京战区"
CF4 = "长丰药房一区"
JC = "集采"
DC = "地采"
MT_NEW = "新品会"
MT_SPORT = "运动式补品"
MT_BOTH = "新品会与运动式补品"
UNBUILT_SKU_DISPLAY = "未建码"
UNBUILT_SKU_TOKENS = {"", "暂未建码", "未建码"}
DATA_NA = "数据暂缺"
RATE_ZERO = "现货率为0"
POS_LOW = "0<现货率<50%"
STOCK_NO_SALES = "当前有库存但最近完整月无销售"
INV_PENDING = "库存数据待补充"
STR_ZERO = "近90天门店动销率为0"
STR_LOW = "0<近90天门店动销率<50%"
SUBMISSION_SUCCESS = "成功"
SUBMISSION_FAIL = "失败"
WEEKLY_UNMATCHED = "周五数据未匹配"
ENABLED_ZERO = "启用门店数为0"

MONTH_FIELDS = ["jan_qty", "feb_qty", "mar_qty", "apr_qty", "may_qty", "jun_until_17_qty"]

# 字段同义词（与import_service保持一致）
FIELD_SYNONYMS = {
    "sku_code": ["SKU编码", "商品编码", "商品id", "sku", "编码", "sku_id"],
    "product_name": ["商品名称", "商品名称*", "商品通用名"],
    "spec": ["规格", "规格*"],
    "manufacturer": ["生产厂商", "生产厂家*", "厂家"],
    "brand": ["品牌", "品牌*"],
    "region": ["城市", "城市名称", "战区", "经营区域", "药房名称（总部）", "铺货城市*\n全国包含广深", "city"],
    "report_city_raw": ["提报城市"],
    "standard_city_scope": ["城市（标准化）"],
    "purchaser": ["采购", "采购负责人", "提报采购", "采购经理负责人*"],
    "procurement_type": ["集地", "集采&地采"],
    "meeting_type": ["类型", "过会类型"],
    "approval_date": ["过会时间", "新品确认日期"],
    "new_product_date": ["新品确认日期"],
    "enabled_time": ["启用时间"],
    "dt": ["dt", "日期"],
    "third_dept": ["三级部门名称", "dept_name_3"],
    "fourth_dept": ["四级部门名称"],
    "enabled_store_count": ["启用门店数", "O2O启用门店数", "O2O_启用门店数（不含药机和仓前店）"],
    "out_of_stock_store_count": ["缺货门店数", "O2O_缺货门店数（不含药机和仓前店）"],
    "physical_stock_qty": ["门店现货库存", "库存数量"],
    "available_stock_qty": ["门店可用库存"],
    "in_stock_store_count": ["有库存门店数"],
    "sales_store_count_excluding_yipan_90d": ["剔除一盘货动销门店数_近90天"],
    "sales_store_count_including_yipan_90d": ["动销门店数_近90天"],
    "qty_with_yph": ["总销量_含一盘货", "销售数量"],
    "qty_without_yph": ["总销量_剔除一盘货", "销售数量"],
    "sales_amount": ["总销售额", "商品销售额"],
    "gross_profit": GROSS_PROFIT_ALIASES,
    "o2o_qty": ["O2O销量"],
    "o2o_amount": ["O2O销售额"],
    "o2o_profit": ["O2O毛利额"],
    "offline_qty": ["线下销量", "线下销量_近90天"],
    "offline_amount": ["线下销售额", "线下销售额_近90天"],
    "offline_profit": ["线下毛利额", "线下毛利额_近90天"],
}

REQUIRED = {
    "new_product": ["sku_code", "product_name", "report_city_raw", "standard_city_scope", "purchaser", "procurement_type", "meeting_type"],
    "inventory": ["sku_code", "region", "enabled_store_count", "out_of_stock_store_count", "physical_stock_qty", "available_stock_qty"],
    "weekly": ["sku_code", "region", "enabled_store_count", "in_stock_store_count"],
    # 新动销率文件按业务确认的固定列位读取：A城市/战区、B区域/部门、C门店、D商品编码、G近90天门店有货天数。
    "sell_through": [],
    "sales": ["dt", "third_dept", "fourth_dept", "sku_code", "qty_with_yph", "qty_without_yph"],
}

SALES_NUMERIC_FIELDS = [
    "qty_with_yph", "qty_without_yph", "sales_amount", "gross_profit",
    "o2o_qty", "o2o_amount", "o2o_profit", "offline_qty", "offline_amount", "offline_profit",
]

# 后台任务管理
_TASKS: dict[str, threading.Thread] = {}
_TASK_LOCK = threading.Lock()
_CANCEL_REQUESTS: set[str] = set()
INVENTORY_T1_FILENAME = "总部库存分析t1数据.xlsx"


# ─── 工具函数 ───

def _append_log(path: Path, message: str):
    LOGS.mkdir(exist_ok=True)
    with path.open("a", encoding="utf-8", buffering=1) as f:
        f.write(f"{datetime.now().isoformat(timespec='seconds')} {message}\n")
        f.flush()


def _log(message: str):
    _append_log(UPDATE_LOG, message)


def _log_error(message: str):
    _append_log(UPDATE_ERR, message)


def _json_default(value: Any):
    if isinstance(value, float) and math.isnan(value):
        return None
    if hasattr(value, "isoformat"):
        return value.isoformat()
    return str(value)


def _write_json(path: Path, payload: Any):
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2, default=_json_default), encoding="utf-8")


def _read_json(path: Path, default: Any):
    if not path.exists():
        return default
    try:
        text = path.read_text(encoding="utf-8").strip()
        if not text:
            return default
        return json.loads(text)
    except (json.JSONDecodeError, UnicodeDecodeError) as e:
        _log_error(f"_read_json parse error: {path} error={e}")
        return default


def _safe_rename(src: Path, dst: Path) -> None:
    """Windows兼容的目录重命名：先删除目标（如存在），再重命名。"""
    if dst.exists():
        shutil.rmtree(dst, ignore_errors=True)
    src.rename(dst)


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _batch_dir(batch_id: str) -> Path:
    return STAGING_BASE / batch_id


def _num(value: Any) -> float:
    text = "" if pd.isna(value) else str(value).strip()
    if text in {"", DATA_NA, "nan", "NaN"}:
        return math.nan
    try:
        return float(text)
    except Exception:
        return math.nan


def _normalize_source_sku(value: Any) -> str:
    """Normalize source SKU cells; business placeholders are unbuilt, not real codes."""
    text = "" if pd.isna(value) else str(value).strip()
    return "" if text in UNBUILT_SKU_TOKENS else text


def _sum(series: pd.Series) -> float:
    return float(sum(x for x in series.map(_num) if not math.isnan(x)))


def _rate(num: float, den: float) -> float | None:
    return None if den == 0 else num / den


def _standard_region(value: str) -> str:
    text = re.sub(r"[\s\u3000\xa0]+", "", str(value or ""))
    if "长丰" in text:
        return "长丰"
    if "武汉" in text or "湖北" in text:
        return "湖北"
    for r in REGIONS:
        if r in text:
            return r
    return ""


# ─── 铺货范围统一配置（从 config/scope_rules.json 加载） ───
_SCOPE_CFG_PATH = ROOT / "config" / "scope_rules.json"
_scope_cfg: dict[str, Any] | None = None


def _load_scope_config() -> dict[str, Any]:
    global _scope_cfg
    if _scope_cfg is None:
        try:
            with open(_SCOPE_CFG_PATH, encoding="utf-8") as f:
                _scope_cfg = json.load(f)
        except Exception:
            _scope_cfg = {}
    return _scope_cfg


def _parse_scope_with_unknown(value: str) -> tuple[list[str], list[str]]:
    text = str(value or "")
    if not text:
        return [], ["空城市范围"]
    cfg = _load_scope_config()
    all_regions = cfg.get("regions", REGIONS)
    # 1. 全国性关键词 → 全部11城（含排除模式：全国剔XX/全国除XX）
    national_kw = cfg.get("national_scope_keywords", ["全国"])
    is_national = any(kw in text for kw in national_kw)
    if is_national:
        has_exclusion = "剔" in text or "除" in text or "不含" in text
        if has_exclusion:
            result = list(all_regions)
            unknown_exclusions: list[str] = []
            for marker in ["剔", "除", "不含"]:
                if marker in text:
                    idx = text.index(marker)
                    exc_text = text[idx + len(marker):]
                    cleaned = re.sub(r"[（）()，,、/\\]+", " ", exc_text)
                    tokens = [t.strip() for t in cleaned.split() if t.strip()]
                    for r in all_regions:
                        if r in exc_text and r in result:
                            result.remove(r)
                    for alias, target in cfg.get("region_name_aliases", {}).items():
                        if alias in exc_text and target in result:
                            result.remove(target)
                    for alias, cities in cfg.get("region_aliases", {}).items():
                        if alias in exc_text:
                            for c in cities:
                                if c in result:
                                    result.remove(c)
                    for token in tokens:
                        matched = False
                        for r in all_regions:
                            matched = matched or (r in token)
                        for alias in cfg.get("region_name_aliases", {}):
                            matched = matched or (alias in token)
                        for alias in cfg.get("region_aliases", {}):
                            matched = matched or (alias in token)
                        if not matched:
                            unknown_exclusions.append(token)
                    break
            return result, unknown_exclusions
        return list(all_regions), []
    out: list[str] = []
    # 2. 区域别名（广深/广东/京津/川渝/北上广深）
    aliases = cfg.get("region_aliases", {})
    for alias, cities in aliases.items():
        if alias in text:
            for c in cities:
                if c not in out:
                    out.append(c)
    # 3. 城市门店/商圈名称 → 对应城市
    city_stores = cfg.get("city_store_names", {})
    for city, store_names in city_stores.items():
        if any(sn in text for sn in store_names):
            if city not in out:
                out.append(city)
    # 4. 逐个匹配正式城市名
    for r in all_regions:
        if r in text and r not in out:
            out.append(r)
    # 5. 城市名别名（武汉→湖北）
    name_aliases = cfg.get("region_name_aliases", {})
    for alias, target in name_aliases.items():
        if alias in text and target not in out:
            out.append(target)
    return out, ([] if out else [text])


def _parse_scope(value: str) -> list[str]:
    regions, _unknown = _parse_scope_with_unknown(value)
    return regions


def _normalize_meeting_type(value: Any) -> str:
    text = str(value or "").strip().replace("＋", "+")
    if text in (MT_NEW, MT_SPORT, MT_BOTH):
        return text
    if text in (
        "新品会+运动式补品",
        "新品会和运动式补品",
        "新品会/运动式补品",
    ):
        return MT_BOTH
    return ""


def _standardize_weekly_region(value: Any) -> str:
    """周五启用/库存/动销数据使用与sku底表一致的正式城市口径。"""
    return _standard_region(str(value or ""))


def _parse_approval_date(value: Any):
    text = str(value or "").strip()
    if not text:
        return None
    try:
        return pd.to_datetime(text, errors="coerce")
    except Exception:
        return None


def _approval_month(value: Any) -> str:
    dt = _parse_approval_date(value)
    if dt is None or pd.isna(dt):
        return "--"
    return str(dt.strftime("%Y-%m"))


def _issue(level: str, item: str, message: str, sample=None) -> dict[str, Any]:
    return {"level": level, "item": item, "message": message, "sample": sample or []}


def _field_mapping(columns: list[str]) -> dict[str, str | None]:
    normalized = {normalize_column_name(c): normalize_column_name(c) for c in columns}
    mapping: dict[str, str | None] = {}
    for standard, names in FIELD_SYNONYMS.items():
        found = None
        for name in names:
            if name in normalized:
                found = normalized[name]
                break
        if not found:
            for col in normalized:
                compact = re.sub(r"\s+", "", col).lower()
                if any(re.sub(r"\s+", "", n).lower() in compact for n in names):
                    found = normalized[col]
                    break
        mapping[standard] = found
    return mapping


def _month_from_filename(filename: str) -> int | None:
    m = re.search(r"([1-9]|1[0-2])月", filename)
    return int(m.group(1)) if m else None


# ─── 源文件扫描 ───

def scan_source_files() -> dict[str, Any]:
    """自动扫描3个固定目录，识别4种文件类型，创建暂存批次。"""
    batch_id = "batch_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    batch = _batch_dir(batch_id)
    suffix = 1
    while batch.exists():
        batch = _batch_dir(f"{batch_id}_{suffix}")
        suffix += 1
    batch.mkdir(parents=True)

    files: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []

    # 1. 扫描新品基础数据目录：基础主数据只使用 sku底表.xlsx
    _log(f"SCAN scanning {NEW_PRODUCT_DIR}")
    np_files = _scan_dir(NEW_PRODUCT_DIR, ".xlsx")
    for f in np_files:
        ftype = _classify_new_product_file(f["name"])
        f["file_type"] = ftype
        if ftype == "ignored_base_file":
            f["status"] = "ignored"
            f["ignore_reason"] = "单表模式下仅使用sku底表.xlsx，旧基础表不参与预览和正式更新"
        files.append(f)

    # 2. 扫描周五现货率与新品动销率目录
    _log(f"SCAN scanning {WEEKLY_DATA_DIR}")
    weekly_files = _scan_dir(WEEKLY_DATA_DIR, [".xlsx", ".csv"])
    for f in weekly_files:
        if f["name"] == INVENTORY_T1_FILENAME:
            f["file_type"] = "inventory_t1"
        else:
            f["file_type"] = "sell_through_data" if f["name"] == SELL_THROUGH_DATA_FILENAME else "weekly_data"
        files.append(f)

    # 3. 扫描月度销售目录
    _log(f"SCAN scanning {SALES_DATA_DIR}")
    sales_files = _scan_dir(SALES_DATA_DIR, [".xlsx", ".csv"])
    for f in sales_files:
        month = _month_from_filename(f["name"])
        f["file_type"] = "monthly_sales"
        f["month"] = month
        files.append(f)
    june_full = [
        f for f in files
        if f.get("file_type") == "monthly_sales"
        and f.get("month") == 6
        and "6月全品销售数据" in f.get("name", "")
    ]
    if june_full:
        for f in files:
            if (
                f.get("file_type") == "monthly_sales"
                and f.get("month") == 6
                and "截至617" in f.get("name", "")
            ):
                f["status"] = "ignored"
                f["ignore_reason"] = "6月完整全品销售数据已存在，本文件不参与预览，避免重复累计"
    identified_months = {
        f.get("month") for f in files
        if f.get("file_type") == "monthly_sales" and f.get("month") and f.get("status") != "ignored"
    }
    if set(range(1, 7)).issubset(identified_months):
        for f in files:
            if f.get("file_type") == "monthly_sales" and f.get("name", "").startswith("H1"):
                f["status"] = "ignored"
                f["ignore_reason"] = "1-6月独立月度文件已齐全，H1汇总文件不参与预览，避免重复累计"

    # 检查必需文件
    active_files = [f for f in files if f.get("file_type") != "ignored_base_file" and f.get("status") != "ignored"]
    has_new_product = any(f["file_type"] == "new_product" for f in active_files)
    has_weekly = any(f["file_type"] == "weekly_data" for f in active_files)
    has_sell_through = any(f["file_type"] == "sell_through_data" for f in active_files)
    has_sales = any(f["file_type"] == "monthly_sales" for f in files)

    if not has_new_product:
        errors.append(_issue("blocking", "sku底表缺失", f"未找到{SKU_TABLE_FILENAME}"))
    if not has_weekly:
        errors.append(_issue("blocking", "周五数据缺失", "未在'启用、库存、动销数据'目录下找到xlsx文件"))
    if not has_sell_through:
        errors.append(_issue("blocking", "新品动销率数据缺失", f"未识别到{SELL_THROUGH_DATA_FILENAME}"))
    if not has_sales:
        errors.append(_issue("blocking", "月度销售数据缺失", "未在'销售数据'目录下找到xlsx文件"))
    # 检查重复候选
    type_counts: dict[str, int] = {}
    for f in active_files:
        t = f["file_type"]
        type_counts[t] = type_counts.get(t, 0) + 1
    for t, cnt in type_counts.items():
        if t in ("new_product", "weekly_data", "sell_through_data") and cnt > 1:
            warnings.append(_issue("warning", f"{t}存在多个候选文件", f"发现{cnt}个{t}文件，将使用第一个"))

    # 检查月度销售月份
    sales_months = [f["month"] for f in active_files if f["file_type"] == "monthly_sales" and f.get("month")]
    if sales_months:
        month_counts: dict[int, int] = {}
        for m in sales_months:
            month_counts[m] = month_counts.get(m, 0) + 1
        for m, cnt in month_counts.items():
            if cnt > 1:
                errors.append(_issue("blocking", "月度销售月份重复", f"{m}月存在{cnt}个文件"))
        if len(sales_months) < 1:
            errors.append(_issue("blocking", "月度销售数据不足", "至少需要1个月度销售文件"))

    # 保存结果
    for f in files:
        f["filename"] = f.get("name", "")
        f["status"] = f.get("status", "found")
    scan_result = {
        "batch_id": batch_id,
        "scanned_at": datetime.now().isoformat(timespec="seconds"),
        "source_directories": {
            "new_product": str(NEW_PRODUCT_DIR),
            "weekly_data": str(WEEKLY_DATA_DIR),
            "sales_data": str(SALES_DATA_DIR),
        },
        "files": files,
        "file_count": len(files),
        "type_counts": type_counts,
        "errors": errors,
        "warnings": warnings,
        "has_required_files": len(errors) == 0,
        "missing_types": [e["name"] for e in errors if e.get("level") == "blocking"],
        "duplicates": [w["message"] for w in warnings if "多个候选" in w.get("message", "")],
    }
    _write_json(batch / "scan_result.json", scan_result)

    metadata = {
        "batch_id": batch_id,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "status": "scanned",
        "scan_status": "completed",
        "has_blocking_errors": len(errors) > 0,
        "file_count": len(files),
    }
    _write_json(batch / "metadata.json", metadata)

    _log(f"SCAN DONE batch={batch_id} files={len(files)} errors={len(errors)} warnings={len(warnings)}")
    return scan_result


def _scan_dir(directory: Path, extension: str | tuple[str, ...] | list[str]) -> list[dict[str, Any]]:
    """扫描目录下的文件，返回文件信息列表。"""
    results = []
    if not directory.exists():
        _log(f"SCAN directory not found: {directory}")
        return results
    extensions = (extension,) if isinstance(extension, str) else tuple(extension)
    files: list[Path] = []
    for ext in extensions:
        files.extend(directory.glob(f"*{ext}"))
    for f in sorted(set(files)):
        if f.is_file() and not f.name.startswith("~$"):
            stat = f.stat()
            results.append({
                "name": f.name,
                "path": str(f),
                "size": stat.st_size,
                "modified_time": datetime.fromtimestamp(stat.st_mtime).isoformat(timespec="seconds"),
                "sha256": _sha256(f),
            })
    return results


def _classify_new_product_file(filename: str) -> str:
    """单表模式下，仅sku底表.xlsx参与基础主数据读取。"""
    if filename == SKU_TABLE_FILENAME:
        return "new_product"
    return "ignored_base_file"


# ─── 暂存批次管理 ───

def list_batches() -> list[dict[str, Any]]:
    """列出所有暂存批次。"""
    if not STAGING_BASE.exists():
        return []
    rows = []
    for path in sorted(STAGING_BASE.iterdir(), reverse=True):
        if path.is_dir() and path.name.startswith("batch_"):
            meta = _read_json(path / "metadata.json", {})
            if meta.get("status") == "deleted":
                continue
            rows.append({
                "batch_id": meta.get("batch_id", path.name),
                "status": meta.get("status", "unknown"),
                "created_at": meta.get("created_at", ""),
                "scan_status": meta.get("scan_status", ""),
                "validation_status": meta.get("validation_status", ""),
                "preview_status": meta.get("preview_status", ""),
                "has_blocking_errors": meta.get("has_blocking_errors", False),
                "file_count": meta.get("file_count", 0),
            })
    return rows


def get_batch(batch_id: str) -> dict[str, Any]:
    """获取批次详情。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")
    metadata = _read_json(batch / "metadata.json", {})
    return {
        "metadata": metadata,
        "scan_result": _read_json(batch / "scan_result.json", None),
        "validation_report": _read_json(batch / "validation_report.json", None),
        "preview_result": _read_json(batch / "preview_result.json", None),
    }


def delete_batch(batch_id: str) -> dict[str, Any]:
    """删除暂存批次。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        return {"deleted": False, "message": "批次不存在"}
    gc.collect()
    try:
        shutil.rmtree(batch)
        return {"deleted": True, "batch_id": batch_id, "physical_delete": True}
    except PermissionError:
        meta = _read_json(batch / "metadata.json", {})
        meta.update({
            "status": "deleted",
            "deleted_at": datetime.now().isoformat(timespec="seconds"),
        })
        _write_json(batch / "metadata.json", meta)
        return {"deleted": True, "batch_id": batch_id, "physical_delete": False}


# ─── 数据校验 ───

def validate_source_files(batch_id: str) -> dict[str, Any]:
    """对扫描结果执行15项校验。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")

    scan_result = _read_json(batch / "scan_result.json", None)
    if not scan_result:
        raise ValueError(f"批次 {batch_id} 无扫描结果，请先执行扫描")

    files = [f for f in scan_result.get("files", []) if f.get("status") != "ignored"]
    issues: list[dict[str, Any]] = []
    file_results: list[dict[str, Any]] = []

    # 按类型分组
    np_file = _first_file(files, "new_product")
    weekly_file = _first_file(files, "weekly_data")
    sell_through_file = _first_file(files, "sell_through_data")
    inventory_t1_file = _first_file(files, "inventory_t1")
    sales_files = [f for f in files if f["file_type"] == "monthly_sales"]

    # 校验1: 必需文件齐全
    if not np_file:
        issues.append(_issue("blocking", "必需文件缺失", f"{SKU_TABLE_FILENAME}缺失"))
    if not weekly_file:
        issues.append(_issue("blocking", "必需文件缺失", "周五启用库存动销数据缺失"))
    if not sell_through_file:
        issues.append(_issue("blocking", "必需文件缺失", f"{SELL_THROUGH_DATA_FILENAME}缺失"))
    if not sales_files:
        issues.append(_issue("blocking", "必需文件缺失", "至少需要1个月度销售文件"))

    # 校验新品基础数据
    if np_file:
        result = _validate_sku_table_file(np_file)
        file_results.append(result)
        issues.extend(result.get("issues", []))

    # The category-owner mapping is an authoritative exact-match dimension.
    # Conflicting owners must stop the formal update instead of silently taking
    # whichever workbook row happened to be read first.
    try:
        category_mapping = load_mapping()
        if category_mapping.owner_conflicts:
            conflicts = [key.removeprefix("first:").removeprefix("second:") for key in category_mapping.owner_conflicts]
            issues.append(_issue("blocking", "采购分工表品类负责人冲突", f"{len(conflicts)}个标准化品类对应多个负责人", conflicts[:20]))
        else:
            issues.append(_issue("pass", "采购分工表品类负责人", "已按动态字段名读取《采购分工表》，未发现同一品类多人冲突"))
        if category_mapping.blank_owner_keys:
            issues.append(_issue("warning", "采购分工表存在空白负责人", f"{len(category_mapping.blank_owner_keys)}个品类负责人为空"))
    except Exception as exc:
        issues.append(_issue("blocking", "采购分工表校验失败", str(exc)))

    # 校验周五数据
    if weekly_file:
        result = _validate_excel_file(weekly_file, "weekly")
        file_results.append(result)
        issues.extend(result.get("issues", []))
    if sell_through_file:
        result = _validate_excel_file(sell_through_file, "sell_through")
        required_positions = [0, 1, 2, 3, 6, 7, 8, 9]
        if result.get("field_count", 0) <= max(required_positions):
            result["issues"].append(_issue("blocking", "新品动销率字段缺失", "需要至少识别A/B/C/D/G/H/I/J列"))
            result["status"] = "blocking"
        else:
            result["issues"].append(_issue("pass", "新品动销率字段识别", "已识别A/B/C/D/G/H/I/J列：城市、部门、门店、SKU、有货天数、可用库存、含/剔除一盘货销量"))
        file_results.append(result)
        issues.extend(result.get("issues", []))

    # 校验月度销售
    if not inventory_t1_file:
        issues.append(_issue("blocking", "库存分析数据缺失", f"未找到精确文件名 {INVENTORY_T1_FILENAME}"))
    else:
        try:
            inventory_report = inventory_service.build_inventory_detail(
                output_csv=batch / "inventory_detail.csv",
                report_path=batch / "inventory_validation.json",
            )
            file_results.append({"file_type": "inventory_t1", "filename": INVENTORY_T1_FILENAME,
                                 "status": "pass", "validation_detail": inventory_report})
            issues.extend([
                _issue("pass", "库存明细总记录数", str(inventory_report["final_rows"])),
                _issue("pass", "成功匹配过会时间的记录数", str(inventory_report["approval_date_matched_rows"])),
                _issue("pass", "未匹配过会时间的记录数", str(inventory_report["approval_date_unmatched_rows"])),
                _issue("pass", "门店已到货记录数", str(inventory_report["store_arrived_rows"])),
                _issue("pass", "关注门店到货记录数", str(inventory_report["store_arrival_attention_rows"])),
                _issue("pass", "关注仓到货记录数", str(inventory_report["warehouse_arrival_attention_rows"])),
                _issue("pass", "无需关注记录数", str(inventory_report["no_attention_rows"])),
                _issue("pass", "重复城市×SKU数量", str(inventory_report["duplicate_city_sku_count"])),
                _issue("pass", "广东重复合并数量", str(inventory_report["guangdong_duplicate_merge_count"])),
                _issue("pass", "异常日期数量", str(inventory_report["abnormal_date_count"])),
            ])
        except Exception as exc:
            issues.append(_issue("blocking", "库存分析数据校验失败", str(exc)))

    for sf in sales_files:
        result = _validate_excel_file(sf, "sales")
        file_results.append(result)
        issues.extend(result.get("issues", []))

    # 校验8: 月度销售月份可识别
    unidentifiable_months = [f["name"] for f in sales_files if not f.get("month")]
    if unidentifiable_months:
        issues.append(_issue("warning", "月份无法识别", f"以下文件无法从文件名识别月份: {', '.join(unidentifiable_months)}"))

    # 校验9: 无重复月份
    months = [f["month"] for f in sales_files if f.get("month")]
    dup_months = [m for m in set(months) if months.count(m) > 1]
    if dup_months:
        issues.append(_issue("blocking", "月份重复", f"以下月份存在重复文件: {sorted(dup_months)}"))

    # 校验10: 完整月和非完整月可识别
    for sf in sales_files:
        month = sf.get("month")
        if month:
            sf["is_full_month"] = True
            sf["month_type_note"] = f"{month}月为完整月"

    issues.append(_issue("pass", "基础数据模式", f"已启用{SKU_TABLE_FILENAME}单表模式，旧双表不参与预览和正式更新"))

    # 校验15: 正式11城规则保持不变
    issues.append(_issue("pass", "11城规则", "正式11城规则保持不变: " + "、".join(REGIONS)))

    # 汇总
    blocking = [i for i in issues if i["level"] == "blocking"]
    warning_list = [i for i in issues if i["level"] == "warning"]
    pass_list = [i for i in issues if i["level"] == "pass"]

    validation_report = {
        "batch_id": batch_id,
        "validated_at": datetime.now().isoformat(timespec="seconds"),
        "overall_status": "blocking" if blocking else ("warning" if warning_list else "pass"),
        "blocking_count": len(blocking),
        "warning_count": len(warning_list),
        "pass_count": len(pass_list),
        "issues": issues,
        "file_results": file_results,
    }
    _write_json(batch / "validation_report.json", validation_report)

    meta = _read_json(batch / "metadata.json", {})
    persisted_status, validation_status = _validation_persisted_state(len(blocking), len(warning_list))
    meta.update({
        "status": persisted_status,
        "validation_status": validation_status,
        "validated_at": validation_report["validated_at"],
        "overall_status": validation_report["overall_status"],
        "blocking_count": len(blocking),
        "warning_count": len(warning_list),
        "has_blocking_errors": len(blocking) > 0,
    })
    _write_json(batch / "metadata.json", meta)

    _log(f"VALIDATE DONE batch={batch_id} blocking={len(blocking)} warning={len(warning_list)} pass={len(pass_list)}")
    return validation_report


def _validation_persisted_state(blocking_count: int, warning_count: int) -> tuple[str, str]:
    """Return durable batch and validation states for a completed validation."""
    if int(blocking_count or 0) > 0:
        return "validation_failed", "failed"
    if int(warning_count or 0) > 0:
        return "validated_with_warnings", "completed"
    return "validated", "completed"


def _validation_allows_preview(validation: dict[str, Any] | None) -> bool:
    """Warnings are non-blocking; only an absent report or blocking errors stop preview."""
    if not validation:
        return False
    return not (
        int(validation.get("blocking_count", 0) or 0) > 0
        or validation.get("overall_status") == "blocking"
    )


def _first_file(files: list[dict], file_type: str) -> dict | None:
    """获取指定类型的第一个文件。"""
    for f in files:
        if f.get("file_type") == file_type:
            return f
    return None


def _find_field(columns: list[str], standard_name: str) -> str | None:
    """在列名中查找标准字段对应的原始列名。"""
    mapping = _field_mapping(columns)
    return mapping.get(standard_name)


def _sheet_score(columns: list[str], kind: str) -> int:
    """根据字段映射匹配数给sheet打分，分数越高越可能是目标数据sheet。"""
    mapping = _field_mapping(columns)
    required = REQUIRED.get(kind, [])
    if kind == "sales":
        aggregate_sales = all(mapping.get(field) for field in [
            "region", "sku_code", "qty_without_yph", "sales_amount", "gross_profit",
        ])
        if aggregate_sales:
            required = ["region", "sku_code", "qty_without_yph", "sales_amount", "gross_profit"]
    return sum(1 for f in required if mapping.get(f))


def _read_excel_safe(path: str | Path, kind: str = "new_product") -> pd.DataFrame | None:
    """安全读取Excel文件，使用评分机制选择最佳sheet。"""
    path = Path(path)
    if path.suffix.lower() == ".csv":
        for encoding in ("utf-8-sig", "gbk", "utf-8"):
            try:
                df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding=encoding)
                return normalize_frame_columns(df)
            except UnicodeDecodeError:
                continue
            except Exception:
                return None
        return None
    if kind == "sku_table":
        try:
            xl = pd.ExcelFile(path)
            df = pd.read_excel(xl, sheet_name=xl.sheet_names[0], dtype=str, keep_default_na=False)
            df = normalize_frame_columns(df)
            xl.close()
            return df
        except Exception:
            return None

    # 新品基础数据优先选择"过会通过汇总--仅商品编辑"sheet
    preferred = ["过会通过汇总--仅商品编辑"] if kind == "new_product" else []
    try:
        xl = pd.ExcelFile(path)
        sheet_names = list(xl.sheet_names)
        # 优先尝试preferred sheet，然后按原顺序
        ordered = [s for s in preferred if s in sheet_names] + [s for s in sheet_names if s not in preferred]
        best_sheet = None
        best_score = -1
        best_df = None
        for sheet in ordered:
            try:
                df_head = pd.read_excel(xl, sheet_name=sheet, nrows=50, dtype=str, keep_default_na=False)
                columns = [normalize_column_name(c) for c in df_head.columns]
                # 跳过Unnamed列占比过高的sheet（模板sheet）
                unnamed_count = sum(1 for c in columns if c.startswith("Unnamed"))
                if len(columns) > 0 and unnamed_count / len(columns) > 0.5:
                    continue
                score = _sheet_score(columns, kind)
                if score > best_score:
                    best_sheet = sheet
                    best_score = score
                    best_df = df_head
            except Exception:
                continue
        if best_sheet is not None:
            try:
                df = pd.read_excel(xl, sheet_name=best_sheet, dtype=str, keep_default_na=False)
                df = normalize_frame_columns(df)
                xl.close()
                return df
            except Exception:
                pass
        xl.close()
    except Exception:
        pass
    return None


def _validate_sku_table_file(file_info: dict) -> dict[str, Any]:
    """按新版sku底表单表模式校验基础SKU主数据。"""
    result = _validate_excel_file(file_info, "sku_table")
    result["file_type"] = "new_product"
    if result["status"] == "blocking":
        return result

    df = _read_excel_safe(file_info["path"], kind="sku_table")
    if df is None:
        result["issues"].append(_issue("blocking", "数据读取失败", "无法读取sku底表"))
        result["status"] = "blocking"
        return result

    mapping = _field_mapping(df.columns.tolist())
    required = ["sku_code", "product_name", "report_city_raw", "standard_city_scope",
                "purchaser", "procurement_type", "meeting_type"]
    missing = [f for f in required if not mapping.get(f)]
    result["missing_required_fields"] = missing
    if missing:
        result["issues"].append(_issue("blocking", "sku底表必填字段缺失", f"缺少: {', '.join(missing)}"))
        result["status"] = "blocking"
        return result

    sku_col = mapping["sku_code"]
    product_col = mapping["product_name"]
    report_scope_col = mapping["report_city_raw"]
    standard_scope_col = mapping["standard_city_scope"]
    purchaser_col = mapping["purchaser"]
    procurement_col = mapping["procurement_type"]
    meeting_col = mapping["meeting_type"]
    approval_col = mapping.get("approval_date")

    product_nonblank = df[product_col].astype(str).str.strip().ne("")
    ignored_empty_rows = int((~product_nonblank).sum())
    if ignored_empty_rows:
        result["issues"].append(_issue("pass", "空白占位行", f"{ignored_empty_rows}行商品名称为空，不参与新品统计"))
    df = df[product_nonblank].copy()
    sku_series = df[sku_col].map(_normalize_source_sku)
    blank_sku = int(sku_series.eq("").sum())
    if blank_sku:
        result["issues"].append(_issue("warning", "未建码SKU", f"{blank_sku}行SKU编码为空或标记为暂未建码，将在明细中显示为未建码"))

    procurement = df[procurement_col].astype(str).str.strip()
    bad_procurement = sorted(x for x in procurement.unique() if x and x not in (JC, DC))
    if bad_procurement:
        result["issues"].append(_issue("blocking", "采购类型无法识别", "、".join(bad_procurement[:20])))

    meeting = df[meeting_col].astype(str).str.strip()
    bad_meeting = sorted(x for x in meeting.unique() if x and not _normalize_meeting_type(x))
    if bad_meeting:
        result["issues"].append(_issue("blocking", "过会类型无法识别", "、".join(bad_meeting[:20])))

    purchaser_blank = int(df[purchaser_col].astype(str).str.strip().eq("").sum())
    if purchaser_blank:
        result["issues"].append(_issue("warning", "提报采购为空", f"{purchaser_blank}行提报采购为空"))

    if approval_col:
        approval_blank = df[approval_col].astype(str).str.strip().eq("")
        mt_norm = df[meeting_col].map(_normalize_meeting_type)
        required_date_blank = int((approval_blank & mt_norm.isin([MT_NEW, MT_BOTH])).sum())
        sport_date_blank = int((approval_blank & mt_norm.eq(MT_SPORT)).sum())
        if required_date_blank:
            result["issues"].append(_issue("warning", "过会时间为空", f"{required_date_blank}行新品会/双标签过会时间为空，过会月份显示--"))
        if sport_date_blank:
            result["issues"].append(_issue("pass", "纯运动式补品过会时间", f"{sport_date_blank}行纯运动式补品过会时间为空，允许显示--"))

    blocking_scope_rows = []
    expanded_pairs: list[tuple[str, str]] = []
    for idx, row in df.iterrows():
        sku = _normalize_source_sku(row.get(sku_col, ""))
        internal = sku or f"UNBUILT_ROW_{idx + 2}"
        scope_text = str(row.get(standard_scope_col, "")).strip() or str(row.get(report_scope_col, "")).strip()
        regions, unknown = _parse_scope_with_unknown(scope_text)
        if unknown:
            blocking_scope_rows.append({"row": idx + 2, "scope": scope_text, "unknown": unknown})
        for region in regions:
            expanded_pairs.append((internal, region))

    if blocking_scope_rows:
        result["issues"].append(_issue("blocking", "城市范围无法解析", f"{len(blocking_scope_rows)}行城市范围无法解析", blocking_scope_rows[:20]))
    duplicate_pairs = len(expanded_pairs) - len(set(expanded_pairs))
    if duplicate_pairs:
        result["issues"].append(_issue("pass", "SKU×城市去重", f"展开后发现{duplicate_pairs}个重复SKU×城市，将按最早过会时间保留"))

    real_sku_count = int(sku_series[sku_series.ne("")].nunique())
    result["sku_table_summary"] = {
        "row_count": int(len(df)),
        "nonblank_sku_rows": int(sku_series.ne("").sum()),
        "blank_sku_rows": blank_sku,
        "unique_real_skus": real_sku_count,
        "analysis_sku_count_including_unbuilt": real_sku_count + blank_sku,
        "sku_region_before_dedupe": len(expanded_pairs),
        "sku_region_after_dedupe": len(set(expanded_pairs)),
        "meeting_type_distribution": {str(k): int(v) for k, v in df[meeting_col].map(_normalize_meeting_type).value_counts(dropna=False).items()},
        "procurement_type_distribution": {str(k): int(v) for k, v in procurement.value_counts(dropna=False).items()},
    }
    result["issues"].append(_issue("pass", "sku底表识别", f"已识别{SKU_TABLE_FILENAME}，数据行{len(df)}行，展开后SKU×区域{len(set(expanded_pairs))}行"))

    blocking = [i for i in result["issues"] if i["level"] == "blocking"]
    warnings = [i for i in result["issues"] if i["level"] == "warning"]
    result["status"] = "blocking" if blocking else ("warning" if warnings else "pass")
    return result


def _validate_excel_file(file_info: dict, kind: str) -> dict[str, Any]:
    """校验单个Excel文件。"""
    result = {
        "name": file_info.get("name", ""),
        "path": file_info.get("path", ""),
        "file_type": file_info.get("file_type", kind),
        "status": "pending",
        "issues": [],
        "sheet_name": None,
        "row_count": 0,
        "field_count": 0,
        "field_mapping": {},
        "missing_required_fields": [],
    }

    path = Path(file_info["path"])
    if not path.exists():
        result["issues"].append(_issue("blocking", "文件不存在", str(path)))
        result["status"] = "blocking"
        return result

    # 校验2/3: 文件可读取；CSV视为单表数据源
    if path.suffix.lower() == ".csv":
        sheet_names = ["CSV"]
        result["sheet_name"] = "CSV"
    else:
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            sheet_names = list(wb.sheetnames)
            wb.close()
        except Exception as e:
            result["issues"].append(_issue("blocking", "文件无法读取", str(e)))
            result["status"] = "blocking"
            return result

        if not sheet_names:
            result["issues"].append(_issue("blocking", "工作表为空", "Excel文件无工作表"))
            result["status"] = "blocking"
            return result

    # 读取数据
    df = _read_excel_safe(path, kind=kind)
    if df is None:
        result["issues"].append(_issue("blocking", "数据读取失败", "无法从Excel中读取有效数据"))
        result["status"] = "blocking"
        return result

    result["row_count"] = len(df)
    result["field_count"] = len(df.columns)
    columns = df.columns.tolist()
    result["field_mapping"] = _field_mapping(columns)

    # 校验4: 必需字段存在
    required = REQUIRED.get(kind, [])
    if kind == "sales":
        mapping = result["field_mapping"]
        aggregate_sales = all(mapping.get(field) for field in [
            "region", "sku_code", "qty_without_yph", "sales_amount", "gross_profit",
        ])
        if aggregate_sales:
            required = ["region", "sku_code", "qty_without_yph", "sales_amount", "gross_profit"]
            result["issues"].append(_issue("pass", "月度销售汇总格式", "已识别城市、渠道、SKU、销量、销售额和毛利额汇总字段"))
    missing = [f for f in required if not result["field_mapping"].get(f)]
    result["missing_required_fields"] = missing
    if missing:
        result["issues"].append(_issue("blocking", "必填字段缺失", f"缺少: {', '.join(missing)}"))

    # 校验5: SKU编码可按文本读取
    sku_col = result["field_mapping"].get("sku_code")
    if sku_col:
        sku_series = df[sku_col].astype(str).str.strip()
        blank_sku = int(sku_series.eq("").sum())
        if blank_sku > 0:
            result["issues"].append(_issue("warning", "空SKU编码", f"{blank_sku}行SKU编码为空，已记录"))

    # 校验6: 城市字段可标准化
    region_col = result["field_mapping"].get("region")
    if region_col and kind in ("inventory", "weekly"):
        regions = df[region_col].astype(str).map(_standard_region)
        unmapped = int(regions.eq("").sum())
        if unmapped > 0:
            result["issues"].append(_issue("warning", "城市无法标准化", f"{unmapped}行城市字段无法映射到11城"))

    # 校验7: 城市×SKU不重复
    if sku_col and region_col and kind in ("inventory", "weekly"):
        dup = int(pd.DataFrame({"sku": df[sku_col].astype(str).str.strip(), "region": df[region_col].astype(str).map(_standard_region)}).duplicated().sum())
        if dup > 0:
            result["issues"].append(_issue("warning", "SKU×城市重复", f"{dup}行重复"))

    # 校验12: 空SKU编码被记录
    if sku_col:
        blank_count = int(df[sku_col].astype(str).str.strip().eq("").sum())
        if blank_count > 0:
            result["issues"].append(_issue("pass", "空SKU已记录", f"{blank_count}行空SKU已被记录，不参与计算"))

    # 校验14: 周五未匹配保留空值
    if kind == "weekly":
        result["issues"].append(_issue("pass", "周五未匹配规则", "周五数据未匹配的记录将保留空值"))

    # 确定状态
    blocking = [i for i in result["issues"] if i["level"] == "blocking"]
    warnings = [i for i in result["issues"] if i["level"] == "warning"]
    result["status"] = "blocking" if blocking else ("warning" if warnings else "pass")

    return result


# ─── 预览计算（U3） ───

def compute_preview(batch_id: str) -> dict[str, Any]:
    """校验通过后，使用与正式看板相同的业务规则生成临时预览，对比新旧指标差异。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")

    validation = _read_json(batch / "validation_report.json", None)
    if not validation:
        raise ValueError(f"批次 {batch_id} 无校验结果，请先执行校验")

    if validation.get("overall_status") == "blocking":
        raise ValueError(f"批次 {batch_id} 存在阻断错误，无法计算预览")

    scan_result = _read_json(batch / "scan_result.json", {})
    files = [f for f in scan_result.get("files", []) if f.get("status") != "ignored"]

    _log(f"PREVIEW START batch={batch_id}")

    # 读取并处理源文件数据
    np_file = _first_file(files, "new_product")
    weekly_file = _first_file(files, "weekly_data")
    sell_through_file = _first_file(files, "sell_through_data")
    sales_files_list = [f for f in files if f["file_type"] == "monthly_sales"]

    # 1. 读取统一sku底表
    sku_table_df = _read_excel_safe(np_file["path"], kind="sku_table") if np_file else None

    # 2. 读取周五库存动销数据
    weekly_df = _read_excel_safe(weekly_file["path"], kind="weekly") if weekly_file else None
    sell_through_df = _read_excel_safe(sell_through_file["path"], kind="sell_through") if sell_through_file else None

    # 3. 读取月度销售数据
    sales_dfs: dict[int, pd.DataFrame] = {}
    for sf in sales_files_list:
        month = sf.get("month")
        if month:
            df = _read_excel_safe(sf["path"], kind="sales")
            if df is not None:
                sales_dfs[month] = df

    # 构建预览指标（同时获取城市×SKU明细DataFrame）；仅计算一次。
    preview_metrics, preview_detail = _compute_preview_metrics(sku_table_df, weekly_df, sell_through_df, sales_dfs)
    city_summary = compute_city_summary_frame(preview_detail)

    if preview_detail is not None and len(preview_detail) > 0:
        try:
            detail_csv = batch / "preview_detail.csv"
            preview_detail.to_csv(detail_csv, index=False, encoding="utf-8-sig")
            _log(f"PREVIEW DETAIL SAVED batch={batch_id} rows={len(preview_detail)}")
        except Exception as exc:
            _log_error(f"PREVIEW DETAIL SAVE FAILED batch={batch_id} error={exc}")

    # 7. 获取正式指标进行对比
    if city_summary is not None and len(city_summary) > 0:
        try:
            city_csv = batch / "preview_city_summary.csv"
            city_summary.to_csv(city_csv, index=False, encoding="utf-8-sig")
            _log(f"PREVIEW CITY SUMMARY SAVED batch={batch_id} rows={len(city_summary)}")
        except Exception as exc:
            _log_error(f"PREVIEW CITY SUMMARY SAVE FAILED batch={batch_id} error={exc}")

    formal_metrics = _get_formal_metrics()

    # 8. 计算差异
    diff_items = _compute_diff(formal_metrics, preview_metrics)

    # 9. 计算明细差异
    diff_detail = _compute_detail_diff(preview_detail, weekly_df)

    preview_result = {
        "batch_id": batch_id,
        "computed_at": datetime.now().isoformat(timespec="seconds"),
        "preview_metrics": preview_metrics,
        "formal_metrics": formal_metrics,
        "diff_items": diff_items,
        "diff_detail": diff_detail,
        "city_summary": city_summary.to_dict(orient="records") if city_summary is not None else [],
        "status": "completed",
    }
    _write_json(batch / "preview_result.json", preview_result)

    meta = _read_json(batch / "metadata.json", {})
    meta.update({
        "status": "previewed",
        "preview_status": "completed",
        "previewed_at": preview_result["computed_at"],
    })
    _write_json(batch / "metadata.json", meta)

    _log(f"PREVIEW DONE batch={batch_id} metrics={len(preview_metrics)} diff_items={len(diff_items)}")
    return preview_result


def _build_sku_table_detail(sku_table_df: pd.DataFrame | None) -> pd.DataFrame:
    """将sku底表展开为城市×SKU明细，并按最早过会时间去重。"""
    if sku_table_df is None or len(sku_table_df) == 0:
        return pd.DataFrame()

    df = sku_table_df.copy()
    mapping = _field_mapping(df.columns.tolist())
    required = ["sku_code", "product_name", "report_city_raw", "standard_city_scope",
                "purchaser", "procurement_type", "meeting_type"]
    if any(not mapping.get(k) for k in required):
        return pd.DataFrame()

    sku_col = mapping["sku_code"]
    product_col = mapping["product_name"]
    spec_col = mapping.get("spec")
    manufacturer_col = mapping.get("manufacturer")
    report_scope_col = mapping["report_city_raw"]
    standard_scope_col = mapping["standard_city_scope"]
    purchaser_col = mapping["purchaser"]
    procurement_col = mapping["procurement_type"]
    meeting_col = mapping["meeting_type"]
    approval_col = mapping.get("approval_date")

    df = df[df[product_col].astype(str).str.strip().ne("")].copy()
    detail_rows: list[dict[str, Any]] = []
    for idx, row in df.iterrows():
        source_row = int(idx) + 2
        sku_raw = _normalize_source_sku(row.get(sku_col, ""))
        is_unbuilt = sku_raw == ""
        analysis_sku_id = sku_raw if sku_raw else f"UNBUILT_ROW_{source_row}"
        scope_raw = str(row.get(report_scope_col, "")).strip()
        scope_standard = str(row.get(standard_scope_col, "")).strip()
        scope_source = "standard_city_scope" if scope_standard else "report_city_raw"
        scope_text = scope_standard or scope_raw
        regions, unknown = _parse_scope_with_unknown(scope_text)
        approval_date = str(row.get(approval_col, "")).strip() if approval_col else ""
        parsed_date = _parse_approval_date(approval_date)
        meeting_type = _normalize_meeting_type(row.get(meeting_col, ""))
        procurement_type = str(row.get(procurement_col, "")).strip()
        if not regions:
            regions = [""]
        for region in regions:
            detail_rows.append({
                "analysis_sku_id": analysis_sku_id,
                "sku_code_norm": analysis_sku_id,
                "sku_code_display": UNBUILT_SKU_DISPLAY if is_unbuilt else sku_raw,
                "is_unbuilt_sku": "true" if is_unbuilt else "false",
                "product_name": str(row.get(product_col, "")).strip(),
                "specification": str(row.get(spec_col, "")).strip() if spec_col else "",
                "manufacturer": str(row.get(manufacturer_col, "")).strip() if manufacturer_col else "",
                "brand": "",
                "report_city_raw": scope_raw,
                "standard_city_scope": scope_standard,
                "raw_scope": scope_text,
                "scope_source": scope_source,
                "scope_parse_status": "unresolved" if unknown else "parsed",
                "scope_parse_unknown": "、".join(unknown),
                "region_standard": region,
                "target_region_count": str(len([r for r in regions if r])),
                "purchaser": str(row.get(purchaser_col, "")).strip(),
                "purchaser_raw": str(row.get(purchaser_col, "")).strip(),
                "procurement_type_raw": procurement_type,
                "procurement_type_standard": procurement_type if procurement_type in (JC, DC) else "",
                "meeting_type": meeting_type,
                "approval_date": approval_date,
                "approval_month": _approval_month(approval_date),
                "source_file": SKU_TABLE_FILENAME,
                "source_excel_row_number": str(source_row),
                "_approval_sort": parsed_date,
            })

    if not detail_rows:
        return pd.DataFrame()

    detail = pd.DataFrame(detail_rows)
    detail["_approval_sort_is_na"] = detail["_approval_sort"].map(lambda x: pd.isna(x))
    detail = detail.sort_values(["analysis_sku_id", "region_standard", "_approval_sort_is_na", "_approval_sort", "source_excel_row_number"])
    detail = detail.drop_duplicates(subset=["analysis_sku_id", "region_standard"], keep="first")
    detail = detail.drop(columns=["_approval_sort", "_approval_sort_is_na"], errors="ignore")
    return detail.reset_index(drop=True)


def _compute_preview_metrics(combined_df: pd.DataFrame | None, weekly_df: pd.DataFrame | None,
                              sell_through_df: pd.DataFrame | None,
                              sales_dfs: dict[int, pd.DataFrame]) -> tuple[dict[str, Any], pd.DataFrame]:
    """从源文件数据计算预览指标，复用与正式看板相同的业务规则。"""
    metrics: dict[str, Any] = {}

    detail = _build_sku_table_detail(combined_df)
    if detail is None or len(detail) == 0:
        return _empty_metrics()

    # SKU统计
    sku_count = int(detail["analysis_sku_id"].nunique())
    metrics["sku_count"] = sku_count
    metrics["unbuilt_sku_count"] = int(detail[detail["is_unbuilt_sku"].eq("true")]["analysis_sku_id"].nunique())
    metrics["sku_region_count"] = len(detail)

    jc_count = int(detail[detail["procurement_type_standard"] == JC]["analysis_sku_id"].nunique())
    dc_count = int(detail[detail["procurement_type_standard"] == DC]["analysis_sku_id"].nunique())
    metrics["central_procurement_sku_count"] = jc_count
    metrics["local_procurement_sku_count"] = dc_count
    metrics["new_product_meeting_sku_count"] = int(detail[detail["meeting_type"].eq(MT_NEW)]["analysis_sku_id"].nunique())
    metrics["sport_product_meeting_sku_count"] = int(detail[detail["meeting_type"].eq(MT_SPORT)]["analysis_sku_id"].nunique())
    metrics["both_meeting_sku_count"] = int(detail[detail["meeting_type"].eq(MT_BOTH)]["analysis_sku_id"].nunique())

    # 匹配周五库存数据
    if weekly_df is not None and len(weekly_df) > 0:
        detail = _merge_weekly_data(detail, weekly_df)
    else:
        detail["enabled_store_count"] = ""
        detail["in_stock_store_count"] = ""
        detail["store_in_stock_rate"] = ""
        detail["inventory_data_status"] = DATA_NA

    # 门店动销指标完全由新品动销率文件计算；周五表只提供启用、库存和现货字段。
    detail = _merge_sell_through_data(detail, sell_through_df)

    # 固化正式更新前诊断。动销率的分子和分母均来自新品动销率文件，
    # 禁止以周五有库存门店数封顶或重算。
    enabled_diag = detail.get("enabled_store_count", pd.Series("", index=detail.index)).map(_num)
    instock_diag = detail.get("in_stock_store_count", pd.Series("", index=detail.index)).map(_num)
    denominator_diag = detail.get("effective_calculation_store_90d_count", pd.Series("0", index=detail.index)).map(_num).fillna(0)
    effective_sell_diag = detail.get("sell_through_store_90d_with_yipan_count", pd.Series("0", index=detail.index)).map(_num).fillna(0)
    real_diag = detail.get("is_unbuilt_sku", pd.Series("false", index=detail.index)).astype(str).str.lower().ne("true")
    stock_over_mask = real_diag & enabled_diag.gt(0) & instock_diag.gt(enabled_diag)
    sell_rate_after_source = effective_sell_diag / denominator_diag.replace(0, math.nan)
    diag_columns = ["sku_code_norm", "region_standard", "product_name", "effective_calculation_store_90d_count",
                    "sell_through_store_90d_with_yipan_count"]
    metrics["rate_diagnostics"] = {
        "stock_rate_over_100_sku_region_count": int(stock_over_mask.sum()),
        "stock_rate_over_100_regions": sorted(detail.loc[stock_over_mask, "region_standard"].astype(str).unique().tolist()),
        "sell_through_source_denominator_zero_sku_region_count": int((real_diag & denominator_diag.eq(0)).sum()),
        "sell_through_rate_over_100_count": int((real_diag & sell_rate_after_source.gt(1)).sum()),
        "sell_through_source_samples": detail.loc[real_diag & denominator_diag.gt(0), diag_columns].head(20).to_dict(orient="records"),
    }

    # 计算现货率相关指标
    enabled_col = "enabled_store_count"
    instock_col = "in_stock_store_count"
    if enabled_col in detail.columns and instock_col in detail.columns:
        enabled_nums = detail[enabled_col].map(_num)
        instock_nums = detail[instock_col].map(_num)

        valid_mask = enabled_nums.map(lambda x: not math.isnan(x)) & enabled_nums.gt(0)
        detail["stock_rate_valid_flag"] = valid_mask.map({True: "true", False: "false"})

        # A zero/missing denominator is not a 0% or 100% rate. Keep it blank.
        raw_rates = (instock_nums / enabled_nums).where(valid_mask)
        # Preserve numerator/denominator and raw diagnostic evidence; only the
        # user-facing rate is bounded to 100%.
        rates = raw_rates.map(cap_stock_rate)
        detail["store_in_stock_rate"] = rates.map(lambda x: str(x) if not math.isnan(x) else "")
        detail["stock_rate_numerator"] = instock_nums.map(lambda x: str(int(x)) if not math.isnan(x) else "0")
        detail["stock_rate_denominator"] = enabled_nums.map(lambda x: str(int(x)) if not math.isnan(x) else "0")

        real_mask = detail.get("is_unbuilt_sku", pd.Series(["false"] * len(detail), index=detail.index)).ne("true")
        real_valid_mask = valid_mask & real_mask
        valid_detail = detail[real_valid_mask]
        den = _sum(valid_detail["stock_rate_denominator"].astype(str))
        num = _sum(valid_detail["stock_rate_numerator"].astype(str))
        metrics["weighted_stock_rate"] = cap_stock_rate(_rate(num, den))

        rate_values = detail["store_in_stock_rate"].map(_num)
        detail["stock_rate_bucket"] = ""
        detail.loc[real_valid_mask & rate_values.eq(0), "stock_rate_bucket"] = RATE_ZERO
        detail.loc[real_valid_mask & rate_values.gt(0) & rate_values.lt(0.5), "stock_rate_bucket"] = POS_LOW

        # SKU级现货率汇总
        sku_stock = detail[real_mask].groupby("sku_code_norm").agg({
            "stock_rate_bucket": lambda x: RATE_ZERO if RATE_ZERO in x.unique() else (POS_LOW if POS_LOW in x.unique() else ""),
        }).reset_index()
        metrics["zero_stock_rate_sku_count"] = int(sku_stock["stock_rate_bucket"].eq(RATE_ZERO).sum())
        metrics["positive_low_stock_rate_sku_count"] = int(sku_stock["stock_rate_bucket"].eq(POS_LOW).sum())
        metrics["low_stock_rate_total_sku_count"] = metrics["zero_stock_rate_sku_count"] + metrics["positive_low_stock_rate_sku_count"]
        metrics["valid_stock_rate_sku_count"] = int(detail[real_valid_mask]["sku_code_norm"].nunique())

        # 库存覆盖率
        inv_matched = int(detail[real_mask].get("inventory_data_status", pd.Series(dtype=str)).ne(DATA_NA).sum())
        inv_total = int(real_mask.sum())
        metrics["inventory_coverage_rate"] = _rate(inv_matched, inv_total)

        # 提报新品成功率
        metrics.update(_compute_submission_success(detail))
    else:
        metrics["weighted_stock_rate"] = None
        metrics["zero_stock_rate_sku_count"] = 0
        metrics["positive_low_stock_rate_sku_count"] = 0
        metrics["low_stock_rate_total_sku_count"] = 0
        metrics["valid_stock_rate_sku_count"] = 0
        metrics["inventory_coverage_rate"] = None
        metrics.update(_compute_submission_success(detail))

    # 月度销售数据
    sales_metrics = _compute_sales_metrics(sales_dfs, detail)
    metrics.update(sales_metrics)

    # 周五完全未匹配SKU数
    if "inventory_data_status" in detail.columns:
        unmatched = detail[detail["inventory_data_status"].eq(DATA_NA)]
        if "is_unbuilt_sku" in unmatched.columns:
            unmatched = unmatched[unmatched["is_unbuilt_sku"].ne("true")]
        metrics["weekly_unmatched_sku_count"] = int(unmatched["sku_code_norm"].nunique())
    else:
        metrics["weekly_unmatched_sku_count"] = sku_count

    real_match = detail.get("is_unbuilt_sku", pd.Series("false", index=detail.index)).astype(str).str.lower().ne("true")
    weekly_matched = detail.get("inventory_data_status", pd.Series(DATA_NA, index=detail.index)).eq("已匹配周五数据")
    sell_matched = detail.get("sell_through_with_yipan_match_status", pd.Series(DATA_NA, index=detail.index)).eq("已匹配新品动销率数据")
    metrics["matching_diagnostics"] = {
        "real_sku_region_count": int(real_match.sum()),
        "weekly_matched_sku_region_count": int((real_match & weekly_matched).sum()),
        "weekly_unmatched_sku_region_count": int((real_match & ~weekly_matched).sum()),
        "sell_through_matched_sku_region_count": int((real_match & sell_matched).sum()),
        "sell_through_unmatched_sku_region_count": int((real_match & ~sell_matched).sum()),
        "unmatched_reason_counts": {
            "周五数据未匹配": int((real_match & ~weekly_matched).sum()),
            "新品动销率数据未匹配": int((real_match & ~sell_matched).sum()),
        },
    }

    # 铺货范围未识别SKU数
    if "target_region_count" in detail.columns:
        no_scope = detail[detail["target_region_count"].eq("0")]
        metrics["unresolved_scope_sku_count"] = int(no_scope["analysis_sku_id"].nunique())
    else:
        metrics["unresolved_scope_sku_count"] = 0

    # 含一盘货近90天门店动销率：真实SKU任一城市有库存且新动销文件可计算，即计入唯一SKU。
    if "sell_through_rate_with_yipan_valid_flag" in detail.columns:
        valid_sell_mask = detail["sell_through_rate_with_yipan_valid_flag"].astype(str).str.lower().isin(["true", "1", "yes"])
        if "is_unbuilt_sku" in detail.columns:
            valid_sell_mask = valid_sell_mask & detail["is_unbuilt_sku"].ne("true")
        metrics["valid_sell_through_rate_sku_count"] = int(detail[valid_sell_mask]["sku_code_norm"].nunique())
        sell_rate_values = detail["store_sell_through_rate_90d_with_yipan"].map(_num) if "store_sell_through_rate_90d_with_yipan" in detail.columns else pd.Series(math.nan, index=detail.index)
        detail["sell_through_rate_bucket"] = ""
        detail.loc[valid_sell_mask & sell_rate_values.eq(0), "sell_through_rate_bucket"] = STR_ZERO
        detail.loc[valid_sell_mask & sell_rate_values.gt(0) & sell_rate_values.lt(0.5), "sell_through_rate_bucket"] = STR_LOW
        sku_sell = detail[detail.get("is_unbuilt_sku", pd.Series(["false"] * len(detail), index=detail.index)).ne("true")].groupby("sku_code_norm").agg({
            "sell_through_rate_bucket": lambda x: STR_ZERO if STR_ZERO in x.unique() else (STR_LOW if STR_LOW in x.unique() else ""),
        }).reset_index()
        metrics["zero_sell_through_rate_sku_count"] = int(sku_sell["sell_through_rate_bucket"].eq(STR_ZERO).sum())
        metrics["positive_low_sell_through_rate_sku_count"] = int(sku_sell["sell_through_rate_bucket"].eq(STR_LOW).sum())
        metrics["low_sell_through_rate_total_sku_count"] = metrics["zero_sell_through_rate_sku_count"] + metrics["positive_low_sell_through_rate_sku_count"]
    else:
        metrics["valid_sell_through_rate_sku_count"] = 0
        metrics["zero_sell_through_rate_sku_count"] = 0
        metrics["positive_low_sell_through_rate_sku_count"] = 0
        metrics["low_sell_through_rate_total_sku_count"] = 0

    # 当前有库存但最近完整月销量为0
    metrics["has_stock_no_recent_sales_sku_count"] = 0  # 需要销售数据交叉
    metrics.update(_compute_problem_distribution(detail))

    return metrics, detail


def _empty_metrics() -> dict[str, Any]:
    """返回空指标字典。"""
    return {
        "sku_count": 0, "sku_region_count": 0, "unbuilt_sku_count": 0,
        "new_product_meeting_sku_count": 0, "sport_product_meeting_sku_count": 0, "both_meeting_sku_count": 0,
        "central_procurement_sku_count": 0, "local_procurement_sku_count": 0,
        "weighted_stock_rate": None, "gmv": 0, "gross_profit_amount": 0, "gross_margin_rate": None,
        "zero_stock_rate_sku_count": 0, "positive_low_stock_rate_sku_count": 0,
        "low_stock_rate_total_sku_count": 0, "valid_stock_rate_sku_count": 0,
        "inventory_coverage_rate": None,
        "valid_sell_through_rate_sku_count": 0, "zero_sell_through_rate_sku_count": 0,
        "positive_low_sell_through_rate_sku_count": 0, "low_sell_through_rate_total_sku_count": 0,
        "weekly_unmatched_sku_count": 0, "unresolved_scope_sku_count": 0,
        "has_stock_no_recent_sales_sku_count": 0,
        "unbuilt_issue_count": 0, "not_enabled_issue_count": 0,
        "no_stock_issue_count": 0, "no_sell_through_issue_count": 0,
        "jan_qty": 0, "feb_qty": 0, "mar_qty": 0, "apr_qty": 0, "may_qty": 0, "jun_until_17_qty": 0,
        "total_qty_including_yipan": 0, "total_qty_excluding_yipan": 0,
        "central_procurement_success_rate": None, "local_procurement_success_rate": None,
        "central_procurement_success_count": 0, "local_procurement_success_count": 0,
    }


def _compute_submission_success(detail: pd.DataFrame) -> dict[str, Any]:
    """计算集采/地采提报新品成功率。"""
    result = {}
    for ptype, ptype_name in [(JC, "central"), (DC, "local")]:
        part = detail[detail["procurement_type_standard"] == ptype]
        if "is_unbuilt_sku" in part.columns:
            part = part[part["is_unbuilt_sku"].ne("true")]
        total = int(part["sku_code_norm"].nunique())
        if total == 0:
            result[f"{ptype_name}_procurement_success_rate"] = None
            result[f"{ptype_name}_procurement_success_count"] = 0
            continue
        # 成功条件：周五已匹配 且 启用门店数>0
        matched_col = "inventory_data_status" if "inventory_data_status" in part.columns else None
        enabled_col = "enabled_store_count" if "enabled_store_count" in part.columns else None
        if matched_col and enabled_col:
            is_matched = part[matched_col].ne(DATA_NA) & part[matched_col].ne("")
            is_enabled = part[enabled_col].map(_num).fillna(0) > 0
            success_skus = part[is_matched & is_enabled]["sku_code_norm"].unique()
            success_count = len(success_skus)
        else:
            success_count = 0
        result[f"{ptype_name}_procurement_success_rate"] = _rate(success_count, total)
        result[f"{ptype_name}_procurement_success_count"] = success_count
    return result


def _compute_problem_distribution(detail: pd.DataFrame) -> dict[str, int]:
    if detail is None or len(detail) == 0:
        return {
            "unbuilt_issue_count": 0,
            "not_enabled_issue_count": 0,
            "no_stock_issue_count": 0,
            "no_sell_through_issue_count": 0,
        }
    is_unbuilt = detail.get("is_unbuilt_sku", pd.Series("", index=detail.index)).astype(str).str.lower().eq("true")
    real = ~is_unbuilt
    enabled = detail.get("enabled_store_count", pd.Series("", index=detail.index)).map(_num)
    instock = detail.get("in_stock_store_count", pd.Series("", index=detail.index)).map(_num)
    source_denominator = detail.get("effective_calculation_store_90d_count", pd.Series("", index=detail.index)).map(_num)
    sell_raw = detail.get("sell_through_store_90d_with_yipan_count", pd.Series("", index=detail.index))
    sell = sell_raw.map(_num).fillna(0)
    inv_status = detail.get("inventory_data_status", pd.Series("", index=detail.index)).astype(str).str.strip()
    unmatched = inv_status.eq("") | inv_status.eq(DATA_NA)
    enabled_missing = enabled.map(math.isnan)
    not_enabled = real & (unmatched | enabled_missing | enabled.eq(0))
    no_stock = real & ~not_enabled & enabled.gt(0) & instock.fillna(0).eq(0)
    # "无动销" is a source metric.  Friday inventory may still classify "无现货",
    # but must never decide whether the sell-through source has a denominator.
    no_sell_through = real & source_denominator.gt(0) & sell.eq(0)
    return {
        "unbuilt_issue_count": int(is_unbuilt.sum()),
        "not_enabled_issue_count": int(not_enabled.sum()),
        "no_stock_issue_count": int(no_stock.sum()),
        "no_sell_through_issue_count": int(no_sell_through.sum()),
    }


def _merge_weekly_data(detail: pd.DataFrame, weekly_df: pd.DataFrame) -> pd.DataFrame:
    """将周五库存数据合并到明细中。"""
    weekly_cols = weekly_df.columns.tolist()
    weekly_mapping = _field_mapping(weekly_cols)

    w_sku_col = weekly_mapping.get("sku_code")
    w_region_col = weekly_mapping.get("region")
    w_enabled_col = weekly_mapping.get("enabled_store_count")
    w_instock_col = weekly_mapping.get("in_stock_store_count")
    w_physical_col = weekly_mapping.get("physical_stock_qty")

    if not w_sku_col or not w_region_col:
        detail["enabled_store_count"] = ""
        detail["in_stock_store_count"] = ""
        detail["store_in_stock_rate"] = ""
        detail["inventory_data_status"] = DATA_NA
        return detail

    weekly_df = weekly_df.copy()
    weekly_df["_sku_norm"] = weekly_df[w_sku_col].astype(str).str.strip()
    weekly_df["_region_norm"] = weekly_df[w_region_col].astype(str).map(_standardize_weekly_region)

    weekly_lookup: dict[tuple, dict] = {}
    for _, wrow in weekly_df.iterrows():
        key = (wrow["_sku_norm"], wrow["_region_norm"])
        if key not in weekly_lookup:
            # 周五文件仅使用F/G口径字段；文件内NULL按0处理，未匹配仍保留为空。
            enabled_val = str(wrow.get(w_enabled_col, "")).strip() if w_enabled_col else ""
            instock_val = str(wrow.get(w_instock_col, "")).strip() if w_instock_col else ""
            physical_val = str(wrow.get(w_physical_col, "")).strip() if w_physical_col else ""
            enabled_val = "0" if str(enabled_val).strip().lower() in ("", "null", "nan", "none") else enabled_val
            instock_val = "0" if str(instock_val).strip().lower() in ("", "null", "nan", "none") else instock_val
            weekly_lookup[key] = {
                "enabled_store_count": enabled_val,
                "in_stock_store_count": instock_val,
                "store_inventory_qty": physical_val,
                "inventory_data_status": "已匹配周五数据",
            }

    enabled_list, instock_list, inventory_list, inv_status_list = [], [], [], []
    for _, row in detail.iterrows():
        sku = str(row.get("sku_code_norm", "")).strip()
        region = str(row.get("region_standard", "")).strip()
        key = (sku, region)
        if key in weekly_lookup:
            wdata = weekly_lookup[key]
            enabled_list.append(wdata["enabled_store_count"])
            instock_list.append(wdata["in_stock_store_count"])
            inventory_list.append(wdata["store_inventory_qty"])
            inv_status_list.append(wdata["inventory_data_status"])
        else:
            enabled_list.append("")
            instock_list.append("")
            inventory_list.append("")
            inv_status_list.append(DATA_NA)

    detail["enabled_store_count"] = enabled_list
    detail["in_stock_store_count"] = instock_list
    detail["store_inventory_qty"] = inventory_list
    detail["inventory_data_status"] = inv_status_list
    return detail


def _standardize_sell_through_region(city_value: Any, department_value: Any) -> str:
    """新品动销率：B列含长丰优先，否则按A列战区映射正式11城。"""
    if "长丰" in str(department_value or ""):
        return "长丰"
    return _standard_region(str(city_value or ""))


def _merge_sell_through_data(detail: pd.DataFrame, sell_through_df: pd.DataFrame | None) -> pd.DataFrame:
    """Merge store sell-through metrics using only ``新品动销率.csv``.

    Source contract: A city, B department, C unique store, D SKU, G stock-days,
    H available stock quantity, I sales quantity including Yipan, J sales quantity
    excluding Yipan.  Weekly inventory must never be used by this function.
    """
    metric_columns = [
        "effective_calculation_store_90d_count",
        "sell_through_store_90d_with_yipan_count",
        "sell_through_store_90d_excluding_yipan_count",
        "store_sell_through_rate_90d_with_yipan",
        "store_sell_through_rate_90d_excluding_yipan",
    ]
    if sell_through_df is None or len(sell_through_df) == 0 or len(sell_through_df.columns) < 10:
        for column in metric_columns[:3]:
            detail[column] = "0"
        for column in metric_columns[3:]:
            detail[column] = ""
        detail["sell_through_rate_with_yipan_valid_flag"] = "false"
        detail["sell_through_with_yipan_match_status"] = DATA_NA
        return detail

    src = sell_through_df.iloc[:, [0, 1, 2, 3, 6, 7, 8, 9]].copy()
    src.columns = ["_city", "_department", "_store", "_sku", "_days", "_available_stock", "_qty_with_yipan", "_qty_excluding_yipan"]
    src["_sku_norm"] = src["_sku"].astype(str).str.strip()
    src["_store_norm"] = src["_store"].astype(str).str.strip()
    src.loc[src["_sku_norm"].str.lower().isin(["", "nan", "none", "null"]), "_sku_norm"] = ""
    src.loc[src["_store_norm"].str.lower().isin(["", "nan", "none", "null"]), "_store_norm"] = ""
    src["_region_norm"] = src.apply(lambda row: _standardize_sell_through_region(row["_city"], row["_department"]), axis=1)
    for column in ["_days", "_available_stock", "_qty_with_yipan", "_qty_excluding_yipan"]:
        src[column] = src[column].map(_num)
    src = src[(src["_sku_norm"].ne("")) & (src["_store_norm"].ne("")) & (src["_region_norm"].ne(""))].copy()

    unique_key = ["_region_norm", "_store_norm", "_sku_norm"]
    conflict = src.groupby(unique_key, dropna=False)[["_days", "_available_stock", "_qty_with_yipan", "_qty_excluding_yipan"]].nunique(dropna=False).gt(1).any(axis=1)
    if conflict.any():
        samples = conflict[conflict].index.tolist()[:10]
        raise ValueError(f"新品动销率.csv存在城市×门店×SKU冲突记录，已阻断更新: {samples}")
    src = src.drop_duplicates(unique_key, keep="first")

    src["_valid"] = src["_days"].ge(60) & src["_available_stock"].gt(0)
    grouped = src.groupby(["_sku_norm", "_region_norm"], sort=False).agg(
        effective_calculation_store_90d_count=("_store_norm", lambda s: int(src.loc[s.index, "_valid"].sum())),
        sell_through_store_90d_with_yipan_count=("_store_norm", lambda s: int((src.loc[s.index, "_valid"] & src.loc[s.index, "_qty_with_yipan"].gt(0)).sum())),
        sell_through_store_90d_excluding_yipan_count=("_store_norm", lambda s: int((src.loc[s.index, "_valid"] & src.loc[s.index, "_qty_excluding_yipan"].gt(0)).sum())),
    )
    lookup = grouped.to_dict(orient="index")

    denominators, with_counts, excluding_counts, with_rates, excluding_rates, flags, statuses = [], [], [], [], [], [], []
    for _, row in detail.iterrows():
        key = (str(row.get("sku_code_norm", "")).strip(), str(row.get("region_standard", "")).strip())
        values = lookup.get(key)
        denominator = int(values["effective_calculation_store_90d_count"]) if values else 0
        with_count = int(values["sell_through_store_90d_with_yipan_count"]) if values else 0
        excluding_count = int(values["sell_through_store_90d_excluding_yipan_count"]) if values else 0
        valid = denominator > 0
        denominators.append(str(denominator))
        with_counts.append(str(with_count))
        excluding_counts.append(str(excluding_count))
        with_rates.append(str(with_count / denominator) if valid else "")
        excluding_rates.append(str(excluding_count / denominator) if valid else "")
        flags.append("true" if valid else "false")
        statuses.append("已匹配新品动销率数据" if values is not None else DATA_NA)
    detail["effective_calculation_store_90d_count"] = denominators
    detail["sell_through_store_90d_with_yipan_count"] = with_counts
    detail["sell_through_store_90d_excluding_yipan_count"] = excluding_counts
    detail["store_sell_through_rate_90d_with_yipan"] = with_rates
    detail["store_sell_through_rate_90d_excluding_yipan"] = excluding_rates
    detail["sell_through_rate_with_yipan_valid_flag"] = flags
    detail["sell_through_with_yipan_match_status"] = statuses
    return detail


def _compute_sales_metrics(sales_dfs: dict[int, pd.DataFrame], detail: pd.DataFrame | None = None) -> dict[str, Any]:
    """计算月度销售相关指标，仅纳入预览SKU×区域范围内的销售记录。"""
    metrics: dict[str, Any] = {
        "gmv": 0, "gross_profit_amount": 0, "gross_margin_rate": None,
        "jan_qty": 0, "feb_qty": 0, "mar_qty": 0, "apr_qty": 0, "may_qty": 0, "jun_until_17_qty": 0,
        "total_qty_including_yipan": 0,
        "total_qty_excluding_yipan": 0,
    }

    allowed_skus: set[str] = set()
    allowed_pairs: set[tuple[str, str]] = set()
    if detail is not None and len(detail) > 0 and {"sku_code_norm", "region_standard"}.issubset(detail.columns):
        real_detail = detail
        if "is_unbuilt_sku" in real_detail.columns:
            real_detail = real_detail[real_detail["is_unbuilt_sku"].ne("true")]
        allowed_skus = set(real_detail["sku_code_norm"].astype(str).str.strip())
        allowed_pairs = set(zip(
            real_detail["sku_code_norm"].astype(str).str.strip(),
            real_detail["region_standard"].astype(str).str.strip(),
        ))

    audit = {
        "raw_sales_rows": 0,
        "sku_filtered_sales_rows": 0,
        "sku_region_filtered_sales_rows": 0,
        "gmv_unique_sku_count": 0,
        "gmv_sku_region_count": 0,
        "sales_skus_not_in_base_count": 0,
        "all_sales_unique_sku_count": 0,
        "top20_sku_region": [],
    }
    all_sales_skus: set[str] = set()
    filtered_skus: set[str] = set()
    filtered_pairs: set[tuple[str, str]] = set()
    top_rows: list[dict[str, Any]] = []

    for month, df in sales_dfs.items():
        if df is None or len(df) == 0:
            continue
        cols = df.columns.tolist()
        mapping = _field_mapping(cols)

        sku_col = mapping.get("sku_code")
        region_col = mapping.get("third_dept") or mapping.get("region")
        if not sku_col or not region_col or not allowed_pairs:
            continue

        work = df.copy()
        work["_sku_norm"] = work[sku_col].astype(str).str.strip()
        work["_region_norm"] = work[region_col].astype(str).map(_standard_region)
        audit["raw_sales_rows"] += int(len(work))
        all_sales_skus.update(x for x in work["_sku_norm"].unique() if x)

        sku_mask = work["_sku_norm"].isin(allowed_skus)
        audit["sku_filtered_sales_rows"] += int(sku_mask.sum())
        pair_mask = [
            (sku, region) in allowed_pairs
            for sku, region in zip(work["_sku_norm"], work["_region_norm"])
        ]
        filtered = work[pair_mask].copy()
        audit["sku_region_filtered_sales_rows"] += int(len(filtered))
        filtered_skus.update(x for x in filtered["_sku_norm"].unique() if x)
        filtered_pairs.update(
            (str(row["_sku_norm"]).strip(), str(row["_region_norm"]).strip())
            for _, row in filtered.iterrows()
        )

        qty_col = mapping.get("qty_without_yph")
        qty_with_col = mapping.get("qty_with_yph")
        if qty_with_col:
            qty_with_sum = filtered[qty_with_col].map(_num).sum()
            if not math.isnan(qty_with_sum):
                metrics["total_qty_including_yipan"] = metrics.get("total_qty_including_yipan", 0) + float(qty_with_sum)
        if qty_col:
            qty_sum = filtered[qty_col].map(_num).sum()
            month_key = {1: "jan_qty", 2: "feb_qty", 3: "mar_qty", 4: "apr_qty", 5: "may_qty", 6: "jun_until_17_qty"}.get(month)
            if month_key:
                try:
                    metrics[month_key] = float(qty_sum) if not math.isnan(qty_sum) else 0
                except (ValueError, TypeError):
                    pass

        amount_col = mapping.get("sales_amount")
        profit_col = mapping.get("gross_profit")
        if amount_col:
            gmv_sum = filtered[amount_col].map(_num).sum()
            if not math.isnan(gmv_sum):
                metrics["gmv"] = metrics.get("gmv", 0) + float(gmv_sum)
        if profit_col:
            profit_sum = filtered[profit_col].map(_num).sum()
            if not math.isnan(profit_sum):
                metrics["gross_profit_amount"] = metrics.get("gross_profit_amount", 0) + float(profit_sum)

        product_col = mapping.get("product_name")
        if amount_col:
            for _, row in filtered.iterrows():
                top_rows.append({
                    "sku_code": str(row.get("_sku_norm", "")).strip(),
                    "region_standard": str(row.get("_region_norm", "")).strip(),
                    "product_name": str(row.get(product_col, "")).strip() if product_col else "",
                    "gmv": _num(row.get(amount_col, "")),
                    "gross_profit_amount": _num(row.get(profit_col, "")) if profit_col else 0,
                })

    metrics["total_qty_excluding_yipan"] = sum(
        metrics.get(k, 0) for k in ["jan_qty", "feb_qty", "mar_qty", "apr_qty", "may_qty", "jun_until_17_qty"]
    )
    metrics["gross_margin_rate"] = _rate(metrics.get("gross_profit_amount", 0), metrics.get("gmv", 0))
    audit["gmv_unique_sku_count"] = len(filtered_skus)
    audit["gmv_sku_region_count"] = len(filtered_pairs)
    audit["all_sales_unique_sku_count"] = len(all_sales_skus)
    audit["sales_skus_not_in_base_count"] = len(all_sales_skus - allowed_skus)
    if top_rows:
        top_df = pd.DataFrame(top_rows)
        grouped = top_df.groupby(["sku_code", "region_standard", "product_name"], dropna=False).agg({
            "gmv": "sum",
            "gross_profit_amount": "sum",
        }).reset_index().sort_values("gmv", ascending=False).head(20)
        audit["top20_sku_region"] = [
            {
                "sku_code": str(row["sku_code"]),
                "region_standard": str(row["region_standard"]),
                "product_name": str(row["product_name"]),
                "gmv": float(row["gmv"]),
                "gross_profit_amount": float(row["gross_profit_amount"]),
            }
            for _, row in grouped.iterrows()
        ]
    metrics["sales_filter_audit"] = audit
    return metrics


def _get_formal_metrics() -> dict[str, Any]:
    """获取当前正式看板指标，用于对比。"""
    try:
        from app.services.data_service import dashboard_data
    except ModuleNotFoundError:
        from backend.app.services.data_service import dashboard_data

    formal = dashboard_data.formal_update_status()
    fm = formal.get("formal_metrics", {})

    # 补充从summary_cards获取的指标
    try:
        cards = dashboard_data.summary_cards({})
        fm["valid_stock_rate_sku_count"] = cards.get("valid_stock_rate_sku_count", 0)
        fm["valid_sell_through_rate_sku_count"] = cards.get("valid_sell_through_rate_sku_count", 0)
        fm["zero_sell_through_rate_sku_count"] = cards.get("zero_sell_through_rate_sku_count", 0)
        fm["positive_low_sell_through_rate_sku_count"] = cards.get("positive_low_sell_through_rate_sku_count", 0)
        fm["low_sell_through_rate_total_sku_count"] = cards.get("low_sell_through_rate_total_sku_count", 0)
        fm["has_stock_no_recent_sales_sku_count"] = cards.get("has_stock_no_recent_sales_sku_count", 0)
        fm["gz_sz_inventory_pending_sku_count"] = cards.get("gz_sz_inventory_pending_sku_count", 0)
        fm["inventory_coverage_rate"] = cards.get("inventory_coverage_rate")

        jc_success = cards.get("central_procurement_success", {})
        dc_success = cards.get("local_procurement_success", {})
        fm["central_procurement_success_rate"] = jc_success.get("rate")
        fm["central_procurement_success_count"] = jc_success.get("success_sku_count", 0)
        fm["local_procurement_success_rate"] = dc_success.get("rate")
        fm["local_procurement_success_count"] = dc_success.get("success_sku_count", 0)
    except Exception:
        pass

    return fm


def _compute_diff(formal: dict[str, Any], preview: dict[str, Any]) -> list[dict[str, Any]]:
    """计算新旧指标差异列表。"""
    diff_items = []
    compare_fields = [
        ("sku_count", "唯一SKU数", "num"),
        ("unbuilt_sku_count", "未建码SKU数", "num"),
        ("sku_region_count", "SKU×区域数", "num"),
        ("new_product_meeting_sku_count", "新品会SKU数", "num"),
        ("sport_product_meeting_sku_count", "运动式补品SKU数", "num"),
        ("both_meeting_sku_count", "新品会与运动式补品SKU数", "num"),
        ("central_procurement_sku_count", "集采SKU数", "num"),
        ("local_procurement_sku_count", "地采SKU数", "num"),
        ("valid_stock_rate_sku_count", "有效计算现货率SKU数", "num"),
        ("valid_sell_through_rate_sku_count", "有效计算近90天动销率SKU数", "num"),
        ("weighted_stock_rate", "加权现货率", "rate"),
        ("zero_stock_rate_sku_count", "现货率为0的SKU数", "num"),
        ("positive_low_stock_rate_sku_count", "0<现货率<50%的SKU数", "num"),
        ("low_stock_rate_total_sku_count", "现货率低于50%总数", "num"),
        ("zero_sell_through_rate_sku_count", "动销率为0的SKU数", "num"),
        ("positive_low_sell_through_rate_sku_count", "0<动销率<50%的SKU数", "num"),
        ("low_sell_through_rate_total_sku_count", "动销率低于50%总数", "num"),
        ("central_procurement_success_rate", "集采提报新品成功率", "rate"),
        ("local_procurement_success_rate", "地采提报新品成功率", "rate"),
        ("central_procurement_success_count", "集采提报新品成功数", "num"),
        ("local_procurement_success_count", "地采提报新品成功数", "num"),
        ("inventory_coverage_rate", "库存覆盖率", "rate"),
        ("gmv", "GMV", "money"),
        ("gross_profit_amount", "毛利额", "money"),
        ("gross_margin_rate", "毛利率", "rate"),
        ("total_qty_excluding_yipan", "总销量(剔除一盘货)", "num"),
        ("jan_qty", "1月销量", "num"),
        ("feb_qty", "2月销量", "num"),
        ("mar_qty", "3月销量", "num"),
        ("apr_qty", "4月销量", "num"),
        ("may_qty", "5月销量", "num"),
        ("jun_until_17_qty", "6月截至销量", "num"),
        ("has_stock_no_recent_sales_sku_count", "有库存无销售SKU数", "num"),
        ("gz_sz_inventory_pending_sku_count", "广深库存待补充SKU数", "num"),
        ("weekly_unmatched_sku_count", "周五完全未匹配SKU数", "num"),
        ("unresolved_scope_sku_count", "铺货范围未识别SKU数", "num"),
    ]

    for field_key, field_name, field_type in compare_fields:
        old_val = formal.get(field_key)
        new_val = preview.get(field_key)
        old_display = _format_metric(old_val, field_type)
        new_display = _format_metric(new_val, field_type)

        abs_change, pct_change, status = None, None, "same"
        if old_val is not None and new_val is not None:
            try:
                old_num = float(old_val)
                new_num = float(new_val)
                abs_change = new_num - old_num
                pct_change = abs_change / abs(old_num) if old_num != 0 else None
                status = "up" if abs_change > 0.001 else ("down" if abs_change < -0.001 else "same")
            except (ValueError, TypeError, ZeroDivisionError):
                pass
        elif old_val is None and new_val is not None:
            status = "new"
        elif old_val is not None and new_val is None:
            status = "removed"

        diff_items.append({
            "field_key": field_key,
            "field_name": field_name,
            "field_type": field_type,
            "old_value": old_val,
            "new_value": new_val,
            "old_display": old_display,
            "new_display": new_display,
            "absolute_change": abs_change,
            "percent_change": pct_change,
            "status": status,
        })

    return diff_items


def _format_metric(value: Any, field_type: str) -> str:
    """格式化指标值用于显示。"""
    if value is None:
        return "-"
    try:
        num = float(value)
        if math.isnan(num):
            return "-"
        if field_type == "rate":
            return f"{num * 100:.2f}%"
        elif field_type == "money":
            return f"{num:,.2f}"
        else:
            return f"{int(num):,}" if num == int(num) else f"{num:,.2f}"
    except (ValueError, TypeError):
        return str(value)


def _compute_detail_diff(combined_df: pd.DataFrame | None, weekly_df: pd.DataFrame | None) -> dict[str, Any]:
    """计算明细差异：新增/减少SKU、采购类型变化、采购负责人变化等。"""
    detail_diff: dict[str, Any] = {
        "new_skus": [],
        "removed_skus": [],
        "new_sku_count": 0,
        "removed_sku_count": 0,
        "new_unbuilt_rows": [],
        "new_unbuilt_row_count": 0,
        "procurement_type_changes": [],
        "meeting_type_changes": [],
        "purchaser_changes": [],
        "scope_changes": [],
        "sku_region_new": [],
        "sku_region_removed": [],
        "sku_region_new_count": 0,
        "sku_region_removed_count": 0,
        "weekly_match_changes": [],
        "enabled_store_changes": [],
        "instock_store_changes": [],
    }

    if combined_df is None or len(combined_df) == 0:
        return detail_diff

    try:
        from app.services.data_service import dashboard_data
    except ModuleNotFoundError:
        from backend.app.services.data_service import dashboard_data

    preview_detail = combined_df.copy()

    # 获取正式SKU集合
    formal_skus = set()
    formal_summary = dashboard_data.summary
    if "sku_code" in formal_summary.columns:
        formal_skus = set(formal_summary["sku_code"].astype(str).str.strip().unique())

    # 获取预览SKU集合
    if "sku_code_norm" not in preview_detail.columns:
        return detail_diff
    real_preview = preview_detail
    if "is_unbuilt_sku" in real_preview.columns:
        real_preview = real_preview[real_preview["is_unbuilt_sku"].ne("true")]
    preview_skus = set(real_preview["sku_code_norm"].astype(str).str.strip().unique())
    preview_skus.discard("")

    # 新增/减少SKU
    new_skus = sorted(preview_skus - formal_skus)
    removed_skus = sorted(formal_skus - preview_skus)
    detail_diff["new_skus"] = new_skus[:200]
    detail_diff["removed_skus"] = removed_skus[:200]
    detail_diff["new_sku_count"] = len(new_skus)
    detail_diff["removed_sku_count"] = len(removed_skus)
    if "is_unbuilt_sku" in preview_detail.columns:
        unbuilt = preview_detail[preview_detail["is_unbuilt_sku"].eq("true")]
        detail_diff["new_unbuilt_row_count"] = int(unbuilt["analysis_sku_id"].nunique())
        detail_diff["new_unbuilt_rows"] = unbuilt[["analysis_sku_id", "product_name", "region_standard", "purchaser", "procurement_type_standard", "meeting_type"]].drop_duplicates().head(200).to_dict("records")

    # 采购类型变化
    if "procurement_type_standard" in preview_detail.columns and "procurement_type_standard" in formal_summary.columns:
        preview_types = {}
        for _, row in real_preview.iterrows():
            sku = str(row.get("sku_code_norm", "")).strip()
            ptype = str(row.get("procurement_type_standard", "")).strip()
            if sku and ptype:
                preview_types[sku] = ptype

        formal_types = {}
        for _, row in formal_summary.iterrows():
            sku = str(row.get("sku_code", "")).strip()
            ptype = str(row.get("procurement_type_standard", "")).strip()
            if sku and ptype:
                formal_types[sku] = ptype

        changes = []
        for sku in preview_skus & formal_skus:
            old_t = formal_types.get(sku, "")
            new_t = preview_types.get(sku, "")
            if old_t and new_t and old_t != new_t:
                changes.append({"sku_code": sku, "old_type": old_t, "new_type": new_t})
        detail_diff["procurement_type_changes"] = changes[:100]

    if "meeting_type" in preview_detail.columns and "meeting_type" in formal_summary.columns:
        preview_types = {}
        for _, row in real_preview.iterrows():
            sku = str(row.get("sku_code_norm", "")).strip()
            mt = str(row.get("meeting_type", "")).strip()
            if sku and mt:
                preview_types[sku] = mt
        formal_types = {}
        for _, row in formal_summary.iterrows():
            sku = str(row.get("sku_code", "")).strip()
            mt = str(row.get("meeting_type", "")).strip()
            if sku:
                formal_types[sku] = mt
        changes = []
        for sku in preview_skus & formal_skus:
            old_t = formal_types.get(sku, "")
            new_t = preview_types.get(sku, "")
            if old_t != new_t:
                changes.append({"sku_code": sku, "old_meeting_type": old_t, "new_meeting_type": new_t})
        detail_diff["meeting_type_changes"] = changes[:100]

    # 采购负责人变化
    if "purchaser" in preview_detail.columns and "purchaser" in formal_summary.columns:
        preview_purchasers = {}
        for _, row in real_preview.iterrows():
            sku = str(row.get("sku_code_norm", "")).strip()
            pur = str(row.get("purchaser", "")).strip()
            if sku:
                preview_purchasers[sku] = pur

        formal_purchasers = {}
        for _, row in formal_summary.iterrows():
            sku = str(row.get("sku_code", "")).strip()
            pur = str(row.get("purchaser", "")).strip()
            if sku:
                formal_purchasers[sku] = pur

        changes = []
        for sku in preview_skus & formal_skus:
            old_p = formal_purchasers.get(sku, "")
            new_p = preview_purchasers.get(sku, "")
            if old_p != new_p:
                changes.append({"sku_code": sku, "old_purchaser": old_p, "new_purchaser": new_p})
        detail_diff["purchaser_changes"] = changes[:100]

    try:
        formal_detail = dashboard_data.detail
    except Exception:
        formal_detail = pd.DataFrame()
    if not formal_detail.empty and "sku_code" in formal_detail.columns and "region_standard" in formal_detail.columns:
        formal_pairs = set(
            zip(formal_detail["sku_code"].astype(str).str.strip(), formal_detail["region_standard"].astype(str).str.strip())
        )
        preview_pairs = set(
            zip(real_preview["sku_code_norm"].astype(str).str.strip(), real_preview["region_standard"].astype(str).str.strip())
        )
        preview_pairs.discard(("", ""))
        new_pairs = sorted(preview_pairs - formal_pairs)
        removed_pairs = sorted(formal_pairs - preview_pairs)
        detail_diff["sku_region_new_count"] = len(new_pairs)
        detail_diff["sku_region_removed_count"] = len(removed_pairs)
        detail_diff["sku_region_new"] = [{"sku_code": s, "region": r} for s, r in new_pairs[:200]]
        detail_diff["sku_region_removed"] = [{"sku_code": s, "region": r} for s, r in removed_pairs[:200]]

        if "raw_scope" in preview_detail.columns:
            formal_scope_col = "raw_scope" if "raw_scope" in formal_detail.columns else ("business_confirmed_scope" if "business_confirmed_scope" in formal_detail.columns else "")
            if formal_scope_col:
                preview_scope = real_preview.groupby("sku_code_norm")["raw_scope"].apply(lambda x: "；".join(sorted(set(str(v) for v in x if str(v))))).to_dict()
                formal_scope = formal_detail.groupby("sku_code")[formal_scope_col].apply(lambda x: "；".join(sorted(set(str(v) for v in x if str(v))))).to_dict()
                changes = []
                for sku in preview_skus & formal_skus:
                    old_scope = formal_scope.get(sku, "")
                    new_scope = preview_scope.get(sku, "")
                    if old_scope != new_scope:
                        changes.append({"sku_code": sku, "old_scope": old_scope, "new_scope": new_scope})
                detail_diff["scope_changes"] = changes[:100]

    return detail_diff


# ─── 后台任务机制 ───

def _run_scan_task(batch_id: str):
    """后台运行扫描任务。"""
    try:
        _CANCEL_REQUESTS.discard(batch_id)
        _update_task_status(batch_id, "running", step="scanning")
        _log(f"TASK SCAN START batch={batch_id}")
        result = scan_source_files()
        has_blocking = result.get("has_blocking_errors", False)
        _update_task_status(
            batch_id,
            "success" if not has_blocking else "completed_with_errors",
            step="scan_completed",
            result_summary=f"files={result.get('file_count', 0)} blocking={len(result.get('errors', []))}",
        )
        _log(f"TASK SCAN DONE batch={batch_id} status={'success' if not has_blocking else 'completed_with_errors'}")
    except Exception as exc:
        tb = traceback.format_exc()
        _update_task_status(batch_id, "failed", step="scan_error", error=str(exc))
        _log_error(f"TASK SCAN ERROR batch={batch_id} error={exc}\n{tb}")
    finally:
        with _TASK_LOCK:
            _TASKS.pop(batch_id, None)


def _run_validate_task(batch_id: str):
    """后台运行校验任务。"""
    try:
        _CANCEL_REQUESTS.discard(batch_id)
        _update_task_status(batch_id, "running", step="validating")
        _log(f"TASK VALIDATE START batch={batch_id}")
        result = validate_source_files(batch_id)
        status = "success" if result.get("overall_status") != "blocking" else "completed_with_errors"
        _update_task_status(
            batch_id, status, step="validation_completed",
            result_summary=f"blocking={result.get('blocking_count', 0)} warning={result.get('warning_count', 0)}",
        )
        _log(f"TASK VALIDATE DONE batch={batch_id} status={status}")
    except Exception as exc:
        tb = traceback.format_exc()
        _update_task_status(batch_id, "failed", step="validation_error", error=str(exc))
        _log_error(f"TASK VALIDATE ERROR batch={batch_id} error={exc}\n{tb}")
    finally:
        with _TASK_LOCK:
            _TASKS.pop(batch_id, None)


def _run_preview_task(batch_id: str):
    """后台运行预览计算任务。"""
    try:
        _CANCEL_REQUESTS.discard(batch_id)
        _update_task_status(batch_id, "running", step="computing_preview")
        _log(f"TASK PREVIEW START batch={batch_id}")
        result = compute_preview(batch_id)
        _update_task_status(
            batch_id, "success", step="preview_completed",
            result_summary=f"diff_items={len(result.get('diff_items', []))}",
        )
        _log(f"TASK PREVIEW DONE batch={batch_id}")
    except Exception as exc:
        tb = traceback.format_exc()
        _update_task_status(batch_id, "failed", step="preview_error", error=str(exc))
        _log_error(f"TASK PREVIEW ERROR batch={batch_id} error={exc}\n{tb}")
    finally:
        with _TASK_LOCK:
            _TASKS.pop(batch_id, None)


def _update_task_status(batch_id: str, status: str, *, step: str = "", error: str = "", result_summary: str = ""):
    """更新任务状态到metadata.json。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        return
    meta = _read_json(batch / "metadata.json", {})
    meta["task_status"] = status
    meta["task_step"] = step
    meta["task_updated_at"] = datetime.now().isoformat(timespec="seconds")
    if error:
        meta["task_error"] = error
    if result_summary:
        meta["task_result_summary"] = result_summary
    _write_json(batch / "metadata.json", meta)


def start_scan() -> dict[str, Any]:
    """发起源文件扫描，返回batch_id。"""
    # 检查是否有正在运行的扫描任务
    with _TASK_LOCK:
        for bid, thread in _TASKS.items():
            if thread.is_alive():
                batch = _batch_dir(bid)
                meta = _read_json(batch / "metadata.json", {})
                if meta.get("task_step", "").startswith("scan"):
                    return {
                        "accepted": False,
                        "reason": "another_scan_running",
                        "running_batch_id": bid,
                        "message": "已有扫描任务正在运行，请等待完成后再发起",
                    }

    result = scan_source_files()
    batch_id = result["batch_id"]

    # 扫描是同步的（较快），不需要后台线程
    # 但记录任务状态
    _update_task_status(
        batch_id,
        "success" if not result.get("has_blocking_errors") else "completed_with_errors",
        step="scan_completed",
        result_summary=f"files={result.get('file_count', 0)}",
    )

    return {"accepted": True, "batch_id": batch_id, "task_id": batch_id, "scan_result": result}


def start_validate(batch_id: str) -> dict[str, Any]:
    """发起校验任务。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")

    meta = _read_json(batch / "metadata.json", {})
    if meta.get("task_status") == "running":
        return {"accepted": False, "reason": "task_running", "message": "该批次已有任务正在运行"}

    with _TASK_LOCK:
        # 检查冲突
        for bid, thread in _TASKS.items():
            if thread.is_alive() and bid == batch_id:
                return {"accepted": False, "reason": "already_running", "batch_id": batch_id}

        thread = threading.Thread(target=_run_validate_task, args=(batch_id,), daemon=True)
        _TASKS[batch_id] = thread
        thread.start()

    return {"accepted": True, "batch_id": batch_id, "task_id": batch_id, "task": "validate"}


def start_preview(batch_id: str) -> dict[str, Any]:
    """发起预览计算任务。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")

    meta = _read_json(batch / "metadata.json", {})
    if meta.get("task_status") == "running":
        return {"accepted": False, "reason": "task_running", "message": "该批次已有任务正在运行"}

    # 检查校验是否通过
    validation = _read_json(batch / "validation_report.json", None)
    if not validation:
        return {"accepted": False, "reason": "no_validation", "message": "请先执行校验"}
    if not _validation_allows_preview(validation):
        return {"accepted": False, "reason": "blocking_errors", "message": "存在阻断错误，无法计算预览"}

    with _TASK_LOCK:
        for bid, thread in _TASKS.items():
            if thread.is_alive() and bid == batch_id:
                return {"accepted": False, "reason": "already_running", "batch_id": batch_id}

        thread = threading.Thread(target=_run_preview_task, args=(batch_id,), daemon=True)
        _TASKS[batch_id] = thread
        thread.start()

    return {"accepted": True, "batch_id": batch_id, "task_id": batch_id, "task": "preview"}


def get_task_status(batch_id: str) -> dict[str, Any]:
    """查询任务状态。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")
    meta = _read_json(batch / "metadata.json", {})
    task_status = meta.get("task_status", "")
    # Map to frontend-expected fields
    if task_status == "running":
        status = "running"
    elif task_status in {"completed", "success", "completed_with_errors"}:
        status = "completed"
    elif task_status == "failed":
        status = "failed"
    else:
        status = task_status or "idle"
    # Determine task_type from what's been done
    task_type = ""
    task_step = meta.get("task_step", "")
    if task_step.startswith("formal_update"):
        task_type = "formal_update"
    elif task_step.startswith("rollback"):
        task_type = "rollback"
    elif task_step.startswith("preview") or task_step == "computing_preview":
        task_type = "preview"
    elif task_step.startswith("validation") or task_step == "validating":
        task_type = "validate"
    elif task_step.startswith("scan") or task_step == "scanning":
        task_type = "scan"
    elif meta.get("preview_status") == "running" or (task_status == "running" and meta.get("validation_status") == "completed"):
        task_type = "preview"
    elif meta.get("validation_status") == "running" or (task_status == "running" and meta.get("scan_status") == "completed"):
        task_type = "validate"
    elif meta.get("scan_status") == "running":
        task_type = "scan"
    return {
        "batch_id": batch_id,
        "task_id": batch_id,
        "status": status,
        "task_type": task_type,
        "task_step": meta.get("task_step", ""),
        "message": meta.get("task_error", "") or meta.get("task_result_summary", ""),
        "scan_status": meta.get("scan_status", ""),
        "validation_status": meta.get("validation_status", ""),
        "preview_status": meta.get("preview_status", ""),
        "overall_status": meta.get("status", ""),
    }


def get_scan_result(batch_id: str) -> dict[str, Any]:
    """获取扫描结果。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")
    return _read_json(batch / "scan_result.json", {})


def get_validation_report(batch_id: str) -> dict[str, Any]:
    """获取校验结果。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")
    report = _read_json(batch / "validation_report.json", None)
    if report is None:
        return {
            "batch_id": batch_id,
            "status": "not_run",
            "message": "该批次尚未执行数据校验",
        }
    return report


def get_preview_result(batch_id: str) -> dict[str, Any]:
    """获取预览结果。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")
    return _read_json(batch / "preview_result.json", {})


def get_diff_detail(batch_id: str) -> dict[str, Any]:
    """获取明细差异。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")
    validation = _read_json(batch / "validation_report.json", None)
    preview = _read_json(batch / "preview_result.json", None)
    if not preview:
        blocking = [item for item in (validation or {}).get("issues", []) if item.get("level") == "blocking"]
        file_errors = []
        for result in (validation or {}).get("file_results", []):
            if result.get("status") == "blocking" or result.get("missing_required_fields"):
                file_errors.append({
                    "file": result.get("name") or result.get("filename") or result.get("path", ""),
                    "missing_required_fields": result.get("missing_required_fields", []),
                    "issues": [i for i in result.get("issues", []) if i.get("level") == "blocking"],
                })
        return {
            "batch_id": batch_id,
            "comparison_available": False,
            "message": "校验失败，暂不能生成指标差异" if blocking else "尚未生成可比较的新旧指标",
            "validation_status": (validation or {}).get("overall_status", "not_run"),
            "validation_errors": blocking,
            "file_errors": file_errors,
        }
    return {
        "batch_id": batch_id,
        "comparison_available": True,
        **preview.get("diff_detail", {}),
    }


def get_update_center_status() -> dict[str, Any]:
    """获取更新中心状态（U2阶段）。"""
    try:
        from app.services.data_service import dashboard_data
    except ModuleNotFoundError:
        from backend.app.services.data_service import dashboard_data

    formal = dashboard_data.formal_update_status()
    formal["update_center_stage"] = "U4"
    formal["source_scan_enabled"] = True
    formal["validation_enabled"] = True
    formal["preview_enabled"] = True
    formal["formal_update_enabled"] = True
    formal["rollback_enabled"] = True
    formal["notice"] = "U4阶段：支持正式更新和回滚操作。"

    # 补充暂存批次信息
    formal["staging_batches"] = list_batches()

    # 补充快照信息
    formal["snapshots"] = list_snapshots()

    # 补充formal-current状态
    active_dir = _resolve_active_formal_dir()
    formal["formal_current_initialized"] = active_dir.exists() and any(active_dir.iterdir()) if active_dir.exists() else False
    formal["formal_pointer"] = _read_json(_pointer_path(), None)
    formal["active_formal_dir"] = _rel_to_root(active_dir)

    return formal


# ─── U4: 快照、正式更新、回滚 ───

FORMAL_CURRENT_DIR = ROOT / "data-output" / "formal-current"
FORMAL_VERSIONS_DIR = ROOT / "data-output" / "formal-versions"
FORMAL_POINTER_PATH = ROOT / "data-output" / "formal-current-pointer.json"
SNAPSHOTS_DIR = ROOT / "snapshots"

FORMAL_DATA_FILES = [
    "phase2_sku_region_metrics.csv",
    "phase2_sku_summary_metrics.csv",
    "phase2_region_stock_summary.csv",
    "phase2_purchaser_stock_summary.csv",
    "phase2_metrics.json",
]
OPTIONAL_FORMAL_DATA_FILES = ["inventory_detail.csv", "inventory_validation.json"]


def _rel_to_root(path: Path) -> str:
    try:
        return str(path.resolve().relative_to(ROOT.resolve())).replace("\\", "/")
    except ValueError:
        return str(path.resolve())


def _pointer_path() -> Path:
    """Keep pointer writes inside a patched/test ROOT as well as in production."""
    return ROOT / "data-output" / "formal-current-pointer.json"


def _formal_versions_dir() -> Path:
    """Keep immutable version writes inside a patched/test ROOT."""
    return ROOT / "data-output" / "formal-versions"


def _resolve_active_formal_dir() -> Path:
    pointer = _read_json(_pointer_path(), None)
    if pointer and pointer.get("active_dir"):
        active_text = str(pointer["active_dir"]).strip()
        active_dir = Path(active_text)
        if not active_dir.is_absolute():
            active_dir = ROOT / active_dir
        active_dir = active_dir.resolve()
        data_root = (ROOT / "data-output").resolve()
        if (active_dir == data_root or data_root in active_dir.parents) and _formal_dir_complete(active_dir):
            return active_dir
    return _ensure_formal_current()


def _formal_dir_complete(path: Path) -> bool:
    return path.exists() and all((path / fname).exists() for fname in FORMAL_DATA_FILES)


def _write_pointer(active_dir: Path, batch_id: str, snapshot_id: str = "", action: str = "update") -> dict[str, Any]:
    payload = {
        "active_dir": _rel_to_root(active_dir),
        "updated_at": datetime.now().isoformat(timespec="seconds"),
        "batch_id": batch_id,
        "snapshot_id": snapshot_id,
        "action": action,
    }
    pointer_path = _pointer_path()
    pointer_path.parent.mkdir(parents=True, exist_ok=True)
    tmp = pointer_path.with_suffix(".json.tmp")
    _write_json(tmp, payload)
    old_text = pointer_path.read_text(encoding="utf-8") if pointer_path.exists() else None
    try:
        tmp.replace(pointer_path)
    except PermissionError:
        try:
            pointer_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            written = _read_json(pointer_path, {})
            if written.get("active_dir") != payload["active_dir"]:
                raise ValueError("pointer写入后校验失败")
        except Exception:
            if old_text is not None:
                pointer_path.write_text(old_text, encoding="utf-8")
            elif pointer_path.exists():
                pointer_path.unlink()
            raise
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except Exception:
                pass
    return payload


def _validate_formal_version_dir(path: Path) -> dict[str, str]:
    if not path.exists():
        raise FileNotFoundError(f"正式版本目录不存在: {path}")
    hashes: dict[str, str] = {}
    for fname in FORMAL_DATA_FILES:
        fpath = path / fname
        if not fpath.exists():
            raise FileNotFoundError(f"正式数据文件缺失: {fname}")
        hashes[fname] = _sha256(fpath)
    return hashes


def _ensure_formal_current() -> Path:
    """确保formal-current目录存在，如不存在则从当前正式数据初始化。"""
    if FORMAL_CURRENT_DIR.exists() and any(FORMAL_CURRENT_DIR.iterdir()):
        return FORMAL_CURRENT_DIR

    FORMAL_CURRENT_DIR.mkdir(parents=True, exist_ok=True)

    # 确定当前正式数据来源
    source_dir = _get_formal_data_source_dir()
    copied = 0
    if source_dir:
        # 从candidate目录复制（文件名可能不同）
        candidate_files = {
            "candidate_sku_region_detail.csv": "phase2_sku_region_metrics.csv",
            "candidate_sku_summary.csv": "phase2_sku_summary_metrics.csv",
            "candidate_region_summary.csv": "phase2_region_stock_summary.csv",
            "candidate_purchaser_stock_summary.csv": "phase2_purchaser_stock_summary.csv",
            "candidate_metrics.json": "phase2_metrics.json",
        }
        for cand_name, formal_name in candidate_files.items():
            src = source_dir / cand_name
            if src.exists():
                shutil.copy2(src, FORMAL_CURRENT_DIR / formal_name)
                copied += 1
        # 也尝试直接复制同名文件
        for fname in FORMAL_DATA_FILES:
            src = source_dir / fname
            if src.exists() and not (FORMAL_CURRENT_DIR / fname).exists():
                shutil.copy2(src, FORMAL_CURRENT_DIR / fname)
                copied += 1

    # 从data-output复制缺失文件
    data_output = ROOT / "data-output"
    for fname in FORMAL_DATA_FILES:
        dst = FORMAL_CURRENT_DIR / fname
        if not dst.exists():
            src = data_output / fname
            if src.exists():
                shutil.copy2(src, dst)
                copied += 1

    # 写入manifest
    manifest = {
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "source": str(source_dir) if source_dir else "data-output",
        "update_history": [],
    }
    _write_json(FORMAL_CURRENT_DIR / "manifest.json", manifest)

    _log(f"FORMAL-CURRENT INITIALIZED files={copied} source={manifest['source']}")
    return FORMAL_CURRENT_DIR


def _get_formal_data_source_dir() -> Path | None:
    """获取当前正式数据的来源目录（candidate或data-output）。"""
    fv = _read_json(ROOT / "versions" / "formal-version.json", None)
    if fv and fv.get("source_candidate_id"):
        candidate_dir = ROOT / "versions" / fv["source_candidate_id"]
        if candidate_dir.exists():
            return candidate_dir
    return None


def create_snapshot(batch_id: str = "") -> dict[str, Any]:
    """创建当前正式数据的快照。

    快照目录：snapshots/update_<YYYYMMDD_HHMMSS>/
    包含：正式CSV和JSON、formal-version.json副本、核心指标、批次ID、文件哈希清单。
    快照创建或哈希校验失败时，抛出异常。
    """
    active_dir = _resolve_active_formal_dir()

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    snapshot_id = f"update_{timestamp}"
    snapshot_dir = SNAPSHOTS_DIR / snapshot_id
    suffix = 1
    while snapshot_dir.exists():
        snapshot_id = f"update_{timestamp}_{suffix}"
        snapshot_dir = SNAPSHOTS_DIR / snapshot_id
        suffix += 1
    snapshot_dir.mkdir(parents=True, exist_ok=True)

    # 复制当前正式数据文件
    file_hashes: dict[str, str] = {}
    for fname in FORMAL_DATA_FILES + OPTIONAL_FORMAL_DATA_FILES + ["manifest.json"]:
        src = active_dir / fname
        if src.exists():
            shutil.copy2(src, snapshot_dir / fname)
            file_hashes[fname] = _sha256(src)

    # 复制formal-version.json
    fv_path = ROOT / "versions" / "formal-version.json"
    if fv_path.exists():
        shutil.copy2(fv_path, snapshot_dir / "formal-version.json")
        file_hashes["formal-version.json"] = _sha256(fv_path)

    # 获取当前核心指标
    try:
        formal_metrics = _get_formal_metrics()
    except Exception:
        formal_metrics = {}

    # 写入快照元信息
    snapshot_meta = {
        "snapshot_id": snapshot_id,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "batch_id": batch_id,
        "source_active_dir": _rel_to_root(active_dir),
        "file_hashes": file_hashes,
        "file_count": len(file_hashes),
        "formal_metrics": formal_metrics,
    }
    _write_json(snapshot_dir / "snapshot_meta.json", snapshot_meta)

    # 验证快照完整性
    for fname, expected_hash in file_hashes.items():
        snap_file = snapshot_dir / fname
        if not snap_file.exists():
            # 清理不完整快照
            shutil.rmtree(snapshot_dir, ignore_errors=True)
            raise FileNotFoundError(f"快照文件缺失: {fname}")
        actual_hash = _sha256(snap_file)
        if actual_hash != expected_hash:
            shutil.rmtree(snapshot_dir, ignore_errors=True)
            raise ValueError(f"快照文件哈希不匹配: {fname}")

    _log(f"SNAPSHOT CREATED id={snapshot_id} files={len(file_hashes)} batch={batch_id}")
    return snapshot_meta


def list_snapshots() -> list[dict[str, Any]]:
    """列出所有快照（按创建时间降序），标记当前正式数据对应的快照。"""
    if not SNAPSHOTS_DIR.exists():
        return []
    # 获取当前正式数据对应的快照ID
    current_snapshot_id = ""
    try:
        active_dir = _resolve_active_formal_dir()
    except Exception:
        active_dir = FORMAL_CURRENT_DIR
    if active_dir.exists():
        manifest = _read_json(active_dir / "manifest.json", None)
        if manifest and manifest.get("snapshot_id"):
            current_snapshot_id = manifest["snapshot_id"]
    snapshots: list[dict[str, Any]] = []
    for snap_dir in sorted(SNAPSHOTS_DIR.iterdir(), reverse=True):
        if snap_dir.is_dir() and snap_dir.name.startswith("update_"):
            meta = _read_json(snap_dir / "snapshot_meta.json", {})
            snapshots.append({
                "snapshot_id": snap_dir.name,
                "created_at": meta.get("created_at", ""),
                "batch_id": meta.get("batch_id", ""),
                "file_count": meta.get("file_count", 0),
                "is_current": snap_dir.name == current_snapshot_id,
            })
    return snapshots


def get_snapshot(snapshot_id: str) -> dict[str, Any]:
    """获取快照详情。"""
    snapshot_dir = SNAPSHOTS_DIR / snapshot_id
    if not snapshot_dir.exists():
        raise FileNotFoundError(f"快照不存在: {snapshot_id}")
    meta = _read_json(snapshot_dir / "snapshot_meta.json", {})
    meta["snapshot_id"] = snapshot_id
    # 列出快照中的文件
    files = [f.name for f in snapshot_dir.iterdir() if f.is_file()]
    meta["files"] = files
    return meta


def _generate_formal_csv(batch_id: str, target_dir: Path) -> dict[str, Any]:
    """从预览数据生成正式CSV文件到目标目录。

    返回生成结果摘要。
    """
    batch = _batch_dir(batch_id)
    preview = _read_json(batch / "preview_result.json", {})
    preview_metrics = preview.get("preview_metrics", {})

    # 读取预览明细CSV
    detail_csv = batch / "preview_detail.csv"
    if not detail_csv.exists():
        raise FileNotFoundError(f"预览明细文件缺失: {detail_csv}，请重新执行预览")

    detail = pd.read_csv(detail_csv, dtype=str, encoding="utf-8-sig", keep_default_na=False)

    required_sell_through_fields = {
        "effective_calculation_store_90d_count",
        "sell_through_store_90d_with_yipan_count",
        "store_sell_through_rate_90d_with_yipan",
    }
    missing_sell_through_fields = sorted(required_sell_through_fields - set(detail.columns))
    if missing_sell_through_fields:
        message = f"formal generation blocked: missing sell-through fields {missing_sell_through_fields} in {detail_csv}"
        _log_error(message)
        raise ValueError(message)

    # ── 生成 phase2_sku_region_metrics.csv ──
    # 列名映射：preview_detail → formal
    detail_output = detail.copy()
    if "sku_code_norm" in detail_output.columns and "sku_code" not in detail_output.columns:
        detail_output = detail_output.rename(columns={"sku_code_norm": "sku_code"})
    detail_output.to_csv(target_dir / "phase2_sku_region_metrics.csv", index=False, encoding="utf-8-sig")

    # ── 生成 phase2_sku_summary_metrics.csv ──
    sku_col = "sku_code" if "sku_code" in detail_output.columns else "sku_code_norm"
    summary_rows: list[dict[str, Any]] = []
    for sku, group in detail_output.groupby(sku_col, dropna=False):
        row: dict[str, Any] = {"sku_code": sku}
        # 保留SKU级字段
        for col in ["product_name", "specification", "manufacturer", "brand", "purchaser",
                     "procurement_type_standard", "procurement_type_raw"]:
            if col in group.columns:
                row[col] = group[col].iloc[0]
        # 目标区域数
        if "target_region_count" in group.columns:
            row["target_region_count"] = group["target_region_count"].iloc[0]
        # 汇总库存指标
        if "enabled_store_count" in group.columns:
            try:
                row["enabled_store_count"] = str(sum(float(x) for x in group["enabled_store_count"] if x and x != "nan"))
            except (ValueError, TypeError):
                row["enabled_store_count"] = "0"
        if "in_stock_store_count" in group.columns:
            try:
                row["in_stock_store_count"] = str(sum(float(x) for x in group["in_stock_store_count"] if x and x != "nan"))
            except (ValueError, TypeError):
                row["in_stock_store_count"] = "0"
        # 现货率分桶
        if "stock_rate_bucket" in group.columns:
            buckets = group["stock_rate_bucket"].unique()
            row["stock_rate_bucket"] = RATE_ZERO if RATE_ZERO in buckets else (POS_LOW if POS_LOW in buckets else "")
        # 月度销量
        for mcol in MONTH_FIELDS:
            if mcol in group.columns:
                try:
                    row[mcol] = str(sum(float(x) for x in group[mcol] if x and x != "nan"))
                except (ValueError, TypeError):
                    row[mcol] = "0"
        summary_rows.append(row)

    if summary_rows:
        summary_df = pd.DataFrame(summary_rows)
    else:
        summary_df = pd.DataFrame(columns=["sku_code"])
    summary_df.to_csv(target_dir / "phase2_sku_summary_metrics.csv", index=False, encoding="utf-8-sig")

    # ── 生成 phase2_region_stock_summary.csv ──
    region_rows: list[dict[str, Any]] = []
    if "region_standard" in detail_output.columns:
        for region, group in detail_output.groupby("region_standard", dropna=False):
            rrow: dict[str, Any] = {"region_standard": region}
            rrow["sku_count"] = str(group[sku_col].nunique())
            rrow["region_detail_count"] = str(len(group))
            if "enabled_store_count" in group.columns:
                try:
                    rrow["enabled_store_count"] = str(sum(float(x) for x in group["enabled_store_count"] if x and x != "nan"))
                except (ValueError, TypeError):
                    rrow["enabled_store_count"] = "0"
            if "in_stock_store_count" in group.columns:
                try:
                    rrow["in_stock_store_count"] = str(sum(float(x) for x in group["in_stock_store_count"] if x and x != "nan"))
                except (ValueError, TypeError):
                    rrow["in_stock_store_count"] = "0"
            region_rows.append(rrow)

    if region_rows:
        region_df = pd.DataFrame(region_rows)
    else:
        region_df = pd.DataFrame(columns=["region_standard"])
    region_df.to_csv(target_dir / "phase2_region_stock_summary.csv", index=False, encoding="utf-8-sig")

    # ── 生成 phase2_purchaser_stock_summary.csv ──
    purchaser_rows: list[dict[str, Any]] = []
    if "purchaser" in detail_output.columns:
        for purchaser, group in detail_output.groupby("purchaser", dropna=False):
            prow: dict[str, Any] = {"purchaser": purchaser if purchaser else "未填写"}
            prow["sku_count"] = str(group[sku_col].nunique())
            prow["region_detail_count"] = str(len(group))
            if "enabled_store_count" in group.columns:
                try:
                    prow["enabled_store_count"] = str(sum(float(x) for x in group["enabled_store_count"] if x and x != "nan"))
                except (ValueError, TypeError):
                    prow["enabled_store_count"] = "0"
            if "in_stock_store_count" in group.columns:
                try:
                    prow["in_stock_store_count"] = str(sum(float(x) for x in group["in_stock_store_count"] if x and x != "nan"))
                except (ValueError, TypeError):
                    prow["in_stock_store_count"] = "0"
            purchaser_rows.append(prow)

    if purchaser_rows:
        purchaser_df = pd.DataFrame(purchaser_rows)
    else:
        purchaser_df = pd.DataFrame(columns=["purchaser"])
    purchaser_df.to_csv(target_dir / "phase2_purchaser_stock_summary.csv", index=False, encoding="utf-8-sig")

    # ── 生成 phase2_metrics.json ──
    _write_json(target_dir / "phase2_metrics.json", preview_metrics)

    # 写入manifest
    manifest = {
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "source_batch_id": batch_id,
        "update_history": [],
    }
    _write_json(target_dir / "manifest.json", manifest)

    inventory_csv = batch / "inventory_detail.csv"
    inventory_report = batch / "inventory_validation.json"
    if inventory_csv.exists() and inventory_report.exists():
        shutil.copy2(inventory_csv, target_dir / "inventory_detail.csv")
        shutil.copy2(inventory_report, target_dir / "inventory_validation.json")
    else:
        # Legacy batches retain the current validated inventory artifacts.
        for name in OPTIONAL_FORMAL_DATA_FILES:
            current = FORMAL_CURRENT_DIR / name
            if current.exists():
                shutil.copy2(current, target_dir / name)

    return {
        "detail_rows": len(detail_output),
        "summary_rows": len(summary_df),
        "region_rows": len(region_df),
        "purchaser_rows": len(purchaser_df),
    }


def _verify_formal_data() -> dict[str, Any]:
    """验证正式数据是否可被API正确读取。"""
    try:
        from app.services.data_service import dashboard_data
    except ModuleNotFoundError:
        from backend.app.services.data_service import dashboard_data

    try:
        # 触发重新加载
        dashboard_data.load()

        # 验证核心指标
        cards = dashboard_data.summary_cards({})
        sku_count = cards.get("sku_count", 0)
        sku_region_count = cards.get("sku_region_count", 0)

        return {
            "verified": True,
            "sku_count": sku_count,
            "sku_region_count": sku_region_count,
            "message": f"API验证通过: SKU={sku_count}, SKU×区域={sku_region_count}",
        }
    except Exception as exc:
        _log_error(f"_verify_formal_data error: {exc}")
        return {
            "verified": False,
            "sku_count": 0,
            "sku_region_count": 0,
            "message": f"API验证异常(非致命): {exc}",
        }


def apply_formal_update(batch_id: str) -> dict[str, Any]:
    """执行正式数据更新（原子操作）。

    更新条件：
    - 扫描、校验、预览均完成
    - blocking=0
    - preview_status=completed
    - 当前没有其他更新或回滚任务

    更新流程：
    创建快照 → 将预览正式产物写入临时目录 → 校验文件和哈希 → 原子切换formal-current → 验证API核心数据 → 成功后记录更新结果

    任一步失败：不得保留半成品正式数据，继续使用旧正式数据，记录失败原因。
    """
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")

    # ── 前置条件检查 ──
    errors: list[str] = []

    # 1. 扫描完成
    scan_result = _read_json(batch / "scan_result.json", None)
    if not scan_result:
        errors.append("扫描未完成")

    # 2. 校验完成且无阻断
    validation = _read_json(batch / "validation_report.json", None)
    if not validation:
        errors.append("校验未完成")
    elif validation.get("overall_status") == "blocking":
        errors.append(f"存在阻断错误({validation.get('blocking_count', 0)}个)")

    # 3. 预览完成
    preview = _read_json(batch / "preview_result.json", None)
    if not preview:
        errors.append("预览未完成")
    elif preview.get("status") != "completed":
        errors.append("预览未成功完成")

    # 4. 预览产物完整
    if not (batch / "preview_detail.csv").exists():
        errors.append("预览明细文件缺失，请重新执行预览")

    # 5. 当前没有其他更新或回滚任务（排除自身）
    with _TASK_LOCK:
        for bid, thread in _TASKS.items():
            if bid == batch_id:
                continue  # 排除当前批次自身
            if thread.is_alive():
                meta = _read_json(_batch_dir(bid) / "metadata.json", {})
                task_step = meta.get("task_step", "")
                if "formal_update" in task_step or "rollback" in task_step:
                    errors.append(f"已有更新/回滚任务正在运行: batch={bid} step={task_step}")

    if errors:
        return {
            "success": False,
            "errors": errors,
            "message": "更新前置条件未满足: " + "; ".join(errors),
        }

    # ── 创建快照 ──
    try:
        snapshot_meta = create_snapshot(batch_id)
        _log(f"FORMAL UPDATE: 快照已创建 snapshot={snapshot_meta['snapshot_id']}")
    except Exception as exc:
        return {
            "success": False,
            "errors": [f"快照创建失败: {exc}"],
            "message": "更新前快照创建失败，已中止更新",
        }

    # 确保formal-current存在
    _ensure_formal_current()

    # ── 生成正式数据文件到临时目录 ──
    temp_dir = FORMAL_CURRENT_DIR.parent / (f".temp_formal_update_{batch_id}")
    old_dir = FORMAL_CURRENT_DIR.parent / (f".old_formal_current_{batch_id}")

    try:
        if temp_dir.exists():
            shutil.rmtree(temp_dir)
        temp_dir.mkdir(parents=True, exist_ok=True)

        # 生成正式CSV
        gen_result = _generate_formal_csv(batch_id, temp_dir)
        _log(f"FORMAL UPDATE: 正式数据已生成 detail={gen_result.get('detail_rows', 0)}")

        # 验证生成的文件
        for fname in FORMAL_DATA_FILES:
            fpath = temp_dir / fname
            if not fpath.exists():
                raise FileNotFoundError(f"正式数据文件缺失: {fname}")

        # ── 原子切换 ──
        # 1. 将当前formal-current重命名为.old
        if FORMAL_CURRENT_DIR.exists():
            _safe_rename(FORMAL_CURRENT_DIR, old_dir)

        # 2. 将临时目录重命名为formal-current
        try:
            _safe_rename(temp_dir, FORMAL_CURRENT_DIR)
        except Exception as rename_exc:
            # 切换失败，恢复旧数据
            _log_error(f"FORMAL UPDATE: 原子切换失败，恢复旧数据 error={rename_exc}")
            if old_dir.exists():
                if FORMAL_CURRENT_DIR.exists():
                    shutil.rmtree(FORMAL_CURRENT_DIR, ignore_errors=True)
                _safe_rename(old_dir, FORMAL_CURRENT_DIR)
            raise

        # 3. 删除旧目录
        if old_dir.exists():
            shutil.rmtree(old_dir, ignore_errors=True)

        # ── 更新manifest ──
        manifest = _read_json(FORMAL_CURRENT_DIR / "manifest.json", {})
        manifest["updated_at"] = datetime.now().isoformat(timespec="seconds")
        manifest["update_batch_id"] = batch_id
        manifest["snapshot_id"] = snapshot_meta["snapshot_id"]
        if "update_history" not in manifest:
            manifest["update_history"] = []
        manifest["update_history"].append({
            "batch_id": batch_id,
            "updated_at": manifest["updated_at"],
            "snapshot_id": snapshot_meta["snapshot_id"],
            "action": "update",
        })
        _write_json(FORMAL_CURRENT_DIR / "manifest.json", manifest)

        # ── 验证API核心数据 ──
        verification = _verify_formal_data()

        _log(f"FORMAL UPDATE SUCCESS batch={batch_id} snapshot={snapshot_meta['snapshot_id']} verified={verification.get('verified', False)}")
        return {
            "success": True,
            "batch_id": batch_id,
            "snapshot_id": snapshot_meta["snapshot_id"],
            "updated_at": manifest["updated_at"],
            "verification": verification,
            "generated_files": gen_result,
            "message": "正式数据更新成功",
        }

    except Exception as exc:
        _log_error(f"FORMAL UPDATE FAILED batch={batch_id} error={exc}")

        # 恢复旧数据
        if old_dir.exists():
            if FORMAL_CURRENT_DIR.exists():
                shutil.rmtree(FORMAL_CURRENT_DIR, ignore_errors=True)
            _safe_rename(old_dir, FORMAL_CURRENT_DIR)
            _log(f"FORMAL UPDATE: 旧数据已恢复")

        # 清理临时目录
        if temp_dir.exists():
            shutil.rmtree(temp_dir, ignore_errors=True)

        return {
            "success": False,
            "errors": [str(exc)],
            "message": f"正式数据更新失败: {exc}，已恢复旧数据",
        }


def rollback_snapshot(snapshot_id: str) -> dict[str, Any]:
    """从指定快照回滚正式数据。

    要求：
    - 回滚前再次创建当前状态保护快照
    - 从指定快照恢复正式数据
    - 使用临时目录和原子切换
    - 回滚后执行API验证
    - 回滚失败时保持回滚前状态
    """
    snapshot_dir = SNAPSHOTS_DIR / snapshot_id
    if not snapshot_dir.exists():
        raise FileNotFoundError(f"快照不存在: {snapshot_id}")

    snapshot_meta = _read_json(snapshot_dir / "snapshot_meta.json", {})
    if not snapshot_meta:
        raise ValueError(f"快照元信息缺失: {snapshot_id}")

    # ── 创建保护快照 ──
    try:
        protection_snapshot = create_snapshot(f"pre-rollback-{snapshot_id}")
        _log(f"ROLLBACK: 保护快照已创建 snapshot={protection_snapshot['snapshot_id']}")
    except Exception as exc:
        _log_error(f"ROLLBACK: 保护快照创建失败 error={exc}")
        # 保护快照失败不阻止回滚，但记录警告

    # 确保formal-current存在
    _ensure_formal_current()

    # ── 从快照恢复到临时目录 ──
    temp_dir = FORMAL_CURRENT_DIR.parent / (f".temp_rollback_{snapshot_id}")
    old_dir = FORMAL_CURRENT_DIR.parent / (f".old_formal_current_rollback_{snapshot_id}")

    try:
        if temp_dir.exists():
            shutil.rmtree(temp_dir)
        temp_dir.mkdir(parents=True, exist_ok=True)

        # 复制快照文件到临时目录
        for fname in FORMAL_DATA_FILES + OPTIONAL_FORMAL_DATA_FILES + ["manifest.json"]:
            src = snapshot_dir / fname
            if src.exists():
                shutil.copy2(src, temp_dir / fname)

        # 验证快照文件哈希
        file_hashes = snapshot_meta.get("file_hashes", {})
        for fname, expected_hash in file_hashes.items():
            if fname == "formal-version.json":
                continue  # formal-version.json不在formal-current中
            snap_file = snapshot_dir / fname
            if snap_file.exists():
                actual_hash = _sha256(snap_file)
                if actual_hash != expected_hash:
                    raise ValueError(f"快照文件哈希不匹配: {fname}")

        # 更新manifest记录回滚
        manifest = _read_json(temp_dir / "manifest.json", {})
        manifest["rolled_back_at"] = datetime.now().isoformat(timespec="seconds")
        manifest["rollback_snapshot_id"] = snapshot_id
        manifest["protection_snapshot_id"] = protection_snapshot.get("snapshot_id", "")
        if "update_history" not in manifest:
            manifest["update_history"] = []
        manifest["update_history"].append({
            "action": "rollback",
            "snapshot_id": snapshot_id,
            "rolled_back_at": manifest["rolled_back_at"],
        })
        _write_json(temp_dir / "manifest.json", manifest)

        # ── 原子切换 ──
        if FORMAL_CURRENT_DIR.exists():
            _safe_rename(FORMAL_CURRENT_DIR, old_dir)

        try:
            _safe_rename(temp_dir, FORMAL_CURRENT_DIR)
        except Exception as rename_exc:
            _log_error(f"ROLLBACK: 原子切换失败，恢复旧数据 error={rename_exc}")
            if old_dir.exists():
                if FORMAL_CURRENT_DIR.exists():
                    shutil.rmtree(FORMAL_CURRENT_DIR, ignore_errors=True)
                _safe_rename(old_dir, FORMAL_CURRENT_DIR)
            raise

        # 删除旧目录
        if old_dir.exists():
            shutil.rmtree(old_dir, ignore_errors=True)

        # ── 验证API核心数据 ──
        verification = _verify_formal_data()

        _log(f"ROLLBACK SUCCESS snapshot={snapshot_id} verified={verification.get('verified', False)}")
        return {
            "success": True,
            "snapshot_id": snapshot_id,
            "protection_snapshot_id": protection_snapshot.get("snapshot_id", ""),
            "rolled_back_at": manifest["rolled_back_at"],
            "verification": verification,
            "message": f"已从快照 {snapshot_id} 回滚成功",
        }

    except Exception as exc:
        _log_error(f"ROLLBACK FAILED snapshot={snapshot_id} error={exc}")

        # 恢复旧数据
        if old_dir.exists():
            if FORMAL_CURRENT_DIR.exists():
                shutil.rmtree(FORMAL_CURRENT_DIR, ignore_errors=True)
            _safe_rename(old_dir, FORMAL_CURRENT_DIR)
            _log(f"ROLLBACK: 旧数据已恢复")

        # 清理临时目录
        if temp_dir.exists():
            shutil.rmtree(temp_dir, ignore_errors=True)

        return {
            "success": False,
            "errors": [str(exc)],
            "message": f"回滚失败: {exc}，已恢复回滚前状态",
        }


# ─── U4 后台任务 ───

def apply_formal_update(batch_id: str) -> dict[str, Any]:
    """执行正式更新：写入独立版本目录并原子切换pointer。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")

    errors: list[str] = []
    if not _read_json(batch / "scan_result.json", None):
        errors.append("扫描未完成")
    validation = _read_json(batch / "validation_report.json", None)
    if not validation:
        errors.append("校验未完成")
    elif validation.get("overall_status") == "blocking":
        errors.append(f"存在阻断错误({validation.get('blocking_count', 0)}个)")
    preview = _read_json(batch / "preview_result.json", None)
    if not preview:
        errors.append("预览未完成")
    elif preview.get("status") != "completed":
        errors.append("预览未成功完成")
    if not (batch / "preview_detail.csv").exists():
        errors.append("预览明细文件缺失，请重新执行预览")

    with _TASK_LOCK:
        for bid, thread in _TASKS.items():
            if bid == batch_id:
                continue
            if thread.is_alive():
                meta = _read_json(_batch_dir(bid) / "metadata.json", {})
                task_step = meta.get("task_step", "")
                if "formal_update" in task_step or "rollback" in task_step:
                    errors.append(f"已有更新/回滚任务正在运行: batch={bid} step={task_step}")

    if errors:
        return {"success": False, "errors": errors, "message": "更新前置条件未满足: " + "; ".join(errors)}

    try:
        snapshot_meta = create_snapshot(batch_id)
    except Exception as exc:
        return {"success": False, "errors": [f"快照创建失败: {exc}"], "message": "更新前快照创建失败，已中止更新"}

    formal_versions_dir = _formal_versions_dir()
    formal_versions_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    version_dir = formal_versions_dir / f"update_{batch_id}_{timestamp}"

    try:
        version_dir.mkdir(parents=True, exist_ok=False)
        gen_result = _generate_formal_csv(batch_id, version_dir)
        file_hashes = _validate_formal_version_dir(version_dir)

        manifest = _read_json(version_dir / "manifest.json", {})
        manifest["updated_at"] = datetime.now().isoformat(timespec="seconds")
        manifest["update_batch_id"] = batch_id
        manifest["snapshot_id"] = snapshot_meta["snapshot_id"]
        manifest["active_dir"] = _rel_to_root(version_dir)
        manifest["file_hashes"] = file_hashes
        manifest.setdefault("update_history", []).append({
            "batch_id": batch_id,
            "updated_at": manifest["updated_at"],
            "snapshot_id": snapshot_meta["snapshot_id"],
            "action": "update",
        })
        _write_json(version_dir / "manifest.json", manifest)

        pointer = _write_pointer(version_dir, batch_id, snapshot_meta["snapshot_id"], action="update")
        verification = _verify_formal_data()
        if not verification.get("verified"):
            raise ValueError(f"API验证失败: {verification.get('message', '')}")

        _log(f"FORMAL UPDATE SUCCESS pointer={pointer.get('active_dir')} batch={batch_id}")
        return {
            "success": True,
            "batch_id": batch_id,
            "snapshot_id": snapshot_meta["snapshot_id"],
            "updated_at": manifest["updated_at"],
            "verification": verification,
            "generated_files": gen_result,
            "version_dir": _rel_to_root(version_dir),
            "pointer": pointer,
            "message": "正式数据更新成功",
        }
    except Exception as exc:
        _log_error(f"FORMAL UPDATE FAILED batch={batch_id} error={exc}")
        if version_dir.exists():
            _write_json(version_dir / "failed_update.json", {
                "failed_at": datetime.now().isoformat(timespec="seconds"),
                "batch_id": batch_id,
                "error": str(exc),
                "pointer_unchanged": True,
            })
        return {
            "success": False,
            "errors": [str(exc)],
            "version_dir": _rel_to_root(version_dir),
            "message": f"正式数据更新失败: {exc}，pointer未切换",
        }


def rollback_snapshot(snapshot_id: str) -> dict[str, Any]:
    """从快照回滚：恢复到独立版本目录并原子切换pointer。"""
    snapshot_dir = SNAPSHOTS_DIR / snapshot_id
    if not snapshot_dir.exists():
        raise FileNotFoundError(f"快照不存在: {snapshot_id}")
    snapshot_meta = _read_json(snapshot_dir / "snapshot_meta.json", {})
    if not snapshot_meta:
        raise ValueError(f"快照元信息缺失: {snapshot_id}")

    try:
        protection_snapshot = create_snapshot(f"pre-rollback-{snapshot_id}")
    except Exception as exc:
        protection_snapshot = {"snapshot_id": "", "warning": str(exc)}
        _log_error(f"ROLLBACK: protection snapshot failed error={exc}")

    formal_versions_dir = _formal_versions_dir()
    formal_versions_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    version_dir = formal_versions_dir / f"rollback_{snapshot_id}_{timestamp}"

    try:
        version_dir.mkdir(parents=True, exist_ok=False)
        for fname in FORMAL_DATA_FILES + OPTIONAL_FORMAL_DATA_FILES + ["manifest.json"]:
            src = snapshot_dir / fname
            if src.exists():
                shutil.copy2(src, version_dir / fname)

        file_hashes = snapshot_meta.get("file_hashes", {})
        for fname, expected_hash in file_hashes.items():
            if fname == "formal-version.json":
                continue
            snap_file = snapshot_dir / fname
            if snap_file.exists() and _sha256(snap_file) != expected_hash:
                raise ValueError(f"快照文件哈希不匹配: {fname}")
        _validate_formal_version_dir(version_dir)

        manifest = _read_json(version_dir / "manifest.json", {})
        manifest["rolled_back_at"] = datetime.now().isoformat(timespec="seconds")
        manifest["rollback_snapshot_id"] = snapshot_id
        manifest["protection_snapshot_id"] = protection_snapshot.get("snapshot_id", "")
        manifest["active_dir"] = _rel_to_root(version_dir)
        manifest.setdefault("update_history", []).append({
            "action": "rollback",
            "snapshot_id": snapshot_id,
            "rolled_back_at": manifest["rolled_back_at"],
        })
        _write_json(version_dir / "manifest.json", manifest)

        pointer = _write_pointer(version_dir, f"rollback-{snapshot_id}", snapshot_id, action="rollback")
        verification = _verify_formal_data()
        if not verification.get("verified"):
            raise ValueError(f"API验证失败: {verification.get('message', '')}")

        _log(f"ROLLBACK SUCCESS pointer={pointer.get('active_dir')} snapshot={snapshot_id}")
        return {
            "success": True,
            "snapshot_id": snapshot_id,
            "protection_snapshot_id": protection_snapshot.get("snapshot_id", ""),
            "rolled_back_at": manifest["rolled_back_at"],
            "verification": verification,
            "version_dir": _rel_to_root(version_dir),
            "pointer": pointer,
            "message": f"已从快照 {snapshot_id} 回滚成功",
        }
    except Exception as exc:
        _log_error(f"ROLLBACK FAILED snapshot={snapshot_id} error={exc}")
        if version_dir.exists():
            _write_json(version_dir / "failed_rollback.json", {
                "failed_at": datetime.now().isoformat(timespec="seconds"),
                "snapshot_id": snapshot_id,
                "error": str(exc),
                "pointer_unchanged": True,
            })
        return {
            "success": False,
            "errors": [str(exc)],
            "version_dir": _rel_to_root(version_dir),
            "message": f"回滚失败: {exc}，pointer未切换",
        }


def _run_formal_update_task(batch_id: str):
    """后台运行正式更新任务。"""
    try:
        _CANCEL_REQUESTS.discard(batch_id)
        _update_task_status(batch_id, "running", step="formal_update")
        _log(f"TASK FORMAL UPDATE START batch={batch_id}")
        result = apply_formal_update(batch_id)
        status = "success" if result.get("success") else "failed"
        _update_task_status(
            batch_id, status, step="formal_update_completed",
            result_summary=f"success={result.get('success')} snapshot={result.get('snapshot_id', '')}",
        )
        if not result.get("success"):
            _update_task_status(batch_id, "failed", step="formal_update_error",
                                error="; ".join(result.get("errors", [])))
        _log(f"TASK FORMAL UPDATE DONE batch={batch_id} status={status}")
    except Exception as exc:
        tb = traceback.format_exc()
        _update_task_status(batch_id, "failed", step="formal_update_error", error=str(exc))
        _log_error(f"TASK FORMAL UPDATE ERROR batch={batch_id} error={exc}\n{tb}")
    finally:
        with _TASK_LOCK:
            _TASKS.pop(batch_id, None)


def _run_rollback_task(snapshot_id: str, batch_id: str):
    """后台运行回滚任务。"""
    try:
        _CANCEL_REQUESTS.discard(batch_id)
        _update_task_status(batch_id, "running", step="rollback")
        _log(f"TASK ROLLBACK START batch={batch_id} snapshot={snapshot_id}")
        result = rollback_snapshot(snapshot_id)
        status = "success" if result.get("success") else "failed"
        _update_task_status(
            batch_id, status, step="rollback_completed",
            result_summary=f"success={result.get('success')} snapshot={snapshot_id}",
        )
        if not result.get("success"):
            _update_task_status(batch_id, "failed", step="rollback_error",
                                error="; ".join(result.get("errors", [])))
        _log(f"TASK ROLLBACK DONE batch={batch_id} status={status}")
    except Exception as exc:
        tb = traceback.format_exc()
        _update_task_status(batch_id, "failed", step="rollback_error", error=str(exc))
        _log_error(f"TASK ROLLBACK ERROR batch={batch_id} error={exc}\n{tb}")
    finally:
        with _TASK_LOCK:
            _TASKS.pop(batch_id, None)


def start_formal_update(batch_id: str) -> dict[str, Any]:
    """发起正式更新任务。"""
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(f"批次不存在: {batch_id}")

    meta = _read_json(batch / "metadata.json", {})
    if meta.get("task_status") == "running":
        return {"accepted": False, "reason": "task_running", "message": "该批次已有任务正在运行"}

    # 检查是否有其他更新/回滚任务在运行
    with _TASK_LOCK:
        for bid, thread in _TASKS.items():
            if thread.is_alive():
                other_meta = _read_json(_batch_dir(bid) / "metadata.json", {})
                other_step = other_meta.get("task_step", "")
                if "formal_update" in other_step or "rollback" in other_step:
                    return {
                        "accepted": False,
                        "reason": "another_write_task_running",
                        "running_batch_id": bid,
                        "message": f"已有更新/回滚任务正在运行(batch={bid})",
                    }

        thread = threading.Thread(target=_run_formal_update_task, args=(batch_id,), daemon=True)
        _TASKS[batch_id] = thread
        thread.start()

    return {"accepted": True, "batch_id": batch_id, "task_id": batch_id, "task": "formal_update"}


def start_rollback(snapshot_id: str) -> dict[str, Any]:
    """发起回滚任务。"""
    snapshot_dir = SNAPSHOTS_DIR / snapshot_id
    if not snapshot_dir.exists():
        raise FileNotFoundError(f"快照不存在: {snapshot_id}")

    # 使用snapshot_id作为batch_id用于任务追踪
    rollback_batch_id = f"rollback_{snapshot_id}"

    # 检查是否有其他更新/回滚任务在运行
    with _TASK_LOCK:
        for bid, thread in _TASKS.items():
            if thread.is_alive():
                other_meta = _read_json(_batch_dir(bid) / "metadata.json", {})
                other_step = other_meta.get("task_step", "")
                if "formal_update" in other_step or "rollback" in other_step:
                    return {
                        "accepted": False,
                        "reason": "another_write_task_running",
                        "running_batch_id": bid,
                        "message": f"已有更新/回滚任务正在运行(batch={bid})",
                    }

        # 为回滚任务创建临时batch目录用于任务状态追踪
        batch = _batch_dir(rollback_batch_id)
        batch.mkdir(parents=True, exist_ok=True)
        meta = {
            "batch_id": rollback_batch_id,
            "created_at": datetime.now().isoformat(timespec="seconds"),
            "status": "rollback_pending",
            "task_type": "rollback",
            "snapshot_id": snapshot_id,
        }
        _write_json(batch / "metadata.json", meta)

        thread = threading.Thread(target=_run_rollback_task, args=(snapshot_id, rollback_batch_id), daemon=True)
        _TASKS[rollback_batch_id] = thread
        thread.start()

    return {"accepted": True, "snapshot_id": snapshot_id, "task_id": rollback_batch_id, "task": "rollback"}
