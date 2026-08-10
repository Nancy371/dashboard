from __future__ import annotations

import hashlib
import io
import json
import math
import gc
import re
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
    from .field_normalization import GROSS_PROFIT_ALIASES, normalize_column_name, normalize_frame_columns, normalize_sku_code
except ImportError:
    from backend.app.services.field_normalization import GROSS_PROFIT_ALIASES, normalize_column_name, normalize_frame_columns, normalize_sku_code

ROOT = Path(__file__).resolve().parents[3]
STAGING = ROOT / "data-staging"
LOGS = ROOT / "logs"
IMPORT_LOG = LOGS / "import-validation.log"
IMPORT_ERR = LOGS / "import-validation.err"

REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]
GZ = "广州"
SZ = "深圳"
HN = "湖南"
CF3 = "南京战区"
CF4 = "长丰药房一区"
JC = "集采"
DC = "地采"

SLOTS = {
    "new_product": {"label": "新品基础数据", "kind": "new_product", "month": None},
    "inventory": {"label": "实时库存数据", "kind": "inventory", "month": None},
    "sales_01": {"label": "1月销售数据", "kind": "sales", "month": 1},
    "sales_02": {"label": "2月销售数据", "kind": "sales", "month": 2},
    "sales_03": {"label": "3月销售数据", "kind": "sales", "month": 3},
    "sales_04": {"label": "4月销售数据", "kind": "sales", "month": 4},
    "sales_05": {"label": "5月销售数据", "kind": "sales", "month": 5},
    "sales_latest": {"label": "最新非完整月销售数据", "kind": "sales", "month": None},
}

FIELD_SYNONYMS = {
    "sku_code": ["SKU编码", "商品编码", "商品id", "sku", "编码"],
    "product_name": ["商品名称", "商品名称*", "商品通用名"],
    "spec": ["规格", "规格*"],
    "manufacturer": ["生产厂商", "生产厂家*", "厂家"],
    "brand": ["品牌", "品牌*"],
    "region": ["城市", "战区", "经营区域", "药房名称（总部）", "铺货城市*\n全国包含广深"],
    "purchaser": ["采购", "采购负责人", "提报采购", "采购经理负责人*"],
    "procurement_type": ["集地", "集采&地采"],
    "new_product_date": ["新品确认日期"],
    "enabled_time": ["启用时间"],
    "dt": ["dt", "日期"],
    "third_dept": ["三级部门名称"],
    "fourth_dept": ["四级部门名称"],
    "enabled_store_count": ["启用门店数", "O2O启用门店数", "O2O_启用门店数（不含药机和仓前店）"],
    "out_of_stock_store_count": ["缺货门店数", "O2O_缺货门店数（不含药机和仓前店）"],
    "physical_stock_qty": ["门店现货库存"],
    "available_stock_qty": ["门店可用库存"],
    "qty_with_yph": ["总销量_含一盘货"],
    "qty_without_yph": ["总销量_剔除一盘货"],
    "sales_amount": ["总销售额"],
    "gross_profit": GROSS_PROFIT_ALIASES,
    "o2o_qty": ["O2O销量"],
    "o2o_amount": ["O2O销售额"],
    "o2o_profit": ["O2O毛利额"],
    "offline_qty": ["线下销量"],
    "offline_amount": ["线下销售额"],
    "offline_profit": ["线下毛利额"],
}

REQUIRED = {
    "new_product": ["sku_code", "product_name", "region", "procurement_type"],
    "inventory": ["sku_code", "region", "enabled_store_count", "out_of_stock_store_count", "physical_stock_qty", "available_stock_qty"],
    "sales": ["dt", "third_dept", "fourth_dept", "sku_code", "qty_with_yph", "qty_without_yph"],
}

SALES_NUMERIC_FIELDS = [
    "qty_with_yph",
    "qty_without_yph",
    "sales_amount",
    "gross_profit",
    "o2o_qty",
    "o2o_amount",
    "o2o_profit",
    "offline_qty",
    "offline_amount",
    "offline_profit",
]

_TASKS: dict[str, threading.Thread] = {}
_TASK_LOCK = threading.Lock()
_CANCEL_REQUESTS: set[str] = set()


def _append_log(path: Path, message: str):
    LOGS.mkdir(exist_ok=True)
    with path.open("a", encoding="utf-8", buffering=1) as f:
        f.write(f"{datetime.now().isoformat(timespec='seconds')} {message}\n")
        f.flush()


def _log(message: str):
    _append_log(IMPORT_LOG, message)


def _log_error(message: str):
    _append_log(IMPORT_ERR, message)


def _base_status() -> dict[str, Any]:
    return {
        "validation_status": "pending",
        "validation_started_at": None,
        "validation_finished_at": None,
        "current_file": None,
        "current_step": None,
        "completed_file_count": 0,
        "total_file_count": 0,
        "progress_percent": 0,
        "error_file": None,
        "error_step": None,
        "error_message": None,
    }


def _update_status(batch_id: str, **updates):
    batch = _batch_dir(batch_id)
    meta = _read_json(batch / "metadata.json", {})
    status = _base_status()
    status.update({k: meta.get(k, v) for k, v in status.items()})
    status.update(updates)
    meta.update(status)
    _write_json(batch / "metadata.json", meta)
    return meta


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
    return json.loads(path.read_text(encoding="utf-8"))


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _batch_dir(batch_id: str) -> Path:
    return STAGING / batch_id


def _safe_name(name: str) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip() or "upload.xlsx"


def create_batch() -> dict[str, Any]:
    STAGING.mkdir(exist_ok=True)
    batch_id = "batch_" + datetime.now().strftime("%Y%m%d_%H%M%S")
    path = _batch_dir(batch_id)
    suffix = 1
    while path.exists():
        path = _batch_dir(f"{batch_id}_{suffix}")
        suffix += 1
    path.mkdir(parents=True)
    (path / "files").mkdir()
    metadata = {
        "batch_id": path.name,
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "status": "created",
        "mode": "validation_only",
        "notes": "Staged files are not applied to formal dashboard data.",
    }
    metadata.update(_base_status())
    _write_json(path / "metadata.json", metadata)
    _write_json(path / "file_manifest.json", [])
    return metadata


def list_batches() -> list[dict[str, Any]]:
    if not STAGING.exists():
        return []
    rows = []
    for path in sorted(STAGING.glob("batch_*"), reverse=True):
        if path.is_dir():
            meta = _read_json(path / "metadata.json", {})
            if meta.get("status") == "deleted":
                continue
            rows.append(meta | {"file_count": len(_read_json(path / "file_manifest.json", []))})
    return rows


def get_batch(batch_id: str) -> dict[str, Any]:
    path = _batch_dir(batch_id)
    if not path.exists():
        raise FileNotFoundError(batch_id)
    metadata = _read_json(path / "metadata.json", {})
    filled_metadata = _base_status()
    filled_metadata.update(metadata)
    return {
        "metadata": filled_metadata,
        "files": _read_json(path / "file_manifest.json", []),
        "validation": _read_json(path / "validation_result.json", None),
    }


def delete_batch(batch_id: str) -> dict[str, Any]:
    path = _batch_dir(batch_id)
    if not path.exists():
        return {"deleted": False, "message": "batch not found"}
    gc.collect()
    try:
        shutil.rmtree(path)
        return {"deleted": True, "batch_id": batch_id, "physical_delete": True}
    except PermissionError:
        meta = _read_json(path / "metadata.json", {})
        meta.update({
            "status": "deleted",
            "deleted_at": datetime.now().isoformat(timespec="seconds"),
            "delete_note": "Physical deletion was blocked by the local OS/session; batch is hidden from active lists.",
        })
        _write_json(path / "metadata.json", meta)
        return {"deleted": True, "batch_id": batch_id, "physical_delete": False}


def upload_file(batch_id: str, slot: str, filename: str, content: bytes) -> dict[str, Any]:
    if slot not in SLOTS:
        raise ValueError(f"unknown slot: {slot}")
    suffix = Path(filename).suffix.lower()
    if suffix not in {".xlsx", ".xls"}:
        raise ValueError("只允许上传 .xlsx 或 .xls 文件")
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(batch_id)
    target = batch / "files" / f"{slot}__{_safe_name(filename)}"
    target.write_bytes(content)
    stat = target.stat()
    manifest = [row for row in _read_json(batch / "file_manifest.json", []) if row.get("slot") != slot]
    item = {
        "slot": slot,
        "slot_label": SLOTS[slot]["label"],
        "original_filename": filename,
        "stored_filename": target.name,
        "size": stat.st_size,
        "modified_time": datetime.fromtimestamp(stat.st_mtime).isoformat(timespec="seconds"),
        "sha256": _sha256(target),
        "extension": suffix,
    }
    manifest.append(item)
    _write_json(batch / "file_manifest.json", sorted(manifest, key=lambda x: x["slot"]))
    return item


def _excel_info(path: Path) -> tuple[list[str], str | None]:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            return list(wb.sheetnames), None
        finally:
            wb.close()
    except Exception as exc:
        return [], str(exc)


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


def _sheet_score(columns: list[str], kind: str) -> int:
    mapping = _field_mapping(columns)
    return sum(1 for f in REQUIRED[kind] if mapping.get(f))


def _select_sheet(path: Path, slot: str, sheet_names: list[str]) -> tuple[str | None, list[str], pd.DataFrame | None, str | None]:
    expected_kind = SLOTS[slot]["kind"]
    best = None
    best_cols: list[str] = []
    best_df = None
    best_score = -1
    preferred = ["过会通过汇总--仅商品编辑"] if expected_kind == "new_product" else []
    ordered = [s for s in preferred if s in sheet_names] + [s for s in sheet_names if s not in preferred]
    try:
        xl = pd.ExcelFile(path)
    except Exception as exc:
        return None, [], None, str(exc)
    try:
        for sheet in ordered:
            try:
                df_head = normalize_frame_columns(pd.read_excel(xl, sheet_name=sheet, nrows=50, dtype=str, keep_default_na=False))
                columns = list(df_head.columns)
                score = _sheet_score(columns, expected_kind)
                if score > best_score:
                    best = sheet
                    best_cols = columns
                    best_score = score
                    best_df = df_head
            except Exception:
                continue
        if best is None:
            return None, [], None, "required worksheet could not be read"
        try:
            df = normalize_frame_columns(pd.read_excel(xl, sheet_name=best, dtype=str, keep_default_na=False))
            return best, list(df.columns), df, None
        except Exception as exc:
            return best, best_cols, best_df, str(exc)
    finally:
        xl.close()


def _classify_file(filename: str, sheet: str | None, columns: list[str]) -> dict[str, Any]:
    mapping = _field_mapping(columns)
    scores = {
        "new_product": sum(1 for f in REQUIRED["new_product"] if mapping.get(f)),
        "inventory": sum(1 for f in REQUIRED["inventory"] if mapping.get(f)),
        "sales": sum(1 for f in REQUIRED["sales"] if mapping.get(f)),
    }
    name = filename.lower()
    if "库存" in filename:
        scores["inventory"] += 2
    if "销售" in filename:
        scores["sales"] += 2
    if "新品" in filename or sheet == "过会通过汇总--仅商品编辑":
        scores["new_product"] += 2
    kind = max(scores, key=scores.get)
    return {"detected_type": kind, "scores": scores}


def _to_num(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.replace({"": pd.NA, "null": pd.NA, "NULL": pd.NA, "Null": pd.NA}), errors="coerce")


def _standard_region(value: str) -> str:
    text = str(value or "")
    if "长丰" in text:
        return "长丰"
    if "武汉" in text or "湖北" in text:
        return "湖北"
    for r in REGIONS:
        if r in text:
            return r
    return ""


def _parse_scope(value: str) -> list[str]:
    text = str(value or "")
    if not text:
        return []
    if "全国" in text or "集采" in text:
        return REGIONS.copy()
    out = []
    if "广深" in text:
        out.extend([GZ, SZ])
    for r in REGIONS:
        if r in text and r not in out:
            out.append(r)
    if "武汉" in text and "湖北" not in out:
        out.append("湖北")
    return out


def _issue(level: str, item: str, message: str, sample=None) -> dict[str, Any]:
    return {"level": level, "item": item, "message": message, "sample": sample or []}


def _clean_cell(value: Any) -> str:
    if pd.isna(value):
        return ""
    return str(value).strip()


def _record_snapshot(row: pd.Series) -> dict[str, str]:
    return {str(k): _clean_cell(v) for k, v in row.to_dict().items()}


def _read_business_exclusions(batch: Path) -> list[dict[str, Any]]:
    data = _read_json(batch / "excluded_records.json", [])
    return data if isinstance(data, list) else []


def _write_excluded_records_workbook(batch: Path, records: list[dict[str, Any]]) -> None:
    rows = []
    for record in records:
        snapshot = record.get("source_record_snapshot") or {}
        row = {
            "batch_id": record.get("batch_id"),
            "source_file": record.get("source_file"),
            "stored_file": record.get("stored_file"),
            "sheet_name": record.get("sheet_name"),
            "excel_row_number": record.get("excel_row_number"),
            "product_name": record.get("product_name"),
            "specification": record.get("specification"),
            "purchaser": record.get("purchaser"),
            "raw_procurement_type": record.get("raw_procurement_type"),
            "deletion_reason": record.get("deletion_reason"),
            "confirmed_by_business": record.get("confirmed_by_business"),
            "deleted_at": record.get("deleted_at"),
            "included_in_downstream_calculation": "no",
        }
        for key, value in snapshot.items():
            row[f"raw_{key}"] = value
        rows.append(row)
    with pd.ExcelWriter(batch / "excluded_records.xlsx", engine="openpyxl") as writer:
        pd.DataFrame(rows).to_excel(writer, index=False, sheet_name="excluded_records")
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions


def _apply_business_exclusions(
    *,
    batch_id: str,
    batch: Path,
    slot: str,
    original_filename: str,
    stored_filename: str,
    sheet_name: str | None,
    df: pd.DataFrame,
    mapping: dict[str, str | None],
) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    if slot != "new_product":
        return df, []
    records = _read_business_exclusions(batch)
    if not records:
        return df, []
    row_numbers = {
        int(record.get("excel_row_number"))
        for record in records
        if str(record.get("validation_status", "")).lower() == "excluded_by_business"
        and record.get("confirmed_by_business") is True
        and str(record.get("batch_id")) == batch_id
    }
    if not row_numbers:
        return df, []
    sku_col = mapping.get("sku_code")
    name_col = mapping.get("product_name")
    spec_col = mapping.get("spec")
    purchaser_col = mapping.get("purchaser")
    type_col = mapping.get("procurement_type")
    excluded = []
    drop_index = []
    for idx, row in df.iterrows():
        excel_row_number = int(idx) + 2
        if excel_row_number not in row_numbers:
            continue
        snapshot = _record_snapshot(row)
        excluded.append({
            "batch_id": batch_id,
            "source_file": original_filename,
            "stored_file": stored_filename,
            "sheet_name": sheet_name,
            "excel_row_number": excel_row_number,
            "sku_code": _clean_cell(row.get(sku_col, "")) if sku_col else "",
            "product_name": _clean_cell(row.get(name_col, "")) if name_col else "",
            "specification": _clean_cell(row.get(spec_col, "")) if spec_col else "",
            "purchaser": _clean_cell(row.get(purchaser_col, "")) if purchaser_col else "",
            "raw_procurement_type": _clean_cell(row.get(type_col, "")) if type_col else "",
            "deletion_reason": "SKU为空，经业务确认删除",
            "confirmed_by_business": True,
            "validation_status": "excluded_by_business",
            "deleted_at": datetime.now().isoformat(timespec="seconds"),
            "included_in_downstream_calculation": "no",
            "source_record_snapshot": snapshot,
        })
        drop_index.append(idx)
    if not excluded:
        return df, []
    return df.drop(index=drop_index).copy(), excluded


def _validate_new_product(
    df: pd.DataFrame,
    mapping: dict[str, str | None],
    *,
    original_row_count: int | None = None,
    excluded_records: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    excluded_records = excluded_records or []
    issues = []
    sku_col = mapping.get("sku_code")
    scope_col = mapping.get("region")
    type_col = mapping.get("procurement_type")
    name_col = mapping.get("product_name")
    brand_col = mapping.get("brand")
    maker_col = mapping.get("manufacturer")
    purchaser_col = mapping.get("purchaser")
    sku = df[sku_col].astype(str).str.strip() if sku_col else pd.Series([], dtype=str)
    raw_type = df[type_col].astype(str).str.strip() if type_col else pd.Series([], dtype=str)
    central = raw_type.eq(JC)
    local = ~central
    blank_sku_detail = []
    blank_business_error_rows = 0
    ignored_blank_rows = 0
    if sku_col:
        core_cols = [c for c in [name_col, mapping.get("spec"), maker_col, brand_col, scope_col, purchaser_col, type_col] if c]
        for idx, row in df[sku.eq("")].iterrows():
            core_values = {col: str(row.get(col, "")).strip() for col in core_cols}
            has_business_value = any(v for v in core_values.values())
            row_detail = {
                "excel_row": int(idx) + 2,
                "row_type": "真实业务记录缺少SKU" if has_business_value else "非业务空白行",
                "is_business_record": bool(has_business_value),
                "core_values": core_values,
                "all_fields": {k: str(v) for k, v in row.to_dict().items()},
            }
            blank_sku_detail.append(row_detail)
            if has_business_value:
                blank_business_error_rows += 1
            else:
                ignored_blank_rows += 1
    else:
        blank_business_error_rows = len(df)
    empty_sku = blank_business_error_rows
    if blank_business_error_rows:
        issues.append(_issue("error", "SKU为空", f"{blank_business_error_rows} real business rows have blank SKU."))
    if ignored_blank_rows:
        issues.append(_issue("warning", "忽略非业务空白行", f"{ignored_blank_rows} blank non-business rows ignored."))
    conflict_count = 0
    attribute_conflict_detail = []
    if sku_col:
        attrs = [c for c in [name_col, brand_col, maker_col, purchaser_col] if c]
        for _, group in df.assign(_sku=sku).groupby("_sku"):
            if not group["_sku"].iloc[0]:
                continue
            for col in attrs:
                if group[col].astype(str).str.strip().nunique() > 1:
                    values = sorted([v for v in group[col].astype(str).str.strip().unique().tolist() if v])
                    attribute_conflict_detail.append({
                        "sku_code": group["_sku"].iloc[0],
                        "field": col,
                        "values": values,
                        "excel_rows": [int(i) + 2 for i in group.index.tolist()],
                    })
                    conflict_count += 1
                    break
    if conflict_count:
        issues.append(_issue("warning", "同一SKU属性冲突", f"{conflict_count} SKU have conflicting attributes."))
    scopes = df[scope_col].astype(str) if scope_col else pd.Series([""] * len(df))
    parsed = scopes.map(_parse_scope)
    unparsed = int(((scopes.str.strip() != "") & parsed.map(lambda x: len(x) == 0)).sum())
    unresolved_scope_detail = []
    if scope_col:
        mask = (scopes.str.strip() != "") & parsed.map(lambda x: len(x) == 0)
        for idx, row in df[mask].iterrows():
            unresolved_scope_detail.append({
                "excel_row": int(idx) + 2,
                "sku_code": str(row.get(sku_col, "")).strip() if sku_col else "",
                "product_name": str(row.get(name_col, "")).strip() if name_col else "",
                "raw_scope": str(row.get(scope_col, "")).strip(),
                "resolution_status": "待人工确认",
            })
    hn_count = int(scopes.str.contains(HN, na=False).sum())
    if unparsed:
        issues.append(_issue("warning", "铺货范围无法解析", f"{unparsed} rows need manual confirmation."))
    if hn_count:
        issues.append(_issue("warning", "湖南记录", f"{hn_count} rows mention Hunan and should be excluded from formal analysis."))
    nonstandard = int((raw_type.ne(JC) & raw_type.ne(DC)).sum()) if type_col else 0
    if nonstandard:
        issues.append(_issue("warning", "非标准采购类型", f"{nonstandard} rows will preview as 地采 while retaining raw procurement type."))
    return {
        "total_rows": int(len(df)),
        "original_total_rows": int(original_row_count if original_row_count is not None else len(df)),
        "business_excluded_record_count": int(len(excluded_records)),
        "effective_rows_after_business_exclusion": int(len(df)),
        "excluded_records": excluded_records,
        "distinct_sku_count": int(sku[sku.ne("")].nunique()) if sku_col else 0,
        "central_procurement_sku_count": int(sku[central & sku.ne("")].nunique()) if sku_col and type_col else 0,
        "local_procurement_sku_count": int(sku[local & sku.ne("")].nunique()) if sku_col and type_col else 0,
        "non_central_procurement_rows": nonstandard,
        "blank_sku_rows": empty_sku,
        "ignored_blank_sku_rows": ignored_blank_rows,
        "blank_sku_detail": blank_sku_detail,
        "attribute_conflict_sku_count": conflict_count,
        "attribute_conflict_detail": attribute_conflict_detail,
        "unparsed_scope_rows": unparsed,
        "unresolved_scope_detail": unresolved_scope_detail,
        "hunan_rows": hn_count,
        "central_target_region_expansion_estimate": int(sku[central & sku.ne("")].nunique() * len(REGIONS)) if sku_col and type_col else 0,
        "local_scope_parsed_region_rows": int(parsed.map(len).sum()),
        "issues": issues,
    }


def _validate_inventory(df: pd.DataFrame, mapping: dict[str, str | None]) -> dict[str, Any]:
    issues = []
    sku_col = mapping.get("sku_code")
    region_col = mapping.get("region")
    enabled_col = mapping.get("enabled_store_count")
    out_col = mapping.get("out_of_stock_store_count")
    physical_col = mapping.get("physical_stock_qty")
    available_col = mapping.get("available_stock_qty")
    sku = df[sku_col].astype(str).str.strip() if sku_col else pd.Series([""] * len(df))
    regions = df[region_col].astype(str).map(_standard_region) if region_col else pd.Series([""] * len(df))
    enabled = _to_num(df[enabled_col]) if enabled_col else pd.Series([], dtype=float)
    out = _to_num(df[out_col]) if out_col else pd.Series([], dtype=float)
    physical = _to_num(df[physical_col]) if physical_col else pd.Series([], dtype=float)
    available = _to_num(df[available_col]) if available_col else pd.Series([], dtype=float)
    coverage = sorted([r for r in regions.unique() if r])
    missing = [r for r in REGIONS if r not in coverage]
    if GZ in missing or SZ in missing:
        issues.append(_issue("warning", "广州深圳库存缺失", "Guangzhou/Shenzhen inventory absence is a reminder, not an import failure."))
    impossible = int((enabled < out).sum()) if enabled_col and out_col else 0
    neg_physical = int((physical < 0).sum()) if physical_col else 0
    neg_available = int((available < 0).sum()) if available_col else 0
    negative_inventory_detail = []
    if physical_col or available_col:
        neg_mask = pd.Series([False] * len(df))
        if physical_col:
            neg_mask = neg_mask | (physical < 0)
        if available_col:
            neg_mask = neg_mask | (available < 0)
        for idx, row in df[neg_mask].iterrows():
            negative_inventory_detail.append({
                "excel_row": int(idx) + 2,
                "sku_code": str(row.get(sku_col, "")).strip() if sku_col else "",
                "raw_region": str(row.get(region_col, "")).strip() if region_col else "",
                "region_standard": regions.loc[idx] if idx in regions.index else "",
                "physical_stock_qty": str(row.get(physical_col, "")).strip() if physical_col else "",
                "available_stock_qty": str(row.get(available_col, "")).strip() if available_col else "",
                "issue": "负库存原值保留",
            })
    blank_sku = int(sku.eq("").sum()) if sku_col else len(df)
    dup = int(pd.DataFrame({"sku": sku, "region": regions}).duplicated(["sku", "region"]).sum()) if sku_col and region_col else 0
    unmapped = int(regions.eq("").sum()) if region_col else len(df)
    if impossible:
        issues.append(_issue("warning", "启用门店数小于缺货门店数", f"{impossible} rows."))
    if neg_physical:
        issues.append(_issue("warning", "门店现货库存为负", f"{neg_physical} rows."))
    if neg_available:
        issues.append(_issue("warning", "门店可用库存为负", f"{neg_available} rows."))
    if blank_sku:
        issues.append(_issue("error", "SKU为空", f"{blank_sku} rows."))
    if dup:
        issues.append(_issue("warning", "SKU和经营区域重复", f"{dup} duplicate rows."))
    if unmapped:
        issues.append(_issue("warning", "库存公司无法映射", f"{unmapped} rows."))
    return {
        "covered_regions": coverage,
        "missing_regions": missing,
        "guangzhou_shenzhen_missing_status": "warning" if (GZ in missing or SZ in missing) else "pass",
        "enabled_less_than_out_of_stock_rows": impossible,
        "negative_physical_stock_rows": neg_physical,
        "negative_available_stock_rows": neg_available,
        "negative_inventory_detail": negative_inventory_detail,
        "blank_sku_rows": blank_sku,
        "duplicate_sku_region_rows": dup,
        "unmapped_inventory_company_rows": unmapped,
        "issues": issues,
    }


def _month_from_filename(filename: str) -> int | None:
    m = re.search(r"([1-9]|1[0-2])月", filename)
    return int(m.group(1)) if m else None


def _partial_end_from_filename(filename: str, year: int | None = None) -> tuple[str | None, str | None]:
    text = str(filename or "")
    match = re.search(r"截至\s*(\d{1,2})(\d{2})", text)
    if not match:
        match = re.search(r"截[^\d]*(\d{1,2})(\d{2})", text)
    if not match:
        return None, None
    month = int(match.group(1))
    day = int(match.group(2))
    if not year:
        year = datetime.now().year
    try:
        return f"{year:04d}-{month:02d}-{day:02d}", "文件名解析"
    except Exception:
        return None, None


def _validate_sales(df: pd.DataFrame, mapping: dict[str, str | None], slot: str, filename: str) -> dict[str, Any]:
    issues = []
    dt_col = mapping.get("dt")
    third_col = mapping.get("third_dept")
    fourth_col = mapping.get("fourth_dept")
    sku_col = mapping.get("sku_code")
    actual_months: list[int] = []
    start_date = None
    end_date = None
    is_full_month = None
    if dt_col:
        dates = pd.to_datetime(df[dt_col], errors="coerce")
        valid = dates.dropna()
        actual_months = sorted(valid.dt.month.unique().tolist())
        if not valid.empty:
            start_date = valid.min().date().isoformat()
            end_date = valid.max().date().isoformat()
            max_day = valid.max().days_in_month
            is_full_month = bool(valid.min().day == 1 and valid.max().day == max_day)
    period_source = "dt字段"
    if slot == "sales_latest":
        year = None
        if dt_col:
            valid_dates = pd.to_datetime(df[dt_col], errors="coerce").dropna()
            if not valid_dates.empty:
                year = int(valid_dates.dt.year.iloc[0])
        parsed_end, parsed_source = _partial_end_from_filename(filename, year)
        if parsed_end:
            end_date = parsed_end
            if actual_months:
                start_date = f"{year or datetime.now().year:04d}-{actual_months[0]:02d}-01"
            is_full_month = False
            period_source = "文件名及已确认批次元数据"
        elif not is_full_month:
            period_source = "需用户手工确认截止日期"
    slot_month = SLOTS[slot]["month"]
    filename_month = _month_from_filename(filename)
    if slot_month and actual_months and actual_months != [slot_month]:
        issues.append(_issue("error", "文件槽位月份与实际月份不一致", f"slot={slot_month}, actual={actual_months}"))
    if filename_month and actual_months and filename_month not in actual_months:
        issues.append(_issue("warning", "文件名和实际月份不一致", f"filename={filename_month}, actual={actual_months}"))
    if slot == "sales_latest" and is_full_month is False:
        issues.append(_issue("warning", "最新月份为非完整月", f"{start_date} to {end_date}; source={period_source}"))
    changfeng = 0
    if third_col and fourth_col:
        changfeng = int((df[third_col].astype(str).eq(CF3) & df[fourth_col].astype(str).eq(CF4)).sum())
    null_counts = {}
    for field in SALES_NUMERIC_FIELDS:
        col = mapping.get(field)
        if col:
            s = df[col].astype(str).str.strip()
            null_counts[field] = int(s.isin(["", "null", "NULL", "Null"]).sum())
    blank_sku = int(df[sku_col].astype(str).str.strip().eq("").sum()) if sku_col else len(df)
    if blank_sku:
        issues.append(_issue("error", "SKU主键字段缺失", f"{blank_sku} rows."))
    return {
        "actual_months": actual_months,
        "slot_month": slot_month,
        "filename_month": filename_month,
        "period_start_date": start_date,
        "period_end_date": end_date,
        "is_full_month": is_full_month,
        "period_source": period_source,
        "changfeng_adjustment_preview_rows": changfeng,
        "numeric_null_counts": null_counts,
        "blank_sku_rows": blank_sku,
        "issues": issues,
    }


def _preview_rows(df: pd.DataFrame, n=20) -> list[dict[str, Any]]:
    return df.head(n).fillna("").astype(str).to_dict(orient="records")


def validate_batch(batch_id: str, *, file_timeout_seconds: int = 900, batch_timeout_seconds: int = 1800) -> dict[str, Any]:
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(batch_id)
    batch_started = time.time()
    manifest = _read_json(batch / "file_manifest.json", [])
    total_files = len(manifest)
    results = []
    errors = []
    warnings = []
    previews = {}
    mappings = {}
    present_slots = {row["slot"] for row in manifest}
    for slot in SLOTS:
        if slot not in present_slots:
            errors.append(_issue("error", "必填文件缺失", f"{SLOTS[slot]['label']} not uploaded."))
    sales_months = []
    for item in manifest:
        if batch_id in _CANCEL_REQUESTS:
            _update_status(
                batch_id,
                validation_status="cancelled",
                validation_finished_at=datetime.now().isoformat(timespec="seconds"),
                current_step="cancelled",
            )
            raise RuntimeError("validation cancelled")
        if time.time() - batch_started > batch_timeout_seconds:
            raise TimeoutError("batch validation exceeded 30 minutes")
        slot = item["slot"]
        path = batch / "files" / item["stored_filename"]
        file_started = time.time()
        file_name = item.get("original_filename") or item.get("stored_filename")
        _update_status(
            batch_id,
            validation_status="validating",
            current_file=file_name,
            current_step="reading workbook",
            completed_file_count=len(results),
            total_file_count=total_files,
            progress_percent=round((len(results) / max(total_files, 1)) * 100, 1),
        )
        _log(f"START file={file_name} slot={slot} size={item.get('size')}")
        file_result = item | {
            "status": "pending",
            "sheet_name": None,
            "sheet_names": [],
            "row_count": 0,
            "field_count": 0,
            "fields": [],
            "field_mapping": {},
            "missing_required_fields": [],
            "errors": [],
            "warnings": [],
            "passes": [],
        }
        step_started = time.time()
        sheet_names, excel_error = _excel_info(path)
        _log(f"STEP file={file_name} step=workbook_info seconds={time.time() - step_started:.2f} sheets={sheet_names}")
        file_result["sheet_names"] = sheet_names
        if excel_error:
            file_result["errors"].append(_issue("error", "文件无法读取", excel_error))
            results.append(file_result)
            continue
        _update_status(batch_id, current_step="selecting worksheet and reading data")
        step_started = time.time()
        sheet, columns, df, read_error = _select_sheet(path, slot, sheet_names)
        _log(f"STEP file={file_name} step=read_selected_sheet seconds={time.time() - step_started:.2f} sheet={sheet} columns={len(columns)}")
        file_result["sheet_name"] = sheet
        file_result["fields"] = columns
        file_result["field_count"] = len(columns)
        if read_error or df is None:
            file_result["errors"].append(_issue("error", "工作表无法读取", read_error or "unknown error"))
            results.append(file_result)
            continue
        if time.time() - file_started > file_timeout_seconds:
            raise TimeoutError(f"file validation exceeded 15 minutes: {file_name}")
        _update_status(batch_id, current_step="mapping fields")
        file_result["row_count"] = int(len(df))
        file_result["field_count"] = int(len(df.columns))
        mapping = _field_mapping(list(df.columns))
        file_result["field_mapping"] = mapping
        mappings[slot] = mapping
        kind_info = _classify_file(item["original_filename"], sheet, list(df.columns))
        file_result.update(kind_info)
        expected_kind = SLOTS[slot]["kind"]
        if kind_info["detected_type"] != expected_kind:
            file_result["warnings"].append(_issue("warning", "文件类型识别与槽位不一致", f"detected={kind_info['detected_type']}, expected={expected_kind}"))
        missing = [f for f in REQUIRED[expected_kind] if not mapping.get(f)]
        file_result["missing_required_fields"] = missing
        if missing:
            file_result["errors"].append(_issue("error", "必填字段缺失", ", ".join(missing)))
        _update_status(batch_id, current_step="running validation rules")
        step_started = time.time()
        original_row_count = int(len(df))
        excluded_records = []
        if expected_kind == "new_product":
            df, excluded_records = _apply_business_exclusions(
                batch_id=batch_id,
                batch=batch,
                slot=slot,
                original_filename=item.get("original_filename") or "",
                stored_filename=item.get("stored_filename") or "",
                sheet_name=sheet,
                df=df,
                mapping=mapping,
            )
            detail = _validate_new_product(
                df,
                mapping,
                original_row_count=original_row_count,
                excluded_records=excluded_records,
            )
            file_result["row_count"] = detail.get("effective_rows_after_business_exclusion", int(len(df)))
            file_result["original_row_count"] = original_row_count
            file_result["business_excluded_record_count"] = len(excluded_records)
        elif expected_kind == "inventory":
            detail = _validate_inventory(df, mapping)
        else:
            detail = _validate_sales(df, mapping, slot, item["original_filename"])
            if detail.get("actual_months"):
                sales_months.extend([(m, slot) for m in detail["actual_months"]])
        _log(f"STEP file={file_name} step=validation_rules seconds={time.time() - step_started:.2f} rows={len(df)} fields={len(df.columns)}")
        file_result["validation_detail"] = detail
        for issue in detail["issues"]:
            file_result["errors" if issue["level"] == "error" else "warnings"].append(issue)
        file_result["error_count"] = len(file_result["errors"])
        file_result["warning_count"] = len(file_result["warnings"])
        file_result["pass_count"] = 1 if file_result["error_count"] == 0 else 0
        file_result["status"] = "error" if file_result["errors"] else ("warning" if file_result["warnings"] else "pass")
        _update_status(batch_id, current_step="writing preview")
        previews[slot] = _preview_rows(df)
        results.append(file_result)
        partial_errors = []
        partial_warnings = []
        for result in results:
            partial_errors.extend(result["errors"])
            partial_warnings.extend(result["warnings"])
        _write_json(batch / "validation_result.json", {
            "summary": {
                "batch_id": batch_id,
                "partial": True,
                "file_count": len(manifest),
                "completed_file_count": len(results),
                "error_count": len(partial_errors),
                "warning_count": len(partial_warnings),
            },
            "files": results,
            "errors": partial_errors,
            "warnings": partial_warnings,
        })
        _write_json(batch / "preview.json", previews)
        _update_status(
            batch_id,
            completed_file_count=len(results),
            total_file_count=total_files,
            progress_percent=round((len(results) / max(total_files, 1)) * 100, 1),
            current_step="file completed",
        )
        _log(f"DONE file={file_name} seconds={time.time() - file_started:.2f} sheet={sheet} rows={file_result['row_count']} fields={file_result['field_count']} status={file_result['status']}")
    month_counts = {}
    for month, slot in sales_months:
        month_counts.setdefault(month, []).append(slot)
    for month, slots in month_counts.items():
        if len(slots) > 1:
            errors.append(_issue("error", "销售文件月份重复", f"month={month}, slots={slots}"))
    for result in results:
        errors.extend(result["errors"])
        warnings.extend(result["warnings"])
    summary = {
        "batch_id": batch_id,
        "validated_at": datetime.now().isoformat(timespec="seconds"),
        "file_count": len(manifest),
        "required_file_count": len(SLOTS),
        "error_count": len(errors),
        "warning_count": len(warnings),
        "pass_count": sum(1 for r in results if r.get("status") == "pass"),
        "overall_status": "error" if errors else ("warning" if warnings else "pass"),
    }
    payload = {"summary": summary, "files": results, "errors": errors, "warnings": warnings}
    _write_json(batch / "validation_result.json", payload)
    _write_json(batch / "field_mapping.json", mappings)
    _write_json(batch / "preview.json", previews)
    _write_json(batch / "error_detail.json", errors)
    _write_json(batch / "warning_detail.json", warnings)
    all_excluded_records = []
    for result in results:
        detail = result.get("validation_detail", {}) or {}
        all_excluded_records.extend(detail.get("excluded_records", []))
    if all_excluded_records:
        _write_excluded_records_workbook(batch, all_excluded_records)
    meta = _read_json(batch / "metadata.json", {})
    meta.update({
        "status": "validated",
        "last_validated_at": summary["validated_at"],
        "overall_status": summary["overall_status"],
        "validation_status": "completed",
        "validation_finished_at": datetime.now().isoformat(timespec="seconds"),
        "current_step": "completed",
        "completed_file_count": len(manifest),
        "total_file_count": len(manifest),
        "progress_percent": 100,
        "error_file": None,
        "error_step": None,
        "error_message": None,
    })
    _write_json(batch / "metadata.json", meta)
    return payload


def _run_validation_task(batch_id: str):
    try:
        _CANCEL_REQUESTS.discard(batch_id)
        manifest = _read_json(_batch_dir(batch_id) / "file_manifest.json", [])
        _update_status(
            batch_id,
            validation_status="validating",
            validation_started_at=datetime.now().isoformat(timespec="seconds"),
            validation_finished_at=None,
            current_file=None,
            current_step="queued",
            completed_file_count=0,
            total_file_count=len(manifest),
            progress_percent=0,
            error_file=None,
            error_step=None,
            error_message=None,
        )
        _log(f"TASK START batch={batch_id} files={len(manifest)}")
        validate_batch(batch_id)
        _log(f"TASK DONE batch={batch_id}")
    except Exception as exc:
        tb = traceback.format_exc()
        meta = _update_status(
            batch_id,
            validation_status="failed" if batch_id not in _CANCEL_REQUESTS else "cancelled",
            validation_finished_at=datetime.now().isoformat(timespec="seconds"),
            error_message=str(exc),
        )
        _log_error(f"TASK ERROR batch={batch_id} file={meta.get('current_file')} step={meta.get('current_step')} error={exc}\n{tb}")
    finally:
        with _TASK_LOCK:
            _TASKS.pop(batch_id, None)


def start_validation_task(batch_id: str) -> dict[str, Any]:
    batch = _batch_dir(batch_id)
    if not batch.exists():
        raise FileNotFoundError(batch_id)
    meta = _read_json(batch / "metadata.json", {})
    if meta.get("validation_status") == "validating":
        with _TASK_LOCK:
            task = _TASKS.get(batch_id)
            if task and task.is_alive():
                return {"accepted": True, "already_running": True, "batch_id": batch_id, "status": get_batch(batch_id)}
    with _TASK_LOCK:
        task = threading.Thread(target=_run_validation_task, args=(batch_id,), daemon=True)
        _TASKS[batch_id] = task
        task.start()
    return {"accepted": True, "already_running": False, "batch_id": batch_id, "status": get_batch(batch_id)}


def cancel_validation(batch_id: str) -> dict[str, Any]:
    _CANCEL_REQUESTS.add(batch_id)
    meta = _read_json(_batch_dir(batch_id) / "metadata.json", {})
    if meta.get("validation_status") != "validating":
        _update_status(batch_id, validation_status="cancelled", validation_finished_at=datetime.now().isoformat(timespec="seconds"), current_step="cancelled")
    return {"cancel_requested": True, "batch_id": batch_id}


def get_preview(batch_id: str) -> dict[str, Any]:
    return _read_json(_batch_dir(batch_id) / "preview.json", {})


def get_validation(batch_id: str) -> dict[str, Any]:
    return _read_json(_batch_dir(batch_id) / "validation_result.json", {})


def export_report(batch_id: str) -> bytes:
    batch = _batch_dir(batch_id)
    validation = get_validation(batch_id)
    if not validation:
        validation = validate_batch(batch_id)
    buffer = io.BytesIO()
    rows = []
    for f in validation.get("files", []):
        rows.append({
            "槽位": f.get("slot_label"),
            "文件名": f.get("original_filename"),
            "识别类型": f.get("detected_type"),
            "工作表": f.get("sheet_name"),
            "行数": f.get("row_count"),
            "字段数": f.get("field_count"),
            "错误数": f.get("error_count"),
            "警告数": f.get("warning_count"),
            "状态": f.get("status"),
        })
    issues = []
    for level in ["errors", "warnings"]:
        for item in validation.get(level, []):
            issues.append({"级别": item.get("level"), "项目": item.get("item"), "说明": item.get("message")})
    mappings = []
    for f in validation.get("files", []):
        for standard, raw in f.get("field_mapping", {}).items():
            mappings.append({"槽位": f.get("slot_label"), "标准字段": standard, "原始字段": raw})
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame([validation.get("summary", {})]).to_excel(writer, index=False, sheet_name="summary")
        pd.DataFrame(rows).to_excel(writer, index=False, sheet_name="files")
        pd.DataFrame(mappings).to_excel(writer, index=False, sheet_name="field_mapping")
        pd.DataFrame(issues).to_excel(writer, index=False, sheet_name="issues")
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
    buffer.seek(0)
    (batch / "数据导入校验报告.xlsx").write_bytes(buffer.getvalue())
    return buffer.getvalue()


def export_report_v2(batch_id: str) -> bytes:
    batch = _batch_dir(batch_id)
    validation = get_validation(batch_id)
    if not validation:
        validation = validate_batch(batch_id)
    buffer = io.BytesIO()
    file_rows = []
    mapping_rows = []
    issue_rows = []
    blank_sku_rows = []
    excluded_rows = []
    negative_rows = []
    conflict_rows = []
    scope_rows = []
    meta = _read_json(batch / "metadata.json", {})
    june_detail = {}
    for f in validation.get("files", []):
        file_rows.append({
            "slot": f.get("slot"),
            "slot_label": f.get("slot_label"),
            "file_name": f.get("original_filename"),
            "detected_type": f.get("detected_type"),
            "worksheet": f.get("sheet_name"),
            "row_count": f.get("row_count"),
            "field_count": f.get("field_count"),
            "error_count": f.get("error_count"),
            "warning_count": f.get("warning_count"),
            "status": f.get("status"),
        })
        for standard, raw in f.get("field_mapping", {}).items():
            mapping_rows.append({"slot": f.get("slot"), "slot_label": f.get("slot_label"), "standard_field": standard, "raw_field": raw})
        detail = f.get("validation_detail", {}) or {}
        if f.get("slot") == "new_product":
            for row in detail.get("excluded_records", []):
                excluded_rows.append({
                    "batch_id": row.get("batch_id"),
                    "source_file": row.get("source_file"),
                    "stored_file": row.get("stored_file"),
                    "sheet_name": row.get("sheet_name"),
                    "excel_row_number": row.get("excel_row_number"),
                    "product_name": row.get("product_name"),
                    "specification": row.get("specification"),
                    "purchaser": row.get("purchaser"),
                    "raw_procurement_type": row.get("raw_procurement_type"),
                    "deletion_reason": row.get("deletion_reason"),
                    "confirmed_by_business": row.get("confirmed_by_business"),
                    "deleted_at": row.get("deleted_at"),
                    "included_in_downstream_calculation": row.get("included_in_downstream_calculation"),
                    "source_record_snapshot": json.dumps(row.get("source_record_snapshot", {}), ensure_ascii=False),
                })
            for row in detail.get("blank_sku_detail", []):
                blank_sku_rows.append({
                    "excel_row": row.get("excel_row"),
                    "row_type": row.get("row_type"),
                    "is_business_record": row.get("is_business_record"),
                    "core_values": json.dumps(row.get("core_values", {}), ensure_ascii=False),
                    "all_fields": json.dumps(row.get("all_fields", {}), ensure_ascii=False),
                })
            for row in detail.get("attribute_conflict_detail", []):
                conflict_rows.append({
                    "sku_code": row.get("sku_code"),
                    "field": row.get("field"),
                    "values": json.dumps(row.get("values", []), ensure_ascii=False),
                    "excel_rows": json.dumps(row.get("excel_rows", []), ensure_ascii=False),
                })
            scope_rows.extend(detail.get("unresolved_scope_detail", []))
        if f.get("slot") == "inventory":
            negative_rows.extend(detail.get("negative_inventory_detail", []))
        if f.get("slot") == "sales_latest":
            june_detail = detail
    for level in ["errors", "warnings"]:
        for item in validation.get(level, []):
            issue_rows.append({"level": item.get("level"), "item": item.get("item"), "message": item.get("message")})
    metadata_rows = [{
        "batch_id": batch_id,
        "validated_at": validation.get("summary", {}).get("validated_at"),
        "june_period_start_date": june_detail.get("period_start_date"),
        "june_period_end_date": june_detail.get("period_end_date"),
        "june_is_full_month": june_detail.get("is_full_month"),
        "period_source": june_detail.get("period_source"),
        "formal_data_overwritten": "no",
        "validation_status": meta.get("validation_status"),
        "overall_status": validation.get("summary", {}).get("overall_status"),
    }]
    summary_row = dict(validation.get("summary", {}))
    new_product_detail = {}
    for f in validation.get("files", []):
        if f.get("slot") == "new_product":
            new_product_detail = f.get("validation_detail", {}) or {}
            break
    summary_row.update({
        "original_new_product_rows": new_product_detail.get("original_total_rows"),
        "business_excluded_record_count": new_product_detail.get("business_excluded_record_count", 0),
        "effective_new_product_rows_after_exclusion": new_product_detail.get("effective_rows_after_business_exclusion"),
        "final_error_count": validation.get("summary", {}).get("error_count"),
        "final_warning_count": validation.get("summary", {}).get("warning_count"),
        "final_batch_status": validation.get("summary", {}).get("overall_status"),
    })
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        pd.DataFrame([summary_row]).to_excel(writer, index=False, sheet_name="summary")
        pd.DataFrame(file_rows).to_excel(writer, index=False, sheet_name="files")
        pd.DataFrame(mapping_rows).to_excel(writer, index=False, sheet_name="field_mapping")
        pd.DataFrame(issue_rows).to_excel(writer, index=False, sheet_name="issues")
        pd.DataFrame(excluded_rows).to_excel(writer, index=False, sheet_name="excluded_records")
        pd.DataFrame(blank_sku_rows).to_excel(writer, index=False, sheet_name="blank_sku_detail")
        pd.DataFrame(negative_rows).to_excel(writer, index=False, sheet_name="negative_inventory_detail")
        pd.DataFrame(conflict_rows).to_excel(writer, index=False, sheet_name="attribute_conflict_detail")
        pd.DataFrame(scope_rows).to_excel(writer, index=False, sheet_name="unresolved_scope_detail")
        pd.DataFrame(metadata_rows).to_excel(writer, index=False, sheet_name="batch_metadata")
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
    buffer.seek(0)
    content = buffer.getvalue()
    (batch / "数据导入校验报告.xlsx").write_bytes(content)
    (batch / "数据导入校验报告.xlsx").write_bytes(content)
    (ROOT / "data-import-validation-report.xlsx").write_bytes(content)
    return content


export_report = export_report_v2
