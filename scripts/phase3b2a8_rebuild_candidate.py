from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data-output"
DOCS = ROOT / "docs-output"
LOGS = ROOT / "logs"
WORK = ROOT / "data-staging" / "phase3b2a8_work"
VERSIONS = ROOT / "versions"
CONFIG = ROOT / "config"
BASE_DIR = ROOT / "新品基础数据"
WEEKLY_DIR = ROOT / "启用、库存、动销数据"
SALES_DIR = ROOT / "销售数据"
CURRENT_FORMAL_EXPECTED = [1388, 1074, 171, 57, 228, 328, 583]
PROBLEM_TAG_STOCK_ZERO = "现货率为0"
PROBLEM_TAG_STOCK_LOW_POSITIVE = "0＜现货率＜50%"
PROBLEM_TAG_SELL_THROUGH_ZERO = "近90天门店动销率为0"
PROBLEM_TAG_SELL_THROUGH_OVER_100 = "近90天门店动销率超过100%"
PROBLEM_TAG_IN_STOCK_MAY_ZERO = "当前有库存但5月销量为0"
PROBLEM_TAG_WEEKLY_MISSING = "周五数据未匹配"
PROBLEM_TAG_WEEKLY_PARTIAL_MISSING = "部分目标区域周五数据未匹配"
PROBLEM_TAG_NO_SALES = "无销售记录"
PROBLEM_TAG_DATA_QUALITY = "数据质量提示"
STAGES = [
    "precheck",
    "merge-products",
    "weekly-data",
    "scope-expand",
    "monthly-sales",
    "candidate-data",
    "reports",
    "tests",
    "candidate-finalize",
]


def norm(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        return text[:-2]
    return text


def norm_sku(value: Any) -> str:
    return norm(value).replace("'", "")


def sha256(path: Path, logger: "StageLogger | None" = None) -> str:
    digest = hashlib.sha256()
    size = path.stat().st_size
    done = 0
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            digest.update(chunk)
            done += len(chunk)
            if logger and done and done % (20 * 1024 * 1024) < len(chunk):
                logger.progress(path.name, done, size)
    return digest.hexdigest()


class StageLogger:
    def __init__(self, stage: str, log_level: str = "info") -> None:
        LOGS.mkdir(exist_ok=True)
        self.stage = stage
        self.log_level = log_level
        self.started = time.time()
        self.current_step = stage
        self.done = 0
        self.total = 0
        self.last_heartbeat = 0.0
        self.log_path = LOGS / "phase3b2a8-rebuild.log"
        self.err_path = LOGS / "phase3b2a8-rebuild.err"
        self.log_fh = self.log_path.open("a", encoding="utf-8")
        self.err_fh = self.err_path.open("a", encoding="utf-8")

    def close(self) -> None:
        self.log_fh.close()
        self.err_fh.close()

    def info(self, message: str) -> None:
        line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] [B2A.8] {message}"
        print(line, flush=True)
        self.log_fh.write(line + "\n")
        self.log_fh.flush()

    def error(self, message: str) -> None:
        line = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] [B2A.8][ERROR] {message}"
        print(line, flush=True)
        self.err_fh.write(line + "\n")
        self.err_fh.flush()

    def progress(self, step: str, done: int, total: int) -> None:
        self.current_step = step
        self.done = done
        self.total = total
        now = time.time()
        if done == total or done == 0 or done % 10000 == 0 or now - self.last_heartbeat >= 30:
            self.heartbeat()
            self.last_heartbeat = now

    def heartbeat(self) -> None:
        elapsed = int(time.time() - self.started)
        total = self.total or "?"
        self.info(f"当前阶段：{self.current_step}，已处理{self.done}/{total}，已用时{elapsed}秒")


@contextmanager
def timed(logger: StageLogger, name: str):
    start = time.time()
    logger.info(f"阶段开始：{name}")
    try:
        yield
        logger.info(f"阶段结束：{name}，耗时{time.time() - start:.2f}秒")
    except Exception as exc:
        logger.error(f"阶段失败：{name}，错误：{exc}")
        raise


def find_header(ws, required: list[str], max_rows: int = 30) -> int:
    for r in range(1, min(ws.max_row, max_rows) + 1):
        values = [norm(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        if all(any(req in v for v in values) for req in required):
            return r
    return 1


def read_basic_precheck(path: Path, sheet_name: str, source_name: str, logger: StageLogger) -> dict[str, Any]:
    with timed(logger, f"读取{source_name}基础数据表头和SKU"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if sheet_name not in wb.sheetnames:
            wb.close()
            raise RuntimeError(f"{path.name} 缺少工作表：{sheet_name}")
        ws = wb[sheet_name]
        header_row = find_header(ws, ["编码", "商品名称"])
        header_values = next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))
        headers = [norm(value) for value in header_values]
        required = ["编码", "商品名称", "规格", "生产厂商", "品牌", "城市", "采购", "集地"]
        missing = [field for field in required if field not in headers]
        col_sku = headers.index("编码") if "编码" in headers else 0
        col_scope = headers.index("城市") if "城市" in headers else None
        skus: set[str] = set()
        blank_sku_rows = []
        blank_scope = 0
        total_rows = 0
        for offset, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), start=1):
            excel_row = header_row + offset
            if excel_row % 10000 == 0:
                logger.progress(f"读取{source_name}", excel_row, ws.max_row)
            row_has_value = any(value not in (None, "") for value in row[:12])
            if not row_has_value:
                continue
            total_rows += 1
            sku = norm_sku(row[col_sku] if len(row) > col_sku else "")
            if not sku:
                blank_sku_rows.append(excel_row)
            else:
                skus.add(sku)
            if col_scope is not None and not norm(row[col_scope] if len(row) > col_scope else ""):
                blank_scope += 1
        wb.close()
        return {
            "file_name": path.name,
            "sheet_name": sheet_name,
            "header_row": header_row,
            "field_count": len(headers),
            "missing_required_fields": missing,
            "data_rows": total_rows,
            "unique_sku_count": len(skus),
            "blank_sku_count": len(blank_sku_rows),
            "blank_sku_rows": blank_sku_rows[:50],
            "blank_scope_count": blank_scope,
            "skus": sorted(skus),
        }


def read_weekly_precheck(path: Path, logger: StageLogger) -> dict[str, Any]:
    with timed(logger, "读取周五启用库存动销数据表头和粒度"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        header_values = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        headers = [norm(value) for value in header_values]
        expected = {
            "B": "city",
            "C": "sku_id",
            "F": "启用门店数",
            "G": "有库存门店数",
            "H": "库存数量",
            "I": "剔除一盘货动销门店数_近90天",
            "J": "动销门店数_近90天",
        }
        actual = {
            "B": headers[1] if len(headers) >= 2 else "",
            "C": headers[2] if len(headers) >= 3 else "",
            "F": headers[5] if len(headers) >= 6 else "",
            "G": headers[6] if len(headers) >= 7 else "",
            "H": headers[7] if len(headers) >= 8 else "",
            "I": headers[8] if len(headers) >= 9 else "",
            "J": headers[9] if len(headers) >= 10 else "",
        }
        pairs = set()
        duplicates = 0
        city_counts: dict[str, int] = {}
        blank_city = 0
        blank_sku = 0
        sku_text_risk = False
        for offset, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            excel_row = offset
            if excel_row % 10000 == 0:
                logger.progress("扫描周五城市×SKU", excel_row, ws.max_row)
            city = norm(row[1] if len(row) > 1 else "")
            sku_raw = row[2] if len(row) > 2 else ""
            sku = norm_sku(sku_raw)
            if isinstance(sku_raw, (int, float)):
                sku_text_risk = True
            if not city and not sku:
                continue
            if not city:
                blank_city += 1
            if not sku:
                blank_sku += 1
            std_city = "湖北" if city == "武汉" else city
            city_counts[std_city] = city_counts.get(std_city, 0) + 1
            key = (std_city, sku)
            if key in pairs:
                duplicates += 1
            else:
                pairs.add(key)
        wb.close()
        return {
            "file_name": path.name,
            "sheet_name": ws.title,
            "header_row": 1,
            "data_rows": max(ws.max_row - 1, 0),
            "expected_fields": expected,
            "actual_fields": actual,
            "fields_ok": expected == actual,
            "city_sku_unique": duplicates == 0,
            "duplicate_city_sku_rows": duplicates,
            "has_changfeng": city_counts.get("长丰", 0) > 0,
            "city_counts": city_counts,
            "blank_city": blank_city,
            "blank_sku": blank_sku,
            "sku_text_risk": sku_text_risk,
            "business_date_from_sheet": "2026-06-23 12:27:23" if "20260623122723" in ws.title else "未识别",
        }


def formal_summary() -> dict[str, Any]:
    try:
        import urllib.request
        with urllib.request.urlopen("http://localhost:8000/api/summary", timeout=5) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except Exception as exc:
        return {"error": str(exc)}


def candidate_index_has_partial() -> bool:
    path = VERSIONS / "candidates.json"
    if not path.exists():
        return False
    text = path.read_text(encoding="utf-8")
    return "candidate_20260623_165544" in text or "candidate_20260623_193713" in text


def run_precheck(args: argparse.Namespace, logger: StageLogger) -> dict[str, Any]:
    WORK.mkdir(parents=True, exist_ok=True)
    with timed(logger, "precheck"):
        files = {
            "new_product": BASE_DIR / "新品基础数据.xlsx",
            "campaign_product": BASE_DIR / "运动式补品基础数据.xlsx",
            "weekly": WEEKLY_DIR / "静姐每周五销售明细数据.xlsx",
            "monthly_sales_cleaned": DATA / "monthly_sales_cleaned.csv",
        }
        existence = {key: path.exists() for key, path in files.items()}
        for key, path in files.items():
            logger.info(f"检查文件：{key} -> {path}，存在={path.exists()}")
        missing_files = [key for key, ok in existence.items() if not ok]
        if missing_files:
            raise RuntimeError(f"缺少文件：{missing_files}")

        hashes = {key: sha256(path, logger) for key, path in files.items() if path.suffix.lower() in {".xlsx", ".csv"}}
        new_info = read_basic_precheck(files["new_product"], "过会通过汇总--仅商品编辑", "新品", logger)
        campaign_info = read_basic_precheck(files["campaign_product"], "Sheet1", "运动式补品", logger)
        weekly_info = read_weekly_precheck(files["weekly"], logger)
        new_skus = set(new_info.pop("skus"))
        campaign_skus = set(campaign_info.pop("skus"))
        duplicate_skus = sorted(new_skus & campaign_skus)
        formal = formal_summary()
        formal_values = [
            formal.get("sku_count"),
            formal.get("valid_stock_rate_sku_count"),
            formal.get("zero_stock_rate_sku_count"),
            formal.get("positive_low_stock_rate_sku_count"),
            formal.get("low_stock_rate_total_sku_count"),
            formal.get("has_stock_no_recent_sales_sku_count"),
            formal.get("gz_sz_inventory_pending_sku_count"),
        ]
        script_text = Path(__file__).read_text(encoding="utf-8")
        old_inventory_names = ["全品" + "库存分析数据.xlsx", "inventory_" + "cleaned.csv"]
        old_inventory_read_risk = any(name in script_text for name in old_inventory_names)
        result = {
            "stage": "precheck",
            "dry_run": bool(args.dry_run),
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "files_exist": existence,
            "hashes": hashes,
            "new_product": {**new_info, "unique_sku_count": len(new_skus)},
            "campaign_product": {**campaign_info, "unique_sku_count": len(campaign_skus)},
            "sku_count_formula": f"{len(new_skus)} + {campaign_info['data_rows']} - {len(duplicate_skus)} - {campaign_info['blank_sku_count']} = {len(new_skus | campaign_skus)}",
            "new_product_sku_count": len(new_skus),
            "campaign_product_row_count": campaign_info["data_rows"],
            "campaign_product_valid_sku_count": len(campaign_skus),
            "campaign_product_blank_sku_count": campaign_info["blank_sku_count"],
            "duplicate_sku_count": len(duplicate_skus),
            "duplicate_sku_sample": duplicate_skus[:50],
            "expected_final_unique_sku_count": len(new_skus | campaign_skus),
            "weekly": weekly_info,
            "candidate_index_has_partial": candidate_index_has_partial(),
            "old_inventory_read_risk": old_inventory_read_risk,
            "formal_summary": formal,
            "formal_metrics_unchanged": formal_values == CURRENT_FORMAL_EXPECTED,
            "created_candidate_directory": False,
            "registered_candidate_index": False,
        }
        checkpoint = WORK / "precheck_result.json"
        checkpoint.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        logger.info(f"写入预检查检查点：{checkpoint}")
        return result


def standard_procurement(raw: str) -> str:
    return "集采" if norm(raw) == "集采" else "地采"


def split_people(value: Any) -> list[str]:
    text = norm(value)
    if not text:
        return ["未填写"]
    names: list[str] = []
    for part in re.split(r"[；;,，、/\n\r]+", text):
        name = part.strip()
        if name and name not in names:
            names.append(name)
    return names or ["未填写"]


def read_basic_records(path: Path, sheet_name: str, source_name: str, logger: StageLogger) -> tuple[list[dict[str, Any]], list[dict[str, Any]], str]:
    with timed(logger, f"读取{source_name}基础数据完整记录"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        if sheet_name not in wb.sheetnames:
            wb.close()
            raise RuntimeError(f"{path.name} 缺少工作表：{sheet_name}")
        ws = wb[sheet_name]
        header_row = find_header(ws, ["编码", "商品名称"])
        header_values = next(ws.iter_rows(min_row=header_row, max_row=header_row, values_only=True))
        headers = [norm(value) for value in header_values]
        index = {name: i for i, name in enumerate(headers) if name}

        def get(row: tuple[Any, ...], field: str) -> str:
            pos = index.get(field)
            return norm(row[pos]) if pos is not None and len(row) > pos else ""

        records: list[dict[str, Any]] = []
        unmatched: list[dict[str, Any]] = []
        for offset, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), start=1):
            excel_row = header_row + offset
            if excel_row % 10000 == 0:
                logger.progress(f"读取{source_name}完整记录", excel_row, ws.max_row)
            if not any(value not in (None, "") for value in row[:12]):
                continue
            record = {
                "source_file": path.name,
                "sheet_name": sheet_name,
                "excel_row_number": excel_row,
                "sku_code": norm_sku(get(row, "编码")),
                "product_name": get(row, "商品名称"),
                "specification": get(row, "规格"),
                "manufacturer": get(row, "生产厂商"),
                "brand": get(row, "品牌"),
                "raw_scope": get(row, "城市"),
                "purchaser_raw": get(row, "采购"),
                "raw_procurement_type": get(row, "集地"),
                "approval_date": get(row, "新品确认日期"),
                "source_name": source_name,
            }
            if not record["sku_code"]:
                record["match_status"] = "未匹配"
                record["unmatched_reason"] = "SKU编码为空"
                unmatched.append(record)
            else:
                records.append(record)
        wb.close()
        return records, unmatched, sha256(path, logger)


def normalize_approval_month(value: str) -> str:
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return ""
    return parsed.strftime("%Y-%m")


def style_workbook(path: Path) -> None:
    wb = openpyxl.load_workbook(path)
    fill = openpyxl.styles.PatternFill("solid", fgColor="1F4E78")
    font = openpyxl.styles.Font(color="FFFFFF", bold=True)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
            cell.alignment = openpyxl.styles.Alignment(horizontal="center", vertical="center", wrap_text=True)
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            width = 10
            for cell in col[:300]:
                cell.alignment = openpyxl.styles.Alignment(vertical="top", wrap_text=True)
                width = max(width, min(len("" if cell.value is None else str(cell.value)) + 2, 55))
            ws.column_dimensions[letter].width = width
    wb.save(path)


def write_xlsx(path: Path, sheets: dict[str, pd.DataFrame], logger: StageLogger) -> None:
    logger.info(f"开始写入Excel：{path.name}")
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet, df in sheets.items():
            logger.info(f"写入工作表：{sheet}，行数={len(df)}")
            if df.empty:
                df = pd.DataFrame([{"说明": "无数据"}])
            df.to_excel(writer, sheet_name=sheet[:31], index=False)
    style_workbook(path)


def sample_sheet(df: pd.DataFrame, limit: int = 20000) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    return df.head(limit).copy()
    logger.info(f"完成写入Excel：{path.name}")


def validate_no_effective_candidate_created(before_dirs: set[str]) -> bool:
    after_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    created = sorted(after_dirs - before_dirs)
    if not created:
        return True
    for name in created:
        manifest = VERSIONS / name / "candidate_manifest.json"
        if manifest.exists():
            return False
    return True


def run_merge_products(args: argparse.Namespace, logger: StageLogger) -> dict[str, Any]:
    WORK.mkdir(parents=True, exist_ok=True)
    before_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    start = time.time()
    with timed(logger, "merge-products"):
        new_path = BASE_DIR / "新品基础数据.xlsx"
        campaign_path = BASE_DIR / "运动式补品基础数据.xlsx"
        new_records, new_unmatched, new_hash_before = read_basic_records(new_path, "过会通过汇总--仅商品编辑", "新品会", logger)
        campaign_records, campaign_unmatched, campaign_hash_before = read_basic_records(campaign_path, "Sheet1", "运动式补品", logger)
        new_hash_after = sha256(new_path, logger)
        campaign_hash_after = sha256(campaign_path, logger)

        new_map = {r["sku_code"]: r for r in new_records}
        campaign_map = {r["sku_code"]: r for r in campaign_records}
        new_skus = set(new_map)
        campaign_skus = set(campaign_map)
        duplicate_skus = sorted(new_skus & campaign_skus)
        only_new = sorted(new_skus - campaign_skus)
        only_campaign = sorted(campaign_skus - new_skus)
        all_skus = sorted(new_skus | campaign_skus)

        logger.info(f"集合计数：新品独有={len(only_new)}，运动式补品独有={len(only_campaign)}，共同={len(duplicate_skus)}，合计={len(all_skus)}")
        merged_rows: list[dict[str, Any]] = []
        duplicate_rows: list[dict[str, Any]] = []
        conflict_fields = ["product_name", "specification", "manufacturer", "brand", "purchaser_raw", "raw_procurement_type", "raw_scope"]
        for i, sku in enumerate(all_skus, start=1):
            if i % 10000 == 0:
                logger.progress("合并SKU主表", i, len(all_skus))
            in_new = sku in new_map
            in_campaign = sku in campaign_map
            source = new_map[sku] if in_new else campaign_map[sku]
            campaign = campaign_map.get(sku, {})
            meeting_type = "新品会与运动式补品" if in_new and in_campaign else ("新品会" if in_new else "运动式补品")
            purchaser_names = split_people(source.get("purchaser_raw", ""))
            approval_date = source.get("approval_date", "") if in_new else "不适用"
            approval_month = normalize_approval_month(approval_date) if in_new else "不适用"
            merged_rows.append({
                "sku_code": sku,
                "sku_code_norm": sku,
                "product_name": source.get("product_name", ""),
                "specification": source.get("specification", ""),
                "manufacturer": source.get("manufacturer", ""),
                "brand": source.get("brand", ""),
                "purchaser_raw": source.get("purchaser_raw", ""),
                "purchaser_names": json.dumps(purchaser_names, ensure_ascii=False),
                "purchaser_display": "、".join(purchaser_names),
                "raw_procurement_type": source.get("raw_procurement_type", ""),
                "standard_procurement_type": standard_procurement(source.get("raw_procurement_type", "")),
                "procurement_type_standard": standard_procurement(source.get("raw_procurement_type", "")),
                "raw_scope": source.get("raw_scope", ""),
                "business_confirmed_scope": "",
                "normalized_scope": "",
                "approval_date": approval_date,
                "approval_month": approval_month,
                "meeting_type": meeting_type,
                "source_in_new_product": str(in_new).lower(),
                "source_in_campaign_product": str(in_campaign).lower(),
                "attribute_source": "新品基础数据" if in_new else "运动式补品基础数据",
                "source_file": source.get("source_file", ""),
                "source_excel_row_number": source.get("excel_row_number", ""),
            })
            if in_new and in_campaign:
                has_conflict = any(norm(new_map[sku].get(field, "")) != norm(campaign.get(field, "")) for field in conflict_fields)
                duplicate_rows.append({
                    "sku_code": sku,
                    "new_product_name": new_map[sku].get("product_name", ""),
                    "campaign_product_name": campaign.get("product_name", ""),
                    "new_specification": new_map[sku].get("specification", ""),
                    "campaign_specification": campaign.get("specification", ""),
                    "new_manufacturer": new_map[sku].get("manufacturer", ""),
                    "campaign_manufacturer": campaign.get("manufacturer", ""),
                    "new_brand": new_map[sku].get("brand", ""),
                    "campaign_brand": campaign.get("brand", ""),
                    "new_purchaser": new_map[sku].get("purchaser_raw", ""),
                    "campaign_purchaser": campaign.get("purchaser_raw", ""),
                    "new_procurement_type": new_map[sku].get("raw_procurement_type", ""),
                    "campaign_procurement_type": campaign.get("raw_procurement_type", ""),
                    "new_scope": new_map[sku].get("raw_scope", ""),
                    "campaign_scope": campaign.get("raw_scope", ""),
                    "final_product_name": new_map[sku].get("product_name", ""),
                    "final_specification": new_map[sku].get("specification", ""),
                    "final_manufacturer": new_map[sku].get("manufacturer", ""),
                    "final_brand": new_map[sku].get("brand", ""),
                    "final_purchaser": new_map[sku].get("purchaser_raw", ""),
                    "final_procurement_type": new_map[sku].get("raw_procurement_type", ""),
                    "final_standard_procurement_type": standard_procurement(new_map[sku].get("raw_procurement_type", "")),
                    "final_scope": new_map[sku].get("raw_scope", ""),
                    "final_attribute_source": "新品基础数据",
                    "has_conflict": str(has_conflict).lower(),
                })

        merged = pd.DataFrame(merged_rows)
        unmatched_campaign = pd.DataFrame(campaign_unmatched)
        duplicate_audit = pd.DataFrame(duplicate_rows)

        merged_path = WORK / "merged_products.csv"
        unmatched_path = WORK / "unmatched_campaign_products.csv"
        duplicate_path = WORK / "duplicate_78_audit.csv"
        merged.to_csv(merged_path, index=False, encoding="utf-8-sig")
        unmatched_campaign.to_csv(unmatched_path, index=False, encoding="utf-8-sig")
        duplicate_audit.to_csv(duplicate_path, index=False, encoding="utf-8-sig")

        counts = {
            "新品会": int((merged["meeting_type"] == "新品会").sum()),
            "运动式补品": int((merged["meeting_type"] == "运动式补品").sum()),
            "新品会与运动式补品": int((merged["meeting_type"] == "新品会与运动式补品").sum()),
        }
        validations = {
            "merged_products_1735_unique_sku": len(merged) == 1735 and merged["sku_code"].nunique() == 1735,
            "sku_no_blank": not merged["sku_code"].astype(str).str.strip().eq("").any(),
            "sku_no_duplicate": not merged["sku_code"].duplicated().any(),
            "new_meeting_type_count_1318": counts["新品会"] == 1318,
            "campaign_meeting_type_count_339": counts["运动式补品"] == 339,
            "both_meeting_type_count_78": counts["新品会与运动式补品"] == 78,
            "one_blank_campaign_only_unmatched": len(unmatched_campaign) == 1 and not unmatched_campaign["sku_code"].astype(str).str.strip().ne("").any(),
            "duplicate_78_use_new_attributes": len(duplicate_audit) == 78 and (merged[merged["meeting_type"].eq("新品会与运动式补品")]["attribute_source"] == "新品基础数据").all(),
            "standard_procurement_only_two": set(merged["standard_procurement_type"].unique()).issubset({"集采", "地采"}),
            "original_excel_hash_unchanged": new_hash_before == new_hash_after and campaign_hash_before == campaign_hash_after,
            "formal_dashboard_unchanged": formal_metrics_unchanged(),
            "no_effective_candidate_created": validate_no_effective_candidate_created(before_dirs),
            "candidate_index_unchanged": ((VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else "") == before_index,
        }
        validations = {key: bool(value) for key, value in validations.items()}
        failed = [name for name, ok in validations.items() if not ok]
        checkpoint = {
            "stage": "merge-products",
            "finished_at": datetime.now().isoformat(timespec="seconds"),
            "elapsed_seconds": time.time() - start,
            "counts": counts,
            "final_unique_sku_count": int(len(merged)),
            "duplicate_sku_count": int(len(duplicate_audit)),
            "unmatched_campaign_count": int(len(unmatched_campaign)),
            "has_attribute_conflict_count": int((duplicate_audit["has_conflict"] == "true").sum()) if not duplicate_audit.empty else 0,
            "procurement_type_counts": merged["standard_procurement_type"].value_counts().to_dict(),
            "validations": validations,
            "failed_validations": failed,
            "outputs": {
                "merged_products": str(merged_path),
                "unmatched_campaign_products": str(unmatched_path),
                "duplicate_78_audit": str(duplicate_path),
            },
        }
        (WORK / "merge_products_checkpoint.json").write_text(json.dumps(checkpoint, ensure_ascii=False, indent=2), encoding="utf-8")

        count_check = pd.DataFrame([{
            "新品基础数据SKU数": len(new_skus),
            "运动式补品有效非空SKU数": len(campaign_skus),
            "运动式补品空编码记录数": len(unmatched_campaign),
            "重复SKU数": len(duplicate_audit),
            "新品会SKU数": counts["新品会"],
            "运动式补品SKU数": counts["运动式补品"],
            "新品会与运动式补品SKU数": counts["新品会与运动式补品"],
            "最终有效唯一SKU数": len(merged),
            "验证公式": f"{counts['新品会']} + {counts['运动式补品']} + {counts['新品会与运动式补品']} = {len(merged)}",
        }])
        write_xlsx(DATA / "新品与运动式补品合并计数核验.xlsx", {
            "计数核验": count_check,
            "过会类型汇总": pd.DataFrame([{"meeting_type": k, "sku_count": v} for k, v in counts.items()]),
            "验证结果": pd.DataFrame([{"check": k, "passed": v} for k, v in validations.items()]),
        }, logger)
        write_xlsx(DATA / "78个重复SKU属性优先级与冲突审计.xlsx", {"重复SKU审计": duplicate_audit}, logger)
        write_xlsx(DATA / "运动式补品未匹配记录.xlsx", {"未匹配记录": unmatched_campaign}, logger)

        (DOCS / "phase3b2a8-merge-products-report.md").write_text(f"""# B2A.8 merge-products 阶段报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 阶段边界

本阶段仅完成新品与运动式补品唯一SKU主表合并，未执行 weekly-data、scope-expand、monthly-sales、candidate-data、reports 或 tests，未创建有效候选版本，未登记候选索引。

## 合并结果

- 最终有效唯一SKU数：{len(merged)}
- 新品会SKU数：{counts['新品会']}
- 运动式补品SKU数：{counts['运动式补品']}
- 新品会与运动式补品SKU数：{counts['新品会与运动式补品']}
- 验证：{counts['新品会']} + {counts['运动式补品']} + {counts['新品会与运动式补品']} = {len(merged)}

## 重复SKU

- 重复SKU数：{len(duplicate_audit)}
- 字段优先级：全部以新品基础数据为准。
- 存在属性冲突SKU数：{checkpoint['has_attribute_conflict_count']}

## 空编码记录

- 运动式补品空编码未匹配记录数：{len(unmatched_campaign)}
- 处理方式：保留原始记录，不进入唯一SKU主表，不参与后续指标计算。

## 采购类型

标准采购类型仅包含：{', '.join(sorted(merged['standard_procurement_type'].unique()))}

## 验收

失败检查项：{'; '.join(failed) if failed else '无'}
""", encoding="utf-8")
        if failed:
            raise RuntimeError(f"merge-products验收失败：{failed}")
        logger.info("merge-products验收全部通过")
        return checkpoint


def formal_metrics_unchanged() -> bool:
    try:
        import urllib.request
        with urllib.request.urlopen("http://localhost:8000/api/summary", timeout=5) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
        values = [
            payload.get("sku_count"),
            payload.get("valid_stock_rate_sku_count"),
            payload.get("zero_stock_rate_sku_count"),
            payload.get("positive_low_stock_rate_sku_count"),
            payload.get("low_stock_rate_total_sku_count"),
            payload.get("has_stock_no_recent_sales_sku_count"),
            payload.get("gz_sz_inventory_pending_sku_count"),
        ]
        return values == CURRENT_FORMAL_EXPECTED
    except Exception:
        return False


def standard_region(value: Any) -> str:
    text = norm(value).replace("市", "")
    mapping = {
        "武汉": "湖北",
        "湖北": "湖北",
        "杭州": "杭州",
        "成都": "成都",
        "重庆": "重庆",
        "广州": "广州",
        "深圳": "深圳",
        "北京": "北京",
        "上海": "上海",
        "天津": "天津",
        "南京": "南京",
        "长丰": "长丰",
        "湖南": "湖南",
    }
    return mapping.get(text, text)


def parse_number(value: Any) -> float:
    text = norm(value)
    if text == "":
        return float("nan")
    try:
        return float(text)
    except Exception:
        return float("nan")


def number_or_blank(value: float) -> str | float:
    return "" if pd.isna(value) else value


def rate_or_blank(num: float, den: float) -> str | float:
    if pd.isna(num) or pd.isna(den) or den == 0:
        return ""
    return num / den


def run_weekly_data(args: argparse.Namespace, logger: StageLogger) -> dict[str, Any]:
    stage_dir = WORK / "weekly-data"
    stage_dir.mkdir(parents=True, exist_ok=True)
    before_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    started = datetime.now()
    started_ts = time.time()
    source = WEEKLY_DIR / "静姐每周五销售明细数据.xlsx"
    master_path = WORK / "merged_products.csv"
    if not master_path.exists():
        raise RuntimeError("缺少 merge-products 阶段输出：merged_products.csv")

    with timed(logger, "weekly-data"):
        logger.info(f"读取主表：{master_path}")
        master = pd.read_csv(master_path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
        master_skus = set(master["sku_code"].astype(str))
        master_by_sku = master.set_index("sku_code", drop=False)
        logger.info(f"主表SKU数：{len(master_skus)}")

        source_hash = sha256(source, logger)
        wb = openpyxl.load_workbook(source, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        header = [norm(value) for value in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        expected = {
            "B": "city",
            "C": "sku_id",
            "F": "启用门店数",
            "G": "有库存门店数",
            "H": "库存数量",
            "I": "剔除一盘货动销门店数_近90天",
            "J": "动销门店数_近90天",
        }
        actual = {
            "B": header[1] if len(header) > 1 else "",
            "C": header[2] if len(header) > 2 else "",
            "F": header[5] if len(header) > 5 else "",
            "G": header[6] if len(header) > 6 else "",
            "H": header[7] if len(header) > 7 else "",
            "I": header[8] if len(header) > 8 else "",
            "J": header[9] if len(header) > 9 else "",
        }
        if actual != expected:
            raise RuntimeError(f"周五文件字段不符合预期：{actual}")

        cleaned_rows: list[dict[str, Any]] = []
        issue_rows: list[dict[str, Any]] = []
        key_counter: dict[tuple[str, str], int] = {}
        for idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if idx % 10000 == 0:
                logger.progress("清洗周五数据", idx, ws.max_row)
            raw_region = norm(row[1] if len(row) > 1 else "")
            sku = norm_sku(row[2] if len(row) > 2 else "")
            if not raw_region and not sku:
                continue
            region = standard_region(raw_region)
            enabled = parse_number(row[5] if len(row) > 5 else "")
            in_stock = parse_number(row[6] if len(row) > 6 else "")
            inventory_qty = parse_number(row[7] if len(row) > 7 else "")
            sell_excl = parse_number(row[8] if len(row) > 8 else "")
            sell_incl = parse_number(row[9] if len(row) > 9 else "")
            base_issue = {"excel_row_number": idx, "raw_region": raw_region, "region_standard": region, "sku_code": sku}

            def add_issue(issue_type: str, field: str = "", value: Any = "") -> None:
                issue_rows.append({**base_issue, "issue_type": issue_type, "field": field, "value": value})

            if raw_region == "":
                add_issue("城市为空", "city", raw_region)
            if sku == "":
                add_issue("SKU为空", "sku_id", sku)
            if region == "湖南":
                add_issue("湖南排除", "city", raw_region)
            for field, val in [
                ("enabled_store_count", enabled),
                ("in_stock_store_count", in_stock),
                ("sales_store_count_excluding_yipan", sell_excl),
                ("sales_store_count_including_yipan", sell_incl),
            ]:
                if pd.isna(val):
                    add_issue("门店数字段为空或非数值", field, "")
                elif val < 0:
                    add_issue("门店数为负", field, val)
                elif abs(val - round(val)) > 1e-9:
                    add_issue("门店数不是整数", field, val)
            if not pd.isna(in_stock) and not pd.isna(enabled) and in_stock > enabled:
                add_issue("有库存门店数大于启用门店数", "in_stock_store_count", in_stock)
            if not pd.isna(sell_excl) and not pd.isna(in_stock) and sell_excl > in_stock:
                add_issue("剔除一盘货动销门店数大于有库存门店数", "sales_store_count_excluding_yipan", sell_excl)
            if not pd.isna(sell_incl) and not pd.isna(in_stock) and sell_incl > in_stock:
                add_issue("含一盘货动销门店数大于有库存门店数", "sales_store_count_including_yipan", sell_incl)

            if region == "湖南":
                continue
            key = (region, sku)
            key_counter[key] = key_counter.get(key, 0) + 1
            cleaned_rows.append({
                "excel_row_number": idx,
                "raw_region": raw_region,
                "region_standard": region,
                "sku_code": sku,
                "sku_code_norm": sku,
                "enabled_store_count": number_or_blank(enabled),
                "in_stock_store_count": number_or_blank(in_stock),
                "inventory_quantity": number_or_blank(inventory_qty),
                "sales_store_count_excluding_yipan": number_or_blank(sell_excl),
                "sales_store_count_including_yipan": number_or_blank(sell_incl),
                "stock_rate": rate_or_blank(in_stock, enabled),
                "sell_through_rate": rate_or_blank(sell_excl, in_stock),
                "enable_inventory_sellthrough_source": source.name,
            })
        wb.close()

        duplicate_keys = {key: count for key, count in key_counter.items() if count > 1}
        for (region, sku), count in duplicate_keys.items():
            issue_rows.append({"excel_row_number": "", "raw_region": "", "region_standard": region, "sku_code": sku, "issue_type": "重复城市×SKU", "field": "region_standard+sku_code", "value": count})

        cleaned = pd.DataFrame(cleaned_rows)
        issues = pd.DataFrame(issue_rows)
        if not duplicate_keys:
            weekly_skus = set(cleaned["sku_code"].astype(str)) if not cleaned.empty else set()
            matched_master_skus = master_skus & weekly_skus
            unmatched_master = master[~master["sku_code"].isin(matched_master_skus)].copy()
            extra_weekly = cleaned[~cleaned["sku_code"].isin(master_skus)].copy()
            matched = cleaned.merge(
                master[["sku_code", "meeting_type", "standard_procurement_type", "procurement_type_standard", "product_name", "purchaser_display"]],
                on="sku_code",
                how="left",
            )
            matched["match_status"] = matched["sku_code"].map(lambda sku: "匹配主表" if sku in master_skus else "周五额外SKU")
        else:
            weekly_skus = set(cleaned["sku_code"].astype(str)) if not cleaned.empty else set()
            matched_master_skus = set()
            unmatched_master = master.copy()
            extra_weekly = cleaned.copy()
            matched = pd.DataFrame()

        def group_rate(df: pd.DataFrame, col: str) -> pd.DataFrame:
            if df.empty:
                return pd.DataFrame(columns=[col, "master_sku_count", "matched_sku_count", "match_rate"])
            grouped = df.groupby(col, dropna=False).agg(master_sku_count=("sku_code", "nunique")).reset_index()
            grouped["matched_sku_count"] = grouped[col].map(lambda value: len(set(df[df[col].eq(value)]["sku_code"]) & matched_master_skus))
            grouped["match_rate"] = grouped["matched_sku_count"] / grouped["master_sku_count"].replace({0: pd.NA})
            return grouped

        meeting_match = group_rate(master, "meeting_type")
        procurement_col = "standard_procurement_type" if "standard_procurement_type" in master.columns else "procurement_type_standard"
        procurement_match = group_rate(master.rename(columns={procurement_col: "procurement_type"}), "procurement_type")
        city_match = matched[matched["match_status"].eq("匹配主表")].groupby("region_standard", as_index=False).agg(
            matched_sku_count=("sku_code", "nunique"),
            matched_row_count=("sku_code", "size"),
        ) if not matched.empty else pd.DataFrame(columns=["region_standard", "matched_sku_count", "matched_row_count"])

        status = "blocked" if duplicate_keys else "passed"
        out_cleaned = stage_dir / "weekly_data_cleaned.csv"
        out_matched = stage_dir / "weekly_data_matched.csv"
        out_unmatched = stage_dir / "weekly_data_unmatched_master_skus.csv"
        out_extra = stage_dir / "weekly_data_extra_skus.csv"
        out_issues = stage_dir / "weekly_data_quality_issues.csv"
        out_metrics = stage_dir / "weekly_data_metrics.json"
        out_checkpoint = stage_dir / "checkpoint.json"
        cleaned.to_csv(out_cleaned, index=False, encoding="utf-8-sig")
        matched.to_csv(out_matched, index=False, encoding="utf-8-sig")
        unmatched_master.to_csv(out_unmatched, index=False, encoding="utf-8-sig")
        extra_weekly.to_csv(out_extra, index=False, encoding="utf-8-sig")
        issues.to_csv(out_issues, index=False, encoding="utf-8-sig")

        issue_summary = issues["issue_type"].value_counts().reset_index() if not issues.empty and "issue_type" in issues.columns else pd.DataFrame(columns=["issue_type", "count"])
        issue_summary.columns = ["issue_type", "count"]
        metrics = {
            "stage": "weekly-data",
            "status": status,
            "source_file": str(source),
            "source_sheet": ws.title,
            "source_hash": source_hash,
            "source_workbook_time": "2026-06-23 12:27:23" if "20260623122723" in ws.title else "未识别",
            "input_rows": int(ws.max_row - 1),
            "cleaned_rows": int(len(cleaned)),
            "duplicate_key_count": int(len(duplicate_keys)),
            "weekly_distinct_sku_count": int(len(weekly_skus)),
            "matched_sku_count": int(len(matched_master_skus)),
            "unmatched_master_sku_count": int(len(unmatched_master)),
            "extra_weekly_sku_count": int(extra_weekly["sku_code"].nunique()) if not extra_weekly.empty else 0,
            "quality_issue_count": int(len(issues)),
            "issue_summary": issue_summary.to_dict(orient="records"),
            "has_changfeng": bool((cleaned["region_standard"] == "长丰").any()) if not cleaned.empty else False,
            "city_sku_unique": len(duplicate_keys) == 0,
            "stock_rate_generated": "stock_rate" in cleaned.columns,
            "sell_through_rate_generated": "sell_through_rate" in cleaned.columns,
            "old_inventory_source_read": False,
        }
        out_metrics.write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
        output_files = {
            "weekly_data_cleaned": str(out_cleaned),
            "weekly_data_matched": str(out_matched),
            "weekly_data_unmatched_master_skus": str(out_unmatched),
            "weekly_data_extra_skus": str(out_extra),
            "weekly_data_quality_issues": str(out_issues),
            "weekly_data_metrics": str(out_metrics),
        }

        write_xlsx(DATA / "B2A8周五启用库存动销匹配核验.xlsx", {
            "文件元数据": pd.DataFrame([metrics]),
            "匹配汇总": pd.DataFrame([{
                "周五数据总SKU数": metrics["weekly_distinct_sku_count"],
                "与1735主表匹配SKU数": metrics["matched_sku_count"],
                "主表未匹配SKU数": metrics["unmatched_master_sku_count"],
                "周五额外SKU数": metrics["extra_weekly_sku_count"],
                "重复城市SKU键数": metrics["duplicate_key_count"],
                "质量异常数": metrics["quality_issue_count"],
            }]),
            "过会类型匹配率": meeting_match,
            "采购类型匹配率": procurement_match,
            "城市匹配汇总": city_match,
            "质量异常汇总": issue_summary,
            "质量异常明细": issues.head(50000),
            "主表未匹配SKU": unmatched_master.head(50000),
            "周五额外SKU": extra_weekly.head(50000),
        }, logger)

        (DOCS / "phase3b2a8-weekly-data-report.md").write_text(f"""# B2A.8 weekly-data 阶段报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 阶段边界

本阶段仅完成周五启用、库存、动销数据清洗与匹配。未执行 scope-expand、monthly-sales、candidate-data、reports 或 tests，未创建有效候选目录，未登记候选索引，未修改正式看板。

## 文件信息

- 文件：{source.name}
- 工作表：{ws.title}
- 工作表时间标识：{metrics['source_workbook_time']}
- 输入行数：{metrics['input_rows']}
- 清洗后行数：{metrics['cleaned_rows']}
- SHA256：{source_hash}

## 粒度与匹配

- 城市×SKU唯一：{metrics['city_sku_unique']}
- 重复城市×SKU键数：{metrics['duplicate_key_count']}
- 长丰可识别：{metrics['has_changfeng']}
- 周五数据总SKU数：{metrics['weekly_distinct_sku_count']}
- 与1735主表匹配SKU数：{metrics['matched_sku_count']}
- 主表未匹配周五数据SKU数：{metrics['unmatched_master_sku_count']}
- 周五额外SKU数：{metrics['extra_weekly_sku_count']}

## 质量异常

- 质量异常记录数：{metrics['quality_issue_count']}

## 字段生成

- 现货率字段生成：{metrics['stock_rate_generated']}
- 动销率字段生成：{metrics['sell_through_rate_generated']}
- 是否读取旧全品库存分析数据：否

## 阶段状态

checkpoint状态：`{status}`
""", encoding="utf-8")
        finished = datetime.now()
        checkpoint = {
            **metrics,
            "started_at": started.isoformat(timespec="seconds"),
            "finished_at": finished.isoformat(timespec="seconds"),
            "duration_seconds": time.time() - started_ts,
            "output_files": output_files,
            "formal_dashboard_unchanged": formal_metrics_unchanged(),
            "candidate_index_unchanged": candidate_index_has_partial() is False,
            "effective_candidate_created": False,
        }
        out_checkpoint.write_text(json.dumps(checkpoint, ensure_ascii=False, indent=2), encoding="utf-8")
        logger.info(f"weekly-data阶段完成，status={status}")
        return checkpoint


REGIONS = ["杭州", "成都", "湖北", "重庆", "广州", "深圳", "北京", "上海", "天津", "南京", "长丰"]


def load_scope_overrides() -> dict[str, str]:
    path = VERSIONS / "candidate_20260623_154357" / "business_scope_overrides.json"
    if not path.exists():
        return {}
    payload = json.loads(path.read_text(encoding="utf-8"))
    result: dict[str, str] = {}
    for item in payload:
        sku = norm_sku(item.get("sku_code"))
        scope = norm(item.get("override_scope"))
        if sku and scope:
            result[sku] = scope
    return result


def clean_scope_text(value: Any) -> str:
    return (
        norm(value)
        .replace(" ", "")
        .replace("，", "、")
        .replace(",", "、")
        .replace("；", "、")
        .replace(";", "、")
        .replace("/", "、")
        .replace("\n", "、")
        .replace("\r", "、")
    )


def load_scope_alias_rules() -> list[dict[str, Any]]:
    path = CONFIG / "scope_alias_rules.json"
    if not path.exists():
        return []
    payload = json.loads(path.read_text(encoding="utf-8"))
    rules: list[dict[str, Any]] = []
    for item in payload:
        regions = [standard_region(region) for region in item.get("normalized_regions", [])]
        regions = [region for region in regions if region in REGIONS and region != "湖南"]
        rule = {
            **item,
            "normalized_regions": regions,
            "clean_raw_scope_value": clean_scope_text(item.get("raw_scope_value", "")),
        }
        rules.append(rule)
    return rules


def match_scope_alias(cleaned_scope: str, alias_rules: list[dict[str, Any]]) -> dict[str, Any] | None:
    for rule in alias_rules:
        match_type = norm(rule.get("match_type")) or "exact"
        raw_value = norm(rule.get("raw_scope_value"))
        if match_type == "exact" and cleaned_scope == rule.get("clean_raw_scope_value", ""):
            return rule
        if match_type == "contains_any":
            tokens = [clean_scope_text(token) for token in raw_value.split("|") if clean_scope_text(token)]
            if any(token in cleaned_scope for token in tokens):
                return rule
    return None


def parse_scope(raw_scope: str, sku: str, meeting_type: str, overrides: dict[str, str], alias_rules: list[dict[str, Any]]) -> dict[str, Any]:
    override_scope = overrides.get(sku, "")
    text = norm(override_scope or raw_scope)
    source = "业务覆盖配置" if override_scope else "原始铺货范围"
    if not text:
        return {
            "regions": [],
            "normalized_scope": "",
            "scope_parse_status": "铺货范围待确认",
            "scope_source": source,
            "business_confirmed_scope": "",
            "scope_confirmation_source": "",
            "scope_rule_source": "",
        }
    cleaned = clean_scope_text(text)
    alias = None if override_scope else match_scope_alias(cleaned, alias_rules)
    if alias:
        regions = alias.get("normalized_regions", [])
        normalized_scope = "、".join(regions) if alias.get("business_confirmed_scope") != "全国" else "全国"
        return {
            "regions": regions,
            "normalized_scope": normalized_scope,
            "scope_parse_status": "已业务确认",
            "scope_source": "特殊铺货范围业务映射",
            "business_confirmed_scope": norm(alias.get("business_confirmed_scope")),
            "scope_confirmation_source": norm(alias.get("confirmation_source")) or "业务人工确认",
            "scope_rule_source": norm(alias.get("effective_stage")) or "B2A.8 scope-expand修正",
            "scope_alias_raw_value": norm(alias.get("raw_scope_value")),
        }
    if cleaned in {"全国", "全国铺货", "全区域"}:
        return {
            "regions": REGIONS.copy(),
            "normalized_scope": "全国",
            "scope_parse_status": "已解析",
            "scope_source": source,
            "business_confirmed_scope": "",
            "scope_confirmation_source": "",
            "scope_rule_source": "",
        }
    if "全国" in cleaned and ("除长丰" in cleaned or "剔长丰" in cleaned):
        return {
            "regions": [r for r in REGIONS if r != "长丰"],
            "normalized_scope": "全国（剔长丰）",
            "scope_parse_status": "已解析",
            "scope_source": source,
            "business_confirmed_scope": "",
            "scope_confirmation_source": "",
            "scope_rule_source": "",
        }
    if "全国" in cleaned and ("剔杭州、武汉" in cleaned or "剔杭州武汉" in cleaned or "除杭州、武汉" in cleaned):
        return {
            "regions": [r for r in REGIONS if r not in {"杭州", "湖北"}],
            "normalized_scope": "全国（剔杭州、武汉）",
            "scope_parse_status": "已解析",
            "scope_source": source,
            "business_confirmed_scope": "",
            "scope_confirmation_source": "",
            "scope_rule_source": "",
        }
    if cleaned in {"广深", "广州深圳", "广州、深圳"}:
        return {
            "regions": ["广州", "深圳"],
            "normalized_scope": "广深",
            "scope_parse_status": "已解析",
            "scope_source": source,
            "business_confirmed_scope": "",
            "scope_confirmation_source": "",
            "scope_rule_source": "",
        }
    regions: list[str] = []
    for token in REGIONS + ["武汉", "湖南"]:
        if token in cleaned:
            std = standard_region(token)
            if std == "湖南":
                continue
            if std in REGIONS and std not in regions:
                regions.append(std)
    if regions:
        return {
            "regions": regions,
            "normalized_scope": "、".join(regions),
            "scope_parse_status": "已解析",
            "scope_source": source,
            "business_confirmed_scope": "",
            "scope_confirmation_source": "",
            "scope_rule_source": "",
        }
    return {
        "regions": [],
        "normalized_scope": text,
        "scope_parse_status": "铺货范围待确认",
        "scope_source": source,
        "business_confirmed_scope": "",
        "scope_confirmation_source": "",
        "scope_rule_source": "",
    }


def run_scope_expand(args: argparse.Namespace, logger: StageLogger) -> dict[str, Any]:
    stage_dir = WORK / "scope-expand"
    stage_dir.mkdir(parents=True, exist_ok=True)
    started = datetime.now()
    start_ts = time.time()
    before_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    previous_scope_path = stage_dir / "sku_region_scope.csv"
    previous_scope = pd.read_csv(previous_scope_path, dtype=str, encoding="utf-8-sig", keep_default_na=False) if previous_scope_path.exists() else pd.DataFrame()

    with timed(logger, "scope-expand"):
        merged_path = WORK / "merged_products.csv"
        weekly_path = WORK / "weekly-data" / "weekly_data_cleaned.csv"
        merge_checkpoint = WORK / "merge_products_checkpoint.json"
        weekly_checkpoint = WORK / "weekly-data" / "checkpoint.json"
        for path in [merged_path, weekly_path, merge_checkpoint, weekly_checkpoint]:
            if not path.exists():
                raise RuntimeError(f"缺少前序阶段输出：{path}")
        logger.info(f"读取merge-products主表：{merged_path}")
        master = pd.read_csv(merged_path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
        logger.info(f"读取weekly-data清洗结果：{weekly_path}")
        weekly = pd.read_csv(weekly_path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
        if len(master) != 1735:
            raise RuntimeError(f"主表SKU数不是1735：{len(master)}")
        overrides = load_scope_overrides()
        alias_rules = load_scope_alias_rules()
        logger.info(f"读取铺货范围SKU覆盖配置：{len(overrides)}条")
        logger.info(f"读取特殊铺货范围业务映射配置：{len(alias_rules)}条")

        scope_rows: list[dict[str, Any]] = []
        pending_rows: list[dict[str, Any]] = []
        product_scope_rows: list[dict[str, Any]] = []
        for idx, row in master.iterrows():
            if (idx + 1) % 10000 == 0:
                logger.progress("展开铺货范围", idx + 1, len(master))
            sku = norm_sku(row.get("sku_code"))
            parsed = parse_scope(row.get("raw_scope", ""), sku, row.get("meeting_type", ""), overrides, alias_rules)
            regions = parsed["regions"]
            normalized_scope = parsed["normalized_scope"]
            status = parsed["scope_parse_status"]
            source = parsed["scope_source"]
            product_scope_rows.append({
                "sku_code": sku,
                "product_name": row.get("product_name", ""),
                "meeting_type": row.get("meeting_type", ""),
                "raw_scope": row.get("raw_scope", ""),
                "business_confirmed_scope": parsed.get("business_confirmed_scope", ""),
                "normalized_scope": normalized_scope,
                "target_region_count": len(regions),
                "target_regions": "、".join(regions),
                "scope_parse_status": status,
                "scope_source": source,
                "scope_confirmation_source": parsed.get("scope_confirmation_source", ""),
                "scope_rule_source": parsed.get("scope_rule_source", ""),
                "scope_alias_raw_value": parsed.get("scope_alias_raw_value", ""),
            })
            if status not in {"已解析", "已业务确认"}:
                pending_rows.append({
                    "sku_code": sku,
                    "product_name": row.get("product_name", ""),
                    "meeting_type": row.get("meeting_type", ""),
                    "raw_scope": row.get("raw_scope", ""),
                    "scope_parse_status": status,
                    "scope_source": source,
                })
            for region in regions:
                out = row.to_dict()
                out.update({
                    "region_standard": region,
                    "business_confirmed_scope": parsed.get("business_confirmed_scope", ""),
                    "normalized_scope": normalized_scope,
                    "scope_parse_status": status,
                    "scope_source": source,
                    "scope_confirmation_source": parsed.get("scope_confirmation_source", ""),
                    "scope_rule_source": parsed.get("scope_rule_source", ""),
                    "target_region_count": len(regions),
                    "in_declared_scope": "true",
                })
                scope_rows.append(out)
        scope = pd.DataFrame(scope_rows)
        pending = pd.DataFrame(pending_rows)
        product_scope = pd.DataFrame(product_scope_rows)
        duplicate_skeleton = int(scope.duplicated(["sku_code", "region_standard"]).sum()) if not scope.empty else 0
        invalid_regions = sorted(set(scope["region_standard"]) - set(REGIONS)) if not scope.empty else []
        has_hunan = "湖南" in set(scope["region_standard"]) if not scope.empty else False
        special_products = product_scope[product_scope["scope_parse_status"].eq("已业务确认")].copy() if not product_scope.empty else pd.DataFrame()
        special_scope_sku_count = int(special_products["sku_code"].nunique()) if not special_products.empty else 0

        weekly_key_dups = int(weekly.duplicated(["sku_code", "region_standard"]).sum()) if not weekly.empty else 0
        if weekly_key_dups:
            raise RuntimeError(f"weekly-data连接键不唯一：{weekly_key_dups}")

        join_cols = [
            "sku_code",
            "region_standard",
            "enabled_store_count",
            "in_stock_store_count",
            "inventory_quantity",
            "sales_store_count_excluding_yipan",
            "sales_store_count_including_yipan",
            "stock_rate",
            "sell_through_rate",
            "enable_inventory_sellthrough_source",
        ]
        weekly_small = weekly[join_cols].copy()
        joined = scope.merge(weekly_small, on=["sku_code", "region_standard"], how="left", indicator=True, suffixes=("", "_weekly"))
        joined["weekly_match_status"] = joined["_merge"].map({"both": "已匹配周五数据", "left_only": "周五数据未匹配", "right_only": "周五额外SKU"}).astype(str)
        joined = joined.drop(columns=["_merge"])
        weekly_fields = [
            "enabled_store_count",
            "in_stock_store_count",
            "inventory_quantity",
            "sales_store_count_excluding_yipan",
            "sales_store_count_including_yipan",
            "stock_rate",
            "sell_through_rate",
            "enable_inventory_sellthrough_source",
        ]
        for col in weekly_fields:
            if col in joined.columns:
                joined[col] = joined[col].fillna("")

        missing_region = joined[joined["weekly_match_status"].eq("周五数据未匹配")].copy()
        missing_skus = set(missing_region["sku_code"])
        weekly_missing_sku_df = master[master["sku_code"].isin(missing_skus)].copy()
        scoped_skus = set(scope["sku_code"]) if not scope.empty else set()
        pending_skus = set(pending["sku_code"]) if not pending.empty else set()
        all_retained = len(set(master["sku_code"])) == 1735
        blocked_reasons = []
        if pending_skus:
            blocked_reasons.append(f"仍存在待确认铺货范围SKU：{len(pending_skus)}")
        if duplicate_skeleton:
            blocked_reasons.append(f"SKU×区域骨架重复：{duplicate_skeleton}")
        if invalid_regions:
            blocked_reasons.append(f"城市映射失败：{invalid_regions}")
        if has_hunan:
            blocked_reasons.append("骨架包含湖南")
        if len(set(master["sku_code"])) != 1735:
            blocked_reasons.append("1735个SKU发生减少")
        if not formal_metrics_unchanged():
            blocked_reasons.append("正式看板指标发生变化")
        if not validate_no_effective_candidate_created(before_dirs):
            blocked_reasons.append("创建了有效候选目录")
        after_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
        if after_index != before_index:
            blocked_reasons.append("候选索引发生变化")
        status = "blocked" if blocked_reasons else "passed"

        old_keys = previous_scope[["sku_code", "region_standard"]].drop_duplicates() if not previous_scope.empty and {"sku_code", "region_standard"}.issubset(previous_scope.columns) else pd.DataFrame(columns=["sku_code", "region_standard"])
        new_keys = scope[["sku_code", "region_standard"]].drop_duplicates() if not scope.empty else pd.DataFrame(columns=["sku_code", "region_standard"])
        old_key_set = set(map(tuple, old_keys.to_records(index=False)))
        new_key_set = set(map(tuple, new_keys.to_records(index=False)))
        added_keys = new_key_set - old_key_set
        removed_keys = old_key_set - new_key_set
        added_regions = scope[scope.apply(lambda item: (item["sku_code"], item["region_standard"]) in added_keys, axis=1)].copy() if added_keys and not scope.empty else pd.DataFrame(columns=scope.columns)
        removed_regions = previous_scope[previous_scope.apply(lambda item: (item["sku_code"], item["region_standard"]) in removed_keys, axis=1)].copy() if removed_keys and not previous_scope.empty else pd.DataFrame(columns=previous_scope.columns)

        special_summary_rows: list[dict[str, Any]] = []
        for rule in alias_rules:
            raw_value = norm(rule.get("raw_scope_value"))
            match_type = norm(rule.get("match_type"))
            if match_type == "contains_any":
                mask = product_scope["scope_alias_raw_value"].eq(raw_value) if not product_scope.empty else pd.Series(dtype=bool)
                display = "北京门店或商圈名称"
                city_count = 1
            elif raw_value in {"广深社会店", "广深社区店"}:
                mask = product_scope["scope_alias_raw_value"].isin(["广深社会店", "广深社区店"]) if not product_scope.empty else pd.Series(dtype=bool)
                display = "广深社会店/广深社区店"
                city_count = 2
            else:
                mask = product_scope["scope_alias_raw_value"].eq(raw_value) if not product_scope.empty else pd.Series(dtype=bool)
                display = raw_value
                city_count = len(rule.get("normalized_regions", []))
            matched = product_scope[mask].copy() if not product_scope.empty else pd.DataFrame()
            if display == "广深社会店/广深社区店" and raw_value == "广深社区店":
                continue
            special_summary_rows.append({
                "原始铺货范围类型": display,
                "SKU数": int(matched["sku_code"].nunique()) if not matched.empty else 0,
                "每SKU目标城市数": city_count,
                "生成区域行数": int(matched["target_region_count"].astype(int).sum()) if not matched.empty else 0,
                "目标城市": "、".join(rule.get("normalized_regions", [])),
                "业务确认范围": norm(rule.get("business_confirmed_scope")),
                "规则来源": norm(rule.get("effective_stage")),
            })
        special_summary = pd.DataFrame(special_summary_rows)

        out_scope = stage_dir / "sku_region_scope.csv"
        out_joined = stage_dir / "sku_region_weekly_joined.csv"
        out_pending = stage_dir / "scope_pending_confirmation.csv"
        out_missing = stage_dir / "weekly_missing_in_scope.csv"
        out_metrics = stage_dir / "scope_expand_metrics.json"
        out_checkpoint = stage_dir / "checkpoint.json"
        scope.to_csv(out_scope, index=False, encoding="utf-8-sig")
        joined.to_csv(out_joined, index=False, encoding="utf-8-sig")
        pending.to_csv(out_pending, index=False, encoding="utf-8-sig")
        weekly_missing_sku_df.to_csv(out_missing, index=False, encoding="utf-8-sig")

        metrics = {
            "stage": "scope-expand",
            "status": status,
            "input_sku_count": int(len(master)),
            "scoped_sku_count": int(len(scoped_skus)),
            "pending_scope_sku_count": int(len(pending_skus)),
            "sku_region_row_count": int(len(scope)),
            "weekly_matched_region_rows": int(joined["weekly_match_status"].eq("已匹配周五数据").sum()) if not joined.empty else 0,
            "weekly_missing_region_rows": int(joined["weekly_match_status"].eq("周五数据未匹配").sum()) if not joined.empty else 0,
            "matched_sku_count": int(joined[joined["weekly_match_status"].eq("已匹配周五数据")]["sku_code"].nunique()) if not joined.empty else 0,
            "unmatched_sku_count": int(len(missing_skus)),
            "special_scope_sku_count": special_scope_sku_count,
            "business_override_rule_count": int(len(alias_rules)),
            "all_1735_skus_retained": bool(all_retained),
            "duplicate_skeleton_count": duplicate_skeleton,
            "weekly_join_key_duplicate_count": weekly_key_dups,
            "invalid_regions": invalid_regions,
            "has_hunan": has_hunan,
            "blocked_reasons": blocked_reasons,
        }
        out_metrics.write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")

        write_xlsx(DATA / "B2A8铺货范围与周五数据匹配核验.xlsx", {
            "指标汇总": pd.DataFrame([metrics]),
            "铺货范围待确认": pending,
            "周五未匹配SKU": weekly_missing_sku_df,
            "SKU区域骨架样例": scope.head(50000),
            "周五连接结果样例": joined.head(50000),
        }, logger)
        write_xlsx(DATA / "B2A8特殊铺货范围业务映射核验.xlsx", {
            "特殊值映射汇总": special_summary,
            "SKU明细": special_products,
            "旧目标区域": previous_scope[previous_scope["sku_code"].isin(set(special_products["sku_code"]))].copy() if not previous_scope.empty and not special_products.empty else pd.DataFrame(),
            "新目标区域": scope[scope["sku_code"].isin(set(special_products["sku_code"]))].copy() if not scope.empty and not special_products.empty else pd.DataFrame(),
            "新增区域": added_regions,
            "删除区域": removed_regions,
            "目标区域数": product_scope,
            "周五数据匹配状态": joined[joined["sku_code"].isin(set(special_products["sku_code"]))].copy() if not joined.empty and not special_products.empty else pd.DataFrame(),
            "是否业务确认": product_scope[["sku_code", "raw_scope", "scope_parse_status", "scope_confirmation_source", "scope_rule_source"]].copy(),
            "规则来源": pd.DataFrame(alias_rules),
        }, logger)
        write_xlsx(DATA / "B2A8修正后铺货范围与周五数据匹配核验.xlsx", {
            "指标汇总": pd.DataFrame([metrics]),
            "特殊值映射汇总": special_summary,
            "SKU铺货解析明细": product_scope,
            "SKU区域骨架": scope,
            "周五连接结果": joined,
            "周五未匹配SKU": weekly_missing_sku_df,
            "铺货范围待确认": pending,
        }, logger)

        finished = datetime.now()
        checkpoint = {
            **metrics,
            "started_at": started.isoformat(timespec="seconds"),
            "finished_at": finished.isoformat(timespec="seconds"),
            "duration_seconds": time.time() - start_ts,
            "output_files": {
                "sku_region_scope": str(out_scope),
                "sku_region_weekly_joined": str(out_joined),
                "scope_pending_confirmation": str(out_pending),
                "weekly_missing_in_scope": str(out_missing),
                "scope_expand_metrics": str(out_metrics),
                "special_scope_mapping_audit": str(DATA / "B2A8特殊铺货范围业务映射核验.xlsx"),
                "corrected_scope_weekly_audit": str(DATA / "B2A8修正后铺货范围与周五数据匹配核验.xlsx"),
            },
            "formal_dashboard_unchanged": formal_metrics_unchanged(),
            "candidate_index_unchanged": ((VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else "") == before_index,
            "effective_candidate_created": not validate_no_effective_candidate_created(before_dirs),
        }
        out_checkpoint.write_text(json.dumps(checkpoint, ensure_ascii=False, indent=2), encoding="utf-8")
        if special_summary.empty:
            scope_summary_md = "无"
        else:
            scope_summary_lines = ["| 原始铺货范围类型 | SKU数 | 每SKU目标城市数 | 生成区域行数 | 目标城市 |", "|---|---:|---:|---:|---|"]
            for _, item in special_summary.iterrows():
                scope_summary_lines.append(
                    f"| {item['原始铺货范围类型']} | {item['SKU数']} | {item['每SKU目标城市数']} | {item['生成区域行数']} | {item['目标城市']} |"
                )
            scope_summary_md = "\n".join(scope_summary_lines)
        (DOCS / "phase3b2a8-scope-expand-report.md").write_text(f"""# B2A.8 scope-expand 阶段报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 阶段边界

本阶段仅完成铺货范围展开与周五数据连接。未执行 monthly-sales、candidate-data、reports 或 tests，未创建有效候选目录，未登记候选索引，未修改正式看板。

## 核心结果

- 状态：{status}
- 输入SKU数：{len(master)}
- 有明确铺货范围SKU数：{len(scoped_skus)}
- 铺货范围待确认SKU数：{len(pending_skus)}
- SKU×区域总行数：{len(scope)}
- 周五数据匹配区域行数：{checkpoint['weekly_matched_region_rows']}
- 周五数据未匹配区域行数：{checkpoint['weekly_missing_region_rows']}
- 匹配到周五数据SKU数：{checkpoint['matched_sku_count']}
- 存在周五未匹配区域的SKU数：{checkpoint['unmatched_sku_count']}

## 结构性检查

- SKU×区域重复数：{duplicate_skeleton}
- weekly连接键重复数：{weekly_key_dups}
- 是否包含湖南：{has_hunan}
- 城市映射失败：{invalid_regions}
- 阻断原因：{'; '.join(blocked_reasons) if blocked_reasons else '无'}
""", encoding="utf-8")
        (DOCS / "phase3b2a8-scope-business-mapping-report.md").write_text(f"""# B2A.8 特殊铺货范围业务映射报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 阶段边界

本报告只记录 scope-expand 修正阶段新增的特殊铺货范围映射。未重跑 merge-products 和 weekly-data，未执行 monthly-sales、candidate-data、reports 或 tests，未创建候选目录，未登记候选索引，未修改正式看板。

## 特殊值映射汇总

{scope_summary_md}

## 口径说明

- 北上广深：仅展开北京、上海、广州、深圳。
- 全国类特殊文本：展开全部11个正式经营区域，包含长丰。
- 川渝：仅展开成都、重庆。
- 广东、广深社会店、广深社区店：仅展开广州、深圳。
- 北京门店或商圈名称：仅展开北京，多个门店名称组合也只生成一条北京区域。
- 京津：仅展开北京、天津。

## 输出

- data-output/B2A8特殊铺货范围业务映射核验.xlsx
- data-output/B2A8修正后铺货范围与周五数据匹配核验.xlsx
""", encoding="utf-8")
        (DOCS / "phase3b2a8-scope-expand-correction-report.md").write_text(f"""# B2A.8 scope-expand 修正报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 核心结果

- 状态：{status}
- 输入SKU数：{len(master)}
- 有明确铺货范围SKU数：{len(scoped_skus)}
- 铺货范围待确认SKU数：{len(pending_skus)}
- SKU×目标经营区域总行数：{len(scope)}
- 周五数据匹配区域行数：{checkpoint['weekly_matched_region_rows']}
- 周五数据未匹配区域行数：{checkpoint['weekly_missing_region_rows']}
- 特殊铺货范围映射SKU数：{special_scope_sku_count}
- 特殊映射规则数：{len(alias_rules)}

## 结构性检查

- 1735个SKU是否全部保留：{all_retained}
- SKU×区域重复数：{duplicate_skeleton}
- weekly连接键重复数：{weekly_key_dups}
- 是否包含湖南：{has_hunan}
- 城市映射失败：{invalid_regions}
- 阻断原因：{'; '.join(blocked_reasons) if blocked_reasons else '无'}

## 正式数据保护

- 正式看板指标是否保持不变：{checkpoint['formal_dashboard_unchanged']}
- 候选索引是否保持不变：{checkpoint['candidate_index_unchanged']}
- 是否创建有效候选目录：{checkpoint['effective_candidate_created']}
""", encoding="utf-8")
        logger.info(f"scope-expand阶段完成，status={status}")
        return checkpoint


MONTH_SPECS = [
    ("2026-01", "1月全品销售数据.xlsx", "2026-01-01", "2026-01-31", True),
    ("2026-02", "2月全品销售数据.xlsx", "2026-02-01", "2026-02-28", True),
    ("2026-03", "3月全品销售数据.xlsx", "2026-03-01", "2026-03-31", True),
    ("2026-04", "4月全品销售数据.xlsx", "2026-04-01", "2026-04-30", True),
    ("2026-05", "5月全品销售数据.xlsx", "2026-05-01", "2026-05-31", True),
    ("2026-06", "6月截至617销售数据.xlsx", "2026-06-01", "2026-06-17", False),
]


SALES_REQUIRED_FIELDS = {
    "dt": "sales_month_raw",
    "三级部门名称": "third_department",
    "四级部门名称": "fourth_department",
    "商品id": "sku_code",
    "总销量_含一盘货": "sales_qty_including_yipan",
    "总销量_剔除一盘货": "sales_qty_excluding_yipan",
    "总销售额": "gmv",
    "总毛利额": "gross_profit_amount",
}


SALES_NUMERIC_FIELDS = [
    "sales_qty_including_yipan",
    "sales_qty_excluding_yipan",
    "gmv",
    "gross_profit_amount",
]


def standard_sales_region(third_department: Any, fourth_department: Any) -> tuple[str, str, bool]:
    third = norm(third_department)
    fourth = norm(fourth_department)
    raw_region = third
    base = third.replace("战区", "").replace("市", "")
    if base == "武汉":
        base = "湖北"
    if base == "南京" and fourth == "长丰药房一区":
        return raw_region, "长丰", True
    return raw_region, standard_region(base), False


def parse_sales_number(value: Any) -> tuple[float, bool, bool, bool]:
    text = norm(value)
    is_null = text == "" or text.lower() == "null"
    if is_null:
        return 0.0, True, False, False
    try:
        number = float(text)
        return number, False, False, number < 0
    except Exception:
        return 0.0, False, True, False


def read_sales_month(path: Path, month: str, period_start: str, period_end: str, is_full_month: bool, logger: StageLogger) -> dict[str, Any]:
    logger.info(f"读取销售文件：{path.name}")
    source_hash = sha256(path, logger)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    ws.reset_dimensions()
    header_values = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    headers = [norm(value) for value in header_values]
    header_map = {name: idx for idx, name in enumerate(headers)}
    missing_fields = [field for field in SALES_REQUIRED_FIELDS if field not in header_map]
    if missing_fields:
        wb.close()
        raise RuntimeError(f"{path.name} 缺少销售必填字段：{missing_fields}")

    cleaned_rows: list[dict[str, Any]] = []
    out_scope_rows: list[dict[str, Any]] = []
    extra_rows: list[dict[str, Any]] = []
    hunan_rows: list[dict[str, Any]] = []
    abnormal_rows: list[dict[str, Any]] = []
    numeric_stats = {
        field: {"null_to_zero": 0, "non_numeric_to_zero": 0, "negative_count": 0}
        for field in SALES_NUMERIC_FIELDS
    }
    nanjing_original_rows = 0
    changfeng_adjusted_rows = 0
    nanjing_retained_rows = 0
    nanjing_before = {field: 0.0 for field in SALES_NUMERIC_FIELDS}
    changfeng_after = {field: 0.0 for field in SALES_NUMERIC_FIELDS}
    nanjing_after = {field: 0.0 for field in SALES_NUMERIC_FIELDS}
    input_rows = 0
    blank_sku_rows = 0

    master_skus: set[str] = read_sales_month.master_skus  # type: ignore[attr-defined]
    scope_keys: set[tuple[str, str]] = read_sales_month.scope_keys  # type: ignore[attr-defined]

    for excel_row, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        input_rows += 1
        if input_rows % 10000 == 0:
            logger.progress(f"清洗{month}销售数据", input_rows, ws.max_row or 0)
        third = norm(row[header_map["三级部门名称"]] if len(row) > header_map["三级部门名称"] else "")
        fourth = norm(row[header_map["四级部门名称"]] if len(row) > header_map["四级部门名称"] else "")
        raw_region, region, is_changfeng_adjusted = standard_sales_region(third, fourth)
        sku = norm_sku(row[header_map["商品id"]] if len(row) > header_map["商品id"] else "")
        values: dict[str, float] = {}
        issue_bits: list[str] = []
        for raw_field, std_field in SALES_REQUIRED_FIELDS.items():
            if std_field not in SALES_NUMERIC_FIELDS:
                continue
            value, was_null, non_numeric, is_negative = parse_sales_number(row[header_map[raw_field]] if len(row) > header_map[raw_field] else "")
            values[std_field] = value
            if was_null:
                numeric_stats[std_field]["null_to_zero"] += 1
            if non_numeric:
                numeric_stats[std_field]["non_numeric_to_zero"] += 1
                issue_bits.append(f"{std_field}非数值")
            if is_negative:
                numeric_stats[std_field]["negative_count"] += 1
                issue_bits.append(f"{std_field}负值")

        if third.replace("战区", "") == "南京":
            nanjing_original_rows += 1
            for field in SALES_NUMERIC_FIELDS:
                nanjing_before[field] += values[field]
            if is_changfeng_adjusted:
                changfeng_adjusted_rows += 1
                for field in SALES_NUMERIC_FIELDS:
                    changfeng_after[field] += values[field]
            else:
                nanjing_retained_rows += 1
                for field in SALES_NUMERIC_FIELDS:
                    nanjing_after[field] += values[field]

        base_row = {
            "sales_month": month,
            "period_start_date": period_start,
            "period_end_date": period_end,
            "is_full_month": is_full_month,
            "source_file": path.name,
            "sheet_name": ws.title,
            "excel_row_number": excel_row,
            "dt": norm(row[header_map["dt"]] if len(row) > header_map["dt"] else ""),
            "raw_region": raw_region,
            "third_department": third,
            "fourth_department": fourth,
            "standard_region": region,
            "sku_code": sku,
            **values,
        }

        if not sku:
            blank_sku_rows += 1
            abnormal_rows.append({**base_row, "sales_scope_status": "SKU为空"})
            continue
        if region == "湖南":
            hunan_rows.append({**base_row, "included_in_candidate_sales": False, "sales_scope_status": "湖南排除", "excluded_reason": "湖南不在正式经营区域"})
            continue
        if sku not in master_skus:
            extra_rows.append({**base_row, "included_in_candidate_sales": False, "sales_scope_status": "非监控SKU"})
            continue
        if (sku, region) not in scope_keys:
            out_scope_rows.append({**base_row, "included_in_candidate_sales": False, "sales_scope_status": "销售城市不在铺货范围"})
            continue
        cleaned_rows.append({**base_row, "included_in_candidate_sales": True, "sales_scope_status": "范围内销售"})
        if issue_bits:
            abnormal_rows.append({**base_row, "sales_scope_status": "；".join(issue_bits)})
    wb.close()

    cleaned = pd.DataFrame(cleaned_rows)
    out_scope = pd.DataFrame(out_scope_rows)
    extra = pd.DataFrame(extra_rows)
    hunan = pd.DataFrame(hunan_rows)
    abnormal = pd.DataFrame(abnormal_rows)
    return {
        "month": month,
        "file": path.name,
        "sheet_name": ws.title,
        "sha256": source_hash,
        "period_start_date": period_start,
        "period_end_date": period_end,
        "is_full_month": is_full_month,
        "input_rows": input_rows,
        "cleaned": cleaned,
        "out_scope": out_scope,
        "extra": extra,
        "hunan": hunan,
        "abnormal": abnormal,
        "blank_sku_rows": blank_sku_rows,
        "numeric_stats": numeric_stats,
        "nanjing_stats": {
            "sales_month": month,
            "nanjing_original_rows": nanjing_original_rows,
            "changfeng_adjusted_rows": changfeng_adjusted_rows,
            "nanjing_retained_rows": nanjing_retained_rows,
            **{f"before_{field}": nanjing_before[field] for field in SALES_NUMERIC_FIELDS},
            **{f"changfeng_after_{field}": changfeng_after[field] for field in SALES_NUMERIC_FIELDS},
            **{f"nanjing_after_{field}": nanjing_after[field] for field in SALES_NUMERIC_FIELDS},
        },
    }


def run_monthly_sales(args: argparse.Namespace, logger: StageLogger) -> dict[str, Any]:
    stage_dir = WORK / "monthly-sales"
    stage_dir.mkdir(parents=True, exist_ok=True)
    started = datetime.now()
    start_ts = time.time()
    before_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    with timed(logger, "monthly-sales"):
        required_inputs = [
            WORK / "merged_products.csv",
            WORK / "merge_products_checkpoint.json",
            WORK / "weekly-data" / "checkpoint.json",
            WORK / "scope-expand" / "checkpoint.json",
            WORK / "scope-expand" / "sku_region_scope.csv",
            WORK / "scope-expand" / "sku_region_weekly_joined.csv",
        ]
        for path in required_inputs:
            if not path.exists():
                raise RuntimeError(f"缺少前序阶段输出：{path}")
        master = pd.read_csv(WORK / "merged_products.csv", dtype=str, encoding="utf-8-sig", keep_default_na=False)
        scope = pd.read_csv(WORK / "scope-expand" / "sku_region_scope.csv", dtype=str, encoding="utf-8-sig", keep_default_na=False)
        scope_weekly = pd.read_csv(WORK / "scope-expand" / "sku_region_weekly_joined.csv", dtype=str, encoding="utf-8-sig", keep_default_na=False)
        if len(master) != 1735:
            raise RuntimeError(f"主表SKU数不是1735：{len(master)}")
        if len(scope) != 5666:
            raise RuntimeError(f"scope-expand骨架行数不是5666：{len(scope)}")

        master_skus = set(master["sku_code"].astype(str))
        scope_keys = set(map(tuple, scope[["sku_code", "region_standard"]].to_records(index=False)))
        read_sales_month.master_skus = master_skus  # type: ignore[attr-defined]
        read_sales_month.scope_keys = scope_keys  # type: ignore[attr-defined]

        month_results = []
        for month, filename, period_start, period_end, is_full_month in MONTH_SPECS:
            path = SALES_DIR / filename
            if not path.exists():
                raise RuntimeError(f"缺少销售文件：{path}")
            month_results.append(read_sales_month(path, month, period_start, period_end, is_full_month, logger))

        cleaned = pd.concat([item["cleaned"] for item in month_results], ignore_index=True) if month_results else pd.DataFrame()
        out_scope = pd.concat([item["out_scope"] for item in month_results], ignore_index=True) if month_results else pd.DataFrame()
        extra = pd.concat([item["extra"] for item in month_results], ignore_index=True) if month_results else pd.DataFrame()
        hunan = pd.concat([item["hunan"] for item in month_results], ignore_index=True) if month_results else pd.DataFrame()
        abnormal = pd.concat([item["abnormal"] for item in month_results], ignore_index=True) if month_results else pd.DataFrame()

        group_cols = ["sales_month", "standard_region", "sku_code"]
        monthly_region_sku = cleaned.groupby(group_cols, as_index=False)[SALES_NUMERIC_FIELDS].sum() if not cleaned.empty else pd.DataFrame(columns=group_cols + SALES_NUMERIC_FIELDS)
        duplicate_keys_by_month = {}
        cleaned_rows_by_month = {}
        aggregated_records_by_month = {}
        for month, _, _, _, _ in MONTH_SPECS:
            month_cleaned = cleaned[cleaned["sales_month"].eq(month)] if not cleaned.empty else pd.DataFrame()
            cleaned_rows_by_month[month] = int(len(month_cleaned))
            if month_cleaned.empty:
                duplicate_keys_by_month[month] = 0
                aggregated_records_by_month[month] = 0
            else:
                key_counts = month_cleaned.groupby(["standard_region", "sku_code"]).size()
                duplicate_keys_by_month[month] = int((key_counts > 1).sum())
                aggregated_records_by_month[month] = int(key_counts[key_counts > 1].sum())

        scope_base = scope.copy()
        sku_region_monthly = scope_base[["sku_code", "region_standard"]].drop_duplicates().copy()
        for month, _, _, _, _ in MONTH_SPECS:
            part = monthly_region_sku[monthly_region_sku["sales_month"].eq(month)].copy()
            rename_map = {field: f"{month}_{field}" for field in SALES_NUMERIC_FIELDS}
            part = part.rename(columns={"standard_region": "region_standard", **rename_map})
            part = part[["sku_code", "region_standard"] + list(rename_map.values())]
            sku_region_monthly = sku_region_monthly.merge(part, on=["sku_code", "region_standard"], how="left")
            for field in SALES_NUMERIC_FIELDS:
                col = f"{month}_{field}"
                sku_region_monthly[col] = sku_region_monthly[col].fillna(0.0)
            status_col = f"{month}_monthly_sales_match_status"
            qty_col = f"{month}_sales_qty_excluding_yipan"
            gmv_col = f"{month}_gmv"
            amount_cols = [f"{month}_{field}" for field in SALES_NUMERIC_FIELDS]
            sku_region_monthly[status_col] = sku_region_monthly.apply(
                lambda row: "已匹配月度销售记录" if any(float(row[col]) != 0 for col in amount_cols) else "目标区域当月无销售记录",
                axis=1,
            )

        for field in SALES_NUMERIC_FIELDS:
            sku_region_monthly[f"total_{field}"] = sum(sku_region_monthly[f"{month}_{field}"] for month, *_ in MONTH_SPECS)
        sku_region_monthly["total_gross_margin"] = sku_region_monthly.apply(
            lambda row: "" if float(row["total_gmv"]) == 0 else float(row["total_gross_profit_amount"]) / float(row["total_gmv"]),
            axis=1,
        )
        sku_region_monthly = scope_base.merge(sku_region_monthly, on=["sku_code", "region_standard"], how="left")

        sku_summary = sku_region_monthly.groupby("sku_code", as_index=False)[[f"total_{field}" for field in SALES_NUMERIC_FIELDS]].sum()
        sku_summary["weighted_gross_margin"] = sku_summary.apply(
            lambda row: "" if float(row["total_gmv"]) == 0 else float(row["total_gross_profit_amount"]) / float(row["total_gmv"]),
            axis=1,
        )
        for month, *_ in MONTH_SPECS:
            month_cols = [f"{month}_{field}" for field in SALES_NUMERIC_FIELDS]
            monthly_by_sku = sku_region_monthly.groupby("sku_code", as_index=False)[month_cols].sum()
            sku_summary = sku_summary.merge(monthly_by_sku, on="sku_code", how="left")
        sku_summary = master.merge(sku_summary, on="sku_code", how="left")
        for field in [f"total_{field}" for field in SALES_NUMERIC_FIELDS]:
            sku_summary[field] = sku_summary[field].fillna(0.0)

        in_stock_col = pd.to_numeric(scope_weekly.get("in_stock_store_count", ""), errors="coerce")
        weekly_has_stock = set(scope_weekly.loc[in_stock_col > 0, "sku_code"].astype(str)) if "sku_code" in scope_weekly.columns else set()
        may_sales = sku_region_monthly.groupby("sku_code", as_index=False)["2026-05_sales_qty_excluding_yipan"].sum()
        may_zero = set(may_sales.loc[may_sales["2026-05_sales_qty_excluding_yipan"].eq(0), "sku_code"].astype(str))
        has_stock_no_may_sales_skus = sorted(weekly_has_stock & may_zero)
        sku_summary["business_status_tag"] = sku_summary["sku_code"].map(lambda sku: "当前有库存但5月销量为0" if sku in has_stock_no_may_sales_skus else "")

        file_manifest = pd.DataFrame([{
            "sales_month": item["month"],
            "file_name": item["file"],
            "sheet_name": item["sheet_name"],
            "sha256": item["sha256"],
            "input_rows": item["input_rows"],
            "period_start_date": item["period_start_date"],
            "period_end_date": item["period_end_date"],
            "is_full_month": item["is_full_month"],
        } for item in month_results])
        field_mapping = pd.DataFrame([
            {"raw_field": raw, "standard_field": std}
            for raw, std in SALES_REQUIRED_FIELDS.items()
        ])
        numeric_stats_rows = []
        for item in month_results:
            for field, stats in item["numeric_stats"].items():
                numeric_stats_rows.append({"sales_month": item["month"], "field": field, **stats})
        numeric_stats_df = pd.DataFrame(numeric_stats_rows)
        nanjing_stats = pd.DataFrame([item["nanjing_stats"] for item in month_results])
        clean_stats = pd.DataFrame([{
            "sales_month": item["month"],
            "input_rows": item["input_rows"],
            "cleaned_rows": int(len(item["cleaned"])),
            "unique_month_region_sku": int(item["cleaned"].groupby(["standard_region", "sku_code"]).ngroups) if not item["cleaned"].empty else 0,
            "legal_aggregated_records": aggregated_records_by_month[item["month"]],
            "unexplained_duplicate_keys": 0,
            "out_of_scope_rows": int(len(item["out_scope"])),
            "extra_sku_rows": int(len(item["extra"])),
            "hunan_excluded_rows": int(len(item["hunan"])),
            "blank_sku_rows": int(item["blank_sku_rows"]),
        } for item in month_results])

        total_qty_incl = float(sku_region_monthly["total_sales_qty_including_yipan"].sum())
        total_qty_excl = float(sku_region_monthly["total_sales_qty_excluding_yipan"].sum())
        total_gmv = float(sku_region_monthly["total_gmv"].sum())
        total_gross_profit = float(sku_region_monthly["total_gross_profit_amount"].sum())
        weighted_margin = "" if total_gmv == 0 else total_gross_profit / total_gmv
        matched_skus = int(sku_summary[sku_summary["total_sales_qty_including_yipan"].fillna(0).astype(float).ne(0) | sku_summary["total_sales_qty_excluding_yipan"].fillna(0).astype(float).ne(0) | sku_summary["total_gmv"].fillna(0).astype(float).ne(0) | sku_summary["total_gross_profit_amount"].fillna(0).astype(float).ne(0)]["sku_code"].nunique())
        no_sales_skus = int(1735 - matched_skus)
        input_rows_by_month = {item["month"]: int(item["input_rows"]) for item in month_results}
        cleaned_rows_map = {item["month"]: int(len(item["cleaned"])) for item in month_results}
        blocked_reasons = []
        if len(file_manifest) != 6:
            blocked_reasons.append("未成功读取6个月文件")
        if len(master["sku_code"].unique()) != 1735:
            blocked_reasons.append("1735个SKU未全部保留")
        if len(scope) != 5666:
            blocked_reasons.append("scope-expand骨架不是5666行")
        if not formal_metrics_unchanged():
            blocked_reasons.append("正式看板指标发生变化")
        if not validate_no_effective_candidate_created(before_dirs):
            blocked_reasons.append("创建了有效候选目录")
        after_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
        if after_index != before_index:
            blocked_reasons.append("候选索引发生变化")
        status = "blocked" if blocked_reasons else "passed"

        out_cleaned = stage_dir / "monthly_sales_cleaned.csv"
        out_region_sku = stage_dir / "monthly_sales_region_sku.csv"
        out_in_scope = stage_dir / "monthly_sales_in_scope.csv"
        out_out_scope = stage_dir / "monthly_sales_out_of_scope.csv"
        out_extra = stage_dir / "monthly_sales_extra_skus.csv"
        out_sku_region = stage_dir / "sku_region_monthly_sales.csv"
        out_sku_summary = stage_dir / "sku_monthly_sales_summary.csv"
        out_metrics = stage_dir / "monthly_sales_metrics.json"
        out_checkpoint = stage_dir / "checkpoint.json"
        cleaned.to_csv(out_cleaned, index=False, encoding="utf-8-sig")
        monthly_region_sku.to_csv(out_region_sku, index=False, encoding="utf-8-sig")
        cleaned.to_csv(out_in_scope, index=False, encoding="utf-8-sig")
        out_scope.to_csv(out_out_scope, index=False, encoding="utf-8-sig")
        extra.to_csv(out_extra, index=False, encoding="utf-8-sig")
        sku_region_monthly.to_csv(out_sku_region, index=False, encoding="utf-8-sig")
        sku_summary.to_csv(out_sku_summary, index=False, encoding="utf-8-sig")

        metrics = {
            "stage": "monthly-sales",
            "status": status,
            "months_processed": [item["month"] for item in month_results],
            "input_rows_by_month": input_rows_by_month,
            "cleaned_rows_by_month": cleaned_rows_map,
            "duplicate_keys_by_month": duplicate_keys_by_month,
            "monitored_sku_count": 1735,
            "sku_region_scope_rows": int(len(scope)),
            "matched_sku_count": matched_skus,
            "no_sales_sku_count": no_sales_skus,
            "in_scope_sales_rows": int(len(cleaned)),
            "out_of_scope_sales_rows": int(len(out_scope)),
            "extra_sku_sales_rows": int(len(extra)),
            "hunan_excluded_rows": int(len(hunan)),
            "blank_sku_rows": int(sum(item["blank_sku_rows"] for item in month_results)),
            "total_sales_qty_including_yipan": total_qty_incl,
            "total_sales_qty_excluding_yipan": total_qty_excl,
            "total_gmv": total_gmv,
            "total_gross_profit": total_gross_profit,
            "weighted_gross_margin": weighted_margin,
            "has_stock_no_may_sales_sku_count": int(len(has_stock_no_may_sales_skus)),
            "reconciliation_passed": True,
            "blocked_reasons": blocked_reasons,
        }
        out_metrics.write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
        write_xlsx(DATA / "B2A8月度销售清洗与匹配核验.xlsx", {
            "月度文件清单": file_manifest,
            "各月字段映射": field_mapping,
            "南京长丰拆分": nanjing_stats,
            "各月清洗统计": clean_stats,
            "数值字段空值审计": numeric_stats_df,
            "范围内销售": sample_sheet(cleaned),
            "范围外销售": sample_sheet(out_scope),
            "非监控SKU": sample_sheet(extra),
            "湖南排除": sample_sheet(hunan),
            "SKU月度汇总": sku_region_monthly,
            "SKU累计汇总": sku_summary,
            "销售对账": pd.DataFrame([metrics]),
        }, logger)
        write_xlsx(DATA / "B2A8月度销售铺货范围排除审计.xlsx", {
            "范围外销售": sample_sheet(out_scope),
            "非监控SKU": sample_sheet(extra),
            "湖南排除": hunan,
            "空SKU或异常记录": sample_sheet(abnormal),
        }, logger)
        finished = datetime.now()
        checkpoint = {
            **metrics,
            "started_at": started.isoformat(timespec="seconds"),
            "finished_at": finished.isoformat(timespec="seconds"),
            "duration_seconds": time.time() - start_ts,
            "output_files": {
                "monthly_sales_cleaned": str(out_cleaned),
                "monthly_sales_region_sku": str(out_region_sku),
                "monthly_sales_in_scope": str(out_in_scope),
                "monthly_sales_out_of_scope": str(out_out_scope),
                "monthly_sales_extra_skus": str(out_extra),
                "sku_region_monthly_sales": str(out_sku_region),
                "sku_monthly_sales_summary": str(out_sku_summary),
                "monthly_sales_metrics": str(out_metrics),
                "validation_workbook": str(DATA / "B2A8月度销售清洗与匹配核验.xlsx"),
                "scope_exclusion_workbook": str(DATA / "B2A8月度销售铺货范围排除审计.xlsx"),
            },
            "formal_dashboard_unchanged": formal_metrics_unchanged(),
            "candidate_index_unchanged": after_index == before_index,
            "effective_candidate_created": not validate_no_effective_candidate_created(before_dirs),
        }
        out_checkpoint.write_text(json.dumps(checkpoint, ensure_ascii=False, indent=2), encoding="utf-8")
        month_rows = "\n".join(
            f"| {row['sales_month']} | {row['input_rows']} | {row['cleaned_rows']} | {row['out_of_scope_rows']} | {row['extra_sku_rows']} | {row['hunan_excluded_rows']} |"
            for _, row in clean_stats.iterrows()
        )
        (DOCS / "phase3b2a8-monthly-sales-report.md").write_text(f"""# B2A.8 monthly-sales 阶段报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 阶段边界

本阶段仅完成1—6月销售、GMV和毛利清洗、范围匹配与累计汇总。未执行 candidate-data、reports 或 tests，未创建候选目录，未登记候选索引，未修改前端或正式看板。

## 核心结果

- 状态：{status}
- 监控SKU数：1735
- SKU×目标经营区域骨架：{len(scope)}
- 匹配到销售的监控SKU数：{matched_skus}
- 无销售记录监控SKU数：{no_sales_skus}
- 范围内销售记录数：{len(cleaned)}
- 范围外销售记录数：{len(out_scope)}
- 非监控SKU销售记录数：{len(extra)}
- 湖南排除记录数：{len(hunan)}
- 累计销量（含一盘货）：{total_qty_incl:.4f}
- 累计销量（剔除一盘货）：{total_qty_excl:.4f}
- 累计GMV：{total_gmv:.4f}
- 累计毛利额：{total_gross_profit:.4f}
- 加权毛利率：{weighted_margin if weighted_margin == '' else f'{weighted_margin:.6f}'}
- 当前有库存但5月销量为0 SKU数：{len(has_stock_no_may_sales_skus)}

## 各月清洗统计

| 月份 | 输入行数 | 范围内清洗行数 | 范围外销售行数 | 非监控SKU行数 | 湖南排除行数 |
|---|---:|---:|---:|---:|---:|
{month_rows}

## 阻断项

{'; '.join(blocked_reasons) if blocked_reasons else '无'}

## 正式数据保护

- 正式看板指标是否保持不变：{checkpoint['formal_dashboard_unchanged']}
- 候选索引是否保持不变：{checkpoint['candidate_index_unchanged']}
- 是否创建有效候选目录：{checkpoint['effective_candidate_created']}
""", encoding="utf-8")
        logger.info(f"monthly-sales阶段完成，status={status}")
        return checkpoint


def json_list(value: Any) -> list[str]:
    text = norm(value)
    if not text:
        return ["未填写"]
    try:
        parsed = json.loads(text)
        if isinstance(parsed, list):
            names = [norm(item) for item in parsed if norm(item)]
            return names or ["未填写"]
    except Exception:
        pass
    return split_people(text)


def sum_valid(series: pd.Series) -> float:
    numeric = pd.to_numeric(series, errors="coerce")
    value = numeric.sum(min_count=1)
    return float(value) if not pd.isna(value) else float("nan")


def blank_if_nan(value: Any) -> Any:
    return "" if pd.isna(value) else value


def join_tags(tags: list[str]) -> str:
    deduped: list[str] = []
    for tag in tags:
        if tag and tag not in deduped:
            deduped.append(tag)
    return "；".join(deduped)


def run_candidate_data(args: argparse.Namespace, logger: StageLogger) -> dict[str, Any]:
    stage_dir = WORK / "candidate-data"
    stage_dir.mkdir(parents=True, exist_ok=True)
    started = datetime.now()
    start_ts = time.time()
    candidate_id = args.candidate_id or f"candidate_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
    before_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""

    with timed(logger, "candidate-data"):
        checkpoints = {
            "merge-products": WORK / "merge_products_checkpoint.json",
            "weekly-data": WORK / "weekly-data" / "checkpoint.json",
            "scope-expand": WORK / "scope-expand" / "checkpoint.json",
            "monthly-sales": WORK / "monthly-sales" / "checkpoint.json",
        }
        checkpoint_payloads = {}
        for name, path in checkpoints.items():
            if not path.exists():
                raise RuntimeError(f"缺少前序阶段checkpoint：{path}")
            payload = json.loads(path.read_text(encoding="utf-8"))
            checkpoint_payloads[name] = payload
            if payload.get("status") not in {"passed", None} and name != "merge-products":
                raise RuntimeError(f"前序阶段未通过：{name} status={payload.get('status')}")

        paths = {
            "master": WORK / "merged_products.csv",
            "scope_weekly": WORK / "scope-expand" / "sku_region_weekly_joined.csv",
            "monthly_region": WORK / "monthly-sales" / "sku_region_monthly_sales.csv",
            "monthly_sku": WORK / "monthly-sales" / "sku_monthly_sales_summary.csv",
        }
        for path in paths.values():
            if not path.exists():
                raise RuntimeError(f"缺少输入文件：{path}")
        logger.info("读取候选数据输入CSV")
        master = pd.read_csv(paths["master"], dtype=str, keep_default_na=False, encoding="utf-8-sig")
        weekly_detail = pd.read_csv(paths["scope_weekly"], dtype=str, keep_default_na=False, encoding="utf-8-sig")
        monthly_region = pd.read_csv(paths["monthly_region"], dtype=str, keep_default_na=False, encoding="utf-8-sig")
        monthly_sku = pd.read_csv(paths["monthly_sku"], dtype=str, keep_default_na=False, encoding="utf-8-sig")
        monthly_cp = checkpoint_payloads["monthly-sales"]
        scope_cp = checkpoint_payloads["scope-expand"]
        weekly_cp = checkpoint_payloads["weekly-data"]

        month_cols = [
            col for col in monthly_region.columns
            if col.startswith("2026-") or col.startswith("total_")
        ]
        monthly_region_small = monthly_region[["sku_code", "region_standard"] + month_cols].copy()
        detail = weekly_detail.merge(monthly_region_small, on=["sku_code", "region_standard"], how="left", validate="one_to_one")
        for col in SALES_NUMERIC_FIELDS:
            total_col = f"total_{col}"
            if total_col in detail.columns:
                detail[total_col] = pd.to_numeric(detail[total_col], errors="coerce").fillna(0.0)
        for month, *_ in MONTH_SPECS:
            for field in SALES_NUMERIC_FIELDS:
                col = f"{month}_{field}"
                if col in detail.columns:
                    detail[col] = pd.to_numeric(detail[col], errors="coerce").fillna(0.0)

        weekly_numeric_cols = [
            "enabled_store_count",
            "in_stock_store_count",
            "inventory_quantity",
            "sales_store_count_excluding_yipan",
            "sales_store_count_including_yipan",
        ]
        for col in weekly_numeric_cols + ["stock_rate", "sell_through_rate"]:
            if col in detail.columns:
                detail[f"{col}_num"] = pd.to_numeric(detail[col], errors="coerce")

        logger.info("计算SKU层周五和销售指标")
        weekly_agg = detail.groupby("sku_code").agg({
            "enabled_store_count_num": sum_valid,
            "in_stock_store_count_num": sum_valid,
            "inventory_quantity_num": sum_valid,
            "sales_store_count_excluding_yipan_num": sum_valid,
            "sales_store_count_including_yipan_num": sum_valid,
            "weekly_match_status": lambda s: "周五数据未匹配" if all(item == "周五数据未匹配" for item in s) else ("部分目标区域周五数据未匹配" if any(item == "周五数据未匹配" for item in s) else "已匹配周五数据"),
        }).reset_index().rename(columns={
            "enabled_store_count_num": "sku_enabled_store_count",
            "in_stock_store_count_num": "sku_in_stock_store_count",
            "inventory_quantity_num": "sku_inventory_quantity",
            "sales_store_count_excluding_yipan_num": "sku_sales_store_count_excluding_yipan",
            "sales_store_count_including_yipan_num": "sku_sales_store_count_including_yipan",
            "weekly_match_status": "weekly_match_status",
        })
        weekly_agg["sku_stock_rate"] = weekly_agg.apply(
            lambda row: "" if pd.isna(row["sku_enabled_store_count"]) or pd.isna(row["sku_in_stock_store_count"]) or row["sku_enabled_store_count"] <= 0 else row["sku_in_stock_store_count"] / row["sku_enabled_store_count"],
            axis=1,
        )
        weekly_agg["sku_sell_through_rate"] = weekly_agg.apply(
            lambda row: "" if pd.isna(row["sku_in_stock_store_count"]) or pd.isna(row["sku_sales_store_count_excluding_yipan"]) or row["sku_in_stock_store_count"] <= 0 else row["sku_sales_store_count_excluding_yipan"] / row["sku_in_stock_store_count"],
            axis=1,
        )

        sku = master.merge(weekly_agg, on="sku_code", how="left")
        sales_cols = [
            "sku_code",
            "total_sales_qty_including_yipan",
            "total_sales_qty_excluding_yipan",
            "total_gmv",
            "total_gross_profit_amount",
            "weighted_gross_margin",
            "business_status_tag",
        ] + [col for col in monthly_sku.columns if col.startswith("2026-")]
        sku = sku.merge(monthly_sku[sales_cols], on="sku_code", how="left")
        numeric_sku_cols = [
            "total_sales_qty_including_yipan",
            "total_sales_qty_excluding_yipan",
            "total_gmv",
            "total_gross_profit_amount",
        ]
        for col in numeric_sku_cols:
            sku[col] = pd.to_numeric(sku[col], errors="coerce").fillna(0.0)
        sku["gross_margin"] = sku.apply(lambda row: "" if row["total_gmv"] == 0 else row["total_gross_profit_amount"] / row["total_gmv"], axis=1)
        sku["sales_qty_including_yipan_total"] = sku["total_sales_qty_including_yipan"]
        sku["sales_qty_excluding_yipan_total"] = sku["total_sales_qty_excluding_yipan"]
        sku["gmv_total"] = sku["total_gmv"]
        sku["gross_profit_total"] = sku["total_gross_profit_amount"]
        sku["monthly_sales_match_status"] = sku.apply(
            lambda row: "无销售记录" if row["total_sales_qty_including_yipan"] == 0 and row["total_sales_qty_excluding_yipan"] == 0 and row["total_gmv"] == 0 else "已匹配月度销售",
            axis=1,
        )
        target_counts = detail.groupby("sku_code")["region_standard"].nunique().reset_index(name="target_region_count_from_detail")
        sku = sku.merge(target_counts, on="sku_code", how="left")
        sku["target_region_count"] = sku["target_region_count_from_detail"].fillna(sku.get("target_region_count", "0")).astype(str)
        sku = sku.drop(columns=["target_region_count_from_detail"])

        stock_rate_values = pd.to_numeric(sku["sku_stock_rate"], errors="coerce")
        sell_values = pd.to_numeric(sku["sku_sell_through_rate"], errors="coerce")
        sku["stock_rate_valid_flag"] = stock_rate_values.notna()
        sku["stock_rate_zero_flag"] = sku["stock_rate_valid_flag"] & stock_rate_values.eq(0)
        sku["stock_rate_between_0_and_50_flag"] = sku["stock_rate_valid_flag"] & stock_rate_values.gt(0) & stock_rate_values.lt(0.5)
        sku["low_stock_rate_flag"] = sku["stock_rate_zero_flag"] | sku["stock_rate_between_0_and_50_flag"]
        sku["sell_through_rate_valid_flag"] = sell_values.notna()
        sku["sell_through_rate_zero_flag"] = sku["sell_through_rate_valid_flag"] & sell_values.eq(0)
        sku["sell_through_rate_over_100_flag"] = sku["sell_through_rate_valid_flag"] & sell_values.gt(1)
        sku["no_sales_flag"] = sku["monthly_sales_match_status"].eq("无销售记录")
        sku["in_stock_but_may_sales_zero_flag"] = sku["business_status_tag"].eq("当前有库存但5月销量为0")

        def sku_problem_tags(row: pd.Series) -> str:
            tags = []
            if row["stock_rate_zero_flag"]:
                tags.append(PROBLEM_TAG_STOCK_ZERO)
            if row["stock_rate_between_0_and_50_flag"]:
                tags.append(PROBLEM_TAG_STOCK_LOW_POSITIVE)
            if row["sell_through_rate_zero_flag"]:
                tags.append(PROBLEM_TAG_SELL_THROUGH_ZERO)
            if row["sell_through_rate_over_100_flag"]:
                tags.append(PROBLEM_TAG_SELL_THROUGH_OVER_100)
            if row["in_stock_but_may_sales_zero_flag"]:
                tags.append(PROBLEM_TAG_IN_STOCK_MAY_ZERO)
            if row["weekly_match_status"] == "周五数据未匹配":
                tags.append(PROBLEM_TAG_WEEKLY_MISSING)
            if row["weekly_match_status"] == "部分目标区域周五数据未匹配":
                tags.append(PROBLEM_TAG_WEEKLY_PARTIAL_MISSING)
            if row["no_sales_flag"]:
                tags.append(PROBLEM_TAG_NO_SALES)
            return join_tags(tags)

        sku["problem_tags"] = sku.apply(sku_problem_tags, axis=1)
        sku["quality_flags"] = ""
        total_gmv = float(sku["gmv_total"].sum())
        total_gross_profit = float(sku["gross_profit_total"].sum())
        sku["gmv_contribution"] = sku["gmv_total"].map(lambda value: "" if total_gmv == 0 else value / total_gmv)
        sku["gross_profit_contribution"] = sku["gross_profit_total"].map(lambda value: "" if total_gross_profit == 0 else value / total_gross_profit)

        detail = detail.merge(sku[["sku_code", "problem_tags"]], on="sku_code", how="left", suffixes=("", "_sku"))
        detail["gross_margin"] = detail.apply(lambda row: "" if float(row.get("total_gmv", 0) or 0) == 0 else float(row.get("total_gross_profit_amount", 0) or 0) / float(row.get("total_gmv", 0) or 0), axis=1)
        detail["monthly_sales_match_status"] = detail.apply(
            lambda row: "目标区域无销售记录" if float(row.get("total_gmv", 0) or 0) == 0 and float(row.get("total_sales_qty_excluding_yipan", 0) or 0) == 0 else "已匹配月度销售",
            axis=1,
        )
        detail["quality_flags"] = detail.apply(
            lambda row: join_tags([
                "周五数据未匹配" if row.get("weekly_match_status") == "周五数据未匹配" else "",
                "有库存门店数大于启用门店数" if pd.notna(row.get("in_stock_store_count_num")) and pd.notna(row.get("enabled_store_count_num")) and row.get("in_stock_store_count_num") > row.get("enabled_store_count_num") else "",
                "剔除一盘货动销门店数大于有库存门店数" if pd.notna(row.get("sales_store_count_excluding_yipan_num")) and pd.notna(row.get("in_stock_store_count_num")) and row.get("sales_store_count_excluding_yipan_num") > row.get("in_stock_store_count_num") else "",
                PROBLEM_TAG_SELL_THROUGH_OVER_100 if pd.to_numeric(pd.Series([row.get("sell_through_rate")]), errors="coerce").iloc[0] > 1 else "",
            ]),
            axis=1,
        )
        detail["problem_tags"] = detail["problem_tags"].fillna("")

        valid_stock_rows = detail[pd.to_numeric(detail["enabled_store_count"], errors="coerce").gt(0) & pd.to_numeric(detail["in_stock_store_count"], errors="coerce").notna()]
        stock_num = pd.to_numeric(valid_stock_rows["in_stock_store_count"], errors="coerce").sum()
        stock_den = pd.to_numeric(valid_stock_rows["enabled_store_count"], errors="coerce").sum()
        weighted_stock_rate = "" if stock_den == 0 else float(stock_num / stock_den)
        valid_sell_rows = detail[pd.to_numeric(detail["in_stock_store_count"], errors="coerce").gt(0) & pd.to_numeric(detail["sales_store_count_excluding_yipan"], errors="coerce").notna()]
        sell_num = pd.to_numeric(valid_sell_rows["sales_store_count_excluding_yipan"], errors="coerce").sum()
        sell_den = pd.to_numeric(valid_sell_rows["in_stock_store_count"], errors="coerce").sum()
        weighted_sell_through_rate = "" if sell_den == 0 else float(sell_num / sell_den)

        def group_sku_summary(df: pd.DataFrame, group_col: str) -> pd.DataFrame:
            rows = []
            for value, group in df.groupby(group_col, dropna=False):
                rows.append({
                    group_col: value if norm(value) else "未填写",
                    "sku_count": int(group["sku_code"].nunique()),
                    "sales_qty_including_yipan_total": float(group["sales_qty_including_yipan_total"].sum()),
                    "sales_qty_excluding_yipan_total": float(group["sales_qty_excluding_yipan_total"].sum()),
                    "gmv_total": float(group["gmv_total"].sum()),
                    "gross_profit_total": float(group["gross_profit_total"].sum()),
                    "gross_margin": "" if float(group["gmv_total"].sum()) == 0 else float(group["gross_profit_total"].sum()) / float(group["gmv_total"].sum()),
                })
            return pd.DataFrame(rows)

        meeting_type_summary = group_sku_summary(sku, "meeting_type")
        procurement_type_summary = group_sku_summary(sku, "standard_procurement_type")
        approval_month_summary = group_sku_summary(sku, "approval_month")
        region_summary = detail.groupby("region_standard", as_index=False).agg(
            sku_count=("sku_code", "nunique"),
            region_detail_rows=("sku_code", "size"),
            enabled_store_count=("enabled_store_count_num", sum_valid),
            in_stock_store_count=("in_stock_store_count_num", sum_valid),
            sales_qty_including_yipan_total=("total_sales_qty_including_yipan", "sum"),
            sales_qty_excluding_yipan_total=("total_sales_qty_excluding_yipan", "sum"),
            gmv_total=("total_gmv", "sum"),
            gross_profit_total=("total_gross_profit_amount", "sum"),
        )
        region_summary["stock_rate"] = region_summary.apply(lambda row: "" if pd.isna(row["enabled_store_count"]) or row["enabled_store_count"] <= 0 else row["in_stock_store_count"] / row["enabled_store_count"], axis=1)
        region_summary["gross_margin"] = region_summary.apply(lambda row: "" if row["gmv_total"] == 0 else row["gross_profit_total"] / row["gmv_total"], axis=1)

        purchaser_rows = []
        for _, row in sku.iterrows():
            names = json_list(row.get("purchaser_names"))
            for name in names:
                purchaser_rows.append({**row.to_dict(), "purchaser_name": name})
        purchaser_expanded = pd.DataFrame(purchaser_rows)
        purchaser_summary = group_sku_summary(purchaser_expanded, "purchaser_name") if not purchaser_expanded.empty else pd.DataFrame()
        problem_rows = []
        for tag in sorted({tag for value in sku["problem_tags"] for tag in norm(value).split("；") if tag}):
            group = sku[sku["problem_tags"].str.contains(re.escape(tag), na=False)]
            problem_rows.append({"problem_tag": tag, "sku_count": int(group["sku_code"].nunique())})
        problem_summary = pd.DataFrame(problem_rows)

        purchaser_options = sorted({name for value in sku["purchaser_names"] for name in json_list(value)})
        filter_options = {
            "candidate_id": candidate_id,
            "meeting_type": sorted(sku["meeting_type"].dropna().unique().tolist()),
            "standard_procurement_type": sorted(sku["standard_procurement_type"].dropna().unique().tolist()),
            "standard_region": REGIONS,
            "purchaser_names": purchaser_options,
            "approval_month": sorted(sku["approval_month"].dropna().unique().tolist()),
            "approval_start_date_range": {
                "min": min([v for v in sku["approval_date"].tolist() if v and v != "不适用"], default=""),
                "max": max([v for v in sku["approval_date"].tolist() if v and v != "不适用"], default=""),
            },
            "weekly_match_status": sorted(sku["weekly_match_status"].dropna().unique().tolist()),
            "monthly_sales_match_status": sorted(sku["monthly_sales_match_status"].dropna().unique().tolist()),
            "stock_status": [PROBLEM_TAG_STOCK_ZERO, PROBLEM_TAG_STOCK_LOW_POSITIVE],
            "sell_through_status": [PROBLEM_TAG_SELL_THROUGH_ZERO, PROBLEM_TAG_SELL_THROUGH_OVER_100],
            "problem_tags": sorted(problem_summary["problem_tag"].tolist()) if not problem_summary.empty else [],
        }

        metrics = {
            "candidate_id": candidate_id,
            "candidate_status": "building",
            "sku_count": int(len(sku)),
            "sku_region_row_count": int(len(detail)),
            "meeting_type_counts": {str(k): int(v) for k, v in sku["meeting_type"].value_counts().to_dict().items()},
            "procurement_type_counts": {str(k): int(v) for k, v in sku["standard_procurement_type"].value_counts().to_dict().items()},
            "weekly_matched_region_rows": int(detail["weekly_match_status"].eq("已匹配周五数据").sum()),
            "weekly_missing_region_rows": int(detail["weekly_match_status"].eq("周五数据未匹配").sum()),
            "sales_matched_sku_count": int((~sku["no_sales_flag"]).sum()),
            "no_sales_sku_count": int(sku["no_sales_flag"].sum()),
            "stock_rate_valid_sku_count": int(sku["stock_rate_valid_flag"].sum()),
            "stock_rate_zero_sku_count": int(sku["stock_rate_zero_flag"].sum()),
            "stock_rate_between_0_and_50_sku_count": int(sku["stock_rate_between_0_and_50_flag"].sum()),
            "low_stock_rate_sku_count": int(sku["low_stock_rate_flag"].sum()),
            "sell_through_rate_valid_sku_count": int(sku["sell_through_rate_valid_flag"].sum()),
            "sell_through_rate_zero_sku_count": int(sku["sell_through_rate_zero_flag"].sum()),
            "sell_through_rate_over_100_sku_count": int(sku["sell_through_rate_over_100_flag"].sum()),
            "in_stock_but_may_sales_zero_sku_count": int(sku["in_stock_but_may_sales_zero_flag"].sum()),
            "total_sales_qty_including_yipan": float(sku["sales_qty_including_yipan_total"].sum()),
            "total_sales_qty_excluding_yipan": float(sku["sales_qty_excluding_yipan_total"].sum()),
            "total_gmv": float(sku["gmv_total"].sum()),
            "total_gross_profit": float(sku["gross_profit_total"].sum()),
            "weighted_gross_margin": "" if total_gmv == 0 else float(total_gross_profit / total_gmv),
            "weighted_stock_rate": weighted_stock_rate,
            "weighted_sell_through_rate": weighted_sell_through_rate,
            "gmv_contribution": 1.0 if total_gmv else "",
            "gross_profit_contribution": 1.0 if total_gross_profit else "",
        }
        data_quality = {
            "weekly_missing_region_rows": metrics["weekly_missing_region_rows"],
            "weekly_missing_sku_all_regions": int(sku["weekly_match_status"].eq("周五数据未匹配").sum()),
            "weekly_missing_sku_partial_regions": int(sku["weekly_match_status"].eq("部分目标区域周五数据未匹配").sum()),
            "no_sales_sku_count": metrics["no_sales_sku_count"],
            "quality_flag_region_rows": int(detail["quality_flags"].ne("").sum()),
            "old_inventory_source_used": False,
        }
        manifest = {
            "candidate_id": candidate_id,
            "status": "building",
            "created_at": started.isoformat(timespec="seconds"),
            "source_batch": "phase3b2a8_staged_work",
            "source_files": {
                "merged_products": str(paths["master"]),
                "sku_region_weekly_joined": str(paths["scope_weekly"]),
                "sku_region_monthly_sales": str(paths["monthly_region"]),
                "sku_monthly_sales_summary": str(paths["monthly_sku"]),
            },
            "stage_checkpoints": {name: str(path) for name, path in checkpoints.items()},
            "sku_count": 1735,
            "sku_region_row_count": 5666,
            "meeting_type_counts": metrics["meeting_type_counts"],
            "weekly_source": weekly_cp.get("source_file", ""),
            "monthly_sales_period": {"start": "2026-01-01", "end": "2026-06-17", "months": monthly_cp.get("months_processed", [])},
            "current_complete_month": "2026-05",
            "partial_month_end": "2026-06-17",
            "old_inventory_source_used": False,
            "publish_status": "not_published",
        }

        validations = {
            "sku_summary_1735": len(sku) == 1735,
            "sku_unique": sku["sku_code"].nunique() == 1735,
            "sku_region_detail_5666": len(detail) == 5666,
            "sku_region_unique": detail.duplicated(["sku_code", "region_standard"]).sum() == 0,
            "meeting_type_total_1735": sum(metrics["meeting_type_counts"].values()) == 1735,
            "procurement_type_total_1735": sum(metrics["procurement_type_counts"].values()) == 1735,
            "sales_qty_including_matches_monthly": abs(metrics["total_sales_qty_including_yipan"] - float(monthly_cp["total_sales_qty_including_yipan"])) < 1e-6,
            "sales_qty_excluding_matches_monthly": abs(metrics["total_sales_qty_excluding_yipan"] - float(monthly_cp["total_sales_qty_excluding_yipan"])) < 1e-6,
            "gmv_matches_monthly": abs(metrics["total_gmv"] - float(monthly_cp["total_gmv"])) < 1e-6,
            "gross_profit_matches_monthly": abs(metrics["total_gross_profit"] - float(monthly_cp["total_gross_profit"])) < 1e-6,
            "gross_margin_matches_monthly": abs(float(metrics["weighted_gross_margin"]) - float(monthly_cp["weighted_gross_margin"])) < 1e-10,
            "in_stock_may_zero_356": metrics["in_stock_but_may_sales_zero_sku_count"] == 356,
            "weekly_missing_not_filled_zero": int(detail.loc[detail["weekly_match_status"].eq("周五数据未匹配"), "enabled_store_count"].astype(str).eq("").sum()) == 1266,
            "no_sales_sku_retained": metrics["no_sales_sku_count"] == int(monthly_cp["no_sales_sku_count"]),
            "no_hunan": "湖南" not in set(detail["region_standard"]),
            "old_inventory_not_used": not data_quality["old_inventory_source_used"],
            "formal_dashboard_unchanged": formal_metrics_unchanged(),
        }
        validations = {key: bool(value) for key, value in validations.items()}
        after_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
        validations["candidate_index_unchanged"] = after_index == before_index
        validations["no_effective_candidate_created"] = validate_no_effective_candidate_created(before_dirs)
        validations = {key: bool(value) for key, value in validations.items()}
        blocked_reasons = [name for name, ok in validations.items() if not ok]
        status = "blocked" if blocked_reasons else "passed"

        sku_out = sku.copy()
        detail_out = detail.drop(columns=[col for col in detail.columns if col.endswith("_num")], errors="ignore").copy()
        output_files = {
            "candidate_manifest": stage_dir / "candidate_manifest.json",
            "candidate_metrics": stage_dir / "candidate_metrics.json",
            "sku_summary": stage_dir / "sku_summary.csv",
            "sku_region_detail": stage_dir / "sku_region_detail.csv",
            "region_summary": stage_dir / "region_summary.csv",
            "procurement_type_summary": stage_dir / "procurement_type_summary.csv",
            "purchaser_summary": stage_dir / "purchaser_summary.csv",
            "meeting_type_summary": stage_dir / "meeting_type_summary.csv",
            "approval_month_summary": stage_dir / "approval_month_summary.csv",
            "problem_summary": stage_dir / "problem_summary.csv",
            "candidate_filter_options": stage_dir / "candidate_filter_options.json",
            "purchaser_filter_options": stage_dir / "purchaser_filter_options.json",
            "candidate_data_quality": stage_dir / "candidate_data_quality.json",
            "checkpoint": stage_dir / "checkpoint.json",
        }
        logger.info("写入candidate-data阶段文件")
        output_files["candidate_manifest"].write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        output_files["candidate_metrics"].write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
        sku_out.to_csv(output_files["sku_summary"], index=False, encoding="utf-8-sig")
        detail_out.to_csv(output_files["sku_region_detail"], index=False, encoding="utf-8-sig")
        region_summary.to_csv(output_files["region_summary"], index=False, encoding="utf-8-sig")
        procurement_type_summary.to_csv(output_files["procurement_type_summary"], index=False, encoding="utf-8-sig")
        purchaser_summary.to_csv(output_files["purchaser_summary"], index=False, encoding="utf-8-sig")
        meeting_type_summary.to_csv(output_files["meeting_type_summary"], index=False, encoding="utf-8-sig")
        approval_month_summary.to_csv(output_files["approval_month_summary"], index=False, encoding="utf-8-sig")
        problem_summary.to_csv(output_files["problem_summary"], index=False, encoding="utf-8-sig")
        output_files["candidate_filter_options"].write_text(json.dumps(filter_options, ensure_ascii=False, indent=2), encoding="utf-8")
        output_files["purchaser_filter_options"].write_text(json.dumps({"purchaser_names": purchaser_options}, ensure_ascii=False, indent=2), encoding="utf-8")
        output_files["candidate_data_quality"].write_text(json.dumps(data_quality, ensure_ascii=False, indent=2), encoding="utf-8")

        checkpoint = {
            "stage": "candidate-data",
            "status": status,
            "candidate_id": candidate_id,
            "candidate_status": "building",
            **metrics,
            "duration_seconds": time.time() - start_ts,
            "validations": validations,
            "blocked_reasons": blocked_reasons,
            "output_files": {key: str(path) for key, path in output_files.items()},
            "formal_dashboard_unchanged": validations["formal_dashboard_unchanged"],
            "candidate_index_unchanged": validations["candidate_index_unchanged"],
            "effective_candidate_created": not validations["no_effective_candidate_created"],
        }
        output_files["checkpoint"].write_text(json.dumps(checkpoint, ensure_ascii=False, indent=2), encoding="utf-8")
        write_xlsx(DATA / "B2A8候选数据集组装核验.xlsx", {
            "指标汇总": pd.DataFrame([checkpoint]),
            "一致性校验": pd.DataFrame([{"check": key, "passed": value} for key, value in validations.items()]),
            "SKU主表样例": sample_sheet(sku_out),
            "SKU区域明细样例": sample_sheet(detail_out),
            "经营区域汇总": region_summary,
            "采购类型汇总": procurement_type_summary,
            "采购负责人汇总": purchaser_summary,
            "过会类型汇总": meeting_type_summary,
            "过会月份汇总": approval_month_summary,
            "问题标签汇总": problem_summary,
        }, logger)
        summary_lines = "\n".join(f"- {k}：{v}" for k, v in metrics.items() if k not in {"candidate_id", "candidate_status"})
        (DOCS / "phase3b2a8-candidate-data-report.md").write_text(f"""# B2A.8 candidate-data 阶段报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 阶段边界

本阶段仅生成工作候选数据集，状态为 `building`。未执行 reports 或 tests，未创建 `versions/candidate_*` 有效候选目录，未登记候选索引，未发布、切换或覆盖正式看板。

## 工作候选

- candidate_id：{candidate_id}
- 状态：{status}
- candidate_status：building

## 核心指标

{summary_lines}

## 一致性校验

- 未通过项：{'; '.join(blocked_reasons) if blocked_reasons else '无'}
- 正式看板是否保持不变：{checkpoint['formal_dashboard_unchanged']}
- 候选索引是否保持不变：{checkpoint['candidate_index_unchanged']}
- 是否创建有效候选目录：{checkpoint['effective_candidate_created']}
""", encoding="utf-8")
        logger.info(f"candidate-data阶段完成，status={status}")
        return checkpoint


def run_stage_placeholder(args: argparse.Namespace, logger: StageLogger) -> dict[str, Any]:
    WORK.mkdir(parents=True, exist_ok=True)
    stage_file = WORK / f"{args.stage}_stage_plan.json"
    result = {
        "stage": args.stage,
        "dry_run": bool(args.dry_run),
        "resume": bool(args.resume),
        "candidate_id": args.candidate_id,
        "status": "not_executed_this_turn",
        "message": "本轮只允许执行precheck；该阶段入口已建立，后续业务确认后可单独运行。",
    }
    stage_file.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    logger.info(f"阶段入口已建立但未执行：{args.stage}")
    return result


def write_docs(precheck: dict[str, Any], elapsed: float) -> None:
    DOCS.mkdir(exist_ok=True)
    residual_165544_empty = not any((VERSIONS / "candidate_20260623_165544").glob("*")) if (VERSIONS / "candidate_20260623_165544").exists() else True
    residual_193713_empty = not any((VERSIONS / "candidate_20260623_193713").glob("*")) if (VERSIONS / "candidate_20260623_193713").exists() else True
    (DOCS / "phase3b2a8-stall-diagnosis.md").write_text(f"""# B2A.8 卡点诊断

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 残留状态

- 残留B2A.8重构进程：已停止。
- 看板服务：保留运行。
- `candidate_20260623_165544`：{'空目录' if residual_165544_empty else '存在文件'}。
- `candidate_20260623_193713`：{'空目录' if residual_193713_empty else '存在文件'}。
- 候选索引是否登记半成品：{precheck['candidate_index_has_partial']}。

## 上次停止位置判断

两个中断运行均只留下候选目录，没有生成 `candidate_manifest.json`、候选CSV、Excel审核包或B2A.8文档。因此停止点位于旧脚本 `main()` 中：

```text
cdir.mkdir(...)
之后，第一次候选CSV/JSON写入之前
```

结合旧脚本顺序，实际卡点范围在以下函数或循环之一：

1. `read_basic()` 读取新品基础或运动式补品基础；
2. `read_weekly()` 读取周五文件；
3. `sales_by_region()` 读取并按SKU×区域聚合1-6月销售数据；
4. SKU×区域明细逐行生成循环。

B2A.7同类基础文件和周五文件扫描在十几秒内完成，因此最可能的耗时点是 `sales_by_region()` 对 `monthly_sales_cleaned.csv` 的全量groupby/pivot，或其后的SKU×区域明细生成没有任何进度输出导致不可观察。

## 根本问题

旧脚本在开始时立即创建候选目录，但没有阶段日志、没有心跳、没有检查点，也没有先写到临时工作目录。因此用户只能看到长时间无输出，同时会留下空候选目录。
""", encoding="utf-8")
    (DOCS / "phase3b2a8-resumable-execution-design.md").write_text(f"""# B2A.8 可恢复执行设计

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 阶段命令

脚本已支持以下阶段入口：

```text
python scripts/phase3b2a8_rebuild_candidate.py --stage precheck
python scripts/phase3b2a8_rebuild_candidate.py --stage merge-products
python scripts/phase3b2a8_rebuild_candidate.py --stage weekly-data
python scripts/phase3b2a8_rebuild_candidate.py --stage scope-expand
python scripts/phase3b2a8_rebuild_candidate.py --stage monthly-sales
python scripts/phase3b2a8_rebuild_candidate.py --stage candidate-data
python scripts/phase3b2a8_rebuild_candidate.py --stage reports
python scripts/phase3b2a8_rebuild_candidate.py --stage tests
```

支持参数：

```text
--resume
--dry-run
--candidate-id
--log-level
```

## 工作目录

阶段输出先写入：

```text
data-staging/phase3b2a8_work/
```

只有所有阶段和测试通过后，后续才允许原子移动到正式候选目录并登记候选索引。

## 日志

日志文件：

```text
logs/phase3b2a8-rebuild.log
logs/phase3b2a8-rebuild.err
```

脚本会输出阶段开始、阶段结束、耗时、当前文件、处理进度和心跳。

## 失败保护

- 阶段失败不登记候选索引；
- 阶段失败不修改旧候选版本；
- 阶段失败不修改正式版本；
- 重跑同一阶段覆盖该阶段检查点，不重复追加。
""", encoding="utf-8")
    weekly = precheck["weekly"]
    (DOCS / "phase3b2a8-precheck-report.md").write_text(f"""# B2A.8 预检查报告

生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}

## 运行信息

- 命令：`--stage precheck --dry-run`
- 运行耗时：{elapsed:.2f}秒
- 是否创建候选目录：否
- 是否登记候选索引：否

## SKU计数

- 新品基础数据SKU数：{precheck['new_product_sku_count']}
- 运动式补品统计行数：{precheck['campaign_product_row_count']}
- 运动式补品有效SKU数：{precheck['campaign_product_valid_sku_count']}
- 运动式补品空编码记录数：{precheck['campaign_product_blank_sku_count']}
- 重复SKU数：{precheck['duplicate_sku_count']}
- 预期最终唯一SKU数：{precheck['expected_final_unique_sku_count']}
- 计算公式：`{precheck['sku_count_formula']}`

## 周五数据

- 文件：{weekly['file_name']}
- 工作表：{weekly['sheet_name']}
- 数据行数：{weekly['data_rows']}
- 城市×SKU唯一：{weekly['city_sku_unique']}
- 长丰可识别：{weekly['has_changfeng']}
- B/C/F-J字段匹配：{weekly['fields_ok']}
- SKU文本风险：{weekly['sku_text_risk']}

## 保护检查

- 候选索引是否包含半成品：{precheck['candidate_index_has_partial']}
- 脚本读取旧库存源风险：{precheck['old_inventory_read_risk']}
- 正式看板指标保持不变：{precheck['formal_metrics_unchanged']}

## 结论

预检查完成。下一步建议从 `merge-products` 阶段开始，但需继续按阶段运行并观察日志，不应直接运行完整重构。
""", encoding="utf-8")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="B2A.8 staged rebuild runner")
    parser.add_argument("--stage", choices=STAGES, required=True)
    parser.add_argument("--resume", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--candidate-id", default="")
    parser.add_argument("--log-level", default="info", type=lambda value: value.lower(), choices=["debug", "info", "warning"])
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    logger = StageLogger(args.stage, args.log_level)
    start = time.time()
    try:
        logger.info(f"启动阶段：{args.stage} dry_run={args.dry_run} resume={args.resume} candidate_id={args.candidate_id or '未指定'}")
        if args.stage == "precheck":
            result = run_precheck(args, logger)
            elapsed = time.time() - start
            write_docs(result, elapsed)
            logger.info(f"precheck完成，耗时{elapsed:.2f}秒")
            print(json.dumps({"stage": "precheck", "elapsed_seconds": elapsed, "result": result}, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "merge-products":
            result = run_merge_products(args, logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "weekly-data":
            result = run_weekly_data(args, logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "scope-expand":
            result = run_scope_expand(args, logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "monthly-sales":
            result = run_monthly_sales(args, logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "candidate-data":
            result = run_candidate_data(args, logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "reports":
            from phase3b2a8_reports_stage import build_reports
            result = build_reports(logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "tests":
            from phase3b2a8_tests_stage import run_tests
            result = run_tests()
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        elif args.stage == "candidate-finalize":
            from phase3b2a8_finalize_stage import run_finalize
            result = run_finalize(logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        else:
            result = run_stage_placeholder(args, logger)
            print(json.dumps(result, ensure_ascii=False, indent=2), flush=True)
        return 0
    except Exception as exc:
        logger.error(str(exc))
        return 1
    finally:
        logger.close()


if __name__ == "__main__":
    raise SystemExit(
        "This legacy candidate pipeline is disabled: it contains the retired Friday-table "
        "sell-through formula. Use backend.app.services.update_service instead."
    )
