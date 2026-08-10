from __future__ import annotations

import math
import os
import sys
import time
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
BASE = Path(os.environ.get("DASHBOARD_LEGACY_RESULT_DIR", ROOT / "data-output" / "legacy-results")).resolve()
SOURCE_PREFIX = "新品复盘第二版"
DETAIL_SHEETS = [
    "集采sku汇总明细（按采购）",
    "集采sku汇总明细（按城市）",
    "地采sku汇总明细",
]
TEMPLATE_SHEETS = ["2-3月", "4月", "5月", "6月", "运动式补品", "汇总"]
ALLOWED_PROBLEMS = {"", "未建码", "未启用", "无现货", "无动销"}
TARGET_ROWS = range(3, 13)
TARGET_COLS = range(3, 15)
ERROR_LITERALS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A")


@dataclass(frozen=True)
class Config:
    template_name: str
    output_name: str
    source_sheet: str
    type_col: int
    group_col: int
    enabled_col: int
    stock_col: int
    sell_excluding_col: int
    sell_with_col: int
    problem_col: int
    sheet_map: dict[str, str]
    summary_types: list[str]


FIRST_CONFIG = Config(
    template_name="集采品复盘（老版分工）.xlsx",
    output_name="集采品复盘（老版分工）_更新版.xlsx",
    source_sheet="集采sku汇总明细（按采购）",
    type_col=1,
    group_col=2,
    enabled_col=11,
    stock_col=12,
    sell_excluding_col=16,
    sell_with_col=17,
    problem_col=20,
    sheet_map={
        "2-3月": "集采品2-3月",
        "4月": "集采品4月",
        "5月": "集采品5月",
        "6月": "集采品6月",
        "运动式补品": "运动式补品集采品",
    },
    summary_types=["集采品2-3月", "集采品4月", "集采品5月", "集采品6月", "运动式补品集采品"],
)


def now() -> float:
    return time.perf_counter()


def log(message: str) -> None:
    print(message, flush=True)


def text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def number_or_none(value: Any) -> float | int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)) and math.isfinite(value):
        return value
    if isinstance(value, str):
        stripped = value.strip()
        if not stripped or stripped == "-":
            return None
        try:
            return float(stripped.replace(",", ""))
        except ValueError:
            return None
    return None


def stage_done(stage: str, started: float) -> None:
    elapsed = now() - started
    log(f"{stage}耗时：{elapsed:.2f}s")
    if elapsed > 60:
        raise TimeoutError(f"{stage}超过60秒，已停止。")


def choose_source() -> Path:
    candidates = []
    excluded = {
        "集采品复盘（老版分工）.xlsx",
        "集采品复盘（按城市）.xlsx",
        "地采品复盘（按城市）.xlsx",
    }
    for path in BASE.glob("*.xlsx"):
        name = path.name
        if name.startswith("~$"):
            continue
        if name in excluded:
            continue
        if "汇总更新版" in name:
            continue
        if name.startswith(SOURCE_PREFIX):
            candidates.append(path)
    if not candidates:
        raise RuntimeError("未找到源文件。")
    return max(candidates, key=lambda item: item.stat().st_mtime)


def read_source_once(source_path: Path) -> dict[str, list[tuple[Any, ...]]]:
    log("开始读取源工作簿：单次load_workbook")
    load_started = now()
    workbook = load_workbook(source_path, read_only=True, data_only=False)
    stage_done("源工作簿加载", load_started)
    missing = [sheet for sheet in DETAIL_SHEETS if sheet not in workbook.sheetnames]
    if missing:
        workbook.close()
        raise RuntimeError(f"源工作簿缺少明细Sheet：{missing}")

    result: dict[str, list[tuple[Any, ...]]] = {}
    for sheet_name in DETAIL_SHEETS:
        sheet_started = now()
        worksheet = workbook[sheet_name]
        result[sheet_name] = list(worksheet.iter_rows(min_row=2, values_only=True))
        stage_done(f"{sheet_name}读取", sheet_started)
        log(f"{sheet_name}行数：{len(result[sheet_name])}")
    workbook.close()
    return result


def build_index(raw_rows: list[tuple[Any, ...]], cfg: Config):
    index: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    problem_counts = Counter()
    unknown_problems = Counter()
    type_counts = Counter()
    for row in raw_rows:
        type_value = text(row[cfg.type_col - 1] if len(row) >= cfg.type_col else None)
        group_value = text(row[cfg.group_col - 1] if len(row) >= cfg.group_col else None)
        problem = text(row[cfg.problem_col - 1] if len(row) >= cfg.problem_col else None)
        if problem not in ALLOWED_PROBLEMS:
            unknown_problems[problem] += 1
        problem_counts[problem or "空白"] += 1
        type_counts[type_value] += 1
        item = {
            "problem": problem,
            "enabled": number_or_none(row[cfg.enabled_col - 1] if len(row) >= cfg.enabled_col else None),
            "stock": number_or_none(row[cfg.stock_col - 1] if len(row) >= cfg.stock_col else None),
            "sell_excluding": number_or_none(row[cfg.sell_excluding_col - 1] if len(row) >= cfg.sell_excluding_col else None),
            "sell_with": number_or_none(row[cfg.sell_with_col - 1] if len(row) >= cfg.sell_with_col else None),
        }
        index[(type_value, group_value)].append(item)
        index[(type_value, "__ALL__")].append(item)
    if unknown_problems:
        raise RuntimeError(f"问题字段出现未知分类：{dict(unknown_problems)}")
    return index, problem_counts, type_counts


def aggregate(index: dict[tuple[str, str], list[dict[str, Any]]], types: list[str], group: str | None):
    rows: list[dict[str, Any]] = []
    group_key = "__ALL__" if group is None else group
    for type_value in types:
        rows.extend(index.get((type_value, group_key), []))
    stats: dict[str, Any] = {
        "records": len(rows),
        "built": 0,
        "stock_sku": 0,
        "sold_sku": 0,
        "not_enabled": 0,
        "numeric": Counter(),
        "sum": defaultdict(float),
    }
    for item in rows:
        problem = item["problem"]
        if problem != "未建码":
            stats["built"] += 1
        if problem in {"", "无动销"}:
            stats["stock_sku"] += 1
        if problem == "":
            stats["sold_sku"] += 1
        if problem == "未启用":
            stats["not_enabled"] += 1
        for key in ("enabled", "stock", "sell_excluding", "sell_with"):
            value = item[key]
            if value is not None:
                stats["numeric"][key] += 1
                stats["sum"][key] += value
    if stats["sold_sku"] > stats["stock_sku"] or stats["stock_sku"] > stats["built"]:
        raise RuntimeError(f"状态层级异常：已动销/有现货/已建码={stats['sold_sku']}/{stats['stock_sku']}/{stats['built']}")
    return stats


def sum_or_dash(stats: dict[str, Any], key: str):
    if stats["records"] == 0:
        return 0
    if stats["numeric"][key] == 0:
        return "-"
    total = stats["sum"][key]
    return int(total) if float(total).is_integer() else total


def write_row(worksheet, row_num: int, stats: dict[str, Any]) -> None:
    values = {
        3: stats["built"],
        4: stats["stock_sku"],
        6: stats["sold_sku"],
        8: sum_or_dash(stats, "enabled"),
        9: sum_or_dash(stats, "stock"),
        11: sum_or_dash(stats, "sell_excluding"),
        12: sum_or_dash(stats, "sell_with"),
        14: stats["not_enabled"],
    }
    for col, value in values.items():
        worksheet.cell(row_num, col).value = value
    worksheet.cell(row_num, 5).value = f"=IFERROR(D{row_num}/C{row_num},0)"
    worksheet.cell(row_num, 7).value = f"=IFERROR(F{row_num}/D{row_num},0)"
    worksheet.cell(row_num, 10).value = "-" if values[8] == "-" or values[9] == "-" else f"=IFERROR(I{row_num}/H{row_num},0)"
    worksheet.cell(row_num, 13).value = "-" if values[9] == "-" or values[11] == "-" else f"=IFERROR(K{row_num}/I{row_num},0)"


def snapshot_ab(workbook):
    return {
        sheet: {
            (row, col): workbook[sheet].cell(row, col).value
            for row in range(1, 13)
            for col in range(1, 3)
        }
        for sheet in TEMPLATE_SHEETS
    }


def validate_light(output_path: Path, before_ab, before_sheets, before_dims):
    log("开始轻量校验")
    started = now()
    workbook = load_workbook(output_path, read_only=False, data_only=False)
    try:
        if workbook.sheetnames != before_sheets:
            raise RuntimeError(f"Sheet名称或顺序变化：{workbook.sheetnames}")
        for sheet_name in TEMPLATE_SHEETS:
            worksheet = workbook[sheet_name]
            if (worksheet.max_row, worksheet.max_column) != before_dims[sheet_name]:
                raise RuntimeError(
                    f"{sheet_name}维度变化：{worksheet.max_row}x{worksheet.max_column}，原为{before_dims[sheet_name]}"
                )
            for row in range(1, 13):
                for col in range(1, 3):
                    if worksheet.cell(row, col).value != before_ab[sheet_name][(row, col)]:
                        raise RuntimeError(f"{sheet_name}!{get_column_letter(col)}{row} A/B列发生变化")
            for row in TARGET_ROWS:
                built = number_or_none(worksheet.cell(row, 3).value) or 0
                stock_sku = number_or_none(worksheet.cell(row, 4).value) or 0
                sold_sku = number_or_none(worksheet.cell(row, 6).value) or 0
                if sold_sku > stock_sku or stock_sku > built:
                    raise RuntimeError(f"{sheet_name}!{row} 已动销≤有现货≤已建码不满足")
                for col in TARGET_COLS:
                    value = worksheet.cell(row, col).value
                    if isinstance(value, str) and any(error in value for error in ERROR_LITERALS):
                        raise RuntimeError(f"{sheet_name}!{get_column_letter(col)}{row} 存在公式错误字面值：{value}")
    finally:
        workbook.close()
    stage_done("轻量校验", started)


def generate_first(source_data: dict[str, list[tuple[Any, ...]]]) -> Path:
    cfg = FIRST_CONFIG
    index, problem_counts, type_counts = build_index(source_data[cfg.source_sheet], cfg)
    log(f"问题分类数量：{dict(problem_counts)}")
    log(f"所属Sheet记录数：{dict(type_counts)}")

    template_path = BASE / cfg.template_name
    output_path = BASE / cfg.output_name

    log(f"开始加载模板：{template_path}")
    load_started = now()
    workbook = load_workbook(template_path, read_only=False, data_only=False)
    stage_done("模板加载", load_started)
    try:
        before_sheets = list(workbook.sheetnames)
        if before_sheets != TEMPLATE_SHEETS:
            raise RuntimeError(f"模板Sheet顺序不符：{before_sheets}")
        before_dims = {}
        for sheet_name in TEMPLATE_SHEETS:
            worksheet = workbook[sheet_name]
            before_dims[sheet_name] = (worksheet.max_row, worksheet.max_column)
            if before_dims[sheet_name] != (12, 14):
                raise RuntimeError(f"{sheet_name}维度不是12行14列：{before_dims[sheet_name]}")
        before_ab = snapshot_ab(workbook)

        log("开始写入C3:N12")
        write_started = now()
        for sheet_name in TEMPLATE_SHEETS:
            worksheet = workbook[sheet_name]
            if sheet_name == "汇总":
                types = cfg.summary_types
            else:
                types = [cfg.sheet_map[sheet_name]]
            for row_num in TARGET_ROWS:
                group = text(worksheet.cell(row_num, 1).value)
                stats = aggregate(index, types, None if group == "总计" else group)
                write_row(worksheet, row_num, stats)
        stage_done("写入", write_started)

        log("开始保存")
        save_started = now()
        workbook.save(output_path)
        stage_done("保存", save_started)
    finally:
        workbook.close()

    validate_light(output_path, before_ab, before_sheets, before_dims)
    log(f"输出路径：{output_path}")
    return output_path


def main() -> int:
    total_started = now()
    source_path = choose_source()
    log(f"实际源文件路径：{source_path}")
    source_data = read_source_once(source_path)
    output_path = generate_first(source_data)
    log(f"总耗时：{now() - total_started:.2f}s")
    log("A列顺序：完全未变")
    log("B列：完全未变")
    log("写入范围：仅脚本白名单C3:N12")
    log("公式错误：未发现")
    log("输出文件重新打开：成功")
    log(f"完成：{output_path}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        log(f"失败：{exc}")
        sys.exit(1)
