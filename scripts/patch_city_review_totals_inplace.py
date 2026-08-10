from __future__ import annotations

import copy
import json
import math
import os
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
STANDARD_CITIES = {"北京", "上海", "天津", "广州", "深圳", "成都", "杭州", "重庆", "南京", "长丰", "武汉"}
SHEETS = ["2-3月", "4月", "5月", "6月", "运动式补品", "汇总"]
ERROR_LITERALS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A")
OLD_PROCUREMENT_FILE = BASE / "集采品复盘（老版分工）_更新版.xlsx"
RESULT_JSON = BASE / "按城市更新版追加第11城和总计_校验结果.json"


@dataclass(frozen=True)
class Config:
    label: str
    file_name: str
    source_sheet: str
    type_col: int
    city_col: int
    enabled_col: int
    stock_col: int
    sell_excluding_col: int
    sell_with_col: int
    problem_col: int
    sheet_map: dict[str, str]
    summary_types: list[str]
    missing_city: dict[str, str]


CONFIGS = [
    Config(
        label="集采按城市",
        file_name="集采品复盘（按城市）_更新版.xlsx",
        source_sheet="集采sku汇总明细（按城市）",
        type_col=1,
        city_col=2,
        enabled_col=5,
        stock_col=6,
        sell_excluding_col=11,
        sell_with_col=12,
        problem_col=15,
        sheet_map={"2-3月": "集采2~3月", "4月": "集采4月", "5月": "集采5月", "6月": "集采6月", "运动式补品": "集采运动式补品"},
        summary_types=["集采2~3月", "集采4月", "集采5月", "集采6月", "集采运动式补品"],
        missing_city={"2-3月": "重庆", "4月": "长丰", "5月": "武汉", "6月": "长丰", "运动式补品": "武汉", "汇总": "武汉"},
    ),
    Config(
        label="地采按城市",
        file_name="地采品复盘（按城市）_更新版.xlsx",
        source_sheet="地采sku汇总明细",
        type_col=1,
        city_col=2,
        enabled_col=9,
        stock_col=10,
        sell_excluding_col=14,
        sell_with_col=15,
        problem_col=17,
        sheet_map={"2-3月": "地采品2-3月", "4月": "地采品4月", "5月": "地采品5月", "6月": "地采品6月", "运动式补品": "运动式补品地采品"},
        summary_types=["地采品2-3月", "地采品4月", "地采品5月", "地采品6月", "运动式补品地采品"],
        missing_city={"2-3月": "长丰", "4月": "上海", "5月": "长丰", "6月": "武汉", "运动式补品": "重庆", "汇总": "武汉"},
    ),
]


def log(message: str) -> None:
    print(message, flush=True)


def text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def num(value: Any) -> float | int | None:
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


def normalize_value(value: Any):
    value = num(value)
    if value is None:
        return None
    return int(value) if float(value).is_integer() else round(float(value), 8)


def choose_source() -> Path:
    excluded = {cfg.file_name for cfg in CONFIGS}
    candidates = [
        path
        for path in BASE.glob("*.xlsx")
        if path.name.startswith(SOURCE_PREFIX)
        and not path.name.startswith("~$")
        and path.name not in excluded
        and "汇总更新版" not in path.name
    ]
    if not candidates:
        raise RuntimeError("未找到新品复盘第二版源文件")
    return max(candidates, key=lambda path: path.stat().st_mtime)


def read_source_once(path: Path) -> dict[str, list[tuple[Any, ...]]]:
    log(f"读取源文件：{path}")
    wb = load_workbook(path, read_only=True, data_only=False)
    try:
        data = {}
        for cfg in CONFIGS:
            if cfg.source_sheet not in wb.sheetnames:
                raise RuntimeError(f"缺少源Sheet：{cfg.source_sheet}")
            data[cfg.source_sheet] = list(wb[cfg.source_sheet].iter_rows(min_row=2, values_only=True))
            log(f"{cfg.source_sheet}：{len(data[cfg.source_sheet])}行")
        return data
    finally:
        wb.close()


def build_index(rows: list[tuple[Any, ...]], cfg: Config):
    index = defaultdict(list)
    unknown = Counter()
    for row in rows:
        type_value = text(row[cfg.type_col - 1] if len(row) >= cfg.type_col else None)
        city = text(row[cfg.city_col - 1] if len(row) >= cfg.city_col else None)
        problem = text(row[cfg.problem_col - 1] if len(row) >= cfg.problem_col else None)
        if problem not in {"", "未建码", "未启用", "无现货", "无动销"}:
            unknown[problem] += 1
        item = {
            "problem": problem,
            "enabled": num(row[cfg.enabled_col - 1] if len(row) >= cfg.enabled_col else None),
            "stock": num(row[cfg.stock_col - 1] if len(row) >= cfg.stock_col else None),
            "sell_excluding": num(row[cfg.sell_excluding_col - 1] if len(row) >= cfg.sell_excluding_col else None),
            "sell_with": num(row[cfg.sell_with_col - 1] if len(row) >= cfg.sell_with_col else None),
        }
        index[(type_value, city)].append(item)
    if unknown:
        raise RuntimeError(f"{cfg.source_sheet} 存在未知问题分类：{dict(unknown)}")
    return index


def aggregate(index, types: list[str], city: str):
    rows = []
    for type_value in types:
        rows.extend(index.get((type_value, city), []))
    stats = {
        "records": len(rows),
        "problem_counts": Counter(item["problem"] or "空白" for item in rows),
        "built": 0,
        "stock_sku": 0,
        "sold_sku": 0,
        "not_enabled": 0,
        "sum": defaultdict(float),
        "numeric": Counter(),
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
        for key in ["enabled", "stock", "sell_excluding", "sell_with"]:
            if item[key] is not None:
                stats["numeric"][key] += 1
                stats["sum"][key] += item[key]
    if stats["sold_sku"] > stats["stock_sku"] or stats["stock_sku"] > stats["built"]:
        raise RuntimeError(f"{city} 状态层级异常：{stats}")
    return stats


def sum_or_dash(stats, key: str):
    if stats["records"] == 0:
        return 0
    if stats["numeric"][key] == 0:
        return "-"
    value = stats["sum"][key]
    return int(value) if float(value).is_integer() else round(value, 8)


def stats_to_row_values(stats):
    return {
        2: stats["records"],
        3: stats["built"],
        4: stats["stock_sku"],
        6: stats["sold_sku"],
        8: sum_or_dash(stats, "enabled"),
        9: sum_or_dash(stats, "stock"),
        11: sum_or_dash(stats, "sell_excluding"),
        12: sum_or_dash(stats, "sell_with"),
        14: stats["not_enabled"],
    }


def copy_row_style(ws, source_row: int, target_row: int) -> None:
    for col in range(1, 15):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy.copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy.copy(source.alignment)
        if source.border:
            target.border = copy.copy(source.border)
        if source.fill:
            target.fill = copy.copy(source.fill)
        if source.font:
            target.font = copy.copy(source.font)
    if ws.row_dimensions[source_row].height:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def write_city_row(ws, row: int, city: str, stats) -> dict[str, Any]:
    copy_row_style(ws, 12, row)
    ws.cell(row, 1).value = city
    values = stats_to_row_values(stats)
    for col, value in values.items():
        ws.cell(row, col).value = value
    ws.cell(row, 5).value = f"=IFERROR(D{row}/C{row},0)"
    ws.cell(row, 7).value = f"=IFERROR(F{row}/D{row},0)"
    ws.cell(row, 10).value = "-" if values[8] == "-" or values[9] == "-" else f"=IFERROR(I{row}/H{row},0)"
    ws.cell(row, 13).value = "-" if values[9] == "-" or values[11] == "-" else f"=IFERROR(K{row}/I{row},0)"
    return {
        "city": city,
        "records": stats["records"],
        "problem_counts": dict(stats["problem_counts"]),
        "B": values[2],
        "C": values[3],
        "D": values[4],
        "F": values[6],
        "H": values[8],
        "I": values[9],
        "K": values[11],
        "L": values[12],
        "N": values[14],
    }


def write_total_row(ws, row: int) -> dict[str, Any]:
    copy_row_style(ws, 13, row)
    for col in range(1, 15):
        ws.cell(row, col).font = copy.copy(ws.cell(row, col).font)
        ws.cell(row, col).font = copy.copy(ws.cell(row, col).font.copy(bold=True))
    ws.cell(row, 1).value = "总计"
    for col in [2, 3, 4, 6, 8, 9, 11, 12, 14]:
        letter = get_column_letter(col)
        ws.cell(row, col).value = f"=SUM({letter}3:{letter}13)"
    ws.cell(row, 5).value = "=IFERROR(D14/C14,0)"
    ws.cell(row, 7).value = "=IFERROR(F14/D14,0)"
    ws.cell(row, 10).value = "=IFERROR(I14/H14,0)"
    ws.cell(row, 13).value = "=IFERROR(K14/I14,0)"
    return {
        "B": f"=SUM(B3:B13)",
        "C": f"=SUM(C3:C13)",
        "D": f"=SUM(D3:D13)",
        "F": f"=SUM(F3:F13)",
        "H": f"=SUM(H3:H13)",
        "I": f"=SUM(I3:I13)",
        "K": f"=SUM(K3:K13)",
        "L": f"=SUM(L3:L13)",
        "N": f"=SUM(N3:N13)",
    }


def numeric_for_total(value: Any) -> float:
    n = num(value)
    return 0 if n is None else float(n)


def validate_temp(path: Path, cfg: Config, before_a3_a12, before_b3_n12, row13_results):
    wb = load_workbook(path, read_only=False, data_only=False)
    try:
        if wb.sheetnames != SHEETS:
            raise RuntimeError(f"{cfg.file_name} Sheet顺序变化")
        for sheet in SHEETS:
            ws = wb[sheet]
            if ws.max_row != 14 or ws.max_column != 14:
                raise RuntimeError(f"{cfg.file_name}/{sheet} 维度不是14x14：{ws.max_row}x{ws.max_column}")
            current_a = [ws.cell(row, 1).value for row in range(3, 13)]
            if current_a != before_a3_a12[sheet]:
                raise RuntimeError(f"{cfg.file_name}/{sheet} A3:A12顺序变化")
            for row in range(3, 13):
                for col in range(2, 15):
                    if ws.cell(row, col).value != before_b3_n12[sheet][(row, col)]:
                        raise RuntimeError(f"{cfg.file_name}/{sheet}!{get_column_letter(col)}{row} 被意外修改")
            if ws.cell(13, 1).value != cfg.missing_city[sheet]:
                raise RuntimeError(f"{cfg.file_name}/{sheet} A13错误：{ws.cell(13, 1).value}")
            if ws.cell(14, 1).value != "总计":
                raise RuntimeError(f"{cfg.file_name}/{sheet} A14不是总计")
            cities = [text(ws.cell(row, 1).value) for row in range(3, 14)]
            if set(cities) != STANDARD_CITIES or len(cities) != len(set(cities)):
                raise RuntimeError(f"{cfg.file_name}/{sheet} A3:A13不是11城无重复：{cities}")
            if not (numeric_for_total(ws.cell(14, 6).value) <= numeric_for_total(ws.cell(14, 4).value) <= numeric_for_total(ws.cell(14, 3).value)):
                raise RuntimeError(f"{cfg.file_name}/{sheet} 总计状态层级异常")
            expected_formulas = {
                "E14": "=IFERROR(D14/C14,0)",
                "G14": "=IFERROR(F14/D14,0)",
                "J14": "=IFERROR(I14/H14,0)",
                "M14": "=IFERROR(K14/I14,0)",
            }
            for cell, formula in expected_formulas.items():
                if ws[cell].value != formula:
                    raise RuntimeError(f"{cfg.file_name}/{sheet} {cell}公式错误：{ws[cell].value}")
            for col in [2, 3, 4, 6, 8, 9, 11, 12, 14]:
                letter = get_column_letter(col)
                expected = f"=SUM({letter}3:{letter}13)"
                if ws.cell(14, col).value != expected:
                    raise RuntimeError(f"{cfg.file_name}/{sheet} {letter}14公式错误：{ws.cell(14, col).value}")
            for row in range(3, 15):
                if not (numeric_for_total(ws.cell(row, 6).value) <= numeric_for_total(ws.cell(row, 4).value) <= numeric_for_total(ws.cell(row, 3).value)):
                    raise RuntimeError(f"{cfg.file_name}/{sheet} 第{row}行状态层级异常")
                for col in range(1, 15):
                    value = ws.cell(row, col).value
                    if isinstance(value, str) and any(error in value for error in ERROR_LITERALS):
                        raise RuntimeError(f"{cfg.file_name}/{sheet}!{get_column_letter(col)}{row} 存在错误字面值：{value}")
    finally:
        wb.close()
    load_workbook(path, read_only=True, data_only=False).close()


def patch_file(cfg: Config, index) -> dict[str, Any]:
    path = BASE / cfg.file_name
    tmp = path.with_name(path.stem + ".__tmp_patch__.xlsx")
    if tmp.exists():
        tmp.unlink()
    log(f"开始修正：{path}")
    wb = load_workbook(path, read_only=False, data_only=False)
    results = {}
    try:
        if wb.sheetnames != SHEETS:
            raise RuntimeError(f"{cfg.file_name} Sheet顺序不是指定6个Sheet")
        before_a3_a12 = {}
        before_b3_n12 = {}
        for sheet in SHEETS:
            ws = wb[sheet]
            if ws.max_column != 14 or ws.max_row not in (12, 14):
                raise RuntimeError(f"{cfg.file_name}/{sheet} 当前维度异常：{ws.max_row}x{ws.max_column}")
            before_a3_a12[sheet] = [ws.cell(row, 1).value for row in range(3, 13)]
            before_b3_n12[sheet] = {(row, col): ws.cell(row, col).value for row in range(3, 13) for col in range(2, 15)}
            types = cfg.summary_types if sheet == "汇总" else [cfg.sheet_map[sheet]]
            city = cfg.missing_city[sheet]
            stats = aggregate(index, types, city)
            row13 = write_city_row(ws, 13, city, stats)
            row14 = write_total_row(ws, 14)
            if ws.auto_filter and ws.auto_filter.ref:
                ws.auto_filter.ref = "A2:N14"
            results[sheet] = {"row13": row13, "row14": row14}
        wb.save(tmp)
    finally:
        wb.close()
    validate_temp(tmp, cfg, before_a3_a12, before_b3_n12, results)
    os.replace(tmp, path)
    load_workbook(path, read_only=True, data_only=False).close()
    return {
        "path": str(path),
        "sheets": results,
        "a3_a12_unchanged": True,
        "b3_n12_unchanged": True,
        "dimension": "14x14",
        "reopen_ok": True,
    }


def file_hash(path: Path) -> str:
    import hashlib

    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().upper()


def main() -> int:
    start = time.perf_counter()
    old_hash_before = file_hash(OLD_PROCUREMENT_FILE)
    source = choose_source()
    source_data = read_source_once(source)
    report = {"source": str(source), "old_procurement_hash_before": old_hash_before, "files": {}}
    for cfg in CONFIGS:
        index = build_index(source_data[cfg.source_sheet], cfg)
        report["files"][cfg.file_name] = patch_file(cfg, index)
    old_hash_after = file_hash(OLD_PROCUREMENT_FILE)
    report["old_procurement_hash_after"] = old_hash_after
    report["old_procurement_unchanged"] = old_hash_before == old_hash_after
    if old_hash_before != old_hash_after:
        raise RuntimeError("集采品复盘（老版分工）_更新版.xlsx 哈希发生变化")
    report["elapsed_seconds"] = round(time.perf_counter() - start, 2)
    RESULT_JSON.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    log(f"完成，校验结果：{RESULT_JSON}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
