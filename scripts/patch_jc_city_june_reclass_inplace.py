from __future__ import annotations

import json
import math
import os
import re
import time
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
BASE = Path(os.environ.get("DASHBOARD_LEGACY_RESULT_DIR", ROOT / "data-output" / "legacy-results")).resolve()
SOURCE = BASE / "6月重新梳理.xlsx"
TARGET = BASE / "集采品复盘（按城市）_更新版.xlsx"
RESULT_JSON = BASE / "集采按城市6月重新梳理修正校验结果.json"

SHEETS = ["2-3月", "4月", "5月", "6月", "运动式补品", "汇总"]
ROLLUP_SHEETS = ["2-3月", "4月", "5月", "6月", "运动式补品"]
STANDARD_CITIES = {"北京", "上海", "天津", "广州", "深圳", "成都", "杭州", "重庆", "南京", "长丰", "武汉"}
ALLOWED_PROBLEMS = {"", "未建码", "未启用", "无现货", "无动销"}
ERROR_LITERALS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A")


def log(message: str) -> None:
    print(message, flush=True)


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value)
    text = text.replace("\u00a0", "").replace("\u200b", "").replace("\ufeff", "")
    text = re.sub(r"[\s\r\n\t]+", "", text)
    return text.strip()


def display_text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def number(value: Any) -> float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)) and math.isfinite(value):
        return float(value)
    if isinstance(value, str):
        raw = value.strip()
        if not raw or raw == "-":
            return None
        try:
            return float(raw.replace(",", ""))
        except ValueError:
            return None
    return None


def int_or_float(value: float):
    return int(value) if float(value).is_integer() else round(value, 8)


def read_reclass_source():
    workbook = load_workbook(SOURCE, read_only=True, data_only=False)
    try:
        if "Sheet1" not in workbook.sheetnames:
            raise RuntimeError("6月重新梳理.xlsx 缺少 Sheet1")
        worksheet = workbook["Sheet1"]
        rows = []
        type_counts = Counter()
        city_counts = Counter()
        problem_counts = Counter()
        unknown = Counter()
        for row in range(2, worksheet.max_row + 1):
            sheet_value = clean_text(worksheet.cell(row, 1).value)
            city = clean_text(worksheet.cell(row, 2).value)
            problem = clean_text(worksheet.cell(row, 15).value)
            if not sheet_value and not city and not problem:
                continue
            type_counts[sheet_value] += 1
            city_counts[city] += 1
            problem_counts[problem or "空白"] += 1
            if problem not in ALLOWED_PROBLEMS:
                unknown[problem] += 1
            rows.append({"sheet": sheet_value, "city": city, "problem": problem})
        if dict(type_counts) != {"集采6月": len(rows)}:
            raise RuntimeError(f"A列所属Sheet不是全部集采6月：{dict(type_counts)}")
        if unknown:
            raise RuntimeError(f"O列问题字段存在未知分类：{dict(unknown)}")
        if len(rows) != 716:
            raise RuntimeError(f"6月重新梳理记录数不是716：{len(rows)}")
        missing_cities = STANDARD_CITIES - set(city_counts)
        unknown_cities = set(city_counts) - STANDARD_CITIES
        if missing_cities or unknown_cities:
            raise RuntimeError(f"B列城市异常，缺失={sorted(missing_cities)}，未知={sorted(unknown_cities)}")
        return rows, dict(type_counts), dict(city_counts), dict(problem_counts)
    finally:
        workbook.close()


def aggregate_rows(rows):
    by_city = defaultdict(list)
    for item in rows:
        by_city[item["city"]].append(item["problem"])
    result = {}
    for city, problems in by_city.items():
        counts = Counter(problem or "空白" for problem in problems)
        c = sum(1 for p in problems if p != "未建码")
        d = sum(1 for p in problems if p in {"", "无动销"})
        f = sum(1 for p in problems if p == "")
        n = sum(1 for p in problems if p == "未启用")
        result[city] = {"records": len(problems), "problem_counts": dict(counts), "C": c, "D": d, "F": f, "N": n}
    return result


def snapshot_workbook(workbook):
    result = {}
    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        result[sheet_name] = {
            "dimension": (worksheet.max_row, worksheet.max_column),
            "cells": {
                (row, col): worksheet.cell(row, col).value
                for row in range(1, worksheet.max_row + 1)
                for col in range(1, worksheet.max_column + 1)
            },
            "a3_a14": [worksheet.cell(row, 1).value for row in range(3, 15)] if worksheet.max_row >= 14 else [],
            "b_h_m": {
                (row, col): worksheet.cell(row, col).value
                for row in range(3, 15)
                for col in [2, 8, 9, 10, 11, 12, 13]
            } if worksheet.max_row >= 14 else {},
        }
    return {"sheetnames": list(workbook.sheetnames), "sheets": result}


def is_allowed_change(sheet: str, row: int, col: int) -> bool:
    if sheet not in {"6月", "汇总"}:
        return False
    if not (3 <= row <= 14):
        return False
    return 3 <= col <= 7 or col == 14


def write_status_columns(worksheet, row: int, c: int, d: int, f: int, n: int) -> None:
    worksheet.cell(row, 3).value = c
    worksheet.cell(row, 4).value = d
    worksheet.cell(row, 5).value = f"=IFERROR(D{row}/C{row},0)"
    worksheet.cell(row, 6).value = f
    worksheet.cell(row, 7).value = f"=IFERROR(F{row}/D{row},0)"
    worksheet.cell(row, 14).value = n


def patch_workbook(city_stats):
    lock = TARGET.with_name("~$" + TARGET.name)
    if lock.exists():
        raise RuntimeError(f"目标文件疑似正在被Excel打开，请关闭后重试：{lock}")
    tmp = TARGET.with_name(TARGET.stem + ".__tmp_june_reclass__.xlsx")
    if tmp.exists():
        tmp.unlink()

    workbook = load_workbook(TARGET, read_only=False, data_only=False)
    try:
        if workbook.sheetnames != SHEETS:
            raise RuntimeError(f"目标Sheet顺序异常：{workbook.sheetnames}")
        before = snapshot_workbook(workbook)
        june_ws = workbook["6月"]
        summary_ws = workbook["汇总"]
        before_june = {}
        before_summary = {}

        # 6月按新梳理表重算C/D/F/N和比例。
        for row in range(3, 14):
            city = display_text(june_ws.cell(row, 1).value)
            if city not in city_stats:
                raise RuntimeError(f"6月Sheet城市未在6月重新梳理中找到：{city}")
            old = {col: june_ws.cell(row, col).value for col in [3, 4, 6, 14]}
            stat = city_stats[city]
            before_june[city] = {"row": row, "before": old, "after": {k: stat[k] for k in ["C", "D", "F", "N"]}}
            write_status_columns(june_ws, row, stat["C"], stat["D"], stat["F"], stat["N"])
        for col in [3, 4, 6, 14]:
            letter = get_column_letter(col)
            june_ws.cell(14, col).value = f"=SUM({letter}3:{letter}13)"
        june_ws.cell(14, 5).value = "=IFERROR(D14/C14,0)"
        june_ws.cell(14, 7).value = "=IFERROR(F14/D14,0)"

        # 汇总按5个分类Sheet同城市名称重算。
        city_row_map = {}
        for sheet in ROLLUP_SHEETS:
            ws = workbook[sheet]
            city_row_map[sheet] = {display_text(ws.cell(row, 1).value): row for row in range(3, 14)}
            if set(city_row_map[sheet]) != STANDARD_CITIES:
                raise RuntimeError(f"{sheet} A3:A13不是完整11城：{sorted(city_row_map[sheet])}")
        for row in range(3, 14):
            city = display_text(summary_ws.cell(row, 1).value)
            c = d = f = n = 0
            for sheet in ROLLUP_SHEETS:
                ws = workbook[sheet]
                source_row = city_row_map[sheet][city]
                c += int(number(ws.cell(source_row, 3).value) or 0)
                d += int(number(ws.cell(source_row, 4).value) or 0)
                f += int(number(ws.cell(source_row, 6).value) or 0)
                n += int(number(ws.cell(source_row, 14).value) or 0)
            before_summary[city] = {
                "row": row,
                "before": {col: summary_ws.cell(row, col).value for col in [3, 4, 6, 14]},
                "after": {"C": c, "D": d, "F": f, "N": n},
            }
            write_status_columns(summary_ws, row, c, d, f, n)
        for col in [3, 4, 6, 14]:
            letter = get_column_letter(col)
            summary_ws.cell(14, col).value = f"=SUM({letter}3:{letter}13)"
        summary_ws.cell(14, 5).value = "=IFERROR(D14/C14,0)"
        summary_ws.cell(14, 7).value = "=IFERROR(F14/D14,0)"

        workbook.save(tmp)
    finally:
        workbook.close()
    return tmp, before, before_june, before_summary


def validate_tmp(tmp: Path, before, city_stats, before_june, before_summary):
    workbook = load_workbook(tmp, read_only=False, data_only=False)
    try:
        if workbook.sheetnames != before["sheetnames"]:
            raise RuntimeError("Sheet名称或顺序发生变化")
        for sheet in before["sheetnames"]:
            worksheet = workbook[sheet]
            old_sheet = before["sheets"][sheet]
            if (worksheet.max_row, worksheet.max_column) != old_sheet["dimension"]:
                raise RuntimeError(f"{sheet} 维度发生变化")
            old_cells = old_sheet["cells"]
            for (row, col), old_value in old_cells.items():
                new_value = worksheet.cell(row, col).value
                if is_allowed_change(sheet, row, col):
                    continue
                if new_value != old_value:
                    raise RuntimeError(f"白名单外变化：{sheet}!{get_column_letter(col)}{row}")
            if sheet in {"6月", "汇总"}:
                if [worksheet.cell(row, 1).value for row in range(3, 15)] != old_sheet["a3_a14"]:
                    raise RuntimeError(f"{sheet} A3:A14发生变化")
                for key, old_value in old_sheet["b_h_m"].items():
                    row, col = key
                    if worksheet.cell(row, col).value != old_value:
                        raise RuntimeError(f"{sheet}!{get_column_letter(col)}{row} B或H:M发生变化")
        june_ws = workbook["6月"]
        source_totals = {"C": 0, "D": 0, "F": 0, "N": 0}
        for row in range(3, 14):
            city = display_text(june_ws.cell(row, 1).value)
            stat = city_stats[city]
            for col, key in [(3, "C"), (4, "D"), (6, "F"), (14, "N")]:
                if june_ws.cell(row, col).value != stat[key]:
                    raise RuntimeError(f"6月/{city}/{key}不一致")
                source_totals[key] += stat[key]
            if not (stat["F"] <= stat["D"] <= stat["C"] <= int(number(june_ws.cell(row, 2).value) or 0)):
                raise RuntimeError(f"6月/{city} F≤D≤C≤B不满足")
        if june_ws["C14"].value != "=SUM(C3:C13)" or june_ws["D14"].value != "=SUM(D3:D13)" or june_ws["F14"].value != "=SUM(F3:F13)" or june_ws["N14"].value != "=SUM(N3:N13)":
            raise RuntimeError("6月总计公式错误")
        if source_totals != {k: sum(v["after"][k] for v in before_june.values()) for k in ["C", "D", "F", "N"]}:
            raise RuntimeError("6月源总计校验异常")

        summary_ws = workbook["汇总"]
        for row in range(3, 14):
            city = display_text(summary_ws.cell(row, 1).value)
            after = before_summary[city]["after"]
            for col, key in [(3, "C"), (4, "D"), (6, "F"), (14, "N")]:
                if summary_ws.cell(row, col).value != after[key]:
                    raise RuntimeError(f"汇总/{city}/{key}不一致")
            if not (after["F"] <= after["D"] <= after["C"] <= int(number(summary_ws.cell(row, 2).value) or 0)):
                raise RuntimeError(f"汇总/{city} F≤D≤C≤B不满足")
        for ws in [june_ws, summary_ws]:
            for row in range(3, 15):
                if ws.cell(row, 5).value != f"=IFERROR(D{row}/C{row},0)":
                    raise RuntimeError(f"{ws.title}!E{row}公式错误")
                if ws.cell(row, 7).value != f"=IFERROR(F{row}/D{row},0)":
                    raise RuntimeError(f"{ws.title}!G{row}公式错误")
                for col in range(1, 15):
                    value = ws.cell(row, col).value
                    if isinstance(value, str) and any(error in value for error in ERROR_LITERALS):
                        raise RuntimeError(f"{ws.title}!{get_column_letter(col)}{row}存在错误字面值")
        for sheet in ["2-3月", "4月", "5月", "运动式补品"]:
            for (row, col), old_value in before["sheets"][sheet]["cells"].items():
                if workbook[sheet].cell(row, col).value != old_value:
                    raise RuntimeError(f"{sheet}发生变化")
    finally:
        workbook.close()
    load_workbook(tmp, read_only=True, data_only=False).close()


def total_after_map(change_map):
    result = {"before": {"C": 0, "D": 0, "F": 0, "N": 0}, "after": {"C": 0, "D": 0, "F": 0, "N": 0}}
    col_key = {3: "C", 4: "D", 6: "F", 14: "N"}
    for item in change_map.values():
        for col, key in col_key.items():
            result["before"][key] += int(number(item["before"][col]) or 0)
            result["after"][key] += int(number(item["after"][key]) or 0)
    return result


def main():
    start = time.perf_counter()
    rows, type_counts, city_counts, problem_counts = read_reclass_source()
    city_stats = aggregate_rows(rows)
    tmp, before, before_june, before_summary = patch_workbook(city_stats)
    validate_tmp(tmp, before, city_stats, before_june, before_summary)
    os.replace(tmp, TARGET)
    load_workbook(TARGET, read_only=True, data_only=False).close()
    result = {
        "source": str(SOURCE),
        "target": str(TARGET),
        "record_count": len(rows),
        "type_counts": type_counts,
        "city_counts": city_counts,
        "problem_counts": problem_counts,
        "june_changes": before_june,
        "summary_changes": before_summary,
        "june_total": total_after_map(before_june),
        "summary_total": total_after_map(before_summary),
        "a_order_unchanged": True,
        "only_allowed_ranges_changed": True,
        "b_and_h_to_m_unchanged": True,
        "other_four_sheets_unchanged": True,
        "formula_errors": False,
        "reopen_ok": True,
        "elapsed_seconds": round(time.perf_counter() - start, 2),
    }
    RESULT_JSON.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    log(f"完成：{TARGET}")
    log(f"校验结果：{RESULT_JSON}")


if __name__ == "__main__":
    main()
