from __future__ import annotations

import copy
import json
import math
import os
import time
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
BASE = Path(os.environ.get("DASHBOARD_LEGACY_RESULT_DIR", ROOT / "data-output" / "legacy-results")).resolve()
JC_FILE = BASE / "集采品复盘（按城市）_更新版.xlsx"
DC_FILE = BASE / "地采品复盘（按城市）_更新版.xlsx"
TARGET_FILE = BASE / "全量新品汇总表.xlsx"
RESULT_JSON = BASE / "全量新品汇总表_集采地采汇总校验结果.json"

STANDARD_CITIES = ["北京", "上海", "天津", "广州", "深圳", "成都", "杭州", "重庆", "南京", "长丰", "武汉"]
QUANTITY_COLS = [2, 3, 4, 6, 8, 9, 11, 12, 14]
RATIO_FORMULAS = {
    5: ("D", "C"),
    7: ("F", "D"),
    10: ("I", "H"),
    13: ("K", "I"),
}
ERROR_LITERALS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A")


def text(value: Any) -> str:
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


def out_number(value: float):
    return int(value) if float(value).is_integer() else round(value, 8)


def add_values(left: Any, right: Any):
    a = number(left)
    b = number(right)
    if a is None and b is None:
        return "-", "both_missing"
    if a is None:
        return out_number(b), "partial_missing"
    if b is None:
        return out_number(a), "partial_missing"
    return out_number(a + b), "ok"


def numeric_for_sum(value: Any) -> float:
    n = number(value)
    return 0.0 if n is None else n


def read_input_summary(path: Path) -> dict[str, dict[int, Any]]:
    wb = load_workbook(path, read_only=True, data_only=False)
    try:
        if "汇总" not in wb.sheetnames:
            raise RuntimeError(f"{path.name} 缺少“汇总”Sheet")
        ws = wb["汇总"]
        if ws.max_row != 14 or ws.max_column != 14:
            raise RuntimeError(f"{path.name}/汇总 维度不是14x14：{ws.max_row}x{ws.max_column}")
        if any(text(ws.cell(row, 1).value) == "" for row in range(3, 14)):
            raise RuntimeError(f"{path.name}/汇总 A3:A13存在空城市")
        cities = [text(ws.cell(row, 1).value) for row in range(3, 14)]
        if set(cities) != set(STANDARD_CITIES) or len(cities) != len(set(cities)):
            raise RuntimeError(f"{path.name}/汇总 A3:A13不是完整11城且无重复：{cities}")
        if text(ws.cell(14, 1).value) != "总计":
            raise RuntimeError(f"{path.name}/汇总 A14不是总计")
        data = {}
        for row in range(3, 14):
            city = text(ws.cell(row, 1).value)
            data[city] = {col: ws.cell(row, col).value for col in QUANTITY_COLS}
        data["总计"] = {col: ws.cell(14, col).value for col in QUANTITY_COLS}
        return data
    finally:
        wb.close()


def snapshot_target(wb):
    ws = wb["Sheet1"]
    return {
        "sheetnames": list(wb.sheetnames),
        "dimension": (ws.max_row, ws.max_column),
        "a1_a14": {row: ws.cell(row, 1).value for row in range(1, 15)},
        "outside": {
            (row, col): ws.cell(row, col).value
            for row in range(1, ws.max_row + 1)
            for col in range(1, ws.max_column + 1)
            if not (3 <= row <= 14 and 2 <= col <= 14)
        },
    }


def copy_cell_style(source, target) -> None:
    if source.has_style:
        target._style = copy.copy(source._style)
    target.number_format = source.number_format
    target.alignment = copy.copy(source.alignment)
    target.border = copy.copy(source.border)
    target.fill = copy.copy(source.fill)
    target.font = copy.copy(source.font)


def write_target(jc_data, dc_data):
    lock = TARGET_FILE.with_name("~$" + TARGET_FILE.name)
    if lock.exists():
        raise RuntimeError(f"目标文件疑似正在被Excel打开，请关闭后重试：{lock}")

    wb = load_workbook(TARGET_FILE, read_only=False, data_only=False)
    tmp = TARGET_FILE.with_name(TARGET_FILE.stem + ".__tmp_update__.xlsx")
    if tmp.exists():
        tmp.unlink()
    try:
        if wb.sheetnames != ["Sheet1"]:
            raise RuntimeError(f"目标Sheet名称或顺序异常：{wb.sheetnames}")
        ws = wb["Sheet1"]
        if ws.max_row != 14 or ws.max_column != 14:
            raise RuntimeError(f"目标表维度不是14x14：{ws.max_row}x{ws.max_column}")
        expected_a = [None, None, "北京", "上海", "天津", "广州", "深圳", "成都", "杭州", "重庆", "南京", "长丰", "武汉", "总计"]
        actual_a = [ws.cell(row, 1).value for row in range(1, 15)]
        if actual_a[2:] != expected_a[2:]:
            raise RuntimeError(f"目标A3:A14顺序不符：{actual_a[2:]}")
        before = snapshot_target(wb)
        partial_missing = []
        both_missing = []
        row_results = {}
        for row in range(3, 14):
            city = text(ws.cell(row, 1).value)
            row_results[city] = {}
            for col in QUANTITY_COLS:
                value, status = add_values(jc_data[city][col], dc_data[city][col])
                ws.cell(row, col).value = value
                row_results[city][get_column_letter(col)] = value
                if status == "partial_missing":
                    partial_missing.append(f"{city}{get_column_letter(col)}")
                elif status == "both_missing":
                    both_missing.append(f"{city}{get_column_letter(col)}")
            for col, (numerator, denominator) in RATIO_FORMULAS.items():
                ws.cell(row, col).value = f"=IFERROR({numerator}{row}/{denominator}{row},0)"
        for col in QUANTITY_COLS:
            letter = get_column_letter(col)
            ws.cell(14, col).value = f"=SUM({letter}3:{letter}13)"
        ws.cell(14, 5).value = "=IFERROR(D14/C14,0)"
        ws.cell(14, 7).value = "=IFERROR(F14/D14,0)"
        ws.cell(14, 10).value = "=IFERROR(I14/H14,0)"
        ws.cell(14, 13).value = "=IFERROR(K14/I14,0)"
        wb.save(tmp)
    finally:
        wb.close()
    return tmp, before, partial_missing, both_missing, row_results


def validate_temp(tmp: Path, before, jc_data, dc_data):
    wb = load_workbook(tmp, read_only=False, data_only=False)
    try:
        if wb.sheetnames != before["sheetnames"]:
            raise RuntimeError("目标Sheet名称或顺序发生变化")
        ws = wb["Sheet1"]
        if (ws.max_row, ws.max_column) != before["dimension"]:
            raise RuntimeError(f"目标维度变化：{ws.max_row}x{ws.max_column}")
        for row, value in before["a1_a14"].items():
            if ws.cell(row, 1).value != value:
                raise RuntimeError(f"A{row}发生变化")
        for (row, col), value in before["outside"].items():
            if ws.cell(row, col).value != value:
                raise RuntimeError(f"B3:N14以外变化：{get_column_letter(col)}{row}")
        total_from_rows = {}
        total_from_inputs = {}
        for col in QUANTITY_COLS:
            total_from_rows[col] = sum(numeric_for_sum(ws.cell(row, col).value) for row in range(3, 14))
            total_from_inputs[col] = sum(numeric_for_sum(jc_data[city][col]) + numeric_for_sum(dc_data[city][col]) for city in STANDARD_CITIES)
            if abs(total_from_rows[col] - total_from_inputs[col]) > 1e-7:
                raise RuntimeError(f"{get_column_letter(col)}列城市汇总与输入总和不一致")
            letter = get_column_letter(col)
            if ws.cell(14, col).value != f"=SUM({letter}3:{letter}13)":
                raise RuntimeError(f"{letter}14公式错误：{ws.cell(14, col).value}")
        expected_formulas = {"E14": "=IFERROR(D14/C14,0)", "G14": "=IFERROR(F14/D14,0)", "J14": "=IFERROR(I14/H14,0)", "M14": "=IFERROR(K14/I14,0)"}
        for cell, formula in expected_formulas.items():
            if ws[cell].value != formula:
                raise RuntimeError(f"{cell}公式错误：{ws[cell].value}")
        for row in range(3, 15):
            if row < 14:
                c = numeric_for_sum(ws.cell(row, 3).value)
                d = numeric_for_sum(ws.cell(row, 4).value)
                f = numeric_for_sum(ws.cell(row, 6).value)
                if not (f <= d <= c):
                    raise RuntimeError(f"第{row}行 已动销≤有现货≤已建码 不满足")
            for col in range(2, 15):
                value = ws.cell(row, col).value
                if isinstance(value, str) and any(err in value for err in ERROR_LITERALS):
                    raise RuntimeError(f"{get_column_letter(col)}{row}存在错误字面值：{value}")
        return {
            "total_from_rows": {get_column_letter(k): out_number(v) for k, v in total_from_rows.items()},
            "total_from_inputs": {get_column_letter(k): out_number(v) for k, v in total_from_inputs.items()},
        }
    finally:
        wb.close()
    load_workbook(tmp, read_only=True, data_only=False).close()


def main():
    start = time.perf_counter()
    jc_data = read_input_summary(JC_FILE)
    dc_data = read_input_summary(DC_FILE)
    tmp, before, partial_missing, both_missing, row_results = write_target(jc_data, dc_data)
    validation = validate_temp(tmp, before, jc_data, dc_data)
    os.replace(tmp, TARGET_FILE)
    load_workbook(TARGET_FILE, read_only=True, data_only=False).close()
    result = {
        "inputs": [str(JC_FILE), str(DC_FILE)],
        "target": str(TARGET_FILE),
        "input_city_complete": True,
        "target_a_unchanged": True,
        "only_b3_n14_changed": True,
        "partial_missing": partial_missing,
        "both_missing": both_missing,
        "row_results": row_results,
        "validation": validation,
        "elapsed_seconds": round(time.perf_counter() - start, 2),
    }
    RESULT_JSON.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"完成：{TARGET_FILE}")
    print(f"校验结果：{RESULT_JSON}")


if __name__ == "__main__":
    main()
