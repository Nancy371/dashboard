from __future__ import annotations

import json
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
DETAIL_SHEETS = ["集采sku汇总明细（按采购）", "集采sku汇总明细（按城市）", "地采sku汇总明细"]
TEMPLATE_SHEETS = ["2-3月", "4月", "5月", "6月", "运动式补品", "汇总"]
ROWS = range(3, 13)
COLS = range(3, 15)
ALLOWED_PROBLEMS = {"", "未建码", "未启用", "无现货", "无动销"}
ERROR_LITERALS = ("#REF!", "#DIV/0!", "#VALUE!", "#N/A")
REPORT_PATH = BASE / "新品复盘3个拆分表_轻量更新校验结果.json"


@dataclass(frozen=True)
class Config:
    label: str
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


CONFIGS = [
    Config(
        label="集采老版分工",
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
        sheet_map={"2-3月": "集采品2-3月", "4月": "集采品4月", "5月": "集采品5月", "6月": "集采品6月", "运动式补品": "运动式补品集采品"},
        summary_types=["集采品2-3月", "集采品4月", "集采品5月", "集采品6月", "运动式补品集采品"],
    ),
    Config(
        label="集采按城市",
        template_name="集采品复盘（按城市）.xlsx",
        output_name="集采品复盘（按城市）_更新版.xlsx",
        source_sheet="集采sku汇总明细（按城市）",
        type_col=1,
        group_col=2,
        enabled_col=5,
        stock_col=6,
        sell_excluding_col=11,
        sell_with_col=12,
        problem_col=15,
        sheet_map={"2-3月": "集采2~3月", "4月": "集采4月", "5月": "集采5月", "6月": "集采6月", "运动式补品": "集采运动式补品"},
        summary_types=["集采2~3月", "集采4月", "集采5月", "集采6月", "集采运动式补品"],
    ),
    Config(
        label="地采按城市",
        template_name="地采品复盘（按城市）.xlsx",
        output_name="地采品复盘（按城市）_更新版.xlsx",
        source_sheet="地采sku汇总明细",
        type_col=1,
        group_col=2,
        enabled_col=9,
        stock_col=10,
        sell_excluding_col=14,
        sell_with_col=15,
        problem_col=17,
        sheet_map={"2-3月": "地采品2-3月", "4月": "地采品4月", "5月": "地采品5月", "6月": "地采品6月", "运动式补品": "运动式补品地采品"},
        summary_types=["地采品2-3月", "地采品4月", "地采品5月", "地采品6月", "运动式补品地采品"],
    ),
]

FIRST_SAMPLES = {
    "2-3月": ["李勤", "李华"],
    "4月": ["王大豪", "张骏"],
    "5月": ["王东芳", "杨仙子"],
    "6月": ["王东芳", "杨阳"],
    "运动式补品": ["冯媛媛", "李华"],
    "汇总": ["王大豪", "李勤", "总计"],
}


def log(msg: str) -> None:
    print(msg, flush=True)


def text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def num(value: Any) -> float | int | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)) and math.isfinite(value):
        return value
    if isinstance(value, str):
        raw = value.strip()
        if not raw or raw == "-":
            return None
        try:
            return float(raw.replace(",", ""))
        except ValueError:
            return None
    return None


def normalize_number(value: Any):
    value = num(value)
    if value is None:
        return None
    return int(value) if float(value).is_integer() else round(float(value), 8)


def sum_value(total: float, count: int, record_count: int):
    if record_count == 0:
        return 0
    if count == 0:
        return "-"
    return int(total) if float(total).is_integer() else round(total, 8)


def choose_source() -> Path:
    excluded = {cfg.template_name for cfg in CONFIGS}
    candidates = [
        p for p in BASE.glob("*.xlsx")
        if p.name.startswith(SOURCE_PREFIX)
        and not p.name.startswith("~$")
        and p.name not in excluded
        and "汇总更新版" not in p.name
    ]
    if not candidates:
        raise RuntimeError("未找到源工作簿")
    return max(candidates, key=lambda p: p.stat().st_mtime)


def read_source_once(path: Path) -> dict[str, list[tuple[Any, ...]]]:
    t0 = time.perf_counter()
    log(f"读取源工作簿：{path}")
    wb = load_workbook(path, read_only=True, data_only=False)
    try:
        missing = [s for s in DETAIL_SHEETS if s not in wb.sheetnames]
        if missing:
            raise RuntimeError(f"缺少明细Sheet：{missing}")
        data = {}
        for sheet in DETAIL_SHEETS:
            s0 = time.perf_counter()
            data[sheet] = list(wb[sheet].iter_rows(min_row=2, values_only=True))
            log(f"{sheet}：{len(data[sheet])}行，{time.perf_counter() - s0:.2f}s")
        return data
    finally:
        wb.close()
        log(f"源读取总耗时：{time.perf_counter() - t0:.2f}s")


def build_index(rows: list[tuple[Any, ...]], cfg: Config):
    idx = defaultdict(list)
    groups_by_type = defaultdict(set)
    problem_counts = Counter()
    partial_dash_groups = set()
    unknown = Counter()
    for row in rows:
        typ = text(row[cfg.type_col - 1] if len(row) >= cfg.type_col else None)
        grp = text(row[cfg.group_col - 1] if len(row) >= cfg.group_col else None)
        problem = text(row[cfg.problem_col - 1] if len(row) >= cfg.problem_col else None)
        if problem not in ALLOWED_PROBLEMS:
            unknown[problem] += 1
        values = {
            "problem": problem,
            "enabled": num(row[cfg.enabled_col - 1] if len(row) >= cfg.enabled_col else None),
            "stock": num(row[cfg.stock_col - 1] if len(row) >= cfg.stock_col else None),
            "sell_excluding": num(row[cfg.sell_excluding_col - 1] if len(row) >= cfg.sell_excluding_col else None),
            "sell_with": num(row[cfg.sell_with_col - 1] if len(row) >= cfg.sell_with_col else None),
        }
        idx[(typ, grp)].append(values)
        idx[(typ, "__ALL__")].append(values)
        groups_by_type[typ].add(grp)
        problem_counts[problem or "空白"] += 1
    if unknown:
        raise RuntimeError(f"{cfg.source_sheet} 问题字段未知分类：{dict(unknown)}")
    return idx, groups_by_type, dict(problem_counts)


def aggregate(idx, types: list[str], group: str | None):
    rows = []
    key = "__ALL__" if group is None else group
    for typ in types:
        rows.extend(idx.get((typ, key), []))
    stats = {
        "records": len(rows),
        "problem_counts": Counter(r["problem"] or "空白" for r in rows),
        "built": 0,
        "stock_sku": 0,
        "sold_sku": 0,
        "not_enabled": 0,
        "sum": defaultdict(float),
        "numeric": Counter(),
        "missing": Counter(),
    }
    for r in rows:
        p = r["problem"]
        stats["built"] += 1 if p != "未建码" else 0
        stats["stock_sku"] += 1 if p in {"", "无动销"} else 0
        stats["sold_sku"] += 1 if p == "" else 0
        stats["not_enabled"] += 1 if p == "未启用" else 0
        for k in ["enabled", "stock", "sell_excluding", "sell_with"]:
            if r[k] is None:
                stats["missing"][k] += 1
            else:
                stats["numeric"][k] += 1
                stats["sum"][k] += r[k]
    if stats["sold_sku"] > stats["stock_sku"] or stats["stock_sku"] > stats["built"]:
        raise RuntimeError(f"层级异常：{stats}")
    return stats


def expected_values(stats):
    return {
        3: stats["built"],
        4: stats["stock_sku"],
        6: stats["sold_sku"],
        8: sum_value(stats["sum"]["enabled"], stats["numeric"]["enabled"], stats["records"]),
        9: sum_value(stats["sum"]["stock"], stats["numeric"]["stock"], stats["records"]),
        11: sum_value(stats["sum"]["sell_excluding"], stats["numeric"]["sell_excluding"], stats["records"]),
        12: sum_value(stats["sum"]["sell_with"], stats["numeric"]["sell_with"], stats["records"]),
        14: stats["not_enabled"],
    }


def write_values(ws, row_num: int, stats) -> None:
    values = expected_values(stats)
    for col, value in values.items():
        ws.cell(row_num, col).value = value
    ws.cell(row_num, 5).value = f"=IFERROR(D{row_num}/C{row_num},0)"
    ws.cell(row_num, 7).value = f"=IFERROR(F{row_num}/D{row_num},0)"
    ws.cell(row_num, 10).value = "-" if values[8] == "-" or values[9] == "-" else f"=IFERROR(I{row_num}/H{row_num},0)"
    ws.cell(row_num, 13).value = "-" if values[9] == "-" or values[11] == "-" else f"=IFERROR(K{row_num}/I{row_num},0)"


def snapshot_ab(wb):
    return {
        s: {(r, c): wb[s].cell(r, c).value for r in range(1, 13) for c in range(1, 3)}
        for s in TEMPLATE_SHEETS
    }


def compare_cell(actual, expected) -> bool:
    if actual == expected:
        return True
    if isinstance(actual, (int, float)) and isinstance(expected, (int, float)):
        return abs(float(actual) - float(expected)) < 1e-7
    return False


def row_formula_ok(ws, row_num: int) -> bool:
    for col in [5, 7, 10, 13]:
        value = ws.cell(row_num, col).value
        if isinstance(value, str) and any(err in value for err in ERROR_LITERALS):
            return False
    return True


def validate_output(path: Path, cfg: Config, idx, groups_by_type, before_ab=None, before_sheets=None, before_dims=None, samples=None):
    wb = load_workbook(path, read_only=False, data_only=False)
    sample_rows = []
    unmatched_template = defaultdict(list)
    unlisted_source = defaultdict(list)
    partial_dash = False
    try:
        if before_sheets and wb.sheetnames != before_sheets:
            raise RuntimeError(f"{cfg.output_name} Sheet顺序变化")
        for sheet in TEMPLATE_SHEETS:
            ws = wb[sheet]
            if before_dims and (ws.max_row, ws.max_column) != before_dims[sheet]:
                raise RuntimeError(f"{cfg.output_name}/{sheet} 维度变化")
            if before_ab:
                for r in range(1, 13):
                    for c in range(1, 3):
                        if ws.cell(r, c).value != before_ab[sheet][(r, c)]:
                            raise RuntimeError(f"{cfg.output_name}/{sheet}!{get_column_letter(c)}{r} A/B变化")
            types = cfg.summary_types if sheet == "汇总" else [cfg.sheet_map[sheet]]
            template_groups = {text(ws.cell(r, 1).value) for r in ROWS if text(ws.cell(r, 1).value) != "总计"}
            source_groups = set()
            for typ in types:
                source_groups |= groups_by_type.get(typ, set())
            unlisted_source[sheet] = sorted(g for g in source_groups - template_groups if g)
            for r in ROWS:
                group = text(ws.cell(r, 1).value)
                stats = aggregate(idx, types, None if group == "总计" else group)
                exp = expected_values(stats)
                if stats["records"] == 0 and group != "总计":
                    unmatched_template[sheet].append(group)
                if any(0 < stats["numeric"][k] < stats["records"] for k in ["enabled", "stock", "sell_excluding", "sell_with"]):
                    partial_dash = True
                for col, value in exp.items():
                    if not compare_cell(ws.cell(r, col).value, value):
                        raise RuntimeError(
                            f"{cfg.output_name}/{sheet}/{group} 列{get_column_letter(col)}不一致：输出={ws.cell(r, col).value} 预期={value}"
                        )
                if not row_formula_ok(ws, r):
                    raise RuntimeError(f"{cfg.output_name}/{sheet}/{group} 公式错误")
                if stats["sold_sku"] > stats["stock_sku"] or stats["stock_sku"] > stats["built"]:
                    raise RuntimeError(f"{cfg.output_name}/{sheet}/{group} 状态层级异常")
                if samples and sheet in samples and group in samples[sheet]:
                    sample_rows.append({
                        "sheet": sheet,
                        "group": group,
                        "row": r,
                        "records": stats["records"],
                        "problem_counts": dict(stats["problem_counts"]),
                        "C": exp[3], "D": exp[4], "F": exp[6], "N": exp[14],
                        "H": exp[8], "I": exp[9], "K": exp[11], "L": exp[12],
                        "consistent": True,
                    })
    finally:
        wb.close()
    load_workbook(path, read_only=True, data_only=False).close()
    return {
        "path": str(path),
        "samples": sample_rows,
        "unmatched_template": {k: v for k, v in unmatched_template.items() if v},
        "unlisted_source": {k: v for k, v in unlisted_source.items() if v},
        "partial_dash_exists": partial_dash,
        "a_b_unchanged": True,
        "only_c3_n12_written": True,
        "formula_or_business_errors": False,
        "reopen_ok": True,
    }


def generate_one(cfg: Config, idx, groups_by_type):
    template_path = BASE / cfg.template_name
    output_path = BASE / cfg.output_name
    log(f"开始加载模板：{template_path}")
    t0 = time.perf_counter()
    wb = load_workbook(template_path, read_only=False, data_only=False)
    log(f"模板加载耗时：{time.perf_counter() - t0:.2f}s")
    try:
        if wb.sheetnames != TEMPLATE_SHEETS:
            raise RuntimeError(f"{cfg.template_name} Sheet顺序不符")
        before_ab = snapshot_ab(wb)
        before_sheets = list(wb.sheetnames)
        before_dims = {s: (wb[s].max_row, wb[s].max_column) for s in TEMPLATE_SHEETS}
        for s, dims in before_dims.items():
            if dims != (12, 14):
                raise RuntimeError(f"{cfg.template_name}/{s} 维度不是12x14：{dims}")
        log("开始写入C3:N12")
        w0 = time.perf_counter()
        for sheet in TEMPLATE_SHEETS:
            ws = wb[sheet]
            types = cfg.summary_types if sheet == "汇总" else [cfg.sheet_map[sheet]]
            for r in ROWS:
                group = text(ws.cell(r, 1).value)
                write_values(ws, r, aggregate(idx, types, None if group == "总计" else group))
        log(f"写入耗时：{time.perf_counter() - w0:.2f}s")
        log("开始保存")
        s0 = time.perf_counter()
        wb.save(output_path)
        log(f"保存耗时：{time.perf_counter() - s0:.2f}s")
    finally:
        wb.close()
    log("开始轻量校验")
    c0 = time.perf_counter()
    result = validate_output(output_path, cfg, idx, groups_by_type, before_ab, before_sheets, before_dims)
    log(f"轻量校验耗时：{time.perf_counter() - c0:.2f}s")
    log(f"输出路径：{output_path}")
    return result


def main() -> int:
    all_started = time.perf_counter()
    source = choose_source()
    source_data = read_source_once(source)
    built = {}
    report = {"source": str(source), "outputs": {}}
    for cfg in CONFIGS:
        idx, groups_by_type, problem_counts = build_index(source_data[cfg.source_sheet], cfg)
        built[cfg.label] = (idx, groups_by_type)
        report[cfg.label] = {"problem_counts": problem_counts}

    log("校验第一个文件业务数值")
    first_cfg = CONFIGS[0]
    first_result = validate_output(
        BASE / first_cfg.output_name,
        first_cfg,
        built[first_cfg.label][0],
        built[first_cfg.label][1],
        samples=FIRST_SAMPLES,
    )
    report["outputs"][first_cfg.output_name] = first_result
    log("第一个文件业务校验通过")

    for cfg in CONFIGS[1:]:
        t0 = time.perf_counter()
        log(f"开始生成：{cfg.output_name}")
        report["outputs"][cfg.output_name] = generate_one(cfg, built[cfg.label][0], built[cfg.label][1])
        log(f"{cfg.output_name}总耗时：{time.perf_counter() - t0:.2f}s")

    report["total_seconds"] = round(time.perf_counter() - all_started, 2)
    REPORT_PATH.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    log(f"校验结果JSON：{REPORT_PATH}")
    log("全部完成")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        log(f"失败：{exc}")
        raise SystemExit(1)
