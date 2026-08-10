from __future__ import annotations

import copy
import math
import os
import shutil
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
BASE = Path(os.environ.get("DASHBOARD_LEGACY_RESULT_DIR", ROOT / "data-output" / "legacy-results")).resolve()
SOURCE_PREFIX = "新品复盘第二版"
REQUIRED_SOURCE_SHEETS = [
    "集采sku汇总明细（按采购）",
    "集采sku汇总明细（按城市）",
    "地采sku汇总明细",
]
TEMPLATE_SHEETS = ["2-3月", "4月", "5月", "6月", "运动式补品", "汇总"]
TARGET_ROWS = range(3, 13)
TARGET_COLS = range(3, 15)
ALLOWED_PROBLEMS = {"未建码", "未启用", "无现货", "无动销", ""}
REPORT = BASE / "新品复盘3个拆分表_汇总更新校验报告.md"


@dataclass(frozen=True)
class WorkbookConfig:
    template_name: str
    output_name: str
    source_sheet: str
    type_col: int
    group_col: int
    enabled_col: int
    stock_col: int
    sell_excluding_yipan_col: int
    sell_with_yipan_col: int
    problem_col: int
    sheet_map: dict[str, str]
    summary_types: list[str]
    group_label: str


CONFIGS = [
    WorkbookConfig(
        template_name="集采品复盘（老版分工）.xlsx",
        output_name="集采品复盘（老版分工）_更新版.xlsx",
        source_sheet="集采sku汇总明细（按采购）",
        type_col=1,
        group_col=2,
        enabled_col=11,
        stock_col=12,
        sell_excluding_yipan_col=16,
        sell_with_yipan_col=17,
        problem_col=20,
        sheet_map={
            "2-3月": "集采品2-3月",
            "4月": "集采品4月",
            "5月": "集采品5月",
            "6月": "集采品6月",
            "运动式补品": "运动式补品集采品",
        },
        summary_types=["集采品2-3月", "集采品4月", "集采品5月", "集采品6月", "运动式补品集采品"],
        group_label="采购",
    ),
    WorkbookConfig(
        template_name="集采品复盘（按城市）.xlsx",
        output_name="集采品复盘（按城市）_更新版.xlsx",
        source_sheet="集采sku汇总明细（按城市）",
        type_col=1,
        group_col=2,
        enabled_col=5,
        stock_col=6,
        sell_excluding_yipan_col=11,
        sell_with_yipan_col=12,
        problem_col=15,
        sheet_map={
            "2-3月": "集采2~3月",
            "4月": "集采4月",
            "5月": "集采5月",
            "6月": "集采6月",
            "运动式补品": "集采运动式补品",
        },
        summary_types=["集采2~3月", "集采4月", "集采5月", "集采6月", "集采运动式补品"],
        group_label="城市",
    ),
    WorkbookConfig(
        template_name="地采品复盘（按城市）.xlsx",
        output_name="地采品复盘（按城市）_更新版.xlsx",
        source_sheet="地采sku汇总明细",
        type_col=1,
        group_col=2,
        enabled_col=9,
        stock_col=10,
        sell_excluding_yipan_col=14,
        sell_with_yipan_col=15,
        problem_col=17,
        sheet_map={
            "2-3月": "地采品2-3月",
            "4月": "地采品4月",
            "5月": "地采品5月",
            "6月": "地采品6月",
            "运动式补品": "运动式补品地采品",
        },
        summary_types=["地采品2-3月", "地采品4月", "地采品5月", "地采品6月", "运动式补品地采品"],
        group_label="城市",
    ),
]


def text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def number_or_none(value: Any) -> float | int | None:
    if is_number(value):
        return value
    if isinstance(value, str):
        value = value.strip()
        if not value or value == "-":
            return None
        try:
            return float(value.replace(",", ""))
        except ValueError:
            return None
    return None


def cell_snapshot(ws) -> dict[str, Any]:
    return {
        f"{get_column_letter(col)}{row}": ws.cell(row, col).value
        for row in range(1, ws.max_row + 1)
        for col in range(1, ws.max_column + 1)
    }


def find_source() -> Path:
    excluded = {cfg.template_name for cfg in CONFIGS}
    candidates: list[Path] = []
    for path in BASE.glob("*.xlsx"):
        name = path.name
        if name.startswith("~$"):
            continue
        if name in excluded:
            continue
        if "汇总更新版" in name:
            continue
        if not name.startswith(SOURCE_PREFIX):
            continue
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            if all(sheet in wb.sheetnames for sheet in REQUIRED_SOURCE_SHEETS):
                candidates.append(path)
        finally:
            try:
                wb.close()
            except Exception:
                pass
    if not candidates:
        raise RuntimeError("未找到包含三个SKU明细Sheet的新品复盘第二版工作簿。")
    return max(candidates, key=lambda p: p.stat().st_mtime)


def read_source_rows(source_path: Path, cfg: WorkbookConfig):
    wb = load_workbook(source_path, read_only=True, data_only=True)
    ws = wb[cfg.source_sheet]
    rows = []
    unknown_problems = Counter()
    problem_counts = Counter()
    type_counts = Counter()
    numeric_dash_counts = Counter()
    for row in range(2, ws.max_row + 1):
        type_value = text(ws.cell(row, cfg.type_col).value)
        group_value = text(ws.cell(row, cfg.group_col).value)
        problem = text(ws.cell(row, cfg.problem_col).value)
        if problem not in ALLOWED_PROBLEMS:
            unknown_problems[problem] += 1
        problem_counts[problem or "空白"] += 1
        type_counts[type_value] += 1
        nums = {}
        for key, col in [
            ("enabled", cfg.enabled_col),
            ("stock", cfg.stock_col),
            ("sell_excluding_yipan", cfg.sell_excluding_yipan_col),
            ("sell_with_yipan", cfg.sell_with_yipan_col),
        ]:
            raw = ws.cell(row, col).value
            num = number_or_none(raw)
            nums[key] = num
            if num is None:
                numeric_dash_counts[key] += 1
        rows.append({"type": type_value, "group": group_value, "problem": problem, **nums})
    wb.close()
    return rows, unknown_problems, problem_counts, type_counts, numeric_dash_counts


def aggregate(rows: list[dict[str, Any]], types: set[str], group: str | None):
    selected = [r for r in rows if r["type"] in types and (group is None or r["group"] == group)]
    stats: dict[str, Any] = {
        "records": len(selected),
        "built": 0,
        "in_stock_sku": 0,
        "sold_sku": 0,
        "not_enabled": 0,
        "numeric_counts": Counter(),
        "missing_counts": Counter(),
        "sums": {},
    }
    for r in selected:
        problem = r["problem"]
        if problem != "未建码":
            stats["built"] += 1
        if problem in {"", "无动销"}:
            stats["in_stock_sku"] += 1
        if problem == "":
            stats["sold_sku"] += 1
        if problem == "未启用":
            stats["not_enabled"] += 1
        for key in ["enabled", "stock", "sell_excluding_yipan", "sell_with_yipan"]:
            value = r[key]
            if value is None:
                stats["missing_counts"][key] += 1
            else:
                stats["numeric_counts"][key] += 1
                stats["sums"][key] = stats["sums"].get(key, 0) + value
    if stats["sold_sku"] > stats["in_stock_sku"] or stats["in_stock_sku"] > stats["built"]:
        raise RuntimeError(f"状态层级异常：{group or '总计'} {stats}")
    return stats


def sum_or_dash(stats: dict[str, Any], key: str):
    if stats["records"] == 0:
        return 0
    if stats["numeric_counts"][key] == 0:
        return "-"
    return stats["sums"].get(key, 0)


def write_result_row(ws, row: int, stats: dict[str, Any]):
    values = {
        3: stats["built"],
        4: stats["in_stock_sku"],
        6: stats["sold_sku"],
        8: sum_or_dash(stats, "enabled"),
        9: sum_or_dash(stats, "stock"),
        11: sum_or_dash(stats, "sell_excluding_yipan"),
        12: sum_or_dash(stats, "sell_with_yipan"),
        14: stats["not_enabled"],
    }
    for col, value in values.items():
        ws.cell(row, col).value = value
    ws.cell(row, 5).value = f"=IFERROR(D{row}/C{row},0)"
    ws.cell(row, 7).value = f"=IFERROR(F{row}/D{row},0)"
    ws.cell(row, 10).value = "-" if values[8] == "-" or values[9] == "-" else f"=IFERROR(I{row}/H{row},0)"
    ws.cell(row, 13).value = "-" if values[9] == "-" or values[11] == "-" else f"=IFERROR(K{row}/I{row},0)"


def diff_outside_whitelist(before: dict[str, Any], after: dict[str, Any], sheet_name: str):
    diffs = []
    all_cells = set(before) | set(after)
    for cell in sorted(all_cells):
        col_letters = "".join(ch for ch in cell if ch.isalpha())
        row_num = int("".join(ch for ch in cell if ch.isdigit()))
        col_num = 0
        for ch in col_letters:
            col_num = col_num * 26 + ord(ch) - ord("A") + 1
        allowed = sheet_name in TEMPLATE_SHEETS and row_num in TARGET_ROWS and col_num in TARGET_COLS
        if allowed:
            continue
        if before.get(cell) != after.get(cell):
            diffs.append((cell, before.get(cell), after.get(cell)))
    return diffs


def update_workbook(source_rows, cfg: WorkbookConfig, report_lines: list[str]):
    template_path = BASE / cfg.template_name
    output_path = BASE / cfg.output_name
    if not template_path.exists():
        raise RuntimeError(f"缺少模板：{template_path}")
    wb_template = load_workbook(template_path, data_only=False)
    if wb_template.sheetnames != TEMPLATE_SHEETS:
        raise RuntimeError(f"{cfg.template_name} Sheet顺序不是指定6个Sheet：{wb_template.sheetnames}")
    for sheet in TEMPLATE_SHEETS:
        ws = wb_template[sheet]
        if ws.max_row != 12 or ws.max_column < 14:
            raise RuntimeError(f"{cfg.template_name}/{sheet} 结构异常：{ws.max_row}行 {ws.max_column}列")
        a_values = [text(ws.cell(row, 1).value) for row in TARGET_ROWS]
        duplicates = [key for key, count in Counter(a_values).items() if key and count > 1]
        if duplicates:
            raise RuntimeError(f"{cfg.template_name}/{sheet} A3:A12存在重复对象：{duplicates}")
    before_snapshots = {sheet: cell_snapshot(wb_template[sheet]) for sheet in wb_template.sheetnames}
    a_b_snapshots = {
        sheet: {(row, col): wb_template[sheet].cell(row, col).value for row in range(1, 13) for col in range(1, 3)}
        for sheet in TEMPLATE_SHEETS
    }

    rows = source_rows[cfg.source_sheet]
    detail_groups_by_type = defaultdict(set)
    for r in rows:
        detail_groups_by_type[r["type"]].add(r["group"])

    report_lines.append(f"\n## {cfg.output_name}")
    report_lines.append(f"- 模板：{template_path}")
    report_lines.append(f"- 输出：{output_path}")

    match_rows: dict[tuple[str, str], int] = {}
    unlisted: dict[str, list[str]] = {}
    no_records: dict[str, list[str]] = {}
    c_gt_b = []
    numeric_report: list[str] = []

    for sheet in TEMPLATE_SHEETS:
        ws = wb_template[sheet]
        a_order = [ws.cell(row, 1).value for row in TARGET_ROWS]
        report_lines.append(f"- {sheet} A3:A12顺序：{a_order}")
        if sheet == "汇总":
            type_set = set(cfg.summary_types)
        else:
            type_set = {cfg.sheet_map[sheet]}
        template_groups = {text(ws.cell(row, 1).value) for row in TARGET_ROWS if text(ws.cell(row, 1).value) != "总计"}
        source_groups = set()
        for type_value in type_set:
            source_groups |= detail_groups_by_type.get(type_value, set())
        unlisted[sheet] = sorted(g for g in source_groups - template_groups if g)
        no_records[sheet] = []

        for row in TARGET_ROWS:
            group = text(ws.cell(row, 1).value)
            stats = aggregate(rows, type_set, None if group == "总计" else group)
            match_rows[(sheet, group)] = stats["records"]
            if stats["records"] == 0 and group != "总计":
                no_records[sheet].append(group)
            write_result_row(ws, row, stats)
            b_val = number_or_none(ws.cell(row, 2).value)
            c_val = number_or_none(ws.cell(row, 3).value)
            if b_val is not None and c_val is not None and c_val > b_val:
                c_gt_b.append(f"{sheet}!A{row}={group}: C={c_val} > B={b_val}")
            numeric_report.append(
                f"{sheet}/{group}: records={stats['records']}, "
                f"有效数值(enabled/stock/excl/with)="
                f"{stats['numeric_counts']['enabled']}/{stats['numeric_counts']['stock']}/"
                f"{stats['numeric_counts']['sell_excluding_yipan']}/{stats['numeric_counts']['sell_with_yipan']}, "
                f"'-'或空(enabled/stock/excl/with)="
                f"{stats['missing_counts']['enabled']}/{stats['missing_counts']['stock']}/"
                f"{stats['missing_counts']['sell_excluding_yipan']}/{stats['missing_counts']['sell_with_yipan']}"
            )

    wb_template.save(output_path)
    wb_template.close()

    wb_after = load_workbook(output_path, data_only=False)
    if wb_after.sheetnames != TEMPLATE_SHEETS:
        raise RuntimeError(f"{cfg.output_name} 输出后Sheet顺序变化。")
    after_snapshots = {sheet: cell_snapshot(wb_after[sheet]) for sheet in wb_after.sheetnames}
    outside_diffs = []
    ab_changed = []
    formulas_bad = []
    for sheet in TEMPLATE_SHEETS:
        ws = wb_after[sheet]
        for key, before_value in a_b_snapshots[sheet].items():
            if ws.cell(*key).value != before_value:
                ab_changed.append((sheet, key, before_value, ws.cell(*key).value))
        outside_diffs.extend((sheet, *item) for item in diff_outside_whitelist(before_snapshots[sheet], after_snapshots[sheet], sheet))
        for row in TARGET_ROWS:
            expected = {
                5: f"=IFERROR(D{row}/C{row},0)",
                7: f"=IFERROR(F{row}/D{row},0)",
            }
            for col, formula in expected.items():
                if ws.cell(row, col).value != formula:
                    formulas_bad.append(f"{sheet}!{get_column_letter(col)}{row}={ws.cell(row, col).value}")
            for col in [10, 13]:
                value = ws.cell(row, col).value
                if value != "-" and not (isinstance(value, str) and value.startswith("=IFERROR(")):
                    formulas_bad.append(f"{sheet}!{get_column_letter(col)}{row}={value}")
    wb_after.close()
    if ab_changed:
        raise RuntimeError(f"{cfg.output_name} A/B列发生变化：{ab_changed[:5]}")
    if outside_diffs:
        raise RuntimeError(f"{cfg.output_name} 白名单外单元格变化：{outside_diffs[:5]}")
    if formulas_bad:
        raise RuntimeError(f"{cfg.output_name} 公式检查异常：{formulas_bad[:10]}")
    load_workbook(output_path, read_only=True).close()

    report_lines.append("- A1:B12校验：完全一致")
    report_lines.append("- C3:N12之外单元格校验：无变化")
    report_lines.append("- 输出文件重新打开：成功")
    report_lines.append("- A列对象匹配明细记录数：")
    for (sheet, group), count in sorted(match_rows.items()):
        report_lines.append(f"  - {sheet}/{group}: {count}")
    report_lines.append("- 模板未列出但明细存在的对象：")
    for sheet, values in unlisted.items():
        report_lines.append(f"  - {sheet}: {values if values else '无'}")
    report_lines.append("- 模板列出但明细无记录的对象：")
    for sheet, values in no_records.items():
        report_lines.append(f"  - {sheet}: {values if values else '无'}")
    report_lines.append("- 每个分组有效门店数值和'-'/空数量：")
    for line in numeric_report:
        report_lines.append(f"  - {line}")
    report_lines.append("- C>B记录：")
    if c_gt_b:
        for line in c_gt_b:
            report_lines.append(f"  - {line}")
    else:
        report_lines.append("  - 无")
    report_lines.append("- 公式错误检查：无")
    return output_path, c_gt_b, unlisted, no_records


def main():
    source_path = find_source()
    source_mtime = datetime.fromtimestamp(source_path.stat().st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    source_rows = {}
    report_lines = [
        "# 新品复盘3个拆分表_汇总更新校验报告",
        "",
        f"- 生成时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- 实际读取明细工作簿：{source_path}",
        f"- 明细工作簿修改时间：{source_mtime}",
    ]
    blockers = []
    for cfg in CONFIGS:
        rows, unknown, problem_counts, type_counts, numeric_dash_counts = read_source_rows(source_path, cfg)
        if unknown:
            blockers.append(f"{cfg.source_sheet} 问题字段出现未知分类：{dict(unknown)}")
        source_rows[cfg.source_sheet] = rows
        report_lines.append(f"\n## 明细Sheet：{cfg.source_sheet}")
        report_lines.append(f"- 问题分类数量：{dict(problem_counts)}")
        report_lines.append(f"- 所属Sheet/所属类型实际值及记录数：{dict(type_counts)}")
        report_lines.append(f"- 门店数值字段'-'/空/NULL数量：{dict(numeric_dash_counts)}")
        expected_types = set(cfg.summary_types)
        actual_types = set(type_counts)
        unknown_types = sorted(t for t in actual_types if t and t not in expected_types)
        if unknown_types:
            report_lines.append(f"- 不参与本次映射的所属值：{unknown_types}")
    if blockers:
        raise RuntimeError("; ".join(blockers))

    output_paths = []
    all_c_gt_b = []
    all_unlisted = {}
    all_no_records = {}
    for cfg in CONFIGS:
        output_path, c_gt_b, unlisted, no_records = update_workbook(source_rows, cfg, report_lines)
        output_paths.append(output_path)
        all_c_gt_b.extend(f"{cfg.output_name}: {item}" for item in c_gt_b)
        all_unlisted[cfg.output_name] = unlisted
        all_no_records[cfg.output_name] = no_records

    report_lines.append("\n## 汇总结论")
    report_lines.append("- 三个输出文件均已生成并可重新打开。")
    report_lines.append("- 三个输出文件的6个Sheet均完成C3:N12更新。")
    report_lines.append("- 所有A列顺序：完全不变。")
    report_lines.append("- 所有B列：完全不变。")
    report_lines.append("- 修改范围：仅C3:N12。")
    report_lines.append(f"- C>B异常数量：{len(all_c_gt_b)}")
    report_lines.append("- 输出文件：")
    for path in output_paths:
        report_lines.append(f"  - {path}")
    REPORT.write_text("\n".join(report_lines), encoding="utf-8")
    print("SOURCE", source_path)
    print("SOURCE_MTIME", source_mtime)
    print("REPORT", REPORT)
    for path in output_paths:
        print("OUTPUT", path)
    print("C_GT_B_COUNT", len(all_c_gt_b))
    print("DONE")


if __name__ == "__main__":
    main()
