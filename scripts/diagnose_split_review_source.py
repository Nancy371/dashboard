from __future__ import annotations

import os
import subprocess
import sys
import time
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
BASE = Path(os.environ.get("DASHBOARD_LEGACY_RESULT_DIR", ROOT / "data-output" / "legacy-results")).resolve()
SOURCE_PREFIX = "新品复盘第二版"
TARGET_TEMPLATES = {
    "集采品复盘（老版分工）.xlsx",
    "集采品复盘（按城市）.xlsx",
    "地采品复盘（按城市）.xlsx",
}
DETAIL_SHEETS = [
    "集采sku汇总明细（按采购）",
    "集采sku汇总明细（按城市）",
    "地采sku汇总明细",
]


def list_python_processes() -> list[str]:
    command = [
        "powershell",
        "-NoProfile",
        "-Command",
        (
            "Get-Process | Where-Object { $_.ProcessName -like '*python*' } | "
            "Select-Object Id,ProcessName,CPU,StartTime | ConvertTo-Csv -NoTypeInformation"
        ),
    ]
    try:
        result = subprocess.run(command, capture_output=True, text=True, timeout=5)
    except Exception as exc:
        return [f"无法检查Python进程：{exc}"]
    lines = [line for line in result.stdout.splitlines() if line.strip()]
    return lines[1:] if len(lines) > 1 else []


def choose_source() -> Path:
    candidates = []
    for path in BASE.glob("*.xlsx"):
        name = path.name
        if name.startswith("~$"):
            continue
        if name in TARGET_TEMPLATES:
            continue
        if "汇总更新版" in name:
            continue
        if not name.startswith(SOURCE_PREFIX):
            continue
        candidates.append(path)
    if not candidates:
        raise RuntimeError("未找到符合文件名前缀的源工作簿。")
    return max(candidates, key=lambda item: item.stat().st_mtime)


def main() -> int:
    started = time.perf_counter()
    before_processes = list_python_processes()
    source_path = choose_source()
    print(f"实际源文件路径：{source_path}", flush=True)
    print(
        "源文件修改时间："
        + time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(source_path.stat().st_mtime)),
        flush=True,
    )
    print(f"诊断前Python进程数：{len(before_processes)}", flush=True)
    for item in before_processes:
        print(f"  {item}", flush=True)

    load_started = time.perf_counter()
    print("开始load_workbook(read_only=True, data_only=False)", flush=True)
    workbook = load_workbook(source_path, read_only=True, data_only=False)
    print(f"load_workbook耗时：{time.perf_counter() - load_started:.2f}s", flush=True)

    missing = [sheet for sheet in DETAIL_SHEETS if sheet not in workbook.sheetnames]
    if missing:
        workbook.close()
        raise RuntimeError(f"缺少明细Sheet：{missing}")

    for sheet_name in DETAIL_SHEETS:
        sheet_started = time.perf_counter()
        worksheet = workbook[sheet_name]
        row_count = 0
        for _ in worksheet.iter_rows(min_row=2, values_only=True):
            row_count += 1
        elapsed = time.perf_counter() - sheet_started
        print(f"{sheet_name}：{row_count}行，读取耗时：{elapsed:.2f}s", flush=True)

    workbook.close()
    after_processes = list_python_processes()
    print(f"诊断后Python进程数：{len(after_processes)}", flush=True)
    for item in after_processes:
        print(f"  {item}", flush=True)
    print(f"总耗时：{time.perf_counter() - started:.2f}s", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
