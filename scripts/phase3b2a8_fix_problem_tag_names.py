from __future__ import annotations

import json
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / "data-staging" / "phase3b2a8_work"
CANDIDATE = WORK / "candidate-data"
TESTS = WORK / "tests"
DATA = ROOT / "data-output"
DOCS = ROOT / "docs-output"
VERSIONS = ROOT / "versions"
FRONTEND = ROOT / "frontend"

TAG_SELL_ZERO = "近90天门店动销率为0"
TAG_SELL_OVER = "近90天门店动销率超过100%"
BAD_SELL_ZERO = "近90天门店近90天门店动销率为0"
BAD_SELL_OVER = "近90天门店近90天门店动销率超过100%"
OLD_SELL_ZERO = "动销率为0"
OLD_SELL_OVER = "动销率超过100%"
REDUNDANT_LOW_STOCK = "低现货率"

ALLOWED_PROBLEM_TAGS = {
    "现货率为0",
    "0＜现货率＜50%",
    TAG_SELL_ZERO,
    TAG_SELL_OVER,
    "当前有库存但5月销量为0",
    "周五数据未匹配",
    "部分目标区域周五数据未匹配",
    "无销售记录",
    "数据质量提示",
}

TEXT_REPLACEMENTS = {
    BAD_SELL_ZERO: TAG_SELL_ZERO,
    BAD_SELL_OVER: TAG_SELL_OVER,
}


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8"))


def write_json(path: Path, payload: Any) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def replace_text(value: str) -> str:
    result = value
    for old, new in TEXT_REPLACEMENTS.items():
        result = result.replace(old, new)
    result = re.sub(r"(?<!近90天门店)动销率为0", TAG_SELL_ZERO, result)
    result = re.sub(r"(?<!近90天门店)动销率超过100%", TAG_SELL_OVER, result)
    return result


def split_tags(value: Any) -> list[str]:
    text = "" if value is None else str(value)
    return [part.strip() for part in re.split(r"[；;]+", text) if part.strip()]


def normalize_problem_tags(value: Any) -> str:
    tags: list[str] = []
    for tag in split_tags(replace_text("" if value is None else str(value))):
        if tag == REDUNDANT_LOW_STOCK:
            continue
        if tag in {OLD_SELL_ZERO, OLD_SELL_OVER, BAD_SELL_ZERO, BAD_SELL_OVER}:
            tag = replace_text(tag)
        if tag and tag not in tags:
            tags.append(tag)
    return "；".join(tags)


def normalize_text_file(path: Path) -> int:
    text = path.read_text(encoding="utf-8")
    new_text = replace_text(text)
    count = 0
    for old in TEXT_REPLACEMENTS:
        count += text.count(old)
    if new_text != text:
        path.write_text(new_text, encoding="utf-8")
    return count


def normalize_json_file(path: Path) -> int:
    text = path.read_text(encoding="utf-8")
    count = sum(text.count(old) for old in TEXT_REPLACEMENTS)
    payload = read_json(path)

    def walk(value: Any) -> Any:
        if isinstance(value, str):
            return replace_text(value)
        if isinstance(value, list):
            return [walk(item) for item in value]
        if isinstance(value, dict):
            return {key: walk(item) for key, item in value.items()}
        return value

    new_payload = walk(payload)
    if path.name == "candidate_filter_options.json":
        problem_tags_source = list(new_payload.get("problem_tags", []))
        problem_summary_path = CANDIDATE / "problem_summary.csv"
        if problem_summary_path.exists():
            problem_summary = pd.read_csv(problem_summary_path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
            problem_tags_source.extend(problem_summary.get("problem_tag", pd.Series(dtype=str)).astype(str).tolist())
        problem_tags = []
        for tag in problem_tags_source:
            for normalized in split_tags(normalize_problem_tags(tag)):
                if normalized in ALLOWED_PROBLEM_TAGS and normalized not in problem_tags:
                    problem_tags.append(normalized)
        new_payload["problem_tags"] = sorted(problem_tags)
        new_payload["sell_through_status"] = [TAG_SELL_ZERO, TAG_SELL_OVER]
        new_payload["stock_status"] = ["现货率为0", "0＜现货率＜50%"]
    if new_payload != payload:
        write_json(path, new_payload)
    return count


def normalize_csv(path: Path) -> dict[str, Any]:
    df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    before_hits = int(df.astype(str).apply(lambda col: col.str.contains("近90天门店近90天门店", regex=False).sum()).sum())
    for col in df.columns:
        df[col] = df[col].map(replace_text)
    for col in ["problem_tags"]:
        if col in df.columns:
            df[col] = df[col].map(normalize_problem_tags)
    if path.name == "problem_summary.csv":
        sku = pd.read_csv(CANDIDATE / "sku_summary.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
        rows = []
        for tag in sorted({tag for value in sku["problem_tags"] for tag in split_tags(value)}):
            rows.append({"problem_tag": tag, "sku_count": int(sku["problem_tags"].str.contains(re.escape(tag), na=False).sum())})
        df = pd.DataFrame(rows)
    df.to_csv(path, index=False, encoding="utf-8-sig")
    return {"file": str(path), "duplicate_hits_before": before_hits, "rows": len(df)}


def normalize_workbook(path: Path) -> dict[str, Any]:
    wb = openpyxl.load_workbook(path)
    replacements = 0
    problem_tag_cells = 0
    for ws in wb.worksheets:
        headers = {cell.column: str(cell.value or "") for cell in ws[1]} if ws.max_row >= 1 else {}
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                original = cell.value
                value = replace_text(original)
                header = headers.get(cell.column, "")
                if any(key in header for key in ["问题标签", "problem_tag", "problem_tags"]):
                    value = normalize_problem_tags(value)
                    problem_tag_cells += 1
                if value != original:
                    replacements += 1
                    cell.value = value
    if replacements:
        wb.save(path)
    wb.close()
    return {"file": str(path), "cell_replacements": replacements, "problem_tag_cells_checked": problem_tag_cells}


def scan_remaining_duplicate_fragments() -> tuple[int, list[str]]:
    remaining = 0
    files: list[str] = []
    scan_paths = list(CANDIDATE.glob("*")) + list(DOCS.glob("phase3b2a8*.md")) + list(TESTS.glob("*"))
    for path in scan_paths:
        if not path.is_file() or path.suffix.lower() not in {".csv", ".json", ".md"}:
            continue
        encoding = "utf-8-sig" if path.suffix.lower() == ".csv" else "utf-8"
        text = path.read_text(encoding=encoding)
        hits = text.count("近90天门店近90天门店")
        if hits:
            remaining += hits
            files.append(str(path))
    return remaining, files


def collect_sets(sku: pd.DataFrame) -> dict[str, set[str]]:
    tags = sku["problem_tags"].astype(str)
    return {
        "bad_zero": set(sku.loc[tags.str.contains(BAD_SELL_ZERO, regex=False), "sku_code"].astype(str)),
        "bad_over": set(sku.loc[tags.str.contains(BAD_SELL_OVER, regex=False), "sku_code"].astype(str)),
        "zero": set(sku.loc[tags.str.contains(TAG_SELL_ZERO, regex=False), "sku_code"].astype(str)),
        "over": set(sku.loc[tags.str.contains(TAG_SELL_OVER, regex=False), "sku_code"].astype(str)),
    }


def main() -> None:
    start = time.time()
    before_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    before_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    before_frontend = {str(p.relative_to(ROOT)): p.stat().st_mtime_ns for p in FRONTEND.rglob("*") if p.is_file()} if FRONTEND.exists() else {}

    sku_path = CANDIDATE / "sku_summary.csv"
    sku_before = pd.read_csv(sku_path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    before_sets = collect_sets(sku_before)
    zero_before = before_sets["bad_zero"] | before_sets["zero"]
    over_before = before_sets["bad_over"] | before_sets["over"]
    before_metrics = read_json(CANDIDATE / "candidate_metrics.json")

    changed_files: list[dict[str, Any]] = []
    for path in [CANDIDATE / "sku_summary.csv", CANDIDATE / "sku_region_detail.csv", CANDIDATE / "problem_summary.csv"]:
        changed_files.append(normalize_csv(path))
    for path in [
        CANDIDATE / "candidate_metrics.json",
        CANDIDATE / "candidate_filter_options.json",
        CANDIDATE / "candidate_data_quality.json",
        CANDIDATE / "candidate_manifest.json",
        CANDIDATE / "checkpoint.json",
        TESTS / "test-results.json",
        TESTS / "checkpoint.json",
    ]:
        if path.exists():
            changed_files.append({"file": str(path), "text_replacements": normalize_json_file(path)})
    for path in list(DOCS.glob("phase3b2a8*.md")):
        changed_files.append({"file": str(path), "text_replacements": normalize_text_file(path)})
    for path in [DATA / "B2A8候选版本最终人工验收包.xlsx", DATA / "B2A8新候选与正式看板指标差异.xlsx", DATA / "B2A8候选版本自动化测试结果.xlsx", DATA / "B2A8候选版本自动化测试抽样.xlsx"]:
        if path.exists():
            changed_files.append(normalize_workbook(path))

    sku_after = pd.read_csv(sku_path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    after_sets = collect_sets(sku_after)
    zero_after = after_sets["zero"]
    over_after = after_sets["over"]
    problem_summary = pd.read_csv(CANDIDATE / "problem_summary.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
    options = read_json(CANDIDATE / "candidate_filter_options.json")
    after_metrics = read_json(CANDIDATE / "candidate_metrics.json")
    after_index = (VERSIONS / "candidates.json").read_text(encoding="utf-8") if (VERSIONS / "candidates.json").exists() else ""
    after_dirs = {p.name for p in VERSIONS.glob("candidate_*") if p.is_dir()}
    after_frontend = {str(p.relative_to(ROOT)): p.stat().st_mtime_ns for p in FRONTEND.rglob("*") if p.is_file()} if FRONTEND.exists() else {}

    remaining_duplicate_hits, scanned_files = scan_remaining_duplicate_fragments()

    report = {
        "fixed_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "candidate_id": "candidate_20260624_152752",
        "root_cause": "重复文本替换：旧标签先由candidate-data生成，随后审计脚本再次将“动销率”替换为“近90天门店动销率”。",
        "standard_constants_added": True,
        "zero_sku_count_before": len(zero_before),
        "zero_sku_count_after": len(zero_after),
        "zero_sku_set_unchanged": zero_before == zero_after,
        "over_100_sku_count_before": len(over_before),
        "over_100_sku_count_after": len(over_after),
        "over_100_sku_set_unchanged": over_before == over_after,
        "problem_summary_tags": problem_summary.to_dict(orient="records"),
        "filter_problem_tags": options.get("problem_tags", []),
        "remaining_duplicate_fragment_hits": remaining_duplicate_hits,
        "remaining_duplicate_files": scanned_files,
        "metrics_unchanged": before_metrics == after_metrics,
        "candidate_index_unchanged": before_index == after_index,
        "candidate_dirs_unchanged": before_dirs == after_dirs,
        "frontend_unchanged": before_frontend == after_frontend,
        "changed_files": changed_files,
        "duration_seconds": time.time() - start,
    }
    write_json(WORK / "problem_tag_naming_fix.json", report)

    lines = [
        "# B2A.8 问题标签命名修复报告",
        "",
        f"生成时间：{report['fixed_at']}",
        "",
        "## 修复结论",
        "",
        "- 根本原因：重复文本替换。",
        "- 已将生成逻辑改为标准标签常量，并将审计脚本替换逻辑改为幂等映射。",
        f"- 近90天门店动销率为0 SKU数：{report['zero_sku_count_after']}",
        f"- 近90天门店动销率超过100% SKU数：{report['over_100_sku_count_after']}",
        f"- 两类SKU集合是否保持不变：{report['zero_sku_set_unchanged'] and report['over_100_sku_set_unchanged']}",
        f"- 剩余重复片段数量：{report['remaining_duplicate_fragment_hits']}",
        f"- 指标是否保持不变：{report['metrics_unchanged']}",
        f"- 候选索引是否保持不变：{report['candidate_index_unchanged']}",
        f"- frontend是否保持不变：{report['frontend_unchanged']}",
        "",
        "## 标准问题标签",
        "",
    ]
    lines.extend([f"- {tag}" for tag in sorted(ALLOWED_PROBLEM_TAGS)])
    lines.extend([
        "",
        "## 修复文件",
        "",
    ])
    lines.extend([f"- {item['file']}" for item in changed_files if any(value for key, value in item.items() if key != "file")])
    (DOCS / "phase3b2a8-problem-tag-naming-fix-report.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

    if report["remaining_duplicate_fragment_hits"] != 0:
        raise SystemExit("duplicate fragment still exists")
    if len(zero_after) != 11 or len(over_after) != 92:
        raise SystemExit("unexpected sell-through tag counts")
    if zero_before != zero_after or over_before != over_after:
        raise SystemExit("sell-through SKU sets changed")
    if before_metrics != after_metrics:
        raise SystemExit("metrics changed")
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
