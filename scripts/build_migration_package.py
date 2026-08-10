"""Build the portable development migration archive without touching deployment output."""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUTPUT = ROOT.parent / "dashboard_migration_20260810.zip"

ROOT_FILES = {
    ".dockerignore",
    ".env.example",
    "AGENTS.md",
    "check-environment.bat",
    "Dockerfile",
    "MIGRATION_AUDIT.md",
    "NEW_COMPUTER_CONFIGURATION.md",
    "package.json",
    "pnpm-lock.yaml",
    "PROJECT_HANDOVER.md",
    "start-dashboard.bat",
    "stop-dashboard.bat",
}

SOURCE_DIRS = {
    "backend",
    "baseline",
    "config",
    "deploy_assets",
    "frontend",
    "scripts",
    "skills",
    "新品基础数据",
    "启用、库存、动销数据",
    "销售数据",
}

IGNORED_DIR_NAMES = {
    ".agents",
    ".codex",
    ".git",
    ".joycode",
    ".pnpm-store",
    ".pytest_cache",
    ".venv",
    "__pycache__",
    "backups",
    "candidate",
    "dist",
    "logs",
    "node_modules",
    "old",
    "snapshots",
    "venv",
    "versions",
}

IGNORED_SUFFIXES = {".pyc", ".pyo", ".log", ".tmp", ".dmp"}
RUNTIME_DATA_FILES = {
    "formal-current-pointer.json",
    "monthly_new_product_sales_aggregated.csv",
    "monthly_new_product_sales_audit.json",
    "monthly_sales_cleaned.csv",
    "phase2_metrics.json",
    "phase2_sku_region_metrics.csv",
    "phase2_sku_summary_metrics.csv",
    "phase2_validation_metrics.json",
}


def ignored(relative: Path) -> bool:
    if any(part.lower() in IGNORED_DIR_NAMES for part in relative.parts[:-1]):
        return True
    name = relative.name
    lower = name.lower()
    if lower.startswith("~$") or relative.suffix.lower() in IGNORED_SUFFIXES:
        return True
    if lower.endswith((".zip", ".7z", ".rar")):
        return True
    if lower.endswith((".png", ".jpg", ".jpeg", ".webp")) and "scripts" in relative.parts:
        return True
    if name.startswith("_") and relative.parts and relative.parts[0] == "scripts" and relative.suffix.lower() in {".txt", ".json"}:
        return True
    return False


def copy_tree(source: Path, target: Path) -> None:
    for path in sorted(source.rglob("*")):
        if not path.is_file():
            continue
        project_relative = path.relative_to(ROOT)
        if ignored(project_relative):
            continue
        destination = target / path.relative_to(source)
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, destination)


def active_version_dir() -> Path:
    pointer = json.loads((ROOT / "data-output" / "formal-current-pointer.json").read_text(encoding="utf-8"))
    active = (ROOT / str(pointer["active_dir"])).resolve()
    if ROOT not in active.parents or not active.is_dir():
        raise RuntimeError("formal-current-pointer.json does not resolve to an active directory inside the project")
    return active


def stage_data_output(stage: Path) -> None:
    source = ROOT / "data-output"
    target = stage / "data-output"
    target.mkdir(parents=True, exist_ok=True)
    for name in sorted(RUNTIME_DATA_FILES):
        path = source / name
        if not path.is_file():
            raise RuntimeError(f"Required runtime data is missing: data-output/{name}")
        shutil.copy2(path, target / name)
    copy_tree(source / "formal-current", target / "formal-current")
    active = active_version_dir()
    copy_tree(active, target / "formal-versions" / active.name)


def write_manifests(stage: Path, exclusions: list[str]) -> None:
    contents_path = stage / "MIGRATION_CONTENTS.txt"
    sums_path = stage / "MIGRATION_SHA256SUMS.txt"
    exclusions_path = stage / "MIGRATION_EXCLUSIONS.txt"
    files_before_manifests = sorted(path for path in stage.rglob("*") if path.is_file())
    content_names = [path.relative_to(stage).as_posix() for path in files_before_manifests]
    content_names.extend([contents_path.name, sums_path.name, exclusions_path.name])
    contents_path.write_text("\n".join(sorted(content_names)) + "\n", encoding="utf-8")
    exclusions_path.write_text("\n".join(exclusions) + "\n", encoding="utf-8")
    checksummed = sorted(path for path in stage.rglob("*") if path.is_file() and path != sums_path)
    lines = []
    for path in checksummed:
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        lines.append(f"{digest}  {path.relative_to(stage).as_posix()}")
    sums_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def archive(stage: Path, output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    temporary = output.with_suffix(output.suffix + ".tmp")
    if temporary.exists():
        temporary.unlink()
    with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED, compresslevel=6, allowZip64=True) as bundle:
        for path in sorted(stage.rglob("*")):
            if path.is_file():
                bundle.write(path, path.relative_to(stage).as_posix())
    temporary.replace(output)


def verify(output: Path) -> dict[str, int | str]:
    with zipfile.ZipFile(output) as bundle:
        names = bundle.namelist()
        if any(name.startswith("dashboard/") for name in names):
            raise RuntimeError("Archive unexpectedly contains a repeated dashboard directory")
        required = {
            "AGENTS.md",
            "PROJECT_HANDOVER.md",
            ".env.example",
            "backend/app/simple_server.py",
            "frontend/index.html",
            "Dockerfile",
            "data-output/formal-current/phase2_metrics.json",
            "新品基础数据/sku底表.xlsx",
            "启用、库存、动销数据/新品动销率.csv",
            "销售数据/8月全品销售数据.csv",
            "MIGRATION_CONTENTS.txt",
            "MIGRATION_SHA256SUMS.txt",
        }
        missing = sorted(required - set(names))
        if missing:
            raise RuntimeError(f"Archive is missing required entries: {missing}")
        allowed_placeholders = {"logs/.gitkeep", "snapshots/.gitkeep"}
        forbidden = [
            name for name in names
            if name not in allowed_placeholders and any(part.lower() in IGNORED_DIR_NAMES for part in Path(name).parts)
        ]
        if forbidden:
            raise RuntimeError(f"Archive contains excluded entries: {forbidden[:5]}")
        bad = bundle.testzip()
        if bad:
            raise RuntimeError(f"Archive CRC verification failed: {bad}")
    return {
        "archive": str(output),
        "files": len(names),
        "bytes": output.stat().st_size,
        "sha256": hashlib.sha256(output.read_bytes()).hexdigest(),
    }


def main(output: Path) -> int:
    output = output.resolve()
    exclusions = [
        "node_modules, backend/.venv, venv, Python/pytest caches and *.pyc",
        "logs, temporary files, crash dumps and test screenshots",
        "backups, candidate/old copies, historical archives and existing JoyCode packages",
        "frontend/dist and other regenerable build output",
        "data-staging, snapshots and historical versions; the approved test baseline and active formal version are retained",
        "historical data-output audits/reports; current runtime files and formal-current are retained",
        "root 全品库存分析数据.xlsx (not referenced by the current runtime)",
        "jd-erp-cookie-auto-login.zip (duplicate archive; editable skills directory is retained)",
    ]
    with tempfile.TemporaryDirectory(prefix=".migration-stage-", dir=ROOT) as temporary:
        stage = Path(temporary)
        for name in sorted(ROOT_FILES):
            source = ROOT / name
            if not source.is_file():
                raise RuntimeError(f"Required root file is missing: {name}")
            shutil.copy2(source, stage / name)
        for name in sorted(SOURCE_DIRS):
            source = ROOT / name
            if not source.is_dir():
                raise RuntimeError(f"Required source directory is missing: {name}")
            copy_tree(source, stage / name)
        stage_data_output(stage)
        for directory in ("data-staging/formal-update", "data-staging/auth", "snapshots", "logs"):
            placeholder = stage / directory / ".gitkeep"
            placeholder.parent.mkdir(parents=True, exist_ok=True)
            placeholder.write_text("", encoding="utf-8")
        write_manifests(stage, exclusions)
        archive(stage, output)
    result = verify(output)
    result["generated_at"] = datetime.now().isoformat(timespec="seconds")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build a complete portable development migration archive.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()
    raise SystemExit(main(args.output))
