"""Build the JoyCode deployment archive from the active formal data only.

This deliberately stages data instead of zipping the workspace wholesale: the
runtime gets the active formal version and its pointer, never historical
versions, snapshots, staging data, or a persisted pre-calculated reminder.
"""

from __future__ import annotations

import csv
import base64
import argparse
import json
import shutil
import sys
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data-output"
POINTER = DATA / "formal-current-pointer.json"
OUTPUT = ROOT / ".joycode" / "dashboard.zip"
STATUS_FIELDS = ("门店已到货", "关注门店到货", "关注仓到货")
WORKBOOK_ASSETS = {
    "owner_table.xlsx.b64": ROOT / "新品基础数据" / "商品部人员分工表.xlsx",
    "purchase_owner_table.xlsx.b64": ROOT / "新品基础数据" / "采购分工表.xlsx",
    "sku_base.xlsx.b64": ROOT / "新品基础数据" / "sku底表.xlsx",
    # Compatibility name retained for older Docker layers; same authority.
    "sku_table.xlsx.b64": ROOT / "新品基础数据" / "sku底表.xlsx",
}


def _copy_tree(source: Path, target: Path) -> None:
    shutil.copytree(
        source,
        target,
        dirs_exist_ok=True,
        # These are workstation-only dependencies and are not part of the
        # Docker build context.  Including them also makes a local package
        # rebuild needlessly slow and can capture stale generated artifacts.
        ignore=shutil.ignore_patterns("__pycache__", ".pytest_cache", ".venv", "node_modules", "dist"),
    )


def _rewrite_inventory_status(path: Path) -> int:
    # Import after ROOT is on sys.path when this script is run directly.
    from backend.app.services.inventory_service import _arrival_fields, _number

    with path.open("r", encoding="utf-8-sig", newline="") as source:
        rows = list(csv.DictReader(source))
        fields = source.seek(0) or csv.DictReader(source).fieldnames
    assert fields is not None
    arrived = 0
    for row in rows:
        values = _arrival_fields(
            _number(row.get("连锁仓可用库存")),
            _number(row.get("门店可用库存")),
            row.get("末次内配出时间"),
        )
        for name, value in zip(STATUS_FIELDS, values):
            row[name] = value
        arrived += values[0] == "门店已到货"
    with path.open("w", encoding="utf-8-sig", newline="") as target:
        writer = csv.DictWriter(target, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)
    return arrived


def _archive_directory(stage: Path, output: Path) -> None:
    temporary = output.with_suffix(output.suffix + ".tmp")
    with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as archive:
        for file in sorted(stage.rglob("*")):
            if file.is_file():
                archive.write(file, file.relative_to(stage).as_posix())
    temporary.replace(output)


def _stage_workbook_assets(stage: Path) -> None:
    """Refresh every workbook asset because JoyCode strips xlsx inputs."""
    for asset_name, source in WORKBOOK_ASSETS.items():
        if not source.is_file() or source.stat().st_size == 0:
            raise RuntimeError(f"部署工作簿不存在或为空：{source}")
        asset = stage / "deploy_assets" / asset_name
        asset.write_bytes(base64.b64encode(source.read_bytes()))


def main(output: Path = OUTPUT) -> int:
    output = output.resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    pointer = json.loads(POINTER.read_text(encoding="utf-8"))
    active = ROOT / pointer["active_dir"]
    if not active.is_dir():
        raise RuntimeError(f"Active formal directory does not exist: {active}")

    with tempfile.TemporaryDirectory(prefix="joycode-package-", dir=ROOT) as temp:
        stage = Path(temp)
        for name in ("backend", "frontend", "config", "deploy_assets", "scripts", "销售数据", "启用、库存、动销数据"):
            _copy_tree(ROOT / name, stage / name)
        _stage_workbook_assets(stage)
        for name in ("Dockerfile", ".dockerignore", "package.json"):
            shutil.copy2(ROOT / name, stage / name)

        staged_data = stage / "data-output"
        staged_data.mkdir()
        shutil.copy2(POINTER, staged_data / POINTER.name)
        # DashboardData intentionally reads this validation summary from DATA,
        # even while its operational facts come from the pointer target.
        shutil.copy2(DATA / "phase2_validation_metrics.json", staged_data / "phase2_validation_metrics.json")
        # Preserve the confirmed monthly-sales snapshot used by the trend and
        # monthly drill-down APIs; it is deliberately separate from inventory
        # formal artifacts so month-level daily refreshes do not rewrite history.
        for name in ("monthly_new_product_sales_aggregated.csv", "monthly_new_product_sales_audit.json"):
            shutil.copy2(DATA / name, staged_data / name)
        _copy_tree(active, staged_data / "formal-versions" / active.name)
        _copy_tree(active, staged_data / "formal-current")

        counts = []
        for inventory in (
            staged_data / "formal-current" / "inventory_detail.csv",
            staged_data / "formal-versions" / active.name / "inventory_detail.csv",
        ):
            counts.append(_rewrite_inventory_status(inventory))
        if counts[0] != counts[1]:
            raise RuntimeError(f"Inconsistent 门店已到货 counts in staged active data: {counts}")
        _archive_directory(stage, output)

    with zipfile.ZipFile(output) as archive:
        names = archive.namelist()
    forbidden_parts = {"snapshots", "versions", "data-staging"}
    if any(bool(set(Path(name).parts) & forbidden_parts) for name in names):
        raise RuntimeError("Archive contains a historical or staged data directory")
    print(json.dumps({
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "archive": str(output),
        "files": len(names),
        "active_dir": active.name,
        "inventory_rows": len(list(csv.DictReader((active / "inventory_detail.csv").open(encoding="utf-8-sig", newline="")))),
        "store_arrived": counts[0],
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build a minimal JoyCode deployment archive.")
    parser.add_argument("--output", type=Path, default=OUTPUT, help="Archive path; defaults to .joycode/dashboard.zip.")
    args = parser.parse_args()
    sys.path.insert(0, str(ROOT))
    raise SystemExit(main(args.output))
