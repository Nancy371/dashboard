"""Create a non-formal audit of shared category enrichment."""
from __future__ import annotations

import csv
import json
from collections import Counter
from datetime import datetime
from pathlib import Path

from backend.app.services.classification_service import load_mapping, normalize_sku
from backend.app.services.data_service import dashboard_data
from backend.app.services.inventory_service import load_inventory

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "outputs" / "category-matching-audit"


def main() -> None:
    mapping = load_mapping()
    # Use the in-memory normalized detail directly so the audit covers every
    # record rather than the interactive endpoint's 500-row page cap.
    sku_rows = dashboard_data._sku_detail_rows(dashboard_data.detail)
    inventory_rows = load_inventory()
    detail_by_sku = {}
    blank_sku_rows = 0
    for row in sku_rows:
        key = normalize_sku(row.get("sku_code"))
        if not key:
            blank_sku_rows += 1
            continue
        detail_by_sku.setdefault(key, row)
    audit_rows = []
    statuses = Counter()
    for sku, row in sorted(detail_by_sku.items()):
        result = mapping.lookup(sku)
        statuses[result.status] += 1
        audit_rows.append({
            "SKU编码": sku, "商品名称": row.get("product_name", ""), "一级分类": result.first_category,
            "二级分类": result.second_category, "品类负责人": result.category_owner,
            "匹配状态": result.status, "未匹配或冲突原因": result.reason,
        })
    inconsistent = set()
    for row in inventory_rows:
        sku = normalize_sku(row.get("SKU编码"))
        detail = detail_by_sku.get(sku)
        if detail and any(str(row.get(left, "")) != str(detail.get(right, "")) for left, right in (("一级分类", "first_category"), ("二级分类", "second_category"), ("品类负责人", "category_owner"))):
            inconsistent.add(sku)
    summary = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "sources": {"sell_through": str(mapping.__class__.__module__), "category_file": "启用、库存、动销数据/新品动销率.csv", "owner_file": "新品基础数据/商品部人员分工表.xlsx"},
        "sku_detail_total_records": len(sku_rows), "inventory_total_records": len(inventory_rows),
        "valid_sku_count": len(detail_by_sku), "blank_sku_record_count": blank_sku_rows,
        "category_matched_sku_count": sum(1 for row in audit_rows if row["一级分类"]),
        "category_unmatched_sku_count": sum(1 for row in audit_rows if not row["一级分类"]),
        "owner_matched_sku_count": sum(1 for row in audit_rows if row["品类负责人"]),
        "owner_unmatched_sku_count": sum(1 for row in audit_rows if row["一级分类"] and not row["品类负责人"]),
        "category_conflict_sku_count": len(mapping.category_conflicts), "owner_conflict_category_count": len(mapping.owner_conflicts),
        "category_conflicts": mapping.category_conflicts,
        "owner_conflicts": mapping.owner_conflicts,
        "common_sku_inconsistent_count": len(inconsistent), "statuses": dict(statuses),
    }
    OUT.mkdir(parents=True, exist_ok=True)
    with (OUT / "category_matching_detail.csv").open("w", newline="", encoding="utf-8-sig") as stream:
        writer = csv.DictWriter(stream, fieldnames=list(audit_rows[0]) if audit_rows else ["SKU编码"])
        writer.writeheader(); writer.writerows(audit_rows)
    (OUT / "category_matching_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
