# Phase 3B1 Final Validation Report

Batch: `batch_20260622_194831`

Final validation time recorded in report: `2026-06-23T10:17:56`

## Scope

This pass only handled the business-confirmed blank-SKU exclusion and revalidated the existing staged batch. It did not run formal recalculation, publish data, switch versions, roll back versions, overwrite formal dashboard data, or modify any uploaded Excel workbook.

## Business Exclusion

The blank-SKU row was excluded from the candidate new product data only after explicit business confirmation.

| Field | Value |
|---|---|
| Source file | `新品基础数据.xlsx` |
| Stored staged file | `new_product__新品基础数据.xlsx` |
| Sheet | `过会通过汇总--仅商品编辑` |
| Excel row | `1582` |
| Product name | `云南白药 气血康口服液` |
| Specification | `10ml*30支/盒` |
| City | `广深` |
| Purchaser | `沈碧涛` |
| Raw procurement type | `集采` |
| Confirmation date | `2026-06-03` |
| Deletion reason | `SKU为空，经业务确认删除` |
| Validation status | `excluded_by_business` |
| Included in downstream calculation | `no` |

The record is excluded at the Phase 3B1 staged candidate/preprocessing layer. The uploaded staged Excel file itself was not edited.

Audit outputs:

- `data-staging/batch_20260622_194831/excluded_records.json`
- `data-staging/batch_20260622_194831/excluded_records.xlsx`
- `data-import-validation-report.xlsx`, sheet `excluded_records`

## Final File Status

| Slot | Final status |
|---|---|
| New product base data | `warning` |
| Inventory data | `warning` |
| January sales | `pass` |
| February sales | `pass` |
| March sales | `pass` |
| April sales | `pass` |
| May sales | `pass` |
| Latest partial-month sales | `warning` |

Summary:

- Files read successfully: 8 / 8.
- Original new product rows: 1647.
- Business-confirmed excluded records: 1.
- Effective new product rows after exclusion: 1646.
- Blocking errors: 0.
- Warnings: 7.
- Overall batch status: `warning`.

## Warning Items Kept

The following warnings remain and are intentionally not auto-corrected:

- Guangzhou/Shenzhen inventory is missing.
- Negative physical store inventory: 104 rows.
- Negative available store inventory: 250 rows.
- Same-SKU attribute conflicts: 73 SKUs.
- Unresolved distribution scope: 18 rows.
- Non-standard procurement type: 4 rows.
- Latest sales month is partial.

## Latest Sales Period

The latest partial-month sales file remains:

- `sales_month`: `2026-06`.
- `period_start_date`: `2026-06-01`.
- `period_end_date`: `2026-06-17`.
- `is_full_month`: `false`.
- `period_source`: `文件名及已确认批次元数据`.

## Report Output

Regenerated workbook:

`data-import-validation-report.xlsx`

Batch report:

`data-staging/batch_20260622_194831/数据导入校验报告.xlsx`

Required sheets are present:

- `summary`
- `files`
- `field_mapping`
- `issues`
- `excluded_records`
- `blank_sku_detail`
- `negative_inventory_detail`
- `attribute_conflict_detail`
- `unresolved_scope_detail`
- `batch_metadata`

## Formal Dashboard Baseline

Formal dashboard metrics remained unchanged:

| Metric | Value |
|---|---:|
| New product SKU count | 1388 |
| Valid stock-rate SKU count | 1074 |
| Stock rate equals zero SKU count | 171 |
| Stock rate greater than zero and below 50% SKU count | 57 |
| Total stock rate below 50% SKU count | 228 |
| Current stock but May sales equals zero SKU count | 328 |
| Guangzhou/Shenzhen inventory pending SKU count | 583 |

## Test Result

Additional Phase 3B1 business-exclusion tests:

- Total: 9.
- Passed: 9.
- Failed: 0.

Test script:

`scripts/test_phase3b1_business_exclusion.py`

## Acceptance Conclusion

Phase 3B1 is formally accepted for this batch validation scope.

The batch is now free of blocking validation errors and remains in `warning` status only because expected data-quality and business-confirmation warnings are still present. The batch is ready for the next business decision step, but no Phase 3B2 recalculation or data publishing was executed in this pass.
