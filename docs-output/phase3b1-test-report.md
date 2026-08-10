# Phase 3B1 Test Report

## Test Command

`python scripts/test_phase3b1_import.py`

Bundled Python path used:

`C:\Users\sunwanxin.3\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe`

## Result

- Total tests: 24
- Passed: 24
- Failed: 0

## Raw File Recognition Results

The automated test discovered and staged all eight expected Excel files:

- New product base data: recognized as `new_product`.
- Inventory data: recognized as `inventory`.
- January sales: recognized as `sales`.
- February sales: recognized as `sales`.
- March sales: recognized as `sales`.
- April sales: recognized as `sales`.
- May sales: recognized as `sales`.
- Latest partial-month sales: recognized as `sales`.

## Key Validation Results From Current Raw Files

- Required fields were found for all eight current raw files.
- New product SKU field mapped to `编码`.
- Changfeng preview rows across sales files: `27274`.
- Sales numeric null count was computed successfully.
- January file actual month was recognized as `[1]`.
- Current six sales files had no duplicate month.
- Inventory covered 9 regions and missed Guangzhou/Shenzhen, producing a reminder/warning.
- Hunan rows were identified for the current new product file: `0`.
- Non-central procurement rows were previewed: `4`.
- Negative inventory checks were computed:
  - Negative physical stock rows: `104`.
  - Negative available stock rows: `250`.
- Preview data was generated.
- Validation report export returned a valid XLSX file.
- `data-output/phase2_validation_metrics.json` was unchanged.

## Required Scenario Coverage

Covered by automated tests:

1. Eight file types are correctly recognized.
2. Wrong file extension is rejected.
3. Missing required fields are blocked.
4. SKU mapping is treated as text.
5. Changfeng rule count is identified.
6. Sales null counts are computed.
7. Month consistency is checked.
8. Duplicate month logic is checked.
9. Guangzhou/Shenzhen inventory absence is warning/reminder only.
10. Hunan rows are identified.
11. Non-standard procurement values are previewed as local procurement.
12. Negative inventory warnings are computed.
13. Staging does not overwrite formal data.
14. Delete batch does not affect current dashboard data.
15. Phase 3A home and API still run in bounded temporary-server tests.

## Notes

OpenPyXL emitted workbook style warnings for several source files. These are read warnings only and did not block recognition or validation.

The delete endpoint supports physical deletion when the OS permits it. In restricted local sessions, it can mark a batch as deleted and hide it from active batch lists.

## Not Implemented In Phase 3B1

- Formal data replacement.
- Online recalculation.
- Version publishing.
- Version rollback.
- Database storage.

## Final Validation Pass, 2026-06-23

Batch: `batch_20260622_194831`

The existing staged batch was revalidated without re-uploading files, modifying staged Excel files, or overwriting formal dashboard data.

### Final Batch Status

- Files read: 8 / 8.
- Blocking errors: 1.
- Warnings: 7.
- Overall status: `error`.
- New product file status: `error`.
- Inventory file status: `warning`.
- Sales files for January through May: `pass`.
- Latest partial-month sales file: `warning`.

### Confirmed Blocking Error

The single blank-SKU row in `新品基础数据.xlsx`, sheet `过会通过汇总--仅商品编辑`, is Excel row `1582`.

This row is a real business record because it contains product, specification, city, purchaser, procurement type, and confirmation date values:

- Product name: `云南白药 气血康口服液`.
- Specification: `10ml*30支/盒`.
- City: `广深`.
- Purchaser: `沈碧涛`.
- Original procurement type: `集采`.
- New product confirmation date: `2026-06-03`.

It is not a blank tail row, format row, instruction row, or merged-cell residue. The validator therefore keeps it as a blocking error and does not guess or generate an SKU.

### Latest Month Period Correction

The latest partial-month sales file is now recognized as:

- `sales_month`: `2026-06`.
- `period_start_date`: `2026-06-01`.
- `period_end_date`: `2026-06-17`.
- `is_full_month`: `false`.
- `period_source`: `文件名及已确认批次元数据`.

The partial-month warning is retained and is not upgraded to an error.

### Formal Dashboard Baseline Check

Formal dashboard metrics remained unchanged:

- Total new product SKU count: 1388.
- Valid stock-rate SKU count: 1074.
- Stock rate equals zero SKU count: 171.
- Stock rate greater than zero and below 50% SKU count: 57.
- Total stock rate below 50% SKU count: 228.
- Current stock but May sales equals zero SKU count: 328.
- Guangzhou/Shenzhen inventory pending SKU count: 583.

### Report Export

The regenerated validation workbook is available at:

`data-import-validation-report.xlsx`

The batch copy is available at:

`data-staging/batch_20260622_194831/数据导入校验报告.xlsx`

## Business Exclusion Final Test, 2026-06-23

Business confirmed that Excel row `1582` in the new product sheet should be deleted from staged candidate data because its SKU is blank.

Final revalidation result for batch `batch_20260622_194831`:

- Original new product rows: 1647.
- Business-confirmed excluded records: 1.
- Effective new product rows after exclusion: 1646.
- Blocking errors: 0.
- Warnings: 7.
- Overall status: `warning`.
- June partial month end date: `2026-06-17`.
- Staged source Excel hash: unchanged.
- Formal dashboard metrics: unchanged.

Additional test script:

`python scripts/test_phase3b1_business_exclusion.py`

Additional test result:

- Total tests: 9.
- Passed: 9.
- Failed: 0.
- Public deployment.

## 2026-06-22 Async Validation Fix

### Root Cause

The original `POST /api/import/validate` route performed all eight Excel reads and validation steps synchronously inside the HTTP request thread. The browser request therefore remained pending while large files were being read, especially sales workbooks and the 77 MB new product workbook. There was also no dedicated import-validation progress log, so the page could not show current progress.

### Fix

- `POST /api/import/validate` now returns `202 Accepted` and starts a background validation task.
- Batch progress is persisted in `data-staging/{batch_id}/metadata.json`.
- The page polls batch status every 2 seconds.
- The page disables duplicate validation clicks while a batch is validating.
- A cancel endpoint was added: `POST /api/import/batches/{batch_id}/cancel`.
- Progress is written after each file and during major steps.
- Logs are written and flushed to:
  - `logs/import-validation.log`
  - `logs/import-validation.err`

### Status Fields

The batch metadata now includes:

- `validation_status`
- `validation_started_at`
- `validation_finished_at`
- `current_file`
- `current_step`
- `completed_file_count`
- `total_file_count`
- `progress_percent`
- `error_file`
- `error_step`
- `error_message`

### Existing Batch Test

Batch used:

`batch_20260622_194831`

Submit result:

- HTTP status: `202`
- Submit response time: `2.06` seconds

Validation result:

- Started: `2026-06-22T19:59:52`
- Finished: `2026-06-22T20:04:09`
- Total elapsed time: about `4 minutes 17 seconds`
- Final status: `completed`
- Progress reached: `8/8`, `100%`
- Health endpoint available during validation: yes
- Dashboard home available during validation: yes
- Formal metrics file unchanged: yes

### File Results For Existing Batch

| Slot | File | Rows | Sheet | Status | Errors | Warnings |
| --- | --- | ---: | --- | --- | ---: | ---: |
| inventory | 全品库存分析数据.xlsx | 138286 | 总部库存分析t1数据_20260618161807 | warning | 0 | 3 |
| new_product | 新品基础数据.xlsx | 1647 | 过会通过汇总--仅商品编辑 | error | 1 | 3 |
| sales_01 | 1月全品销售数据.xlsx | 145066 | 0 | pass | 0 | 0 |
| sales_02 | 2月全品销售数据.xlsx | 139833 | 0 | pass | 0 | 0 |
| sales_03 | 3月全品销售数据.xlsx | 140934 | 0 | pass | 0 | 0 |
| sales_04 | 4月全品销售数据.xlsx | 140883 | 0 | pass | 0 | 0 |
| sales_05 | 5月全品销售数据.xlsx | 140751 | 0 | pass | 0 | 0 |
| sales_latest | 6月截至617销售数据.xlsx | 142192 | 0 | warning | 0 | 1 |

Batch summary:

- File count: `8`
- Error count: `1`
- Warning count: `7`
- Pass file count: `5`
- Overall validation status: `error`

The `error` result means the staged files need business/user review before any future publish workflow. It does not affect the current formal dashboard data.
