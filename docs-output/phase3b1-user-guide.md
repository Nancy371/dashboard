# Phase 3B1 User Guide

## Open The Dashboard

Start the accepted Phase 3A compatible dashboard:

`start-dashboard.bat`

Open:

`http://localhost:8000/`

## Open Data Update

Click:

`数据更新`

Or open directly:

`http://localhost:8000/import.html`

## Create A Validation Batch

The page creates a staging batch automatically when the first file is uploaded.

Files are copied into `data-staging/` and are used for validation only.

## Upload The Eight Files

Upload one file into each slot:

1. 新品基础数据
2. 实时库存数据
3. 1月销售数据
4. 2月销售数据
5. 3月销售数据
6. 4月销售数据
7. 5月销售数据
8. 最新非完整月销售数据

Supported extensions:

- `.xlsx`
- `.xls`

Other file types are rejected immediately.

## Run Validation

Click:

`开始校验`

The page shows:

- File recognition status.
- Worksheet name.
- Row count.
- Field count.
- Error count.
- Warning count.
- Field mapping.
- Validation details.
- Data preview.

## Interpret Status

Error:

- Must be fixed before continuing in a future publish workflow.
- Examples: missing required file, missing required worksheet, missing required field, duplicated sales month, unreadable Excel.

Warning:

- Can continue only after business confirmation in future stages.
- Examples: Guangzhou/Shenzhen inventory missing, non-standard procurement type, negative inventory, unparsed scope, partial latest month.

Pass:

- No blocking issue found for that check.

## Export Report

Click:

`导出校验报告`

The downloaded workbook is:

`数据导入校验报告.xlsx`

## Delete Staging Batch

Click:

`删除暂存批次`

This removes or hides the staged validation batch. It does not affect the current dashboard data.

## Important Limits

Phase 3B1 does not publish data to the dashboard.

It does not:

- Replace formal data.
- Run Phase 2 recalculation.
- Update KPI cards.
- Modify uploaded Excel files.
- Modify raw Excel files in the project root.
- Modify approved baseline files.
- Add database, login, or public deployment.
