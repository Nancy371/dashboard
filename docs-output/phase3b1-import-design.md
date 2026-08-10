# Phase 3B1 Import and Validation Design

## Scope

Phase 3B1 adds raw Excel staging, recognition, preview, and validation only.

It does not:

- Replace current dashboard data.
- Overwrite `data-output/`.
- Modify raw Excel files.
- Modify Phase 2 approved baseline files.
- Run formal Phase 2 recalculation.
- Add database, login, or public deployment.
- Add sell-through-rate metrics or historical stock-rate trend logic.

## Runtime

The accepted Phase 3A compatible mode remains unchanged:

- Single Python process.
- Port `8000`.
- Home page: `http://localhost:8000/`
- API namespace: `http://localhost:8000/api/*`

The import feature is served by the same Python process.

## UI Entry

The dashboard toolbar now includes:

- `数据更新`

The entry opens:

- `http://localhost:8000/import.html`

The page displays eight upload slots:

1. New product base data.
2. Inventory data.
3. January sales data.
4. February sales data.
5. March sales data.
6. April sales data.
7. May sales data.
8. Latest partial-month sales data.

Each slot supports:

- Click to select file.
- Drag-and-drop upload.
- Replace selected file.
- Remove selected file from the current page state.
- Display file name, size, modified time, and SHA256 prefix.

Only `.xlsx` and `.xls` file extensions are accepted.

## Staging

Uploaded files are copied into:

`data-staging/batch_YYYYMMDD_HHMMSS/`

Each batch stores:

- Uploaded file copies.
- `metadata.json`
- `file_manifest.json`
- `field_mapping.json`
- `validation_result.json`
- `preview.json`
- `error_detail.json`
- `warning_detail.json`
- Exported validation workbook when requested.

Current formal dashboard data and approved baseline files are not touched.

## File Recognition

Recognition combines:

- File name.
- Worksheet names.
- Actual columns.
- Required-field score by structure.

Expected file classes:

- `new_product`
- `inventory`
- `sales`

New product preferred sheet:

- `过会通过汇总--仅商品编辑`

## Field Mapping

The backend records original field names and recommended standard fields in `field_mapping.json` and in the validation response.

Examples:

- `编码`, `商品编码`, `商品id`, `sku` -> `sku_code`
- `城市`, `战区`, `经营区域` -> `region`
- `O2O_启用门店数（不含药机和仓前店）` -> `enabled_store_count`
- `O2O_缺货门店数（不含药机和仓前店）` -> `out_of_stock_store_count`

Required fields missing from a slot produce an error.

SKU columns are read as text with `dtype=str`.

## Validation Rules

### New Product Data

Checks include:

- Total rows.
- Distinct SKU count.
- Central procurement SKU count.
- Local procurement SKU count.
- Non-central procurement rows.
- Blank SKU rows.
- Same-SKU attribute conflicts.
- Unparsed scope rows.
- Hunan rows.
- Central procurement target-region expansion estimate.
- Local procurement parsed-region rows.

Procurement preview rule:

- `集采` remains central procurement.
- All other raw procurement values preview as local procurement.
- Raw procurement value is retained.

### Inventory Data

Checks include:

- Covered regions.
- Missing regions.
- Guangzhou/Shenzhen missing inventory reminder.
- Enabled store count lower than out-of-stock store count.
- Negative physical stock.
- Negative available stock.
- Blank SKU rows.
- Duplicate SKU-region rows.
- Inventory company/region mapping failures.

Guangzhou/Shenzhen missing inventory is a warning/reminder, not an import-blocking error.

### Sales Data

Checks include:

- Actual months from `dt`.
- Slot month.
- Month inferred from file name.
- Month mismatch.
- Duplicate sales months across uploaded files.
- Latest partial-month start date, end date, and full-month flag.
- Changfeng rule preview count:
  - `三级部门名称 = 南京战区`
  - `四级部门名称 = 长丰药房一区`
- Sales numeric null counts for blank, `null`, `NULL`, and `Null`.
- Blank SKU rows.

Null checks are preview-only. Uploaded original files are not modified.

## API Endpoints

Added endpoints:

- `POST /api/import/create-batch`
- `POST /api/import/upload`
- `POST /api/import/validate`
- `GET /api/import/batches`
- `GET /api/import/batches/{batch_id}`
- `GET /api/import/batches/{batch_id}/preview`
- `GET /api/import/batches/{batch_id}/validation`
- `GET /api/import/batches/{batch_id}/export-report`
- `DELETE /api/import/batches/{batch_id}`

No formal publish, rollback, or data replacement endpoint was added.

## Delete Behavior

The delete endpoint first attempts physical deletion of the staging batch. If the local Windows/session environment blocks recursive deletion, the batch is marked as `deleted` in metadata and hidden from active batch lists.

This fallback keeps the UI behavior safe and prevents accidental formal data changes.
