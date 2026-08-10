# B2A.8 候选页面预览数据契约

前端候选预览应读取：

- candidate_manifest.json
- candidate_metrics.json
- sku_summary.csv
- sku_region_detail.csv
- region_summary.csv
- procurement_type_summary.csv
- purchaser_summary.csv
- meeting_type_summary.csv
- approval_month_summary.csv
- problem_summary.csv
- candidate_filter_options.json

当前候选状态为 building，不能作为正式看板。页面必须展示“候选版本，尚未发布”。页面不得读取旧正式指标替代候选指标。

筛选后指标、明细和导出必须联动。采购负责人多选采用OR。SKU总数按唯一SKU去重，区域明细按SKU×区域展示。
