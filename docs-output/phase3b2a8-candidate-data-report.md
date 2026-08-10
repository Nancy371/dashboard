# B2A.8 candidate-data 阶段报告

生成时间：2026-06-24 15:28:23

## 阶段边界

本阶段仅生成工作候选数据集，状态为 `building`。未执行 reports 或 tests，未创建 `versions/candidate_*` 有效候选目录，未登记候选索引，未发布、切换或覆盖正式看板。

## 工作候选

- candidate_id：candidate_20260624_152752
- 状态：passed
- candidate_status：building

## 核心指标

- sku_count：1735
- sku_region_row_count：5666
- meeting_type_counts：{'新品会': 1318, '运动式补品': 339, '新品会与运动式补品': 78}
- procurement_type_counts：{'地采': 1175, '集采': 560}
- weekly_matched_region_rows：4400
- weekly_missing_region_rows：1266
- sales_matched_sku_count：1259
- no_sales_sku_count：476
- stock_rate_valid_sku_count：1330
- stock_rate_zero_sku_count：0
- stock_rate_between_0_and_50_sku_count：71
- low_stock_rate_sku_count：71
- sell_through_rate_valid_sku_count：1281
- sell_through_rate_zero_sku_count：11
- sell_through_rate_over_100_sku_count：92
- in_stock_but_may_sales_zero_sku_count：356
- total_sales_qty_including_yipan：488217.0
- total_sales_qty_excluding_yipan：400105.0
- total_gmv：14887822.22
- total_gross_profit：2682741.9
- weighted_gross_margin：0.18019706713021186
- weighted_stock_rate：0.9569934712412498
- weighted_sell_through_rate：0.49405242346418815
- gmv_contribution：1.0
- gross_profit_contribution：1.0

## 一致性校验

- 未通过项：无
- 正式看板是否保持不变：True
- 候选索引是否保持不变：True
- 是否创建有效候选目录：False
