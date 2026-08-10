# 第三阶段B2A.7 后续实施方案

生成时间：2026-06-23 16:34:23

## 推荐实施顺序

1. 业务确认周五文件的唯一有效版本和业务日期。
2. 确认B、C、F-J字段映射，尤其是剔除一盘货动销门店数字段。
3. 处理城市×SKU重复记录规则，确认是否汇总、去重或按渠道拆分。
4. 确认长丰在周五文件中是否可独立识别；若不可识别，不得重构候选。
5. 确认新品与运动式补品重复SKU处理规则。
6. 确认运动式补品空白铺货范围。
7. 在确认后创建新的候选重构版本，不覆盖 `candidate_20260623_154357`。
8. 新候选页面新增 `monitoring_product_type` 筛选，并继承B2A.6全部页面修复。

## 数据模型调整建议

新增字段：

- `monitoring_product_type`
- `inventory_enable_source`
- `enabled_store_count`
- `in_stock_store_count`
- `sales_store_count_including_yipan`
- `sales_store_count_excluding_yipan`
- `stock_rate`
- `sell_through_store_rate`

运动式补品：

- `approval_date = 不适用`
- `approval_month = 不适用`

## 不得实施事项

- 不得继续读取旧“全品库存分析数据”作为新候选启用和库存来源。
- 不得用周五文件覆盖1-6月GMV、毛利和历史销量。
- 不得自行设置低动销率阈值。
- 不得因重复SKU自动静默去重。
- 不得给运动式补品补虚假过会时间。

## 当前是否具备进入下一阶段

否。存在阻断项：新品与运动式补品存在重复SKU，需业务确认后才能重算
