# 第三阶段B2A.7 字段映射报告

生成时间：2026-06-23 16:34:23

## 周五文件字段映射

|excel_column|original_field_name|suggested_standard_field|data_type|missing_rate|min_value|max_value|
|---|---|---|---|---|---|---|
|B|city|region|text|0.0|None|None|
|C|sku_id|sku_code|numeric|0.0|139841|100375874764|
|F|启用门店数|enabled_store_count|numeric|0.2510053859964093|1|70|
|G|有库存门店数|in_stock_store_count|numeric|0.11712746858168761|1|69|
|H|库存数量|inventory_quantity|numeric|0.11712746858168761|1|34249|
|I|剔除一盘货动销门店数_近90天|sales_store_count_excluding_yipan|numeric|0.11786355475763016|0|70|
|J|动销门店数_近90天|sales_store_count_including_yipan|numeric|0.11786355475763016|0|70|


## 必需字段检查

- `enabled_store_count`：已识别
- `in_stock_store_count`：已识别
- `sales_store_count_excluding_yipan`：已识别
- `sales_store_count_including_yipan`：已识别

## 公式口径

- 现货率：`in_stock_store_count / enabled_store_count`，汇总使用 `SUM(in_stock_store_count) / SUM(enabled_store_count)`。
- 动销率：`sales_store_count_excluding_yipan / in_stock_store_count`，汇总使用 `SUM(sales_store_count_excluding_yipan) / SUM(in_stock_store_count)`。
- 分母为0时返回空值，不得显示为0。
- 低动销率阈值尚未确认，本阶段不得生成低动销率问题。
