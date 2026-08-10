# 第三阶段B2A.1 候选版本报告

候选版本ID：`candidate_20260623_113947`

状态：`unpublished`

来源批次：`batch_20260622_194831`

候选目录：

`versions/candidate_20260623_113947/`

## 一、GMV口径

本轮已删除双GMV需求。

最终映射：

```text
总销售额 -> gmv
```

口径说明：

```text
GMV为剔除一盘货口径
```

未生成：

- `gmv_including_yipan`
- GMV含一盘货；
- GMV含一盘货贡献占比；
- 两类GMV对比。

销量双口径保留：

- `sales_qty_including_yipan = 总销量_含一盘货`
- `sales_qty_excluding_yipan = 总销量_剔除一盘货`

## 二、候选核心指标

| 指标 | 候选值 |
|---|---:|
| 候选SKU数 | 1341 |
| 候选SKU×有效经营区域明细行数 | 4031 |
| 有效计算现货率SKU数 | 1074 |
| 现货率为0 SKU数 | 171 |
| 0<现货率<50% SKU数 | 57 |
| 低现货率SKU总数 | 228 |
| 当前有库存但5月销量为0 SKU数 | 307 |
| 广深库存待补充SKU数 | 350 |

正式版指标仍保持：

```text
1388 / 1074 / 171 / 57 / 228 / 328 / 583
```

## 三、GMV与毛利结果

| 指标 | 候选值 |
|---|---:|
| GMV | 13,931,952.29 |
| 毛利额 | 2,490,487.66 |
| 毛利率 | 17.8761% |

毛利率公式：

```text
SUM(总毛利额) ÷ SUM(总销售额)
```

采用汇总后相除的加权口径，未使用简单平均。

## 四、集采有效区域新规则

规则：

- 有库存数据区域：`enabled_store_count > 0` 视为有效经营区域；
- 广州、深圳：任意月份 `总销量_剔除一盘货 > 0` 或 `GMV > 0`，根据销售推断为有效经营区域；
- 未启用且无实际销售的集采区域不进入候选明细和目标区域分母。

结果：

| 项目 | 数值 |
|---|---:|
| 旧规则集采SKU×区域行数 | 5263 |
| 新规则保留集采SKU×区域行数 | 2867 |
| 被移除无效集采SKU×区域行数 | 2396 |

广深库存仍显示数据暂缺，且不计算现货率。

## 五、候选输出

候选目录包含：

- `candidate_sku_summary.csv`
- `candidate_sku_region_detail.csv`
- `candidate_region_summary.csv`
- `candidate_purchaser_summary.csv`
- `candidate_approval_month_summary.csv`
- `candidate_procurement_summary.csv`
- `candidate_gmv_profit_summary.csv`
- `candidate_problem_products.csv`
- `removed_invalid_central_regions.csv`
- `candidate_metrics.json`
- `candidate_manifest.json`
- `calculation_log.txt`
- `run_result.json`
- `test_result.json`

差异Excel：

`data-output/新增需求候选版本差异对比.xlsx`

## 六、正式数据保护

本轮未覆盖正式数据、未发布候选版本、未切换正式版本。

正式指标核验通过：

```text
1388 / 1074 / 171 / 57 / 228 / 328 / 583
```

## 七、结论

候选版本已具备进入人工审核阶段的条件。

是否发布或切换为正式版本，需要进入后续B2B或发布流程后再执行。
