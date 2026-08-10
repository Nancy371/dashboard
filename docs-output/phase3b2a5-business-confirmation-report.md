# 第三阶段B2A.5 空白铺货范围业务确认落地报告

## 执行结论

业务已确认 B2A.4 中5个原始铺货范围为空的集采SKU，均按“全国”处理，目标铺货范围展开为全部11个经营区域。

本轮仅创建新的未发布候选版本，未发布、未切换正式版本、未覆盖正式看板、未修改原始Excel或暂存Excel。

## 新候选版本

- 上一候选版本：`candidate_20260623_133452`
- 新候选版本：`candidate_20260623_150948`
- 新候选状态：`unpublished`
- 上一候选状态：`superseded_for_blank_scope_business_confirmation`
- 发布就绪状态：`ready_for_b2b`

## 业务覆盖配置

已生成业务确认覆盖配置：

`data-staging/batch_20260622_194831/business_scope_overrides.json`

覆盖规则：

- `raw_scope = 空白`
- `override_scope = 全国`
- `override_reason = 原始铺货范围为空，经业务确认按全国11城监控`
- `confirmed_by_business = true`
- `included_in_candidate = true`

5个SKU均保留：

- 原始铺货范围为空；
- 业务确认铺货范围为全国；
- 标准化铺货范围为全国；
- 铺货范围确认来源为业务人工确认；
- 目标经营区域数为11。

## 11城展开结果

5个SKU均已展开为：

杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰

核验结果：

- 每个SKU恰好11个区域；
- 合计新增SKU×区域明细55条；
- 未生成湖南；
- 未生成第12个无关区域；
- 未重复生成同一SKU×区域。

## 候选指标

| 指标 | 新候选版本 |
|---|---:|
| 新品SKU数 | 1388 |
| SKU×经营区域明细行数 | 5119 |
| 有效计算现货率SKU数 | 1027 |
| 现货率为0SKU数 | 168 |
| 0＜现货率＜50%SKU数 | 54 |
| 低现货率SKU总数 | 222 |
| 当前有库存但5月销量为0SKU数 | 301 |
| 广深库存待补充SKU数 | 470 |
| GMV | 12,971,162.31 |
| 毛利额 | 2,273,202.23 |
| 毛利率 | 17.5250% |

## 文件保护

原始Excel哈希保持不变：

- 项目根目录新品基础数据：`1473495d64603670f3e94535f128cced369aebf760f36e71a9e6db329e3498b8`
- 暂存新品基础数据：`a8c2aa5842c3fd015e3c279d993822648b88eb5b8f017b2f34311589f3f4211e`

正式看板指标仍保持：

`1388 / 1074 / 171 / 57 / 228 / 328 / 583`

## 输出文件

- `versions/candidate_20260623_150948/`
- `data-output/5个空白铺货范围SKU业务确认重算明细.xlsx`
- `data-output/B2A5候选版本差异对比.xlsx`
- `data-output/B2A5候选版本最终人工审核包.xlsx`
- `versions/candidate_20260623_150948/b2a5_result.json`
- `data-staging/batch_20260622_194831/business_scope_overrides.json`
