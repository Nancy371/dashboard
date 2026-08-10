# 数据审计和匹配结果

本报告仅覆盖 PRD 第一阶段：数据审计和匹配。未开发正式看板页面，未修改原始 Excel 文件。

## 原始路径说明

- PRD 指定路径 `docs/PRD.md`、`data/raw/` 在当前项目中不存在；本轮按项目根目录中的 PRD 和 8 个 Excel 文件执行。
- 输出目录：`data-output/` 和 `docs-output/`。

## Excel 文件、工作表、字段和行数

### 1月全品销售数据.xlsx / 0
- 数据行数：145066
- 字段数：14
- 字段：dt, 三级部门名称, 四级部门名称, 商品id, 总销量_含一盘货, 总销量_剔除一盘货, 总销售额, 总毛利额, O2O销量, O2O销售额, O2O毛利额, 线下销量, 线下销售额, 线下毛利额

### 2月全品销售数据.xlsx / 0
- 数据行数：139833
- 字段数：14
- 字段：dt, 三级部门名称, 四级部门名称, 商品id, 总销量_含一盘货, 总销量_剔除一盘货, 总销售额, 总毛利额, O2O销量, O2O销售额, O2O毛利额, 线下销量, 线下销售额, 线下毛利额

### 3月全品销售数据.xlsx / 0
- 数据行数：140934
- 字段数：14
- 字段：dt, 三级部门名称, 四级部门名称, 商品id, 总销量_含一盘货, 总销量_剔除一盘货, 总销售额, 总毛利额, O2O销量, O2O销售额, O2O毛利额, 线下销量, 线下销售额, 线下毛利额

### 4月全品销售数据.xlsx / 0
- 数据行数：140883
- 字段数：14
- 字段：dt, 三级部门名称, 四级部门名称, 商品id, 总销量_含一盘货, 总销量_剔除一盘货, 总销售额, 总毛利额, O2O销量, O2O销售额, O2O毛利额, 线下销量, 线下销售额, 线下毛利额

### 5月全品销售数据.xlsx / 0
- 数据行数：140751
- 字段数：14
- 字段：dt, 三级部门名称, 四级部门名称, 商品id, 总销量_含一盘货, 总销量_剔除一盘货, 总销售额, 总毛利额, O2O销量, O2O销售额, O2O毛利额, 线下销量, 线下销售额, 线下毛利额

### 6月截至617销售数据.xlsx / 0
- 数据行数：142192
- 字段数：14
- 字段：dt, 三级部门名称, 四级部门名称, 商品id, 总销量_含一盘货, 总销量_剔除一盘货, 总销售额, 总毛利额, O2O销量, O2O销售额, O2O毛利额, 线下销量, 线下销售额, 线下毛利额

### 全品库存分析数据.xlsx / 总部库存分析t1数据_20260618161807
- 数据行数：138286
- 字段数：9
- 字段：药房名称（总部）, sku, 商品通用名, 商品名称, 近90天销量, O2O_启用门店数（不含药机和仓前店）, O2O_缺货门店数（不含药机和仓前店）, 门店现货库存, 门店可用库存

### 新品基础数据.xlsx / 提报商品（新）
- 数据行数：37
- 字段数：43
- 字段：新品确认表 （*必填）, Unnamed: 1, Unnamed: 2, Unnamed: 3, Unnamed: 4, Unnamed: 5, Unnamed: 6, Unnamed: 7, Unnamed: 8, Unnamed: 9, Unnamed: 10, Unnamed: 11, Unnamed: 12, Unnamed: 13, Unnamed: 14, Unnamed: 15, Unnamed: 16, Unnamed: 17, Unnamed: 18, Unnamed: 19, Unnamed: 20, Unnamed: 21, Unnamed: 22, Unnamed: 23, Unnamed: 24, Unnamed: 25, Unnamed: 26, Unnamed: 27, Unnamed: 28, Unnamed: 29, Unnamed: 30, Unnamed: 31, 返利政策拆分（返利金额涉及的项目拆分）, Unnamed: 33, Unnamed: 34, Unnamed: 35, Unnamed: 36, Unnamed: 37, Unnamed: 38, Unnamed: 39, Unnamed: 40, Unnamed: 41, 医保内容

### 新品基础数据.xlsx / 过会通过汇总--仅商品编辑
- 数据行数：1648
- 字段数：10
- 字段：编码, 商品名称, 规格, 生产厂商, 品牌, 城市, 采购, 集地, 新品确认日期, 启用时间

### 新品基础数据.xlsx / Sheet16
- 数据行数：128
- 字段数：69
- 字段：3.18会议结论, 商品意见, 填表时间, 商品编码, 商品名称*, 规格*, 生产厂家*, 品牌*, 市场排名
年销售规模，渠道占比，竞对市场情况, 引进原因
（行业30天销量）, 一级分类*, 二级分类*, 三级分类*, 成分, 提报人*, 销售渠道*, 是否纯新品*, 集采&地采, 铺货城市*
全国包含广深, 铺货数量, 采购经理负责人*, 集地, 渠道属性, 物流标签, 开票价*, 返利金额*, 购进底价（开票价-返利）, 折算最小单位成本底价, 建议零售价*, 建议零售价毛利率*, 销售毛利率（1-开票价/建议零售价）*, 返利后综合毛利率*（1-购进底价/建议零售价）, 政策1, 政策1对应金额, 政策2, 政策2对应金额, 返利支付方式, 返利支付周期, 结算方式*, 供应商, 是否厂家直供, 是否退换货*, 是否中标, 中标城市, 中标价格, 是否统筹, 统筹省份, 品类运营负责人*, 竞对均价*, 折算单个规格成本竞对售价, 折算单个规格成本竞对售价毛利率, 新品预估周单量, 新品所在分类品均周均单量, 单量爬坡时间（如新品预估单量低于所在分类，需补充爬坡时间）, 秒送销售情况, 美团销售情况, 饿了么销售情况, 是否同意引入*, 理由, 商品建议零售价*, 毛利目标（品类综合）*, 在营品折算单个规格成本*, 定价分层
高、中、低*, 同通用名品规数*, B2C近一个销量, 是否同意引入*.1, 理由.1, 商品, 重点备注

### 新品基础数据.xlsx / 历史新品会底表2-新表头
- 数据行数：1546
- 字段数：29
- 字段：Unnamed: 0, Unnamed: 1, Unnamed: 2, 新品确认表 （*必填）, Unnamed: 4, Unnamed: 5, Unnamed: 6, Unnamed: 7, Unnamed: 8, Unnamed: 9, Unnamed: 10, Unnamed: 11, Unnamed: 12, Unnamed: 13, Unnamed: 14, Unnamed: 15, Unnamed: 16, Unnamed: 17, Unnamed: 18, 新品确认表, Unnamed: 20, Unnamed: 21, Unnamed: 22, Unnamed: 23, Unnamed: 24, Unnamed: 25, Unnamed: 26, Unnamed: 27, 返利政策拆分（返利金额涉及的项目拆分）

### 新品基础数据.xlsx / 提报商品
- 数据行数：114
- 字段数：19
- 字段：Unnamed: 0, Unnamed: 1, 新品确认表 （*必填）, Unnamed: 3, Unnamed: 4, Unnamed: 5, Unnamed: 6, Unnamed: 7, Unnamed: 8, Unnamed: 9, Unnamed: 10, Unnamed: 11, Unnamed: 12, Unnamed: 13, Unnamed: 14, Unnamed: 15, Unnamed: 16, Unnamed: 17, 新品确认表

### 新品基础数据.xlsx / 新品引进确认表（采购商品填写）
- 数据行数：32
- 字段数：0
- 字段：无表头字段

### 新品基础数据.xlsx / 新品引进汇总表
- 数据行数：3
- 字段数：2
- 字段：Unnamed: 0, 附件三：新品讨论会结果汇总表

### 新品基础数据.xlsx / 品类成本分析
- 数据行数：31
- 字段数：0
- 字段：无表头字段

### 新品基础数据.xlsx / 新品引进汇总(10.22)
- 数据行数：17
- 字段数：1
- 字段：谁提报谁填写

### 新品基础数据.xlsx / Sheet10
- 数据行数：57
- 字段数：1
- 字段：编码

### 新品基础数据.xlsx / 2.11
- 数据行数：133
- 字段数：42
- 字段：Unnamed: 0, Unnamed: 1, 新品确认表 （*必填）, Unnamed: 3, Unnamed: 4, Unnamed: 5, Unnamed: 6, Unnamed: 7, Unnamed: 8, Unnamed: 9, Unnamed: 10, Unnamed: 11, Unnamed: 12, Unnamed: 13, Unnamed: 14, Unnamed: 15, Unnamed: 16, Unnamed: 17, Unnamed: 18, 新品确认表, Unnamed: 20, Unnamed: 21, Unnamed: 22, Unnamed: 23, Unnamed: 24, Unnamed: 25, Unnamed: 26, Unnamed: 27, Unnamed: 28, Unnamed: 29, Unnamed: 30, 返利政策拆分（返利金额涉及的项目拆分）, Unnamed: 32, Unnamed: 33, Unnamed: 34, Unnamed: 35, Unnamed: 36, Unnamed: 37, Unnamed: 38, Unnamed: 39, Unnamed: 40, 医保内容

### 新品基础数据.xlsx / Sheet14
- 数据行数：8
- 字段数：56
- 字段：2.25会议结论, 填表时间, 商品编码, 商品名称*, 规格*, 生产厂家*, 品牌*, 市场排名
年销售规模，渠道占比，竞对市场情况, 引进原因
（行业30天销量）, 提报人*, 销售渠道*, 是否纯新品*, 集采&地采, 铺货城市*
全国包含广深, 铺货数量, 采购经理负责人*, 集地, 渠道属性, 物流标签, 开票价*, 返利金额*, 购进底价（开票价-返利）, 折算最小单位成本底价, 建议零售价*, 建议零售价毛利率*, 政策1, 政策1对应金额, 政策2, 政策2对应金额, 返利支付方式, 返利支付周期, 结算方式*, 供应商, 是否厂家直供, 是否退换货*, 是否中标, 中标城市, 中标价格, 是否统筹, 统筹省份, 品类运营负责人*, 竞对均价*, 折算单个规格成本竞对售价, 折算单个规格成本竞对售价毛利率, 是否同意引入*, 理由, 商品建议零售价*, 毛利目标（品类综合）*, 在营品折算单个规格成本*, 定价分层
高、中、低*, 同通用名品规数*, B2C近一个销量, 是否同意引入*.1, 理由.1, 商品, 重点备注

### 新品基础数据.xlsx / 历史过会
- 数据行数：2463
- 字段数：43
- 字段：新品确认表 （*必填）, Unnamed: 1, Unnamed: 2, Unnamed: 3, Unnamed: 4, Unnamed: 5, Unnamed: 6, Unnamed: 7, Unnamed: 8, Unnamed: 9, Unnamed: 10, Unnamed: 11, Unnamed: 12, Unnamed: 13, Unnamed: 14, Unnamed: 15, Unnamed: 16, Unnamed: 17, Unnamed: 18, Unnamed: 19, Unnamed: 20, Unnamed: 21, Unnamed: 22, Unnamed: 23, Unnamed: 24, Unnamed: 25, Unnamed: 26, Unnamed: 27, Unnamed: 28, Unnamed: 29, Unnamed: 30, Unnamed: 31, 返利政策拆分（返利金额涉及的项目拆分）, Unnamed: 33, Unnamed: 34, Unnamed: 35, Unnamed: 36, Unnamed: 37, Unnamed: 38, Unnamed: 39, Unnamed: 40, Unnamed: 41, 医保内容

### 新品基础数据.xlsx / 新品上架时间规则
- 数据行数：8
- 字段数：0
- 字段：无表头字段

### 新品基础数据.xlsx / Sheet17
- 数据行数：75007
- 字段数：6
- 字段：商品编码, 集团商品状态, Unnamed: 2, Unnamed: 3, 商品编码.1, 资质状态

### 新品基础数据.xlsx / Sheet20
- 数据行数：82
- 字段数：41
- 字段：2026/4/1会议结论, 商品意见, 商品编码, 商品名称*, 规格*, 生产厂家*, 品牌*, 市场排名
年销售规模，渠道占比，竞对市场情况, 引进原因
（行业30天销量）, 一级分类*, 二级分类*, 三级分类*, 成分, 提报人*, 销售渠道*, 是否纯新品*, 集采&地采, 铺货城市*
全国包含广深, 铺货数量, Unnamed: 19, 采购经理负责人*, 渠道属性, 物流标签, 开票价*, 返利金额*, 购进底价（开票价-返利）, 折算最小单位成本底价, 建议零售价*, 建议零售价毛利率*, 销售毛利率（1-开票价/建议零售价）*, 返利后综合毛利率*（1-购进底价/建议零售价）, 政策1, 政策1对应金额, 政策2, 政策2对应金额, 返利支付方式, 返利支付周期, 结算方式*, 供应商, 是否厂家直供, 是否退换货*

### 新品基础数据.xlsx / Sheet18
- 数据行数：75143
- 字段数：2
- 字段：商品编码, 基础零售价

### 新品基础数据.xlsx / 历史新品会底表1
- 数据行数：200
- 字段数：19
- 字段：Unnamed: 0, Unnamed: 1, 新品确认表 （*必填）, Unnamed: 3, Unnamed: 4, Unnamed: 5, Unnamed: 6, Unnamed: 7, Unnamed: 8, Unnamed: 9, Unnamed: 10, Unnamed: 11, Unnamed: 12, Unnamed: 13, Unnamed: 14, Unnamed: 15, Unnamed: 16, Unnamed: 17, 新品确认表

### 新品基础数据.xlsx / WpsReserved_CellImgList
- 数据行数：0
- 字段数：0
- 字段：无表头字段

## PRD 字段核对

- 新品基础数据：缺失字段 无；额外字段 无。
- 1月全品销售数据.xlsx：缺失字段 无；额外字段 无。
- 2月全品销售数据.xlsx：缺失字段 无；额外字段 无。
- 3月全品销售数据.xlsx：缺失字段 无；额外字段 无。
- 4月全品销售数据.xlsx：缺失字段 无；额外字段 无。
- 5月全品销售数据.xlsx：缺失字段 无；额外字段 无。
- 6月截至617销售数据.xlsx：缺失字段 无；额外字段 无。
- 全品库存分析数据：缺失字段 无；额外字段 无。

## 新品基础数据审计

- original_rows: 1647
- valid_sku_count: 1396
- empty_sku_rows: 1
- procurement_type_counts: {'地采': 923, '集采': 473, '': 1}
- procurement_type_abnormal_rows: 4
- scope_unresolved_rows: 10
- duplicate_sku_rows: 340
- attribute_conflict_sku_count: 90
- hunan_excluded_scope_rows: 0
- scope_rows_after_expand: 6492

## 销售数据审计

- 1月全品销售数据.xlsx：月份 2026-01，截止 2026-01-31，完整月 True，原始 145066 行，null转0 326090 个，长丰调整 4571 行，湖南剔除 0 行，区域无法识别 0 行，SKU为空 0 行，汇总前 145066 行，汇总后 53775 行。
- 2月全品销售数据.xlsx：月份 2026-02，截止 2026-02-28，完整月 True，原始 139833 行，null转0 281740 个，长丰调整 4561 行，湖南剔除 0 行，区域无法识别 0 行，SKU为空 0 行，汇总前 139833 行，汇总后 51686 行。
- 3月全品销售数据.xlsx：月份 2026-03，截止 2026-03-31，完整月 True，原始 140934 行，null转0 260710 个，长丰调整 4517 行，湖南剔除 0 行，区域无法识别 0 行，SKU为空 0 行，汇总前 140934 行，汇总后 52139 行。
- 4月全品销售数据.xlsx：月份 2026-04，截止 2026-04-30，完整月 True，原始 140883 行，null转0 252030 个，长丰调整 4564 行，湖南剔除 0 行，区域无法识别 0 行，SKU为空 0 行，汇总前 140883 行，汇总后 52537 行。
- 5月全品销售数据.xlsx：月份 2026-05，截止 2026-05-31，完整月 True，原始 140751 行，null转0 245290 个，长丰调整 4578 行，湖南剔除 0 行，区域无法识别 0 行，SKU为空 0 行，汇总前 140751 行，汇总后 52878 行。
- 6月截至617销售数据.xlsx：月份 2026-06，截止 2026-06-17，完整月 False，原始 142192 行，null转0 320790 个，长丰调整 4483 行，湖南剔除 0 行，区域无法识别 0 行，SKU为空 0 行，汇总前 142192 行，汇总后 54485 行。

## 库存数据审计

- data_date: 2026-06-18
- raw_rows: 138286
- covered_regions: ['上海', '北京', '南京', '天津', '成都', '杭州', '湖北', '重庆', '长丰']
- missing_regions: ['广州', '深圳']
- guangzhou_shenzhen_missing_note: 广州、深圳库存状态按PRD标记为数据暂缺，不补0。
- empty_sku_rows: 0
- unknown_inventory_region_rows: 0
- hunan_excluded_rows: 0
- enabled_lt_out_of_stock_rows: 0
- negative_stock_rows: 250
- duplicate_sku_region_source_rows: 0
- rows_after_aggregation: 138286
- null_replacements: 0
- bad_numeric_values: 0

## 输出表概览

- SKU 汇总表：1388 行，已输出 `data-output/sku_summary.csv`。
- SKU×经营区域明细表：6492 行，已输出 `data-output/sku_region_detail.csv`。
- 20 SKU 抽样核对表：20 行，已输出 `data-output/sample_match_check.csv`。

## 随机抽样核对（至少20个SKU）

| sku_code | product_name | procurement_type | target_regions | detail_region_rows | sales_month_region_matches | inventory_region_matches | inventory_statuses | sales_statuses |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 100040493874 | [优世安] 熊去氧胆酸胶囊 | 集采 | 杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰 | 11 | 18 | 4 | matched_nonzero、matched_zero、record_not_found、source_region_unavailable | matched_nonzero、record_not_found |
| 3172849 | 龟龄集 | 地采 | 成都 | 1 | 10 | 3 | matched_nonzero | matched_zero |
| 100127264319 | 奥美拉唑肠溶胶囊 | 地采 | 上海 | 1 | 6 | 3 | matched_nonzero | matched_nonzero |
| 100317148614 | 银黄口服液 | 地采 | 湖北 | 1 | 6 | 2 | matched_nonzero | matched_nonzero |
| 100210191212 | 万通筋骨贴 | 地采 | 北京 | 1 | 15 | 2 | matched_nonzero | matched_zero |
| 100276293512 | 三诺捷准尿酸试纸 | 地采 | 成都 | 1 | 3 | 2 | matched_nonzero | matched_zero |
| 100269319288 | 黄芪破壁饮片 | 集采 | 杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰 | 11 | 14 | 6 | matched_nonzero、matched_zero、record_not_found、source_region_unavailable | matched_nonzero、record_not_found |
| 100315262250 | 杜蕾斯战甲延时装 | 集采 | 杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰 | 11 | 50 | 8 | matched_nonzero、record_not_found、source_region_unavailable | matched_nonzero、record_not_found |
| 100300342006 | 可孚通慈海水鼻腔喷雾等渗I型 | 地采 | 上海 | 1 | 6 | 3 | matched_nonzero | matched_nonzero |
| 100223259423 | 可孚蒸汽眼罩 | 地采 | 湖北 | 1 | 16 | 2 | matched_nonzero | matched_zero |
| 100146855647 | 普济丸又名香港保济丸李众胜堂 | 地采 | 广州、深圳 | 2 | 2 | 2 | source_region_unavailable | record_not_found |
| 100330066478 | 蒲地蓝消炎片 | 集采 | 杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰 | 11 | 5 | 4 | matched_nonzero、matched_zero、record_not_found、source_region_unavailable | matched_nonzero、matched_zero、record_not_found |
| 100150476296 | 茶苯海明片 | 集采 | 杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰 | 11 | 44 | 9 | matched_nonzero、matched_zero、source_region_unavailable | matched_nonzero、matched_zero |
| 100295162874 | 来益牌叶黄素咀嚼片双瓶装 | 地采 | 上海 | 1 | 6 | 3 | matched_nonzero | matched_nonzero |
| 100236571415 | 人参健脾丸 | 地采 | 湖北 | 1 | 7 | 3 | matched_nonzero | matched_nonzero |
| 100282342138 | 龙眼肉 | 集采 | 杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰、杭州 | 12 | 22 | 5 | matched_nonzero、record_not_found、source_region_unavailable | matched_nonzero、matched_zero、record_not_found |
| 100084965465 | 杰士邦気动手动飞机杯男士性脱敏训练男用插入吞吐成人自慰发泄情趣用品 | 集采 | 杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰 | 11 | 39 | 8 | matched_nonzero、matched_zero、record_not_found、source_region_unavailable | matched_nonzero、matched_zero、record_not_found |
| 100252468765 | 天粤健黄芪（小片） | 地采 | 广州、深圳 | 2 | 6 | 3 | source_region_unavailable | matched_nonzero |
| 100017397364 | 醒脾胶囊 | 地采 | 杭州 | 1 | 1 | 2 | matched_nonzero | record_not_found |
| 100016331079 | 康妇凝胶 | 地采 | 杭州 | 1 | 0 | 0 | record_not_found | record_not_found |

## 异常记录

- 未发现数值字段无法转换异常。
- 广州、深圳销售数据正常整理；库存状态按 PRD 标记为“数据暂缺”，未补 0。
- 湖南已剔除，不纳入正式分析。

## 待确认问题

- 当前项目结构与 PRD 描述不一致：PRD 和 Excel 均位于项目根目录，不在 `docs/` 与 `data/raw/`。
- 新品基础文件存在多个历史/辅助工作表；本轮按 PRD 使用 `过会通过汇总--仅商品编辑`。
- 有 10 行新品铺货范围无法按规则解析，需业务确认。
- 库存区域根据 `药房名称（总部）` 文本识别，如存在公司名称不含标准区域字样的新增值，需要补充映射表。