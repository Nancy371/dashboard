# B2A.8 问题标签命名修复报告

生成时间：2026-06-24 16:54:51

## 修复结论

- 根本原因：重复文本替换。
- 已将生成逻辑改为标准标签常量，并将审计脚本替换逻辑改为幂等映射。
- 近90天门店动销率为0 SKU数：11
- 近90天门店动销率超过100% SKU数：92
- 两类SKU集合是否保持不变：True
- 剩余重复片段数量：0
- 指标是否保持不变：True
- 候选索引是否保持不变：True
- frontend是否保持不变：True

## 标准问题标签

- 0＜现货率＜50%
- 周五数据未匹配
- 当前有库存但5月销量为0
- 数据质量提示
- 无销售记录
- 现货率为0
- 近90天门店动销率为0
- 近90天门店动销率超过100%
- 部分目标区域周五数据未匹配

## 修复文件

- D:\sunwanxin.3\Desktop\新品复盘看板（codex)\data-staging\phase3b2a8_work\candidate-data\sku_summary.csv
- D:\sunwanxin.3\Desktop\新品复盘看板（codex)\data-staging\phase3b2a8_work\candidate-data\sku_region_detail.csv
- D:\sunwanxin.3\Desktop\新品复盘看板（codex)\data-staging\phase3b2a8_work\candidate-data\problem_summary.csv
- D:\sunwanxin.3\Desktop\新品复盘看板（codex)\data-output\B2A8候选版本最终人工验收包.xlsx
- D:\sunwanxin.3\Desktop\新品复盘看板（codex)\data-output\B2A8候选版本自动化测试结果.xlsx
- D:\sunwanxin.3\Desktop\新品复盘看板（codex)\data-output\B2A8候选版本自动化测试抽样.xlsx
