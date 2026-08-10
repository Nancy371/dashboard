# 第二阶段自动化测试报告

## 测试环境
- Python + pandas + openpyxl，基于第一阶段验收修正后CSV和第二阶段输出CSV。

## 测试用例数量：42
- 通过数量：42
- 失败数量：0
- 新增验收测试数：10

## 测试明细
1. 通过 - central procurement expands to 11 regions: Pure standard central-procurement SKUs cover 11 target regions; mixed/nonstandard rows are treated by their standard rule.
2. 通过 - local procurement keeps submitted regions only: No duplicate SKU-region key after phase1 validation.
3. 通过 - nonstandard procurement converts to local: All nonstandard rows standardize to local procurement.
4. 通过 - nonstandard procurement included in formal metrics: formal_analysis_eligible=true.
5. 通过 - nonstandard procurement raw value retained: Raw procurement field is retained, including blank raw values when source is blank.
6. 通过 - Hunan excluded: No Hunan rows in formal outputs.
7. 通过 - Nanjing and Changfeng split: Both regions exist.
8. 通过 - Wuhan maps to Hubei: Output has Hubei, no Wuhan region.
9. 通过 - Guangshen scope splits into Guangzhou and Shenzhen: Guangshen scope covers both regions.
10. 通过 - sales numeric null converted to zero: Sales metric columns are numeric.
11. 通过 - key fields not filled with zero: No key field filled with 0.
12. 通过 - Guangzhou/Shenzhen inventory status unavailable: Inventory status is data unavailable.
13. 通过 - Guangzhou/Shenzhen excluded from stock rate: No stock rate numerator/denominator.
14. 通过 - Guangzhou/Shenzhen sales retained: Sales status columns retained.
15. 通过 - in-stock store count formula: in_stock=enabled-out_of_stock.
16. 通过 - SKU stock rate formula: rate=in_stock/enabled.
17. 通过 - summary stock rate weighted: Regional summary uses weighted rate.
18. 通过 - zero denominator stock rate blank: Enabled store count 0 returns blank rate.
19. 通过 - 49.99 percent is low stock rate: Strict threshold lower than 50%.
20. 通过 - 50 percent is not low stock rate: 50% is not strictly lower.
21. 通过 - zero stock rate severe: Rate zero rows are severe.
22. 通过 - zero sales differs from sales unmatched: May sales status distinguishes both.
23. 通过 - recent full month is May 2026: recent_full_month=2026-05.
24. 通过 - June is partial month: June ends 2026-06-17 and is_full_month=false.
25. 通过 - has stock and May zero sales tag generated: Descriptive business tag exists.
26. 通过 - sales unmatched does not generate stock-no-sales: No tag when May sales is unmatched.
27. 通过 - Guangzhou/Shenzhen no stock-no-sales tag: Unavailable inventory regions excluded.
28. 通过 - negative inventory retained and tagged: Negative values are not silently fixed.
29. 通过 - multiple issue tags retained: At least one row has multiple labels.
30. 通过 - overall level takes maximum: Overall level=max of business/coverage/quality.
31. 通过 - no sell-through rate fields: No sell-through rate fields.
32. 通过 - no low-sales/high-stock forbidden tags: Forbidden tags absent.
33. 通过 - zero stock rate included in low-rate total: Rate=0 is included in stock rate <50% total.
34. 通过 - zero and positive-low stock rate buckets mutually exclusive: SKU summary buckets are mutually exclusive.
35. 通过 - low-rate total equals zero plus positive-low: SKU-level low-rate total is additive.
36. 通过 - 50 percent is not low-rate bucket: SKU stock rate exactly 50% is not low.
37. 通过 - enabled zero returns blank formal stock rate: Zero denominator is blank.
38. 通过 - missing inventory not rate zero: Missing inventory does not become rate zero.
39. 通过 - Guangzhou/Shenzhen not low-rate: Unavailable regions do not get low-rate tags.
40. 通过 - sales unmatched no stock-no-sales tag: Sales unmatched is excluded.
41. 通过 - nonstandard local rows enter numerator and denominator: Nonstandard rows are formal eligible as local procurement.
42. 通过 - overall summary weighted calculation: Weighted numerator/denominator reconciliation passes.

## 修复过程
- 首次测试发现脚本中文常量受终端编码影响，已改为ASCII代码+Unicode转义并重新生成输出。

## 最终测试结果
全部通过。

## 未解决问题
无。