# 第三阶段A本地看板MVP设计说明

## 技术架构

- 数据基线：`baseline/phase2-approved/` 保存第二阶段验收版文件副本和 SHA256 清单。
- 后端：`backend/app/simple_server.py` 提供本地 HTTP API，复用 `scripts/phase2_stock_sales.py` 和 `config/analysis_rules.json`。
- 前端：`frontend/` 提供本地看板页面；当前环境无 npm，因此使用静态入口 `static-server.mjs` 运行，保留 React/Vite 源码结构。

## 页面结构

- 顶部信息区：数据更新时间、最近完整月、销售截止日期、数据版本。
- 筛选器：采购类型、经营区域、采购负责人、问题类型、SKU/商品名搜索。
- 指标卡：SKU数、有效现货率SKU、总体加权现货率、低现货率、现货率为0、0<现货率<50%、有库存5月无销售、库存待补充。
- 图表：经营区域现货率、1-6月销量趋势、问题商品分布。
- SKU明细表：支持筛选、导出、点击SKU查看区域明细。

## 接口说明

- `GET /api/health`
- `GET /api/summary`
- `GET /api/regions`
- `GET /api/purchasers`
- `GET /api/products`
- `GET /api/products/{sku_code}/regions`
- `GET /api/sales-trend`
- `POST /api/recalculate`
- `GET /api/export`

## 指标来源

指标来自第二阶段验收修正后的 CSV/XLSX 输出。现货率、采购类型转换、问题识别均由后端读取第二阶段结果返回，前端只负责展示、筛选和导出触发。

## 广州深圳处理

广州、深圳销售正常展示；库存字段显示“数据暂缺”，不参与现货率分子和分母，不生成低现货率、现货率为0、全部缺货或有库存无销售标签。

## 导出逻辑

后端按接口参数生成 XLSX，包括当前筛选明细、低现货率、现货率为0、有库存5月无销售、库存待补充、区域汇总和采购负责人汇总。

## 后续扩展

安装 npm/pip 后，可将静态入口替换为 Vite dev server 和 FastAPI/Uvicorn；业务规则仍保留在 Python 后端。
