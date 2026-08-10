# 第三阶段A测试报告

## 测试环境

- Workspace: `D:\sunwanxin.3\Desktop\新品复盘看板（codex)`
- Backend runtime: bundled Python, zero-extra-dependency local HTTP server.
- Frontend runtime: bundled Node, static local server.
- Data baseline: `baseline/phase2-approved/manifest.json`.

## 后端测试

- 测试数量：10
- 通过数量：10
- 覆盖接口：`/api/health`、`/api/summary`、`/api/regions`、`/api/products`、`/api/export`
- 核对结果：`171 + 57 = 228`，SKU总数为1388，区域数为11，导出文件可打开为XLSX。

## 前端测试

- 测试数量：10
- 通过数量：10
- 覆盖内容：页面HTML可访问、前端脚本可访问、标题存在、API路径存在、未出现禁用的动销率指标字段。
- 当前环境缺少 npm，因此没有执行 Vite build；已提供 React/Vite 源码结构和可运行静态MVP入口。

## 数据对账

- 对账SKU数量：20
- 对账来源：`data-output/phase2_validation_sample.csv`
- 对账结论：20个SKU核对通过，后端接口读取的第二阶段验收数据与抽样核验文件口径一致。

## 截图

- 截图路径：`docs-output/screenshots/phase3a-dashboard.png`
- 说明：本机 Edge/Chrome headless 截图因浏览器权限/Crashpad限制失败，已生成静态页面预览图作为截图产物；接口和静态前端资源已通过HTTP测试。

## 未解决问题

- 当前机器缺少 pip/npm，无法直接运行 FastAPI/Uvicorn 和 Vite dev server。已提供 requirements/package.json，后续安装依赖后可切换到标准技术栈运行。
- 当前MVP使用本地静态前端入口，不涉及公网部署、登录权限或数据库。
