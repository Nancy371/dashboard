# 新品复盘看板项目交接

## 业务背景与当前功能

看板用于复盘新品及运动式补品在正式 11 城的提报、启用、库存、现货、近 90 天门店动销、月度销售和毛利表现，并支持集采/地采、城市、提报采购、过会类型、过会月份、品类负责人和品类采购负责人等筛选。页面包含总览、城市汇总、SKU 明细、SKU 销售明细、库存分析、导出和数据更新中心。

正式 11 城为：杭州、成都、湖北、重庆、广州、深圳、北京、上海、天津、南京、长丰。武汉统一映射为湖北；广深展开为广州和深圳，川渝展开为成都和重庆，京津展开为北京和天津，北上广深展开为四城。全国/全仓等范围关键词按 `config/scope_rules.json` 解析。

## 代码入口与启动方式

- 正式本地入口：`python -m backend.app.simple_server`。根目录 `start-dashboard.bat` 使用项目内 `backend/.venv` 启动单进程，默认访问 `http://localhost:8000/`。
- 后端兼容 API 与静态前端均由 `backend/app/simple_server.py` 提供。`backend/app/main.py` 是 FastAPI 路由实现/兼容入口，不是当前批处理启动脚本使用的入口。
- 前端源码入口为 `frontend/index.html` 与 `frontend/src/static-dashboard.js`/`static-dashboard-hotfix.js`；库存页、候选页、导入页和数据更新中心分别使用同目录 HTML 与 `frontend/src/` 资源。
- 前端开发构建：在 `frontend/` 执行 `pnpm install --frozen-lockfile`、`pnpm run build`；Vite 开发端口为 5173，代理 API 到 8000。
- 环境检查：`check-environment.bat`。停止本地单进程：`stop-dashboard.bat`。

## 数据目录与更新流程

权威输入均相对项目根目录：

- `新品基础数据/sku底表.xlsx`：新品主数据、过会类型、铺货城市等。
- `新品基础数据/采购分工表.xlsx`：品类采购负责人权威表。
- `新品基础数据/商品部人员分工表.xlsx`：原品类负责人权威表。
- `启用、库存、动销数据/静姐每周五销售明细数据.csv`：周五启用、库存和现货数据。
- `启用、库存、动销数据/新品动销率.csv`：近 90 天门店动销及分类来源。
- `启用、库存、动销数据/总部库存分析t1数据.xlsx`：库存分析页数据。
- `销售数据/1月全品销售数据.csv` 至 `8月全品销售数据.csv`（7 月文件名为“7月至昨...”）：月度销售与毛利原始数据。
- `data-output/formal-current/`：当前正式聚合数据；`formal-current-pointer.json` 记录活动版本。
- `data-output/monthly_new_product_sales_aggregated.csv`：月度趋势与 SKU 销售明细聚合数据。

更新中心入口是 `/update-center.html`。标准流程为扫描输入目录、校验、预览、确认正式更新；正式切换采用临时目录和原子重命名，更新前创建快照。迁移包保留当前正式数据和全部更新代码，但不迁移旧电脑的历史 staging、快照和回滚版本。新电脑首次更新前应先备份当前包，并在预览页确认阻断项为零。

导出文件通过浏览器下载，不依赖旧电脑固定导出路径。服务日志和 PID 写入项目内 `logs/`，上传暂存写入 `data-staging/`，快照写入 `snapshots/`。

## 指标计算口径

- 新品 SKU 数：去重 SKU 编码数。
- GMV：总销售额求和，正式默认剔除一盘货口径。
- 毛利率：`SUM(总毛利额) / SUM(总销售额)`，按金额加权，不对行毛利率做简单平均。
- 总体加权现货率：有效区域有库存门店数之和 / 启用门店数之和；页面与导出对超过 100% 的现货率封顶展示。
- 近 90 天剔除一盘货门店动销率：剔除一盘货有销售门店数 / 有库存门店数；允许超过 100%，空值不转成 0。
- 低现货率：现货率低于 50%，分为等于 0 和 0—50% 两档。
- 低动销率：近 90 天剔除一盘货门店动销率低于 50%，同样分为等于 0 和 0—50% 两档。
- 提报成功：周五数据已匹配且启用门店数大于 0；集采、地采分别以成功 SKU 数除以该采购类型 SKU 总数。分母为 0 显示 `--`。
- 库存分析页由 `总部库存分析t1数据.xlsx` 与 `sku底表.xlsx` 关联，正式明细落在 `formal-current/inventory_detail.csv`。

完整字段定义以 `config/metric_definitions.json`、`config/analysis_rules.json` 和 `config/monthly_sales_config.json` 为准。

## 集采、地采与负责人规则

- 采购类型原值等于“集采”归集采，等于“地采”归地采，其他值按现行配置默认归地采；调整前必须业务确认。
- SKU 分类来自 `新品动销率.csv` 的一级/二级类目；缺失时只补空值，不覆盖已有类目。
- `品类负责人` 从 `商品部人员分工表.xlsx` 读取；`品类采购负责人` 从 `采购分工表.xlsx` 的“07月采购品类分工”读取，两者独立。
- 中西成药按二级类目匹配负责人，其他品类按一级类目精确匹配；只做全角/半角与空白标准化，不做模糊匹配。
- 同一标准化品类多人冲突、空白负责人或未匹配时保留异常状态，不猜测负责人；异常清单可输出到正式数据目录。

## ERP、白名单与管理员权限

登录逻辑位于 `backend/app/auth.py`。生产环境从浏览器请求 Cookie 中按既定键顺序识别 ERP，不接受查询参数或表单伪造 ERP。白名单、管理员 ERP 和本地开发管理员标识位于 `config/erp_access_whitelist.json`；具体值不得出现在交接文档或日志中。

GET API 需要已登录且在白名单内；导入、正式更新、回滚和其他写操作要求管理员角色。生产部署必须配置固定 `DASHBOARD_SESSION_SECRET`、启用 `DASHBOARD_SESSION_SECURE=true` 并使用 HTTPS。新电脑不迁移 Cookie 或用户 SQLite 运行态，ERP 必须重新登录。

## JoyCode 重新部署

1. 在新电脑完成本地自检和回归测试。
2. 在临时路径生成精简部署包，避免覆盖现有包：`backend\.venv\Scripts\python.exe scripts\build_joycode_package.py --output <临时zip路径>`。
3. 核对根目录 `Dockerfile`、`.dockerignore`、`deploy_assets/` 与精简包目录；Dockerfile 使用 `python:3.11-slim`，暴露 8080，并绑定 `0.0.0.0`。
4. 在 JoyCode 项目环境配置会话环境变量，不写入代码或压缩包。
5. 通过 JoyCode 页面/CLI 重新认证后上传或触发构建，检查 `/api/health`、登录、总览、明细、库存和更新中心。

本次迁移任务只生成开发迁移包，不执行上述部署，也不覆盖现有 JoyCode 精简包。

## 新电脑首次启动

在解压后的项目根目录执行：

```powershell
py -3.12 -m venv backend\.venv
backend\.venv\Scripts\python.exe -m pip install -r backend\requirements.txt
cd frontend
pnpm install --frozen-lockfile
pnpm run build
cd ..
backend\.venv\Scripts\python.exe -m backend.app.simple_server --self-test
.\start-dashboard.bat
```

若系统没有 `py`，使用已安装的 Python 3.12 可执行文件替代。Node.js 与 pnpm 只用于前端开发/构建；正式本地单进程启动不要求 Node。

## 已知问题

- Python 3.12 自检会提示标准库 `cgi` 将在 Python 3.13 移除；当前不影响运行，升级到 3.13 前需替换上传解析代码。
- 旧电脑未安装 Docker CLI，因此 Docker 验收采用前端构建、后端自检、JoyCode 精简包构建和 Dockerfile COPY 完整性检查；新电脑安装 Docker 后建议补跑真实镜像构建。
- `data-output/formal-current/inventory_validation.json` 等正式审计元数据可能保留生成时的旧路径文本，仅用于来源追踪，不参与文件定位；为保证正式数据哈希不变未改写。
- 根目录 `package.json` 的 `xlsx` 是历史 Node 工具依赖，当前正式页面不直接加载；锁文件仍随迁移包保留以便复现。
- 历史 staging、候选版本、快照、回滚版本和测试截图不进入迁移包，新电脑不能直接使用旧电脑的历史回滚记录。

## 最近修改记录

- 2026-08-10：完成跨电脑路径治理、依赖锁定、环境变量示例、项目规则、交接文档和开发迁移打包流程。
- 2026-08-07：完善 ERP Cookie 登录、白名单/管理员权限、品类采购负责人展示与筛选、库存及明细接口。
- 2026-08-03：更新 7—8 月销售配置与月度聚合数据，完善单进程本地运行。
- 2026-07-22 至 2026-07-24：完善库存分析、城市汇总、JSON 安全与现货率/动销率口径。
