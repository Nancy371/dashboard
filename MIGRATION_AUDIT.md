# 开发迁移审计报告（2026-08-10）

## 入口、环境与依赖

- 实际本地启动：`start-dashboard.bat` → `backend/.venv/Scripts/python.exe -m backend.app.simple_server --daemon`。
- 前后端单进程入口：`backend/app/simple_server.py`；默认 `127.0.0.1:8000`。
- FastAPI 兼容入口：`backend/app/main.py`；当前批处理不直接使用。
- 前端开发入口：`frontend/index.html`、`frontend/src/`；Vite 5173 → API 8000。
- 旧电脑实测：Python 3.12.13、pip 25.0.1、Node.js 24.14.0、pnpm 11.9.0。
- JoyCode 容器：Python 3.11-slim，端口 8080。
- Python 直接依赖均固定版本，`pip check` 通过。前端 `package.json` 与 `pnpm-lock.yaml` 完整。根目录 `package.json` 已补 `pnpm-lock.yaml`。

## 部署配置

- Dockerfile 的 COPY 路径全部相对构建上下文；后端、前端、配置、正式数据、原始销售/周五数据、部署资产和脚本均有明确 COPY。
- Excel 基础表通过 `deploy_assets/*.b64` 在容器内还原，避免 JoyCode 打包层过滤 xlsx。
- 启动命令：`python -m backend.app.simple_server --host 0.0.0.0 --port 8080`。
- JoyCode 精简包由 `scripts/build_joycode_package.py` 生成；本次不调用默认输出，不覆盖现有包。

## 路径检查结果

- 正式后端、更新中心、日志、临时目录、导出和 Docker COPY 均基于项目根目录相对路径。
- 已处理开发脚本中的旧用户名、桌面和盘符：改为脚本位置推导根目录，或使用 `DASHBOARD_LEGACY_RESULT_DIR`。
- UI 自动化脚本不再写死 Chrome 安装路径，改用可选 `DASHBOARD_CHROME_EXECUTABLE`。
- 端口 8000、5173、8080 分别是本地单进程、Vite 开发和 JoyCode 平台约定；本地后端端口可由 `DASHBOARD_PORT` 覆盖。
- 历史诊断输出和正式审计元数据中的旧路径是不可执行的历史记录，迁移包排除历史诊断输出；正式审计元数据为保持数据哈希不变而保留。

## 敏感配置检查结果

- 未发现明文密码、Token、API Key、私钥或 Bearer 凭据的硬编码特征。
- 会话密钥只从 `DASHBOARD_SESSION_SECRET` 读取；未配置时本地进程使用临时随机值。
- ERP Cookie 只从请求头读取，不落入文档或迁移清单。
- 访问控制配置位置为 `config/erp_access_whitelist.json`，仅记录文件位置和键名，不披露值。
- 新电脑恢复项见 `NEW_COMPUTER_CONFIGURATION.md`；运行态 `data-staging/auth/users.sqlite3` 不迁移。

## 当前运行数据源

当前正式运行使用 `新品基础数据/` 三个工作簿、`启用、库存、动销数据/` 三个文件、`销售数据/` 1—8 月八个 CSV、`data-output/formal-current/`、当前活动 formal version、月度聚合/审计文件及 `monthly_sales_cleaned.csv`。根目录 `全品库存分析数据.xlsx` 未被当前服务代码引用，判定为旧数据副本，不进入迁移包。

最终验收结果和迁移包校验信息写入压缩包内 `MIGRATION_CONTENTS.txt`、`MIGRATION_SHA256SUMS.txt`、`MIGRATION_EXCLUSIONS.txt`，并在完成反馈中汇总。

## 最终验收结果

- 后端完整测试：58 项通过；仅有 Python 3.13 `cgi` 弃用提示和测试工作簿默认样式提示。
- 单进程自检：20 项全部通过，覆盖首页、库存页、更新中心、静态资源和核心 JSON API。
- 浏览器 UI：销售明细、库存分析、SKU 明细、SKU 销售明细、品类采购负责人展示/筛选、更新中心全部通过，无页面脚本错误和 HTTP 错误。
- 前端：smoke test 通过，TypeScript + Vite 生产构建通过。
- 数据保护：修改前后 11 个正式数据/权威输入 SHA-256 全部一致；销售、毛利、库存、现货率和动销率底层数据未变化。
- 等价部署构建：临时 JoyCode 精简包生成成功，249 个条目可完整读取；Docker COPY 源全部存在。
- 部署资产：发现并修复 `sku_base.xlsx.b64`/`sku_table.xlsx.b64` 与当前 `sku底表.xlsx` 不一致的问题；四个 Base64 工作簿现均与权威源 SHA-256 一致，构建脚本也会在每次打包时重新生成，避免再次漂移。
- 旧电脑绝对路径：可执行源代码中已清零。两个 `inventory_validation.json` 仍含历史来源路径元数据，不参与路径解析，为保持正式数据哈希不变而保留。
- Docker CLI：旧电脑未安装，因此未运行真实 `docker build`；已完成用户要求允许的等价构建验收。
