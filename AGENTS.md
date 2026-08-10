# 新品复盘看板项目规则

## 项目边界

- 项目根目录必须通过当前文件、脚本或模块位置动态推导；禁止写死用户名、盘符、桌面路径或旧电脑绝对路径。
- 正式本地入口是 `backend.app.simple_server`，根目录 `start-dashboard.bat` 启动单 Python 进程并同时提供前端静态文件与 API。
- JoyCode 入口由根目录 `Dockerfile` 定义：`python -m backend.app.simple_server --host 0.0.0.0 --port 8080`。
- 前端源代码位于 `frontend/`，后端位于 `backend/`，数据更新中心由 `frontend/update-center.html`、`frontend/src/update-center.*`、`backend/app/services/import_service.py`、`backend/app/services/update_service.py` 和 `backend/app/simple_server.py` 共同实现。

## 修改保护范围

- 未经明确授权不得删除、覆盖或重算 `data-output/formal-current/`、`data-output/formal-current-pointer.json` 及当前正式数据源。
- 未经明确授权不得运行正式更新、回滚或自动部署；验证优先使用只读 API、自检和临时输出目录。
- 以下为权威输入：`新品基础数据/sku底表.xlsx`、`新品基础数据/采购分工表.xlsx`、`新品基础数据/商品部人员分工表.xlsx`、`启用、库存、动销数据/`、`销售数据/`。
- `品类负责人` 与 `品类采购负责人` 是两个独立字段，不得互相覆盖。后者以 `采购分工表.xlsx` 的“07月采购品类分工”为准。
- 正式 11 城、集采/地采、销售、毛利、库存、现货率和动销率口径不得在没有业务确认与回归对比的情况下修改。
- `config/erp_access_whitelist.json` 含访问控制标识，不得在日志、报告或对话中展开具体名单。
- 密码、Cookie、Token、会话密钥不得写入代码、文档、测试输出或压缩包；必须使用环境变量或在新电脑重新登录。

## 路径与输出规则

- 项目内路径优先使用 `Path(__file__).resolve()` 推导的根目录加相对路径。
- 运行输出仅写入项目内 `logs/`、`data-staging/`、`snapshots/`、`data-output/` 等受控目录，或写入显式环境变量指定的位置。
- 历史拆表工具的外部结果目录只可通过 `DASHBOARD_LEGACY_RESULT_DIR` 指定；浏览器测试的 Chrome 路径只可通过 `DASHBOARD_CHROME_EXECUTABLE` 指定。
- 临时文件必须可安全再生成，不得进入正式数据目录；清理前必须确认目标位于项目目录内。

## 必做验证

涉及后端、路径、配置或数据读取的修改至少执行：

1. `backend\.venv\Scripts\python.exe -m pytest backend\tests -q -p no:cacheprovider`
2. `backend\.venv\Scripts\python.exe -m backend.app.simple_server --self-test`
3. 核心 API：health、summary、regions、products、sku-detail、sku-sales-detail、inventory-detail、sales-trend、formal-update/status。
4. 修改前后对比正式指标和 `formal-current` 关键文件 SHA-256；非数据需求必须保持一致。
5. 前端修改执行 `pnpm test` 与 `pnpm run build`（工作目录 `frontend/`）。
6. 部署相关修改使用临时输出运行 `scripts/build_joycode_package.py`，不得覆盖现有 `.joycode/dashboard.zip`，并校验 Dockerfile 所有 COPY 源存在。

## 交付与迁移包

- 开发迁移包排除 `node_modules`、虚拟环境、缓存、日志、临时文件、测试截图、历史压缩包、candidate/backup/old、旧构建产物、历史 staging/version/snapshot。
- 当前运行必需的大型数据源必须保留；迁移包必须附文件目录、排除说明和 SHA-256 清单。
- 生成迁移包后停止，不自动部署，不删除旧项目或现有 JoyCode 精简包。
