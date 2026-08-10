# 新电脑待恢复配置清单

本文只记录变量名称、用途和配置位置，不记录真实账号、密码、Cookie、Token 或 ERP 名单。

| 名称 | 用途 | 配置位置/方式 | 是否必需 |
|---|---|---|---|
| `DASHBOARD_SESSION_SECRET` | 签名登录会话；部署后应固定且足够随机 | JoyCode 环境变量/本机进程环境 | JoyCode 必需，本地可选 |
| `DASHBOARD_SESSION_SECURE` | HTTPS 环境下给会话 Cookie 增加 Secure | JoyCode 设为 `true`；本地默认 `false` | JoyCode 必需 |
| `DASHBOARD_SESSION_SAMESITE` | 会话 Cookie SameSite 策略 | 环境变量，默认 `Lax` | 可选 |
| `AUTO_LOGIN_ENABLED` | 开关 ERP Cookie 自动登录 | 环境变量或 `config/erp_access_whitelist.json` 默认项 | 可选 |
| `DASHBOARD_LOCAL_DEV_LOGIN` | 仅回环地址启用本地开发管理员登录 | 本机进程环境；生产建议关闭 | 本地可选 |
| `DASHBOARD_EXTRA_ERP_WHITELIST` | 临时追加 ERP 白名单，逗号分隔 | JoyCode/本机环境变量 | 可选 |
| `DASHBOARD_HOST` | 本地服务绑定地址 | 本机进程环境，默认 `127.0.0.1` | 可选 |
| `DASHBOARD_PORT` | 本地服务端口 | 本机进程环境，默认 `8000` | 可选 |
| `DASHBOARD_PYTHON` | 开发控制脚本的 Python 可执行文件覆盖项 | 本机进程环境 | 可选 |
| `DASHBOARD_NODE` | 开发控制脚本的 Node 可执行文件覆盖项 | 本机进程环境 | 可选 |
| `DASHBOARD_CHROME_EXECUTABLE` | UI 自动化测试使用的 Chrome/Chromium 路径 | 本机进程环境 | 仅 UI 测试可选 |
| `DASHBOARD_LEGACY_RESULT_DIR` | 历史拆表脚本的外部结果目录 | 本机进程环境 | 仅历史工具可选 |

ERP 白名单与管理员角色保存在 `config/erp_access_whitelist.json`。迁移后应由有权限人员复核该文件，但不要将内容复制到工单、聊天或日志中。`data-staging/auth/users.sqlite3` 是机器运行态文件，不进入迁移包，新电脑会自动重建。

新电脑的浏览器 ERP Cookie 和 JoyCode 登录态通常不能随项目迁移：ERP 需重新登录；JoyCode CLI/网页也需按新电脑的企业账号重新认证。不得复制旧电脑 Cookie 文件。
