---
name: jd-erp-cookie-auto-login
nameCn: JD ERP Cookie 自动登录
description: Implement JD intranet ERP auto-login for internal web apps by extracting ERP/pin from JD cookies, creating or resolving a local user, writing Flask session state, and falling back to password login when cookies are unavailable.
descriptionChinese: 为京东内网 Web 应用实现 ERP Cookie 免密自动登录：从浏览器 Cookie 中提取 ERP/pin，自动创建或匹配本地用户，写入 Flask session，并在 Cookie 不可用时降级到密码登录。
icon: 🔐
category:
  - 认证鉴权
  - 后端开发
allowed-tools:
  - bash-component
---

# JD ERP Cookie 自动登录

用于在 JD 内网 Web 应用中实现“用户打开页面后自动识别 ERP 并登录”。典型场景是服务部署在 `*.jd.com` 或其他能接收 JD 登录 Cookie 的域名下，浏览器已登录 JD 内网，后端从 Cookie 中提取 ERP/pin 并建立本应用 session。

## 适用场景

- 内部 Flask Web 工具需要根据访问者 ERP 自动登录。
- 应用已有本地用户表，需要把 JD Cookie 身份映射成本地用户。
- 用户主动退出后不能被 Cookie 立刻重新登录。
- 非 JD 域名或本地开发环境下，需要降级到 ERP + 密码登录。

不适用：

- 京Me H5 JS SDK 授权码登录。那类场景使用 `jdme-auto-login` skill。
- 需要调用统一 SSO 服务端 API 换取身份的场景。本 skill 只覆盖“浏览器 Cookie 已携带 ERP/pin”的轻量方案。

## 核心流程

```text
用户访问首页
  ↓
后端跳转 /auto-login
  ↓
检查 AUTO_LOGIN_ENABLED
  ↓
若存在 logged_out=1 且未 force=1，则跳过自动登录
  ↓
从 Cookie 读取 __ERP / erp_erp / sgm_erp / pin / PIN
  ↓
按 ERP 查找本地用户；不存在则自动创建普通用户
  ↓
用户启用则写入 session["user_id"] / session["user_erp"]
  ↓
管理员用户额外写入 session["admin_erp"] / session["admin_user_id"]
  ↓
跳转业务页；失败则跳转密码登录页
```

## 必须实现的行为

1. Cookie 字段按优先级读取：

   ```text
   __ERP, erp_erp, sgm_erp, pin, PIN
   ```

2. 自动登录只接受非空 ERP/pin。
3. ERP 对应本地用户不存在时，可自动创建普通用户。
4. 已存在但被禁用的用户必须拒绝登录。
5. 登录成功后刷新 `last_login_at`。
6. 用户主动退出后设置 `logged_out=1`，避免立即被 Cookie 自动登录回来。
7. 提供 `force=1` 入口，让用户主动点击“ERP 自动登录”时忽略 `logged_out`。
8. 自动登录失败时必须降级到密码登录页，不能阻断使用。
9. 诊断 Cookie 时只展示字段名和脱敏预览，不返回完整 Cookie 值。

## 推荐配置

```env
# 默认开启。非 JD 域名、本地调试或安全审查期可关闭。
AUTO_LOGIN_ENABLED=true
```

应用配置对象应提供：

```python
auto_login_enabled: bool = True
```

环境变量解析示例：

```python
auto_login_enabled = os.getenv("AUTO_LOGIN_ENABLED", "true").lower() in ("1", "true", "yes", "on")
```

## Flask 实现参考

实现 Flask 项目时，读取：

- [references/flask-cookie-pattern.md](references/flask-cookie-pattern.md)

该参考包含可直接迁移的函数结构：

- `_extract_pin_from_cookie`
- `login_by_pin`
- `get_or_create_user_by_erp`
- `/auto-login`
- `/debug-cookie`
- logout 的 `logged_out` 标记

## 安全要求

- 不要信任用户提交的任意 `erp` 参数作为自动登录身份；自动登录身份只能来自服务端读取到的 Cookie。
- `/debug-cookie` 只能用于联调；生产稳定后应删除或加管理员限制。
- 不要在日志、响应或页面中输出完整 Cookie、token、密码、BDP cipherText。
- 自动创建用户时默认 `is_admin=False`。
- 若自动登录到管理员用户，只能因为数据库中该 ERP 已被管理员授权为 `is_admin=True`。
- session 鉴权装饰器每次请求都要查库确认用户仍存在且启用。

## 验证清单

- 无 JD Cookie：访问 `/auto-login` 应降级到 `/login`。
- 有 `__ERP=<erp>` Cookie：访问 `/auto-login` 应创建或匹配用户并进入业务页。
- 用户被禁用：即使 Cookie 存在，也应拒绝登录。
- 用户点击退出：设置 `logged_out=1`，刷新页面不能立刻自动登录。
- 用户点击“ERP 自动登录”：访问 `/auto-login?force=1`，应忽略 `logged_out`。
- JSON/fetch 请求：失败返回 `{ok:false}`，成功返回 `{ok:true, erp, is_admin}`。
- `/debug-cookie` 只返回 Cookie 名称和脱敏预览。

