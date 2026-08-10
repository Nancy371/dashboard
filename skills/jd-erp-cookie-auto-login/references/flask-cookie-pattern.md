# Flask JD ERP Cookie 自动登录实现参考

本参考是从 Flask 项目中提取的可复用模式。字段名、模型名和路由前缀可按项目调整。

## 1. User 模型要求

本地用户表至少需要：

```python
class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    erp = db.Column(db.String(128), unique=True, nullable=False, index=True)
    display_name = db.Column(db.String(255))
    password_hash = db.Column(db.String(255), nullable=False)
    token_hash = db.Column(db.String(255))
    is_active = db.Column(db.Boolean, nullable=False, default=True)
    is_admin = db.Column(db.Boolean, nullable=False, default=False)
    last_login_at = db.Column(db.DateTime)
```

自动创建用户时：

- `erp` 使用 Cookie 中提取到的值。
- `is_active=True`
- `is_admin=False`
- `password_hash` 写随机不可预测密码的 hash。
- 如项目需要 API token，可自动生成 token hash，但不要向页面回显明文 token。

## 2. Cookie 身份提取

```python
def extract_erp_from_cookie(cookies) -> str:
    """从请求 Cookie 中提取 ERP/pin，按优先级兼容多个 JD Cookie 字段。"""
    for key in ("__ERP", "erp_erp", "sgm_erp", "pin", "PIN"):
        value = (cookies.get(key) or "").strip()
        if value:
            return value
    return ""
```

## 3. 查找或自动创建用户

```python
from secrets import token_urlsafe

def get_or_create_user_by_erp(erp: str) -> User | None:
    erp = (erp or "").strip()
    if not erp:
        return None

    user = User.query.filter_by(erp=erp).first()
    if user is not None:
        return user if user.is_active else None

    user = User(
        erp=erp,
        display_name=erp,
        password_hash=hash_password(token_urlsafe(32)),
        token_hash=hash_token(generate_token()),
        is_active=True,
        is_admin=False,
    )
    db.session.add(user)
    db.session.commit()
    return user
```

如果项目不需要自动建号，把不存在用户的逻辑改成 `return None`。

## 4. 写入 session

```python
def login_user_session(user: User) -> None:
    session.clear()
    session["user_id"] = user.id
    session["user_erp"] = user.erp
    if user.is_admin:
        session["admin_erp"] = user.erp
        session["admin_user_id"] = user.id
    user.last_login_at = now()
    db.session.commit()
```

管理员权限不能仅依赖 session，应由 `admin_required` 每次查库确认：

```python
def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        admin_user_id = session.get("admin_user_id")
        user = db.session.get(User, admin_user_id) if admin_user_id else None
        if user is None or not user.is_active or not user.is_admin:
            session.clear()
            return redirect(url_for("admin.login"))
        return view(*args, **kwargs)
    return wrapped
```

## 5. 自动登录路由

```python
@user_bp.get("/auto-login")
def auto_login():
    cfg = current_app.config.get("APP_CONFIG")
    enabled = bool(cfg and getattr(cfg, "auto_login_enabled", True))
    if not enabled:
        return auto_login_fallback("auto login disabled")

    force = request.args.get("force") == "1"
    if not force and request.cookies.get("logged_out") == "1":
        return auto_login_fallback("user logged out")

    erp = extract_erp_from_cookie(request.cookies)
    user = get_or_create_user_by_erp(erp) if erp else None
    if user is None:
        return auto_login_fallback("no valid erp in cookie")

    login_user_session(user)

    if wants_json():
        return jsonify({"ok": True, "erp": user.erp, "is_admin": bool(user.is_admin)})

    next_url = request.args.get("next") or ""
    if next_url.startswith("/") and not next_url.startswith("//"):
        return redirect(next_url)
    return redirect(url_for("user.query_page"))
```

辅助函数：

```python
def wants_json() -> bool:
    accept = request.headers.get("Accept", "") or ""
    return "application/json" in accept or request.is_json

def auto_login_fallback(msg: str = ""):
    if wants_json():
        return jsonify({"ok": False, "msg": msg})
    return redirect(url_for("user.login"))
```

## 6. 退出登录

```python
@user_bp.get("/logout")
def logout():
    session.clear()
    response = redirect(url_for("user.login"))
    response.set_cookie("logged_out", "1", max_age=86400, httponly=True, samesite="Lax")
    return response
```

密码登录成功后清除 `logged_out`：

```python
response = redirect(url_for("user.query_page"))
response.set_cookie("logged_out", "", max_age=0, httponly=True, samesite="Lax")
return response
```

## 7. 登录页前端自动尝试

登录页可以自动请求 `/auto-login`：

```html
<script>
(async function(){
  if (document.cookie.indexOf("logged_out=1") >= 0) return;
  try {
    const resp = await fetch("/auto-login", {
      headers: {"Accept": "application/json"},
      credentials: "same-origin"
    });
    const data = await resp.json();
    if (data.ok) {
      location.href = "/query";
    }
  } catch (_) {
    // Cookie 不存在或非 JD 域名，静默降级到密码登录。
  }
})();
</script>
```

提供一个按钮允许用户主动忽略 `logged_out`：

```html
<button type="button" onclick="location.href='/auto-login?force=1'">使用 ERP 自动登录</button>
```

## 8. Cookie 诊断端点

只在联调期使用，生产稳定后删除或加管理员限制：

```python
@user_bp.get("/debug-cookie")
def debug_cookie():
    cookies = dict(request.cookies)
    erp = extract_erp_from_cookie(request.cookies)
    candidates = ["__ERP", "erp_erp", "sgm_erp", "userName", "passport_pin", "pin", "PIN", "userId"]
    candidate_values = {}
    for key in candidates:
        value = cookies.get(key, "")
        if value:
            candidate_values[key] = value[:8] + "***" if len(value) > 8 else value
    return jsonify({
        "host": request.host,
        "erp_extracted": erp,
        "cookie_count": len(cookies),
        "cookie_names": sorted(cookies.keys()),
        "candidate_identity_cookies": candidate_values,
    })
```

不要返回完整 Cookie 值。

## 9. 常见问题

### 本地 localhost 无法自动登录

正常。JD Cookie 的 Domain 通常不会覆盖 localhost。本地使用密码登录，或在内网域名下测试。

### 退出后刷新又自动登录

检查退出逻辑是否设置了 `logged_out=1`，自动登录路由是否尊重该标记。

### 自动登录后无法访问管理员后台

检查数据库中该 ERP 的 `is_admin=True`，不要从 Cookie 直接授予管理员权限。

### Cookie 有值但未识别

访问 `/debug-cookie` 查看实际字段名。如果组织环境使用其他字段，把字段名加入 `extract_erp_from_cookie` 的候选列表。

