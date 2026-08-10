"""ERP-cookie authentication and authorization for the compatible dashboard server.

The browser's JD identity is read only from the incoming Cookie header.  This
module deliberately has no API that accepts an ERP from query strings, forms,
or request bodies.
"""
from __future__ import annotations

import base64
import hashlib
import hmac
import ipaddress
import json
import os
import secrets
import sqlite3
import threading
from datetime import datetime, timezone
from http.cookies import CookieError, SimpleCookie
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[2]
CONFIG_PATH = ROOT / "config" / "erp_access_whitelist.json"
DB_PATH = ROOT / "data-staging" / "auth" / "users.sqlite3"
ERP_COOKIE_KEYS = ("__ERP", "erp_erp", "sgm_erp", "pin", "PIN")
SESSION_COOKIE_NAME = "dashboard_session"
LOGGED_OUT_COOKIE_NAME = "dashboard_logged_out"
_DB_LOCK = threading.Lock()
_PROCESS_SECRET = secrets.token_urlsafe(48)


def _config() -> dict[str, Any]:
    with CONFIG_PATH.open(encoding="utf-8") as source:
        value = json.load(source)
    if not isinstance(value, dict):
        raise RuntimeError("ERP access configuration must be an object")
    return value


def auto_login_enabled() -> bool:
    default = bool(_config().get("auto_login_enabled", True))
    raw = os.getenv("AUTO_LOGIN_ENABLED")
    return default if raw is None else raw.lower() in {"1", "true", "yes", "on"}


def _session_secure() -> bool:
    return os.getenv("DASHBOARD_SESSION_SECURE", "").lower() in {"1", "true", "yes", "on"}


def local_dev_login_enabled(client_ip: str) -> bool:
    """Allow the local helper only from loopback and never by Docker default."""
    try:
        loopback = ipaddress.ip_address(client_ip).is_loopback
    except ValueError:
        loopback = False
    override = os.getenv("DASHBOARD_LOCAL_DEV_LOGIN")
    enabled = not _session_secure() if override is None else override.lower() in {"1", "true", "yes", "on"}
    return loopback and enabled


def whitelist() -> set[str]:
    configured = _config().get("allowed_erps", [])
    extra = os.getenv("DASHBOARD_EXTRA_ERP_WHITELIST", "").split(",")
    return {str(value).strip().lower() for value in [*configured, *extra] if str(value).strip()}


def admin_erps() -> set[str]:
    """Administrators are an explicit backend role, never a Cookie claim."""
    configured = _config().get("admin_erps", [])
    return {str(value).strip().lower() for value in configured if str(value).strip()}


def local_dev_admin_erp() -> str:
    """Resolve the configured local administrator without accepting user input."""
    value = str(_config().get("local_dev_admin_erp", "")).strip().lower()
    return value if value in admin_erps() else ""


def parse_cookies(header: str | None) -> dict[str, str]:
    jar = SimpleCookie()
    try:
        jar.load(header or "")
    except (CookieError, ValueError):
        return {}
    return {key: morsel.value for key, morsel in jar.items()}


def extract_erp(cookies: dict[str, str]) -> str:
    """Return the first non-empty JD ERP cookie, honoring the required order."""
    for key in ERP_COOKIE_KEYS:
        value = (cookies.get(key) or "").strip()
        if value:
            return value.lower()
    return ""


def _connect() -> sqlite3.Connection:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(DB_PATH, timeout=10)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA journal_mode=WAL")
    connection.execute(
        """CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            erp TEXT NOT NULL UNIQUE,
            display_name TEXT NOT NULL,
            is_active INTEGER NOT NULL DEFAULT 1,
            is_admin INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL,
            last_login_at TEXT
        )"""
    )
    return connection


def _as_user(row: sqlite3.Row | None) -> dict[str, Any] | None:
    if row is None:
        return None
    return {"id": int(row["id"]), "erp": row["erp"], "is_active": bool(row["is_active"]), "is_admin": bool(row["is_admin"])}


def get_user_by_erp(erp: str) -> dict[str, Any] | None:
    with _DB_LOCK, _connect() as connection:
        return _as_user(connection.execute("SELECT * FROM users WHERE erp = ?", (erp,)).fetchone())


def get_user_by_id(user_id: int) -> dict[str, Any] | None:
    with _DB_LOCK, _connect() as connection:
        row = connection.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        if row is not None:
            desired_admin = int(row["erp"] in admin_erps())
            if int(row["is_admin"]) != desired_admin:
                connection.execute("UPDATE users SET is_admin = ? WHERE id = ?", (desired_admin, row["id"]))
                connection.commit()
                row = connection.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        return _as_user(row)


def get_or_create_whitelisted_user(erp: str) -> dict[str, Any] | None:
    """Resolve an enabled user; only whitelist entries may cause user creation."""
    if not erp or erp not in whitelist():
        return None
    with _DB_LOCK, _connect() as connection:
        row = connection.execute("SELECT * FROM users WHERE erp = ?", (erp,)).fetchone()
        if row is None:
            now = datetime.now(timezone.utc).isoformat(timespec="seconds")
            connection.execute(
                "INSERT INTO users (erp, display_name, is_active, is_admin, created_at, last_login_at) VALUES (?, ?, 1, ?, ?, ?)",
                (erp, erp, int(erp in admin_erps()), now, now),
            )
            connection.commit()
            row = connection.execute("SELECT * FROM users WHERE erp = ?", (erp,)).fetchone()
        elif row["is_active"]:
            connection.execute(
                "UPDATE users SET last_login_at = ?, is_admin = ? WHERE id = ?",
                (datetime.now(timezone.utc).isoformat(timespec="seconds"), int(erp in admin_erps()), row["id"]),
            )
            connection.commit()
            row = connection.execute("SELECT * FROM users WHERE id = ?", (row["id"],)).fetchone()
    return _as_user(row)


def _secret() -> bytes:
    return os.getenv("DASHBOARD_SESSION_SECRET", _PROCESS_SECRET).encode("utf-8")


def create_session_value(user: dict[str, Any]) -> str:
    payload = json.dumps({"uid": user["id"], "iat": int(datetime.now(timezone.utc).timestamp())}, separators=(",", ":")).encode("utf-8")
    encoded = base64.urlsafe_b64encode(payload).rstrip(b"=")
    signature = hmac.new(_secret(), encoded, hashlib.sha256).digest()
    return f"{encoded.decode()}.{base64.urlsafe_b64encode(signature).rstrip(b'=').decode()}"


def current_user(cookies: dict[str, str]) -> dict[str, Any] | None:
    raw = cookies.get(SESSION_COOKIE_NAME, "")
    try:
        encoded, supplied_signature = raw.split(".", 1)
        expected = hmac.new(_secret(), encoded.encode("ascii"), hashlib.sha256).digest()
        actual = base64.urlsafe_b64decode(supplied_signature + "=" * (-len(supplied_signature) % 4))
        if not hmac.compare_digest(expected, actual):
            return None
        payload = json.loads(base64.urlsafe_b64decode(encoded + "=" * (-len(encoded) % 4)))
        user = get_user_by_id(int(payload["uid"]))
    except (ValueError, TypeError, KeyError, json.JSONDecodeError, UnicodeEncodeError):
        return None
    if not user or not user["is_active"] or user["erp"] not in whitelist():
        return None
    return user


def session_cookie_header(value: str, *, max_age: int | None = 28800) -> str:
    secure = _session_secure()
    same_site = os.getenv("DASHBOARD_SESSION_SAMESITE", "Lax")
    pieces = [f"{SESSION_COOKIE_NAME}={value}", "Path=/", "HttpOnly", f"SameSite={same_site}"]
    if max_age is not None:
        pieces.append(f"Max-Age={max_age}")
    if secure:
        pieces.append("Secure")
    return "; ".join(pieces)


def logged_out_cookie_header() -> str:
    secure = _session_secure()
    pieces = [f"{LOGGED_OUT_COOKIE_NAME}=1", "Path=/", "HttpOnly", "SameSite=Lax", "Max-Age=86400"]
    if secure:
        pieces.append("Secure")
    return "; ".join(pieces)


def clear_cookie_header(name: str) -> str:
    return f"{name}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0"
