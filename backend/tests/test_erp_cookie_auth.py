from __future__ import annotations

import http.client
import os
import sqlite3
import threading
import unittest
from unittest.mock import patch
from pathlib import Path
from urllib.parse import urlparse

from backend.app import auth
from backend.app.simple_server import Handler, ThreadingHTTPServer, auth as server_auth


class ErpCookieAuthTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = Path(__file__).resolve().parents[2] / "data-staging" / "auth"
        cls.original_db = auth.DB_PATH
        cls.original_server_db = server_auth.DB_PATH
        auth.DB_PATH = cls.temp / "users-test.sqlite3"
        server_auth.DB_PATH = auth.DB_PATH
        auth.DB_PATH.unlink(missing_ok=True)
        cls.server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()
        cls.port = cls.server.server_address[1]
        cls.admin_erp = next(iter(sorted(auth.admin_erps())))
        cls.regular_erps = [erp for erp in sorted(auth.whitelist()) if erp not in auth.admin_erps()]
        if len(cls.regular_erps) < 4:
            raise RuntimeError("ERP auth tests require at least four non-admin whitelist entries")

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.thread.join(timeout=5)
        auth.DB_PATH = cls.original_db
        server_auth.DB_PATH = cls.original_server_db
        auth.DB_PATH.unlink(missing_ok=True)

    def request(self, method: str, path: str, cookie: str = ""):
        connection = http.client.HTTPConnection("127.0.0.1", self.port, timeout=20)
        headers = {"Cookie": cookie} if cookie else {}
        connection.request(method, path, headers=headers)
        response = connection.getresponse()
        body = response.read()
        raw_headers = response.getheaders()
        headers = dict(raw_headers)
        headers["Set-Cookie"] = "\n".join(value for key, value in raw_headers if key.lower() == "set-cookie")
        connection.close()
        return response.status, headers, body

    @staticmethod
    def session_from(headers: dict[str, str]) -> str:
        values = headers.get("Set-Cookie", "").splitlines()
        value = next(value for value in values if value.startswith(auth.SESSION_COOKIE_NAME + "="))
        return value.split(";", 1)[0]

    def test_cookie_priority(self):
        self.assertEqual(auth.extract_erp({"PIN": "later", "__ERP": "first"}), "first")

    def test_no_erp_falls_back_to_login(self):
        status, headers, _ = self.request("GET", "/auto-login")
        self.assertEqual(status, 302)
        self.assertEqual(headers["Location"], "/login")

    def test_whitelist_cookie_creates_readonly_user_and_allows_dashboard(self):
        erp = self.regular_erps[0]
        status, headers, _ = self.request("GET", "/auto-login", f"__ERP={erp}")
        self.assertEqual(status, 302)
        session = self.session_from(headers)
        self.assertEqual(self.request("GET", "/", session)[0], 200)
        self.assertEqual(self.request("GET", "/api/summary", session)[0], 200)
        with sqlite3.connect(auth.DB_PATH) as db:
            row = db.execute("SELECT is_active, is_admin FROM users WHERE erp = ?", (erp,)).fetchone()
        self.assertEqual(row, (1, 0))

    def test_non_whitelist_cannot_access_page_or_api(self):
        status, _, body = self.request("GET", "/auto-login", "__ERP=not-allowed")
        self.assertEqual(status, 403)
        self.assertIn("当前账号暂无看板访问权限".encode(), body)
        self.assertEqual(self.request("GET", "/api/export", "__ERP=not-allowed")[0], 403)

    def test_disabled_user_cannot_login(self):
        erp = self.regular_erps[1]
        self.request("GET", "/auto-login", f"__ERP={erp}")
        with sqlite3.connect(auth.DB_PATH) as db:
            db.execute("UPDATE users SET is_active = 0 WHERE erp = ?", (erp,))
            db.commit()
        self.assertEqual(self.request("GET", "/auto-login?force=1", f"__ERP={erp}")[0], 403)

    def test_logout_blocks_automatic_relogin_but_force_retries(self):
        erp = self.regular_erps[2]
        _, headers, _ = self.request("GET", "/auto-login", f"__ERP={erp}")
        session = self.session_from(headers)
        status, logout_headers, _ = self.request("GET", "/logout", session)
        self.assertEqual(status, 302)
        logged_out = next(value for value in logout_headers["Set-Cookie"].splitlines() if value.startswith(auth.LOGGED_OUT_COOKIE_NAME + "=")).split(";", 1)[0]
        self.assertEqual(self.request("GET", "/auto-login", f"__ERP={erp}; {logged_out}")[1]["Location"], "/login")
        self.assertEqual(self.request("GET", "/auto-login?force=1", f"__ERP={erp}; {logged_out}")[0], 302)

    def test_regular_whitelist_user_cannot_access_update_api(self):
        _, headers, _ = self.request("GET", "/auto-login", f"__ERP={self.regular_erps[3]}")
        session = self.session_from(headers)
        self.assertEqual(self.request("GET", "/api/formal-update/status", session)[0], 403)

    def test_configured_admin_is_admin_on_first_auto_creation(self):
        status, headers, _ = self.request("GET", "/auto-login", f"__ERP={self.admin_erp}")
        self.assertEqual(status, 302)
        session = self.session_from(headers)
        with sqlite3.connect(auth.DB_PATH) as db:
            row = db.execute("SELECT is_admin FROM users WHERE erp = ?", (self.admin_erp,)).fetchone()
        self.assertEqual(row, (1,))
        self.assertEqual(self.request("GET", "/api/formal-update/status", session)[0], 200)

    def test_loopback_local_dev_login_creates_configured_admin(self):
        status, headers, _ = self.request("GET", "/local-dev-login")
        self.assertEqual(status, 302)
        session = self.session_from(headers)
        self.assertEqual(self.request("GET", "/api/formal-update/status", session)[0], 200)

    def test_local_dev_login_is_disabled_when_secure_sessions_are_enabled(self):
        with patch.dict(os.environ, {"DASHBOARD_SESSION_SECURE": "true"}):
            self.assertFalse(auth.local_dev_login_enabled("127.0.0.1"))


if __name__ == "__main__":
    unittest.main()
