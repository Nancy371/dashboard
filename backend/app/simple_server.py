from __future__ import annotations

import argparse
import cgi
import gzip
import json
import mimetypes
import os
import signal
import socket
import subprocess
import sys
import threading
import time
import urllib.error
import urllib.request
import webbrowser
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, unquote, urlparse

try:
    from app.services.data_service import dashboard_data
    from app.services import import_service
    from app.services import update_service
    from app.services import inventory_service
    from app.services.json_safety import sanitize_for_json
except ModuleNotFoundError:
    from backend.app.services.data_service import dashboard_data
    from backend.app.services import import_service
    from backend.app.services import update_service
    from backend.app.services import inventory_service
    from backend.app.services.json_safety import sanitize_for_json

try:
    from app import auth
except ModuleNotFoundError:
    from backend.app import auth


ROOT = Path(__file__).resolve().parents[2]
FRONTEND = ROOT / "frontend"
LOGS = ROOT / "logs"
PID_FILE = LOGS / "dashboard.pid"
LOG_FILE = LOGS / "dashboard.log"
ERR_FILE = LOGS / "dashboard.err"
HOST = os.environ.get("DASHBOARD_HOST", "127.0.0.1")
PORT = int(os.environ.get("DASHBOARD_PORT", "8000"))


def _json(handler: BaseHTTPRequestHandler, payload, status=200):
    # One strict response boundary for every API.  Never emit bare NaN/Infinity:
    # browsers reject them although Python's json module accepts them by default.
    data = json.dumps(sanitize_for_json(payload), ensure_ascii=False, allow_nan=False).encode("utf-8")
    accepts_gzip = "gzip" in handler.headers.get("Accept-Encoding", "").lower()
    if accepts_gzip and len(data) >= 1024:
        data = gzip.compress(data, compresslevel=5)
    handler.send_response(status)
    handler.send_header("Content-Type", "application/json; charset=utf-8")
    handler.send_header("Vary", "Accept-Encoding")
    if accepts_gzip and len(data) >= 20 and data[:2] == b"\x1f\x8b":
        handler.send_header("Content-Encoding", "gzip")
    handler.send_header("Content-Length", str(len(data)))
    handler.end_headers()
    handler.wfile.write(data)


def _xlsx(handler: BaseHTTPRequestHandler, content: bytes, filename: str):
    handler.send_response(200)
    handler.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    handler.send_header("Content-Disposition", f"attachment; filename={filename}")
    handler.send_header("Content-Length", str(len(content)))
    handler.end_headers()
    handler.wfile.write(content)


def _candidate_error(handler: BaseHTTPRequestHandler, candidate_id: str, message: str, status=404):
    try:
        candidates = dashboard_data.candidates()
    except Exception:
        candidates = []
    return _json(handler, {
        "error": message,
        "candidate_id": candidate_id,
        "available_candidates": [
            {
                "candidate_id": item.get("candidate_id"),
                "status": item.get("status"),
                "release_readiness": item.get("release_readiness"),
                "test_status": item.get("test_status"),
                "superseded_by": item.get("superseded_by"),
            }
            for item in candidates
        ],
    }, status=status)


def _filters(query: dict[str, list[str]]):
    out = {}
    for key, value in query.items():
        if value and value[0] != "":
            out[key] = value[0]
    for key in ["page", "page_size"]:
        if key in out:
            out[key] = int(out[key])
    return out


def _send_file(handler: BaseHTTPRequestHandler, path: Path):
    stat = path.stat()
    etag = f'W/"{stat.st_mtime_ns:x}-{stat.st_size:x}"'
    if handler.headers.get("If-None-Match") == etag:
        handler.send_response(304)
        handler.send_header("ETag", etag)
        handler.send_header("Cache-Control", "public, max-age=31536000, immutable" if "assets" in path.parts else "no-cache")
        handler.end_headers()
        return
    content = path.read_bytes()
    content_type, _ = mimetypes.guess_type(path.name)
    if not content_type:
        content_type = "application/octet-stream"
    if content_type.startswith("text/") or content_type in {"application/javascript", "application/json"}:
        content_type += "; charset=utf-8"
    handler.send_response(200)
    handler.send_header("Content-Type", content_type)
    handler.send_header("Content-Length", str(len(content)))
    handler.send_header("ETag", etag)
    handler.send_header("Cache-Control", "public, max-age=31536000, immutable" if "assets" in path.parts else "no-cache")
    handler.end_headers()
    handler.wfile.write(content)


def _static_path(request_path: str) -> tuple[Path | None, bool]:
    if request_path in {"", "/"}:
        return FRONTEND / "index.html", False

    rel = unquote(request_path.lstrip("/")).replace("/", os.sep)
    candidate = (FRONTEND / rel).resolve()
    frontend_root = FRONTEND.resolve()
    if frontend_root == candidate or frontend_root in candidate.parents:
        if candidate.is_file():
            return candidate, False
        if "." not in Path(rel).name:
            return FRONTEND / "index.html", True
    return None, False


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        return

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def _redirect(self, location: str, cookies: list[str] | None = None):
        self.send_response(302)
        self.send_header("Location", location)
        for value in cookies or []:
            self.send_header("Set-Cookie", value)
        self.end_headers()

    def _html(self, body: str, status: int = 200):
        encoded = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(encoded)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(encoded)

    def _login_page(self, message: str = "未获取到ERP，请先登录京东ERP后重试"):
        local_link = ""
        if auth.local_dev_login_enabled(self.client_address[0]):
            local_link = "<p><a href='/local-dev-login'>本机开发管理员登录</a></p>"
        return self._html(
            "<!doctype html><html lang='zh-CN'><meta charset='utf-8'><title>看板登录</title>"
            "<main style='max-width:560px;margin:10vh auto;font-family:Arial,sans-serif'>"
            f"<h1>新品复盘看板</h1><p>{message}</p>"
            "<p><a href='/auto-login?force=1'>使用 ERP 自动登录</a></p>" + local_link + "</main></html>"
        )

    def _forbidden(self, api: bool = False):
        if api:
            return _json(self, {"error": "当前账号暂无看板访问权限，请联系管理员"}, 403)
        return self._html("<!doctype html><meta charset='utf-8'><title>403</title><p>当前账号暂无看板访问权限，请联系管理员</p>", 403)

    def _current_user(self):
        return auth.current_user(auth.parse_cookies(self.headers.get("Cookie")))

    def _require_api_user(self, *, admin: bool = False):
        user = self._current_user()
        if not user:
            erp = auth.extract_erp(auth.parse_cookies(self.headers.get("Cookie")))
            if erp and erp not in auth.whitelist():
                self._forbidden(api=True)
                return None
            _json(self, {"error": "authentication required"}, 401)
            return None
        if admin and not user["is_admin"]:
            self._forbidden(api=True)
            return None
        return user

    def _handle_auto_login(self, query: dict[str, list[str]]):
        force = query.get("force", [""])[0] == "1"
        cookies = auth.parse_cookies(self.headers.get("Cookie"))
        next_url = query.get("next", ["/"])[0]
        next_url = next_url if next_url.startswith("/") and not next_url.startswith("//") else "/"
        if not auth.auto_login_enabled() or (not force and cookies.get(auth.LOGGED_OUT_COOKIE_NAME) == "1"):
            return self._redirect("/login")
        erp = auth.extract_erp(cookies)
        if not erp:
            return self._redirect("/login")
        if erp not in auth.whitelist():
            return self._forbidden()
        user = auth.get_or_create_whitelisted_user(erp)
        if user is None or not user["is_active"]:
            return self._forbidden()
        # A configured administrator remains an explicit server-side decision;
        # automatic creation always leaves is_admin=0.
        return self._redirect(next_url, [
            auth.session_cookie_header(auth.create_session_value(user)),
            auth.clear_cookie_header(auth.LOGGED_OUT_COOKIE_NAME),
        ])

    def _handle_local_dev_login(self):
        if not auth.local_dev_login_enabled(self.client_address[0]):
            self.send_error(404, "file not found")
            return
        erp = auth.local_dev_admin_erp()
        user = auth.get_or_create_whitelisted_user(erp) if erp else None
        if user is None or not user["is_active"] or not user["is_admin"]:
            return self._forbidden()
        return self._redirect("/", [
            auth.session_cookie_header(auth.create_session_value(user)),
            auth.clear_cookie_header(auth.LOGGED_OUT_COOKIE_NAME),
        ])

    @staticmethod
    def _is_dashboard_page(path: str) -> bool:
        return path == "/" or path.endswith(".html") or ("." not in Path(path).name)

    def do_GET(self):
        request_started = time.perf_counter()
        parsed = urlparse(self.path)
        query = parse_qs(parsed.query)
        path = parsed.path
        try:
            if path == "/auto-login":
                return self._handle_auto_login(query)
            if path == "/local-dev-login":
                return self._handle_local_dev_login()
            if path == "/logout":
                return self._redirect("/login", [auth.clear_cookie_header(auth.SESSION_COOKIE_NAME), auth.logged_out_cookie_header()])
            if path == "/login":
                return self._login_page()
            if path.startswith("/api/"):
                requires_admin = path.startswith("/api/import/") or path.startswith("/api/formal-update/")
                if not self._require_api_user(admin=requires_admin):
                    return
            elif self._is_dashboard_page(path) and not self._current_user():
                return self._redirect("/auto-login?next=" + quote(path, safe="/"))
            if path == "/api/import/batches":
                return _json(self, import_service.list_batches())
            if path.startswith("/api/import/batches/"):
                parts = path.strip("/").split("/")
                if len(parts) >= 4:
                    batch_id = parts[3]
                    if len(parts) == 4:
                        return _json(self, import_service.get_batch(batch_id))
                    if len(parts) == 5 and parts[4] == "preview":
                        return _json(self, import_service.get_preview(batch_id))
                    if len(parts) == 5 and parts[4] == "validation":
                        return _json(self, import_service.get_validation(batch_id))
                    if len(parts) == 5 and parts[4] == "export-report":
                        return _xlsx(self, import_service.export_report(batch_id), "data-import-validation-report.xlsx")
            if path == "/api/health":
                return _json(self, dashboard_data.health())
            if path == "/api/formal-update/status":
                return _json(self, update_service.get_update_center_status())
            if path == "/api/formal-update/batches":
                return _json(self, update_service.list_batches())
            if path.startswith("/api/formal-update/batch/"):
                parts = path.strip("/").split("/")
                # /api/formal-update/batch/<batch_id>[/<action>]
                if len(parts) >= 4:
                    batch_id = parts[3]
                    if len(parts) == 4:
                        return _json(self, update_service.get_batch(batch_id))
                    if len(parts) == 5:
                        action = parts[4]
                        if action == "scan":
                            return _json(self, update_service.get_scan_result(batch_id))
                        if action == "validation":
                            return _json(self, update_service.get_validation_report(batch_id))
                        if action == "preview":
                            return _json(self, update_service.get_preview_result(batch_id))
                        if action == "diff-detail":
                            return _json(self, update_service.get_diff_detail(batch_id))
            if path.startswith("/api/formal-update/task/"):
                task_id = path.strip("/").split("/")[-1]
                return _json(self, update_service.get_task_status(task_id))
            # --- U4: 快照与正式更新 GET routes ---
            if path == "/api/formal-update/snapshots":
                return _json(self, update_service.list_snapshots())
            if path.startswith("/api/formal-update/snapshot/"):
                snapshot_id = path.strip("/").split("/")[-1]
                try:
                    return _json(self, update_service.get_snapshot(snapshot_id))
                except FileNotFoundError as exc:
                    return _json(self, {"error": str(exc)}, 404)
            if path == "/api/candidates":
                return _json(self, dashboard_data.candidates())
            if path == "/api/candidates/latest":
                try:
                    return _json(self, dashboard_data.latest_candidate())
                except FileNotFoundError as exc:
                    return _candidate_error(self, "", str(exc))
            if path.startswith("/api/candidates/"):
                parts = path.strip("/").split("/")
                candidate_id = parts[2] if len(parts) >= 3 else ""
                try:
                    if len(parts) == 3:
                        return _json(self, dashboard_data.candidate_info(candidate_id))
                    filters = _filters(query)
                    filters["candidate_id"] = candidate_id
                    if len(parts) == 4 and parts[3] == "metrics":
                        return _json(self, dashboard_data.candidate_summary(filters))
                    if len(parts) == 4 and parts[3] == "products":
                        return _json(self, dashboard_data.candidate_products(filters))
                    if len(parts) == 4 and parts[3] == "regions":
                        return _json(self, dashboard_data.candidate_regions(filters))
                except FileNotFoundError as exc:
                    return _candidate_error(self, candidate_id, str(exc))
                return _candidate_error(self, candidate_id, "候选接口不存在")
            if path == "/api/candidate/health":
                candidate_id = _filters(query).get("candidate_id")
                try:
                    return _json(self, dashboard_data.candidate_health(candidate_id))
                except FileNotFoundError as exc:
                    return _candidate_error(self, candidate_id or "", str(exc))
            if path == "/api/candidate/options":
                candidate_id = _filters(query).get("candidate_id")
                try:
                    return _json(self, dashboard_data.candidate_options(candidate_id))
                except FileNotFoundError as exc:
                    return _candidate_error(self, candidate_id or "", str(exc))
            if path == "/api/candidate/summary":
                try:
                    return _json(self, dashboard_data.candidate_summary(_filters(query)))
                except FileNotFoundError as exc:
                    return _candidate_error(self, _filters(query).get("candidate_id", ""), str(exc))
            if path == "/api/candidate/products":
                try:
                    return _json(self, dashboard_data.candidate_products(_filters(query)))
                except FileNotFoundError as exc:
                    return _candidate_error(self, _filters(query).get("candidate_id", ""), str(exc))
            if path == "/api/candidate/regions":
                try:
                    return _json(self, dashboard_data.candidate_regions(_filters(query)))
                except FileNotFoundError as exc:
                    return _candidate_error(self, _filters(query).get("candidate_id", ""), str(exc))
            if path == "/api/candidate/export":
                try:
                    content = dashboard_data.candidate_export(_filters(query))
                except FileNotFoundError as exc:
                    return _candidate_error(self, _filters(query).get("candidate_id", ""), str(exc))
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                self.send_header("Content-Disposition", "attachment; filename=candidate-export.xlsx")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers()
                self.wfile.write(content)
                return
            if path == "/api/summary":
                return _json(self, dashboard_data.summary_cards(_filters(query)))
            if path == "/api/regions":
                return _json(self, dashboard_data.regions())
            if path == "/api/city-summary":
                return _json(self, dashboard_data.city_summary(_filters(query)))
            if path == "/api/report-city-indicators":
                return _json(self, dashboard_data.report_city_indicators(_filters(query)))
            if path == "/api/purchasers":
                return _json(self, dashboard_data.purchasers())
            if path == "/api/category-purchase-owners":
                return _json(self, dashboard_data.category_purchase_owners())
            if path == "/api/approval-months":
                return _json(self, dashboard_data.approval_months())
            if path == "/api/products":
                return _json(self, dashboard_data.products(_filters(query)))
            if path == "/api/sku-detail":
                return _json(self, dashboard_data.sku_detail(_filters(query)))
            if path == "/api/inventory-detail":
                return _json(self, inventory_service.inventory_query(query))
            if path == "/api/inventory-export.csv":
                content = inventory_service.inventory_export_csv(query)
                filename = quote("新品监控看板_库存明细.csv")
                self.send_response(200)
                self.send_header("Content-Type", "text/csv; charset=utf-8")
                self.send_header("Content-Disposition", f"attachment; filename=inventory-detail.csv; filename*=UTF-8''{filename}")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers(); self.wfile.write(content); return
            if path == "/api/issue-preview":
                return _json(self, dashboard_data.issue_preview(_filters(query)))
            if path == "/api/sku-sales-detail":
                return _json(self, dashboard_data.sku_sales_detail(_filters(query)))
            if path.startswith("/api/products/") and path.endswith("/regions"):
                sku = path.split("/")[3]
                return _json(self, dashboard_data.product_regions(sku))
            if path == "/api/sales-trend":
                return _json(self, dashboard_data.sales_trend(_filters(query)))
            if path == "/api/sales-source-preview":
                return _json(self, dashboard_data.sales_source_preview())
            if path == "/api/export":
                content = dashboard_data.export(_filters(query), query.get("export_type", ["products"])[0])
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                export_type = query.get("export_type", ["products"])[0]
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"新品监控看板_导出_{timestamp}.xlsx"
                if export_type == "sku_detail":
                    filename = f"新品监控看板_SKU明细_{timestamp}.xlsx"
                elif export_type == "sku_sales_detail":
                    filename = f"新品监控看板_SKU销售明细_{timestamp}.xlsx"
                elif export_type == "city_summary":
                    filename = f"新品监控看板_城市汇总_{timestamp}.xlsx"
                encoded_filename = quote(filename)
                self.send_header("Content-Disposition", f"attachment; filename=dashboard-export.xlsx; filename*=UTF-8''{encoded_filename}")
                self.send_header("Content-Length", str(len(content)))
                self.end_headers()
                self.wfile.write(content)
                return
            if path.startswith("/api/"):
                return _json(self, {"error": "not found"}, 404)

            static_file, _fallback = _static_path(path)
            if static_file and static_file.is_file():
                return _send_file(self, static_file)
            self.send_error(404, "file not found")
        except Exception as exc:
            _json(self, {"error": str(exc)}, 500)
        finally:
            if path.startswith("/api/"):
                elapsed_ms = (time.perf_counter() - request_started) * 1000
                print(f"[api-timing] GET {path} {elapsed_ms:.1f}ms", flush=True)

    def do_POST(self):
        path = urlparse(self.path).path
        if path.startswith("/api/"):
            # Every mutation route is administrator-only.  A whitelisted user
            # remains a read-only user unless an administrator grants the role
            # directly in the local User table.
            if not self._require_api_user(admin=True):
                return
        if path == "/api/import/create-batch":
            return _json(self, import_service.create_batch())
        if path == "/api/import/upload":
            return self._handle_upload()
        if path == "/api/import/validate":
            length = int(self.headers.get("Content-Length", "0") or 0)
            body = self.rfile.read(length) if length else b"{}"
            payload = json.loads(body.decode("utf-8") or "{}")
            return _json(self, import_service.start_validation_task(payload["batch_id"]), status=202)
        if path.startswith("/api/import/batches/") and path.endswith("/cancel"):
            batch_id = path.strip("/").split("/")[3]
            return _json(self, import_service.cancel_validation(batch_id))
        # --- U2+U3 formal-update POST routes ---
        if path == "/api/formal-update/scan":
            return _json(self, update_service.start_scan(), status=202)
        if path.startswith("/api/formal-update/batch/"):
            parts = path.strip("/").split("/")
            if len(parts) >= 5:
                batch_id = parts[3]
                action = parts[4]
                if action == "validate":
                    return _json(self, update_service.start_validate(batch_id), status=202)
                if action == "preview":
                    return _json(self, update_service.start_preview(batch_id), status=202)
                if action == "apply":
                    return _json(self, update_service.start_formal_update(batch_id), status=202)
        # --- U4: 回滚 POST route ---
        if path.startswith("/api/formal-update/snapshot/"):
            parts = path.strip("/").split("/")
            if len(parts) >= 5 and parts[4] == "rollback":
                snapshot_id = parts[3]
                try:
                    return _json(self, update_service.start_rollback(snapshot_id), status=202)
                except FileNotFoundError as exc:
                    return _json(self, {"error": str(exc)}, 404)
        if path == "/api/recalculate":
            return _json(self, dashboard_data.recalculate())
        _json(self, {"error": "not found"}, 404)

    def do_DELETE(self):
        path = urlparse(self.path).path
        if path.startswith("/api/") and not self._require_api_user(admin=True):
            return
        if path.startswith("/api/import/batches/"):
            batch_id = path.strip("/").split("/")[3]
            return _json(self, import_service.delete_batch(batch_id))
        if path.startswith("/api/formal-update/batch/"):
            batch_id = path.strip("/").split("/")[3]
            return _json(self, update_service.delete_batch(batch_id))
        _json(self, {"error": "not found"}, 404)

    def _handle_upload(self):
        form = cgi.FieldStorage(
            fp=self.rfile,
            headers=self.headers,
            environ={
                "REQUEST_METHOD": "POST",
                "CONTENT_TYPE": self.headers.get("Content-Type"),
                "CONTENT_LENGTH": self.headers.get("Content-Length", "0"),
            },
        )
        batch_id = form.getfirst("batch_id")
        slot = form.getfirst("slot")
        file_item = form["file"] if "file" in form else None
        if not batch_id or not slot or file_item is None or not getattr(file_item, "filename", ""):
            return _json(self, {"error": "batch_id, slot and file are required"}, 400)
        content = file_item.file.read()
        return _json(self, import_service.upload_file(batch_id, slot, file_item.filename, content))


def _prewarm():
    prewarm_started = time.perf_counter()
    try:
        dashboard_data.summary_cards({})
        dashboard_data.sales_trend({})
    except Exception as exc:  # noqa: BLE001 - prewarm 失败不应阻止服务对外可用
        print(f"[startup-timing] prewarm failed: {exc}", flush=True)
        return
    prewarm_ms = (time.perf_counter() - prewarm_started) * 1000
    print(f"[startup-timing] default dashboard prewarm {prewarm_ms:.1f}ms", flush=True)


def run(host=HOST, port=PORT):
    # 先绑定并监听端口,确保平台就绪探针能立即连上 8080,避免 prewarm(约8s)
    # 期间端口未监听导致探针失败/流量被路由到未就绪容器而返回 502。
    server = ThreadingHTTPServer((host, port), Handler)
    print(f"Dashboard compatible server running at http://{host}:{port}", flush=True)
    # prewarm 放到后台线程执行,不阻塞端口对外可用。
    threading.Thread(target=_prewarm, name="prewarm", daemon=True).start()
    server.serve_forever()


def _port_in_use(port: int = PORT) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(0.5)
        return sock.connect_ex((HOST, port)) == 0


def _request_ok(url: str, timeout=2, headers: dict[str, str] | None = None) -> bool:
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=headers or {}), timeout=timeout) as response:
            return 200 <= response.status < 300
    except Exception:
        return False


def _strict_json_response_ok(url: str, timeout=5, headers: dict[str, str] | None = None) -> bool:
    """Bounded deployment smoke check: HTTP 200 plus RFC-compliant JSON."""
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers=headers or {}), timeout=timeout) as response:
            if not 200 <= response.status < 300:
                return False
            text = response.read().decode("utf-8")
        json.loads(
            text,
            parse_constant=lambda value: (_ for _ in ()).throw(ValueError(f"non-finite JSON value: {value}")),
        )
        return True
    except Exception:
        return False


def _read_pid() -> int | None:
    try:
        text = PID_FILE.read_text(encoding="ascii").strip()
        return int(text) if text else None
    except Exception:
        return None


def _process_exists(pid: int | None) -> bool:
    if not pid:
        return False
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def _clean_stale_pid():
    pid = _read_pid()
    if PID_FILE.exists() and not _process_exists(pid):
        try:
            PID_FILE.unlink(missing_ok=True)
            print(f"Removed stale pid file: {PID_FILE}")
        except PermissionError:
            print(f"Stale pid file could not be removed, it will be overwritten if possible: {PID_FILE}")


def _wait_until_ready(seconds=30) -> bool:
    deadline = time.time() + seconds
    # Health data is authenticated; use the public login fallback only to
    # confirm that the daemon has bound its socket during startup.
    health_url = f"http://localhost:{PORT}/login"
    home_url = f"http://localhost:{PORT}/"
    while time.time() < deadline:
        if _request_ok(health_url, timeout=2) and _request_ok(home_url, timeout=2):
            return True
        time.sleep(0.5)
    return False


def _print_tail(path: Path, label: str):
    if not path.exists():
        print(f"{label}: file not found")
        return
    text = path.read_text(encoding="utf-8", errors="replace")
    print(f"--- {label} ---")
    print(text[-2000:] if text else "(empty)")


def start_daemon(open_browser=True, wait_seconds=30) -> int:
    LOGS.mkdir(exist_ok=True)
    _clean_stale_pid()
    if _port_in_use(PORT):
        health_url = f"http://localhost:{PORT}/api/health"
        home_url = f"http://localhost:{PORT}/"
        if _request_ok(health_url, timeout=3) and _request_ok(home_url, timeout=3):
            print("Dashboard is already running.")
            print(f"Home: {home_url}")
            print(f"API:  {health_url}")
            if open_browser:
                webbrowser.open(home_url)
            return 0
        print(f"Port {PORT} is occupied by another program. Please close that program and try again.")
        ERR_FILE.write_text(f"Port {PORT} is occupied by another program.\n", encoding="utf-8")
        return 1

    LOG_FILE.write_text("", encoding="utf-8")
    ERR_FILE.write_text("", encoding="utf-8")

    command = [sys.executable, "-m", "backend.app.simple_server", "--serve"]
    flags = 0
    if os.name == "nt":
        flags = subprocess.CREATE_NEW_PROCESS_GROUP
    with LOG_FILE.open("ab", buffering=0) as stdout, ERR_FILE.open("ab", buffering=0) as stderr:
        proc = subprocess.Popen(command, cwd=ROOT, stdout=stdout, stderr=stderr, creationflags=flags)
    try:
        PID_FILE.write_text(str(proc.pid), encoding="ascii")
    except PermissionError:
        print(f"Could not write pid file: {PID_FILE}")

    if not _wait_until_ready(wait_seconds):
        print(f"Dashboard did not become ready within {wait_seconds} seconds.")
        stop_daemon(verbose=False)
        _print_tail(LOG_FILE, "dashboard.log")
        _print_tail(ERR_FILE, "dashboard.err")
        return 1

    print("Dashboard started in compatible single-Python mode.")
    print(f"PID: {proc.pid}")
    print(f"Home: http://localhost:{PORT}/")
    print(f"API:  http://localhost:{PORT}/api/health")
    if open_browser:
        webbrowser.open(f"http://localhost:{PORT}/")
    return 0


def stop_daemon(verbose=True) -> int:
    pid = _read_pid()
    if not pid:
        try:
            PID_FILE.unlink(missing_ok=True)
        except PermissionError:
            if verbose:
                print(f"Could not remove stale pid file: {PID_FILE}")
        if verbose:
            print("No dashboard.pid found. Nothing to stop.")
        return 0
    if not _process_exists(pid):
        PID_FILE.unlink(missing_ok=True)
        if verbose:
            print(f"dashboard.pid was stale and has been removed: {pid}")
        return 0

    try:
        os.kill(pid, signal.SIGTERM)
    except Exception:
        if os.name == "nt":
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True, text=True, timeout=10)
        else:
            raise

    deadline = time.time() + 10
    while time.time() < deadline and _process_exists(pid):
        time.sleep(0.2)
    try:
        PID_FILE.unlink(missing_ok=True)
    except PermissionError:
        if verbose:
            print(f"Could not remove pid file: {PID_FILE}")

    if verbose:
        port_status = "released" if not _port_in_use(PORT) else "still in use"
        print(f"Dashboard process stopped: {pid}")
        print(f"Port {PORT}: {port_status}")
    return 0 if not _port_in_use(PORT) else 1


def check_environment() -> int:
    print("=== Compatible mode environment check ===")
    print(f"Python path: {sys.executable}")
    print(f"Python version: {sys.version.split()[0]}")
    print(f"Port {PORT}: {'in use' if _port_in_use(PORT) else 'free'}")
    print(f"Frontend index: {'OK' if (FRONTEND / 'index.html').is_file() else 'MISSING'}")
    print(f"Frontend JS: {'OK' if (FRONTEND / 'src' / 'static-dashboard.js').is_file() else 'MISSING'}")
    required = [
        ROOT / "baseline" / "phase2-approved" / "manifest.json",
        ROOT / "data-output" / "phase2_validation_metrics.json",
        ROOT / "data-output" / "phase2_sku_summary_metrics.csv",
        ROOT / "data-output" / "phase2_sku_region_metrics.csv",
    ]
    for path in required:
        print(f"{path.relative_to(ROOT)}: {'OK' if path.exists() else 'MISSING'}")
    node = "optional"
    print(f"Node status for standard mode: {node}; not required for compatible mode.")
    return 0


def self_test() -> int:
    server = ThreadingHTTPServer((HOST, 0), Handler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    base = f"http://localhost:{port}"
    try:
        # The deployment self-test uses an ephemeral signed session for a
        # whitelisted read-only account; it never tests by bypassing auth.
        self_test_erp = auth.local_dev_admin_erp() or next(iter(sorted(auth.whitelist())), "")
        user = auth.get_or_create_whitelisted_user(self_test_erp)
        assert user is not None
        session_headers = {"Cookie": f"{auth.SESSION_COOKIE_NAME}={auth.create_session_value(user)}"}
        checks = {
            "health": _request_ok(f"{base}/api/health", timeout=5, headers=session_headers),
            "home": _request_ok(f"{base}/", timeout=5, headers=session_headers),
            "inventory_page": _request_ok(f"{base}/inventory.html", timeout=5, headers=session_headers),
            "update_center_page": _request_ok(f"{base}/update-center.html", timeout=5, headers=session_headers),
            "js": _request_ok(f"{base}/src/static-dashboard.js", timeout=5),
            "css": _request_ok(f"{base}/src/styles.css", timeout=5),
            "fallback": _request_ok(f"{base}/dashboard/local-route", timeout=5),
            "summary_json": _strict_json_response_ok(f"{base}/api/summary", headers=session_headers),
            "regions_json": _strict_json_response_ok(f"{base}/api/regions", headers=session_headers),
            "products_json": _strict_json_response_ok(f"{base}/api/products?page=1&page_size=20", headers=session_headers),
            "sales_trend_json": _strict_json_response_ok(f"{base}/api/sales-trend", headers=session_headers),
            "sku_detail_json": _strict_json_response_ok(f"{base}/api/sku-detail?page=1&page_size=20", headers=session_headers),
            "sku_sales_detail_json": _strict_json_response_ok(f"{base}/api/sku-sales-detail?page=1&page_size=20", headers=session_headers),
            "inventory_detail_json": _strict_json_response_ok(f"{base}/api/inventory-detail?page=1&page_size=20", headers=session_headers),
            "category_purchase_owners_json": _strict_json_response_ok(f"{base}/api/category-purchase-owners", headers=session_headers),
            "formal_update_status_json": _strict_json_response_ok(f"{base}/api/formal-update/status", headers=session_headers),
            "sales_source_preview_json": _strict_json_response_ok(f"{base}/api/sales-source-preview", headers=session_headers),
        }
        with urllib.request.urlopen(urllib.request.Request(f"{base}/", headers=session_headers), timeout=5) as response:
            home = response.read().decode("utf-8", errors="replace")
        with urllib.request.urlopen(f"{base}/src/static-dashboard.js", timeout=5) as response:
            js = response.read().decode("utf-8", errors="replace")
        # The index is an application shell, so check the real mount point and
        # the current entry module instead of a brittle HTML-entity encoding.
        checks["app_shell"] = 'id="root"' in home and "static-dashboard-hotfix.js" in home
        checks["dashboard_module"] = "const API = \"/api\"" in js
        checks["api_404_json"] = False
        try:
            urllib.request.urlopen(urllib.request.Request(f"{base}/api/not-found", headers=session_headers), timeout=5)
        except urllib.error.HTTPError as exc:
            checks["api_404_json"] = exc.code == 404 and "application/json" in exc.headers.get("Content-Type", "")
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=5)
    print(json.dumps({"test_port": port, "checks": checks}, ensure_ascii=False, indent=2))
    return 0 if all(checks.values()) else 1


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--serve", action="store_true", help="Run the single-process compatible server in the foreground.")
    parser.add_argument("--daemon", action="store_true", help="Start one Python dashboard server and exit after readiness checks.")
    parser.add_argument("--stop", action="store_true", help="Stop the one Python dashboard server recorded in logs/dashboard.pid.")
    parser.add_argument("--check", action="store_true", help="Check compatible-mode environment.")
    parser.add_argument("--self-test", action="store_true", help="Run a bounded startup test and stop automatically.")
    parser.add_argument("--host", default=None, help="Bind host (default: DASHBOARD_HOST env or 127.0.0.1)")
    parser.add_argument("--port", type=int, default=None, help="Bind port (default: DASHBOARD_PORT env or 8000)")
    args = parser.parse_args()
    if args.daemon:
        return start_daemon(open_browser=True)
    if args.stop:
        return stop_daemon()
    if args.check:
        return check_environment()
    if args.self_test:
        return self_test()
    host = args.host or HOST
    port = args.port if args.port is not None else PORT
    run(host=host, port=port)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
