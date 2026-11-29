import argparse
import json
import math
import os
import secrets
import sqlite3
import subprocess
import threading
import time
import re
from http import HTTPStatus
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import parse_qs, quote, unquote, urlparse

import ai_analyst
from ai_analyst import (
    AgyAuthRequiredError,
    AgyExecutionError,
    AgyUnavailableError,
)
from auth import create_session, delete_session, get_user_by_session, hash_password, verify_password
from excel_importer import (
    MAX_UPLOAD_BYTES,
    SAFE_TABLE_RE,
    analyze_upload,
    commit_batch_import,
    commit_import,
    find_matching_datasets,
    find_previous_file_imports,
    plan_batch_import,
    resolve_backup_path,
    resolve_dataset_db_path,
)
from init_db import DEFAULT_DB_PATH, init_db

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")
SESSION_COOKIE_NAME = "session_id"
SESSION_TTL_SECONDS = 24 * 60 * 60
USERNAME_RE = re.compile(r"^[A-Za-z0-9_.-]{3,32}$")
MAX_BODY_BYTES = 64 * 1024
STAGING_TTL_SECONDS = 30 * 60
STAGING_MAX_ITEMS = 20

MIME_TYPES: Dict[str, str] = {
    ".html": "text/html; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".ico": "image/x-icon",
}

PRODUCT_SORT_COLUMNS: Dict[str, str] = {
    "id": "id",
    "sku": "sku",
    "name": "name",
    "category": "category",
    "price": "price",
    "stock": "stock",
    "status": "status",
    "updated_at": "updated_at",
}

CUSTOMER_SORT_COLUMNS: Dict[str, str] = {
    "id": "id",
    "code": "code",
    "name": "name",
    "company": "company",
    "tier": "tier",
    "city": "city",
    "created_at": "created_at",
}


class PortalHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True
    daemon_threads = True

    def __init__(self, server_address: Tuple[str, int], handler_class: Any, db_path: str) -> None:
        self.db_path = db_path
        self._staging_lock = threading.Lock()
        self._staging: Dict[str, Dict[str, Any]] = {}
        super().__init__(server_address, handler_class)

    def _prune_staging_locked(self, now: float) -> None:
        expired = [
            key
            for key, entry in self._staging.items()
            if now - entry["created_at"] > STAGING_TTL_SECONDS
        ]
        for key in expired:
            del self._staging[key]
        while len(self._staging) >= STAGING_MAX_ITEMS:
            oldest_key = min(self._staging.keys(), key=lambda k: self._staging[k]["created_at"])
            del self._staging[oldest_key]

    def stage_upload(self, filename: str, raw_bytes: bytes, user_id: int) -> str:
        now = time.time()
        upload_id = secrets.token_urlsafe(16)
        with self._staging_lock:
            self._prune_staging_locked(now)
            self._staging[upload_id] = {
                "filename": filename,
                "raw_bytes": raw_bytes,
                "user_id": user_id,
                "created_at": now,
            }
        return upload_id

    def get_staged_upload(self, upload_id: str, user_id: int) -> Optional[Dict[str, Any]]:
        now = time.time()
        with self._staging_lock:
            self._prune_staging_locked(now)
            entry = self._staging.get(upload_id)
            if entry is None or entry["user_id"] != user_id:
                return None
            return entry

    def pop_staged_upload(self, upload_id: str) -> None:
        with self._staging_lock:
            self._staging.pop(upload_id, None)


def _parse_int(value: Optional[str], default: int, minimum: int, maximum: int) -> int:
    if value is None:
        return default
    try:
        parsed = int(value)
    except ValueError:
        return default
    return max(minimum, min(maximum, parsed))


def _user_with_permissions(user: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "id": user["id"],
        "username": user["username"],
        "display_name": user["display_name"],
        "role": user["role"],
        "can_import": user["role"] in ("importer", "admin"),
        "ai_model": user.get("ai_model") or ai_analyst.DEFAULT_AGY_MODEL,
        "is_admin": user["role"] == "admin",
    }


def _extract_dataset_id(path: str) -> Optional[int]:
    if not path.startswith("/api/datasets/"):
        return None
    suffix = path[len("/api/datasets/"):]
    if not suffix.isdigit():
        return None
    return int(suffix)


class PortalRequestHandler(BaseHTTPRequestHandler):
    server: PortalHTTPServer

    def log_message(self, format: str, *args: Any) -> None:
        try:
            super().log_message(format, *args)
        except OSError:
            pass

    def _open_db(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.server.db_path)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON;")
        return conn

    def _add_security_headers(self, is_api: bool = False) -> None:
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "same-origin")
        if is_api:
            self.send_header("Cache-Control", "no-store")

    def _send_json(
        self,
        status: int,
        payload: Dict[str, Any],
        extra_headers: Optional[List[Tuple[str, str]]] = None,
    ) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self._add_security_headers(is_api=True)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        if extra_headers:
            for key, value in extra_headers:
                self.send_header(key, value)
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, file_path: str, content_type: str) -> None:
        with open(file_path, "rb") as f:
            content = f.read()
        self.send_response(HTTPStatus.OK)
        self._add_security_headers(is_api=False)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def _read_json_body(self) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        length_header = self.headers.get("Content-Length", "0")
        try:
            content_length = int(length_header)
        except ValueError:
            return None, "無效的 Content-Length"
        if content_length <= 0:
            return None, "請求內容不可為空"
        if content_length > MAX_BODY_BYTES:
            return None, "請求內容過大"

        raw = self.rfile.read(content_length)
        try:
            data = json.loads(raw.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError):
            return None, "JSON 格式錯誤"
        if not isinstance(data, dict):
            return None, "請求內容必須為 JSON 物件"
        return data, None

    def _read_binary_body(self, max_bytes: int) -> Tuple[Optional[bytes], Optional[str], int]:
        length_header = self.headers.get("Content-Length", "0")
        try:
            content_length = int(length_header)
        except ValueError:
            return None, "無效的 Content-Length", HTTPStatus.BAD_REQUEST
        if content_length <= 0:
            return None, "上傳的檔案不可為空", HTTPStatus.BAD_REQUEST
        if content_length > max_bytes:
            return None, "檔案大小超過 10 MB 上限", HTTPStatus.REQUEST_ENTITY_TOO_LARGE
        raw = self.rfile.read(content_length)
        return raw, None, HTTPStatus.OK

    def _get_session_token(self) -> str:
        cookie_header = self.headers.get("Cookie", "")
        if not cookie_header:
            return ""
        cookie = SimpleCookie()
        try:
            cookie.load(cookie_header)
        except Exception:
            return ""
        morsel = cookie.get(SESSION_COOKIE_NAME)
        return morsel.value if morsel is not None else ""

    def _require_auth(self, conn: sqlite3.Connection) -> Optional[Dict[str, Any]]:
        token = self._get_session_token()
        user = get_user_by_session(conn, token)
        if user is None:
            self._send_json(HTTPStatus.UNAUTHORIZED, {"authenticated": False, "error": "尚未登入或登入已逾時"})
            return None
        return _user_with_permissions(user)

    def _require_import_role(self, conn: sqlite3.Connection) -> Optional[Dict[str, Any]]:
        user = self._require_auth(conn)
        if user is None:
            return None
        if not user["can_import"]:
            self._send_json(
                HTTPStatus.FORBIDDEN,
                {"error": "權限不足：此帳號僅供唯讀查詢，無法匯入或刪除資料"},
            )
            return None
        return user

    def _serve_static(self, rel_path: str) -> None:
        static_root = os.path.realpath(STATIC_DIR)
        decoded = unquote(rel_path).lstrip("/")
        if not decoded or "\x00" in decoded:
            self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到資源"})
            return
        candidate = os.path.realpath(os.path.join(static_root, decoded))
        if candidate != static_root and not candidate.startswith(static_root + os.sep):
            self._send_json(HTTPStatus.FORBIDDEN, {"error": "禁止存取"})
            return
        if not os.path.isfile(candidate):
            self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到檔案"})
            return
        _, ext = os.path.splitext(candidate)
        content_type = MIME_TYPES.get(ext.lower(), "application/octet-stream")
        self._send_file(candidate, content_type)

    def _handle_login(self) -> None:
        data, err = self._read_json_body()
        if err is not None or data is None:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
            return

        username = str(data.get("username", "")).strip()
        password = str(data.get("password", ""))
        if not username or not password:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "請輸入帳號與密碼"})
            return

        with self._open_db() as conn:
            row = conn.execute(
                "SELECT id, username, display_name, password_hash, role, ai_model, account_status FROM users WHERE username = ?",
                (username,),
            ).fetchone()
            if row is None or not verify_password(password, row["password_hash"]):
                self._send_json(HTTPStatus.UNAUTHORIZED, {"error": "帳號或密碼錯誤"})
                return
            if row["account_status"] != "active":
                self._send_json(
                    HTTPStatus.FORBIDDEN,
                    {"error": "帳號正在等待管理員審核開通，請稍後再試。", "code": "ACCOUNT_PENDING"},
                )
                return

            token = create_session(conn, row["id"], ttl_hours=24)
            user_payload = _user_with_permissions(
                {
                    "id": row["id"],
                    "username": row["username"],
                    "display_name": row["display_name"],
                    "role": row["role"],
                    "ai_model": row["ai_model"],
                }
            )

        cookie_value = (
            f"{SESSION_COOKIE_NAME}={token}; HttpOnly; SameSite=Lax; Path=/; Max-Age={SESSION_TTL_SECONDS}"
        )
        self._send_json(
            HTTPStatus.OK,
            {"authenticated": True, "user": user_payload},
            extra_headers=[("Set-Cookie", cookie_value)],
        )

    def _handle_register(self) -> None:
        data, err = self._read_json_body()
        if err is not None or data is None:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
            return
        username = str(data.get("username", "")).strip()
        display_name = str(data.get("display_name", "")).strip() or username
        password = str(data.get("password", ""))
        if not USERNAME_RE.fullmatch(username):
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "帳號需為 3 至 32 個英數字、底線、句點或連字號"})
            return
        if len(password) < 8 or len(password) > 256:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "密碼長度需為 8 至 256 個字元"})
            return
        if len(display_name) > 80:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "顯示名稱不可超過 80 個字元"})
            return
        try:
            with self._open_db() as conn:
                conn.execute(
                    "INSERT INTO users (username, display_name, password_hash, role, ai_model, account_status) VALUES (?, ?, ?, 'viewer', ?, 'pending')",
                    (username, display_name, hash_password(password), ai_analyst.DEFAULT_AGY_MODEL),
                )
                conn.commit()
        except sqlite3.IntegrityError:
            self._send_json(HTTPStatus.CONFLICT, {"error": "此帳號已被使用"})
            return
        self._send_json(
            HTTPStatus.CREATED,
            {"ok": True, "account_status": "pending", "message": "帳號申請已送出，管理員審核開通後即可登入。"},
        )

    def _handle_admin_users(self) -> None:
        with self._open_db() as conn:
            user = self._require_auth(conn)
            if user is None:
                return
            if not user["is_admin"]:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "只有管理員可以管理使用者帳號"})
                return
            rows = conn.execute(
                "SELECT id, username, display_name, role, ai_model, account_status FROM users ORDER BY CASE account_status WHEN 'pending' THEN 0 ELSE 1 END, id"
            ).fetchall()
        self._send_json(HTTPStatus.OK, {"users": [dict(row) for row in rows]})

    def _handle_admin_create_user(self) -> None:
        with self._open_db() as conn:
            user = self._require_auth(conn)
            if user is None:
                return
            if not user["is_admin"]:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "只有管理員可以建立帳號"})
                return
        data, err = self._read_json_body()
        if err is not None or data is None:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
            return
        username = str(data.get("username", "")).strip()
        display_name = str(data.get("display_name", "")).strip() or username
        password = str(data.get("password", ""))
        role = str(data.get("role", "viewer"))
        model = str(data.get("ai_model", "")).strip() or ai_analyst.DEFAULT_AGY_MODEL
        if not USERNAME_RE.fullmatch(username):
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "帳號需為 3 至 32 個英數字、底線、句點或連字號"})
            return
        if len(password) < 8 or len(password) > 256:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "密碼長度需為 8 至 256 個字元"})
            return
        if len(display_name) > 80 or role not in ("viewer", "importer", "admin"):
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "顯示名稱或角色設定無效"})
            return
        if model not in {item["id"] for item in ai_analyst.list_agy_models()}:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "指定的模型目前不可用"})
            return
        try:
            with self._open_db() as conn:
                conn.execute(
                    "INSERT INTO users (username, display_name, password_hash, role, ai_model, account_status) VALUES (?, ?, ?, ?, ?, 'active')",
                    (username, display_name, hash_password(password), role, model),
                )
                conn.commit()
        except sqlite3.IntegrityError:
            self._send_json(HTTPStatus.CONFLICT, {"error": "此帳號已被使用"})
            return
        self._send_json(HTTPStatus.CREATED, {"ok": True})

    def _handle_admin_user_model(self, user_id: int) -> None:
        with self._open_db() as conn:
            actor = self._require_auth(conn)
            if actor is None:
                return
            if not actor["is_admin"]:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "只有管理員可以指定帳號模型"})
                return
        data, err = self._read_json_body()
        if err is not None or data is None:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
            return
        model = str(data.get("ai_model", "")).strip()
        if model not in {item["id"] for item in ai_analyst.list_agy_models()}:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": "指定的模型目前不可用"})
            return
        with self._open_db() as conn:
            cur = conn.execute("UPDATE users SET ai_model = ? WHERE id = ?", (model, user_id))
            conn.commit()
        if not cur.rowcount:
            self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到使用者帳號"})
            return
        self._send_json(HTTPStatus.OK, {"ok": True})

    def _handle_admin_approve_user(self, user_id: int) -> None:
        with self._open_db() as conn:
            actor = self._require_auth(conn)
            if actor is None:
                return
            if not actor["is_admin"]:
                self._send_json(HTTPStatus.FORBIDDEN, {"error": "只有管理員可以開通使用者帳號"})
                return
            row = conn.execute(
                "SELECT account_status FROM users WHERE id = ?", (user_id,)
            ).fetchone()
            if row is None:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到使用者帳號"})
                return
            if row["account_status"] == "active":
                self._send_json(HTTPStatus.OK, {"ok": True, "already_active": True})
                return
            conn.execute(
                "UPDATE users SET account_status = 'active' WHERE id = ?", (user_id,)
            )
            conn.commit()
        self._send_json(HTTPStatus.OK, {"ok": True, "already_active": False})

    def _handle_logout(self) -> None:
        token = self._get_session_token()
        if token:
            with self._open_db() as conn:
                delete_session(conn, token)
        expired_cookie = f"{SESSION_COOKIE_NAME}=; HttpOnly; SameSite=Lax; Path=/; Max-Age=0"
        self._send_json(
            HTTPStatus.OK,
            {"ok": True},
            extra_headers=[("Set-Cookie", expired_cookie)],
        )

    def _handle_me(self) -> None:
        with self._open_db() as conn:
            user = self._require_auth(conn)
            if user is None:
                return
        self._send_json(HTTPStatus.OK, {"authenticated": True, "user": user})

    def _handle_products(self, query: Dict[str, List[str]]) -> None:
        with self._open_db() as conn:
            if self._require_auth(conn) is None:
                return

            keyword = (query.get("q", [""])[0] or "").strip()
            category = (query.get("category", [""])[0] or "").strip()
            status = (query.get("status", [""])[0] or "").strip()
            sort_key = (query.get("sort", ["id"])[0] or "id").strip()
            order_key = (query.get("order", ["asc"])[0] or "asc").strip().lower()
            page = _parse_int(query.get("page", [None])[0], default=1, minimum=1, maximum=10000)
            page_size = _parse_int(query.get("page_size", [None])[0], default=8, minimum=1, maximum=100)

            sort_col = PRODUCT_SORT_COLUMNS.get(sort_key, "id")
            sort_dir = "DESC" if order_key == "desc" else "ASC"

            clauses: List[str] = []
            params: List[Any] = []
            if keyword:
                like = f"%{keyword}%"
                clauses.append("(sku LIKE ? OR name LIKE ? OR category LIKE ? OR description LIKE ?)")
                params.extend([like, like, like, like])
            if category:
                clauses.append("category = ?")
                params.append(category)
            if status:
                clauses.append("status = ?")
                params.append(status)

            where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""

            total = conn.execute(
                f"SELECT COUNT(*) FROM products {where_sql}",
                params,
            ).fetchone()[0]

            total_pages = max(1, math.ceil(total / page_size)) if total > 0 else 1
            page = min(page, total_pages)
            offset = (page - 1) * page_size

            rows = conn.execute(
                f"""
                SELECT id, sku, name, category, price, stock, status, description, updated_at
                FROM products
                {where_sql}
                ORDER BY {sort_col} {sort_dir}, id ASC
                LIMIT ? OFFSET ?
                """,
                params + [page_size, offset],
            ).fetchall()

            categories = [
                r[0] for r in conn.execute("SELECT DISTINCT category FROM products ORDER BY category ASC").fetchall()
            ]
            statuses = [
                r[0] for r in conn.execute("SELECT DISTINCT status FROM products ORDER BY status ASC").fetchall()
            ]
            summary_row = conn.execute(
                """
                SELECT
                    COUNT(*) AS total_products,
                    COALESCE(SUM(CASE WHEN status = '低庫存' THEN 1 ELSE 0 END), 0) AS low_stock_count,
                    COALESCE(SUM(stock), 0) AS total_stock
                FROM products
                """
            ).fetchone()

        self._send_json(
            HTTPStatus.OK,
            {
                "items": [dict(r) for r in rows],
                "total": total,
                "page": page,
                "page_size": page_size,
                "total_pages": total_pages,
                "filters": {
                    "categories": categories,
                    "statuses": statuses,
                },
                "summary": {
                    "total_products": summary_row["total_products"],
                    "low_stock_count": summary_row["low_stock_count"],
                    "total_stock": summary_row["total_stock"],
                },
            },
        )

    def _handle_customers(self, query: Dict[str, List[str]]) -> None:
        with self._open_db() as conn:
            if self._require_auth(conn) is None:
                return

            keyword = (query.get("q", [""])[0] or "").strip()
            tier = (query.get("tier", [""])[0] or "").strip()
            city = (query.get("city", [""])[0] or "").strip()
            sort_key = (query.get("sort", ["id"])[0] or "id").strip()
            order_key = (query.get("order", ["asc"])[0] or "asc").strip().lower()
            page = _parse_int(query.get("page", [None])[0], default=1, minimum=1, maximum=10000)
            page_size = _parse_int(query.get("page_size", [None])[0], default=8, minimum=1, maximum=100)

            sort_col = CUSTOMER_SORT_COLUMNS.get(sort_key, "id")
            sort_dir = "DESC" if order_key == "desc" else "ASC"

            clauses: List[str] = []
            params: List[Any] = []
            if keyword:
                like = f"%{keyword}%"
                clauses.append("(code LIKE ? OR name LIKE ? OR company LIKE ? OR email LIKE ? OR phone LIKE ? OR city LIKE ? OR notes LIKE ?)")
                params.extend([like, like, like, like, like, like, like])
            if tier:
                clauses.append("tier = ?")
                params.append(tier)
            if city:
                clauses.append("city = ?")
                params.append(city)

            where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""

            total = conn.execute(
                f"SELECT COUNT(*) FROM customers {where_sql}",
                params,
            ).fetchone()[0]

            total_pages = max(1, math.ceil(total / page_size)) if total > 0 else 1
            page = min(page, total_pages)
            offset = (page - 1) * page_size

            rows = conn.execute(
                f"""
                SELECT id, code, name, company, email, phone, tier, city, notes, created_at
                FROM customers
                {where_sql}
                ORDER BY {sort_col} {sort_dir}, id ASC
                LIMIT ? OFFSET ?
                """,
                params + [page_size, offset],
            ).fetchall()

            tiers = [
                r[0] for r in conn.execute("SELECT DISTINCT tier FROM customers ORDER BY tier ASC").fetchall()
            ]
            cities = [
                r[0] for r in conn.execute("SELECT DISTINCT city FROM customers ORDER BY city ASC").fetchall()
            ]
            summary_row = conn.execute(
                """
                SELECT
                    COUNT(*) AS total_customers,
                    COALESCE(SUM(CASE WHEN tier = 'VIP' THEN 1 ELSE 0 END), 0) AS vip_count,
                    COUNT(DISTINCT city) AS city_count
                FROM customers
                """
            ).fetchone()

        self._send_json(
            HTTPStatus.OK,
            {
                "items": [dict(r) for r in rows],
                "total": total,
                "page": page,
                "page_size": page_size,
                "total_pages": total_pages,
                "filters": {
                    "tiers": tiers,
                    "cities": cities,
                },
                "summary": {
                    "total_customers": summary_row["total_customers"],
                    "vip_count": summary_row["vip_count"],
                    "city_count": summary_row["city_count"],
                },
            },
        )

    def _handle_list_datasets(self) -> None:
        with self._open_db() as conn:
            if self._require_auth(conn) is None:
                return
            rows = conn.execute(
                """
                SELECT id, table_name, display_name, source_filename, sheet_name,
                       columns_json, row_count, imported_by, db_file, ai_summary,
                       schema_signature, created_at, updated_at
                FROM imported_datasets
                ORDER BY id DESC
                """
            ).fetchall()

        datasets: List[Dict[str, Any]] = []
        for row in rows:
            item = dict(row)
            try:
                item["columns"] = json.loads(item.pop("columns_json"))
            except (TypeError, json.JSONDecodeError):
                item["columns"] = []
            datasets.append(item)

        self._send_json(HTTPStatus.OK, {"datasets": datasets})

    def _handle_query_dataset(self, dataset_id: int, query: Dict[str, List[str]]) -> None:
        with self._open_db() as conn:
            if self._require_auth(conn) is None:
                return

            meta_row = conn.execute(
                """
                SELECT id, table_name, display_name, source_filename, sheet_name,
                       columns_json, row_count, imported_by, db_file, ai_summary,
                       created_at, updated_at
                FROM imported_datasets
                WHERE id = ?
                """,
                (dataset_id,),
            ).fetchone()
            if meta_row is None:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到指定的匯入資料表"})
                return

            table_name = meta_row["table_name"]
            if not SAFE_TABLE_RE.match(table_name):
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "資料表名稱不合法"})
                return

            db_file = meta_row["db_file"] or ""
            try:
                target_db_path = resolve_dataset_db_path(self.server.db_path, db_file)
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return
            if not os.path.exists(target_db_path):
                self._send_json(HTTPStatus.NOT_FOUND, {"error": f"找不到獨立資料庫檔案：{db_file}"})
                return

            columns: List[Dict[str, Any]] = json.loads(meta_row["columns_json"])
            col_map: Dict[str, Dict[str, Any]] = {c["key"]: c for c in columns}
            allowed_sort = set(col_map.keys()) | {"id"}

            keyword = (query.get("q", [""])[0] or "").strip()
            f1_col = (query.get("filter1_col", [""])[0] or "").strip()
            f1_val = (query.get("filter1_val", [""])[0] or "").strip()
            f2_col = (query.get("filter2_col", [""])[0] or "").strip()
            f2_val = (query.get("filter2_val", [""])[0] or "").strip()
            sort_key = (query.get("sort", ["id"])[0] or "id").strip()
            order_key = (query.get("order", ["asc"])[0] or "asc").strip().lower()
            page = _parse_int(query.get("page", [None])[0], default=1, minimum=1, maximum=10000)
            page_size = _parse_int(query.get("page_size", [None])[0], default=8, minimum=1, maximum=100)

            sort_col = sort_key if sort_key in allowed_sort else "id"
            sort_dir = "DESC" if order_key == "desc" else "ASC"

            clauses: List[str] = []
            params: List[Any] = []
            if keyword and columns:
                like = f"%{keyword}%"
                or_parts = [f'CAST("{c["key"]}" AS TEXT) LIKE ?' for c in columns]
                clauses.append("(" + " OR ".join(or_parts) + ")")
                params.extend([like] * len(columns))

            if f1_col in col_map and f1_val != "":
                clauses.append(f'CAST("{f1_col}" AS TEXT) = ?')
                params.append(f1_val)
            if f2_col in col_map and f2_val != "":
                clauses.append(f'CAST("{f2_col}" AS TEXT) = ?')
                params.append(f2_val)

            where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""

            data_conn = sqlite3.connect(target_db_path)
            data_conn.row_factory = sqlite3.Row
            try:
                total = data_conn.execute(
                    f'SELECT COUNT(*) FROM "{table_name}" {where_sql}',
                    params,
                ).fetchone()[0]

                total_pages = max(1, math.ceil(total / page_size)) if total > 0 else 1
                page = min(page, total_pages)
                offset = (page - 1) * page_size

                select_cols = ", ".join(["id"] + [f'"{c["key"]}"' for c in columns])
                rows = data_conn.execute(
                    f"""
                    SELECT {select_cols}
                    FROM "{table_name}"
                    {where_sql}
                    ORDER BY "{sort_col}" {sort_dir}, id ASC
                    LIMIT ? OFFSET ?
                    """,
                    params + [page_size, offset],
                ).fetchall()

                filter_defs: List[Dict[str, Any]] = []
                for col in columns:
                    if not col.get("filterable"):
                        continue
                    opts = [
                        r[0]
                        for r in data_conn.execute(
                            f'''
                            SELECT DISTINCT CAST("{col["key"]}" AS TEXT)
                            FROM "{table_name}"
                            WHERE "{col["key"]}" IS NOT NULL AND CAST("{col["key"]}" AS TEXT) != ''
                            ORDER BY 1 ASC
                            LIMIT 50
                            '''
                        ).fetchall()
                    ]
                    if opts:
                        filter_defs.append(
                            {
                                "key": col["key"],
                                "label": col["label"],
                                "options": opts,
                            }
                        )
                    if len(filter_defs) >= 2:
                        break

                total_all = data_conn.execute(f'SELECT COUNT(*) FROM "{table_name}"').fetchone()[0]
                summary_items: List[Dict[str, Any]] = [
                    {"label": "資料總筆數", "value": total_all},
                    {"label": "欄位數量", "value": len(columns)},
                ]
                numeric_col = next(
                    (c for c in columns if c.get("sql_type") in ("INTEGER", "REAL")),
                    None,
                )
                if numeric_col is not None:
                    sum_val = data_conn.execute(
                        f'SELECT COALESCE(SUM("{numeric_col["key"]}"), 0) FROM "{table_name}"'
                    ).fetchone()[0]
                    if isinstance(sum_val, float):
                        sum_val = round(sum_val, 2)
                    summary_items.append(
                        {"label": f'{numeric_col["label"]}合計', "value": sum_val}
                    )
                elif filter_defs:
                    first_filter = filter_defs[0]
                    summary_items.append(
                        {
                            "label": f'{first_filter["label"]}種類數',
                            "value": len(first_filter["options"]),
                        }
                    )
                else:
                    summary_items.append(
                        {"label": "來源檔案", "value": meta_row["source_filename"]}
                    )
            finally:
                data_conn.close()

            dataset_payload = {
                "id": meta_row["id"],
                "table_name": table_name,
                "display_name": meta_row["display_name"],
                "source_filename": meta_row["source_filename"],
                "sheet_name": meta_row["sheet_name"],
                "columns": columns,
                "row_count": total_all,
                "imported_by": meta_row["imported_by"],
                "db_file": db_file,
                "ai_summary": meta_row["ai_summary"] or "",
                "created_at": meta_row["created_at"],
                "updated_at": meta_row["updated_at"],
            }

        self._send_json(
            HTTPStatus.OK,
            {
                "dataset": dataset_payload,
                "items": [dict(r) for r in rows],
                "total": total,
                "page": page,
                "page_size": page_size,
                "total_pages": total_pages,
                "filters": filter_defs,
                "summary": summary_items,
            },
        )

    def _handle_delete_dataset(self, dataset_id: int) -> None:
        with self._open_db() as conn:
            if self._require_import_role(conn) is None:
                return
            meta_row = conn.execute(
                "SELECT id, table_name, db_file FROM imported_datasets WHERE id = ?",
                (dataset_id,),
            ).fetchone()
            if meta_row is None:
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到指定的匯入資料表"})
                return
            table_name = meta_row["table_name"]
            if not SAFE_TABLE_RE.match(table_name):
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "資料表名稱不合法"})
                return

            db_file = meta_row["db_file"] or ""
            if db_file:
                target_db_path = resolve_dataset_db_path(self.server.db_path, db_file)
                if os.path.exists(target_db_path):
                    target_conn = sqlite3.connect(target_db_path)
                    try:
                        target_conn.execute(f'DROP TABLE IF EXISTS "{table_name}"')
                        target_conn.commit()
                    finally:
                        target_conn.close()
            else:
                conn.execute(f'DROP TABLE IF EXISTS "{table_name}"')

            conn.execute("DELETE FROM imported_datasets WHERE id = ?", (dataset_id,))
            conn.commit()

            if db_file:
                remaining = conn.execute(
                    "SELECT COUNT(*) FROM imported_datasets WHERE db_file = ?",
                    (db_file,),
                ).fetchone()[0]
                if remaining == 0:
                    target_db_path = resolve_dataset_db_path(self.server.db_path, db_file)
                    if os.path.exists(target_db_path):
                        os.remove(target_db_path)
        self._send_json(HTTPStatus.OK, {"ok": True})

    def _handle_import_analyze(self) -> None:
        with self._open_db() as conn:
            user = self._require_import_role(conn)
            if user is None:
                return

            raw_bytes, err, status = self._read_binary_body(MAX_UPLOAD_BYTES)
            if err is not None or raw_bytes is None:
                self._send_json(status, {"error": err or "讀取檔案失敗"})
                return

            raw_name = self.headers.get("X-Filename", "upload.xlsx")
            filename = os.path.basename(unquote(raw_name).strip()) or "upload.xlsx"

            try:
                analysis = analyze_upload(filename, raw_bytes)
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return

            prev_imports = find_previous_file_imports(conn, analysis.get("file_sha256", ""))
            for s in analysis.get("sheets", []):
                s["matching_existing_datasets"] = find_matching_datasets(
                    conn,
                    s.get("schema_signature", ""),
                )

        upload_id = self.server.stage_upload(filename, raw_bytes, user["id"])
        self._send_json(
            HTTPStatus.OK,
            {
                "upload_id": upload_id,
                "previously_imported": prev_imports,
                **analysis,
            },
        )

    def _handle_import_ai_analyze(self) -> None:
        with self._open_db() as conn:
            user = self._require_import_role(conn)
            if user is None:
                return

        data, err = self._read_json_body()
        if err is not None or data is None:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
            return

        upload_id = str(data.get("upload_id", "")).strip()
        sheet_name = str(data.get("sheet_name", "")).strip()
        model = user["ai_model"]
        staged = self.server.get_staged_upload(upload_id, user["id"])
        if staged is None:
            self._send_json(
                HTTPStatus.BAD_REQUEST,
                {"error": "上傳暫存已過期或不存在，請重新選擇檔案上傳分析"},
            )
            return

        try:
            analysis = analyze_upload(staged["filename"], staged["raw_bytes"])
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            return

        chosen_sheet = None
        for s in analysis["sheets"]:
            if not sheet_name or s["sheet_name"] == sheet_name:
                chosen_sheet = s
                break
        if chosen_sheet is None:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"找不到工作表「{sheet_name}」"})
            return

        try:
            ai_result = ai_analyst.analyze_import_sheet_with_ai(
                staged["filename"],
                chosen_sheet,
                model=model,
            )
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            return
        except AgyUnavailableError as exc:
            self._send_json(
                HTTPStatus.SERVICE_UNAVAILABLE,
                {"error": str(exc), "code": "AGY_NOT_FOUND"},
            )
            return
        except AgyAuthRequiredError as exc:
            self._send_json(
                HTTPStatus.SERVICE_UNAVAILABLE,
                {"error": str(exc), "code": "AGY_AUTH_REQUIRED"},
            )
            return
        except subprocess.TimeoutExpired:
            self._send_json(
                HTTPStatus.GATEWAY_TIMEOUT,
                {"error": "AGY AI 分析逾時，您仍可手動確認型別後存入資料庫"},
            )
            return
        except AgyExecutionError as exc:
            self._send_json(
                HTTPStatus.BAD_GATEWAY,
                {"error": str(exc), "code": "AGY_EXECUTION_ERROR"},
            )
            return

        self._send_json(HTTPStatus.OK, {"ok": True, "ai": ai_result})

    def _handle_import_commit(self) -> None:
        with self._open_db() as conn:
            user = self._require_import_role(conn)
            if user is None:
                return

            data, err = self._read_json_body()
            if err is not None or data is None:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
                return

            upload_id = str(data.get("upload_id", "")).strip()
            sheet_name = str(data.get("sheet_name", "")).strip()
            target_mode = str(data.get("target_mode", "new_table")).strip()
            display_name = str(data.get("display_name", "")).strip()
            db_mode = str(data.get("db_mode", "separate_db")).strip() or "separate_db"
            db_name = str(data.get("db_name", "")).strip()
            ai_summary = str(data.get("ai_summary", "")).strip()
            dedupe_mode = str(data.get("dedupe_mode", "skip")).strip() or "skip"
            raw_target_ds = data.get("target_dataset_id")
            target_dataset_id: Optional[int] = None
            if raw_target_ds not in (None, ""):
                try:
                    target_dataset_id = int(raw_target_ds)
                except (TypeError, ValueError):
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": "無效的目標資料表 ID"})
                    return

            column_types_raw = data.get("column_types") or {}
            if not isinstance(column_types_raw, dict):
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "column_types 格式錯誤"})
                return
            column_types = {str(k): str(v) for k, v in column_types_raw.items()}

            col_desc_raw = data.get("column_descriptions") or {}
            if not isinstance(col_desc_raw, dict):
                col_desc_raw = {}
            column_descriptions = {str(k): str(v) for k, v in col_desc_raw.items()}

            rec_idx_raw = data.get("recommended_indexes") or []
            recommended_indexes = [str(k) for k in rec_idx_raw] if isinstance(rec_idx_raw, list) else []

            staged = self.server.get_staged_upload(upload_id, user["id"])
            if staged is None:
                self._send_json(
                    HTTPStatus.BAD_REQUEST,
                    {"error": "上傳暫存已過期或不存在，請重新選擇檔案上傳分析"},
                )
                return

            try:
                result = commit_import(
                    conn=conn,
                    filename=staged["filename"],
                    raw_bytes=staged["raw_bytes"],
                    sheet_name=sheet_name,
                    target_mode=target_mode,
                    display_name=display_name,
                    column_types=column_types,
                    imported_by=user["username"],
                    main_db_path=self.server.db_path,
                    db_mode=db_mode,
                    db_name=db_name,
                    ai_summary=ai_summary,
                    column_descriptions=column_descriptions,
                    recommended_indexes=recommended_indexes,
                    dedupe_mode=dedupe_mode,
                    target_dataset_id=target_dataset_id,
                )
            except ValueError as exc:
                conn.rollback()
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return
            except sqlite3.Error as exc:
                conn.rollback()
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"寫入資料庫失敗：{exc}"})
                return

        self.server.pop_staged_upload(upload_id)
        self._send_json(HTTPStatus.OK, {"ok": True, **result})

    def _handle_import_batch_plan(self) -> None:
        with self._open_db() as conn:
            user = self._require_import_role(conn)
            if user is None:
                return

            data, err = self._read_json_body()
            if err is not None or data is None:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
                return

            items = data.get("items") or []
            if not isinstance(items, list) or not items:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "請提供至少一個上傳檔案進行批次規劃"})
                return

            staged_items: List[Dict[str, Any]] = []
            for item in items:
                if not isinstance(item, dict):
                    continue
                uid = str(item.get("upload_id", "")).strip()
                sname = str(item.get("sheet_name", "")).strip()
                staged = self.server.get_staged_upload(uid, user["id"])
                if staged is None:
                    self._send_json(
                        HTTPStatus.BAD_REQUEST,
                        {"error": "部分上傳檔案暫存已過期或不存在，請重新選擇檔案上傳分析"},
                    )
                    return
                staged_items.append(
                    {
                        "upload_id": uid,
                        "filename": staged["filename"],
                        "raw_bytes": staged["raw_bytes"],
                        "sheet_name": sname,
                    }
                )

            try:
                plan = plan_batch_import(conn, staged_items)
            except ValueError as exc:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return

        self._send_json(HTTPStatus.OK, {"ok": True, **plan})

    def _handle_import_batch_commit(self) -> None:
        with self._open_db() as conn:
            user = self._require_import_role(conn)
            if user is None:
                return

            data, err = self._read_json_body()
            if err is not None or data is None:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
                return

            groups = data.get("groups") or []
            if not isinstance(groups, list) or not groups:
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": "缺少批次匯入群組設定"})
                return

            staged_lookup: Dict[str, Dict[str, Any]] = {}
            upload_ids_to_pop: List[str] = []
            for g in groups:
                if not isinstance(g, dict):
                    continue
                for item in (g.get("items") or []):
                    if not isinstance(item, dict):
                        continue
                    uid = str(item.get("upload_id", "")).strip()
                    if not uid or uid in staged_lookup:
                        continue
                    staged = self.server.get_staged_upload(uid, user["id"])
                    if staged is None:
                        self._send_json(
                            HTTPStatus.BAD_REQUEST,
                            {"error": "部分上傳檔案暫存已過期，請重新選擇檔案上傳"},
                        )
                        return
                    staged_lookup[uid] = staged
                    upload_ids_to_pop.append(uid)

            try:
                result = commit_batch_import(
                    conn=conn,
                    main_db_path=self.server.db_path,
                    staged_lookup=staged_lookup,
                    group_specs=groups,
                    imported_by=user["username"],
                )
            except ValueError as exc:
                conn.rollback()
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
                return
            except sqlite3.Error as exc:
                conn.rollback()
                self._send_json(HTTPStatus.BAD_REQUEST, {"error": f"批次寫入資料庫失敗：{exc}"})
                return

        for uid in upload_ids_to_pop:
            self.server.pop_staged_upload(uid)
        self._send_json(HTTPStatus.OK, {"ok": True, **result})

    def _handle_list_backups(self) -> None:
        with self._open_db() as conn:
            if self._require_import_role(conn) is None:
                return
            rows = conn.execute(
                """
                SELECT id, file_sha256, source_filename, sheet_name, target_dataset_id,
                       target_display_name, db_file, inserted_rows, skipped_duplicates,
                       updated_rows, raw_backup_path, db_backup_path, imported_by, created_at
                FROM import_history
                ORDER BY id DESC
                LIMIT 50
                """
            ).fetchall()

        records: List[Dict[str, Any]] = []
        for row in rows:
            item = dict(row)
            raw_exists = False
            db_exists = False
            if item["raw_backup_path"]:
                try:
                    resolve_backup_path(self.server.db_path, item["raw_backup_path"])
                    raw_exists = True
                except (ValueError, FileNotFoundError):
                    raw_exists = False
            if item["db_backup_path"]:
                try:
                    resolve_backup_path(self.server.db_path, item["db_backup_path"])
                    db_exists = True
                except (ValueError, FileNotFoundError):
                    db_exists = False
            item["raw_backup_exists"] = raw_exists
            item["db_backup_exists"] = db_exists
            records.append(item)

        self._send_json(HTTPStatus.OK, {"backups": records})

    def _handle_download_backup(self, query: Dict[str, List[str]]) -> None:
        with self._open_db() as conn:
            if self._require_import_role(conn) is None:
                return

        rel_path = (query.get("path", [""])[0] or "").strip()
        try:
            abs_path = resolve_backup_path(self.server.db_path, rel_path)
        except ValueError as exc:
            self._send_json(HTTPStatus.FORBIDDEN, {"error": str(exc)})
            return
        except FileNotFoundError as exc:
            self._send_json(HTTPStatus.NOT_FOUND, {"error": str(exc)})
            return

        with open(abs_path, "rb") as f:
            content = f.read()
        dl_name = os.path.basename(abs_path)
        encoded_name = quote(dl_name)
        self.send_response(HTTPStatus.OK)
        self._add_security_headers(is_api=True)
        self.send_header("Content-Type", "application/octet-stream")
        self.send_header(
            "Content-Disposition",
            f"attachment; filename=\"{dl_name}\"; filename*=UTF-8''{encoded_name}",
        )
        self.send_header("Content-Length", str(len(content)))
        self.end_headers()
        self.wfile.write(content)

    def _handle_ai_status(self) -> None:
        with self._open_db() as conn:
            user = self._require_auth(conn)
            if user is None:
                return
        status = ai_analyst.get_agy_status()
        try:
            model, label = ai_analyst.resolve_model(user["ai_model"])
        except ValueError:
            model, label = ai_analyst.DEFAULT_AGY_MODEL, ai_analyst.get_model_label()
        status["account_model"] = model
        status["account_model_label"] = label
        self._send_json(HTTPStatus.OK, status)

    def _handle_ai_ask(self) -> None:
        with self._open_db() as conn:
            user = self._require_auth(conn)
            if user is None:
                return

        data, err = self._read_json_body()
        if err is not None or data is None:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": err or "無效請求"})
            return

        dataset_key = str(data.get("dataset", "")).strip()
        question = str(data.get("question", "")).strip()
        model = user["ai_model"]

        try:
            result = ai_analyst.ask_dataset(
                db_path=self.server.db_path,
                dataset_key=dataset_key,
                question=question,
                model=model,
            )
        except ValueError as exc:
            self._send_json(HTTPStatus.BAD_REQUEST, {"error": str(exc)})
            return
        except AgyUnavailableError as exc:
            self._send_json(
                HTTPStatus.SERVICE_UNAVAILABLE,
                {"error": str(exc), "code": "AGY_NOT_FOUND"},
            )
            return
        except AgyAuthRequiredError as exc:
            self._send_json(
                HTTPStatus.SERVICE_UNAVAILABLE,
                {"error": str(exc), "code": "AGY_AUTH_REQUIRED"},
            )
            return
        except subprocess.TimeoutExpired:
            self._send_json(
                HTTPStatus.GATEWAY_TIMEOUT,
                {"error": "AGY 分析逾時，請縮短問題或稍後再試"},
            )
            return
        except AgyExecutionError as exc:
            self._send_json(
                HTTPStatus.BAD_GATEWAY,
                {"error": str(exc), "code": "AGY_EXECUTION_ERROR"},
            )
            return

        self._send_json(HTTPStatus.OK, result)

    def _send_method_not_allowed(self, allow: str) -> None:
        self._send_json(
            HTTPStatus.METHOD_NOT_ALLOWED,
            {"error": "不支援的請求方法"},
            extra_headers=[("Allow", allow)],
        )

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/":
            index_path = os.path.join(STATIC_DIR, "index.html")
            if not os.path.isfile(index_path):
                self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到首頁檔案"})
                return
            self._send_file(index_path, "text/html; charset=utf-8")
            return

        if path.startswith("/static/"):
            self._serve_static(path[len("/static/"):])
            return

        if path == "/api/me":
            self._handle_me()
            return

        if path == "/api/admin/users":
            self._handle_admin_users()
            return

        if path == "/api/products":
            self._handle_products(parse_qs(parsed.query))
            return

        if path == "/api/customers":
            self._handle_customers(parse_qs(parsed.query))
            return

        if path == "/api/datasets":
            self._handle_list_datasets()
            return

        if path == "/api/ai/status":
            self._handle_ai_status()
            return

        if path == "/api/backups":
            self._handle_list_backups()
            return

        if path == "/api/backups/download":
            self._handle_download_backup(parse_qs(parsed.query))
            return

        dataset_id = _extract_dataset_id(path)
        if dataset_id is not None:
            self._handle_query_dataset(dataset_id, parse_qs(parsed.query))
            return

        if path in (
            "/api/login",
            "/api/logout",
            "/api/import/analyze",
            "/api/import/ai-analyze",
            "/api/import/commit",
            "/api/import/batch-plan",
            "/api/import/batch-commit",
            "/api/ai/ask",
        ):
            self._send_method_not_allowed("POST")
            return

        self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到請求的端點"})

    def do_POST(self) -> None:
        path = urlparse(self.path).path

        if path == "/api/register":
            self._handle_register()
            return

        if path == "/api/admin/users":
            self._handle_admin_create_user()
            return

        match = re.fullmatch(r"/api/admin/users/(\d+)/model", path)
        if match:
            self._handle_admin_user_model(int(match.group(1)))
            return

        match = re.fullmatch(r"/api/admin/users/(\d+)/approve", path)
        if match:
            self._handle_admin_approve_user(int(match.group(1)))
            return

        if path == "/api/login":
            self._handle_login()
            return

        if path == "/api/logout":
            self._handle_logout()
            return

        if path == "/api/import/analyze":
            self._handle_import_analyze()
            return

        if path == "/api/import/ai-analyze":
            self._handle_import_ai_analyze()
            return

        if path == "/api/import/commit":
            self._handle_import_commit()
            return

        if path == "/api/import/batch-plan":
            self._handle_import_batch_plan()
            return

        if path == "/api/import/batch-commit":
            self._handle_import_batch_commit()
            return

        if path == "/api/ai/ask":
            self._handle_ai_ask()
            return

        if path in (
            "/api/me",
            "/api/products",
            "/api/customers",
            "/api/datasets",
            "/api/ai/status",
            "/api/backups",
            "/api/backups/download",
        ):
            self._send_method_not_allowed("GET")
            return

        if _extract_dataset_id(path) is not None:
            self._send_method_not_allowed("GET, DELETE")
            return

        self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到請求的端點"})

    def do_PUT(self) -> None:
        path = urlparse(self.path).path
        if path in (
            "/api/me",
            "/api/products",
            "/api/customers",
            "/api/datasets",
            "/api/ai/status",
            "/api/backups",
            "/api/backups/download",
        ):
            self._send_method_not_allowed("GET")
            return
        if _extract_dataset_id(path) is not None:
            self._send_method_not_allowed("GET, DELETE")
            return
        if path in (
            "/api/login",
            "/api/logout",
            "/api/import/analyze",
            "/api/import/ai-analyze",
            "/api/import/commit",
            "/api/import/batch-plan",
            "/api/import/batch-commit",
            "/api/ai/ask",
        ):
            self._send_method_not_allowed("POST")
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到請求的端點"})

    def do_DELETE(self) -> None:
        path = urlparse(self.path).path
        dataset_id = _extract_dataset_id(path)
        if dataset_id is not None:
            self._handle_delete_dataset(dataset_id)
            return
        if path in (
            "/api/me",
            "/api/products",
            "/api/customers",
            "/api/datasets",
            "/api/ai/status",
            "/api/backups",
            "/api/backups/download",
        ):
            self._send_method_not_allowed("GET")
            return
        if path in (
            "/api/login",
            "/api/logout",
            "/api/import/analyze",
            "/api/import/ai-analyze",
            "/api/import/commit",
            "/api/import/batch-plan",
            "/api/import/batch-commit",
            "/api/ai/ask",
        ):
            self._send_method_not_allowed("POST")
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到請求的端點"})

    def do_PATCH(self) -> None:
        path = urlparse(self.path).path
        if path in (
            "/api/me",
            "/api/products",
            "/api/customers",
            "/api/datasets",
            "/api/ai/status",
            "/api/backups",
            "/api/backups/download",
        ):
            self._send_method_not_allowed("GET")
            return
        if _extract_dataset_id(path) is not None:
            self._send_method_not_allowed("GET, DELETE")
            return
        if path in (
            "/api/login",
            "/api/logout",
            "/api/import/analyze",
            "/api/import/ai-analyze",
            "/api/import/commit",
            "/api/import/batch-plan",
            "/api/import/batch-commit",
            "/api/ai/ask",
        ):
            self._send_method_not_allowed("POST")
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"error": "找不到請求的端點"})


def create_server(host: str, port: int, db_path: str) -> PortalHTTPServer:
    """Create and configure the multi-threaded HTTP server, auto-initializing SQLite if missing."""
    init_db(db_path=db_path, reset=False)
    return PortalHTTPServer((host, port), PortalRequestHandler, db_path=db_path)


def main() -> None:
    parser = argparse.ArgumentParser(description="Start the SQLite web query & import portal.")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1).")
    parser.add_argument("--port", type=int, default=8080, help="Bind port (default: 8080).")
    parser.add_argument("--db", default=DEFAULT_DB_PATH, help="SQLite database path.")
    args = parser.parse_args()

    server = create_server(args.host, args.port, args.db)
    print(f"SQLite 查詢系統已啟動：http://{args.host}:{args.port} (資料庫: {args.db})")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n伺服器已停止。")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
