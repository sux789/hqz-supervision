# -*- coding: utf-8 -*-
"""统一账号：复用 forest-data 的用户体系（共享 secret_key + forest_web.db）。

森林门户 https://forest.bibook.top/forest/login 是唯一登录入口；本应用不再自建账号。

三条只读原则（hqz-survey / hqz-exp-survey 踩坑固化，改前必读）：

1. **不写 session**。本应用任何一次 session 写入都会按 SESSION_COOKIE_PATH 落一条同名
   cookie。若写成 Path=/supervision，登出时 forest-data 只清 Path=/ 那条，前缀那条仍在，
   浏览器"最长路径优先" → 登出不掉、换账号仍是前一个人（hqz-survey 2026-08-24 修复，见其 H9）。
   所以这里只读不写，并在响应里清历史残留。
2. **身份只认 session["user_id"]**，其余字段每次现查库：改角色、停用、账号过期立即生效。
3. **跳转只用 request.script_root**：网关已剥前缀并设 SCRIPT_NAME，硬编码 "/" 会跳回
   gateway 首页（/supervision 内所有页面都会丢）。

配置由 create_app 注入（测试可直接覆盖）：
    FOREST_DB          forest_web.db 路径
    SECRET_KEY         forest-data 的 .secret_key 内容（同域共享 cookie 的前提）
"""

import os
import sqlite3
import uuid
from datetime import date
from functools import wraps
from pathlib import Path

from flask import current_app, jsonify, redirect, request, session

LOGIN_PATH = "/forest/login"
LOGOUT_PATH = "/forest/logout"

# 服务器与本地开发的查找顺序；环境变量优先级最高
_SECRET_CANDIDATES = (
    "/home/www/bibook_deploy/apps/forest-data/web/.secret_key",
    "/Users/sux/Desktop/forest-data/web/.secret_key",
)
_DB_CANDIDATES = (
    "/home/www/bibook_deploy/apps/forest-data/web/forest_web.db",
    "/Users/sux/Desktop/forest-data/web/forest_web.db",
)


def _first_existing(env_key, candidates):
    env = (os.environ.get(env_key) or "").strip()
    if env and Path(env).exists():
        return Path(env)
    for item in candidates:
        path = Path(item)
        if path.exists():
            return path
    return None


def forest_settings(instance_path):
    """→ (secret_key, forest_db_path 或 "")。

    找不到 forest-data 的 .secret_key 时退回本实例文件（仅本地无 forest-data 时成立）；
    线上走到这条分支会导致所有登录态失效，所以 deploy.sh 部署前会预检。
    """
    key_path = _first_existing("SUP_FOREST_SECRET", _SECRET_CANDIDATES)
    if key_path is not None:
        secret = key_path.read_text(encoding="utf-8").strip()
    else:
        secret = os.environ.get("SUP_SECRET_KEY") or ""
        if not secret:
            fallback = Path(instance_path) / ".local_secret_key"
            if fallback.exists():
                secret = fallback.read_text(encoding="utf-8").strip()
            else:
                secret = uuid.uuid4().hex
                fallback.parent.mkdir(parents=True, exist_ok=True)
                fallback.write_text(secret, encoding="utf-8")
    db_path = _first_existing("SUP_FOREST_DB", _DB_CANDIDATES)
    return secret, (str(db_path) if db_path else "")


def _forest_db():
    return (current_app.config.get("FOREST_DB") or "").strip()


def _row_to_user(row):
    keys = set(row.keys())
    admin = bool(row["is_admin"]) if "is_admin" in keys else False
    username = row["username"]
    return {
        "id": row["id"],
        "username": username,
        "display_name": (row["display_name"] if "display_name" in keys else "") or username,
        "is_admin": 1 if admin else 0,
        "role": "admin" if admin else "user",
    }


def _local_dev_user():
    """本地调试免登录（仅在 create_app 注入 LOCAL_DEV_USER 时生效；线上不设）。"""
    name = (current_app.config.get("LOCAL_DEV_USER") or "").strip()
    if not name:
        return None
    return {"id": 0, "username": name, "display_name": name,
            "is_admin": 1, "role": "admin"}


def current_user():
    """→ dict 或 None。未登录 / 账号停用 / 账号过期 / 用户库不可用，一律 None。"""
    dev = _local_dev_user()
    if dev is not None:
        return dev
    uid = session.get("user_id")
    if not uid:
        return None
    db_path = _forest_db()
    if not db_path:
        current_app.logger.error("FOREST_DB 未配置，无法校验登录态")
        return None
    try:
        conn = sqlite3.connect(db_path, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        try:
            row = conn.execute(
                "SELECT * FROM users WHERE id=? AND is_active=1", (uid,)
            ).fetchone()
        finally:
            conn.close()
    except sqlite3.Error as error:
        current_app.logger.error("读取 forest_web.db 失败：%s", error)
        return None
    if row is None:
        return None
    expires = row["expires_at"] if "expires_at" in set(row.keys()) else None
    if expires and str(expires)[:10] < date.today().isoformat():
        return None
    return _row_to_user(row)


def is_admin(user):
    return bool(user) and bool(user["is_admin"])


def list_users():
    """→ [(username, role)]，供「人员」类下拉选项使用。库不可用时返回 []。"""
    dev = _local_dev_user()
    if dev is not None:
        return [(dev["username"], "admin")]
    db_path = _forest_db()
    if not db_path:
        return []
    try:
        conn = sqlite3.connect(db_path, check_same_thread=False)
        conn.row_factory = sqlite3.Row
        try:
            rows = conn.execute(
                "SELECT username, is_admin FROM users WHERE is_active=1"
                " ORDER BY is_admin DESC, username"
            ).fetchall()
        finally:
            conn.close()
    except sqlite3.Error as error:
        current_app.logger.error("读取 forest_web.db 用户列表失败：%s", error)
        return []
    return [(r["username"], "admin" if r["is_admin"] else "user") for r in rows]


def login_url(next_path=""):
    """→ /forest/login?next=…。next 必须是站内绝对路径（含 SCRIPT_NAME）。"""
    target = next_path or (request.script_root or "") + "/"
    return f"{LOGIN_PATH}?next={target}"


def logout_url():
    return LOGOUT_PATH


def _wants_json():
    """/api/* 与 /admin/api/* 统一回 JSON（302 会让 fetch 拿到 HTML）。"""
    path = request.path or ""
    return path.startswith("/api/") or path.startswith("/admin/api/")


def _current_path():
    return (request.script_root or "") + (request.path or "/")


def login_required(view):
    @wraps(view)
    def wrapper(*args, **kwargs):
        if current_user() is None:
            if _wants_json():
                return jsonify(error="请先登录", login_url=login_url()), 401
            return redirect(login_url(_current_path()))
        return view(*args, **kwargs)

    return wrapper


def admin_required(view):
    @wraps(view)
    def wrapper(*args, **kwargs):
        user = current_user()
        if user is None:
            if _wants_json():
                return jsonify(error="请先登录", login_url=login_url()), 401
            return redirect(login_url(_current_path()))
        if not user["is_admin"]:
            if _wants_json():
                return jsonify(error="需要管理员权限"), 403
            return redirect((request.script_root or "") + "/")
        return view(*args, **kwargs)

    return wrapper
