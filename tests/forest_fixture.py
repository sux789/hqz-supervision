# -*- coding: utf-8 -*-
"""统一账号测试夹具（v0.56）：最小 forest_web.db + 模拟 forest-data 登录。

测试不碰真实的 forest_web.db，也不写本应用 session：
- `forest_db()` 建一个只含鉴权列的临时库（进程内复用）；
- `config()` 给 create_app(test_config=...)；
- `login(cli, username)` 按 forest-data 的方式**只写 session["user_id"]**。

返回的 'session' 只是给老测试的 headers 占位（服务端已不认 X-Sup-Token）。
"""
import sqlite3
import tempfile
from pathlib import Path

# (id, username, display_name, is_admin, is_active, expires_at)
USERS = [
    (1, '雷华雄', '管理员', 1, 1, None),
    (2, '何明星', '调查员', 0, 1, None),
]

_DB = None


def forest_db():
    global _DB
    if _DB is None:
        root = Path(tempfile.mkdtemp(prefix='sup-forest-'))
        path = root / 'forest_web.db'
        conn = sqlite3.connect(path)
        conn.executescript('''
            CREATE TABLE users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL DEFAULT '',
                salt TEXT NOT NULL DEFAULT '',
                display_name TEXT,
                is_admin INTEGER NOT NULL DEFAULT 0,
                is_active INTEGER NOT NULL DEFAULT 1,
                expires_at TEXT,
                created_at TEXT
            );
        ''')
        conn.executemany(
            "INSERT INTO users(id,username,display_name,is_admin,is_active,expires_at)"
            " VALUES(?,?,?,?,?,?)", USERS)
        conn.commit()
        conn.close()
        _DB = path
    return str(_DB)


def config():
    return {'TESTING': True, 'SECRET_KEY': 'test-secret', 'FOREST_DB': forest_db()}


def user_id(username):
    return next(u[0] for u in USERS if u[1] == username)


def login(cli, username):
    """模拟 forest-data 登录成功写入的 session（本应用只读不改）。"""
    with cli.session_transaction() as sess:
        sess['user_id'] = user_id(username)


def logout(cli):
    with cli.session_transaction() as sess:
        sess.clear()
