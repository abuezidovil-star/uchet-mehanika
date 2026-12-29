# -*- coding: utf-8 -*-
"""Журнал действий пользователя в таблице ``app_actions``: кто, что, когда.

Аудит (V-05, V-07) показал: истории две, обе в ``history.json`` с одинаковым
именем и несовместимым форматом, запись неатомарна
(``C_uchet_at/fleet/db.py:168``), битый файл молча обнуляет историю
(``:153-160``), размер не ограничен и файл целиком перечитывается перед каждой
записью, а **пользователь нигде не фиксируется** — только ``action``/``detail``.
Здесь история переехала в SQLite: атомарность, блокировки и рост файла
решаются самой базой, а в каждой записи есть имя пользователя и роль.

Python 3.8, только стандартная библиотека.
"""

import sqlite3
import threading
from typing import Any, Dict, List, Optional

from . import db as core_db
from . import log as core_log

__all__ = [
    "current_role",
    "current_user",
    "list_actions",
    "log_action",
    "purge_actions",
    "set_current_user",
]


_session_lock = threading.RLock()
_session = {"user": "", "role": "пользователь"}


def set_current_user(user, role="пользователь"):
    # type: (str, str) -> None
    """Запоминает, от чьего имени выполняются действия."""
    with _session_lock:
        _session["user"] = str(user or "")
        _session["role"] = str(role or "пользователь")


def current_user():
    # type: () -> str
    with _session_lock:
        return _session["user"]


def current_role():
    # type: () -> str
    with _session_lock:
        return _session["role"]


def log_action(
    conn,
    action,
    target="",
    detail="",
    section="",
    ok=True,
    user=None,
    role=None,
):
    # type: (sqlite3.Connection, str, str, str, str, bool, Optional[str], Optional[str]) -> int
    """Записывает действие в ``app_actions`` и возвращает его id.

    Запись не должна ронять уже выполненную операцию (в C ``log_action``
    вызывался **после** ``commit`` и его падение выглядело как ошибка успешного
    действия), поэтому ошибки записи уходят в журнал приложения и возвращается 0.
    """
    try:
        cursor = conn.execute(
            "INSERT INTO app_actions (user, role, section, action, target, detail, ok) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            (
                str(current_user() if user is None else user),
                str(current_role() if role is None else role),
                str(section or ""),
                str(action),
                str(target or ""),
                str(detail or ""),
                1 if ok else 0,
            ),
        )
        return int(cursor.lastrowid or 0)
    except sqlite3.Error as exc:
        core_log.get_logger("actions").error(
            "Не удалось записать действие «%s»: %s", action, exc
        )
        return 0


def list_actions(conn, limit=200, action=None, user=None, since=None):
    # type: (sqlite3.Connection, int, Optional[str], Optional[str], Optional[str]) -> List[Dict[str, Any]]
    """Последние записи журнала (свежие первыми). Все условия параметризованы."""
    sql = [
        "SELECT id, created_at, user, role, section, action, target, detail, ok",
        "FROM app_actions",
    ]
    where = []  # type: List[str]
    params = []  # type: List[Any]
    if action:
        where.append("action = ?")
        params.append(str(action))
    if user:
        where.append("user = ?")
        params.append(str(user))
    if since:
        where.append("created_at >= ?")
        params.append(str(since))
    if where:
        sql.append("WHERE " + " AND ".join(where))
    sql.append("ORDER BY id DESC LIMIT ?")
    params.append(int(limit))
    rows = conn.execute(" ".join(sql), tuple(params)).fetchall()
    return [dict(row) for row in rows]


def purge_actions(conn, keep_days=365, keep_rows=50000):
    # type: (sqlite3.Connection, int, int) -> int
    """Чистит старые записи. Возвращает число удалённых строк."""
    deleted = conn.execute(
        "DELETE FROM app_actions WHERE created_at < datetime('now', ?)",
        ("-%d days" % int(keep_days),),
    ).rowcount or 0
    deleted += (
        conn.execute(
            "DELETE FROM app_actions WHERE id NOT IN ("
            "SELECT id FROM app_actions ORDER BY id DESC LIMIT ?)",
            (int(keep_rows),),
        ).rowcount
        or 0
    )
    return int(deleted)


def last_action(conn):
    # type: (sqlite3.Connection) -> Optional[Dict[str, Any]]
    rows = list_actions(conn, limit=1)
    return rows[0] if rows else None


def log_and_commit(conn, action, **kwargs):
    # type: (sqlite3.Connection, str, **Any) -> int
    """Запись действия в собственной транзакции (для вызовов вне общей)."""
    with core_db.transaction(conn):
        return log_action(conn, action, **kwargs)
