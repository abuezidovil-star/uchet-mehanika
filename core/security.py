# -*- coding: utf-8 -*-
"""Пароли: администратор и защита опасных операций.

Аудит (docs/conflicts.md, V-14) зафиксировал: защиты нет ни в одной из четырёх
программ — греп по `пароль|password|passwd` даёт ноль совпадений, а веб-часть
проекта A удаляет месяц запросом ``DELETE /api/uploads/<id>`` вообще без
проверки (`A_zhurnaly_gsm/server.py`). Здесь появляются два пароля:

* **административный** — с паролем по умолчанию ``admin``; администратор может
  в любой момент сбросить пароль на опасные операции и сменить свой;
* **на опасные операции** — очистка базы, удаление месяца и прочее из
  :data:`DANGEROUS_OPERATIONS`.

Пароли хранятся только хешем: ``pbkdf2_sha256$итерации$соль$хеш``. Открытого
пароля в базе нет нигде, сравнение — через ``hmac.compare_digest``.

Python 3.8, только стандартная библиотека.
"""

import binascii
import hashlib
import hmac
import os
import sqlite3
from typing import Dict, Optional, Tuple

from . import actions as core_actions
from . import db as core_db

__all__ = [
    "AccessDenied",
    "DANGEROUS_OPERATIONS",
    "DEFAULT_ADMIN_PASSWORD",
    "check_admin_password",
    "check_operation_password",
    "clear_operation_password",
    "hash_password",
    "is_admin_password_default",
    "operation_password_required",
    "require_admin",
    "require_operation_password",
    "reset_operation_password",
    "set_admin_password",
    "set_operation_password",
    "status",
    "verify_password",
]


#: Пароль администратора при первом запуске — так решил пользователь.
DEFAULT_ADMIN_PASSWORD = "admin"

#: Операции, требующие пароля.
DANGEROUS_OPERATIONS = (
    "очистка базы",
    "удаление месяца",
    "удаление техники",
    "удаление водителя",
    "сброс справочников",
    "восстановление из копии",
)

ADMIN_KEY = "security.admin_password"
OPERATION_KEY = "security.operation_password"

_ALGORITHM = "pbkdf2_sha256"
_ITERATIONS = 120000
_SALT_BYTES = 16


class AccessDenied(PermissionError):
    """Пароль не подошёл или операция требует прав администратора."""


def hash_password(password, salt=None, iterations=_ITERATIONS):
    # type: (str, Optional[bytes], int) -> str
    """Возвращает строку ``pbkdf2_sha256$итерации$соль$хеш``.

    Пустой пароль не хешируется: пустое значение означает «пароль не задан»,
    и для этого есть отдельное состояние, а не хеш от пустой строки.
    """
    text = "" if password is None else str(password)
    if text == "":
        raise ValueError("Пустой пароль задать нельзя.")
    if salt is None:
        salt = os.urandom(_SALT_BYTES)
    digest = hashlib.pbkdf2_hmac("sha256", text.encode("utf-8"), salt, int(iterations))
    return "%s$%d$%s$%s" % (
        _ALGORITHM,
        int(iterations),
        binascii.hexlify(salt).decode("ascii"),
        binascii.hexlify(digest).decode("ascii"),
    )


def _split(encoded):
    # type: (str) -> Optional[Tuple[int, bytes, bytes]]
    parts = str(encoded or "").split("$")
    if len(parts) != 4 or parts[0] != _ALGORITHM:
        return None
    try:
        iterations = int(parts[1])
        salt = binascii.unhexlify(parts[2].encode("ascii"))
        digest = binascii.unhexlify(parts[3].encode("ascii"))
    except (ValueError, binascii.Error):
        return None
    if iterations <= 0 or not salt or not digest:
        return None
    return iterations, salt, digest


def verify_password(encoded, password):
    # type: (Optional[str], str) -> bool
    """Сверяет пароль с сохранённым хешем.

    Битый или пустой хеш трактуется как «не совпало»: молча пропустить вход
    при испорченной записи в базе хуже, чем потребовать сброс через админа.
    """
    parsed = _split(encoded)
    if parsed is None:
        return False
    iterations, salt, digest = parsed
    text = "" if password is None else str(password)
    if text == "":
        return False
    candidate = hashlib.pbkdf2_hmac("sha256", text.encode("utf-8"), salt, iterations)
    return hmac.compare_digest(candidate, digest)


def _stored(conn, key):
    # type: (sqlite3.Connection, str) -> str
    return str(core_db.get_state(conn, key, "") or "")


def _admin_hash(conn):
    # type: (sqlite3.Connection) -> str
    """Хеш админского пароля; при первом запуске — от значения по умолчанию."""
    stored = _stored(conn, ADMIN_KEY)
    if stored:
        return stored
    encoded = hash_password(DEFAULT_ADMIN_PASSWORD)
    core_db.set_state(conn, ADMIN_KEY, encoded)
    return encoded


def is_admin_password_default(conn):
    # type: (sqlite3.Connection) -> bool
    """True, если админский пароль всё ещё ``admin``.

    Нужно, чтобы интерфейс мог напомнить о смене пароля перед выдачей
    программы на рабочие машины.
    """
    return verify_password(_admin_hash(conn), DEFAULT_ADMIN_PASSWORD)


def check_admin_password(conn, password):
    # type: (sqlite3.Connection, str) -> bool
    """Проверяет админский пароль и пишет попытку в журнал действий."""
    ok = verify_password(_admin_hash(conn), password)
    core_actions.log_action(
        conn,
        "вход администратора",
        detail="успешно" if ok else "неверный пароль",
        ok=ok,
    )
    return ok


def require_admin(conn, password):
    # type: (sqlite3.Connection, str) -> None
    """:raises AccessDenied: если админский пароль не подошёл."""
    if not check_admin_password(conn, password):
        raise AccessDenied("Неверный пароль администратора.")


def set_admin_password(conn, new_password, current_password=None):
    # type: (sqlite3.Connection, str, Optional[str]) -> None
    """Меняет админский пароль.

    ``current_password`` можно не передавать только пока пароль остался
    значением по умолчанию — иначе смена требует подтверждения текущим.
    """
    if current_password is None:
        if not is_admin_password_default(conn):
            raise AccessDenied("Смена пароля требует текущий пароль администратора.")
    else:
        require_admin(conn, current_password)
    core_db.set_state(conn, ADMIN_KEY, hash_password(new_password))
    core_actions.log_action(conn, "смена пароля администратора")


def operation_password_required(conn):
    # type: (sqlite3.Connection) -> bool
    """True, если на опасные операции задан пароль."""
    return bool(_stored(conn, OPERATION_KEY))


def set_operation_password(conn, password, admin_password=None):
    # type: (sqlite3.Connection, str, Optional[str]) -> None
    """Задаёт пароль на опасные операции.

    Если пароль уже был задан, поменять его может только администратор.
    """
    if operation_password_required(conn):
        if admin_password is None:
            raise AccessDenied("Смену пароля на опасные операции подтверждает администратор.")
        require_admin(conn, admin_password)
    core_db.set_state(conn, OPERATION_KEY, hash_password(password))
    core_actions.log_action(conn, "установка пароля на опасные операции")


def clear_operation_password(conn, admin_password):
    # type: (sqlite3.Connection, str) -> None
    """Снимает пароль с опасных операций (только администратор)."""
    require_admin(conn, admin_password)
    core_db.delete_state(conn, OPERATION_KEY)
    core_actions.log_action(conn, "снятие пароля на опасные операции")


def reset_operation_password(conn, admin_password, new_password=None):
    # type: (sqlite3.Connection, str, Optional[str]) -> None
    """Сброс пароля на опасные операции администратором.

    Это та самая кнопка «Админ», которой пользователь просил в любой момент
    сбросить пароль: без ``new_password`` пароль снимается совсем, с ним —
    заменяется на новый.
    """
    require_admin(conn, admin_password)
    if new_password is None or str(new_password) == "":
        core_db.delete_state(conn, OPERATION_KEY)
        core_actions.log_action(conn, "сброс пароля на опасные операции", detail="пароль снят")
        return
    core_db.set_state(conn, OPERATION_KEY, hash_password(new_password))
    core_actions.log_action(conn, "сброс пароля на опасные операции", detail="задан новый пароль")


def check_operation_password(conn, password, operation=None):
    # type: (sqlite3.Connection, Optional[str], Optional[str]) -> bool
    """Проверяет пароль на опасную операцию.

    Админский пароль тоже подходит: администратор не должен оставаться
    заблокированным, если пароль операций забыт. Если пароль не задан,
    операция разрешена.
    """
    if not operation_password_required(conn):
        return True
    ok = verify_password(_stored(conn, OPERATION_KEY), password)
    if not ok:
        ok = verify_password(_admin_hash(conn), password)
    core_actions.log_action(
        conn,
        "проверка пароля на опасную операцию",
        target=operation,
        detail="успешно" if ok else "неверный пароль",
        ok=ok,
    )
    return ok


def require_operation_password(conn, password, operation):
    # type: (sqlite3.Connection, Optional[str], str) -> None
    """:raises AccessDenied: если пароль на опасную операцию не подошёл."""
    if not check_operation_password(conn, password, operation):
        raise AccessDenied("Неверный пароль. Операция «%s» отменена." % operation)


def status(conn):
    # type: (sqlite3.Connection) -> Dict[str, bool]
    """Состояние паролей для админ-панели и статус-бара."""
    return {
        "admin_password_is_default": is_admin_password_default(conn),
        "operation_password_set": operation_password_required(conn),
    }
