# -*- coding: utf-8 -*-
"""Тема оформления и настройки интерфейса, хранятся в ``app_state``.

Сам внешний вид (QSS, палитры, шрифты) делает модуль ``ui/`` — здесь только
хранение выбора пользователя и общих параметров окна, чтобы у всех четырёх
вкладок был один источник правды вместо трёх хранилищ настроек
(``meta`` в A, ``settings`` в B, ``data/settings.json`` в C).

Ключи в ``app_state`` имеют префикс ``ui.``.

Python 3.8, только стандартная библиотека.
"""

import sqlite3
from typing import Any, Dict, Optional

from . import db as core_db

__all__ = [
    "DEFAULTS",
    "THEMES",
    "get_setting",
    "get_theme",
    "reset_settings",
    "set_setting",
    "set_theme",
    "settings",
]


PREFIX = "ui."

#: Доступные темы. Значения — то, что читает модуль ``ui``.
THEMES = ("light", "dark")

DEFAULTS = {
    "theme": "light",
    "font_family": "Segoe UI",
    "font_size": "10",
    "table_row_height": "24",
    "high_dpi": "1",
    "window_geometry": "",
    "window_state": "",
    "last_tab": "0",
}


def _key(name):
    # type: (str) -> str
    return PREFIX + str(name)


def get_setting(conn, name, default=None):
    # type: (sqlite3.Connection, str, Optional[str]) -> Optional[str]
    """Значение настройки интерфейса; по умолчанию — из :data:`DEFAULTS`."""
    fallback = DEFAULTS.get(name, "") if default is None else default
    return core_db.get_state(conn, _key(name), fallback)


def set_setting(conn, name, value):
    # type: (sqlite3.Connection, str, Any) -> None
    core_db.set_state(conn, _key(name), value)


def settings(conn):
    # type: (sqlite3.Connection) -> Dict[str, Optional[str]]
    """Все настройки интерфейса с подставленными значениями по умолчанию."""
    stored = core_db.state_items(conn, PREFIX)
    result = dict(DEFAULTS)
    for key, value in stored.items():
        result[key[len(PREFIX):]] = value
    return result


def get_theme(conn):
    # type: (sqlite3.Connection) -> str
    """Текущая тема; неизвестное значение приводится к ``light``."""
    value = get_setting(conn, "theme", DEFAULTS["theme"])
    return value if value in THEMES else DEFAULTS["theme"]


def set_theme(conn, name):
    # type: (sqlite3.Connection, str) -> str
    """Сохраняет выбранную тему.

    :raises ValueError: если темы с таким именем нет.
    """
    if name not in THEMES:
        raise ValueError(
            "Неизвестная тема «%s». Доступны: %s." % (name, ", ".join(THEMES))
        )
    set_setting(conn, "theme", name)
    return name


def toggle_theme(conn):
    # type: (sqlite3.Connection) -> str
    """Переключает светлую и тёмную тему."""
    current = get_theme(conn)
    return set_theme(conn, "dark" if current == "light" else "light")


def reset_settings(conn):
    # type: (sqlite3.Connection) -> None
    """Возвращает настройки интерфейса к значениям по умолчанию."""
    for key in list(core_db.state_items(conn, PREFIX)):
        core_db.delete_state(conn, key)
