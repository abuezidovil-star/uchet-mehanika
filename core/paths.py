# -*- coding: utf-8 -*-
"""Корень проекта, безопасные пути и лимиты на входные файлы.

Аудит (docs/conflicts.md, V-02) зафиксировал: проверок путей нет почти нигде,
``pipeline.py:54-85`` в проекте D удаляет всё содержимое каталога, вычисленного
относительно расположения модуля, а лимит 20 МБ на `.xlsx` есть только в
веб-ветке проекта A (`server.py:247`). Здесь эти правила собраны в одном месте:

* любой путь, пришедший извне, приводится к ``os.path.realpath`` и проверяется
  на принадлежность корню проекта (``resolve_inside``);
* размер входного `.xlsx` ограничен 20 МБ (``MAX_XLSX_BYTES``).

Python 3.8, только стандартная библиотека.
"""

import os
import sys
from typing import Optional

__all__ = [
    "MAX_XLSX_BYTES",
    "PathError",
    "auto_backup_dir",
    "backup_dir",
    "data_dir",
    "ensure_dirs",
    "daily_backup_dir",
    "is_inside",
    "project_root",
    "resolve_inside",
    "runtime_dir",
    "set_project_root",
    "vendor_dir",
    "wheels_dir",
]


#: Лимит размера входного `.xlsx` — как в `A_zhurnaly_gsm/server.py:247`.
MAX_XLSX_BYTES = 20 * 1024 * 1024

_ROOT = None  # type: Optional[str]


class PathError(ValueError):
    """Путь ведёт наружу корня проекта или не может быть использован."""


def _default_root():
    # type: () -> str
    if getattr(sys, "frozen", False):
        return os.path.realpath(os.path.dirname(sys.executable))
    return os.path.realpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), os.pardir))


def set_project_root(path):
    # type: (Optional[str]) -> None
    """Подменяет корень проекта (нужно тестам и переносимой сборке).

    Повторяет механизм ``fleet.db.set_project_root`` из проекта C, без которого
    26 его тестов начнут работать по живой базе.
    """
    global _ROOT
    _ROOT = None if path is None else os.path.realpath(str(path))


def project_root():
    # type: () -> str
    """Абсолютный (realpath) корень проекта."""
    if _ROOT is not None:
        return _ROOT
    env = os.environ.get("UCHET_ROOT")
    if env:
        return os.path.realpath(env)
    return _default_root()


def _subdir(*parts):
    # type: (*str) -> str
    return os.path.join(project_root(), *parts)


def data_dir():
    # type: () -> str
    return _subdir("data")


def runtime_dir():
    # type: () -> str
    return _subdir("runtime")


def backup_dir():
    # type: () -> str
    return _subdir("backup")


def auto_backup_dir():
    # type: () -> str
    return _subdir("backup", "auto")


def daily_backup_dir():
    # type: () -> str
    return _subdir("backup", "daily")


def vendor_dir():
    # type: () -> str
    return _subdir("vendor")


def _dir_has_wheel(folder):
    # type: (str) -> bool
    if not os.path.isdir(folder):
        return False
    for name in os.listdir(folder):
        if name.lower().endswith(".whl"):
            return True
    return False


def wheels_dir():
    # type: () -> str
    """Каталог wheel-файлов.

    Портативный комплект кладёт их в ``vendor/wheels/win_amd64`` (и, если
    появятся, ``win32``). Плоский ``vendor/wheels/*.whl`` тоже подходит.
    ``pip --find-links`` подкаталоги сам не обходит, поэтому путь должен
    указывать сразу на папку с файлами.
    """
    root = _subdir("vendor", "wheels")
    if _dir_has_wheel(root):
        return root
    if os.name == "nt":
        arch = "win_amd64" if sys.maxsize > 2 ** 32 else "win32"
    else:
        arch = "win_amd64"
    nested = os.path.join(root, arch)
    if os.path.isdir(nested):
        return nested
    return root


def ensure_dirs():
    # type: () -> None
    """Создаёт рабочие каталоги, если их нет."""
    for path in (
        data_dir(),
        runtime_dir(),
        backup_dir(),
        auto_backup_dir(),
        daily_backup_dir(),
    ):
        if not os.path.isdir(path):
            os.makedirs(path)


def is_inside(path, root=None):
    # type: (str, Optional[str]) -> bool
    """True, если ``path`` (после realpath) лежит внутри ``root``."""
    base = os.path.realpath(root) if root else project_root()
    target = os.path.realpath(str(path))
    if target == base:
        return True
    return target.startswith(base + os.sep)


def resolve_inside(path, root=None):
    # type: (str, Optional[str]) -> str
    """Приводит путь к realpath и требует, чтобы он был внутри корня.

    :raises PathError: если путь пустой или ведёт наружу корня проекта.
    """
    if path is None or str(path).strip() == "":
        raise PathError("Пустой путь.")
    base = os.path.realpath(root) if root else project_root()
    target = os.path.realpath(str(path))
    if not is_inside(target, base):
        raise PathError(
            "Путь «%s» находится вне рабочего каталога программы «%s»." % (target, base)
        )
    return target


def file_size(path):
    # type: (str) -> int
    """Размер файла в байтах; 0, если файла нет."""
    try:
        return os.path.getsize(str(path))
    except OSError:
        return 0
