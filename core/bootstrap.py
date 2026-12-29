# -*- coding: utf-8 -*-
"""Подготовка окружения объединённого приложения (пути, sys.path, БД).

Вызывается из ``main.py`` и из тестов главного окна до импорта вкладок
проектов A/B/C.
"""

import os
import sys


def _configure_qt_plugins():
    # type: () -> None
    """Найти Qt-плагины рядом с PyQt5.

    Встраиваемый Python не всегда находит ``platforms/qwindows.dll`` сам,
    особенно если колесо PyQt5 разложено вручную. Явный путь решает это
    и для обычного запуска, и для будущей сборки.
    """
    try:
        import PyQt5
    except ImportError:
        return
    root = os.path.dirname(os.path.abspath(PyQt5.__file__))
    for subdir in ("Qt", "Qt5"):
        plugins = os.path.join(root, subdir, "plugins")
        if os.path.isdir(plugins):
            os.environ.setdefault(
                "QT_PLUGIN_PATH", plugins
            )
            os.environ.setdefault(
                "QT_QPA_PLATFORM_PLUGIN_PATH", os.path.join(plugins, "platforms")
            )
            return


def repo_root():
    # type: () -> str
    return os.path.realpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), os.pardir))


def source_root(name):
    # type: (str) -> str
    return os.path.join(repo_root(), "sources", name)


def configure_unified_app():
    # type: () -> str
    """Настраивает корень проекта, единую БД и пути импорта разделов."""
    root = os.environ.get("UCHET_ROOT") or repo_root()
    os.environ["UCHET_ROOT"] = root
    os.environ["UCHET_UNIFIED_DB"] = "1"
    _configure_qt_plugins()

    from core import paths as core_paths
    from core import db as core_db

    core_paths.set_project_root(root)
    core_paths.ensure_dirs()
    # Восстановление из копии применяется до открытия базы и соединений.
    try:
        from core import backup as core_backup

        core_backup.apply_pending_restore()
    except Exception:
        pass
    core_db.init_db()

    db_file = core_db.db_path()
    os.environ["JOURNAL_DB_PATH"] = db_file

    a_root = source_root("A_zhurnaly_gsm")
    b_root = source_root("B_shiny_akb")
    c_root = source_root("C_uchet_at")

    if root not in sys.path:
        sys.path.insert(0, root)
    for path in (a_root, os.path.join(a_root, "vendor"), b_root, c_root):
        if path not in sys.path:
            sys.path.append(path)

    # Проект C: шаблоны и data/import относительно своего каталога.
    try:
        from fleet.db import set_project_root as fleet_set_root
    except ImportError:
        fleet_set_root = None
    if fleet_set_root is not None:
        fleet_set_root(c_root)

    try:
        from app.database import init_db as tire_init_db
    except ImportError:
        tire_init_db = None
    if tire_init_db is not None:
        tire_init_db()

    from core.adapters import register_all

    register_all()

    return root
