"""Пути к данным рядом с программой (или рядом с .exe)."""

from __future__ import annotations

import os
import sys
from pathlib import Path


def app_dir() -> Path:
    """Каталог программы: рядом с .exe при сборке PyInstaller, иначе корень проекта."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def db_path() -> Path:
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        root = os.environ.get("UCHET_ROOT")
        if root:
            import sys

            if root not in sys.path:
                sys.path.insert(0, root)
        from core import db as core_db

        return Path(core_db.db_path())
    return app_dir() / "data.db"


def backup_dir() -> Path:
    path = app_dir() / "backups"
    path.mkdir(parents=True, exist_ok=True)
    return path
