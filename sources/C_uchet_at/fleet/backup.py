"""Резервная копия базы раз в неделю. Папку можно указать на флешке."""

from __future__ import annotations

import shutil
from datetime import datetime, timedelta
from pathlib import Path

from fleet.db import db_path, load_settings, log_action, project_root


def backup_directory() -> Path:
    raw = str(load_settings().get("backup_dir") or "").strip()
    if raw:
        path = Path(raw)
        try:
            path.mkdir(parents=True, exist_ok=True)
            return path
        except OSError:
            pass
    fallback = project_root() / "backup"
    fallback.mkdir(parents=True, exist_ok=True)
    return fallback


def latest_backup(folder: Path | None = None) -> Path | None:
    folder = folder or backup_directory()
    files = [path for path in folder.glob("fleet_*.db") if path.is_file()]
    if not files:
        return None
    return max(files, key=lambda path: path.stat().st_mtime)


def create_backup(dest: Path | None = None) -> Path:
    source = db_path()
    if not source.exists():
        raise FileNotFoundError("База data/fleet.db ещё не создана.")
    folder = dest or backup_directory()
    folder.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y-%m-%d")
    target = folder / f"fleet_{stamp}.db"
    if target.exists():
        stamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
        target = folder / f"fleet_{stamp}.db"
    shutil.copy2(source, target)
    log_action("backup", str(target))
    return target


def maybe_weekly_backup() -> Path | None:
    folder = backup_directory()
    latest = latest_backup(folder)
    if latest is not None:
        age = datetime.now() - datetime.fromtimestamp(latest.stat().st_mtime)
        if age < timedelta(days=7):
            return None
    if not db_path().exists():
        return None
    return create_backup(folder)
