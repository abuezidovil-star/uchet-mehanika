# -*- coding: utf-8 -*-
"""Участки машин и начальная раскладка реестра."""

from __future__ import annotations

import re

from core import db as core_db
from core import norm

DEFAULT_SECTIONS = ("Офис", "Участок 1", "Участок 2")

#: Первая цифровая группа госномера → участок (заполняется пользователем).
DEFAULT_SECTION_BY_GROUP = {}


def plate_group(plate):
    match = re.search(r"\d+", str(plate or ""))
    return match.group(0) if match else ""


def ensure_sections(conn, clear_others=False):
    """Создать участки и разложить машины по первым цифрам госномера."""
    with core_db.transaction(conn):
        for name in DEFAULT_SECTIONS:
            key = norm.normalize_section(name)
            conn.execute(
                """
                INSERT INTO master_sections (name, name_key)
                VALUES (?, ?)
                ON CONFLICT(name_key) DO UPDATE SET name = excluded.name
                """,
                (name, key),
            )
        if clear_others:
            conn.execute(
                "UPDATE master_vehicles SET section = '', section_key = '', "
                "updated_at = datetime('now')"
            )
        for row in conn.execute(
            "SELECT id, plate FROM master_vehicles ORDER BY id"
        ).fetchall():
            section = DEFAULT_SECTION_BY_GROUP.get(plate_group(row["plate"]))
            if section is None:
                continue
            conn.execute(
                "UPDATE master_vehicles SET section = ?, section_key = ?, "
                "updated_at = datetime('now') WHERE id = ?",
                (section, norm.normalize_section(section), int(row["id"])),
            )
