# -*- coding: utf-8 -*-
"""Адаптеры проекта B (ежедневник спидометра, акт передачи)."""

from pathlib import Path

from core import autoload, db as core_db

from app.services.act_import import import_transfer_act
from app.services.ezhednevnik import import_ezhednevnik


def register():
    autoload.register_importer("speedometer_daily", import_speedometer_daily)
    autoload.register_importer("handover_act", import_handover_act)


def _tire_conn():
    return core_db.shared_connection(profile="tire")


def import_speedometer_daily(conn, path):
    # type: (object, str) -> dict
    _unused = conn
    tire = _tire_conn()
    result = import_ezhednevnik(tire, Path(path))
    if result.errors:
        raise RuntimeError("\n".join(result.errors))
    rows = int(result.imported) + int(result.updated)
    tire.commit()
    return {"tire_odometer_readings": rows}


def import_handover_act(conn, path):
    # type: (object, str) -> dict
    _unused = conn
    tire = _tire_conn()
    result = import_transfer_act(tire, Path(path))
    if result.errors and not result.imported:
        raise RuntimeError("\n".join(result.errors))
    counts = {}
    by = result.by_category or {}
    tires = int(by.get("шины", 0))
    batteries = int(by.get("акб", 0))
    other = int(result.imported) - tires - batteries
    if tires:
        counts["tire_tires"] = tires
    if batteries:
        counts["tire_batteries"] = batteries
    if other > 0:
        counts["tire_equipment"] = other
    tire.commit()
    return counts
