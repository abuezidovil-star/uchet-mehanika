# -*- coding: utf-8 -*-
"""
Необязательный справочник водителей: файл «водители.xlsx» в корне программы.

Колонки:
  A — Госномер (как в ежедневнике / отчёте)
  B — ФИО водителя
  C — Примечание (необязательно)

Если для номера есть ФИО — оно подставляется в отчёт ГСМ (колонка водитель).
Структуру программы не меняет: файл можно править вручную в Excel.
"""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook, load_workbook

from gsm_source import norm_plate


DRIVERS_NAME = "водители.xlsx"


def drivers_path(root: Path) -> Path:
    return Path(root) / DRIVERS_NAME


def ensure_drivers_file(root: Path, seed_rows=None) -> Path:
    """Создать пустой справочник, если его ещё нет."""
    path = drivers_path(root)
    if path.exists():
        return path
    wb = Workbook()
    ws = wb.active
    ws.title = "Водители"
    ws["A1"] = "Госномер"
    ws["B1"] = "ФИО водителя"
    ws["C1"] = "Примечание"
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 30
    # примеры / подсказки
    examples = seed_rows or [
        ("А 000 АА 000", "Иванов И.И.", "пример — можно менять"),
        ("В 111 ВВ 111", "Петров П.П.", ""),
    ]
    for i, row in enumerate(examples, start=2):
        ws.cell(i, 1).value = row[0]
        ws.cell(i, 2).value = row[1]
        ws.cell(i, 3).value = row[2] if len(row) > 2 else ""
    ws["A20"] = "← Добавляйте новые строки ниже: госномер и ФИО"
    wb.save(path)
    return path


def load_drivers(root: Path) -> dict:
    """
    Словарь plate_n -> ФИО.
    Пустые ФИО пропускаются.
    """
    path = drivers_path(root)
    if not path.exists():
        return {}
    try:
        wb = load_workbook(path, data_only=True)
        ws = wb.active
    except Exception:
        return {}
    out = {}
    for r in range(2, (ws.max_row or 1) + 1):
        plate = ws.cell(r, 1).value
        who = ws.cell(r, 2).value
        if plate is None or who is None:
            continue
        who_s = str(who).strip()
        if not who_s or who_s.startswith("←"):
            continue
        key = norm_plate(plate)
        if key:
            out[key] = who_s
    return out


def driver_for(plate, drivers: dict, default=""):
    if not drivers:
        return default
    key = norm_plate(plate)
    if key and key in drivers:
        return drivers[key]
    # совпадение по первой группе цифр
    import re

    want = re.findall(r"\d+", key or "")
    if want:
        for k, v in drivers.items():
            digits = re.findall(r"\d+", k)
            if digits and digits[:1] == want[:1]:
                return v
    return default
