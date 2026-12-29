# -*- coding: utf-8 -*-
"""Перенос реестра машин и водителей с диска E: в базу программы.

Источники:
* ``E:\\док тран\\вод\\водители.xlsx`` — госномер — ФИО водителя;
* последний месячный файл ``Приложение № 16`` в
  ``E:\\Приложение № 16`` — марка, тип, год, база, собственник машины.

Водители и машины заносятся в общие ``master_drivers`` / ``master_vehicles``,
связка «водитель — машина» — в ``master_driver_vehicles``, реквизиты
Приложения № 16 — в ``master_vehicle_registry``. Для отчёта ГСМ проекта D
пересобирается его файл ``водители.xlsx`` из этой связки.
"""

from __future__ import annotations

import os
import re
from pathlib import Path

from openpyxl import Workbook, load_workbook

from core import db as core_db
from core import norm
from core import paths as core_paths

E_DRIVERS_PATH = r"E:\Учёт механика\водители.xlsx"
E_APPENDIX16_DIR = r"E:\Учёт механика\Приложение № 16"
DEFAULT_WRITTEN_OFF = ()
APPENDIX_HEADER_ROW = 16


def _fallback_drivers_path():
    return (
        Path(__file__).resolve().parent.parent
        / "sources"
        / "D_gsm_report"
        / "водители.xlsx"
    )


def _fallback_appendix_path():
    return (
        Path(__file__).resolve().parent.parent
        / "templates"
        / "appendix16_base.xlsx"
    )


def latest_appendix16_path(folder=E_APPENDIX16_DIR):
    folder = Path(folder)
    candidates = []
    if folder.is_dir():
        for path in folder.glob("Приложение № 16 за *.xlsx"):
            lower = path.name.lower()
            if "backup" in lower or lower.startswith("~"):
                continue
            candidates.append(path)
    if not candidates:
        raise FileNotFoundError(
            "В папке %s нет файлов «Приложение № 16 за *.xlsx»." % folder
        )
    return max(candidates, key=lambda p: p.stat().st_mtime)


def _text(value):
    return str(value).strip() if value is not None else ""


def _int(value):
    if value is None or value == "":
        return None
    try:
        return int(float(str(value).replace(",", ".")))
    except (TypeError, ValueError):
        return None


def read_drivers(path):
    # type: (object) -> list
    path = Path(path)
    workbook = load_workbook(path, data_only=True)
    try:
        worksheet = workbook.active
        rows = []
        for row in worksheet.iter_rows(min_row=1, max_row=10, values_only=True):
            normalized = [str(value or "").strip().lower() for value in row]
            if any("гос" in value for value in normalized) and any(
                "фио" in value for value in normalized
            ):
                header = normalized
                break
        else:
            raise ValueError("В файле водителей не найдены колонки «Госномер» и «ФИО».")
        col_plate = next(
            (i for i, value in enumerate(header) if "гос" in value), 0
        )
        col_name = next(
            (i for i, value in enumerate(header) if "фио" in value), 1
        )
        for row in worksheet.iter_rows(min_row=2, values_only=True):
            plate = _text(row[col_plate] if col_plate < len(row) else "")
            name = _text(row[col_name] if col_name < len(row) else "")
            if not plate or not name:
                continue
            if not norm.normalize_plate(plate):
                continue
            rows.append({"plate": plate, "name": name})
        return rows
    finally:
        workbook.close()


def _appendix_metadata_row(worksheet, row):
    plate = _text(worksheet.cell(row, 4).value)
    if not plate:
        return None
    codes = [
        _text(worksheet.cell(row, col).value)
        for col in range(8, 39)
    ]
    codes = [code for code in codes if code]
    written_off = bool(codes) and all(code.upper() == "С" for code in codes)
    return {
        "plate": plate,
        "model": _text(worksheet.cell(row, 2).value),
        "vehicle_type": _text(worksheet.cell(row, 3).value),
        "year": _int(worksheet.cell(row, 5).value),
        "base_name": _text(worksheet.cell(row, 6).value),
        "owner_name": _text(worksheet.cell(row, 7).value),
        "written_off": 1 if written_off else 0,
        "source_row": row,
    }


def read_appendix16(path):
    # type: (object) -> list
    """Метаданные машин из месячного файла Приложения № 16."""
    path = Path(path)
    workbook = load_workbook(path, data_only=True, read_only=False)
    try:
        worksheet = workbook.active
        rows = []
        seen = set()
        for row in range(20, 35):
            info = _appendix_metadata_row(worksheet, row)
            if info is None:
                continue
            key = norm.normalize_plate(info["plate"])
            if not key or key in seen:
                continue
            seen.add(key)
            rows.append(info)
        return rows
    finally:
        workbook.close()


def _vehicle_id(conn, plate):
    key = norm.normalize_plate(plate)
    if not key:
        return None
    row = conn.execute(
        "SELECT id FROM master_vehicles WHERE plate_key = ?", (key,)
    ).fetchone()
    if row is not None:
        return int(row["id"])
    cursor = conn.execute(
        "INSERT INTO master_vehicles (plate, plate_key) VALUES (?, ?)",
        (plate, key),
    )
    return int(cursor.lastrowid)


def _driver_id(conn, name):
    name = _text(name)
    name_key = norm.normalize_name(name)
    if not name_key:
        return None
    row = conn.execute(
        "SELECT id FROM master_drivers WHERE name_key = ? ORDER BY id LIMIT 1",
        (name_key,),
    ).fetchone()
    if row is not None:
        conn.execute(
            "UPDATE master_drivers SET name = ?, updated_at = datetime('now') WHERE id = ?",
            (name, int(row["id"])),
        )
        return int(row["id"])
    cursor = conn.execute(
        "INSERT INTO master_drivers (name, name_key) VALUES (?, ?)",
        (name, name_key),
    )
    return int(cursor.lastrowid)


def _resolve_driver_vehicle(conn, source_plate):
    """Найти машину водителя: точный номер, затем уникальная первая цифровая группа."""
    key = norm.normalize_plate(source_plate)
    if not key:
        return None
    rows = conn.execute(
        "SELECT id, plate, plate_key FROM master_vehicles ORDER BY id"
    ).fetchall()
    for row in rows:
        if row["plate_key"] == key:
            return int(row["id"])
    digits = re.findall(r"\d+", key)
    if digits:
        candidates = []
        for row in rows:
            other = re.findall(r"\d+", row["plate_key"] or "")
            if other and other[:1] == digits[:1]:
                candidates.append(int(row["id"]))
        if len(candidates) == 1:
            return candidates[0]
    # Нет ни точного, ни однозначного совпадения — заводим отдельную машину.
    return _vehicle_id(conn, source_plate)


def _sync_vehicles(conn, rows, source_name):
    # type: (object, list, str) -> dict
    conn.execute("DELETE FROM master_vehicle_registry")
    registered = []
    for item in rows:
        key = norm.normalize_plate(item["plate"])
        if not key:
            continue
        vehicle_id = _vehicle_id(conn, item["plate"])
        model = item.get("model") or ""
        base_name = item.get("base_name") or ""
        year = item.get("year")
        updates = []
        params = []
        if model:
            updates.append("brand_model = ?")
            params.append(model)
        if year is not None:
            updates.append("year = ?")
            params.append(year)
        if updates:
            updates.append("updated_at = datetime('now')")
            params.append(vehicle_id)
            conn.execute(
                "UPDATE master_vehicles SET %s WHERE id = ?" % ", ".join(updates),
                params,
            )
        conn.execute(
            """
            INSERT INTO master_vehicle_registry
                (vehicle_id, vehicle_type, base_name, owner_name, written_off,
                 in_appendix16, source_file, source_row, updated_at)
            VALUES (?, ?, ?, ?, ?, 1, ?, ?, datetime('now'))
            ON CONFLICT(vehicle_id) DO UPDATE SET
                vehicle_type = excluded.vehicle_type,
                base_name = excluded.base_name,
                owner_name = excluded.owner_name,
                written_off = excluded.written_off,
                in_appendix16 = 1,
                source_file = excluded.source_file,
                source_row = excluded.source_row,
                updated_at = datetime('now')
            """,
            (
                vehicle_id,
                item.get("vehicle_type") or "",
                base_name,
                item.get("owner_name") or "",
                int(item.get("written_off") or 0),
                source_name,
                int(item.get("source_row") or 0),
            ),
        )
        registered.append(vehicle_id)
    return {"vehicles": len(registered)}


def _sync_drivers(conn, rows):
    # type: (object, list) -> dict
    conn.execute("DELETE FROM master_driver_vehicles WHERE source = 'E'")
    drivers = set()
    links = 0
    for item in rows:
        driver_id = _driver_id(conn, item["name"])
        if driver_id is None:
            continue
        drivers.add(driver_id)
        vehicle_id = _resolve_driver_vehicle(conn, item["plate"])
        if vehicle_id is None:
            continue
        conn.execute(
            """
            INSERT INTO master_driver_vehicles
                (driver_id, vehicle_id, source, source_plate, active, updated_at)
            VALUES (?, ?, 'E', ?, 1, datetime('now'))
            ON CONFLICT(driver_id, vehicle_id) DO UPDATE SET
                source_plate = excluded.source_plate,
                active = 1,
                updated_at = datetime('now')
            """,
            (driver_id, vehicle_id, item["plate"]),
        )
        links += 1
    return {"drivers": len(drivers), "links": links}


def write_report_drivers(conn, path=None):
    # type: (object, object) -> object
    """Записать файл водителей для отчёта ГСМ из связки реестра."""
    rows = conn.execute(
        """
        SELECT mv.plate AS plate, md.name AS name, mdv.source_plate AS source_plate
        FROM master_driver_vehicles mdv
        JOIN master_drivers md ON md.id = mdv.driver_id
        JOIN master_vehicles mv ON mv.id = mdv.vehicle_id
        WHERE mdv.source = 'E' AND mdv.active = 1
        ORDER BY mv.plate, md.name
        """
    ).fetchall()
    if not rows:
        return None
    if path is None:
        path = Path(core_paths.data_dir()) / "gsm_report" / "водители.xlsx"
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Водители"
    worksheet["A1"] = "Госномер"
    worksheet["B1"] = "ФИО водителя"
    worksheet["C1"] = "Примечание"
    for index, row in enumerate(rows, start=2):
        worksheet.cell(index, 1).value = row["plate"]
        worksheet.cell(index, 2).value = row["name"]
        note = ""
        if row["source_plate"] and norm.normalize_plate(row["source_plate"]) != norm.normalize_plate(row["plate"]):
            note = "в источнике: %s" % row["source_plate"]
        worksheet.cell(index, 3).value = note or None
    workbook.save(path)
    return path


def sync_registry(
    conn,
    drivers_path=None,
    appendix_path=None,
    report_drivers_path=None,
):
    # type: (object, object, object, object) -> dict
    drivers_path = Path(drivers_path or E_DRIVERS_PATH)
    if not drivers_path.is_file():
        fallback = _fallback_drivers_path()
        if fallback.is_file() and drivers_path == Path(E_DRIVERS_PATH):
            drivers_path = fallback
    appendix_path = Path(appendix_path) if appendix_path else None
    if appendix_path is None:
        try:
            appendix_path = latest_appendix16_path()
        except FileNotFoundError:
            appendix_path = _fallback_appendix_path()
    if not appendix_path.is_file():
        raise FileNotFoundError("Не найден файл Приложения № 16: %s" % appendix_path)
    if not drivers_path.is_file():
        raise FileNotFoundError("Не найден файл водителей: %s" % drivers_path)

    drivers_rows = read_drivers(drivers_path)
    appendix_rows = read_appendix16(appendix_path)
    if not appendix_rows:
        raise ValueError("В файле Приложения № 16 не найдено машин.")

    with core_db.transaction(conn):
        _sync_vehicles(conn, appendix_rows, appendix_path.name)
        # Явно отмеченные списанные машины из известного списка.
        for item in appendix_rows:
            if norm.normalize_plate(item["plate"]) in {
                norm.normalize_plate(value) for value in DEFAULT_WRITTEN_OFF
            }:
                conn.execute(
                    """
                    UPDATE master_vehicle_registry
                    SET written_off = 1
                    WHERE vehicle_id = (
                        SELECT id FROM master_vehicles WHERE plate_key = ?
                    )
                    """,
                    (norm.normalize_plate(item["plate"]),),
                )
        driver_result = _sync_drivers(conn, drivers_rows)
    report_path = report_drivers_path
    if report_path is None:
        report_path = Path(core_paths.data_dir()) / "gsm_report" / "водители.xlsx"
    written = write_report_drivers(conn, report_path)
    return {
        "drivers": driver_result.get("drivers", 0),
        "vehicles": len(appendix_rows),
        "links": driver_result.get("links", 0),
        "appendix_file": str(appendix_path),
        "drivers_file": str(drivers_path),
        "report_drivers": str(written) if written else "",
    }


__all__ = [
    "E_APPENDIX16_DIR",
    "E_DRIVERS_PATH",
    "latest_appendix16_path",
    "read_appendix16",
    "read_drivers",
    "sync_registry",
    "write_report_drivers",
]
