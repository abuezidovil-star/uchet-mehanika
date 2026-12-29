# -*- coding: utf-8 -*-
"""Автоматические журналы ГСМ по закрытому месяцу ежедневника."""

from __future__ import annotations

import datetime
import hashlib
import json
import os
import re
import sys
import uuid
from pathlib import Path

from core import daily_store as store
from core import db as core_db
from core import norm

A_ROOT = Path(__file__).resolve().parent.parent / "sources" / "A_zhurnaly_gsm"
if str(A_ROOT) not in sys.path:
    sys.path.insert(0, str(A_ROOT))


def _documents_dir():
    try:
        from PyQt5.QtCore import QStandardPaths

        value = QStandardPaths.writableLocation(
            QStandardPaths.DocumentsLocation
        )
        if value:
            return Path(value)
    except Exception:
        pass
    return Path.home() / "Documents"


def default_journal_folder(year=None, month=None):
    folder = _documents_dir() / "Учёт механика" / "Журналы ГСМ"
    if year is not None and month is not None:
        folder = folder / ("%04d-%02d" % (int(year), int(month)))
    return folder


def _date_label(value):
    return datetime.date.fromisoformat(str(value)).strftime("%d.%m.%Y")


def _number(value):
    text = str(value or "").strip()
    if re.match(r"^\d+$", text):
        return int(text)
    return None


def _vehicle_key(plate):
    return re.sub(r"\s+", " ", str(plate or "")).strip().upper()


def _entry_rows(conn, year, month):
    return conn.execute(
        """
        SELECT e.*, mv.plate, mv.brand_model, mv.inventory_no,
               mv.section, mv.section_key, dv.sort_order
        FROM daily_entries e
        JOIN daily_months dm ON dm.id = e.month_id
        JOIN daily_vehicles dv ON dv.vehicle_id = e.vehicle_id
        JOIN master_vehicles mv ON mv.id = e.vehicle_id
        LEFT JOIN master_vehicle_registry r ON r.vehicle_id = e.vehicle_id
        WHERE dm.year = ? AND dm.month = ?
          AND e.has_data = 1
          AND dv.is_equipment = 0
          AND trim(mv.section) <> ''
          AND COALESCE(r.written_off, 0) = 0
        ORDER BY e.date, dv.sort_order, e.vehicle_id
        """,
        (int(year), int(month)),
    ).fetchall()


def _driver(conn, vehicle_id):
    return conn.execute(
        """
        SELECT md.name, md.personnel_number
        FROM master_driver_vehicles mdv
        JOIN master_drivers md ON md.id = mdv.driver_id
        WHERE mdv.vehicle_id = ? AND mdv.source = 'E' AND mdv.active = 1
        ORDER BY md.id
        LIMIT 1
        """,
        (int(vehicle_id),),
    ).fetchone()


def _get_sequence(conn, year, section_key):
    row = conn.execute(
        "SELECT last_number FROM journal_sequences "
        "WHERE year = ? AND section_key = ?",
        (int(year), section_key),
    ).fetchone()
    return int(row["last_number"]) if row is not None else 0


def _set_sequence(conn, year, section_key, number):
    conn.execute(
        """
        INSERT INTO journal_sequences (year, section_key, last_number)
        VALUES (?, ?, ?)
        ON CONFLICT(year, section_key) DO UPDATE SET
            last_number = excluded.last_number,
            updated_at = datetime('now')
        """,
        (int(year), section_key, int(number)),
    )


def assign_numbers_for_month(conn, year, month, overwrite=False):
    # type: (object, int, int, bool) -> int
    """Пронумеровать дни с данными: отдельный счёт на участок в пределах года."""
    year = int(year)
    month = int(month)
    rows = _entry_rows(conn, year, month)
    if not rows:
        return 0
    assigned = 0
    with core_db.transaction(conn):
        counters = {}
        for row in rows:
            section_key = row["section_key"] or norm.normalize_section(
                row["section"]
            )
            if section_key not in counters:
                counters[section_key] = _get_sequence(
                    conn, year, section_key
                )
            old_text = str(row["waybill_no"] or "").strip()
            old_number = _number(old_text)
            if old_number is not None and not overwrite:
                if old_number > counters[section_key]:
                    counters[section_key] = old_number
                    _set_sequence(conn, year, section_key, old_number)
                continue
            if old_text and old_number is None and not overwrite:
                continue
            next_number = counters[section_key] + 1
            conn.execute(
                "UPDATE daily_entries SET waybill_no = ?, "
                "updated_at = datetime('now') WHERE id = ?",
                ("%04d" % next_number, int(row["id"])),
            )
            counters[section_key] = next_number
            _set_sequence(conn, year, section_key, next_number)
            assigned += 1
    return assigned


def renumber_year(conn, year, months):
    # type: (object, int, list) -> int
    """Пересобрать нумерацию указанных месяцев года начиная с 0001."""
    years = int(year)
    months = [int(month) for month in months]
    with core_db.transaction(conn):
        for month in months:
            conn.execute(
                """
                UPDATE daily_entries
                SET waybill_no = '', updated_at = datetime('now')
                WHERE month_id IN (
                    SELECT id FROM daily_months WHERE year = ? AND month = ?
                )
                """,
                (years, month),
            )
        conn.execute(
            "DELETE FROM journal_sequences WHERE year = ?", (years,)
        )
    for month in months:
        assign_numbers_for_month(conn, years, month)
    return 0


def renumber_open_months(conn, years=None):
    # type: (object, list) -> int
    """Пересчитать номера только в открытых месяцах по текущим участкам."""
    sql = (
        "SELECT year, month FROM daily_months WHERE status = 'open'"
    )
    params = []
    if years is not None:
        years = [int(year) for year in years]
        if not years:
            return 0
        sql += " AND year IN (%s)" % ",".join("?" for _ in years)
        params.extend(years)
    sql += " ORDER BY year, month"
    open_months = conn.execute(sql, params).fetchall()
    if not open_months:
        return 0
    by_year = {}
    for row in open_months:
        by_year.setdefault(int(row["year"]), []).append(int(row["month"]))

    with core_db.transaction(conn):
        for year, months in sorted(by_year.items()):
            conn.execute(
                "DELETE FROM journal_sequences WHERE year = ?", (year,)
            )
            closed = conn.execute(
                "SELECT month FROM daily_months "
                "WHERE year = ? AND status = 'closed' ORDER BY month",
                (year,),
            ).fetchall()
            periods = ["%04d-%02d" % (year, int(r["month"])) for r in closed]
            if periods:
                placeholders = ",".join("?" for _ in periods)
                for row in conn.execute(
                    "SELECT place_key, "
                    "MAX(CAST(waybill_key AS INTEGER)) AS last_number "
                    "FROM gsm_waybills WHERE period IN (%s) "
                    "GROUP BY place_key" % placeholders,
                    periods,
                ).fetchall():
                    _set_sequence(
                        conn,
                        year,
                        row["place_key"],
                        int(row["last_number"] or 0),
                    )
            for month in months:
                conn.execute(
                    """
                    UPDATE daily_entries
                    SET waybill_no = '', updated_at = datetime('now')
                    WHERE month_id IN (
                        SELECT id FROM daily_months
                        WHERE year = ? AND month = ? AND status = 'open'
                    )
                    """,
                    (year, month),
                )
    for row in open_months:
        assign_numbers_for_month(
            conn, int(row["year"]), int(row["month"])
        )
    return len(open_months)


def _replace_upload(conn, year, month):
    period = "%04d-%02d" % (int(year), int(month))
    with core_db.transaction(conn):
        existing = conn.execute(
            "SELECT id FROM gsm_uploads WHERE period = ?", (period,)
        ).fetchone()
        if existing is not None:
            upload_id = existing["id"]
            conn.execute(
                "DELETE FROM gsm_file_hashes WHERE upload_id = ?",
                (upload_id,),
            )
            conn.execute(
                "DELETE FROM gsm_waybills WHERE upload_id = ?",
                (upload_id,),
            )
            conn.execute(
                "DELETE FROM gsm_departures WHERE upload_id = ?",
                (upload_id,),
            )
            conn.execute(
                "DELETE FROM gsm_uploads WHERE id = ?", (upload_id,)
            )


def generate_month_journals(
    conn,
    year,
    month,
    output_dir=None,
    save_excel=True,
):
    # type: (object, int, int, object, bool) -> dict
    """Сформировать оба журнала для закрытого месяца и при необходимости Excel."""
    year = int(year)
    month = int(month)
    row = conn.execute(
        "SELECT * FROM daily_months WHERE year = ? AND month = ?",
        (year, month),
    ).fetchone()
    if row is None or row["status"] != "closed":
        raise ValueError("Журналы формируются только после закрытия месяца.")
    assign_numbers_for_month(conn, year, month)
    entries = _entry_rows(conn, year, month)
    period = "%04d-%02d" % (year, month)
    label = store.month_label(year, month)
    upload_id = "daily-%s" % period
    _replace_upload(conn, year, month)
    now = datetime.datetime.now().isoformat(timespec="seconds")

    waybill_count = 0
    departure_count = 0
    seq = 0
    with core_db.transaction(conn):
        conn.execute(
            """
            INSERT INTO gsm_uploads
                (id, filename, sha256, period, uploaded_at, kind,
                 waybill_count, departure_count, warnings)
            VALUES (?, ?, ?, ?, ?, 'daily', 0, 0, '[]')
            """,
            (
                upload_id,
                "Ежедневник ГСМ — %s" % label,
                hashlib.sha256(("daily|" + period).encode("utf-8")).hexdigest(),
                period,
                now,
            ),
        )
        for entry in entries:
            waybill_no = str(entry["waybill_no"] or "").strip()
            if not waybill_no:
                continue
            section = str(entry["section"] or "")
            section_key = norm.normalize_section(section)
            driver = _driver(conn, entry["vehicle_id"])
            driver_name = driver["name"] if driver is not None else ""
            personnel = (
                driver["personnel_number"] if driver is not None else ""
            )
            plate = str(entry["plate"] or "")
            inventory = str(entry["inventory_no"] or "")
            date_iso = str(entry["date"])
            date_label = _date_label(date_iso)
            key = str(_number(waybill_no) or waybill_no)
            conn.execute(
                """
                INSERT INTO gsm_waybills
                    (id, upload_id, period, place, place_key,
                     waybill_number, waybill_key, issue_date, issue_label,
                     driver_name, personnel_number, vehicle_reg, vehicle_key,
                     driver_receipt, dispatcher_accept, mileage_km)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', '', ?)
                """,
                (
                    str(uuid.uuid4()),
                    upload_id,
                    period,
                    section,
                    section_key,
                    waybill_no,
                    key,
                    date_iso,
                    date_label,
                    driver_name,
                    str(personnel or ""),
                    (
                        "%s %s" % (inventory, plate)
                        if inventory
                        else plate
                    ),
                    _vehicle_key(plate),
                    entry["mileage"],
                ),
            )
            waybill_count += 1
            seq += 1
            conn.execute(
                """
                INSERT INTO gsm_departures
                    (id, upload_id, period, seq, place, place_key,
                     depart_date, depart_label, subdivision, driver_name,
                     waybill_number, waybill_key, vehicle_make, inventory_no,
                     inventory_key, plate, plate_key, tech_out, seal_out,
                     odo_start, depart_time, purpose, disposition, return_due,
                     return_date, return_label, return_time, tech_in, seal_in,
                     odo_end, gibdd, duty_sign, mileage_km)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, '', ?, ?, ?, ?, ?, ?, ?, ?,
                        '', '', ?, '', '', '', '', ?, ?, '', '', '', ?, '', '', ?)
                """,
                (
                    str(uuid.uuid4()),
                    upload_id,
                    period,
                    seq,
                    section,
                    section_key,
                    date_iso,
                    date_label,
                    driver_name,
                    waybill_no,
                    key,
                    str(entry["brand_model"] or ""),
                    inventory,
                    norm.normalize_inventory(inventory),
                    plate,
                    norm.normalize_plate(plate),
                    entry["odometer_start"],
                    date_iso,
                    date_label,
                    entry["odometer_end"],
                    entry["mileage"],
                ),
            )
            departure_count += 1
        conn.execute(
            "UPDATE gsm_uploads SET waybill_count = ?, departure_count = ? "
            "WHERE id = ?",
            (waybill_count, departure_count, upload_id),
        )

    result = {
        "period": period,
        "upload_id": upload_id,
        "waybills": waybill_count,
        "departures": departure_count,
        "folder": "",
        "waybill_file": "",
        "departure_file": "",
    }
    if save_excel:
        folder = (
            Path(output_dir)
            if output_dir is not None
            else default_journal_folder(year, month)
        )
        folder.mkdir(parents=True, exist_ok=True)
        # A-модуль мог держать старое соединение до записи журналов;
        # переоткрываем его, чтобы выгрузка увидела новые строки.
        core_db.close_shared(profile="gsm")
        from gsm_journal.export_departure import build_departure_workbook
        from gsm_journal.export_waybill import build_waybill_workbook
        from gsm_journal.format import period_label
        from gsm_journal.store import (
            departures_for_period,
            waybills_for_period,
        )

        waybill_name = (
            "Журнал учета движения путевых листов — %s.xlsx"
            % period_label(period)
        )
        departure_name = (
            "Журнал регистрации выхода (возврата) — %s.xlsx"
            % period_label(period)
        )
        waybill_path = folder / waybill_name
        departure_path = folder / departure_name
        waybill_path.write_bytes(
            build_waybill_workbook(
                period, waybills_for_period(period)["rows"]
            )
        )
        departure_path.write_bytes(
            build_departure_workbook(
                period, departures_for_period(period)["rows"]
            )
        )
        result.update(
            folder=str(folder),
            waybill_file=str(waybill_path),
            departure_file=str(departure_path),
        )
    return result


__all__ = [
    "assign_numbers_for_month",
    "default_journal_folder",
    "generate_month_journals",
    "renumber_open_months",
    "renumber_year",
]
