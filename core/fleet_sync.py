# -*- coding: utf-8 -*-
"""Перенос путевых листов из журнала ГСМ в таблицу раздела C."""

from core import norm


def sync_fleet_waybills(conn):
    """Добавляет путевые листы из ``gsm_waybills`` в ``fleet_waybills``.

    Ручные путевые листы, добавленные в разделе C, не удаляются. Для
    существующих строк при возможности заполняются ссылки на технику и
    водителя. Повторный запуск не создаёт дублей.
    """
    tables = {
        row[0]
        for row in conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'table'"
        )
    }
    required = {
        "gsm_waybills",
        "fleet_waybills",
        "master_vehicles",
        "master_drivers",
    }
    if not required.issubset(tables):
        return 0

    vehicles = {
        row["plate_key"]: row["id"]
        for row in conn.execute(
            "SELECT id, plate_key FROM master_vehicles"
        )
    }
    drivers = {
        row["name_key"]: row["id"]
        for row in conn.execute(
            "SELECT id, name_key FROM master_drivers"
        )
    }
    rows = conn.execute(
        "SELECT waybill_number, issue_date, place, vehicle_reg, driver_name "
        "FROM gsm_waybills"
    ).fetchall()
    count = 0
    for row in rows:
        number = str(row["waybill_number"] or "").strip()
        issue_date = str(row["issue_date"] or "").strip()
        place = str(row["place"] or "").strip()
        if not number or not issue_date:
            continue
        vehicle_id = vehicles.get(
            norm.normalize_plate(row["vehicle_reg"] or "")
        )
        driver_id = drivers.get(
            norm.normalize_name(row["driver_name"] or "")
        )
        conn.execute(
            """
            INSERT INTO fleet_waybills
                (nomer, data, uchastok, teh_id, vod_id)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(nomer, uchastok, data) DO UPDATE SET
                teh_id = COALESCE(fleet_waybills.teh_id, excluded.teh_id),
                vod_id = COALESCE(fleet_waybills.vod_id, excluded.vod_id)
            """,
            (number, issue_date, place, vehicle_id, driver_id),
        )
        count += 1
    conn.commit()
    return count


def sync_tire_odometer_readings(conn):
    """Переносит показания спидометра из ежедневника ГСМ в раздел B.

    Для каждого месяца сохраняется показание на начало первого рабочего дня
    и показания на конец каждого заполненного дня. Строки, ранее созданные
    этим переносом, заменяются; данные, загруженные в B отдельно, остаются.
    """
    tables = {
        row[0]
        for row in conn.execute(
            "SELECT name FROM sqlite_master WHERE type = 'table'"
        )
    }
    required = {
        "daily_entries",
        "daily_months",
        "master_vehicles",
        "tire_odometer_readings",
    }
    if not required.issubset(tables):
        return 0
    conn.execute(
        "DELETE FROM tire_odometer_readings "
        "WHERE source_file = 'daily_entries'"
    )
    rows = conn.execute(
        """
        SELECT e.vehicle_id, e.date, e.odometer_start, e.odometer_end
        FROM daily_entries e
        JOIN daily_months m ON m.id = e.month_id
        WHERE e.has_data = 1
          AND (e.odometer_start IS NOT NULL OR e.odometer_end IS NOT NULL)
        ORDER BY e.vehicle_id, e.date
        """
    ).fetchall()

    def _save(vehicle_id, date, odometer):
        if date is None or odometer is None:
            return
        day = str(date)
        month_key = "%s.%s" % (day[5:7], day[:4])
        conn.execute(
            "INSERT OR IGNORE INTO tire_odometer_readings "
            "(vehicle_id, reading_date, odometer, month_key, "
            " source_file, imported_at) "
            "VALUES (?, ?, ?, ?, 'daily_entries', datetime('now'))",
            (int(vehicle_id), day, int(round(float(odometer))), month_key),
        )

    first_day = set()
    count = 0
    for row in rows:
        vehicle_id = int(row["vehicle_id"])
        date = row["date"]
        month_key = (vehicle_id, str(date or "")[:7])
        if month_key not in first_day and row["odometer_start"] is not None:
            _save(vehicle_id, date, row["odometer_start"])
            first_day.add(month_key)
        if row["odometer_end"] is not None:
            _save(vehicle_id, date, row["odometer_end"])
        count += 1
    for row in conn.execute(
        "SELECT vehicle_id, MAX(odometer) AS max_odometer "
        "FROM tire_odometer_readings GROUP BY vehicle_id"
    ):
        max_odometer = int(row["max_odometer"] or 0)
        conn.execute(
            "UPDATE master_vehicles "
            "SET odometer_current = ? "
            "WHERE id = ? AND odometer_current < ?",
            (max_odometer, int(row["vehicle_id"]), max_odometer),
        )
    conn.commit()
    return count
