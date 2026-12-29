"""Расчёт пробега и износа шин (с учётом ежедневника)."""

from __future__ import annotations

import sqlite3
from calendar import monthrange
from datetime import date, datetime
from typing import Any


def _parse_date(value: str | None) -> date | None:
    if not value:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(value, fmt).date()
        except ValueError:
            continue
    return None


def _month_key(d: date) -> str:
    return d.strftime("%m.%Y")


def period_km(
    install_odometer: int,
    remove_odometer: int | None,
    vehicle_odometer: int | None,
) -> int:
    end = remove_odometer if remove_odometer is not None else vehicle_odometer
    if end is None:
        return 0
    return max(0, int(end) - int(install_odometer))


def effective_vehicle_odometer(conn: sqlite3.Connection, vehicle_id: int) -> int:
    """Текущий пробег: max(одометр авто, последнее показание из ежедневника)."""
    v = conn.execute(
        "SELECT odometer_current FROM vehicles WHERE id = ?", (vehicle_id,)
    ).fetchone()
    current = int(v["odometer_current"] or 0) if v else 0
    row = conn.execute(
        "SELECT MAX(odometer) AS m FROM odometer_readings WHERE vehicle_id = ?",
        (vehicle_id,),
    ).fetchone()
    from_log = int(row["m"] or 0) if row else 0
    return max(current, from_log)


def odometer_on_or_before(
    conn: sqlite3.Connection,
    vehicle_id: int,
    day: date,
    fallback: int,
) -> int:
    """Последнее показание одометра на дату или раньше (из ежедневника)."""
    row = conn.execute(
        """
        SELECT odometer FROM odometer_readings
        WHERE vehicle_id = ? AND reading_date <= ?
        ORDER BY reading_date DESC, odometer DESC
        LIMIT 1
        """,
        (vehicle_id, day.isoformat()),
    ).fetchone()
    if row:
        return int(row["odometer"])
    return fallback


def odometer_at_month_end(
    conn: sqlite3.Connection,
    vehicle_id: int,
    year: int,
    month: int,
    fallback: int,
) -> int:
    """Показание спидометра на конец месяца (последняя запись в месяце или раньше)."""
    last = date(year, month, monthrange(year, month)[1])
    return odometer_on_or_before(conn, vehicle_id, last, fallback)


def has_odometer_readings(conn: sqlite3.Connection, vehicle_id: int) -> bool:
    row = conn.execute(
        "SELECT 1 FROM odometer_readings WHERE vehicle_id = ? LIMIT 1",
        (vehicle_id,),
    ).fetchone()
    return row is not None


def tire_total_mileage(conn: sqlite3.Connection, tire_id: int) -> int:
    """Суммарный пробег шины: по ежедневнику (конец месяца) и установкам."""
    rows = conn.execute(
        """
        SELECT ti.install_odometer, ti.remove_odometer, ti.remove_date,
               ti.install_date, ti.vehicle_id, v.odometer_current
        FROM tire_installations ti
        JOIN vehicles v ON v.id = ti.vehicle_id
        WHERE ti.tire_id = ?
        ORDER BY ti.install_date, ti.id
        """,
        (tire_id,),
    ).fetchall()
    total = 0
    for row in rows:
        if row["remove_date"] is None:
            end_odo = effective_vehicle_odometer(conn, row["vehicle_id"])
            total += period_km(row["install_odometer"], None, end_odo)
        else:
            total += period_km(
                row["install_odometer"], row["remove_odometer"], None
            )
    return total


def tire_month_mileage(
    conn: sqlite3.Connection, tire_id: int, year: int, month: int
) -> int:
    """
    Пробег шины за месяц по ежедневнику:
    показание на конец месяца минус показание на конец предыдущего месяца
    (или одометр установки, если шина поставлена в этом месяце).
    """
    month_start = date(year, month, 1)
    month_end = date(year, month, monthrange(year, month)[1])
    if month == 1:
        prev_end = date(year - 1, 12, 31)
    else:
        prev_end = date(year, month - 1, monthrange(year, month - 1)[1])

    rows = conn.execute(
        """
        SELECT ti.install_date, ti.remove_date,
               ti.install_odometer, ti.remove_odometer,
               ti.vehicle_id, v.odometer_current
        FROM tire_installations ti
        JOIN vehicles v ON v.id = ti.vehicle_id
        WHERE ti.tire_id = ?
        """,
        (tire_id,),
    ).fetchall()
    total = 0
    today = date.today()
    for row in rows:
        start = _parse_date(row["install_date"])
        if start is None:
            continue
        end = _parse_date(row["remove_date"]) or max(today, month_end)
        if end < month_start or start > month_end:
            continue

        install_odo = int(row["install_odometer"])
        vehicle_id = int(row["vehicle_id"])

        # База: конец предыдущего месяца или одометр установки
        if start > prev_end:
            odo_before = install_odo
        else:
            odo_before = odometer_on_or_before(
                conn, vehicle_id, prev_end, install_odo
            )
            if odo_before < install_odo and start <= month_start:
                odo_before = install_odo

        # Конец периода: снятие или конец месяца / текущий одометр
        if row["remove_date"] and _parse_date(row["remove_date"]) <= month_end:
            odo_after = int(row["remove_odometer"] or odo_before)
        else:
            odo_after = odometer_at_month_end(
                conn, vehicle_id, year, month, odo_before
            )
            if row["remove_date"] is None and month_end >= today:
                odo_after = max(
                    odo_after, effective_vehicle_odometer(conn, vehicle_id)
                )

        total += max(0, odo_after - odo_before)
    return total


def wear_percent(total_km: int, warranty_km: int | None) -> float:
    if not warranty_km or warranty_km <= 0:
        return 0.0
    return round(total_km / warranty_km * 100, 1)


def wear_level(percent: float) -> str:
    if percent >= 100:
        return "critical"
    if percent >= 80:
        return "warning"
    return "ok"


def tire_stats(conn: sqlite3.Connection, tire_id: int) -> dict[str, Any]:
    tire = conn.execute(
        "SELECT * FROM tires WHERE id = ?", (tire_id,)
    ).fetchone()
    if not tire:
        raise ValueError(f"Шина id={tire_id} не найдена")
    today = date.today()
    total = tire_total_mileage(conn, tire_id)
    month = tire_month_mileage(conn, tire_id, today.year, today.month)
    warranty = tire["warranty_km"] or 0
    pct = wear_percent(total, warranty)
    return {
        "tire_id": tire_id,
        "total_km": total,
        "month_km": month,
        "warranty_km": warranty,
        "wear_percent": pct,
        "wear_level": wear_level(pct),
    }


def build_card_rows(conn: sqlite3.Connection, tire_id: int) -> list[dict[str, Any]]:
    """
    Строки карточки (акта) учёта по месяцам.
    Пробег за месяц берётся из ежедневника (разница одометра),
    а не равномерно «размазывается» по дням.
    """
    installations = conn.execute(
        """
        SELECT ti.*, v.brand_model, v.gos_number, v.odometer_current,
               t.tread_depth_mm, t.technical_condition
        FROM tire_installations ti
        JOIN vehicles v ON v.id = ti.vehicle_id
        JOIN tires t ON t.id = ti.tire_id
        WHERE ti.tire_id = ?
        ORDER BY ti.install_date, ti.id
        """,
        (tire_id,),
    ).fetchall()

    rows: list[dict[str, Any]] = []
    cumulative = 0
    today = date.today()

    for inst in installations:
        start = _parse_date(inst["install_date"])
        if start is None:
            continue
        vehicle_id = int(inst["vehicle_id"])
        install_odo = int(inst["install_odometer"])

        if inst["remove_date"]:
            end = _parse_date(inst["remove_date"]) or today
        else:
            # до последнего показания ежедневника; дальше — только если пробег вырос
            last_row = conn.execute(
                """
                SELECT MAX(reading_date) AS d FROM odometer_readings
                WHERE vehicle_id = ?
                """,
                (vehicle_id,),
            ).fetchone()
            last_d = _parse_date(last_row["d"]) if last_row and last_row["d"] else None
            if last_d:
                end = max(last_d, start)
                last_odo = odometer_on_or_before(
                    conn, vehicle_id, last_d, install_odo
                )
                if effective_vehicle_odometer(conn, vehicle_id) > last_odo:
                    end = today
            else:
                end = today

        cursor = date(start.year, start.month, 1)
        while cursor <= end:
            last_day = monthrange(cursor.year, cursor.month)[1]
            m_end = min(end, date(cursor.year, cursor.month, last_day))
            m_start = max(start, cursor)

            # База месяца: показание на конец предыдущего месяца
            # (или одометр установки, если шина поставлена в этом месяце)
            if m_start == start:
                odo_start = install_odo
            else:
                if cursor.month == 1:
                    prev_end = date(cursor.year - 1, 12, 31)
                else:
                    prev_end = date(
                        cursor.year,
                        cursor.month - 1,
                        monthrange(cursor.year, cursor.month - 1)[1],
                    )
                odo_start = odometer_on_or_before(
                    conn, vehicle_id, prev_end, install_odo
                )
                if odo_start < install_odo:
                    odo_start = install_odo

            if inst["remove_date"] and m_end == end:
                odo_end = int(inst["remove_odometer"] or odo_start)
            else:
                odo_end = odometer_at_month_end(
                    conn, vehicle_id, cursor.year, cursor.month, odo_start
                )
                if inst["remove_date"] is None and m_end >= today:
                    odo_end = max(
                        odo_end, effective_vehicle_odometer(conn, vehicle_id)
                    )

            month_km = max(0, odo_end - odo_start)
            cumulative += month_km
            rows.append(
                {
                    "vehicle": f"{inst['brand_model']} {inst['gos_number']}",
                    "brand_model": inst["brand_model"],
                    "gos_number": inst["gos_number"],
                    "install_odometer_thousands": round(install_odo / 1000, 3),
                    "install_date": inst["install_date"],
                    "remove_date": inst["remove_date"] or "",
                    "month": _month_key(cursor),
                    "month_km": month_km,
                    "total_km": cumulative,
                    "condition": inst["tread_depth_at_install"]
                    and f"протектор {inst['tread_depth_at_install']} мм"
                    or (inst["technical_condition"] or ""),
                    "remove_reason": inst["remove_reason"] or inst["notes"] or "",
                    "tread_depth": (
                        inst["tread_depth_at_remove"]
                        if inst["remove_date"]
                        else inst["tread_depth_mm"]
                    ),
                    "driver_sign": "",
                }
            )
            if cursor.month == 12:
                cursor = date(cursor.year + 1, 1, 1)
            else:
                cursor = date(cursor.year, cursor.month + 1, 1)

    return rows
