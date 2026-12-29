# -*- coding: utf-8 -*-
"""Ежедневник ГСМ: месяцы, строки дней, расчёт и закрытие месяца.

Расчёт повторяет формулы исходных листов Excel:

* Л = К * Д / 100 (обычные машины);
* Л = К * Д / 100 + Е * J (машины со спецоборудованием, например 831/8159);
* Л = Е * J (электростанции, триммеры и прочая малая механизация);
* остаток на конец = остаток на начало + приход - расход
  (для части машин используется «Расход - Фактически», для части — «Норма»);
* остатки и показания спидометра переносятся на следующий день и месяц.

Все изменения пишутся в единую ``data/uchet.db``.
"""

from __future__ import annotations

import calendar
import datetime

from core import db as core_db
from core import norm

MONTH_NAMES = (
    "январь",
    "февраль",
    "март",
    "апрель",
    "май",
    "июнь",
    "июль",
    "август",
    "сентябрь",
    "октябрь",
    "ноябрь",
    "декабрь",
)

CALC_KM = "km"
CALC_KM_HOURS = "km_hours"
CALC_HOURS = "hours"
CALC_MODES = (CALC_KM, CALC_KM_HOURS, CALC_HOURS)
DEFAULT_ACTIVITY = "Передача э/э"

_DAILY_EDIT_FIELDS = (
    "waybill_no",
    "received",
    "hours",
    "mileage",
    "activity",
    "odometer_start",
    "fuel_start",
    "actual_consumption",
    "fuel_end",
    "norm_per_100",
    "norm_per_hour",
    "fuel_type",
)
_NUMERIC_FIELDS = {
    "received",
    "hours",
    "mileage",
    "odometer_start",
    "fuel_start",
    "actual_consumption",
    "fuel_end",
    "norm_per_100",
    "norm_per_hour",
}


def month_days(year, month):
    # type: (int, int) -> int
    return calendar.monthrange(int(year), int(month))[1]


def first_day(year, month):
    # type: (int, int) -> datetime.date
    return datetime.date(int(year), int(month), 1)


def last_day(year, month):
    # type: (int, int) -> datetime.date
    return datetime.date(int(year), int(month), month_days(year, month))


def next_month(year, month):
    # type: (int, int) -> tuple
    year = int(year)
    month = int(month)
    if month == 12:
        return year + 1, 1
    return year, month + 1


def month_label(year, month):
    # type: (int, int) -> str
    return "%s %d" % (MONTH_NAMES[int(month) - 1], int(year))


def _num(value):
    # type: (object) -> object
    """Пустое значение → None, строка с запятой → float."""
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _has_data(waybill, received, mileage, hours, activity):
    # type: (object, object, object, object, object) -> int
    """День считается рабочим, если введены данные (или вид деятельности)."""
    if str(waybill or "").strip():
        return 1
    if str(activity or "").strip():
        return 1
    if received not in (None, ""):
        return 1
    if mileage not in (None, ""):
        return 1
    if hours not in (None, ""):
        return 1
    return 0


def _month_row(conn, year, month):
    return conn.execute(
        "SELECT * FROM daily_months WHERE year = ? AND month = ?",
        (int(year), int(month)),
    ).fetchone()


def _ensure_month_nocommit(conn, year, month):
    row = _month_row(conn, year, month)
    if row is not None:
        return row
    conn.execute(
        "INSERT INTO daily_months (year, month, status) VALUES (?, ?, 'open')",
        (int(year), int(month)),
    )
    return _month_row(conn, year, month)


def ensure_month(conn, year, month):
    # type: (object, int, int) -> object
    with core_db.transaction(conn):
        return _ensure_month_nocommit(conn, year, month)


def get_month(conn, year, month):
    # type: (object, int, int) -> object
    return _month_row(conn, year, month)


def list_months(conn):
    # type: (object) -> list
    return conn.execute(
        "SELECT * FROM daily_months ORDER BY year, month"
    ).fetchall()


def list_daily_vehicles(conn):
    # type: (object) -> list
    rows = conn.execute(
        """
        SELECT dv.vehicle_id, dv.sheet_name, dv.sort_order, dv.is_equipment,
               dv.calc_mode, dv.balance_uses_actual,
               mv.plate, mv.brand_model, mv.fuel_norm, mv.fuel_type,
               mv.odometer_current
        FROM daily_vehicles dv
        JOIN master_vehicles mv ON mv.id = dv.vehicle_id
        ORDER BY dv.sort_order, mv.plate
        """
    ).fetchall()
    return [dict(row) for row in rows]


def get_daily_vehicle(conn, vehicle_id):
    row = conn.execute(
        """
        SELECT dv.vehicle_id, dv.sheet_name, dv.sort_order, dv.is_equipment,
               dv.calc_mode, dv.balance_uses_actual,
               mv.plate, mv.brand_model, mv.fuel_norm, mv.fuel_type
        FROM daily_vehicles dv
        JOIN master_vehicles mv ON mv.id = dv.vehicle_id
        WHERE dv.vehicle_id = ?
        """,
        (int(vehicle_id),),
    ).fetchone()
    return dict(row) if row is not None else None


def register_daily_vehicle(
    conn,
    plate,
    brand_model,
    fuel_norm,
    fuel_type,
    sheet_name,
    sort_order=0,
    is_equipment=0,
    calc_mode=CALC_KM,
    balance_uses_actual=0,
):
    # type: (...) -> int
    """Добавить/обновить машину в ежедневнике и в общем справочнике."""
    plate = str(plate or "").strip()
    if not plate:
        plate = str(sheet_name or "").strip()
    plate_key = norm.normalize_plate(plate)
    if not plate_key:
        plate_key = norm.normalize_key(plate)
    if not plate_key:
        raise ValueError("Не удалось определить ключ машины для %r" % (sheet_name,))
    brand_model = str(brand_model or "").strip()
    fuel_type = str(fuel_type or "").strip()
    fuel_norm = _num(fuel_norm)
    with core_db.transaction(conn):
        existing_daily = conn.execute(
            "SELECT vehicle_id FROM daily_vehicles WHERE sheet_name = ?",
            (str(sheet_name or plate).strip(),),
        ).fetchone()
        if existing_daily is not None:
            # Лист машины остаётся тем же, даже если в новом месячном файле
            # изменилось написание госномера. Иначе старые строки остаются
            # привязаны к машине, которой уже нет в ежедневнике.
            vehicle_id = int(existing_daily["vehicle_id"])
            conn.execute(
                """
                UPDATE master_vehicles
                SET brand_model = CASE WHEN ? <> '' THEN ? ELSE brand_model END,
                    fuel_norm = COALESCE(?, fuel_norm),
                    fuel_type = CASE WHEN ? <> '' THEN ? ELSE fuel_type END,
                    updated_at = datetime('now')
                WHERE id = ?
                """,
                (brand_model, brand_model, fuel_norm, fuel_type, fuel_type, vehicle_id),
            )
        else:
            row = conn.execute(
                "SELECT id FROM master_vehicles WHERE plate_key = ?", (plate_key,)
            ).fetchone()
            if row is None:
                cur = conn.execute(
                    """
                    INSERT INTO master_vehicles
                        (plate, plate_key, brand_model, fuel_norm, fuel_type)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (plate, plate_key, brand_model, fuel_norm, fuel_type),
                )
                vehicle_id = int(cur.lastrowid)
            else:
                vehicle_id = int(row["id"])
                conn.execute(
                    """
                    UPDATE master_vehicles
                    SET brand_model = CASE WHEN ? <> '' THEN ? ELSE brand_model END,
                        fuel_norm = COALESCE(?, fuel_norm),
                        fuel_type = CASE WHEN ? <> '' THEN ? ELSE fuel_type END,
                        updated_at = datetime('now')
                    WHERE id = ?
                    """,
                    (brand_model, brand_model, fuel_norm, fuel_type, fuel_type, vehicle_id),
                )
        conn.execute(
            """
            INSERT INTO daily_vehicles
                (vehicle_id, sheet_name, sort_order, is_equipment,
                 calc_mode, balance_uses_actual)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(sheet_name) DO UPDATE SET
                vehicle_id = excluded.vehicle_id,
                sort_order = excluded.sort_order,
                is_equipment = excluded.is_equipment,
                calc_mode = excluded.calc_mode,
                balance_uses_actual = excluded.balance_uses_actual
            """,
            (
                vehicle_id,
                str(sheet_name or plate).strip(),
                int(sort_order or 0),
                1 if is_equipment else 0,
                calc_mode if calc_mode in CALC_MODES else CALC_KM,
                1 if balance_uses_actual else 0,
            ),
        )
    return vehicle_id


def _first_opening(conn, vehicle_id, year, month):
    first = first_day(year, month).isoformat()
    row = conn.execute(
        """
        SELECT odometer_end, fuel_end, norm_per_100, norm_per_hour, fuel_type
        FROM daily_entries
        WHERE vehicle_id = ? AND date < ?
        ORDER BY date DESC LIMIT 1
        """,
        (int(vehicle_id), first),
    ).fetchone()
    return row


def _ensure_vehicle_month_nocommit(
    conn, month_row, vehicle, opening_odometer=None, opening_fuel=None
):
    vehicle_id = int(vehicle["vehicle_id"])
    existing = conn.execute(
        "SELECT COUNT(*) AS n FROM daily_entries WHERE month_id = ? AND vehicle_id = ?",
        (int(month_row["id"]), vehicle_id),
    ).fetchone()["n"]
    if existing:
        return _fill_missing_days_nocommit(conn, month_row, vehicle)
    year = int(month_row["year"])
    month = int(month_row["month"])
    previous = _first_opening(conn, vehicle_id, year, month)
    if opening_odometer is None:
        opening_odometer = previous["odometer_end"] if previous is not None else 0
    if opening_fuel is None:
        opening_fuel = previous["fuel_end"] if previous is not None else 0
    norm100 = previous["norm_per_100"] if previous is not None else vehicle.get("fuel_norm")
    norm_hour = previous["norm_per_hour"] if previous is not None else None
    fuel_type = (
        previous["fuel_type"]
        if previous is not None and previous["fuel_type"]
        else (vehicle.get("fuel_type") or "")
    )
    records = []
    for day in range(1, month_days(year, month) + 1):
        date = datetime.date(year, month, day).isoformat()
        records.append(
            (
                int(month_row["id"]),
                vehicle_id,
                date,
                fuel_type,
                "",
                norm100,
                norm_hour,
                opening_odometer,
                opening_fuel,
                None,
                None,
                None,
                None,
                None,
                None,
                None,
                0,
                0,
                "",
                0,
            )
        )
    conn.executemany(
        """
        INSERT INTO daily_entries
            (month_id, vehicle_id, date, fuel_type, waybill_no,
             norm_per_100, norm_per_hour, odometer_start, fuel_start,
             received, odometer_end, hours, mileage, norm_consumption,
             actual_consumption, fuel_end, actual_manual, fuel_end_manual,
             activity, has_data)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        records,
    )
    _recalc_vehicle_month_nocommit(conn, int(month_row["id"]), vehicle_id)
    return len(records)


def _fill_missing_days_nocommit(conn, month_row, vehicle):
    """Дописать отсутствующие календарные дни, не трогая введённые."""
    month_id = int(month_row["id"])
    vehicle_id = int(vehicle["vehicle_id"])
    year = int(month_row["year"])
    month = int(month_row["month"])
    existing = conn.execute(
        """
        SELECT date, norm_per_100, norm_per_hour, fuel_type,
               odometer_start, fuel_start
        FROM daily_entries
        WHERE month_id = ? AND vehicle_id = ?
        ORDER BY date
        """,
        (month_id, vehicle_id),
    ).fetchall()
    if not existing:
        return 0
    present = {row["date"] for row in existing}
    all_dates = [
        datetime.date(year, month, day).isoformat()
        for day in range(1, month_days(year, month) + 1)
    ]
    missing = [value for value in all_dates if value not in present]
    if not missing:
        return 0
    first = existing[0]
    norm100 = first["norm_per_100"]
    if norm100 is None:
        norm100 = vehicle.get("fuel_norm")
    norm_hour = first["norm_per_hour"]
    fuel_type = first["fuel_type"] or vehicle.get("fuel_type") or ""
    records = [
        (
            month_id,
            vehicle_id,
            date,
            fuel_type,
            "",
            norm100,
            norm_hour,
            first["odometer_start"],
            first["fuel_start"],
            None,
            None,
            None,
            None,
            None,
            None,
            None,
            0,
            0,
            "",
            0,
        )
        for date in missing
    ]
    conn.executemany(
        """
        INSERT INTO daily_entries
            (month_id, vehicle_id, date, fuel_type, waybill_no,
             norm_per_100, norm_per_hour, odometer_start, fuel_start,
             received, odometer_end, hours, mileage, norm_consumption,
             actual_consumption, fuel_end, actual_manual, fuel_end_manual,
             activity, has_data)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        records,
    )
    _recalc_vehicle_month_nocommit(conn, month_id, vehicle_id)
    return len(records)


def ensure_month_rows(conn, year, month, vehicle_ids=None):
    # type: (object, int, int, object) -> object
    """Создать отсутствующие строки дней на месяц для всех машин."""
    with core_db.transaction(conn):
        month_row = _ensure_month_nocommit(conn, year, month)
        vehicles = list_daily_vehicles(conn)
        if vehicle_ids is not None:
            wanted = {int(v) for v in vehicle_ids}
            vehicles = [v for v in vehicles if int(v["vehicle_id"]) in wanted]
        for vehicle in vehicles:
            _ensure_vehicle_month_nocommit(conn, month_row, vehicle)
        return month_row


def get_entries(conn, year, month, vehicle_id):
    # type: (object, int, int, int) -> list
    return conn.execute(
        """
        SELECT e.*, m.status AS month_status
        FROM daily_entries e
        JOIN daily_months m ON m.id = e.month_id
        WHERE e.vehicle_id = ? AND e.date >= ? AND e.date < ?
        ORDER BY e.date
        """,
        (
            int(vehicle_id),
            first_day(year, month).isoformat(),
            (last_day(year, month) + datetime.timedelta(days=1)).isoformat(),
        ),
    ).fetchall()


def _recalc_vehicle_month_nocommit(conn, month_id, vehicle_id):
    vehicle = get_daily_vehicle(conn, vehicle_id)
    if vehicle is None:
        return
    rows = conn.execute(
        """
        SELECT * FROM daily_entries
        WHERE month_id = ? AND vehicle_id = ?
        ORDER BY date
        """,
        (int(month_id), int(vehicle_id)),
    ).fetchall()
    if not rows:
        return
    calc_mode = vehicle.get("calc_mode") or CALC_KM
    balance_uses_actual = bool(vehicle.get("balance_uses_actual"))
    prev_odometer = 0.0
    prev_fuel = 0.0
    previous_norm100 = vehicle.get("fuel_norm")
    previous_norm_hour = None
    for index, row in enumerate(rows):
        if index == 0:
            start_odometer = _num(row["odometer_start"])
            start_fuel = _num(row["fuel_start"])
            if start_odometer is None:
                start_odometer = 0.0
            if start_fuel is None:
                start_fuel = 0.0
        else:
            start_odometer = prev_odometer
            start_fuel = prev_fuel
        norm100 = _num(row["norm_per_100"])
        if norm100 is None:
            norm100 = previous_norm100
        norm_hour = _num(row["norm_per_hour"])
        if norm_hour is None:
            norm_hour = previous_norm_hour
        if norm100 is not None:
            previous_norm100 = norm100
        if norm_hour is not None:
            previous_norm_hour = norm_hour
        mileage = _num(row["mileage"]) or 0.0
        hours = _num(row["hours"]) or 0.0
        received = _num(row["received"]) or 0.0
        if calc_mode == CALC_KM_HOURS:
            norm_consumption = mileage * (norm100 or 0.0) / 100.0 + hours * (norm_hour or 0.0)
        elif calc_mode == CALC_HOURS:
            norm_consumption = hours * (norm_hour or 0.0)
        else:
            norm_consumption = mileage * (norm100 or 0.0) / 100.0
        if row["actual_manual"] and row["actual_consumption"] is not None:
            actual = _num(row["actual_consumption"])
            if actual is None:
                actual = norm_consumption
        else:
            actual = norm_consumption
        if row["fuel_end_manual"] and row["fuel_end"] is not None:
            fuel_end = _num(row["fuel_end"])
            if fuel_end is None:
                fuel_end = start_fuel + received - (actual if balance_uses_actual else norm_consumption)
        else:
            fuel_end = start_fuel + received - (actual if balance_uses_actual else norm_consumption)
        odometer_end = start_odometer + mileage
        activity = str(row["activity"] or "").strip()
        # Вид деятельности заполняется только для дня, где есть пробег
        # (километраж) или заправка (приход топлива). Если ни того, ни
        # другого нет, автоматическую «Передачу э/э» убираем.
        # Явно введённые другие виды (например, полигон) не трогаем.
        if mileage > 0 or received > 0:
            if not activity:
                activity = DEFAULT_ACTIVITY
        elif activity == DEFAULT_ACTIVITY:
            activity = ""
        has_data = _has_data(
            row["waybill_no"], row["received"], row["mileage"], row["hours"], activity
        )
        conn.execute(
            """
            UPDATE daily_entries
            SET odometer_start = ?, fuel_start = ?, odometer_end = ?,
                norm_per_100 = ?, norm_per_hour = ?,
                norm_consumption = ?, actual_consumption = ?, fuel_end = ?,
                has_data = ?, activity = ?, updated_at = datetime('now')
            WHERE id = ?
            """,
            (
                start_odometer,
                start_fuel,
                odometer_end,
                norm100,
                norm_hour,
                norm_consumption,
                actual,
                fuel_end,
                has_data,
                activity,
                int(row["id"]),
            ),
        )
        prev_odometer = odometer_end
        prev_fuel = fuel_end

    # Ежедневник — первичный источник пробега. Сразу переносим максимальное
    # показание в справочник машин, чтобы план ТО и выпуск видели свежий
    # одометр без отдельного «Обновить всё».
    row = conn.execute(
        """
        SELECT MAX(
            CASE WHEN odometer_end IS NOT NULL
                 THEN odometer_end ELSE odometer_start END
        ) AS max_odometer
        FROM daily_entries
        WHERE vehicle_id = ? AND has_data = 1
        """,
        (int(vehicle_id),),
    ).fetchone()
    max_odometer = _num(row["max_odometer"]) if row is not None else None
    if max_odometer is not None:
        value = int(round(max_odometer))
        conn.execute(
            "UPDATE master_vehicles SET odometer_current = ?, "
            "updated_at = datetime('now') "
            "WHERE id = ? AND odometer_current < ?",
            (value, int(vehicle_id), value),
        )


def recalculate_vehicle_month(conn, year, month, vehicle_id):
    # type: (object, int, int, int) -> None
    month_row = _month_row(conn, year, month)
    if month_row is None:
        return
    with core_db.transaction(conn):
        _recalc_vehicle_month_nocommit(conn, int(month_row["id"]), int(vehicle_id))


def update_entry(conn, entry_id, **changes):
    # type: (object, int, ...) -> None
    """Изменить одно поле дня (или несколько) и пересчитать месяц."""
    unknown = [key for key in changes if key not in _DAILY_EDIT_FIELDS]
    if unknown:
        raise ValueError("Неизвестное поле ежедневника: %s" % ", ".join(unknown))
    with core_db.transaction(conn):
        row = conn.execute(
            "SELECT * FROM daily_entries WHERE id = ?", (int(entry_id),)
        ).fetchone()
        if row is None:
            raise ValueError("Строка ежедневника не найдена")
        assignments = []
        values = []
        actual_manual = int(row["actual_manual"])
        fuel_end_manual = int(row["fuel_end_manual"])
        for key, value in changes.items():
            if key in _NUMERIC_FIELDS:
                value = _num(value)
                if key == "actual_consumption":
                    if value is None:
                        actual_manual = 0
                    else:
                        actual_manual = 1
                if key == "fuel_end":
                    if value is None:
                        fuel_end_manual = 0
                    else:
                        fuel_end_manual = 1
            else:
                value = "" if value is None else str(value).strip()
            assignments.append("%s = ?" % key)
            values.append(value)
        if "actual_consumption" in changes:
            assignments.append("actual_manual = ?")
            values.append(actual_manual)
        if "fuel_end" in changes:
            assignments.append("fuel_end_manual = ?")
            values.append(fuel_end_manual)
        assignments.append("updated_at = datetime('now')")
        values.append(int(entry_id))
        conn.execute(
            "UPDATE daily_entries SET %s WHERE id = ?" % ", ".join(assignments),
            values,
        )
        _recalc_vehicle_month_nocommit(conn, int(row["month_id"]), int(row["vehicle_id"]))


def close_month(conn, year, month):
    # type: (object, int, int) -> tuple
    """Закрыть месяц, создать/подготовить следующий и перенести остатки."""
    year = int(year)
    month = int(month)
    with core_db.transaction(conn):
        current = _ensure_month_nocommit(conn, year, month)
        if current["status"] == "closed":
            next_year, next_month_number = next_month(year, month)
            return next_year, next_month_number
        # Убедиться, что все дни текущего месяца существуют.
        for vehicle in list_daily_vehicles(conn):
            _ensure_vehicle_month_nocommit(conn, current, vehicle)
        next_year, next_month_number = next_month(year, month)
        next_row = _ensure_month_nocommit(conn, next_year, next_month_number)
        for vehicle in list_daily_vehicles(conn):
            vehicle_id = int(vehicle["vehicle_id"])
            last = conn.execute(
                """
                SELECT odometer_end, fuel_end
                FROM daily_entries
                WHERE month_id = ? AND vehicle_id = ?
                ORDER BY date DESC LIMIT 1
                """,
                (int(current["id"]), vehicle_id),
            ).fetchone()
            opening_odometer = last["odometer_end"] if last is not None else 0
            opening_fuel = last["fuel_end"] if last is not None else 0
            existing = conn.execute(
                "SELECT COUNT(*) AS n FROM daily_entries WHERE month_id = ? AND vehicle_id = ?",
                (int(next_row["id"]), vehicle_id),
            ).fetchone()["n"]
            if existing == 0:
                _ensure_vehicle_month_nocommit(
                    conn,
                    next_row,
                    vehicle,
                    opening_odometer=opening_odometer,
                    opening_fuel=opening_fuel,
                )
            else:
                has_data = conn.execute(
                    """
                    SELECT COUNT(*) AS n FROM daily_entries
                    WHERE month_id = ? AND vehicle_id = ? AND has_data = 1
                    """,
                    (int(next_row["id"]), vehicle_id),
                ).fetchone()["n"]
                if not has_data:
                    # Следующий месяц ещё не заполнен — обновляем перенос.
                    first = conn.execute(
                        """
                        SELECT id FROM daily_entries
                        WHERE month_id = ? AND vehicle_id = ?
                        ORDER BY date LIMIT 1
                        """,
                        (int(next_row["id"]), vehicle_id),
                    ).fetchone()
                    if first is not None:
                        conn.execute(
                            """
                            UPDATE daily_entries
                            SET odometer_start = ?, fuel_start = ?,
                                updated_at = datetime('now')
                            WHERE id = ?
                            """,
                            (opening_odometer, opening_fuel, int(first["id"])),
                        )
                        _recalc_vehicle_month_nocommit(conn, int(next_row["id"]), vehicle_id)
        conn.execute(
            "UPDATE daily_months SET status = 'closed', closed_at = datetime('now') WHERE id = ?",
            (int(current["id"]),),
        )
        return next_year, next_month_number


def reopen_month(conn, year, month):
    # type: (object, int, int) -> None
    with core_db.transaction(conn):
        conn.execute(
            "UPDATE daily_months SET status = 'open', closed_at = NULL WHERE year = ? AND month = ?",
            (int(year), int(month)),
        )


def latest_month(conn):
    # type: (object) -> object
    today = datetime.date.today()
    next_year, next_month_number = next_month(today.year, today.month)
    row = conn.execute(
        "SELECT * FROM daily_months "
        "WHERE (year < ?) OR (year = ? AND month <= ?) "
        "ORDER BY year DESC, month DESC LIMIT 1",
        (next_year, next_year, next_month_number),
    ).fetchone()
    if row is not None:
        return row
    # Если в базе только «будущие» месяцы — вернуть самый ранний из них.
    return conn.execute(
        "SELECT * FROM daily_months ORDER BY year, month LIMIT 1"
    ).fetchone()


def default_month(conn, today=None):
    """Месяц для экранов «на сегодня»: текущий, иначе ближайший закрытый."""
    # type: (object, object) -> object
    today = today or datetime.date.today()
    current = conn.execute(
        "SELECT * FROM daily_months WHERE year = ? AND month = ?",
        (today.year, today.month),
    ).fetchone()
    if current is not None:
        return current
    closed = conn.execute(
        "SELECT * FROM daily_months WHERE status = 'closed' "
        "AND ((year < ?) OR (year = ? AND month <= ?)) "
        "ORDER BY year DESC, month DESC LIMIT 1",
        (today.year, today.year, today.month),
    ).fetchone()
    if closed is not None:
        return closed
    return latest_month(conn)
