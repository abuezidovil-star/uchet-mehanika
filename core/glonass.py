# -*- coding: utf-8 -*-
"""ГЛОНАСС: оборудование, показания, импорт, сравнение и API-коннектор."""

import csv
import datetime
import json
import os
import urllib.error
import urllib.parse
import urllib.request

from openpyxl import Workbook, load_workbook

from core import db as core_db
from core import norm


MODES = (
    ("manual", "Ручной ввод"),
    ("file", "Импорт файла"),
    ("api", "API-подключение"),
)
MODE_LABELS = dict(MODES)
SOURCES = ("ручной", "импорт", "API")


def _number(value):
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _int(value):
    number = _number(value)
    return int(round(number)) if number is not None else None


def _date(value):
    if isinstance(value, datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, datetime.date):
        return value.isoformat()
    text = str(value or "").strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d.%m.%y"):
        try:
            return datetime.datetime.strptime(text[:10], fmt).date().isoformat()
        except ValueError:
            continue
    return ""


def _clean(value):
    return str(value or "").strip()


# ---------------------------------------------------------------------------
# Настройки подключения
# ---------------------------------------------------------------------------


def get_settings(conn):
    row = conn.execute(
        "SELECT * FROM glonass_settings WHERE id = 1"
    ).fetchone()
    if row is None:
        return {
            "mode": "manual",
            "provider": "",
            "api_url": "",
            "api_token": "",
            "auto_sync": 0,
            "last_sync_at": "",
            "notes": "",
        }
    return dict(row)


def save_settings(conn, data):
    mode = _clean(data.get("mode")) or "manual"
    if mode not in MODE_LABELS:
        raise ValueError("Неизвестный режим подключения.")
    values = (
        mode,
        _clean(data.get("provider")),
        _clean(data.get("api_url")),
        _clean(data.get("api_token")),
        1 if data.get("auto_sync") else 0,
        _clean(data.get("notes")),
    )
    with core_db.transaction(conn):
        conn.execute(
            """
            INSERT INTO glonass_settings
                (id, mode, provider, api_url, api_token, auto_sync, notes,
                 updated_at)
            VALUES (1, ?, ?, ?, ?, ?, ?, datetime('now'))
            ON CONFLICT(id) DO UPDATE SET
                mode = excluded.mode,
                provider = excluded.provider,
                api_url = excluded.api_url,
                api_token = excluded.api_token,
                auto_sync = excluded.auto_sync,
                notes = excluded.notes,
                updated_at = datetime('now')
            """,
            values,
        )


def connection_status(conn):
    settings = get_settings(conn)
    devices = len(list_devices(conn))
    readings = len(list_readings(conn))
    issues = len([r for r in list_readings(conn) if r["issues"]])
    mode = settings["mode"]
    if mode == "api":
        ready = bool(settings["api_url"] and settings["api_token"])
        label = "API настроен" if ready else "API не настроен"
    else:
        ready = True
        label = MODE_LABELS.get(mode, mode)
    return {
        "mode": mode,
        "mode_label": label,
        "ready": ready,
        "devices": devices,
        "readings": readings,
        "issues": issues,
        "last_sync_at": settings["last_sync_at"],
        "provider": settings["provider"],
        "api_url": settings["api_url"],
    }


# ---------------------------------------------------------------------------
# Оборудование
# ---------------------------------------------------------------------------


def list_devices(conn):
    return conn.execute(
        """
        SELECT d.*, mv.plate, mv.brand_model
        FROM glonass_devices d
        JOIN master_vehicles mv ON mv.id = d.vehicle_id
        ORDER BY mv.plate
        """
    ).fetchall()


def save_device(conn, data, device_id=None):
    vehicle_id = data.get("vehicle_id")
    if not vehicle_id:
        raise ValueError("Выберите автомобиль.")
    existing = conn.execute(
        "SELECT id FROM glonass_devices WHERE vehicle_id = ?",
        (int(vehicle_id),),
    ).fetchone()
    if existing is not None and (
        device_id is None or int(existing["id"]) != int(device_id)
    ):
        raise ValueError("У этого автомобиля уже есть оборудование ГЛОНАСС.")
    fields = (
        int(vehicle_id),
        _clean(data.get("provider")),
        _clean(data.get("device_id")),
        _clean(data.get("imei")),
        _clean(data.get("sim")),
        _clean(data.get("installed_at")),
        1 if data.get("active", True) else 0,
        _clean(data.get("notes")),
    )
    with core_db.transaction(conn):
        if device_id:
            conn.execute(
                "UPDATE glonass_devices SET vehicle_id = ?, provider = ?, "
                "device_id = ?, imei = ?, sim = ?, installed_at = ?, "
                "active = ?, notes = ?, updated_at = datetime('now') "
                "WHERE id = ?",
                fields + (int(device_id),),
            )
        else:
            conn.execute(
                "INSERT INTO glonass_devices "
                "(vehicle_id, provider, device_id, imei, sim, installed_at, "
                " active, notes) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                fields,
            )
        if fields[6]:
            conn.execute(
                "UPDATE master_vehicles SET has_glonass = 1 WHERE id = ?",
                (int(vehicle_id),),
            )


def delete_device(conn, device_id):
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM glonass_devices WHERE id = ?", (int(device_id),)
        )


# ---------------------------------------------------------------------------
# Показания и сравнение с ежедневником
# ---------------------------------------------------------------------------


def _daily_for(conn, vehicle_id, reading_date):
    return conn.execute(
        """
        SELECT e.*, m.year, m.month
        FROM daily_entries e
        JOIN daily_months m ON m.id = e.month_id
        WHERE e.vehicle_id = ? AND e.date = ?
        LIMIT 1
        """,
        (int(vehicle_id), str(reading_date)),
    ).fetchone()


def _compare(reading, daily):
    issues = []
    odo_diff = None
    fuel_diff = None
    if daily is None:
        return {
            "daily_odometer": None,
            "daily_fuel": None,
            "odo_diff": None,
            "fuel_diff": None,
            "issues": [],
        }
    daily_odo = daily["odometer_end"]
    if daily_odo is None:
        start = daily["odometer_start"]
        mileage = daily["mileage"]
        if start is not None:
            daily_odo = float(start) + float(mileage or 0)
    reading_odo = reading["odometer_km"]
    if daily_odo is not None and reading_odo is not None:
        odo_diff = round(float(reading_odo) - float(daily_odo), 2)
        if abs(odo_diff) > 2:
            issues.append(
                "ГЛОНАСС: пробег %.1f км, в ежедневнике %.1f км."
                % (float(reading_odo), float(daily_odo))
            )
    daily_fuel = daily["actual_consumption"]
    reading_fuel = reading["fuel_l"]
    if daily_fuel is not None and reading_fuel is not None:
        fuel_diff = round(float(reading_fuel) - float(daily_fuel), 2)
        threshold = max(2.0, float(daily_fuel) * 0.1)
        if abs(fuel_diff) > threshold:
            issues.append(
                "ГЛОНАСС: расход %.1f л, в ежедневнике %.1f л."
                % (float(reading_fuel), float(daily_fuel))
            )
    return {
        "daily_odometer": daily_odo,
        "daily_fuel": daily_fuel,
        "odo_diff": odo_diff,
        "fuel_diff": fuel_diff,
        "issues": issues,
    }


def _reading_dict(conn, row):
    reading = dict(row)
    daily = _daily_for(conn, reading["vehicle_id"], reading["reading_date"])
    reading.update(_compare(reading, daily))
    return reading


def list_readings(conn, year=None, month=None):
    clauses = []
    params = []
    if year:
        clauses.append("substr(r.reading_date, 1, 4) = ?")
        params.append(str(year))
    if month:
        clauses.append("substr(r.reading_date, 6, 2) = ?")
        params.append("%02d" % int(month))
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    rows = conn.execute(
        """
        SELECT r.*, mv.plate, mv.brand_model
        FROM glonass_readings r
        JOIN master_vehicles mv ON mv.id = r.vehicle_id
        %s
        ORDER BY r.reading_date DESC, mv.plate, r.id DESC
        """
        % where,
        params,
    ).fetchall()
    return [_reading_dict(conn, row) for row in rows]


def for_waybill(conn, vehicle_id, date):
    row = conn.execute(
        """
        SELECT r.*, mv.plate, mv.brand_model
        FROM glonass_readings r
        JOIN master_vehicles mv ON mv.id = r.vehicle_id
        WHERE r.vehicle_id = ? AND r.reading_date = ?
        LIMIT 1
        """,
        (int(vehicle_id), str(date)),
    ).fetchone()
    if row is None:
        return None
    return _reading_dict(conn, row)


def save_reading(conn, data, reading_id=None, overwrite=False):
    vehicle_id = data.get("vehicle_id")
    reading_date = _date(data.get("reading_date"))
    if not vehicle_id:
        raise ValueError("Выберите автомобиль.")
    if not reading_date:
        raise ValueError("Укажите дату показания.")
    fields = (
        int(vehicle_id),
        reading_date,
        _number(data.get("odometer_km")),
        _number(data.get("fuel_l")),
        _number(data.get("engine_hours")),
        _number(data.get("moving_hours")),
        _number(data.get("idle_hours")),
        _int(data.get("trips")),
        _number(data.get("avg_speed")),
        _number(data.get("max_speed")),
        _clean(data.get("source")) or "ручной",
        _clean(data.get("notes")),
    )
    if not any(fields[2:10]):
        raise ValueError("Укажите хотя бы один показатель ГЛОНАСС.")
    existing = conn.execute(
        "SELECT id FROM glonass_readings WHERE vehicle_id = ? "
        "AND reading_date = ?",
        (int(vehicle_id), reading_date),
    ).fetchone()
    if existing is not None:
        if reading_id is None and not overwrite:
            raise ValueError(
                "Показание за эту дату уже есть. Откройте его для изменения."
            )
        if reading_id is not None and int(existing["id"]) != int(reading_id):
            raise ValueError("За эту дату у автомобиля уже есть показание.")
    with core_db.transaction(conn):
        if reading_id:
            conn.execute(
                "UPDATE glonass_readings SET vehicle_id = ?, "
                "reading_date = ?, odometer_km = ?, fuel_l = ?, "
                "engine_hours = ?, moving_hours = ?, idle_hours = ?, "
                "trips = ?, avg_speed = ?, max_speed = ?, source = ?, "
                "notes = ?, updated_at = datetime('now') WHERE id = ?",
                fields + (int(reading_id),),
            )
        elif existing is not None:
            conn.execute(
                "UPDATE glonass_readings SET vehicle_id = ?, "
                "reading_date = ?, odometer_km = ?, fuel_l = ?, "
                "engine_hours = ?, moving_hours = ?, idle_hours = ?, "
                "trips = ?, avg_speed = ?, max_speed = ?, source = ?, "
                "notes = ?, updated_at = datetime('now') WHERE id = ?",
                fields + (int(existing["id"]),),
            )
        else:
            conn.execute(
                "INSERT INTO glonass_readings "
                "(vehicle_id, reading_date, odometer_km, fuel_l, "
                " engine_hours, moving_hours, idle_hours, trips, "
                " avg_speed, max_speed, source, notes) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                fields,
            )
        conn.execute(
            "UPDATE master_vehicles SET has_glonass = 1 WHERE id = ?",
            (int(vehicle_id),),
        )


def delete_reading(conn, reading_id):
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM glonass_readings WHERE id = ?", (int(reading_id),)
        )


# ---------------------------------------------------------------------------
# Импорт из Excel/CSV и шаблон
# ---------------------------------------------------------------------------


_HEADER_ALIASES = {
    "date": ("дата", "date", "день", "датапоказания"),
    "plate": ("госномер", "номер", "автомобиль", "plate", "госномертс",
              "номернойзнак", "тс"),
    "odometer_km": ("пробег", "одометр", "пробегкм", "odometer",
                    "одометркм", "пробегзасутки", "общийпробег"),
    "fuel_l": ("топливо", "расход", "расходл", "fuel", "топливол",
               "расходтоплива"),
    "engine_hours": ("моточасы", "моточас", "enginehours", "наработка"),
    "moving_hours": ("вдвижении", "движение", "movinghours",
                     "времявдвижении"),
    "idle_hours": ("простой", "idlehours", "времяпростоя"),
    "trips": ("поездки", "рейсы", "trips", "количествопоездок"),
    "avg_speed": ("средняяскорость", "avgspeed"),
    "max_speed": ("максимальнаяскорость", "maxspeed", "макскорость"),
    "notes": ("примечание", "комментарий", "notes"),
}


def _norm_header(value):
    text = str(value or "").lower().replace("ё", "е")
    for char in " \t\n\r.,;:/\\-_()[]":
        text = text.replace(char, "")
    return text


def _header_map(header_row):
    result = {}
    for index, value in enumerate(header_row):
        key = _norm_header(value)
        if not key:
            continue
        for field, aliases in _HEADER_ALIASES.items():
            if key in aliases or any(alias == key for alias in aliases):
                result[field] = index
                break
    return result


def _rows_from_file(path):
    extension = os.path.splitext(path)[1].lower()
    if extension in (".xlsx", ".xlsm"):
        workbook = load_workbook(path, read_only=True, data_only=True)
        sheet = workbook.active
        rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        workbook.close()
        return rows
    if extension == ".csv":
        last_error = None
        for encoding in ("utf-8-sig", "cp1251", "utf-8"):
            try:
                with open(path, "r", encoding=encoding, newline="") as file:
                    return list(csv.reader(file, delimiter=";"))
            except UnicodeDecodeError as exc:
                last_error = exc
        if last_error is not None:
            raise ValueError("Не удалось прочитать CSV: %s" % last_error)
    raise ValueError("Поддерживаются файлы .xlsx и .csv.")


def _vehicle_index(conn):
    index = {}
    for row in conn.execute(
        "SELECT id, plate, plate_key FROM master_vehicles"
    ):
        index[str(row["plate_key"] or "")] = int(row["id"])
        index[norm.normalize_plate(row["plate"] or "")] = int(row["id"])
    return index


def import_readings(conn, path):
    rows = _rows_from_file(path)
    if not rows:
        raise ValueError("Файл пуст.")
    header_index = None
    mapping = {}
    for index, row in enumerate(rows[:15]):
        mapping = _header_map(row)
        if "date" in mapping and (
            "plate" in mapping or "odometer_km" in mapping
        ):
            header_index = index
            break
    if header_index is None:
        raise ValueError(
            "Не найдены колонки «Дата» и «Госномер» (или «Пробег»)."
        )
    vehicles = _vehicle_index(conn)
    imported = updated = skipped = 0
    errors = []
    for row_number, row in enumerate(rows[header_index + 1:], start=header_index + 2):
        if not any(str(value or "").strip() for value in row):
            continue

        def value(field):
            index = mapping.get(field)
            if index is None or index >= len(row):
                return None
            return row[index]

        plate = _clean(value("plate"))
        vehicle_id = vehicles.get(norm.normalize_plate(plate)) if plate else None
        if vehicle_id is None and value("vehicle_id") is not None:
            vehicle_id = _int(value("vehicle_id"))
        if vehicle_id is None:
            skipped += 1
            errors.append(
                "Строка %d: автомобиль «%s» не найден." % (row_number, plate)
            )
            continue
        reading_date = _date(value("date"))
        if not reading_date:
            skipped += 1
            errors.append("Строка %d: не распознана дата." % row_number)
            continue
        data = {
            "vehicle_id": vehicle_id,
            "reading_date": reading_date,
            "odometer_km": value("odometer_km"),
            "fuel_l": value("fuel_l"),
            "engine_hours": value("engine_hours"),
            "moving_hours": value("moving_hours"),
            "idle_hours": value("idle_hours"),
            "trips": value("trips"),
            "avg_speed": value("avg_speed"),
            "max_speed": value("max_speed"),
            "notes": _clean(value("notes")),
            "source": "импорт",
        }
        existed = conn.execute(
            "SELECT id FROM glonass_readings WHERE vehicle_id = ? "
            "AND reading_date = ?",
            (vehicle_id, reading_date),
        ).fetchone()
        try:
            save_reading(conn, data, overwrite=True)
        except ValueError as exc:
            skipped += 1
            errors.append("Строка %d: %s" % (row_number, exc))
            continue
        if existed is not None:
            updated += 1
        else:
            imported += 1
    return {
        "imported": imported,
        "updated": updated,
        "skipped": skipped,
        "errors": errors,
    }


def save_template(conn, path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "ГЛОНАСС"
    headers = [
        "Дата",
        "Госномер",
        "Пробег, км",
        "Расход, л",
        "Моточасы",
        "В движении, ч",
        "Простой, ч",
        "Поездки",
        "Примечание",
    ]
    sheet.append(headers)
    for row in conn.execute(
        "SELECT plate FROM master_vehicles ORDER BY plate LIMIT 3"
    ):
        sheet.append(["", row["plate"], "", "", "", "", "", "", ""])
    for column, width in zip("ABCDEFGHI", (14, 20, 14, 12, 12, 14, 12, 10, 30)):
        sheet.column_dimensions[column].width = width
    workbook.save(path)
    return path


# ---------------------------------------------------------------------------
# Универсальный API-коннектор
# ---------------------------------------------------------------------------


def _api_request(conn, params=None, timeout=15):
    settings = get_settings(conn)
    url = settings["api_url"].strip()
    if not url:
        raise ValueError("В настройках подключения не указан адрес API.")
    if params:
        query = urllib.parse.urlencode(params)
        url = url + ("&" if "?" in url else "?") + query
    request = urllib.request.Request(url)
    token = settings["api_token"].strip()
    if token:
        request.add_header("Authorization", "Bearer " + token)
    request.add_header("Accept", "application/json")
    with urllib.request.urlopen(request, timeout=timeout) as response:
        return response.read().decode("utf-8")


def test_connection(conn):
    settings = get_settings(conn)
    if settings["mode"] != "api":
        return True, (
            "Режим «%s»: подключение не требуется, данные вводятся "
            "вручную или импортом." % MODE_LABELS.get(
                settings["mode"], settings["mode"]
            )
        )
    if not settings["api_url"] or not settings["api_token"]:
        return False, "Укажите адрес API и токен."
    try:
        _api_request(conn)
    except Exception as exc:  # noqa: BLE001
        return False, "Ошибка подключения: %s" % exc
    return True, "Соединение с API установлено."


def _payload_rows(payload):
    if isinstance(payload, list):
        return payload
    if isinstance(payload, dict):
        for key in ("readings", "data", "items", "result"):
            value = payload.get(key)
            if isinstance(value, list):
                return value
    return []


def _api_row(data):
    return {
        "plate": data.get("plate") or data.get("Госномер")
        or data.get("vehicle") or data.get("Автомобиль") or "",
        "date": data.get("date") or data.get("Дата") or "",
        "odometer_km": data.get("odometer_km", data.get("Пробег")),
        "fuel_l": data.get("fuel_l", data.get("Расход")),
        "engine_hours": data.get("engine_hours", data.get("Моточасы")),
        "moving_hours": data.get("moving_hours", data.get("В движении")),
        "idle_hours": data.get("idle_hours", data.get("Простой")),
        "trips": data.get("trips", data.get("Поездки")),
        "avg_speed": data.get("avg_speed", data.get("Средняя скорость")),
        "max_speed": data.get("max_speed", data.get("Макс скорость")),
        "notes": data.get("notes", data.get("Примечание", "")),
    }


def sync(conn, date_from=None, date_to=None):
    settings = get_settings(conn)
    if settings["mode"] != "api":
        raise ValueError(
            "Синхронизация доступна только в режиме «API-подключение»."
        )
    if not settings["api_url"] or not settings["api_token"]:
        raise ValueError("Укажите адрес API и токен.")
    today = datetime.date.today()
    date_to = date_to or today.isoformat()
    date_from = date_from or (
        today.replace(day=1).isoformat()
    )
    raw = _api_request(
        conn, {"date_from": date_from, "date_to": date_to}
    )
    payload = json.loads(raw)
    items = _payload_rows(payload)
    vehicles = _vehicle_index(conn)
    imported = updated = skipped = 0
    errors = []
    for index, item in enumerate(items, start=1):
        if not isinstance(item, dict):
            skipped += 1
            continue
        row = _api_row(item)
        vehicle_id = vehicles.get(
            norm.normalize_plate(str(row["plate"] or ""))
        )
        reading_date = _date(row["date"])
        if vehicle_id is None or not reading_date:
            skipped += 1
            errors.append("Запись %d: не найден автомобиль или дата." % index)
            continue
        existed = conn.execute(
            "SELECT id FROM glonass_readings WHERE vehicle_id = ? "
            "AND reading_date = ?",
            (vehicle_id, reading_date),
        ).fetchone()
        try:
            save_reading(
                conn,
                {
                    "vehicle_id": vehicle_id,
                    "reading_date": reading_date,
                    "odometer_km": row["odometer_km"],
                    "fuel_l": row["fuel_l"],
                    "engine_hours": row["engine_hours"],
                    "moving_hours": row["moving_hours"],
                    "idle_hours": row["idle_hours"],
                    "trips": row["trips"],
                    "avg_speed": row["avg_speed"],
                    "max_speed": row["max_speed"],
                    "notes": row["notes"],
                    "source": "API",
                },
                overwrite=True,
            )
        except ValueError as exc:
            skipped += 1
            errors.append("Запись %d: %s" % (index, exc))
            continue
        if existed is not None:
            updated += 1
        else:
            imported += 1
    with core_db.transaction(conn):
        conn.execute(
            "UPDATE glonass_settings SET last_sync_at = datetime('now') "
            "WHERE id = 1"
        )
    return {
        "imported": imported,
        "updated": updated,
        "skipped": skipped,
        "errors": errors,
    }


__all__ = [
    "MODES",
    "MODE_LABELS",
    "SOURCES",
    "get_settings",
    "save_settings",
    "connection_status",
    "list_devices",
    "save_device",
    "delete_device",
    "list_readings",
    "for_waybill",
    "save_reading",
    "delete_reading",
    "import_readings",
    "save_template",
    "test_connection",
    "sync",
]
