# -*- coding: utf-8 -*-
"""Заполнение оригинальных DOCX-бланков журналов (Приложения № 2, 3, 6, 7, 8, 13).

Модуль берёт оригинальный бланк из ``templates/appendices/Приложение № N.docx``,
подставляет организацию и период, заполняет таблицу журнала данными из базы
SQLite и сохраняет готовый файл в ``Документы\\Учёт механика\\Приложения\\
Приложение № N`` (или в ``out_dir``). Оригинальный бланк не изменяется.

Что откуда берётся
------------------
* № 13 «Журнал медосмотров» — ``medical_checks`` + ``master_drivers``
  (дата, ФИО, табельный номер, медработник). Время осмотра в бланке не
  выводится: отдельной графы «Время» в оригинальной форме нет. Жалобы,
  температура, АД, проба и пульс подставляются, только если они есть в
  ``notes`` (например,
  «АД 120/80, пульс 76, температура 36,6»); иначе ячейки остаются пустыми.
  Если осмотр не «допущен», причина направления берётся из ``notes``/``result``.
* № 7 «Журнал учёта автомобильных шин» — ``tire_tires`` +
  ``tire_installations`` + ``master_vehicles`` (+ водитель, закреплённый за
  машиной). В журнал попадают установки, а также шины, числившиеся на ТС
  в течение периода: ``дата установки <= конец периода`` и
  ``дата снятия пуста или >= начало периода``. Поэтому журнал за ноябрь
  показывает шины, установленные в июле и ещё числящиеся на машинах.
* № 6 «Журнал учёта АКБ» — ``tire_batteries`` +
  ``tire_battery_installations`` + ``master_vehicles``; правило периода то же.
  Если АКБ не заведены, формируется пустой бланк.
* № 8 «Журнал движения путевых листов» — ``fleet_waybills`` за период
  (+ ``master_vehicles`` / ``master_drivers``), fallback: ``gsm_waybills``,
  затем ``waybill_forms`` + ``pretrip_checks``. Сортировка по дате и номеру.
* № 2 «Журнал регистрации выхода (возвращения) ТС» — ``gsm_departures``
  (там есть и выезд, и возврат), обогащение ``pretrip_checks``
  (техсостояние, одометр, время) и ``waybill_forms`` (цель/маршрут).
  Если маршрут в путевом листе состоит из нескольких рейсов через «;», в
  узкую графу «Цель и маршрут» пишется первый рейс и многоточие; полный
  маршрут остаётся в путевом листе.
  Fallback: ``fleet_waybills``, затем ``waybill_forms`` + ``pretrip_checks``.
* № 3 «Журнал учёта ДТП» — ``incidents`` за период (обе таблицы: раздел 1
  и раздел 2). При отсутствии записей — пустой бланк.

Что делается с бланком
----------------------
* сохраняются шрифты, таблицы, объединения ячеек, поля и ориентация;
* новые строки — копии строки-образца (стиль, границы, формат ячеек);
* данные в строках печатаются Times New Roman 9 pt: пустые строки бланка
  рассчитаны на рукописное заполнение (14–16 pt), а машинный текст такого
  кегля не помещается в узкие графы (дата, ФИО, маршрут);
* при нехватке строк они добавляются, при отсутствии данных остаётся
  исходное число пустых строк бланка;
* шапка таблиц помечается как повторяющаяся на каждой странице;
* убираются заглушки: «Город» (город из реквизитов, если заполнен, иначе
  строка для ручного заполнения), «0000» (год/даты), «ОБРАЗЕЦ ФОРМЫ ЖУРНАЛА»,
  подставляются подразделение, период в заголовок журнала и даты
  «Начат/Окончен»;
* для № 3 «Владелец транспортного средства» / «Адрес владельца» дополняются
  из реквизитов организации (``org.*`` в ``app_state``).

Публичный интерфейс: :class:`AppendixError`, :func:`generate`; вспомогательно
— :func:`default_out_dir`, :func:`template_path`, :data:`APPENDICES`.
"""

import calendar
import copy
import datetime
import os
import re
import sqlite3
import tempfile
import urllib.parse

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from . import db as core_db
from . import norm

__all__ = [
    "APPENDICES",
    "AppendixError",
    "default_out_dir",
    "generate",
    "template_path",
]

APP_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATES_DIR = os.path.join(APP_ROOT, "templates", "appendices")
APPENDICES = (2, 3, 6, 7, 8, 13)

MONTHS = (
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
)

#: Таблицы, по которым проверяется, что файл — база «Учёт механика».
_APP_TABLES = (
    "master_vehicles", "master_drivers", "waybill_forms", "fleet_waybills",
    "gsm_departures", "medical_checks", "incidents", "tire_tires",
    "tire_batteries", "pretrip_checks",
)


class AppendixError(Exception):
    """Не удалось сформировать приложение (понятная ошибка для пользователя)."""


# ---------------------------------------------------------------------------
# Мелкие преобразования значений
# ---------------------------------------------------------------------------


def _clean(value):
    # type: (object) -> str
    if value is None:
        return ""
    return str(value).replace("\xa0", " ").strip()


def _first(*values):
    # type: (*object) -> str
    for value in values:
        text = _clean(value)
        if text:
            return text
    return ""


def _int_or_none(value):
    # type: (object) -> object
    if value is None or value == "":
        return None
    try:
        return int(value)
    except (TypeError, ValueError):
        try:
            return int(float(value))
        except (TypeError, ValueError):
            return None


def _date_iso(value):
    # type: (object) -> str
    """Приводит дату к ``ГГГГ-ММ-ДД``; непонятное значение — пустая строка."""
    text = _clean(value)
    if not text:
        return ""
    match = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", text)
    if match:
        try:
            return datetime.date(
                int(match.group(1)), int(match.group(2)), int(match.group(3))
            ).isoformat()
        except ValueError:
            return ""
    match = re.match(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{4})", text)
    if match:
        try:
            return datetime.date(
                int(match.group(3)), int(match.group(2)), int(match.group(1))
            ).isoformat()
        except ValueError:
            return ""
    return ""


def _fmt_date(value):
    # type: (object) -> str
    iso = _date_iso(value)
    if iso:
        return datetime.date(int(iso[:4]), int(iso[5:7]), int(iso[8:10])).strftime(
            "%d.%m.%Y"
        )
    return _clean(value)


def _fmt_date_short(value):
    # type: (object) -> str
    """Дата ``ДД.ММ.ГГ`` — для самых узких граф журнала."""
    iso = _date_iso(value)
    if iso:
        return datetime.date(int(iso[:4]), int(iso[5:7]), int(iso[8:10])).strftime(
            "%d.%m.%y"
        )
    return _clean(value)


def _year_of(value):
    # type: (object) -> str
    iso = _date_iso(value)
    if iso:
        return iso[:4]
    match = re.match(r"^(\d{4})", _clean(value))
    return match.group(1) if match else ""


def _fmt_time(value):
    # type: (object) -> str
    text = _clean(value)
    if not text:
        return ""
    match = re.match(r"^(\d{1,2})[:.](\d{2})", text)
    if match:
        hour = int(match.group(1))
        minute = int(match.group(2))
        if hour <= 23 and minute <= 59:
            return "%02d:%02d" % (hour, minute)
    return text


def _fmt_int(value):
    # type: (object) -> str
    if value is None or value == "":
        return ""
    number = _int_or_none(value)
    if number is not None:
        return "%d" % number
    return _clean(value)


def _note_join(*parts):
    # type: (*object) -> str
    items = []
    for part in parts:
        text = _clean(part)
        if text and text not in items:
            items.append(text)
    return "; ".join(items)


def _short_route(value):
    # type: (object) -> str
    """Первый рейс маршрута для узкой графы «Цель и маршрут»."""
    text = _clean(value)
    if not text:
        return ""
    parts = [part.strip() for part in text.split(";") if part.strip()]
    if len(parts) <= 1:
        return text
    return parts[0] + " …"


def _is_active(value):
    # type: (object) -> bool
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip().lower() not in ("0", "false", "нет", "no", "")
    return bool(value)


# ---------------------------------------------------------------------------
# Период, имя файла, пути
# ---------------------------------------------------------------------------


def _validate_number(number):
    # type: (object) -> int
    try:
        if isinstance(number, bool):
            raise ValueError
        if isinstance(number, float) and not number.is_integer():
            raise ValueError
        number_i = int(number)
    except (TypeError, ValueError):
        raise AppendixError(
            "Некорректный номер приложения: %r. Доступны: 2, 3, 6, 7, 8, 13."
            % (number,)
        )
    if number_i not in APPENDICES:
        raise AppendixError(
            "Приложение № %d не поддерживается DOCX-генератором. "
            "Доступны: 2, 3, 6, 7, 8, 13." % number_i
        )
    return number_i


def _period(year, month):
    # type: (object, object) -> tuple
    """Проверить период и вернуть ``(год, месяц|None, начало, конец)``."""
    try:
        if isinstance(year, bool):
            raise ValueError
        year_i = int(year)
    except (TypeError, ValueError):
        raise AppendixError("Некорректный год: %r. Укажите год числом." % (year,))
    if year_i < 1900 or year_i > 2200:
        raise AppendixError(
            "Некорректный год: %d. Укажите год в диапазоне 1900–2200." % year_i
        )
    if month in (None, ""):
        return (
            year_i,
            None,
            datetime.date(year_i, 1, 1),
            datetime.date(year_i, 12, 31),
        )
    try:
        if isinstance(month, bool):
            raise ValueError
        month_i = int(month)
    except (TypeError, ValueError):
        raise AppendixError(
            "Некорректный месяц: %r. Укажите число от 1 до 12 или None для года."
            % (month,)
        )
    if month_i < 1 or month_i > 12:
        raise AppendixError(
            "Некорректный месяц: %d. Укажите число от 1 до 12 или None для года."
            % month_i
        )
    last_day = calendar.monthrange(year_i, month_i)[1]
    return (
        year_i,
        month_i,
        datetime.date(year_i, month_i, 1),
        datetime.date(year_i, month_i, last_day),
    )


def _period_phrase(year, month):
    # type: (int, object) -> str
    if month is None:
        return "%d год" % year
    return "%s %d" % (MONTHS[int(month) - 1], year)


def _period_title(year, month):
    # type: (int, object) -> str
    """Период для заголовка журнала: «за ноябрь 2026 г.» / «за 2026 год»."""
    if month is None:
        return "за %d год" % year
    return "за %s %d г." % (MONTHS[int(month) - 1], year)


def _filename(number, year, month):
    # type: (int, int, object) -> str
    return "Приложение № %d за %s.docx" % (number, _period_phrase(year, month))


def template_path(number):
    # type: (object) -> str
    """Путь к оригинальному бланку приложения."""
    number_i = _validate_number(number)
    return os.path.join(TEMPLATES_DIR, "Приложение № %d.docx" % number_i)


def default_out_dir(number):
    # type: (object) -> str
    """Папка результатов по умолчанию: ``Документы\\Учёт механика\\Приложения\\Приложение № N``."""
    number_i = _validate_number(number)
    try:
        from . import appendices_catalog as catalog

        root = catalog.default_output_root()
    except Exception:
        root = os.path.join(
            os.path.expanduser("~"), "Documents", "Учёт механика", "Приложения"
        )
    return os.path.join(root, "Приложение № %d" % number_i)


# ---------------------------------------------------------------------------
# База данных
# ---------------------------------------------------------------------------


def _table_exists(conn, name):
    # type: (sqlite3.Connection, str) -> bool
    try:
        row = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type IN ('table', 'view') "
            "AND name = ? LIMIT 1",
            (name,),
        ).fetchone()
    except sqlite3.Error:
        return False
    return row is not None


def _fetch(conn, sql, params=()):
    # type: (sqlite3.Connection, str, tuple) -> list
    """Выполнить SELECT и вернуть список словарей (независимо от row_factory)."""
    cursor = conn.execute(sql, params)
    names = [item[0] for item in (cursor.description or [])]
    result = []
    for row in cursor.fetchall():
        if isinstance(row, sqlite3.Row):
            result.append(dict(zip(names, tuple(row))))
        elif isinstance(row, dict):
            result.append(dict(row))
        else:
            result.append(dict(zip(names, tuple(row))))
    return result


def _open_db(source_path, conn):
    # type: (object, object) -> tuple
    """Открыть базу только на чтение. Возвращает ``(conn, own)``."""
    if conn is not None:
        return conn, False
    path = source_path or core_db.db_path()
    if not os.path.isfile(path):
        raise AppendixError(
            "Не найдена база данных: %s. Укажите верный путь в source_path "
            "или сформируйте базу." % path
        )
    db_conn = None
    try:
        quoted = urllib.parse.quote(
            os.path.abspath(path).replace("\\", "/"), safe="/:"
        )
        db_conn = sqlite3.connect("file:%s?mode=ro" % quoted, uri=True, timeout=10.0)
        db_conn.execute("SELECT 1 FROM sqlite_master LIMIT 1").fetchone()
        return db_conn, True
    except sqlite3.Error:
        if db_conn is not None:
            try:
                db_conn.close()
            except sqlite3.Error:
                pass
    try:
        db_conn = sqlite3.connect(path, timeout=10.0)
        db_conn.execute("SELECT 1 FROM sqlite_master LIMIT 1").fetchone()
    except sqlite3.Error as exc:
        raise AppendixError(
            "Не удалось открыть базу данных «%s»: %s" % (path, exc)
        )
    return db_conn, True


def _ensure_app_db(conn, source_path=None):
    # type: (sqlite3.Connection, object) -> None
    if any(_table_exists(conn, name) for name in _APP_TABLES):
        return
    label = source_path or core_db.db_path()
    raise AppendixError(
        "Файл «%s» не похож на базу «Учёт механика»: в нём нет таблиц "
        "приложения (машин, водителей, путевых листов и т. п.)." % label
    )


def _org_settings(conn):
    # type: (sqlite3.Connection) -> dict
    try:
        from . import orgs as core_orgs

        data = core_orgs.get_org(conn) or {}
    except Exception:
        return {}
    return dict((str(key), _clean(value)) for key, value in data.items())


def _most_common_text(conn, sql):
    # type: (sqlite3.Connection, str) -> str
    try:
        rows = _fetch(conn, sql)
    except sqlite3.Error:
        return ""
    counts = {}
    order = []
    for row in rows:
        value = ""
        for item in row.values():
            text = _clean(item)
            if text:
                value = text
                break
        if not value:
            continue
        if value not in counts:
            counts[value] = 0
            order.append(value)
        counts[value] += 1
    if not counts:
        return ""
    return sorted(order, key=lambda item: -counts[item])[0]


def _branch_name(conn, org):
    # type: (sqlite3.Connection, dict) -> str
    branch = _clean(org.get("branch"))
    if branch:
        return branch
    base = _most_common_text(
        conn,
        "SELECT base_name FROM master_vehicle_registry "
        "WHERE TRIM(COALESCE(base_name, '')) <> ''",
    )
    if base:
        return base
    info = _most_common_text(
        conn,
        "SELECT branch FROM vehicle_report_info "
        "WHERE TRIM(COALESCE(branch, '')) <> ''",
    )
    if info:
        if not re.match(r"^(рэс|филиал|пу|по|оэн)\b", info.lower()):
            info = "РЭС по " + info
        return info
    return ""


def _company_name(org):
    # type: (dict) -> str
    return _clean(org.get("name")) or "АО «Оборонэнерго»"


def _city_line(org):
    # type: (dict) -> str
    for key in ("address", "base_location"):
        match = re.search(
            r"(?:^|[\s,;])(?:г\.|город)\s*([А-ЯЁ][а-яё\-]+)",
            _clean(org.get(key)),
        )
        if match:
            return "г. " + match.group(1)
    return "г. ______________"


def _load_master(conn):
    # type: (sqlite3.Connection) -> dict
    """Справочники: машины, водители, реквизиты машин, закрепление водителей."""
    vehicles = {}
    if _table_exists(conn, "master_vehicles"):
        for row in _fetch(
            conn,
            "SELECT id, plate, plate_key, brand_model, inventory_no, section, "
            "year, odometer_current FROM master_vehicles",
        ):
            vid = _int_or_none(row.get("id"))
            if vid is not None:
                vehicles[vid] = row

    drivers = {}
    if _table_exists(conn, "master_drivers"):
        for row in _fetch(
            conn,
            "SELECT id, name, name_key, personnel_number, license_no, notes "
            "FROM master_drivers",
        ):
            did = _int_or_none(row.get("id"))
            if did is not None:
                drivers[did] = row

    vehicle_info = {}
    if _table_exists(conn, "vehicle_report_info"):
        for row in _fetch(
            conn,
            "SELECT vehicle_id, branch, pu, inventory_no, brand_model, address, "
            "owner FROM vehicle_report_info",
        ):
            vid = _int_or_none(row.get("vehicle_id"))
            if vid is not None:
                vehicle_info[vid] = row

    vehicle_driver = {}
    if _table_exists(conn, "master_driver_vehicles"):
        for row in _fetch(
            conn,
            "SELECT driver_id, vehicle_id, active, updated_at "
            "FROM master_driver_vehicles ORDER BY updated_at DESC, driver_id",
        ):
            if not _is_active(row.get("active")):
                continue
            vid = _int_or_none(row.get("vehicle_id"))
            did = _int_or_none(row.get("driver_id"))
            if vid is None or did is None or vid in vehicle_driver:
                continue
            if did in drivers:
                vehicle_driver[vid] = did

    plate_to_vehicle = {}
    for vid, row in vehicles.items():
        keys = [
            _clean(row.get("plate_key")),
            norm.normalize_plate(row.get("plate")),
        ]
        for key in keys:
            if key and key not in plate_to_vehicle:
                plate_to_vehicle[key] = vid

    drivers_by_name = {}
    for did, row in drivers.items():
        key = _clean(row.get("name_key")) or norm.normalize_name(row.get("name"))
        if key and key not in drivers_by_name:
            drivers_by_name[key] = did

    return {
        "vehicles": vehicles,
        "drivers": drivers,
        "vehicle_info": vehicle_info,
        "vehicle_driver": vehicle_driver,
        "plate_to_vehicle": plate_to_vehicle,
        "drivers_by_name": drivers_by_name,
    }


def _vehicle_driver_name(master, vehicle_id):
    # type: (dict, object) -> str
    if vehicle_id is None:
        return ""
    did = master["vehicle_driver"].get(vehicle_id)
    if did is None:
        return ""
    return _clean(master["drivers"].get(did, {}).get("name"))


def _driver_by_name(master, value):
    # type: (dict, object) -> object
    name = _clean(value)
    if not name:
        return None
    try:
        key = norm.normalize_name(name)
    except Exception:
        key = name.lower()
    return master["drivers_by_name"].get(key)


def _vehicle_id_by_plate(master, plate, plate_key=None):
    # type: (dict, object, object) -> object
    for key in (_clean(plate_key), norm.normalize_plate(plate)):
        if key and key in master["plate_to_vehicle"]:
            return master["plate_to_vehicle"][key]
    return None


def _vehicle_brand(vehicle, info):
    # type: (dict, dict) -> str
    return _first(vehicle.get("brand_model"), info.get("brand_model"))


def _vehicle_plate(vehicle, info):
    # type: (dict, dict) -> str
    return _first(vehicle.get("plate"))


def _vehicle_inventory(vehicle, info):
    # type: (dict, dict) -> str
    return _first(vehicle.get("inventory_no"), info.get("inventory_no"))


def _vehicle_text(vehicle, info, with_brand=True, with_inventory=False):
    # type: (dict, dict, bool, bool) -> str
    parts = []
    brand = _vehicle_brand(vehicle, info)
    plate = _vehicle_plate(vehicle, info)
    if with_brand and brand:
        parts.append(brand)
    if plate:
        parts.append(plate)
    text = ", ".join(parts)
    inventory = _vehicle_inventory(vehicle, info) if with_inventory else ""
    if inventory:
        if text:
            text += " (инв. № %s)" % inventory
        else:
            text = "инв. № %s" % inventory
    return text


def _load_pretrip(conn, start_iso, end_iso):
    # type: (sqlite3.Connection, str, str) -> dict
    by_wb = {}
    by_vehicle = {}
    by_driver = {}
    if _table_exists(conn, "pretrip_checks"):
        for row in _fetch(
            conn,
            "SELECT id, check_date, check_time, vehicle_id, driver_id, odometer, "
            "waybill_no, result, defects, inspector, notes FROM pretrip_checks",
        ):
            date_iso = _date_iso(row.get("check_date"))
            if not date_iso or date_iso < start_iso or date_iso > end_iso:
                continue
            waybill_no = _clean(row.get("waybill_no"))
            if waybill_no and (date_iso, waybill_no) not in by_wb:
                by_wb[(date_iso, waybill_no)] = row
            vid = _int_or_none(row.get("vehicle_id"))
            if vid is not None and (date_iso, vid) not in by_vehicle:
                by_vehicle[(date_iso, vid)] = row
            did = _int_or_none(row.get("driver_id"))
            if did is not None and (date_iso, did) not in by_driver:
                by_driver[(date_iso, did)] = row
    return {"by_wb": by_wb, "by_vehicle": by_vehicle, "by_driver": by_driver}


def _match_pretrip(index, date_iso, waybill_no, vehicle_id, driver_id):
    # type: (dict, str, object, object, object) -> object
    if waybill_no:
        row = index["by_wb"].get((date_iso, _clean(waybill_no)))
        if row is not None:
            return row
    if vehicle_id is not None:
        row = index["by_vehicle"].get((date_iso, vehicle_id))
        if row is not None:
            return row
    if driver_id is not None:
        row = index["by_driver"].get((date_iso, driver_id))
        if row is not None:
            return row
    return None


def _load_waybill_routes(conn, start_iso, end_iso):
    # type: (sqlite3.Connection, str, str) -> dict
    """Маршруты/задания из ``waybill_forms`` по ключу (дата, машина)."""
    routes = {}
    if not _table_exists(conn, "waybill_forms"):
        return routes
    for row in _fetch(
        conn,
        "SELECT id, form_date, vehicle_id, route, task, departure_time, "
        "return_time FROM waybill_forms ORDER BY id",
    ):
        date_iso = _date_iso(row.get("form_date"))
        vid = _int_or_none(row.get("vehicle_id"))
        if not date_iso or vid is None or date_iso < start_iso or date_iso > end_iso:
            continue
        key = (date_iso, vid)
        existing = routes.get(key)
        if existing is None or (
            not _clean(existing.get("route")) and _clean(row.get("route"))
        ):
            routes[key] = row
    return routes


def _load_gsm_departures(conn, start_iso, end_iso):
    # type: (sqlite3.Connection, str, str) -> list
    rows = []
    if _table_exists(conn, "gsm_departures"):
        for row in _fetch(conn, "SELECT * FROM gsm_departures"):
            date_iso = _date_iso(row.get("depart_date"))
            if date_iso and start_iso <= date_iso <= end_iso:
                rows.append(row)
    rows.sort(
        key=lambda row: (
            _date_iso(row.get("depart_date")),
            _clean(row.get("waybill_number")),
            _int_or_none(row.get("seq")) or 0,
        )
    )
    return rows


def _load_fleet_waybills(conn, start_iso, end_iso):
    # type: (sqlite3.Connection, str, str) -> list
    rows = []
    if _table_exists(conn, "fleet_waybills"):
        for row in _fetch(conn, "SELECT * FROM fleet_waybills"):
            date_iso = _date_iso(row.get("data"))
            if date_iso and start_iso <= date_iso <= end_iso:
                rows.append(row)
    rows.sort(
        key=lambda row: (
            _date_iso(row.get("data")),
            _clean(row.get("nomer")),
            _int_or_none(row.get("id")) or 0,
        )
    )
    return rows


def _load_waybill_forms(conn, start_iso, end_iso):
    # type: (sqlite3.Connection, str, str) -> list
    rows = []
    if _table_exists(conn, "waybill_forms"):
        for row in _fetch(conn, "SELECT * FROM waybill_forms ORDER BY form_date, id"):
            date_iso = _date_iso(row.get("form_date"))
            if date_iso and start_iso <= date_iso <= end_iso:
                rows.append(row)
    return rows


def _load_gsm_waybills(conn, start_iso, end_iso):
    # type: (sqlite3.Connection, str, str) -> list
    rows = []
    if _table_exists(conn, "gsm_waybills"):
        for row in _fetch(conn, "SELECT * FROM gsm_waybills"):
            date_iso = _date_iso(row.get("issue_date"))
            if date_iso and start_iso <= date_iso <= end_iso:
                rows.append(row)
    rows.sort(
        key=lambda row: (
            _date_iso(row.get("issue_date")),
            _clean(row.get("waybill_number")),
        )
    )
    return rows


# ---------------------------------------------------------------------------
# Приложение № 13 — журнал медосмотров
# ---------------------------------------------------------------------------

_MED_PATTERNS = (
    ("complaints", re.compile(r"жалоб[ыа]?\s*[:—-]\s*([^;|\n]+)", re.IGNORECASE)),
    (
        "temperature",
        re.compile(r"температур[аы]?\s*(?:тела)?\s*[:—-]?\s*(\d{2}(?:[.,]\d)?)", re.IGNORECASE),
    ),
    (
        "pressure",
        re.compile(
            r"(?:АД|артериальн\w*\s+давлени\w*)\s*[:—-]?\s*(\d{2,3}\s*[/\\]\s*\d{2,3})",
            re.IGNORECASE,
        ),
    ),
    (
        "alcohol",
        re.compile(
            r"(?:проб[аы][^:;|\n]{0,30}|алкогол\w*|наркотич\w*)\s*[:—-]\s*([^;|\n]+)",
            re.IGNORECASE,
        ),
    ),
    ("pulse", re.compile(r"пульс\s*[:—-]?\s*(\d{2,3})", re.IGNORECASE)),
    (
        "reasons",
        re.compile(
            r"(?:причин[аы]\s+направления|направлен\w*)\s*[:—-]\s*([^;|\n]+)",
            re.IGNORECASE,
        ),
    ),
)

_ADMITTED = ("допущен", "допущена", "допущено", "годен", "годна", "здоров", "здорова")


def _parse_medical_notes(text):
    # type: (object) -> dict
    """Достать из примечаний медосмотра жалобы/температуру/АД/пробу/пульс."""
    result = {}
    note = _clean(text)
    if not note:
        return result
    for key, pattern in _MED_PATTERNS:
        match = pattern.search(note)
        if match:
            value = match.group(1).strip().strip(",; ")
            if value:
                result[key] = value
    return result


def _rows_appendix13(conn, start, end, master):
    # type: (sqlite3.Connection, datetime.date, datetime.date, dict) -> list
    rows = []
    if not _table_exists(conn, "medical_checks"):
        return rows
    start_iso = start.isoformat()
    end_iso = end.isoformat()
    for row in _fetch(
        conn,
        "SELECT id, check_date, check_time, driver_id, kind, result, waybill_no, "
        "medical_worker, organization, notes FROM medical_checks",
    ):
        date_iso = _date_iso(row.get("check_date"))
        if not date_iso or date_iso < start_iso or date_iso > end_iso:
            continue
        rows.append(row)
    rows.sort(
        key=lambda row: (
            _date_iso(row.get("check_date")),
            _clean(row.get("check_time")),
            _int_or_none(row.get("id")) or 0,
        )
    )
    result_rows = []
    for index, row in enumerate(rows, 1):
        driver = master["drivers"].get(_int_or_none(row.get("driver_id")), {})
        notes = _clean(row.get("notes"))
        parsed = _parse_medical_notes(notes)
        result_text = _clean(row.get("result"))
        reasons = parsed.get("reasons", "")
        if not reasons and result_text and not result_text.lower().startswith(_ADMITTED):
            reasons = _first(notes, result_text)
        # В бланке журнала графы «Время» нет — печатаем только дату.
        date_text = _fmt_date(row.get("check_date"))
        result_rows.append(
            [
                str(index),
                date_text,
                _clean(driver.get("name")),
                _clean(driver.get("personnel_number")),
                parsed.get("complaints", ""),
                parsed.get("temperature", ""),
                parsed.get("pressure", ""),
                parsed.get("alcohol", ""),
                parsed.get("pulse", ""),
                reasons,
                _clean(row.get("medical_worker")),
            ]
        )
    return result_rows


# ---------------------------------------------------------------------------
# Приложение № 7 — журнал автомобильных шин
# ---------------------------------------------------------------------------


def _tire_brand(row):
    # type: (dict) -> str
    brand = _clean(row.get("brand"))
    model = _clean(row.get("model"))
    size = _clean(row.get("size"))
    text = " ".join(part for part in (brand, model) if part)
    if size and size.lower() not in text.lower():
        text = (text + " " + size).strip()
    if not text:
        text = _clean(row.get("unique_code"))
    return text


def _filter_installations(rows, start_iso, end_iso):
    # type: (list, str, str) -> list
    """Установки, числившиеся на ТС в течение периода, с датой установки."""
    selected = []
    for row in rows:
        install_iso = _date_iso(row.get("install_date"))
        remove_iso = _date_iso(row.get("remove_date"))
        if not install_iso:
            continue
        if install_iso > end_iso:
            continue
        if remove_iso and remove_iso < start_iso:
            continue
        selected.append((install_iso, row))
    selected.sort(
        key=lambda item: (
            item[0],
            _clean(item[1].get("unique_code")),
            _int_or_none(item[1].get("install_id")) or 0,
        )
    )
    return selected


def _rows_appendix7(conn, start, end, master):
    # type: (sqlite3.Connection, datetime.date, datetime.date, dict) -> list
    if not (
        _table_exists(conn, "tire_installations")
        and _table_exists(conn, "tire_tires")
    ):
        return []
    rows = _fetch(
        conn,
        "SELECT i.id AS install_id, i.tire_id, i.vehicle_id, i.install_date, "
        "i.remove_date, i.install_odometer, i.notes AS install_notes, "
        "t.id AS tire_id, t.unique_code, t.size, t.brand, t.model, t.season, "
        "t.manufacture_date, t.purchase_date, t.notes AS tire_notes, "
        "t.current_vehicle_id "
        "FROM tire_installations i "
        "LEFT JOIN tire_tires t ON t.id = i.tire_id",
    )
    selected = _filter_installations(rows, start.isoformat(), end.isoformat())
    result = []
    for index, (install_iso, row) in enumerate(selected, 1):
        vid = _int_or_none(row.get("vehicle_id")) or _int_or_none(
            row.get("current_vehicle_id")
        )
        vehicle = master["vehicles"].get(vid, {}) if vid is not None else {}
        info = master["vehicle_info"].get(vid, {}) if vid is not None else {}
        vehicle_text = _vehicle_text(vehicle, info, with_brand=True, with_inventory=True)
        odometer = _fmt_int(row.get("install_odometer"))
        if odometer:
            vehicle_text = (vehicle_text + ", пробег %s км" % odometer).strip(", ")
        result.append(
            [
                str(index),
                _tire_brand(row),
                vehicle_text,
                _year_of(row.get("manufacture_date"))
                or _year_of(row.get("purchase_date")),
                _fmt_date(install_iso),
                _vehicle_driver_name(master, vid),
                _note_join(
                    row.get("unique_code"),
                    _first(row.get("install_notes"), row.get("tire_notes")),
                ),
            ]
        )
    return result


# ---------------------------------------------------------------------------
# Приложение № 6 — журнал аккумуляторных батарей
# ---------------------------------------------------------------------------


def _battery_brand(row):
    # type: (dict) -> str
    brand = _clean(row.get("brand"))
    model = _clean(row.get("model"))
    capacity = _clean(row.get("capacity_ah"))
    text = " ".join(part for part in (brand, model) if part)
    if capacity:
        capacity_text = "%s А·ч" % capacity
        text = (text + ", " + capacity_text) if text else capacity_text
    if not text:
        text = _clean(row.get("unique_code"))
    return text


def _rows_appendix6(conn, start, end, master):
    # type: (sqlite3.Connection, datetime.date, datetime.date, dict) -> list
    if not (
        _table_exists(conn, "tire_battery_installations")
        and _table_exists(conn, "tire_batteries")
    ):
        return []
    rows = _fetch(
        conn,
        "SELECT i.id AS install_id, i.battery_id, i.vehicle_id, i.install_date, "
        "i.remove_date, i.notes AS install_notes, "
        "b.id AS battery_row_id, b.unique_code, b.brand, b.model, b.capacity_ah, "
        "b.purchase_date, b.notes AS battery_notes, b.current_vehicle_id "
        "FROM tire_battery_installations i "
        "LEFT JOIN tire_batteries b ON b.id = i.battery_id",
    )
    selected = _filter_installations(rows, start.isoformat(), end.isoformat())
    result = []
    for index, (install_iso, row) in enumerate(selected, 1):
        vid = _int_or_none(row.get("vehicle_id")) or _int_or_none(
            row.get("current_vehicle_id")
        )
        vehicle = master["vehicles"].get(vid, {}) if vid is not None else {}
        info = master["vehicle_info"].get(vid, {}) if vid is not None else {}
        driver_name = _vehicle_driver_name(master, vid)
        install_text = _fmt_date(install_iso)
        holder = driver_name
        if install_text:
            holder = (driver_name + ", " + install_text).strip(", ")
        result.append(
            [
                str(index),
                _battery_brand(row),
                _vehicle_text(vehicle, info, with_brand=True, with_inventory=True),
                _year_of(row.get("purchase_date")),
                _year_of(install_iso),
                holder,
                _note_join(
                    row.get("unique_code"),
                    _first(row.get("install_notes"), row.get("battery_notes")),
                ),
            ]
        )
    return result


# ---------------------------------------------------------------------------
# Приложение № 8 — журнал движения путевых листов
# ---------------------------------------------------------------------------


def _waybill_record(nomer, date_iso, vid, did, master, gsm_row):
    # type: (str, str, object, object, dict, dict) -> tuple
    vehicle = master["vehicles"].get(vid, {}) if vid is not None else {}
    info = master["vehicle_info"].get(vid, {}) if vid is not None else {}
    driver = master["drivers"].get(did, {}) if did is not None else {}
    name = _first(driver.get("name"), gsm_row.get("driver_name"))
    personnel = _first(
        driver.get("personnel_number"), gsm_row.get("personnel_number")
    )
    plate = _first(vehicle.get("plate"), gsm_row.get("vehicle_reg"))
    inventory = _first(vehicle.get("inventory_no"), info.get("inventory_no"))
    vehicle_text = plate
    if inventory:
        vehicle_text = (plate + " (инв. № %s)" % inventory) if plate else (
            "инв. № %s" % inventory
        )
    values = [
        nomer,
        _fmt_date(date_iso),
        name,
        personnel,
        vehicle_text,
        "",  # подпись водителя в получении
        "",  # диспетчер и дата приёмки
        "",  # бухгалтер и дата приёмки
        "",  # примечание
    ]
    return ((date_iso or "", nomer or ""), values)


def _rows_appendix8(conn, start, end, master):
    # type: (sqlite3.Connection, datetime.date, datetime.date, dict) -> list
    start_iso = start.isoformat()
    end_iso = end.isoformat()
    fleet_rows = _load_fleet_waybills(conn, start_iso, end_iso)
    gsm_rows = _load_gsm_waybills(conn, start_iso, end_iso)
    gsm_by_key = {}
    for row in gsm_rows:
        key = (_date_iso(row.get("issue_date")), _clean(row.get("waybill_number")))
        if key not in gsm_by_key:
            gsm_by_key[key] = row

    records = []
    if fleet_rows:
        for row in fleet_rows:
            date_iso = _date_iso(row.get("data"))
            nomer = _clean(row.get("nomer"))
            vid = _int_or_none(row.get("teh_id"))
            did = _int_or_none(row.get("vod_id"))
            records.append(
                _waybill_record(
                    nomer,
                    date_iso,
                    vid,
                    did,
                    master,
                    gsm_by_key.get((date_iso, nomer), {}),
                )
            )
    elif gsm_rows:
        for row in gsm_rows:
            date_iso = _date_iso(row.get("issue_date"))
            nomer = _clean(row.get("waybill_number"))
            vid = _vehicle_id_by_plate(
                master, row.get("vehicle_reg"), row.get("vehicle_key")
            )
            did = _driver_by_name(master, row.get("driver_name"))
            records.append(
                _waybill_record(nomer, date_iso, vid, did, master, row)
            )
    else:
        pretrip_index = _load_pretrip(conn, start_iso, end_iso)
        for row in _load_waybill_forms(conn, start_iso, end_iso):
            date_iso = _date_iso(row.get("form_date"))
            vid = _int_or_none(row.get("vehicle_id"))
            did = _int_or_none(row.get("driver_id"))
            pretrip = _match_pretrip(pretrip_index, date_iso, "", vid, did)
            nomer = _clean(pretrip.get("waybill_no")) if pretrip else ""
            if did is None and pretrip is not None:
                did = _int_or_none(pretrip.get("driver_id"))
            if did is None and vid is not None:
                did = master["vehicle_driver"].get(vid)
            records.append(_waybill_record(nomer, date_iso, vid, did, master, {}))
    records.sort(key=lambda item: item[0])
    return [values for _key, values in records]


# ---------------------------------------------------------------------------
# Приложение № 2 — журнал регистрации выхода (возвращения) ТС
# ---------------------------------------------------------------------------


def _departure_from_gsm(row, master):
    # type: (dict, dict) -> dict
    plate = _clean(row.get("plate"))
    vid = _vehicle_id_by_plate(master, plate, row.get("plate_key"))
    did = _driver_by_name(master, row.get("driver_name"))
    return {
        "date_iso": _date_iso(row.get("depart_date")),
        "place": _first(row.get("subdivision"), row.get("place")),
        "driver_id": did,
        "driver_name": _clean(row.get("driver_name")),
        "waybill_no": _clean(row.get("waybill_number")),
        "vehicle_id": vid,
        "make": _clean(row.get("vehicle_make")),
        "inventory": _clean(row.get("inventory_no")),
        "plate": plate,
        "tech_out": _clean(row.get("tech_out")),
        "seal_out": _clean(row.get("seal_out")),
        "odo_start": row.get("odo_start"),
        "depart_time": _clean(row.get("depart_time")),
        "purpose": _clean(row.get("purpose")),
        "disposition": _clean(row.get("disposition")),
        "return_due": _clean(row.get("return_due")),
        "return_date": _date_iso(row.get("return_date")),
        "return_time": _clean(row.get("return_time")),
        "tech_in": _clean(row.get("tech_in")),
        "seal_in": _clean(row.get("seal_in")),
        "odo_end": row.get("odo_end"),
        "gibdd": _clean(row.get("gibdd")),
        "duty_sign": _clean(row.get("duty_sign")),
        "route": "",
        "task": "",
    }


def _departure_from_fleet(row, master):
    # type: (dict, dict) -> dict
    vid = _int_or_none(row.get("teh_id"))
    did = _int_or_none(row.get("vod_id"))
    vehicle = master["vehicles"].get(vid, {}) if vid is not None else {}
    return {
        "date_iso": _date_iso(row.get("data")),
        "place": _first(row.get("uchastok"), vehicle.get("section")),
        "driver_id": did,
        "driver_name": "",
        "waybill_no": _clean(row.get("nomer")),
        "vehicle_id": vid,
        "make": "",
        "inventory": "",
        "plate": "",
        "tech_out": "",
        "seal_out": "",
        "odo_start": None,
        "depart_time": "",
        "purpose": "",
        "disposition": "",
        "return_due": "",
        "return_date": "",
        "return_time": "",
        "tech_in": "",
        "seal_in": "",
        "odo_end": None,
        "gibdd": "",
        "duty_sign": "",
        "route": "",
        "task": "",
    }


def _departure_from_form(row, master, pretrip_index):
    # type: (dict, dict, dict) -> dict
    date_iso = _date_iso(row.get("form_date"))
    vid = _int_or_none(row.get("vehicle_id"))
    did = _int_or_none(row.get("driver_id"))
    pretrip = _match_pretrip(pretrip_index, date_iso, "", vid, did)
    if did is None and pretrip is not None:
        did = _int_or_none(pretrip.get("driver_id"))
    if did is None and vid is not None:
        did = master["vehicle_driver"].get(vid)
    if vid is None and pretrip is not None:
        vid = _int_or_none(pretrip.get("vehicle_id"))
    waybill_no = _clean(pretrip.get("waybill_no")) if pretrip else ""
    vehicle = master["vehicles"].get(vid, {}) if vid is not None else {}
    info = master["vehicle_info"].get(vid, {}) if vid is not None else {}
    return {
        "date_iso": date_iso,
        "place": _first(vehicle.get("section"), info.get("pu")),
        "driver_id": did,
        "driver_name": "",
        "waybill_no": waybill_no,
        "vehicle_id": vid,
        "make": "",
        "inventory": "",
        "plate": "",
        "tech_out": "",
        "seal_out": "",
        "odo_start": None,
        "depart_time": _clean(row.get("departure_time")),
        "purpose": _clean(row.get("route")),
        "disposition": _clean(row.get("task")),
        "return_due": "",
        "return_date": "",
        "return_time": _clean(row.get("return_time")),
        "tech_in": "",
        "seal_in": "",
        "odo_end": None,
        "gibdd": "",
        "duty_sign": "",
        "route": "",
        "task": "",
    }


def _enrich_departure(record, master, pretrip_index, routes):
    # type: (dict, dict, dict, dict) -> dict
    date_iso = record.get("date_iso") or ""
    vid = record.get("vehicle_id")
    did = record.get("driver_id")
    pretrip = _match_pretrip(
        pretrip_index, date_iso, record.get("waybill_no"), vid, did
    )
    if pretrip is not None:
        if vid is None:
            vid = _int_or_none(pretrip.get("vehicle_id"))
            record["vehicle_id"] = vid
        if did is None:
            did = _int_or_none(pretrip.get("driver_id"))
            record["driver_id"] = did
    vehicle = master["vehicles"].get(vid, {}) if vid is not None else {}
    info = master["vehicle_info"].get(vid, {}) if vid is not None else {}
    driver = master["drivers"].get(did, {}) if did is not None else {}
    route_row = routes.get((date_iso, vid)) if vid is not None else None

    record["place"] = _first(
        record.get("place"), vehicle.get("section"), info.get("pu")
    )
    record["driver_name"] = _first(record.get("driver_name"), driver.get("name"))
    record["make"] = _first(
        record.get("make"), vehicle.get("brand_model"), info.get("brand_model")
    )
    record["plate"] = _first(record.get("plate"), vehicle.get("plate"))
    record["inventory"] = _first(
        record.get("inventory"),
        vehicle.get("inventory_no"),
        info.get("inventory_no"),
    )
    if route_row is not None:
        record["route"] = _first(record.get("route"), route_row.get("route"))
        record["task"] = _first(record.get("task"), route_row.get("task"))
        record["depart_time"] = _first(
            record.get("depart_time"), route_row.get("departure_time")
        )
        record["return_time"] = _first(
            record.get("return_time"), route_row.get("return_time")
        )

    tech_state = ""
    if pretrip is not None:
        result = _clean(pretrip.get("result"))
        defects = _clean(pretrip.get("defects"))
        if result:
            tech_state = result
            if defects:
                tech_state += " (" + defects + ")"
    record["tech_state"] = tech_state or _clean(record.get("tech_out"))

    odometer = pretrip.get("odometer") if pretrip is not None else None
    if odometer in (None, ""):
        odometer = record.get("odo_start")
    record["odometer"] = _fmt_int(odometer)
    check_time = pretrip.get("check_time") if pretrip is not None else ""
    record["time"] = _fmt_time(_first(record.get("depart_time"), check_time))
    return record


def _build_appendix2(conn, start, end, master):
    # type: (sqlite3.Connection, datetime.date, datetime.date, dict) -> list
    start_iso = start.isoformat()
    end_iso = end.isoformat()
    pretrip_index = _load_pretrip(conn, start_iso, end_iso)
    routes = _load_waybill_routes(conn, start_iso, end_iso)
    gsm_rows = _load_gsm_departures(conn, start_iso, end_iso)
    fleet_rows = [] if gsm_rows else _load_fleet_waybills(conn, start_iso, end_iso)
    records = []
    if gsm_rows:
        for row in gsm_rows:
            records.append(_departure_from_gsm(row, master))
    elif fleet_rows:
        for row in fleet_rows:
            records.append(_departure_from_fleet(row, master))
    else:
        for row in _load_waybill_forms(conn, start_iso, end_iso):
            records.append(_departure_from_form(row, master, pretrip_index))

    records = [
        _enrich_departure(record, master, pretrip_index, routes)
        for record in records
    ]
    records.sort(
        key=lambda record: (
            record.get("date_iso") or "",
            record.get("waybill_no") or "",
            record.get("driver_name") or "",
        )
    )

    table1 = []
    table2 = []
    for record in records:
        table1.append(
            [
                _fmt_date_short(record.get("date_iso")),
                _clean(record.get("place")),
                _clean(record.get("driver_name")),
                _clean(record.get("waybill_no")),
                _clean(record.get("make")),
                _clean(record.get("inventory")),
                _clean(record.get("plate")),
                _clean(record.get("tech_state")),
                _clean(record.get("seal_out")),
                _clean(record.get("odometer")),
                _clean(record.get("time")),
            ]
        )
        purpose = _clean(record.get("purpose"))
        route = _short_route(record.get("route"))
        if purpose and route and route != purpose:
            purpose_text = purpose + " — " + route
        else:
            purpose_text = purpose or route
        disposition = _first(record.get("disposition"), record.get("task"))
        return_due = _clean(record.get("return_due"))
        return_date = _fmt_date(record.get("return_date"))
        return_time = _fmt_time(record.get("return_time"))
        tech_in = _clean(record.get("tech_in"))
        seal_in = _clean(record.get("seal_in"))
        odo_end = _fmt_int(record.get("odo_end"))
        gibdd = _clean(record.get("gibdd"))
        duty_sign = _clean(record.get("duty_sign"))
        # Строка возврата идёт в пару к строке выезда (левая/правая половины
        # журнала), поэтому число строк таблицы 2 равно числу строк таблицы 1;
        # незаполненные данные возврата остаются пустыми.
        table2.append(
            [
                purpose_text,
                disposition,
                return_due,
                return_date,
                return_time,
                tech_in,
                seal_in,
                odo_end,
                gibdd,
                duty_sign,
            ]
        )
    return [(1, 2, table1), (2, 2, table2)]


# ---------------------------------------------------------------------------
# Приложение № 3 — журнал учёта ДТП
# ---------------------------------------------------------------------------


def _victim_counts(text):
    # type: (object) -> tuple
    note = _clean(text).lower()
    if not note:
        return "", ""
    killed = ""
    injured = ""
    match = re.search(r"погиб\w*[^0-9]{0,15}(\d+)", note)
    if match:
        killed = match.group(1)
    match = re.search(r"ранен\w*[^0-9]{0,15}(\d+)", note)
    if match:
        injured = match.group(1)
    return killed, injured


def _incident_vehicle(vehicle, info):
    # type: (dict, dict) -> str
    return _vehicle_text(vehicle, info, with_brand=True, with_inventory=True)


def _incident_vehicle_details(vehicle, info):
    # type: (dict, dict) -> str
    parts = []
    identity = _vehicle_text(vehicle, info, with_brand=True, with_inventory=True)
    if identity:
        parts.append(identity)
    year = _clean(vehicle.get("year"))
    if year:
        parts.append("год выпуска %s" % year)
    odometer = _fmt_int(vehicle.get("odometer_current"))
    if odometer:
        parts.append("пробег %s км" % odometer)
    return "; ".join(parts)


def _incident_driver_details(driver):
    # type: (dict) -> str
    parts = []
    name = _clean(driver.get("name"))
    if name:
        parts.append(name)
    license_no = _clean(driver.get("license_no"))
    if license_no:
        parts.append("ВУ %s" % license_no)
    notes = _clean(driver.get("notes"))
    if notes:
        parts.append(notes)
    return "; ".join(parts)


def _incident_damage(damage, claim):
    # type: (object, object) -> str
    parts = []
    damage_text = _clean(damage)
    claim_text = _clean(claim)
    if damage_text:
        parts.append(damage_text)
    if claim_text:
        parts.append("ущерб: " + claim_text)
    return "; ".join(parts)


def _rows_appendix3(conn, start, end, master):
    # type: (sqlite3.Connection, datetime.date, datetime.date, dict) -> list
    start_iso = start.isoformat()
    end_iso = end.isoformat()
    incidents = []
    if _table_exists(conn, "incidents"):
        for row in _fetch(
            conn,
            "SELECT id, incident_date, incident_time, vehicle_id, driver_id, kind, "
            "place, circumstances, damage, victims, claim, measures, status, notes "
            "FROM incidents",
        ):
            date_iso = _date_iso(row.get("incident_date"))
            if not date_iso or date_iso < start_iso or date_iso > end_iso:
                continue
            incidents.append(row)
    incidents.sort(
        key=lambda row: (
            _date_iso(row.get("incident_date")),
            _clean(row.get("incident_time")),
            _int_or_none(row.get("id")) or 0,
        )
    )
    table1 = []
    table2 = []
    for index, row in enumerate(incidents, 1):
        vid = _int_or_none(row.get("vehicle_id"))
        did = _int_or_none(row.get("driver_id"))
        vehicle = master["vehicles"].get(vid, {}) if vid is not None else {}
        info = master["vehicle_info"].get(vid, {}) if vid is not None else {}
        driver = master["drivers"].get(did, {}) if did is not None else {}
        victims = _clean(row.get("victims"))
        killed, injured = _victim_counts(victims)
        notes = _clean(row.get("notes"))
        table1.append(
            [
                str(index),  # № п.п
                "",  # учётный номер карточки (МВД) — в базе не ведётся
                _fmt_date(row.get("incident_date")),
                _fmt_time(row.get("incident_time")),
                _clean(row.get("place")),
                _clean(row.get("kind")),
                _incident_vehicle(vehicle, info),
                _clean(driver.get("name")),
                _clean(row.get("circumstances")),
                "",  # выявление причины — отдельного поля в базе нет
                killed,
                injured,
                notes,
            ]
        )
        table2.append(
            [
                str(index),  # № п.п
                _incident_driver_details(driver),  # данные о водителе
                _incident_vehicle_details(vehicle, info),  # данные о ТС
                _clean(row.get("circumstances")),  # условия перевозок
                victims,  # сведения о пострадавших
                _incident_damage(row.get("damage"), row.get("claim")),  # ущерб ТС
                "",  # ущерб груза
                "",  # ущерб дорог и сооружений
                _clean(row.get("measures")),  # принятые меры
                notes,  # прим.
            ]
        )
    return [(2, 3, table1), (3, 4, table2)]


# ---------------------------------------------------------------------------
# Работа с DOCX: текст, строки, шапка
# ---------------------------------------------------------------------------


def _q(name):
    # type: (str) -> str
    return qn("w:" + name)


def _p_text(paragraph):
    # type: (object) -> str
    return "".join(node.text or "" for node in paragraph.iter(_q("t")))


def _set_paragraph_text(paragraph, text):
    # type: (object, str) -> None
    """Заменить текст абзаца, сохранив форматирование первого фрагмента."""
    runs = paragraph.findall(_q("r"))
    rpr = runs[0].find(_q("rPr")) if runs else None
    ppr = paragraph.find(_q("pPr"))
    if rpr is None and ppr is not None:
        rpr = ppr.find(_q("rPr"))
    for child in list(paragraph):
        if child is not ppr:
            paragraph.remove(child)
    if not text:
        return
    run = OxmlElement("w:r")
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    lines = text.replace("\t", " ").split("\n")
    for index, line in enumerate(lines):
        if index:
            run.append(OxmlElement("w:br"))
        if line:
            node = OxmlElement("w:t")
            node.set(qn("xml:space"), "preserve")
            node.text = line
            run.append(node)
    paragraph.append(run)


def _replace_in_paragraph(paragraph, old, new):
    # type: (object, str, str) -> bool
    """Заменить подстроку в абзаце, по возможности не ломая форматирование."""
    for run in paragraph.findall(_q("r")):
        for node in run.findall(_q("t")):
            if node.text and old in node.text:
                node.text = node.text.replace(old, new)
                if node.text and (
                    node.text[0].isspace() or node.text[-1].isspace()
                ):
                    node.set(qn("xml:space"), "preserve")
                return True
    text = _p_text(paragraph)
    if old in text:
        _set_paragraph_text(paragraph, text.replace(old, new))
        return True
    return False


def _page_break_before(paragraph):
    # type: (object) -> None
    """Начать абзац с новой страницы (как «Раздел 1» в оригинале)."""
    ppr = paragraph.find(_q("pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        paragraph.insert(0, ppr)
    if ppr.find(_q("pageBreakBefore")) is not None:
        return
    node = OxmlElement("w:pageBreakBefore")
    position = 0
    for index, child in enumerate(list(ppr)):
        if child.tag in (_q("pStyle"), _q("keepNext"), _q("keepLines")):
            position = index + 1
    ppr.insert(position, node)


def _keep_with_next(paragraph):
    # type: (object) -> None
    """Не отрывать абзац от следующего (заголовок «Оборотная сторона»)."""
    ppr = paragraph.find(_q("pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        paragraph.insert(0, ppr)
    if ppr.find(_q("keepNext")) is not None:
        return
    node = OxmlElement("w:keepNext")
    position = 0
    for index, child in enumerate(list(ppr)):
        if child.tag == _q("pStyle"):
            position = index + 1
    ppr.insert(position, node)


def _apply_header(doc, org, branch, year, month, start, end):
    # type: (object, dict, str, int, object, datetime.date, datetime.date) -> None
    """Подставить организацию, период и убрать заглушки в шапке/подписях."""
    company = _company_name(org)
    address = _clean(org.get("address"))
    city_line = _city_line(org)
    first_date = _fmt_date(start.isoformat())
    last_date = _fmt_date(end.isoformat())
    year_text = str(year)
    title_period = _period_title(year, month)
    for paragraph in list(doc.element.body.iter(_q("p"))):
        text = _p_text(paragraph)
        stripped = text.strip()
        if not stripped:
            continue
        if stripped == "Город":
            _set_paragraph_text(paragraph, city_line)
            continue
        if stripped == "0000":
            _set_paragraph_text(paragraph, "%d г." % year)
            continue
        if stripped.startswith("ОБРАЗЕЦ ФОРМЫ ЖУРНАЛА"):
            _set_paragraph_text(paragraph, "")
            continue
        if stripped.startswith("Начат:"):
            _set_paragraph_text(paragraph, "Начат:       %s г." % first_date)
            continue
        if stripped.startswith("Окончен:"):
            _set_paragraph_text(paragraph, "Окончен:  %s г." % last_date)
            continue
        if stripped.startswith("Раздел 1"):
            # После удаления строки «ОБРАЗЕЦ ФОРМЫ ЖУРНАЛА» заголовок раздела
            # иначе «уезжает» на первую страницу; в оригинале раздел 1
            # начинается со второй страницы вместе со своей таблицей.
            _page_break_before(paragraph)
            continue
        if stripped.startswith("ЖУРНАЛ"):
            # Заголовок журнала: «ЖУРНАЛ № ____ за ноябрь 2026 г.»
            if "№ ____" in text:
                _replace_in_paragraph(paragraph, "№ ____", "№ ____ " + title_period)
            elif "№ " in text:
                _replace_in_paragraph(paragraph, "№ ", "№ ____ " + title_period)
            continue
        if len(stripped) >= 10 and set(stripped) == {"_"}:
            if branch:
                _set_paragraph_text(paragraph, branch)
            continue
        if stripped == "Владелец транспортного средства":
            _set_paragraph_text(
                paragraph, "Владелец транспортного средства: %s" % company
            )
            continue
        if stripped == "Адрес владельца транспортных средств":
            if address:
                _set_paragraph_text(
                    paragraph,
                    "Адрес владельца транспортных средств: %s" % address,
                )
            continue
        if "0000" in text:
            _replace_in_paragraph(paragraph, "0000", year_text)


def _clear_paragraph(paragraph):
    # type: (object) -> None
    ppr = paragraph.find(_q("pPr"))
    for child in list(paragraph):
        if child is not ppr:
            paragraph.remove(child)


def _append_run(paragraph, text, rpr):
    # type: (object, str, object) -> None
    run = OxmlElement("w:r")
    if rpr is not None:
        run.append(copy.deepcopy(rpr))
    lines = str(text).replace("\t", " ").split("\n")
    for index, line in enumerate(lines):
        if index:
            run.append(OxmlElement("w:br"))
        if line:
            node = OxmlElement("w:t")
            node.set(qn("xml:space"), "preserve")
            node.text = line
            run.append(node)
    paragraph.append(run)


def _data_rpr():
    # type: () -> object
    """Формат машинного текста в строках журнала: Times New Roman, 9 pt."""
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "cs"):
        fonts.set(qn("w:" + attr), "Times New Roman")
    rpr.append(fonts)
    for tag in ("sz", "szCs"):
        node = OxmlElement("w:" + tag)
        node.set(qn("w:val"), "18")
        rpr.append(node)
    return rpr


def _set_cell_text(cell, value):
    # type: (object, object) -> None
    """Записать значение в ячейку, сохранив абзацы и выравнивание образца."""
    paragraphs = cell.findall(_q("p"))
    if not paragraphs:
        paragraph = OxmlElement("w:p")
        cell.append(paragraph)
        paragraphs = [paragraph]
    for paragraph in paragraphs:
        _clear_paragraph(paragraph)
    text = "" if value is None else str(value)
    if text:
        _append_run(paragraphs[0], text, _data_rpr())


def _fill_row(tr, values):
    # type: (object, list) -> None
    cells = tr.findall(_q("tc"))
    for index, cell in enumerate(cells):
        value = values[index] if index < len(values) else ""
        _set_cell_text(cell, value)


def _clear_row(tr):
    # type: (object) -> None
    for cell in tr.findall(_q("tc")):
        _set_cell_text(cell, "")


def _clone_row(tr):
    # type: (object) -> object
    clone = copy.deepcopy(tr)
    for node in clone.iter():
        for attr in list(node.attrib):
            if attr.endswith("}paraId") or attr.endswith("}textId"):
                del node.attrib[attr]
    return clone


def _mark_header(tr):
    # type: (object) -> None
    """Пометить строку как повторяющуюся шапку таблицы."""
    trpr = tr.find(_q("trPr"))
    if trpr is None:
        trpr = OxmlElement("w:trPr")
        tr.insert(0, trpr)
    if trpr.find(_q("tblHeader")) is not None:
        return
    header = OxmlElement("w:tblHeader")
    order = (
        _q("tblCellSpacing"), _q("jc"), _q("hidden"), _q("ins"), _q("del"),
        _q("trPrChange"),
    )
    for index, child in enumerate(list(trpr)):
        if child.tag in order:
            trpr.insert(index, header)
            return
    trpr.append(header)


def _mark_cant_split(tr):
    # type: (object) -> None
    """Запретить разрыв строки журнала между страницами."""
    trpr = tr.find(_q("trPr"))
    if trpr is None:
        trpr = OxmlElement("w:trPr")
        tr.insert(0, trpr)
    if trpr.find(_q("cantSplit")) is not None:
        return
    node = OxmlElement("w:cantSplit")
    order = (
        _q("trHeight"), _q("tblHeader"), _q("tblCellSpacing"), _q("jc"),
        _q("hidden"), _q("ins"), _q("del"), _q("trPrChange"),
    )
    for index, child in enumerate(list(trpr)):
        if child.tag in order:
            trpr.insert(index, node)
            return
    trpr.append(node)


def _fill_table(table, header_count, records, label):
    # type: (object, int, list, str) -> None
    tbl = table._tbl
    rows = tbl.findall(_q("tr"))
    if len(rows) <= header_count:
        raise AppendixError(
            "%s: в шаблоне не найдено строк данных для заполнения." % label
        )
    sample = rows[header_count]
    columns = len(sample.findall(_q("tc")))
    for values in records:
        if len(values) != columns:
            raise AppendixError(
                "%s: шаблон не соответствует ожидаемой форме — в строке "
                "%d столбцов, а подготовлено %d значений."
                % (label, columns, len(values))
            )
    data_count = len(rows) - header_count
    for row in rows[header_count:]:
        tbl.remove(row)
    total = max(len(records), data_count)
    for index in range(total):
        row = _clone_row(sample)
        _mark_cant_split(row)
        if index < len(records):
            _fill_row(row, records[index])
        else:
            _clear_row(row)
        tbl.append(row)
    for index in range(header_count):
        _mark_header(rows[index])


def _protect_tail(doc):
    # type: (object) -> None
    """Не разрывать подписной блок и не отрывать его от заголовка."""
    if not doc.tables:
        return
    signature = doc.tables[-1]
    for row in signature._tbl.findall(_q("tr")):
        _mark_cant_split(row)
    children = list(doc.element.body.iterchildren())
    for index, element in enumerate(children):
        if element.tag != _q("p"):
            continue
        if not _p_text(element).strip().startswith("Оборотная сторона"):
            continue
        _keep_with_next(element)
        for following in children[index + 1:]:
            if following.tag == _q("tbl"):
                break
            if following.tag == _q("p") and not _p_text(following).strip():
                _keep_with_next(following)
            else:
                break
        break


# ---------------------------------------------------------------------------
# Сборка и сохранение
# ---------------------------------------------------------------------------


def _build_tables(number, conn, start, end, master):
    # type: (int, sqlite3.Connection, datetime.date, datetime.date, dict) -> list
    if number == 2:
        return _build_appendix2(conn, start, end, master)
    if number == 3:
        return _rows_appendix3(conn, start, end, master)
    if number == 6:
        return [(1, 1, _rows_appendix6(conn, start, end, master))]
    if number == 7:
        return [(1, 1, _rows_appendix7(conn, start, end, master))]
    if number == 8:
        return [(1, 2, _rows_appendix8(conn, start, end, master))]
    if number == 13:
        return [(1, 2, _rows_appendix13(conn, start, end, master))]
    raise AppendixError("Приложение № %d не поддерживается." % number)


def _save_document(doc, target):
    # type: (object, str) -> None
    directory = os.path.dirname(os.path.abspath(target))
    tmp_path = None
    try:
        handle, tmp_path = tempfile.mkstemp(
            prefix=".tmp_uchet_", suffix=".docx", dir=directory
        )
        os.close(handle)
        doc.save(tmp_path)
        os.replace(tmp_path, target)
        tmp_path = None
    except OSError as exc:
        raise AppendixError(
            "Не удалось сохранить файл «%s»: %s. Если файл открыт в Word, "
            "закройте его и повторите." % (target, exc)
        )
    finally:
        if tmp_path and os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def generate(number, year, month=None, source_path=None, out_dir=None, conn=None):
    # type: (object, object, object, object, object, object) -> str
    """Сформировать журнал (Приложения № 2, 3, 6, 7, 8, 13) и вернуть путь.

    :param number: номер приложения: 2, 3, 6, 7, 8 или 13.
    :param year: год отчёта.
    :param month: месяц 1–12; ``None`` — журнал за год.
    :param source_path: путь к SQLite; по умолчанию ``core.db.db_path()``.
    :param out_dir: папка результата; по умолчанию
        ``Документы\\Учёт механика\\Приложения\\Приложение № N``.
    :param conn: готовое соединение SQLite (тогда не открывается и не
        закрывается модулем).
    :raises AppendixError: понятная ошибка на русском языке.
    """
    number_i = None
    try:
        number_i = _validate_number(number)
        year_i, month_i, start, end = _period(year, month)
        template = template_path(number_i)
        if not os.path.isfile(template):
            raise AppendixError(
                "Не найден оригинальный бланк Приложения № %d: %s. "
                "Проверьте комплект templates/appendices." % (number_i, template)
            )
        db_conn, own_conn = _open_db(source_path, conn)
        try:
            _ensure_app_db(db_conn, source_path)
            master = _load_master(db_conn)
            org = _org_settings(db_conn)
            branch = _branch_name(db_conn, org)
            payloads = _build_tables(number_i, db_conn, start, end, master)
        finally:
            if own_conn:
                try:
                    db_conn.close()
                except sqlite3.Error:
                    pass
        try:
            doc = Document(template)
        except Exception as exc:
            raise AppendixError(
                "Не удалось открыть оригинальный бланк Приложения № %d «%s»: %s"
                % (number_i, template, exc)
            )
        _apply_header(doc, org, branch, year_i, month_i, start, end)
        for table_index, header_count, rows in payloads:
            if table_index >= len(doc.tables):
                raise AppendixError(
                    "В бланке Приложения № %d не найдена таблица № %d — "
                    "проверьте оригинальный шаблон."
                    % (number_i, table_index + 1)
                )
            _fill_table(
                doc.tables[table_index],
                header_count,
                rows,
                "Приложение № %d, таблица %d" % (number_i, table_index + 1),
            )
        _protect_tail(doc)
        target_dir = out_dir or default_out_dir(number_i)
        try:
            if not os.path.isdir(target_dir):
                os.makedirs(target_dir)
        except OSError as exc:
            raise AppendixError(
                "Не удалось создать папку для готового файла «%s»: %s"
                % (target_dir, exc)
            )
        target = os.path.join(target_dir, _filename(number_i, year_i, month_i))
        _save_document(doc, target)
        return os.path.abspath(target)
    except AppendixError:
        raise
    except Exception as exc:
        if number_i is None:
            raise AppendixError("Не удалось сформировать приложение: %s" % exc) from exc
        raise AppendixError(
            "Не удалось сформировать Приложение № %d: %s" % (number_i, exc)
        ) from exc
