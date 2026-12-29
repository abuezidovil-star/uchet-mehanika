# -*- coding: utf-8 -*-
"""Заполнение оригинальных бланков приложений № 9, 14, 15, 17, 24, 25, 26.

Модуль берёт готовые шаблоны из ``templates/appendices/Приложение № N.xlsx``
и заполняет их данными единой базы (SQLite). Оформление, объединения,
ширины, шрифты, рамки и итоговые формулы сохраняются; демонстрационные
строки шаблонов очищаются.

Состав отчётов:

* № 9  — донесение по учёту, наличию и движению ГСМ (месяц);
* № 14 — журнал наличия, движения и технического состояния ТС (месяц);
* № 15 — отчёт по расходу ГСМ (месяц);
* № 17 — отчёт по ремонту (месяц);
* № 24 — годовой отчёт по расходу ГСМ;
* № 25 — годовой отчёт о техническом состоянии ТС;
* № 26 — годовой отчёт по ремонту.

Допущения (подробнее — в README/отчёте задачи):

* В официальные формы включаются транспортные средства из ежедневника
  (``daily_vehicles.is_equipment = 0``; в личной базе — 12 машин). Малая
  механизация (триммеры, ДЭС) остаётся в ежедневнике и в эти формы не
  попадает.
* Пробег считается как разница показаний спидометра на конец и начало
  периода; если показаний нет — как сумма суточного пробега.
* В № 9 приход показывается в графе «Карта» (J). Разбивка «Нал»/«Склад»
  (K/L) в базе не хранится и остаётся пустой. Графы «м/ч на начало/конец
  месяца» (G/H) не заполняются: в базе есть только выработка моточасов за
  день, она попадает в «м/ч за месяц» (I).
* В № 15/24 стоимость топлива (M) не рассчитывается: цены ГСМ в базе нет.
* В № 17/26 стоимость относится в «всего рубли» того или иного вида
  ремонта (текущий/капитальный) и способа (подряд/хоз. способ); нормо-часы
  и раздельная стоимость работ/МТР в базе отсутствуют и остаются пустыми.
  Дни в ремонте считаются включительно по датам начала и фактического
  вывода (минимум 1 день). Записи «ТО» попадают в текущий ремонт.
* В № 25 «Дней выпуска на линию» — рабочие дни производственного
  календаря, в которые в ежедневнике есть запись (``has_data = 1``);
  «Дней в ремонте»/«на ТО» — календарные дни по maintenance_records;
  «Дней НВ» — остальные рабочие дни (не выпуск, не ремонт и не ТО);
  «Рабочих дней за год» — число рабочих дней по производственному
  календарю; «% выпуска» — формула H/L.
* В № 14 строки 6+ — текущий состав реестра ТС. Истории прибытия/убытия в
  базе нет: «прибыло»/«состоит» заполняются по составу (12 машин),
  «убыло» и «требует списания» — по признаку ``written_off`` реестра.
  «Основание постановки на учёт» и графа «Фотографии» в базе не хранятся
  и остаются пустыми.
* В № 9 таблица распределения ГСМ по видам работ (строки 61–64: ГК-6,
  Реконстр, Тех.пр., АВР ЭСХ) не заполняется: виды работ в ежедневнике
  (``activity``) не соответствуют этим категориям.

Python 3.8, openpyxl.
"""

from __future__ import annotations

import calendar
import datetime
import math
import os
import re
import sqlite3
from copy import copy
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment

from core import db as core_db
from core import orgs as core_orgs
from core import paths as core_paths
from core import production_calendar
from core import report23

__all__ = [
    "AppendixError",
    "SUPPORTED_NUMBERS",
    "generate",
]


SUPPORTED_NUMBERS = (9, 14, 15, 17, 24, 25, 26)
MONTHLY_NUMBERS = frozenset((9, 14, 15, 17))
ANNUAL_NUMBERS = frozenset((24, 25, 26))

MONTHS_NOMINATIVE = (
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
MONTHS_GENITIVE = (
    "января",
    "февраля",
    "марта",
    "апреля",
    "мая",
    "июня",
    "июля",
    "августа",
    "сентября",
    "октября",
    "ноября",
    "декабря",
)

DEFAULT_BRANCH = ""
TEMPLATE_DIR = Path(__file__).resolve().parent.parent / "templates" / "appendices"


class AppendixError(Exception):
    """Понятная ошибка формирования приложения (текст — для пользователя)."""


# ---------------------------------------------------------------------------
# Общие вспомогательные функции
# ---------------------------------------------------------------------------


def _fetch(conn, sql, params=()):
    """Выполнить SELECT и вернуть список словарей (не зависит от row_factory)."""
    cursor = conn.execute(sql, params)
    columns = [item[0] for item in cursor.description]
    return [dict(zip(columns, row)) for row in cursor.fetchall()]


def _fetchone(conn, sql, params=()):
    rows = _fetch(conn, sql, params)
    return rows[0] if rows else None


def _tables(conn):
    return set(row["name"] for row in _fetch(conn, "SELECT name FROM sqlite_master WHERE type = 'table'"))


def _require_tables(conn, names):
    existing = _tables(conn)
    missing = [name for name in names if name not in existing]
    if missing:
        raise AppendixError(
            "В базе данных не найдены таблицы: %s. Проверьте, что выбрана база «Учёт механика»."
            % ", ".join(missing)
        )


def _f(value):
    # type: (object) -> float
    if value is None or value == "":
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def _num_out(value, digits=4):
    """Число для записи в ячейку: целое — как int, дробное — округлённое."""
    if value is None or value == "":
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    if abs(number - round(number)) < 1e-9:
        return int(round(number))
    return round(number, digits)


def _round2(value):
    if value is None:
        return None
    return round(float(value) + 1e-9, 2)


def _date_obj(value):
    # type: (object) -> datetime.date
    if value is None:
        return None
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    text = str(value).strip()
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y"):
        try:
            return datetime.datetime.strptime(text[:10], fmt).date()
        except ValueError:
            continue
    return None


def _period_bounds(year, month=None):
    # type: (int, object) -> tuple
    if month is None:
        return datetime.date(int(year), 1, 1), datetime.date(int(year), 12, 31)
    month = int(month)
    last = calendar.monthrange(int(year), month)[1]
    return datetime.date(int(year), month, 1), datetime.date(int(year), month, last)


def _month_label(year, month):
    return "%s %d" % (MONTHS_NOMINATIVE[int(month) - 1], int(year))


def _last_day_of_period(year, month=None):
    return _period_bounds(year, month)[1]


def _parse_number(number):
    try:
        value = int(number)
    except (TypeError, ValueError):
        raise AppendixError(
            "Номер приложения «%s» указан неверно. Поддерживаются: %s."
            % (number, ", ".join(str(item) for item in SUPPORTED_NUMBERS))
        )
    if value not in SUPPORTED_NUMBERS:
        raise AppendixError(
            "Приложение № %d не поддерживается. Поддерживаются: %s."
            % (value, ", ".join(str(item) for item in SUPPORTED_NUMBERS))
        )
    return value


def _parse_year(year):
    try:
        value = int(year)
    except (TypeError, ValueError):
        raise AppendixError("Некорректный год отчёта «%s». Укажите год числом, например 2026." % year)
    if value < 2000 or value > 2100:
        raise AppendixError("Год отчёта %d вне допустимого диапазона (2000–2100)." % value)
    return value


def _parse_month(month, number):
    if number in ANNUAL_NUMBERS:
        return None
    if month is None or str(month).strip() == "":
        raise AppendixError("Для Приложения № %d укажите месяц (1–12)." % number)
    try:
        value = int(month)
    except (TypeError, ValueError):
        raise AppendixError("Месяц «%s» указан неверно. Нужно число от 1 до 12." % month)
    if value < 1 or value > 12:
        raise AppendixError("Месяц %d вне диапазона 1–12." % value)
    return value


def _template_path(number):
    name = "Приложение № %d.xlsx" % number
    candidates = [
        Path(core_paths.project_root()) / "templates" / "appendices" / name,
        TEMPLATE_DIR / name,
    ]
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    raise AppendixError(
        "Не найден шаблон Приложения № %d: %s. Проверьте папку templates\\appendices."
        % (number, candidates[0])
    )


def _documents_dir():
    try:
        from PyQt5.QtCore import QStandardPaths

        value = QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation)
        if value:
            return Path(value)
    except Exception:
        pass
    return Path.home() / "Documents"


def _default_out_dir(number):
    return _documents_dir() / "Учёт механика" / "Приложения" / ("Приложение № %d" % number)


def _output_filename(number, year, month):
    if number in MONTHLY_NUMBERS:
        return "Приложение № %d за %s.xlsx" % (number, _month_label(year, month))
    return "Приложение № %d за %d год.xlsx" % (number, int(year))


def _truthy(value):
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    return str(value or "").strip().lower() in ("1", "true", "yes", "да")


# ---------------------------------------------------------------------------
# Стили и строки
# ---------------------------------------------------------------------------


def _copy_style(source, target):
    target.font = copy(source.font)
    target.border = copy(source.border)
    target.fill = copy(source.fill)
    target.number_format = source.number_format
    target.protection = copy(source.protection)
    target.alignment = copy(source.alignment)


def _snapshot_style(cell):
    return {
        "font": copy(cell.font),
        "border": copy(cell.border),
        "fill": copy(cell.fill),
        "number_format": cell.number_format,
        "protection": copy(cell.protection),
        "alignment": copy(cell.alignment),
    }


def _apply_snapshot(snapshot, cell):
    cell.font = copy(snapshot["font"])
    cell.border = copy(snapshot["border"])
    cell.fill = copy(snapshot["fill"])
    cell.number_format = snapshot["number_format"]
    cell.protection = copy(snapshot["protection"])
    cell.alignment = copy(snapshot["alignment"])


def _row_height(ws, row):
    dimension = ws.row_dimensions.get(row)
    return dimension.height if dimension is not None else None


def _set_row_height(ws, row, height):
    ws.row_dimensions[row].height = height


def _clear_row(ws, row, columns):
    for column in columns:
        ws.cell(row, column).value = None


def _find_label(ws, label):
    """Найти строку, в которой есть ячейка, начинающаяся с ``label``."""
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            if cell.value is not None and str(cell.value).strip().startswith(label):
                return cell.row
    return None


def _insert_rows(ws, index, amount, style_row, style_columns):
    """Вставить строки перед ``index``, сохранив стили, высоты и объединения.

    openpyxl при ``insert_rows`` не переносит высоты строк и объединения
    ниже места вставки, поэтому переносим их вручную.
    """
    if amount <= 0:
        return
    old_max = ws.max_row
    old_heights = {}
    for row in range(index, old_max + 1):
        old_heights[row] = _row_height(ws, row)
    style_height = _row_height(ws, style_row)
    ws.insert_rows(index, amount)
    for cell_range in list(ws.merged_cells.ranges):
        if cell_range.min_row >= index:
            cell_range.shift(row_shift=amount)
    for row in range(index, index + amount):
        for column in style_columns:
            _copy_style(ws.cell(style_row, column), ws.cell(row, column))
        _set_row_height(ws, row, style_height)
    for row in range(old_max, index - 1, -1):
        _set_row_height(ws, row + amount, old_heights.get(row))


def _write_sum_row(ws, row, first, last, columns):
    for column in columns:
        if first > last:
            ws["%s%d" % (column, row)] = "=0"
        else:
            ws["%s%d" % (column, row)] = "=SUM(%s%d:%s%d)" % (column, first, column, last)


# ---------------------------------------------------------------------------
# Реквизиты организации и машин
# ---------------------------------------------------------------------------


def _branch(conn):
    """Наименование РЭС/филиала для шапки и графы «РЭС»."""
    try:
        org = core_orgs.get_org(conn)
        value = (org.get("branch") or "").strip()
        if value:
            return value
    except Exception:
        pass
    try:
        rows = _fetch(
            conn,
            "SELECT branch FROM vehicle_report_info "
            "WHERE trim(branch) <> '' ORDER BY vehicle_id LIMIT 1",
        )
        if rows:
            return rows[0]["branch"].strip()
    except Exception:
        pass
    return DEFAULT_BRANCH


def _org_title(conn):
    """Наименование организации для заголовков: РЭС/филиал из реквизитов или реестра."""
    try:
        org = core_orgs.get_org(conn)
        value = (org.get("branch") or "").strip()
        if value:
            return value
    except Exception:
        pass
    try:
        rows = _fetch(
            conn,
            "SELECT base_name, COUNT(*) AS cnt FROM master_vehicle_registry "
            "WHERE trim(base_name) <> '' GROUP BY base_name "
            "ORDER BY cnt DESC, base_name LIMIT 1",
        )
        if rows:
            return rows[0]["base_name"].strip()
    except Exception:
        pass
    return _branch(conn)


def _vehicle_info(conn, vehicle_id, master):
    try:
        info = report23.default_vehicle_info(conn, vehicle_id)
    except Exception:
        info = {}
    section = (master.get("section") or "").strip()
    result = {
        "branch": (info.get("branch") or "").strip(),
        "pu": (info.get("pu") or "").strip(),
        "inventory_no": (info.get("inventory_no") or master.get("inventory_no") or "").strip(),
        "brand_model": (info.get("brand_model") or master.get("brand_model") or "").strip(),
        "type_purpose": (info.get("type_purpose") or "").strip(),
        "address": (info.get("address") or "").strip(),
        "owner": (info.get("owner") or "ОЭН").strip(),
    }
    if not result["branch"]:
        result["branch"] = _branch(conn)
    if not result["pu"]:
        result["pu"] = section
    if not result["type_purpose"]:
        try:
            registry = _fetchone(
                conn,
                "SELECT vehicle_type FROM master_vehicle_registry WHERE vehicle_id = ?",
                (vehicle_id,),
            )
            vehicle_type = (registry or {}).get("vehicle_type") or ""
            result["type_purpose"] = _map_type(vehicle_type)
        except Exception:
            pass
    result["type_purpose"] = _map_type(result["type_purpose"])
    if not result["owner"]:
        result["owner"] = "ОЭН"
    return result


def _map_type(value):
    """Привести тип ТС из реестра к читаемому виду (в т.ч. «груз.пассаж.»)."""
    text = str(value or "").strip()
    if not text:
        return ""
    low = text.lower()
    mapped = report23.TYPE_MAP.get(low)
    if mapped:
        return mapped
    if "автогидро" in low:
        return "Автогидроподъёмник"
    if "груз" in low and "пасс" in low:
        return "грузопассажирская"
    if "легков" in low:
        return "легковая"
    if "мкм" in low:
        return "МКМ-200"
    if "соболь" in low or "грузов" in low:
        return "Грузовой"
    if "электролаб" in low:
        return "Электролаборатория"
    return text


def _fleet(conn, include_equipment=False):
    """Машины из справочника в порядке ежедневника.

    По умолчанию только транспортные средства (``is_equipment = 0``).
    """
    _require_tables(conn, ("master_vehicles",))
    tables = _tables(conn)
    if "daily_vehicles" in tables:
        where = "" if include_equipment else "WHERE COALESCE(dv.is_equipment, 0) = 0"
        sql = (
            "SELECT mv.*, COALESCE(dv.sort_order, 100000 + mv.id) AS sort_order, "
            "COALESCE(dv.calc_mode, 'km') AS calc_mode, "
            "COALESCE(dv.is_equipment, 0) AS is_equipment "
            "FROM master_vehicles mv "
            "LEFT JOIN daily_vehicles dv ON dv.vehicle_id = mv.id "
            "%s ORDER BY sort_order, mv.id" % where
        )
    else:
        sql = (
            "SELECT mv.*, 100000 + mv.id AS sort_order, 'km' AS calc_mode, "
            "0 AS is_equipment FROM master_vehicles mv ORDER BY mv.id"
        )
    rows = _fetch(conn, sql)
    for row in rows:
        row["id"] = int(row["id"])
        row["sort_order"] = int(row.get("sort_order") or row["id"])
        row["info"] = _vehicle_info(conn, row["id"], row)
    return rows


def _drivers_by_vehicle(conn):
    try:
        rows = _fetch(
            conn,
            "SELECT mdv.vehicle_id, md.name FROM master_driver_vehicles mdv "
            "JOIN master_drivers md ON md.id = mdv.driver_id "
            "WHERE mdv.active = 1 ORDER BY mdv.vehicle_id, md.name",
        )
    except Exception:
        return {}
    result = {}
    for row in rows:
        name = (row.get("name") or "").strip()
        if not name:
            continue
        names = result.setdefault(int(row["vehicle_id"]), [])
        if name not in names:
            names.append(name)
    return dict((key, ", ".join(names)) for key, names in result.items())


def _written_off_map(conn):
    try:
        rows = _fetch(conn, "SELECT vehicle_id, written_off FROM master_vehicle_registry")
    except Exception:
        return {}
    return dict((int(row["vehicle_id"]), bool(row["written_off"])) for row in rows)


def _vehicle_title(master, info=None):
    info = info or {}
    brand = (info.get("brand_model") or master.get("brand_model") or "").strip()
    if not brand:
        brand = (master.get("plate") or "").strip()
    inventory = (info.get("inventory_no") or master.get("inventory_no") or "").strip()
    if inventory:
        return "%s (%s)" % (brand, inventory)
    return brand


def _base_line(info, master):
    base = (info.get("pu") or master.get("section") or "").strip()
    branch = (info.get("branch") or "").strip()
    if branch and base:
        return "%s, %s" % (branch, base)
    return base or branch


# ---------------------------------------------------------------------------
# Ежедневник и ремонты
# ---------------------------------------------------------------------------


def _load_daily(conn, year, month=None):
    _require_tables(conn, ("daily_entries", "daily_months"))
    start, end = _period_bounds(year, month)
    where = ["dm.year = ?", "de.date >= ?", "de.date <= ?"]
    params = [int(year), start.isoformat(), end.isoformat()]
    if month is not None:
        where.insert(1, "dm.month = ?")
        params.insert(1, int(month))
    rows = _fetch(
        conn,
        "SELECT de.* FROM daily_entries de "
        "JOIN daily_months dm ON dm.id = de.month_id "
        "WHERE " + " AND ".join(where) + " ORDER BY de.vehicle_id, de.date",
        tuple(params),
    )
    grouped = {}
    for row in rows:
        grouped.setdefault(int(row["vehicle_id"]), []).append(row)
    return grouped


def _aggregate(entries):
    """Свернуть строки ежедневника машины за период."""
    result = {
        "odo_start": None,
        "odo_end": None,
        "fuel_start": None,
        "fuel_end": None,
        "mileage": 0.0,
        "hours": 0.0,
        "received": 0.0,
        "actual": 0.0,
        "norm": 0.0,
        "norm_per_100": None,
        "norm_per_hour": None,
        "fuel_type": "",
        "has_data": 0,
        "released_dates": set(),
        "first_date": None,
        "last_date": None,
    }
    for entry in entries or []:
        row = entry
        if result["first_date"] is None:
            result["first_date"] = row.get("date")
        result["last_date"] = row.get("date")
        if result["odo_start"] is None and row.get("odometer_start") is not None:
            result["odo_start"] = _f(row.get("odometer_start"))
        if row.get("odometer_end") is not None:
            result["odo_end"] = _f(row.get("odometer_end"))
        if result["fuel_start"] is None and row.get("fuel_start") is not None:
            result["fuel_start"] = _f(row.get("fuel_start"))
        if row.get("fuel_end") is not None:
            result["fuel_end"] = _f(row.get("fuel_end"))
        result["mileage"] += _f(row.get("mileage"))
        result["hours"] += _f(row.get("hours"))
        result["received"] += _f(row.get("received"))
        result["actual"] += _f(row.get("actual_consumption"))
        result["norm"] += _f(row.get("norm_consumption"))
        if row.get("norm_per_100") is not None:
            result["norm_per_100"] = _f(row.get("norm_per_100"))
        if row.get("norm_per_hour") is not None:
            result["norm_per_hour"] = _f(row.get("norm_per_hour"))
        if str(row.get("fuel_type") or "").strip():
            result["fuel_type"] = str(row.get("fuel_type")).strip()
        if _truthy(row.get("has_data")):
            result["has_data"] += 1
            if row.get("date"):
                result["released_dates"].add(str(row.get("date"))[:10])
    return result


def _odometer_as_of(conn, vehicle_id, date_iso):
    try:
        rows = _fetch(
            conn,
            "SELECT odometer_start, odometer_end, mileage FROM daily_entries "
            "WHERE vehicle_id = ? AND date <= ? ORDER BY date DESC LIMIT 1",
            (int(vehicle_id), str(date_iso)),
        )
    except Exception:
        return None
    if not rows:
        return None
    row = rows[0]
    if row.get("odometer_end") is not None:
        return _f(row.get("odometer_end"))
    if row.get("odometer_start") is not None:
        return _f(row.get("odometer_start")) + _f(row.get("mileage"))
    return None


def _fuel_as_of(conn, vehicle_id, date_iso):
    try:
        rows = _fetch(
            conn,
            "SELECT fuel_start, fuel_end FROM daily_entries "
            "WHERE vehicle_id = ? AND date <= ? ORDER BY date DESC LIMIT 1",
            (int(vehicle_id), str(date_iso)),
        )
    except Exception:
        return None
    if not rows:
        return None
    row = rows[0]
    if row.get("fuel_end") is not None:
        return _f(row.get("fuel_end"))
    if row.get("fuel_start") is not None:
        return _f(row.get("fuel_start"))
    return None


def _period_odometer(conn, master, agg, start, end):
    vehicle_id = int(master["id"])
    current = _f(master.get("odometer_current"))
    odo_start = agg.get("odo_start")
    odo_end = agg.get("odo_end")
    if odo_start is None:
        previous = (start - datetime.timedelta(days=1)).isoformat()
        odo_start = _odometer_as_of(conn, vehicle_id, previous)
    if odo_start is None:
        odo_start = _odometer_as_of(conn, vehicle_id, end.isoformat())
    if odo_start is None:
        odo_start = current
    if odo_end is None:
        odo_end = _odometer_as_of(conn, vehicle_id, end.isoformat())
    if odo_end is None:
        odo_end = odo_start
    return _f(odo_start), _f(odo_end)


def _period_fuel_start(conn, master, agg, start, end):
    vehicle_id = int(master["id"])
    if agg.get("fuel_start") is not None:
        return _f(agg.get("fuel_start"))
    previous = (start - datetime.timedelta(days=1)).isoformat()
    value = _fuel_as_of(conn, vehicle_id, previous)
    if value is None:
        value = _fuel_as_of(conn, vehicle_id, end.isoformat())
    return _f(value)


def _period_mileage(agg, odo_start, odo_end):
    if odo_start is not None and odo_end is not None and odo_end >= odo_start:
        return odo_end - odo_start
    return agg.get("mileage") or 0.0


def _fallback_defaults(record):
    start = _date_obj(record.get("record_date"))
    end = _date_obj(record.get("end_date"))
    return {
        "repair_kind": "Текущий",
        "repair_method": (record.get("repair_method") or "подряд"),
        "fault_unit": "",
        "defect": "",
        "start_date": start.isoformat() if start else "",
        "planned_date": end.isoformat() if end else "",
        "status_note": record.get("status_note") or record.get("work") or "",
    }


def _normalize_kind(kind):
    text = str(kind or "").strip()
    low = text.lower()
    if "капитал" in low:
        return "Капитальный"
    if low == "то" or low.startswith("то") or "сезонн" in low:
        return "ТО"
    if text:
        return text
    return "Текущий"


def _records(conn, year, month=None):
    _require_tables(conn, ("maintenance_records",))
    start, end = _period_bounds(year, month)
    rows = _fetch(
        conn,
        "SELECT * FROM maintenance_records WHERE record_date >= ? AND record_date <= ? "
        "ORDER BY record_date, id",
        (start.isoformat(), end.isoformat()),
    )
    for record in rows:
        record["id"] = int(record.get("id") or 0)
        record["vehicle_id"] = int(record.get("vehicle_id") or 0)
        try:
            defaults = report23.report_defaults(record)
        except Exception:
            defaults = _fallback_defaults(record)
        start_date = _date_obj(record.get("record_date"))
        end_date = _date_obj(record.get("end_date")) or start_date
        if start_date and end_date and end_date < start_date:
            end_date = start_date
        record["_defaults"] = defaults
        record["_start_date"] = start_date
        record["_end_date"] = end_date
        record["_days"] = (
            (end_date - start_date).days + 1 if (start_date and end_date) else 1
        )
        record["_kind"] = _normalize_kind(defaults.get("repair_kind"))
        record["_method"] = str(
            record.get("repair_method") or defaults.get("repair_method") or "подряд"
        ).strip()
        record["_cost"] = _f(record.get("cost"))
    return rows


def _is_khoz(method):
    low = str(method or "").lower()
    return any(key in low for key in ("хоз", "собственн", "самост", "своим"))


def _cause_text(record):
    defaults = record.get("_defaults") or {}
    cause = str(record.get("defect") or "").strip()
    if not cause:
        cause = str(record.get("fault_unit") or "").strip()
    if not cause:
        cause = str(defaults.get("defect") or "").strip()
    if not cause:
        cause = "ТО" if (record.get("_kind") or defaults.get("repair_kind")) == "ТО" else "ремонт"
    return cause


def _planned_text(record):
    text = str(record.get("status_note") or "").strip()
    if not text:
        text = str(record.get("work") or "").strip()
    if not text:
        text = str(record.get("defect") or "").strip()
    if not text:
        text = str(record.get("_kind") or "ремонт")
    return text


def _open_repairs(conn, end_date):
    """Незавершённые на дату окончания периода ремонты по машинам."""
    try:
        rows = _fetch(
            conn,
            "SELECT * FROM maintenance_records WHERE record_date <= ? "
            "ORDER BY record_date, id",
            (end_date.isoformat(),),
        )
    except Exception:
        return {}
    result = {}
    done_words = ("выполнено", "выполнена", "закрыто", "завершено", "done")
    for record in rows:
        status = str(record.get("status") or "").strip().lower()
        end = _date_obj(record.get("end_date"))
        if status in done_words and (end is None or end <= end_date):
            continue
        vehicle_id = int(record.get("vehicle_id") or 0)
        result.setdefault(vehicle_id, []).append(record)
    return result


def _workdays(start, end):
    days = []
    current = start
    while current <= end:
        if production_calendar.is_workday(current):
            days.append(current)
        current += datetime.timedelta(days=1)
    return days


# ---------------------------------------------------------------------------
# Заголовки и периоды
# ---------------------------------------------------------------------------


def _replace_org(text, org):
    return re.sub(r'"[_\s]{5,}"', '"%s"' % (org or ""), str(text or ""))


def _set_title_15(ws, org, month_label):
    text = _replace_org(ws["A15"].value, org)
    text = re.sub(r"за месяц\s+на\s+[_ ]+", "за %s г." % month_label, text)
    ws["A15"] = text.strip()


def _set_title_24(ws, org, year):
    text = _replace_org(ws["A15"].value, org)
    text = re.sub(r"за\s+20__\s+год", "за %d год" % int(year), text)
    ws["A15"] = text.strip()


def _set_title_17(ws, org, year, month):
    text = _replace_org(ws["A9"].value, org)
    text = re.sub(r"за месяц\s+20__\s+г\.", "за %s г." % _month_label(year, month), text)
    ws["A9"] = text.strip()


def _set_title_25(ws, org, year):
    text = _replace_org(ws["A15"].value, org)
    text = re.sub(r"за\s+20__\s+г\.", "за %d г." % int(year), text)
    ws["A15"] = text.strip()


def _set_title_26(ws, org, year):
    text = _replace_org(ws["A9"].value, org)
    text = re.sub(r"за\s+20__\s+г\.", "за %d г." % int(year), text)
    ws["A9"] = text.strip()


def _approval_phrase(year, month=None):
    day = _last_day_of_period(year, month)
    return "«%02d» %s %d год" % (
        day.day,
        MONTHS_GENITIVE[day.month - 1],
        day.year,
    )


def _set_approval_13(ws, year, month=None):
    day = _last_day_of_period(year, month)
    ws["L13"] = "«%02d» %s" % (day.day, MONTHS_GENITIVE[day.month - 1])
    ws["M13"] = "%d год" % int(year)


# ---------------------------------------------------------------------------
# Приложение № 9
# ---------------------------------------------------------------------------


def _fuel_group(fuel_type):
    text = str(fuel_type or "").upper().replace(" ", "")
    if "95" in text:
        return "АИ-95"
    if "80" in text:
        return "АИ-80"
    if "ДТ" in text or "ДИЗ" in text or "DIESEL" in text:
        return "ДТ"
    return "АИ-92"


def _build_9(ws, conn, year, month):
    ws["A8"] = _org_title(conn)
    ws["A10"] = "%s г." % _month_label(year, month)
    fleet = _fleet(conn, include_equipment=False)
    daily = _load_daily(conn, year, month)
    start, end = _period_bounds(year, month)
    blocks = (
        ("АИ-80", "Итого АИ-80:"),
        ("АИ-92", "Итого АИ-92:"),
        ("ДТ", "Итого ДТ:"),
        ("АИ-95", "Итого АИ-95"),
    )
    groups = dict((name, []) for name, _label in blocks)
    for master in fleet:
        vehicle_id = int(master["id"])
        agg = _aggregate(daily.get(vehicle_id, []))
        odo_start, odo_end = _period_odometer(conn, master, agg, start, end)
        fuel_start = _period_fuel_start(conn, master, agg, start, end)
        fuel_type = agg.get("fuel_type") or master.get("fuel_type") or ""
        groups[_fuel_group(fuel_type)].append(
            (master, agg, odo_start, odo_end, fuel_start, fuel_type)
        )

    previous_total = 13
    last_total = 13
    for name, label in blocks:
        total = _find_label(ws, label)
        if total is None:
            raise AppendixError(
                "В шаблоне Приложения № 9 не найдена итоговая строка «%s»." % label
            )
        data_start = previous_total + 1
        data_end = total - 1
        capacity = data_end - data_start + 1
        items = groups[name]
        if len(items) > capacity:
            delta = len(items) - capacity
            _insert_rows(ws, total, delta, data_start, range(1, 17))
            total += delta
        for row in range(data_start, total):
            _clear_row(ws, row, range(1, 17))
        for index, item in enumerate(items):
            _write_9_row(ws, data_start + index, item)
        _write_sum_row(ws, total, data_start, total - 1, "JKLMNOP")
        previous_total = total
        last_total = total
    for row in range(14, last_total + 1):
        ws.row_dimensions[row].hidden = False


def _write_9_row(ws, row, item):
    master, agg, odo_start, odo_end, fuel_start, _fuel_type = item
    info = master["info"]
    mileage = _period_mileage(agg, odo_start, odo_end)
    norm_per_100 = agg.get("norm_per_100")
    if norm_per_100 is None:
        norm_per_100 = master.get("fuel_norm")
    norm_per_hour = agg.get("norm_per_hour")
    hours = agg.get("hours") or 0.0
    received = agg.get("received") or 0.0
    values = {
        "A": _vehicle_title(master, info),
        "B": _num_out(odo_start),
        "C": _num_out(odo_end),
        "D": _num_out(mileage),
        "E": _num_out(norm_per_100 if norm_per_100 is not None else 0, 2),
        "F": _num_out(norm_per_hour if norm_per_hour is not None else 0, 2),
        "G": None,
        "H": None,
        "I": _num_out(hours, 2),
        "J": _num_out(received, 4),
        "K": None,
        "L": None,
        "N": _num_out(fuel_start, 4),
    }
    for column, value in values.items():
        ws["%s%d" % (column, row)] = value
    mode = str(master.get("calc_mode") or "km")
    if mode == "hours":
        formula = "=F{r}*I{r}".format(r=row)
    elif mode == "km_hours":
        formula = "=(D{r}*E{r}/100)+(I{r}*F{r})".format(r=row)
    else:
        formula = "=D{r}*E{r}/100".format(r=row)
    ws["M%d" % row] = formula
    ws["O%d" % row] = "=N{r}+J{r}+K{r}+L{r}-M{r}".format(r=row)
    ws["P%d" % row] = "=O%d" % row


# ---------------------------------------------------------------------------
# Приложение № 14
# ---------------------------------------------------------------------------


def _build_14(ws, conn, year, month):
    start, end = _period_bounds(year, month)
    fleet = _fleet(conn, include_equipment=False)
    org_title = _org_title(conn)
    branch = _branch(conn)
    written = _written_off_map(conn)
    open_repairs = _open_repairs(conn, end)
    drivers = _drivers_by_vehicle(conn)
    ws["A5"] = "по состоянию на %s" % end.strftime("%d.%m.%Y")
    for column in range(7, 25):
        ws.cell(5, column).value = None

    count = len(fleet)
    data_start = 6
    capacity = 12
    total_rows = max(capacity, count)
    if count > capacity:
        _insert_rows(ws, data_start + capacity, count - capacity, data_start, range(1, 26))
    snapshot = dict(
        (column, _snapshot_style(ws.cell(data_start, column))) for column in range(1, 26)
    )
    for row in range(data_start, data_start + total_rows):
        _clear_row(ws, row, range(1, 26))
        for column in range(1, 26):
            _apply_snapshot(snapshot[column], ws.cell(row, column))
        ws.row_dimensions[row].height = 30.0

    own_count = 0
    written_count = 0
    open_count = 0
    for index, master in enumerate(fleet):
        row = data_start + index
        vehicle_id = int(master["id"])
        info = master["info"]
        is_written = bool(written.get(vehicle_id))
        is_open = bool(open_repairs.get(vehicle_id))
        owner = (info.get("owner") or "ОЭН").strip()
        is_own = "ОЭН" in owner.upper()
        odometer = _odometer_as_of(conn, vehicle_id, end.isoformat())
        if odometer is None:
            odometer = _f(master.get("odometer_current"))
        if is_written:
            measures = "оформляются документы на списание"
        elif is_open:
            measures = _planned_text(open_repairs[vehicle_id][0])
        else:
            measures = ""
        values = [
            index + 1,
            info.get("inventory_no") or "",
            info.get("branch") or branch,
            org_title,
            info.get("pu") or master.get("section") or "",
            "",
            1,
            1 if is_own else 0,
            0 if is_own else 1,
            1 if is_written else 0,
            1,
            0 if (is_written or is_open) else 1,
            1 if is_open else 0,
            1 if is_written else 0,
            info.get("brand_model") or master.get("brand_model") or "",
            info.get("type_purpose") or "",
            master.get("plate") or "",
            master.get("year"),
            "Да" if master.get("has_glonass") else "Нет",
            _num_out(odometer),
            "технически неисправна" if (is_written or is_open) else "технически исправна",
            measures,
            drivers.get(vehicle_id, ""),
            "",
        ]
        for column, value in enumerate(values, start=1):
            ws.cell(row, column).value = value
        own_count += 1 if is_own else 0
        written_count += 1 if is_written else 0
        open_count += 1 if is_open else 0

    sound = count - written_count - open_count
    if sound < 0:
        sound = 0
    ws["G5"] = count
    ws["H5"] = own_count
    ws["I5"] = count - own_count
    ws["J5"] = written_count
    ws["K5"] = count
    ws["L5"] = sound
    ws["M5"] = open_count
    ws["N5"] = written_count


# ---------------------------------------------------------------------------
# Приложения № 15 и № 24
# ---------------------------------------------------------------------------


def _build_15_24(ws, conn, number, year, month):
    fleet = _fleet(conn, include_equipment=False)
    daily = _load_daily(conn, year, month)
    start, end = _period_bounds(year, month)
    org = _org_title(conn)
    if number == 15:
        _set_title_15(ws, org, _month_label(year, month))
    else:
        _set_title_24(ws, org, year)
    _set_approval_13(ws, year, month)

    total = _find_label(ws, "ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ")
    if total is None:
        raise AppendixError(
            "В шаблоне Приложения № %d не найдена строка «ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ»."
            % number
        )
    data_start = 19
    capacity = total - data_start
    if len(fleet) > capacity:
        delta = len(fleet) - capacity
        _insert_rows(ws, total, delta, data_start, range(1, 14))
        total += delta
    for row in range(data_start, total):
        _clear_row(ws, row, range(1, 14))

    for index, master in enumerate(fleet):
        row = data_start + index
        vehicle_id = int(master["id"])
        info = master["info"]
        agg = _aggregate(daily.get(vehicle_id, []))
        odo_start, odo_end = _period_odometer(conn, master, agg, start, end)
        mileage = _period_mileage(agg, odo_start, odo_end)
        fuel_type = agg.get("fuel_type") or master.get("fuel_type") or ""
        values = [
            index + 1,
            _vehicle_title(master, info),
            info.get("type_purpose") or "",
            master.get("plate") or "",
            info.get("pu") or master.get("section") or "",
            info.get("owner") or "ОЭН",
            fuel_type,
            _num_out(odo_start),
            _num_out(odo_end),
            _num_out(mileage),
            _num_out(agg.get("hours") or 0.0, 2),
            _round2(agg.get("actual") or 0.0),
            None,
        ]
        for column, value in enumerate(values, start=1):
            ws.cell(row, column).value = value

    _write_sum_row(ws, total, data_start, total - 1, "JKLM")
    water_total = _find_label(ws, "ИТОГО ВОДНЫЙ ТРАНСПОРТ")
    if water_total is not None:
        water_row = water_total - 1
        _clear_row(ws, water_row, range(1, 14))
        _write_sum_row(ws, water_total, water_row, water_row, "JKLM")


# ---------------------------------------------------------------------------
# Приложения № 17 и № 26
# ---------------------------------------------------------------------------


def _archive_common_values(index, master, info):
    return [
        index,
        info.get("branch") or "",
        info.get("pu") or master.get("section") or "",
        info.get("inventory_no") or "",
        info.get("brand_model") or master.get("brand_model") or "",
        info.get("type_purpose") or "",
        master.get("plate") or "",
        master.get("year"),
        info.get("address") or "",
        info.get("owner") or "ОЭН",
    ]


def _route_17(record):
    cost = _round2(record.get("_cost") or 0.0)
    khoz = _is_khoz(record.get("_method"))
    capital = record.get("_kind") == "Капитальный"
    if capital:
        return {"O": cost, ("Y" if khoz else "U"): cost}
    return {"O": cost, ("T" if khoz else "P"): cost}


def _route_26(record):
    cost = _round2(record.get("_cost") or 0.0)
    khoz = _is_khoz(record.get("_method"))
    capital = record.get("_kind") == "Капитальный"
    if capital:
        return {"W" if khoz else "S": cost}
    return {"R" if khoz else "N": cost}


def _vehicle_lookup(conn, vehicle_id, cache):
    if vehicle_id in cache:
        return cache[vehicle_id]
    rows = _fetch(conn, "SELECT * FROM master_vehicles WHERE id = ?", (int(vehicle_id),))
    if not rows:
        return None
    master = rows[0]
    master["id"] = int(master["id"])
    master["sort_order"] = 100000 + int(master["id"])
    master["calc_mode"] = "km"
    master["is_equipment"] = 0
    master["info"] = _vehicle_info(conn, int(master["id"]), master)
    cache[vehicle_id] = master
    return master


def _build_17_26(ws, conn, number, year, month):
    org = _org_title(conn)
    all_fleet = _fleet(conn, include_equipment=True)
    cache = dict((int(item["id"]), item) for item in all_fleet)
    order = dict((int(item["id"]), int(item.get("sort_order") or item["id"])) for item in all_fleet)
    records = _records(conn, year, month)

    if number == 17:
        _set_title_17(ws, org, year, month)
        ws["W7"] = _approval_phrase(year, month)
        rows = []
        for record in records:
            master = _vehicle_lookup(conn, int(record["vehicle_id"]), cache)
            if master is None:
                continue
            rows.append((record, master))
        rows.sort(
            key=lambda pair: (
                pair[0]["_start_date"] or datetime.date.min,
                order.get(int(pair[0]["vehicle_id"]), 100000 + int(pair[0]["vehicle_id"])),
                pair[0]["id"],
            )
        )
        total = _find_label(ws, "ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ")
        if total is None:
            raise AppendixError(
                "В шаблоне Приложения № 17 не найдена строка «ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ»."
            )
        data_start = 16
        capacity = total - data_start
        if len(rows) > capacity:
            delta = len(rows) - capacity
            _insert_rows(ws, total, delta, data_start, range(1, 26))
            total += delta
        for row in range(data_start, total):
            _clear_row(ws, row, range(1, 26))
        for index, (record, master) in enumerate(rows):
            row = data_start + index
            info = master["info"]
            values = _archive_common_values(index + 1, master, info)
            values.extend([
                _cause_text(record),
                _planned_text(record),
                record["_end_date"],
                int(record["_days"]),
            ])
            for column, value in enumerate(values, start=1):
                ws.cell(row, column).value = value
            costs = _route_17(record)
            for column in ("O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y"):
                ws["%s%d" % (column, row)] = costs.get(column)
            ws.cell(row, 13).number_format = "DD.MM.YYYY"
            _fit_wrapped_row(ws, row)
        _write_sum_row(
            ws, total, data_start, total - 1, "NOPQRSTUVWXY"
        )
        _write_water_section(ws, "NOPQRSTUVWXY", 25)
    else:
        _set_title_26(ws, org, year)
        ws["U7"] = _approval_phrase(year, month)
        grouped = {}
        for record in records:
            vehicle_id = int(record["vehicle_id"])
            master = _vehicle_lookup(conn, vehicle_id, cache)
            if master is None:
                continue
            item = grouped.get(vehicle_id)
            if item is None:
                item = {
                    "master": master,
                    "count": 0,
                    "days": 0,
                    "cost": 0.0,
                    "N": 0.0,
                    "R": 0.0,
                    "S": 0.0,
                    "W": 0.0,
                }
                grouped[vehicle_id] = item
            item["count"] += 1
            item["days"] += int(record["_days"])
            item["cost"] += _f(record.get("_cost"))
            for column, value in _route_26(record).items():
                item[column] += _f(value)
        rows = sorted(
            grouped.values(),
            key=lambda item: (
                order.get(int(item["master"]["id"]), 100000 + int(item["master"]["id"])),
                item["master"].get("plate") or "",
            ),
        )
        total = _find_label(ws, "ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ")
        if total is None:
            raise AppendixError(
                "В шаблоне Приложения № 26 не найдена строка «ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ»."
            )
        data_start = 16
        capacity = total - data_start
        if len(rows) > capacity:
            delta = len(rows) - capacity
            _insert_rows(ws, total, delta, data_start, range(1, 24))
            total += delta
        for row in range(data_start, total):
            _clear_row(ws, row, range(1, 24))
        for index, item in enumerate(rows):
            row = data_start + index
            master = item["master"]
            info = master["info"]
            values = _archive_common_values(index + 1, master, info)
            values.extend([
                int(item["count"]),
                int(item["days"]),
                _round2(item["cost"]),
                _round2(item["N"]),
                None,
                None,
                None,
                _round2(item["R"]),
                _round2(item["S"]),
                None,
                None,
                None,
                _round2(item["W"]),
            ])
            for column, value in enumerate(values, start=1):
                ws.cell(row, column).value = value
        _write_sum_row(ws, total, data_start, total - 1, "KLMNOPQRSTUVW")
        _write_water_section(ws, "KLMNOPQRSTUVW", 23)


def _fit_wrapped_row(ws, row):
    """Перенести длинный текст в графах причины/мероприятий и подобрать высоту."""
    widths = ((5, 30), (9, 22), (10, 16), (11, 18), (12, 50))
    lines = 1
    for column, width in widths:
        cell = ws.cell(row, column)
        text = str(cell.value or "")
        if not text:
            continue
        alignment = copy(cell.alignment)
        alignment.wrap_text = True
        cell.alignment = alignment
        lines = max(lines, int(math.ceil(len(text) / float(width))))
    ws.row_dimensions[row].height = max(15.0, min(140.0, lines * 14.5 + 1.0))


def _write_water_section(ws, columns, max_column):
    water_total = _find_label(ws, "ИТОГО ВОДНЫЙ ТРАНСПОРТ")
    if water_total is None:
        return
    water_row = water_total - 1
    _clear_row(ws, water_row, range(1, max_column + 1))
    for column in columns:
        ws["%s%d" % (column, water_total)] = "=SUM(%s%d)" % (column, water_row)


# ---------------------------------------------------------------------------
# Приложение № 25
# ---------------------------------------------------------------------------


def _build_25(ws, conn, year, month):
    start, end = _period_bounds(year, None)
    fleet = _fleet(conn, include_equipment=False)
    org = _org_title(conn)
    _set_title_25(ws, org, year)
    _set_approval_13(ws, year, None)
    records = _records(conn, year, None)
    daily = _load_daily(conn, year, None)
    workdays = _workdays(start, end)
    workday_keys = set(day.isoformat() for day in workdays)
    records_by_vehicle = {}
    for record in records:
        records_by_vehicle.setdefault(int(record["vehicle_id"]), []).append(record)

    total = _find_label(ws, "ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ")
    if total is None:
        raise AppendixError(
            "В шаблоне Приложения № 25 не найдена строка «ИТОГО НАЗЕМНЫЙ ТРАНСПОРТ»."
        )
    data_start = 19
    capacity = total - data_start
    if len(fleet) > capacity:
        delta = len(fleet) - capacity
        _insert_rows(ws, total, delta, data_start, range(1, 14))
        total += delta
    for row in range(data_start, total):
        _clear_row(ws, row, range(1, 14))

    for index, master in enumerate(fleet):
        row = data_start + index
        vehicle_id = int(master["id"])
        info = master["info"]
        released = set(
            str(entry.get("date"))[:10]
            for entry in daily.get(vehicle_id, [])
            if _truthy(entry.get("has_data"))
        )
        repair_days = set()
        to_days = set()
        for record in records_by_vehicle.get(vehicle_id, []):
            day_start = record["_start_date"]
            day_end = record["_end_date"] or day_start
            if day_start is None:
                continue
            if day_start < start:
                day_start = start
            if day_end > end:
                day_end = end
            if day_end < day_start:
                continue
            target = to_days if record["_kind"] == "ТО" else repair_days
            current = day_start
            while current <= day_end:
                target.add(current.isoformat())
                current += datetime.timedelta(days=1)
        days_on_line = len(released & workday_keys)
        days_in_repair = len(repair_days)
        days_on_to = len(to_days)
        days_nv = 0
        for day in workdays:
            key = day.isoformat()
            if key in released or key in repair_days or key in to_days:
                continue
            days_nv += 1
        values = [
            index + 1,
            _vehicle_title(master, info),
            info.get("type_purpose") or "",
            master.get("plate") or "",
            master.get("year"),
            _base_line(info, master),
            info.get("owner") or "ОЭН",
            days_on_line,
            days_in_repair,
            days_on_to,
            days_nv,
            len(workdays),
        ]
        for column, value in enumerate(values, start=1):
            ws.cell(row, column).value = value
        ws.cell(row, 13).value = "=IFERROR(H{r}/L{r}, 0)".format(r=row)

    _write_sum_row(ws, total, data_start, total - 1, "HIJKL")
    ws["M%d" % total] = "=IFERROR(SUM(H{f}:H{l})/SUM(L{f}:L{l}), 0)".format(
        f=data_start, l=total - 1
    )


# ---------------------------------------------------------------------------
# Публичная функция
# ---------------------------------------------------------------------------


def _period_for_message(year, month):
    if month is None:
        return "%d год" % int(year)
    return "%s" % _month_label(year, month)


def generate(number, year, month=None, source_path=None, out_dir=None, conn=None):
    """Сформировать приложение № ``number`` и вернуть путь к готовому файлу.

    :param number: 9, 14, 15, 17 (месячные) или 24, 25, 26 (годовые).
    :param year: год отчёта.
    :param month: месяц 1–12 для месячных приложений; для годовых — ``None``.
    :param source_path: путь к SQLite-базе (по умолчанию ``core.db.db_path()``).
    :param out_dir: папка вывода; по умолчанию
        ``Документы\\Учёт механика\\Приложения\\Приложение № N``.
    :param conn: готовое соединение SQLite; если передано, используется оно.
    :raises AppendixError: понятная ошибка на русском языке.
    """
    number = _parse_number(number)
    year = _parse_year(year)
    month = _parse_month(month, number)

    own_connection = False
    previous_row_factory = None
    row_factory_changed = False
    if conn is None:
        path = str(source_path) if source_path else core_db.db_path()
        if not os.path.isfile(path):
            raise AppendixError(
                "Не найдена база данных «%s». Укажите верный путь source_path "
                "или сформируйте базу в программе." % path
            )
        try:
            conn = core_db.connect(path)
        except Exception as exc:
            raise AppendixError("Не удалось открыть базу данных «%s»: %s" % (path, exc))
        own_connection = True
    else:
        # Часть переиспользуемых функций (report23, orgs) ожидает sqlite3.Row;
        # для чужого соединения временно включаем его и возвращаем как было.
        try:
            previous_row_factory = conn.row_factory
            if previous_row_factory is not sqlite3.Row:
                conn.row_factory = sqlite3.Row
                row_factory_changed = True
        except Exception:
            row_factory_changed = False

    try:
        template = _template_path(number)
        try:
            workbook = load_workbook(str(template))
        except Exception as exc:
            raise AppendixError(
                "Не удалось открыть шаблон Приложения № %d «%s»: %s"
                % (number, template, exc)
            )
        target = None
        try:
            if number == 14:
                if "Лист1 (2)" not in workbook.sheetnames:
                    raise AppendixError(
                        "В шаблоне Приложения № 14 не найден лист «Лист1 (2)»."
                    )
                ws = workbook["Лист1 (2)"]
            else:
                ws = workbook.active
            if number == 9:
                _build_9(ws, conn, year, month)
            elif number == 14:
                _build_14(ws, conn, year, month)
            elif number in (15, 24):
                _build_15_24(ws, conn, number, year, month)
            elif number in (17, 26):
                _build_17_26(ws, conn, number, year, month)
            elif number == 25:
                _build_25(ws, conn, year, month)
            if number == 14:
                workbook.active = workbook.sheetnames.index("Лист1 (2)")
            try:
                workbook.calculation.fullCalcOnLoad = True
            except Exception:
                pass

            if out_dir is None:
                folder = _default_out_dir(number)
            else:
                folder = Path(out_dir).expanduser()
                if folder.exists() and not folder.is_dir():
                    raise AppendixError(
                        "Путь вывода «%s» существует, но не является папкой." % folder
                    )
            try:
                folder.mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                raise AppendixError(
                    "Не удалось создать папку для сохранения «%s»: %s" % (folder, exc)
                )
            target = folder / _output_filename(number, year, month)
            try:
                workbook.save(str(target))
            except PermissionError:
                raise AppendixError(
                    "Не удалось сохранить файл «%s»: возможно, он открыт в Excel. "
                    "Закройте файл и повторите." % target
                )
            except OSError as exc:
                raise AppendixError(
                    "Не удалось сохранить файл «%s»: %s" % (target, exc)
                )
        finally:
            try:
                workbook.close()
            except Exception:
                pass
        return str(target)
    except AppendixError:
        raise
    except sqlite3.Error as exc:
        raise AppendixError(
            "Ошибка чтения базы данных при формировании Приложения № %d: %s"
            % (number, exc)
        )
    except Exception as exc:
        raise AppendixError(
            "Не удалось сформировать Приложение № %d за %s: %s"
            % (number, _period_for_message(year, month), exc)
        )
    finally:
        if row_factory_changed:
            try:
                conn.row_factory = previous_row_factory
            except Exception:
                pass
        if own_connection:
            try:
                conn.close()
            except Exception:
                pass
