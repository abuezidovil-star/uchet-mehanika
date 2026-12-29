# -*- coding: utf-8 -*-
"""Загрузка данных тахографа (смен) из Excel/CSV."""

import csv
import datetime
import os

from openpyxl import Workbook, load_workbook

from core import norm, shifts


_HEADER_ALIASES = {
    "date": ("дата", "date", "день"),
    "driver": ("водитель", "фио", "driver", "водительфио"),
    "waybill_no": ("путевойлист", "пл", "пл№", "путевойлист№",
                   "waybill", "waybillno"),
    "shift_start": ("начало", "началосмены", "выезд", "start"),
    "shift_end": ("окончание", "окончаниесмены", "возврат", "end"),
    "driving_hours": ("вождение", "вождениеч", "вождениечасов",
                      "driving", "drivinghours"),
    "rest_hours": ("отдых", "отдыхч", "rest", "resthours"),
    "weekly_rest_hours": ("недельныйотдых", "недельныйотдыхч",
                          "отдыхзанеделю", "weeklyrest"),
    "report_no": ("тахограф", "отчет", "отчет№", "номеротчета",
                  "отчетно", "report", "reportno"),
    "notes": ("примечание", "комментарий", "notes"),
}

_TIME_ALIASES = {
    "shift_start": ("начало", "началосмены", "выезд"),
    "shift_end": ("окончание", "окончаниесмены", "возврат"),
}


def _clean(value):
    return str(value or "").strip()


def _date(value):
    if isinstance(value, datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, datetime.date):
        return value.isoformat()
    text = _clean(value)
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d.%m.%y"):
        try:
            return datetime.datetime.strptime(text[:10], fmt).date().isoformat()
        except ValueError:
            continue
    return ""


def _number(value):
    if value in (None, ""):
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return 0.0


def _time(value):
    text = _clean(value)
    if not text:
        return ""
    for fmt in ("%H:%M", "%H.%M", "%H:%M:%S"):
        try:
            return datetime.datetime.strptime(text[:8], fmt).strftime("%H:%M")
        except ValueError:
            continue
    return text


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
            if key in aliases:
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


def _driver_finder(conn):
    drivers = [
        {
            "id": int(row["id"]),
            "name": row["name"] or "",
            "key": row["name_key"] or norm.normalize_name(row["name"]),
        }
        for row in conn.execute(
            "SELECT id, name, name_key FROM master_drivers ORDER BY name"
        )
    ]
    exact = {driver["key"]: driver["id"] for driver in drivers}

    def find(text):
        cleaned = _clean(text)
        if not cleaned:
            return None
        key = norm.normalize_name(cleaned)
        if key in exact:
            return exact[key]
        for driver in drivers:
            if norm.names_match(driver["name"], cleaned):
                return driver["id"]
        return None

    return find


def import_shifts(conn, path):
    rows = _rows_from_file(path)
    if not rows:
        raise ValueError("Файл пуст.")
    header_index = None
    mapping = {}
    for index, row in enumerate(rows[:15]):
        mapping = _header_map(row)
        if "date" in mapping and "driver" in mapping:
            header_index = index
            break
    if header_index is None:
        raise ValueError(
            "Не найдены колонки «Дата» и «Водитель». Скачайте шаблон "
            "тахографа и заполните его."
        )
    find_driver = _driver_finder(conn)
    imported = skipped = 0
    errors = []
    for row_number, row in enumerate(rows[header_index + 1:], start=header_index + 2):
        if not any(str(value or "").strip() for value in row):
            continue

        def value(field):
            index = mapping.get(field)
            if index is None or index >= len(row):
                return None
            return row[index]

        driver_text = _clean(value("driver"))
        driver_id = find_driver(driver_text)
        if driver_id is None:
            skipped += 1
            errors.append(
                "Строка %d: водитель «%s» не найден."
                % (row_number, driver_text)
            )
            continue
        shift_date = _date(value("date"))
        if not shift_date:
            skipped += 1
            errors.append("Строка %d: не распознана дата." % row_number)
            continue
        report_no = _clean(value("report_no"))
        waybill_no = _clean(value("waybill_no"))
        if report_no:
            duplicate = conn.execute(
                "SELECT id FROM driver_shifts "
                "WHERE driver_id = ? AND shift_date = ? AND report_no = ? "
                "LIMIT 1",
                (driver_id, shift_date, report_no),
            ).fetchone()
        else:
            duplicate = conn.execute(
                "SELECT id FROM driver_shifts "
                "WHERE driver_id = ? AND shift_date = ? "
                "AND waybill_no = ? AND shift_start = ? AND shift_end = ? "
                "LIMIT 1",
                (
                    driver_id,
                    shift_date,
                    waybill_no,
                    _time(value("shift_start")),
                    _time(value("shift_end")),
                ),
            ).fetchone()
        if duplicate is not None:
            skipped += 1
            continue
        data = {
            "shift_date": shift_date,
            "driver_id": driver_id,
            "waybill_no": waybill_no,
            "shift_start": _time(value("shift_start")),
            "shift_end": _time(value("shift_end")),
            "driving_hours": _number(value("driving_hours")),
            "rest_hours": _number(value("rest_hours")),
            "weekly_rest_hours": _number(value("weekly_rest_hours")),
            "report_no": report_no,
            "source": "тахограф",
            "notes": _clean(value("notes")),
        }
        try:
            shifts.save_shift(conn, data)
        except ValueError as exc:
            skipped += 1
            errors.append("Строка %d: %s" % (row_number, exc))
            continue
        imported += 1
    return {
        "imported": imported,
        "skipped": skipped,
        "errors": errors,
    }


def save_template(conn, path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Тахограф"
    sheet.append(
        [
            "Дата",
            "Водитель",
            "ПЛ №",
            "Начало",
            "Окончание",
            "Вождение, ч",
            "Отдых, ч",
            "Недельный отдых, ч",
            "Отчёт №",
            "Примечание",
        ]
    )
    for row in conn.execute(
        "SELECT name FROM master_drivers ORDER BY name LIMIT 3"
    ):
        sheet.append(
            ["", row["name"], "", "", "", "", "", "", "", ""]
        )
    for column, width in zip(
        "ABCDEFGHIJ", (14, 28, 12, 10, 10, 12, 12, 18, 16, 28)
    ):
        sheet.column_dimensions[column].width = width
    workbook.save(path)
    return path


__all__ = ["import_shifts", "save_template"]
