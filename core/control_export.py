# -*- coding: utf-8 -*-
"""Выгрузка журналов ТО и контроля в Excel."""

import datetime
import json
import os

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from core import control, glonass, parts, shifts


_HEADER_FILL = PatternFill("solid", fgColor="1F5D43")
_HEADER_FONT = Font(color="FFFFFF", bold=True)
_TITLE_FONT = Font(bold=True, size=14)
_THIN = Side(style="thin", color="D9D9D9")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _date_text(value):
    if not value:
        return ""
    try:
        return datetime.date.fromisoformat(str(value)[:10]).strftime("%d.%m.%Y")
    except ValueError:
        return str(value)


def _checked_items(raw):
    try:
        values = json.loads(raw or "[]")
    except (TypeError, ValueError):
        return ""
    if not isinstance(values, list):
        return ""
    return ", ".join(str(value) for value in values)


def _write(path, title, headers, rows, widths=None):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title[:31]
    sheet.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=len(headers),
    )
    title_cell = sheet.cell(row=1, column=1, value=title)
    title_cell.font = _TITLE_FONT
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 24
    for column, header in enumerate(headers, start=1):
        cell = sheet.cell(row=2, column=column, value=header)
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT
        cell.alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )
        cell.border = _BORDER
    sheet.row_dimensions[2].height = 32
    for row in rows:
        sheet.append(list(row))
    for row in sheet.iter_rows(min_row=3):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = _BORDER
    if widths:
        for index, width in enumerate(widths, start=1):
            sheet.column_dimensions[get_column_letter(index)].width = width
    else:
        for index in range(1, len(headers) + 1):
            longest = 0
            for row in sheet.iter_rows(
                min_row=2, min_col=index, max_col=index
            ):
                for cell in row:
                    longest = max(longest, len(str(cell.value or "")))
            sheet.column_dimensions[get_column_letter(index)].width = min(
                max(longest + 2, 10), 45
            )
    sheet.freeze_panes = "A3"
    sheet.auto_filter.ref = "A2:%s%d" % (
        get_column_letter(len(headers)),
        max(sheet.max_row, 2),
    )
    stamp = datetime.datetime.now().strftime("%d.%m.%Y %H:%M")
    sheet.cell(
        row=sheet.max_row + 2,
        column=1,
        value="Сформировано: %s" % stamp,
    ).font = Font(italic=True, color="777777")
    workbook.save(path)
    return path


def export_pretrip(conn, folder):
    rows = []
    for item in control.list_pretrip(conn):
        rows.append(
            [
                _date_text(item["check_date"]),
                item["check_time"],
                "%s — %s" % (item["plate"], item["brand_model"] or ""),
                item["driver_name"] or "",
                item["odometer"] if item["odometer"] is not None else "",
                item["waybill_no"],
                item["result"],
                item["defects"],
                item["inspector"],
                item["notes"],
                _checked_items(item["checklist_json"]),
            ]
        )
    path = os.path.join(folder, "Журнал предрейсового контроля.xlsx")
    return _write(
        path,
        "Журнал предрейсового контроля технического состояния",
        [
            "Дата",
            "Время",
            "Машина",
            "Водитель",
            "Одометр, км",
            "Путевой лист",
            "Результат",
            "Неисправности",
            "Кто проверял",
            "Примечание",
            "Проверенные пункты",
        ],
        rows,
        [12, 8, 28, 24, 12, 12, 14, 28, 20, 22, 50],
    )


def export_medical(conn, folder):
    rows = []
    for item in control.list_medical(conn):
        rows.append(
            [
                _date_text(item["check_date"]),
                item["check_time"],
                item["driver_name"] or "",
                item["kind"],
                item["result"],
                item["waybill_no"],
                item["medical_worker"],
                item["organization"],
                item["notes"],
            ]
        )
    path = os.path.join(folder, "Журнал медосмотров.xlsx")
    return _write(
        path,
        "Журнал медицинских осмотров водителей",
        [
            "Дата",
            "Время",
            "Водитель",
            "Вид",
            "Результат",
            "Путевой лист",
            "Медработник",
            "Организация",
            "Примечание",
        ],
        rows,
        [12, 8, 26, 16, 14, 12, 24, 30, 28],
    )


def export_plan(conn, folder):
    rows = []
    for item in control.maintenance_plan(conn):
        rows.append(
            [
                "%s — %s" % (item["plate"], item["brand_model"] or ""),
                item["service_type"],
                item["interval_km"],
                item["interval_months"],
                _date_text(item["last_date"]),
                _date_text(item["due_date"]),
                item["due_km"] if item["due_km"] is not None else "",
                item["days_left"] if item["days_left"] is not None else "",
                item["km_left"] if item["km_left"] is not None else "",
                item["status"],
            ]
        )
    path = os.path.join(folder, "План ТО.xlsx")
    return _write(
        path,
        "План технического обслуживания",
        [
            "Машина",
            "Вид ТО",
            "Интервал, км",
            "Интервал, мес.",
            "Последнее ТО",
            "Следующее по дате",
            "Следующее по км",
            "Осталось дней",
            "Осталось км",
            "Статус",
        ],
        rows,
        [28, 16, 12, 12, 14, 16, 14, 12, 12, 14],
    )


def export_history(conn, folder):
    rows = []
    for item in control.list_records(conn):
        rows.append(
            [
                _date_text(item["record_date"]),
                "%s — %s" % (item["plate"], item["brand_model"] or ""),
                item["order_no"],
                item["service_type"],
                item["odometer"] if item["odometer"] is not None else "",
                item["status"],
                item["work"],
                item["parts"],
                item["cost"] if item["cost"] is not None else "",
                item["attachments_count"],
                item["notes"],
            ]
        )
    path = os.path.join(folder, "История ТО и ремонтов.xlsx")
    return _write(
        path,
        "История ТО и ремонтов",
        [
            "Дата",
            "Машина",
            "Наряд №",
            "Вид",
            "Одометр, км",
            "Статус",
            "Работы",
            "Запчасти",
            "Стоимость, руб.",
            "Файлов",
            "Примечание",
        ],
        rows,
        [12, 28, 16, 16, 12, 14, 38, 30, 14, 9, 28],
    )


def export_documents(conn, folder):
    rows = []
    for item in control.list_documents(conn):
        rows.append(
            [
                "%s: %s"
                % (
                    "Автомобиль"
                    if item["entity_type"] == "vehicle"
                    else "Водитель",
                    item["entity_name"] or "",
                ),
                item["kind"],
                item["number"],
                _date_text(item["issue_date"]),
                _date_text(item["expiry_date"]),
                item["days_left"] if item["days_left"] is not None else "",
                item["status"],
                item["notes"],
            ]
        )
    path = os.path.join(folder, "Сроки документов.xlsx")
    return _write(
        path,
        "Сроки действия документов",
        [
            "Объект",
            "Вид документа",
            "Номер",
            "Выдано",
            "Действует до",
            "Осталось дней",
            "Статус",
            "Примечание",
        ],
        rows,
        [32, 26, 18, 12, 14, 12, 14, 28],
    )


def export_incidents(conn, folder):
    rows = []
    for item in control.list_incidents(conn):
        rows.append(
            [
                _date_text(item["incident_date"]),
                item["incident_time"],
                item["kind"],
                item["plate"] or "",
                item["driver_name"] or "",
                item["place"],
                item["circumstances"],
                item["damage"],
                item["victims"],
                item["claim"],
                item["measures"],
                item["status"],
                item["notes"],
            ]
        )
    path = os.path.join(folder, "ДТП и нарушения.xlsx")
    return _write(
        path,
        "Журнал ДТП и нарушений",
        [
            "Дата",
            "Время",
            "Вид",
            "Машина",
            "Водитель",
            "Место",
            "Обстоятельства",
            "Повреждения",
            "Пострадавшие",
            "Ущерб / выплата",
            "Мероприятия",
            "Статус",
            "Примечание",
        ],
        rows,
        [12, 8, 16, 24, 22, 24, 40, 28, 20, 18, 32, 12, 24],
    )


def export_shifts(conn, folder):
    rows = []
    weekly = shifts.weekly_issues_map(conn)
    for item in shifts.list_shifts(conn):
        issues = list(shifts.shift_issues(item))
        issues += weekly.get(
            (
                int(item["driver_id"]),
                shifts.week_key(item["shift_date"]),
            ),
            [],
        )
        issues = list(dict.fromkeys(issues))
        rows.append(
            [
                _date_text(item["shift_date"]),
                item["driver_name"],
                item["waybill_no"],
                item["shift_start"],
                item["shift_end"],
                item["driving_hours"],
                item["rest_hours"],
                item["weekly_rest_hours"],
                item["report_no"],
                item["source"],
                "; ".join(issues),
                item["notes"],
            ]
        )
    path = os.path.join(folder, "Смены водителей.xlsx")
    return _write(
        path,
        "Журнал смен водителей и режима труда/отдыха",
        [
            "Дата",
            "Водитель",
            "Путевой лист",
            "Начало",
            "Окончание",
            "Вождение, ч",
            "Отдых, ч",
            "Недельный отдых, ч",
            "Отчёт №",
            "Источник",
            "Замечания",
            "Примечание",
        ],
        rows,
        [12, 26, 12, 10, 10, 12, 12, 16, 16, 12, 40, 28],
    )


def export_parts_stock(conn, folder):
    rows = []
    for item in parts.list_parts(conn):
        rows.append(
            [
                item["name"],
                item["code"],
                item["unit"],
                item["stock"],
                item["min_qty"],
                "ниже минимума" if item["low"] else "норма",
                item["price"],
                item["notes"],
            ]
        )
    path = os.path.join(folder, "Остатки запчастей.xlsx")
    return _write(
        path,
        "Остатки запчастей",
        [
            "Наименование",
            "Код",
            "Ед.",
            "Остаток",
            "Минимум",
            "Статус",
            "Цена",
            "Примечание",
        ],
        rows,
        [34, 14, 8, 12, 12, 16, 12, 28],
    )


def export_part_movements(conn, folder):
    rows = []
    for item in parts.list_movements(conn):
        rows.append(
            [
                _date_text(item["movement_date"]),
                item["part_name"],
                item["kind"],
                item["qty"],
                item["price"],
                round(float(item["qty"] or 0) * float(item["price"] or 0), 2),
                item["plate"] or "",
                (
                    "%s от %s"
                    % (
                        item["record_type"] or "",
                        _date_text(item["record_date"]),
                    )
                    if item["maintenance_record_id"]
                    else ""
                ),
                item["document_no"],
                item["notes"],
            ]
        )
    path = os.path.join(folder, "Движения запчастей.xlsx")
    return _write(
        path,
        "Движения запчастей",
        [
            "Дата",
            "Запчасть",
            "Вид",
            "Количество",
            "Цена",
            "Сумма",
            "Автомобиль",
            "Ремонт",
            "Документ",
            "Примечание",
        ],
        rows,
        [12, 32, 12, 12, 12, 12, 22, 24, 16, 28],
    )


def export_glonass_readings(conn, folder):
    rows = []
    for item in glonass.list_readings(conn):
        rows.append(
            [
                _date_text(item["reading_date"]),
                item["plate"],
                item["odometer_km"],
                item["fuel_l"],
                item["engine_hours"],
                item["moving_hours"],
                item["idle_hours"],
                item["trips"],
                "; ".join(item["issues"]),
                item["source"],
                item["notes"],
            ]
        )
    return _write(
        os.path.join(folder, "ГЛОНАСС показания.xlsx"),
        "ГЛОНАСС",
        [
            "Дата",
            "Автомобиль",
            "Пробег, км",
            "Расход, л",
            "Моточасы",
            "В движении, ч",
            "Простой, ч",
            "Поездки",
            "Расхождения",
            "Источник",
            "Примечание",
        ],
        rows,
        [12, 20, 12, 12, 12, 14, 12, 10, 34, 12, 28],
    )


def export_glonass_devices(conn, folder):
    rows = []
    for item in glonass.list_devices(conn):
        rows.append(
            [
                item["plate"],
                item["provider"],
                item["device_id"],
                item["imei"],
                item["sim"],
                _date_text(item["installed_at"]),
                "да" if item["active"] else "нет",
                item["notes"],
            ]
        )
    return _write(
        os.path.join(folder, "ГЛОНАСС оборудование.xlsx"),
        "Оборудование ГЛОНАСС",
        [
            "Автомобиль",
            "Провайдер",
            "Прибор",
            "IMEI",
            "SIM",
            "Установлен",
            "Активно",
            "Примечание",
        ],
        rows,
        [20, 20, 18, 18, 18, 14, 10, 28],
    )


__all__ = [
    "export_pretrip",
    "export_medical",
    "export_plan",
    "export_history",
    "export_documents",
    "export_incidents",
    "export_shifts",
    "export_parts_stock",
    "export_part_movements",
    "export_glonass_readings",
    "export_glonass_devices",
]
