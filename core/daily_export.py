# -*- coding: utf-8 -*-
"""Выгрузка карточки ежедневника ГСМ в Excel для печати и подписи.

Форма повторяет исходный лист: утверждение, объединённая шапка, все дни
месяца, итоги, расшифровка по видам деятельности и подписи начальника РЭС
и механика ООП РЭС.
"""

from __future__ import annotations

import datetime
import os
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from core import daily_store as store

FONT_NAME = "Times New Roman"
THIN = Side(style="thin", color="808080")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="F2EFE6")
HEADER_FONT = Font(name=FONT_NAME, size=8)
DATA_FONT = Font(name=FONT_NAME, size=9)
TITLE_FONT = Font(name=FONT_NAME, size=12)
APPROVAL_FONT = Font(name=FONT_NAME, size=10)
TOTAL_FONT = Font(name=FONT_NAME, size=9, bold=True)
SIGN_FONT = Font(name=FONT_NAME, size=10)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
CENTER_NO_WRAP = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
TOP_RIGHT = Alignment(horizontal="right", vertical="top")

HEADER_ROW = 9
DATA_START = 12
COLUMN_WIDTHS = (11, 9, 17, 10, 13, 13, 9, 9, 13, 13, 11, 10, 11, 12, 26)
ACTIVITY_LABELS = (
    "Передача э/э",
    'Полигон 1',
    'Полигон 2',
    'Полигон 3',
    'Полигон 4',
)
SIGNATURE_LINES = (
    ("Начальник РЭС", "________________"),
    ("Механик ООП РЭС", "________________"),
)

_HEADERS = (
    (0, 0, 3, 1, "Дата"),
    (0, 1, 3, 1, "Вид топлива"),
    (0, 2, 3, 1, "номер путевого листа"),
    (0, 3, 1, 2, "Норма расхода"),
    (0, 5, 1, 2, "Остаток на начало"),
    (0, 7, 1, 1, "Приход"),
    (0, 8, 1, 2, "Текущие показания"),
    (0, 10, 2, 1, "Общий пробег за месяц"),
    (0, 11, 1, 2, "Расход"),
    (0, 13, 3, 1, "Остаток на конец"),
    (0, 14, 3, 1, "Вид деятельности"),
    (1, 3, 1, 1, "Пробег"),
    (1, 4, 1, 1, "на работу спец.оборудования"),
    (1, 5, 1, 1, "Показания спидометра"),
    (1, 6, 1, 1, "Кол-во"),
    (1, 7, 1, 1, "Кол-во"),
    (1, 8, 1, 1, "Показания спидометра"),
    (1, 9, 1, 1, "на работу спец.оборудования"),
    (1, 11, 1, 1, "Норма"),
    (1, 12, 1, 1, "Фактически"),
    (2, 3, 1, 1, "л/100км"),
    (2, 4, 1, 1, "л/час"),
    (2, 5, 1, 1, "км"),
    (2, 6, 1, 1, "л"),
    (2, 7, 1, 1, "л"),
    (2, 8, 1, 1, "км"),
    (2, 9, 1, 1, "час"),
    (2, 10, 1, 1, "км"),
    (2, 11, 1, 1, "л"),
    (2, 12, 1, 1, "л"),
)


def _safe_sheet_name(text, used):
    value = re.sub(r"[\[\]:*?/\\]", "_", str(text or "Лист")).strip() or "Лист"
    value = value[:31]
    base = value
    number = 2
    while value in used:
        suffix = "_%d" % number
        value = base[: 31 - len(suffix)] + suffix
        number += 1
    used.add(value)
    return value


def _safe_filename(text):
    value = re.sub(r'[<>:"/\\|?*]', "_", str(text or ""))
    return value.strip().strip(".")


def _merge(ws, row, col, rowspan, colspan, value, font, fill=None,
           alignment=CENTER, border=False):
    end_row = row + rowspan - 1
    end_col = col + colspan - 1
    for r in range(row, end_row + 1):
        for c in range(col, end_col + 1):
            cell = ws.cell(r, c)
            if border:
                cell.border = BORDER
            if fill is not None:
                cell.fill = fill
    cell = ws.cell(row, col)
    cell.value = value
    cell.font = font
    cell.alignment = alignment
    if border:
        cell.border = BORDER
    if rowspan > 1 or colspan > 1:
        ws.merge_cells(
            start_row=row,
            start_column=col,
            end_row=end_row,
            end_column=end_col,
        )


def _style_data_cell(cell, number_format=None, alignment=CENTER_NO_WRAP):
    cell.font = DATA_FONT
    cell.border = BORDER
    cell.alignment = alignment
    if number_format:
        cell.number_format = number_format


def _write_auth_block(ws, year):
    lines = (
        "УТВЕРЖДАЮ",
        'Директор филиала «Северо-Кавказский» АО «Оборонэнерго»',
        "________________ А.С. Багдасаров",
        "_______ %d г." % int(year),
    )
    for index, line in enumerate(lines, start=1):
        _merge(
            ws,
            index,
            9,
            1,
            7,
            line,
            APPROVAL_FONT,
            alignment=RIGHT,
        )
    for row in range(1, 5):
        ws.row_dimensions[row].height = 15


def _write_header(ws):
    for index in range(3):
        ws.row_dimensions[HEADER_ROW + index].height = (22, 36, 14)[index]
    for r in range(HEADER_ROW, HEADER_ROW + 3):
        for c in range(1, 16):
            cell = ws.cell(r, c)
            cell.fill = HEADER_FILL
            cell.border = BORDER
            cell.font = HEADER_FONT
            cell.alignment = CENTER
    for row_offset, col_offset, rowspan, colspan, text in _HEADERS:
        _merge(
            ws,
            HEADER_ROW + row_offset,
            col_offset + 1,
            rowspan,
            colspan,
            text,
            HEADER_FONT,
            fill=HEADER_FILL,
            alignment=CENTER,
            border=True,
        )


def _write_day(ws, row, entry, index, vehicle, formulas=True):
    mode = vehicle.get("calc_mode") or store.CALC_KM
    balance_uses_actual = bool(vehicle.get("balance_uses_actual"))
    date = datetime.date.fromisoformat(str(entry["date"]))
    value = date
    cell = ws.cell(row, 1, value)
    _style_data_cell(cell, "DD.MM.YYYY")

    values = {
        2: entry.get("fuel_type") or "",
        3: entry.get("waybill_no") or "",
        4: entry.get("norm_per_100"),
        5: entry.get("norm_per_hour"),
    }
    for col, item in values.items():
        cell = ws.cell(row, col, item)
        _style_data_cell(cell, "0.00" if col in (4, 5) else None)

    if index == 0 or not formulas:
        first_odometer = entry.get("odometer_start")
        first_fuel = entry.get("fuel_start")
        cell = ws.cell(row, 6, first_odometer)
        _style_data_cell(cell, "0")
        cell = ws.cell(row, 7, first_fuel)
        _style_data_cell(cell, "0.00")
    else:
        previous = row - 1
        cell = ws.cell(row, 6, "=I%d" % previous)
        _style_data_cell(cell, "0")
        cell = ws.cell(row, 7, "=N%d" % previous)
        _style_data_cell(cell, "0.00")

    for col, key, number_format in (
        (8, "received", "0.00"),
        (10, "hours", "0.00"),
        (11, "mileage", "0"),
        (15, "activity", None),
    ):
        cell = ws.cell(row, col, entry.get(key))
        _style_data_cell(cell, number_format, LEFT if col == 15 else CENTER_NO_WRAP)

    cell = ws.cell(
        row,
        9,
        "=F%d+K%d" % (row, row) if formulas else entry.get("odometer_end"),
    )
    _style_data_cell(cell, "0")

    if mode == store.CALC_KM_HOURS:
        formula_l = "=K%d*D%d/100+E%d*J%d" % (row, row, row, row)
    elif mode == store.CALC_HOURS:
        formula_l = "=E%d*J%d" % (row, row)
    else:
        formula_l = "=K%d*D%d/100" % (row, row)
    cell = ws.cell(row, 12, formula_l if formulas else entry.get("norm_consumption"))
    _style_data_cell(cell, "0.00")

    if not formulas:
        cell = ws.cell(row, 13, entry.get("actual_consumption"))
    elif entry.get("actual_manual") and entry.get("actual_consumption") is not None:
        cell = ws.cell(row, 13, entry.get("actual_consumption"))
    else:
        cell = ws.cell(row, 13, "=L%d" % row)
    _style_data_cell(cell, "0.00")

    if not formulas:
        cell = ws.cell(row, 14, entry.get("fuel_end"))
    elif entry.get("fuel_end_manual") and entry.get("fuel_end") is not None:
        cell = ws.cell(row, 14, entry.get("fuel_end"))
    elif balance_uses_actual:
        cell = ws.cell(row, 14, "=G%d+H%d-M%d" % (row, row, row))
    else:
        cell = ws.cell(row, 14, "=G%d+H%d-L%d" % (row, row, row))
    _style_data_cell(cell, "0.00")
    ws.row_dimensions[row].height = 13


def _write_summary(ws, entries, last_data_row, vehicle, formulas=True):
    total_row = last_data_row + 1
    for col in range(1, 16):
        ws.cell(total_row, col).border = BORDER
        ws.cell(total_row, col).font = TOTAL_FONT
        ws.cell(total_row, col).alignment = CENTER_NO_WRAP
    ws.cell(total_row, 5, "ИТОГО")
    if formulas:
        ws.cell(total_row, 7, "=G%d" % DATA_START)
        ws.cell(total_row, 8, "=SUM(H%d:H%d)" % (DATA_START, last_data_row))
        ws.cell(total_row, 9, "=I%d" % last_data_row)
    else:
        ws.cell(total_row, 7, entries[0].get("fuel_start"))
        ws.cell(total_row, 8, sum((row.get("received") or 0) for row in entries))
        ws.cell(total_row, 9, entries[-1].get("odometer_end"))
    if any((row.get("hours") or 0) for row in entries):
        if formulas:
            ws.cell(total_row, 10, "=SUM(J%d:J%d)" % (DATA_START, last_data_row))
        else:
            ws.cell(total_row, 10, sum((row.get("hours") or 0) for row in entries))
    if formulas:
        ws.cell(total_row, 11, "=SUM(K%d:K%d)" % (DATA_START, last_data_row))
        ws.cell(total_row, 12, "=SUM(L%d:L%d)" % (DATA_START, last_data_row))
        ws.cell(total_row, 13, "=SUM(M%d:M%d)" % (DATA_START, last_data_row))
        ws.cell(total_row, 14, "=N%d" % last_data_row)
    else:
        ws.cell(total_row, 11, sum((row.get("mileage") or 0) for row in entries))
        ws.cell(total_row, 12, sum((row.get("norm_consumption") or 0) for row in entries))
        ws.cell(total_row, 13, sum((row.get("actual_consumption") or 0) for row in entries))
        ws.cell(total_row, 14, entries[-1].get("fuel_end"))
    for col in (7, 8, 9, 10, 11, 12, 13, 14):
        number_format = "0" if col in (7, 9, 11) else "0.00"
        ws.cell(total_row, col).number_format = number_format
    ws.row_dimensions[total_row].height = 13

    labels = []
    for entry in entries:
        label = str(entry.get("activity") or "").strip()
        if label and label not in labels:
            labels.append(label)
    for label in ACTIVITY_LABELS:
        if label not in labels:
            labels.append(label)

    activity_start = total_row + 1
    activity_totals = {}
    for entry in entries:
        label = str(entry.get("activity") or "").strip()
        if label:
            activity_totals[label] = activity_totals.get(label, 0.0) + (
                entry.get("actual_consumption") or 0
            )
    for offset, label in enumerate(labels):
        row = activity_start + offset
        ws.cell(row, 5, label)
        if formulas:
            ws.cell(row, 13, '=SUMIF($O$%d:$O$%d,E%d,$M$%d:$M$%d)'
                    % (DATA_START, last_data_row, row, DATA_START, last_data_row))
        else:
            ws.cell(row, 13, activity_totals.get(label))
        for col in (5, 13):
            cell = ws.cell(row, col)
            cell.border = BORDER
            cell.font = DATA_FONT
            cell.alignment = LEFT if col == 5 else CENTER_NO_WRAP
        ws.cell(row, 13).number_format = '0.00;-0.00;;@'
        ws.row_dimensions[row].height = 13
    return activity_start + len(labels)


def _write_signatures(ws, first_row):
    for offset, (role, name) in enumerate(SIGNATURE_LINES):
        row = first_row + offset * 2
        _merge(ws, row, 1, 1, 7, role, SIGN_FONT, alignment=LEFT)
        _merge(ws, row, 8, 1, 3, "________________", SIGN_FONT, alignment=CENTER)
        _merge(ws, row, 11, 1, 5, name, SIGN_FONT, alignment=RIGHT)
        ws.row_dimensions[row].height = 16


def _format_sheet(ws, last_row):
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A%d" % DATA_START
    for index, width in enumerate(COLUMN_WIDTHS, start=1):
        ws.column_dimensions[chr(64 + index)].width = width
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:O%d" % last_row
    ws.page_margins.left = 0.05
    ws.page_margins.right = 0.05
    ws.page_margins.top = 0.1
    ws.page_margins.bottom = 0.15
    ws.page_margins.header = 0.05
    ws.page_margins.footer = 0.05
    ws.print_title_rows = "9:11"


def _write_vehicle_sheet(ws, vehicle, year, month, entries, formulas=True):
    ws["A5"] = "Анализ учета расхода топлива"
    title = ws["A5"]
    title.value = vehicle.get("_title") or "Анализ учета расхода топлива"
    title.font = TITLE_FONT
    title.alignment = CENTER_NO_WRAP
    ws.merge_cells("A5:O5")
    ws["A6"] = "за %s года" % store.month_label(year, month)
    month_cell = ws["A6"]
    month_cell.font = TITLE_FONT
    month_cell.alignment = CENTER_NO_WRAP
    ws.merge_cells("A6:O6")
    ws.row_dimensions[5].height = 18
    ws.row_dimensions[6].height = 18

    _write_header(ws)
    for index, entry in enumerate(entries):
        _write_day(ws, DATA_START + index, entry, index, vehicle, formulas=formulas)
    last_data_row = DATA_START + len(entries) - 1
    last_activity_row = _write_summary(
        ws, entries, last_data_row, vehicle, formulas=formulas
    )
    first_signature_row = last_activity_row + 2
    _write_signatures(ws, first_signature_row)
    _format_sheet(ws, first_signature_row + 2)


def export_workbook(conn, year, month, path, vehicle_id=None, formulas=True):
    # type: (object, int, int, str, object) -> dict
    """Выгрузить текущий лист (vehicle_id) или все листы месяца в .xlsx."""
    year = int(year)
    month = int(month)
    vehicles = store.list_daily_vehicles(conn)
    if vehicle_id is not None:
        vehicle_id = int(vehicle_id)
        vehicles = [v for v in vehicles if int(v["vehicle_id"]) == vehicle_id]
        if not vehicles:
            raise ValueError("Машина не найдена.")
        store.ensure_month_rows(conn, year, month, vehicle_ids=[vehicle_id])
    else:
        if not vehicles:
            raise ValueError("В ежедневнике нет машин.")
        store.ensure_month_rows(conn, year, month)

    workbook = Workbook()
    default_sheet = workbook.active
    workbook.remove(default_sheet)
    used_names = set()
    sheet_count = 0
    for vehicle in vehicles:
        entries = [
            dict(row)
            for row in store.get_entries(conn, year, month, vehicle["vehicle_id"])
        ]
        if not entries:
            continue
        model = vehicle.get("brand_model") or ""
        if vehicle.get("is_equipment"):
            title = "Анализ учета расхода топлива %s" % model
        else:
            title = (
                "Анализ учета расхода топлива на автотранспорт %s гос.номер %s"
                % (model, vehicle.get("plate") or "")
            )
        sheet_title = _safe_sheet_name(vehicle.get("sheet_name") or vehicle.get("plate"), used_names)
        worksheet = workbook.create_sheet(sheet_title)
        vehicle_data = dict(vehicle)
        vehicle_data["_title"] = title
        _write_auth_block(worksheet, year)
        _write_vehicle_sheet(
            worksheet, vehicle_data, year, month, entries, formulas=formulas
        )
        sheet_count += 1

    if sheet_count == 0:
        raise ValueError("Нет данных для выгрузки.")
    workbook.calculation.fullCalcOnLoad = True
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    workbook.save(path)
    return {"path": path, "sheets": sheet_count}


def default_filename(year, month, vehicle=None, all_vehicles=False):
    # type: (int, int, object, bool) -> str
    month_name = store.month_label(year, month).replace(" ", "_")
    if all_vehicles:
        return _safe_filename("Ежедневник_%s.xlsx" % month_name)
    sheet = ""
    if isinstance(vehicle, dict):
        sheet = vehicle.get("sheet_name") or vehicle.get("plate") or ""
    suffix = "_" + _safe_filename(sheet) if sheet else ""
    return _safe_filename("Ежедневник%s_%s.xlsx" % (suffix, month_name))
