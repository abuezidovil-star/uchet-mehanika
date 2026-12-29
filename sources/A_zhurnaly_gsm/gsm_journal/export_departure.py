# -*- coding: utf-8 -*-
from __future__ import annotations

import datetime as dt
import re
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from gsm_journal.format import period_label

HEADERS = [
    "участок",
    "Дата",
    "Подразделение",
    "Ф.И.О. водителя",
    "номер путевого листа",
    "марка машин",
    "Инвентарный№",
    "номер авто",
    "техническое состояние ТС",
    "Исправность и опломбирование спидометра",
    "Показания спидометра",
    "время час/мин.",
    "цель и маршрут",
    "в чье рапоряжение",
    "срок возвращения",
    "Дата",
    "время час/мин.",
    "техническое состояние ТС",
    "Исправность и опломбирование спидометра",
    "Показания спидометра",
    "замечания ГИБДД",
    "подпис дежурного",
    "Общий пробег за день",
]
WIDTHS = [14, 13, 12, 18, 11, 12, 12, 14, 12, 12, 11, 10, 16, 12, 11, 12, 10, 12, 12, 11, 11, 12, 10]


def excel_date(iso):
    year, month, day = [int(part) for part in iso.split("-")]
    return dt.datetime(year, month, day)


def excel_time(value):
    match = re.match(r"^(\d{1,2}):(\d{2})$", str(value or "").strip())
    if not match:
        return value or ""
    return dt.datetime(1899, 12, 30, int(match.group(1)), int(match.group(2)), 0)


def is_range(label):
    text = str(label or "")
    return "\u2013" in text or "-" in text


def build_departure_workbook(period, rows):
    thin = Side(style="thin", color="1D241C")
    border = Border(top=thin, left=thin, bottom=thin, right=thin)
    header_font = Font(name="Calibri", size=11, bold=True)
    body_font = Font(name="Calibri", size=11)
    fill = PatternFill("solid", fgColor="F3E6C8")
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    workbook = Workbook()
    workbook.properties.creator = "Журналы ГСМ"
    sheet = workbook.active
    sheet.title = period_label(period)[:31]
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_setup.scale = 51
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.print_options.horizontalCentered = True
    sheet.freeze_panes = "A2"
    sheet.oddHeader.center.text = "Журнал регистрации выхода (возврата) за %s" % period_label(period)
    sheet.oddFooter.center.text = "Стр. &P из &N"
    for index, width in enumerate(WIDTHS, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    sheet.row_dimensions[1].height = 90
    for index, title in enumerate(HEADERS, start=1):
        cell = sheet.cell(1, index, title)
        cell.font = header_font
        cell.alignment = align
        cell.border = border
        cell.fill = fill
    excel_row = 2
    previous_place = ""
    for row in rows:
        if previous_place and previous_place != row["place"]:
            excel_row += 1
        previous_place = row["place"]
        sheet.row_dimensions[excel_row].height = 18
        values = [
            row["place"],
            row["departLabel"] if is_range(row["departLabel"]) else excel_date(row["departDate"]),
            row["subdivision"],
            row["driverName"],
            row["waybillNumber"],
            row["vehicleMake"],
            row["inventoryNumber"],
            row["plate"],
            row["techOut"],
            row["sealOut"],
            row["odoStart"] if row["odoStart"] is not None else "",
            excel_time(row["departTime"]),
            row["purpose"],
            row["disposition"],
            excel_time(row["returnDue"]),
            excel_date(row["returnDate"]),
            excel_time(row["returnTime"]),
            row["techIn"],
            row["sealIn"],
            row["odoEnd"] if row["odoEnd"] is not None else "",
            row["gibdd"],
            row["dutySign"],
            row["mileageKm"] if row["mileageKm"] is not None else "",
        ]
        for index, value in enumerate(values, start=1):
            cell = sheet.cell(excel_row, index, value)
            cell.font = body_font
            cell.alignment = align
            cell.border = border
            if index in (5, 7):
                cell.number_format = "@"
            if index in (2, 16) and isinstance(value, dt.datetime) and value.year > 1900:
                cell.number_format = "DD.MM.YYYY"
            if index in (12, 15, 17) and isinstance(value, dt.datetime):
                cell.number_format = "h:mm"
        excel_row += 1
    buffer = BytesIO()
    workbook.save(buffer)
    workbook.close()
    return buffer.getvalue()
