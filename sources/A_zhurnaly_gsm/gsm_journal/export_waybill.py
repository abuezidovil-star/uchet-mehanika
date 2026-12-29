# -*- coding: utf-8 -*-
from __future__ import annotations

import datetime as dt
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from gsm_journal.format import period_label

HEADERS = [
    "участок",
    "номер путевого листа",
    "Дата выдачи путевых листов",
    "Ф.И.О. водителя",
    "Табельный номер",
    "Государственный рег.знак(ивент. Номер ТС)",
    "Водителя получении путевого листа",
    "диспечера дата приемки пут. Листа и док .от води",
]
WIDTHS = [14, 16, 18, 24, 16, 32, 24, 32]


def _styles():
    thin = Side(style="thin", color="1D241C")
    return {
        "border": Border(top=thin, left=thin, bottom=thin, right=thin),
        "header_font": Font(name="Calibri", size=11, bold=True),
        "fill": PatternFill("solid", fgColor="F3E6C8"),
        "align": Alignment(horizontal="center", vertical="center", wrap_text=True),
    }


def build_waybill_workbook(period, rows):
    styles = _styles()
    workbook = Workbook()
    workbook.properties.creator = "Журналы ГСМ"
    sheet = workbook.active
    sheet.title = period_label(period)[:31]
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.print_options.horizontalCentered = True
    sheet.freeze_panes = "A2"
    sheet.oddHeader.center.text = "Журнал учета движения путевых листов за %s" % period_label(period)
    sheet.oddFooter.center.text = "Стр. &P из &N"
    for index, width in enumerate(WIDTHS):
        sheet.column_dimensions[chr(65 + index)].width = width
    header = sheet.row_dimensions[1]
    header.height = 48
    for index, title in enumerate(HEADERS, start=1):
        cell = sheet.cell(1, index, title)
        cell.font = styles["header_font"]
        cell.alignment = styles["align"]
        cell.border = styles["border"]
        cell.fill = styles["fill"]
    excel_row = 2
    previous_place = ""
    for row in rows:
        if previous_place and previous_place != row["place"]:
            excel_row += 1
        previous_place = row["place"]
        sheet.row_dimensions[excel_row].height = 20
        label = row["issueLabel"]
        if "\u2013" in label or "-" in label:
            issue = label
        else:
            year, month, day = [int(part) for part in row["issueDate"].split("-")]
            issue = dt.datetime(year, month, day)
        values = [
            row["place"],
            row["waybillNumber"],
            issue,
            row["driverName"],
            row["personnelNumber"],
            row["vehicleReg"],
            row["driverReceipt"],
            row["dispatcherAccept"],
        ]
        for index, value in enumerate(values, start=1):
            cell = sheet.cell(excel_row, index, value)
            cell.font = Font(name="Calibri", size=11, bold=(index == 6))
            cell.alignment = styles["align"]
            cell.border = styles["border"]
            if index == 2:
                cell.number_format = "@"
            if index == 3 and isinstance(value, dt.datetime):
                cell.number_format = "DD.MM.YYYY"
        excel_row += 1
    buffer = BytesIO()
    workbook.save(buffer)
    workbook.close()
    return buffer.getvalue()
