# -*- coding: utf-8 -*-
from __future__ import annotations

from gsm_journal.dates import parse_date_value
from gsm_journal.errors import ImportRejected
from gsm_journal.excelutil import as_number, as_text, as_time, load_book, read_cell
from gsm_journal.format import format_short_date, format_waybill


def header_looks_right(ws, row_number):
    waybill = as_text(read_cell(ws, row_number, 5)).lower().replace("ё", "е")
    odo_out = as_text(read_cell(ws, row_number, 11)).lower()
    odo_in = as_text(read_cell(ws, row_number, 20)).lower()
    mileage = as_text(read_cell(ws, row_number, 23)).lower().replace("ё", "е")
    return "путев" in waybill and "спидометр" in odo_out and "спидометр" in odo_in and "пробег" in mileage


def parse_departure_journal(data):
    workbook = load_book(
        data,
        "Журнал выхода не открывается как книга Excel .xlsx. База начальных данных не записана.",
    )
    try:
        sheet = None
        header_row = 0
        for ws in workbook.worksheets:
            last = min(ws.max_row or 0, 15)
            for row in range(1, last + 1):
                if header_looks_right(ws, row):
                    sheet = ws
                    header_row = row
                    break
            if sheet is not None:
                break
        if sheet is None:
            raise ImportRejected(
                "В журнале выхода нет строки заголовков с номером путевого листа, показаниями спидометра и пробегом за день."
            )
        rows = []
        last_row = min(sheet.max_row or 0, 20000)
        for row_number in range(header_row + 1, last_row + 1):
            cells = [read_cell(sheet, row_number, col) for col in range(1, 24)]
            place = as_text(cells[0])
            driver_name = as_text(cells[3])
            waybill_raw = as_text(cells[4])
            if not place and not waybill_raw and not driver_name:
                continue
            if not waybill_raw:
                raise ImportRejected("Журнал выхода, строка %s: пустой номер путевого листа." % row_number)
            depart_cell = cells[1]
            depart = parse_date_value(depart_cell["value"], depart_cell["text"])
            if not depart:
                raise ImportRejected(
                    "Журнал выхода, строка %s: дата выезда «%s» не разобрана."
                    % (row_number, depart_cell["text"] or "без текста")
                )
            return_cell = cells[15]
            returned = parse_date_value(return_cell["value"], return_cell["text"])
            if not returned:
                raise ImportRejected(
                    "Журнал выхода, строка %s: дата возврата «%s» не разобрана."
                    % (row_number, return_cell["text"] or "без текста")
                )
            depart_text = (depart_cell.get("text") or "").strip()
            if isinstance(depart_cell.get("value"), str) and depart_text:
                depart_label = depart_text
            else:
                depart_label = depart["label"]
            rows.append({
                "place": place or "не указано",
                "depart": depart,
                "departLabel": depart_label,
                "subdivision": as_text(cells[2]),
                "driverName": driver_name,
                "waybillNumber": format_waybill(waybill_raw)["display"],
                "vehicleMake": as_text(cells[5]),
                "inventoryNumber": as_text(cells[6]),
                "plate": as_text(cells[7]),
                "techOut": as_text(cells[8]),
                "sealOut": as_text(cells[9]),
                "odoStart": as_number(cells[10]),
                "departTime": as_time(cells[11]),
                "purpose": as_text(cells[12]),
                "disposition": as_text(cells[13]),
                "returnDue": as_time(cells[14]),
                "returnDate": returned["iso"],
                "returnLabel": format_short_date(returned["iso"]),
                "returnTime": as_time(cells[16]),
                "techIn": as_text(cells[17]),
                "sealIn": as_text(cells[18]),
                "odoEnd": as_number(cells[19]),
                "gibdd": as_text(cells[20]),
                "dutySign": as_text(cells[21]),
                "mileageKm": as_number(cells[22]),
            })
        if not rows:
            raise ImportRejected("Журнал выхода пустой: нет строк с номером путевого листа.")
        return rows
    finally:
        workbook.close()
