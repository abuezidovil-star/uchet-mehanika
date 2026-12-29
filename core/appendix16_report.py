# -*- coding: utf-8 -*-
"""Формирование месячного Приложения № 16 по ежедневнику ГСМ.

Состав машин и реквизиты берутся из шаблона ``templates/appendix16_base.xlsx``
(чистая форма с перенесёнными из исходных месячных файлов строками машин).
Коды дней:

* выходной/праздник без записи — ``ВЫХ``;
* есть данные в рабочий день — ``1``;
* есть данные в выходной/праздник — ``2``;
* рабочий день без записи — пусто;
* списанные машины — ``С``.
"""

from __future__ import annotations

import calendar
import datetime
import os
import tempfile

from openpyxl import load_workbook

from core import appendix16
from core import norm
from core import production_calendar
from core import daily_store as store

APP_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE_TEMPLATE = os.path.join(APP_ROOT, "templates", "appendix16_base.xlsx")
WRITTEN_OFF_PLATES = ()


def _written_off_keys():
    return {norm.normalize_plate(value) for value in WRITTEN_OFF_PLATES}


def _registry_reference(conn):
    try:
        rows = conn.execute(
            """
            SELECT r.vehicle_type, r.base_name, r.owner_name, r.written_off,
                   m.plate, m.brand_model, m.year
            FROM master_vehicle_registry r
            JOIN master_vehicles m ON m.id = r.vehicle_id
            WHERE r.in_appendix16 = 1
            ORDER BY r.source_row, m.plate
            """
        ).fetchall()
    except Exception:
        return []
    return rows


def generate_appendix16(conn, year, month, path, through_date=None):
    # type: (object, int, int, str, object) -> dict
    """Сформировать Приложение № 16.

    Без ``through_date`` заполняется весь месяц (закрытие месяца).
    С ``through_date`` заполняются только даты по эту дату включительно;
    будущие дни (в том числе будущие выходные) остаются пустыми.
    """
    if not os.path.isfile(BASE_TEMPLATE):
        raise FileNotFoundError("Не найден шаблон Приложения № 16: %s" % BASE_TEMPLATE)
    year = int(year)
    month = int(month)
    days_in_month = calendar.monthrange(year, month)[1]
    store.ensure_month_rows(conn, year, month)

    workbook = load_workbook(BASE_TEMPLATE)
    worksheet = workbook.active
    workbook.calculation.fullCalcOnLoad = True

    registry_rows = _registry_reference(conn)
    if len(registry_rows) > 15:
        raise ValueError(
            "В шаблоне Приложения № 16 предусмотрено 15 строк машин, "
            "а в реестре — %d." % len(registry_rows)
        )
    if registry_rows:
        for index in range(15):
            row = 20 + index
            if index < len(registry_rows):
                item = registry_rows[index]
                worksheet.cell(row, 1).value = index + 1
                worksheet.cell(row, 2).value = item["brand_model"] or ""
                worksheet.cell(row, 3).value = item["vehicle_type"] or ""
                worksheet.cell(row, 4).value = item["plate"] or ""
                worksheet.cell(row, 5).value = item["year"]
                worksheet.cell(row, 6).value = item["base_name"] or ""
                worksheet.cell(row, 7).value = item["owner_name"] or ""
            else:
                for col in range(2, 8):
                    worksheet.cell(row, col).value = None

    last_day = datetime.date(year, month, days_in_month)
    if through_date is not None:
        if isinstance(through_date, datetime.datetime):
            through_date = through_date.date()
        if not isinstance(through_date, datetime.date):
            raise ValueError("Некорректная дата отчёта.")
        if through_date.year != year or through_date.month != month:
            raise ValueError("Дата отчёта должна относиться к выбранному месяцу.")
    title_date = through_date or last_day
    worksheet["A14"] = (
        "Ежедневный отчет о техническом состоянии легковых, грузовых и "
        "специальных транспортных средств филиала %s г."
        % title_date.strftime("%d.%m %Y")
    )

    for day in range(1, 32):
        col = 7 + day
        if day <= days_in_month:
            current = datetime.date(year, month, day)
            worksheet.cell(18, col).value = (
                "раб.дата"
                if production_calendar.is_workday(current)
                else "нераб дата"
            )
            worksheet.cell(19, col).value = day
        else:
            worksheet.cell(18, col).value = None
            worksheet.cell(19, col).value = None
        for row in range(20, 35):
            worksheet.cell(row, col).value = None

    # Ежедневные записи по госномеру.
    data_by_plate = {}
    for vehicle in store.list_daily_vehicles(conn):
        if vehicle.get("is_equipment"):
            continue
        key = norm.normalize_plate(vehicle.get("plate"))
        if not key:
            continue
        records = {}
        for entry in store.get_entries(conn, year, month, vehicle["vehicle_id"]):
            records[str(entry["date"])] = bool(entry["has_data"])
        data_by_plate[key] = records

    if registry_rows:
        written_off = {
            norm.normalize_plate(item["plate"])
            for item in registry_rows
            if item["written_off"]
        }
    else:
        written_off = _written_off_keys()
    matched = set()
    for row in range(20, 35):
        plate = worksheet.cell(row, 4).value
        key = norm.normalize_plate(plate)
        if not key:
            continue
        matched.add(key)
        records = data_by_plate.get(key, {})
        for day in range(1, 32):
            col = 7 + day
            if day > days_in_month:
                continue
            current = datetime.date(year, month, day)
            has_record = bool(records.get(current.isoformat()))
            if through_date is not None and current > through_date:
                # Текущий месяц заполняется только по сегодняшний день.
                code = None
            elif key in written_off:
                code = "С"
            else:
                code = appendix16.code_for_day(has_record, current)
            worksheet.cell(row, col).value = code

    unmatched = sorted(set(data_by_plate) - matched)
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    workbook.save(path)
    workbook.close()
    return {
        "path": path,
        "vehicles": len(matched),
        "unmatched_plates": unmatched,
        "report_date": title_date.isoformat(),
    }


def preview_data(conn, year, month, through_date=None):
    """Данные Приложения № 16 для предпросмотра в окне (до выгрузки)."""
    with tempfile.TemporaryDirectory(prefix="uchet_app16_preview_") as tmp:
        path = os.path.join(tmp, "preview.xlsx")
        info = generate_appendix16(
            conn, year, month, path, through_date=through_date
        )
        workbook = load_workbook(path, data_only=True)
        worksheet = workbook.active
        machines = []
        for row in range(20, 35):
            plate = worksheet.cell(row, 4).value
            if not plate:
                continue
            machines.append(
                {
                    "number": worksheet.cell(row, 1).value or "",
                    "brand": worksheet.cell(row, 2).value or "",
                    "type": worksheet.cell(row, 3).value or "",
                    "plate": plate or "",
                    "year": worksheet.cell(row, 5).value or "",
                    "base": worksheet.cell(row, 6).value or "",
                    "owner": worksheet.cell(row, 7).value or "",
                    "days": [
                        worksheet.cell(row, 7 + day).value or ""
                        for day in range(1, 32)
                    ],
                }
            )
        title = str(worksheet["A14"].value or "")
        workbook.close()
    return {
        "title": title,
        "report_date": info["report_date"],
        "machines": machines,
        "vehicles": info["vehicles"],
        "unmatched_plates": info["unmatched_plates"],
    }


__all__ = ["BASE_TEMPLATE", "generate_appendix16", "preview_data"]
