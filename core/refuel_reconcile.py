# -*- coding: utf-8 -*-
"""Сверка операций по топливным картам с ежедневником ГСМ."""

from __future__ import annotations

import datetime
import os
from collections import Counter, defaultdict
from pathlib import Path

from core import daily_store as store
from core import norm


def _text(value):
    if value is None:
        return ""
    if isinstance(value, datetime.datetime):
        return value.strftime("%d.%m.%Y %H:%M:%S")
    if isinstance(value, datetime.date):
        return value.strftime("%d.%m.%Y")
    return str(value).strip()


def _number(value):
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace(" ", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return 0.0


def _date(value):
    if isinstance(value, datetime.datetime):
        return value
    if isinstance(value, datetime.date):
        return datetime.datetime.combine(value, datetime.time())
    if isinstance(value, (int, float)):
        try:
            base = datetime.datetime(1899, 12, 30)
            return base + datetime.timedelta(days=float(value))
        except (OverflowError, ValueError):
            return None
    text = str(value or "").strip()
    if not text:
        return None
    for fmt in (
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
        "%d.%m.%Y",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d",
    ):
        try:
            return datetime.datetime.strptime(text[: len(fmt) + 4], fmt)
        except ValueError:
            continue
    try:
        return datetime.datetime.fromisoformat(text)
    except ValueError:
        return None


def _norm(value):
    text = _text(value).lower().replace("ё", "е")
    text = text.replace("-", "").replace("–", "").replace("—", "")
    return " ".join(text.split())


def _read_sheets(path):
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".xls":
        import xlrd

        book = xlrd.open_workbook(str(path))
        result = []
        for sheet in book.sheets():
            rows = []
            for row_index in range(sheet.nrows):
                row = []
                for column in range(sheet.ncols):
                    cell = sheet.cell(row_index, column)
                    value = cell.value
                    if cell.ctype == xlrd.XL_CELL_DATE:
                        value = xlrd.xldate_as_datetime(value, book.datemode)
                    row.append(value)
                rows.append(row)
            result.append((sheet.name, rows))
        return result
    if suffix == ".xlsb":
        from pyxlsb import open_workbook

        result = []
        with open_workbook(str(path)) as book:
            for sheet_name in book.sheets:
                with book.get_sheet(sheet_name) as sheet:
                    result.append(
                        (sheet_name, [[cell.v for cell in row] for row in sheet.rows()])
                    )
        return result
    from openpyxl import load_workbook

    workbook = load_workbook(str(path), read_only=True, data_only=True)
    try:
        return [
            (
                sheet.title,
                [list(row) for row in sheet.iter_rows(values_only=True)],
            )
            for sheet in workbook.worksheets
        ]
    finally:
        workbook.close()


def _find_header(rows):
    for index, row in enumerate(rows):
        labels = [_norm(cell) for cell in row]
        if (
            "дата" in labels
            and any("операция" in label for label in labels)
            and any("количество" in label for label in labels)
        ):
            return index
    return None


def _column(labels, predicate):
    for index, label in enumerate(labels):
        if predicate(label):
            return index
    return None


def parse_refuel_file(path):
    # type: (str) -> dict
    """Прочитать выписку по топливным картам и вернуть операции."""
    path = Path(path)
    sheets = _read_sheets(path)
    operations = []
    cards = set()
    holders = set()
    operation_types = Counter()
    sheet_names = []
    for sheet_name, rows in sheets:
        header = _find_header(rows)
        if header is None:
            continue
        labels = [_norm(cell) for cell in rows[header]]
        date_col = _column(labels, lambda value: value == "дата")
        operation_col = _column(labels, lambda value: "операция" in value)
        qty_col = _column(labels, lambda value: "количество" in value)
        service_col = _column(labels, lambda value: value == "услуга")
        cost_col = _column(
            labels, lambda value: "стоимость" in value
        )
        if date_col is None or operation_col is None or qty_col is None:
            continue
        sheet_names.append(sheet_name)
        card = ""
        holder = ""
        service_header = ""
        for row_number, row in enumerate(
            rows[header + 1 :], start=header + 2
        ):
            cells = [_text(cell) for cell in row]
            card_value = next(
                (text for text in cells if text.startswith("Карта:")), None
            )
            holder_value = next(
                (text for text in cells if text.startswith("Держатель:")),
                None,
            )
            service_value = next(
                (text for text in cells if text.startswith("Услуга:")),
                None,
            )
            if card_value is not None:
                card = card_value.split(":", 1)[1].strip()
                cards.add(card)
                holder = ""
                service_header = ""
            if holder_value is not None:
                holder = holder_value.split(":", 1)[1].strip()
                holders.add(holder)
            if service_value is not None:
                service_header = service_value.split(":", 1)[1].strip()
            if (
                card_value is not None
                or holder_value is not None
                or service_value is not None
            ):
                continue
            if date_col >= len(row):
                continue
            date = _date(row[date_col])
            if date is None:
                continue
            operation = (
                _text(row[operation_col])
                if operation_col < len(row)
                else ""
            )
            if not operation:
                continue
            quantity = _number(
                row[qty_col] if qty_col < len(row) else None
            )
            cost = _number(
                row[cost_col] if cost_col is not None and cost_col < len(row) else None
            )
            service = (
                _text(row[service_col])
                if service_col is not None and service_col < len(row)
                else ""
            )
            operations.append(
                {
                    "date": date,
                    "date_iso": date.date().isoformat(),
                    "card": card,
                    "holder": holder,
                    "operation": operation,
                    "service": service or service_header,
                    "quantity": quantity,
                    "cost": cost,
                    "sheet": sheet_name,
                    "row": row_number,
                }
            )
            operation_types[operation] += 1
    if not operations:
        raise ValueError(
            "В файле не найдены операции по топливным картам. "
            "Ожидается лист с колонками «Дата», «Операция», "
            "«Количество» и блоками «Карта» / «Держатель»."
        )
    periods = sorted(
        {(item["date"].year, item["date"].month) for item in operations}
    )
    dates = [item["date"] for item in operations]
    return {
        "path": str(path),
        "name": path.name,
        "operations": operations,
        "cards": len(cards),
        "holders": len(holders),
        "operation_count": len(operations),
        "operation_types": dict(operation_types),
        "periods": periods,
        "min_date": min(dates),
        "max_date": max(dates),
        "sheets": sheet_names,
    }


def active_vehicles(conn):
    rows = conn.execute(
        """
        SELECT mv.id, mv.plate, mv.section, mv.section_key
        FROM master_vehicles mv
        JOIN daily_vehicles dv ON dv.vehicle_id = mv.id
        LEFT JOIN master_vehicle_registry r ON r.vehicle_id = mv.id
        WHERE dv.is_equipment = 0
          AND trim(mv.section) <> ''
          AND COALESCE(r.written_off, 0) = 0
        GROUP BY mv.id
        ORDER BY mv.section, mv.plate
        """
    ).fetchall()
    result = []
    for row in rows:
        result.append(
            {
                "id": int(row["id"]),
                "plate": str(row["plate"] or ""),
                "section": str(row["section"] or ""),
                "plate_key": norm.normalize_plate(row["plate"]),
            }
        )
    return result


def _match_holder(holder, active):
    key = norm.normalize_plate(holder)
    if not key:
        return None
    for vehicle in sorted(
        active, key=lambda row: len(row["plate_key"]), reverse=True
    ):
        if vehicle["plate_key"] and key.endswith(vehicle["plate_key"]):
            return vehicle
    return None


def compare_refuel(conn, parsed, year, month):
    # type: (object, dict, int, int) -> dict
    """Сверить операции файла с ежедневником за выбранный месяц."""
    year = int(year)
    month = int(month)
    active = active_vehicles(conn)
    period_operations = [
        operation
        for operation in parsed["operations"]
        if operation["date"].year == year and operation["date"].month == month
    ]
    card_by_date = defaultdict(float)
    card_services = defaultdict(set)
    card_operations = defaultdict(int)
    card_cost = defaultdict(float)
    matched_operations = []
    matched_by_key = defaultdict(list)
    matched_holders = set()
    matched_vehicle_ids = set()
    ignored_holders = set()
    for operation in period_operations:
        vehicle = _match_holder(operation["holder"], active)
        if vehicle is None:
            if operation["holder"]:
                ignored_holders.add(operation["holder"])
            continue
        key = (vehicle["id"], operation["date_iso"])
        card_by_date[key] += float(operation["quantity"])
        card_services[key].add(str(operation["service"] or ""))
        card_operations[key] += 1
        card_cost[key] += float(operation["cost"])
        matched_operations.append(operation)
        matched_by_key[key].append(operation)
        matched_vehicle_ids.add(vehicle["id"])
        if operation["holder"]:
            matched_holders.add(operation["holder"])

    daily_by_date = defaultdict(float)
    daily_types = defaultdict(set)
    daily_rows = defaultdict(list)
    for row in conn.execute(
        """
        SELECT e.vehicle_id, e.date, e.received, e.fuel_type,
               e.waybill_no, e.odometer_start, e.odometer_end,
               e.mileage, e.actual_consumption, dv.sheet_name
        FROM daily_entries e
        JOIN daily_months m ON m.id = e.month_id
        LEFT JOIN daily_vehicles dv ON dv.vehicle_id = e.vehicle_id
        WHERE m.year = ? AND m.month = ?
        """,
        (year, month),
    ).fetchall():
        value = float(row["received"] or 0)
        key = (int(row["vehicle_id"]), str(row["date"]))
        daily_by_date[key] += value
        daily_rows[key].append(dict(row))
        if row["fuel_type"]:
            daily_types[key].add(str(row["fuel_type"]))

    summary = []
    details = []
    tolerance = 0.005
    for vehicle in active:
        vehicle_id = vehicle["id"]
        card_dates = {
            date
            for (vid, date) in card_by_date
            if vid == vehicle_id
        }
        daily_dates = {
            date
            for (vid, date) in daily_by_date
            if vid == vehicle_id and abs(daily_by_date[(vid, date)]) > tolerance
        }
        card_total = sum(
            card_by_date[(vehicle_id, date)] for date in card_dates
        )
        daily_total = sum(
            daily_by_date[(vehicle_id, date)] for date in daily_dates
        )
        all_dates = sorted(card_dates | daily_dates)
        mismatch_dates = []
        for date in all_dates:
            card_qty = card_by_date.get((vehicle_id, date), 0.0)
            daily_qty = daily_by_date.get((vehicle_id, date), 0.0)
            difference = daily_qty - card_qty
            if abs(difference) > tolerance:
                mismatch_dates.append(date)
            if abs(card_qty) <= tolerance and abs(daily_qty) <= tolerance:
                continue
            services = sorted(
                item
                for item in card_services.get((vehicle_id, date), set())
                if item
            )
            details.append(
                {
                    "date": date,
                    "section": vehicle["section"],
                    "plate": vehicle["plate"],
                    "vehicle_id": vehicle_id,
                    "card_quantity": card_qty,
                    "daily_quantity": daily_qty,
                    "difference": difference,
                    "difference_abs": abs(difference),
                    "services": services,
                    "daily_types": sorted(
                        daily_types.get((vehicle_id, date), set())
                    ),
                    "card_operations": card_operations.get(
                        (vehicle_id, date), 0
                    ),
                    "card_cost": card_cost.get((vehicle_id, date), 0.0),
                    "card_operations_list": matched_by_key.get(
                        (vehicle_id, date), []
                    ),
                    "daily_rows": daily_rows.get(
                        (vehicle_id, date), []
                    ),
                }
            )
        difference = daily_total - card_total
        if abs(difference) > tolerance:
            status = "расхождение"
        elif mismatch_dates:
            status = "даты расходятся"
        elif abs(card_total) <= tolerance and abs(daily_total) <= tolerance:
            status = "нет заправок"
        else:
            status = "совпадает"
        summary.append(
            {
                "section": vehicle["section"],
                "plate": vehicle["plate"],
                "vehicle_id": vehicle_id,
                "card_quantity": card_total,
                "daily_quantity": daily_total,
                "difference": difference,
                "difference_abs": abs(difference),
                "mismatch_days": len(mismatch_dates),
                "card_days": len(card_dates),
                "daily_days": len(daily_dates),
                "status": status,
                "mismatch_dates": mismatch_dates,
            }
        )
    details.sort(
        key=lambda row: (
            row["date"],
            row["section"],
            row["plate"],
        )
    )
    total_card = sum(row["card_quantity"] for row in summary)
    total_daily = sum(row["daily_quantity"] for row in summary)
    total_difference = total_daily - total_card
    totals = {
        "card_quantity": total_card,
        "daily_quantity": total_daily,
        "difference": total_difference,
        "difference_abs": abs(total_difference),
        "status": (
            "совпадает"
            if abs(total_difference) <= tolerance
            else "расхождение"
        ),
    }
    return {
        "year": year,
        "month": month,
        "period_label": store.month_label(year, month),
        "active_count": len(active),
        "summary": summary,
        "details": details,
        "totals": totals,
        "file": {
            "name": parsed["name"],
            "cards": parsed["cards"],
            "holders": parsed["holders"],
            "operation_count": parsed["operation_count"],
            "period_operation_count": len(period_operations),
            "matched_operation_count": len(matched_operations),
            "matched_vehicle_count": len(matched_vehicle_ids),
            "matched_holder_count": len(matched_holders),
            "ignored_holder_count": len(ignored_holders),
            "operation_types": parsed["operation_types"],
        },
    }


def export_reconcile_xlsx(result, path):
    # type: (dict, str) -> str
    """Сохранить итоги и построчную сверку в Excel."""
    from openpyxl import Workbook
    from openpyxl.styles import Font

    workbook = Workbook()
    summary_sheet = workbook.active
    summary_sheet.title = "Итоги"
    summary_sheet.append(
        ["Сверка с заправкой за %s" % result["period_label"]]
    )
    info = result["file"]
    summary_sheet.append(
        [
            "Файл: %s; карт: %s; держателей: %s; операций: %s; "
            "по активным: %s"
            % (
                info["name"],
                info["cards"],
                info["holders"],
                info["operation_count"],
                info["matched_operation_count"],
            )
        ]
    )
    summary_sheet.append(
        [
            "Расхождение = ежедневник − карты; положительное значение — "
            "в ежедневнике больше. Возвраты уже учтены с минусом."
        ]
    )
    summary_sheet.append([])
    headers = [
        "Участок",
        "Машина",
        "По картам, л",
        "В ежедневнике, л",
        "Расхождение, л",
        "Дней с расхождением",
        "Статус",
    ]
    summary_sheet.append(headers)
    for cell in summary_sheet[summary_sheet.max_row]:
        cell.font = Font(bold=True)
    for row in result["summary"]:
        summary_sheet.append(
            [
                row["section"],
                row["plate"],
                round(row["card_quantity"], 2),
                round(row["daily_quantity"], 2),
                round(row["difference"], 2),
                row["mismatch_days"],
                row["status"],
            ]
        )
    total = result["totals"]
    summary_sheet.append(
        [
            "ИТОГО",
            "",
            round(total["card_quantity"], 2),
            round(total["daily_quantity"], 2),
            round(total["difference"], 2),
            "",
            total["status"],
        ]
    )
    for cell in summary_sheet[summary_sheet.max_row]:
        cell.font = Font(bold=True)
    for column, width in enumerate(
        (18, 20, 14, 18, 16, 20, 22), start=1
    ):
        summary_sheet.column_dimensions[
            summary_sheet.cell(1, column).column_letter
        ].width = width

    detail_sheet = workbook.create_sheet("По дням")
    detail_sheet.append(
        [
            "Дата",
            "Участок",
            "Машина",
            "По картам, л",
            "В ежедневнике, л",
            "Расхождение, л",
            "Тип топлива (карта)",
            "Тип топлива (ежедневник)",
        ]
    )
    for cell in detail_sheet[1]:
        cell.font = Font(bold=True)
    for row in result["details"]:
        detail_sheet.append(
            [
                row["date"],
                row["section"],
                row["plate"],
                round(row["card_quantity"], 2),
                round(row["daily_quantity"], 2),
                round(row["difference"], 2),
                ", ".join(row["services"]),
                ", ".join(row["daily_types"]),
            ]
        )
    for column, width in enumerate(
        (14, 18, 20, 14, 18, 16, 24, 24), start=1
    ):
        detail_sheet.column_dimensions[
            detail_sheet.cell(1, column).column_letter
        ].width = width
    workbook.save(str(path))
    return str(path)


def _autoload_fuel_cards(conn, path):
    parsed = parse_refuel_file(path)
    from core import db as core_db

    core_db.set_state(conn, "refuel_card_file", path)
    return {"fuel_card_report": parsed["operation_count"]}


def register_importers():
    from core import autoload

    autoload.register_importer(
        "fuel_card_report", _autoload_fuel_cards
    )


register_importers()


__all__ = [
    "active_vehicles",
    "compare_refuel",
    "export_reconcile_xlsx",
    "parse_refuel_file",
]
