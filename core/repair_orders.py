# -*- coding: utf-8 -*-
"""Загрузка выполненных нарядов на ремонт из Excel/CSV в историю работ."""

import csv
import datetime
import os
import re

from openpyxl import Workbook, load_workbook

from core import control, norm


_HEADER_ALIASES = {
    "date": ("дата", "датаремонта", "датавыполнения", "датанаряда",
             "date"),
    "plate": ("госномер", "автомобиль", "номертс", "машина", "plate",
              "госномертс"),
    "order_no": ("наряд", "наряд№", "номернаряда", "нарядзаказ",
                 "заказнаряд", "№наряда", "orderno"),
    "odometer": ("одометр", "пробег", "odometer", "одометркм"),
    "service_type": ("вид", "видто", "видремонта", "видработы",
                     "типравот", "типработ", "наименованиеработ",
                     "услуга"),
    "work": ("работы", "выполненныеработы", "содержаниеработ",
             "описаниеработ", "описание", "work"),
    "parts": ("запчасти", "материалы", "использованныезапчасти",
              "запчастииматериалы", "parts"),
    "cost": ("стоимость", "сумма", "итого", "стоимостьруб", "cost"),
    "status": ("статус", "состояние", "status"),
    "notes": ("примечание", "комментарий", "notes"),
}

_STATUS_ALIASES = {
    "выполнено": "выполнено",
    "выполнен": "выполнено",
    "закрыт": "выполнено",
    "закрыто": "выполнено",
    "готово": "выполнено",
    "в работе": "в работе",
    "вработе": "в работе",
    "заявка": "заявка",
    "открыт": "заявка",
    "открыто": "заявка",
}


def _date(value):
    if isinstance(value, datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, datetime.date):
        return value.isoformat()
    text = str(value or "").strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d.%m.%y"):
        try:
            return datetime.datetime.strptime(text[:10], fmt).date().isoformat()
        except ValueError:
            continue
    return ""


def _clean(value):
    return str(value or "").strip()


def _number(value):
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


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


def _vehicle_index(conn):
    index = {}
    for row in conn.execute(
        "SELECT id, plate, plate_key FROM master_vehicles"
    ):
        index[str(row["plate_key"] or "")] = int(row["id"])
        index[norm.normalize_plate(row["plate"] or "")] = int(row["id"])
    return index


def import_repairs(conn, path, attach_source=False):
    rows = _rows_from_file(path)
    if not rows:
        raise ValueError("Файл пуст.")
    header_index = None
    mapping = {}
    for index, row in enumerate(rows[:15]):
        mapping = _header_map(row)
        if "date" in mapping and "plate" in mapping:
            header_index = index
            break
    if header_index is None:
        raise ValueError(
            "Не найдены колонки «Дата» и «Госномер». Скачайте шаблон наряда "
            "и заполните его."
        )
    vehicles = _vehicle_index(conn)
    source_name = os.path.basename(path)
    source_content = None
    if attach_source:
        with open(path, "rb") as file:
            source_content = file.read()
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

        plate = _clean(value("plate"))
        vehicle_id = (
            vehicles.get(norm.normalize_plate(plate)) if plate else None
        )
        if vehicle_id is None:
            skipped += 1
            errors.append(
                "Строка %d: автомобиль «%s» не найден."
                % (row_number, plate)
            )
            continue
        record_date = _date(value("date"))
        if not record_date:
            skipped += 1
            errors.append("Строка %d: не распознана дата." % row_number)
            continue
        order_no = _clean(value("order_no"))
        work = _clean(value("work"))
        service_type = _clean(value("service_type")) or "Ремонт"
        status_text = _clean(value("status")).lower()
        status = _STATUS_ALIASES.get(status_text, "выполнено")

        if order_no:
            duplicate = conn.execute(
                "SELECT id FROM maintenance_records "
                "WHERE vehicle_id = ? AND record_date = ? AND order_no = ? "
                "LIMIT 1",
                (vehicle_id, record_date, order_no),
            ).fetchone()
        else:
            duplicate = conn.execute(
                "SELECT id FROM maintenance_records "
                "WHERE vehicle_id = ? AND record_date = ? "
                "AND service_type = ? AND work = ? LIMIT 1",
                (vehicle_id, record_date, service_type, work),
            ).fetchone()
        if duplicate is not None:
            skipped += 1
            continue
        odometer = _number(value("odometer"))
        cost = _number(value("cost"))
        data = {
            "vehicle_id": vehicle_id,
            "record_date": record_date,
            "odometer": int(odometer) if odometer is not None else None,
            "order_no": order_no,
            "service_type": service_type,
            "status": status,
            "work": work,
            "parts": _clean(value("parts")),
            "cost": cost,
            "notes": _clean(value("notes")),
        }
        try:
            record_id = control.save_record(conn, data)
        except ValueError as exc:
            skipped += 1
            errors.append("Строка %d: %s" % (row_number, exc))
            continue
        if attach_source and record_id and source_content is not None:
            try:
                control.add_attachment(
                    conn,
                    record_id,
                    source_name,
                    source_content,
                    "Исходный файл наряда",
                )
            except ValueError as exc:
                errors.append(
                    "Строка %d: файл не прикреплён: %s"
                    % (row_number, exc)
                )
        imported += 1
    return {
        "imported": imported,
        "skipped": skipped,
        "errors": errors,
    }


def save_template(conn, path):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Наряды"
    sheet.append(
        [
            "Дата",
            "Госномер",
            "Наряд №",
            "Вид работы",
            "Работы",
            "Запчасти",
            "Стоимость",
            "Статус",
            "Примечание",
        ]
    )
    for row in conn.execute(
        "SELECT plate FROM master_vehicles ORDER BY plate LIMIT 3"
    ):
        sheet.append(
            ["", row["plate"], "", "Ремонт", "", "", "", "выполнено", ""]
        )
    for column, width in zip(
        "ABCDEFGHI", (14, 20, 14, 18, 40, 28, 14, 14, 28)
    ):
        sheet.column_dimensions[column].width = width
    workbook.save(path)
    return path


# ---------------------------------------------------------------------------
# Заказ-наряды СТО: книга с отдельным листом на каждый автомобиль
# ---------------------------------------------------------------------------


def looks_like_work_order_book(path):
    if not str(path or "").lower().endswith((".xlsx", ".xlsm")):
        return False
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception:  # noqa: BLE001
        return False
    try:
        for name in workbook.sheetnames:
            sheet = workbook[name]
            for row in sheet.iter_rows(
                min_row=1, max_row=12, values_only=True
            ):
                if any("ЗАКАЗ-НАРЯД" in str(value or "").upper() for value in row):
                    return True
    finally:
        workbook.close()
    return False


def _sheet_rows(sheet):
    return [list(row) for row in sheet.iter_rows(values_only=True)]


def _find_cell_text(rows, label):
    label_low = label.lower()
    for row in rows:
        for value in row:
            text = str(value or "")
            if label_low in text.lower():
                return text
    return ""


def _after_colon(text):
    if ":" in text:
        return text.split(":", 1)[1].strip()
    return ""


def _date_from_text(text):
    match = re.search(r"(\d{2}\.\d{2}\.\d{4})", text or "")
    if not match:
        return ""
    try:
        return datetime.datetime.strptime(
            match.group(1), "%d.%m.%Y"
        ).date().isoformat()
    except ValueError:
        return ""


def _parse_work_order_sheet(rows):
    title = ""
    for row in rows:
        for value in row:
            if "ЗАКАЗ-НАРЯД" in str(value or "").upper():
                title = str(value)
                break
        if title:
            break
    if not title:
        return None
    order_match = re.search(
        r"№\s*([^\s]+)\s+от\s+(\d{2}\.\d{2}\.\d{4})", title
    )
    order_no = order_match.group(1) if order_match else ""
    order_date = _date_from_text(order_match.group(2)) if order_match else ""
    start_date = _date_from_text(
        _find_cell_text(rows, "Дата начала работ")
    ) or order_date
    end_date = _date_from_text(
        _find_cell_text(rows, "Дата окончания работ")
    )
    brand = _after_colon(_find_cell_text(rows, "Марка/модель"))
    plate = _after_colon(_find_cell_text(rows, "Гос.номер"))
    vin = _after_colon(_find_cell_text(rows, "VIN"))
    year_text = _after_colon(_find_cell_text(rows, "Год выпуска"))
    mileage_text = _after_colon(_find_cell_text(rows, "Пробег"))
    year_match = re.search(r"(\d{4})", year_text)
    year = int(year_match.group(1)) if year_match else None
    mileage_match = re.search(r"(\d+)", mileage_text.replace(" ", ""))
    mileage = int(mileage_match.group(1)) if mileage_match else None

    work_header = None
    parts_header = None
    for index, row in enumerate(rows):
        texts = [str(value or "").lower() for value in row]
        if (
            work_header is None
            and any("цена" in text for text in texts)
            and any("кол" in text for text in texts)
            and any("стоимость" in text for text in texts)
        ):
            work_header = index
        if (
            work_header is not None
            and index > work_header
            and any("наименование" in text for text in texts)
            and any("сумма" in text for text in texts)
        ):
            parts_header = index
            break

    works = []
    if work_header is not None:
        for row in rows[work_header + 1:]:
            text = " ".join(str(value or "") for value in row).lower()
            if (
                "стоимость ремонтных работ" in text
                or "запасные части" in text
                or "мастер сто" in text
                or "заказчик" in text
            ):
                break
            if len(row) < 7:
                continue
            name = str(row[1] or "").strip()
            if not name:
                continue
            price = _number(row[2]) or 0
            qty = _number(row[5]) or 0
            if not price and not qty:
                continue
            works.append(
                {"name": name, "price": price, "qty": qty,
                 "sum": price * qty}
            )

    parts = []
    if parts_header is not None:
        for row in rows[parts_header + 1:]:
            text = " ".join(str(value or "") for value in row).lower()
            if (
                "итого по запчастям" in text
                or "стоимость ремонтных работ" in text
                or "мастер сто" in text
                or "заказчик" in text
            ):
                break
            if len(row) < 6:
                continue
            name = str(row[1] or "").strip()
            if not name:
                continue
            unit = str(row[2] or "").strip()
            price = _number(row[3]) or 0
            qty = _number(row[4]) or 0
            parts.append(
                {"name": name, "unit": unit, "price": price, "qty": qty,
                 "sum": price * qty}
            )
    if not works and not parts:
        return None
    works_sum = sum(item["sum"] for item in works)
    parts_sum = sum(item["sum"] for item in parts)
    work_text = "; ".join(item["name"] for item in works)
    parts_text = "; ".join(item["name"] for item in parts)
    return {
        "order_no": order_no,
        "order_date": order_date,
        "start_date": start_date,
        "end_date": end_date,
        "brand": brand,
        "plate": plate,
        "vin": vin,
        "year": year,
        "mileage": mileage,
        "work": work_text,
        "parts": parts_text,
        "works": works,
        "parts_list": parts,
        "work_cost": works_sum,
        "parts_cost": parts_sum,
        "cost": round(works_sum + parts_sum, 2),
    }


def import_work_orders(conn, path, attach_source=True):
    """Загрузить книгу заказ-нарядов (по листу на автомобиль)."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    vehicles = _vehicle_index(conn)
    source_content = None
    if attach_source:
        with open(path, "rb") as file:
            source_content = file.read()
    imported = skipped = 0
    errors = []
    records = []
    try:
        for sheet_name in workbook.sheetnames:
            rows = _sheet_rows(workbook[sheet_name])
            parsed = _parse_work_order_sheet(rows)
            if parsed is None:
                continue
            plate = parsed["plate"]
            vehicle_id = vehicles.get(norm.normalize_plate(plate))
            if vehicle_id is None:
                skipped += 1
                errors.append(
                    "Лист «%s»: автомобиль «%s» не найден."
                    % (sheet_name, plate)
                )
                continue
            if not parsed["start_date"]:
                skipped += 1
                errors.append(
                    "Лист «%s»: не распознана дата начала работ."
                    % sheet_name
                )
                continue
            duplicate = conn.execute(
                "SELECT id FROM maintenance_records "
                "WHERE vehicle_id = ? AND record_date = ? AND order_no = ? "
                "LIMIT 1",
                (
                    vehicle_id,
                    parsed["start_date"],
                    parsed["order_no"],
                ),
            ).fetchone()
            if duplicate is not None:
                skipped += 1
                continue
            data = {
                "vehicle_id": vehicle_id,
                "record_date": parsed["start_date"],
                "end_date": parsed["end_date"],
                "planned_date": parsed["end_date"],
                "odometer": parsed["mileage"],
                "order_no": parsed["order_no"],
                "service_type": "Ремонт",
                "status": "выполнено",
                "work": parsed["work"],
                "parts": parsed["parts"],
                "cost": parsed["cost"],
                "notes": "Заказ-наряд №%s%s"
                % (
                    parsed["order_no"],
                    (
                        " от " + parsed["order_date"]
                        if parsed["order_date"]
                        else ""
                    ),
                ),
                "status_note": parsed["work"],
                "repair_method": "подряд",
            }
            try:
                record_id = control.save_record(conn, data)
            except ValueError as exc:
                skipped += 1
                errors.append("Лист «%s»: %s" % (sheet_name, exc))
                continue
            if parsed["vin"]:
                conn.execute(
                    "UPDATE master_vehicles SET vin = ? "
                    "WHERE id = ? AND (vin IS NULL OR trim(vin) = '')",
                    (parsed["vin"], vehicle_id),
                )
                conn.commit()
            if attach_source and record_id and source_content is not None:
                try:
                    control.add_attachment(
                        conn,
                        record_id,
                        os.path.basename(path),
                        source_content,
                        "Исходный файл заказ-наряда",
                    )
                except ValueError as exc:
                    errors.append(
                        "Лист «%s»: файл не прикреплён: %s"
                        % (sheet_name, exc)
                    )
            imported += 1
            records.append(record_id)
    finally:
        workbook.close()
    return {
        "imported": imported,
        "skipped": skipped,
        "errors": errors,
        "records": records,
    }


__all__ = [
    "import_repairs",
    "save_template",
    "looks_like_work_order_book",
    "import_work_orders",
]
