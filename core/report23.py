# -*- coding: utf-8 -*-
"""Приложение № 23: ежедневный отчёт по ремонту ТС."""

import datetime
import os
import re
from copy import copy

from openpyxl import load_workbook

from core import control
from core import db as core_db
from core import norm
from core import orgs as core_orgs
from core import paths as core_paths


DEFAULT_BRANCH = ""
PU_MAP = {}
TYPE_MAP = {
    "автогидропод.": "Автогидроподъёмник",
    "легковой": "легковая",
    "легковой универсал": "легковая",
    "груз.пасс.": "грузопассажирская",
    "грузовой": "Грузовой",
    "соболь": "Грузовой",
    "мкм-200": "МКМ-200",
}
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


def _clean(value):
    return str(value or "").strip()


def _date(value):
    if isinstance(value, datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, datetime.date):
        return value.isoformat()
    text = _clean(value)
    range_match = re.search(
        r"(\d{2})[-–](\d{2})\.(\d{2})\.(\d{4})", text
    )
    if range_match:
        try:
            return datetime.date(
                int(range_match.group(4)),
                int(range_match.group(3)),
                int(range_match.group(1)),
            ).isoformat()
        except ValueError:
            pass
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d-%m.%Y", "%d/%m/%Y"):
        try:
            return datetime.datetime.strptime(text[:10], fmt).date().isoformat()
        except ValueError:
            continue
    return ""


def _date_display(value):
    text = _date(value)
    if not text:
        return _clean(value)
    return datetime.date.fromisoformat(text).strftime("%d.%m.%Y")


def _date_value(value):
    text = _date(value)
    if not text:
        return _clean(value)
    return datetime.date.fromisoformat(text)


def _branch_default(conn):
    org = core_orgs.get_org(conn)
    branch = _clean(org.get("branch"))
    if branch:
        branch = branch.replace("РЭС по ", "").replace("РЭС ", "")
        return branch.strip() or DEFAULT_BRANCH
    return DEFAULT_BRANCH


def default_vehicle_info(conn, vehicle_id):
    master = conn.execute(
        "SELECT * FROM master_vehicles WHERE id = ?", (int(vehicle_id),)
    ).fetchone()
    if master is None:
        return {}
    registry = conn.execute(
        "SELECT * FROM master_vehicle_registry WHERE vehicle_id = ?",
        (int(vehicle_id),),
    ).fetchone()
    profile = conn.execute(
        "SELECT * FROM vehicle_report_info WHERE vehicle_id = ?",
        (int(vehicle_id),),
    ).fetchone()
    profile = dict(profile) if profile is not None else {}
    section = _clean(master["section"])
    section_key = (master["section_key"] or section).lower()
    vehicle_type = _clean(registry["vehicle_type"] if registry else "")
    type_purpose = profile.get("type_purpose") or TYPE_MAP.get(
        vehicle_type.lower(), vehicle_type
    )
    address = _clean(profile.get("address"))
    if not address and section_key:
        # Если адрес не заполнен у машины, берём адрес другой машины
        # того же участка (например, соседние машины одного участка).
        neighbor = conn.execute(
            """
            SELECT v.address
            FROM vehicle_report_info v
            JOIN master_vehicles m ON m.id = v.vehicle_id
            WHERE (
                trim(coalesce(m.section_key, '')) = ?
                OR trim(coalesce(m.section, '')) = ?
            )
              AND trim(coalesce(v.address, '')) <> ''
              AND v.vehicle_id <> ?
            ORDER BY v.vehicle_id LIMIT 1
            """,
            (section_key, section, int(vehicle_id)),
        ).fetchone()
        if neighbor is not None:
            address = _clean(neighbor["address"])
    return {
        "vehicle_id": int(vehicle_id),
        "branch": profile.get("branch") or _branch_default(conn),
        "pu": profile.get("pu") or PU_MAP.get(section_key, section),
        "inventory_no": profile.get("inventory_no")
        or _clean(master["inventory_no"]),
        "brand_model": profile.get("brand_model")
        or _clean(master["brand_model"]),
        "type_purpose": type_purpose,
        "address": address,
        "owner": profile.get("owner")
        or (
            _clean(registry["owner_name"]) if registry else ""
        )
        or "ОЭН",
    }


def list_vehicle_info(conn):
    rows = []
    for master in conn.execute(
        "SELECT id, plate FROM master_vehicles ORDER BY plate"
    ):
        info = default_vehicle_info(conn, master["id"])
        info["plate"] = master["plate"]
        rows.append(info)
    return rows


def save_vehicle_info(conn, vehicle_id, data):
    fields = (
        _clean(data.get("branch")),
        _clean(data.get("pu")),
        _clean(data.get("inventory_no")),
        _clean(data.get("brand_model")),
        _clean(data.get("type_purpose")),
        _clean(data.get("address")),
        _clean(data.get("owner")),
    )
    with core_db.transaction(conn):
        conn.execute(
            """
            INSERT INTO vehicle_report_info
                (vehicle_id, branch, pu, inventory_no, brand_model,
                 type_purpose, address, owner, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, datetime('now'))
            ON CONFLICT(vehicle_id) DO UPDATE SET
                branch = excluded.branch,
                pu = excluded.pu,
                inventory_no = excluded.inventory_no,
                brand_model = excluded.brand_model,
                type_purpose = excluded.type_purpose,
                address = excluded.address,
                owner = excluded.owner,
                updated_at = datetime('now')
            """,
            (int(vehicle_id),) + fields,
        )


def report_defaults(record):
    service_type = _clean(record["service_type"])
    low = service_type.lower()
    if record["repair_kind"]:
        kind = record["repair_kind"]
    elif "капитал" in low:
        kind = "Капитальный"
    elif low.startswith("то") or "сезонн" in low:
        kind = "ТО"
    else:
        kind = "Текущий"
    method = record["repair_method"] or "подряд"
    unit = record["fault_unit"] or (
        "обслуживание" if kind == "ТО" else "обслуживания и ремонт"
    )
    defect = record["defect"] or ("ТО" if kind == "ТО" else "ремонт")
    start = _date(record["record_date"])
    end = _date(record["end_date"])
    planned = _date(record["planned_date"]) or end
    if not planned and start:
        planned = (
            datetime.date.fromisoformat(start) + datetime.timedelta(days=1)
        ).isoformat()
    return {
        "repair_kind": kind,
        "repair_method": method,
        "fault_unit": unit,
        "defect": defect,
        "start_date": start,
        "planned_date": planned,
        "status_note": record["status_note"] or record["work"],
    }


def daily_odometer(conn, vehicle_id, date_text):
    """Пробег на дату из ежедневника.

    Берётся строка ежедневника на эту дату (или последняя известная до
    неё) и показания спидометра на конец дня. Если данных ежедневника
    нет — ``None`` (вызывающий код использует запись ремонта/справочник).
    """
    if not date_text:
        return None
    try:
        target = _date(date_text)
    except Exception:  # noqa: BLE001
        return None
    if not target:
        return None
    row = conn.execute(
        """
        SELECT date, odometer_start, odometer_end, mileage
        FROM daily_entries
        WHERE vehicle_id = ? AND date <= ? AND odometer_start IS NOT NULL
        ORDER BY date DESC LIMIT 1
        """,
        (int(vehicle_id), target),
    ).fetchone()
    if row is None:
        return None
    start = row["odometer_start"]
    end = row["odometer_end"]
    if end is None:
        try:
            end = float(start) + (
                float(row["mileage"]) if row["mileage"] is not None else 0.0
            )
        except (TypeError, ValueError):
            end = start
    try:
        return int(round(float(end)))
    except (TypeError, ValueError):
        return None


def report_rows(conn, year, month):
    prefix = "%04d-%02d-" % (int(year), int(month))
    rows = []
    for record in control.list_records(conn):
        if not str(record["record_date"] or "").startswith(prefix):
            continue
        if record["status"] != "выполнено":
            continue
        info = default_vehicle_info(conn, record["vehicle_id"])
        defaults = report_defaults(record)
        odometer = daily_odometer(
            conn, record["vehicle_id"], defaults["start_date"]
        )
        if odometer is None:
            odometer = (
                record["odometer"]
                if record["odometer"] is not None
                else conn.execute(
                    "SELECT odometer_current FROM master_vehicles WHERE id = ?",
                    (int(record["vehicle_id"]),),
                ).fetchone()["odometer_current"]
            )
        rows.append(
            {
                "record_id": int(record["id"]),
                "vehicle_id": int(record["vehicle_id"]),
                "branch": info["branch"],
                "pu": info["pu"],
                "inventory_no": info["inventory_no"],
                "brand_model": info["brand_model"],
                "type_purpose": info["type_purpose"],
                "plate": record["plate"],
                "year": conn.execute(
                    "SELECT year FROM master_vehicles WHERE id = ?",
                    (int(record["vehicle_id"]),),
                ).fetchone()["year"],
                "odometer": odometer,
                "address": info["address"],
                "owner": info["owner"],
                "repair_kind": defaults["repair_kind"],
                "repair_method": defaults["repair_method"],
                "fault_unit": defaults["fault_unit"],
                "defect": defaults["defect"],
                "start_date": defaults["start_date"],
                "planned_date": defaults["planned_date"],
                "status_note": defaults["status_note"],
            }
        )
    rows.sort(key=lambda item: (item["start_date"], item["plate"]))
    return rows


def _row_values(row, number):
    return [
        number,
        row["branch"],
        row["pu"],
        row["inventory_no"],
        row["brand_model"],
        row["type_purpose"],
        row["plate"],
        row["year"],
        row["odometer"],
        row["address"],
        row["owner"],
        row["repair_kind"],
        row["repair_method"],
        row["fault_unit"],
        row["defect"],
        _date_value(row["start_date"]),
        _date_value(row["planned_date"]),
        row["status_note"],
    ]


def _copy_style(source, target):
    target.font = copy(source.font)
    target.border = copy(source.border)
    target.fill = copy(source.fill)
    target.number_format = source.number_format
    target.protection = copy(source.protection)
    target.alignment = copy(source.alignment)


def _fit_rows(sheet, count):
    """Оставить в шаблоне ровно ``count`` строк данных (14..)."""
    if count > 8:
        extra = count - 8
        sheet.insert_rows(22, extra)
        for row in range(22, 22 + extra):
            for column in range(1, 19):
                _copy_style(sheet.cell(14, column), sheet.cell(row, column))
            sheet.row_dimensions[row].height = sheet.row_dimensions[14].height
    elif count < 8:
        sheet.delete_rows(14 + count, 8 - count)


def generate(conn, year, month, folder, report_date=None):
    rows = report_rows(conn, year, month)
    template = os.path.join(
        core_paths.project_root(), "templates", "appendix23.xlsx"
    )
    if not os.path.isfile(template):
        template = os.path.join(
            os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
            "templates",
            "appendix23.xlsx",
        )
    if not os.path.isfile(template):
        raise ValueError("Не найден бланк Приложения № 23.")
    if report_date is None:
        if int(month) == 12:
            report_date = datetime.date(int(year) + 1, 1, 1)
        else:
            report_date = datetime.date(int(year), int(month) + 1, 1)
    elif isinstance(report_date, str):
        parsed = _date(report_date)
        report_date = (
            datetime.date.fromisoformat(parsed)
            if parsed
            else datetime.date.today()
        )
    workbook = load_workbook(template)
    sheet = workbook.active
    sheet["A10"] = (
        "Ежедневный отчет по ремонту легковых, грузовых и специальных "
        "транспортных средств филиала  на %s г."
        % report_date.strftime("%d.%m.%Y")
    )
    sheet["R7"] = '"%02d"%02d.%d год' % (
        report_date.day,
        report_date.month,
        report_date.year,
    )
    _fit_rows(sheet, len(rows))
    for index, row in enumerate(rows, start=1):
        sheet_row = 13 + index
        for column, value in enumerate(_row_values(row, index), start=1):
            sheet.cell(sheet_row, column).value = value
        sheet.cell(sheet_row, 16).number_format = "DD.MM.YYYY"
        sheet.cell(sheet_row, 17).number_format = "DD.MM.YYYY"
        sheet.row_dimensions[sheet_row].height = 47.25
    os.makedirs(folder, exist_ok=True)
    filename = "Приложение № 23 за %s %d.xlsx" % (
        MONTHS_NOMINATIVE[int(month) - 1],
        int(year),
    )
    path = os.path.join(folder, filename)
    workbook.save(path)
    return path


def _norm_header(value):
    text = str(value or "").lower().replace("ё", "е")
    for char in " \t\n\r.,;:/\\-_()[]":
        text = text.replace(char, "")
    return text


def _report_header_map(header_row):
    aliases = {
        "plate": ("государственныйрегистрационныйзнак", "госномер",
                  "регистрационныйзнак"),
        "branch": ("рэс",),
        "pu": ("пу",),
        "inventory_no": ("инвентарныйномер",),
        "brand_model": ("маркаимодельтранспортногосредства", "маркаимодель"),
        "type_purpose": ("типтранспортногосредствапоназначению",
                         "типтс", "тип"),
        "address": ("адресместонахождения", "адрес"),
        "owner": ("наименованиесобственникаоэнмо",
                  "наименованиесобственника"),
        "repair_kind": ("видремонта",),
        "repair_method": ("способремонта",),
        "fault_unit": ("неисправныйузел",),
        "defect": ("дефект", "деффект"),
        "start_date": ("датаначаларемонта", "дататначаларемонта",
                       "датаначала"),
        "planned_date": ("планируемаядатавыхода", "планируемадатавыхода"),
        "status_note": ("примечание",),
        "odometer": ("пробег",),
    }
    result = {}
    for index, value in enumerate(header_row):
        key = _norm_header(value)
        if not key:
            continue
        for field, values in aliases.items():
            if any(key == alias or key.startswith(alias) for alias in values):
                result[field] = index
                break
    return result


def import_metadata(conn, path):
    """Заполнить реквизиты ТС и поля отчёта из ранее сданного № 23."""
    workbook = load_workbook(path, data_only=True)
    sheet = workbook.active
    rows = [list(row) for row in sheet.iter_rows(values_only=True)]
    workbook.close()
    header_index = None
    mapping = {}
    for index, row in enumerate(rows[:20]):
        mapping = _report_header_map(row)
        if "plate" in mapping and "inventory_no" in mapping:
            header_index = index
            break
    if header_index is None:
        raise ValueError(
            "Не найдена шапка Приложения № 23 (нужны колонки "
            "«Государственный регистрационный знак» и «Инвентарный номер»)."
        )
    vehicles = {
        norm.normalize_plate(row["plate"]): int(row["id"])
        for row in conn.execute("SELECT id, plate FROM master_vehicles")
        if row["plate"]
    }
    profiles = 0
    records = 0
    errors = []
    seen_data = False
    for row_number, row in enumerate(rows[header_index + 1:], start=header_index + 2):

        def value(field):
            index = mapping.get(field)
            if index is None or index >= len(row):
                return None
            return row[index]

        plate = _clean(value("plate"))
        if not plate:
            if seen_data:
                break
            continue
        seen_data = True
        vehicle_id = vehicles.get(norm.normalize_plate(plate))
        if vehicle_id is None:
            errors.append(
                "Строка %d: автомобиль «%s» не найден." % (row_number, plate)
            )
            continue
        save_vehicle_info(
            conn,
            vehicle_id,
            {
                "branch": _clean(value("branch")),
                "pu": _clean(value("pu")),
                "inventory_no": _clean(value("inventory_no")),
                "brand_model": _clean(value("brand_model")),
                "type_purpose": _clean(value("type_purpose")),
                "address": _clean(value("address")),
                "owner": _clean(value("owner")),
            },
        )
        profiles += 1
        start = _date(value("start_date"))
        if not start:
            continue
        record = conn.execute(
            "SELECT id FROM maintenance_records "
            "WHERE vehicle_id = ? AND record_date = ? "
            "ORDER BY id DESC LIMIT 1",
            (vehicle_id, start),
        ).fetchone()
        if record is None:
            continue
        with core_db.transaction(conn):
            conn.execute(
                "UPDATE maintenance_records SET repair_kind = ?, "
                "repair_method = ?, fault_unit = ?, defect = ?, "
                "planned_date = ?, status_note = ?, "
                "odometer = COALESCE(?, odometer) WHERE id = ?",
                (
                    _clean(value("repair_kind")),
                    _clean(value("repair_method")),
                    _clean(value("fault_unit")),
                    _clean(value("defect")),
                    _date(value("planned_date")),
                    _clean(value("status_note")),
                    value("odometer"),
                    int(record["id"]),
                ),
            )
        records += 1
    return {"profiles": profiles, "records": records, "errors": errors}


__all__ = [
    "default_vehicle_info",
    "daily_odometer",
    "list_vehicle_info",
    "save_vehicle_info",
    "report_defaults",
    "report_rows",
    "generate",
    "import_metadata",
]
