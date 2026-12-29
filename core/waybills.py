# -*- coding: utf-8 -*-
"""Выпуск на линию: путевые листы из ежедневника и их готовность."""

import datetime

from core import control, glonass, norm, shifts
from core import daily_store as store
from core import db as core_db
from core import vehicle_wear


VEHICLE_DOC_KINDS = ("ОСАГО", "Диагностическая карта")
DRIVER_DOC_KINDS = (
    "Водительское удостоверение",
    "Медицинская справка",
)
DEFAULT_TRANSPORT_KIND = "Служебная поездка"


def _trim(value):
    return str(value or "").strip()


def default_form_template(vehicle_type="", brand_model=""):
    """Какой бланк использовать по умолчанию: легковой или грузовой."""
    text = ("%s %s" % (vehicle_type or "", brand_model or "")).lower()
    cargo_markers = (
        "груз",
        "соболь",
        "автогидро",
        "мкм",
        "уаз профи",
        "газ 3307",
        "урал",
        "спец",
        "автобус",
    )
    if any(marker in text for marker in cargo_markers):
        return "cargo"
    return "light"


def _date_text(value):
    if not value:
        return ""
    try:
        return datetime.date.fromisoformat(str(value)[:10]).strftime("%d.%m.%Y")
    except ValueError:
        return str(value)


def available_months(conn):
    """Месяцы, в которых в ежедневнике есть номера путевых листов."""
    rows = conn.execute(
        """
        SELECT m.year, m.month, COUNT(*) AS waybill_count
        FROM daily_entries e
        JOIN daily_months m ON m.id = e.month_id
        WHERE TRIM(e.waybill_no) <> ''
        GROUP BY m.year, m.month
        ORDER BY m.year DESC, m.month DESC
        """
    ).fetchall()
    result = []
    for row in rows:
        result.append(
            {
                "year": int(row["year"]),
                "month": int(row["month"]),
                "label": store.month_label(
                    int(row["year"]), int(row["month"])
                ),
                "waybill_count": int(row["waybill_count"] or 0),
            }
        )
    return result


def _latest_docs(conn):
    """Лучший (с наибольшим сроком) документ по каждому объекту и виду."""
    result = {}
    for document in control.list_documents(conn):
        key = (
            document["entity_type"],
            int(document["entity_id"]),
            document["kind"],
        )
        current = result.get(key)
        if current is None or (
            str(document["expiry_date"] or "")
            >= str(current["expiry_date"] or "")
        ):
            result[key] = document
    return result


def _doc_status(docs, entity_type, entity_id, kind):
    document = docs.get((entity_type, int(entity_id), kind))
    if document is None:
        return "нет данных"
    return document["status"]


def _issue_docs(docs, entity_type, entity_id, kinds, label, blockers, warnings):
    for kind in kinds:
        status = _doc_status(docs, entity_type, entity_id, kind)
        if status == "просрочено":
            blockers.append("просрочено: %s" % kind)
        elif status == "скоро":
            warnings.append("скоро: %s" % kind)
        elif status == "нет данных":
            warnings.append("нет: %s" % kind)


def _query_rows(conn, year=None, month=None, vehicle_id=None, date=None):
    clauses = ["TRIM(e.waybill_no) <> ''"]
    params = []
    if year is not None:
        clauses.append("m.year = ?")
        params.append(int(year))
    if month is not None:
        clauses.append("m.month = ?")
        params.append(int(month))
    if vehicle_id is not None:
        clauses.append("e.vehicle_id = ?")
        params.append(int(vehicle_id))
    if date is not None:
        clauses.append("e.date = ?")
        params.append(str(date))
    return conn.execute(
        """
        SELECT e.id AS entry_id, e.vehicle_id, e.date,
               TRIM(e.waybill_no) AS waybill_no,
               e.odometer_start, e.odometer_end, e.mileage,
               e.fuel_type, e.fuel_start, e.received, e.fuel_end,
               e.norm_consumption, e.actual_consumption,
               mv.plate, mv.brand_model, mv.inventory_no,
               mv.has_glonass,
               r.vehicle_type,
               fw.vod_id AS fleet_driver_id,
               wf.driver_id AS form_driver_id,
               wf.form_template, wf.transport_kind, wf.route, wf.task,
               wf.departure_time, wf.return_time,
               wf.notes AS form_notes,
               wf.released_at, wf.release_problem, wf.released_by,
               wf.route_km, wf.route_calc, wf.route_legs_json
        FROM daily_entries e
        JOIN daily_months m ON m.id = e.month_id
        JOIN master_vehicles mv ON mv.id = e.vehicle_id
        LEFT JOIN master_vehicle_registry r
               ON r.vehicle_id = e.vehicle_id
        LEFT JOIN fleet_waybills fw ON fw.id = (
            SELECT fw2.id
            FROM fleet_waybills fw2
            WHERE fw2.nomer = TRIM(e.waybill_no)
              AND fw2.data = e.date
              AND fw2.teh_id = e.vehicle_id
            ORDER BY fw2.id
            LIMIT 1
        )
        LEFT JOIN waybill_forms wf
               ON wf.vehicle_id = e.vehicle_id AND wf.form_date = e.date
        WHERE %s
        ORDER BY e.date DESC, mv.plate
        """ % " AND ".join(clauses),
        params,
    ).fetchall()


def list_waybills(conn, year=None, month=None, vehicle_id=None, date=None):
    """Список путевых листов по ежедневнику с готовностью к выпуску."""
    rows = _query_rows(
        conn,
        year=year,
        month=month,
        vehicle_id=vehicle_id,
        date=date,
    )
    if not rows:
        return []

    drivers = {
        int(row["id"]): row
        for row in conn.execute(
            "SELECT id, name, license_no, personnel_number "
            "FROM master_drivers"
        )
    }
    drivers_by_name = {
        norm.normalize_name(row["name"]): row for row in drivers.values()
    }
    assignments = {}
    for row in conn.execute(
        "SELECT vehicle_id, driver_id FROM master_driver_vehicles "
        "WHERE active = 1 AND source = 'E' ORDER BY vehicle_id, driver_id"
    ):
        assignments.setdefault(int(row["vehicle_id"]), []).append(
            int(row["driver_id"])
        )
    gsm_drivers = {}
    for row in conn.execute(
        "SELECT waybill_number, issue_date, vehicle_reg, driver_name "
        "FROM gsm_waybills"
    ):
        if not _trim(row["driver_name"]):
            continue
        key = (
            norm.normalize_plate(row["vehicle_reg"] or ""),
            _trim(row["issue_date"]),
            _trim(row["waybill_number"]),
        )
        gsm_drivers[key] = _trim(row["driver_name"])

    pretrip_by_waybill = {}
    pretrip_by_vehicle_date = {}
    for row in control.list_pretrip(conn):
        key = (
            int(row["vehicle_id"]),
            _trim(row["check_date"]),
            _trim(row["waybill_no"]),
        )
        pretrip_by_waybill.setdefault(key, row)
        if not key[2]:
            pretrip_by_vehicle_date.setdefault(
                (int(row["vehicle_id"]), _trim(row["check_date"])), row
            )
    medical_by_waybill_driver = {}
    medical_by_waybill = {}
    medical_by_driver_date = {}
    for row in control.list_medical(conn):
        waybill_no = _trim(row["waybill_no"])
        check_date = _trim(row["check_date"])
        driver_id = int(row["driver_id"])
        if waybill_no:
            medical_by_waybill_driver.setdefault(
                (driver_id, check_date, waybill_no), row
            )
            medical_by_waybill.setdefault((check_date, waybill_no), row)
        else:
            medical_by_driver_date.setdefault((driver_id, check_date), row)

    docs = _latest_docs(conn)
    plan_by_vehicle = {}
    for item in control.maintenance_plan(conn):
        plan_by_vehicle.setdefault(int(item["vehicle_id"]), []).append(item)
    open_repairs = {}
    for row in control.list_records(conn):
        if row["status"] in ("заявка", "в работе"):
            open_repairs.setdefault(int(row["vehicle_id"]), []).append(
                "%s (%s)" % (row["service_type"], row["status"])
            )
    open_incidents_by_vehicle = {}
    open_incidents_by_driver = {}
    for row in control.list_incidents(conn):
        if row["status"] != "открыто":
            continue
        label = "%s %s" % (
            row["kind"],
            _date_text(row["incident_date"]),
        )
        if row["vehicle_id"] is not None:
            open_incidents_by_vehicle.setdefault(
                int(row["vehicle_id"]), []
            ).append(label.strip())
        if row["driver_id"] is not None:
            open_incidents_by_driver.setdefault(
                int(row["driver_id"]), []
            ).append(label.strip())
    shift_by_driver_date = shifts.shift_map(conn)
    weekly_shift_issues = shifts.weekly_issues_map(conn)

    result = []
    for row in rows:
        vehicle_id = int(row["vehicle_id"])
        date = _trim(row["date"])
        waybill_no = _trim(row["waybill_no"])
        plate = _trim(row["plate"])
        form_driver_id = (
            int(row["form_driver_id"])
            if row["form_driver_id"] is not None
            else None
        )
        fleet_driver_id = (
            int(row["fleet_driver_id"])
            if row["fleet_driver_id"] is not None
            else None
        )
        driver = None
        driver_name = ""
        driver_source = ""
        if form_driver_id is not None and form_driver_id in drivers:
            driver = drivers[form_driver_id]
            driver_source = "форма"
        elif fleet_driver_id is not None and fleet_driver_id in drivers:
            driver = drivers[fleet_driver_id]
            driver_source = "реестр"
        else:
            gsm_name = gsm_drivers.get(
                (norm.normalize_plate(plate), date, waybill_no)
            )
            if gsm_name:
                driver_name = gsm_name
                driver_source = "журнал"
                matched = drivers_by_name.get(norm.normalize_name(gsm_name))
                if matched is not None:
                    driver = matched
                    driver_source = "журнал"
            if driver is None:
                linked = assignments.get(vehicle_id, [])
                if len(linked) == 1 and linked[0] in drivers:
                    driver = drivers[linked[0]]
                    driver_source = "закрепление"
        driver_id = int(driver["id"]) if driver is not None else None
        driver_name = driver["name"] if driver is not None else driver_name
        driver_license = driver["license_no"] if driver is not None else ""
        driver_personnel_number = (
            driver["personnel_number"] if driver is not None else ""
        )

        pretrip = pretrip_by_waybill.get(
            (vehicle_id, date, waybill_no)
        ) or pretrip_by_vehicle_date.get((vehicle_id, date))
        medical = None
        if driver_id is not None:
            medical = (
                medical_by_waybill_driver.get(
                    (driver_id, date, waybill_no)
                )
                or medical_by_waybill.get((date, waybill_no))
                or medical_by_driver_date.get((driver_id, date))
            )
        else:
            medical = medical_by_waybill.get((date, waybill_no))
        shift = (
            shift_by_driver_date.get((driver_id, date))
            if driver_id is not None
            else None
        )

        tech_result = pretrip["result"] if pretrip is not None else ""
        med_result = medical["result"] if medical is not None else ""

        blockers = []
        warnings = []
        if not driver_name:
            blockers.append("нет водителя")
        elif driver_id is None:
            warnings.append("водитель не найден в справочнике")
        if pretrip is None:
            blockers.append("нет техконтроля")
        elif tech_result != "допущен":
            blockers.append("техконтроль: не допущен")
        if medical is None:
            blockers.append("нет медосмотра")
        elif med_result != "допущен":
            blockers.append("медосмотр: не допущен")

        _issue_docs(
            docs,
            "vehicle",
            vehicle_id,
            VEHICLE_DOC_KINDS,
            "автомобиль",
            blockers,
            warnings,
        )
        if driver_id is not None:
            _issue_docs(
                docs,
                "driver",
                driver_id,
                DRIVER_DOC_KINDS,
                "водитель",
                blockers,
                warnings,
            )
        for item in plan_by_vehicle.get(vehicle_id, []):
            if item["status"] == "просрочено":
                blockers.append("просрочено: %s" % item["service_type"])
            elif item["status"] == "скоро":
                warnings.append("скоро: %s" % item["service_type"])
        for repair in open_repairs.get(vehicle_id, []):
            warnings.append("открыт ремонт: %s" % repair)
        for incident in open_incidents_by_vehicle.get(vehicle_id, []):
            warnings.append("открыто: %s" % incident)
        if driver_id is not None:
            for incident in open_incidents_by_driver.get(driver_id, []):
                warnings.append("открыто: %s" % incident)
        for _level, wear_text in vehicle_wear.vehicle_wear_issues(
            conn, vehicle_id
        ):
            warnings.append(wear_text)
        if shift is not None:
            for issue in shifts.shift_issues(shift):
                warnings.append("режим труда: %s" % issue)
            for issue in weekly_shift_issues.get(
                (
                    int(shift["driver_id"]),
                    shifts.week_key(shift["shift_date"]),
                ),
                [],
            ):
                warnings.append("режим труда: %s" % issue)
        glonass_reading = glonass.for_waybill(conn, vehicle_id, date)
        if glonass_reading is not None:
            for issue in glonass_reading["issues"]:
                warnings.append(issue)

        blockers = list(dict.fromkeys(blockers))
        warnings = list(dict.fromkeys(warnings))
        if blockers:
            readiness = "Не готов"
        elif warnings:
            readiness = "Готов с замечаниями"
        else:
            readiness = "Готов"

        result.append(
            {
                "entry_id": int(row["entry_id"]),
                "vehicle_id": vehicle_id,
                "date": date,
                "waybill_no": waybill_no,
                "plate": plate,
                "brand_model": row["brand_model"] or "",
                "inventory_no": row["inventory_no"] or "",
                "odometer_start": row["odometer_start"],
                "odometer_end": row["odometer_end"],
                "mileage": row["mileage"],
                "driver_id": driver_id,
                "driver_name": driver_name,
                "driver_license": driver_license,
                "driver_personnel_number": driver_personnel_number,
                "driver_source": driver_source,
                "pretrip": pretrip,
                "medical": medical,
                "shift": shift,
                "tech_result": tech_result,
                "med_result": med_result,
                "readiness": readiness,
                "blockers": blockers,
                "warnings": warnings,
                "issues": blockers + warnings,
                "has_glonass": bool(row["has_glonass"]),
                "glonass": glonass_reading,
                "released_at": _trim(row["released_at"]),
                "release_problem": _trim(row["release_problem"]),
                "released_by": _trim(row["released_by"]),
                "release_status": (
                    "проблема"
                    if _trim(row["release_problem"])
                    else ("выпущен" if _trim(row["released_at"]) else "")
                ),
                "route_km": row["route_km"],
                "route_calc": _trim(row["route_calc"]),
                "route_legs_json": _trim(row["route_legs_json"]),
                "vehicle_type": row["vehicle_type"] or "",
                "fuel_type": row["fuel_type"] or "",
                "fuel_start": row["fuel_start"],
                "received": row["received"],
                "fuel_end": row["fuel_end"],
                "norm_consumption": row["norm_consumption"],
                "actual_consumption": row["actual_consumption"],
                "form": {
                    "driver_id": form_driver_id,
                    "form_template": (
                        _trim(row["form_template"])
                        or default_form_template(
                            row["vehicle_type"], row["brand_model"]
                        )
                    ),
                    "transport_kind": (
                        _trim(row["transport_kind"])
                        or DEFAULT_TRANSPORT_KIND
                    ),
                    "route": _trim(row["route"]),
                    "task": _trim(row["task"]),
                    "departure_time": _trim(row["departure_time"]),
                    "return_time": _trim(row["return_time"]),
                    "notes": _trim(row["form_notes"]),
                },
            }
        )
    return result


def get_waybill(conn, vehicle_id, date):
    rows = list_waybills(conn, vehicle_id=vehicle_id, date=date)
    return rows[0] if rows else None


def save_form(conn, vehicle_id, date, data):
    """Сохранить дополнительные сведения путевого листа."""
    with core_db.transaction(conn):
        conn.execute(
            """
            INSERT INTO waybill_forms
                (vehicle_id, form_date, driver_id, form_template,
                 transport_kind, route, task, departure_time, return_time,
                 notes, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, datetime('now'))
            ON CONFLICT(vehicle_id, form_date) DO UPDATE SET
                driver_id = excluded.driver_id,
                form_template = excluded.form_template,
                transport_kind = excluded.transport_kind,
                route = excluded.route,
                task = excluded.task,
                departure_time = excluded.departure_time,
                return_time = excluded.return_time,
                notes = excluded.notes,
                updated_at = datetime('now')
            """,
            (
                int(vehicle_id),
                str(date),
                data.get("driver_id") or None,
                _trim(data.get("form_template")) or "light",
                _trim(data.get("transport_kind")),
                _trim(data.get("route")),
                _trim(data.get("task")),
                _trim(data.get("departure_time")),
                _trim(data.get("return_time")),
                _trim(data.get("notes")),
            ),
        )


def release_waybill(conn, vehicle_id, date, released_by=""):
    """Отметить путевой лист выпущенным; проблема выпуска снимается."""
    with core_db.transaction(conn):
        conn.execute(
            """
            INSERT INTO waybill_forms
                (vehicle_id, form_date, released_at, release_problem,
                 released_by, updated_at)
            VALUES (?, ?, datetime('now', 'localtime'), '', ?, datetime('now'))
            ON CONFLICT(vehicle_id, form_date) DO UPDATE SET
                released_at = datetime('now', 'localtime'),
                release_problem = '',
                released_by = excluded.released_by,
                updated_at = datetime('now')
            """,
            (int(vehicle_id), str(date), _trim(released_by)),
        )


def set_release_problem(conn, vehicle_id, date, problem, by=""):
    """Записать проблему выпуска; пустой текст снимает проблему."""
    text = _trim(problem)
    with core_db.transaction(conn):
        conn.execute(
            """
            INSERT INTO waybill_forms
                (vehicle_id, form_date, released_at, release_problem,
                 released_by, updated_at)
            VALUES (?, ?, '', ?, ?, datetime('now'))
            ON CONFLICT(vehicle_id, form_date) DO UPDATE SET
                released_at = CASE WHEN excluded.release_problem = ''
                                   THEN released_at ELSE '' END,
                release_problem = excluded.release_problem,
                released_by = excluded.released_by,
                updated_at = datetime('now')
            """,
            (int(vehicle_id), str(date), text, _trim(by)),
        )


__all__ = [
    "VEHICLE_DOC_KINDS",
    "DRIVER_DOC_KINDS",
    "DEFAULT_TRANSPORT_KIND",
    "default_form_template",
    "available_months",
    "list_waybills",
    "get_waybill",
    "save_form",
    "release_waybill",
    "set_release_problem",
]
