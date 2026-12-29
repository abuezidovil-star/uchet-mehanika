# -*- coding: utf-8 -*-
"""ТО и ремонты, предрейсовый контроль, медосмотры и сроки документов."""

import calendar
import datetime
import json

from core import db as core_db


PRETRIP_ITEMS = (
    "Тормозная система",
    "Рулевое управление",
    "Освещение и световая сигнализация",
    "Стеклоочистители и омыватель",
    "Зеркала и стекла",
    "Звуковой сигнал",
    "Шины и колеса",
    "Двигатель и жидкости",
    "Кузов и салон",
    "Ремни безопасности",
    "Аптечка",
    "Огнетушитель",
    "Знак аварийной остановки",
    "Документы водителя и ТС",
    "Тахограф (при наличии)",
)

VEHICLE_DOC_KINDS = (
    "ОСАГО",
    "Диагностическая карта",
    "Тахограф / СКЗИ",
    "Другое",
)
DRIVER_DOC_KINDS = (
    "Водительское удостоверение",
    "Медицинская справка",
    "Карта водителя",
    "Другое",
)
SERVICE_STATUSES = ("заявка", "в работе", "выполнено")
INCIDENT_KINDS = ("ДТП", "Нарушение ПДД", "Иное")
INCIDENT_STATUSES = ("открыто", "закрыто")

PLAN_PRIORITY = {
    "просрочено": 0,
    "скоро": 1,
    "в плане": 2,
    "нет истории": 3,
    "не настроено": 4,
}


def list_vehicles(conn):
    return conn.execute(
        "SELECT id, plate, brand_model, odometer_current, tire_slots, "
        "has_glonass "
        "FROM master_vehicles ORDER BY plate"
    ).fetchall()


def set_vehicle_glonass(conn, vehicle_id, enabled):
    """Отметить наличие ГЛОНАСС. Реальная интеграция появится позже."""
    with core_db.transaction(conn):
        conn.execute(
            "UPDATE master_vehicles SET has_glonass = ?, "
            "updated_at = datetime('now') WHERE id = ?",
            (1 if enabled else 0, int(vehicle_id)),
        )


def list_drivers(conn):
    return conn.execute(
        "SELECT id, name, section FROM master_drivers ORDER BY name"
    ).fetchall()


def _month_add(value, months):
    if not value:
        return ""
    try:
        day = datetime.date.fromisoformat(str(value)[:10])
    except ValueError:
        return ""
    total = day.year * 12 + day.month - 1 + int(months or 0)
    year, month0 = divmod(total, 12)
    month = month0 + 1
    max_day = calendar.monthrange(year, month)[1]
    result = datetime.date(year, month, min(day.day, max_day))
    return result.isoformat()


def _date_days_left(value):
    if not value:
        return None
    try:
        day = datetime.date.fromisoformat(str(value)[:10])
    except ValueError:
        return None
    return (day - datetime.date.today()).days


def _status_from_days(days):
    if days is None:
        return "нет данных"
    if days < 0:
        return "просрочено"
    if days <= 30:
        return "скоро"
    return "в порядке"


def list_norms(conn):
    return conn.execute(
        "SELECT n.*, mv.plate, mv.brand_model "
        "FROM maintenance_norms n "
        "JOIN master_vehicles mv ON mv.id = n.vehicle_id "
        "ORDER BY mv.plate, n.service_type"
    ).fetchall()


def save_norm(conn, data, norm_id=None):
    service_type = str(data.get("service_type") or "").strip()
    vehicle_id = data.get("vehicle_id")
    interval_km = int(data.get("interval_km") or 0)
    interval_months = int(data.get("interval_months") or 0)
    if not vehicle_id:
        raise ValueError("Не выбран автомобиль.")
    if not service_type:
        raise ValueError("Укажите вид ТО.")
    if interval_km < 0 or interval_months < 0:
        raise ValueError("Интервал не может быть отрицательным.")
    with core_db.transaction(conn):
        if norm_id:
            conn.execute(
                "UPDATE maintenance_norms SET vehicle_id = ?, service_type = ?, "
                "interval_km = ?, interval_months = ?, notes = ? WHERE id = ?",
                (
                    int(vehicle_id),
                    service_type,
                    interval_km,
                    interval_months,
                    str(data.get("notes") or "").strip(),
                    int(norm_id),
                ),
            )
        else:
            conn.execute(
                "INSERT INTO maintenance_norms "
                "(vehicle_id, service_type, interval_km, interval_months, notes) "
                "VALUES (?, ?, ?, ?, ?)",
                (
                    int(vehicle_id),
                    service_type,
                    interval_km,
                    interval_months,
                    str(data.get("notes") or "").strip(),
                ),
            )


def delete_norm(conn, norm_id):
    with core_db.transaction(conn):
        conn.execute("DELETE FROM maintenance_norms WHERE id = ?", (int(norm_id),))


def list_records(conn):
    return conn.execute(
        "SELECT r.*, mv.plate, mv.brand_model, "
        "(SELECT COUNT(*) FROM maintenance_attachments a "
        " WHERE a.record_id = r.id) AS attachments_count "
        "FROM maintenance_records r "
        "JOIN master_vehicles mv ON mv.id = r.vehicle_id "
        "ORDER BY r.record_date DESC, r.id DESC"
    ).fetchall()


def save_record(conn, data, record_id=None):
    vehicle_id = data.get("vehicle_id")
    record_date = str(data.get("record_date") or "").strip()
    service_type = str(data.get("service_type") or "").strip()
    status = str(data.get("status") or "выполнено").strip()
    if not vehicle_id:
        raise ValueError("Не выбран автомобиль.")
    if not record_date:
        raise ValueError("Укажите дату.")
    if not service_type:
        raise ValueError("Укажите вид ТО или ремонта.")
    if status not in SERVICE_STATUSES:
        raise ValueError("Неизвестный статус работы.")
    odometer = data.get("odometer")
    odometer = int(odometer) if odometer not in (None, "") else None
    cost = data.get("cost")
    cost = float(cost) if cost not in (None, "") else None
    with core_db.transaction(conn):
        if record_id:
            conn.execute(
                "UPDATE maintenance_records SET vehicle_id = ?, record_date = ?, "
                "odometer = ?, order_no = ?, service_type = ?, status = ?, work = ?, "
                "parts = ?, cost = ?, notes = ?, end_date = ?, "
                "repair_kind = ?, repair_method = ?, fault_unit = ?, "
                "defect = ?, planned_date = ?, status_note = ? WHERE id = ?",
                (
                    int(vehicle_id),
                    record_date,
                    odometer,
                    str(data.get("order_no") or "").strip(),
                    service_type,
                    status,
                    str(data.get("work") or "").strip(),
                    str(data.get("parts") or "").strip(),
                    cost,
                    str(data.get("notes") or "").strip(),
                    str(data.get("end_date") or "").strip(),
                    str(data.get("repair_kind") or "").strip(),
                    str(data.get("repair_method") or "").strip(),
                    str(data.get("fault_unit") or "").strip(),
                    str(data.get("defect") or "").strip(),
                    str(data.get("planned_date") or "").strip(),
                    str(data.get("status_note") or "").strip(),
                    int(record_id),
                ),
            )
        else:
            conn.execute(
                "INSERT INTO maintenance_records "
                "(vehicle_id, record_date, odometer, order_no, service_type, "
                " status, work, parts, cost, notes, end_date, repair_kind, "
                " repair_method, fault_unit, defect, planned_date, "
                " status_note) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (
                    int(vehicle_id),
                    record_date,
                    odometer,
                    str(data.get("order_no") or "").strip(),
                    service_type,
                    status,
                    str(data.get("work") or "").strip(),
                    str(data.get("parts") or "").strip(),
                    cost,
                    str(data.get("notes") or "").strip(),
                    str(data.get("end_date") or "").strip(),
                    str(data.get("repair_kind") or "").strip(),
                    str(data.get("repair_method") or "").strip(),
                    str(data.get("fault_unit") or "").strip(),
                    str(data.get("defect") or "").strip(),
                    str(data.get("planned_date") or "").strip(),
                    str(data.get("status_note") or "").strip(),
                ),
            )
        if status == "выполнено" and odometer is not None:
            conn.execute(
                "UPDATE master_vehicles SET odometer_current = ?, "
                "updated_at = datetime('now') "
                "WHERE id = ? AND odometer_current < ?",
                (odometer, int(vehicle_id), odometer),
            )
    if record_id:
        return int(record_id)
    row = conn.execute("SELECT last_insert_rowid() AS id").fetchone()
    return int(row["id"]) if row is not None else None


def delete_record(conn, record_id):
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM maintenance_records WHERE id = ?", (int(record_id),)
        )


def list_attachments(conn, record_id):
    return conn.execute(
        "SELECT id, record_id, file_name, size, note, added_at "
        "FROM maintenance_attachments WHERE record_id = ? "
        "ORDER BY id",
        (int(record_id),),
    ).fetchall()


def add_attachment(conn, record_id, file_name, content, note=""):
    """Прикрепить файл наряда/скана к записи ремонта (хранится в БД)."""
    if not file_name:
        raise ValueError("Не указано имя файла.")
    if content is None:
        raise ValueError("Файл пуст.")
    if len(content) > 50 * 1024 * 1024:
        raise ValueError("Файл больше 50 МБ — уменьшите скан.")
    record = conn.execute(
        "SELECT id FROM maintenance_records WHERE id = ?",
        (int(record_id),),
    ).fetchone()
    if record is None:
        raise ValueError("Запись ремонта не найдена.")
    with core_db.transaction(conn):
        conn.execute(
            "INSERT INTO maintenance_attachments "
            "(record_id, file_name, content, size, note) "
            "VALUES (?, ?, ?, ?, ?)",
            (
                int(record_id),
                str(file_name).strip(),
                content,
                len(content),
                str(note or "").strip(),
            ),
        )


def get_attachment(conn, attachment_id):
    return conn.execute(
        "SELECT * FROM maintenance_attachments WHERE id = ?",
        (int(attachment_id),),
    ).fetchone()


def delete_attachment(conn, attachment_id):
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM maintenance_attachments WHERE id = ?",
            (int(attachment_id),),
        )


def maintenance_plan(conn):
    rows = conn.execute(
        """
        SELECT n.id, n.vehicle_id, n.service_type,
               n.interval_km, n.interval_months, n.notes,
               mv.plate, mv.brand_model, mv.odometer_current,
               r.record_date AS last_date, r.odometer AS last_odometer
        FROM maintenance_norms n
        JOIN master_vehicles mv ON mv.id = n.vehicle_id
        LEFT JOIN maintenance_records r ON r.id = (
            SELECT r2.id
            FROM maintenance_records r2
            WHERE r2.vehicle_id = n.vehicle_id
              AND r2.service_type = n.service_type
              AND r2.status = 'выполнено'
            ORDER BY r2.record_date DESC,
                     COALESCE(r2.odometer, 0) DESC,
                     r2.id DESC
            LIMIT 1
        )
        """
    ).fetchall()
    today = datetime.date.today()
    result = []
    for row in rows:
        item = dict(row)
        item["due_date"] = ""
        item["due_km"] = None
        item["days_left"] = None
        item["km_left"] = None
        if not row["last_date"]:
            item["status"] = "нет истории"
            result.append(item)
            continue
        if row["interval_months"]:
            item["due_date"] = _month_add(
                row["last_date"], row["interval_months"]
            )
        if row["interval_km"] and row["last_odometer"] is not None:
            item["due_km"] = int(row["last_odometer"]) + int(row["interval_km"])
        if not item["due_date"] and item["due_km"] is None:
            item["status"] = "не настроено"
            result.append(item)
            continue
        if item["due_date"]:
            due = datetime.date.fromisoformat(item["due_date"])
            item["days_left"] = (due - today).days
        current = int(row["odometer_current"] or 0)
        if item["due_km"] is not None:
            item["km_left"] = item["due_km"] - current
        overdue = (
            (item["days_left"] is not None and item["days_left"] < 0)
            or (item["km_left"] is not None and item["km_left"] <= 0)
        )
        soon = (
            (item["days_left"] is not None and item["days_left"] <= 30)
            or (item["km_left"] is not None and item["km_left"] <= 1000)
        )
        item["status"] = "просрочено" if overdue else ("скоро" if soon else "в плане")
        result.append(item)
    result.sort(
        key=lambda x: (
            PLAN_PRIORITY.get(x["status"], 9),
            x["due_date"] or "9999-12-31",
            x["plate"] or "",
            x["service_type"] or "",
        )
    )
    return result


def list_pretrip(conn):
    return conn.execute(
        "SELECT p.*, mv.plate, mv.brand_model, md.name AS driver_name "
        "FROM pretrip_checks p "
        "JOIN master_vehicles mv ON mv.id = p.vehicle_id "
        "LEFT JOIN master_drivers md ON md.id = p.driver_id "
        "ORDER BY p.check_date DESC, p.check_time DESC, p.id DESC"
    ).fetchall()


def save_pretrip(conn, data, check_id=None):
    vehicle_id = data.get("vehicle_id")
    check_date = str(data.get("check_date") or "").strip()
    if not vehicle_id:
        raise ValueError("Не выбран автомобиль.")
    if not check_date:
        raise ValueError("Укажите дату контроля.")
    checklist = data.get("checklist")
    if isinstance(checklist, (list, tuple)):
        checklist_json = json.dumps(list(checklist), ensure_ascii=False)
    else:
        checklist_json = str(checklist or "[]")
    odometer = data.get("odometer")
    odometer = int(odometer) if odometer not in (None, "") else None
    fields = (
        check_date,
        str(data.get("check_time") or "").strip(),
        int(vehicle_id),
        data.get("driver_id") or None,
        odometer,
        str(data.get("waybill_no") or "").strip(),
        str(data.get("result") or "допущен").strip(),
        str(data.get("defects") or "").strip(),
        checklist_json,
        str(data.get("inspector") or "").strip(),
        str(data.get("notes") or "").strip(),
    )
    with core_db.transaction(conn):
        if check_id:
            conn.execute(
                "UPDATE pretrip_checks SET check_date = ?, check_time = ?, "
                "vehicle_id = ?, driver_id = ?, odometer = ?, waybill_no = ?, "
                "result = ?, defects = ?, checklist_json = ?, inspector = ?, "
                "notes = ? WHERE id = ?",
                fields + (int(check_id),),
            )
        else:
            conn.execute(
                "INSERT INTO pretrip_checks "
                "(check_date, check_time, vehicle_id, driver_id, odometer, "
                " waybill_no, result, defects, checklist_json, inspector, notes) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                fields,
            )


def delete_pretrip(conn, check_id):
    with core_db.transaction(conn):
        conn.execute("DELETE FROM pretrip_checks WHERE id = ?", (int(check_id),))


def list_medical(conn):
    return conn.execute(
        "SELECT m.*, md.name AS driver_name "
        "FROM medical_checks m "
        "JOIN master_drivers md ON md.id = m.driver_id "
        "ORDER BY m.check_date DESC, m.check_time DESC, m.id DESC"
    ).fetchall()


def save_medical(conn, data, check_id=None):
    driver_id = data.get("driver_id")
    check_date = str(data.get("check_date") or "").strip()
    if not driver_id:
        raise ValueError("Не выбран водитель.")
    if not check_date:
        raise ValueError("Укажите дату медосмотра.")
    fields = (
        check_date,
        str(data.get("check_time") or "").strip(),
        int(driver_id),
        str(data.get("kind") or "предрейсовый").strip(),
        str(data.get("result") or "допущен").strip(),
        str(data.get("waybill_no") or "").strip(),
        str(data.get("medical_worker") or "").strip(),
        str(data.get("organization") or "").strip(),
        str(data.get("notes") or "").strip(),
    )
    with core_db.transaction(conn):
        if check_id:
            conn.execute(
                "UPDATE medical_checks SET check_date = ?, check_time = ?, "
                "driver_id = ?, kind = ?, result = ?, waybill_no = ?, "
                "medical_worker = ?, organization = ?, notes = ? WHERE id = ?",
                fields + (int(check_id),),
            )
        else:
            conn.execute(
                "INSERT INTO medical_checks "
                "(check_date, check_time, driver_id, kind, result, waybill_no, "
                " medical_worker, organization, notes) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                fields,
            )


def delete_medical(conn, check_id):
    with core_db.transaction(conn):
        conn.execute("DELETE FROM medical_checks WHERE id = ?", (int(check_id),))


def document_kinds(entity_type):
    return VEHICLE_DOC_KINDS if entity_type == "vehicle" else DRIVER_DOC_KINDS


def list_documents(conn):
    vehicles = {
        int(row["id"]): row["plate"]
        for row in conn.execute("SELECT id, plate FROM master_vehicles")
    }
    drivers = {
        int(row["id"]): row["name"]
        for row in conn.execute("SELECT id, name FROM master_drivers")
    }
    result = []
    for row in conn.execute(
        "SELECT * FROM compliance_documents "
        "ORDER BY CASE WHEN expiry_date = '' THEN 1 ELSE 0 END, expiry_date, id"
    ):
        item = dict(row)
        item["entity_name"] = (
            vehicles.get(int(row["entity_id"]), "—")
            if row["entity_type"] == "vehicle"
            else drivers.get(int(row["entity_id"]), "—")
        )
        item["days_left"] = _date_days_left(row["expiry_date"])
        item["status"] = _status_from_days(item["days_left"])
        result.append(item)
    return result


def save_document(conn, data, document_id=None):
    entity_type = str(data.get("entity_type") or "").strip()
    entity_id = data.get("entity_id")
    kind = str(data.get("kind") or "").strip()
    if entity_type not in ("vehicle", "driver"):
        raise ValueError("Неизвестный тип объекта.")
    if not entity_id:
        raise ValueError("Не выбран объект.")
    if not kind:
        raise ValueError("Укажите вид документа.")
    fields = (
        entity_type,
        int(entity_id),
        kind,
        str(data.get("number") or "").strip(),
        str(data.get("issue_date") or "").strip(),
        str(data.get("expiry_date") or "").strip(),
        str(data.get("notes") or "").strip(),
    )
    with core_db.transaction(conn):
        if document_id:
            conn.execute(
                "UPDATE compliance_documents SET entity_type = ?, entity_id = ?, "
                "kind = ?, number = ?, issue_date = ?, expiry_date = ?, notes = ? "
                "WHERE id = ?",
                fields + (int(document_id),),
            )
        else:
            conn.execute(
                "INSERT INTO compliance_documents "
                "(entity_type, entity_id, kind, number, issue_date, "
                " expiry_date, notes) VALUES (?, ?, ?, ?, ?, ?, ?)",
                fields,
            )


def delete_document(conn, document_id):
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM compliance_documents WHERE id = ?", (int(document_id),)
        )


def list_incidents(conn):
    return conn.execute(
        "SELECT i.*, mv.plate, mv.brand_model, md.name AS driver_name "
        "FROM incidents i "
        "LEFT JOIN master_vehicles mv ON mv.id = i.vehicle_id "
        "LEFT JOIN master_drivers md ON md.id = i.driver_id "
        "ORDER BY i.incident_date DESC, i.incident_time DESC, i.id DESC"
    ).fetchall()


def save_incident(conn, data, incident_id=None):
    incident_date = str(data.get("incident_date") or "").strip()
    if not incident_date:
        raise ValueError("Укажите дату происшествия.")
    kind = str(data.get("kind") or "ДТП").strip()
    if kind not in INCIDENT_KINDS:
        raise ValueError("Неизвестный вид происшествия.")
    status = str(data.get("status") or "открыто").strip()
    if status not in INCIDENT_STATUSES:
        raise ValueError("Неизвестный статус происшествия.")
    fields = (
        incident_date,
        str(data.get("incident_time") or "").strip(),
        data.get("vehicle_id") or None,
        data.get("driver_id") or None,
        kind,
        str(data.get("place") or "").strip(),
        str(data.get("circumstances") or "").strip(),
        str(data.get("damage") or "").strip(),
        str(data.get("victims") or "").strip(),
        str(data.get("claim") or "").strip(),
        str(data.get("measures") or "").strip(),
        status,
        str(data.get("notes") or "").strip(),
    )
    with core_db.transaction(conn):
        if incident_id:
            conn.execute(
                "UPDATE incidents SET incident_date = ?, incident_time = ?, "
                "vehicle_id = ?, driver_id = ?, kind = ?, place = ?, "
                "circumstances = ?, damage = ?, victims = ?, claim = ?, "
                "measures = ?, status = ?, notes = ?, "
                "updated_at = datetime('now') WHERE id = ?",
                fields + (int(incident_id),),
            )
        else:
            conn.execute(
                "INSERT INTO incidents "
                "(incident_date, incident_time, vehicle_id, driver_id, kind, "
                " place, circumstances, damage, victims, claim, measures, "
                " status, notes) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                fields,
            )


def delete_incident(conn, incident_id):
    with core_db.transaction(conn):
        conn.execute("DELETE FROM incidents WHERE id = ?", (int(incident_id),))


__all__ = [
    "PRETRIP_ITEMS",
    "VEHICLE_DOC_KINDS",
    "DRIVER_DOC_KINDS",
    "SERVICE_STATUSES",
    "INCIDENT_KINDS",
    "INCIDENT_STATUSES",
    "PLAN_PRIORITY",
    "list_vehicles",
    "set_vehicle_glonass",
    "list_drivers",
    "list_norms",
    "save_norm",
    "delete_norm",
    "list_records",
    "save_record",
    "delete_record",
    "list_attachments",
    "add_attachment",
    "get_attachment",
    "delete_attachment",
    "maintenance_plan",
    "list_pretrip",
    "save_pretrip",
    "delete_pretrip",
    "list_medical",
    "save_medical",
    "delete_medical",
    "document_kinds",
    "list_documents",
    "save_document",
    "delete_document",
    "list_incidents",
    "save_incident",
    "delete_incident",
]
