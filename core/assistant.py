# -*- coding: utf-8 -*-
"""Офлайн-сводка и подсказки по данным программы."""

from __future__ import annotations

import datetime
import re

from core import control, glonass, parts, shifts, vehicle_wear, waybills
from core import daily_store as store


def _month_label(row):
    return store.month_label(int(row["year"]), int(row["month"]))


def _display_date(value):
    if not value:
        return ""
    try:
        return datetime.date.fromisoformat(value).strftime("%d.%m.%Y")
    except (TypeError, ValueError):
        return str(value)


def collect(conn, today=None):
    # type: (object, object) -> dict
    """Собрать показатели для вкладки «Помощник»."""
    del today
    vehicles = store.list_daily_vehicles(conn)
    months = [dict(row) for row in store.list_months(conn)]
    latest = months[-1] if months else None
    open_months = [
        _month_label(row) for row in months if row.get("status") != "closed"
    ]

    registry = conn.execute(
        "SELECT COUNT(*) AS n FROM master_vehicle_registry "
        "WHERE in_appendix16 = 1"
    ).fetchone()
    drivers = conn.execute(
        "SELECT COUNT(*) AS n FROM master_drivers"
    ).fetchone()
    links = conn.execute(
        "SELECT COUNT(*) AS n FROM master_driver_vehicles "
        "WHERE source = 'E' AND active = 1"
    ).fetchone()
    source_row = conn.execute(
        "SELECT source_file FROM master_vehicle_registry "
        "WHERE in_appendix16 = 1 ORDER BY source_row DESC LIMIT 1"
    ).fetchone()
    vehicle_rows = conn.execute(
        """
        SELECT mv.plate, mv.brand_model,
               COALESCE(GROUP_CONCAT(md.name, ', '), '') AS drivers
        FROM master_vehicles mv
        LEFT JOIN master_driver_vehicles mdv
               ON mdv.vehicle_id = mv.id AND mdv.active = 1 AND mdv.source = 'E'
        LEFT JOIN master_drivers md ON md.id = mdv.driver_id
        GROUP BY mv.id
        ORDER BY mv.plate
        """
    ).fetchall()

    filled_days = 0
    last_data_date = ""
    total_days = 0
    if latest is not None:
        year, month = int(latest["year"]), int(latest["month"])
        total_days = len(vehicles) * store.month_days(year, month)
        row = conn.execute(
            """
            SELECT COUNT(*) AS n,
                   MAX(CASE WHEN e.has_data = 1 THEN e.date ELSE NULL END) AS last_date
            FROM daily_entries e
            JOIN daily_months m ON m.id = e.month_id
            WHERE m.year = ? AND m.month = ? AND e.has_data = 1
            """,
            (year, month),
        ).fetchone()
        filled_days = int(row["n"] or 0)
        last_data_date = row["last_date"] or ""

    info = {
        "vehicles": vehicles,
        "vehicle_count": len(vehicles),
        "equipment_count": sum(
            1 for vehicle in vehicles if vehicle.get("is_equipment")
        ),
        "months": months,
        "latest": latest,
        "open_months": open_months,
        "filled_days": filled_days,
        "total_days": total_days,
        "last_data_date": last_data_date,
        "registry_vehicles": int(registry["n"] or 0),
        "driver_count": int(drivers["n"] or 0),
        "link_count": int(links["n"] or 0),
        "registry_source": source_row["source_file"] if source_row else "",
        "vehicles_with_drivers": [dict(row) for row in vehicle_rows],
    }
    info.update(_control_summary(conn))
    return info


def _control_summary(conn):
    """Показатели ТО, документов и выпуска для сводки и вопросов."""
    plan = control.maintenance_plan(conn)
    overdue = [item for item in plan if item["status"] == "просрочено"]
    soon = [item for item in plan if item["status"] == "скоро"]
    documents = control.list_documents(conn)
    expired = [item for item in documents if item["status"] == "просрочено"]
    docs_soon = [item for item in documents if item["status"] == "скоро"]
    records = control.list_records(conn)
    open_repairs = [
        item for item in records if item["status"] in ("заявка", "в работе")
    ]
    open_incidents = [
        item for item in control.list_incidents(conn) if item["status"] == "открыто"
    ]
    incidents_all = control.list_incidents(conn)
    vehicles = {
        int(row["id"]): row["plate"]
        for row in conn.execute("SELECT id, plate FROM master_vehicles")
    }
    wear = vehicle_wear.fleet_wear_issues(conn)
    wear_lines = []
    for vehicle_id, issues in wear.items():
        wear_lines.append(
            "%s: %s"
            % (
                vehicles.get(int(vehicle_id), "—"),
                "; ".join(text for _level, text in issues),
            )
        )
    shift_rows = shifts.list_shifts(conn)
    shift_violations = []
    for row in shift_rows:
        issues = shifts.shift_issues(row)
        if issues:
            shift_violations.append(
                "%s, %s: %s"
                % (
                    row["driver_name"],
                    _display_date(row["shift_date"]),
                    "; ".join(issues),
                )
            )
    for item in shifts.weekly_summary(conn):
        for issue in item["issues"]:
            if issue.startswith("за неделю"):
                shift_violations.append(
                    "%s, %s: %s"
                    % (item["driver_name"], item["week"], issue)
                )
    part_rows = parts.list_parts(conn)
    low_parts = [item for item in part_rows if item["low"]]
    glonass_status = glonass.connection_status(conn)
    glonass_rows = glonass.list_readings(conn)
    glonass_issue_rows = [row for row in glonass_rows if row["issues"]]
    months = waybills.available_months(conn)
    latest = months[0] if months else None
    waybill_rows = []
    if latest is not None:
        waybill_rows = waybills.list_waybills(
            conn, year=latest["year"], month=latest["month"]
        )
    ready = sum(1 for item in waybill_rows if item["readiness"] == "Готов")
    warnings = sum(
        1
        for item in waybill_rows
        if item["readiness"] == "Готов с замечаниями"
    )
    not_ready = sum(
        1 for item in waybill_rows if item["readiness"] == "Не готов"
    )
    released = sum(
        1 for item in waybill_rows if item.get("release_status") == "выпущен"
    )
    release_problems = sum(
        1 for item in waybill_rows if item.get("release_status") == "проблема"
    )
    return {
        "maintenance_total": len(plan),
        "repairs_total": len(records),
        "maintenance_overdue": len(overdue),
        "maintenance_soon": len(soon),
        "maintenance_overdue_list": [
            "%s — %s" % (item["plate"], item["service_type"])
            for item in overdue
        ],
        "documents_total": len(documents),
        "documents_expired": len(expired),
        "documents_soon": len(docs_soon),
        "documents_expired_list": [
            "%s: %s" % (item["entity_name"], item["kind"])
            for item in expired
        ],
        "open_repairs": len(open_repairs),
        "open_repairs_list": [
            "%s — %s (%s)"
            % (item["plate"], item["service_type"], item["status"])
            for item in open_repairs
        ],
        "open_incidents": len(open_incidents),
        "incidents_total": len(incidents_all),
        "open_incidents_list": [
            "%s — %s (%s)"
            % (
                item["plate"] or "без машины",
                item["kind"],
                _display_date(item["incident_date"]),
            )
            for item in open_incidents
        ],
        "wear_vehicles": len(wear),
        "wear_list": wear_lines,
        "shifts_total": len(shift_rows),
        "shift_violations": len(shift_violations),
        "shift_violations_list": shift_violations,
        "parts_total": len(part_rows),
        "parts_low": len(low_parts),
        "parts_low_list": [
            "%s: %.2f %s (минимум %.2f)"
            % (
                item["name"],
                item["stock"],
                item["unit"],
                item["min_qty"],
            )
            for item in low_parts
        ],
        "glonass_mode": glonass_status["mode_label"],
        "glonass_readings": glonass_status["readings"],
        "glonass_issues": len(glonass_issue_rows),
        "glonass_issue_list": [
            "%s, %s: %s"
            % (
                row["plate"],
                row["reading_date"],
                "; ".join(row["issues"]),
            )
            for row in glonass_issue_rows[:8]
        ],
        "waybill_month": latest["label"] if latest else "",
        "waybill_total": len(waybill_rows),
        "waybill_ready": ready,
        "waybill_warnings": warnings,
        "waybill_not_ready": not_ready,
        "waybill_released": released,
        "waybill_release_problems": release_problems,
        "waybill_attention": ready != len(waybill_rows),
    }


def summary_lines(info):
    # type: (dict) -> list
    lines = []
    latest = info.get("latest")
    if latest is None:
        lines.append("Ежедневник: данных пока нет.")
    else:
        status = "закрыт" if latest.get("status") == "closed" else "открыт"
        cars = info["vehicle_count"] - info["equipment_count"]
        lines.append(
            "Ежедневник: %s — %s."
            % (_month_label(latest), status)
        )
        lines.append(
            "Листов: %d (автомобилей %d, малой механизации %d); "
            "дней с данными: %d из %d%s."
            % (
                info["vehicle_count"],
                cars,
                info["equipment_count"],
                info["filled_days"],
                info["total_days"],
                (
                    "; последняя дата: %s"
                    % _display_date(info["last_data_date"])
                    if info.get("last_data_date")
                    else ""
                ),
            )
        )
        if info.get("open_months"):
            lines.append(
                "Незакрытых месяцев: %d (%s)."
                % (
                    len(info["open_months"]),
                    ", ".join(info["open_months"]),
                )
            )
    lines.append(
        "Реестр: машин %d, водителей %d, связок %d%s."
        % (
            info["registry_vehicles"],
            info["driver_count"],
            info["link_count"],
            (
                "; источник: %s" % info["registry_source"]
                if info.get("registry_source")
                else ""
            ),
        )
    )
    if info.get("report_status"):
        lines.append("Отчёты: %s." % info["report_status"])
    lines.append(
        "ТО: нормативов %d; просрочено %d; скоро %d."
        % (
            info.get("maintenance_total", 0),
            info.get("maintenance_overdue", 0),
            info.get("maintenance_soon", 0),
        )
    )
    lines.append(
        "Документы: просрочено %d; скоро %d."
        % (
            info.get("documents_expired", 0),
            info.get("documents_soon", 0),
        )
    )
    if info.get("open_incidents"):
        lines.append("ДТП/нарушения: открыто %d." % info["open_incidents"])
    if info.get("wear_vehicles"):
        lines.append("Шины/АКБ: замечания у %d машин." % info["wear_vehicles"])
    if info.get("shifts_total"):
        lines.append(
            "Смены/РТО: всего %d; с замечаниями %d."
            % (info["shifts_total"], info.get("shift_violations", 0))
        )
    if info.get("parts_total"):
        lines.append(
            "Склад запчастей: позиций %d; ниже минимума %d."
            % (info["parts_total"], info.get("parts_low", 0))
        )
    if info.get("glonass_readings"):
        lines.append(
            "ГЛОНАСС: %s; показаний %d; расхождений %d."
            % (
                info.get("glonass_mode", ""),
                info["glonass_readings"],
                info.get("glonass_issues", 0),
            )
        )
    if info.get("waybill_total"):
        lines.append(
            "Выпуск за %s: ПЛ %d; готово %d; с замечаниями %d; "
            "не готово %d; выпущено %d; проблем %d."
            % (
                info.get("waybill_month", ""),
                info.get("waybill_total", 0),
                info.get("waybill_ready", 0),
                info.get("waybill_warnings", 0),
                info.get("waybill_not_ready", 0),
                info.get("waybill_released", 0),
                info.get("waybill_release_problems", 0),
            )
        )
    return lines


def todo_lines(info):
    # type: (dict) -> list
    items = []
    latest = info.get("latest")
    if latest is None:
        items.append(
            "Загрузить готовый ежедневник или начать ввод в карточке машины."
        )
    elif latest.get("status") != "closed":
        items.append(
            "Заполнить и закрыть месяц %s." % _month_label(latest)
        )
    if not info.get("vehicle_count"):
        items.append("Загрузить ежедневник: листов машин пока нет.")
    if not info.get("registry_vehicles"):
        items.append(
            "Синхронизировать реестр с E: меню «Данные» → "
            "«Синхронизировать реестр с E:»."
        )
    if info.get("reports_need_attention"):
        items.append(
            "Проверить отчёты за %s." % info.get("reports_month", "месяц")
        )
    if info.get("maintenance_overdue"):
        items.append(
            "Закрыть просроченные ТО: %d."
            % info["maintenance_overdue"]
        )
    if info.get("documents_expired"):
        items.append(
            "Обновить просроченные документы: %d."
            % info["documents_expired"]
        )
    if info.get("open_repairs"):
        items.append(
            "Закрыть открытые ремонты: %d." % info["open_repairs"]
        )
    if info.get("open_incidents"):
        items.append(
            "Закрыть открытые ДТП/нарушения: %d." % info["open_incidents"]
        )
    if info.get("wear_vehicles"):
        items.append(
            "Проверить шины/АКБ: %d машин." % info["wear_vehicles"]
        )
    if info.get("shift_violations"):
        items.append(
            "Проверить режим труда/отдыха: %d смен."
            % info["shift_violations"]
        )
    if info.get("parts_low"):
        items.append(
            "Пополнить запчасти: %d позиций." % info["parts_low"]
        )
    if info.get("glonass_issues"):
        items.append(
            "Сверить ГЛОНАСС с ежедневником: %d расхождений."
            % info["glonass_issues"]
        )
    if info.get("waybill_not_ready"):
        items.append(
            "Проверить выпуск за %s: не готово %d."
            % (info.get("waybill_month", "месяц"), info["waybill_not_ready"])
        )
    if info.get("waybill_total") and (
        info.get("waybill_released", 0) < info["waybill_total"]
    ):
        items.append(
            "Выпустить путевые листы за %s: не выпущено %d."
            % (
                info.get("waybill_month", "месяц"),
                info["waybill_total"] - info.get("waybill_released", 0),
            )
        )
    if info.get("waybill_release_problems"):
        items.append(
            "Проблемы выпуска ПЛ: %d."
            % info["waybill_release_problems"]
        )
    if not items:
        items.append("Срочных действий нет.")
    return items


def _find_vehicle(question, info):
    q = question.lower()
    for vehicle in info.get("vehicles_with_drivers", []):
        digits = re.findall(r"\d+", vehicle.get("plate") or "")
        if digits and digits[0] in q:
            return vehicle
    return None


def _maintenance_answer(info):
    text = (
        "ТО: нормативов %d; просрочено %d; скоро %d."
        % (
            info.get("maintenance_total", 0),
            info.get("maintenance_overdue", 0),
            info.get("maintenance_soon", 0),
        )
    )
    overdue = info.get("maintenance_overdue_list") or []
    if overdue:
        text += "\nПросрочено: " + "; ".join(overdue[:8])
        if len(overdue) > 8:
            text += " и ещё %d." % (len(overdue) - 8)
    return text


def _documents_answer(info):
    text = (
        "Документы: всего %d; просрочено %d; скоро %d."
        % (
            info.get("documents_total", 0),
            info.get("documents_expired", 0),
            info.get("documents_soon", 0),
        )
    )
    expired = info.get("documents_expired_list") or []
    if expired:
        text += "\nПросрочено: " + "; ".join(expired[:8])
        if len(expired) > 8:
            text += " и ещё %d." % (len(expired) - 8)
    return text


def _waybill_answer(info):
    if not info.get("waybill_total"):
        return (
            "В ежедневнике пока нет путевых листов. Они появятся, когда "
            "в ежедневнике будет заполнен номер путевого листа."
        )
    return (
        "Выпуск за %s: ПЛ %d; готово %d; с замечаниями %d; не готово %d.\n"
        "Открыть: верхняя вкладка «ТО и контроль» → «Выпуск»."
        % (
            info.get("waybill_month", ""),
            info.get("waybill_total", 0),
            info.get("waybill_ready", 0),
            info.get("waybill_warnings", 0),
            info.get("waybill_not_ready", 0),
        )
    )


def _incident_answer(info):
    text = "Открытых ДТП/нарушений: %d." % info.get("open_incidents", 0)
    items = info.get("open_incidents_list") or []
    if items:
        text += "\n" + "; ".join(items[:8])
        if len(items) > 8:
            text += " и ещё %d." % (len(items) - 8)
    return text


def _wear_answer(info):
    if not info.get("wear_vehicles"):
        return "Замечаний по шинам и АКБ нет."
    lines = ["Шины/АКБ, требуют внимания: %d машин." % info["wear_vehicles"]]
    lines.extend((info.get("wear_list") or [])[:8])
    if len(info.get("wear_list") or []) > 8:
        lines.append("и ещё %d." % (len(info["wear_list"]) - 8))
    return "\n".join(lines)


def _shift_answer(info):
    text = (
        "Смен: %d; с замечаниями по режиму труда/отдыха: %d."
        % (
            info.get("shifts_total", 0),
            info.get("shift_violations", 0),
        )
    )
    items = info.get("shift_violations_list") or []
    if items:
        text += "\n" + "; ".join(items[:8])
        if len(items) > 8:
            text += " и ещё %d." % (len(items) - 8)
    return text


def _parts_answer(info):
    if not info.get("parts_total"):
        return (
            "Склад запчастей пока пуст. Добавьте позиции в разделе "
            "«Склад» → «Запчасти»."
        )
    text = (
        "Склад запчастей: позиций %d; ниже минимума %d."
        % (info.get("parts_total", 0), info.get("parts_low", 0))
    )
    items = info.get("parts_low_list") or []
    if items:
        text += "\n" + "; ".join(items[:8])
        if len(items) > 8:
            text += " и ещё %d." % (len(items) - 8)
    return text


def _glonass_answer(info):
    if not info.get("glonass_readings"):
        return (
            "Показаний ГЛОНАСС пока нет. Их можно внести в разделе "
            "«ТО и контроль» → «ГЛОНАСС» вручную или импортом из Excel."
        )
    text = (
        "ГЛОНАСС: режим «%s»; показаний %d; расхождений с ежедневником %d."
        % (
            info.get("glonass_mode", ""),
            info.get("glonass_readings", 0),
            info.get("glonass_issues", 0),
        )
    )
    items = info.get("glonass_issue_list") or []
    if items:
        text += "\n" + "; ".join(items)
    return text


def answer(info, question):
    # type: (dict, str) -> str
    q = (question or "").strip().lower().replace("ё", "е")
    if not q:
        return "Напишите вопрос. Например: «сколько машин?», «кто водитель А 123 ВС 77?»."
    if "что умеешь" in q or "помощь" in q:
        return (
            "Я работаю офлайн по данным программы.\n"
            "Спросите о ежедневнике, реестре, машине, Приложении № 16, "
            "отчётах, ТО, документах, выпуске или закрытии месяца.\n"
            "Например: «сколько машин?», «что просрочено?», "
            "«что с выпуском?», «смены», «кто водитель А 123 ВС 77?»."
        )
    if "просроч" in q or "замечан" in q or "не готов" in q:
        return "\n".join(
            [
                _maintenance_answer(info),
                _documents_answer(info),
                _waybill_answer(info),
            ]
        )
    if re.search(r"\bто\b", q) or "обслуж" in q:
        return _maintenance_answer(info)
    if "документ" in q or "осаго" in q or "медсправ" in q:
        return _documents_answer(info)
    if "выпуск" in q or "путев" in q:
        return _waybill_answer(info)
    if "дтп" in q or "нарушен" in q or "происшеств" in q:
        return _incident_answer(info)
    if (
        re.search(r"\bшин", q)
        or re.search(r"\bакб\b", q)
        or "аккумулятор" in q
    ):
        return _wear_answer(info)
    if (
        "смен" in q
        or "режим" in q
        or "отдых" in q
        or "рто" in q
    ):
        return _shift_answer(info)
    vehicle = _find_vehicle(question, info)
    if vehicle is not None:
        model = vehicle.get("brand_model") or ""
        drivers = vehicle.get("drivers") or ""
        return (
            "Машина %s%s.\nВодитель: %s."
            % (
                vehicle.get("plate") or "",
                " — " + model if model else "",
                drivers or "не указан в реестре",
            )
        )
    if "водител" in q:
        return (
            "В реестре водителей: %d; связок «водитель — машина»: %d."
            % (info["driver_count"], info["link_count"])
        )
    if "реестр" in q or "синхрониз" in q:
        if info["registry_vehicles"]:
            return (
                "Реестр загружен: машин %d, водителей %d. "
                "Обновить можно в меню «Данные» → "
                "«Синхронизировать реестр с E:»."
                % (info["registry_vehicles"], info["driver_count"])
            )
        return (
            "Реестр пока не загружен. Откройте меню «Данные» → "
            "«Синхронизировать реестр с E:»."
        )
    if "приложен" in q or "16" in q:
        return (
            "Приложение № 16 формируется по ежедневнику. "
            "Кнопка «Приложение № 16» есть в карточке машины, "
            "а также на вкладке «Ежедневник → Приложение № 16».\n"
            "В рабочий день — «1», в выходной с записью — «2», "
            "без записи — «ВЫХ», списанные машины — «С»."
        )
    if "отчет" in q or "отчёт" in q:
        if info.get("report_status"):
            return (
                "Отчёты: %s.\nПапка: %s"
                % (
                    info["report_status"],
                    info.get("reports_folder") or "",
                )
            )
        return (
            "Отчёты формируются при закрытии месяца. "
            "Папка: Документы\\Учёт механика\\Отчёты ГСМ\\<ГГГГ-ММ>."
        )
    if "закры" in q:
        latest = info.get("latest")
        if latest is None:
            return "Месяцев пока нет. Сначала загрузите ежедневник."
        status = "закрыт" if latest.get("status") == "closed" else "открыт"
        return (
            "Последний месяц: %s — %s. Закрыть месяц можно кнопкой "
            "«Закрыть месяц» в ежедневнике; после закрытия месяц "
            "блокируется, а остатки переносятся в следующий."
            % (_month_label(latest), status)
        )
    if "заполн" in q or "ежедневник" in q:
        return "\n".join(summary_lines(info))
    if "сколько" in q or "машин" in q or "авто" in q:
        return (
            "В ежедневнике листов: %d; автомобилей: %d, "
            "малой механизации: %d. В реестре машин: %d."
            % (
                info["vehicle_count"],
                info["vehicle_count"] - info["equipment_count"],
                info["equipment_count"],
                info["registry_vehicles"],
            )
        )
    if "склад" in q or "запчаст" in q:
        return _parts_answer(info)
    if "глонасс" in q or "glonass" in q or "спутник" in q:
        return _glonass_answer(info)
    return (
        "Не понял вопрос. Я работаю по данным программы: "
        "ежедневник, реестр, машины и водители, Приложение № 16, отчёты, "
        "склад, закрытие месяца. Напишите, например: "
        "«сколько машин?» или «помощь»."
    )
