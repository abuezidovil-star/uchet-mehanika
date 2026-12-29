# -*- coding: utf-8 -*-
"""Смены водителей и контроль режима труда и отдыха."""

import datetime

from core import db as core_db


MAX_DRIVING_HOURS = 9.0
CRITICAL_DRIVING_HOURS = 10.0
MIN_REST_HOURS = 9.0
MAX_WEEK_DRIVING_HOURS = 56.0
MIN_WEEKLY_REST_HOURS = 42.0


def list_shifts(conn):
    return conn.execute(
        "SELECT s.*, d.name AS driver_name "
        "FROM driver_shifts s "
        "JOIN master_drivers d ON d.id = s.driver_id "
        "ORDER BY s.shift_date DESC, s.id DESC"
    ).fetchall()


def shift_issues(shift):
    """Замечания по смене: превышение вождения и недостаток отдыха."""
    issues = []
    driving = float(shift["driving_hours"] or 0)
    rest = float(shift["rest_hours"] or 0)
    if driving > CRITICAL_DRIVING_HOURS:
        issues.append(
            "вождение %.1f ч (больше %.0f ч)"
            % (driving, CRITICAL_DRIVING_HOURS)
        )
    elif driving > MAX_DRIVING_HOURS:
        issues.append(
            "вождение %.1f ч (больше %.0f ч)" % (driving, MAX_DRIVING_HOURS)
        )
    if 0 < rest < MIN_REST_HOURS:
        issues.append(
            "отдых %.1f ч (меньше %.0f ч)" % (rest, MIN_REST_HOURS)
        )
    try:
        weekly_rest = float(shift["weekly_rest_hours"] or 0)
    except (KeyError, IndexError, TypeError):
        weekly_rest = 0.0
    if 0 < weekly_rest < MIN_WEEKLY_REST_HOURS:
        issues.append(
            "недельный отдых %.1f ч (меньше %.0f ч)"
            % (weekly_rest, MIN_WEEKLY_REST_HOURS)
        )
    return issues


def week_key(value):
    """ISO-неделя в виде ``2026-W48``."""
    try:
        day = datetime.date.fromisoformat(str(value)[:10])
    except ValueError:
        return str(value or "")
    year, week, _weekday = day.isocalendar()
    return "%04d-W%02d" % (year, week)


def weekly_summary(conn):
    """Сводка по водителю и ISO-неделе: вождение, отдых и нарушения."""
    groups = {}
    for row in list_shifts(conn):
        key = (int(row["driver_id"]), week_key(row["shift_date"]))
        group = groups.setdefault(
            key,
            {
                "driver_id": int(row["driver_id"]),
                "driver_name": row["driver_name"] or "",
                "week": key[1],
                "shifts": 0,
                "driving_hours": 0.0,
                "rest_hours": 0.0,
                "weekly_rest_hours": 0.0,
            },
        )
        group["shifts"] += 1
        group["driving_hours"] += float(row["driving_hours"] or 0)
        group["rest_hours"] += float(row["rest_hours"] or 0)
        value = float(row["weekly_rest_hours"] or 0)
        if value > 0 and (
            group["weekly_rest_hours"] == 0
            or value < group["weekly_rest_hours"]
        ):
            group["weekly_rest_hours"] = value
    result = []
    for group in groups.values():
        issues = []
        if group["driving_hours"] > MAX_WEEK_DRIVING_HOURS:
            issues.append(
                "за неделю вождение %.1f ч (больше %.0f ч)"
                % (group["driving_hours"], MAX_WEEK_DRIVING_HOURS)
            )
        if (
            0 < group["weekly_rest_hours"] < MIN_WEEKLY_REST_HOURS
        ):
            issues.append(
                "недельный отдых %.1f ч (меньше %.0f ч)"
                % (group["weekly_rest_hours"], MIN_WEEKLY_REST_HOURS)
            )
        group["issues"] = issues
        result.append(group)
    result.sort(key=lambda item: (item["week"], item["driver_name"]), reverse=True)
    return result


def weekly_issues_map(conn):
    """Замечания по неделе: ``(driver_id, week) -> [строки]``."""
    result = {}
    for item in weekly_summary(conn):
        if item["issues"]:
            result[(item["driver_id"], item["week"])] = item["issues"]
    return result


def save_shift(conn, data, shift_id=None):
    shift_date = str(data.get("shift_date") or "").strip()
    driver_id = data.get("driver_id")
    if not shift_date:
        raise ValueError("Укажите дату смены.")
    if not driver_id:
        raise ValueError("Не выбран водитель.")
    driving = float(data.get("driving_hours") or 0)
    rest = float(data.get("rest_hours") or 0)
    weekly_rest = float(data.get("weekly_rest_hours") or 0)
    if driving < 0 or rest < 0 or weekly_rest < 0:
        raise ValueError("Часы не могут быть отрицательными.")
    fields = (
        shift_date,
        int(driver_id),
        str(data.get("waybill_no") or "").strip(),
        str(data.get("shift_start") or "").strip(),
        str(data.get("shift_end") or "").strip(),
        driving,
        rest,
        weekly_rest,
        str(data.get("report_no") or "").strip(),
        str(data.get("source") or "ручной").strip() or "ручной",
        str(data.get("notes") or "").strip(),
    )
    with core_db.transaction(conn):
        if shift_id:
            conn.execute(
                "UPDATE driver_shifts SET shift_date = ?, driver_id = ?, "
                "waybill_no = ?, shift_start = ?, shift_end = ?, "
                "driving_hours = ?, rest_hours = ?, weekly_rest_hours = ?, "
                "report_no = ?, source = ?, notes = ?, "
                "updated_at = datetime('now') WHERE id = ?",
                fields + (int(shift_id),),
            )
        else:
            conn.execute(
                "INSERT INTO driver_shifts "
                "(shift_date, driver_id, waybill_no, shift_start, shift_end, "
                " driving_hours, rest_hours, weekly_rest_hours, report_no, "
                " source, notes) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                fields,
            )


def delete_shift(conn, shift_id):
    with core_db.transaction(conn):
        conn.execute("DELETE FROM driver_shifts WHERE id = ?", (int(shift_id),))


def shift_map(conn):
    """Последняя смена по ключу (водитель, дата)."""
    result = {}
    for row in list_shifts(conn):
        key = (int(row["driver_id"]), str(row["shift_date"]))
        result.setdefault(key, row)
    return result


__all__ = [
    "MAX_DRIVING_HOURS",
    "CRITICAL_DRIVING_HOURS",
    "MIN_REST_HOURS",
    "MAX_WEEK_DRIVING_HOURS",
    "MIN_WEEKLY_REST_HOURS",
    "week_key",
    "weekly_summary",
    "weekly_issues_map",
    "list_shifts",
    "shift_issues",
    "save_shift",
    "delete_shift",
    "shift_map",
]
