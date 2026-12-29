# -*- coding: utf-8 -*-
"""Увязка ТО и выпуска с выработкой шин и возрастом АКБ."""

import datetime


def _date(value):
    if not value:
        return None
    try:
        return datetime.date.fromisoformat(str(value)[:10])
    except ValueError:
        return None


def _current_odometer(conn, vehicle_id):
    row = conn.execute(
        "SELECT odometer_current FROM master_vehicles WHERE id = ?",
        (int(vehicle_id),),
    ).fetchone()
    return int(row["odometer_current"] or 0) if row is not None else 0


def mounted_tires(conn, vehicle_id):
    """Установленные шины с пробегом и процентом выработки."""
    current = _current_odometer(conn, vehicle_id)
    rows = conn.execute(
        """
        SELECT t.id, t.unique_code, t.size, t.model, t.warranty_km,
               ti.install_date, ti.install_odometer
        FROM tire_installations ti
        JOIN tire_tires t ON t.id = ti.tire_id
        WHERE ti.vehicle_id = ?
          AND ti.remove_date IS NULL
          AND t.status = 'на машине'
        ORDER BY ti.id
        """,
        (int(vehicle_id),),
    ).fetchall()
    result = []
    for row in rows:
        install_odometer = int(row["install_odometer"] or 0)
        used = max(0, current - install_odometer)
        warranty = int(row["warranty_km"] or 0)
        percent = round(used / warranty * 100, 1) if warranty > 0 else 0.0
        result.append(
            {
                "id": int(row["id"]),
                "unique_code": row["unique_code"],
                "size": row["size"] or "",
                "model": row["model"] or "",
                "install_date": row["install_date"] or "",
                "install_odometer": install_odometer,
                "used_km": used,
                "warranty_km": warranty,
                "wear_percent": percent,
            }
        )
    return result


def mounted_batteries(conn, vehicle_id):
    """Установленные АКБ с возрастом."""
    rows = conn.execute(
        """
        SELECT b.id, b.unique_code, b.brand, b.model, b.purchase_date,
               bi.install_date
        FROM tire_battery_installations bi
        JOIN tire_batteries b ON b.id = bi.battery_id
        WHERE bi.vehicle_id = ?
          AND bi.remove_date IS NULL
          AND b.status = 'на машине'
        ORDER BY bi.id
        """,
        (int(vehicle_id),),
    ).fetchall()
    today = datetime.date.today()
    result = []
    for row in rows:
        start = _date(row["install_date"]) or _date(row["purchase_date"])
        age = round((today - start).days / 365.25, 1) if start else None
        result.append(
            {
                "id": int(row["id"]),
                "unique_code": row["unique_code"],
                "brand": row["brand"] or "",
                "model": row["model"] or "",
                "purchase_date": row["purchase_date"] or "",
                "install_date": row["install_date"] or "",
                "age_years": age,
            }
        )
    return result


def vehicle_wear_issues(conn, vehicle_id):
    """Замечания по шинам/АКБ: список (уровень, текст)."""
    issues = []
    tires = mounted_tires(conn, vehicle_id)
    if tires:
        worst = max(tires, key=lambda item: item["wear_percent"])
        count = sum(
            1 for item in tires if item["wear_percent"] >= 80
        )
        if worst["wear_percent"] >= 100:
            issues.append(
                (
                    "critical",
                    "шины: износ %d%% (%d шт.)"
                    % (round(worst["wear_percent"]), count or 1),
                )
            )
        elif worst["wear_percent"] >= 80:
            issues.append(
                (
                    "warning",
                    "шины: износ %d%%" % round(worst["wear_percent"]),
                )
            )
    batteries = mounted_batteries(conn, vehicle_id)
    ages = [
        item["age_years"]
        for item in batteries
        if item["age_years"] is not None
    ]
    if ages:
        worst_age = max(ages)
        if worst_age >= 4.0:
            issues.append(
                (
                    "warning",
                    "АКБ: возраст %.1f г." % worst_age,
                )
            )
        elif worst_age >= 3.5:
            issues.append(
                (
                    "warning",
                    "АКБ: возраст %.1f г." % worst_age,
                )
            )
    return issues


def fleet_wear_issues(conn):
    """Замечания по шинам/АКБ для машин, у которых есть установленные ТМЦ."""
    vehicle_ids = set()
    for table, column in (
        ("tire_installations", "vehicle_id"),
        ("tire_battery_installations", "vehicle_id"),
    ):
        for row in conn.execute(
            "SELECT DISTINCT %s FROM %s "
            "WHERE remove_date IS NULL" % (column, table)
        ):
            vehicle_ids.add(int(row[0]))
    result = {}
    for vehicle_id in sorted(vehicle_ids):
        issues = vehicle_wear_issues(conn, vehicle_id)
        if issues:
            result[vehicle_id] = issues
    return result


__all__ = [
    "mounted_tires",
    "mounted_batteries",
    "vehicle_wear_issues",
    "fleet_wear_issues",
]
