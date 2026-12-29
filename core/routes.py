# -*- coding: utf-8 -*-
"""Справочник путей и расчёт примерного километража путевых листов."""

import json
import re

from openpyxl import load_workbook

from core import db as core_db


def _clean(value):
    return str(value or "").strip()


def _number(value):
    text = str(value or "").strip().replace(" ", "").replace(",", ".")
    text = text.replace("–", "-").replace("—", "-")
    if not text:
        return None
    numbers = re.findall(r"\d+(?:\.\d+)?", text.replace("--", "-"))
    if not numbers:
        return None
    values = [float(item) for item in numbers]
    return sum(values) / len(values)


def _fmt(value):
    try:
        number = float(value)
    except (TypeError, ValueError):
        return ""
    if abs(number - round(number)) < 0.005:
        return str(int(round(number)))
    return ("%.1f" % number).replace(".", ",")


def list_routes(conn, vehicle_id=None, include_common=True):
    clauses = []
    params = []
    if vehicle_id is not None:
        if include_common:
            clauses.append("(r.vehicle_id = ? OR r.vehicle_id IS NULL)")
            params.append(int(vehicle_id))
        else:
            clauses.append("r.vehicle_id = ?")
            params.append(int(vehicle_id))
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return conn.execute(
        """
        SELECT r.*, mv.plate
        FROM route_library r
        LEFT JOIN master_vehicles mv ON mv.id = r.vehicle_id
        %s
        ORDER BY mv.plate IS NULL, mv.plate, r.from_point, r.to_point, r.id
        """
        % where,
        params,
    ).fetchall()


def save_route(conn, data, route_id=None):
    from_point = _clean(data.get("from_point"))
    to_point = _clean(data.get("to_point"))
    distance = _number(data.get("distance_km"))
    if not from_point or not to_point:
        raise ValueError("Укажите пункт отправления и назначения.")
    if distance is None or distance <= 0:
        raise ValueError("Укажите расстояние в километрах.")
    vehicle_id = data.get("vehicle_id") or None
    fields = (
        vehicle_id,
        from_point,
        to_point,
        distance,
        _clean(data.get("distance_text")) or _fmt(distance),
        _clean(data.get("notes")),
    )
    with core_db.transaction(conn):
        if route_id:
            conn.execute(
                "UPDATE route_library SET vehicle_id = ?, from_point = ?, "
                "to_point = ?, distance_km = ?, distance_text = ?, "
                "notes = ?, updated_at = datetime('now') WHERE id = ?",
                fields + (int(route_id),),
            )
        else:
            conn.execute(
                "INSERT INTO route_library "
                "(vehicle_id, from_point, to_point, distance_km, "
                " distance_text, notes) VALUES (?, ?, ?, ?, ?, ?)",
                fields,
            )


def delete_route(conn, route_id):
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM route_library WHERE id = ?", (int(route_id),)
        )


def _vehicle_ids_for_code(conn, code):
    digits = re.sub(r"\D", "", str(code or ""))
    if not digits:
        return []
    result = []
    for row in conn.execute(
        "SELECT id, plate, plate_key FROM master_vehicles"
    ):
        plate_digits = re.sub(r"\D", "", str(row["plate"] or ""))
        if digits in plate_digits:
            result.append(int(row["id"]))
    return result


def _parse_sheet(rows):
    """Разобрать лист вида «Лист4»: A — код ТС или пункт, B — пункт, D — км."""
    routes = []
    vehicles = []
    for row in rows:
        a = _clean(row[0] if len(row) > 0 else "")
        b = _clean(row[1] if len(row) > 1 else "")
        d = row[3] if len(row) > 3 else None
        if not a:
            continue
        if re.fullmatch(r"[\d\s.,]+", a) and re.search(r"\d", a):
            codes = re.findall(r"\d+", a)
            if codes:
                vehicles = codes
                continue
        if not b or d in (None, ""):
            continue
        distance = _number(d)
        if distance is None or distance <= 0:
            continue
        routes.append(
            {
                "codes": list(vehicles),
                "from_point": a,
                "to_point": b,
                "distance_km": distance,
                "distance_text": _clean(d),
            }
        )
    return routes


def import_routes(conn, path):
    workbook = load_workbook(path, data_only=True)
    imported = skipped = 0
    errors = []
    try:
        for sheet_name in workbook.sheetnames:
            sheet = workbook[sheet_name]
            rows = [list(row) for row in sheet.iter_rows(values_only=True)]
            parsed = _parse_sheet(rows)
            if not parsed or not any(item["codes"] for item in parsed):
                continue
            for item in parsed:
                vehicle_ids = []
                for code in item["codes"]:
                    vehicle_ids.extend(
                        _vehicle_ids_for_code(conn, code)
                    )
                if not vehicle_ids:
                    skipped += 1
                    errors.append(
                        "Лист «%s»: ТС с кодом %s не найдено."
                        % (sheet_name, ", ".join(item["codes"]))
                    )
                    continue
                for vehicle_id in sorted(set(vehicle_ids)):
                    exists = conn.execute(
                        "SELECT id FROM route_library "
                        "WHERE vehicle_id = ? AND from_point = ? "
                        "AND to_point = ? AND ABS(distance_km - ?) < 0.01",
                        (
                            vehicle_id,
                            item["from_point"],
                            item["to_point"],
                            item["distance_km"],
                        ),
                    ).fetchone()
                    if exists is not None:
                        skipped += 1
                        continue
                    save_route(
                        conn,
                        {
                            "vehicle_id": vehicle_id,
                            "from_point": item["from_point"],
                            "to_point": item["to_point"],
                            "distance_km": item["distance_km"],
                            "distance_text": item["distance_text"],
                            "notes": "Импорт из %s / %s"
                            % (path.rsplit("\\", 1)[-1], sheet_name),
                        },
                    )
                    imported += 1
    finally:
        workbook.close()
    return {
        "imported": imported,
        "skipped": skipped,
        "errors": errors,
    }


def _learning_plan(conn, vehicle_id, target):
    if vehicle_id is None:
        return None
    tolerance = max(2.0, target * 0.05)
    candidates = []
    for row in conn.execute(
        "SELECT * FROM route_learning WHERE vehicle_id = ?",
        (int(vehicle_id),),
    ):
        try:
            saved_mileage = float(row["mileage"] or 0)
        except (TypeError, ValueError):
            continue
        delta = abs(saved_mileage - target)
        if delta > tolerance + 0.001:
            continue
        key = (
            0 if delta <= 0.05 else 1,
            0 if row["source"] == "correction" else 1,
            delta,
            -int(row["uses"] or 0),
            -int(row["id"] or 0),
        )
        candidates.append((key, row))
    if not candidates:
        return None
    row = min(candidates, key=lambda item: item[0])[1]
    try:
        legs = json.loads(row["route_legs_json"] or "[]")
    except (TypeError, ValueError, json.JSONDecodeError):
        legs = []
    plan = None
    if legs:
        plan = build_plan(legs, target)
    if plan is None:
        route = _clean(row["route"])
        route_km = row["route_km"]
        if not route or route_km is None:
            return None
        diff = float(route_km) - target
        plan = {
            "route": route,
            "route_km": round(float(route_km), 2),
            "route_calc": "%s км; ежедневник %s км; разница %s км"
            % (
                _fmt(route_km),
                _fmt(target),
                ("+" if diff > 0 else "") + _fmt(diff),
            ),
            "legs": [],
            "difference": round(diff, 2),
            "approximate": abs(diff) > max(1.0, target * 0.03),
        }
    plan.update(
        {
            "learned": True,
            "source": row["source"],
            "uses": int(row["uses"] or 0),
            "learned_mileage": float(row["mileage"]),
        }
    )
    return plan


def suggest(conn, vehicle_id, mileage, use_learning=True):
    """Подобрать набор маршрутов, ближайший к пробегу ежедневника."""
    try:
        target = float(mileage or 0)
    except (TypeError, ValueError):
        return None
    if target <= 0:
        return None
    if use_learning:
        learned = _learning_plan(conn, vehicle_id, target)
        if learned is not None:
            return learned
    rows = list_routes(conn, vehicle_id=vehicle_id, include_common=True)
    routes = []
    seen = set()
    for row in rows:
        key = (
            _clean(row["from_point"]),
            _clean(row["to_point"]),
            round(float(row["distance_km"] or 0), 2),
        )
        if key in seen or key[2] <= 0:
            continue
        seen.add(key)
        routes.append(
            {
                "route_id": int(row["id"]),
                "from": key[0],
                "to": key[1],
                "km": key[2],
                "vehicle_id": row["vehicle_id"],
            }
        )
    if not routes:
        return None
    routes.sort(key=lambda item: item["km"])
    if len(routes) > 10:
        routes = [
            item for item in routes if item["km"] <= target * 1.35
        ][:10] or routes[:10]
    if not routes:
        return None
    best = {"diff": None, "legs": None, "total": 0.0}
    counts = [0] * len(routes)

    def walk(index, total, legs):
        if total > target * 1.6 and best["diff"] is not None:
            return
        if index == len(routes):
            if legs == 0:
                return
            diff = abs(total - target)
            current = (
                diff,
                legs,
                -total,
                list(counts),
            )
            if best["diff"] is None or current[:3] < (
                best["diff"],
                best["legs"],
                -best["total"],
            ):
                best.update(
                    {
                        "diff": diff,
                        "legs": legs,
                        "total": total,
                        "counts": list(counts),
                    }
                )
            return
        for count in (0, 1, 2):
            counts[index] = count
            walk(
                index + 1,
                total + routes[index]["km"] * count,
                legs + count,
            )
        counts[index] = 0

    walk(0, 0.0, 0)
    if best["diff"] is None:
        return None
    tolerance = max(3.0, target * 0.25)
    if best["diff"] > tolerance:
        return None
    selected = []
    for route, count in zip(routes, best["counts"]):
        if not count:
            continue
        selected.append(
            {
                "route_id": route["route_id"],
                "from": route["from"],
                "to": route["to"],
                "km": route["km"],
                "count": count,
            }
        )
    plan = build_plan(selected, target)
    if plan is not None:
        plan.update(
            {"learned": False, "source": "", "uses": 0}
        )
    return plan


def build_plan(selected, target):
    """Собрать текст маршрута, сумму и расшифровку расчёта из выбранных ног."""
    target = float(target or 0)
    selected = [
        item for item in (selected or []) if int(item.get("count") or 0) > 0
    ]
    if not selected:
        return None
    parts = []
    calculation = []
    total = 0.0
    for route in selected:
        count = int(route.get("count") or 0)
        km = float(route.get("km") or 0)
        total += km * count
        if count == 1:
            parts.append("%s → %s" % (route["from"], route["to"]))
            calculation.append(_fmt(km))
        elif count == 2:
            parts.append(
                "%s → %s → %s"
                % (route["from"], route["to"], route["from"])
            )
            calculation.append("%s × 2" % _fmt(km))
        else:
            parts.append(
                "%s → %s (×%d)" % (route["from"], route["to"], count)
            )
            calculation.append("%s × %d" % (_fmt(km), count))
    calc = "%s = %s км; ежедневник %s км; разница %s км" % (
        " + ".join(calculation),
        _fmt(total),
        _fmt(target),
        ("+" if total - target > 0 else "") + _fmt(total - target),
    )
    return {
        "route": "; ".join(parts),
        "route_km": round(total, 2),
        "route_calc": calc,
        "legs": selected,
        "difference": round(total - target, 2),
        "approximate": (
            target > 0 and abs(total - target) > max(1.0, target * 0.03)
        ),
    }


def save_plan(conn, vehicle_id, date, route, route_km, route_calc, legs):
    with core_db.transaction(conn):
        conn.execute(
            """
            INSERT INTO waybill_forms
                (vehicle_id, form_date, route, route_km, route_calc,
                 route_legs_json, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, datetime('now'))
            ON CONFLICT(vehicle_id, form_date) DO UPDATE SET
                route = excluded.route,
                route_km = excluded.route_km,
                route_calc = excluded.route_calc,
                route_legs_json = excluded.route_legs_json,
                updated_at = datetime('now')
            """,
            (
                int(vehicle_id),
                str(date),
                _clean(route),
                route_km,
                _clean(route_calc),
                json.dumps(legs or [], ensure_ascii=False),
            ),
        )


def learn_plan(conn, vehicle_id, mileage, plan, source="accepted"):
    """Запомнить подтверждённый/исправленный маршрут для этого пробега."""
    if vehicle_id is None or not plan:
        return None
    try:
        target = round(float(mileage or 0), 1)
    except (TypeError, ValueError):
        return None
    if target <= 0:
        return None
    route = _clean(plan.get("route"))
    if not route:
        return None
    route_km = plan.get("route_km")
    route_calc = _clean(plan.get("route_calc"))
    legs = plan.get("legs") or []
    source = "correction" if source == "correction" else "accepted"
    existing = conn.execute(
        "SELECT * FROM route_learning WHERE vehicle_id = ? AND mileage = ?",
        (int(vehicle_id), target),
    ).fetchone()
    with core_db.transaction(conn):
        if existing is not None:
            same = (
                _clean(existing["route"]) == route
                and abs(
                    float(existing["route_km"] or 0) - float(route_km or 0)
                )
                < 0.01
            )
            final_source = (
                "correction"
                if source == "correction"
                or (same and existing["source"] == "correction")
                else "accepted"
            )
            conn.execute(
                "UPDATE route_learning SET route = ?, route_km = ?, "
                "route_calc = ?, route_legs_json = ?, source = ?, "
                "uses = ?, updated_at = datetime('now') WHERE id = ?",
                (
                    route,
                    route_km,
                    route_calc,
                    json.dumps(legs, ensure_ascii=False),
                    final_source,
                    int(existing["uses"] or 0) + 1 if same else 1,
                    int(existing["id"]),
                ),
            )
            return int(existing["id"])
        cursor = conn.execute(
            "INSERT INTO route_learning "
            "(vehicle_id, mileage, route, route_km, route_calc, "
            " route_legs_json, source, uses) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, 1)",
            (
                int(vehicle_id),
                target,
                route,
                route_km,
                route_calc,
                json.dumps(legs, ensure_ascii=False),
                source,
            ),
        )
        return int(cursor.lastrowid)


def list_learning(conn, vehicle_id=None):
    clauses = []
    params = []
    if vehicle_id is not None:
        clauses.append("l.vehicle_id = ?")
        params.append(int(vehicle_id))
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return conn.execute(
        """
        SELECT l.*, mv.plate
        FROM route_learning l
        LEFT JOIN master_vehicles mv ON mv.id = l.vehicle_id
        %s
        ORDER BY l.updated_at DESC, l.id DESC
        """
        % where,
        params,
    ).fetchall()


def delete_learning(conn, learning_id):
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM route_learning WHERE id = ?", (int(learning_id),)
        )


def clear_learning(conn, vehicle_id=None):
    with core_db.transaction(conn):
        if vehicle_id is None:
            conn.execute("DELETE FROM route_learning")
        else:
            conn.execute(
                "DELETE FROM route_learning WHERE vehicle_id = ?",
                (int(vehicle_id),),
            )


__all__ = [
    "list_routes",
    "save_route",
    "delete_route",
    "import_routes",
    "suggest",
    "build_plan",
    "save_plan",
    "learn_plan",
    "list_learning",
    "delete_learning",
    "clear_learning",
]
