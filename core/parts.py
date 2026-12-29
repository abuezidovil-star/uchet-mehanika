# -*- coding: utf-8 -*-
"""Склад запчастей: остатки, приход, расход и привязка к ремонтам."""

from core import db as core_db


KINDS = ("приход", "расход", "списание")
UNITS = ("шт", "л", "кг", "компл", "м", "руб")


def list_parts(conn):
    rows = conn.execute(
        """
        SELECT p.*,
               COALESCE(SUM(
                   CASE WHEN m.kind = 'приход' THEN m.qty ELSE -m.qty END
               ), 0) AS stock
        FROM parts p
        LEFT JOIN part_movements m ON m.part_id = p.id
        GROUP BY p.id
        ORDER BY p.name, p.id
        """
    ).fetchall()
    result = []
    for row in rows:
        item = dict(row)
        item["stock"] = round(float(row["stock"] or 0), 3)
        item["low"] = (
            float(row["min_qty"] or 0) > 0
            and item["stock"] < float(row["min_qty"] or 0)
        )
        result.append(item)
    return result


def get_part(conn, part_id):
    row = conn.execute(
        "SELECT * FROM parts WHERE id = ?", (int(part_id),)
    ).fetchone()
    return dict(row) if row is not None else None


def save_part(conn, data, part_id=None):
    name = str(data.get("name") or "").strip()
    if not name:
        raise ValueError("Укажите наименование запчасти.")
    min_qty = float(data.get("min_qty") or 0)
    price = float(data.get("price") or 0)
    if min_qty < 0 or price < 0:
        raise ValueError("Минимум и цена не могут быть отрицательными.")
    fields = (
        str(data.get("code") or "").strip(),
        name,
        str(data.get("unit") or "шт").strip() or "шт",
        min_qty,
        price,
        str(data.get("notes") or "").strip(),
    )
    with core_db.transaction(conn):
        if part_id:
            conn.execute(
                "UPDATE parts SET code = ?, name = ?, unit = ?, min_qty = ?, "
                "price = ?, notes = ?, updated_at = datetime('now') "
                "WHERE id = ?",
                fields + (int(part_id),),
            )
        else:
            conn.execute(
                "INSERT INTO parts (code, name, unit, min_qty, price, notes) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                fields,
            )


def delete_part(conn, part_id):
    used = conn.execute(
        "SELECT COUNT(*) FROM part_movements WHERE part_id = ?",
        (int(part_id),),
    ).fetchone()[0]
    if used:
        raise ValueError(
            "Нельзя удалить запчасть: по ней есть движения (%d)." % used
        )
    with core_db.transaction(conn):
        conn.execute("DELETE FROM parts WHERE id = ?", (int(part_id),))


def stock_for_part(conn, part_id):
    row = conn.execute(
        """
        SELECT COALESCE(SUM(
                   CASE WHEN kind = 'приход' THEN qty ELSE -qty END
               ), 0) AS stock
        FROM part_movements WHERE part_id = ?
        """,
        (int(part_id),),
    ).fetchone()
    return round(float(row["stock"] or 0), 3)


def list_movements(conn):
    return conn.execute(
        """
        SELECT m.*, p.name AS part_name, p.unit AS part_unit,
               mv.plate, r.service_type AS record_type,
               r.record_date AS record_date
        FROM part_movements m
        JOIN parts p ON p.id = m.part_id
        LEFT JOIN master_vehicles mv ON mv.id = m.vehicle_id
        LEFT JOIN maintenance_records r
               ON r.id = m.maintenance_record_id
        ORDER BY m.movement_date DESC, m.id DESC
        """
    ).fetchall()


def save_movement(conn, data):
    part_id = data.get("part_id")
    movement_date = str(data.get("movement_date") or "").strip()
    kind = str(data.get("kind") or "расход").strip()
    if not part_id:
        raise ValueError("Выберите запчасть.")
    if not movement_date:
        raise ValueError("Укажите дату движения.")
    if kind not in KINDS:
        raise ValueError("Неизвестный вид движения.")
    qty = float(data.get("qty") or 0)
    if qty <= 0:
        raise ValueError("Количество должно быть больше нуля.")
    price = float(data.get("price") or 0)
    if price < 0:
        raise ValueError("Цена не может быть отрицательной.")
    vehicle_id = data.get("vehicle_id") or None
    record_id = data.get("maintenance_record_id") or None
    if record_id is not None:
        record = conn.execute(
            "SELECT id, vehicle_id FROM maintenance_records WHERE id = ?",
            (int(record_id),),
        ).fetchone()
        if record is None:
            raise ValueError("Запись ремонта не найдена.")
        if vehicle_id is None:
            vehicle_id = record["vehicle_id"]
    if kind in ("расход", "списание"):
        available = stock_for_part(conn, part_id)
        if qty > available + 0.0001:
            raise ValueError(
                "Недостаточно на складе: остаток %.3f, нужно %.3f."
                % (available, qty)
            )
    with core_db.transaction(conn):
        conn.execute(
            "INSERT INTO part_movements "
            "(part_id, movement_date, kind, qty, price, vehicle_id, "
            " maintenance_record_id, document_no, notes) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (
                int(part_id),
                movement_date,
                kind,
                qty,
                price,
                vehicle_id,
                record_id,
                str(data.get("document_no") or "").strip(),
                str(data.get("notes") or "").strip(),
            ),
        )


def delete_movement(conn, movement_id):
    row = conn.execute(
        "SELECT * FROM part_movements WHERE id = ?", (int(movement_id),)
    ).fetchone()
    if row is None:
        return
    if row["kind"] == "приход":
        stock = stock_for_part(conn, row["part_id"])
        if stock - float(row["qty"]) < -0.0001:
            raise ValueError(
                "Нельзя удалить приход: остаток станет отрицательным."
            )
    with core_db.transaction(conn):
        conn.execute(
            "DELETE FROM part_movements WHERE id = ?", (int(movement_id),)
        )


def low_stock(conn):
    return [item for item in list_parts(conn) if item["low"]]


__all__ = [
    "KINDS",
    "UNITS",
    "list_parts",
    "get_part",
    "save_part",
    "delete_part",
    "stock_for_part",
    "list_movements",
    "save_movement",
    "delete_movement",
    "low_stock",
]
