"""Оборудование на складе: домкрат, насос и любые новые категории."""

from __future__ import annotations

import re
import sqlite3
from typing import Any, Iterable


def normalize_category(raw: str) -> str:
    text = (raw or "").strip().lower().replace("ё", "е")
    text = re.sub(r"\s+", " ", text)
    aliases = {
        "шина": "шины",
        "шины": "шины",
        "резина": "шины",
        "автошина": "шины",
        "акб": "акб",
        "аккумулятор": "акб",
        "батарея": "акб",
        "домкрат": "домкрат",
        "насос": "насос",
        "компрессор": "насос",
    }
    if text in aliases:
        return aliases[text]
    # «домкрат гидравлический» → домкрат
    for key, val in aliases.items():
        if text.startswith(key):
            return val
    return text or "прочее"


def category_prefix(category: str) -> str:
    cat = normalize_category(category)
    mapping = {
        "шины": "Ш",
        "акб": "АКБ",
        "домкрат": "ДМ",
        "насос": "НС",
    }
    if cat in mapping:
        return mapping[cat]
    # авто-префикс из первых букв категории
    letters = re.sub(r"[^a-zа-я0-9]", "", cat)
    return (letters[:3] or "ТМЦ").upper()


def next_equipment_code(conn: sqlite3.Connection, category: str) -> str:
    prefix = category_prefix(category)
    rows = conn.execute(
        "SELECT unique_code FROM equipment WHERE unique_code LIKE ?",
        (f"{prefix}-%",),
    ).fetchall()
    # также учитываем коды шин/акб при генерации, если категория совпадает
    if normalize_category(category) == "шины":
        rows = list(rows) + list(
            conn.execute(
                "SELECT unique_code FROM tires WHERE unique_code LIKE ?",
                (f"{prefix}-%",),
            ).fetchall()
        )
    if normalize_category(category) == "акб":
        rows = list(rows) + list(
            conn.execute(
                "SELECT unique_code FROM batteries WHERE unique_code LIKE ?",
                (f"{prefix}-%",),
            ).fetchall()
        )
    max_n = 0
    for row in rows:
        try:
            max_n = max(max_n, int(str(row["unique_code"]).split("-", 1)[1]))
        except (IndexError, ValueError):
            continue
    return f"{prefix}-{max_n + 1:03d}"


def list_equipment_categories(conn: sqlite3.Connection) -> list[str]:
    """Все категории на складе/в учёте: фиксированные + из БД."""
    base = ["шины", "акб", "домкрат", "насос"]
    rows = conn.execute(
        "SELECT DISTINCT category FROM equipment ORDER BY category"
    ).fetchall()
    extra = [normalize_category(r["category"]) for r in rows]
    seen: list[str] = []
    for c in base + extra:
        if c and c not in seen:
            seen.append(c)
    return seen


def list_equipment(
    conn: sqlite3.Connection,
    *,
    category: str = "",
    status: str = "",
    search: str = "",
) -> list[sqlite3.Row]:
    clauses: list[str] = []
    params: list[Any] = []
    if category:
        clauses.append("e.category = ?")
        params.append(normalize_category(category))
    if status:
        clauses.append("e.status = ?")
        params.append(status)
    if search.strip():
        q = f"%{search.strip()}%"
        clauses.append(
            "(e.unique_code LIKE ? OR IFNULL(e.name,'') LIKE ? "
            "OR IFNULL(e.brand,'') LIKE ? OR IFNULL(e.model,'') LIKE ? "
            "OR IFNULL(e.act_number,'') LIKE ?)"
        )
        params.extend([q, q, q, q, q])
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return conn.execute(
        f"""
        SELECT e.*, v.gos_number AS vehicle_gos, v.brand_model AS vehicle_name
        FROM equipment e
        LEFT JOIN vehicles v ON v.id = e.current_vehicle_id
        {where}
        ORDER BY e.category, e.unique_code
        """,
        params,
    ).fetchall()


def get_equipment(conn: sqlite3.Connection, equipment_id: int) -> sqlite3.Row | None:
    return conn.execute(
        "SELECT * FROM equipment WHERE id = ?", (equipment_id,)
    ).fetchone()


def save_equipment(conn: sqlite3.Connection, data: dict[str, Any]) -> int:
    category = normalize_category(str(data.get("category") or "прочее"))
    code = (data.get("unique_code") or "").strip() or next_equipment_code(conn, category)
    fields = (
        code,
        category,
        data.get("name") or "",
        data.get("brand") or "",
        data.get("model") or "",
        data.get("size") or "",
        data.get("season") or "",
        data.get("capacity_ah"),
        data.get("warranty_km"),
        data.get("price"),
        data.get("purchase_date") or "",
        data.get("act_number") or "",
        data.get("act_date") or "",
        data.get("notes") or "",
    )
    if data.get("id"):
        conn.execute(
            """
            UPDATE equipment SET
                unique_code=?, category=?, name=?, brand=?, model=?, size=?,
                season=?, capacity_ah=?, warranty_km=?, price=?, purchase_date=?,
                act_number=?, act_date=?, notes=?
            WHERE id=?
            """,
            (*fields, data["id"]),
        )
        return int(data["id"])
    cur = conn.execute(
        """
        INSERT INTO equipment (
            unique_code, category, name, brand, model, size, season,
            capacity_ah, warranty_km, status, price, purchase_date,
            act_number, act_date, notes
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'склад', ?, ?, ?, ?, ?)
        """,
        fields,
    )
    return int(cur.lastrowid)


def vehicle_mounted_equipment(
    conn: sqlite3.Connection, vehicle_id: int, category: str = ""
) -> list[sqlite3.Row]:
    if category:
        return conn.execute(
            """
            SELECT * FROM equipment
            WHERE current_vehicle_id = ? AND status = 'на машине' AND category = ?
            ORDER BY unique_code
            """,
            (vehicle_id, normalize_category(category)),
        ).fetchall()
    return conn.execute(
        """
        SELECT * FROM equipment
        WHERE current_vehicle_id = ? AND status = 'на машине'
        ORDER BY category, unique_code
        """,
        (vehicle_id,),
    ).fetchall()


def install_equipment(
    conn: sqlite3.Connection,
    vehicle_id: int,
    equipment_ids: Iterable[int],
    install_date: str,
    install_odometer: int,
    notes: str = "",
) -> None:
    from app.services.ops import update_vehicle_odometer

    update_vehicle_odometer(conn, vehicle_id, install_odometer)
    for eid in equipment_ids:
        item = get_equipment(conn, eid)
        if not item:
            raise ValueError(f"Объект id={eid} не найден")
        if item["status"] != "склад":
            raise ValueError(
                f"{item['unique_code']} не на складе (статус: {item['status']})."
            )
        conn.execute(
            """
            INSERT INTO equipment_installations (
                equipment_id, vehicle_id, install_date, install_odometer, notes
            ) VALUES (?, ?, ?, ?, ?)
            """,
            (eid, vehicle_id, install_date, install_odometer, notes),
        )
        conn.execute(
            """
            UPDATE equipment SET status = 'на машине', current_vehicle_id = ?
            WHERE id = ?
            """,
            (vehicle_id, eid),
        )


def remove_equipment(
    conn: sqlite3.Connection,
    vehicle_id: int,
    equipment_ids: Iterable[int],
    remove_date: str,
    remove_odometer: int,
) -> None:
    from app.services.ops import update_vehicle_odometer

    update_vehicle_odometer(conn, vehicle_id, remove_odometer)
    for eid in equipment_ids:
        item = get_equipment(conn, eid)
        if not item or item["status"] != "на машине":
            raise ValueError("Объект не установлен на машине.")
        if item["current_vehicle_id"] != vehicle_id:
            raise ValueError(f"{item['unique_code']} стоит на другом авто.")
        open_inst = conn.execute(
            """
            SELECT id FROM equipment_installations
            WHERE equipment_id = ? AND remove_date IS NULL
            ORDER BY id DESC LIMIT 1
            """,
            (eid,),
        ).fetchone()
        if not open_inst:
            raise ValueError(f"Нет открытой установки для {item['unique_code']}")
        conn.execute(
            """
            UPDATE equipment_installations
            SET remove_date = ?, remove_odometer = ?
            WHERE id = ?
            """,
            (remove_date, remove_odometer, open_inst["id"]),
        )
        conn.execute(
            """
            UPDATE equipment SET status = 'склад', current_vehicle_id = NULL
            WHERE id = ?
            """,
            (eid,),
        )


def warehouse_counts(conn: sqlite3.Connection) -> dict[str, int]:
    """Количество объектов на складе по категориям (включая шины/АКБ)."""
    counts: dict[str, int] = {}
    n_tires = conn.execute(
        "SELECT COUNT(*) FROM tires WHERE status = 'склад'"
    ).fetchone()[0]
    n_bat = conn.execute(
        "SELECT COUNT(*) FROM batteries WHERE status = 'склад'"
    ).fetchone()[0]
    counts["шины"] = int(n_tires)
    counts["акб"] = int(n_bat)
    for row in conn.execute(
        """
        SELECT category, COUNT(*) AS n FROM equipment
        WHERE status = 'склад'
        GROUP BY category
        """
    ).fetchall():
        cat = normalize_category(row["category"])
        counts[cat] = counts.get(cat, 0) + int(row["n"])
    return counts


def vehicle_mounted_categories(conn: sqlite3.Connection, vehicle_id: int) -> list[str]:
    """Категории ТМЦ, реально установленные на авто (пустые не возвращаются)."""
    cats: list[str] = []
    n_tires = conn.execute(
        """
        SELECT COUNT(*) FROM tires
        WHERE current_vehicle_id = ? AND status = 'на машине'
        """,
        (vehicle_id,),
    ).fetchone()[0]
    if n_tires:
        cats.append("шины")
    n_bat = conn.execute(
        """
        SELECT COUNT(*) FROM batteries
        WHERE current_vehicle_id = ? AND status = 'на машине'
        """,
        (vehicle_id,),
    ).fetchone()[0]
    if n_bat:
        cats.append("акб")
    for row in conn.execute(
        """
        SELECT DISTINCT category FROM equipment
        WHERE current_vehicle_id = ? AND status = 'на машине'
        ORDER BY category
        """,
        (vehicle_id,),
    ).fetchall():
        cat = normalize_category(row["category"])
        if cat and cat not in cats:
            cats.append(cat)
    return cats


def write_off_equipment(
    conn: sqlite3.Connection,
    equipment_id: int,
    reason: str,
    writeoff_date: str,
) -> None:
    item = get_equipment(conn, equipment_id)
    if not item:
        raise ValueError("Объект не найден")
    if item["status"] == "на машине":
        raise ValueError("Сначала снимите объект с автомобиля.")
    if not reason.strip():
        raise ValueError("Укажите причину списания.")
    conn.execute(
        """
        UPDATE equipment SET
            status = 'списана',
            current_vehicle_id = NULL,
            writeoff_reason = ?,
            writeoff_date = ?
        WHERE id = ?
        """,
        (reason, writeoff_date, equipment_id),
    )
