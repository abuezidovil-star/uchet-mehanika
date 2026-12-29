"""CRUD и операции с автомобилями, шинами и АКБ."""

from __future__ import annotations

import sqlite3
from datetime import date
from typing import Any, Iterable


def list_vehicles(conn: sqlite3.Connection, search: str = "") -> list[sqlite3.Row]:
    if search.strip():
        q = f"%{search.strip()}%"
        return conn.execute(
            """
            SELECT * FROM vehicles
            WHERE gos_number LIKE ? OR brand_model LIKE ?
               OR inventory_number LIKE ? OR IFNULL(notes,'') LIKE ?
            ORDER BY brand_model, gos_number
            """,
            (q, q, q, q),
        ).fetchall()
    return conn.execute(
        "SELECT * FROM vehicles ORDER BY brand_model, gos_number"
    ).fetchall()


def get_vehicle(conn: sqlite3.Connection, vehicle_id: int) -> sqlite3.Row | None:
    return conn.execute(
        "SELECT * FROM vehicles WHERE id = ?", (vehicle_id,)
    ).fetchone()


def save_vehicle(conn: sqlite3.Connection, data: dict[str, Any]) -> int:
    slots = int(data.get("tire_slots") or 4)
    if slots < 1:
        raise ValueError("Количество мест под шины должно быть не меньше 1.")
    if data.get("id"):
        mounted = len(vehicle_mounted_tires(conn, int(data["id"])))
        if slots < mounted:
            raise ValueError(
                f"На авто уже стоит {mounted} шин — нельзя поставить мест меньше ({slots})."
            )
        conn.execute(
            """
            UPDATE vehicles SET gos_number=?, brand_model=?, inventory_number=?,
                odometer_current=?, tire_slots=?, notes=?
            WHERE id=?
            """,
            (
                data["gos_number"],
                data["brand_model"],
                data.get("inventory_number") or "",
                int(data.get("odometer_current") or 0),
                slots,
                data.get("notes") or "",
                data["id"],
            ),
        )
        return int(data["id"])
    cur = conn.execute(
        """
        INSERT INTO vehicles
            (gos_number, brand_model, inventory_number, odometer_current, tire_slots, notes)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            data["gos_number"],
            data["brand_model"],
            data.get("inventory_number") or "",
            int(data.get("odometer_current") or 0),
            slots,
            data.get("notes") or "",
        ),
    )
    return int(cur.lastrowid)


def vehicle_tire_slots(conn: sqlite3.Connection, vehicle_id: int) -> int:
    row = conn.execute(
        "SELECT tire_slots FROM vehicles WHERE id = ?", (vehicle_id,)
    ).fetchone()
    if not row:
        return 4
    return int(row["tire_slots"] or 4)


def free_tire_slots(conn: sqlite3.Connection, vehicle_id: int) -> int:
    slots = vehicle_tire_slots(conn, vehicle_id)
    mounted = len(vehicle_mounted_tires(conn, vehicle_id))
    return max(0, slots - mounted)


def delete_vehicle(conn: sqlite3.Connection, vehicle_id: int) -> None:
    active_tires = conn.execute(
        "SELECT COUNT(*) FROM tires WHERE current_vehicle_id = ? AND status = 'на машине'",
        (vehicle_id,),
    ).fetchone()[0]
    active_bat = conn.execute(
        "SELECT COUNT(*) FROM batteries WHERE current_vehicle_id = ? AND status = 'на машине'",
        (vehicle_id,),
    ).fetchone()[0]
    if active_tires or active_bat:
        raise ValueError(
            "Нельзя удалить автомобиль: на нём установлены шины или АКБ. "
            "Сначала снимите их."
        )
    conn.execute("DELETE FROM vehicles WHERE id = ?", (vehicle_id,))


def vehicle_mounted_tires(conn: sqlite3.Connection, vehicle_id: int) -> list[sqlite3.Row]:
    return conn.execute(
        """
        SELECT * FROM tires
        WHERE current_vehicle_id = ? AND status = 'на машине'
        ORDER BY unique_code
        """,
        (vehicle_id,),
    ).fetchall()


def vehicle_mounted_battery(
    conn: sqlite3.Connection, vehicle_id: int
) -> sqlite3.Row | None:
    return conn.execute(
        """
        SELECT * FROM batteries
        WHERE current_vehicle_id = ? AND status = 'на машине'
        LIMIT 1
        """,
        (vehicle_id,),
    ).fetchone()


def update_vehicle_odometer(
    conn: sqlite3.Connection, vehicle_id: int, odometer: int
) -> None:
    current = conn.execute(
        "SELECT odometer_current FROM vehicles WHERE id = ?", (vehicle_id,)
    ).fetchone()
    if current and odometer < current["odometer_current"]:
        raise ValueError(
            f"Одометр не может быть меньше текущего "
            f"({current['odometer_current']} км)."
        )
    conn.execute(
        "UPDATE vehicles SET odometer_current = ? WHERE id = ?",
        (odometer, vehicle_id),
    )


# --- Шины -------------------------------------------------------------------


def list_tires(
    conn: sqlite3.Connection,
    *,
    status: str = "",
    season: str = "",
    size: str = "",
    vehicle_id: int | None = None,
    search: str = "",
) -> list[sqlite3.Row]:
    clauses: list[str] = []
    params: list[Any] = []
    if status:
        clauses.append("t.status = ?")
        params.append(status)
    if season:
        clauses.append("t.season = ?")
        params.append(season)
    if size:
        clauses.append("t.size LIKE ?")
        params.append(f"%{size}%")
    if vehicle_id:
        clauses.append("t.current_vehicle_id = ?")
        params.append(vehicle_id)
    if search.strip():
        q = f"%{search.strip()}%"
        clauses.append(
            "(t.unique_code LIKE ? OR t.brand LIKE ? OR t.model LIKE ? "
            "OR t.size LIKE ? OR IFNULL(t.notes,'') LIKE ?)"
        )
        params.extend([q, q, q, q, q])
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return conn.execute(
        f"""
        SELECT t.*, v.gos_number AS vehicle_gos, v.brand_model AS vehicle_name
        FROM tires t
        LEFT JOIN vehicles v ON v.id = t.current_vehicle_id
        {where}
        ORDER BY t.unique_code
        """,
        params,
    ).fetchall()


def get_tire(conn: sqlite3.Connection, tire_id: int) -> sqlite3.Row | None:
    return conn.execute("SELECT * FROM tires WHERE id = ?", (tire_id,)).fetchone()


def next_tire_code(conn: sqlite3.Connection, prefix: str = "Ш") -> str:
    rows = conn.execute(
        "SELECT unique_code FROM tires WHERE unique_code LIKE ?",
        (f"{prefix}-%",),
    ).fetchall()
    max_n = 0
    for row in rows:
        try:
            max_n = max(max_n, int(str(row["unique_code"]).split("-", 1)[1]))
        except (IndexError, ValueError):
            continue
    return f"{prefix}-{max_n + 1:03d}"


def save_tire(conn: sqlite3.Connection, data: dict[str, Any]) -> int:
    fields = (
        "unique_code",
        "size",
        "brand",
        "model",
        "season",
        "manufacture_date",
        "purchase_date",
        "price",
        "warranty_km",
        "tread_depth_mm",
        "notes",
        "gost",
        "technical_condition",
    )
    values = [data.get(f) for f in fields]
    if data.get("id"):
        conn.execute(
            f"""
            UPDATE tires SET
                unique_code=?, size=?, brand=?, model=?, season=?,
                manufacture_date=?, purchase_date=?, price=?, warranty_km=?,
                tread_depth_mm=?, notes=?, gost=?, technical_condition=?
            WHERE id=?
            """,
            (*values, data["id"]),
        )
        return int(data["id"])
    cur = conn.execute(
        f"""
        INSERT INTO tires (
            unique_code, size, brand, model, season, manufacture_date,
            purchase_date, price, warranty_km, status, tread_depth_mm,
            notes, gost, technical_condition
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'склад', ?, ?, ?, ?)
        """,
        values,
    )
    return int(cur.lastrowid)


def add_tires_batch(conn: sqlite3.Connection, template: dict[str, Any], count: int) -> list[int]:
    ids: list[int] = []
    for _ in range(count):
        item = dict(template)
        item.pop("id", None)
        if not item.get("unique_code"):
            item["unique_code"] = next_tire_code(conn)
        else:
            # для партии генерируем новые коды
            item["unique_code"] = next_tire_code(conn)
        ids.append(save_tire(conn, item))
    return ids


def write_off_tire(
    conn: sqlite3.Connection,
    tire_id: int,
    reason: str,
    writeoff_date: str,
    contractor: str,
) -> None:
    tire = get_tire(conn, tire_id)
    if not tire:
        raise ValueError("Шина не найдена")
    if tire["status"] == "на машине":
        raise ValueError("Сначала снимите шину с автомобиля.")
    if not writeoff_date:
        raise ValueError("Укажите дату передачи на утилизацию.")
    if not contractor.strip():
        raise ValueError("Укажите контрагента (требование Приказа Минприроды № 399).")
    if not reason.strip():
        raise ValueError("Укажите причину списания.")
    conn.execute(
        """
        UPDATE tires SET
            status = 'списана',
            current_vehicle_id = NULL,
            writeoff_reason = ?,
            writeoff_date = ?,
            writeoff_contractor = ?
        WHERE id = ?
        """,
        (reason, writeoff_date, contractor, tire_id),
    )


def delete_tire(conn: sqlite3.Connection, tire_id: int) -> None:
    tire = get_tire(conn, tire_id)
    if not tire:
        return
    if tire["status"] == "на машине":
        raise ValueError("Нельзя удалить шину, установленную на автомобиль.")
    hist = conn.execute(
        "SELECT COUNT(*) FROM tire_installations WHERE tire_id = ?", (tire_id,)
    ).fetchone()[0]
    if hist:
        raise ValueError(
            "У шины есть история установок. Используйте списание вместо удаления."
        )
    conn.execute("DELETE FROM tires WHERE id = ?", (tire_id,))


# --- Переобувка --------------------------------------------------------------


def remove_tires(
    conn: sqlite3.Connection,
    vehicle_id: int,
    tire_ids: Iterable[int],
    remove_date: str,
    remove_odometer: int,
    remove_reason: str = "переобувка",
) -> None:
    update_vehicle_odometer(conn, vehicle_id, remove_odometer)
    for tire_id in tire_ids:
        tire = get_tire(conn, tire_id)
        if not tire or tire["status"] != "на машине":
            raise ValueError(f"Шина id={tire_id} не установлена на машине.")
        if tire["current_vehicle_id"] != vehicle_id:
            raise ValueError(f"Шина {tire['unique_code']} стоит на другом автомобиле.")
        open_inst = conn.execute(
            """
            SELECT id FROM tire_installations
            WHERE tire_id = ? AND remove_date IS NULL
            ORDER BY id DESC LIMIT 1
            """,
            (tire_id,),
        ).fetchone()
        if not open_inst:
            raise ValueError(f"Нет открытой установки для шины {tire['unique_code']}")
        conn.execute(
            """
            UPDATE tire_installations
            SET remove_date = ?, remove_odometer = ?, remove_reason = ?,
                tread_depth_at_remove = ?
            WHERE id = ?
            """,
            (
                remove_date,
                remove_odometer,
                remove_reason,
                tire["tread_depth_mm"],
                open_inst["id"],
            ),
        )
        conn.execute(
            """
            UPDATE tires SET status = 'склад', current_vehicle_id = NULL
            WHERE id = ?
            """,
            (tire_id,),
        )


def install_tires(
    conn: sqlite3.Connection,
    vehicle_id: int,
    tire_ids: Iterable[int],
    install_date: str,
    install_odometer: int,
    notes: str = "",
) -> None:
    ids = list(tire_ids)
    if not ids:
        return
    slots = vehicle_tire_slots(conn, vehicle_id)
    mounted = len(vehicle_mounted_tires(conn, vehicle_id))
    free = slots - mounted
    if free <= 0:
        raise ValueError(
            f"На автомобиле уже заняты все места под шины ({mounted} из {slots}). "
            "Сначала снимите лишние шины или увеличьте число мест в карточке авто."
        )
    if len(ids) > free:
        raise ValueError(
            f"Свободных мест: {free} (стоит {mounted} из {slots}). "
            f"Выбрано шин: {len(ids)}. Уменьшите выбор или снимите шины с авто."
        )
    update_vehicle_odometer(conn, vehicle_id, install_odometer)
    for tire_id in ids:
        tire = get_tire(conn, tire_id)
        if not tire:
            raise ValueError(f"Шина id={tire_id} не найдена")
        if tire["status"] != "склад":
            raise ValueError(
                f"Шина {tire['unique_code']} не на складе (статус: {tire['status']})."
            )
        conn.execute(
            """
            INSERT INTO tire_installations (
                tire_id, vehicle_id, install_date, install_odometer,
                notes, tread_depth_at_install
            ) VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                tire_id,
                vehicle_id,
                install_date,
                install_odometer,
                notes,
                tire["tread_depth_mm"],
            ),
        )
        conn.execute(
            """
            UPDATE tires SET status = 'на машине', current_vehicle_id = ?
            WHERE id = ?
            """,
            (vehicle_id, tire_id),
        )


def changeover_one_click(
    conn: sqlite3.Connection,
    vehicle_id: int,
    new_tire_ids: list[int],
    odometer: int,
    op_date: str | None = None,
) -> None:
    """Вариант А: снять все текущие и поставить выбранные со склада."""
    op_date = op_date or date.today().isoformat()
    slots = vehicle_tire_slots(conn, vehicle_id)
    if new_tire_ids and len(new_tire_ids) > slots:
        raise ValueError(
            f"Нельзя поставить {len(new_tire_ids)} шин — на авто мест: {slots}."
        )
    current = vehicle_mounted_tires(conn, vehicle_id)
    if current:
        remove_tires(
            conn,
            vehicle_id,
            [t["id"] for t in current],
            op_date,
            odometer,
            remove_reason="переобувка (одной кнопкой)",
        )
    if new_tire_ids:
        install_tires(conn, vehicle_id, new_tire_ids, op_date, odometer)


def tire_install_history(
    conn: sqlite3.Connection,
    tire_id: int | None = None,
    vehicle_id: int | None = None,
    date_from: str = "",
    date_to: str = "",
) -> list[sqlite3.Row]:
    clauses: list[str] = []
    params: list[Any] = []
    if tire_id:
        clauses.append("ti.tire_id = ?")
        params.append(tire_id)
    if vehicle_id:
        clauses.append("ti.vehicle_id = ?")
        params.append(vehicle_id)
    if date_from:
        clauses.append("ti.install_date >= ?")
        params.append(date_from)
    if date_to:
        clauses.append("ti.install_date <= ?")
        params.append(date_to)
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return conn.execute(
        f"""
        SELECT ti.*, t.unique_code, t.size, t.season,
               v.gos_number, v.brand_model
        FROM tire_installations ti
        JOIN tires t ON t.id = ti.tire_id
        JOIN vehicles v ON v.id = ti.vehicle_id
        {where}
        ORDER BY ti.install_date DESC, ti.id DESC
        """,
        params,
    ).fetchall()


# --- АКБ --------------------------------------------------------------------


def list_batteries(
    conn: sqlite3.Connection,
    *,
    status: str = "",
    vehicle_id: int | None = None,
    search: str = "",
) -> list[sqlite3.Row]:
    clauses: list[str] = []
    params: list[Any] = []
    if status:
        clauses.append("b.status = ?")
        params.append(status)
    if vehicle_id:
        clauses.append("b.current_vehicle_id = ?")
        params.append(vehicle_id)
    if search.strip():
        q = f"%{search.strip()}%"
        clauses.append(
            "(b.unique_code LIKE ? OR b.brand LIKE ? OR b.model LIKE ? "
            "OR IFNULL(b.notes,'') LIKE ?)"
        )
        params.extend([q, q, q, q])
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return conn.execute(
        f"""
        SELECT b.*, v.gos_number AS vehicle_gos, v.brand_model AS vehicle_name
        FROM batteries b
        LEFT JOIN vehicles v ON v.id = b.current_vehicle_id
        {where}
        ORDER BY b.unique_code
        """,
        params,
    ).fetchall()


def get_battery(conn: sqlite3.Connection, battery_id: int) -> sqlite3.Row | None:
    return conn.execute(
        "SELECT * FROM batteries WHERE id = ?", (battery_id,)
    ).fetchone()


def next_battery_code(conn: sqlite3.Connection, prefix: str = "АКБ") -> str:
    rows = conn.execute(
        "SELECT unique_code FROM batteries WHERE unique_code LIKE ?",
        (f"{prefix}-%",),
    ).fetchall()
    max_n = 0
    for row in rows:
        try:
            max_n = max(max_n, int(str(row["unique_code"]).split("-", 1)[1]))
        except (IndexError, ValueError):
            continue
    return f"{prefix}-{max_n + 1:03d}"


def save_battery(conn: sqlite3.Connection, data: dict[str, Any]) -> int:
    if data.get("id"):
        conn.execute(
            """
            UPDATE batteries SET
                unique_code=?, brand=?, model=?, capacity_ah=?,
                purchase_date=?, price=?, notes=?
            WHERE id=?
            """,
            (
                data["unique_code"],
                data.get("brand") or "",
                data.get("model") or "",
                data.get("capacity_ah"),
                data.get("purchase_date") or "",
                data.get("price"),
                data.get("notes") or "",
                data["id"],
            ),
        )
        return int(data["id"])
    cur = conn.execute(
        """
        INSERT INTO batteries (
            unique_code, brand, model, capacity_ah, purchase_date, price,
            status, notes
        ) VALUES (?, ?, ?, ?, ?, ?, 'склад', ?)
        """,
        (
            data["unique_code"],
            data.get("brand") or "",
            data.get("model") or "",
            data.get("capacity_ah"),
            data.get("purchase_date") or "",
            data.get("price"),
            data.get("notes") or "",
        ),
    )
    return int(cur.lastrowid)


def write_off_battery(
    conn: sqlite3.Connection, battery_id: int, reason: str, writeoff_date: str
) -> None:
    bat = get_battery(conn, battery_id)
    if not bat:
        raise ValueError("АКБ не найдена")
    if bat["status"] == "на машине":
        raise ValueError("Сначала снимите АКБ с автомобиля.")
    conn.execute(
        """
        UPDATE batteries SET
            status = 'списана', current_vehicle_id = NULL,
            writeoff_reason = ?, writeoff_date = ?
        WHERE id = ?
        """,
        (reason, writeoff_date, battery_id),
    )


def delete_battery(conn: sqlite3.Connection, battery_id: int) -> None:
    bat = get_battery(conn, battery_id)
    if not bat:
        return
    if bat["status"] == "на машине":
        raise ValueError("Нельзя удалить установленную АКБ.")
    hist = conn.execute(
        "SELECT COUNT(*) FROM battery_installations WHERE battery_id = ?",
        (battery_id,),
    ).fetchone()[0]
    if hist:
        raise ValueError("Есть история установок — используйте списание.")
    conn.execute("DELETE FROM batteries WHERE id = ?", (battery_id,))


def remove_battery(
    conn: sqlite3.Connection,
    vehicle_id: int,
    battery_id: int,
    remove_date: str,
    remove_odometer: int,
) -> None:
    update_vehicle_odometer(conn, vehicle_id, remove_odometer)
    bat = get_battery(conn, battery_id)
    if not bat or bat["status"] != "на машине" or bat["current_vehicle_id"] != vehicle_id:
        raise ValueError("АКБ не установлена на выбранном автомобиле.")
    open_inst = conn.execute(
        """
        SELECT id FROM battery_installations
        WHERE battery_id = ? AND remove_date IS NULL
        ORDER BY id DESC LIMIT 1
        """,
        (battery_id,),
    ).fetchone()
    if not open_inst:
        raise ValueError("Нет открытой установки АКБ.")
    conn.execute(
        """
        UPDATE battery_installations
        SET remove_date = ?, remove_odometer = ?
        WHERE id = ?
        """,
        (remove_date, remove_odometer, open_inst["id"]),
    )
    conn.execute(
        """
        UPDATE batteries SET status = 'склад', current_vehicle_id = NULL
        WHERE id = ?
        """,
        (battery_id,),
    )


def install_battery(
    conn: sqlite3.Connection,
    vehicle_id: int,
    battery_id: int,
    install_date: str,
    install_odometer: int,
    notes: str = "",
) -> None:
    existing = vehicle_mounted_battery(conn, vehicle_id)
    if existing:
        raise ValueError(
            f"На автомобиле уже стоит АКБ {existing['unique_code']}. Сначала снимите её."
        )
    update_vehicle_odometer(conn, vehicle_id, install_odometer)
    bat = get_battery(conn, battery_id)
    if not bat or bat["status"] != "склад":
        raise ValueError("АКБ должна быть на складе.")
    conn.execute(
        """
        INSERT INTO battery_installations (
            battery_id, vehicle_id, install_date, install_odometer, notes
        ) VALUES (?, ?, ?, ?, ?)
        """,
        (battery_id, vehicle_id, install_date, install_odometer, notes),
    )
    conn.execute(
        """
        UPDATE batteries SET status = 'на машине', current_vehicle_id = ?
        WHERE id = ?
        """,
        (vehicle_id, battery_id),
    )


def battery_install_history(
    conn: sqlite3.Connection,
    battery_id: int | None = None,
    vehicle_id: int | None = None,
) -> list[sqlite3.Row]:
    clauses: list[str] = []
    params: list[Any] = []
    if battery_id:
        clauses.append("bi.battery_id = ?")
        params.append(battery_id)
    if vehicle_id:
        clauses.append("bi.vehicle_id = ?")
        params.append(vehicle_id)
    where = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    return conn.execute(
        f"""
        SELECT bi.*, b.unique_code, b.brand, b.model,
               v.gos_number, v.brand_model
        FROM battery_installations bi
        JOIN batteries b ON b.id = bi.battery_id
        JOIN vehicles v ON v.id = bi.vehicle_id
        {where}
        ORDER BY bi.install_date DESC, bi.id DESC
        """,
        params,
    ).fetchall()


def battery_total_mileage(conn: sqlite3.Connection, battery_id: int) -> int:
    rows = conn.execute(
        """
        SELECT bi.install_odometer, bi.remove_odometer, bi.remove_date,
               v.odometer_current
        FROM battery_installations bi
        JOIN vehicles v ON v.id = bi.vehicle_id
        WHERE bi.battery_id = ?
        """,
        (battery_id,),
    ).fetchall()
    total = 0
    for row in rows:
        end = (
            row["remove_odometer"]
            if row["remove_date"]
            else row["odometer_current"]
        )
        total += max(0, int(end) - int(row["install_odometer"]))
    return total
