"""Неразмещённые складские позиции: загрузка в «Не размещённый»."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from app.database import get_connection
from app.services.act_import import (
    _cell_str,
    _parse_date_any,
    _parse_float,
    _parse_int,
    detect_category_from_name,
    import_transfer_act,
    parse_tire_attrs,
)
from app.services.equipment import (
    install_equipment,
    next_equipment_code,
    save_equipment,
)
from app.services.excel_io import read_workbook_sheets
from app.services.ops import (
    install_battery,
    install_tires,
    next_battery_code,
    next_tire_code,
    save_battery,
    save_tire,
)


PENDING_TYPES = {
    "tire": "Шина",
    "battery": "АКБ",
    "equipment": "Инструмент",
}


def _pending(conn, ids):
    values = [int(value) for value in ids]
    if not values:
        return []
    placeholders = ",".join("?" for _ in values)
    return conn.execute(
        "SELECT * FROM stock_inbox WHERE id IN (%s) ORDER BY id" % placeholders,
        values,
    ).fetchall()


def list_pending(conn, search: str = ""):
    rows = conn.execute("SELECT * FROM stock_inbox ORDER BY id").fetchall()
    query = str(search or "").strip().lower()
    if not query:
        return rows
    result = []
    for row in rows:
        haystack = " ".join(
            str(row[field] or "")
            for field in (
                "name",
                "nomen",
                "category",
                "model",
                "act_number",
                "source_file",
                "source_sheet",
                "notes",
            )
        ).lower()
        if query in haystack:
            result.append(row)
    return result


def delete_pending(conn, ids) -> int:
    values = [int(value) for value in ids]
    if not values:
        return 0
    placeholders = ",".join("?" for _ in values)
    cur = conn.execute(
        "DELETE FROM stock_inbox WHERE id IN (%s)" % placeholders,
        values,
    )
    return int(cur.rowcount or 0)


def _document_label(item) -> str:
    number = str(item["act_number"] or "").strip()
    date = str(item["act_date"] or "").strip()
    if number and date:
        return "Документ %s от %s" % (number, date)
    if number:
        return "Документ %s" % number
    if date:
        return "Документ от %s" % date
    return ""


def _final_notes(item) -> str:
    parts = []
    document = _document_label(item)
    if document:
        parts.append(document)
    nomen = str(item["nomen"] or "").strip()
    if nomen:
        parts.append("номенкл. %s" % nomen)
    notes = str(item["notes"] or "").strip()
    if notes:
        parts.append(notes)
    return "; ".join(parts)


def _create_stock_item(conn, item):
    kind = str(item["kind"] or "")
    notes = _final_notes(item)
    if kind == "tire":
        season = str(item["season"] or "").strip()
        if season not in ("лето", "зима", "всесезон"):
            season = None
        code = next_tire_code(conn)
        save_tire(
            conn,
            {
                "unique_code": code,
                "size": item["size"] or "",
                "brand": item["brand"] or "",
                "model": item["model"] or item["name"] or "",
                "season": season,
                "purchase_date": item["purchase_date"] or "",
                "price": item["price"],
                "warranty_km": item["warranty_km"] or 40000,
                "notes": notes,
                "technical_condition": "исправна",
            },
        )
        row = conn.execute(
            "SELECT id FROM tires WHERE unique_code = ?", (code,)
        ).fetchone()
        return "tire", int(row["id"]) if row is not None else 0
    if kind == "battery":
        code = next_battery_code(conn)
        save_battery(
            conn,
            {
                "unique_code": code,
                "brand": item["brand"] or "",
                "model": item["model"] or item["name"] or "",
                "capacity_ah": item["capacity_ah"],
                "purchase_date": item["purchase_date"] or "",
                "price": item["price"],
                "notes": notes,
            },
        )
        row = conn.execute(
            "SELECT id FROM batteries WHERE unique_code = ?", (code,)
        ).fetchone()
        return "battery", int(row["id"]) if row is not None else 0
    category = str(item["category"] or "прочее").strip() or "прочее"
    code = next_equipment_code(conn, category)
    save_equipment(
        conn,
        {
            "unique_code": code,
            "category": category,
            "name": item["name"] or "",
            "brand": item["brand"] or "",
            "model": item["model"] or "",
            "price": item["price"],
            "purchase_date": item["purchase_date"] or "",
            "act_number": item["act_number"] or item["nomen"] or "",
            "act_date": item["act_date"] or "",
            "notes": notes,
        },
    )
    row = conn.execute(
        "SELECT id FROM equipment WHERE unique_code = ?", (code,)
    ).fetchone()
    return "equipment", int(row["id"]) if row is not None else 0


def place_to_shelf(conn, ids) -> int:
    items = _pending(conn, ids)
    if not items:
        raise ValueError("Не выбраны неразмещённые позиции.")
    for item in items:
        _create_stock_item(conn, item)
    delete_pending(conn, [item["id"] for item in items])
    return len(items)


def place_to_vehicle(
    conn,
    ids,
    vehicle_id: int,
    install_date: str,
    install_odometer: int,
) -> int:
    items = _pending(conn, ids)
    if not items:
        raise ValueError("Не выбраны неразмещённые позиции.")
    created = {"tire": [], "battery": [], "equipment": []}
    for item in items:
        kind, record_id = _create_stock_item(conn, item)
        created[kind].append(record_id)
    if created["tire"]:
        install_tires(
            conn,
            int(vehicle_id),
            created["tire"],
            install_date,
            int(install_odometer),
        )
    if created["battery"]:
        for battery_id in created["battery"]:
            install_battery(
                conn,
                int(vehicle_id),
                battery_id,
                install_date,
                int(install_odometer),
            )
    if created["equipment"]:
        install_equipment(
            conn,
            int(vehicle_id),
            created["equipment"],
            install_date,
            int(install_odometer),
        )
    delete_pending(conn, [item["id"] for item in items])
    return len(items)


def _norm(value: Any) -> str:
    text = _cell_str(value).replace("\n", " ").replace("ё", "е").lower()
    text = re.sub(r"[-–—]", "", text)
    return " ".join(text.split())


def _find_header(rows):
    for index in range(max(0, len(rows) - 1)):
        joined = " ".join(_norm(cell) for cell in rows[index])
        if "материальные ценности" in joined and "количество" in joined:
            return index
    for index in range(len(rows)):
        joined = " ".join(_norm(cell) for cell in rows[index])
        if all(word in joined for word in ("наименование", "количество", "цена")):
            return index
    return None


def _find_column(labels, predicate):
    for index, label in enumerate(labels):
        if predicate(label):
            return index
    return None


def _parse_incoming_sheet(sheet_name, rows, path_name):
    header = _find_header(rows)
    if header is None:
        return []
    header_rows = rows[header : header + 2]
    width = max((len(row) for row in header_rows), default=0)
    labels = []
    for column in range(width):
        parts = []
        for row in header_rows:
            if column < len(row):
                parts.append(_norm(row[column]))
        labels.append(" ".join(part for part in parts if part))

    name_col = _find_column(
        labels,
        lambda label: "материальные ценности" in label
        and "наименование" in label,
    )
    if name_col is None:
        name_col = _find_column(
            labels,
            lambda label: "наименование" in label
            and ("сорт" in label or "размер" in label or "марка" in label),
        )
    if name_col is None:
        name_col = _find_column(labels, lambda label: "наименование" in label)
    qty_col = _find_column(labels, lambda label: "принято" in label)
    if qty_col is None:
        qty_col = _find_column(labels, lambda label: "количество" in label)
    price_col = _find_column(labels, lambda label: "цена" in label)
    nomen_col = _find_column(labels, lambda label: "номенкла" in label)
    total_col = _find_column(
        labels,
        lambda label: "сумма без учета ндс" in label
        or "всего с учетом ндс" in label,
    )
    passport_col = _find_column(labels, lambda label: "паспорт" in label)
    if name_col is None or qty_col is None:
        return []

    order_number = ""
    order_date = ""
    for row in rows[:header]:
        for column, cell in enumerate(row):
            text = _norm(cell)
            if "приходный ордер" not in text:
                continue
            tail = re.sub(
                r"^.*приходный\s+ордер\s*№?\s*", "", text
            ).strip()
            if tail and tail not in ("№", "no", "n"):
                order_number = tail
            else:
                for value in row[column + 1 :]:
                    if _cell_str(value).strip():
                        order_number = _cell_str(value).strip()
                        break
            if order_number:
                break
        if order_number:
            break

    date_label = None
    for index, row in enumerate(rows[:header]):
        if any("дата состав" in _norm(cell) for cell in row):
            date_label = index
            break
    if date_label is not None:
        for row in rows[date_label : header]:
            for cell in row:
                parsed = _parse_date_any(_cell_str(cell))
                if parsed:
                    order_date = parsed
                    break
            if order_date:
                break

    data_start = header + 2
    if data_start < len(rows):
        first = [_cell_str(cell) for cell in rows[data_start]]
        if any(
            re.fullmatch(r"\d+(?:\.0)?", value.strip())
            for value in first[:6]
            if value.strip()
        ):
            data_start += 1

    items = []
    for row_index in range(data_start, len(rows)):
        row = rows[row_index]
        if not row:
            continue
        joined = " ".join(_norm(cell) for cell in row)
        if "итого" in joined or "сведения о содержащихся" in joined:
            break
        if name_col >= len(row):
            continue
        name = _cell_str(row[name_col]).strip()
        if not name or name.lower().startswith("итого"):
            continue
        qty = _parse_int(row[qty_col]) if qty_col < len(row) else None
        if not qty or qty <= 0:
            continue
        price = _parse_float(row[price_col]) if price_col is not None and price_col < len(row) else None
        if price is None and total_col is not None and total_col < len(row):
            total = _parse_float(row[total_col])
            if total is not None:
                price = total / qty
        nomen = (
            _cell_str(row[nomen_col]).strip()
            if nomen_col is not None and nomen_col < len(row)
            else ""
        )
        passport = (
            _cell_str(row[passport_col]).strip()
            if passport_col is not None and passport_col < len(row)
            else ""
        )
        items.append(
            {
                "name": name,
                "qty": qty,
                "price": price,
                "nomen": nomen,
                "passport": passport,
                "source_row": row_index + 1,
            }
        )
    return [
        {
            "sheet": sheet_name,
            "order_number": order_number,
            "order_date": order_date,
            "path_name": path_name,
            "items": items,
        }
    ]


def _insert_incoming(conn, parsed, path_name):
    inserted = 0
    for group in parsed:
        for item in group["items"]:
            name = item["name"]
            category = detect_category_from_name(name)
            attrs = parse_tire_attrs(name) if category == "шины" else {}
            if category == "шины":
                kind = "tire"
                pending_category = "шины"
                model = attrs["model"]
                size = attrs["size"]
                season = attrs["season"]
                warranty_km = 40000
            elif category == "акб":
                kind = "battery"
                pending_category = "акб"
                model = name
                size = ""
                season = ""
                warranty_km = None
            else:
                kind = "equipment"
                pending_category = category
                model = ""
                size = ""
                season = ""
                warranty_km = None
            notes = ""
            if item.get("passport"):
                notes = "паспорт: %s" % item["passport"]
            for _ in range(item["qty"]):
                conn.execute(
                    """
                    INSERT INTO stock_inbox
                        (kind, category, name, nomen, brand, model, size,
                         season, capacity_ah, warranty_km, price,
                         purchase_date, act_number, act_date, notes,
                         source_file, source_sheet, source_row)
                    VALUES (?, ?, ?, ?, '', ?, ?, ?, NULL, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        kind,
                        pending_category,
                        name,
                        item.get("nomen", ""),
                        model,
                        size,
                        season,
                        warranty_km,
                        item.get("price"),
                        group["order_date"],
                        group["order_number"],
                        group["order_date"],
                        notes,
                        path_name,
                        group["sheet"],
                        item.get("source_row"),
                    ),
                )
                inserted += 1
    return inserted


def import_incoming_order(conn, path):
    path = Path(path)
    result = {"imported": 0, "errors": []}
    try:
        sheets = read_workbook_sheets(path)
    except Exception as exc:
        result["errors"].append(str(exc))
        return result
    parsed = []
    for sheet_name, rows in sheets:
        flat = " ".join(_norm(cell) for row in rows[:30] for cell in row)
        if "приходный ордер" not in flat:
            continue
        parsed.extend(_parse_incoming_sheet(sheet_name, rows, path.name))
    if not parsed:
        result["errors"].append(
            "В файле не найден приходный ордер с таблицей "
            "«Материальные ценности / Количество / Цена»."
        )
        return result
    result["imported"] = _insert_incoming(conn, parsed, path.name)
    return result


def _autoload_handover(conn, path):
    if getattr(conn, "in_transaction", False):
        conn.commit()
    del conn
    with get_connection() as bconn:
        result = import_transfer_act(bconn, path, to_inbox=True)
    if result.errors and not result.imported:
        raise ValueError("\n".join(result.errors[:12]))
    return {"stock_inbox": result.imported}


def _autoload_incoming(conn, path):
    if getattr(conn, "in_transaction", False):
        conn.commit()
    del conn
    with get_connection() as bconn:
        result = import_incoming_order(bconn, path)
    if result["errors"] and not result["imported"]:
        raise ValueError("\n".join(result["errors"][:12]))
    return {"stock_inbox": result["imported"]}


def register_importers():
    from core import autoload

    autoload.register_importer("handover_act", _autoload_handover)
    autoload.register_importer(
        "stock_incoming_order", _autoload_incoming
    )


register_importers()
