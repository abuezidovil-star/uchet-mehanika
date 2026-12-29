# -*- coding: utf-8 -*-
"""Сведение проектных справочников в ``master_*``.

Источники техники (логические имена из ``docs/conflicts.md``):

* ``gsm_vehicles`` — строки из ``gsm_departures`` и ``gsm_waybills`` (у A таблица
  ``vehicles`` часто пустая, зато в журналах лежат госномера и марки);
* ``tire_vehicles`` — таблица ``vehicles`` из ``data.db`` проекта B (путь
  настраивается, по умолчанию ``<корень>/data.db``);
* ``fleet_tehnika`` — таблица ``tehnika`` из ``data/fleet.db`` проекта C.

Источники водителей:

* ``gsm_drivers`` — ФИО из ``gsm_waybills`` / ``gsm_departures``;
* ``fleet_voditeli`` — таблица ``voditeli`` из ``fleet.db``;
* ``водители.xlsx`` (проект D) — колонка A госномер, B ФИО; участок подставляется
  по найденной технике с тем же ``plate_key``.

Участки собираются из строковых полей в шести местах (см. аудит) и пишутся в
``master_sections`` с ключом ``core.norm.normalize_section`` (в т.ч. формат
``ПУ "Итум-Калинский"``).

Идемпотентность и ручные правки
-------------------------------

* Повторный ``sync_masters()`` не плодит строки: upsert по ``plate_key`` /
  ``(name_key, section_key)`` и по ``name_key`` для ``master_sections``.
* Конфликты одного поля между источниками попадают в ``app_sync_conflicts`` со
  статусом ``новый``; дубликаты активных конфликтов не создаются.
* Поле, отмеченное пользователем через ``mark_manual_field()``, хранится в
  ``app_state`` под ключом ``sync.manual.<сущность>.<ключ>.<поле>=1`` и при
  синхронизации **не перезаписывается** значением из источника (источник всё
  равно может породить конфликт, если значения расходятся).
* Пустые поля в ``master_*`` заполняются из очередного источника; непустые
  совпадающие значения не трогаются.

Несколько инвентарных номеров на один госномер
------------------------------------------------

В журнале A в ``gsm_waybills.vehicle_reg`` инвентарный номер и госномер часто
склеены в одну строку (``000000000 А 000 АА 000``), а в ``gsm_departures`` они
уже разделены. Синхронизация разбирает такую строку (ведущие 6+ цифр — инвентарь,
остаток — госномер) и **всегда** группирует технику только по ``plate_key``.

Один госномер — одна строка ``master_vehicles``. Основной инвентарный номер
(предпочтительно из ``gsm_departures``, иначе наименьший по значению) попадает
в ``inventory_no``. Каждый дополнительный номер для той же машины сохраняется
отдельной записью в ``app_sync_conflicts`` с полем ``alternate_inventory`` и
пояснением в ``note``, чтобы пользователь видел все варианты учёта, а не потерял
их при слиянии.

Python 3.8, только стандартная библиотека.
"""

from __future__ import print_function

import json
import os
import re
import sqlite3
import xml.etree.ElementTree as ET
import zipfile
from typing import Any, Dict, Iterator, List, Optional, Set, Tuple

from . import actions, db as core_db, log as core_log, norm, paths

__all__ = [
    "SyncResult",
    "collect_conflicts_for_dialog",
    "default_driver_xlsx_path",
    "default_fleet_db_path",
    "default_tire_db_path",
    "list_alternate_inventories",
    "mark_manual_field",
    "split_vehicle_reg",
    "sync_masters",
]

# В waybills A: «000000000 А 000 АА 000» — инвентарь + госномер в одной ячейке.
_COMBINED_VEHICLE_REG_RE = re.compile(r"^(\d{6,})\s+(.+)$")

STATE_LAST_SYNC = "sync.masters.last_at"

_NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_NS_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
_NS_OFFICE_REL = (
    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
)


class SyncResult(object):
    """Итог одного прогона ``sync_masters``."""

    __slots__ = (
        "vehicles_merged",
        "drivers_merged",
        "sections_merged",
        "conflicts_new",
        "conflicts_total_open",
    )

    def __init__(
        self,
        vehicles_merged=0,
        drivers_merged=0,
        sections_merged=0,
        conflicts_new=0,
        conflicts_total_open=0,
    ):
        self.vehicles_merged = int(vehicles_merged)
        self.drivers_merged = int(drivers_merged)
        self.sections_merged = int(sections_merged)
        self.conflicts_new = int(conflicts_new)
        self.conflicts_total_open = int(conflicts_total_open)


def _logger():
    return core_log.get_logger("sync")


def split_vehicle_reg(value):
    # type: (object) -> Tuple[str, str]
    """Разделяет ``vehicle_reg`` из waybills на (инвентарный номер, госномер).

    Ведущая группа из шести и более цифр считается инвентарём; остаток строки —
    госномер. Если цифрового префикса нет, вся строка — госномер.
    """
    text = " ".join(str(value or "").split())
    if not text:
        return "", ""
    match = _COMBINED_VEHICLE_REG_RE.match(text)
    if match:
        return match.group(1), match.group(2).strip()
    return "", text


def default_tire_db_path():
    # type: () -> str
    return os.path.join(paths.project_root(), "data.db")


def default_fleet_db_path():
    # type: () -> str
    return os.path.join(paths.project_root(), "data", "fleet.db")


def default_driver_xlsx_path():
    # type: () -> str
    return os.path.join(
        paths.project_root(), "sources", "D_gsm_report", "водители.xlsx"
    )


def _manual_state_key(entity, entity_key, field):
    # type: (str, str, str) -> str
    return "sync.manual.%s.%s.%s" % (entity, entity_key, field)


def mark_manual_field(conn, entity, entity_key, field):
    # type: (sqlite3.Connection, str, str, str) -> None
    """Помечает поле мастер-справочника как изменённое пользователем."""
    core_db.set_state(conn, _manual_state_key(entity, entity_key, field), "1")


def _is_manual(conn, entity, entity_key, field):
    # type: (sqlite3.Connection, str, str, str) -> bool
    return core_db.get_state(conn, _manual_state_key(entity, entity_key, field)) == "1"


def _table_exists(conn, name):
    # type: (sqlite3.Connection, str) -> bool
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type IN ('table', 'view') AND name = ?",
        (str(name),),
    ).fetchone()
    return row is not None


def _col_exists(conn, table, column):
    # type: (sqlite3.Connection, str, str) -> bool
    rows = conn.execute("PRAGMA table_info(%s)" % table).fetchall()
    return any(str(row[1]) == column for row in rows)


# ---------------------------------------------------------------------------
# Минимальное чтение .xlsx (первая книга, sharedStrings + sheet1)
# ---------------------------------------------------------------------------


def _xlsx_col_row(ref):
    # type: (str) -> Tuple[str, int]
    letters = []
    digits = []
    for char in ref:
        if char.isalpha():
            letters.append(char.upper())
        elif char.isdigit():
            digits.append(char)
    return "".join(letters), int("".join(digits) or "0")


def _xlsx_col_index(letters):
    # type: (str) -> int
    index = 0
    for char in letters:
        index = index * 26 + (ord(char) - ord("A") + 1)
    return index


def _load_shared_strings(zbook):
    # type: (zipfile.ZipFile) -> List[str]
    try:
        data = zbook.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    root = ET.fromstring(data)
    strings = []
    for item in root.findall(_NS_MAIN + "si"):
        text_parts = []
        for node in item.iter():
            if node.tag == _NS_MAIN + "t" and node.text:
                text_parts.append(node.text)
        strings.append("".join(text_parts))
    return strings


def _first_sheet_path(zbook):
    # type: (zipfile.ZipFile) -> str
    workbook = ET.fromstring(zbook.read("xl/workbook.xml"))
    rels = ET.fromstring(zbook.read("xl/_rels/workbook.xml.rels"))
    rid = None
    for sheet in workbook.findall(_NS_MAIN + "sheets/" + _NS_MAIN + "sheet"):
        rid = sheet.get(_NS_OFFICE_REL + "id")
        if rid:
            break
    if not rid:
        return "xl/worksheets/sheet1.xml"
    for rel in rels:
        if rel.get("Id") == rid:
            target = rel.get("Target") or "worksheets/sheet1.xml"
            if target.startswith("/"):
                return target.lstrip("/")
            return "xl/" + target.lstrip("/")
    return "xl/worksheets/sheet1.xml"


def _cell_value(cell, shared):
    # type: (ET.Element, List[str]) -> str
    cell_type = cell.get("t")
    if cell_type == "inlineStr":
        text_node = cell.find(_NS_MAIN + "is/" + _NS_MAIN + "t")
        return text_node.text if text_node is not None and text_node.text else ""
    value_node = cell.find(_NS_MAIN + "v")
    if value_node is None or value_node.text is None:
        return ""
    raw = value_node.text
    if cell_type == "s":
        try:
            return shared[int(raw)]
        except (ValueError, IndexError):
            return ""
    return raw


def read_xlsx_sheet_rows(path, min_row=1):
    # type: (str, int) -> List[Dict[int, str]]
    """Строки листа: список словарей {номер_колонки: текст}."""
    if not os.path.isfile(path):
        return []
    try:
        with zipfile.ZipFile(path, "r") as zbook:
            shared = _load_shared_strings(zbook)
            sheet_path = _first_sheet_path(zbook)
            root = ET.fromstring(zbook.read(sheet_path))
    except (OSError, zipfile.BadZipFile, ET.ParseError, KeyError) as exc:
        _logger().warning("Не удалось прочитать %s: %s", path, exc)
        return []

    rows = {}  # type: Dict[int, Dict[int, str]]
    for row in root.findall(".//" + _NS_MAIN + "sheetData/" + _NS_MAIN + "row"):
        row_num = int(row.get("r") or "0")
        if row_num < min_row:
            continue
        cells = {}
        for cell in row.findall(_NS_MAIN + "c"):
            ref = cell.get("r") or ""
            if not ref:
                continue
            col_letters, _row = _xlsx_col_row(ref)
            col_index = _xlsx_col_index(col_letters)
            cells[col_index] = _cell_value(cell, shared).strip()
        if cells:
            rows[row_num] = cells
    return [rows[key] for key in sorted(rows)]


def read_drivers_xlsx(path):
    # type: (str) -> List[Tuple[str, str, str]]
    """Список (plate_key, plate_display, driver_name) из ``водители.xlsx``."""
    out = []  # type: List[Tuple[str, str, str]]
    for cells in read_xlsx_sheet_rows(path, min_row=2):
        plate = cells.get(1, "")
        name = cells.get(2, "")
        if not plate or not name:
            continue
        if name.startswith("←"):
            continue
        plate_key = norm.normalize_plate(plate)
        if not plate_key:
            continue
        out.append((plate_key, plate, name))
    return out


# ---------------------------------------------------------------------------
# Сбор исходных записей
# ---------------------------------------------------------------------------


def _open_legacy_db(path):
    # type: (str) -> Optional[sqlite3.Connection]
    if not os.path.isfile(path):
        return None
    conn = sqlite3.connect(str(path))
    conn.row_factory = sqlite3.Row
    return conn


def iter_gsm_vehicles(conn):
    # type: (sqlite3.Connection) -> Iterator[Dict[str, Any]]
    """Строки для ``gsm_vehicles`` из единой базы."""
    if _table_exists(conn, "gsm_departures"):
        sql = (
            "SELECT DISTINCT plate, vehicle_make, inventory_no, place "
            "FROM gsm_departures WHERE TRIM(plate) != ''"
        )
        for row in conn.execute(sql):
            yield {
                "source": "gsm_departures",
                "plate": row["plate"],
                "brand_model": row["vehicle_make"] or "",
                "inventory_no": row["inventory_no"] or "",
                "section": row["place"] or "",
            }
    if _table_exists(conn, "gsm_waybills"):
        sql = (
            "SELECT DISTINCT vehicle_reg, place FROM gsm_waybills "
            "WHERE TRIM(vehicle_reg) != ''"
        )
        for row in conn.execute(sql):
            inventory_no, plate = split_vehicle_reg(row["vehicle_reg"])
            if not plate:
                continue
            yield {
                "source": "gsm_waybills",
                "plate": plate,
                "brand_model": "",
                "inventory_no": inventory_no,
                "section": row["place"] or "",
            }


def iter_tire_vehicles(tire_db_path):
    # type: (str) -> Iterator[Dict[str, Any]]
    legacy = _open_legacy_db(tire_db_path)
    if legacy is None:
        return
    try:
        if not _table_exists(legacy, "vehicles"):
            return
        for row in legacy.execute("SELECT * FROM vehicles"):
            yield {
                "source": "tire_vehicles",
                "plate": row["gos_number"],
                "brand_model": row["brand_model"] or "",
                "inventory_no": row["inventory_number"] or "",
                "section": "",
                "odometer_current": int(row["odometer_current"] or 0),
                "tire_slots": int(row["tire_slots"] if row["tire_slots"] is not None else 4),
                "notes": row["notes"] or "",
            }
    finally:
        legacy.close()


def iter_fleet_tehnika(fleet_db_path):
    # type: (str) -> Iterator[Dict[str, Any]]
    legacy = _open_legacy_db(fleet_db_path)
    if legacy is None:
        return
    try:
        if not _table_exists(legacy, "tehnika"):
            return
        for row in legacy.execute("SELECT * FROM tehnika"):
            yield {
                "source": "fleet_tehnika",
                "plate": row["gosnomer"],
                "brand_model": row["model"] or "",
                "inventory_no": "",
                "section": "",
                "vin": row["vin"] or "",
                "year": row["god_vypuska"],
                "fuel_norm": row["norma_rashoda"],
                "fuel_type": row["tip_topliva"] or "",
            }
    finally:
        legacy.close()


def iter_gsm_drivers(conn):
    # type: (sqlite3.Connection) -> Iterator[Dict[str, Any]]
    if _table_exists(conn, "gsm_waybills"):
        sql = (
            "SELECT DISTINCT driver_name, personnel_number, place "
            "FROM gsm_waybills WHERE TRIM(driver_name) != ''"
        )
        for row in conn.execute(sql):
            yield {
                "source": "gsm_waybills",
                "name": row["driver_name"],
                "personnel_number": row["personnel_number"] or "",
                "section": row["place"] or "",
                "snils": "",
                "license_no": "",
            }
    if _table_exists(conn, "gsm_departures"):
        sql = (
            "SELECT DISTINCT driver_name, place FROM gsm_departures "
            "WHERE TRIM(driver_name) != ''"
        )
        for row in conn.execute(sql):
            yield {
                "source": "gsm_departures",
                "name": row["driver_name"],
                "personnel_number": "",
                "section": row["place"] or "",
                "snils": "",
                "license_no": "",
            }


def iter_fleet_voditeli(fleet_db_path):
    # type: (str) -> Iterator[Dict[str, Any]]
    legacy = _open_legacy_db(fleet_db_path)
    if legacy is None:
        return
    try:
        if not _table_exists(legacy, "voditeli"):
            return
        for row in legacy.execute("SELECT * FROM voditeli"):
            yield {
                "source": "fleet_voditeli",
                "name": row["fio"],
                "personnel_number": "",
                "section": row["uchastok"] or "",
                "snils": row["snils"] or "",
                "license_no": row["vod_udostoverenie"] or "",
            }
    finally:
        legacy.close()


def iter_section_strings(conn):
    # type: (sqlite3.Connection) -> Iterator[Tuple[str, str]]
    """Пары (исходная строка, источник) для ``master_sections``."""
    if _table_exists(conn, "gsm_waybills"):
        for row in conn.execute(
            "SELECT DISTINCT place FROM gsm_waybills WHERE TRIM(place) != ''"
        ):
            yield row[0], "gsm_waybills.place"
    if _table_exists(conn, "gsm_departures"):
        for row in conn.execute(
            "SELECT DISTINCT place FROM gsm_departures WHERE TRIM(place) != ''"
        ):
            yield row[0], "gsm_departures.place"
        for row in conn.execute(
            "SELECT DISTINCT subdivision FROM gsm_departures "
            "WHERE TRIM(subdivision) != ''"
        ):
            yield row[0], "gsm_departures.subdivision"
    if _table_exists(conn, "fleet_waybills"):
        for row in conn.execute(
            "SELECT DISTINCT uchastok FROM fleet_waybills WHERE TRIM(uchastok) != ''"
        ):
            yield row[0], "fleet_waybills.uchastok"
    if _table_exists(conn, "master_drivers"):
        for row in conn.execute(
            "SELECT DISTINCT section FROM master_drivers WHERE TRIM(section) != ''"
        ):
            yield row[0], "master_drivers.section"
    if _table_exists(conn, "master_vehicles"):
        for row in conn.execute(
            "SELECT DISTINCT section FROM master_vehicles WHERE TRIM(section) != ''"
        ):
            yield row[0], "master_vehicles.section"


# ---------------------------------------------------------------------------
# Конфликты
# ---------------------------------------------------------------------------


def _conflict_exists(conn, entity, entity_key, field):
    # type: (sqlite3.Connection, str, str, str) -> bool
    row = conn.execute(
        "SELECT 1 FROM app_sync_conflicts "
        "WHERE entity = ? AND entity_key = ? AND field = ? AND status = ?",
        (entity, entity_key, field, "новый"),
    ).fetchone()
    return row is not None


def _record_conflict(
    conn,
    entity,
    entity_key,
    field,
    source_a,
    value_a,
    source_b,
    value_b,
    note="",
):
    # type: (sqlite3.Connection, str, str, str, str, str, str, str, str) -> bool
    if not value_a or not value_b:
        return False
    if norm.normalize_key(value_a) == norm.normalize_key(value_b):
        return False
    if field == "alternate_inventory":
        row = conn.execute(
            "SELECT 1 FROM app_sync_conflicts WHERE entity = ? AND entity_key = ? "
            "AND field = ? AND value_b = ? AND status = ?",
            (entity, entity_key, field, value_b, "новый"),
        ).fetchone()
        if row is not None:
            return False
    elif _conflict_exists(conn, entity, entity_key, field):
        return False
    conn.execute(
        "INSERT INTO app_sync_conflicts "
        "(entity, entity_key, field, source_a, value_a, source_b, value_b, status, note) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (
            entity,
            entity_key,
            field,
            source_a,
            value_a,
            source_b,
            value_b,
            "новый",
            note or "",
        ),
    )
    return True


def _inventory_map_from_records(records):
    # type: (List[Dict[str, Any]]) -> Dict[str, str]
    """Нормализованный инвентарный ключ → исходное написание."""
    inv_map = {}  # type: Dict[str, str]
    for rec in records:
        inv = rec.get("inventory_no")
        if inv is None:
            continue
        text = str(inv).strip()
        if not text:
            continue
        key = norm.normalize_inventory(text)
        if key and key not in inv_map:
            inv_map[key] = text
    return inv_map


def _pick_primary_inventory(records, inv_map):
    # type: (List[Dict[str, Any]], Dict[str, str]) -> Tuple[str, str]
    for rec in records:
        if rec.get("source") != "gsm_departures":
            continue
        text = str(rec.get("inventory_no") or "").strip()
        if not text:
            continue
        key = norm.normalize_inventory(text)
        if key:
            return key, text
    if not inv_map:
        return "", ""
    key = sorted(inv_map.keys())[0]
    return key, inv_map[key]


def _register_alternate_inventories(
    conn, plate_key, primary_key, primary_display, inv_map, stats
):
    # type: (sqlite3.Connection, str, str, str, Dict[str, str], Dict[str, int]) -> None
    for key, display in inv_map.items():
        if key == primary_key:
            continue
        if _record_conflict(
            conn,
            "vehicle",
            plate_key,
            "alternate_inventory",
            "master_vehicles.inventory_no",
            primary_display,
            "gsm_journal",
            display,
            note="Дополнительный инвентарный номер для госномера %s"
            % plate_key,
        ):
            stats["conflicts_new"] += 1


def list_alternate_inventories(conn, plate_key=None):
    # type: (sqlite3.Connection, Optional[str]) -> List[Dict[str, Any]]
    """Дополнительные инвентарные номера (поле ``alternate_inventory``)."""
    sql = [
        "SELECT id, entity_key, value_a, value_b, source_b, note, status",
        "FROM app_sync_conflicts",
        "WHERE entity = ? AND field = ? AND status = ?",
    ]
    params = ["vehicle", "alternate_inventory", "новый"]  # type: List[Any]
    if plate_key:
        sql.append("AND entity_key = ?")
        params.append(str(plate_key))
    sql.append("ORDER BY entity_key, value_b")
    rows = conn.execute(" ".join(sql), tuple(params)).fetchall()
    return [dict(row) for row in rows]


# ---------------------------------------------------------------------------
# Слияние
# ---------------------------------------------------------------------------


_VEHICLE_FIELDS = (
    "brand_model",
    "inventory_no",
    "section",
    "odometer_current",
    "tire_slots",
    "vin",
    "year",
    "fuel_norm",
    "fuel_type",
    "notes",
)


def _merge_vehicle_group(conn, plate_key, records, stats):
    # type: (sqlite3.Connection, str, List[Dict[str, Any]], Dict[str, int]) -> bool
    if not plate_key or not records:
        return False

    display_plate = ""
    for rec in records:
        candidate = rec.get("plate")
        if candidate and str(candidate).strip():
            display_plate = norm.format_plate(candidate) or str(candidate).strip()
            break
    if not display_plate:
        display_plate = norm.format_plate(plate_key) or plate_key

    inv_map = _inventory_map_from_records(records)
    primary_inv_key, primary_inv_display = _pick_primary_inventory(records, inv_map)

    merged = {
        "plate": display_plate,
        "plate_key": plate_key,
        "brand_model": "",
        "inventory_no": "",
        "inventory_key": "",
        "section": "",
        "section_key": "",
        "odometer_current": 0,
        "tire_slots": 4,
        "vin": "",
        "year": None,
        "fuel_norm": None,
        "fuel_type": "",
        "notes": "",
    }
    field_source = {}  # type: Dict[str, str]
    for rec in records:
        source = str(rec.get("source") or "")
        for field in _VEHICLE_FIELDS:
            if field == "inventory_no":
                continue
            incoming = rec.get(field)
            if field in ("odometer_current", "tire_slots", "year"):
                if incoming is None:
                    continue
            else:
                incoming = incoming if incoming is not None else ""
                if not str(incoming).strip() and field not in ("odometer_current", "tire_slots"):
                    continue
            current = merged.get(field)
            if field in ("odometer_current", "tire_slots"):
                if not current and incoming:
                    merged[field] = incoming
                    field_source[field] = source
                elif current and incoming and int(current) != int(incoming):
                    if _record_conflict(
                        conn,
                        "vehicle",
                        plate_key,
                        field,
                        field_source.get(field, ""),
                        str(current),
                        source,
                        str(incoming),
                    ):
                        stats["conflicts_new"] += 1
                continue
            if not str(current or "").strip():
                merged[field] = incoming
                field_source[field] = source
            elif norm.normalize_key(str(current)) != norm.normalize_key(str(incoming)):
                if _record_conflict(
                    conn,
                    "vehicle",
                    plate_key,
                    field,
                    field_source.get(field, ""),
                    str(current),
                    source,
                    str(incoming),
                ):
                    stats["conflicts_new"] += 1

    if primary_inv_display:
        merged["inventory_no"] = primary_inv_display
    merged["inventory_key"] = norm.normalize_inventory(merged.get("inventory_no"))
    merged["section_key"] = norm.normalize_section(merged.get("section"))

    row = conn.execute(
        "SELECT * FROM master_vehicles WHERE plate_key = ?", (plate_key,)
    ).fetchone()

    if row is None:
        conn.execute(
            "INSERT INTO master_vehicles ("
            "plate, plate_key, brand_model, inventory_no, inventory_key, "
            "section, section_key, odometer_current, tire_slots, vin, year, "
            "fuel_norm, fuel_type, notes, updated_at"
            ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, datetime('now'))",
            (
                merged["plate"],
                plate_key,
                merged["brand_model"] or "",
                merged["inventory_no"] or "",
                merged["inventory_key"] or "",
                merged["section"] or "",
                merged["section_key"] or "",
                int(merged["odometer_current"] or 0),
                int(merged["tire_slots"] if merged["tire_slots"] is not None else 4),
                merged["vin"] or "",
                merged["year"],
                merged["fuel_norm"],
                merged["fuel_type"] or "",
                merged["notes"] or "",
            ),
        )
        _register_alternate_inventories(
            conn, plate_key, primary_inv_key, primary_inv_display, inv_map, stats
        )
        return True

    updates = []
    params = []  # type: List[Any]
    for field in _VEHICLE_FIELDS:
        if field == "inventory_no":
            continue
        if _is_manual(conn, "vehicle", plate_key, field):
            continue
        new_val = merged.get(field)
        old_val = row[field]
        if field in ("odometer_current", "tire_slots"):
            if new_val and int(new_val) != int(old_val or 0):
                if not old_val:
                    updates.append("%s = ?" % field)
                    params.append(int(new_val))
            continue
        if new_val is None:
            continue
        new_text = str(new_val).strip()
        old_text = str(old_val or "").strip()
        if not new_text:
            continue
        if not old_text:
            updates.append("%s = ?" % field)
            params.append(new_val)
        elif norm.normalize_key(old_text) != norm.normalize_key(new_text):
            if _record_conflict(
                conn,
                "vehicle",
                plate_key,
                field,
                "master_vehicles",
                old_text,
                "sync",
                new_text,
            ):
                stats["conflicts_new"] += 1

    inv_key = norm.normalize_inventory(merged.get("inventory_no"))
    sec_key = norm.normalize_section(merged.get("section"))
    if inv_key and not row["inventory_key"] and not _is_manual(
        conn, "vehicle", plate_key, "inventory_key"
    ):
        updates.append("inventory_key = ?")
        params.append(inv_key)
    if sec_key and not row["section_key"] and not _is_manual(
        conn, "vehicle", plate_key, "section_key"
    ):
        updates.append("section_key = ?")
        params.append(sec_key)

    if primary_inv_display and not row["inventory_no"]:
        if not _is_manual(conn, "vehicle", plate_key, "inventory_no"):
            updates.append("inventory_no = ?")
            params.append(primary_inv_display)
            updates.append("inventory_key = ?")
            params.append(primary_inv_key)

    if updates:
        updates.append("updated_at = datetime('now')")
        params.append(plate_key)
        conn.execute(
            "UPDATE master_vehicles SET %s WHERE plate_key = ?"
            % ", ".join(updates),
            tuple(params),
        )
        changed = True
    else:
        changed = False

    _register_alternate_inventories(
        conn, plate_key, primary_inv_key, primary_inv_display, inv_map, stats
    )
    return changed or stats["conflicts_new"] > 0


_DRIVER_FIELDS = (
    "personnel_number",
    "snils",
    "license_no",
    "section",
)


def _driver_keys(name, section):
    # type: (str, str) -> Tuple[str, str]
    return norm.normalize_name(name), norm.normalize_section(section)


def _merge_driver_group(conn, name_key, section_key, records, stats):
    # type: (sqlite3.Connection, str, str, List[Dict[str, Any]], Dict[str, int]) -> bool
    if not name_key or not records:
        return False

    display_name = norm.first_non_empty(*(rec.get("name") for rec in records)) or ""
    display_section = norm.first_non_empty(*(rec.get("section") for rec in records)) or ""
    merged = {
        "name": display_name,
        "name_key": name_key,
        "section": display_section,
        "section_key": section_key,
        "personnel_number": "",
        "snils": "",
        "snils_key": "",
        "license_no": "",
    }
    field_source = {}  # type: Dict[str, str]

    for rec in records:
        source = str(rec.get("source") or "")
        for field in _DRIVER_FIELDS:
            incoming = rec.get(field)
            if incoming is None:
                continue
            incoming_text = str(incoming).strip()
            if not incoming_text:
                continue
            current = str(merged.get(field) or "").strip()
            if field == "snils":
                incoming_norm = norm.normalize_snils(incoming_text)
                current_norm = norm.normalize_snils(current) if current else ""
                if not current_norm:
                    merged[field] = incoming_text
                    merged["snils_key"] = incoming_norm
                    field_source[field] = source
                elif incoming_norm and current_norm != incoming_norm:
                    if _record_conflict(
                        conn,
                        "driver",
                        "%s|%s" % (name_key, section_key),
                        field,
                        field_source.get(field, ""),
                        current,
                        source,
                        incoming_text,
                    ):
                        stats["conflicts_new"] += 1
                continue
            if not current:
                merged[field] = incoming_text
                field_source[field] = source
            elif norm.normalize_key(current) != norm.normalize_key(incoming_text):
                if _record_conflict(
                    conn,
                    "driver",
                    "%s|%s" % (name_key, section_key),
                    field,
                    field_source.get(field, ""),
                    current,
                    source,
                    incoming_text,
                ):
                    stats["conflicts_new"] += 1

    entity_key = "%s|%s" % (name_key, section_key)
    row = conn.execute(
        "SELECT * FROM master_drivers WHERE name_key = ? AND section_key = ?",
        (name_key, section_key),
    ).fetchone()

    if row is None:
        conn.execute(
            "INSERT INTO master_drivers ("
            "name, name_key, personnel_number, snils, snils_key, license_no, "
            "section, section_key, updated_at"
            ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, datetime('now'))",
            (
                merged["name"],
                name_key,
                merged["personnel_number"] or "",
                merged["snils"] or "",
                merged["snils_key"] or norm.normalize_snils(merged["snils"]),
                merged["license_no"] or "",
                merged["section"] or "",
                section_key,
            ),
        )
        return True

    updates = []
    params = []  # type: List[Any]
    for field in ("personnel_number", "snils", "license_no", "section"):
        if _is_manual(conn, "driver", entity_key, field):
            continue
        new_val = merged.get(field)
        if not str(new_val or "").strip():
            continue
        old_val = row[field]
        if not str(old_val or "").strip():
            updates.append("%s = ?" % field)
            params.append(new_val)
        elif field == "snils":
            if norm.normalize_snils(old_val) != norm.normalize_snils(new_val):
                if _record_conflict(
                    conn,
                    "driver",
                    entity_key,
                    field,
                    "master_drivers",
                    str(old_val),
                    "sync",
                    str(new_val),
                ):
                    stats["conflicts_new"] += 1
        elif norm.normalize_key(str(old_val)) != norm.normalize_key(str(new_val)):
            if _record_conflict(
                conn,
                "driver",
                entity_key,
                field,
                "master_drivers",
                str(old_val),
                "sync",
                str(new_val),
            ):
                stats["conflicts_new"] += 1

    if merged.get("snils") and not row["snils_key"]:
        updates.append("snils_key = ?")
        params.append(norm.normalize_snils(merged["snils"]))

    if updates:
        updates.append("updated_at = datetime('now')")
        params.extend([name_key, section_key])
        conn.execute(
            "UPDATE master_drivers SET %s WHERE name_key = ? AND section_key = ?"
            % ", ".join(updates),
            tuple(params),
        )
        return True
    return False


def _upsert_section(conn, raw_name, source_label):
    # type: (sqlite3.Connection, str, str) -> bool
    name_key = norm.normalize_section(raw_name)
    if not name_key:
        return False
    row = conn.execute(
        "SELECT id, name FROM master_sections WHERE name_key = ?", (name_key,)
    ).fetchone()
    if row is None:
        conn.execute(
            "INSERT INTO master_sections (name, name_key, notes) VALUES (?, ?, ?)",
            (raw_name.strip(), name_key, source_label),
        )
        return True
    if not str(row["name"] or "").strip():
        conn.execute(
            "UPDATE master_sections SET name = ? WHERE name_key = ?",
            (raw_name.strip(), name_key),
        )
        return True
    return False


def _vehicle_section_by_plate(conn):
    # type: (sqlite3.Connection) -> Dict[str, str]
    mapping = {}  # type: Dict[str, str]
    for row in conn.execute(
        "SELECT plate_key, section FROM master_vehicles WHERE TRIM(section) != ''"
    ):
        mapping[str(row["plate_key"])] = row["section"]
    return mapping


def sync_masters(
    conn,
    drivers_xlsx=None,
    tire_db_path=None,
    fleet_db_path=None,
):
    # type: (sqlite3.Connection, Optional[str], Optional[str], Optional[str]) -> SyncResult
    """Сводит справочники в ``master_*`` (идемпотентно)."""
    logger = _logger()
    drivers_xlsx = drivers_xlsx or default_driver_xlsx_path()
    tire_db_path = tire_db_path or default_tire_db_path()
    fleet_db_path = fleet_db_path or default_fleet_db_path()

    vehicle_groups = {}  # type: Dict[str, List[Dict[str, Any]]]
    for rec in iter_gsm_vehicles(conn):
        key = norm.normalize_plate(rec.get("plate"))
        if not key:
            continue
        vehicle_groups.setdefault(key, []).append(rec)
    for rec in iter_tire_vehicles(tire_db_path):
        key = norm.normalize_plate(rec.get("plate"))
        if not key:
            continue
        vehicle_groups.setdefault(key, []).append(rec)
    for rec in iter_fleet_tehnika(fleet_db_path):
        key = norm.normalize_plate(rec.get("plate"))
        if not key:
            continue
        vehicle_groups.setdefault(key, []).append(rec)

    stats = {"conflicts_new": 0}
    vehicles_changed = 0
    for plate_key, group in vehicle_groups.items():
        if _merge_vehicle_group(conn, plate_key, group, stats):
            vehicles_changed += 1

    driver_groups = {}  # type: Dict[Tuple[str, str], List[Dict[str, Any]]]
    for rec in iter_gsm_drivers(conn):
        name_key, section_key = _driver_keys(rec.get("name"), rec.get("section"))
        if not name_key:
            continue
        driver_groups.setdefault((name_key, section_key), []).append(rec)
    for rec in iter_fleet_voditeli(fleet_db_path):
        name_key, section_key = _driver_keys(rec.get("name"), rec.get("section"))
        if not name_key:
            continue
        driver_groups.setdefault((name_key, section_key), []).append(rec)

    plate_sections = _vehicle_section_by_plate(conn)
    for plate_key, plate_display, driver_name in read_drivers_xlsx(drivers_xlsx):
        section = plate_sections.get(plate_key, "")
        rec = {
            "source": "водители.xlsx",
            "name": driver_name,
            "personnel_number": "",
            "section": section,
            "snils": "",
            "license_no": "",
            "plate_key": plate_key,
        }
        name_key, section_key = _driver_keys(driver_name, section)
        if not name_key:
            continue
        driver_groups.setdefault((name_key, section_key), []).append(rec)

    drivers_changed = 0
    for (name_key, section_key), group in driver_groups.items():
        if _merge_driver_group(conn, name_key, section_key, group, stats):
            drivers_changed += 1

    sections_changed = 0
    seen_sections = set()  # type: Set[str]
    for raw, label in iter_section_strings(conn):
        key = norm.normalize_section(raw)
        if not key or key in seen_sections:
            continue
        seen_sections.add(key)
        if _upsert_section(conn, raw, label):
            sections_changed += 1

    open_conflicts = conn.execute(
        "SELECT COUNT(*) FROM app_sync_conflicts WHERE status = ?", ("новый",)
    ).fetchone()[0]

    core_db.set_state(conn, STATE_LAST_SYNC, conn.execute("SELECT datetime('now')").fetchone()[0])
    actions.log_action(
        conn,
        "sync_masters",
        target="master_*",
        detail=json.dumps(
            {
                "vehicles": vehicles_changed,
                "drivers": drivers_changed,
                "sections": sections_changed,
                "groups_vehicles": len(vehicle_groups),
                "groups_drivers": len(driver_groups),
            },
            ensure_ascii=False,
        ),
        section="sync",
    )
    logger.info(
        "Синхронизация: техника %d/%d, водители %d/%d, участки %d",
        vehicles_changed,
        len(vehicle_groups),
        drivers_changed,
        len(driver_groups),
        sections_changed,
    )

    return SyncResult(
        vehicles_merged=len(vehicle_groups),
        drivers_merged=len(driver_groups),
        sections_merged=sections_changed,
        conflicts_new=int(stats["conflicts_new"]),
        conflicts_total_open=int(open_conflicts),
    )


def collect_conflicts_for_dialog(conn, entity=None, status="новый", limit=500):
    # type: (sqlite3.Connection, Optional[str], str, int) -> List[Dict[str, Any]]
    """Список конфликтов для диалога разрешения (ШАГ 6)."""
    sql = [
        "SELECT id, created_at, entity, entity_key, field, source_a, value_a, "
        "source_b, value_b, status, note",
        "FROM app_sync_conflicts",
    ]
    where = ["status = ?"]
    params = [status]  # type: List[Any]
    if entity:
        where.append("entity = ?")
        params.append(str(entity))
    sql.append("WHERE " + " AND ".join(where))
    sql.append("ORDER BY entity, entity_key, field, id")
    sql.append("LIMIT ?")
    params.append(int(limit))
    rows = conn.execute(" ".join(sql), tuple(params)).fetchall()
    return [dict(row) for row in rows]
