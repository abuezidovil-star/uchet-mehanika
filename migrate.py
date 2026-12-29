# -*- coding: utf-8 -*-
"""Миграция трёх legacy-баз (A/B/C) в единую ``data/uchet.db``.

Соответствие таблиц — ``docs/conflicts.md`` (раздел 1.6) и ``core/db.py``;
при расхождении с документом доверяем коду (например, ``tire_installations``
→ ``tire_installations``, а не ``tire_tire_installations``).

Python 3.8, только стандартная библиотека.
"""

from __future__ import print_function

import argparse
import os
import sqlite3
import sys
from typing import Any, Dict, List, Optional, Sequence, Tuple

from core import actions, backup, db as core_db, log as core_log, norm, paths

STATE_KEY = "migration.legacy_import_v1"

# Прямые копии (одинаковые колонки или подмножество целевой таблицы).
_GSM_COPY = (
    ("meta", "gsm_meta"),
    ("uploads", "gsm_uploads"),
    ("file_hashes", "gsm_file_hashes"),
    ("notices", "gsm_notices"),
)

_TIRE_COPY = (
    ("tires", "tire_tires"),
    ("tire_installations", "tire_installations"),
    ("batteries", "tire_batteries"),
    ("battery_installations", "tire_battery_installations"),
    ("settings", "tire_settings"),
    ("odometer_readings", "tire_odometer_readings"),
    ("equipment", "tire_equipment"),
    ("equipment_installations", "tire_equipment_installations"),
)

_FLEET_COPY = (
    ("putevye_listy", "fleet_waybills"),
    ("zhurnal_gsm", "fleet_gsm_journal"),
)


class MigrationError(RuntimeError):
    """Ошибка миграции или повторный запуск."""


class ReconcileRow(object):
    __slots__ = ("source", "old_table", "new_table", "src_count", "dst_count")

    def __init__(self, source, old_table, new_table, src_count, dst_count):
        self.source = source
        self.old_table = old_table
        self.new_table = new_table
        self.src_count = int(src_count)
        self.dst_count = int(dst_count)

    @property
    def ok(self):
        return self.src_count == self.dst_count


def _logger():
    return core_log.get_logger("migrate")


def default_paths():
    # type: () -> Dict[str, str]
    root = paths.project_root()
    return {
        "gsm": os.path.join(root, "sources", "A_zhurnaly_gsm", "data", "journals.db"),
        "tire": os.path.join(root, "data.db"),
        "fleet": os.path.join(root, "data", "fleet.db"),
    }


def _table_exists(conn, name):
    # type: (sqlite3.Connection, str) -> bool
    row = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type IN ('table', 'view') AND name = ?",
        (str(name),),
    ).fetchone()
    return row is not None


def _count(conn, table):
    # type: (sqlite3.Connection, str) -> int
    if not _table_exists(conn, table):
        return 0
    row = conn.execute("SELECT COUNT(*) FROM %s" % table).fetchone()
    return int(row[0] if row else 0)


def _columns(conn, table):
    # type: (sqlite3.Connection, str) -> List[str]
    rows = conn.execute("PRAGMA table_info(%s)" % table).fetchall()
    return [str(row[1]) for row in rows]


def _check_integrity(path, label):
    # type: (str, str) -> None
    if not os.path.isfile(path):
        return
    ok, message = backup.integrity_check(path)
    if not ok:
        raise MigrationError(
            "%s: integrity_check не пройден (%s): %s" % (label, path, message)
        )
    _logger().info("%s: integrity_check ok (%s)", label, path)


def _open_source(path):
    # type: (str) -> sqlite3.Connection
    conn = sqlite3.connect(str(path))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def _copy_table(
    src,
    src_table,
    dst,
    dst_table,
    inserted,
    reconcile,
    source_label,
    id_map=None,
    fk_maps=None,
):
    # type: (sqlite3.Connection, str, sqlite3.Connection, str, int, List[ReconcileRow], str, Optional[Dict[int, int]], Optional[Dict[str, Dict[int, int]]]) -> int
    """Копирует строки; возвращает число вставленных строк."""
    src_count = _count(src, src_table)
    if src_count == 0:
        reconcile.append(ReconcileRow(source_label, src_table, dst_table, 0, 0))
        return 0

    src_cols = _columns(src, src_table)
    dst_cols = _columns(dst, dst_table)
    use_cols = [col for col in src_cols if col in dst_cols]
    if "id" in src_cols and "id" in dst_cols and "id" not in use_cols:
        use_cols = ["id"] + use_cols

    placeholders = ", ".join("?" for _ in use_cols)
    col_sql = ", ".join(use_cols)
    select_sql = "SELECT %s FROM %s" % (col_sql, src_table)
    insert_sql = "INSERT INTO %s (%s) VALUES (%s)" % (dst_table, col_sql, placeholders)

    count = 0
    for row in src.execute(select_sql):
        values = []
        for col in use_cols:
            val = row[col]
            if fk_maps and col in fk_maps and val is not None:
                mapping = fk_maps[col]
                val = mapping.get(int(val), val)
            values.append(val)
        try:
            dst.execute(insert_sql, tuple(values))
            count += 1
            if id_map is not None and "id" in use_cols:
                old_id = row["id"]
                new_id = dst.execute("SELECT last_insert_rowid()").fetchone()[0]
                id_map[int(old_id)] = int(new_id)
        except sqlite3.IntegrityError:
            if id_map is not None and "id" in use_cols:
                old_id = int(row["id"])
                if old_id in id_map:
                    count += 1
                    continue
            raise
    inserted += count
    reconcile.append(ReconcileRow(source_label, src_table, dst_table, src_count, count))
    return count


def _migrate_gsm_waybills(src, dst, reconcile):
    # type: (sqlite3.Connection, sqlite3.Connection, List[ReconcileRow]) -> None
    table = "waybills"
    target = "gsm_waybills"
    src_count = _count(src, table)
    if src_count == 0:
        reconcile.append(ReconcileRow("A", table, target, 0, 0))
        return
    sql = (
        "INSERT INTO gsm_waybills ("
        "id, upload_id, period, place, place_key, waybill_number, waybill_key, "
        "issue_date, issue_label, driver_name, personnel_number, vehicle_reg, "
        "vehicle_key, driver_receipt, dispatcher_accept, mileage_km"
        ") VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"
    )
    n = 0
    for row in src.execute("SELECT * FROM waybills"):
        dst.execute(
            sql,
            (
                row["id"],
                row["upload_id"],
                row["period"],
                row["place"],
                norm.normalize_section(row["place"]),
                row["waybill_number"],
                row["waybill_key"],
                row["issue_date"],
                row["issue_label"],
                row["driver_name"],
                row["personnel_number"],
                row["vehicle_reg"],
                norm.normalize_plate(row["vehicle_reg"]),
                row["driver_receipt"],
                row["dispatcher_accept"],
                row["mileage_km"],
            ),
        )
        n += 1
    reconcile.append(ReconcileRow("A", table, target, src_count, n))


def _migrate_gsm_departures(src, dst, reconcile):
    # type: (sqlite3.Connection, sqlite3.Connection, List[ReconcileRow]) -> None
    table = "departures"
    target = "gsm_departures"
    src_count = _count(src, table)
    if src_count == 0:
        reconcile.append(ReconcileRow("A", table, target, 0, 0))
        return
    cols = _columns(dst, target)
    placeholders = ", ".join("?" for _ in cols)
    col_sql = ", ".join(cols)
    insert_sql = "INSERT INTO gsm_departures (%s) VALUES (%s)" % (col_sql, placeholders)
    n = 0
    for row in src.execute("SELECT * FROM departures"):
        data = dict(row)
        data["place_key"] = norm.normalize_section(row["place"])
        data["plate_key"] = norm.normalize_plate(row["plate"])
        data["inventory_key"] = norm.normalize_inventory(row["inventory_no"])
        values = [data.get(col) for col in cols]
        dst.execute(insert_sql, tuple(values))
        n += 1
    reconcile.append(ReconcileRow("A", table, target, src_count, n))


def _insert_master_vehicle_a(row, dst):
    # type: (sqlite3.Row, sqlite3.Connection) -> None
    dst.execute(
        "INSERT INTO master_vehicles ("
        "plate, plate_key, brand_model, inventory_no, inventory_key, "
        "section, section_key, legacy_gsm_id, notes"
        ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (
            row["plate"],
            norm.normalize_plate(row["plate"]),
            row["vehicle_make"],
            row["inventory_no"],
            norm.normalize_inventory(row["inventory_no"]),
            row["place"],
            norm.normalize_section(row["place"]),
            row["id"],
            "",
        ),
    )


def _upsert_master_vehicle_b(row, dst, vehicle_map):
    # type: (sqlite3.Row, sqlite3.Connection, Dict[int, int]) -> None
    old_id = int(row["id"])
    plate_key = norm.normalize_plate(row["gos_number"])
    existing = dst.execute(
        "SELECT id FROM master_vehicles WHERE plate_key = ?", (plate_key,)
    ).fetchone()
    if existing is not None:
        vehicle_map[old_id] = int(existing[0])
        return
    try:
        dst.execute(
            "INSERT INTO master_vehicles ("
            "id, plate, plate_key, brand_model, inventory_no, inventory_key, "
            "odometer_current, tire_slots, notes"
            ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (
                old_id,
                row["gos_number"],
                plate_key,
                row["brand_model"],
                row["inventory_number"] or "",
                norm.normalize_inventory(row["inventory_number"]),
                int(row["odometer_current"] or 0),
                int(row["tire_slots"] if row["tire_slots"] is not None else 4),
                row["notes"] or "",
            ),
        )
        vehicle_map[old_id] = old_id
    except sqlite3.IntegrityError:
        dst.execute(
            "INSERT INTO master_vehicles ("
            "plate, plate_key, brand_model, inventory_no, inventory_key, "
            "odometer_current, tire_slots, notes"
            ") VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (
                row["gos_number"],
                plate_key,
                row["brand_model"],
                row["inventory_number"] or "",
                norm.normalize_inventory(row["inventory_number"]),
                int(row["odometer_current"] or 0),
                int(row["tire_slots"] if row["tire_slots"] is not None else 4),
                row["notes"] or "",
            ),
        )
        vehicle_map[old_id] = int(
            dst.execute("SELECT last_insert_rowid()").fetchone()[0]
        )


def _upsert_master_vehicle_c(row, dst, vehicle_map):
    # type: (sqlite3.Row, sqlite3.Connection, Dict[int, int]) -> None
    old_id = int(row["id"])
    plate_key = norm.normalize_plate(row["gosnomer"])
    existing = dst.execute(
        "SELECT id FROM master_vehicles WHERE plate_key = ?", (plate_key,)
    ).fetchone()
    if existing is not None:
        vehicle_map[old_id] = int(existing[0])
        return
    try:
        dst.execute(
            "INSERT INTO master_vehicles ("
            "id, plate, plate_key, brand_model, vin, year, fuel_norm, fuel_type"
            ") VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (
                old_id,
                row["gosnomer"],
                plate_key,
                row["model"] or "",
                row["vin"] or "",
                row["god_vypuska"],
                row["norma_rashoda"],
                row["tip_topliva"] or "",
            ),
        )
        vehicle_map[old_id] = old_id
    except sqlite3.IntegrityError:
        dst.execute(
            "INSERT INTO master_vehicles ("
            "plate, plate_key, brand_model, vin, year, fuel_norm, fuel_type"
            ") VALUES (?, ?, ?, ?, ?, ?, ?)",
            (
                row["gosnomer"],
                plate_key,
                row["model"] or "",
                row["vin"] or "",
                row["god_vypuska"],
                row["norma_rashoda"],
                row["tip_topliva"] or "",
            ),
        )
        vehicle_map[old_id] = int(
            dst.execute("SELECT last_insert_rowid()").fetchone()[0]
        )


def _insert_master_driver_a(row, dst):
    # type: (sqlite3.Row, sqlite3.Connection) -> None
    dst.execute(
        "INSERT INTO master_drivers ("
        "name, name_key, personnel_number, section, section_key, legacy_gsm_id, "
        "snils, snils_key, license_no"
        ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (
            row["name"],
            norm.normalize_name(row["name"]),
            row["personnel_number"],
            row["place"],
            norm.normalize_section(row["place"]),
            row["id"],
            "",
            "",
            "",
        ),
    )


def _upsert_master_driver_c(row, dst, driver_map):
    # type: (sqlite3.Row, sqlite3.Connection, Dict[int, int]) -> None
    old_id = int(row["id"])
    name_key = norm.normalize_name(row["fio"])
    section_key = norm.normalize_section(row["uchastok"])
    existing = dst.execute(
        "SELECT id FROM master_drivers WHERE name_key = ? AND section_key = ?",
        (name_key, section_key),
    ).fetchone()
    if existing is not None:
        driver_map[old_id] = int(existing[0])
        return
    try:
        dst.execute(
            "INSERT INTO master_drivers ("
            "id, name, name_key, snils, snils_key, license_no, section, section_key"
            ") VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (
                old_id,
                row["fio"],
                name_key,
                row["snils"] or "",
                norm.normalize_snils(row["snils"]),
                row["vod_udostoverenie"] or "",
                row["uchastok"] or "",
                section_key,
            ),
        )
        driver_map[old_id] = old_id
    except sqlite3.IntegrityError:
        dst.execute(
            "INSERT INTO master_drivers ("
            "name, name_key, snils, snils_key, license_no, section, section_key"
            ") VALUES (?, ?, ?, ?, ?, ?, ?)",
            (
                row["fio"],
                name_key,
                row["snils"] or "",
                norm.normalize_snils(row["snils"]),
                row["vod_udostoverenie"] or "",
                row["uchastok"] or "",
                section_key,
            ),
        )
        driver_map[old_id] = int(
            dst.execute("SELECT last_insert_rowid()").fetchone()[0]
        )


def _migrate_master_table_a(
    src,
    dst,
    src_table,
    reconcile,
    insert_fn,
):
    # type: (sqlite3.Connection, sqlite3.Connection, str, List[ReconcileRow], Any) -> None
    target = "master_vehicles" if src_table == "vehicles" else "master_drivers"
    src_count = _count(src, src_table)
    if src_count == 0:
        reconcile.append(ReconcileRow("A", src_table, target, 0, 0))
        return
    n = 0
    for row in src.execute("SELECT * FROM %s" % src_table):
        insert_fn(row, dst)
        n += 1
    reconcile.append(ReconcileRow("A", src_table, target, src_count, n))


def _migrate_master_vehicles_b(src, dst, reconcile, vehicle_map):
    # type: (sqlite3.Connection, sqlite3.Connection, List[ReconcileRow], Dict[int, int]) -> None
    src_count = _count(src, "vehicles")
    if src_count == 0:
        reconcile.append(ReconcileRow("B", "vehicles", "master_vehicles", 0, 0))
        return
    n = 0
    for row in src.execute("SELECT * FROM vehicles"):
        _upsert_master_vehicle_b(row, dst, vehicle_map)
        n += 1
    reconcile.append(ReconcileRow("B", "vehicles", "master_vehicles", src_count, n))


def _migrate_master_vehicles_c(src, dst, reconcile, vehicle_map):
    # type: (sqlite3.Connection, sqlite3.Connection, List[ReconcileRow], Dict[int, int]) -> None
    src_count = _count(src, "tehnika")
    if src_count == 0:
        reconcile.append(ReconcileRow("C", "tehnika", "master_vehicles", 0, 0))
        return
    n = 0
    for row in src.execute("SELECT * FROM tehnika"):
        _upsert_master_vehicle_c(row, dst, vehicle_map)
        n += 1
    reconcile.append(ReconcileRow("C", "tehnika", "master_vehicles", src_count, n))


def _migrate_master_drivers_c(src, dst, reconcile, driver_map):
    # type: (sqlite3.Connection, sqlite3.Connection, List[ReconcileRow], Dict[int, int]) -> None
    src_count = _count(src, "voditeli")
    if src_count == 0:
        reconcile.append(ReconcileRow("C", "voditeli", "master_drivers", 0, 0))
        return
    n = 0
    for row in src.execute("SELECT * FROM voditeli"):
        _upsert_master_driver_c(row, dst, driver_map)
        n += 1
    reconcile.append(ReconcileRow("C", "voditeli", "master_drivers", src_count, n))


def _remap_fk(value, mapping):
    # type: (Any, Dict[int, int]) -> Any
    if value is None:
        return None
    try:
        key = int(value)
    except (TypeError, ValueError):
        return value
    return mapping.get(key, value)


def _migrate_fleet_copy(src, dst, reconcile, vehicle_map, driver_map):
    # type: (sqlite3.Connection, sqlite3.Connection, List[ReconcileRow], Dict[int, int], Dict[int, int]) -> None
    waybill_map = {}  # type: Dict[int, int]

    src_wb = _count(src, "putevye_listy")
    n_wb = 0
    for row in src.execute("SELECT * FROM putevye_listy"):
        dst.execute(
            "INSERT INTO fleet_waybills (id, nomer, data, uchastok, teh_id, vod_id) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (
                row["id"],
                row["nomer"],
                row["data"],
                row["uchastok"],
                _remap_fk(row["teh_id"], vehicle_map),
                _remap_fk(row["vod_id"], driver_map),
            ),
        )
        old_id = int(row["id"])
        try:
            waybill_map[old_id] = old_id
        except (TypeError, ValueError):
            pass
        n_wb += 1
    reconcile.append(
        ReconcileRow("C", "putevye_listy", "fleet_waybills", src_wb, n_wb)
    )

    src_gsm = _count(src, "zhurnal_gsm")
    n_gsm = 0
    for row in src.execute("SELECT * FROM zhurnal_gsm"):
        dst.execute(
            "INSERT INTO fleet_gsm_journal ("
            "id, data, teh_id, vod_id, odometr_nachalo, odometr_konec, "
            "toplivo_nachalo, toplivo_polucheno, toplivo_konec, putevoy_list_id"
            ") VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (
                row["id"],
                row["data"],
                _remap_fk(row["teh_id"], vehicle_map),
                _remap_fk(row["vod_id"], driver_map),
                row["odometr_nachalo"],
                row["odometr_konec"],
                row["toplivo_nachalo"],
                row["toplivo_polucheno"],
                row["toplivo_konec"],
                _remap_fk(row["putevoy_list_id"], waybill_map),
            ),
        )
        n_gsm += 1
    reconcile.append(
        ReconcileRow("C", "zhurnal_gsm", "fleet_gsm_journal", src_gsm, n_gsm)
    )


def _migrate_tire_with_fk(src, dst, reconcile, vehicle_map):
    # type: (sqlite3.Connection, sqlite3.Connection, List[ReconcileRow], Dict[int, int]) -> None
    fk_cols = {
        "current_vehicle_id": vehicle_map,
        "vehicle_id": vehicle_map,
    }
    for old_name, new_name in _TIRE_COPY:
        _copy_table(
            src,
            old_name,
            dst,
            new_name,
            0,
            reconcile,
            "B",
            fk_maps=fk_cols,
        )


def migrate_sources(
    gsm_path=None,
    tire_path=None,
    fleet_path=None,
    target_path=None,
    archive=True,
):
    # type: (Optional[str], Optional[str], Optional[str], Optional[str], bool) -> List[ReconcileRow]
    """Выполняет миграцию. Возвращает строки сверки или бросает ``MigrationError``."""
    defaults = default_paths()
    gsm_path = gsm_path or defaults["gsm"]
    tire_path = tire_path or defaults["tire"]
    fleet_path = fleet_path or defaults["fleet"]
    target_path = target_path or core_db.db_path()

    logger = _logger()
    logger.info(
        "Старт миграции: A=%s B=%s C=%s → %s", gsm_path, tire_path, fleet_path, target_path
    )

    data_dir = os.path.dirname(os.path.abspath(target_path))
    if data_dir and not os.path.isdir(data_dir):
        os.makedirs(data_dir)

    if os.path.isfile(target_path):
        _check_integrity(target_path, "целевая база (до)")
        backup.backup_before_migration(source_path=target_path)
        dst = core_db.connect(target_path)
    else:
        dst = core_db.init_db(target_path)
    _check_integrity(target_path, "целевая база (схема)")

    if core_db.get_state(dst, STATE_KEY) == "done":
        dst.close()
        raise MigrationError(
            "Миграция уже выполнена (app_state.%s=done). Повторный запуск "
            "отменён, чтобы не дублировать данные." % STATE_KEY
        )

    sources = []  # type: List[Tuple[str, str]]
    if os.path.isfile(gsm_path):
        _check_integrity(gsm_path, "A journals.db")
        sources.append(("gsm", gsm_path))
    if os.path.isfile(tire_path):
        _check_integrity(tire_path, "B data.db")
        sources.append(("tire", tire_path))
    if os.path.isfile(fleet_path):
        _check_integrity(fleet_path, "C fleet.db")
        sources.append(("fleet", fleet_path))

    if not sources:
        dst.close()
        raise MigrationError("Не найдено ни одного файла исходной базы для миграции.")

    reconcile = []  # type: List[ReconcileRow]
    vehicle_map = {}  # type: Dict[int, int]
    driver_map = {}  # type: Dict[int, int]

    try:
        with core_db.transaction(dst):
            for kind, path in sources:
                src = _open_source(path)
                try:
                    if kind == "gsm":
                        for old_name, new_name in _GSM_COPY:
                            _copy_table(
                                src, old_name, dst, new_name, 0, reconcile, "A"
                            )
                        _migrate_gsm_waybills(src, dst, reconcile)
                        _migrate_gsm_departures(src, dst, reconcile)
                        _migrate_master_table_a(
                            src, dst, "vehicles", reconcile, _insert_master_vehicle_a
                        )
                        _migrate_master_table_a(
                            src, dst, "drivers", reconcile, _insert_master_driver_a
                        )
                    elif kind == "tire":
                        _migrate_master_vehicles_b(src, dst, reconcile, vehicle_map)
                        _migrate_tire_with_fk(src, dst, reconcile, vehicle_map)
                    elif kind == "fleet":
                        _migrate_master_vehicles_c(src, dst, reconcile, vehicle_map)
                        _migrate_master_drivers_c(src, dst, reconcile, driver_map)
                        _migrate_fleet_copy(
                            src, dst, reconcile, vehicle_map, driver_map
                        )
                finally:
                    src.close()

            failed = [row for row in reconcile if not row.ok]
            if failed:
                raise MigrationError(
                    "Сверка не сошлась по %d таблиц(ам), откат транзакции."
                    % len(failed)
                )

            core_db.set_state(dst, STATE_KEY, "done")
            actions.log_action(
                dst,
                "migrate_legacy",
                target=target_path,
                detail="; ".join(
                    "%s:%s→%s %d/%d"
                    % (r.source, r.old_table, r.new_table, r.dst_count, r.src_count)
                    for r in reconcile
                ),
                section="migrate",
            )
    except Exception:
        logger.exception("Миграция прервана")
        raise
    finally:
        dst.close()

    print_reconcile(reconcile)
    for row in reconcile:
        if not row.ok:
            raise MigrationError(
                "Сверка: %s.%s → %s: было %d, перенесено %d"
                % (row.source, row.old_table, row.new_table, row.src_count, row.dst_count)
            )

    if archive:
        _archive_sources([path for _, path in sources])

    logger.info("Миграция завершена успешно")
    return reconcile


def print_reconcile(rows):
    # type: (Sequence[ReconcileRow]) -> None
    header = "%-4s %-22s %-26s %8s %8s %s" % (
        "Ист",
        "Было",
        "Стало",
        "Источн",
        "Цель",
        "OK",
    )
    print(header)
    print("-" * len(header))
    for row in rows:
        print(
            "%-4s %-22s %-26s %8d %8d %s"
            % (
                row.source,
                row.old_table,
                row.new_table,
                row.src_count,
                row.dst_count,
                "да" if row.ok else "НЕТ",
            )
        )


def _archive_sources(paths_list):
    # type: (Sequence[str]) -> None
    for path in paths_list:
        if not os.path.isfile(path):
            continue
        bak = path + ".bak"
        if os.path.exists(bak):
            _logger().warning("Архив уже существует, пропуск: %s", bak)
            continue
        os.rename(path, bak)
        _logger().info("Исходный файл переименован: %s → %s", path, bak)


def main(argv=None):
    # type: (Optional[Sequence[str]]) -> int
    parser = argparse.ArgumentParser(
        description="Миграция journals.db / data.db / fleet.db в data/uchet.db"
    )
    parser.add_argument(
        "--gsm",
        dest="gsm_path",
        help="Путь к A (journals.db), по умолчанию sources/A_zhurnaly_gsm/data/journals.db",
    )
    parser.add_argument(
        "--tire",
        dest="tire_path",
        help="Путь к B (data.db), по умолчанию <корень>/data.db",
    )
    parser.add_argument(
        "--fleet",
        dest="fleet_path",
        help="Путь к C (fleet.db), по умолчанию <корень>/data/fleet.db",
    )
    parser.add_argument(
        "--target",
        dest="target_path",
        help="Путь к uchet.db (по умолчанию data/uchet.db)",
    )
    parser.add_argument(
        "--no-archive",
        action="store_true",
        help="Не переименовывать исходные файлы в .bak",
    )
    args = parser.parse_args(list(argv) if argv is not None else None)

    core_log.setup_logging()
    try:
        migrate_sources(
            gsm_path=args.gsm_path,
            tire_path=args.tire_path,
            fleet_path=args.fleet_path,
            target_path=args.target_path,
            archive=not args.no_archive,
        )
    except MigrationError as exc:
        print("Ошибка миграции: %s" % exc, file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
