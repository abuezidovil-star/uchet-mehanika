# -*- coding: utf-8 -*-
"""Единая база ``data/uchet.db``: подключение, схема с префиксами, совместимые VIEW.

Что здесь решается (по docs/conflicts.md):

* **V-04** — ни в одном из четырёх проектов нет ни ``journal_mode=WAL``,
  ни ``busy_timeout`` (грепом: 0 совпадений). После слияния в одном процессе
  окажутся автокоммит-соединение A, 72 короткоживущих соединения B и
  долгоживущее соединение C — без WAL это гарантированные ``database is locked``.
  ``connect()`` включает ``WAL``, ``synchronous=NORMAL`` и ``busy_timeout=30000``.
* **п. 1.5** — таблица ``vehicles`` есть и в A, и в B с несовместимыми схемами.
  Физические таблицы разведены по префиксам ``gsm_*``, ``tire_*``, ``fleet_*``,
  ``master_*``, ``app_*``, а старые имена отдаются каждому разделу как
  **временные** (``TEMP``) VIEW со своим набором колонок. Временные объекты
  видны только своему соединению, поэтому имя ``vehicles`` может одновременно
  означать разные вещи для раздела A и для раздела B.
* Все VIEW сделаны записываемыми через ``INSTEAD OF``-триггеры, так что
  ``INSERT``/``UPDATE``/``DELETE`` из кода A/B/C работают без правок.

Записи в мастер-справочники сводятся по нормализованному ключу
(``core.norm``): одна и та же машина из трёх разделов — одна строка
``master_vehicles``.

Все запросы параметризованные. Имена таблиц и колонок в DDL берутся только из
внутреннего реестра и дополнительно проверяются регулярным выражением.

Python 3.8, только стандартная библиотека.
"""

import os
import re
import sqlite3
import threading
from contextlib import contextmanager
from typing import Any, Dict, Iterator, List, Optional, Tuple

from . import norm, paths

__all__ = [
    "DB_FILENAME",
    "PROFILES",
    "SCHEMA_VERSION",
    "DatabaseError",
    "close_shared",
    "connect",
    "create_compat_views",
    "db_path",
    "delete_state",
    "get_connection",
    "get_state",
    "init_db",
    "set_state",
    "shared_connection",
    "state_items",
    "table_names",
    "transaction",
]


DB_FILENAME = "uchet.db"
SCHEMA_VERSION = 16

#: busy_timeout, мс. В A эквивалент задан как ``timeout=30`` (store.py:165),
#: в B и C не задан вовсе — то есть 5 секунд по умолчанию.
BUSY_TIMEOUT_MS = 30000

_IDENT_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")

_shared_lock = threading.RLock()
_shared = {}  # type: Dict[str, sqlite3.Connection]


class DatabaseError(RuntimeError):
    """Ошибка подключения или схемы объединённой базы."""


def _ident(name):
    # type: (str) -> str
    if not _IDENT_RE.match(str(name)):
        raise DatabaseError("Недопустимое имя объекта БД: %r" % (name,))
    return str(name)


# ---------------------------------------------------------------------------
# Схема
# ---------------------------------------------------------------------------

SCHEMA = """
-- ============================ Мастер-справочники ============================
CREATE TABLE IF NOT EXISTS master_sections (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL DEFAULT '',
    name_key TEXT NOT NULL UNIQUE,
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS master_vehicles (
    id INTEGER PRIMARY KEY,
    plate TEXT NOT NULL DEFAULT '',
    plate_key TEXT NOT NULL UNIQUE,
    brand_model TEXT NOT NULL DEFAULT '',
    inventory_no TEXT NOT NULL DEFAULT '',
    inventory_key TEXT NOT NULL DEFAULT '',
    section TEXT NOT NULL DEFAULT '',
    section_key TEXT NOT NULL DEFAULT '',
    odometer_current INTEGER NOT NULL DEFAULT 0,
    tire_slots INTEGER NOT NULL DEFAULT 4,
    has_glonass INTEGER NOT NULL DEFAULT 0,
    vin TEXT NOT NULL DEFAULT '',
    year INTEGER,
    fuel_norm REAL,
    fuel_type TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    legacy_gsm_id TEXT,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_master_vehicles_section ON master_vehicles(section_key);
CREATE INDEX IF NOT EXISTS idx_master_vehicles_inventory ON master_vehicles(inventory_key);
CREATE UNIQUE INDEX IF NOT EXISTS idx_master_vehicles_legacy
    ON master_vehicles(legacy_gsm_id) WHERE legacy_gsm_id IS NOT NULL;

CREATE TABLE IF NOT EXISTS master_drivers (
    id INTEGER PRIMARY KEY,
    name TEXT NOT NULL DEFAULT '',
    name_key TEXT NOT NULL DEFAULT '',
    personnel_number TEXT NOT NULL DEFAULT '',
    snils TEXT NOT NULL DEFAULT '',
    snils_key TEXT NOT NULL DEFAULT '',
    license_no TEXT NOT NULL DEFAULT '',
    section TEXT NOT NULL DEFAULT '',
    section_key TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    legacy_gsm_id TEXT,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE (name_key, section_key)
);
CREATE INDEX IF NOT EXISTS idx_master_drivers_snils ON master_drivers(snils_key);
CREATE UNIQUE INDEX IF NOT EXISTS idx_master_drivers_legacy
    ON master_drivers(legacy_gsm_id) WHERE legacy_gsm_id IS NOT NULL;

-- ==================== Реестр из E: ====================
CREATE TABLE IF NOT EXISTS master_vehicle_registry (
    vehicle_id INTEGER PRIMARY KEY REFERENCES master_vehicles(id) ON DELETE CASCADE,
    vehicle_type TEXT NOT NULL DEFAULT '',
    base_name TEXT NOT NULL DEFAULT '',
    owner_name TEXT NOT NULL DEFAULT '',
    written_off INTEGER NOT NULL DEFAULT 0,
    in_appendix16 INTEGER NOT NULL DEFAULT 1,
    source_file TEXT NOT NULL DEFAULT '',
    source_row INTEGER,
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS master_driver_vehicles (
    driver_id INTEGER NOT NULL REFERENCES master_drivers(id) ON DELETE CASCADE,
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id) ON DELETE CASCADE,
    source TEXT NOT NULL DEFAULT 'E',
    source_plate TEXT NOT NULL DEFAULT '',
    active INTEGER NOT NULL DEFAULT 1,
    updated_at TEXT NOT NULL DEFAULT (datetime('now')),
    PRIMARY KEY (driver_id, vehicle_id)
);
CREATE INDEX IF NOT EXISTS idx_master_driver_vehicles_vehicle
    ON master_driver_vehicles(vehicle_id);

-- ======================= Общее для объединённой программы ===================
CREATE TABLE IF NOT EXISTS app_state (
    key TEXT PRIMARY KEY,
    value TEXT,
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS app_actions (
    id INTEGER PRIMARY KEY,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    user TEXT NOT NULL DEFAULT '',
    role TEXT NOT NULL DEFAULT '',
    section TEXT NOT NULL DEFAULT '',
    action TEXT NOT NULL,
    target TEXT NOT NULL DEFAULT '',
    detail TEXT NOT NULL DEFAULT '',
    ok INTEGER NOT NULL DEFAULT 1
);
CREATE INDEX IF NOT EXISTS idx_app_actions_created ON app_actions(created_at);
CREATE INDEX IF NOT EXISTS idx_app_actions_action ON app_actions(action);

CREATE TABLE IF NOT EXISTS app_sync_conflicts (
    id INTEGER PRIMARY KEY,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    entity TEXT NOT NULL,
    entity_key TEXT NOT NULL,
    field TEXT NOT NULL,
    source_a TEXT NOT NULL DEFAULT '',
    value_a TEXT NOT NULL DEFAULT '',
    source_b TEXT NOT NULL DEFAULT '',
    value_b TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'новый',
    resolved_at TEXT,
    resolved_by TEXT NOT NULL DEFAULT '',
    note TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS idx_app_sync_conflicts_entity
    ON app_sync_conflicts(entity, entity_key);
CREATE INDEX IF NOT EXISTS idx_app_sync_conflicts_status
    ON app_sync_conflicts(status);

CREATE TABLE IF NOT EXISTS app_imports (
    id INTEGER PRIMARY KEY,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    filename TEXT NOT NULL DEFAULT '',
    sha256 TEXT NOT NULL DEFAULT '',
    size_bytes INTEGER NOT NULL DEFAULT 0,
    kind TEXT NOT NULL DEFAULT '',
    section TEXT NOT NULL DEFAULT '',
    rows_ok INTEGER NOT NULL DEFAULT 0,
    rows_skipped INTEGER NOT NULL DEFAULT 0,
    warnings TEXT NOT NULL DEFAULT '',
    user TEXT NOT NULL DEFAULT ''
);

-- ============================== Раздел A (ГСМ) ==============================
CREATE TABLE IF NOT EXISTS gsm_meta (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS gsm_uploads (
    id TEXT PRIMARY KEY,
    filename TEXT NOT NULL,
    sha256 TEXT NOT NULL UNIQUE,
    period TEXT NOT NULL UNIQUE,
    uploaded_at TEXT NOT NULL,
    kind TEXT NOT NULL,
    waybill_count INTEGER NOT NULL,
    departure_count INTEGER NOT NULL,
    warnings TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS gsm_file_hashes (
    sha256 TEXT PRIMARY KEY,
    upload_id TEXT NOT NULL,
    filename TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS gsm_waybills (
    id TEXT PRIMARY KEY,
    upload_id TEXT NOT NULL,
    period TEXT NOT NULL,
    place TEXT NOT NULL,
    place_key TEXT NOT NULL,
    waybill_number TEXT NOT NULL,
    waybill_key TEXT NOT NULL,
    issue_date TEXT NOT NULL,
    issue_label TEXT NOT NULL,
    driver_name TEXT NOT NULL,
    personnel_number TEXT NOT NULL,
    vehicle_reg TEXT NOT NULL,
    vehicle_key TEXT NOT NULL,
    driver_receipt TEXT NOT NULL,
    dispatcher_accept TEXT NOT NULL,
    mileage_km REAL,
    UNIQUE (period, place_key, waybill_key)
);

CREATE TABLE IF NOT EXISTS gsm_departures (
    id TEXT PRIMARY KEY,
    upload_id TEXT NOT NULL,
    period TEXT NOT NULL,
    seq INTEGER NOT NULL,
    place TEXT NOT NULL,
    place_key TEXT NOT NULL,
    depart_date TEXT NOT NULL,
    depart_label TEXT NOT NULL,
    subdivision TEXT NOT NULL,
    driver_name TEXT NOT NULL,
    waybill_number TEXT NOT NULL,
    waybill_key TEXT NOT NULL,
    vehicle_make TEXT NOT NULL,
    inventory_no TEXT NOT NULL,
    inventory_key TEXT NOT NULL,
    plate TEXT NOT NULL,
    plate_key TEXT NOT NULL,
    tech_out TEXT NOT NULL,
    seal_out TEXT NOT NULL,
    odo_start REAL,
    depart_time TEXT NOT NULL,
    purpose TEXT NOT NULL,
    disposition TEXT NOT NULL,
    return_due TEXT NOT NULL,
    return_date TEXT NOT NULL,
    return_label TEXT NOT NULL,
    return_time TEXT NOT NULL,
    tech_in TEXT NOT NULL,
    seal_in TEXT NOT NULL,
    odo_end REAL,
    gibdd TEXT NOT NULL,
    duty_sign TEXT NOT NULL,
    mileage_km REAL,
    UNIQUE (period, place_key, waybill_key)
);

CREATE TABLE IF NOT EXISTS gsm_notices (
    id TEXT PRIMARY KEY,
    created_at TEXT NOT NULL,
    kind TEXT NOT NULL,
    period TEXT NOT NULL,
    message TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS journal_sequences (
    year INTEGER NOT NULL,
    section_key TEXT NOT NULL,
    last_number INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL DEFAULT (datetime('now')),
    PRIMARY KEY (year, section_key)
);

-- =========================== Раздел B (шины и АКБ) ==========================
CREATE TABLE IF NOT EXISTS tire_settings (
    key TEXT PRIMARY KEY,
    value TEXT
);

CREATE TABLE IF NOT EXISTS tire_tires (
    id INTEGER PRIMARY KEY,
    unique_code TEXT NOT NULL UNIQUE,
    size TEXT,
    brand TEXT,
    model TEXT,
    season TEXT CHECK(season IN ('лето', 'зима', 'всесезон')),
    manufacture_date TEXT,
    purchase_date TEXT,
    price REAL,
    warranty_km INTEGER DEFAULT 40000,
    status TEXT NOT NULL DEFAULT 'склад'
        CHECK(status IN ('склад', 'на машине', 'списана')),
    current_vehicle_id INTEGER REFERENCES master_vehicles(id),
    tread_depth_mm REAL,
    notes TEXT,
    writeoff_reason TEXT,
    writeoff_date TEXT,
    writeoff_contractor TEXT,
    gost TEXT,
    technical_condition TEXT
);

CREATE TABLE IF NOT EXISTS tire_installations (
    id INTEGER PRIMARY KEY,
    tire_id INTEGER NOT NULL REFERENCES tire_tires(id),
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id),
    install_date TEXT NOT NULL,
    install_odometer INTEGER NOT NULL,
    remove_date TEXT,
    remove_odometer INTEGER,
    notes TEXT,
    remove_reason TEXT,
    tread_depth_at_install REAL,
    tread_depth_at_remove REAL
);

CREATE TABLE IF NOT EXISTS tire_batteries (
    id INTEGER PRIMARY KEY,
    unique_code TEXT NOT NULL UNIQUE,
    brand TEXT,
    model TEXT,
    capacity_ah INTEGER,
    purchase_date TEXT,
    price REAL,
    status TEXT NOT NULL DEFAULT 'склад'
        CHECK(status IN ('склад', 'на машине', 'списана')),
    current_vehicle_id INTEGER REFERENCES master_vehicles(id),
    notes TEXT,
    writeoff_reason TEXT,
    writeoff_date TEXT
);

CREATE TABLE IF NOT EXISTS tire_battery_installations (
    id INTEGER PRIMARY KEY,
    battery_id INTEGER NOT NULL REFERENCES tire_batteries(id),
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id),
    install_date TEXT NOT NULL,
    install_odometer INTEGER NOT NULL,
    remove_date TEXT,
    remove_odometer INTEGER,
    notes TEXT
);

CREATE TABLE IF NOT EXISTS tire_odometer_readings (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id),
    reading_date TEXT NOT NULL,
    odometer INTEGER NOT NULL,
    month_key TEXT NOT NULL,
    source_file TEXT,
    imported_at TEXT NOT NULL,
    UNIQUE (vehicle_id, reading_date, odometer)
);
CREATE INDEX IF NOT EXISTS idx_odometer_vehicle_date
    ON tire_odometer_readings(vehicle_id, reading_date);
CREATE INDEX IF NOT EXISTS idx_odometer_month
    ON tire_odometer_readings(month_key);

CREATE TABLE IF NOT EXISTS tire_equipment (
    id INTEGER PRIMARY KEY,
    unique_code TEXT NOT NULL UNIQUE,
    category TEXT NOT NULL,
    name TEXT,
    brand TEXT,
    model TEXT,
    size TEXT,
    season TEXT,
    capacity_ah INTEGER,
    warranty_km INTEGER,
    status TEXT NOT NULL DEFAULT 'склад'
        CHECK(status IN ('склад', 'на машине', 'списана')),
    current_vehicle_id INTEGER REFERENCES master_vehicles(id),
    price REAL,
    purchase_date TEXT,
    act_number TEXT,
    act_date TEXT,
    notes TEXT,
    writeoff_reason TEXT,
    writeoff_date TEXT
);
CREATE INDEX IF NOT EXISTS idx_equipment_category ON tire_equipment(category);
CREATE INDEX IF NOT EXISTS idx_equipment_status ON tire_equipment(status);

CREATE TABLE IF NOT EXISTS stock_inbox (
    id INTEGER PRIMARY KEY,
    kind TEXT NOT NULL,
    category TEXT NOT NULL DEFAULT '',
    name TEXT NOT NULL DEFAULT '',
    nomen TEXT NOT NULL DEFAULT '',
    brand TEXT NOT NULL DEFAULT '',
    model TEXT NOT NULL DEFAULT '',
    size TEXT NOT NULL DEFAULT '',
    season TEXT NOT NULL DEFAULT '',
    capacity_ah INTEGER,
    warranty_km INTEGER,
    price REAL,
    purchase_date TEXT NOT NULL DEFAULT '',
    act_number TEXT NOT NULL DEFAULT '',
    act_date TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    source_file TEXT NOT NULL DEFAULT '',
    source_sheet TEXT NOT NULL DEFAULT '',
    source_row INTEGER,
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE INDEX IF NOT EXISTS idx_stock_inbox_kind ON stock_inbox(kind);

CREATE TABLE IF NOT EXISTS tire_equipment_installations (
    id INTEGER PRIMARY KEY,
    equipment_id INTEGER NOT NULL REFERENCES tire_equipment(id),
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id),
    install_date TEXT NOT NULL,
    install_odometer INTEGER NOT NULL,
    remove_date TEXT,
    remove_odometer INTEGER,
    notes TEXT
);

-- ==================== Раздел C (техника и путевые листы) ====================
CREATE TABLE IF NOT EXISTS fleet_waybills (
    id INTEGER PRIMARY KEY,
    nomer TEXT NOT NULL,
    data TEXT NOT NULL,
    uchastok TEXT,
    teh_id INTEGER REFERENCES master_vehicles(id),
    vod_id INTEGER REFERENCES master_drivers(id),
    UNIQUE (nomer, uchastok, data)
);

CREATE TABLE IF NOT EXISTS fleet_gsm_journal (
    id INTEGER PRIMARY KEY,
    data TEXT NOT NULL,
    teh_id INTEGER REFERENCES master_vehicles(id),
    vod_id INTEGER REFERENCES master_drivers(id),
    odometr_nachalo REAL,
    odometr_konec REAL,
    toplivo_nachalo REAL,
    toplivo_polucheno REAL,
    toplivo_konec REAL,
    putevoy_list_id INTEGER REFERENCES fleet_waybills(id)
);
CREATE INDEX IF NOT EXISTS idx_fleet_gsm_journal_data ON fleet_gsm_journal(data);

-- ==================== Ежедневник ГСМ (новая карточка) ====================
CREATE TABLE IF NOT EXISTS daily_months (
    id INTEGER PRIMARY KEY,
    year INTEGER NOT NULL,
    month INTEGER NOT NULL,
    status TEXT NOT NULL DEFAULT 'open',
    closed_at TEXT,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE (year, month)
);

CREATE TABLE IF NOT EXISTS daily_vehicles (
    vehicle_id INTEGER PRIMARY KEY REFERENCES master_vehicles(id) ON DELETE CASCADE,
    sheet_name TEXT NOT NULL UNIQUE,
    sort_order INTEGER NOT NULL DEFAULT 0,
    is_equipment INTEGER NOT NULL DEFAULT 0,
    calc_mode TEXT NOT NULL DEFAULT 'km',
    balance_uses_actual INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS daily_entries (
    id INTEGER PRIMARY KEY,
    month_id INTEGER NOT NULL REFERENCES daily_months(id) ON DELETE CASCADE,
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id) ON DELETE CASCADE,
    date TEXT NOT NULL,
    fuel_type TEXT NOT NULL DEFAULT '',
    waybill_no TEXT NOT NULL DEFAULT '',
    norm_per_100 REAL,
    norm_per_hour REAL,
    odometer_start REAL,
    fuel_start REAL,
    received REAL,
    odometer_end REAL,
    hours REAL,
    mileage REAL,
    norm_consumption REAL,
    actual_consumption REAL,
    fuel_end REAL,
    actual_manual INTEGER NOT NULL DEFAULT 0,
    fuel_end_manual INTEGER NOT NULL DEFAULT 0,
    activity TEXT NOT NULL DEFAULT '',
    has_data INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE (vehicle_id, date)
);
CREATE INDEX IF NOT EXISTS idx_daily_entries_month_vehicle
    ON daily_entries(month_id, vehicle_id, date);

-- ==================== ТО, предрейсовый контроль, медосмотры ====================
CREATE TABLE IF NOT EXISTS maintenance_norms (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id) ON DELETE CASCADE,
    service_type TEXT NOT NULL,
    interval_km INTEGER NOT NULL DEFAULT 0,
    interval_months INTEGER NOT NULL DEFAULT 0,
      notes TEXT NOT NULL DEFAULT '',
      route_km REAL,
      route_calc TEXT NOT NULL DEFAULT '',
      route_legs_json TEXT NOT NULL DEFAULT '',
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE (vehicle_id, service_type)
);
CREATE INDEX IF NOT EXISTS idx_maintenance_norms_vehicle
    ON maintenance_norms(vehicle_id);

CREATE TABLE IF NOT EXISTS maintenance_records (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id) ON DELETE CASCADE,
    record_date TEXT NOT NULL,
      odometer INTEGER,
      order_no TEXT NOT NULL DEFAULT '',
      end_date TEXT NOT NULL DEFAULT '',
      repair_kind TEXT NOT NULL DEFAULT '',
      repair_method TEXT NOT NULL DEFAULT '',
      fault_unit TEXT NOT NULL DEFAULT '',
      defect TEXT NOT NULL DEFAULT '',
      planned_date TEXT NOT NULL DEFAULT '',
      status_note TEXT NOT NULL DEFAULT '',
      service_type TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'выполнено',
    work TEXT NOT NULL DEFAULT '',
    parts TEXT NOT NULL DEFAULT '',
    cost REAL,
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_maintenance_records_vehicle_date
    ON maintenance_records(vehicle_id, record_date);

CREATE TABLE IF NOT EXISTS maintenance_attachments (
    id INTEGER PRIMARY KEY,
    record_id INTEGER NOT NULL
        REFERENCES maintenance_records(id) ON DELETE CASCADE,
    file_name TEXT NOT NULL,
    content BLOB NOT NULL,
    size INTEGER NOT NULL DEFAULT 0,
    note TEXT NOT NULL DEFAULT '',
    added_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_maintenance_attachments_record
    ON maintenance_attachments(record_id);

CREATE TABLE IF NOT EXISTS vehicle_report_info (
    vehicle_id INTEGER PRIMARY KEY
        REFERENCES master_vehicles(id) ON DELETE CASCADE,
    branch TEXT NOT NULL DEFAULT '',
    pu TEXT NOT NULL DEFAULT '',
    inventory_no TEXT NOT NULL DEFAULT '',
    brand_model TEXT NOT NULL DEFAULT '',
    type_purpose TEXT NOT NULL DEFAULT '',
    address TEXT NOT NULL DEFAULT '',
    owner TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS route_library (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER REFERENCES master_vehicles(id) ON DELETE CASCADE,
    from_point TEXT NOT NULL,
    to_point TEXT NOT NULL,
    distance_km REAL NOT NULL,
    distance_text TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_route_library_vehicle
    ON route_library(vehicle_id);

CREATE TABLE IF NOT EXISTS route_learning (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id) ON DELETE CASCADE,
    mileage REAL NOT NULL,
    route TEXT NOT NULL DEFAULT '',
    route_km REAL,
    route_calc TEXT NOT NULL DEFAULT '',
    route_legs_json TEXT NOT NULL DEFAULT '',
    source TEXT NOT NULL DEFAULT 'accepted',
    uses INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE (vehicle_id, mileage)
);
CREATE INDEX IF NOT EXISTS idx_route_learning_vehicle
    ON route_learning(vehicle_id);

CREATE TABLE IF NOT EXISTS pretrip_checks (
    id INTEGER PRIMARY KEY,
    check_date TEXT NOT NULL,
    check_time TEXT NOT NULL DEFAULT '',
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id) ON DELETE CASCADE,
    driver_id INTEGER REFERENCES master_drivers(id) ON DELETE SET NULL,
    odometer INTEGER,
    waybill_no TEXT NOT NULL DEFAULT '',
    result TEXT NOT NULL DEFAULT 'допущен',
    defects TEXT NOT NULL DEFAULT '',
    checklist_json TEXT NOT NULL DEFAULT '[]',
    inspector TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_pretrip_checks_date
    ON pretrip_checks(check_date);
CREATE INDEX IF NOT EXISTS idx_pretrip_checks_vehicle
    ON pretrip_checks(vehicle_id);

CREATE TABLE IF NOT EXISTS medical_checks (
    id INTEGER PRIMARY KEY,
    check_date TEXT NOT NULL,
    check_time TEXT NOT NULL DEFAULT '',
    driver_id INTEGER NOT NULL REFERENCES master_drivers(id) ON DELETE CASCADE,
    kind TEXT NOT NULL DEFAULT 'предрейсовый',
    result TEXT NOT NULL DEFAULT 'допущен',
    waybill_no TEXT NOT NULL DEFAULT '',
    medical_worker TEXT NOT NULL DEFAULT '',
    organization TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_medical_checks_date
    ON medical_checks(check_date);
CREATE INDEX IF NOT EXISTS idx_medical_checks_driver
    ON medical_checks(driver_id);

CREATE TABLE IF NOT EXISTS compliance_documents (
    id INTEGER PRIMARY KEY,
    entity_type TEXT NOT NULL,
    entity_id INTEGER NOT NULL,
    kind TEXT NOT NULL,
    number TEXT NOT NULL DEFAULT '',
    issue_date TEXT NOT NULL DEFAULT '',
    expiry_date TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_compliance_documents_expiry
    ON compliance_documents(expiry_date);
CREATE INDEX IF NOT EXISTS idx_compliance_documents_entity
    ON compliance_documents(entity_type, entity_id);

-- ==================== Путевые листы ====================
CREATE TABLE IF NOT EXISTS waybill_forms (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL REFERENCES master_vehicles(id) ON DELETE CASCADE,
    form_date TEXT NOT NULL,
    driver_id INTEGER REFERENCES master_drivers(id) ON DELETE SET NULL,
    form_template TEXT NOT NULL DEFAULT 'light',
    released_at TEXT NOT NULL DEFAULT '',
    release_problem TEXT NOT NULL DEFAULT '',
    released_by TEXT NOT NULL DEFAULT '',
    transport_kind TEXT NOT NULL DEFAULT '',
    route TEXT NOT NULL DEFAULT '',
    task TEXT NOT NULL DEFAULT '',
    departure_time TEXT NOT NULL DEFAULT '',
    return_time TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE (vehicle_id, form_date)
);
CREATE INDEX IF NOT EXISTS idx_waybill_forms_date
    ON waybill_forms(form_date);

-- ==================== ДТП и нарушения ====================
CREATE TABLE IF NOT EXISTS incidents (
    id INTEGER PRIMARY KEY,
    incident_date TEXT NOT NULL,
    incident_time TEXT NOT NULL DEFAULT '',
    vehicle_id INTEGER REFERENCES master_vehicles(id) ON DELETE SET NULL,
    driver_id INTEGER REFERENCES master_drivers(id) ON DELETE SET NULL,
    kind TEXT NOT NULL DEFAULT 'ДТП',
    place TEXT NOT NULL DEFAULT '',
    circumstances TEXT NOT NULL DEFAULT '',
    damage TEXT NOT NULL DEFAULT '',
    victims TEXT NOT NULL DEFAULT '',
    claim TEXT NOT NULL DEFAULT '',
    measures TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'открыто',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_incidents_date
    ON incidents(incident_date);
CREATE INDEX IF NOT EXISTS idx_incidents_vehicle
    ON incidents(vehicle_id);

-- ==================== Смены водителей (режим труда и отдыха) ====================
CREATE TABLE IF NOT EXISTS driver_shifts (
    id INTEGER PRIMARY KEY,
    shift_date TEXT NOT NULL,
    driver_id INTEGER NOT NULL REFERENCES master_drivers(id) ON DELETE CASCADE,
    waybill_no TEXT NOT NULL DEFAULT '',
    shift_start TEXT NOT NULL DEFAULT '',
    shift_end TEXT NOT NULL DEFAULT '',
    driving_hours REAL NOT NULL DEFAULT 0,
    rest_hours REAL NOT NULL DEFAULT 0,
    weekly_rest_hours REAL NOT NULL DEFAULT 0,
    report_no TEXT NOT NULL DEFAULT '',
    source TEXT NOT NULL DEFAULT 'ручной',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_driver_shifts_date
    ON driver_shifts(shift_date);
CREATE INDEX IF NOT EXISTS idx_driver_shifts_driver
    ON driver_shifts(driver_id);

-- ==================== Склад запчастей ====================
CREATE TABLE IF NOT EXISTS parts (
    id INTEGER PRIMARY KEY,
    code TEXT NOT NULL DEFAULT '',
    name TEXT NOT NULL,
    unit TEXT NOT NULL DEFAULT 'шт',
    min_qty REAL NOT NULL DEFAULT 0,
    price REAL NOT NULL DEFAULT 0,
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_parts_name ON parts(name);

CREATE TABLE IF NOT EXISTS part_movements (
    id INTEGER PRIMARY KEY,
    part_id INTEGER NOT NULL REFERENCES parts(id) ON DELETE CASCADE,
    movement_date TEXT NOT NULL,
    kind TEXT NOT NULL CHECK(kind IN ('приход', 'расход', 'списание')),
    qty REAL NOT NULL,
    price REAL NOT NULL DEFAULT 0,
    vehicle_id INTEGER REFERENCES master_vehicles(id) ON DELETE SET NULL,
    maintenance_record_id INTEGER
        REFERENCES maintenance_records(id) ON DELETE SET NULL,
    document_no TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now'))
);
CREATE INDEX IF NOT EXISTS idx_part_movements_part
    ON part_movements(part_id);
CREATE INDEX IF NOT EXISTS idx_part_movements_date
    ON part_movements(movement_date);
CREATE INDEX IF NOT EXISTS idx_part_movements_vehicle
    ON part_movements(vehicle_id);

-- ==================== ГЛОНАСС ====================
CREATE TABLE IF NOT EXISTS glonass_devices (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL UNIQUE
        REFERENCES master_vehicles(id) ON DELETE CASCADE,
    provider TEXT NOT NULL DEFAULT '',
    device_id TEXT NOT NULL DEFAULT '',
    imei TEXT NOT NULL DEFAULT '',
    sim TEXT NOT NULL DEFAULT '',
    installed_at TEXT NOT NULL DEFAULT '',
    active INTEGER NOT NULL DEFAULT 1,
    notes TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);

CREATE TABLE IF NOT EXISTS glonass_readings (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL
        REFERENCES master_vehicles(id) ON DELETE CASCADE,
    reading_date TEXT NOT NULL,
    odometer_km REAL,
    fuel_l REAL,
    engine_hours REAL,
    moving_hours REAL,
    idle_hours REAL,
    trips INTEGER,
    avg_speed REAL,
    max_speed REAL,
    source TEXT NOT NULL DEFAULT 'ручной',
    notes TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    updated_at TEXT NOT NULL DEFAULT (datetime('now')),
    UNIQUE(vehicle_id, reading_date)
);
CREATE INDEX IF NOT EXISTS idx_glonass_readings_date
    ON glonass_readings(reading_date);

CREATE TABLE IF NOT EXISTS glonass_settings (
    id INTEGER PRIMARY KEY CHECK(id = 1),
    mode TEXT NOT NULL DEFAULT 'manual',
    provider TEXT NOT NULL DEFAULT '',
    api_url TEXT NOT NULL DEFAULT '',
    api_token TEXT NOT NULL DEFAULT '',
    auto_sync INTEGER NOT NULL DEFAULT 0,
    last_sync_at TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL DEFAULT (datetime('now'))
);
"""


# ---------------------------------------------------------------------------
# Совместимые VIEW под старыми именами таблиц
# ---------------------------------------------------------------------------


class _View(object):
    """Описание совместимого VIEW со старым именем таблицы.

    ``columns`` — список кортежей ``(имя_в_view, выражение_в_select,
    колонка_таблицы_для_записи_или_None)``.
    ``derived`` — колонки таблицы, вычисляемые при записи (нормализованные ключи).
    ``match`` — условие поиска строки при UPDATE/DELETE (в терминах ``OLD``).
    ``conflict`` — цель UPSERT для мастер-справочников.
    """

    def __init__(
        self, view, table, columns, derived=(), match=None, conflict=None, merge_skip=()
    ):
        self.view = _ident(view)
        self.table = _ident(table)
        self.columns = [
            (_ident(name), expr, None if target is None else _ident(target))
            for name, expr, target in columns
        ]
        self.derived = [(_ident(target), expr) for target, expr in derived]
        self.match = match or "id = OLD.id"
        self.conflict = conflict
        # Колонки, которые при слиянии по ключу не перезаписываются: написание
        # госномера и ФИО остаётся тем, каким его завёл первый раздел.
        self.merge_skip = set(_ident(name) for name in merge_skip)


def _plain(view, table, columns):
    # type: (str, str, List[str]) -> _View
    """VIEW «один в один»: переименование таблицы без смены колонок."""
    return _View(view, table, [(name, name, name) for name in columns])


_GSM_VEHICLE_ID = "COALESCE(legacy_gsm_id, 'mv' || id)"
_GSM_DRIVER_ID = "COALESCE(legacy_gsm_id, 'md' || id)"


def _gsm_vehicles_view():
    # type: () -> _View
    return _View(
        "vehicles",
        "master_vehicles",
        [
            ("id", _GSM_VEHICLE_ID, "legacy_gsm_id"),
            ("vehicle_make", "brand_model", "brand_model"),
            ("inventory_no", "inventory_no", "inventory_no"),
            ("inventory_key", "inventory_key", None),
            ("plate", "plate", "plate"),
            ("plate_key", "plate_key", None),
            ("place", "section", "section"),
            ("place_key", "section_key", None),
        ],
        derived=(
            ("plate_key", "norm_plate(NEW.plate)"),
            ("inventory_key", "norm_inventory(NEW.inventory_no)"),
            ("section_key", "norm_section(NEW.place)"),
            ("updated_at", "datetime('now')"),
        ),
        match="%s = OLD.id" % _GSM_VEHICLE_ID,
        conflict="(plate_key)",
        merge_skip=("plate",),
    )


def _gsm_drivers_view():
    # type: () -> _View
    return _View(
        "drivers",
        "master_drivers",
        [
            ("id", _GSM_DRIVER_ID, "legacy_gsm_id"),
            ("name", "name", "name"),
            ("personnel_number", "personnel_number", "personnel_number"),
            ("place", "section", "section"),
            ("place_key", "section_key", None),
        ],
        derived=(
            ("name_key", "norm_name(NEW.name)"),
            ("section_key", "norm_section(NEW.place)"),
            ("updated_at", "datetime('now')"),
        ),
        match="%s = OLD.id" % _GSM_DRIVER_ID,
        conflict="(name_key, section_key)",
        merge_skip=("name",),
    )


def _tire_vehicles_view():
    # type: () -> _View
    return _View(
        "vehicles",
        "master_vehicles",
        [
            ("id", "id", "id"),
            ("gos_number", "plate", "plate"),
            ("brand_model", "brand_model", "brand_model"),
            ("inventory_number", "inventory_no", "inventory_no"),
            ("odometer_current", "odometer_current", "odometer_current"),
            ("tire_slots", "tire_slots", "tire_slots"),
            ("notes", "notes", "notes"),
        ],
        derived=(
            ("plate_key", "norm_plate(NEW.gos_number)"),
            ("inventory_key", "norm_inventory(NEW.inventory_number)"),
            ("updated_at", "datetime('now')"),
        ),
        conflict="(plate_key)",
        merge_skip=("plate",),
    )


def _fleet_tehnika_view():
    # type: () -> _View
    return _View(
        "tehnika",
        "master_vehicles",
        [
            ("id", "id", "id"),
            ("gosnomer", "plate", "plate"),
            ("model", "brand_model", "brand_model"),
            ("vin", "vin", "vin"),
            ("god_vypuska", "year", "year"),
            ("norma_rashoda", "fuel_norm", "fuel_norm"),
            ("tip_topliva", "fuel_type", "fuel_type"),
        ],
        derived=(
            ("plate_key", "norm_plate(NEW.gosnomer)"),
            ("updated_at", "datetime('now')"),
        ),
        conflict="(plate_key)",
        merge_skip=("plate",),
    )


def _fleet_voditeli_view():
    # type: () -> _View
    return _View(
        "voditeli",
        "master_drivers",
        [
            ("id", "id", "id"),
            ("fio", "name", "name"),
            ("snils", "snils", "snils"),
            ("vod_udostoverenie", "license_no", "license_no"),
            ("uchastok", "section", "section"),
        ],
        derived=(
            ("name_key", "norm_name(NEW.fio)"),
            ("snils_key", "norm_snils(NEW.snils)"),
            ("section_key", "norm_section(NEW.uchastok)"),
            ("updated_at", "datetime('now')"),
        ),
        conflict="(name_key, section_key)",
        merge_skip=("name",),
    )


#: Профиль → список совместимых VIEW. Ключ профиля передаётся в ``connect()``
#: тем модулем-адаптером, который обслуживает соответствующий раздел.
PROFILES = ("gsm", "tire", "fleet")

_SIMPLE_VIEWS = {
    "gsm": [
        ("meta", "gsm_meta"),
        ("uploads", "gsm_uploads"),
        ("file_hashes", "gsm_file_hashes"),
        ("waybills", "gsm_waybills"),
        ("departures", "gsm_departures"),
        ("notices", "gsm_notices"),
    ],
    "tire": [
        ("tires", "tire_tires"),
        ("batteries", "tire_batteries"),
        ("battery_installations", "tire_battery_installations"),
        ("settings", "tire_settings"),
        ("odometer_readings", "tire_odometer_readings"),
        ("equipment", "tire_equipment"),
        ("equipment_installations", "tire_equipment_installations"),
    ],
    "fleet": [
        ("putevye_listy", "fleet_waybills"),
        ("zhurnal_gsm", "fleet_gsm_journal"),
    ],
}

_MASTER_VIEWS = {
    "gsm": (_gsm_vehicles_view, _gsm_drivers_view),
    "tire": (_tire_vehicles_view,),
    "fleet": (_fleet_tehnika_view, _fleet_voditeli_view),
}

#: Ключ вида «старое имя» → «новое имя» для сообщений пользователю.
LEGACY_TABLE_MAP = {
    "gsm": dict(_SIMPLE_VIEWS["gsm"] + [("vehicles", "master_vehicles"), ("drivers", "master_drivers")]),
    "tire": dict(_SIMPLE_VIEWS["tire"] + [("vehicles", "master_vehicles")]),
    "fleet": dict(_SIMPLE_VIEWS["fleet"] + [("tehnika", "master_vehicles"), ("voditeli", "master_drivers")]),
}


def _table_columns(conn, table):
    # type: (sqlite3.Connection, str) -> List[str]
    rows = conn.execute("PRAGMA table_info(%s)" % _ident(table)).fetchall()
    if not rows:
        raise DatabaseError("Таблица %s не найдена в базе." % table)
    return [_ident(row[1]) for row in rows]


def _view_sql(spec):
    # type: (_View) -> List[str]
    """Собирает CREATE TEMP VIEW и три INSTEAD OF триггера."""
    select_parts = []
    for name, expr, _target in spec.columns:
        select_parts.append("%s AS %s" % (expr, name))
    statements = [
        "CREATE TEMP VIEW IF NOT EXISTS %s AS SELECT %s FROM main.%s"
        % (spec.view, ", ".join(select_parts), spec.table)
    ]

    insert_targets = []  # type: List[str]
    insert_values = []  # type: List[str]
    for name, _expr, target in spec.columns:
        if target is None:
            continue
        insert_targets.append(target)
        insert_values.append("NEW.%s" % name)
    for target, expr in spec.derived:
        insert_targets.append(target)
        insert_values.append(expr)

    insert_sql = "INSERT INTO %s (%s) VALUES (%s)" % (
        spec.table,
        ", ".join(insert_targets),
        ", ".join(insert_values),
    )
    if spec.conflict:
        conflict_columns = set(
            part.strip() for part in spec.conflict.strip("()").split(",")
        )
        merge = []
        for target in insert_targets:
            if target in conflict_columns or target == "id" or target in spec.merge_skip:
                continue
            if target == "updated_at":
                merge.append("updated_at = datetime('now')")
            else:
                merge.append(
                    "%s = COALESCE(NULLIF(excluded.%s, ''), %s.%s)"
                    % (target, target, spec.table, target)
                )
        if merge:
            insert_sql += " ON CONFLICT %s DO UPDATE SET %s" % (
                spec.conflict,
                ", ".join(merge),
            )
        else:
            insert_sql += " ON CONFLICT %s DO NOTHING" % spec.conflict
    statements.append(
        "CREATE TEMP TRIGGER IF NOT EXISTS trg_%s_insert INSTEAD OF INSERT ON %s "
        "BEGIN %s; END" % (spec.view, spec.view, insert_sql)
    )

    update_parts = []
    for name, _expr, target in spec.columns:
        if target is None or target == "id":
            continue
        update_parts.append("%s = NEW.%s" % (target, name))
    for target, expr in spec.derived:
        update_parts.append("%s = %s" % (target, expr))
    statements.append(
        "CREATE TEMP TRIGGER IF NOT EXISTS trg_%s_update INSTEAD OF UPDATE ON %s "
        "BEGIN UPDATE %s SET %s WHERE %s; END"
        % (spec.view, spec.view, spec.table, ", ".join(update_parts), spec.match)
    )

    statements.append(
        "CREATE TEMP TRIGGER IF NOT EXISTS trg_%s_delete INSTEAD OF DELETE ON %s "
        "BEGIN DELETE FROM %s WHERE %s; END"
        % (spec.view, spec.view, spec.table, spec.match)
    )
    return statements


def create_compat_views(conn, profile):
    # type: (sqlite3.Connection, str) -> None
    """Создаёт для соединения временные VIEW под старыми именами таблиц.

    ``profile`` — ``"gsm"`` (проект A), ``"tire"`` (проект B) или ``"fleet"``
    (проект C). VIEW временные, поэтому имя ``vehicles`` в профиле ``gsm``
    и в профиле ``tire`` означает разные наборы колонок и они не конфликтуют.
    """
    if profile not in PROFILES:
        raise DatabaseError("Неизвестный профиль совместимости: %r" % (profile,))
    specs = []  # type: List[_View]
    for view_name, table_name in _SIMPLE_VIEWS[profile]:
        specs.append(_plain(view_name, table_name, _table_columns(conn, table_name)))
    for factory in _MASTER_VIEWS[profile]:
        specs.append(factory())
    for spec in specs:
        for statement in _view_sql(spec):
            conn.execute(statement)


# ---------------------------------------------------------------------------
# Подключение
# ---------------------------------------------------------------------------


def db_path():
    # type: () -> str
    """Путь к единой базе ``<корень>/data/uchet.db``."""
    return os.path.join(paths.data_dir(), DB_FILENAME)


def _register_functions(conn):
    # type: (sqlite3.Connection) -> None
    """Нормализаторы как SQL-функции — нужны триггерам совместимых VIEW."""
    functions = (
        ("norm_plate", norm.normalize_plate),
        ("norm_name", norm.normalize_name),
        ("norm_key", norm.normalize_key),
        ("norm_section", norm.normalize_section),
        ("norm_inventory", norm.normalize_inventory),
        ("norm_snils", norm.normalize_snils),
    )
    for name, func in functions:
        try:
            conn.create_function(name, 1, func, deterministic=True)
        except TypeError:  # pragma: no cover - SQLite без DETERMINISTIC
            conn.create_function(name, 1, func)


def connect(path=None, profile=None, timeout=30.0):
    # type: (Optional[str], Optional[str], float) -> sqlite3.Connection
    """Открывает соединение с единой базой и настраивает PRAGMA.

    * ``journal_mode=WAL`` — читатели не блокируют писателя;
    * ``synchronous=NORMAL`` — компромисс скорости и надёжности при WAL;
    * ``busy_timeout=30000`` — 30 секунд вместо 5 по умолчанию;
    * ``foreign_keys=ON`` — как в B (`database.py:177`) и C (`fleet/db.py:176`).

    ``profile`` (``"gsm"``/``"tire"``/``"fleet"``) добавляет временные VIEW
    со старыми именами таблиц для соответствующего раздела.
    """
    target = path or db_path()
    directory = os.path.dirname(os.path.abspath(str(target)))
    if directory and not os.path.isdir(directory):
        os.makedirs(directory)
    conn = sqlite3.connect(str(target), timeout=timeout, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    _register_functions(conn)
    conn.execute("PRAGMA busy_timeout = %d" % BUSY_TIMEOUT_MS)
    if str(target) != ":memory:":
        conn.execute("PRAGMA journal_mode = WAL")
    conn.execute("PRAGMA synchronous = NORMAL")
    conn.execute("PRAGMA foreign_keys = ON")
    if profile:
        create_compat_views(conn, profile)
    return conn


def init_db(path=None, profile=None):
    # type: (Optional[str], Optional[str]) -> sqlite3.Connection
    """Создаёт (при необходимости) схему и возвращает готовое соединение.

    В отличие от ``fleet/db.py:196-200`` файл базы при ошибке **не удаляется**:
    в общей ``uchet.db`` лежат данные всех четырёх разделов (см. V-08.8).
    """
    conn = connect(path, profile=None)
    try:
        with transaction(conn):
            conn.executescript(SCHEMA)
            _migrate_journal_period_uniqueness(conn)
            _migrate_extra_columns(conn)
            conn.execute("PRAGMA user_version = %d" % SCHEMA_VERSION)
    except Exception:
        conn.close()
        raise
    if profile:
        create_compat_views(conn, profile)
    return conn


def _migrate_journal_period_uniqueness(conn):
    # type: (sqlite3.Connection) -> None
    """Разрешить повтор номеров в разные годы: уникальность в пределах периода."""
    for table in ("gsm_waybills", "gsm_departures"):
        row = conn.execute(
            "SELECT sql FROM sqlite_master WHERE type = 'table' AND name = ?",
            (table,),
        ).fetchone()
        if row is None:
            continue
        sql = row["sql"] or ""
        old = "UNIQUE (place_key, waybill_key)"
        new = "UNIQUE (period, place_key, waybill_key)"
        if new in sql or old not in sql:
            continue
        temp = table + "__new"
        new_sql = sql.replace(old, new, 1).replace(table, temp, 1)
        conn.execute("DROP TABLE IF EXISTS %s" % temp)
        conn.execute(new_sql)
        columns = [
            info["name"]
            for info in conn.execute("PRAGMA table_info(%s)" % table).fetchall()
        ]
        names = ", ".join(columns)
        conn.execute(
            "INSERT INTO %s (%s) SELECT %s FROM %s"
            % (temp, names, names, table)
        )
        conn.execute("DROP TABLE %s" % table)
        conn.execute("ALTER TABLE %s RENAME TO %s" % (temp, table))


def _migrate_extra_columns(conn):
    """Добавить поля, появившиеся после первых версий объединённой базы."""
    additions = (
        (
            "master_vehicles",
            "has_glonass",
            "INTEGER NOT NULL DEFAULT 0",
        ),
        (
            "waybill_forms",
            "form_template",
            "TEXT NOT NULL DEFAULT 'light'",
        ),
        (
            "maintenance_records",
            "order_no",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "driver_shifts",
            "weekly_rest_hours",
            "REAL NOT NULL DEFAULT 0",
        ),
        (
            "driver_shifts",
            "report_no",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "driver_shifts",
            "source",
            "TEXT NOT NULL DEFAULT 'ручной'",
        ),
        (
            "maintenance_records",
            "end_date",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "maintenance_records",
            "repair_kind",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "maintenance_records",
            "repair_method",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "maintenance_records",
            "fault_unit",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "maintenance_records",
            "defect",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "maintenance_records",
            "planned_date",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "maintenance_records",
            "status_note",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "waybill_forms",
            "released_at",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "waybill_forms",
            "release_problem",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "waybill_forms",
            "released_by",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "waybill_forms",
            "route_km",
            "REAL",
        ),
        (
            "waybill_forms",
            "route_calc",
            "TEXT NOT NULL DEFAULT ''",
        ),
        (
            "waybill_forms",
            "route_legs_json",
            "TEXT NOT NULL DEFAULT ''",
        ),
    )
    for table, column, definition in additions:
        columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(%s)" % table)
        }
        if column not in columns:
            conn.execute(
                "ALTER TABLE %s ADD COLUMN %s %s"
                % (table, column, definition)
            )


@contextmanager
def transaction(conn):
    # type: (sqlite3.Connection) -> Iterator[sqlite3.Connection]
    """Явная транзакция ``BEGIN IMMEDIATE`` с откатом при исключении."""
    if conn.in_transaction:
        yield conn
        return
    conn.execute("BEGIN IMMEDIATE")
    try:
        yield conn
    except Exception:
        conn.rollback()
        raise
    else:
        conn.commit()


@contextmanager
def get_connection(path=None, profile=None):
    # type: (Optional[str], Optional[str]) -> Iterator[sqlite3.Connection]
    """Короткоживущее соединение с коммитом/откатом (как ``get_connection`` в B)."""
    conn = connect(path, profile=profile)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def shared_connection(profile=None, path=None):
    # type: (Optional[str], Optional[str]) -> sqlite3.Connection
    """Долгоживущее соединение (одно на профиль), создаётся под замком.

    В A ленивая инициализация ``db()`` сделана вне ``_lock`` (`store.py:159-169`)
    и два потока могут дважды выполнить ``executescript(SCHEMA)`` — здесь это
    исключено.
    """
    key = profile or ""
    with _shared_lock:
        conn = _shared.get(key)
        if conn is None:
            conn = init_db(path, profile=profile)
            _shared[key] = conn
        return conn


def close_shared(profile=None):
    # type: (Optional[str]) -> None
    """Закрывает общие соединения (все или одно по профилю)."""
    with _shared_lock:
        keys = [profile or ""] if profile is not None else list(_shared)
        for key in keys:
            conn = _shared.pop(key, None)
            if conn is not None:
                try:
                    conn.close()
                except sqlite3.Error:
                    pass


def table_names(conn):
    # type: (sqlite3.Connection) -> List[str]
    """Имена таблиц основной схемы (без временных VIEW)."""
    rows = conn.execute(
        "SELECT name FROM main.sqlite_master WHERE type = ? ORDER BY name",
        ("table",),
    ).fetchall()
    return [row[0] for row in rows if not str(row[0]).startswith("sqlite_")]


# ---------------------------------------------------------------------------
# app_state: ключ-значение для темы, реквизитов и паролей
# ---------------------------------------------------------------------------


def get_state(conn, key, default=None):
    # type: (sqlite3.Connection, str, Optional[str]) -> Optional[str]
    row = conn.execute(
        "SELECT value FROM app_state WHERE key = ?", (str(key),)
    ).fetchone()
    if row is None or row[0] is None:
        return default
    return row[0]


def set_state(conn, key, value):
    # type: (sqlite3.Connection, str, Any) -> None
    text = None if value is None else str(value)
    with transaction(conn):
        conn.execute(
            "INSERT INTO app_state (key, value, updated_at) VALUES (?, ?, datetime('now')) "
            "ON CONFLICT(key) DO UPDATE SET value = excluded.value, "
            "updated_at = excluded.updated_at",
            (str(key), text),
        )


def delete_state(conn, key):
    # type: (sqlite3.Connection, str) -> None
    with transaction(conn):
        conn.execute("DELETE FROM app_state WHERE key = ?", (str(key),))


def state_items(conn, prefix=""):
    # type: (sqlite3.Connection, str) -> Dict[str, Optional[str]]
    """Все настройки (или только с заданным префиксом ключа)."""
    if prefix:
        rows = conn.execute(
            "SELECT key, value FROM app_state WHERE key LIKE ? ESCAPE '\\' ORDER BY key",
            (_like_prefix(prefix),),
        ).fetchall()
    else:
        rows = conn.execute("SELECT key, value FROM app_state ORDER BY key").fetchall()
    return dict((row[0], row[1]) for row in rows)


def _like_prefix(prefix):
    # type: (str) -> str
    """Экранирует ``%`` и ``_`` в префиксе LIKE (V-01: в B этого нет)."""
    escaped = str(prefix).replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
    return escaped + "%"


def pragma(conn, name):
    # type: (sqlite3.Connection, str) -> Any
    """Значение PRAGMA (для диагностики и тестов)."""
    row = conn.execute("PRAGMA %s" % _ident(name)).fetchone()
    return None if row is None else row[0]
