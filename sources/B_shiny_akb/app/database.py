"""Инициализация SQLite и стартовые данные."""

from __future__ import annotations

import os
import sqlite3
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Iterator

from app.paths import backup_dir, db_path


SCHEMA = """
CREATE TABLE IF NOT EXISTS vehicles (
    id INTEGER PRIMARY KEY,
    gos_number TEXT NOT NULL,
    brand_model TEXT NOT NULL,
    inventory_number TEXT,
    odometer_current INTEGER NOT NULL DEFAULT 0,
    tire_slots INTEGER NOT NULL DEFAULT 4,
    notes TEXT
);

CREATE TABLE IF NOT EXISTS tires (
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
    current_vehicle_id INTEGER REFERENCES vehicles(id),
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
    tire_id INTEGER NOT NULL REFERENCES tires(id),
    vehicle_id INTEGER NOT NULL REFERENCES vehicles(id),
    install_date TEXT NOT NULL,
    install_odometer INTEGER NOT NULL,
    remove_date TEXT,
    remove_odometer INTEGER,
    notes TEXT,
    remove_reason TEXT,
    tread_depth_at_install REAL,
    tread_depth_at_remove REAL
);

CREATE TABLE IF NOT EXISTS batteries (
    id INTEGER PRIMARY KEY,
    unique_code TEXT NOT NULL UNIQUE,
    brand TEXT,
    model TEXT,
    capacity_ah INTEGER,
    purchase_date TEXT,
    price REAL,
    status TEXT NOT NULL DEFAULT 'склад'
        CHECK(status IN ('склад', 'на машине', 'списана')),
    current_vehicle_id INTEGER REFERENCES vehicles(id),
    notes TEXT,
    writeoff_reason TEXT,
    writeoff_date TEXT
);

CREATE TABLE IF NOT EXISTS battery_installations (
    id INTEGER PRIMARY KEY,
    battery_id INTEGER NOT NULL REFERENCES batteries(id),
    vehicle_id INTEGER NOT NULL REFERENCES vehicles(id),
    install_date TEXT NOT NULL,
    install_odometer INTEGER NOT NULL,
    remove_date TEXT,
    remove_odometer INTEGER,
    notes TEXT
);

CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT
);

-- Показания одометра из ежедневника (сохраняются от месяца к месяцу)
CREATE TABLE IF NOT EXISTS odometer_readings (
    id INTEGER PRIMARY KEY,
    vehicle_id INTEGER NOT NULL REFERENCES vehicles(id),
    reading_date TEXT NOT NULL,
    odometer INTEGER NOT NULL,
    month_key TEXT NOT NULL,
    source_file TEXT,
    imported_at TEXT NOT NULL,
    UNIQUE(vehicle_id, reading_date, odometer)
);

CREATE INDEX IF NOT EXISTS idx_odometer_vehicle_date
    ON odometer_readings(vehicle_id, reading_date);
CREATE INDEX IF NOT EXISTS idx_odometer_month
    ON odometer_readings(month_key);

-- Прочий инструмент/ТМЦ (домкрат, насос и любые новые типы)
CREATE TABLE IF NOT EXISTS equipment (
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
    current_vehicle_id INTEGER REFERENCES vehicles(id),
    price REAL,
    purchase_date TEXT,
    act_number TEXT,
    act_date TEXT,
    notes TEXT,
    writeoff_reason TEXT,
    writeoff_date TEXT
);

CREATE TABLE IF NOT EXISTS equipment_installations (
    id INTEGER PRIMARY KEY,
    equipment_id INTEGER NOT NULL REFERENCES equipment(id),
    vehicle_id INTEGER NOT NULL REFERENCES vehicles(id),
    install_date TEXT NOT NULL,
    install_odometer INTEGER NOT NULL,
    remove_date TEXT,
    remove_odometer INTEGER,
    notes TEXT
);

CREATE INDEX IF NOT EXISTS idx_equipment_category
    ON equipment(category);
CREATE INDEX IF NOT EXISTS idx_equipment_status
    ON equipment(status);
"""

SEED_VEHICLES = []

DEFAULT_SETTINGS = {
    "company_name": "Организация",
    "responsible_person": "",
}


def connect(path: Path | None = None) -> sqlite3.Connection:
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        root = os.environ.get("UCHET_ROOT")
        if root:
            import sys

            if root not in sys.path:
                sys.path.insert(0, root)
        from core import db as core_db

        target = path or db_path()
        return core_db.connect(str(target), profile="tire")
    db = path or db_path()
    conn = sqlite3.connect(str(db))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


@contextmanager
def get_connection(path: Path | None = None) -> Iterator[sqlite3.Connection]:
    conn = connect(path)
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def _migrate(conn: sqlite3.Connection) -> None:
    """Дополнительные колонки для уже существующих data.db."""
    cols = {
        r[1]
        for r in conn.execute("PRAGMA table_info(vehicles)").fetchall()
    }
    if "tire_slots" not in cols:
        conn.execute(
            "ALTER TABLE vehicles ADD COLUMN tire_slots INTEGER NOT NULL DEFAULT 4"
        )


def init_db(path: Path | None = None) -> Path:
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        root = os.environ.get("UCHET_ROOT")
        if root:
            import sys

            if root not in sys.path:
                sys.path.insert(0, root)
        from core import db as core_db

        core_db.init_db()
        with get_connection(path) as conn:
            _migrate(conn)
        return path or db_path()
    db = path or db_path()
    with get_connection(db) as conn:
        conn.executescript(SCHEMA)
        _migrate(conn)
        for key, value in DEFAULT_SETTINGS.items():
            conn.execute(
                "INSERT OR IGNORE INTO settings(key, value) VALUES (?, ?)",
                (key, value),
            )
        count = conn.execute("SELECT COUNT(*) FROM vehicles").fetchone()[0]
        if count == 0:
            conn.executemany(
                """
                INSERT INTO vehicles
                    (gos_number, brand_model, inventory_number, odometer_current, notes)
                VALUES (?, ?, ?, ?, ?)
                """,
                SEED_VEHICLES,
            )
            # Примерные шины для теста
            conn.execute(
                """
                INSERT INTO tires (
                    unique_code, size, brand, model, season, warranty_km,
                    status, tread_depth_mm, gost, technical_condition
                ) VALUES
                ('Ш-001', '205/75 R15', 'Viatti', 'V-525', 'всесезон', 40000,
                 'склад', 8.0, 'ГОСТ 4754-97', 'исправна'),
                ('Ш-002', '205/75 R15', 'Viatti', 'V-525', 'всесезон', 40000,
                 'склад', 8.0, 'ГОСТ 4754-97', 'исправна'),
                ('Ш-003', '205/75 R15', 'Viatti', 'V-525', 'всесезон', 40000,
                 'склад', 8.0, 'ГОСТ 4754-97', 'исправна'),
                ('Ш-004', '205/75 R15', 'Viatti', 'V-525', 'всесезон', 40000,
                 'склад', 8.0, 'ГОСТ 4754-97', 'исправна'),
                ('Ш-005', '225/75 R16', '', 'всесезонная', 'всесезон', 40000,
                 'склад', 9.0, '', 'исправна'),
                ('Ш-006', '225/75 R16', '', 'всесезонная', 'всесезон', 40000,
                 'склад', 9.0, '', 'исправна'),
                ('Ш-007', '225/75 R16', '', 'всесезонная', 'всесезон', 40000,
                 'склад', 9.0, '', 'исправна'),
                ('Ш-008', '225/75 R16', '', 'всесезонная', 'всесезон', 40000,
                 'склад', 9.0, '', 'исправна')
                """
            )
            conn.execute(
                """
                INSERT INTO batteries (
                    unique_code, brand, model, capacity_ah, purchase_date, price, status
                ) VALUES
                ('АКБ-001', 'Тюмень', 'Premium', 75, '2024-01-15', 8500, 'склад'),
                ('АКБ-002', 'Bosch', 'S4', 60, '2024-03-10', 9200, 'склад')
                """
            )
            conn.execute(
                """
                INSERT INTO equipment (
                    unique_code, category, name, brand, model, status, act_number, act_date
                ) VALUES
                ('ДМ-001', 'домкрат', 'Домкрат гидравлический', 'BelAuto', '2т',
                 'склад', 'АКТ-001', '2025-01-10'),
                ('ДМ-002', 'домкрат', 'Домкрат ромбический', 'BelAuto', '2т',
                 'склад', 'АКТ-001', '2025-01-10'),
                ('НС-001', 'насос', 'Насос ножной', 'Airline', 'PA-300',
                 'склад', 'АКТ-001', '2025-01-10'),
                ('НС-002', 'насос', 'Компрессор автомобильный', 'Berkut', 'R15',
                 'склад', 'АКТ-002', '2025-02-01')
                """
            )
    return db


def make_startup_backup(path: Path | None = None) -> Path | None:
    """Копия data.db с датой в имени при каждом запуске."""
    db = path or db_path()
    if not db.exists():
        return None
    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    dest = backup_dir() / f"data_{stamp}.db"
    dest.write_bytes(db.read_bytes())
    # Храним не более 30 последних копий
    backups = sorted(backup_dir().glob("data_*.db"), reverse=True)
    for old in backups[30:]:
        try:
            old.unlink()
        except OSError:
            pass
    return dest


def get_setting(conn: sqlite3.Connection, key: str, default: str = "") -> str:
    row = conn.execute(
        "SELECT value FROM settings WHERE key = ?", (key,)
    ).fetchone()
    return row["value"] if row else default


def set_setting(conn: sqlite3.Connection, key: str, value: str) -> None:
    conn.execute(
        "INSERT INTO settings(key, value) VALUES (?, ?) "
        "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
        (key, value),
    )
