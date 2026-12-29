# -*- coding: utf-8 -*-
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
import sqlite3
import threading
import uuid
from contextlib import contextmanager

from gsm_journal.errors import ImportRejected
from gsm_journal.format import (
    canon,
    compare_periods,
    format_short_date,
    format_stamp,
    format_waybill,
    inventory_key,
    month_hint_from_filename,
    next_period,
    period_label,
    vehicle_key,
    whole_number,
)
from gsm_journal.parse_departure import parse_departure_journal
from gsm_journal.parse_gsm import parse_gsm

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DB_PATH = os.environ.get("JOURNAL_DB_PATH") or os.path.join(ROOT, "data", "journals.db")

_lock = threading.RLock()
_conn = None

DEPARTURE_DEFAULTS = {
    "subdivision": "",
    "techOut": "испр",
    "sealOut": "оплом",
    "departTime": "08:00",
    "disposition": "",
    "returnDue": "18:00",
    "returnTime": "18:00",
    "techIn": "испр",
    "sealIn": "оплом",
    "gibdd": "нет",
    "dutySign": "",
}

SCHEMA = """
PRAGMA foreign_keys = ON;
CREATE TABLE IF NOT EXISTS meta (
  key TEXT PRIMARY KEY,
  value TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS uploads (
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
CREATE TABLE IF NOT EXISTS file_hashes (
  sha256 TEXT PRIMARY KEY,
  upload_id TEXT NOT NULL,
  filename TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS waybills (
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
  UNIQUE (place_key, waybill_key)
);
CREATE TABLE IF NOT EXISTS departures (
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
  UNIQUE (place_key, waybill_key)
);
CREATE TABLE IF NOT EXISTS drivers (
  id TEXT PRIMARY KEY,
  name TEXT NOT NULL,
  personnel_number TEXT NOT NULL,
  place TEXT NOT NULL,
  place_key TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS vehicles (
  id TEXT PRIMARY KEY,
  vehicle_make TEXT NOT NULL,
  inventory_no TEXT NOT NULL,
  inventory_key TEXT NOT NULL,
  plate TEXT NOT NULL,
  plate_key TEXT NOT NULL UNIQUE,
  place TEXT NOT NULL,
  place_key TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS notices (
  id TEXT PRIMARY KEY,
  created_at TEXT NOT NULL,
  kind TEXT NOT NULL,
  period TEXT NOT NULL,
  message TEXT NOT NULL
);
"""


def _now():
    stamp = dt.datetime.utcnow()
    return stamp.strftime("%Y-%m-%dT%H:%M:%S.") + "%03dZ" % (stamp.microsecond // 1000)


def db():
    global _conn
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        root = os.environ.get("UCHET_ROOT")
        if root:
            import sys

            if root not in sys.path:
                sys.path.insert(0, root)
        from core import db as _core_db

        conn = _core_db.shared_connection(profile="gsm")
        conn.isolation_level = None
        return conn
    if _conn is None:
        folder = os.path.dirname(DB_PATH)
        if folder:
            os.makedirs(folder, exist_ok=True)
        _conn = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
        _conn.row_factory = sqlite3.Row
        _conn.isolation_level = None
        _conn.executescript(SCHEMA)
    return _conn


@contextmanager
def _transaction(conn):
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        from core import db as _core_db

        with _core_db.transaction(conn):
            yield conn
    else:
        conn.execute("BEGIN IMMEDIATE")
        try:
            yield conn
            conn.execute("COMMIT")
        except Exception:
            try:
                conn.execute("ROLLBACK")
            except sqlite3.Error:
                pass
            raise


def _q(sql, params=()):
    return db().execute(sql, params).fetchall()


def _one(sql, params=()):
    return db().execute(sql, params).fetchone()


def map_upload(row):
    return {
        "id": str(row["id"]),
        "filename": str(row["filename"]),
        "period": str(row["period"]),
        "uploadedAt": str(row["uploaded_at"]),
        "kind": "opening" if row["kind"] == "opening" else "gsm",
        "waybillCount": int(row["waybill_count"]),
        "departureCount": int(row["departure_count"] or 0),
        "warnings": json.loads(row["warnings"] or "[]"),
    }


def map_waybill(row):
    return {
        "id": str(row["id"]),
        "uploadId": str(row["upload_id"]),
        "period": str(row["period"]),
        "place": str(row["place"]),
        "waybillNumber": str(row["waybill_number"]),
        "issueDate": str(row["issue_date"]),
        "issueLabel": str(row["issue_label"]),
        "driverName": str(row["driver_name"]),
        "personnelNumber": str(row["personnel_number"]),
        "vehicleReg": str(row["vehicle_reg"]),
        "driverReceipt": str(row["driver_receipt"]),
        "dispatcherAccept": str(row["dispatcher_accept"]),
    }


def map_departure(row):
    return {
        "id": str(row["id"]),
        "uploadId": str(row["upload_id"]),
        "period": str(row["period"]),
        "place": str(row["place"]),
        "departDate": str(row["depart_date"]),
        "departLabel": str(row["depart_label"]),
        "subdivision": str(row["subdivision"]),
        "driverName": str(row["driver_name"]),
        "waybillNumber": str(row["waybill_number"]),
        "vehicleMake": str(row["vehicle_make"]),
        "inventoryNumber": str(row["inventory_no"]),
        "plate": str(row["plate"]),
        "techOut": str(row["tech_out"]),
        "sealOut": str(row["seal_out"]),
        "odoStart": whole_number(row["odo_start"]),
        "departTime": str(row["depart_time"]),
        "purpose": str(row["purpose"]),
        "disposition": str(row["disposition"]),
        "returnDue": str(row["return_due"]),
        "returnDate": str(row["return_date"]),
        "returnLabel": str(row["return_label"]),
        "returnTime": str(row["return_time"]),
        "techIn": str(row["tech_in"]),
        "sealIn": str(row["seal_in"]),
        "odoEnd": whole_number(row["odo_end"]),
        "gibdd": str(row["gibdd"]),
        "dutySign": str(row["duty_sign"]),
        "mileageKm": whole_number(row["mileage_km"]),
    }


def last_upload():
    row = _one("SELECT * FROM uploads ORDER BY period DESC LIMIT 1")
    return map_upload(row) if row else None


def counts_phrase(waybills, departures):
    return "%s путевых листов и %s записей выхода" % (waybills, departures)


def reset_store():
    db().executescript(
        """
        DROP TABLE IF EXISTS file_hashes;
        DROP TABLE IF EXISTS departures;
        DROP TABLE IF EXISTS waybills;
        DROP TABLE IF EXISTS uploads;
        DROP TABLE IF EXISTS meta;
        """
    )
    db().executescript(SCHEMA)


def place_identity(place, plate="", sheet=""):
    text = re.sub(r"\s+", " ", str(place or "")).strip()
    if text and canon(text) not in ("не указано", "-", "—"):
        return text, canon(text)
    token = vehicle_key(plate) or canon(sheet) or "без номера"
    return "не указано", "не указано|" + token


def _insert_waybill(upload_id, period, trip):
    bill = format_waybill(trip.get("waybillNumber") or "")
    place_name, place_key = place_identity(trip.get("place"), trip.get("plate") or trip.get("vehicleReg"), trip.get("sheet"))
    db().execute(
        """INSERT INTO waybills (
          id, upload_id, period, place, place_key, waybill_number, waybill_key,
          issue_date, issue_label, driver_name, personnel_number, vehicle_reg, vehicle_key,
          driver_receipt, dispatcher_accept, mileage_km
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            str(uuid.uuid4()),
            upload_id,
            period,
            place_name,
            place_key,
            bill["display"],
            bill["key"],
            trip["issue"]["iso"],
            trip["issue"]["label"],
            trip["driverName"],
            trip["personnelNumber"],
            trip["vehicleReg"],
            vehicle_key(trip["vehicleReg"]) if trip["vehicleReg"] else "",
            trip["driverReceipt"],
            trip["dispatcherAccept"],
            trip["mileageKm"],
        ),
    )


def _insert_departure(upload_id, period, seq, row):
    bill = format_waybill(row["waybillNumber"])
    place_name, place_key = place_identity(row.get("place"), row.get("plate"), "")
    db().execute(
        """INSERT INTO departures (
          id, upload_id, period, seq, place, place_key, depart_date, depart_label, subdivision,
          driver_name, waybill_number, waybill_key, vehicle_make, inventory_no, inventory_key,
          plate, plate_key, tech_out, seal_out, odo_start, depart_time, purpose, disposition,
          return_due, return_date, return_label, return_time, tech_in, seal_in, odo_end,
          gibdd, duty_sign, mileage_km
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            str(uuid.uuid4()),
            upload_id,
            period,
            seq,
            place_name,
            place_key,
            row["departDate"],
            row["departLabel"],
            row["subdivision"],
            row["driverName"],
            bill["display"],
            bill["key"],
            row["vehicleMake"],
            row["inventoryNumber"],
            inventory_key(row["inventoryNumber"]),
            row["plate"],
            vehicle_key(row["plate"]) if row["plate"] else "",
            row["techOut"],
            row["sealOut"],
            row["odoStart"],
            row["departTime"],
            row["purpose"],
            row["disposition"],
            row["returnDue"],
            row["returnDate"],
            row["returnLabel"],
            row["returnTime"],
            row["techIn"],
            row["sealIn"],
            row["odoEnd"],
            row["gibdd"],
            row["dutySign"],
            row["mileageKm"],
        ),
    )


def import_opening_pair(filename, waybill_filename, departure_filename, waybill_bytes, departure_bytes):
    waybill = parse_gsm(waybill_bytes)
    departures = parse_departure_journal(departure_bytes)
    periods = set(trip["issue"]["period"] for trip in waybill["trips"])
    for row in departures:
        periods.add(row["depart"]["period"])
    if len(periods) != 1:
        raise ImportRejected("Начальные журналы за июль расходятся по месяцам: %s." % ", ".join(periods))
    period = list(periods)[0]
    upload_id = str(uuid.uuid4())
    waybill_hash = hashlib.sha256(waybill_bytes).hexdigest()
    departure_hash = hashlib.sha256(departure_bytes).hexdigest()
    conn = db()
    with _transaction(conn):
        for trip in waybill["trips"]:
            _insert_waybill(upload_id, period, trip)
        for index, row in enumerate(departures):
            _insert_departure(
                upload_id,
                period,
                index + 1,
                {
                    "place": row["place"],
                    "departDate": row["depart"]["iso"],
                    "departLabel": row["departLabel"],
                    "subdivision": row["subdivision"],
                    "driverName": row["driverName"],
                    "waybillNumber": row["waybillNumber"],
                    "vehicleMake": row["vehicleMake"],
                    "inventoryNumber": row["inventoryNumber"],
                    "plate": row["plate"],
                    "techOut": row["techOut"],
                    "sealOut": row["sealOut"],
                    "odoStart": row["odoStart"],
                    "departTime": row["departTime"],
                    "purpose": row["purpose"],
                    "disposition": row["disposition"],
                    "returnDue": row["returnDue"],
                    "returnDate": row["returnDate"],
                    "returnLabel": row["returnLabel"],
                    "returnTime": row["returnTime"],
                    "techIn": row["techIn"],
                    "sealIn": row["sealIn"],
                    "odoEnd": row["odoEnd"],
                    "gibdd": row["gibdd"],
                    "dutySign": row["dutySign"],
                    "mileageKm": row["mileageKm"],
                },
            )
        conn.execute(
            """INSERT INTO uploads (
              id, filename, sha256, period, uploaded_at, kind, waybill_count, departure_count, warnings
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (
                upload_id,
                filename,
                waybill_hash,
                period,
                _now(),
                "opening",
                len(waybill["trips"]),
                len(departures),
                "[]",
            ),
        )
        conn.execute(
            "INSERT INTO file_hashes (sha256, upload_id, filename) VALUES (?, ?, ?)",
            (waybill_hash, upload_id, waybill_filename),
        )
        if departure_hash != waybill_hash:
            conn.execute(
                "INSERT INTO file_hashes (sha256, upload_id, filename) VALUES (?, ?, ?)",
                (departure_hash, upload_id, departure_filename),
            )


def seed():
    flag = _one("SELECT value FROM meta WHERE key = 'seeded'")
    if flag and str(flag["value"]) == "july-pair":
        return
    reset_store()
    waybill_path = os.path.join(ROOT, "samples", "waybill-journal-july.xlsx")
    departure_path = os.path.join(ROOT, "samples", "departure-journal-july.xlsx")
    with open(waybill_path, "rb") as handle:
        waybill_bytes = handle.read()
    with open(departure_path, "rb") as handle:
        departure_bytes = handle.read()
    import_opening_pair(
        "Журналы за июль 2026 — путевые листы и выход (возврат)",
        "7. учет движения путевых листов лег, груз, и пец тран за июль.xlsx",
        "7. журнал регистрации выхода (возврата) за июль.xlsx",
        waybill_bytes,
        departure_bytes,
    )
    db().execute("INSERT INTO meta (key, value) VALUES ('seeded', 'july-pair')")


def ensure_seeded():
    with _lock:
        seed()


def neighbor_number(place_key, period, earlier):
    year = str(period or "")[:4]
    if earlier:
        sql = """SELECT waybill_key FROM waybills
                 WHERE place_key = ? AND period < ? AND substr(period, 1, 4) = ?
                   AND waybill_key GLOB '[0-9]*'
                 ORDER BY CAST(waybill_key AS INTEGER) DESC LIMIT 1"""
    else:
        sql = """SELECT waybill_key FROM waybills
                 WHERE place_key = ? AND period > ? AND substr(period, 1, 4) = ?
                   AND waybill_key GLOB '[0-9]*'
                 ORDER BY CAST(waybill_key AS INTEGER) ASC LIMIT 1"""
    row = _one(sql, (place_key, period, year))
    if not row:
        return None
    return int(row["waybill_key"])


def assign_numbers(trips, period):
    counters = {}
    limits = {}
    ordered = sorted(trips, key=lambda trip: (trip["issue"]["iso"], trip["row"], trip["sheet"]))
    for trip in ordered:
        _name, key = place_identity(trip.get("place"), trip.get("plate") or trip.get("vehicleReg"), trip.get("sheet"))
        if key not in counters:
            previous = neighbor_number(key, period, True)
            following = neighbor_number(key, period, False)
            if following is not None and previous is None:
                raise ImportRejected(
                    "Загрузка отклонена: по участку «%s» более поздний месяц уже занимает номера с %s. Это продолжение счёта с 1 января, его нельзя придумать заново. В файле за более ранний месяц номера нужно указать явно. Файл не проведён."
                    % (trip["place"], format_waybill(str(following))["display"])
                )
            start = (previous or 0) + 1
            if following is not None and start >= following:
                raise ImportRejected(
                    "Загрузка отклонена: по участку «%s» между уже проведёнными номерами %s и %s нет свободного номера. Файл не проведён."
                    % (trip["place"], format_waybill(str(previous or 0))["display"], format_waybill(str(following))["display"])
                )
            counters[key] = start
            limits[key] = following
        following = limits.get(key)
        if following is not None and counters[key] >= following:
            raise ImportRejected(
                "Загрузка отклонена: по участку «%s» номера дошли до %s, а более поздний месяц уже занимает № %s. Файл не проведён."
                % (trip["place"], format_waybill(str(counters[key]))["display"], format_waybill(str(following))["display"])
            )
        trip["waybillNumber"] = format_waybill(str(counters[key]))["display"]
        counters[key] += 1


def map_driver(row):
    return {
        "id": str(row["id"]),
        "name": str(row["name"]),
        "personnelNumber": str(row["personnel_number"]),
        "place": str(row["place"]),
    }


def map_vehicle(row):
    return {
        "id": str(row["id"]),
        "vehicleMake": str(row["vehicle_make"]),
        "inventoryNumber": str(row["inventory_no"]),
        "plate": str(row["plate"]),
        "place": str(row["place"]),
    }


def directory_card(plate):
    vehicle = _one("SELECT * FROM vehicles WHERE plate_key = ?", (vehicle_key(plate),))
    if not vehicle:
        return None
    drivers = _q("SELECT * FROM drivers WHERE place_key = ?", (str(vehicle["place_key"]),))
    driver = drivers[0] if len(drivers) == 1 else None
    return {
        "place": str(vehicle["place"]),
        "driver": str(driver["name"]) if driver else "",
        "make": str(vehicle["vehicle_make"]),
        "inventory": str(vehicle["inventory_no"]),
        "personnel": str(driver["personnel_number"]) if driver else "",
        "many": len(drivers) != 1,
    }


def fleet_card(plate):
    key = vehicle_key(plate)
    if not key:
        return None
    places = _q("SELECT place_key FROM departures WHERE plate_key = ? GROUP BY place_key", (key,))
    if not places:
        return None
    latest = _one(
        """SELECT place, driver_name, vehicle_make, inventory_no, place_key
           FROM departures WHERE plate_key = ?
           ORDER BY depart_date DESC, seq DESC LIMIT 1""",
        (key,),
    )
    if not latest:
        return None
    personnel = _one(
        """SELECT personnel_number FROM waybills
           WHERE place_key = ? AND instr(vehicle_key, ?) > 0
           ORDER BY issue_date DESC LIMIT 1""",
        (str(latest["place_key"]), key),
    )
    return {
        "place": str(latest["place"]),
        "driver": str(latest["driver_name"]),
        "make": str(latest["vehicle_make"]),
        "inventory": str(latest["inventory_no"]),
        "personnel": str(personnel["personnel_number"]) if personnel else "",
        "many": len(places) > 1,
    }


def attach_fleet(trips, warnings):
    ambiguous = []
    unknown = []
    seen_ambiguous = set()
    seen_unknown = set()
    for trip in trips:
        plate = (trip.get("plate") or "").strip()
        if not trip.get("place"):
            card = directory_card(plate) if plate else None
            if not card and plate:
                card = fleet_card(plate)
            if card:
                trip["place"] = card["place"]
                if not trip.get("driverName"):
                    trip["driverName"] = card["driver"]
                if not trip.get("vehicleMake"):
                    trip["vehicleMake"] = card["make"]
                if not trip.get("inventoryNumber"):
                    trip["inventoryNumber"] = card["inventory"]
                if not trip.get("personnelNumber"):
                    trip["personnelNumber"] = card["personnel"]
                if card["many"] and plate not in seen_ambiguous:
                    seen_ambiguous.add(plate)
                    ambiguous.append(plate)
            elif plate:
                if plate not in seen_unknown:
                    seen_unknown.add(plate)
                    unknown.append(plate)
            if not trip.get("place"):
                trip["place"] = "не указано"
        if plate and (not trip.get("vehicleReg") or vehicle_key(trip["vehicleReg"]) == vehicle_key(plate)):
            trip["vehicleReg"] = " ".join([part for part in (trip.get("inventoryNumber"), plate) if part]).strip()
    if ambiguous:
        warnings.append(
            "Госномер %s в журнале выхода относится к нескольким инвентарным номерам. Для новых строк взят последний."
            % ", ".join(ambiguous)
        )
    if unknown:
        warnings.append(
            "Госномера %s ещё нет в справочнике. В журнал эти строки не пишутся, пока не будут автомобиль и водитель."
            % ", ".join(unknown)
        )


def _ensure_driver(name, personnel, place):
    name = _clean(name)
    if _missing(name):
        return False
    personnel = _clean(personnel) or "—"
    place = _clean(place) or "не указано"
    for row in _q("SELECT name, personnel_number, place FROM drivers"):
        if canon(row["name"]) == canon(name) and canon(row["personnel_number"]) == canon(personnel) and canon(row["place"]) == canon(place):
            return False
    db().execute(
        "INSERT INTO drivers (id, name, personnel_number, place, place_key) VALUES (?, ?, ?, ?, ?)",
        (str(uuid.uuid4()), name, personnel, place, canon(place)),
    )
    return True


def _ensure_vehicle(plate, make, inventory, place):
    plate = _clean(plate)
    if _missing(plate):
        return False
    plate_key = vehicle_key(plate)
    if _one("SELECT id FROM vehicles WHERE plate_key = ?", (plate_key,)):
        return False
    make = _clean(make) or "—"
    inventory = _clean(inventory) or "—"
    place = _clean(place) or "не указано"
    db().execute(
        """INSERT INTO vehicles (
          id, vehicle_make, inventory_no, inventory_key, plate, plate_key, place, place_key
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
        (str(uuid.uuid4()), make, inventory, inventory_key(inventory), plate, plate_key, place, canon(place)),
    )
    return True


def park_incomplete(trips, warnings):
    """Если участка нет, в справочник пишутся только машина и водитель, строка журнала пропускается."""
    kept = []
    cars = []
    drivers = []
    for trip in trips:
        place = trip.get("place") or ""
        plate = (trip.get("plate") or "").strip()
        if not _missing(place):
            kept.append(trip)
            continue
        if _ensure_vehicle(plate, trip.get("vehicleMake"), trip.get("inventoryNumber"), "не указано"):
            cars.append(plate)
        if _ensure_driver(trip.get("driverName"), trip.get("personnelNumber"), "не указано"):
            drivers.append(_clean(trip.get("driverName")))
    if cars or drivers:
        warnings.append(
            "Добавлены только автомобили и водители: %s. Водители: %s. Остальное по этим строкам пропущено."
            % (", ".join(cars) or "новых машин нет", ", ".join(drivers) or "новых водителей нет")
        )
    return kept


def last_odometer(inventory, before_iso):
    row = _one(
        """SELECT odo_end FROM departures
           WHERE inventory_key = ? AND odo_end IS NOT NULL AND return_date < ?
           ORDER BY return_date DESC, depart_date DESC, seq DESC LIMIT 1""",
        (inventory, before_iso),
    )
    if not row or row["odo_end"] is None:
        return None
    return whole_number(row["odo_end"])


def build_departure_drafts(trips, warnings, period):
    before_iso = "%s-01" % period
    running = {}
    missing_history = []
    missing_mileage = []
    seen_history = set()
    seen_mileage = set()
    gaps = []
    readings = {}
    ordered = sorted(trips, key=lambda trip: (trip["issue"]["iso"], trip["row"]))
    for trip in ordered:
        ident = "%s|%s" % (trip["sheet"], trip["row"])
        inventory = inventory_key(trip.get("inventoryNumber") or "")
        if trip.get("odoStart") is not None or trip.get("odoEnd") is not None:
            readings[ident] = {"odoStart": trip.get("odoStart"), "odoEnd": trip.get("odoEnd")}
            if inventory:
                if inventory not in running:
                    running[inventory] = last_odometer(inventory, before_iso)
                prev = running.get(inventory)
                if prev is not None and trip.get("odoStart") is not None and abs(prev - trip["odoStart"]) > 0.5:
                    gaps.append("%s: в журнале %s, в ежедневнике %s" % (inventory, prev, trip["odoStart"]))
                if trip.get("odoEnd") is not None:
                    running[inventory] = trip["odoEnd"]
            continue
        if not inventory:
            readings[ident] = {"odoStart": None, "odoEnd": None}
            continue
        if inventory not in running:
            running[inventory] = last_odometer(inventory, before_iso)
        prev = running.get(inventory)
        if prev is not None and trip.get("mileageKm") is not None:
            odo_end = round((prev + trip["mileageKm"]) * 1000) / 1000
            odo_end = whole_number(odo_end)
            readings[ident] = {"odoStart": prev, "odoEnd": odo_end}
            running[inventory] = odo_end
        else:
            readings[ident] = {"odoStart": None, "odoEnd": None}
            if prev is None:
                if inventory not in seen_history:
                    seen_history.add(inventory)
                    missing_history.append(inventory)
            elif inventory not in seen_mileage:
                seen_mileage.add(inventory)
                missing_mileage.append(inventory)
    if missing_history:
        warnings.append(
            "Спидометр не продолжен по инвентарным номерам %s: в журнале выхода нет предыдущих показаний."
            % ", ".join(missing_history)
        )
    if missing_mileage:
        warnings.append(
            "Спидометр не продолжен по инвентарным номерам %s: в ежедневнике нет пробега за день."
            % ", ".join(missing_mileage)
        )
    if gaps:
        warnings.append("Показания спидометра не сходятся с хвостом журнала: %s." % "; ".join(gaps[:6]))
    drafts = []
    for trip in trips:
        reading = readings.get("%s|%s" % (trip["sheet"], trip["row"])) or {"odoStart": None, "odoEnd": None}
        drafts.append({
            "place": trip["place"],
            "departDate": trip["issue"]["iso"],
            "departLabel": trip["issue"]["label"],
            "subdivision": DEPARTURE_DEFAULTS["subdivision"],
            "driverName": trip["driverName"],
            "waybillNumber": format_waybill(trip.get("waybillNumber") or "")["display"],
            "vehicleMake": trip.get("vehicleMake") or "",
            "inventoryNumber": (trip.get("inventoryNumber") or "").strip(),
            "plate": (trip.get("plate") or "").strip(),
            "techOut": DEPARTURE_DEFAULTS["techOut"],
            "sealOut": DEPARTURE_DEFAULTS["sealOut"],
            "odoStart": reading["odoStart"],
            "departTime": DEPARTURE_DEFAULTS["departTime"],
            "purpose": trip.get("purpose") or "",
            "disposition": DEPARTURE_DEFAULTS["disposition"],
            "returnDue": DEPARTURE_DEFAULTS["returnDue"],
            "returnDate": trip["issue"]["endIso"],
            "returnLabel": format_short_date(trip["issue"]["endIso"]),
            "returnTime": DEPARTURE_DEFAULTS["returnTime"],
            "techIn": DEPARTURE_DEFAULTS["techIn"],
            "sealIn": DEPARTURE_DEFAULTS["sealIn"],
            "odoEnd": reading["odoEnd"],
            "gibdd": DEPARTURE_DEFAULTS["gibdd"],
            "dutySign": DEPARTURE_DEFAULTS["dutySign"],
            "mileageKm": trip.get("mileageKm"),
        })
    return drafts


def same_reading(left, right):
    if left is None or right is None:
        return left is None and right is None
    return abs(float(left) - float(right)) < 0.51


def date_token(label):
    return str(label or "").replace(".", "").replace(" ", "").replace("\u2013", "").replace("\u2014", "").replace("-", "")


def reconcile_period(period, trips):
    journal = [map_departure(row) for row in _q("SELECT * FROM departures WHERE period = ? ORDER BY seq", (period,))]
    used = set()
    differences = []
    only_gsm = []
    matched = 0
    same = 0
    for trip in trips:
        plate = vehicle_key(trip.get("plate") or "")
        bill = format_waybill(trip.get("waybillNumber") or "")["display"]
        hit = None
        for row in journal:
            if row["id"] in used or vehicle_key(row["plate"]) != plate:
                continue
            if same_reading(row["odoStart"], trip.get("odoStart")) and same_reading(row["odoEnd"], trip.get("odoEnd")):
                hit = row
                break
        if not hit:
            only_gsm.append(
                "%s № %s %s, спидометр %s–%s"
                % (
                    trip.get("plate") or trip.get("sheet"),
                    bill,
                    trip["issue"]["label"],
                    "—" if trip.get("odoStart") is None else trip.get("odoStart"),
                    "—" if trip.get("odoEnd") is None else trip.get("odoEnd"),
                )
            )
            continue
        used.add(hit["id"])
        matched += 1
        notes = []
        if hit["waybillNumber"] != bill:
            notes.append("номер в журнале %s, в ежедневнике %s" % (hit["waybillNumber"], bill))
        if date_token(hit["departLabel"]) != date_token(trip["issue"]["label"]):
            notes.append("дата в журнале %s, в ежедневнике %s" % (hit["departLabel"], trip["issue"]["label"]))
        if not same_reading(hit["mileageKm"], trip.get("mileageKm")):
            notes.append(
                "пробег в журнале %s, в ежедневнике %s"
                % ("—" if hit["mileageKm"] is None else hit["mileageKm"], "—" if trip.get("mileageKm") is None else trip.get("mileageKm"))
            )
        if notes:
            differences.append("%s: %s" % (hit["place"], "; ".join(notes)))
        else:
            same += 1
    only_journal = [
        "%s № %s %s, %s" % (row["place"], row["waybillNumber"], row["departLabel"], row["plate"])
        for row in journal
        if row["id"] not in used
    ]
    return {
        "period": period,
        "gsmRows": len(trips),
        "journalRows": len(journal),
        "matched": matched,
        "same": same,
        "differences": differences,
        "onlyGsm": only_gsm,
        "onlyJournal": only_journal,
    }


def remembered_file(file_hash):
    hashed = _one(
        """SELECT u.*, h.filename AS source_name
           FROM file_hashes h JOIN uploads u ON u.id = h.upload_id
           WHERE h.sha256 = ?""",
        (file_hash,),
    )
    if hashed:
        return {"upload": map_upload(hashed), "filename": str(hashed["source_name"] or hashed["filename"])}
    legacy = _one("SELECT * FROM uploads WHERE sha256 = ?", (file_hash,))
    if not legacy:
        return None
    return {"upload": map_upload(legacy), "filename": str(legacy["filename"])}


def assert_inside_file(trips):
    waybills = {}
    days = {}
    for trip in trips:
        bill = format_waybill(trip.get("waybillNumber") or "")
        _name, place_key = place_identity(trip.get("place"), trip.get("plate") or trip.get("vehicleReg"), trip.get("sheet"))
        bill_id = "%s|%s" % (place_key, bill["key"])
        previous = waybills.get(bill_id)
        if previous:
            raise ImportRejected(
                "Загрузка отклонена: внутри файла один и тот же путевой лист указан дважды — участок «%s», № %s, вкладка «%s» строка %s и вкладка «%s» строка %s. На разных машинах одинаковый номер допустим, если участки разные. Файл не проведён."
                % (trip["place"], bill["display"], previous["sheet"], previous["row"], trip["sheet"], trip["row"])
            )
        waybills[bill_id] = trip
        if trip.get("vehicleReg"):
            day_id = "%s|%s|%s" % (canon(trip["place"]), vehicle_key(trip["vehicleReg"]), trip["issue"]["label"])
            same_day = days.get(day_id)
            if same_day:
                raise ImportRejected(
                    "Загрузка отклонена: %s по участку «%s» автомобиль «%s» указан дважды (строки %s и %s). В журнал за этот день достаточно одной строки, файл не проведён."
                    % (trip["issue"]["label"], trip["place"], trip["vehicleReg"], same_day["row"], trip["row"])
                )
            days[day_id] = trip


def used_place_numbers(place_key, year):
    rows = _q(
        """SELECT waybill_key FROM waybills
           WHERE place_key = ? AND substr(period, 1, 4) = ? AND waybill_key GLOB '[0-9]*'""",
        (place_key, year),
    )
    return set(int(row["waybill_key"]) for row in rows)


def shift_place_numbers(place_key, year, start):
    """Сдвигает номера участка с start и выше на один вперёд, чтобы освободить start."""
    conn = db()
    for table in ("waybills", "departures"):
        rows = conn.execute(
            """SELECT id, waybill_key FROM %s
               WHERE place_key = ? AND substr(period, 1, 4) = ?
                 AND waybill_key GLOB '[0-9]*' AND CAST(waybill_key AS INTEGER) >= ?
               ORDER BY CAST(waybill_key AS INTEGER) DESC"""
            % table,
            (place_key, year, start),
        ).fetchall()
        for row in rows:
            bill = format_waybill(str(int(row["waybill_key"]) + 1))
            conn.execute(
                "UPDATE %s SET waybill_number = ?, waybill_key = ? WHERE id = ?" % table,
                (bill["display"], bill["key"], row["id"]),
            )


def next_free_number(used, lower, upper):
    number = lower + 1
    while number in used:
        number += 1
    if upper is not None and number >= upper:
        return None
    return number


def dated_place_numbers(place_key, year):
    rows = _q(
        """SELECT issue_date, waybill_key FROM waybills
           WHERE place_key = ? AND substr(period, 1, 4) = ? AND waybill_key GLOB '[0-9]*'""",
        (place_key, year),
    )
    return [(str(row["issue_date"]), int(row["waybill_key"])) for row in rows]


def date_bounds(dated, iso):
    before = 0
    after = None
    before_date = None
    after_date = None
    for date, number in dated:
        if date < iso and number >= before:
            before = number
            before_date = date
        if date > iso and (after is None or number < after):
            after = number
            after_date = date
    return before, after, before_date, after_date


def check_number_order(trips, period, warnings):
    """Свободный номер берётся по дате: между путевым предыдущей даты и путевым следующей."""
    year = str(period or "")[:4]
    groups = {}
    for trip in trips:
        _name, key = place_identity(trip.get("place"), trip.get("plate") or trip.get("vehicleReg"), trip.get("sheet"))
        label = trip["place"] if _name != "не указано" else (trip.get("plate") or trip.get("sheet") or "не указано")
        groups.setdefault(key, {"place": label, "trips": []})["trips"].append(trip)
    for key, bucket in groups.items():
        ordered = sorted(bucket["trips"], key=lambda trip: (trip["issue"]["iso"], trip["row"], trip["sheet"]))
        used = used_place_numbers(key, year)
        dated = dated_place_numbers(key, year)
        earlier = neighbor_number(key, period, True)
        later = neighbor_number(key, period, False)
        kept = []
        assigned = []
        for trip in ordered:
            iso = trip["issue"]["iso"]
            before, after, before_date, after_date = date_bounds(dated, iso)
            bill = format_waybill(trip.get("waybillNumber") or "")
            number = int(bill["key"]) if str(bill["key"]).isdigit() else None
            fits = number is not None and number not in used and number > before and (after is None or number < after)
            if not fits:
                free = next_free_number(used, before, after)
                if free is None and after is not None:
                    shift_place_numbers(key, year, after)
                    moved = []
                    for old_date, old_number in dated:
                        moved.append((old_date, old_number + 1 if old_number >= after else old_number))
                    dated = moved
                    used = set(item[1] for item in dated)
                    refreshed = []
                    for done, old_number in assigned:
                        if old_number >= after:
                            old_number += 1
                            done["waybillNumber"] = format_waybill(str(old_number))["display"]
                        refreshed.append((done, old_number))
                    assigned = refreshed
                    kept = [item[1] for item in assigned]
                    free = after
                    warnings.append(
                        "По участку «%s» на %s между соседними датами не было свободного номера. Номера с %s сдвинуты на один вперёд, строке поставлен № %s."
                        % (bucket["place"], trip["issue"]["label"], format_waybill(str(after))["display"], format_waybill(str(free))["display"])
                    )
                if free is None:
                    raise ImportRejected(
                        "Загрузка отклонена: по участку «%s» на %s не удалось подобрать номер. Файл не проведён."
                        % (bucket["place"], trip["issue"]["label"])
                    )
                was = bill["display"] if number is not None else "без номера"
                trip["waybillNumber"] = format_waybill(str(free))["display"]
                if before_date and after_date:
                    where = "между %s и %s" % (format_short_date(before_date), format_short_date(after_date))
                elif after_date:
                    where = "до %s" % format_short_date(after_date)
                elif before_date:
                    where = "после %s" % format_short_date(before_date)
                else:
                    where = "по дате %s" % trip["issue"]["label"]
                warnings.append(
                    "По участку «%s» на %s номер %s пропущен или уже занят. %s поставлен свободный № %s."
                    % (bucket["place"], trip["issue"]["label"], was, where[:1].upper() + where[1:], trip["waybillNumber"])
                )
                number = free
            used.add(number)
            dated.append((iso, number))
            kept.append(number)
            assigned.append((trip, number))
        if earlier is not None and kept and min(kept) > earlier + 1:
            warnings.append(
                "По участку «%s» предыдущий месяц закончился на № %s, а ближайший номер этой загрузки — %s. Между ними остался пропуск."
                % (bucket["place"], format_waybill(str(earlier))["display"], format_waybill(str(min(kept)))["display"])
            )
        if later is not None and kept and max(kept) < later - 1:
            warnings.append(
                "По участку «%s» файл заканчивается на № %s, а следующий месяц начинается с № %s. Между ними остался пропуск."
                % (bucket["place"], format_waybill(str(max(kept)))["display"], format_waybill(str(later))["display"])
            )


def import_workbook(filename, data, kind="gsm"):
    with _lock:
        ensure_seeded_locked()
        file_hash = hashlib.sha256(data).hexdigest()
        same_file = remembered_file(file_hash)
        if same_file:
            upload = same_file["upload"]
            raise ImportRejected(
                "Повторная загрузка отклонена: этот же файл уже есть в базе. «%s» проведён %s и закрыл %s: %s. Повторно один и тот же файл не проводится."
                % (
                    same_file["filename"],
                    format_stamp(upload["uploadedAt"]),
                    period_label(upload["period"]),
                    counts_phrase(upload["waybillCount"], upload["departureCount"]),
                )
            )
        parsed = parse_gsm(data)
        periods = set()
        for trip in parsed["trips"]:
            periods.add(trip["issue"]["period"])
            periods.add(trip["issue"]["endIso"][:7])
        if not periods:
            raise ImportRejected("Загрузка отклонена: в файле нет дат, журнал не к чему привязать.")
        if len(periods) > 1:
            labels = ", ".join(period_label(item) for item in sorted(periods))
            raise ImportRejected(
                "Загрузка отклонена: в файле даты разных месяцев (%s). Ежедневник проводится за один календарный месяц — разнесите месяцы по отдельным файлам."
                % labels
            )
        period = list(periods)[0]
        warnings = []
        attach_fleet(parsed["trips"], warnings)
        parsed["trips"] = park_incomplete(parsed["trips"], warnings)
        if not parsed["trips"]:
            for line in warnings:
                add_notice("warning", line, period)
            message = "Добавлены только автомобили и водители. Остальное пропущено."
            return {"message": message, "warnings": warnings, "upload": None, "recognized": parsed["recognized"]}
        hint = month_hint_from_filename(filename)
        if hint and hint != period:
            warnings.append(
                "Имя файла похоже на %s, а даты в ячейках относятся к %s. В журнал записан %s по датам ячеек."
                % (period_label(hint), period_label(period), period_label(period))
            )
        latest = last_upload()
        closed = _one("SELECT * FROM uploads WHERE period = ?", (period,))
        if closed:
            upload = map_upload(closed)
            raise ImportRejected(
                "Повторная загрузка отклонена: %s уже есть в базе, файл «%s» от %s: %s. Этот месяц повторно не загружается. Удалите его отдельно и загрузите файл заново."
                % (
                    period_label(period),
                    upload["filename"],
                    format_stamp(upload["uploadedAt"]),
                    counts_phrase(upload["waybillCount"], upload["departureCount"]),
                )
            )
        if parsed["assignWaybillNumbers"]:
            if not parsed["trips"]:
                raise ImportRejected("Загрузка отклонена: в файле нет путевых листов и нет колонки с их номерами.")
            warnings.append("Номера присвоены отдельно по каждому участку. В одном участке номер не повторяется ни в каком месяце: счёт идёт с 1 января, а номера из журнала за июль уже являются этим продолжением.")
        conn = db()
        with _transaction(conn):
            check_number_order(parsed["trips"], period, warnings)
            parsed["trips"].sort(key=lambda trip: (canon(trip.get("place") or ""), trip["issue"]["iso"], trip["row"], trip["sheet"]))
            assert_inside_file(parsed["trips"])
            for trip in parsed["trips"]:
                bill = format_waybill(trip.get("waybillNumber") or "")
                _name, place_key = place_identity(trip.get("place"), trip.get("plate") or trip.get("vehicleReg"), trip.get("sheet"))
                existing = _one(
                    """SELECT w.waybill_number, w.issue_label, w.period, u.filename
                       FROM waybills w JOIN uploads u ON u.id = w.upload_id
                       WHERE w.place_key = ? AND w.waybill_key = ?""",
                    (place_key, bill["key"]),
                )
                if existing:
                    raise ImportRejected(
                        "Загрузка отклонена: на участке «%s» номер %s уже есть и здесь не повторяется ни в каком месяце. Строка от %s (лист «%s», строка %s) совпала с %s из файла «%s» (%s, № %s). Счёт по участку идёт с 1 января, июльские номера — его продолжение. Файл не проведён."
                        % (
                            trip["place"],
                            bill["display"],
                            trip["issue"]["label"],
                            trip["sheet"],
                            trip["row"],
                            period_label(str(existing["period"])),
                            existing["filename"],
                            existing["issue_label"],
                            existing["waybill_number"],
                        )
                    )
                if trip.get("vehicleReg"):
                    same_day = _one(
                        """SELECT w.waybill_number, w.period, u.filename
                           FROM waybills w JOIN uploads u ON u.id = w.upload_id
                           WHERE w.place_key = ? AND w.vehicle_key = ? AND w.issue_label = ?""",
                        (canon(trip["place"]), vehicle_key(trip["vehicleReg"]), trip["issue"]["label"]),
                    )
                    if same_day:
                        raise ImportRejected(
                            "Загрузка отклонена: %s по участку «%s» автомобиль «%s» уже стоит в журнале за %s (лист № %s, файл «%s»). Файл целиком не проведён."
                            % (
                                trip["issue"]["label"],
                                trip["place"],
                                trip["vehicleReg"],
                                period_label(str(same_day["period"])),
                                same_day["waybill_number"],
                                same_day["filename"],
                            )
                        )
            drafts = build_departure_drafts(parsed["trips"], warnings, period)
            upload_id = str(uuid.uuid4())
            uploaded_at = _now()
            if _one("SELECT id FROM uploads WHERE sha256 = ?", (file_hash,)) or _one("SELECT id FROM uploads WHERE period = ?", (period,)):
                raise ImportRejected("Повторная загрузка отклонена: этот месяц или этот файл уже проводится другой записью.")
            for trip in parsed["trips"]:
                _insert_waybill(upload_id, period, trip)
            seq_row = _one("SELECT COALESCE(MAX(seq), 0) AS n FROM departures")
            seq_base = int(seq_row["n"] or 0) if seq_row else 0
            for index, row in enumerate(drafts):
                _insert_departure(upload_id, period, seq_base + index + 1, row)
            conn.execute(
                """INSERT INTO uploads (
                  id, filename, sha256, period, uploaded_at, kind, waybill_count, departure_count, warnings
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (
                    upload_id,
                    filename,
                    file_hash,
                    period,
                    uploaded_at,
                    kind,
                    len(parsed["trips"]),
                    len(drafts),
                    json.dumps(warnings, ensure_ascii=False),
                ),
            )
            conn.execute(
                "INSERT INTO file_hashes (sha256, upload_id, filename) VALUES (?, ?, ?)",
                (file_hash, upload_id, filename),
            )
        upload = map_upload(_one("SELECT * FROM uploads WHERE id = ?", (upload_id,)))
        message = "%s проведён: %s. Номер путевого листа свой у каждого участка и на этом участке не повторяется ни в каком месяце. С 1 января номера идут подряд, журнал за июль — уже их продолжение." % (
            period_label(period),
            counts_phrase(len(parsed["trips"]), len(drafts)),
        )
        for line in warnings:
            add_notice("warning", line, period)
        return {"message": message, "warnings": warnings, "upload": upload, "recognized": parsed["recognized"]}


def add_notice(kind, message, period=""):
    text = str(message or "").strip()
    if not text:
        return
    db().execute(
        "INSERT INTO notices (id, created_at, kind, period, message) VALUES (?, ?, ?, ?, ?)",
        (str(uuid.uuid4()), _now(), "error" if kind == "error" else "warning", str(period or ""), text),
    )


def list_notices():
    rows = _q("SELECT * FROM notices ORDER BY created_at DESC")
    return [
        {
            "id": str(row["id"]),
            "createdAt": str(row["created_at"]),
            "kind": "Ошибка" if row["kind"] == "error" else "Предупреждение",
            "period": str(row["period"] or ""),
            "message": str(row["message"]),
        }
        for row in rows
    ]


def clear_notices():
    db().execute("DELETE FROM notices")
    return {"message": "Журнал ошибок и предупреждений очищен."}


def ensure_seeded_locked():
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        return
    seed()


def _known_drivers(waybills, saved):
    people = []
    seen = set()
    for row in waybills:
        name = row["driverName"].strip()
        if not name:
            continue
        key = (canon(row["place"]), canon(name), canon(row["personnelNumber"]))
        if key in seen:
            continue
        seen.add(key)
        people.append({
            "id": "",
            "name": name,
            "personnelNumber": row["personnelNumber"],
            "place": row["place"],
            "source": "journal",
        })
    for row in saved:
        key = (canon(row["place"]), canon(row["name"]), canon(row["personnelNumber"]))
        if key in seen:
            continue
        seen.add(key)
        item = dict(row)
        item["source"] = "directory"
        people.append(item)
    people.sort(key=lambda item: (canon(item["place"]), canon(item["name"])))
    return people


def _known_vehicles(departures, saved):
    cars = []
    seen = set()
    for row in departures:
        plate = row["plate"].strip()
        if not plate:
            continue
        key = (canon(row["place"]), vehicle_key(plate), inventory_key(row["inventoryNumber"]))
        if key in seen:
            continue
        seen.add(key)
        cars.append({
            "id": "",
            "vehicleMake": row["vehicleMake"],
            "inventoryNumber": row["inventoryNumber"],
            "plate": plate,
            "place": row["place"],
            "source": "journal",
        })
    for row in saved:
        key = (canon(row["place"]), vehicle_key(row["plate"]), inventory_key(row["inventoryNumber"]))
        if key in seen:
            continue
        seen.add(key)
        item = dict(row)
        item["source"] = "directory"
        cars.append(item)
    cars.sort(key=lambda item: (canon(item["place"]), vehicle_key(item["plate"])))
    return cars


def list_state():
    with _lock:
        ensure_seeded_locked()
        uploads = [map_upload(row) for row in _q("SELECT * FROM uploads ORDER BY period")]
        waybills = [
            map_waybill(row)
            for row in _q(
                """SELECT * FROM waybills
                   ORDER BY period,
                     (SELECT MIN(w2.issue_date) FROM waybills w2 WHERE w2.period = waybills.period AND w2.place_key = waybills.place_key),
                     place,
                     issue_date,
                     waybill_number"""
            )
        ]
        departures = [map_departure(row) for row in _q("SELECT * FROM departures ORDER BY period, seq")]
        latest = uploads[-1] if uploads else None
        saved_drivers = [map_driver(row) for row in _q("SELECT * FROM drivers ORDER BY place, name")]
        saved_vehicles = [map_vehicle(row) for row in _q("SELECT * FROM vehicles ORDER BY place, plate")]
        drivers = _known_drivers(waybills, saved_drivers)
        vehicles = _known_vehicles(departures, saved_vehicles)
        return {
            "uploads": uploads,
            "waybills": waybills,
            "departures": departures,
            "drivers": drivers,
            "vehicles": vehicles,
            "lastPeriod": latest["period"] if latest else None,
            "nextPeriod": next_period(latest["period"]) if latest else None,
        }


def delete_upload(upload_id):
    with _lock:
        ensure_seeded_locked()
        row = _one("SELECT * FROM uploads WHERE id = ?", (upload_id,))
        if not row:
            raise ImportRejected("Такой загрузки в базе нет.")
        upload = map_upload(row)
        conn = db()
        conn.execute("BEGIN IMMEDIATE")
        try:
            kept = _remember_upload_fleet(conn, upload_id)
            conn.execute("DELETE FROM waybills WHERE upload_id = ?", (upload_id,))
            conn.execute("DELETE FROM departures WHERE upload_id = ?", (upload_id,))
            conn.execute("DELETE FROM file_hashes WHERE upload_id = ?", (upload_id,))
            conn.execute("DELETE FROM uploads WHERE id = ?", (upload_id,))
            conn.execute("COMMIT")
        except Exception:
            try:
                conn.execute("ROLLBACK")
            except sqlite3.Error:
                pass
            raise
        return {
            "message": "Месяц %s удалён: снято %s. Водители и машины остались в базе (%s и %s). Этот месяц можно загрузить снова."
            % (
                period_label(upload["period"]),
                counts_phrase(upload["waybillCount"], upload["departureCount"]),
                kept["drivers"],
                kept["vehicles"],
            )
        }


def _remember_upload_fleet(conn, upload_id):
    """Копирует водителей и машины месяца в справочник, чтобы удаление журнала их не стирало."""
    drivers = 0
    known = {
        (canon(row["place"]), canon(row["name"]), canon(row["personnel_number"]))
        for row in conn.execute("SELECT name, personnel_number, place FROM drivers")
    }
    for row in conn.execute("SELECT driver_name, personnel_number, place FROM waybills WHERE upload_id = ?", (upload_id,)):
        name = _clean(row["driver_name"])
        personnel = _clean(row["personnel_number"]) or "—"
        place = _clean(row["place"]) or "не указано"
        if _missing(name):
            continue
        key = (canon(place), canon(name), canon(personnel))
        if key in known:
            continue
        conn.execute(
            "INSERT INTO drivers (id, name, personnel_number, place, place_key) VALUES (?, ?, ?, ?, ?)",
            (str(uuid.uuid4()), name, personnel, place, canon(place)),
        )
        known.add(key)
        drivers += 1
    vehicles = 0
    plates = {str(row["plate_key"]) for row in conn.execute("SELECT plate_key FROM vehicles")}
    for row in conn.execute(
        "SELECT vehicle_make, inventory_no, plate, place FROM departures WHERE upload_id = ?",
        (upload_id,),
    ):
        plate = _clean(row["plate"])
        if _missing(plate):
            continue
        plate_key = vehicle_key(plate)
        if plate_key in plates:
            continue
        make = _clean(row["vehicle_make"]) or "—"
        inventory = _clean(row["inventory_no"]) or "—"
        place = _clean(row["place"]) or "не указано"
        conn.execute(
            """INSERT INTO vehicles (
              id, vehicle_make, inventory_no, inventory_key, plate, plate_key, place, place_key
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            (str(uuid.uuid4()), make, inventory, inventory_key(inventory), plate, plate_key, place, canon(place)),
        )
        plates.add(plate_key)
        vehicles += 1
    return {"drivers": drivers, "vehicles": vehicles}


def _clean(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def _missing(value):
    text = _clean(value)
    return (not text) or canon(text) in ("не указано", "-", "—")


def _next_place_number(place_key, period, reserved):
    year = str(period or "")[:4]
    earlier = _one(
        """SELECT MAX(CAST(waybill_key AS INTEGER)) AS n FROM waybills
           WHERE place_key = ? AND waybill_key GLOB '[0-9]*' AND period <= ? AND substr(period, 1, 4) = ?""",
        (place_key, period, year),
    )
    later = neighbor_number(place_key, period, False)
    number = int(earlier["n"] or 0) + 1 if earlier and earlier["n"] is not None else 1
    used = reserved.setdefault(place_key, set())
    while True:
        if later is not None and number >= later:
            return None
        if number not in used and not _one(
            "SELECT id FROM waybills WHERE place_key = ? AND waybill_key = ?",
            (place_key, str(number)),
        ):
            used.add(number)
            return number
        number += 1


def apply_directory():
    changed = 0
    reserved = {}
    vehicles = _q("SELECT * FROM vehicles")
    for vehicle in vehicles:
        drivers = _q("SELECT * FROM drivers WHERE place_key = ?", (str(vehicle["place_key"]),))
        driver = drivers[0] if len(drivers) == 1 else None
        departures = _q(
            "SELECT * FROM departures WHERE plate_key = ? ORDER BY period, depart_date, seq",
            (str(vehicle["plate_key"]),),
        )
        for row in departures:
            place_was_missing = _missing(row["place"])
            needs_car = place_was_missing or _missing(row["vehicle_make"]) or _missing(row["inventory_no"])
            needs_driver = driver is not None and _missing(row["driver_name"])
            if not needs_car and not needs_driver:
                continue
            place = str(vehicle["place"]) if place_was_missing else str(row["place"])
            make = str(vehicle["vehicle_make"]) if _missing(row["vehicle_make"]) else str(row["vehicle_make"])
            inventory = str(vehicle["inventory_no"]) if _missing(row["inventory_no"]) else str(row["inventory_no"])
            driver_name = str(driver["name"]) if needs_driver else str(row["driver_name"])
            waybill_number = str(row["waybill_number"])
            waybill_key = str(row["waybill_key"])
            if place_was_missing and not _missing(place):
                year = str(row["period"])[:4]
                clash = _one(
                    """SELECT id FROM departures
                       WHERE place_key = ? AND waybill_key = ? AND substr(period, 1, 4) = ? AND id != ?""",
                    (canon(place), waybill_key, year, row["id"]),
                )
                if clash or waybill_key in reserved.get(canon(place), set()):
                    assigned = _next_place_number(canon(place), str(row["period"]), reserved)
                    if assigned is not None:
                        bill = format_waybill(str(assigned))
                        waybill_number = bill["display"]
                        waybill_key = bill["key"]
                else:
                    reserved.setdefault(canon(place), set()).add(int(waybill_key) if str(waybill_key).isdigit() else waybill_key)
            db().execute(
                """UPDATE departures
                   SET place = ?, place_key = ?, driver_name = ?, vehicle_make = ?,
                       inventory_no = ?, inventory_key = ?, plate = ?, plate_key = ?,
                       waybill_number = ?, waybill_key = ?
                   WHERE id = ?""",
                (
                    place,
                    canon(place),
                    driver_name,
                    make,
                    inventory,
                    inventory_key(inventory),
                    str(vehicle["plate"]),
                    str(vehicle["plate_key"]),
                    waybill_number,
                    waybill_key,
                    row["id"],
                ),
            )
            changed += 1
            waybill = _one(
                "SELECT * FROM waybills WHERE period = ? AND waybill_key = ? AND place_key = ?",
                (row["period"], row["waybill_key"], row["place_key"]),
            )
            if not waybill:
                continue
            personnel = str(waybill["personnel_number"])
            if driver is not None and _missing(personnel):
                personnel = str(driver["personnel_number"])
            reg = " ".join([part for part in (inventory, str(vehicle["plate"])) if part])
            db().execute(
                """UPDATE waybills
                   SET place = ?, place_key = ?, driver_name = ?, personnel_number = ?,
                       vehicle_reg = ?, vehicle_key = ?, waybill_number = ?, waybill_key = ?
                   WHERE id = ?""",
                (
                    place,
                    canon(place),
                    driver_name if not _missing(driver_name) else str(waybill["driver_name"]),
                    personnel,
                    reg,
                    vehicle_key(reg),
                    waybill_number,
                    waybill_key,
                    waybill["id"],
                ),
            )
    return changed


def add_driver(payload):
    with _lock:
        ensure_seeded_locked()
        name = _clean(payload.get("name"))
        personnel = _clean(payload.get("personnelNumber"))
        place = _clean(payload.get("place"))
        if not name or not personnel or not place:
            raise ImportRejected("Укажите фамилию водителя, табельный номер и участок.")
        driver_id = str(uuid.uuid4())
        db().execute(
            "INSERT INTO drivers (id, name, personnel_number, place, place_key) VALUES (?, ?, ?, ?, ?)",
            (driver_id, name, personnel, place, canon(place)),
        )
        filled = apply_directory()
        tail = " В журналах заполнено строк: %s. Номер поставлен по участку машины, в другом участке он может повториться." % filled if filled else ""
        return {"driver": map_driver(_one("SELECT * FROM drivers WHERE id = ?", (driver_id,))), "message": "Водитель %s добавлен.%s" % (name, tail)}


def update_driver(payload):
    with _lock:
        ensure_seeded_locked()
        name = _clean(payload.get("name"))
        personnel = _clean(payload.get("personnelNumber"))
        place = _clean(payload.get("place"))
        old_name = _clean(payload.get("fromName"))
        old_personnel = _clean(payload.get("fromPersonnel"))
        old_place = _clean(payload.get("fromPlace"))
        if not name or not personnel or not place:
            raise ImportRejected("Укажите фамилию водителя, табельный номер и участок.")
        if not old_name or not old_place:
            raise ImportRejected("Не удалось понять, какого водителя править. Обновите страницу.")
        conn = db()
        conn.execute("BEGIN IMMEDIATE")
        try:
            changed = 0
            for row in _q("SELECT id, driver_name, personnel_number, place FROM waybills"):
                if canon(row["place"]) != canon(old_place) or canon(row["driver_name"]) != canon(old_name):
                    continue
                if old_personnel and canon(row["personnel_number"]) != canon(old_personnel):
                    continue
                conn.execute(
                    "UPDATE waybills SET driver_name = ?, personnel_number = ?, place = ?, place_key = ? WHERE id = ?",
                    (name, personnel, place, canon(place), row["id"]),
                )
                changed += 1
            for row in _q("SELECT id, driver_name, place FROM departures"):
                if canon(row["place"]) != canon(old_place) or canon(row["driver_name"]) != canon(old_name):
                    continue
                conn.execute(
                    "UPDATE departures SET driver_name = ?, place = ?, place_key = ? WHERE id = ?",
                    (name, place, canon(place), row["id"]),
                )
            driver_id = _clean(payload.get("id"))
            if driver_id:
                if not _one("SELECT id FROM drivers WHERE id = ?", (driver_id,)):
                    raise ImportRejected("Такого водителя в справочнике нет.")
                conn.execute(
                    "UPDATE drivers SET name = ?, personnel_number = ?, place = ?, place_key = ? WHERE id = ?",
                    (name, personnel, place, canon(place), driver_id),
                )
            else:
                for row in _q("SELECT id, name, personnel_number, place FROM drivers"):
                    if canon(row["place"]) == canon(old_place) and canon(row["name"]) == canon(old_name) and canon(row["personnel_number"]) == canon(old_personnel):
                        conn.execute(
                            "UPDATE drivers SET name = ?, personnel_number = ?, place = ?, place_key = ? WHERE id = ?",
                            (name, personnel, place, canon(place), row["id"]),
                        )
            conn.execute("COMMIT")
        except sqlite3.IntegrityError:
            conn.execute("ROLLBACK")
            raise ImportRejected("Правка не сохранена: на новом участке такой номер путевого листа уже есть.")
        except Exception:
            try:
                conn.execute("ROLLBACK")
            except sqlite3.Error:
                pass
            raise
        filled = apply_directory()
        return {"message": "Водитель %s сохранён. В журналах обновлено строк: %s." % (name, changed + filled)}


def delete_driver(driver_id):
    with _lock:
        ensure_seeded_locked()
        row = _one("SELECT * FROM drivers WHERE id = ?", (driver_id,))
        if not row:
            raise ImportRejected("Такого водителя в справочнике нет.")
        db().execute("DELETE FROM drivers WHERE id = ?", (driver_id,))
        return {"message": "Водитель %s удалён из справочника." % row["name"]}


def add_vehicle(payload):
    with _lock:
        ensure_seeded_locked()
        make = _clean(payload.get("vehicleMake"))
        inventory = _clean(payload.get("inventoryNumber"))
        plate = _clean(payload.get("plate"))
        place = _clean(payload.get("place"))
        if not make or not inventory or not plate or not place:
            raise ImportRejected("Укажите марку, инвентарный номер, госномер и участок.")
        plate_key = vehicle_key(plate)
        if _one("SELECT id FROM vehicles WHERE plate_key = ?", (plate_key,)):
            raise ImportRejected("Госномер %s уже есть в справочнике. Удалите прежнюю запись, если машину нужно записать заново." % plate)
        vehicle_id = str(uuid.uuid4())
        db().execute(
            """INSERT INTO vehicles (
              id, vehicle_make, inventory_no, inventory_key, plate, plate_key, place, place_key
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            (vehicle_id, make, inventory, inventory_key(inventory), plate, plate_key, place, canon(place)),
        )
        filled = apply_directory()
        tail = " В журналах заполнено строк: %s. Номер поставлен по участку машины, в другом участке он может повториться." % filled if filled else ""
        return {"vehicle": map_vehicle(_one("SELECT * FROM vehicles WHERE id = ?", (vehicle_id,))), "message": "Машина %s добавлена.%s" % (plate, tail)}


def update_vehicle(payload):
    with _lock:
        ensure_seeded_locked()
        make = _clean(payload.get("vehicleMake"))
        inventory = _clean(payload.get("inventoryNumber"))
        plate = _clean(payload.get("plate"))
        place = _clean(payload.get("place"))
        old_plate = _clean(payload.get("fromPlate"))
        old_inventory = _clean(payload.get("fromInventory"))
        old_place = _clean(payload.get("fromPlace"))
        if not make or not inventory or not plate or not place:
            raise ImportRejected("Укажите марку, инвентарный номер, госномер и участок.")
        if not old_plate or not old_place:
            raise ImportRejected("Не удалось понять, какую машину править. Обновите страницу.")
        new_plate_key = vehicle_key(plate)
        vehicle_id = _clean(payload.get("id"))
        other = _one("SELECT id FROM vehicles WHERE plate_key = ?", (new_plate_key,))
        if other and str(other["id"]) != vehicle_id and vehicle_key(old_plate) != new_plate_key:
            raise ImportRejected("Госномер %s уже записан у другой машины." % plate)
        reg = " ".join([part for part in (inventory, plate) if part])
        conn = db()
        conn.execute("BEGIN IMMEDIATE")
        try:
            changed = 0
            for row in _q("SELECT id, place, plate, inventory_no FROM departures"):
                if canon(row["place"]) != canon(old_place) or vehicle_key(row["plate"]) != vehicle_key(old_plate):
                    continue
                if old_inventory and inventory_key(row["inventory_no"]) != inventory_key(old_inventory):
                    continue
                conn.execute(
                    """UPDATE departures
                       SET place = ?, place_key = ?, vehicle_make = ?, inventory_no = ?, inventory_key = ?, plate = ?, plate_key = ?
                       WHERE id = ?""",
                    (place, canon(place), make, inventory, inventory_key(inventory), plate, new_plate_key, row["id"]),
                )
                changed += 1
            for row in _q("SELECT id, place, vehicle_reg, waybill_key FROM waybills"):
                if canon(row["place"]) != canon(old_place):
                    continue
                if vehicle_key(old_plate) not in vehicle_key(row["vehicle_reg"]):
                    continue
                conn.execute(
                    "UPDATE waybills SET place = ?, place_key = ?, vehicle_reg = ?, vehicle_key = ? WHERE id = ?",
                    (place, canon(place), reg, vehicle_key(reg), row["id"]),
                )
            if vehicle_id:
                if not _one("SELECT id FROM vehicles WHERE id = ?", (vehicle_id,)):
                    raise ImportRejected("Такой машины в справочнике нет.")
                conn.execute(
                    """UPDATE vehicles
                       SET vehicle_make = ?, inventory_no = ?, inventory_key = ?, plate = ?, plate_key = ?, place = ?, place_key = ?
                       WHERE id = ?""",
                    (make, inventory, inventory_key(inventory), plate, new_plate_key, place, canon(place), vehicle_id),
                )
            else:
                for row in _q("SELECT id, plate, inventory_no, place FROM vehicles"):
                    if canon(row["place"]) == canon(old_place) and vehicle_key(row["plate"]) == vehicle_key(old_plate) and inventory_key(row["inventory_no"]) == inventory_key(old_inventory):
                        conn.execute(
                            """UPDATE vehicles
                               SET vehicle_make = ?, inventory_no = ?, inventory_key = ?, plate = ?, plate_key = ?, place = ?, place_key = ?
                               WHERE id = ?""",
                            (make, inventory, inventory_key(inventory), plate, new_plate_key, place, canon(place), row["id"]),
                        )
            conn.execute("COMMIT")
        except sqlite3.IntegrityError:
            conn.execute("ROLLBACK")
            raise ImportRejected("Правка не сохранена: на новом участке такой номер путевого листа уже есть.")
        except Exception:
            try:
                conn.execute("ROLLBACK")
            except sqlite3.Error:
                pass
            raise
        filled = apply_directory()
        return {"message": "Машина %s сохранена. В журналах обновлено строк: %s." % (plate, changed + filled)}


def delete_vehicle(vehicle_id):
    with _lock:
        ensure_seeded_locked()
        row = _one("SELECT * FROM vehicles WHERE id = ?", (vehicle_id,))
        if not row:
            raise ImportRejected("Такой машины в справочнике нет.")
        db().execute("DELETE FROM vehicles WHERE id = ?", (vehicle_id,))
        return {"message": "Машина %s удалена из справочника." % row["plate"]}


def _update_waybill_row(conn, period, row):
    waybill = _one("SELECT * FROM waybills WHERE id = ? AND period = ?", (row.get("id"), period))
    if not waybill:
        raise ImportRejected("Строка путевого журнала не найдена. Обновите страницу и откройте месяц снова.")
    place = _clean(row.get("place")) or str(waybill["place"])
    driver = _clean(row.get("driverName")) or str(waybill["driver_name"])
    personnel = _clean(row.get("personnelNumber")) or str(waybill["personnel_number"])
    reg = _clean(row.get("vehicleReg")) or str(waybill["vehicle_reg"])
    if not place or not driver:
        raise ImportRejected("В строке № %s заполните участок и водителя." % waybill["waybill_number"])
    conn.execute(
        """UPDATE waybills
           SET place = ?, place_key = ?, driver_name = ?, personnel_number = ?, vehicle_reg = ?, vehicle_key = ?
           WHERE id = ?""",
        (place, canon(place), driver, personnel, reg, vehicle_key(reg), waybill["id"]),
    )
    conn.execute(
        """UPDATE departures
           SET place = ?, place_key = ?, driver_name = ?
           WHERE period = ? AND place_key = ? AND waybill_key = ?""",
        (place, canon(place), driver, period, waybill["place_key"], waybill["waybill_key"]),
    )


def update_month_rows(period, rows, kind="departures"):
    with _lock:
        ensure_seeded_locked()
        if not re.match(r"^\d{4}-\d{2}$", period or ""):
            raise ImportRejected("Не удалось определить месяц.")
        if not _one("SELECT id FROM uploads WHERE period = ?", (period,)):
            raise ImportRejected("За %s в базе нет месяца." % period_label(period))
        if not rows:
            raise ImportRejected("Нет строк для сохранения.")
        conn = db()
        conn.execute("BEGIN IMMEDIATE")
        try:
            for row in rows:
                if kind == "waybills":
                    _update_waybill_row(conn, period, row)
                    continue
                departure = _one("SELECT * FROM departures WHERE id = ? AND period = ?", (row.get("id"), period))
                if not departure:
                    raise ImportRejected("Строка журнала не найдена. Обновите страницу и откройте месяц снова.")
                place = _clean(row.get("place")) or str(departure["place"])
                driver = _clean(row.get("driverName")) or str(departure["driver_name"])
                make = _clean(row.get("vehicleMake"))
                inventory = _clean(row.get("inventoryNumber"))
                plate = _clean(row.get("plate"))
                if not place or not driver or not make or not inventory or not plate:
                    raise ImportRejected("В строке № %s заполните участок, водителя, марку, инвентарный номер и госномер." % departure["waybill_number"])
                odo_start = whole_number(row.get("odoStart"))
                odo_end = whole_number(row.get("odoEnd"))
                mileage = whole_number(row.get("mileageKm"))
                conn.execute(
                    """UPDATE departures
                       SET place = ?, place_key = ?, driver_name = ?, vehicle_make = ?,
                           inventory_no = ?, inventory_key = ?, plate = ?, plate_key = ?,
                           odo_start = ?, odo_end = ?, mileage_km = ?
                       WHERE id = ?""",
                    (place, canon(place), driver, make, inventory, inventory_key(inventory), plate, vehicle_key(plate), odo_start, odo_end, mileage, departure["id"]),
                )
                personnel = _clean(row.get("personnelNumber"))
                waybill = _one(
                    "SELECT * FROM waybills WHERE period = ? AND place_key = ? AND waybill_key = ?",
                    (period, departure["place_key"], departure["waybill_key"]),
                )
                if waybill:
                    reg = " ".join([part for part in (inventory, plate) if part])
                    conn.execute(
                        """UPDATE waybills
                           SET place = ?, place_key = ?, driver_name = ?, personnel_number = ?,
                               vehicle_reg = ?, vehicle_key = ?, mileage_km = ?
                           WHERE id = ?""",
                        (place, canon(place), driver, personnel or waybill["personnel_number"], reg, vehicle_key(reg), mileage, waybill["id"]),
                    )
            conn.execute(
                "UPDATE uploads SET waybill_count = (SELECT COUNT(*) FROM waybills WHERE upload_id = uploads.id), departure_count = (SELECT COUNT(*) FROM departures WHERE upload_id = uploads.id) WHERE period = ?",
                (period,),
            )
            conn.execute("COMMIT")
        except sqlite3.IntegrityError:
            conn.execute("ROLLBACK")
            raise ImportRejected("Правка не сохранена: участок и номер путевого листа совпали с другой строкой.")
        except Exception:
            try:
                conn.execute("ROLLBACK")
            except sqlite3.Error:
                pass
            raise
        return {"message": "Месяц %s сохранён." % period_label(period)}


def waybills_for_period(period):
    with _lock:
        ensure_seeded_locked()
        upload_row = _one("SELECT * FROM uploads WHERE period = ?", (period,))
        if not upload_row:
            raise ImportRejected(
                "За %s в базе нет проведённого ежедневника. Журнал скачивается по месяцам, сначала загрузите файл за этот месяц."
                % period_label(period)
            )
        rows = [
            map_waybill(row)
            for row in _q(
                """SELECT * FROM waybills WHERE period = ?
                   ORDER BY (SELECT MIN(issue_date) FROM waybills w2 WHERE w2.period = waybills.period AND w2.place_key = waybills.place_key),
                     place, issue_date, waybill_number""",
                (period,),
            )
        ]
        return {"upload": map_upload(upload_row), "rows": rows}


def departures_for_period(period):
    with _lock:
        ensure_seeded_locked()
        upload_row = _one("SELECT * FROM uploads WHERE period = ?", (period,))
        if not upload_row:
            raise ImportRejected("За %s в базе нет проведённого месяца. Журнал выхода скачивается по месяцам." % period_label(period))
        rows = [map_departure(row) for row in _q("SELECT * FROM departures WHERE period = ? ORDER BY seq", (period,))]
        return {"upload": map_upload(upload_row), "rows": rows}
