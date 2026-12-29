# -*- coding: utf-8 -*-
"""Адаптеры журналов A/D для единой загрузки документа."""

import hashlib
import os
import uuid

from core import autoload

from gsm_journal.errors import ImportRejected
from gsm_journal.parse_departure import parse_departure_journal
from gsm_journal.parse_gsm import parse_gsm
from gsm_journal.store import (
    _insert_departure,
    _insert_waybill,
    _now,
    _one,
    import_workbook,
    map_upload,
)
from core import db as core_db


def register():
    autoload.register_importer("gsm_daily_analysis", import_gsm_daily)
    autoload.register_importer("gsm_daily_flat", import_gsm_daily)
    autoload.register_importer("waybill_journal", import_waybill_journal)
    autoload.register_importer("departure_journal", import_departure_journal)


def _read_bytes(path):
    with open(path, "rb") as handle:
        return handle.read()


def import_gsm_daily(conn, path):
    # type: (object, str) -> dict
    """Ежедневник ГСМ (формат A/D) через ``import_workbook``."""
    _unused = conn
    data = _read_bytes(path)
    result = import_workbook(os.path.basename(path), data)
    upload = result.get("upload")
    if not upload:
        return {}
    wb = int(upload.get("waybillCount") or 0)
    dep = int(upload.get("departureCount") or 0)
    counts = {"gsm_waybills": wb, "gsm_departures": dep}
    if wb or dep:
        gsm_conn = core_db.shared_connection(profile="gsm")
        odo = gsm_conn.execute(
            "SELECT COUNT(*) FROM departures WHERE odo_end IS NOT NULL OR odo_start IS NOT NULL"
        ).fetchone()[0]
        if odo:
            counts["tire_odometer_readings"] = int(odo)
    return counts


def _single_period_upload(filename, data, kind, waybill_trips, departure_rows):
    file_hash = hashlib.sha256(data).hexdigest()
    periods = set()
    for trip in waybill_trips:
        periods.add(trip["issue"]["period"])
    for row in departure_rows:
        periods.add(row["depart"]["period"])
    if len(periods) != 1:
        raise ImportRejected(
            "В файле даты разных месяцев (%s). Загрузите один календарный месяц."
            % ", ".join(sorted(periods))
        )
    period = list(periods)[0]
    upload_id = str(uuid.uuid4())
    conn = core_db.shared_connection(profile="gsm")
    with core_db.transaction(conn):
        for trip in waybill_trips:
            _insert_waybill(upload_id, period, trip)
        seq_base = 0
        if departure_rows:
            seq_row = _one("SELECT COALESCE(MAX(seq), 0) AS n FROM departures")
            seq_base = int(seq_row["n"] or 0) if seq_row else 0
        for index, row in enumerate(departure_rows):
            _insert_departure(
                upload_id,
                period,
                seq_base + index + 1,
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
                file_hash,
                period,
                _now(),
                kind,
                len(waybill_trips),
                len(departure_rows),
                "[]",
            ),
        )
        conn.execute(
            "INSERT INTO file_hashes (sha256, upload_id, filename) VALUES (?, ?, ?)",
            (file_hash, upload_id, filename),
        )
    map_upload(_one("SELECT * FROM uploads WHERE id = ?", (upload_id,)))
    return period, len(waybill_trips), len(departure_rows)


def import_waybill_journal(conn, path):
    # type: (object, str) -> dict
    _unused = conn
    data = _read_bytes(path)
    parsed = parse_gsm(data)
    period, wb, _dep = _single_period_upload(
        os.path.basename(path), data, "opening", parsed["trips"], []
    )
    return {"gsm_waybills": wb}


def import_departure_journal(conn, path):
    # type: (object, str) -> dict
    _unused = conn
    data = _read_bytes(path)
    rows = parse_departure_journal(data)
    if not rows:
        return {}
    period = rows[0]["depart"]["period"]
    for row in rows[1:]:
        if row["depart"]["period"] != period:
            raise ImportRejected("В журнале выхода смешаны разные месяцы.")
    existing = _one("SELECT * FROM uploads WHERE period = ?", (period,))
    if existing:
        upload_id = str(existing["id"])
        gsm = core_db.shared_connection(profile="gsm")
        with core_db.transaction(gsm):
            seq_row = _one("SELECT COALESCE(MAX(seq), 0) AS n FROM departures")
            seq_base = int(seq_row["n"] or 0) if seq_row else 0
            for index, row in enumerate(rows):
                _insert_departure(
                    upload_id,
                    period,
                    seq_base + index + 1,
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
            gsm.execute(
                "UPDATE uploads SET departure_count = (SELECT COUNT(*) FROM departures WHERE upload_id = ?) WHERE id = ?",
                (upload_id, upload_id),
            )
        dep = len(rows)
    else:
        period, _wb, dep = _single_period_upload(
            os.path.basename(path), data, "opening", [], rows
        )
    counts = {"gsm_departures": dep}
    if dep:
        odo = core_db.shared_connection(profile="gsm").execute(
            "SELECT COUNT(*) FROM departures WHERE period = ? AND (odo_end IS NOT NULL OR odo_start IS NOT NULL)",
            (period,),
        ).fetchone()[0]
        if odo:
            counts["tire_odometer_readings"] = int(odo)
    return counts
