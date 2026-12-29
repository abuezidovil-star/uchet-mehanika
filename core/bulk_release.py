# -*- coding: utf-8 -*-
"""Массовое оформление медосмотра/техконтроля и выпуск путевых листов."""

from core import control, waybills


def _trim(value):
    return str(value or "").strip()


def prepare_and_release(
    conn,
    year,
    month,
    med_worker="",
    med_organization="",
    inspector="",
    overwrite=False,
    release=True,
    med_kind="предрейсовый",
    med_time="08:00",
    tech_time="08:05",
):
    """Создать/обновить медосмотр и техконтроль, затем выпустить ПЛ.

    Проблемные ПЛ пропускаются. Существующие записи без ``overwrite``
    не меняются. Водители без справочной записи пропускаются.
    """
    rows = waybills.list_waybills(conn, year=year, month=month)
    result = {
        "total": len(rows),
        "med_created": 0,
        "med_updated": 0,
        "med_existing": 0,
        "tech_created": 0,
        "tech_updated": 0,
        "tech_existing": 0,
        "skipped_no_driver": 0,
        "released": 0,
        "already_released": 0,
        "problems": 0,
        "errors": [],
    }
    medical_by_key = {}
    medical_by_driver_date = {}
    for row in control.list_medical(conn):
        date = _trim(row["check_date"])
        driver_id = int(row["driver_id"])
        waybill_no = _trim(row["waybill_no"])
        if waybill_no:
            medical_by_key.setdefault(
                (driver_id, date, waybill_no), row
            )
        else:
            medical_by_driver_date.setdefault(
                (driver_id, date), row
            )
    pretrip_by_key = {}
    pretrip_by_vehicle_date = {}
    for row in control.list_pretrip(conn):
        date = _trim(row["check_date"])
        vehicle_id = int(row["vehicle_id"])
        waybill_no = _trim(row["waybill_no"])
        if waybill_no:
            pretrip_by_key.setdefault(
                (vehicle_id, date, waybill_no), row
            )
        else:
            pretrip_by_vehicle_date.setdefault(
                (vehicle_id, date), row
            )
    for item in rows:
        driver_id = item.get("driver_id")
        if driver_id is None:
            result["skipped_no_driver"] += 1
            continue
        driver_id = int(driver_id)
        vehicle_id = int(item["vehicle_id"])
        date = _trim(item["date"])
        waybill_no = _trim(item["waybill_no"])
        medical = medical_by_key.get(
            (driver_id, date, waybill_no)
        ) or medical_by_driver_date.get((driver_id, date))
        try:
            if medical is not None:
                if overwrite:
                    control.save_medical(
                        conn,
                        {
                            "driver_id": driver_id,
                            "check_date": date,
                            "check_time": _trim(medical["check_time"])
                            or med_time,
                            "kind": med_kind,
                            "result": "допущен",
                            "waybill_no": waybill_no,
                            "medical_worker": _trim(med_worker),
                            "organization": _trim(med_organization),
                            "notes": "Массовое оформление: допущен",
                        },
                        int(medical["id"]),
                    )
                    result["med_updated"] += 1
                else:
                    result["med_existing"] += 1
            else:
                control.save_medical(
                    conn,
                    {
                        "driver_id": driver_id,
                        "check_date": date,
                        "check_time": med_time,
                        "kind": med_kind,
                        "result": "допущен",
                        "waybill_no": waybill_no,
                        "medical_worker": _trim(med_worker),
                        "organization": _trim(med_organization),
                        "notes": "Массовое оформление: допущен",
                    },
                )
                result["med_created"] += 1
        except Exception as exc:  # noqa: BLE001
            result["errors"].append(
                "медосмотр %s: %s" % (waybill_no, exc)
            )
        pretrip = pretrip_by_key.get(
            (vehicle_id, date, waybill_no)
        ) or pretrip_by_vehicle_date.get((vehicle_id, date))
        try:
            if pretrip is not None:
                if overwrite:
                    control.save_pretrip(
                        conn,
                        {
                            "vehicle_id": vehicle_id,
                            "driver_id": driver_id,
                            "check_date": date,
                            "check_time": _trim(pretrip["check_time"])
                            or tech_time,
                            "odometer": item.get("odometer_start"),
                            "waybill_no": waybill_no,
                            "result": "допущен",
                            "defects": "",
                            "checklist": list(control.PRETRIP_ITEMS),
                            "inspector": _trim(inspector),
                            "notes": "Массовое оформление: допущен",
                        },
                        int(pretrip["id"]),
                    )
                    result["tech_updated"] += 1
                else:
                    result["tech_existing"] += 1
            else:
                control.save_pretrip(
                    conn,
                    {
                        "vehicle_id": vehicle_id,
                        "driver_id": driver_id,
                        "check_date": date,
                        "check_time": tech_time,
                        "odometer": item.get("odometer_start"),
                        "waybill_no": waybill_no,
                        "result": "допущен",
                        "defects": "",
                        "checklist": list(control.PRETRIP_ITEMS),
                        "inspector": _trim(inspector),
                        "notes": "Массовое оформление: допущен",
                    },
                )
                result["tech_created"] += 1
        except Exception as exc:  # noqa: BLE001
            result["errors"].append(
                "техконтроль %s: %s" % (waybill_no, exc)
            )
    if release:
        fresh = waybills.list_waybills(conn, year=year, month=month)
        for item in fresh:
            if item["release_problem"]:
                result["problems"] += 1
                continue
            if item["released_at"]:
                result["already_released"] += 1
                continue
            try:
                waybills.release_waybill(
                    conn,
                    item["vehicle_id"],
                    item["date"],
                    "массовое оформление",
                )
                result["released"] += 1
            except Exception as exc:  # noqa: BLE001
                result["errors"].append(
                    "выпуск %s: %s" % (item["waybill_no"], exc)
                )
    return result


__all__ = ["prepare_and_release"]
