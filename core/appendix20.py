# -*- coding: utf-8 -*-
"""Приложение № 20 — паспорт (формуляр) машины.

Берётся оригинальный бланк ``templates/appendices/Приложение № 20.docx`` и
заполняется данными базы: марка/тип/год/VIN, подразделение, водители,
годовая наработка, ТО, ремонты, шины. Разделы, которых нет в базе
(приказы о перемещении, комиссии, подписи), остаются в бланке для
заполнения вручную.
"""

import datetime
import os
import re

from docx import Document

__all__ = ["AppendixError", "generate"]


class AppendixError(Exception):
    pass


def _template():
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    path = os.path.join(root, "templates", "appendices", "Приложение № 20.docx")
    if not os.path.isfile(path):
        raise AppendixError("Не найден бланк Приложения № 20.")
    return path


def _text(par, value):
    runs = par.runs
    if runs:
        runs[0].text = value
        for run in runs[1:]:
            run.text = ""
    else:
        par.add_run(value)


def _set_prefix(par, prefix, value):
    if par.text.strip().startswith(prefix):
        _text(par, "%s %s" % (prefix, value))


def _cell(cell, value):
    value = "" if value is None else str(value)
    par = cell.paragraphs[0]
    if par.runs:
        par.runs[0].text = value
        for run in par.runs[1:]:
            run.text = ""
    else:
        par.add_run(value)


def _num(value):
    try:
        return float(value or 0)
    except (TypeError, ValueError):
        return 0.0


def _date(value):
    text = str(value or "").strip()
    if not text:
        return ""
    return text[:10]


def _safe(value):
    text = re.sub(r"[^0-9A-Za-zА-Яа-яЁё]+", "_", str(value or "")).strip("_")
    return text or "машина"


def _vehicle_info(conn, vehicle):
    row = conn.execute(
        "SELECT * FROM vehicle_report_info WHERE vehicle_id = ?",
        (vehicle["id"],),
    ).fetchone()
    info = dict(row) if row is not None else {}
    section = info.get("pu") or vehicle["section"] or ""
    branch = info.get("branch") or ""
    info["branch"] = branch
    info["pu"] = section
    info["type_purpose"] = info.get("type_purpose") or ""
    info["brand_model"] = info.get("brand_model") or vehicle["brand_model"] or ""
    info["owner"] = info.get("owner") or ""
    return info


def _drivers(conn, vehicle_id):
    rows = conn.execute(
        """
        SELECT d.* FROM master_drivers d
        JOIN master_driver_vehicles l ON l.driver_id = d.id
        WHERE l.vehicle_id = ? AND COALESCE(l.active, 1) = 1
        ORDER BY d.name
        """,
        (vehicle_id,),
    ).fetchall()
    return [dict(r) for r in rows]


def _fill_usage(doc, conn, vehicle):
    """Раздел V: наработка по годам."""
    table = None
    for candidate in doc.tables:
        if candidate.rows and any(
            "Учет работы" in cell.text for cell in candidate.rows[0].cells
        ):
            table = candidate
            break
    if table is None:
        return
    today = datetime.date.today()
    years = list(range(max(2022, today.year - 4), today.year + 1))
    row_index = 3
    for year in years:
        if row_index >= len(table.rows):
            break
        rows = conn.execute(
            "SELECT date, mileage, hours FROM daily_entries "
            "WHERE vehicle_id = ? AND date LIKE ?",
            (vehicle["id"], "%04d-%%" % year),
        ).fetchall()
        monthly = {m: 0.0 for m in range(1, 13)}
        for row in rows:
            try:
                month = int(str(row["date"])[5:7])
            except (TypeError, ValueError):
                continue
            monthly[month] = monthly.get(month, 0.0) + _num(row["mileage"])
        cells = table.rows[row_index].cells
        if len(cells) >= 13:
            _cell(cells[0], year)
            for month in range(1, 13):
                value = monthly.get(month, 0.0)
                _cell(cells[month], ("%.0f" % value) if value else "")
            total = sum(monthly.values())
            _cell(cells[13], ("%.0f" % total) if total else "")
            if year == today.year:
                _cell(cells[14], ("%.0f" % _num(vehicle["odometer_current"])) if _num(vehicle["odometer_current"]) else "")
        row_index += 1


def _fill_to(doc, conn, vehicle):
    for candidate in doc.tables:
        if candidate.rows and "Вид технического обслуживания" in candidate.rows[0].cells[0].text:
            table = candidate
            rows = conn.execute(
                "SELECT * FROM maintenance_records WHERE vehicle_id = ? "
                "AND (COALESCE(repair_kind,'') = 'ТО' OR COALESCE(service_type,'') LIKE '%ТО%' "
                "OR COALESCE(service_type,'') LIKE '%обслуж%') "
                "ORDER BY record_date",
                (vehicle["id"],),
            ).fetchall()
            for index, rec in enumerate(rows[: max(0, len(table.rows) - 2)], start=2):
                cells = table.rows[index].cells
                _cell(cells[0], rec["service_type"] or rec["repair_kind"] or "ТО")
                _cell(cells[1], _date(rec["record_date"]))
                _cell(cells[2], ("%.0f" % _num(rec["odometer"])) if rec["odometer"] else "")
                _cell(cells[3], rec["work"] or rec["defect"] or "")
                _cell(cells[4], rec["status"] or "")
            return


def _fill_repairs(doc, conn, vehicle):
    for candidate in doc.tables:
        if candidate.rows and "Вид  ремонта" in candidate.rows[0].cells[0].text:
            table = candidate
            rows = conn.execute(
                "SELECT * FROM maintenance_records WHERE vehicle_id = ? "
                "AND NOT (COALESCE(repair_kind,'') = 'ТО' OR COALESCE(service_type,'') LIKE '%ТО%' "
                "OR COALESCE(service_type,'') LIKE '%обслуж%') "
                "ORDER BY record_date",
                (vehicle["id"],),
            ).fetchall()
            for index, rec in enumerate(rows[: max(0, len(table.rows) - 3)], start=3):
                cells = table.rows[index].cells
                _cell(cells[0], rec["repair_kind"] or rec["service_type"] or "Текущий")
                _cell(cells[1], _date(rec["record_date"]))
                _cell(cells[2], _date(rec["end_date"] or rec["record_date"]))
                _cell(cells[3], rec["work"] or rec["defect"] or "")
                _cell(cells[4], ("%.0f" % _num(rec["odometer"])) if rec["odometer"] else "")
                _cell(cells[5], rec["status"] or "")
            return


def _fill_tires(doc, conn, vehicle):
    for candidate in doc.tables:
        if candidate.rows and "Размер и модель" in candidate.rows[0].cells[0].text:
            table = candidate
            rows = conn.execute(
                """
                SELECT t.*, i.install_date, i.install_odometer,
                       i.remove_date, i.remove_odometer, i.remove_reason
                FROM tire_tires t
                JOIN tire_installations i ON i.tire_id = t.id
                WHERE i.vehicle_id = ?
                ORDER BY i.install_date
                """,
                (vehicle["id"],),
            ).fetchall()
            for index, tire in enumerate(rows[: max(0, len(table.rows) - 2)], start=2):
                cells = table.rows[index].cells
                _cell(cells[0], tire["size"] or tire["model"] or tire["brand"] or "")
                _cell(cells[1], _date(tire["install_date"]))
                if tire["remove_date"]:
                    run = ""
                    if tire["remove_odometer"] and tire["install_odometer"]:
                        run = " (%.0f км)" % (
                            _num(tire["remove_odometer"]) - _num(tire["install_odometer"])
                        )
                    _cell(cells[2], _date(tire["remove_date"]) + run)
                else:
                    _cell(cells[2], "на машине")
                _cell(cells[3], tire["remove_reason"] or tire["writeoff_reason"] or "")
            return


def _fill_batteries(doc, conn, vehicle):
    for candidate in doc.tables:
        if candidate.rows and "Тип батареи" in candidate.rows[0].cells[0].text:
            table = candidate
            rows = conn.execute(
                """
                SELECT b.*, i.install_date, i.remove_date, i.remove_odometer
                FROM tire_batteries b
                JOIN tire_battery_installations i ON i.battery_id = b.id
                WHERE i.vehicle_id = ?
                ORDER BY i.install_date
                """,
                (vehicle["id"],),
            ).fetchall()
            for index, bat in enumerate(rows[: max(0, len(table.rows) - 3)], start=3):
                cells = table.rows[index].cells
                _cell(cells[0], bat["brand"] or bat["model"] or bat["unique_code"] or "")
                _cell(cells[1], _date(bat["purchase_date"]))
                _cell(cells[2], "")
                _cell(cells[3], _date(bat["install_date"]))
                _cell(cells[4], _date(bat["remove_date"]))
                _cell(cells[5], "")
            return


def _build(conn, vehicle, output_dir):
    info = _vehicle_info(conn, vehicle)
    doc = Document(_template())
    brand = info.get("brand_model") or ""
    type_purpose = info.get("type_purpose") or ""
    odometer = _num(vehicle["odometer_current"])
    if not odometer:
        row = conn.execute(
            "SELECT MAX(odometer_end) AS value FROM daily_entries WHERE vehicle_id = ?",
            (vehicle["id"],),
        ).fetchone()
        odometer = _num(row["value"]) if row is not None else 0.0
    for par in doc.paragraphs:
        text = par.text.strip()
        if text.startswith("Марка, модель ТС"):
            _text(par, "Марка, модель ТС  %s" % brand)
        elif text.startswith("Наименование (тип ТС)"):
            _text(par, "Наименование (тип ТС)  %s" % type_purpose)
        elif text.startswith("Год изготовления ТС"):
            _text(par, "Год изготовления ТС  %s" % (vehicle["year"] or ""))
        elif text.startswith("Идентификационный номер (VIN)"):
            _text(par, "Идентификационный номер (VIN)  %s" % (vehicle["vin"] or ""))
        elif text.startswith("При приеме машина имеет наработку"):
            _text(
                par,
                "При приеме машина имеет наработку  %.0f км, двигатель имеет наработку __________ ч."
                % odometer,
            )
        elif text.startswith("Машина принадлежит"):
            _text(
                par,
                "Машина принадлежит  %s%s"
                % (
                    info.get("branch") or "",
                    (" / " + info["pu"]) if info.get("pu") else "",
                ),
            )
        elif text.startswith("Машина к "):
            _text(
                par,
                "Машина к \"%s\" имеет наработку  %.0f км, _________ м/ч."
                % (datetime.date.today().strftime("%d.%m.%Y"), odometer),
            )
        elif text.startswith("Показания спидометра"):
            _text(par, "Показания спидометра  %.0f" % odometer)

    # IV. Сведения о водителе.
    for table in doc.tables:
        if (
            table.rows
            and len(table.rows[0].cells) > 1
            and "Фамилия, инициалы" in table.rows[0].cells[1].text
        ):
            drivers = _drivers(conn, vehicle["id"])
            for index, driver in enumerate(drivers[: max(0, len(table.rows) - 2)], start=2):
                cells = table.rows[index].cells
                _cell(cells[0], "Водитель")
                _cell(cells[1], driver.get("name") or "")
                _cell(cells[2], driver.get("license_no") or "")
                _cell(cells[3], "")
                _cell(cells[4], "")
            break

    _fill_usage(doc, conn, vehicle)
    _fill_to(doc, conn, vehicle)
    _fill_repairs(doc, conn, vehicle)
    _fill_batteries(doc, conn, vehicle)
    _fill_tires(doc, conn, vehicle)

    os.makedirs(output_dir, exist_ok=True)
    name = "Паспорт_%s_%s.docx" % (
        _safe(vehicle["plate"]),
        _safe(vehicle["inventory_no"] or vehicle["id"]),
    )
    path = os.path.join(output_dir, name)
    doc.save(path)
    return path


def generate(conn, out_dir, source_path=None):
    """Сформировать паспорта по всем машинам. Вернуть список файлов."""
    rows = conn.execute(
        "SELECT * FROM master_vehicles ORDER BY id"
    ).fetchall()
    if not rows:
        return []
    files = []
    for row in rows:
        files.append(_build(conn, row, out_dir))
    return files
