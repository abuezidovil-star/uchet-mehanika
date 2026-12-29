# -*- coding: utf-8 -*-
"""Заполнение выданных бланков путевого листа (Приложения № 10 и № 11)."""

import datetime
import os
import re
from copy import copy

from openpyxl import load_workbook

from core import orgs as core_orgs
from core import paths as core_paths
from core import waybills


def _order(id_number):
    """Номер через приказ 390: в бланке достаточно номера и даты."""
    return str(id_number or "").strip()


def _safe_name(value):
    value = re.sub(r'[\\/:*?"<>|]+', "_", str(value or ""))
    return value.strip() or "путевой_лист"


def _set(sheet, coordinate, value, bold=False, size=None, wrap=False):
    if value is None:
        return None
    cell = sheet[coordinate]
    cell.value = value
    if bold or size or wrap:
        font = copy(cell.font)
        if bold:
            font.bold = True
        if size:
            font.size = size
        cell.font = font
        if wrap:
            alignment = copy(cell.alignment)
            alignment.wrap_text = True
            cell.alignment = alignment
    return cell


def _date_parts(value):
    try:
        day = datetime.date.fromisoformat(str(value)[:10])
    except ValueError:
        return "", "", ""
    return str(day.day), str(day.month), str(day.year)


def _fmt_date(value):
    try:
        return datetime.date.fromisoformat(str(value)[:10]).strftime(
            "%d.%m.%Y"
        )
    except ValueError:
        return str(value or "")


def _fmt_number(value):
    if value in (None, ""):
        return ""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    if abs(number - round(number)) < 0.001:
        return str(int(round(number)))
    return ("%.2f" % number).replace(".", ",")


def _split_time(value):
    text = str(value or "").strip()
    match = re.match(r"^(\d{1,2}):(\d{2})$", text)
    if not match:
        return "", ""
    hour, minute = int(match.group(1)), int(match.group(2))
    if hour > 23 or minute > 59:
        return "", ""
    return "%02d" % hour, "%02d" % minute


def _value(record, key):
    if record is None:
        return ""
    try:
        return record[key] or ""
    except (KeyError, IndexError, TypeError):
        return ""


def _driver_name(waybill):
    return str(waybill.get("driver_name") or "")


def _org_line(conn):
    org = core_orgs.get_org(conn)
    name = (
        org.get("name")
        or org.get("short_name")
        or core_orgs.organization_name(conn)
    )
    details = []
    if org.get("branch"):
        details.append(org["branch"])
    if org.get("address"):
        details.append(org["address"])
    if org.get("phone"):
        details.append("тел. " + org["phone"])
    if org.get("ogrn"):
        details.append("ОГРН " + org["ogrn"])
    if details:
        return name + ", " + ", ".join(details)
    return name


def _marks(waybill):
    pretrip = waybill.get("pretrip")
    medical = waybill.get("medical")
    tech = "нет данных"
    if pretrip is not None:
        tech = str(pretrip["result"] or "")
        if pretrip["check_time"]:
            tech += " " + str(pretrip["check_time"])
    med = "нет данных"
    if medical is not None:
        med = str(medical["result"] or "")
        if medical["check_time"]:
            med += " " + str(medical["check_time"])
    return med, tech


def _glonass_text(waybill):
    return "ГЛОНАСС: установлен" if waybill.get("has_glonass") else "ГЛОНАСС: нет"


def _fill_light(sheet, conn, waybill):
    """Приложение № 10 — лицевая сторона легкового автомобиля."""
    form = waybill.get("form") or {}
    med, tech = _marks(waybill)
    med_ok = waybill.get("med_result") == "допущен"
    tech_ok = waybill.get("tech_result") == "допущен"
    day, month, year = _date_parts(waybill["date"])
    _set(sheet, "A13", "Организация: " + _org_line(conn), wrap=True)
    _set(sheet, "BO9", _order(waybill["waybill_no"]))
    _set(sheet, "R11", day)
    _set(sheet, "AA11", month)
    _set(sheet, "AS11", year)
    _set(sheet, "V17", waybill.get("brand_model") or "")
    _set(sheet, "AJ18", waybill.get("plate") or "")
    _set(sheet, "BU18", waybill.get("inventory_no") or "")
    _set(sheet, "I20", _driver_name(waybill))
    _set(sheet, "BU20", waybill.get("driver_personnel_number") or "")
    _set(sheet, "U22", waybill.get("driver_license") or "")
    _set(sheet, "BV26", _fmt_number(waybill.get("odometer_start")))
    _set(sheet, "Q27", form.get("task") or form.get("route") or "")
    _set(sheet, "Q33", form.get("route") or form.get("task") or "")
    _set(sheet, "AL37", form.get("departure_time") or "")
    _set(sheet, "AL42", form.get("return_time") or "")
    _set(sheet, "BP28", "да" if med_ok and tech_ok else "нет")
    _set(sheet, "BK36", waybill.get("fuel_type") or "")
    _set(sheet, "BY41", _fmt_number(waybill.get("received")))
    _set(sheet, "BY44", _fmt_number(waybill.get("fuel_start")))
    _set(sheet, "BY45", _fmt_number(waybill.get("fuel_end")))
    _set(sheet, "BY46", _fmt_number(waybill.get("norm_consumption")))
    _set(sheet, "BY47", _fmt_number(waybill.get("actual_consumption")))
    norm = waybill.get("norm_consumption")
    actual = waybill.get("actual_consumption")
    if norm is not None and actual is not None:
        delta = float(norm) - float(actual)
        _set(sheet, "BY48", _fmt_number(max(delta, 0)))
        _set(sheet, "BY49", _fmt_number(max(-delta, 0)))
    _set(sheet, "BV51", _fmt_number(waybill.get("odometer_end")))
    _set(sheet, "AB51", _driver_name(waybill))
    note = "Медосмотр: %s; техконтроль: %s; %s" % (
        med,
        tech,
        _glonass_text(waybill),
    )
    _set(sheet, "A35", note, size=9, wrap=True)


def _fill_cargo(sheet, conn, waybill):
    """Приложение № 11 — грузовой автомобиль (стр1)."""
    form = waybill.get("form") or {}
    med, tech = _marks(waybill)
    med_ok = waybill.get("med_result") == "допущен"
    tech_ok = waybill.get("tech_result") == "допущен"
    day, month, year = _date_parts(waybill["date"])
    _set(sheet, "P10", _org_line(conn), wrap=True)
    _set(sheet, "CW7", _order(waybill["waybill_no"]))
    _set(sheet, "BG9", day)
    _set(sheet, "BP9", month)
    _set(sheet, "CL9", year)
    _set(sheet, "Q18", waybill.get("brand_model") or "")
    _set(sheet, "AB19", waybill.get("plate") or "")
    _set(sheet, "CI19", waybill.get("inventory_no") or "")
    _set(sheet, "I20", _driver_name(waybill))
    _set(sheet, "CI20", waybill.get("driver_personnel_number") or "")
    _set(sheet, "P22", waybill.get("driver_license") or "")
    _set(sheet, "EV19", _fmt_number(waybill.get("odometer_start")))
    _set(sheet, "EV20", _fmt_number(waybill.get("odometer_end")))
    _set(sheet, "A40", form.get("task") or form.get("route") or "")
    _set(sheet, "AT40", form.get("route") or "")
    _set(sheet, "DP40", form.get("task") or "")
    _set(sheet, "FL40", _fmt_number(waybill.get("mileage")))
    _set(sheet, "FB40", 1)
    departure_hour, departure_minute = _split_time(
        form.get("departure_time")
    )
    return_hour, return_minute = _split_time(form.get("return_time"))
    _set(sheet, "DM19", day)
    _set(sheet, "DT19", month)
    _set(sheet, "EA19", departure_hour)
    _set(sheet, "EH19", departure_minute)
    _set(sheet, "DM20", day)
    _set(sheet, "DT20", month)
    _set(sheet, "EA20", return_hour)
    _set(sheet, "EH20", return_minute)
    _set(sheet, "FH19", " ".join(
        part for part in (_fmt_date(waybill["date"]), form.get("departure_time")) if part
    ))
    _set(sheet, "FH20", " ".join(
        part for part in (_fmt_date(waybill["date"]), form.get("return_time")) if part
    ))
    _set(sheet, "A54", "допущен" if med_ok else "не допущен")
    _set(sheet, "J54", "медработник")
    _set(sheet, "AI54", _value(waybill.get("medical"), "medical_worker"))
    _set(sheet, "BE47", "Автомобиль технически исправен"
         if tech_ok else "Автомобиль технически неисправен")
    _set(sheet, "BE48", "Выезд разрешен." if tech_ok
         else "Выезд запрещен.")
    _set(sheet, "A36", "Медосмотр: %s; техконтроль: %s; %s" % (
        med, tech, _glonass_text(waybill)
    ), size=9, wrap=True)
    _set(sheet, "EC47", "Медосмотр: %s; техконтроль: %s; %s" % (
        med, tech, _glonass_text(waybill)
    ), size=9, wrap=True)


def export_waybill(conn, vehicle_id, date, folder):
    """Заполнить выданный бланк путевого листа и сохранить в ``folder``."""
    waybill = waybills.get_waybill(conn, vehicle_id, date)
    if waybill is None:
        raise ValueError("Путевой лист не найден в ежедневнике.")
    template_kind = (waybill.get("form") or {}).get("form_template") or "light"
    template_name = (
        "waybill_cargo.xlsx"
        if template_kind == "cargo"
        else "waybill_light.xlsx"
    )
    template = os.path.join(
        core_paths.project_root(), "templates", template_name
    )
    if not os.path.isfile(template):
        template = os.path.join(
            os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
            "templates",
            template_name,
        )
    if not os.path.isfile(template):
        raise ValueError("Не найден бланк путевого листа: %s" % template)
    workbook = load_workbook(template)
    if template_kind == "cargo":
        if "стр1" in workbook.sheetnames:
            _fill_cargo(workbook["стр1"], conn, waybill)
    else:
        sheet_name = (
            "Лицевая сторона"
            if "Лицевая сторона" in workbook.sheetnames
            else workbook.sheetnames[0]
        )
        _fill_light(workbook[sheet_name], conn, waybill)
    os.makedirs(folder, exist_ok=True)
    name = "Путевой лист %s от %s.xlsx" % (
        _safe_name(waybill["waybill_no"]),
        _safe_name(_fmt_date(waybill["date"])),
    )
    path = os.path.join(folder, name)
    workbook.save(path)
    return path


__all__ = ["export_waybill"]
