# -*- coding: utf-8 -*-
"""Загрузка готового ежедневника ГСМ (книги Excel) в базу программы.

Поддерживается формат книг из ``E:\\НОВЫЙ ГСМ ЕЖЕДНЕВНЫЙ``:
один лист на машину/агрегат, строки дней с 12-й строки.
Нумерация, заголовки и формулы берутся из самого файла.
"""

from __future__ import annotations

import datetime
import re

import openpyxl

from core import db as core_db
from core import daily_store as store

_DATE_ROW_START = 12
_MONTHS = set()


def _formula_refs(formula):
    # type: (object) -> set
    if not isinstance(formula, str) or not formula.startswith("="):
        return set()
    return set(re.findall(r"\$?([A-Za-z]{1,2})\$?\d+", formula.upper()))


def _formula_mode(formula_l):
    refs = _formula_refs(formula_l)
    if "E" in refs and "J" in refs:
        if "K" in refs and "D" in refs:
            return store.CALC_KM_HOURS
        return store.CALC_HOURS
    return store.CALC_KM


def _cell(value):
    if value is None:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        return value.strip()
    return value


def _as_float(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def _sheet_info(title, sheet_name):
    title = str(title or "").strip()
    match = re.search(r"гос\.?\s*номер\s+(.+)$", title, re.IGNORECASE)
    plate = match.group(1).strip() if match else sheet_name
    model = title
    model = re.sub(
        r"^Анализ\s+учета\s+расхода\s+топлива\s+(?:на\s+)?",
        "",
        model,
        flags=re.IGNORECASE,
    ).strip()
    model = re.sub(r"^автотранспорт\s+", "", model, flags=re.IGNORECASE).strip()
    model = re.sub(
        r"^электростанц\w*\s+и\s+агрегатов\s+малой\s+механизации\s*",
        "",
        model,
        flags=re.IGNORECASE,
    ).strip()
    model = re.sub(r"\s+", " ", model)
    if match:
        model = model[: model.lower().rfind("гос.")].strip()
    return plate, model or plate, (0 if match else 1)


def _sheet_rows(ws_values, ws_formulas, sheet_name):
    data = []
    for row in range(_DATE_ROW_START, ws_values.max_row + 1):
        day = ws_values.cell(row, 1).value
        if isinstance(day, datetime.datetime):
            day = day.date()
        if not isinstance(day, datetime.date):
            continue
        data.append((row, day))
    if not data:
        return None
    first_row = data[0][0]
    formula_l = ws_formulas.cell(first_row, 12).value
    formula_n = ws_formulas.cell(first_row, 14).value
    calc_mode = _formula_mode(formula_l)
    balance_uses_actual = 1 if "M" in _formula_refs(formula_n) else 0
    title = ws_values.cell(5, 1).value
    plate, model, is_equipment = _sheet_info(title, sheet_name)
    rows = []
    for row, day in data:
        actual_formula = ws_formulas.cell(row, 13).value
        end_formula = ws_formulas.cell(row, 14).value
        actual_value = _as_float(ws_values.cell(row, 13).value)
        end_value = _as_float(ws_values.cell(row, 14).value)
        actual_manual = (
            0
            if (isinstance(actual_formula, str) and actual_formula.startswith("="))
            else (1 if actual_value is not None else 0)
        )
        end_manual = (
            0
            if (isinstance(end_formula, str) and end_formula.startswith("="))
            else (1 if end_value is not None else 0)
        )
        rows.append(
            {
                "date": day,
                "fuel_type": str(_cell(ws_values.cell(row, 2).value) or ""),
                "waybill_no": str(_cell(ws_values.cell(row, 3).value) or ""),
                "norm_per_100": _as_float(ws_values.cell(row, 4).value),
                "norm_per_hour": _as_float(ws_values.cell(row, 5).value),
                "odometer_start": _as_float(ws_values.cell(row, 6).value),
                "fuel_start": _as_float(ws_values.cell(row, 7).value),
                "received": _as_float(ws_values.cell(row, 8).value),
                "hours": _as_float(ws_values.cell(row, 10).value),
                "mileage": _as_float(ws_values.cell(row, 11).value),
                "actual_consumption": actual_value if actual_manual else None,
                "fuel_end": end_value if end_manual else None,
                "activity": str(_cell(ws_values.cell(row, 15).value) or ""),
                "actual_manual": actual_manual,
                "fuel_end_manual": end_manual,
            }
        )
    return {
        "sheet_name": sheet_name,
        "plate": plate,
        "model": model,
        "is_equipment": is_equipment,
        "calc_mode": calc_mode,
        "balance_uses_actual": balance_uses_actual,
        "rows": rows,
    }


def read_workbook(path):
    """Прочитать книгу и вернуть список листов с машинами и днями."""
    wb_values = openpyxl.load_workbook(path, read_only=True, data_only=True)
    wb_formulas = openpyxl.load_workbook(path, read_only=True, data_only=False)
    result = []
    try:
        for order, name in enumerate(wb_values.sheetnames):
            if name.strip().lower() == "свод":
                continue
            ws_values = wb_values[name]
            ws_formulas = wb_formulas[name]
            info = _sheet_rows(ws_values, ws_formulas, name)
            if info is not None:
                info["sort_order"] = order
                result.append(info)
    finally:
        wb_values.close()
        wb_formulas.close()
    return result


def preview_workbook(path):
    sheets = read_workbook(path)
    months = sorted({(r["date"].year, r["date"].month) for s in sheets for r in s["rows"]})
    return {
        "sheets": len(sheets),
        "rows": sum(len(s["rows"]) for s in sheets),
        "months": months,
        "vehicles": [(s["plate"], s["model"]) for s in sheets],
    }


def import_workbook(conn, path, replace=False):
    """Импортировать книгу. Если месяц уже заполнен — ошибка без replace."""
    sheets = read_workbook(path)
    if not sheets:
        raise ValueError("В файле не найдено ни одного листа с датами дней.")
    months = sorted({(r["date"].year, r["date"].month) for s in sheets for r in s["rows"]})
    with core_db.transaction(conn):
        if not replace:
            busy = []
            for year, month in months:
                row = conn.execute(
                    "SELECT id FROM daily_months WHERE year = ? AND month = ?",
                    (year, month),
                ).fetchone()
                if row is not None:
                    count = conn.execute(
                        "SELECT COUNT(*) AS n FROM daily_entries WHERE month_id = ?",
                        (int(row["id"]),),
                    ).fetchone()["n"]
                    if count:
                        busy.append(store.month_label(year, month))
            if busy:
                raise ValueError(
                    "Эти месяцы уже заполнены: %s. Нужна замена." % ", ".join(busy)
                )
        # Месяцы, в которые будем писать.
        month_ids = {}
        for year, month in months:
            row = conn.execute(
                "SELECT id FROM daily_months WHERE year = ? AND month = ?",
                (year, month),
            ).fetchone()
            if row is None:
                cur = conn.execute(
                    "INSERT INTO daily_months (year, month, status) VALUES (?, ?, 'open')",
                    (year, month),
                )
                month_id = int(cur.lastrowid)
            else:
                month_id = int(row["id"])
                conn.execute(
                    "UPDATE daily_months SET status = 'open', closed_at = NULL WHERE id = ?",
                    (month_id,),
                )
            month_ids[(year, month)] = month_id
        if replace:
            for month_id in month_ids.values():
                conn.execute("DELETE FROM daily_entries WHERE month_id = ?", (month_id,))
        inserted_vehicles = 0
        inserted_rows = 0
        affected = {}
        for sheet in sheets:
            vehicle_id = store.register_daily_vehicle(
                conn,
                sheet["plate"],
                sheet["model"],
                next((r["norm_per_100"] for r in sheet["rows"] if r["norm_per_100"] is not None), None),
                next((r["fuel_type"] for r in sheet["rows"] if r["fuel_type"]), ""),
                sheet["sheet_name"],
                sheet["sort_order"],
                sheet["is_equipment"],
                sheet["calc_mode"],
                sheet["balance_uses_actual"],
            )
            inserted_vehicles += 1
            for year, month in months:
                month_rows = [r for r in sheet["rows"] if r["date"].year == year and r["date"].month == month]
                if not month_rows:
                    continue
                month_id = month_ids[(year, month)]
                for item in month_rows:
                    conn.execute(
                        """
                        INSERT INTO daily_entries
                            (month_id, vehicle_id, date, fuel_type, waybill_no,
                             norm_per_100, norm_per_hour, odometer_start, fuel_start,
                             received, odometer_end, hours, mileage, norm_consumption,
                             actual_consumption, fuel_end, actual_manual,
                             fuel_end_manual, activity, has_data)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, ?, ?, NULL, ?, ?, ?, ?, ?, 0)
                        ON CONFLICT(vehicle_id, date) DO UPDATE SET
                            month_id = excluded.month_id,
                            fuel_type = excluded.fuel_type,
                            waybill_no = excluded.waybill_no,
                            norm_per_100 = excluded.norm_per_100,
                            norm_per_hour = excluded.norm_per_hour,
                            odometer_start = excluded.odometer_start,
                            fuel_start = excluded.fuel_start,
                            received = excluded.received,
                            hours = excluded.hours,
                            mileage = excluded.mileage,
                            actual_consumption = excluded.actual_consumption,
                            fuel_end = excluded.fuel_end,
                            actual_manual = excluded.actual_manual,
                            fuel_end_manual = excluded.fuel_end_manual,
                            activity = excluded.activity,
                            has_data = 0,
                            updated_at = datetime('now')
                        """,
                        (
                            month_id,
                            vehicle_id,
                            item["date"].isoformat(),
                            item["fuel_type"],
                            item["waybill_no"],
                            item["norm_per_100"],
                            item["norm_per_hour"],
                            item["odometer_start"],
                            item["fuel_start"],
                            item["received"],
                            item["hours"],
                            item["mileage"],
                            item["actual_consumption"],
                            item["fuel_end"],
                            item["actual_manual"],
                            item["fuel_end_manual"],
                            item["activity"],
                        ),
                    )
                    inserted_rows += 1
                affected[(year, month, vehicle_id)] = month_id
        for (year, month, vehicle_id), month_id in affected.items():
            store_recalc(conn, month_id, vehicle_id)
        return {
            "months": months,
            "vehicles": inserted_vehicles,
            "rows": inserted_rows,
            "replaced": bool(replace),
        }


def store_recalc(conn, month_id, vehicle_id):
    # Внутренний пересчёт без лишней публичной обёртки.
    store._recalc_vehicle_month_nocommit(conn, int(month_id), int(vehicle_id))


__all__ = ["read_workbook", "preview_workbook", "import_workbook"]
