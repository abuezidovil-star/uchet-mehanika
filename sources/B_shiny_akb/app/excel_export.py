"""Экспорт в Excel: карточки шин, списки, история."""

from __future__ import annotations

import sqlite3
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.database import get_setting
from app.services.mileage import build_card_rows, tire_stats
from app.services.ops import (
    battery_total_mileage,
    list_batteries,
    list_tires,
    list_vehicles,
    vehicle_mounted_tires,
)


THIN = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
HEADER_FILL = PatternFill("solid", fgColor="D9E2F3")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
CRIT_FILL = PatternFill("solid", fgColor="F4CCCC")


def _autosize(ws, max_width: int = 40) -> None:
    for col in ws.columns:
        letter = get_column_letter(col[0].column)
        width = 10
        for cell in col:
            if cell.value is not None:
                width = max(width, min(max_width, len(str(cell.value)) + 2))
        ws.column_dimensions[letter].width = width


def export_tire_card(conn: sqlite3.Connection, tire_id: int, path: Path) -> Path:
    tire = conn.execute("SELECT * FROM tires WHERE id = ?", (tire_id,)).fetchone()
    if not tire:
        raise ValueError("Шина не найдена")
    company = get_setting(conn, "company_name")
    responsible = get_setting(conn, "responsible_person")
    rows = build_card_rows(conn, tire_id)
    stats = tire_stats(conn, tire_id)

    wb = Workbook()
    ws = wb.active
    ws.title = "Карточка шины"

    ws["A1"] = "КАРТОЧКА УЧЁТА РАБОТЫ АВТОМОБИЛЬНОЙ ШИНЫ"
    ws["A1"].font = Font(bold=True, size=14)
    ws.merge_cells("A1:K1")

    header = [
        ("Обозначение (размер) шины", tire["size"] or ""),
        ("Модель шины", f"{tire['brand'] or ''} {tire['model'] or ''}".strip()),
        ("ГОСТ на шины", tire["gost"] or ""),
        ("Порядковый номер", tire["unique_code"]),
        ("Дата изготовления", tire["manufacture_date"] or ""),
        (
            "Эксплуатационная (гарантийная) норма пробега, км",
            tire["warranty_km"] or "",
        ),
        ("Завод-изготовитель", tire["brand"] or ""),
        ("Наименование автотранспортного предприятия", company),
    ]
    r = 3
    for label, value in header:
        ws.cell(r, 1, label).font = Font(bold=True)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws.cell(r, 2, value)
        r += 1

    r += 1
    columns = [
        "Марка и модель / гос. номер",
        "Спидометр при установке, тыс.км",
        "Дата установки",
        "Дата снятия",
        "Месяц",
        "Пробег за месяц, км",
        "Пробег с начала эксплуатации, км",
        "Техн. состояние при установке",
        "Причины снятия",
        "Остаточная высота протектора, мм",
        "Подпись водителя",
    ]
    for c, title in enumerate(columns, 1):
        cell = ws.cell(r, c, title)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    r += 1

    for row in rows:
        values = [
            row["vehicle"],
            row["install_odometer_thousands"],
            row["install_date"],
            row["remove_date"],
            row["month"],
            row["month_km"],
            row["total_km"],
            row["condition"],
            row["remove_reason"],
            row["tread_depth"] if row["tread_depth"] is not None else "",
            row["driver_sign"],
        ]
        for c, val in enumerate(values, 1):
            cell = ws.cell(r, c, val)
            cell.border = THIN
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        r += 1

    r += 1
    ws.cell(r, 1, f"Итого пробег с начала эксплуатации: {stats['total_km']} км")
    ws.cell(r, 1).font = Font(bold=True)
    r += 1
    ws.cell(r, 1, f"Износ: {stats['wear_percent']}% от нормы {stats['warranty_km']} км")
    r += 2
    ws.cell(r, 1, f"Ответственный за учёт шин: {responsible}")
    ws.cell(r, 1).font = Font(bold=True)

    ws.row_dimensions[1].height = 24
    for col in range(1, 12):
        ws.column_dimensions[get_column_letter(col)].width = 18
    ws.column_dimensions["A"].width = 32

    path = Path(path)
    wb.save(path)
    return path


def export_tires_list(conn: sqlite3.Connection, path: Path) -> Path:
    from app.services.mileage import tire_stats as calc

    wb = Workbook()
    ws = wb.active
    ws.title = "Шины"
    headers = [
        "Код",
        "Размер",
        "Производитель",
        "Модель",
        "Сезон",
        "Статус",
        "Автомобиль",
        "Пробег, км",
        "Норма, км",
        "Износ, %",
        "Протектор, мм",
        "Дата покупки",
        "Цена",
        "Примечание",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN

    for i, tire in enumerate(list_tires(conn), start=2):
        stats = calc(conn, tire["id"])
        vehicle = ""
        if tire["vehicle_gos"]:
            vehicle = f"{tire['vehicle_name']} {tire['vehicle_gos']}"
        values = [
            tire["unique_code"],
            tire["size"],
            tire["brand"],
            tire["model"],
            tire["season"],
            tire["status"],
            vehicle,
            stats["total_km"],
            tire["warranty_km"],
            stats["wear_percent"],
            tire["tread_depth_mm"],
            tire["purchase_date"],
            tire["price"],
            tire["notes"],
        ]
        fill = None
        if stats["wear_level"] == "critical":
            fill = CRIT_FILL
        elif stats["wear_level"] == "warning":
            fill = WARN_FILL
        for c, val in enumerate(values, 1):
            cell = ws.cell(i, c, val)
            cell.border = THIN
            if fill:
                cell.fill = fill

    _autosize(ws)
    path = Path(path)
    wb.save(path)
    return path


def export_vehicles_list(conn: sqlite3.Connection, path: Path) -> Path:
    """Выгрузка всех автомобилей в Excel."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Автомобили"
    headers = [
        "Гос. номер",
        "Марка / модель",
        "Инв. №",
        "Одометр, км",
        "Мест под шины",
        "Шин на машине",
        "Коды шин",
        "Примечание",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN

    for i, v in enumerate(list_vehicles(conn), start=2):
        tires = vehicle_mounted_tires(conn, v["id"])
        codes = ", ".join(t["unique_code"] for t in tires)
        values = [
            v["gos_number"],
            v["brand_model"],
            v["inventory_number"] or "",
            v["odometer_current"],
            v["tire_slots"] if "tire_slots" in v.keys() else 4,
            len(tires),
            codes,
            v["notes"] or "",
        ]
        for c, val in enumerate(values, 1):
            cell = ws.cell(i, c, val)
            cell.border = THIN

    _autosize(ws)
    path = Path(path)
    wb.save(path)
    return path


def export_batteries_list(conn: sqlite3.Connection, path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "АКБ"
    headers = [
        "Код",
        "Производитель",
        "Модель",
        "Ёмкость, А·ч",
        "Статус",
        "Автомобиль",
        "Пробег, км",
        "Дата покупки",
        "Цена",
        "Примечание",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN

    for i, bat in enumerate(list_batteries(conn), start=2):
        vehicle = ""
        if bat["vehicle_gos"]:
            vehicle = f"{bat['vehicle_name']} {bat['vehicle_gos']}"
        values = [
            bat["unique_code"],
            bat["brand"],
            bat["model"],
            bat["capacity_ah"],
            bat["status"],
            vehicle,
            battery_total_mileage(conn, bat["id"]),
            bat["purchase_date"],
            bat["price"],
            bat["notes"],
        ]
        for c, val in enumerate(values, 1):
            cell = ws.cell(i, c, val)
            cell.border = THIN

    _autosize(ws)
    path = Path(path)
    wb.save(path)
    return path


def export_changeover_history(
    conn: sqlite3.Connection,
    path: Path,
    date_from: str = "",
    date_to: str = "",
) -> Path:
    from app.services.ops import tire_install_history

    wb = Workbook()
    ws = wb.active
    ws.title = "Переобувки"
    headers = [
        "Код шины",
        "Размер",
        "Сезон",
        "Автомобиль",
        "Гос. номер",
        "Дата установки",
        "Одометр уст.",
        "Дата снятия",
        "Одометр сн.",
        "Пробег за период, км",
        "Причина снятия",
        "Примечание",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.border = THIN

    history = tire_install_history(conn, date_from=date_from, date_to=date_to)
    for i, row in enumerate(history, start=2):
        end_odo = row["remove_odometer"]
        period = ""
        if end_odo is not None:
            period = max(0, int(end_odo) - int(row["install_odometer"]))
        values = [
            row["unique_code"],
            row["size"],
            row["season"],
            row["brand_model"],
            row["gos_number"],
            row["install_date"],
            row["install_odometer"],
            row["remove_date"] or "",
            end_odo if end_odo is not None else "",
            period,
            row["remove_reason"] or "",
            row["notes"] or "",
        ]
        for c, val in enumerate(values, 1):
            cell = ws.cell(i, c, val)
            cell.border = THIN

    _autosize(ws)
    path = Path(path)
    wb.save(path)
    return path
