"""Формирование акта ввода в эксплуатацию / списания (формат Оборонэнерго)."""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

from app.database import get_setting


THIN = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def _company_block(conn) -> str:
    return get_setting(
        conn,
        "company_full",
        'Организация',
    )


def export_input_writeoff_act(
    conn,
    path: Path,
    items: list[dict[str, Any]],
    *,
    act_number: str = "",
    act_date: date | None = None,
    warehouse: str = 'Склад авто- и спецтехники',
    subdivision: str = "",
    approved_by: str = "",
    mol_title: str = "Начальник ООП",
    mol_name: str = "",
    receiver_title: str = "Водитель",
    receiver_name: str = "",
    title_note: str = "ввод в эксплуатацию / списание",
) -> Path:
    """
    items: [{name, nomen, qty, unit, life, purpose, price, note}]
    """
    act_date = act_date or date.today()
    if not act_number:
        act_number = act_date.strftime("%Y%m%d")
    responsible = get_setting(conn, "responsible_person", "")
    if not mol_name:
        mol_name = responsible

    months_ru = [
        "",
        "января",
        "февраля",
        "марта",
        "апреля",
        "мая",
        "июня",
        "июля",
        "августа",
        "сентября",
        "октября",
        "ноября",
        "декабря",
    ]
    date_human = f'"{act_date.day:02d}" {months_ru[act_date.month]} {act_date.year} г.'

    wb = Workbook()
    ws = wb.active
    ws.title = "акт ввода"

    ws.merge_cells("B1:L1")
    ws["B1"] = _company_block(conn)
    ws["B1"].alignment = Alignment(wrap_text=True)
    ws.row_dimensions[1].height = 45

    ws["B2"] = "(наименование организации)"
    ws["K2"] = "УТВЕРЖДАЮ"

    ws["B4"] = "Структурное подразделение:"
    ws["E4"] = subdivision
    ws["K4"] = 'Директор филиала "Северо-Кавказский"'

    ws["B6"] = "Склад:"
    ws.merge_cells("C6:G6")
    ws["C6"] = warehouse
    ws["M6"] = approved_by

    ws["J10"] = "Номер документа"
    ws["K10"] = "Дата составления"
    ws["L10"] = date_human

    ws["B11"] = "АКТ"
    ws["B11"].font = Font(bold=True, size=14)
    ws["J11"] = act_number
    ws["B12"] = "передачи в производство (вводе в эксплуатацию)"
    ws["B13"] = f"малоценных предметов ({title_note})"

    ws.merge_cells("B16:L16")
    ws["B16"] = (
        "Настоящий акт составлен в том, что следующие малоценные предметы "
        "переданы в производство (введены в эксплуатацию) в состоянии, "
        "пригодном для использования:"
    )
    ws["B16"].alignment = Alignment(wrap_text=True)
    ws.row_dimensions[16].height = 35

    # шапка таблицы
    headers1 = [
        ("B18", "№ п/п"),
        ("C18", "Малоценные предметы"),
        ("E18", "Единица измерения"),
        ("G18", "Количество"),
        ("H18", "Срок полезного использования (км./мес.)"),
        ("I18", "Назначение использования"),
        ("J18", "Стоимость (руб.)"),
        ("L18", "Примечание"),
    ]
    for cell, val in headers1:
        ws[cell] = val
        ws[cell].font = Font(bold=True)
        ws[cell].alignment = Alignment(wrap_text=True, horizontal="center")

    ws["C19"] = "наименование"
    ws["D19"] = "номенклатурный номер"
    ws["J19"] = "за единицу"
    ws["K19"] = "всего"

    for col in range(2, 13):
        for row in (18, 19):
            ws.cell(row, col).border = THIN

    r = 20
    total_sum = 0.0
    for idx, item in enumerate(items, start=1):
        qty = float(item.get("qty") or 1)
        price = float(item.get("price") or 0)
        line_sum = qty * price
        total_sum += line_sum
        values = {
            2: idx,
            3: item.get("name") or "",
            4: item.get("nomen") or "",
            5: item.get("unit") or "шт",
            7: qty,
            8: item.get("life") or "",
            9: item.get("purpose")
            or "МПЗ на техническое обслуживание автотранспорта",
            10: price or "",
            11: line_sum or "",
            12: item.get("note") or "",
        }
        for col, val in values.items():
            cell = ws.cell(r, col, val)
            cell.border = THIN
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        r += 1

    ws.cell(r, 10, "Итого:")
    ws.cell(r, 10).font = Font(bold=True)
    ws.cell(r, 11, total_sum)
    r += 2
    ws.cell(r, 2, "Материально ответственное лицо:")
    ws.cell(r, 4, mol_title)
    ws.cell(r, 10, mol_name)
    r += 2
    ws.cell(r, 2, "Принял в пользование:")
    ws.cell(r, 4, receiver_title)
    ws.cell(r, 10, receiver_name)

    widths = {
        "A": 3,
        "B": 8,
        "C": 36,
        "D": 16,
        "E": 10,
        "F": 6,
        "G": 10,
        "H": 14,
        "I": 28,
        "J": 12,
        "K": 12,
        "L": 40,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    path = Path(path)
    if not str(path).lower().endswith(".xlsx"):
        path = path.with_suffix(".xlsx")
    wb.save(path)
    return path


def items_from_tires(conn, tire_ids: Iterable[int] | None = None) -> list[dict[str, Any]]:
    if tire_ids:
        rows = []
        for tid in tire_ids:
            row = conn.execute("SELECT * FROM tires WHERE id = ?", (tid,)).fetchone()
            if row:
                rows.append(row)
    else:
        rows = conn.execute(
            "SELECT * FROM tires WHERE status = 'склад' ORDER BY unique_code"
        ).fetchall()
    items = []
    for t in rows:
        name = f"Автошина {t['size'] or ''} {t['season'] or ''}".strip()
        if t["brand"] or t["model"]:
            name = f"Автошина {t['size'] or ''} {t['brand'] or ''} {t['model'] or ''} {t['season'] or ''}".strip()
        items.append(
            {
                "name": name,
                "nomen": t["unique_code"],
                "qty": 1,
                "unit": "шт",
                "life": t["warranty_km"] or 40000,
                "purpose": "МПЗ на техническое обслуживание автотранспорта",
                "price": t["price"] or 0,
                "note": t["notes"] or "",
            }
        )
    return items


def items_from_batteries(conn, ids: Iterable[int] | None = None) -> list[dict[str, Any]]:
    if ids:
        rows = []
        for i in ids:
            row = conn.execute("SELECT * FROM batteries WHERE id = ?", (i,)).fetchone()
            if row:
                rows.append(row)
    else:
        rows = conn.execute(
            "SELECT * FROM batteries WHERE status = 'склад' ORDER BY unique_code"
        ).fetchall()
    items = []
    for b in rows:
        name = f"АКБ {b['brand'] or ''} {b['model'] or ''}".strip()
        if b["capacity_ah"]:
            name += f" {b['capacity_ah']} А·ч"
        items.append(
            {
                "name": name,
                "nomen": b["unique_code"],
                "qty": 1,
                "unit": "шт",
                "life": 24,
                "purpose": "Инструменты, оснастка, инвентарь",
                "price": b["price"] or 0,
                "note": b["notes"] or "",
            }
        )
    return items


def items_from_equipment(
    conn, category: str = "", ids: Iterable[int] | None = None
) -> list[dict[str, Any]]:
    if ids:
        rows = []
        for i in ids:
            row = conn.execute("SELECT * FROM equipment WHERE id = ?", (i,)).fetchone()
            if row:
                rows.append(row)
    else:
        if category:
            rows = conn.execute(
                "SELECT * FROM equipment WHERE status='склад' AND category=? ORDER BY unique_code",
                (category,),
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM equipment WHERE status='склад' ORDER BY category, unique_code"
            ).fetchall()
    items = []
    for e in rows:
        items.append(
            {
                "name": e["name"] or e["category"],
                "nomen": e["unique_code"],
                "qty": 1,
                "unit": "шт",
                "life": 12,
                "purpose": "Инструменты, оснастка, инвентарь, лаб. Оборудование т.п.",
                "price": e["price"] or 0,
                "note": (
                    f"Акт {e['act_number']}" if e["act_number"] else ""
                )
                + (f"; {e['notes']}" if e["notes"] else ""),
            }
        )
    return items
