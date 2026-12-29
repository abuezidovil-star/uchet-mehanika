"""Сводная ведомость, форма 6, паспорт техники и карточка АКБ.

Шаблоны в templates/ только читаются: в results/ попадает копия.
"""

from __future__ import annotations

import shutil
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from docx import Document
from docx.shared import Pt

from fleet.db import (
    list_journal,
    list_tehnika,
    log_action,
    organization_name,
    period_label,
    project_root,
    resource_root,
)


SUMMARY_HEADERS = (
    "№",
    "Госномер",
    "Модель",
    "ФИО",
    "Пробег, км",
    "Норма, л/100 км",
    "Расход по норме, л",
    "Фактический расход, л",
    "Отклонение, л",
    "Получено, л",
    "Тип топлива",
)

FORM6_HEADERS = (
    "№",
    "Госномер",
    "Модель",
    "Тип топлива",
    "Остаток на начало, л",
    "Получено, л",
    "Расход, л",
    "Остаток на конец, л",
)


def _round(value: float) -> float:
    return round(value + 0.0, 2)


def _aggregate(conn, year: int, month: int) -> list[dict]:
    rows = list_journal(conn, year, month)
    vehicles = {item["gosnomer"]: item for item in list_tehnika(conn)}
    grouped: dict[str, dict] = {}
    order: list[str] = []
    for row in rows:
        plate = row.get("gosnomer") or ""
        if plate not in grouped:
            info = vehicles.get(plate, {})
            grouped[plate] = {
                "gosnomer": plate,
                "model": info.get("model") or "",
                "tip_topliva": info.get("tip_topliva") or "",
                "norma": info.get("norma_rashoda") or 0,
                "fios": [],
                "probeg": 0.0,
                "positive_km": 0.0,
                "fakt": 0.0,
                "polucheno": 0.0,
                "first_start": None,
                "last_end": None,
                "first_date": row.get("data") or "",
                "last_date": row.get("data") or "",
            }
            order.append(plate)
        bucket = grouped[plate]
        fio = row.get("fio") or ""
        if fio and fio not in bucket["fios"]:
            bucket["fios"].append(fio)
        start = float(row["odometr_nachalo"] or 0)
        end = float(row["odometr_konec"] or 0)
        delta = end - start
        bucket["probeg"] += delta
        if delta > 0:
            bucket["positive_km"] += delta
        f0 = float(row["toplivo_nachalo"] or 0)
        fin = float(row["toplivo_polucheno"] or 0)
        f1 = float(row["toplivo_konec"] or 0)
        bucket["fakt"] += f0 + fin - f1
        bucket["polucheno"] += fin
        iso = row.get("data") or ""
        if bucket["first_start"] is None or iso < bucket["first_date"]:
            bucket["first_start"] = f0
            bucket["first_date"] = iso
        if bucket["last_end"] is None or iso >= bucket["last_date"]:
            bucket["last_end"] = f1
            bucket["last_date"] = iso
    result = []
    for plate in order:
        bucket = grouped[plate]
        norma_l = bucket["positive_km"] * float(bucket["norma"] or 0) / 100.0
        result.append(
            {
                "Госномер": bucket["gosnomer"],
                "Модель": bucket["model"],
                "ФИО": ", ".join(bucket["fios"]),
                "Пробег, км": _round(bucket["probeg"]),
                "Норма, л/100 км": _round(float(bucket["norma"] or 0)),
                "Расход по норме, л": _round(norma_l),
                "Фактический расход, л": _round(bucket["fakt"]),
                "Отклонение, л": _round(bucket["fakt"] - norma_l),
                "Получено, л": _round(bucket["polucheno"]),
                "Тип топлива": bucket["tip_topliva"],
                "Остаток на начало, л": _round(bucket["first_start"] or 0),
                "Расход, л": _round(bucket["fakt"]),
                "Остаток на конец, л": _round(bucket["last_end"] or 0),
            }
        )
    return result


def summary_records(conn, year: int, month: int) -> list[dict]:
    records = []
    for item in _aggregate(conn, year, month):
        records.append({header: item.get(header, "") for header in SUMMARY_HEADERS if header != "№"})
    return records


def form6_records(conn, year: int, month: int) -> list[dict]:
    records = []
    for item in _aggregate(conn, year, month):
        records.append({header: item.get(header, "") for header in FORM6_HEADERS if header != "№"})
    return records


def _thin_border():
    side = Side(style="thin", color="D7CDB8")
    return Border(left=side, right=side, top=side, bottom=side)


def _write_template(path: Path, title: str, headers: tuple[str, ...]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = title[:31]
    sheet["A1"] = "{{ORG}}"
    sheet["A1"].font = Font(name="Calibri", size=14, bold=True, color="1B5E45")
    sheet["A2"] = title
    sheet["A2"].font = Font(name="Calibri", size=16, bold=True, color="143D2E")
    sheet["A3"] = "{{PERIOD}}"
    sheet["A3"].font = Font(name="Calibri", size=12, italic=True, color="5C564C")
    header_fill = PatternFill("solid", fgColor="1B5E45")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(5, col, header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = _thin_border()
        sheet.column_dimensions[cell.column_letter].width = max(14, len(header) + 2)
    marker = sheet.cell(6, 1, "{{n}}")
    marker.font = Font(name="Calibri", size=11)
    marker.alignment = Alignment(horizontal="center")
    marker.border = _thin_border()
    sheet.row_dimensions[5].height = 30
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.oddHeader.left.text = "{{ORG}}"
    sheet.freeze_panes = "A6"
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    workbook.close()


def _write_docx(path: Path, title: str) -> None:
    document = Document()
    style = document.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)
    document.add_paragraph("{{ORG}}")
    heading = document.add_paragraph(title)
    heading.runs[0].bold = True
    heading.runs[0].font.size = Pt(16)
    document.add_paragraph("{{PERIOD}}")
    document.add_paragraph("№ {{n}}")
    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(path)


def ensure_templates() -> None:
    folder = resource_root() / "templates"
    folder.mkdir(parents=True, exist_ok=True)
    specs = {
        "svodnaya_vedomost.xlsx": ("Сводная ведомость", SUMMARY_HEADERS),
        "forma_6.xlsx": ("Форма 6", FORM6_HEADERS),
    }
    for name, (title, headers) in specs.items():
        path = folder / name
        if not path.exists():
            _write_template(path, title, headers)
    docs = {
        "passport.docx": "Паспорт техники",
        "karta_akb.docx": "Карточка учёта АКБ",
    }
    for name, title in docs.items():
        path = folder / name
        if not path.exists():
            _write_docx(path, title)


def _replace_header_footer(sheet, org: str, period: str) -> None:
    for footer in (
        sheet.oddHeader,
        sheet.evenHeader,
        sheet.firstHeader,
        sheet.oddFooter,
        sheet.evenFooter,
        sheet.firstFooter,
    ):
        for part in (footer.left, footer.center, footer.right):
            if not part.text:
                continue
            part.text = part.text.replace("{{ORG}}", org).replace("{{PERIOD}}", period)


def fill_workbook(template: Path, target: Path, org: str, period: str, records: list[dict]) -> None:
    if target.resolve() == template.resolve():
        raise RuntimeError("Отказ: шаблон в templates/ не перезаписывается.")
    if not template.exists():
        raise FileNotFoundError(f"Нет шаблона {template.name}.")
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(template, target)
    workbook = load_workbook(target)
    try:
        sheet = workbook.active
        marker = None
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                text = str(cell.value)
                if "{{n}}" in text and marker is None:
                    marker = cell
                if "{{ORG}}" in text or "{{PERIOD}}" in text:
                    cell.value = text.replace("{{ORG}}", org).replace("{{PERIOD}}", period)
        if marker is None:
            raise RuntimeError(f"В шаблоне {template.name} нет метки {{{{n}}}}.")
        _replace_header_footer(sheet, org, period)
        if not records:
            marker.value = None
        header_row = marker.row - 1
        columns = {}
        for col in range(1, sheet.max_column + 1):
            value = sheet.cell(header_row, col).value
            if value is not None and str(value).strip():
                columns[str(value).strip()] = col
        for index, record in enumerate(records, start=1):
            excel_row = marker.row + index - 1
            for header, col in columns.items():
                cell = sheet.cell(excel_row, col)
                if col == marker.column or header == "№":
                    cell.value = index
                elif header in record:
                    cell.value = record[header]
        workbook.save(target)
    finally:
        workbook.close()


def _replace_doc(document: Document, mapping: dict[str, str]) -> None:
    for paragraph in document.paragraphs:
        text = paragraph.text
        updated = text
        for key, value in mapping.items():
            updated = updated.replace(key, value)
        if updated != text and paragraph.runs:
            paragraph.runs[0].text = updated
            for run in paragraph.runs[1:]:
                run.text = ""


def _append_vehicle_table(document: Document, vehicle: dict) -> None:
    fields = (
        ("Госномер", vehicle.get("gosnomer") or ""),
        ("Модель", vehicle.get("model") or ""),
        ("VIN", vehicle.get("vin") or ""),
        ("Год выпуска", "" if vehicle.get("god_vypuska") is None else str(vehicle["god_vypuska"])),
        ("Норма расхода", "" if vehicle.get("norma_rashoda") is None else str(vehicle["norma_rashoda"])),
        ("Тип топлива", vehicle.get("tip_topliva") or ""),
    )
    table = document.add_table(rows=len(fields), cols=2)
    table.style = "Table Grid"
    for index, (label, value) in enumerate(fields):
        table.rows[index].cells[0].text = label
        table.rows[index].cells[1].text = value


def fill_docx(template: Path, target: Path, mapping: dict[str, str], vehicle: dict) -> None:
    if target.resolve() == template.resolve():
        raise RuntimeError("Отказ: шаблон в templates/ не перезаписывается.")
    if not template.exists():
        raise FileNotFoundError(f"Нет шаблона {template.name}.")
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(template, target)
    document = Document(target)
    _replace_doc(document, mapping)
    _append_vehicle_table(document, vehicle)
    document.save(target)


def export_summary(conn, year: int, month: int, org: str | None = None) -> Path:
    ensure_templates()
    template = resource_root() / "templates" / "svodnaya_vedomost.xlsx"
    target = project_root() / "results" / f"svodnaya_{year:04d}-{month:02d}.xlsx"
    org_name = org or organization_name()
    fill_workbook(template, target, org_name, period_label(year, month), summary_records(conn, year, month))
    log_action("export_svodnaya", str(target))
    return target


def export_form6(conn, year: int, month: int, org: str | None = None) -> Path:
    ensure_templates()
    template = resource_root() / "templates" / "forma_6.xlsx"
    target = project_root() / "results" / f"forma6_{year:04d}-{month:02d}.xlsx"
    org_name = org or organization_name()
    fill_workbook(template, target, org_name, period_label(year, month), form6_records(conn, year, month))
    log_action("export_forma6", str(target))
    return target


def _vehicle_by_id(conn, row_id: int) -> dict | None:
    for item in list_tehnika(conn):
        if item["id"] == row_id:
            return item
    return None


def _document_period(conn) -> str:
    row = conn.execute("SELECT data FROM zhurnal_gsm ORDER BY data DESC LIMIT 1").fetchone()
    if row and row["data"]:
        year, month, _day = row["data"].split("-")
        return period_label(int(year), int(month))
    from datetime import date

    today = date.today()
    return period_label(today.year, today.month)


def export_passport(conn, tehnika_id: int, org: str | None = None) -> Path:
    ensure_templates()
    vehicle = _vehicle_by_id(conn, tehnika_id)
    if vehicle is None:
        raise LookupError("Техника не найдена.")
    template = resource_root() / "templates" / "passport.docx"
    safe = "".join(ch if ch.isalnum() else "_" for ch in vehicle["gosnomer"])
    target = project_root() / "results" / f"passport_{safe}.docx"
    org_name = org or organization_name()
    fill_docx(
        template,
        target,
        {"{{ORG}}": org_name, "{{PERIOD}}": _document_period(conn), "{{n}}": "1"},
        vehicle,
    )
    log_action("export_passport", str(target))
    return target


def export_akb(conn, tehnika_id: int, org: str | None = None) -> Path:
    ensure_templates()
    vehicle = _vehicle_by_id(conn, tehnika_id)
    if vehicle is None:
        raise LookupError("Техника не найдена.")
    template = resource_root() / "templates" / "karta_akb.docx"
    safe = "".join(ch if ch.isalnum() else "_" for ch in vehicle["gosnomer"])
    target = project_root() / "results" / f"karta_akb_{safe}.docx"
    org_name = org or organization_name()
    fill_docx(
        template,
        target,
        {"{{ORG}}": org_name, "{{PERIOD}}": _document_period(conn), "{{n}}": "1"},
        vehicle,
    )
    log_action("export_akb", str(target))
    return target


def uaz_vehicles(conn) -> list[dict]:
    return [item for item in list_tehnika(conn) if "уаз" in (item.get("model") or "").casefold()]


def gazelle_vehicles(conn) -> list[dict]:
    return [item for item in list_tehnika(conn) if "газель" in (item.get("model") or "").casefold()]
