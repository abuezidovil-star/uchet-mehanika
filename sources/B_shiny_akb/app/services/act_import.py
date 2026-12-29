"""Импорт реальных актов передачи/ввода (формат Оборонэнерго) → склад."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

from app.services.equipment import (
    next_equipment_code,
    normalize_category,
    save_equipment,
)
from app.services.excel_io import read_workbook_sheets
from app.services.ops import next_battery_code, next_tire_code, save_battery, save_tire


@dataclass
class ActImportResult:
    imported: int = 0
    by_category: dict[str, int] = field(default_factory=dict)
    new_categories: list[str] = field(default_factory=list)
    skipped: int = 0
    sheets_done: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    act_numbers: list[str] = field(default_factory=list)


def _cell_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value == int(value):
        return str(int(value))
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    return str(value).strip()


def _parse_date_any(text: str) -> str | None:
    if not text:
        return None
    # «"01" июля 2026 г.» / «02"марта 2026»
    months = {
        "январ": "01",
        "феврал": "02",
        "март": "03",
        "апрел": "04",
        "ма": "05",  # мая/май — осторожно
        "июн": "06",
        "июл": "07",
        "август": "08",
        "сентябр": "09",
        "октябр": "10",
        "ноябр": "11",
        "декабр": "12",
    }
    low = text.lower().replace("ё", "е")
    m = re.search(r'[«"]?\s*(\d{1,2})\s*[»"]?\s*([а-я]+)\s*(\d{4})', low)
    if m:
        day, mon, year = m.group(1), m.group(2), m.group(3)
        mm = None
        for key, val in months.items():
            if mon.startswith(key):
                # «мая» vs «март»
                if key == "ма" and not mon.startswith("мая") and not mon.startswith("май"):
                    continue
                mm = val
                break
        if mm:
            return f"{year}-{mm}-{int(day):02d}"
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text.strip()[:10], fmt).date().isoformat()
        except ValueError:
            continue
    return None


def _parse_int(value: Any) -> int | None:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return int(round(float(value)))
    text = str(value).replace(" ", "").replace(",", ".")
    text = re.sub(r"[^\d.]", "", text)
    if not text:
        return None
    try:
        return int(round(float(text)))
    except ValueError:
        return None


def _parse_float(value: Any) -> float | None:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace(" ", "").replace(",", ".")
    text = re.sub(r"[^\d.]", "", text)
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


def detect_category_from_name(name: str) -> str:
    n = (name or "").lower().replace("ё", "е")
    if "автошина" in n or "шина" in n or "резин" in n:
        return "шины"
    if "акб" in n or "аккумулятор" in n:
        return "акб"
    if "домкрат" in n:
        return "домкрат"
    if "насос" in n or "компрессор" in n:
        return "насос"
    if "огнетушител" in n:
        return "огнетушитель"
    if "аптечк" in n:
        return "аптечка"
    if "знак" in n and "аварийн" in n:
        return "знак аварийный"
    # иначе — категория из первого слова
    word = re.split(r"[\s,]+", n.strip())[0] if n.strip() else "прочее"
    return normalize_category(word)


def parse_tire_attrs(name: str) -> dict[str, Any]:
    """Извлечь размер и сезон из «Автошина 225/75 R16 всесезонная»."""
    size = ""
    season = "всесезон"
    m = re.search(r"(\d{3})\s*/\s*(\d{2})\s*R\s*(\d{2})", name, re.I)
    if m:
        size = f"{m.group(1)}/{m.group(2)} R{m.group(3)}"
    low = name.lower()
    if "зим" in low:
        season = "зима"
    elif re.search(r"\bлет", low):
        season = "лето"
    elif "всесез" in low:
        season = "всесезон"
    model = name
    for token in ("Автошина", "автошина", "Шина", "шина"):
        model = model.replace(token, "").strip(" -")
    if m:
        model = re.sub(
            r"\d{3}\s*/\s*\d{2}\s*R\s*\d{2}", "", model, flags=re.I
        ).strip(" -")
    model = re.sub(
        r"всесезонн\w*|зимн\w*|летн\w*", "", model, flags=re.I
    ).strip(" -")
    return {"size": size, "season": season, "model": model or name}


def _find_header_row(rows: list[list[Any]]) -> int | None:
    for i, row in enumerate(rows):
        joined = " ".join(_cell_str(c).lower() for c in row)
        if "п/п" in joined and "малоценн" in joined:
            return i
        if "наименован" in joined and "номенклатур" in joined:
            # строка подзаголовков — берём предыдущую, если там п/п
            if i > 0 and "п/п" in " ".join(
                _cell_str(c).lower() for c in rows[i - 1]
            ):
                return i - 1
            return i
        if "п/п" in joined and ("предмет" in joined or "наименован" in joined):
            return i
    return None


def _extract_meta(rows: list[list[Any]]) -> dict[str, str]:
    meta = {"act_number": "", "act_date": "", "warehouse": ""}
    for i, row in enumerate(rows[:25]):
        cells = [_cell_str(c) for c in row]
        joined = " ".join(cells)
        for j, c in enumerate(cells):
            if c.lower().startswith("склад") and j + 1 < len(cells) and cells[j + 1]:
                meta["warehouse"] = cells[j + 1]
            if "номер документа" in c.lower() and j + 1 < len(cells):
                # номер часто на следующей строке в той же колонке
                pass
        # номер документа: ячейка с числом рядом с «АКТ»
        if any(c.strip().upper() == "АКТ" for c in cells):
            for c in cells:
                if re.fullmatch(r"\d{4,}", _cell_str(c)):
                    meta["act_number"] = _cell_str(c)
        for c in cells:
            d = _parse_date_any(c)
            if d and ("г." in c.lower() or "июл" in c.lower() or "март" in c.lower() or '"' in c or "«" in c):
                meta["act_date"] = d
            elif d and not meta["act_date"] and re.search(r"\d{4}", c):
                # слабее
                if any(x in joined.lower() for x in ("составлен", "дата", "утверж")):
                    meta["act_date"] = d
        # номер на строке после «Номер документа»
        if any("номер документа" in c.lower() for c in cells):
            if i + 1 < len(rows):
                for c in rows[i + 1]:
                    s = _cell_str(c)
                    if re.fullmatch(r"\d{4,}", s):
                        meta["act_number"] = s
    return meta


def _map_columns(header_rows: list[list[Any]]) -> dict[str, int]:
    """По 1–2 строкам шапки таблицы найти индексы колонок."""
    # объединяем две строки шапки
    width = max((len(r) for r in header_rows), default=0)
    labels = []
    for c in range(width):
        parts = []
        for r in header_rows:
            if c < len(r):
                parts.append(_cell_str(r[c]).lower())
        labels.append(" ".join(parts))

    def find(*keys: str) -> int | None:
        best_i, best_s = None, 0
        for i, lab in enumerate(labels):
            score = sum(1 for k in keys if k in lab)
            if score > best_s:
                best_s, best_i = score, i
        return best_i if best_s else None

    cols = {
        "n": find("п/п", "№"),
        "name": find("наименован"),
        "nomen": find("номенклатур"),
        "unit": find("единица", "изм"),
        "qty": find("количество"),
        "life": find("срок", "полезн", "км"),
        "purpose": find("назначен"),
        "price": find("за единицу", "стоимость"),
        "total": find("всего"),
        "note": find("примеч"),
    }
    # если name не найден — колонка 2 часто наименование
    if cols["name"] is None:
        for i, lab in enumerate(labels):
            if lab.strip() in ("2", "2.0") or "предмет" in lab:
                cols["name"] = i
                break
    return {k: v for k, v in cols.items() if v is not None}


def _parse_oboron_sheet(
    sheet_name: str, rows: list[list[Any]]
) -> tuple[dict[str, str], list[dict[str, Any]]]:
    meta = _extract_meta(rows)
    hdr = _find_header_row(rows)
    if hdr is None:
        return meta, []
    # шапка может быть на 2 строки
    header_block = rows[hdr : hdr + 2]
    cols = _map_columns(header_block)
    if "name" not in cols:
        return meta, []
    start = hdr + 2
    # пропуск строки с номерами колонок 1 2 3...
    if start < len(rows):
        nums = [_cell_str(c) for c in rows[start]]
        if any(x in ("1", "1.0", "2", "2.0") for x in nums[:6]):
            start += 1

    items: list[dict[str, Any]] = []
    for row in rows[start:]:
        if not row:
            continue
        name = _cell_str(row[cols["name"]]) if cols["name"] < len(row) else ""
        if not name or name.lower().startswith("итого"):
            if any("итого" in _cell_str(c).lower() for c in row):
                break
            continue
        if name.replace(".", "").isdigit():
            continue
        qty = 1
        if "qty" in cols and cols["qty"] < len(row):
            qty = _parse_int(row[cols["qty"]]) or 1
        nomen = ""
        if "nomen" in cols and cols["nomen"] < len(row):
            nomen = _cell_str(row[cols["nomen"]])
        price = None
        if "price" in cols and cols["price"] < len(row):
            price = _parse_float(row[cols["price"]])
        life = None
        if "life" in cols and cols["life"] < len(row):
            life = _parse_int(row[cols["life"]])
        note = ""
        if "note" in cols and cols["note"] < len(row):
            note = _cell_str(row[cols["note"]])
        items.append(
            {
                "name": name,
                "nomen": nomen,
                "qty": qty,
                "price": price,
                "life": life,
                "note": note,
                "sheet": sheet_name,
            }
        )
    return meta, items


def import_transfer_act(
    conn: Any, path: Path, to_inbox: bool = False
) -> ActImportResult:
    """
    Загрузка акта передачи/ввода (.xls/.xlsx/.xlsb) на склад.
    Поддерживает формат «АКТ передачи в производство (вводе в эксплуатацию)».
    """
    result = ActImportResult()
    path = Path(path)
    try:
        sheets = read_workbook_sheets(path)
    except Exception as exc:
        result.errors.append(str(exc))
        return result

    known_before = {"шины", "акб", "домкрат", "насос"}
    for r in conn.execute("SELECT DISTINCT category FROM equipment").fetchall():
        known_before.add(normalize_category(r["category"]))

    skip_name = re.compile(
        r"^(председатель|членов?\s+комиссии|зам\.|начальник|водитель|"
        r"итого|составила|комиссия|принял|материально)",
        re.I,
    )
    all_items: list[tuple[dict[str, str], dict[str, Any]]] = []
    for sheet_name, rows in sheets:
        if not rows:
            continue
        flat = " ".join(_cell_str(c) for row in rows[:35] for c in row).lower()
        # лист «Акт уст» — акт установки, не приход на склад
        sn = sheet_name.lower()
        if "уст" in sn and "малоценн" not in flat and "вводе" not in flat:
            continue
        meta, items = _parse_oboron_sheet(sheet_name, rows)
        if not items:
            continue
        cleaned = []
        for it in items:
            name = (it.get("name") or "").strip()
            if not name or skip_name.search(name):
                continue
            # строка без номенклатуры и без товарного признака — пропуск
            nomen = (it.get("nomen") or "").strip()
            cat = detect_category_from_name(name)
            if not nomen and cat in ("прочее",) and len(name) < 4:
                continue
            if not nomen and cat not in (
                "шины",
                "акб",
                "домкрат",
                "насос",
                "огнетушитель",
                "аптечка",
            ):
                # допускаем, если похоже на ТМЦ (есть цифры/ед.)
                if not re.search(r"\d", name):
                    continue
            cleaned.append(it)
        if not cleaned:
            continue
        result.sheets_done.append(sheet_name)
        if meta.get("act_number") and meta["act_number"] not in result.act_numbers:
            result.act_numbers.append(meta["act_number"])
        for it in cleaned:
            all_items.append((meta, it))

    if not all_items:
        result.errors.append(
            "В файле не найдена таблица акта.\n"
            "Ожидается акт «передачи в производство (вводе в эксплуатацию)» "
            "с колонками: наименование, номенклатурный номер, количество.\n"
            f"Файл: {path.name}\n"
            "Поддерживаются: .xls, .xlsx, .xlsb"
        )
        return result

    for meta, it in all_items:
        category = detect_category_from_name(it["name"])
        if category not in known_before and category not in result.new_categories:
            result.new_categories.append(category)
        qty = max(1, int(it["qty"] or 1))
        act_number = meta.get("act_number") or ""
        act_date = meta.get("act_date") or ""
        note_parts = []
        if it.get("note"):
            note_parts.append(it["note"])
        if it.get("sheet") and it["sheet"] not in ("Лист1", "акт ввода", "акт ввода "):
            note_parts.append(f"лист: {it['sheet']}")
        notes = "; ".join(note_parts)
        attrs = parse_tire_attrs(it["name"]) if category == "шины" else None

        for _ in range(qty):
            try:
                if to_inbox:
                    if category == "шины":
                        kind = "tire"
                        inbox_category = "шины"
                        model = attrs["model"]
                        size = attrs["size"]
                        season = attrs["season"]
                        warranty_km = it.get("life") or 40000
                    elif category == "акб":
                        kind = "battery"
                        inbox_category = "акб"
                        model = it["name"]
                        size = ""
                        season = ""
                        warranty_km = None
                    else:
                        kind = "equipment"
                        inbox_category = category
                        model = ""
                        size = ""
                        season = ""
                        warranty_km = None
                    conn.execute(
                        """
                        INSERT INTO stock_inbox
                            (kind, category, name, nomen, brand, model, size,
                             season, capacity_ah, warranty_km, price,
                             purchase_date, act_number, act_date, notes,
                             source_file, source_sheet)
                        VALUES (?, ?, ?, ?, '', ?, ?, ?, NULL, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            kind,
                            inbox_category,
                            it["name"],
                            it.get("nomen", ""),
                            model,
                            size,
                            season,
                            warranty_km,
                            it.get("price"),
                            act_date,
                            act_number,
                            act_date,
                            notes,
                            path.name,
                            it.get("sheet", ""),
                        ),
                    )
                elif category == "шины":
                    code = next_tire_code(conn)
                    save_tire(
                        conn,
                        {
                            "unique_code": code,
                            "size": attrs["size"],
                            "brand": "",
                            "model": attrs["model"],
                            "season": attrs["season"],
                            "warranty_km": it.get("life") or 40000,
                            "price": it.get("price"),
                            "purchase_date": act_date,
                            "notes": (
                                f"Акт {act_number}; номенкл. {it.get('nomen','')}".strip("; ")
                                + (f"; {notes}" if notes else "")
                            ),
                            "technical_condition": "исправна",
                        },
                    )
                elif category == "акб":
                    code = next_battery_code(conn)
                    save_battery(
                        conn,
                        {
                            "unique_code": code,
                            "brand": "",
                            "model": it["name"],
                            "capacity_ah": None,
                            "price": it.get("price"),
                            "purchase_date": act_date,
                            "notes": f"Акт {act_number}; {it.get('nomen','')} {notes}".strip(),
                        },
                    )
                else:
                    code = next_equipment_code(conn, category)
                    save_equipment(
                        conn,
                        {
                            "unique_code": code,
                            "category": category,
                            "name": it["name"],
                            "brand": "",
                            "model": "",
                            "price": it.get("price"),
                            "purchase_date": act_date,
                            "act_number": act_number or it.get("nomen", ""),
                            "act_date": act_date,
                            "notes": (
                                f"номенкл. {it.get('nomen','')}".strip()
                                + (f"; {notes}" if notes else "")
                            ).strip("; "),
                        },
                    )
                result.imported += 1
                result.by_category[category] = result.by_category.get(category, 0) + 1
            except Exception as exc:
                result.skipped += 1
                result.errors.append(f"{it['name']}: {exc}")

    return result
