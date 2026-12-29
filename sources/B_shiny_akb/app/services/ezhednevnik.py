"""Импорт пробега из ежедневника (Excel) — только одометр/спидометр."""

from __future__ import annotations

import re
import sqlite3
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook

from app.services.excel_io import read_workbook_sheets
from app.services.ops import list_vehicles


DATE_KEYS = ("дата", "date", "день", "число")
GOS_KEYS = (
    "гос",
    "номер",
    "авто",
    "машин",
    "транспорт",
    "а/м",
    "ам ",
    "plate",
    "reg",
    "гаражн",
)
ODO_KEYS = (
    "одометр",
    "спидометр",
    "спидом",
    "показан",
    "пробег",
    "одомет",
    "odometer",
    "mileage",
    "км",
)


def normalize_gos(value: Any) -> str:
    """Нормализация гос. номера для сопоставления."""
    if value is None:
        return ""
    text = str(value).upper().strip()
    # латинские похожие → кириллица (частая ошибка в Excel)
    trans = str.maketrans(
        {
            "A": "А",
            "B": "В",
            "C": "С",
            "E": "Е",
            "H": "Н",
            "K": "К",
            "M": "М",
            "O": "О",
            "P": "Р",
            "T": "Т",
            "X": "Х",
            "Y": "У",
        }
    )
    text = text.translate(trans)
    return re.sub(r"[\s\-._]+", "", text)


def _cell_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()
    return str(value).strip()


def parse_excel_date(value: Any) -> str | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    # «31.03.2025», «март 2025», «03.2025»
    months_ru = {
        "январ": 1,
        "феврал": 2,
        "март": 3,
        "апрел": 4,
        "ма": 5,
        "июн": 6,
        "июл": 7,
        "август": 8,
        "сентябр": 9,
        "октябр": 10,
        "ноябр": 11,
        "декабр": 12,
    }
    low = text.lower().replace("ё", "е")
    m = re.search(r"([а-я]+)\s*(\d{4})", low)
    if m:
        mon_name, year = m.group(1), int(m.group(2))
        for key, num in months_ru.items():
            if mon_name.startswith(key):
                if key == "ма" and not mon_name.startswith(("мая", "май")):
                    continue
                # конец месяца
                from calendar import monthrange

                last = monthrange(year, num)[1]
                return date(year, num, last).isoformat()
    m2 = re.fullmatch(r"(\d{1,2})\.(\d{4})", text)
    if m2:
        month, year = int(m2.group(1)), int(m2.group(2))
        if 1 <= month <= 12:
            from calendar import monthrange

            last = monthrange(year, month)[1]
            return date(year, month, last).isoformat()

    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d", "%d.%m.%y"):
        try:
            return datetime.strptime(text[:10] if len(text) >= 8 else text, fmt).date().isoformat()
        except ValueError:
            continue
    # Excel serial number (xls / xlsb)
    try:
        num = float(text)
        if 30000 < num < 80000:
            from openpyxl.utils.datetime import from_excel

            return from_excel(num).date().isoformat()
    except Exception:
        pass
    return None


def parse_odometer(value: Any) -> int | None:
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return int(round(float(value)))
    text = str(value).strip().replace(" ", "").replace(",", ".")
    text = re.sub(r"[^\d.]", "", text)
    if not text:
        return None
    try:
        return int(round(float(text)))
    except ValueError:
        return None


def _header_score(name: str, keys: tuple[str, ...]) -> int:
    low = name.lower().replace("ё", "е")
    score = 0
    for key in keys:
        if key in low:
            score += len(key)
    return score


def detect_columns(headers: list[str]) -> dict[str, int]:
    """Найти колонки: date, gos, odometer по заголовкам."""
    best = {"date": (-1, 0), "gos": (-1, 0), "odometer": (-1, 0)}
    for idx, h in enumerate(headers):
        if not h:
            continue
        low = h.lower().replace("ё", "е")
        ds = _header_score(h, DATE_KEYS)
        gs = _header_score(h, GOS_KEYS)
        os_ = _header_score(h, ODO_KEYS)
        if "гос" in low or "а/м" in low or "авто" in low or "гаражн" in low:
            gs += 12
        # спидометр/одометр на конец месяца — главный источник
        if "спидометр" in low or "одометр" in low:
            os_ += 20
        elif "показан" in low:
            os_ += 15
        elif "пробег" in low and "сут" not in low and "день" not in low:
            os_ += 10
        # «км» одно — слабый сигнал
        if low.strip() in ("км", "км.", "км,"):
            os_ = max(os_, 3)
        if "дата" in low or "месяц" in low:
            ds += 10
        if ds > best["date"][1]:
            best["date"] = (idx, ds)
        if gs > best["gos"][1]:
            best["gos"] = (idx, gs)
        if os_ > best["odometer"][1]:
            best["odometer"] = (idx, os_)
    result: dict[str, int] = {}
    if best["date"][1] > 0:
        result["date"] = best["date"][0]
    if best["gos"][1] > 0:
        result["gos"] = best["gos"][0]
    if best["odometer"][1] > 0:
        result["odometer"] = best["odometer"][0]
    # колонки не должны совпадать
    used = set()
    cleaned: dict[str, int] = {}
    for key in ("gos", "odometer", "date"):
        if key in result and result[key] not in used:
            cleaned[key] = result[key]
            used.add(result[key])
    return cleaned


def _find_header(rows: list[list[Any]], max_scan: int = 25) -> tuple[int, dict[str, int]] | None:
    """Найти строку заголовков в первых строках листа."""
    limit = min(len(rows), max_scan)
    best: tuple[int, dict[str, int], int] | None = None
    for i in range(limit):
        headers = [_cell_str(c) for c in rows[i]]
        cols = detect_columns(headers)
        if "gos" in cols and "odometer" in cols:
            score = 2 + (1 if "date" in cols else 0)
            # бонус если в заголовках явно спидометр/одометр
            joined = " ".join(headers).lower()
            if "спидометр" in joined or "одометр" in joined:
                score += 3
            if best is None or score > best[2]:
                best = (i, cols, score)
    if best is None:
        return None
    return best[0], best[1]


@dataclass
class ImportResult:
    imported: int = 0
    updated: int = 0
    updated_vehicles: int = 0
    skipped: int = 0
    unmatched: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    months: list[str] = field(default_factory=list)
    sheets_done: list[str] = field(default_factory=list)


def find_vehicle_id(conn: sqlite3.Connection, gos_raw: str) -> int | None:
    target = normalize_gos(gos_raw)
    if not target:
        return None
    for v in list_vehicles(conn):
        if normalize_gos(v["gos_number"]) == target:
            return int(v["id"])
        # частичное совпадение: номер внутри строки «ГАЗ Соболь А000АА000»
        if target in normalize_gos(f"{v['brand_model']}{v['gos_number']}"):
            return int(v["id"])
        if (
            normalize_gos(v["gos_number"]) in target
            and len(normalize_gos(v["gos_number"])) >= 6
        ):
            return int(v["id"])
    return None


def _upsert_reading(
    conn: sqlite3.Connection,
    *,
    vehicle_id: int,
    reading_date: str,
    odometer: int,
    month_key: str,
    source_file: str,
    imported_at: str,
) -> str:
    """
    Сохранить показание. Возвращает: 'inserted' | 'updated' | 'skipped'.
    На одну дату храним максимальный одометр.
    """
    existing = conn.execute(
        """
        SELECT id, odometer FROM odometer_readings
        WHERE vehicle_id = ? AND reading_date = ?
        ORDER BY odometer DESC LIMIT 1
        """,
        (vehicle_id, reading_date),
    ).fetchone()
    if existing:
        if odometer > int(existing["odometer"]):
            conn.execute(
                """
                UPDATE odometer_readings
                SET odometer = ?, month_key = ?, source_file = ?, imported_at = ?
                WHERE id = ?
                """,
                (odometer, month_key, source_file, imported_at, existing["id"]),
            )
            # убрать дубликаты той же даты с меньшим пробегом
            conn.execute(
                """
                DELETE FROM odometer_readings
                WHERE vehicle_id = ? AND reading_date = ? AND id != ?
                """,
                (vehicle_id, reading_date, existing["id"]),
            )
            return "updated"
        return "skipped"

    conn.execute(
        """
        INSERT INTO odometer_readings
            (vehicle_id, reading_date, odometer, month_key, source_file, imported_at)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (vehicle_id, reading_date, odometer, month_key, source_file, imported_at),
    )
    return "inserted"


def import_ezhednevnik(conn: sqlite3.Connection, path: Path) -> ImportResult:
    """
    Загрузить ежедневник Excel (.xls / .xlsx / .xlsb).
    Берётся ТОЛЬКО: дата (или месяц), гос. номер, показания спидометра/одометра.
    Показания на конец месяца сохраняются и используются для износа шин на авто.
    """
    result = ImportResult()
    path = Path(path)
    try:
        sheets = read_workbook_sheets(path)
    except Exception as exc:
        result.errors.append(
            f"Не удалось открыть файл «{path.name}»: {exc}\n"
            "Поддерживаются: .xls, .xlsx, .xlsm, .xlsb"
        )
        return result

    imported_at = datetime.now().isoformat(timespec="seconds")
    source = path.name
    months: set[str] = set()
    touched: set[int] = set()
    any_header = False

    for sheet_name, rows in sheets:
        if not rows:
            continue
        found = _find_header(rows)
        if not found:
            continue
        any_header = True
        hdr_idx, cols = found
        date_col = cols.get("date")
        gos_col = cols["gos"]
        odo_col = cols["odometer"]
        sheet_imported = 0

        for row in rows[hdr_idx + 1 :]:
            if not row:
                continue
            cells = list(row)
            gos_val = cells[gos_col] if gos_col < len(cells) else None
            odo_val = cells[odo_col] if odo_col < len(cells) else None
            date_val = (
                cells[date_col]
                if date_col is not None and date_col < len(cells)
                else None
            )

            gos = _cell_str(gos_val)
            odo = parse_odometer(odo_val)
            if not gos or odo is None:
                result.skipped += 1
                continue
            # пропуск итоговых строк
            if gos.lower().startswith(("итого", "всего", "сумма")):
                result.skipped += 1
                continue

            reading_date = (
                parse_excel_date(date_val)
                if date_val not in (None, "")
                else None
            )
            if not reading_date:
                # без даты — конец текущего месяца (чтобы попало в период)
                today = date.today()
                from calendar import monthrange

                reading_date = date(
                    today.year, today.month, monthrange(today.year, today.month)[1]
                ).isoformat()

            vid = find_vehicle_id(conn, gos)
            if vid is None:
                if gos not in result.unmatched:
                    result.unmatched.append(gos)
                result.skipped += 1
                continue

            try:
                y, m, _ = reading_date.split("-")
                month_key = f"{m}.{y}"
            except ValueError:
                month_key = reading_date

            status = _upsert_reading(
                conn,
                vehicle_id=vid,
                reading_date=reading_date,
                odometer=odo,
                month_key=month_key,
                source_file=source,
                imported_at=imported_at,
            )
            if status == "inserted":
                result.imported += 1
                sheet_imported += 1
                months.add(month_key)
                touched.add(vid)
            elif status == "updated":
                result.updated += 1
                sheet_imported += 1
                months.add(month_key)
                touched.add(vid)
            else:
                result.skipped += 1

        if sheet_imported:
            result.sheets_done.append(sheet_name)

    if not any_header:
        result.errors.append(
            "Не найдены колонки гос. номера и спидометра/одометра.\n"
            "В файле должны быть заголовки вроде: «Дата», «Гос. номер», "
            "«Одометр, км» или «Показания спидометра».\n"
            f"Файл: {path.name}\n"
            "Форматы: .xls, .xlsx, .xlsb"
        )
        return result

    # Обновить текущий одометр авто = максимум из ежедневника
    for vid in touched:
        row = conn.execute(
            "SELECT MAX(odometer) AS m FROM odometer_readings WHERE vehicle_id = ?",
            (vid,),
        ).fetchone()
        best = int(row["m"] or 0)
        current = conn.execute(
            "SELECT odometer_current FROM vehicles WHERE id = ?", (vid,)
        ).fetchone()["odometer_current"]
        if best > int(current or 0):
            conn.execute(
                "UPDATE vehicles SET odometer_current = ? WHERE id = ?",
                (best, vid),
            )
            result.updated_vehicles += 1

    result.months = sorted(months)
    return result


def create_ezhednevnik_template(path: Path) -> Path:
    """Шаблон ежедневника: колонки для загрузки пробега на конец месяца."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Ежедневник"
    ws.append(["Дата", "Гос. номер", "Показания спидометра, км"])
    from calendar import monthrange

    today = date.today()
    end = date(today.year, today.month, monthrange(today.year, today.month)[1])
    ws.append([end.strftime("%d.%m.%Y"), "А 000 АА 000", 18500])
    ws.append([end.strftime("%d.%m.%Y"), "В 111 ВВ 111", 12000])
    ws.append([])
    ws.append(
        [
            "Подсказка: загружается дата, гос. номер и показания спидометра на конец месяца.",
        ]
    )
    ws.append(
        [
            "Износ шин на авто считается как разница показаний между концами месяцев.",
        ]
    )
    path = Path(path)
    wb.save(path)
    return path


def monthly_odometer_summary(
    conn: sqlite3.Connection, vehicle_id: int | None = None
) -> list[sqlite3.Row]:
    """Сводка: для каждого авто и месяца — показание на конец месяца и км за период."""
    if vehicle_id:
        return conn.execute(
            """
            SELECT r.month_key, v.gos_number, v.brand_model,
                   MIN(r.odometer) AS odo_min,
                   MAX(r.odometer) AS odo_max,
                   MAX(r.odometer) - MIN(r.odometer) AS km_month,
                   COUNT(*) AS readings
            FROM odometer_readings r
            JOIN vehicles v ON v.id = r.vehicle_id
            WHERE r.vehicle_id = ?
            GROUP BY r.month_key, r.vehicle_id
            ORDER BY
                substr(r.month_key, 4, 4) DESC,
                substr(r.month_key, 1, 2) DESC
            """,
            (vehicle_id,),
        ).fetchall()
    return conn.execute(
        """
        SELECT r.month_key, v.gos_number, v.brand_model,
               MIN(r.odometer) AS odo_min,
               MAX(r.odometer) AS odo_max,
               MAX(r.odometer) - MIN(r.odometer) AS km_month,
               COUNT(*) AS readings
        FROM odometer_readings r
        JOIN vehicles v ON v.id = r.vehicle_id
        GROUP BY r.month_key, r.vehicle_id
        ORDER BY
            substr(r.month_key, 4, 4) DESC,
            substr(r.month_key, 1, 2) DESC,
            v.gos_number
        """
    ).fetchall()


def vehicle_month_km(
    conn: sqlite3.Connection, vehicle_id: int, year: int, month: int
) -> int:
    """
    Сколько проехал авто за месяц по ежедневнику:
    показание на конец месяца минус показание на конец предыдущего месяца.
    """
    from calendar import monthrange

    from app.services.mileage import odometer_on_or_before

    month_end = date(year, month, monthrange(year, month)[1])
    if month == 1:
        prev_end = date(year - 1, 12, 31)
    else:
        prev_last = monthrange(year, month - 1)[1]
        prev_end = date(year, month - 1, prev_last)

    odo_end = odometer_on_or_before(conn, vehicle_id, month_end, -1)
    odo_prev = odometer_on_or_before(conn, vehicle_id, prev_end, -1)
    if odo_end < 0:
        return 0
    if odo_prev < 0:
        # нет предыдущего — пробег внутри месяца по min/max
        row = conn.execute(
            """
            SELECT MIN(odometer) AS mn, MAX(odometer) AS mx
            FROM odometer_readings
            WHERE vehicle_id = ? AND reading_date >= ? AND reading_date <= ?
            """,
            (
                vehicle_id,
                date(year, month, 1).isoformat(),
                month_end.isoformat(),
            ),
        ).fetchone()
        if not row or row["mx"] is None:
            return 0
        return max(0, int(row["mx"]) - int(row["mn"]))
    return max(0, odo_end - odo_prev)


def vehicle_tire_wear_rows(
    conn: sqlite3.Connection, vehicle_id: int
) -> list[dict[str, Any]]:
    """Шины на авто + пробег/износ с момента текущей установки (по ежедневнику)."""
    from app.services.mileage import effective_vehicle_odometer, tire_stats
    from app.services.ops import vehicle_mounted_tires

    vehicle = conn.execute(
        "SELECT odometer_current FROM vehicles WHERE id = ?", (vehicle_id,)
    ).fetchone()
    if not vehicle:
        return []
    odo = effective_vehicle_odometer(conn, vehicle_id)
    rows: list[dict[str, Any]] = []
    for t in vehicle_mounted_tires(conn, vehicle_id):
        inst = conn.execute(
            """
            SELECT install_date, install_odometer
            FROM tire_installations
            WHERE tire_id = ? AND remove_date IS NULL
            ORDER BY id DESC LIMIT 1
            """,
            (t["id"],),
        ).fetchone()
        since_km = 0
        install_date = ""
        install_odo = None
        if inst:
            install_date = inst["install_date"] or ""
            install_odo = int(inst["install_odometer"])
            since_km = max(0, odo - install_odo)
        stats = tire_stats(conn, t["id"])
        rows.append(
            {
                "id": t["id"],
                "unique_code": t["unique_code"],
                "size": t["size"] or "",
                "brand_model": f"{t['brand'] or ''} {t['model'] or ''}".strip(),
                "season": t["season"] or "",
                "install_date": install_date,
                "install_odometer": install_odo if install_odo is not None else "",
                "since_install_km": since_km,
                "total_km": stats["total_km"],
                "warranty_km": t["warranty_km"] or 0,
                "wear_percent": stats["wear_percent"],
                "wear_level": stats["wear_level"],
                "tread_depth_mm": t["tread_depth_mm"],
            }
        )
    return rows
