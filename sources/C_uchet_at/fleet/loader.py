"""Загрузка Excel из data/import по колонкам fleet/columns.py."""

from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook

from fleet.columns import GSM, PUTEVYE, TEHNIKA, VODITELI
from fleet.db import (
    build_training,
    find_tehnika_id,
    find_voditel_id,
    log_action,
    month_bounds,
    period_label,
    project_root,
)
from fleet.validators import Issue, duplicate_waybill_issues


class LoaderError(Exception):
    """Файл нельзя прочитать: нет колонки или файл повреждён."""


class LoadResult:
    def __init__(self) -> None:
        self.files = 0
        self.inserted = 0
        self.updated = 0
        self.skipped = 0
        self.issues: list[Issue] = []

    def summary(self) -> str:
        return (
            f"Файлов: {self.files}. Добавлено: {self.inserted}. "
            f"Обновлено: {self.updated}. Пропущено: {self.skipped}. "
            f"Ошибок: {len(self.issues)}."
        )


def excel_files(folder: Path) -> list[Path]:
    if not folder.is_dir():
        return []
    return sorted(
        path
        for path in folder.glob("*.xlsx")
        if not path.name.startswith("~$") and path.is_file()
    )


def as_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int) and not isinstance(value, bool):
        return str(value)
    return str(value).strip()


def parse_date(value):
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        base = datetime(1899, 12, 30)
        return (base + timedelta(days=float(value))).date()
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y", "%Y/%m/%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def parse_float(value):
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(" ", "").replace(",", ".")
    if text == "":
        return None
    try:
        return float(text)
    except ValueError:
        return None


def parse_int(value):
    number = parse_float(value)
    if number is None:
        return None
    return int(number)


def _blank(value) -> bool:
    return value is None or (isinstance(value, str) and value.strip() == "")


def read_sheet_rows(path: Path, mapping: dict[str, str]) -> list[dict]:
    try:
        workbook = load_workbook(path, data_only=True, read_only=True)
    except Exception as exc:  # openpyxl raises several types
        raise LoaderError(f"Не удалось открыть «{path.name}»: {exc}") from exc
    try:
        sheet = workbook[workbook.sheetnames[0]]
        iterator = sheet.iter_rows(values_only=True)
        try:
            header_row = next(iterator)
        except StopIteration as exc:
            raise LoaderError(f"Файл «{path.name}» пуст.") from exc
        headers = ["" if cell is None else str(cell).strip() for cell in header_row]
        missing = [name for name in mapping if name not in headers]
        if missing:
            expected = ", ".join(mapping)
            absent = ", ".join(missing)
            raise LoaderError(
                f"В файле «{path.name}» нет колонок: {absent}. Ожидаются колонки: {expected}."
            )
        index = {name: headers.index(name) for name in mapping}
        records = []
        for offset, raw in enumerate(iterator, start=2):
            if raw is None or all(_blank(cell) for cell in raw):
                continue
            item = {"_row": offset, "_file": path.name}
            for name, key in mapping.items():
                pos = index[name]
                item[key] = raw[pos] if pos < len(raw) else None
            records.append(item)
        return records
    finally:
        workbook.close()


def _row_label(rec: dict) -> str:
    return f"{rec['_file']}, строка {rec['_row']}"


def load_tehnika(conn) -> LoadResult:
    folder = project_root() / "data" / "import" / "tehnika"
    files = excel_files(folder)
    if not files:
        raise LoaderError("В папке data/import/tehnika нет файлов .xlsx.")
    result = LoadResult()
    for path in files:
        records = read_sheet_rows(path, TEHNIKA)
        result.files += 1
        for rec in records:
            label = _row_label(rec)
            plate = as_text(rec["gosnomer"])
            if not plate:
                result.issues.append(Issue(0, label, "Не заполнен госномер, строка пропущена."))
                result.skipped += 1
                continue
            if not _blank(rec["god_vypuska"]) and parse_int(rec["god_vypuska"]) is None:
                result.issues.append(
                    Issue(0, label, f"Год выпуска «{as_text(rec['god_vypuska'])}» не является числом.")
                )
                result.skipped += 1
                continue
            if not _blank(rec["norma_rashoda"]) and parse_float(rec["norma_rashoda"]) is None:
                result.issues.append(
                    Issue(8, label, "Норма расхода не заполнена числом, строка пропущена.")
                )
                result.skipped += 1
                continue
            data = {
                "gosnomer": plate,
                "model": as_text(rec["model"]),
                "vin": as_text(rec["vin"]),
                "god_vypuska": parse_int(rec["god_vypuska"]),
                "norma_rashoda": parse_float(rec["norma_rashoda"]),
                "tip_topliva": as_text(rec["tip_topliva"]),
            }
            existing = find_tehnika_id(conn, plate)
            if existing is None:
                conn.execute(
                    """
                    INSERT INTO tehnika (gosnomer, model, vin, god_vypuska, norma_rashoda, tip_topliva)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (
                        data["gosnomer"],
                        data["model"],
                        data["vin"],
                        data["god_vypuska"],
                        data["norma_rashoda"],
                        data["tip_topliva"],
                    ),
                )
                result.inserted += 1
            else:
                conn.execute(
                    """
                    UPDATE tehnika
                    SET gosnomer = ?, model = ?, vin = ?, god_vypuska = ?,
                        norma_rashoda = ?, tip_topliva = ?
                    WHERE id = ?
                    """,
                    (
                        data["gosnomer"],
                        data["model"],
                        data["vin"],
                        data["god_vypuska"],
                        data["norma_rashoda"],
                        data["tip_topliva"],
                        existing,
                    ),
                )
                result.updated += 1
    conn.commit()
    log_action("import_tehnika", result.summary())
    return result


def load_voditeli(conn) -> LoadResult:
    folder = project_root() / "data" / "import" / "voditeli"
    files = excel_files(folder)
    if not files:
        raise LoaderError("В папке data/import/voditeli нет файлов .xlsx.")
    result = LoadResult()
    for path in files:
        records = read_sheet_rows(path, VODITELI)
        result.files += 1
        for rec in records:
            label = _row_label(rec)
            fio = as_text(rec["fio"])
            if not fio:
                result.issues.append(Issue(6, label, "ФИО не заполнено, строка пропущена."))
                result.skipped += 1
                continue
            data = (
                fio,
                as_text(rec["snils"]),
                as_text(rec["vod_udostoverenie"]),
                as_text(rec["uchastok"]),
            )
            existing = find_voditel_id(conn, fio)
            if existing is None:
                conn.execute(
                    """
                    INSERT INTO voditeli (fio, snils, vod_udostoverenie, uchastok)
                    VALUES (?, ?, ?, ?)
                    """,
                    data,
                )
                result.inserted += 1
            else:
                conn.execute(
                    """
                    UPDATE voditeli
                    SET fio = ?, snils = ?, vod_udostoverenie = ?, uchastok = ?
                    WHERE id = ?
                    """,
                    data + (existing,),
                )
                result.updated += 1
    conn.commit()
    log_action("import_voditeli", result.summary())
    return result


def load_putevye(conn) -> LoadResult:
    folder = project_root() / "data" / "import" / "putevye"
    files = excel_files(folder)
    if not files:
        raise LoaderError("В папке data/import/putevye нет файлов .xlsx.")
    result = LoadResult()
    staged = []
    for path in files:
        records = read_sheet_rows(path, PUTEVYE)
        result.files += 1
        for rec in records:
            label = _row_label(rec)
            nomer = as_text(rec["nomer"])
            parsed = parse_date(rec["data"])
            plate = as_text(rec["gosnomer"])
            fio = as_text(rec["fio"])
            uchastok = as_text(rec["uchastok"])
            if not nomer or parsed is None:
                result.issues.append(
                    Issue(0, label, "Номер путевого листа или дата не заполнены, строка пропущена.")
                )
                result.skipped += 1
                continue
            teh_id = find_tehnika_id(conn, plate)
            if teh_id is None:
                result.issues.append(
                    Issue(5, label, f"Госномер {plate} отсутствует в справочнике техники.")
                )
                result.skipped += 1
                continue
            vod_id = find_voditel_id(conn, fio)
            if vod_id is None:
                result.issues.append(
                    Issue(6, label, f"ФИО «{fio}» отсутствует в справочнике водителей.")
                )
                result.skipped += 1
                continue
            staged.append(
                {
                    "nomer": nomer,
                    "data": parsed.isoformat(),
                    "uchastok": uchastok,
                    "teh_id": teh_id,
                    "vod_id": vod_id,
                    "_label": label,
                }
            )
    for issue in duplicate_waybill_issues(staged):
        result.issues.append(issue)
        result.skipped += 1
    duplicated = {issue.row for issue in result.issues if issue.check == 2}
    seen = set()
    for item in staged:
        key = (item["nomer"], item["uchastok"], item["data"])
        if item["_label"] in duplicated and key in seen:
            continue
        seen.add(key)
        existing = conn.execute(
            """
            SELECT id FROM putevye_listy
            WHERE nomer = ? AND ifnull(uchastok, '') = ? AND data = ?
            """,
            key,
        ).fetchone()
        if existing is None:
            conn.execute(
                """
                INSERT INTO putevye_listy (nomer, data, uchastok, teh_id, vod_id)
                VALUES (?, ?, ?, ?, ?)
                """,
                (item["nomer"], item["data"], item["uchastok"], item["teh_id"], item["vod_id"]),
            )
            result.inserted += 1
        else:
            conn.execute(
                "UPDATE putevye_listy SET teh_id = ?, vod_id = ? WHERE id = ?",
                (item["teh_id"], item["vod_id"], existing["id"]),
            )
            result.updated += 1
    conn.commit()
    log_action("import_putevye", result.summary())
    return result


def _find_putevoy(conn, nomer: str, iso: str, vod_id: int):
    driver = conn.execute("SELECT uchastok FROM voditeli WHERE id = ?", (vod_id,)).fetchone()
    uchastok = driver["uchastok"] if driver else ""
    row = conn.execute(
        """
        SELECT id FROM putevye_listy
        WHERE nomer = ? AND data = ? AND ifnull(uchastok, '') = ?
        """,
        (nomer, iso, uchastok or ""),
    ).fetchone()
    return None if row is None else int(row["id"])


def load_gsm(conn, year: int, month: int) -> LoadResult:
    folder = project_root() / "data" / "import" / "gsm"
    files = excel_files(folder)
    if not files:
        raise LoaderError("В папке data/import/gsm нет файлов .xlsx.")
    result = LoadResult()
    pending = []
    for path in files:
        records = read_sheet_rows(path, GSM)
        result.files += 1
        for rec in records:
            label = _row_label(rec)
            plate = as_text(rec["gosnomer"])
            fio = as_text(rec["fio"])
            parsed = parse_date(rec["data"])
            if parsed is None:
                result.issues.append(
                    Issue(7, label, f"Дата «{as_text(rec['data'])}» не распознана.")
                )
                result.skipped += 1
                continue
            if parsed.year != year or parsed.month != month:
                result.issues.append(
                    Issue(
                        7,
                        label,
                        f"Дата {parsed.strftime('%d.%m.%Y')} не входит в {period_label(year, month)}.",
                    )
                )
                result.skipped += 1
                continue
            teh_id = find_tehnika_id(conn, plate)
            if teh_id is None:
                result.issues.append(
                    Issue(5, label, f"Госномер {plate} отсутствует в справочнике техники.")
                )
                result.skipped += 1
                continue
            vod_id = find_voditel_id(conn, fio)
            if vod_id is None:
                result.issues.append(
                    Issue(6, label, f"ФИО «{fio}» отсутствует в справочнике водителей.")
                )
                result.skipped += 1
                continue
            numbers = []
            bad_number = False
            for key, check_no, title in (
                ("odometr_nachalo", 1, "Одометр нач"),
                ("odometr_konec", 1, "Одометр кон"),
                ("toplivo_nachalo", 4, "Топливо нач"),
                ("toplivo_polucheno", 4, "Топливо получено"),
                ("toplivo_konec", 4, "Топливо кон"),
            ):
                if _blank(rec[key]) or parse_float(rec[key]) is None:
                    result.issues.append(
                        Issue(check_no, label, f"Колонка «{title}» не заполнена числом.")
                    )
                    bad_number = True
                    break
                numbers.append(parse_float(rec[key]))
            if bad_number:
                result.skipped += 1
                continue
            nomer = as_text(rec["putevoy_list_nomer"])
            iso = parsed.isoformat()
            pl_id = _find_putevoy(conn, nomer, iso, vod_id)
            if pl_id is None:
                result.issues.append(
                    Issue(
                        15,
                        label,
                        (
                            f"Дата путевого листа № {nomer} не совпадает с датой в журнале ГСМ "
                            f"или лист не найден на участке водителя."
                        ),
                    )
                )
                result.skipped += 1
                continue
            pending.append((iso, teh_id, vod_id, *numbers, pl_id))
    if pending:
        start, end = month_bounds(year, month)
        conn.execute("DELETE FROM zhurnal_gsm WHERE data >= ? AND data < ?", (start, end))
        conn.executemany(
            """
            INSERT INTO zhurnal_gsm (
                data, teh_id, vod_id, odometr_nachalo, odometr_konec,
                toplivo_nachalo, toplivo_polucheno, toplivo_konec, putevoy_list_id
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            pending,
        )
        result.inserted = len(pending)
    conn.commit()
    log_action("import_gsm", f"{period_label(year, month)}: {result.summary()}")
    return result


def _write_table(path: Path, mapping: dict[str, str], records: list[dict]) -> None:
    workbook = Workbook()
    sheet = workbook.active
    headers = list(mapping)
    sheet.append(headers)
    for rec in records:
        row = []
        for header in headers:
            key = mapping[header]
            value = rec[key]
            if key == "data" and isinstance(value, str):
                value = datetime.strptime(value, "%Y-%m-%d").date()
            row.append(value)
        sheet.append(row)
    path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(path)
    workbook.close()


def ensure_example_files() -> None:
    """Создаёт образцы и файлы импорта, если их ещё нет. Существующие не перезаписывает."""
    root = project_root()
    vehicles, drivers, trips = build_training()
    targets = {
        root / "data" / "import" / "tehnika" / "tehnika.xlsx": (TEHNIKA, vehicles),
        root / "data" / "import" / "voditeli" / "voditeli.xlsx": (VODITELI, drivers),
        root / "data" / "import" / "gsm" / "НОВЫЙ ГСМ ежедневный.xlsx": (GSM, trips),
        root / "data" / "import" / "putevye" / "putevye_listy.xlsx": (PUTEVYE, trips),
        root / "samples" / "primer_tehnika.xlsx": (TEHNIKA, vehicles[:2]),
        root / "samples" / "primer_voditeli.xlsx": (VODITELI, drivers[:2]),
        root / "samples" / "primer_gsm.xlsx": (GSM, trips[:2]),
    }
    for path, (mapping, records) in targets.items():
        if path.exists():
            continue
        _write_table(path, mapping, records)
