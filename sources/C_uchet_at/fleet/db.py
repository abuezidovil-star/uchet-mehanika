"""SQLite: схема из ТЗ, учебный сентябрь 2026 и запросы разделов."""

from __future__ import annotations

import json
import os
import sqlite3
import sys
from datetime import date, datetime
from pathlib import Path


_ROOT: Path | None = None

MONTHS = (
    "январь",
    "февраль",
    "март",
    "апрель",
    "май",
    "июнь",
    "июль",
    "август",
    "сентябрь",
    "октябрь",
    "ноябрь",
    "декабрь",
)

SCHEMA = """
CREATE TABLE IF NOT EXISTS tehnika (
    id INTEGER PRIMARY KEY,
    gosnomer TEXT UNIQUE NOT NULL,
    model TEXT,
    vin TEXT,
    god_vypuska INTEGER,
    norma_rashoda REAL,
    tip_topliva TEXT
);

CREATE TABLE IF NOT EXISTS voditeli (
    id INTEGER PRIMARY KEY,
    fio TEXT NOT NULL,
    snils TEXT,
    vod_udostoverenie TEXT,
    uchastok TEXT
);

CREATE TABLE IF NOT EXISTS putevye_listy (
    id INTEGER PRIMARY KEY,
    nomer TEXT NOT NULL,
    data TEXT NOT NULL,
    uchastok TEXT,
    teh_id INTEGER REFERENCES tehnika(id),
    vod_id INTEGER REFERENCES voditeli(id),
    UNIQUE(nomer, uchastok, data)
);

CREATE TABLE IF NOT EXISTS zhurnal_gsm (
    id INTEGER PRIMARY KEY,
    data TEXT NOT NULL,
    teh_id INTEGER REFERENCES tehnika(id),
    vod_id INTEGER REFERENCES voditeli(id),
    odometr_nachalo REAL,
    odometr_konec REAL,
    toplivo_nachalo REAL,
    toplivo_polucheno REAL,
    toplivo_konec REAL,
    putevoy_list_id INTEGER REFERENCES putevye_listy(id)
);
"""


def set_project_root(path: Path | None) -> None:
    global _ROOT
    _ROOT = None if path is None else Path(path)


def project_root() -> Path:
    if _ROOT is not None:
        return _ROOT
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def resource_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS", project_root()))
    return project_root()


def ensure_dirs() -> None:
    root = project_root()
    for rel in (
        "data/import/tehnika",
        "data/import/voditeli",
        "data/import/gsm",
        "data/import/putevye",
        "templates",
        "samples",
        "results",
        "runtime",
        "backup",
    ):
        (root / rel).mkdir(parents=True, exist_ok=True)


def db_path() -> Path:
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        root = os.environ.get("UCHET_ROOT")
        if root:
            import sys

            if root not in sys.path:
                sys.path.insert(0, root)
        from core import db as core_db

        return Path(core_db.db_path())
    return project_root() / "data" / "fleet.db"


def settings_path() -> Path:
    return project_root() / "data" / "settings.json"


def history_path() -> Path:
    return project_root() / "history.json"


def load_settings() -> dict:
    path = settings_path()
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    return data if isinstance(data, dict) else {}


def save_settings(data: dict) -> None:
    path = settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def organization_name() -> str:
    value = str(load_settings().get("org") or "").strip()
    return value or "Организация"


def max_daily_km() -> float:
    raw = load_settings().get("max_daily_km", 500)
    try:
        value = float(raw)
    except (TypeError, ValueError):
        return 500.0
    return value if value > 0 else 500.0


def log_action(action: str, detail: str = "") -> None:
    path = history_path()
    items: list = []
    if path.exists():
        try:
            loaded = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(loaded, list):
                items = loaded
        except (OSError, json.JSONDecodeError):
            items = []
    items.append(
        {
            "ts": datetime.now().isoformat(timespec="seconds"),
            "action": action,
            "detail": detail,
        }
    )
    path.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")


def connect(path: Path | None = None) -> sqlite3.Connection:
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        root = os.environ.get("UCHET_ROOT")
        if root:
            import sys

            if root not in sys.path:
                sys.path.insert(0, root)
        from core import db as core_db

        target = path or db_path()
        return core_db.connect(str(target), profile="fleet")
    target = path or db_path()
    target.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(target))
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def create_schema(conn: sqlite3.Connection) -> None:
    conn.executescript(SCHEMA)
    conn.commit()


def init_db(seed: bool | None = None) -> sqlite3.Connection:
    ensure_dirs()
    if os.environ.get("UCHET_UNIFIED_DB") == "1":
        root = os.environ.get("UCHET_ROOT")
        if root:
            import sys

            if root not in sys.path:
                sys.path.insert(0, root)
        from core import db as core_db

        core_db.init_db()
        return core_db.shared_connection(profile="fleet")
    path = db_path()
    fresh = not path.exists()
    conn = connect(path)
    create_schema(conn)
    do_seed = fresh if seed is None else seed
    if do_seed and conn.execute("SELECT COUNT(*) AS c FROM tehnika").fetchone()["c"] == 0:
        try:
            seed_training(conn)
            log_action("seed_training", "Учебный сентябрь 2026")
        except Exception:
            conn.close()
            if fresh:
                path.unlink(missing_ok=True)
            raise
    return conn


def period_label(year: int, month: int) -> str:
    return f"{MONTHS[month - 1]} {year}"


def month_bounds(year: int, month: int) -> tuple[str, str]:
    start = date(year, month, 1)
    if month == 12:
        end = date(year + 1, 1, 1)
    else:
        end = date(year, month + 1, 1)
    return start.isoformat(), end.isoformat()


def latest_journal_month(conn: sqlite3.Connection) -> tuple[int, int]:
    row = conn.execute("SELECT data FROM zhurnal_gsm ORDER BY data DESC LIMIT 1").fetchone()
    if row and row["data"]:
        year, month, _day = row["data"].split("-")
        return int(year), int(month)
    today = date.today()
    return today.year, today.month


def display_date(value: str | None) -> str:
    if not value:
        return ""
    try:
        return datetime.strptime(value, "%Y-%m-%d").strftime("%d.%m.%Y")
    except ValueError:
        return str(value)


def norm_key(value: object) -> str:
    return " ".join(str(value or "").split()).casefold()


def norm_plate(value: object) -> str:
    return "".join(str(value or "").split()).casefold()


def build_training() -> tuple[list[dict], list[dict], list[dict]]:
    """Учебный сентябрь 2026.

    Нарочные ошибки:
    - повтор путевого листа № 5 на участке 1 (10.09 и 15.09);
    - откат спидометра у В456ВВ95;
    - лишние 25 л по А123АА95 (норма 12 л, факт 37 л).
    """
    vehicles = [
        {
            "gosnomer": "А123АА95",
            "model": "ГАЗель NEXT",
            "vin": "X96330200L0123456",
            "god_vypuska": 2020,
            "norma_rashoda": 12.0,
            "tip_topliva": "АИ-95",
        },
        {
            "gosnomer": "В456ВВ95",
            "model": "УАЗ-3909",
            "vin": "XTT390900K0123456",
            "god_vypuska": 2018,
            "norma_rashoda": 15.0,
            "tip_topliva": "АИ-92",
        },
        {
            "gosnomer": "С789СС95",
            "model": "ГАЗель Бизнес",
            "vin": "X96330200K0789012",
            "god_vypuska": 2019,
            "norma_rashoda": 13.0,
            "tip_topliva": "АИ-95",
        },
        {
            "gosnomer": "Е012ЕЕ95",
            "model": "LADA Largus",
            "vin": "XTAKS045LM1234567",
            "god_vypuska": 2021,
            "norma_rashoda": 9.0,
            "tip_topliva": "АИ-95",
        },
        {
            "gosnomer": "К345КК95",
            "model": "УАЗ Патриот",
            "vin": "XTT316300H0456789",
            "god_vypuska": 2017,
            "norma_rashoda": 14.0,
            "tip_topliva": "АИ-92",
        },
    ]
    drivers = [
        {
            "fio": "Иванов Иван Иванович",
            "snils": "111-222-333 44",
            "vod_udostoverenie": "95 01 100001",
            "uchastok": "Участок 1",
        },
        {
            "fio": "Петров Пётр Петрович",
            "snils": "222-333-444 55",
            "vod_udostoverenie": "95 01 100002",
            "uchastok": "Участок 1",
        },
        {
            "fio": "Сидоров Сидор Сидорович",
            "snils": "333-444-555 66",
            "vod_udostoverenie": "95 02 100003",
            "uchastok": "Участок 2",
        },
        {
            "fio": "Каримов Ахмед Русланович",
            "snils": "444-555-666 77",
            "vod_udostoverenie": "95 02 100004",
            "uchastok": "Участок 2",
        },
        {
            "fio": "Магомадов Руслан Вахаевич",
            "snils": "555-666-777 88",
            "vod_udostoverenie": "95 03 100005",
            "uchastok": "Аргун",
        },
    ]
    norms = {item["gosnomer"]: item["norma_rashoda"] for item in vehicles}
    sections = {item["fio"]: item["uchastok"] for item in drivers}

    def trip(data, gosnomer, fio, odo0, odo1, fuel0, received, fuel1, nomer):
        return {
            "data": data,
            "gosnomer": gosnomer,
            "fio": fio,
            "odometr_nachalo": odo0,
            "odometr_konec": odo1,
            "toplivo_nachalo": fuel0,
            "toplivo_polucheno": received,
            "toplivo_konec": fuel1,
            "nomer": str(nomer),
            "putevoy_list_nomer": str(nomer),
            "uchastok": sections[fio],
        }

    def normal(data, gosnomer, fio, odo0, km, nomer, fuel0=40.0):
        norm_l = round(km * norms[gosnomer] / 100.0, 2)
        return trip(data, gosnomer, fio, odo0, odo0 + km, fuel0, norm_l, fuel0, nomer)

    trips = [
        normal("2026-09-01", "А123АА95", "Иванов Иван Иванович", 100000, 80, 1),
        normal("2026-09-01", "В456ВВ95", "Петров Пётр Петрович", 250000, 90, 2, fuel0=50),
        normal("2026-09-01", "С789СС95", "Сидоров Сидор Сидорович", 80000, 100, 1, fuel0=30),
        normal("2026-09-01", "Е012ЕЕ95", "Каримов Ахмед Русланович", 30000, 110, 2, fuel0=25),
        normal("2026-09-01", "К345КК95", "Магомадов Руслан Вахаевич", 120000, 70, 1, fuel0=35),
        # Норма на 100 км = 12 л, факт = 37 л, лишние 25 л по топливной карте.
        trip("2026-09-10", "А123АА95", "Иванов Иван Иванович", 100080, 100180, 40, 45, 48, 5),
        # Откат спидометра: конец меньше начала.
        trip("2026-09-15", "В456ВВ95", "Петров Пётр Петрович", 250400, 250100, 50, 10, 55, 5),
        trip("2026-09-17", "А123АА95", "Иванов Иван Иванович", 100180, 100260, 48, 9.6, 48, 6),
        normal("2026-09-17", "С789СС95", "Сидоров Сидор Сидорович", 80100, 100, 3, fuel0=30),
        normal("2026-09-17", "Е012ЕЕ95", "Каримов Ахмед Русланович", 30110, 110, 4, fuel0=25),
        normal("2026-09-17", "К345КК95", "Магомадов Руслан Вахаевич", 120070, 70, 2, fuel0=35),
    ]
    return vehicles, drivers, trips


def seed_training(conn: sqlite3.Connection) -> None:
    vehicles, drivers, trips = build_training()
    conn.execute("BEGIN")
    plate_ids = {}
    for item in vehicles:
        cur = conn.execute(
            """
            INSERT INTO tehnika (gosnomer, model, vin, god_vypuska, norma_rashoda, tip_topliva)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                item["gosnomer"],
                item["model"],
                item["vin"],
                item["god_vypuska"],
                item["norma_rashoda"],
                item["tip_topliva"],
            ),
        )
        plate_ids[item["gosnomer"]] = cur.lastrowid
    driver_ids = {}
    for item in drivers:
        cur = conn.execute(
            """
            INSERT INTO voditeli (fio, snils, vod_udostoverenie, uchastok)
            VALUES (?, ?, ?, ?)
            """,
            (item["fio"], item["snils"], item["vod_udostoverenie"], item["uchastok"]),
        )
        driver_ids[item["fio"]] = cur.lastrowid
    for item in trips:
        cur = conn.execute(
            """
            INSERT INTO putevye_listy (nomer, data, uchastok, teh_id, vod_id)
            VALUES (?, ?, ?, ?, ?)
            """,
            (
                item["nomer"],
                item["data"],
                item["uchastok"],
                plate_ids[item["gosnomer"]],
                driver_ids[item["fio"]],
            ),
        )
        conn.execute(
            """
            INSERT INTO zhurnal_gsm (
                data, teh_id, vod_id, odometr_nachalo, odometr_konec,
                toplivo_nachalo, toplivo_polucheno, toplivo_konec, putevoy_list_id
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                item["data"],
                plate_ids[item["gosnomer"]],
                driver_ids[item["fio"]],
                item["odometr_nachalo"],
                item["odometr_konec"],
                item["toplivo_nachalo"],
                item["toplivo_polucheno"],
                item["toplivo_konec"],
                cur.lastrowid,
            ),
        )
    conn.commit()


def clear_database(conn: sqlite3.Connection) -> None:
    conn.execute("DELETE FROM zhurnal_gsm")
    conn.execute("DELETE FROM putevye_listy")
    conn.execute("DELETE FROM voditeli")
    conn.execute("DELETE FROM tehnika")
    conn.commit()
    log_action("clear_database", "База очищена")


def list_tehnika(conn: sqlite3.Connection) -> list[dict]:
    rows = conn.execute(
        """
        SELECT id, gosnomer, model, vin, god_vypuska, norma_rashoda, tip_topliva
        FROM tehnika ORDER BY gosnomer
        """
    ).fetchall()
    return [dict(row) for row in rows]


def list_voditeli(conn: sqlite3.Connection) -> list[dict]:
    rows = conn.execute(
        """
        SELECT id, fio, snils, vod_udostoverenie, uchastok
        FROM voditeli ORDER BY fio
        """
    ).fetchall()
    return [dict(row) for row in rows]


def list_putevye(conn: sqlite3.Connection) -> list[dict]:
    rows = conn.execute(
        """
        SELECT p.id, p.nomer, p.data, p.uchastok, t.gosnomer, v.fio
        FROM putevye_listy p
        LEFT JOIN tehnika t ON t.id = p.teh_id
        LEFT JOIN voditeli v ON v.id = p.vod_id
        ORDER BY p.uchastok, p.data, p.nomer
        """
    ).fetchall()
    return [dict(row) for row in rows]


def list_journal(conn: sqlite3.Connection, year: int, month: int) -> list[dict]:
    start, end = month_bounds(year, month)
    rows = conn.execute(
        """
        SELECT z.id, z.data, t.gosnomer, v.fio,
               z.odometr_nachalo, z.odometr_konec,
               z.toplivo_nachalo, z.toplivo_polucheno, z.toplivo_konec,
               p.nomer AS nomer
        FROM zhurnal_gsm z
        LEFT JOIN tehnika t ON t.id = z.teh_id
        LEFT JOIN voditeli v ON v.id = z.vod_id
        LEFT JOIN putevye_listy p ON p.id = z.putevoy_list_id
        WHERE z.data >= ? AND z.data < ?
        ORDER BY z.data, t.gosnomer
        """,
        (start, end),
    ).fetchall()
    return [dict(row) for row in rows]


def find_tehnika_id(conn: sqlite3.Connection, plate: str) -> int | None:
    target = norm_plate(plate)
    if not target:
        return None
    for row in conn.execute("SELECT id, gosnomer FROM tehnika"):
        if norm_plate(row["gosnomer"]) == target:
            return int(row["id"])
    return None


def find_voditel_id(conn: sqlite3.Connection, fio: str) -> int | None:
    target = norm_key(fio)
    if not target:
        return None
    for row in conn.execute("SELECT id, fio FROM voditeli"):
        if norm_key(row["fio"]) == target:
            return int(row["id"])
    return None


def next_waybill_number(conn: sqlite3.Connection, uchastok: str) -> str:
    rows = conn.execute(
        "SELECT nomer FROM putevye_listy WHERE ifnull(uchastok, '') = ?",
        (uchastok or "",),
    ).fetchall()
    numbers = []
    for row in rows:
        text = str(row["nomer"]).strip()
        if text.isdigit():
            numbers.append(int(text))
    return str(max(numbers) + 1 if numbers else 1)


def save_tehnika(conn: sqlite3.Connection, row_id: int | None, data: dict) -> None:
    values = (
        data["gosnomer"].strip(),
        data.get("model") or "",
        data.get("vin") or "",
        data.get("god_vypuska"),
        data.get("norma_rashoda"),
        data.get("tip_topliva") or "",
    )
    if row_id is None:
        conn.execute(
            """
            INSERT INTO tehnika (gosnomer, model, vin, god_vypuska, norma_rashoda, tip_topliva)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            values,
        )
        log_action("add_tehnika", values[0])
    else:
        conn.execute(
            """
            UPDATE tehnika
            SET gosnomer = ?, model = ?, vin = ?, god_vypuska = ?, norma_rashoda = ?, tip_topliva = ?
            WHERE id = ?
            """,
            values + (row_id,),
        )
        log_action("edit_tehnika", values[0])
    conn.commit()


def delete_tehnika(conn: sqlite3.Connection, row_id: int) -> None:
    conn.execute("DELETE FROM tehnika WHERE id = ?", (row_id,))
    conn.commit()
    log_action("delete_tehnika", str(row_id))


def save_voditel(conn: sqlite3.Connection, row_id: int | None, data: dict) -> None:
    values = (
        data["fio"].strip(),
        data.get("snils") or "",
        data.get("vod_udostoverenie") or "",
        data.get("uchastok") or "",
    )
    if row_id is None:
        conn.execute(
            """
            INSERT INTO voditeli (fio, snils, vod_udostoverenie, uchastok)
            VALUES (?, ?, ?, ?)
            """,
            values,
        )
        log_action("add_voditel", values[0])
    else:
        conn.execute(
            """
            UPDATE voditeli
            SET fio = ?, snils = ?, vod_udostoverenie = ?, uchastok = ?
            WHERE id = ?
            """,
            values + (row_id,),
        )
        log_action("edit_voditel", values[0])
    conn.commit()


def delete_voditel(conn: sqlite3.Connection, row_id: int) -> None:
    conn.execute("DELETE FROM voditeli WHERE id = ?", (row_id,))
    conn.commit()
    log_action("delete_voditel", str(row_id))


def save_putevoy(conn: sqlite3.Connection, data: dict) -> None:
    conn.execute(
        """
        INSERT INTO putevye_listy (nomer, data, uchastok, teh_id, vod_id)
        VALUES (?, ?, ?, ?, ?)
        """,
        (
            str(data["nomer"]).strip(),
            data["data"],
            data.get("uchastok") or "",
            data["teh_id"],
            data["vod_id"],
        ),
    )
    conn.commit()
    log_action("add_putevoy", f"{data.get('uchastok')} № {data['nomer']}")


def upsert_tehnika_row(conn: sqlite3.Connection, data: dict) -> str:
    existing = find_tehnika_id(conn, data["gosnomer"])
    if existing is None:
        save_tehnika(conn, None, data)
        return "inserted"
    save_tehnika(conn, existing, data)
    return "updated"


def upsert_voditel_row(conn: sqlite3.Connection, data: dict) -> str:
    existing = find_voditel_id(conn, data["fio"])
    if existing is None:
        save_voditel(conn, None, data)
        return "inserted"
    save_voditel(conn, existing, data)
    return "updated"


def upsert_putevoy_row(conn: sqlite3.Connection, data: dict) -> str:
    row = conn.execute(
        """
        SELECT id FROM putevye_listy
        WHERE nomer = ? AND ifnull(uchastok, '') = ? AND data = ?
        """,
        (str(data["nomer"]).strip(), data.get("uchastok") or "", data["data"]),
    ).fetchone()
    if row is None:
        save_putevoy(conn, data)
        return "inserted"
    conn.execute(
        """
        UPDATE putevye_listy
        SET teh_id = ?, vod_id = ?
        WHERE id = ?
        """,
        (data["teh_id"], data["vod_id"], row["id"]),
    )
    conn.commit()
    return "updated"
