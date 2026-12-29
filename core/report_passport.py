# -*- coding: utf-8 -*-
"""«Паспорт отчёта» — отдельный DOCX рядом с готовым приложением.

Паспорт отвечает на вопросы «из чего сформирован отчёт» и «откуда и когда
попали данные»: приложение и период, путь к базе и резервным копиям, число
строк в использованных таблицах, журналы загрузок ``app_imports``,
``gsm_uploads`` и ``app_actions``, архив входящих файлов, проверки и
примечания. Документ рассчитан на новичка: у каждого раздела есть короткое
пояснение, даты выводятся как ``дд.мм.гггг чч:мм``.

Использование::

    from core.report_passport import write_passport

    passport = write_passport(
        r"results\\Приложение № 16 ноябрь 2026.xlsx",  # рядом появится ..._Паспорт.docx
        16,
        "Ежедневный отчёт о техническом состоянии транспортных средств",
        "ноябрь 2026",
        tables=[("gsm_waybills", 137), ("master_vehicles", 2)],
        checks=["Сверено с ежедневником ГСМ за ноябрь 2026."],
        notes=["Данные взяты из ежедневника ГСМ."],
    )

Правила:

* если ``out_path`` заканчивается на ``.docx`` — файл создаётся по этому пути;
  иначе расширение заменяется на ``_Паспорт.docx`` (``отчёт.xlsx`` →
  ``отчёт_Паспорт.docx``);
* ``conn`` — готовое соединение с SQLite (оно не закрывается и не изменяется);
  если ``conn`` не передан, база открывается только на чтение по
  ``source_path`` (по умолчанию :func:`core.db.db_path`);
* если файл базы не найден или не читается, паспорт всё равно формируется:
  в разделе «База данных» и в проверках будет явно указано, что база
  недоступна (``PassportError`` поднимается только на неверные аргументы и
  ошибку записи файла);
* «Кто сформировал» берётся из ``app_state`` (ключи ``report_user``,
  ``user``, ``current_user``, ``fio``, ``operator``, ``executor``,
  ``formed_by``, ``signed_by``); если ни одного не заполнено, строка не
  выводится — выдумывать автора паспорт не должен.

Требуется ``python-docx``; всё остальное — стандартная библиотека.
Python 3.8.
"""

from __future__ import annotations

import datetime
import os
import sqlite3
import urllib.parse
from typing import Any, Dict, List, Optional, Sequence, Tuple

from . import backup as core_backup
from . import db as core_db
from . import paths as core_paths

try:  # python-docx может отсутствовать в минимальной установке
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    _DOCX_IMPORT_ERROR = None  # type: Optional[BaseException]
except ImportError as _exc:  # pragma: no cover - зависит от окружения
    Document = None  # type: ignore[assignment]
    WD_TABLE_ALIGNMENT = None  # type: ignore[assignment]
    WD_ALIGN_PARAGRAPH = None  # type: ignore[assignment]
    OxmlElement = None  # type: ignore[assignment]
    qn = None  # type: ignore[assignment]
    Cm = Pt = RGBColor = None  # type: ignore[assignment]
    _DOCX_IMPORT_ERROR = _exc

__all__ = [
    "HEADER_TEXT",
    "PassportError",
    "TITLE_TEXT",
    "passport_path",
    "write_passport",
]


PROGRAM_NAME = "Учёт механика"
TITLE_TEXT = "Паспорт отчёта"
HEADER_TEXT = "Учёт механика · Паспорт отчёта"

INTRO_TEXT = (
    "Документ показывает, из каких данных сформирован отчёт, откуда и когда "
    "эти данные загружены и какие проверки выполнены. Паспорт сформирован "
    "автоматически и прикладывается к отчёту."
)

FONT_NAME = "Segoe UI"
BRAND_HEX = "1B5E45"
DARK_HEX = "143D2E"
MUTED_HEX = "5C564C"
TEXT_HEX = "262B29"
HEADER_FILL = "1B5E45"
KEY_FILL = "EAF2EE"
ZEBRA_FILL = "F3F8F6"
BORDER_HEX = "B9CFC6"
ALERT_HEX = "B3261E"

BRAND_COLOR = RGBColor(0x1B, 0x5E, 0x45)
DARK_COLOR = RGBColor(0x14, 0x3D, 0x2E)
MUTED_COLOR = RGBColor(0x5C, 0x56, 0x4C)
TEXT_COLOR = RGBColor(0x26, 0x2B, 0x29)
WHITE_COLOR = RGBColor(0xFF, 0xFF, 0xFF)
ALERT_COLOR = RGBColor(0xB3, 0x26, 0x1E)

#: Ширина текстовой области A4 при полях 1,8 см — таблицы вписываются в неё.
TABLE_WIDTH_CM = 17.0

#: Разделы «app_imports» и «gsm_uploads» показываются в пределах лимита.
IMPORTS_LIMIT = 50
GSM_LIMIT = 100
ACTIONS_LIMIT = 20
USED_FILES_LIMIT = 50
INBOX_FILES_LIMIT = 50

#: Расшифровка кодов вида файла (совпадает с ``core.inbox.KIND_OPTIONS``).
KIND_LABELS = {
    "auto": "Определить автоматически",
    "daily": "Ежедневник ГСМ",
    "repair_book": "Заказ-наряды (книга по авто)",
    "repair_register": "Наряды (реестр)",
    "routes": "Маршруты и километраж",
    "tachograph": "Смены тахографа",
    "glonass": "ГЛОНАСС",
    "report23": "Приложение № 23",
    "fuel_cards": "Топливные карты",
    "attachment": "Вложение / архив",
    "unknown": "Не распознано",
}

#: Ключи ``app_state``, из которых берётся имя сформировавшего паспорт.
USER_STATE_KEYS = (
    "report_user",
    "report_author",
    "formed_by",
    "user",
    "current_user",
    "fio",
    "operator",
    "executor",
    "signed_by",
)


class PassportError(Exception):
    """Не удалось сформировать или сохранить «Паспорт отчёта»."""


# ---------------------------------------------------------------------------
# Путь к документу
# ---------------------------------------------------------------------------


def passport_path(out_path):
    # type: (Any) -> str
    """Путь, по которому будет создан паспорт для ``out_path``.

    ``.docx`` используется как есть; у остальных путей расширение заменяется
    на ``_Паспорт.docx``: ``Приложение № 16.xlsx`` →
    ``Приложение № 16_Паспорт.docx``. Каталоги не создаются.
    """
    if out_path is None:
        raise PassportError("Не указан путь для сохранения паспорта.")
    try:
        raw = os.fspath(out_path)
    except TypeError:
        raise PassportError(
            "Неверный тип пути для сохранения паспорта: %r." % (out_path,)
        )
    if isinstance(raw, bytes):
        try:
            raw = raw.decode("utf-8")
        except UnicodeDecodeError:
            raise PassportError("Путь к паспорту должен быть строкой.")
    text = str(raw).strip()
    if not text:
        raise PassportError("Не указан путь для сохранения паспорта.")
    if text.endswith(("/", "\\")) or os.path.isdir(text):
        raise PassportError(
            "Указан каталог вместо пути к файлу паспорта: «%s»." % text
        )
    if text.lower().endswith(".docx"):
        return text
    root, _extension = os.path.splitext(text)
    if not root:
        root = text
    return root + "_Паспорт.docx"


def _prepare_target(out_path):
    # type: (Any) -> str
    """Итоговый абсолютный путь паспорта; при необходимости создаёт папку."""
    target = os.path.abspath(passport_path(out_path))
    folder = os.path.dirname(target)
    if folder and not os.path.isdir(folder):
        try:
            os.makedirs(folder)
        except OSError as exc:
            raise PassportError(
                "Не удалось создать папку для паспорта «%s»: %s" % (folder, exc)
            )
    return target


# ---------------------------------------------------------------------------
# Форматирование значений
# ---------------------------------------------------------------------------


def _clean(value):
    # type: (Any) -> str
    """Строка без переводов строк и лишних пробелов; ``None`` → ``""``."""
    if value is None:
        return ""
    return " ".join(str(value).split())


def _display(value, default="—"):
    # type: (Any, str) -> str
    text = _clean(value)
    return text if text else default


def _shorten(value, limit):
    # type: (Any, int) -> str
    text = _clean(value)
    if not text:
        return "—"
    if len(text) <= limit:
        return text
    return text[: max(1, limit - 1)].rstrip() + "…"


def _to_int(value):
    # type: (Any) -> Optional[int]
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value) if value.is_integer() else None
    if isinstance(value, str):
        text = value.strip().replace("\u00a0", " ").replace(" ", "")
        if not text:
            return None
        try:
            return int(text)
        except ValueError:
            return None
    return None


def _format_count(value):
    # type: (Any) -> str
    """Число строк с разделением разрядов пробелом: ``1 234``."""
    number = _to_int(value)
    if number is None:
        return _display(value)
    return "{:,}".format(number).replace(",", " ")


def _count_text(value):
    # type: (Any) -> str
    number = _to_int(value)
    if number is not None:
        return _format_count(number)
    return _display(value)


def _rows_word(number):
    # type: (int) -> str
    """«строка» / «строки» / «строк» для числа строк."""
    tail = abs(int(number)) % 100
    if 11 <= tail <= 19:
        return "строк"
    tail = tail % 10
    if tail == 1:
        return "строка"
    if 2 <= tail <= 4:
        return "строки"
    return "строк"


def _rows_phrase(value):
    # type: (Any) -> str
    """``2 строки`` / ``137 строк``; для нечислового — как есть."""
    number = _to_int(value)
    if number is None:
        return _display(value)
    return "%s %s" % (_format_count(number), _rows_word(number))


def _parse_datetime(value):
    # type: (Any) -> Optional[datetime.datetime]
    """Разбирает дату/время из ``datetime``, ``date`` или строки."""
    if isinstance(value, datetime.datetime):
        return value
    if isinstance(value, datetime.date):
        return datetime.datetime(value.year, value.month, value.day)
    if not isinstance(value, str):
        return None
    text = value.strip()
    if not text:
        return None
    candidate = text
    if candidate.endswith(("Z", "z")):
        candidate = candidate[:-1]
    try:
        return datetime.datetime.fromisoformat(candidate)
    except ValueError:
        pass
    for fmt in (
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
        "%d.%m.%Y",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%d",
    ):
        try:
            return datetime.datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def _format_moment(value, default="—"):
    # type: (Any, str) -> str
    """Дата в формате ``дд.мм.гггг чч:мм`` (для даты без времени — ``дд.мм.гггг``)."""
    if value is None:
        return default
    if isinstance(value, datetime.datetime):
        return value.strftime("%d.%m.%Y %H:%M")
    if isinstance(value, datetime.date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return default
        parsed = _parse_datetime(text)
        if parsed is None:
            return text
        if ":" not in text:
            return parsed.strftime("%d.%m.%Y")
        return parsed.strftime("%d.%m.%Y %H:%M")
    return _display(value, default)


def _moment_key(value):
    # type: (Any) -> datetime.datetime
    parsed = _parse_datetime(value)
    return parsed if parsed is not None else datetime.datetime.min


def _format_size_mb(size_bytes):
    # type: (Any) -> str
    if size_bytes is None:
        return "—"
    try:
        megabytes = float(size_bytes) / (1024.0 * 1024.0)
    except (TypeError, ValueError):
        return "—"
    return ("%.2f" % megabytes).replace(".", ",") + " МБ"


def _format_size_short(size_bytes):
    # type: (Any) -> str
    try:
        size = int(size_bytes)
    except (TypeError, ValueError):
        return "—"
    if size < 1024:
        return "%d байт" % size
    if size < 1024 * 1024:
        return ("%.1f" % (size / 1024.0)).replace(".", ",") + " КБ"
    return ("%.2f" % (size / (1024.0 * 1024.0))).replace(".", ",") + " МБ"


def _kind_display(kind):
    # type: (Any) -> str
    """Код вида файла с расшифровкой: ``daily — Ежедневник ГСМ``."""
    text = _clean(kind)
    if not text:
        return "—"
    label = KIND_LABELS.get(text.lower()) or KIND_LABELS.get(text)
    if label and label.lower() != text.lower():
        return "%s — %s" % (text, label)
    return text


def _join_problems(*problems):
    # type: (*Optional[str]) -> str
    seen = []  # type: List[str]
    for problem in problems:
        text = _clean(problem)
        if text and text not in seen:
            seen.append(text)
    return "; ".join(seen)


# ---------------------------------------------------------------------------
# Входные аргументы
# ---------------------------------------------------------------------------


def _require_text(value, message):
    # type: (Any, str) -> str
    text = _clean(value)
    if not text:
        raise PassportError(message)
    return text


def _appendix_label(value):
    # type: (Any) -> str
    if value is None:
        raise PassportError("Не указан номер приложения.")
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = _clean(value)
    if not text:
        raise PassportError("Не указан номер приложения.")
    if text.lower().startswith("приложение"):
        text = text[len("приложение"):].strip()
    if text.startswith("№"):
        text = text[1:].strip()
    if not text:
        raise PassportError("Не указан номер приложения.")
    return "№ " + text


def _resolve_generated_at(value):
    # type: (Any) -> datetime.datetime
    if value is None:
        return datetime.datetime.now()
    if isinstance(value, datetime.datetime):
        return value
    if isinstance(value, datetime.date):
        return datetime.datetime(value.year, value.month, value.day)
    if isinstance(value, str):
        parsed = _parse_datetime(value)
        if parsed is not None:
            return parsed
        raise PassportError(
            "Не удалось разобрать дату и время формирования: «%s»." % value
        )
    raise PassportError(
        "generated_at должен быть datetime, датой или строкой даты."
    )


def _as_items(value, split_lines=True):
    # type: (Any, bool) -> List[str]
    """Приводит ``checks``/``notes`` к списку строк."""
    if value is None:
        return []
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return []
        if split_lines and "\n" in text:
            return [line.strip() for line in text.splitlines() if line.strip()]
        return [text]
    if isinstance(value, (list, tuple)):
        result = []
        for item in value:
            text = _clean(item)
            if text:
                result.append(text)
        return result
    text = _clean(value)
    return [text] if text else []


def _first_value(mapping, keys):
    # type: (Dict[str, Any], Sequence[str]) -> Any
    for key in keys:
        if key in mapping and mapping[key] is not None:
            return mapping[key]
    return None


def _normalise_tables(tables):
    # type: (Any) -> Optional[List[Dict[str, Any]]]
    """``None`` — список не передан; иначе список ``{name, count, raw}``.

    ``count`` — числовое значение из отчёта (или ``None``, если его не было),
    ``raw`` — нечисловое значение для показа как есть.
    """
    if tables is None:
        return None
    pairs = []  # type: List[Tuple[Any, Any]]
    if isinstance(tables, dict):
        pairs = list(tables.items())
    elif isinstance(tables, str):
        pairs = [(tables, None)]
    elif isinstance(tables, (list, tuple)):
        for item in tables:
            if isinstance(item, dict):
                name = _first_value(
                    item, ("table", "name", "table_name", "таблица", "имя")
                )
                count = _first_value(
                    item, ("rows", "count", "rows_count", "rows_ok", "строк")
                )
                pairs.append((name, count))
            elif isinstance(item, (list, tuple)):
                if len(item) >= 2:
                    pairs.append((item[0], item[1]))
                elif len(item) == 1:
                    pairs.append((item[0], None))
                else:
                    pairs.append((None, None))
            else:
                pairs.append((item, None))
    else:
        raise PassportError(
            "tables должен быть списком пар «(таблица, строк)» или словарём."
        )
    entries = []
    for name, raw in pairs:
        name_text = _clean(name)
        if not name_text:
            continue
        count = _to_int(raw)
        raw_text = None
        if count is None and raw is not None:
            raw_text = _clean(raw)
            if not raw_text:
                raw_text = None
        entries.append({"name": name_text, "count": count, "raw": raw_text})
    return entries


def _normalise_files(files):
    # type: (Any) -> Optional[List[Dict[str, Any]]]
    """``None`` — взять из базы; иначе список записей о файлах."""
    if files is None:
        return None
    if isinstance(files, dict):
        items = [files]  # type: Sequence[Any]
    elif isinstance(files, (list, tuple)):
        items = list(files)
    elif isinstance(files, str):
        items = [files]
    else:
        raise PassportError(
            "files должен быть списком словарей с описанием файлов."
        )
    result = []
    for item in items:
        if not isinstance(item, dict) and hasattr(item, "keys"):
            try:  # например, sqlite3.Row из app_imports
                item = dict((key, item[key]) for key in item.keys())
            except Exception:  # noqa: BLE001
                pass
        if isinstance(item, dict):
            filename = _first_value(
                item, ("filename", "file", "name", "path", "файл", "имя")
            )
            kind = _first_value(item, ("kind", "type", "вид"))
            section = _first_value(item, ("section", "раздел"))
            rows = _first_value(
                item, ("rows_ok", "rows", "rows_count", "count", "строк")
            )
            created = _first_value(
                item,
                (
                    "created_at",
                    "uploaded_at",
                    "loaded_at",
                    "date",
                    "загружен",
                    "дата",
                ),
            )
            source = _first_value(item, ("source", "источник"))
        elif isinstance(item, (list, tuple)):
            values = list(item) + [None] * 6
            filename, kind, section, rows, created, source = values[:6]
        else:
            filename, kind, section, rows, created, source = (
                item,
                None,
                None,
                None,
                None,
                None,
            )
        result.append(
            {
                "filename": filename,
                "kind": kind,
                "section": section,
                "rows": rows,
                "created": created,
                "source": source,
            }
        )
    return result


# ---------------------------------------------------------------------------
# Чтение базы (только чтение; ошибки не роняют паспорт)
# ---------------------------------------------------------------------------


def _quote_ident(name):
    # type: (str) -> str
    return '"' + str(name).replace('"', '""') + '"'


def _connect_readonly(path):
    # type: (str) -> sqlite3.Connection
    """Открывает файл SQLite только на чтение с корректным экранированием URI."""
    absolute = os.path.abspath(str(path)).replace("\\", "/")
    uri = "file:%s?mode=ro" % urllib.parse.quote(absolute, safe="/:")
    conn = sqlite3.connect(uri, uri=True, timeout=5.0, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("SELECT name FROM sqlite_master LIMIT 1").fetchall()
    return conn


def _connection_path(conn):
    # type: (Any) -> str
    """Файл основной базы у соединения; пусто для ``:memory:``."""
    try:
        rows = conn.execute("PRAGMA database_list").fetchall()
    except Exception:  # noqa: BLE001 - соединение может быть закрыто или особым
        return ""
    for row in rows:
        try:
            name = row["name"]
            file_path = row["file"]
        except (TypeError, IndexError, KeyError):
            try:
                name, file_path = row[1], row[2]
            except (TypeError, IndexError, KeyError):
                continue
        if str(name) == "main":
            return str(file_path or "")
    return ""


def _resolve_display_path(source_path, conn):
    # type: (Any, Any) -> str
    if conn is not None:
        actual = _connection_path(conn)
        if actual:
            return os.path.abspath(actual)
        if source_path:
            return os.path.abspath(os.path.expanduser(str(source_path)))
        return ""
    if source_path:
        return os.path.abspath(os.path.expanduser(str(source_path)))
    return core_db.db_path()


def _open_database(source_path, conn):
    # type: (Any, Any) -> Tuple[Optional[sqlite3.Connection], str, Optional[sqlite3.Connection], Optional[str]]
    """Возвращает ``(соединение или None, путь, своё соединение, проблема)``."""
    if conn is not None:
        path = _resolve_display_path(source_path, conn)
        try:
            conn.execute("SELECT 1").fetchone()
        except Exception as exc:  # noqa: BLE001
            return (
                None,
                path,
                None,
                "не удалось открыть базу данных: %s" % exc,
            )
        return conn, path, None, None
    path = _resolve_display_path(source_path, None)
    if not path or not os.path.isfile(path):
        return None, path, None, "файл базы данных не найден"
    owned = None
    try:
        owned = _connect_readonly(path)
    except (sqlite3.Error, OSError) as exc:
        if owned is not None:
            try:
                owned.close()
            except Exception:  # noqa: BLE001
                pass
        return None, path, None, "не удалось открыть базу данных: %s" % exc
    return owned, path, owned, None


def _row_to_dict(row, names):
    # type: (Any, Sequence[str]) -> Dict[str, Any]
    if isinstance(row, sqlite3.Row):
        return dict((key, row[key]) for key in row.keys())
    if isinstance(row, dict):
        return dict(row)
    return dict(zip(names, row))


def _read_table(conn, table, limit=None):
    # type: (Optional[sqlite3.Connection], str, Optional[int]) -> Tuple[Optional[List[Dict[str, Any]]], Optional[str]]
    """Читает таблицу (свежие записи первыми). Возвращает ``(строки, проблема)``."""
    if conn is None:
        return None, "база данных недоступна"
    try:
        exists = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type IN ('table', 'view') "
            "AND name = ?",
            (table,),
        ).fetchone()
    except sqlite3.Error as exc:
        return None, "ошибка чтения базы данных: %s" % exc
    if exists is None:
        return None, "таблица %s отсутствует в базе" % table
    quoted = _quote_ident(table)
    attempts = []  # type: List[Tuple[str, Tuple[Any, ...]]]
    if limit:
        attempts.append(
            (
                "SELECT * FROM %s ORDER BY rowid DESC LIMIT ?" % quoted,
                (int(limit),),
            )
        )
    attempts.append(("SELECT * FROM %s" % quoted, ()))
    last_error = None  # type: Optional[sqlite3.Error]
    for sql, params in attempts:
        try:
            cursor = conn.execute(sql, params)
            names = [item[0] for item in (cursor.description or [])]
            fetched = cursor.fetchall()
        except sqlite3.Error as exc:
            last_error = exc
            continue
        rows = [_row_to_dict(raw, names) for raw in fetched]
        return rows, None
    return None, "ошибка чтения таблицы %s: %s" % (table, last_error)


def _read_state(conn):
    # type: (Optional[sqlite3.Connection]) -> Dict[str, Any]
    rows, _problem = _read_table(conn, "app_state")
    state = {}  # type: Dict[str, Any]
    for row in rows or []:
        key = row.get("key")
        if key is not None:
            state[str(key)] = row.get("value")
    return state


def _report_user(state):
    # type: (Dict[str, Any]) -> str
    for key in USER_STATE_KEYS:
        value = state.get(key)
        text = _clean(value)
        if text:
            return text
    return ""


def _actual_row_count(conn, name):
    # type: (Optional[sqlite3.Connection], str) -> Tuple[Optional[int], Optional[str]]
    if conn is None:
        return None, "база данных недоступна"
    try:
        exists = conn.execute(
            "SELECT 1 FROM sqlite_master WHERE type IN ('table', 'view') "
            "AND name = ?",
            (name,),
        ).fetchone()
    except sqlite3.Error as exc:
        return None, "ошибка чтения базы данных: %s" % exc
    if exists is None:
        return None, "не найдена в базе"
    try:
        row = conn.execute(
            "SELECT COUNT(*) FROM %s" % _quote_ident(name)
        ).fetchone()
    except sqlite3.Error as exc:
        return None, "ошибка подсчёта строк: %s" % exc
    try:
        return int(row[0] if row is not None else 0), None
    except (TypeError, ValueError, IndexError):
        return None, "не удалось получить количество строк"


# ---------------------------------------------------------------------------
# Сбор сведений
# ---------------------------------------------------------------------------


def _database_info(db_path):
    # type: (str) -> Dict[str, Any]
    info = {
        "path": db_path or "",
        "exists": False,
        "size": None,
        "mtime": None,
    }  # type: Dict[str, Any]
    if info["path"] and os.path.isfile(info["path"]):
        try:
            stat = os.stat(info["path"])
        except OSError:
            return info
        info["exists"] = True
        info["size"] = stat.st_size
        info["mtime"] = datetime.datetime.fromtimestamp(stat.st_mtime)
    return info


def _backup_info(conn, db_path):
    # type: (Optional[sqlite3.Connection], str) -> Dict[str, Any]
    """Папка резервных копий и даты последних авто-/дневной копий."""
    info = {
        "configured": False,
        "root": "",
        "last_auto": None,
        "last_daily": None,
        "problem": None,
    }  # type: Dict[str, Any]
    source = db_path or None
    try:
        config = core_backup.read_config(source_path=source, conn=conn)
    except Exception as exc:  # noqa: BLE001
        info["problem"] = "не удалось прочитать настройки копирования: %s" % exc
        config = {}
    try:
        root = core_backup.backup_root(source_path=source, conn=conn)
    except Exception:  # noqa: BLE001
        root = config.get("root") or core_paths.backup_dir()
    configured = bool(config.get("configured") and config.get("root"))
    info["configured"] = configured
    info["root"] = root or core_paths.backup_dir()
    if configured:
        try:
            status = core_backup.backup_status(conn=conn, source_path=source)
        except Exception as exc:  # noqa: BLE001
            info["problem"] = "не удалось определить дату копий: %s" % exc
        else:
            info["last_auto"] = status.get("last_auto")
            info["last_daily"] = status.get("last_daily")
    return info


def _files_from_db(imports_rows, gsm_rows, limit=USED_FILES_LIMIT):
    # type: (Optional[List[Dict[str, Any]]], Optional[List[Dict[str, Any]]], int) -> Tuple[List[Dict[str, Any]], int]
    """Собирает список использованных файлов из журналов загрузок базы."""
    entries = []  # type: List[Dict[str, Any]]
    for row in imports_rows or []:
        entries.append(
            {
                "filename": row.get("filename"),
                "kind": row.get("kind"),
                "section": row.get("section"),
                "rows": row.get("rows_ok"),
                "created": row.get("created_at"),
                "source": "app_imports",
            }
        )
    for row in gsm_rows or []:
        rows_value = row.get("waybill_count")
        if rows_value is None:
            rows_value = row.get("departure_count")
        entries.append(
            {
                "filename": row.get("filename"),
                "kind": row.get("kind") or "ГСМ",
                "section": (
                    "период %s" % _clean(row.get("period"))
                    if _clean(row.get("period"))
                    else "ГСМ"
                ),
                "rows": rows_value,
                "created": row.get("uploaded_at"),
                "source": "gsm_uploads",
            }
        )
    entries.sort(key=lambda item: _moment_key(item.get("created")), reverse=True)
    total = len(entries)
    return entries[:limit], total


def _file_row(entry):
    # type: (Dict[str, Any]) -> List[str]
    kind_text = _clean(entry.get("kind"))
    section_text = _clean(entry.get("section"))
    parts = []
    if kind_text:
        kind_text_display = _kind_display(kind_text)
        parts.append(kind_text_display)
        label = KIND_LABELS.get(kind_text.lower())
        # Не повторяем одно и то же: kind="daily", section="Ежедневник ГСМ".
        if section_text and section_text.lower() not in (
            kind_text.lower(),
            (label or "").lower(),
        ):
            parts.append(section_text)
    elif section_text:
        parts.append(section_text)
    detail = " · ".join(parts) if parts else "—"
    return [
        _display(entry.get("filename")),
        detail,
        _count_text(entry.get("rows")),
        _format_moment(entry.get("created")),
        _display(entry.get("source")),
    ]


def _import_rows(rows):
    # type: (List[Dict[str, Any]]) -> List[List[str]]
    return [
        [
            _display(row.get("filename")),
            _kind_display(row.get("kind")),
            _display(row.get("section")),
            _count_text(row.get("rows_ok")),
            _format_moment(row.get("created_at")),
        ]
        for row in rows
    ]


def _gsm_rows(rows):
    # type: (List[Dict[str, Any]]) -> List[List[str]]
    result = []
    for row in rows:
        counts = "%s / %s" % (
            _count_text(row.get("waybill_count")),
            _count_text(row.get("departure_count")),
        )
        result.append(
            [
                _display(row.get("filename")),
                _display(row.get("period")),
                _kind_display(row.get("kind")),
                counts,
                _format_moment(row.get("uploaded_at")),
            ]
        )
    return result


def _action_rows(rows):
    # type: (List[Dict[str, Any]]) -> List[List[str]]
    return [
        [
            _format_moment(row.get("created_at")),
            _display(row.get("user")),
            _display(row.get("action")),
            _display(row.get("section")),
            _shorten(row.get("target"), 80),
            _shorten(row.get("detail"), 400),
        ]
        for row in rows
    ]


def _display_path(path, root):
    # type: (str, str) -> str
    """Путь относительно корня программы, если он внутри корня."""
    try:
        relative = os.path.relpath(path, root)
    except ValueError:
        return path
    if relative.startswith("..") or os.path.isabs(relative):
        return path
    return relative


def _inbox_files():
    # type: () -> Tuple[Optional[List[Tuple[str, int, float]]], str]
    """Файлы из ``data/inbox/processed`` (свежие первыми); ``None`` — папки нет."""
    folder = os.path.join(core_paths.data_dir(), "inbox", "processed")
    if not os.path.isdir(folder):
        return None, folder
    found = []  # type: List[Tuple[str, int, float]]
    try:
        for base, dirs, names in os.walk(folder):
            dirs[:] = [name for name in dirs if not name.startswith(".")]
            for name in names:
                if name.startswith("."):
                    continue
                full = os.path.join(base, name)
                try:
                    stat = os.stat(full)
                except OSError:
                    continue
                if os.path.isfile(full):
                    found.append((full, stat.st_size, stat.st_mtime))
    except OSError:
        return [], folder
    found.sort(key=lambda item: item[2], reverse=True)
    return found, folder


def _inspect_tables(conn, table_entries):
    # type: (Optional[sqlite3.Connection], Optional[List[Dict[str, Any]]]) -> List[Dict[str, Any]]
    inspected = []
    for entry in table_entries or []:
        if conn is None:
            actual, problem = None, "база данных недоступна"
        else:
            actual, problem = _actual_row_count(conn, entry["name"])
        inspected.append(
            {
                "name": entry["name"],
                "count": entry["count"],
                "raw": entry["raw"],
                "actual": actual,
                "problem": problem,
            }
        )
    return inspected


def _table_display_rows(inspected):
    # type: (List[Dict[str, Any]]) -> List[List[str]]
    rows = []
    for item in inspected:
        if item["count"] is not None:
            shown = _format_count(item["count"])
        elif item["raw"] is not None:
            shown = _clean(item["raw"])
        elif item["actual"] is not None:
            shown = _format_count(item["actual"])
        else:
            shown = "—"
        rows.append([item["name"], shown])
    return rows


def _auto_checks(conn, db_problem, table_entries, inspected):
    # type: (Optional[sqlite3.Connection], Optional[str], Optional[List[Dict[str, Any]]], List[Dict[str, Any]]) -> List[Dict[str, Any]]
    """Автоматические проверки: целостность базы и число строк в таблицах."""
    checks = []  # type: List[Dict[str, Any]]

    def add(text, alert=False):
        # type: (str, bool) -> None
        checks.append({"text": text, "alert": bool(alert)})

    if conn is None:
        add(
            "Целостность базы данных: проверка не выполнена — %s."
            % (db_problem or "база данных недоступна"),
            True,
        )
        if table_entries is None:
            add(
                "Количество записей в использованных таблицах: список таблиц "
                "не передан — сверка не выполнялась."
            )
        elif not table_entries:
            add(
                "Количество записей в использованных таблицах: список таблиц "
                "пуст — сверка не выполнялась."
            )
        else:
            add(
                "Количество записей в использованных таблицах: проверить "
                "невозможно — база данных недоступна.",
                True,
            )
        return checks

    try:
        fetched = conn.execute("PRAGMA quick_check").fetchall()
    except sqlite3.Error as exc:
        add(
            "Целостность базы данных: проверка не выполнена — %s." % exc,
            True,
        )
    else:
        messages = []
        for row in fetched:
            try:
                value = row[0]
            except (IndexError, KeyError, TypeError):
                value = row
            text = _clean(value)
            if text:
                messages.append(text)
        if messages and all(item.lower() == "ok" for item in messages):
            add(
                "Целостность базы данных: проверка пройдена "
                "(PRAGMA quick_check = ok)."
            )
        else:
            add(
                "Целостность базы данных: ОБНАРУЖЕНА ОШИБКА — %s."
                % ("; ".join(messages) or "проверка не вернула результат"),
                True,
            )

    if table_entries is None:
        add(
            "Количество записей в использованных таблицах: список таблиц "
            "не передан — сверка не выполнялась."
        )
    elif not table_entries:
        add(
            "Количество записей в использованных таблицах: список таблиц "
            "пуст — сверка не выполнялась."
        )
    else:
        matched = 0
        mismatched = 0
        uncovered = 0
        for item in inspected:
            name = item["name"]
            actual = item["actual"]
            problem = item["problem"]
            raw_count = item["count"]
            raw_text = item["raw"]
            if actual is None:
                uncovered += 1
                if problem == "не найдена в базе":
                    add(
                        "Таблица «%s»: в базе не найдена — проверить "
                        "количество строк не удалось." % name,
                        True,
                    )
                else:
                    add(
                        "Таблица «%s»: не удалось посчитать строки (%s)."
                        % (name, problem or "неизвестная ошибка"),
                        True,
                    )
            elif raw_count is None and raw_text is None:
                uncovered += 1
                add(
                    "Таблица «%s»: в базе %s (в отчёте количество "
                    "не указано)." % (name, _rows_phrase(actual))
                )
            elif raw_count is None:
                uncovered += 1
                add(
                    "Таблица «%s»: в отчёте указано «%s», в базе %s — "
                    "сравнить нельзя." % (name, raw_text, _rows_phrase(actual)),
                    True,
                )
            elif raw_count == actual:
                matched += 1
                add(
                    "Таблица «%s»: %s — совпадает с данными отчёта."
                    % (name, _rows_phrase(actual))
                )
            else:
                mismatched += 1
                add(
                    "Таблица «%s»: в отчёте %s, в базе %s — "
                    "РАСХОЖДЕНИЕ."
                    % (
                        name,
                        _rows_phrase(raw_count),
                        _rows_phrase(actual),
                    ),
                    True,
                )
        add(
            "Проверка использованных таблиц: всего %d, совпало %d, "
            "расхождений %d, не сверено %d."
            % (len(inspected), matched, mismatched, uncovered),
            mismatched > 0,
        )
        if mismatched or uncovered:
            add(
                "ВНИМАНИЕ: обнаружены расхождения или непроверенные "
                "таблицы — отчёт мог быть сформирован по другим данным.",
                True,
            )
        else:
            add("Расхождений не обнаружено.")
    return checks


# ---------------------------------------------------------------------------
# Оформление DOCX
# ---------------------------------------------------------------------------


def _set_rfonts(rpr, name):
    # type: (Any, str) -> None
    """Прописывает шрифт во всех атрибутах и убирает ссылки на тему Word."""
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        if rfonts.get(qn(attr)) is not None:
            del rfonts.attrib[qn(attr)]
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), name)


def _set_run_font(
    run,
    size=None,
    bold=None,
    italic=None,
    color=None,
    name=FONT_NAME,
):
    # type: (Any, Any, Any, Any, Any, str) -> None
    run.font.name = name
    rpr = run._element.get_or_add_rPr()
    _set_rfonts(rpr, name)
    if size is not None:
        run.font.size = size
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if color is not None:
        run.font.color.rgb = color


def _configure_styles(doc):
    # type: (Any) -> None
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = TEXT_COLOR
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.08
    _set_rfonts(normal.element.get_or_add_rPr(), FONT_NAME)
    _set_style_language(normal, "ru-RU")
    for style_name, size, before, after in (
        ("Heading 1", 14, 14, 6),
        ("Heading 2", 11.5, 10, 4),
    ):
        style = doc.styles[style_name]
        style.font.name = FONT_NAME
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = BRAND_COLOR
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.keep_with_next = True
        _set_rfonts(style.element.get_or_add_rPr(), FONT_NAME)
    try:
        bullet = doc.styles["List Bullet"]
    except KeyError:  # pragma: no cover - в стандартном шаблоне стиль есть
        bullet = None
    if bullet is not None:
        bullet.font.name = FONT_NAME
        bullet.font.size = Pt(10.5)
        bullet.font.color.rgb = TEXT_COLOR
        bullet.paragraph_format.space_after = Pt(2)
        _set_rfonts(bullet.element.get_or_add_rPr(), FONT_NAME)


def _set_style_language(style, language="ru-RU"):
    # type: (Any, str) -> None
    """Русский язык проверки правописания для стиля (чтобы Word не подчёркивал)."""
    rpr = style.element.get_or_add_rPr()
    element = rpr.find(qn("w:lang"))
    if element is None:
        element = OxmlElement("w:lang")
        rpr.insert_element_before(
            element, "w:eastAsianLayout", "w:specVanish", "w:oMath"
        )
    element.set(qn("w:val"), language)
    element.set(qn("w:eastAsia"), language)


def _add_paragraph_border(paragraph, edge, color, size=6, space=2):
    # type: (Any, str, str, int, int) -> None
    ppr = paragraph._p.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        ppr.insert_element_before(
            pbdr,
            "w:shd",
            "w:tabs",
            "w:suppressAutoHyphens",
            "w:kinsoku",
            "w:wordWrap",
            "w:overflowPunct",
            "w:topLinePunct",
            "w:autoSpaceDE",
            "w:autoSpaceDN",
            "w:bidi",
            "w:adjustRightInd",
            "w:snapToGrid",
            "w:spacing",
            "w:ind",
            "w:contextualSpacing",
            "w:mirrorIndents",
            "w:suppressOverlap",
            "w:jc",
            "w:textDirection",
            "w:textAlignment",
            "w:textboxTightWrap",
            "w:outlineLvl",
            "w:divId",
            "w:cnfStyle",
            "w:rPr",
            "w:sectPr",
            "w:pPrChange",
        )
    element = OxmlElement("w:%s" % edge)
    element.set(qn("w:val"), "single")
    element.set(qn("w:sz"), str(size))
    element.set(qn("w:space"), str(space))
    element.set(qn("w:color"), color)
    pbdr.append(element)


def _append_field(paragraph, instruction, size=Pt(8.5), color=MUTED_COLOR):
    # type: (Any, str, Any, Any) -> None
    """Вставляет поле Word (``PAGE``/``NUMPAGES``) в абзац."""

    def make_run():
        # type: () -> Any
        run = paragraph.add_run()
        _set_run_font(run, size=size, color=color)
        return run._r

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    make_run().append(begin)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " %s " % instruction
    make_run().append(instr)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    make_run().append(separate)
    placeholder = OxmlElement("w:t")
    placeholder.text = "1"
    make_run().append(placeholder)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    make_run().append(end)


def _new_document(moment, appendix_label, title_text):
    # type: (datetime.datetime, str, str) -> Any
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.6)
    section.bottom_margin = Cm(1.6)
    section.left_margin = Cm(1.8)
    section.right_margin = Cm(1.8)
    section.header_distance = Cm(0.8)
    section.footer_distance = Cm(0.8)
    _configure_styles(doc)

    properties = doc.core_properties
    properties.title = "Паспорт отчёта — Приложение %s" % appendix_label
    properties.subject = title_text
    properties.author = PROGRAM_NAME
    properties.last_modified_by = PROGRAM_NAME
    properties.category = "Паспорт отчёта"
    properties.language = "ru-RU"
    properties.comments = (
        "Сформирован автоматически %s" % moment.strftime("%d.%m.%Y %H:%M")
    )

    header = section.header
    header_paragraph = header.paragraphs[0]
    header_paragraph.text = ""
    header_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    header_paragraph.paragraph_format.space_after = Pt(2)
    header_run = header_paragraph.add_run(HEADER_TEXT)
    _set_run_font(header_run, size=Pt(8.5), color=BRAND_COLOR)
    _add_paragraph_border(
        header_paragraph, "bottom", color=BRAND_HEX, size=6, space=3
    )

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.text = ""
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    label_run = footer_paragraph.add_run("Стр. ")
    _set_run_font(label_run, size=Pt(8.5), color=MUTED_COLOR)
    _append_field(footer_paragraph, "PAGE")
    of_run = footer_paragraph.add_run(" из ")
    _set_run_font(of_run, size=Pt(8.5), color=MUTED_COLOR)
    _append_field(footer_paragraph, "NUMPAGES")
    return doc


def _add_heading(doc, text, level):
    # type: (Any, str, int) -> Any
    paragraph = doc.add_paragraph(style="Heading %d" % int(level))
    size = Pt(14) if int(level) == 1 else Pt(11.5)
    run = paragraph.add_run(text)
    _set_run_font(run, size=size, bold=True, color=BRAND_COLOR)
    return paragraph


def _add_intro(doc, text, italic=False, color=MUTED_COLOR, space_after=4):
    # type: (Any, str, bool, Any, int) -> Any
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(space_after)
    run = paragraph.add_run(text)
    _set_run_font(run, size=Pt(10), italic=italic, color=color)
    return paragraph


def _add_small(doc, text):
    # type: (Any, str) -> Any
    return _add_intro(doc, text, italic=True, color=MUTED_COLOR, space_after=5)


def _add_bullets(doc, items, alerts=None):
    # type: (Any, Sequence[str], Optional[Sequence[bool]]) -> None
    for index, text in enumerate(items):
        alert = bool(alerts[index]) if alerts and index < len(alerts) else False
        try:
            paragraph = doc.add_paragraph(style="List Bullet")
            prefix = ""
        except KeyError:  # pragma: no cover - запасной вариант без стиля
            paragraph = doc.add_paragraph()
            prefix = "• "
        paragraph.paragraph_format.space_after = Pt(2)
        run = paragraph.add_run(prefix + str(text))
        _set_run_font(
            run,
            size=Pt(10.5),
            bold=True if alert else None,
            color=ALERT_COLOR if alert else None,
        )


def _shade_cell(cell, fill):
    # type: (Any, str) -> None
    tcpr = cell._tc.get_or_add_tcPr()
    shading = tcpr.find(qn("w:shd"))
    if shading is None:
        shading = OxmlElement("w:shd")
        tcpr.insert_element_before(
            shading,
            "w:noWrap",
            "w:tcMar",
            "w:textDirection",
            "w:tcFitText",
            "w:vAlign",
            "w:hideMark",
        )
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), fill)


def _fill_cell(
    cell,
    value,
    bold=False,
    color=None,
    size=Pt(10),
    align="left",
    fill=None,
):
    # type: (Any, Any, bool, Any, Any, str, Optional[str]) -> None
    cell.text = ""
    paragraph = cell.paragraphs[0]
    paragraph.paragraph_format.space_before = Pt(1)
    paragraph.paragraph_format.space_after = Pt(1)
    paragraph.paragraph_format.line_spacing = 1.0
    if align == "center":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = paragraph.add_run(_clean(value))
    _set_run_font(run, size=size, bold=bold, color=color)
    if fill:
        _shade_cell(cell, fill)


def _mark_row(row, header):
    # type: (Any, bool) -> None
    trpr = row._tr.get_or_add_trPr()
    trpr.append(OxmlElement("w:cantSplit"))
    if header:
        trpr.append(OxmlElement("w:tblHeader"))


def _set_table_width(table, total_cm):
    # type: (Any, float) -> None
    tblpr = table._tbl.tblPr
    width = tblpr.find(qn("w:tblW"))
    if width is None:
        width = OxmlElement("w:tblW")
        tblpr.insert_element_before(
            width,
            "w:jc",
            "w:tblCellSpacing",
            "w:tblInd",
            "w:tblBorders",
            "w:shd",
            "w:tblLayout",
            "w:tblCellMar",
            "w:tblLook",
            "w:tblCaption",
            "w:tblDescription",
        )
    width.set(qn("w:type"), "dxa")
    width.set(qn("w:w"), str(int(round(Cm(total_cm).twips))))


def _set_table_borders(table):
    # type: (Any) -> None
    tblpr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement("w:%s" % edge)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), BORDER_HEX)
        borders.append(element)
    tblpr.insert_element_before(
        borders,
        "w:shd",
        "w:tblLayout",
        "w:tblCellMar",
        "w:tblLook",
        "w:tblCaption",
        "w:tblDescription",
    )


def _set_table_cell_margins(table):
    # type: (Any) -> None
    tblpr = table._tbl.tblPr
    margins = OxmlElement("w:tblCellMar")
    for side, width in (("top", 40), ("left", 90), ("bottom", 40), ("right", 90)):
        element = OxmlElement("w:%s" % side)
        element.set(qn("w:w"), str(width))
        element.set(qn("w:type"), "dxa")
        margins.append(element)
    tblpr.insert_element_before(
        margins, "w:tblLook", "w:tblCaption", "w:tblDescription"
    )


def _add_table(doc, headers, rows, widths, aligns=None, key_value=False):
    # type: (Any, Optional[Sequence[str]], Sequence[Sequence[Any]], Sequence[float], Optional[Sequence[str]], bool) -> Any
    columns = len(widths)
    table = doc.add_table(rows=0, cols=columns)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_width(table, sum(widths))
    _set_table_borders(table)
    _set_table_cell_margins(table)
    for index, width in enumerate(widths):
        table.columns[index].width = Cm(width)
    if headers:
        header_row = table.add_row()
        _mark_row(header_row, header=True)
        for index, value in enumerate(headers):
            cell = header_row.cells[index]
            cell.width = Cm(widths[index])
            _fill_cell(
                cell,
                value,
                bold=True,
                color=WHITE_COLOR,
                align="center",
                fill=HEADER_FILL,
            )
    for row_index, values in enumerate(rows):
        row = table.add_row()
        _mark_row(row, header=False)
        for index in range(columns):
            value = values[index] if index < len(values) else ""
            cell = row.cells[index]
            cell.width = Cm(widths[index])
            align = aligns[index] if aligns and index < len(aligns) else "left"
            if key_value:
                if index == 0:
                    _fill_cell(
                        cell,
                        value,
                        bold=True,
                        color=DARK_COLOR,
                        align="left",
                        fill=KEY_FILL,
                    )
                else:
                    _fill_cell(cell, value, align="left")
            else:
                fill = ZEBRA_FILL if row_index % 2 == 1 else None
                _fill_cell(cell, value, align=align, fill=fill)
    return table


def _add_kv_table(doc, rows, widths=(5.2, 11.8)):
    # type: (Any, Sequence[Sequence[Any]], Sequence[float]) -> Any
    return _add_table(doc, None, rows, widths, key_value=True)


def _add_data_table(doc, headers, rows, widths, aligns=None):
    # type: (Any, Sequence[str], Sequence[Sequence[Any]], Sequence[float], Optional[Sequence[str]]) -> Any
    return _add_table(doc, headers, rows, widths, aligns=aligns)


# ---------------------------------------------------------------------------
# Сборка документа
# ---------------------------------------------------------------------------


def _database_block_rows(
    db_path, db_info, db_problem, backup_info
):
    # type: (str, Dict[str, Any], Optional[str], Dict[str, Any]) -> List[Tuple[str, str]]
    if db_path:
        path_text = db_path
    elif db_problem:
        path_text = "— (путь к базе данных не определён)"
    else:
        path_text = "— (база данных в памяти, файл на диске не используется)"
    rows = [("Путь к базе данных", path_text)]
    if db_info.get("exists"):
        rows.append(("Размер файла", _format_size_mb(db_info.get("size"))))
        rows.append(("Дата изменения", _format_moment(db_info.get("mtime"))))
    else:
        rows.append(("Размер файла", "—"))
        rows.append(("Дата изменения", "—"))
    if db_problem:
        rows.append(("Состояние", db_problem))
    elif not db_path:
        rows.append(("Состояние", "база данных в памяти"))

    root = _clean(backup_info.get("root")) or core_paths.backup_dir()
    configured = bool(backup_info.get("configured"))
    root_text = root
    if configured and not os.path.isdir(root):
        root_text += " (папка не найдена)"
    rows.append(("Папка резервных копий", root_text))
    problem = backup_info.get("problem")
    if configured:
        if problem:
            rows.append(("Последняя авто-копия", "не удалось определить: %s" % problem))
            rows.append(("Последняя дневная копия", "не удалось определить: %s" % problem))
        else:
            rows.append(
                (
                    "Последняя авто-копия",
                    _format_moment(
                        backup_info.get("last_auto"), default="ещё не создавалась"
                    ),
                )
            )
            rows.append(
                (
                    "Последняя дневная копия",
                    _format_moment(
                        backup_info.get("last_daily"),
                        default="ещё не создавалась",
                    ),
                )
            )
    else:
        rows.append(("Резервное копирование", "не настроено"))
    return rows


def _inbox_block(doc, inbox_files, inbox_folder, project_root):
    # type: (Any, Optional[List[Tuple[str, int, float]]], str, str) -> None
    if inbox_files is None:
        _add_small(
            doc,
            "Папка обработанных входящих файлов не найдена: %s. "
            "Если файлы не отправлялись через «Входящие», это нормально."
            % inbox_folder,
        )
        return
    if not inbox_files:
        _add_small(doc, "Папка обработанных входящих файлов пуста: %s." % inbox_folder)
        return
    shown = inbox_files[:INBOX_FILES_LIMIT]
    note = "Архив обработанных входящих файлов: %s." % inbox_folder
    if len(inbox_files) > len(shown):
        note += " Показаны последние %d из %d файлов." % (
            len(shown),
            len(inbox_files),
        )
    _add_intro(doc, note)
    rows = []
    for path, size, mtime in shown:
        rows.append(
            [
                _display_path(path, project_root),
                _format_size_short(size),
                datetime.datetime.fromtimestamp(mtime).strftime("%d.%m.%Y %H:%M"),
            ]
        )
    _add_data_table(
        doc,
        ["Файл", "Размер", "Изменён"],
        rows,
        widths=[10.4, 2.4, 4.2],
        aligns=["left", "center", "center"],
    )


def _build_document(facts, moment, appendix_label, title_text, period_text):
    # type: (Dict[str, Any], datetime.datetime, str, str, str) -> Any
    doc = _new_document(moment, appendix_label, title_text)

    # Заголовок и подзаголовок
    title_paragraph = doc.add_paragraph()
    title_paragraph.paragraph_format.space_before = Pt(0)
    title_paragraph.paragraph_format.space_after = Pt(2)
    title_paragraph.paragraph_format.keep_with_next = True
    title_run = title_paragraph.add_run(TITLE_TEXT)
    _set_run_font(title_run, size=Pt(20), bold=True, color=BRAND_COLOR)

    subtitle = "Приложение %s «%s» · %s" % (
        appendix_label,
        title_text,
        period_text,
    )
    subtitle_paragraph = doc.add_paragraph()
    subtitle_paragraph.paragraph_format.space_after = Pt(8)
    subtitle_run = subtitle_paragraph.add_run(subtitle)
    _set_run_font(subtitle_run, size=Pt(11), color=DARK_COLOR)
    _add_paragraph_border(
        subtitle_paragraph, "bottom", color=BRAND_HEX, size=8, space=4
    )
    _add_intro(doc, INTRO_TEXT, space_after=2)

    # 1. Отчёт
    _add_heading(doc, "1. Отчёт", 1)
    report_rows = [
        ("Приложение", "%s — %s" % (appendix_label, title_text)),
        ("Период", period_text),
        (
            "Дата и время формирования",
            moment.strftime("%d.%m.%Y %H:%M"),
        ),
    ]  # type: List[Tuple[str, str]]
    if facts["report_user"]:
        report_rows.append(("Сформировал", facts["report_user"]))
    _add_kv_table(doc, report_rows)

    # 2. База данных
    _add_heading(doc, "2. База данных", 1)
    _add_kv_table(
        doc,
        _database_block_rows(
            facts["db_path"],
            facts["db_info"],
            facts["db_problem"],
            facts["backup_info"],
        ),
        widths=(5.4, 11.6),
    )

    # 3. Использованные данные
    _add_heading(doc, "3. Использованные данные", 1)
    table_entries = facts["table_entries"]
    if table_entries is None:
        _add_intro(
            doc,
            "Список использованных таблиц не передан — состав данных в паспорте "
            "не зафиксирован.",
        )
        _add_data_table(
            doc,
            ["Таблица", "Строк"],
            [["—", "—"]],
            widths=[12.6, 4.4],
            aligns=["left", "center"],
        )
    elif not table_entries:
        _add_intro(doc, "Список использованных таблиц пуст.")
        _add_data_table(
            doc,
            ["Таблица", "Строк"],
            [["—", "—"]],
            widths=[12.6, 4.4],
            aligns=["left", "center"],
        )
    else:
        _add_intro(
            doc,
            "Таблицы базы данных, из которых взяты данные для отчёта. "
            "В колонке «Строк» — количество строк, переданное при формировании "
            "отчёта.",
        )
        _add_data_table(
            doc,
            ["Таблица", "Строк"],
            facts["table_rows"],
            widths=[12.6, 4.4],
            aligns=["left", "center"],
        )

    # 4. Откуда загружены данные
    _add_heading(doc, "4. Откуда загружены данные", 1)
    _add_intro(
        doc,
        "Здесь перечислено, откуда в базу попали данные для отчёта: файлы "
        "загрузок, действия в программе и архив входящих файлов. По этим "
        "записям можно проверить, что отчёт собран из нужных данных.",
    )

    _add_heading(doc, "4.1. Файлы, использованные в отчёте", 2)
    if facts["files_explicit"]:
        _add_intro(
            doc,
            "Файлы, использованные при формировании отчёта: имя файла, вид, "
            "число принятых строк и дата загрузки.",
        )
        if facts["file_rows"]:
            _add_data_table(
                doc,
                ["Файл", "Вид / раздел", "Строк", "Загружен", "Источник"],
                facts["file_rows"],
                widths=[5.4, 4.4, 1.4, 2.8, 3.0],
                aligns=["left", "left", "center", "center", "left"],
            )
            _add_small(doc, "Список передан при формировании отчёта.")
        else:
            _add_small(doc, "Файлы, использованные в отчёте, не указаны.")
    else:
        if facts["files_unavailable"]:
            _add_small(
                doc,
                "Сведения о загруженных файлах недоступны: %s."
                % facts["files_unavailable"],
            )
        elif not facts["file_rows"]:
            _add_small(doc, "В базе нет записей о загруженных файлах.")
        else:
            _add_intro(
                doc,
                "Файлы, использованные при формировании отчёта: имя файла, "
                "вид, число принятых строк и дата загрузки.",
            )
            _add_data_table(
                doc,
                ["Файл", "Вид / раздел", "Строк", "Загружен", "Источник"],
                facts["file_rows"],
                widths=[5.4, 4.4, 1.4, 2.8, 3.0],
                aligns=["left", "left", "center", "center", "left"],
            )
            note = (
                "Список составлен по журналам загрузок базы "
                "(app_imports, gsm_uploads)."
            )
            if facts["files_total"] > len(facts["file_rows"]):
                note += " Показаны последние %d из %d записей." % (
                    len(facts["file_rows"]),
                    facts["files_total"],
                )
            _add_small(doc, note)

    _add_heading(doc, "4.2. Журнал загрузок (app_imports)", 2)
    _add_intro(
        doc,
        "Файлы, принятые программой через входящие и загрузки. "
        "Показаны последние %d записей." % IMPORTS_LIMIT,
    )
    if facts["imports_problem"]:
        _add_small(
            doc,
            "Данные о загрузках недоступны: %s." % facts["imports_problem"],
        )
    elif not facts["import_rows"]:
        _add_small(doc, "Записей о загрузках нет.")
    else:
        _add_data_table(
            doc,
            ["Файл", "Вид", "Раздел", "Строк", "Загружен"],
            facts["import_rows"],
            widths=[5.0, 4.2, 2.8, 1.6, 3.4],
            aligns=["left", "left", "left", "center", "center"],
        )

    _add_heading(doc, "4.3. Загрузки журналов ГСМ (gsm_uploads)", 2)
    _add_intro(
        doc,
        "Ежедневники ГСМ и периоды, загруженные в базу. "
        "В колонке «ПЛ / выезды» — число путевых листов и выездов.",
    )
    if facts["gsm_problem"]:
        _add_small(
            doc,
            "Данные о загрузках ГСМ недоступны: %s." % facts["gsm_problem"],
        )
    elif not facts["gsm_rows"]:
        _add_small(doc, "Записей о загрузках ГСМ нет.")
    else:
        _add_data_table(
            doc,
            ["Файл", "Период", "Вид", "ПЛ / выезды", "Загружен"],
            facts["gsm_rows"],
            widths=[5.2, 1.8, 3.8, 2.6, 3.6],
            aligns=["left", "center", "left", "center", "center"],
        )

    _add_heading(doc, "4.4. Последние действия (app_actions)", 2)
    _add_intro(
        doc,
        "Последние %d действий в программе: когда, кто, что и над каким "
        "объектом выполнял." % ACTIONS_LIMIT,
    )
    if facts["actions_problem"]:
        _add_small(
            doc,
            "Журнал действий недоступен: %s." % facts["actions_problem"],
        )
    elif not facts["action_rows"]:
        _add_small(doc, "Действий в журнале нет.")
    else:
        _add_data_table(
            doc,
            [
                "Дата и время",
                "Пользователь",
                "Действие",
                "Раздел",
                "Объект",
                "Подробности",
            ],
            facts["action_rows"],
            widths=[2.6, 1.8, 3.4, 2.0, 2.8, 4.4],
            aligns=["center", "left", "left", "left", "left", "left"],
        )

    _add_heading(doc, "4.5. Входящие файлы (data/inbox/processed)", 2)
    _inbox_block(
        doc, facts["inbox_files"], facts["inbox_folder"], facts["project_root"]
    )

    # 5. Проверки
    _add_heading(doc, "5. Проверки", 1)
    _add_intro(
        doc,
        "Проверки помогают убедиться, что отчёт сформирован по целой базе "
        "и что количество строк совпадает с данными базы.",
    )
    _add_heading(doc, "5.1. Проверки при формировании отчёта", 2)
    if facts["user_checks"]:
        _add_bullets(doc, facts["user_checks"])
    else:
        _add_small(doc, "Проверки при формировании отчёта не переданы.")
    _add_heading(doc, "5.2. Автоматические проверки паспорта", 2)
    _add_bullets(
        doc,
        [item["text"] for item in facts["auto_checks"]],
        [item["alert"] for item in facts["auto_checks"]],
    )

    # 6. Примечания
    _add_heading(doc, "6. Примечания", 1)
    if facts["notes"]:
        _add_bullets(doc, facts["notes"])
    else:
        _add_small(doc, "Примечаний нет.")

    # Подпись внизу
    final_paragraph = doc.add_paragraph()
    final_paragraph.paragraph_format.space_before = Pt(16)
    final_paragraph.paragraph_format.space_after = Pt(0)
    _add_paragraph_border(
        final_paragraph, "top", color=BORDER_HEX, size=6, space=6
    )
    final_run = final_paragraph.add_run(
        "Паспорт сформирован автоматически программой «%s» %s"
        % (PROGRAM_NAME, moment.strftime("%d.%m.%Y %H:%M"))
    )
    _set_run_font(final_run, size=Pt(10), italic=True, color=BRAND_COLOR)
    return doc


# ---------------------------------------------------------------------------
# Публичная функция
# ---------------------------------------------------------------------------


def write_passport(
    out_path,
    appendix_no,
    title,
    period,
    generated_at=None,
    tables=None,
    files=None,
    checks=None,
    notes=None,
    source_path=None,
    conn=None,
):
    # type: (Any, Any, Any, Any, Any, Any, Any, Any, Any, Any, Any) -> str
    """Формирует «Паспорт отчёта» в DOCX и возвращает абсолютный путь к файлу.

    :param out_path: путь к .docx; если это .xlsx (или другой файл отчёта),
        расширение заменяется на ``_Паспорт.docx``;
    :param appendix_no: номер приложения (``16``, ``"16"``, ``"№ 16"``);
    :param title: название приложения;
    :param period: период отчёта (``"ноябрь 2026"``, ``"2026 год"``);
    :param generated_at: дата/время формирования; по умолчанию «сейчас»;
    :param tables: список ``(таблица, строк)`` или словарь
        ``{"таблица": строк}``; ``None`` — состав данных не передан;
    :param files: список словарей с ключами ``filename``, ``kind``/``section``,
        ``rows_ok``, ``created_at``, ``source``; ``None`` — взять из базы
        (``app_imports`` и ``gsm_uploads``);
    :param checks: проверки, выполненные при формировании отчёта
        (список строк или строка);
    :param notes: примечания (список строк или строка);
    :param source_path: путь к файлу SQLite; по умолчанию
        :func:`core.db.db_path`;
    :param conn: готовое соединение SQLite; если передано — используется оно
        (соединение не закрывается; паспорт ничего не записывает в базу).

    :raises PassportError: неверные аргументы, нет python-docx или не удалось
        сохранить файл. Недоступность базы данных ошибкой не считается:
        паспорт будет сформирован с явным предупреждением в разделе
        «База данных» и в проверках.
    """
    if Document is None:  # pragma: no cover - зависит от окружения
        raise PassportError(
            "Для формирования паспорта нужна библиотека python-docx "
            "(установите её через install_deps.py): %s" % _DOCX_IMPORT_ERROR
        )

    appendix_label = _appendix_label(appendix_no)
    title_text = _require_text(title, "Не указано название приложения.")
    period_text = _require_text(period, "Не указан период отчёта.")
    moment = _resolve_generated_at(generated_at)
    user_checks = _as_items(checks)
    notes_items = _as_items(notes)
    table_entries = _normalise_tables(tables)
    file_entries = _normalise_files(files)
    target = _prepare_target(out_path)

    work_conn, db_path, owned, db_problem = _open_database(source_path, conn)
    try:
        imports_rows, imports_problem = _read_table(
            work_conn, "app_imports", IMPORTS_LIMIT
        )
        gsm_rows, gsm_problem = _read_table(work_conn, "gsm_uploads", GSM_LIMIT)
        actions_rows, actions_problem = _read_table(
            work_conn, "app_actions", ACTIONS_LIMIT
        )
        state = _read_state(work_conn)
        inspected = _inspect_tables(work_conn, table_entries)
        auto_checks = _auto_checks(
            work_conn, db_problem, table_entries, inspected
        )

        if file_entries is not None:
            files_explicit = True
            file_rows = [_file_row(entry) for entry in file_entries]
            files_total = len(file_rows)
            files_unavailable = ""
        else:
            files_explicit = False
            if (
                imports_rows is None
                and gsm_rows is None
                and (imports_problem or gsm_problem)
            ):
                files_unavailable = _join_problems(
                    imports_problem, gsm_problem
                )
                file_rows = []
                files_total = 0
            else:
                used_files, files_total = _files_from_db(
                    imports_rows, gsm_rows
                )
                file_rows = [_file_row(entry) for entry in used_files]
                files_unavailable = ""

        inbox_files, inbox_folder = _inbox_files()
        facts = {
            "report_user": _report_user(state),
            "db_path": db_path,
            "db_info": _database_info(db_path),
            "db_problem": db_problem,
            "backup_info": _backup_info(work_conn, db_path),
            "table_entries": table_entries,
            "table_rows": _table_display_rows(inspected),
            "files_explicit": files_explicit,
            "file_rows": file_rows,
            "files_total": files_total,
            "files_unavailable": files_unavailable,
            "imports_problem": imports_problem,
            "import_rows": _import_rows(imports_rows or []),
            "gsm_problem": gsm_problem,
            "gsm_rows": _gsm_rows(gsm_rows or []),
            "actions_problem": actions_problem,
            "action_rows": _action_rows(actions_rows or []),
            "inbox_files": inbox_files,
            "inbox_folder": inbox_folder,
            "project_root": core_paths.project_root(),
            "user_checks": user_checks,
            "auto_checks": auto_checks,
            "notes": notes_items,
        }

        try:
            document = _build_document(
                facts, moment, appendix_label, title_text, period_text
            )
            document.save(target)
        except PassportError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise PassportError(
                "Не удалось сформировать паспорт «%s»: %s" % (target, exc)
            )
    finally:
        if owned is not None:
            try:
                owned.close()
            except Exception:  # noqa: BLE001
                pass
    return target
