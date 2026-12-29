# -*- coding: utf-8 -*-
"""Единая загрузка документа: распознать тип и разложить по таблицам.

Раньше в четырёх программах было 12 точек загрузки Excel (аудит,
`docs/conflicts.md`, раздел 3): девять кнопок, HTML-форма в веб-части A,
перетаскивание в D и автоподхват файла из папки. Пользователь выбирает файл
один раз, а программа сама решает, что это и какие таблицы наполнить.

Распознавание построено на реальных образцах из `sources/`, а не на догадках:

* журнал путевых листов проекта A — «номер путевого листа», «Дата выдачи
  путевых листов», «Государственный рег.знак»;
* журнал выхода и возврата проекта A — «Подразделение», «Инвентарный№»,
  «номер авто», «техническое состояние ТС»;
* ежедневник ГСМ проектов A и D — один формат, «Анализ учета расхода
  топлива» с листом на каждую машину (`A/samples/gsm-daily-july.xlsx` и
  `D_gsm_report/НОВЫЙ ГСМ ежедневный.xlsx` совпадают по разметке);
* плоский ежедневник проекта A — «Место», «№ путевого листа», «Табельный
  номер», «Пробег за день, км»;
* дневной журнал ГСМ проекта C — «Одометр нач», «Топливо получено»;
* путевые листы проекта C — «Номер ПЛ», «Участок»;
* справочник техники проекта C — «Модель», «VIN», «Норма расхода»;
* справочник водителей проекта C — «СНИЛС», «Водительское удостоверение»;
* справочник водителей проекта D (`водители.xlsx`) — госномер в столбце A,
  ФИО в столбце B;
* ежедневник спидометра проекта B — «Показания спидометра»;
* акт передачи и ввода в эксплуатацию — «АКТ передачи в производство»;
* приходный ордер склада — «ПРИХОДНЫЙ ОРДЕР».

Один документ может наполнить сразу несколько таблиц: ежедневник ГСМ даёт и
путевые листы, и выходы, и показания одометра, и дневной журнал, а путь к нему
сохраняется в ``app_state`` под ключом ``last_daily_file`` — чтобы вкладка
«Отчёты ГСМ» могла сразу собрать отчёты по тому же файлу.

Python 3.8. Для .xls/.xlsb используются xlrd/pyxlsb, если они установлены;
обычные .xlsx/.xlsm читаются стандартной библиотекой.
"""

import datetime
import os
import sqlite3
from typing import Any, Callable, Dict, List, Optional, Tuple

from . import actions as core_actions
from . import db as core_db
from . import log as core_log
from . import norm as core_norm
from . import paths as core_paths
from . import sync as core_sync
from . import validators as core_validators

__all__ = [
    "Detection",
    "ImportSummary",
    "KINDS",
    "LAST_DAILY_FILE_KEY",
    "детект_по_заголовкам",
    "detect",
    "detect_and_import",
    "excel_date",
    "register_importer",
    "sniff",
]


#: Ключ в ``app_state`` с путём к последнему загруженному ежедневнику ГСМ.
LAST_DAILY_FILE_KEY = "last_daily_file"

#: Сколько первых строк листа просматривать в поисках заголовков.
SCAN_ROWS = 30

#: Сколько листов книги просматривать (в ежедневнике проекта D лист на машину).
SCAN_SHEETS = 12


class _Kind(object):
    """Описание типа документа и того, куда он попадает."""

    __slots__ = ("code", "title", "required", "any_of", "markers", "targets", "max_columns")

    def __init__(self, code, title, required=(), any_of=(), markers=(), targets=(), max_columns=None):
        # type: (str, str, Tuple[str, ...], Tuple[str, ...], Tuple[str, ...], Tuple[str, ...], Optional[int]) -> None
        self.code = code
        self.title = title
        self.required = tuple(required)
        self.any_of = tuple(any_of)
        self.markers = tuple(markers)
        self.targets = tuple(targets)
        #: Ограничение на ширину шапки — отличает узкий справочник от журнала
        #: с теми же названиями столбцов.
        self.max_columns = max_columns


KINDS = (
    _Kind(
        "gsm_daily_analysis",
        "Ежедневник ГСМ (проекты A и D)",
        markers=("анализ учета расхода топлива", "анализ учёта расхода топлива"),
        targets=(
            "gsm_waybills",
            "gsm_departures",
            "tire_odometer_readings",
            "fleet_gsm_journal",
        ),
    ),
    _Kind(
        "gsm_daily_flat",
        "Ежедневник ГСМ, плоская таблица (проект A)",
        required=("место", "дата", "госномер"),
        any_of=("пробег за день, км", "табельный номер", "№ путевого листа"),
        targets=("gsm_waybills", "gsm_departures", "tire_odometer_readings"),
    ),
    _Kind(
        "waybill_journal",
        "Журнал выдачи путевых листов (проект A)",
        required=("номер путевого листа", "ф.и.о. водителя"),
        any_of=("дата выдачи путевых листов", "государственный рег.знак"),
        targets=("gsm_waybills",),
    ),
    _Kind(
        "departure_journal",
        "Журнал выхода и возврата (проект A)",
        required=("ф.и.о. водителя", "номер авто"),
        any_of=("инвентарный№", "инвентарный номер", "техническое состояние тс", "подразделение"),
        targets=("gsm_departures", "tire_odometer_readings"),
    ),
    _Kind(
        "fleet_gsm_journal",
        "Дневной журнал ГСМ (проект C)",
        required=("дата", "госномер", "фио"),
        any_of=("одометр нач", "одометр кон", "топливо получено"),
        targets=("fleet_gsm_journal", "tire_odometer_readings"),
    ),
    _Kind(
        "fleet_waybills",
        "Путевые листы (проект C)",
        # «Участок» обязателен: без него дневной журнал ГСМ, где тоже есть
        # номер ПЛ, дата и госномер, попадал бы ещё и в путевые листы.
        required=("номер пл", "дата", "госномер", "участок"),
        any_of=("фио",),
        targets=("fleet_waybills",),
    ),
    _Kind(
        "vehicles_reference",
        "Справочник техники (проект C)",
        required=("госномер", "модель"),
        any_of=("vin", "норма расхода", "тип топлива", "год выпуска"),
        targets=("master_vehicles",),
    ),
    _Kind(
        "drivers_reference",
        "Справочник водителей (проект C)",
        required=("фио",),
        any_of=("снилс", "водительское удостоверение"),
        targets=("master_drivers",),
    ),
    _Kind(
        "drivers_plate_map",
        "Справочник водителей по машинам (проект D, водители.xlsx)",
        required=("госномер", "фио водителя"),
        targets=("master_drivers", "master_vehicles"),
        max_columns=4,
    ),
    _Kind(
        "speedometer_daily",
        "Ежедневник спидометра (проект B)",
        required=("дата",),
        any_of=("показания спидометра", "спидометр", "одометр, км"),
        targets=("tire_odometer_readings",),
    ),
    _Kind(
        "handover_act",
        "Акт передачи и ввода в эксплуатацию (проект B)",
        markers=("акт передачи в производство", "вводе в эксплуатацию"),
        targets=("stock_inbox",),
    ),
    _Kind(
        "stock_incoming_order",
        "Приходный ордер на склад (проект B)",
        markers=("приходный ордер",),
        targets=("stock_inbox",),
    ),
    _Kind(
        "fuel_card_report",
        "Выписка по операциям топливных карт",
        required=("дата", "операция", "количество"),
        any_of=("услуга", "стоимость"),
        targets=("fuel_card_report",),
    ),
)

_KINDS_BY_CODE = dict((kind.code, kind) for kind in KINDS)

#: Типы, путь к которым нужен вкладке «Отчёты ГСМ».
_DAILY_CODES = ("gsm_daily_analysis", "gsm_daily_flat")

#: Импортёры, подключаемые прикладным слоем (обёртки вокруг кода A/B/C/D).
#: Ядро само проектов не импортирует — это требование R1.
_IMPORTERS = {}  # type: Dict[str, Callable[[sqlite3.Connection, str], Dict[str, int]]]


class Detection(object):
    """Результат распознавания: тип, уверенность и где найдены заголовки."""

    __slots__ = ("code", "title", "score", "sheet", "header_row", "matched", "targets")

    def __init__(self, code, title, score, sheet=None, header_row=None, matched=(), targets=()):
        # type: (str, str, float, Optional[str], Optional[int], Tuple[str, ...], Tuple[str, ...]) -> None
        self.code = code
        self.title = title
        self.score = float(score)
        self.sheet = sheet
        self.header_row = header_row
        self.matched = tuple(matched)
        self.targets = tuple(targets)

    def __repr__(self):  # pragma: no cover - для отладки
        return "<Detection %s %.2f>" % (self.code, self.score)


class ImportSummary(object):
    """Итог загрузки одного документа — основа для единственного диалога."""

    def __init__(self, path):
        # type: (str) -> None
        self.path = path
        self.detection = None  # type: Optional[Detection]
        self.candidates = []  # type: List[Detection]
        self.rows = {}  # type: Dict[str, int]
        self.warnings = []  # type: List[str]
        self.errors = []  # type: List[str]
        self.pending = []  # type: List[str]

    @property
    def ok(self):
        # type: () -> bool
        return not self.errors

    @property
    def total_rows(self):
        # type: () -> int
        return sum(self.rows.values())

    def as_text(self):
        # type: () -> str
        """Текст для итогового диалога — по-русски и без технических деталей."""
        lines = ["Файл: %s" % os.path.basename(self.path)]
        if self.detection is not None:
            lines.append("Распознан как: %s" % self.detection.title)
        else:
            lines.append("Тип документа не распознан.")
        if self.rows:
            lines.append("")
            lines.append("Загружено строк:")
            for table in sorted(self.rows):
                lines.append("    %s — %d" % (_table_title(table), self.rows[table]))
        for note in self.pending:
            lines.append("Отложено: %s" % note)
        for warning in self.warnings:
            lines.append("Предупреждение: %s" % warning)
        for error in self.errors:
            lines.append("Ошибка: %s" % error)
        return "\n".join(lines)


_TABLE_TITLES = {
    "master_vehicles": "справочник техники",
    "master_drivers": "справочник водителей",
    "master_sections": "участки",
    "gsm_waybills": "путевые листы (журнал ГСМ)",
    "gsm_departures": "выход и возврат",
    "fleet_waybills": "путевые листы",
    "fleet_gsm_journal": "дневной журнал ГСМ",
    "tire_odometer_readings": "показания одометра",
    "tire_tires": "шины",
    "tire_batteries": "аккумуляторы",
    "tire_equipment": "прочее оборудование",
    "stock_inbox": "склад — не размещено",
    "fuel_card_report": "операции по топливным картам",
}


def _table_title(table):
    # type: (str) -> str
    return _TABLE_TITLES.get(table, table)


def _logger():
    return core_log.get_logger("autoload")


def register_importer(code, func):
    # type: (str, Callable[[sqlite3.Connection, str], Dict[str, int]]) -> None
    """Подключает импортёр для типа документа.

    Так прикладной слой отдаёт ядру обёртки вокруг разборщиков проектов
    A, B, C и D, не заставляя ядро их импортировать.
    """
    if code not in _KINDS_BY_CODE:
        raise KeyError("Неизвестный тип документа «%s»." % code)
    _IMPORTERS[code] = func


def _norm_header(value):
    # type: (Any) -> str
    text = "" if value is None else str(value)
    text = text.replace("\u00a0", " ").replace("ё", "е").replace("Ё", "Е")
    text = " ".join(text.split()).strip().lower()
    return text


def _as_list(row):
    # type: (Dict[int, str]) -> List[str]
    """Строку-словарь ``{номер колонки: текст}`` — в позиционный список."""
    if not row:
        return []
    width = max(row)
    return [row.get(index, "") for index in range(1, width + 1)]


def _sheet_rows(path):
    # type: (str) -> List[Tuple[Optional[str], List[List[Any]]]]
    """Первые строки каждого листа книги (чтение без openpyxl).

    Листы приходится обходить все: в ежедневнике ГСМ проекта D на каждую
    машину свой лист, а шапка с «Анализ учета расхода топлива» — на первом.
    Разбор ячеек взят из :mod:`core.sync`, чтобы не держать два парсера.
    """
    import xml.etree.ElementTree as ET
    import zipfile

    suffix = os.path.splitext(str(path))[1].lower()
    if suffix == ".xls":
        return _sheet_rows_xls(path)
    if suffix == ".xlsb":
        return _sheet_rows_xlsb(path)

    result = []  # type: List[Tuple[Optional[str], List[List[Any]]]]
    try:
        with zipfile.ZipFile(path, "r") as zbook:
            shared = core_sync._load_shared_strings(zbook)
            names = _sheet_names(zbook)
            for sheet_name, sheet_path in names[:SCAN_SHEETS]:
                try:
                    root = ET.fromstring(zbook.read(sheet_path))
                except (KeyError, ET.ParseError):
                    continue
                rows = []  # type: List[List[Any]]
                for row in root.iter(core_sync._NS_MAIN + "row"):
                    number = int(row.get("r") or "0")
                    if number > SCAN_ROWS:
                        continue
                    cells = {}  # type: Dict[int, str]
                    for cell in row.findall(core_sync._NS_MAIN + "c"):
                        ref = cell.get("r") or ""
                        if not ref:
                            continue
                        letters, _unused = core_sync._xlsx_col_row(ref)
                        cells[core_sync._xlsx_col_index(letters)] = core_sync._cell_value(
                            cell, shared
                        ).strip()
                    while len(rows) < number - 1:
                        rows.append([])
                    rows.append(_as_list(cells))
                result.append((sheet_name, rows))
    except (OSError, zipfile.BadZipFile) as exc:
        _logger().warning("Не удалось прочитать книгу %s: %s", path, exc)
        return []
    return result


def _sheet_rows_xls(path):
    # type: (str) -> List[Tuple[Optional[str], List[List[Any]]]]
    try:
        import xlrd
    except ImportError:
        return []
    try:
        book = xlrd.open_workbook(str(path))
    except Exception:
        return []
    result = []
    for sheet in book.sheets()[:SCAN_SHEETS]:
        rows = []
        for row_number in range(min(sheet.nrows, SCAN_ROWS)):
            rows.append(
                [
                    sheet.cell_value(row_number, column)
                    for column in range(sheet.ncols)
                ]
            )
        result.append((sheet.name, rows))
    return result


def _sheet_rows_xlsb(path):
    # type: (str) -> List[Tuple[Optional[str], List[List[Any]]]]
    try:
        from pyxlsb import open_workbook
    except ImportError:
        return []
    result = []
    try:
        with open_workbook(str(path)) as book:
            for sheet_name in list(book.sheets)[:SCAN_SHEETS]:
                with book.get_sheet(sheet_name) as sheet:
                    rows = []
                    for index, row in enumerate(sheet.rows()):
                        if index >= SCAN_ROWS:
                            break
                        rows.append([cell.v for cell in row])
                    result.append((sheet_name, rows))
    except Exception:
        return []
    return result


def _sheet_names(zbook):
    # type: (Any) -> List[Tuple[str, str]]
    """Пары «имя листа → путь внутри книги» в порядке из книги."""
    import xml.etree.ElementTree as ET

    try:
        workbook = ET.fromstring(zbook.read("xl/workbook.xml"))
        rels = ET.fromstring(zbook.read("xl/_rels/workbook.xml.rels"))
    except (KeyError, ET.ParseError):
        return [("", "xl/worksheets/sheet1.xml")]
    targets = {}
    for rel in rels:
        targets[rel.get("Id")] = (rel.get("Target") or "").lstrip("/")
    result = []
    for sheet in workbook.findall(core_sync._NS_MAIN + "sheets/" + core_sync._NS_MAIN + "sheet"):
        rid = sheet.get(core_sync._NS_OFFICE_REL + "id")
        target = targets.get(rid, "worksheets/sheet1.xml")
        if not target.startswith("xl/"):
            target = "xl/" + target
        result.append((sheet.get("name") or "", target))
    return result or [("", "xl/worksheets/sheet1.xml")]


def sniff(path):
    # type: (str) -> List[Detection]
    """Все подходящие типы документа, сильные первыми."""
    sheets = _sheet_rows(path)
    found = {}  # type: Dict[str, Detection]
    for sheet_name, rows in sheets:
        flat = " | ".join(
            _norm_header(cell) for row in rows for cell in row if str(cell or "").strip()
        )
        for kind in KINDS:
            detection = _match_kind(kind, sheet_name, rows, flat)
            if detection is None:
                continue
            previous = found.get(kind.code)
            if previous is None or detection.score > previous.score:
                found[kind.code] = detection
    result = sorted(found.values(), key=lambda item: -item.score)
    return result


def _match_kind(kind, sheet_name, rows, flat):
    # type: (_Kind, Optional[str], List[List[Any]], str) -> Optional[Detection]
    if kind.markers:
        for marker in kind.markers:
            if marker in flat:
                return Detection(
                    kind.code, kind.title, 1.0, sheet_name, None, (marker,), kind.targets
                )
        if not kind.required:
            return None
    if not kind.required:
        return None
    for index, row in enumerate(rows, 1):
        headers = [_norm_header(cell) for cell in row if str(cell or "").strip()]
        if not headers:
            continue
        if kind.max_columns is not None and len(headers) > kind.max_columns:
            continue
        matched_required = tuple(
            name for name in kind.required if _header_present(name, headers)
        )
        if len(matched_required) != len(kind.required):
            continue
        matched_any = tuple(name for name in kind.any_of if _header_present(name, headers))
        if kind.any_of and not matched_any:
            continue
        score = 0.6 + 0.4 * (len(matched_any) / float(len(kind.any_of) or 1))
        return Detection(
            kind.code,
            kind.title,
            score,
            sheet_name,
            index,
            matched_required + matched_any,
            kind.targets,
        )
    return None


def _header_present(name, headers):
    # type: (str, List[str]) -> bool
    needle = _norm_header(name)
    for header in headers:
        if header == needle or header.startswith(needle) or needle in header:
            return True
    return False


def detect(path):
    # type: (str) -> Optional[Detection]
    """Наиболее вероятный тип документа или None."""
    candidates = sniff(path)
    return candidates[0] if candidates else None


def excel_date(value):
    # type: (Any) -> Optional[str]
    """Дата из ячейки Excel в вид ``ГГГГ-ММ-ДД``.

    В образцах даты лежат серийными числами (``46266``), поэтому просто
    приводить к строке нельзя — в путевом листе появится «46266» вместо даты.
    """
    if value is None or str(value).strip() == "":
        return None
    text = str(value).strip()
    try:
        serial = float(text.replace(",", "."))
    except ValueError:
        for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y", "%Y/%m/%d"):
            try:
                return datetime.datetime.strptime(text[:10], fmt).strftime("%Y-%m-%d")
            except ValueError:
                continue
        return None
    if serial < 1 or serial > 2958465:  # 1900-01-01 .. 9999-12-31
        return None
    # В Excel есть несуществующее 29.02.1900, поэтому база — 1899-12-30.
    base = datetime.date(1899, 12, 30)
    return (base + datetime.timedelta(days=int(serial))).strftime("%Y-%m-%d")


def detect_and_import(conn, path, importers=None):
    # type: (sqlite3.Connection, str, Optional[Dict[str, Callable]]) -> ImportSummary
    """Распознаёт документ и наполняет все подходящие таблицы.

    Возвращает один итог для единственного диалога. Ошибка в одном типе не
    мешает загрузить остальное: пользователю важнее получить данные и список
    замечаний, чем откат всего документа.
    """
    summary = ImportSummary(path)
    try:
        safe_path = core_validators.check_input_file(path)
    except core_validators.ValidationError as exc:
        summary.errors.append(str(exc))
        return summary
    except core_paths.PathError as exc:
        summary.errors.append(str(exc))
        return summary

    summary.candidates = sniff(safe_path)
    if not summary.candidates:
        summary.errors.append(
            "Не удалось определить тип документа. Проверьте, что это одна из "
            "рабочих форм: ежедневник ГСМ, журнал путевых листов, журнал выхода "
            "и возврата, справочник техники или водителей, акт передачи."
        )
        core_actions.log_action(
            conn, "загрузка документа", target=os.path.basename(safe_path), ok=False,
            detail="тип не распознан",
        )
        return summary

    summary.detection = summary.candidates[0]
    registry = dict(_IMPORTERS)
    if importers:
        registry.update(importers)

    for detection in summary.candidates:
        if detection.score < 0.6:
            continue
        handler = registry.get(detection.code) or _BUILTIN.get(detection.code)
        if handler is None:
            summary.pending.append(
                "%s — разбор этого формата подключается отдельным адаптером."
                % detection.title
            )
            continue
        try:
            counts = handler(conn, safe_path)
        except Exception as exc:  # noqa: BLE001 - одна форма не должна ронять загрузку
            _logger().exception("Ошибка загрузки %s из %s", detection.code, safe_path)
            summary.errors.append("%s: %s" % (detection.title, exc))
            continue
        for table, count in (counts or {}).items():
            summary.rows[table] = summary.rows.get(table, 0) + int(count)

    if any(detection.code in _DAILY_CODES for detection in summary.candidates):
        core_db.set_state(conn, LAST_DAILY_FILE_KEY, safe_path)

    core_actions.log_action(
        conn,
        "загрузка документа",
        target=os.path.basename(safe_path),
        detail="%s; строк: %d" % (summary.detection.title, summary.total_rows),
        ok=summary.ok,
    )
    conn.commit()
    return summary


# --- встроенные импортёры простых табличных форм ----------------------------
#
# Это формы с плоской шапкой, которые читаются средствами ядра и пишутся прямо
# в новую схему. Сложные книги (ежедневник ГСМ проектов A и D, ежедневник
# спидометра B, акт передачи) разбирают адаптеры вокруг оригинального кода —
# переписывать те разборщики нельзя (правило R1).


def _headers_map(rows, header_row):
    # type: (List[List[Any]], int) -> Dict[str, int]
    row = rows[header_row - 1]
    result = {}
    for index, cell in enumerate(row):
        name = _norm_header(cell)
        if name and name not in result:
            result[name] = index
    return result


def _column(headers, *names):
    # type: (Dict[str, int], *str) -> Optional[int]
    for name in names:
        needle = _norm_header(name)
        if needle in headers:
            return headers[needle]
        for header, index in headers.items():
            if header.startswith(needle) or needle in header:
                return index
    return None


def _cell(row, index):
    # type: (List[Any], Optional[int]) -> str
    if index is None or index >= len(row):
        return ""
    value = row[index]
    return "" if value is None else str(value).strip()


def _read_table(path, detection_code):
    # type: (str, str) -> Tuple[Dict[str, int], List[List[Any]]]
    sheets = _sheet_rows(path)
    rows = sheets[0][1] if sheets else []
    detection = None
    for candidate in sniff(path):
        if candidate.code == detection_code:
            detection = candidate
            break
    header_row = (detection.header_row if detection and detection.header_row else 1)
    return _headers_map(rows, header_row), rows[header_row:]


def _import_vehicles_reference(conn, path):
    # type: (sqlite3.Connection, str) -> Dict[str, int]
    headers, body = _read_table(path, "vehicles_reference")
    col_plate = _column(headers, "госномер")
    col_model = _column(headers, "модель", "марка")
    col_vin = _column(headers, "vin")
    col_year = _column(headers, "год выпуска")
    col_norm = _column(headers, "норма расхода")
    col_fuel = _column(headers, "тип топлива")
    count = 0
    for row in body:
        plate = _cell(row, col_plate)
        if not plate:
            continue
        key = core_norm.normalize_plate(plate)
        if not key:
            continue
        year = _cell(row, col_year)
        fuel_norm = _cell(row, col_norm).replace(",", ".")
        conn.execute(
            "INSERT INTO master_vehicles (plate, plate_key, brand_model, vin, year, fuel_norm, fuel_type) "
            "VALUES (?, ?, ?, ?, ?, ?, ?) "
            "ON CONFLICT(plate_key) DO UPDATE SET "
            "  plate = excluded.plate,"
            "  brand_model = CASE WHEN excluded.brand_model <> '' THEN excluded.brand_model ELSE master_vehicles.brand_model END,"
            "  vin = CASE WHEN excluded.vin <> '' THEN excluded.vin ELSE master_vehicles.vin END,"
            "  year = COALESCE(excluded.year, master_vehicles.year),"
            "  fuel_norm = COALESCE(excluded.fuel_norm, master_vehicles.fuel_norm),"
            "  fuel_type = CASE WHEN excluded.fuel_type <> '' THEN excluded.fuel_type ELSE master_vehicles.fuel_type END,"
            "  updated_at = datetime('now')",
            (
                plate,
                key,
                _cell(row, col_model),
                _cell(row, col_vin),
                int(year) if year.isdigit() else None,
                float(fuel_norm) if _is_number(fuel_norm) else None,
                _cell(row, col_fuel),
            ),
        )
        count += 1
    return {"master_vehicles": count}


def _is_number(text):
    # type: (str) -> bool
    try:
        float(text)
        return True
    except (TypeError, ValueError):
        return False


def _import_drivers_reference(conn, path):
    # type: (sqlite3.Connection, str) -> Dict[str, int]
    headers, body = _read_table(path, "drivers_reference")
    col_name = _column(headers, "фио")
    col_snils = _column(headers, "снилс")
    col_license = _column(headers, "водительское удостоверение")
    col_section = _column(headers, "участок")
    count = 0
    for row in body:
        name = _cell(row, col_name)
        if not name:
            continue
        name_key = core_norm.normalize_name(name)
        if not name_key:
            continue
        section = _cell(row, col_section)
        snils = _cell(row, col_snils)
        conn.execute(
            "INSERT INTO master_drivers (name, name_key, snils, snils_key, license_no, section, section_key) "
            "VALUES (?, ?, ?, ?, ?, ?, ?) "
            "ON CONFLICT(name_key, section_key) DO UPDATE SET "
            "  name = excluded.name,"
            "  snils = CASE WHEN excluded.snils <> '' THEN excluded.snils ELSE master_drivers.snils END,"
            "  snils_key = CASE WHEN excluded.snils_key <> '' THEN excluded.snils_key ELSE master_drivers.snils_key END,"
            "  license_no = CASE WHEN excluded.license_no <> '' THEN excluded.license_no ELSE master_drivers.license_no END,"
            "  updated_at = datetime('now')",
            (
                name,
                name_key,
                snils,
                core_norm.normalize_snils(snils),
                _cell(row, col_license),
                section,
                core_norm.normalize_section(section),
            ),
        )
        count += 1
    return {"master_drivers": count}


def _import_drivers_plate_map(conn, path):
    # type: (sqlite3.Connection, str) -> Dict[str, int]
    """``водители.xlsx`` проекта D: столбец A — госномер, столбец B — ФИО."""
    headers, body = _read_table(path, "drivers_plate_map")
    col_plate = _column(headers, "госномер")
    col_name = _column(headers, "фио водителя", "фио")
    drivers = 0
    vehicles = 0
    for row in body:
        plate = _cell(row, col_plate if col_plate is not None else 0)
        name = _cell(row, col_name if col_name is not None else 1)
        plate_key = core_norm.normalize_plate(plate)
        name_key = core_norm.normalize_name(name)
        if plate_key:
            conn.execute(
                "INSERT INTO master_vehicles (plate, plate_key) VALUES (?, ?) "
                "ON CONFLICT(plate_key) DO UPDATE SET plate = excluded.plate, "
                "updated_at = datetime('now')",
                (plate, plate_key),
            )
            vehicles += 1
        if name_key:
            conn.execute(
                "INSERT INTO master_drivers (name, name_key) VALUES (?, ?) "
                "ON CONFLICT(name_key, section_key) DO UPDATE SET "
                "name = excluded.name, updated_at = datetime('now')",
                (name, name_key),
            )
            drivers += 1
    return {"master_drivers": drivers, "master_vehicles": vehicles}


def _vehicle_id(conn, plate):
    # type: (sqlite3.Connection, str) -> Optional[int]
    key = core_norm.normalize_plate(plate)
    if not key:
        return None
    row = conn.execute(
        "SELECT id FROM master_vehicles WHERE plate_key = ?", (key,)
    ).fetchone()
    if row is not None:
        return int(row[0])
    cursor = conn.execute(
        "INSERT INTO master_vehicles (plate, plate_key) VALUES (?, ?)", (plate, key)
    )
    return int(cursor.lastrowid)


def _driver_id(conn, name, section=""):
    # type: (sqlite3.Connection, str, str) -> Optional[int]
    name_key = core_norm.normalize_name(name)
    if not name_key:
        return None
    section_key = core_norm.normalize_section(section)
    row = conn.execute(
        "SELECT id FROM master_drivers WHERE name_key = ? AND section_key = ?",
        (name_key, section_key),
    ).fetchone()
    if row is not None:
        return int(row[0])
    row = conn.execute(
        "SELECT id FROM master_drivers WHERE name_key = ? ORDER BY id LIMIT 1", (name_key,)
    ).fetchone()
    if row is not None:
        return int(row[0])
    cursor = conn.execute(
        "INSERT INTO master_drivers (name, name_key, section, section_key) VALUES (?, ?, ?, ?)",
        (name, name_key, section, section_key),
    )
    return int(cursor.lastrowid)


def _import_fleet_waybills(conn, path):
    # type: (sqlite3.Connection, str) -> Dict[str, int]
    headers, body = _read_table(path, "fleet_waybills")
    col_number = _column(headers, "номер пл")
    col_date = _column(headers, "дата")
    col_section = _column(headers, "участок")
    col_plate = _column(headers, "госномер")
    col_name = _column(headers, "фио")
    count = 0
    for row in body:
        number = _cell(row, col_number)
        date = excel_date(_cell(row, col_date))
        if not number or not date:
            continue
        section = _cell(row, col_section)
        conn.execute(
            "INSERT INTO fleet_waybills (nomer, data, uchastok, teh_id, vod_id) "
            "VALUES (?, ?, ?, ?, ?) "
            "ON CONFLICT(nomer, uchastok, data) DO UPDATE SET "
            "  teh_id = COALESCE(excluded.teh_id, fleet_waybills.teh_id),"
            "  vod_id = COALESCE(excluded.vod_id, fleet_waybills.vod_id)",
            (
                number,
                date,
                section,
                _vehicle_id(conn, _cell(row, col_plate)),
                _driver_id(conn, _cell(row, col_name), section),
            ),
        )
        count += 1
    return {"fleet_waybills": count}


def _import_fleet_gsm_journal(conn, path):
    # type: (sqlite3.Connection, str) -> Dict[str, int]
    headers, body = _read_table(path, "fleet_gsm_journal")
    col_date = _column(headers, "дата")
    col_plate = _column(headers, "госномер")
    col_name = _column(headers, "фио")
    col_odo_start = _column(headers, "одометр нач")
    col_odo_end = _column(headers, "одометр кон")
    col_fuel_start = _column(headers, "топливо нач")
    col_fuel_add = _column(headers, "топливо получено")
    col_fuel_end = _column(headers, "топливо кон")
    rows_journal = 0
    rows_odometer = 0
    for row in body:
        date = excel_date(_cell(row, col_date))
        plate = _cell(row, col_plate)
        if not date or not plate:
            continue
        vehicle_id = _vehicle_id(conn, plate)
        conn.execute(
            "INSERT INTO fleet_gsm_journal "
            "(data, teh_id, vod_id, odometr_nachalo, odometr_konec, "
            " toplivo_nachalo, toplivo_polucheno, toplivo_konec) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (
                date,
                vehicle_id,
                _driver_id(conn, _cell(row, col_name)),
                _number_or_none(_cell(row, col_odo_start)),
                _number_or_none(_cell(row, col_odo_end)),
                _number_or_none(_cell(row, col_fuel_start)),
                _number_or_none(_cell(row, col_fuel_add)),
                _number_or_none(_cell(row, col_fuel_end)),
            ),
        )
        rows_journal += 1
        rows_odometer += _add_odometer_reading(
            conn, vehicle_id, date, _cell(row, col_odo_end) or _cell(row, col_odo_start), path
        )
    return {"fleet_gsm_journal": rows_journal, "tire_odometer_readings": rows_odometer}


def _number_or_none(text):
    # type: (str) -> Optional[float]
    value = core_validators.parse_number(text, allow_negative=False) if text else None
    return value


def _add_odometer_reading(conn, vehicle_id, date, raw_value, source):
    # type: (Optional[int], Optional[int], Optional[str], str, str) -> int
    """Показание одометра; битая ячейка не роняет загрузку всего файла."""
    if vehicle_id is None or not date or not raw_value:
        return 0
    parsed = core_validators.parse_odometer_safe(raw_value)
    if parsed.value is None:
        return 0
    conn.execute(
        "INSERT OR IGNORE INTO tire_odometer_readings "
        "(vehicle_id, reading_date, odometer, month_key, source_file, imported_at) "
        "VALUES (?, ?, ?, ?, ?, datetime('now'))",
        (vehicle_id, date, int(parsed.value), str(date)[:7], os.path.basename(source)),
    )
    return 1


_BUILTIN = {
    "vehicles_reference": _import_vehicles_reference,
    "drivers_reference": _import_drivers_reference,
    "drivers_plate_map": _import_drivers_plate_map,
    "fleet_waybills": _import_fleet_waybills,
    "fleet_gsm_journal": _import_fleet_gsm_journal,
}


# Совместимое русское имя — им удобнее пользоваться из интерфейса.
детект_по_заголовкам = sniff
