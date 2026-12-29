# -*- coding: utf-8 -*-
"""Общие проверки входных данных и безопасный разбор чисел.

Модуль закрывает дефект **V-03** из docs/conflicts.md. Исходный
``parse_odometer`` (``B_shiny_akb/app/services/ezhednevnik.py:142-154``) ведёт
себя так:

===============  ================================================  ============
Вход             Было                                              Стало
===============  ================================================  ============
``float("inf")``  ``OverflowError`` — импорт обрывается целиком      ошибка по ячейке
``float("nan")``  ``ValueError`` — импорт обрывается целиком         ошибка по ячейке
``"1e400"``       ``1400`` (``re.sub`` съедал букву ``e``)           ошибка «слишком большое»
``"-500"``        ``500`` (``re.sub`` съедал минус)                  ошибка «отрицательное»
пустая ячейка     ``None``                                          ``None``
===============  ================================================  ============

Кроме того, любая битая ячейка откатывала весь импорт: контекстный менеджер
``get_connection`` (``app/database.py:187-189``) делал ``rollback`` на любом
исключении, а режима «пропустить строку и продолжить» не было, хотя поля
``ImportResult.skipped``/``errors`` для этого и задумывались. Здесь есть оба
режима: строгий ``parse_odometer`` (бросает исключение с адресом ячейки) и
мягкий ``parse_odometer_safe``/``ImportReport`` (строка пропускается, импорт
продолжается).

Откат одометра назад (``check_odometer``) три раздела понимали по-разному:
C сообщал о нём (``fleet/validators.py:92``), B маскировал нулём
(``app/services/mileage.py:34``), A и D не замечали вовсе. Теперь правило одно.

Python 3.8, только стандартная библиотека.
"""

import math
import os
import re
from collections import namedtuple
from typing import Any, List, Optional

from . import paths

__all__ = [
    "CellRef",
    "ImportReport",
    "MAX_ODOMETER",
    "OdometerCheck",
    "OdometerError",
    "ParsedValue",
    "ValidationError",
    "check_input_file",
    "check_odometer",
    "parse_int",
    "parse_number",
    "parse_odometer",
    "parse_odometer_safe",
    "safe_output_path",
]


#: Верхняя граница правдоподобного показания одометра, км.
MAX_ODOMETER = 10000000

#: Допустимое расхождение при сравнении показаний (как ``1e-6`` в C).
ODOMETER_TOLERANCE = 1e-6

_NUMBER_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")

#: Единицы измерения, которые пользователи дописывают в ячейку.
_UNIT_SUFFIXES = (
    "км",
    "km",
    "кмч",
    "мч",
    "моточас",
    "моточасов",
    "час",
    "часов",
    "ч",
    "л",
    "l",
    "литров",
    "литра",
)

_SPACE_CHARS = "\u00a0\u2007\u202f\u2009\u2002\u2003\t\r\n"


class ValidationError(ValueError):
    """Ошибка разбора конкретной ячейки.

    Сообщение всегда содержит адрес ячейки, чтобы пользователь мог открыть
    файл и исправить именно её.
    """

    def __init__(self, message, cell=None, value=None):
        # type: (str, Optional[Any], Any) -> None
        self.reason = message
        self.cell = cell
        self.value = value
        prefix = cell.describe() if isinstance(cell, CellRef) else ""
        if prefix:
            text = "%s: %s" % (prefix, message)
        else:
            text = message
        super(ValidationError, self).__init__(text)


class OdometerError(ValidationError):
    """Ошибка показания одометра."""


class CellRef(namedtuple("CellRef", "file sheet row column header")):
    """Адрес ячейки входного файла (все поля необязательны)."""

    __slots__ = ()

    def __new__(cls, file=None, sheet=None, row=None, column=None, header=None):
        return super(CellRef, cls).__new__(cls, file, sheet, row, column, header)

    def describe(self):
        # type: () -> str
        parts = []  # type: List[str]
        if self.file:
            parts.append("файл «%s»" % os.path.basename(str(self.file)))
        if self.sheet:
            parts.append("лист «%s»" % self.sheet)
        if self.row is not None:
            parts.append("строка %s" % self.row)
        if self.header:
            if self.column is not None:
                parts.append("столбец «%s» (%s)" % (self.header, self.column))
            else:
                parts.append("столбец «%s»" % self.header)
        elif self.column is not None:
            parts.append("столбец %s" % self.column)
        return ", ".join(parts)


#: Результат мягкого разбора: значение и (при неудаче) текст ошибки.
ParsedValue = namedtuple("ParsedValue", "value error")

#: Результат сравнения показаний одометра.
OdometerCheck = namedtuple("OdometerCheck", "ok rollback delta message")


def _clean_text(value):
    # type: (Any) -> str
    text = str(value)
    for char in _SPACE_CHARS:
        text = text.replace(char, " ")
    text = text.strip()
    text = text.replace(",", ".")
    text = "".join(text.split())
    return text


def _strip_units(text):
    # type: (str) -> str
    lowered = text.lower()
    for suffix in sorted(_UNIT_SUFFIXES, key=len, reverse=True):
        if lowered.endswith(suffix) and len(lowered) > len(suffix):
            return text[: -len(suffix)]
    return text


def parse_number(value, cell=None, allow_negative=True, field="значение"):
    # type: (Any, Optional[CellRef], bool, str) -> Optional[float]
    """Безопасный разбор числа из ячейки Excel.

    Возвращает ``None`` для пустой ячейки. На «не число», ``inf`` и ``nan``
    бросает :class:`ValidationError` с адресом ячейки — вместо тихой порчи
    значения, как это делал ``re.sub(r"[^\\d.]", "", ...)``.
    """
    if value is None:
        return None
    if isinstance(value, bool):
        raise ValidationError("%s не может быть логическим значением." % field.capitalize(), cell, value)
    if isinstance(value, (int, float)):
        number = float(value)
        if math.isnan(number):
            raise ValidationError(
                "%s не является числом (в ячейке «нет данных»/NaN)." % field.capitalize(),
                cell,
                value,
            )
        if math.isinf(number):
            raise ValidationError(
                "%s слишком велико (бесконечность — обычно это ошибка формулы в Excel)."
                % field.capitalize(),
                cell,
                value,
            )
        if not allow_negative and number < 0:
            raise ValidationError(
                "%s не может быть отрицательным: %s." % (field.capitalize(), _show(value)),
                cell,
                value,
            )
        return number

    text = _strip_units(_clean_text(value))
    if text in ("", "-", "+", ".", "—"):
        return None
    if not _NUMBER_RE.match(text):
        raise ValidationError(
            "%s «%s» не распознано как число." % (field.capitalize(), _show(value)),
            cell,
            value,
        )
    number = float(text)
    if math.isnan(number):
        raise ValidationError(
            "%s «%s» не является числом." % (field.capitalize(), _show(value)), cell, value
        )
    if math.isinf(number):
        raise ValidationError(
            "%s «%s» слишком велико и не может быть сохранено." % (field.capitalize(), _show(value)),
            cell,
            value,
        )
    if not allow_negative and number < 0:
        raise ValidationError(
            "%s не может быть отрицательным: %s." % (field.capitalize(), _show(value)),
            cell,
            value,
        )
    return number


def parse_int(value, cell=None, allow_negative=True, field="значение"):
    # type: (Any, Optional[CellRef], bool, str) -> Optional[int]
    """Целое число из ячейки; дробное округляется."""
    number = parse_number(value, cell=cell, allow_negative=allow_negative, field=field)
    if number is None:
        return None
    return int(round(number))


def parse_odometer(value, cell=None, max_value=MAX_ODOMETER):
    # type: (Any, Optional[CellRef], int) -> Optional[int]
    """Показание одометра, км.

    Пустая ячейка → ``None``. Отрицательное значение, ``inf``, ``nan``,
    ``"1e400"`` и просто мусор → :class:`OdometerError` с адресом ячейки.
    """
    try:
        number = parse_number(value, cell=cell, field="показание одометра")
    except ValidationError as exc:
        raise OdometerError(exc.reason, exc.cell, exc.value)
    if number is None:
        return None
    if number < 0:
        raise OdometerError(
            "Показание одометра не может быть отрицательным: %s." % _show(value),
            cell,
            value,
        )
    if number > max_value:
        raise OdometerError(
            "Показание одометра %s км неправдоподобно велико (предел %s км)."
            % (_show(value), max_value),
            cell,
            value,
        )
    return int(round(number))


def parse_odometer_safe(value, cell=None, max_value=MAX_ODOMETER):
    # type: (Any, Optional[CellRef], int) -> ParsedValue
    """Мягкий вариант: возвращает ``ParsedValue(value, error)`` и не бросает.

    Нужен там, где одна битая ячейка не должна откатывать весь импорт.
    """
    try:
        return ParsedValue(parse_odometer(value, cell=cell, max_value=max_value), None)
    except ValidationError as exc:
        return ParsedValue(None, str(exc))


def check_odometer(previous, current, cell=None, tolerance=ODOMETER_TOLERANCE):
    # type: (Any, Any, Optional[CellRef], float) -> OdometerCheck
    """Сравнивает предыдущее и текущее показание одометра.

    Откат назад (``current < previous``) — это ошибка данных, а не ноль
    пробега: ``max(0, ...)`` в ``app/services/mileage.py:34`` её прятал.
    """
    previous_value = parse_number(previous, cell=cell, field="предыдущее показание")
    current_value = parse_number(current, cell=cell, field="показание одометра")
    if previous_value is None or current_value is None:
        return OdometerCheck(True, False, None, "")
    delta = current_value - previous_value
    if delta + tolerance < 0:
        message = (
            "Одометр откатился назад: было %s км, стало %s км (разница %s км)."
            % (_show_number(previous_value), _show_number(current_value), _show_number(delta))
        )
        if isinstance(cell, CellRef) and cell.describe():
            message = "%s: %s" % (cell.describe(), message)
        return OdometerCheck(False, True, delta, message)
    return OdometerCheck(True, False, delta, "")


def _show(value):
    # type: (Any) -> str
    if isinstance(value, float):
        return _show_number(value)
    text = str(value).strip()
    if len(text) > 40:
        return text[:37] + "..."
    return text


def _show_number(value):
    # type: (float) -> str
    if value is None:
        return ""
    if math.isnan(value):
        return "NaN"
    if math.isinf(value):
        return "бесконечность"
    if float(value).is_integer():
        return str(int(value))
    return ("%.3f" % value).rstrip("0").rstrip(".")


# ---------------------------------------------------------------------------
# Накопитель проблем импорта
# ---------------------------------------------------------------------------


class ImportReport(object):
    """Собирает ошибки и предупреждения, не прерывая импорт.

    Пример::

        report = ImportReport("НОВЫЙ ГСМ ежедневный.xlsx")
        for row in rows:
            cell = CellRef(sheet=sheet, row=row_no, column="F", header="Показания спидометра")
            parsed = parse_odometer_safe(row["odo"], cell)
            if parsed.error:
                report.skip(parsed.error)      # строка пропущена, импорт идёт дальше
                continue
            report.accept()
    """

    def __init__(self, filename=""):
        # type: (str) -> None
        self.filename = filename
        self.errors = []  # type: List[str]
        self.warnings = []  # type: List[str]
        self.ok = 0
        self.skipped = 0

    def accept(self, count=1):
        # type: (int) -> None
        self.ok += int(count)

    def skip(self, message):
        # type: (str) -> None
        self.skipped += 1
        self.errors.append(str(message))

    def warn(self, message):
        # type: (str) -> None
        self.warnings.append(str(message))

    @property
    def has_errors(self):
        # type: () -> bool
        return bool(self.errors)

    def summary(self):
        # type: () -> str
        parts = ["загружено строк: %d" % self.ok]
        if self.skipped:
            parts.append("пропущено: %d" % self.skipped)
        if self.warnings:
            parts.append("предупреждений: %d" % len(self.warnings))
        head = "Файл «%s» — %s." % (self.filename, ", ".join(parts)) if self.filename else (
            "%s." % ", ".join(parts)
        )
        lines = [head]
        lines.extend(self.errors[:50])
        lines.extend(self.warnings[:50])
        return "\n".join(lines)

    def __repr__(self):  # pragma: no cover - диагностика
        return "<ImportReport ok=%d skipped=%d warnings=%d>" % (
            self.ok,
            self.skipped,
            len(self.warnings),
        )


# ---------------------------------------------------------------------------
# Файлы
# ---------------------------------------------------------------------------

#: Расширения, которые принимает кнопка «Загрузить документ».
ALLOWED_INPUT_EXTENSIONS = (".xlsx", ".xlsm", ".xls", ".xlsb")

_ZIP_MAGIC = b"PK\x03\x04"
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def check_input_file(path, allowed=ALLOWED_INPUT_EXTENSIONS, max_bytes=None):
    # type: (str, Any, Optional[int]) -> str
    """Проверяет выбранный пользователем файл перед разбором.

    Проверяются расширение, размер (по умолчанию 20 МБ, как в
    ``A_zhurnaly_gsm/server.py:247``) и сигнатура файла — чтобы произвольный
    файл не скармливался трём парсерам подряд, как в
    ``app/services/excel_io.py:20-31``.

    Возвращает абсолютный путь (``realpath``).
    """
    if path is None or str(path).strip() == "":
        raise ValidationError("Файл не выбран.")
    limit = paths.MAX_XLSX_BYTES if max_bytes is None else int(max_bytes)
    target = os.path.realpath(str(path))
    if not os.path.isfile(target):
        raise ValidationError("Файл не найден: %s" % target)
    extension = os.path.splitext(target)[1].lower()
    if allowed and extension not in tuple(allowed):
        raise ValidationError(
            "Формат «%s» не поддерживается. Допустимы: %s."
            % (extension or "без расширения", ", ".join(allowed))
        )
    size = os.path.getsize(target)
    if size == 0:
        raise ValidationError("Файл пустой: %s" % os.path.basename(target))
    if size > limit:
        raise ValidationError(
            "Файл «%s» весит %.1f МБ — больше допустимых %.0f МБ."
            % (os.path.basename(target), size / 1048576.0, limit / 1048576.0)
        )
    with open(target, "rb") as handle:
        head = handle.read(8)
    if extension in (".xlsx", ".xlsm", ".xlsb"):
        if not head.startswith(_ZIP_MAGIC):
            raise ValidationError(
                "Файл «%s» не является книгой Excel (повреждён или переименован)."
                % os.path.basename(target)
            )
    elif extension == ".xls" and not head.startswith(_OLE_MAGIC):
        raise ValidationError(
            "Файл «%s» не является книгой Excel 97-2003." % os.path.basename(target)
        )
    return target


def safe_output_path(*parts):
    # type: (*str) -> str
    """Путь для записи внутри корня программы, проверенный ``realpath``.

    Защита от случая ``D_gsm_report/код/pipeline.py:54-85``, где ``rmtree``
    мог пройти по чужому каталогу.
    """
    candidate = os.path.join(paths.project_root(), *[str(part) for part in parts])
    return paths.resolve_inside(candidate)
