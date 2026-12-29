# -*- coding: utf-8 -*-
"""Нормализация ключей справочников: госномер, ФИО, СНИЛС, участок.

В исходных проектах нормализаций пять и все разные (см. docs/conflicts.md, п. 1.5):

* A — ``vehicle_key()``/``canon()``/``inventory_key()`` в ``gsm_journal/format.py``;
* B — ``normalize_gos()`` в ``app/services/ezhednevnik.py``;
* C — ``norm_plate()``/``norm_key()`` в ``fleet/db.py``.

Из-за этого одна и та же машина попадает в три записи. Здесь собран один
канонизатор на всё объединённое приложение: результат ``normalize_plate``
хранится в ``master_vehicles.plate_key``, результат ``normalize_name`` —
в ``master_drivers.name_key``.

Модуль не зависит ни от чего, кроме стандартной библиотеки, и рассчитан на
Python 3.8 (без синтаксиса 3.9+).
"""

import re
import unicodedata
from typing import List, Optional

__all__ = [
    "LATIN_TO_CYRILLIC",
    "CYRILLIC_TO_LATIN",
    "format_plate",
    "format_snils",
    "normalize_inventory",
    "normalize_key",
    "normalize_name",
    "normalize_plate",
    "normalize_section",
    "normalize_snils",
    "plates_match",
    "names_match",
    "snils_is_valid",
]


# Визуально совпадающие буквы: только те, что реально используются в
# российских регистрационных знаках (ГОСТ Р 50577).
LATIN_TO_CYRILLIC = {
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

CYRILLIC_TO_LATIN = dict((cyr, lat) for lat, cyr in LATIN_TO_CYRILLIC.items())

_LATIN_TABLE = str.maketrans(LATIN_TO_CYRILLIC)

# Пробельные символы, которые Excel и буфер обмена подсовывают вместо обычного
# пробела, плюс разновидности дефиса и кавычек.
_SPACE_CHARS = "\u00a0\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u202f\u205f\u3000\t\r\n\v\f"
_DASH_CHARS = "\u2010\u2011\u2012\u2013\u2014\u2015\u2212\uff0d"
_QUOTE_CHARS = "\u00ab\u00bb\u201c\u201d\u201e\u2018\u2019\u201a\u2032\u2033\"'`"

_SPACE_TABLE = str.maketrans(dict((ch, " ") for ch in _SPACE_CHARS))
_DASH_TABLE = str.maketrans(dict((ch, "-") for ch in _DASH_CHARS))

# Хвост региона, который иногда дописывают в ячейку: «А123ВС77rus».
_REGION_SUFFIXES = ("RUS", "РУС")

_ALPHA_RUN_RE = re.compile(r"[^\W\d_]+", re.UNICODE)
_NOT_ALNUM_RE = re.compile(r"[^0-9A-Za-zА-Яа-яЁё]+", re.UNICODE)

_PLATE_CAR_RE = re.compile(r"^([А-Я])(\d{3})([А-Я]{2})(\d{2,3})$")
_PLATE_TRAILER_RE = re.compile(r"^(\d{4})([А-Я]{2})(\d{2,3})$")


def _to_text(value):
    # type: (object) -> str
    """Приводит значение ячейки к строке без артефактов Excel."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, float):
        # Excel отдаёт числовые госномера как float: 1234.0 → "1234".
        if value != value or value in (float("inf"), float("-inf")):
            return ""
        if float(value).is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, int):
        return str(value)
    if isinstance(value, bytes):
        text = value.decode("utf-8", errors="replace")
    else:
        text = str(value)
    text = unicodedata.normalize("NFKC", text)
    text = text.translate(_SPACE_TABLE).translate(_DASH_TABLE)
    return text


def _collapse_spaces(text):
    # type: (str) -> str
    return " ".join(text.split())


def _yo_to_ye(text):
    # type: (str) -> str
    return text.replace("ё", "е").replace("Ё", "Е")


def normalize_plate(value):
    # type: (object) -> str
    """Канонический ключ госномера.

    Латиница переводится в кириллицу по визуально совпадающим буквам,
    регистр приводится к верхнему, пробелы, дефисы, точки и хвост «rus»
    удаляются.

    >>> normalize_plate("а 123 вс 77")
    'А123ВС77'
    >>> normalize_plate("A123BC77")       # латиница из Excel
    'А123ВС77'
    >>> normalize_plate("А123ВС77rus")
    'А123ВС77'
    """
    text = _to_text(value)
    if not text:
        return ""
    text = text.upper()
    text = _NOT_ALNUM_RE.sub("", text)
    if not text:
        return ""
    for suffix in _REGION_SUFFIXES:
        if text.endswith(suffix) and len(text) > len(suffix):
            head = text[: -len(suffix)]
            if head[-1:].isdigit():
                text = head
                break
    text = text.translate(_LATIN_TABLE)
    return _yo_to_ye(text)


def format_plate(value):
    # type: (object) -> str
    """Госномер в человекочитаемом виде: «А 123 ВС 77», «1234 КВ 22».

    Если строка не похожа ни на автомобильный, ни на прицепной знак,
    возвращается канонический ключ без изменений.
    """
    key = normalize_plate(value)
    if not key:
        return ""
    match = _PLATE_CAR_RE.match(key)
    if match:
        return "%s %s %s %s" % match.groups()
    match = _PLATE_TRAILER_RE.match(key)
    if match:
        return "%s %s %s" % match.groups()
    return key


def plates_match(left, right):
    # type: (object, object) -> bool
    """True, если два написания госномера означают одну машину."""
    left_key = normalize_plate(left)
    return bool(left_key) and left_key == normalize_plate(right)


def _alpha_runs(token):
    # type: (str) -> List[str]
    return _ALPHA_RUN_RE.findall(token)


def _looks_like_initials(token):
    # type: (str) -> bool
    """«М.К.», «С.-А.», «К» — инициалы; «Иванович», «Петров» — нет."""
    runs = _alpha_runs(token)
    if not runs:
        return False
    return all(len(run) == 1 for run in runs)


def _parse_initials(text):
    # type: (str) -> List[List[str]]
    """Разбирает хвост ФИО в группы инициалов.

    Дефис объединяет буквы в одну группу: «С.-А.» → [["С", "А"]].
    Полное имя сокращается до первой буквы: «Иванович» → [["И"]].
    """
    groups = []  # type: List[List[str]]
    word = []  # type: List[str]
    linked = [False]

    def flush():
        if not word:
            return
        letter = word[0]
        if linked[0] and groups:
            groups[-1].append(letter)
        else:
            groups.append([letter])
        del word[:]
        linked[0] = False

    for char in text:
        if char.isalpha():
            word.append(char)
        elif char == "-":
            flush()
            linked[0] = True
        else:
            flush()
    flush()
    return groups


def _clean_surname(token):
    # type: (str) -> str
    letters = []
    for char in token:
        if char.isalpha() or char == "-":
            letters.append(char)
    surname = "".join(letters).strip("-")
    return surname


def normalize_name(value):
    # type: (object) -> str
    """Канонический ключ ФИО: «фамилия и.о.» в нижнем регистре, ё → е.

    >>> normalize_name("Иванов М.К.")
    'иванов м.к.'
    >>> normalize_name("ИВАНОВ М. К")
    'иванов м.к.'
    >>> normalize_name("Иванов М. С.-А.")
    'иванов м.с-а.'
    >>> normalize_name("И.Л. Иванов")     # инициалы впереди
    'иванов и.л.'
    >>> normalize_name("Иванов Иван Иванович")
    'иванов и.и.'
    """
    text = _collapse_spaces(_yo_to_ye(_to_text(value)))
    if not text:
        return ""
    tokens = text.split(" ")
    if len(tokens) == 1:
        return _clean_surname(tokens[0]).lower()

    if _looks_like_initials(tokens[0]) and not _looks_like_initials(tokens[-1]):
        surname = tokens[-1]
        rest = tokens[:-1]
    else:
        surname = tokens[0]
        rest = tokens[1:]

    surname_key = _clean_surname(surname).lower()
    groups = _parse_initials(" ".join(rest))
    if not groups:
        return surname_key
    initials = ".".join("-".join(group).lower() for group in groups) + "."
    if not surname_key:
        return initials
    return surname_key + " " + initials


def names_match(left, right):
    # type: (object, object) -> bool
    """True, если два написания ФИО означают одного человека."""
    left_key = normalize_name(left)
    return bool(left_key) and left_key == normalize_name(right)


def normalize_snils(value):
    # type: (object) -> str
    """СНИЛС как 11 цифр без разделителей.

    Нецифровые символы отбрасываются; если цифр не ровно 11, возвращается
    то, что нашлось — решение о пригодности принимает ``snils_is_valid``.
    """
    text = _to_text(value)
    digits = "".join(char for char in text if char.isdigit())
    return digits


def format_snils(value):
    # type: (object) -> str
    """СНИЛС в виде «123-456-789 01»; иначе — как есть."""
    digits = normalize_snils(value)
    if len(digits) != 11:
        return digits
    return "%s-%s-%s %s" % (digits[0:3], digits[3:6], digits[6:9], digits[9:11])


def snils_is_valid(value):
    # type: (object) -> bool
    """Проверка контрольной суммы СНИЛС (11 цифр)."""
    digits = normalize_snils(value)
    if len(digits) != 11 or not digits.isdigit():
        return False
    if digits[:9] == "000000000":
        return False
    total = 0
    for index, char in enumerate(digits[:9]):
        total += int(char) * (9 - index)
    if total < 100:
        control = total
    elif total in (100, 101):
        control = 0
    else:
        control = total % 101
        if control in (100, 101):
            control = 0
    return control == int(digits[9:11])


def normalize_key(value):
    # type: (object) -> str
    """Общий ключ для произвольной строки: ё → е, схлопнутые пробелы, casefold."""
    text = _collapse_spaces(_yo_to_ye(_to_text(value)))
    return text.casefold()


def normalize_section(value):
    # type: (object) -> str
    """Ключ участка (``master_sections.name_key``).

    Участок в исходниках — строка в шести таблицах («участок 1», «Участок 1»,
    «ПУ "Шали"»), поэтому кавычки и служебная приставка «ПУ»/«РЭС» снимаются.
    """
    text = _collapse_spaces(_yo_to_ye(_to_text(value)))
    if not text:
        return ""
    for char in _QUOTE_CHARS:
        text = text.replace(char, " ")
    text = _collapse_spaces(text)
    lowered = text.casefold()
    for prefix in ("пу ", "рэс "):
        if lowered.startswith(prefix):
            lowered = lowered[len(prefix):]
            break
    return _collapse_spaces(lowered).strip(" .-")


def normalize_inventory(value):
    # type: (object) -> str
    """Инвентарный номер: «00123» и «123» — одно и то же (как в A: ``inventory_key``)."""
    text = _to_text(value)
    trimmed = "".join(text.split())
    if not trimmed:
        return ""
    if trimmed.isdigit():
        return str(int(trimmed))
    return normalize_key(trimmed).replace(" ", "")


def first_non_empty(*values):
    # type: (*object) -> Optional[str]
    """Первое непустое строковое значение из переданных (удобно при слиянии)."""
    for value in values:
        text = _collapse_spaces(_to_text(value))
        if text:
            return text
    return None
