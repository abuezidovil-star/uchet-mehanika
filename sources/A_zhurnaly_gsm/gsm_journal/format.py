# -*- coding: utf-8 -*-
from __future__ import annotations

import re
from urllib.parse import quote

MONTHS_NOM = [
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
]

MONTHS_GEN = [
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

MONTH_STEMS = [
    ("январ", 1),
    ("феврал", 2),
    ("март", 3),
    ("апрел", 4),
    ("ма[йя]", 5),
    ("июн", 6),
    ("июл", 7),
    ("август", 8),
    ("сентябр", 9),
    ("октябр", 10),
    ("ноябр", 11),
    ("декабр", 12),
]


def pad2(n):
    text = str(int(n))
    if len(text) < 2:
        return "0" + text
    return text


def period_label(period):
    parts = str(period).split("-")
    if len(parts) != 2:
        return str(period)
    year = int(parts[0])
    month = int(parts[1])
    if month < 1 or month > 12:
        return str(period)
    return "%s %s" % (MONTHS_NOM[month - 1], year)


def format_short_date(iso):
    year, month, day = iso.split("-")
    return "%s.%s.%s" % (day, month, year)


def next_period(period):
    year, month = [int(part) for part in period.split("-")]
    if month == 12:
        return "%s-01" % (year + 1)
    return "%s-%s" % (year, pad2(month + 1))


def compare_periods(a, b):
    if a < b:
        return -1
    if a > b:
        return 1
    return 0


def month_hint_from_filename(filename):
    n = filename.lower().replace("ё", "е")
    year_match = re.search(r"20\d{2}", n)
    if not year_match:
        return None
    for stem, month in MONTH_STEMS:
        if re.search(r"(?:^|[^а-я])" + stem, n):
            return "%s-%s" % (year_match.group(0), pad2(month))
    return None


def format_stamp(iso):
    match = re.match(r"(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})", str(iso))
    if not match:
        return str(iso)
    year, month, day, hour, minute = [int(part) for part in match.groups()]
    name = MONTHS_GEN[month - 1] if 1 <= month <= 12 else str(month)
    return "%d %s %d г., %02d:%02d" % (day, name, year, hour, minute)


def canon(value):
    return re.sub(r"\s+", " ", str(value).replace("ё", "е").replace("Ё", "Е")).strip().lower()


def vehicle_key(value):
    return re.sub(r"\s+", " ", str(value).replace("ё", "е").replace("Ё", "Е")).strip().upper()


def inventory_key(value):
    trimmed = re.sub(r"\s+", "", str(value)).strip()
    if re.match(r"^\d+$", trimmed):
        return str(int(trimmed))
    return canon(trimmed)


def format_waybill(raw):
    trimmed = str(raw).strip()
    if re.match(r"^\d+$", trimmed):
        key = str(int(trimmed))
        display = key
        if len(key) < 4:
            display = ("0000" + key)[-4:]
        return {"display": display, "key": key}
    return {"display": trimmed, "key": canon(trimmed)}


def content_disposition(filename):
    ascii_name = re.sub(r"[^\x20-\x7E]+", "_", filename)
    return "attachment; filename=\"%s\"; filename*=UTF-8''%s" % (ascii_name, quote(filename))


def whole_number(value):
    if value is None or value == "":
        return None
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return None
    if numeric != numeric or numeric in (float("inf"), float("-inf")):
        return None
    if abs(numeric - round(numeric)) < 1e-9:
        return int(round(numeric))
    return numeric
