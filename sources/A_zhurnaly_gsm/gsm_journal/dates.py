# -*- coding: utf-8 -*-
from __future__ import annotations

import datetime as dt
import re

from gsm_journal.format import format_short_date, pad2


def iso_of(year, month, day):
    return "%s-%s-%s" % (year, pad2(month), pad2(day))


def valid_date(year, month, day):
    if year < 1990 or year > 2100 or month < 1 or month > 12 or day < 1 or day > 31:
        return False
    try:
        probe = dt.date(year, month, day)
    except ValueError:
        return False
    return probe.year == year and probe.month == month and probe.day == day


def single_date(year, month, day):
    if not valid_date(year, month, day):
        return None
    iso = iso_of(year, month, day)
    return {"iso": iso, "endIso": iso, "label": format_short_date(iso), "period": iso[:7]}


def range_date(year, month, start_day, end_day):
    if not valid_date(year, month, start_day) or not valid_date(year, month, end_day) or end_day < start_day:
        return None
    iso = iso_of(year, month, start_day)
    end_iso = iso_of(year, month, end_day)
    return {
        "iso": iso,
        "endIso": end_iso,
        "label": "%s\u2013%s.%s.%s" % (pad2(start_day), pad2(end_day), pad2(month), year),
        "period": iso[:7],
    }


def serial_to_iso(serial):
    if serial < 20000 or serial > 80000:
        return None
    base = dt.datetime(1899, 12, 30) + dt.timedelta(days=int(round(serial)))
    return iso_of(base.year, base.month, base.day)


def parse_date_value(value, text):
    if isinstance(value, dt.datetime):
        return single_date(value.year, value.month, value.day)
    if isinstance(value, dt.date):
        return single_date(value.year, value.month, value.day)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        iso = serial_to_iso(float(value))
        if not iso:
            return None
        year, month, day = [int(part) for part in iso.split("-")]
        return single_date(year, month, day)
    source = (text or (value if isinstance(value, str) else "") or "").strip()
    if not source:
        return None
    match = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", source)
    if match:
        return single_date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
    match = re.match(r"^(\d{1,2})[./](\d{1,2})[./](\d{4})$", source)
    if match:
        return single_date(int(match.group(3)), int(match.group(2)), int(match.group(1)))
    match = re.match(r"^(\d{1,2})\s*[-–—]\s*(\d{1,2})[./](\d{1,2})[./](\d{4})$", source)
    if match:
        return range_date(int(match.group(4)), int(match.group(3)), int(match.group(1)), int(match.group(2)))
    match = re.match(
        r"^(\d{1,2})[./](\d{1,2})[./](\d{4})\s*[-–—]\s*(\d{1,2})[./](\d{1,2})[./](\d{4})$",
        source,
    )
    if match:
        start = single_date(int(match.group(3)), int(match.group(2)), int(match.group(1)))
        end = single_date(int(match.group(6)), int(match.group(5)), int(match.group(4)))
        if not start or not end or end["iso"] < start["iso"]:
            return None
        return {
            "iso": start["iso"],
            "endIso": end["iso"],
            "label": "%s\u2013%s" % (format_short_date(start["iso"]), format_short_date(end["iso"])),
            "period": start["period"],
        }
    return None
