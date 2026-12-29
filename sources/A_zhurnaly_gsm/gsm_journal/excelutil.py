# -*- coding: utf-8 -*-
from __future__ import annotations

import datetime as dt
import math
from io import BytesIO

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock

from gsm_journal.errors import ImportRejected
from gsm_journal.format import pad2, whole_number


def load_book(data, fail_message):
    try:
        return load_workbook(BytesIO(data), data_only=True)
    except Exception:
        raise ImportRejected(fail_message)


def _bind_merges(ws):
    if getattr(ws, "_gsm_merges", None) is not None:
        return
    mapping = {}
    for rng in ws.merged_cells.ranges:
        master = (rng.min_row, rng.min_col)
        for row in range(rng.min_row, rng.max_row + 1):
            for col in range(rng.min_col, rng.max_col + 1):
                if (row, col) != master:
                    mapping[(row, col)] = master
    ws._gsm_merges = mapping


def raw_cell(ws, row, col):
    _bind_merges(ws)
    master = ws._gsm_merges.get((row, col))
    if master:
        return ws.cell(master[0], master[1])
    return ws.cell(row, col)


def _rich_text(value):
    parts = []
    for part in value:
        if isinstance(part, str):
            parts.append(part)
        elif isinstance(part, TextBlock):
            parts.append(part.text or "")
        else:
            parts.append(getattr(part, "text", "") or "")
    return "".join(parts).strip()


def read_cell(ws, row, col):
    cell = raw_cell(ws, row, col)
    value = cell.value
    if isinstance(value, CellRichText):
        text = _rich_text(value)
        return {"value": text, "text": text}
    if isinstance(value, dt.datetime):
        text = "%s.%s.%s" % (pad2(value.day), pad2(value.month), value.year)
        if value.hour or value.minute or value.second:
            text = "%s %02d:%02d" % (text, value.hour, value.minute)
        return {"value": value, "text": text}
    if isinstance(value, dt.date):
        return {"value": value, "text": "%s.%s.%s" % (pad2(value.day), pad2(value.month), value.year)}
    if isinstance(value, dt.time):
        return {"value": value, "text": "%02d:%02d" % (value.hour, value.minute)}
    if value is None:
        return {"value": None, "text": ""}
    if isinstance(value, float) and (math.isnan(value) or math.isinf(value)):
        return {"value": None, "text": ""}
    text = str(value).strip()
    return {"value": value, "text": text}


def as_text(cell):
    if not cell:
        return ""
    value = cell.get("value")
    if isinstance(value, bool):
        return cell.get("text", "").strip()
    number = whole_number(value) if isinstance(value, (int, float)) and not isinstance(value, bool) else None
    if number is not None and isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(number, int) or (isinstance(value, float) and float(value).is_integer()):
            return str(int(number) if not isinstance(number, int) else number)
    return (cell.get("text") or "").strip()


def as_number(cell):
    if not cell:
        return None
    value = cell.get("value")
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return whole_number(value)
    text = (cell.get("text") or "").strip()
    if not text:
        return None
    return whole_number(text.replace(" ", "").replace(",", "."))


def as_time(cell):
    if not cell:
        return ""
    value = cell.get("value")
    if isinstance(value, dt.time):
        return "%02d:%02d" % (value.hour, value.minute)
    if isinstance(value, dt.datetime):
        return "%02d:%02d" % (value.hour, value.minute)
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        minutes = int(round(float(value) * 24 * 60))
        hours = (minutes // 60) % 24
        return "%02d:%02d" % (hours, minutes % 60)
    text = (cell.get("text") or "").strip()
    import re

    match = re.match(r"^(\d{1,2}):(\d{2})", text)
    if match:
        return "%02d:%s" % (int(match.group(1)), match.group(2))
    return text
