# -*- coding: utf-8 -*-
"""Удалённый помощник: разбор фраз с телефона и запись в ежедневник.

Пример фразы: «сегодня выезд 316, проедет 78 км, залито 50 литров».
Модуль не зависит от мессенджера: его вызывают CLI и VK-бот. Он:
* находит машину по номеру (316 → А 316 ХН 126) или марке;
* понимает дату («сегодня», «вчера», «29.12», «29 декабря»);
* извлекает пробег, залитое топливо, моточасы, номер ПЛ;
* показывает, что будет записано, и ждёт подтверждения;
* пишет в ежедневник через :mod:`core.daily_store` (с пересчётом месяца);
* пишет действие в ``app_actions`` и умеет отменить последнюю запись.

Никаких сетевых вызовов здесь нет — только база и правила.
"""

from __future__ import annotations

import datetime
import json
import re

from core import actions as core_actions
from core import daily_store as store
from core import db as core_db
from core import norm

__all__ = [
    "AgentError",
    "apply_update",
    "help_text",
    "parse",
    "preview_text",
    "summary_text",
    "undo_last",
]

_UNDO_KEY = "remote_agent.undo"
_MONTHS = {
    "январ": 1, "феврал": 2, "март": 3, "апрел": 4, "ма": 5, "июн": 6,
    "июл": 7, "август": 8, "сентябр": 9, "октябр": 10, "ноябр": 11, "декабр": 12,
}
_NUM = r"(\d+(?:[.,]\d+)?)"


class AgentError(Exception):
    """Понятная ошибка для ответа пользователю."""


def _num(value):
    try:
        return float(str(value).replace(",", "."))
    except (TypeError, ValueError):
        return None


def _fmt(value, digits=2):
    if value is None or value == "":
        return "—"
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    if abs(number - round(number)) < 1e-9:
        return str(int(round(number)))
    return ("%." + str(digits) + "f") % number


def _clean(text):
    text = str(text or "").lower().replace("ё", "е")
    text = re.sub(r"(\d),(\d)", r"\1.\2", text)
    return text


def _today(today=None):
    if isinstance(today, datetime.datetime):
        return today.date()
    if isinstance(today, datetime.date):
        return today
    if isinstance(today, str) and today.strip():
        try:
            return datetime.date.fromisoformat(today.strip()[:10])
        except ValueError:
            pass
    return datetime.date.today()


def _parse_date(text, today=None):
    today = _today(today)
    for word, delta in (("позавчера", -2), ("вчера", -1), ("сегодня", 0), ("завтра", 1)):
        if word in text:
            return today + datetime.timedelta(days=delta), text.replace(word, " ")
    match = re.search(r"\b(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?\b", text)
    if match:
        day, month = int(match.group(1)), int(match.group(2))
        year = match.group(3)
        if year:
            year = int(year)
            if year < 100:
                year += 2000
        else:
            year = today.year
        try:
            result = datetime.date(year, month, day)
        except ValueError:
            raise AgentError("Непонятная дата: %s.%s" % (day, month))
        return result, text[: match.start()] + " " + text[match.end():]
    match = re.search(
        r"\b(\d{1,2})\s+(январ\w*|феврал\w*|март\w*|апрел\w*|ма[йя]\w*|июн\w*|июл\w*|август\w*|сентябр\w*|октябр\w*|ноябр\w*|декабр\w*)",
        text,
    )
    if match:
        day = int(match.group(1))
        word = match.group(2)
        month = None
        for stem, value in _MONTHS.items():
            if word.startswith(stem):
                month = value
                break
        if month:
            try:
                result = datetime.date(today.year, month, day)
            except ValueError:
                raise AgentError("Непонятная дата: %s %s" % (day, word))
            return result, text[: match.start()] + " " + text[match.end():]
    return today, text


def _extract_number(text, patterns):
    for pattern in patterns:
        match = re.search(pattern, text)
        if match:
            value = _num(match.group(1))
            if value is not None:
                return value, text[: match.start()] + " " + text[match.end():]
    return None, text


def _vehicles(conn):
    rows = store.list_daily_vehicles(conn)
    result = []
    for row in rows:
        plate = str(row.get("plate") or "")
        digits = re.findall(r"\d+", plate)
        result.append(
            {
                "vehicle_id": int(row["vehicle_id"]),
                "plate": plate,
                "brand": str(row.get("brand_model") or ""),
                "sheet": str(row.get("sheet_name") or ""),
                "digits": digits,
                "groups": [g for g in digits if len(g) <= 5],
                "is_equipment": bool(row.get("is_equipment")),
            }
        )
    return result


def _resolve_vehicle(conn, text):
    """Найти машину по номеру (316) или марке; вернуть (vehicle|None, варианты)."""
    vehicles = _vehicles(conn)
    numbers = set(re.findall(r"\d+", text))
    exact = [v for v in vehicles if any(d in numbers for d in v["digits"])]
    if len(exact) == 1:
        return exact[0], []
    if len(exact) > 1:
        # если один номер — точная группа, другой — длиннее (316 и 3161),
        # выбираем точное совпадение
        groups = [d for v in exact for d in v["digits"] if d in numbers]
        if groups:
            best = [v for v in exact if any(d in numbers and len(d) == len(min(groups, key=len)) for d in v["digits"])]
            if len(best) == 1:
                return best[0], []
        return None, exact
    words = set(re.findall(r"[а-яa-z]{3,}", text))
    by_brand = []
    for vehicle in vehicles:
        brand = _clean(vehicle["brand"])
        tokens = set(re.findall(r"[а-яa-z]{3,}", brand))
        if tokens & words:
            by_brand.append(vehicle)
    if len(by_brand) == 1:
        return by_brand[0], []
    return None, by_brand or []


def _vehicle_text(vehicle):
    return "%s — %s" % (vehicle["plate"], vehicle["brand"])


def help_text():
    return (
        "Я помогаю вести ежедневник с телефона.\n"
        "Напишите или надиктуйте, например:\n"
        "• «сегодня выезд 316, проедет 78 км, залито 50 литров»\n"
        "• «вчера 316 пробег 120 км, заправка 40 л»\n"
        "• «316 часы 5, путевой лист 0123»\n"
        "• «сводка 316» — что уже записано\n"
        "• «отмени» — отменить последнюю запись\n"
        "Перед записью я покажу, что понял, и попрошу подтвердить: «да» / «нет».\n"
        "Машину ищу по номеру (316) или марке (Соболь, Нива, Патриот…)."
    )


def parse(conn, text, today=None):
    """Разобрать фразу. Вернуть словарь действия: update/summary/help/clarify."""
    raw = _clean(text)
    raw = re.sub(r"[^0-9a-zа-я./:+\- ]+", " ", raw)
    raw = re.sub(r"\s+", " ", raw).strip()
    if not raw:
        return {"action": "clarify", "question": "Пустая команда. Напишите, что записать."}
    if re.search(r"\b(помощь|help|что умеешь|как пользоваться)\b", raw):
        return {"action": "help"}
    if re.search(r"\b(отмени|отмена|верни|undo)\b", raw):
        return {"action": "undo"}
    if re.search(r"\b(сводка|итоги|остатки|что записано|покажи)\b", raw):
        date, rest = _parse_date(raw, today)
        vehicle, variants = _resolve_vehicle(conn, rest)
        return {"action": "summary", "date": date, "vehicle": vehicle, "variants": variants}

    date, rest = _parse_date(raw, today)
    working = rest

    mileage = None
    mileage, working = _extract_number(
        working,
        [
            r"(?:пробег|проехал|проедет|проехать|проезд|пробегом)\D{0,12}" + _NUM,
            _NUM + r"\s*(?:км|километр\w*)",
        ],
    )
    received = None
    received, working = _extract_number(
        working,
        [
            r"(?:залит\w*|заправ\w*|приход\w*|залил\w*)\D{0,14}" + _NUM,
            _NUM + r"\s*(?:л|литр\w*|литров)",
        ],
    )
    hours = None
    hours, working = _extract_number(
        working,
        [
            r"(?:моточас\w*|часы|часов|наработка)\D{0,10}" + _NUM,
            _NUM + r"\s*(?:м/ч|моточас\w*|час\w*)",
        ],
    )
    waybill = None
    match = re.search(r"(?:путев\w*\s*лист\w*|пл)\D{0,8}(\d{1,8})", working)
    if match:
        waybill = match.group(1)
        working = working[: match.start()] + " " + working[match.end():]

    vehicle, variants = _resolve_vehicle(conn, working)
    changes = {}
    if mileage is not None:
        changes["mileage"] = mileage
    if received is not None:
        changes["received"] = received
    if hours is not None:
        changes["hours"] = hours
    if waybill is not None:
        changes["waybill_no"] = waybill

    if not changes:
        if vehicle is None and (mileage is None and received is None and hours is None):
            return {
                "action": "clarify",
                "question": "Не понял, что записать. Напишите: номер машины, пробег (км), залито (л), часы, номер ПЛ. Например: «сегодня 316, 78 км, залито 50 л».",
            }
        return {
            "action": "clarify",
            "question": "Понял машину, но не понял цифры. Укажите пробег в км и/или залитое топливо в литрах.",
        }
    if vehicle is None:
        if variants:
            names = "; ".join(_vehicle_text(v) for v in variants)
            return {
                "action": "clarify",
                "question": "Нашёл несколько машин: %s. Уточните номер." % names,
            }
        return {
            "action": "clarify",
            "question": "Не нашёл машину. Напишите номер (например, 316) или марку (Соболь).",
        }
    return {
        "action": "update",
        "date": date,
        "vehicle": vehicle,
        "changes": changes,
        "raw": text,
    }


def _entry_for(conn, vehicle_id, date, ensure=True):
    if ensure:
        store.ensure_month_rows(conn, date.year, date.month, [vehicle_id])
    entries = store.get_entries(conn, date.year, date.month, vehicle_id)
    for entry in entries:
        if str(entry["date"])[:10] == date.isoformat():
            return entry
    return None


def _check_open(conn, date):
    month = store.get_month(conn, date.year, date.month)
    if month is not None and month["status"] == "closed":
        raise AgentError(
            "Месяц %s закрыт. Чтобы менять данные, откройте его в программе "
            "(Ежедневник → Переоткрыть месяц)." % store.month_label(date.year, date.month)
        )


def _changes_lines(changes):
    labels = (
        ("mileage", "Пробег", "км"),
        ("received", "Залито", "л"),
        ("hours", "Моточасы", "ч"),
        ("waybill_no", "Путевой лист", ""),
    )
    lines = []
    for key, title, unit in labels:
        if key in changes:
            value = changes[key]
            if isinstance(value, float):
                value = _fmt(value)
            lines.append("%s: %s%s" % (title, value, (" " + unit) if unit else ""))
    return lines


def preview_text(conn, parsed):
    if parsed.get("action") != "update":
        return parsed.get("question") or ""
    date = parsed["date"]
    _check_open(conn, date)
    vehicle = parsed["vehicle"]
    entry = _entry_for(conn, vehicle["vehicle_id"], date)
    if entry is None:
        raise AgentError("В ежедневнике нет строки на %s." % date.strftime("%d.%m.%Y"))
    lines = [
        "Записать в ежедневник?",
        "%s · %s" % (date.strftime("%d.%m.%Y"), _vehicle_text(vehicle)),
    ]
    for key, title, unit in (
        ("mileage", "пробег", "км"),
        ("received", "залито", "л"),
        ("hours", "моточасы", "ч"),
        ("waybill_no", "путевой лист", ""),
    ):
        if key in parsed["changes"]:
            old = entry[key] if key != "waybill_no" else entry[key]
            old_text = _fmt(old) if key != "waybill_no" else (old or "—")
            new_value = parsed["changes"][key]
            new_text = _fmt(new_value) if key != "waybill_no" else new_value
            lines.append("• %s: %s → %s%s" % (title, old_text, new_text, (" " + unit) if unit else ""))
    lines.append("Ответьте «да» — запишу; «нет» — отменю.")
    return "\n".join(lines)


def apply_update(conn, parsed, user="Телефон", role="механик"):
    if parsed.get("action") != "update":
        raise AgentError("Нет данных для записи.")
    date = parsed["date"]
    _check_open(conn, date)
    vehicle = parsed["vehicle"]
    entry = _entry_for(conn, vehicle["vehicle_id"], date)
    if entry is None:
        raise AgentError("В ежедневнике нет строки на %s." % date.strftime("%d.%m.%Y"))
    changes = dict(parsed["changes"])
    before = {}
    for key in ("mileage", "received", "hours", "waybill_no", "activity"):
        before[key] = entry[key] if key in entry.keys() else None
    store.update_entry(conn, entry["id"], **changes)
    fresh = _entry_for(conn, vehicle["vehicle_id"], date, ensure=False)
    payload = {
        "entry_id": int(entry["id"]),
        "vehicle_id": int(vehicle["vehicle_id"]),
        "date": date.isoformat(),
        "before": before,
        "user": user,
    }
    try:
        core_db.set_state(conn, _UNDO_KEY, json.dumps(payload, ensure_ascii=False))
    except Exception:
        pass
    detail = "; ".join(_changes_lines(changes))
    core_actions.log_action(
        conn,
        "remote_daily_update",
        target="%s · %s" % (vehicle["plate"], date.strftime("%d.%m.%Y")),
        detail=detail,
        section="Ежедневник",
        ok=True,
        user=user,
        role=role,
    )
    lines = [
        "Записано: %s · %s" % (date.strftime("%d.%m.%Y"), _vehicle_text(vehicle)),
    ]
    lines.extend("• " + line for line in _changes_lines(changes))
    if fresh is not None:
        lines.append(
            "Итого: одометр %s км, остаток %s л, вид деятельности: %s."
            % (
                _fmt(fresh["odometer_end"]),
                _fmt(fresh["fuel_end"]),
                fresh["activity"] or "—",
            )
        )
    lines.append("Отменить последнюю запись: «отмени».")
    return "\n".join(lines)


def undo_last(conn, user="Телефон", role="механик"):
    raw = core_db.get_state(conn, _UNDO_KEY, "")
    if not raw:
        raise AgentError("Отменять нечего: последней записи с телефона нет.")
    try:
        payload = json.loads(raw)
    except Exception:
        raise AgentError("Не удалось прочитать последнюю запись.")
    entry_id = payload.get("entry_id")
    before = payload.get("before") or {}
    date = datetime.date.fromisoformat(payload.get("date"))
    _check_open(conn, date)
    entry = _entry_for(conn, int(payload.get("vehicle_id")), date, ensure=False)
    if entry is None:
        raise AgentError("Строка ежедневника уже не найдена.")
    changes = {}
    for key in ("mileage", "received", "hours", "waybill_no", "activity"):
        if key in before:
            changes[key] = before[key]
    store.update_entry(conn, entry["id"], **changes)
    core_db.set_state(conn, _UNDO_KEY, "")
    core_actions.log_action(
        conn,
        "remote_daily_undo",
        target=payload.get("date", ""),
        detail="Отмена последней записи с телефона",
        section="Ежедневник",
        ok=True,
        user=user,
        role=role,
    )
    return "Последняя запись отменена: %s." % date.strftime("%d.%m.%Y")


def summary_text(conn, parsed):
    date = parsed.get("date") or _today()
    vehicle = parsed.get("vehicle")
    vehicles = [vehicle] if vehicle else [v for v in _vehicles(conn) if not v["is_equipment"]]
    lines = ["Сводка за %s:" % date.strftime("%d.%m.%Y")]
    found = False
    for item in vehicles:
        entry = _entry_for(conn, item["vehicle_id"], date, ensure=False)
        if entry is None or not entry["has_data"]:
            continue
        found = True
        lines.append(
            "• %s: пробег %s км, залито %s л, остаток %s л%s"
            % (
                _vehicle_text(item),
                _fmt(entry["mileage"]),
                _fmt(entry["received"]),
                _fmt(entry["fuel_end"]),
                ("; " + entry["activity"]) if entry["activity"] else "",
            )
        )
    if not found:
        lines.append("данных нет.")
    return "\n".join(lines)
