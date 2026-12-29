# -*- coding: utf-8 -*-
"""
Разбор ежедневного ГСМ по содержимому таблиц.

ИЗМЕНЕНО:
- detect_table_layout / parse_equipment_data
- поиск колонок по ключевым словам в шапке
- значения как в Excel; проверки ручных округлений и ДЭС
"""
from __future__ import annotations

import calendar
import re
from datetime import date
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

MONTHS = [
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
]
MONTHS_CAP = [m.capitalize() for m in MONTHS]

DEFAULT_COLS = {
    "date": 1, "fuel": 2, "norm_km": 4, "norm_moto": 5,
    "odo_start": 6, "start_fuel": 7, "income": 8, "odo_cur": 9,
    "moto": 10, "km": 11, "spend": 12, "spend_fact": 13, "end_fuel": 14,
}


def n(x, default=0.0):
    if x is None or x == "":
        return default
    try:
        return float(x)
    except (TypeError, ValueError):
        return default


def is_formula(v):
    return isinstance(v, str) and v.startswith("=")


def norm_plate(s):
    s = str(s or "").upper().replace("RUS", "")
    return re.sub(r"[^0-9A-ZА-ЯЁ]", "", s)


def norm_text(s):
    s = str(s or "").upper().replace("Ё", "Е")
    s = s.replace('"', " ").replace("«", " ").replace("»", " ").replace("'", " ")
    return re.sub(r"\s+", " ", s).strip()


def compact(s):
    return re.sub(r"[^0-9A-ZА-ЯЁ]", "", norm_text(s))


def plate_from_title(title):
    title = str(title or "")
    m = re.search(r"гос\.?\s*номер\s+(.+?)\s*$", title, flags=re.I)
    return m.group(1).strip() if m else ""


def period_from_text(text):
    text = str(text or "")
    year = None
    m = re.search(r"(20\d{2})", text)
    if m:
        year = int(m.group(1))
    month = None
    low = text.lower()
    for i, name in enumerate(MONTHS, start=1):
        if name in low:
            month = i
            break
    return year, month


def resolve_period(units, path=None):
    """
    Период: сначала по реальным датам в карточках, иначе по тексту «за июль…».
    Так месяц в СКФ обновляется, даже если в A6 забыли поменять название месяца.
    """
    from collections import Counter

    date_votes = []
    text_votes = []
    for u in units:
        sd = u.get("sample_date")
        if sd is not None and hasattr(sd, "year") and hasattr(sd, "month"):
            date_votes.append((int(sd.year), int(sd.month)))
        y, m = period_from_text(u.get("period"))
        if y and m:
            text_votes.append((y, m))
    if path:
        y, m = period_from_text(Path(path).name)
        if y and m:
            text_votes.append((y, m))

    votes = date_votes if date_votes else text_votes
    if not votes:
        return None, None, None
    (year, month), _ = Counter(votes).most_common(1)[0]

    period_src = None
    for u in units:
        y, m = period_from_text(u.get("period"))
        if y == year and m == month:
            period_src = u.get("period")
            break
    if not period_src:
        period_src = "за {0} {1}года".format(MONTHS[month - 1], year)
    return year, month, period_src


def is_trimmer_unit(rec_or_title) -> bool:
    if isinstance(rec_or_title, dict):
        t = "{0} {1} {2}".format(
            rec_or_title.get("title", ""),
            rec_or_title.get("sheet", ""),
            rec_or_title.get("plate", ""),
        )
    else:
        t = str(rec_or_title or "")
    low = t.lower()
    return "триммер" in low or "ggt-2500" in low.replace(" ", "")


def mark_from_title(title):
    """
    Марка/модель из заголовка карточки.
    Примеры:
      «... а/м УАЗ Патриот гос.номер ...»
      «... на автотранспорт  УАЗ Профи гос.номер ...»
      «... автотранспорт Ш. НИВА 212300-55 гос.номер ...»
    """
    title = str(title or "")
    m = re.search(r"а/\s*м\s+(.+?)\s+гос", title, flags=re.I)
    if m:
        return m.group(1).strip()
    m = re.search(
        r"автотранспорт[а]?\s+(.+?)\s+гос\.?\s*номер",
        title,
        flags=re.I,
    )
    if m:
        return m.group(1).strip(" -–—\t")
    m = re.search(r"автотранспорт[а]?\s+(.+?)\s*$", title, flags=re.I)
    if m:
        part = m.group(1).strip(" -–—\t")
        part = re.split(r"\s+гос", part, maxsplit=1, flags=re.I)[0].strip()
        return part
    return ""


def resolve_mark(unit, catalog=None):
    """
    Марка для отчёта: ежедневник → бланк по номеру → похожая из бланка.
    """
    mark = (unit.get("mark") or "").strip() if isinstance(unit, dict) else ""
    if not mark and isinstance(unit, dict):
        mark = mark_from_title(unit.get("title")).strip()
    if mark:
        return mark
    catalog = catalog or []
    plate = unit.get("plate") if isinstance(unit, dict) else None
    who = unit.get("sheet") if isinstance(unit, dict) else None
    for item in catalog:
        if find_unit([unit] if isinstance(unit, dict) else [], plate=item.get("plate"), who=item.get("who") or item.get("mark")):
            if item.get("mark"):
                return str(item.get("mark")).strip()
    # сверка с заполненными строками бланка по тексту марки в title
    title_c = compact(unit.get("title") if isinstance(unit, dict) else "")
    if title_c:
        for item in catalog:
            m = str(item.get("mark") or "").strip()
            if not m:
                continue
            if compact(m) and compact(m) in title_c:
                return m
    return mark or ""


def weekdays_of(year, month):
    last = calendar.monthrange(year, month)[1]
    return [d for d in range(1, last + 1) if date(year, month, d).weekday() < 5]


def looks_like_daily_card(ws):
    for r in range(1, 8):
        a = str(ws.cell(r, 1).value or "").lower()
        if "учета расхода топлива" in a or "анализ учета расхода" in a:
            return True
    return False


def cell_num(ws, wsv, r, c):
    try:
        x = wsv.cell(r, c).value if wsv is not None else None
        if isinstance(x, (int, float)):
            return float(x)
        raw = ws.cell(r, c).value
        if isinstance(raw, (int, float)):
            return float(raw)
    except Exception:
        return None
    return None


def num0(x):
    return 0.0 if x is None else float(x)


def decimals_from_format(fmt) -> int:
    """Сколько цифр после запятой в формате Excel (0.00 → 2, 0.000 → 3)."""
    s = str(fmt or "")
    if not s or s.lower() in ("general", "@"):
        return 0
    s = s.split(";")[0]
    m = re.search(r"\.(0+)", s)
    if m:
        return len(m.group(1))
    m = re.search(r"\.(#+)", s)
    if m:
        return len(m.group(1))
    return 0


def detect_unit_decimals(ws, layout) -> int:
    """Число знаков после запятой «как видно» в карточке (0.00 / 0.000)."""
    from collections import Counter

    cols = layout["cols"]
    votes = []
    for cname in ("spend", "end_fuel", "start_fuel", "income"):
        c = cols.get(cname)
        if not c:
            continue
        for r in range(layout["data_start"], min(layout["data_start"] + 5, layout["data_end"] + 1)):
            d = decimals_from_format(ws.cell(r, c).number_format)
            if d > 0:
                votes.append(d)
    if not votes:
        return 2
    best = max(Counter(votes).items(), key=lambda kv: (kv[1], kv[0]))[0]
    return int(best) if best in (1, 2, 3, 4) else 2


def round_vis(x, decimals):
    if x is None:
        return None
    try:
        return round(float(x), int(decimals))
    except (TypeError, ValueError):
        return x


def excel_num_format(decimals: int) -> str:
    d = max(0, int(decimals))
    if d <= 0:
        return "0"
    return "0." + ("0" * d)


def apply_formula_fix(start_fuel, income, spend, end_fuel, decimals, issues):
    """
    Главная формула сверки: конец = начало + приход − расход.
    В отчёт всегда кладём результат формулы (как при проверке).
    Если в карточке было иначе / число вместо формулы — пишем в журнал.
    """
    bal = round_vis(num0(start_fuel) + num0(income) - num0(spend), decimals)
    end = round_vis(end_fuel, decimals)
    fixes = []
    eps = 0.001 if decimals <= 2 else (0.5 * (10 ** (-decimals)))
    if end is None or abs(num0(bal) - num0(end)) > eps:
        fixes.append(
            {
                "type": "formula_fixed",
                "message": "Исправлено по формуле: остаток = начало+приход−расход",
                "table_end": end,
                "calc": bal,
                "delta": (None if end is None else num0(bal) - num0(end)),
            }
        )
    elif any(i.get("type") == "hardcoded_end" for i in (issues or [])):
        fixes.append(
            {
                "type": "formula_ok_value",
                "message": "В карточке число вместо формулы остатка; для отчёта взято по формуле (совпало)",
                "calc": bal,
                "table_end": end,
            }
        )
    return bal, fixes


def _header_blob(ws, max_row=12, max_col=16):
    cols = {}
    for c in range(1, max_col + 1):
        parts = []
        for r in range(1, max_row + 1):
            v = ws.cell(r, c).value
            if v is not None and not isinstance(v, (int, float)):
                parts.append(str(v).lower())
        cols[c] = " ".join(parts)
    return cols


def detect_table_layout(ws):
    """ИЗМЕНЕНО: структура таблицы + колонки по ключевым словам шапки."""
    cols = dict(DEFAULT_COLS)
    blobs = _header_blob(ws)
    for c, text in blobs.items():
        if "спидометр" in text and ("начало" in text or "остаток" in text):
            cols["odo_start"] = c
        if "остаток на начало" in text and "спидометр" not in text:
            cols["start_fuel"] = c
        if "приход" in text:
            cols["income"] = c
        if "общий пробег" in text or ("пробег за" in text):
            cols["km"] = c
        if "расход норма" in text or "норма л" in text:
            cols["spend"] = c
        if "фактически" in text:
            cols["spend_fact"] = c
        if "остаток на конец" in text:
            cols["end_fuel"] = c
        if ("спец" in text and "час" in text) or "мото" in text:
            cols["moto"] = c
        if "вид топлива" in text:
            cols["fuel"] = c
        if text.strip() == "дата" or text.startswith("дата"):
            cols["date"] = c

    total_row = 43
    for r in range(35, 60):
        for c in range(1, 8):
            if str(ws.cell(r, c).value or "").strip().upper() == "ИТОГО":
                total_row = r

    data_start = 12
    date_col = cols.get("date", 1)
    for r in range(8, 20):
        v = ws.cell(r, date_col).value
        if v is None:
            continue
        if hasattr(v, "day") or (isinstance(v, (int, float)) and 1 <= float(v) <= 31):
            data_start = r
            break
    return {
        "header_rows": list(range(1, data_start)),
        "data_start": data_start,
        "data_end": total_row - 1,
        "total_row": total_row,
        "cols": cols,
    }


def classify_spend(ws, layout=None):
    layout = layout or detect_table_layout(ws)
    cols = layout["cols"]
    r0 = layout["data_start"]
    l0 = ws.cell(r0, cols["spend"]).value
    d0 = n(ws.cell(r0, cols.get("norm_km", 4)).value)
    e0 = n(ws.cell(r0, cols.get("norm_moto", 5)).value)
    if is_formula(l0):
        f = str(l0).upper().replace(" ", "")
        e_ref = f"{get_column_letter(cols.get('norm_moto', 5))}{r0}"
        k_ref = f"{get_column_letter(cols['km'])}{r0}"
        d_ref = f"{get_column_letter(cols.get('norm_km', 4))}{r0}"
        if e_ref in f and (k_ref in f or d_ref in f):
            return "km_plus_moto"
        if e_ref in f or f"E{r0}" in f:
            return "moto_only"
        return "km_only"
    if e0 and d0:
        return "km_plus_moto"
    if e0 and not d0:
        return "moto_only"
    return "km_only"


def is_des_unit(rec_or_title) -> bool:
    if isinstance(rec_or_title, dict):
        t = f"{rec_or_title.get('title', '')} {rec_or_title.get('sheet', '')}"
    else:
        t = str(rec_or_title or "")
    return "дэс" in t.lower()


def check_manual_rounding(ws, wsv, layout, start_fuel, income, spend, end_fuel):
    """Проверка главной формулы: остаток = начало + приход − расход."""
    issues = []
    bal = num0(start_fuel) + num0(income) - num0(spend)
    end = num0(end_fuel)
    if abs(bal - end) > 0.001:
        issues.append(
            {
                "type": "balance_mismatch",
                "message": "Остаток на конец ≠ начало+приход−расход (формула сверки)",
                "calc": bal,
                "table_end": end,
                "delta": end - bal,
            }
        )
    end_c = layout["cols"]["end_fuel"]
    for r in range(layout["data_start"], layout["data_end"] + 1):
        raw = ws.cell(r, end_c).value
        if raw is None or is_formula(raw) or not isinstance(raw, (int, float)):
            continue
        prev_f = is_formula(ws.cell(r - 1, end_c).value) if r > layout["data_start"] else False
        next_f = is_formula(ws.cell(r + 1, end_c).value) if r < layout["data_end"] else False
        if prev_f or next_f:
            issues.append(
                {
                    "type": "hardcoded_end",
                    "message": "Остаток на конец (строка {0}) — число вместо формулы".format(r),
                    "row": r,
                    "value": float(raw),
                    "cell": "{0}!{1}{2}".format(ws.title, get_column_letter(end_c), r),
                }
            )
    return issues


def parse_equipment_data(ws, wsv=None):
    """ИЗМЕНЕНО: парсер карточки — шапка, даты, итоги, ключевые поля."""
    if wsv is None:
        wsv = ws
    layout = detect_table_layout(ws)
    cols = layout["cols"]
    kind = classify_spend(ws, layout)

    title = ws.cell(5, 1).value
    for r in range(1, 8):
        v = ws.cell(r, 1).value
        if v and "топлив" in str(v).lower():
            title = v
            break
    period = ws.cell(6, 1).value
    for r in range(1, 10):
        v = ws.cell(r, 1).value
        if v and re.search(r"за\s+\w+\s+20\d{2}", str(v), flags=re.I):
            period = v
            break

    r0, r1 = layout["data_start"], layout["data_end"]
    fuel = str(ws.cell(r0, cols["fuel"]).value or "").strip()
    days, flags = [], {}
    sample_date = None
    for r in range(r0, r1 + 1):
        dt = ws.cell(r, cols["date"]).value
        income = num0(cell_num(ws, wsv, r, cols["income"]))
        moto = num0(cell_num(ws, wsv, r, cols["moto"]))
        km = num0(cell_num(ws, wsv, r, cols["km"]))
        spend = num0(cell_num(ws, wsv, r, cols["spend"]))
        tank = cell_num(ws, wsv, r, cols["end_fuel"])
        day = None
        if dt is not None:
            try:
                if hasattr(dt, "day"):
                    day = dt.day
                    if sample_date is None and hasattr(dt, "year"):
                        sample_date = dt
                else:
                    day = int(dt)
            except Exception:
                day = None
            if day is not None:
                flags[day] = 1 if (km > 0 or moto > 0) else 0
        days.append(
            {
                "row": r, "day": day, "income": income, "km": km,
                "moto": moto, "spend": spend, "tank": tank,
                "on_line": 1 if (km > 0 or moto > 0) else 0,
            }
        )

    tr = layout["total_row"]

    def total_or_sum(col, day_key):
        x = cell_num(ws, wsv, tr, col)
        return x if x is not None else sum(d[day_key] for d in days)

    start_fuel = num0(cell_num(ws, wsv, r0, cols["start_fuel"]))
    odo_start = num0(cell_num(ws, wsv, r0, cols["odo_start"]))
    income = total_or_sum(cols["income"], "income")
    spend = total_or_sum(cols["spend"], "spend")
    odo_end = cell_num(ws, wsv, tr, cols["odo_cur"])
    if odo_end is None:
        odo_end = num0(cell_num(ws, wsv, r1, cols["odo_cur"]))
    km = total_or_sum(cols["km"], "km")
    moto = total_or_sum(cols["moto"], "moto")
    end_fuel = cell_num(ws, wsv, tr, cols["end_fuel"])
    if end_fuel is None:
        end_fuel = num0(cell_num(ws, wsv, r1, cols["end_fuel"]))

    plate = plate_from_title(title)
    decimals = detect_unit_decimals(ws, layout)
    start_fuel = round_vis(start_fuel, decimals)
    income = round_vis(income, decimals)
    spend = round_vis(spend, decimals)
    end_fuel = round_vis(end_fuel, decimals)

    manual_issues = check_manual_rounding(
        ws, wsv, layout, start_fuel, income, spend, end_fuel
    )
    end_fuel, formula_fixes = apply_formula_fix(
        start_fuel, income, spend, end_fuel, decimals, manual_issues
    )
    cache_missing = (
        cell_num(ws, wsv, tr, cols["spend"]) is None
        and is_formula(ws.cell(tr, cols["spend"]).value)
    )
    return {
        "sheet": ws.title,
        "title": title,
        "period": period,
        "kind": kind,
        "fuel": fuel,
        "plate": plate,
        "plate_n": norm_plate(plate),
        "start_fuel": start_fuel,
        "income": income,
        "odo_start": odo_start,
        "odo_end": odo_end,
        "km": km,
        "moto": moto,
        "spend": spend,
        "end_fuel": end_fuel,
        "decimals": decimals,
        "flags": flags,
        "days": days,
        "total_row": tr,
        "layout": layout,
        "cache_missing": cache_missing,
        "is_des": is_des_unit({"title": title, "sheet": ws.title}),
        "manual_issues": manual_issues,
        "formula_fixes": formula_fixes,
        "sample_date": sample_date,
        "mark": mark_from_title(title) or "",
    }


read_unit = parse_equipment_data


def find_unit(units, plate=None, who=None):
    """
    Сопоставление только по госномеру (и ФИО/марке — лишь для развилки
    одинаковых номеров). Если номер задан и не найден — None.
    Нельзя подбирать «чужую» карточку только по марке/модели: иначе
    удалённый номер не должен цепляться к другой машине, а новый номер — к Уралу.
    """
    p = norm_plate(plate)
    if p:
        exact = [u for u in units if u["plate_n"] == p]
        if len(exact) == 1:
            return exact[0]
        if len(exact) > 1 and who:
            who_c = compact(who)
            hits = [u for u in exact if who_c and who_c in compact(u["title"])]
            if len(hits) == 1:
                return hits[0]
        want = re.findall(r"\d+", p)
        if want:
            hits = [u for u in units if re.findall(r"\d+", u["plate_n"] or "")[:1] == want[:1]]
            if len(hits) == 1:
                return hits[0]
            if len(hits) > 1 and who:
                who_c = compact(who)
                sub = [u for u in hits if who_c and who_c in compact(u["title"])]
                if len(sub) == 1:
                    return sub[0]
        # номер был — не найден: не ищем «похожих» по марке
        return None
    if who:
        who_c = compact(who)
        if who_c:
            hits = [u for u in units if who_c in compact(u["title"])]
            if len(hits) == 1:
                return hits[0]
    return None


def load_daily(path: Path, log=None, on_progress=None):
    if log:
        log.step(f"Открываю ежедневный файл: {path.name}")
    try:
        wb = load_workbook(path, data_only=False)
        wbv = load_workbook(path, data_only=True)
    except Exception as e:
        if log:
            log.error(f"Не удалось открыть Excel: {e}", where=str(path))
        raise

    candidates = []
    for sheet_index, name in enumerate(wb.sheetnames):
        if name == "свод":
            continue
        ws = wb[name]
        if not (
            looks_like_daily_card(ws)
            or ws["A12"].value is not None
            or ws["G12"].value is not None
        ):
            continue
        candidates.append((sheet_index, ws))

    units, period_texts = [], []
    total = max(len(candidates), 1)
    for i, (sheet_index, ws) in enumerate(candidates):
        if on_progress:
            on_progress(int(5 + 40 * i / total), f"Разбор «{ws.title}»")
        try:
            if ws["A12"].value is None and ws["G12"].value is None and not looks_like_daily_card(ws):
                continue
            wsv = wbv[ws.title] if ws.title in wbv.sheetnames else ws
            rec = parse_equipment_data(ws, wsv)
            rec["sheet_index"] = sheet_index
            units.append(rec)
            if rec.get("period"):
                period_texts.append(rec["period"])
            if log:
                log.info(
                    f"карточка «{rec['sheet']}»: остаток={rec['start_fuel']} "
                    f"приход={rec['income']} расход={rec['spend']} конец={rec['end_fuel']} "
                    f"знаков={rec.get('decimals', 2)}"
                )
            if log and rec.get("cache_missing"):
                log.warn(
                    "Нет сохранённого ИТОГО в Excel (откройте файл и сохраните).",
                    where=rec["sheet"],
                )
            for iss in rec.get("manual_issues") or []:
                if log:
                    log.warn(iss.get("message", "Проблема формулы"), where=rec["sheet"], detail=str(iss))
                    log.manual_edit(rec["sheet"], iss)
            for fx in rec.get("formula_fixes") or []:
                if log:
                    log.step(
                        "{0}: {1}".format(rec["sheet"], fx.get("message", "формула"))
                    )
                    if fx.get("type") == "formula_fixed":
                        log.manual_edit(rec["sheet"], fx)
        except Exception as e:
            if log:
                log.error(f"Ошибка разбора «{ws.title}»: {e}", where=ws.title)
            continue

    year, month, period_src = resolve_period(units, path=path)
    # жёстко: порядок как вкладки в Excel
    units.sort(key=lambda u: u.get("sheet_index", 10**9))
    if log:
        log.step(f"Найдено карточек: {len(units)}")
        order_txt = " → ".join(str(u.get("sheet") or "") for u in units)
        log.info("Порядок листов: {0}".format(order_txt))
        if year and month:
            log.step(f"Период: {MONTHS[month - 1]} {year}")
        else:
            log.warn("Не удалось разобрать период", detail=str(period_texts[:3]))
    if on_progress:
        on_progress(50, f"Разобрано единиц: {len(units)}")
    return {
        "path": str(path),
        "units": units,
        "period_src": period_src,
        "year": year,
        "month": month,
        "weekdays": weekdays_of(year, month) if year and month else [],
        "sheet_order": [u.get("sheet") for u in units],
    }


def find_daily_file(folder: Path) -> Path:
    skip_names = {
        "отчет гсм итог за месяц.xlsx",
        "отчет авто скф   по чеченской республике.xlsx",
        "журнал ошибок и предупреждений.xlsx",
        "журнал работы.xlsx",
    }
    hits = []
    for p in folder.iterdir():
        if not p.is_file() or p.suffix.lower() != ".xlsx":
            continue
        if p.name.startswith("~") or p.name.startswith("."):
            continue
        if p.name.lower() in skip_names or p.name.lower().startswith("журнал"):
            continue
        try:
            wb = load_workbook(p, read_only=True, data_only=True)
            ok = False
            for name in wb.sheetnames:
                if name == "свод":
                    ok = True
                    break
                for row in wb[name].iter_rows(min_row=5, max_row=5, min_col=1, max_col=1, values_only=True):
                    if "учета расхода топлива" in str(row[0] or "").lower():
                        ok = True
            wb.close()
            if ok:
                hits.append(p)
        except Exception:
            continue
    if not hits:
        raise FileNotFoundError(f"В папке «{folder}» нет файла ежедневного ГСМ (.xlsx).")
    named = [p for p in hits if "гсм" in p.name.lower() and "ежеднев" in p.name.lower()]
    return named[0] if named else max(hits, key=lambda p: p.stat().st_mtime)
