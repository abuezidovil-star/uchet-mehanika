# -*- coding: utf-8 -*-
"""
Отчёт ГСМ итог за месяц.

- строки = листы ежедневника (порядок как в файле), без ДЭС;
- строки бланка добавляются / убираются под состав;
- ИТОГО сразу под последней единицей, SUM на весь диапазон;
- оформление новых строк копируется с рабочей строки бланка.
"""
from __future__ import annotations

from copy import copy
from pathlib import Path

from openpyxl.utils import get_column_letter

from gsm_source import (
    MONTHS,
    find_unit,
    is_des_unit,
    is_trimmer_unit,
    mark_from_title,
    norm_plate,
    resolve_mark,
)
from template_utils import create_from_template
from drivers_store import driver_for, ensure_drivers_file, load_drivers

GSM_FIRST = 7
GSM_BASE_LAST = 22  # в бланке 16 строк
GSM_BASE_TOTAL = 23
GSM_MAX_COL = 26


def gsm_title(year, month):
    return (
        " Отчет по работе автотранспорта и использование ГСМ за "
        "{0} {1} г.  ".format(MONTHS[month - 1], year)
    )


def _set_num(cell, value, decimals=2):
    if value is None:
        cell.value = None
        return
    try:
        cell.value = round(float(value), int(decimals))
    except (TypeError, ValueError):
        cell.value = value
        return
    d = max(0, int(decimals))
    cell.number_format = "0" if d <= 0 else ("0." + ("0" * d))


def _copy_row_style(ws, src_row, dst_row, max_col=GSM_MAX_COL):
    for c in range(1, max_col + 1):
        s = ws.cell(src_row, c)
        d = ws.cell(dst_row, c)
        if s.has_style:
            d.font = copy(s.font)
            d.border = copy(s.border)
            d.fill = copy(s.fill)
            d.number_format = s.number_format
            d.protection = copy(s.protection)
            d.alignment = copy(s.alignment)
    try:
        h = ws.row_dimensions[src_row].height
        if h is not None:
            ws.row_dimensions[dst_row].height = h
    except Exception:
        pass


def _clear_gsm_row(rp, r):
    for c in range(1, GSM_MAX_COL + 1):
        rp.cell(r, c).value = None


def _read_template_identity(rp):
    cat = []
    for r in range(GSM_FIRST, GSM_BASE_LAST + 1):
        who = rp.cell(r, 2).value
        mark = rp.cell(r, 3).value
        plate = rp.cell(r, 4).value
        if plate or who:
            cat.append({"who": who, "mark": mark, "plate": plate, "plate_n": norm_plate(plate)})
    return cat


def _is_equipment_slot(item):
    plate = str(item.get("plate") or "")
    who = str(item.get("who") or "")
    if is_trimmer_unit(plate) or is_trimmer_unit(who):
        return True
    low = (plate + " " + who).lower()
    if "зубр" in low or "ggt" in low or "бензотриммер" in low:
        return True
    return False


def _catalog_exact(u, catalog):
    """Только точное совпадение госномера (без «похоже по цифрам»)."""
    pn = norm_plate(u.get("plate"))
    if not pn:
        return None
    for item in catalog:
        if _is_equipment_slot(item):
            continue
        if norm_plate(item.get("plate")) == pn:
            return item
    return None


def _identity_for_unit(u, catalog, drivers=None):
    """
    Госномер всегда из ежедневника (чтобы порядок листов читался верно).
    ФИО/марка — из бланка только при ТОЧНОМ совпадении номера, иначе из карточки / водители.xlsx.
    """
    drivers = drivers or {}
    plate = (u.get("plate") or u.get("sheet") or "").strip()
    daily_mark = resolve_mark(u, catalog)
    item = _catalog_exact(u, catalog)
    if item:
        who = driver_for(plate, drivers, default=item.get("who") or "")
        mark = (item.get("mark") or daily_mark or "").strip()
        return who, mark, plate
    who = driver_for(plate, drivers, default="")
    mark = daily_mark or ""
    return who, mark, plate


def _build_roster(units, catalog, log=None, drivers=None):
    """Порядок = порядок вкладок ежедневника (без ДЭС)."""
    drivers = drivers or {}
    active = sorted(
        [u for u in units if not is_des_unit(u)],
        key=lambda u: (u.get("sheet_index", 10**9), str(u.get("sheet") or "")),
    )
    trim_slots = [i for i in catalog if _is_equipment_slot(i)]
    trim_i = 0
    ordered = []

    for u in active:
        if is_trimmer_unit(u):
            if trim_i < len(trim_slots):
                item = trim_slots[trim_i]
                trim_i += 1
                who = item.get("who") or ""
                mark = item.get("mark") or resolve_mark(u, catalog) or "Бензотриммер"
                plate = item.get("plate") or u.get("plate") or u.get("sheet") or ""
            else:
                who, mark, plate = _identity_for_unit(u, [], drivers=drivers)
                mark = mark or "Бензотриммер"
                if log:
                    log.step("В отчёт ГСМ добавлен новый лист: {0}".format(u.get("sheet")))
            ordered.append({"unit": u, "who": who, "mark": mark, "plate": plate})
            continue

        who, mark, plate = _identity_for_unit(u, catalog, drivers=drivers)
        item = _catalog_exact(u, catalog)
        if not item and log:
            log.step("В отчёт ГСМ добавлен новый лист: {0}".format(u.get("sheet")))
            if not who:
                log.info("ФИО пусто — укажите в водители.xlsx для {0}".format(plate))
        ordered.append({"unit": u, "who": who, "mark": mark, "plate": plate})

    for i in catalog:
        if _is_equipment_slot(i):
            continue
        # убран = нет ТОЧНОГО номера в ежедневнике
        pn = norm_plate(i.get("plate"))
        if not pn:
            continue
        if not any(norm_plate(u.get("plate")) == pn for u in active):
            if log and i.get("plate"):
                log.step("Убран из отчёта ГСМ (нет в ежедневнике): {0}".format(i.get("plate")))

    # финальная страховка порядка
    ordered.sort(key=lambda x: (x["unit"].get("sheet_index", 10**9), str(x["unit"].get("sheet") or "")))

    if log:
        log.step(
            "Порядок строк ГСМ: {0}".format(
                " → ".join(str(x["unit"].get("sheet") or "") for x in ordered)
            )
        )
    return ordered


def _ensure_data_rows(rp, needed, log=None):
    """
    Подгоняет число рабочих строк под needed.
    Возвращает (last_data_row, total_row).
    """
    base_slots = GSM_BASE_LAST - GSM_FIRST + 1  # 16
    style_src = GSM_FIRST
    if needed < 1:
        needed = 0

    if needed > base_slots:
        extra = needed - base_slots
        # вставить перед строкой ИТОГО — подписи ниже сдвинутся
        rp.insert_rows(GSM_BASE_TOTAL, amount=extra)
        for i in range(extra):
            r = GSM_BASE_LAST + 1 + i
            _copy_row_style(rp, style_src, r)
            _clear_gsm_row(rp, r)
        if log:
            log.step("ГСМ: добавлено строк бланка: {0}".format(extra))
        last = GSM_FIRST + needed - 1
        total = last + 1
    elif needed < base_slots:
        # удалить лишние строки снизу блока — ИТОГО и подписи подтянутся
        remove = base_slots - needed
        if needed == 0:
            # оставить одну пустую строку под шапкой, ИТОГО на 8
            rp.delete_rows(GSM_FIRST, amount=base_slots)
            last = GSM_FIRST - 1
            total = GSM_FIRST
            if log:
                log.step("ГСМ: очищен блок данных (0 единиц)")
        else:
            start_del = GSM_FIRST + needed
            rp.delete_rows(start_del, amount=remove)
            last = GSM_FIRST + needed - 1
            total = last + 1
            if log:
                log.step("ГСМ: убрано лишних строк бланка: {0}".format(remove))
    else:
        last = GSM_BASE_LAST
        total = GSM_BASE_TOTAL

    return last, total


def _write_totals(rp, first, last, total_row):
    """ИТОГО сразу под данными; SUM на весь диапазон единиц."""
    if last < first:
        # нет данных — пустые суммы
        for c in range(1, GSM_MAX_COL + 1):
            if c != 2:
                rp.cell(total_row, c).value = None
        return

    a = get_column_letter
    # все колонки по полному диапазону (пустые ячейки SUM не портят)
    totals = {
        6: "=SUM({0}{1}:{0}{2})".format(a(6), first, last),
        7: "=SUM({0}{1}:{0}{2})".format(a(7), first, last),
        9: "=SUM({0}{1}:{0}{2})".format(a(9), first, last),
        10: "=SUM({0}{1}:{0}{2})".format(a(10), first, last),
        19: "=SUM({0}{1}:{0}{2})".format(a(19), first, last),
        20: "=SUM({0}{1}:{0}{2})".format(a(20), first, last),
        22: "=SUM({0}{1}:{0}{2})".format(a(22), first, last),
        23: "=SUM({0}{1}:{0}{2})".format(a(23), first, last),
        25: "=SUM({0}{1}:{0}{2})".format(a(25), first, last),
        26: "=SUM({0}{1}:{0}{2})".format(a(26), first, last),
    }
    for c, fml in totals.items():
        cell = rp.cell(total_row, c)
        cell.value = fml
        cell.number_format = "0.00"


def _fill_unit_row(rp, r, u, who, mark, plate, npp):
    rp.cell(r, 1).value = npp
    rp.cell(r, 2).value = who
    rp.cell(r, 3).value = mark
    rp.cell(r, 4).value = plate

    dec = int(u.get("decimals") or 2)
    fuel = (u.get("fuel") or "").upper()
    is_dt = fuel.startswith("ДТ")
    for c in (5, 6, 7, 9, 10, 22, 23, 25, 26):
        rp.cell(r, c).value = None

    if is_dt:
        _set_num(rp.cell(r, 7), u["start_fuel"], dec)
        _set_num(rp.cell(r, 10), u["income"], dec)
        _set_num(rp.cell(r, 23), u["spend"], dec)
        _set_num(rp.cell(r, 26), u["end_fuel"], dec)
    else:
        _set_num(rp.cell(r, 6), u["start_fuel"], dec)
        _set_num(rp.cell(r, 9), u["income"], dec)
        _set_num(rp.cell(r, 22), u["spend"], dec)
        _set_num(rp.cell(r, 25), u["end_fuel"], dec)

    if u.get("kind") != "moto_only":
        _set_num(rp.cell(r, 17), u["odo_start"], 0)
        _set_num(rp.cell(r, 18), u["odo_end"], 0)
    else:
        rp.cell(r, 17).value = None
        rp.cell(r, 18).value = None

    _set_num(
        rp.cell(r, 19),
        u["km"],
        0 if float(u.get("km") or 0) == int(float(u.get("km") or 0)) else 2,
    )
    if u.get("kind") != "km_only":
        moto = u.get("moto")
        mdec = 0 if moto is not None and float(moto) == int(float(moto)) else dec
        _set_num(rp.cell(r, 20), moto, mdec)
    else:
        rp.cell(r, 20).value = None


def build_gsm_month(template_path: Path, out_path: Path, daily, log=None, on_progress=None, root=None):
    units = daily["units"]
    if log:
        log.step("Собираю отчёт ГСМ итог за месяц (состав = листы ежедневника)")
    wb, rp = create_from_template(template_path, out_path, sheet_name="Лист1")
    if daily["year"] and daily["month"]:
        rp["A3"] = gsm_title(daily["year"], daily["month"])

    catalog = _read_template_identity(rp)
    app_root = Path(root) if root else Path(template_path).resolve().parent.parent
    seed = [(i.get("plate"), i.get("who") or "", "") for i in catalog if i.get("plate") and not _is_equipment_slot(i)]
    try:
        ensure_drivers_file(app_root, seed_rows=seed[:12] or None)
        drivers = load_drivers(app_root)
        if log and drivers:
            log.info("Справочник водителей: {0} записей".format(len(drivers)))
    except Exception as e:
        drivers = {}
        if log:
            log.warn("Не удалось прочитать водители.xlsx", detail=str(e))

    roster = _build_roster(units, catalog, log=log, drivers=drivers)

    last_data, total_row = _ensure_data_rows(rp, len(roster), log=log)

    if roster:
        for r in range(GSM_FIRST, last_data + 1):
            _clear_gsm_row(rp, r)

    filled = []
    for idx, item in enumerate(roster):
        r = GSM_FIRST + idx
        if on_progress:
            on_progress(55 + int(20 * idx / max(len(roster), 1)), "ГСМ строка {0}".format(r))
        u = item["unit"]
        _fill_unit_row(rp, r, u, item["who"], item["mark"], item["plate"], idx + 1)
        if log:
            log.info("строка {0}: {1}".format(r, u.get("sheet")))
        filled.append(
            {
                "row": r,
                "plate": item["plate"],
                "who": item["who"],
                "sheet": u["sheet"],
                "km": u["km"],
                "moto": u["moto"],
                "spend": u["spend"],
                "end": u["end_fuel"],
            }
        )

    _write_totals(rp, GSM_FIRST, last_data if roster else GSM_FIRST - 1, total_row)

    wb.save(out_path)
    if log:
        log.step("Сохранён: {0} (единиц: {1})".format(out_path.name, len(filled)))
    return {"out": str(out_path), "filled": filled, "total_row": total_row}
