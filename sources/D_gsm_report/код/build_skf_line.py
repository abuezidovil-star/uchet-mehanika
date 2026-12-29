# -*- coding: utf-8 -*-
"""
Форма 6 СКФ (выпуск на линию).

- месяц и будни в шапке из периода ежедневника;
- состав и порядок = листы ежедневника (без триммеров и ДЭС);
- строки бланка добавляются / убираются под состав;
- у каждой строки формула AVERAGE как в бланке;
- оформление новых строк копируется с рабочей строки.
"""
from __future__ import annotations

from copy import copy
from pathlib import Path

from openpyxl.utils import get_column_letter

from gsm_source import (
    MONTHS,
    MONTHS_CAP,
    find_unit,
    is_des_unit,
    is_trimmer_unit,
    mark_from_title,
    norm_plate,
    resolve_mark,
)
from template_utils import create_from_template

SKF_FIRST = 17
SKF_BASE_LAST = 28  # в бланке 12 строк
SKF_MAX_COL = 30


def copy_style(src, dst):
    dst.font = copy(src.font)
    dst.border = copy(src.border)
    dst.fill = copy(src.fill)
    dst.number_format = src.number_format
    dst.protection = copy(src.protection)
    dst.alignment = copy(src.alignment)


def average_formula(row):
    parts = [get_column_letter(c) + str(row) for c in range(7, 30)]
    return "=AVERAGE({0})/1*100".format(",".join(parts))


def _copy_row_style(ws, src_row, dst_row, max_col=SKF_MAX_COL):
    for c in range(1, max_col + 1):
        try:
            copy_style(ws.cell(src_row, c), ws.cell(dst_row, c))
        except Exception:
            pass
    try:
        h = ws.row_dimensions[src_row].height
        if h is not None:
            ws.row_dimensions[dst_row].height = h
    except Exception:
        pass


def _read_template_identity(rp):
    cat = []
    for r in range(SKF_FIRST, SKF_BASE_LAST + 1):
        mark = rp.cell(r, 2).value
        kind = rp.cell(r, 3).value
        plate = rp.cell(r, 4).value
        if plate or mark:
            cat.append(
                {
                    "mark": mark,
                    "kind": kind,
                    "plate": plate,
                    "plate_n": norm_plate(plate),
                    "a": rp.cell(r, 1).value,
                    "e": rp.cell(r, 5).value,
                    "f": rp.cell(r, 6).value,
                }
            )
    return cat


def _catalog_exact(u, catalog):
    pn = norm_plate(u.get("plate"))
    if not pn:
        return None
    for item in catalog:
        if norm_plate(item.get("plate")) == pn:
            return item
    return None


def _identity_for_unit(u, catalog):
    """Марка/тип из бланка только при точном номере; номер — из ежедневника."""
    plate = (u.get("plate") or u.get("sheet") or "").strip()
    item = _catalog_exact(u, catalog)
    mark_daily = resolve_mark(u, catalog)
    if item:
        return {
            "mark": (item.get("mark") or mark_daily or "").strip(),
            "kind": item.get("kind") or "",
            "plate": plate,
            "a": item.get("a"),
            "e": item.get("e"),
            "f": item.get("f"),
        }
    return {
        "mark": mark_daily or "",
        "kind": "",
        "plate": plate,
        "a": None,
        "e": "РЭС по Организация",
        "f": "",
    }


def _build_roster(units, catalog, log=None):
    """Порядок = порядок вкладок ежедневника (без ДЭС и триммеров)."""
    active = sorted(
        [
            u
            for u in units
            if (not is_des_unit(u)) and (not is_trimmer_unit(u))
        ],
        key=lambda u: (u.get("sheet_index", 10**9), str(u.get("sheet") or "")),
    )
    ordered = []
    for u in active:
        ident = _identity_for_unit(u, catalog)
        if not _catalog_exact(u, catalog) and log:
            log.step("В отчёт СКФ добавлен новый лист: {0}".format(u.get("sheet")))
        ordered.append({"unit": u, "ident": ident})

    for item in catalog:
        pn = norm_plate(item.get("plate"))
        if not pn:
            continue
        if not any(norm_plate(u.get("plate")) == pn for u in active):
            if log and item.get("plate"):
                log.step("Убран из отчёта СКФ: {0}".format(item.get("plate")))

    ordered.sort(key=lambda x: (x["unit"].get("sheet_index", 10**9), str(x["unit"].get("sheet") or "")))

    if log:
        log.step(
            "Порядок строк СКФ: {0}".format(
                " → ".join(str(x["unit"].get("sheet") or "") for x in ordered)
            )
        )
    return ordered


def _clear_line_row(rp, r):
    for c in range(1, SKF_MAX_COL + 1):
        rp.cell(r, c).value = None


def _ensure_data_rows(rp, needed, log=None):
    """Подгоняет число строк СКФ. Возвращает last_data_row."""
    base_slots = SKF_BASE_LAST - SKF_FIRST + 1  # 12
    style_src = SKF_FIRST
    if needed < 1:
        needed = 0

    if needed > base_slots:
        extra = needed - base_slots
        # вставить после последней строки бланка
        rp.insert_rows(SKF_BASE_LAST + 1, amount=extra)
        for i in range(extra):
            r = SKF_BASE_LAST + 1 + i
            _copy_row_style(rp, style_src, r)
            _clear_line_row(rp, r)
        if log:
            log.step("СКФ: добавлено строк бланка: {0}".format(extra))
        last = SKF_FIRST + needed - 1
    elif needed < base_slots:
        remove = base_slots - needed
        if needed == 0:
            rp.delete_rows(SKF_FIRST, amount=base_slots)
            last = SKF_FIRST - 1
            if log:
                log.step("СКФ: очищен блок данных (0 единиц)")
        else:
            start_del = SKF_FIRST + needed
            rp.delete_rows(start_del, amount=remove)
            last = SKF_FIRST + needed - 1
            if log:
                log.step("СКФ: убрано лишних строк бланка: {0}".format(remove))
    else:
        last = SKF_BASE_LAST

    return last


def _write_header(rp, year, month, wd, log=None):
    month_name = MONTHS[month - 1]
    title = (
        "Отчет по выпуску на линию транспорта и спецтехники в филиале "
        'Республике филиала " Северо-Кавказский" за {0} {1}г.'.format(month_name, year)
    )
    rp["B12"] = title
    rp["G14"] = MONTHS_CAP[month - 1]
    rp["AD8"] = '"__"_______"' + str(year) + " год"

    style_ref = rp.cell(15, 7)
    for col in range(7, 30):
        rp.cell(15, col).value = None
    for i, day in enumerate(wd):
        col = 7 + i
        if col > 29:
            break
        cell = rp.cell(15, col)
        try:
            copy_style(style_ref, cell)
        except Exception:
            pass
        cell.value = int(day)

    if log:
        log.step(
            "СКФ шапка: {0} {1}, будней {2}: {3}".format(
                MONTHS_CAP[month - 1], year, len(wd), ",".join(str(d) for d in wd)
            )
        )


def build_skf_line(template_path: Path, out_path: Path, daily, log=None, on_progress=None):
    units = daily["units"]
    year, month, wd = daily["year"], daily["month"], daily["weekdays"]
    if not year or not month:
        raise RuntimeError("Не разобран период: {0!r}".format(daily.get("period_src")))
    if not wd:
        raise RuntimeError("Нет списка рабочих дней для {0}.{1}".format(month, year))

    if log:
        log.step("Собираю отчёт СКФ (месяц + состав из ежедневника)")
    wb, rp = create_from_template(template_path, out_path, sheet_name="Лист1")

    _write_header(rp, year, month, wd, log=log)

    catalog = _read_template_identity(rp)
    roster = _build_roster(units, catalog, log=log)
    last_data = _ensure_data_rows(rp, len(roster), log=log)

    if roster:
        for r in range(SKF_FIRST, last_data + 1):
            _clear_line_row(rp, r)

    filled = []
    for idx, item in enumerate(roster):
        r = SKF_FIRST + idx
        if on_progress:
            on_progress(78 + int(15 * idx / max(len(roster), 1)), "СКФ строка {0}".format(r))
        u = item["unit"]
        ident = item["ident"]
        rp.cell(r, 1).value = idx + 1
        rp.cell(r, 2).value = ident.get("mark") or ""
        rp.cell(r, 3).value = ident.get("kind") or ""
        rp.cell(r, 4).value = ident.get("plate") or u.get("plate") or ""
        rp.cell(r, 5).value = ident.get("e")
        rp.cell(r, 6).value = ident.get("f")

        flags = u.get("flags") or {}
        for i, col in enumerate(range(7, 30)):
            cell = rp.cell(r, col)
            if i < len(wd):
                cell.value = int(flags.get(wd[i], 0))
            else:
                cell.value = None
        rp.cell(r, 30).value = average_formula(r)
        rp.cell(r, 30).number_format = "0.00"

        worked = sum(1 for d in wd if flags.get(d) == 1)
        if log:
            log.info(
                "строка {0}: {1} → выпуск {2}/{3}".format(
                    r, u.get("sheet"), worked, len(wd)
                )
            )
        filled.append(
            {
                "row": r,
                "plate": rp.cell(r, 4).value,
                "who": rp.cell(r, 2).value,
                "sheet": u.get("sheet"),
                "worked": worked,
                "weekdays": len(wd),
                "km": u.get("km"),
            }
        )

    wb.save(out_path)
    if log:
        log.step("Сохранён: {0} (единиц: {1})".format(out_path.name, len(filled)))
    return {"out": str(out_path), "filled": filled, "weekdays": wd}
