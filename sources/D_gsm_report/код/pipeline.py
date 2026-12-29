# -*- coding: utf-8 -*-
"""
Сборка отчётов ГСМ.

Папка программы (рядом с этим файлом лежит каталог «код»):
  Программа отчетов ГСМ/
    Запуск.bat
    код/           — скрипты
    бланки/        — шаблоны Excel
    результаты/    — сюда пишутся отчёты (старые удаляются перед новой сборкой)
"""
from __future__ import annotations

import os
import sys
import traceback
from pathlib import Path

BASE = Path(__file__).resolve().parent  # .../код
sys.path.insert(0, str(BASE))

from build_gsm_month import build_gsm_month
from build_skf_line import build_skf_line
from drivers_store import ensure_drivers_file
from gsm_source import MONTHS, is_des_unit, load_daily
from history_store import save_history_entry
from logbook import LogBook

# Корень программы = родитель папки «код»
ROOT = BASE.parent
OUT = ROOT / "результаты"
BLANKS = ROOT / "бланки"
TEMPLATES = {
    "gsm": BLANKS / "отчет ГСМ итог за месяц.xlsx",
    "skf": BLANKS / "ОТЧЕТ авто.xlsx",
}
JOURNAL = OUT / "журнал ошибок и предупреждений.xlsx"
# история хранится в корне программы
SVC = ROOT


def hide_service():
    """Раньше скрывали служебное — теперь всё в одной видимой папке."""
    return


def open_path(path: Path):
    try:
        os.startfile(str(path))
    except Exception:
        pass


def clear_old_results(log=None):
    """
    Перед новой сборкой удаляет старые файлы в «результаты».
    Если папки нет — создаёт. Если файлы уже удалили вручную — просто пишет заново.
    """
    OUT.mkdir(parents=True, exist_ok=True)
    removed = 0
    for p in list(OUT.iterdir()):
        if p.is_file():
            try:
                p.unlink()
                removed += 1
            except Exception as e:
                if log:
                    log.warn(f"Не удалось удалить старый файл: {p.name}", detail=str(e))
        elif p.is_dir():
            # подпапки тоже чистим
            try:
                import shutil

                shutil.rmtree(p)
                removed += 1
            except Exception as e:
                if log:
                    log.warn(f"Не удалось удалить папку: {p.name}", detail=str(e))
    if log:
        if removed:
            log.step(f"Удалены старые результаты: {removed} шт.")
        else:
            log.step("Папка «результаты» пуста — формирую новые файлы")
    return removed


def run_reports(src, log=None, open_results=True, on_progress=None):
    if log is None:
        log = LogBook()
    src = Path(src)
    result = {
        "ok": False,
        "src": str(src),
        "gsm": None,
        "skf": None,
        "journal": None,
        "errors": 0,
        "warnings": 0,
        "units": [],
        "units_count": 0,
        "period": "",
        "out_dir": str(OUT),
    }

    def prog(pct, msg=""):
        if on_progress:
            try:
                on_progress(int(pct), msg)
            except Exception:
                pass

    try:
        prog(1, "Старт")
        if not src.exists():
            log.error("Файл не найден: {0}".format(src), where="загрузка")
            raise FileNotFoundError(src)

        log.step("Файл загрузки: {0}".format(src.name))
        log.info(str(src))
        log.info("Папка программы: {0}".format(ROOT))
        log.info("Результаты будут здесь: {0}".format(OUT))

        for tpl in TEMPLATES.values():
            if not tpl.exists():
                log.error("Нет бланка: {0}".format(tpl.name), where=str(tpl))
                raise FileNotFoundError(tpl)

        # ИЗМЕНЕНО: всегда чистим старые результаты перед новой сборкой
        prog(3, "Очистка старых результатов")
        clear_old_results(log=log)

        try:
            ensure_drivers_file(ROOT)
        except Exception:
            pass

        daily = load_daily(src, log=log, on_progress=on_progress)
        result["units"] = daily["units"]
        result["units_count"] = len(daily["units"])
        if not daily["units"]:
            log.error("В файле не найдены карточки учёта ГСМ", where=src.name)
            raise RuntimeError("Нет карточек ГСМ")

        year, month = daily["year"], daily["month"]
        if year and month:
            period = "{0} {1}".format(MONTHS[month - 1], year)
        else:
            period = str(daily["period_src"] or "")
        result["period"] = period
        if year and month:
            log.info("Рабочих дней (пн–пт): {0}".format(len(daily["weekdays"])))

        OUT.mkdir(parents=True, exist_ok=True)
        prog(52, "Отчёт ГСМ")
        gsm = build_gsm_month(
            TEMPLATES["gsm"],
            OUT / "отчет ГСМ итог за месяц.xlsx",
            daily,
            log=log,
            on_progress=on_progress,
            root=ROOT,
        )
        prog(75, "Отчёт СКФ")
        skf = build_skf_line(
            TEMPLATES["skf"],
            OUT / "ОТЧЕТ авто.xlsx",
            daily,
            log=log,
            on_progress=on_progress,
        )

        used = {x["sheet"] for x in gsm["filled"] + skf["filled"] if x.get("sheet")}
        for u in daily["units"]:
            sheet = u["sheet"] or ""
            if is_des_unit(u):
                if sheet not in used:
                    log.des_note(
                        sheet,
                        "Карточка ДЭС есть в ежедневнике, в бланках отчётов её нет (как в своде)",
                        detail="остаток={0} расход={1}".format(
                            u.get("start_fuel"), u.get("spend")
                        ),
                    )
                continue
            if sheet in used:
                continue
            title = (u.get("title") or "").lower()
            if "триммер" in title or "триммер" in sheet.lower():
                if not any(x.get("sheet") == sheet for x in gsm["filled"]):
                    log.warn("Триммер не попал в отчёт ГСМ", where=sheet)
            else:
                log.warn("Карточка не использована ни в одном бланке", where=sheet)

        prog(95, "Журнал Excel")
        log.step("Пишу журнал ошибок и предупреждений (Excel)…")
        journal_path = log.create_log_file(JOURNAL)
        log.step("Журнал: {0}".format(journal_path.name))

        result.update(
            {
                "ok": True,
                "gsm": gsm["out"],
                "skf": skf["out"],
                "journal": str(journal_path),
                "errors": len(log.errors),
                "warnings": len(log.warnings),
            }
        )
        save_history_entry(
            SVC,
            file_name=src.name,
            units_count=len(daily["units"]),
            ok=True,
            errors=len(log.errors),
            warnings=len(log.warnings),
            period=period,
            gsm=gsm["out"],
            skf=skf["out"],
        )
        log.step("ГОТОВО — отчёты в папке «результаты»")
        prog(100, "Готово")
        if open_results:
            open_path(OUT)
            open_path(journal_path)

    except Exception as e:
        log.error(str(e), where="запуск", detail=traceback.format_exc())
        try:
            OUT.mkdir(parents=True, exist_ok=True)
            journal_path = log.create_log_file(JOURNAL)
            result["journal"] = str(journal_path)
            if open_results:
                open_path(journal_path)
        except Exception:
            pass
        result["errors"] = len(log.errors)
        result["warnings"] = len(log.warnings)
        save_history_entry(
            SVC,
            file_name=src.name if src else "",
            units_count=result.get("units_count", 0),
            ok=False,
            errors=result["errors"],
            warnings=result["warnings"],
            period=result.get("period", ""),
        )
        prog(100, "Ошибка")

    return result
