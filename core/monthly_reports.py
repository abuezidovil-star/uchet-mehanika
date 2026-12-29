# -*- coding: utf-8 -*-
"""Формирование месячных отчётов при закрытии месяца.

Выходят два файла:
* «Отчет ГСМ итог за <месяц> <год>.xlsx» — месячный отчёт по шаблону
  проекта D (используется как есть);
* «Приложение № 16 за <месяц> <год>.xlsx» — месячная форма с кодами дней.

Для проекта D берётся временная книга ежедневника со значениями (без
формул), чтобы его разбор не зависел от кэша формул Excel.
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
from pathlib import Path

from core import appendix16_report
from core import daily_export
from core import daily_store as store
from core import paths as core_paths
from core import registry

APP_ROOT = Path(__file__).resolve().parent.parent

D_SOURCE_DIR = APP_ROOT / "sources" / "D_gsm_report"
D_CODE_DIR = D_SOURCE_DIR / "код"
D_SUMMARY_TEMPLATE = (
    D_SOURCE_DIR / "бланки" / "отчет ГСМ итог за месяц.xlsx"
)
D_DRIVERS_SOURCE = D_SOURCE_DIR / "водители.xlsx"


class _SilentLog(object):
    """Заглушка лога проекта D: при закрытии месяца сообщения не нужны."""

    def __getattr__(self, name):
        def _ignore(*_args, **_kwargs):
            return None

        return _ignore


def _drivers_dir():
    base = Path(core_paths.data_dir()) / "gsm_report"
    base.mkdir(parents=True, exist_ok=True)
    target = base / "водители.xlsx"
    if not target.exists() and D_DRIVERS_SOURCE.exists():
        try:
            shutil.copyfile(str(D_DRIVERS_SOURCE), str(target))
        except OSError:
            pass
    return base


def _report_modules():
    code_dir = str(D_CODE_DIR)
    if code_dir not in sys.path:
        sys.path.insert(0, code_dir)
    import gsm_source
    import build_gsm_month

    return gsm_source, build_gsm_month


def _file_names(year, month):
    label = store.month_label(year, month)
    return (
        "Отчет ГСМ итог за %s.xlsx" % label,
        "Приложение № 16 за %s.xlsx" % label,
    )


def generate_month_reports(conn, year, month, out_dir, drivers_dir=None):
    # type: (object, int, int, object, object) -> dict
    """Сформировать оба месячных отчёта в каталоге ``out_dir``."""
    year = int(year)
    month = int(month)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    if not D_SUMMARY_TEMPLATE.is_file():
        raise FileNotFoundError(
            "Не найден бланк отчёта ГСМ: %s" % D_SUMMARY_TEMPLATE
        )
    drivers = Path(drivers_dir) if drivers_dir else _drivers_dir()
    drivers.mkdir(parents=True, exist_ok=True)
    if not (drivers / "водители.xlsx").exists() and D_DRIVERS_SOURCE.exists():
        try:
            shutil.copyfile(
                str(D_DRIVERS_SOURCE), str(drivers / "водители.xlsx")
            )
        except OSError:
            pass
    try:
        registry.write_report_drivers(conn, drivers / "водители.xlsx")
    except Exception:
        # Если реестр ещё не перенесён, остаётся прежний справочник.
        pass

    summary_name, appendix_name = _file_names(year, month)
    summary_path = out_dir / summary_name
    appendix_path = out_dir / appendix_name

    with tempfile.TemporaryDirectory(prefix="uchet_month_report_") as temp_dir:
        daily_path = Path(temp_dir) / "daily_values.xlsx"
        daily_export.export_workbook(
            conn, year, month, str(daily_path), formulas=False
        )
        gsm_source, build_gsm_month = _report_modules()
        log = _SilentLog()
        daily = gsm_source.load_daily(daily_path, log=log)
        if int(daily.get("year") or 0) != year or int(daily.get("month") or 0) != month:
            raise ValueError(
                "Не удалось определить период ежедневника для отчёта: %s %s"
                % (daily.get("year"), daily.get("month"))
            )
        build_gsm_month.build_gsm_month(
            D_SUMMARY_TEMPLATE,
            summary_path,
            daily,
            log=log,
            root=drivers,
        )

    appendix_info = appendix16_report.generate_appendix16(
        conn, year, month, appendix_path
    )
    return {
        "folder": str(out_dir),
        "gsm": str(summary_path),
        "appendix16": str(appendix_path),
        "appendix16_vehicles": appendix_info.get("vehicles", 0),
        "appendix16_unmatched": appendix_info.get("unmatched_plates", []),
    }


__all__ = ["generate_month_reports"]
