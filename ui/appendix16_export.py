# -*- coding: utf-8 -*-
"""Общая выгрузка Приложения № 16 из ежедневника."""

import datetime
import os

from PyQt5.QtCore import QStandardPaths, Qt
from PyQt5.QtWidgets import QApplication, QFileDialog, QMessageBox

from core import appendix16_report
from core import daily_store as store


def report_date_for_month(year, month, today=None):
    """Дата среза: для текущего месяца — сегодня, для прошедшего — конец месяца."""
    today = today or datetime.date.today()
    first = store.first_day(year, month)
    last = store.last_day(year, month)
    if today < first:
        return None
    return min(today, last)


def export_for_month(parent, conn, year, month):
    """Сохранить Приложение № 16 за месяц; вернуть сведения о файле."""
    report_date = report_date_for_month(year, month)
    if report_date is None:
        QMessageBox.warning(
            parent,
            "Приложение № 16",
            "Месяц %s ещё не начался." % store.month_label(year, month),
        )
        return None
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    ) or os.path.expanduser("~")
    folder = os.path.join(documents, "Учёт механика", "Приложение № 16")
    try:
        os.makedirs(folder, exist_ok=True)
    except OSError:
        pass
    default_name = "Приложение № 16 за %s.xlsx" % report_date.strftime(
        "%d.%m.%Y"
    )
    path, _ = QFileDialog.getSaveFileName(
        parent,
        "Выгрузить Приложение № 16",
        os.path.join(folder, default_name),
        "Книга Excel (*.xlsx)",
    )
    if not path:
        return None
    if not path.lower().endswith(".xlsx"):
        path += ".xlsx"
    QApplication.setOverrideCursor(Qt.WaitCursor)
    error = None
    info = None
    try:
        info = appendix16_report.generate_appendix16(
            conn,
            year,
            month,
            path,
            through_date=report_date,
        )
    except Exception as exc:  # noqa: BLE001
        error = str(exc)
    finally:
        QApplication.restoreOverrideCursor()
    if error is not None:
        QMessageBox.critical(parent, "Приложение № 16", error)
        return None
    QMessageBox.information(
        parent,
        "Приложение № 16",
        "Файл сохранён:\n%s\n\nДата отчёта: %s\nМашин: %d"
        % (
            path,
            report_date.strftime("%d.%m.%Y"),
            info.get("vehicles", 0),
        ),
    )
    return {
        "path": path,
        "report_date": report_date,
        "vehicles": info.get("vehicles", 0),
        "info": info,
    }
