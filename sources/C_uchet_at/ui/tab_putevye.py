"""Вкладка «Путевые листы»."""

from __future__ import annotations

import sqlite3
from datetime import date

from PyQt5.QtCore import QDate
from PyQt5.QtWidgets import QComboBox, QDateEdit, QLabel, QLineEdit, QTableWidget, QVBoxLayout, QWidget

from fleet.db import list_putevye, list_tehnika, list_voditeli, next_waybill_number, save_putevoy
from fleet.loader import LoaderError, load_putevye
from ui.common import (
    button_row,
    configure_table,
    fill_table,
    fmt_date,
    form_dialog,
    tell,
    wait_cursor,
)


class PutevyeTab(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName("page")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)
        header, buttons = button_row([("Добавить", "primary")])
        title = QLabel("Путевые листы")
        title.setObjectName("pageTitle")
        header.insertWidget(0, title)
        layout.addLayout(header)
        hint = QLabel("Путевые листы из журнала ГСМ. Новый лист можно добавить вручную.")
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        layout.addWidget(hint)
        self.empty = QLabel("Путевых листов нет. Нажмите «Добавить».")
        self.empty.setObjectName("muted")
        layout.addWidget(self.empty)
        self.table = QTableWidget()
        configure_table(self.table)
        layout.addWidget(self.table, 1)
        buttons["Добавить"].clicked.connect(self.add_row)
        self.refresh()

    def refresh(self) -> None:
        rows = []
        for item in list_putevye(self.main.conn):
            rows.append(
                (
                    item["id"],
                    [
                        item["nomer"] or "",
                        fmt_date(item["data"]),
                        item["uchastok"] or "",
                        item["gosnomer"] or "",
                        item["fio"] or "",
                    ],
                )
            )
        fill_table(self.table, ["Номер ПЛ", "Дата", "Участок", "Госномер", "ФИО"], rows)
        self.empty.setVisible(not rows)

    def add_row(self) -> None:
        data = _waybill_form(self)
        if data is None:
            return
        try:
            save_putevoy(self.main.conn, data)
        except sqlite3.IntegrityError:
            tell(
                self,
                "Путевые листы",
                "Путевой лист с таким номером, участком и датой уже есть.",
                "warn",
            )
            return
        self.refresh()
        self.main.recheck()

    def load_excel(self) -> None:
        try:
            with wait_cursor():
                result = load_putevye(self.main.conn)
        except LoaderError as exc:
            tell(self, "Путевые листы", str(exc), "error")
            return
        self.main.extra_issues = result.issues
        self.main.recheck()
        self.refresh()
        tell(self, "Путевые листы", result.summary(), "warn" if result.issues else "info")


def _waybill_form(parent):
    conn = parent.main.conn
    vehicles = list_tehnika(conn)
    drivers = list_voditeli(conn)
    if not vehicles or not drivers:
        tell(parent, "Путевые листы", "Сначала заполните справочники техники и водителей.", "warn")
        return None
    number = QLineEdit()
    when = QDateEdit()
    when.setCalendarPopup(True)
    when.setDisplayFormat("dd.MM.yyyy")
    when.setDate(QDate.currentDate())
    section = QLineEdit()
    plate = QComboBox()
    for item in vehicles:
        plate.addItem(f"{item['gosnomer']} · {item['model'] or ''}", item["id"])
    fio = QComboBox()
    for item in drivers:
        fio.addItem(item["fio"], item["id"])

    def apply_driver():
        driver = drivers[fio.currentIndex()]
        section.setText(driver["uchastok"] or "")
        number.setText(next_waybill_number(conn, section.text().strip()))

    fio.currentIndexChanged.connect(lambda *_: apply_driver())
    section.editingFinished.connect(
        lambda: number.setText(next_waybill_number(conn, section.text().strip()))
    )
    apply_driver()
    dialog = form_dialog(
        parent,
        "Путевой лист",
        [
            ("Номер ПЛ", number),
            ("Дата", when),
            ("Участок", section),
            ("Госномер", plate),
            ("ФИО", fio),
        ],
    )
    if dialog.exec_() != dialog.Accepted:
        return None
    nomer = number.text().strip()
    if not nomer:
        tell(parent, "Путевые листы", "Укажите номер путевого листа.", "warn")
        return None
    qdate = when.date()
    return {
        "nomer": nomer,
        "data": date(qdate.year(), qdate.month(), qdate.day()).isoformat(),
        "uchastok": section.text().strip(),
        "teh_id": plate.currentData(),
        "vod_id": fio.currentData(),
    }
