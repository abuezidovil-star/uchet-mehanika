"""Вкладка «Водители»."""

from __future__ import annotations

import sqlite3

from PyQt5.QtWidgets import QLabel, QLineEdit, QTableWidget, QVBoxLayout, QWidget

from fleet.db import delete_voditel, list_voditeli, save_voditel
from fleet.loader import LoaderError, load_voditeli
from ui.common import (
    button_row,
    configure_table,
    confirm,
    fill_table,
    form_dialog,
    selected_id,
    tell,
    wait_cursor,
)


class VoditeliTab(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName("page")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)
        header, self.buttons = button_row(
            [
                ("Добавить", "primary"),
                ("Редактировать", ""),
                ("Удалить", "danger"),
            ]
        )
        title = QLabel("Водители")
        title.setObjectName("pageTitle")
        header.insertWidget(0, title)
        layout.addLayout(header)
        hint = QLabel("Справочник водителей можно дополнять и исправлять.")
        hint.setObjectName("muted")
        layout.addWidget(hint)
        self.empty = QLabel("Справочник пуст. Добавьте строку или загрузите Excel.")
        self.empty.setObjectName("muted")
        layout.addWidget(self.empty)
        self.table = QTableWidget()
        configure_table(self.table)
        self.table.doubleClicked.connect(self.edit_row)
        layout.addWidget(self.table, 1)
        self.buttons["Добавить"].clicked.connect(self.add_row)
        self.buttons["Редактировать"].clicked.connect(self.edit_row)
        self.buttons["Удалить"].clicked.connect(self.delete_row)
        self.refresh()

    def refresh(self) -> None:
        rows = []
        for item in list_voditeli(self.main.conn):
            rows.append(
                (
                    item["id"],
                    [
                        item["fio"],
                        item["snils"] or "",
                        item["vod_udostoverenie"] or "",
                        item["uchastok"] or "",
                    ],
                )
            )
        fill_table(self.table, ["ФИО", "СНИЛС", "ВУ", "Участок"], rows)
        self.empty.setVisible(not rows)

    def add_row(self) -> None:
        data = _driver_form(self, None)
        if data is None:
            return
        save_voditel(self.main.conn, None, data)
        self.refresh()
        self.main.recheck()

    def edit_row(self) -> None:
        row_id = selected_id(self.table)
        if row_id is None:
            tell(self, "Водители", "Выберите строку в таблице.", "warn")
            return
        current = next(item for item in list_voditeli(self.main.conn) if item["id"] == row_id)
        data = _driver_form(self, current)
        if data is None:
            return
        save_voditel(self.main.conn, row_id, data)
        self.refresh()
        self.main.recheck()

    def delete_row(self) -> None:
        row_id = selected_id(self.table)
        if row_id is None:
            tell(self, "Водители", "Выберите строку в таблице.", "warn")
            return
        if not confirm(self, "Удалить водителя", "Удалить выбранного водителя из справочника?", "Удалить"):
            return
        try:
            delete_voditel(self.main.conn, row_id)
        except sqlite3.IntegrityError:
            tell(self, "Водители", "Водитель есть в журнале или путевых листах.", "warn")
            return
        self.refresh()
        self.main.recheck()

    def load_excel(self) -> None:
        try:
            with wait_cursor():
                result = load_voditeli(self.main.conn)
        except LoaderError as exc:
            tell(self, "Загрузка водителей", str(exc), "error")
            return
        self.main.extra_issues = result.issues
        self.main.recheck()
        self.refresh()
        tell(self, "Загрузка водителей", result.summary(), "warn" if result.issues else "info")


def _driver_form(parent, current):
    fio = QLineEdit("" if current is None else current["fio"])
    snils = QLineEdit("" if current is None else current["snils"] or "")
    vu = QLineEdit("" if current is None else current["vod_udostoverenie"] or "")
    uchastok = QLineEdit("" if current is None else current["uchastok"] or "")
    dialog = form_dialog(
        parent,
        "Водитель",
        [
            ("ФИО", fio),
            ("СНИЛС", snils),
            ("Водительское удостоверение", vu),
            ("Участок", uchastok),
        ],
    )
    if dialog.exec_() != dialog.Accepted:
        return None
    name = fio.text().strip()
    if not name:
        tell(parent, "Водители", "Укажите ФИО.", "warn")
        return None
    return {
        "fio": name,
        "snils": snils.text().strip(),
        "vod_udostoverenie": vu.text().strip(),
        "uchastok": uchastok.text().strip(),
    }
