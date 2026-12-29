"""Вкладка «Техника»."""

from __future__ import annotations

import sqlite3

from PyQt5.QtWidgets import QComboBox, QLabel, QLineEdit, QVBoxLayout, QWidget

from fleet.db import delete_tehnika, list_tehnika, save_tehnika
from fleet.loader import LoaderError, load_tehnika, parse_float, parse_int
from ui.common import (
    button_row,
    configure_table,
    fill_table,
    form_dialog,
    fmt_num,
    selected_id,
    tell,
    confirm,
    wait_cursor,
)
from PyQt5.QtWidgets import QTableWidget


class TehnikaTab(QWidget):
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
        title = QLabel("Техника")
        title.setObjectName("pageTitle")
        header.insertWidget(0, title)
        layout.addLayout(header)
        hint = QLabel("Справочник техники можно дополнять и исправлять.")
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
        for item in list_tehnika(self.main.conn):
            rows.append(
                (
                    item["id"],
                    [
                        item["gosnomer"],
                        item["model"] or "",
                        item["vin"] or "",
                        "" if item["god_vypuska"] is None else str(item["god_vypuska"]),
                        fmt_num(item["norma_rashoda"]),
                        item["tip_topliva"] or "",
                    ],
                )
            )
        fill_table(
            self.table,
            ["Госномер", "Модель", "VIN", "Год", "Норма расхода", "Тип топлива"],
            rows,
        )
        self.empty.setVisible(not rows)

    def add_row(self) -> None:
        data = _vehicle_form(self, None)
        if data is None:
            return
        try:
            save_tehnika(self.main.conn, None, data)
        except sqlite3.IntegrityError:
            tell(self, "Техника", "Такой госномер уже есть.", "warn")
            return
        self.refresh()
        self.main.recheck()

    def edit_row(self) -> None:
        row_id = selected_id(self.table)
        if row_id is None:
            tell(self, "Техника", "Выберите строку в таблице.", "warn")
            return
        current = next(item for item in list_tehnika(self.main.conn) if item["id"] == row_id)
        data = _vehicle_form(self, current)
        if data is None:
            return
        try:
            save_tehnika(self.main.conn, row_id, data)
        except sqlite3.IntegrityError:
            tell(self, "Техника", "Такой госномер уже есть.", "warn")
            return
        self.refresh()
        self.main.recheck()

    def delete_row(self) -> None:
        row_id = selected_id(self.table)
        if row_id is None:
            tell(self, "Техника", "Выберите строку в таблице.", "warn")
            return
        if not confirm(self, "Удалить технику", "Удалить выбранную машину из справочника?", "Удалить"):
            return
        try:
            delete_tehnika(self.main.conn, row_id)
        except sqlite3.IntegrityError:
            tell(self, "Техника", "Машина есть в журнале или путевых листах.", "warn")
            return
        self.refresh()
        self.main.recheck()

    def load_excel(self) -> None:
        try:
            with wait_cursor():
                result = load_tehnika(self.main.conn)
        except LoaderError as exc:
            tell(self, "Загрузка техники", str(exc), "error")
            return
        self.main.extra_issues = result.issues
        self.main.recheck()
        self.refresh()
        kind = "warn" if result.issues else "info"
        tell(self, "Загрузка техники", result.summary(), kind)


def _vehicle_form(parent, current):
    gosnomer = QLineEdit("" if current is None else current["gosnomer"])
    model = QLineEdit("" if current is None else current["model"] or "")
    vin = QLineEdit("" if current is None else current["vin"] or "")
    year = QLineEdit("" if current is None or current["god_vypuska"] is None else str(current["god_vypuska"]))
    norma = QLineEdit("" if current is None or current["norma_rashoda"] is None else str(current["norma_rashoda"]))
    fuel = QComboBox()
    fuel.setEditable(True)
    fuel.addItems(["АИ-92", "АИ-95", "АИ-98", "ДТ"])
    if current and current["tip_topliva"]:
        fuel.setCurrentText(current["tip_topliva"])
    else:
        fuel.setCurrentText("АИ-95")
    dialog = form_dialog(
        parent,
        "Техника",
        [
            ("Госномер", gosnomer),
            ("Модель", model),
            ("VIN", vin),
            ("Год выпуска", year),
            ("Норма расхода", norma),
            ("Тип топлива", fuel),
        ],
    )
    if dialog.exec_() != dialog.Accepted:
        return None
    plate = gosnomer.text().strip()
    if not plate:
        tell(parent, "Техника", "Укажите госномер.", "warn")
        return None
    year_text = year.text().strip()
    norma_text = norma.text().strip()
    if year_text and parse_int(year_text) is None:
        tell(parent, "Техника", "Год выпуска должен быть числом.", "warn")
        return None
    if norma_text and parse_float(norma_text) is None:
        tell(parent, "Техника", "Норма расхода должна быть числом.", "warn")
        return None
    return {
        "gosnomer": plate,
        "model": model.text().strip(),
        "vin": vin.text().strip(),
        "god_vypuska": parse_int(year_text) if year_text else None,
        "norma_rashoda": parse_float(norma_text) if norma_text else None,
        "tip_topliva": fuel.currentText().strip(),
    }
