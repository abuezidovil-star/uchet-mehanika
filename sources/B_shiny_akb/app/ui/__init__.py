"""Общие элементы интерфейса (PyQt5 — Windows 7+)."""

from __future__ import annotations

from collections.abc import Callable
from datetime import date

from PyQt5.QtCore import QDate, Qt
from PyQt5.QtGui import QBrush, QColor
from PyQt5.QtWidgets import (
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)


WARN_BG = QColor("#FFF2CC")
CRIT_BG = QColor("#F4CCCC")
OK_BG = QColor("#FFFFFF")


def today_qdate() -> QDate:
    t = date.today()
    return QDate(t.year, t.month, t.day)


def qdate_to_iso(edit: QDateEdit) -> str:
    return edit.date().toString("yyyy-MM-dd")


def set_iso_date(edit: QDateEdit, value: str | None) -> None:
    if not value:
        edit.setDate(today_qdate())
        return
    qd = QDate.fromString(value, "yyyy-MM-dd")
    if qd.isValid():
        edit.setDate(qd)
    else:
        edit.setDate(today_qdate())


def make_date_edit(value: str | None = None) -> QDateEdit:
    edit = QDateEdit()
    edit.setCalendarPopup(True)
    edit.setDisplayFormat("dd.MM.yyyy")
    set_iso_date(edit, value)
    return edit


def info(parent: QWidget, text: str) -> None:
    QMessageBox.information(parent, "Информация", text)


def warn(parent: QWidget, text: str) -> None:
    QMessageBox.warning(parent, "Внимание", text)


def error(parent: QWidget, text: str) -> None:
    QMessageBox.critical(parent, "Ошибка", text)


def ask(parent: QWidget, text: str) -> bool:
    return (
        QMessageBox.question(
            parent,
            "Подтверждение",
            text,
            QMessageBox.Yes | QMessageBox.No,
        )
        == QMessageBox.Yes
    )


def fill_table(
    table: QTableWidget,
    headers: list[str],
    rows: list[list],
    *,
    row_colors: list[QColor | None] | None = None,
    ids: list[int] | None = None,
    multi: bool = False,
) -> None:
    table.clear()
    table.setColumnCount(len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.setRowCount(len(rows))
    table.setSelectionBehavior(QTableWidget.SelectRows)
    table.setSelectionMode(
        QTableWidget.ExtendedSelection if multi else QTableWidget.SingleSelection
    )
    table.setEditTriggers(QTableWidget.NoEditTriggers)
    table.setAlternatingRowColors(True)
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            item = QTableWidgetItem("" if val is None else str(val))
            if ids is not None:
                item.setData(Qt.UserRole, ids[r])
            if row_colors and row_colors[r] is not None:
                item.setBackground(QBrush(row_colors[r]))
            table.setItem(r, c, item)
    table.resizeColumnsToContents()


def selected_id(table: QTableWidget) -> int | None:
    items = table.selectedItems()
    if not items:
        return None
    value = items[0].data(Qt.UserRole)
    return int(value) if value is not None else None


def selected_ids_multi(table: QTableWidget) -> list[int]:
    rows = sorted({idx.row() for idx in table.selectedIndexes()})
    result: list[int] = []
    for r in rows:
        item = table.item(r, 0)
        if item is None:
            continue
        value = item.data(Qt.UserRole)
        if value is not None:
            result.append(int(value))
    return result


class Toolbar(QHBoxLayout):
    def __init__(self, buttons: list[tuple[str, Callable]]) -> None:
        super().__init__()
        self.setContentsMargins(0, 0, 0, 0)
        for title, slot in buttons:
            btn = QPushButton(title)
            btn.clicked.connect(slot)
            self.addWidget(btn)
        self.addStretch(1)


class FormDialog(QDialog):
    """Базовый диалог с формой и кнопками ОК."""

    def __init__(self, parent: QWidget | None, title: str) -> None:
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setModal(True)
        self._form = QFormLayout()
        self._root = QVBoxLayout(self)
        self._root.addLayout(self._form)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self._on_accept)
        buttons.rejected.connect(self.reject)
        self._root.addWidget(buttons)
        self._result: dict | None = None

    @property
    def form(self) -> QFormLayout:
        return self._form

    def collect(self) -> dict | None:
        """Переопределить в наследниках. None — ошибка валидации."""
        return {}

    def _on_accept(self) -> None:
        data = self.collect()
        if data is None:
            return
        self._result = data
        self.accept()

    def result_data(self) -> dict | None:
        return self._result
