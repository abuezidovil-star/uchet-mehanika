"""Общие элементы окна: оформление, таблицы, выбор месяца."""

from __future__ import annotations

from contextlib import contextmanager
from datetime import date

from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from fleet.db import MONTHS, display_date


APP_STYLE = """
QMainWindow, QDialog {
    background: #f3eee4;
    color: #1d2420;
}
QWidget#page {
    background: #f7f3eb;
}
QLabel#pageTitle {
    font-size: 22px;
    font-weight: 700;
    color: #143d2e;
}
QLabel#muted, QLabel#cardBody, QLabel#moreLabel {
    color: #5c564c;
    font-size: 13px;
}
QLabel#cardTitle {
    font-size: 15px;
    font-weight: 700;
    color: #143d2e;
}
QLabel#warningTitle {
    font-size: 15px;
    font-weight: 700;
    color: #143d2e;
}
QLabel#warningText {
    font-size: 13px;
    color: #1d2420;
}
QFrame#card {
    background: #fffdf8;
    border: 1px solid #e4dccb;
    border-radius: 12px;
}
QFrame#warningPanel[state="alert"] {
    background: #fff8ec;
    border: 1px solid #e2c48a;
    border-radius: 12px;
}
QFrame#warningPanel[state="ok"] {
    background: #f3faf6;
    border: 1px solid #b7d4c4;
    border-radius: 12px;
}
QFrame#banner[state="alert"] {
    background: #fff8ec;
    border: 1px solid #e2c48a;
    border-radius: 8px;
}
QFrame#banner[state="ok"] {
    background: #f3faf6;
    border: 1px solid #b7d4c4;
    border-radius: 8px;
}
QTabWidget::pane {
    border: none;
    background: #f7f3eb;
    top: -1px;
}
QTabBar::tab {
    background: #e7efe9;
    color: #1c2b24;
    padding: 10px 14px;
    margin-right: 4px;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    min-width: 72px;
}
QTabBar::tab:selected {
    background: #1b5e45;
    color: white;
    font-weight: 700;
}
QTabBar::tab:hover:!selected {
    background: #d5e4da;
}
QPushButton {
    background: #fffdf8;
    border: 1px solid #cfc4b0;
    border-radius: 6px;
    padding: 7px 14px;
    color: #1d2420;
}
QPushButton:hover { background: #f3eee4; }
QPushButton:disabled { color: #8a8175; background: #f6f3ec; }
QPushButton#primary {
    background: #1b5e45;
    color: white;
    border: none;
    font-weight: 600;
}
QPushButton#primary:hover { background: #174e3a; }
QPushButton#danger { color: #8d2f2f; }
QTableWidget {
    background: #fffdf8;
    alternate-background-color: #f6f1e6;
    border: 1px solid #e4dccb;
    border-radius: 8px;
    gridline-color: transparent;
    selection-background-color: #d9ebe1;
    selection-color: #143d2e;
}
QHeaderView::section {
    background: #1b5e45;
    color: white;
    padding: 8px;
    border: none;
    font-weight: 600;
}
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit {
    background: white;
    border: 1px solid #d7cdb8;
    border-radius: 6px;
    padding: 6px 8px;
    min-height: 22px;
}
QStatusBar { background: #143d2e; color: #f7f3eb; }
QMenuBar { background: #143d2e; color: white; }
QMenuBar::item { background: transparent; padding: 6px 12px; }
QMenuBar::item:selected { background: #1b5e45; }
QMenu { background: #fffdf8; color: #1d2420; border: 1px solid #e4dccb; }
QMenu::item:selected { background: #d9ebe1; }
"""


def configure_table(table: QTableWidget) -> None:
    table.setAlternatingRowColors(True)
    table.setSelectionBehavior(QTableWidget.SelectRows)
    table.setSelectionMode(QTableWidget.SingleSelection)
    table.setEditTriggers(QTableWidget.NoEditTriggers)
    table.verticalHeader().setVisible(False)
    table.verticalHeader().setDefaultSectionSize(34)
    table.setShowGrid(False)
    table.setWordWrap(False)
    table.setHorizontalScrollMode(QTableWidget.ScrollPerPixel)


def fill_table(table: QTableWidget, headers: list[str], rows: list[tuple]) -> None:
    table.clearContents()
    table.setColumnCount(len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.setRowCount(len(rows))
    for row_index, (row_id, values) in enumerate(rows):
        for col_index, value in enumerate(values):
            item = QTableWidgetItem("" if value is None else str(value))
            item.setFlags(item.flags() & ~Qt.ItemIsEditable)
            if col_index == 0:
                item.setData(Qt.UserRole, row_id)
            table.setItem(row_index, col_index, item)
    table.resizeColumnsToContents()
    header = table.horizontalHeader()
    header.setStretchLastSection(True)


def selected_id(table: QTableWidget):
    row = table.currentRow()
    if row < 0:
        return None
    item = table.item(row, 0)
    if item is None:
        return None
    return item.data(Qt.UserRole)


def fmt_num(value, digits: int = 2) -> str:
    if value is None or value == "":
        return ""
    number = float(value)
    if abs(number - round(number)) < 1e-9:
        return str(int(round(number)))
    return f"{number:.{digits}f}".replace(".", ",")


def fmt_date(value) -> str:
    return display_date(value)


def tell(parent, title: str, text: str, kind: str = "info") -> None:
    box = QMessageBox(parent)
    box.setWindowTitle(title)
    box.setText(text)
    box.setIcon(QMessageBox.Warning if kind == "warn" else QMessageBox.Critical if kind == "error" else QMessageBox.Information)
    box.addButton("Закрыть", QMessageBox.AcceptRole)
    box.exec_()


def confirm(parent, title: str, text: str, accept: str) -> bool:
    box = QMessageBox(parent)
    box.setWindowTitle(title)
    box.setText(text)
    box.setIcon(QMessageBox.Warning)
    yes = box.addButton(accept, QMessageBox.AcceptRole)
    box.addButton("Отмена", QMessageBox.RejectRole)
    box.exec_()
    return box.clickedButton() is yes


def ask_text(parent, title: str, label: str, text: str = "") -> str | None:
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(420)
    layout = QVBoxLayout(dialog)
    layout.addWidget(QLabel(label))
    edit = QLineEdit(text)
    layout.addWidget(edit)
    buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    buttons.button(QDialogButtonBox.Ok).setText("Сохранить")
    buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    layout.addWidget(buttons)
    if dialog.exec_() != QDialog.Accepted:
        return None
    return edit.text().strip()


def ask_double(parent, title: str, label: str, value: float) -> float | None:
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(360)
    layout = QVBoxLayout(dialog)
    layout.addWidget(QLabel(label))
    spin = QDoubleSpinBox()
    spin.setRange(1, 5000)
    spin.setDecimals(0)
    spin.setValue(value)
    layout.addWidget(spin)
    buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    buttons.button(QDialogButtonBox.Ok).setText("Сохранить")
    buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    layout.addWidget(buttons)
    if dialog.exec_() != QDialog.Accepted:
        return None
    return float(spin.value())


def button_row(labels: list[tuple[str, str]]) -> tuple[QHBoxLayout, dict]:
    layout = QHBoxLayout()
    layout.setSpacing(8)
    buttons = {}
    for name, role in labels:
        button = QPushButton(name)
        if role:
            button.setObjectName(role)
        buttons[name] = button
        layout.addWidget(button)
    layout.addStretch(1)
    return layout, buttons


def set_panel_state(frame: QFrame, state: str) -> None:
    frame.setProperty("state", state)
    frame.style().unpolish(frame)
    frame.style().polish(frame)


class MonthPicker(QWidget):
    changed = pyqtSignal()

    def __init__(self, parent=None, year: int | None = None, month: int | None = None):
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)
        self.month = QComboBox()
        for name in MONTHS:
            self.month.addItem(name.capitalize())
        self.year = QSpinBox()
        self.year.setRange(1990, 2100)
        today = date.today()
        self.month.setCurrentIndex((month or today.month) - 1)
        self.year.setValue(year or today.year)
        self.month.currentIndexChanged.connect(self._emit)
        self.year.valueChanged.connect(self._emit)
        caption = QLabel("Месяц")
        caption.setObjectName("muted")
        layout.addWidget(caption)
        layout.addWidget(self.month)
        layout.addWidget(self.year)

    def _emit(self, *_args) -> None:
        self.changed.emit()

    def year_month(self) -> tuple[int, int]:
        return self.year.value(), self.month.currentIndex() + 1


class Card(QFrame):
    def __init__(self, title: str, accent: str):
        super().__init__()
        self.setObjectName("card")
        outer = QHBoxLayout(self)
        outer.setContentsMargins(0, 0, 12, 0)
        outer.setSpacing(0)
        bar = QFrame()
        bar.setFixedWidth(6)
        bar.setStyleSheet(f"background: {accent}; border-top-left-radius: 12px; border-bottom-left-radius: 12px;")
        outer.addWidget(bar)
        inner = QVBoxLayout()
        inner.setContentsMargins(14, 14, 8, 14)
        inner.setSpacing(8)
        caption = QLabel(title)
        caption.setObjectName("cardTitle")
        self.body = QLabel("Нет данных.")
        self.body.setObjectName("cardBody")
        self.body.setWordWrap(True)
        self.body.setAlignment(Qt.AlignTop)
        inner.addWidget(caption)
        inner.addWidget(self.body)
        inner.addStretch(1)
        outer.addLayout(inner, 1)


def form_dialog(parent, title: str, fields: list[tuple[str, QWidget]]) -> QDialog | None:
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(460)
    layout = QVBoxLayout(dialog)
    form = QFormLayout()
    form.setSpacing(10)
    for label, widget in fields:
        form.addRow(label, widget)
    layout.addLayout(form)
    buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    buttons.button(QDialogButtonBox.Ok).setText("Сохранить")
    buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    layout.addWidget(buttons)
    return dialog


@contextmanager
def wait_cursor():
    QApplication.setOverrideCursor(Qt.WaitCursor)
    try:
        yield
    finally:
        QApplication.restoreOverrideCursor()
