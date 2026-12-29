# -*- coding: utf-8 -*-
"""Склад запчастей: остатки и движения."""

import datetime
import os

from PyQt5.QtCore import QDate, Qt, QStandardPaths, QUrl
from PyQt5.QtGui import QColor, QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from core import control, control_export, parts
from core import db as core_db


def _date_edit(value=None):
    edit = QDateEdit()
    edit.setCalendarPopup(True)
    edit.setDisplayFormat("dd.MM.yyyy")
    if value:
        parsed = QDate.fromString(str(value)[:10], Qt.ISODate)
        if parsed.isValid():
            edit.setDate(parsed)
            return edit
    edit.setDate(QDate.currentDate())
    return edit


def _iso(edit):
    return edit.date().toString(Qt.ISODate)


def _date_text(value):
    if not value:
        return ""
    try:
        return datetime.date.fromisoformat(str(value)[:10]).strftime(
            "%d.%m.%Y"
        )
    except ValueError:
        return str(value)


def _table(headers):
    table = QTableWidget()
    table.setColumnCount(len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.setEditTriggers(QAbstractItemView.NoEditTriggers)
    table.setSelectionBehavior(QAbstractItemView.SelectRows)
    table.setAlternatingRowColors(True)
    table.verticalHeader().setVisible(False)
    header = table.horizontalHeader()
    header.setSectionResizeMode(QHeaderView.ResizeToContents)
    header.setStretchLastSection(True)
    return table


def _put(table, row, column, value, right=False, bold=False, color=None):
    item = QTableWidgetItem("" if value is None else str(value))
    if right:
        item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
    if bold:
        font = item.font()
        font.setBold(True)
        item.setFont(font)
    if color:
        item.setForeground(QColor(color))
    table.setItem(row, column, item)
    return item


def _row_id(table):
    row = table.currentRow()
    if row < 0:
        return None
    item = table.item(row, 0)
    if item is None:
        return None
    value = item.data(Qt.UserRole)
    return int(value) if value is not None else None


def _confirm(parent, title, text):
    return (
        QMessageBox.question(
            parent,
            title,
            text,
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        == QMessageBox.Yes
    )


def _stock_folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "Склад")
    os.makedirs(folder, exist_ok=True)
    return folder


def _export_excel(parent, conn, exporter):
    try:
        folder = _stock_folder()
        path = exporter(conn, folder)
    except Exception as exc:  # noqa: BLE001
        QMessageBox.warning(parent, "Выгрузка в Excel", str(exc))
        return
    QMessageBox.information(
        parent,
        "Выгрузка в Excel",
        "Файл сохранён:\n%s" % path,
    )
    QDesktopServices.openUrl(QUrl.fromLocalFile(folder))


class _FormDialog(QDialog):
    def __init__(self, title, parent=None):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.setMinimumWidth(480)
        self.form = QFormLayout()
        self.form.setLabelAlignment(Qt.AlignRight)
        layout = QVBoxLayout(self)
        layout.addLayout(self.form)
        self.buttons = QDialogButtonBox(
            QDialogButtonBox.Save | QDialogButtonBox.Cancel
        )
        self.buttons.button(QDialogButtonBox.Save).setText("Сохранить")
        self.buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
        self.buttons.accepted.connect(self._on_accept)
        self.buttons.rejected.connect(self.reject)
        layout.addWidget(self.buttons)
        self._values = {}

    def _on_accept(self):
        self.accept()

    def _error(self, text):
        QMessageBox.warning(self, self.windowTitle(), text)

    def values(self):
        return self._values


def _vehicle_combo(conn, selected=None, allow_empty=False):
    combo = QComboBox()
    if allow_empty:
        combo.addItem("— не указан —", None)
    for row in control.list_vehicles(conn):
        combo.addItem(
            "%s — %s" % (row["plate"], row["brand_model"] or ""),
            int(row["id"]),
        )
    index = combo.findData(selected)
    if index >= 0:
        combo.setCurrentIndex(index)
    return combo


class PartDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("Запчасть", parent)
        self.conn = conn
        self.record = record or {}
        self.code = QLineEdit(str(self.record.get("code") or ""))
        self.name = QLineEdit(str(self.record.get("name") or ""))
        self.unit = QComboBox()
        self.unit.setEditable(True)
        self.unit.addItems(parts.UNITS)
        self.unit.setCurrentText(str(self.record.get("unit") or "шт"))
        self.min_qty = QDoubleSpinBox()
        self.min_qty.setRange(0, 1000000)
        self.min_qty.setDecimals(3)
        self.min_qty.setValue(float(self.record.get("min_qty") or 0))
        self.price = QDoubleSpinBox()
        self.price.setRange(0, 99999999)
        self.price.setDecimals(2)
        self.price.setValue(float(self.record.get("price") or 0))
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Код:", self.code)
        self.form.addRow("Наименование:", self.name)
        self.form.addRow("Единица:", self.unit)
        self.form.addRow("Минимум:", self.min_qty)
        self.form.addRow("Цена:", self.price)
        self.form.addRow("Примечание:", self.notes)

    def _on_accept(self):
        if not self.name.text().strip():
            self._error("Укажите наименование запчасти.")
            return
        self._values = {
            "code": self.code.text().strip(),
            "name": self.name.text().strip(),
            "unit": self.unit.currentText().strip() or "шт",
            "min_qty": self.min_qty.value(),
            "price": self.price.value(),
            "notes": self.notes.text().strip(),
        }
        self.accept()


class MovementDialog(_FormDialog):
    def __init__(self, conn, parent=None, prefill=None):
        super().__init__("Движение запчасти", parent)
        self.conn = conn
        prefill = prefill or {}
        self.part = QComboBox()
        for item in parts.list_parts(conn):
            self.part.addItem(
                "%s (%s %s)" % (item["name"], item["stock"], item["unit"]),
                int(item["id"]),
            )
        if prefill.get("part_id"):
            index = self.part.findData(int(prefill["part_id"]))
            if index >= 0:
                self.part.setCurrentIndex(index)
        self.stock_label = QLabel("")
        self.kind = QComboBox()
        self.kind.addItems(parts.KINDS)
        kind = prefill.get("kind") or "расход"
        index = self.kind.findText(kind)
        if index >= 0:
            self.kind.setCurrentIndex(index)
        self.date = _date_edit(prefill.get("movement_date"))
        self.qty = QDoubleSpinBox()
        self.qty.setRange(0, 1000000)
        self.qty.setDecimals(3)
        self.qty.setValue(float(prefill.get("qty") or 0))
        self.price = QDoubleSpinBox()
        self.price.setRange(0, 99999999)
        self.price.setDecimals(2)
        self.vehicle = _vehicle_combo(
            conn,
            prefill.get("vehicle_id"),
            allow_empty=True,
        )
        self.record = QComboBox()
        self.record.addItem("— без ремонта —", None)
        for row in control.list_records(conn):
            self.record.addItem(
                "%s · %s · %s"
                % (
                    _date_text(row["record_date"]),
                    row["plate"] or "",
                    row["service_type"],
                ),
                int(row["id"]),
            )
        record_id = prefill.get("maintenance_record_id")
        if record_id:
            index = self.record.findData(int(record_id))
            if index >= 0:
                self.record.setCurrentIndex(index)
        self.document = QLineEdit(str(prefill.get("document_no") or ""))
        self.notes = QTextEdit(str(prefill.get("notes") or ""))
        self.notes.setMaximumHeight(60)
        self.form.addRow("Запчасть:", self.part)
        self.form.addRow("Остаток:", self.stock_label)
        self.form.addRow("Вид:", self.kind)
        self.form.addRow("Дата:", self.date)
        self.form.addRow("Количество:", self.qty)
        self.form.addRow("Цена:", self.price)
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Ремонт:", self.record)
        self.form.addRow("Документ №:", self.document)
        self.form.addRow("Примечание:", self.notes)
        self.part.currentIndexChanged.connect(self._part_changed)
        self.record.currentIndexChanged.connect(self._record_changed)
        self._part_changed()

    def _part_changed(self, *_args):
        part_id = self.part.currentData()
        if part_id is None:
            self.stock_label.setText("—")
            return
        part = parts.get_part(self.conn, part_id)
        stock = parts.stock_for_part(self.conn, part_id)
        if part is not None:
            self.stock_label.setText(
                "%.3f %s" % (stock, part["unit"])
            )
            if self.price.value() == 0 and part["price"]:
                self.price.setValue(float(part["price"] or 0))

    def _record_changed(self, *_args):
        record_id = self.record.currentData()
        if not record_id or self.vehicle.currentData():
            return
        row = self.conn.execute(
            "SELECT vehicle_id FROM maintenance_records WHERE id = ?",
            (int(record_id),),
        ).fetchone()
        if row is not None:
            index = self.vehicle.findData(int(row["vehicle_id"]))
            if index >= 0:
                self.vehicle.setCurrentIndex(index)

    def _on_accept(self):
        if not self.part.currentData():
            self._error("Выберите запчасть.")
            return
        if self.qty.value() <= 0:
            self._error("Количество должно быть больше нуля.")
            return
        self._values = {
            "part_id": self.part.currentData(),
            "movement_date": _iso(self.date),
            "kind": self.kind.currentText(),
            "qty": self.qty.value(),
            "price": self.price.value(),
            "vehicle_id": self.vehicle.currentData(),
            "maintenance_record_id": self.record.currentData(),
            "document_no": self.document.text().strip(),
            "notes": self.notes.toPlainText().strip(),
        }
        self.accept()


class PartsStockTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._build()
        self.reload()

    def _build(self):
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        add = QPushButton("Добавить")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        income = QPushButton("Приход")
        income.clicked.connect(self._income)
        move = QPushButton("Движение")
        move.clicked.connect(self._move)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        export = QPushButton("В Excel")
        export.clicked.connect(self._export)
        for button in (add, edit, delete, income, move, refresh, export):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Остатки запчастей и расходников. Приход/расход/списание "
            "меняют остаток; расход можно привязать к ремонту и автомобилю."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Наименование",
                "Код",
                "Ед.",
                "Остаток",
                "Минимум",
                "Статус",
                "Цена",
                "Примечание",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = parts.list_parts(self.conn)
        low = sum(1 for row in rows if row["low"])
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(self.table, index, 0, row["name"])
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["code"])
            _put(self.table, index, 2, row["unit"])
            _put(
                self.table,
                index,
                3,
                ("%.3f" % row["stock"]).replace(".", ","),
                right=True,
                bold=row["low"],
                color="#c62828" if row["low"] else None,
            )
            _put(
                self.table,
                index,
                4,
                ("%.3f" % row["min_qty"]).replace(".", ","),
                right=True,
            )
            _put(
                self.table,
                index,
                5,
                "ниже минимума" if row["low"] else "норма",
                color="#c62828" if row["low"] else "#1b5e20",
            )
            _put(
                self.table,
                index,
                6,
                ("%.2f" % row["price"]).replace(".", ","),
                right=True,
            )
            _put(self.table, index, 7, row["notes"])
        self.summary.setText(
            "Позиций: %d; ниже минимума: %d" % (len(rows), low)
        )

    def _find(self, part_id):
        for row in parts.list_parts(self.conn):
            if int(row["id"]) == int(part_id):
                return row
        return None

    def _add(self):
        dialog = PartDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            parts.save_part(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Запчасть", str(exc))
            return
        self.reload()

    def _edit(self):
        part_id = _row_id(self.table)
        if not part_id:
            QMessageBox.information(self, "Запчасть", "Выберите строку.")
            return
        record = self._find(part_id)
        if record is None:
            return
        dialog = PartDialog(self.conn, record, self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            parts.save_part(self.conn, dialog.values(), part_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Запчасть", str(exc))
            return
        self.reload()

    def _delete(self):
        part_id = _row_id(self.table)
        if not part_id:
            QMessageBox.information(self, "Запчасть", "Выберите строку.")
            return
        if not _confirm(self, "Запчасть", "Удалить выбранную запчасть?"):
            return
        try:
            parts.delete_part(self.conn, part_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Запчасть", str(exc))
            return
        self.reload()

    def _movement(self, kind):
        part_id = _row_id(self.table)
        prefill = {"kind": kind}
        if part_id:
            prefill["part_id"] = part_id
        dialog = MovementDialog(self.conn, self, prefill=prefill)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            parts.save_movement(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Движение запчасти", str(exc))
            return
        self.reload()

    def _income(self):
        self._movement("приход")

    def _move(self):
        self._movement("расход")

    def _export(self):
        _export_excel(self, self.conn, control_export.export_parts_stock)


class PartsMovementsTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._build()
        self.reload()

    def _build(self):
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        add = QPushButton("Добавить движение")
        add.clicked.connect(self._add)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        export = QPushButton("В Excel")
        export.clicked.connect(self._export)
        for button in (add, delete, refresh, export):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "История приходов, расходов и списаний запчастей. Расход можно "
            "привязать к записи ремонта; остаток пересчитывается сразу."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Дата",
                "Запчасть",
                "Вид",
                "Кол-во",
                "Цена",
                "Сумма",
                "Автомобиль",
                "Ремонт",
                "Документ",
                "Примечание",
            ]
        )
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = parts.list_movements(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table, index, 0, _date_text(row["movement_date"])
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["part_name"])
            _put(
                self.table,
                index,
                2,
                row["kind"],
                color="#c62828"
                if row["kind"] in ("расход", "списание")
                else "#1b5e20",
            )
            _put(
                self.table,
                index,
                3,
                ("%.3f" % float(row["qty"] or 0)).replace(".", ","),
                right=True,
            )
            _put(
                self.table,
                index,
                4,
                ("%.2f" % float(row["price"] or 0)).replace(".", ","),
                right=True,
            )
            _put(
                self.table,
                index,
                5,
                (
                    "%.2f"
                    % (float(row["qty"] or 0) * float(row["price"] or 0))
                ).replace(".", ","),
                right=True,
            )
            _put(self.table, index, 6, row["plate"] or "")
            repair = ""
            if row["maintenance_record_id"]:
                repair = "%s от %s" % (
                    row["record_type"] or "",
                    _date_text(row["record_date"]),
                )
            _put(self.table, index, 7, repair)
            _put(self.table, index, 8, row["document_no"])
            _put(self.table, index, 9, row["notes"])
        self.summary.setText("Движений: %d" % len(rows))

    def _add(self):
        dialog = MovementDialog(self.conn, self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            parts.save_movement(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Движение запчасти", str(exc))
            return
        self.reload()

    def _delete(self):
        movement_id = _row_id(self.table)
        if not movement_id:
            QMessageBox.information(
                self, "Движение запчасти", "Выберите строку."
            )
            return
        if not _confirm(
            self, "Движение запчасти", "Удалить выбранное движение?"
        ):
            return
        try:
            parts.delete_movement(self.conn, movement_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Движение запчасти", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_part_movements)


__all__ = [
    "PartDialog",
    "MovementDialog",
    "PartsStockTab",
    "PartsMovementsTab",
]
