# -*- coding: utf-8 -*-
"""Вкладка «ТО и контроль»: ТО/ремонты, предрейсовый контроль, медосмотры,
сроки документов."""

import datetime
import getpass
import json
import os

from PyQt5.QtCore import Qt, QDate, QTime
from PyQt5.QtGui import QColor, QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QTextEdit,
    QTimeEdit,
    QVBoxLayout,
    QWidget,
)
from PyQt5.QtCore import QStandardPaths, QUrl

from core import (
    control,
    control_export,
    parts,
    repair_orders,
    shifts,
    tachograph,
    waybill_export,
    waybills,
)
from core import db as core_db
from ui.page_glonass import GlonassTab
from ui.page_parts import MovementDialog
from ui.page_report23 import Report23Dialog
from ui.page_bulk_release import BulkReleaseDialog
from ui.page_routes import RouteFillDialog
from ui.page_waybill_export import WaybillExportDialog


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


def _time_edit(value=None):
    edit = QTimeEdit()
    edit.setDisplayFormat("HH:mm")
    if value:
        parsed = QTime.fromString(str(value)[:5], "HH:mm")
        if parsed.isValid():
            edit.setTime(parsed)
            return edit
    edit.setTime(QTime.currentTime())
    return edit


def _iso(edit):
    return edit.date().toString(Qt.ISODate)


def _date_text(value):
    if not value:
        return ""
    try:
        day = datetime.date.fromisoformat(str(value)[:10])
    except ValueError:
        return str(value)
    return day.strftime("%d.%m.%Y")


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


def _select_combo(combo, value):
    index = combo.findData(value)
    if index >= 0:
        combo.setCurrentIndex(index)


def _vehicle_combo(conn, selected=None):
    combo = QComboBox()
    for row in control.list_vehicles(conn):
        combo.addItem(
            "%s — %s" % (row["plate"], row["brand_model"] or ""),
            int(row["id"]),
        )
    _select_combo(combo, selected)
    return combo


def _driver_combo(conn, selected=None, allow_empty=False):
    combo = QComboBox()
    if allow_empty:
        combo.addItem("— не указан —", None)
    for row in control.list_drivers(conn):
        combo.addItem(row["name"], int(row["id"]))
    _select_combo(combo, selected)
    return combo


def _vehicle_odometers(conn):
    return {
        int(row["id"]): int(row["odometer_current"] or 0)
        for row in control.list_vehicles(conn)
    }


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


def _time_ok(value):
    text = str(value or "").strip()
    if not text:
        return True
    return QTime.fromString(text, "HH:mm").isValid()


def _status_color(status):
    if status in ("просрочено", "не допущен"):
        return "#c62828"
    if status == "скоро":
        return "#a15c00"
    if status in ("нет истории", "не настроено", "нет данных"):
        return "#777777"
    return None


def _export_folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "ТО и контроль")
    os.makedirs(folder, exist_ok=True)
    return folder


def _waybill_folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "Путевые листы")
    os.makedirs(folder, exist_ok=True)
    return folder


def _repair_orders_folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "Наряды")
    os.makedirs(folder, exist_ok=True)
    return folder


def _shifts_folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "Смены")
    os.makedirs(folder, exist_ok=True)
    return folder


def _export_excel(parent, conn, exporter):
    try:
        folder = _export_folder()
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


class NormDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("Норматив ТО", parent)
        self.conn = conn
        self.record = record or {}
        self.vehicle = _vehicle_combo(conn, self.record.get("vehicle_id"))
        self.service_type = QComboBox()
        self.service_type.setEditable(True)
        self.service_type.addItems(
            ["ТО-1", "ТО-2", "Сезонное ТО", "Ремонт"]
        )
        self.service_type.setCurrentText(
            str(self.record.get("service_type") or "ТО-1")
        )
        self.interval_km = QSpinBox()
        self.interval_km.setRange(0, 999999)
        self.interval_km.setSingleStep(1000)
        self.interval_km.setValue(int(self.record.get("interval_km") or 0))
        self.interval_months = QSpinBox()
        self.interval_months.setRange(0, 120)
        self.interval_months.setValue(
            int(self.record.get("interval_months") or 0)
        )
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Вид ТО:", self.service_type)
        self.form.addRow("Интервал, км:", self.interval_km)
        self.form.addRow("Интервал, мес.:", self.interval_months)
        self.form.addRow("Примечание:", self.notes)

    def _on_accept(self):
        if not self.vehicle.currentData():
            self._error("Выберите автомобиль.")
            return
        if not self.service_type.currentText().strip():
            self._error("Укажите вид ТО.")
            return
        if self.interval_km.value() <= 0 and self.interval_months.value() <= 0:
            self._error("Укажите интервал по пробегу или по времени.")
            return
        self._values = {
            "vehicle_id": self.vehicle.currentData(),
            "service_type": self.service_type.currentText().strip(),
            "interval_km": self.interval_km.value(),
            "interval_months": self.interval_months.value(),
            "notes": self.notes.text().strip(),
        }
        self.accept()


class ServiceDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("ТО / ремонт", parent)
        self.conn = conn
        self.record = record or {}
        self.vehicle = _vehicle_combo(conn, self.record.get("vehicle_id"))
        self.date = _date_edit(self.record.get("record_date"))
        self.odometer = QSpinBox()
        self.odometer.setRange(0, 9999999)
        self.odometer.setValue(
            int(
                self.record.get("odometer")
                if self.record.get("odometer") is not None
                else _vehicle_odometers(conn).get(
                    self.vehicle.currentData(), 0
                )
            )
        )
        self.order_no = QLineEdit(
            str(self.record.get("order_no") or "")
        )
        self.service_type = QComboBox()
        self.service_type.setEditable(True)
        self.service_type.addItems(
            ["ТО-1", "ТО-2", "Сезонное ТО", "Ремонт", "Другое"]
        )
        self.service_type.setCurrentText(
            str(self.record.get("service_type") or "ТО-1")
        )
        self.status = QComboBox()
        self.status.addItems(control.SERVICE_STATUSES)
        _select_combo(
            self.status, str(self.record.get("status") or "выполнено")
        )
        self.work = QTextEdit(str(self.record.get("work") or ""))
        self.work.setMaximumHeight(70)
        self.parts = QTextEdit(str(self.record.get("parts") or ""))
        self.parts.setMaximumHeight(60)
        self.cost = QDoubleSpinBox()
        self.cost.setRange(0, 99999999)
        self.cost.setDecimals(2)
        self.cost.setValue(float(self.record.get("cost") or 0))
        self.repair_kind = QComboBox()
        self.repair_kind.setEditable(True)
        self.repair_kind.addItems(["", "ТО", "Текущий", "Капитальный"])
        self.repair_kind.setCurrentText(
            str(self.record.get("repair_kind") or "")
        )
        self.repair_method = QComboBox()
        self.repair_method.setEditable(True)
        self.repair_method.addItems(["", "подряд", "хоз.способ"])
        self.repair_method.setCurrentText(
            str(self.record.get("repair_method") or "подряд")
        )
        self.fault_unit = QLineEdit(
            str(self.record.get("fault_unit") or "")
        )
        self.defect = QLineEdit(str(self.record.get("defect") or ""))
        self.planned_date = _date_edit(
            self.record.get("planned_date")
            or self.record.get("end_date")
            or self.record.get("record_date")
        )
        self.status_note = QLineEdit(
            str(self.record.get("status_note") or "")
        )
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Дата:", self.date)
        self.form.addRow("Одометр, км:", self.odometer)
        self.form.addRow("Наряд №:", self.order_no)
        self.form.addRow("Вид работы:", self.service_type)
        self.form.addRow("Статус:", self.status)
        self.form.addRow("Работы:", self.work)
        self.form.addRow("Запчасти:", self.parts)
        self.form.addRow("Стоимость, руб.:", self.cost)
        self.form.addRow("Вид ремонта (№23):", self.repair_kind)
        self.form.addRow("Способ ремонта:", self.repair_method)
        self.form.addRow("Неисправный узел:", self.fault_unit)
        self.form.addRow("Дефект:", self.defect)
        self.form.addRow("Планируемая дата выхода:", self.planned_date)
        self.form.addRow("Примечание (статус ремонта):", self.status_note)
        self.form.addRow("Примечание:", self.notes)
        if not self.record:
            self.vehicle.currentIndexChanged.connect(self._vehicle_changed)

    def _vehicle_changed(self, *_args):
        self.odometer.setValue(
            _vehicle_odometers(self.conn).get(self.vehicle.currentData(), 0)
        )

    def _on_accept(self):
        if not self.vehicle.currentData():
            self._error("Выберите автомобиль.")
            return
        if not self.service_type.currentText().strip():
            self._error("Укажите вид работы.")
            return
        self._values = {
            "vehicle_id": self.vehicle.currentData(),
            "record_date": _iso(self.date),
            "odometer": self.odometer.value(),
            "order_no": self.order_no.text().strip(),
            "service_type": self.service_type.currentText().strip(),
            "status": self.status.currentText(),
            "work": self.work.toPlainText().strip(),
            "parts": self.parts.toPlainText().strip(),
            "cost": self.cost.value(),
            "repair_kind": self.repair_kind.currentText().strip(),
            "repair_method": self.repair_method.currentText().strip(),
            "fault_unit": self.fault_unit.text().strip(),
            "defect": self.defect.text().strip(),
            "planned_date": _iso(self.planned_date),
            "status_note": self.status_note.text().strip(),
            "notes": self.notes.text().strip(),
        }
        self.accept()


class PretripDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None, prefill=None):
        super().__init__("Предрейсовый контроль", parent)
        self.conn = conn
        self.record = record or {}
        self.vehicle = _vehicle_combo(conn, self.record.get("vehicle_id"))
        self.date = _date_edit(self.record.get("check_date"))
        self.time = _time_edit(self.record.get("check_time"))
        self.driver = _driver_combo(
            conn, self.record.get("driver_id"), allow_empty=True
        )
        self.odometer = QSpinBox()
        self.odometer.setRange(0, 9999999)
        self.odometer.setValue(
            int(
                self.record.get("odometer")
                if self.record.get("odometer") is not None
                else _vehicle_odometers(conn).get(
                    self.vehicle.currentData(), 0
                )
            )
        )
        self.waybill = QLineEdit(str(self.record.get("waybill_no") or ""))
        self.result = QComboBox()
        self.result.addItems(["допущен", "не допущен"])
        _select_combo(
            self.result, str(self.record.get("result") or "допущен")
        )
        self.inspector = QLineEdit(str(self.record.get("inspector") or ""))
        self.defects = QTextEdit(str(self.record.get("defects") or ""))
        self.defects.setMaximumHeight(70)
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.checklist = QListWidget()
        self.checklist.setMinimumHeight(250)
        checked = None
        raw = self.record.get("checklist_json")
        if raw:
            try:
                checked = set(json.loads(raw))
            except (TypeError, ValueError):
                checked = None
        for name in control.PRETRIP_ITEMS:
            item = QListWidgetItem(name)
            item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
            item.setCheckState(
                Qt.Checked
                if checked is None or name in checked
                else Qt.Unchecked
            )
            self.checklist.addItem(item)
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Дата:", self.date)
        self.form.addRow("Время:", self.time)
        self.form.addRow("Водитель:", self.driver)
        self.form.addRow("Одометр, км:", self.odometer)
        self.form.addRow("Путевой лист №:", self.waybill)
        self.form.addRow("Результат:", self.result)
        self.form.addRow("Кто проверял:", self.inspector)
        self.form.addRow("Неисправности:", self.defects)
        self.form.addRow("Проверенные пункты:", self.checklist)
        self.form.addRow("Примечание:", self.notes)
        prefill = prefill or {}
        if prefill and not self.record:
            if prefill.get("vehicle_id"):
                _select_combo(self.vehicle, int(prefill["vehicle_id"]))
            if prefill.get("driver_id"):
                _select_combo(self.driver, int(prefill["driver_id"]))
            if prefill.get("check_date"):
                parsed = QDate.fromString(
                    str(prefill["check_date"])[:10], Qt.ISODate
                )
                if parsed.isValid():
                    self.date.setDate(parsed)
            if prefill.get("check_time"):
                parsed = QTime.fromString(
                    str(prefill["check_time"])[:5], "HH:mm"
                )
                if parsed.isValid():
                    self.time.setTime(parsed)
            if prefill.get("odometer") not in (None, ""):
                self.odometer.setValue(int(round(float(prefill["odometer"]))))
            if prefill.get("waybill_no"):
                self.waybill.setText(str(prefill["waybill_no"]))
            if prefill.get("inspector"):
                self.inspector.setText(str(prefill["inspector"]))
        if not self.record:
            self.vehicle.currentIndexChanged.connect(self._vehicle_changed)

    def _vehicle_changed(self, *_args):
        self.odometer.setValue(
            _vehicle_odometers(self.conn).get(self.vehicle.currentData(), 0)
        )

    def _on_accept(self):
        if not self.vehicle.currentData():
            self._error("Выберите автомобиль.")
            return
        checked = []
        for index in range(self.checklist.count()):
            item = self.checklist.item(index)
            if item.checkState() == Qt.Checked:
                checked.append(item.text())
        self._values = {
            "vehicle_id": self.vehicle.currentData(),
            "check_date": _iso(self.date),
            "check_time": self.time.time().toString("HH:mm"),
            "driver_id": self.driver.currentData(),
            "odometer": self.odometer.value(),
            "waybill_no": self.waybill.text().strip(),
            "result": self.result.currentText(),
            "inspector": self.inspector.text().strip(),
            "defects": self.defects.toPlainText().strip(),
            "notes": self.notes.text().strip(),
            "checklist": checked,
        }
        self.accept()


class MedicalDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None, prefill=None):
        super().__init__("Медицинский осмотр", parent)
        self.conn = conn
        self.record = record or {}
        self.driver = _driver_combo(conn, self.record.get("driver_id"))
        self.date = _date_edit(self.record.get("check_date"))
        self.time = _time_edit(self.record.get("check_time"))
        self.kind = QComboBox()
        self.kind.addItems(
            [
                "предрейсовый",
                "послерейсовый",
                "предсменный",
                "послесменный",
                "периодический",
            ]
        )
        _select_combo(self.kind, self.record.get("kind") or "предрейсовый")
        self.result = QComboBox()
        self.result.addItems(["допущен", "не допущен"])
        _select_combo(
            self.result, str(self.record.get("result") or "допущен")
        )
        self.waybill = QLineEdit(str(self.record.get("waybill_no") or ""))
        self.worker = QLineEdit(
            str(self.record.get("medical_worker") or "")
        )
        self.organization = QLineEdit(
            str(self.record.get("organization") or "")
        )
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Водитель:", self.driver)
        self.form.addRow("Дата:", self.date)
        self.form.addRow("Время:", self.time)
        self.form.addRow("Вид:", self.kind)
        self.form.addRow("Результат:", self.result)
        self.form.addRow("Путевой лист №:", self.waybill)
        self.form.addRow("Медработник:", self.worker)
        self.form.addRow("Организация:", self.organization)
        self.form.addRow("Примечание:", self.notes)
        prefill = prefill or {}
        if prefill and not self.record:
            if prefill.get("driver_id"):
                _select_combo(self.driver, int(prefill["driver_id"]))
            if prefill.get("check_date"):
                parsed = QDate.fromString(
                    str(prefill["check_date"])[:10], Qt.ISODate
                )
                if parsed.isValid():
                    self.date.setDate(parsed)
            if prefill.get("check_time"):
                parsed = QTime.fromString(
                    str(prefill["check_time"])[:5], "HH:mm"
                )
                if parsed.isValid():
                    self.time.setTime(parsed)
            if prefill.get("waybill_no"):
                self.waybill.setText(str(prefill["waybill_no"]))

    def _on_accept(self):
        if not self.driver.currentData():
            self._error("Выберите водителя.")
            return
        self._values = {
            "driver_id": self.driver.currentData(),
            "check_date": _iso(self.date),
            "check_time": self.time.time().toString("HH:mm"),
            "kind": self.kind.currentText(),
            "result": self.result.currentText(),
            "waybill_no": self.waybill.text().strip(),
            "medical_worker": self.worker.text().strip(),
            "organization": self.organization.text().strip(),
            "notes": self.notes.text().strip(),
        }
        self.accept()


class DocumentDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("Документ", parent)
        self.conn = conn
        self.record = record or {}
        self.entity_type = QComboBox()
        self.entity_type.addItem("Автомобиль", "vehicle")
        self.entity_type.addItem("Водитель", "driver")
        _select_combo(
            self.entity_type, self.record.get("entity_type") or "vehicle"
        )
        self.entity = QComboBox()
        self.kind = QComboBox()
        self.number = QLineEdit(str(self.record.get("number") or ""))
        self.issue = _date_edit(self.record.get("issue_date"))
        self.expiry = _date_edit(
            self.record.get("expiry_date")
            or QDate.currentDate().addYears(1).toString(Qt.ISODate)
        )
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Объект:", self.entity_type)
        self.form.addRow("Автомобиль / водитель:", self.entity)
        self.form.addRow("Вид документа:", self.kind)
        self.form.addRow("Номер:", self.number)
        self.form.addRow("Дата выдачи:", self.issue)
        self.form.addRow("Действует до:", self.expiry)
        self.form.addRow("Примечание:", self.notes)
        self._load_entities()
        self._load_kinds()
        if self.record:
            _select_combo(self.entity, self.record.get("entity_id"))
            _select_combo(self.kind, self.record.get("kind"))
        self.entity_type.currentIndexChanged.connect(self._entity_type_changed)

    def _load_entities(self):
        self.entity.blockSignals(True)
        self.entity.clear()
        entity_type = self.entity_type.currentData()
        if entity_type == "vehicle":
            for row in control.list_vehicles(self.conn):
                self.entity.addItem(
                    "%s — %s" % (row["plate"], row["brand_model"] or ""),
                    int(row["id"]),
                )
        else:
            for row in control.list_drivers(self.conn):
                self.entity.addItem(row["name"], int(row["id"]))
        self.entity.blockSignals(False)

    def _load_kinds(self, selected=None):
        self.kind.clear()
        entity_type = self.entity_type.currentData()
        self.kind.addItems(control.document_kinds(entity_type))
        if selected:
            _select_combo(self.kind, selected)
        else:
            self.kind.setCurrentIndex(0)

    def _entity_type_changed(self, *_args):
        self._load_entities()
        self._load_kinds()

    def _on_accept(self):
        if not self.entity.currentData():
            self._error("Выберите автомобиль или водителя.")
            return
        self._values = {
            "entity_type": self.entity_type.currentData(),
            "entity_id": self.entity.currentData(),
            "kind": self.kind.currentText(),
            "number": self.number.text().strip(),
            "issue_date": _iso(self.issue),
            "expiry_date": _iso(self.expiry),
            "notes": self.notes.text().strip(),
        }
        self.accept()


class WaybillDialog(_FormDialog):
    def __init__(self, conn, waybill, parent=None):
        super().__init__("Путевой лист", parent)
        self.conn = conn
        self.waybill = waybill
        self.export_requested = False
        form = waybill.get("form") or {}
        self.info = QLabel(
            "№ %s от %s · %s — %s"
            % (
                waybill["waybill_no"],
                _date_text(waybill["date"]),
                waybill["plate"],
                waybill["brand_model"],
            )
        )
        self.info.setWordWrap(True)
        self.driver = _driver_combo(
            conn,
            form.get("driver_id") or waybill.get("driver_id"),
            allow_empty=True,
        )
        self.template = QComboBox()
        self.template.addItem("Легковой — Приложение № 10", "light")
        self.template.addItem("Грузовой — Приложение № 11", "cargo")
        _select_combo(
            self.template,
            form.get("form_template") or "light",
        )
        self.glonass = QCheckBox("ГЛОНАСС установлен (на будущее)")
        self.glonass.setChecked(bool(waybill.get("has_glonass")))
        self.transport_kind = QComboBox()
        self.transport_kind.setEditable(True)
        self.transport_kind.addItems(
            [
                "Служебная поездка",
                "Перевозка грузов",
                "Перевозка пассажиров",
                "Другое",
            ]
        )
        self.transport_kind.setCurrentText(
            form.get("transport_kind") or "Служебная поездка"
        )
        self.task = QLineEdit(str(form.get("task") or ""))
        self.route = QLineEdit(str(form.get("route") or ""))
        self.departure_time = QLineEdit(
            str(form.get("departure_time") or "")
        )
        self.departure_time.setPlaceholderText("чч:мм")
        self.return_time = QLineEdit(str(form.get("return_time") or ""))
        self.return_time.setPlaceholderText("чч:мм")
        self.notes = QTextEdit(str(form.get("notes") or ""))
        self.notes.setMaximumHeight(70)
        status = "Медосмотр: %s; техконтроль: %s; готовность: %s." % (
            waybill.get("med_result") or "нет данных",
            waybill.get("tech_result") or "нет данных",
            waybill.get("readiness") or "",
        )
        issues = waybill.get("issues") or []
        if issues:
            status += "\nЗамечания: " + "; ".join(issues)
        self.status = QLabel(status)
        self.status.setWordWrap(True)
        self.form.addRow("Документ:", self.info)
        self.form.addRow("Водитель:", self.driver)
        self.form.addRow("Бланк:", self.template)
        self.form.addRow("ГЛОНАСС:", self.glonass)
        self.form.addRow("Вид перевозки:", self.transport_kind)
        self.form.addRow("Задание:", self.task)
        self.form.addRow("Маршрут:", self.route)
        self.form.addRow("Время выезда:", self.departure_time)
        self.form.addRow("Время возвращения:", self.return_time)
        self.form.addRow("Примечание:", self.notes)
        self.form.addRow("Статус:", self.status)

    def _collect(self):
        if not self.driver.currentData():
            self._error("Выберите водителя.")
            return None
        if not _time_ok(self.departure_time.text()):
            self._error("Время выезда укажите в формате чч:мм.")
            return None
        if not _time_ok(self.return_time.text()):
            self._error("Время возвращения укажите в формате чч:мм.")
            return None
        return {
            "driver_id": self.driver.currentData(),
            "form_template": self.template.currentData(),
            "glonass": self.glonass.isChecked(),
            "transport_kind": self.transport_kind.currentText().strip(),
            "task": self.task.text().strip(),
            "route": self.route.text().strip(),
            "departure_time": self.departure_time.text().strip(),
            "return_time": self.return_time.text().strip(),
            "notes": self.notes.toPlainText().strip(),
        }

    def _on_accept(self):
        values = self._collect()
        if values is None:
            return
        self._values = values
        self.accept()

    def _on_export(self):
        values = self._collect()
        if values is None:
            return
        self._values = values
        self.export_requested = True
        self.accept()


class IncidentDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("ДТП / нарушение", parent)
        self.conn = conn
        self.record = record or {}
        self.vehicle = QComboBox()
        self.vehicle.addItem("— не указан —", None)
        for row in control.list_vehicles(conn):
            self.vehicle.addItem(
                "%s — %s" % (row["plate"], row["brand_model"] or ""),
                int(row["id"]),
            )
        _select_combo(self.vehicle, self.record.get("vehicle_id"))
        self.driver = _driver_combo(
            conn, self.record.get("driver_id"), allow_empty=True
        )
        self.date = _date_edit(self.record.get("incident_date"))
        self.time = _time_edit(self.record.get("incident_time"))
        self.kind = QComboBox()
        self.kind.addItems(control.INCIDENT_KINDS)
        _select_combo(self.kind, self.record.get("kind") or "ДТП")
        self.status = QComboBox()
        self.status.addItems(control.INCIDENT_STATUSES)
        _select_combo(
            self.status, self.record.get("status") or "открыто"
        )
        self.place = QLineEdit(str(self.record.get("place") or ""))
        self.circumstances = QTextEdit(
            str(self.record.get("circumstances") or "")
        )
        self.circumstances.setMaximumHeight(70)
        self.damage = QTextEdit(str(self.record.get("damage") or ""))
        self.damage.setMaximumHeight(60)
        self.victims = QLineEdit(str(self.record.get("victims") or ""))
        self.claim = QLineEdit(str(self.record.get("claim") or ""))
        self.measures = QTextEdit(str(self.record.get("measures") or ""))
        self.measures.setMaximumHeight(60)
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Дата:", self.date)
        self.form.addRow("Время:", self.time)
        self.form.addRow("Вид:", self.kind)
        self.form.addRow("Статус:", self.status)
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Водитель:", self.driver)
        self.form.addRow("Место:", self.place)
        self.form.addRow("Обстоятельства:", self.circumstances)
        self.form.addRow("Повреждения:", self.damage)
        self.form.addRow("Пострадавшие:", self.victims)
        self.form.addRow("Ущерб / выплата:", self.claim)
        self.form.addRow("Мероприятия:", self.measures)
        self.form.addRow("Примечание:", self.notes)

    def _on_accept(self):
        self._values = {
            "incident_date": _iso(self.date),
            "incident_time": self.time.time().toString("HH:mm"),
            "kind": self.kind.currentText(),
            "status": self.status.currentText(),
            "vehicle_id": self.vehicle.currentData(),
            "driver_id": self.driver.currentData(),
            "place": self.place.text().strip(),
            "circumstances": self.circumstances.toPlainText().strip(),
            "damage": self.damage.toPlainText().strip(),
            "victims": self.victims.text().strip(),
            "claim": self.claim.text().strip(),
            "measures": self.measures.toPlainText().strip(),
            "notes": self.notes.text().strip(),
        }
        self.accept()


class ShiftDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("Смена водителя", parent)
        self.conn = conn
        self.record = record or {}
        self.driver = _driver_combo(
            conn, self.record.get("driver_id")
        )
        self.date = _date_edit(self.record.get("shift_date"))
        self.waybill = QLineEdit(str(self.record.get("waybill_no") or ""))
        self.start = QLineEdit(str(self.record.get("shift_start") or ""))
        self.start.setPlaceholderText("чч:мм")
        self.end = QLineEdit(str(self.record.get("shift_end") or ""))
        self.end.setPlaceholderText("чч:мм")
        self.driving = QDoubleSpinBox()
        self.driving.setRange(0, 24)
        self.driving.setDecimals(1)
        self.driving.setSingleStep(0.5)
        self.driving.setValue(float(self.record.get("driving_hours") or 0))
        self.rest = QDoubleSpinBox()
        self.rest.setRange(0, 24)
        self.rest.setDecimals(1)
        self.rest.setSingleStep(0.5)
        self.rest.setValue(float(self.record.get("rest_hours") or 9))
        self.weekly_rest = QDoubleSpinBox()
        self.weekly_rest.setRange(0, 168)
        self.weekly_rest.setDecimals(1)
        self.weekly_rest.setSingleStep(1)
        self.weekly_rest.setValue(
            float(self.record.get("weekly_rest_hours") or 0)
        )
        self.report = QLineEdit(
            str(self.record.get("report_no") or "")
        )
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Дата:", self.date)
        self.form.addRow("Водитель:", self.driver)
        self.form.addRow("Путевой лист №:", self.waybill)
        self.form.addRow("Начало смены:", self.start)
        self.form.addRow("Окончание смены:", self.end)
        self.form.addRow("Вождение, ч:", self.driving)
        self.form.addRow("Отдых, ч:", self.rest)
        self.form.addRow("Недельный отдых, ч:", self.weekly_rest)
        self.form.addRow("Отчёт тахографа №:", self.report)
        self.form.addRow("Примечание:", self.notes)

    def _on_accept(self):
        if not self.driver.currentData():
            self._error("Выберите водителя.")
            return
        if not _time_ok(self.start.text()):
            self._error("Начало смены укажите в формате чч:мм.")
            return
        if not _time_ok(self.end.text()):
            self._error("Окончание смены укажите в формате чч:мм.")
            return
        self._values = {
            "shift_date": _iso(self.date),
            "driver_id": self.driver.currentData(),
            "waybill_no": self.waybill.text().strip(),
            "shift_start": self.start.text().strip(),
            "shift_end": self.end.text().strip(),
            "driving_hours": self.driving.value(),
            "rest_hours": self.rest.value(),
            "weekly_rest_hours": self.weekly_rest.value(),
            "report_no": self.report.text().strip(),
            "source": self.record.get("source") or "ручной",
            "notes": self.notes.text().strip(),
        }
        self.accept()


class PlanTab(QWidget):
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
        add = QPushButton("Добавить норматив")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        export = QPushButton("План в Excel")
        export.clicked.connect(self._export)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (add, edit, delete, export, refresh):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "План считается по нормативам и последней выполненной записи "
            "ТО. Просроченные и ближайшие ТО подсвечиваются."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Машина",
                "Вид ТО",
                "Интервал, км",
                "Интервал, мес.",
                "Последнее ТО",
                "Следующее по дате",
                "Следующее по км",
                "Осталось дней",
                "Осталось км",
                "Статус",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = control.maintenance_plan(self.conn)
        self.table.setRowCount(len(rows))
        overdue = soon = 0
        for index, row in enumerate(rows):
            if row["status"] == "просрочено":
                overdue += 1
            elif row["status"] == "скоро":
                soon += 1
            first = _put(
                self.table,
                index,
                0,
                "%s — %s" % (row["plate"], row["brand_model"] or ""),
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["service_type"])
            _put(self.table, index, 2, row["interval_km"], right=True)
            _put(self.table, index, 3, row["interval_months"], right=True)
            _put(self.table, index, 4, _date_text(row["last_date"]))
            _put(self.table, index, 5, _date_text(row["due_date"]))
            _put(self.table, index, 6, row["due_km"] or "", right=True)
            _put(
                self.table,
                index,
                7,
                row["days_left"] if row["days_left"] is not None else "",
                right=True,
            )
            _put(
                self.table,
                index,
                8,
                row["km_left"] if row["km_left"] is not None else "",
                right=True,
            )
            _put(
                self.table,
                index,
                9,
                row["status"],
                bold=row["status"] in ("просрочено", "скоро"),
                color=_status_color(row["status"]),
            )
        self.summary.setText(
            "Нормативов: %d; просрочено: %d; скоро: %d"
            % (len(rows), overdue, soon)
        )

    def _find(self, norm_id):
        for row in control.list_norms(self.conn):
            if int(row["id"]) == int(norm_id):
                return row
        return None

    def _add(self):
        dialog = NormDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_norm(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Норматив ТО", str(exc))
            return
        self.reload()

    def _edit(self):
        norm_id = _row_id(self.table)
        if not norm_id:
            QMessageBox.information(self, "Норматив ТО", "Выберите строку.")
            return
        record = self._find(norm_id)
        if record is None:
            return
        dialog = NormDialog(self.conn, dict(record), self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_norm(self.conn, dialog.values(), norm_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Норматив ТО", str(exc))
            return
        self.reload()

    def _delete(self):
        norm_id = _row_id(self.table)
        if not norm_id:
            QMessageBox.information(self, "Норматив ТО", "Выберите строку.")
            return
        if not _confirm(
            self, "Норматив ТО", "Удалить выбранный норматив?"
        ):
            return
        try:
            control.delete_norm(self.conn, norm_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Норматив ТО", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_plan)


class RecordFilesDialog(QDialog):
    """Файлы наряда (PDF/сканы/Excel/Word), прикреплённые к ремонту."""

    def __init__(self, conn, record, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.record = dict(record)
        self.setWindowTitle("Наряд и файлы")
        self.setMinimumSize(820, 460)
        layout = QVBoxLayout(self)
        info = QLabel(
            "%s — %s; наряд: %s"
            % (
                _date_text(self.record.get("record_date")),
                self.record.get("plate") or "",
                self.record.get("order_no") or "—",
            )
        )
        info.setWordWrap(True)
        layout.addWidget(info)
        head = QHBoxLayout()
        upload = QPushButton("Загрузить файл")
        upload.clicked.connect(self._upload)
        open_button = QPushButton("Открыть")
        open_button.clicked.connect(self._open)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        for button in (upload, open_button, delete):
            head.addWidget(button)
        head.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        head.addWidget(close)
        layout.addLayout(head)
        self.hint = QLabel(
            "Можно прикрепить наряд-заказ, скан, PDF, Excel или фото. "
            "Файлы хранятся внутри базы и открываются из программы."
        )
        self.hint.setWordWrap(True)
        layout.addWidget(self.hint)
        self.table = _table(
            ["Файл", "Размер", "Добавлен", "Примечание"]
        )
        self.table.doubleClicked.connect(self._open)
        layout.addWidget(self.table, 1)
        self.reload()

    def reload(self):
        rows = control.list_attachments(self.conn, self.record["id"])
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(self.table, index, 0, row["file_name"])
            first.setData(Qt.UserRole, int(row["id"]))
            size = int(row["size"] or 0)
            if size >= 1024 * 1024:
                size_text = "%.1f МБ" % (size / 1024.0 / 1024.0)
            elif size >= 1024:
                size_text = "%.1f КБ" % (size / 1024.0)
            else:
                size_text = "%d Б" % size
            _put(self.table, index, 1, size_text, right=True)
            _put(self.table, index, 2, row["added_at"] or "")
            _put(self.table, index, 3, row["note"])

    def _upload(self):
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Загрузить наряд",
            _repair_orders_folder(),
            "Документы (*.pdf *.doc *.docx *.xls *.xlsx *.jpg *.jpeg "
            "*.png *.tif *.tiff);;Все файлы (*.*)",
        )
        if not path:
            return
        try:
            with open(path, "rb") as file:
                content = file.read()
            control.add_attachment(
                self.conn,
                self.record["id"],
                os.path.basename(path),
                content,
                "",
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Загрузить наряд", str(exc))
            return
        self.reload()

    def _open(self):
        attachment_id = _row_id(self.table)
        if not attachment_id:
            QMessageBox.information(self, "Наряд", "Выберите файл.")
            return
        row = control.get_attachment(self.conn, attachment_id)
        if row is None:
            return
        folder = QStandardPaths.writableLocation(
            QStandardPaths.TempLocation
        )
        if not folder:
            folder = os.path.expanduser("~")
        target = os.path.join(
            folder, "uchet_naryad_%d_%s" % (attachment_id, row["file_name"])
        )
        try:
            with open(target, "wb") as file:
                file.write(row["content"])
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Открыть файл", str(exc))
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(target))

    def _delete(self):
        attachment_id = _row_id(self.table)
        if not attachment_id:
            QMessageBox.information(self, "Наряд", "Выберите файл.")
            return
        if not _confirm(self, "Наряд", "Удалить выбранный файл?"):
            return
        control.delete_attachment(self.conn, attachment_id)
        self.reload()


class HistoryTab(QWidget):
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
        add = QPushButton("Добавить ТО / ремонт")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        import_orders = QPushButton("Загрузить наряд")
        import_orders.clicked.connect(self._import_orders)
        import_orders.setVisible(False)
        template = QPushButton("Шаблон")
        template.clicked.connect(self._template)
        files = QPushButton("Файлы наряда")
        files.clicked.connect(self._files)
        issue = QPushButton("Списать запчасти")
        issue.clicked.connect(self._issue_parts)
        export = QPushButton("История в Excel")
        export.clicked.connect(self._export)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (
            add,
            edit,
            delete,
            import_orders,
            template,
            files,
            issue,
            export,
            refresh,
        ):
            head.addWidget(button)
        layout.addLayout(head)
        self.table = _table(
            [
                "Дата",
                "Машина",
                "Вид",
                "Наряд",
                "Файлы",
                "Одометр, км",
                "Статус",
                "Работы",
                "Запчасти",
                "Стоимость, руб.",
                "Примечание",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = control.list_records(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                _date_text(row["record_date"]),
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(
                self.table,
                index,
                1,
                "%s — %s" % (row["plate"], row["brand_model"] or ""),
            )
            _put(self.table, index, 2, row["service_type"])
            _put(self.table, index, 3, row["order_no"])
            files_count = int(row["attachments_count"] or 0)
            _put(
                self.table,
                index,
                4,
                str(files_count) if files_count else "",
                right=True,
                color="#1b5e20" if files_count else None,
            )
            _put(
                self.table,
                index,
                5,
                row["odometer"] if row["odometer"] is not None else "",
                right=True,
            )
            _put(
                self.table,
                index,
                6,
                row["status"],
                color=_status_color(row["status"]),
            )
            _put(self.table, index, 7, row["work"])
            _put(self.table, index, 8, row["parts"])
            _put(
                self.table,
                index,
                9,
                self._money(row["cost"]),
                right=True,
            )
            _put(self.table, index, 10, row["notes"])
        self.summary.setText("Записей: %d" % len(rows))

    @staticmethod
    def _money(value):
        if value in (None, ""):
            return ""
        return ("%.2f" % float(value)).replace(".", ",")

    def _find(self, record_id):
        for row in control.list_records(self.conn):
            if int(row["id"]) == int(record_id):
                return row
        return None

    def _add(self):
        dialog = ServiceDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_record(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ТО / ремонт", str(exc))
            return
        self.reload()

    def _edit(self):
        record_id = _row_id(self.table)
        if not record_id:
            QMessageBox.information(self, "ТО / ремонт", "Выберите строку.")
            return
        record = self._find(record_id)
        if record is None:
            return
        dialog = ServiceDialog(self.conn, dict(record), self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_record(self.conn, dialog.values(), record_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ТО / ремонт", str(exc))
            return
        self.reload()

    def _delete(self):
        record_id = _row_id(self.table)
        if not record_id:
            QMessageBox.information(self, "ТО / ремонт", "Выберите строку.")
            return
        if not _confirm(self, "ТО / ремонт", "Удалить выбранную запись?"):
            return
        try:
            control.delete_record(self.conn, record_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ТО / ремонт", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_history)

    def _refresh_related(self):
        main = self.window()
        page = getattr(main, "page_control", None)
        for name in ("plan", "waybill"):
            widget = getattr(page, name, None)
            reload = getattr(widget, "reload", None)
            if callable(reload):
                reload()

    def _template(self):
        path, _selected = QFileDialog.getSaveFileName(
            self,
            "Шаблон наряда",
            os.path.join(_repair_orders_folder(), "Шаблон наряда.xlsx"),
            "Excel (*.xlsx)",
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            repair_orders.save_template(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Шаблон наряда", str(exc))
            return
        QMessageBox.information(
            self, "Шаблон наряда", "Шаблон сохранён:\n%s" % path
        )

    def _import_orders(self):
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Загрузить наряд",
            _repair_orders_folder(),
            "Excel/CSV (*.xlsx *.xlsm *.csv)",
        )
        if not path:
            return
        is_book = repair_orders.looks_like_work_order_book(path)
        attach = (
            QMessageBox.question(
                self,
                "Загрузить наряд",
                "Прикрепить исходный файл к импортированным записям?\n"
                "Файл будет скопирован в базу.",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            == QMessageBox.Yes
        )
        try:
            if is_book:
                result = repair_orders.import_work_orders(
                    self.conn, path, attach_source=attach
                )
            else:
                result = repair_orders.import_repairs(
                    self.conn, path, attach_source=attach
                )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Загрузить наряд", str(exc))
            return
        text = (
            "Загружено: %d; пропущено: %d."
            % (result["imported"], result["skipped"])
        )
        if result["errors"]:
            text += "\n\n" + "\n".join(result["errors"][:10])
        QMessageBox.information(self, "Загрузить наряд", text)
        self.reload()
        self._refresh_related()

    def _files(self):
        record_id = _row_id(self.table)
        if not record_id:
            QMessageBox.information(
                self, "Наряд", "Выберите запись ремонта."
            )
            return
        record = self._find(record_id)
        if record is None:
            return
        RecordFilesDialog(self.conn, record, self).exec_()
        self.reload()

    def _report23(self):
        Report23Dialog(self.conn, self).exec_()
        self.reload()

    def _issue_parts(self):
        record_id = _row_id(self.table)
        if not record_id:
            QMessageBox.information(
                self, "Списать запчасти", "Выберите запись ремонта."
            )
            return
        if not parts.list_parts(self.conn):
            QMessageBox.information(
                self,
                "Списать запчасти",
                "Склад запчастей пуст. Добавьте позиции в разделе "
                "«Склад» → «Запчасти».",
            )
            return
        record = self._find(record_id)
        if record is None:
            return
        dialog = MovementDialog(
            self.conn,
            self,
            prefill={
                "kind": "расход",
                "vehicle_id": record["vehicle_id"],
                "maintenance_record_id": record["id"],
            },
        )
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            parts.save_movement(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Списать запчасти", str(exc))
            return
        main = self.window()
        for name in ("page_parts_stock", "page_parts_movements"):
            page = getattr(main, name, None)
            reload = getattr(page, "reload", None)
            if callable(reload):
                reload()


class WaybillTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._loading = False
        self._month_initialized = False
        self._cars_initialized = False
        self._rows = []
        self._scope_rows = []
        self._rows_by_entry = {}
        self._build()
        self.reload()

    def _build(self):
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        self.month_combo = QComboBox()
        self.month_combo.setMinimumWidth(190)
        self.month_combo.currentIndexChanged.connect(self.reload)
        head.addWidget(QLabel("Месяц:"))
        head.addWidget(self.month_combo)
        self.only_issues = QCheckBox("Только требующие внимания")
        self.only_issues.stateChanged.connect(self.reload)
        head.addWidget(self.only_issues)
        layout.addLayout(head)
        car_row = QHBoxLayout()
        car_row.addWidget(QLabel("Машина:"))
        self.car_filter = QComboBox()
        self.car_filter.setMinimumWidth(260)
        self.car_filter.currentIndexChanged.connect(self.reload)
        car_row.addWidget(self.car_filter)
        car_row.addWidget(
            QLabel(
                "Показаны путевые листы только выбранной машины; "
                "для всех машин выберите «Все машины»."
            )
        )
        car_row.addStretch(1)
        self.bulk_release_button = QPushButton(
            "Оформить всех и выпустить"
        )
        self.bulk_release_button.setToolTip(
            "Создать медосмотр и техконтроль для всех ПЛ месяца по всем "
            "машинам и выпустить их (кроме проблемных)."
        )
        self.bulk_release_button.clicked.connect(self._bulk_release)
        car_row.addWidget(self.bulk_release_button)
        self.release_period_button = QPushButton(
            "Выпустить всё за период"
        )
        self.release_period_button.setToolTip(
            "Выпустить все ПЛ выбранного месяца по всем машинам, кроме "
            "отмеченных проблемой; неготовые — после подтверждения."
        )
        self.release_period_button.clicked.connect(self._release_period)
        car_row.addWidget(self.release_period_button)
        layout.addLayout(car_row)
        self.note = QLabel(
            "Путевые листы берутся из ежедневника. Медосмотр и техконтроль "
            "подтягиваются из журналов; документы и ТО — из своих разделов. "
            "Двойной щелчок открывает путевой лист. «Выпустить» выпускает "
            "выбранный ПЛ, а если строка не выбрана — все ПЛ выбранной "
            "машины (или всех машин, если выбрано «Все машины»); "
            "отмеченные «Проблемой» пропускаются. «Выпустить всё за "
            "период» — все ПЛ месяца по всем машинам сразу (неготовые — "
            "после подтверждения). «Оформить всех и выпустить» — "
            "массово проставить медосмотр и техконтроль и выпустить. "
            "Бланки путевых листов (Приложения № 10 и № 11) формируются "
            "во вкладке «Приложения»; «Пути» — подбор маршрутов и расчёт "
            "километража."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        actions = QHBoxLayout()
        actions.addStretch(1)
        open_button = QPushButton("Путевой лист")
        open_button.clicked.connect(self._open_waybill)
        release_button = QPushButton("Выпустить")
        release_button.setToolTip(
            "Выпустить выбранный ПЛ; если строка не выбрана — выпустить "
            "все ПЛ выбранной машины (или всех машин), кроме отмеченных "
            "проблемой."
        )
        release_button.clicked.connect(self._release_waybill)
        problem_button = QPushButton("Проблема")
        problem_button.clicked.connect(self._problem_waybill)
        routes_button = QPushButton("Пути")
        routes_button.setToolTip(
            "Подобрать примерные маршруты по пробегу ежедневника и "
            "рассчитать километраж"
        )
        routes_button.clicked.connect(self._fill_routes)
        pretrip_button = QPushButton("Техконтроль")
        pretrip_button.clicked.connect(self._quick_pretrip)
        medical_button = QPushButton("Медосмотр")
        medical_button.clicked.connect(self._quick_medical)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (
            open_button,
            release_button,
            problem_button,
            routes_button,
            pretrip_button,
            medical_button,
            refresh,
        ):
            actions.addWidget(button)
        layout.addLayout(actions)
        self.table = _table(
            [
                "Дата",
                "ПЛ №",
                "Машина",
                "Водитель",
                "Медосмотр",
                "Техконтроль",
                "Готовность",
                "Выпуск",
                "Замечания",
            ]
        )
        self.table.doubleClicked.connect(self._open_waybill)
        layout.addWidget(self.table, 1)

    def _load_months(self):
        selected = self.month_combo.currentData()
        months = waybills.available_months(self.conn)
        self.month_combo.blockSignals(True)
        self.month_combo.clear()
        self.month_combo.addItem("Все месяцы", None)
        for item in months:
            self.month_combo.addItem(
                "%s (%d)" % (item["label"], item["waybill_count"]),
                (item["year"], item["month"]),
            )
        if not self._month_initialized:
            self.month_combo.setCurrentIndex(1 if months else 0)
            self._month_initialized = True
        elif selected is not None:
            found = self.month_combo.findData(selected)
            self.month_combo.setCurrentIndex(found if found >= 0 else (1 if months else 0))
        else:
            self.month_combo.setCurrentIndex(0)
        self.month_combo.blockSignals(False)

    def _load_cars(self, rows):
        seen = {}
        for row in rows:
            vehicle_id = int(row["vehicle_id"])
            if vehicle_id not in seen:
                seen[vehicle_id] = [row["plate"], 0]
            seen[vehicle_id][1] += 1
        current = self.car_filter.currentData()
        self.car_filter.blockSignals(True)
        self.car_filter.clear()
        self.car_filter.addItem("Все машины", None)
        for vehicle_id, (plate, count) in sorted(
            seen.items(), key=lambda item: item[1][0]
        ):
            self.car_filter.addItem(
                "%s (%d ПЛ)" % (plate, count), vehicle_id
            )
        if not self._cars_initialized:
            self.car_filter.setCurrentIndex(1 if seen else 0)
            self._cars_initialized = True
        elif current is not None:
            index = self.car_filter.findData(int(current))
            self.car_filter.setCurrentIndex(
                index if index >= 0 else (1 if seen else 0)
            )
        else:
            self.car_filter.setCurrentIndex(0)
        self.car_filter.blockSignals(False)

    def _selected_month(self):
        data = self.month_combo.currentData()
        if isinstance(data, tuple) and len(data) == 2:
            return int(data[0]), int(data[1])
        return None, None

    def reload(self):
        if self._loading:
            return
        self._loading = True
        try:
            self._load_months()
            year, month = self._selected_month()
            all_rows = waybills.list_waybills(
                self.conn, year=year, month=month
            )
            self._load_cars(all_rows)
            car_id = self.car_filter.currentData()
            rows = [
                row
                for row in all_rows
                if car_id is None
                or int(row["vehicle_id"]) == int(car_id)
            ]
            self._scope_rows = rows
            self._month_total = len(all_rows)
            self._rows_by_entry = {
                int(row["entry_id"]): row for row in rows
            }
            ready = sum(1 for row in rows if row["readiness"] == "Готов")
            warnings = sum(
                1 for row in rows if row["readiness"] == "Готов с замечаниями"
            )
            not_ready = sum(
                1 for row in rows if row["readiness"] == "Не готов"
            )
            released = sum(
                1 for row in rows if row["release_status"] == "выпущен"
            )
            problems = sum(
                1 for row in rows if row["release_status"] == "проблема"
            )
            if self.only_issues.isChecked():
                rows = [
                    row for row in rows if row["readiness"] != "Готов"
                ]
            self._rows = rows
            self.table.setRowCount(len(rows))
            for index, row in enumerate(rows):
                first = _put(self.table, index, 0, _date_text(row["date"]))
                first.setData(Qt.UserRole, int(row["entry_id"]))
                _put(self.table, index, 1, row["waybill_no"])
                _put(
                    self.table,
                    index,
                    2,
                    "%s — %s" % (row["plate"], row["brand_model"]),
                )
                _put(self.table, index, 3, row["driver_name"])
                _put(
                    self.table,
                    index,
                    4,
                    row["med_result"] or "нет",
                    color=_status_color(
                        "не допущен"
                        if row["med_result"] == "не допущен"
                        else ("нет данных" if not row["med_result"] else "")
                    ),
                )
                _put(
                    self.table,
                    index,
                    5,
                    row["tech_result"] or "нет",
                    color=_status_color(
                        "не допущен"
                        if row["tech_result"] == "не допущен"
                        else ("нет данных" if not row["tech_result"] else "")
                    ),
                )
                readiness = row["readiness"]
                color = (
                    "#c62828"
                    if readiness == "Не готов"
                    else "#a15c00"
                    if readiness == "Готов с замечаниями"
                    else "#1b5e20"
                )
                _put(
                    self.table,
                    index,
                    6,
                    readiness,
                    bold=readiness != "Готов",
                    color=color,
                )
                release_text = self._release_text(row)
                release_item = _put(
                    self.table,
                    index,
                    7,
                    release_text,
                    bold=bool(row["release_status"]),
                    color=(
                        "#c62828"
                        if row["release_status"] == "проблема"
                        else "#1b5e20"
                        if row["release_status"] == "выпущен"
                        else None
                    ),
                )
                if row["release_problem"]:
                    release_item.setToolTip(
                        "Проблема: " + row["release_problem"]
                    )
                issues_item = _put(
                    self.table,
                    index,
                    8,
                    "; ".join(row["issues"]),
                )
                issues_item.setToolTip("; ".join(row["issues"]))
            self.summary.setText(
                "ПЛ: %d (в месяце %d); выпущено: %d; проблемы: %d; готово: %d; "
                "с замечаниями: %d; не готово: %d; показано: %d"
                % (
                    len(self._scope_rows),
                    getattr(self, "_month_total", len(self._scope_rows)),
                    released,
                    problems,
                    ready,
                    warnings,
                    not_ready,
                    len(rows),
                )
            )
        finally:
            self._loading = False

    @staticmethod
    def _release_text(row):
        if row["release_problem"]:
            return "проблема: " + row["release_problem"]
        if row["released_at"]:
            try:
                stamp = datetime.datetime.fromisoformat(
                    str(row["released_at"])
                ).strftime("%d.%m.%Y %H:%M")
            except ValueError:
                stamp = str(row["released_at"])
            return "выпущен " + stamp
        return "—"

    def _selected_row(self):
        entry_id = _row_id(self.table)
        if not entry_id:
            return None
        return self._rows_by_entry.get(int(entry_id))

    def _require_row(self):
        row = self._selected_row()
        if row is None:
            QMessageBox.information(
                self, "Выпуск", "Выберите путевой лист в таблице."
            )
        return row

    def _export_waybill(self, vehicle_id, date):
        try:
            folder = _waybill_folder()
            path = waybill_export.export_waybill(
                self.conn, vehicle_id, date, folder
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Путевой лист", str(exc))
            return
        QMessageBox.information(
            self, "Путевой лист", "Файл сохранён:\n%s" % path
        )
        QDesktopServices.openUrl(QUrl.fromLocalFile(folder))

    @staticmethod
    def _operator():
        return getpass.getuser()

    def _release_one(self, row):
        if row["release_problem"]:
            QMessageBox.warning(
                self,
                "Выпуск",
                "ПЛ отмечен проблемой:\n%s\nСначала снимите проблему "
                "кнопкой «Проблема»." % row["release_problem"],
            )
            return
        if row["released_at"]:
            QMessageBox.information(
                self, "Выпуск", "Этот путевой лист уже выпущен."
            )
            return
        if row["readiness"] == "Не готов":
            if not _confirm(
                self,
                "Выпуск",
                "Путевой лист не готов:\n%s\n\nВсё равно выпустить?"
                % "; ".join(row["issues"] or ["есть блокирующие замечания"]),
            ):
                return
        try:
            waybills.release_waybill(
                self.conn,
                row["vehicle_id"],
                row["date"],
                self._operator(),
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Выпуск", str(exc))
            return
        self.reload()

    def _release_all(self):
        rows = list(self._rows_by_entry.values())
        if self.car_filter.currentData() is None:
            scope = "все машины"
        else:
            scope = "машина %s" % self.car_filter.currentText()
        self._release_rows(rows, scope)

    def _release_period(self):
        year, month = self._selected_month()
        rows = waybills.list_waybills(
            self.conn, year=year, month=month
        )
        self._release_rows(
            rows,
            "весь период: %s" % self.month_combo.currentText(),
        )

    def _bulk_release(self):
        year, month = self._selected_month()
        if year is None:
            months = waybills.available_months(self.conn)
            if months:
                year, month = int(months[0]["year"]), int(months[0]["month"])
            else:
                today = datetime.date.today()
                year, month = today.year, today.month
        BulkReleaseDialog(
            self.conn, self, year=year, month=month
        ).exec_()
        self.reload()

    def _release_rows(self, rows, scope_text):
        if not rows:
            QMessageBox.information(
                self, "Выпуск", "За выбранный период путевых листов нет."
            )
            return
        problems = [row for row in rows if row["release_problem"]]
        already = [row for row in rows if row["released_at"]]
        candidates = [
            row
            for row in rows
            if not row["release_problem"] and not row["released_at"]
        ]
        if not candidates:
            QMessageBox.information(
                self,
                "Выпуск",
                "Нет ПЛ для выпуска: уже выпущено %d, проблемных %d."
                % (len(already), len(problems)),
            )
            return
        not_ready = [
            row for row in candidates if row["readiness"] == "Не готов"
        ]
        text = (
            "Выпустить путевые листы (%s): %d.\n"
            "Уже выпущено: %d; проблемных (пропустить): %d."
            % (
                scope_text,
                len(candidates),
                len(already),
                len(problems),
            )
        )
        if not_ready:
            no_med = sum(
                1 for row in not_ready if not row["med_result"]
            )
            no_tech = sum(
                1 for row in not_ready if not row["tech_result"]
            )
            text += (
                "\n\nВнимание: не готовы %d ПЛ (без медосмотра: %d, "
                "без техконтроля: %d). Выпустить их всё равно?"
                % (len(not_ready), no_med, no_tech)
            )
        answer = QMessageBox.question(
            self,
            "Выпуск",
            text,
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        done = 0
        errors = []
        for row in candidates:
            try:
                waybills.release_waybill(
                    self.conn,
                    row["vehicle_id"],
                    row["date"],
                    self._operator(),
                )
                done += 1
            except Exception as exc:  # noqa: BLE001
                errors.append("%s: %s" % (row["waybill_no"], exc))
        self.reload()
        text = (
            "Выпущено: %d; пропущено проблемных: %d; уже было выпущено: %d."
            % (done, len(problems), len(already))
        )
        if errors:
            text += "\n\n" + "\n".join(errors[:8])
        QMessageBox.information(self, "Выпуск", text)

    def _release_waybill(self):
        row = self._selected_row()
        if row is not None:
            self._release_one(row)
            return
        self._release_all()

    def _problem_waybill(self):
        row = self._require_row()
        if row is None:
            return
        text, ok = QInputDialog.getMultiLineText(
            self,
            "Проблема выпуска",
            "Что мешает выпустить ПЛ? (пусто — снять проблему)",
            row["release_problem"] or "",
        )
        if not ok:
            return
        try:
            waybills.set_release_problem(
                self.conn,
                row["vehicle_id"],
                row["date"],
                text.strip(),
                self._operator(),
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Проблема выпуска", str(exc))
            return
        self.reload()

    def _open_waybill_export(self):
        year, month = self._selected_month()
        if year is None:
            months = waybills.available_months(self.conn)
            if months:
                year, month = int(months[0]["year"]), int(months[0]["month"])
            else:
                today = datetime.date.today()
                year, month = today.year, today.month
        WaybillExportDialog(
            self.conn,
            self,
            year=year,
            month=month,
            vehicle_id=self.car_filter.currentData(),
        ).exec_()
        self.reload()

    def _fill_routes(self):
        year, month = self._selected_month()
        if year is None:
            months = waybills.available_months(self.conn)
            if months:
                year, month = int(months[0]["year"]), int(months[0]["month"])
            else:
                today = datetime.date.today()
                year, month = today.year, today.month
        RouteFillDialog(
            self.conn, self, year=year, month=month
        ).exec_()
        self.reload()

    def _open_waybill(self):
        row = self._require_row()
        if row is None:
            return
        dialog = WaybillDialog(self.conn, row, self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            waybills.save_form(
                self.conn,
                row["vehicle_id"],
                row["date"],
                dialog.values(),
            )
            control.set_vehicle_glonass(
                self.conn,
                row["vehicle_id"],
                bool(dialog.values().get("glonass")),
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Путевой лист", str(exc))
            return
        self.reload()
        if dialog.export_requested:
            self._export_waybill(row["vehicle_id"], row["date"])

    def _quick_pretrip(self):
        row = self._require_row()
        if row is None:
            return
        record = row.get("pretrip")
        if record is not None:
            dialog = PretripDialog(self.conn, dict(record), self)
            dialog.waybill.setText(row["waybill_no"])
        else:
            dialog = PretripDialog(
                self.conn,
                parent=self,
                prefill={
                    "vehicle_id": row["vehicle_id"],
                    "driver_id": row["driver_id"],
                    "check_date": row["date"],
                    "check_time": datetime.datetime.now().strftime("%H:%M"),
                    "waybill_no": row["waybill_no"],
                    "odometer": row["odometer_start"],
                },
            )
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            if record is not None:
                control.save_pretrip(
                    self.conn, dialog.values(), int(record["id"])
                )
            else:
                control.save_pretrip(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Предрейсовый контроль", str(exc))
            return
        self.reload()

    def _quick_medical(self):
        row = self._require_row()
        if row is None:
            return
        record = row.get("medical")
        if record is not None:
            dialog = MedicalDialog(self.conn, dict(record), self)
            dialog.waybill.setText(row["waybill_no"])
        else:
            dialog = MedicalDialog(
                self.conn,
                parent=self,
                prefill={
                    "driver_id": row["driver_id"],
                    "check_date": row["date"],
                    "check_time": datetime.datetime.now().strftime("%H:%M"),
                    "waybill_no": row["waybill_no"],
                },
            )
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            if record is not None:
                control.save_medical(
                    self.conn, dialog.values(), int(record["id"])
                )
            else:
                control.save_medical(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Медосмотры", str(exc))
            return
        self.reload()


class PretripTab(QWidget):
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
        add = QPushButton("Добавить проверку")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        export = QPushButton("Журнал в Excel")
        export.clicked.connect(self._export)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (add, edit, delete, export, refresh):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Журнал предрейсового контроля. Отметьте проверенные системы; "
            "неисправности и результат фиксируются в записи."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Дата",
                "Время",
                "Машина",
                "Водитель",
                "Одометр, км",
                "Путевой лист",
                "Результат",
                "Неисправности",
                "Кто проверял",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = control.list_pretrip(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                _date_text(row["check_date"]),
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["check_time"])
            _put(
                self.table,
                index,
                2,
                "%s — %s" % (row["plate"], row["brand_model"] or ""),
            )
            _put(self.table, index, 3, row["driver_name"] or "")
            _put(
                self.table,
                index,
                4,
                row["odometer"] if row["odometer"] is not None else "",
                right=True,
            )
            _put(self.table, index, 5, row["waybill_no"])
            _put(
                self.table,
                index,
                6,
                row["result"],
                bold=row["result"] == "не допущен",
                color=_status_color(
                    "не допущен" if row["result"] == "не допущен" else ""
                ),
            )
            _put(self.table, index, 7, row["defects"])
            _put(self.table, index, 8, row["inspector"])
        self.summary.setText("Проверок: %d" % len(rows))

    def _find(self, check_id):
        for row in control.list_pretrip(self.conn):
            if int(row["id"]) == int(check_id):
                return row
        return None

    def _add(self):
        dialog = PretripDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_pretrip(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Предрейсовый контроль", str(exc))
            return
        self.reload()

    def _edit(self):
        check_id = _row_id(self.table)
        if not check_id:
            QMessageBox.information(
                self, "Предрейсовый контроль", "Выберите строку."
            )
            return
        record = self._find(check_id)
        if record is None:
            return
        dialog = PretripDialog(self.conn, dict(record), self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_pretrip(self.conn, dialog.values(), check_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Предрейсовый контроль", str(exc))
            return
        self.reload()

    def _delete(self):
        check_id = _row_id(self.table)
        if not check_id:
            QMessageBox.information(
                self, "Предрейсовый контроль", "Выберите строку."
            )
            return
        if not _confirm(
            self, "Предрейсовый контроль", "Удалить выбранную проверку?"
        ):
            return
        try:
            control.delete_pretrip(self.conn, check_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Предрейсовый контроль", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_pretrip)


class MedicalTab(QWidget):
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
        add = QPushButton("Добавить медосмотр")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        export = QPushButton("Журнал в Excel")
        export.clicked.connect(self._export)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (add, edit, delete, export, refresh):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Журнал предрейсовых, послерейсовых и периодических "
            "медосмотров. Хранится только результат и допуск, без "
            "медицинских подробностей."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Дата",
                "Время",
                "Водитель",
                "Вид",
                "Результат",
                "Путевой лист",
                "Медработник",
                "Организация",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = control.list_medical(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                _date_text(row["check_date"]),
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["check_time"])
            _put(self.table, index, 2, row["driver_name"] or "")
            _put(self.table, index, 3, row["kind"])
            _put(
                self.table,
                index,
                4,
                row["result"],
                bold=row["result"] == "не допущен",
                color=_status_color(
                    "не допущен" if row["result"] == "не допущен" else ""
                ),
            )
            _put(self.table, index, 5, row["waybill_no"])
            _put(self.table, index, 6, row["medical_worker"])
            _put(self.table, index, 7, row["organization"])
        self.summary.setText("Осмотров: %d" % len(rows))

    def _find(self, check_id):
        for row in control.list_medical(self.conn):
            if int(row["id"]) == int(check_id):
                return row
        return None

    def _add(self):
        dialog = MedicalDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_medical(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Медосмотры", str(exc))
            return
        self.reload()

    def _edit(self):
        check_id = _row_id(self.table)
        if not check_id:
            QMessageBox.information(self, "Медосмотры", "Выберите строку.")
            return
        record = self._find(check_id)
        if record is None:
            return
        dialog = MedicalDialog(self.conn, dict(record), self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_medical(self.conn, dialog.values(), check_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Медосмотры", str(exc))
            return
        self.reload()

    def _delete(self):
        check_id = _row_id(self.table)
        if not check_id:
            QMessageBox.information(self, "Медосмотры", "Выберите строку.")
            return
        if not _confirm(self, "Медосмотры", "Удалить выбранный медосмотр?"):
            return
        try:
            control.delete_medical(self.conn, check_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Медосмотры", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_medical)


class DocumentsTab(QWidget):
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
        add = QPushButton("Добавить документ")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        export = QPushButton("Список в Excel")
        export.clicked.connect(self._export)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (add, edit, delete, export, refresh):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Сроки ОСАГО, диагностической карты, водительских удостоверений "
            "и медицинских справок. Просроченные и ближайшие — подсвечены."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Объект",
                "Вид документа",
                "Номер",
                "Выдано",
                "Действует до",
                "Осталось дней",
                "Статус",
                "Примечание",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = control.list_documents(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                "%s: %s"
                % (
                    "Автомобиль" if row["entity_type"] == "vehicle" else "Водитель",
                    row["entity_name"] or "",
                ),
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["kind"])
            _put(self.table, index, 2, row["number"])
            _put(self.table, index, 3, _date_text(row["issue_date"]))
            _put(self.table, index, 4, _date_text(row["expiry_date"]))
            _put(
                self.table,
                index,
                5,
                row["days_left"] if row["days_left"] is not None else "",
                right=True,
            )
            _put(
                self.table,
                index,
                6,
                row["status"],
                bold=row["status"] in ("просрочено", "скоро"),
                color=_status_color(row["status"]),
            )
            _put(self.table, index, 7, row["notes"])
        self.summary.setText("Документов: %d" % len(rows))

    def _find(self, document_id):
        for row in control.list_documents(self.conn):
            if int(row["id"]) == int(document_id):
                return row
        return None

    def _add(self):
        dialog = DocumentDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_document(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Документы", str(exc))
            return
        self.reload()

    def _edit(self):
        document_id = _row_id(self.table)
        if not document_id:
            QMessageBox.information(self, "Документы", "Выберите строку.")
            return
        record = self._find(document_id)
        if record is None:
            return
        dialog = DocumentDialog(self.conn, dict(record), self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_document(self.conn, dialog.values(), document_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Документы", str(exc))
            return
        self.reload()

    def _delete(self):
        document_id = _row_id(self.table)
        if not document_id:
            QMessageBox.information(self, "Документы", "Выберите строку.")
            return
        if not _confirm(self, "Документы", "Удалить выбранный документ?"):
            return
        try:
            control.delete_document(self.conn, document_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Документы", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_documents)


class IncidentsTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._rows = []
        self._rows_by_id = {}
        self._build()
        self.reload()

    def _build(self):
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        self.only_open = QCheckBox("Только открытые")
        self.only_open.stateChanged.connect(self.reload)
        head.addWidget(self.only_open)
        add = QPushButton("Добавить")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        export = QPushButton("В Excel")
        export.clicked.connect(self._export)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (add, edit, delete, export, refresh):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Журнал ДТП и нарушений ПДД. Открытые записи попадают в замечания "
            "«Выпуска» и на «Главную»."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Дата",
                "Время",
                "Вид",
                "Машина",
                "Водитель",
                "Место",
                "Обстоятельства",
                "Ущерб / выплата",
                "Статус",
                "Мероприятия",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = control.list_incidents(self.conn)
        total = len(rows)
        open_count = sum(1 for row in rows if row["status"] == "открыто")
        if self.only_open.isChecked():
            rows = [row for row in rows if row["status"] == "открыто"]
        self._rows = rows
        self._rows_by_id = {int(row["id"]): row for row in rows}
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                _date_text(row["incident_date"]),
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["incident_time"])
            _put(self.table, index, 2, row["kind"])
            _put(
                self.table,
                index,
                3,
                "%s — %s"
                % (row["plate"] or "", row["brand_model"] or ""),
            )
            _put(self.table, index, 4, row["driver_name"] or "")
            _put(self.table, index, 5, row["place"])
            _put(self.table, index, 6, row["circumstances"])
            _put(self.table, index, 7, row["claim"])
            _put(
                self.table,
                index,
                8,
                row["status"],
                bold=row["status"] == "открыто",
                color="#c62828"
                if row["status"] == "открыто"
                else "#1b5e20",
            )
            _put(self.table, index, 9, row["measures"])
        self.summary.setText(
            "Всего: %d; открыто: %d; показано: %d"
            % (total, open_count, len(rows))
        )

    def _find(self, incident_id):
        for row in control.list_incidents(self.conn):
            if int(row["id"]) == int(incident_id):
                return row
        return None

    def _add(self):
        dialog = IncidentDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_incident(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ДТП / нарушение", str(exc))
            return
        self.reload()

    def _edit(self):
        incident_id = _row_id(self.table)
        if not incident_id:
            QMessageBox.information(self, "ДТП / нарушение", "Выберите строку.")
            return
        record = self._find(incident_id)
        if record is None:
            return
        dialog = IncidentDialog(self.conn, dict(record), self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            control.save_incident(self.conn, dialog.values(), incident_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ДТП / нарушение", str(exc))
            return
        self.reload()

    def _delete(self):
        incident_id = _row_id(self.table)
        if not incident_id:
            QMessageBox.information(self, "ДТП / нарушение", "Выберите строку.")
            return
        if not _confirm(
            self, "ДТП / нарушение", "Удалить выбранную запись?"
        ):
            return
        try:
            control.delete_incident(self.conn, incident_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ДТП / нарушение", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_incidents)


class WeeklyShiftsDialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Недельная сводка режима труда и отдыха")
        self.setMinimumSize(900, 480)
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        head.addWidget(close)
        layout.addLayout(head)
        note = QLabel(
            "Недельное вождение — не более 56 ч; недельный отдых — не менее "
            "42 ч (если он указан в смене)."
        )
        note.setWordWrap(True)
        layout.addWidget(note)
        self.table = _table(
            [
                "Водитель",
                "Неделя",
                "Смен",
                "Вождение, ч",
                "Отдых, ч",
                "Недельный отдых, ч",
                "Замечания",
            ]
        )
        layout.addWidget(self.table, 1)
        self.reload()

    def reload(self):
        rows = shifts.weekly_summary(self.conn)
        self.table.setRowCount(len(rows))
        violated = 0
        for index, row in enumerate(rows):
            _put(self.table, index, 0, row["driver_name"])
            _put(self.table, index, 1, row["week"])
            _put(self.table, index, 2, row["shifts"], right=True)
            _put(
                self.table,
                index,
                3,
                ("%.1f" % row["driving_hours"]).replace(".", ","),
                right=True,
                color="#c62828"
                if row["driving_hours"] > shifts.MAX_WEEK_DRIVING_HOURS
                else None,
            )
            _put(
                self.table,
                index,
                4,
                ("%.1f" % row["rest_hours"]).replace(".", ","),
                right=True,
            )
            _put(
                self.table,
                index,
                5,
                ("%.1f" % row["weekly_rest_hours"]).replace(".", ","),
                right=True,
            )
            if row["issues"]:
                violated += 1
            _put(
                self.table,
                index,
                6,
                "; ".join(row["issues"]),
                color="#c62828" if row["issues"] else None,
            )
        self.summary.setText(
            "Водитель-недель: %d; с нарушениями: %d"
            % (len(rows), violated)
        )


class ShiftsTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._rows = []
        self._rows_by_id = {}
        self._build()
        self.reload()

    def _build(self):
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        self.only_issues = QCheckBox("Только с замечаниями")
        self.only_issues.stateChanged.connect(self.reload)
        head.addWidget(self.only_issues)
        add = QPushButton("Добавить смену")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        import_tacho = QPushButton("Загрузить тахограф")
        import_tacho.clicked.connect(self._import_tacho)
        import_tacho.setVisible(False)
        template = QPushButton("Шаблон")
        template.clicked.connect(self._template)
        weekly = QPushButton("Неделя")
        weekly.clicked.connect(self._weekly)
        export = QPushButton("В Excel")
        export.clicked.connect(self._export)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        for button in (
            add,
            edit,
            delete,
            import_tacho,
            template,
            weekly,
            export,
            refresh,
        ):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Смены водителей и режим труда/отдыха. Контроль: вождение не "
            "более 9 ч (до 10 ч — замечание), отдых не менее 9 ч, "
            "вождение за неделю не более 56 ч, недельный отдых не менее "
            "42 ч. Данные можно загрузить из отчёта тахографа."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Дата",
                "Водитель",
                "ПЛ №",
                "Начало",
                "Окончание",
                "Вождение, ч",
                "Отдых, ч",
                "Недельный отдых, ч",
                "Замечания",
                "Отчёт / источник",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)

    def reload(self):
        rows = shifts.list_shifts(self.conn)
        self._weekly = shifts.weekly_issues_map(self.conn)
        total = len(rows)
        issue_count = sum(1 for row in rows if self._row_issues(row))
        if self.only_issues.isChecked():
            rows = [row for row in rows if self._row_issues(row)]
        self._rows = rows
        self._rows_by_id = {int(row["id"]): row for row in rows}
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                _date_text(row["shift_date"]),
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["driver_name"])
            _put(self.table, index, 2, row["waybill_no"])
            _put(self.table, index, 3, row["shift_start"])
            _put(self.table, index, 4, row["shift_end"])
            _put(
                self.table,
                index,
                5,
                ("%.1f" % float(row["driving_hours"] or 0)).replace(".", ","),
                right=True,
            )
            _put(
                self.table,
                index,
                6,
                ("%.1f" % float(row["rest_hours"] or 0)).replace(".", ","),
                right=True,
            )
            _put(
                self.table,
                index,
                7,
                ("%.1f" % float(row["weekly_rest_hours"] or 0)).replace(
                    ".", ","
                ),
                right=True,
            )
            issues = self._row_issues(row)
            _put(
                self.table,
                index,
                8,
                "; ".join(issues),
                color="#c62828" if issues else None,
            )
            source = row["source"] or "ручной"
            if row["report_no"]:
                source += " № " + row["report_no"]
            _put(self.table, index, 9, source)
        self.summary.setText(
            "Смен: %d; с замечаниями: %d; показано: %d; недель с "
            "нарушениями: %d"
            % (
                total,
                issue_count,
                len(rows),
                len(self._weekly),
            )
        )

    def _row_issues(self, row):
        issues = list(shifts.shift_issues(row))
        issues += self._weekly.get(
            (
                int(row["driver_id"]),
                shifts.week_key(row["shift_date"]),
            ),
            [],
        )
        return list(dict.fromkeys(issues))

    def _find(self, shift_id):
        for row in shifts.list_shifts(self.conn):
            if int(row["id"]) == int(shift_id):
                return row
        return None

    def _add(self):
        dialog = ShiftDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            shifts.save_shift(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Смена водителя", str(exc))
            return
        self.reload()

    def _edit(self):
        shift_id = _row_id(self.table)
        if not shift_id:
            QMessageBox.information(self, "Смена водителя", "Выберите строку.")
            return
        record = self._find(shift_id)
        if record is None:
            return
        dialog = ShiftDialog(self.conn, dict(record), self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            shifts.save_shift(self.conn, dialog.values(), shift_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Смена водителя", str(exc))
            return
        self.reload()

    def _delete(self):
        shift_id = _row_id(self.table)
        if not shift_id:
            QMessageBox.information(self, "Смена водителя", "Выберите строку.")
            return
        if not _confirm(self, "Смена водителя", "Удалить выбранную смену?"):
            return
        try:
            shifts.delete_shift(self.conn, shift_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Смена водителя", str(exc))
            return
        self.reload()

    def _export(self):
        _export_excel(self, self.conn, control_export.export_shifts)

    def _refresh_related(self):
        main = self.window()
        page = getattr(main, "page_control", None)
        waybill = getattr(page, "waybill", None)
        reload = getattr(waybill, "reload", None)
        if callable(reload):
            reload()

    def _import_tacho(self):
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Загрузить тахограф",
            _shifts_folder(),
            "Excel/CSV (*.xlsx *.xlsm *.csv)",
        )
        if not path:
            return
        try:
            result = tachograph.import_shifts(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Загрузить тахограф", str(exc))
            return
        text = (
            "Загружено: %d; пропущено: %d."
            % (result["imported"], result["skipped"])
        )
        if result["errors"]:
            text += "\n\n" + "\n".join(result["errors"][:10])
        QMessageBox.information(self, "Загрузить тахограф", text)
        self.reload()
        self._refresh_related()

    def _template(self):
        path, _selected = QFileDialog.getSaveFileName(
            self,
            "Шаблон тахографа",
            os.path.join(_shifts_folder(), "Шаблон тахографа.xlsx"),
            "Excel (*.xlsx)",
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            tachograph.save_template(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Шаблон тахографа", str(exc))
            return
        QMessageBox.information(
            self, "Шаблон тахографа", "Шаблон сохранён:\n%s" % path
        )

    def _weekly(self):
        WeeklyShiftsDialog(self.conn, self).exec_()


class ControlPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.tabs = QTabWidget()
        self.plan = PlanTab(self)
        self.history = HistoryTab(self)
        self.waybill = WaybillTab(self)
        self.pretrip = PretripTab(self)
        self.medical = MedicalTab(self)
        self.documents = DocumentsTab(self)
        self.incidents = IncidentsTab(self)
        self.shifts = ShiftsTab(self)
        self.glonass = GlonassTab(self)
        self.tabs.addTab(self.plan, "План ТО")
        self.tabs.addTab(self.history, "История работ")
        self.tabs.addTab(self.waybill, "Выпуск")
        self.tabs.addTab(self.pretrip, "Предрейсовый контроль")
        self.tabs.addTab(self.medical, "Медосмотры")
        self.tabs.addTab(self.documents, "Документы")
        self.tabs.addTab(self.incidents, "ДТП и нарушения")
        self.tabs.addTab(self.shifts, "Смены")
        self.tabs.addTab(self.glonass, "ГЛОНАСС")
        self.tabs.currentChanged.connect(self._tab_changed)
        layout.addWidget(self.tabs)

    def _tab_changed(self, _index):
        widget = self.tabs.currentWidget()
        refresh = getattr(widget, "reload", None)
        if callable(refresh):
            refresh()

    def refresh(self):
        self.plan.reload()
        self.history.reload()
        self.waybill.reload()
        self.pretrip.reload()
        self.medical.reload()
        self.documents.reload()
        self.incidents.reload()
        self.shifts.reload()
        self.glonass.reload()
