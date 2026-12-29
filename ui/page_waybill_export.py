# -*- coding: utf-8 -*-
"""Путевые листы: список, редактирование и выгрузка бланков Excel."""

import os

from PyQt5.QtCore import QStandardPaths, Qt, QUrl
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core import control, waybills, waybill_export
from core import daily_store as store
from ui.page_parts import _put, _row_id, _table


MONTHS = (
    "январь",
    "февраль",
    "март",
    "апрель",
    "май",
    "июнь",
    "июль",
    "август",
    "сентябрь",
    "октябрь",
    "ноябрь",
    "декабрь",
)


def _waybill_folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "Путевые листы")
    os.makedirs(folder, exist_ok=True)
    return folder


def _fmt(value):
    try:
        number = float(value)
    except (TypeError, ValueError):
        return ""
    if abs(number - round(number)) < 0.005:
        return str(int(round(number)))
    return ("%.1f" % number).replace(".", ",")


class WaybillExportDialog(QDialog):
    def __init__(
        self, conn, parent=None, year=None, month=None, vehicle_id=None
    ):
        super().__init__(parent)
        self.conn = conn
        self._initial_vehicle = vehicle_id
        self._cars_initialized = False
        self.setWindowTitle("Путевые листы")
        self.setMinimumSize(1500, 760)
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        head.addWidget(QLabel("Месяц:"))
        self.month = QComboBox()
        self.month.addItems(MONTHS)
        latest = store.latest_month(conn)
        default_year = (
            int(year)
            if year
            else (int(latest["year"]) if latest is not None else 2026)
        )
        default_month = (
            int(month)
            if month
            else (int(latest["month"]) if latest is not None else 1)
        )
        self.year = QSpinBox()
        self.year.setRange(2020, 2035)
        self.year.setValue(default_year)
        self.month.setCurrentIndex(max(0, min(11, default_month - 1)))
        head.addWidget(self.month)
        head.addWidget(QLabel("Год:"))
        head.addWidget(self.year)
        head.addStretch(1)
        edit = QPushButton("Редактировать ПЛ")
        edit.clicked.connect(self._edit)
        route = QPushButton("Маршрут")
        route.setToolTip("Пути и километраж выбранного ПЛ")
        route.clicked.connect(self._route)
        routes = QPushButton("Пути и километраж")
        routes.clicked.connect(self._route_fill)
        export_selected = QPushButton("Выгрузить выбранные")
        export_selected.setObjectName("primary")
        export_selected.clicked.connect(self._export_selected)
        export_all = QPushButton("Выгрузить все")
        export_all.clicked.connect(self._export_all)
        folder = QPushButton("Открыть папку")
        folder.clicked.connect(self._open_folder)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        for button in (
            edit,
            route,
            routes,
            export_selected,
            export_all,
            folder,
            close,
        ):
            head.addWidget(button)
        layout.addLayout(head)
        self.tabs = QTabWidget()
        layout.addWidget(self.tabs, 1)
        list_page = QWidget()
        list_layout = QVBoxLayout(list_page)
        list_layout.setContentsMargins(6, 6, 6, 6)
        filter_row = QHBoxLayout()
        filter_row.addWidget(QLabel("Машина:"))
        self.car_filter = QComboBox()
        self.car_filter.setMinimumWidth(260)
        self.car_filter.currentIndexChanged.connect(self._reload)
        filter_row.addWidget(self.car_filter)
        filter_row.addWidget(
            QLabel(
                "Список можно ограничить одной машиной; «Все машины» — "
                "весь месяц. Редактирование, маршрут и выгрузка — в этом "
                "же окне."
            )
        )
        filter_row.addStretch(1)
        self.bulk_button = QPushButton("Оформить всех и выпустить")
        self.bulk_button.setToolTip(
            "Массово создать медосмотр и техконтроль для всех ПЛ месяца "
            "по всем машинам и выпустить их (кроме проблемных)."
        )
        self.bulk_button.clicked.connect(self._bulk_release)
        filter_row.addWidget(self.bulk_button)
        list_layout.addLayout(filter_row)
        self.note = QLabel(
            "Выделите строки (Ctrl/Shift или «Выгрузить все») и нажмите "
            "«Выгрузить выбранные» — будут сформированы официальные бланки "
            "Приложения № 10/11 в папке «Документы\\Учёт механика\\Путевые "
            "листы». Двойной щелчок открывает путевой лист для "
            "редактирования; «Маршрут» — расчёт путей."
        )
        self.note.setWordWrap(True)
        list_layout.addWidget(self.note)
        self.summary = QLabel("")
        list_layout.addWidget(self.summary)
        self.table = _table(
            [
                "Дата",
                "ПЛ №",
                "Машина",
                "Водитель",
                "Пробег, км",
                "Маршрут",
                "Выпуск",
                "Готовность",
            ]
        )
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.doubleClicked.connect(self._edit)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(5, QHeaderView.Interactive)
        self.table.setColumnWidth(5, 340)
        header.setStretchLastSection(True)
        list_layout.addWidget(self.table, 1)
        self.tabs.addTab(list_page, "Список ПЛ")

        self.route_page = QWidget()
        route_layout = QVBoxLayout(self.route_page)
        route_layout.setContentsMargins(6, 6, 6, 6)
        self.route_layout = route_layout
        self.route_placeholder = QLabel(
            "Выберите путевой лист в списке и нажмите «Маршрут» — "
            "здесь появятся его маршруты и расчёт километража."
        )
        self.route_placeholder.setWordWrap(True)
        route_layout.addWidget(self.route_placeholder)
        self.tabs.addTab(self.route_page, "Маршрут")

        from ui.page_routes import RouteLearningDialog, RouteLibraryDialog

        self.library_tab = RouteLibraryDialog(self.conn, self)
        self._prepare_embedded(self.library_tab)
        self.tabs.addTab(self.library_tab, "Маршруты")
        self.learning_tab = RouteLearningDialog(self.conn, self)
        self._prepare_embedded(self.learning_tab)
        self.tabs.addTab(self.learning_tab, "Мои маршруты")
        self.route_dialog = None
        self._route_entry_id = None
        self.route_layout.addStretch(1)
        self.month.currentIndexChanged.connect(self._reload)
        self.year.valueChanged.connect(self._reload)
        self._rows = []
        self._reload()

    @staticmethod
    def _prepare_embedded(dialog):
        dialog.setWindowFlags(Qt.Widget)
        for button in dialog.findChildren(QPushButton):
            if button.text() in ("Закрыть", "Отмена"):
                button.hide()
        return dialog

    def _load_cars(self, rows):
        seen = {}
        for row in rows:
            vehicle_id = int(row["vehicle_id"])
            if vehicle_id not in seen:
                seen[vehicle_id] = [row["plate"], 0]
            seen[vehicle_id][1] += 1
        current = (
            self.car_filter.currentData()
            if self._cars_initialized
            else self._initial_vehicle
        )
        self.car_filter.blockSignals(True)
        self.car_filter.clear()
        self.car_filter.addItem("Все машины", None)
        for vehicle_id, (plate, count) in sorted(
            seen.items(), key=lambda item: item[1][0]
        ):
            self.car_filter.addItem(
                "%s (%d ПЛ)" % (plate, count), vehicle_id
            )
        if current is None:
            self.car_filter.setCurrentIndex(0)
        else:
            index = self.car_filter.findData(int(current))
            self.car_filter.setCurrentIndex(index if index >= 0 else 0)
        self._cars_initialized = True
        self.car_filter.blockSignals(False)

    def _reload(self, *_args):
        year = int(self.year.value())
        month = int(self.month.currentIndex()) + 1
        all_rows = waybills.list_waybills(
            self.conn, year=year, month=month
        )
        self._load_cars(all_rows)
        car_id = self.car_filter.currentData()
        rows = [
            row
            for row in all_rows
            if car_id is None or int(row["vehicle_id"]) == int(car_id)
        ]
        self._rows = list(rows)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                ".".join(reversed(str(row["date"]).split("-"))),
            )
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
                _fmt(row.get("mileage")),
                right=True,
            )
            route = (row.get("form") or {}).get("route") or ""
            route_item = _put(self.table, index, 5, route)
            route_item.setToolTip(route)
            if row["release_problem"]:
                release_text = "проблема: " + row["release_problem"]
                release_color = "#c62828"
            elif row["released_at"]:
                release_text = "выпущен"
                release_color = "#1b5e20"
            else:
                release_text = "—"
                release_color = None
            _put(
                self.table,
                index,
                6,
                release_text,
                color=release_color,
            )
            _put(
                self.table,
                index,
                7,
                row["readiness"],
                color=(
                    "#c62828"
                    if row["readiness"] == "Не готов"
                    else "#a15c00"
                    if row["readiness"] == "Готов с замечаниями"
                    else "#1b5e20"
                ),
            )
        self.summary.setText(
            "ПЛ: %d; с маршрутом: %d; выпущено: %d; проблем: %d"
            % (
                len(rows),
                sum(
                    1
                    for row in rows
                    if (row.get("form") or {}).get("route")
                ),
                sum(1 for row in rows if row["released_at"]),
                sum(1 for row in rows if row["release_problem"]),
            )
        )

    def _row_by_id(self, row_id):
        for row in self._rows:
            if int(row["entry_id"]) == int(row_id):
                return row
        return None

    def _current_row(self):
        row_id = _row_id(self.table)
        if row_id:
            row = self._row_by_id(row_id)
            if row is not None:
                return row
        QMessageBox.information(self, "Путевые листы", "Выберите строку.")
        return None

    def _selected_rows(self):
        model = self.table.selectionModel()
        rows = []
        if model is not None:
            for index in model.selectedRows():
                item = self.table.item(index.row(), 0)
                if item is None:
                    continue
                row = self._row_by_id(item.data(Qt.UserRole))
                if row is not None:
                    rows.append(row)
        return rows

    def _edit(self):
        row = self._current_row()
        if row is None:
            return
        from ui.page_control import WaybillDialog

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
        self._reload()

    def _route(self):
        row = self._current_row()
        if row is None:
            return
        from ui.page_routes import RouteLegsDialog

        while self.route_layout.count():
            item = self.route_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.setParent(None)
                widget.deleteLater()
        self.route_dialog = RouteLegsDialog(self.conn, row, self)
        self._prepare_embedded(self.route_dialog)
        self.route_dialog.accepted.connect(self._route_saved)
        self.route_layout.addWidget(self.route_dialog, 1)
        self.route_dialog.show()
        self._route_entry_id = int(row["entry_id"])
        self.tabs.setCurrentIndex(1)

    def _route_saved(self):
        entry_id = self._route_entry_id
        self._reload()
        if entry_id is None:
            return
        for index, row in enumerate(self._rows):
            if int(row["entry_id"]) == int(entry_id):
                self.table.selectRow(index)
                break
        self._route()

    def _route_fill(self):
        from ui.page_routes import RouteFillDialog

        RouteFillDialog(
            self.conn,
            self,
            year=int(self.year.value()),
            month=int(self.month.currentIndex()) + 1,
        ).exec_()
        self._reload()

    def _bulk_release(self):
        from ui.page_bulk_release import BulkReleaseDialog

        BulkReleaseDialog(
            self.conn,
            self,
            year=int(self.year.value()),
            month=int(self.month.currentIndex()) + 1,
        ).exec_()
        self._reload()

    def _export_rows(self, rows):
        if not rows:
            QMessageBox.information(
                self, "Выгрузка ПЛ", "Нет строк для выгрузки."
            )
            return
        folder = _waybill_folder()
        done = 0
        errors = []
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            for index, row in enumerate(rows, 1):
                try:
                    waybill_export.export_waybill(
                        self.conn,
                        row["vehicle_id"],
                        row["date"],
                        folder,
                    )
                    done += 1
                except Exception as exc:  # noqa: BLE001
                    errors.append(
                        "%s от %s: %s"
                        % (row["waybill_no"], row["date"], exc)
                    )
                if index % 10 == 0:
                    QApplication.processEvents()
        finally:
            QApplication.restoreOverrideCursor()
        if done:
            QDesktopServices.openUrl(QUrl.fromLocalFile(folder))
        text = "Выгружено бланков: %d.\nПапка: %s" % (done, folder)
        if errors:
            text += "\n\nОшибки (%d):\n%s" % (
                len(errors),
                "\n".join(errors[:8]),
            )
        QMessageBox.information(self, "Выгрузка ПЛ", text)

    def _export_selected(self):
        rows = self._selected_rows()
        if not rows:
            QMessageBox.information(
                self,
                "Выгрузка ПЛ",
                "Выделите нужные строки в таблице (Ctrl/Shift) или "
                "нажмите «Выгрузить все».",
            )
            return
        self._export_rows(rows)

    def _export_all(self):
        self._export_rows(self._rows)

    def _open_folder(self):
        folder = _waybill_folder()
        QDesktopServices.openUrl(QUrl.fromLocalFile(folder))


__all__ = ["WaybillExportDialog"]
