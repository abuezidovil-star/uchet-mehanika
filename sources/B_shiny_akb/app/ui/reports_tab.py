# -*- coding: utf-8 -*-
"""Вкладка «Отчёты»: предпросмотр данных и выгрузка в Excel в один клик."""

from __future__ import annotations

import os
import tempfile

from openpyxl import load_workbook
from PyQt5.QtCore import Qt, QStandardPaths, QUrl
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTabWidget,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from app.database import get_connection, get_setting, set_setting
from app.excel_export import (
    export_batteries_list,
    export_changeover_history,
    export_tires_list,
    export_vehicles_list,
)
from app.ui import (
    error,
    fill_table,
    info,
    make_date_edit,
    qdate_to_iso,
)


REPORTS = (
    ("vehicles", "Автомобили", "Автомобили.xlsx"),
    ("tires", "Шины", "Шины.xlsx"),
    ("batteries", "АКБ", "АКБ.xlsx"),
    ("history", "История переобувок", "История переобувок.xlsx"),
)


class RequisitesDialog(QDialog):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Реквизиты для карточек шин")
        self.setMinimumWidth(460)
        self.company = QLineEdit()
        self.responsible = QLineEdit()
        with get_connection() as conn:
            self.company.setText(get_setting(conn, "company_name"))
            self.responsible.setText(
                get_setting(conn, "responsible_person")
            )
        form = QFormLayout()
        form.addRow("Организация:", self.company)
        form.addRow("Ответственный за учёт шин:", self.responsible)
        buttons = QDialogButtonBox(
            QDialogButtonBox.Save | QDialogButtonBox.Cancel
        )
        buttons.button(QDialogButtonBox.Save).setText("Сохранить")
        buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout = QVBoxLayout(self)
        layout.addLayout(form)
        layout.addWidget(buttons)

    def accept(self) -> None:
        with get_connection() as conn:
            set_setting(conn, "company_name", self.company.text().strip())
            set_setting(
                conn,
                "responsible_person",
                self.responsible.text().strip(),
            )
        super().accept()


class ReportsTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self._cache = {}
        self._tables = {}
        self._build()
        self.reload()

    def _build(self) -> None:
        top = QHBoxLayout()
        title = QLabel("Отчёты и выгрузка в Excel")
        font = title.font()
        font.setBold(True)
        title.setFont(font)
        top.addWidget(title)
        top.addStretch(1)
        self.requisites_button = QPushButton("Реквизиты…")
        self.requisites_button.setToolTip(
            "Наименование организации и ответственный для карточек шин"
        )
        self.requisites_button.clicked.connect(self.edit_requisites)
        top.addWidget(self.requisites_button)

        self.hint = QLabel(
            "1. Выберите вкладку с нужными данными. "
            "2. Проверьте таблицу. "
            "3. Нажмите «Выгрузить в Excel»."
        )
        self.hint.setWordWrap(True)

        self.tabs = QTabWidget()
        for key, title_text, _filename in REPORTS:
            self.tabs.addTab(self._report_page(key), title_text)
        self.tabs.currentChanged.connect(self._on_tab_changed)

        bottom = QHBoxLayout()
        self.selected_label = QLabel("")
        bottom.addWidget(self.selected_label)
        bottom.addStretch(1)
        self.export_button = QPushButton("Выгрузить в Excel")
        self.export_button.setMinimumHeight(38)
        self.export_button.clicked.connect(self.export_current)
        bottom.addWidget(self.export_button)

        self.folder = self._export_folder()
        self.folder_label = QLabel(
            "Файлы автоматически сохраняются в папку:\n%s" % self.folder
        )
        self.folder_label.setWordWrap(True)
        self.folder_label.setToolTip(self.folder)

        layout = QVBoxLayout(self)
        layout.addLayout(top)
        layout.addWidget(self.hint)
        layout.addWidget(self.tabs, 1)
        layout.addLayout(bottom)
        layout.addWidget(self.folder_label)

    def _report_page(self, key):
        page = QWidget()
        layout = QVBoxLayout(page)
        if key == "history":
            period_row = QHBoxLayout()
            self.use_period = QCheckBox("Ограничить период")
            self.date_from = make_date_edit()
            self.date_to = make_date_edit()
            self.date_from.setEnabled(False)
            self.date_to.setEnabled(False)
            period_row.addWidget(self.use_period)
            period_row.addWidget(QLabel("с"))
            period_row.addWidget(self.date_from)
            period_row.addWidget(QLabel("по"))
            period_row.addWidget(self.date_to)
            period_row.addStretch(1)
            layout.addLayout(period_row)
            self.use_period.toggled.connect(self._history_period_toggled)
            self.date_from.dateChanged.connect(self._history_date_changed)
            self.date_to.dateChanged.connect(self._history_date_changed)
        table = QTableWidget()
        layout.addWidget(table, 1)
        self._tables[key] = table
        return page

    def _history_period_toggled(self, checked: bool) -> None:
        if hasattr(self, "date_from"):
            self.date_from.setEnabled(checked)
            self.date_to.setEnabled(checked)
        if self._current_key() == "history":
            self._cache.pop("history", None)
            self._on_tab_changed(self.tabs.currentIndex())

    def _history_date_changed(self, *_args) -> None:
        if (
            hasattr(self, "use_period")
            and self.use_period.isChecked()
            and self._current_key() == "history"
        ):
            self._cache.pop("history", None)
            self._on_tab_changed(self.tabs.currentIndex())

    def _history_range(self):
        if not hasattr(self, "use_period") or not self.use_period.isChecked():
            return "", ""
        return (
            qdate_to_iso(self.date_from),
            qdate_to_iso(self.date_to),
        )

    def _export_folder(self) -> str:
        base = QStandardPaths.writableLocation(
            QStandardPaths.DocumentsLocation
        )
        if not base:
            base = os.path.expanduser("~")
        return os.path.normpath(
            os.path.join(base, "Учёт механика", "Шины и АКБ")
        )

    def _current_key(self):
        index = self.tabs.currentIndex()
        if 0 <= index < len(REPORTS):
            return REPORTS[index][0]
        return None

    def _on_tab_changed(self, index: int) -> None:
        if index < 0 or index >= len(REPORTS):
            return
        key, title, _filename = REPORTS[index]
        count = self._load_preview(key)
        self.selected_label.setText(
            "К выгрузке: %s — строк: %d" % (title, count)
        )

    def _load_preview(self, key) -> int:
        table = self._tables[key]
        signature = self._history_range() if key == "history" else ()
        cached = self._cache.get(key)
        if cached is None or cached[0] != signature:
            QApplication.setOverrideCursor(Qt.WaitCursor)
            try:
                headers, rows = self._preview_data(key)
            except Exception as exc:  # noqa: BLE001
                headers, rows = ["Ошибка"], [[str(exc)]]
            finally:
                QApplication.restoreOverrideCursor()
            self._cache[key] = (signature, headers, rows)
        else:
            _signature, headers, rows = cached
        fill_table(table, headers, rows)
        return len(rows)

    def _preview_data(self, key):
        with tempfile.TemporaryDirectory(
            prefix="uchet_report_preview_"
        ) as folder:
            path = os.path.join(folder, "report.xlsx")
            with get_connection() as conn:
                self._export_to(conn, key, path)
            workbook = load_workbook(
                path, read_only=True, data_only=True
            )
            try:
                sheet = workbook.active
                all_rows = [
                    [cell.value for cell in row]
                    for row in sheet.iter_rows()
                ]
            finally:
                workbook.close()
        if not all_rows:
            return [], []
        headers = ["" if value is None else str(value) for value in all_rows[0]]
        rows = [
            ["" if value is None else value for value in row]
            for row in all_rows[1:]
        ]
        return headers, rows

    def _export_to(self, conn, key, path) -> None:
        if key == "vehicles":
            export_vehicles_list(conn, path)
        elif key == "tires":
            export_tires_list(conn, path)
        elif key == "batteries":
            export_batteries_list(conn, path)
        elif key == "history":
            date_from, date_to = self._history_range()
            export_changeover_history(conn, path, date_from, date_to)
        else:
            raise ValueError("Неизвестный отчёт")

    def export_current(self) -> None:
        index = self.tabs.currentIndex()
        if index < 0 or index >= len(REPORTS):
            return
        key, title, filename = REPORTS[index]
        folder = self._export_folder()
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, filename)
        try:
            with get_connection() as conn:
                self._export_to(conn, key, path)
        except Exception as exc:  # noqa: BLE001
            error(self, str(exc))
            return
        box = QMessageBox(self)
        box.setWindowTitle("Выгрузка готова")
        box.setIcon(QMessageBox.Information)
        box.setText("Отчёт «%s» сохранён." % title)
        box.setInformativeText("Файл:\n%s" % path)
        open_button = box.addButton("Открыть папку", QMessageBox.ActionRole)
        box.addButton("Закрыть", QMessageBox.AcceptRole)
        box.exec_()
        if box.clickedButton() is open_button:
            QDesktopServices.openUrl(QUrl.fromLocalFile(folder))

    def edit_requisites(self) -> None:
        dialog = RequisitesDialog(self)
        if dialog.exec_() == QDialog.Accepted:
            info(self, "Реквизиты сохранены.")

    def reload(self) -> None:
        self._cache.clear()
        self.folder = self._export_folder()
        self.folder_label.setText(
            "Файлы автоматически сохраняются в папку:\n%s" % self.folder
        )
        self.folder_label.setToolTip(self.folder)
        self._on_tab_changed(self.tabs.currentIndex())
