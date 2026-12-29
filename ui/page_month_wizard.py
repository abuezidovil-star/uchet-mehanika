# -*- coding: utf-8 -*-
"""Мастер закрытия месяца: расхождения → закрытие → маршруты → выгрузка ПЛ."""

import os

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QApplication,
    QDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core import daily_store as store
from ui.page_refuel import RefuelReconcilePage


class MonthCloseWizard(QDialog):
    def __init__(self, daily_page, year, month):
        super().__init__(daily_page)
        self.daily_page = daily_page
        self.conn = daily_page.conn
        self.year = int(year)
        self.month = int(month)
        self._closed = False
        self.route_dialog = None
        self.workspace = None
        self.setWindowTitle(
            "Закрытие месяца · %s" % store.month_label(self.year, self.month)
        )
        self.resize(1580, 840)
        root = QVBoxLayout(self)
        root.setContentsMargins(10, 8, 10, 8)
        head = QHBoxLayout()
        title = QLabel(
            "Закрытие месяца · %s" % store.month_label(self.year, self.month)
        )
        title.setStyleSheet("font-size:15pt; font-weight:600;")
        head.addWidget(title)
        head.addStretch(1)
        root.addLayout(head)
        self.hint = QLabel(
            "Один мастер вместо цепочки окон: сначала расхождения, затем "
            "закрытие месяца, потом маршруты и выгрузка путевых листов."
        )
        self.hint.setWordWrap(True)
        self.hint.setStyleSheet("color:#555;")
        root.addWidget(self.hint)
        self.tabs = QTabWidget()
        root.addWidget(self.tabs, 1)
        self._build_step1()
        self._build_step2()
        self._build_step3()
        self._build_step4()
        self.tabs.setTabEnabled(2, False)
        self.tabs.setTabEnabled(3, False)
        bottom = QHBoxLayout()
        bottom.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        bottom.addWidget(close)
        root.addLayout(bottom)
        info = store.get_month(self.conn, self.year, self.month)
        if info is not None and info["status"] == "closed":
            self._mark_closed(
                {
                    "already_closed": True,
                    "year": self.year,
                    "month": self.month,
                    "next_year": self.year,
                    "next_month": self.month,
                    "report_info": {},
                    "journal_info": {},
                    "journal_error": None,
                }
            )

    # ------------------------------------------------------------------
    # Шаг 1. Расхождения
    # ------------------------------------------------------------------
    def _build_step1(self):
        self.refuel_page = RefuelReconcilePage(self)
        path = self.refuel_page._file_path
        if path and os.path.isfile(path):
            self.refuel_page._auto_load_done = True
            self.refuel_page._load_file(path, show_errors=False)
            index = self.refuel_page.period_combo.findData(
                (self.year, self.month)
            )
            if index >= 0:
                self.refuel_page.period_combo.setCurrentIndex(index)
        self.tabs.addTab(self.refuel_page, "1. Расхождения")

    # ------------------------------------------------------------------
    # Шаг 2. Закрытие месяца
    # ------------------------------------------------------------------
    def _build_step2(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(14, 14, 14, 14)
        self.step2_text = QLabel(
            "Шаг 2 из 4. Закройте месяц %s.\n\n"
            "Данные месяца будут заблокированы, откроется следующий месяц, "
            "остатки и показания спидометра перенесутся в него. Будут "
            "сформированы «Отчёт ГСМ», «Приложение № 16», журналы ГСМ, а "
            "номера путевых листов будут проставлены в ежедневник."
            % store.month_label(self.year, self.month)
        )
        self.step2_text.setWordWrap(True)
        layout.addWidget(self.step2_text)
        self.close_month_button = QPushButton(
            "Закрыть месяц и перейти к маршрутам"
        )
        self.close_month_button.setObjectName("primary")
        self.close_month_button.setMinimumHeight(36)
        self.close_month_button.clicked.connect(self._do_close)
        layout.addWidget(self.close_month_button, 0, Qt.AlignLeft)
        self.step2_status = QLabel("")
        self.step2_status.setWordWrap(True)
        self.step2_status.setStyleSheet(
            "background:#eef7ee; border:1px solid #b8d8b8; padding:9px; "
            "color:#1b5e20;"
        )
        self.step2_status.hide()
        layout.addWidget(self.step2_status)
        layout.addStretch(1)
        self.tabs.addTab(page, "2. Закрыть месяц")

    def _do_close(self):
        answer = QMessageBox.question(
            self,
            "Закрыть месяц",
            "Закрыть %s?\n\nДанные месяца будут заблокированы, откроется "
            "следующий месяц. Продолжить?"
            % store.month_label(self.year, self.month),
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        self.close_month_button.setEnabled(False)
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            result = self.daily_page.close_month_now(
                self.year, self.month
            )
        except Exception as exc:  # noqa: BLE001
            QApplication.restoreOverrideCursor()
            self.close_month_button.setEnabled(True)
            QMessageBox.critical(self, "Закрыть месяц", str(exc))
            return
        finally:
            if QApplication.overrideCursor() is not None:
                QApplication.restoreOverrideCursor()
        self._mark_closed(result)
        self.tabs.setCurrentIndex(2)

    def _mark_closed(self, result):
        self._closed = True
        self._close_result = result
        self.close_month_button.setEnabled(False)
        self.close_month_button.setText("Месяц закрыт")
        self.tabs.setTabEnabled(2, True)
        self.tabs.setTabEnabled(3, True)
        report = result.get("report_info") or {}
        journals = result.get("journal_info") or {}
        next_year = int(result.get("next_year") or self.year)
        next_month = int(result.get("next_month") or self.month)
        lines = [
            "Месяц %s закрыт. Открыт следующий: %s."
            % (
                store.month_label(self.year, self.month),
                store.month_label(next_year, next_month),
            )
        ]
        if report:
            lines.append(
                "Отчёт ГСМ: %s; Приложение № 16: %s."
                % (
                    os.path.basename(report.get("gsm", "")),
                    os.path.basename(report.get("appendix16", "")),
                )
            )
        if journals:
            lines.append(
                "Журналы ГСМ: %s; %s."
                % (
                    os.path.basename(journals.get("waybill_file", "")),
                    os.path.basename(journals.get("departure_file", "")),
                )
            )
        if result.get("journal_error"):
            lines.append(
                "Журналы не сформированы: %s" % result["journal_error"]
            )
        self.step2_status.setText("\n".join(lines))
        self.step2_status.show()
        self._ensure_step3()
        self._ensure_step4()

    # ------------------------------------------------------------------
    # Шаг 3. Маршруты
    # ------------------------------------------------------------------
    def _build_step3(self):
        self.step3_page = QWidget()
        self.step3_layout = QVBoxLayout(self.step3_page)
        self.step3_layout.setContentsMargins(4, 4, 4, 4)
        self.step3_placeholder = QLabel(
            "Сначала закройте месяц на шаге 2 — после этого здесь "
            "появится подбор маршрутов."
        )
        self.step3_placeholder.setWordWrap(True)
        self.step3_layout.addWidget(self.step3_placeholder)
        self.tabs.addTab(self.step3_page, "3. Маршруты")

    def _ensure_step3(self):
        if self.route_dialog is not None:
            return
        from ui.page_routes import RouteFillDialog

        self.step3_placeholder.hide()
        dialog = RouteFillDialog(
            self.conn, self, year=self.year, month=self.month
        )
        self._prepare_embedded(dialog)
        self.route_dialog = dialog
        self.step3_layout.addWidget(dialog)
        dialog.show()

    # ------------------------------------------------------------------
    # Шаг 4. Выгрузка ПЛ
    # ------------------------------------------------------------------
    def _build_step4(self):
        self.step4_page = QWidget()
        self.step4_layout = QVBoxLayout(self.step4_page)
        self.step4_layout.setContentsMargins(4, 4, 4, 4)
        self.step4_placeholder = QLabel(
            "Сначала закройте месяц на шаге 2 — после этого здесь "
            "появится список путевых листов с выгрузкой и редактированием."
        )
        self.step4_placeholder.setWordWrap(True)
        self.step4_layout.addWidget(self.step4_placeholder)
        self.tabs.addTab(self.step4_page, "4. Выгрузить ПЛ")

    def _ensure_step4(self):
        if self.workspace is not None:
            return
        from ui.page_waybill_export import WaybillExportDialog

        self.step4_placeholder.hide()
        dialog = WaybillExportDialog(
            self.conn, self, year=self.year, month=self.month
        )
        self._prepare_embedded(dialog)
        self.workspace = dialog
        self.step4_layout.addWidget(dialog)
        dialog.show()

    @staticmethod
    def _prepare_embedded(dialog):
        dialog.setWindowFlags(Qt.Widget)
        for button in dialog.findChildren(QPushButton):
            if button.text() == "Закрыть":
                button.hide()
        return dialog


__all__ = ["MonthCloseWizard"]
