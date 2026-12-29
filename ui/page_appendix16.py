# -*- coding: utf-8 -*-
"""Вкладка «Приложение № 16»: ежедневный/месячный срез из ежедневника."""

from __future__ import annotations

import datetime
import os

from PyQt5.QtCore import QStandardPaths, Qt, QUrl
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core import appendix16_report
from core import daily_store as store
from core import db as core_db
from ui import appendix16_export


class Appendix16PreviewDialog(QDialog):
    """Предпросмотр данных Приложения № 16 перед выгрузкой в Excel."""

    def __init__(self, parent, conn, year, month, report_date):
        super(Appendix16PreviewDialog, self).__init__(parent)
        self.setWindowTitle(
            "Предпросмотр Приложения № 16 — %s"
            % store.month_label(year, month)
        )
        self.setMinimumSize(1500, 700)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        try:
            data = appendix16_report.preview_data(
                conn, year, month, through_date=report_date
            )
        except Exception as exc:  # noqa: BLE001
            layout.addWidget(
                QLabel("Не удалось подготовить предпросмотр:\n%s" % exc)
            )
            close = QPushButton("Закрыть")
            close.clicked.connect(self.reject)
            layout.addWidget(close, 0, Qt.AlignRight)
            return
        self.data = data
        head = QHBoxLayout()
        title = QLabel(
            "Приложение № 16 · %s · срез на %s"
            % (
                store.month_label(year, month),
                report_date.strftime("%d.%m.%Y"),
            )
        )
        title.setStyleSheet("font-size:14pt; font-weight:600;")
        head.addWidget(title)
        head.addStretch(1)
        head.addWidget(
            QLabel("Машин: %d" % len(data["machines"]))
        )
        layout.addLayout(head)
        layout.addWidget(
            QLabel(
                "Так данные попадут в Excel. Точный вид и печать — "
                "после сохранения файла и открытия его в Excel."
            )
        )
        if data["unmatched_plates"]:
            warning = QLabel(
                "В реестре не найдены машины с записями: %s"
                % ", ".join(data["unmatched_plates"])
            )
            warning.setWordWrap(True)
            warning.setStyleSheet(
                "background:#fff8e1; border:1px solid #d8c38a; padding:6px;"
            )
            layout.addWidget(warning)
        self.table = QTableWidget()
        headers = [
            "№",
            "Марка",
            "Тип",
            "Госномер",
            "Год",
            "База",
            "Владелец",
        ] + [str(day) for day in range(1, 32)]
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.verticalHeader().setVisible(False)
        self.table.setRowCount(len(data["machines"]))
        colors = {
            "1": "#e8f5e9",
            "2": "#e3f2fd",
            "ВЫХ": "#eeeeee",
            "С": "#fdecea",
        }
        self.table.setColumnWidth(0, 36)
        self.table.setColumnWidth(1, 180)
        self.table.setColumnWidth(2, 150)
        self.table.setColumnWidth(3, 130)
        self.table.setColumnWidth(4, 60)
        self.table.setColumnWidth(5, 150)
        self.table.setColumnWidth(6, 120)
        for day in range(31):
            self.table.setColumnWidth(7 + day, 60)
        for row_index, machine in enumerate(data["machines"]):
            values = [
                machine["number"],
                machine["brand"],
                machine["type"],
                machine["plate"],
                machine["year"],
                machine["base"],
                machine["owner"],
            ] + machine["days"]
            for column, value in enumerate(values):
                item = QTableWidgetItem(
                    "" if value is None else str(value)
                )
                if column >= 7:
                    item.setTextAlignment(Qt.AlignCenter)
                    color = colors.get(str(value or ""))
                    if color:
                        from PyQt5.QtGui import QColor

                        item.setBackground(QColor(color))
                self.table.setItem(row_index, column, item)
        self.table.horizontalHeader().setSectionResizeMode(
            QHeaderView.Interactive
        )
        layout.addWidget(self.table, 1)
        buttons = QHBoxLayout()
        buttons.addStretch(1)
        save = QPushButton("Сохранить в Excel…")
        save.setObjectName("primary")
        save.clicked.connect(self.accept)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.reject)
        buttons.addWidget(save)
        buttons.addWidget(close)
        layout.addLayout(buttons)


class Appendix16Page(QWidget):
    def __init__(self, parent=None):
        super(Appendix16Page, self).__init__(parent)
        self.setObjectName("page")
        self.conn = core_db.shared_connection()
        self._build_ui()
        self._init_state()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 12, 18, 12)
        root.setSpacing(8)

        head = QHBoxLayout()
        left = QVBoxLayout()
        left.setSpacing(2)
        title = QLabel("Приложение № 16")
        title.setObjectName("pageTitle")
        self.info_label = QLabel("")
        self.info_label.setObjectName("muted")
        left.addWidget(title)
        left.addWidget(self.info_label)
        head.addLayout(left)
        head.addStretch(1)
        self.export_button = QPushButton("Сформировать и сохранить…")
        self.export_button.setObjectName("primary")
        self.export_button.setToolTip(
            "Сформировать Приложение № 16 за выбранный месяц и сохранить Excel"
        )
        self.export_button.clicked.connect(self._export)
        self.open_folder_button = QPushButton("Открыть папку")
        self.open_folder_button.clicked.connect(self._open_folder)
        head.addWidget(self.export_button)
        head.addWidget(self.open_folder_button)
        root.addLayout(head)

        toolbar = QHBoxLayout()
        toolbar.addWidget(QLabel("Месяц:"))
        self.month_combo = QComboBox()
        self.month_combo.addItems(
            [name.capitalize() for name in store.MONTH_NAMES]
        )
        toolbar.addWidget(self.month_combo)
        self.year_spin = QSpinBox()
        self.year_spin.setRange(2025, 2035)
        toolbar.addWidget(self.year_spin)
        toolbar.addSpacing(12)
        hint = QLabel(
            "Текущий месяц — срез на сегодня; прошедший месяц — за весь месяц."
        )
        hint.setObjectName("muted")
        toolbar.addWidget(hint)
        toolbar.addStretch(1)
        root.addLayout(toolbar)

        self.summary_label = QLabel("")
        self.summary_label.setObjectName("muted")
        self.summary_label.setWordWrap(True)
        root.addWidget(self.summary_label)

        help_frame = QFrame()
        help_frame.setObjectName("appendixHelp")
        help_frame.setAttribute(Qt.WA_StyledBackground, True)
        help_frame.setStyleSheet(
            """
            QFrame#appendixHelp {
                background-color: #ffffff;
                border: 1px solid #c7bfae;
            }
            QFrame#appendixHelp QLabel {
                color: #222222;
                background: transparent;
            }
            """
        )
        help_layout = QVBoxLayout(help_frame)
        help_layout.setContentsMargins(16, 12, 16, 12)
        help_layout.setSpacing(8)
        caption = QLabel("Как формируется Приложение № 16")
        caption.setStyleSheet("font-size: 11pt; font-weight: 600;")
        help_layout.addWidget(caption)
        rules = QLabel(
            "• Заполненные дни берутся из ежедневника.\n"
            "• В рабочий день с записью — «1», в выходной/праздник с записью — «2».\n"
            "• Выходной/праздник без записи — «ВЫХ»; рабочий день без записи "
            "остаётся пустым (это не выходной).\n"
            "• Если месяц открыт — заполняем по сегодняшний день; будущие дни "
            "(включая выходные) остаются пустыми. Если месяц закрыт — весь месяц.\n"
            "• Списанные машины отмечаются «С».\n"
            "• Состав и реквизиты машин берутся из реестра; если реестр "
            "не синхронизирован — из вложенного шаблона.\n"
            "• Дата среза: текущий месяц — сегодня, прошедший — последний "
            "день месяца."
        )
        rules.setWordWrap(True)
        help_layout.addWidget(rules)
        root.addWidget(help_frame)
        root.addStretch(1)

        self.month_combo.currentIndexChanged.connect(self._on_period_changed)
        self.year_spin.valueChanged.connect(self._on_period_changed)

    def _selected_year_month(self):
        return int(self.year_spin.value()), int(self.month_combo.currentIndex()) + 1

    def _init_state(self):
        info = store.default_month(self.conn)
        if info is not None:
            year, month = int(info["year"]), int(info["month"])
        else:
            now = datetime.date.today()
            year, month = now.year, now.month
        self.year_spin.blockSignals(True)
        self.month_combo.blockSignals(True)
        self.year_spin.setValue(year)
        self.month_combo.setCurrentIndex(month - 1)
        self.year_spin.blockSignals(False)
        self.month_combo.blockSignals(False)
        self.refresh()

    def _on_period_changed(self, *_args):
        self.refresh()

    def _registry_count(self):
        try:
            row = self.conn.execute(
                "SELECT COUNT(*) AS n FROM master_vehicle_registry "
                "WHERE in_appendix16 = 1"
            ).fetchone()
            return int(row["n"]) if row is not None else 0
        except Exception:
            return 0

    def refresh(self):
        year, month = self._selected_year_month()
        month_info = store.get_month(self.conn, year, month)
        if month_info is None:
            status = "нет данных"
        else:
            status = "закрыт" if month_info["status"] == "closed" else "открыт"
        report_date = appendix16_export.report_date_for_month(year, month)
        daily_vehicles = len(store.list_daily_vehicles(self.conn))
        registry_vehicles = self._registry_count()
        report_text = (
            report_date.strftime("%d.%m.%Y")
            if report_date is not None
            else "месяц ещё не начался"
        )
        self.info_label.setText(
            "Ежедневный срез на %s" % report_text
        )
        self.summary_label.setText(
            "Месяц: %s  ·  ежедневник: %s  ·  листов в ежедневнике: %d  ·  "
            "машин в реестре: %d"
            % (
                store.month_label(year, month),
                status,
                daily_vehicles,
                registry_vehicles,
            )
        )

    def _export(self):
        year, month = self._selected_year_month()
        report_date = appendix16_export.report_date_for_month(year, month)
        if report_date is None:
            QMessageBox.warning(
                self,
                "Приложение № 16",
                "Месяц %s ещё не начался." % store.month_label(year, month),
            )
            return
        preview = Appendix16PreviewDialog(
            self, self.conn, year, month, report_date
        )
        if preview.exec_() != QDialog.Accepted:
            return
        result = appendix16_export.export_for_month(
            self, self.conn, year, month
        )
        if result is not None:
            self.refresh()

    def _open_folder(self):
        documents = QStandardPaths.writableLocation(
            QStandardPaths.DocumentsLocation
        ) or os.path.expanduser("~")
        folder = os.path.join(documents, "Учёт механика", "Приложение № 16")
        try:
            os.makedirs(folder, exist_ok=True)
        except OSError:
            pass
        QDesktopServices.openUrl(QUrl.fromLocalFile(folder))
