# -*- coding: utf-8 -*-
"""Вкладка «Приложения»: все 26 приложений регламента в одном месте.

Слева — оглавление (как папка с приложениями), справа — выбранное
приложение: что это, из чего формируется, кнопки «Сформировать из базы»,
«Открыть оригинальный бланк», «Паспорт отчёта», «Открыть папку».

Оригинальные бланки лежат внутри программы (``templates/appendices``),
диск E: при работе не нужен.
"""

import datetime
import os
import shutil

from PyQt5.QtCore import Qt, QUrl
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core import appendices_catalog as catalog
from core import db as core_db


class AppendicesPage(QWidget):
    def __init__(self, parent=None):
        super(AppendicesPage, self).__init__(parent)
        self.setObjectName("pageAppendices")
        self.conn = core_db.shared_connection()
        self._last_result = None
        self._shown = []
        self._current = None
        self._build()
        self._fill_list()
        self._select_number(16)

    # ------------------------------------------------------------------ UI
    def _build(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(10, 8, 10, 8)
        layout.setSpacing(6)

        head = QHBoxLayout()
        title = QLabel("Приложения регламента")
        title.setObjectName("sectionTitle")
        head.addWidget(title)
        head.addStretch(1)
        layout.addLayout(head)
        hint = QLabel(
            "Все 26 приложений встроены в программу. Выберите приложение слева — "
            "готовый отчёт сформируется из данных базы в оригинальном бланке; "
            "рядом автоматически создаётся «Паспорт отчёта» (из чего и когда "
            "загружено). Диск E: при работе не нужен."
        )
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        layout.addWidget(hint)

        controls = QHBoxLayout()
        controls.addWidget(QLabel("Период:"))
        self.month_combo = QComboBox()
        for index, name in enumerate(catalog.MONTHS_NOMINATIVE, start=1):
            self.month_combo.addItem(name.capitalize(), index)
        now = datetime.date.today()
        self.month_combo.setCurrentIndex(now.month - 1)
        self.year_spin = QSpinBox()
        self.year_spin.setRange(2020, 2035)
        self.year_spin.setValue(now.year)
        self.year_spin.setSuffix(" г.")
        self.month_combo.currentIndexChanged.connect(self._sync_period)
        self.year_spin.valueChanged.connect(self._sync_period)
        controls.addWidget(self.month_combo)
        controls.addWidget(self.year_spin)
        controls.addSpacing(18)
        controls.addWidget(QLabel("Показать:"))
        self.filter_combo = QComboBox()
        self.filter_combo.addItem("Все приложения (26)", "all")
        self.filter_combo.addItem("Только готовые из базы", "ready")
        self.filter_combo.addItem("Только бланки", "blank")
        self.filter_combo.currentIndexChanged.connect(self._fill_list)
        controls.addWidget(self.filter_combo)
        controls.addStretch(1)
        self.period_note = QLabel("")
        self.period_note.setObjectName("muted")
        controls.addWidget(self.period_note)
        layout.addLayout(controls)

        splitter = QSplitter(Qt.Horizontal)
        splitter.setChildrenCollapsible(False)

        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["№", "Приложение", "Статус"])
        self.table.verticalHeader().setVisible(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setShowGrid(False)
        self.table.setAlternatingRowColors(False)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        self.table.setMinimumWidth(480)
        self.table.itemSelectionChanged.connect(self._on_select)
        self.table.cellDoubleClicked.connect(self._on_double_click)
        splitter.addWidget(self.table)

        right = QWidget()
        right_layout = QVBoxLayout(right)
        right_layout.setContentsMargins(10, 0, 0, 0)
        right_layout.setSpacing(8)

        card = QFrame()
        card.setObjectName("card")
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(14, 12, 14, 12)
        card_layout.setSpacing(6)
        self.title_label = QLabel("")
        self.title_label.setWordWrap(True)
        self.title_label.setStyleSheet("font-size:14pt; font-weight:600;")
        self.status_label = QLabel("")
        self.status_label.setWordWrap(True)
        self.desc_label = QLabel("")
        self.desc_label.setWordWrap(True)
        self.note_label = QLabel("")
        self.note_label.setWordWrap(True)
        self.meta_label = QLabel("")
        self.meta_label.setWordWrap(True)
        self.meta_label.setObjectName("muted")
        card_layout.addWidget(self.title_label)
        card_layout.addWidget(self.status_label)
        card_layout.addWidget(self.desc_label)
        card_layout.addWidget(self.note_label)
        card_layout.addWidget(self.meta_label)
        right_layout.addWidget(card)

        actions = QHBoxLayout()
        self.generate_btn = QPushButton("Сформировать из базы")
        self.generate_btn.setObjectName("primary")
        self.generate_btn.setMinimumHeight(34)
        self.generate_btn.clicked.connect(self._generate)
        self.blank_btn = QPushButton("Открыть оригинальный бланк")
        self.blank_btn.clicked.connect(self._open_blank)
        self.vehicle_info_btn = QPushButton("Реквизиты ТС (№ 23)")
        self.vehicle_info_btn.setToolTip(
            "Реквизиты машин для Приложения № 23: адрес, собственник, тип ТС"
        )
        self.vehicle_info_btn.clicked.connect(self._open_vehicle_info)
        self.passport_btn = QPushButton("Паспорт отчёта")
        self.passport_btn.clicked.connect(self._open_passport)
        self.folder_btn = QPushButton("Открыть папку")
        self.folder_btn.clicked.connect(self._open_folder)
        actions.addWidget(self.generate_btn)
        actions.addWidget(self.blank_btn)
        actions.addWidget(self.vehicle_info_btn)
        actions.addWidget(self.passport_btn)
        actions.addWidget(self.folder_btn)
        actions.addStretch(1)
        right_layout.addLayout(actions)

        self.result_label = QLabel("")
        self.result_label.setWordWrap(True)
        self.result_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.result_label.setObjectName("muted")
        right_layout.addWidget(self.result_label)

        help_card = QFrame()
        help_card.setObjectName("panel")
        help_layout = QVBoxLayout(help_card)
        help_layout.setContentsMargins(12, 10, 12, 10)
        help_title = QLabel("Что такое «Паспорт отчёта»")
        help_title.setStyleSheet("font-weight:600;")
        help_text = QLabel(
            "Отдельный документ Word рядом с готовым отчётом. В нём указано: "
            "какое приложение, за какой период и когда сформировано; из какой "
            "базы взяты данные; какие таблицы использованы и сколько в них строк; "
            "какие файлы были загружены, откуда и в какое время; какие проверки "
            "пройдены. Паспорт можно приложить к отчёту или использовать при "
            "проверке."
        )
        help_text.setWordWrap(True)
        help_text.setObjectName("muted")
        help_layout.addWidget(help_title)
        help_layout.addWidget(help_text)
        right_layout.addWidget(help_card)
        right_layout.addStretch(1)

        splitter.addWidget(right)
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)
        splitter.setSizes([540, 860])
        layout.addWidget(splitter, 1)

    # --------------------------------------------------------------- data
    def refresh(self):
        """Вызывается главным окном при обновлении данных."""
        self._fill_list()
        current = self._current or 16
        self._select_number(current)
        self._refresh_actions()

    def _fill_list(self):
        mode = self.filter_combo.currentData() if hasattr(self, "filter_combo") else "all"
        selected = self._current
        self.table.blockSignals(True)
        self.table.setRowCount(0)
        self._shown = []
        for item in catalog.APPENDICES:
            if mode == "ready" and item.get("status") != "ready":
                continue
            if mode == "blank" and item.get("status") == "ready":
                continue
            row = self.table.rowCount()
            self.table.insertRow(row)
            self._shown.append(item["no"])
            num_item = QTableWidgetItem(str(item["no"]))
            num_item.setTextAlignment(Qt.AlignCenter)
            num_item.setData(Qt.UserRole, item["no"])
            self.table.setItem(row, 0, num_item)
            name_item = QTableWidgetItem(item["short"])
            name_item.setToolTip(item["title"])
            self.table.setItem(row, 1, name_item)
            status = QTableWidgetItem(catalog.status_label(item["no"]))
            status.setTextAlignment(Qt.AlignCenter)
            if item.get("status") == "ready":
                status.setForeground(Qt.darkGreen)
            else:
                status.setForeground(Qt.gray)
            self.table.setItem(row, 2, status)
            self.table.setRowHeight(row, 30)
        self.table.blockSignals(False)
        if selected in self._shown:
            self._select_number(selected, emit=False)
        elif self._shown:
            self._select_number(self._shown[0], emit=False)

    def _sync_period(self, *_args):
        if self._current is None:
            return
        item = catalog.by_number(self._current)
        is_month = item.get("period") == "month"
        self.month_combo.setEnabled(is_month)
        self.year_spin.setEnabled(True)
        self.period_note.setText(
            "Период: %s" % self._period()
        )

    def _period(self):
        year = int(self.year_spin.value())
        month = int(self.month_combo.currentData() or 1)
        if self._current is not None:
            item = catalog.by_number(self._current)
            if item.get("period") == "year":
                return "%d год" % year
        return "%s %d" % (catalog.MONTHS_NOMINATIVE[month - 1], year)

    def _select_number(self, number, emit=True):
        number = int(number)
        try:
            row = self._shown.index(number)
        except ValueError:
            return
        self.table.blockSignals(True)
        self.table.selectRow(row)
        self.table.blockSignals(False)
        self._show(number)

    def _on_select(self):
        rows = self.table.selectionModel().selectedRows()
        if not rows:
            return
        row = rows[0].row()
        if 0 <= row < len(self._shown):
            self._show(self._shown[row])

    def _on_double_click(self, row, _column):
        if 0 <= row < len(self._shown):
            self._show(self._shown[row])
            item = catalog.by_number(self._current)
            if item.get("status") == "ready":
                self._generate()
            else:
                self._open_blank()

    def _show(self, number):
        number = int(number)
        self._current = number
        item = catalog.by_number(number)
        ready = item.get("status") == "ready"
        self.title_label.setText(
            "Приложение № %d. %s" % (number, item["title"])
        )
        if ready:
            self.status_label.setText("● Готово из базы — можно сформировать отчёт")
            self.status_label.setStyleSheet("color:#1B7F5A; font-weight:600;")
        else:
            self.status_label.setText("● Нужен бланк / данные — сформировать автоматически нельзя")
            self.status_label.setStyleSheet("color:#8A6D3B; font-weight:600;")
        self.desc_label.setText(
            "Что это: %s" % self._kind_text(item)
        )
        if ready:
            self.note_label.setText(
                "Как формируется: %s" % item.get("note", "")
            )
            self.note_label.setVisible(True)
        else:
            self.note_label.setText("Почему нельзя сформировать: %s" % item.get("reason", ""))
            self.note_label.setVisible(True)
        self.meta_label.setText(
            "Оригинальный бланк внутри программы: templates\\appendices\\%s\n"
            "Результат сохраняется в: Документы\\Учёт механика\\Приложения\\Приложение № %d\\"
            % (item["file"], number)
        )
        self._sync_period()
        self._refresh_actions()

    def _kind_text(self, item):
        kinds = {
            "journal": "журнал (таблица записей за период)",
            "report": "отчёт (таблица по машинам/ремонтам за период)",
            "waybill": "путевой лист (отдельный файл на каждый ПЛ)",
            "passport": "паспорт (формуляр) машины (отдельный файл на машину)",
            "plan": "план мероприятий (заполняется вручную)",
            "act": "акт (заполняется комиссией)",
            "order": "приказ (заполняется и подписывается вручную)",
        }
        return kinds.get(item.get("kind"), "документ")

    def _out_dir(self, number=None):
        number = self._current if number is None else number
        return os.path.join(
            catalog.default_output_root(), "Приложение № %d" % int(number)
        )

    def _passport_path(self, number=None):
        number = self._current if number is None else number
        return os.path.join(
            self._out_dir(number),
            "Паспорт_отчёта_Приложение_№_%d.docx" % int(number),
        )

    def _refresh_actions(self):
        if self._current is None:
            return
        item = catalog.by_number(self._current)
        ready = item.get("status") == "ready"
        self.generate_btn.setEnabled(ready)
        self.generate_btn.setText(
            "Сформировать из базы" if ready else "Сформировать нельзя"
        )
        self.passport_btn.setEnabled(os.path.isfile(self._passport_path()))
        self.folder_btn.setEnabled(True)
        self.vehicle_info_btn.setVisible(int(self._current) == 23)

    # ------------------------------------------------------------- actions
    def _generate(self):
        if self._current is None:
            return
        item = catalog.by_number(self._current)
        if item.get("status") != "ready":
            QMessageBox.information(
                self,
                "Приложение № %d" % self._current,
                item.get("reason") or "Приложение нельзя сформировать из базы.",
            )
            return
        month = int(self.month_combo.currentData() or 1)
        year = int(self.year_spin.value())
        number = self._current
        if number in (10, 11):
            try:
                count = self.conn.execute(
                    "SELECT COUNT(*) FROM waybill_forms WHERE form_date >= ? "
                    "AND form_date <= ? AND COALESCE(form_template, 'light') "
                    "LIKE ?",
                    (
                        "%04d-%02d-01" % (year, month),
                        "%04d-%02d-31" % (year, month),
                        "cargo%" if number == 11 else "light%",
                    ),
                ).fetchone()[0]
            except Exception:
                count = 0
            if count > 20:
                answer = QMessageBox.question(
                    self,
                    "Приложение № %d" % number,
                    "За %s будет сформировано файлов: %d.\n"
                    "Это может занять около %d сек. Продолжить?"
                    % (
                        self._period(),
                        int(count),
                        max(10, int(count) * 0.4),
                    ),
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                if answer != QMessageBox.Yes:
                    return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        self.result_label.setText("Формирование Приложения № %d…" % number)
        QApplication.processEvents()
        try:
            result = catalog.generate(
                number,
                year,
                month,
                conn=self.conn,
                out_dir=self._out_dir(number),
                with_passport=True,
            )
        except Exception as exc:  # noqa: BLE001
            QApplication.restoreOverrideCursor()
            self.result_label.setText("")
            QMessageBox.warning(self, "Приложение № %d" % number, str(exc))
            return
        QApplication.restoreOverrideCursor()
        self._last_result = result
        self._show_result(result)
        self._refresh_actions()
        self._ask_open(result)

    def _show_result(self, result):
        lines = [
            "Готово: Приложение № %d, %s." % (result["number"], result["period"]),
            "Файлов: %d." % len(result["files"]),
        ]
        if len(result["files"]) == 1:
            lines.append("Файл: %s" % result["files"][0])
        else:
            lines.append("Папка: %s" % os.path.dirname(result["files"][0]))
        if result.get("passport"):
            lines.append("Паспорт отчёта: %s" % result["passport"])
        for note in result.get("notes") or []:
            lines.append("Примечание: %s" % note)
        self.result_label.setText("\n".join(lines))

    def _ask_open(self, result):
        files = result.get("files") or []
        if not files:
            return
        if len(files) == 1:
            target = files[0]
            question = "Открыть готовый файл?"
        else:
            target = os.path.dirname(files[0])
            question = "Открыть папку с готовыми файлами?"
        answer = QMessageBox.question(
            self,
            "Приложение № %d" % result["number"],
            question,
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes,
        )
        if answer == QMessageBox.Yes:
            self._open_path(target)

    def _open_blank(self):
        if self._current is None:
            return
        item = catalog.by_number(self._current)
        source = catalog.template_path(self._current)
        if not os.path.isfile(source):
            QMessageBox.warning(
                self,
                "Оригинальный бланк",
                "Бланк не найден внутри программы: %s" % source,
            )
            return
        folder = os.path.join(catalog.default_output_root(), "Бланки")
        os.makedirs(folder, exist_ok=True)
        target = os.path.join(folder, item["file"])
        try:
            if not os.path.isfile(target) or os.path.getmtime(source) > os.path.getmtime(target):
                shutil.copy2(source, target)
        except OSError as exc:
            QMessageBox.warning(self, "Оригинальный бланк", str(exc))
            return
        self._open_path(target)

    def _open_passport(self):
        path = self._passport_path()
        if not os.path.isfile(path):
            QMessageBox.information(
                self,
                "Паспорт отчёта",
                "Паспорт ещё не сформирован. Сначала нажмите «Сформировать из базы».",
            )
            return
        self._open_path(path)

    def _open_vehicle_info(self):
        from ui.page_report23 import VehicleReportDialog

        VehicleReportDialog(self.conn, self).exec_()
        self._refresh_actions()

    def _open_folder(self):
        if self._current is None:
            return
        folder = self._out_dir(self._current)
        try:
            os.makedirs(folder, exist_ok=True)
        except OSError as exc:
            QMessageBox.warning(self, "Папка", str(exc))
            return
        self._open_path(folder)

    def _open_path(self, path):
        if not path:
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.abspath(path)))
