# -*- coding: utf-8 -*-
"""Ежедневник ГСМ: карточка машины по образцу листа Excel.

Вкладка показывает один лист выбранной машины за месяц, все дни месяца,
с формулами, как в исходной книге. Редактируются путевой лист, приход
топлива, часы, пробег, фактический расход, остаток и вид деятельности.
"""
from __future__ import annotations

import datetime
import os
from html import escape as html_escape

from PyQt5.QtCore import QStandardPaths, Qt, QTimer, QUrl
from PyQt5.QtGui import QBrush, QColor, QDesktopServices, QFont, QPalette
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMenu,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QSpinBox,
    QStackedWidget,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QTableWidget,
    QTableWidgetItem,
    QToolButton,
    QVBoxLayout,
    QWidget,
)

from core import db as core_db
from core import daily_export
from core import daily_import
from core import daily_store as store
from core import gsm_journals
from core import monthly_reports
from core import production_calendar
from ui import appendix16_export
from ui import styles

_HEADER_ROWS = 3
_EDIT_TEXT_COLUMNS = {2, 14}
_EDIT_NUMBER_COLUMNS = {7, 9, 10, 12, 13}
_EDIT_FIRST_DAY_COLUMNS = {5, 6}
_COLUMN_PROPORTIONS = [
    6.0,
    6.0,
    7.5,
    6.2,
    8.0,
    7.5,
    5.6,
    6.8,
    8.0,
    7.4,
    7.2,
    5.6,
    6.8,
    7.0,
    11.4,
]
_PROPORTION_TOTAL = sum(_COLUMN_PROPORTIONS)
_WEEKDAYS_RU = ("пн", "вт", "ср", "чт", "пт", "сб", "вс")


class _DailyItemDelegate(QStyledItemDelegate):
    """Рисует фон ячейки ежедневника, даже когда общий QSS его перекрывает."""

    def paint(self, painter, option, index):
        bg = index.data(Qt.BackgroundRole)
        if bg is None:
            super(_DailyItemDelegate, self).paint(painter, option, index)
            return
        opt = QStyleOptionViewItem(option)
        self.initStyleOption(opt, index)
        selected = bool(opt.state & QStyle.State_Selected)
        if selected:
            fill = opt.palette.color(QPalette.Highlight)
            fg = opt.palette.color(QPalette.HighlightedText)
        else:
            fill = bg.color() if isinstance(bg, QBrush) else QColor(bg)
            fg_brush = index.data(Qt.ForegroundRole)
            if isinstance(fg_brush, QBrush):
                fg = fg_brush.color()
            elif isinstance(fg_brush, QColor):
                fg = fg_brush
            else:
                fg = opt.palette.color(QPalette.Text)
        painter.save()
        painter.fillRect(opt.rect, fill)
        painter.setFont(opt.font)
        painter.setPen(fg)
        text = str(opt.text or "")
        flags = int(opt.displayAlignment)
        flags |= Qt.TextWordWrap
        painter.drawText(opt.rect.adjusted(2, 0, -2, 0), flags, text)
        painter.restore()


def _fmt(value, decimals=2):
    if value is None or value == "":
        return ""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    if abs(number - round(number)) < 1e-9:
        return str(int(round(number)))
    text = ("%." + str(decimals) + "f") % number
    text = text.rstrip("0").rstrip(".")
    return text.replace(".", ",")


def _field_value(text):
    text = (text or "").strip()
    if not text:
        return None
    return float(text.replace(" ", "").replace(",", "."))


class DailyPage(QWidget):
    def __init__(self, parent=None):
        super(DailyPage, self).__init__(parent)
        self.setObjectName("page")
        self.conn = core_db.shared_connection()
        self._entries = []
        self._loading = False
        self._month_open = True
        self._selected_vehicle_id = None
        self._current_vehicle = None
        self._mode = "card"
        self._vehicles = []
        self._general_vehicles = []
        self._colors = self._theme_colors()
        self._build_ui()
        self._init_state()

    def _theme_colors(self):
        """Цвета ежедневника под текущую тему (светлую или тёмную)."""
        dark = bool(styles.current_theme().dark)
        if dark:
            return {
                "paper": "#252526",
                "cell": "#252526",
                "text": "#e5e7eb",
                "muted": "#9aa3a0",
                "border": "#4a4a4c",
                "grid": "#56585a",
                "header": "#303436",
                "summary": "#2f3335",
                "summary_alt": "#2a2d2e",
                "weekend": "#4d3b23",
                "weekend_header": "#6b4f29",
                "weekend_text": "#ffedc4",
                "data": "#2c4a3a",
                "selection": "#2f5c3a",
                "selection_text": "#ffffff",
                "row_widget": "#e5e7eb",
            }
        return {
            "paper": "#ffffff",
            "cell": "#ffffff",
            "text": "#1d2420",
            "muted": "#555b55",
            "border": "#c7bfae",
            "grid": "#7b766d",
            "header": "#f4f0e6",
            "summary": "#f4f0e6",
            "summary_alt": "#fbfaf6",
            "weekend": "#ffdfae",
            "weekend_header": "#f2c17b",
            "weekend_text": "#4a3212",
            "data": "#e3f0e7",
            "selection": "#dcece2",
            "selection_text": "#1d2420",
            "row_widget": "#222222",
        }

    def _apply_theme_styles(self):
        c = self._colors
        self.paper.setStyleSheet(
            """
            QFrame#dailyPaper {
                background-color: %(paper)s;
                border: 1px solid %(border)s;
            }
            QFrame#dailyPaper QLabel#dailyDoc {
                color: %(text)s;
                background: transparent;
            }
            QFrame#dailyPaper QLabel#dailyMuted {
                color: %(muted)s;
                background: transparent;
            }
            QTableWidget#dailyTable {
                background-color: %(cell)s;
                color: %(text)s;
                gridline-color: %(grid)s;
                font-family: "Times New Roman";
                font-size: 9pt;
                selection-background-color: %(selection)s;
                selection-color: %(selection_text)s;
            }
            QTableWidget#dailyTable::item {
                padding: 0px;
            }
            """
            % c
        )
        self.general_panel.setStyleSheet(
            """
            QFrame#dailyGeneral {
                background-color: %(paper)s;
                border: 1px solid %(border)s;
            }
            QFrame#dailyGeneral QLabel#dailyGeneralText {
                color: %(text)s;
                background: transparent;
            }
            QFrame#dailyGeneral QLabel#dailyGeneralMuted {
                color: %(muted)s;
                background: transparent;
            }
            QTableWidget#dailyGeneralTable {
                background-color: %(cell)s;
                color: %(text)s;
                gridline-color: %(grid)s;
                font-family: "Segoe UI";
                font-size: 7pt;
                selection-background-color: %(selection)s;
                selection-color: %(selection_text)s;
            }
            QTableWidget#dailyGeneralTable::item {
                padding: 1px 2px;
            }
            QTableWidget#dailyGeneralTable QHeaderView::section {
                background-color: %(header)s;
                color: %(text)s;
                border: 0px;
                border-right: 1px solid %(border)s;
                border-bottom: 1px solid %(border)s;
                font-size: 8pt;
                padding: 2px;
            }
            """
            % c
        )

    def refresh_theme(self):
        """Перекрасить ежедневник при смене светлой/тёмной темы."""
        self._colors = self._theme_colors()
        self._apply_theme_styles()
        self._reload()

    # ------------------------------------------------------------------
    # Интерфейс
    # ------------------------------------------------------------------
    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 12, 18, 12)
        root.setSpacing(8)

        head = QHBoxLayout()
        left = QVBoxLayout()
        left.setSpacing(2)
        self.title_label = QLabel("Ежедневник")
        self.title_label.setObjectName("pageTitle")
        self.info_label = QLabel("")
        self.info_label.setObjectName("muted")
        left.addWidget(self.title_label)
        left.addWidget(self.info_label)
        head.addLayout(left)
        head.addStretch(1)
        self.load_button = QPushButton("Загрузить готовый ежедневник")
        self.load_button.setToolTip("Загрузить книгу Excel за месяц")
        # Единая точка загрузки — окно «Приём документов».
        self.load_button.setVisible(False)
        self.close_button = QPushButton("Закрыть месяц")
        self.close_button.setObjectName("primary")
        self.close_button.setToolTip(
            "Закрыть месяц, сформировать «Отчёт ГСМ» и «Приложение № 16», "
            "заблокировать правки и открыть следующий месяц"
        )
        head.addWidget(self.load_button)
        head.addWidget(self.close_button)
        root.addLayout(head)
        reports_hint = QLabel(
            "Отчёты и приложения регламента формируются во вкладке «Приложения» "
            "(вверху). «Закрыть месяц» по-прежнему закрывает месяц и автоматически "
            "создаёт отчёт ГСМ, Приложение № 16 и журналы."
        )
        reports_hint.setObjectName("muted")
        reports_hint.setWordWrap(True)
        root.addWidget(reports_hint)

        toolbar = QHBoxLayout()
        self.mode_group = QButtonGroup(self)
        self.mode_group.setExclusive(True)
        self.general_button = QToolButton()
        self.general_button.setText("Сводная таблица")
        self.general_button.setCheckable(True)
        self.general_button.setToolTip(
            "Все автомобили за месяц одной таблицей"
        )
        self.card_button = QToolButton()
        self.card_button.setText("Карточка машины")
        self.card_button.setCheckable(True)
        self.card_button.setToolTip("Лист одной машины по образцу Excel")
        self.mode_group.addButton(self.general_button)
        self.mode_group.addButton(self.card_button)
        self.general_button.clicked.connect(
            lambda _checked=False: self._set_mode("general")
        )
        self.card_button.clicked.connect(
            lambda _checked=False: self._set_mode("card")
        )
        toolbar.addWidget(self.general_button)
        toolbar.addWidget(self.card_button)
        toolbar.addSpacing(10)
        toolbar.addWidget(QLabel("Месяц:"))
        self.month_combo = QComboBox()
        self.month_combo.addItems([name.capitalize() for name in store.MONTH_NAMES])
        toolbar.addWidget(self.month_combo)
        self.year_spin = QSpinBox()
        self.year_spin.setRange(2025, 2035)
        toolbar.addWidget(self.year_spin)
        toolbar.addSpacing(12)
        self.vehicle_label = QLabel("Машина:")
        toolbar.addWidget(self.vehicle_label)
        self.vehicle_combo = QComboBox()
        self.vehicle_combo.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
        toolbar.addWidget(self.vehicle_combo, 1)
        toolbar.addSpacing(10)
        self.hint_label = QLabel("Двойной щелчок по ячейке — ввод")
        toolbar.addWidget(self.hint_label)
        root.addLayout(toolbar)

        self.paper = QFrame()
        self.paper.setObjectName("dailyPaper")
        self.paper.setAttribute(Qt.WA_StyledBackground, True)
        self.paper.setStyleSheet(
            """
            QFrame#dailyPaper {
                background-color: #ffffff;
                border: 1px solid #c7bfae;
            }
            QFrame#dailyPaper QLabel#dailyDoc {
                color: #000000;
                background: transparent;
            }
            QFrame#dailyPaper QLabel#dailyMuted {
                color: #555b55;
                background: transparent;
            }
            QTableWidget#dailyTable {
                background-color: #ffffff;
                color: #000000;
                gridline-color: #7b766d;
                font-family: "Times New Roman";
                font-size: 9pt;
                selection-background-color: #dcece2;
                selection-color: #000000;
            }
            QTableWidget#dailyTable::item {
                padding: 0px;
            }
            """
        )
        paper = QVBoxLayout(self.paper)
        paper.setContentsMargins(16, 8, 16, 6)
        paper.setSpacing(3)

        self.approval_label = QLabel("")
        self.approval_label.setObjectName("dailyDoc")
        self.approval_label.setAlignment(Qt.AlignRight | Qt.AlignTop)
        self.approval_label.setFont(QFont("Times New Roman", 10))
        self.approval_label.setWordWrap(True)
        paper.addWidget(self.approval_label)

        self.doc_title_label = QLabel("")
        self.doc_title_label.setObjectName("dailyDoc")
        self.doc_title_label.setAlignment(Qt.AlignCenter)
        self.doc_title_label.setFont(QFont("Times New Roman", 12))
        self.doc_title_label.setWordWrap(True)
        paper.addWidget(self.doc_title_label)

        self.doc_month_label = QLabel("")
        self.doc_month_label.setObjectName("dailyDoc")
        self.doc_month_label.setAlignment(Qt.AlignCenter)
        self.doc_month_label.setFont(QFont("Times New Roman", 12))
        paper.addWidget(self.doc_month_label)

        self.empty_label = QLabel("")
        self.empty_label.setObjectName("dailyMuted")
        self.empty_label.setAlignment(Qt.AlignCenter)
        self.empty_label.setWordWrap(True)
        self.empty_label.setMinimumHeight(240)
        paper.addWidget(self.empty_label)

        self.table = QTableWidget()
        self.table.setObjectName("dailyTable")
        self.table.setColumnCount(15)
        self.table.setRowCount(_HEADER_ROWS)
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setVisible(False)
        self.table.setShowGrid(True)
        self.table.setWordWrap(True)
        self.table.setAlternatingRowColors(False)
        self.table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.table.setMinimumHeight(430)
        self.table.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        self.table.cellChanged.connect(self._on_cell_changed)
        paper.addWidget(self.table, 1)

        self.signature_label = QLabel(
            "Начальник РЭС — ____________________        "
            "Механик ООП РЭС — ____________________"
        )
        self.signature_label.setObjectName("dailyDoc")
        self.signature_label.setAlignment(Qt.AlignCenter)
        self.signature_label.setFont(QFont("Times New Roman", 9))
        self.signature_label.setWordWrap(True)
        paper.addWidget(self.signature_label)

        self.formula_label = QLabel("")
        self.formula_label.setObjectName("dailyMuted")
        self.formula_label.setAlignment(Qt.AlignLeft)
        self.formula_label.setFont(QFont("Segoe UI", 8))
        self.formula_label.setWordWrap(True)
        paper.addWidget(self.formula_label)

        self.general_panel = self._build_general_panel()
        self.stack = QStackedWidget()
        self.stack.addWidget(self.paper)
        self.stack.addWidget(self.general_panel)
        self.stack.setCurrentWidget(self.paper)
        self._delegate = _DailyItemDelegate(self)
        self.table.setItemDelegate(self._delegate)
        self.general_table.setItemDelegate(self._delegate)
        self._apply_theme_styles()
        root.addWidget(self.stack, 1)

    def _build_general_panel(self):
        panel = QFrame()
        panel.setObjectName("dailyGeneral")
        panel.setAttribute(Qt.WA_StyledBackground, True)
        panel.setStyleSheet(
            """
            QFrame#dailyGeneral {
                background-color: #ffffff;
                border: 1px solid #c7bfae;
            }
            QFrame#dailyGeneral QLabel#dailyGeneralText {
                color: #000000;
                background: transparent;
            }
            QFrame#dailyGeneral QLabel#dailyGeneralMuted {
                color: #555b55;
                background: transparent;
            }
            QTableWidget#dailyGeneralTable {
                background-color: #ffffff;
                color: #000000;
                gridline-color: #b9b3a6;
                font-family: "Segoe UI";
                font-size: 7pt;
                selection-background-color: #dcece2;
                selection-color: #000000;
            }
            QTableWidget#dailyGeneralTable::item {
                padding: 1px 2px;
            }
            QTableWidget#dailyGeneralTable QHeaderView::section {
                background-color: #fbfaf6;
                color: #000000;
                border: 0px;
                border-right: 1px solid #d5cfc2;
                border-bottom: 1px solid #d5cfc2;
                font-size: 8pt;
                padding: 2px;
            }
            """
        )
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(12, 8, 12, 6)
        layout.setSpacing(4)
        header = QHBoxLayout()
        self.general_caption_label = QLabel("")
        self.general_caption_label.setObjectName("dailyGeneralText")
        self.general_caption_label.setFont(QFont("Segoe UI", 11))
        self.general_count_label = QLabel("")
        self.general_count_label.setObjectName("dailyGeneralMuted")
        header.addWidget(self.general_caption_label)
        header.addStretch(1)
        header.addWidget(self.general_count_label)
        layout.addLayout(header)

        self.general_table = QTableWidget()
        self.general_table.setObjectName("dailyGeneralTable")
        self.general_table.verticalHeader().setVisible(False)
        self.general_table.horizontalHeader().setVisible(True)
        self.general_table.horizontalHeader().setFixedHeight(42)
        self.general_table.setShowGrid(True)
        self.general_table.setWordWrap(False)
        self.general_table.setAlternatingRowColors(False)
        self.general_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.general_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.general_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.general_table.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.general_table.setMinimumHeight(360)
        self.general_table.cellDoubleClicked.connect(self._open_card_from_general)
        layout.addWidget(self.general_table, 1)

        self.general_legend = QLabel(
            "Зелёная ячейка — есть данные; цветом выделен выходной или праздник; "
            "«+50» — залито топлива. Двойной щелчок по строке — открыть карточку. "
            "Малая механизация и ДЭС — в режиме «Карточка машины»."
        )
        self.general_legend.setObjectName("dailyGeneralMuted")
        self.general_legend.setWordWrap(True)
        layout.addWidget(self.general_legend)
        return panel

    def _init_state(self):
        info = store.latest_month(self.conn)
        if info is not None:
            year, month = int(info["year"]), int(info["month"])
        else:
            today = datetime.date.today()
            year, month = today.year, today.month
        self._set_month_controls(year, month)
        self.month_combo.currentIndexChanged.connect(self._on_period_changed)
        self.year_spin.valueChanged.connect(self._on_period_changed)
        self.vehicle_combo.currentIndexChanged.connect(self._on_vehicle_changed)
        self.load_button.clicked.connect(self._import_workbook)
        self.close_button.clicked.connect(self._toggle_month)
        self.card_button.setChecked(True)
        self._reload()

    def _set_month_controls(self, year, month):
        self.month_combo.blockSignals(True)
        self.year_spin.blockSignals(True)
        self.month_combo.setCurrentIndex(int(month) - 1)
        self.year_spin.setValue(int(year))
        self.month_combo.blockSignals(False)
        self.year_spin.blockSignals(False)

    def _selected_year_month(self):
        return int(self.year_spin.value()), int(self.month_combo.currentIndex()) + 1

    def _on_period_changed(self, *_args):
        if not self._loading:
            self._reload()

    def _on_vehicle_changed(self, *_args):
        if not self._loading:
            self._reload()

    def _set_mode(self, mode):
        self._mode = "general" if mode == "general" else "card"
        self._reload()

    def _apply_mode(self):
        general = self._mode == "general"
        self.general_button.setChecked(general)
        self.card_button.setChecked(not general)
        self.stack.setCurrentWidget(self.general_panel if general else self.paper)
        self.vehicle_label.setVisible(not general)
        self.vehicle_combo.setVisible(not general)
        self.hint_label.setVisible(not general)
        if general:
            self._reload_general()

    def refresh(self):
        self._reload()

    def show_entry(self, year, month, vehicle_id, date=None):
        """Открыть карточку машины за нужный месяц (переход из сверки)."""
        self._mode = "card"
        self._apply_mode()
        self._set_month_controls(int(year), int(month))
        self._selected_vehicle_id = int(vehicle_id)
        self.vehicle_combo.blockSignals(True)
        self.vehicle_combo.setCurrentIndex(-1)
        self.vehicle_combo.blockSignals(False)
        self._reload()

    # ------------------------------------------------------------------
    # Загрузка и отрисовка
    # ------------------------------------------------------------------
    def _reload(self):
        if self._loading:
            return
        self._loading = True
        try:
            year, month = self._selected_year_month()
            vehicles = store.list_daily_vehicles(self.conn)
            self._vehicles = vehicles
            if not vehicles:
                self._show_empty(year, month)
                return
            self.general_button.setEnabled(True)
            self.card_button.setEnabled(True)
            self._populate_vehicle_combo(vehicles)
            self._reload_table(year, month, vehicles)
            self._apply_mode()
        finally:
            self._loading = False

    def _show_empty(self, year, month):
        self.vehicle_combo.blockSignals(True)
        self.vehicle_combo.clear()
        self.vehicle_combo.blockSignals(False)
        self._entries = []
        self._vehicles = []
        self._general_vehicles = []
        self._selected_vehicle_id = None
        self._mode = "card"
        self.general_button.setEnabled(False)
        self.card_button.setEnabled(True)
        self.card_button.setChecked(True)
        self.stack.setCurrentWidget(self.paper)
        self._apply_mode()
        self.table.setVisible(False)
        self.empty_label.setVisible(True)
        self.empty_label.setText(
            "Машины ещё не загружены.\n"
            "Загрузите ежедневник через «Приём документов» (Ctrl+O)."
        )
        self.doc_title_label.setText("")
        self.doc_month_label.setText("")
        self.approval_label.setText("")
        self.signature_label.setVisible(False)
        self.formula_label.setText("")
        self.close_button.setEnabled(False)
        self.info_label.setText(
            "Карточка машины · %s · данных нет"
            % store.month_label(year, month)
        )

    def _populate_vehicle_combo(self, vehicles):
        previous = self.vehicle_combo.currentData()
        if previous is None:
            previous = self._selected_vehicle_id
        self.vehicle_combo.blockSignals(True)
        self.vehicle_combo.clear()
        for vehicle in vehicles:
            label = "%s · %s" % (vehicle["plate"], vehicle["brand_model"])
            self.vehicle_combo.addItem(label, int(vehicle["vehicle_id"]))
        index = self.vehicle_combo.findData(previous) if previous is not None else -1
        if index < 0:
            index = 0
        self.vehicle_combo.setCurrentIndex(index)
        self._selected_vehicle_id = self.vehicle_combo.currentData()
        self.vehicle_combo.blockSignals(False)

    def _general_cell_text(self, entry):
        if not entry or not entry.get("has_data"):
            return ""
        parts = []
        mileage = entry.get("mileage")
        if mileage not in (None, 0):
            parts.append(_fmt(mileage, 0))
        received = entry.get("received")
        if received not in (None, 0):
            parts.append("+" + _fmt(received, 2))
        top = "".join(parts)
        if not top:
            top = "•"
        bottom = ""
        if entry.get("fuel_end") is not None:
            bottom = _fmt(entry.get("fuel_end"), 2)
        if top and bottom:
            return top + "\n" + bottom
        return top or bottom

    def _reload_general(self):
        c = self._colors
        year, month = self._selected_year_month()
        vehicles = [
            item for item in self._vehicles if not item.get("is_equipment")
        ]
        self._general_vehicles = vehicles
        days = store.month_days(year, month)
        self._general_days = days
        self.general_table.clear()
        self.general_table.setColumnCount(1 + days + 3)
        self.general_table.setRowCount(len(vehicles))
        labels = ["Машина"]
        workdays = []
        for day in range(1, days + 1):
            current = datetime.date(year, month, day)
            workday = production_calendar.is_workday(current)
            workdays.append(workday)
            labels.append("%d\n%s" % (day, _WEEKDAYS_RU[current.weekday()]))
        labels.extend(["Пробег", "Залито", "Остаток"])
        self.general_table.setHorizontalHeaderLabels(labels)
        header = self.general_table.horizontalHeader()
        header.setDefaultAlignment(Qt.AlignCenter)
        for index in range(1, 1 + days):
            item = self.general_table.horizontalHeaderItem(index)
            if item is None:
                continue
            item.setTextAlignment(Qt.AlignCenter)
            item.setFont(QFont("Segoe UI", 8))
            item.setForeground(QBrush(QColor(c["text"])))
            item.setBackground(
                QBrush(
                    QColor(
                        c["weekend_header"]
                        if not workdays[index - 1]
                        else c["header"]
                    )
                )
            )
        for index in (0, 1 + days, 2 + days, 3 + days):
            item = self.general_table.horizontalHeaderItem(index)
            if item is not None:
                item.setFont(QFont("Segoe UI", 8))
                item.setForeground(QBrush(QColor(c["text"])))
                item.setBackground(QBrush(QColor(c["summary"])))

        self.general_table.verticalHeader().setDefaultSectionSize(36)
        for row, vehicle in enumerate(vehicles):
            entries = {
                str(entry["date"]): dict(entry)
                for entry in store.get_entries(
                    self.conn, year, month, vehicle["vehicle_id"]
                )
            }
            plate = vehicle.get("plate") or ""
            model = vehicle.get("brand_model") or ""
            row_widget = QLabel(
                "<b style='font-size:8pt'>%s</b><br>"
                "<span style='font-size:7pt'>%s</span>"
                % (html_escape(plate), html_escape(model))
            )
            row_widget.setTextFormat(Qt.RichText)
            row_widget.setWordWrap(False)
            row_widget.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            row_widget.setAttribute(Qt.WA_TransparentForMouseEvents, True)
            row_widget.setStyleSheet(
                "background: transparent; color: %s; padding-left: 4px;"
                % c["row_widget"]
            )
            row_widget.setToolTip("%s — %s" % (plate, model))
            self.general_table.setCellWidget(row, 0, row_widget)
            self.general_table.setRowHeight(row, 36)
            total_mileage = 0.0
            total_received = 0.0
            last_fuel = None
            for day in range(1, days + 1):
                current = datetime.date(year, month, day)
                entry = entries.get(current.isoformat())
                workday = workdays[day - 1]
                has_data = bool(entry and entry.get("has_data"))
                cell = QTableWidgetItem(
                    self._general_cell_text(entry)
                )
                cell.setFont(QFont("Segoe UI", 7))
                cell.setForeground(QBrush(QColor(c["text"])))
                cell.setTextAlignment(Qt.AlignCenter)
                cell.setToolTip(
                    "%s: %s"
                    % (
                        current.strftime("%d.%m.%Y"),
                        "есть данные" if has_data else (
                            "выходной/праздник" if not workday else "нет данных"
                        ),
                    )
                )
                if not workday:
                    cell.setBackground(QBrush(QColor(c["weekend"])))
                    cell.setForeground(QBrush(QColor(c["weekend_text"])))
                elif has_data:
                    cell.setBackground(QBrush(QColor(c["data"])))
                else:
                    cell.setBackground(QBrush(QColor(c["cell"])))
                self.general_table.setItem(row, day, cell)
                if entry:
                    total_mileage += float(entry.get("mileage") or 0)
                    total_received += float(entry.get("received") or 0)
                    if entry.get("fuel_end") is not None:
                        last_fuel = entry.get("fuel_end")
            for offset, value in enumerate(
                (total_mileage, total_received, last_fuel)
            ):
                cell = QTableWidgetItem(_fmt(value, 2))
                cell.setFont(QFont("Segoe UI", 7))
                cell.setForeground(QBrush(QColor(c["text"])))
                cell.setTextAlignment(Qt.AlignCenter)
                cell.setBackground(QBrush(QColor(c["summary_alt"])))
                self.general_table.setItem(row, 1 + days + offset, cell)

        caption = store.month_label(year, month).capitalize()
        self.general_caption_label.setText("%s · все дни месяца" % caption)
        self.general_count_label.setText(
            "%d машин · %d дней" % (len(vehicles), days)
        )
        self.info_label.setText(
            "Сводная таблица · %s · %d машин · %d дней"
            % (store.month_label(year, month), len(vehicles), days)
        )
        QTimer.singleShot(0, self._resize_general_columns)

    def _open_card_from_general(self, row, column):
        if row < 0 or row >= len(self._general_vehicles):
            return
        vehicle_id = int(self._general_vehicles[row]["vehicle_id"])
        index = self.vehicle_combo.findData(vehicle_id)
        if index >= 0:
            self.vehicle_combo.blockSignals(True)
            self.vehicle_combo.setCurrentIndex(index)
            self.vehicle_combo.blockSignals(False)
        self._selected_vehicle_id = vehicle_id
        self._set_mode("card")

    def _reload_table(self, year, month, vehicles):
        row = store.ensure_month_rows(self.conn, year, month)
        month_info = store.get_month(self.conn, year, month)
        month_open = (month_info["status"] if month_info is not None else "open") != "closed"
        vehicle = next(
            (
                item
                for item in vehicles
                if int(item["vehicle_id"]) == int(self._selected_vehicle_id)
            ),
            vehicles[0] if vehicles else None,
        )
        if vehicle is None:
            self._show_empty(year, month)
            return
        self._selected_vehicle_id = int(vehicle["vehicle_id"])
        self._current_vehicle = vehicle
        rows = store.get_entries(self.conn, year, month, self._selected_vehicle_id)
        self._entries = [dict(item) for item in rows]
        self._month_open = month_open

        self.table.setVisible(True)
        self.empty_label.setVisible(False)
        self.signature_label.setVisible(True)

        model = vehicle.get("brand_model") or ""
        if vehicle.get("is_equipment"):
            title = "Анализ учета расхода топлива %s" % model
        else:
            title = "Анализ учета расхода топлива на автотранспорт %s гос.номер %s" % (
                model,
                vehicle.get("plate") or "",
            )
        self.doc_title_label.setText(title)
        self.doc_month_label.setText("за %s года" % store.month_label(year, month))
        self.approval_label.setText(
            "УТВЕРЖДАЮ\n"
            "Директор филиала «Северо-Кавказский»\n"
            "АО «Оборонэнерго»\n"
            "________________ А.С. Багдасаров\n"
            "_______ %d г." % int(year)
        )
        self._formula_text = self._formula_description(vehicle)
        self.formula_label.setText(self._formula_text)

        state = "открыт" if month_open else "закрыт"
        self.info_label.setText(
            "Карточка машины · %s · лист %s · %s"
            % (store.month_label(year, month), vehicle.get("sheet_name") or "", state)
        )
        self.close_button.setEnabled(True)
        self.close_button.setText("Закрыть месяц" if month_open else "Переоткрыть месяц")

        self._draw_table(vehicle, month_open)
        QTimer.singleShot(0, self._resize_columns)

    def _formula_description(self, vehicle):
        mode = vehicle.get("calc_mode") or store.CALC_KM
        if mode == store.CALC_KM_HOURS:
            consumption = "L = K×D/100 + E×J"
        elif mode == store.CALC_HOURS:
            consumption = "L = E×J"
        else:
            consumption = "L = K×D/100"
        balance = "N = G + H − M" if vehicle.get("balance_uses_actual") else "N = G + H − L"
        return (
            "I = F + K; %s; %s; остатки и показания спидометра переносятся "
            "на следующий день." % (consumption, balance)
        )

    def _header_definitions(self):
        return (
            (0, 0, 3, 1, "Дата"),
            (0, 1, 3, 1, "Вид топлива"),
            (0, 2, 3, 1, "номер путевого листа"),
            (0, 3, 1, 2, "Норма расхода"),
            (0, 5, 1, 2, "Остаток на начало"),
            (0, 7, 1, 1, "Приход"),
            (0, 8, 1, 2, "Текущие показания"),
            (0, 10, 2, 1, "Общий пробег за месяц"),
            (0, 11, 1, 2, "Расход"),
            (0, 13, 3, 1, "Остаток на конец"),
            (0, 14, 3, 1, "Вид деятельности"),
            (1, 3, 1, 1, "Пробег"),
            (1, 4, 1, 1, "на работу спец.оборудования"),
            (1, 5, 1, 1, "Показания спидометра"),
            (1, 6, 1, 1, "Кол-во"),
            (1, 7, 1, 1, "Кол-во"),
            (1, 8, 1, 1, "Показания спидометра"),
            (1, 9, 1, 1, "на работу спец.оборудования"),
            (1, 11, 1, 1, "Норма"),
            (1, 12, 1, 1, "Фактически"),
            (2, 3, 1, 1, "л/100км"),
            (2, 4, 1, 1, "л/час"),
            (2, 5, 1, 1, "км"),
            (2, 6, 1, 1, "л"),
            (2, 7, 1, 1, "л"),
            (2, 8, 1, 1, "км"),
            (2, 9, 1, 1, "час"),
            (2, 10, 1, 1, "км"),
            (2, 11, 1, 1, "л"),
            (2, 12, 1, 1, "л"),
        )

    def _draw_table(self, vehicle, month_open):
        self.table.clearSpans()
        self.table.clearContents()
        self.table.setRowCount(_HEADER_ROWS + len(self._entries))
        self.table.setColumnCount(15)
        self.table.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked
            | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.AnyKeyPressed
            if month_open
            else QAbstractItemView.NoEditTriggers
        )
        header_font = QFont("Times New Roman", 8)
        header_bg = QBrush(QColor(self._colors["header"]))
        header_fg = QBrush(QColor(self._colors["text"]))
        for row, col, rowspan, colspan, text in self._header_definitions():
            item = QTableWidgetItem(text)
            item.setFlags(Qt.ItemIsEnabled)
            item.setTextAlignment(Qt.AlignCenter)
            item.setFont(header_font)
            item.setBackground(header_bg)
            item.setForeground(header_fg)
            self.table.setItem(row, col, item)
            if rowspan > 1 or colspan > 1:
                self.table.setSpan(row, col, rowspan, colspan)
        self.table.setRowHeight(0, 24)
        self.table.setRowHeight(1, 38)
        self.table.setRowHeight(2, 20)
        for index, entry in enumerate(self._entries):
            self._fill_data_row(index, entry, vehicle, month_open)
        self._update_summary(vehicle)
        if len(self._entries) == 0:
            self.close_button.setEnabled(True)

    def _fill_data_row(self, index, entry, vehicle, month_open):
        row = _HEADER_ROWS + index
        self.table.setRowHeight(row, 19)
        values = self._row_values(entry)
        workday = True
        try:
            workday = production_calendar.is_workday(
                datetime.date.fromisoformat(str(entry.get("date")))
            )
        except (TypeError, ValueError):
            pass
        row_bg = QBrush(
            QColor(self._colors["cell"] if workday else self._colors["weekend"])
        )
        row_fg = QBrush(
            QColor(
                self._colors["text"]
                if workday
                else self._colors["weekend_text"]
            )
        )
        for col, text in enumerate(values):
            editable = False
            if month_open:
                if col in _EDIT_TEXT_COLUMNS or col in _EDIT_NUMBER_COLUMNS:
                    editable = True
                if index == 0 and col in _EDIT_FIRST_DAY_COLUMNS:
                    editable = True
            item = QTableWidgetItem(text)
            flags = item.flags()
            if editable:
                flags |= Qt.ItemIsEditable
            else:
                flags &= ~Qt.ItemIsEditable
            item.setFlags(flags)
            item.setTextAlignment(
                Qt.AlignLeft | Qt.AlignVCenter if col == 14 else Qt.AlignCenter
            )
            item.setFont(QFont("Times New Roman", 9))
            item.setBackground(row_bg)
            item.setForeground(row_fg)
            item.setToolTip(self._cell_tooltip(col, index))
            self.table.setItem(row, col, item)

    def _row_values(self, entry):
        return [
            datetime.date.fromisoformat(str(entry["date"])).strftime("%d.%m.%Y"),
            entry.get("fuel_type") or "",
            entry.get("waybill_no") or "",
            _fmt(entry.get("norm_per_100"), 2),
            _fmt(entry.get("norm_per_hour"), 2),
            _fmt(entry.get("odometer_start"), 0),
            _fmt(entry.get("fuel_start"), 2),
            _fmt(entry.get("received"), 2),
            _fmt(entry.get("odometer_end"), 0),
            _fmt(entry.get("hours"), 2),
            _fmt(entry.get("mileage"), 0),
            _fmt(entry.get("norm_consumption"), 2),
            _fmt(entry.get("actual_consumption"), 2),
            _fmt(entry.get("fuel_end"), 2),
            entry.get("activity") or "",
        ]

    def _activity_labels(self):
        labels = []
        for entry in self._entries:
            label = str(entry.get("activity") or "").strip()
            if label and label not in labels:
                labels.append(label)
        for label in daily_export.ACTIVITY_LABELS:
            if label not in labels:
                labels.append(label)
        return labels

    def _summary_item(self, text="", bold=False, background=None):
        item = QTableWidgetItem(text)
        item.setFlags(Qt.ItemIsEnabled)
        font = QFont("Times New Roman", 9)
        font.setBold(bold)
        item.setFont(font)
        item.setTextAlignment(Qt.AlignCenter)
        item.setForeground(QBrush(QColor(self._colors["text"])))
        if background:
            item.setBackground(QBrush(QColor(background)))
        return item

    def _update_summary(self, vehicle):
        if vehicle is None:
            return
        entries = self._entries
        total_row = _HEADER_ROWS + len(entries)
        labels = self._activity_labels()
        self.table.setRowCount(total_row + 1 + len(labels))
        first = entries[0] if entries else {}
        last = entries[-1] if entries else {}

        def summed(key):
            return sum(float(entry.get(key) or 0) for entry in entries)

        for col in range(15):
            self.table.setItem(
                total_row,
                col,
                self._summary_item(background=self._colors["summary"]),
            )
        total_values = {
            4: "ИТОГО",
            6: _fmt(first.get("fuel_start"), 2),
            7: _fmt(summed("received"), 2),
            8: _fmt(last.get("odometer_end"), 0),
            10: _fmt(summed("mileage"), 0),
            11: _fmt(summed("norm_consumption"), 2),
            12: _fmt(summed("actual_consumption"), 2),
            13: _fmt(last.get("fuel_end"), 2),
        }
        if any((entry.get("hours") or 0) for entry in entries) or vehicle.get("is_equipment"):
            total_values[9] = _fmt(summed("hours"), 2)
        for col, text in total_values.items():
            self.table.setItem(
                total_row,
                col,
                self._summary_item(
                    text, bold=True, background=self._colors["summary"]
                ),
            )
        self.table.setRowHeight(total_row, 19)

        activity_totals = {}
        for entry in entries:
            label = str(entry.get("activity") or "").strip()
            if label:
                activity_totals[label] = (
                    activity_totals.get(label, 0.0)
                    + float(entry.get("actual_consumption") or 0)
                )
        for offset, label in enumerate(labels):
            row = total_row + 1 + offset
            for col in range(15):
                self.table.setItem(
                    row,
                    col,
                    self._summary_item(background=self._colors["summary_alt"]),
                )
            self.table.setItem(
                row,
                4,
                self._summary_item(
                    label, background=self._colors["summary_alt"]
                ),
            )
            self.table.setSpan(row, 4, 1, 3)
            self.table.item(row, 4).setToolTip(label)
            if label in activity_totals:
                self.table.setItem(
                    row,
                    12,
                    self._summary_item(
                        _fmt(activity_totals[label], 2),
                        background=self._colors["summary_alt"],
                    ),
                )
            self.table.setRowHeight(row, 19)

    def _cell_tooltip(self, col, index):
        if col == 2:
            return "Номер путевого листа"
        if col == 7:
            return "Залито топлива, л"
        if col == 9:
            return "Часы работы спецоборудования"
        if col == 10:
            return "Пробег за день, км"
        if col == 12:
            return "Фактический расход; пусто — по норме"
        if col == 13:
            return "Остаток на конец; можно поправить вручную"
        if col == 14:
            return (
                "Вид деятельности; заполняется для дня с пробегом или заправкой; "
                "пустое поле — «Передача э/э»"
            )
        if index == 0 and col in _EDIT_FIRST_DAY_COLUMNS:
            return "Начальное показание (можно поправить)"
        return "Рассчитывается автоматически"

    def _resize_columns(self):
        if not hasattr(self, "table") or self.table.columnCount() != 15:
            return
        width = self.table.viewport().width()
        if width <= 100:
            return
        for col, part in enumerate(_COLUMN_PROPORTIONS):
            self.table.setColumnWidth(col, max(30, int(width * part / _PROPORTION_TOTAL)))

    def _resize_general_columns(self):
        if not hasattr(self, "general_table"):
            return
        days = getattr(self, "_general_days", 0)
        if days <= 0 or self.general_table.columnCount() != 1 + days + 3:
            return
        width = self.general_table.viewport().width()
        if width <= 100:
            return
        first_width = 165
        total_width = 55
        available = width - first_width - total_width * 3
        day_width = max(30, int(available / float(days)))
        self.general_table.setColumnWidth(0, first_width)
        for day in range(days):
            self.general_table.setColumnWidth(1 + day, day_width)
        for offset in range(3):
            self.general_table.setColumnWidth(1 + days + offset, total_width)

    def resizeEvent(self, event):
        super(DailyPage, self).resizeEvent(event)
        if hasattr(self, "table"):
            QTimer.singleShot(0, self._resize_columns)
        if hasattr(self, "general_table"):
            QTimer.singleShot(0, self._resize_general_columns)

    # ------------------------------------------------------------------
    # Редактирование
    # ------------------------------------------------------------------
    def _on_cell_changed(self, row, col):
        if self._loading or row < _HEADER_ROWS:
            return
        index = row - _HEADER_ROWS
        if index < 0 or index >= len(self._entries):
            return
        if not self._month_open:
            return
        editable = col in _EDIT_TEXT_COLUMNS or col in _EDIT_NUMBER_COLUMNS
        if index == 0 and col in _EDIT_FIRST_DAY_COLUMNS:
            editable = True
        if not editable:
            return
        entry = self._entries[index]
        item = self.table.item(row, col)
        if item is None:
            return
        text = item.text().strip()
        try:
            if col in _EDIT_TEXT_COLUMNS:
                value = text
            else:
                value = _field_value(text)
        except ValueError:
            QMessageBox.warning(
                self, "Ежедневник", "Введите числовое значение."
            )
            self._refresh_data_only()
            return
        field_by_column = {
            2: "waybill_no",
            5: "odometer_start",
            6: "fuel_start",
            7: "received",
            9: "hours",
            10: "mileage",
            12: "actual_consumption",
            13: "fuel_end",
            14: "activity",
        }
        field = field_by_column.get(col)
        if field is None:
            return
        try:
            store.update_entry(self.conn, entry["id"], **{field: value})
        except Exception as exc:  # noqa: BLE001 - показать пользователю
            QMessageBox.critical(self, "Ежедневник", str(exc))
            self._refresh_data_only()
            return
        self._refresh_data_only()

    def _refresh_data_only(self):
        if self._selected_vehicle_id is None:
            return
        year, month = self._selected_year_month()
        self._loading = True
        try:
            rows = store.get_entries(self.conn, year, month, self._selected_vehicle_id)
            self._entries = [dict(item) for item in rows]
            for index, entry in enumerate(self._entries):
                row = _HEADER_ROWS + index
                for col, text in enumerate(self._row_values(entry)):
                    item = self.table.item(row, col)
                    if item is not None:
                        item.setText(text)
            self._update_summary(self._current_vehicle)
        finally:
            self._loading = False

    # ------------------------------------------------------------------
    # Импорт готовой книги
    # ------------------------------------------------------------------
    def _import_workbook(self):
        start_dir = r"E:\НОВЫЙ ГСМ ЕЖЕДНЕВНЫЙ"
        if not os.path.isdir(start_dir):
            start_dir = ""
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Загрузить готовый ежедневник",
            start_dir,
            "Книги Excel (*.xlsx *.xlsm);;Все файлы (*.*)",
        )
        if not path:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            try:
                info = daily_import.import_workbook(self.conn, path)
            except ValueError as exc:
                text = str(exc)
                if "уже заполнены" not in text:
                    raise
                answer = QMessageBox.question(
                    self,
                    "Замена месяцев",
                    text + "\n\nЗаменить данные в этих месяцах?",
                    QMessageBox.Yes | QMessageBox.No,
                    QMessageBox.No,
                )
                if answer != QMessageBox.Yes:
                    return
                info = daily_import.import_workbook(self.conn, path, replace=True)
        except Exception as exc:  # noqa: BLE001 - показать пользователю
            QMessageBox.critical(self, "Загрузка ежедневника", str(exc))
            return
        finally:
            QApplication.restoreOverrideCursor()
        months = info.get("months") or []
        if months:
            latest = max(months)
            self._set_month_controls(latest[0], latest[1])
        self._loading = False
        self._reload()
        QMessageBox.information(
            self,
            "Ежедневник",
            "Загружено машин: %d, строк: %d."
            % (info.get("vehicles", 0), info.get("rows", 0)),
        )

    # ------------------------------------------------------------------
    # Закрытие / переоткрытие месяца
    # ------------------------------------------------------------------
    def _toggle_month(self):
        year, month = self._selected_year_month()
        info = store.get_month(self.conn, year, month)
        if info is None:
            return
        if info["status"] == "closed":
            answer = QMessageBox.question(
                self,
                "Переоткрыть месяц",
                "Переоткрыть %s для исправлений?" % store.month_label(year, month),
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.No,
            )
            if answer != QMessageBox.Yes:
                return
            store.reopen_month(self.conn, year, month)
            self._reload()
            return
        from ui.page_month_wizard import MonthCloseWizard

        MonthCloseWizard(self, year, month).exec_()

    def close_month_now(self, year, month):
        """Закрыть месяц по шагам мастера; вернуть сведения для экрана."""
        year = int(year)
        month = int(month)
        info = store.get_month(self.conn, year, month)
        if info is not None and info["status"] == "closed":
            return {
                "already_closed": True,
                "year": year,
                "month": month,
                "next_year": year,
                "next_month": month,
                "report_info": {},
                "journal_info": {},
                "journal_error": None,
            }
        try:
            gsm_journals.assign_numbers_for_month(self.conn, year, month)
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(
                "Не удалось проставить номера путевых листов:\n%s"
                % exc
            )
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            report_info = monthly_reports.generate_month_reports(
                self.conn,
                year,
                month,
                self._reports_folder(year, month),
            )
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(
                "Не удалось сформировать отчёты:\n%s" % exc
            )
        finally:
            QApplication.restoreOverrideCursor()
        try:
            next_year, next_month = store.close_month(self.conn, year, month)
        except Exception as exc:  # noqa: BLE001
            raise RuntimeError(str(exc))
        journal_info = {}
        journal_error = None
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            journal_info = gsm_journals.generate_month_journals(
                self.conn, year, month
            )
        except Exception as exc:  # noqa: BLE001
            journal_error = str(exc)
        finally:
            QApplication.restoreOverrideCursor()
        self._set_month_controls(next_year, next_month)
        self._reload()
        window = self.window()
        gsm = getattr(window, "page_gsm", None)
        if gsm is not None and hasattr(gsm, "refresh"):
            gsm.refresh()
        return {
            "already_closed": False,
            "year": year,
            "month": month,
            "next_year": next_year,
            "next_month": next_month,
            "report_info": report_info,
            "journal_info": journal_info,
            "journal_error": journal_error,
        }

    def _reports_folder(self, year, month):
        base = QStandardPaths.writableLocation(QStandardPaths.DocumentsLocation)
        if not base:
            base = os.path.expanduser("~")
        return os.path.join(
            base,
            "Учёт механика",
            "Отчёты ГСМ",
            "%04d-%02d" % (int(year), int(month)),
        )

    def _show_report_message(
        self, year, month, next_year, next_month, info, journals=None
    ):
        box = QMessageBox(self)
        box.setWindowTitle("Закрыть месяц")
        box.setIcon(QMessageBox.Information)
        box.setText(
            "Месяц %s закрыт.\nОткрыт следующий: %s."
            % (store.month_label(year, month), store.month_label(next_year, next_month))
        )
        lines = [
            "Отчёт ГСМ: %s\nПриложение № 16: %s\n\nПапка: %s"
            % (
                os.path.basename(info.get("gsm", "")),
                os.path.basename(info.get("appendix16", "")),
                info.get("folder", ""),
            )
        ]
        if journals:
            lines.append(
                "\nЖурналы:\n%s\n%s\n\nПапка журналов: %s"
                % (
                    os.path.basename(journals.get("waybill_file", "")),
                    os.path.basename(journals.get("departure_file", "")),
                    journals.get("folder", ""),
                )
            )
        box.setInformativeText("".join(lines))
        open_button = box.addButton(
            "Открыть папку отчётов", QMessageBox.ActionRole
        )
        open_journals_button = None
        if journals:
            open_journals_button = box.addButton(
                "Открыть папку журналов", QMessageBox.ActionRole
            )
        box.addButton("Закрыть", QMessageBox.AcceptRole)
        box.exec_()
        if box.clickedButton() is open_button:
            QDesktopServices.openUrl(QUrl.fromLocalFile(info.get("folder", "")))
        elif (
            open_journals_button is not None
            and box.clickedButton() is open_journals_button
        ):
            QDesktopServices.openUrl(
                QUrl.fromLocalFile(journals.get("folder", ""))
            )

    # ------------------------------------------------------------------
    # Выгрузка для печати и подписи
    # ------------------------------------------------------------------
    def _export_appendix16(self):
        year, month = self._selected_year_month()
        appendix16_export.export_for_month(self, self.conn, year, month)

    def _export_current(self):
        self._export(vehicle_id=self._selected_vehicle_id, all_vehicles=False)

    def _export_month(self):
        self._export(vehicle_id=None, all_vehicles=True)

    def _export(self, vehicle_id=None, all_vehicles=False):
        year, month = self._selected_year_month()
        vehicle = None
        if not all_vehicles:
            if vehicle_id is None:
                QMessageBox.warning(self, "Выгрузка", "Машина не выбрана.")
                return
            vehicle = store.get_daily_vehicle(self.conn, int(vehicle_id))
            if vehicle is None:
                QMessageBox.warning(self, "Выгрузка", "Машина не выбрана.")
                return
        default_name = daily_export.default_filename(
            year, month, vehicle=vehicle, all_vehicles=all_vehicles
        )
        documents = QStandardPaths.writableLocation(
            QStandardPaths.DocumentsLocation
        ) or os.path.expanduser("~")
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Выгрузить для подписи",
            os.path.join(documents, default_name),
            "Книга Excel (*.xlsx)",
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        QApplication.setOverrideCursor(Qt.WaitCursor)
        error = None
        try:
            info = daily_export.export_workbook(
                self.conn,
                year,
                month,
                path,
                vehicle_id=vehicle_id if not all_vehicles else None,
            )
        except Exception as exc:  # noqa: BLE001 — показать пользователю
            error = str(exc)
        finally:
            QApplication.restoreOverrideCursor()
        if error is not None:
            QMessageBox.critical(self, "Выгрузка", error)
            return
        QMessageBox.information(
            self,
            "Выгрузка",
            "Файл сохранён:\n%s\n\nЛистов: %d"
            % (info.get("path", path), info.get("sheets", 0)),
        )
