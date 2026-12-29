# -*- coding: utf-8 -*-
"""Вкладка «Сверка с заправкой»: карты против ежедневника ГСМ."""

import datetime
import os
from pathlib import Path

from PyQt5.QtCore import Qt, QStandardPaths, QUrl
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core import db as core_db
from core import refuel_reconcile


class RefuelDayDialog(QDialog):
    """Расшифровка расхождения за один день: где разница и что проверить."""

    def __init__(self, page, detail, comparison, parent=None):
        super().__init__(parent or page)
        self.page = page
        self.detail = detail
        self.comparison = comparison
        self.setWindowTitle(
            "Расшифровка — %s, %s"
            % (page._date(detail["date"]), detail["plate"])
        )
        self.setMinimumSize(1080, 680)
        layout = QVBoxLayout(self)
        title = QLabel(
            "%s · %s · %s"
            % (
                page._date(detail["date"]),
                detail["section"] or "—",
                detail["plate"],
            )
        )
        title.setStyleSheet("font-size: 13pt; font-weight: 600;")
        layout.addWidget(title)
        difference = float(detail["difference"] or 0)
        if difference > 0.005:
            difference_text = "в ежедневнике больше на %s л" % page._liters(difference)
            difference_color = "#c62828"
        elif difference < -0.005:
            difference_text = "по картам больше на %s л" % page._liters(-difference)
            difference_color = "#c62828"
        else:
            difference_text = "расхождения нет"
            difference_color = "#1b5e20"
        self.summary = QLabel(
            "По картам: <b>%s л</b> · в ежедневнике: <b>%s л</b> · "
            "разница: <b style='color:%s'>%s</b>"
            % (
                page._liters(detail["card_quantity"]),
                page._liters(detail["daily_quantity"]),
                difference_color,
                difference_text,
            )
        )
        self.summary.setWordWrap(True)
        layout.addWidget(self.summary)
        self.where = QLabel(self._where_text(detail, difference))
        self.where.setWordWrap(True)
        self.where.setStyleSheet(
            "background:#fff8e1; border:1px solid #d8c38a; "
            "padding:8px; color:#3d3215;"
        )
        layout.addWidget(self.where)
        layout.addWidget(QLabel("Операции по картам (источник — файл операций):"))
        self.card_table = page._make_table(
            [
                "Лист",
                "Строка",
                "Карта",
                "Держатель",
                "Операция",
                "Услуга",
                "Кол-во, л",
                "Стоимость",
            ]
        )
        card_ops = detail.get("card_operations_list") or []
        self.card_table.setRowCount(len(card_ops))
        for index, operation in enumerate(card_ops):
            values = (
                operation.get("sheet", ""),
                operation.get("row", ""),
                operation.get("card", ""),
                operation.get("holder", ""),
                operation.get("operation", ""),
                operation.get("service", ""),
                page._liters(operation.get("quantity")),
                page._liters(operation.get("cost")),
            )
            page._fill_row(self.card_table, index, values, (1, 6, 7))
        layout.addWidget(self.card_table, 2)
        layout.addWidget(QLabel("Записи в ежедневнике ГСМ:"))
        self.daily_table = page._make_table(
            [
                "Лист ежедневника",
                "ПЛ №",
                "Вид топлива",
                "Получено, л",
                "Одометр нач.",
                "Одометр кон.",
                "Пробег",
                "Факт. расход",
            ]
        )
        daily_rows = detail.get("daily_rows") or []
        self.daily_table.setRowCount(len(daily_rows))
        for index, row in enumerate(daily_rows):
            values = (
                row.get("sheet_name") or "",
                row.get("waybill_no") or "",
                row.get("fuel_type") or "",
                page._liters(row.get("received")),
                row.get("odometer_start") if row.get("odometer_start") is not None else "",
                row.get("odometer_end") if row.get("odometer_end") is not None else "",
                row.get("mileage") if row.get("mileage") is not None else "",
                page._liters(row.get("actual_consumption")),
            )
            page._fill_row(self.daily_table, index, values, (3, 4, 5, 6, 7))
        layout.addWidget(self.daily_table, 1)
        buttons = QHBoxLayout()
        open_daily = QPushButton("Открыть в ежедневнике")
        open_daily.clicked.connect(self._open_daily)
        if not daily_rows:
            open_daily.setEnabled(False)
        open_cards = QPushButton("Открыть файл карт")
        open_cards.clicked.connect(self._open_cards)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        buttons.addWidget(open_daily)
        buttons.addWidget(open_cards)
        buttons.addStretch(1)
        buttons.addWidget(close)
        layout.addLayout(buttons)

    def _where_text(self, detail, difference):
        return self.page._where_text(detail)

    def _open_daily(self):
        year = int(self.comparison["year"])
        month = int(self.comparison["month"])
        self.page._open_daily(
            year, month, int(self.detail["vehicle_id"]), self.detail["date"]
        )
        self.accept()

    def _open_cards(self):
        self.page._open_cards_file()


class RefuelVehicleDialog(QDialog):
    """Расшифровка по машине: дни с расхождениями и переход в день."""

    def __init__(self, page, summary, details, comparison, parent=None):
        super().__init__(parent or page)
        self.page = page
        self.summary = summary
        self.comparison = comparison
        self.details = details
        self.setWindowTitle(
            "Расхождения — %s"
            % (summary["plate"] if summary else "ИТОГО")
        )
        self.setMinimumSize(980, 560)
        layout = QVBoxLayout(self)
        if summary is not None:
            title = QLabel(
                "%s · %s" % (summary["section"] or "—", summary["plate"])
            )
        else:
            title = QLabel("ИТОГО за %s" % comparison["period_label"])
        title.setStyleSheet("font-size: 13pt; font-weight: 600;")
        layout.addWidget(title)
        if summary is not None:
            summary_text = (
                "По картам: %s л · в ежедневнике: %s л · расхождение: %s л · "
                "дней с расхождением: %d"
                % (
                    page._liters(summary["card_quantity"]),
                    page._liters(summary["daily_quantity"]),
                    page._liters(summary["difference"]),
                    summary["mismatch_days"],
                )
            )
        else:
            totals = comparison["totals"]
            summary_text = (
                "По картам: %s л · в ежедневнике: %s л · расхождение: %s л"
                % (
                    page._liters(totals["card_quantity"]),
                    page._liters(totals["daily_quantity"]),
                    page._liters(totals["difference"]),
                )
            )
        layout.addWidget(QLabel(summary_text))
        hint = QLabel(
            "Нажмите на день, чтобы открыть расшифровку: операции по картам, "
            "запись ежедневника и что проверить."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#555;")
        layout.addWidget(hint)
        self.table = page._make_table(
            [
                "Дата",
                "По картам, л",
                "В ежедневнике, л",
                "Расхождение, л",
                "Операций",
                "Что проверить",
            ]
        )
        self.table.setRowCount(len(details))
        for index, detail in enumerate(details):
            difference = float(detail["difference"] or 0)
            values = (
                page._date(detail["date"]),
                page._liters(detail["card_quantity"]),
                page._liters(detail["daily_quantity"]),
                page._liters(difference),
                detail.get("card_operations", 0),
                (
                    "в ежедневнике больше"
                    if difference > 0.005
                    else ("по картам больше" if difference < -0.005 else "совпадает")
                ),
            )
            page._fill_row(self.table, index, values, (1, 2, 3, 4))
            if abs(difference) > 0.005:
                page._bold_cells(self.table, index, (3, 5))
        self.table.cellClicked.connect(self._open_day)
        layout.addWidget(self.table, 1)
        buttons = QHBoxLayout()
        open_cards = QPushButton("Открыть файл карт")
        open_cards.clicked.connect(self._open_cards)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        buttons.addWidget(open_cards)
        buttons.addStretch(1)
        buttons.addWidget(close)
        layout.addLayout(buttons)

    def _open_day(self, row, _column):
        if row < 0 or row >= len(self.details):
            return
        RefuelDayDialog(
            self.page, self.details[row], self.comparison, self
        ).exec_()

    def _open_cards(self):
        self.page._open_cards_file()


class RefuelReconcilePage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._file_path = core_db.get_state(
            self.conn, "refuel_card_file", ""
        ) or ""
        self._parsed = None
        self._comparison = None
        self._periods = []
        self._auto_load_done = False
        self._build()
        self.setAcceptDrops(True)
        self._update_file_info()

    def _build(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)

        head = QHBoxLayout()
        title = QLabel("Сверка с заправкой")
        font = title.font()
        font.setBold(True)
        title.setFont(font)
        head.addWidget(title)
        head.addStretch(1)
        self.load_button = QPushButton("Загрузить файл операций")
        self.load_button.clicked.connect(self._choose_file)
        self.load_button.setVisible(False)
        self.refresh_button = QPushButton("Обновить")
        self.refresh_button.clicked.connect(self._reload_file)
        self.export_button = QPushButton("Выгрузить в Excel")
        self.export_button.clicked.connect(self._export)
        self.export_button.setEnabled(False)
        head.addWidget(self.load_button)
        head.addWidget(self.refresh_button)
        head.addWidget(self.export_button)
        layout.addLayout(head)

        self.file_label = QLabel("Файл операций не выбран.")
        self.file_label.setWordWrap(True)
        layout.addWidget(self.file_label)

        period_row = QHBoxLayout()
        period_row.addWidget(QLabel("Период:"))
        self.period_combo = QComboBox()
        self.period_combo.setMinimumWidth(180)
        self.period_combo.currentIndexChanged.connect(self._recompute)
        self.period_combo.setEnabled(False)
        period_row.addWidget(self.period_combo)
        period_row.addStretch(1)
        self.period_note = QLabel("")
        period_row.addWidget(self.period_note)
        layout.addLayout(period_row)

        self.note = QLabel(
            "Сравниваются только активные машины. Расхождение = "
            "ежедневник − карты; положительное значение означает, что в "
            "ежедневнике больше. Возвраты учитываются с минусом."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.click_hint = QLabel(
            "Сначала откройте «Расхождения»: там даты, суммы и подсказка, "
            "что проверить. Клик по строке показывает расшифровку внизу; "
            "двойной щелчок открывает окно с операциями карт и "
            "ежедневником. «Итоги за месяц» показывают дни расхождений по "
            "каждой машине."
        )
        self.click_hint.setWordWrap(True)
        self.click_hint.setStyleSheet("color:#555;")
        layout.addWidget(self.click_hint)

        self.alert = QLabel("")
        self.alert.setWordWrap(True)
        self.alert.hide()
        layout.addWidget(self.alert)

        self.view_tabs = QTabWidget()

        mismatch_page = QWidget()
        mismatch_layout = QVBoxLayout(mismatch_page)
        mismatch_layout.setContentsMargins(6, 6, 6, 6)
        self.mismatch_table = self._make_table(
            [
                "Дата",
                "Участок",
                "Машина",
                "По картам, л",
                "В ежедневнике, л",
                "Расхождение, л",
                "Что проверить",
            ]
        )
        self.mismatch_table.cellClicked.connect(self._mismatch_clicked)
        self.mismatch_table.cellDoubleClicked.connect(
            self._open_mismatch_day
        )
        mismatch_layout.addWidget(self.mismatch_table, 2)
        mismatch_buttons = QHBoxLayout()
        self.mismatch_open_daily = QPushButton("Открыть в ежедневнике")
        self.mismatch_open_daily.clicked.connect(
            self._open_mismatch_daily
        )
        self.mismatch_open_daily.setEnabled(False)
        self.mismatch_open_cards = QPushButton("Открыть файл карт")
        self.mismatch_open_cards.clicked.connect(self._open_mismatch_cards)
        self.mismatch_open_cards.setEnabled(False)
        mismatch_buttons.addWidget(self.mismatch_open_daily)
        mismatch_buttons.addWidget(self.mismatch_open_cards)
        mismatch_buttons.addStretch(1)
        mismatch_layout.addLayout(mismatch_buttons)
        self.mismatch_detail = QLabel(
            "Выберите строку — покажу операции по картам, запись "
            "ежедневника и что проверить."
        )
        self.mismatch_detail.setWordWrap(True)
        self.mismatch_detail.setStyleSheet(
            "background:#fff8e1; border:1px solid #d8c38a; "
            "padding:8px; color:#3d3215;"
        )
        mismatch_layout.addWidget(self.mismatch_detail, 1)
        self.view_tabs.addTab(mismatch_page, "Расхождения")

        summary_page = QWidget()
        summary_layout = QVBoxLayout(summary_page)
        summary_layout.setContentsMargins(6, 6, 6, 6)
        self.summary_table = self._make_table(
            [
                "Участок",
                "Машина",
                "По картам, л",
                "В ежедневнике, л",
                "Расхождение, л",
                "Дни расхождений",
                "Статус",
            ]
        )
        self.summary_table.verticalHeader().setDefaultSectionSize(27)
        self.summary_table.cellClicked.connect(self._open_summary)
        summary_layout.addWidget(self.summary_table)
        self.view_tabs.addTab(summary_page, "Итоги за месяц")

        detail_page = QWidget()
        detail_layout = QVBoxLayout(detail_page)
        detail_layout.setContentsMargins(6, 6, 6, 6)
        filters = QHBoxLayout()
        self.only_diff = QCheckBox("Только расхождения")
        self.only_diff.toggled.connect(self._fill_detail)
        filters.addWidget(self.only_diff)
        self.detail_count = QLabel("")
        filters.addWidget(self.detail_count)
        filters.addStretch(1)
        detail_layout.addLayout(filters)
        self.detail_table = self._make_table(
            [
                "Дата",
                "Участок",
                "Машина",
                "По картам, л",
                "В ежедневнике, л",
                "Расхождение, л",
                "Топливо (карта)",
                "Топливо (ежедневник)",
            ]
        )
        detail_layout.addWidget(self.detail_table, 1)
        self.detail_table.cellClicked.connect(self._open_detail)
        self.view_tabs.addTab(detail_page, "По дням")
        layout.addWidget(self.view_tabs, 1)

    @staticmethod
    def _make_table(headers):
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

    @staticmethod
    def _liters(value):
        try:
            return ("%.2f" % float(value)).replace(".", ",")
        except (TypeError, ValueError):
            return ""

    @staticmethod
    def _date(value):
        try:
            return datetime.datetime.strptime(
                str(value)[:10], "%Y-%m-%d"
            ).strftime("%d.%m.%Y")
        except ValueError:
            return str(value or "")

    def _where_text(self, detail):
        difference = float(detail["difference"] or 0)
        lines = ["Где проверить:"]
        daily = detail.get("daily_rows") or []
        operations = detail.get("card_operations_list") or []
        if daily:
            for row in daily:
                lines.append(
                    "• Ежедневник: лист «%s», машина %s, дата %s; "
                    "ПЛ %s; получено %s л (вид топлива: %s)."
                    % (
                        row.get("sheet_name") or "—",
                        detail["plate"],
                        self._date(detail["date"]),
                        row.get("waybill_no") or "—",
                        self._liters(row.get("received") or 0),
                        row.get("fuel_type") or "—",
                    )
                )
        else:
            lines.append(
                "• Ежедневник: за %s по машине %s заправка не найдена."
                % (self._date(detail["date"]), detail["plate"])
            )
        if operations:
            for operation in operations:
                lines.append(
                    "• Файл карт: лист «%s», строка %s; карта %s, "
                    "держатель %s; операция «%s», %s л."
                    % (
                        operation.get("sheet", "—"),
                        operation.get("row", "—"),
                        operation.get("card") or "—",
                        operation.get("holder") or "—",
                        operation.get("operation") or "—",
                        self._liters(operation.get("quantity")),
                    )
                )
        else:
            lines.append(
                "• Файл карт: по этой машине и дате операции не найдены. "
                "Проверьте держателя карты и дату операции в файле."
            )
        if difference > 0.005:
            lines.append(
                "Что проверить: в ежедневнике отражено больше, чем по "
                "картам. Проверьте, не внесена ли заправка дважды, и есть "
                "ли соответствующая операция в файле карт."
            )
        elif difference < -0.005:
            lines.append(
                "Что проверить: по картам больше, чем в ежедневнике. "
                "Проверьте, внесена ли заправка в ежедневник за эту дату, "
                "и совпадают ли дата/держатель карты."
            )
        else:
            lines.append("Расхождения нет — суммы совпадают.")
        return "\n".join(lines)

    def _choose_file(self):
        start = os.path.dirname(self._file_path) if self._file_path else ""
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Файл операций по топливным картам",
            start,
            "Excel (*.xlsx *.xlsm *.xls *.xlsb);;Все файлы (*.*)",
        )
        if path:
            self._load_file(path, show_errors=True)

    def _load_file(self, path, show_errors=False):
        try:
            parsed = refuel_reconcile.parse_refuel_file(path)
        except Exception as exc:  # noqa: BLE001
            if show_errors:
                QMessageBox.critical(self, "Сверка с заправкой", str(exc))
            else:
                self.file_label.setText(str(exc))
            return
        previous = None
        if self._comparison is not None:
            previous = (self._comparison["year"], self._comparison["month"])
        self._parsed = parsed
        self._file_path = path
        core_db.set_state(self.conn, "refuel_card_file", path)
        self._periods = list(parsed["periods"])
        self.period_combo.blockSignals(True)
        self.period_combo.clear()
        for year, month in self._periods:
            self.period_combo.addItem(
                self._period_label(year, month), (year, month)
            )
        if previous in self._periods:
            index = self._periods.index(previous)
        else:
            index = len(self._periods) - 1 if self._periods else 0
        if self._periods:
            self.period_combo.setCurrentIndex(index)
            self.period_combo.setEnabled(True)
        else:
            self.period_combo.setEnabled(False)
        self.period_combo.blockSignals(False)
        self.period_note.setText("")
        self._recompute()

    @staticmethod
    def _period_label(year, month):
        from core import daily_store as store

        return store.month_label(int(year), int(month))

    def _current_period(self):
        data = self.period_combo.currentData()
        if isinstance(data, (tuple, list)) and len(data) == 2:
            return int(data[0]), int(data[1])
        return None

    def _recompute(self, *_args):
        if self._parsed is None:
            self._comparison = None
            self._update_file_info()
            self._fill_summary()
            self._fill_mismatch()
            self._fill_detail()
            self.export_button.setEnabled(False)
            self.view_tabs.setCurrentIndex(0)
            return
        period = self._current_period()
        if period is None:
            return
        try:
            comparison = refuel_reconcile.compare_refuel(
                self.conn, self._parsed, period[0], period[1]
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Сверка с заправкой", str(exc))
            return
        self._comparison = comparison
        self._fill_summary()
        self._fill_mismatch()
        self._fill_detail()
        self._update_file_info()
        self.export_button.setEnabled(True)
        self.view_tabs.setCurrentIndex(
            0 if getattr(self, "_mismatch_count", 0) else 1
        )

    def _update_file_info(self):
        if self._parsed is None:
            if self._file_path:
                if os.path.isfile(self._file_path):
                    self.file_label.setText(
                        "Файл: %s" % os.path.basename(self._file_path)
                    )
                else:
                    self.file_label.setText(
                        "Файл не найден: %s" % self._file_path
                    )
            else:
                self.file_label.setText(
                    "Файл операций не выбран. Нажмите «Загрузить файл "
                    "операций» или перетащите сюда .xlsx/.xls."
                )
            return
        info = self._parsed
        lines = [
            "Файл: %s | карт: %d, держателей: %d, операций: %d "
            "(возвратов: %d)."
            % (
                info["name"],
                info["cards"],
                info["holders"],
                info["operation_count"],
                int(info["operation_types"].get("Возврат", 0)),
            ),
        ]
        comparison = self._comparison
        if comparison is not None:
            file_info = comparison["file"]
            lines.append(
                "За %s: операций по активным машинам — %d, с заправками — "
                "%d из %d; другие держатели (%d) не учитывались."
                % (
                    comparison["period_label"],
                    file_info["matched_operation_count"],
                    file_info["matched_vehicle_count"],
                    comparison["active_count"],
                    file_info["ignored_holder_count"],
                )
            )
        self.file_label.setText("\n".join(lines))

    def _fill_summary(self):
        if self._comparison is None:
            self.summary_table.setRowCount(0)
            return
        rows = self._comparison["summary"]
        self._summary_rows = rows
        total = self._comparison["totals"]
        self.summary_table.setRowCount(len(rows) + 1)
        for index, row in enumerate(rows):
            mismatch_dates = ", ".join(
                self._date(item)[:5]
                for item in row.get("mismatch_dates", [])
            )
            values = (
                row["section"],
                row["plate"],
                self._liters(row["card_quantity"]),
                self._liters(row["daily_quantity"]),
                self._liters(row["difference"]),
                mismatch_dates or "—",
                row["status"],
            )
            self._fill_row(
                self.summary_table, index, values, (2, 3, 4, 5)
            )
            if row["difference_abs"] > 0.005 or row["mismatch_days"]:
                self._bold_cells(
                    self.summary_table, index, (4, 6)
                )
        total_index = len(rows)
        all_mismatch_dates = sorted(
            {
                item["date"]
                for item in self._comparison["details"]
                if item["difference_abs"] > 0.005
            }
        )
        self._fill_row(
            self.summary_table,
            total_index,
            (
                "ИТОГО",
                "",
                self._liters(total["card_quantity"]),
                self._liters(total["daily_quantity"]),
                self._liters(total["difference"]),
                "%d" % len(all_mismatch_dates),
                total["status"],
            ),
            (2, 3, 4, 5),
        )
        for column in range(self.summary_table.columnCount()):
            self._bold_cells(self.summary_table, total_index, (column,))
        self.view_tabs.setTabText(
            1, "Итоги за месяц"
        )

    def _fill_mismatch(self):
        if self._comparison is None:
            self._mismatch_rows = []
            self._mismatch_count = 0
            self.mismatch_table.setRowCount(0)
            self.mismatch_detail.setText(
                "Выберите строку — покажу операции по картам, запись "
                "ежедневника и что проверить."
            )
            self.mismatch_open_daily.setEnabled(False)
            self.mismatch_open_cards.setEnabled(False)
            self.alert.hide()
            self.view_tabs.setTabText(0, "Расхождения")
            return
        mismatch = [
            item
            for item in self._comparison["details"]
            if item["difference_abs"] > 0.005
        ]
        mismatch.sort(key=lambda item: (item["date"], item["plate"]))
        self._mismatch_rows = mismatch
        dates = sorted({item["date"] for item in mismatch})
        self._mismatch_count = len(dates)
        self.mismatch_table.setRowCount(len(mismatch))
        for index, item in enumerate(mismatch):
            difference = float(item["difference"] or 0)
            if difference > 0.005:
                what = "в ежедневнике больше на %s л" % self._liters(
                    difference
                )
            else:
                what = "по картам больше на %s л" % self._liters(
                    -difference
                )
            values = (
                self._date(item["date"]),
                item["section"],
                item["plate"],
                self._liters(item["card_quantity"]),
                self._liters(item["daily_quantity"]),
                self._liters(difference),
                what,
            )
            self._fill_row(
                self.mismatch_table, index, values, (3, 4, 5)
            )
            difference_item = self.mismatch_table.item(index, 5)
            if difference_item is not None:
                difference_item.setForeground(Qt.red)
                font = difference_item.font()
                font.setBold(True)
                difference_item.setFont(font)
        self.view_tabs.setTabText(
            0, "Расхождения (%d)" % len(dates)
        )
        if mismatch:
            shown = ", ".join(self._date(item)[:5] for item in dates[:14])
            if len(dates) > 14:
                shown += "…"
            self.alert.setText(
                "Расхождения: %d дн.%s (%s). Дата, сумма и подсказка — "
                "в таблице ниже."
                % (
                    len(dates),
                    (
                        ", %d строк" % len(mismatch)
                        if len(mismatch) != len(dates)
                        else ""
                    ),
                    shown,
                )
            )
            self.alert.setStyleSheet(
                "background:#fdecea; border:1px solid #e0a5a0; "
                "padding:7px; color:#8b1a1a; font-weight:600;"
            )
            self.alert.show()
            self.mismatch_table.selectRow(0)
            self._mismatch_clicked(0, 0)
        else:
            self.alert.setText(
                "Расхождений нет — карты и ежедневник совпадают."
            )
            self.alert.setStyleSheet(
                "background:#eef7ee; border:1px solid #b8d8b8; "
                "padding:7px; color:#1b5e20; font-weight:600;"
            )
            self.alert.show()
            self.mismatch_detail.setText(
                "Расхождений по дням нет. Итоги — на вкладке "
                "«Итоги за месяц»."
            )
            self.mismatch_open_daily.setEnabled(False)
            self.mismatch_open_cards.setEnabled(False)

    def _mismatch_clicked(self, row, _column):
        rows = getattr(self, "_mismatch_rows", [])
        if row < 0 or row >= len(rows):
            return
        detail = rows[row]
        self._mismatch_detail_row = detail
        difference = float(detail["difference"] or 0)
        self.mismatch_detail.setText(
            "%s · %s · %s\nПо картам: %s л; в ежедневнике: %s л; "
            "разница: %s л.\n%s"
            % (
                self._date(detail["date"]),
                detail["section"] or "—",
                detail["plate"],
                self._liters(detail["card_quantity"]),
                self._liters(detail["daily_quantity"]),
                self._liters(difference),
                self._where_text(detail),
            )
        )
        self.mismatch_open_daily.setEnabled(True)
        self.mismatch_open_cards.setEnabled(True)

    def _open_mismatch_daily(self):
        detail = getattr(self, "_mismatch_detail_row", None)
        if detail is None:
            return
        comparison = self._comparison or {}
        self._open_daily(
            int(comparison.get("year") or 0),
            int(comparison.get("month") or 0),
            int(detail["vehicle_id"]),
            detail["date"],
        )

    def _open_mismatch_cards(self):
        self._open_cards_file()

    def _open_mismatch_day(self, row, _column):
        rows = getattr(self, "_mismatch_rows", [])
        if row < 0 or row >= len(rows):
            return
        RefuelDayDialog(
            self, rows[row], self._comparison, self
        ).exec_()

    def _fill_detail(self, *_args):
        if self._comparison is None:
            self.detail_table.setRowCount(0)
            self.detail_count.setText("")
            self.view_tabs.setTabText(2, "По дням")
            return
        details = self._comparison["details"]
        if self.only_diff.isChecked():
            filtered = [
                row
                for row in details
                if row["difference_abs"] > 0.005
            ]
        else:
            filtered = details
        self.detail_table.setRowCount(len(filtered))
        self._detail_rows = filtered
        for index, row in enumerate(filtered):
            values = (
                self._date(row["date"]),
                row["section"],
                row["plate"],
                self._liters(row["card_quantity"]),
                self._liters(row["daily_quantity"]),
                self._liters(row["difference"]),
                ", ".join(row["services"]),
                ", ".join(row["daily_types"]),
            )
            self._fill_row(
                self.detail_table, index, values, (3, 4, 5)
            )
            if row["difference_abs"] > 0.005:
                self._bold_cells(self.detail_table, index, (5,))
        self.detail_count.setText(
            "Показано %d из %d" % (len(filtered), len(details))
        )
        self.view_tabs.setTabText(2, "По дням (%d)" % len(filtered))

    @staticmethod
    def _fill_row(table, row, values, numeric_columns=()):
        for column, value in enumerate(values):
            item = QTableWidgetItem("" if value is None else str(value))
            if column in numeric_columns:
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            table.setItem(row, column, item)

    @staticmethod
    def _bold_cells(table, row, columns):
        for column in columns:
            item = table.item(row, column)
            if item is None:
                continue
            font = item.font()
            font.setBold(True)
            item.setFont(font)

    def _reload_file(self):
        if self._file_path and os.path.isfile(self._file_path):
            self._load_file(self._file_path, show_errors=True)
        elif self._parsed is not None:
            self._recompute()
        else:
            QMessageBox.information(
                self,
                "Сверка с заправкой",
                "Сначала загрузите файл операций по картам.",
            )

    def _open_summary(self, row, _column):
        if self._comparison is None:
            return
        rows = getattr(self, "_summary_rows", [])
        if row < 0:
            return
        summary = rows[row] if row < len(rows) else None
        details = list(self._comparison["details"])
        if summary is not None:
            details = [
                item
                for item in details
                if int(item["vehicle_id"]) == int(summary["vehicle_id"])
            ]
            mismatch = [
                item for item in details if item["difference_abs"] > 0.005
            ]
            if mismatch:
                details = mismatch
        else:
            mismatch = [
                item for item in details if item["difference_abs"] > 0.005
            ]
            if mismatch:
                details = mismatch
        RefuelVehicleDialog(
            self, summary, details, self._comparison, self
        ).exec_()

    def _open_detail(self, row, _column):
        if self._comparison is None:
            return
        rows = getattr(self, "_detail_rows", [])
        if row < 0 or row >= len(rows):
            return
        RefuelDayDialog(
            self, rows[row], self._comparison, self
        ).exec_()

    def _open_daily(self, year, month, vehicle_id, date):
        main = self.window()
        daily_tabs = getattr(main, "page_daily_tabs", None)
        daily = getattr(main, "page_daily", None)
        if daily_tabs is None or daily is None:
            return
        main.tabs.setCurrentWidget(daily_tabs)
        daily_tabs.setCurrentWidget(daily)
        show_entry = getattr(daily, "show_entry", None)
        if callable(show_entry):
            show_entry(year, month, vehicle_id, date)

    def _open_cards_file(self):
        if not self._file_path:
            QMessageBox.information(
                self, "Сверка с заправкой", "Файл операций не выбран."
            )
            return
        if not os.path.isfile(self._file_path):
            QMessageBox.warning(
                self,
                "Сверка с заправкой",
                "Файл не найден:\n%s" % self._file_path,
            )
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(self._file_path))

    def _export(self):
        if self._comparison is None:
            return
        try:
            from PyQt5.QtCore import QStandardPaths

            base = QStandardPaths.writableLocation(
                QStandardPaths.DocumentsLocation
            )
        except Exception:  # noqa: BLE001
            base = os.path.expanduser("~")
        if not base:
            base = os.path.expanduser("~")
        folder = os.path.join(
            base, "Учёт механика", "Сверка с заправкой"
        )
        os.makedirs(folder, exist_ok=True)
        default = os.path.join(
            folder,
            "Сверка с заправкой — %s.xlsx"
            % self._comparison["period_label"],
        )
        path, _selected = QFileDialog.getSaveFileName(
            self,
            "Выгрузить сверку",
            default,
            "Excel (*.xlsx)",
        )
        if not path:
            return
        try:
            refuel_reconcile.export_reconcile_xlsx(
                self._comparison, path
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Сверка с заправкой", str(exc))
            return
        QMessageBox.information(
            self, "Сверка с заправкой", "Сохранено:\n%s" % path
        )

    def _drop_paths(self, mime):
        if not mime.hasUrls():
            return []
        paths = []
        for url in mime.urls():
            if not url.isLocalFile():
                continue
            path = url.toLocalFile()
            if Path(path).suffix.lower() in (
                ".xlsx",
                ".xlsm",
                ".xls",
                ".xlsb",
            ):
                paths.append(path)
        return paths

    def dragEnterEvent(self, event):
        if self._drop_paths(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if self._drop_paths(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        paths = self._drop_paths(event.mimeData())
        if not paths:
            event.ignore()
            return
        event.acceptProposedAction()
        self._load_file(paths[0], show_errors=True)

    def refresh(self):
        state_path = core_db.get_state(
            self.conn, "refuel_card_file", ""
        ) or ""
        if (
            state_path
            and state_path != self._file_path
            and os.path.isfile(state_path)
        ):
            self._auto_load_done = True
            self._load_file(state_path, show_errors=False)
            return
        if self._parsed is not None:
            self._recompute()
        self._update_file_info()

    def showEvent(self, event):
        super().showEvent(event)
        if not self._auto_load_done:
            self._auto_load_done = True
            if self._file_path and os.path.isfile(self._file_path):
                self._load_file(self._file_path, show_errors=False)
            elif self._file_path:
                self.file_label.setText(
                    "Файл не найден: %s" % self._file_path
                )
        if self._parsed is not None:
            self._recompute()
