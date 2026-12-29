# -*- coding: utf-8 -*-
"""Тонкая обёртка PyQt5: журналы ГСМ (логика — gsm_journal, UI по desktop.py)."""

from __future__ import annotations

import os

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from gsm_journal.errors import ImportRejected
from gsm_journal.export_departure import build_departure_workbook
from gsm_journal.export_waybill import build_waybill_workbook
from gsm_journal.format import period_label
from gsm_journal.store import (
    delete_upload,
    departures_for_period,
    list_notices,
    list_state,
    waybills_for_period,
)

MONTHS = [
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
]


def month_title(period):
    parts = str(period or "").split("-")
    if len(parts) != 2 or not parts[1].isdigit():
        return str(period or "")
    number = int(parts[1])
    if number < 1 or number > 12:
        return str(period or "")
    return MONTHS[number - 1] + " " + parts[0]


class GsmJournalPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.state_data = None
        self._build()
        self.refresh()

    def _build(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        head = QHBoxLayout()
        head.addWidget(QLabel("Журналы ГСМ"))
        head.addStretch(1)
        for text, slot in (
            ("Журналы", lambda: self.stack.setCurrentIndex(0)),
            ("Месяцы", lambda: self.stack.setCurrentIndex(1)),
            ("Ошибки", lambda: self.stack.setCurrentIndex(2)),
        ):
            btn = QPushButton(text)
            btn.clicked.connect(slot)
            head.addWidget(btn)
        layout.addLayout(head)
        self.notice = QLabel("")
        self.notice.setWordWrap(True)
        layout.addWidget(self.notice)
        self.stack = QStackedWidget()
        self.view_page = self._view_page()
        self.months_page = self._months_page()
        self.notices_page = self._notices_page()
        self.stack.addWidget(self.view_page)
        self.stack.addWidget(self.months_page)
        self.stack.addWidget(self.notices_page)
        layout.addWidget(self.stack, 1)

    def _table(self):
        table = QTableWidget()
        table.setAlternatingRowColors(True)
        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        table.horizontalHeader().setStretchLastSection(True)
        return table

    def _view_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        bar = QHBoxLayout()
        self.view_period = QComboBox()
        self.view_period.currentIndexChanged.connect(self._fill_view)
        self.view_kind = QComboBox()
        self.view_kind.addItems(["Путевые листы", "Выход и возврат"])
        self.view_kind.currentIndexChanged.connect(self._fill_view)
        self.view_place = QComboBox()
        self.view_place.currentIndexChanged.connect(self._fill_view)
        self.export_period = QComboBox()
        self.export_place = QComboBox()
        btn_way = QPushButton("Путевые листы")
        btn_way.clicked.connect(lambda: self.export_book("waybills"))
        btn_dep = QPushButton("Выход и возврат")
        btn_dep.clicked.connect(lambda: self.export_book("departures"))
        btn_sections = QPushButton("По участкам в папку…")
        btn_sections.setToolTip(
            "Сохранить оба журнала отдельными файлами для каждого участка"
        )
        btn_sections.clicked.connect(self.export_sections)
        bar.addWidget(QLabel("Период"))
        bar.addWidget(self.view_period)
        bar.addWidget(self.view_kind)
        bar.addWidget(QLabel("Участок"))
        bar.addWidget(self.view_place)
        bar.addWidget(QLabel("Выгрузка"))
        bar.addWidget(self.export_period)
        bar.addWidget(self.export_place)
        bar.addWidget(btn_way)
        bar.addWidget(btn_dep)
        bar.addWidget(btn_sections)
        layout.addLayout(bar)
        self.view_table = self._table()
        layout.addWidget(self.view_table, 1)
        return page

    def _months_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        bar = QHBoxLayout()
        self.month_pick = QComboBox()
        self.month_pick.currentIndexChanged.connect(self._fill_months)
        self.month_kind = QComboBox()
        self.month_kind.addItems(["Путевые листы", "Выход и возврат"])
        self.month_kind.currentIndexChanged.connect(self._fill_months)
        btn_del = QPushButton("Удалить месяц")
        btn_del.clicked.connect(self.delete_month)
        bar.addWidget(QLabel("Месяц"))
        bar.addWidget(self.month_pick)
        bar.addWidget(self.month_kind)
        bar.addWidget(btn_del)
        layout.addLayout(bar)
        self.month_table = self._table()
        layout.addWidget(self.month_table, 1)
        return page

    def _notices_page(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        self.notice_table = self._table()
        layout.addWidget(self.notice_table, 1)
        return page

    def refresh(self):
        try:
            self.state_data = list_state()
        except Exception as exc:
            QMessageBox.critical(self, "Журналы ГСМ", "Не удалось открыть базу.\n%s" % exc)
            return
        self._fill_period_boxes()
        self._fill_view()
        self._fill_months()
        self._fill_notices()

    def periods(self):
        uploads = (self.state_data or {}).get("uploads") or []
        return [item["period"] for item in uploads]

    def _fill_period_boxes(self):
        periods = self.periods()
        labels = [month_title(item) for item in periods]
        self.view_period.clear()
        self.view_period.addItem("Весь период")
        for label in labels:
            self.view_period.addItem(label)
        self.export_period.clear()
        for label in labels:
            self.export_period.addItem(label)
        if labels:
            self.export_period.setCurrentIndex(len(labels) - 1)
        self.month_pick.clear()
        for label in labels:
            self.month_pick.addItem(label)
        places = self.places()
        for combo in (self.view_place, self.export_place):
            combo.blockSignals(True)
            combo.clear()
            combo.addItem("Все участки")
            for place in places:
                combo.addItem(place)
            combo.blockSignals(False)

    def places(self):
        result = []
        data = self.state_data or {}
        for key in ("waybills", "departures"):
            for row in data.get(key) or []:
                place = str(row.get("place") or "").strip()
                if place and place not in result:
                    result.append(place)
        return result

    def period_by_label(self, label):
        for period in self.periods():
            if month_title(period) == label:
                return period
        return ""

    def _fill_table(self, table, headers, rows):
        table.clear()
        table.setColumnCount(len(headers))
        table.setHorizontalHeaderLabels(headers)
        table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                table.setItem(r, c, QTableWidgetItem("" if value is None else str(value)))

    def _fill_view(self):
        if not self.state_data:
            return
        label = self.view_period.currentText()
        period = "" if label == "Весь период" else self.period_by_label(label)
        kind = "departures" if self.view_kind.currentText() == "Выход и возврат" else "waybills"
        source = self.state_data["departures"] if kind == "departures" else self.state_data["waybills"]
        rows = [row for row in source if not period or row["period"] == period]
        place = self.view_place.currentText()
        if place and place != "Все участки":
            rows = [row for row in rows if row.get("place") == place]
        # Выгрузка по умолчанию идёт за тот же месяц/участок, что и просмотр.
        if period:
            export_index = self.export_period.findText(label)
            if export_index >= 0 and self.export_period.currentIndex() != export_index:
                self.export_period.blockSignals(True)
                self.export_period.setCurrentIndex(export_index)
                self.export_period.blockSignals(False)
        export_place = place or "Все участки"
        place_index = self.export_place.findText(export_place)
        if place_index >= 0 and self.export_place.currentIndex() != place_index:
            self.export_place.blockSignals(True)
            self.export_place.setCurrentIndex(place_index)
            self.export_place.blockSignals(False)
        if kind == "departures":
            headers = ["Участок", "Выезд", "№ листа", "Водитель", "Госномер"]
            data = [
                [
                    row.get("place"),
                    row.get("departLabel"),
                    row.get("waybillNumber"),
                    row.get("driverName"),
                    row.get("plate"),
                ]
                for row in rows
            ]
        else:
            headers = ["Участок", "№ листа", "Дата", "Водитель", "Рег. знак"]
            data = [
                [
                    row.get("place"),
                    row.get("waybillNumber"),
                    row.get("issueLabel"),
                    row.get("driverName"),
                    row.get("vehicleReg"),
                ]
                for row in rows
            ]
        if not period:
            headers = headers + ["Месяц"]
            for index, row in enumerate(rows):
                data[index].append(month_title(row.get("period")))
        self._fill_table(self.view_table, headers, data)

    def _fill_months(self):
        if not self.state_data:
            return
        period = self.period_by_label(self.month_pick.currentText())
        kind = "departures" if self.month_kind.currentText() == "Выход и возврат" else "waybills"
        source = self.state_data["departures"] if kind == "departures" else self.state_data["waybills"]
        rows = [row for row in source if row["period"] == period]
        if kind == "departures":
            headers = ["Участок", "№ листа", "Водитель", "Госномер"]
            data = [
                [row.get("place"), row.get("waybillNumber"), row.get("driverName"), row.get("plate")]
                for row in rows
            ]
        else:
            headers = ["Участок", "№ листа", "Дата", "Водитель"]
            data = [
                [
                    row.get("place"),
                    row.get("waybillNumber"),
                    row.get("issueLabel"),
                    row.get("driverName"),
                ]
                for row in rows
            ]
        self._fill_table(self.month_table, headers, data)

    def _fill_notices(self):
        rows = list_notices()
        data = []
        for item in rows:
            when = item["createdAt"].replace("T", " ").replace("Z", "")
            data.append([when, item["kind"], item["period"], item["message"]])
        self._fill_table(self.notice_table, ["Когда", "Вид", "Месяц", "Текст"], data)

    def _section_rows(self, kind, period, place):
        if kind == "waybills":
            rows = waybills_for_period(period)["rows"]
        else:
            rows = departures_for_period(period)["rows"]
        if place:
            rows = [row for row in rows if row.get("place") == place]
        return rows

    def _journal_name(self, kind, period, place=""):
        suffix = " — %s" % place if place else ""
        if kind == "waybills":
            return "Журнал учета движения путевых листов — %s%s.xlsx" % (
                period_label(period), suffix
            )
        return "Журнал регистрации выхода (возврата) — %s%s.xlsx" % (
            period_label(period), suffix
        )

    def _documents_period_dir(self, period):
        documents = os.path.join(
            os.path.expanduser("~"), "Documents", "Учёт механика",
            "Журналы ГСМ", period,
        )
        if os.path.isdir(documents):
            return documents
        return os.path.join(os.path.expanduser("~"), "Documents", "Учёт механика")

    def export_book(self, kind):
        period = self.period_by_label(self.export_period.currentText())
        if not period:
            QMessageBox.information(self, "Выгрузка", "Выберите месяц выгрузки.")
            return
        place = self.export_place.currentText()
        if place == "Все участки":
            place = ""
        name = self._journal_name(kind, period, place)
        default_dir = self._documents_period_dir(period)
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить журнал",
            os.path.join(default_dir, name),
            "Excel (*.xlsx)",
        )
        if not path:
            return
        try:
            if kind == "waybills":
                rows = self._section_rows("waybills", period, place)
                if not rows:
                    QMessageBox.information(
                        self, "Выгрузка",
                        "За выбранный месяц и участок нет путевых листов.",
                    )
                    return
                payload = build_waybill_workbook(period, rows)
            else:
                rows = self._section_rows("departures", period, place)
                if not rows:
                    QMessageBox.information(
                        self, "Выгрузка",
                        "За выбранный месяц и участок нет записей выхода.",
                    )
                    return
                payload = build_departure_workbook(period, rows)
        except ImportRejected as exc:
            QMessageBox.warning(self, "Выгрузка", str(exc))
            return
        except Exception as exc:
            QMessageBox.critical(self, "Выгрузка", str(exc))
            return
        if not path:
            path = name
        if not path.lower().endswith(".xlsx"):
            path = path + ".xlsx"
        with open(path, "wb") as handle:
            handle.write(payload)
        self.notice.setText("Сохранено: %s" % path)

    def export_sections(self):
        period = self.period_by_label(self.export_period.currentText())
        if not period:
            QMessageBox.information(self, "Выгрузка", "Выберите месяц выгрузки.")
            return
        places = self.places()
        if not places:
            QMessageBox.information(self, "Выгрузка", "В журналах нет участков.")
            return
        folder = QFileDialog.getExistingDirectory(
            self,
            "Куда сохранить журналы по участкам",
            self._documents_period_dir(period),
        )
        if not folder:
            return
        saved = []
        skipped = []
        try:
            for place in places:
                waybills = self._section_rows("waybills", period, place)
                departures = self._section_rows("departures", period, place)
                if not waybills and not departures:
                    skipped.append(place)
                    continue
                if waybills:
                    path = os.path.join(
                        folder,
                        self._journal_name("waybills", period, place),
                    )
                    with open(path, "wb") as handle:
                        handle.write(build_waybill_workbook(period, waybills))
                    saved.append(os.path.basename(path))
                if departures:
                    path = os.path.join(
                        folder,
                        self._journal_name("departures", period, place),
                    )
                    with open(path, "wb") as handle:
                        handle.write(build_departure_workbook(period, departures))
                    saved.append(os.path.basename(path))
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Выгрузка", str(exc))
            return
        text = "Сохранено файлов: %d в папку:\n%s" % (len(saved), folder)
        if skipped:
            text += "\nБез записей: %s" % ", ".join(skipped)
        self.notice.setText(text)
        QMessageBox.information(self, "Выгрузка по участкам", text)

    def delete_month(self):
        period = self.period_by_label(self.month_pick.currentText())
        if not period:
            return
        answer = QMessageBox.question(
            self,
            "Журналы ГСМ",
            "Удалить %s? После удаления месяц можно загрузить снова." % month_title(period),
        )
        if answer != QMessageBox.Yes:
            return
        upload = None
        for item in (self.state_data or {}).get("uploads") or []:
            if item["period"] == period:
                upload = item
        if not upload:
            return
        try:
            delete_upload(upload["id"])
        except Exception as exc:
            QMessageBox.critical(self, "Журналы ГСМ", str(exc))
            return
        self.refresh()

    def focus_search(self, text):
        self.stack.setCurrentIndex(0)
        self.notice.setText("Поиск: %s" % text)
