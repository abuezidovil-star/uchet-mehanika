"""Вкладка «Сводная ведомость»."""

from __future__ import annotations

from PyQt5.QtWidgets import QLabel, QTableWidget, QVBoxLayout, QWidget

from fleet.db import latest_journal_month, period_label
from fleet.reports import SUMMARY_HEADERS, export_summary, summary_records
from ui.common import MonthPicker, button_row, configure_table, fill_table, fmt_num, tell, wait_cursor


class SvodnayaTab(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName("page")
        self._ready = False
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)
        header, buttons = button_row([("Рассчитать", "primary"), ("Экспорт в Excel", "")])
        title = QLabel("Сводная ведомость")
        title.setObjectName("pageTitle")
        header.insertWidget(0, title)
        layout.addLayout(header)
        year, month = latest_journal_month(self.main.conn)
        self.month = MonthPicker(year=year, month=month)
        self.month.changed.connect(self._month_changed)
        layout.addWidget(self.month)
        hint = QLabel("Расчёт за выбранный месяц. Шаблон templates/svodnaya_vedomost.xlsx не изменяется.")
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        layout.addWidget(hint)
        self.empty = QLabel("Нажмите «Рассчитать».")
        self.empty.setObjectName("muted")
        layout.addWidget(self.empty)
        self.table = QTableWidget()
        configure_table(self.table)
        layout.addWidget(self.table, 1)
        buttons["Рассчитать"].clicked.connect(self.calculate)
        buttons["Экспорт в Excel"].clicked.connect(self.export)
        fill_table(self.table, list(SUMMARY_HEADERS), [])

    def _month_changed(self) -> None:
        self._ready = False
        fill_table(self.table, list(SUMMARY_HEADERS), [])
        self.empty.setText("Нажмите «Рассчитать».")
        self.empty.show()

    def refresh(self) -> None:
        if self._ready:
            self.calculate()

    def calculate(self) -> None:
        year, month = self.month.year_month()
        records = summary_records(self.main.conn, year, month)
        rows = []
        for index, record in enumerate(records, start=1):
            values = [str(index)]
            for header in SUMMARY_HEADERS:
                if header == "№":
                    continue
                value = record[header]
                if isinstance(value, float):
                    values.append(fmt_num(value))
                else:
                    values.append("" if value is None else str(value))
            rows.append((index, values))
        fill_table(self.table, list(SUMMARY_HEADERS), rows)
        self._ready = True
        if rows:
            self.empty.hide()
        else:
            self.empty.setText(f"За {period_label(year, month)} в журнале нет строк.")
            self.empty.show()

    def export(self) -> None:
        year, month = self.month.year_month()
        try:
            with wait_cursor():
                path = export_summary(self.main.conn, year, month)
        except Exception as exc:
            tell(self, "Сводная ведомость", str(exc), "error")
            return
        self.calculate()
        tell(self, "Сводная ведомость", f"Файл сохранён: {path}", "info")
