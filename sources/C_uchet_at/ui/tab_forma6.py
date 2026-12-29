"""Вкладка «Форма 6»."""

from __future__ import annotations

from PyQt5.QtWidgets import QLabel, QTableWidget, QVBoxLayout, QWidget

from fleet.db import latest_journal_month, period_label
from fleet.reports import FORM6_HEADERS, export_form6, form6_records
from ui.common import MonthPicker, button_row, configure_table, fill_table, fmt_num, tell, wait_cursor


class Forma6Tab(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName("page")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)
        header, buttons = button_row([("Экспорт в Excel", "primary")])
        title = QLabel("Форма 6")
        title.setObjectName("pageTitle")
        header.insertWidget(0, title)
        layout.addLayout(header)
        year, month = latest_journal_month(self.main.conn)
        self.month = MonthPicker(year=year, month=month)
        self.month.changed.connect(self.refresh)
        layout.addWidget(self.month)
        hint = QLabel("Расчёт за выбранный месяц. Шаблон templates/forma_6.xlsx не изменяется.")
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        layout.addWidget(hint)
        self.empty = QLabel()
        self.empty.setObjectName("muted")
        layout.addWidget(self.empty)
        self.table = QTableWidget()
        configure_table(self.table)
        layout.addWidget(self.table, 1)
        buttons["Экспорт в Excel"].clicked.connect(self.export)
        self.refresh()

    def refresh(self) -> None:
        year, month = self.month.year_month()
        records = form6_records(self.main.conn, year, month)
        rows = []
        for index, record in enumerate(records, start=1):
            values = [str(index)]
            for header in FORM6_HEADERS:
                if header == "№":
                    continue
                value = record[header]
                if isinstance(value, float):
                    values.append(fmt_num(value))
                else:
                    values.append("" if value is None else str(value))
            rows.append((index, values))
        fill_table(self.table, list(FORM6_HEADERS), rows)
        if rows:
            self.empty.hide()
        else:
            self.empty.setText(f"За {period_label(year, month)} в журнале нет строк.")
            self.empty.show()

    def export(self) -> None:
        year, month = self.month.year_month()
        try:
            with wait_cursor():
                path = export_form6(self.main.conn, year, month)
        except Exception as exc:
            tell(self, "Форма 6", str(exc), "error")
            return
        self.refresh()
        tell(self, "Форма 6", f"Файл сохранён: {path}", "info")
