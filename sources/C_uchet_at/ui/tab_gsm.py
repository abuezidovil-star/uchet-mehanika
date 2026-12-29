"""Вкладка «Дневной журнал»."""

from __future__ import annotations

from PyQt5.QtWidgets import QLabel, QTableWidget, QVBoxLayout, QWidget

from fleet.db import latest_journal_month, list_journal, period_label
from fleet.loader import LoaderError, load_gsm
from ui.common import configure_table, fill_table, fmt_date, fmt_num, tell, wait_cursor, MonthPicker


class GsmTab(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName("page")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)
        title = QLabel("Дневной журнал")
        title.setObjectName("pageTitle")
        layout.addWidget(title)
        year, month = latest_journal_month(self.main.conn)
        self.month = MonthPicker(year=year, month=month)
        self.month.changed.connect(self.refresh)
        layout.addWidget(self.month)
        hint = QLabel(
            "Импорт из data/import/gsm/ — пункт меню «Данные» (заменяет строки выбранного месяца)."
        )
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        layout.addWidget(hint)
        self.empty = QLabel("За выбранный месяц в журнале нет строк.")
        self.empty.setObjectName("muted")
        layout.addWidget(self.empty)
        self.table = QTableWidget()
        configure_table(self.table)
        layout.addWidget(self.table, 1)
        self.refresh()

    def refresh(self) -> None:
        year, month = self.month.year_month()
        rows = []
        for item in list_journal(self.main.conn, year, month):
            rows.append(
                (
                    item["id"],
                    [
                        fmt_date(item["data"]),
                        item["gosnomer"] or "",
                        item["fio"] or "",
                        fmt_num(item["odometr_nachalo"], 1),
                        fmt_num(item["odometr_konec"], 1),
                        fmt_num(item["toplivo_nachalo"]),
                        fmt_num(item["toplivo_polucheno"]),
                        fmt_num(item["toplivo_konec"]),
                        item["nomer"] or "",
                    ],
                )
            )
        fill_table(
            self.table,
            [
                "Дата",
                "Госномер",
                "ФИО",
                "Одометр нач",
                "Одометр кон",
                "Топливо нач",
                "Топливо получено",
                "Топливо кон",
                "Номер ПЛ",
            ],
            rows,
        )
        self.empty.setVisible(not rows)

    def load_excel(self) -> None:
        year, month = self.month.year_month()
        try:
            with wait_cursor():
                result = load_gsm(self.main.conn, year, month)
        except LoaderError as exc:
            tell(self, "Дневной журнал", str(exc), "error")
            return
        self.main.extra_issues = result.issues
        self.main.recheck()
        self.refresh()
        tell(
            self,
            "Дневной журнал",
            f"{period_label(year, month).capitalize()}. {result.summary()}",
            "warn" if result.issues else "info",
        )
