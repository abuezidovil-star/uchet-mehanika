"""Вкладка «Проверка данных»."""

from __future__ import annotations

from PyQt5.QtWidgets import QFrame, QLabel, QTableWidget, QVBoxLayout, QWidget

from ui.common import button_row, configure_table, fill_table, set_panel_state


class ProverkaTab(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName("page")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)
        header, buttons = button_row([("Перепроверить", "primary")])
        title = QLabel("Проверка данных")
        title.setObjectName("pageTitle")
        header.insertWidget(0, title)
        layout.addLayout(header)
        self.banner = QFrame()
        self.banner.setObjectName("banner")
        banner_layout = QVBoxLayout(self.banner)
        banner_layout.setContentsMargins(12, 10, 12, 10)
        self.banner_text = QLabel()
        self.banner_text.setWordWrap(True)
        banner_layout.addWidget(self.banner_text)
        layout.addWidget(self.banner)
        self.table = QTableWidget()
        configure_table(self.table)
        layout.addWidget(self.table, 1)
        buttons["Перепроверить"].clicked.connect(self.recheck)
        self.refresh()

    def recheck(self) -> None:
        self.main.extra_issues = []
        self.main.recheck()

    def refresh(self) -> None:
        issues = self.main.issues
        rows = [(issue.check, [issue.row, issue.display_reason()]) for issue in issues]
        fill_table(self.table, ["Строка", "Причина"], rows)
        if issues:
            self.banner_text.setText(f"Найдено ошибок: {len(issues)}. В строке указано, где смотреть и почему.")
            set_panel_state(self.banner, "alert")
        else:
            self.banner_text.setText("Ошибок не найдено.")
            set_panel_state(self.banner, "ok")
