# -*- coding: utf-8 -*-
"""Главная страница: рабочий стол механика и быстрый вопрос по данным."""

from __future__ import annotations

import datetime
import os

from PyQt5.QtCore import QStandardPaths, Qt, pyqtSignal
from PyQt5.QtWidgets import (
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from core import assistant
from core import daily_store as store
from core import db as core_db


class _ClickableCard(QFrame):
    clicked = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("homeCard")
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(112)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 10, 14, 10)
        layout.setSpacing(3)
        self.title_label = QLabel("")
        self.title_label.setStyleSheet("color:#555; font-size:10pt;")
        self.value_label = QLabel("")
        self.value_label.setStyleSheet(
            "font-size:21pt; font-weight:700; color:#222;"
        )
        self.detail_label = QLabel("")
        self.detail_label.setWordWrap(True)
        self.detail_label.setStyleSheet("color:#666; font-size:9pt;")
        for label in (
            self.title_label,
            self.value_label,
            self.detail_label,
        ):
            label.setAttribute(Qt.WA_TransparentForMouseEvents, True)
            layout.addWidget(label)
        layout.addStretch(1)

    def set_data(self, title, value, detail, tone="#1b5e20"):
        self.title_label.setText(title)
        self.value_label.setText(value)
        self.value_label.setStyleSheet(
            "font-size:21pt; font-weight:700; color:%s;" % tone
        )
        self.detail_label.setText(detail)
        self.setStyleSheet(
            """
            QFrame#homeCard {
                background-color: #ffffff;
                border: 1px solid #c7bfae;
                border-left: 4px solid %s;
            }
            QFrame#homeCard:hover { background-color: #f7f4ed; }
            """ % tone
        )

    def mouseReleaseEvent(self, event):
        if event.button() == Qt.LeftButton:
            self.clicked.emit()
        super().mouseReleaseEvent(event)


def _tone(bad=False, warning=False):
    if bad:
        return "#c62828"
    if warning:
        return "#a15c00"
    return "#1b5e20"


class AssistantPage(QWidget):
    """Стартовая страница приложения: показатели и действия на сегодня."""

    def __init__(self, parent=None):
        super(AssistantPage, self).__init__(parent)
        self.setObjectName("page")
        self.conn = core_db.shared_connection()
        self._info = {}
        self._cards = {}
        self._build_ui()
        self.refresh()

    def _build_ui(self):
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 12, 18, 12)
        root.setSpacing(10)

        head = QHBoxLayout()
        left = QVBoxLayout()
        left.setSpacing(2)
        title = QLabel("Главная")
        title.setObjectName("pageTitle")
        self.subtitle = QLabel("")
        self.subtitle.setObjectName("muted")
        left.addWidget(title)
        left.addWidget(self.subtitle)
        head.addLayout(left)
        head.addStretch(1)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.refresh)
        head.addWidget(refresh)
        root.addLayout(head)

        self.state_label = QLabel("")
        self.state_label.setObjectName("muted")
        self.state_label.setWordWrap(True)
        root.addWidget(self.state_label)

        self.cards_grid = QGridLayout()
        self.cards_grid.setHorizontalSpacing(12)
        self.cards_grid.setVerticalSpacing(12)
        specs = (
            ("waybill", "Выпуск", lambda: self._go_control("waybill")),
            ("plan", "План ТО", lambda: self._go_control("plan")),
            ("documents", "Документы", lambda: self._go_control("documents")),
            ("repairs", "Ремонты", lambda: self._go_control("history")),
            ("incidents", "ДТП и нарушения", lambda: self._go_control("incidents")),
            ("shifts", "Смены и РТО", lambda: self._go_control("shifts")),
            ("parts", "Склад запчастей", lambda: self._go_stock(1)),
            ("glonass", "ГЛОНАСС", lambda: self._go_control("glonass")),
        )
        for index, (key, title_text, callback) in enumerate(specs):
            card = _ClickableCard()
            card.clicked.connect(callback)
            self._cards[key] = card
            self.cards_grid.addWidget(card, index // 4, index % 4)
        for column in range(4):
            self.cards_grid.setColumnStretch(column, 1)
        root.addLayout(self.cards_grid)

        tasks_frame = QFrame()
        tasks_frame.setObjectName("assistantCard")
        tasks_frame.setAttribute(Qt.WA_StyledBackground, True)
        tasks_frame.setStyleSheet(
            """
            QFrame#assistantCard {
                background: #ffffff;
                border: 1px solid #c7bfae;
            }
            QFrame#assistantCard QLabel { color:#222; background:transparent; }
            """
        )
        tasks_layout = QVBoxLayout(tasks_frame)
        tasks_layout.setContentsMargins(16, 10, 16, 10)
        tasks_layout.setSpacing(4)
        caption = QLabel("Что сделать сейчас")
        caption.setStyleSheet("font-size:12pt; font-weight:600;")
        tasks_layout.addWidget(caption)
        self.tasks_layout = QVBoxLayout()
        self.tasks_layout.setSpacing(2)
        tasks_layout.addLayout(self.tasks_layout)
        root.addWidget(tasks_frame)

        bottom = QHBoxLayout()
        bottom.setSpacing(12)
        quick_frame = QFrame()
        quick_frame.setObjectName("assistantCard")
        quick_frame.setAttribute(Qt.WA_StyledBackground, True)
        quick_frame.setStyleSheet(
            """
            QFrame#assistantCard {
                background:#ffffff; border:1px solid #c7bfae;
            }
            QFrame#assistantCard QLabel { color:#222; background:transparent; }
            """
        )
        quick_layout = QVBoxLayout(quick_frame)
        quick_layout.setContentsMargins(16, 10, 16, 10)
        quick_layout.setSpacing(6)
        quick_caption = QLabel("Быстрые действия")
        quick_caption.setStyleSheet("font-size:11pt; font-weight:600;")
        quick_layout.addWidget(quick_caption)
        quick_row = QHBoxLayout()
        quick_row.setSpacing(6)
        for text, callback in (
            ("Ежедневник", self._go_daily),
            ("Путевые листы", lambda: self._go_control("waybill")),
            ("ТО и ремонты", lambda: self._go_control("history")),
            ("Приём документов", self._go_inbox),
            ("Бэкап", self._go_backup),
            ("Сверка заправки", self._go_refuel),
            ("Приложения", self._go_appendices),
            ("Склад", lambda: self._go_stock(1)),
        ):
            button = QPushButton(text)
            button.clicked.connect(callback)
            quick_row.addWidget(button)
        quick_row.addStretch(1)
        quick_layout.addLayout(quick_row)
        bottom.addWidget(quick_frame, 3)

        ask_frame = QFrame()
        ask_frame.setObjectName("assistantCard")
        ask_frame.setAttribute(Qt.WA_StyledBackground, True)
        ask_frame.setStyleSheet(
            """
            QFrame#assistantCard {
                background:#ffffff; border:1px solid #c7bfae;
            }
            QFrame#assistantCard QLabel { color:#222; background:transparent; }
            """
        )
        ask_layout = QVBoxLayout(ask_frame)
        ask_layout.setContentsMargins(16, 10, 16, 10)
        ask_layout.setSpacing(6)
        ask_caption = QLabel("Быстрый вопрос по данным")
        ask_caption.setStyleSheet("font-size:11pt; font-weight:600;")
        ask_layout.addWidget(ask_caption)
        ask_row = QHBoxLayout()
        self.question_edit = QLineEdit()
        self.question_edit.setPlaceholderText(
            "Например: что просрочено? что с выпуском?"
        )
        self.question_edit.returnPressed.connect(self._ask)
        self.ask_button = QPushButton("Спросить")
        self.ask_button.setObjectName("primary")
        self.ask_button.clicked.connect(self._ask)
        ask_row.addWidget(self.question_edit, 1)
        ask_row.addWidget(self.ask_button)
        ask_layout.addLayout(ask_row)
        self.answer_label = QLabel("")
        self.answer_label.setWordWrap(True)
        self.answer_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        ask_layout.addWidget(self.answer_label)
        bottom.addWidget(ask_frame, 2)
        root.addLayout(bottom)
        root.addStretch(1)

    # ------------------------------------------------------------------
    # Обновление
    # ------------------------------------------------------------------
    def _report_status(self, info):
        latest = info.get("latest")
        if latest is None:
            return
        year, month = int(latest["year"]), int(latest["month"])
        label = store.month_label(year, month)
        documents = QStandardPaths.writableLocation(
            QStandardPaths.DocumentsLocation
        ) or os.path.expanduser("~")
        folder = os.path.join(
            documents,
            "Учёт механика",
            "Отчёты ГСМ",
            "%04d-%02d" % (year, month),
        )
        names = (
            "Отчет ГСМ итог за %s.xlsx" % label,
            "Приложение № 16 за %s.xlsx" % label,
        )
        ready = all(
            os.path.isfile(os.path.join(folder, name)) for name in names
        )
        info["reports_folder"] = folder
        info["reports_month"] = label
        if ready:
            info["report_status"] = "за %s сформированы" % label
        elif latest.get("status") == "closed":
            info["report_status"] = "за %s не найдены" % label
        else:
            info["report_status"] = (
                "за %s будут сформированы при закрытии" % label
            )
        info["reports_need_attention"] = (
            latest.get("status") == "closed" and not ready
        )

    def refresh(self):
        info = assistant.collect(self.conn)
        self._report_status(info)
        self._info = info
        self.subtitle.setText(
            "Рабочий стол механика · %s"
            % datetime.date.today().strftime("%d.%m.%Y")
        )
        self._update_state(info)
        self._update_cards(info)
        self._update_tasks(info)

    def _update_state(self, info):
        latest = info.get("latest")
        if latest is None:
            month_text = "ежедневник не загружен"
        else:
            status = "закрыт" if latest.get("status") == "closed" else "открыт"
            month_text = "ежедневник: %s — %s; дней с данными: %d из %d" % (
                store.month_label(int(latest["year"]), int(latest["month"])),
                status,
                int(info.get("filled_days", 0)),
                int(info.get("total_days", 0)),
            )
        parts = [
            month_text,
            "реестр: машин %d, водителей %d"
            % (info.get("registry_vehicles", 0), info.get("driver_count", 0)),
        ]
        if info.get("report_status"):
            parts.append("отчёты: %s" % info["report_status"])
        self.state_label.setText(" · ".join(parts))

    def _update_cards(self, info):
        latest = info.get("latest")
        month = info.get("waybill_month") or "—"
        total = int(info.get("waybill_total", 0))
        ready = int(info.get("waybill_ready", 0))
        warnings = int(info.get("waybill_warnings", 0))
        not_ready = int(info.get("waybill_not_ready", 0))
        released = int(info.get("waybill_released", 0))
        problems = int(info.get("waybill_release_problems", 0))
        detail = (
            "выпущено · готово %d · замечания %d · не готово %d"
            % (ready, warnings, not_ready)
            if total
            else "путевых листов за месяц нет"
        )
        if problems:
            detail += " · проблемы %d" % problems
        self._cards["waybill"].set_data(
            "Выпуск · %s" % month,
            ("%d / %d" % (released, total)) if total else "—",
            detail,
            _tone(
                problems > 0 or not_ready > 0,
                released < total or warnings > 0,
            ),
        )
        overdue = int(info.get("maintenance_overdue", 0))
        soon = int(info.get("maintenance_soon", 0))
        self._cards["plan"].set_data(
            "План ТО",
            str(overdue),
            "просрочено · скоро %d · нормативов %d"
            % (soon, int(info.get("maintenance_total", 0))),
            _tone(overdue > 0, soon > 0),
        )
        expired = int(info.get("documents_expired", 0))
        docs_soon = int(info.get("documents_soon", 0))
        self._cards["documents"].set_data(
            "Документы",
            str(expired),
            "просрочено · скоро %d · всего %d"
            % (docs_soon, int(info.get("documents_total", 0))),
            _tone(expired > 0, docs_soon > 0),
        )
        open_repairs = int(info.get("open_repairs", 0))
        self._cards["repairs"].set_data(
            "Ремонты",
            str(open_repairs),
            "открыто · всего записей %d"
            % int(info.get("repairs_total", 0)),
            _tone(False, open_repairs > 0),
        )
        open_incidents = int(info.get("open_incidents", 0))
        self._cards["incidents"].set_data(
            "ДТП и нарушения",
            str(open_incidents),
            "открыто · всего %d"
            % int(info.get("incidents_total", 0)),
            _tone(open_incidents > 0, False),
        )
        violations = int(info.get("shift_violations", 0))
        self._cards["shifts"].set_data(
            "Смены и РТО",
            str(violations),
            "с замечаниями · смен %d"
            % int(info.get("shifts_total", 0)),
            _tone(violations > 0, False),
        )
        low_parts = int(info.get("parts_low", 0))
        self._cards["parts"].set_data(
            "Склад запчастей",
            str(low_parts),
            "ниже минимума · позиций %d"
            % int(info.get("parts_total", 0)),
            _tone(False, low_parts > 0),
        )
        glonass_issues = int(info.get("glonass_issues", 0))
        self._cards["glonass"].set_data(
            "ГЛОНАСС",
            str(glonass_issues),
            "расхождений · показаний %d · %s"
            % (
                int(info.get("glonass_readings", 0)),
                info.get("glonass_mode", ""),
            ),
            _tone(False, glonass_issues > 0),
        )

    def _update_tasks(self, info):
        while self.tasks_layout.count():
            item = self.tasks_layout.takeAt(0)
            widget = item.widget()
            if widget is not None:
                widget.deleteLater()
        tasks = assistant.todo_lines(info)
        if not tasks:
            tasks = ["Срочных действий нет."]
        for text in tasks:
            if text == "Срочных действий нет.":
                label = QLabel("Срочных действий нет — можно работать по плану.")
                label.setStyleSheet("color:#1b5e20; padding:4px 0;")
                self.tasks_layout.addWidget(label)
                continue
            button = QPushButton("•  " + text + "    →")
            button.setCursor(Qt.PointingHandCursor)
            button.setStyleSheet(
                """
                QPushButton {
                    text-align:left; border:none; padding:6px 4px;
                    color:#222; background:transparent; font-size:10.5pt;
                }
                QPushButton:hover { background:#f5f1e8; }
                """
            )
            button.clicked.connect(
                lambda _checked=False, value=text: self._open_task(value)
            )
            self.tasks_layout.addWidget(button)

    # ------------------------------------------------------------------
    # Навигация
    # ------------------------------------------------------------------
    def _main(self):
        return self.window()

    def _go_daily(self):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_daily_tabs)
        main.page_daily_tabs.setCurrentWidget(main.page_daily)

    def _go_control(self, name):
        main = self._main()
        page = main.page_control
        widget = getattr(page, name, None)
        main.tabs.setCurrentWidget(page)
        if widget is not None:
            page.tabs.setCurrentWidget(widget)

    def _go_stock(self, inner=1):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_stock_wrap)
        main.page_stock_wrap.setCurrentIndex(inner)

    def _go_refuel(self):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_daily_tabs)
        main.page_daily_tabs.setCurrentWidget(main.page_refuel)

    def _go_inbox(self):
        main = self._main()
        opener = getattr(main, "open_inbox", None)
        if callable(opener):
            opener()

    def _go_backup(self):
        main = self._main()
        opener = getattr(main, "open_backup", None)
        if callable(opener):
            opener()

    def _go_account(self, name):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_account_tabs)
        widget = getattr(main.page_account_tabs, name, None)
        if widget is None:
            for index in range(main.page_account_tabs.count()):
                if main.page_account_tabs.widget(index).__class__.__name__.lower().startswith(name):
                    widget = main.page_account_tabs.widget(index)
                    break
        if widget is not None:
            main.page_account_tabs.setCurrentWidget(widget)

    def _go_report23(self):
        main = self._main()
        page = main.page_control
        main.tabs.setCurrentWidget(page)
        page.tabs.setCurrentWidget(page.history)
        history = page.history
        opener = getattr(history, "_report23", None)
        if callable(opener):
            opener()

    def _go_appendices(self):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_appendices)

    def _go_daily_reports(self):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_daily_tabs)
        main.page_daily_tabs.setCurrentWidget(main.page_report)

    def _go_fleet(self):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_account_tabs)
        main.page_account_tabs.setCurrentWidget(main.page_fleet)

    def _go_tires(self):
        main = self._main()
        main.tabs.setCurrentWidget(main.page_account_tabs)
        main.page_account_tabs.setCurrentWidget(main.page_tires)

    def _open_task(self, text):
        low = text.lower()
        if "просроченн" in low and ("то" in low or "тех" in low):
            return self._go_control("plan")
        if "ремонт" in low:
            return self._go_control("history")
        if "документ" in low:
            return self._go_control("documents")
        if "дтп" in low or "нарушен" in low:
            return self._go_control("incidents")
        if "режим" in low or "смен" in low or "отдых" in low:
            return self._go_control("shifts")
        if "запчаст" in low or "склад" in low:
            return self._go_stock(1)
        if "глонасс" in low:
            return self._go_control("glonass")
        if "выпуск" in low or "путев" in low:
            return self._go_control("waybill")
        if "шин" in low or "акб" in low:
            return self._go_tires()
        if "отч" in low:
            return self._go_daily_reports()
        if "реестр" in low:
            return self._go_fleet()
        if "ежедневник" in low or "месяц" in low:
            return self._go_daily()
        return self._go_control("plan")

    def _ask(self):
        if not self._info:
            self.refresh()
        question = self.question_edit.text()
        self.answer_label.setText(assistant.answer(self._info, question))
