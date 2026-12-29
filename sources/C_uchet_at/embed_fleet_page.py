# -*- coding: utf-8 -*-
"""Тонкая обёртка: восемь вкладок C для главного окна объединённого приложения."""

from __future__ import annotations

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QLabel,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from fleet.backup import create_backup, latest_backup, maybe_weekly_backup
from fleet.db import init_db, list_tehnika
from fleet.loader import LoaderError, load_putevye, load_tehnika, load_voditeli
from fleet.reports import ensure_templates, export_akb, export_passport, uaz_vehicles
from fleet.validators import run_all_checks
from ui.tab_putevye import PutevyeTab
from ui.tab_tehnika import TehnikaTab
from ui.tab_voditeli import VoditeliTab

from core.fleet_sync import sync_fleet_waybills

TAB_TITLES = (
    "Техника",
    "Водители",
    "Путевые листы",
)


def _choose_vehicle(parent, title, vehicles):
    if not vehicles:
        tell(parent, title, "В справочнике нет подходящей техники.", "warn")
        return None
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(420)
    layout = QVBoxLayout(dialog)
    layout.addWidget(QLabel("Выберите машину"))
    combo = QComboBox()
    for item in vehicles:
        combo.addItem("%s · %s" % (item["gosnomer"], item["model"] or ""), item["id"])
    layout.addWidget(combo)
    buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    buttons.button(QDialogButtonBox.Ok).setText("Собрать")
    buttons.button(QDialogButtonBox.Cancel).setText("Отмена")
    buttons.accepted.connect(dialog.accept)
    buttons.rejected.connect(dialog.reject)
    layout.addWidget(buttons)
    if dialog.exec_() != QDialog.Accepted:
        return None
    chosen = combo.currentData()
    for item in vehicles:
        if item["id"] == chosen:
            return item
    return None


class FleetPage(QWidget):
    TAB_TITLES = TAB_TITLES

    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = init_db()
        sync_fleet_waybills(self.conn)
        ensure_templates()
        self.extra_issues = []
        self.issues = run_all_checks(self.conn)
        self.backup_note = self._run_backup()
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(False)
        self.tabs.setUsesScrollButtons(True)
        self.tabs.tabBar().setExpanding(False)
        self.tabs.tabBar().setElideMode(Qt.ElideNone)
        self.tehnika = TehnikaTab(self)
        self.voditeli = VoditeliTab(self)
        self.putevye = PutevyeTab(self)
        pages = (
            self.tehnika,
            self.voditeli,
            self.putevye,
        )
        for title, page in zip(TAB_TITLES, pages):
            self.tabs.addTab(page, title)
        layout.addWidget(self.tabs)
        self.tabs.currentChanged.connect(self._on_tab)

    def _run_backup(self):
        try:
            path = maybe_weekly_backup()
        except Exception as exc:
            return "Резервная копия не создана: %s" % exc
        if path is not None:
            return "Резервная копия: %s" % path.name
        latest = latest_backup()
        if latest is not None:
            return "Резервная копия актуальна: %s" % latest.name
        return "Резервная копия ещё не создавалась"

    def recheck(self):
        self.issues = run_all_checks(self.conn) + list(self.extra_issues)
        self.issues.sort(key=lambda item: (item.check, item.row, item.reason))

    def refresh_all(self):
        self.refresh()

    def _on_tab(self, index):
        widget = self.tabs.widget(index)
        refresh = getattr(widget, "refresh", None)
        if callable(refresh):
            refresh()

    def refresh(self):
        sync_fleet_waybills(self.conn)
        for index in range(self.tabs.count()):
            widget = self.tabs.widget(index)
            refresh = getattr(widget, "refresh", None)
            if callable(refresh):
                refresh()
        self.recheck()

    def status_line(self):
        return self.backup_note

    def import_tehnika_folder(self, parent):
        return self._run_loader(load_tehnika, parent, "Справочник техники")

    def import_voditeli_folder(self, parent):
        return self._run_loader(load_voditeli, parent, "Справочник водителей")

    def import_putevye_folder(self, parent):
        return self._run_loader(load_putevye, parent, "Путевые листы")

    def _run_loader(self, func, parent, title):
        try:
            result = func(self.conn)
        except LoaderError as exc:
            from ui.common import tell

            tell(parent, title, str(exc), "error")
            return False
        from ui.common import tell

        tell(parent, title, result.summary(), "info")
        self.refresh()
        return True

    def make_passport(self, parent):
        vehicle = _choose_vehicle(parent, "Паспорт техники", list_tehnika(self.conn))
        if vehicle is None:
            return
        from ui.common import tell

        try:
            path = export_passport(self.conn, vehicle["id"])
        except Exception as exc:
            tell(parent, "Паспорт техники", str(exc), "error")
            return
        tell(parent, "Паспорт техники", "Файл сохранён: %s" % path, "info")

    def make_akb(self, parent):
        from ui.common import tell

        vehicles = uaz_vehicles(self.conn)
        vehicle = _choose_vehicle(parent, "Карточка АКБ", vehicles)
        if vehicle is None:
            return
        try:
            path = export_akb(self.conn, vehicle["id"])
        except Exception as exc:
            tell(parent, "Карточка АКБ", str(exc), "error")
            return
        tell(parent, "Карточка АКБ", "Файл сохранён: %s" % path, "info")

    def backup_now(self, parent):
        from ui.common import tell

        try:
            path = create_backup()
        except Exception as exc:
            tell(parent, "Резервная копия", str(exc), "error")
            return
        self.backup_note = "Резервная копия: %s" % path.name
        tell(parent, "Резервная копия", "Сохранено: %s" % path, "info")

    def focus_search(self, text):
        self.tabs.setCurrentWidget(self.tehnika)
        field = getattr(self.tehnika, "search", None)
        if field is not None:
            field.setText(text)
            field.setFocus()
