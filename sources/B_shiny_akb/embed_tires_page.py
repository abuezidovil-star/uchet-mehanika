# -*- coding: utf-8 -*-
"""Тонкая обёртка: все вкладки B для главного окна объединённого приложения."""

from __future__ import annotations

from PyQt5.QtWidgets import QTabWidget, QVBoxLayout, QWidget

from core import db as core_db
from core.fleet_sync import sync_tire_odometer_readings

from app.ui.batteries_tab import BatteriesTab
from app.ui.changeover_tab import ChangeoverTab
from app.ui.reports_tab import ReportsTab
from app.ui.tires_tab import TiresTab
from app.ui.vehicles_tab import VehiclesTab
from app.ui.warehouse_tab import WarehouseTab


class TiresPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        sync_tire_odometer_readings(core_db.shared_connection())
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.tabs = QTabWidget()
        self.vehicles_tab = VehiclesTab()
        self.warehouse_tab = WarehouseTab()
        self.reports_tab = ReportsTab()
        self.tires_tab = TiresTab()
        self.batteries_tab = BatteriesTab()
        self.changeover_tab = ChangeoverTab()
        titles = (
            ("Автомобили", self.vehicles_tab),
            ("Склад", self.warehouse_tab),
            ("Шины", self.tires_tab),
            ("АКБ", self.batteries_tab),
            ("Переобувка", self.changeover_tab),
            ("Отчёты", self.reports_tab),
        )
        for title, widget in titles:
            self.tabs.addTab(widget, title)
        layout.addWidget(self.tabs)
        self.tabs.currentChanged.connect(self._on_tab_changed)

    def _on_tab_changed(self, index):
        widget = self.tabs.widget(index)
        if hasattr(widget, "reload"):
            try:
                widget.reload()
            except Exception:
                pass

    def refresh(self):
        sync_tire_odometer_readings(core_db.shared_connection())
        for index in range(self.tabs.count()):
            widget = self.tabs.widget(index)
            reload = getattr(widget, "reload", None)
            if callable(reload):
                try:
                    reload()
                except Exception:
                    pass
            load_vehicles = getattr(widget, "_load_vehicles", None)
            if callable(load_vehicles):
                try:
                    load_vehicles()
                except Exception:
                    pass

    def focus_search(self, text):
        self.tabs.setCurrentWidget(self.vehicles_tab)
        search = getattr(self.vehicles_tab, "search_edit", None)
        if search is not None:
            search.setText(text)
            search.setFocus()
