"""Главное окно приложения."""

from __future__ import annotations

from PyQt5.QtWidgets import QAction, QMainWindow, QMessageBox, QTabWidget

from app import __version__
from app.paths import db_path
from app.ui.reports_tab import ReportsTab
from app.ui.vehicles_tab import VehiclesTab
from app.ui.warehouse_tab import WarehouseTab


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"Учёт шин и АКБ — v{__version__}")
        self.resize(1200, 800)

        self.tabs = QTabWidget()
        self.vehicles_tab = VehiclesTab()
        self.warehouse_tab = WarehouseTab()
        self.reports_tab = ReportsTab()

        self.tabs.addTab(self.vehicles_tab, "Автомобили")
        self.tabs.addTab(self.warehouse_tab, "Склад")
        self.tabs.addTab(self.reports_tab, "Отчёты")
        self.setCentralWidget(self.tabs)
        self.tabs.currentChanged.connect(self._on_tab_changed)

        about = QAction("О программе", self)
        about.triggered.connect(self._about)
        menu = self.menuBar().addMenu("Справка")
        menu.addAction(about)

        self.statusBar().showMessage(f"База данных: {db_path()}")

    def _on_tab_changed(self, index: int) -> None:
        widget = self.tabs.widget(index)
        if hasattr(widget, "reload"):
            try:
                widget.reload()
            except Exception:
                pass
        if hasattr(widget, "_load_vehicles"):
            try:
                widget._load_vehicles()
            except Exception:
                pass

    def _about(self) -> None:
        QMessageBox.about(
            self,
            "О программе",
            f"Учёт шин, АКБ и инструмента автотранспорта\n"
            f"Версия {__version__}\n\n"
            "Автомобили · Склад (акты и размещение) · ежедневник.\n"
            "Локальная офлайн-программа на Python / PyQt5 / SQLite.\n"
            "Поддерживаются Windows 7, 8, 10, 11.\n"
            "Данные хранятся в файле data.db рядом с программой.\n\n"
            'филиал "Северо-Кавказский" АО "Оборонэнерго"',
        )
