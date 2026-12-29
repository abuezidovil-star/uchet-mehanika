"""Главное окно: меню «Данные» и восемь вкладок сверху."""

from __future__ import annotations

from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor, QFont, QIcon, QPainter, QPixmap
from PyQt5.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QLabel,
    QMainWindow,
    QTabWidget,
    QVBoxLayout,
)

from fleet.backup import create_backup, latest_backup, maybe_weekly_backup
from fleet.db import (
    clear_database,
    init_db,
    list_tehnika,
    load_settings,
    max_daily_km,
    organization_name,
    save_settings,
)
from fleet.loader import ensure_example_files
from fleet.reports import ensure_templates, export_akb, export_passport, uaz_vehicles
from fleet.validators import run_all_checks
from ui.common import APP_STYLE, ask_double, ask_text, confirm, tell
from ui.tab_dashboard import DashboardTab
from ui.tab_forma6 import Forma6Tab
from ui.tab_gsm import GsmTab
from ui.tab_proverka import ProverkaTab
from ui.tab_putevye import PutevyeTab
from ui.tab_svodnaya import SvodnayaTab
from ui.tab_tehnika import TehnikaTab
from ui.tab_voditeli import VoditeliTab


TAB_TITLES = (
    "Рабочий стол",
    "Техника",
    "Водители",
    "Дневной журнал",
    "Сводная ведомость",
    "Форма 6",
    "Путевые листы",
    "Проверка данных",
)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.conn = init_db()
        ensure_templates()
        ensure_example_files()
        self.extra_issues: list = []
        self.issues = run_all_checks(self.conn)
        self.backup_note = self._run_backup()
        self.setWindowTitle("Учёт техники, ГСМ и путевых листов")
        self.setWindowIcon(_icon())
        self.resize(1280, 820)
        self.setMinimumSize(1100, 700)
        self.setStyleSheet(APP_STYLE)
        self._build_menu()
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(False)
        self.tabs.setUsesScrollButtons(True)
        self.tabs.tabBar().setExpanding(False)
        self.tabs.tabBar().setElideMode(Qt.ElideNone)
        self.dashboard = DashboardTab(self)
        self.tehnika = TehnikaTab(self)
        self.voditeli = VoditeliTab(self)
        self.gsm = GsmTab(self)
        self.svodnaya = SvodnayaTab(self)
        self.forma6 = Forma6Tab(self)
        self.putevye = PutevyeTab(self)
        self.proverka = ProverkaTab(self)
        pages = (
            self.dashboard,
            self.tehnika,
            self.voditeli,
            self.gsm,
            self.svodnaya,
            self.forma6,
            self.putevye,
            self.proverka,
        )
        for title, page in zip(TAB_TITLES, pages):
            self.tabs.addTab(page, title)
        self.setCentralWidget(self.tabs)
        self.tabs.currentChanged.connect(self._on_tab)
        self._update_status()

    def recheck(self) -> None:
        self.issues = run_all_checks(self.conn) + list(self.extra_issues)
        self.issues.sort(key=lambda item: (item.check, item.row, item.reason))
        self.dashboard.refresh()
        self.proverka.refresh()
        self._update_status()

    def refresh_all(self) -> None:
        for index in range(self.tabs.count()):
            widget = self.tabs.widget(index)
            refresh = getattr(widget, "refresh", None)
            if callable(refresh):
                refresh()
        self._update_status()

    def _on_tab(self, index: int) -> None:
        widget = self.tabs.widget(index)
        refresh = getattr(widget, "refresh", None)
        if callable(refresh):
            refresh()

    def _build_menu(self) -> None:
        data_menu = self.menuBar().addMenu("Данные")
        data_menu.addAction("Очистить базу", self.clear_db)
        data_menu.addAction("Организация…", self.edit_org)
        data_menu.addAction("Порог пробега…", self.edit_limit)
        data_menu.addAction("Папка резервных копий…", self.choose_backup_dir)
        data_menu.addAction("Создать резервную копию", self.backup_now)
        docs_menu = self.menuBar().addMenu("Документы")
        docs_menu.addAction("Паспорт техники…", self.make_passport)
        docs_menu.addAction("Карточка АКБ…", self.make_akb)

    def _update_status(self) -> None:
        org = organization_name()
        limit = max_daily_km()
        count = len(self.issues)
        self.statusBar().showMessage(
            f"База: data/fleet.db    Организация: {org}    "
            f"Порог пробега: {limit:.0f} км    Ошибок: {count}    {self.backup_note}"
        )

    def _run_backup(self) -> str:
        try:
            path = maybe_weekly_backup()
        except Exception as exc:
            return f"Резервная копия не создана: {exc}"
        if path is not None:
            return f"Резервная копия: {path.name}"
        latest = latest_backup()
        if latest is not None:
            return f"Резервная копия актуальна: {latest.name}"
        return "Резервная копия ещё не создавалась"

    def clear_db(self) -> None:
        if not confirm(
            self,
            "Очистить базу",
            "Удалить технику, водителей, путевые листы и журнал ГСМ? Файл базы останется пустым.",
            "Очистить",
        ):
            return
        clear_database(self.conn)
        self.extra_issues = []
        self.issues = run_all_checks(self.conn)
        self.svodnaya._ready = False
        self.refresh_all()

    def edit_org(self) -> None:
        value = ask_text(self, "Организация", "Название для подстановки {{ORG}}", organization_name())
        if not value:
            return
        settings = load_settings()
        settings["org"] = value
        save_settings(settings)
        self._update_status()

    def edit_limit(self) -> None:
        value = ask_double(
            self,
            "Порог пробега",
            "Максимальный пробег за день, км. Проверка 13 сравнивает с этим порогом.",
            max_daily_km(),
        )
        if value is None:
            return
        settings = load_settings()
        settings["max_daily_km"] = value
        save_settings(settings)
        self.recheck()

    def choose_backup_dir(self) -> None:
        from PyQt5.QtWidgets import QFileDialog

        path = QFileDialog.getExistingDirectory(self, "Папка резервных копий")
        if not path:
            return
        settings = load_settings()
        settings["backup_dir"] = path
        save_settings(settings)
        self.backup_note = f"Папка копий: {path}"
        self._update_status()

    def backup_now(self) -> None:
        try:
            path = create_backup()
        except Exception as exc:
            tell(self, "Резервная копия", str(exc), "error")
            return
        self.backup_note = f"Резервная копия: {path.name}"
        self._update_status()
        tell(self, "Резервная копия", f"Сохранено: {path}", "info")

    def make_passport(self) -> None:
        vehicle = _choose_vehicle(self, "Паспорт техники", list_tehnika(self.conn))
        if vehicle is None:
            return
        try:
            path = export_passport(self.conn, vehicle["id"])
        except Exception as exc:
            tell(self, "Паспорт техники", str(exc), "error")
            return
        tell(self, "Паспорт техники", f"Файл сохранён: {path}", "info")

    def make_akb(self) -> None:
        vehicles = uaz_vehicles(self.conn)
        vehicle = _choose_vehicle(self, "Карточка АКБ", vehicles)
        if vehicle is None:
            return
        try:
            path = export_akb(self.conn, vehicle["id"])
        except Exception as exc:
            tell(self, "Карточка АКБ", str(exc), "error")
            return
        tell(self, "Карточка АКБ", f"Файл сохранён: {path}", "info")


def _choose_vehicle(parent, title: str, vehicles: list[dict]):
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
        combo.addItem(f"{item['gosnomer']} · {item['model'] or ''}", item["id"])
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
    return next(item for item in vehicles if item["id"] == chosen)


def _icon() -> QIcon:
    pixmap = QPixmap(64, 64)
    pixmap.fill(Qt.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setBrush(QColor("#1b5e45"))
    painter.setPen(Qt.NoPen)
    painter.drawRoundedRect(0, 0, 64, 64, 14, 14)
    painter.setPen(QColor("white"))
    painter.setFont(QFont("DejaVu Sans", 28, QFont.Bold))
    painter.drawText(pixmap.rect(), Qt.AlignCenter, "У")
    painter.end()
    return QIcon(pixmap)
