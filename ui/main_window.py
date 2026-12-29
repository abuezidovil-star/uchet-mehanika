# -*- coding: utf-8 -*-
"""Главное окно: три-пять верхних вкладок по мере необходимости."""

import os

from PyQt5.QtCore import QSize, Qt, QTimer
from PyQt5.QtGui import QKeySequence
from PyQt5.QtWidgets import (
    QAction,
    QActionGroup,
    QApplication,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QTabWidget,
    QToolBar,
    QVBoxLayout,
    QWidget,
)

from core import autoload as core_autoload
from core import backup as core_backup
from core import db as core_db
from core import orgs as core_orgs
from core import paths as core_paths
from core import registry as core_registry
from core import theme as core_theme
from ui import icons, styles
from ui.admin_dialog import AdminDialog
from ui.embed_loaders import fleet_page_class, gsm_page_class, tires_page_class
from ui.page_appendix16 import Appendix16Page
from ui.page_appendices import AppendicesPage
from ui.page_assistant import AssistantPage
from ui.page_control import ControlPage
from ui.page_daily import DailyPage
from ui.page_parts import PartsMovementsTab, PartsStockTab
from ui.page_refuel import RefuelReconcilePage
from ui.page_report import ReportPage
from ui.page_sections import SectionsPage

TAB_LABELS = (
    "Главная",
    "Ежедневник",
    "Учёт",
    "ТО и контроль",
    "Склад",
    "Приложения",
)

TAB_ICONS = (
    "tab_home", "tab_gsm", "tab_fleet", "tab_control", "tab_tires", "tab_reports"
)


class UchetMainWindow(QMainWindow):
    def __init__(self):
        super(UchetMainWindow, self).__init__()
        self.conn = core_db.shared_connection()
        self._backup_scheduler = None
        self._backup_status_timer = None
        self.setObjectName("window")
        self.setWindowTitle(
            "Учёт механика — главная, ежедневник, учёт, ТО и контроль, склад, приложения"
        )
        icons.bind_window(self, "tab_fleet", 32)
        self.resize(1480, 900)
        self._build_tabs()
        self._build_menu()
        self._build_toolbar()
        self._build_statusbar()
        self._wire_shortcuts()
        self._restore_ui_state()
        self._update_status()
        restored_at = core_db.get_state(self.conn, "backup_restored_at")
        if restored_at:
            core_db.set_state(self.conn, "backup_restored_at", "")
            QTimer.singleShot(
                400,
                lambda: QMessageBox.information(
                    self,
                    "Резервная копия",
                    "База восстановлена из резервной копии (%s)."
                    % restored_at,
                ),
            )
        QTimer.singleShot(0, self._init_backup)

    def _build_menu(self):
        bar = self.menuBar()
        file_menu = bar.addMenu("Файл")
        self.act_inbox = QAction("Приём документов…", self)
        self.act_inbox.setShortcut(QKeySequence.Open)
        self.act_inbox.setToolTip(
            "Одно окно для всех файлов: программа сама разложит по разделам"
        )
        icons.bind(self.act_inbox, "load", 16)
        self.act_inbox.triggered.connect(self.open_inbox)
        file_menu.addAction(self.act_inbox)
        file_menu.addSeparator()
        self.act_akb = QAction("Карточка АКБ…", self)
        self.act_akb.triggered.connect(lambda: self.page_fleet.make_akb(self))
        file_menu.addAction(self.act_akb)
        file_menu.addSeparator()
        act_exit = QAction("Выход", self)
        act_exit.setShortcut(QKeySequence.Quit)
        act_exit.triggered.connect(self.close)
        file_menu.addAction(act_exit)

        settings_menu = bar.addMenu("Настройки")
        act_admin = QAction("Администрирование…", self)
        act_admin.triggered.connect(self.open_admin)
        icons.bind(act_admin, "admin", 16)
        settings_menu.addAction(act_admin)

        view_menu = bar.addMenu("Вид")
        self.theme_group = QActionGroup(self)
        for theme_name in styles.THEME_ORDER:
            theme = styles.THEMES[theme_name]
            action = QAction(theme.title, self, checkable=True)
            action.triggered.connect(lambda _checked, name=theme_name: self.set_theme(name))
            self.theme_group.addAction(action)
            view_menu.addAction(action)
        act_toggle = QAction("Переключить тему", self)
        act_toggle.setShortcut("Ctrl+T")
        act_toggle.triggered.connect(self.toggle_theme)
        view_menu.addAction(act_toggle)

        data_menu = bar.addMenu("Данные")
        data_menu.addAction(
            "Синхронизировать реестр с E:",
            self.load_registry_from_e,
        )
        data_menu.addSeparator()
        data_menu.addAction("Приложения регламента…", self.open_appendices)
        data_menu.addAction("Резервные копии…", self.open_backup)

        admin_menu = bar.addMenu("Админ")
        act_backup_settings = QAction("Резервное копирование…", self)
        act_backup_settings.triggered.connect(self.open_backup_settings)
        icons.bind(act_backup_settings, "admin", 16)
        admin_menu.addAction(act_backup_settings)
        act_backup_list = QAction("Резервные копии (список/восстановление)…", self)
        act_backup_list.triggered.connect(self.open_backup)
        admin_menu.addAction(act_backup_list)
        admin_menu.addSeparator()
        act_admin_menu = QAction("Администрирование (пароли, реквизиты)…", self)
        act_admin_menu.triggered.connect(self.open_admin)
        admin_menu.addAction(act_admin_menu)

        help_menu = bar.addMenu("Справка")
        act_about = QAction("О программе", self)
        act_about.triggered.connect(self._about)
        icons.bind(act_about, "help", 16)
        help_menu.addAction(act_about)

    def _build_toolbar(self):
        bar = QToolBar("Основное")
        bar.setObjectName("mainToolbar")
        bar.setMovable(False)
        bar.setFloatable(False)
        bar.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        bar.setIconSize(QSize(22, 22))
        self.addToolBar(bar)

        inbox_action = QAction("Приём документов", self)
        inbox_action.setToolTip(
            "Закинуть все документы в одно окно — программа разложит "
            "по разделам и проверит результат (Ctrl+O)"
        )
        inbox_action.triggered.connect(self.open_inbox)
        icons.bind(inbox_action, "load", 22, on_accent=True)
        bar.addAction(inbox_action)
        inbox_btn = bar.widgetForAction(inbox_action)
        if inbox_btn is not None:
            inbox_btn.setObjectName("toolbarAccent")

        self.search_field = QLineEdit()
        self.search_field.setObjectName("search")
        self.search_field.setPlaceholderText("Поиск (Ctrl+F)")
        self.search_field.setMinimumWidth(220)
        self.search_field.returnPressed.connect(self._apply_search)
        search_wrap = QWidget()
        search_layout = QHBoxLayout(search_wrap)
        search_layout.setContentsMargins(6, 0, 6, 0)
        search_layout.addWidget(self.search_field)
        bar.addWidget(search_wrap)

        refresh = QAction("Обновить всё", self)
        refresh.setToolTip("Перечитать данные на всех вкладках (F5)")
        refresh.triggered.connect(self.refresh_all)
        icons.bind(refresh, "refresh", 22)
        bar.addAction(refresh)

        from PyQt5.QtWidgets import QSizePolicy

        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        bar.addWidget(spacer)

        admin_action = QAction("Админ", self)
        admin_action.setToolTip(
            "Резервное копирование: папка, расписание, восстановление; "
            "пароли и реквизиты"
        )
        admin_action.triggered.connect(self.open_backup_settings)
        icons.bind(admin_action, "admin", 22)
        bar.addAction(admin_action)

        theme_action = QAction("Тема", self)
        theme_action.setToolTip("Светлая / тёмная тема без перезапуска")
        theme_action.triggered.connect(self.toggle_theme)
        icons.bind(theme_action, "theme", 22)
        bar.addAction(theme_action)

    def _build_tabs(self):
        GsmPage = gsm_page_class()
        TiresPage = tires_page_class()
        FleetPage = fleet_page_class()
        self.page_gsm = GsmPage()
        self.page_tires = TiresPage()
        self.page_fleet = FleetPage()
        self.page_report = ReportPage()
        self.page_daily = DailyPage()
        self.page_appendix16 = Appendix16Page()
        self.page_assistant = AssistantPage()
        self.page_refuel = RefuelReconcilePage()
        self.page_sections = SectionsPage()
        self.page_control = ControlPage()
        self.page_appendices = AppendicesPage()
        self.page_parts_stock = PartsStockTab()
        self.page_parts_movements = PartsMovementsTab()

        # Склад из старого блока «Учёт шин и АКБ» переносим на верхний уровень.
        self.page_stock = self.page_tires.warehouse_tab
        stock_index = self.page_tires.tabs.indexOf(self.page_stock)
        if stock_index >= 0:
            self.page_tires.tabs.removeTab(stock_index)
        self.page_stock.setParent(None)

        self.page_daily_tabs = QTabWidget()
        self.page_daily_tabs.setDocumentMode(False)
        self.page_daily_tabs.addTab(self.page_daily, "Ежедневник")
        self.page_daily_tabs.addTab(self.page_refuel, "Сверка с заправкой")

        self.page_account_tabs = QTabWidget()
        self.page_account_tabs.setDocumentMode(False)
        self.page_account_tabs.addTab(self.page_tires, "Шины и АКБ")
        self.page_account_tabs.addTab(self.page_fleet, "Техника и путевые листы")
        self.page_account_tabs.addTab(self.page_sections, "Участки")

        self.page_stock_wrap = QTabWidget()
        self.page_stock_wrap.setDocumentMode(False)
        self.page_stock_wrap.addTab(
            self.page_stock, "Шины/АКБ/инструмент"
        )
        self.page_stock_wrap.addTab(self.page_parts_stock, "Запчасти")
        self.page_stock_wrap.addTab(
            self.page_parts_movements, "Движения запчастей"
        )
        self.page_stock_wrap.currentChanged.connect(
            self._on_stock_tab_changed
        )
        # removeTab() скрывает виджет; после переноса на верхний уровень
        # его нужно явно показать, иначе вкладка «Склад» будет пустой.
        self.page_stock.show()

        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(False)
        for index, (label, page) in enumerate(
            (
                (TAB_LABELS[0], self.page_assistant),
                (TAB_LABELS[1], self.page_daily_tabs),
                (TAB_LABELS[2], self.page_account_tabs),
                (TAB_LABELS[3], self.page_control),
                (TAB_LABELS[4], self.page_stock_wrap),
                (TAB_LABELS[5], self.page_appendices),
            )
        ):
            self.tabs.addTab(page, label)
            icons.bind_tab(self.tabs, index, TAB_ICONS[index], 20)

        central = QWidget()
        central.setObjectName("page")
        layout = QVBoxLayout(central)
        layout.setContentsMargins(8, 6, 8, 6)
        layout.addWidget(self.tabs)
        self.setCentralWidget(central)
        self.tabs.currentChanged.connect(self._on_tab_changed)

    def _on_stock_tab_changed(self, index):
        page = self.page_stock_wrap.widget(index)
        reload = getattr(page, "reload", None)
        if callable(reload):
            reload()

    def _build_statusbar(self):
        bar = self.statusBar()
        self.status_main = QLabel("")
        self.status_theme = QLabel("")
        self.status_theme.setObjectName("muted")
        bar.addWidget(self.status_main, 1)
        bar.addPermanentWidget(self.status_theme)

    def _wire_shortcuts(self):
        for index in range(min(self.tabs.count(), 9)):
            action = QAction(self)
            action.setShortcut(QKeySequence("Ctrl+%d" % (index + 1)))
            action.triggered.connect(lambda _checked=False, i=index: self.tabs.setCurrentIndex(i))
            self.addAction(action)
        find_action = QAction(self)
        find_action.setShortcut(QKeySequence.Find)
        find_action.triggered.connect(self._focus_search)
        self.addAction(find_action)
        refresh_action = QAction(self)
        refresh_action.setShortcut(QKeySequence.Refresh)
        refresh_action.triggered.connect(self.refresh_all)
        self.addAction(refresh_action)
        admin_action = QAction(self)
        admin_action.setShortcut("Ctrl+E")
        admin_action.triggered.connect(self.open_admin)
        self.addAction(admin_action)
        data_action = QAction(self)
        data_action.setShortcut("Ctrl+D")
        data_action.triggered.connect(self._focus_data_menu)
        self.addAction(data_action)

    def _focus_data_menu(self):
        self.tabs.setCurrentWidget(self.page_account_tabs)
        self.page_account_tabs.setCurrentWidget(self.page_fleet)
        self.page_fleet.tabs.setCurrentWidget(self.page_fleet.putevye)

    def _focus_search(self):
        self.search_field.setFocus()
        self.search_field.selectAll()

    def _apply_search(self):
        text = self.search_field.text().strip()
        current = self.tabs.currentWidget()
        if current is self.page_daily_tabs:
            page = self.page_daily_tabs.currentWidget()
            if page is self.page_report:
                self.page_report.append_log("Поиск: %s" % text)
            elif hasattr(page, "focus_search"):
                page.focus_search(text)
        elif current is self.page_account_tabs:
            page = self.page_account_tabs.currentWidget()
            if hasattr(page, "focus_search"):
                page.focus_search(text)
        elif current is self.page_control:
            page = self.page_control.tabs.currentWidget()
            if hasattr(page, "focus_search"):
                page.focus_search(text)
        elif current is self.page_stock_wrap:
            page = self.page_stock_wrap.currentWidget()
            if page is self.page_stock:
                search = getattr(self.page_stock, "search", None)
                if search is not None:
                    search.setText(text)
                    search.setFocus()
            elif hasattr(page, "focus_search"):
                page.focus_search(text)

    def _on_tab_changed(self, index):
        core_theme.set_setting(self.conn, "last_main_tab", str(index))
        self._refresh_active()
        self._update_status()

    def _refresh_active(self):
        current = self.tabs.currentWidget()
        if current is self.page_daily_tabs:
            page = self.page_daily_tabs.currentWidget()
        elif current is self.page_account_tabs:
            page = self.page_account_tabs.currentWidget()
        elif current is self.page_control:
            self.page_control.refresh()
            return
        elif current is self.page_stock_wrap:
            for page in (
                self.page_stock,
                self.page_parts_stock,
                self.page_parts_movements,
            ):
                reload = getattr(page, "reload", None)
                if callable(reload):
                    reload()
            return
        elif current is self.page_appendices:
            self.page_appendices.refresh()
            return
        else:
            page = self.page_assistant
        refresh = getattr(page, "refresh", None)
        if callable(refresh):
            refresh()

    def _restore_ui_state(self):
        theme_name = core_theme.get_theme(self.conn)
        self.set_theme(theme_name)
        # При открытии приложения всегда показываем «Главную» — рабочий
        # стол с тем, что нужно сделать.
        self.tabs.setCurrentIndex(0)

    def set_theme(self, name):
        styles.apply_theme(QApplication.instance(), name)
        core_theme.set_theme(self.conn, name)
        self._sync_theme_actions()
        self._refresh_theme_pages()
        self._update_status()

    def toggle_theme(self):
        name = core_theme.toggle_theme(self.conn)
        styles.apply_theme(QApplication.instance(), name)
        self._sync_theme_actions()
        self._refresh_theme_pages()
        self._update_status()

    def _refresh_theme_pages(self):
        page = getattr(self, "page_daily", None)
        refresh = getattr(page, "refresh_theme", None)
        if callable(refresh):
            refresh()

    def _sync_theme_actions(self):
        theme = styles.current_theme()
        for action in self.theme_group.actions():
            action.setChecked(action.text() == theme.title)

    def _update_status(self):
        theme = styles.current_theme()
        self.status_theme.setText(theme.title)
        db_path = core_db.db_path()
        org = core_orgs.organization_name(self.conn)
        backup_line = ""
        try:
            status = core_backup.backup_status(conn=self.conn)
            if not status["config"].get("configured"):
                backup_line = "    Резервная копия: не настроена"
            else:
                last = status.get("last_auto") or status.get("last_daily")
                if last is None:
                    backup_line = "    Резервная копия: ещё не создана"
                else:
                    backup_line = "    Резервная копия: %s" % last.strftime("%d.%m %H:%M")
        except Exception:
            backup_line = ""
        self.status_main.setText(
            "База: %s    Организация: %s%s"
            % (db_path, org, backup_line)
        )

    def load_registry_from_e(self):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        info = None
        error = None
        try:
            info = core_registry.sync_registry(self.conn)
        except Exception as exc:  # noqa: BLE001
            error = str(exc)
        finally:
            QApplication.restoreOverrideCursor()
        if error is not None:
            QMessageBox.critical(self, "Реестр с E:", error)
            return
        self.refresh_all()
        QMessageBox.information(
            self,
            "Реестр с E:",
            "Машин: %d\nВодителей: %d\nСвязок водитель — машина: %d\n\n"
            "Файл Приложения № 16: %s"
            % (
                info.get("vehicles", 0),
                info.get("drivers", 0),
                info.get("links", 0),
                os.path.basename(info.get("appendix_file", "")),
            ),
        )

    def open_inbox(self):
        from ui.page_inbox import InboxDialog

        InboxDialog(self.conn, self).exec_()
        self.refresh_all()

    def open_backup(self):
        from ui.page_backup import BackupDialog

        BackupDialog(self.conn, self).exec_()
        self._restart_backup_scheduler()
        self.refresh_all()

    def open_appendices(self):
        self.tabs.setCurrentWidget(self.page_appendices)

    def open_backup_settings(self):
        from ui.backup_settings import BackupSettingsDialog

        dialog = BackupSettingsDialog(self.conn, self)
        dialog.exec_()
        self._restart_backup_scheduler()
        self._update_status()

    def _init_backup(self):
        """Первичная настройка папки копий и запуск расписания."""
        try:
            if os.environ.get("UCHET_BACKUP_SKIP_SETUP") == "1":
                config = core_backup.read_config(conn=self.conn)
                if config.get("configured"):
                    self._start_backup_scheduler()
                return
            config = core_backup.read_config(conn=self.conn)
            if not config.get("configured"):
                from ui.backup_settings import BackupSetupDialog

                dialog = BackupSetupDialog(self.conn, self)
                if not dialog.exec_():
                    QTimer.singleShot(0, self.close)
                    return
            self._start_backup_scheduler()
            self._update_status()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(
                self,
                "Резервное копирование",
                "Не удалось запустить резервное копирование: %s" % exc,
            )

    def _start_backup_scheduler(self):
        self._stop_backup_scheduler()
        self._backup_scheduler = core_backup.BackupScheduler(
            source_path=core_db.db_path()
        )
        self._backup_scheduler.start()
        if self._backup_status_timer is None:
            self._backup_status_timer = QTimer(self)
            self._backup_status_timer.timeout.connect(self._update_status)
        self._backup_status_timer.start(60000)

    def _stop_backup_scheduler(self):
        if self._backup_scheduler is not None:
            self._backup_scheduler.stop()
            self._backup_scheduler = None
        if self._backup_status_timer is not None:
            self._backup_status_timer.stop()

    def _restart_backup_scheduler(self):
        if os.environ.get("UCHET_BACKUP_SKIP_SETUP") == "1":
            if not core_backup.read_config(conn=self.conn).get("configured"):
                return
        self._start_backup_scheduler()
        self._update_status()

    def load_document(self):
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Загрузить документ",
            "",
            "Excel (*.xlsx *.xlsm *.xls *.xlsb);;Все файлы (*.*)",
        )
        if not path:
            return
        try:
            summary = core_autoload.detect_and_import(self.conn, path)
        except Exception as exc:
            QMessageBox.critical(self, "Загрузить документ", str(exc))
            return
        QMessageBox.information(self, "Загрузить документ", summary.as_text())
        last = core_db.get_state(self.conn, core_autoload.LAST_DAILY_FILE_KEY)
        if last and os.path.isfile(last):
            self.page_report.set_source_file(last)
        self.refresh_all()

    def refresh_all(self):
        for page in (
            self.page_gsm,
            self.page_tires,
            self.page_fleet,
            self.page_report,
            self.page_daily,
            self.page_appendix16,
            self.page_refuel,
            self.page_assistant,
            self.page_sections,
            self.page_control,
            self.page_appendices,
        ):
            refresh = getattr(page, "refresh", None)
            if callable(refresh):
                refresh()
        for page in (
            self.page_stock,
            self.page_parts_stock,
            self.page_parts_movements,
        ):
            reload = getattr(page, "reload", None)
            if callable(reload):
                reload()
        self._update_status()

    def open_admin(self):
        if AdminDialog(self.conn, self).exec_():
            self._update_status()

    def _about(self):
        QMessageBox.about(
            self,
            "О программе",
            "Учёт механика: ежедневник, учёт, ТО и контроль, склад, "
            "главная.\n"
            "Офлайн-приложение PyQt5, единая база data/uchet.db.",
        )

    def closeEvent(self, event):
        self._stop_backup_scheduler()
        geom = self.saveGeometry().toHex().data().decode("ascii")
        state = self.saveState().toHex().data().decode("ascii")
        core_theme.set_setting(self.conn, "window_geometry", geom)
        core_theme.set_setting(self.conn, "window_state", state)
        super(UchetMainWindow, self).closeEvent(event)
