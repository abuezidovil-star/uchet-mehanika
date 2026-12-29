"""Единые QSS-стили приложения: светлая и тёмная темы.

Оформление — развитие стиля ``sources/C_uchet_at/ui/common.py``: спокойная
«бумажная» светлая тема с тёмно-зелёным акцентом и её тёмный вариант.

Что важно помнить при правках:

* целевая платформа — Windows 7, Python 3.8, PyQt5 5.15.2;
* никаких внешних файлов и сетевых запросов: мелкие глифы (галочки,
  стрелки) рисуются кодом и кешируются во временный каталог, потому что
  QSS умеет брать картинки только из файла или ресурса;
* шрифт выбирается из установленных, ``DejaVu Sans`` не хардкодим.

Типовое использование::

    from ui import styles

    styles.enable_high_dpi()          # до создания QApplication
    app = QApplication(sys.argv)
    styles.apply_theme(app, "light")  # тему можно менять на ходу
"""

import atexit
import os
import shutil
import string
import tempfile

from PyQt5.QtCore import QCoreApplication, QObject, Qt, pyqtSignal
from PyQt5.QtGui import QColor, QFont, QFontDatabase, QPalette
from PyQt5.QtWidgets import QStyleFactory

__all__ = [
    "LIGHT",
    "DARK",
    "THEMES",
    "DEFAULT_THEME",
    "Theme",
    "apply_theme",
    "build_stylesheet",
    "current_theme",
    "current_theme_name",
    "enable_high_dpi",
    "log_font",
    "notifier",
    "preferred_font",
    "repolish",
    "set_variant",
    "toggle_theme",
]


# ---------------------------------------------------------------------------
# Палитры
# ---------------------------------------------------------------------------
# Базовые цвета заданы заказчиком, производные подобраны так, чтобы
# оставаться в той же «бумажно-зелёной» гамме и одинаково читаться в обеих
# темах: у каждой сущности есть обычное, hover-, pressed- и disabled-состояние.

LIGHT_TOKENS = {
    # --- база ---------------------------------------------------------
    "bg": "#f3eee4",
    "surface": "#fffdf8",
    "surface_alt": "#f7f3eb",
    "accent": "#1b5e45",
    "text": "#1d2420",
    "border": "#e4dccb",
    "row_alt": "#f6f1e6",
    # --- акцент и производные ----------------------------------------
    "accent_light": "#22704f",
    "accent_hover": "#17523c",
    "accent_pressed": "#103b2b",
    "accent_edge": "#164e39",
    "accent_soft": "#dceae2",
    "accent_soft_edge": "#b7d4c4",
    "accent_title": "#143d2e",
    "on_accent": "#ffffff",
    # --- текст --------------------------------------------------------
    "muted": "#5c564c",
    "disabled_text": "#a39c8e",
    "disabled_bg": "#f1ece1",
    # --- поверхности и состояния --------------------------------------
    "hover": "#eae2d3",
    "surface_hover": "#f6f1e6",
    "surface_pressed": "#ece4d4",
    "surface_top": "#fffefb",
    # --- поля ввода ---------------------------------------------------
    "field_bg": "#ffffff",
    "field_border": "#d7cdb8",
    "field_focus_bg": "#ffffff",
    # --- таблицы ------------------------------------------------------
    "header_bg": "#1b5e45",
    "header_top": "#22704f",
    "header_hover": "#256b52",
    "header_text": "#f6fbf8",
    "header_sep": "#2f7e60",
    "grid": "#ece5d6",
    "sel_bg": "#d9ebe1",
    "sel_text": "#143d2e",
    "sel_inactive_bg": "#eae5d8",
    # --- вкладки ------------------------------------------------------
    "tab_bg": "#e9e2d4",
    "tab_text": "#4a4438",
    "tab_hover": "#ddd4c2",
    # --- панели окна --------------------------------------------------
    "toolbar_bg": "#fffdf8",
    "toolbar_top": "#fffefb",
    "statusbar_bg": "#143d2e",
    "statusbar_text": "#e9f2ec",
    "statusbar_muted": "#a9c6b7",
    "menubar_bg": "#143d2e",
    "menubar_text": "#f3f8f5",
    "menubar_hover": "#1b5e45",
    # --- служебное ----------------------------------------------------
    "track": "#e8e0d0",
    "scroll": "#cfc4b0",
    "scroll_hover": "#b19f80",
    "splitter": "#e0d7c4",
    "danger": "#9e3a33",
    "danger_top": "#ae453c",
    "danger_hover": "#8b302a",
    "danger_pressed": "#762722",
    "danger_edge": "#7d2923",
    "danger_text": "#8d2f2f",
    "warn_bg": "#fff8ec",
    "warn_edge": "#e2c48a",
    "warn_text": "#8a5a12",
    "ok_bg": "#f3faf6",
    "ok_edge": "#b7d4c4",
    "ok_text": "#1b5e45",
    "tooltip_bg": "#1f2d27",
    "tooltip_text": "#eef5f0",
    "tooltip_edge": "#143d2e",
    # --- иконки -------------------------------------------------------
    # Чуть светлее текста: тогда акцентные детали внутри глифа читаются.
    "icon": "#4c5854",
    "icon_on_dark": "#e9f2ec",
    "icon_disabled": "#a39c8e",
}

DARK_TOKENS = {
    # --- база ---------------------------------------------------------
    "bg": "#1e1e1e",
    "surface": "#252526",
    "surface_alt": "#212122",
    "accent": "#4caf50",
    "text": "#e5e7eb",
    "border": "#3c3c3c",
    "row_alt": "#2d2d2d",
    # --- акцент и производные ----------------------------------------
    "accent_light": "#5cbb60",
    "accent_hover": "#5fc064",
    "accent_pressed": "#3d9142",
    "accent_edge": "#3f9c44",
    "accent_soft": "#2c3f32",
    "accent_soft_edge": "#3f6349",
    "accent_title": "#82d38c",
    "on_accent": "#10240f",
    # --- текст --------------------------------------------------------
    "muted": "#9aa3a0",
    "disabled_text": "#6c706e",
    "disabled_bg": "#2a2a2b",
    # --- поверхности и состояния --------------------------------------
    "hover": "#2f2f31",
    "surface_hover": "#303032",
    "surface_pressed": "#28282a",
    "surface_top": "#2b2b2d",
    # --- поля ввода ---------------------------------------------------
    "field_bg": "#2c2c2e",
    "field_border": "#4a4a4c",
    "field_focus_bg": "#303033",
    # --- таблицы ------------------------------------------------------
    "header_bg": "#2f5c3a",
    "header_top": "#376b44",
    "header_hover": "#3a7048",
    "header_text": "#e9f5ec",
    "header_sep": "#437a51",
    "grid": "#343436",
    "sel_bg": "#31513c",
    "sel_text": "#eaf7ee",
    "sel_inactive_bg": "#333335",
    # --- вкладки ------------------------------------------------------
    "tab_bg": "#2a2a2b",
    "tab_text": "#b9c2bd",
    "tab_hover": "#333335",
    # --- панели окна --------------------------------------------------
    "toolbar_bg": "#252526",
    "toolbar_top": "#2a2a2b",
    "statusbar_bg": "#274434",
    "statusbar_text": "#dbeae0",
    "statusbar_muted": "#93b09e",
    "menubar_bg": "#252526",
    "menubar_text": "#e5e7eb",
    "menubar_hover": "#2c3f32",
    # --- служебное ----------------------------------------------------
    "track": "#2f2f31",
    "scroll": "#4a4a4c",
    "scroll_hover": "#5f5f62",
    "splitter": "#3c3c3c",
    "danger": "#a94b44",
    "danger_top": "#b9554d",
    "danger_hover": "#bd564e",
    "danger_pressed": "#8f3e38",
    "danger_edge": "#8f3e38",
    "danger_text": "#ef9a93",
    "warn_bg": "#332a1b",
    "warn_edge": "#6b5327",
    "warn_text": "#e0b56b",
    "ok_bg": "#1f2f25",
    "ok_edge": "#33553d",
    "ok_text": "#82d38c",
    "tooltip_bg": "#3a3b3d",
    "tooltip_text": "#eef1ef",
    "tooltip_edge": "#4f5052",
    # --- иконки -------------------------------------------------------
    "icon": "#d6ded9",
    "icon_on_dark": "#e9f2ec",
    "icon_disabled": "#6c706e",
}

# Панель лога «Ход работы» тёмная в обеих темах — так её проще читать
# при длинных выгрузках и она одинаково выглядит на любой теме.
LOG_TOKENS = {
    "log_bg": "#161a18",
    "log_text": "#d7e4dc",
    "log_edge": "#2c3531",
    "log_sel_bg": "#2f5c3a",
    "log_muted": "#8b9a92",
    "log_ok": "#8fd6a5",
    "log_warn": "#e0b56b",
    "log_error": "#e8897b",
}


class Theme(object):
    """Набор цветов одной темы."""

    def __init__(self, name, title, dark, tokens):
        self.name = name
        self.title = title
        self.dark = bool(dark)
        self.tokens = dict(LOG_TOKENS)
        self.tokens.update(tokens)

    def __getitem__(self, key):
        return self.tokens[key]

    def get(self, key, default=None):
        return self.tokens.get(key, default)

    def color(self, key):
        return QColor(self.tokens[key])


LIGHT = Theme("light", "Светлая тема", False, LIGHT_TOKENS)
DARK = Theme("dark", "Тёмная тема", True, DARK_TOKENS)

THEMES = {LIGHT.name: LIGHT, DARK.name: DARK}
THEME_ORDER = (LIGHT.name, DARK.name)
DEFAULT_THEME = LIGHT.name


class _Notifier(QObject):
    """Сообщает о смене темы (иконки и кастомные виджеты перекрашиваются)."""

    changed = pyqtSignal(str)


notifier = _Notifier()

_current = LIGHT


def current_theme():
    """Текущая тема (объект :class:`Theme`)."""
    return _current


def current_theme_name():
    return _current.name


def next_theme_name(name=None):
    name = name or _current.name
    index = THEME_ORDER.index(name) if name in THEME_ORDER else 0
    return THEME_ORDER[(index + 1) % len(THEME_ORDER)]


# ---------------------------------------------------------------------------
# Шрифты и DPI
# ---------------------------------------------------------------------------

# Порядок важен: сначала то, что есть на Windows 7, затем варианты для
# Linux-окружения разработчика. DejaVu Sans — только последний фолбэк.
UI_FONT_CANDIDATES = (
    "Segoe UI",
    "Tahoma",
    "Verdana",
    "Arial",
    "Liberation Sans",
    "Noto Sans",
    "DejaVu Sans",
)

LOG_FONT_CANDIDATES = (
    "Consolas",
    "Lucida Console",
    "Courier New",
    "DejaVu Sans Mono",
    "monospace",
)


def _first_installed(candidates):
    families = set(QFontDatabase().families())
    for name in candidates:
        if name in families:
            return name
    return None


def preferred_font(point_size=10):
    """Шрифт интерфейса: первый доступный из :data:`UI_FONT_CANDIDATES`."""
    family = _first_installed(UI_FONT_CANDIDATES)
    font = QFont()
    if family:
        font.setFamily(family)
    font.setPointSize(point_size)
    font.setStyleStrategy(QFont.PreferAntialias)
    return font


def log_font(point_size=9):
    """Моношрифт для панели лога."""
    family = _first_installed(LOG_FONT_CANDIDATES)
    font = QFont()
    if family:
        font.setFamily(family)
    else:
        font.setStyleHint(QFont.Monospace)
    font.setPointSize(point_size)
    return font


def _font_stack(candidates):
    return ", ".join('"%s"' % name for name in candidates)


def enable_high_dpi():
    """Включить масштабирование под DPI. Вызывать ДО ``QApplication``.

    На Windows 7 системного масштабирования нет, поэтому опираемся на
    атрибуты Qt. Все проверки через ``hasattr`` — чтобы файл оставался
    рабочим и на более старых сборках Qt.
    """
    for name in ("AA_EnableHighDpiScaling", "AA_UseHighDpiPixmaps"):
        attribute = getattr(Qt, name, None)
        if attribute is not None:
            QCoreApplication.setAttribute(attribute, True)
    policy_enum = getattr(Qt, "HighDpiScaleFactorRoundingPolicy", None)
    setter = getattr(QCoreApplication, "setHighDpiScaleFactorRoundingPolicy", None)
    if policy_enum is not None and setter is not None:
        # Дробные коэффициенты (125 %, 150 %) не режем в целое: верстка
        # рассчитана на плавные размеры, обрезка давала бы пустые поля.
        setter(policy_enum.PassThrough)


# ---------------------------------------------------------------------------
# Мелкие глифы для QSS
# ---------------------------------------------------------------------------
# QSS-свойство image умеет читать только файл, поэтому рисуем глифы кодом
# и складываем во временный каталог текущего запуска. Сети и внешних
# ресурсов нет; если запись не удалась, стиль просто остаётся без картинок
# (стрелки и галочки отрисует Fusion).

_ASSET_DIRS = {}

GLYPH_ASSETS = (
    # (имя файла, имя глифа в ui.icons, размер, ключ цвета)
    ("chevron_down", "chevron_down", 14, "muted"),
    ("chevron_down_accent", "chevron_down", 14, "accent"),
    ("chevron_up", "chevron_up", 14, "muted"),
    ("triangle_up", "triangle_up", 8, "muted"),
    ("triangle_down", "triangle_down", 8, "muted"),
    ("triangle_up_accent", "triangle_up", 8, "accent"),
    ("triangle_down_accent", "triangle_down", 8, "accent"),
    ("check", "check", 14, "on_accent"),
    ("check_accent", "check", 14, "accent"),
    ("check_disabled", "check", 14, "disabled_text"),
    ("dot", "dot", 10, "on_accent"),
    ("calendar", "calendar", 15, "muted"),
)


def _device_ratio():
    """Масштаб экрана: файл глифа пишем сразу в физических пикселях."""
    from PyQt5.QtGui import QGuiApplication

    app = QGuiApplication.instance()
    if app is None:
        return 1.0
    screen = app.primaryScreen()
    if screen is None:
        return 1.0
    return float(screen.devicePixelRatio() or 1.0)


def _asset_dir(theme, ratio):
    """Каталог с глифами темы; создаётся один раз на тему и масштаб."""
    key = (theme.name, round(ratio, 2))
    path = _ASSET_DIRS.get(key)
    if path and os.path.isdir(path):
        return path
    try:
        path = tempfile.mkdtemp(prefix="uchet-style-%s-" % theme.name)
    except Exception:
        return None
    from . import icons  # локальный импорт: icons зависит от styles

    try:
        for file_name, glyph, size, color_key in GLYPH_ASSETS:
            color = theme[color_key]
            # QSS задаёт размер в логических пикселях, поэтому сам файл
            # делаем в size * ratio — иначе на крупном DPI глиф мылит.
            pixmap = icons.render_pixmap(
                glyph, size=size, color=color, accent=color, ratio=ratio
            )
            pixmap.save(os.path.join(path, "%s.png" % file_name), "PNG")
    except Exception:
        shutil.rmtree(path, ignore_errors=True)
        return None
    _ASSET_DIRS[key] = path
    atexit.register(shutil.rmtree, path, True)
    return path


def _asset_urls(theme):
    path = _asset_dir(theme, _device_ratio())
    if not path:
        return None
    urls = {}
    for file_name, _glyph, _size, _color in GLYPH_ASSETS:
        full = os.path.join(path, file_name + ".png").replace("\\", "/")
        urls["url_" + file_name] = 'url("%s")' % full
    return urls


# ---------------------------------------------------------------------------
# QSS
# ---------------------------------------------------------------------------

_BASE_QSS = """
/* ------------------------------------------------------------------ */
/*  Окна, страницы, надписи                                            */
/* ------------------------------------------------------------------ */
QMainWindow, QDialog, QWizard, QWidget#window {
    background: $bg;
    color: $text;
}
QWidget#page, QScrollArea#page > QWidget > QWidget {
    background: $surface_alt;
}
QDialog QWidget#page {
    background: transparent;
}
QLabel {
    background: transparent;
    color: $text;
}
QLabel#pageTitle {
    font-size: 20px;
    font-weight: 700;
    color: $accent_title;
}
QLabel#sectionTitle, QLabel#cardTitle, QLabel#warningTitle {
    font-size: 14px;
    font-weight: 700;
    color: $accent_title;
}
QLabel#muted, QLabel#cardBody, QLabel#moreLabel, QLabel#hint {
    color: $muted;
    font-size: 12px;
}
QLabel#warningText {
    color: $text;
    font-size: 12px;
}
QLabel#badge {
    background: $accent_soft;
    border: 1px solid $accent_soft_edge;
    border-radius: 9px;
    color: $accent_title;
    font-weight: 600;
    padding: 2px 10px;
}
QLabel:disabled {
    color: $disabled_text;
}

QFrame#card, QFrame#panel {
    background: $surface;
    border: 1px solid $border;
    border-radius: 12px;
}
QFrame#warningPanel[state="alert"], QFrame#banner[state="alert"] {
    background: $warn_bg;
    border: 1px solid $warn_edge;
    border-radius: 10px;
}
QFrame#warningPanel[state="ok"], QFrame#banner[state="ok"] {
    background: $ok_bg;
    border: 1px solid $ok_edge;
    border-radius: 10px;
}
QFrame#hline {
    background: $border;
    border: none;
    max-height: 1px;
}

/* ------------------------------------------------------------------ */
/*  Тулбар (плоский, иконка + подпись)                                 */
/* ------------------------------------------------------------------ */
QToolBar {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 $toolbar_top, stop:1 $toolbar_bg);
    border: none;
    border-bottom: 1px solid $border;
    padding: 5px 8px;
    spacing: 2px;
}
QToolBar::separator {
    background: $border;
    width: 1px;
    margin: 6px 8px;
}
QToolBar::handle {
    width: 0px;
}
QToolButton {
    background: transparent;
    border: 1px solid transparent;
    border-radius: 8px;
    color: $text;
    font-size: 12px;
    padding: 5px 9px;
    min-width: 62px;
}
QToolButton:hover {
    background: $hover;
    border-color: $border;
}
QToolButton:pressed {
    background: $surface_pressed;
    border-color: $accent_soft_edge;
}
QToolButton:checked {
    background: $accent_soft;
    border-color: $accent_soft_edge;
    color: $accent_title;
}
QToolButton:disabled {
    color: $disabled_text;
}
QToolButton#toolbarAccent {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 $accent_light, stop:1 $accent);
    border: 1px solid $accent_edge;
    color: $on_accent;
    font-weight: 600;
}
QToolButton#toolbarAccent:hover {
    background: $accent_hover;
}
QToolButton#toolbarAccent:pressed {
    background: $accent_pressed;
}

/* ------------------------------------------------------------------ */
/*  Меню                                                               */
/* ------------------------------------------------------------------ */
QMenuBar {
    background: $menubar_bg;
    color: $menubar_text;
    border: none;
    padding: 2px 4px;
}
QMenuBar::item {
    background: transparent;
    border-radius: 6px;
    padding: 5px 12px;
}
QMenuBar::item:selected {
    background: $menubar_hover;
}
QMenuBar::item:pressed {
    background: $accent_pressed;
}
QMenu {
    background: $surface;
    border: 1px solid $border;
    border-radius: 10px;
    color: $text;
    padding: 6px;
}
QMenu::item {
    background: transparent;
    border-radius: 6px;
    padding: 7px 26px 7px 30px;
}
QMenu::item:selected {
    background: $accent_soft;
    color: $accent_title;
}
QMenu::item:disabled {
    color: $disabled_text;
}
QMenu::separator {
    background: $border;
    height: 1px;
    margin: 6px 10px;
}
QMenu::icon {
    left: 8px;
}

/* ------------------------------------------------------------------ */
/*  Строка состояния                                                   */
/* ------------------------------------------------------------------ */
QStatusBar {
    background: $statusbar_bg;
    color: $statusbar_text;
    border: none;
}
QStatusBar::item {
    border: none;
}
QStatusBar QLabel {
    color: $statusbar_text;
    padding: 0px 6px;
}
QStatusBar QLabel#muted {
    color: $statusbar_muted;
}
QStatusBar QSizeGrip {
    width: 12px;
    height: 12px;
}

/* ------------------------------------------------------------------ */
/*  Вкладки                                                            */
/* ------------------------------------------------------------------ */
QTabWidget::pane {
    background: $surface;
    border: 1px solid $border;
    border-radius: 12px;
    top: -1px;
}
QTabWidget::tab-bar {
    left: 10px;
}
QTabBar {
    background: transparent;
    qproperty-drawBase: 0;
}
QTabBar::tab {
    background: $tab_bg;
    border: 1px solid $border;
    border-bottom: none;
    border-top-left-radius: 10px;
    border-top-right-radius: 10px;
    color: $tab_text;
    margin-right: 4px;
    margin-top: 3px;
    min-width: 128px;
    padding: 8px 16px;
}
QTabBar::tab:hover:!selected {
    background: $tab_hover;
    color: $text;
}
QTabBar::tab:selected {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 $accent_light, stop:1 $accent);
    border-color: $accent_edge;
    color: $on_accent;
    margin-top: 0px;
    padding-bottom: 9px;
}
QTabBar::tab:disabled {
    color: $disabled_text;
}

/* ------------------------------------------------------------------ */
/*  Таблицы и списки                                                   */
/* ------------------------------------------------------------------ */
QTableView, QTableWidget, QListView, QListWidget, QTreeView, QTreeWidget {
    alternate-background-color: $row_alt;
    background: $surface;
    border: 1px solid $border;
    border-radius: 10px;
    color: $text;
    gridline-color: $grid;
    outline: none;
    selection-background-color: $sel_bg;
    selection-color: $sel_text;
}
QTableView::item, QTableWidget::item {
    border: none;
    padding: 3px 6px;
}
QTableView::item:selected, QTableWidget::item:selected {
    background: $sel_bg;
    color: $sel_text;
}
QTableView::item:selected:!active, QTableWidget::item:selected:!active {
    background: $sel_inactive_bg;
    color: $text;
}
QListView::item, QListWidget::item, QTreeView::item {
    border: none;
    border-radius: 6px;
    margin: 1px 3px;
    padding: 6px 8px;
}
QListView::item:hover, QListWidget::item:hover, QTreeView::item:hover {
    background: $surface_hover;
}
QListView::item:selected, QListWidget::item:selected, QTreeView::item:selected {
    background: $accent_soft;
    color: $accent_title;
}
QHeaderView {
    background: transparent;
    border: none;
}
QHeaderView::section {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 $header_top, stop:1 $header_bg);
    border: none;
    border-right: 1px solid $header_sep;
    color: $header_text;
    font-weight: 600;
    padding: 7px 8px;
}
QHeaderView::section:hover {
    background: $header_hover;
}
QHeaderView::section:last, QHeaderView::section:only-one {
    border-right: none;
}
QHeaderView::section:horizontal:first {
    border-top-left-radius: 9px;
}
QHeaderView::section:horizontal:last {
    border-top-right-radius: 9px;
}
QHeaderView::section:vertical {
    background: $surface_alt;
    border-bottom: 1px solid $border;
    border-right: 1px solid $border;
    color: $muted;
    font-weight: 500;
}
QTableCornerButton::section {
    background: $header_bg;
    border: none;
}

/* ------------------------------------------------------------------ */
/*  Кнопки: line (по умолчанию), primary, danger                       */
/* ------------------------------------------------------------------ */
QPushButton {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 $surface_top, stop:1 $surface);
    border: 1px solid $field_border;
    border-radius: 8px;
    color: $text;
    font-size: 12px;
    min-height: 20px;
    padding: 7px 16px;
}
QPushButton:hover {
    background: $surface_hover;
    border-color: $accent_soft_edge;
}
QPushButton:pressed {
    background: $surface_pressed;
    border-color: $accent_soft_edge;
}
QPushButton:focus {
    border-color: $accent;
}
QPushButton:disabled {
    background: $disabled_bg;
    border-color: $border;
    color: $disabled_text;
}
QPushButton#primary, QPushButton[variant="primary"] {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 $accent_light, stop:1 $accent);
    border: 1px solid $accent_edge;
    color: $on_accent;
    font-weight: 600;
}
QPushButton#primary:hover, QPushButton[variant="primary"]:hover {
    background: $accent_hover;
}
QPushButton#primary:pressed, QPushButton[variant="primary"]:pressed {
    background: $accent_pressed;
}
QPushButton#primary:disabled, QPushButton[variant="primary"]:disabled {
    background: $disabled_bg;
    border-color: $border;
    color: $disabled_text;
}
QPushButton#line, QPushButton[variant="line"] {
    background: $surface;
    border: 1px solid $accent_soft_edge;
    color: $accent_title;
    font-weight: 600;
}
QPushButton#line:hover, QPushButton[variant="line"]:hover {
    background: $accent_soft;
}
QPushButton#line:pressed, QPushButton[variant="line"]:pressed {
    background: $surface_pressed;
}
QPushButton#line:disabled, QPushButton[variant="line"]:disabled {
    background: $disabled_bg;
    border-color: $border;
    color: $disabled_text;
}
QPushButton#danger, QPushButton[variant="danger"] {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1,
                                stop:0 $danger_top, stop:1 $danger);
    border: 1px solid $danger_edge;
    color: #ffffff;
    font-weight: 600;
}
QPushButton#danger:hover, QPushButton[variant="danger"]:hover {
    background: $danger_hover;
}
QPushButton#danger:pressed, QPushButton[variant="danger"]:pressed {
    background: $danger_pressed;
}
QPushButton#danger:disabled, QPushButton[variant="danger"]:disabled {
    background: $disabled_bg;
    border-color: $border;
    color: $disabled_text;
}
QPushButton:flat {
    background: transparent;
    border-color: transparent;
}
QDialogButtonBox QPushButton {
    min-width: 104px;
}
/* Кнопка по умолчанию (Enter) — только рамка, роль кнопки не меняем. */
QDialogButtonBox QPushButton:default {
    border-color: $accent;
}

/* ------------------------------------------------------------------ */
/*  Поля ввода                                                         */
/* ------------------------------------------------------------------ */
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit, QTimeEdit,
QDateTimeEdit, QPlainTextEdit, QTextEdit, QTextBrowser, QAbstractSpinBox {
    background: $field_bg;
    border: 1px solid $field_border;
    border-radius: 8px;
    color: $text;
    min-height: 20px;
    padding: 5px 8px;
    selection-background-color: $accent;
    selection-color: $on_accent;
}
QLineEdit:hover, QComboBox:hover, QAbstractSpinBox:hover, QDateEdit:hover {
    border-color: $accent_soft_edge;
}
QLineEdit:focus, QComboBox:focus, QAbstractSpinBox:focus, QDateEdit:focus,
QPlainTextEdit:focus, QTextEdit:focus {
    background: $field_focus_bg;
    border: 1px solid $accent;
}
QLineEdit:disabled, QComboBox:disabled, QAbstractSpinBox:disabled,
QDateEdit:disabled, QTextEdit:disabled, QPlainTextEdit:disabled {
    background: $disabled_bg;
    border-color: $border;
    color: $disabled_text;
}
QLineEdit[readOnly="true"] {
    background: $surface_alt;
    color: $muted;
}
QLineEdit#search {
    /* место под встроенную иконку лупы (QLineEdit.addAction) */
    padding-left: 28px;
}
QComboBox {
    padding-right: 24px;
}
QComboBox::drop-down, QDateEdit::drop-down, QDateTimeEdit::drop-down {
    background: transparent;
    border: none;
    subcontrol-origin: padding;
    subcontrol-position: center right;
    width: 22px;
}
QComboBox QAbstractItemView {
    background: $surface;
    border: 1px solid $border;
    border-radius: 8px;
    outline: none;
    padding: 4px;
    selection-background-color: $accent_soft;
    selection-color: $accent_title;
}
QAbstractSpinBox::up-button, QAbstractSpinBox::down-button {
    background: transparent;
    border: none;
    subcontrol-origin: border;
    width: 18px;
}
QAbstractSpinBox::up-button {
    subcontrol-position: top right;
    margin: 2px 3px 0px 0px;
}
QAbstractSpinBox::down-button {
    subcontrol-position: bottom right;
    margin: 0px 3px 2px 0px;
}
QAbstractSpinBox::up-button:hover, QAbstractSpinBox::down-button:hover {
    background: $surface_hover;
    border-radius: 4px;
}
QTextEdit, QPlainTextEdit, QTextBrowser {
    padding: 8px;
}
QTextEdit#logPanel, QPlainTextEdit#logPanel, QTextBrowser#logPanel {
    background: $log_bg;
    border: 1px solid $log_edge;
    border-radius: 10px;
    color: $log_text;
    padding: 10px 12px;
    selection-background-color: $log_sel_bg;
    selection-color: #ffffff;
}

/* ------------------------------------------------------------------ */
/*  Флажки, переключатели, группы                                      */
/* ------------------------------------------------------------------ */
QCheckBox, QRadioButton {
    background: transparent;
    color: $text;
    padding: 3px 0px;
    spacing: 8px;
}
QCheckBox:disabled, QRadioButton:disabled {
    color: $disabled_text;
}
QCheckBox::indicator, QRadioButton::indicator {
    background: $field_bg;
    border: 1px solid $field_border;
    height: 16px;
    width: 16px;
}
QCheckBox::indicator {
    border-radius: 4px;
}
QRadioButton::indicator {
    border-radius: 9px;
}
QCheckBox::indicator:hover, QRadioButton::indicator:hover {
    border-color: $accent;
}
QCheckBox::indicator:checked, QRadioButton::indicator:checked {
    background: $accent;
    border-color: $accent_edge;
}
QCheckBox::indicator:disabled, QRadioButton::indicator:disabled {
    background: $disabled_bg;
    border-color: $border;
}
QCheckBox::indicator:checked:disabled, QRadioButton::indicator:checked:disabled {
    background: $disabled_bg;
    border-color: $border;
}
QGroupBox {
    background: $surface;
    border: 1px solid $border;
    border-radius: 12px;
    color: $text;
    font-weight: 600;
    margin-top: 12px;
    padding: 16px 12px 12px 12px;
}
QGroupBox::title {
    background: transparent;
    color: $accent_title;
    left: 14px;
    padding: 0px 6px;
    subcontrol-origin: margin;
    subcontrol-position: top left;
}
QGroupBox#plain {
    background: transparent;
    border: none;
}

/* ------------------------------------------------------------------ */
/*  Прогресс                                                           */
/* ------------------------------------------------------------------ */
/* Подпись у прогресса лучше выносить в отдельный QLabel: текст внутри
   полосы неизбежно попадает и на залитую, и на пустую часть. */
QProgressBar {
    background: $track;
    border: 1px solid $border;
    border-radius: 8px;
    color: $muted;
    font-size: 11px;
    font-weight: 600;
    min-height: 18px;
    text-align: center;
}
QProgressBar::chunk {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
                                stop:0 $accent, stop:1 $accent_light);
    border-radius: 7px;
    margin: 0px;
}
QProgressBar#thin {
    font-size: 1px;
    color: transparent;
    min-height: 6px;
    max-height: 6px;
}

/* ------------------------------------------------------------------ */
/*  Полосы прокрутки                                                   */
/* ------------------------------------------------------------------ */
QScrollBar:vertical {
    background: transparent;
    border: none;
    margin: 2px 2px 2px 0px;
    width: 12px;
}
QScrollBar:horizontal {
    background: transparent;
    border: none;
    height: 12px;
    margin: 0px 2px 2px 2px;
}
QScrollBar::handle:vertical {
    background: $scroll;
    border-radius: 5px;
    min-height: 32px;
}
QScrollBar::handle:horizontal {
    background: $scroll;
    border-radius: 5px;
    min-width: 32px;
}
QScrollBar::handle:hover {
    background: $scroll_hover;
}
QScrollBar::add-line, QScrollBar::sub-line {
    background: none;
    border: none;
    height: 0px;
    width: 0px;
}
QScrollBar::add-page, QScrollBar::sub-page {
    background: transparent;
}

/* ------------------------------------------------------------------ */
/*  Разделители, подсказки, диалоги                                    */
/* ------------------------------------------------------------------ */
QSplitter {
    background: transparent;
}
QSplitter::handle {
    background: $splitter;
    border-radius: 2px;
}
QSplitter::handle:horizontal {
    margin: 10px 0px;
    width: 4px;
}
QSplitter::handle:vertical {
    height: 4px;
    margin: 0px 10px;
}
QSplitter::handle:hover {
    background: $accent_soft_edge;
}
QToolTip {
    background: $tooltip_bg;
    border: 1px solid $tooltip_edge;
    border-radius: 6px;
    color: $tooltip_text;
    padding: 5px 8px;
}
QDialog QLabel, QMessageBox QLabel {
    color: $text;
}
QMessageBox {
    background: $bg;
}
QMessageBox QPushButton {
    min-width: 104px;
}
QCalendarWidget QWidget {
    alternate-background-color: $row_alt;
}
QCalendarWidget QAbstractItemView:enabled {
    background: $surface;
    color: $text;
    selection-background-color: $accent;
    selection-color: $on_accent;
}
QCalendarWidget QToolButton {
    color: $text;
}
"""

# Правила с нарисованными глифами добавляются отдельно: если временный
# каталог создать не удалось, приложение просто останется без них.
_ASSET_QSS = """
QAbstractSpinBox::up-arrow {
    height: 8px;
    image: $url_triangle_up;
    width: 8px;
}
QAbstractSpinBox::down-arrow {
    height: 8px;
    image: $url_triangle_down;
    width: 8px;
}
QAbstractSpinBox::up-arrow:hover {
    image: $url_triangle_up_accent;
}
QAbstractSpinBox::down-arrow:hover {
    image: $url_triangle_down_accent;
}
QAbstractSpinBox::up-arrow:off, QAbstractSpinBox::down-arrow:off {
    image: none;
}
/* Ниже правил QAbstractSpinBox: у QDateEdit та же родня, а «шеврон»
   для выпадающего календаря читается лучше мелкого треугольника. */
QComboBox::down-arrow, QDateEdit::down-arrow, QDateTimeEdit::down-arrow {
    height: 14px;
    image: $url_chevron_down;
    width: 14px;
}
QComboBox::down-arrow:hover, QDateEdit::down-arrow:hover {
    image: $url_chevron_down_accent;
}
QComboBox::down-arrow:disabled, QDateEdit::down-arrow:disabled {
    image: none;
}
QCheckBox::indicator:checked, QGroupBox::indicator:checked {
    image: $url_check;
}
QCheckBox::indicator:checked:disabled {
    image: $url_check_disabled;
}
QCheckBox::indicator:indeterminate {
    image: $url_check_accent;
}
QRadioButton::indicator:checked {
    image: $url_dot;
}
QMenu::indicator:non-exclusive:checked {
    image: $url_check_accent;
    height: 14px;
    width: 14px;
    left: 8px;
}
QMenu::indicator:exclusive:checked {
    image: $url_check_accent;
    height: 14px;
    width: 14px;
    left: 8px;
}
"""


def build_stylesheet(theme=None):
    """Собрать QSS для темы."""
    theme = theme or _current
    if isinstance(theme, str):
        theme = THEMES[theme]
    values = dict(theme.tokens)
    values["ui_font_stack"] = _font_stack(UI_FONT_CANDIDATES)
    values["log_font_stack"] = _font_stack(LOG_FONT_CANDIDATES)
    qss = string.Template(_BASE_QSS).substitute(values)
    urls = _asset_urls(theme)
    if urls:
        values.update(urls)
        qss += string.Template(_ASSET_QSS).substitute(values)
    # Моношрифт лога задаём здесь, чтобы не тащить его в каждый виджет.
    qss += (
        "\nQTextEdit#logPanel, QPlainTextEdit#logPanel, QTextBrowser#logPanel"
        " { font-family: %s; font-size: 12px; }\n" % values["log_font_stack"]
    )
    return qss


def build_qpalette(theme=None):
    """QPalette темы — для виджетов, которые рисуются не через QSS."""
    theme = theme or _current
    if isinstance(theme, str):
        theme = THEMES[theme]
    palette = QPalette()
    window = theme.color("bg")
    base = theme.color("field_bg")
    text = theme.color("text")
    palette.setColor(QPalette.Window, window)
    palette.setColor(QPalette.WindowText, text)
    palette.setColor(QPalette.Base, base)
    palette.setColor(QPalette.AlternateBase, theme.color("row_alt"))
    palette.setColor(QPalette.Text, text)
    palette.setColor(QPalette.Button, theme.color("surface"))
    palette.setColor(QPalette.ButtonText, text)
    palette.setColor(QPalette.BrightText, theme.color("danger"))
    palette.setColor(QPalette.Highlight, theme.color("accent"))
    palette.setColor(QPalette.HighlightedText, theme.color("on_accent"))
    palette.setColor(QPalette.ToolTipBase, theme.color("tooltip_bg"))
    palette.setColor(QPalette.ToolTipText, theme.color("tooltip_text"))
    if hasattr(QPalette, "PlaceholderText"):
        palette.setColor(QPalette.PlaceholderText, theme.color("muted"))
    palette.setColor(QPalette.Link, theme.color("accent"))
    palette.setColor(QPalette.LinkVisited, theme.color("accent_hover"))
    palette.setColor(QPalette.Light, theme.color("surface_top"))
    palette.setColor(QPalette.Midlight, theme.color("surface_alt"))
    palette.setColor(QPalette.Mid, theme.color("border"))
    palette.setColor(QPalette.Dark, theme.color("muted"))
    palette.setColor(QPalette.Shadow, theme.color("border"))
    disabled = theme.color("disabled_text")
    for role in (QPalette.WindowText, QPalette.Text, QPalette.ButtonText):
        palette.setColor(QPalette.Disabled, role, disabled)
    palette.setColor(QPalette.Disabled, QPalette.Base, theme.color("disabled_bg"))
    palette.setColor(QPalette.Disabled, QPalette.Button, theme.color("disabled_bg"))
    return palette


def apply_theme(app, theme=None, point_size=10):
    """Применить тему к ``QApplication``. Работает и на ходу, без перезапуска."""
    global _current
    if theme is None:
        theme = _current
    if isinstance(theme, str):
        theme = THEMES.get(theme, LIGHT)
    _current = theme
    if app is not None:
        # Fusion есть в любой сборке Qt и рисует одинаково на Win7 и Linux.
        if app.style() is None or app.style().objectName().lower() != "fusion":
            fusion = QStyleFactory.create("Fusion")
            if fusion is not None:
                app.setStyle(fusion)
        app.setPalette(build_qpalette(theme))
        app.setFont(preferred_font(point_size))
        app.setStyleSheet(build_stylesheet(theme))
    notifier.changed.emit(theme.name)
    return theme


def toggle_theme(app, point_size=10):
    """Переключить светлую/тёмную тему, вернуть имя новой темы."""
    return apply_theme(app, next_theme_name(), point_size).name


def repolish(widget):
    """Перечитать QSS для виджета после смены objectName/свойства."""
    style = widget.style()
    style.unpolish(widget)
    style.polish(widget)
    widget.update()


def set_variant(widget, variant):
    """Задать вид кнопки: ``primary`` / ``line`` / ``danger`` / ``None``."""
    widget.setProperty("variant", variant or "")
    repolish(widget)
