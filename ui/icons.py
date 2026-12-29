"""Иконки, нарисованные кодом: без файлов, ресурсов и интернета.

Все глифы строятся на сетке 24x24 через :class:`QPainter`, поэтому работают
на Windows 7 офлайн, не зависят от системной темы значков и масштабируются
под любой DPI. Цвета берутся из текущей темы :mod:`ui.styles`, так что при
переключении темы иконки перекрашиваются (см. :func:`bind` и
:func:`refresh`).

Имена иконок вкладок: ``tab_gsm``, ``tab_tires``, ``tab_fleet``,
``tab_reports``, ``tab_control``. Кнопки: ``load``, ``refresh``,
``search``, ``export``,
``settings``, ``help``, ``admin``, ``theme``. Служебные глифы для QSS:
``chevron_down``, ``chevron_up``, ``triangle_up``, ``triangle_down``,
``check``, ``dot``, ``calendar``.
"""

import math
import weakref

from PyQt5.QtCore import QPointF, QRectF, Qt
from PyQt5.QtGui import (
    QBrush,
    QColor,
    QIcon,
    QPainter,
    QPainterPath,
    QPen,
    QPixmap,
    QPolygonF,
)
from PyQt5.QtWidgets import QApplication

from . import styles

__all__ = [
    "GRID",
    "ICON_NAMES",
    "TAB_ICONS",
    "bind",
    "bind_tab",
    "icon",
    "refresh",
    "render_pixmap",
]

GRID = 24.0

TAB_ICONS = (
    "tab_gsm",
    "tab_tires",
    "tab_fleet",
    "tab_reports",
    "tab_control",
)
BUTTON_ICONS = (
    "load",
    "refresh",
    "search",
    "export",
    "settings",
    "help",
    "admin",
    "theme",
)


# ---------------------------------------------------------------------------
# Примитивы
# ---------------------------------------------------------------------------


def _pen(color, width=1.8, cap=Qt.RoundCap):
    pen = QPen(QColor(color))
    pen.setWidthF(width)
    pen.setCapStyle(cap)
    pen.setJoinStyle(Qt.RoundJoin)
    return pen


def _stroke(painter, path, color, width=1.8):
    painter.setPen(_pen(color, width))
    painter.setBrush(Qt.NoBrush)
    painter.drawPath(path)


def _fill(painter, path, color):
    painter.setPen(Qt.NoPen)
    painter.setBrush(QBrush(QColor(color)))
    painter.drawPath(path)


def _line_path(points):
    path = QPainterPath()
    path.moveTo(points[0][0], points[0][1])
    for x, y in points[1:]:
        path.lineTo(x, y)
    return path


def _circle_path(cx, cy, r):
    path = QPainterPath()
    path.addEllipse(QRectF(cx - r, cy - r, r * 2, r * 2))
    return path


def _rounded_path(x, y, w, h, r):
    path = QPainterPath()
    path.addRoundedRect(QRectF(x, y, w, h), r, r)
    return path


def _polygon_path(points):
    polygon = QPolygonF([QPointF(x, y) for x, y in points])
    path = QPainterPath()
    path.addPolygon(polygon)
    path.closeSubpath()
    return path


def _halo(painter, path, bg, width=2.6):
    """Обводка цветом фона — чтобы наложенные элементы не «слипались»."""
    if bg is None:
        return
    color = QColor(bg)
    if not color.isValid() or color.alpha() == 0:
        return
    painter.setPen(_pen(color, width))
    painter.setBrush(Qt.NoBrush)
    painter.drawPath(path)


def _arrow_head(painter, tip, direction, color, length=3.4, half_width=2.5):
    dx, dy = direction
    norm = math.hypot(dx, dy) or 1.0
    dx, dy = dx / norm, dy / norm
    nx, ny = -dy, dx
    base_x, base_y = tip[0] - dx * length, tip[1] - dy * length
    _fill(
        painter,
        _polygon_path(
            [
                (tip[0], tip[1]),
                (base_x + nx * half_width, base_y + ny * half_width),
                (base_x - nx * half_width, base_y - ny * half_width),
            ]
        ),
        color,
    )


# ---------------------------------------------------------------------------
# Иконки вкладок
# ---------------------------------------------------------------------------


def _drop_path(cx, cy, r):
    """Капля топлива: круг плюс треугольная «вершинка»."""
    path = QPainterPath()
    path.setFillRule(Qt.WindingFill)
    path.addEllipse(QRectF(cx - r, cy - r, r * 2, r * 2))
    path.addPolygon(
        QPolygonF(
            [
                QPointF(cx, cy - r * 2.25),
                QPointF(cx - r * 0.74, cy - r * 0.66),
                QPointF(cx + r * 0.74, cy - r * 0.66),
            ]
        )
    )
    path.closeSubpath()
    return path.simplified()


def _draw_tab_gsm(painter, color, accent, bg):
    """Журналы ГСМ: журнал учёта и капля топлива."""
    _stroke(painter, _rounded_path(2.4, 2.6, 12.4, 18.8, 2.2), color, 1.8)
    _stroke(painter, _line_path([(5.8, 3.2), (5.8, 20.8)]), color, 1.6)
    _stroke(painter, _line_path([(8.2, 8.4), (12.4, 8.4)]), color, 1.6)
    _stroke(painter, _line_path([(8.2, 12.4), (12.4, 12.4)]), color, 1.6)
    drop = _drop_path(17.8, 15.6, 3.9)
    _halo(painter, drop, bg, 3.2)
    _fill(painter, drop, accent)


def _draw_tab_tires(painter, color, accent, bg):
    """Шины и АКБ: покрышка и аккумулятор."""
    # Мелких деталей (протектор) намеренно нет: на 20 px они сливаются.
    _stroke(painter, _circle_path(8.6, 10.6, 6.8), color, 2.4)
    _stroke(painter, _circle_path(8.6, 10.6, 2.4), color, 1.8)
    body = _rounded_path(13.2, 12.6, 9.4, 9.0, 1.8)
    terminals = QPainterPath()
    terminals.addRoundedRect(QRectF(14.8, 10.8, 2.4, 2.0), 0.6, 0.6)
    terminals.addRoundedRect(QRectF(18.8, 10.8, 2.4, 2.0), 0.6, 0.6)
    _halo(painter, body, bg, 3.4)
    _halo(painter, terminals, bg, 2.8)
    _fill(painter, body, accent)
    _fill(painter, terminals, accent)
    marks = QPainterPath()
    marks.addRect(QRectF(14.7, 16.5, 3.0, 1.2))
    marks.addRect(QRectF(15.6, 15.6, 1.2, 3.0))
    marks.addRect(QRectF(18.6, 16.5, 3.0, 1.2))
    _fill(painter, marks, bg or "#ffffff")


def _draw_tab_fleet(painter, color, accent, bg):
    """Техника и путевые листы: грузовик."""
    _stroke(painter, _rounded_path(2.4, 7.8, 11.2, 8.4, 1.6), color, 1.8)
    cab = _line_path(
        [
            (14.0, 9.4),
            (17.6, 9.4),
            (20.9, 12.8),
            (20.9, 16.2),
            (14.0, 16.2),
        ]
    )
    _stroke(painter, cab, color, 1.8)
    window = _polygon_path([(15.2, 10.6), (17.2, 10.6), (19.1, 12.6), (15.2, 12.6)])
    _fill(painter, window, accent)
    _stroke(painter, _line_path([(4.6, 11.0), (11.4, 11.0)]), color, 1.4)
    for cx in (6.7, 17.1):
        wheel = _circle_path(cx, 17.8, 2.2)
        _halo(painter, wheel, bg, 2.6)
        _stroke(painter, wheel, color, 1.8)
        _fill(painter, _circle_path(cx, 17.8, 0.85), accent)


def _draw_tab_reports(painter, color, accent, bg):
    """Отчёты ГСМ: бланк с диаграммой."""
    _stroke(painter, _rounded_path(3.6, 2.6, 16.8, 18.8, 2.2), color, 1.8)
    bars = QPainterPath()
    bars.addRoundedRect(QRectF(6.8, 13.4, 2.8, 4.8), 1.0, 1.0)
    bars.addRoundedRect(QRectF(10.6, 10.2, 2.8, 8.0), 1.0, 1.0)
    bars.addRoundedRect(QRectF(14.4, 7.2, 2.8, 11.0), 1.0, 1.0)
    _fill(painter, bars, accent)
    _stroke(painter, _line_path([(6.4, 5.8), (13.4, 5.8)]), color, 1.5)


def _draw_tab_control(painter, color, accent, bg):
    """ТО и контроль: планшет с галочкой."""
    board = _rounded_path(4.0, 4.4, 16.0, 17.0, 2.2)
    _stroke(painter, board, color, 1.8)
    clip = _rounded_path(8.0, 2.4, 8.0, 4.0, 1.2)
    _fill(painter, clip, accent)
    _stroke(
        painter,
        _line_path([(7.8, 12.0), (10.7, 14.9), (16.2, 9.4)]),
        accent,
        2.2,
    )


def _draw_tab_home(painter, color, accent, bg):
    """Главная: дом с открытой дверью."""
    roof = _polygon_path([(2.8, 10.6), (12.0, 3.2), (21.2, 10.6)])
    _stroke(painter, roof, color, 1.9)
    body = _rounded_path(5.4, 10.6, 13.2, 9.8, 1.4)
    _stroke(painter, body, color, 1.9)
    door = QPainterPath()
    door.addRoundedRect(QRectF(10.2, 14.2, 3.6, 6.0), 0.9, 0.9)
    _fill(painter, door, accent)


# ---------------------------------------------------------------------------
# Иконки кнопок
# ---------------------------------------------------------------------------


def _tray_path():
    path = QPainterPath()
    path.moveTo(3.8, 13.8)
    path.lineTo(3.8, 17.4)
    path.quadTo(3.8, 19.4, 5.8, 19.4)
    path.lineTo(18.2, 19.4)
    path.quadTo(20.2, 19.4, 20.2, 17.4)
    path.lineTo(20.2, 13.8)
    return path


def _draw_load(painter, color, accent, bg):
    """Загрузить документ: стрелка вниз, в лоток."""
    _stroke(painter, _tray_path(), color, 1.8)
    _stroke(painter, _line_path([(12.0, 3.8), (12.0, 13.4)]), accent, 2.0)
    _arrow_head(painter, (12.0, 15.2), (0, 1), accent, 4.0, 3.4)


def _draw_export(painter, color, accent, bg):
    """Экспорт: стрелка вверх, из лотка."""
    _stroke(painter, _tray_path(), color, 1.8)
    _stroke(painter, _line_path([(12.0, 14.4), (12.0, 7.4)]), accent, 2.0)
    _arrow_head(painter, (12.0, 4.2), (0, -1), accent, 4.0, 3.4)


def _draw_refresh(painter, color, accent, bg):
    """Обновить: круговая стрелка."""
    rect = QRectF(4.6, 4.6, 14.8, 14.8)
    start = 72.0
    path = QPainterPath()
    path.arcMoveTo(rect, start)
    path.arcTo(rect, start, -268.0)
    _stroke(painter, path, color, 2.0)
    rad = math.radians(start)
    tip = (
        rect.center().x() + rect.width() / 2.0 * math.cos(rad),
        rect.center().y() - rect.height() / 2.0 * math.sin(rad),
    )
    _arrow_head(painter, tip, (math.sin(rad), math.cos(rad)), accent, 5.4, 4.2)


def _draw_search(painter, color, accent, bg):
    """Поиск: лупа."""
    _stroke(painter, _circle_path(10.4, 10.4, 5.6), color, 2.0)
    _stroke(painter, _line_path([(14.6, 14.6), (19.6, 19.6)]), accent, 2.6)


def _draw_settings(painter, color, accent, bg):
    """Настройки: шестерёнка."""
    r_out, r_in = 9.4, 6.7
    rect_out = QRectF(12 - r_out, 12 - r_out, r_out * 2, r_out * 2)
    rect_in = QRectF(12 - r_in, 12 - r_in, r_in * 2, r_in * 2)
    teeth, tooth = 7, 15.0
    step = 360.0 / teeth
    path = QPainterPath()
    path.setFillRule(Qt.OddEvenFill)
    path.arcMoveTo(rect_out, -tooth)
    for index in range(teeth):
        angle = index * step
        path.arcTo(rect_out, angle - tooth, tooth * 2)
        path.arcTo(rect_in, angle + tooth, step - tooth * 2)
    path.closeSubpath()
    path.addEllipse(QRectF(12 - 3.1, 12 - 3.1, 6.2, 6.2))
    _fill(painter, path, color)
    _fill(painter, _circle_path(12, 12, 2.3), accent)


def _draw_help(painter, color, accent, bg):
    """Справка: знак вопроса в круге."""
    _stroke(painter, _circle_path(12, 12, 8.7), color, 1.8)
    mark = QPainterPath()
    mark.moveTo(9.2, 9.6)
    mark.cubicTo(9.4, 6.3, 15.4, 6.5, 14.7, 9.9)
    mark.cubicTo(14.2, 11.9, 12.0, 12.1, 12.0, 14.4)
    _stroke(painter, mark, accent, 1.9)
    _fill(painter, _circle_path(12.0, 17.3, 1.1), accent)


def _draw_admin(painter, color, accent, bg):
    """Админ-раздел: щит с замочной скважиной."""
    shield = QPainterPath()
    shield.moveTo(12.0, 2.4)
    shield.lineTo(20.2, 5.4)
    shield.lineTo(20.2, 12.0)
    shield.cubicTo(20.2, 17.0, 16.4, 20.2, 12.0, 21.6)
    shield.cubicTo(7.6, 20.2, 3.8, 17.0, 3.8, 12.0)
    shield.lineTo(3.8, 5.4)
    shield.closeSubpath()
    soft = QColor(accent)
    soft.setAlpha(46)
    _fill(painter, shield, soft)
    _stroke(painter, shield, color, 1.8)
    hole = QPainterPath()
    hole.setFillRule(Qt.WindingFill)
    hole.addEllipse(QRectF(10.0, 8.9, 4.0, 4.0))
    hole.addPolygon(
        QPolygonF(
            [
                QPointF(10.8, 16.4),
                QPointF(13.2, 16.4),
                QPointF(12.7, 11.9),
                QPointF(11.3, 11.9),
            ]
        )
    )
    hole.closeSubpath()
    _fill(painter, hole.simplified(), accent)


def _draw_theme(painter, color, accent, bg):
    """Переключение темы: круг, наполовину залитый акцентом."""
    rect = QRectF(12 - 7.4, 12 - 7.4, 14.8, 14.8)
    half = QPainterPath()
    half.arcMoveTo(rect, -90.0)
    half.arcTo(rect, -90.0, 180.0)
    half.closeSubpath()
    _fill(painter, half, accent)
    _stroke(painter, _circle_path(12, 12, 7.4), color, 1.8)
    painter.setPen(_pen(color, 1.5))
    for angle in (90, 135, 45):
        rad = math.radians(angle)
        painter.drawLine(
            QPointF(12 + math.cos(rad) * 9.4, 12 - math.sin(rad) * 9.4),
            QPointF(12 + math.cos(rad) * 11.0, 12 - math.sin(rad) * 11.0),
        )


# ---------------------------------------------------------------------------
# Служебные глифы (используются в QSS)
# ---------------------------------------------------------------------------


def _draw_chevron_down(painter, color, accent, bg):
    _stroke(painter, _line_path([(6.4, 9.4), (12.0, 15.2), (17.6, 9.4)]), color, 2.4)


def _draw_chevron_up(painter, color, accent, bg):
    _stroke(painter, _line_path([(6.4, 14.6), (12.0, 8.8), (17.6, 14.6)]), color, 2.4)


def _draw_triangle_down(painter, color, accent, bg):
    _fill(painter, _polygon_path([(5.0, 9.0), (19.0, 9.0), (12.0, 16.4)]), color)


def _draw_triangle_up(painter, color, accent, bg):
    _fill(painter, _polygon_path([(5.0, 15.0), (19.0, 15.0), (12.0, 7.6)]), color)


def _draw_check(painter, color, accent, bg):
    _stroke(painter, _line_path([(5.2, 12.6), (9.8, 17.2), (18.8, 7.0)]), color, 3.0)


def _draw_dot(painter, color, accent, bg):
    _fill(painter, _circle_path(12, 12, 5.4), color)


def _draw_calendar(painter, color, accent, bg):
    _stroke(painter, _rounded_path(3.4, 5.4, 17.2, 15.4, 2.2), color, 1.8)
    _stroke(painter, _line_path([(3.4, 10.0), (20.6, 10.0)]), color, 1.6)
    _stroke(painter, _line_path([(7.8, 2.8), (7.8, 6.2)]), color, 1.8)
    _stroke(painter, _line_path([(16.2, 2.8), (16.2, 6.2)]), color, 1.8)
    dots = QPainterPath()
    for cx in (8.0, 12.0, 16.0):
        dots.addEllipse(QRectF(cx - 1.0, 13.2, 2.0, 2.0))
    _fill(painter, dots, accent)


_DRAWERS = {
    "tab_home": _draw_tab_home,
    "tab_gsm": _draw_tab_gsm,
    "tab_tires": _draw_tab_tires,
    "tab_fleet": _draw_tab_fleet,
    "tab_reports": _draw_tab_reports,
    "tab_control": _draw_tab_control,
    "load": _draw_load,
    "export": _draw_export,
    "refresh": _draw_refresh,
    "search": _draw_search,
    "settings": _draw_settings,
    "help": _draw_help,
    "admin": _draw_admin,
    "theme": _draw_theme,
    "chevron_down": _draw_chevron_down,
    "chevron_up": _draw_chevron_up,
    "triangle_down": _draw_triangle_down,
    "triangle_up": _draw_triangle_up,
    "check": _draw_check,
    "dot": _draw_dot,
    "calendar": _draw_calendar,
}

ICON_NAMES = tuple(sorted(_DRAWERS))


# ---------------------------------------------------------------------------
# Публичный API
# ---------------------------------------------------------------------------

_cache = {}


def _device_ratio():
    app = QApplication.instance()
    if app is None:
        return 1.0
    screen = app.primaryScreen()
    if screen is None:
        return 1.0
    return float(screen.devicePixelRatio() or 1.0)


def render_pixmap(name, size=24, color=None, accent=None, bg=None, ratio=1.0):
    """Нарисовать глиф ``name``; растр получается ``size * ratio`` пикселей.

    devicePixelRatio на пиксельной карте намеренно не ставим: :class:`QIcon`
    сам выбирает подходящий вариант из добавленных размеров (см. :func:`icon`).
    """
    drawer = _DRAWERS.get(name)
    if drawer is None:
        raise KeyError("Неизвестная иконка: %s" % name)
    theme = styles.current_theme()
    color = color or theme["icon"]
    accent = accent or theme["accent"]
    ratio = float(ratio or 1.0)
    physical = max(1, int(round(size * ratio)))
    pixmap = QPixmap(physical, physical)
    pixmap.fill(Qt.transparent)
    painter = QPainter(pixmap)
    try:
        painter.setRenderHint(QPainter.Antialiasing, True)
        painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
        scale = physical / GRID
        painter.scale(scale, scale)
        drawer(painter, QColor(color), QColor(accent), bg)
    finally:
        painter.end()
    return pixmap


def icon(name, size=24, color=None, accent=None, bg=None):
    """:class:`QIcon` с состояниями Normal/Disabled под текущую тему.

    Каждый глиф добавляется в двух размерах (1x и 2x): так Qt берёт
    нужный вариант и на обычном экране, и при масштабировании DPI,
    которое на Windows 7 включается атрибутом ``AA_EnableHighDpiScaling``.
    """
    theme = styles.current_theme()
    color = color or theme["icon"]
    accent = accent or theme["accent"]
    bg = bg if bg is not None else theme["surface"]
    key = (name, int(size), color, accent, bg, theme.name)
    cached = _cache.get(key)
    if cached is not None:
        return cached
    result = QIcon()
    for ratio in (1.0, 2.0):
        result.addPixmap(render_pixmap(name, size, color, accent, bg, ratio), QIcon.Normal)
        result.addPixmap(
            render_pixmap(
                name,
                size,
                theme["icon_disabled"],
                theme["icon_disabled"],
                bg,
                ratio,
            ),
            QIcon.Disabled,
        )
    _cache[key] = result
    return result


def accent_icon(name, size=24):
    """Иконка для тёмных плашек (тулбар-акцент, статусбар, выбранная вкладка)."""
    theme = styles.current_theme()
    return icon(
        name,
        size,
        color=theme["icon_on_dark"],
        accent=theme["icon_on_dark"],
        bg=theme["accent"],
    )


# Привязки «виджет -> имя иконки»: после смены темы иконки переставляются
# автоматически, перезапуск не нужен.
_bindings = []


def _register(obj, apply_fn):
    _bindings.append((weakref.ref(obj), apply_fn))
    apply_fn(obj)


def bind(obj, name, size=24, on_accent=False):
    """Привязать иконку к QAction/кнопке (``setIcon``) и следить за темой."""

    def apply_fn(target):
        target.setIcon(accent_icon(name, size) if on_accent else icon(name, size))

    _register(obj, apply_fn)
    return obj


def bind_tab(tabs, index, name, size=20):
    """Привязать иконку к вкладке ``index``.

    У выбранной вкладки фон акцентный, поэтому её иконка перерисовывается
    светлой — следим и за сменой темы, и за сменой активной вкладки.
    """

    def apply_fn(target):
        if target.currentIndex() == index:
            target.setTabIcon(index, accent_icon(name, size))
        else:
            target.setTabIcon(index, icon(name, size))

    _register(tabs, apply_fn)
    tabs.currentChanged.connect(lambda *_args: apply_fn(tabs))
    return tabs


def bind_window(window, name, size=32):
    """Иконка окна (в обеих темах рисуется заново)."""

    def apply_fn(target):
        target.setWindowIcon(icon(name, size))

    _register(window, apply_fn)
    return window


def refresh(*_args):
    """Перерисовать все привязанные иконки под текущую тему."""
    _cache.clear()
    alive = []
    for ref, apply_fn in _bindings:
        target = ref()
        if target is None:
            continue
        alive.append((ref, apply_fn))
        try:
            apply_fn(target)
        except RuntimeError:
            # Виджет уже удалён на стороне C++ — просто выбрасываем связку.
            alive.pop()
    _bindings[:] = alive


styles.notifier.changed.connect(refresh)
