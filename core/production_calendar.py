# -*- coding: utf-8 -*-
"""Производственный календарь РФ для правил Приложения № 16.

Для 2026 и 2027 годов перечислены нерабочие будни сверх обычных суббот и
воскресений (праздники и переносы) и рабочие субботы. Обычные выходные —
суббота и воскресенье.

Источники официальных переносов:
- 2026: Постановление Правительства РФ от 24.09.2025 № 1466;
- 2027: Постановление Правительства РФ от 17.09.2026 № 1187.
"""

import datetime

WEEKEND_WORKDAYS = {
    2026: frozenset(),
    2027: frozenset({datetime.date(2027, 2, 20)}),
}

EXTRA_DAYS_OFF = {
    2026: frozenset({
        datetime.date(2026, 1, 1),
        datetime.date(2026, 1, 2),
        datetime.date(2026, 1, 5),
        datetime.date(2026, 1, 6),
        datetime.date(2026, 1, 7),
        datetime.date(2026, 1, 8),
        datetime.date(2026, 1, 9),
        datetime.date(2026, 2, 23),
        datetime.date(2026, 3, 9),
        datetime.date(2026, 5, 1),
        datetime.date(2026, 5, 11),
        datetime.date(2026, 6, 12),
        datetime.date(2026, 11, 4),
        datetime.date(2026, 12, 31),
    }),
    2027: frozenset({
        datetime.date(2027, 1, 1),
        datetime.date(2027, 1, 4),
        datetime.date(2027, 1, 5),
        datetime.date(2027, 1, 6),
        datetime.date(2027, 1, 7),
        datetime.date(2027, 1, 8),
        datetime.date(2027, 2, 22),
        datetime.date(2027, 2, 23),
        datetime.date(2027, 3, 8),
        datetime.date(2027, 5, 3),
        datetime.date(2027, 5, 10),
        datetime.date(2027, 6, 14),
        datetime.date(2027, 11, 4),
        datetime.date(2027, 11, 5),
        datetime.date(2027, 12, 31),
    }),
}

SUPPORTED_YEARS = frozenset(EXTRA_DAYS_OFF)


def _as_date(day):
    # type: (object) -> datetime.date
    if isinstance(day, datetime.datetime):
        return day.date()
    if isinstance(day, datetime.date):
        return day
    return datetime.date.fromisoformat(str(day))


def has_calendar(year):
    # type: (int) -> bool
    return year in SUPPORTED_YEARS


def is_workday(day):
    # type: (object) -> bool
    """Рабочий ли день по производственному календарю (5-дневная неделя)."""
    day = _as_date(day)
    if day.year not in SUPPORTED_YEARS:
        # Для будущих лет без утверждённого календаря используем только
        # обычные выходные; точные переносы нужно добавить отдельно.
        return day.weekday() < 5
    if day in WEEKEND_WORKDAYS[day.year]:
        return True
    if day.weekday() >= 5:
        return False
    return day not in EXTRA_DAYS_OFF[day.year]
