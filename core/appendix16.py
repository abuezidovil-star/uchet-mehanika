# -*- coding: utf-8 -*-
"""Правила автозаполнения Приложения № 16 по ежедневнику.

Правила кодов:
- выходной/праздник без записи — «ВЫХ»;
- запись в выходной/праздник (работа в выходной) — «2»;
- запись в рабочий день — «1»;
- рабочий день без записи — пусто (это не выходной).
"""

from core.production_calendar import is_workday as _is_workday


def default_code(has_record, workday):
    # type: (bool, bool) -> str
    """Базовый код Приложения № 16 для машины за день."""
    if not workday:
        return "2" if has_record else "ВЫХ"
    return "1" if has_record else ""


def code_for_day(has_record, day):
    # type: (bool, object) -> str
    """Код для дня с учётом производственного календаря."""
    return default_code(has_record, _is_workday(day))
