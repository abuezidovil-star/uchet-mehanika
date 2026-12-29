# -*- coding: utf-8 -*-
"""
ГСМ_Отчеты_Программа.py — главная точка входа.

Запускает окно программы. Ниже — краткий список доработок (см. модули):

1) gsm_source.parse_equipment_data / detect_table_layout — парсинг по шапке
2) logbook.create_log_file — журнал + «Ручные правки» + «ДЭС» + цвета
3) template_utils.create_from_template — отчёты из бланков _служебное
4) программа.py — Progressbar, очистка лога, список техники, история
5) history_store — history.json
6) pipeline.run_reports — связка всего + проверки
"""
from __future__ import annotations

import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

from программа import main  # noqa: E402


if __name__ == "__main__":
    main()
