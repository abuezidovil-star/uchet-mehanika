# -*- coding: utf-8 -*-
"""Консольный запуск без GUI."""
from __future__ import annotations

import sys
import time
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

from gsm_source import find_daily_file
from logbook import LogBook
from pipeline import JOURNAL, ROOT, run_reports


def main():
    log = LogBook()
    try:
        src = find_daily_file(ROOT)
    except FileNotFoundError as e:
        log.error(str(e))
        try:
            log.create_log_file(JOURNAL)
        except Exception:
            pass
        return 1
    r = run_reports(src, log=log, open_results=True)
    return 0 if r["ok"] else 1


if __name__ == "__main__":
    code = main()
    print("\nНажмите Enter…")
    try:
        input()
    except EOFError:
        time.sleep(3)
    sys.exit(code)
