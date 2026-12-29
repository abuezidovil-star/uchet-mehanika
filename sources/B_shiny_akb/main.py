#!/usr/bin/env python3
"""Точка входа: учёт шин и АКБ."""

from __future__ import annotations

import sys

from PyQt5.QtWidgets import QApplication

from app.database import init_db, make_startup_backup
from app.ui.main_window import MainWindow


def main() -> int:
    make_startup_backup()
    init_db()
    app = QApplication(sys.argv)
    app.setApplicationName("Учёт шин и АКБ")
    app.setOrganizationName("Оборонэнерго")
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
