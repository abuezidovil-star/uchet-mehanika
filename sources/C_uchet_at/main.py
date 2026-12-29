"""Точка входа. Открывает окно учёта техники, ГСМ и путевых листов."""

from __future__ import annotations

import sys
import traceback

from PyQt5.QtCore import QLocale, Qt
from PyQt5.QtWidgets import QApplication, QMessageBox

from fleet.db import project_root
from ui.main_window import MainWindow


def _excepthook(exc_type, exc, tb) -> None:
    text = "".join(traceback.format_exception(exc_type, exc, tb))
    log_path = project_root() / "runtime" / "error.log"
    log_path.parent.mkdir(parents=True, exist_ok=True)
    with log_path.open("a", encoding="utf-8") as handle:
        handle.write(text + "\n")
    QMessageBox.critical(None, "Ошибка", str(exc) or exc_type.__name__)


def main() -> None:
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    QLocale.setDefault(QLocale(QLocale.Russian, QLocale.Russia))
    app.setStyle("Fusion")
    app.setApplicationName("Учёт техники, ГСМ и путевых листов")
    sys.excepthook = _excepthook
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())


if __name__ == "__main__":
    main()
