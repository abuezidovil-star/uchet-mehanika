# -*- coding: utf-8 -*-
"""Точка входа объединённого приложения учёта АТП."""

import sys


def main(argv=None):
    from PyQt5.QtWidgets import QApplication

    from core.bootstrap import configure_unified_app
    from ui import styles
    from ui.main_window import UchetMainWindow

    configure_unified_app()
    styles.enable_high_dpi()
    app = QApplication(argv if argv is not None else sys.argv)
    styles.apply_theme(app, styles.DEFAULT_THEME)
    window = UchetMainWindow()
    app.aboutToQuit.connect(window._stop_backup_scheduler)
    window.show()
    # Если программу запустили из ярлыка, окно должно оказаться на переднем
    # плане, а не за другими окнами.
    window.raise_()
    window.activateWindow()
    return app.exec_()


def _log_crash(text):
    # type: (str) -> None
    """Ошибка остаётся в журнале, даже если окно консоли закроют позже."""
    try:
        from core.deps import write_install_log

        write_install_log(text)
    except Exception:
        sys.stderr.write(text + "\n")


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception:
        import traceback

        details = traceback.format_exc()
        sys.stderr.write(details + "\n")
        _log_crash(details)
        sys.exit(1)
