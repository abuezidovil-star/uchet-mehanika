# -*- coding: utf-8 -*-
"""Единый журнал приложения: ``runtime/app.log``, ротация 5 файлов по 1 МБ.

В исходниках логирование разрозненное: C пишет traceback в ``runtime/error.log``
через ``excepthook`` (``main.py:15-21``), D ведёт текстовый «ход работы» в окне,
A и B не логируют вовсе, а в пяти местах стоит ``except Exception: pass``
(V-08.11) — ошибки исчезают без следа. Здесь один файл на всё приложение.

Ротация: ``app.log`` + 4 архива (``app.log.1``…``app.log.4``), по 1 МБ каждый,
итого 5 файлов, как и требует постановка.

Python 3.8, только стандартная библиотека.
"""

import logging
import logging.handlers
import os
import sys
import threading
from typing import Optional

from . import paths

__all__ = [
    "BACKUP_COUNT",
    "LOG_FILENAME",
    "MAX_BYTES",
    "get_logger",
    "install_excepthook",
    "log_path",
    "setup_logging",
]


LOG_FILENAME = "app.log"
#: 1 МБ на файл.
MAX_BYTES = 1024 * 1024
#: app.log + 4 архива = 5 файлов.
BACKUP_COUNT = 4

LOGGER_NAME = "uchet"
_FORMAT = "%(asctime)s %(levelname)-8s %(name)s: %(message)s"
_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"

_lock = threading.Lock()
_configured = False


def log_path():
    # type: () -> str
    return os.path.join(paths.runtime_dir(), LOG_FILENAME)


def setup_logging(level=logging.INFO, to_console=None, filename=None):
    # type: (int, Optional[bool], Optional[str]) -> logging.Logger
    """Настраивает корневой логгер приложения. Повторные вызовы безопасны."""
    global _configured
    with _lock:
        logger = logging.getLogger(LOGGER_NAME)
        target = filename or log_path()
        if _configured:
            logger.setLevel(level)
            return logger
        directory = os.path.dirname(target)
        if directory and not os.path.isdir(directory):
            os.makedirs(directory)
        logger.setLevel(level)
        logger.propagate = False
        handler = logging.handlers.RotatingFileHandler(
            target,
            maxBytes=MAX_BYTES,
            backupCount=BACKUP_COUNT,
            encoding="utf-8",
            delay=True,
        )
        handler.setFormatter(logging.Formatter(_FORMAT, _DATE_FORMAT))
        logger.addHandler(handler)
        if to_console is None:
            to_console = not getattr(sys, "frozen", False)
        if to_console and sys.stderr is not None:
            console = logging.StreamHandler(sys.stderr)
            console.setFormatter(logging.Formatter(_FORMAT, _DATE_FORMAT))
            console.setLevel(max(level, logging.WARNING))
            logger.addHandler(console)
        _configured = True
        return logger


def get_logger(name=None):
    # type: (Optional[str]) -> logging.Logger
    """Логгер раздела: ``get_logger("gsm")`` → ``uchet.gsm``."""
    setup_logging()
    if not name:
        return logging.getLogger(LOGGER_NAME)
    return logging.getLogger("%s.%s" % (LOGGER_NAME, name))


def reset_for_tests():
    # type: () -> None
    """Снимает настройку логирования (нужно тестам со сменой корня)."""
    global _configured
    with _lock:
        logger = logging.getLogger(LOGGER_NAME)
        for handler in list(logger.handlers):
            logger.removeHandler(handler)
            try:
                handler.close()
            except (OSError, ValueError):
                pass
        _configured = False


def install_excepthook():
    # type: () -> None
    """Пишет необработанные исключения в журнал вместо тихой потери."""
    previous = sys.excepthook

    def hook(exc_type, exc_value, exc_traceback):
        if issubclass(exc_type, KeyboardInterrupt):
            previous(exc_type, exc_value, exc_traceback)
            return
        get_logger().critical(
            "Необработанная ошибка", exc_info=(exc_type, exc_value, exc_traceback)
        )
        previous(exc_type, exc_value, exc_traceback)

    sys.excepthook = hook
