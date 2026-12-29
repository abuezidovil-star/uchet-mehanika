"""Адаптер к логике отчётов ГСМ (проект D, ``sources/D_gsm_report/код``).

Логика отчётов не переписывается: модули проекта D подключаются как есть.
Здесь меняются только те вещи, которые нельзя задать снаружи, потому что в
оригинале они прибиты к папке программы:

* куда пишутся отчёты и журнал (``results/gsm_report``);
* где лежат справочник водителей и история запусков (``data/gsm_report``);
* имя файла истории — ``history_gsm_report.json`` вместо ``history.json``
  (в объединённом приложении простое ``history.json`` уже занято проектом C);
* доставка сообщений и прогресса в интерфейс — сигналами ``QThread``
  вместо ``queue.Queue`` и двух таймеров ``after`` из Tkinter.

Имена выходных файлов задаются внутри ``pipeline.run_reports`` и не
трогаются: пути бланков и журнала собираются из имён, которые модуль
объявил сам.

ВРЕМЕННО: корень приложения, открытие файла в проводнике и каталоги
``results``/``data`` ниже — локальные заглушки. Позже они заменяются на
``core.*`` (общие пути и действия объединённой программы), и тогда из этого
модуля останется только подключение пакета ``код``.
"""

import shutil
import sys
import threading
from pathlib import Path

from PyQt5.QtCore import QThread, QUrl, pyqtSignal
from PyQt5.QtGui import QDesktopServices

__all__ = [
    "BLANKS_DIR",
    "CODE_DIR",
    "DATA_DIR",
    "HISTORY_NAME",
    "RESULTS_DIR",
    "ReportWorker",
    "SOURCE_DIR",
    "backend",
    "journal_path",
    "load_history",
    "open_path",
    "prepare_dirs",
]


# ---------------------------------------------------------------------------
# Пути приложения (временная замена core.paths)
# ---------------------------------------------------------------------------

APP_ROOT = Path(__file__).resolve().parent.parent

SOURCE_DIR = APP_ROOT / "sources" / "D_gsm_report"
CODE_DIR = SOURCE_DIR / "код"
BLANKS_DIR = SOURCE_DIR / "бланки"

RESULTS_DIR = APP_ROOT / "results" / "gsm_report"
DATA_DIR = APP_ROOT / "data" / "gsm_report"

HISTORY_NAME = "history_gsm_report.json"
DRIVERS_NAME = "водители.xlsx"


def prepare_dirs():
    """Создать рабочие каталоги вкладки и положить справочник водителей.

    Справочник копируется из исходной поставки один раз: дальше пользователь
    правит уже свою копию в ``data/gsm_report``, а ``sources/`` остаётся
    нетронутым.
    """
    RESULTS_DIR.mkdir(parents=True, exist_ok=True)
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    drivers = DATA_DIR / DRIVERS_NAME
    if not drivers.exists():
        source = SOURCE_DIR / DRIVERS_NAME
        if source.exists():
            try:
                shutil.copyfile(source, drivers)
            except Exception:
                # Нет справочника — pipeline создаст пустой шаблон сам.
                pass
    return RESULTS_DIR


# ---------------------------------------------------------------------------
# Подключение пакета «код» проекта D
# ---------------------------------------------------------------------------

_backend = None
_backend_lock = threading.Lock()


class _Backend(object):
    """Загруженные модули проекта D с подменёнными путями."""

    def __init__(self, pipeline, logbook, history_store, gsm_source):
        self.pipeline = pipeline
        self.logbook = logbook
        self.history_store = history_store
        self.gsm_source = gsm_source


def backend():
    """Импортировать модули проекта D и перенастроить их пути.

    Модули ``код`` импортируют друг друга по коротким именам
    (``from gsm_source import ...``), поэтому каталог добавляется в
    ``sys.path``. Имена модулей латинские, кириллица только в пути — это
    работает и на Windows, если интерпретатор читает пути в UTF-8.
    """
    global _backend
    if _backend is not None:
        return _backend
    with _backend_lock:
        if _backend is not None:
            return _backend
        prepare_dirs()
        code_dir = str(CODE_DIR)
        if code_dir not in sys.path:
            sys.path.insert(0, code_dir)
        import gsm_source
        import history_store
        import logbook
        import pipeline

        # Пути пересобираются из имён, объявленных самим pipeline: так имена
        # бланков и журнала гарантированно совпадают до символа.
        pipeline.ROOT = DATA_DIR
        pipeline.OUT = RESULTS_DIR
        pipeline.BLANKS = BLANKS_DIR
        pipeline.TEMPLATES = dict(
            (key, BLANKS_DIR / Path(value).name)
            for key, value in pipeline.TEMPLATES.items()
        )
        pipeline.JOURNAL = RESULTS_DIR / Path(pipeline.JOURNAL).name
        pipeline.SVC = DATA_DIR
        history_store.HISTORY_NAME = HISTORY_NAME

        _backend = _Backend(pipeline, logbook, history_store, gsm_source)
    return _backend


def journal_path():
    """Путь к журналу ошибок и предупреждений (имя берётся из pipeline)."""
    return Path(backend().pipeline.JOURNAL)


def load_history():
    """Записи истории запусков (свежие сверху, максимум 100 — лимит проекта D)."""
    store = backend().history_store
    return store.load_history(DATA_DIR)


def find_daily_file(folder):
    """Найти ежедневный ГСМ в папке. Бросает ``FileNotFoundError``, если нет."""
    return backend().gsm_source.find_daily_file(Path(folder))


def open_path(path):
    """Открыть файл или папку средствами системы.

    ВРЕМЕННО: в оригинале это ``os.startfile`` (``pipeline.open_path``), что
    работает только на Windows и молча глотает ошибку. Позже переедет в
    ``core.actions``.
    """
    path = Path(path)
    if not path.exists():
        return False
    return bool(QDesktopServices.openUrl(QUrl.fromLocalFile(str(path))))


# ---------------------------------------------------------------------------
# Фоновая сборка
# ---------------------------------------------------------------------------


def _ui_logbook(log_class, on_message):
    """LogBook, который не падает без консоли.

    Оригинальный ``LogBook._emit`` печатает в ``stdout``; под ``pythonw``
    его нет, и печать валит сборку. Текст сообщений тот же.
    """

    class _UiLogBook(log_class):
        def _emit(self, text):
            try:
                print(text, flush=True)
            except Exception:
                pass
            if self.on_message:
                try:
                    self.on_message(text)
                except Exception:
                    pass

    return _UiLogBook(on_message=on_message)


class ReportWorker(QThread):
    """Сборка отчётов в фоне.

    Заменяет ``threading.Thread`` + ``queue.Queue`` + два таймера ``after``
    из Tkinter: строки лога и прогресс уходят сигналами, поток не
    daemon — при закрытии окна сборка успевает дописать ``.xlsx``.
    """

    message = pyqtSignal(str)
    progress = pyqtSignal(int, str)
    done = pyqtSignal(dict)

    def __init__(self, source, parent=None):
        super(ReportWorker, self).__init__(parent)
        self._source = Path(source)

    def _on_progress(self, percent, message=""):
        self.progress.emit(int(percent), str(message or ""))

    def run(self):
        modules = backend()
        log = _ui_logbook(modules.logbook.LogBook, self.message.emit)
        source = self._source
        # Как в оригинале: файл кладётся рядом с данными программы, чтобы
        # его подхватывал автопоиск при следующем запуске.
        try:
            destination = DATA_DIR / source.name
            if source.resolve() != destination.resolve():
                shutil.copy2(str(source), str(destination))
                self.message.emit(
                    "  → Файл скопирован в папку программы: {0}".format(destination.name)
                )
                source = destination
        except Exception as error:
            self.message.emit(
                "  ! Копия не создана ({0}), работаю с исходным файлом".format(error)
            )
        try:
            result = modules.pipeline.run_reports(
                source,
                log=log,
                open_results=False,
                on_progress=self._on_progress,
            )
        except Exception as error:  # pipeline ловит всё сам, это страховка
            self.message.emit("  X ОШИБКА: {0}".format(error))
            result = {"ok": False, "errors": 1, "warnings": 0, "units": []}
        self.done.emit(result or {})
