"""Вкладка «Отчёты ГСМ» — перенос окна проекта D с Tkinter на PyQt5.

Поведение повторяет ``sources/D_gsm_report/код/программа.py`` один в один:
выбор ежедневного ГСМ (кнопкой или перетаскиванием), список найденных
единиц техники, сборка двух отчётов с прогрессом, журнал ошибок в Excel,
тёмная панель «Ход работы» и окно истории запусков.

Что изменилось по сравнению с оригиналом и почему:

* ``queue.Queue`` и два таймера ``after`` заменены на ``QThread`` с
  сигналами (см. :class:`ui.report_backend.ReportWorker`);
* ``windnd.hook_dropfiles`` — на ``setAcceptDrops`` и события перетаскивания;
* ``os.startfile`` — на ``QDesktopServices``;
* список единиц техники из форматированного текста стал таблицей;
* цвета и шрифты берутся из :mod:`ui.styles`, в коде их нет.

Наружу вкладка отдаёт :meth:`ReportPage.set_source_file` и
:meth:`ReportPage.refresh`: путь к файлу может прийти и от общей кнопки
«Загрузить документ» на верхней панели окна.
"""

import os
import sys

from PyQt5.QtCore import QTimer, Qt
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QDialogButtonBox,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

try:  # запуск как модуль пакета
    from . import icons, report_backend, styles
except ImportError:  # запуск файлом: python ui/page_report.py
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    from ui import icons, report_backend, styles


SUFFIXES = (".xlsx", ".xlsm")

UNIT_HEADERS = (
    "Лист",
    "Госномер",
    "Остаток",
    "Приход",
    "Расход",
    "Конец",
    "Км",
    "Мото",
    "ДЭС",
)

HISTORY_HEADERS = ("Дата", "Время", "Файл", "Ед.", "Ок", "Ош", "Пр", "Период")

UNITS_HINT = "(техника появится после сборки)"


def _log_color(line):
    """Цвет строки лога по её префиксу — префиксы ставит ``LogBook``."""
    theme = styles.current_theme()
    text = line.lstrip()
    if text.startswith("X ОШИБКА"):
        return theme["log_error"]
    if text.startswith("! ПРЕДУПРЕЖДЕНИЕ"):
        return theme["log_warn"]
    if text.startswith("→"):
        return theme["log_ok"]
    if line.startswith("    ") or text.startswith("="):
        return theme["log_muted"]
    return theme["log_text"]


def _log_html(line):
    escaped = (
        line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    )
    # Отступы LogBook («  → », «    ») в HTML схлопываются, возвращаем их.
    stripped = escaped.lstrip(" ")
    indent = "&nbsp;" * (len(escaped) - len(stripped))
    return '<span style="color:%s;">%s%s</span>' % (
        _log_color(line),
        indent,
        stripped or "&nbsp;",
    )


def _table(headers):
    table = QTableWidget(0, len(headers))
    table.setHorizontalHeaderLabels(list(headers))
    table.setAlternatingRowColors(True)
    table.setSelectionBehavior(QAbstractItemView.SelectRows)
    table.setSelectionMode(QAbstractItemView.SingleSelection)
    table.setEditTriggers(QAbstractItemView.NoEditTriggers)
    table.setShowGrid(False)
    table.setWordWrap(False)
    table.verticalHeader().setVisible(False)
    table.verticalHeader().setDefaultSectionSize(26)
    header = table.horizontalHeader()
    header.setStretchLastSection(True)
    header.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    return table


def _fill_table(table, rows, numeric=()):
    """Заполнить таблицу; столбцы из ``numeric`` выравниваются по правому краю."""
    numeric = set(numeric)
    table.setRowCount(len(rows))
    for row_index, row in enumerate(rows):
        for column_index, value in enumerate(row):
            item = QTableWidgetItem("" if value is None else str(value))
            if column_index in numeric:
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            table.setItem(row_index, column_index, item)
    table.resizeColumnsToContents()
    header = table.horizontalHeader()
    # Последний столбец оставляем растянутым (stretchLastSection), иначе
    # таблица всегда просит горизонтальную прокрутку.
    for column_index in range(table.columnCount() - 1):
        header.setSectionResizeMode(column_index, QHeaderView.Interactive)
        width = min(240, max(64, table.columnWidth(column_index) + 12))
        table.setColumnWidth(column_index, width)


class HistoryDialog(QDialog):
    """Окно истории запусков (в оригинале — ``tk.Toplevel`` с текстом)."""

    def __init__(self, items, parent=None):
        super(HistoryDialog, self).__init__(parent)
        self.setWindowTitle("История запусков")
        self.resize(900, 460)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(10)

        caption = QLabel("История запусков")
        caption.setObjectName("sectionTitle")
        layout.addWidget(caption)

        if items:
            table = _table(HISTORY_HEADERS)
            rows = []
            for item in items:
                rows.append(
                    (
                        item.get("date", ""),
                        item.get("time", ""),
                        item.get("file_name", ""),
                        item.get("units_count", 0),
                        "да" if item.get("ok") else "нет",
                        item.get("errors", 0),
                        item.get("warnings", 0),
                        item.get("period", ""),
                    )
                )
            _fill_table(table, rows, numeric=(3, 4, 5, 6))
            layout.addWidget(table, 1)
        else:
            empty = QLabel(
                "История пуста. После первой сборки записи появятся в {0}.".format(
                    report_backend.HISTORY_NAME
                )
            )
            empty.setObjectName("muted")
            empty.setWordWrap(True)
            layout.addWidget(empty, 1)

        buttons = QDialogButtonBox(QDialogButtonBox.Close)
        buttons.button(QDialogButtonBox.Close).setText("Закрыть")
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)


class ReportPage(QWidget):
    """Вкладка «Отчёты ГСМ»."""

    def __init__(self, parent=None):
        super(ReportPage, self).__init__(parent)
        self.setObjectName("page")
        self.setAcceptDrops(True)

        self._source = ""
        self._worker = None
        self._result = {}

        report_backend.prepare_dirs()
        self._build()
        self.refresh()
        # Оригинал искал ежедневник в папке программы через after(200, ...).
        QTimer.singleShot(200, self._try_autoload)

    # -- построение -----------------------------------------------------
    def _build(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 14, 14, 14)
        layout.setSpacing(10)

        title = QLabel("Отчёты ГСМ")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        hint = QLabel(
            "Выберите файл → «Сделать отчёты». "
            "Старые файлы в папке «результаты» удаляются сами."
        )
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        layout.addWidget(hint)

        self.lbl_out_dir = QLabel("")
        self.lbl_out_dir.setObjectName("muted")
        self.lbl_out_dir.setWordWrap(True)
        layout.addWidget(self.lbl_out_dir)

        layout.addWidget(self._file_box())
        layout.addWidget(self._units_box())
        layout.addLayout(self._actions_row())
        layout.addLayout(self._progress_row())

        self.lbl_status = QLabel("Ожидание файла…")
        self.lbl_status.setObjectName("muted")
        layout.addWidget(self.lbl_status)

        layout.addWidget(self._log_box(), 1)

    def _file_box(self):
        box = QGroupBox("Файл загрузки")
        row = QHBoxLayout(box)
        row.setSpacing(8)
        self.ed_file = QLineEdit()
        self.ed_file.setReadOnly(True)
        self.ed_file.setPlaceholderText(
            "Перетащите сюда ежедневный ГСМ (.xlsx) или загрузите через «Загрузить документ»"
        )
        row.addWidget(self.ed_file, 1)
        return box

    def _units_box(self):
        box = QGroupBox("Найденные единицы техники")
        column = QVBoxLayout(box)
        column.setContentsMargins(10, 8, 10, 10)

        self.units_stack = QStackedWidget()
        self.lbl_units = QLabel(UNITS_HINT)
        self.lbl_units.setObjectName("muted")
        self.lbl_units.setAlignment(Qt.AlignTop | Qt.AlignLeft)
        self.lbl_units.setWordWrap(True)
        self.tbl_units = _table(UNIT_HEADERS)
        self.units_stack.addWidget(self.lbl_units)
        self.units_stack.addWidget(self.tbl_units)
        self.units_stack.setMinimumHeight(132)
        column.addWidget(self.units_stack)
        return box

    def _actions_row(self):
        row = QHBoxLayout()
        row.setSpacing(8)

        self.btn_run = QPushButton("Сделать отчёты")
        self.btn_run.setObjectName("primary")
        icons.bind(self.btn_run, "refresh", 16, on_accent=True)
        self.btn_run.clicked.connect(self.start_run)
        row.addWidget(self.btn_run)

        self.btn_out = QPushButton("Открыть готовые")
        self.btn_out.setEnabled(False)
        self.btn_out.clicked.connect(self.open_out)
        row.addWidget(self.btn_out)

        self.btn_journal = QPushButton("Журнал Excel")
        self.btn_journal.setEnabled(False)
        icons.bind(self.btn_journal, "export", 16)
        self.btn_journal.clicked.connect(self.open_journal)
        row.addWidget(self.btn_journal)

        self.btn_clear = QPushButton("Очистить лог")
        self.btn_clear.clicked.connect(self.clear_log)
        row.addWidget(self.btn_clear)

        self.btn_history = QPushButton("История…")
        self.btn_history.clicked.connect(self.show_history)
        row.addWidget(self.btn_history)

        row.addStretch(1)
        return row

    def _progress_row(self):
        row = QHBoxLayout()
        row.setSpacing(10)
        self.progress = QProgressBar()
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        # Проценты отдельной подписью: текст внутри полосы попадает и на
        # залитую, и на пустую часть — так советует ui/styles.py.
        self.progress.setTextVisible(False)
        row.addWidget(self.progress, 1)
        self.lbl_percent = QLabel("0%")
        self.lbl_percent.setObjectName("sectionTitle")
        self.lbl_percent.setMinimumWidth(48)
        self.lbl_percent.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        row.addWidget(self.lbl_percent)
        return row

    def _log_box(self):
        box = QGroupBox("Ход работы")
        column = QVBoxLayout(box)
        column.setContentsMargins(10, 8, 10, 10)
        self.log = QPlainTextEdit()
        self.log.setObjectName("logPanel")
        self.log.setReadOnly(True)
        self.log.setFont(styles.log_font())
        self.log.setMinimumHeight(180)
        self.log.setLineWrapMode(QPlainTextEdit.NoWrap)
        column.addWidget(self.log)
        return box

    # -- публичный интерфейс вкладки ------------------------------------
    def set_source_file(self, path, announce=True):
        """Задать файл ежедневного ГСМ. Вызывается и общей кнопкой окна.

        Возвращает ``True``, если файл принят. Проверка расширения и текст
        предупреждения — как в оригинале (``set_file``).
        """
        path = str(path or "")
        if os.path.splitext(path)[1].lower() not in SUFFIXES:
            if announce:
                QMessageBox.warning(self, "Файл", "Нужен файл Excel (.xlsx).")
            return False
        self._source = path
        self.ed_file.setText(path)
        self.lbl_status.setText("Выбран: {0}".format(os.path.basename(path)))
        self.append_log("Файл выбран: {0}".format(path))
        self.set_units_text(UNITS_HINT)
        return True

    def refresh(self):
        """Перечитать состояние вкладки: пути и доступность кнопок."""
        self.lbl_out_dir.setText(
            "Отчёты сохраняются здесь: {0}".format(report_backend.RESULTS_DIR)
        )
        journal = report_backend.journal_path()
        if journal.exists():
            self.btn_journal.setEnabled(True)
        results = report_backend.RESULTS_DIR
        if results.exists() and any(results.iterdir()):
            self.btn_out.setEnabled(True)

    def source_file(self):
        return self._source

    def last_result(self):
        return dict(self._result)

    # -- перетаскивание файла -------------------------------------------
    def _dropped_path(self, event):
        data = event.mimeData()
        if not data.hasUrls():
            return ""
        urls = data.urls()
        if not urls:
            return ""
        path = urls[0].toLocalFile()
        if os.path.splitext(path)[1].lower() not in SUFFIXES:
            return ""
        return path

    def dragEnterEvent(self, event):
        if self._dropped_path(event):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event):
        if self._dropped_path(event):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event):
        path = self._dropped_path(event)
        if not path:
            event.ignore()
            return
        event.acceptProposedAction()
        self.set_source_file(path)

    # -- лог и список техники -------------------------------------------
    def append_log(self, text):
        self.log.appendHtml(_log_html(str(text)))
        bar = self.log.verticalScrollBar()
        bar.setValue(bar.maximum())

    def clear_log(self):
        self.log.clear()
        self.append_log("Лог очищен.")

    def set_units_text(self, text):
        self.lbl_units.setText(text)
        self.units_stack.setCurrentWidget(self.lbl_units)

    def show_units(self, units):
        if not units:
            self.set_units_text("Единицы не найдены")
            return
        rows = []
        for unit in units:
            rows.append(
                (
                    unit.get("sheet"),
                    unit.get("plate") or "—",
                    unit.get("start_fuel"),
                    unit.get("income"),
                    unit.get("spend"),
                    unit.get("end_fuel"),
                    unit.get("km"),
                    unit.get("moto"),
                    "ДЭС" if unit.get("is_des") else "",
                )
            )
        _fill_table(self.tbl_units, rows, numeric=range(2, 8))
        self.units_stack.setCurrentWidget(self.tbl_units)

    def set_progress(self, percent, message=""):
        percent = max(0, min(100, int(percent)))
        self.progress.setValue(percent)
        self.lbl_percent.setText("{0}%".format(percent))
        if message:
            self.lbl_status.setText(message)

    # -- действия кнопок -------------------------------------------------
    def start_run(self):
        if self._worker is not None and self._worker.isRunning():
            return
        source = (self._source or "").strip()
        if not source:
            QMessageBox.information(
                self, "Файл", "Сначала выберите файл ежедневного ГСМ."
            )
            return
        if not os.path.exists(source):
            QMessageBox.critical(self, "Файл", "Файл не найден:\n{0}".format(source))
            return

        self._result = {}
        self.btn_run.setEnabled(False)
        self.set_progress(0, "Идёт сборка…")
        self.append_log("")
        self.append_log("=" * 48)
        self.append_log("Старт сборки…")

        worker = report_backend.ReportWorker(source, parent=self)
        worker.message.connect(self.append_log)
        worker.progress.connect(self.set_progress)
        worker.done.connect(self._on_done)
        worker.finished.connect(worker.deleteLater)
        self._worker = worker
        worker.start()

    def _on_done(self, result):
        self._worker = None
        self._result = result or {}
        self.btn_run.setEnabled(True)
        self.show_units(self._result.get("units") or [])
        ok = bool(self._result.get("ok"))
        self.set_progress(100, "Готово" if ok else "Ошибка")

        errors = self._result.get("errors", 0)
        warnings = self._result.get("warnings", 0)
        if ok:
            self.lbl_status.setText(
                "Готово. Ошибок: {0}, предупреждений: {1}".format(errors, warnings)
            )
            self.btn_out.setEnabled(True)
            self.btn_journal.setEnabled(True)
            self.append_log("Готовые файлы:")
            for key in ("gsm", "skf", "journal"):
                if self._result.get(key):
                    self.append_log("  • {0}".format(self._result[key]))
            QMessageBox.information(
                self,
                "Готово",
                "Отчёты собраны.\nЕдиниц: {0}\nОшибок: {1}\nПредупреждений: {2}".format(
                    self._result.get("units_count", 0), errors, warnings
                ),
            )
        else:
            self.lbl_status.setText("Ошибка — откройте журнал")
            self.btn_journal.setEnabled(True)
            QMessageBox.critical(
                self, "Ошибка", "Не удалось собрать отчёты. Смотрите журнал Excel."
            )

    def open_out(self):
        report_backend.prepare_dirs()
        report_backend.open_path(report_backend.RESULTS_DIR)

    def open_journal(self):
        journal = report_backend.journal_path()
        if journal.exists():
            report_backend.open_path(journal)
        else:
            QMessageBox.information(self, "Журнал", "Журнал ещё не создан.")

    def show_history(self):
        HistoryDialog(report_backend.load_history(), self).exec_()

    # -- служебное -------------------------------------------------------
    def _try_autoload(self):
        """Подхватить ежедневник, уже лежащий в папке данных вкладки."""
        try:
            found = report_backend.find_daily_file(report_backend.DATA_DIR)
        except Exception:
            self.append_log(
                "Укажите ежедневный ГСМ (.xlsx) через «Загрузить документ» или перетащите файл сюда."
            )
            return
        if self.set_source_file(found, announce=False):
            self.append_log("В папке уже есть файл: {0}".format(found.name))

    def closeEvent(self, event):
        # Сборка дописывает .xlsx: даём потоку закончить, иначе останется
        # битый файл (в оригинале поток был daemon и умирал на середине).
        worker = self._worker
        if worker is not None and worker.isRunning():
            worker.wait(30000)
        super(ReportPage, self).closeEvent(event)


def main(argv=None):
    """Отдельный запуск вкладки: ``python -m ui.page_report``."""
    import argparse

    from PyQt5.QtWidgets import QApplication

    parser = argparse.ArgumentParser(description="Вкладка «Отчёты ГСМ»")
    parser.add_argument("--theme", default=styles.DEFAULT_THEME, choices=list(styles.THEME_ORDER))
    parser.add_argument("--file", help="сразу подставить файл ежедневного ГСМ")
    args = parser.parse_args(argv if argv is not None else sys.argv[1:])

    styles.enable_high_dpi()
    app = QApplication(sys.argv[:1])
    styles.apply_theme(app, args.theme)
    page = ReportPage()
    page.setWindowTitle("Отчёты ГСМ")
    page.resize(940, 720)
    page.show()
    if args.file:
        page.set_source_file(args.file)
    return app.exec_()


if __name__ == "__main__":
    sys.exit(main())
