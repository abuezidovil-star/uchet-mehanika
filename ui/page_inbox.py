# -*- coding: utf-8 -*-
"""Окно «Приём документов»: закинуть всё подряд и разложить по полкам."""

import os

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMessageBox,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core import daily_store
from core import db as core_db
from core import inbox
from ui.page_parts import _put, _table


_FILTER = (
    "Документы (*.xlsx *.xlsm *.xls *.xlsb *.csv *.docx *.doc *.pdf "
    "*.jpg *.jpeg *.png *.tif *.tiff *.txt);;Все файлы (*.*)"
)


def _short(text, limit=80):
    text = str(text or "")
    return text if len(text) <= limit else text[: limit - 1] + "…"


class InboxDialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self._rows = []
        self.setWindowTitle("Приём документов — разложить по полкам")
        self.setMinimumSize(1450, 760)
        self.setAcceptDrops(True)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        head = QHBoxLayout()
        title = QLabel("Приём документов")
        title.setStyleSheet("font-size:15pt; font-weight:600;")
        head.addWidget(title)
        head.addWidget(
            QLabel(
                "Закиньте файлы или папку — программа сама определит, "
                "что это, разложит по разделам и проверит, что данные "
                "легли в нужное место."
            )
        )
        head.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        head.addWidget(close)
        layout.addLayout(head)

        self.tabs = QTabWidget()
        layout.addWidget(self.tabs, 1)
        self.tabs.addTab(self._build_queue(), "Очередь")
        self.tabs.addTab(self._build_summary(), "Свод по базе")
        self._refresh_summary()

    # ------------------------------------------------------------------
    def _build_queue(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(6, 6, 6, 6)
        drop = QFrame()
        drop.setObjectName("inboxDrop")
        drop.setStyleSheet(
            "QFrame#inboxDrop { background:#f8f5ec; border:2px dashed #b9ae93; "
            "border-radius:6px; }"
        )
        drop_layout = QHBoxLayout(drop)
        drop_layout.setContentsMargins(14, 10, 14, 10)
        drop_layout.addWidget(
            QLabel(
                "Перетащите сюда файлы или папку с документами "
                "(Excel, Word, PDF, сканы). Оригиналы сохраняются в "
                "«data\\inbox\\processed»."
            )
        )
        drop_layout.addStretch(1)
        add_files = QPushButton("Выбрать файлы")
        add_files.clicked.connect(self._choose_files)
        add_folder = QPushButton("Выбрать папку")
        add_folder.clicked.connect(self._choose_folder)
        drop_layout.addWidget(add_files)
        drop_layout.addWidget(add_folder)
        layout.addWidget(drop)
        self.table = _table(
            ["Файл", "Распознано", "Куда", "Статус", "Проверка", "Итог"]
        )
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setColumnWidth(0, 300)
        self.table.setColumnWidth(1, 230)
        self.table.setColumnWidth(2, 170)
        self.table.setColumnWidth(3, 130)
        self.table.setColumnWidth(4, 150)
        self.table.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.table, 1)
        buttons = QHBoxLayout()
        run_all = QPushButton("Разобрать всё")
        run_all.setObjectName("primary")
        run_all.clicked.connect(lambda: self._process(only_selected=False))
        run_sel = QPushButton("Разобрать выбранное")
        run_sel.clicked.connect(lambda: self._process(only_selected=True))
        change = QPushButton("Изменить тип")
        change.clicked.connect(self._change_kind)
        remove = QPushButton("Убрать")
        remove.clicked.connect(self._remove_selected)
        clear = QPushButton("Очистить")
        clear.clicked.connect(self._clear)
        buttons.addWidget(run_all)
        buttons.addWidget(run_sel)
        buttons.addWidget(change)
        buttons.addWidget(remove)
        buttons.addWidget(clear)
        buttons.addStretch(1)
        self.auto_replace = QCheckBox(
            "Заменять заполненные месяцы ежедневника данными из файла"
        )
        self.auto_replace.setChecked(True)
        self.auto_replace.setToolTip(
            "Если снять галочку, программа спросит подтверждение перед заменой."
        )
        buttons.addWidget(self.auto_replace)
        layout.addLayout(buttons)
        return page

    def _build_summary(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(6, 6, 6, 6)
        top = QHBoxLayout()
        top.addWidget(
            QLabel(
                "Что уже есть в базе после разбора и последние загрузки."
            )
        )
        top.addStretch(1)
        export = QPushButton("Выгрузить свод в Excel")
        export.setObjectName("primary")
        export.clicked.connect(self._export_summary)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self._refresh_summary)
        top.addWidget(export)
        top.addWidget(refresh)
        layout.addLayout(top)
        self.summary_table = _table(["Показатель", "Количество"])
        self.summary_table.setMaximumHeight(330)
        layout.addWidget(self.summary_table)
        layout.addWidget(QLabel("Последние загрузки:"))
        self.imports_table = _table(
            ["Дата", "Файл", "Тип", "Куда", "Строк", "Пропущено", "Замечания"]
        )
        self.imports_table.setColumnWidth(1, 260)
        self.imports_table.setColumnWidth(2, 220)
        self.imports_table.setColumnWidth(3, 180)
        self.imports_table.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.imports_table, 1)
        return page

    # ------------------------------------------------------------------
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super(InboxDialog, self).dragEnterEvent(event)

    def dropEvent(self, event):
        paths = []
        for url in event.mimeData().urls():
            if url.isLocalFile():
                paths.append(url.toLocalFile())
        if paths:
            self._add_paths(paths)
        event.acceptProposedAction()

    def _choose_files(self):
        paths, _selected = QFileDialog.getOpenFileNames(
            self, "Выбрать документы", "", _FILTER
        )
        if paths:
            self._add_paths(paths)

    def _choose_folder(self):
        folder = QFileDialog.getExistingDirectory(
            self, "Выбрать папку с документами"
        )
        if folder:
            self._add_paths([folder])

    def _add_paths(self, paths):
        existing = {row["path"] for row in self._rows}
        found = []
        for path in paths:
            if os.path.isdir(path):
                for root, dirs, files in os.walk(path):
                    dirs[:] = [
                        item for item in dirs
                        if not item.startswith(".") and item != "__pycache__"
                    ]
                    for name in files:
                        if name.startswith("~$") or name.startswith("."):
                            continue
                        if os.path.splitext(name)[1].lower() not in inbox._SUPPORTED:
                            continue
                        full = os.path.join(root, name)
                        if full not in existing:
                            existing.add(full)
                            found.append(full)
            elif os.path.isfile(path) and path not in existing:
                existing.add(path)
                found.append(path)
        if not found:
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            for path in found:
                try:
                    info = inbox.detect(self.conn, path)
                except Exception as exc:  # noqa: BLE001
                    info = {
                        "kind": "unknown",
                        "title": inbox.KIND_TITLES["unknown"],
                        "section": "Не распознано",
                        "note": "Ошибка распознавания: %s" % exc,
                    }
                self._rows.append(
                    {
                        "path": path,
                        "name": os.path.basename(path),
                        "kind": info["kind"],
                        "title": info["title"],
                        "section": info["section"],
                        "note": info.get("note", ""),
                        "status": "ждёт разбора",
                        "check": "",
                        "result": "",
                    }
                )
                QApplication.processEvents()
        finally:
            QApplication.restoreOverrideCursor()
        self._redraw()

    def _redraw(self):
        self.table.setRowCount(len(self._rows))
        for index, row in enumerate(self._rows):
            item = _put(self.table, index, 0, row["name"])
            item.setToolTip(row["path"])
            _put(self.table, index, 1, row["title"])
            _put(self.table, index, 2, row["section"])
            _put(self.table, index, 3, row["status"])
            _put(self.table, index, 4, row["check"])
            item = _put(self.table, index, 5, row["result"])
            item.setToolTip(row.get("note", ""))

    def _selected_rows(self):
        indexes = sorted(
            {index.row() for index in self.table.selectionModel().selectedRows()}
        )
        return [self._rows[index] for index in indexes if index < len(self._rows)]

    def _change_kind(self):
        rows = self._selected_rows()
        if not rows:
            QMessageBox.information(
                self, "Приём документов", "Выберите строку в очереди."
            )
            return
        labels = [title for _code, title in inbox.KIND_OPTIONS if _code != "auto"]
        codes = [code for code, _title in inbox.KIND_OPTIONS if code != "auto"]
        current = rows[0]["kind"]
        current_index = codes.index(current) if current in codes else 0
        selected, ok = QInputDialog.getItem(
            self,
            "Изменить тип",
            "Куда направить файл «%s»?" % rows[0]["name"],
            labels,
            current_index,
            False,
        )
        if not ok:
            return
        code = codes[labels.index(selected)]
        for row in rows:
            row["kind"] = code
            row["title"] = inbox.KIND_TITLES[code]
            row["section"] = inbox.KIND_SECTIONS.get(code, "")
            row["status"] = "тип изменён"
            row["check"] = ""
            row["result"] = ""
        self._redraw()

    def _remove_selected(self):
        selected = {row["path"] for row in self._selected_rows()}
        self._rows = [row for row in self._rows if row["path"] not in selected]
        self._redraw()

    def _clear(self):
        self._rows = []
        self._redraw()

    def _process(self, only_selected):
        rows = self._selected_rows() if only_selected else list(self._rows)
        if not rows:
            QMessageBox.information(
                self, "Приём документов", "Очередь пуста."
            )
            return
        total_ok = total_skip = total_err = 0
        errors = []
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            for index, row in enumerate(rows, 1):
                result = inbox.process(
                    self.conn, row["path"], row["kind"] or "auto"
                )
                if result["status"] == "needs_replace":
                    months_text = ", ".join(
                        daily_store.month_label(year, month)
                        for year, month in result.get("months", [])
                    )
                    if self.auto_replace.isChecked():
                        answer = QMessageBox.Yes
                    else:
                        answer = QMessageBox.question(
                            self,
                            "Замена ежедневника",
                            "В базе уже есть данные за %s.\n\n"
                            "Заменить их данными из файла «%s»?"
                            % (months_text or "этот месяц", row["name"]),
                            QMessageBox.Yes | QMessageBox.No,
                            QMessageBox.No,
                        )
                    if answer != QMessageBox.Yes:
                        row["status"] = "не заменено"
                        row["check"] = "—"
                        row["result"] = "замена отменена, база не менялась"
                        row["note"] = "Замена отменена пользователем."
                        self._redraw()
                        continue
                    result = inbox.process(
                        self.conn,
                        row["path"],
                        row["kind"] or "auto",
                        replace=True,
                    )
                row["kind"] = result["kind"]
                row["title"] = result["title"]
                row["section"] = result["section"]
                row["status"] = {
                    "ok": "готово",
                    "partial": "готово с замечаниями",
                    "archived": "в архиве",
                    "unrecognized": "не распознан",
                    "error": "ошибка",
                    "nochange": "без изменений",
                    "needs_replace": "нужна замена",
                }.get(result["status"], result["status"])
                parts = []
                if result.get("changed"):
                    parts.append("изменено: %d" % result["changed"])
                if result.get("inserted"):
                    parts.append("добавлено: %d" % result["inserted"])
                if (
                    result["rows_ok"]
                    and not result.get("expected")
                    and not result.get("changed")
                    and not result.get("inserted")
                ):
                    parts.append("добавлено: %d" % result["rows_ok"])
                if result["rows_skipped"]:
                    parts.append("пропущено: %d" % result["rows_skipped"])
                if result["errors"]:
                    parts.append("ошибок: %d" % len(result["errors"]))
                if result.get("expected"):
                    row["check"] = "совпало %d из %d" % (
                        result.get("verified", 0),
                        result["expected"],
                    )
                else:
                    row["check"] = "—"
                row["result"] = "; ".join(parts) or _short(
                    result["message"], 90
                )
                row["note"] = result["message"]
                total_ok += int(result["rows_ok"] or 0)
                total_skip += int(result["rows_skipped"] or 0)
                total_err += len(result["errors"] or [])
                if result["errors"]:
                    errors.extend(
                        "%s: %s" % (row["name"], item)
                        for item in result["errors"]
                    )
                self._redraw()
                self.table.selectRow(self._rows.index(row))
                QApplication.processEvents()
        finally:
            QApplication.restoreOverrideCursor()
        self._refresh_summary()
        window = self.parent()
        refresh_all = getattr(window, "refresh_all", None)
        if callable(refresh_all):
            try:
                refresh_all()
            except Exception:  # noqa: BLE001
                pass
        text = (
            "Разобрано файлов: %d.\nДобавлено строк: %d; пропущено: %d; "
            "ошибок: %d."
            % (len(rows), total_ok, total_skip, total_err)
        )
        if errors:
            text += "\n\n" + "\n".join(errors[:8])
        QMessageBox.information(self, "Приём документов", text)

    # ------------------------------------------------------------------
    def _refresh_summary(self):
        counts = inbox.summary_counts(self.conn)
        self.summary_table.setRowCount(len(counts))
        for index, row in enumerate(counts):
            _put(self.summary_table, index, 0, row["title"])
            _put(self.summary_table, index, 1, str(row["count"]), right=True)
        imports = inbox.recent_imports(self.conn, limit=40)
        self.imports_table.setRowCount(len(imports))
        for index, row in enumerate(imports):
            _put(self.imports_table, index, 0, str(row["created_at"] or "")[:16])
            item = _put(self.imports_table, index, 1, row["filename"])
            item.setToolTip(row["filename"])
            _put(self.imports_table, index, 2, row["kind"])
            _put(self.imports_table, index, 3, row["section"])
            _put(self.imports_table, index, 4, str(row["rows_ok"]), right=True)
            _put(self.imports_table, index, 5, str(row["rows_skipped"]), right=True)
            warning = _put(self.imports_table, index, 6, _short(row["warnings"], 120))
            warning.setToolTip(row["warnings"] or "")
        self.tabs.setTabText(1, "Свод по базе")

    def _export_summary(self):
        documents = os.path.join(
            os.path.expanduser("~"), "Documents", "Учёт механика",
            "Приём документов",
        )
        os.makedirs(documents, exist_ok=True)
        default = os.path.join(
            documents,
            "Свод по базе %s.xlsx" % os.path.basename(
                __import__("datetime").date.today().isoformat()
            ),
        )
        path, _selected = QFileDialog.getSaveFileName(
            self, "Выгрузить свод", default, "Книга Excel (*.xlsx)"
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            inbox.export_summary(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Свод", str(exc))
            return
        QMessageBox.information(self, "Свод", "Свод сохранён:\n%s" % path)


__all__ = ["InboxDialog"]
