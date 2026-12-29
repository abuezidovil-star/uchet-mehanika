# -*- coding: utf-8 -*-
"""Окно «Резервные копии»: создать, сохранить в папку, восстановить."""

import datetime
import os

from PyQt5.QtCore import Qt, QUrl
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

from core import backup, db as core_db, paths
from ui.page_parts import _put, _table


def _human_size(size):
    value = float(size or 0)
    for unit in ("Б", "КБ", "МБ", "ГБ"):
        if value < 1024 or unit == "ГБ":
            return "%.0f %s" % (value, unit) if unit == "Б" else "%.1f %s" % (value, unit)
        value /= 1024.0
    return "%.1f ГБ" % value


class BackupDialog(QDialog):
    def __init__(self, conn, parent=None):
        super(BackupDialog, self).__init__(parent)
        self.conn = conn
        self._paths = []
        self.setWindowTitle("Резервные копии")
        self.setMinimumSize(1000, 620)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        head = QHBoxLayout()
        title = QLabel("Резервные копии")
        title.setStyleSheet("font-size:15pt; font-weight:600;")
        head.addWidget(title)
        head.addWidget(
            QLabel(
                "Копируется вся база: машины, водители, ежедневник, ПЛ, "
                "наряды, вложения, маршруты."
            )
        )
        head.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        head.addWidget(close)
        layout.addLayout(head)
        self.info_label = QLabel("")
        self.info_label.setWordWrap(True)
        layout.addWidget(self.info_label)
        top = QHBoxLayout()
        create = QPushButton("Создать копию сейчас")
        create.setObjectName("primary")
        create.clicked.connect(self._create)
        save_as = QPushButton("Сохранить в папку…")
        save_as.clicked.connect(self._save_to_folder)
        restore_file = QPushButton("Восстановить из файла…")
        restore_file.clicked.connect(self._restore_from_file)
        open_folder = QPushButton("Открыть папку с копиями")
        open_folder.clicked.connect(self._open_folder)
        settings = QPushButton("Настройки резервного копирования…")
        settings.clicked.connect(self._open_settings)
        top.addWidget(create)
        top.addWidget(save_as)
        top.addWidget(restore_file)
        top.addWidget(open_folder)
        top.addWidget(settings)
        top.addStretch(1)
        layout.addLayout(top)
        self.table = _table(["Дата", "Тип", "Файл", "Размер"])
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.table.setColumnWidth(0, 150)
        self.table.setColumnWidth(1, 170)
        self.table.setColumnWidth(2, 380)
        self.table.setColumnWidth(3, 100)
        self.table.horizontalHeader().setStretchLastSection(True)
        self.table.doubleClicked.connect(lambda *_: self._restore_selected())
        layout.addWidget(self.table, 1)
        bottom = QHBoxLayout()
        restore = QPushButton("Восстановить выбранную")
        restore.clicked.connect(self._restore_selected)
        delete = QPushButton("Удалить выбранную")
        delete.clicked.connect(self._delete_selected)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self._reload)
        bottom.addWidget(restore)
        bottom.addWidget(delete)
        bottom.addWidget(refresh)
        bottom.addStretch(1)
        self.note = QLabel("")
        bottom.addWidget(self.note)
        layout.addLayout(bottom)
        self._reload()

    # ------------------------------------------------------------------
    def _reload(self):
        self._paths = list(backup.list_backups())
        self.table.setRowCount(len(self._paths))
        for index, path in enumerate(self._paths):
            kind = os.path.basename(os.path.dirname(path))
            try:
                mtime = os.path.getmtime(path)
                stamp = datetime.datetime.fromtimestamp(mtime).strftime(
                    "%d.%m.%Y %H:%M"
                )
            except OSError:
                stamp = ""
            _put(self.table, index, 0, stamp)
            _put(self.table, index, 1, backup.KIND_LABELS.get(kind, kind))
            item = _put(self.table, index, 2, os.path.basename(path))
            item.setToolTip(path)
            _put(
                self.table,
                index,
                3,
                _human_size(os.path.getsize(path) if os.path.isfile(path) else 0),
                right=True,
            )
        db_path = core_db.db_path()
        size = os.path.getsize(db_path) if os.path.isfile(db_path) else 0
        self.info_label.setText(
            "Копий: %d · текущая база: %s · папка: %s"
            % (len(self._paths), _human_size(size), backup.backup_root(conn=self.conn))
        )
        config = backup.read_config(conn=self.conn)
        if config.get("configured"):
            parts = []
            if config.get("auto_enabled"):
                parts.append("каждые %d мин" % int(config.get("interval_minutes") or 30))
            if config.get("daily_enabled"):
                parts.append("ежедневно в %s" % (config.get("daily_time") or "00:00"))
            schedule = ", ".join(parts) if parts else "расписание выключено"
            self.note.setText(
                "Авто: %s. Восстановление — после перезапуска." % schedule
            )
        else:
            self.note.setText(
                "Резервное копирование не настроено — откройте «Настройки…»."
            )

    def _create(self):
        try:
            path = backup.backup_database(kind="manual")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Резервная копия", str(exc))
            return
        self._reload()
        QMessageBox.information(
            self,
            "Резервная копия",
            "Копия создана и проверена:\n%s" % path,
        )

    def _save_to_folder(self):
        documents = os.path.join(
            os.path.expanduser("~"), "Documents", "Учёт механика",
            "Резервные копии",
        )
        os.makedirs(documents, exist_ok=True)
        folder = QFileDialog.getExistingDirectory(
            self, "Куда сохранить копию", documents
        )
        if not folder:
            return
        stamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        target = os.path.join(
            folder, "Учёт механика — копия %s.db" % stamp
        )
        if os.path.exists(target):
            target = os.path.join(
                folder, "Учёт механика — копия %s_2.db" % stamp
            )
        try:
            path = backup.backup_database(kind="manual", dest_path=target)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Резервная копия", str(exc))
            return
        QMessageBox.information(
            self,
            "Резервная копия",
            "Копия сохранена и проверена:\n%s" % path,
        )

    def _restore_from_file(self):
        documents = os.path.join(
            os.path.expanduser("~"), "Documents", "Учёт механика",
            "Резервные копии",
        )
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Выбрать файл резервной копии",
            documents if os.path.isdir(documents) else "",
            "База SQLite (*.db);;Все файлы (*.*)",
        )
        if path:
            self._restore(path)

    def _restore_selected(self):
        row = self.table.currentRow()
        if row < 0 or row >= len(self._paths):
            QMessageBox.information(
                self, "Резервные копии", "Выберите копию в списке."
            )
            return
        self._restore(self._paths[row])

    def _restore(self, path):
        answer = QMessageBox.question(
            self,
            "Восстановление базы",
            "Восстановить базу из копии?\n\n%s\n\n"
            "Текущая база будет сохранена в разделе «Перед восстановлением». "
            "После этого нужно закрыть и снова открыть программу." % path,
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            backup.schedule_restore(path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Восстановление базы", str(exc))
            return
        self._reload()
        QMessageBox.information(
            self,
            "Восстановление базы",
            "Копия подготовлена. Закройте программу и откройте её снова — "
            "база будет восстановлена автоматически.",
        )

    def _delete_selected(self):
        row = self.table.currentRow()
        if row < 0 or row >= len(self._paths):
            return
        path = self._paths[row]
        answer = QMessageBox.question(
            self,
            "Удалить копию",
            "Удалить резервную копию?\n%s" % os.path.basename(path),
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            os.remove(path)
        except OSError as exc:
            QMessageBox.warning(self, "Резервные копии", str(exc))
            return
        self._reload()

    def _open_folder(self):
        folder = backup.backup_root(conn=self.conn)
        os.makedirs(folder, exist_ok=True)
        QDesktopServices.openUrl(QUrl.fromLocalFile(folder))

    def _open_settings(self):
        from ui.backup_settings import BackupSettingsDialog

        BackupSettingsDialog(self.conn, self).exec_()
        self._reload()


__all__ = ["BackupDialog"]
