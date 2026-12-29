# -*- coding: utf-8 -*-
"""Админ → Резервное копирование: первичная настройка и расписание."""

import datetime
import os

from PyQt5.QtCore import QTime, QUrl, Qt
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QCheckBox,
    QDialog,
    QFileDialog,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTimeEdit,
    QVBoxLayout,
)

from core import backup


def _human_size(size):
    value = float(size or 0)
    for unit in ("Б", "КБ", "МБ", "ГБ"):
        if value < 1024 or unit == "ГБ":
            return (
                "%.0f %s" % (value, unit)
                if unit == "Б"
                else "%.1f %s" % (value, unit)
            )
        value /= 1024.0
    return "%.1f ГБ" % value


def _fmt_dt(value):
    if value is None:
        return "ещё не было"
    return value.strftime("%d.%m.%Y %H:%M")


def _time_parts(text):
    try:
        hour, minute = [int(part) for part in str(text or "00:00").split(":")]
        return max(0, min(23, hour)), max(0, min(59, minute))
    except (TypeError, ValueError):
        return 0, 0


class BackupSetupDialog(QDialog):
    """Обязательная первичная настройка: куда сохранять резервные копии."""

    def __init__(self, conn, parent=None):
        super(BackupSetupDialog, self).__init__(parent)
        self.conn = conn
        self.setWindowTitle("Резервное копирование — первый запуск")
        self.setMinimumWidth(640)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(18, 16, 18, 14)
        title = QLabel("Куда сохранять резервные копии?")
        title.setStyleSheet("font-size:15pt; font-weight:600;")
        layout.addWidget(title)
        text = QLabel(
            "Чтобы не потерять данные, укажите папку для резервных копий — "
            "лучше на другом диске или флешке. Туда будут автоматически "
            "сохраняться копии базы, и из любой из них можно восстановиться "
            "и продолжить работу.\n\n"
            "По умолчанию: автосохранение каждые 30 минут и ежедневная "
            "копия в 00:00. Эти параметры можно изменить позже в "
            "«Админ → Резервное копирование»."
        )
        text.setWordWrap(True)
        layout.addWidget(text)
        row = QHBoxLayout()
        self.path_edit = QLineEdit(backup.default_backup_root())
        self.path_edit.setPlaceholderText("Например: D:\\Резервные копии\\Учёт механика")
        browse = QPushButton("Выбрать папку…")
        browse.clicked.connect(self._browse)
        row.addWidget(QLabel("Папка:"))
        row.addWidget(self.path_edit, 1)
        row.addWidget(browse)
        layout.addLayout(row)
        hint = QLabel(
            "Без указания папки программа не запустится — резервное "
            "копирование является обязательным."
        )
        hint.setWordWrap(True)
        hint.setObjectName("muted")
        layout.addWidget(hint)
        buttons = QHBoxLayout()
        buttons.addStretch(1)
        exit_btn = QPushButton("Выход")
        exit_btn.clicked.connect(self.reject)
        save_btn = QPushButton("Сохранить и продолжить")
        save_btn.setObjectName("primary")
        save_btn.setDefault(True)
        save_btn.clicked.connect(self._save)
        buttons.addWidget(exit_btn)
        buttons.addWidget(save_btn)
        layout.addLayout(buttons)

    def _browse(self):
        current = self.path_edit.text().strip() or backup.default_backup_root()
        parent = current if os.path.isdir(current) else os.path.dirname(current)
        folder = QFileDialog.getExistingDirectory(
            self, "Папка для резервных копий", parent
        )
        if folder:
            self.path_edit.setText(folder)

    def _save(self):
        path = self.path_edit.text().strip()
        if not path:
            QMessageBox.warning(self, "Резервное копирование", "Укажите папку для копий.")
            return
        try:
            backup.save_config(
                self.conn,
                path,
                interval_minutes=30,
                daily_time="00:00",
                auto_enabled=True,
                daily_enabled=True,
                migrate_local=True,
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Резервное копирование", str(exc))
            return
        self.accept()


class BackupSettingsDialog(QDialog):
    """Настройки резервного копирования из верхнего меню «Админ»."""

    def __init__(self, conn, parent=None):
        super(BackupSettingsDialog, self).__init__(parent)
        self.conn = conn
        self.setWindowTitle("Админ → Резервное копирование")
        self.setMinimumSize(760, 560)
        self._build()
        self._load()

    def _build(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(14, 12, 14, 12)
        head = QHBoxLayout()
        title = QLabel("Резервное копирование")
        title.setStyleSheet("font-size:15pt; font-weight:600;")
        head.addWidget(title)
        head.addWidget(
            QLabel(
                "Копируется вся база: машины, водители, ежедневник, ПЛ, "
                "наряды, вложения, маршруты."
            )
        )
        head.addStretch(1)
        layout.addLayout(head)

        place = QGroupBox("Место хранения резервных копий")
        place_layout = QVBoxLayout(place)
        row = QHBoxLayout()
        self.path_edit = QLineEdit()
        self.path_edit.setPlaceholderText("Папка на другом диске или флешке")
        browse = QPushButton("Выбрать папку…")
        browse.clicked.connect(self._browse)
        open_folder = QPushButton("Открыть")
        open_folder.clicked.connect(self._open_folder)
        row.addWidget(self.path_edit, 1)
        row.addWidget(browse)
        row.addWidget(open_folder)
        place_layout.addLayout(row)
        place_hint = QLabel(
            "Лучше выбрать папку на другом диске/флешке: при поломке "
            "системного диска копии останутся целы. Старые локальные копии "
            "переносятся сюда при первой настройке."
        )
        place_hint.setWordWrap(True)
        place_hint.setObjectName("muted")
        place_layout.addWidget(place_hint)
        layout.addWidget(place)

        schedule = QGroupBox("Расписание")
        form = QFormLayout(schedule)
        auto_row = QHBoxLayout()
        self.auto_enabled = QCheckBox("Автосохранение каждые")
        self.auto_enabled.toggled.connect(self._sync_controls)
        self.interval_spin = QSpinBox()
        self.interval_spin.setRange(1, 1440)
        self.interval_spin.setSuffix(" мин")
        auto_row.addWidget(self.auto_enabled)
        auto_row.addWidget(self.interval_spin)
        auto_row.addStretch(1)
        form.addRow(auto_row)
        daily_row = QHBoxLayout()
        self.daily_enabled = QCheckBox("Ежедневная копия в")
        self.daily_enabled.toggled.connect(self._sync_controls)
        self.daily_time = QTimeEdit()
        self.daily_time.setDisplayFormat("HH:mm")
        daily_row.addWidget(self.daily_enabled)
        daily_row.addWidget(self.daily_time)
        daily_row.addWidget(QLabel("(00:00 — начало суток)"))
        daily_row.addStretch(1)
        form.addRow(daily_row)
        self.keep_label = QLabel("")
        self.keep_label.setObjectName("muted")
        self.keep_label.setWordWrap(True)
        form.addRow(self.keep_label)
        layout.addWidget(schedule)

        status_box = QGroupBox("Состояние")
        status_layout = QVBoxLayout(status_box)
        self.status_label = QLabel("")
        self.status_label.setWordWrap(True)
        status_layout.addWidget(self.status_label)
        status_buttons = QHBoxLayout()
        create = QPushButton("Создать копию сейчас")
        create.setObjectName("primary")
        create.clicked.connect(self._create_now)
        check = QPushButton("Проверить папку")
        check.clicked.connect(self._check_folder)
        restore = QPushButton("Восстановить из копии…")
        restore.clicked.connect(self._restore)
        status_buttons.addWidget(create)
        status_buttons.addWidget(check)
        status_buttons.addWidget(restore)
        status_buttons.addStretch(1)
        status_layout.addLayout(status_buttons)
        layout.addWidget(status_box, 1)

        bottom = QHBoxLayout()
        admin = QPushButton("Администрирование (пароли, реквизиты)…")
        admin.clicked.connect(self._open_admin)
        bottom.addWidget(admin)
        bottom.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.reject)
        save = QPushButton("Сохранить настройки")
        save.setObjectName("primary")
        save.setDefault(True)
        save.clicked.connect(self._save_and_close)
        bottom.addWidget(close)
        bottom.addWidget(save)
        layout.addLayout(bottom)

    def _load(self):
        config = backup.read_config(conn=self.conn)
        root = config.get("root") if config.get("configured") else backup.default_backup_root()
        self.path_edit.setText(root or backup.default_backup_root())
        self.auto_enabled.setChecked(bool(config.get("auto_enabled")))
        self.daily_enabled.setChecked(bool(config.get("daily_enabled")))
        self.interval_spin.setValue(int(config.get("interval_minutes") or 30))
        hour, minute = _time_parts(config.get("daily_time"))
        self.daily_time.setTime(QTime(hour, minute))
        self.keep_label.setText(
            "Авто- и дневная копии перезаписываются поверх: хранится одна "
            "актуальная авто-копия и одна дневная. Пока новая копия не "
            "записана и не проверена, предыдущая остаётся на месте. "
            "Ручные копии не удаляются автоматически."
        )
        self._sync_controls()
        self._refresh_status()

    def _sync_controls(self, *_args):
        self.interval_spin.setEnabled(self.auto_enabled.isChecked())
        self.daily_time.setEnabled(self.daily_enabled.isChecked())

    def _refresh_status(self):
        status = backup.backup_status(conn=self.conn)
        root = status["root"]
        self.status_label.setText(
            "Папка: %s\n"
            "Последняя авто-копия: %s   ·   последняя дневная: %s\n"
            "Копий: авто %d, дневных %d, ручных %d   ·   база %s   ·   всего %s"
            % (
                root,
                _fmt_dt(status.get("last_auto")),
                _fmt_dt(status.get("last_daily")),
                status.get("auto_count", 0),
                status.get("daily_count", 0),
                status.get("manual_count", 0),
                _human_size(status.get("db_size", 0)),
                _human_size(status.get("total_size", 0)),
            )
        )

    def _browse(self):
        current = self.path_edit.text().strip() or backup.default_backup_root()
        parent = current if os.path.isdir(current) else os.path.dirname(current)
        folder = QFileDialog.getExistingDirectory(
            self, "Папка для резервных копий", parent
        )
        if folder:
            self.path_edit.setText(folder)

    def _open_folder(self):
        path = self.path_edit.text().strip()
        if not path:
            return
        try:
            os.makedirs(path, exist_ok=True)
        except OSError as exc:
            QMessageBox.warning(self, "Резервное копирование", str(exc))
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(path))

    def _save(self, silent=False):
        path = self.path_edit.text().strip()
        if not path:
            QMessageBox.warning(self, "Резервное копирование", "Укажите папку.")
            return False
        time_text = self.daily_time.time().toString("HH:mm")
        try:
            backup.save_config(
                self.conn,
                path,
                interval_minutes=int(self.interval_spin.value()),
                daily_time=time_text,
                auto_enabled=self.auto_enabled.isChecked(),
                daily_enabled=self.daily_enabled.isChecked(),
                migrate_local=True,
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Резервное копирование", str(exc))
            return False
        self._refresh_status()
        if not silent:
            QMessageBox.information(
                self,
                "Резервное копирование",
                "Настройки сохранены. Расписание применено:\n"
                + (
                    "авто каждые %d мин; " % self.interval_spin.value()
                    if self.auto_enabled.isChecked()
                    else "авто выключено; "
                )
                + (
                    "ежедневно в %s." % time_text
                    if self.daily_enabled.isChecked()
                    else "ежедневная выключена."
                ),
            )
        return True

    def _create_now(self):
        if not self._save(silent=True):
            return
        try:
            path = backup.backup_database(kind="manual")
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Резервное копирование", str(exc))
            return
        self._refresh_status()
        QMessageBox.information(
            self,
            "Резервное копирование",
            "Копия создана и проверена:\n%s" % path,
        )

    def _save_and_close(self):
        if self._save():
            super(BackupSettingsDialog, self).accept()

    def _check_folder(self):
        path = self.path_edit.text().strip()
        if not path:
            return
        try:
            os.makedirs(path, exist_ok=True)
            probe = os.path.join(path, ".write_test")
            with open(probe, "w", encoding="utf-8") as handle:
                handle.write("ok")
            os.remove(probe)
        except OSError as exc:
            QMessageBox.warning(self, "Резервное копирование", "Папка недоступна: %s" % exc)
            return
        QMessageBox.information(
            self, "Резервное копирование", "Папка доступна для записи."
        )

    def _restore(self):
        if not self._save(silent=True):
            return
        from ui.page_backup import BackupDialog

        BackupDialog(self.conn, self).exec_()
        self._refresh_status()

    def _open_admin(self):
        from ui.admin_dialog import AdminDialog

        AdminDialog(self.conn, self).exec_()

    def accept(self):
        if self._save(silent=True):
            super(BackupSettingsDialog, self).accept()


__all__ = ["BackupSettingsDialog", "BackupSetupDialog"]
