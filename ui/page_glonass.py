# -*- coding: utf-8 -*-
"""ГЛОНАСС: показания, оборудование и подключение."""

import os

from PyQt5.QtCore import Qt, QStandardPaths, QUrl
from PyQt5.QtGui import QColor, QDesktopServices
from PyQt5.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from core import control, control_export, glonass
from core import db as core_db
from ui.page_parts import (
    _FormDialog,
    _confirm,
    _date_edit,
    _date_text,
    _iso,
    _put,
    _row_id,
    _table,
    _vehicle_combo,
)


def _glonass_folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "ГЛОНАСС")
    os.makedirs(folder, exist_ok=True)
    return folder


def _export_excel(parent, conn, exporter):
    try:
        folder = _glonass_folder()
        path = exporter(conn, folder)
    except Exception as exc:  # noqa: BLE001
        QMessageBox.warning(parent, "Выгрузка в Excel", str(exc))
        return
    QMessageBox.information(
        parent, "Выгрузка в Excel", "Файл сохранён:\n%s" % path
    )
    QDesktopServices.openUrl(QUrl.fromLocalFile(folder))


def _optional_number_spin(value, decimals=2, suffix=""):
    spin = QDoubleSpinBox()
    spin.setRange(-1, 100000000)
    spin.setDecimals(decimals)
    spin.setSpecialValueText("—")
    if suffix:
        spin.setSuffix(" " + suffix)
    spin.setValue(-1 if value in (None, "") else float(value))
    return spin


def _optional_number(spin):
    return None if spin.value() < 0 else spin.value()


class GlonassReadingDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("Показание ГЛОНАСС", parent)
        self.conn = conn
        self.record = dict(record or {})
        self.vehicle = _vehicle_combo(
            conn, self.record.get("vehicle_id")
        )
        self.date = _date_edit(self.record.get("reading_date"))
        self.odometer = _optional_number_spin(
            self.record.get("odometer_km"), 2, "км"
        )
        self.fuel = _optional_number_spin(
            self.record.get("fuel_l"), 2, "л"
        )
        self.engine_hours = _optional_number_spin(
            self.record.get("engine_hours"), 2, "ч"
        )
        self.moving_hours = _optional_number_spin(
            self.record.get("moving_hours"), 2, "ч"
        )
        self.idle_hours = _optional_number_spin(
            self.record.get("idle_hours"), 2, "ч"
        )
        self.trips = _optional_number_spin(
            self.record.get("trips"), 0
        )
        self.avg_speed = _optional_number_spin(
            self.record.get("avg_speed"), 1, "км/ч"
        )
        self.max_speed = _optional_number_spin(
            self.record.get("max_speed"), 1, "км/ч"
        )
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Дата:", self.date)
        self.form.addRow("Пробег:", self.odometer)
        self.form.addRow("Расход топлива:", self.fuel)
        self.form.addRow("Моточасы:", self.engine_hours)
        self.form.addRow("В движении:", self.moving_hours)
        self.form.addRow("Простой:", self.idle_hours)
        self.form.addRow("Поездки:", self.trips)
        self.form.addRow("Средняя скорость:", self.avg_speed)
        self.form.addRow("Макс. скорость:", self.max_speed)
        self.form.addRow("Примечание:", self.notes)

    def _on_accept(self):
        if not self.vehicle.currentData():
            self._error("Выберите автомобиль.")
            return
        values = {
            "vehicle_id": self.vehicle.currentData(),
            "reading_date": _iso(self.date),
            "odometer_km": _optional_number(self.odometer),
            "fuel_l": _optional_number(self.fuel),
            "engine_hours": _optional_number(self.engine_hours),
            "moving_hours": _optional_number(self.moving_hours),
            "idle_hours": _optional_number(self.idle_hours),
            "trips": _optional_number(self.trips),
            "avg_speed": _optional_number(self.avg_speed),
            "max_speed": _optional_number(self.max_speed),
            "notes": self.notes.text().strip(),
            "source": self.record.get("source") or "ручной",
        }
        if not any(
            values[key] is not None
            for key in (
                "odometer_km",
                "fuel_l",
                "engine_hours",
                "moving_hours",
                "idle_hours",
                "trips",
                "avg_speed",
                "max_speed",
            )
        ):
            self._error("Укажите хотя бы один показатель ГЛОНАСС.")
            return
        self._values = values
        self.accept()


class GlonassDeviceDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None):
        super().__init__("Оборудование ГЛОНАСС", parent)
        self.conn = conn
        self.record = dict(record or {})
        self.vehicle = _vehicle_combo(conn, self.record.get("vehicle_id"))
        self.provider = QComboBox()
        self.provider.setEditable(True)
        self.provider.addItems(
            (
                "Wialon",
                "Gelios",
                "Omnicomm",
                "Galileosky",
                "Автограф",
                "Другой",
            )
        )
        self.provider.setCurrentText(
            str(self.record.get("provider") or "")
        )
        self.device_id = QLineEdit(str(self.record.get("device_id") or ""))
        self.imei = QLineEdit(str(self.record.get("imei") or ""))
        self.sim = QLineEdit(str(self.record.get("sim") or ""))
        self.installed_at = _date_edit(self.record.get("installed_at"))
        self.active = QCheckBox("Оборудование активно")
        self.active.setChecked(bool(self.record.get("active", True)))
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Провайдер:", self.provider)
        self.form.addRow("Прибор / ID:", self.device_id)
        self.form.addRow("IMEI:", self.imei)
        self.form.addRow("SIM:", self.sim)
        self.form.addRow("Установлен:", self.installed_at)
        self.form.addRow("Статус:", self.active)
        self.form.addRow("Примечание:", self.notes)

    def _on_accept(self):
        if not self.vehicle.currentData():
            self._error("Выберите автомобиль.")
            return
        self._values = {
            "vehicle_id": self.vehicle.currentData(),
            "provider": self.provider.currentText().strip(),
            "device_id": self.device_id.text().strip(),
            "imei": self.imei.text().strip(),
            "sim": self.sim.text().strip(),
            "installed_at": _iso(self.installed_at),
            "active": self.active.isChecked(),
            "notes": self.notes.text().strip(),
        }
        self.accept()


class DevicesDialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Оборудование ГЛОНАСС")
        self.setMinimumSize(900, 500)
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        add = QPushButton("Добавить")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        export = QPushButton("В Excel")
        export.clicked.connect(self._export)
        for button in (add, edit, delete, export):
            head.addWidget(button)
        head.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        head.addWidget(close)
        layout.addLayout(head)
        self.table = _table(
            [
                "Автомобиль",
                "Провайдер",
                "Прибор / ID",
                "IMEI",
                "SIM",
                "Установлен",
                "Активно",
                "Примечание",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)
        self.reload()

    def reload(self):
        rows = glonass.list_devices(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(self.table, index, 0, row["plate"])
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["provider"])
            _put(self.table, index, 2, row["device_id"])
            _put(self.table, index, 3, row["imei"])
            _put(self.table, index, 4, row["sim"])
            _put(
                self.table,
                index,
                5,
                _date_text(row["installed_at"]),
            )
            _put(
                self.table,
                index,
                6,
                "да" if row["active"] else "нет",
                color="#1b5e20" if row["active"] else "#c62828",
            )
            _put(self.table, index, 7, row["notes"])

    def _find(self, device_id):
        for row in glonass.list_devices(self.conn):
            if int(row["id"]) == int(device_id):
                return dict(row)
        return None

    def _add(self):
        dialog = GlonassDeviceDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            glonass.save_device(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Оборудование ГЛОНАСС", str(exc))
            return
        self.reload()

    def _edit(self):
        device_id = _row_id(self.table)
        if not device_id:
            QMessageBox.information(
                self, "Оборудование ГЛОНАСС", "Выберите строку."
            )
            return
        record = self._find(device_id)
        if record is None:
            return
        dialog = GlonassDeviceDialog(self.conn, record, self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            glonass.save_device(self.conn, dialog.values(), device_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Оборудование ГЛОНАСС", str(exc))
            return
        self.reload()

    def _delete(self):
        device_id = _row_id(self.table)
        if not device_id:
            QMessageBox.information(
                self, "Оборудование ГЛОНАСС", "Выберите строку."
            )
            return
        if not _confirm(
            self, "Оборудование ГЛОНАСС", "Удалить оборудование?"
        ):
            return
        glonass.delete_device(self.conn, device_id)
        self.reload()

    def _export(self):
        _export_excel(
            self, self.conn, control_export.export_glonass_devices
        )


class GlonassSettingsDialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Подключение ГЛОНАСС")
        self.setMinimumWidth(620)
        settings = glonass.get_settings(conn)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        form.setLabelAlignment(Qt.AlignRight)
        self.mode = QComboBox()
        for key, label in glonass.MODES:
            self.mode.addItem(label, key)
        index = self.mode.findData(settings["mode"])
        if index >= 0:
            self.mode.setCurrentIndex(index)
        self.provider = QLineEdit(settings["provider"])
        self.api_url = QLineEdit(settings["api_url"])
        self.api_url.setPlaceholderText(
            "https://provider.example/api/glonass/readings"
        )
        self.api_token = QLineEdit(settings["api_token"])
        self.api_token.setEchoMode(QLineEdit.Password)
        self.auto_sync = QCheckBox(
            "Синхронизировать при открытии вкладки"
        )
        self.auto_sync.setChecked(bool(settings["auto_sync"]))
        self.notes = QLineEdit(settings["notes"])
        form.addRow("Способ:", self.mode)
        form.addRow("Провайдер:", self.provider)
        form.addRow("Адрес API:", self.api_url)
        form.addRow("Токен:", self.api_token)
        form.addRow("Автосинхронизация:", self.auto_sync)
        form.addRow("Примечание:", self.notes)
        layout.addLayout(form)
        hint = QLabel(
            "Ручной режим: показания вносятся вручную или импортом из "
            "Excel/CSV. API-режим: укажите адрес и токен — кнопка "
            "«Загрузить данные» получает JSON со списком показаний "
            "(поля plate, date, odometer_km, fuel_l, engine_hours, "
            "moving_hours, idle_hours, trips). Токен передаётся в "
            "заголовке Authorization: Bearer."
        )
        hint.setWordWrap(True)
        layout.addWidget(hint)
        self.status = QLabel("")
        self.status.setWordWrap(True)
        layout.addWidget(self.status)
        buttons = QHBoxLayout()
        test = QPushButton("Проверить подключение")
        test.clicked.connect(self._test)
        sync = QPushButton("Загрузить данные")
        sync.clicked.connect(self._sync)
        save = QPushButton("Сохранить")
        save.clicked.connect(self._on_accept)
        cancel = QPushButton("Отмена")
        cancel.clicked.connect(self.reject)
        for button in (test, sync):
            buttons.addWidget(button)
        buttons.addStretch(1)
        buttons.addWidget(save)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)
        self._values = {}
        self._show_last_sync()

    def _show_last_sync(self):
        settings = glonass.get_settings(self.conn)
        last = settings.get("last_sync_at") or "—"
        self.status.setText("Последняя синхронизация: %s" % last)

    def _collect(self):
        return {
            "mode": self.mode.currentData(),
            "provider": self.provider.text().strip(),
            "api_url": self.api_url.text().strip(),
            "api_token": self.api_token.text().strip(),
            "auto_sync": self.auto_sync.isChecked(),
            "notes": self.notes.text().strip(),
        }

    def _save(self):
        values = self._collect()
        glonass.save_settings(self.conn, values)
        self._values = values
        return values

    def _on_accept(self):
        try:
            self._save()
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Подключение ГЛОНАСС", str(exc))
            return
        self.accept()

    def _test(self):
        try:
            self._save()
            ok, message = glonass.test_connection(self.conn)
        except Exception as exc:  # noqa: BLE001
            ok, message = False, str(exc)
        self.status.setText(message)
        self.status.setStyleSheet(
            "color: %s;" % ("#1b5e20" if ok else "#c62828")
        )
        QMessageBox.information(
            self,
            "Проверка подключения",
            ("Подключение работает.\n" if ok else "Подключение не выполнено.\n")
            + message,
        )

    def _sync(self):
        try:
            self._save()
            result = glonass.sync(self.conn)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ГЛОНАСС", str(exc))
            return
        self._show_last_sync()
        text = (
            "Загружено: %d; обновлено: %d; пропущено: %d."
            % (result["imported"], result["updated"], result["skipped"])
        )
        if result["errors"]:
            text += "\n" + "\n".join(result["errors"][:8])
        QMessageBox.information(self, "Загрузка ГЛОНАСС", text)


class GlonassTab(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._auto_sync_tried = False
        self._build()
        self.reload()

    def _build(self):
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        add = QPushButton("Добавить")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        import_button = QPushButton("Импорт")
        import_button.clicked.connect(self._import)
        import_button.setVisible(False)
        template = QPushButton("Шаблон")
        template.clicked.connect(self._template)
        devices = QPushButton("Оборудование")
        devices.clicked.connect(self._devices)
        settings = QPushButton("Подключение")
        settings.clicked.connect(self._settings)
        refresh = QPushButton("Обновить")
        refresh.clicked.connect(self.reload)
        export = QPushButton("В Excel")
        export.clicked.connect(self._export)
        for button in (
            add,
            edit,
            delete,
            import_button,
            template,
            devices,
            settings,
            refresh,
            export,
        ):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Показания ГЛОНАСС по автомобилям за день. Расхождения по "
            "пробегу и расходу с ежедневником попадают в замечания "
            "«Выпуска» и на «Главную». Данные можно вносить вручную, "
            "импортировать из Excel/CSV или получать по API."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.table = _table(
            [
                "Дата",
                "Автомобиль",
                "Пробег, км",
                "Расход, л",
                "Моточасы",
                "В движении, ч",
                "Простой, ч",
                "Поездки",
                "Расхождения",
                "Источник",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)
        self._rows = []

    def reload(self):
        settings = glonass.get_settings(self.conn)
        if (
            settings["mode"] == "api"
            and settings["auto_sync"]
            and settings["api_url"]
            and settings["api_token"]
            and not self._auto_sync_tried
        ):
            self._auto_sync_tried = True
            try:
                glonass.sync(self.conn)
            except Exception:  # noqa: BLE001
                pass
        rows = glonass.list_readings(self.conn)
        self._rows = rows
        status = glonass.connection_status(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table, index, 0, _date_text(row["reading_date"])
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["plate"])
            _put(
                self.table,
                index,
                2,
                "%.1f" % row["odometer_km"]
                if row["odometer_km"] is not None
                else "",
                right=True,
            )
            _put(
                self.table,
                index,
                3,
                "%.1f" % row["fuel_l"]
                if row["fuel_l"] is not None
                else "",
                right=True,
            )
            _put(
                self.table,
                index,
                4,
                "%.1f" % row["engine_hours"]
                if row["engine_hours"] is not None
                else "",
                right=True,
            )
            _put(
                self.table,
                index,
                5,
                "%.1f" % row["moving_hours"]
                if row["moving_hours"] is not None
                else "",
                right=True,
            )
            _put(
                self.table,
                index,
                6,
                "%.1f" % row["idle_hours"]
                if row["idle_hours"] is not None
                else "",
                right=True,
            )
            _put(
                self.table,
                index,
                7,
                row["trips"] if row["trips"] is not None else "",
                right=True,
            )
            issues = "; ".join(row["issues"])
            _put(
                self.table,
                index,
                8,
                issues or "—",
                color="#c62828" if row["issues"] else "#1b5e20",
            )
            _put(self.table, index, 9, row["source"])
        self.summary.setText(
            "ГЛОНАСС: %s; оборудования: %d; показаний: %d; расхождений: %d"
            % (
                status["mode_label"],
                status["devices"],
                status["readings"],
                status["issues"],
            )
        )

    def _find(self, reading_id):
        for row in self._rows:
            if int(row["id"]) == int(reading_id):
                return row
        return None

    def _add(self):
        dialog = GlonassReadingDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            glonass.save_reading(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ГЛОНАСС", str(exc))
            return
        self.reload()
        self._refresh_related()

    def _edit(self):
        reading_id = _row_id(self.table)
        if not reading_id:
            QMessageBox.information(self, "ГЛОНАСС", "Выберите строку.")
            return
        record = self._find(reading_id)
        if record is None:
            return
        dialog = GlonassReadingDialog(self.conn, record, self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            glonass.save_reading(
                self.conn, dialog.values(), reading_id, overwrite=True
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "ГЛОНАСС", str(exc))
            return
        self.reload()
        self._refresh_related()

    def _delete(self):
        reading_id = _row_id(self.table)
        if not reading_id:
            QMessageBox.information(self, "ГЛОНАСС", "Выберите строку.")
            return
        if not _confirm(
            self, "ГЛОНАСС", "Удалить показание за выбранную дату?"
        ):
            return
        glonass.delete_reading(self.conn, reading_id)
        self.reload()
        self._refresh_related()

    def _import(self):
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Импорт ГЛОНАСС",
            _glonass_folder(),
            "Excel/CSV (*.xlsx *.xlsm *.csv)",
        )
        if not path:
            return
        try:
            result = glonass.import_readings(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Импорт ГЛОНАСС", str(exc))
            return
        text = (
            "Добавлено: %d; обновлено: %d; пропущено: %d."
            % (result["imported"], result["updated"], result["skipped"])
        )
        if result["errors"]:
            text += "\n\n" + "\n".join(result["errors"][:10])
        QMessageBox.information(self, "Импорт ГЛОНАСС", text)
        self.reload()
        self._refresh_related()

    def _template(self):
        path, _selected = QFileDialog.getSaveFileName(
            self,
            "Шаблон ГЛОНАСС",
            os.path.join(_glonass_folder(), "Шаблон ГЛОНАСС.xlsx"),
            "Excel (*.xlsx)",
        )
        if not path:
            return
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        try:
            glonass.save_template(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Шаблон ГЛОНАСС", str(exc))
            return
        QMessageBox.information(
            self, "Шаблон ГЛОНАСС", "Шаблон сохранён:\n%s" % path
        )

    def _devices(self):
        DevicesDialog(self.conn, self).exec_()
        self.reload()
        self._refresh_related()

    def _settings(self):
        GlonassSettingsDialog(self.conn, self).exec_()
        self.reload()
        self._refresh_related()

    def _export(self):
        _export_excel(
            self, self.conn, control_export.export_glonass_readings
        )

    def _refresh_related(self):
        main = self.window()
        page = getattr(main, "page_control", None)
        waybill = getattr(page, "waybill", None)
        reload = getattr(waybill, "reload", None)
        if callable(reload):
            reload()


__all__ = [
    "GlonassReadingDialog",
    "GlonassDeviceDialog",
    "DevicesDialog",
    "GlonassSettingsDialog",
    "GlonassTab",
]
