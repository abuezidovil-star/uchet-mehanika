# -*- coding: utf-8 -*-
"""Админ-панель: пароли, реквизиты организации, режимы форм (без пересчёта)."""

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFormLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core import db as core_db
from core import orgs as core_orgs
from core import security as core_security

FORM_MODE_DEFAULTS = {
    "forms.waybill_print.mode": "enterprise",
    "gsm.fuel_norm.mode": "enterprise",
    "forms.forma6.mode": "fleet_gsm",
}


class AdminDialog(QDialog):
    def __init__(self, conn, parent=None):
        super(AdminDialog, self).__init__(parent)
        self.conn = conn
        self.setWindowTitle("Администрирование")
        self.setMinimumWidth(520)
        self._admin_ok = False
        self._build()
        self._lock_form()

    def _build(self):
        layout = QVBoxLayout(self)
        auth = QGroupBox("Вход администратора")
        auth_form = QFormLayout(auth)
        self.admin_password = QLineEdit()
        self.admin_password.setEchoMode(QLineEdit.Password)
        self.admin_password.setPlaceholderText("По умолчанию: admin")
        btn_login = QPushButton("Войти")
        btn_login.clicked.connect(self._login)
        row = QHBoxLayout()
        row.addWidget(self.admin_password, 1)
        row.addWidget(btn_login)
        auth_form.addRow("Пароль", row)
        layout.addWidget(auth)

        self.tabs = QTabWidget()
        self.tabs.setEnabled(False)
        layout.addWidget(self.tabs, 1)

        self.tabs.addTab(self._org_tab(), "Организация")
        self.tabs.addTab(self._security_tab(), "Пароли")
        self.tabs.addTab(self._modes_tab(), "Режимы форм")

        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Save).setText("Сохранить")
        buttons.button(QDialogButtonBox.Cancel).setText("Закрыть")
        buttons.accepted.connect(self._save)
        buttons.rejected.connect(self.reject)
        self.save_button = buttons.button(QDialogButtonBox.Save)
        self.save_button.setEnabled(False)
        layout.addWidget(buttons)
        self._buttons = buttons

    def _org_tab(self):
        page = QWidget()
        form = QFormLayout(page)
        self.org_fields = {}
        for key, label, hint in core_orgs.FIELDS:
            field = QLineEdit()
            field.setPlaceholderText(hint or "")
            form.addRow(label, field)
            self.org_fields[key] = field
        note = QLabel(
            "Реквизиты подставляются в печатные формы. "
            "Смена режимов ниже не пересчитывает уже созданные файлы."
        )
        note.setWordWrap(True)
        note.setObjectName("muted")
        form.addRow(note)
        return page

    def _security_tab(self):
        page = QWidget()
        layout = QVBoxLayout(page)
        grp = QGroupBox("Пароль на опасные операции")
        form = QFormLayout(grp)
        self.new_operation_password = QLineEdit()
        self.new_operation_password.setEchoMode(QLineEdit.Password)
        self.new_operation_password.setPlaceholderText("Новый пароль (необязательно)")
        form.addRow("Новый пароль", self.new_operation_password)
        btn_reset = QPushButton("Сбросить пароль на опасные операции")
        btn_reset.clicked.connect(self._reset_operation_password)
        form.addRow(btn_reset)
        layout.addWidget(grp)

        grp_admin = QGroupBox("Смена пароля администратора")
        form_admin = QFormLayout(grp_admin)
        self.new_admin_password = QLineEdit()
        self.new_admin_password.setEchoMode(QLineEdit.Password)
        form_admin.addRow("Новый пароль админа", self.new_admin_password)
        layout.addWidget(grp_admin)
        layout.addStretch(1)
        return page

    def _modes_tab(self):
        page = QWidget()
        form = QFormLayout(page)
        self.mode_waybill = QComboBox()
        self.mode_waybill.addItem("Предприятие (текущие журналы)", "enterprise")
        self.mode_waybill.addItem("Приказ № 390 (позже)", "order_390")
        self.mode_waybill.setEnabled(False)
        form.addRow("Печать путевых листов", self.mode_waybill)

        self.mode_fuel = QComboBox()
        self.mode_fuel.addItem("Предприятие (текущая формула)", "enterprise")
        self.mode_fuel.addItem("Минтранс АМ-23-р (позже)", "mintrans_am23")
        self.mode_fuel.setEnabled(False)
        form.addRow("Норма расхода ГСМ", self.mode_fuel)

        self.mode_forma6 = QComboBox()
        self.mode_forma6.addItem("Форма 6 (fleet_gsm)", "fleet_gsm")
        self.mode_forma6.addItem("Вариант по приказу (позже)", "order_variant")
        self.mode_forma6.setEnabled(False)
        form.addRow("Форма 6", self.mode_forma6)

        hint = QLabel(
            "Значения сохраняются в app_state и не меняют шаблоны "
            "и уже выгруженные документы до отдельного включения."
        )
        hint.setWordWrap(True)
        hint.setObjectName("muted")
        form.addRow(hint)
        return page

    def _lock_form(self):
        self.tabs.setEnabled(False)
        self.save_button.setEnabled(False)

    def _login(self):
        password = self.admin_password.text()
        if not core_security.check_admin_password(self.conn, password):
            QMessageBox.warning(self, "Администрирование", "Неверный пароль администратора.")
            return
        self._admin_ok = True
        self.tabs.setEnabled(True)
        self.save_button.setEnabled(True)
        self._load_values()

    def _load_values(self):
        org = core_orgs.get_org(self.conn)
        for key, field in self.org_fields.items():
            field.setText(org.get(key, ""))
        self._set_combo(self.mode_waybill, "forms.waybill_print.mode", "enterprise")
        self._set_combo(self.mode_fuel, "gsm.fuel_norm.mode", "enterprise")
        self._set_combo(self.mode_forma6, "forms.forma6.mode", "fleet_gsm")

    def _set_combo(self, combo, state_key, default):
        value = core_db.get_state(self.conn, state_key, default) or default
        index = combo.findData(value)
        if index < 0:
            index = 0
        combo.setCurrentIndex(index)

    def _reset_operation_password(self):
        if not self._admin_ok:
            return
        password = self.admin_password.text()
        new_pass = self.new_operation_password.text().strip()
        try:
            core_security.reset_operation_password(
                self.conn,
                password,
                new_pass if new_pass else None,
            )
        except core_security.AccessDenied:
            QMessageBox.warning(self, "Пароли", "Нужен пароль администратора.")
            return
        except Exception as exc:
            QMessageBox.critical(self, "Пароли", str(exc))
            return
        QMessageBox.information(
            self,
            "Пароли",
            "Пароль на опасные операции обновлён.",
        )
        self.new_operation_password.clear()

    def _save(self):
        if not self._admin_ok:
            QMessageBox.warning(self, "Администрирование", "Сначала войдите как администратор.")
            return
        password = self.admin_password.text()
        values = dict((key, field.text()) for key, field in self.org_fields.items())
        errors = core_orgs.validate_org(values)
        if errors:
            text = "\n".join("%s: %s" % (key, msg) for key, msg in errors)
            QMessageBox.warning(self, "Реквизиты", text)
            return
        try:
            core_orgs.set_org(self.conn, values)
        except core_security.AccessDenied:
            QMessageBox.warning(self, "Реквизиты", "Неверный пароль администратора.")
            return

        for key, combo in (
            ("forms.waybill_print.mode", self.mode_waybill),
            ("gsm.fuel_norm.mode", self.mode_fuel),
            ("forms.forma6.mode", self.mode_forma6),
        ):
            core_db.set_state(self.conn, key, combo.currentData())

        new_admin = self.new_admin_password.text().strip()
        if new_admin:
            try:
                core_security.set_admin_password(self.conn, new_admin, current_password=password)
            except core_security.AccessDenied:
                QMessageBox.warning(self, "Пароль админа", "Не удалось сменить пароль администратора.")
                return
        self.accept()
