# -*- coding: utf-8 -*-
"""Массовое оформление медосмотра/техконтроля и выпуск всех ПЛ периода."""

import getpass

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
)

from core import bulk_release, control, waybills
from core import db as core_db
from core import orgs as core_orgs
from core import daily_store as store


class BulkReleaseDialog(QDialog):
    def __init__(self, conn, parent=None, year=None, month=None):
        super().__init__(parent)
        self.conn = conn
        latest = store.latest_month(conn)
        self.year = int(
            year if year else (latest["year"] if latest else 2026)
        )
        self.month = int(
            month if month else (latest["month"] if latest else 1)
        )
        self.result = None
        self.setWindowTitle("Медосмотр, техконтроль и выпуск всех ПЛ")
        self.setMinimumSize(760, 600)
        layout = QVBoxLayout(self)
        title = QLabel(
            "Медосмотр + техконтроль + выпуск за %s"
            % store.month_label(self.year, self.month)
        )
        title.setStyleSheet("font-size:13pt; font-weight:600;")
        layout.addWidget(title)
        rows = waybills.list_waybills(
            conn, year=self.year, month=self.month
        )
        missing_med = sum(1 for row in rows if not row["med_result"])
        missing_tech = sum(1 for row in rows if not row["tech_result"])
        problems = sum(1 for row in rows if row["release_problem"])
        released = sum(1 for row in rows if row["released_at"])
        no_driver = sum(1 for row in rows if row["driver_id"] is None)
        self.summary = QLabel(
            "ПЛ за период: %d. Без медосмотра: %d; без техконтроля: %d; "
            "уже выпущено: %d; проблемных: %d; без водителя: %d."
            % (
                len(rows),
                missing_med,
                missing_tech,
                released,
                problems,
                no_driver,
            )
        )
        self.summary.setWordWrap(True)
        layout.addWidget(self.summary)
        info = QLabel(
            "Будут созданы записи: медосмотр — предрейсовый, результат "
            "«допущен», на дату каждого ПЛ; техконтроль — «допущен», "
            "чек-лист заполнен, на дату каждого ПЛ. Затем все ПЛ, кроме "
            "отмеченных «Проблемой», будут выпущены — даже если остались "
            "другие замечания (ОСАГО, документы, ТО). Уже существующие "
            "записи не меняются, если не включить перезапись."
        )
        info.setWordWrap(True)
        info.setStyleSheet(
            "background:#fff8e1; border:1px solid #d8c38a; padding:8px;"
        )
        layout.addWidget(info)

        meds = control.list_medical(conn)
        prets = control.list_pretrip(conn)
        last_med_worker = next(
            (row["medical_worker"] for row in meds if row["medical_worker"]),
            "",
        )
        last_med_org = next(
            (row["organization"] for row in meds if row["organization"]),
            "",
        )
        last_inspector = next(
            (row["inspector"] for row in prets if row["inspector"]),
            "",
        )
        self.med_worker = QLineEdit(
            core_db.get_state(conn, "bulk_med_worker", "")
            or last_med_worker
        )
        self.med_org = QLineEdit(
            core_db.get_state(conn, "bulk_med_org", "")
            or last_med_org
            or core_orgs.organization_name(conn)
        )
        self.inspector = QLineEdit(
            core_db.get_state(conn, "bulk_inspector", "")
            or last_inspector
            or getpass.getuser()
        )
        self.med_worker.setPlaceholderText(
            "ФИО медработника, проводившего осмотр"
        )
        self.med_org.setPlaceholderText("Организация медосмотра")
        self.inspector.setPlaceholderText("Кто проверил техсостояние")
        form = QFormLayout()
        form.addRow("Медработник:", self.med_worker)
        form.addRow("Организация:", self.med_org)
        form.addRow("Техконтроль проверил:", self.inspector)
        layout.addLayout(form)
        self.overwrite = QCheckBox(
            "Перезаписать уже существующие медосмотры и техконтроль "
            "(результат «допущен»)"
        )
        layout.addWidget(self.overwrite)
        self.do_release = QCheckBox(
            "После оформления выпустить все ПЛ, кроме проблемных"
        )
        self.do_release.setChecked(True)
        layout.addWidget(self.do_release)
        layout.addStretch(1)
        buttons = QHBoxLayout()
        buttons.addStretch(1)
        run = QPushButton("Оформить и выпустить")
        run.setObjectName("primary")
        run.setMinimumHeight(34)
        run.clicked.connect(self._run)
        cancel = QPushButton("Отмена")
        cancel.clicked.connect(self.reject)
        buttons.addWidget(run)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)

    def _run(self):
        med_worker = self.med_worker.text().strip()
        inspector = self.inspector.text().strip()
        if not med_worker:
            QMessageBox.warning(
                self, "Оформление", "Укажите медработника."
            )
            return
        if not inspector:
            QMessageBox.warning(
                self, "Оформление", "Укажите, кто проверил техконтроль."
            )
            return
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            result = bulk_release.prepare_and_release(
                self.conn,
                self.year,
                self.month,
                med_worker=med_worker,
                med_organization=self.med_org.text().strip(),
                inspector=inspector,
                overwrite=self.overwrite.isChecked(),
                release=self.do_release.isChecked(),
            )
        except Exception as exc:  # noqa: BLE001
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, "Оформление", str(exc))
            return
        finally:
            if QApplication.overrideCursor() is not None:
                QApplication.restoreOverrideCursor()
        core_db.set_state(self.conn, "bulk_med_worker", med_worker)
        core_db.set_state(
            self.conn, "bulk_med_org", self.med_org.text().strip()
        )
        core_db.set_state(self.conn, "bulk_inspector", inspector)
        self.result = result
        text = (
            "ПЛ за период: %(total)d.\n"
            "Медосмотр: создано %(med_created)d, обновлено "
            "%(med_updated)d, уже было %(med_existing)d.\n"
            "Техконтроль: создано %(tech_created)d, обновлено "
            "%(tech_updated)d, уже было %(tech_existing)d.\n"
            "Выпущено: %(released)d; уже было выпущено: "
            "%(already_released)d; проблемных: %(problems)d; "
            "без водителя: %(skipped_no_driver)d."
        ) % result
        if result["errors"]:
            text += "\n\nОшибки (%d):\n%s" % (
                len(result["errors"]),
                "\n".join(result["errors"][:8]),
            )
        QMessageBox.information(self, "Оформление и выпуск", text)
        self.accept()


__all__ = ["BulkReleaseDialog"]
