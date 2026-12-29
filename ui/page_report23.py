# -*- coding: utf-8 -*-
"""Диалоги Приложения № 23: реквизиты ТС и формирование отчёта."""

import datetime
import os

from PyQt5.QtCore import Qt, QDate, QStandardPaths, QUrl
from PyQt5.QtGui import QDesktopServices
from PyQt5.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
)

from core import report23
from ui.page_parts import _date_edit, _iso, _put, _table


MONTHS = (
    "январь",
    "февраль",
    "март",
    "апрель",
    "май",
    "июнь",
    "июль",
    "август",
    "сентябрь",
    "октябрь",
    "ноябрь",
    "декабрь",
)

VEHICLE_FIELDS = (
    ("branch", "РЭС"),
    ("pu", "ПУ"),
    ("inventory_no", "Инвентарный номер"),
    ("brand_model", "Марка и модель"),
    ("type_purpose", "Тип по назначению"),
    ("address", "Адрес местонахождения"),
    ("owner", "Собственник"),
)


def _folder():
    documents = QStandardPaths.writableLocation(
        QStandardPaths.DocumentsLocation
    )
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    folder = os.path.join(documents, "Учёт механика", "Отчёт № 23")
    os.makedirs(folder, exist_ok=True)
    return folder


class VehicleReportDialog(QDialog):
    """Реквизиты автомобилей для Приложения № 23."""

    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Реквизиты ТС для Приложения № 23")
        self.setMinimumSize(1300, 600)
        layout = QVBoxLayout(self)
        note = QLabel(
            "Инвентарный номер, ПУ, адрес, тип и собственник берутся из "
            "этой таблицы. Можно загрузить их из ранее сданного отчёта "
            "№ 23 кнопкой в окне отчёта или заполнить вручную."
        )
        note.setWordWrap(True)
        layout.addWidget(note)
        head = QHBoxLayout()
        defaults = QPushButton("Заполнить из справочника")
        defaults.clicked.connect(self._defaults)
        save = QPushButton("Сохранить")
        save.clicked.connect(self._save)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        for button in (defaults, save):
            head.addWidget(button)
        head.addStretch(1)
        head.addWidget(close)
        layout.addLayout(head)
        self.table = _table(
            ["Автомобиль"] + [label for _key, label in VEHICLE_FIELDS]
        )
        self.table.setEditTriggers(
            QAbstractItemView.DoubleClicked
            | QAbstractItemView.EditKeyPressed
            | QAbstractItemView.AnyKeyPressed
        )
        layout.addWidget(self.table, 1)
        self._rows = []
        self.reload()

    def reload(self):
        self._rows = report23.list_vehicle_info(self.conn)
        self.table.setRowCount(len(self._rows))
        for index, item in enumerate(self._rows):
            plate = _put(self.table, index, 0, item["plate"])
            plate.setData(Qt.UserRole, int(item["vehicle_id"]))
            plate.setFlags(plate.flags() & ~Qt.ItemIsEditable)
            for col, (key, _label) in enumerate(VEHICLE_FIELDS, start=1):
                cell = _put(self.table, index, col, item[key])
                cell.setFlags(cell.flags() | Qt.ItemIsEditable)

    def _defaults(self):
        for index, item in enumerate(self._rows):
            for col, (key, _label) in enumerate(VEHICLE_FIELDS, start=1):
                current = self.table.item(index, col)
                if current is not None:
                    current.setData(Qt.DisplayRole, item[key])

    def _save(self):
        errors = []
        for index, item in enumerate(self._rows):
            data = {}
            for col, (key, _label) in enumerate(VEHICLE_FIELDS, start=1):
                cell = self.table.item(index, col)
                data[key] = cell.text().strip() if cell is not None else ""
            try:
                report23.save_vehicle_info(
                    self.conn, item["vehicle_id"], data
                )
            except Exception as exc:  # noqa: BLE001
                errors.append("%s: %s" % (item["plate"], exc))
        if errors:
            QMessageBox.warning(
                self, "Реквизиты ТС", "\n".join(errors[:10])
            )
            return
        QMessageBox.information(
            self, "Реквизиты ТС", "Реквизиты сохранены."
        )
        self.reload()


class Report23Dialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Приложение № 23 — ежедневный отчёт по ремонту")
        self.setMinimumSize(1450, 720)
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        head.addWidget(QLabel("Месяц:"))
        self.month = QComboBox()
        self.month.addItems(MONTHS)
        today = datetime.date.today()
        self.month.setCurrentIndex(today.month - 1)
        self.year = QSpinBox()
        self.year.setRange(2020, 2035)
        self.year.setValue(today.year)
        head.addWidget(self.month)
        head.addWidget(QLabel("Год:"))
        head.addWidget(self.year)
        head.addWidget(QLabel("Дата отчёта:"))
        self.report_date = _date_edit(self._default_report_date())
        head.addWidget(self.report_date)
        head.addStretch(1)
        generate = QPushButton("Сформировать")
        generate.clicked.connect(self._generate)
        vehicles = QPushButton("Реквизиты ТС")
        vehicles.clicked.connect(self._vehicles)
        import_meta = QPushButton("Загрузить из отчёта")
        import_meta.clicked.connect(self._import_meta)
        import_meta.setVisible(False)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        for button in (vehicles, import_meta, generate, close):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Отчёт формируется по выполненным записям «Истории работ» за "
            "месяц. Перед выгрузкой проверьте вид ремонта, неисправный "
            "узел, дефект и планируемую дату выхода (они задаются в "
            "записи ремонта). Пробег берётся из ежедневника на дату "
            "начала ремонта — показания спидометра на конец этого дня; "
            "если на дату записи нет, берётся последнее известное "
            "показание до неё."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.summary = QLabel("")
        layout.addWidget(self.summary)
        self.table = _table(
            [
                "№",
                "ПУ",
                "Инв. №",
                "Марка и модель",
                "Тип",
                "Госномер",
                "Год",
                "Пробег",
                "Вид ремонта",
                "Способ",
                "Узел",
                "Дефект",
                "Начало",
                "Выход",
                "Примечание",
            ]
        )
        layout.addWidget(self.table, 1)
        self.month.currentIndexChanged.connect(self._period_changed)
        self.year.valueChanged.connect(self._period_changed)
        self.reload()

    def _default_report_date(self):
        year = self.year.value() if hasattr(self, "year") else datetime.date.today().year
        month = (
            self.month.currentIndex() + 1
            if hasattr(self, "month")
            else datetime.date.today().month
        )
        if month == 12:
            return datetime.date(year + 1, 1, 1)
        return datetime.date(year, month + 1, 1)

    def _period_changed(self, *_args):
        self.report_date.setDate(
            QDate.fromString(
                self._default_report_date().isoformat(), Qt.ISODate
            )
        )
        self.reload()

    def _year_month(self):
        return self.year.value(), self.month.currentIndex() + 1

    def reload(self):
        year, month = self._year_month()
        rows = report23.report_rows(self.conn, year, month)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            values = [
                index + 1,
                row["pu"],
                row["inventory_no"],
                row["brand_model"],
                row["type_purpose"],
                row["plate"],
                row["year"],
                row["odometer"],
                row["repair_kind"],
                row["repair_method"],
                row["fault_unit"],
                row["defect"],
                report23._date_display(row["start_date"]),
                report23._date_display(row["planned_date"]),
                row["status_note"],
            ]
            for col, value in enumerate(values):
                _put(
                    self.table,
                    index,
                    col,
                    value if value is not None else "",
                    right=col in (6, 7),
                )
        self.summary.setText(
            "Ремонтов за месяц: %d. Файл будет сохранён в "
            "«Документы\\Учёт механика\\Отчёт № 23»." % len(rows)
        )

    def _vehicles(self):
        VehicleReportDialog(self.conn, self).exec_()
        self.reload()

    def _import_meta(self):
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Загрузить реквизиты из Приложения № 23",
            _folder(),
            "Excel (*.xlsx *.xlsm)",
        )
        if not path:
            return
        try:
            result = report23.import_metadata(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Приложение № 23", str(exc))
            return
        text = (
            "Реквизитов ТС обновлено: %d; строк отчёта: %d."
            % (result["profiles"], result["records"])
        )
        if result["errors"]:
            text += "\n\n" + "\n".join(result["errors"][:10])
        QMessageBox.information(self, "Приложение № 23", text)
        self.reload()

    def _generate(self):
        year, month = self._year_month()
        rows = report23.report_rows(self.conn, year, month)
        if not rows:
            QMessageBox.information(
                self,
                "Приложение № 23",
                "За выбранный месяц нет выполненных ремонтов.",
            )
            return
        try:
            path = report23.generate(
                self.conn,
                year,
                month,
                _folder(),
                _iso(self.report_date),
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Приложение № 23", str(exc))
            return
        QMessageBox.information(
            self,
            "Приложение № 23",
            "Отчёт сформирован:\n%s" % path,
        )
        QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(path)))


__all__ = ["VehicleReportDialog", "Report23Dialog"]
