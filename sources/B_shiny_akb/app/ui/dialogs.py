"""Диалоги добавления / редактирования."""

from __future__ import annotations

from typing import Any

from PyQt5.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDoubleSpinBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QSpinBox,
    QTextEdit,
    QWidget,
)

from app.ui import FormDialog, make_date_edit, qdate_to_iso, warn


class VehicleDialog(FormDialog):
    def __init__(self, parent: QWidget | None, data: dict[str, Any] | None = None) -> None:
        super().__init__(parent, "Автомобиль" if data else "Новый автомобиль")
        data = data or {}
        self.gos = QLineEdit(data.get("gos_number") or "")
        self.brand = QLineEdit(data.get("brand_model") or "")
        self.inv = QLineEdit(data.get("inventory_number") or "")
        self.odo = QSpinBox()
        self.odo.setRange(0, 9_999_999)
        self.odo.setValue(int(data.get("odometer_current") or 0))
        self.slots = QSpinBox()
        self.slots.setRange(1, 12)
        self.slots.setValue(int(data.get("tire_slots") or 4))
        self.notes = QTextEdit(data.get("notes") or "")
        self.notes.setMaximumHeight(80)
        self.form.addRow("Гос. номер *", self.gos)
        self.form.addRow("Марка и модель *", self.brand)
        self.form.addRow("Инвентарный номер", self.inv)
        self.form.addRow("Одометр, км", self.odo)
        self.form.addRow("Мест под шины", self.slots)
        self.form.addRow("Примечание", self.notes)
        self._id = data.get("id")

    def collect(self) -> dict[str, Any] | None:
        if not self.gos.text().strip() or not self.brand.text().strip():
            warn(self, "Заполните гос. номер и марку/модель.")
            return None
        return {
            "id": self._id,
            "gos_number": self.gos.text().strip(),
            "brand_model": self.brand.text().strip(),
            "inventory_number": self.inv.text().strip(),
            "odometer_current": self.odo.value(),
            "tire_slots": self.slots.value(),
            "notes": self.notes.toPlainText().strip(),
        }


class TireDialog(FormDialog):
    def __init__(
        self,
        parent: QWidget | None,
        data: dict[str, Any] | None = None,
        *,
        batch: bool = False,
        suggested_code: str = "",
    ) -> None:
        title = "Партия шин" if batch else ("Шина" if data else "Новая шина")
        super().__init__(parent, title)
        data = data or {}
        self.batch = batch
        self.code = QLineEdit(data.get("unique_code") or suggested_code)
        self.size = QLineEdit(data.get("size") or "")
        self.brand = QLineEdit(data.get("brand") or "")
        self.model = QLineEdit(data.get("model") or "")
        self.season = QComboBox()
        self.season.addItems(["лето", "зима", "всесезон"])
        season = data.get("season") or "всесезон"
        self.season.setCurrentText(season)
        self.mfg = make_date_edit(data.get("manufacture_date"))
        self.buy = make_date_edit(data.get("purchase_date"))
        self.clear_mfg = QCheckBox("не указана")
        self.clear_buy = QCheckBox("не указана")
        if not data.get("manufacture_date"):
            self.clear_mfg.setChecked(True)
        if not data.get("purchase_date"):
            self.clear_buy.setChecked(True)
        self.price = QDoubleSpinBox()
        self.price.setRange(0, 10_000_000)
        self.price.setDecimals(2)
        self.price.setValue(float(data.get("price") or 0))
        self.warranty = QSpinBox()
        self.warranty.setRange(0, 500_000)
        self.warranty.setValue(int(data.get("warranty_km") or 40000))
        self.tread = QDoubleSpinBox()
        self.tread.setRange(0, 50)
        self.tread.setDecimals(1)
        self.tread.setValue(float(data.get("tread_depth_mm") or 0))
        self.gost = QLineEdit(data.get("gost") or "")
        self.condition = QLineEdit(data.get("technical_condition") or "исправна")
        self.notes = QTextEdit(data.get("notes") or "")
        self.notes.setMaximumHeight(70)
        self.count = QSpinBox()
        self.count.setRange(1, 50)
        self.count.setValue(4)

        if batch:
            self.form.addRow("Количество штук", self.count)
            self.form.addRow(QLabel("Коды будут сгенерированы автоматически"))
        else:
            self.form.addRow("Уникальный номер *", self.code)

        self.form.addRow("Размер", self.size)
        self.form.addRow("Производитель", self.brand)
        self.form.addRow("Модель", self.model)
        self.form.addRow("Сезон", self.season)

        mfg_row = QHBoxLayout()
        mfg_row.addWidget(self.mfg)
        mfg_row.addWidget(self.clear_mfg)
        buy_row = QHBoxLayout()
        buy_row.addWidget(self.buy)
        buy_row.addWidget(self.clear_buy)
        self.form.addRow("Дата изготовления", mfg_row)
        self.form.addRow("Дата покупки", buy_row)
        self.form.addRow("Стоимость, ₽", self.price)
        self.form.addRow("Гарантийная норма, км", self.warranty)
        self.form.addRow("Протектор, мм", self.tread)
        self.form.addRow("ГОСТ", self.gost)
        self.form.addRow("Техн. состояние", self.condition)
        self.form.addRow("Примечание", self.notes)
        self._id = data.get("id")

    def collect(self) -> dict[str, Any] | None:
        if not self.batch and not self.code.text().strip():
            warn(self, "Укажите уникальный номер шины.")
            return None
        return {
            "id": self._id,
            "unique_code": self.code.text().strip(),
            "size": self.size.text().strip(),
            "brand": self.brand.text().strip(),
            "model": self.model.text().strip(),
            "season": self.season.currentText(),
            "manufacture_date": None if self.clear_mfg.isChecked() else qdate_to_iso(self.mfg),
            "purchase_date": None if self.clear_buy.isChecked() else qdate_to_iso(self.buy),
            "price": self.price.value() or None,
            "warranty_km": self.warranty.value(),
            "tread_depth_mm": self.tread.value() or None,
            "gost": self.gost.text().strip(),
            "technical_condition": self.condition.text().strip(),
            "notes": self.notes.toPlainText().strip(),
            "batch_count": self.count.value(),
        }


class TireWriteOffDialog(FormDialog):
    def __init__(self, parent: QWidget | None, code: str) -> None:
        super().__init__(parent, f"Списание шины {code}")
        self.reason = QComboBox()
        self.reason.setEditable(True)
        self.reason.addItems(["износ", "повреждение", "утилизация"])
        self.writeoff_date = make_date_edit()
        self.contractor = QLineEdit()
        self.form.addRow("Причина *", self.reason)
        self.form.addRow("Дата передачи на утилизацию *", self.writeoff_date)
        self.form.addRow("Контрагент *", self.contractor)
        hint = QLabel(
            "По Приказу Минприроды № 399 шины передаются на утилизацию\n"
            "в течение 11 месяцев со дня образования отхода."
        )
        hint.setWordWrap(True)
        self.form.addRow(hint)

    def collect(self) -> dict[str, Any] | None:
        if not self.reason.currentText().strip():
            warn(self, "Укажите причину списания.")
            return None
        if not self.contractor.text().strip():
            warn(self, "Укажите контрагента.")
            return None
        return {
            "reason": self.reason.currentText().strip(),
            "writeoff_date": qdate_to_iso(self.writeoff_date),
            "contractor": self.contractor.text().strip(),
        }


class BatteryDialog(FormDialog):
    def __init__(
        self,
        parent: QWidget | None,
        data: dict[str, Any] | None = None,
        suggested_code: str = "",
    ) -> None:
        super().__init__(parent, "АКБ" if data else "Новая АКБ")
        data = data or {}
        self.code = QLineEdit(data.get("unique_code") or suggested_code)
        self.brand = QLineEdit(data.get("brand") or "")
        self.model = QLineEdit(data.get("model") or "")
        self.cap = QSpinBox()
        self.cap.setRange(0, 500)
        self.cap.setValue(int(data.get("capacity_ah") or 60))
        self.buy = make_date_edit(data.get("purchase_date"))
        self.clear_buy = QCheckBox("не указана")
        if not data.get("purchase_date"):
            self.clear_buy.setChecked(True)
        self.price = QDoubleSpinBox()
        self.price.setRange(0, 10_000_000)
        self.price.setDecimals(2)
        self.price.setValue(float(data.get("price") or 0))
        self.notes = QTextEdit(data.get("notes") or "")
        self.notes.setMaximumHeight(70)
        self.form.addRow("Уникальный номер *", self.code)
        self.form.addRow("Производитель", self.brand)
        self.form.addRow("Модель", self.model)
        self.form.addRow("Ёмкость, А·ч", self.cap)
        buy_row = QHBoxLayout()
        buy_row.addWidget(self.buy)
        buy_row.addWidget(self.clear_buy)
        self.form.addRow("Дата покупки", buy_row)
        self.form.addRow("Стоимость, ₽", self.price)
        self.form.addRow("Примечание", self.notes)
        self._id = data.get("id")

    def collect(self) -> dict[str, Any] | None:
        if not self.code.text().strip():
            warn(self, "Укажите уникальный номер АКБ.")
            return None
        return {
            "id": self._id,
            "unique_code": self.code.text().strip(),
            "brand": self.brand.text().strip(),
            "model": self.model.text().strip(),
            "capacity_ah": self.cap.value() or None,
            "purchase_date": None if self.clear_buy.isChecked() else qdate_to_iso(self.buy),
            "price": self.price.value() or None,
            "notes": self.notes.toPlainText().strip(),
        }


class BatteryWriteOffDialog(FormDialog):
    def __init__(self, parent: QWidget | None, code: str) -> None:
        super().__init__(parent, f"Списание АКБ {code}")
        self.reason = QLineEdit()
        self.writeoff_date = make_date_edit()
        self.form.addRow("Причина *", self.reason)
        self.form.addRow("Дата списания *", self.writeoff_date)

    def collect(self) -> dict[str, Any] | None:
        if not self.reason.text().strip():
            warn(self, "Укажите причину.")
            return None
        return {
            "reason": self.reason.text().strip(),
            "writeoff_date": qdate_to_iso(self.writeoff_date),
        }
