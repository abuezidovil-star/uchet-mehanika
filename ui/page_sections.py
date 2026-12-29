# -*- coding: utf-8 -*-
"""Вкладка «Участки»: раскладка машин и добавление новых участков."""

from PyQt5.QtWidgets import (
    QAbstractItemView,
    QComboBox,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core import db as core_db
from core import gsm_journals, norm


class SectionsPage(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.conn = core_db.shared_connection()
        self._sections = []
        self._build()
        self.reload()

    def _build(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(8, 8, 8, 8)
        head = QHBoxLayout()
        self.summary = QLabel("")
        head.addWidget(self.summary)
        head.addStretch(1)
        add_button = QPushButton("Добавить участок")
        add_button.clicked.connect(self._add_section)
        refresh_button = QPushButton("Обновить")
        refresh_button.clicked.connect(self.reload)
        save_button = QPushButton("Сохранить изменения")
        save_button.clicked.connect(self._save)
        head.addWidget(add_button)
        head.addWidget(refresh_button)
        head.addWidget(save_button)
        layout.addLayout(head)

        self.note = QLabel(
            "Перемещение машины меняет её участок. При сохранении номера "
            "путевых листов в открытых месяцах будут пересчитаны; закрытые "
            "месяцы и уже сформированные журналы не изменяются."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)

        self.table = QTableWidget()
        self.table.setColumnCount(6)
        self.table.setHorizontalHeaderLabels(
            [
                "Госномер",
                "Марка / модель",
                "Инв. №",
                "Лист ежедневника",
                "Статус",
                "Участок",
            ]
        )
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.verticalHeader().setVisible(False)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.ResizeToContents)
        layout.addWidget(self.table, 1)

    def reload(self):
        self._sections = self._load_sections()
        rows = self.conn.execute(
            """
            SELECT mv.id, mv.plate, mv.brand_model, mv.inventory_no,
                   mv.section, COALESCE(r.written_off, 0) AS written_off,
                   EXISTS(
                       SELECT 1 FROM daily_vehicles dv
                       WHERE dv.vehicle_id = mv.id
                   ) AS in_daily,
                   (
                       SELECT GROUP_CONCAT(dv.sheet_name, ', ')
                       FROM daily_vehicles dv
                       WHERE dv.vehicle_id = mv.id
                   ) AS sheets
            FROM master_vehicles mv
            LEFT JOIN master_vehicle_registry r
                ON r.vehicle_id = mv.id
            WHERE NOT EXISTS (
                SELECT 1 FROM daily_vehicles dv2
                WHERE dv2.vehicle_id = mv.id AND dv2.is_equipment = 1
            )
            ORDER BY mv.section, mv.plate
            """
        ).fetchall()
        self.table.setRowCount(len(rows))
        assigned = 0
        for index, row in enumerate(rows):
            section = str(row["section"] or "")
            if section:
                assigned += 1
            self.table.setItem(index, 0, QTableWidgetItem(row["plate"] or ""))
            self.table.setItem(
                index, 1, QTableWidgetItem(row["brand_model"] or "")
            )
            self.table.setItem(
                index, 2, QTableWidgetItem(row["inventory_no"] or "")
            )
            self.table.setItem(
                index, 3, QTableWidgetItem(row["sheets"] or "")
            )
            status = (
                "списан"
                if row["written_off"]
                else ("в ежедневнике" if row["in_daily"] else "нет в ежедневнике")
            )
            self.table.setItem(index, 4, QTableWidgetItem(status))
            combo = QComboBox()
            combo.addItem("— не назначен —", "")
            for name in self._sections:
                combo.addItem(name, name)
            position = combo.findData(section)
            combo.setCurrentIndex(max(0, position))
            combo.setProperty("original_section", section)
            combo.setProperty("vehicle_id", int(row["id"]))
            self.table.setCellWidget(index, 5, combo)
        self.summary.setText(
            "Машин: %d; с участком: %d; участков: %d"
            % (len(rows), assigned, len(self._sections))
        )

    def _load_sections(self):
        names = []
        seen = set()
        for row in self.conn.execute(
            "SELECT name FROM master_sections ORDER BY name"
        ).fetchall():
            name = str(row["name"] or "")
            key = norm.normalize_section(name)
            if name and key not in seen:
                names.append(name)
                seen.add(key)
        for row in self.conn.execute(
            "SELECT DISTINCT section FROM master_vehicles "
            "WHERE TRIM(section) <> ''"
        ).fetchall():
            name = str(row["section"] or "")
            key = norm.normalize_section(name)
            if name and key not in seen:
                names.append(name)
                seen.add(key)
        return sorted(names)

    def _add_section(self):
        name, ok = QInputDialog.getText(
            self, "Новый участок", "Название участка:"
        )
        if not ok:
            return
        name = str(name or "").strip()
        key = norm.normalize_section(name)
        if not key:
            QMessageBox.warning(
                self, "Новый участок", "Введите название участка."
            )
            return
        if any(norm.normalize_section(item) == key for item in self._sections):
            QMessageBox.information(
                self, "Новый участок", "Такой участок уже есть."
            )
            return
        with core_db.transaction(self.conn):
            self.conn.execute(
                "INSERT INTO master_sections (name, name_key) VALUES (?, ?)",
                (name, key),
            )
        self.reload()

    def _save(self):
        changes = []
        for index in range(self.table.rowCount()):
            combo = self.table.cellWidget(index, 5)
            if not isinstance(combo, QComboBox):
                continue
            new_section = str(combo.currentData() or "")
            old_section = str(combo.property("original_section") or "")
            if new_section == old_section:
                continue
            changes.append(
                (
                    int(combo.property("vehicle_id")),
                    new_section,
                    old_section,
                )
            )
        if not changes:
            QMessageBox.information(
                self, "Участки", "Изменений нет."
            )
            return
        try:
            with core_db.transaction(self.conn):
                for vehicle_id, new_section, _old_section in changes:
                    if new_section:
                        key = norm.normalize_section(new_section)
                        existing = self.conn.execute(
                            "SELECT id FROM master_sections WHERE name_key = ?",
                            (key,),
                        ).fetchone()
                        if existing is None:
                            self.conn.execute(
                                "INSERT INTO master_sections (name, name_key) "
                                "VALUES (?, ?)",
                                (new_section, key),
                            )
                    else:
                        key = ""
                    self.conn.execute(
                        "UPDATE master_vehicles SET section = ?, "
                        "section_key = ?, updated_at = datetime('now') "
                        "WHERE id = ?",
                        (new_section, key, int(vehicle_id)),
                    )
                self._last_renumbered = gsm_journals.renumber_open_months(
                    self.conn
                )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Участки", str(exc))
            return
        self.reload()
        window = self.window()
        refresh_all = getattr(window, "refresh_all", None)
        if callable(refresh_all):
            refresh_all()
        QMessageBox.information(
            self,
            "Участки",
            "Сохранено. Изменено машин: %d.%s"
            % (
                len(changes),
                (
                    "\nПересчитаны номера в открытых месяцах: %d."
                    % self._last_renumbered
                    if getattr(self, "_last_renumbered", 0)
                    else ""
                ),
            ),
        )

    def refresh(self):
        self.reload()

    def showEvent(self, event):
        super().showEvent(event)
        if self.isVisible():
            self.reload()
