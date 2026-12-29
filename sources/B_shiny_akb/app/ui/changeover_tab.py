"""Вкладка «Переобувка» — варианты А и Б."""

from __future__ import annotations

from PyQt5.QtWidgets import (
    QComboBox,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QSpinBox,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from app.database import get_connection
from app.services import ops
from app.ui import Toolbar, error, info, make_date_edit, qdate_to_iso, warn


class ChangeoverTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        tabs = QTabWidget()
        tabs.addTab(self._one_click_panel(), "Одной кнопкой")
        tabs.addTab(self._two_step_panel(), "Двумя шагами")
        layout = QVBoxLayout(self)
        layout.addWidget(tabs)

    def _vehicle_combo(self) -> QComboBox:
        combo = QComboBox()
        with get_connection() as conn:
            for v in ops.list_vehicles(conn):
                combo.addItem(
                    f"{v['brand_model']} — {v['gos_number']} (одометр {v['odometer_current']})",
                    v["id"],
                )
        return combo

    def _fill_stock_tires(self, list_w: QListWidget) -> None:
        list_w.clear()
        with get_connection() as conn:
            for t in ops.list_tires(conn, status="склад"):
                item = QListWidgetItem(
                    f"{t['unique_code']} | {t['size']} | {t['season']} | "
                    f"{t['brand'] or ''} {t['model'] or ''}".strip()
                )
                item.setData(256, t["id"])  # Qt.UserRole
                list_w.addItem(item)

    def _fill_mounted_tires(self, list_w: QListWidget, vehicle_id: int | None) -> None:
        list_w.clear()
        if not vehicle_id:
            return
        with get_connection() as conn:
            for t in ops.vehicle_mounted_tires(conn, vehicle_id):
                item = QListWidgetItem(
                    f"{t['unique_code']} | {t['size']} | {t['season']}"
                )
                item.setData(256, t["id"])
                item.setSelected(True)
                list_w.addItem(item)

    def _selected_tire_ids(self, list_w: QListWidget) -> list[int]:
        return [item.data(256) for item in list_w.selectedItems()]

    def _one_click_panel(self) -> QWidget:
        panel = QWidget()
        self.oc_vehicle = self._vehicle_combo()
        self.oc_date = make_date_edit()
        self.oc_odo = QSpinBox()
        self.oc_odo.setRange(0, 9_999_999)
        self.oc_current = QListWidget()
        self.oc_stock = QListWidget()
        self.oc_stock.setSelectionMode(QListWidget.MultiSelection)

        def refresh() -> None:
            vid = self.oc_vehicle.currentData()
            with get_connection() as conn:
                v = ops.get_vehicle(conn, vid) if vid else None
            if v:
                self.oc_odo.setValue(v["odometer_current"])
            self._fill_mounted_tires(self.oc_current, vid)
            self._fill_stock_tires(self.oc_stock)

        self.oc_vehicle.currentIndexChanged.connect(refresh)

        form = QVBoxLayout(panel)
        row = QHBoxLayout()
        row.addWidget(QLabel("Автомобиль:"))
        row.addWidget(self.oc_vehicle, 1)
        row.addWidget(QLabel("Дата:"))
        row.addWidget(self.oc_date)
        row.addWidget(QLabel("Одометр:"))
        row.addWidget(self.oc_odo)
        form.addLayout(row)

        cols = QHBoxLayout()
        left = QGroupBox("Сейчас на машине (будут сняты)")
        left_l = QVBoxLayout(left)
        left_l.addWidget(self.oc_current)
        right = QGroupBox("Шины со склада (выберите, что ставим)")
        right_l = QVBoxLayout(right)
        right_l.addWidget(self.oc_stock)
        cols.addWidget(left)
        cols.addWidget(right)
        form.addLayout(cols)
        form.addLayout(
            Toolbar(
                [
                    ("Выполнить переобувку", self._do_one_click),
                    ("Обновить списки", refresh),
                ]
            )
        )
        refresh()
        return panel

    def _do_one_click(self) -> None:
        vid = self.oc_vehicle.currentData()
        if not vid:
            warn(self, "Выберите автомобиль.")
            return
        new_ids = self._selected_tire_ids(self.oc_stock)
        try:
            with get_connection() as conn:
                ops.changeover_one_click(
                    conn,
                    vid,
                    new_ids,
                    self.oc_odo.value(),
                    qdate_to_iso(self.oc_date),
                )
            info(self, "Переобувка выполнена.")
            # обновить списки
            self.oc_vehicle.currentIndexChanged.emit(self.oc_vehicle.currentIndex())
            self._refresh_vehicle_combos()
        except Exception as exc:
            error(self, str(exc))

    def _two_step_panel(self) -> QWidget:
        panel = QWidget()
        layout = QHBoxLayout(panel)

        # Снять
        remove_box = QGroupBox("Шаг 1 — Снять")
        self.rm_vehicle = self._vehicle_combo()
        self.rm_date = make_date_edit()
        self.rm_odo = QSpinBox()
        self.rm_odo.setRange(0, 9_999_999)
        self.rm_list = QListWidget()
        self.rm_list.setSelectionMode(QListWidget.MultiSelection)

        def refresh_rm() -> None:
            vid = self.rm_vehicle.currentData()
            with get_connection() as conn:
                v = ops.get_vehicle(conn, vid) if vid else None
            if v:
                self.rm_odo.setValue(v["odometer_current"])
            self._fill_mounted_tires(self.rm_list, vid)
            for i in range(self.rm_list.count()):
                self.rm_list.item(i).setSelected(True)

        self.rm_vehicle.currentIndexChanged.connect(refresh_rm)
        rm_l = QVBoxLayout(remove_box)
        rm_l.addWidget(QLabel("Автомобиль"))
        rm_l.addWidget(self.rm_vehicle)
        row = QHBoxLayout()
        row.addWidget(QLabel("Дата"))
        row.addWidget(self.rm_date)
        row.addWidget(QLabel("Одометр"))
        row.addWidget(self.rm_odo)
        rm_l.addLayout(row)
        rm_l.addWidget(self.rm_list)
        rm_l.addLayout(Toolbar([("Снять выбранные", self._do_remove)]))

        # Поставить
        install_box = QGroupBox("Шаг 2 — Поставить")
        self.in_vehicle = self._vehicle_combo()
        self.in_date = make_date_edit()
        self.in_odo = QSpinBox()
        self.in_odo.setRange(0, 9_999_999)
        self.in_list = QListWidget()
        self.in_list.setSelectionMode(QListWidget.MultiSelection)

        def refresh_in() -> None:
            vid = self.in_vehicle.currentData()
            with get_connection() as conn:
                v = ops.get_vehicle(conn, vid) if vid else None
            if v:
                self.in_odo.setValue(v["odometer_current"])
            self._fill_stock_tires(self.in_list)

        self.in_vehicle.currentIndexChanged.connect(refresh_in)
        in_l = QVBoxLayout(install_box)
        in_l.addWidget(QLabel("Автомобиль"))
        in_l.addWidget(self.in_vehicle)
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Дата"))
        row2.addWidget(self.in_date)
        row2.addWidget(QLabel("Одометр"))
        row2.addWidget(self.in_odo)
        in_l.addLayout(row2)
        in_l.addWidget(self.in_list)
        in_l.addLayout(Toolbar([("Поставить выбранные", self._do_install)]))

        layout.addWidget(remove_box)
        layout.addWidget(install_box)
        refresh_rm()
        refresh_in()
        return panel

    def _do_remove(self) -> None:
        vid = self.rm_vehicle.currentData()
        ids = self._selected_tire_ids(self.rm_list)
        if not vid or not ids:
            warn(self, "Выберите автомобиль и шины для снятия.")
            return
        try:
            with get_connection() as conn:
                ops.remove_tires(
                    conn,
                    vid,
                    ids,
                    qdate_to_iso(self.rm_date),
                    self.rm_odo.value(),
                    remove_reason="снятие",
                )
            info(self, f"Снято шин: {len(ids)}")
            self.rm_vehicle.currentIndexChanged.emit(self.rm_vehicle.currentIndex())
            self.in_vehicle.currentIndexChanged.emit(self.in_vehicle.currentIndex())
            self._refresh_vehicle_combos()
        except Exception as exc:
            error(self, str(exc))

    def _do_install(self) -> None:
        vid = self.in_vehicle.currentData()
        ids = self._selected_tire_ids(self.in_list)
        if not vid or not ids:
            warn(self, "Выберите автомобиль и шины со склада.")
            return
        try:
            with get_connection() as conn:
                ops.install_tires(
                    conn,
                    vid,
                    ids,
                    qdate_to_iso(self.in_date),
                    self.in_odo.value(),
                )
            info(self, f"Установлено шин: {len(ids)}")
            self.rm_vehicle.currentIndexChanged.emit(self.rm_vehicle.currentIndex())
            self.in_vehicle.currentIndexChanged.emit(self.in_vehicle.currentIndex())
            self._refresh_vehicle_combos()
        except Exception as exc:
            error(self, str(exc))

    def _refresh_vehicle_combos(self) -> None:
        """Обновить подписи одометра в комбобоксах."""
        combos = [
            getattr(self, name, None)
            for name in ("oc_vehicle", "rm_vehicle", "in_vehicle")
        ]
        with get_connection() as conn:
            vehicles = {v["id"]: v for v in ops.list_vehicles(conn)}
        for combo in combos:
            if combo is None:
                continue
            for i in range(combo.count()):
                vid = combo.itemData(i)
                v = vehicles.get(vid)
                if v:
                    combo.setItemText(
                        i,
                        f"{v['brand_model']} — {v['gos_number']} "
                        f"(одометр {v['odometer_current']})",
                    )
