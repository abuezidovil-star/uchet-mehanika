"""Вкладка «Установка» — неразмещённые объекты склада → закрепление за авто."""

from __future__ import annotations

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QComboBox,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QSpinBox,
    QSplitter,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from app.database import get_connection
from app.services import ops
from app.services.equipment import (
    install_equipment,
    list_equipment,
    list_equipment_categories,
    vehicle_mounted_equipment,
)
from app.ui import Toolbar, error, info, make_date_edit, qdate_to_iso, warn


class InstallTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.kind_tabs = QTabWidget()
        self._eq_panels: dict[str, dict] = {}

        self.kind_tabs.addTab(self._build_tires_panel(), "Шины")
        self.kind_tabs.addTab(self._build_batteries_panel(), "АКБ")

        layout = QVBoxLayout(self)
        layout.addWidget(
            QLabel(
                "Слева — объекты со склада (не на авто). "
                "Выделите один или несколько, выберите авто справа → «Закрепить». "
                "Домкрат, насос и новые типы появляются отдельными закладками."
            )
        )
        layout.addWidget(self.kind_tabs)
        self.reload()

    def _build_tires_panel(self) -> QWidget:
        panel = QWidget()
        self.tire_list = QListWidget()
        self.tire_list.setSelectionMode(QListWidget.ExtendedSelection)
        self.tire_vehicle = QComboBox()
        self.tire_date = make_date_edit()
        self.tire_odo = QSpinBox()
        self.tire_odo.setRange(0, 9_999_999)
        self.tire_on_car = QListWidget()
        self.tire_on_car.setSelectionMode(QListWidget.NoSelection)
        self.tire_slots_label = QLabel("Места: —")
        self.tire_vehicle.currentIndexChanged.connect(self._refresh_tire_vehicle)

        left = QGroupBox("На складе (не размещены)")
        left_l = QVBoxLayout(left)
        left_l.addWidget(self.tire_list)
        left_l.addLayout(
            Toolbar(
                [
                    ("Выделить все", self.tire_list.selectAll),
                    ("Снять выделение", self.tire_list.clearSelection),
                    ("Обновить", self.reload),
                ]
            )
        )
        right = QGroupBox("Закрепить за автомобилем")
        right_l = QVBoxLayout(right)
        row = QHBoxLayout()
        row.addWidget(QLabel("Автомобиль:"))
        row.addWidget(self.tire_vehicle, 1)
        right_l.addLayout(row)
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Дата:"))
        row2.addWidget(self.tire_date)
        row2.addWidget(QLabel("Одометр:"))
        row2.addWidget(self.tire_odo)
        right_l.addLayout(row2)
        right_l.addWidget(self.tire_slots_label)
        right_l.addWidget(QLabel("Уже на авто:"))
        right_l.addWidget(self.tire_on_car)
        right_l.addLayout(
            Toolbar([("Закрепить выбранные за авто", self._install_tires)])
        )
        split = QSplitter()
        split.addWidget(left)
        split.addWidget(right)
        lay = QVBoxLayout(panel)
        lay.addWidget(split)
        return panel

    def _build_batteries_panel(self) -> QWidget:
        panel = QWidget()
        self.bat_list = QListWidget()
        self.bat_list.setSelectionMode(QListWidget.ExtendedSelection)
        self.bat_vehicle = QComboBox()
        self.bat_date = make_date_edit()
        self.bat_odo = QSpinBox()
        self.bat_odo.setRange(0, 9_999_999)
        self.bat_on_car = QListWidget()
        self.bat_on_car.setSelectionMode(QListWidget.NoSelection)
        self.bat_vehicle.currentIndexChanged.connect(self._refresh_bat_vehicle)

        left = QGroupBox("На складе (не размещены)")
        left_l = QVBoxLayout(left)
        left_l.addWidget(self.bat_list)
        left_l.addLayout(
            Toolbar(
                [
                    ("Выделить все", self.bat_list.selectAll),
                    ("Снять выделение", self.bat_list.clearSelection),
                    ("Обновить", self.reload),
                ]
            )
        )
        right = QGroupBox("Закрепить за автомобилем")
        right_l = QVBoxLayout(right)
        row = QHBoxLayout()
        row.addWidget(QLabel("Автомобиль:"))
        row.addWidget(self.bat_vehicle, 1)
        right_l.addLayout(row)
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Дата:"))
        row2.addWidget(self.bat_date)
        row2.addWidget(QLabel("Одометр:"))
        row2.addWidget(self.bat_odo)
        right_l.addLayout(row2)
        right_l.addWidget(QLabel("Уже на авто (1 АКБ):"))
        right_l.addWidget(self.bat_on_car)
        right_l.addLayout(
            Toolbar([("Закрепить выбранную АКБ за авто", self._install_batteries)])
        )
        split = QSplitter()
        split.addWidget(left)
        split.addWidget(right)
        lay = QVBoxLayout(panel)
        lay.addWidget(split)
        return panel

    def _build_equipment_panel(self, category: str) -> QWidget:
        panel = QWidget()
        lst = QListWidget()
        lst.setSelectionMode(QListWidget.ExtendedSelection)
        vehicle = QComboBox()
        dt = make_date_edit()
        odo = QSpinBox()
        odo.setRange(0, 9_999_999)
        on_car = QListWidget()
        on_car.setSelectionMode(QListWidget.NoSelection)

        def refresh_vehicle() -> None:
            vid = vehicle.currentData()
            on_car.clear()
            if not vid:
                return
            with get_connection() as conn:
                v = ops.get_vehicle(conn, vid)
                if v:
                    odo.setValue(int(v["odometer_current"] or 0))
                for e in vehicle_mounted_equipment(conn, vid, category):
                    on_car.addItem(
                        f"{e['unique_code']} | {e['name'] or ''} "
                        f"{e['brand'] or ''} {e['model'] or ''}".strip()
                    )

        vehicle.currentIndexChanged.connect(refresh_vehicle)

        def do_install() -> None:
            ids = [
                int(i.data(Qt.UserRole))
                for i in lst.selectedItems()
                if i.data(Qt.UserRole) is not None
            ]
            vid = vehicle.currentData()
            if not ids:
                warn(self, "Выделите объекты слева.")
                return
            if not vid:
                warn(self, "Выберите автомобиль.")
                return
            try:
                with get_connection() as conn:
                    install_equipment(
                        conn,
                        vid,
                        ids,
                        qdate_to_iso(dt),
                        odo.value(),
                        notes="установка со склада",
                    )
                    v = ops.get_vehicle(conn, vid)
                info(
                    self,
                    f"Закреплено ({category}): {len(ids)}\n"
                    f"Авто: {v['brand_model']} {v['gos_number']}",
                )
                self.reload()
            except Exception as exc:
                error(self, str(exc))

        left = QGroupBox("На складе (не размещены)")
        left_l = QVBoxLayout(left)
        left_l.addWidget(lst)
        left_l.addLayout(
            Toolbar(
                [
                    ("Выделить все", lst.selectAll),
                    ("Снять выделение", lst.clearSelection),
                    ("Обновить", self.reload),
                ]
            )
        )
        right = QGroupBox("Закрепить за автомобилем")
        right_l = QVBoxLayout(right)
        row = QHBoxLayout()
        row.addWidget(QLabel("Автомобиль:"))
        row.addWidget(vehicle, 1)
        right_l.addLayout(row)
        row2 = QHBoxLayout()
        row2.addWidget(QLabel("Дата:"))
        row2.addWidget(dt)
        row2.addWidget(QLabel("Одометр:"))
        row2.addWidget(odo)
        right_l.addLayout(row2)
        right_l.addWidget(QLabel("Уже на авто:"))
        right_l.addWidget(on_car)
        right_l.addLayout(
            Toolbar([("Закрепить выбранные за авто", do_install)])
        )
        split = QSplitter()
        split.addWidget(left)
        split.addWidget(right)
        lay = QVBoxLayout(panel)
        lay.addWidget(split)

        self._eq_panels[category] = {
            "list": lst,
            "vehicle": vehicle,
            "odo": odo,
            "refresh": refresh_vehicle,
        }
        return panel

    def _fill_vehicles(self, combo: QComboBox) -> None:
        current = combo.currentData()
        combo.blockSignals(True)
        combo.clear()
        with get_connection() as conn:
            for v in ops.list_vehicles(conn):
                combo.addItem(
                    f"{v['brand_model']} — {v['gos_number']} "
                    f"(одометр {v['odometer_current']})",
                    v["id"],
                )
        if current is not None:
            for i in range(combo.count()):
                if combo.itemData(i) == current:
                    combo.setCurrentIndex(i)
                    break
        combo.blockSignals(False)

    def _sync_equipment_tabs(self) -> None:
        with get_connection() as conn:
            cats = [
                c
                for c in list_equipment_categories(conn)
                if c not in ("шины", "акб")
            ]
            # только те, где есть склад, или уже есть вкладка
            stock_cats = {
                r["category"]
                for r in conn.execute(
                    "SELECT DISTINCT category FROM equipment WHERE status='склад'"
                ).fetchall()
            }
        wanted = [c for c in cats if c in stock_cats or c in self._eq_panels]
        # удалить лишние вкладки (индексы 2+)
        existing = set(self._eq_panels.keys())
        for cat in list(existing):
            if cat not in wanted:
                # найти и удалить вкладку
                for i in range(self.kind_tabs.count() - 1, 1, -1):
                    if self.kind_tabs.tabText(i).lower().startswith(cat):
                        self.kind_tabs.removeTab(i)
                        break
                self._eq_panels.pop(cat, None)
        for cat in wanted:
            if cat not in self._eq_panels:
                title = cat.capitalize()
                self.kind_tabs.addTab(self._build_equipment_panel(cat), title)

    def reload(self) -> None:
        self._sync_equipment_tabs()
        self._fill_vehicles(self.tire_vehicle)
        self._fill_vehicles(self.bat_vehicle)
        for panel in self._eq_panels.values():
            self._fill_vehicles(panel["vehicle"])

        self.tire_list.clear()
        self.bat_list.clear()
        with get_connection() as conn:
            for t in ops.list_tires(conn, status="склад"):
                item = QListWidgetItem(
                    f"{t['unique_code']}  |  {t['size'] or '—'}  |  "
                    f"{t['season'] or '—'}  |  "
                    f"{(t['brand'] or '')} {(t['model'] or '')}".strip()
                )
                item.setData(Qt.UserRole, t["id"])
                self.tire_list.addItem(item)
            for b in ops.list_batteries(conn, status="склад"):
                item = QListWidgetItem(
                    f"{b['unique_code']}  |  {b['brand'] or ''} {b['model'] or ''}  |  "
                    f"{b['capacity_ah'] or '—'} А·ч"
                )
                item.setData(Qt.UserRole, b["id"])
                self.bat_list.addItem(item)
            for cat, panel in self._eq_panels.items():
                panel["list"].clear()
                for e in list_equipment(conn, category=cat, status="склад"):
                    item = QListWidgetItem(
                        f"{e['unique_code']}  |  {e['name'] or ''}  |  "
                        f"{e['brand'] or ''} {e['model'] or ''}".strip()
                        + (f"  |  акт {e['act_number']}" if e["act_number"] else "")
                    )
                    item.setData(Qt.UserRole, e["id"])
                    panel["list"].addItem(item)

        self._refresh_tire_vehicle()
        self._refresh_bat_vehicle()
        for panel in self._eq_panels.values():
            panel["refresh"]()

    def _refresh_tire_vehicle(self) -> None:
        vid = self.tire_vehicle.currentData()
        self.tire_on_car.clear()
        if not vid:
            self.tire_slots_label.setText("Места: —")
            return
        with get_connection() as conn:
            v = ops.get_vehicle(conn, vid)
            if v:
                self.tire_odo.setValue(int(v["odometer_current"] or 0))
            slots = ops.vehicle_tire_slots(conn, vid)
            free = ops.free_tire_slots(conn, vid)
            self.tire_slots_label.setText(
                f"Места под шины: занято {slots - free} из {slots}, свободно {free}."
            )
            for t in ops.vehicle_mounted_tires(conn, vid):
                self.tire_on_car.addItem(
                    f"{t['unique_code']} | {t['size'] or ''} | {t['season'] or ''}"
                )

    def _refresh_bat_vehicle(self) -> None:
        vid = self.bat_vehicle.currentData()
        self.bat_on_car.clear()
        if not vid:
            return
        with get_connection() as conn:
            v = ops.get_vehicle(conn, vid)
            if v:
                self.bat_odo.setValue(int(v["odometer_current"] or 0))
            bat = ops.vehicle_mounted_battery(conn, vid)
            if bat:
                self.bat_on_car.addItem(
                    f"{bat['unique_code']} — {bat['brand'] or ''} {bat['model'] or ''}"
                )

    def _selected_ids(self, list_w: QListWidget) -> list[int]:
        return [
            int(item.data(Qt.UserRole))
            for item in list_w.selectedItems()
            if item.data(Qt.UserRole) is not None
        ]

    def _install_tires(self) -> None:
        ids = self._selected_ids(self.tire_list)
        vid = self.tire_vehicle.currentData()
        if not ids:
            warn(self, "Выделите одну или несколько шин.")
            return
        if not vid:
            warn(self, "Выберите автомобиль.")
            return
        try:
            with get_connection() as conn:
                ops.install_tires(
                    conn,
                    vid,
                    ids,
                    qdate_to_iso(self.tire_date),
                    self.tire_odo.value(),
                    notes="установка со склада",
                )
                v = ops.get_vehicle(conn, vid)
            info(
                self,
                f"Закреплено шин: {len(ids)}\n"
                f"Авто: {v['brand_model']} {v['gos_number']}",
            )
            self.reload()
        except Exception as exc:
            error(self, str(exc))

    def _install_batteries(self) -> None:
        ids = self._selected_ids(self.bat_list)
        vid = self.bat_vehicle.currentData()
        if not ids:
            warn(self, "Выделите АКБ.")
            return
        if len(ids) > 1:
            warn(self, "На авто ставится одна АКБ.")
            return
        if not vid:
            warn(self, "Выберите автомобиль.")
            return
        try:
            with get_connection() as conn:
                ops.install_battery(
                    conn,
                    vid,
                    ids[0],
                    qdate_to_iso(self.bat_date),
                    self.bat_odo.value(),
                    notes="установка со склада",
                )
                v = ops.get_vehicle(conn, vid)
                bat = ops.get_battery(conn, ids[0])
            info(
                self,
                f"АКБ {bat['unique_code']} → {v['brand_model']} {v['gos_number']}",
            )
            self.reload()
        except Exception as exc:
            error(self, str(exc))
