"""Вкладка «АКБ»."""

from __future__ import annotations

from PyQt5.QtWidgets import (
    QComboBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QSpinBox,
    QTableWidget,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from datetime import date

from app.database import get_connection
from app.excel_export import export_batteries_list
from app.services import ops
from app.services.act_export import export_input_writeoff_act, items_from_batteries
from app.ui import (
    Toolbar,
    ask,
    error,
    fill_table,
    info,
    make_date_edit,
    qdate_to_iso,
    selected_id,
    warn,
)
from app.ui.dialogs import BatteryDialog, BatteryWriteOffDialog


class BatteriesTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.status = QComboBox()
        self.status.addItem("Все статусы", "")
        for s in ("склад", "на машине", "списана"):
            self.status.addItem(s, s)
        self.search = QLineEdit()
        self.search.setPlaceholderText("Поиск…")
        self.table = QTableWidget()
        self.empty = QLabel(
            "АКБ не найдены. Добавьте АКБ кнопкой «Добавить»."
        )
        self.empty.setObjectName("muted")

        filters = QHBoxLayout()
        filters.addWidget(QLabel("Статус:"))
        filters.addWidget(self.status)
        filters.addWidget(self.search, 1)

        ops_box = QGroupBox("Операции")
        self.op_vehicle = QComboBox()
        self.op_date = make_date_edit()
        self.op_odo = QSpinBox()
        self.op_odo.setRange(0, 9_999_999)
        self.op_stock = QListWidget()
        self.op_mounted = QListWidget()

        op_layout = QVBoxLayout(ops_box)
        row = QHBoxLayout()
        row.addWidget(QLabel("Автомобиль:"))
        row.addWidget(self.op_vehicle, 1)
        row.addWidget(QLabel("Дата:"))
        row.addWidget(self.op_date)
        row.addWidget(QLabel("Одометр:"))
        row.addWidget(self.op_odo)
        op_layout.addLayout(row)
        lists = QHBoxLayout()
        left = QVBoxLayout()
        left.addWidget(QLabel("АКБ на машине"))
        left.addWidget(self.op_mounted)
        right = QVBoxLayout()
        right.addWidget(QLabel("АКБ на складе"))
        right.addWidget(self.op_stock)
        lists.addLayout(left)
        lists.addLayout(right)
        op_layout.addLayout(lists)
        op_layout.addLayout(
            Toolbar(
                [
                    ("Снять с машины", self.remove_bat),
                    ("Поставить на машину", self.install_bat),
                    ("Обновить", self.reload_ops),
                ]
            )
        )

        list_page = QWidget()
        list_layout = QVBoxLayout(list_page)
        list_layout.addLayout(
            Toolbar(
                [
                    ("Добавить", self.add),
                    ("Редактировать", self.edit),
                    ("Списать", self.write_off),
                    ("Удалить", self.delete),
                    ("История", self.show_history),
                    ("Акт ввода/списания", self.export_act),
                    ("Обновить", self.reload),
                ]
            )
        )
        list_layout.addLayout(filters)
        list_layout.addWidget(self.empty)
        list_layout.addWidget(self.table, 1)

        ops_page = QWidget()
        ops_layout = QVBoxLayout(ops_page)
        ops_layout.addWidget(ops_box, 1)

        self.tabs = QTabWidget()
        self.tabs.addTab(list_page, "Список АКБ")
        self.tabs.addTab(ops_page, "Снять / поставить")
        layout = QVBoxLayout(self)
        layout.addWidget(self.tabs)

        self.status.currentIndexChanged.connect(self.reload)
        self.search.textChanged.connect(self.reload)
        self.op_vehicle.currentIndexChanged.connect(self.reload_ops)
        self._load_vehicles()
        self.reload()
        self.reload_ops()

    def _load_vehicles(self) -> None:
        self.op_vehicle.blockSignals(True)
        self.op_vehicle.clear()
        with get_connection() as conn:
            for v in ops.list_vehicles(conn):
                self.op_vehicle.addItem(
                    f"{v['brand_model']} — {v['gos_number']}", v["id"]
                )
        self.op_vehicle.blockSignals(False)

    def reload(self) -> None:
        with get_connection() as conn:
            bats = ops.list_batteries(
                conn,
                status=self.status.currentData() or "",
                search=self.search.text(),
            )
            rows = []
            ids = []
            for b in bats:
                vehicle = ""
                if b["vehicle_gos"]:
                    vehicle = f"{b['vehicle_name']} {b['vehicle_gos']}"
                ids.append(b["id"])
                rows.append(
                    [
                        b["unique_code"],
                        b["brand"] or "",
                        b["model"] or "",
                        b["capacity_ah"] or "",
                        b["status"],
                        vehicle,
                        ops.battery_total_mileage(conn, b["id"]),
                        b["purchase_date"] or "",
                        b["price"] if b["price"] is not None else "",
                    ]
                )
        fill_table(
            self.table,
            [
                "Код",
                "Производитель",
                "Модель",
                "Ёмкость",
                "Статус",
                "Автомобиль",
                "Пробег, км",
                "Покупка",
                "Цена",
            ],
            rows,
            ids=ids,
        )
        self.empty.setVisible(not rows)

    def reload_ops(self) -> None:
        vid = self.op_vehicle.currentData()
        self.op_stock.clear()
        self.op_mounted.clear()
        with get_connection() as conn:
            if vid:
                v = ops.get_vehicle(conn, vid)
                if v:
                    self.op_odo.setValue(v["odometer_current"])
                bat = ops.vehicle_mounted_battery(conn, vid)
                if bat:
                    item = QListWidgetItem(
                        f"{bat['unique_code']} — {bat['brand']} {bat['model']}"
                    )
                    item.setData(256, bat["id"])
                    self.op_mounted.addItem(item)
            for b in ops.list_batteries(conn, status="склад"):
                item = QListWidgetItem(
                    f"{b['unique_code']} — {b['brand']} {b['model']} "
                    f"{b['capacity_ah'] or ''} А·ч"
                )
                item.setData(256, b["id"])
                self.op_stock.addItem(item)

    def add(self) -> None:
        with get_connection() as conn:
            code = ops.next_battery_code(conn)
        dlg = BatteryDialog(self, suggested_code=code)
        if dlg.exec() and (data := dlg.result_data()):
            try:
                with get_connection() as conn:
                    ops.save_battery(conn, data)
                self.reload()
                self.reload_ops()
            except Exception as exc:
                error(self, str(exc))

    def edit(self) -> None:
        bid = selected_id(self.table)
        if not bid:
            warn(self, "Выберите АКБ.")
            return
        with get_connection() as conn:
            b = ops.get_battery(conn, bid)
        if not b:
            return
        dlg = BatteryDialog(self, dict(b))
        if dlg.exec() and (data := dlg.result_data()):
            try:
                with get_connection() as conn:
                    ops.save_battery(conn, data)
                self.reload()
            except Exception as exc:
                error(self, str(exc))

    def write_off(self) -> None:
        bid = selected_id(self.table)
        if not bid:
            warn(self, "Выберите АКБ.")
            return
        with get_connection() as conn:
            b = ops.get_battery(conn, bid)
        if not b:
            return
        dlg = BatteryWriteOffDialog(self, b["unique_code"])
        if dlg.exec() and (data := dlg.result_data()):
            try:
                with get_connection() as conn:
                    ops.write_off_battery(
                        conn, bid, data["reason"], data["writeoff_date"]
                    )
                self.reload()
                self.reload_ops()
            except Exception as exc:
                error(self, str(exc))

    def delete(self) -> None:
        bid = selected_id(self.table)
        if not bid:
            warn(self, "Выберите АКБ.")
            return
        if not ask(self, "Удалить АКБ без истории?"):
            return
        try:
            with get_connection() as conn:
                ops.delete_battery(conn, bid)
            self.reload()
            self.reload_ops()
        except Exception as exc:
            error(self, str(exc))

    def show_history(self) -> None:
        bid = selected_id(self.table)
        if not bid:
            warn(self, "Выберите АКБ.")
            return
        with get_connection() as conn:
            hist = ops.battery_install_history(conn, battery_id=bid)
        if not hist:
            info(self, "История установок пуста.")
            return
        lines = []
        for h in hist:
            lines.append(
                f"{h['install_date']} → {h['remove_date'] or 'сейчас'} | "
                f"{h['brand_model']} {h['gos_number']} | "
                f"одометр {h['install_odometer']}–{h['remove_odometer'] or '…'}"
            )
        info(self, "\n".join(lines))

    def remove_bat(self) -> None:
        vid = self.op_vehicle.currentData()
        items = self.op_mounted.selectedItems() or [
            self.op_mounted.item(i) for i in range(self.op_mounted.count())
        ]
        if not vid or not items:
            warn(self, "Нет АКБ для снятия.")
            return
        bid = items[0].data(256)
        try:
            with get_connection() as conn:
                ops.remove_battery(
                    conn, vid, bid, qdate_to_iso(self.op_date), self.op_odo.value()
                )
            info(self, "АКБ снята.")
            self.reload()
            self.reload_ops()
        except Exception as exc:
            error(self, str(exc))

    def install_bat(self) -> None:
        vid = self.op_vehicle.currentData()
        items = self.op_stock.selectedItems()
        if not vid or not items:
            warn(self, "Выберите АКБ со склада.")
            return
        bid = items[0].data(256)
        try:
            with get_connection() as conn:
                ops.install_battery(
                    conn, vid, bid, qdate_to_iso(self.op_date), self.op_odo.value()
                )
            info(self, "АКБ установлена.")
            self.reload()
            self.reload_ops()
        except Exception as exc:
            error(self, str(exc))

    def export_list(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "Экспорт списка АКБ", "акб.xlsx", "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                export_batteries_list(conn, path)
            info(self, f"Сохранено: {path}")
        except Exception as exc:
            error(self, str(exc))

    def export_act(self) -> None:
        bid = selected_id(self.table)
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Акт ввода/списания АКБ",
            f"акт_ввода_списания_акб_{date.today().isoformat()}.xlsx",
            "Excel (*.xlsx)",
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                items = items_from_batteries(conn, [bid] if bid else None)
                if not items:
                    warn(self, "Нет АКБ для акта.")
                    return
                export_input_writeoff_act(
                    conn, path, items, title_note="АКБ — ввод/списание"
                )
            info(self, f"Акт сохранён:\n{path}\nПозиций: {len(items)}")
        except Exception as exc:
            error(self, str(exc))
