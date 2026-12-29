"""Вкладка «Автомобили»: список, карточка с разделами установленного ТМЦ, ежедневник."""

from __future__ import annotations

from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTabWidget,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from app.database import get_connection
from app.excel_export import export_vehicles_list
from app.services import ops
from app.services.equipment import (
    remove_equipment,
    vehicle_mounted_categories,
    vehicle_mounted_equipment,
    write_off_equipment,
)
from app.services.ezhednevnik import (
    create_ezhednevnik_template,
    import_ezhednevnik,
    monthly_odometer_summary,
    vehicle_tire_wear_rows,
)
from app.ui import (
    CRIT_BG,
    WARN_BG,
    Toolbar,
    ask,
    error,
    fill_table,
    info,
    make_date_edit,
    qdate_to_iso,
    selected_id,
    selected_ids_multi,
    warn,
)
from app.ui.dialogs import (
    BatteryWriteOffDialog,
    TireWriteOffDialog,
    VehicleDialog,
)
from app.ui.tire_card import TireCardDialog


def _cat_title(category: str) -> str:
    return "АКБ" if category == "акб" else category.capitalize()


class VehiclesTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.search = QLineEdit()
        self.search.setPlaceholderText("Поиск по номеру, марке, инвентарному…")
        self.search.textChanged.connect(self.reload)

        self.table = QTableWidget()
        self.detail = QTextEdit()
        self.detail.setReadOnly(True)
        self.detail.setMaximumHeight(110)

        self.mounted_tabs = QTabWidget()
        self._mounted_tables: dict[str, QTableWidget] = {}
        self.mounted_hint = QLabel(
            "Выберите автомобиль — справа откроются разделы того, что на нём установлено."
        )
        self.mounted_hint.setWordWrap(True)

        self.remove_date = make_date_edit()
        self.month_table = QTableWidget()

        left = QVBoxLayout()
        left.addWidget(self.search)
        left.addWidget(self.table)
        left_w = QWidget()
        left_w.setLayout(left)

        right = QVBoxLayout()
        right.addWidget(QLabel("Данные автомобиля"))
        right.addWidget(self.detail)

        mounted_page = QWidget()
        mounted_l = QVBoxLayout(mounted_page)
        mounted_l.addWidget(self.mounted_hint)
        mounted_l.addWidget(self.mounted_tabs, 3)
        act_row = QHBoxLayout()
        act_row.addWidget(QLabel("Дата снятия / списания:"))
        act_row.addWidget(self.remove_date)
        btn_back = QPushButton("Вернуть на склад")
        btn_back.clicked.connect(self.return_to_stock)
        btn_wo = QPushButton("Списать выбранное")
        btn_wo.clicked.connect(self.write_off_selected)
        btn_card = QPushButton("Карточка шины")
        btn_card.clicked.connect(self.show_tire_card)
        act_row.addWidget(btn_back)
        act_row.addWidget(btn_wo)
        act_row.addWidget(btn_card)
        act_row.addStretch(1)
        mounted_l.addLayout(act_row)

        month_page = QWidget()
        month_l = QVBoxLayout(month_page)
        month_l.addWidget(self.month_table, 1)

        self.detail_tabs = QTabWidget()
        self.detail_tabs.addTab(mounted_page, "Установлено на авто")
        self.detail_tabs.addTab(month_page, "Пробег по месяцам")
        right.addWidget(self.detail_tabs, 1)
        right_w = QWidget()
        right_w.setLayout(right)

        splitter = QSplitter()
        splitter.addWidget(left_w)
        splitter.addWidget(right_w)
        splitter.setStretchFactor(0, 2)
        splitter.setStretchFactor(1, 3)

        layout = QVBoxLayout(self)
        layout.addLayout(
            Toolbar(
                [
                    ("Добавить", self.add_vehicle),
                    ("Редактировать", self.edit_vehicle),
                    ("Удалить", self.delete_vehicle),
                    ("Обновить", self.reload),
                    ("Шаблон ежедневника", self.save_template),
                ]
            )
        )
        layout.addWidget(splitter)
        self.table.itemSelectionChanged.connect(self.show_detail)
        self.reload()

    def _current_mounted_category(self) -> str:
        idx = self.mounted_tabs.currentIndex()
        if idx < 0:
            return ""
        title = self.mounted_tabs.tabText(idx).split(" (")[0]
        return "акб" if title.upper() == "АКБ" else title.lower()

    def reload(self) -> None:
        from PyQt5.QtCore import Qt

        prev = selected_id(self.table)
        with get_connection() as conn:
            rows = ops.list_vehicles(conn, self.search.text())
            data = []
            ids = []
            for v in rows:
                ids.append(v["id"])
                slots = v["tire_slots"] if "tire_slots" in v.keys() else 4
                mounted = len(ops.vehicle_mounted_tires(conn, v["id"]))
                cats = vehicle_mounted_categories(conn, v["id"])
                data.append(
                    [
                        v["gos_number"],
                        v["brand_model"],
                        v["inventory_number"] or "",
                        v["odometer_current"],
                        f"{mounted}/{slots}",
                        ", ".join(_cat_title(c) for c in cats) or "—",
                        v["notes"] or "",
                    ]
                )
        fill_table(
            self.table,
            [
                "Гос. номер",
                "Марка / модель",
                "Инв. №",
                "Одометр, км",
                "Шины",
                "На авто",
                "Примечание",
            ],
            data,
            ids=ids,
        )
        restored = False
        if prev is not None:
            for r in range(self.table.rowCount()):
                item = self.table.item(r, 0)
                if item and item.data(Qt.UserRole) == prev:
                    self.table.selectRow(r)
                    restored = True
                    break
        if not restored and self.table.rowCount():
            self.table.selectRow(0)
        self.show_detail()

    def show_detail(self) -> None:
        vid = selected_id(self.table)
        if not vid:
            self.detail.clear()
            self._rebuild_mounted([])
            fill_table(self.month_table, [], [])
            self.mounted_hint.setText("Выберите автомобиль в списке слева.")
            return

        with get_connection() as conn:
            v = ops.get_vehicle(conn, vid)
            cats = vehicle_mounted_categories(conn, vid)
            months = monthly_odometer_summary(conn, vid)
            slots = ops.vehicle_tire_slots(conn, vid)
            free = ops.free_tire_slots(conn, vid)
            if not v:
                self.detail.clear()
                return
            self.detail.setPlainText(
                f"Гос. номер: {v['gos_number']}\n"
                f"Марка и модель: {v['brand_model']}\n"
                f"Инвентарный номер: {v['inventory_number'] or '—'}\n"
                f"Одометр: {v['odometer_current']} км\n"
                f"Мест под шины: {slots} (свободно: {free})\n"
                f"Примечание: {v['notes'] or '—'}\n"
                f"Размещение ТМЦ — вкладка «Склад»."
            )
            self._rebuild_mounted(cats)
            for cat in cats:
                table = self._mounted_tables[cat]
                if cat == "шины":
                    self._fill_mounted_tires(conn, table, vid)
                elif cat == "акб":
                    self._fill_mounted_batteries(conn, table, vid)
                else:
                    self._fill_mounted_equipment(conn, table, vid, cat)
                n = table.rowCount()
                for i in range(self.mounted_tabs.count()):
                    if self.mounted_tabs.widget(i) is table:
                        self.mounted_tabs.setTabText(
                            i, f"{_cat_title(cat)} ({n})"
                        )
                        break

        if cats:
            self.mounted_hint.setText(
                "Разделы ниже — только то, что сейчас на этом авто. "
                "Новый тип со склада создаёт раздел; после полного снятия/списания раздел исчезает."
            )
        else:
            self.mounted_hint.setText(
                "На авто ничего не установлено. "
                "Откройте «Склад», выберите объекты и нажмите «Разместить на авто»."
            )

        mdata, mids = [], []
        for m in months:
            mids.append(0)
            mdata.append(
                [
                    m["month_key"],
                    m["odo_min"],
                    m["odo_max"],
                    m["km_month"],
                    m["readings"],
                ]
            )
        fill_table(
            self.month_table,
            ["Месяц", "Одометр мин.", "Одометр макс.", "Пробег за месяц", "Записей"],
            mdata,
            ids=mids if mids else None,
        )

    def _rebuild_mounted(self, categories: list[str]) -> None:
        current = ""
        if self.mounted_tabs.count():
            current = self.mounted_tabs.tabText(
                self.mounted_tabs.currentIndex()
            ).split(" (")[0]
        self.mounted_tabs.blockSignals(True)
        while self.mounted_tabs.count():
            self.mounted_tabs.removeTab(0)
        self._mounted_tables.clear()
        for cat in categories:
            table = QTableWidget()
            self._mounted_tables[cat] = table
            self.mounted_tabs.addTab(table, _cat_title(cat))
        self.mounted_tabs.blockSignals(False)
        for i in range(self.mounted_tabs.count()):
            text = self.mounted_tabs.tabText(i).split(" (")[0]
            if text.lower() == current.lower():
                self.mounted_tabs.setCurrentIndex(i)
                break
        self.mounted_tabs.setVisible(bool(categories))

    def _fill_mounted_tires(self, conn, table: QTableWidget, vid: int) -> None:
        tire_rows = vehicle_tire_wear_rows(conn, vid)
        data, ids, colors = [], [], []
        for t in tire_rows:
            ids.append(t["id"])
            data.append(
                [
                    t["unique_code"],
                    t["size"],
                    t["brand_model"],
                    t["season"],
                    t["install_date"],
                    t["install_odometer"],
                    t["since_install_km"],
                    t["total_km"],
                    f"{t['wear_percent']}%",
                ]
            )
            if t["wear_level"] == "critical":
                colors.append(CRIT_BG)
            elif t["wear_level"] == "warning":
                colors.append(WARN_BG)
            else:
                colors.append(None)
        fill_table(
            table,
            [
                "Код",
                "Размер",
                "Марка / модель",
                "Сезон",
                "Установлена",
                "Одометр уст.",
                "Пробег с уст.",
                "Пробег всего",
                "Износ",
            ],
            data,
            ids=ids,
            row_colors=colors,
            multi=True,
        )

    def _fill_mounted_batteries(self, conn, table: QTableWidget, vid: int) -> None:
        bat = ops.vehicle_mounted_battery(conn, vid)
        rows, ids = [], []
        if bat:
            ids.append(bat["id"])
            rows.append(
                [
                    bat["unique_code"],
                    bat["brand"] or "",
                    bat["model"] or "",
                    bat["capacity_ah"] or "",
                    bat["notes"] or "",
                ]
            )
        fill_table(
            table,
            ["Код", "Производитель", "Модель", "Ёмкость", "Примечание"],
            rows,
            ids=ids,
            multi=True,
        )

    def _fill_mounted_equipment(
        self, conn, table: QTableWidget, vid: int, category: str
    ) -> None:
        items = vehicle_mounted_equipment(conn, vid, category=category)
        rows, ids = [], []
        for e in items:
            ids.append(e["id"])
            rows.append(
                [
                    e["unique_code"],
                    e["name"] or "",
                    f"{e['brand'] or ''} {e['model'] or ''}".strip(),
                    e["act_number"] or "",
                    e["notes"] or "",
                ]
            )
        fill_table(
            table,
            ["Код", "Наименование", "Марка / модель", "№ акта", "Примечание"],
            rows,
            ids=ids,
            multi=True,
        )

    def return_to_stock(self) -> None:
        vid = selected_id(self.table)
        cat = self._current_mounted_category()
        table = self._mounted_tables.get(cat)
        ids = selected_ids_multi(table) if table else []
        if not vid or not cat or not ids:
            warn(self, "Выберите автомобиль и объекты в разделе «Установлено».")
            return
        op_date = qdate_to_iso(self.remove_date)
        try:
            with get_connection() as conn:
                v = ops.get_vehicle(conn, vid)
                odo = int(v["odometer_current"] or 0) if v else 0
                if cat == "шины":
                    ops.remove_tires(conn, vid, ids, op_date, odo, "снятие на склад")
                elif cat == "акб":
                    for bid in ids:
                        ops.remove_battery(conn, vid, bid, op_date, odo)
                else:
                    remove_equipment(conn, vid, ids, op_date, odo)
            info(self, f"Возвращено на склад: {len(ids)}")
            self.reload()
            win = self.window()
            if hasattr(win, "warehouse_tab") and hasattr(win.warehouse_tab, "reload"):
                win.warehouse_tab.reload()
        except Exception as exc:
            error(self, str(exc))

    def write_off_selected(self) -> None:
        vid = selected_id(self.table)
        cat = self._current_mounted_category()
        table = self._mounted_tables.get(cat)
        ids = selected_ids_multi(table) if table else []
        if not vid or not cat or not ids:
            warn(self, "Выберите объекты для списания.")
            return
        if not ask(
            self,
            f"Списать выбранные ({len(ids)}) из раздела «{_cat_title(cat)}»?\n"
            "Сначала они будут сняты с авто, затем списаны.",
        ):
            return
        op_date = qdate_to_iso(self.remove_date)
        try:
            with get_connection() as conn:
                v = ops.get_vehicle(conn, vid)
                odo = int(v["odometer_current"] or 0) if v else 0
                if cat == "шины":
                    ops.remove_tires(conn, vid, ids, op_date, odo, "списание")
                    for tid in ids:
                        t = ops.get_tire(conn, tid)
                        dlg = TireWriteOffDialog(self, t["unique_code"] if t else "")
                        if not dlg.exec() or not dlg.result_data():
                            # вернуть на склад если отменили списание первой?
                            # уже сняты — оставляем на складе
                            warn(self, "Списание отменено. Объекты на складе.")
                            break
                        data = dlg.result_data()
                        ops.write_off_tire(conn, tid, **data)
                elif cat == "акб":
                    for bid in ids:
                        ops.remove_battery(conn, vid, bid, op_date, odo)
                        b = ops.get_battery(conn, bid)
                        dlg = BatteryWriteOffDialog(
                            self, b["unique_code"] if b else ""
                        )
                        if not dlg.exec() or not dlg.result_data():
                            warn(self, "Списание отменено. Объекты на складе.")
                            break
                        data = dlg.result_data()
                        ops.write_off_battery(conn, bid, **data)
                else:
                    from app.services.equipment import get_equipment

                    remove_equipment(conn, vid, ids, op_date, odo)
                    for eid in ids:
                        item = get_equipment(conn, eid)
                        code = item["unique_code"] if item else str(eid)
                        dlg = BatteryWriteOffDialog(self, code)
                        dlg.setWindowTitle(f"Списание {code}")
                        if not dlg.exec() or not dlg.result_data():
                            warn(self, "Списание отменено. Объекты на складе.")
                            break
                        data = dlg.result_data()
                        write_off_equipment(
                            conn,
                            eid,
                            data["reason"],
                            data["writeoff_date"],
                        )
            self.reload()
            win = self.window()
            if hasattr(win, "warehouse_tab") and hasattr(win.warehouse_tab, "reload"):
                win.warehouse_tab.reload()
        except Exception as exc:
            error(self, str(exc))

    def show_tire_card(self) -> None:
        cat = self._current_mounted_category()
        if cat != "шины":
            warn(self, "Карточка учёта доступна для шин. Откройте раздел «Шины».")
            return
        table = self._mounted_tables.get("шины")
        tid = selected_id(table) if table else None
        if not tid:
            warn(self, "Выберите шину.")
            return
        dlg = TireCardDialog(self, tid)
        dlg.exec()

    def export_all_vehicles(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Выгрузить все автомобили",
            "все_автомобили.xlsx",
            "Excel (*.xlsx)",
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                export_vehicles_list(conn, path)
            info(self, f"Выгружены все автомобили:\n{path}")
        except Exception as exc:
            error(self, str(exc))

    def import_daily(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Загрузить ежедневник — показания спидометра",
            "",
            "Ежедневник Excel (*.xls;*.xlsx;*.xlsm;*.xlsb);;"
            "Excel 97-2003 (*.xls);;"
            "Excel (*.xlsx;*.xlsm);;"
            "Все файлы (*.*)",
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                result = import_ezhednevnik(conn, path)
            if result.errors and not result.imported and not result.updated:
                error(self, "\n".join(result.errors))
                return
            msg = (
                f"Загружены показания спидометра (на конец месяца).\n"
                f"Новых записей: {result.imported}\n"
                f"Обновлено записей: {result.updated}\n"
                f"Автомобилей обновлено: {result.updated_vehicles}\n"
                f"Пропущено строк: {result.skipped}\n"
            )
            if result.months:
                msg += f"Месяцы: {', '.join(result.months)}\n"
            if result.unmatched:
                msg += (
                    "\nНе найдены в справочнике авто:\n"
                    + "\n".join(f"  • {g}" for g in result.unmatched[:15])
                )
            info(self, msg)
            self.reload()
        except Exception as exc:
            error(self, f"Не удалось загрузить ежедневник:\n{exc}")

    def save_template(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить шаблон ежедневника",
            "ежедневник_шаблон.xlsx",
            "Excel (*.xlsx)",
        )
        if not path:
            return
        try:
            create_ezhednevnik_template(path)
            info(
                self,
                "Шаблон сохранён.\n"
                "Колонки: Дата | Гос. номер | Показания спидометра, км",
            )
        except Exception as exc:
            error(self, str(exc))

    def add_vehicle(self) -> None:
        dlg = VehicleDialog(self)
        if dlg.exec() and (data := dlg.result_data()):
            try:
                with get_connection() as conn:
                    ops.save_vehicle(conn, data)
                self.reload()
            except Exception as exc:
                error(self, str(exc))

    def edit_vehicle(self) -> None:
        vid = selected_id(self.table)
        if not vid:
            warn(self, "Выберите автомобиль.")
            return
        with get_connection() as conn:
            v = ops.get_vehicle(conn, vid)
        if not v:
            return
        dlg = VehicleDialog(self, dict(v))
        if dlg.exec() and (data := dlg.result_data()):
            try:
                with get_connection() as conn:
                    ops.save_vehicle(conn, data)
                self.reload()
            except Exception as exc:
                error(self, str(exc))

    def delete_vehicle(self) -> None:
        vid = selected_id(self.table)
        if not vid:
            warn(self, "Выберите автомобиль.")
            return
        if not ask(self, "Удалить выбранный автомобиль?"):
            return
        try:
            with get_connection() as conn:
                ops.delete_vehicle(conn, vid)
            self.reload()
        except Exception as exc:
            error(self, str(exc))
