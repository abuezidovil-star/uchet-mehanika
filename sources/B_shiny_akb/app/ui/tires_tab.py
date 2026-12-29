"""Вкладка «Шины»."""

from __future__ import annotations

from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (
    QComboBox,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QTableWidget,
    QVBoxLayout,
    QWidget,
)

from datetime import date

from app.database import get_connection
from app.excel_export import export_tires_list
from app.services import ops
from app.services.act_export import export_input_writeoff_act, items_from_tires
from app.services.mileage import tire_stats
from app.ui import (
    CRIT_BG,
    WARN_BG,
    Toolbar,
    ask,
    error,
    fill_table,
    info,
    selected_id,
    warn,
)
from app.ui.dialogs import TireDialog, TireWriteOffDialog
from app.ui.tire_card import TireCardDialog


class TiresTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.status = QComboBox()
        self.status.addItem("Все статусы", "")
        for s in ("склад", "на машине", "списана"):
            self.status.addItem(s, s)
        self.season = QComboBox()
        self.season.addItem("Все сезоны", "")
        for s in ("лето", "зима", "всесезон"):
            self.season.addItem(s, s)
        self.size = QLineEdit()
        self.size.setPlaceholderText("Размер…")
        self.vehicle = QComboBox()
        self.search = QLineEdit()
        self.search.setPlaceholderText("Поиск…")

        filters = QHBoxLayout()
        filters.addWidget(QLabel("Статус:"))
        filters.addWidget(self.status)
        filters.addWidget(QLabel("Сезон:"))
        filters.addWidget(self.season)
        filters.addWidget(QLabel("Размер:"))
        filters.addWidget(self.size)
        filters.addWidget(QLabel("Авто:"))
        filters.addWidget(self.vehicle)
        filters.addWidget(self.search, 1)

        self.table = QTableWidget()
        self.empty = QLabel(
            "Шины не найдены. Измените фильтр или добавьте шину."
        )
        self.empty.setObjectName("muted")
        layout = QVBoxLayout(self)
        layout.addLayout(
            Toolbar(
                [
                    ("Добавить", self.add_one),
                    ("Партия", self.add_batch),
                    ("Редактировать", self.edit),
                    ("Списать", self.write_off),
                    ("Удалить", self.delete),
                    ("Карточка учёта", self.show_card),
                    ("Акт ввода/списания", self.export_act),
                    ("Обновить", self.reload),
                ]
            )
        )
        layout.addLayout(filters)
        layout.addWidget(self.empty)
        layout.addWidget(self.table)

        for w in (self.status, self.season, self.vehicle):
            w.currentIndexChanged.connect(self.reload)
        self.size.textChanged.connect(self.reload)
        self.search.textChanged.connect(self.reload)
        self._load_vehicles()
        self.reload()

    def _load_vehicles(self) -> None:
        self.vehicle.blockSignals(True)
        self.vehicle.clear()
        self.vehicle.addItem("Все автомобили", None)
        with get_connection() as conn:
            for v in ops.list_vehicles(conn):
                self.vehicle.addItem(f"{v['brand_model']} — {v['gos_number']}", v["id"])
        self.vehicle.blockSignals(False)

    def reload(self) -> None:
        with get_connection() as conn:
            tires = ops.list_tires(
                conn,
                status=self.status.currentData() or "",
                season=self.season.currentData() or "",
                size=self.size.text().strip(),
                vehicle_id=self.vehicle.currentData(),
                search=self.search.text(),
            )
            rows = []
            ids = []
            colors: list[QColor | None] = []
            for t in tires:
                stats = tire_stats(conn, t["id"])
                vehicle = ""
                if t["vehicle_gos"]:
                    vehicle = f"{t['vehicle_name']} {t['vehicle_gos']}"
                ids.append(t["id"])
                rows.append(
                    [
                        t["unique_code"],
                        t["size"] or "",
                        f"{t['brand'] or ''} {t['model'] or ''}".strip(),
                        t["season"] or "",
                        t["status"],
                        vehicle,
                        stats["month_km"],
                        stats["total_km"],
                        t["warranty_km"] or "",
                        f"{stats['wear_percent']}%",
                        t["tread_depth_mm"] if t["tread_depth_mm"] is not None else "",
                    ]
                )
                if stats["wear_level"] == "critical":
                    colors.append(CRIT_BG)
                elif stats["wear_level"] == "warning":
                    colors.append(WARN_BG)
                else:
                    colors.append(None)
        fill_table(
            self.table,
            [
                "Код",
                "Размер",
                "Марка / модель",
                "Сезон",
                "Статус",
                "Автомобиль",
                "Пробег мес.",
                "Пробег всего",
                "Норма",
                "Износ",
                "Протектор",
            ],
            rows,
            ids=ids,
            row_colors=colors,
        )
        self.empty.setVisible(not rows)

    def add_one(self) -> None:
        with get_connection() as conn:
            code = ops.next_tire_code(conn)
        dlg = TireDialog(self, suggested_code=code)
        if dlg.exec() and (data := dlg.result_data()):
            try:
                with get_connection() as conn:
                    ops.save_tire(conn, data)
                self.reload()
            except Exception as exc:
                error(self, str(exc))

    def add_batch(self) -> None:
        dlg = TireDialog(self, batch=True)
        if dlg.exec() and (data := dlg.result_data()):
            try:
                count = int(data.pop("batch_count", 1))
                with get_connection() as conn:
                    ops.add_tires_batch(conn, data, count)
                info(self, f"Добавлено шин: {count}")
                self.reload()
            except Exception as exc:
                error(self, str(exc))

    def edit(self) -> None:
        tid = selected_id(self.table)
        if not tid:
            warn(self, "Выберите шину.")
            return
        with get_connection() as conn:
            t = ops.get_tire(conn, tid)
        if not t:
            return
        dlg = TireDialog(self, dict(t))
        if dlg.exec() and (data := dlg.result_data()):
            try:
                data.pop("batch_count", None)
                with get_connection() as conn:
                    ops.save_tire(conn, data)
                self.reload()
            except Exception as exc:
                error(self, str(exc))

    def write_off(self) -> None:
        tid = selected_id(self.table)
        if not tid:
            warn(self, "Выберите шину.")
            return
        with get_connection() as conn:
            t = ops.get_tire(conn, tid)
        if not t:
            return
        dlg = TireWriteOffDialog(self, t["unique_code"])
        if dlg.exec() and (data := dlg.result_data()):
            try:
                with get_connection() as conn:
                    ops.write_off_tire(
                        conn,
                        tid,
                        data["reason"],
                        data["writeoff_date"],
                        data["contractor"],
                    )
                self.reload()
            except Exception as exc:
                error(self, str(exc))

    def delete(self) -> None:
        tid = selected_id(self.table)
        if not tid:
            warn(self, "Выберите шину.")
            return
        if not ask(self, "Удалить шину без истории установок?"):
            return
        try:
            with get_connection() as conn:
                ops.delete_tire(conn, tid)
            self.reload()
        except Exception as exc:
            error(self, str(exc))

    def show_card(self) -> None:
        tid = selected_id(self.table)
        if not tid:
            warn(self, "Выберите шину.")
            return
        TireCardDialog(self, tid).exec()

    def export_list(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "Экспорт списка шин", "шины.xlsx", "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                export_tires_list(conn, path)
            info(self, f"Сохранено: {path}")
        except Exception as exc:
            error(self, str(exc))

    def export_act(self) -> None:
        tid = selected_id(self.table)
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Акт ввода/списания шин",
            f"акт_ввода_списания_шины_{date.today().isoformat()}.xlsx",
            "Excel (*.xlsx)",
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                items = items_from_tires(conn, [tid] if tid else None)
                if not items:
                    warn(self, "Нет шин для акта (выберите строку или добавьте на склад).")
                    return
                export_input_writeoff_act(
                    conn, path, items, title_note="шины — ввод/списание"
                )
            info(self, f"Акт сохранён:\n{path}\nПозиций: {len(items)}")
        except Exception as exc:
            error(self, str(exc))
