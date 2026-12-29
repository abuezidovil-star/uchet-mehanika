"""Вкладка «Склад» — акты, разделы ТМЦ и размещение на авто."""

from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

from PyQt5.QtWidgets import (
    QComboBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QTableWidget,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from app.database import get_connection
from app.services import ops
from app.services.act_export import (
    export_input_writeoff_act,
    items_from_batteries,
    items_from_equipment,
    items_from_tires,
)
from app.services.act_import import import_transfer_act
from app.services import stock_inbox
from app.services.equipment import (
    install_equipment,
    list_equipment,
    warehouse_counts,
)
from app.ui import (
    error,
    fill_table,
    info,
    make_date_edit,
    qdate_to_iso,
    selected_ids_multi,
    warn,
)


def _cat_title(category: str) -> str:
    return "АКБ" if category == "акб" else category.capitalize()


def _human_date(value) -> str:
    text = str(value or "").strip()
    if not text:
        return ""
    try:
        return datetime.strptime(text[:10], "%Y-%m-%d").strftime("%d.%m.%Y")
    except ValueError:
        return text


def _money(value) -> str:
    if value is None or value == "":
        return ""
    try:
        return "{:.2f}".format(float(value)).replace(".", ",")
    except (TypeError, ValueError):
        return str(value)


class WarehouseTab(QWidget):
    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.search = QLineEdit()
        self.search.setPlaceholderText("Поиск по коду, названию, акту…")
        self.search.setAcceptDrops(False)
        self.search.textChanged.connect(self.reload)

        self.setAcceptDrops(True)
        self._last_pending_total = None

        act_box = QGroupBox("Загрузка на склад")
        act_l = QVBoxLayout(act_box)
        act_l.addWidget(
            QLabel(
                "Перетащите сюда файлы .xls / .xlsx / .xlsb или нажмите "
                "«Загрузить документ» на панели окна.\n"
                "Акт передачи инструмента и приходный ордер распознаются "
                "автоматически. Новые позиции сначала попадают в "
                "«Не размещённый»."
            )
        )
        act_l.addWidget(
            QLabel(
                "Затем позиции можно оставить на «Полках» или сразу "
                "разместить на автомобиле."
            )
        )

        place_box = QGroupBox("Размещение на автомобиль")
        place_l = QVBoxLayout(place_box)
        place_l.addWidget(
            QLabel(
                "Выберите один или несколько объектов в «Не размещённом» "
                "или на «Полках», укажите автомобиль и нажмите "
                "«Разместить на авто»."
            )
        )
        self.vehicle = QComboBox()
        self.op_date = make_date_edit()
        self.odometer = QSpinBox()
        self.odometer.setRange(0, 9_999_999)
        self.vehicle.currentIndexChanged.connect(self._on_vehicle_changed)
        prow = QHBoxLayout()
        prow.addWidget(QLabel("Автомобиль:"))
        prow.addWidget(self.vehicle, 2)
        prow.addWidget(QLabel("Дата:"))
        prow.addWidget(self.op_date)
        prow.addWidget(QLabel("Одометр:"))
        prow.addWidget(self.odometer)
        place_l.addLayout(prow)
        self.slots_label = QLabel("")
        place_l.addWidget(self.slots_label)
        brow = QHBoxLayout()
        btn_place = QPushButton("Разместить на авто")
        btn_place.setMinimumHeight(36)
        btn_place.clicked.connect(self.place_on_vehicle)
        self.btn_act_out = QPushButton("Акт ввода/списания (раздел)")
        self.btn_act_out.setMinimumHeight(36)
        self.btn_act_out.clicked.connect(self.export_act_current)
        btn_refresh = QPushButton("Обновить")
        btn_refresh.clicked.connect(self.reload)
        brow.addWidget(btn_place)
        brow.addWidget(self.btn_act_out)
        brow.addWidget(btn_refresh)
        brow.addStretch(1)
        place_l.addLayout(brow)

        self.category_tabs = QTabWidget()
        self._tables: dict[str, QTableWidget] = {}
        self.category_tabs.currentChanged.connect(self._on_category_changed)

        search_row = QHBoxLayout()
        search_row.addWidget(QLabel("Поиск:"))
        search_row.addWidget(self.search, 1)

        self.section_tabs = QTabWidget()
        self.pending_page = self._pending_page()
        self.shelf_page = self._shelf_page()
        self.issued_page = self._issued_page()
        self.section_tabs.addTab(self.pending_page, "Не размещённый")
        self.section_tabs.addTab(self.shelf_page, "На полках")
        self.section_tabs.addTab(self.issued_page, "Выдано на авто")
        self.section_tabs.currentChanged.connect(self._on_section_changed)

        layout = QVBoxLayout(self)
        layout.addWidget(act_box)
        layout.addWidget(place_box)
        layout.addLayout(search_row)
        layout.addWidget(self.section_tabs, 1)
        self._load_vehicles()
        self.reload()

    def _pending_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.addWidget(
            QLabel(
                "Загруженные позиции, ещё не разложенные по машинам и полкам."
            )
        )
        bar = QHBoxLayout()
        btn_shelf = QPushButton("На полку")
        btn_shelf.clicked.connect(self.put_on_shelf)
        btn_delete = QPushButton("Удалить из загрузки")
        btn_delete.clicked.connect(self.delete_pending)
        bar.addWidget(btn_shelf)
        bar.addWidget(btn_delete)
        bar.addStretch(1)
        layout.addLayout(bar)
        self.pending_table = QTableWidget()
        layout.addWidget(self.pending_table, 1)
        return page

    def _shelf_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.addWidget(self.category_tabs, 1)
        return page

    def _issued_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        hint = QLabel(
            "Товары, выданные и закреплённые за автомобилем. Здесь видны "
            "и автомобиль, и водитель по закреплению; на «Полках» остаётся "
            "только то, что реально хранится на складе."
        )
        hint.setWordWrap(True)
        layout.addWidget(hint)
        self.issued_table = QTableWidget()
        layout.addWidget(self.issued_table, 1)
        return page

    def _on_section_changed(self, index: int = 0) -> None:
        if hasattr(self, "btn_act_out"):
            self.btn_act_out.setEnabled(index == 1)
        self._on_vehicle_changed()

    def _load_vehicles(self) -> None:
        cur = self.vehicle.currentData()
        self.vehicle.blockSignals(True)
        self.vehicle.clear()
        self.vehicle.addItem("— выберите автомобиль —", None)
        with get_connection() as conn:
            for v in ops.list_vehicles(conn):
                self.vehicle.addItem(
                    f"{v['brand_model']} — {v['gos_number']} "
                    f"(одометр {v['odometer_current']})",
                    v["id"],
                )
        self.vehicle.blockSignals(False)
        if cur is not None:
            for i in range(self.vehicle.count()):
                if self.vehicle.itemData(i) == cur:
                    self.vehicle.setCurrentIndex(i)
                    break
        self._on_vehicle_changed()

    def _on_vehicle_changed(self) -> None:
        vid = self.vehicle.currentData()
        if not vid:
            self.slots_label.setText("")
            return
        with get_connection() as conn:
            v = ops.get_vehicle(conn, vid)
            if not v:
                return
            self.odometer.setValue(int(v["odometer_current"] or 0))
            cat = self._current_category()
            if cat == "шины":
                slots = ops.vehicle_tire_slots(conn, vid)
                free = ops.free_tire_slots(conn, vid)
                mounted = slots - free
                self.slots_label.setText(
                    f"Мест под шины: занято {mounted} из {slots}, свободно {free}"
                )
            else:
                self.slots_label.setText(
                    f"Текущий одометр авто: {v['odometer_current']} км"
                )

    def _on_category_changed(self, _index: int = 0) -> None:
        self._on_vehicle_changed()

    def _ensure_tab(self, category: str) -> QTableWidget:
        if category in self._tables:
            return self._tables[category]
        table = QTableWidget()
        self._tables[category] = table
        self.category_tabs.addTab(table, _cat_title(category))
        return table

    def _rebuild_tabs(self, categories: list[str]) -> None:
        current = ""
        if self.category_tabs.count():
            current = self.category_tabs.tabText(
                self.category_tabs.currentIndex()
            ).split(" (")[0]
        self.category_tabs.blockSignals(True)
        while self.category_tabs.count():
            self.category_tabs.removeTab(0)
        self._tables.clear()
        for cat in categories:
            self._ensure_tab(cat)
        self.category_tabs.blockSignals(False)
        for i in range(self.category_tabs.count()):
            text = self.category_tabs.tabText(i).split(" (")[0]
            if text.lower() == current.lower():
                self.category_tabs.setCurrentIndex(i)
                break

    def _current_category(self) -> str:
        idx = self.category_tabs.currentIndex()
        if idx < 0:
            return ""
        title = self.category_tabs.tabText(idx).split(" (")[0]
        return "акб" if title.upper() == "АКБ" else title.lower()

    def reload(self) -> None:
        self._load_vehicles()
        with get_connection() as conn:
            pending_all = stock_inbox.list_pending(conn)
            pending_rows = stock_inbox.list_pending(conn, self.search.text())
            self._fill_pending(pending_rows)
            pending_total = len(pending_all)
            counts = warehouse_counts(conn)
            shelf_total = sum(counts.values())
            issued_rows = self._issued_rows(conn)
            self.section_tabs.setTabText(
                0, "Не размещённый (%d)" % pending_total
            )
            self.section_tabs.setTabText(
                1, "На полках (%d)" % shelf_total
            )
            self.section_tabs.setTabText(
                2, "Выдано на авто (%d)" % len(issued_rows)
            )
            self._fill_issued(issued_rows)
            # только разделы, где есть объекты на складе
            show = [c for c, n in counts.items() if n > 0]
            # стабильный порядок: шины, акб, остальное по алфавиту
            priority = {"шины": 0, "акб": 1, "домкрат": 2, "насос": 3}
            show.sort(key=lambda c: (priority.get(c, 50), c))
            self._rebuild_tabs(show)
            if not show:
                empty = QTableWidget()
                self._tables["_empty"] = empty
                self.category_tabs.addTab(empty, "Склад пуст")
                fill_table(
                    empty,
                    ["Подсказка"],
                    [["Загрузите документ — разделы появятся автоматически"]],
                )
            else:
                for cat in show:
                    table = self._tables[cat]
                    n = counts.get(cat, 0)
                    for i in range(self.category_tabs.count()):
                        if self.category_tabs.widget(i) is table:
                            self.category_tabs.setTabText(
                                i, f"{_cat_title(cat)} ({n})"
                            )
                            break
                    if cat == "шины":
                        self._fill_tires(conn, table)
                    elif cat == "акб":
                        self._fill_batteries(conn, table)
                    else:
                        self._fill_equipment(conn, table, cat)
            previous = self._last_pending_total
            self._last_pending_total = pending_total
            if previous is None:
                self.section_tabs.setCurrentIndex(0 if pending_total else 1)
            elif pending_total > previous:
                self.section_tabs.setCurrentIndex(0)
        self._on_section_changed()

    def _fill_pending(self, items) -> None:
        rows = []
        ids = []
        for item in items:
            ids.append(item["id"])
            kind = stock_inbox.PENDING_TYPES.get(
                item["kind"], item["kind"] or ""
            )
            category = str(item["category"] or "").strip()
            if item["kind"] == "equipment" and category:
                kind = "%s — %s" % (kind, category.capitalize())
            document = []
            if item["act_number"]:
                document.append("№ %s" % item["act_number"])
            if item["act_date"]:
                document.append("от %s" % _human_date(item["act_date"]))
            source = str(item["source_file"] or "")
            sheet = str(item["source_sheet"] or "")
            if sheet:
                source = "%s / %s" % (source, sheet) if source else sheet
            rows.append(
                [
                    item["id"],
                    kind,
                    item["name"] or "",
                    item["nomen"] or "",
                    _money(item["price"]),
                    " ".join(document),
                    source,
                ]
            )
        fill_table(
            self.pending_table,
            [
                "№",
                "Тип",
                "Наименование",
                "Номенкл.",
                "Цена",
                "Документ",
                "Источник",
            ],
            rows,
            ids=ids,
            multi=True,
        )

    def _fill_tires(self, conn, table: QTableWidget) -> None:
        tires = ops.list_tires(conn, status="склад", search=self.search.text())
        rows, ids = [], []
        for t in tires:
            ids.append(t["id"])
            rows.append(
                [
                    t["unique_code"],
                    t["size"] or "",
                    f"{t['brand'] or ''} {t['model'] or ''}".strip(),
                    t["season"] or "",
                    t["warranty_km"] or "",
                    "на складе",
                    t["notes"] or "",
                ]
            )
        fill_table(
            table,
            [
                "Код",
                "Размер",
                "Марка / модель",
                "Сезон",
                "Норма",
                "Статус",
                "Примечание",
            ],
            rows,
            ids=ids,
            multi=True,
        )

    def _fill_batteries(self, conn, table: QTableWidget) -> None:
        bats = ops.list_batteries(conn, status="склад", search=self.search.text())
        rows, ids = [], []
        for b in bats:
            ids.append(b["id"])
            rows.append(
                [
                    b["unique_code"],
                    b["brand"] or "",
                    b["model"] or "",
                    b["capacity_ah"] or "",
                    "на складе",
                    b["notes"] or "",
                ]
            )
        fill_table(
            table,
            [
                "Код",
                "Производитель",
                "Модель",
                "Ёмкость",
                "Статус",
                "Примечание",
            ],
            rows,
            ids=ids,
            multi=True,
        )

    def _fill_equipment(self, conn, table: QTableWidget, category: str) -> None:
        items = list_equipment(
            conn, category=category, status="склад", search=self.search.text()
        )
        rows, ids = [], []
        for e in items:
            ids.append(e["id"])
            rows.append(
                [
                    e["unique_code"],
                    e["name"] or "",
                    f"{e['brand'] or ''} {e['model'] or ''}".strip(),
                    e["act_number"] or "",
                    e["act_date"] or "",
                    "на складе",
                    e["notes"] or "",
                ]
            )
        fill_table(
            table,
            [
                "Код",
                "Наименование",
                "Марка / модель",
                "№ акта",
                "Дата акта",
                "Статус",
                "Примечание",
            ],
            rows,
            ids=ids,
            multi=True,
        )

    def _issued_rows(self, conn) -> list[list]:
        driver_sql = (
            "COALESCE((SELECT group_concat(d.name, ', ') "
            "FROM master_drivers d "
            "JOIN master_driver_vehicles dv ON dv.driver_id = d.id "
            "WHERE dv.vehicle_id = {vehicle} AND dv.active = 1), '')"
        )
        rows = []
        rows += conn.execute(
            """
            SELECT 'Шины' AS kind, t.unique_code AS code,
                   trim(COALESCE(t.size, '') || ' ' ||
                        COALESCE(t.brand, '') || ' ' ||
                        COALESCE(t.model, '')) AS name,
                   COALESCE(v.gos_number, '') AS plate,
                   %s AS driver,
                   COALESCE((SELECT ti.install_date
                             FROM tire_installations ti
                             WHERE ti.tire_id = t.id
                               AND ti.remove_date IS NULL
                             ORDER BY ti.id DESC LIMIT 1), '') AS install_date,
                   COALESCE((SELECT ti.install_odometer
                             FROM tire_installations ti
                             WHERE ti.tire_id = t.id
                               AND ti.remove_date IS NULL
                             ORDER BY ti.id DESC LIMIT 1), '') AS odometer,
                   COALESCE(t.notes, '') AS notes
            FROM tires t
            LEFT JOIN vehicles v ON v.id = t.current_vehicle_id
            WHERE t.status = 'на машине'
            """
            % driver_sql.format(vehicle="t.current_vehicle_id")
        ).fetchall()
        rows += conn.execute(
            """
            SELECT 'АКБ' AS kind, b.unique_code AS code,
                   trim(COALESCE(b.brand, '') || ' ' ||
                        COALESCE(b.model, '') || ' ' ||
                        COALESCE(CAST(b.capacity_ah AS TEXT), '') || ' Ач') AS name,
                   COALESCE(v.gos_number, '') AS plate,
                   %s AS driver,
                   COALESCE((SELECT bi.install_date
                             FROM tire_battery_installations bi
                             WHERE bi.battery_id = b.id
                               AND bi.remove_date IS NULL
                             ORDER BY bi.id DESC LIMIT 1), '') AS install_date,
                   COALESCE((SELECT bi.install_odometer
                             FROM tire_battery_installations bi
                             WHERE bi.battery_id = b.id
                               AND bi.remove_date IS NULL
                             ORDER BY bi.id DESC LIMIT 1), '') AS odometer,
                   COALESCE(b.notes, '') AS notes
            FROM batteries b
            LEFT JOIN vehicles v ON v.id = b.current_vehicle_id
            WHERE b.status = 'на машине'
            """
            % driver_sql.format(vehicle="b.current_vehicle_id")
        ).fetchall()
        rows += conn.execute(
            """
            SELECT COALESCE(e.category, 'прочее') AS kind,
                   e.unique_code AS code,
                   trim(COALESCE(e.name, '') || ' ' ||
                        COALESCE(e.brand, '') || ' ' ||
                        COALESCE(e.model, '')) AS name,
                   COALESCE(v.gos_number, '') AS plate,
                   %s AS driver,
                   COALESCE((SELECT ei.install_date
                             FROM equipment_installations ei
                             WHERE ei.equipment_id = e.id
                               AND ei.remove_date IS NULL
                             ORDER BY ei.id DESC LIMIT 1), '') AS install_date,
                   COALESCE((SELECT ei.install_odometer
                             FROM equipment_installations ei
                             WHERE ei.equipment_id = e.id
                               AND ei.remove_date IS NULL
                             ORDER BY ei.id DESC LIMIT 1), '') AS odometer,
                   COALESCE(e.notes, '') AS notes
            FROM equipment e
            LEFT JOIN vehicles v ON v.id = e.current_vehicle_id
            WHERE e.status = 'на машине'
            """
            % driver_sql.format(vehicle="e.current_vehicle_id")
        ).fetchall()
        result = []
        for row in rows:
            result.append(
                [
                    row["kind"],
                    row["code"],
                    row["name"].strip(),
                    row["plate"],
                    row["driver"],
                    _human_date(row["install_date"]),
                    row["odometer"] if row["odometer"] not in (None, "") else "",
                    row["notes"],
                ]
            )
        result.sort(key=lambda item: (item[3], item[0], item[1]))
        return result

    def _fill_issued(self, rows: list[list]) -> None:
        fill_table(
            self.issued_table,
            [
                "Раздел",
                "Код",
                "Наименование",
                "Автомобиль",
                "Водитель",
                "Дата выдачи",
                "Одометр",
                "Примечание",
            ],
            rows,
        )

    def _refresh_vehicles_tab(self) -> None:
        win = self.window()
        tires = getattr(win, "page_tires", None)
        vehicles = getattr(tires, "vehicles_tab", None)
        if vehicles is None:
            vehicles = getattr(win, "vehicles_tab", None)
        reload = getattr(vehicles, "reload", None)
        if callable(reload):
            reload()

    def put_on_shelf(self) -> None:
        ids = selected_ids_multi(self.pending_table)
        if not ids:
            warn(self, "Выберите объекты в «Не размещённом».")
            return
        try:
            with get_connection() as conn:
                count = stock_inbox.place_to_shelf(conn, ids)
            info(self, "На полку: %d поз." % count)
            self.reload()
        except Exception as exc:
            error(self, str(exc))

    def delete_pending(self) -> None:
        ids = selected_ids_multi(self.pending_table)
        if not ids:
            warn(self, "Выберите объекты в «Не размещённом».")
            return
        answer = QMessageBox.question(
            self,
            "Удалить из загрузки",
            "Удалить выбранные позиции из «Не размещённого»?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        try:
            with get_connection() as conn:
                count = stock_inbox.delete_pending(conn, ids)
            info(self, "Удалено позиций: %d" % count)
            self.reload()
        except Exception as exc:
            error(self, str(exc))

    def _drop_paths(self, mime):
        if not mime.hasUrls():
            return []
        paths = []
        for url in mime.urls():
            if not url.isLocalFile():
                continue
            path = url.toLocalFile()
            if Path(path).suffix.lower() in (".xls", ".xlsx", ".xlsm", ".xlsb"):
                paths.append(path)
        return paths

    def dragEnterEvent(self, event) -> None:
        if self._drop_paths(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dragMoveEvent(self, event) -> None:
        if self._drop_paths(event.mimeData()):
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event) -> None:
        paths = self._drop_paths(event.mimeData())
        if not paths:
            event.ignore()
            return
        event.acceptProposedAction()
        self._import_dropped_files(paths)

    def _import_dropped_files(self, paths) -> None:
        from core import autoload as core_autoload
        from core import db as core_db

        conn = core_db.shared_connection()
        messages = []
        for path in paths:
            try:
                summary = core_autoload.detect_and_import(conn, path)
                messages.append(summary.as_text())
            except Exception as exc:
                messages.append(
                    "Файл: %s\nОшибка: %s" % (Path(path).name, exc)
                )
        info(self, "\n\n".join(messages))
        self.reload()

    def place_on_vehicle(self) -> None:
        vid = self.vehicle.currentData()
        if not vid:
            warn(self, "Выберите автомобиль.")
            return
        op_date = qdate_to_iso(self.op_date)
        odo = int(self.odometer.value())
        if self.section_tabs.currentIndex() == 0:
            ids = selected_ids_multi(self.pending_table)
            if not ids:
                warn(self, "Выберите объекты в «Не размещённом».")
                return
            try:
                with get_connection() as conn:
                    count = stock_inbox.place_to_vehicle(
                        conn, ids, vid, op_date, odo
                    )
                info(self, "Размещено на авто: %d шт." % count)
                self.reload()
                self._refresh_vehicles_tab()
            except Exception as exc:
                error(self, str(exc))
            return
        cat = self._current_category()
        if not cat or cat.startswith("_"):
            warn(self, "Нет раздела склада.")
            return
        table = self._tables.get(cat)
        ids = selected_ids_multi(table) if table else []
        if not ids:
            warn(self, "Выберите объекты на складе (можно несколько).")
            return
        try:
            with get_connection() as conn:
                if cat == "шины":
                    ops.install_tires(conn, vid, ids, op_date, odo)
                elif cat == "акб":
                    for bid in ids:
                        ops.install_battery(conn, vid, bid, op_date, odo)
                else:
                    install_equipment(conn, vid, ids, op_date, odo)
            info(
                self,
                f"Размещено на авто: {len(ids)} шт.\n"
                f"Раздел «{_cat_title(cat)}» появится в карточке автомобиля.",
            )
            self.reload()
            self._refresh_vehicles_tab()
        except Exception as exc:
            error(self, str(exc))

    def import_act(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Загрузить акт передачи / ввода",
            "",
            "Акты Excel (*.xls;*.xlsx;*.xlsm;*.xlsb);;"
            "Excel 97-2003 — .xls (*.xls);;"
            "Excel — .xlsx (*.xlsx;*.xlsm);;"
            "Двоичная книга — .xlsb (*.xlsb);;"
            "Все файлы (*.*)",
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                result = import_transfer_act(conn, path, to_inbox=True)
            if result.errors and not result.imported:
                error(self, "\n".join(result.errors[:12]))
                return
            parts = [f"{k}: {v}" for k, v in sorted(result.by_category.items())]
            msg = (
                f"Файл принят.\n"
                f"В «Не размещённый» загружено: {result.imported}\n"
                + ("По типам: " + ", ".join(parts) + "\n" if parts else "")
                + f"Листов обработано: {', '.join(result.sheets_done) or '—'}\n"
                + f"Пропущено: {result.skipped}"
            )
            if result.act_numbers:
                msg += f"\n№ акта: {', '.join(result.act_numbers)}"
            if result.new_categories:
                msg += "\n\nНовые разделы склада:\n" + "\n".join(
                    f"  • {c}" for c in result.new_categories
                )
            if result.errors:
                msg += "\n\nЗамечания:\n" + "\n".join(result.errors[:6])
            info(self, msg)
            self.reload()
        except Exception as exc:
            error(self, f"Ошибка загрузки:\n{exc}")

    def export_act_current(self) -> None:
        cat = self._current_category()
        if not cat or cat.startswith("_"):
            warn(self, "Нет раздела склада.")
            return
        table = self._tables.get(cat)
        ids = selected_ids_multi(table) if table else []
        path, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить акт ввода/списания",
            f"акт_ввода_списания_{cat}_{date.today().isoformat()}.xlsx",
            "Excel (*.xlsx)",
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                sel = ids or None
                if cat == "шины":
                    items = items_from_tires(conn, sel)
                elif cat == "акб":
                    items = items_from_batteries(conn, sel)
                else:
                    items = items_from_equipment(conn, category=cat, ids=sel)
                if not items:
                    warn(self, "В этом разделе склада нет объектов для акта.")
                    return
                export_input_writeoff_act(
                    conn,
                    path,
                    items,
                    title_note=f"{cat} — склад",
                )
            info(
                self,
                f"Акт сохранён:\n{path}\nПозиций: {len(items)}"
                + (" (выбранные)" if ids else " (весь раздел)"),
            )
        except Exception as exc:
            error(self, str(exc))
