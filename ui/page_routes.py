# -*- coding: utf-8 -*-
"""Пути и километраж: справочник маршрутов и заполнение путевых листов."""

import json

from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
)

from core import routes, waybills
from core import db as core_db
from core import daily_store as store
from ui.page_parts import (
    _FormDialog,
    _confirm,
    _put,
    _row_id,
    _table,
)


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


def _fmt(value):
    try:
        number = float(value)
    except (TypeError, ValueError):
        return ""
    if abs(number - round(number)) < 0.005:
        return str(int(round(number)))
    return ("%.1f" % number).replace(".", ",")


class RouteEditorDialog(_FormDialog):
    def __init__(self, conn, record=None, parent=None, vehicle_id=None):
        super().__init__("Маршрут", parent)
        self.conn = conn
        self.record = dict(record or {})
        self.vehicle = QComboBox()
        self.vehicle.addItem("— общий маршрут —", None)
        for row in self.conn.execute(
            "SELECT id, plate FROM master_vehicles ORDER BY plate"
        ):
            self.vehicle.addItem(row["plate"], int(row["id"]))
        selected = self.record.get("vehicle_id")
        if selected is None:
            selected = vehicle_id
        index = self.vehicle.findData(
            int(selected) if selected not in (None, "") else None
        )
        if index >= 0:
            self.vehicle.setCurrentIndex(index)
        self.from_point = QLineEdit(str(self.record.get("from_point") or ""))
        self.to_point = QLineEdit(str(self.record.get("to_point") or ""))
        self.distance = QDoubleSpinBox()
        self.distance.setRange(0, 100000)
        self.distance.setDecimals(1)
        self.distance.setValue(float(self.record.get("distance_km") or 0))
        self.notes = QLineEdit(str(self.record.get("notes") or ""))
        self.form.addRow("Автомобиль:", self.vehicle)
        self.form.addRow("Откуда:", self.from_point)
        self.form.addRow("Куда:", self.to_point)
        self.form.addRow("Расстояние, км:", self.distance)
        self.form.addRow("Примечание:", self.notes)
        self.from_point.setPlaceholderText("Например: г. Пример, ул. Центральная, 1")
        self.to_point.setPlaceholderText("Например: с. Пример, ул. Полевая, 2")

    def _on_accept(self):
        if not self.from_point.text().strip():
            self._error("Укажите пункт отправления.")
            return
        if not self.to_point.text().strip():
            self._error("Укажите пункт назначения.")
            return
        if self.distance.value() <= 0:
            self._error("Укажите расстояние в километрах.")
            return
        self._values = {
            "vehicle_id": self.vehicle.currentData(),
            "from_point": self.from_point.text().strip(),
            "to_point": self.to_point.text().strip(),
            "distance_km": self.distance.value(),
            "distance_text": "",
            "notes": self.notes.text().strip(),
        }
        self.accept()


class RouteLibraryDialog(QDialog):
    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Справочник путей и километража")
        self.setMinimumSize(1100, 560)
        layout = QVBoxLayout(self)
        hint = QLabel(
            "Маршруты нужны для подбора примерного пути и расчёта "
            "километража. Можно добавить свой маршрут или загрузить книгу "
            "вида «пути авто по километражу.xlsx». Общие маршруты "
            "подходят всем автомобилям."
        )
        hint.setWordWrap(True)
        layout.addWidget(hint)
        head = QHBoxLayout()
        add = QPushButton("Добавить")
        add.clicked.connect(self._add)
        edit = QPushButton("Изменить")
        edit.clicked.connect(self._edit)
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        import_button = QPushButton("Загрузить из файла")
        import_button.clicked.connect(self._import)
        import_button.setVisible(False)
        for button in (add, edit, delete, import_button):
            head.addWidget(button)
        head.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        head.addWidget(close)
        layout.addLayout(head)
        self.table = _table(
            ["Автомобиль", "Откуда", "Куда", "Км", "Примечание"]
        )
        self.table.doubleClicked.connect(self._edit)
        layout.addWidget(self.table, 1)
        self.reload()

    def reload(self):
        rows = routes.list_routes(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table,
                index,
                0,
                row["plate"] or "общий",
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(self.table, index, 1, row["from_point"])
            _put(self.table, index, 2, row["to_point"])
            _put(
                self.table,
                index,
                3,
                _fmt(row["distance_km"]),
                right=True,
            )
            _put(self.table, index, 4, row["notes"])

    def _find(self, route_id):
        for row in routes.list_routes(self.conn):
            if int(row["id"]) == int(route_id):
                return dict(row)
        return None

    def _add(self):
        dialog = RouteEditorDialog(self.conn, parent=self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            routes.save_route(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Маршрут", str(exc))
            return
        self.reload()

    def _edit(self):
        route_id = _row_id(self.table)
        if not route_id:
            QMessageBox.information(self, "Маршрут", "Выберите строку.")
            return
        record = self._find(route_id)
        if record is None:
            return
        dialog = RouteEditorDialog(self.conn, record, self)
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            routes.save_route(self.conn, dialog.values(), route_id)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Маршрут", str(exc))
            return
        self.reload()

    def _delete(self):
        route_id = _row_id(self.table)
        if not route_id:
            QMessageBox.information(self, "Маршрут", "Выберите строку.")
            return
        if not _confirm(self, "Маршрут", "Удалить выбранный маршрут?"):
            return
        routes.delete_route(self.conn, route_id)
        self.reload()

    def _import(self):
        path, _selected = QFileDialog.getOpenFileName(
            self,
            "Загрузить маршруты",
            "",
            "Excel (*.xlsx *.xlsm)",
        )
        if not path:
            return
        try:
            result = routes.import_routes(self.conn, path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Загрузить маршруты", str(exc))
            return
        text = (
            "Добавлено маршрутов: %d; пропущено (уже есть): %d."
            % (result["imported"], result["skipped"])
        )
        if result["errors"]:
            text += "\n\n" + "\n".join(result["errors"][:8])
        QMessageBox.information(self, "Загрузить маршруты", text)
        self.reload()


class RouteLegsDialog(QDialog):
    """Выбор маршрутов для одного ПЛ и расчёт километража."""

    def __init__(self, conn, row, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.row = row
        self.setWindowTitle(
            "Пути и километраж — ПЛ %s от %s"
            % (row.get("waybill_no") or "", row.get("date") or "")
        )
        self.setMinimumSize(1100, 620)
        layout = QVBoxLayout(self)
        title = QLabel(
            "%s · %s · ежедневник: %s км"
            % (
                row.get("plate") or "",
                row.get("brand_model") or "",
                _fmt(row.get("mileage")),
            )
        )
        title.setStyleSheet("font-size:12pt; font-weight:600;")
        layout.addWidget(title)
        hint = QLabel(
            "Отметьте маршруты, которые были в этот день. Для маршрута "
            "«туда-обратно» поставьте количество 2. Сумма считается "
            "автоматически и сравнивается с пробегом ежедневника."
        )
        hint.setWordWrap(True)
        hint.setStyleSheet("color:#555;")
        layout.addWidget(hint)
        self.learning_label = QLabel("")
        self.learning_label.setWordWrap(True)
        self.learning_label.setStyleSheet(
            "color:#1b5e20; background:#eef7ee; border:1px solid #b8d8b8; "
            "padding:6px;"
        )
        self.learning_label.hide()
        layout.addWidget(self.learning_label)
        self._learned_plan = None
        self.table = _table(
            ["Маршрут", "Км", "Кол-во", "Сумма, км"]
        )
        self.spins = []
        self._routes = routes.list_routes(
            self.conn, vehicle_id=row.get("vehicle_id")
        )
        self._load_routes()
        layout.addWidget(self.table, 2)
        self.route_label = QLabel("")
        self.route_label.setWordWrap(True)
        layout.addWidget(self.route_label)
        self.calc_label = QLabel("")
        self.calc_label.setWordWrap(True)
        self.calc_label.setStyleSheet(
            "background:#fff8e1; border:1px solid #d8c38a; padding:7px;"
        )
        layout.addWidget(self.calc_label)
        buttons = QHBoxLayout()
        suggest_button = QPushButton("Подобрать по пробегу")
        suggest_button.clicked.connect(self._suggest)
        add_route = QPushButton("Добавить маршрут")
        add_route.clicked.connect(self._add_route)
        save = QPushButton("Сохранить")
        save.setObjectName("primary")
        save.clicked.connect(self._save)
        cancel = QPushButton("Отмена")
        cancel.clicked.connect(self.reject)
        for button in (suggest_button, add_route):
            buttons.addWidget(button)
        buttons.addStretch(1)
        buttons.addWidget(save)
        buttons.addWidget(cancel)
        layout.addLayout(buttons)
        self._load_existing()

    def _load_routes(self, counts=None):
        counts = counts or {}
        self.table.setRowCount(len(self._routes))
        self.spins = []
        for index, route in enumerate(self._routes):
            first = _put(
                self.table,
                index,
                0,
                "%s → %s" % (route["from_point"], route["to_point"]),
            )
            first.setData(Qt.UserRole, int(route["id"]))
            _put(
                self.table,
                index,
                1,
                _fmt(route["distance_km"]),
                right=True,
            )
            spin = QSpinBox()
            spin.setRange(0, 2)
            spin.setValue(int(counts.get(int(route["id"]), 0)))
            spin.valueChanged.connect(self._recalc)
            self.table.setCellWidget(index, 2, spin)
            self.spins.append((int(route["id"]), spin, route))
            _put(self.table, index, 3, "", right=True)

    def _load_existing(self):
        self._learned_plan = None
        counts = {}
        legs_json = self.row.get("route_legs_json") or ""
        if legs_json:
            try:
                for leg in json.loads(legs_json):
                    route_id = int(leg.get("route_id") or 0)
                    if route_id:
                        counts[route_id] = int(leg.get("count") or 0)
            except (TypeError, ValueError, json.JSONDecodeError):
                counts = {}
        if counts:
            for _route_id, spin, _route in self.spins:
                spin.blockSignals(True)
                spin.setValue(int(counts.get(_route_id, 0)))
                spin.blockSignals(False)
            self._recalc()
            return
        self._suggest(show_error=False)

    def _selected(self):
        result = []
        for route_id, spin, route in self.spins:
            count = spin.value()
            if count <= 0:
                continue
            result.append(
                {
                    "route_id": route_id,
                    "from": route["from_point"],
                    "to": route["to_point"],
                    "km": float(route["distance_km"] or 0),
                    "count": count,
                }
            )
        return result

    def _recalc(self, *_args):
        selected = self._selected()
        for index, (route_id, spin, route) in enumerate(self.spins):
            _put(
                self.table,
                index,
                3,
                _fmt(float(route["distance_km"] or 0) * spin.value()),
                right=True,
            )
        if not selected:
            self.route_label.setText("Маршрут не выбран.")
            self.calc_label.setText(
                "Отметьте маршруты — программа посчитает сумму и сравнит "
                "с пробегом ежедневника (%s км)." % _fmt(self.row.get("mileage"))
            )
            self._plan = None
            self._update_learning_label()
            return
        self._plan = routes.build_plan(selected, self.row.get("mileage"))
        self.route_label.setText("Маршрут: " + self._plan["route"])
        self.calc_label.setText(
            "Как рассчитано: " + self._plan["route_calc"]
        )
        self._update_learning_label()

    def _update_learning_label(self):
        if self._learned_plan is None:
            self.learning_label.hide()
            return
        same = (
            self._plan is not None
            and self._plan.get("route") == self._learned_plan.get("route")
            and abs(
                float(self._plan.get("route_km") or 0)
                - float(self._learned_plan.get("route_km") or 0)
            )
            < 0.01
        )
        if same:
            self.learning_label.setText(
                "Подставлен ваш сохранённый вариант (обучение: %s, "
                "использован %d раз). Это не обязательно — можете "
                "изменить маршрут, и новый вариант запомнится."
                % (
                    "исправление"
                    if self._learned_plan.get("source") == "correction"
                    else "подтверждение",
                    int(self._learned_plan.get("uses") or 0),
                )
            )
        else:
            self.learning_label.setText(
                "Вы изменили сохранённый вариант — после сохранения "
                "программа запомнит новый маршрут для этого пробега."
            )
        self.learning_label.show()

    def _suggest(self, show_error=True):
        plan = routes.suggest(
            self.conn, self.row.get("vehicle_id"), self.row.get("mileage")
        )
        if plan is None:
            self._learned_plan = None
            if show_error:
                QMessageBox.information(
                    self,
                    "Подбор маршрута",
                    "Для этого пробега не удалось подобрать маршрут. "
                    "Добавьте нужный маршрут в справочник.",
                )
            self._recalc()
            return
        self._learned_plan = plan if plan.get("learned") else None
        counts = {
            int(leg["route_id"]): int(leg["count"])
            for leg in plan["legs"]
        }
        for route_id, spin, _route in self.spins:
            spin.blockSignals(True)
            spin.setValue(int(counts.get(route_id, 0)))
            spin.blockSignals(False)
        self._recalc()

    def _add_route(self):
        counts = {
            route_id: spin.value()
            for route_id, spin, _route in self.spins
            if spin.value() > 0
        }
        dialog = RouteEditorDialog(
            self.conn,
            parent=self,
            vehicle_id=self.row.get("vehicle_id"),
        )
        if dialog.exec_() != QDialog.Accepted:
            return
        try:
            routes.save_route(self.conn, dialog.values())
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Маршрут", str(exc))
            return
        self._routes = routes.list_routes(
            self.conn, vehicle_id=self.row.get("vehicle_id")
        )
        self._load_routes(counts)
        self._recalc()

    def _save(self):
        selected = self._selected()
        if not selected:
            QMessageBox.information(
                self, "Маршрут", "Выберите хотя бы один маршрут."
            )
            return
        plan = routes.build_plan(selected, self.row.get("mileage"))
        base = routes.suggest(
            self.conn,
            self.row.get("vehicle_id"),
            self.row.get("mileage"),
            use_learning=False,
        )
        source = (
            "accepted"
            if base is not None
            and base.get("route") == plan.get("route")
            and abs(
                float(base.get("route_km") or 0)
                - float(plan.get("route_km") or 0)
            )
            < 0.01
            else "correction"
        )
        try:
            routes.save_plan(
                self.conn,
                self.row["vehicle_id"],
                self.row["date"],
                plan["route"],
                plan["route_km"],
                plan["route_calc"],
                plan["legs"],
            )
            routes.learn_plan(
                self.conn,
                self.row.get("vehicle_id"),
                self.row.get("mileage"),
                plan,
                source,
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "Маршрут", str(exc))
            return
        self.accept()


class RouteLearningDialog(QDialog):
    """Показать, чему программа научилась по исправлениям пользователя."""

    def __init__(self, conn, parent=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Обучение: выученные пути")
        self.setMinimumSize(1250, 560)
        layout = QVBoxLayout(self)
        hint = QLabel(
            "Если вы исправили предложенный маршрут и сохранили его, "
            "программа запоминает вариант для этого автомобиля и пробега. "
            "В следующий раз он подставляется первым. Здесь можно "
            "посмотреть и удалить выученное."
        )
        hint.setWordWrap(True)
        layout.addWidget(hint)
        head = QHBoxLayout()
        delete = QPushButton("Удалить")
        delete.clicked.connect(self._delete)
        clear = QPushButton("Очистить всё")
        clear.clicked.connect(self._clear)
        head.addWidget(delete)
        head.addWidget(clear)
        head.addStretch(1)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        head.addWidget(close)
        layout.addLayout(head)
        self.table = _table(
            [
                "Машина",
                "Пробег, км",
                "Маршрут",
                "Км",
                "Источник",
                "Использований",
                "Обновлено",
            ]
        )
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(2, QHeaderView.Interactive)
        header.setSectionResizeMode(4, QHeaderView.Interactive)
        header.setSectionResizeMode(5, QHeaderView.Interactive)
        header.setSectionResizeMode(6, QHeaderView.Interactive)
        self.table.setColumnWidth(2, 400)
        self.table.setColumnWidth(4, 140)
        self.table.setColumnWidth(5, 150)
        self.table.setColumnWidth(6, 160)
        header.setStretchLastSection(False)
        layout.addWidget(self.table, 1)
        self.reload()

    def reload(self):
        rows = routes.list_learning(self.conn)
        self.table.setRowCount(len(rows))
        for index, row in enumerate(rows):
            first = _put(
                self.table, index, 0, row["plate"] or "—"
            )
            first.setData(Qt.UserRole, int(row["id"]))
            _put(
                self.table,
                index,
                1,
                _fmt(row["mileage"]),
                right=True,
            )
            route_item = _put(self.table, index, 2, row["route"])
            route_item.setToolTip(row["route"])
            _put(
                self.table,
                index,
                3,
                _fmt(row["route_km"]),
                right=True,
            )
            _put(
                self.table,
                index,
                4,
                "исправление"
                if row["source"] == "correction"
                else "подтверждено",
                color=(
                    "#1b5e20"
                    if row["source"] == "correction"
                    else "#555555"
                ),
            )
            _put(
                self.table,
                index,
                5,
                str(int(row["uses"] or 0)),
                right=True,
            )
            _put(
                self.table,
                index,
                6,
                str(row["updated_at"] or "")[:16],
            )

    def _delete(self):
        row_id = _row_id(self.table)
        if not row_id:
            QMessageBox.information(self, "Обучение", "Выберите строку.")
            return
        if not _confirm(self, "Обучение", "Забыть выбранный маршрут?"):
            return
        routes.delete_learning(self.conn, row_id)
        self.reload()

    def _clear(self):
        if not _confirm(self, "Обучение", "Очистить всё выученное?"):
            return
        routes.clear_learning(self.conn)
        self.reload()


class RouteFillDialog(QDialog):
    """Массовое заполнение путей за месяц с предпросмотром расчёта."""

    def __init__(self, conn, parent=None, year=None, month=None):
        super().__init__(parent)
        self.conn = conn
        self.setWindowTitle("Пути и километраж путевых листов")
        self.setMinimumSize(1500, 720)
        layout = QVBoxLayout(self)
        head = QHBoxLayout()
        head.addWidget(QLabel("Месяц:"))
        self.month = QComboBox()
        self.month.addItems(MONTHS)
        today = store.latest_month(conn)
        default_year = (
            int(year)
            if year
            else (int(today["year"]) if today is not None else 2026)
        )
        default_month = (
            int(month)
            if month
            else (int(today["month"]) if today is not None else 1)
        )
        self.year = QSpinBox()
        self.year.setRange(2020, 2035)
        self.year.setValue(default_year)
        self.month.setCurrentIndex(max(0, min(11, default_month - 1)))
        head.addWidget(self.month)
        head.addWidget(QLabel("Год:"))
        head.addWidget(self.year)
        head.addStretch(1)
        suggest_all = QPushButton("Подобрать всем")
        suggest_all.clicked.connect(self._suggest_all)
        edit = QPushButton("Редактировать")
        edit.clicked.connect(self._edit)
        routes_button = QPushButton("Маршруты")
        routes_button.clicked.connect(self._routes)
        learning_button = QPushButton("Обучение")
        learning_button.setToolTip(
            "Что программа запомнила из ваших исправлений"
        )
        learning_button.clicked.connect(self._learning)
        save_all = QPushButton("Сохранить все")
        save_all.setObjectName("primary")
        save_all.clicked.connect(self._save_all)
        close = QPushButton("Закрыть")
        close.clicked.connect(self.accept)
        for button in (
            suggest_all,
            edit,
            routes_button,
            learning_button,
            save_all,
            close,
        ):
            head.addWidget(button)
        layout.addLayout(head)
        self.note = QLabel(
            "Здесь примерные пути по ежедневнику: пробег из ежедневника "
            "сравнивается с суммой выбранных маршрутов. «Подобрать всем» "
            "предлагает набор маршрутов, «Редактировать» — выбрать/добавить "
            "свои и увидеть формулу расчёта. Исправленный маршрут "
            "запоминается: в следующий раз он подставится первым. "
            "«Сохранить все» переносит маршруты в путевые листы. Бланки ПЛ "
            "формируются во вкладке «Приложения»."
        )
        self.note.setWordWrap(True)
        layout.addWidget(self.note)
        self.summary = QLabel("")
        layout.addWidget(self.summary)
        self.table = _table(
            [
                "Дата",
                "ПЛ №",
                "Машина",
                "Пробег, км",
                "Км",
                "Разница",
                "Статус",
                "Маршрут",
                "Как рассчитано",
            ]
        )
        self.table.doubleClicked.connect(self._edit)
        self.table.cellClicked.connect(self._show_detail)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(7, QHeaderView.Interactive)
        header.setSectionResizeMode(8, QHeaderView.Interactive)
        self.table.setColumnWidth(7, 330)
        self.table.setColumnWidth(8, 330)
        header.setStretchLastSection(False)
        layout.addWidget(self.table, 1)
        self.detail = QLabel(
            "Нажмите на строку — покажу маршрут и формулу расчёта."
        )
        self.detail.setWordWrap(True)
        self.detail.setStyleSheet(
            "background:#fff8e1; border:1px solid #d8c38a; padding:7px;"
        )
        layout.addWidget(self.detail)
        self._suggestion_cache = {}
        self._rows = []
        self.month.currentIndexChanged.connect(self._reload)
        self.year.valueChanged.connect(self._reload)
        self._reload()

    def _cache_key(self, row):
        return (
            int(row.get("vehicle_id") or 0),
            round(float(row.get("mileage") or 0), 2),
        )

    def _suggest_for(self, row):
        key = self._cache_key(row)
        if key not in self._suggestion_cache:
            self._suggestion_cache[key] = routes.suggest(
                self.conn, row.get("vehicle_id"), row.get("mileage")
            )
        return self._suggestion_cache[key]

    def _reload(self, *_args):
        year = int(self.year.value())
        month = int(self.month.currentIndex()) + 1
        rows = waybills.list_waybills(self.conn, year=year, month=month)
        prepared = []
        for row in rows:
            route = (row.get("form") or {}).get("route") or ""
            route_km = row.get("route_km")
            calc = row.get("route_calc") or ""
            status = "сохранён" if (route or route_km is not None) else "нет маршрута"
            learned = False
            source = ""
            uses = 0
            if not route and route_km is None:
                suggestion = self._suggest_for(row)
                if suggestion is not None:
                    route = suggestion["route"]
                    route_km = suggestion["route_km"]
                    calc = suggestion["route_calc"]
                    learned = bool(suggestion.get("learned"))
                    source = suggestion.get("source") or ""
                    uses = int(suggestion.get("uses") or 0)
                    status = "учтено" if learned else "предложение"
            prepared.append(
                {
                    "row": row,
                    "route": route,
                    "route_km": route_km,
                    "route_calc": calc,
                    "status": status,
                    "learned": learned,
                    "source": source,
                    "uses": uses,
                    "difference": (
                        round(float(route_km) - float(row.get("mileage") or 0), 2)
                        if route_km is not None and row.get("mileage") is not None
                        else None
                    ),
                }
            )
        self._rows = prepared
        self.table.setRowCount(len(prepared))
        self.detail.setText(
            "Нажмите на строку — покажу маршрут и формулу расчёта."
        )
        for index, item in enumerate(prepared):
            row = item["row"]
            first = _put(
                self.table,
                index,
                0,
                ".".join(reversed(str(row["date"]).split("-"))),
            )
            first.setData(Qt.UserRole, int(row["entry_id"]))
            _put(self.table, index, 1, row["waybill_no"])
            _put(
                self.table,
                index,
                2,
                "%s — %s" % (row["plate"], row["brand_model"]),
            )
            _put(
                self.table,
                index,
                3,
                _fmt(row.get("mileage")),
                right=True,
            )
            _put(
                self.table,
                index,
                4,
                _fmt(item["route_km"]),
                right=True,
            )
            difference = item["difference"]
            _put(
                self.table,
                index,
                5,
                (
                    ("+" if difference > 0 else "") + _fmt(difference)
                    if difference is not None
                    else ""
                ),
                right=True,
                color=(
                    "#c62828"
                    if difference is not None and abs(difference) > 3
                    else "#1b5e20"
                ),
            )
            _put(
                self.table,
                index,
                6,
                item["status"],
                color=(
                    "#1b5e20"
                    if item["status"] == "сохранён"
                    else "#1565c0"
                    if item["status"] == "учтено"
                    else "#a15c00"
                ),
            )
            route_item = _put(self.table, index, 7, item["route"])
            route_item.setToolTip(item["route"])
            calc_item = _put(self.table, index, 8, item["route_calc"])
            calc_item.setToolTip(item["route_calc"])
        proposals = sum(
            1
            for item in prepared
            if item["status"] in ("предложение", "учтено")
        )
        learned_count = sum(1 for item in prepared if item["learned"])
        missing = sum(
            1 for item in prepared if item["status"] == "нет маршрута"
        )
        self.summary.setText(
            "ПЛ: %d; предложений: %d (из обучения: %d); "
            "без маршрута: %d; сохранено: %d"
            % (
                len(prepared),
                proposals,
                learned_count,
                missing,
                sum(1 for item in prepared if item["status"] == "сохранён"),
            )
        )

    def _suggest_all(self):
        self._suggestion_cache = {}
        self._reload()

    def _show_detail(self, row, _column):
        if row < 0 or row >= len(self._rows):
            return
        item = self._rows[row]
        record = item["row"]
        text = (
            "ПЛ %s от %s — %s. Пробег ежедневника: %s км.\n"
            "Маршрут: %s\n"
            "Как рассчитано: %s"
            % (
                record["waybill_no"],
                ".".join(reversed(str(record["date"]).split("-"))),
                record["plate"],
                _fmt(record.get("mileage")),
                item["route"] or "не выбран",
                item["route_calc"] or "нет расчёта",
            )
        )
        if item["learned"]:
            text += (
                "\nИсточник: ваше %s (использовано %d раз)."
                % (
                    "исправление"
                    if item["source"] == "correction"
                    else "подтверждение",
                    item["uses"],
                )
            )
        self.detail.setText(text)

    def _edit(self):
        row_id = _row_id(self.table)
        if not row_id:
            QMessageBox.information(self, "Пути", "Выберите строку.")
            return
        item = next(
            (
                candidate
                for candidate in self._rows
                if int(candidate["row"]["entry_id"]) == int(row_id)
            ),
            None,
        )
        if item is None:
            return
        dialog = RouteLegsDialog(self.conn, item["row"], self)
        if dialog.exec_() == QDialog.Accepted:
            self._reload()
            self._suggestion_cache = {}

    def _routes(self):
        RouteLibraryDialog(self.conn, self).exec_()
        self._suggestion_cache = {}
        self._reload()

    def _learning(self):
        RouteLearningDialog(self.conn, self).exec_()
        self._suggestion_cache = {}
        self._reload()

    def _export_waybills(self):
        from ui.page_waybill_export import WaybillExportDialog

        WaybillExportDialog(
            self.conn,
            self,
            year=int(self.year.value()),
            month=int(self.month.currentIndex()) + 1,
        ).exec_()
        self._reload()

    def _save_all(self):
        saved = 0
        errors = []
        for item in self._rows:
            if item["status"] not in ("предложение", "учтено"):
                continue
            row = item["row"]
            plan = routes.suggest(
                self.conn, row.get("vehicle_id"), row.get("mileage")
            )
            if plan is None:
                continue
            base = routes.suggest(
                self.conn,
                row.get("vehicle_id"),
                row.get("mileage"),
                use_learning=False,
            )
            source = (
                "accepted"
                if base is not None
                and base.get("route") == plan.get("route")
                and abs(
                    float(base.get("route_km") or 0)
                    - float(plan.get("route_km") or 0)
                )
                < 0.01
                else "correction"
            )
            try:
                routes.save_plan(
                    self.conn,
                    row["vehicle_id"],
                    row["date"],
                    plan["route"],
                    plan["route_km"],
                    plan["route_calc"],
                    plan["legs"],
                )
                routes.learn_plan(
                    self.conn,
                    row.get("vehicle_id"),
                    row.get("mileage"),
                    plan,
                    source,
                )
                saved += 1
            except Exception as exc:  # noqa: BLE001
                errors.append("%s: %s" % (row["waybill_no"], exc))
        self._reload()
        text = "Сохранено маршрутов: %d." % saved
        if errors:
            text += "\n\n" + "\n".join(errors[:8])
        QMessageBox.information(self, "Пути и километраж", text)


__all__ = [
    "RouteEditorDialog",
    "RouteLibraryDialog",
    "RouteLegsDialog",
    "RouteLearningDialog",
    "RouteFillDialog",
]
