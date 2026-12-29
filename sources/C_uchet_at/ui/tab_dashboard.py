"""Вкладка «Рабочий стол»."""

from __future__ import annotations

from PyQt5.QtWidgets import QHBoxLayout, QLabel, QVBoxLayout, QWidget

from fleet.db import list_journal, list_tehnika, max_daily_km, period_label
from fleet.reports import gazelle_vehicles, uaz_vehicles
from fleet.validators import pick_warnings
from ui.common import Card, button_row, set_panel_state
from PyQt5.QtWidgets import QFrame


class DashboardTab(QWidget):
    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName("page")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(14)

        header, buttons = button_row([("Обновить", "primary")])
        title = QLabel("Рабочий стол")
        title.setObjectName("pageTitle")
        header.insertWidget(0, title)
        buttons["Обновить"].clicked.connect(self.main.recheck)
        layout.addLayout(header)

        self.intro = QLabel()
        self.intro.setObjectName("muted")
        self.intro.setWordWrap(True)
        layout.addWidget(self.intro)

        cards = QHBoxLayout()
        cards.setSpacing(12)
        self.card_to = Card("ТО Газели", "#1b5e45")
        self.card_akb = Card("Срок АКБ УАЗа", "#8a5a12")
        self.card_tire = Card("Пробег шины", "#24527a")
        for card in (self.card_to, self.card_akb, self.card_tire):
            cards.addWidget(card, 1)
        layout.addLayout(cards)

        self.panel = QFrame()
        self.panel.setObjectName("warningPanel")
        panel_layout = QVBoxLayout(self.panel)
        panel_layout.setContentsMargins(16, 14, 16, 14)
        panel_layout.setSpacing(6)
        caption = QLabel("Предупреждения")
        caption.setObjectName("warningTitle")
        panel_layout.addWidget(caption)
        self.warning_labels = []
        for _ in range(3):
            label = QLabel()
            label.setObjectName("warningText")
            label.setWordWrap(True)
            self.warning_labels.append(label)
            panel_layout.addWidget(label)
        self.more = QLabel()
        self.more.setObjectName("moreLabel")
        self.more.setWordWrap(True)
        panel_layout.addWidget(self.more)
        layout.addWidget(self.panel)
        layout.addStretch(1)
        self.refresh()

    def refresh(self) -> None:
        conn = self.main.conn
        vehicles = list_tehnika(conn)
        plates = {item["gosnomer"] for item in vehicles}
        training = {"А123АА95", "В456ВВ95"} <= plates
        if training:
            self.intro.setText(
                "Учебный сентябрь 2026. В данных нарочно оставлены повтор путевого листа, "
                "откат спидометра и лишние литры по топливной карте."
            )
        elif vehicles:
            self.intro.setText("Сводка по справочнику техники, пробегу и проверкам.")
        else:
            self.intro.setText("База пустая. Справочники загружаются из data/import/.")

        year, month = _latest_month(conn)
        journal = list_journal(conn, year, month) if year else []
        mileage = _mileage(journal)
        period = period_label(year, month) if year else ""

        gazelles = gazelle_vehicles(conn)
        if gazelles:
            lines = []
            for item in gazelles:
                km = mileage.get(item["gosnomer"])
                km_text = f"{km:.0f} км" if km is not None else "нет строк в журнале"
                lines.append(f"{item['model']} · {item['gosnomer']} — {km_text}")
            self.card_to.body.setText("\n".join(lines) + (f"\n{period.capitalize()}." if period else ""))
        else:
            self.card_to.body.setText("В справочнике нет Газелей.")

        uaz = uaz_vehicles(conn)
        if uaz:
            lines = [
                f"{item['model']} · {item['gosnomer']}, {item['god_vypuska'] or '—'} г."
                for item in uaz
            ]
            lines.append("Карточка АКБ собирается в меню «Документы».")
            self.card_akb.body.setText("\n".join(lines))
        else:
            self.card_akb.body.setText("В справочнике нет техники УАЗ.")

        limit = max_daily_km()
        daily = _max_daily(journal)
        if daily is None:
            self.card_tire.body.setText(f"В журнале нет пробега. Порог предупреждения: {limit:.0f} км.")
        else:
            self.card_tire.body.setText(
                f"Самый большой пробег за день"
                + (f" в {period}" if period else "")
                + f": {daily:.0f} км.\nПорог предупреждения: {limit:.0f} км."
            )

        issues = pick_warnings(self.main.issues, 3)
        for index, label in enumerate(self.warning_labels):
            if index < len(issues):
                item = issues[index]
                label.setText(f"{item.display_reason()}\n{item.row}")
                label.show()
            else:
                label.hide()
                label.setText("")
        if not self.main.issues:
            self.warning_labels[0].setText("Проверки не нашли ошибок.")
            self.warning_labels[0].show()
            self.more.setText("")
            set_panel_state(self.panel, "ok")
        else:
            rest = len(self.main.issues) - len(issues)
            self.more.setText(
                f"Ещё {rest} на вкладке «Проверка данных»." if rest > 0 else "Полный список — на вкладке «Проверка данных»."
            )
            set_panel_state(self.panel, "alert")


def _latest_month(conn):
    row = conn.execute("SELECT data FROM zhurnal_gsm ORDER BY data DESC LIMIT 1").fetchone()
    if not row or not row["data"]:
        return None, None
    year, month, _day = row["data"].split("-")
    return int(year), int(month)


def _mileage(journal) -> dict[str, float]:
    totals: dict[str, float] = {}
    for row in journal:
        plate = row.get("gosnomer")
        if not plate:
            continue
        delta = float(row["odometr_konec"] or 0) - float(row["odometr_nachalo"] or 0)
        if delta > 0:
            totals[plate] = totals.get(plate, 0.0) + delta
    return totals


def _max_daily(journal):
    best = None
    for row in journal:
        delta = float(row["odometr_konec"] or 0) - float(row["odometr_nachalo"] or 0)
        if delta > 0 and (best is None or delta > best):
            best = delta
    return best
