"""Карточка учёта шины: просмотр, экспорт, печать."""

from __future__ import annotations

from PyQt5.QtGui import QTextDocument
from PyQt5.QtPrintSupport import QPrintDialog, QPrinter
from PyQt5.QtWidgets import (
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QPushButton,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from app.database import get_connection, get_setting
from app.excel_export import export_tire_card
from app.services.mileage import build_card_rows, tire_stats
from app.services.ops import get_tire
from app.ui import error, info


class TireCardDialog(QDialog):
    def __init__(self, parent: QWidget | None, tire_id: int) -> None:
        super().__init__(parent)
        self.tire_id = tire_id
        self.setWindowTitle("Карточка учёта шины")
        self.resize(900, 700)
        self.browser = QTextBrowser()
        btn_excel = QPushButton("Экспорт в Excel")
        btn_print = QPushButton("Печать")
        btn_close = QPushButton("Закрыть")
        btn_excel.clicked.connect(self.export_excel)
        btn_print.clicked.connect(self.print_card)
        btn_close.clicked.connect(self.accept)
        buttons = QHBoxLayout()
        buttons.addWidget(btn_excel)
        buttons.addWidget(btn_print)
        buttons.addStretch(1)
        buttons.addWidget(btn_close)
        layout = QVBoxLayout(self)
        layout.addWidget(self.browser)
        layout.addLayout(buttons)
        self._html = self._build_html()
        self.browser.setHtml(self._html)

    def _build_html(self) -> str:
        with get_connection() as conn:
            tire = get_tire(conn, self.tire_id)
            if not tire:
                return "<p>Шина не найдена</p>"
            company = get_setting(conn, "company_name")
            responsible = get_setting(conn, "responsible_person")
            rows = build_card_rows(conn, self.tire_id)
            stats = tire_stats(conn, self.tire_id)

        header_rows = "".join(
            f"<tr><th>{label}</th><td>{value}</td></tr>"
            for label, value in [
                ("Обозначение (размер) шины", tire["size"] or "—"),
                (
                    "Модель шины",
                    f"{tire['brand'] or ''} {tire['model'] or ''}".strip() or "—",
                ),
                ("ГОСТ на шины", tire["gost"] or "—"),
                ("Порядковый номер", tire["unique_code"]),
                ("Дата изготовления", tire["manufacture_date"] or "—"),
                (
                    "Эксплуатационная (гарантийная) норма пробега",
                    f"{tire['warranty_km'] or '—'} км",
                ),
                ("Завод-изготовитель", tire["brand"] or "—"),
                ("Наименование АТП", company),
            ]
        )

        body_rows = []
        for r in rows:
            tread = r["tread_depth"] if r["tread_depth"] is not None else "—"
            body_rows.append(
                "<tr>"
                f"<td>{r['vehicle']}</td>"
                f"<td>{r['install_odometer_thousands']}</td>"
                f"<td>{r['install_date']}</td>"
                f"<td>{r['remove_date'] or '—'}</td>"
                f"<td>{r['month']}</td>"
                f"<td>{r['month_km']}</td>"
                f"<td>{r['total_km']}</td>"
                f"<td>{r['condition'] or '—'}</td>"
                f"<td>{r['remove_reason'] or '—'}</td>"
                f"<td>{tread}</td>"
                f"<td></td>"
                "</tr>"
            )
        if not body_rows:
            body_rows.append(
                '<tr><td colspan="11" style="text-align:center">Нет записей '
                "об установках</td></tr>"
            )

        return f"""
        <html><head><meta charset="utf-8">
        <style>
          body {{ font-family: "Times New Roman", serif; font-size: 11pt; }}
          h2 {{ text-align: center; }}
          table {{ border-collapse: collapse; width: 100%; margin-top: 8px; }}
          th, td {{ border: 1px solid #333; padding: 4px 6px; vertical-align: top; }}
          th {{ background: #e8eef7; text-align: left; }}
          .meta th {{ width: 45%; }}
          .small th {{ font-size: 9pt; }}
        </style></head><body>
        <h2>Карточка учёта работы автомобильной шины</h2>
        <table class="meta">{header_rows}</table>
        <table class="small">
          <tr>
            <th>Марка и модель / гос. номер</th>
            <th>Спидометр при установке, тыс.км</th>
            <th>Дата установки</th>
            <th>Дата снятия</th>
            <th>Месяц</th>
            <th>Пробег за месяц</th>
            <th>Пробег с начала экспл.</th>
            <th>Техн. состояние</th>
            <th>Причины снятия</th>
            <th>Протектор, мм</th>
            <th>Подпись водителя</th>
          </tr>
          {''.join(body_rows)}
        </table>
        <p><b>Итого пробег:</b> {stats['total_km']} км &nbsp;
           <b>Износ:</b> {stats['wear_percent']}% от нормы {stats['warranty_km']} км</p>
        <p><b>Ответственный за учёт шин:</b> {responsible}</p>
        </body></html>
        """

    def export_excel(self) -> None:
        path, _ = QFileDialog.getSaveFileName(
            self, "Экспорт карточки", f"карточка_шины_{self.tire_id}.xlsx", "Excel (*.xlsx)"
        )
        if not path:
            return
        try:
            with get_connection() as conn:
                export_tire_card(conn, self.tire_id, path)
            info(self, f"Сохранено: {path}")
        except Exception as exc:
            error(self, str(exc))

    def print_card(self) -> None:
        printer = QPrinter(QPrinter.HighResolution)
        dlg = QPrintDialog(printer, self)
        if dlg.exec() != QDialog.Accepted:
            return
        doc = QTextDocument()
        doc.setHtml(self._html)
        doc.print_(printer)
