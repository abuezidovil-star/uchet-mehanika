# -*- coding: utf-8 -*-
"""Журнал: create_log_file, листы Ручные правки / ДЭС, цвета."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

FILL_ERR = PatternFill("solid", fgColor="FFC7CE")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
FILL_DES = PatternFill("solid", fgColor="DDEBF7")
FILL_MANUAL = PatternFill("solid", fgColor="FCE4D6")
FILL_HDR = PatternFill("solid", fgColor="1F4E79")
FILL_HDR_ERR = PatternFill("solid", fgColor="C00000")
FILL_HDR_WARN = PatternFill("solid", fgColor="BF8F00")
FILL_HDR_DES = PatternFill("solid", fgColor="2E75B6")
FILL_HDR_MAN = PatternFill("solid", fgColor="C65911")


class LogBook:
    def __init__(self, on_message=None):
        self.steps = []
        self.errors = []
        self.warnings = []
        self.manual_edits = []
        self.des_notes = []
        self.on_message = on_message

    def _emit(self, text: str):
        print(text, flush=True)
        if self.on_message:
            try:
                self.on_message(text)
            except Exception:
                pass

    def step(self, msg: str):
        self.steps.append((datetime.now().strftime("%H:%M:%S"), str(msg)))
        self._emit(f"  → {msg}")

    def info(self, msg: str):
        self._emit(f"    {msg}")

    def warn(self, msg: str, where: str = "", detail: str = ""):
        self.warnings.append(
            {"time": datetime.now().strftime("%H:%M:%S"), "where": where, "message": str(msg), "detail": str(detail)}
        )
        self._emit(f"  ! ПРЕДУПРЕЖДЕНИЕ: {msg}")

    def error(self, msg: str, where: str = "", detail: str = ""):
        self.errors.append(
            {"time": datetime.now().strftime("%H:%M:%S"), "where": where, "message": str(msg), "detail": str(detail)}
        )
        self._emit(f"  X ОШИБКА: {msg}")

    def manual_edit(self, where: str, issue: dict):
        self.manual_edits.append(
            {
                "time": datetime.now().strftime("%H:%M:%S"),
                "where": where,
                "type": issue.get("type", ""),
                "message": issue.get("message", ""),
                "detail": str(issue),
                "cell": issue.get("cell", ""),
                "calc": issue.get("calc", ""),
                "table_end": issue.get("table_end", issue.get("value", "")),
                "delta": issue.get("delta", ""),
            }
        )

    def des_note(self, where: str, message: str, detail: str = ""):
        self.des_notes.append(
            {"time": datetime.now().strftime("%H:%M:%S"), "where": where, "message": message, "detail": detail}
        )
        self.warn(message, where=where, detail=detail)

    def create_log_file(self, path: Path) -> Path:
        """ИЗМЕНЕНО: расширенный журнал по ТЗ."""
        return self.save_excel(path)

    def save_excel(self, path: Path) -> Path:
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        wb = Workbook()
        ws_sum = wb.active
        ws_sum.title = "Итог"
        ws_sum["A1"] = "Журнал работы программы отчётов ГСМ"
        ws_sum["A1"].font = Font(bold=True, size=14)
        rows = [
            ("Дата / время", datetime.now().strftime("%d.%m.%Y %H:%M:%S"), None),
            ("Шагов", len(self.steps), None),
            ("Ошибок", len(self.errors), FILL_ERR if self.errors else None),
            ("Предупреждений", len(self.warnings), FILL_WARN if self.warnings else None),
            ("Ручных правок", len(self.manual_edits), FILL_MANUAL if self.manual_edits else None),
            ("ДЭС (вне бланков)", len(self.des_notes), FILL_DES if self.des_notes else None),
        ]
        for i, (a, b, fill) in enumerate(rows, start=3):
            ws_sum[f"A{i}"] = a
            ws_sum[f"B{i}"] = b
            if fill:
                ws_sum[f"B{i}"].fill = fill
        ws_sum["A10"] = "Листы: Процесс, Ошибки, Предупреждения, Ручные правки, ДЭС."
        ws_sum.column_dimensions["A"].width = 24
        ws_sum.column_dimensions["B"].width = 70

        ws = wb.create_sheet("Процесс")
        ws.append(["Время", "Шаг"])
        for t, m in self.steps:
            ws.append([t, m])
        _style_header(ws, FILL_HDR)

        we = wb.create_sheet("Ошибки")
        we.append(["Время", "Где", "Сообщение", "Подробности"])
        if self.errors:
            for e in self.errors:
                we.append([e["time"], e["where"], e["message"], e["detail"]])
                _paint_row(we, we.max_row, FILL_ERR)
        else:
            we.append(["—", "—", "Ошибок нет", ""])
        _style_header(we, FILL_HDR_ERR)

        ww = wb.create_sheet("Предупреждения")
        ww.append(["Время", "Где", "Сообщение", "Подробности"])
        if self.warnings:
            for w in self.warnings:
                ww.append([w["time"], w["where"], w["message"], w["detail"]])
                _paint_row(ww, ww.max_row, FILL_WARN)
        else:
            ww.append(["—", "—", "Предупреждений нет", ""])
        _style_header(ww, FILL_HDR_WARN)

        wm = wb.create_sheet("Ручные правки")
        wm.append(["Время", "Карточка", "Тип", "Сообщение", "Ячейка", "Расчёт", "В таблице", "Дельта", "Подробности"])
        if self.manual_edits:
            for m in self.manual_edits:
                wm.append([m.get("time"), m.get("where"), m.get("type"), m.get("message"), m.get("cell"), m.get("calc"), m.get("table_end"), m.get("delta"), m.get("detail")])
                _paint_row(wm, wm.max_row, FILL_MANUAL)
        else:
            wm.append(["—", "—", "—", "Ручных правок не найдено", "", "", "", "", ""])
        _style_header(wm, FILL_HDR_MAN, [10, 14, 16, 45, 14, 12, 12, 10, 40])

        wd = wb.create_sheet("ДЭС")
        wd.append(["Время", "Карточка", "Сообщение", "Подробности"])
        if self.des_notes:
            for d in self.des_notes:
                wd.append([d["time"], d["where"], d["message"], d["detail"]])
                _paint_row(wd, wd.max_row, FILL_DES)
        else:
            wd.append(["—", "—", "Замечаний по ДЭС нет", ""])
        _style_header(wd, FILL_HDR_DES)

        wb.save(path)
        return path


def _paint_row(ws, row, fill):
    for cell in ws[row]:
        cell.fill = fill


def _style_header(ws, fill, widths=None):
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(wrap_text=True)
    widths = widths or [12, 28, 55, 55]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
