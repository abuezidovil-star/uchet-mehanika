# -*- coding: utf-8 -*-
"""Окно журналов ГСМ на рабочем столе. Браузер не нужен."""
from __future__ import annotations

import os
import sys
import traceback

ROOT = os.path.dirname(os.path.abspath(__file__))
os.chdir(ROOT)
sys.path.insert(0, os.path.join(ROOT, "vendor"))
sys.path.insert(0, ROOT)

if sys.platform == "win32":
    os.environ.setdefault("TCL_LIBRARY", os.path.join(ROOT, "python", "tcl", "tcl8.6"))
    os.environ.setdefault("TK_LIBRARY", os.path.join(ROOT, "python", "tcl", "tk8.6"))

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from gsm_journal.errors import ImportRejected
from gsm_journal.export_departure import build_departure_workbook
from gsm_journal.export_waybill import build_waybill_workbook
from gsm_journal.format import period_label
from gsm_journal.store import (
    add_driver,
    add_notice,
    add_vehicle,
    clear_notices,
    delete_driver,
    delete_upload,
    delete_vehicle,
    departures_for_period,
    import_workbook,
    list_notices,
    list_state,
    update_driver,
    update_month_rows,
    update_vehicle,
    waybills_for_period,
)

MONTHS = ["январь", "февраль", "март", "апрель", "май", "июнь", "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"]


def month_title(period):
    parts = str(period or "").split("-")
    if len(parts) != 2 or not parts[1].isdigit():
        return str(period or "")
    number = int(parts[1])
    if number < 1 or number > 12:
        return str(period or "")
    return MONTHS[number - 1] + " " + parts[0]


def copied_parts(text):
    raw = str(text or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    if not raw:
        return []
    line = raw.split("\n")[0].strip()
    if "\t" in line:
        return [part.strip() for part in line.split("\t")]
    lines = [part.strip() for part in raw.split("\n") if part.strip()]
    if len(lines) > 1:
        return lines
    if ";" in line:
        return [part.strip() for part in line.split(";")]
    return [line]


def looks_code(value):
    text = str(value or "").strip()
    return bool(text) and " " not in text and any(ch.isdigit() for ch in text)


def looks_plate(value):
    text = str(value or "").strip()
    return " " in text and any(ch.isdigit() for ch in text)


def assign_copied(keys, text):
    parts = [part for part in copied_parts(text) if part]
    if len(parts) != len(keys):
        return None
    if keys == ["name", "personnelNumber", "place"] and looks_code(parts[2]) and not looks_code(parts[1]):
        parts = [parts[0], parts[2], parts[1]]
    if keys == ["vehicleMake", "inventoryNumber", "plate", "place"] and looks_plate(parts[0]):
        parts = [parts[2], parts[3], parts[0], parts[1]]
    return dict(zip(keys, parts))


def dash(value):
    text = "" if value is None else str(value).strip()
    return text or "—"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Журналы ГСМ — АО «Оборонэнерго»")
        self.geometry("1180x720")
        self.minsize(900, 560)
        self.state_data = None
        self.month_rows = []
        self._build()
        self.reload()

    def _build(self):
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        ttk.Label(top, text="АО «Оборонэнерго»", font=("Segoe UI", 10)).pack(anchor="w")
        ttk.Label(top, text="Журналы ГСМ", font=("Segoe UI", 16, "bold")).pack(anchor="w")
        buttons = ttk.Frame(top)
        buttons.pack(fill="x", pady=6)
        ttk.Button(buttons, text="Загрузить ежедневник", command=self.upload).pack(side="left", padx=(0, 6))
        ttk.Button(buttons, text="Месяцы", command=lambda: self.show("months")).pack(side="left", padx=(0, 6))
        ttk.Button(buttons, text="Водители и машины", command=lambda: self.show("fleet")).pack(side="left", padx=(0, 6))
        ttk.Button(buttons, text="Журналы", command=lambda: self.show("view")).pack(side="left", padx=(0, 6))
        ttk.Button(buttons, text="Ошибки и предупреждения", command=lambda: self.show("notices")).pack(side="left")
        self.notice = ttk.Label(top, text="", wraplength=1100)
        self.notice.pack(anchor="w", pady=4)

        self.pages = {}
        body = ttk.Frame(self, padding=(8, 0, 8, 8))
        body.pack(fill="both", expand=True)
        self.pages["view"] = self._view_page(body)
        self.pages["months"] = self._months_page(body)
        self.pages["fleet"] = self._fleet_page(body)
        self.pages["notices"] = self._notices_page(body)
        self.show("view")

    def show(self, name):
        for key, frame in self.pages.items():
            if key == name:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()
        if name == "months":
            self.fill_month_table()
        if name == "fleet":
            self.fill_fleet()
        if name == "view":
            self.fill_view()
        if name == "notices":
            self.fill_notices()

    def say(self, text):
        self.notice.configure(text=text)

    def reload(self, period=None):
        try:
            self.state_data = list_state()
        except Exception as error:
            messagebox.showerror("Журналы ГСМ", "Не удалось открыть базу журналов.\n%s" % error)
            return
        self.fill_period_boxes()
        if period:
            self.view_period.set(period)
            self.export_period.set(period)
        self.fill_view()
        self.fill_month_table()
        self.fill_fleet()
        if "notices" in self.pages:
            self.fill_notices()

    def periods(self):
        uploads = (self.state_data or {}).get("uploads") or []
        return [item["period"] for item in uploads]

    def fill_period_boxes(self):
        periods = self.periods()
        labels = [month_title(item) for item in periods]
        self.view_period.configure(values=["Весь период"] + labels)
        if self.view_period.get() not in (["Весь период"] + labels):
            self.view_period.set("Весь период")
        self.export_period.configure(values=labels)
        if labels and self.export_period.get() not in labels:
            self.export_period.set(labels[-1])
        self.month_pick.configure(values=labels)
        if self.month_pick.get() not in labels:
            self.month_pick.set(labels[-1] if labels else "")

    def period_by_label(self, label):
        for period in self.periods():
            if month_title(period) == label:
                return period
        return ""

    def _view_page(self, parent):
        frame = ttk.Frame(parent)
        bar = ttk.Frame(frame)
        bar.pack(fill="x", pady=4)
        ttk.Label(bar, text="Просмотр").pack(side="left", padx=(0, 8))
        self.view_period = ttk.Combobox(bar, state="readonly", width=22)
        self.view_period.pack(side="left", padx=(0, 6))
        self.view_period.bind("<<ComboboxSelected>>", lambda _event: self.fill_view())
        self.view_kind = ttk.Combobox(bar, state="readonly", width=22, values=["Путевые листы", "Выход и возврат"])
        self.view_kind.set("Путевые листы")
        self.view_kind.pack(side="left", padx=(0, 12))
        self.view_kind.bind("<<ComboboxSelected>>", lambda _event: self.fill_view())
        ttk.Label(bar, text="Выгрузка").pack(side="left", padx=(8, 6))
        self.export_period = ttk.Combobox(bar, state="readonly", width=22)
        self.export_period.pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Путевые листы", command=lambda: self.export_book("waybills")).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Выход и возврат", command=lambda: self.export_book("departures")).pack(side="left")
        self.view_caption = ttk.Label(frame, text="")
        self.view_caption.pack(anchor="w")
        self.view_tree = self._tree(frame)
        return frame

    def _months_page(self, parent):
        frame = ttk.Frame(parent)
        bar = ttk.Frame(frame)
        bar.pack(fill="x", pady=4)
        ttk.Label(bar, text="Месяц").pack(side="left", padx=(0, 6))
        self.month_pick = ttk.Combobox(bar, state="readonly", width=22)
        self.month_pick.pack(side="left", padx=(0, 6))
        self.month_pick.bind("<<ComboboxSelected>>", lambda _event: self.fill_month_table())
        self.month_kind = ttk.Combobox(bar, state="readonly", width=22, values=["Путевые листы", "Выход и возврат"])
        self.month_kind.set("Путевые листы")
        self.month_kind.pack(side="left", padx=(0, 6))
        self.month_kind.bind("<<ComboboxSelected>>", lambda _event: self.fill_month_table())
        ttk.Button(bar, text="Удалить месяц", command=self.delete_month).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Сохранить месяц", command=self.save_month).pack(side="left")
        ttk.Label(frame, text="Дважды нажмите строку, чтобы её поправить. Номер путевого листа здесь не меняется.").pack(anchor="w")
        self.month_tree = self._tree(frame)
        self.month_tree.bind("<Double-1>", self.edit_month_row)
        return frame

    def _notices_page(self, parent):
        frame = ttk.Frame(parent)
        bar = ttk.Frame(frame)
        bar.pack(fill="x", pady=4)
        ttk.Label(bar, text="Журнал ошибок и предупреждений").pack(side="left", padx=(0, 8))
        ttk.Button(bar, text="Выгрузить", command=self.export_notices).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Очистить", command=self.clear_notice_journal).pack(side="left")
        ttk.Label(frame, text="Здесь остаются пропущенные номера и остальные предупреждения. Загрузка при этом не отклоняется.").pack(anchor="w")
        self.notice_tree = self._tree(frame)
        return frame

    def fill_notices(self):
        rows = list_notices()
        values = []
        for item in rows:
            when = item["createdAt"].replace("T", " ").replace("Z", "")
            values.append([when, item["kind"], item["period"], item["message"]])
        self.notice_rows = rows
        self.set_tree(self.notice_tree, ["Когда", "Вид", "Месяц", "Текст"], values)
        for name in ("Текст",):
            if name in self.notice_tree["columns"]:
                self.notice_tree.column(name, width=640)

    def export_notices(self):
        from openpyxl import Workbook

        rows = list_notices()
        if not rows:
            messagebox.showinfo("Журналы ГСМ", "Журнал ошибок и предупреждений пуст.")
            return
        path = filedialog.asksaveasfilename(
            title="Куда сохранить журнал ошибок",
            initialfile="Журнал ошибок и предупреждений.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
        )
        if not path:
            return
        book = Workbook()
        sheet = book.active
        sheet.title = "Ошибки и предупреждения"
        sheet.append(["Когда", "Вид", "Месяц", "Текст"])
        for item in rows:
            when = item["createdAt"].replace("T", " ").replace("Z", "")
            sheet.append([when, item["kind"], item["period"], item["message"]])
        sheet.column_dimensions["A"].width = 22
        sheet.column_dimensions["B"].width = 18
        sheet.column_dimensions["D"].width = 80
        book.save(path)
        self.say("Журнал ошибок сохранён: %s" % path)

    def clear_notice_journal(self):
        if not messagebox.askyesno("Журналы ГСМ", "Очистить журнал ошибок и предупреждений?"):
            return
        self.run_store(clear_notices, "Журнал очищен")

    def _fleet_page(self, parent):
        frame = ttk.Frame(parent)
        bar = ttk.Frame(frame)
        bar.pack(fill="x", pady=4)
        self.fleet_kind = ttk.Combobox(bar, state="readonly", width=22, values=["Водители", "Машины"])
        self.fleet_kind.set("Водители")
        self.fleet_kind.pack(side="left", padx=(0, 6))
        self.fleet_kind.bind("<<ComboboxSelected>>", lambda _event: self.fill_fleet())
        ttk.Button(bar, text="Добавить", command=self.add_fleet).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Редактировать", command=self.edit_fleet).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Удалить", command=self.delete_fleet).pack(side="left")
        ttk.Label(frame, text="Сначала кнопка «Редактировать», затем правка выбранной строки.").pack(anchor="w")
        self.fleet_tree = self._tree(frame)
        return frame

    def _tree(self, parent):
        wrap = ttk.Frame(parent)
        wrap.pack(fill="both", expand=True, pady=4)
        tree = ttk.Treeview(wrap, show="headings")
        scroll_y = ttk.Scrollbar(wrap, orient="vertical", command=tree.yview)
        scroll_x = ttk.Scrollbar(wrap, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        tree.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        wrap.rowconfigure(0, weight=1)
        wrap.columnconfigure(0, weight=1)
        return tree

    def set_tree(self, tree, columns, rows):
        tree.delete(*tree.get_children())
        tree.configure(columns=columns)
        for name in columns:
            tree.heading(name, text=name)
            tree.column(name, width=120, stretch=True, anchor="w")
        for index, row in enumerate(rows):
            tree.insert("", "end", iid=str(index), values=row)

    def selected_index(self, tree):
        picked = tree.selection()
        if not picked:
            return None
        try:
            return int(picked[0])
        except ValueError:
            return None

    def fill_view(self):
        if not self.state_data:
            return
        kind = "departures" if self.view_kind.get() == "Выход и возврат" else "waybills"
        period = self.period_by_label(self.view_period.get())
        source = self.state_data["departures"] if kind == "departures" else self.state_data["waybills"]
        rows = [row for row in source if not period or row["period"] == period]
        title = "Выход и возврат" if kind == "departures" else "Путевые листы"
        when = "за весь период" if not period else "за " + month_title(period)
        self.view_caption.configure(text="%s: %s строк %s." % (title, len(rows), when) if rows else "%s: нет строк %s." % (title, when))
        if kind == "departures":
            columns = ["Участок", "Выезд", "№ листа", "Водитель", "Марка", "Инв. №", "Номер авто", "Спидометр", "Пробег", "Возврат"]
            values = [[
                row["place"], row["departLabel"], row["waybillNumber"], row["driverName"], row["vehicleMake"],
                row["inventoryNumber"], row["plate"], "%s–%s" % (dash(row["odoStart"]), dash(row["odoEnd"])),
                dash(row["mileageKm"]), (row["returnLabel"] + " " + row["returnTime"]).strip(),
            ] for row in rows]
        else:
            columns = ["Участок", "№ листа", "Дата выдачи", "Водитель", "Табельный", "Рег. знак / инв. номер"]
            values = [[row["place"], row["waybillNumber"], row["issueLabel"], row["driverName"], row["personnelNumber"], row["vehicleReg"]] for row in rows]
        if not period:
            columns = columns + ["Месяц"]
            for index, row in enumerate(rows):
                values[index].append(month_title(row["period"]))
        self.set_tree(self.view_tree, columns, values)

    def month_source(self):
        if not self.state_data:
            return "", "waybills", []
        period = self.period_by_label(self.month_pick.get())
        kind = "departures" if self.month_kind.get() == "Выход и возврат" else "waybills"
        source = self.state_data["departures"] if kind == "departures" else self.state_data["waybills"]
        return period, kind, [row for row in source if row["period"] == period]

    def fill_month_table(self):
        period, kind, rows = self.month_source()
        self.month_rows = rows
        if kind == "departures":
            columns = ["Дата", "№", "Участок", "Водитель", "Табельный", "Марка", "Инв. №", "Госномер", "Спидометр с", "Спидометр по", "Пробег"]
            values = []
            for row in rows:
                personnel = self.personnel_for(row)
                values.append([
                    row["departLabel"], row["waybillNumber"], row["place"], row["driverName"], personnel,
                    row["vehicleMake"], row["inventoryNumber"], row["plate"], dash(row["odoStart"]), dash(row["odoEnd"]), dash(row["mileageKm"]),
                ])
        else:
            columns = ["Дата", "№", "Участок", "Водитель", "Табельный", "Рег. знак / инв. номер"]
            values = [[row["issueLabel"], row["waybillNumber"], row["place"], row["driverName"], row["personnelNumber"], row["vehicleReg"]] for row in rows]
        self.set_tree(self.month_tree, columns, values)

    def personnel_for(self, departure):
        for item in (self.state_data or {}).get("waybills") or []:
            if item["period"] == departure["period"] and item["place"] == departure["place"] and item["waybillNumber"] == departure["waybillNumber"]:
                return item["personnelNumber"]
        return ""

    def edit_month_row(self, _event):
        index = self.selected_index(self.month_tree)
        period, kind, rows = self.month_source()
        if index is None or index >= len(rows):
            return
        row = rows[index]
        if kind == "departures":
            fields = [
                ("place", "Участок", row["place"]),
                ("driverName", "Водитель", row["driverName"]),
                ("personnelNumber", "Табельный", self.personnel_for(row)),
                ("vehicleMake", "Марка", row["vehicleMake"]),
                ("inventoryNumber", "Инв. №", row["inventoryNumber"]),
                ("plate", "Госномер", row["plate"]),
                ("odoStart", "Спидометр с", row["odoStart"]),
                ("odoEnd", "Спидометр по", row["odoEnd"]),
                ("mileageKm", "Пробег", row["mileageKm"]),
            ]
        else:
            fields = [
                ("place", "Участок", row["place"]),
                ("driverName", "Водитель", row["driverName"]),
                ("personnelNumber", "Табельный", row["personnelNumber"]),
                ("vehicleReg", "Рег. знак / инв. номер", row["vehicleReg"]),
            ]
        edited = self.form_dialog("Строка № %s" % row["waybillNumber"], fields)
        if not edited:
            return
        payload = {"id": row["id"]}
        payload.update(edited)
        self.run_store(lambda: update_month_rows(period, [payload], kind), "Месяц сохранён")

    def save_month(self):
        messagebox.showinfo("Журналы ГСМ", "Дважды нажмите строку, которую нужно поправить. Сохранение идёт сразу после правки этой строки.")

    def delete_month(self):
        period = self.period_by_label(self.month_pick.get())
        if not period or not self.state_data:
            return
        upload = None
        for item in self.state_data["uploads"]:
            if item["period"] == period:
                upload = item
        if not upload:
            return
        if not messagebox.askyesno("Журналы ГСМ", "Удалить %s? После удаления этот месяц можно загрузить снова." % month_title(period)):
            return
        self.run_store(lambda: delete_upload(upload["id"]), "Месяц удалён")

    def fill_fleet(self):
        if not self.state_data:
            return
        if self.fleet_kind.get() == "Машины":
            columns = ["Госномер", "Участок", "Марка", "Инв. №"]
            self.fleet_items = self.state_data["vehicles"]
            values = [[item["plate"], item["place"], item["vehicleMake"], item["inventoryNumber"]] for item in self.fleet_items]
        else:
            columns = ["Водитель", "Участок", "Табельный"]
            self.fleet_items = self.state_data["drivers"]
            values = [[item["name"], item["place"], item["personnelNumber"]] for item in self.fleet_items]
        self.set_tree(self.fleet_tree, columns, values)

    def add_fleet(self):
        if self.fleet_kind.get() == "Машины":
            fields = [("vehicleMake", "Марка", ""), ("inventoryNumber", "Инвентарный номер", ""), ("plate", "Госномер", ""), ("place", "Участок", "")]
            edited = self.form_dialog("Новая машина", fields, allow_paste=True)
            if edited:
                self.run_store(lambda: add_vehicle(edited), "Машина добавлена")
            return
        fields = [("name", "Фамилия и инициалы", ""), ("personnelNumber", "Табельный номер", ""), ("place", "Участок", "")]
        edited = self.form_dialog("Новый водитель", fields, allow_paste=True)
        if edited:
            self.run_store(lambda: add_driver(edited), "Водитель добавлен")

    def current_fleet(self):
        index = self.selected_index(self.fleet_tree)
        items = getattr(self, "fleet_items", [])
        if index is None or index >= len(items):
            messagebox.showinfo("Журналы ГСМ", "Сначала выберите строку в списке.")
            return None
        return items[index]

    def edit_fleet(self):
        item = self.current_fleet()
        if not item:
            return
        if self.fleet_kind.get() == "Машины":
            fields = [
                ("vehicleMake", "Марка", item["vehicleMake"]),
                ("inventoryNumber", "Инвентарный номер", item["inventoryNumber"]),
                ("plate", "Госномер", item["plate"]),
                ("place", "Участок", item["place"]),
            ]
            edited = self.form_dialog("Машина", fields)
            if not edited:
                return
            payload = dict(edited)
            payload["id"] = item.get("id") or ""
            payload["fromPlace"] = item["place"]
            payload["fromInventory"] = item["inventoryNumber"]
            payload["fromPlate"] = item["plate"]
            self.run_store(lambda: update_vehicle(payload), "Машина сохранена")
            return
        fields = [
            ("name", "Фамилия и инициалы", item["name"]),
            ("personnelNumber", "Табельный номер", item["personnelNumber"]),
            ("place", "Участок", item["place"]),
        ]
        edited = self.form_dialog("Водитель", fields)
        if not edited:
            return
        payload = dict(edited)
        payload["id"] = item.get("id") or ""
        payload["fromName"] = item["name"]
        payload["fromPersonnel"] = item["personnelNumber"]
        payload["fromPlace"] = item["place"]
        self.run_store(lambda: update_driver(payload), "Водитель сохранён")

    def delete_fleet(self):
        item = self.current_fleet()
        if not item:
            return
        if not item.get("id"):
            messagebox.showinfo("Журналы ГСМ", "Эту строку программа взяла из журнала. Её можно исправить, а удаляется только добавленная вручную.")
            return
        if self.fleet_kind.get() == "Машины":
            self.run_store(lambda: delete_vehicle(item["id"]), "Машина удалена")
        else:
            self.run_store(lambda: delete_driver(item["id"]), "Водитель удалён")

    def upload(self):
        path = filedialog.askopenfilename(title="Ежедневник ГСМ", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        try:
            with open(path, "rb") as handle:
                data = handle.read()
            result = import_workbook(os.path.basename(path), data)
        except ImportRejected as error:
            add_notice("error", str(error))
            self.say(str(error))
            messagebox.showerror("Файл не проведён", str(error))
            self.show("notices")
            return
        except Exception as error:
            self.say("Не удалось записать журнал.")
            messagebox.showerror("Файл не проведён", "Не удалось записать журнал.\n%s" % error)
            return
        warnings = result.get("warnings") or []
        text = result.get("message") or "Месяц проведён."
        if warnings:
            text += "\nПропуски и предупреждения записаны в журнал ошибок: %s." % len(warnings)
            self.say(text)
            self.show("notices")
        else:
            self.say(text)
        period = (result.get("upload") or {}).get("period")
        self.reload(period)

    def export_book(self, kind):
        period = self.period_by_label(self.export_period.get())
        if not period:
            messagebox.showinfo("Журналы ГСМ", "Выберите месяц выгрузки.")
            return
        try:
            if kind == "waybills":
                data = build_waybill_workbook(period, waybills_for_period(period)["rows"])
                name = "Журнал учета движения путевых листов — %s.xlsx" % period_label(period)
            else:
                data = build_departure_workbook(period, departures_for_period(period)["rows"])
                name = "Журнал регистрации выхода (возврата) — %s.xlsx" % period_label(period)
        except ImportRejected as error:
            messagebox.showerror("Журналы ГСМ", str(error))
            return
        path = filedialog.asksaveasfilename(title="Куда сохранить журнал", initialfile=name, defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        with open(path, "wb") as handle:
            handle.write(data)
        self.say("Журнал сохранён: %s" % path)

    def run_store(self, action, title):
        try:
            result = action()
        except ImportRejected as error:
            messagebox.showerror("Журналы ГСМ", str(error))
            return
        except Exception as error:
            messagebox.showerror("Журналы ГСМ", str(error))
            return
        self.say(result.get("message") or title)
        self.reload()

    def form_dialog(self, title, fields, allow_paste=False):
        dialog = tk.Toplevel(self)
        dialog.title(title)
        dialog.transient(self)
        dialog.grab_set()
        entries = {}
        keys = [item[0] for item in fields]

        def apply_paste():
            try:
                raw = dialog.clipboard_get()
            except tk.TclError:
                messagebox.showinfo(title, "В буфере ничего нет. Скопируйте строку и нажмите «Вставить» ещё раз.", parent=dialog)
                return "break"
            assigned = assign_copied(keys, raw)
            if not assigned:
                return None
            for key, value in assigned.items():
                entries[key].delete(0, "end")
                entries[key].insert(0, value)
            return "break"

        if allow_paste:
            ttk.Label(dialog, text="Можно вставить скопированную строку из Excel или из списка: поля заполнятся сами.").pack(anchor="w", padx=10, pady=(8, 0))
            ttk.Button(dialog, text="Вставить скопированное", command=apply_paste).pack(anchor="w", padx=10, pady=4)
        for key, label, value in fields:
            ttk.Label(dialog, text=label).pack(anchor="w", padx=10, pady=(8, 0))
            entry = ttk.Entry(dialog, width=42)
            entry.insert(0, "" if value is None else str(value))
            entry.pack(fill="x", padx=10)
            if allow_paste:
                entry.bind("<<Paste>>", lambda _event: apply_paste())
            entries[key] = entry
        result = {}

        def accept():
            for key, _label, _value in fields:
                text = entries[key].get().strip()
                if not text:
                    messagebox.showinfo(title, "Заполните все поля.", parent=dialog)
                    return
                result[key] = text
            dialog.destroy()

        buttons = ttk.Frame(dialog)
        buttons.pack(pady=10)
        ttk.Button(buttons, text="Сохранить", command=accept).pack(side="left", padx=6)
        ttk.Button(buttons, text="Отмена", command=dialog.destroy).pack(side="left")
        dialog.wait_window()
        return result


def main():
    try:
        app = App()
        app.mainloop()
    except Exception:
        log_path = os.path.join(ROOT, "desktop-error.log")
        with open(log_path, "w", encoding="utf-8") as handle:
            handle.write(traceback.format_exc())
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
