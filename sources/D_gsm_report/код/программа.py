# -*- coding: utf-8 -*-
"""
Окно программы Отчёты ГСМ.

ИЗМЕНЕНО:
- Progressbar + процент
- кнопка «Очистить лог»
- список найденных единиц техники
- окно истории (history.json)
"""
from __future__ import annotations

import queue
import shutil
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))

from history_store import load_history
from logbook import LogBook
from pipeline import JOURNAL, OUT, ROOT, SVC, open_path, run_reports


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        OUT.mkdir(parents=True, exist_ok=True)
        self.title("Отчёты ГСМ — программа")
        self.geometry("860x640")
        self.minsize(720, 520)
        self.configure(bg="#f4f6f8")

        self.file_path = tk.StringVar(value="")
        self.progress_var = tk.DoubleVar(value=0)
        self.progress_text = tk.StringVar(value="0%")
        self.msg_q: queue.Queue = queue.Queue()
        self.busy = False
        self.done_event = threading.Event()
        self.last_result = None

        self._build()
        self.after(80, self._poll_queue)
        self.after(200, self._try_autoload)
        self._hook_drag_drop()

    def _build(self):
        pad = {"padx": 16, "pady": 6}
        head = tk.Frame(self, bg="#f4f6f8")
        head.pack(fill="x", **pad)
        tk.Label(head, text="Отчёты ГСМ", font=("Segoe UI", 18, "bold"), bg="#f4f6f8").pack(anchor="w")
        tk.Label(
            head,
            text="Выберите файл → «Сделать отчёты». Старые файлы в папке «результаты» удаляются сами.",
            font=("Segoe UI", 10), bg="#f4f6f8", fg="#444",
        ).pack(anchor="w")
        tk.Label(
            head,
            text="Папка программы: {0}".format(ROOT),
            font=("Segoe UI", 8), bg="#f4f6f8", fg="#666",
        ).pack(anchor="w")

        drop = tk.LabelFrame(self, text="  Файл загрузки  ", font=("Segoe UI", 10, "bold"), bg="#fff", padx=10, pady=10)
        drop.pack(fill="x", padx=16, pady=4)
        row = tk.Frame(drop, bg="#fff")
        row.pack(fill="x")
        tk.Entry(row, textvariable=self.file_path, font=("Segoe UI", 10), state="readonly", readonlybackground="#fff").pack(
            side="left", fill="x", expand=True, ipady=4
        )
        ttk.Button(row, text="Выбрать файл…", command=self.pick_file).pack(side="left", padx=(8, 0))

        # ИЗМЕНЕНО: список техники
        units_fr = tk.LabelFrame(self, text="  Найденные единицы техники  ", font=("Segoe UI", 10, "bold"), bg="#fff")
        units_fr.pack(fill="x", padx=16, pady=4)
        self.units_box = scrolledtext.ScrolledText(units_fr, font=("Consolas", 9), height=5, state="disabled", wrap="word")
        self.units_box.pack(fill="x", padx=8, pady=6)

        actions = tk.Frame(self, bg="#f4f6f8")
        actions.pack(fill="x", padx=16, pady=4)
        self.btn_run = ttk.Button(actions, text="Сделать отчёты", command=self.start_run)
        self.btn_run.pack(side="left")
        self.btn_out = ttk.Button(actions, text="Открыть готовые", command=self.open_out, state="disabled")
        self.btn_out.pack(side="left", padx=6)
        self.btn_log = ttk.Button(actions, text="Журнал Excel", command=self.open_journal, state="disabled")
        self.btn_log.pack(side="left")
        # ИЗМЕНЕНО: очистить лог + история
        ttk.Button(actions, text="Очистить лог", command=self.clear_log).pack(side="left", padx=6)
        ttk.Button(actions, text="История…", command=self.show_history).pack(side="left")

        # ИЗМЕНЕНО: Progressbar
        prog_fr = tk.Frame(self, bg="#f4f6f8")
        prog_fr.pack(fill="x", padx=16, pady=4)
        self.pbar = ttk.Progressbar(prog_fr, variable=self.progress_var, maximum=100)
        self.pbar.pack(side="left", fill="x", expand=True)
        tk.Label(prog_fr, textvariable=self.progress_text, width=6, bg="#f4f6f8").pack(side="left", padx=6)

        self.status = tk.Label(self, text="Ожидание файла…", font=("Segoe UI", 9), bg="#f4f6f8", anchor="w")
        self.status.pack(fill="x", padx=16)

        log_frame = tk.LabelFrame(self, text="  Ход работы  ", font=("Segoe UI", 10, "bold"), bg="#fff")
        log_frame.pack(fill="both", expand=True, padx=16, pady=(4, 12))
        self.log_box = scrolledtext.ScrolledText(
            log_frame, font=("Consolas", 9), height=14, state="disabled", wrap="word",
            bg="#111827", fg="#e5e7eb",
        )
        self.log_box.pack(fill="both", expand=True, padx=8, pady=8)

    def _hook_drag_drop(self):
        try:
            import windnd  # type: ignore

            def dropped(files):
                if not files:
                    return
                raw = files[0]
                path = raw.decode("utf-8", errors="ignore") if isinstance(raw, bytes) else str(raw)
                self.set_file(Path(path))

            windnd.hook_dropfiles(self, func=dropped)
        except Exception:
            pass

    def _try_autoload(self):
        try:
            from gsm_source import find_daily_file
            p = find_daily_file(ROOT)
            self.set_file(p)
            self.append_log(f"В папке уже есть файл: {p.name}")
        except Exception:
            self.append_log("Нажмите «Выбрать файл…» и укажите ежедневный ГСМ (.xlsx).")

    def set_file(self, path: Path):
        path = Path(path)
        if path.suffix.lower() not in {".xlsx", ".xlsm"}:
            messagebox.showwarning("Файл", "Нужен файл Excel (.xlsx).")
            return
        self.file_path.set(str(path))
        self.status.config(text=f"Выбран: {path.name}")
        self.append_log(f"Файл выбран: {path}")
        self.set_units_text("(техника появится после сборки)")

    def pick_file(self):
        path = filedialog.askopenfilename(
            title="Выберите ежедневный ГСМ",
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")],
            initialdir=str(Path.home() / "Desktop"),
        )
        if path:
            self.set_file(Path(path))

    def set_units_text(self, text: str):
        self.units_box.configure(state="normal")
        self.units_box.delete("1.0", "end")
        self.units_box.insert("end", text)
        self.units_box.configure(state="disabled")

    def show_units(self, units: list):
        if not units:
            self.set_units_text("Единицы не найдены")
            return
        lines = []
        for u in units:
            lines.append(
                f"{u.get('sheet')}: {u.get('plate') or '—'} | "
                f"ост={u.get('start_fuel')} прих={u.get('income')} "
                f"расх={u.get('spend')} кон={u.get('end_fuel')} "
                f"км={u.get('km')} мото={u.get('moto')}"
                + (" | ДЭС" if u.get("is_des") else "")
            )
        self.set_units_text("\n".join(lines))

    def append_log(self, text: str):
        self.log_box.configure(state="normal")
        self.log_box.insert("end", text + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def clear_log(self):
        """ИЗМЕНЕНО: очистка лога."""
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")
        self.append_log("Лог очищен.")

    def set_progress(self, pct: int, msg: str = ""):
        pct = max(0, min(100, int(pct)))
        self.progress_var.set(pct)
        self.progress_text.set(f"{pct}%")
        if msg:
            self.status.config(text=msg)

    def _poll_queue(self):
        try:
            while True:
                item = self.msg_q.get_nowait()
                if isinstance(item, tuple) and item and item[0] == "PROG":
                    self.set_progress(item[1], item[2] if len(item) > 2 else "")
                else:
                    self.append_log(str(item))
        except queue.Empty:
            pass
        self.after(80, self._poll_queue)

    def start_run(self):
        if self.busy:
            return
        src = self.file_path.get().strip()
        if not src:
            messagebox.showinfo("Файл", "Сначала выберите файл ежедневного ГСМ.")
            return
        path = Path(src)
        if not path.exists():
            messagebox.showerror("Файл", f"Файл не найден:\n{path}")
            return

        self.busy = True
        self.done_event.clear()
        self.last_result = None
        self.btn_run.configure(state="disabled")
        self.set_progress(0, "Идёт сборка…")
        self.append_log("")
        self.append_log("=" * 48)
        self.append_log("Старт сборки…")

        def work():
            def on_msg(t):
                self.msg_q.put(t)

            def on_prog(pct, msg=""):
                self.msg_q.put(("PROG", pct, msg))

            log = LogBook(on_message=on_msg)
            try:
                dest = ROOT / path.name
                if path.resolve() != dest.resolve():
                    shutil.copy2(path, dest)
                    on_msg(f"  → Файл скопирован в папку программы: {dest.name}")
                    path_use = dest
                else:
                    path_use = path
            except Exception as e:
                on_msg(f"  ! Копия не создана ({e}), работаю с исходным файлом")
                path_use = path

            self.last_result = run_reports(path_use, log=log, open_results=False, on_progress=on_prog)
            self.done_event.set()

        threading.Thread(target=work, daemon=True).start()
        self.after(200, self._watch_done)

    def _watch_done(self):
        if not self.done_event.is_set():
            self.after(200, self._watch_done)
            return
        self.busy = False
        self.btn_run.configure(state="normal")
        r = self.last_result or {}
        self.show_units(r.get("units") or [])
        self.set_progress(100, "Готово" if r.get("ok") else "Ошибка")

        if r.get("ok"):
            self.status.config(text=f"Готово. Ошибок: {r.get('errors', 0)}, предупреждений: {r.get('warnings', 0)}")
            self.btn_out.configure(state="normal")
            self.btn_log.configure(state="normal")
            self.append_log("Готовые файлы:")
            for k in ("gsm", "skf", "journal"):
                if r.get(k):
                    self.append_log(f"  • {r[k]}")
            messagebox.showinfo(
                "Готово",
                f"Отчёты собраны.\nЕдиниц: {r.get('units_count', 0)}\n"
                f"Ошибок: {r.get('errors', 0)}\nПредупреждений: {r.get('warnings', 0)}",
            )
        else:
            self.status.config(text="Ошибка — откройте журнал")
            self.btn_log.configure(state="normal")
            messagebox.showerror("Ошибка", "Не удалось собрать отчёты. Смотрите журнал Excel.")

    def open_out(self):
        OUT.mkdir(parents=True, exist_ok=True)
        open_path(OUT)

    def open_journal(self):
        if JOURNAL.exists():
            open_path(JOURNAL)
        else:
            messagebox.showinfo("Журнал", "Журнал ещё не создан.")

    def show_history(self):
        """ИЗМЕНЕНО: отдельное окно истории."""
        win = tk.Toplevel(self)
        win.title("История запусков")
        win.geometry("720x400")
        box = scrolledtext.ScrolledText(win, font=("Consolas", 9), wrap="word")
        box.pack(fill="both", expand=True, padx=8, pady=8)
        items = load_history(SVC)
        if not items:
            box.insert("end", "История пуста. После первой сборки записи появятся в history.json.")
        else:
            box.insert("end", f"{'Дата':<12}{'Время':<10}{'Файл':<36}{'Ед.':>5}{'Ок':>4}{'Ош':>4}{'Пр':>4}  Период\n")
            box.insert("end", "-" * 100 + "\n")
            for it in items:
                box.insert(
                    "end",
                    f"{it.get('date',''):<12}{it.get('time',''):<10}{str(it.get('file_name',''))[:34]:<36}"
                    f"{it.get('units_count',0):>5}{'да' if it.get('ok') else 'нет':>4}"
                    f"{it.get('errors',0):>4}{it.get('warnings',0):>4}  {it.get('period','')}\n",
                )
        box.configure(state="disabled")
        ttk.Button(win, text="Закрыть", command=win.destroy).pack(pady=6)


def main():
    App().mainloop()


if __name__ == "__main__":
    main()
