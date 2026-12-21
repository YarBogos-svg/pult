# -*- coding: utf-8 -*-
"""Окно пульта. Запускается на Windows без браузера."""

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
import urllib.parse
import urllib.request
from pathlib import Path
from tkinter import messagebox

import pult_alert
import pult_queue
import pult_runtime as runtime

BUNDLE = runtime.bundle_dir()
ROOT = runtime.data_dir()
RESULTS = runtime.results_dir()
ICON = runtime.icon_path()
VERSION_PATH = runtime.version_path()
UPDATE_BASE = runtime.UPDATE_BASE
UPDATE_FILES = runtime.SOURCE_UPDATE_FILES
JOBS = {
    "gng": {
        "label": "G&G",
        "site": "John Deere · gngzap.com",
        "parser": "gng",
        "dir": RESULTS / "gng",
        "file": "gng.xlsx",
    },
    "parts": {
        "label": "PartsAgro",
        "site": "Все бренды · data.partsagro.ru",
        "parser": "parts",
        "dir": RESULTS / "partsagro",
        "file": "partsagro.xlsx",
    },
    "pm": {
        "label": "PartsManager",
        "site": "ALLBEST и PM PRO · partsmanager.ru",
        "parser": "pm",
        "dir": RESULTS / "partsmanager",
        "file": "partsmanager.xlsx",
    },
    "agri": {
        "label": "AgriParts",
        "site": "Поиск по Книга3 · agriparts.su",
        "parser": "agri",
        "dir": RESULTS / "agriparts",
        "file": "agriparts.xlsx",
    },
    "grenar": {
        "label": "Grenar",
        "site": "John Deere · grenar.ru",
        "parser": "grenar",
        "dir": RESULTS / "grenar",
        "file": "grenar.xlsx",
    },
}

BG = "#14160f"
SURFACE = "#1d2116"
RAISED = "#272d1e"
FG = "#eceee4"
MUTED = "#9aa18e"
LINE = "#3a4230"
ACCENT = "#c6e05a"
INK = "#1a2208"

LABELS = {
    "idle": "Ждёт",
    "running": "Идёт",
    "done": "Готово",
    "error": "Ошибка",
    "stopped": "Стоп",
}


class Desk(tk.Tk):
    def __init__(self):
        super().__init__()
        runtime.prepare_user_data()
        self.title("Пульт")
        self.configure(bg=BG)
        self.geometry("1120x760")
        self.minsize(900, 640)
        if ICON.is_file():
            try:
                self.iconbitmap(str(ICON))
            except tk.TclError:
                pass

        self.status = "idle"
        self.rows = 0
        self.proc = None
        self.out_file = None
        self.events = queue.Queue()
        self.limited = {job_id: tk.BooleanVar(value=False) for job_id in JOBS}
        self.pages = {job_id: tk.StringVar(value="10") for job_id in JOBS}
        self.logins = {job_id: tk.StringVar(value=self._saved(f"login_{job_id}.txt")) for job_id in JOBS}
        self.passwords = {job_id: tk.StringVar(value=self._saved(f"password_{job_id}.txt")) for job_id in JOBS}
        for job_id in JOBS:
            self.logins[job_id].trace_add("write", lambda *_args, key=job_id: self._save(f"login_{key}.txt", self.logins[key].get()))
            self.passwords[job_id].trace_add("write", lambda *_args, key=job_id: self._save(f"password_{key}.txt", self.passwords[key].get()))
        self.jobs = {}
        for job_id, spec in JOBS.items():
            self.jobs[job_id] = {
                "status": "idle",
                "proc": None,
                "rows": 0,
                "out": spec["dir"] / spec["file"],
            }
        self.queue = pult_queue.QueueState()
        self.alerter = pult_alert.CaptchaAlerter(root=self)
        self.queue_label = None
        self.queue_btn = None

        self._build()
        self.after(200, self._pump)
        self.after(400, self._ensure_chromium)
        self.after(1200, self._check_update)
        self.protocol("WM_DELETE_WINDOW", self._close)

    def _latest_sha(self):
        request = urllib.request.Request(
            "https://github.com/YarBogos-svg/pult.git/info/refs?service=git-upload-pack",
            headers={"User-Agent": "pult"},
        )
        with urllib.request.urlopen(request, timeout=15) as response:
            text = response.read().decode("utf-8", "replace")
        for line in text.splitlines():
            if "refs/heads/main" in line:
                token = line.split()[0]
                return token[-40:]
        raise RuntimeError("не нашёл свежий коммит")

    def _fetch(self, path, sha):
        quoted = urllib.parse.quote(path, safe="/")
        url = f"https://raw.githubusercontent.com/YarBogos-svg/pult/{sha}/{quoted}"
        request = urllib.request.Request(url, headers={"User-Agent": "pult"})
        with urllib.request.urlopen(request, timeout=20) as response:
            return response.read()

    def _local_version(self):
        return runtime.local_version()

    def _check_update(self):
        if self._running_count():
            self._append("Сначала останови сбор, потом обновление.")
            return
        self.update_btn.configure(text="Проверяю…")
        threading.Thread(target=self._update_worker, daemon=True).start()

    def _update_worker(self):
        if runtime.is_frozen():
            self._update_frozen()
            return
        try:
            sha = self._latest_sha()
            remote = self._fetch("version.txt", sha).decode("utf-8").strip()
        except Exception as error:
            text = str(error)
            if "rate limit" in text or "403" in text:
                text = "GitHub временно ограничил запросы. Подожди минуту и нажми «Обновить» ещё раз."
            self.events.put(("log", f"Обновление недоступно: {text}"))
            self.events.put(("update_idle", ""))
            return
        if not remote or not runtime.is_newer_version(remote, self._local_version()):
            self.events.put(("log", "Обновлений нет"))
            self.events.put(("update_idle", ""))
            return
        try:
            for name in UPDATE_FILES:
                data = self._fetch(f"windows-pult/{name}", sha)
                target = BUNDLE / name
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(data)
            (BUNDLE / "version.txt").write_text(remote + "\n", encoding="utf-8")
        except Exception as error:
            self.events.put(("log", f"Не удалось обновиться: {error}"))
            self.events.put(("update_idle", ""))
            return
        self.events.put(("restart", remote))

    def _update_frozen(self):
        try:
            release = runtime.latest_release()
        except Exception as error:
            text = str(error)
            if "rate limit" in text or "403" in text:
                text = "GitHub временно ограничил запросы. Подожди минуту и нажми «Обновить» ещё раз."
            self.events.put(("log", f"Обновление недоступно: {text}"))
            self.events.put(("update_idle", ""))
            return
        remote = release.get("version") or ""
        if not remote or not runtime.is_newer_version(remote, self._local_version()):
            self.events.put(("log", "Обновлений нет"))
            self.events.put(("update_idle", ""))
            return
        zip_url = release.get("zip_url") or ""
        if not zip_url:
            self.events.put(("log", f"Вышла версия {remote}. Скачай её со страницы релизов: {release.get('html_url')}"))
            self.events.put(("update_idle", ""))
            return
        try:
            zip_path = runtime.data_dir() / "updates" / f"Pult-{remote}.zip"
            self.events.put(("log", f"Скачиваю обновление {remote}…"))
            runtime.download_file(zip_url, zip_path)
        except Exception as error:
            self.events.put(("log", f"Не удалось скачать обновление: {error}"))
            self.events.put(("update_idle", ""))
            return
        self.events.put(("restart_frozen", remote, str(zip_path)))

    def _restart(self):
        subprocess.Popen(runtime.relaunch_command(), cwd=str(runtime.install_dir()))
        self.destroy()

    def _restart_frozen(self, zip_path):
        try:
            runtime.launch_frozen_update(Path(zip_path))
        except Exception as error:
            runtime.write_log(f"Не удалось поставить обновление: {error}")
            self._append(f"ОШИБКА Не удалось поставить обновление: {error}")
            self.update_btn.configure(text="Обновить")
            return
        self.destroy()

    def _ensure_chromium(self):
        threading.Thread(target=self._chromium_worker, daemon=True).start()

    def _chromium_worker(self):
        try:
            if runtime.chromium_installed():
                self.events.put(("log", f"Chromium готов: {runtime.chromium_executable()}"))
                return
            stale = runtime.stale_chromium_executable()
            required = runtime.required_chromium_executable()
            if stale is not None:
                self.events.put(("log", f"Найден Chromium другой версии: {stale}"))
            if required is not None:
                self.events.put(("log", f"Нужный Chromium не найден: {required}. Скачиваю браузер для парсеров, это может занять несколько минут."))
            else:
                self.events.put(("log", "Chromium не найден. Скачиваю браузер для парсеров, это может занять несколько минут."))
            runtime.install_chromium(log=lambda message: self.events.put(("log", message)))
            self.events.put(("log", "Chromium установлен."))
        except Exception as error:
            runtime.write_log(f"Chromium: {error}")
            self.events.put(("log", f"ОШИБКА Chromium: {error}. Парсеры не запустятся, пока браузер не установится. Нажми «Обновить» позже или проверь интернет."))

    def _saved(self, name):
        path = ROOT / name
        if path.is_file():
            return path.read_text(encoding="utf-8").strip()
        if name == "login_gng.txt" and (ROOT / "login.txt").is_file():
            return (ROOT / "login.txt").read_text(encoding="utf-8").strip()
        legacy = BUNDLE / name
        if runtime.is_frozen() and legacy.is_file():
            return legacy.read_text(encoding="utf-8").strip()
        return ""

    def _save(self, name, value):
        try:
            ROOT.mkdir(parents=True, exist_ok=True)
            (ROOT / name).write_text(value.strip(), encoding="utf-8")
        except OSError as error:
            runtime.write_log(f"Не удалось сохранить {name}: {error}")

    def _build(self):
        shell = tk.Frame(self, bg=BG)
        shell.pack(fill="both", expand=True, padx=18, pady=16)

        header = tk.Frame(shell, bg=BG)
        header.pack(fill="x")
        tk.Label(header, text="ЛИЧНЫЙ ПУЛЬТ", bg=BG, fg=MUTED, font=("Segoe UI", 9)).pack(anchor="w")
        title_row = tk.Frame(header, bg=BG)
        title_row.pack(fill="x")
        tk.Label(title_row, text="Парсеры", bg=BG, fg=FG, font=("Segoe UI", 22, "bold")).pack(side="left")
        self.count = tk.Label(title_row, text="в работе 0", bg=SURFACE, fg=MUTED, font=("Segoe UI", 9), padx=10, pady=4)
        self.count.pack(side="right")
        self.update_btn = tk.Button(
            title_row,
            text="Обновить",
            command=self._check_update,
            bg=SURFACE,
            fg=FG,
            relief="flat",
            font=("Segoe UI", 9),
        )
        self.update_btn.pack(side="right", padx=(0, 8))
        tk.Button(
            title_row,
            text="Папка данных",
            command=self._open_data,
            bg=SURFACE,
            fg=FG,
            relief="flat",
            font=("Segoe UI", 9),
        ).pack(side="right", padx=(0, 8))
        self.queue_btn = tk.Button(
            title_row,
            text="Запустить все по очереди",
            command=self._start_queue,
            bg=ACCENT,
            fg=INK,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
        )
        self.queue_btn.pack(side="right", padx=(0, 8))
        self.queue_stop_btn = tk.Button(
            title_row,
            text="Стоп очередь",
            command=self._stop_queue,
            bg=SURFACE,
            fg=FG,
            relief="flat",
            font=("Segoe UI", 9),
        )
        self.queue_stop_btn.pack(side="right", padx=(0, 8))
        tk.Label(
            header,
            text="Окно программы на этом компьютере. Браузер не нужен.",
            bg=BG,
            fg=MUTED,
            font=("Segoe UI", 10),
        ).pack(anchor="w", pady=(4, 0))
        self.queue_label = tk.Label(header, text="", bg=BG, fg=ACCENT, font=("Segoe UI", 10, "bold"))
        self.queue_label.pack(anchor="w", pady=(4, 0))

        body = tk.Frame(shell, bg=BG)
        body.pack(fill="both", expand=True, pady=(16, 0))
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)

        side = tk.Frame(body, bg=BG, width=320)
        side.grid(row=0, column=0, sticky="ns", padx=(0, 14))
        side.grid_propagate(False)
        side.rowconfigure(0, weight=1)
        side.columnconfigure(0, weight=1)

        canvas = tk.Canvas(side, bg=SURFACE, highlightthickness=1, highlightbackground=LINE, bd=0)
        scroll = tk.Scrollbar(side, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        card = tk.Frame(canvas, bg=SURFACE, padx=14, pady=14)
        card_window = canvas.create_window((0, 0), window=card, anchor="nw")

        def _fit(event):
            canvas.itemconfigure(card_window, width=event.width)
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _grow(_event):
            canvas.configure(scrollregion=canvas.bbox("all"))

        canvas.bind("<Configure>", _fit)
        card.bind("<Configure>", _grow)
        canvas.bind_all("<MouseWheel>", lambda event: canvas.yview_scroll(int(-event.delta / 120), "units"))

        self.badges = {}
        self.actions = {}
        self.row_labels = {}
        self.file_btns = {}
        self.pause_btns = {}
        self.resume_btns = {}
        self.limit_boxes = {}
        self.all_btns = {}
        self.limit_btns = {}
        tk.Label(card, text="Парсеры", bg=SURFACE, fg=MUTED, font=("Segoe UI", 9)).pack(anchor="w", pady=(0, 8))
        for job_id, spec in JOBS.items():
            block = tk.Frame(card, bg=RAISED, padx=10, pady=10)
            block.pack(fill="x", pady=(0, 8))
            top = tk.Frame(block, bg=RAISED)
            top.pack(fill="x")
            tk.Label(top, text=spec["label"], bg=RAISED, fg=FG, font=("Segoe UI", 14, "bold")).pack(side="left")
            badge = tk.Label(top, text="Ждёт", bg=SURFACE, fg=FG, font=("Segoe UI", 9), padx=8, pady=2)
            badge.pack(side="right")
            self.badges[job_id] = badge
            tk.Label(block, text=spec["site"], bg=RAISED, fg=MUTED, font=("Segoe UI", 9)).pack(anchor="w", pady=(2, 8))
            action = tk.Button(block, text=spec["label"], command=lambda key=job_id: self._toggle(key), font=("Segoe UI", 11, "bold"))
            action.pack(fill="x", ipady=6)
            self.actions[job_id] = action
            meta = tk.Frame(block, bg=RAISED)
            meta.pack(fill="x", pady=(6, 0))
            rows = tk.Label(meta, text="0 строк", bg=RAISED, fg=MUTED, font=("Consolas", 10))
            rows.pack(side="left")
            self.row_labels[job_id] = rows
            file_btn = tk.Button(
                meta, text="файла нет", command=lambda key=job_id: self._open_job(key), bg=RAISED, fg=MUTED, relief="flat", font=("Segoe UI", 10)
            )
            file_btn.pack(side="right")
            self.file_btns[job_id] = file_btn
            self._field(block, self.logins[job_id], "Логин", bg=RAISED)
            self._field(block, self.passwords[job_id], "Пароль", show="•", bg=RAISED)
            modes = tk.Frame(block, bg=RAISED)
            modes.pack(fill="x", pady=(8, 0))
            all_btn = tk.Button(modes, text="Весь", command=lambda key=job_id: self._mode(key, False))
            limit_btn = tk.Button(modes, text="Лимит", command=lambda key=job_id: self._mode(key, True))
            all_btn.pack(side="left", expand=True, fill="x", padx=(0, 4))
            limit_btn.pack(side="left", expand=True, fill="x")
            self.all_btns[job_id] = all_btn
            self.limit_btns[job_id] = limit_btn
            limit_box = tk.Frame(block, bg=RAISED)
            entry = tk.Entry(limit_box, textvariable=self.pages[job_id], bg=BG, fg=FG, insertbackground=FG, relief="flat", font=("Consolas", 12))
            entry.pack(fill="x", ipady=5, pady=(6, 0))
            self._clipboard(entry)
            self.limit_boxes[job_id] = limit_box
            controls = tk.Frame(block, bg=RAISED)
            controls.pack(fill="x", pady=(8, 0))
            pause = tk.Button(controls, text="Пауза", command=lambda key=job_id: self._pause(key), bg=RAISED, fg=FG, relief="flat", font=("Segoe UI", 10, "bold"))
            resume = tk.Button(controls, text="Продолжить", command=lambda key=job_id: self._resume(key), bg=ACCENT, fg=INK, relief="flat", font=("Segoe UI", 10, "bold"))
            pause.pack(side="left", expand=True, fill="x", padx=(0, 4), ipady=4)
            resume.pack(side="left", expand=True, fill="x", ipady=4)
            self.pause_btns[job_id] = pause
            self.resume_btns[job_id] = resume

        self.error = tk.Label(card, text="", bg=SURFACE, fg=FG, font=("Segoe UI", 9), wraplength=280, justify="left")
        self.error.pack(anchor="w", pady=(8, 0))

        log_wrap = tk.Frame(body, bg=BG, highlightbackground=LINE, highlightthickness=1)
        log_wrap.grid(row=0, column=1, sticky="nsew")
        bar = tk.Frame(log_wrap, bg=BG)
        bar.pack(fill="x")
        self.log_tabs = {}
        self.logs = {}
        self.log_cells = {}
        tabs = tk.Frame(bar, bg=BG)
        tabs.pack(side="left", padx=8, pady=8)
        self.overview_tab = tk.Button(
            tabs,
            text="Общий вид",
            command=lambda: self._show_log("all"),
            relief="flat",
            font=("Segoe UI", 11, "bold"),
            padx=14,
            pady=6,
        )
        self.overview_tab.pack(side="left", padx=(0, 6))
        for job_id, spec in JOBS.items():
            tab = tk.Button(
                tabs,
                text=spec["label"],
                command=lambda key=job_id: self._show_log(key),
                relief="flat",
                font=("Segoe UI", 11, "bold"),
                padx=14,
                pady=6,
            )
            tab.pack(side="left", padx=(0, 6))
            self.log_tabs[job_id] = tab
        tk.Button(
            bar,
            text="Лог ошибок",
            command=self._open_log,
            bg=BG,
            fg=FG,
            relief="flat",
            font=("Segoe UI", 10),
        ).pack(side="right", padx=12, pady=8)
        self.log_host = tk.Frame(log_wrap, bg=BG)
        self.log_host.pack(fill="both", expand=True)
        self.log_host.columnconfigure(0, weight=1)
        self.log_host.columnconfigure(1, weight=1)
        self.log_host.rowconfigure(0, weight=1)
        self.log_host.rowconfigure(1, weight=1)
        for job_id, spec in JOBS.items():
            cell = tk.Frame(self.log_host, bg=BG, highlightbackground=LINE, highlightthickness=1)
            tk.Label(cell, text=spec["label"], bg=BG, fg=FG, font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=10, pady=(6, 0))
            log = tk.Text(
                cell, bg=BG, fg=MUTED, insertbackground=FG, relief="flat", font=("Consolas", 9), wrap="word", padx=10, pady=6
            )
            log.tag_configure("err", foreground="#ffb4a2")
            log.tag_configure("pause", foreground="#c6e05a")
            log.insert("1.0", f"Журнал {spec['label']}. Запусти его — здесь будут только его строки.")
            log.configure(state="disabled")
            log.pack(fill="both", expand=True)
            self.logs[job_id] = log
            self.log_cells[job_id] = cell
        self.active_log = "all"
        self._show_log("all")
        self._paint_mode()

    def _field(self, parent, variable, caption, show=None, bg=SURFACE):
        tk.Label(parent, text=caption, bg=bg, fg=MUTED, font=("Segoe UI", 9)).pack(anchor="w", pady=(8, 0))
        entry = tk.Entry(
            parent, textvariable=variable, bg=BG, fg=FG, insertbackground=FG, relief="flat", font=("Segoe UI", 11), show=show
        )
        entry.pack(fill="x", ipady=7)
        self._clipboard(entry)
        return entry

    def _clipboard(self, entry):
        def paste(_event=None):
            try:
                text = entry.clipboard_get()
            except tk.TclError:
                return "break"
            try:
                entry.delete("sel.first", "sel.last")
            except tk.TclError:
                pass
            entry.insert("insert", text)
            return "break"

        def copy(_event=None):
            try:
                text = entry.selection_get()
            except tk.TclError:
                return "break"
            entry.clipboard_clear()
            entry.clipboard_append(text)
            return "break"

        def cut(_event=None):
            copy()
            try:
                entry.delete("sel.first", "sel.last")
            except tk.TclError:
                pass
            return "break"

        def select_all(_event=None):
            entry.select_range(0, "end")
            entry.icursor("end")
            return "break"

        def on_ctrl(event):
            action = {86: paste, 67: copy, 88: cut, 65: select_all}.get(event.keycode)
            if action:
                return action()
            return None

        entry.bind("<Control-Key>", on_ctrl)
        entry.bind("<Shift-Insert>", paste)
        menu = tk.Menu(entry, tearoff=0, bg=SURFACE, fg=FG, activebackground=ACCENT, activeforeground=INK)
        menu.add_command(label="Вставить", command=paste)
        menu.add_command(label="Копировать", command=copy)
        menu.add_command(label="Вырезать", command=cut)
        menu.add_separator()
        menu.add_command(label="Выделить всё", command=select_all)

        def popup(event):
            entry.focus_set()
            menu.tk_popup(event.x_root, event.y_root)
            return "break"

        entry.bind("<Button-3>", popup)

    def _style_button(self, button, primary):
        if primary:
            button.configure(bg=ACCENT, fg=INK, activebackground=ACCENT, activeforeground=INK, relief="flat", bd=0)
        else:
            button.configure(bg=BG, fg=MUTED, activebackground=RAISED, activeforeground=FG, relief="flat", bd=0, highlightbackground=LINE, highlightthickness=1)

    def _mode(self, job_id, limited):
        self.limited[job_id].set(limited)
        self._paint_mode()

    def _paint_mode(self):
        for job_id, spec in JOBS.items():
            self._style_button(self.all_btns[job_id], not self.limited[job_id].get())
            self._style_button(self.limit_btns[job_id], self.limited[job_id].get())
            if self.limited[job_id].get():
                if not self.limit_boxes[job_id].winfo_ismapped():
                    self.limit_boxes[job_id].pack(fill="x", before=self.pause_btns[job_id].master)
            else:
                self.limit_boxes[job_id].pack_forget()
            running = self.jobs[job_id]["status"] == "running"
            button = self.actions[job_id]
            if running:
                button.configure(text="Остановить", bg=RAISED, fg=FG, activebackground=RAISED, activeforeground=FG, relief="flat")
            else:
                button.configure(text=spec["label"], bg=ACCENT, fg=INK, activebackground=ACCENT, activeforeground=INK, relief="flat")

    def _running_count(self):
        return sum(1 for job in self.jobs.values() if job["status"] == "running")

    def _set_status(self, job_id, status):
        job = self.jobs[job_id]
        job["status"] = status
        self.badges[job_id].configure(text=LABELS.get(status, status))
        self.count.configure(text=f"в работе {self._running_count()}")
        if self._running_count() == 0:
            self.error.configure(text="")
        self._paint_mode()

    def _show_log(self, job_id):
        self.active_log = job_id
        for cell in self.log_cells.values():
            cell.pack_forget()
            cell.grid_forget()
        if job_id == "all":
            for index, key in enumerate(JOBS):
                self.log_cells[key].grid(row=index // 2, column=index % 2, sticky="nsew", padx=4, pady=4)
        else:
            self.log_cells[job_id].pack(fill="both", expand=True)
        self.overview_tab.configure(
            bg=ACCENT if job_id == "all" else RAISED,
            fg=INK if job_id == "all" else FG,
            activebackground=ACCENT if job_id == "all" else RAISED,
            activeforeground=INK if job_id == "all" else FG,
        )
        for key, tab in self.log_tabs.items():
            active = key == job_id
            tab.configure(
                bg=ACCENT if active else RAISED,
                fg=INK if active else FG,
                activebackground=ACCENT if active else RAISED,
                activeforeground=INK if active else FG,
            )

    def _append(self, line, job_id=None):
        targets = [job_id] if job_id else list(self.logs)
        for target in targets:
            log = self.logs[target]
            log.configure(state="normal")
            current = log.get("1.0", "end").strip()
            if current.startswith("Журнал "):
                log.delete("1.0", "end")
            tag = ""
            if line.startswith("ОШИБКА") or line.startswith("Код выхода"):
                tag = "err"
            elif line.startswith("ПАУЗА") or pult_alert.is_captcha_line(line):
                tag = "pause"
            log.insert("end", line + "\n", tag)
            log.see("end")
            log.configure(state="disabled")
        if pult_alert.is_captcha_line(line):
            self.alerter.notify(line)
            label = JOBS[job_id]["label"] if job_id else "Парсер"
            self.error.configure(text=f"{label}: нужно пройти капчу. Реши её в браузере и нажми «Продолжить».", fg=ACCENT)
            if self.queue_label is not None:
                self.queue_label.configure(text=(self.queue.status_text({key: spec["label"] for key, spec in JOBS.items()}) + " · капча").strip(" ·"))
        elif (line.startswith("ПАУЗА") or pult_alert.is_captcha_line(line)) and job_id:
            self.resume_btns[job_id].configure(bg=ACCENT, fg=INK)
            self.error.configure(text=f"{JOBS[job_id]['label']}: пауза. Нажми «Продолжить» у него.", fg=ACCENT)
        if (line.startswith("ПАУЗА") or pult_alert.is_captcha_line(line)) and job_id:
            self.resume_btns[job_id].configure(bg=ACCENT, fg=INK)
        elif line.startswith("Продолжаю") and job_id:
            self.resume_btns[job_id].configure(bg=RAISED, fg=FG)
            self.error.configure(text="")
        if line.startswith("ОШИБКА") or line.startswith("Код выхода"):
            self.error.configure(text=line, fg="#ffb4a2")
        if job_id and line.startswith("ROWS "):
            tail = line.split()[-1]
            if tail.isdigit():
                self.jobs[job_id]["rows"] = int(tail)
                self.row_labels[job_id].configure(text=f"{tail} строк")
        if job_id and self.jobs[job_id]["out"].is_file():
            self.file_btns[job_id].configure(text="Открыть Excel", fg=FG)

    def _pause(self, job_id):
        job = self.jobs[job_id]
        if job["status"] != "running":
            return
        folder = JOBS[job_id]["dir"]
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "pause.flag").write_text("1", encoding="utf-8")
        self._append("Пауза запрошена. Дождусь конца текущего шага.", job_id)

    def _resume(self, job_id):
        folder = JOBS[job_id]["dir"]
        folder.mkdir(parents=True, exist_ok=True)
        (folder / "continue.flag").write_text("1", encoding="utf-8")
        self.resume_btns[job_id].configure(bg=RAISED, fg=FG)
        self.error.configure(text="")
        self._append("Сигнал «Продолжить» отправлен", job_id)

    def _labels(self):
        return {key: spec["label"] for key, spec in JOBS.items()}

    def _refresh_queue_label(self):
        if self.queue_label is None:
            return
        self.queue_label.configure(text=self.queue.status_text(self._labels()))

    def _preflight(self, job_id) -> str | None:
        if job_id == "agri":
            articles = runtime.articles_path()
            if not articles.is_file():
                return "нет articles.xlsx"
        try:
            runtime.resolve_parser(JOBS[job_id]["parser"])
        except ValueError:
            return "парсер не найден"
        if self.limited[job_id].get():
            try:
                pages = int(self.pages[job_id].get())
            except ValueError:
                return "лимит не число"
            if pages < 1 or pages > 5000:
                return "лимит вне диапазона"
        return None

    def _start_queue(self):
        if self.queue.active or self._running_count():
            self.error.configure(text="Сначала останови текущий сбор.")
            return
        self.error.configure(text="")
        first = self.queue.start()
        self._append("Запускаю все парсеры по очереди.")
        self._advance_queue(first)

    def _advance_queue(self, job_id):
        while job_id:
            reason = self._preflight(job_id)
            if reason:
                self._append(f"{JOBS[job_id]['label']}: пропущен ({reason})", job_id)
                job_id = self.queue.skip(job_id)
                continue
            self._refresh_queue_label()
            started = self._start(job_id)
            if not started:
                self._append(f"{JOBS[job_id]['label']}: не запустился", job_id)
                job_id = self.queue.skip(job_id, pult_queue.RESULT_ERROR)
                continue
            return
        self._finish_queue()

    def _finish_queue(self):
        self._refresh_queue_label()
        for line in self.queue.summary_lines(self._labels()):
            self._append(line)
        if self.queue_label is not None:
            self.queue_label.configure(text="Очередь завершена")

    def _stop_queue(self):
        if not self.queue.active and not self._running_count():
            return
        current = self.queue.current
        self.queue.cancel()
        if current and self.jobs[current]["status"] == "running":
            self._stop(current)
        for line in self.queue.summary_lines(self._labels()):
            self._append(line)
        if self.queue_label is not None:
            self.queue_label.configure(text="Очередь остановлена")

    def _toggle(self, job_id):
        self.error.configure(text="")
        if self.queue.active:
            if self.jobs[job_id]["status"] == "running":
                self._stop_queue()
            else:
                self.error.configure(text="Сейчас идёт очередь. Нажми «Стоп очередь», если нужно прервать.")
            return
        if self.jobs[job_id]["status"] == "running":
            self._stop(job_id)
        else:
            self._start(job_id)

    def _start(self, job_id):
        spec = JOBS[job_id]
        try:
            runtime.resolve_parser(spec["parser"])
        except ValueError:
            self.error.configure(text=f"Не найден парсер {spec['label']}.")
            return False
        pages = 0
        if self.limited[job_id].get():
            try:
                pages = int(self.pages[job_id].get())
            except ValueError:
                self.error.configure(text="Лимит — целое число.")
                return False
            if pages < 1 or pages > 5000:
                self.error.configure(text="Лимит — от 1 до 5000.")
                return False
        login = self.logins[job_id].get().strip()
        self._save(f"login_{job_id}.txt", login)
        spec["dir"].mkdir(parents=True, exist_ok=True)
        out_file = spec["dir"] / spec["file"]
        self.jobs[job_id]["out"] = out_file
        env = runtime.child_env(
            {
                "PULT_LOGIN": login,
                "PULT_PASSWORD": self.passwords[job_id].get(),
                "GNG_LOGIN": self.logins["gng"].get().strip(),
                "GNG_PASSWORD": self.passwords["gng"].get(),
                "PARTS_LOGIN": self.logins["parts"].get().strip(),
                "PARTS_PASSWORD": self.passwords["parts"].get(),
            }
        )
        flags = subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0
        command = runtime.parser_command(spec["parser"], pages, out_file, show=True)
        try:
            proc = subprocess.Popen(
                command,
                cwd=str(ROOT),
                env=env,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                creationflags=flags,
            )
        except OSError as error:
            self.error.configure(text=str(error))
            runtime.write_log(f"Не удалось запустить {spec['label']}: {error}")
            return False
        self.jobs[job_id]["proc"] = proc
        self.jobs[job_id]["rows"] = 0
        self.row_labels[job_id].configure(text="0 строк")
        self.file_btns[job_id].configure(text="файла нет", fg=MUTED)
        self._set_status(job_id, "running")
        limit_text = f"лимит {pages}" if pages else "весь каталог"
        self._append(f"Старт, {limit_text}", job_id)
        threading.Thread(target=self._read, args=(job_id, proc), daemon=True).start()
        return True

    def _read(self, job_id, proc):
        stream = proc.stdout
        if stream is not None:
            for raw in iter(stream.readline, b""):
                self.events.put(("log", job_id, raw.decode("utf-8", "replace").rstrip()))
            stream.close()
        self.events.put(("exit", job_id, proc.wait()))

    def _stop(self, job_id):
        proc = self.jobs[job_id]["proc"]
        if proc is None:
            return
        self._append("Останавливаю", job_id)
        if os.name == "nt":
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(proc.pid)], capture_output=True)
        else:
            proc.terminate()
        self._set_status(job_id, "stopped")

    def _pump(self):
        while True:
            try:
                event = self.events.get_nowait()
            except queue.Empty:
                break
            kind = event[0]
            if kind == "log":
                if len(event) == 3:
                    _, job_id, payload = event
                else:
                    job_id, payload = None, event[1]
                if payload:
                    self._append(payload, job_id)
            elif kind == "update_idle":
                self.update_btn.configure(text="Обновить")
            elif kind == "restart":
                self._append(f"Обновление {event[1]} установлено. Перезапускаю.")
                self.after(700, self._restart)
            elif kind == "restart_frozen":
                self._append(f"Обновление {event[1]} скачано. Перезапускаю и ставлю новую сборку.")
                self.after(700, lambda path=event[2]: self._restart_frozen(path))
            elif kind == "exit":
                _, job_id, code = event
                if self.jobs[job_id]["status"] == "running":
                    self.jobs[job_id]["proc"] = None
                    self._set_status(job_id, "done" if code == 0 else "error")
                    self._append("Готово" if code == 0 else f"Код выхода {code}", job_id)
                if self.jobs[job_id]["out"].is_file():
                    self.file_btns[job_id].configure(text="Открыть Excel", fg=FG)
                if self.queue.active and self.queue.current == job_id:
                    nxt = self.queue.finish_current(job_id, code)
                    self.after(400, lambda next_job=nxt: self._advance_queue(next_job))
        self.after(200, self._pump)

    def _open_log(self):
        keys = list(JOBS) if self.active_log == "all" else [self.active_log]
        for key in keys:
            spec = JOBS[key]
            path = spec["dir"] / spec["file"].replace(".xlsx", ".log")
            if path.is_file():
                self._open_path(path)
                return
        crash = runtime.crash_log_path()
        if crash.is_file():
            self._open_path(crash)
            return
        app_log = runtime.app_log_path()
        if app_log.is_file():
            self._open_path(app_log)
            return
        self.error.configure(text="Лога ещё нет — он появится после запуска.")

    def _open_job(self, job_id):
        path = self.jobs[job_id]["out"]
        if path.is_file():
            self._open_path(path)

    def _open_data(self):
        ROOT.mkdir(parents=True, exist_ok=True)
        self._open_path(ROOT)

    def _open_path(self, path):
        if os.name == "nt":
            os.startfile(path)  # noqa: S606 — открыть свой файл
        else:
            subprocess.Popen(["xdg-open", str(path)])

    def _close(self):
        if self._running_count():
            if not messagebox.askokcancel("Пульт", "Сбор ещё идёт. Закрыть и остановить?"):
                return
            if self.queue.active:
                self._stop_queue()
            for job_id, job in list(self.jobs.items()):
                if job["status"] == "running":
                    self._stop(job_id)
        self.destroy()


if __name__ == "__main__":
    from pult_app import main

    raise SystemExit(main())
