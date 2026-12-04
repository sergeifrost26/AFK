# -*- coding: utf-8 -*-
"""Клик по ячейке — значение сразу в буфере обмена (и, по желанию, вставляется само)."""
import os, sys, csv, json, datetime as dt
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import load_workbook

APP_DIR = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
CFG = os.path.join(APP_DIR, "settings.json")


def fmt(v):
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%d.%m.%Y") if v.time() == dt.time() else v.strftime("%d.%m.%Y %H:%M")
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def read_txt(path, paragraphs):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "cp1251"):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    if paragraphs:
        items = [p.strip() for p in text.split("\n\n") if p.strip()]
    else:
        items = [ln.strip() for ln in text.split("\n") if ln.strip()]
    return [["Текст"]] + [[i] for i in items]


def read_table(path, paragraphs=False):
    if path.lower().endswith(".txt"):
        return read_txt(path, paragraphs)
    if path.lower().endswith(".csv"):
        with open(path, encoding="utf-8-sig", newline="") as f:
            sample = f.read(4096); f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, ";,\t")
            except csv.Error:
                dialect = csv.excel
            return [list(r) for r in csv.reader(f, dialect)]
    ws = load_workbook(path, data_only=True).active
    return [[fmt(c) for c in row] for row in ws.iter_rows(values_only=True)]


def win_noactivate(win, on):
    if sys.platform != "win32":
        return
    import ctypes
    u = ctypes.windll.user32
    win.update_idletasks()
    hwnd = u.GetParent(win.winfo_id()) or win.winfo_id()
    st = u.GetWindowLongW(hwnd, -20)
    st = (st | 0x08000000) if on else (st & ~0x08000000)
    u.SetWindowLongW(hwnd, -20, st)


def send_ctrl_v():
    if sys.platform != "win32":
        return
    import ctypes
    k = ctypes.windll.user32.keybd_event
    k(0x11, 0, 0, 0); k(0x56, 0, 0, 0); k(0x56, 0, 2, 0); k(0x11, 0, 2, 0)


def foreground_other_pid():
    """Активное окно, если оно не принадлежит этой программе (иначе 0)."""
    import ctypes
    from ctypes import wintypes
    u = ctypes.windll.user32
    h = u.GetForegroundWindow()
    if not h:
        return 0
    pid = wintypes.DWORD()
    u.GetWindowThreadProcessId(h, ctypes.byref(pid))
    return 0 if pid.value == os.getpid() else h


def activate(hwnd):
    import ctypes
    u = ctypes.windll.user32
    if u.IsIconic(hwnd):
        u.ShowWindow(hwnd, 9)
    u.SetForegroundWindow(hwnd)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Клик → буфер обмена")
        self.geometry("760x480")
        self.v_auto = tk.BooleanVar(value=False)
        self.v_top = tk.BooleanVar(value=True)
        self.v_para = tk.BooleanVar(value=False)
        self.path = ""

        bar = ttk.Frame(self); bar.pack(fill="x", padx=8, pady=6)
        ttk.Button(bar, text="Открыть файл…", command=self.pick).pack(side="left")
        ttk.Button(bar, text="Обновить", command=lambda: self.load(self.path)).pack(side="left", padx=6)
        ttk.Checkbutton(bar, text="Автовставка (Ctrl+V в активное окно)", variable=self.v_auto,
                        command=self.apply_mode).pack(side="left", padx=10)
        ttk.Checkbutton(bar, text="Поверх всех окон", variable=self.v_top,
                        command=self.apply_mode).pack(side="left")
        ttk.Checkbutton(bar, text="TXT: абзацы (разделены пустой строкой)", variable=self.v_para,
                        command=lambda: self.load(self.path)).pack(side="left", padx=10)

        fr = ttk.Frame(self); fr.pack(fill="both", expand=True, padx=8)
        self.tree = ttk.Treeview(fr, show="headings", selectmode="none")
        ys = ttk.Scrollbar(fr, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(fr, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self.tree.grid(row=0, column=0, sticky="nsew"); ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew"); fr.rowconfigure(0, weight=1); fr.columnconfigure(0, weight=1)
        self.tree.bind("<Button-1>", self.on_click)

        self.info = tk.Label(self, text="Откройте таблицу или txt-файл и кликайте по ячейкам/строкам.", anchor="w",
                             justify="left", wraplength=720, bg="#eef", padx=8, pady=6)
        self.info.pack(fill="x", padx=8, pady=8)
        self.prev = 0
        self.track()
        self.apply_mode()
        try:
            p = json.load(open(CFG, encoding="utf-8")).get("path", "")
            if p and os.path.exists(p):
                self.load(p)
        except Exception:
            pass

    def track(self):
        """Запоминаем последнее чужое активное окно (куда надо вставлять)."""
        if sys.platform == "win32":
            h = foreground_other_pid()
            if h:
                self.prev = h
        self.after(100, self.track)

    def paste_now(self):
        if sys.platform != "win32":
            return
        import ctypes
        if self.prev and ctypes.windll.user32.GetForegroundWindow() != self.prev:
            activate(self.prev)
            self.after(150, send_ctrl_v)
        else:
            self.after(30, send_ctrl_v)

    def apply_mode(self):
        self.attributes("-topmost", self.v_top.get() or self.v_auto.get())
        win_noactivate(self, self.v_auto.get())

    def pick(self):
        p = filedialog.askopenfilename(filetypes=[("Таблицы и текст", "*.xlsx *.xlsm *.csv *.txt"), ("Все", "*.*")])
        if p:
            self.load(p)

    def load(self, path):
        if not path:
            return
        try:
            rows = read_table(path, self.v_para.get())
        except Exception as e:
            return messagebox.showerror("Ошибка", f"Не удалось открыть файл:\n{e}")
        self.path = path
        json.dump({"path": path}, open(CFG, "w", encoding="utf-8"))
        n = max((len(r) for r in rows), default=0)
        rows = [[fmt(c) for c in r] + [""] * (n - len(r)) for r in rows]
        head, body = (rows[0], rows[1:]) if rows else ([], [])
        ids = [f"c{i}" for i in range(n)]
        self.tree.delete(*self.tree.get_children())
        self.tree.configure(columns=ids)
        for i, cid in enumerate(ids):
            w = min(max([len(head[i])] + [len(r[i].split("\n")[0]) for r in body[:200]]) * 8 + 16,
                    900 if n == 1 else 360)
            self.tree.heading(cid, text=head[i]); self.tree.column(cid, width=max(w, 60), stretch=False)
        for r in body:
            self.tree.insert("", "end", values=[c.replace("\n", " ") for c in r])
        self.full = body; self.head = head
        self.info.config(text=f"Загружено: {os.path.basename(path)} — строк {len(body)}, столбцов {n}")

    def on_click(self, e):
        region = self.tree.identify_region(e.x, e.y)
        col = int(self.tree.identify_column(e.x).replace("#", "")) - 1
        if region == "heading":
            text = self.head[col]
        elif region == "cell":
            row = self.tree.index(self.tree.identify_row(e.y))
            text = self.full[row][col]
        else:
            return
        self.clipboard_clear(); self.clipboard_append(text); self.update()
        self.info.config(text="Скопировано: " + (text if text else "(пусто)"))
        if self.v_auto.get():
            self.paste_now()
        return "break"


if __name__ == "__main__":
    App().mainloop()
