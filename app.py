"""Генератор актов освидетельствования скрытых работ (Windows, tkinter)."""
import json
import os
import re
import shutil
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import ttk, filedialog, messagebox, simpledialog, font as tkfont

from certs import load_registry, scan_folder, merge_certificates
from generator import base_dir, generate
from learn import (Knowledge, act_num, import_folder, key_no, location_part, normalize_project,
                   split_materials, stage_of, work_part)

APP_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).parent
# Данные — в скрытой папке .data рядом с программой: не видно, переносится вместе с .exe
DATA_DIR = APP_DIR / ".data"
DATA_DIR.mkdir(parents=True, exist_ok=True)
if os.name == "nt":
    import ctypes
    ctypes.windll.kernel32.SetFileAttributesW(str(DATA_DIR), 0x2)   # FILE_ATTRIBUTE_HIDDEN
MAT_FILE = DATA_DIR / "materials.json"
SIGN_FILE = DATA_DIR / "signers.json"
LAST_FILE = DATA_DIR / "last_project.json"
SETTINGS_FILE = DATA_DIR / "settings.json"       # папка базы актов и прочие настройки
PROJ_FILE = DATA_DIR / "project.json"
CERT_FILE = DATA_DIR / "certs.json"              # реестр сертификатов из подключённой папки            # проект: помещения, листы альбомов, этапы
KNOW_FILE = DATA_DIR / "knowledge.json"          # акты, которые программа изучила у пользователя

# файлы прежних версий, лежавшие рядом с программой, переносятся в .data
for _f in (MAT_FILE, SIGN_FILE, LAST_FILE, KNOW_FILE, PROJ_FILE, CERT_FILE):
    _old = APP_DIR / _f.name
    if _old.exists() and not _f.exists():
        try:
            shutil.move(str(_old), str(_f))
        except OSError:
            pass

ROLES = ["Заказчика", "Подрядчика", "Технического надзора", "Авторского надзора",
         "Генподрядной организации", "Субподрядчика"]

# Палитра «Ivory»: тёплая бумага, чернила и золото-шампань
BG, CARD, FIELD, LINE, SOFT = "#F4EFE6", "#FBF9F5", "#FFFFFF", "#E4DDD0", "#F1EADD"
TEXT, MUTED, ACCENT, ACCENT_D = "#1B1813", "#8A8277", "#9A7B44", "#7E6334"
SAVED = "#44705B"
DONE_BG = "#E4EEE2"               # ячейка сводной: акт есть
NEED_BG = "#FBEFD9"               # по проекту нужен, акта ещё нет                 # изумрудный из палитры Altyn
INK_ON, CHAMPAGNE, HOVER = "#F6F2EA", "#C8A86B", "#EFE3CB"
PAPER_TOP, PAPER_BOTTOM = "#F6F2EA", "#EDE6DA"
SERIF = "Georgia"


def spaced(text):
    """Подпись в стиле «микролейбла»: заглавные с разрядкой."""
    return "\u200a".join(text.upper())

DEFAULT = {
    "room": "", "act_no": "", "works": "", "loc": "", "docs": "", "materials_text": "", "certs": [],
    "start": "", "end": "", "next_works": "",
    "reps": [],
}

DEFAULT_SIGNERS = [
    {"role": "Заказчика", "org": "", "position": "", "name": ""},
    {"role": "подрядчика", "org": "", "position": "", "name": ""},
    {"role": "технического надзора", "org": "", "position": "", "name": ""},
    {"role": "авторского надзора", "org": "", "position": "", "name": ""},
]


def rep_label(r):
    label = f'{r["role"].capitalize()}: {r["name"]}'
    return label + (f' — {r["org"]}' if r["org"] else "")


def load_json(path, default):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception:
        return default


def save_json(path, obj):
    Path(path).write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def fmt_date(v):
    """Только цифры -> ДД.ММ.ГГГГ."""
    d = re.sub(r"\D", "", v)[:8]
    return ".".join(x for x in (d[:2], d[2:4], d[4:]) if x)


def date_entry(parent, var, **kw):
    """Поле даты: вводятся только цифры, точки расставляются сами, курсор не прыгает."""
    def fix():
        raw = var.get()
        new = fmt_date(raw)
        if new == raw:
            return
        n = len(re.sub(r"\D", "", raw[:e.index("insert")]))     # цифр слева от курсора
        var.set(new)
        pos, seen = 0, 0
        while pos < len(new) and seen < n:
            seen += new[pos].isdigit()
            pos += 1
        e.icursor(pos)

    e = ttk.Entry(parent, textvariable=var, **kw)
    var.trace_add("write", lambda *_: e.after_idle(fix))
    var.set(fmt_date(var.get()))
    return e


def cap(s):
    """Первая буква — заглавная."""
    s = s.strip()
    return s[:1].upper() + s[1:]


def auto_cap(t):
    """Text: первая буква автоматически заглавная."""
    def on_key(_):
        ch = t.get("1.0")
        if ch.islower():
            t.delete("1.0")
            t.insert("1.0", ch.upper())
    t.bind("<KeyRelease>", on_key, add="+")


def install_clipboard(root):
    """Ctrl+C/V/X/A работают и при русской раскладке, плюс меню по правой кнопке."""
    codes = {67: "<<Copy>>", 86: "<<Paste>>", 88: "<<Cut>>"}      # коды клавиш Windows

    def select_all(w):
        if isinstance(w, tk.Text):
            w.tag_add("sel", "1.0", "end-1c")
        elif hasattr(w, "select_range"):
            w.select_range(0, "end")
            w.icursor("end")

    def on_ctrl(e):
        if e.keysym.lower() in ("c", "v", "x", "a"):       # латиница — работает штатно
            return None
        w = e.widget
        if e.keycode == 65:
            select_all(w)
            return "break"
        if e.keycode in codes and w.winfo_class() in ("Entry", "TEntry", "TCombobox", "Text"):
            w.event_generate(codes[e.keycode])
            return "break"
        return None

    root.bind_all("<Control-KeyPress>", on_ctrl)

    menu = tk.Menu(root, tearoff=0)
    target = []
    for label, ev in (("Вырезать", "<<Cut>>"), ("Копировать", "<<Copy>>"), ("Вставить", "<<Paste>>")):
        menu.add_command(label=label, command=lambda ev=ev: target and target[0].event_generate(ev))
    menu.add_command(label="Выделить всё", command=lambda: target and select_all(target[0]))

    def popup(e):
        target[:] = [e.widget]
        e.widget.focus_set()
        menu.tk_popup(e.x_root, e.y_root)

    for cls in ("Entry", "TEntry", "TCombobox", "Text"):
        root.bind_class(cls, "<Button-3>", popup)


def setup_style(root):
    fam = "Segoe UI" if "Segoe UI" in tkfont.families() else "DejaVu Sans"
    for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
        tkfont.nametofont(name).configure(family=fam, size=9)
    root.option_add("*Font", (fam, 9))
    root.configure(bg=BG)
    s = ttk.Style(root)
    s.theme_use("clam")
    s.configure(".", background=BG, foreground=TEXT, font=(fam, 9), borderwidth=0)
    s.configure("TFrame", background=BG)
    s.configure("Card.TFrame", background=CARD)
    s.configure("TLabel", background=BG, foreground=TEXT)
    s.configure("Muted.TLabel", foreground=MUTED, font=(fam, 9))
    s.configure("CardMuted.TLabel", background=CARD, foreground=MUTED, font=(fam, 8))
    for name in ("TEntry", "TCombobox"):
        s.configure(name, fieldbackground=FIELD, background=FIELD, bordercolor=LINE,
                    lightcolor=LINE, darkcolor=LINE, padding=5, relief="flat", arrowcolor=ACCENT,
                    selectbackground=HOVER, selectforeground=TEXT)
        s.map(name, bordercolor=[("focus", ACCENT)], lightcolor=[("focus", ACCENT)],
              darkcolor=[("focus", ACCENT)])
    s.map("TCombobox", fieldbackground=[("readonly", FIELD)],
          selectbackground=[("readonly", FIELD)], selectforeground=[("readonly", TEXT)],
          bordercolor=[("focus", ACCENT)])
    s.configure("TCheckbutton", background=CARD, focuscolor=CARD, indicatorbackground=FIELD,
                indicatorforeground=ACCENT, bordercolor=LINE, indicatorrelief="flat")
    s.map("TCheckbutton", background=[("active", CARD)],
          indicatorbackground=[("selected", FIELD)])
    # кнопки: вторичные — тонкая линия по контуру, главная — «чернильная»
    s.configure("TButton", background=CARD, foreground=TEXT, padding=(12, 5), relief="flat",
                borderwidth=1, bordercolor=LINE, lightcolor=CARD, darkcolor=CARD, focuscolor=CARD)
    s.map("TButton", background=[("active", HOVER)], bordercolor=[("active", ACCENT)])
    s.configure("Head.TButton", background=CARD, foreground=TEXT, padding=(12, 5), borderwidth=1,
                bordercolor=LINE, lightcolor=CARD, darkcolor=CARD, focuscolor=CARD)
    s.map("Head.TButton", background=[("active", HOVER)], bordercolor=[("active", ACCENT)],
          foreground=[("active", ACCENT_D)])
    for name in ("Accent.TButton", "Ok.TButton"):
        s.configure(name, background=TEXT, foreground=INK_ON, padding=(18, 8), borderwidth=0,
                    font=(fam, 9, "bold"), focuscolor=TEXT, lightcolor=TEXT, darkcolor=TEXT)
        s.map(name, background=[("active", ACCENT)], foreground=[("active", "#FFFFFF")])
    s.configure("Link.TButton", background=CARD, foreground=ACCENT, padding=(8, 5), borderwidth=1,
                focuscolor=CARD, lightcolor=CARD, darkcolor=CARD)
    s.map("Link.TButton", background=[("active", CARD)], foreground=[("active", ACCENT_D)])
    s.configure("Icon.TButton", background=CARD, foreground=TEXT, padding=(6, 5), borderwidth=1, width=3, anchor="center",
                focuscolor=CARD, lightcolor=CARD, darkcolor=CARD)
    s.map("Icon.TButton", background=[("active", HOVER)], foreground=[("active", ACCENT_D)])
    s.configure("Treeview", background=FIELD, fieldbackground=FIELD, rowheight=26,
                bordercolor=LINE, borderwidth=0)
    s.configure("Treeview.Heading", background=CARD, foreground=MUTED, font=(fam, 8, "bold"),
                relief="flat")
    s.map("Treeview", background=[("selected", HOVER)], foreground=[("selected", TEXT)])
    s.configure("Vertical.TScrollbar", background="#D9CFBE", troughcolor=BG, bordercolor=BG,
                lightcolor="#D9CFBE", darkcolor="#D9CFBE", arrowsize=0, relief="flat", width=9)
    s.map("Vertical.TScrollbar", background=[("active", CHAMPAGNE)])
    return fam


SCROLLERS = {}        # путь виджета -> Canvas, который он прокручивает


def scrollable(parent, bg):
    """Canvas с вертикальной прокруткой; возвращает (внешняя рамка, внутренняя рамка, canvas)."""
    outer = tk.Frame(parent, bg=bg)
    cv = tk.Canvas(outer, bg=bg, highlightthickness=0)
    sb = ttk.Scrollbar(outer, orient="vertical", command=cv.yview)
    cv.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    cv.pack(side="left", fill="both", expand=True)
    inner = tk.Frame(cv, bg=bg)
    win = cv.create_window((0, 0), window=inner, anchor="nw")
    inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
    cv.bind("<Configure>", lambda e: cv.itemconfigure(win, width=e.width))
    SCROLLERS[str(outer)] = cv
    return outer, inner, cv


def install_wheel(root):
    """Колесо мыши прокручивает ту область, над которой находится курсор."""
    def on_wheel(e, step=None):
        w = root.winfo_containing(e.x_root, e.y_root)
        if w is None:
            return
        path = str(w)
        best = max((p for p in SCROLLERS if path.startswith(p)), key=len, default=None)
        if not best:
            return
        cv = SCROLLERS[best]
        try:
            if cv.yview() == (0.0, 1.0):
                return
            cv.yview_scroll(step if step else -1 * int(e.delta / 120 or (1 if e.delta > 0 else -1)),
                            "units")
        except tk.TclError:
            SCROLLERS.pop(best, None)
        return "break"

    root.bind_all("<MouseWheel>", on_wheel)
    root.bind_all("<Button-4>", lambda e: on_wheel(e, -1))     # Linux
    root.bind_all("<Button-5>", lambda e: on_wheel(e, 1))
    # поля не листаются колесом (выпадающий список не меняет значение, текст не прокручивается) —
    # вместо этого прокручивается окно
    for cls in ("TCombobox", "Text", "TEntry", "TSpinbox"):
        root.bind_class(cls, "<MouseWheel>", on_wheel)
        root.bind_class(cls, "<Button-4>", lambda e: on_wheel(e, -1))
        root.bind_class(cls, "<Button-5>", lambda e: on_wheel(e, 1))


def text_field(parent, height, value=""):
    t = tk.Text(parent, height=height, wrap="word", relief="flat", bg=FIELD, fg=TEXT,
                spacing1=0, spacing3=0,
                selectbackground=HOVER, selectforeground=TEXT,
                insertbackground=TEXT, padx=6, pady=3, highlightthickness=1,
                highlightbackground=LINE, highlightcolor=ACCENT, undo=True)
    t.insert("1.0", value)
    auto_cap(t)
    return t


def mat_text(m):
    return (f'{m["name"]} – сертификат соответствия № {m["cert"]}.' if m["cert"]
            else m["name"].rstrip(".") + ".")


class Suggest:
    """Выпадающие подсказки под текстовым полем.

    provider(typed) -> список строк. Выбор заменяет текст поля целиком.
    """

    NAV = {"Up", "Down", "Return", "Escape", "Tab", "Shift_L", "Shift_R",
           "Control_L", "Control_R", "Alt_L", "Alt_R", "Left", "Right"}

    all = []

    @classmethod
    def install(cls, root):
        """Клик мышью в любом другом месте закрывает подсказки."""
        def on_click(e):
            for sg in cls.all:
                if sg.top and not str(e.widget).startswith((str(sg.top), str(sg.w))):
                    sg.hide()
        root.bind_all("<Button-1>", on_click, add="+")
        root.bind("<Configure>", lambda e: e.widget is root and [sg.hide() for sg in cls.all],
                  add="+")

    def __init__(self, widget, provider, on_pick=None):
        Suggest.all.append(self)
        self.w, self.provider, self.on_pick = widget, provider, on_pick
        self.top = None
        self.items, self.labels, self.idx = [], [], -1
        self.picked = None                       # текст, выбранный из подсказки
        widget.bind("<KeyRelease>", self.on_key, add="+")
        widget.bind("<FocusIn>", lambda e: widget.after(80, self.show), add="+")
        widget.bind("<FocusOut>", lambda e: widget.after(200, self.hide_if_unfocused), add="+")
        widget.bind("<Down>", lambda e: self.move(1), add="+")
        widget.bind("<Up>", lambda e: self.move(-1) if self.top else None, add="+")
        widget.bind("<Return>", self.on_enter, add="+")
        widget.bind("<Escape>", lambda e: self.hide(), add="+")

    def text(self):
        return self.w.get("1.0", "end").strip()

    def on_key(self, e):
        if e.keysym not in self.NAV:
            self.picked = None
            self.show()

    def on_enter(self, e):
        if self.top and self.idx >= 0:
            self.pick(self.idx)
            return "break"
        return None

    def move(self, d):
        if not self.top:
            self.show()
            return "break"
        self.idx = max(0, min(len(self.items) - 1, self.idx + d))
        self.paint()
        return "break"

    def show(self):
        if self.w.focus_get() is not self.w:
            return
        typed = self.text()
        items = [x for x in self.provider(typed) if x.strip() and x.strip() != typed]
        if not items or typed == self.picked:
            self.hide()
            return
        self.items, self.idx = items[:15], -1
        if not self.top:
            self.top = tk.Toplevel(self.w)
            self.top.wm_overrideredirect(True)
            self.top.configure(bg=CHAMPAGNE)
            try:
                self.top.attributes("-alpha", 0.97)
            except tk.TclError:
                pass
        for c in self.top.winfo_children():
            c.destroy()
        width = self.w.winfo_width()
        tk.Label(self.top, text=spaced("Подсказки из прошлых актов") + "      ↑↓  Enter  ·  Esc",
                 bg=CARD, fg=ACCENT, anchor="w", padx=10, pady=4,
                 font=("Segoe UI", 7, "bold")).pack(fill="x", padx=1, pady=(1, 0))
        self.labels = []
        outer, box, self.cv = scrollable(self.top, LINE)
        outer.pack(fill="both", expand=True, padx=1, pady=(0, 1))
        for i, it in enumerate(self.items):
            lb = tk.Label(box, text=it, bg=FIELD, fg=TEXT, anchor="w", justify="left",
                          wraplength=width - 44, padx=10, pady=5, cursor="hand2")
            lb.pack(fill="x", pady=(0, 1))
            lb.bind("<Button-1>", lambda e, i=i: self.pick(i))
            lb.bind("<Enter>", lambda e, i=i: (setattr(self, "idx", i), self.paint()))
            self.labels.append(lb)
        box.update_idletasks()
        self.cv.configure(height=min(box.winfo_reqheight(), 260))
        self.top.update_idletasks()
        x = self.w.winfo_rootx()
        y = self.w.winfo_rooty() + self.w.winfo_height()
        self.top.geometry(f"{width}x{self.top.winfo_reqheight()}+{x}+{y}")
        self.top.lift()
        if self.w.focus_get() is not self.w:
            self.w.focus_set()

    def paint(self):
        if self.idx >= 0 and self.labels:              # держать выделенную строку в видимой области
            lb = self.labels[self.idx]
            total = max(lb.master.winfo_height(), 1)
            top, bot = self.cv.yview()
            y0, y1 = lb.winfo_y() / total, (lb.winfo_y() + lb.winfo_height()) / total
            if y0 < top:
                self.cv.yview_moveto(y0)
            elif y1 > bot:
                self.cv.yview_moveto(y1 - (bot - top))
        for i, lb in enumerate(self.labels):
            lb.configure(bg=HOVER if i == self.idx else FIELD)

    def pick(self, i):
        val = self.items[i]
        self.w.delete("1.0", "end")
        self.w.insert("1.0", val)
        self.picked = val
        self.hide()
        self.w.focus_set()
        if self.on_pick:
            self.on_pick(val)

    def hide_if_unfocused(self):
        if self.w.focus_get() is not self.w:
            self.hide()

    def hide(self):
        if self.top:
            self.top.destroy()
            self.top = None


def filter_typed(items, typed):
    """Если пользователь уже что-то ввёл — оставить подсказки, содержащие его слова."""
    words = [w.lower() for w in re.findall(r"\w{2,}", typed)]
    if not words:
        return items
    return [x for x in items if all(w in x.lower() for w in words)] or \
        [x for x in items if any(w in x.lower() for w in words)]


class MaterialsDialog(tk.Toplevel):
    """Окно выбора материалов из базы."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Материалы")
        self.configure(bg=BG)
        self.geometry("820x520")
        self.transient(app)
        self.grab_set()
        app.chosen = set()
        top = ttk.Frame(self, padding=(16, 14, 16, 4))
        top.pack(fill="x")
        tk.Label(top, text="База материалов", bg=BG, fg=TEXT, font=(SERIF, 15, "bold")).pack(side="left")
        self.q = tk.StringVar()
        self.q.trace_add("write", lambda *_: self.refresh())
        ttk.Entry(top, textvariable=self.q, width=28).pack(side="right")
        ttk.Label(top, text="Поиск", style="Muted.TLabel").pack(side="right", padx=8)
        ttk.Label(self, text="Нажмите на строку, чтобы отметить материал для акта.",
                  style="Muted.TLabel").pack(anchor="w", padx=16)
        mid = ttk.Frame(self, padding=(16, 8))
        mid.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(mid, columns=("on", "name", "cert"), show="headings",
                                 selectmode="browse")
        for c, t, w, st in (("on", "", 40, False), ("name", "Материал", 420, True),
                            ("cert", "Сертификат №", 200, False)):
            self.tree.heading(c, text=t, anchor="w")
            self.tree.column(c, width=w, stretch=st, anchor="w")
        sortable_table(self.tree, self.COLS)
        sb = ttk.Scrollbar(mid, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.bind("<ButtonRelease-1>", self.toggle)
        bar = ttk.Frame(self, padding=(16, 4, 16, 14))
        bar.pack(fill="x")
        for t, c in (("Добавить", self.add), ("Изменить", self.edit), ("Удалить", self.delete),
                     ("Импорт из файла", self.imp), ("Из прошлых актов", self.from_acts)):
            ttk.Button(bar, text=t, command=c).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Вставить отмеченные", style="Accent.TButton",
                   command=self.insert).pack(side="right")
        self.refresh()

    def refresh(self):
        q = self.q.get().strip().lower()
        self.tree.delete(*self.tree.get_children())
        for i, m in enumerate(self.app.mats):
            if q and q not in (m["name"] + m["cert"]).lower():
                continue
            self.tree.insert("", "end", iid=str(i), values=(
                "✔" if m["name"] in self.app.chosen else "", m["name"], m["cert"]))
        save_json(MAT_FILE, self.app.mats)

        self.tree.apply_sort()

    def cur(self):
        s = self.tree.selection()
        return int(s[0]) if s else None

    def insert(self):
        """Отмеченные материалы дописываются в поле «применены»."""
        add = " ".join(mat_text(m) for m in self.app.mats if m["name"] in self.app.chosen)
        if add:
            box = self.app.materials
            cur = box.get("1.0", "end").strip()
            box.delete("1.0", "end")
            box.insert("1.0", (cur + " " + add).strip())
        self.destroy()

    def from_acts(self):
        have = {m["name"].lower() for m in self.app.mats}
        new = [m for m in self.app.know.all_materials() if m["name"].lower() not in have]
        self.app.mats += new
        self.refresh()
        messagebox.showinfo("Материалы", f"Добавлено из прошлых актов: {len(new)}", parent=self)

    def toggle(self, ev):
        if self.tree.identify_region(ev.x, ev.y) != "cell":
            return
        i = self.cur()
        if i is not None:
            self.app.chosen ^= {self.app.mats[i]["name"]}
            self.refresh()
            self.tree.selection_set(str(i))

    def ask(self, name="", cert=""):
        n = simpledialog.askstring("Материал", "Наименование:", initialvalue=name, parent=self)
        if not n:
            return None
        c = simpledialog.askstring("Материал", "Номер сертификата соответствия:",
                                   initialvalue=cert, parent=self)
        return {"name": n.strip(), "cert": (c or "").strip()}

    def add(self):
        m = self.ask()
        if m:
            self.app.mats.append(m)
            self.refresh()

    def edit(self):
        i = self.cur()
        if i is not None:
            old = self.app.mats[i]
            m = self.ask(**old)
            if m:
                if old["name"] in self.app.chosen:
                    self.app.chosen.discard(old["name"])
                    self.app.chosen.add(m["name"])
                self.app.mats[i] = m
                self.refresh()

    def delete(self):
        i = self.cur()
        if i is not None:
            self.app.chosen.discard(self.app.mats[i]["name"])
            del self.app.mats[i]
            self.refresh()

    def clear(self):
        self.app.chosen.clear()
        self.refresh()

    def imp(self):
        p = filedialog.askopenfilename(parent=self, title="Файл: Наименование;Сертификат",
                                       filetypes=[("Текст/CSV", "*.txt *.csv"), ("Все", "*.*")])
        if not p:
            return
        raw = Path(p).read_bytes()
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1251")
        n = 0
        for line in text.splitlines():
            if line.strip():
                name, _, cert = line.partition(";")
                self.app.mats.append({"name": name.strip(), "cert": cert.strip()})
                n += 1
        self.refresh()
        messagebox.showinfo("Импорт", f"Добавлено: {n}", parent=self)


class SignersDialog(tk.Toplevel):
    """База подписантов: правка прямо в строках таблицы."""

    COLS = (("role", "Роль", 22), ("org", "Организация", 28), ("position", "Должность", 30),
            ("name", "Ф.И.О.", 20))

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Подписанты")
        self.configure(bg=BG)
        self.geometry("980x480")
        self.transient(app)
        self.grab_set()
        tk.Label(self, text="Подписанты", bg=BG, fg=TEXT, font=(SERIF, 15, "bold")).pack(
            anchor="w", padx=16, pady=(12, 0))
        ttk.Label(self, text="Пишите прямо в полях. На главном экране подписант выбирается из списка.",
                  style="Muted.TLabel").pack(anchor="w", padx=16, pady=(0, 6))
        bar = ttk.Frame(self, padding=(16, 6, 16, 12))
        bar.pack(side="bottom", fill="x")
        ttk.Button(bar, text="+ Добавить подписанта", command=self.add).pack(side="left")
        ttk.Button(bar, text="Сохранить", style="Accent.TButton", command=self.close).pack(side="right")
        head = tk.Frame(self, bg=BG)
        head.pack(fill="x", padx=(16, 32))
        for c, (k, t, w) in enumerate(self.COLS):
            head.columnconfigure(c, weight=w)
            tk.Label(head, text=t, bg=BG, fg=MUTED, font=("Segoe UI", 8, "bold"), anchor="w").grid(
                row=0, column=c, sticky="ew", padx=3)
        head.columnconfigure(len(self.COLS), minsize=30)
        outer, self.grid_box, _ = scrollable(self, BG)
        outer.pack(fill="both", expand=True, padx=(16, 16))
        self.rows = []
        for r in app.signers:
            self.add_row(r)
        self.protocol("WM_DELETE_WINDOW", self.close)

    def add_row(self, rep=None):
        rep = rep or {"role": "", "org": "", "position": "", "name": ""}
        f = tk.Frame(self.grid_box, bg=BG)
        f.pack(fill="x", pady=2)
        row = {"frame": f, "orig": dict(rep)}
        for c, (k, t, w) in enumerate(self.COLS):
            f.columnconfigure(c, weight=w)
            v = tk.StringVar(value=rep.get(k, ""))
            v.trace_add("write", lambda *_, v=v: v.get()[:1].islower()
                        and v.set(v.get()[:1].upper() + v.get()[1:]))
            w_ = (ttk.Combobox(f, textvariable=v, values=ROLES) if k == "role"
                  else ttk.Entry(f, textvariable=v))
            w_.grid(row=0, column=c, sticky="ew", padx=3)
            row[k] = v
        ttk.Button(f, text="×", width=2, style="Icon.TButton",
                   command=lambda: self.remove(row)).grid(row=0, column=len(self.COLS))
        self.rows.append(row)
        return row

    def add(self):
        row = self.add_row()
        row["frame"].winfo_children()[0].focus_set()

    def remove(self, row):
        row["frame"].destroy()
        self.rows.remove(row)

    def close(self):
        new = []
        for row in self.rows:
            r = {k: cap(row[k].get()) for k, *_ in self.COLS}
            if not (r["name"] or r["org"]):
                continue
            if row["orig"].get("name") or row["orig"].get("org"):
                if row["orig"] != r:              # выбранные на главном экране строки обновятся
                    self.app.replace_rep(row["orig"], r)
            new.append(r)
        self.app.signers[:] = new
        save_json(SIGN_FILE, new)
        self.app.refresh_signer_lists()
        self.destroy()


def cert_expired(c, on=None):
    """Срок документа истёк (на дату on или сегодня)."""
    from datetime import date
    v = c.get("valid", "")
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})|(\d{2})\.(\d{2})\.(\d{4})", v or "")
    if not m:
        return False
    d = date(int(m[1]), int(m[2]), int(m[3])) if m[1] else date(int(m[6]), int(m[5]), int(m[4]))
    return d < (on or date.today())


def open_file(path, action=None):
    if path and Path(path).exists() and hasattr(os, "startfile"):
        try:
            os.startfile(path, action) if action else os.startfile(path)
            return True
        except OSError:
            if action:                                # у файла нет команды «печать» — просто открыть
                os.startfile(path)
                return True
    return False


def table_sort_key(value):
    from learn import to_date
    text = str(value or "").strip()
    date = to_date(text) if re.fullmatch(r"\d{1,2}\.\d{1,2}\.\d{4}", text) else None
    if date:
        return (0, date.toordinal())
    return (1, tuple((0, int(x)) if x.isdigit() else (1, x.casefold())
                     for x in re.split(r"(\d+)", text)))


def sortable_table(tree, columns):
    """Сортировка строк без изменения идентификаторов и выбранных записей."""
    tree.sort_state = None

    def apply():
        if tree.sort_state is None:
            return
        column, reverse = tree.sort_state
        rows = sorted(tree.get_children(), key=lambda iid: table_sort_key(tree.set(iid, column)),
                      reverse=reverse)
        for index, iid in enumerate(rows):
            tree.move(iid, "", index)
        for c, title, _ in columns:
            tree.heading(c, text=title + ((" ▼" if reverse else " ▲") if c == column else ""))

    def choose(column):
        old = tree.sort_state
        tree.sort_state = (column, not old[1] if old and old[0] == column else False)
        apply()

    tree.apply_sort = apply
    for column, _, _ in columns:
        tree.heading(column, command=lambda c=column: choose(c))


class CertsDialog(tk.Toplevel):
    """Реестр сертификатов: поиск, сортировка и действия с выбранными строками."""

    COLS = (("number", "Номер документа", 220), ("type", "Вид", 110),
            ("name", "Материал / файл", 300), ("valid", "Действ. до", 82))

    def __init__(self, app, marks=None, title="Сертификаты", only_marked=False):
        super().__init__(app)
        self.app = app
        self.own_marks = marks                        # None — отметки текущего акта
        self.title(title)
        self.configure(bg=BG)
        self.geometry("1040x580")
        self.transient(app)
        top = ttk.Frame(self, padding=(18, 12, 18, 4))
        top.pack(fill="x")
        tk.Label(top, text=title, bg=BG, fg=TEXT, font=(SERIF, 15, "bold")).pack(side="left")
        self.q = tk.StringVar()
        self.q.trace_add("write", lambda *_: self.refresh())
        ttk.Entry(top, textvariable=self.q, width=30).pack(side="right")
        ttk.Label(top, text="Поиск: номер или название", style="Muted.TLabel").pack(side="right", padx=8)
        info = ttk.Frame(self, padding=(18, 0))
        info.pack(fill="x")
        self.only = tk.BooleanVar(value=only_marked)
        self.count = ttk.Label(info, text="", style="Muted.TLabel")
        self.count.pack(side="left", padx=12)
        bar = ttk.Frame(self, padding=(18, 6, 18, 14))
        bar.pack(side="bottom", fill="x")
        for t, c in (("Открыть", self.open_sel), ("Открыть выбранные", self.open_marked),
                     ("Печать выбранных", self.print_marked), ("Собрать выбранные в папку", self.collect_to_folder)):
            ttk.Button(bar, text=t, command=c).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Готово", style="Accent.TButton", command=self.destroy).pack(side="right")
        mid = ttk.Frame(self, padding=(18, 6))
        mid.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(mid, columns=[c for c, *_ in self.COLS], show="headings", selectmode="extended")
        for c, t, w in self.COLS:
            self.tree.heading(c, text=t, anchor="w")
            self.tree.column(c, width=w, anchor="center" if c == "mark" else "w", stretch=(c in ("name", "material")))
        sortable_table(self.tree, self.COLS)
        sb = ttk.Scrollbar(mid, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("expired", foreground="#A4534A")
        self.tree.bind("<Double-1>", lambda e: self.open_sel())
        if not self.app.certs:
            self.count.configure(text="Папка сертификатов не подключена: «База ▾ → Папка сертификатов…»")
        self.refresh()

    @property
    def marks(self):
        return self.own_marks or set()

    def refresh(self):
        q = self.q.get().strip().lower()
        self.tree.delete(*self.tree.get_children())
        self.shown = []
        for c in self.app.certs:
            marked = c["file"] in self.marks
            if self.only.get() and not marked:
                continue
            if q and q not in " ".join((c["number"], c["name"], c["folder"], c.get("material", ""),
                                         c.get("type", ""))).lower():
                continue
            self.shown.append(c)
            tags = ()
            if cert_expired(c):
                tags += ("expired",)
            self.tree.insert("", "end", iid=str(len(self.shown) - 1), tags=tags,
                             values=(c["number"], c.get("type", ""),
                                     c.get("material") or c["name"], c.get("valid", "")))
        self.count.configure(text=f"Сертификатов: {len(self.shown)}")

        self.tree.apply_sort()

    def sel(self):
        return [self.shown[int(i)] for i in self.tree.selection()]

    def marked(self):
        return self.sel()

    def open_sel(self):
        for c in self.sel():
            open_file(c["file"])

    def open_marked(self):
        for c in self.marked():
            open_file(c["file"])

    def print_marked(self):
        files = self.marked()
        if not files:
            messagebox.showinfo("Сертификаты", "Выберите сертификаты в списке.", parent=self)
            return
        if messagebox.askyesno("Печать", f"Отправить на принтер по умолчанию: {len(files)} шт.?", parent=self):
            for c in files:
                open_file(c["file"], "print")

    def collect_to_folder(self):
        """Копии отмеченных сертификатов — в папку помещения, подпапка «Сертификаты к акту №…»."""
        files = self.marked()
        base = self.app.settings.get("base_dir")
        if not files or not base or not self.app.cur_room:
            messagebox.showinfo("Сертификаты", "Нужно: выбранное помещение, папка базы актов и выбранные "
                                              "сертификаты.", parent=self)
            return
        folder = self.app.know.room_folder(self.app.cur_room, base) / \
            f"Сертификаты к акту №{self.app.act_no.get().strip() or 'б-н'}"
        folder.mkdir(parents=True, exist_ok=True)
        for c in files:
            try:
                shutil.copy2(c["file"], folder / Path(c["file"]).name)
            except OSError:
                pass
        self.app.open_path(str(folder))


class RegistryDialog(tk.Toplevel):
    """Реестр актов: все сформированные и импортированные акты, поиск, экспорт в Excel."""

    COLS = (("act_no", "№", 50), ("act_type", "Вид акта", 70), ("start", "Начало", 80), ("end", "Окончание", 80),
            ("room", "Пом.", 60), ("works", "Предъявленные работы", 420), ("source", "Откуда", 90))

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Реестр актов")
        self.configure(bg=BG)
        self.geometry("1000x560")
        self.transient(app)
        top = ttk.Frame(self, padding=(18, 12, 18, 4))
        top.pack(fill="x")
        tk.Label(top, text="Реестр актов", bg=BG, fg=TEXT, font=(SERIF, 15, "bold")).pack(side="left")
        self.q = tk.StringVar()
        self.q.trace_add("write", lambda *_: self.refresh())
        ttk.Entry(top, textvariable=self.q, width=32).pack(side="right")
        ttk.Label(top, text="Поиск: № акта, помещение (38 или 38.2), слова из работ", style="Muted.TLabel").pack(side="right", padx=8)
        self.count = ttk.Label(self, text="", style="Muted.TLabel")
        self.count.pack(anchor="w", padx=18)
        bar = ttk.Frame(self, padding=(18, 6, 18, 14))
        bar.pack(side="bottom", fill="x")
        for t, c in (("Открыть в форме", self.to_form), ("Открыть файл", self.open_file),
                     ("Сертификаты акта", self.act_certs),
                     ("Удалить из реестра", self.delete)):
            ttk.Button(bar, text=t, command=c).pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Экспорт в Excel", style="Accent.TButton", command=self.export).pack(side="right")
        mid = ttk.Frame(self, padding=(18, 6))
        mid.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(mid, columns=[c for c, *_ in self.COLS], show="headings",
                                 selectmode="browse")
        for c, t, w in self.COLS:
            self.tree.heading(c, text=t, anchor="w")
            self.tree.column(c, width=w, anchor="w", stretch=(c == "works"))
        sortable_table(self.tree, self.COLS)
        sb = ttk.Scrollbar(mid, command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        SCROLLERS.pop(str(mid), None)
        self.tree.bind("<Double-1>", lambda e: self.to_form())
        self.refresh()

    def rows(self):
        q = self.q.get().strip().lower()
        recs = sorted(self.app.know.recs, key=lambda r: (act_num(r.get("act_no")), r.get("act_no", "")))
        out = []
        for r in recs:
            if re.fullmatch(r"\d+\.\d+", q):        # «38.2» — помещение с этажом
                if q in self.app.know.keys(r):
                    out.append(r)
                continue
            if q.isdigit():                       # число — точный номер акта или помещения
                if q == r.get("act_no", "").strip() or q in [key_no(k) for k in self.app.know.keys(r)]:
                    out.append(r)
                continue
            hay = " ".join([r.get("act_no", ""), r.get("works", ""), r.get("docs", "")] + self.app.know.keys(r))
            if not q or all(w in hay.lower() for w in q.split()):
                out.append(r)
        return out

    def refresh(self):
        self.tree.delete(*self.tree.get_children())
        self.shown = self.rows()
        for i, r in enumerate(self.shown):
            self.tree.insert("", "end", iid=str(i), values=(
                r.get("act_no", ""), self.app.know.act_type(r), r.get("start", ""), r.get("end", ""), ", ".join(self.app.know.keys(r)),
                r["works"], r.get("source", "импорт")))
        self.count.configure(text=f"Актов: {len(self.shown)} из {len(self.app.know.recs)}")

        self.tree.apply_sort()

    def cur(self):
        s = self.tree.selection()
        return self.shown[int(s[0])] if s else None

    def to_form(self):
        r = self.cur()
        if r:
            self.app.apply_record(r)
            self.destroy()

    def act_certs(self):
        r = self.cur()
        if r:
            marks = set(r.get("certs", []))
            if not marks:
                messagebox.showinfo("Реестр", "К этому акту сертификаты не отмечались.", parent=self)
                return
            CertsDialog(self.app, marks=marks, title=f'Сертификаты к акту № {r.get("act_no", "")}',
                        only_marked=True)

    def open_file(self):
        r = self.cur()
        if not r:
            return
        p = r.get("file", "")
        if p and Path(p).exists() and hasattr(os, "startfile"):
            os.startfile(p)
        else:
            messagebox.showinfo("Реестр", "Файл акта не найден (перемещён или удалён).", parent=self)

    def delete(self):
        r = self.cur()
        if r and messagebox.askyesno("Реестр", f'Удалить акт № {r.get("act_no", "")} из реестра?\n'
                                               "Сам файл Word не удаляется.", parent=self):
            self.app.know.recs.remove(r)
            self.app.save_know()
            self.refresh()

    def export(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")], initialfile="Реестр актов.xlsx")
        if not p:
            return
        try:
            export_registry(self.shown, p, self.app.know)
        except PermissionError:
            messagebox.showerror("Реестр", "Файл открыт в Excel. Закройте его и повторите.", parent=self)
            return
        self.app.flash_saved(f"✓  Реестр сохранён: {Path(p).name}")
        if hasattr(os, "startfile"):
            os.startfile(p)


def export_registry(recs, path, know):
    """Реестр в Excel: шапка, перенос строк, фильтр, закреплённая первая строка."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Реестр актов"
    cols = (("№ акта", 9), ("Вид акта", 12), ("Начало работ", 13), ("Окончание работ", 13), ("Помещение", 11),
            ("Предъявленные работы", 60), ("Проектная документация", 45), ("Применённые материалы", 55),
            ("Последующие работы", 35), ("Подписанты", 35), ("Файл", 40))
    ws.append([c for c, _ in cols])
    thin = Side(style="thin", color="D9CFBE")
    for i, (_, w) in enumerate(cols, 1):
        cell = ws.cell(row=1, column=i)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1B1813")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    for r in recs:
        ws.append([r.get("act_no", ""), know.act_type(r), r.get("start", ""), r.get("end", ""), ", ".join(know.keys(r)),
                   r.get("works", ""), r.get("docs", ""), r.get("materials", ""), r.get("next_works", ""),
                   ", ".join(r.get("signers", [])), r.get("file", "")])
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = Border(bottom=thin)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(path)


def short_date(s):
    return s[:5] if s else ""


class SummaryDialog(tk.Toplevel):
    """Сводная: помещения × этапы работ, в ячейке — номера актов. Строится из реестра заново
    при каждом открытии, поэтому новые акты попадают в неё сами."""

    CELL_W, ROOM_W = 104, 230

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Сводная по помещениям")
        self.configure(bg=BG)
        self.geometry("1180x620")
        self.transient(app)
        top = ttk.Frame(self, padding=(18, 12, 18, 2))
        top.pack(fill="x")
        tk.Label(top, text="Сводная по помещениям", bg=BG, fg=TEXT, font=(SERIF, 15, "bold")).pack(side="left")
        ttk.Button(top, text="Экспорт в Excel", style="Accent.TButton", command=self.export).pack(side="right")
        self.info = tk.Label(self, text="Наведите на ячейку — внизу появятся акты. Клик — открыть в реестре. "
                                        "Правый клик по пустой ячейке — отметить «нужен акт» / снять отметку.",
                             bg=BG, fg=MUTED, anchor="w", justify="left", wraplength=1120,
                             font=("Segoe UI", 9))
        self.info.pack(side="bottom", fill="x", padx=18, pady=(4, 12))

        self.rooms, self.stages, self.table, self.plan = app.know.summary()
        self.labels = app.know.rooms()
        if not self.rooms:
            tk.Label(self, text="Реестр пуст — нажмите «Импорт актов».", bg=BG, fg=MUTED).pack(pady=40)
            return
        # шапка — в отдельном холсте: при прокрутке вниз остаётся на месте, вбок — едет вместе с таблицей
        box = tk.Frame(self, bg=BG)
        box.pack(fill="both", expand=True, padx=18, pady=6)
        hs = ttk.Scrollbar(box, orient="horizontal")
        hs.pack(side="bottom", fill="x")
        hcv = tk.Canvas(box, bg=BG, highlightthickness=0, height=44)
        hcv.pack(side="top", fill="x", padx=(0, 12))
        vs = ttk.Scrollbar(box, orient="vertical")
        vs.pack(side="right", fill="y")
        cv = tk.Canvas(box, bg=BG, highlightthickness=0)
        cv.pack(side="left", fill="both", expand=True)
        cv.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        vs.configure(command=cv.yview)
        hs.configure(command=lambda *a: (cv.xview(*a), hcv.xview(*a)))
        head = tk.Frame(hcv, bg=LINE)
        grid = tk.Frame(cv, bg=LINE)
        hcv.create_window((0, 0), window=head, anchor="nw")
        cv.create_window((0, 0), window=grid, anchor="nw")
        SCROLLERS[str(cv)] = cv

        def cell(parent, r, c, text, **kw):
            lb = tk.Label(parent, text=text, padx=6, pady=4, font=kw.pop("font", ("Segoe UI", 8)), **kw)
            lb.grid(row=r, column=c, sticky="nsew", padx=(0, 1), pady=(0, 1))
            return lb

        ncol = len(self.stages) + 2
        hdr = [spaced("помещение")] + self.stages + ["Актов"]
        for j, t in enumerate(hdr):
            cell(head, 0, j, t, bg=CARD, fg=MUTED, anchor="w" if j == 0 else "center",
                 wraplength=self.CELL_W - 10 if j else 0,
                 font=("Segoe UI", 7 if j == 0 else 8, "bold"))
        widths = [self.ROOM_W] + [self.CELL_W] * (ncol - 1)
        for i, room in enumerate(self.rooms, 1):
            cell(grid, i, 0, self.labels.get(room, room), bg=CARD, fg=TEXT, anchor="w", justify="left",
                 wraplength=self.ROOM_W - 12, font=("Segoe UI", 9))
            n = 0
            for j, st in enumerate(self.stages, 1):
                acts = self.table[room].get(st, [])
                n += len(acts)
                if acts:
                    txt = "\n".join(f'№ {a["act_no"]}' + (f'  {short_date(a.get("end"))}' if a.get("end") else "")
                                    for a in acts[:3]) + ("\n…" if len(acts) > 3 else "")
                    lb = cell(grid, i, j, txt, bg=DONE_BG, fg=SAVED, cursor="hand2", justify="left")
                elif st in self.plan[room]:
                    lb = cell(grid, i, j, "нужен", bg=NEED_BG, fg=ACCENT_D)
                else:
                    lb = cell(grid, i, j, "—", bg=FIELD, fg=LINE)
                lb.bind("<Enter>", lambda e, rm=room, s=st: self.show(rm, s))
                lb.bind("<Button-1>", lambda e, rm=room: self.open_room(rm))
                if not acts:
                    lb.bind("<Button-3>", lambda e, rm=room, s=st, w=lb: self.toggle(rm, s, w))
            need = len([s for s in self.plan[room] if not self.table[room].get(s)])
            cell(grid, i, len(self.stages) + 1, str(n) + (f"\nнужно {need}" if need else ""),
                 bg=CARD, fg=ACCENT, font=(SERIF, 10, "bold"))

        # одинаковая ширина колонок у шапки и таблицы
        head.update_idletasks()
        for j in range(ncol):
            w = max(widths[j], head.grid_bbox(j, 0)[2], grid.grid_bbox(j, 1, j, len(self.rooms))[2])
            head.columnconfigure(j, minsize=w)
            grid.columnconfigure(j, minsize=w)
        head.update_idletasks()
        hcv.configure(height=head.winfo_reqheight(), scrollregion=(0, 0, head.winfo_reqwidth(), 0))
        cv.configure(scrollregion=(0, 0, grid.winfo_reqwidth(), grid.winfo_reqheight()))

    def toggle(self, room, st, w):
        """Правый клик: этап нужен / не нужен в этом помещении (сохраняется в проекте)."""
        proj = self.app.know.project.setdefault("rooms", {})
        p = proj.setdefault(room, {"name": self.labels.get(room, room).split(" — ")[-1].split(",")[0],
                                   "block": "1-й блок", "floor": "", "album_no": room, "sheets": {}, "stages": []})
        stages = p.setdefault("stages", [])
        if st in stages:
            stages.remove(st)
            self.plan[room].discard(st)
            w.configure(text="—", bg=FIELD, fg=LINE)
        else:
            stages.append(st)
            self.plan[room].add(st)
            w.configure(text="нужен", bg=NEED_BG, fg=ACCENT_D)
        self.app.save_project_data()

    def show(self, room, st):
        acts = self.table[room].get(st, [])
        head = f"{self.labels.get(room, room)}  ·  {st}:  "
        if not acts:
            self.info.configure(text=head + ("по проекту нужен, акта ещё нет" if st in self.plan[room]
                                             else "акта нет"), fg=MUTED)
            return
        self.info.configure(fg=TEXT, text=head + "\n" + "\n".join(
            f'№ {a["act_no"]}  ({a.get("start", "")}–{a.get("end", "")})  {work_part(a["works"])}'
            for a in acts))

    def open_room(self, room):
        reg = RegistryDialog(self.app)
        reg.q.set(room)

    def export(self):
        p = filedialog.asksaveasfilename(parent=self, defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")], initialfile="Сводная по помещениям.xlsx")
        if not p:
            return
        try:
            export_summary(self.rooms, self.stages, self.table, self.labels, p, self.plan)
        except PermissionError:
            messagebox.showerror("Сводная", "Файл открыт в Excel. Закройте его и повторите.", parent=self)
            return
        self.app.flash_saved(f"✓  Сводная сохранена: {Path(p).name}")
        if hasattr(os, "startfile"):
            os.startfile(p)


def export_summary(rooms, stages, table, labels, path, plan=None):
    """Сводная в Excel: помещения по строкам, этапы по столбцам, выполненные — зелёным."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Сводная"
    ws.append(["Помещение"] + stages + ["Актов"])
    thin = Side(style="thin", color="D9CFBE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1B1813")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    done = PatternFill("solid", fgColor="E4EEE2")
    need = PatternFill("solid", fgColor="FBEFD9")
    plan = plan or {}
    for room in rooms:
        row = [labels.get(room, room)]
        n = 0
        for st in stages:
            acts = table[room].get(st, [])
            n += len(acts)
            row.append("\n".join(f'№ {a["act_no"]}' + (f' ({a["end"]})' if a.get("end") else "") for a in acts)
                       or ("нужен" if st in plan.get(room, ()) else ""))
        ws.append(row + [n])
        for j, c in enumerate(ws[ws.max_row]):
            c.alignment = Alignment(vertical="top", wrap_text=True, horizontal="left" if j == 0 else "center")
            c.border = border
            if 0 < j <= len(stages) and c.value == "нужен":
                c.fill = need
                c.font = Font(color="7E6334")
            elif 0 < j <= len(stages) and c.value:
                c.fill = done
                c.font = Font(color="44705B")
    ws.column_dimensions["A"].width = 34
    for j in range(2, len(stages) + 3):
        ws.column_dimensions[ws.cell(row=1, column=j).column_letter].width = 15
    ws.row_dimensions[1].height = 42
    ws.freeze_panes = "B2"
    wb.save(path)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Акты скрытых работ")
        try:
            self.iconbitmap(default=str(base_dir() / "akt.ico"))
        except tk.TclError:
            pass
        self.geometry("860x680")
        self.minsize(760, 560)
        setup_style(self)
        install_clipboard(self)
        self.mats = load_json(MAT_FILE, [])
        self.signers = [{k: cap(v) for k, v in r.items()} for r in load_json(SIGN_FILE, DEFAULT_SIGNERS)]
        data = {**DEFAULT, **load_json(LAST_FILE, {})}
        if not data["reps"]:
            data["reps"] = [{"on": True, "role": "", "org": "", "position": "", "name": ""}]
        self.chosen = set()
        self.settings = load_json(SETTINGS_FILE, {})
        self._acts_generation = 0
        self._certs_generation = 0
        seed = [] if self.settings.get("acts_cleared") else load_json(base_dir() / "knowledge_seed.json", [])
        self.know = Knowledge(seed + load_json(KNOW_FILE, []), load_json(PROJ_FILE, {}))
        if data.get("materials_sel") and not data.get("materials_text"):
            data["materials_text"] = self.old_materials(data["materials_sel"])
        self.rows = []          # [{"on": BooleanVar, "var": StringVar, "rep": dict, "cb": Combobox}]
        self.reps_data = [dict(r) for r in data["reps"]]
        self.settings = load_json(SETTINGS_FILE, {})
        self.certs = load_json(CERT_FILE, [])
        self.build(data)
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(300, self.scan_base)
        self.after(600, self.scan_certs)
        self.after(700, self.update_cert_status)

    # ---------- построение окна
    def build(self, data):
        head = tk.Canvas(self, height=50, highlightthickness=0, bg=BG)
        head.pack(fill="x")

        def paint_head(e):
            head.delete("grad")
            c1 = [int(PAPER_TOP[i:i + 2], 16) for i in (1, 3, 5)]
            c2 = [int(BG[i:i + 2], 16) for i in (1, 3, 5)]
            for y in range(0, 50, 2):            # мягкая вертикальная «бумага»
                t = y / 50
                col = "#%02x%02x%02x" % tuple(int(a + (b - a) * t) for a, b in zip(c1, c2))
                head.create_rectangle(0, y, e.width, y + 2, fill=col, outline=col, tags="grad")
            head.create_line(16, 49, e.width - 16, 49, fill=LINE, tags="grad")
            head.tag_lower("grad")
            x = e.width - 16
            for b, win in reversed(btn_wins):
                head.coords(win, x, 25)
                x -= b.winfo_reqwidth() + 6
        head.bind("<Configure>", paint_head)
        head.create_text(20, 19, text="А К Т Ы", anchor="w", fill=ACCENT,
                         font=(SERIF, 14, "bold"))
        head.create_text(21, 37, text=spaced("освидетельствование скрытых работ"), anchor="w",
                         fill=MUTED, font=("Segoe UI", 7, "bold"))
        btn_wins = []
        for t, c in (("База ▾", self.base_menu), ("Подписанты", lambda: SignersDialog(self)),
                     ("Открыть", self.open_project), ("Сохранить", self.save_project)):
            b = ttk.Button(head, text=t, style="Head.TButton", command=c)
            btn_wins.append((b, head.create_window(0, 25, window=b, anchor="e")))

        foot = ttk.Frame(self, padding=(18, 6, 18, 8))
        foot.pack(side="bottom", fill="x")
        tk.Frame(self, height=1, bg=LINE).pack(side="bottom", fill="x")
        foot.configure(style="TFrame")
        ttk.Button(foot, text="Сформировать АОСР", style="Ok.TButton",
                   command=self.make).pack(side="right")
        ttk.Button(foot, text="Сформировать АППР", style="Ok.TButton",
                   command=lambda: self.make("АППР")).pack(side="right", padx=6)
        ttk.Button(foot, text="Реестр актов", command=lambda: RegistryDialog(self)).pack(side="left")
        ttk.Button(foot, text="Сертификаты", command=lambda: CertsDialog(self)).pack(side="left", padx=(6, 0))
        ttk.Button(foot, text="Сводная", command=lambda: SummaryDialog(self)).pack(side="left", padx=6)
        self.saved_lbl = tk.Label(foot, text="", bg=BG, fg=SAVED, font=("Segoe UI", 10, "bold"), cursor="hand2")
        self.saved_lbl.pack(side="right", padx=12)
        self.saved_lbl.bind("<Button-1>", lambda e: self.open_path(getattr(self, "last_folder", "")))

        wrap, body, cv = scrollable(self, BG)
        wrap.pack(fill="both", expand=True)
        body.configure(padx=16, pady=8)
        install_wheel(self)
        body.columnconfigure(0, weight=1)

        r = 0

        num = [0]

        def section(title, tint=None):
            """Карточка: номер раздела золотом и подпись-микролейбл."""
            nonlocal r
            num[0] += 1
            card = tk.Frame(body, bg=CARD, highlightthickness=1, highlightbackground=LINE,
                            highlightcolor=CHAMPAGNE)
            card.grid(row=r, column=0, sticky="ew", pady=(0, 6))
            r += 1
            inner = tk.Frame(card, bg=CARD, padx=14, pady=6)
            inner.pack(fill="both", expand=True)
            cap_ = tk.Frame(inner, bg=CARD)
            cap_.pack(anchor="w", pady=(0, 3))
            tk.Label(cap_, text=f"{num[0]:02d}", bg=CARD, fg=ACCENT,
                     font=(SERIF, 11, "bold")).pack(side="left")
            tk.Label(cap_, text="   " + spaced(title), bg=CARD, fg=MUTED,
                     font=("Segoe UI", 7, "bold")).pack(side="left")
            return inner

        # 0. выбор помещения
        c = section("Помещение")
        top = tk.Frame(c, bg=CARD)
        top.pack(fill="x")
        self.room_var = tk.StringVar()
        self.room_cb = ttk.Combobox(top, textvariable=self.room_var, state="readonly", width=44)
        self.room_cb.pack(side="left")
        self.room_cb.bind("<<ComboboxSelected>>", lambda e: self.room_select())
        ttk.Button(top, text="✦  Следующий акт", style="Accent.TButton",
                   command=self.room_next).pack(side="right")
        self.room_info = tk.Label(c, text="", bg=CARD, fg=MUTED, font=("Segoe UI", 9), anchor="w")
        self.room_info.pack(fill="x", pady=(4, 0))
        self.base_info = tk.Label(c, text="", bg=CARD, fg=MUTED, font=("Segoe UI", 8), anchor="w")
        self.base_info.pack(fill="x")
        self.cur_room = data.get("room", "")

        # 1. номер акта
        c = section("Акт №")
        self.act_no = tk.StringVar(value=data["act_no"])
        number_row = ttk.Frame(c, style="Card.TFrame")
        number_row.pack(anchor="w")
        ttk.Entry(number_row, textvariable=self.act_no, width=14).pack(side="left")
        for text, step in (("↑", 1), ("↓", -1)):
            ttk.Button(number_row, text=text, style="Icon.TButton", width=3,
                       command=lambda n=step: self.step_act_number(n)).pack(side="left", padx=(4, 0))

        # 2. представители
        c = section("Мы, нижеподписавшиеся — представители")
        self.reps_frame = ttk.Frame(c, style="Card.TFrame")
        self.reps_frame.pack(fill="x")
        ttk.Button(c, text="+ Добавить представителя", style="Link.TButton",
                   command=self.rep_add).pack(anchor="w")
        self.rep_draw()

        # 3. работы
        c = section("К освидетельствованию предъявлены работы")
        self.works = text_field(c, 2, "")
        self.works.pack(fill="x")
        locrow = tk.Frame(c, bg=CARD)
        locrow.pack(fill="x", pady=(4, 0))
        tk.Label(locrow, text="помещение в акте:", bg=CARD, fg=MUTED, font=("Segoe UI", 8)).pack(side="left")
        self.loc_var = tk.StringVar()
        ttk.Entry(locrow, textvariable=self.loc_var).pack(side="left", fill="x", expand=True, padx=(6, 0))
        self.works.bind("<KeyRelease>", lambda e: self.after_idle(self.docs_autofill), add="+")

        c = section("Работы выполнены по проектной документации")
        self.docs = text_field(c, 2, "")
        self.docs.pack(fill="x")
        tk.Label(c, text="Альбом и лист подставляются по помещению и виду работ — листы можно поправить",
                 bg=CARD, fg=MUTED, font=("Segoe UI", 8)).pack(anchor="w", pady=(2, 0))
        self._docs_auto = ""

        # 4. материалы
        c = section("При выполнении работ применены")
        self.materials = text_field(c, 2, data["materials_text"])
        self.materials.pack(fill="x")
        mrow = tk.Frame(c, bg=CARD)
        mrow.pack(fill="x")
        ttk.Button(mrow, text="+ Выбрать из базы материалов", style="Link.TButton",
                   command=self.open_materials).pack(side="left")
        self.cert_lbl = tk.Label(mrow, text="", bg=CARD, fg=ACCENT, font=("Segoe UI", 8), cursor="hand2")
        self.cert_lbl.pack(side="right")
        self.cert_lbl.bind("<Button-1>", lambda e: CertsDialog(self))
        self.materials.bind("<KeyRelease>", lambda e: self.after(400, self.update_cert_status), add="+")

        # 5. даты
        c = section("Даты")
        dates = ttk.Frame(c, style="Card.TFrame")
        dates.pack(anchor="w")
        self.start = tk.StringVar(value=data["start"])
        self.end = tk.StringVar(value=data["end"])
        ttk.Label(dates, text="начало работ", style="CardMuted.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(dates, text="окончание работ", style="CardMuted.TLabel").grid(
            row=0, column=1, sticky="w", padx=(12, 0))
        date_entry(dates, self.start, width=14).grid(row=1, column=0)
        date_entry(dates, self.end, width=14).grid(row=1, column=1, padx=(12, 0))

        # 6. последующие работы
        c = section("Разрешается производство последующих работ")
        self.next_works = text_field(c, 1, data["next_works"])
        self.next_works.pack(fill="x")

        # подсказки: всё, кроме самих работ, подбирается по введённым работам
        k, works = self.know, self.full_works
        Suggest(self.works, lambda t: k.work_types(t, self.cur_room), on_pick=lambda v: self.docs_autofill())
        Suggest(self.docs, lambda t: filter_typed(k.suggest_docs(works()), t))
        Suggest(self.materials, lambda t: filter_typed(
            k._uniq([r["materials"] for r in k.related(works())], 10), t))
        Suggest(self.next_works, lambda t: filter_typed(k.suggest_next(works()), t))
        Suggest.install(self)
        self.room_refresh()
        self.apply_work_fields(data)

    # ---------- помещение
    def room_refresh(self):
        labels = self.know.rooms()
        self.room_labels = labels
        self.room_cb.configure(values=list(labels.values()))
        if self.cur_room in labels:
            self.room_var.set(labels[self.cur_room])
        else:
            self.cur_room = ""
            self.room_var.set("")
        base = self.settings.get("base_dir")
        if not base:
            self.base_info.configure(text="Папка базы актов не выбрана: «База ▾ → Папка базы актов…»")
        self.room_draw()

    def room_select(self):
        lbl = self.room_var.get()
        self.cur_room = next((k for k, v in self.room_labels.items() if v == lbl), "")
        self.room_draw()
        self.loc_var.set(self.know.room_location(self.cur_room))      # помещение в акт — само
        self.docs_autofill(force=True)

    # ---------- работы без помещения: помещение и проект подставляются сами
    def full_works(self):
        """Работы для акта: текст работ + строка помещения."""
        w = cap(self.works.get("1.0", "end")).rstrip(" .")
        loc = self.loc_var.get().strip()
        if not w:
            return loc
        return f"{w}. {loc}" if loc and "помещени" not in w.lower() else w + "."

    def docs_autofill(self, force=False):
        """Проект: альбом помещения и лист по виду работ. Если пользователь правил поле — не трогаем."""
        if not self.cur_room:
            return
        cur = self.docs.get("1.0", "end").strip()
        if not (force or not cur or cur == self._docs_auto):
            return
        new = self.know.album_docs(self.cur_room, self.full_works())
        if new or force:                       # сменили помещение — проект прежнего помещения не оставляем
            self.docs.delete("1.0", "end")
            self.docs.insert("1.0", new)
            self._docs_auto = new

    def apply_work_fields(self, d):
        """Работы из акта/черновика: текст работ — в поле, «Помещение № … оси …» — в строку помещения."""
        works = d.get("works", "")
        loc = d.get("loc") or location_part(works)
        self.works.delete("1.0", "end")
        self.works.insert("1.0", work_part(works) if location_part(works) else works)
        self.loc_var.set(loc or (self.know.room_location(self.cur_room) if self.cur_room else ""))
        self.docs.delete("1.0", "end")
        self.docs.insert("1.0", d.get("docs", ""))
        self._docs_auto = d.get("docs", "")

    def step_act_number(self, step):
        value = self.act_no.get().strip()
        match = re.fullmatch(r"(\d+)(.*)", value)
        if not value:
            self.act_no.set("1")
        elif match:
            self.act_no.set(str(max(1, int(match[1]) + step)) + match[2])
        else:
            messagebox.showinfo("Номер акта", "Номер должен начинаться с числа.")

    def room_draw(self):
        room = self.cur_room
        self.room_info.configure(text="  ·  ".join(x for x in (
            self.know.room_kind(room),
            f"{self.know.room_floor(room)} этаж" if self.know.room_floor(room) else "") if x)
            if room else "Выберите помещение")

    def open_room_registry(self):
        RegistryDialog(self).q.set(self.cur_room)

    def room_stage(self, stage):
        self.room_build(self.know.typical_work(stage, self.cur_room))

    def room_next(self):
        if not self.cur_room:
            messagebox.showinfo("Помещение", "Сначала выберите помещение.")
            return
        work = self.know.next_stage(self.cur_room)
        if not work:
            messagebox.showinfo("Помещение", "По этому помещению все этапы закрыты актами.\n"
                                             "Нужен ещё акт — нажмите на этап или впишите работы вручную.")
            return
        self.room_build(work)

    def room_build(self, work):
        d = self.know.draft(self.cur_room, work)
        if d:
            self.apply_draft(d)

    # ---------- представители
    def signer_labels(self):
        return [rep_label(r) for r in self.signers]

    def rep_draw(self):
        for w in self.reps_frame.winfo_children():
            w.destroy()
        self.rows = []
        f = self.reps_frame
        f.columnconfigure(1, weight=1)
        for i, rep in enumerate(self.reps_data):
            row = {"on": tk.BooleanVar(value=rep.get("on", True)), "rep": dict(rep),
                   "var": tk.StringVar(value=rep_label(rep) if rep.get("role") else "")}
            self.rows.append(row)
            ttk.Checkbutton(f, variable=row["on"]).grid(row=i, column=0, padx=(0, 6), pady=2)
            cb = ttk.Combobox(f, textvariable=row["var"], values=self.signer_labels(),
                              state="readonly")
            cb.grid(row=i, column=1, sticky="ew", pady=2)
            cb.bind("<<ComboboxSelected>>", lambda e, row=row: self.rep_pick(row))
            row["cb"] = cb
            ttk.Button(f, text="↑", width=2, style="Icon.TButton",
                       command=lambda i=i: self.rep_move(i, -1)).grid(row=i, column=2)
            ttk.Button(f, text="↓", width=2, style="Icon.TButton",
                       command=lambda i=i: self.rep_move(i, 1)).grid(row=i, column=3)
            ttk.Button(f, text="×", width=2, style="Icon.TButton",
                       command=lambda i=i: self.rep_del(i)).grid(row=i, column=4)

    def rep_pick(self, row):
        i = row["cb"].current()
        if i >= 0:
            row["rep"] = dict(self.signers[i])

    def rep_read(self):
        self.reps_data = [{"on": r["on"].get(), **{k: r["rep"].get(k, "") for k in
                           ("role", "org", "position", "name")}} for r in self.rows]

    def rep_add(self):
        self.rep_read()
        self.reps_data.append({"on": True, "role": "", "org": "", "position": "", "name": ""})
        self.rep_draw()

    def rep_del(self, i):
        self.rep_read()
        del self.reps_data[i]
        self.rep_draw()

    def rep_move(self, i, d):
        self.rep_read()
        j = i + d
        if 0 <= j < len(self.reps_data):
            self.reps_data[i], self.reps_data[j] = self.reps_data[j], self.reps_data[i]
            self.rep_draw()

    def refresh_signer_lists(self):
        for r in self.rows:
            r["cb"].configure(values=self.signer_labels())

    def replace_rep(self, old, new):
        """Подписант изменён в базе — обновить уже выбранные строки."""
        for r in self.rows:
            if all(r["rep"].get(k) == old[k] for k in old):
                r["rep"] = dict(new)
                r["var"].set(rep_label(new))

    # ---------- материалы
    def old_materials(self, names):
        by = {m["name"]: m for m in self.mats}
        return " ".join(mat_text(by[n]) for n in names if n in by)

    def base_menu(self):
        m = tk.Menu(self, tearoff=0)
        base = self.settings.get("base_dir")
        m.add_command(label=f"Папка базы актов…  ({base})" if base else "Папка базы актов…",
                      command=self.choose_base)
        m.add_command(label="Открыть папку базы", command=lambda: self.open_path(base),
                      state="normal" if base else "disabled")
        m.add_command(label="Обновить базу из папки", command=lambda: self.scan_base(report=True),
                      state="normal" if base else "disabled")
        cdir = self.settings.get("cert_dir")
        m.add_separator()
        m.add_command(label=f"Папка сертификатов…  ({cdir})" if cdir else "Папка сертификатов…",
                      command=self.choose_certs)
        creg = self.settings.get("cert_registry")
        m.add_command(label=f"Реестр сертификатов (Excel)…  ({Path(creg).name})" if creg
                      else "Реестр сертификатов (Excel)…", command=self.choose_cert_registry)
        m.add_command(label="Обновить сертификаты", command=lambda: self.scan_certs(report=True),
                      state="normal" if (cdir or creg) else "disabled")
        m.add_separator()
        m.add_command(label="Импорт актов из другой папки…", command=self.import_acts)
        m.add_command(label="Импорт проекта (файл .json)…", command=self.import_project)
        m.add_separator()
        for scope, label in (("acts", "Очистить реестр актов…"),
                             ("certs", "Очистить реестр сертификатов…"),
                             ("all", "Очистить обе базы…")):
            m.add_command(label=label, command=lambda scope=scope: self.clear_database(scope))
        m.tk_popup(self.winfo_pointerx(), self.winfo_pointery())

    def clear_database(self, scope):
        titles = {"acts": "реестр актов", "certs": "реестр сертификатов", "all": "обе базы"}
        title = titles[scope]
        if not messagebox.askyesno("Очистка базы", f"Очистить {title}?\n\n"
                "Записи будут удалены из программы, источники импорта отключены.\n"
                "Файлы Word, PDF и Excel на диске останутся.\n"
                "Затем можно заново подключить папки через меню «База».", parent=self):
            return
        acts, certs = scope in ("acts", "all"), scope in ("certs", "all")
        settings = dict(self.settings)
        if acts:
            settings.pop("base_dir", None)
            settings["acts_cleared"] = True
        if certs:
            settings.pop("cert_dir", None)
            settings.pop("cert_registry", None)
        try:
            # Сначала отключаем источники, чтобы перезапуск не вернул записи.
            save_json(SETTINGS_FILE, settings)
            if acts:
                save_json(KNOW_FILE, [])
            if certs:
                save_json(CERT_FILE, [])
        except OSError as error:
            messagebox.showerror("Очистка базы", f"Не удалось сохранить очистку: {error}", parent=self)
            return
        self.settings.clear()
        self.settings.update(settings)
        if acts:
            self._acts_generation += 1
            self.know.recs.clear()
            self.room_refresh()
        if certs:
            self._certs_generation += 1
            self.certs.clear()
            self.update_cert_status()
        for window in self.winfo_children():
            if isinstance(window, (RegistryDialog, CertsDialog)):
                window.refresh()
            elif isinstance(window, SummaryDialog) and acts:
                window.destroy()
        self.flash_saved(f"Очищен {title}. Файлы сохранены.")

    # ---------- база актов в папке
    def choose_base(self):
        p = filedialog.askdirectory(title="Папка базы актов: здесь хранятся все акты по этажам и помещениям")
        if not p:
            return False
        self.settings["base_dir"] = p
        save_json(SETTINGS_FILE, self.settings)
        self.scan_base(report=True)
        return True

    # ---------- сертификаты
    def choose_certs(self):
        p = filedialog.askdirectory(title="Папка с сертификатами (с подпапками)")
        if p:
            self.settings["cert_dir"] = p
            save_json(SETTINGS_FILE, self.settings)
            self.scan_certs(report=True)

    def choose_cert_registry(self):
        p = filedialog.askopenfilename(title="Реестр сертификатов (Excel)", filetypes=[("Excel", "*.xlsx")])
        if p:
            self.settings["cert_registry"] = p
            save_json(SETTINGS_FILE, self.settings)
            self.scan_certs(report=True)

    def scan_certs(self, report=False):
        """Реестр Excel (номер, материал, вид, срок, ссылка на файл) + все файлы папки сертификатов."""
        folder, reg = self.settings.get("cert_dir"), self.settings.get("cert_registry")
        folder = folder if folder and Path(folder).exists() else None
        reg = reg if reg and Path(reg).exists() else None
        if not folder and not reg:
            return

        self._certs_generation += 1
        generation = self._certs_generation

        def work():
            res = []
            try:
                res = load_registry(reg) if reg else []
            except Exception:
                pass
            res = merge_certificates(res, scan_folder(folder) if folder else [], registry=reg)
            self.after(0, lambda: done(res))

        def done(res):
            if generation != self._certs_generation:
                return
            self.certs = res
            save_json(CERT_FILE, res)
            self.update_cert_status()
            if report:
                n = sum(1 for c in res if c["number"])
                lost = sum(1 for c in res if not Path(c["file"]).exists())
                messagebox.showinfo("Сертификаты", f"Документов: {len(res)}\nС номером: {n}" +
                                    (f"\nФайл не найден по ссылке: {lost}" if lost else ""))

        threading.Thread(target=work, daemon=True).start()

    def update_cert_status(self):
        """Количество документов в подключённой базе сертификатов."""
        if not hasattr(self, "cert_lbl"):
            return
        if not self.certs:
            self.cert_lbl.configure(text="сертификаты: папка не подключена (База ▾)"
                                    if not self.settings.get("cert_dir") else "сертификаты: в папке нет файлов")
            return
        self.cert_lbl.configure(text=f"сертификатов в базе: {len(self.certs)}  ·  открыть ›")

    @staticmethod
    def open_path(p):
        if p and Path(p).exists() and hasattr(os, "startfile"):
            os.startfile(p)

    def scan_base(self, report=False):
        """Читает все акты из папки базы в фоне и обновляет реестр, сводную и блок помещения."""
        base = self.settings.get("base_dir")
        if not base or not Path(base).exists():
            return
        self._acts_generation += 1
        generation = self._acts_generation
        self.base_info.configure(text="База: читаю папку…")

        def work():
            recs = import_folder(base)
            self.after(0, lambda: done(recs))

        def done(recs):
            if generation != self._acts_generation:
                return
            for r in recs:
                r["source"] = "папка базы"
            new = [r for r in recs if self.know.upsert(r)]
            self.save_know()
            self.room_refresh()
            self.base_info.configure(text=f"База: {base}  ·  актов в папке: {len(recs)}")
            if report:
                messagebox.showinfo("База актов", f"Актов в папке: {len(recs)}\nНовых в реестре: {len(new)}")

        threading.Thread(target=work, daemon=True).start()

    def import_project(self):
        p = filedialog.askopenfilename(title="Файл проекта", filetypes=[("Проект", "*.json")])
        if not p:
            return
        proj = load_json(p, {})
        if not proj.get("rooms"):
            messagebox.showerror("Проект", "Это не файл проекта.")
            return
        cur = normalize_project(load_json(PROJ_FILE, {"rooms": {}}))
        cur["rooms"].update(normalize_project(proj)["rooms"])   # новые альбомы дополняют прежние
        save_json(PROJ_FILE, cur)
        self.know.project = cur
        self.room_refresh()
        messagebox.showinfo("Проект", f'Загружено помещений: {len(proj["rooms"])}\n'
                                      f'Всего в проекте: {len(cur["rooms"])}')

    def save_project_data(self):
        save_json(PROJ_FILE, self.know.project)

    def import_acts(self):
        folder = filedialog.askdirectory(title="Папка с актами (.docx, включая подпапки)")
        if not folder:
            return
        self.config(cursor="watch")
        self.update()
        try:
            recs = import_folder(folder)
        finally:
            self.config(cursor="")
        added = [r for r in recs if self.know.upsert(r)]
        self.save_know()
        self.room_refresh()
        messagebox.showinfo("Импорт актов", f"Прочитано актов: {len(recs)}\nНовых в базе: {len(added)}\n"
                                            f"Остальные обновлены (даты, подписанты).")

    def save_know(self):
        save_json(KNOW_FILE, self.know.recs)

    def learn(self, d, path):
        """Сформированный акт — в реестр и в базу подсказок."""
        rec = {k: d[k] for k in ("act_no", "works", "docs", "next_works", "start", "end")}
        rec.update(act_type=d.get("act_type", "АОСР"), materials=d["materials_text"], file=str(path), source="сформирован", certs=d.get("certs", []),
                   signers=[r["name"] for r in d["reps"] if r.get("on", True) and r.get("name")])
        self.know.upsert(rec)
        self.save_know()

    def apply_draft(self, d):
        """Черновик из «Следующего акта» — в поля формы; подписанты остаются как есть."""
        cur = self.collect()
        self.apply({**cur, **{k: v for k, v in d.items() if k in DEFAULT}, "certs": [],
                    "loc": location_part(d.get("works", "")) or cur["loc"]})
        self.flash_saved(f"✦  Черновик по акту № {d.get('template', '?')}")

    def apply_record(self, r):
        """Акт из реестра — в форму (например, чтобы сделать похожий)."""
        cur = self.collect()
        self.apply({**cur, "act_no": r.get("act_no", ""), "works": r.get("works", ""),
                    "docs": r.get("docs", ""), "materials_text": r.get("materials", ""),
                    "next_works": r.get("next_works", ""), "start": r.get("start", ""),
                    "end": r.get("end", ""), "loc": location_part(r.get("works", "")),
                    "certs": r.get("certs", [])})

    def open_materials(self):
        MaterialsDialog(self)

    # ---------- данные
    def collect(self):
        self.rep_read()
        g = lambda t: cap(t.get("1.0", "end"))
        return {"room": self.cur_room, "act_no": self.act_no.get().strip(), "works": g(self.works),
                "loc": self.loc_var.get().strip(), "docs": g(self.docs),
                "certs": [],
                "materials_text": g(self.materials),
                "start": self.start.get().strip(), "end": self.end.get().strip(),
                "next_works": g(self.next_works),
                "reps": [r for r in self.reps_data if r["role"] or r["name"] or r["org"]]}

    def apply(self, d):
        d = {**DEFAULT, **d}
        self.act_no.set(d["act_no"])
        if d.get("materials_sel") and not d.get("materials_text"):
            d["materials_text"] = self.old_materials(d["materials_sel"])
        for t, k in ((self.next_works, "next_works"), (self.materials, "materials_text")):
            t.delete("1.0", "end")
            t.insert("1.0", d[k])
        self.start.set(d["start"])
        self.end.set(d["end"])
        self.reps_data = [dict(r) for r in d["reps"]]
        self.rep_draw()
        keys = self.know.keys({"works": d["works"] + " " + d.get("loc", "")})
        room = (keys[0] if keys else "") or d.get("room")
        if room and hasattr(self, "room_cb"):
            self.cur_room = room
            self.room_refresh()
        if hasattr(self, "loc_var"):
            self.apply_work_fields(d)
        if hasattr(self, "cert_lbl"):
            self.update_cert_status()

    def open_project(self):
        p = filedialog.askopenfilename(filetypes=[("Проект акта", "*.json")])
        if p:
            self.apply(load_json(p, {}))

    def save_project(self):
        p = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("Проект акта", "*.json")],
                                         initialfile=f"akt_{self.act_no.get()}.json")
        if p:
            save_json(p, self.collect())
            self.flash_saved(f"✓  Проект сохранён: {Path(p).name}")

    def make(self, act_type="АОСР"):
        d = self.collect()
        d["act_type"] = act_type
        d["works"] = self.full_works()                 # в акт — с помещением
        if not d["works"]:
            messagebox.showwarning("Акт", "Заполните предъявленные работы.")
            return
        d["materials"] = [d["materials_text"]]
        if not self.run_checks(d):
            return
        base = self.settings.get("base_dir")
        if not base and not (messagebox.askokcancel(
                "Папка базы актов", "Выберите папку базы актов. Программа будет сама раскладывать акты "
                                    "по этажам и помещениям и давать имена файлам.") and self.choose_base()):
            return
        base = self.settings["base_dir"]
        p = self.know.file_path(d, base, hint=self.cur_room)
        if p.exists() and not messagebox.askyesno("Файл уже есть", f"{p.name}\nуже есть в базе. Заменить?"):
            return
        p.parent.mkdir(parents=True, exist_ok=True)
        try:
            generate(d, p)
        except PermissionError:
            messagebox.showerror("Ошибка", "Файл открыт в Word. Закройте его и повторите.")
            return
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))
            return
        save_json(LAST_FILE, self.collect())
        self.learn(d, p)
        self.last_folder = str(p.parent)
        self.flash_saved(f"✓  {p.parent.name} / {p.name}")
        self.room_refresh()

    def run_checks(self, d):
        """Проверки перед формированием: ошибки — стоп, предупреждения — спросить."""
        if not d["reps"] or not any(r.get("on", True) for r in d["reps"]):
            messagebox.showerror("Проверка акта", "✕  Не выбран ни один представитель.")
            return False
        errors, warns = self.know.check_act(self.cur_room, d["works"], d["start"], d["end"],
                                            d["act_no"], d["docs"])
        if errors:
            messagebox.showerror("Проверка акта", "Исправьте, чтобы сформировать акт:\n\n" +
                                 "\n".join("✕  " + e for e in errors) +
                                 ("\n\nЕщё замечания:\n" + "\n".join("•  " + w for w in warns) if warns else ""))
            return False
        if warns:
            return messagebox.askyesno("Проверка акта", "Замечания:\n\n" + "\n".join("•  " + w for w in warns) +
                                       "\n\nВсё равно сформировать акт?", icon="warning")
        return True

    def flash_saved(self, text):
        """Галочка рядом с кнопкой вместо всплывающего окна; гаснет сама."""
        self.saved_lbl.configure(text=text)
        if getattr(self, "_saved_job", None):
            self.after_cancel(self._saved_job)
        self._saved_job = self.after(6000, lambda: self.saved_lbl.configure(text=""))

    def on_close(self):
        save_json(LAST_FILE, self.collect())
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
