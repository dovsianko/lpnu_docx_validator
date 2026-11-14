"""Графічний інтерфейс (tkinter — входить у стандартний Python).

Три екрани, як у макеті:
  1. Головний — перетягнути роботи й натиснути «Перевірити».
  2. Результати — список робіт із позначками; зауваження згруповані за темами.
  3. Вимоги — картки з людськими підсумками; редагується лише одна картка за раз.
Регулярні вирази й рівні окремих правил — у вікні «Для досвідчених».
Перетягування файлів працює, якщо встановлено tkinterdnd2 (необов'язково).
"""

from __future__ import annotations

import queue
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Optional

import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk

from . import __version__
from .gui_logic import (CARDS, SEV_LABELS, SEVERITY_CHOICES, apply_form, card_summary, choice_labels,
                        clean_topics, errors_text, format_value, group_by_topic, issue_place, load_state, open_path,
                        outcome_badge, plural, remarks_text, reveal_path, rules_by_group, save_state, search_text,
                        sections_in_order, test_regex, user_copy_name, user_profile_path)
from .settings import (DEFAULT_PROFILE_ID, GROUPS, PARAM_BY_KEY, RULE_BY_ID, SECTION_TITLES, ConfigError, Param, Settings,
                       default_settings, find_default_config, list_profiles, load_settings_file, save_settings)

try:  # необов'язково: перетягування файлів у вікно
    from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore
except Exception:  # pragma: no cover
    TkinterDnD = None
    DND_FILES = None

C = {
    "bg": "#F6F6F4", "card": "#FFFFFF", "line": "#E4E4E0", "ink": "#1A1A1A", "mute": "#5B5B57",
    "blue": "#1F4FC2", "blue_dark": "#163A91", "blue_off": "#9DB0E3", "dash": "#B9C3DA", "hover": "#F0F3FB",
    "red": "#B42318", "orange": "#8A3B00", "orange_bg": "#FDEBD3", "green": "#05603A", "green_bg": "#DCF5E7",
}
BADGE = {"error": ("#FFFFFF", C["red"]), "warning": (C["orange"], C["orange_bg"]), "ok": (C["green"], C["green_bg"])}
SEV_DOT = {"ERROR": C["red"], "WARNING": "#C4610A", "INFO": "#8A8A85"}
MAX_WIDTH = 960
PER_RULE = 3  # скільки однакових зауважень показувати до «показати ще»


# ---------------------------------------------------------------------------
# Дрібні віджети
# ---------------------------------------------------------------------------

class Fonts:
    def __init__(self, root: tk.Misc) -> None:
        try:
            families = set(tkfont.families(root))
        except Exception:
            families = set()
        fam = next((f for f in ("Segoe UI", "Inter", "Helvetica Neue", "Ubuntu", "DejaVu Sans") if f in families), "TkDefaultFont")
        self.family = fam
        self.body = (fam, 10)
        self.small = (fam, 9)
        self.bold = (fam, 10, "bold")
        self.title = (fam, 13, "bold")
        self.h2 = (fam, 16, "bold")
        self.drop = (fam, 15, "bold")
        self.button = (fam, 11, "bold")
        self.link = (fam, 10)
        self.link_u = (fam, 10, "underline")


F: Fonts  # ініціалізується в App


def link(parent: tk.Misc, text: str, command: Callable[[], Any], bg: str = C["bg"], color: str = C["blue"],
         font: Any = None) -> tk.Label:
    lab = tk.Label(parent, text=text, fg=color, bg=bg, cursor="hand2", font=font or F.link, takefocus=1)
    lab.bind("<Button-1>", lambda e: command())
    lab.bind("<Return>", lambda e: command())
    base = font or F.link
    under = (base[0], base[1], "underline") if isinstance(base, tuple) else F.link_u
    lab.bind("<Enter>", lambda e: lab.configure(font=under))
    lab.bind("<Leave>", lambda e: lab.configure(font=base))
    return lab


def primary_button(parent: tk.Misc, text: str, command: Callable[[], Any]) -> tk.Button:
    return tk.Button(parent, text=text, command=command, bg=C["blue"], fg="#FFFFFF", activebackground=C["blue_dark"],
                     activeforeground="#FFFFFF", disabledforeground="#EEF1FA", relief="flat", bd=0, highlightthickness=0,
                     font=F.button, padx=22, pady=9, cursor="hand2")


def secondary_button(parent: tk.Misc, text: str, command: Callable[[], Any], bg: str = C["card"]) -> tk.Button:
    return tk.Button(parent, text=text, command=command, bg=bg, fg=C["ink"], activebackground=C["hover"],
                     relief="flat", bd=0, highlightthickness=1, highlightbackground="#CFCFCA", highlightcolor="#CFCFCA",
                     font=F.body, padx=14, pady=7, cursor="hand2")


def set_enabled(btn: tk.Button, on: bool) -> None:
    btn.configure(state="normal" if on else "disabled", bg=C["blue"] if on else C["blue_off"],
                  cursor="hand2" if on else "arrow")


def card(parent: tk.Misc, selected: bool = False) -> tk.Frame:
    return tk.Frame(parent, bg=C["card"], highlightthickness=2 if selected else 1,
                    highlightbackground=C["blue"] if selected else C["line"], highlightcolor=C["blue"] if selected else C["line"])


def badge(parent: tk.Misc, text: str, tone: str) -> tk.Label:
    fg, bg = BADGE[tone]
    return tk.Label(parent, text=text, fg=fg, bg=bg, font=(F.family, 9, "bold"), padx=8, pady=1)


class ScrollFrame(tk.Frame):
    """Прокручувана область із внутрішнім фреймом ``inner``."""

    def __init__(self, master: Any, bg: str = C["bg"]) -> None:
        super().__init__(master, bg=bg)
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0, bg=bg)
        self.vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.pack(side="left", fill="both", expand=True)
        self.vsb.pack(side="right", fill="y")
        self.inner.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>", lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        self.bind_all("<MouseWheel>", self._on_wheel, add="+")
        self.bind_all("<Button-4>", lambda e: self._on_wheel(e, -3), add="+")
        self.bind_all("<Button-5>", lambda e: self._on_wheel(e, 3), add="+")

    def _on_wheel(self, e: Any, step: Optional[int] = None) -> None:
        try:
            w = self.winfo_containing(e.x_root, e.y_root)
        except Exception:
            return
        if w is None or not str(w).startswith(str(self)) or not self.winfo_ismapped() or isinstance(w, tk.Text):
            return
        if step is None:
            step = -(e.delta if sys.platform == "darwin" else e.delta // 120)
        self.canvas.yview_scroll(step, "units")

    def to_top(self) -> None:
        self.canvas.yview_moveto(0)


def centered(parent: tk.Misc, bg: str = C["bg"]) -> tk.Frame:
    """Колонка шириною до MAX_WIDTH посередині (атрибут ``inner``)."""
    outer = tk.Frame(parent, bg=bg)
    inner = tk.Frame(outer, bg=bg)
    inner.pack(fill="both", expand=True, padx=24)

    def resize(e: Any) -> None:
        inner.pack_configure(padx=max(24, (e.width - MAX_WIDTH) // 2))
    outer.bind("<Configure>", resize)
    outer.inner = inner  # type: ignore[attr-defined]
    return outer


class Field:
    """Поле форми для одного параметра: віджет + get/set."""

    def __init__(self, parent: tk.Misc, p: Param, bg: str = C["card"], show_label: bool = True, wide: bool = False) -> None:
        self.p = p
        self.frame = tk.Frame(parent, bg=bg)
        if p.type == "bool":
            var: Any = tk.BooleanVar()
            w: Any = tk.Checkbutton(self.frame, text=p.label if show_label else "так", variable=var, bg=bg, activebackground=bg,
                                    font=F.body, anchor="w", justify="left", wraplength=230, highlightthickness=0)
            w.pack(anchor="w")
            self.get, self.set = var.get, var.set
            self.widget = w
            return
        if show_label:
            tk.Label(self.frame, text=p.label, bg=bg, fg=C["mute"], font=F.small, anchor="w", justify="left",
                     wraplength=280).pack(anchor="w", pady=(0, 3))
        if p.type == "choice":
            var = tk.StringVar()
            w = ttk.Combobox(self.frame, textvariable=var, values=list(choice_labels(p).values()), state="readonly",
                             width=30 if wide else 22)
            self.get, self.set = var.get, var.set
        elif p.type in {"list", "regex_list", "float_list"}:
            txt = tk.Text(self.frame, height=6 if p.type == "regex_list" else 3, width=70 if wide else 26, wrap="none",
                          undo=True, font=F.body, relief="solid", bd=1, highlightthickness=0)

            def get(t: tk.Text = txt) -> str:
                return t.get("1.0", "end").strip()

            def set_(v: Any, t: tk.Text = txt) -> None:
                t.delete("1.0", "end")
                t.insert("1.0", v)
            self.get, self.set = get, set_
            w = txt
        else:
            var = tk.StringVar()
            if p.type in {"float", "int"}:
                inc = 1 if p.type == "int" else (0.05 if (p.max or 10) <= 10 else 0.5)
                w = ttk.Spinbox(self.frame, textvariable=var, width=12, from_=p.min if p.min is not None else -1e9,
                                to=p.max if p.max is not None else 1e9, increment=inc)
            else:
                w = ttk.Entry(self.frame, textvariable=var, width=72 if p.type == "regex" else (40 if wide else 26))
            self.get, self.set = var.get, var.set
        w.pack(anchor="w", fill="x" if (p.type in {"regex", "str"} and wide) else "none")
        self.widget = w
        if p.nullable:
            tk.Label(self.frame, text="порожньо — не перевіряти", bg=bg, fg=C["mute"], font=F.small).pack(anchor="w")


class Header(tk.Frame):
    """Верхній рядок: ліворуч назва (і «назад»), праворуч «Вимоги: … · змінити»."""

    def __init__(self, parent: tk.Misc, app: "App", title: str, back: Optional[tuple[str, Callable[[], None]]] = None,
                 show_profile: bool = True) -> None:
        super().__init__(parent, bg=C["bg"])
        left = tk.Frame(self, bg=C["bg"])
        left.pack(side="left")
        if back:
            link(left, back[0], back[1]).pack(side="left", padx=(0, 16))
        tk.Label(left, text=title, bg=C["bg"], fg=C["ink"], font=F.title).pack(side="left")
        self.right = tk.Frame(self, bg=C["bg"])
        self.right.pack(side="right")
        self.profile_label: Optional[tk.Label] = None
        if show_profile:
            tk.Label(self.right, text="Вимоги: ", bg=C["bg"], fg=C["mute"], font=F.body).pack(side="left")
            self.profile_label = tk.Label(self.right, text="", bg=C["bg"], fg=C["ink"], font=F.bold)
            self.profile_label.pack(side="left")
            tk.Label(self.right, text=" · ", bg=C["bg"], fg=C["mute"], font=F.body).pack(side="left")
            link(self.right, "змінити", lambda: app.show("requirements")).pack(side="left")

    def update_profile(self, name: str, dirty: bool) -> None:
        if self.profile_label is not None:
            self.profile_label.configure(text=name + (" (змінено)" if dirty else ""))


# ---------------------------------------------------------------------------
# Екран 1. Головний
# ---------------------------------------------------------------------------

class HomeScreen(tk.Frame):
    def __init__(self, parent: tk.Misc, app: "App") -> None:
        super().__init__(parent, bg=C["bg"])
        self.app = app
        col = centered(self)
        col.pack(fill="both", expand=True, pady=(20, 16))
        body = col.inner  # type: ignore[attr-defined]
        self.header = Header(body, app, "Перевірка оформлення")
        self.header.pack(fill="x", pady=(0, 18))

        self.drop = tk.Canvas(body, height=250, bg=C["bg"], highlightthickness=0, cursor="hand2")
        self.drop.pack(fill="x")
        self.drop.bind("<Configure>", lambda e: self._draw_drop())
        self.drop.bind("<Button-1>", self._drop_click)
        self.drop.bind("<Enter>", lambda e: self._draw_drop(hover=True))
        self.drop.bind("<Leave>", lambda e: self._draw_drop())
        if TkinterDnD is not None:
            self.drop.drop_target_register(DND_FILES)  # type: ignore[attr-defined]
            self.drop.dnd_bind("<<Drop>>", lambda e: app.add_paths([Path(p) for p in app.root.tk.splitlist(e.data)]))  # type: ignore[attr-defined]

        self.files_box = tk.Frame(body, bg=C["bg"])
        self.files_box.pack(fill="x", pady=(14, 0))

        bottom = tk.Frame(body, bg=C["bg"])
        bottom.pack(fill="x", pady=(14, 0))
        self.more_link = link(bottom, "Додатково: звіти й куди зберегти ▸", self.toggle_more, color=C["mute"])
        self.more_link.pack(side="left")
        self.run_btn = primary_button(bottom, "Додайте роботи", app.run_check)
        self.run_btn.pack(side="right")

        self.more = tk.Frame(body, bg=C["bg"])
        st = app.state.get("formats", {})
        self.fmt = {k: tk.BooleanVar(value=st.get(k, d)) for k, d in
                    (("html", True), ("docx", True), ("txt", False), ("summary", False))}
        for k, label in (("docx", "DOCX з примітками для студента"), ("html", "HTML-звіт"), ("txt", "Текстовий звіт (.txt)"),
                         ("summary", "Зведена таблиця Excel по всіх роботах")):
            tk.Checkbutton(self.more, text=label, variable=self.fmt[k], bg=C["bg"], activebackground=C["bg"], font=F.body,
                           highlightthickness=0).pack(anchor="w")
        row = tk.Frame(self.more, bg=C["bg"])
        row.pack(fill="x", pady=(6, 0))
        tk.Label(row, text="Зберігати звіти:", bg=C["bg"], fg=C["mute"], font=F.body).pack(side="left")
        self.out_dir = tk.StringVar(value=app.state.get("out_dir", ""))
        self.out_label = tk.Label(row, text="", bg=C["bg"], fg=C["ink"], font=F.body)
        self.out_label.pack(side="left", padx=6)
        link(row, "змінити", self.choose_out_dir).pack(side="left")
        self.reset_out = link(row, "повернути «поруч із роботами»", lambda: (self.out_dir.set(""), self._update_out()), color=C["mute"])
        self._update_out()
        self.more_open = False

        self.progress_box = tk.Frame(body, bg=C["bg"])
        self.progress_label = tk.Label(self.progress_box, text="", bg=C["bg"], fg=C["ink"], font=F.body)
        self.progress_label.pack(side="left")
        link(self.progress_box, "Зупинити", app.cancel.set, color=C["mute"]).pack(side="right")
        self.progress = ttk.Progressbar(self.progress_box, mode="determinate", length=260)
        self.progress.pack(side="right", padx=12)
        self.refresh()

    def _draw_drop(self, hover: bool = False) -> None:
        c = self.drop
        c.delete("all")
        w, h = max(c.winfo_width(), 200), int(c.cget("height"))
        r, d = 16, 2
        fill = C["hover"] if hover else C["card"]
        corners = ((d, d, d + 2 * r, d + 2 * r, 90), (w - d - 2 * r, d, w - d, d + 2 * r, 0),
                   (d, h - d - 2 * r, d + 2 * r, h - d, 180), (w - d - 2 * r, h - d - 2 * r, w - d, h - d, 270))
        for x0, y0, x1, y1, start in corners:
            c.create_arc(x0, y0, x1, y1, start=start, extent=90, fill=fill, outline=fill)
        c.create_rectangle(d + r, d, w - d - r, h - d, fill=fill, outline=fill)
        c.create_rectangle(d, d + r, w - d, h - d - r, fill=fill, outline=fill)
        dash = (7, 5)
        for coords in ((d + r, d, w - d - r, d), (d + r, h - d, w - d - r, h - d), (d, d + r, d, h - d - r), (w - d, d + r, w - d, h - d - r)):
            c.create_line(*coords, fill=C["dash"], width=2, dash=dash)
        for x0, y0, x1, y1, start in corners:
            c.create_arc(x0, y0, x1, y1, start=start, extent=90, style="arc", outline=C["dash"], width=2)
        cx, cy = w // 2, h // 2 - 34
        c.create_polygon(cx - 16, cy - 22, cx + 6, cy - 22, cx + 16, cy - 12, cx + 16, cy + 22, cx - 16, cy + 22,
                         fill=fill, outline=C["blue"], width=2, joinstyle="round")
        c.create_line(cx + 6, cy - 22, cx + 6, cy - 12, cx + 16, cy - 12, fill=C["blue"], width=2)
        c.create_line(cx, cy + 12, cx, cy - 2, fill=C["blue"], width=2)
        c.create_line(cx - 6, cy + 4, cx, cy - 2, cx + 6, cy + 4, fill=C["blue"], width=2)
        title = "Перетягніть роботи сюди" if TkinterDnD is not None else "Додайте роботи для перевірки"
        c.create_text(cx, cy + 50, text=title, font=F.drop, fill=C["ink"])
        y = cy + 80
        c.create_text(cx, y, text="файли .docx або цілу папку", font=F.body, fill=C["mute"], anchor="e", tags=("t1",))
        c.create_text(cx, y, text="   ·   ", font=F.body, fill=C["mute"], anchor="w", tags=("sep",))
        x = (c.bbox("sep") or (0, 0, cx + 20, 0))[2]
        c.create_text(x, y, text="вибрати файли", font=F.link_u, fill=C["blue"], anchor="w", tags=("files",))
        x = (c.bbox("files") or (0, 0, x + 90, 0))[2]
        c.create_text(x, y, text="   ·   ", font=F.body, fill=C["mute"], anchor="w", tags=("sep2",))
        x = (c.bbox("sep2") or (0, 0, x + 20, 0))[2]
        c.create_text(x, y, text="вибрати папку", font=F.link_u, fill=C["blue"], anchor="w", tags=("folder",))

    def _drop_click(self, e: Any) -> None:
        hit = self.drop.find_overlapping(e.x - 2, e.y - 2, e.x + 2, e.y + 2)
        tags = {t for i in hit for t in self.drop.gettags(i)}
        if "folder" in tags:
            self.app.add_folder()
        else:
            self.app.add_files()

    def refresh(self) -> None:
        for w in self.files_box.winfo_children():
            w.destroy()
        files = self.app.files
        shown = files if len(files) <= 8 else files[:7]
        for f in shown:
            row = card(self.files_box)
            row.pack(fill="x", pady=(0, 6))
            tk.Label(row, text=f.name, bg=C["card"], fg=C["ink"], font=F.body, anchor="w").pack(side="left", padx=14, pady=9)
            link(row, "Прибрати", lambda f=f: self.app.remove_file(f), bg=C["card"], color=C["mute"]).pack(side="right", padx=14)
        if len(files) > len(shown):
            more = tk.Frame(self.files_box, bg=C["bg"])
            more.pack(fill="x")
            tk.Label(more, text=f"… і ще {len(files) - len(shown)}", bg=C["bg"], fg=C["mute"], font=F.body).pack(side="left", padx=4)
            link(more, "прибрати всі", self.app.clear_files, color=C["mute"]).pack(side="right", padx=14)
        n = len(files)
        if n == 0:
            self.run_btn.configure(text="Додайте роботи")
        elif n == 1:
            self.run_btn.configure(text="Перевірити роботу")
        else:
            self.run_btn.configure(text=f"Перевірити {plural(n, 'роботу', 'роботи', 'робіт')}")
        set_enabled(self.run_btn, n > 0 and not self.app.running)

    def toggle_more(self) -> None:
        self.more_open = not self.more_open
        if self.more_open:
            self.more.pack(fill="x", pady=(10, 0))
            self.more_link.configure(text="Додатково: звіти й куди зберегти ▾")
        else:
            self.more.pack_forget()
            self.more_link.configure(text="Додатково: звіти й куди зберегти ▸")

    def choose_out_dir(self) -> None:
        d = filedialog.askdirectory(parent=self.app.root, title="Куди зберігати звіти")
        if d:
            self.out_dir.set(d)
            self._update_out()

    def _update_out(self) -> None:
        v = self.out_dir.get().strip()
        self.out_label.configure(text=v if v else "поруч із роботами")
        if v:
            self.reset_out.pack(side="left", padx=(12, 0))
        else:
            self.reset_out.pack_forget()

    def set_running(self, running: bool, total: int = 0) -> None:
        if running:
            self.progress.configure(maximum=max(total, 1), value=0)
            self.progress_label.configure(text="Готуюся…")
            self.progress_box.pack(fill="x", pady=(14, 0))
        else:
            self.progress_box.pack_forget()
        self.refresh()

    def set_progress(self, k: int, n: int, name: str) -> None:
        self.progress.configure(value=k - 1)
        self.progress_label.configure(text=f"Перевіряю {k} з {n}: {name}")


# ---------------------------------------------------------------------------
# Екран 2. Результати
# ---------------------------------------------------------------------------

class _IssueView:
    def __init__(self, issue: Any, severity: str) -> None:
        self.issue, self.severity = issue, severity
        self.rule, self.message, self.location, self.details = issue.rule, issue.message, issue.location, issue.details


class ResultsScreen(tk.Frame):
    def __init__(self, parent: tk.Misc, app: "App") -> None:
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self.selected = 0
        self.show_info = tk.BooleanVar(value=False)
        self.wrap_labels: list[tk.Label] = []
        self.outcomes: list[Any] = []
        top = tk.Frame(self, bg=C["bg"])
        top.pack(fill="x", padx=28, pady=(20, 12))
        self.header = Header(top, app, "Результати", back=("← Нова перевірка", lambda: app.show("home")))
        self.header.pack(fill="x")
        again = link(self.header.right, "Перевірити ще раз", app.recheck)
        again.pack(side="left", padx=(0, 18), before=self.header.right.winfo_children()[0])

        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True, padx=28, pady=(0, 12))
        self.nav = ScrollFrame(body)
        self.nav.configure(width=300)
        self.nav.pack(side="left", fill="y")
        self.nav.pack_propagate(False)
        self.content = ScrollFrame(body)
        self.content.pack(side="left", fill="both", expand=True, padx=(18, 0))
        self.content.bind("<Configure>", lambda e: self._rewrap(e.width))

    def show_outcomes(self, outcomes: list[Any]) -> None:
        self.outcomes = outcomes
        first_bad = next((k for k, o in enumerate(outcomes) if o.result.errors or o.result.fatal), 0)
        self.select(first_bad)

    def _nav(self) -> None:
        for w in self.nav.inner.winfo_children():
            w.destroy()
        for k, o in enumerate(self.outcomes):
            row = card(self.nav.inner, selected=k == self.selected)
            row.pack(fill="x", pady=(0, 8), padx=(0, 6))
            text, tone = outcome_badge(o.result)
            name = o.result.path.stem
            lab = tk.Label(row, text=name if len(name) <= 24 else name[:23] + "…", bg=C["card"], fg=C["ink"], font=F.body,
                           anchor="w", cursor="hand2")
            lab.pack(side="left", padx=(12, 6), pady=10)
            b = badge(row, text, tone)
            b.pack(side="right", padx=10)
            for w in (row, lab, b):
                w.bind("<Button-1>", lambda e, k=k: self.select(k))

    def select(self, k: int) -> None:
        if not self.outcomes:
            return
        self.selected = max(0, min(k, len(self.outcomes) - 1))
        self._nav()
        self.render()

    def render(self) -> None:
        if not self.outcomes:
            return
        inner = self.content.inner
        for w in inner.winfo_children():
            w.destroy()
        self.wrap_labels = []
        o = self.outcomes[self.selected]
        r = o.result
        head = tk.Frame(inner, bg=C["bg"])
        head.pack(fill="x", pady=(0, 12))
        tl = tk.Frame(head, bg=C["bg"])
        tl.pack(side="left", fill="x", expand=True)
        title = tk.Label(tl, text=r.path.stem, bg=C["bg"], fg=C["ink"], font=F.h2, anchor="w", justify="left")
        title.pack(anchor="w")
        self.wrap_labels.append(title)
        issues = self._issues(r)
        n_err = sum(1 for i in issues if i.severity == "ERROR")
        n_warn = sum(1 for i in issues if i.severity == "WARNING")
        sub = r.fatal or (f"{errors_text(n_err)} · {remarks_text(n_warn)}" if (n_err or n_warn) else "Формальних проблем не знайдено")
        tk.Label(tl, text=sub, bg=C["bg"], fg=C["mute"], font=F.body, anchor="w").pack(anchor="w")
        report = o.outputs.get("html") or o.outputs.get("txt")
        if report:
            link(tl, "Повний звіт", lambda: self.app.open_file(report)).pack(anchor="w", pady=(4, 0))
        btns = tk.Frame(head, bg=C["bg"])
        btns.pack(side="right", anchor="n")
        if not r.fatal:
            primary_button(btns, "DOCX з примітками для студента", lambda: self.app.student_docx(o)).pack(side="left")
        secondary_button(btns, "Відкрити роботу", lambda: self.app.open_file(r.path), bg=C["bg"]).pack(side="left", padx=(8, 0))

        groups = group_by_topic(issues, self.show_info.get())
        first_open = next((tid for tid, _, items in groups if any(i.severity == "ERROR" for i in items)),
                          groups[0][0] if groups else None)
        for tid, ttitle, items in groups:
            TopicSection(inner, self, ttitle, items, open_=tid == first_open).pack(fill="x", pady=(0, 10), padx=(0, 6))
        foot = tk.Frame(inner, bg=C["bg"])
        foot.pack(fill="x", pady=(4, 0))
        clean = clean_topics(issues, self.app.settings) if not r.fatal else []
        if clean:
            lab = tk.Label(foot, text="Без зауважень: " + ", ".join(clean) + ".", bg=C["bg"], fg=C["mute"], font=F.body,
                           anchor="w", justify="left")
            lab.pack(anchor="w")
            self.wrap_labels.append(lab)
        tk.Checkbutton(foot, text="Показувати довідкові повідомлення", variable=self.show_info, command=self.render,
                       bg=C["bg"], activebackground=C["bg"], fg=C["mute"], font=F.small,
                       highlightthickness=0).pack(anchor="w", pady=(6, 0))
        self.content.to_top()
        self._rewrap(self.content.winfo_width())

    def _issues(self, r: Any) -> list[Any]:
        """Зауваження з урахуванням поточних рівнів правил (щойно вимкнене зникає одразу)."""
        out = []
        for i in r.issues:
            sev = self.app.settings.sev(i.rule) if i.rule in RULE_BY_ID else i.severity
            if sev != "OFF":
                out.append(_IssueView(i, sev))
        return out

    def _rewrap(self, width: int) -> None:
        wl = max(280, width - 90)
        for lab in self.wrap_labels:
            try:
                lab.configure(wraplength=wl)
            except tk.TclError:
                pass


class TopicSection(tk.Frame):
    """Тема зауважень: заголовок, що розгортається; рядки будуються при першому відкритті."""

    def __init__(self, parent: tk.Misc, screen: ResultsScreen, title: str, items: list[Any], open_: bool) -> None:
        super().__init__(parent, bg=C["card"], highlightthickness=1, highlightbackground=C["line"], highlightcolor=C["line"])
        self.screen, self.items, self.is_open, self.built = screen, items, False, False
        self.head = tk.Frame(self, bg=C["card"], cursor="hand2")
        self.head.pack(fill="x", padx=16, pady=10)
        self.arrow = tk.Label(self.head, text="▸", bg=C["card"], fg=C["mute"], font=F.bold)
        self.arrow.pack(side="left")
        tk.Label(self.head, text=title, bg=C["card"], fg=C["ink"], font=(F.family, 11, "bold")).pack(side="left", padx=(6, 0))
        n_err = sum(1 for i in items if i.severity == "ERROR")
        n_warn = sum(1 for i in items if i.severity == "WARNING")
        parts = []
        if n_err:
            parts.append((errors_text(n_err), C["red"]))
        if n_warn:
            parts.append((remarks_text(n_warn), C["orange"]))
        if not parts:
            parts.append((plural(len(items), "повідомлення", "повідомлення", "повідомлень"), C["mute"]))
        for text, col in parts:
            tk.Label(self.head, text=f" · {text}", bg=C["card"], fg=col, font=F.body).pack(side="left")
        for w in [self.head, *self.head.winfo_children()]:
            w.bind("<Button-1>", lambda e: self.toggle())
        self.body = tk.Frame(self, bg=C["card"])
        if open_:
            self.toggle()

    def toggle(self) -> None:
        self.is_open = not self.is_open
        self.arrow.configure(text="▾" if self.is_open else "▸")
        if self.is_open:
            if not self.built:
                self._build()
            self.body.pack(fill="x", padx=16, pady=(0, 8))
        else:
            self.body.pack_forget()

    def _build(self) -> None:
        self.built = True
        by_rule: dict[str, list[Any]] = {}
        for i in self.items:
            by_rule.setdefault(i.rule, []).append(i)
        for rule, lst in by_rule.items():
            for i in lst[:PER_RULE]:
                self._row(self.body, i)
            if len(lst) > PER_RULE:
                rest = lst[PER_RULE:]
                holder = tk.Frame(self.body, bg=C["card"])
                holder.pack(fill="x")
                title = RULE_BY_ID[rule].title.lower() if rule in RULE_BY_ID else rule
                text = f"Показати ще {plural(len(rest), 'таке', 'такі', 'таких')} зауваження: {title}"
                link(holder, text, lambda h=holder, r=rest: self._expand(h, r), bg=C["card"]).pack(anchor="w", padx=(18, 0), pady=(2, 6))
        self.screen._rewrap(self.screen.content.winfo_width())

    def _expand(self, holder: tk.Frame, rest: list[Any]) -> None:
        for w in holder.winfo_children():
            w.destroy()
        for i in rest:
            self._row(holder, i)
        self.screen._rewrap(self.screen.content.winfo_width())

    def _row(self, parent: tk.Misc, i: Any) -> None:
        tk.Frame(parent, bg="#EEEEEA", height=1).pack(fill="x")
        row = tk.Frame(parent, bg=C["card"])
        row.pack(fill="x", pady=8)
        tk.Label(row, text="●", bg=C["card"], fg=SEV_DOT.get(i.severity, C["mute"]), font=F.small).pack(side="left", anchor="n", pady=(2, 0))
        txt = tk.Frame(row, bg=C["card"])
        txt.pack(side="left", fill="x", expand=True, padx=(6, 8))
        m = tk.Label(txt, text=i.message[:1].upper() + i.message[1:], bg=C["card"], fg=C["ink"], font=F.body, anchor="w",
                     justify="left")
        m.pack(anchor="w")
        self.screen.wrap_labels.append(m)
        place = issue_place(i)
        if place:
            s = tk.Label(txt, text=place, bg=C["card"], fg=C["mute"], font=F.small, anchor="w", justify="left")
            s.pack(anchor="w", pady=(2, 0))
            self.screen.wrap_labels.append(s)
        acts = tk.Frame(txt, bg=C["card"])
        acts.pack(anchor="w", pady=(3, 0))
        if search_text(i):
            link(acts, "Копіювати для пошуку", lambda: self.screen.app.copy_search(i), bg=C["card"],
                 font=F.small).pack(side="left", padx=(0, 14))
        if i.rule in RULE_BY_ID:
            link(acts, "Не перевіряти таке", lambda: self.screen.app.disable_rule(i.rule), bg=C["card"],
                 color=C["mute"], font=F.small).pack(side="left")


# ---------------------------------------------------------------------------
# Екран 3. Вимоги
# ---------------------------------------------------------------------------

class RequirementsScreen(tk.Frame):
    def __init__(self, parent: tk.Misc, app: "App") -> None:
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self.open_card: Optional[str] = None
        self.profiles: list[Any] = []
        col = centered(self)
        col.pack(fill="both", expand=True, pady=(20, 12))
        body = col.inner  # type: ignore[attr-defined]
        self.header = Header(body, app, "Вимоги до оформлення", back=("← Назад", app.back), show_profile=False)
        self.header.pack(fill="x", pady=(0, 6))
        tk.Label(self.header.right, text="Набір вимог ", bg=C["bg"], fg=C["mute"], font=F.body).pack(side="left")
        self.profile_var = tk.StringVar()
        self.combo = ttk.Combobox(self.header.right, textvariable=self.profile_var, state="readonly", width=38)
        self.combo.pack(side="left")
        self.combo.bind("<<ComboboxSelected>>", lambda e: self._pick())
        self.state_label = tk.Label(body, text="", bg=C["bg"], fg=C["mute"], font=F.small, anchor="w", justify="left")
        self.state_label.pack(fill="x", pady=(0, 10))
        foot = tk.Frame(body, bg=C["bg"])
        foot.pack(side="bottom", fill="x", pady=(12, 0))
        link(foot, "Для досвідчених: шаблони, окремі правила…", lambda: AdvancedDialog(app)).pack(side="left")
        self.save_btn = secondary_button(foot, "Зберегти як мої вимоги", app.save_settings_ui, bg=C["bg"])
        self.save_btn.pack(side="right")
        self.scroll = ScrollFrame(body)
        self.scroll.pack(fill="both", expand=True)

    def refresh(self) -> None:
        app = self.app
        self.profiles = list_profiles()
        self.combo["values"] = [p.name + ("" if p.builtin else "  (мій)") for p in self.profiles] + ["Відкрити файл…"]
        idx = next((k for k, p in enumerate(self.profiles)
                    if app.settings_path is not None and p.path.resolve() == app.settings_path.resolve()), None)
        if idx is not None:
            self.combo.current(idx)
        else:
            self.profile_var.set(app.settings.name + ("  (файл)" if app.settings_path else ""))
        if app.dirty:
            st = "● Є незбережені зміни. Вони вже діють для перевірки; щоб зберегти назавжди — натисніть кнопку внизу."
        elif app.settings_builtin:
            st = "Вбудований набір. Змініть потрібне й збережіть як власний набір вимог."
        else:
            st = f"Ваш набір вимог · {app.settings_path}"
        self.state_label.configure(text=st)
        self.save_btn.configure(text="Зберегти" if (not app.settings_builtin and app.settings_path) else "Зберегти як мої вимоги")
        self._cards()

    def _cards(self) -> None:
        for w in self.scroll.inner.winfo_children():
            w.destroy()
        for c in CARDS:
            CardView(self.scroll.inner, self, c, open_=self.open_card == c["id"]).pack(fill="x", pady=(0, 10), padx=(0, 6))

    def _pick(self) -> None:
        idx = self.combo.current()
        if idx == len(self.profiles):
            self.app.open_config_file()
        elif 0 <= idx < len(self.profiles):
            self.app.load_profile_path(self.profiles[idx].path)
        self.refresh()


class CardView(tk.Frame):
    def __init__(self, parent: tk.Misc, screen: RequirementsScreen, spec: dict[str, Any], open_: bool) -> None:
        super().__init__(parent, bg=C["card"], highlightthickness=2 if open_ else 1,
                         highlightbackground=C["blue"] if open_ else C["line"], highlightcolor=C["blue"] if open_ else C["line"])
        self.screen, self.spec, self.app = screen, spec, screen.app
        s = self.app.settings
        head = tk.Frame(self, bg=C["card"])
        head.pack(fill="x", padx=18, pady=12)
        left = tk.Frame(head, bg=C["card"])
        left.pack(side="left", fill="x", expand=True)
        tk.Label(left, text=spec["title"], bg=C["card"], fg=C["ink"], font=(F.family, 11, "bold"), anchor="w").pack(anchor="w")
        self.fields: dict[str, Field] = {}
        self.check_vars: dict[str, tk.BooleanVar] = {}
        self.sev_vars: dict[str, tk.BooleanVar] = {}
        if not open_:
            tk.Label(left, text=card_summary(spec["id"], s), bg=C["card"], fg=C["mute"], font=F.body, anchor="w",
                     justify="left", wraplength=720).pack(anchor="w", pady=(2, 0))
            link(head, "Змінити", self._open, bg=C["card"]).pack(side="right")
            return
        grid = tk.Frame(self, bg=C["card"])
        grid.pack(fill="x", padx=18)
        for col in range(3):
            grid.columnconfigure(col, weight=1, uniform="c")
        cells: list[tk.Widget] = []
        for key in spec.get("keys", []):
            fld = Field(grid, PARAM_BY_KEY[key])
            fld.set(format_value(fld.p, s.values[key]))
            self.fields[key] = fld
            cells.append(fld.frame)
        groups = [g.id for g in GROUPS] if spec.get("all_checks") else spec.get("checks", [])
        for gid in groups:
            g = next(x for x in GROUPS if x.id == gid)
            var = tk.BooleanVar(value=s.enabled(gid))
            text = g.title if spec.get("all_checks") else f"Перевіряти: {g.title.lower()}"
            cells.append(tk.Checkbutton(grid, text=text, variable=var, bg=C["card"], activebackground=C["card"], font=F.body,
                                        anchor="w", justify="left", wraplength=230, highlightthickness=0))
            self.check_vars[gid] = var
        for rid in spec.get("severities", []):
            var = tk.BooleanVar(value=s.sev(rid) != "OFF")
            text = "Джерела мають іти в порядку першої згадки" if rid == "source_ref_order" else RULE_BY_ID[rid].title
            cells.append(tk.Checkbutton(grid, text=text, variable=var, bg=C["card"], activebackground=C["card"], font=F.body,
                                        anchor="w", justify="left", wraplength=230, highlightthickness=0))
            self.sev_vars[rid] = var
        for k, w in enumerate(cells):
            w.grid(row=k // 3, column=k % 3, sticky="nw", padx=(0, 16), pady=6)
        self.error = tk.Label(self, text="", bg=C["card"], fg=C["red"], font=F.small, anchor="w", justify="left", wraplength=720)
        self.error.pack(fill="x", padx=18)
        btns = tk.Frame(self, bg=C["card"])
        btns.pack(fill="x", padx=18, pady=(4, 14))
        primary_button(btns, "Готово", self.apply).pack(side="right")
        secondary_button(btns, "Скасувати", self._close).pack(side="right", padx=8)

    def _open(self) -> None:
        self.screen.open_card = self.spec["id"]
        self.screen._cards()

    def _close(self) -> None:
        self.screen.open_card = None
        self.screen._cards()

    def apply(self) -> None:
        values = {k: f.get() for k, f in self.fields.items()}
        checks = {g: bool(v.get()) for g, v in self.check_vars.items()}
        s, errors = apply_form(self.app.settings, values, {}, checks)
        if errors:
            self.error.configure(text="\n".join(m for _, m in errors))
            return
        for rid, var in self.sev_vars.items():
            if var.get() and s.sev(rid) == "OFF":
                s.severities[rid] = "WARNING"
            elif not var.get():
                s.severities[rid] = "OFF"
        self.app.apply_change(s)
        self._close()


# ---------------------------------------------------------------------------
# Для досвідчених: усі параметри й окремі правила
# ---------------------------------------------------------------------------

class AdvancedDialog(tk.Toplevel):
    def __init__(self, app: "App") -> None:
        super().__init__(app.root)
        self.app = app
        self.title("Для досвідчених — усі параметри й правила")
        self.geometry("980x720")
        self.configure(bg=C["bg"])
        self.transient(app.root)
        s = app.settings
        btns = tk.Frame(self, bg=C["bg"])
        btns.pack(side="bottom", fill="x", padx=12, pady=12)
        primary_button(btns, "Застосувати", self.apply).pack(side="right")
        secondary_button(btns, "Скасувати", self.destroy, bg=C["bg"]).pack(side="right", padx=8)
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=12, pady=(12, 0))
        self.fields: dict[str, Field] = {}
        tab1 = tk.Frame(nb, bg=C["bg"])
        nb.add(tab1, text="  Усі параметри  ")
        sf = ScrollFrame(tab1)
        sf.pack(fill="both", expand=True)
        for sec in sections_in_order():
            box = tk.LabelFrame(sf.inner, text=SECTION_TITLES.get(sec, sec), bg=C["card"], fg=C["ink"], font=F.bold, padx=12,
                                pady=8, bd=1, relief="solid")
            box.pack(fill="x", padx=4, pady=(0, 10))
            box.columnconfigure(1, weight=1)
            for row, p in enumerate([p for p in PARAM_BY_KEY.values() if p.section == sec]):
                lab = tk.Frame(box, bg=C["card"])
                lab.grid(row=row, column=0, sticky="nw", padx=(0, 14), pady=4)
                tk.Label(lab, text=p.label, bg=C["card"], fg=C["ink"], font=F.body, wraplength=300, justify="left").pack(anchor="w")
                if p.help:
                    tk.Label(lab, text=p.help, bg=C["card"], fg=C["mute"], font=F.small, wraplength=300, justify="left").pack(anchor="w")
                holder = tk.Frame(box, bg=C["card"])
                holder.grid(row=row, column=1, sticky="we", pady=4)
                fld = Field(holder, p, show_label=False, wide=True)
                fld.set(format_value(p, s.values[p.key]))
                fld.frame.pack(side="left", fill="x", expand=True)
                if p.type == "regex":
                    secondary_button(holder, "Перевірити…", lambda f=fld: RegexTester(self, f)).pack(side="left", padx=6)
                self.fields[p.key] = fld
        tab2 = tk.Frame(nb, bg=C["bg"])
        nb.add(tab2, text="  Окремі правила  ")
        tk.Label(tab2, text="Помилка — порушення вимог · Попередження — варто перевірити · Інформація — довідково · "
                            "Вимкнено — не перевіряти", bg=C["bg"], fg=C["mute"], font=F.small).pack(anchor="w", padx=4, pady=6)
        sf2 = ScrollFrame(tab2)
        sf2.pack(fill="both", expand=True)
        self.checks: dict[str, tk.BooleanVar] = {}
        self.sevs: dict[str, tk.StringVar] = {}
        for g, rules in rules_by_group():
            var = tk.BooleanVar(value=s.enabled(g.id))
            self.checks[g.id] = var
            box = tk.Frame(sf2.inner, bg=C["card"], highlightthickness=1, highlightbackground=C["line"])
            box.pack(fill="x", padx=4, pady=(0, 8))
            tk.Checkbutton(box, text=f"{g.title} — {g.description}", variable=var, bg=C["card"], activebackground=C["card"],
                           font=F.bold, highlightthickness=0, anchor="w").pack(fill="x", padx=10, pady=(6, 2))
            for r in rules:
                row = tk.Frame(box, bg=C["card"])
                row.pack(fill="x", padx=(34, 10), pady=1)
                sv = tk.StringVar(value=SEV_LABELS[s.sev(r.id)])
                self.sevs[r.id] = sv
                ttk.Combobox(row, textvariable=sv, values=SEVERITY_CHOICES, state="readonly", width=14).pack(side="right")
                tk.Label(row, text=r.title, bg=C["card"], fg=C["ink"], font=F.body, anchor="w").pack(side="left")
            tk.Frame(box, bg=C["card"], height=6).pack()

    def apply(self) -> None:
        values = {k: f.get() for k, f in self.fields.items()}
        sevs = {rid: v.get() for rid, v in self.sevs.items()}
        checks = {g: bool(v.get()) for g, v in self.checks.items()}
        s, errors = apply_form(self.app.settings, values, sevs, checks)
        if errors:
            messagebox.showerror("Неправильні налаштування", "Виправте, будь ласка:\n\n" + "\n".join(f"• {m}" for _, m in errors[:15]),
                                 parent=self)
            return
        self.app.apply_change(s)
        self.destroy()


class RegexTester(tk.Toplevel):
    def __init__(self, master: tk.Misc, field: Field) -> None:
        super().__init__(master)
        self.title(f"Перевірка шаблону: {field.p.label}")
        self.transient(master)
        self.configure(bg=C["bg"])
        self.field = field
        f = tk.Frame(self, bg=C["bg"], padx=14, pady=14)
        f.pack(fill="both", expand=True)
        tk.Label(f, text="Приклад тексту з документа:", bg=C["bg"], font=F.body).pack(anchor="w")
        self.sample = tk.StringVar(value=_SAMPLES.get(field.p.key, ""))
        ttk.Entry(f, textvariable=self.sample, width=80).pack(fill="x", pady=(2, 8))
        self.result = tk.StringVar()
        tk.Label(f, textvariable=self.result, bg=C["bg"], font=F.body, wraplength=600, justify="left").pack(anchor="w")
        secondary_button(f, "Закрити", self.destroy, bg=C["bg"]).pack(anchor="e", pady=(10, 0))
        self.sample.trace_add("write", lambda *_: self._update())
        self._update()

    def _update(self) -> None:
        self.result.set(test_regex(self.field.get(), self.sample.get()))


_SAMPLES = {
    "captions.figure_caption_pattern": "Рис. 2.1 — Схема системи",
    "captions.table_caption_pattern": "Таблиця 1.2 — Порівняння методів",
    "captions.figure_reference_pattern": "як показано на рис. 2.1",
    "captions.table_reference_pattern": "дані наведено в табл. 1.2",
    "captions.format_pattern": "Рис. 2.1 — Схема системи",
    "headings.section_heading_pattern": "РОЗДІЛ 1 АНАЛІЗ ПРЕДМЕТНОЇ ОБЛАСТІ",
    "headings.numbered_heading_pattern": "1.2 Постановка задачі",
    "bibliography.heading_pattern": "СПИСОК ВИКОРИСТАНИХ ДЖЕРЕЛ",
    "appendices.heading_pattern": "ДОДАТОК А",
    "formulas.number_pattern": "E = mc²    (2.1)",
}


class NameDialog(tk.Toplevel):
    """Назва для власного набору вимог."""

    def __init__(self, master: tk.Misc, name: str) -> None:
        super().__init__(master)
        self.title("Зберегти мої вимоги")
        self.transient(master)
        self.resizable(False, False)
        self.configure(bg=C["bg"])
        self.result: Optional[tuple[str, str]] = None
        f = tk.Frame(self, bg=C["bg"], padx=16, pady=16)
        f.pack(fill="both", expand=True)
        tk.Label(f, text="Назва набору вимог:", bg=C["bg"], font=F.body).pack(anchor="w")
        self.var = tk.StringVar(value=name)
        e = ttk.Entry(f, textvariable=self.var, width=48)
        e.pack(fill="x", pady=(4, 10))
        self.where = tk.StringVar(value="profile")
        for v, t in (("profile", "Зберегти в програмі (з'явиться у списку наборів)"),
                     ("file", "Зберегти окремим файлом — щоб передати колегам")):
            tk.Radiobutton(f, text=t, variable=self.where, value=v, bg=C["bg"], activebackground=C["bg"], font=F.body,
                           highlightthickness=0).pack(anchor="w")
        b = tk.Frame(f, bg=C["bg"])
        b.pack(fill="x", pady=(14, 0))
        primary_button(b, "Зберегти", self._ok).pack(side="right")
        secondary_button(b, "Скасувати", self.destroy, bg=C["bg"]).pack(side="right", padx=8)
        self.bind("<Return>", lambda _: self._ok())
        self.bind("<Escape>", lambda _: self.destroy())
        e.focus_set()
        e.select_range(0, "end")
        self.grab_set()
        self.wait_window(self)

    def _ok(self) -> None:
        name = self.var.get().strip()
        if name:
            self.result = (name, self.where.get())
            self.destroy()


# ---------------------------------------------------------------------------
# Програма
# ---------------------------------------------------------------------------

class App:
    def __init__(self, root: tk.Tk) -> None:
        global F
        self.root = root
        F = Fonts(root)
        self.state = load_state()
        self.files: list[Path] = []
        self.outcomes: list[Any] = []
        self.summary_path: Optional[Path] = None
        self.queue: "queue.Queue[tuple]" = queue.Queue()
        self.cancel = threading.Event()
        self.running = False
        self.dirty = False
        self.settings: Settings = default_settings()
        self.settings_path: Optional[Path] = None
        self.settings_builtin = True
        self.current = "home"
        self.previous = "home"
        self._status_job: Any = None

        root.title(f"Перевірка оформлення DOCX — {__version__}")
        root.geometry(self.state.get("geometry", "1180x780"))
        root.minsize(860, 600)
        root.configure(bg=C["bg"])
        self._ttk_style()
        self.status = tk.Label(root, text="", bg=C["bg"], fg=C["mute"], font=F.small, anchor="w")
        self.status.pack(side="bottom", fill="x", padx=28, pady=(0, 6))
        container = tk.Frame(root, bg=C["bg"])
        container.pack(fill="both", expand=True)
        container.rowconfigure(0, weight=1)
        container.columnconfigure(0, weight=1)
        self.home = HomeScreen(container, self)
        self.results = ResultsScreen(container, self)
        self.requirements = RequirementsScreen(container, self)
        self.screens = {"home": self.home, "results": self.results, "requirements": self.requirements}
        for scr in self.screens.values():
            scr.grid(row=0, column=0, sticky="nsew")
        if TkinterDnD is not None:
            root.drop_target_register(DND_FILES)  # type: ignore[attr-defined]
            root.dnd_bind("<<Drop>>", lambda e: self.add_paths([Path(p) for p in root.tk.splitlist(e.data)]))  # type: ignore[attr-defined]
        self._load_initial()
        self.show("home")
        root.protocol("WM_DELETE_WINDOW", self.on_close)

    def _ttk_style(self) -> None:
        st = ttk.Style(self.root)
        if "clam" in st.theme_names():
            st.theme_use("clam")
        st.configure("TCombobox", padding=4)
        st.configure("TEntry", padding=4)
        st.configure("TSpinbox", padding=4)
        st.configure("Horizontal.TProgressbar", troughcolor=C["line"], background=C["blue"], thickness=8)

    # --- навігація ---
    def show(self, name: str) -> None:
        if name != self.current:
            self.previous = self.current
        self.current = name
        if name == "requirements":
            self.requirements.refresh()
        self.screens[name].tkraise()

    def back(self) -> None:
        target = self.previous if self.previous != "requirements" else "home"
        if target == "results" and not self.outcomes:
            target = "home"
        if target == "results":
            self.results.render()
        self.show(target)

    def toast(self, text: str) -> None:
        self.status.configure(text=text)
        if self._status_job is not None:
            try:
                self.root.after_cancel(self._status_job)
            except Exception:
                pass
        self._status_job = self.root.after(9000, lambda: self.status.configure(text=""))

    # --- налаштування ---
    def _load_initial(self) -> None:
        last = self.state.get("profile_path")
        nearby = find_default_config()
        for cand in ([Path(last)] if last else []) + ([nearby] if nearby else []):
            if cand.is_file() and self.load_profile_path(cand, quiet=True):
                return
        builtin = next((p for p in list_profiles() if p.id == DEFAULT_PROFILE_ID), None)
        if builtin is None or not self.load_profile_path(builtin.path, quiet=True):
            self._set_settings(default_settings(), None, True)

    def load_profile_path(self, path: Path, quiet: bool = False) -> bool:
        if not quiet and not self.confirm_discard():
            return False
        try:
            s = load_settings_file(path)
        except ConfigError as exc:
            if not quiet:
                messagebox.showerror("Помилки в налаштуваннях", str(exc), parent=self.root)
            return False
        builtin = any(p.builtin and p.path.resolve() == Path(path).resolve() for p in list_profiles())
        self._set_settings(s, Path(path), builtin)
        if not quiet:
            self.toast(f"Набір вимог: {s.name}")
        return True

    def open_config_file(self) -> None:
        path = filedialog.askopenfilename(parent=self.root, title="Відкрити файл налаштувань",
                                          filetypes=[("Налаштування YAML/JSON", "*.yaml *.yml *.json"), ("Усі файли", "*.*")])
        if path:
            self.load_profile_path(Path(path))

    def _set_settings(self, s: Settings, path: Optional[Path], builtin: bool) -> None:
        self.settings, self.settings_path, self.settings_builtin = s, path, builtin
        self.dirty = False
        self._settings_changed()

    def apply_change(self, s: Settings) -> None:
        s.source = str(self.settings_path) if self.settings_path else "GUI"
        self.settings = s
        self.dirty = True
        self._settings_changed()
        self.toast("Зміни діють для наступної перевірки. Щоб зберегти назавжди — кнопка внизу екрана вимог.")

    def _settings_changed(self) -> None:
        for scr in (self.home, self.results):
            scr.header.update_profile(self.settings.name, self.dirty)
        if self.current == "requirements":
            self.requirements.refresh()

    def save_settings_ui(self) -> bool:
        if not self.settings_builtin and self.settings_path is not None:
            try:
                save_settings(self.settings, self.settings_path)
            except Exception as exc:
                messagebox.showerror("Не вдалося зберегти", str(exc), parent=self.root)
                return False
            self.dirty = False
            self._settings_changed()
            self.toast(f"Збережено: {self.settings_path}")
            return True
        dlg = NameDialog(self.root, user_copy_name(self.settings.name))
        if dlg.result is None:
            return False
        name, where = dlg.result
        if where == "profile":
            path = user_profile_path(name)
        else:
            chosen = filedialog.asksaveasfilename(parent=self.root, title="Зберегти вимоги файлом", defaultextension=".yaml",
                                                  initialfile=f"{name}.yaml", filetypes=[("YAML", "*.yaml *.yml")])
            if not chosen:
                return False
            path = Path(chosen)
        return self._save_as(name, path)

    def _save_as(self, name: str, path: Path) -> bool:
        s = self.settings.copy()
        s.values["profile.name"] = name
        s.extends = None
        try:
            save_settings(s, path)
            loaded = load_settings_file(path)
        except Exception as exc:
            messagebox.showerror("Не вдалося зберегти", str(exc), parent=self.root)
            return False
        self._set_settings(loaded, path, False)
        self.toast(f"Збережено набір «{name}»")
        return True

    def confirm_discard(self) -> bool:
        if not self.dirty:
            return True
        ans = messagebox.askyesnocancel("Незбережені зміни", "Вимоги змінено. Зберегти зміни?", parent=self.root)
        if ans is None:
            return False
        return self.save_settings_ui() if ans else True

    def disable_rule(self, rule: str) -> None:
        title = RULE_BY_ID[rule].title
        s = self.settings.copy()
        s.severities[rule] = "OFF"
        if not self.settings_builtin and self.settings_path is not None:
            self.settings = s
            self.save_settings_ui()
        else:
            ans = messagebox.askyesnocancel(
                "Не перевіряти таке",
                f"Вимкнути перевірку «{title}»?\n\n«{self.settings.name}» — вбудований набір, тому буде створено "
                f"ваш набір «{user_copy_name(self.settings.name)}».\n\n"
                "Так — створити й зберегти · Ні — лише до закриття програми", parent=self.root)
            if ans is None:
                return
            self.settings = s
            if ans:
                self._save_as(user_copy_name(s.name), user_profile_path(user_copy_name(s.name)))
            else:
                self.dirty = True
                self._settings_changed()
        self.toast(f"Більше не перевіряється: «{title}».")
        self.results.render()

    # --- файли ---
    def add_paths(self, paths: list[Path]) -> None:
        added = 0
        for p in paths:
            items = sorted(p.glob("*.docx")) if p.is_dir() else [p]
            for f in items:
                if f.suffix.lower() != ".docx" or f.name.startswith("~$") or f.name.endswith(".checked.docx"):
                    continue
                if f not in self.files:
                    self.files.append(f)
                    added += 1
        self.home.refresh()
        self.toast(f"Додано: {plural(added, 'робота', 'роботи', 'робіт')}" + ("" if added else " (нових .docx не знайдено)"))

    def add_files(self) -> None:
        paths = filedialog.askopenfilenames(parent=self.root, title="Виберіть роботи",
                                            initialdir=self.state.get("last_dir") or None,
                                            filetypes=[("Документи Word", "*.docx"), ("Усі файли", "*.*")])
        if paths:
            self.state["last_dir"] = str(Path(paths[0]).parent)
            self.add_paths([Path(p) for p in paths])

    def add_folder(self) -> None:
        d = filedialog.askdirectory(parent=self.root, title="Папка з роботами", initialdir=self.state.get("last_dir") or None)
        if d:
            self.state["last_dir"] = d
            self.add_paths([Path(d)])

    def remove_file(self, f: Path) -> None:
        if f in self.files:
            self.files.remove(f)
        self.home.refresh()

    def clear_files(self) -> None:
        self.files.clear()
        self.home.refresh()

    # --- перевірка ---
    def run_check(self, files: Optional[list[Path]] = None) -> None:
        if self.running:
            return
        files = list(files or self.files)
        if not files:
            return
        fmts = [k for k in ("txt", "html", "docx") if self.home.fmt[k].get()]
        out = self.home.out_dir.get().strip()
        out_dir = Path(out) if out else None
        want_summary = self.home.fmt["summary"].get()
        settings = self.settings.copy()
        self.running = True
        self.cancel.clear()
        self.show("home")
        self.home.set_running(True, len(files))

        def work() -> None:
            try:
                from .batch import run_batch, write_summary
                outcomes = run_batch(files, settings, fmts, out_dir,
                                     progress=lambda k, n, f: self.queue.put(("progress", k, n, f)),
                                     cancelled=self.cancel.is_set)
                summary = None
                if want_summary and outcomes:
                    target = (out_dir or files[0].parent) / f"зведення_{datetime.now():%Y%m%d_%H%M}.xlsx"
                    summary = write_summary(outcomes, target)
                self.queue.put(("done", outcomes, summary))
            except Exception:
                self.queue.put(("error", traceback.format_exc()))

        threading.Thread(target=work, daemon=True).start()
        self.root.after(100, self._poll)

    def recheck(self) -> None:
        self.run_check([o.result.path for o in self.outcomes] or self.files)

    def _poll(self) -> None:
        try:
            while True:
                msg = self.queue.get_nowait()
                if msg[0] == "progress":
                    _, k, n, f = msg
                    self.home.set_progress(k, n, f.name)
                elif msg[0] == "done":
                    self._finish(msg[1], msg[2])
                    return
                elif msg[0] == "error":
                    self._finish([], None)
                    messagebox.showerror("Помилка", msg[1], parent=self.root)
                    return
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _finish(self, outcomes: list[Any], summary: Optional[Path]) -> None:
        self.running = False
        self.home.set_running(False)
        problems = [e for o in outcomes for e in o.write_errors]
        if problems:
            messagebox.showwarning("Не всі звіти збережено", "Можливо, файли відкриті в Word:\n\n" + "\n".join(problems[:8]),
                                   parent=self.root)
        if not outcomes:
            return
        self.outcomes = outcomes
        self.summary_path = summary
        self.results.show_outcomes(outcomes)
        self.show("results")
        note = " (зупинено)" if self.cancel.is_set() else ""
        extra = f" Зведена таблиця: {summary}" if summary else ""
        self.toast(f"Перевірено: {plural(len(outcomes), 'робота', 'роботи', 'робіт')}{note}.{extra}")

    # --- дії ---
    def copy_search(self, issue: Any) -> None:
        text = search_text(issue)
        if text:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self.toast(f"Скопійовано «{text[:50]}». У Word натисніть Ctrl+F і вставте (Ctrl+V).")

    def student_docx(self, outcome: Any) -> None:
        path = outcome.outputs.get("docx")
        if path is None or not Path(path).exists():
            from .batch import write_outputs
            out = self.home.out_dir.get().strip()
            new = write_outputs(outcome.result, ["docx"], Path(out) if out else None)
            if new.write_errors:
                messagebox.showerror("Не вдалося створити файл", "\n".join(new.write_errors), parent=self.root)
                return
            path = new.outputs.get("docx")
            outcome.outputs["docx"] = path
        if path:
            try:
                reveal_path(Path(path))
            except Exception:
                self.open_file(Path(path))
            self.toast(f"Файл для студента: {path}")

    def open_file(self, path: Path) -> None:
        try:
            open_path(path)
        except Exception as exc:
            messagebox.showerror("Не вдалося відкрити", f"{path}\n\n{exc}", parent=self.root)

    def on_close(self) -> None:
        if self.running:
            if not messagebox.askyesno("Перевірка триває", "Перервати перевірку й закрити програму?", parent=self.root):
                return
            self.cancel.set()
        if not self.confirm_discard():
            return
        self.state.update({
            "geometry": self.root.geometry(),
            "out_dir": self.home.out_dir.get(),
            "formats": {k: v.get() for k, v in self.home.fmt.items()},
            "profile_path": str(self.settings_path) if self.settings_path else "",
        })
        save_state(self.state)
        self.root.destroy()


def _enable_hidpi() -> None:
    if sys.platform.startswith("win"):
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
        except Exception:
            pass


def run() -> None:
    _enable_hidpi()
    root = TkinterDnD.Tk() if TkinterDnD is not None else tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    run()
