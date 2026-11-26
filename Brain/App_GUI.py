#!/usr/bin/env python3
"""
App_GUI.py - a modern desktop window for the whole pipeline (Step 0, 1, 2, 3).

Run:   py App_GUI.py

How it works (nothing in the other scripts is copied or changed):
  * The window calls the SAME functions the console scripts use (Step0_Setup.main, Step1_Extract.run_once,
    Step2_Analyze.main, Step3_PowerBI.main) inside a background thread, so the window never freezes.
  * Everything those scripts print appears live in the "Live Console Log" at the bottom.
  * Every question the scripts would ask in the console (ask_number / ask_text / browse / input) is caught and shown
    as a pop-up dialog in the current Light / Dark theme.  Choices you already made in the window (source type,
    file, project, colour theme ...) are answered automatically, so you are not asked twice.
  * The console way still works exactly as before:  py Step1_Extract.py  /  py Step2_Analyze.py  /  py Step3_PowerBI.py

Only the Python standard library is used for the window (tkinter / ttk).  Needs the same libraries as the steps.
"""
import builtins
import contextlib
import importlib
import io
import os
import queue
import subprocess
import sys
import threading
import traceback
from collections import deque
from pathlib import Path

if sys.stdout is None:  # started with pythonw / double-click: there is no console
    sys.stdout = io.StringIO()
if sys.stderr is None:
    sys.stderr = io.StringIO()

import tkinter as tk  # noqa: E402
from tkinter import filedialog, messagebox, ttk  # noqa: E402

BRAIN = Path(__file__).resolve().parent
ROOT = BRAIN.parent
RAW = ROOT / "Raw_Data"
RAW_SUB = {k: RAW / k for k in ("excel", "csv", "pdf", "web")}
PROJECTS = ROOT / "Projects"
STEP_DIR = {1: "1_Extract", 2: "2_Analyze", 3: "3_PowerBI"}
if str(BRAIN) not in sys.path:
    sys.path.insert(0, str(BRAIN))

APP_TITLE = "Smart End-to-End BI Pipeline"
COPYRIGHT = "\u00a9 2026 Eng. Hesham Abdallah \u2014 Smart End-to-End BI Pipeline"
FONT = "Segoe UI"

PALETTES = {
    "light": dict(bg="#F3F5F9", card="#FFFFFF", border="#E2E8F0", text="#14213D", muted="#64748B",
                  primary="#2563EB", primary_hover="#1D4ED8", primary_fg="#FFFFFF", field="#FFFFFF",
                  hover="#EEF2F8", log_bg="#FBFCFE", log_fg="#14213D", ok="#059669", err="#DC2626", head="#2563EB"),
    "dark": dict(bg="#0F172A", card="#1E293B", border="#334155", text="#F8FAFC", muted="#94A3B8",
                 primary="#3B82F6", primary_hover="#2563EB", primary_fg="#FFFFFF", field="#0F172A",
                 hover="#273449", log_bg="#0B1220", log_fg="#E2E8F0", ok="#34D399", err="#F87171", head="#60A5FA"),
}

EXCEL_TYPES = [("Excel files", "*.xlsx *.xlsm *.xls *.ods *.xlsb"), ("All files", "*.*")]
CSV_TYPES = [("CSV / TSV / TXT / JSON", "*.csv *.tsv *.txt *.json"), ("All files", "*.*")]
PDF_TYPES = [("PDF files", "*.pdf"), ("All files", "*.*")]
PDF_MODES = ["Tables", "Text", "Tables and text", "Images"]
WEB_MODES = ["Tables", "Text", "Links", "Everything (tables, text, links)", "Custom items (CSS selector)"]
THEME_CHOICES = ["Blue", "Green", "Purple", "Orange"]


class Cancelled(BaseException):
    """The user closed a question dialog.  BaseException so the steps' own 'except Exception' blocks do not swallow it."""


class LogWriter:
    """File-like object that sends everything printed by the steps to the log window."""
    encoding = "utf-8"
    errors = "replace"

    def __init__(self, q):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(str(s))
        return len(s) if s else 0

    def flush(self):
        pass

    def isatty(self):
        return False

    def reconfigure(self, **_):  # the step scripts call sys.stdout.reconfigure(...) when they are imported
        pass


def open_path(p):
    p = Path(p)
    try:
        if os.name == "nt":
            os.startfile(str(p))  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(p)])
        else:
            subprocess.Popen(["xdg-open", str(p)])
    except Exception as e:  # noqa: BLE001
        messagebox.showerror(APP_TITLE, f"Could not open:\n{p}\n\n{e}")


# =============================================================================================
# Question dialogs (themed)
# =============================================================================================
class BaseDialog(tk.Toplevel):
    def __init__(self, app, title, question, tail_lines):
        super().__init__(app.root)
        self.app, self.P = app, app.P
        self.result, self.cancelled = None, True
        self.title(title)
        self.configure(bg=self.P["bg"])
        self.transient(app.root)
        self.resizable(False, True)
        self.protocol("WM_DELETE_WINDOW", self._close)
        outer = tk.Frame(self, bg=self.P["border"])
        outer.pack(fill="both", expand=True, padx=14, pady=14)
        self.body = ttk.Frame(outer, style="Card.TFrame", padding=18)
        self.body.pack(fill="both", expand=True, padx=1, pady=1)
        ttk.Label(self.body, text=question, style="CardH.TLabel", wraplength=520, justify="left").pack(anchor="w", pady=(0, 10))
        if tail_lines:
            self._context(tail_lines)

    def _context(self, lines):
        wrap = ttk.Frame(self.body, style="Card.TFrame")
        wrap.pack(fill="x", pady=(0, 10))
        ttk.Label(wrap, text="What the program just said (from the log):", style="Muted.TLabel").pack(anchor="w")
        t = tk.Text(wrap, height=7, width=70, wrap="word", relief="flat", bd=0, padx=8, pady=6, font=("Consolas", 9),
                    bg=self.P["log_bg"], fg=self.P["log_fg"], highlightthickness=1, highlightbackground=self.P["border"])
        t.insert("1.0", "".join(lines).strip("\n"))
        t.see("end")
        t.configure(state="disabled")
        t.pack(fill="x", pady=(4, 0))

    def show(self):
        self.update_idletasks()
        r = self.app.root
        w, h = self.winfo_reqwidth(), min(self.winfo_reqheight(), 640)
        x = r.winfo_rootx() + max(0, (r.winfo_width() - w) // 2)
        y = r.winfo_rooty() + max(0, (r.winfo_height() - h) // 3)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.grab_set()
        self.focus_force()

    def _finish(self, value):
        self.result, self.cancelled = value, False
        self.destroy()

    def _close(self):
        self.cancelled = True
        self.destroy()


class ChoiceDialog(BaseDialog):
    def __init__(self, app, question, options, tail_lines):
        super().__init__(app, "Please choose", question, tail_lines)
        n = len(options)
        holder = ttk.Frame(self.body, style="Card.TFrame")
        holder.pack(fill="both", expand=True)
        if n > 7:
            canvas = tk.Canvas(holder, bg=self.P["card"], highlightthickness=0, height=min(n * 42, 300), width=540)
            sb = ttk.Scrollbar(holder, orient="vertical", command=canvas.yview)
            inner = ttk.Frame(canvas, style="Card.TFrame")
            inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=inner, anchor="nw", width=520)
            canvas.configure(yscrollcommand=sb.set)
            canvas.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")
            canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", lambda ev: canvas.yview_scroll(-1 * (ev.delta // 120), "units")))
            canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))
            parent = inner
        else:
            parent = holder
        for i, text in enumerate(options, 1):
            rec = "recommended" in str(text).lower()
            b = ttk.Button(parent, text=f"{i}.  {text}", style="Primary.TButton" if rec else "Option.TButton",
                           command=lambda v=i: self._finish(v), takefocus=True)
            b.pack(fill="x", pady=3)
        ttk.Button(self.body, text="Cancel this run", style="Ghost.TButton", command=self._close).pack(anchor="e", pady=(12, 0))
        self.show()


class TextDialog(BaseDialog):
    def __init__(self, app, prompt, tail_lines):
        super().__init__(app, "Please type", prompt.strip() or "Please type:", tail_lines)
        self.var = tk.StringVar()
        e = ttk.Entry(self.body, textvariable=self.var, width=60)
        e.pack(fill="x", pady=(0, 8))
        e.bind("<Return>", lambda _e: self._ok())
        row = ttk.Frame(self.body, style="Card.TFrame")
        row.pack(fill="x", pady=(8, 0))
        ttk.Button(row, text="OK", style="Primary.TButton", command=self._ok).pack(side="right")
        ttk.Button(row, text="Cancel this run", style="Ghost.TButton", command=self._close).pack(side="right", padx=8)
        self.show()
        e.focus_set()

    def _ok(self):
        v = self.var.get().strip().strip('"').strip("'")
        if v:
            self._finish(v)


# =============================================================================================
# Main window
# =============================================================================================
class App:
    def __init__(self, root):
        self.root = root
        self.mode = "light"
        self.P = PALETTES[self.mode]
        self.logq = queue.Queue()
        self.events = queue.Queue()   # callables posted by the worker thread, executed on the Tk thread
        self.tail = deque(maxlen=60)
        self.busy = False
        self.modules = {}
        self.log_open = True
        self.borders, self.run_buttons, self.tab_buttons, self.panels = [], [], [], {}
        self.current_tab = 0

        root.title(APP_TITLE)
        root.geometry("1020x760")
        root.minsize(900, 640)
        self.style = ttk.Style(root)
        try:
            self.style.theme_use("clam")
        except tk.TclError:
            pass

        # window skeleton: footer and log are packed first so they always keep their place
        self.footer = ttk.Frame(root, style="Foot.TFrame", padding=(14, 6))
        self.footer.pack(side="bottom", fill="x")
        self.log_box = ttk.Frame(root, style="TFrame", padding=(16, 0, 16, 10))
        self.log_box.pack(side="bottom", fill="x")
        self.header = ttk.Frame(root, style="TFrame", padding=(18, 14, 18, 6))
        self.header.pack(side="top", fill="x")
        self.body = ttk.Frame(root, style="TFrame", padding=(16, 4, 16, 8))
        self.body.pack(side="top", fill="both", expand=True)

        self._build_header()
        self._build_tabs()
        self._build_log()
        self._build_footer()
        self.apply_theme()
        self.select_tab(0)
        self.refresh_projects()
        self.root.after(60, self._pump_log)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ theme
    def apply_theme(self):
        P, s = self.P, self.style
        self.root.configure(bg=P["bg"])
        f9, f10, f10b = (FONT, 9), (FONT, 10), (FONT, 10, "bold")
        s.configure(".", font=f10, background=P["bg"], foreground=P["text"])
        s.configure("TFrame", background=P["bg"])
        s.configure("Card.TFrame", background=P["card"])
        s.configure("Foot.TFrame", background=P["card"])
        s.configure("TLabel", background=P["bg"], foreground=P["text"])
        s.configure("Title.TLabel", background=P["bg"], foreground=P["text"], font=(FONT, 18, "bold"))
        s.configure("Sub.TLabel", background=P["bg"], foreground=P["muted"], font=f9)
        s.configure("Card.TLabel", background=P["card"], foreground=P["text"])
        s.configure("CardH.TLabel", background=P["card"], foreground=P["text"], font=(FONT, 12, "bold"))
        s.configure("Muted.TLabel", background=P["card"], foreground=P["muted"], font=f9)
        s.configure("Foot.TLabel", background=P["card"], foreground=P["muted"], font=f9)
        s.configure("Status.TLabel", background=P["card"], foreground=P["text"], font=f9)
        s.configure("LogHead.TLabel", background=P["bg"], foreground=P["muted"], font=f10b)
        for name, bg, fg, hov in (("Primary", P["primary"], P["primary_fg"], P["primary_hover"]),
                                  ("Ghost", P["card"], P["text"], P["hover"]),
                                  ("Option", P["card"], P["text"], P["hover"]),
                                  ("Tab", P["bg"], P["muted"], P["hover"]),
                                  ("TabOn", P["card"], P["primary"], P["card"]),
                                  ("Head", P["bg"], P["text"], P["hover"])):
            s.configure(f"{name}.TButton", background=bg, foreground=fg, bordercolor=P["border"] if name in ("Ghost", "Option", "TabOn") else bg,
                        lightcolor=bg, darkcolor=bg, focuscolor=bg, relief="flat", borderwidth=1,
                        padding=(16, 9) if name in ("Primary", "Option") else (14, 8),
                        font=f10b if name in ("Primary", "TabOn") else f10, anchor="w" if name == "Option" else "center")
            s.map(f"{name}.TButton", background=[("disabled", P["border"]), ("pressed", hov), ("active", hov)],
                  foreground=[("disabled", P["muted"])], bordercolor=[("focus", P["primary"])] if name in ("Ghost", "Option") else [])
        s.configure("Card.TRadiobutton", background=P["card"], foreground=P["text"], focuscolor=P["card"], indicatorbackground=P["field"],
                    indicatorforeground=P["primary"], upperbordercolor=P["border"], lowerbordercolor=P["border"])
        s.map("Card.TRadiobutton", background=[("active", P["card"])], indicatorcolor=[("selected", P["primary"])],
              indicatorbackground=[("selected", P["primary"])])
        s.configure("Card.TCheckbutton", background=P["card"], foreground=P["text"], focuscolor=P["card"], indicatorbackground=P["field"],
                    upperbordercolor=P["border"], lowerbordercolor=P["border"])
        s.map("Card.TCheckbutton", background=[("active", P["card"])], indicatorbackground=[("selected", P["primary"])])
        s.configure("TEntry", fieldbackground=P["field"], foreground=P["text"], insertcolor=P["text"], bordercolor=P["border"],
                    lightcolor=P["border"], darkcolor=P["border"], padding=6)
        s.map("TEntry", bordercolor=[("focus", P["primary"])], lightcolor=[("focus", P["primary"])], darkcolor=[("focus", P["primary"])])
        s.configure("TCombobox", fieldbackground=P["field"], background=P["card"], foreground=P["text"], arrowcolor=P["muted"],
                    bordercolor=P["border"], lightcolor=P["border"], darkcolor=P["border"], selectbackground=P["field"],
                    selectforeground=P["text"], padding=6)
        s.map("TCombobox", fieldbackground=[("readonly", P["field"]), ("disabled", P["border"])], foreground=[("readonly", P["text"])],
              selectbackground=[("readonly", P["field"])], selectforeground=[("readonly", P["text"])],
              bordercolor=[("focus", P["primary"])])
        self.root.option_add("*TCombobox*Listbox.background", P["field"])
        self.root.option_add("*TCombobox*Listbox.foreground", P["text"])
        self.root.option_add("*TCombobox*Listbox.selectBackground", P["primary"])
        self.root.option_add("*TCombobox*Listbox.selectForeground", P["primary_fg"])
        s.configure("TScrollbar", background=P["border"], troughcolor=P["card"], bordercolor=P["card"], arrowcolor=P["muted"],
                    lightcolor=P["border"], darkcolor=P["border"])
        s.configure("Horizontal.TProgressbar", troughcolor=P["border"], background=P["primary"], bordercolor=P["card"],
                    lightcolor=P["primary"], darkcolor=P["primary"])
        for b in self.borders:
            b.configure(bg=P["border"])
        if hasattr(self, "log"):
            self.log.configure(bg=P["log_bg"], fg=P["log_fg"], insertbackground=P["log_fg"], highlightbackground=P["border"],
                               selectbackground=P["primary"])
            self.log.tag_configure("ok", foreground=P["ok"])
            self.log.tag_configure("err", foreground=P["err"])
            self.log.tag_configure("head", foreground=P["head"], font=("Consolas", 9, "bold"))
        if hasattr(self, "theme_btn"):
            self.theme_btn.configure(text="\u2600 Light" if self.mode == "dark" else "\U0001F319 Dark")
        self._style_tabs()

    def toggle_theme(self):
        self.mode = "dark" if self.mode == "light" else "light"
        self.P = PALETTES[self.mode]
        self.apply_theme()

    # ------------------------------------------------------------------ helpers to build cards
    def _card(self, parent, **pack):
        outer = tk.Frame(parent, bg=self.P["border"])
        self.borders.append(outer)
        inner = ttk.Frame(outer, style="Card.TFrame", padding=22)
        inner.pack(fill="both", expand=True, padx=1, pady=1)
        return outer, inner

    def _field_row(self, parent, label):
        row = ttk.Frame(parent, style="Card.TFrame")
        row.pack(fill="x", pady=6)
        ttk.Label(row, text=label, style="Card.TLabel", width=18).pack(side="left")
        return row

    def _run_button(self, parent, text, cmd):
        b = ttk.Button(parent, text=text, style="Primary.TButton", command=cmd)
        self.run_buttons.append(b)
        return b

    # ------------------------------------------------------------------ header
    def _build_header(self):
        left = ttk.Frame(self.header, style="TFrame")
        left.pack(side="left")
        ttk.Label(left, text=APP_TITLE, style="Title.TLabel").pack(anchor="w")
        ttk.Label(left, text="Extract  \u2192  Analyze  \u2192  Power BI      (the console scripts still work exactly as before)", style="Sub.TLabel").pack(anchor="w")
        right = ttk.Frame(self.header, style="TFrame")
        right.pack(side="right")
        self.theme_btn = ttk.Button(right, text="\U0001F319 Dark", style="Ghost.TButton", command=self.toggle_theme)
        self.theme_btn.pack(side="right", padx=(8, 0))
        ttk.Button(right, text="\U0001F4C1 Projects", style="Ghost.TButton", command=lambda: self._open_dir(PROJECTS)).pack(side="right", padx=(8, 0))
        ttk.Button(right, text="\U0001F4C1 Raw_Data", style="Ghost.TButton", command=lambda: self._open_dir(RAW)).pack(side="right", padx=(8, 0))

    def _open_dir(self, p):
        p.mkdir(parents=True, exist_ok=True)
        open_path(p)

    # ------------------------------------------------------------------ tabs
    def _build_tabs(self):
        bar = ttk.Frame(self.body, style="TFrame")
        bar.pack(fill="x", pady=(0, 8))
        titles = ["0   Setup", "1   Extract", "2   Analyze", "3   Power BI"]
        for i, t in enumerate(titles):
            b = ttk.Button(bar, text=t, style="Tab.TButton", command=lambda i=i: self.select_tab(i))
            b.pack(side="left", padx=(0, 6))
            self.tab_buttons.append(b)
        self.content = ttk.Frame(self.body, style="TFrame")
        self.content.pack(fill="both", expand=True)
        for i, builder in enumerate((self._panel0, self._panel1, self._panel2, self._panel3)):
            outer, inner = self._card(self.content)
            builder(inner)
            self.panels[i] = outer

    def _style_tabs(self):
        for i, b in enumerate(self.tab_buttons):
            b.configure(style="TabOn.TButton" if i == self.current_tab else "Tab.TButton")

    def select_tab(self, i):
        self.current_tab = i
        for k, p in self.panels.items():
            p.pack_forget()
        self.panels[i].pack(fill="both", expand=True)
        self._style_tabs()
        if i in (2, 3):
            self.refresh_projects()

    # ------------------------------------------------------------------ step 0
    def _panel0(self, f):
        ttk.Label(f, text="Step 0 \u2014 Setup", style="CardH.TLabel").pack(anchor="w")
        ttk.Label(f, text="Creates the Raw_Data and Projects folders, checks Python and the libraries (offers to install missing ones),\n"
                          "and checks that every script is present and has no syntax error. Safe to run any time.",
                  style="Muted.TLabel", justify="left").pack(anchor="w", pady=(4, 18))
        row = ttk.Frame(f, style="Card.TFrame")
        row.pack(anchor="w")
        self._run_button(row, "Check & prepare", self.run_step0).pack(side="left")
        ttk.Button(row, text="Open workspace folder", style="Ghost.TButton", command=lambda: open_path(ROOT)).pack(side="left", padx=10)

    # ------------------------------------------------------------------ step 1
    def _panel1(self, f):
        ttk.Label(f, text="Step 1 \u2014 Extract", style="CardH.TLabel").pack(anchor="w")
        ttk.Label(f, text="Pick where your data comes from. Original files are never changed (a copy is kept in Raw_Data).",
                  style="Muted.TLabel").pack(anchor="w", pady=(4, 12))
        self.kind = tk.IntVar(value=1)
        row = self._field_row(f, "Source type")
        for v, t in ((1, "Excel"), (2, "CSV / JSON"), (3, "PDF"), (4, "Website")):
            ttk.Radiobutton(row, text=t, value=v, variable=self.kind, style="Card.TRadiobutton", command=self._kind_changed).pack(side="left", padx=(0, 18))

        self.file_var = tk.StringVar()
        self.file_row = self._field_row(f, "File")
        ttk.Entry(self.file_row, textvariable=self.file_var).pack(side="left", fill="x", expand=True)
        ttk.Button(self.file_row, text="Browse...", style="Ghost.TButton", command=self.browse_source).pack(side="left", padx=(8, 0))

        self.url_var = tk.StringVar()
        self.url_row = self._field_row(f, "Website link")
        ttk.Entry(self.url_row, textvariable=self.url_var).pack(side="left", fill="x", expand=True)

        self.pdf_mode = tk.StringVar(value=PDF_MODES[0])
        self.pdf_row = self._field_row(f, "Extract from PDF")
        ttk.Combobox(self.pdf_row, textvariable=self.pdf_mode, values=PDF_MODES, state="readonly", width=24).pack(side="left")
        self.ocr_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.pdf_row, text="Try OCR on scanned pages (text modes)", variable=self.ocr_var, style="Card.TCheckbutton").pack(side="left", padx=16)

        self.web_mode = tk.StringVar(value=WEB_MODES[0])
        self.web_row = self._field_row(f, "Extract from site")
        cb = ttk.Combobox(self.web_row, textvariable=self.web_mode, values=WEB_MODES, state="readonly", width=34)
        cb.pack(side="left")
        cb.bind("<<ComboboxSelected>>", lambda _e: self._kind_changed())
        self.sel_var = tk.StringVar()
        self.sel_row = self._field_row(f, "CSS selector")
        ttk.Entry(self.sel_row, textvariable=self.sel_var).pack(side="left", fill="x", expand=True)
        ttk.Label(self.sel_row, text="e.g. div.product h2", style="Muted.TLabel").pack(side="left", padx=8)

        self.act1 = ttk.Frame(f, style="Card.TFrame")
        self.act1.pack(anchor="w", pady=(16, 0))
        self._run_button(self.act1, "Run Extract", self.run_step1).pack(side="left")
        ttk.Button(self.act1, text="Open Step 1 results", style="Ghost.TButton", command=self.open_step1_results).pack(side="left", padx=10)
        self._kind_changed()

    def _kind_changed(self):
        k = self.kind.get()
        for r in (self.file_row, self.url_row, self.pdf_row, self.web_row, self.sel_row):
            r.pack_forget()
        if k in (1, 2, 3):
            self.file_row.pack(fill="x", pady=6, before=self.act1)
        if k == 3:
            self.pdf_row.pack(fill="x", pady=6, before=self.act1)
        if k == 4:
            self.url_row.pack(fill="x", pady=6, before=self.act1)
            self.web_row.pack(fill="x", pady=6, before=self.act1)
            if self.web_mode.get() == WEB_MODES[4]:
                self.sel_row.pack(fill="x", pady=6, before=self.act1)

    def browse_source(self):
        k = self.kind.get()
        sub = {1: "excel", 2: "csv", 3: "pdf"}[k]
        types = {1: EXCEL_TYPES, 2: CSV_TYPES, 3: PDF_TYPES}[k]
        RAW_SUB[sub].mkdir(parents=True, exist_ok=True)
        p = filedialog.askopenfilename(parent=self.root, title="Pick your file", initialdir=str(RAW_SUB[sub]), filetypes=types)
        if p:
            self.file_var.set(p)

    def open_step1_results(self):
        found = self._projects_with(1, "*_ready*")
        sel = found[0][0] if found else None
        open_path(PROJECTS / sel / STEP_DIR[1] if sel else PROJECTS)

    # ------------------------------------------------------------------ step 2
    def _panel2(self, f):
        ttk.Label(f, text="Step 2 \u2014 Analyze", style="CardH.TLabel").pack(anchor="w")
        ttk.Label(f, text="Projects that finished Step 1 (newest first). The program asks you only about columns it is not sure of.",
                  style="Muted.TLabel").pack(anchor="w", pady=(4, 12))
        self._display_to_project = {}
        self.p2 = tk.StringVar()
        row = self._field_row(f, "Project")
        self.cb2 = ttk.Combobox(row, textvariable=self.p2, state="readonly", width=70)
        self.cb2.pack(side="left")
        ttk.Button(row, text="\u21BB", style="Ghost.TButton", width=3, command=self.refresh_projects).pack(side="left", padx=8)
        act = ttk.Frame(f, style="Card.TFrame")
        act.pack(anchor="w", pady=(16, 0))
        self._run_button(act, "Run Analysis", self.run_step2).pack(side="left")
        ttk.Button(act, text="Open analysis (.xlsx)", style="Ghost.TButton", command=self.open_analysis).pack(side="left", padx=10)
        ttk.Button(act, text="Open Step 2 folder", style="Ghost.TButton", command=lambda: self._open_step_dir(self._real_project(self.p2), 2)).pack(side="left")

    # ------------------------------------------------------------------ step 3
    def _panel3(self, f):
        ttk.Label(f, text="Step 3 \u2014 Power BI", style="CardH.TLabel").pack(anchor="w")
        ttk.Label(f, text="Projects analyzed in Step 2 (newest first). Builds ONE Power BI project (.pbip) for the whole file.",
                  style="Muted.TLabel").pack(anchor="w", pady=(4, 12))
        self.p3 = tk.StringVar()
        row = self._field_row(f, "Project")
        self.cb3 = ttk.Combobox(row, textvariable=self.p3, state="readonly", width=70)
        self.cb3.pack(side="left")
        ttk.Button(row, text="\u21BB", style="Ghost.TButton", width=3, command=self.refresh_projects).pack(side="left", padx=8)
        self.theme3 = tk.StringVar(value=THEME_CHOICES[0])
        row2 = self._field_row(f, "Dashboard colours")
        for t in THEME_CHOICES:
            ttk.Radiobutton(row2, text=t, value=t, variable=self.theme3, style="Card.TRadiobutton").pack(side="left", padx=(0, 18))
        act = ttk.Frame(f, style="Card.TFrame")
        act.pack(anchor="w", pady=(16, 0))
        self._run_button(act, "Build Power BI", self.run_step3).pack(side="left")
        ttk.Button(act, text="Open .pbip file", style="Ghost.TButton", command=self.open_pbip).pack(side="left", padx=10)
        ttk.Button(act, text="Open Step 3 folder", style="Ghost.TButton", command=lambda: self._open_step_dir(self._real_project(self.p3), 3)).pack(side="left")

    # ------------------------------------------------------------------ project lists (light: no heavy imports)
    @staticmethod
    def _projects_with(step_no, pattern, exts=None):
        found = []
        if PROJECTS.exists():
            for pdir in PROJECTS.glob("*"):
                if pdir.is_dir():
                    files = sorted(f for f in (pdir / STEP_DIR[step_no]).glob(pattern) if exts is None or f.suffix.lower() in exts)
                    if files:
                        found.append((max(f.stat().st_mtime for f in files), pdir.name, files))
        found.sort(key=lambda t: t[0], reverse=True)
        return [(n, f) for _, n, f in found]

    SEP = "  \u2014  "                                           # "<ProjectName>  —  <filename>"

    def _real_project(self, var):
        """The real project name behind what the drop-down shows (the display text also carries the file name)."""
        txt = var.get()
        return self._display_to_project.get(txt, txt.split(self.SEP)[0].strip() if self.SEP in txt else txt.strip())

    def refresh_projects(self):
        r1 = [(n, f) for n, f in self._projects_with(1, "*_ready*", (".xlsx", ".csv"))]
        r2 = [(n, f) for n, f in self._projects_with(2, "*_meta.json")]
        self._display_to_project = {}
        for cb, var, rows in ((self.cb2, self.p2, r1), (self.cb3, self.p3, r2)):
            keep = self._real_project(var) if var.get() else ""          # keep the same project selected after a refresh
            shown = []
            for name, files in rows:
                label = f"{name}{self.SEP}{files[0].name}"
                self._display_to_project[label] = name
                shown.append(label)
            cb["values"] = shown
            pick = next((lbl for lbl in shown if self._display_to_project[lbl] == keep), shown[0] if shown else "")
            var.set(pick)

    def _open_step_dir(self, project, step_no):
        if not project:
            return messagebox.showinfo(APP_TITLE, "No project selected.")
        d = PROJECTS / project / STEP_DIR[step_no]
        open_path(d if d.exists() else PROJECTS / project)

    def open_analysis(self):
        p = self._real_project(self.p2)
        if not p:
            return messagebox.showinfo(APP_TITLE, "Pick a project first.")
        files = sorted((PROJECTS / p / STEP_DIR[2]).glob("*_analysis.xlsx"))
        if not files:
            return messagebox.showinfo(APP_TITLE, "This project has no analysis file yet. Click 'Run Analysis' first.")
        open_path(files[0])

    def open_pbip(self):
        p = self._real_project(self.p3)
        if not p:
            return messagebox.showinfo(APP_TITLE, "Pick a project first.")
        files = sorted((PROJECTS / p / STEP_DIR[3]).rglob("*.pbip"))
        if not files:
            return messagebox.showinfo(APP_TITLE, "This project has no .pbip file yet. Click 'Build Power BI' first.")
        open_path(files[0])

    # ------------------------------------------------------------------ log + footer
    def _build_log(self):
        head = ttk.Frame(self.log_box, style="TFrame")
        head.pack(fill="x", pady=(0, 4))
        ttk.Label(head, text="LIVE CONSOLE LOG", style="LogHead.TLabel").pack(side="left")
        self.toggle_btn = ttk.Button(head, text="Hide \u25BC", style="Ghost.TButton", width=8, command=self.toggle_log)
        self.toggle_btn.pack(side="right")
        ttk.Button(head, text="Clear", style="Ghost.TButton", width=7, command=self.clear_log).pack(side="right", padx=6)
        self.log_frame = ttk.Frame(self.log_box, style="TFrame")
        self.log_frame.pack(fill="x")
        self.log = tk.Text(self.log_frame, height=11, wrap="word", relief="flat", bd=0, padx=10, pady=8, font=("Consolas", 9),
                           highlightthickness=1, state="disabled")
        sb = ttk.Scrollbar(self.log_frame, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=sb.set)
        self.log.pack(side="left", fill="x", expand=True)
        sb.pack(side="right", fill="y")

    def toggle_log(self, force=None):
        want = (not self.log_open) if force is None else force
        if want == self.log_open:
            return
        self.log_open = want
        if want:
            self.log_frame.pack(fill="x")
        else:
            self.log_frame.pack_forget()
        self.toggle_btn.configure(text="Hide \u25BC" if want else "Show \u25B2")

    def clear_log(self):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _build_footer(self):
        self.status = tk.StringVar(value="Ready")
        ttk.Label(self.footer, textvariable=self.status, style="Status.TLabel").pack(side="left")
        self.bar = ttk.Progressbar(self.footer, mode="indeterminate", length=120)
        ttk.Label(self.footer, text=COPYRIGHT, style="Foot.TLabel").pack(side="right")

    def _post(self, fn):
        """Called from the worker thread: run fn() later on the Tk thread (Tk is not thread-safe)."""
        self.events.put(fn)

    def _pump_log(self):
        self._drain_now()
        try:
            while True:
                self.events.get_nowait()()
        except queue.Empty:
            pass
        except Exception:  # noqa: BLE001
            traceback.print_exc()
        self.root.after(60, self._pump_log)

    def _append(self, text):
        self.log.configure(state="normal")
        for line in text.splitlines(keepends=True):
            low = line.lower()
            tag = None
            if line.startswith("====") or "STEP " in line and (" DONE" in line or " OF 3" in line.upper() or "of 3" in line):
                tag = "head"
            elif any(w in low for w in ("error", "went wrong", "missing", "failed", "skipped", "cannot", "could not", "cancelled")):
                tag = "err"
            elif any(w in low for w in (" done", "ok  ", "created", ">>>", "saved")):
                tag = "ok"
            self.log.insert("end", line, tag) if tag else self.log.insert("end", line)
            self.tail.append(line)
        self.log.see("end")
        self.log.configure(state="disabled")

    # ------------------------------------------------------------------ job runner
    def _import(self, name):
        if name not in self.modules:
            print(f"(loading {name} ...)")
            self.modules[name] = importlib.import_module(name)
        return self.modules[name]

    @contextlib.contextmanager
    def _patched(self, module, **repl):
        old = {k: getattr(module, k) for k in repl if hasattr(module, k)}
        for k, v in repl.items():
            setattr(module, k, v)
        try:
            yield
        finally:
            for k, v in old.items():
                setattr(module, k, v)

    def run_job(self, title, fn):
        if self.busy:
            return messagebox.showinfo(APP_TITLE, "Something is already running. Please wait until it finishes.")
        self.busy = True
        for b in self.run_buttons:
            b.state(["disabled"])
        self.status.set(f"Running: {title} ...")
        self.bar.pack(side="left", padx=12)
        self.bar.start(12)
        self.toggle_log(True)
        threading.Thread(target=self._worker, args=(title, fn), daemon=True).start()

    def _worker(self, title, fn):
        w = LogWriter(self.logq)
        old_input = builtins.input
        builtins.input = self._input_fallback
        ok, note = False, ""
        try:
            with contextlib.redirect_stdout(w), contextlib.redirect_stderr(w):
                try:
                    fn()
                    ok = True
                except Cancelled:
                    note = "cancelled"
                    print("\n[Cancelled: you closed a question window.]")
                except SystemExit as e:
                    note = "stopped"
                    print(f"\n[Stopped] {e.code if isinstance(e.code, str) else ''}".rstrip())
                except Exception:  # noqa: BLE001
                    note = "failed"
                    print("\nSomething went wrong:\n" + traceback.format_exc())
        finally:
            builtins.input = old_input
            self._post(lambda: self._job_done(title, ok, note))

    def _job_done(self, title, ok, note):
        self.busy = False
        self.bar.stop()
        self.bar.pack_forget()
        for b in self.run_buttons:
            b.state(["!disabled"])
        self.status.set(f"{title}: finished" if ok else f"{title}: {note or 'stopped'}")
        self.refresh_projects()

    # ------------------------------------------------------------------ bridges: step scripts -> dialogs
    def _on_main(self, func):
        """Run func() on the Tk thread and wait for its result (used by the worker thread)."""
        box, ev = {}, threading.Event()

        def go():
            try:
                box["v"] = func()
            except BaseException as e:  # noqa: BLE001
                box["e"] = e
            ev.set()
        self._post(go)
        ev.wait()
        if "e" in box:
            raise box["e"]
        return box.get("v")

    def _drain_now(self):
        chunks = []
        try:
            while True:
                chunks.append(self.logq.get_nowait())
        except queue.Empty:
            pass
        if chunks:
            self._append("".join(chunks))

    def _modal(self, make):
        box, ev = {}, threading.Event()

        def go():
            try:
                self._drain_now()   # show everything printed so far, then the question
                self.root.lift()
                dlg = make(list(self.tail)[-25:])
                dlg.bind("<Destroy>", lambda e: (box.update(res=dlg.result, cancelled=dlg.cancelled), ev.set()) if e.widget is dlg else None)
            except BaseException:  # noqa: BLE001  (never leave the worker waiting forever)
                box.update(res=None, cancelled=True)
                ev.set()
                raise
        self._post(go)
        ev.wait()
        if box.get("cancelled"):
            raise Cancelled()
        return box["res"]

    def ask_choice(self, question, options):
        return self._modal(lambda tail: ChoiceDialog(self, question, list(options), tail))

    def ask_line(self, prompt):
        return self._modal(lambda tail: TextDialog(self, prompt, tail))

    def _input_fallback(self, prompt=""):
        """Safety net: any plain input() call in a step becomes a text dialog."""
        return self.ask_line(str(prompt) or "Please type:")

    def _router(self, presets):
        """ask_number replacement: answers from the window when it can, otherwise shows a dialog."""
        def ask_number(question, options):
            for key, val in presets.items():
                if key in question:
                    print(f"\n{question.strip()}\n  -> {options[val - 1] if 1 <= val <= len(options) else val}   (from the window)")
                    return val
            print("\n" + question)
            for i, t in enumerate(options, 1):
                print(f"  {i}) {t}")
            v = self.ask_choice(question, options)
            print(f"  -> you chose: {v}) {options[v - 1]}")
            return v
        return ask_number

    def _text_router(self, presets):
        def ask_text(prompt):
            for key, val in presets.items():
                if key in prompt and val:
                    print(f"\n{prompt.strip()} {val}   (from the window)")
                    return val
            v = self.ask_line(prompt)
            print(f"\n{prompt.strip()} {v}")
            return v
        return ask_text

    def _browse_gui(self, start, want="file", exts=None, title="Pick a file", page_size=20):
        def pick():
            if want == "folder":
                return filedialog.askdirectory(parent=self.root, title=title, initialdir=str(start))
            ft = [("Allowed files", " ".join("*" + e for e in exts))] if exts else []
            return filedialog.askopenfilename(parent=self.root, title=title, initialdir=str(start), filetypes=ft + [("All files", "*.*")])
        p = self._on_main(pick)
        if not p:
            raise Cancelled()
        return Path(p)

    # ------------------------------------------------------------------ the four steps
    def run_step0(self):
        def job():
            S0 = self._import("Step0_Setup")

            def gui_install(pkgs):
                print(f"\nInstalling: {', '.join(pkgs)} ...")
                cmd = [sys.executable, "-m", "pip", "install", *pkgs]
                kw = dict(creationflags=0x08000000) if os.name == "nt" else {}  # no extra console window
                p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace", **kw)
                for line in p.stdout:
                    print("  " + line.rstrip())
                p.wait()
                if p.returncode != 0:
                    print("\nThe installation did not finish (no internet?). You can run this yourself later:")
                    print(f"   {Path(sys.executable).name} -m pip install {' '.join(pkgs)}")
                return p.returncode == 0
            with self._patched(S0, ask_number=self._router({}), install=gui_install):
                S0.main()
        self.run_job("Step 0 (Setup)", job)

    def run_step1(self):
        k = self.kind.get()
        p = {"kind": k, "file": self.file_var.get().strip().strip('"'), "url": self.url_var.get().strip(), "selector": self.sel_var.get().strip(),
             "ocr": bool(self.ocr_var.get())}
        if k in (1, 2, 3):
            if not p["file"] or not Path(p["file"]).is_file():
                return messagebox.showwarning(APP_TITLE, "Please choose a file first (use Browse...).")
        else:
            if not p["url"].lower().startswith(("http://", "https://")):
                return messagebox.showwarning(APP_TITLE, "The link must start with http:// or https://")
        if k == 3:
            p["mode_idx"] = PDF_MODES.index(self.pdf_mode.get()) + 1
        if k == 4:
            p["mode_idx"] = WEB_MODES.index(self.web_mode.get()) + 1
            if p["mode_idx"] == 5 and not p["selector"]:
                return messagebox.showwarning(APP_TITLE, "Please type the CSS selector (example: div.product h2).")

        def job():
            S1 = self._import("Step1_Extract")
            presets = {"Where does your data come from?": k}
            if k in (3, 4):
                presets["What do you want to extract?"] = p["mode_idx"]
            if k == 3:
                presets["scanned picture"] = 2 if p["ocr"] else 1
            texts = {"Paste the website link": p["url"], "CSS selector": p["selector"]}
            sub = {1: "excel", 2: "csv", 3: "pdf"}.get(k)
            with self._patched(S1, ask_number=self._router(presets), ask_text=self._text_router(texts), browse=self._browse_gui,
                               pick_raw_file=lambda _kind: S1.register_raw(Path(p["file"]), sub)):
                S1.ensure_folders()
                S1.run_once()
        self.run_job("Step 1 (Extract)", job)

    def run_step2(self):
        project = self._real_project(self.p2)
        if not project:
            return messagebox.showinfo(APP_TITLE, "No project is ready for Step 2 yet. Run Step 1 first.")
        found = dict(self._projects_with(1, "*_ready*", (".xlsx", ".csv")))
        if project not in found:
            return messagebox.showwarning(APP_TITLE, "The Step 1 file of this project was not found. Click the refresh button.")
        ready = found[project][0]

        def job():
            S2 = self._import("Step2_Analyze")
            with self._patched(S2, ask_number=self._router({}), ask_text=self._text_router({}), browse=self._browse_gui,
                               choose_input=lambda: (ready, project)):
                S2.main()
        self.run_job("Step 2 (Analyze)", job)

    def run_step3(self):
        project = self._real_project(self.p3)
        if not project:
            return messagebox.showinfo(APP_TITLE, "No project is ready for Step 3 yet. Run Step 2 first.")
        found = dict(self._projects_with(2, "*_meta.json"))
        if project not in found:
            return messagebox.showwarning(APP_TITLE, "The Step 2 result of this project was not found. Click the refresh button.")
        meta = found[project][0]
        theme = self.theme3.get()

        def job():
            S3 = self._import("Step3_PowerBI")
            names = list(S3.THEMES)
            idx = next((i for i, n in enumerate(names, 1) if n.lower().startswith(theme.lower())), 1)
            with self._patched(S3, ask_number=self._router({"colour theme": idx}), ask_text=self._text_router({}), browse=self._browse_gui,
                               choose_meta=lambda: (meta, project)):
                S3.main()
        self.run_job("Step 3 (Power BI)", job)

    # ------------------------------------------------------------------ close
    def _on_close(self):
        if self.busy and not messagebox.askyesno(APP_TITLE, "A step is still running. Close anyway?"):
            return
        self.root.destroy()


def main():
    try:  # sharp text on high-DPI Windows screens
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:  # noqa: BLE001
        pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
