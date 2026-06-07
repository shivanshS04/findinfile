#!/usr/bin/env python3
"""
Spotlight — Find in Files
Multi-keyword search with relevance ranking.
Requires: pip install pdfplumber openpyxl
"""

import os, re, sys, threading, warnings, subprocess
from pathlib import Path
import tkinter as tk
import tkinter.font as tkFont
from tkinter import ttk, filedialog, messagebox

warnings.filterwarnings("ignore")

# ── platform font ──────────────────────────────────────────────────────────────
FAM = ("Segoe UI" if sys.platform == "win32"
       else "SF Pro Display" if sys.platform == "darwin"
       else "Ubuntu")

# ── file type sets ─────────────────────────────────────────────────────────────
TEXT_EXTS = {
    ".txt", ".md", ".csv", ".log", ".json", ".xml", ".yaml", ".yml",
    ".html", ".htm", ".css", ".js", ".ts", ".jsx", ".tsx", ".py",
    ".java", ".c", ".cpp", ".h", ".cs", ".go", ".rs", ".rb", ".php",
    ".sh", ".bat", ".ps1", ".sql", ".ini", ".cfg", ".toml", ".env",
}
PDF_EXTS   = {".pdf"}
EXCEL_EXTS = {".xlsx", ".xls", ".xlsm", ".xlsb"}
TYPE_LABEL = {"text": "[TXT]", "pdf": "[PDF]", "excel": "[XLS]"}

# ── theme palettes ─────────────────────────────────────────────────────────────
LIGHT = dict(
    BG="#F0EFF8", CARD="#FFFFFF", CARD2="#ECEAF6", BORDER="#D5D2EE",
    ACCENT="#5346E0", ACCENT_H="#3D31C4", ACCENT_DIM="#EAE7FB",
    TEXT="#1A1740", MUTED="#8680B0", FAINT="#C2BEDE",
    SUCCESS="#15803D", WARN="#B45309",
    TAG_BG="#EAE6FD", TAG_FG="#4B40C2", TAG_X="#C0392B",
    RANK1="#15803D", RANK2="#5346E0",
    SEL="#DDD9FA", TOGGLE="Dark mode",
    TRACK="#E0DDEE", THUMB="#B0AACC",
)
DARK = dict(
    BG="#111019", CARD="#1A1927", CARD2="#22203A", BORDER="#2D2B45",
    ACCENT="#7B6EEF", ACCENT_H="#A599F5", ACCENT_DIM="#2A2548",
    TEXT="#E6E3FF", MUTED="#7975A5", FAINT="#3D3960",
    SUCCESS="#4ADE80", WARN="#FCD34D",
    TAG_BG="#2B2750", TAG_FG="#C4BCFF", TAG_X="#F87171",
    RANK1="#4ADE80", RANK2="#A599F5",
    SEL="#2B2750", TOGGLE="Light mode",
    TRACK="#22203A", THUMB="#4A4670",
)

# ── searchers ──────────────────────────────────────────────────────────────────
def search_text_file(path, patterns):
    results = []
    try:
        with open(path, "r", encoding="utf-8", errors="replace") as f:
            for lineno, line in enumerate(f, 1):
                hc = sum(1 for p in patterns if p.search(line))
                if hc:
                    results.append((f"Line {lineno}", line.strip()[:200], hc))
    except Exception as e:
        results.append(("Error", str(e), 0))
    return results

def _pdf_pages(path):
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            pages = [(i, pg.extract_text() or "") for i, pg in enumerate(pdf.pages, 1)]
            if any(t.strip() for _, t in pages):
                yield from pages; return
    except Exception: pass
    try:
        from pypdf import PdfReader
        reader = PdfReader(str(path))
        pages = [(i, pg.extract_text() or "") for i, pg in enumerate(reader.pages, 1)]
        if any(t.strip() for _, t in pages):
            yield from pages; return
    except Exception: pass
    try:
        from pdfminer.high_level import extract_text_to_fp
        from pdfminer.layout import LAParams
        import io
        buf = io.StringIO()
        with open(path, "rb") as f:
            extract_text_to_fp(f, buf, laparams=LAParams(), output_type="text", codec="utf-8")
        text = buf.getvalue()
        if text.strip(): yield (1, text)
    except Exception: pass

def search_pdf_file(path, patterns):
    results = []
    try:
        for pn, text in _pdf_pages(path):
            for line in text.splitlines():
                hc = sum(1 for p in patterns if p.search(line))
                if hc:
                    results.append((f"Page {pn}", line.strip()[:200], hc))
    except Exception as e:
        results.append(("Error", str(e), 0))
    return results

def search_excel_file(path, patterns):
    try:
        import openpyxl
    except ImportError:
        return [("Error", "openpyxl not installed", 0)]
    results = []
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for sname in wb.sheetnames:
            for row in wb[sname].iter_rows():
                for cell in row:
                    val = str(cell.value) if cell.value is not None else ""
                    hc = sum(1 for p in patterns if p.search(val))
                    if hc:
                        results.append((f"{sname}!{cell.coordinate}", val[:200], hc))
        wb.close()
    except Exception as e:
        results.append(("Error", str(e), 0))
    return results

def file_type(path):
    ext = path.suffix.lower()
    if ext in TEXT_EXTS:  return "text"
    if ext in PDF_EXTS:   return "pdf"
    if ext in EXCEL_EXTS: return "excel"
    return None

def open_file(path_str):
    p = Path(path_str)
    if not p.exists():
        messagebox.showerror("Not found", f"File no longer exists:\n{path_str}")
        return
    try:
        if sys.platform == "win32":    os.startfile(path_str)
        elif sys.platform == "darwin": subprocess.Popen(["open", path_str])
        else:                          subprocess.Popen(["xdg-open", path_str])
    except Exception as e:
        messagebox.showerror("Could not open", str(e))


# ══════════════════════════════════════════════════════════════════════════════
#  Custom widgets
# ══════════════════════════════════════════════════════════════════════════════

class ToggleSwitch(tk.Canvas):
    """Animated iOS-style toggle switch replacing tk.Checkbutton."""
    W, H = 38, 20

    def __init__(self, parent, variable, theme, label="", bg_color=None, **kw):
        super().__init__(parent,
                         width=self.W + (90 if label else 0),
                         height=self.H,
                         bd=0, highlightthickness=0, **kw)
        self._var   = variable
        self._theme = theme
        self._label = label
        self._bg    = bg_color
        self._anim_x = None
        self.bind("<Button-1>", self._toggle)
        variable.trace_add("write", lambda *_: self._draw())
        self._draw()

    def _toggle(self, _=None):
        self._var.set(not self._var.get())

    def _draw(self):
        T  = self._theme
        bg = self._bg or T["CARD"]
        self.configure(bg=bg)
        self.delete("all")
        on   = bool(self._var.get())
        fill = T["ACCENT"] if on else T["TRACK"]
        r    = self.H // 2
        # pill track
        self.create_oval(0, 0, self.H, self.H, fill=fill, outline="")
        self.create_oval(self.W - self.H, 0, self.W, self.H, fill=fill, outline="")
        self.create_rectangle(r, 0, self.W - r, self.H, fill=fill, outline="")
        # knob
        pad = 3
        cx  = (self.W - r) if on else r
        self.create_oval(cx - r + pad, pad, cx + r - pad, self.H - pad,
                         fill="white", outline="")
        # label
        if self._label:
            self.create_text(self.W + 8, self.H // 2,
                             anchor="w", text=self._label,
                             font=(FAM, 10), fill=T["TEXT"])

    def apply_theme(self, theme, bg_color=None):
        self._theme = theme
        self._bg    = bg_color or theme["CARD"]
        self._draw()


class SegmentedControl(tk.Frame):
    """Pill-style segmented control replacing radio buttons."""

    def __init__(self, parent, options, variable, theme, fonts, **kw):
        T = theme
        super().__init__(parent, bg=T["CARD2"],
                         highlightthickness=1,
                         highlightbackground=T["BORDER"], **kw)
        self._var   = variable
        self._theme = theme
        self._fonts = fonts
        self._opts  = options
        self._btns  = {}

        for i, (val, label) in enumerate(options):
            btn = tk.Label(self, text=label,
                           font=fonts["F9"],
                           padx=16, pady=6, cursor="hand2")
            btn.grid(row=0, column=i * 2, sticky="nsew")
            btn.bind("<Button-1>", lambda e, v=val: self._select(v))
            self._btns[val] = btn
            if i < len(options) - 1:
                tk.Frame(self, width=1, bg=T["BORDER"]).grid(
                    row=0, column=i * 2 + 1, sticky="ns")

        variable.trace_add("write", lambda *_: self._redraw())
        self._redraw()

    def _select(self, val):
        self._var.set(val)

    def _redraw(self):
        T   = self._theme
        cur = self._var.get()
        for val, btn in self._btns.items():
            if val == cur:
                btn.configure(bg=T["ACCENT"], fg="white")
            else:
                btn.configure(bg=T["CARD2"], fg=T["MUTED"])

    def apply_theme(self, theme):
        self._theme = theme
        T = theme
        self.configure(bg=T["CARD2"], highlightbackground=T["BORDER"])
        for child in self.winfo_children():
            if isinstance(child, tk.Frame):
                child.configure(bg=T["BORDER"])
        self._redraw()


class ModernScrollbar(tk.Canvas):
    """Thin, arrow-free custom scrollbar (vertical or horizontal)."""
    THICKNESS = 8

    def __init__(self, parent, orient="vertical", theme=None, command=None, **kw):
        self._orient  = orient
        self._theme   = theme or LIGHT
        self._command = command
        self._frac    = (0.0, 1.0)   # (first, last)
        self._drag_start = None

        if orient == "vertical":
            super().__init__(parent, width=self.THICKNESS,
                             bd=0, highlightthickness=0, **kw)
        else:
            super().__init__(parent, height=self.THICKNESS,
                             bd=0, highlightthickness=0, **kw)

        self.bind("<Configure>",      self._draw)
        self.bind("<ButtonPress-1>",  self._on_press)
        self.bind("<B1-Motion>",      self._on_drag)
        self.bind("<ButtonRelease-1>",self._on_release)
        self.bind("<MouseWheel>",     self._on_wheel)
        self._draw()

    # ── public interface (same as ttk.Scrollbar) ──────────────────────────────
    def set(self, first, last):
        self._frac = (float(first), float(last))
        self._draw()

    def get(self):
        return self._frac

    # ── drawing ───────────────────────────────────────────────────────────────
    def _draw(self, _=None):
        T    = self._theme
        self.configure(bg=T["TRACK"])
        self.delete("all")
        total = (self.winfo_height() if self._orient == "vertical"
                 else self.winfo_width())
        if total < 2:
            return
        first, last = self._frac
        t0 = int(first * total)
        t1 = int(last  * total)
        r  = self.THICKNESS // 2 - 1
        if self._orient == "vertical":
            w = self.THICKNESS
            self.create_oval(1, t0,     w - 1, t0 + r * 2, fill=T["THUMB"], outline="")
            self.create_oval(1, t1 - r * 2, w - 1, t1,    fill=T["THUMB"], outline="")
            if t1 - t0 > r * 2:
                self.create_rectangle(1, t0 + r, w - 1, t1 - r,
                                      fill=T["THUMB"], outline="")
        else:
            h = self.THICKNESS
            self.create_oval(t0,         1, t0 + r * 2, h - 1, fill=T["THUMB"], outline="")
            self.create_oval(t1 - r * 2, 1, t1,         h - 1, fill=T["THUMB"], outline="")
            if t1 - t0 > r * 2:
                self.create_rectangle(t0 + r, 1, t1 - r, h - 1,
                                      fill=T["THUMB"], outline="")

    # ── interaction ───────────────────────────────────────────────────────────
    def _on_press(self, ev):
        self._drag_start = (ev.y if self._orient == "vertical" else ev.x)

    def _on_drag(self, ev):
        if self._drag_start is None or self._command is None:
            return
        total = (self.winfo_height() if self._orient == "vertical"
                 else self.winfo_width())
        if total == 0: return
        pos   = ev.y if self._orient == "vertical" else ev.x
        delta = (pos - self._drag_start) / total
        self._drag_start = pos
        first, last = self._frac
        span = last - first
        new_first = max(0.0, min(1.0 - span, first + delta))
        self._command("moveto", new_first)

    def _on_release(self, _):
        self._drag_start = None

    def _on_wheel(self, ev):
        if self._command:
            self._command("scroll", -1 if ev.delta > 0 else 1, "units")

    def apply_theme(self, theme):
        self._theme = theme
        self._draw()


class KeywordBar(tk.Frame):
    """Inline chip-style multi-keyword input."""

    def __init__(self, parent, theme, fonts, on_change=None, **kw):
        super().__init__(parent, bg=theme["CARD2"], **kw)
        self._keywords  = []
        self._chips     = {}
        self._on_change = on_change
        self._theme     = theme
        self._fonts     = fonts
        self._build()

    def _build(self):
        T = self._theme
        self._inner = tk.Frame(self, bg=T["CARD2"])
        self._inner.pack(side="left", fill="both", expand=True,
                         padx=(6, 2), pady=4)
        self._var   = tk.StringVar()
        self._entry = tk.Entry(
            self._inner, textvariable=self._var,
            font=self._fonts["F10"], relief="flat", bd=0,
            bg=T["CARD2"], fg=T["TEXT"],
            insertbackground=T["ACCENT"],
            highlightthickness=0, width=16,
        )
        self._entry.pack(side="left", ipady=5, ipadx=4)
        self._entry.bind("<Return>",    self._on_enter)
        self._entry.bind("<BackSpace>", self._on_backspace)
        self._entry.bind("<Tab>",       self._on_enter)
        self._hint = tk.Label(self._inner, text="Enter to add",
                              font=self._fonts["F9"],
                              bg=T["CARD2"], fg=T["FAINT"])
        self._hint.pack(side="left", padx=(0, 6))

    def _on_enter(self, _=None):
        word = self._var.get().strip()
        if word and word not in self._keywords:
            self._keywords.append(word)
            self._add_chip(word)
            self._var.set("")
            if self._on_change: self._on_change()
        return "break"

    def _on_backspace(self, _=None):
        if self._var.get() == "" and self._keywords:
            self._remove_chip(self._keywords[-1])

    def _add_chip(self, word):
        T   = self._theme
        chip = tk.Frame(self._inner, bg=T["TAG_BG"],
                        highlightthickness=1,
                        highlightbackground=T["ACCENT"])
        chip.pack(side="left", padx=(0, 5), pady=3, before=self._entry)
        tk.Label(chip, text=word, font=self._fonts["F9"],
                 bg=T["TAG_BG"], fg=T["TAG_FG"],
                 padx=8, pady=3).pack(side="left")
        x = tk.Label(chip, text="x", font=self._fonts["F9"],
                     bg=T["TAG_BG"], fg=T["TAG_X"],
                     padx=6, pady=3, cursor="hand2")
        x.pack(side="left")
        x.bind("<Button-1>", lambda e, w=word: self._remove_chip(w))
        self._chips[word] = chip
        self._hint.pack_forget()
        self._hint.pack(side="left", padx=(0, 6))

    def _remove_chip(self, word):
        if word in self._chips:
            self._chips[word].destroy()
            del self._chips[word]
        if word in self._keywords:
            self._keywords.remove(word)
        if self._on_change: self._on_change()

    def get_keywords(self): return list(self._keywords)
    def clear(self):
        for w in list(self._keywords): self._remove_chip(w)
    def focus(self): self._entry.focus_set()

    def apply_theme(self, T):
        self._theme = T
        self.configure(bg=T["CARD2"])
        self._inner.configure(bg=T["CARD2"])
        self._entry.configure(bg=T["CARD2"], fg=T["TEXT"],
                              insertbackground=T["ACCENT"])
        self._hint.configure(bg=T["CARD2"], fg=T["FAINT"])
        for word, chip in self._chips.items():
            chip.configure(bg=T["TAG_BG"], highlightbackground=T["ACCENT"])
            for ch in chip.winfo_children():
                if isinstance(ch, tk.Label):
                    ch.configure(bg=T["TAG_BG"],
                                 fg=T["TAG_X"] if ch["text"] == "x" else T["TAG_FG"])


# ══════════════════════════════════════════════════════════════════════════════
#  Main app
# ══════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Spotlight — Find in Files")
        self.geometry("1000x780")
        self.minsize(760, 560)
        self._dark       = False
        self._theme      = dict(LIGHT)
        self._folders    = []
        self._stop_flag  = threading.Event()
        self._item_paths = {}
        self._fonts = dict(
            F8   = tkFont.Font(family=FAM, size=8),
            F9   = tkFont.Font(family=FAM, size=9),
            F10  = tkFont.Font(family=FAM, size=10),
            F10B = tkFont.Font(family=FAM, size=10, weight="bold"),
            F11  = tkFont.Font(family=FAM, size=11),
            F19B = tkFont.Font(family=FAM, size=19, weight="bold"),
        )
        # configure ttk style once
        self._sty = ttk.Style(self)
        self._sty.theme_use("clam")
        self._build_ui()
        self._apply_theme()

    # ── UI structure ──────────────────────────────────────────────────────────
    def _build_ui(self):
        F = self._fonts
        T = self._theme

        # accent sidebar
        self._sidebar = tk.Frame(self, width=4)
        self._sidebar.pack(side="left", fill="y")

        # main pane
        self._main = tk.Frame(self)
        self._main.pack(side="left", fill="both", expand=True)

        # ── header ──
        self._hdr = tk.Frame(self._main, pady=22, padx=30)
        self._hdr.pack(fill="x")

        hdr_row = tk.Frame(self._hdr)
        hdr_row.pack(fill="x")
        self._dot = tk.Frame(hdr_row, width=10, height=10)
        self._dot.pack(side="left", padx=(0, 10), pady=7)
        self._h_title = tk.Label(hdr_row, text="Spotlight", font=F["F19B"])
        self._h_title.pack(side="left")
        self._theme_btn = tk.Label(hdr_row, text=T["TOGGLE"],
                                   font=F["F9"],
                                   cursor="hand2", padx=12, pady=5)
        self._theme_btn.pack(side="right", padx=(0, 2))
        self._theme_btn.bind("<Button-1>", lambda _: self._toggle_theme())

        self._h_sub = tk.Label(
            self._hdr,
            text="Search inside documents, PDFs and spreadsheets  —  ranked by keyword coverage",
            font=F["F9"],
        )
        self._h_sub.pack(anchor="w", pady=(3, 0))

        # ── search card ──
        self._card_border = tk.Frame(self._main, highlightthickness=1)
        self._card_border.pack(fill="x", padx=30, pady=(0, 16))
        self._card = tk.Frame(self._card_border, padx=20, pady=18)
        self._card.pack(fill="x")

        def section_label(parent, text):
            lbl = tk.Label(parent, text=text, font=F["F9"], width=10, anchor="w")
            self._sec_labels.append(lbl)
            return lbl

        self._sec_labels = []

        # row: keywords
        self._r_kw = tk.Frame(self._card)
        self._r_kw.pack(fill="x", pady=(0, 14))
        section_label(self._r_kw, "KEYWORDS").pack(side="left")
        self._kbar_border = tk.Frame(self._r_kw, highlightthickness=1)
        self._kbar_border.pack(side="left", fill="x", expand=True)
        self.keyword_bar = KeywordBar(self._kbar_border, T, F,
                                      on_change=lambda: None)
        self.keyword_bar.pack(fill="both", expand=True)
        self.keyword_bar.focus()

        # row: match mode (segmented control)
        self._r_mode = tk.Frame(self._card)
        self._r_mode.pack(fill="x", pady=(0, 14))
        section_label(self._r_mode, "MATCH MODE").pack(side="left")
        self.match_mode = tk.StringVar(value="all")
        self._match_seg = SegmentedControl(
            self._r_mode,
            [("all", "All keywords  (AND)"), ("any", "Any keyword  (OR)")],
            self.match_mode, T, F,
        )
        self._match_seg.pack(side="left")

        # row: options (toggle switches)
        self._r_opts = tk.Frame(self._card)
        self._r_opts.pack(fill="x", pady=(0, 14))
        section_label(self._r_opts, "OPTIONS").pack(side="left")
        self.case_var  = tk.BooleanVar(value=True)
        self.regex_var = tk.BooleanVar(value=False)
        self._tog_case  = ToggleSwitch(self._r_opts, self.case_var,  T, label="Ignore case")
        self._tog_case.pack(side="left", padx=(0, 28))
        self._tog_regex = ToggleSwitch(self._r_opts, self.regex_var, T, label="Use regex")
        self._tog_regex.pack(side="left")

        # row: file types (toggle switches)
        self._r_types = tk.Frame(self._card)
        self._r_types.pack(fill="x", pady=(0, 14))
        section_label(self._r_types, "FILE TYPES").pack(side="left")
        self.type_text  = tk.BooleanVar(value=True)
        self.type_pdf   = tk.BooleanVar(value=True)
        self.type_excel = tk.BooleanVar(value=True)
        self._tog_txt = ToggleSwitch(self._r_types, self.type_text,  T, label="Text & code")
        self._tog_txt.pack(side="left", padx=(0, 28))
        self._tog_pdf = ToggleSwitch(self._r_types, self.type_pdf,   T, label="PDF")
        self._tog_pdf.pack(side="left", padx=(0, 28))
        self._tog_xls = ToggleSwitch(self._r_types, self.type_excel, T, label="Excel")
        self._tog_xls.pack(side="left")

        # row: folders
        self._r_fold = tk.Frame(self._card)
        self._r_fold.pack(fill="x", pady=(0, 6))
        section_label(self._r_fold, "FOLDERS").pack(side="left")
        self.folder_display = tk.Label(self._r_fold,
                                       text="No folders selected",
                                       font=F["F9"], anchor="w",
                                       wraplength=420, justify="left")
        self.folder_display.pack(side="left", fill="x", expand=True)
        self._btn_add = self._pill_btn(self._r_fold, "+ Add folder", self._add_folder)
        self._btn_add.pack(side="left", padx=(8, 4))
        self._btn_clr = self._pill_btn(self._r_fold, "Clear", self._clear_folders)
        self._btn_clr.pack(side="left")

        # divider
        self._div = tk.Frame(self._card, height=1)
        self._div.pack(fill="x", pady=(10, 14))

        # row: actions
        self._r_act = tk.Frame(self._card)
        self._r_act.pack(fill="x")
        self._search_btn = self._accent_btn(self._r_act, "Search", self._start_search)
        self._search_btn.pack(side="left")
        self._stop_btn   = self._pill_btn(self._r_act, "Stop", self._stop_search)
        self._stop_btn.pack(side="left", padx=(10, 0))
        self._stop_btn.configure(state="disabled")
        self.status_label = tk.Label(self._r_act, text="", font=F["F9"])
        self.status_label.pack(side="left", padx=(14, 0))

        # ── results bar ──
        self._res_bar = tk.Frame(self._main, padx=30)
        self._res_bar.pack(fill="x", pady=(2, 6))
        self._res_hdr = tk.Label(self._res_bar, text="Results", font=F["F10B"])
        self._res_hdr.pack(side="left")
        self.results_count = tk.Label(self._res_bar, text="", font=F["F9"])
        self.results_count.pack(side="left", padx=(8, 0))
        # legend
        self._legend = tk.Frame(self._res_bar)
        self._legend.pack(side="right")
        self._dot1 = tk.Frame(self._legend, width=9, height=9)
        self._dot1.pack(side="left", padx=(0, 4))
        self._lbl1 = tk.Label(self._legend, text="All keywords", font=F["F9"])
        self._lbl1.pack(side="left")
        self._dot2 = tk.Frame(self._legend, width=9, height=9)
        self._dot2.pack(side="left", padx=(14, 4))
        self._lbl2 = tk.Label(self._legend, text="Partial match", font=F["F9"])
        self._lbl2.pack(side="left")

        # ── tree area ──
        self._tree_wrap = tk.Frame(self._main, padx=30, pady=0)
        self._tree_wrap.pack(fill="both", expand=True)
        self._tree_border = tk.Frame(self._tree_wrap, highlightthickness=1)
        self._tree_border.pack(fill="both", expand=True)

        # ttk Treeview
        self._sty.configure("Flat.Treeview",
                             background=T["CARD"],
                             fieldbackground=T["CARD"],
                             foreground=T["TEXT"],
                             font=self._fonts["F10"],
                             rowheight=30,
                             borderwidth=0, relief="flat")
        self._sty.configure("Flat.Treeview.Heading",
                             background=T["CARD2"],
                             foreground=T["MUTED"],
                             font=self._fonts["F9"],
                             relief="flat", borderwidth=0)
        self._sty.map("Flat.Treeview",
                      background=[("selected", T["SEL"])],
                      foreground=[("selected", T["ACCENT"])])

        self.tree = ttk.Treeview(self._tree_border,
                                 style="Flat.Treeview",
                                 columns=("location", "match"),
                                 show="tree headings",
                                 selectmode="browse")
        self.tree.heading("#0",       text="File",         anchor="w")
        self.tree.heading("location", text="Where",        anchor="w")
        self.tree.heading("match",    text="Matched text", anchor="w")
        self.tree.column("#0",       width=280, minwidth=160, stretch=True)
        self.tree.column("location", width=120, minwidth=80,  stretch=False)
        self.tree.column("match",    width=440, minwidth=200, stretch=True)

        # custom scrollbars
        self._vsb = ModernScrollbar(self._tree_border, orient="vertical",
                                    theme=self._theme,
                                    command=self.tree.yview)
        self._hsb = ModernScrollbar(self._tree_border, orient="horizontal",
                                    theme=self._theme,
                                    command=self.tree.xview)
        self.tree.configure(yscrollcommand=self._vsb.set,
                             xscrollcommand=self._hsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        self._vsb.grid(row=0, column=1, sticky="ns")
        self._hsb.grid(row=1, column=0, sticky="ew")
        self._tree_border.rowconfigure(0, weight=1)
        self._tree_border.columnconfigure(0, weight=1)

        self.tree.tag_configure("all_match",
            font=self._fonts["F10B"], foreground=T["RANK1"])
        self.tree.tag_configure("partial_match",
            font=self._fonts["F10B"], foreground=T["RANK2"])
        self.tree.tag_configure("child_row", foreground=T["MUTED"])
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<Return>",   self._on_double_click)

        # footer
        self._footer_frame = tk.Frame(self._main, padx=30)
        self._footer_frame.pack(fill="x", pady=(4, 12))
        self._footer_lbl = tk.Label(
            self._footer_frame,
            text="Double-click a result to open   |   Type a keyword then press Enter to add",
            font=self._fonts["F9"],
        )
        self._footer_lbl.pack(side="left")

    # ── button factories ──────────────────────────────────────────────────────
    def _accent_btn(self, parent, text, cmd):
        T = self._theme
        F = self._fonts
        btn = tk.Label(parent, text=text, font=F["F10B"],
                       padx=22, pady=9, cursor="hand2",
                       relief="flat")
        btn.bind("<Button-1>",        lambda _: cmd())
        btn.bind("<Enter>",           lambda _: self._btn_hover(btn, True,  accent=True))
        btn.bind("<Leave>",           lambda _: self._btn_hover(btn, False, accent=True))
        self._all_accent_btns = getattr(self, "_all_accent_btns", [])
        self._all_accent_btns.append(btn)
        return btn

    def _pill_btn(self, parent, text, cmd):
        T = self._theme
        F = self._fonts
        btn = tk.Label(parent, text=text, font=F["F9"],
                       padx=14, pady=7, cursor="hand2",
                       relief="flat")
        btn.bind("<Button-1>",  lambda e: cmd() if str(btn["state"]) != "disabled" else None)
        btn.bind("<Enter>",     lambda _: self._btn_hover(btn, True))
        btn.bind("<Leave>",     lambda _: self._btn_hover(btn, False))
        self._all_ghost_btns = getattr(self, "_all_ghost_btns", [])
        self._all_ghost_btns.append(btn)
        return btn

    def _btn_hover(self, btn, entering, accent=False):
        T = self._theme
        if accent:
            btn.configure(bg=T["ACCENT_H"] if entering else T["ACCENT"])
        else:
            btn.configure(bg=T["CARD2"] if entering else T["BORDER"])

    # ── theme engine ──────────────────────────────────────────────────────────
    def _toggle_theme(self):
        self._dark  = not self._dark
        self._theme = dict(DARK if self._dark else LIGHT)
        self._apply_theme()

    def _apply_theme(self):
        T = self._theme
        F = self._fonts

        # root + sidebar
        self.configure(bg=T["BG"])
        self._sidebar.configure(bg=T["ACCENT"])

        # main frame
        self._main.configure(bg=T["BG"])

        # header
        self._hdr.configure(bg=T["BG"])
        for w in self._hdr.winfo_children():
            try: w.configure(bg=T["BG"])
            except Exception: pass
        self._dot.configure(bg=T["ACCENT"])
        self._h_title.configure(bg=T["BG"], fg=T["TEXT"])
        self._h_sub.configure(bg=T["BG"], fg=T["MUTED"])
        self._theme_btn.configure(bg=T["ACCENT_DIM"], fg=T["ACCENT"], text=T["TOGGLE"])

        # card
        self._card_border.configure(bg=T["CARD"], highlightbackground=T["BORDER"])
        self._card.configure(bg=T["CARD"])
        for fr in [self._r_kw, self._r_mode, self._r_opts,
                   self._r_types, self._r_fold, self._r_act]:
            fr.configure(bg=T["CARD"])
        for lbl in self._sec_labels:
            lbl.configure(bg=T["CARD"], fg=T["FAINT"],
                          font=tkFont.Font(family=FAM, size=8, weight="bold"))
        self._div.configure(bg=T["BORDER"])

        # keyword bar
        self._kbar_border.configure(bg=T["CARD2"], highlightbackground=T["BORDER"])
        self.keyword_bar.apply_theme(T)

        # segmented control
        self._match_seg.apply_theme(T)

        # toggle switches
        for tog, var in [
            (self._tog_case,  self.case_var),
            (self._tog_regex, self.regex_var),
            (self._tog_txt,   self.type_text),
            (self._tog_pdf,   self.type_pdf),
            (self._tog_xls,   self.type_excel),
        ]:
            tog.apply_theme(T, bg_color=T["CARD"])

        # folder row
        self.folder_display.configure(bg=T["CARD"], fg=T["MUTED"])
        self.status_label.configure(bg=T["CARD"], fg=T["MUTED"])

        # accent buttons
        for btn in getattr(self, "_all_accent_btns", []):
            btn.configure(bg=T["ACCENT"], fg="white")
        # ghost buttons
        for btn in getattr(self, "_all_ghost_btns", []):
            btn.configure(bg=T["BORDER"], fg=T["TEXT"])

        # results bar
        for w in [self._res_bar, self._legend]:
            w.configure(bg=T["BG"])
        self._res_hdr.configure(bg=T["BG"], fg=T["TEXT"])
        self.results_count.configure(bg=T["BG"], fg=T["MUTED"])
        self._dot1.configure(bg=T["RANK1"])
        self._lbl1.configure(bg=T["BG"], fg=T["MUTED"])
        self._dot2.configure(bg=T["RANK2"])
        self._lbl2.configure(bg=T["BG"], fg=T["MUTED"])

        # tree
        self._tree_wrap.configure(bg=T["BG"])
        self._tree_border.configure(bg=T["CARD"],
                                    highlightbackground=T["BORDER"])
        self._sty.configure("Flat.Treeview",
                             background=T["CARD"],
                             fieldbackground=T["CARD"],
                             foreground=T["TEXT"])
        self._sty.configure("Flat.Treeview.Heading",
                             background=T["CARD2"],
                             foreground=T["MUTED"])
        self._sty.map("Flat.Treeview",
                      background=[("selected", T["SEL"])],
                      foreground=[("selected", T["ACCENT"])])
        self.tree.tag_configure("all_match",     foreground=T["RANK1"])
        self.tree.tag_configure("partial_match", foreground=T["RANK2"])
        self.tree.tag_configure("child_row",     foreground=T["MUTED"])
        self._vsb.apply_theme(T)
        self._hsb.apply_theme(T)

        # footer
        self._footer_frame.configure(bg=T["BG"])
        self._footer_lbl.configure(bg=T["BG"], fg=T["FAINT"])

    # ── stop button state helpers ─────────────────────────────────────────────
    def _set_stop_active(self, active: bool):
        T = self._theme
        if active:
            self._stop_btn.configure(state="normal",
                                     bg=T["BORDER"], fg=T["TEXT"])
        else:
            self._stop_btn.configure(state="disabled",
                                     bg=T["CARD2"], fg=T["FAINT"])

    # ── folder management ─────────────────────────────────────────────────────
    def _add_folder(self):
        d = filedialog.askdirectory(title="Select a folder to search")
        if d and d not in self._folders:
            self._folders.append(d)
            self._refresh_folder_label()

    def _clear_folders(self):
        self._folders.clear()
        self._refresh_folder_label()

    def _refresh_folder_label(self):
        T = self._theme
        if not self._folders:
            self.folder_display.config(
                text="No folders selected", fg=T["MUTED"])
        else:
            self.folder_display.config(
                text="  |  ".join(Path(f).name for f in self._folders),
                fg=T["TEXT"])

    # ── search ────────────────────────────────────────────────────────────────
    def _build_patterns(self):
        kws = self.keyword_bar.get_keywords()
        if not kws: return []
        flags = re.IGNORECASE if self.case_var.get() else 0
        out = []
        for kw in kws:
            raw = kw if self.regex_var.get() else re.escape(kw)
            out.append(re.compile(raw, flags))
        return out

    def _start_search(self):
        if not self.keyword_bar.get_keywords():
            messagebox.showwarning("No keywords",
                "Type a keyword and press Enter to add it, then click Search.")
            return
        if not self._folders:
            messagebox.showwarning("No folder",
                "Please add at least one folder to search in.")
            return
        if not any([self.type_text.get(), self.type_pdf.get(), self.type_excel.get()]):
            messagebox.showwarning("No file types",
                "Please select at least one file type.")
            return
        try:
            patterns = self._build_patterns()
        except re.error as e:
            messagebox.showerror("Bad regex", str(e)); return

        self.tree.delete(*self.tree.get_children())
        self._item_paths.clear()
        self.results_count.config(text="")
        self._stop_flag.clear()
        self._search_btn.configure(state="disabled",
                                   bg=self._theme["FAINT"])
        self._set_stop_active(True)
        self._set_status("Searching...")

        threading.Thread(
            target=self._search_worker,
            args=(patterns, self.match_mode.get()),
            daemon=True,
        ).start()

    def _stop_search(self):
        self._stop_flag.set()
        self._set_status("Stopped.")
        self._set_stop_active(False)
        self._search_btn.configure(state="normal",
                                   bg=self._theme["ACCENT"])

    def _search_worker(self, patterns, mode):
        n = len(patterns)
        targets = []
        for folder in self._folders:
            for root, dirs, files in os.walk(folder):
                dirs[:] = [d for d in dirs if not d.startswith(".")]
                for fname in files:
                    if not fname.startswith("."):
                        targets.append(Path(root) / fname)

        pending, scanned = [], 0
        for fpath in targets:
            if self._stop_flag.is_set(): break
            ftype     = file_type(fpath)
            name_hits = sum(1 for p in patterns if p.search(fpath.name))
            if ftype is None and name_hits == 0: continue
            if ftype == "text"  and not self.type_text.get()  and name_hits == 0: continue
            if ftype == "pdf"   and not self.type_pdf.get()   and name_hits == 0: continue
            if ftype == "excel" and not self.type_excel.get() and name_hits == 0: continue

            scanned += 1
            self._set_status(f"Scanning {fpath.name}...")

            results = []
            if name_hits > 0:
                results.append(("Filename", fpath.name, name_hits))
            if ftype == "text"  and self.type_text.get():
                results += search_text_file(fpath, patterns)
            elif ftype == "pdf" and self.type_pdf.get():
                results += search_pdf_file(fpath, patterns)
            elif ftype == "excel" and self.type_excel.get():
                results += search_excel_file(fpath, patterns)
            if not results: continue

            covered = set()
            for _, txt, _ in results:
                for i, p in enumerate(patterns):
                    if p.search(txt): covered.add(i)
            for i, p in enumerate(patterns):
                if p.search(fpath.name): covered.add(i)
            coverage = len(covered) / n if n else 1.0
            pending.append((coverage, len(results), fpath, ftype or "text", results))

        pending.sort(key=lambda x: (x[0], x[1]), reverse=True)
        tf = tm = 0
        for coverage, _, fpath, ftype, results in pending:
            if self._stop_flag.is_set(): break
            tf += 1; tm += len(results)
            self.after(0, self._add_file_results, fpath, ftype, results, coverage, n)
        self.after(0, self._search_done, tf, tm, scanned)

    def _add_file_results(self, fpath, ftype, results, coverage, n_kw):
        label   = TYPE_LABEL.get(ftype, "[?]")
        abspath = str(fpath.resolve())
        tag     = "all_match" if coverage >= 1.0 else "partial_match"
        kw_part = ""
        if n_kw > 1:
            matched = round(coverage * n_kw)
            kw_part = f"  [{matched}/{n_kw} kw]"
        mc   = len(results)
        node = self.tree.insert("", "end",
            text=f"{label}  {fpath.name}",
            values=(str(fpath.parent),
                    f"{mc} match{'es' if mc != 1 else ''}{kw_part}"),
            tags=(tag,), open=True)
        self._item_paths[node] = abspath
        for loc, txt, _ in results:
            child = self.tree.insert(node, "end", text="",
                                     values=(loc, txt),
                                     tags=("child_row",))
            self._item_paths[child] = abspath

    def _search_done(self, tf, tm, scanned):
        if not self._stop_flag.is_set():
            self._set_status(f"Done  —  {scanned} files scanned")
        self.results_count.config(
            text=(f"{tm} match{'es' if tm != 1 else ''} in "
                  f"{tf} file{'s' if tf != 1 else ''}")
            if tm else "No matches found")
        self._set_stop_active(False)
        self._search_btn.configure(state="normal",
                                   bg=self._theme["ACCENT"])

    def _set_status(self, msg):
        self.status_label.config(text=msg)

    def _on_double_click(self, _=None):
        sel = self.tree.selection()
        if sel:
            path = self._item_paths.get(sel[0])
            if path: open_file(path)


if __name__ == "__main__":
    app = App()
    app.mainloop()