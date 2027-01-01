# -*- coding: utf-8 -*-
"""
Unified Visual Theme, Group Color Palettes, Segmented Tabs, Pill Controls,
3-Tier Action Buttons, Animated Determinate Progress Bar, and Semantic Log Styler
for the Multi-Language Document Workbench (100% Python stdlib Tkinter, Win/macOS DPI-aware).

Strictly pure-UI presentation helpers: zero business logic side effects.
"""
from __future__ import annotations

import re
import sys
import time
import tkinter as tk
from tkinter import ttk
from typing import Callable, Dict, List, Optional, Sequence, Tuple

IS_MAC = sys.platform == "darwin"
UI_FONT = "PingFang SC" if IS_MAC else "Microsoft YaHei UI"
MONO_FONT = "Menlo" if IS_MAC else "Consolas"

_WIN32_GLYPH_PREFIX_RE = re.compile(
    r"^(?:[▶▷🚀🔑⚙📐📂🧹🌐🔌⚡💾🔄🔍📊📋🎙📖📄✨\ufe0f]+\s*)+"
)


def _clean_btn_text(text: str) -> str:
    if IS_MAC or not text:
        return text
    cleaned = _WIN32_GLYPH_PREFIX_RE.sub("", str(text)).strip()
    return cleaned or str(text)


def ui_pt(win_pt: int) -> int:
    return int(round(win_pt * 1.25)) if IS_MAC else win_pt


def get_dpi_scale(widget: Optional[tk.Misc] = None) -> float:
    if widget is not None:
        try:
            return max(1.0, float(widget.winfo_fpixels("1i")) / 96.0)
        except Exception:
            pass
    return 1.0


# Scheme A: Sage & Warm Alabaster (鼠尾草青 · 云母暖白) unified across all 4 functional groups
GROUP_PALETTES: Dict[str, Dict[str, str]] = {
    "core": {
        "label": "核心改点与查重",
        "accent": "#3D7A68",
        "accent_hover": "#316555",
        "accent_active": "#275345",
        "accent_fg": "#2B5E4E",
        "soft_bg": "#ECF4F1",
        "soft_hover": "#DFECE7",
        "soft_border": "#B7D3C9",
        "badge_bg": "#E8F1EE",
        "badge_fg": "#2B5E4E",
    },
    "final": {
        "label": "字数与分篇定稿",
        "accent": "#3D7A68",
        "accent_hover": "#316555",
        "accent_active": "#275345",
        "accent_fg": "#2B5E4E",
        "soft_bg": "#ECF4F1",
        "soft_hover": "#DFECE7",
        "soft_border": "#B7D3C9",
        "badge_bg": "#EAEFF2",
        "badge_fg": "#3B5868",
    },
    "media": {
        "label": "影视诗歌与质检",
        "accent": "#3D7A68",
        "accent_hover": "#316555",
        "accent_active": "#275345",
        "accent_fg": "#2B5E4E",
        "soft_bg": "#ECF4F1",
        "soft_hover": "#DFECE7",
        "soft_border": "#B7D3C9",
        "badge_bg": "#EFEBF2",
        "badge_fg": "#5B4B6A",
    },
    "config": {
        "label": "全局配置",
        "accent": "#3D7A68",
        "accent_hover": "#316555",
        "accent_active": "#275345",
        "accent_fg": "#2B5E4E",
        "soft_bg": "#ECF4F1",
        "soft_hover": "#DFECE7",
        "soft_border": "#B7D3C9",
        "badge_bg": "#F3EFE8",
        "badge_fg": "#6B5339",
    },
}

TAB_TO_GROUP: Dict[str, str] = {
    "main": "core",
    "recolor": "core",
    "fa": "core",
    "dd": "core",
    "ingest": "core",
    "wc": "final",
    "fel": "final",
    "quote_check": "final",
    "typeset": "final",
    "book_update": "final",
    "hymn_rev": "media",
    "hymn_ingest": "media",
    "movie_suite": "media",
    "quality_suite": "media",
    "foreign_mix": "media",
    "settings": "config",
}


def get_group_palette(group_key: str = "core") -> Dict[str, str]:
    return GROUP_PALETTES.get(group_key, GROUP_PALETTES["core"])


def apply_workbench_ttk_styles(root: tk.Tk) -> ttk.Style:
    """Configure crisp white-card surfaces, slate workspace canvas, tables, and tabless notebooks."""
    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    elif "clam" in style.theme_names():
        style.theme_use("clam")

    scale = get_dpi_scale(root)
    default_font = (UI_FONT, ui_pt(9))
    bold_font = (UI_FONT, ui_pt(9), "bold")
    btn_font = (UI_FONT, ui_pt(10), "bold")
    tab_font = (UI_FONT, ui_pt(10), "bold")

    root.option_add("*Font", default_font)
    try:
        root.configure(bg="#F3F5F2")
    except Exception:
        pass

    # Clean white card surface inside frames & LabelFrames; warm alabaster workspace backdrop
    style.configure("TFrame", background="#ffffff")
    style.configure("Workspace.TFrame", background="#F3F5F2")
    style.configure("TPanedwindow", background="#F3F5F2")
    style.configure("Sash", sashthickness=max(5, int(round(6 * scale))))

    style.configure("TLabelframe", background="#ffffff", bordercolor="#DFE4DF")
    style.configure("TLabelframe.Label", font=bold_font, foreground="#2B5E4E", background="#ffffff")
    style.configure("Final.TLabelframe", background="#ffffff", bordercolor="#DFE4DF")
    style.configure("Final.TLabelframe.Label", font=bold_font, foreground="#3B5868", background="#ffffff")
    style.configure("Media.TLabelframe", background="#ffffff", bordercolor="#DFE4DF")
    style.configure("Media.TLabelframe.Label", font=bold_font, foreground="#5B4B6A", background="#ffffff")
    style.configure("Config.TLabelframe", background="#ffffff", bordercolor="#DFE4DF")
    style.configure("Config.TLabelframe.Label", font=bold_font, foreground="#6B5339", background="#ffffff")

    style.configure("TLabel", background="#ffffff", foreground="#1F2A26")
    style.configure("Workspace.TLabel", background="#F3F5F2", foreground="#1F2A26")
    style.configure("TCheckbutton", background="#ffffff", foreground="#1F2A26", font=default_font)
    style.configure("TRadiobutton", background="#ffffff", foreground="#1F2A26", font=default_font)

    style.configure("TButton", font=default_font, padding=(10, 4))
    style.configure("Action.TButton", font=default_font, padding=(12, 5))
    style.configure("Compact.TButton", font=default_font, padding=(9, 3))
    style.configure("Primary.TButton", font=btn_font, padding=(14, 6))
    style.configure("TNotebook", background="#F3F5F2", borderwidth=0)
    style.configure("TNotebook.Tab", font=tab_font, padding=(16, 7))

    # Tabless notebook layout used underneath SegmentedNotebookBar
    style.configure("Tabless.TNotebook", background="#ffffff", borderwidth=0, tabmargins=(0, 0, 0, 0))
    style.layout("Tabless.TNotebook.Tab", [])

    # Modern spacious Treeview tables
    row_h = max(25, int(round(26 * scale)))
    style.configure(
        "Treeview",
        font=default_font,
        rowheight=row_h,
        background="#ffffff",
        fieldbackground="#ffffff",
        foreground="#1F2A26",
        bordercolor="#DFE4DF",
    )
    style.configure(
        "Treeview.Heading",
        font=bold_font,
        padding=(8, 5),
        foreground="#33413C",
    )
    style.map(
        "Treeview",
        background=[("selected", "#ECF4F1")],
        foreground=[("selected", "#275345")],
    )
    return style


class ThemedActionButton(tk.Frame if IS_MAC else tk.Button):
    """
    Cross-platform 3-tier button (`primary`, `secondary`, `subtle`) with group color themes,
    hover/active/disabled states, and 100% compatibility with `btn.configure(state=..., text=...)`.
    """

    def __init__(
        self,
        master: tk.Misc,
        text: str = "",
        command: Optional[Callable] = None,
        variant: str = "primary",
        group_key: str = "core",
        padx: int = 16,
        pady: int = 6,
        font: Optional[Tuple] = None,
        state: str = tk.NORMAL,
        **kwargs,
    ):
        text = _clean_btn_text(text)
        pal = get_group_palette(group_key)
        self._variant = variant
        if variant == "primary":
            self._bg_normal = pal["accent"]
            self._bg_hover = pal["accent_hover"]
            self._bg_active = pal["accent_active"]
            self._fg_normal = "#ffffff"
            self._border_normal = pal["accent"]
            self._border_hover = pal["accent_hover"]
            default_font = (UI_FONT, ui_pt(10), "bold")
        elif variant == "secondary":
            self._bg_normal = pal["soft_bg"]
            self._bg_hover = pal["soft_hover"]
            self._bg_active = pal["badge_bg"]
            self._fg_normal = pal["accent_fg"]
            self._border_normal = pal["soft_border"]
            self._border_hover = pal["accent"]
            default_font = (UI_FONT, ui_pt(9), "bold")
        elif variant == "success_outline":
            self._bg_normal = "#ecfdf5"
            self._bg_hover = "#d1fae5"
            self._bg_active = "#a7f3d0"
            self._fg_normal = "#047857"
            self._border_normal = "#6ee7b7"
            self._border_hover = "#059669"
            default_font = (UI_FONT, ui_pt(9), "bold")
        else:  # subtle
            self._bg_normal = "#f8fafc"
            self._bg_hover = "#fee2e2"
            self._bg_active = "#fecaca"
            self._fg_normal = "#475569"
            self._border_normal = "#cbd5e1"
            self._border_hover = "#fca5a5"
            default_font = (UI_FONT, ui_pt(9))

        self._fg_hover = "#b91c1c" if variant == "subtle" else self._fg_normal
        self._bg_disabled = "#cbd5e1" if variant == "primary" else "#f1f5f9"
        self._fg_disabled = "#f8fafc" if variant == "primary" else "#94a3b8"
        self._border_disabled = "#cbd5e1"
        use_font = font or default_font
        self._hovered = False

        if IS_MAC:
            self._command = command
            self._btn_state = tk.DISABLED if str(state).lower() == "disabled" else tk.NORMAL
            super().__init__(
                master,
                bg=self._bg_disabled if self._btn_state == tk.DISABLED else self._bg_normal,
                highlightthickness=1,
                highlightbackground=self._border_disabled if self._btn_state == tk.DISABLED else self._border_normal,
                cursor="arrow" if self._btn_state == tk.DISABLED else "pointinghand",
            )
            self._lbl = tk.Label(
                self,
                text=text,
                font=use_font,
                bg=self["bg"],
                fg=self._fg_disabled if self._btn_state == tk.DISABLED else self._fg_normal,
                padx=padx,
                pady=pady,
            )
            self._lbl.pack(fill=tk.BOTH, expand=True)
            for w in (self, self._lbl):
                w.bind("<Enter>", self._mac_enter, add="+")
                w.bind("<Leave>", self._mac_leave, add="+")
                w.bind("<ButtonRelease-1>", self._mac_click, add="+")
        else:
            is_dis = str(state).lower() == "disabled"
            super().__init__(
                master,
                text=text,
                command=command,
                font=use_font,
                bg=self._bg_disabled if is_dis else self._bg_normal,
                fg=self._fg_normal,
                activebackground=self._bg_active,
                activeforeground=self._fg_hover,
                disabledforeground=self._fg_disabled,
                relief=tk.FLAT,
                bd=0,
                padx=padx,
                pady=pady,
                cursor="arrow" if is_dis else "hand2",
                highlightthickness=1,
                highlightbackground=self._border_disabled if is_dis else self._border_normal,
                highlightcolor=self._border_hover,
                state=state,
                **kwargs,
            )
            self.bind("<Enter>", self._win_enter, add="+")
            self.bind("<Leave>", self._win_leave, add="+")

    def set_group_theme(self, group_key: str) -> None:
        text = _clean_btn_text(text)
        pal = get_group_palette(group_key)
        if self._variant == "primary":
            self._bg_normal = pal["accent"]
            self._bg_hover = pal["accent_hover"]
            self._bg_active = pal["accent_active"]
            self._border_normal = pal["accent"]
            self._border_hover = pal["accent_hover"]
        elif self._variant == "secondary":
            self._bg_normal = pal["soft_bg"]
            self._bg_hover = pal["soft_hover"]
            self._bg_active = pal["badge_bg"]
            self._fg_normal = pal["accent_fg"]
            self._fg_hover = pal["accent_fg"]
            self._border_normal = pal["soft_border"]
            self._border_hover = pal["accent"]
        self._sync_visual()

    def _is_disabled(self) -> bool:
        if IS_MAC:
            return self._btn_state == tk.DISABLED
        try:
            return str(self.cget("state")).lower() == "disabled"
        except Exception:
            return False

    def _sync_visual(self) -> None:
        dis = self._is_disabled()
        bg = self._bg_disabled if dis else (self._bg_hover if self._hovered else self._bg_normal)
        fg = self._fg_disabled if dis else (self._fg_hover if self._hovered else self._fg_normal)
        bd = self._border_disabled if dis else (self._border_hover if self._hovered else self._border_normal)
        if IS_MAC:
            super().configure(bg=bg, highlightbackground=bd, cursor="arrow" if dis else "pointinghand")
            self._lbl.configure(bg=bg, fg=fg)
        else:
            super().configure(
                bg=bg,
                fg=fg,
                activebackground=self._bg_active,
                highlightbackground=bd,
                cursor="arrow" if dis else "hand2",
            )

    def _win_enter(self, _e=None):
        self._hovered = True
        if not self._is_disabled():
            self._sync_visual()

    def _win_leave(self, _e=None):
        self._hovered = False
        if not self._is_disabled():
            self._sync_visual()

    def _mac_enter(self, _e=None):
        self._hovered = True
        self._sync_visual()

    def _mac_leave(self, _e=None):
        self._hovered = False
        self._sync_visual()

    def _mac_click(self, _e=None):
        if not self._is_disabled() and callable(self._command):
            self._command()

    def configure(self, cnf=None, **kw):
        if IS_MAC:
            merged = dict(cnf or {}, **kw)
            if "state" in merged:
                st = merged.pop("state")
                self._btn_state = tk.DISABLED if str(st).lower() == "disabled" else tk.NORMAL
            if "command" in merged:
                self._command = merged.pop("command")
            if "text" in merged:
                self._lbl.configure(text=merged.pop("text"))
            res = super().configure(**merged) if merged else None
            self._sync_visual()
            return res
        res = super().configure(cnf, **kw)
        if (isinstance(cnf, dict) and ("state" in cnf or "text" in cnf)) or ("state" in kw or "text" in kw):
            self._sync_visual()
        return res

    config = configure

    def __setitem__(self, key: str, value):
        self.configure(**{key: value})


def make_primary_button(
    parent: tk.Misc,
    text: str,
    command: Optional[Callable] = None,
    group_key: str = "core",
    padx: int = 18,
    pady: int = 7,
    state: str = tk.NORMAL,
    **kwargs,
) -> ThemedActionButton:
    return ThemedActionButton(
        parent, text=text, command=command, variant="primary", group_key=group_key, padx=padx, pady=pady, state=state, **kwargs
    )


def make_secondary_button(
    parent: tk.Misc,
    text: str,
    command: Optional[Callable] = None,
    group_key: str = "core",
    padx: int = 12,
    pady: int = 5,
    state: str = tk.NORMAL,
    **kwargs,
) -> ThemedActionButton:
    return ThemedActionButton(
        parent, text=text, command=command, variant="secondary", group_key=group_key, padx=padx, pady=pady, state=state, **kwargs
    )


def make_subtle_button(
    parent: tk.Misc,
    text: str,
    command: Optional[Callable] = None,
    padx: int = 10,
    pady: int = 4,
    state: str = tk.NORMAL,
    **kwargs,
) -> ThemedActionButton:
    return ThemedActionButton(
        parent, text=text, command=command, variant="subtle", group_key="core", padx=padx, pady=pady, state=state, **kwargs
    )


class SegmentedNotebookBar(tk.Frame):
    """
    High-contrast segmented pill bar bound 1-to-1 to an underlying `ttk.Notebook`.
    Preserves `notebook.select()`, `notebook.index(...)`, and `<<NotebookTabChanged>>` 100% intact.
    """

    def __init__(
        self,
        parent: tk.Misc,
        notebook: ttk.Notebook,
        group_key: str = "core",
        labels: Optional[Sequence[str]] = None,
    ):
        super().__init__(
            parent,
            bg="#e2e8f0",
            highlightbackground="#cbd5e1",
            highlightthickness=1,
            padx=3,
            pady=3,
        )
        self.notebook = notebook
        self.pal = get_group_palette(group_key)
        self._items: List[Dict[str, tk.Widget]] = []

        try:
            self.notebook.configure(style="Tabless.TNotebook")
        except Exception:
            pass

        tab_ids = list(self.notebook.tabs())
        resolved_labels: List[str] = []
        for idx, tid in enumerate(tab_ids):
            if labels and idx < len(labels):
                resolved_labels.append(str(labels[idx]).strip())
            else:
                resolved_labels.append(str(self.notebook.tab(tid, "text")).strip())

        for idx, txt in enumerate(resolved_labels):
            self.columnconfigure(idx, weight=1, uniform="seg_nb")
            card = tk.Frame(self, bg="#e2e8f0", cursor="hand2")
            card.grid(row=0, column=idx, sticky=tk.NSEW, padx=2)

            lbl = tk.Label(
                card,
                text=txt,
                font=(UI_FONT, ui_pt(9), "bold"),
                bg="#e2e8f0",
                fg="#475569",
                padx=12,
                pady=6,
                cursor="hand2",
            )
            lbl.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

            ind = tk.Frame(card, bg="#e2e8f0", height=3)
            ind.pack(side=tk.BOTTOM, fill=tk.X)

            self._items.append({"card": card, "lbl": lbl, "ind": ind})

            for w in (card, lbl, ind):
                w.bind("<Button-1>", lambda _e, i=idx: self._select_index(i))
            card.bind("<Enter>", lambda _e, i=idx: self._on_hover(i, True))
            card.bind("<Leave>", lambda _e, i=idx: self._on_hover(i, False))

        self.notebook.bind("<<NotebookTabChanged>>", self._sync_from_notebook, add="+")
        self._sync_from_notebook()

    def _current_index(self) -> int:
        try:
            return int(self.notebook.index(self.notebook.select()))
        except Exception:
            return 0

    def _select_index(self, idx: int) -> None:
        try:
            self.notebook.select(idx)
        except Exception:
            pass
        self._sync_from_notebook()

    def _on_hover(self, idx: int, entering: bool) -> None:
        if idx == self._current_index() or idx >= len(self._items):
            return
        it = self._items[idx]
        bg = "#f1f5f9" if entering else "#e2e8f0"
        fg = "#0f172a" if entering else "#475569"
        it["card"].configure(bg=bg)
        it["lbl"].configure(bg=bg, fg=fg)
        it["ind"].configure(bg=self.pal["soft_border"] if entering else "#e2e8f0")

    def _sync_from_notebook(self, _event=None) -> None:
        cur = self._current_index()
        for i, it in enumerate(self._items):
            is_act = i == cur
            bg = "#ffffff" if is_act else "#e2e8f0"
            fg = self.pal["accent_fg"] if is_act else "#475569"
            ind_c = self.pal["accent"] if is_act else "#e2e8f0"
            it["card"].configure(bg=bg)
            it["lbl"].configure(
                bg=bg,
                fg=fg,
                font=(UI_FONT, ui_pt(9), "bold" if is_act else "normal"),
            )
            it["ind"].configure(bg=ind_c)


class ThemedProgressBar(tk.Frame):
    """
    Instant-response DPI-scaled determinate progress bar with live animated activity shimmer,
    auto-completion green state, and optional automatic `pct_timer_var` (`65%  |  ⏱ 00:08`) sync.
    100% drop-in replacement for `ttk.Progressbar(parent, variable=..., maximum=100.0)`.
    """

    def __init__(
        self,
        parent: tk.Misc,
        variable: Optional[tk.DoubleVar] = None,
        maximum: float = 100.0,
        group_key: str = "core",
        pct_timer_var: Optional[tk.StringVar] = None,
        auto_timer: bool = False,
        height: int = 12,
        **kwargs,
    ):
        scale = get_dpi_scale(parent)
        bar_h = max(10, int(round(height * scale)))
        super().__init__(parent, bg="#ffffff")
        self._maximum = max(1.0, float(maximum))
        self._variable = variable if variable is not None else tk.DoubleVar(value=0.0)
        self._pal = get_group_palette(group_key)
        self._pct_timer_var = pct_timer_var
        self._auto_timer = bool(auto_timer and pct_timer_var is not None)
        self._start_ts: float = 0.0
        self._shimmer_phase: int = 0
        self._tick_after_id: Optional[str] = None

        self.canvas = tk.Canvas(
            self,
            height=bar_h,
            bg="#e2e8f0",
            highlightthickness=1,
            highlightbackground="#cbd5e1",
            bd=0,
        )
        self.canvas.pack(fill=tk.X, expand=True)

        self._trace_id: Optional[str] = None
        try:
            self._trace_id = self._variable.trace_add("write", self._on_var_changed)
        except Exception:
            pass
        self.canvas.bind("<Configure>", lambda _e: self._redraw(), add="+")
        self.bind("<Destroy>", self._on_destroy, add="+")
        self._on_var_changed()

    def _get_pct(self) -> float:
        try:
            raw = float(self._variable.get())
        except Exception:
            raw = 0.0
        return max(0.0, min(100.0, (raw / self._maximum) * 100.0))

    def _format_timer(self, pct: float) -> str:
        p_int = int(round(pct))
        if p_int <= 0 and self._start_ts <= 0.0:
            return "0%"
        elapsed = max(0, int(time.perf_counter() - self._start_ts)) if self._start_ts > 0.0 else 0
        mm, ss = divmod(elapsed, 60)
        done_mark = " ✓" if p_int >= 100 else ""
        return f"{p_int}%  |  ⏱ {mm:02d}:{ss:02d}{done_mark}"

    def _on_var_changed(self, *_args) -> None:
        if not self.winfo_exists():
            return
        pct = self._get_pct()
        if pct <= 0.0:
            self._start_ts = 0.0
            self._cancel_tick()
            if self._auto_timer and self._pct_timer_var is not None:
                self._pct_timer_var.set("0%")
        elif pct >= 100.0:
            if self._start_ts <= 0.0:
                self._start_ts = time.perf_counter()
            self._cancel_tick()
            if self._auto_timer and self._pct_timer_var is not None:
                self._pct_timer_var.set(self._format_timer(100.0))
        else:
            if self._start_ts <= 0.0:
                self._start_ts = time.perf_counter()
            if self._auto_timer and self._pct_timer_var is not None:
                self._pct_timer_var.set(self._format_timer(pct))
            self._ensure_tick()
        self._redraw()

    def _ensure_tick(self) -> None:
        if self._tick_after_id is None and self.winfo_exists():
            self._tick_after_id = self.after(260, self._on_tick)

    def _cancel_tick(self) -> None:
        if self._tick_after_id is not None:
            try:
                self.after_cancel(self._tick_after_id)
            except Exception:
                pass
            self._tick_after_id = None

    def _on_tick(self) -> None:
        self._tick_after_id = None
        if not self.winfo_exists():
            return
        pct = self._get_pct()
        if 0.0 < pct < 100.0:
            self._shimmer_phase = (self._shimmer_phase + 8) % 32
            if self._auto_timer and self._pct_timer_var is not None:
                self._pct_timer_var.set(self._format_timer(pct))
            self._redraw()
            self._tick_after_id = self.after(260, self._on_tick)

    def _redraw(self) -> None:
        if not self.canvas.winfo_exists():
            return
        w = max(2, int(self.canvas.winfo_width()))
        h = max(4, int(self.canvas.winfo_height()))
        self.canvas.delete("all")

        pct = self._get_pct()
        if pct <= 0.0:
            return
        fill_w = max(4, int(round((pct / 100.0) * w)))
        fill_c = "#16a34a" if pct >= 100.0 else self._pal["accent"]
        self.canvas.create_rectangle(0, 0, fill_w, h, fill=fill_c, outline="")

        # Smooth solid highlight band while actively running (0 < pct < 100), avoiding GDI stipple grain
        if 0.0 < pct < 100.0 and fill_w > 24:
            band_c = self._pal["soft_border"]
            top_h = max(2, h // 4)
            self.canvas.create_rectangle(0, 0, fill_w, top_h, fill=band_c, outline="")
            pulse_w = min(44, max(16, fill_w // 5))
            px0 = int(((self._shimmer_phase / 32.0) * (fill_w + pulse_w)) - pulse_w)
            px1 = min(fill_w, px0 + pulse_w)
            px0 = max(0, px0)
            if px1 > px0 + 2:
                self.canvas.create_rectangle(px0, 0, px1, top_h + 1, fill="#ffffff", outline="")

    def _on_destroy(self, _e=None) -> None:
        self._cancel_tick()


def style_semantic_log_widget(tw: tk.Text) -> tk.Text:
    """Apply clean borders, soft slate background, and rich semantic tags to any `tk.Text` / `ScrolledText`."""
    try:
        tw.configure(
            bg="#f8fafc",
            fg="#0f172a",
            relief=tk.SOLID,
            borderwidth=1,
            highlightthickness=1,
            highlightbackground="#cbd5e1",
            highlightcolor="#60a5fa",
            padx=8,
            pady=5,
            font=(UI_FONT, ui_pt(9)),
        )
    except Exception:
        pass
    tw.tag_configure("header", foreground="#1d4ed8", font=(UI_FONT, ui_pt(9), "bold"))
    tw.tag_configure("ok", foreground="#15803d", font=(UI_FONT, ui_pt(9), "bold"))
    tw.tag_configure("warn", foreground="#b45309", font=(UI_FONT, ui_pt(9), "bold"))
    tw.tag_configure("err", foreground="#b91c1c", font=(UI_FONT, ui_pt(9), "bold"))
    tw.tag_configure("info", foreground="#0369a1")
    tw.tag_configure("dim", foreground="#475569")
    return tw


def classify_log_line_tag(line: str) -> str:
    """Classify a log line into semantic highlight tag (`ok`, `warn`, `err`, `header`, `info`, `dim`, or `""`)."""
    s = (line or "").strip()
    if not s:
        return ""
    if any(k in s for k in ("❌", "失败", "报错", "异常", "ERROR", "Traceback")):
        if "0 处异常" not in s and "无异常" not in s:
            return "err"
    if any(k in s for k in ("⚠️", "警告", "预警", "跳过", "不一致", "未找到", "受限")):
        return "warn"
    if any(k in s for k in ("✅", "🎉", "全部通过", "已完成", "完成！")):
        return "ok"
    if s.startswith(("===", "───", "🚀", "▶", "📋", "🎙️", "📖", "⚡", "🔍")):
        return "header"
    if s.startswith(("📥", "📂", "📚", "📄", "🔑", "🔄")):
        return "info"
    if s.startswith(("提示：", "💡", "•", "ℹ️")):
        return "dim"
    return ""


def append_semantic_log(tw: tk.Text, msg: str) -> None:
    """Insert potentially multi-line text into `tw` with automatic semantic line coloring."""
    was_disabled = str(tw.cget("state")).lower() == "disabled"
    if was_disabled:
        tw.configure(state=tk.NORMAL)
    lines = (msg or "").splitlines() or [""]
    for ln in lines:
        tag = classify_log_line_tag(ln)
        if tag:
            tw.insert(tk.END, ln + "\n", tag)
        else:
            tw.insert(tk.END, ln + "\n")
    tw.see(tk.END)
    if was_disabled:
        tw.configure(state=tk.DISABLED)


def make_themed_drop_banner(
    parent: tk.Misc,
    text: str,
    on_click: Optional[Callable] = None,
    group_key: str = "core",
) -> tk.Frame:
    """Unified interactive drag-and-drop banner with group-themed soft surface and hover highlight."""
    pal = get_group_palette(group_key)
    bg_idle = pal["soft_bg"]
    bg_hov = pal["soft_hover"]
    bd_idle = pal["soft_border"]
    bd_hov = pal["accent"]
    fg_c = pal["accent_fg"]

    box = tk.Frame(
        parent,
        bg=bg_idle,
        highlightbackground=bd_idle,
        highlightthickness=1,
        padx=12,
        pady=7,
        cursor="hand2" if callable(on_click) else "arrow",
    )
    lbl = tk.Label(
        box,
        text=text,
        bg=bg_idle,
        fg=fg_c,
        font=(UI_FONT, ui_pt(9), "bold"),
        anchor=tk.W,
        justify=tk.LEFT,
        cursor="hand2" if callable(on_click) else "arrow",
    )
    lbl.pack(fill=tk.X)
    if callable(on_click):
        box.bind("<Button-1>", lambda _e: on_click())
        lbl.bind("<Button-1>", lambda _e: on_click())
        box.bind(
            "<Enter>",
            lambda _e: (box.configure(bg=bg_hov, highlightbackground=bd_hov), lbl.configure(bg=bg_hov)),
        )
        box.bind(
            "<Leave>",
            lambda _e: (box.configure(bg=bg_idle, highlightbackground=bd_idle), lbl.configure(bg=bg_idle)),
        )
    return box
