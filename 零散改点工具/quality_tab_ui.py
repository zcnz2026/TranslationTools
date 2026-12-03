"""
Modular GUI Tab for Quality Inspection & Complex-Script Word Performance Optimization:
  - Sub-tab 1: 术语/俗语/经文一致性巡检（单篇 & 跨篇 + 红蓝字 + 高频词 + 词形容错 + 俗语/圣经库）
  - Sub-tab 2: 复杂语种 Word 防卡顿优化（MY/HI/NE/KM 合并同格式 w:r + 去 proofErr/rsid + 固定列宽 + 长表拆分）
"""

from __future__ import annotations

from pathlib import Path
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Callable, List, Optional, Sequence

from ai_client import ApiKeyPool
from consistency_checker import run_consistency_check
from docx_perf_optimizer import optimize_docx_batch
from lang_registry import (
    AUTO_COMBO_LABEL,
    DEFAULT_LANGUAGES,
    get_combo_values,
    get_prioritized_combo_values,
    resolve_combo_to_code,
)
from security_utils import open_path_in_os
import win_dnd

_UI_FONT = "PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI"
_MONO_FONT = "Menlo" if sys.platform == "darwin" else "Consolas"
_PT_9 = 12 if sys.platform == "darwin" else 9


def _make_drop_banner(parent: tk.Misc, text: str, on_click: Callable[[], None]) -> tk.Frame:
    zone = tk.Frame(
        parent,
        bg="#eff6ff",
        highlightbackground="#93c5fd",
        highlightthickness=1,
        padx=12,
        pady=6,
        cursor="hand2",
    )
    lbl = tk.Label(
        zone,
        text=text,
        font=(_UI_FONT, _PT_9, "bold"),
        fg="#1d4ed8",
        bg="#eff6ff",
        anchor=tk.W,
        cursor="hand2",
    )
    lbl.pack(fill=tk.X)
    zone.bind("<Button-1>", lambda _e: on_click())
    lbl.bind("<Button-1>", lambda _e: on_click())
    zone.bind("<Enter>", lambda _e: (zone.configure(bg="#dbeafe"), lbl.configure(bg="#dbeafe")))
    zone.bind("<Leave>", lambda _e: (zone.configure(bg="#eff6ff"), lbl.configure(bg="#eff6ff")))
    return zone


def _bind_drop_target(dnd_obj: Any, widget: Optional[tk.Misc], callback: Callable[[List[Path]], None]) -> None:
    """Safely register a drop target via `win_dnd.register_drop_target` or `dnd_obj.register_target`."""
    if widget is None:
        return
    mod_fn = getattr(win_dnd, "register_drop_target", None)
    if callable(mod_fn):
        try:
            mod_fn(dnd_obj, widget, callback)
            return
        except Exception:
            pass
    if dnd_obj is None:
        return
    for attr in ("register_drop_target", "register_target"):
        fn = getattr(dnd_obj, attr, None)
        if callable(fn):
            try:
                fn(widget, callback)
                return
            except Exception:
                pass


class QualitySuiteTabPanel:
    """
    Self-contained Quality QA & Performance Optimization panel mounted inside `app_gui.ScatteredRevisionApp`.
    Exposes `reset_state()`, `export_settings_dict()`, `register_dnd_targets()`, and `handle_fallback_drop()`.
    """

    def __init__(self, app: Any, parent: ttk.Frame):
        self.app = app
        self.parent = parent
        self._running = False
        self._last_out_dir = ""
        self._subtab_needs_autoclear: set[int] = set()
        self._last_sub_idx = 0

        cfg = getattr(app, "settings", {}) or {}

        # Sub-tab 1 (Consistency QA) persistent options
        self.qa_lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.qa_min_freq_var = tk.StringVar(value=str(cfg.get("qa_min_freq", "3")))
        self.qa_enable_ai_var = tk.BooleanVar(value=bool(cfg.get("qa_enable_ai", False)))
        self.qa_idiom_db_var = tk.StringVar(value="")
        self.qa_bible_db_var = tk.StringVar(value="")
        self.qa_out_dir_var = tk.StringVar(value="")

        # Sub-tab 2 (Word Perf Optimizer) persistent options
        self.perf_out_dir_var = tk.StringVar(value="")
        self.perf_merge_runs_var = tk.BooleanVar(value=bool(cfg.get("perf_merge_runs", True)))
        self.perf_strip_proof_var = tk.BooleanVar(value=bool(cfg.get("perf_strip_proof_rsid", True)))
        self.perf_fixed_layout_var = tk.BooleanVar(value=bool(cfg.get("perf_fixed_layout", True)))
        self.perf_split_tables_var = tk.BooleanVar(value=bool(cfg.get("perf_split_long_tables", False)))
        self.perf_max_rows_var = tk.StringVar(value=str(cfg.get("perf_max_table_rows", "40")))

        # Shared status & progress
        self.progress_var = tk.DoubleVar(value=0.0)
        self.stage_var = tk.StringVar(value="状态：就绪（支持直接拖入单篇/多篇 .docx 文档或文件夹）")

        self._build_ui()
        self._refresh_lang_combo()

        app_dnd = getattr(self.app, "dnd", None)
        if app_dnd is not None:
            self.register_dnd_targets(app_dnd)

    def _ui_root(self) -> tk.Misc:
        r = getattr(self.app, "root", None)
        return r if r is not None else self.parent

    def _get_languages_list(self) -> List[dict]:
        langs = getattr(self.app, "languages", None)
        return list(langs) if langs else list(DEFAULT_LANGUAGES)

    def _refresh_lang_combo(self) -> None:
        langs = self._get_languages_list()
        rec = getattr(self.app, "recent_langs", None)
        fav = getattr(self.app, "favorite_langs", None)
        try:
            vals = get_prioritized_combo_values(langs, recent_codes=rec, favorite_codes=fav)
        except Exception:
            vals = [AUTO_COMBO_LABEL] + get_combo_values(langs)
        if hasattr(self, "qa_lang_cb"):
            self.qa_lang_cb.configure(values=vals)
        if not self.qa_lang_var.get().strip():
            self.qa_lang_var.set(AUTO_COMBO_LABEL)

    def export_settings_dict(self) -> dict:
        return {
            "qa_min_freq": self.qa_min_freq_var.get().strip() or "3",
            "qa_enable_ai": bool(self.qa_enable_ai_var.get()),
            "perf_merge_runs": bool(self.perf_merge_runs_var.get()),
            "perf_strip_proof_rsid": bool(self.perf_strip_proof_var.get()),
            "perf_fixed_layout": bool(self.perf_fixed_layout_var.get()),
            "perf_split_long_tables": bool(self.perf_split_tables_var.get()),
            "perf_max_table_rows": self.perf_max_rows_var.get().strip() or "40",
        }

    def _save_app_settings(self) -> None:
        fn = getattr(self.app, "_save_settings", None)
        if callable(fn):
            try:
                fn()
            except Exception:
                pass

    def reset_state(self) -> None:
        """Clear all previous task inputs, outputs, progress, and logs (called on tab auto-clear)."""
        if self._running:
            return
        self._last_out_dir = ""
        self.qa_lang_var.set(AUTO_COMBO_LABEL)
        self.qa_idiom_db_var.set("")
        self.qa_bible_db_var.set("")
        self.qa_out_dir_var.set("")
        self.perf_out_dir_var.set("")
        if hasattr(self, "qa_inputs_txt"):
            self.qa_inputs_txt.delete("1.0", tk.END)
        if hasattr(self, "qa_custom_terms_txt"):
            self.qa_custom_terms_txt.delete("1.0", tk.END)
        if hasattr(self, "perf_inputs_txt"):
            self.perf_inputs_txt.delete("1.0", tk.END)
        self._subtab_needs_autoclear.clear()
        self.progress_var.set(0.0)
        self.stage_var.set("状态：就绪（上次任务记录已自动清空，请拖入新文档或文件夹）")
        if hasattr(self, "log_box"):
            self.log_box.configure(state=tk.NORMAL)
            self.log_box.delete("1.0", tk.END)
            self.log_box.configure(state=tk.DISABLED)

    def on_parent_tab_switched(self) -> None:
        if self._running or not self._subtab_needs_autoclear:
            return
        self.reset_state()

    def _consume_autoclear(self, sub_idx: int) -> None:
        if not self._running and sub_idx in self._subtab_needs_autoclear:
            self.reset_state()

    def _on_subtab_switched(self, _event: Any = None) -> None:
        try:
            cur = int(self.sub_nb.index(self.sub_nb.select()))
        except Exception:
            return
        prev = self._last_sub_idx
        self._last_sub_idx = cur
        if not self._running:
            if (prev != cur and prev in self._subtab_needs_autoclear) or (cur in self._subtab_needs_autoclear):
                self.reset_state()

    # ---------------- UI Construction ----------------

    def _build_ui(self) -> None:
        pw = ttk.Panedwindow(self.parent, orient=tk.VERTICAL)
        pw.pack(fill=tk.BOTH, expand=True)

        top_box = ttk.Frame(pw)
        bot_box = ttk.Frame(pw)
        pw.add(top_box, weight=3)
        pw.add(bot_box, weight=2)

        self.sub_nb = ttk.Notebook(top_box)
        self.sub_nb.pack(fill=tk.BOTH, expand=True)

        tab_qa = ttk.Frame(self.sub_nb, padding=8)
        tab_perf = ttk.Frame(self.sub_nb, padding=8)
        self.sub_nb.add(tab_qa, text="  术语/俗语/经文一致性巡检  ")
        self.sub_nb.add(tab_perf, text="  复杂语种 Word 防卡顿优化  ")
        self.sub_nb.bind("<<NotebookTabChanged>>", self._on_subtab_switched)

        self._build_qa_tab(tab_qa)
        self._build_perf_tab(tab_perf)

        # Bottom Progress + Log Panel
        prog_row = ttk.Frame(bot_box)
        prog_row.pack(fill=tk.X, pady=(6, 4))
        ttk.Label(prog_row, textvariable=self.stage_var, foreground="#334155").pack(side=tk.LEFT)
        ttk.Button(prog_row, text="清空", width=6, command=self.reset_state).pack(side=tk.RIGHT, padx=(6, 0))
        self.open_out_btn = ttk.Button(prog_row, text="📂 打开输出目录", command=self._open_last_output)
        self.open_out_btn.pack(side=tk.RIGHT)

        ttk.Progressbar(bot_box, variable=self.progress_var, maximum=100.0).pack(fill=tk.X, pady=(0, 4))

        self.log_box = scrolledtext.ScrolledText(
            bot_box,
            height=8,
            font=(_MONO_FONT, _PT_9),
            wrap=tk.WORD,
            state=tk.DISABLED,
        )
        self.log_box.pack(fill=tk.BOTH, expand=True)

    def _build_qa_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)

        self.drop_banner_qa = _make_drop_banner(
            parent,
            "📥 支持将「三语 .docx 文档 / 卷册文件夹 / 《俗语库》/ 《圣经库》/ 输出目录」直接拖入对应栏位",
            self._add_qa_files,
        )
        self.drop_banner_qa.grid(row=0, column=0, columnspan=3, sticky=tk.EW, pady=(0, 6))

        # Row 1-2: Input docs/folders
        self.lbl_qa_inputs = ttk.Label(parent, text="待巡检文档/目录\n（支持单篇或多篇）：")
        self.lbl_qa_inputs.grid(row=1, column=0, sticky=tk.NW, pady=3)
        self.qa_inputs_txt = scrolledtext.ScrolledText(parent, height=3, font=(_MONO_FONT, _PT_9))
        self.qa_inputs_txt.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        b_inp = ttk.Frame(parent)
        b_inp.grid(row=1, column=2, sticky=tk.NW, pady=3)
        ttk.Button(b_inp, text="选文件(多选)", width=11, command=self._add_qa_files).pack(fill=tk.X, pady=(0, 3))
        ttk.Button(b_inp, text="选文件夹", width=11, command=self._add_qa_dir).pack(fill=tk.X)

        # Row 2: Target language + Min freq
        opt_row = ttk.Frame(parent)
        opt_row.grid(row=2, column=0, columnspan=3, sticky=tk.EW, pady=3)
        ttk.Label(opt_row, text="目标语种：").pack(side=tk.LEFT)
        self.qa_lang_cb = ttk.Combobox(opt_row, textvariable=self.qa_lang_var, width=28, state="readonly")
        self.qa_lang_cb.pack(side=tk.LEFT, padx=(4, 16))
        ttk.Label(opt_row, text="高频词最小频次阈值：").pack(side=tk.LEFT)
        ttk.Spinbox(opt_row, from_=2, to=50, width=5, textvariable=self.qa_min_freq_var).pack(side=tk.LEFT, padx=(4, 16))
        ttk.Checkbutton(
            opt_row,
            text="启用 AI 辅助聚类核验（使用顶部 API Key）",
            variable=self.qa_enable_ai_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT)

        # Row 3: Idiom DB
        self.lbl_idiom = ttk.Label(parent, text="可选《俗语库》(.xlsx/.docx)：")
        self.lbl_idiom.grid(row=3, column=0, sticky=tk.W, pady=2)
        self.ent_idiom = ttk.Entry(parent, textvariable=self.qa_idiom_db_var)
        self.ent_idiom.grid(row=3, column=1, sticky=tk.EW, padx=4, pady=2)
        ttk.Button(
            parent,
            text="选择文件",
            width=11,
            command=lambda: self._pick_single_file(
                self.qa_idiom_db_var, [("Excel / Word", "*.xlsx *.csv *.docx")], 0
            ),
        ).grid(row=3, column=2, sticky=tk.W)

        # Row 4: Bible DB
        self.lbl_bible = ttk.Label(parent, text="可选《圣经库》(.xlsx/.docx)：")
        self.lbl_bible.grid(row=4, column=0, sticky=tk.W, pady=2)
        self.ent_bible = ttk.Entry(parent, textvariable=self.qa_bible_db_var)
        self.ent_bible.grid(row=4, column=1, sticky=tk.EW, padx=4, pady=2)
        ttk.Button(
            parent,
            text="选择文件",
            width=11,
            command=lambda: self._pick_single_file(
                self.qa_bible_db_var, [("Excel / Word", "*.xlsx *.csv *.docx")], 0
            ),
        ).grid(row=4, column=2, sticky=tk.W)

        # Row 5: Custom terms
        self.lbl_custom = ttk.Label(parent, text="自定义必检词表\n（换行/逗号分隔或拖入）：")
        self.lbl_custom.grid(row=5, column=0, sticky=tk.NW, pady=2)
        self.qa_custom_terms_txt = scrolledtext.ScrolledText(parent, height=2, font=(_MONO_FONT, _PT_9))
        self.qa_custom_terms_txt.grid(row=5, column=1, sticky=tk.EW, padx=4, pady=2)
        ttk.Button(parent, text="导入词表", width=11, command=self._import_custom_terms_file).grid(
            row=5, column=2, sticky=tk.NW, pady=2
        )

        # Row 6: Output dir
        self.lbl_qa_out = ttk.Label(parent, text="报告输出目录（可选）：")
        self.lbl_qa_out.grid(row=6, column=0, sticky=tk.W, pady=2)
        self.ent_qa_out = ttk.Entry(parent, textvariable=self.qa_out_dir_var)
        self.ent_qa_out.grid(row=6, column=1, sticky=tk.EW, padx=4, pady=2)
        ttk.Button(parent, text="选择目录", width=11, command=lambda: self._pick_dir(self.qa_out_dir_var, 0)).grid(
            row=6, column=2, sticky=tk.W
        )

        # Row 7: Run button
        act_row = ttk.Frame(parent)
        act_row.grid(row=7, column=0, columnspan=3, sticky=tk.EW, pady=(8, 0))
        self.btn_qa_run = ttk.Button(
            act_row,
            text="🚀 开始一致性巡检（生成 一致性巡检报告.xlsx + .docx）",
            command=self._run_consistency_qa,
        )
        self.btn_qa_run.pack(side=tk.LEFT)

    def _build_perf_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)

        self.drop_banner_perf = _make_drop_banner(
            parent,
            "📥 专治缅语(MY)/印地语(HI)/尼泊尔语(NE)/高棉语(KM)及超大三列表格卡顿：拖入 .docx 或文件夹即可无损瘦身",
            self._add_perf_files,
        )
        self.drop_banner_perf.grid(row=0, column=0, columnspan=3, sticky=tk.EW, pady=(0, 6))

        # Row 1: Input docs/dirs
        self.lbl_perf_inputs = ttk.Label(parent, text="待优化 .docx 文档/目录：")
        self.lbl_perf_inputs.grid(row=1, column=0, sticky=tk.NW, pady=3)
        self.perf_inputs_txt = scrolledtext.ScrolledText(parent, height=4, font=(_MONO_FONT, _PT_9))
        self.perf_inputs_txt.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        b_perf = ttk.Frame(parent)
        b_perf.grid(row=1, column=2, sticky=tk.NW, pady=3)
        ttk.Button(b_perf, text="选文件(多选)", width=11, command=self._add_perf_files).pack(fill=tk.X, pady=(0, 3))
        ttk.Button(b_perf, text="选文件夹", width=11, command=self._add_perf_dir).pack(fill=tk.X)

        # Row 2: Output dir
        self.lbl_perf_out = ttk.Label(parent, text="输出目录（留空则同目录生成 _已优化.docx）：")
        self.lbl_perf_out.grid(row=2, column=0, sticky=tk.W, pady=3)
        self.ent_perf_out = ttk.Entry(parent, textvariable=self.perf_out_dir_var)
        self.ent_perf_out.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=11, command=lambda: self._pick_dir(self.perf_out_dir_var, 1)).grid(
            row=2, column=2, sticky=tk.W
        )

        # Row 3-6: Optimization options
        opts_box = ttk.LabelFrame(parent, text=" 无损 OpenXML 瘦身与防卡顿策略（100% 文本/样式/修订/批注保真） ", padding=8)
        opts_box.grid(row=3, column=0, columnspan=3, sticky=tk.EW, pady=(6, 4))

        ttk.Checkbutton(
            opts_box,
            text="合并段落内相邻同格式 <w:r> 节点（严格不跨 <w:ins> / <w:del> / 批注范围边界）",
            variable=self.perf_merge_runs_var,
            command=self._save_app_settings,
        ).pack(anchor=tk.W, pady=2)

        ttk.Checkbutton(
            opts_box,
            text="清除 <w:proofErr> 拼写校验标记与冗余 w:rsid* 碎片属性（大幅减少复杂文字重排卡顿）",
            variable=self.perf_strip_proof_var,
            command=self._save_app_settings,
        ).pack(anchor=tk.W, pady=2)

        ttk.Checkbutton(
            opts_box,
            text='强制表格固定列宽（<w:tblLayout w:type="fixed"/> + 显式 <w:tblGrid> 栅格宽度）',
            variable=self.perf_fixed_layout_var,
            command=self._save_app_settings,
        ).pack(anchor=tk.W, pady=2)

        split_row = ttk.Frame(opts_box)
        split_row.pack(anchor=tk.W, fill=tk.X, pady=2)
        ttk.Checkbutton(
            split_row,
            text="拆分超长表格：当单个表格超过",
            variable=self.perf_split_tables_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT)
        ttk.Spinbox(split_row, from_=10, to=200, width=5, textvariable=self.perf_max_rows_var).pack(
            side=tk.LEFT, padx=4
        )
        ttk.Label(split_row, text="行时拆分为视觉连续的多个表格（保留 tblPr/tblGrid，中间插 1pt 空行）").pack(
            side=tk.LEFT
        )

        act_row = ttk.Frame(parent)
        act_row.grid(row=4, column=0, columnspan=3, sticky=tk.EW, pady=(8, 0))
        self.btn_perf_run = ttk.Button(
            act_row,
            text="⚡ 开始无损防卡顿瘦身优化（输出前自动强校验可见文本 100% 一致）",
            command=self._run_perf_opt,
        )
        self.btn_perf_run.pack(side=tk.LEFT)

    # ---------------- Drag & Drop Wiring ----------------

    def register_dnd_targets(self, dnd: Any) -> None:
        _bind_drop_target(dnd, self.drop_banner_qa, self._handle_qa_smart_drop)
        for w in (self.lbl_qa_inputs, self.qa_inputs_txt):
            _bind_drop_target(dnd, w, lambda ps: self._drop_paths_into_text(ps, self.qa_inputs_txt, 0))
        for w in (self.lbl_idiom, self.ent_idiom):
            _bind_drop_target(dnd, w, lambda ps: self._drop_single_file_var(ps, self.qa_idiom_db_var, "俗语库", 0))
        for w in (self.lbl_bible, self.ent_bible):
            _bind_drop_target(dnd, w, lambda ps: self._drop_single_file_var(ps, self.qa_bible_db_var, "圣经库", 0))
        for w in (self.lbl_custom, self.qa_custom_terms_txt):
            _bind_drop_target(dnd, w, self._drop_custom_terms)
        for w in (self.lbl_qa_out, self.ent_qa_out):
            _bind_drop_target(dnd, w, lambda ps: self._drop_dir_var(ps, self.qa_out_dir_var, "报告输出目录", 0))

        _bind_drop_target(dnd, self.drop_banner_perf, lambda ps: self._drop_paths_into_text(ps, self.perf_inputs_txt, 1))
        for w in (self.lbl_perf_inputs, self.perf_inputs_txt):
            _bind_drop_target(dnd, w, lambda ps: self._drop_paths_into_text(ps, self.perf_inputs_txt, 1))
        for w in (self.lbl_perf_out, self.ent_perf_out):
            _bind_drop_target(dnd, w, lambda ps: self._drop_dir_var(ps, self.perf_out_dir_var, "优化输出目录", 1))

    def handle_fallback_drop(self, paths: Sequence[Path]) -> None:
        try:
            cur_sub = int(self.sub_nb.index(self.sub_nb.select()))
        except Exception:
            cur_sub = 0
        if cur_sub == 0:
            self._handle_qa_smart_drop(paths)
        else:
            self._drop_paths_into_text(paths, self.perf_inputs_txt, 1)

    def _drop_paths_into_text(self, paths: Sequence[Path], widget: scrolledtext.ScrolledText, sub_idx: int) -> None:
        self._consume_autoclear(sub_idx)
        existing = {ln.strip() for ln in widget.get("1.0", tk.END).splitlines() if ln.strip()}
        added = 0
        for p in paths:
            rp = p.resolve()
            if rp.is_dir() or (rp.is_file() and rp.suffix.lower() == ".docx"):
                s = str(rp)
                if s not in existing:
                    widget.insert(tk.END, s + "\n")
                    existing.add(s)
                    added += 1
        if added:
            self._append_log(f"📥 已载入 {added} 项 .docx / 文件夹路径。")

    def _drop_single_file_var(self, paths: Sequence[Path], var: tk.StringVar, label: str, sub_idx: int) -> None:
        self._consume_autoclear(sub_idx)
        for p in paths:
            rp = p.resolve()
            if rp.is_file() and rp.suffix.lower() in (".xlsx", ".csv", ".docx"):
                var.set(str(rp))
                self._append_log(f"📥 已载入《{label}》：{rp.name}")
                return
        messagebox.showwarning("提示", f"请拖入 .xlsx / .csv / .docx 格式的《{label}》文件。")

    def _drop_dir_var(self, paths: Sequence[Path], var: tk.StringVar, label: str, sub_idx: int) -> None:
        self._consume_autoclear(sub_idx)
        for p in paths:
            target = p.resolve() if p.is_dir() else p.resolve().parent
            if target.is_dir():
                var.set(str(target))
                self._append_log(f"📥 已设置{label}：{target}")
                return

    def _drop_custom_terms(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear(0)
        for p in paths:
            rp = p.resolve()
            if rp.is_file() and rp.suffix.lower() in (".txt", ".xlsx", ".csv", ".docx"):
                self.qa_custom_terms_txt.insert(tk.END, str(rp) + "\n")
                self._append_log(f"📥 已添加自定义词表文件：{rp.name}")

    def _handle_qa_smart_drop(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear(0)
        for p in paths:
            rp = p.resolve()
            nm = rp.name
            if rp.is_file() and rp.suffix.lower() in (".xlsx", ".csv"):
                if "圣经" in nm or "bible" in nm.lower():
                    self.qa_bible_db_var.set(str(rp))
                    self._append_log(f"📥 智能识别《圣经库》：{nm}")
                else:
                    self.qa_idiom_db_var.set(str(rp))
                    self._append_log(f"📥 智能识别《俗语库》：{nm}")
            elif rp.is_file() and rp.suffix.lower() == ".txt":
                self.qa_custom_terms_txt.insert(tk.END, str(rp) + "\n")
                self._append_log(f"📥 已载入自定义词表：{nm}")
            elif rp.is_dir() and any(k in nm.lower() for k in ("输出", "output", "报告", "result")):
                self.qa_out_dir_var.set(str(rp))
                self._append_log(f"📥 智能识别输出目录：{nm}")
            else:
                self._drop_paths_into_text([rp], self.qa_inputs_txt, 0)

    # ---------------- File Pickers & Logging ----------------

    def _add_qa_files(self) -> None:
        paths = filedialog.askopenfilenames(filetypes=[("Word 文档", "*.docx")])
        if paths:
            self._drop_paths_into_text([Path(p) for p in paths], self.qa_inputs_txt, 0)

    def _add_qa_dir(self) -> None:
        d = filedialog.askdirectory()
        if d:
            self._drop_paths_into_text([Path(d)], self.qa_inputs_txt, 0)

    def _add_perf_files(self) -> None:
        paths = filedialog.askopenfilenames(filetypes=[("Word 文档", "*.docx")])
        if paths:
            self._drop_paths_into_text([Path(p) for p in paths], self.perf_inputs_txt, 1)

    def _add_perf_dir(self) -> None:
        d = filedialog.askdirectory()
        if d:
            self._drop_paths_into_text([Path(d)], self.perf_inputs_txt, 1)

    def _pick_single_file(self, var: tk.StringVar, filetypes: list, sub_idx: int) -> None:
        p = filedialog.askopenfilename(filetypes=filetypes)
        if p:
            self._consume_autoclear(sub_idx)
            var.set(p)

    def _pick_dir(self, var: tk.StringVar, sub_idx: int) -> None:
        d = filedialog.askdirectory()
        if d:
            self._consume_autoclear(sub_idx)
            var.set(d)

    def _import_custom_terms_file(self) -> None:
        p = filedialog.askopenfilename(filetypes=[("文本 / Excel / Word", "*.txt *.xlsx *.csv *.docx")])
        if p:
            self._consume_autoclear(0)
            self.qa_custom_terms_txt.insert(tk.END, p + "\n")

    def _open_last_output(self) -> None:
        target = self._last_out_dir or self.qa_out_dir_var.get().strip() or self.perf_out_dir_var.get().strip()
        if target and Path(target).is_dir():
            open_path_in_os(target)
        else:
            messagebox.showinfo("提示", "请先选择或生成有效的输出目录。")

    def _append_log(self, msg: str) -> None:
        def _do() -> None:
            self.log_box.configure(state=tk.NORMAL)
            self.log_box.insert(tk.END, msg + "\n")
            self.log_box.see(tk.END)
            self.log_box.configure(state=tk.DISABLED)

        self._ui_root().after(0, _do)

    def _set_progress(self, pct: float, text: str) -> None:
        def _do() -> None:
            self.progress_var.set(max(0.0, min(100.0, float(pct))))
            self.stage_var.set(f"状态：{text}")

        self._ui_root().after(0, _do)

    def _set_busy(self, busy: bool) -> None:
        self._running = busy
        st = tk.DISABLED if busy else tk.NORMAL
        for btn in (self.btn_qa_run, self.btn_perf_run):
            btn.configure(state=st)

    # ---------------- Task Runners ----------------

    def _run_consistency_qa(self) -> None:
        if self._running:
            return
        raw_inputs = [ln.strip() for ln in self.qa_inputs_txt.get("1.0", tk.END).splitlines() if ln.strip()]
        if not raw_inputs:
            messagebox.showwarning("提示", "请先选择或拖入至少 1 份待巡检的 .docx 文档或文件夹。")
            return

        out_d = self.qa_out_dir_var.get().strip()
        if not out_d:
            first_p = Path(raw_inputs[0])
            out_d = str(first_p if first_p.is_dir() else first_p.parent)

        try:
            min_freq = max(2, int(self.qa_min_freq_var.get().strip() or "3"))
        except ValueError:
            min_freq = 3

        langs = self._get_languages_list()
        lang_code = resolve_combo_to_code(self.qa_lang_var.get(), langs)
        if lang_code == "AUTO":
            lang_code = ""

        custom_raw = self.qa_custom_terms_txt.get("1.0", tk.END).strip()
        custom_arg: Any = custom_raw
        if custom_raw and "\n" not in custom_raw and Path(custom_raw).is_file():
            custom_arg = Path(custom_raw)

        want_ai = bool(self.qa_enable_ai_var.get())
        keys = self.app._get_all_keys_list() if hasattr(self.app, "_get_all_keys_list") else []
        model = self.app._get_model_id() if hasattr(self.app, "_get_model_id") else "gemini-3.5-flash-lite"
        api_mode = self.app._get_api_mode_code() if hasattr(self.app, "_get_api_mode_code") else "auto"
        rot_mode = self.app._get_rotation_mode_code() if hasattr(self.app, "_get_rotation_mode_code") else "round_robin"
        pool: Any = ApiKeyPool(keys, rotation_mode=rot_mode) if (want_ai and keys) else ""

        self._save_app_settings()
        self._last_out_dir = out_d
        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log("🚀 启动【术语 / 俗语 / 经文一致性巡检】")

        def _worker() -> None:
            root_ui = self._ui_root()
            try:
                res = run_consistency_check(
                    input_paths=raw_inputs,
                    output_dir=out_d,
                    idiom_db_path=self.qa_idiom_db_var.get().strip() or None,
                    bible_db_path=self.qa_bible_db_var.get().strip() or None,
                    custom_terms=custom_arg,
                    min_freq=min_freq,
                    lang_code=lang_code,
                    enable_ai=bool(want_ai and pool),
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )
                msg = (
                    f"一致性巡检完成！\n"
                    f"检查文档：{res['docs_count']} 份（{res['rows_count']} 段）\n"
                    f"提取词条：{res['terms_count']} 项（红字 {res['red_terms_count']} / 蓝字 {res['blue_terms_count']}）\n"
                    f"译法不一致：{res['inconsistent_count']} 项（跨篇 {res['cross_doc_inconsistent_count']} 项）\n"
                    f"合法词形变形：{res['morph_variant_count']} 项\n"
                    f"俗语/圣经库异常：{res['lib_anomalies_count']} 处\n\n"
                    f"已导出：\n{res['xlsx_report']}\n{res['docx_report']}"
                )
                root_ui.after(0, lambda: self._subtab_needs_autoclear.add(0))
                root_ui.after(0, lambda: messagebox.showinfo("一致性巡检完成", msg))
            except Exception as ex:
                self._append_log(f"❌ 巡检失败：{ex}")
                root_ui.after(0, lambda e=str(ex): messagebox.showerror("巡检失败", e))
            finally:
                root_ui.after(0, lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()

    def _run_perf_opt(self) -> None:
        if self._running:
            return
        raw_inputs = [ln.strip() for ln in self.perf_inputs_txt.get("1.0", tk.END).splitlines() if ln.strip()]
        if not raw_inputs:
            messagebox.showwarning("提示", "请先选择或拖入至少 1 份待优化的 .docx 文档或文件夹。")
            return

        out_d = self.perf_out_dir_var.get().strip() or None
        if out_d:
            self._last_out_dir = out_d
        else:
            first_p = Path(raw_inputs[0])
            self._last_out_dir = str(first_p if first_p.is_dir() else first_p.parent)

        try:
            max_rows = max(2, int(self.perf_max_rows_var.get().strip() or "40"))
        except ValueError:
            max_rows = 40

        self._save_app_settings()
        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log("⚡ 启动【复杂语种 Word 无损防卡顿瘦身优化】")

        def _worker() -> None:
            root_ui = self._ui_root()
            try:
                res = optimize_docx_batch(
                    input_paths=raw_inputs,
                    output_dir=out_d,
                    merge_runs=bool(self.perf_merge_runs_var.get()),
                    strip_proof_rsid=bool(self.perf_strip_proof_var.get()),
                    fixed_table_layout=bool(self.perf_fixed_layout_var.get()),
                    split_long_tables=bool(self.perf_split_tables_var.get()),
                    max_table_rows=max_rows,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )
                msg = (
                    f"防卡顿瘦身优化完成！\n"
                    f"处理文档：{res['files_count']} 份\n"
                    f"<w:r> 节点数：{res['total_runs_before']} → {res['total_runs_after']} "
                    f"（减少 {res['overall_reduction_pct']:.1f}%）\n"
                    f"移除 <w:proofErr>：{res['total_proof_err_removed']} 个 | "
                    f"移除 rsid 属性：{res['total_rsids_removed']} 个\n"
                    f"100% 文本完整性校验：{'通过' if res['all_text_integrity_ok'] else '异常'}"
                )
                root_ui.after(0, lambda: self._subtab_needs_autoclear.add(1))
                root_ui.after(0, lambda: messagebox.showinfo("防卡顿优化完成", msg))
            except Exception as ex:
                self._append_log(f"❌ 优化失败：{ex}")
                root_ui.after(0, lambda e=str(ex): messagebox.showerror("优化失败", e))
            finally:
                root_ui.after(0, lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()
