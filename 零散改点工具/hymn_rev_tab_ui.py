"""
Modular GUI Tab for Scenario 7 (诗歌改点): `HymnRevisionTabPanel`.

Supports:
  - Multiline hymn title list + `.docx`/`.txt` import & drag-and-drop;
  - Hymn compilation `.docx` (body vs TOC separation);
  - Latest CN-EN master `.docx` or folder;
  - Target-language trilingual library directory & output directory;
  - Language selector honoring `app.languages`, AI config honoring `app`'s key pool/model;
  - Option to export shaded CN-EN draft only (`#DDEBF7`) OR run full one-click trilingual revision.
"""

from datetime import datetime
from pathlib import Path
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Callable, Dict, List, Optional, Sequence

from ai_client import ApiKeyPool
from hymn_revision_processor import (
    DEFAULT_HYMN_DOC_NAME,
    is_preshaded_hymn_summary_docx,
    parse_hymn_titles_file,
    parse_hymn_titles_multiline,
    run_hymn_revision_pipeline,
)
from lang_registry import AUTO_COMBO_LABEL, format_combo_label, load_languages
from security_utils import open_path_in_os
from ui_theme import (
    ThemedProgressBar,
    append_semantic_log,
    make_primary_button,
    make_secondary_button,
    make_subtle_button,
    make_themed_drop_banner,
    style_semantic_log_widget,
)
import win_dnd


_UI_FONT = "PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI"
_MONO_FONT = "Menlo" if sys.platform == "darwin" else "Consolas"
_PT_9 = 12 if sys.platform == "darwin" else 9


def _make_drop_banner(parent: tk.Misc, text: str, on_click: Callable[[], None]) -> tk.Frame:
    return make_themed_drop_banner(parent, text=text, on_click=on_click, group_key="media")


def _safe_register_drop(dnd_obj: Any, widget: tk.Misc, callback: Callable[[List[Path]], None]) -> None:
    """Safely register a widget for drag-and-drop via `win_dnd.register_drop_target` or `WinFileDropManager.register_target`."""
    try:
        mod_fn = getattr(win_dnd, "register_drop_target", None)
        if callable(mod_fn):
            mod_fn(widget, callback)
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


class HymnRevisionTabPanel:
    """
    Self-contained Tkinter panel for Scenario 7: 「诗歌改点排查」.
    Exposes `reset_state()`, `export_settings_dict()`, `register_dnd_targets()`,
    `handle_fallback_drop()`, and `on_parent_tab_switched()`.
    """

    def __init__(self, app: Any, parent: ttk.Frame):
        self.app = app
        self.parent = parent
        self._running = False
        self._needs_autoclear = False
        self._last_out_dir = ""
        self._dnd_registered_ids: set[int] = set()

        cfg = getattr(app, "settings", {}) or {}

        # Path & input vars (task inputs start clean on launch)
        self.preshaded_path_var = tk.StringVar(value="")
        self.comp_path_var = tk.StringVar(value="")
        self.master_path_var = tk.StringVar(value="")
        self.lib_dir_var = tk.StringVar(value="")
        self.out_dir_var = tk.StringVar(value="")

        # Options persisted via app.settings
        self.lang_var = tk.StringVar(value=str(cfg.get("hr_lang_display", AUTO_COMBO_LABEL)))
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.doc_name_var = tk.StringVar(value=str(cfg.get("hr_doc_name", DEFAULT_HYMN_DOC_NAME)))
        self.run_mode_var = tk.StringVar(value=str(cfg.get("hr_run_mode", "full")))
        self.enable_ai_var = tk.BooleanVar(value=bool(cfg.get("hr_enable_ai", True)))
        self.dual_outputs_var = tk.BooleanVar(value=bool(cfg.get("hr_dual_outputs", True)))
        self.balance_cols_var = tk.BooleanVar(value=bool(cfg.get("hr_balance_cols", True)))
        self.write_report_var = tk.BooleanVar(value=bool(cfg.get("hr_write_report", True)))

        # Status & progress
        self.titles_count_var = tk.StringVar(value="当前待排查：0 首诗歌")
        self.progress_var = tk.DoubleVar(value=0.0)
        self.stage_var = tk.StringVar(value="状态：就绪（支持直接拖入诗歌题目、SG汇总稿、最新中英底稿与目标语种总库）")

        self._build_ui()
        self.refresh_lang_combo()

        # Register DnD gracefully if app already exposes `dnd` or if `win_dnd.register_drop_target` exists
        app_dnd = getattr(app, "dnd", None)
        if app_dnd is not None or callable(getattr(win_dnd, "register_drop_target", None)):
            self.register_dnd_targets(app_dnd)

    def _ui_after(self, fn: Callable[[], Any]) -> None:
        root = getattr(self.app, "root", None)
        target = root if root is not None else self.parent
        try:
            target.after(0, fn)
        except Exception:
            pass

    def _save_app_settings(self) -> None:
        if hasattr(self.app, "_save_settings"):
            try:
                self.app._save_settings()
            except Exception:
                pass

    def export_settings_dict(self) -> dict:
        return {
            "hr_lang_display": self.lang_var.get(),
            "hr_doc_name": self.doc_name_var.get().strip() or DEFAULT_HYMN_DOC_NAME,
            "hr_run_mode": self.run_mode_var.get(),
            "hr_enable_ai": bool(self.enable_ai_var.get()),
            "hr_dual_outputs": bool(self.dual_outputs_var.get()),
            "hr_balance_cols": bool(self.balance_cols_var.get()),
            "hr_write_report": bool(self.write_report_var.get()),
        }

    def _get_languages_list(self) -> List[Dict[str, Any]]:
        langs = getattr(self.app, "languages", None)
        if isinstance(langs, list) and langs:
            return langs
        return load_languages()

    def _get_combo_values(self) -> List[str]:
        getter = getattr(self.app, "_get_combo_values", None)
        if callable(getter):
            try:
                vals = list(getter())
                if vals:
                    return vals
            except Exception:
                pass
        vals = [AUTO_COMBO_LABEL]
        for entry in self._get_languages_list():
            vals.append(format_combo_label(entry))
        return vals

    def refresh_lang_combo(self) -> None:
        if hasattr(self, "lang_combo"):
            vals = self._get_combo_values()
            self.lang_combo.configure(values=vals)
            if self.lang_var.get() not in vals:
                self.lang_var.set(AUTO_COMBO_LABEL)

    def _resolve_selected_lang_code(self) -> str:
        raw = (self.lang_var.get() or "").strip()
        if not raw or raw == AUTO_COMBO_LABEL or raw.upper().startswith("AUTO"):
            return "AUTO"
        for entry in self._get_languages_list():
            if format_combo_label(entry) == raw:
                return str(entry.get("code") or "AUTO").upper()
        head = raw.split("-", 1)[0].split(" ", 1)[0].strip().lstrip("★☆⏱ ").upper()
        return head or "AUTO"

    # ---------------- UI Construction ----------------

    def _build_ui(self) -> None:
        pw = ttk.Panedwindow(self.parent, orient=tk.VERTICAL)
        pw.pack(fill=tk.BOTH, expand=True)

        top_box = ttk.Frame(pw, padding=(4, 2))
        bot_box = ttk.Frame(pw, padding=(4, 2))
        pw.add(top_box, weight=3)
        pw.add(bot_box, weight=2)

        self.drop_banner = _make_drop_banner(
            top_box,
            "📥 支持直接拖入「诗歌题目 / 带底色选段汇总 或 中文诗歌定稿汇总（二选一参照） / 最新中英底稿（必填） / 三语总库目录 / 输出目录」智能识别",
            self._import_titles_file,
        )
        self.drop_banner.pack(fill=tk.X, pady=(0, 6))

        # Section 1: Hymn Titles List
        title_box = ttk.LabelFrame(top_box, text=" 1. 待排查诗歌题目（必填：每行一首，或直接拖入/导入 .docx / .txt 题目清单） ", padding=8)
        title_box.pack(fill=tk.BOTH, expand=True, pady=(0, 6))

        t_bar = ttk.Frame(title_box)
        t_bar.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(t_bar, text="导入题目文件 (.docx / .txt)...", command=self._import_titles_file).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(t_bar, text="清空题目", command=self._clear_titles).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Label(
            t_bar,
            textvariable=self.titles_count_var,
            font=(_UI_FONT, _PT_9, "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT)

        self.titles_text = scrolledtext.ScrolledText(
            title_box,
            height=4,
            font=(_UI_FONT, _PT_9),
            wrap=tk.WORD,
            undo=True,
        )
        self.titles_text.pack(fill=tk.BOTH, expand=True)
        self.titles_text.bind("<KeyRelease>", lambda _e: self._update_titles_count())
        self.titles_text.bind("<<Paste>>", lambda _e: self._ui_after(self._update_titles_count))

        # Section 2: Pre-Shaded Summary OR Compilation (Either-Or Reference) + Required CN-EN Master, Target Library, Output Dir
        cfg_box = ttk.LabelFrame(
            top_box,
            text=" 2. 选段范围参照（前两项为“或者”二选一关系，仅作选段范围参照）与下方红色 * 必选项（匹配最新中英底稿提取最新内容 → 再匹配三语总库） ",
            padding=8,
        )
        cfg_box.pack(fill=tk.X, pady=(0, 6))
        cfg_box.columnconfigure(1, weight=1)

        hint_lbl = ttk.Label(
            cfg_box,
            text="💡 说明：「中英带底色选段汇总」与「中文诗歌定稿汇总」二选一（仅提供底色选段范围参照）；下方红色 * 项均不能为空，程序会先匹配最新中英底稿提取最新修订内容，再去三语总库匹配。",
            foreground="#475569",
        )
        hint_lbl.grid(row=0, column=0, columnspan=3, sticky=tk.W, pady=(0, 4))

        # Row 1 (Either-Or Option A): Pre-Shaded CN-EN Hymn Summary .docx (`诗歌选段汇总（带底色）.docx`)
        self.lbl_preshaded = ttk.Label(
            cfg_box,
            text="中英带底色选段汇总 (.docx) [二选一]：",
            foreground="#1d4ed8",
            font=(_UI_FONT, _PT_9, "bold"),
        )
        self.lbl_preshaded.grid(row=1, column=0, sticky=tk.W, pady=2)
        self.ent_preshaded = ttk.Entry(cfg_box, textvariable=self.preshaded_path_var)
        self.ent_preshaded.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=2)
        ps_btns = ttk.Frame(cfg_box)
        ps_btns.grid(row=1, column=2, sticky=tk.W, pady=2)
        ttk.Button(ps_btns, text="选文件", width=6, command=lambda: self._pick_file(self.preshaded_path_var, [("Word 文档", "*.docx")])).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(ps_btns, text="清空", width=6, command=lambda: self.preshaded_path_var.set("")).pack(side=tk.LEFT)

        # Row 2 (Either-Or Option B): Hymn Compilation .docx
        self.lbl_comp = ttk.Label(
            cfg_box,
            text="或 中文诗歌定稿汇总 (.docx) [二选一]：",
            foreground="#1d4ed8",
            font=(_UI_FONT, _PT_9, "bold"),
        )
        self.lbl_comp.grid(row=2, column=0, sticky=tk.W, pady=2)
        self.ent_comp = ttk.Entry(cfg_box, textvariable=self.comp_path_var)
        self.ent_comp.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=2)
        cp_btns = ttk.Frame(cfg_box)
        cp_btns.grid(row=2, column=2, sticky=tk.W, pady=2)
        ttk.Button(cp_btns, text="选文件", width=6, command=lambda: self._pick_file(self.comp_path_var, [("Word 文档", "*.docx")])).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(cp_btns, text="清空", width=6, command=lambda: self.comp_path_var.set("")).pack(side=tk.LEFT)

        # Row 3 (REQUIRED - Red): Latest CN-EN Master (.docx or folder)
        self.lbl_master = ttk.Label(
            cfg_box,
            text="* 最新中英底稿 (文件/目录) [必填]：",
            foreground="#dc2626",
            font=(_UI_FONT, _PT_9, "bold"),
        )
        self.lbl_master.grid(row=3, column=0, sticky=tk.W, pady=2)
        self.ent_master = ttk.Entry(cfg_box, textvariable=self.master_path_var)
        self.ent_master.grid(row=3, column=1, sticky=tk.EW, padx=4, pady=2)
        m_btns = ttk.Frame(cfg_box)
        m_btns.grid(row=3, column=2, sticky=tk.W, pady=2)
        ttk.Button(m_btns, text="选文件", width=6, command=lambda: self._pick_file(self.master_path_var, [("Word 文档", "*.docx")])).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(m_btns, text="选目录", width=6, command=lambda: self._pick_dir(self.master_path_var)).pack(side=tk.LEFT)

        # Row 4 (REQUIRED in full trilingual mode - Red): Target Language Trilingual Library Dir
        self.lbl_lib = ttk.Label(
            cfg_box,
            text="* 目标语种三语总库目录 [必填]：",
            foreground="#dc2626",
            font=(_UI_FONT, _PT_9, "bold"),
        )
        self.lbl_lib.grid(row=4, column=0, sticky=tk.W, pady=2)
        self.ent_lib = ttk.Entry(cfg_box, textvariable=self.lib_dir_var)
        self.ent_lib.grid(row=4, column=1, sticky=tk.EW, padx=4, pady=2)
        ttk.Button(cfg_box, text="选择目录...", width=14, command=lambda: self._pick_dir(self.lib_dir_var)).grid(row=4, column=2, sticky=tk.W, pady=2)

        # Row 5 (REQUIRED - Red): Output Dir
        self.lbl_out = ttk.Label(
            cfg_box,
            text="* 输出保存目录 [必填]：",
            foreground="#dc2626",
            font=(_UI_FONT, _PT_9, "bold"),
        )
        self.lbl_out.grid(row=5, column=0, sticky=tk.W, pady=2)
        self.ent_out = ttk.Entry(cfg_box, textvariable=self.out_dir_var)
        self.ent_out.grid(row=5, column=1, sticky=tk.EW, padx=4, pady=2)
        o_btns = ttk.Frame(cfg_box)
        o_btns.grid(row=5, column=2, sticky=tk.W, pady=2)
        ttk.Button(o_btns, text="选目录", width=6, command=lambda: self._pick_dir(self.out_dir_var)).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(o_btns, text="打开", width=6, command=self._open_last_output).pack(side=tk.LEFT)

        # Row 6: Language + Date + DocName
        row4 = ttk.Frame(cfg_box)
        row4.grid(row=6, column=0, columnspan=3, sticky=tk.EW, pady=(4, 2))
        ttk.Label(row4, text="目标语种：").pack(side=tk.LEFT)
        self.lang_combo = ttk.Combobox(row4, textvariable=self.lang_var, state="readonly", width=26)
        self.lang_combo.pack(side=tk.LEFT, padx=(2, 12))
        self.lang_combo.bind("<<ComboboxSelected>>", lambda _e: self._save_app_settings())

        ttk.Label(row4, text="日期后缀：").pack(side=tk.LEFT)
        ttk.Entry(row4, textvariable=self.date_var, width=10).pack(side=tk.LEFT, padx=(2, 12))

        ttk.Label(row4, text="输出篇名：").pack(side=tk.LEFT)
        ttk.Entry(row4, textvariable=self.doc_name_var, width=26).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(2, 0))

        # Row 7: Execution mode + Options
        row5 = ttk.Frame(cfg_box)
        row5.grid(row=7, column=0, columnspan=3, sticky=tk.EW, pady=(4, 2))
        ttk.Label(row5, text="执行方式：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            row5,
            text="一键生成三语诗歌改点稿（提取最新中英标蓝底 → 对比三语总库定稿）",
            value="full",
            variable=self.run_mode_var,
            command=self._on_run_mode_changed,
        ).pack(side=tk.LEFT, padx=(4, 12))
        ttk.Radiobutton(
            row5,
            text="仅导出两列最新中英标浅蓝底稿（#DDEBF7）",
            value="bilingual_only",
            variable=self.run_mode_var,
            command=self._on_run_mode_changed,
        ).pack(side=tk.LEFT)

        row6 = ttk.Frame(cfg_box)
        row6.grid(row=8, column=0, columnspan=3, sticky=tk.EW, pady=(2, 0))
        row6.columnconfigure(0, weight=1)
        row6.columnconfigure(1, weight=1)
        ttk.Checkbutton(
            row6,
            text="使用 AI 评估黄/青分级与外文对齐（使用顶部 API Key）",
            variable=self.enable_ai_var,
            command=self._save_app_settings,
        ).grid(row=0, column=0, sticky=tk.W, pady=1)
        ttk.Checkbutton(
            row6,
            text="同步导出完整留底版与无改点版",
            variable=self.dual_outputs_var,
            command=self._save_app_settings,
        ).grid(row=0, column=1, sticky=tk.W, pady=1)
        ttk.Checkbutton(
            row6,
            text="自动平衡列宽",
            variable=self.balance_cols_var,
            command=self._save_app_settings,
        ).grid(row=1, column=0, sticky=tk.W, pady=1)
        ttk.Checkbutton(
            row6,
            text="导出异常/重名/变体报告",
            variable=self.write_report_var,
            command=self._save_app_settings,
        ).grid(row=1, column=1, sticky=tk.W, pady=1)

        # Action Row
        act_row = ttk.Frame(top_box, padding=(6, 4))
        act_row.pack(fill=tk.X, pady=(2, 4))
        self.btn_run = make_primary_button(
            act_row,
            text="🚀 开始排查诗歌并生成改点稿",
            group_key="media",
            command=lambda: self._start_run(force_bilingual_only=None),
        )
        self.btn_run.pack(side=tk.LEFT, padx=(0, 10))
        self.btn_bilingual = make_secondary_button(
            act_row,
            text="📄 仅导出中英标浅蓝底稿",
            group_key="media",
            command=lambda: self._start_run(force_bilingual_only=True),
        )
        self.btn_bilingual.pack(side=tk.LEFT, padx=(0, 10))
        make_subtle_button(act_row, text="清空全部", command=self.reset_state).pack(side=tk.RIGHT)

        # Bottom Progress + Log Pane
        bot_card = ttk.LabelFrame(bot_box, style="Media.TLabelframe", text=" 诗歌选段匹配、改点对齐进度与运行日志 ", padding=8)
        bot_card.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        self.pct_timer_var = tk.StringVar(value="0%")
        prog_row = ttk.Frame(bot_card)
        prog_row.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(prog_row, textvariable=self.stage_var, foreground="#6d28d9", font=(_UI_FONT, _PT_9, "bold")).pack(side=tk.LEFT)
        make_subtle_button(prog_row, text="清空日志", padx=9, pady=3, command=self._clear_log).pack(side=tk.RIGHT, padx=(6, 0))
        make_secondary_button(prog_row, text="📂 打开输出目录", group_key="media", padx=10, pady=3, command=self._open_last_output).pack(side=tk.RIGHT)
        ttk.Label(prog_row, textvariable=self.pct_timer_var, foreground="#0f172a", font=(_MONO_FONT, _PT_9, "bold")).pack(side=tk.RIGHT, padx=(8, 10))

        ThemedProgressBar(
            bot_card,
            variable=self.progress_var,
            maximum=100.0,
            group_key="media",
            pct_timer_var=self.pct_timer_var,
            auto_timer=True,
        ).pack(fill=tk.X, pady=(0, 6))

        self.log_box = scrolledtext.ScrolledText(
            bot_card,
            height=8,
            font=(_MONO_FONT, _PT_9),
            wrap=tk.WORD,
            state=tk.DISABLED,
        )
        style_semantic_log_widget(self.log_box)
        self.log_box.pack(fill=tk.BOTH, expand=True)
        self._refresh_required_labels()

    def _refresh_required_labels(self) -> None:
        if not hasattr(self, "lbl_lib"):
            return
        if self.run_mode_var.get() == "bilingual_only":
            self.lbl_lib.configure(
                text="目标语种三语总库目录 (仅导中英免填)：",
                foreground="#64748b",
                font=(_UI_FONT, _PT_9),
            )
        else:
            self.lbl_lib.configure(
                text="* 目标语种三语总库目录 [必填]：",
                foreground="#dc2626",
                font=(_UI_FONT, _PT_9, "bold"),
            )

    def _on_run_mode_changed(self) -> None:
        self._refresh_required_labels()
        self._save_app_settings()

    # ---------------- Drag & Drop Registration & Routing ----------------

    def register_dnd_targets(self, dnd: Any) -> None:
        """Register every input widget for native drag-and-drop."""
        pairs: List[tuple[tk.Misc, Callable[[List[Path]], None]]] = [
            (self.drop_banner, self.handle_fallback_drop),
            (self.titles_text, self._drop_into_titles),
            (self.lbl_preshaded, self._drop_into_preshaded),
            (self.ent_preshaded, self._drop_into_preshaded),
            (self.lbl_comp, self._drop_into_comp),
            (self.ent_comp, self._drop_into_comp),
            (self.lbl_master, self._drop_into_master),
            (self.ent_master, self._drop_into_master),
            (self.lbl_lib, self._drop_into_lib),
            (self.ent_lib, self._drop_into_lib),
            (self.lbl_out, self._drop_into_out),
            (self.ent_out, self._drop_into_out),
        ]
        for w, cb in pairs:
            wid = id(w)
            if wid in self._dnd_registered_ids:
                continue
            self._dnd_registered_ids.add(wid)
            _safe_register_drop(dnd, w, cb)

    def handle_fallback_drop(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        for p in paths:
            rp = p.resolve()
            nm = rp.name.lower()
            if rp.is_file() and rp.suffix.lower() == ".txt":
                self._drop_into_titles([rp])
            elif rp.is_file() and rp.suffix.lower() == ".docx":
                if any(k in nm for k in ("题目", "清单", "名单")):
                    self._drop_into_titles([rp])
                elif any(k in nm for k in ("带底色", "选段汇总")) or is_preshaded_hymn_summary_docx(rp):
                    self.preshaded_path_var.set(str(rp))
                    self._append_log(f"📥 已识别为中英带底色诗歌选段汇总：{rp.name}")
                elif any(k in nm for k in ("sg", "定稿", "链接", "诗歌")):
                    self.comp_path_var.set(str(rp))
                    self._append_log(f"📥 已识别为诗歌定稿汇总：{rp.name}")
                elif any(k in nm for k in ("显现", "标you", "底稿", "话在肉身")):
                    self.master_path_var.set(str(rp))
                    self._append_log(f"📥 已识别为最新中英底稿：{rp.name}")
                elif not self.comp_path_var.get().strip():
                    self.comp_path_var.set(str(rp))
                    self._append_log(f"📥 已填入诗歌定稿汇总：{rp.name}")
                elif not self.master_path_var.get().strip():
                    self.master_path_var.set(str(rp))
                    self._append_log(f"📥 已填入最新中英底稿：{rp.name}")
                else:
                    self._drop_into_titles([rp])
            elif rp.is_dir():
                if any(k in nm for k in ("输出", "output", "结果")):
                    self.out_dir_var.set(str(rp))
                    self._append_log(f"📥 已识别为输出目录：{rp.name}")
                elif any(k in nm for k in ("标you", "中英底稿", "最新底稿", "汇总稿")):
                    self.master_path_var.set(str(rp))
                    self._append_log(f"📥 已识别为最新中英底稿目录：{rp.name}")
                elif any(k in nm for k in ['神话', '总库', '七卷', '1-1-1', '中英底稿', '神话库', '定稿', '定稿库', '系列']):
                    self.lib_dir_var.set(str(rp))
                    self._append_log(f"📥 已识别为目标语种三语总库：{rp.name}")
                elif not self.master_path_var.get().strip():
                    self.master_path_var.set(str(rp))
                    self._append_log(f"📥 已填入最新中英底稿目录：{rp.name}")
                elif not self.lib_dir_var.get().strip():
                    self.lib_dir_var.set(str(rp))
                    self._append_log(f"📥 已填入目标语种三语总库：{rp.name}")
                else:
                    self.out_dir_var.set(str(rp))
                    self._append_log(f"📥 已填入输出目录：{rp.name}")

    def _drop_into_titles(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        loaded: List[str] = []
        for p in paths:
            rp = p.resolve()
            if rp.is_file() and rp.suffix.lower() in (".docx", ".txt"):
                try:
                    loaded.extend(parse_hymn_titles_file(rp))
                except Exception as ex:
                    self._append_log(f"⚠️ 读取诗歌题目文件失败（{rp.name}）：{ex}")
        if loaded:
            cur = self.titles_text.get("1.0", tk.END).strip()
            merged = parse_hymn_titles_multiline((cur + "\n" if cur else "") + "\n".join(loaded))
            self.titles_text.delete("1.0", tk.END)
            self.titles_text.insert("1.0", "\n".join(merged))
            self._update_titles_count()
            self._append_log(f"📥 已导入 {len(loaded)} 个诗歌题目（合并去重后共 {len(merged)} 首）。")

    def _drop_into_preshaded(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        for p in paths:
            if p.is_file() and p.suffix.lower() == ".docx":
                self.preshaded_path_var.set(str(p.resolve()))
                self._append_log(f"📥 已载入中英带底色诗歌选段汇总：{p.name}")
                return
        messagebox.showwarning("提示", "请拖入 .docx 格式的中英带底色诗歌选段汇总文档。")

    def _drop_into_comp(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        for p in paths:
            if p.is_file() and p.suffix.lower() == ".docx":
                self.comp_path_var.set(str(p.resolve()))
                self._append_log(f"📥 已载入诗歌定稿汇总：{p.name}")
                return
        messagebox.showwarning("提示", "请拖入 .docx 格式的诗歌定稿汇总文档。")

    def _drop_into_master(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        for p in paths:
            if p.is_dir() or (p.is_file() and p.suffix.lower() == ".docx"):
                self.master_path_var.set(str(p.resolve()))
                self._append_log(f"📥 已载入最新中英底稿：{p.name}")
                return
        messagebox.showwarning("提示", "请拖入 .docx 文件或包含中英底稿的文件夹。")

    def _drop_into_lib(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        for p in paths:
            target = p.resolve() if p.is_dir() else p.resolve().parent
            if target.is_dir():
                self.lib_dir_var.set(str(target))
                self._append_log(f"📥 已载入目标语种三语总库目录：{target}")
                return

    def _drop_into_out(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        for p in paths:
            target = p.resolve() if p.is_dir() else p.resolve().parent
            if target.is_dir():
                self.out_dir_var.set(str(target))
                self._append_log(f"📥 已设定输出保存目录：{target}")
                return

    # ---------------- State Management & Helpers ----------------

    def reset_state(self) -> None:
        """Clear previous run inputs & logs (called on tab auto-clear or manual reset)."""
        if self._running:
            return
        self._needs_autoclear = False
        self.preshaded_path_var.set("")
        self.comp_path_var.set("")
        self.master_path_var.set("")
        self.lib_dir_var.set("")
        self.out_dir_var.set("")
        self.date_var.set(datetime.now().strftime("%Y%m%d"))
        if hasattr(self, "titles_text"):
            self.titles_text.delete("1.0", tk.END)
        self._update_titles_count()
        self.progress_var.set(0.0)
        self.stage_var.set("状态：就绪（上次任务记录已自动清空，请设定新一批诗歌与目录）")
        self._clear_log()

    def on_parent_tab_switched(self) -> None:
        if not self._running and self._needs_autoclear:
            self.reset_state()

    def _consume_autoclear(self) -> None:
        if not self._running and self._needs_autoclear:
            self.reset_state()

    def _update_titles_count(self) -> None:
        if not hasattr(self, "titles_text"):
            return
        titles = parse_hymn_titles_multiline(self.titles_text.get("1.0", tk.END))
        self.titles_count_var.set(f"当前待排查：{len(titles)} 首诗歌")

    def _import_titles_file(self) -> None:
        p = filedialog.askopenfilename(filetypes=[("诗歌题目文件", "*.docx *.txt"), ("所有文件", "*.*")])
        if p:
            self._drop_into_titles([Path(p)])

    def _clear_titles(self) -> None:
        self._consume_autoclear()
        self.titles_text.delete("1.0", tk.END)
        self._update_titles_count()

    def _pick_file(self, var: tk.StringVar, filetypes: List[tuple[str, str]]) -> None:
        p = filedialog.askopenfilename(filetypes=filetypes)
        if p:
            self._consume_autoclear()
            var.set(p)
            self._save_app_settings()

    def _pick_dir(self, var: tk.StringVar) -> None:
        p = filedialog.askdirectory()
        if p:
            self._consume_autoclear()
            var.set(p)
            self._save_app_settings()

    def _open_last_output(self) -> None:
        target = self._last_out_dir or self.out_dir_var.get().strip()
        if target and Path(target).is_dir():
            open_path_in_os(target)
        else:
            messagebox.showinfo("提示", "请先选择或生成有效的输出目录。")

    def _clear_log(self) -> None:
        if hasattr(self, "log_box"):
            self.log_box.configure(state=tk.NORMAL)
            self.log_box.delete("1.0", tk.END)
            self.log_box.configure(state=tk.DISABLED)

    def _append_log(self, msg: str) -> None:
        def _do() -> None:
            if not hasattr(self, "log_box"):
                return
            append_semantic_log(self.log_box, msg)

        self._ui_after(_do)

    def _set_progress(self, pct: float, text: str) -> None:
        def _do() -> None:
            self.progress_var.set(max(0.0, min(100.0, float(pct))))
            self.stage_var.set(f"状态：{text}")

        self._ui_after(_do)

    def _set_busy(self, busy: bool) -> None:
        self._running = busy
        st = tk.DISABLED if busy else tk.NORMAL
        for btn in (self.btn_run, self.btn_bilingual):
            btn.configure(state=st)

    # ---------------- Execution ----------------

    def _start_run(self, force_bilingual_only: Optional[bool] = None) -> None:
        if self._running:
            return

        raw_titles = self.titles_text.get("1.0", tk.END).strip()
        titles_list = parse_hymn_titles_multiline(raw_titles)
        preshaded_p = self.preshaded_path_var.get().strip()
        comp_p = self.comp_path_var.get().strip()
        master_p = self.master_path_var.get().strip()
        lib_d = self.lib_dir_var.get().strip()
        out_d = self.out_dir_var.get().strip()

        bilingual_only = (
            bool(force_bilingual_only)
            if force_bilingual_only is not None
            else (self.run_mode_var.get() == "bilingual_only")
        )

        if not titles_list:
            messagebox.showwarning("必填项提示", "请输入或导入至少一个需要排查的诗歌题目（不能为空）。")
            return
        has_preshaded = bool(preshaded_p and Path(preshaded_p).is_file())
        has_comp = bool(comp_p and Path(comp_p).is_file())
        if not has_preshaded and has_comp and is_preshaded_hymn_summary_docx(comp_p):
            preshaded_p = comp_p
            comp_p = ""
            has_preshaded = True
            has_comp = False
        if not has_preshaded and not has_comp:
            messagebox.showwarning(
                "选段参照未填",
                "请在「中英带底色选段汇总 (.docx)」与「中文诗歌定稿汇总 (.docx)」中至少选择其一（两者为或者关系，不能同时为空）。",
            )
            return
        if not master_p or not Path(master_p).exists():
            messagebox.showwarning(
                "必填项不能为空",
                "请选择或拖入有效的「* 最新中英底稿 (文件/目录)」！\n\n"
                "说明：带底色选段汇总仅作选段与底色范围参照，必须通过最新中英底稿提取修订后的最新中英内容。",
            )
            return
        if not bilingual_only and (not lib_d or not Path(lib_d).is_dir()):
            messagebox.showwarning("必填项不能为空", "请选择或拖入有效的「* 目标语种三语总库目录」（不能为空）。")
            return
        if not out_d:
            messagebox.showwarning("必填项不能为空", "请选择或拖入「* 输出保存目录」（不能为空）。")
            return

        self._save_app_settings()
        self._last_out_dir = out_d

        want_ai = bool(self.enable_ai_var.get())
        keys = self.app._get_all_keys_list() if hasattr(self.app, "_get_all_keys_list") else []
        model = self.app._get_model_id() if hasattr(self.app, "_get_model_id") else "gemini-3.5-flash-lite"
        api_mode = self.app._get_api_mode_code() if hasattr(self.app, "_get_api_mode_code") else "auto"
        rot_mode = self.app._get_rotation_mode_code() if hasattr(self.app, "_get_rotation_mode_code") else "round_robin"
        pool: Any = ApiKeyPool(keys, rotation_mode=rot_mode) if (want_ai and keys) else ""

        lang_code = self._resolve_selected_lang_code()
        date_s = self.date_var.get().strip()
        doc_nm = self.doc_name_var.get().strip() or DEFAULT_HYMN_DOC_NAME
        dual_out = bool(self.dual_outputs_var.get())
        bal_cols = bool(self.balance_cols_var.get())
        write_rep = bool(self.write_report_var.get())

        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log(
            f"🚀 启动【诗歌改点排查：{'仅导出中英标浅蓝底稿' if bilingual_only else '一键生成三语改点稿'}】"
            f"（共 {len(titles_list)} 首题目）"
        )

        def _worker() -> None:
            try:
                res = run_hymn_revision_pipeline(
                    hymn_titles=titles_list,
                    compilation_docx=comp_p,
                    master_path=master_p,
                    output_dir=out_d,
                    library_dir=lib_d,
                    preshaded_summary_docx=preshaded_p,
                    export_bilingual_only=bilingual_only,
                    lang=lang_code,
                    doc_name=doc_nm,
                    dual_outputs=dual_out,
                    enable_ai=want_ai,
                    strict_ai=False,
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    balance_columns=bal_cols,
                    write_report=write_rep,
                    date_str=date_s,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )
                unm_list = res.get("unmatched_titles") or []
                unm_cnt = len(unm_list)
                warn_cnt = len(res.get("warnings") or [])
                unm_extra = ""
                if unm_list:
                    unm_names = "、".join(f"《{u.get('requested_title', '')}》" for u in unm_list[:8])
                    if res.get("used_preshaded_summary"):
                        unm_extra = f"\n\n⚠️ 带底色汇总稿中未找到该诗歌：{unm_names}\n请提供中文的诗歌汇总与最新中英底稿后再继续进行。"
                    else:
                        unm_extra = f"\n\n⚠️ 未找到严格匹配的诗歌：{unm_names}"
                if bilingual_only:
                    summary = (
                        f"两列中英标浅蓝底稿导出完成！\n"
                        f"命中诗歌：{res['matched_hymns_count']} 首（{res['matched_rows_count']} 个段落）\n"
                        f"未匹配题目：{unm_cnt} 首 | 提示/警告：{warn_cnt} 条\n"
                        f"文件：{Path(res['bilingual_docx_path']).name}{unm_extra}"
                    )
                else:
                    summary = (
                        f"三语诗歌改点稿生成完成！\n"
                        f"命中诗歌：{res['matched_hymns_count']} 首（{res['matched_rows_count']} 个段落）\n"
                        f"UP：{res['up_words']} 词 | RV：{res['rv_words']} 词\n"
                        f"未匹配题目：{unm_cnt} 首 | 提示/警告：{warn_cnt} 条\n"
                        f"共输出 {len(res['saved_files'])} 份文档。{unm_extra}"
                    )
                self._ui_after(lambda: setattr(self, "_needs_autoclear", True))
                self._ui_after(lambda s=summary: messagebox.showinfo("诗歌改点排查完成", s))
            except Exception as ex:
                self._append_log(f"❌ 执行失败：{ex}")
                self._ui_after(lambda err=str(ex): messagebox.showerror("执行失败", err))
            finally:
                self._ui_after(lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()
