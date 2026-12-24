"""
Modular GUI Tab for Movie Script & Quote Suite (场景 6 & 9):
  - Subtab 6A: 电影剧本排查神话 (Mode A 已有中文选段 .docx / Mode B 分行剧本 .xlsx)
  - Subtab 6B: 电影剧本圣经匹配 (电影剧本圣经经文提取与《圣经库》匹配)
  - Subtab 9A: 排查改编稿神话 (行级差异登记表)
  - Subtab 9B: 音频稿改点对比 (实质性改点双栏对比)
"""

from pathlib import Path
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Callable, Dict, List, Optional, Sequence, Set

from ai_client import ApiKeyPool, get_shared_key_pool
from lang_registry import AUTO_COMBO_LABEL, get_prioritized_combo_values, load_languages, resolve_combo_to_code
from movie_script_processor import (
    is_google_doc_or_sheet_url,
    run_adapted_script_diff_pipeline,
    run_audio_substantive_diff_pipeline,
    run_movie_classic_quotes_pipeline,
    run_movie_quotes_pipeline,
)
from security_utils import open_path_in_os
from sheets_reader import GoogleOAuthManager
from ui_theme import (
    SegmentedNotebookBar,
    ThemedProgressBar,
    append_semantic_log,
    make_primary_button,
    make_secondary_button,
    make_themed_drop_banner,
    style_semantic_log_widget,
)
import win_dnd as _win_dnd_mod

try:
    from ingest_tab_ui import GoogleOAuthDialog
except ImportError:
    GoogleOAuthDialog = None

_UI_FONT = "PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI"
_MONO_FONT = "Menlo" if sys.platform == "darwin" else "Consolas"
_PT_9 = 12 if sys.platform == "darwin" else 9


def _make_drop_banner(parent: tk.Misc, text: str, on_click: Callable[[], None]) -> tk.Frame:
    return make_themed_drop_banner(parent, text=text, on_click=on_click, group_key="media")


def _register_dnd_widget(dnd: Any, widget: tk.Misc, callback: Callable[[List[Path]], None]) -> None:
    """Safely bind drag-and-drop using either `win_dnd.register_drop_target` or `dnd.register_target`."""
    reg_fn = getattr(_win_dnd_mod, "register_drop_target", None)
    if callable(reg_fn):
        try:
            reg_fn(dnd, widget, callback)
            return
        except Exception:
            pass
    if dnd is not None and callable(getattr(dnd, "register_target", None)):
        try:
            dnd.register_target(widget, callback)
        except Exception:
            pass


class MovieSuiteTabPanel:
    """
    Self-contained controller & UI panel for Movie Script & Quote Suite (6A / 6B / 9A / 9B),
    mounted inside `app_gui.ScatteredRevisionApp`.
    """

    def __init__(self, app: Any, parent: ttk.Frame):
        self.app = app
        self.parent = parent
        self._running = False
        self._last_out_dir = ""
        self._subtab_needs_autoclear: Set[int] = set()
        self._last_sub_idx: int = 0

        cfg = getattr(app, "settings", {}) or {}
        enc_oauth = str(
            cfg.get("movie_google_oauth_dpapi")
            or cfg.get("ing_google_oauth_dpapi")
            or cfg.get("hymn_ing_google_oauth_dpapi")
            or ""
        )
        self.oauth = GoogleOAuthManager.from_dpapi_token(enc_oauth)
        self.oauth_status_var = tk.StringVar(value="")

        # 6A Vars (task paths always start clean)
        self.m6a_script_var = tk.StringVar(value="")
        self.m6a_lib_var = tk.StringVar(value="")
        self.m6a_out_var = tk.StringVar(value="")
        self.m6a_mode_var = tk.StringVar(value=str(cfg.get("movie_6a_mode", "auto")))
        self.m6a_lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.m6a_export_tri_var = tk.BooleanVar(value=bool(cfg.get("movie_6a_export_tri", True)))
        self.m6a_run_rev_var = tk.BooleanVar(value=bool(cfg.get("movie_6a_run_rev", False)))
        self.m6a_enable_ai_var = tk.BooleanVar(value=bool(cfg.get("movie_6a_enable_ai", True)))
        self.m6a_rev_lib_var = tk.StringVar(value="")

        # 6B Vars
        self.m6b_script_var = tk.StringVar(value="")
        self.m6b_quote_lib_var = tk.StringVar(value="")
        self.m6b_out_var = tk.StringVar(value="")
        self.m6b_sent_extract_var = tk.BooleanVar(value=bool(cfg.get("movie_6b_sent_extract", True)))

        # 9A Vars (default columns E / F / J)
        self.m9a_script_var = tk.StringVar(value="")
        self.m9a_lib_var = tk.StringVar(value="")
        self.m9a_out_var = tk.StringVar(value="")
        self.m9a_cn_col_var = tk.StringVar(value=str(cfg.get("movie_9a_cn_col", "E")))
        self.m9a_en_col_var = tk.StringVar(value=str(cfg.get("movie_9a_en_col", "F")))
        self.m9a_tgt_col_var = tk.StringVar(value=str(cfg.get("movie_9a_tgt_col", "J")))

        # 9B Vars
        self.m9b_script_var = tk.StringVar(value="")
        self.m9b_lib_var = tk.StringVar(value="")
        self.m9b_out_var = tk.StringVar(value="")
        self.m9b_ignore_punct_var = tk.BooleanVar(value=bool(cfg.get("movie_9b_ignore_punct", True)))
        # 外文三语稿总库为固定参考库：持久化保存，重置子页时不清空
        self.m9b_trilingual_lib_var = tk.StringVar(value=str(cfg.get("movie_9b_trilingual_lib", "") or ""))
        self.m9b_export_para_docs_var = tk.BooleanVar(value=bool(cfg.get("movie_9b_export_para_docs", True)))

        # Shared status & progress
        self.progress_var = tk.DoubleVar(value=0.0)
        self.stage_var = tk.StringVar(value="状态：就绪（支持直接输入 Google 表格/文档/云端 Word 链接，或拖入本地 .xlsx/.docx；自动兼容繁体剧本）")

        self._refresh_oauth_label()
        self._build_ui()

    def export_settings_dict(self) -> Dict[str, Any]:
        out: Dict[str, Any] = {
            "movie_6a_mode": self.m6a_mode_var.get(),
            "movie_6a_export_tri": bool(self.m6a_export_tri_var.get()),
            "movie_6a_run_rev": bool(self.m6a_run_rev_var.get()),
            "movie_6a_enable_ai": bool(self.m6a_enable_ai_var.get()),
            "movie_6b_sent_extract": bool(self.m6b_sent_extract_var.get()),
            "movie_9a_cn_col": self.m9a_cn_col_var.get().strip() or "E",
            "movie_9a_en_col": self.m9a_en_col_var.get().strip() or "F",
            "movie_9a_tgt_col": self.m9a_tgt_col_var.get().strip() or "J",
            "movie_9b_ignore_punct": bool(self.m9b_ignore_punct_var.get()),
            "movie_9b_trilingual_lib": self.m9b_trilingual_lib_var.get().strip().strip("\"'"),
            "movie_9b_export_para_docs": bool(self.m9b_export_para_docs_var.get()),
        }
        if self.oauth.has_client_config or self.oauth.is_authorized:
            tok = self.oauth.to_dpapi_token()
            out["movie_google_oauth_dpapi"] = tok
        return out

    def _get_effective_oauth(self) -> GoogleOAuthManager:
        if self.oauth.is_authorized:
            return self.oauth
        for attr in ("ingest_panel", "hymn_ingest_panel", "ingest_tab_panel", "hymn_ingest_tab_panel"):
            pnl = getattr(self.app, attr, None)
            cand = getattr(pnl, "oauth", None)
            if isinstance(cand, GoogleOAuthManager) and cand.is_authorized:
                return cand
        return self.oauth

    def _refresh_oauth_label(self) -> None:
        eff = self._get_effective_oauth()
        if eff.is_authorized:
            who = eff.user_email or "已授权账户"
            self.oauth_status_var.set(f"Google 已授权：{who}（支持受限/公开 Google 表格、文档与云端 Word）")
        else:
            self.oauth_status_var.set("公开 Google 表格/文档/云端 Word 链接可直接粘贴读取；受限链接可点左侧授权")

    def _open_oauth_dialog(self) -> None:
        if GoogleOAuthDialog is None:
            messagebox.showinfo("提示", "当前环境未加载 GoogleOAuthDialog 模块。")
            return

        def _on_updated() -> None:
            self._refresh_oauth_label()
            self._save_app_settings()

        GoogleOAuthDialog(self.parent.winfo_toplevel(), self.oauth, _on_updated)

    def _save_app_settings(self) -> None:
        if hasattr(self.app, "_save_settings"):
            try:
                self.app._save_settings()
            except Exception:
                pass

    def _ui_after(self, fn: Callable[[], None]) -> None:
        root = getattr(self.app, "root", None)
        target = root if root is not None else self.parent
        target.after(0, fn)

    def _get_lang_combo_values(self) -> List[str]:
        langs = getattr(self.app, "languages", None) or load_languages()
        recent = getattr(self.app, "recent_langs", None) or []
        favs = getattr(self.app, "favorite_langs", None) or []
        return get_prioritized_combo_values(langs, recent_codes=recent, favorite_codes=favs)

    def _resolve_lang_code(self, disp_val: str) -> str:
        langs = getattr(self.app, "languages", None) or load_languages()
        return resolve_combo_to_code(disp_val, langs)

    def _build_ui(self) -> None:
        pw = ttk.Panedwindow(self.parent, orient=tk.VERTICAL)
        pw.pack(fill=tk.BOTH, expand=True)

        top_box = ttk.Frame(pw)
        bot_box = ttk.Frame(pw)
        pw.add(top_box, weight=3)
        pw.add(bot_box, weight=2)

        g_bar = ttk.Frame(top_box)
        g_bar.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(g_bar, text="🔑 Google 授权", command=self._open_oauth_dialog).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Label(g_bar, textvariable=self.oauth_status_var, foreground="#0369a1").pack(side=tk.LEFT)

        self.sub_nb = ttk.Notebook(top_box)

        tab_6a = ttk.Frame(self.sub_nb, padding=10)
        tab_6b = ttk.Frame(self.sub_nb, padding=10)
        tab_9a = ttk.Frame(self.sub_nb, padding=10)
        tab_9b = ttk.Frame(self.sub_nb, padding=10)

        self.sub_nb.add(tab_6a, text="  6A 电影剧本排查神话  ")
        self.sub_nb.add(tab_6b, text="  6B 电影剧本圣经匹配  ")
        self.sub_nb.add(tab_9a, text="  9A 排查改编稿神话  ")
        self.sub_nb.add(tab_9b, text="  9B 音频稿改点对比  ")
        self.sub_nb.bind("<<NotebookTabChanged>>", self._on_subtab_switched)

        self.seg_bar = SegmentedNotebookBar(top_box, self.sub_nb, group_key="media")
        self.seg_bar.pack(fill=tk.X, pady=(0, 4))
        self.sub_nb.pack(fill=tk.BOTH, expand=True)

        self._build_6a_tab(tab_6a)
        self._build_6b_tab(tab_6b)
        self._build_9a_tab(tab_9a)
        self._build_9b_tab(tab_9b)

        bot_card = ttk.LabelFrame(bot_box, style="Media.TLabelframe", text=" 剧本排查、匹配进度与实时日志 ", padding=8)
        bot_card.pack(fill=tk.BOTH, expand=True, pady=(4, 0))

        self.pct_timer_var = tk.StringVar(value="0%")
        prog_row = ttk.Frame(bot_card)
        prog_row.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(prog_row, textvariable=self.stage_var, foreground="#6d28d9", font=(_UI_FONT, _PT_9, "bold")).pack(side=tk.LEFT)
        self.open_out_btn = make_secondary_button(prog_row, text="📂 打开输出目录", group_key="media", padx=10, pady=3, command=self._open_last_output)
        self.open_out_btn.pack(side=tk.RIGHT)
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

    # ---------------- 6A UI ----------------

    def _build_6a_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self.drop_6a = _make_drop_banner(
            parent,
            "📥 支持粘贴 Google 表格/文档/云端 Word 链接，或拖入繁体/简体剧本 .xlsx/.docx、神话总库、输出目录",
            lambda: self._pick_file(self.m6a_script_var, [("剧本/选段", "*.xlsx *.docx")], 0),
        )
        self.drop_6a.grid(row=0, column=0, columnspan=3, sticky=tk.EW, pady=(0, 6))

        self.lbl_6a_script = ttk.Label(parent, text="电影剧本/选段 (文件或 Google 链接)：")
        self.lbl_6a_script.grid(row=1, column=0, sticky=tk.W, pady=3)
        self.ent_6a_script = ttk.Entry(parent, textvariable=self.m6a_script_var)
        self.ent_6a_script.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(
            parent,
            text="选择文件",
            width=14,
            command=lambda: self._pick_file(self.m6a_script_var, [("剧本/选段", "*.xlsx *.docx")], 0),
        ).grid(row=1, column=2, sticky=tk.W)

        self.lbl_6a_lib = ttk.Label(parent, text="最新中英/三语总库：")
        self.lbl_6a_lib.grid(row=2, column=0, sticky=tk.W, pady=3)
        self.ent_6a_lib = ttk.Entry(parent, textvariable=self.m6a_lib_var)
        self.ent_6a_lib.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=3)
        b_6a_lib = ttk.Frame(parent)
        b_6a_lib.grid(row=2, column=2, sticky=tk.W)
        ttk.Button(b_6a_lib, text="选文件", width=7, command=lambda: self._pick_file(self.m6a_lib_var, [("Word", "*.docx")], 0)).pack(side=tk.LEFT, padx=(0, 3))
        ttk.Button(b_6a_lib, text="选目录", width=7, command=lambda: self._pick_dir(self.m6a_lib_var, 0)).pack(side=tk.LEFT)

        self.lbl_6a_out = ttk.Label(parent, text="输出目录：")
        self.lbl_6a_out.grid(row=3, column=0, sticky=tk.W, pady=3)
        self.ent_6a_out = ttk.Entry(parent, textvariable=self.m6a_out_var)
        self.ent_6a_out.grid(row=3, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=lambda: self._pick_dir(self.m6a_out_var, 0)).grid(row=3, column=2, sticky=tk.W)

        opt_row = ttk.Frame(parent)
        opt_row.grid(row=4, column=0, columnspan=3, sticky=tk.EW, pady=4)
        ttk.Label(opt_row, text="输入模式：").pack(side=tk.LEFT)
        ttk.Radiobutton(opt_row, text="自动识别", value="auto", variable=self.m6a_mode_var, command=self._save_app_settings).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(opt_row, text="Mode A (中文选段 .docx)", value="docx", variable=self.m6a_mode_var, command=self._save_app_settings).pack(side=tk.LEFT, padx=4)
        ttk.Radiobutton(opt_row, text="Mode B (电影分行 .xlsx)", value="xlsx", variable=self.m6a_mode_var, command=self._save_app_settings).pack(side=tk.LEFT, padx=4)

        ttk.Label(opt_row, text="目标语种：").pack(side=tk.LEFT, padx=(12, 4))
        self.m6a_lang_cb = ttk.Combobox(opt_row, textvariable=self.m6a_lang_var, values=self._get_lang_combo_values(), width=26, state="readonly")
        self.m6a_lang_cb.pack(side=tk.LEFT)

        opt_row2 = ttk.Frame(parent)
        opt_row2.grid(row=5, column=0, columnspan=3, sticky=tk.EW, pady=2)
        ttk.Checkbutton(
            opt_row2,
            text="🤖 AI 精准对齐中英/外文标色（复用系统设置密钥池；局部选段必须有效 Key）",
            variable=self.m6a_enable_ai_var,
            command=self._save_app_settings,
        ).grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=1)
        ttk.Checkbutton(
            opt_row2,
            text="若总库为三语，同步导出带外文参考稿",
            variable=self.m6a_export_tri_var,
            command=self._save_app_settings,
        ).grid(row=1, column=0, sticky=tk.W, padx=(0, 18), pady=1)
        ttk.Checkbutton(
            opt_row2,
            text="匹配后一键执行「零散改点整理」",
            variable=self.m6a_run_rev_var,
            command=self._save_app_settings,
        ).grid(row=1, column=1, sticky=tk.W, pady=1)

        self.lbl_6a_rev_lib = ttk.Label(parent, text="可选：零散改点三语总库目录（若上方已选三语库可留空）：")
        self.lbl_6a_rev_lib.grid(row=6, column=0, sticky=tk.W, pady=3)
        self.ent_6a_rev_lib = ttk.Entry(parent, textvariable=self.m6a_rev_lib_var)
        self.ent_6a_rev_lib.grid(row=6, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=lambda: self._pick_dir(self.m6a_rev_lib_var, 0)).grid(row=6, column=2, sticky=tk.W)

        act_row = ttk.Frame(parent)
        act_row.grid(row=7, column=0, columnspan=3, sticky=tk.EW, pady=(8, 2))
        self.btn_6a_run = make_primary_button(
            act_row,
            text="🚀 开始电影剧本排查神话（生成 #DDEBF7 标色底稿）",
            group_key="media",
            command=self._run_6a,
        )
        self.btn_6a_run.pack(side=tk.LEFT, fill=tk.X, expand=True)

    # ---------------- 6B UI ----------------

    def _build_6b_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self.drop_6b = _make_drop_banner(
            parent,
            "📥 支持粘贴 Google 表格/文档/云端文件链接，或拖入电影剧本 (.xlsx/.docx)、《圣经库》与输出目录",
            lambda: self._pick_file(self.m6b_script_var, [("剧本", "*.xlsx *.docx")], 1),
        )
        self.drop_6b.grid(row=0, column=0, columnspan=3, sticky=tk.EW, pady=(0, 6))

        self.lbl_6b_script = ttk.Label(parent, text="电影剧本 (文件或 Google 链接)：")
        self.lbl_6b_script.grid(row=1, column=0, sticky=tk.W, pady=3)
        self.ent_6b_script = ttk.Entry(parent, textvariable=self.m6b_script_var)
        self.ent_6b_script.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择文件", width=14, command=lambda: self._pick_file(self.m6b_script_var, [("剧本", "*.xlsx *.docx")], 1)).grid(row=1, column=2, sticky=tk.W)

        self.lbl_6b_lib = ttk.Label(parent, text="目标语种《圣经库》(文件或 Google 链接)：")
        self.lbl_6b_lib.grid(row=2, column=0, sticky=tk.W, pady=3)
        self.ent_6b_lib = ttk.Entry(parent, textvariable=self.m6b_quote_lib_var)
        self.ent_6b_lib.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择文件", width=14, command=lambda: self._pick_file(self.m6b_quote_lib_var, [("圣经库", "*.xlsx *.docx")], 1)).grid(row=2, column=2, sticky=tk.W)

        self.lbl_6b_out = ttk.Label(parent, text="输出目录：")
        self.lbl_6b_out.grid(row=3, column=0, sticky=tk.W, pady=3)
        self.ent_6b_out = ttk.Entry(parent, textvariable=self.m6b_out_var)
        self.ent_6b_out.grid(row=3, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=lambda: self._pick_dir(self.m6b_out_var, 1)).grid(row=3, column=2, sticky=tk.W)

        opt = ttk.Frame(parent)
        opt.grid(row=4, column=0, columnspan=3, sticky=tk.EW, pady=4)
        ttk.Checkbutton(
            opt,
            text="遇到「库比中文多」且句数可一对一对齐时，自动尝试句级精确截取（并保留完整圣经库参考）",
            variable=self.m6b_sent_extract_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT)

        act = ttk.Frame(parent)
        act.grid(row=5, column=0, columnspan=3, sticky=tk.EW, pady=(8, 2))
        self.btn_6b_run = make_primary_button(
            act,
            text="📖 提取圣经经文并匹配《圣经库》（导出 .xlsx + 3列 .docx）",
            group_key="media",
            command=self._run_6b,
        )
        self.btn_6b_run.pack(side=tk.LEFT, fill=tk.X, expand=True)

    # ---------------- 9A UI ----------------

    def _build_9a_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self.drop_9a = _make_drop_banner(
            parent,
            "📥 支持粘贴 Google 表格/文档/云端 Word 链接，或拖入繁体/简体改编稿剧本 (.xlsx/.docx)、最新三语总库目录与输出目录",
            lambda: self._pick_file(self.m9a_script_var, [("剧本", "*.xlsx *.docx")], 2),
        )
        self.drop_9a.grid(row=0, column=0, columnspan=3, sticky=tk.EW, pady=(0, 6))

        self.lbl_9a_script = ttk.Label(parent, text="改编稿剧本 (文件或 Google 链接)：")
        self.lbl_9a_script.grid(row=1, column=0, sticky=tk.W, pady=3)
        self.ent_9a_script = ttk.Entry(parent, textvariable=self.m9a_script_var)
        self.ent_9a_script.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择文件", width=14, command=lambda: self._pick_file(self.m9a_script_var, [("剧本", "*.xlsx *.docx")], 2)).grid(row=1, column=2, sticky=tk.W)

        self.lbl_9a_lib = ttk.Label(parent, text="最新三语总库目录：")
        self.lbl_9a_lib.grid(row=2, column=0, sticky=tk.W, pady=3)
        self.ent_9a_lib = ttk.Entry(parent, textvariable=self.m9a_lib_var)
        self.ent_9a_lib.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=lambda: self._pick_dir(self.m9a_lib_var, 2)).grid(row=2, column=2, sticky=tk.W)

        self.lbl_9a_out = ttk.Label(parent, text="输出目录：")
        self.lbl_9a_out.grid(row=3, column=0, sticky=tk.W, pady=3)
        self.ent_9a_out = ttk.Entry(parent, textvariable=self.m9a_out_var)
        self.ent_9a_out.grid(row=3, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=lambda: self._pick_dir(self.m9a_out_var, 2)).grid(row=3, column=2, sticky=tk.W)

        col_row = ttk.Frame(parent)
        col_row.grid(row=4, column=0, columnspan=3, sticky=tk.EW, pady=(4, 2))
        ttk.Label(col_row, text="识别列设置（默认 E / F / J，可填列字母或留空按表头自动识别）：").pack(side=tk.LEFT)
        ttk.Label(col_row, text="中文列").pack(side=tk.LEFT, padx=(8, 2))
        e_cn = ttk.Entry(col_row, textvariable=self.m9a_cn_col_var, width=6)
        e_cn.pack(side=tk.LEFT)
        e_cn.bind("<FocusOut>", lambda _e: self._save_app_settings())
        ttk.Label(col_row, text="英文列").pack(side=tk.LEFT, padx=(10, 2))
        e_en = ttk.Entry(col_row, textvariable=self.m9a_en_col_var, width=6)
        e_en.pack(side=tk.LEFT)
        e_en.bind("<FocusOut>", lambda _e: self._save_app_settings())
        ttk.Label(col_row, text="外文列").pack(side=tk.LEFT, padx=(10, 2))
        e_tg = ttk.Entry(col_row, textvariable=self.m9a_tgt_col_var, width=6)
        e_tg.pack(side=tk.LEFT)
        e_tg.bind("<FocusOut>", lambda _e: self._save_app_settings())
        ttk.Button(
            col_row,
            text="恢复默认 (E/F/J)",
            command=self._reset_9a_cols,
        ).pack(side=tk.LEFT, padx=(10, 0))

        ttk.Label(
            parent,
            text="说明：兼容繁体剧本；自动跳过 you/you(s)/you(pl)/you(s)'ve 与台词引语前缀、引号包裹等非实质性差异。",
            foreground="#475569",
        ).grid(row=5, column=0, columnspan=3, sticky=tk.W, pady=2)

        act = ttk.Frame(parent)
        act.grid(row=6, column=0, columnspan=3, sticky=tk.EW, pady=(8, 2))
        self.btn_9a_run = make_primary_button(
            act,
            text="📋 开始逐行排查并导出《改编稿神话改动登记表》",
            group_key="media",
            command=self._run_9a,
        )
        self.btn_9a_run.pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _reset_9a_cols(self) -> None:
        self.m9a_cn_col_var.set("E")
        self.m9a_en_col_var.set("F")
        self.m9a_tgt_col_var.set("J")
        self._save_app_settings()

    # ---------------- 9B UI ----------------

    def _build_9b_tab(self, parent: ttk.Frame) -> None:
        parent.columnconfigure(1, weight=1)
        self.drop_9b = _make_drop_banner(
            parent,
            "📥 支持粘贴 Google 表格/文档/云端 Word 链接，或拖入音频稿剧本 (.xlsx/.docx)、最新总库目录、外文三语稿总库与输出目录",
            lambda: self._pick_file(self.m9b_script_var, [("剧本", "*.xlsx *.docx")], 3),
        )
        self.drop_9b.grid(row=0, column=0, columnspan=3, sticky=tk.EW, pady=(0, 6))

        self.lbl_9b_script = ttk.Label(parent, text="音频稿剧本 (文件或 Google 链接)：")
        self.lbl_9b_script.grid(row=1, column=0, sticky=tk.W, pady=3)
        self.ent_9b_script = ttk.Entry(parent, textvariable=self.m9b_script_var)
        self.ent_9b_script.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择文件", width=14, command=lambda: self._pick_file(self.m9b_script_var, [("剧本", "*.xlsx *.docx")], 3)).grid(row=1, column=2, sticky=tk.W)

        self.lbl_9b_lib = ttk.Label(parent, text="最新总库目录：")
        self.lbl_9b_lib.grid(row=2, column=0, sticky=tk.W, pady=3)
        self.ent_9b_lib = ttk.Entry(parent, textvariable=self.m9b_lib_var)
        self.ent_9b_lib.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=lambda: self._pick_dir(self.m9b_lib_var, 3)).grid(row=2, column=2, sticky=tk.W)

        self.lbl_9b_tri_lib = ttk.Label(parent, text="外文三语稿总库（可选）：")
        self.lbl_9b_tri_lib.grid(row=3, column=0, sticky=tk.W, pady=3)
        self.ent_9b_tri_lib = ttk.Entry(parent, textvariable=self.m9b_trilingual_lib_var)
        self.ent_9b_tri_lib.grid(row=3, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=self._pick_9b_trilingual_lib).grid(row=3, column=2, sticky=tk.W)

        self.lbl_9b_out = ttk.Label(parent, text="输出目录：")
        self.lbl_9b_out.grid(row=4, column=0, sticky=tk.W, pady=3)
        self.ent_9b_out = ttk.Entry(parent, textvariable=self.m9b_out_var)
        self.ent_9b_out.grid(row=4, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(parent, text="选择目录", width=14, command=lambda: self._pick_dir(self.m9b_out_var, 3)).grid(row=4, column=2, sticky=tk.W)

        opt = ttk.Frame(parent)
        opt.grid(row=5, column=0, columnspan=3, sticky=tk.EW, pady=4)
        ttk.Checkbutton(
            opt,
            text="过滤纯标点/引号/空格/大小写差异（仅保留实质性英文改点供英文组审核）",
            variable=self.m9b_ignore_punct_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT)

        opt2 = ttk.Frame(parent)
        opt2.grid(row=6, column=0, columnspan=3, sticky=tk.EW, pady=2)
        ttk.Checkbutton(
            opt2,
            text="同步导出 2 份用到段落 Word（中英底稿段落标色版 / 对应三语稿段落标色版；按零散改点黄=改句、青=重译标色）",
            variable=self.m9b_export_para_docs_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT)

        act = ttk.Frame(parent)
        act.grid(row=7, column=0, columnspan=3, sticky=tk.EW, pady=(8, 2))
        self.btn_9b_run = make_primary_button(
            act,
            text="🎙️ 开始对比并导出《音频稿实质性改点对比表》",
            group_key="media",
            command=self._run_9b,
        )
        self.btn_9b_run.pack(side=tk.LEFT, fill=tk.X, expand=True)

    # ---------------- Reset & Auto-clear ----------------

    def reset_state(self) -> None:
        """Clear all task paths, logs, and progress across all 4 subtabs."""
        self.reset_subtab(None)

    def reset_subtab(self, sub_idx: Optional[int] = None) -> None:
        targets = (0, 1, 2, 3) if sub_idx is None else (sub_idx,)
        if 0 in targets:
            self.m6a_script_var.set("")
            self.m6a_lib_var.set("")
            self.m6a_out_var.set("")
            self.m6a_rev_lib_var.set("")
            self.m6a_lang_var.set(AUTO_COMBO_LABEL)
            self._subtab_needs_autoclear.discard(0)
        if 1 in targets:
            self.m6b_script_var.set("")
            self.m6b_quote_lib_var.set("")
            self.m6b_out_var.set("")
            self._subtab_needs_autoclear.discard(1)
        if 2 in targets:
            self.m9a_script_var.set("")
            self.m9a_lib_var.set("")
            self.m9a_out_var.set("")
            self._subtab_needs_autoclear.discard(2)
        if 3 in targets:
            self.m9b_script_var.set("")
            self.m9b_lib_var.set("")
            self.m9b_out_var.set("")
            self._subtab_needs_autoclear.discard(3)
        self.progress_var.set(0.0)
        self.stage_var.set("状态：就绪（上次任务记录已自动清空）")
        if hasattr(self, "log_box"):
            self.log_box.configure(state=tk.NORMAL)
            self.log_box.delete("1.0", tk.END)
            self.log_box.configure(state=tk.DISABLED)

    def on_parent_tab_switched(self) -> None:
        if self._running or not self._subtab_needs_autoclear:
            return
        for s_idx in list(self._subtab_needs_autoclear):
            self.reset_subtab(s_idx)

    def _consume_autoclear(self, sub_idx: int) -> None:
        if not self._running and sub_idx in self._subtab_needs_autoclear:
            self.reset_subtab(sub_idx)

    def _on_subtab_switched(self, _event: Any = None) -> None:
        try:
            cur = int(self.sub_nb.index(self.sub_nb.select()))
        except Exception:
            return
        prev = self._last_sub_idx
        self._last_sub_idx = cur
        if not self._running:
            if prev != cur and prev in self._subtab_needs_autoclear:
                self.reset_subtab(prev)
            if cur in self._subtab_needs_autoclear:
                self.reset_subtab(cur)

    # ---------------- Drag & Drop ----------------

    def register_dnd_targets(self, dnd: Any) -> None:
        bindings = [
            (self.lbl_6a_script, lambda ps: self._drop_file(ps, self.m6a_script_var, (".xlsx", ".docx"), 0, "电影剧本/选段")),
            (self.ent_6a_script, lambda ps: self._drop_file(ps, self.m6a_script_var, (".xlsx", ".docx"), 0, "电影剧本/选段")),
            (self.lbl_6a_lib, lambda ps: self._drop_file_or_dir(ps, self.m6a_lib_var, 0, "神话总库")),
            (self.ent_6a_lib, lambda ps: self._drop_file_or_dir(ps, self.m6a_lib_var, 0, "神话总库")),
            (self.lbl_6a_out, lambda ps: self._drop_dir(ps, self.m6a_out_var, 0, "输出目录")),
            (self.ent_6a_out, lambda ps: self._drop_dir(ps, self.m6a_out_var, 0, "输出目录")),
            (self.lbl_6a_rev_lib, lambda ps: self._drop_dir(ps, self.m6a_rev_lib_var, 0, "三语总库")),
            (self.ent_6a_rev_lib, lambda ps: self._drop_dir(ps, self.m6a_rev_lib_var, 0, "三语总库")),
            (self.drop_6a, lambda ps: self._smart_drop_subtab(0, ps)),

            (self.lbl_6b_script, lambda ps: self._drop_file(ps, self.m6b_script_var, (".xlsx", ".docx"), 1, "电影剧本")),
            (self.ent_6b_script, lambda ps: self._drop_file(ps, self.m6b_script_var, (".xlsx", ".docx"), 1, "电影剧本")),
            (self.lbl_6b_lib, lambda ps: self._drop_file(ps, self.m6b_quote_lib_var, (".xlsx", ".docx"), 1, "《圣经库》")),
            (self.ent_6b_lib, lambda ps: self._drop_file(ps, self.m6b_quote_lib_var, (".xlsx", ".docx"), 1, "《圣经库》")),
            (self.lbl_6b_out, lambda ps: self._drop_dir(ps, self.m6b_out_var, 1, "输出目录")),
            (self.ent_6b_out, lambda ps: self._drop_dir(ps, self.m6b_out_var, 1, "输出目录")),
            (self.drop_6b, lambda ps: self._smart_drop_subtab(1, ps)),

            (self.lbl_9a_script, lambda ps: self._drop_file(ps, self.m9a_script_var, (".xlsx", ".docx"), 2, "改编稿剧本")),
            (self.ent_9a_script, lambda ps: self._drop_file(ps, self.m9a_script_var, (".xlsx", ".docx"), 2, "改编稿剧本")),
            (self.lbl_9a_lib, lambda ps: self._drop_dir(ps, self.m9a_lib_var, 2, "三语总库")),
            (self.ent_9a_lib, lambda ps: self._drop_dir(ps, self.m9a_lib_var, 2, "三语总库")),
            (self.lbl_9a_out, lambda ps: self._drop_dir(ps, self.m9a_out_var, 2, "输出目录")),
            (self.ent_9a_out, lambda ps: self._drop_dir(ps, self.m9a_out_var, 2, "输出目录")),
            (self.drop_9a, lambda ps: self._smart_drop_subtab(2, ps)),

            (self.lbl_9b_script, lambda ps: self._drop_file(ps, self.m9b_script_var, (".xlsx", ".docx"), 3, "音频稿剧本")),
            (self.ent_9b_script, lambda ps: self._drop_file(ps, self.m9b_script_var, (".xlsx", ".docx"), 3, "音频稿剧本")),
            (self.lbl_9b_lib, lambda ps: self._drop_dir(ps, self.m9b_lib_var, 3, "最新总库")),
            (self.ent_9b_lib, lambda ps: self._drop_dir(ps, self.m9b_lib_var, 3, "最新总库")),
            (self.lbl_9b_tri_lib, self._drop_9b_trilingual_lib),
            (self.ent_9b_tri_lib, self._drop_9b_trilingual_lib),
            (self.lbl_9b_out, lambda ps: self._drop_dir(ps, self.m9b_out_var, 3, "输出目录")),
            (self.ent_9b_out, lambda ps: self._drop_dir(ps, self.m9b_out_var, 3, "输出目录")),
            (self.drop_9b, lambda ps: self._smart_drop_subtab(3, ps)),
        ]
        for w, cb in bindings:
            _register_dnd_widget(dnd, w, cb)

    def handle_fallback_drop(self, paths: Sequence[Path]) -> None:
        try:
            cur_sub = int(self.sub_nb.index(self.sub_nb.select()))
        except Exception:
            cur_sub = 0
        self._smart_drop_subtab(cur_sub, paths)

    def _drop_file(self, paths: Sequence[Path], var: tk.StringVar, exts: Sequence[str], sub_i: int, label: str) -> None:
        self._consume_autoclear(sub_i)
        for p in paths:
            if p.is_file() and p.suffix.lower() in exts:
                var.set(str(p.resolve()))
                self._append_log(f"📥 已填入{label}：{p.name}")
                return
        messagebox.showwarning("提示", f"请拖入 {', '.join(exts)} 格式文件至「{label}」。")

    def _drop_file_or_dir(self, paths: Sequence[Path], var: tk.StringVar, sub_i: int, label: str) -> None:
        self._consume_autoclear(sub_i)
        for p in paths:
            if p.is_dir() or (p.is_file() and p.suffix.lower() == ".docx"):
                var.set(str(p.resolve()))
                self._append_log(f"📥 已填入{label}：{p.name}")
                return

    def _drop_dir(self, paths: Sequence[Path], var: tk.StringVar, sub_i: int, label: str) -> None:
        self._consume_autoclear(sub_i)
        for p in paths:
            tgt = p.resolve() if p.is_dir() else p.resolve().parent
            if tgt.is_dir():
                var.set(str(tgt))
                self._append_log(f"📥 已填入{label}：{tgt}")
                return

    def _smart_drop_subtab(self, sub_i: int, paths: Sequence[Path]) -> None:
        self._consume_autoclear(sub_i)
        for p in paths:
            rp = p.resolve()
            nm = rp.name.lower()
            if rp.is_file() and rp.suffix.lower() == ".json":
                try:
                    info = self.oauth.import_json_file(rp)
                    self._refresh_oauth_label()
                    self._save_app_settings()
                    self._append_log(f"🔑 已导入 Google OAuth JSON：{info['filename']}")
                    continue
                except Exception as ex:
                    messagebox.showerror("JSON 授权文件导入失败", str(ex))
                    continue
            if sub_i == 0:
                if rp.is_dir():
                    if any(k in nm for k in ("输出", "output", "结果")):
                        self.m6a_out_var.set(str(rp))
                    else:
                        self.m6a_lib_var.set(str(rp))
                elif rp.suffix.lower() == ".xlsx":
                    self.m6a_script_var.set(str(rp))
                elif rp.suffix.lower() == ".docx":
                    if any(k in nm for k in ['话在肉身', '神的显现', '总库', '全宇']):
                        self.m6a_lib_var.set(str(rp))
                    elif not self.m6a_script_var.get().strip():
                        self.m6a_script_var.set(str(rp))
                    else:
                        self.m6a_lib_var.set(str(rp))
            elif sub_i == 1:
                if rp.is_dir():
                    self.m6b_out_var.set(str(rp))
                elif rp.suffix.lower() in (".xlsx", ".docx"):
                    if any(k in nm for k in ['圣经', '经文', 'bible']):
                        self.m6b_quote_lib_var.set(str(rp))
                    elif not self.m6b_script_var.get().strip():
                        self.m6b_script_var.set(str(rp))
                    else:
                        self.m6b_quote_lib_var.set(str(rp))
            elif sub_i == 2:
                if rp.is_dir():
                    if any(k in nm for k in ("输出", "output", "结果")):
                        self.m9a_out_var.set(str(rp))
                    else:
                        self.m9a_lib_var.set(str(rp))
                elif rp.suffix.lower() in (".xlsx", ".docx"):
                    self.m9a_script_var.set(str(rp))
            elif sub_i == 3:
                if rp.is_dir():
                    if any(k in nm for k in ("输出", "output", "结果")):
                        self.m9b_out_var.set(str(rp))
                    elif any(k in nm for k in ("外文", "三语稿", "trilingual")) or (
                        "三语" in nm and bool(self.m9b_lib_var.get().strip())
                    ):
                        self.m9b_trilingual_lib_var.set(str(rp))
                        self._save_app_settings()
                    else:
                        self.m9b_lib_var.set(str(rp))
                elif rp.suffix.lower() in (".xlsx", ".docx"):
                    self.m9b_script_var.set(str(rp))

    # ---------------- UI Helpers ----------------

    def _pick_file(self, var: tk.StringVar, filetypes: List[Any], sub_i: int) -> None:
        p = filedialog.askopenfilename(filetypes=filetypes)
        if p:
            self._consume_autoclear(sub_i)
            var.set(p)

    def _pick_dir(self, var: tk.StringVar, sub_i: int) -> None:
        p = filedialog.askdirectory()
        if p:
            self._consume_autoclear(sub_i)
            var.set(p)

    def _pick_9b_trilingual_lib(self) -> None:
        """9B：选择「外文三语稿总库」目录（持久化保存）。"""
        self._pick_dir(self.m9b_trilingual_lib_var, 3)
        self._save_app_settings()

    def _drop_9b_trilingual_lib(self, paths: Sequence[Path]) -> None:
        """9B：拖入「外文三语稿总库」目录（拖入文件则取其所在目录）。"""
        self._drop_dir(paths, self.m9b_trilingual_lib_var, 3, "外文三语稿总库")
        self._save_app_settings()

    def _open_last_output(self) -> None:
        candidates = [
            self._last_out_dir,
            self.m6a_out_var.get().strip(),
            self.m6b_out_var.get().strip(),
            self.m9a_out_var.get().strip(),
            self.m9b_out_var.get().strip(),
        ]
        for target in candidates:
            if target and Path(target).is_dir():
                open_path_in_os(target)
                return
        messagebox.showinfo("提示", "请先选择或生成有效的输出目录。")

    def _append_log(self, msg: str) -> None:
        def _do() -> None:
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
        for btn in (self.btn_6a_run, self.btn_6b_run, self.btn_9a_run, self.btn_9b_run):
            btn.configure(state=st)

    def _get_ai_pool(self) -> Any:
        keys = self.app._get_all_keys_list() if hasattr(self.app, "_get_all_keys_list") else []
        rot = self.app._get_rotation_mode_code() if hasattr(self.app, "_get_rotation_mode_code") else "round_robin"
        return get_shared_key_pool(keys, rotation_mode=rot) if keys else ""

    def _get_ai_model(self) -> str:
        return self.app._get_model_id() if hasattr(self.app, "_get_model_id") else "gemini-3.5-flash-lite"

    def _get_ai_api_mode(self) -> str:
        return self.app._get_api_mode_code() if hasattr(self.app, "_get_api_mode_code") else "auto"

    @staticmethod
    def _is_valid_file_or_google_link(val: str) -> bool:
        s = (val or "").strip()
        if not s:
            return False
        if is_google_doc_or_sheet_url(s):
            return True
        return Path(s.strip("\"'")).is_file()

    # ---------------- Runners ----------------

    def _run_6a(self) -> None:
        if self._running:
            return
        sp = self.m6a_script_var.get().strip()
        lp = self.m6a_lib_var.get().strip()
        op = self.m6a_out_var.get().strip()
        if not self._is_valid_file_or_google_link(sp):
            messagebox.showwarning("提示", "请选择有效的电影剧本/中文选段文件，或直接粘贴 Google 表格/文档/云端 Word 链接。")
            return
        if not lp or not Path(lp).exists():
            messagebox.showwarning("提示", "请选择有效的中英或三语总库路径。")
            return
        if not op:
            messagebox.showwarning("提示", "请选择输出目录。")
            return

        self._save_app_settings()
        self._last_out_dir = op
        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log("🚀 启动【6A：电影剧本排查神话】")

        lang_code = self._resolve_lang_code(self.m6a_lang_var.get())
        pool = self._get_ai_pool()
        model = self._get_ai_model()
        api_mode = self._get_ai_api_mode()
        rot_mode = self.app._get_rotation_mode_code() if hasattr(self.app, "_get_rotation_mode_code") else "round_robin"
        eff_oauth = self._get_effective_oauth()

        def _worker() -> None:
            try:
                res = run_movie_quotes_pipeline(
                    script_path=sp,
                    master_or_lib_path=lp,
                    output_dir=op,
                    mode=self.m6a_mode_var.get(),
                    lang=lang_code,
                    run_scattered_rev=bool(self.m6a_run_rev_var.get()),
                    trilingual_lib_dir=self.m6a_rev_lib_var.get().strip(),
                    export_trilingual_copy=bool(self.m6a_export_tri_var.get()),
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    enable_ai=bool(self.m6a_enable_ai_var.get()),
                    strict_ai=False,
                    oauth=eff_oauth,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )
                msg = (
                    f"6A 电影剧本排查神话完成！\n"
                    f"提取引文块：{res['total_blocks']} 处 | 匹配：{res['matched_blocks']} 处（{res['matched_paragraphs']} 段） | 未匹配：{res['unmatched_blocks']} 处\n"
                    f"输出文件：{Path(res['shaded_cn_en_path']).name}"
                )
                self._ui_after(lambda: self._subtab_needs_autoclear.add(0))
                self._ui_after(lambda: messagebox.showinfo("6A 完成", msg))
            except Exception as ex:
                self._append_log(f"❌ 执行失败：{ex}")
                self._ui_after(lambda e=str(ex): messagebox.showerror("执行失败", e))
            finally:
                self._ui_after(lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()

    def _run_6b(self) -> None:
        if self._running:
            return
        sp = self.m6b_script_var.get().strip()
        bp = self.m6b_quote_lib_var.get().strip()
        op = self.m6b_out_var.get().strip()
        if not self._is_valid_file_or_google_link(sp):
            messagebox.showwarning("提示", "请选择有效的电影剧本文件，或粘贴 Google 表格/文档/云端文件链接。")
            return
        if not self._is_valid_file_or_google_link(bp):
            messagebox.showwarning("提示", "请选择有效的《圣经库》文件 (.xlsx/.docx) 或粘贴 Google 链接。")
            return
        if not op:
            messagebox.showwarning("提示", "请选择输出目录。")
            return

        self._save_app_settings()
        self._last_out_dir = op
        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log("🚀 启动【6B：电影剧本圣经提取与匹配】")
        eff_oauth = self._get_effective_oauth()

        def _worker() -> None:
            try:
                res = run_movie_classic_quotes_pipeline(
                    script_path=sp,
                    quote_lib_path=bp,
                    output_dir=op,
                    enable_sentence_extract=bool(self.m6b_sent_extract_var.get()),
                    oauth=eff_oauth,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )
                sc = res["status_counts"]
                msg = (
                    f"6B 电影剧本圣经匹配完成！共 {res['total_blocks']} 段：\n"
                    f"完全一致 {sc['完全一致']} | 标点/前缀 {sc['标点或前缀差异']} | "
                    f"库比中文多 {sc['库比中文多']} | 库比中文少 {sc['库比中文少']} | 未找到 {sc['未找到']}"
                )
                self._ui_after(lambda: self._subtab_needs_autoclear.add(1))
                self._ui_after(lambda: messagebox.showinfo("6B 完成", msg))
            except Exception as ex:
                self._append_log(f"❌ 执行失败：{ex}")
                self._ui_after(lambda e=str(ex): messagebox.showerror("执行失败", e))
            finally:
                self._ui_after(lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()

    def _run_9a(self) -> None:
        if self._running:
            return
        sp = self.m9a_script_var.get().strip()
        lp = self.m9a_lib_var.get().strip()
        op = self.m9a_out_var.get().strip()
        if not self._is_valid_file_or_google_link(sp):
            messagebox.showwarning("提示", "请选择有效的改编稿剧本 (.xlsx/.docx)，或直接粘贴 Google 表格/文档/云端文件链接。")
            return
        if not lp or not Path(lp).exists():
            messagebox.showwarning("提示", "请选择有效的最新三语总库目录。")
            return
        if not op:
            messagebox.showwarning("提示", "请选择输出目录。")
            return

        self._save_app_settings()
        self._last_out_dir = op
        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log("🚀 启动【9A：排查改编稿神话（行级差异登记）】")

        pool = self._get_ai_pool()
        model = self._get_ai_model()
        api_mode = self._get_ai_api_mode()
        rot_mode = self.app._get_rotation_mode_code() if hasattr(self.app, "_get_rotation_mode_code") else "round_robin"
        eff_oauth = self._get_effective_oauth()
        cn_c = self.m9a_cn_col_var.get().strip()
        en_c = self.m9a_en_col_var.get().strip()
        tg_c = self.m9a_tgt_col_var.get().strip()

        def _worker() -> None:
            try:
                res = run_adapted_script_diff_pipeline(
                    script_path=sp,
                    library_dir=lp,
                    output_dir=op,
                    cn_col=cn_c,
                    en_col=en_c,
                    target_col=tg_c,
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    enable_ai=bool(pool),
                    strict_ai=False,
                    oauth=eff_oauth,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )
                extra_9a = ""
                if res.get("shaded_cn_en_docx_path"):
                    self._append_log(f"📄 9A 中英底稿标色版：{Path(res['shaded_cn_en_docx_path']).name}")
                    extra_9a = f"\n中英底稿标色版：{Path(res['shaded_cn_en_docx_path']).name}"
                msg = (
                    f"9A 排查改编稿神话完成！\n"
                    f"共核对 {res['total_blocks']} 块 / {res['total_lines_checked']} 行\n"
                    f"跳过一致 {res['identical_lines_skipped']} 行 | 登记变动 {res['changed_lines_count']} 行\n"
                    f"输出：{Path(res['xlsx_path']).name}{extra_9a}"
                )
                self._ui_after(lambda: self._subtab_needs_autoclear.add(2))
                self._ui_after(lambda: messagebox.showinfo("9A 完成", msg))
            except Exception as ex:
                self._append_log(f"❌ 执行失败：{ex}")
                self._ui_after(lambda e=str(ex): messagebox.showerror("执行失败", e))
            finally:
                self._ui_after(lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()

    def _run_9b(self) -> None:
        if self._running:
            return
        sp = self.m9b_script_var.get().strip()
        lp = self.m9b_lib_var.get().strip()
        op = self.m9b_out_var.get().strip()
        if not self._is_valid_file_or_google_link(sp):
            messagebox.showwarning("提示", "请选择有效的音频稿剧本文件，或直接粘贴 Google 表格/文档/云端文件链接。")
            return
        if not lp or not Path(lp).exists():
            messagebox.showwarning("提示", "请选择有效的最新总库目录。")
            return
        if not op:
            messagebox.showwarning("提示", "请选择输出目录。")
            return

        self._save_app_settings()
        self._last_out_dir = op
        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log("🚀 启动【9B：音频稿实质性改点双栏对比】")

        pool = self._get_ai_pool()
        model = self._get_ai_model()
        api_mode = self._get_ai_api_mode()
        rot_mode = self.app._get_rotation_mode_code() if hasattr(self.app, "_get_rotation_mode_code") else "round_robin"
        eff_oauth = self._get_effective_oauth()
        tri_lp = self.m9b_trilingual_lib_var.get().strip().strip("\"'")
        export_para = bool(self.m9b_export_para_docs_var.get())
        if tri_lp and not Path(tri_lp).exists():
            self._append_log(f"⚠️ 外文三语稿总库路径不存在，将降级导出：{tri_lp}")
            tri_lp = ""

        def _worker() -> None:
            try:
                res = run_audio_substantive_diff_pipeline(
                    script_path=sp,
                    library_dir=lp,
                    output_dir=op,
                    ignore_trivial_punct=bool(self.m9b_ignore_punct_var.get()),
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    enable_ai=bool(pool),
                    strict_ai=False,
                    oauth=eff_oauth,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                    master_trilingual_dir=tri_lp,
                    export_paragraph_docs=export_para,
                )
                extra_doc_pairs = [
                    (lbl, Path(res[k]).name)
                    for k, lbl in (
                        ("all_cn_en_docx_path", "中英底稿段落标色版"),
                        ("all_trilingual_docx_path", "对应三语稿段落标色版"),
                    )
                    if res.get(k)
                ]
                for lbl, fn in extra_doc_pairs:
                    self._append_log(f"📄 9B 段落 Word（{lbl}）：{fn}")
                extra_line = (
                    f"\n另生成段落 Word {len(extra_doc_pairs)} 份（"
                    + " / ".join(lbl for lbl, _ in extra_doc_pairs)
                    + "，文件名见日志）"
                    if extra_doc_pairs
                    else ""
                )
                if res.get("paragraph_docs_error"):
                    self._append_log(f"⚠️ 段落 Word 未生成：{res['paragraph_docs_error']}")
                    extra_line += f"\n⚠️ 段落 Word 未生成：{res['paragraph_docs_error']}"
                msg = (
                    f"9B 音频稿实质性改点对比完成！\n"
                    f"共检查 {res['total_blocks']} 段 | 一致跳过 {res['identical_skipped']} | 纯标点跳过 {res['trivial_punct_skipped']}\n"
                    f"实质性改点：{res['substantive_changes_count']} 段（未匹配 {res['unmatched_blocks']} 段）\n"
                    f"输出：{Path(res['xlsx_path']).name}{extra_line}"
                )
                self._ui_after(lambda: self._subtab_needs_autoclear.add(3))
                self._ui_after(lambda: messagebox.showinfo("9B 完成", msg))
            except Exception as ex:
                self._append_log(f"❌ 执行失败：{ex}")
                self._ui_after(lambda e=str(ex): messagebox.showerror("执行失败", e))
            finally:
                self._ui_after(lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()
