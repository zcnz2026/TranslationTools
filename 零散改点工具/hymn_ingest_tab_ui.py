"""
Modular GUI Tab for Scenario 8: 「诗歌改底稿入库」
  - Supports summary `.xlsx` (col B/D/K/L + Excel hyperlinks), `.csv`, pasted Google Sheets links,
    and local `.xlsx` folders via native drag-and-drop or file/folder pickers.
  - Reuses `ingest_tab_ui.GoogleOAuthDialog` when available for Google OAuth 2.0 PKCE sign-in.
  - Exposes `HymnBaseIngestTabPanel(app, parent: ttk.Frame)` with `reset_state()`,
    `export_settings_dict()`, `register_dnd_targets()`, `handle_fallback_drop()`,
    and `on_parent_tab_switched()`.
"""

from pathlib import Path
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Callable, Dict, List, Optional, Sequence

import lang_registry
import win_dnd
from hymn_base_ingester import (
    HymnColumnMappingConfig,
    HymnSummaryEntry,
    parse_hymn_summary_inputs,
    parse_summary_docx,
    run_hymn_base_ingestion_pipeline,
)
from security_utils import open_path_in_os
from sheets_reader import GoogleOAuthManager
from ui_theme import (
    ThemedProgressBar,
    append_semantic_log,
    make_primary_button,
    make_secondary_button,
    make_subtle_button,
    make_themed_drop_banner,
    style_semantic_log_widget,
)

try:
    from ingest_tab_ui import GoogleOAuthDialog
except ImportError:
    GoogleOAuthDialog = None

_UI_FONT = "PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI"
_MONO_FONT = "Menlo" if sys.platform == "darwin" else "Consolas"
_PT_9 = 12 if sys.platform == "darwin" else 9


def _make_drop_banner(parent: tk.Misc, text: str, on_click: Callable[[], None]) -> tk.Frame:
    return make_themed_drop_banner(parent, text=text, on_click=on_click, group_key="media")


class HymnColumnMappingDialog(tk.Toplevel):
    """Modal dialog allowing users to customize Hymn revision table header aliases (supports Row 1 / Row 2 headers)."""

    def __init__(self, parent: tk.Misc, col_cfg: HymnColumnMappingConfig, on_save: Callable[[], None]):
        super().__init__(parent)
        self.col_cfg = col_cfg
        self.on_save = on_save
        self.title("自定义诗歌改底稿表格列名识别规则（自动支持第 1 行 / 第 2 行表头）")
        self.resizable(True, True)
        self.transient(parent)

        frm = ttk.Frame(self, padding=16)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(
            frm,
            text=(
                "每列可填多个表头别名（用逗号分隔，自动兼容第 1 行 / 第 2 行表头及隐藏列）：\n"
                "💡 外文改前列已内置自动识别全部语种代码与名称（如 BG / BG translation / PT / Portuguese lyrics 等），无需逐语种手填。"
            ),
            foreground="#475569",
        ).pack(anchor=tk.W, fill=tk.X, pady=(0, 10))

        grid = ttk.Frame(frm)
        grid.pack(fill=tk.X, expand=True)
        grid.columnconfigure(1, weight=1)

        fields = [
            ("cn", "中文原文列："),
            ("en_before", "英文改前列（或英文参考列）："),
            ("en_after", "英文改后列（选填）："),
            ("foreign_before", "外文改前列（目标语改前）："),
            ("foreign_after", "外文改后列（定稿/改动列）："),
        ]
        self.vars: Dict[str, tk.StringVar] = {}
        for r_i, (k, lbl) in enumerate(fields):
            ttk.Label(grid, text=lbl).grid(row=r_i, column=0, sticky=tk.W, pady=4)
            v = tk.StringVar(value=getattr(col_cfg, k, ""))
            self.vars[k] = v
            ttk.Entry(grid, textvariable=v).grid(row=r_i, column=1, sticky=tk.EW, padx=(6, 0), pady=4)

        btns = ttk.Frame(frm)
        btns.pack(fill=tk.X, pady=(14, 0))
        ttk.Button(btns, text="恢复默认", command=self._reset_defaults).pack(side=tk.LEFT)
        ttk.Button(btns, text="取消", width=10, command=self.destroy).pack(side=tk.RIGHT, padx=(6, 0))
        ttk.Button(btns, text="保存列名设置", width=14, command=self._save).pack(side=tk.RIGHT)

        self.update_idletasks()
        w, h = 720, 345
        px = max(20, parent.winfo_rootx() + (parent.winfo_width() - w) // 2)
        py = max(20, parent.winfo_rooty() + (parent.winfo_height() - h) // 2)
        self.geometry(f"{w}x{h}+{px}+{py}")
        self.lift()
        self.grab_set()
        self.focus_force()

    def _reset_defaults(self) -> None:
        d = HymnColumnMappingConfig()
        for k, v in self.vars.items():
            v.set(getattr(d, k))

    def _save(self) -> None:
        for k, v in self.vars.items():
            setattr(self.col_cfg, k, v.get().strip())
        if callable(self.on_save):
            self.on_save()
        self.destroy()


class HymnBaseIngestTabPanel:
    """
    Self-contained Scenario 8 controller & UI panel mounted inside `app_gui.ScatteredRevisionApp`
    (`诗歌改底稿入库`), honoring `app.settings`, `app.languages`, and `app.root.after(...)`.
    """

    def __init__(self, app: Any, parent: ttk.Frame):
        self.app = app
        self.parent = parent
        self._running = False
        self._needs_autoclear = False
        self._last_out_dir = ""
        self._last_report_xlsx = ""
        self._preview_entries: List[HymnSummaryEntry] = []

        cfg = getattr(app, "settings", {}) or {}
        enc_oauth = str(cfg.get("ing_google_oauth_dpapi") or cfg.get("hymn_ing_google_oauth_dpapi") or "")
        self.oauth = GoogleOAuthManager.from_dpapi_token(enc_oauth)
        self.col_cfg = HymnColumnMappingConfig.from_dict(cfg.get("hymn_col_mapping"))

        # Task paths start empty on fresh launch
        self.lib_dir_var = tk.StringVar(value="")
        self.out_dir_var = tk.StringVar(value="")
        self.lang_var = tk.StringVar(value=str(cfg.get("hymn_ing_lang", lang_registry.AUTO_COMBO_LABEL)))
        self.oauth_status_var = tk.StringVar(value="")
        self.progress_var = tk.DoubleVar(value=0.0)
        self.stage_var = tk.StringVar(value="状态：就绪（支持拖入汇总 .xlsx / 本地 .xlsx 文件夹 / 三语总库，绝不改动原总库）")

        self._refresh_oauth_label()
        self._build_ui()

        # Register DnD gracefully if app already exposes `dnd` or if `win_dnd.register_drop_target` exists
        app_dnd = getattr(self.app, "dnd", None)
        if app_dnd is not None:
            try:
                self.register_dnd_targets(app_dnd)
            except Exception:
                pass
        elif callable(getattr(win_dnd, "register_drop_target", None)):
            try:
                self._register_via_win_dnd_helper()
            except Exception:
                pass

    def _ui_after(self, callback: Callable[[], None]) -> None:
        root_w = getattr(self.app, "root", None) or self.parent
        try:
            root_w.after(0, callback)
        except Exception:
            try:
                self.parent.after(0, callback)
            except Exception:
                pass

    def _get_language_combo_values(self) -> List[str]:
        langs = getattr(self.app, "languages", None)
        if not langs:
            langs = lang_registry.load_languages()
        try:
            return lang_registry.get_combo_values(langs, include_auto=True)
        except Exception:
            return [lang_registry.AUTO_COMBO_LABEL]

    def _resolve_selected_lang_code(self) -> str:
        val = self.lang_var.get().strip()
        if not val or val == lang_registry.AUTO_COMBO_LABEL or val.startswith("AUTO"):
            return ""
        langs = getattr(self.app, "languages", None) or lang_registry.load_languages()
        try:
            code = lang_registry.resolve_combo_to_code(val, langs)
            return "" if code == "AUTO" else str(code or "")
        except Exception:
            return ""

    def export_settings_dict(self) -> dict:
        enc_oauth = ""
        if self.oauth.client_id or self.oauth.refresh_token or self.oauth.access_token:
            try:
                enc_oauth = self.oauth.to_dpapi_token()
            except Exception:
                enc_oauth = ""
        return {
            "hymn_ing_lang": self.lang_var.get().strip() or lang_registry.AUTO_COMBO_LABEL,
            "hymn_ing_google_oauth_dpapi": enc_oauth,
            "ing_google_oauth_dpapi": enc_oauth,
            "hymn_col_mapping": self.col_cfg.to_dict(),
        }

    def _save_app_settings(self) -> None:
        if hasattr(self.app, "settings") and isinstance(self.app.settings, dict):
            self.app.settings.update(self.export_settings_dict())
        if hasattr(self.app, "_save_settings"):
            try:
                self.app._save_settings()
            except Exception:
                pass

    def _refresh_oauth_label(self) -> None:
        if self.oauth.is_authorized:
            self.oauth_status_var.set(f"Google 授权：✅ 已登录（{self.oauth.user_email}）")
        elif self.oauth.has_client_config:
            fn = self.oauth.json_filename or "JSON 已导入"
            self.oauth_status_var.set(f"Google 授权：已导入 {fn}（待登录账户）")
        else:
            self.oauth_status_var.set("Google 授权：未导入 JSON（公开链接免授权）")

    def _build_ui(self) -> None:
        pw = ttk.Panedwindow(self.parent, orient=tk.VERTICAL)
        pw.pack(fill=tk.BOTH, expand=True)

        top_box = ttk.Frame(pw, padding=(4, 4, 4, 4))
        bot_box = ttk.Frame(pw, padding=(4, 4, 4, 4))
        pw.add(top_box, weight=3)
        pw.add(bot_box, weight=2)

        # Shared utility bar (Google OAuth + Language)
        util_bar = ttk.Frame(top_box, padding=(4, 2))
        util_bar.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(util_bar, textvariable=self.oauth_status_var, foreground="#6d28d9", font=(_UI_FONT, _PT_9, "bold")).pack(side=tk.LEFT)
        make_secondary_button(util_bar, text="🔑 Google OAuth 授权", group_key="media", padx=10, pady=3, command=self._open_oauth_dialog).pack(
            side=tk.LEFT, padx=(10, 6)
        )
        ttk.Button(util_bar, text="⚙️ 自定义列名", style="Compact.TButton", command=self._open_col_mapping_dialog).pack(
            side=tk.LEFT, padx=(0, 12)
        )
        ttk.Label(util_bar, text="目标语种：").pack(side=tk.LEFT)
        self.lang_combo = ttk.Combobox(
            util_bar,
            textvariable=self.lang_var,
            values=self._get_language_combo_values(),
            state="readonly",
            width=28,
        )
        self.lang_combo.pack(side=tk.LEFT, padx=(4, 0))
        self.lang_combo.bind("<<ComboboxSelected>>", lambda _e: self._save_app_settings())

        # Drop banner
        self.drop_banner = _make_drop_banner(
            top_box,
            "📥 支持直接拖入「诗歌改底稿汇总 .xlsx / 本地 .xlsx 文件夹 / 三语总库目录 / 输出目录 / Google 授权 .json」",
            self._add_summary_file,
        )
        self.drop_banner.pack(fill=tk.X, pady=(0, 6))

        # Path inputs
        form = ttk.Frame(top_box)
        form.pack(fill=tk.X, pady=(0, 4))
        form.columnconfigure(1, weight=1)

        self.lbl_lib = ttk.Label(form, text="三语总库目录（只读，可拖入）：")
        self.lbl_lib.grid(row=0, column=0, sticky=tk.W, pady=3)
        self.ent_lib = ttk.Entry(form, textvariable=self.lib_dir_var)
        self.ent_lib.grid(row=0, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(form, text="选择目录", width=12, command=lambda: self._pick_dir(self.lib_dir_var)).grid(
            row=0, column=2, sticky=tk.W
        )

        self.lbl_out = ttk.Label(form, text="输出目录（改前/改后/修订稿/报告）：")
        self.lbl_out.grid(row=1, column=0, sticky=tk.W, pady=3)
        self.ent_out = ttk.Entry(form, textvariable=self.out_dir_var)
        self.ent_out.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(form, text="选择目录", width=12, command=lambda: self._pick_dir(self.out_dir_var)).grid(
            row=1, column=2, sticky=tk.W
        )

        # Summary / Links / Local xlsx input area
        src_hdr = ttk.Frame(top_box)
        src_hdr.pack(fill=tk.X, pady=(4, 2))
        ttk.Label(
            src_hdr,
            text="汇总表 .xlsx / .csv / 本地 .xlsx 文件夹 / 多行 Google Sheets 链接（支持直接拖入）：",
        ).pack(side=tk.LEFT)
        make_subtle_button(src_hdr, text="清空", padx=8, pady=3, command=self._clear_sources).pack(side=tk.RIGHT, padx=(4, 0))
        make_secondary_button(src_hdr, text="🔍 解析预览", group_key="media", padx=10, pady=3, command=self._preview_inputs).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(src_hdr, text="+ 本地 .xlsx 文件夹", style="Compact.TButton", command=self._add_local_folder).pack(side=tk.RIGHT, padx=(4, 0))
        ttk.Button(src_hdr, text="+ 选汇总表 (.xlsx/.csv)", style="Compact.TButton", command=self._add_summary_file).pack(side=tk.RIGHT)

        self.sources_txt = scrolledtext.ScrolledText(top_box, height=4, font=(_MONO_FONT, _PT_9))
        self.sources_txt.pack(fill=tk.X, pady=(0, 6))

        # Preview Treeview
        prev_box = ttk.LabelFrame(top_box, text=" 已解析诗歌改底稿条目预览 ", padding=4)
        prev_box.pack(fill=tk.BOTH, expand=True, pady=(0, 6))
        cols = ("idx", "title", "article", "note", "source")
        self.preview_tree = ttk.Treeview(prev_box, columns=cols, show="headings", height=5)
        self.preview_tree.heading("idx", text="#")
        self.preview_tree.heading("title", text="诗歌题目 (B)")
        self.preview_tree.heading("article", text="《话》涉及篇目 (K)")
        self.preview_tree.heading("note", text="备注行 (L)")
        self.preview_tree.heading("source", text="改底稿表格链接 / 路径 (D)")
        self.preview_tree.column("idx", width=36, anchor=tk.CENTER, stretch=False)
        self.preview_tree.column("title", width=210, anchor=tk.W)
        self.preview_tree.column("article", width=210, anchor=tk.W)
        self.preview_tree.column("note", width=150, anchor=tk.W)
        self.preview_tree.column("source", width=300, anchor=tk.W)
        ysb = ttk.Scrollbar(prev_box, orient=tk.VERTICAL, command=self.preview_tree.yview)
        self.preview_tree.configure(yscrollcommand=ysb.set)
        self.preview_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb.pack(side=tk.RIGHT, fill=tk.Y)

        # Action Bar
        act_row = ttk.Frame(top_box)
        act_row.pack(fill=tk.X, pady=(2, 2))
        self.btn_run = make_primary_button(
            act_row,
            text="🚀 一键执行诗歌改底稿入库（双通道回写 + 改前不一致拦截报告）",
            group_key="media",
            command=self._run_ingest,
        )
        self.btn_run.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Bottom Progress + Log Panel
        bot_card = ttk.LabelFrame(bot_box, style="Media.TLabelframe", text=" 诗歌改底稿入库进度、自检结果与运行日志 ", padding=8)
        bot_card.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        self.pct_timer_var = tk.StringVar(value="0%")
        prog_row = ttk.Frame(bot_card)
        prog_row.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(prog_row, textvariable=self.stage_var, foreground="#6d28d9", font=(_UI_FONT, _PT_9, "bold")).pack(side=tk.LEFT)
        self.open_rep_btn = make_secondary_button(prog_row, text="📊 打开异常报告", group_key="media", padx=10, pady=3, command=self._open_last_report)
        self.open_rep_btn.pack(side=tk.RIGHT, padx=(6, 0))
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

    # ---------------- Drag & Drop & State Reset ----------------

    def _register_via_win_dnd_helper(self) -> None:
        reg_fn = getattr(win_dnd, "register_drop_target", None)
        if not callable(reg_fn):
            return
        for w in (self.lbl_lib, self.ent_lib):
            reg_fn(w, lambda ps: self._drop_dir_into_var(ps, self.lib_dir_var, "三语总库目录"))
        for w in (self.lbl_out, self.ent_out):
            reg_fn(w, lambda ps: self._drop_dir_into_var(ps, self.out_dir_var, "输出目录"))
        reg_fn(self.sources_txt, self._drop_into_sources)
        reg_fn(self.drop_banner, self.handle_fallback_drop)

    def register_dnd_targets(self, dnd: Any) -> None:
        """Register every input widget with `WinFileDropManager.register_target` (or `register_drop_target`)."""
        reg = getattr(dnd, "register_target", None) or getattr(win_dnd, "register_drop_target", None)
        if not callable(reg):
            return
        for w in (self.lbl_lib, self.ent_lib):
            reg(w, lambda ps: self._drop_dir_into_var(ps, self.lib_dir_var, "三语总库目录"))
        for w in (self.lbl_out, self.ent_out):
            reg(w, lambda ps: self._drop_dir_into_var(ps, self.out_dir_var, "输出目录"))
        reg(self.sources_txt, self._drop_into_sources)
        reg(self.preview_tree, self._drop_into_sources)
        reg(self.drop_banner, self.handle_fallback_drop)

    def handle_fallback_drop(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        json_files = [p for p in paths if p.is_file() and p.suffix.lower() == ".json"]
        if json_files:
            try:
                info = self.oauth.import_json_file(json_files[0])
                self._refresh_oauth_label()
                self._save_app_settings()
                self._append_log(f"🔑 已导入 Google 授权 JSON：{info['filename']}")
                self._open_oauth_dialog()
            except Exception as ex:
                messagebox.showerror("导入 JSON 授权文件失败", str(ex))
            return

        added_src = False
        for p in paths:
            rp = p.resolve()
            if rp.is_file() and rp.suffix.lower() in (".xlsx", ".csv", ".txt"):
                self.sources_txt.insert(tk.END, f"{rp}\n")
                added_src = True
            elif rp.is_file() and rp.suffix.lower() == ".docx" and parse_summary_docx(rp):
                self.sources_txt.insert(tk.END, f"{rp}\n")
                added_src = True
            elif rp.is_dir():
                nm = rp.name.lower()
                if any(k in nm for k in ("输出", "output", "结果")):
                    self.out_dir_var.set(str(rp))
                    self._append_log(f"📥 已填入「输出目录」：{rp}")
                elif any(k in nm for k in ['神话', '总库', '七卷', '1-1-1', '中英底稿', '神话库', '定稿', '定稿库', '系列']):
                    self.lib_dir_var.set(str(rp))
                    self._append_log(f"📥 已填入「三语总库目录」：{rp}")
                elif list(rp.glob("*.xlsx")):
                    self.sources_txt.insert(tk.END, f"{rp}\n")
                    added_src = True
                elif not self.lib_dir_var.get().strip():
                    self.lib_dir_var.set(str(rp))
                    self._append_log(f"📥 已填入「三语总库目录」：{rp}")
                else:
                    self.out_dir_var.set(str(rp))
                    self._append_log(f"📥 已填入「输出目录」：{rp}")
        if added_src:
            self._preview_inputs()

    def reset_state(self) -> None:
        """Clear previous task inputs, preview rows, progress bar, and logs (used for tab auto-clear)."""
        self.lib_dir_var.set("")
        self.out_dir_var.set("")
        self._last_out_dir = ""
        self._last_report_xlsx = ""
        self._preview_entries = []
        self._needs_autoclear = False
        if hasattr(self, "sources_txt"):
            self.sources_txt.delete("1.0", tk.END)
        if hasattr(self, "preview_tree"):
            for item_id in self.preview_tree.get_children():
                self.preview_tree.delete(item_id)
        self.progress_var.set(0.0)
        self.stage_var.set("状态：就绪（支持拖入汇总 .xlsx / 本地 .xlsx 文件夹 / 三语总库，绝不改动原总库）")
        if hasattr(self, "log_box"):
            self.log_box.configure(state=tk.NORMAL)
            self.log_box.delete("1.0", tk.END)
            self.log_box.configure(state=tk.DISABLED)

    def on_parent_tab_switched(self) -> None:
        if not self._running and self._needs_autoclear:
            self.reset_state()

    def _consume_autoclear(self) -> None:
        if not self._running and self._needs_autoclear:
            self.reset_state()

    def _drop_dir_into_var(self, paths: Sequence[Path], var: tk.StringVar, label: str) -> None:
        self._consume_autoclear()
        for p in paths:
            target = p.resolve() if p.is_dir() else p.resolve().parent
            if target.is_dir():
                var.set(str(target))
                self._append_log(f"📥 已拖入{label}：{target}")
                return

    def _drop_into_sources(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        added = 0
        for p in paths:
            rp = p.resolve()
            if rp.is_dir() or (rp.is_file() and rp.suffix.lower() in (".xlsx", ".csv", ".txt")):
                self.sources_txt.insert(tk.END, f"{rp}\n")
                added += 1
            elif rp.is_file() and rp.suffix.lower() == ".docx" and parse_summary_docx(rp):
                self.sources_txt.insert(tk.END, f"{rp}\n")
                added += 1
        if added:
            self._append_log(f"📥 已加入 {added} 项汇总/链接/本地表格来源。")
            self._preview_inputs()

    # ---------------- UI Actions ----------------

    def _pick_dir(self, var: tk.StringVar) -> None:
        p = filedialog.askdirectory()
        if p:
            self._consume_autoclear()
            var.set(p)

    def _add_summary_file(self) -> None:
        paths = filedialog.askopenfilenames(
            filetypes=[("Excel / Word链接文档 / CSV / TXT", "*.xlsx *.docx *.csv *.txt"), ("所有文件", "*.*")]
        )
        if paths:
            self._consume_autoclear()
            for p in paths:
                self.sources_txt.insert(tk.END, f"{p}\n")
            self._preview_inputs()

    def _add_local_folder(self) -> None:
        d = filedialog.askdirectory(title="选择包含本地 .xlsx 表格的文件夹")
        if d:
            self._consume_autoclear()
            self.sources_txt.insert(tk.END, f"{d}\n")
            self._preview_inputs()

    def _clear_sources(self) -> None:
        self.sources_txt.delete("1.0", tk.END)
        self._preview_entries = []
        for item_id in self.preview_tree.get_children():
            self.preview_tree.delete(item_id)

    def _open_col_mapping_dialog(self) -> None:
        HymnColumnMappingDialog(
            self.parent.winfo_toplevel(),
            self.col_cfg,
            on_save=lambda: (
                self._save_app_settings(),
                self._append_log("⚙️ 已保存诗歌改底稿自定义列名识别规则（自动支持第 1 行 / 第 2 行表头）。"),
            ),
        )

    def _open_oauth_dialog(self) -> None:
        def _after() -> None:
            self._refresh_oauth_label()
            self._save_app_settings()

        if GoogleOAuthDialog is not None:
            GoogleOAuthDialog(self.parent.winfo_toplevel(), self.oauth, on_updated=_after)
        else:
            p = filedialog.askopenfilename(
                parent=self.parent.winfo_toplevel(),
                title="选择 Google OAuth 2.0 授权 JSON 文件",
                filetypes=[("JSON 授权文件", "*.json")],
            )
            if p:
                try:
                    info = self.oauth.import_json_file(Path(p))
                    _after()
                    if not info.get("already_authorized"):
                        threading.Thread(
                            target=lambda: (
                                self.oauth.authorize_interactive(),
                                self._ui_after(_after),
                            ),
                            daemon=True,
                        ).start()
                except Exception as ex:
                    messagebox.showerror("Google 授权失败", str(ex))

    def _open_last_output(self) -> None:
        target = self._last_out_dir or self.out_dir_var.get().strip()
        if target and Path(target).is_dir():
            open_path_in_os(target)
        else:
            messagebox.showinfo("提示", "请先选择或生成有效的输出目录。")

    def _open_last_report(self) -> None:
        if self._last_report_xlsx and Path(self._last_report_xlsx).is_file():
            open_path_in_os(self._last_report_xlsx)
        else:
            messagebox.showinfo("提示", "尚未生成《改前不一致异常报告.xlsx》。")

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
        self.btn_run.configure(state=st)

    def _preview_inputs(self) -> None:
        raw = self.sources_txt.get("1.0", tk.END).strip()
        if not raw:
            return
        try:
            entries = parse_hymn_summary_inputs(raw)
        except Exception as ex:
            messagebox.showerror("解析失败", str(ex))
            return
        self._preview_entries = entries
        for item_id in self.preview_tree.get_children():
            self.preview_tree.delete(item_id)
        for idx, ent in enumerate(entries, start=1):
            self.preview_tree.insert(
                "",
                tk.END,
                values=(idx, ent.hymn_title, ent.article_hint, ent.note, ent.source),
            )
        self._append_log(f"🔍 预览解析完成：共识别 {len(entries)} 首诗歌条目。")

    def _run_ingest(self) -> None:
        if self._running:
            return
        raw_src = self.sources_txt.get("1.0", tk.END).strip()
        lib_d = self.lib_dir_var.get().strip()
        out_d = self.out_dir_var.get().strip()

        if not raw_src:
            messagebox.showwarning("提示", "请先拖入汇总 .xlsx / 本地 .xlsx 文件夹，或粘贴 Google Sheets 链接。")
            return
        if not lib_d or not Path(lib_d).is_dir():
            messagebox.showwarning("提示", "请选择或拖入有效的「三语总库目录」。")
            return
        if not out_d:
            messagebox.showwarning("提示", "请选择或拖入「输出目录」。")
            return

        self._save_app_settings()
        self._last_out_dir = out_d
        lang_code = self._resolve_selected_lang_code()

        self._set_busy(True)
        self._append_log("=" * 64)
        self._append_log("🚀 启动【场景 8：诗歌改底稿入库】")

        def _worker() -> None:
            try:
                res = run_hymn_base_ingestion_pipeline(
                    summary_input=raw_src,
                    library_dir=lib_d,
                    output_dir=out_d,
                    oauth=self.oauth,
                    col_config=self.col_cfg,
                    lang_code=lang_code,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )

                def _on_ok() -> None:
                    self._last_report_xlsx = str(res.get("conflict_report_xlsx") or "")
                    self._needs_autoclear = True
                    msg = (
                        f"诗歌改底稿入库完成！\n"
                        f"解析诗歌：{res['entries_count']} 首 | 读取表格：{res['fetched_sheets_count']} 个\n"
                        f"更新篇目：{len(res['updated_files'])} 篇（外文 {res['foreign_applied']} 处 / 英文 {res['en_applied']} 处）\n"
                        f"未改，需处理：{res['conflicts_count']} 处 | 已改，请核对：{len(res['review'])} 处\n"
                        f"其他出现位置（没有改）：{len(res['others'])} 处 | 已改过，跳过：{len(res['done'])} 处\n"
                        f"总库原文件没有改动，详见《{Path(res['conflict_report_xlsx']).name}》"
                    )
                    messagebox.showinfo("诗歌改底稿入库完成", msg)

                self._ui_after(_on_ok)
            except Exception as ex:
                err_s = str(ex)
                self._append_log(f"❌ 执行失败：{err_s}")
                self._ui_after(lambda e=err_s: messagebox.showerror("执行失败", e))
            finally:
                self._ui_after(lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()
