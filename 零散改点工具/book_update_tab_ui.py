"""
Modular GUI Workbench Tab for Book Revision Sync (书籍改点更新 — 单语书同步三语总库):
  - Mode A (有《引文段落检查底表》 .csv/.xlsx): 精准三路合并（保留改主语/删连词首字母大写/截取微调/上标页下注编号）
  - Mode B (无底表直连三语总库): 总库倒排直连检索合并 + 自动生成最新《引文段落检查底表》留底快照
  - 导出纯净《更新后单语稿》、可选《更新黄底审阅稿》、《改前改后句子对照表 (.xlsx)》、《涉及改点段落汇总表 (.xlsx)》并执行 100% 闭环自检。
"""

from datetime import datetime
import importlib
import inspect
import os
from pathlib import Path
import re
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union

from ai_client import ApiKeyPool, get_shared_key_pool, normalize_allowed_model_id
from lang_registry import (
    AUTO_COMBO_LABEL,
    DEFAULT_LANGUAGES,
    detect_lang_code_from_hint,
    format_combo_label,
    get_combo_values,
    get_prioritized_combo_values,
    load_languages,
    resolve_combo_to_code,
)
from security_utils import open_path_in_os
import win_dnd as _win_dnd_mod


def _ensure_skill_scripts_bui() -> None:
    candidates = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        candidates.append(Path(sys._MEIPASS) / "skill_scripts")
        candidates.append(Path(sys._MEIPASS))
    here = Path(__file__).resolve().parent
    candidates.append(here.parent / ".agents" / "skills" / "scattered-revision" / "scripts")
    candidates.append(here / "skill_scripts")
    for p in candidates:
        if p.exists() and str(p) not in sys.path:
            sys.path.insert(0, str(p))


_ensure_skill_scripts_bui()
from corpus_tokens import ctok  # noqa: E402

try:
    from book_updater import (
        inspect_baseline_table_groups,
        is_optional_edits_table,
        run_book_update_pipeline,
        smart_detect_book_update_inputs,
    )
except ImportError:
    inspect_baseline_table_groups = None  # type: ignore[assignment]
    is_optional_edits_table = None  # type: ignore[assignment]
    run_book_update_pipeline = None  # type: ignore[assignment]
    smart_detect_book_update_inputs = None  # type: ignore[assignment]

_UI_FONT = "PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI"
_MONO_FONT = "Menlo" if sys.platform == "darwin" else "Consolas"
_PT_9 = 12 if sys.platform == "darwin" else 9
_PT_10 = 13 if sys.platform == "darwin" else 10

AUTO_BASELINE_LABEL = "自动识别 (推荐)"


def _ensure_book_updater_loaded() -> bool:
    """Ensure `book_updater` symbols are imported into module globals."""
    global inspect_baseline_table_groups, is_optional_edits_table, run_book_update_pipeline, smart_detect_book_update_inputs
    if (
        callable(inspect_baseline_table_groups)
        and callable(smart_detect_book_update_inputs)
        and callable(run_book_update_pipeline)
    ):
        return True
    try:
        mod = importlib.import_module("book_updater")
        inspect_baseline_table_groups = getattr(mod, "inspect_baseline_table_groups", None)
        is_optional_edits_table = getattr(mod, "is_optional_edits_table", None)
        smart_detect_book_update_inputs = getattr(mod, "smart_detect_book_update_inputs", None)
        run_book_update_pipeline = getattr(mod, "run_book_update_pipeline", None)
        return callable(run_book_update_pipeline)
    except Exception:
        return False


def _call_compatible(fn: Callable[..., Any], *args: Any, **kwargs: Any) -> Any:
    """Invoke `fn` forwarding all supported keyword parameters cleanly."""
    try:
        sig = inspect.signature(fn)
        has_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())
        if has_var_kw:
            return fn(*args, **kwargs)
        filtered = {k: v for k, v in kwargs.items() if k in sig.parameters}
        return fn(*args, **filtered)
    except (ValueError, TypeError):
        return fn(*args, **kwargs)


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


def _register_dnd_widget(dnd: Any, widget: Optional[tk.Misc], callback: Callable[[List[Path]], None]) -> None:
    """Safely bind native drag-and-drop using `win_dnd` or `WinFileDropManager.register_target`."""
    if widget is None:
        return
    reg_fn = getattr(_win_dnd_mod, "register_drop_target", None)
    if callable(reg_fn):
        try:
            reg_fn(dnd, widget, callback)
            return
        except TypeError:
            try:
                reg_fn(widget, callback)
                return
            except Exception:
                pass
        except Exception:
            pass
    if dnd is not None:
        for attr in ("register_target", "register_drop_target"):
            fn = getattr(dnd, attr, None)
            if callable(fn):
                try:
                    fn(widget, callback)
                    return
                except Exception:
                    pass


def _make_run_button(
    app: Any,
    parent: tk.Misc,
    text: str,
    command: Callable[[], None],
) -> tk.Widget:
    """Create a royal-blue primary CTA button matching `app_gui._make_primary_btn` with clean fallback."""
    app_mod = sys.modules.get(getattr(app.__class__, "__module__", ""), None)
    primary_factory = getattr(app_mod, "_make_primary_btn", None) if app_mod is not None else None
    if callable(primary_factory):
        try:
            return primary_factory(
                parent,
                text=text,
                padx=18,
                pady=6,
                font=(_UI_FONT, _PT_10, "bold"),
                command=command,
            )
        except Exception:
            pass
    try:
        return ttk.Button(parent, text=text, style="Primary.TButton", command=command)
    except Exception:
        return ttk.Button(parent, text=text, command=command)


class BookUpdateTabPanel:
    """
    Self-contained controller & UI panel for 「书籍改点更新」,
    mounted inside `app_gui.ScatteredRevisionApp`.
    """

    def __init__(self, app: Any, parent: ttk.Frame):
        self.app = app
        self.parent = parent
        self._running = False
        self._needs_autoclear = False
        self._last_out_dir = ""
        self._dnd_registered_ids: Set[int] = set()
        self._baseline_groups_cache: Tuple[str, List[Dict[str, Any]]] = ("", [])
        self._baseline_display_to_label: Dict[str, str] = {}
        self._last_detected_baseline_label: str = ""
        self._summary_after_id: Optional[str] = None
        self._timer_after_id: Optional[str] = None
        self._run_start_ts: float = 0.0
        self._current_pct: float = 0.0

        cfg = getattr(app, "settings", {}) or {}

        # Task paths ALWAYS start clean on fresh launch
        self.book_input_var = tk.StringVar(value="")
        self.corpus_dir_var = tk.StringVar(value="")
        self.baseline_file_var = tk.StringVar(value="")
        self.baseline_group_var = tk.StringVar(value=AUTO_BASELINE_LABEL)
        self.optional_edits_file_var = tk.StringVar(value="")
        self.output_dir_var = tk.StringVar(value="")

        # Options (non-path toggles persisted in settings)
        self.lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.export_highlight_var = tk.BooleanVar(value=bool(cfg.get("book_upd_export_highlight", True)))
        self.export_baseline_snap_var = tk.BooleanVar(value=bool(cfg.get("book_upd_export_baseline_snapshot", True)))
        self.enable_ai_conflict_var = tk.BooleanVar(value=bool(cfg.get("book_upd_enable_ai_v2", True)))
        self.insert_comments_var = tk.BooleanVar(value=False)

        # Live summary, progress, timer & stage vars
        self.summary_var = tk.StringVar(
            value="当前尚未选入单语书、总库与旧版底稿  ｜  支持拖入上级总目录一键自动识别全部路径"
        )
        self.progress_var = tk.DoubleVar(value=0.0)
        self.pct_timer_var = tk.StringVar(value="0%")
        self.stage_var = tk.StringVar(
            value="状态：就绪（支持选入待更新单语书、最新三语总库与旧版引文底表 .csv/.xlsx 或旧版 Word 库文件夹）"
        )

        self._build_ui()
        self.refresh_lang_combo()

        # Wire reactive summary & baseline group inspection
        self.book_input_var.trace_add("write", self._schedule_summary_refresh)
        self.corpus_dir_var.trace_add("write", self._schedule_summary_refresh)
        self.baseline_file_var.trace_add("write", self._on_baseline_path_changed)
        self.baseline_group_var.trace_add("write", self._schedule_summary_refresh)
        self.optional_edits_file_var.trace_add("write", self._schedule_summary_refresh)

        app_dnd = getattr(app, "dnd", None)
        if app_dnd is not None or callable(getattr(_win_dnd_mod, "register_drop_target", None)):
            self.register_dnd_targets(app_dnd)

    # ---------------- Settings & App Bridges ----------------

    def export_settings_dict(self) -> Dict[str, Any]:
        return {
            "book_upd_export_highlight": bool(self.export_highlight_var.get()),
            "book_upd_export_baseline_snapshot": bool(self.export_baseline_snap_var.get()),
            "book_upd_enable_ai_v2": bool(self.enable_ai_conflict_var.get()),
            "book_upd_enable_ai_conflict": bool(self.enable_ai_conflict_var.get()),
            "book_upd_insert_word_comments": bool(self.insert_comments_var.get()),
        }

    def _save_app_settings(self) -> None:
        save_fn = getattr(self.app, "_save_settings", None)
        if callable(save_fn):
            try:
                save_fn()
            except Exception:
                pass

    def _ui_root(self) -> tk.Misc:
        root = getattr(self.app, "root", None)
        return root if root is not None else self.parent

    def _ui_after(self, fn: Callable[[], Any]) -> None:
        target = self._ui_root()
        try:
            target.after(0, fn)
        except Exception:
            pass

    def _get_languages_list(self) -> List[Dict[str, Any]]:
        langs = getattr(self.app, "languages", None)
        if isinstance(langs, list) and langs:
            return langs
        try:
            loaded = load_languages()
            if loaded:
                return loaded
        except Exception:
            pass
        return list(DEFAULT_LANGUAGES)

    def _get_combo_values(self) -> List[str]:
        app_getter = getattr(self.app, "_get_combo_values", None)
        if callable(app_getter):
            try:
                vals = list(app_getter())
                if vals:
                    return vals
            except Exception:
                pass
        langs = self._get_languages_list()
        recent = getattr(self.app, "recent_langs", None) or []
        favs = getattr(self.app, "favorite_langs", None) or []
        try:
            return get_prioritized_combo_values(langs, recent_codes=recent, favorite_codes=favs)
        except Exception:
            return [AUTO_COMBO_LABEL] + get_combo_values(langs)

    def refresh_lang_combo(self) -> None:
        vals = self._get_combo_values()
        if hasattr(self, "lang_cb"):
            cur_code = self._resolve_selected_lang_code()
            self.lang_cb.configure(values=vals)
            self.lang_var.set(self._code_to_combo_display(cur_code, vals))

    _refresh_lang_combo = refresh_lang_combo

    def _resolve_selected_lang_code(self) -> str:
        raw = re.sub(r"^[★☆⏱\s]+", "", str(self.lang_var.get() or "")).strip()
        if not raw or raw == AUTO_COMBO_LABEL or raw.upper().startswith("AUTO"):
            return "AUTO"
        return resolve_combo_to_code(raw, self._get_languages_list())

    def _code_to_combo_display(self, code: str, combo_vals: Optional[Sequence[str]] = None) -> str:
        c = re.sub(r"^[★☆⏱\s]+", "", str(code or "")).strip().upper()
        if not c or c == "AUTO":
            return AUTO_COMBO_LABEL
        vals = list(combo_vals) if combo_vals is not None else self._get_combo_values()
        langs = self._get_languages_list()
        for item in vals:
            if item != AUTO_COMBO_LABEL:
                cleaned = re.sub(r"^[★☆⏱\s]+", "", item).strip()
                if resolve_combo_to_code(cleaned, langs) == c:
                    return item
        for entry in langs:
            if str(entry.get("code", "")).upper() == c:
                return format_combo_label(entry)
        return AUTO_COMBO_LABEL

    def _apply_lang_hint(self, hint: str) -> None:
        h = (hint or "").strip()
        if not h:
            return
        langs = self._get_languages_list()
        code = ""
        hu = h.upper()
        known_codes = {str(e.get("code", "")).upper() for e in langs}
        if hu in known_codes:
            code = hu
        else:
            try:
                detected = detect_lang_code_from_hint(h, langs)
                if detected and detected.upper() in known_codes:
                    code = detected.upper()
            except Exception:
                code = ""
        if code:
            self.lang_var.set(self._code_to_combo_display(code))

    def _on_lang_selected(self, _event: Any = None) -> None:
        code = self._resolve_selected_lang_code()
        rec_fn = getattr(self.app, "_record_recent_lang_and_refresh", None)
        if code and code != "AUTO" and callable(rec_fn):
            try:
                rec_fn(code, save=True)
                return
            except Exception:
                pass
        self._save_app_settings()

    # ---------------- UI Construction ----------------

    def _build_ui(self) -> None:
        pw = ttk.Panedwindow(self.parent, orient=tk.VERTICAL)
        pw.pack(fill=tk.BOTH, expand=True)

        upper = ttk.Frame(pw)
        lower = ttk.Frame(pw)
        pw.add(upper, weight=0)
        pw.add(lower, weight=1)

        # 1. Input & Output Paths Frame + Drop Banner
        dir_frame = ttk.LabelFrame(
            upper,
            text=" 1. 待更新单语书、最新三语总库、旧版引文底稿（表格 .csv/.xlsx 或旧版 Word 库文件夹）与输出目录 ",
            padding=8,
        )
        dir_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        self.drop_banner = _make_drop_banner(
            dir_frame,
            "直接拖入「书籍更新」上级总目录，或分别拖入「待更新单语书」「最新三语总库」「旧版引文底表(.csv/.xlsx) / 旧版Word库文件夹」（点击可浏览）",
            self._browse_smart_folder,
        )
        self.drop_banner.pack(fill=tk.X, pady=(0, 6))

        paths_grid = ttk.Frame(dir_frame)
        paths_grid.pack(fill=tk.X)
        paths_grid.columnconfigure(1, weight=1)

        # Row 0: 待更新单语书
        self.lbl_book_input = ttk.Label(paths_grid, text="待更新单语书：")
        self.lbl_book_input.grid(row=0, column=0, sticky=tk.W, pady=2)
        self.ent_book_input = ttk.Entry(paths_grid, textvariable=self.book_input_var)
        self.ent_book_input.grid(row=0, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        book_btns = ttk.Frame(paths_grid)
        book_btns.grid(row=0, column=2, sticky=tk.W, pady=2)
        ttk.Button(
            book_btns,
            text="选文件夹",
            style="Compact.TButton",
            command=self._browse_book_dir,
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            book_btns,
            text="选多篇.docx",
            style="Compact.TButton",
            command=self._browse_book_files,
        ).pack(side=tk.LEFT)

        # Row 1: 最新三语总库
        self.lbl_corpus_dir = ttk.Label(paths_grid, text="最新三语总库：")
        self.lbl_corpus_dir.grid(row=1, column=0, sticky=tk.W, pady=2)
        self.ent_corpus_dir = ttk.Entry(paths_grid, textvariable=self.corpus_dir_var)
        self.ent_corpus_dir.grid(row=1, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        corpus_btns = ttk.Frame(paths_grid)
        corpus_btns.grid(row=1, column=2, sticky=tk.W, pady=2)
        ttk.Button(
            corpus_btns,
            text="浏览...",
            style="Compact.TButton",
            command=self._browse_corpus_dir,
        ).pack(side=tk.LEFT)

        # Row 2: 旧版引文底表/旧库 + 基准版本列
        self.lbl_baseline_file = ttk.Label(paths_grid, text="旧版引文底表/旧库：")
        self.lbl_baseline_file.grid(row=2, column=0, sticky=tk.W, pady=2)

        base_mid = ttk.Frame(paths_grid)
        base_mid.grid(row=2, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        base_mid.columnconfigure(0, weight=1)
        self.ent_baseline_file = ttk.Entry(base_mid, textvariable=self.baseline_file_var)
        self.ent_baseline_file.grid(row=0, column=0, sticky=tk.EW, padx=(0, 8))
        ttk.Label(base_mid, text="旧版基准列：").grid(row=0, column=1, sticky=tk.W)
        self.baseline_group_cb = ttk.Combobox(
            base_mid,
            textvariable=self.baseline_group_var,
            values=[AUTO_BASELINE_LABEL],
            width=18,
            state="readonly",
        )
        self.baseline_group_cb.grid(row=0, column=2, sticky=tk.W, padx=(2, 0))

        base_btns = ttk.Frame(paths_grid)
        base_btns.grid(row=2, column=2, sticky=tk.W, pady=2)
        ttk.Button(
            base_btns,
            text="选底表(.csv/.xlsx)",
            style="Compact.TButton",
            command=self._browse_baseline_file,
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            base_btns,
            text="选旧库文件夹",
            style="Compact.TButton",
            command=self._browse_baseline_dir,
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            base_btns,
            text="清空",
            style="Compact.TButton",
            command=self._clear_baseline_file,
        ).pack(side=tk.LEFT)

        # Row 3: 可选改点表（识别改前/改后列，在整本书范围搜索替换标题、摘自、经文与正文）
        self.lbl_optional_edits_file = ttk.Label(paths_grid, text="可选改点表：")
        self.lbl_optional_edits_file.grid(row=3, column=0, sticky=tk.W, pady=2)
        self.ent_optional_edits_file = ttk.Entry(paths_grid, textvariable=self.optional_edits_file_var)
        self.ent_optional_edits_file.grid(row=3, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        opt_ed_btns = ttk.Frame(paths_grid)
        opt_ed_btns.grid(row=3, column=2, sticky=tk.W, pady=2)
        ttk.Button(
            opt_ed_btns,
            text="选改点表(.xlsx/.csv)",
            style="Compact.TButton",
            command=self._browse_optional_edits_file,
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            opt_ed_btns,
            text="清空",
            style="Compact.TButton",
            command=self._clear_optional_edits_file,
        ).pack(side=tk.LEFT)

        # Row 4: 输出保存目录
        self.lbl_output_dir = ttk.Label(paths_grid, text="输出保存目录：")
        self.lbl_output_dir.grid(row=4, column=0, sticky=tk.W, pady=2)
        self.ent_output_dir = ttk.Entry(paths_grid, textvariable=self.output_dir_var)
        self.ent_output_dir.grid(row=4, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        out_btns = ttk.Frame(paths_grid)
        out_btns.grid(row=4, column=2, sticky=tk.W, pady=2)
        ttk.Button(
            out_btns,
            text="浏览...",
            style="Compact.TButton",
            command=self._browse_output_dir,
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(
            out_btns,
            text="打开目录",
            style="Compact.TButton",
            command=self._open_output_dir,
        ).pack(side=tk.LEFT)

        # Live Summary Blue Label
        sum_row = ttk.Frame(dir_frame)
        sum_row.pack(fill=tk.X, pady=(5, 0))
        self.lbl_summary = ttk.Label(
            sum_row,
            textvariable=self.summary_var,
            font=(_UI_FONT, _PT_9, "bold"),
            foreground="#1d4ed8",
        )
        self.lbl_summary.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 2. Update & Archive Options Frame
        opt_frame = ttk.LabelFrame(
            upper,
            text=" 2. 精准原句替换与复查报告选项（锁定段落号 · 旧稿原句一模一样才替换 · 不插正文批注 · 自动回搜总库出复查表） ",
            padding=8,
        )
        opt_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        opt_row1 = ttk.Frame(opt_frame)
        opt_row1.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(opt_row1, text="目标语种：").pack(side=tk.LEFT)
        self.lang_cb = ttk.Combobox(
            opt_row1,
            textvariable=self.lang_var,
            values=self._get_combo_values(),
            width=28,
            state="readonly",
        )
        self.lang_cb.pack(side=tk.LEFT, padx=(4, 8))
        self.lang_cb.bind("<<ComboboxSelected>>", self._on_lang_selected)

        open_lang_mgr = getattr(self.app, "_open_lang_manager", None)
        if callable(open_lang_mgr):
            ttk.Button(
                opt_row1,
                text="管理语种...",
                style="Compact.TButton",
                command=open_lang_mgr,
            ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Label(opt_row1, text="后缀日期：").pack(side=tk.LEFT)
        ttk.Entry(opt_row1, textvariable=self.date_var, width=10).pack(side=tk.LEFT, padx=(4, 14))

        ttk.Button(
            opt_row1,
            text="清空全部输入",
            style="Compact.TButton",
            command=self.reset_state,
        ).pack(side=tk.RIGHT)

        opt_row2 = ttk.Frame(opt_frame)
        opt_row2.pack(fill=tk.X, pady=1)
        ttk.Checkbutton(
            opt_row2,
            text="同步导出「黄底高亮审阅稿」（方便人工肉眼定位改点，不影响纯净最终稿）",
            variable=self.export_highlight_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT, padx=(0, 16))
        ttk.Checkbutton(
            opt_row2,
            text="导出最新《引文段落检查底表 (.xlsx/.csv)》留底供下次更新使用",
            variable=self.export_baseline_snap_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT)

        opt_row3 = ttk.Frame(opt_frame)
        opt_row3.pack(fill=tk.X, pady=(2, 0))
        ttk.Checkbutton(
            opt_row3,
            text="启用 AI 智能对齐复杂断句边界（自动处理 1句拆2句 / 多句合并防错位，并发调用密钥池内全部 API Key，推荐开启）",
            variable=self.enable_ai_conflict_var,
            command=self._save_app_settings,
        ).pack(side=tk.LEFT, padx=(0, 8))
        open_api_dlg = getattr(self.app, "_open_api_pool_dialog", None)
        if callable(open_api_dlg):
            ttk.Button(
                opt_row3,
                text="配置 API 密钥池...",
                style="Compact.TButton",
                command=open_api_dlg,
            ).pack(side=tk.LEFT)

        # 3. Primary Run Button + Progress Bar + Elapsed Timer + Stage Label
        run_frame = ttk.Frame(upper)
        run_frame.pack(side=tk.TOP, fill=tk.X, pady=(2, 4))

        self.btn_run = _make_run_button(
            self.app,
            run_frame,
            text="▶ 开始同步更新书籍并闭环自检",
            command=self._start_run,
        )
        self.btn_run.pack(side=tk.LEFT, padx=(0, 12))

        prog_right = ttk.Frame(run_frame)
        prog_right.pack(side=tk.LEFT, fill=tk.X, expand=True)

        status_top = ttk.Frame(prog_right)
        status_top.pack(fill=tk.X)
        self.stage_lbl = ttk.Label(
            status_top,
            textvariable=self.stage_var,
            font=(_UI_FONT, _PT_9, "bold"),
            foreground="#334155",
        )
        self.stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(
            status_top,
            textvariable=self.pct_timer_var,
            font=(_MONO_FONT, _PT_9, "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.RIGHT)

        ttk.Progressbar(
            prog_right,
            variable=self.progress_var,
            maximum=100.0,
            mode="determinate",
        ).pack(fill=tk.X, pady=(3, 0))

        # 4. Real-Time Log Pane (Lower Resizable Pane)
        log_frame = ttk.LabelFrame(
            lower,
            text=" 3. 完整句级防错位提取、锁定段落原句替换与回搜最新总库复查核对实时日志（可拖动分隔条调节高度） ",
            padding=6,
        )
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        log_top = ttk.Frame(log_frame)
        log_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            log_top,
            text="清空日志",
            style="Compact.TButton",
            command=self._clear_log,
        ).pack(side=tk.RIGHT)
        ttk.Label(
            log_top,
            text="旧版底表/旧库对齐、1拆N防错位句子提取、锁定段落原句精准替换与《引文回搜最新总库·人工复查核对表》生成详情：",
            foreground="#475569",
        ).pack(side=tk.LEFT)

        self.log_box = scrolledtext.ScrolledText(
            log_frame,
            height=7,
            font=(_MONO_FONT, _PT_9),
            bg="#f8fafc",
            fg="#0f172a",
            wrap=tk.WORD,
            state=tk.DISABLED,
        )
        self.log_box.pack(fill=tk.BOTH, expand=True)
        self._append_log_sync(
            "提示：支持选入「待更新多卷单语书」+「最新三语总库」+「旧版引文底表(.csv/.xlsx) 或 旧版Word总库文件夹」；"
            "程序锁定所属分册与段落序号执行 100% 原句一模一样精准替换（自动保护改主语/删连词句不误动、不插批注），并在替换后回搜最新总库输出红蓝标词《人工复查核对表》。"
        )

    # ---------------- Drag & Drop Registration & Smart Routing ----------------

    def register_dnd_targets(self, dnd: Any) -> None:
        """Register drop banner and all path entry/label widgets for native file/folder drag-and-drop."""
        bindings: List[Tuple[tk.Misc, Callable[[List[Path]], None]]] = [
            (self.drop_banner, self.handle_fallback_drop),
            (self.lbl_book_input, self._on_drop_book_input),
            (self.ent_book_input, self._on_drop_book_input),
            (self.lbl_corpus_dir, self._on_drop_corpus_dir),
            (self.ent_corpus_dir, self._on_drop_corpus_dir),
            (self.lbl_baseline_file, self._on_drop_baseline_file),
            (self.ent_baseline_file, self._on_drop_baseline_file),
            (self.lbl_optional_edits_file, self._on_drop_optional_edits_file),
            (self.ent_optional_edits_file, self._on_drop_optional_edits_file),
            (self.lbl_output_dir, self._on_drop_output_dir),
            (self.ent_output_dir, self._on_drop_output_dir),
        ]
        for widget, cb in bindings:
            wid = id(widget)
            if wid in self._dnd_registered_ids:
                continue
            self._dnd_registered_ids.add(wid)
            _register_dnd_widget(dnd, widget, cb)

    def handle_fallback_drop(self, paths: Sequence[Path]) -> None:
        """Smart-detect dropped umbrella folder or individual book/corpus/baseline items."""
        if not paths:
            return
        self._consume_autoclear()
        resolved = [Path(p).resolve() for p in paths if p is not None]
        if not resolved:
            return

        # Single explicitly named output folder drop
        if len(resolved) == 1 and resolved[0].is_dir():
            nm_l = resolved[0].name.lower()
            if any(k in nm_l for k in ("输出", "output", "结果")) and not list(resolved[0].glob("*.csv")):
                self.output_dir_var.set(str(resolved[0]))
                self._append_log(f"📥 已设定【输出保存目录】：{resolved[0]}")
                self._refresh_summary_now()
                return

        self._apply_smart_detect(resolved)

    def _apply_smart_detect(self, paths: Sequence[Path]) -> None:
        _ensure_book_updater_loaded()
        detected: Dict[str, Any] = {}
        if callable(smart_detect_book_update_inputs):
            try:
                res = smart_detect_book_update_inputs(paths)
                if isinstance(res, dict):
                    detected = res
            except Exception as ex:
                self._append_log(f"⚠️ 智能识别输入路径时出现提示：{ex}")

        applied_parts: List[str] = []
        ref_parent: Optional[Path] = None

        # If a single parent directory was dropped and sub-items were detected inside it, use that parent for output
        if len(paths) == 1 and paths[0].is_dir():
            top_d = paths[0].resolve()
            b_dir_raw = str(detected.get("book_dir") or "").strip()
            c_dir_raw = str(detected.get("corpus_dir") or "").strip()
            if (b_dir_raw and Path(b_dir_raw).resolve() != top_d) or (
                c_dir_raw and Path(c_dir_raw).resolve() != top_d
            ):
                ref_parent = top_d

        book_dir = str(detected.get("book_dir") or "").strip()
        book_files = [str(x).strip() for x in (detected.get("book_files") or []) if str(x).strip()]
        corpus_dir = str(detected.get("corpus_dir") or "").strip()
        baseline_file = str(detected.get("baseline_file") or "").strip()
        opt_edits_file = str(detected.get("optional_edits_file") or "").strip()
        lang_hint = str(detected.get("lang_hint") or "").strip()

        if book_dir and Path(book_dir).is_dir():
            bp = Path(book_dir).resolve()
            self.book_input_var.set(str(bp))
            applied_parts.append(f"单语书目录={bp.name}")
            if ref_parent is None:
                ref_parent = bp.parent
        elif book_files:
            resolved_bfs = [str(Path(f).resolve()) for f in book_files if Path(f).is_file()]
            if resolved_bfs:
                self.book_input_var.set("; ".join(resolved_bfs))
                applied_parts.append(f"单语书={len(resolved_bfs)}篇.docx")
                if ref_parent is None:
                    ref_parent = Path(resolved_bfs[0]).parent.parent if Path(resolved_bfs[0]).parent.name else Path(resolved_bfs[0]).parent

        if corpus_dir and Path(corpus_dir).is_dir():
            cp = Path(corpus_dir).resolve()
            self.corpus_dir_var.set(str(cp))
            applied_parts.append(f"三语总库={cp.name}")
            if ref_parent is None:
                ref_parent = cp.parent

        if baseline_file and Path(baseline_file).exists():
            bfp = Path(baseline_file).resolve()
            self.baseline_file_var.set(str(bfp))
            applied_parts.append(f"旧版基准={bfp.name}")
            if ref_parent is None:
                ref_parent = bfp.parent

        if opt_edits_file and Path(opt_edits_file).is_file():
            ofp = Path(opt_edits_file).resolve()
            self.optional_edits_file_var.set(str(ofp))
            applied_parts.append(f"可选改点表={ofp.name}")
            if ref_parent is None:
                ref_parent = ofp.parent

        if lang_hint:
            self._apply_lang_hint(lang_hint)

        # Fallback heuristics if `smart_detect_book_update_inputs` returned nothing (e.g. partial drop)
        if not applied_parts:
            docx_drops: List[str] = []
            for rp in paths:
                if rp.is_file():
                    suf = rp.suffix.lower()
                    if suf in (".csv", ".xlsx"):
                        self.baseline_file_var.set(str(rp))
                        applied_parts.append(f"检查底表={rp.name}")
                        if ref_parent is None:
                            ref_parent = rp.parent
                    elif suf == ".docx" and not rp.name.startswith("~$"):
                        docx_drops.append(str(rp))
                        if ref_parent is None:
                            ref_parent = rp.parent
                elif rp.is_dir():
                    nm = rp.name.lower()
                    if any(k in nm for k in ("输出", "output", "结果")):
                        self.output_dir_var.set(str(rp))
                        applied_parts.append(f"输出目录={rp.name}")
                    elif any(k in nm for k in ctok("book_dir_keywords")) or not self.book_input_var.get().strip():
                        self.book_input_var.set(str(rp))
                        applied_parts.append(f"单语书目录={rp.name}")
                        if ref_parent is None:
                            ref_parent = rp.parent
                    else:
                        self.corpus_dir_var.set(str(rp))
                        applied_parts.append(f"三语总库={rp.name}")
                        if ref_parent is None:
                            ref_parent = rp.parent
            if docx_drops:
                self.book_input_var.set("; ".join(docx_drops))
                applied_parts.append(f"单语书={len(docx_drops)}篇.docx")

        if ref_parent is not None and not self.output_dir_var.get().strip():
            default_out = ref_parent / "书籍更新输出"
            self.output_dir_var.set(str(default_out))
            applied_parts.append(f"默认输出={default_out.name}")

        self._refresh_baseline_groups_now()
        self._refresh_summary_now()
        if applied_parts:
            joined = "  ｜  ".join(applied_parts)
            self._append_log(f"📥 智能识别并填入：{joined}")
            self.stage_var.set(f"📥 已自动识别：{joined}")

    def _on_drop_book_input(self, paths: Sequence[Path]) -> None:
        if not paths:
            return
        self._consume_autoclear()
        resolved = [p.resolve() for p in paths]
        # If user dropped an umbrella folder containing subdirs (and no direct .docx), run smart detect
        if len(resolved) == 1 and resolved[0].is_dir():
            direct_docx = [x for x in resolved[0].glob("*.docx") if not x.name.startswith("~$")]
            has_csv_or_sub = bool(list(resolved[0].glob("*.csv")) or list(resolved[0].glob("*.xlsx")))
            if not direct_docx and has_csv_or_sub:
                self._apply_smart_detect(resolved)
                return
            self.book_input_var.set(str(resolved[0]))
            self._auto_default_output_dir(resolved[0].parent)
            self._append_log(f"📥 已填入【待更新单语书目录】：{resolved[0]}")
            self._refresh_summary_now()
            return

        docx_files = [str(p) for p in resolved if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$")]
        if docx_files:
            self.book_input_var.set("; ".join(docx_files))
            self._auto_default_output_dir(Path(docx_files[0]).parent.parent)
            self._append_log(f"📥 已填入【待更新单语书】：共 {len(docx_files)} 篇 .docx")
            self._refresh_summary_now()
            return
        # Fallback to smart detect if mixed items were dropped
        self._apply_smart_detect(resolved)

    def _on_drop_corpus_dir(self, paths: Sequence[Path]) -> None:
        if not paths:
            return
        self._consume_autoclear()
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.corpus_dir_var.set(str(target))
            self._apply_lang_hint(target.name)
            self._auto_default_output_dir(target.parent)
            self._append_log(f"📥 已填入【最新三语总库】：{target}")
            self._refresh_summary_now()

    def _on_drop_baseline_file(self, paths: Sequence[Path]) -> None:
        if not paths:
            return
        self._consume_autoclear()
        _ensure_book_updater_loaded()
        for p in paths:
            rp = p.resolve()
            if rp.is_dir():
                self.baseline_file_var.set(str(rp))
                self._apply_lang_hint(rp.name)
                self._auto_default_output_dir(rp.parent)
                self._refresh_baseline_groups_now()
                self._refresh_summary_now()
                self._append_log(f"📥 已填入【旧版 Word 引文库目录】：{rp.name}")
                return
            if rp.is_file() and rp.suffix.lower() in (".csv", ".xlsx"):
                if callable(is_optional_edits_table):
                    try:
                        has_grps = bool(callable(inspect_baseline_table_groups) and inspect_baseline_table_groups(rp))
                        if not has_grps and is_optional_edits_table(rp):
                            self.optional_edits_file_var.set(str(rp))
                            self._auto_default_output_dir(rp.parent)
                            self._refresh_summary_now()
                            self._append_log(f"📥 检测到改前/改后列，已自动填入【可选改点表】：{rp.name}")
                            return
                    except Exception:
                        pass
                self.baseline_file_var.set(str(rp))
                self._apply_lang_hint(rp.stem)
                self._auto_default_output_dir(rp.parent)
                self._refresh_baseline_groups_now()
                self._refresh_summary_now()
                self._append_log(f"📥 已填入【旧版引文底表】：{rp.name}")
                return
        messagebox.showwarning("提示", "请拖入 .csv / .xlsx 格式的《旧版引文段落底表》，或包含旧版 .docx 的旧版总库文件夹。")

    def _on_drop_optional_edits_file(self, paths: Sequence[Path]) -> None:
        if not paths:
            return
        self._consume_autoclear()
        for p in paths:
            rp = p.resolve()
            if rp.is_file() and rp.suffix.lower() in (".xlsx", ".csv"):
                self.optional_edits_file_var.set(str(rp))
                self._auto_default_output_dir(rp.parent)
                self._refresh_summary_now()
                self._append_log(f"📥 已填入【可选改点表】：{rp.name}")
                return
        messagebox.showwarning("提示", "请拖入包含「改前」「改后」列的 .xlsx 或 .csv 改点表文件。")

    def _on_drop_output_dir(self, paths: Sequence[Path]) -> None:
        if not paths:
            return
        self._consume_autoclear()
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.output_dir_var.set(str(target))
            self._append_log(f"📥 已设定【输出保存目录】：{target}")

    def _auto_default_output_dir(self, ref_parent: Optional[Path]) -> None:
        if ref_parent is not None and not self.output_dir_var.get().strip():
            try:
                self.output_dir_var.set(str(ref_parent.resolve() / "书籍更新输出"))
            except Exception:
                pass

    # ---------------- Browse & Clear Callbacks ----------------

    def _browse_smart_folder(self) -> None:
        d = filedialog.askdirectory(title="选择「书籍更新」上级总目录（或「待更新单语书」目录）")
        if d:
            self._consume_autoclear()
            self._apply_smart_detect([Path(d).resolve()])

    def _browse_book_dir(self) -> None:
        d = filedialog.askdirectory(title="选择「待更新单语书」文件夹（如：单语稿）")
        if d:
            self._consume_autoclear()
            dp = Path(d).resolve()
            direct_docx = [x for x in dp.glob("*.docx") if not x.name.startswith("~$")]
            if not direct_docx and (list(dp.glob("*.csv")) or list(dp.glob("*.xlsx"))):
                self._apply_smart_detect([dp])
                return
            self.book_input_var.set(str(dp))
            self._auto_default_output_dir(dp.parent)
            self._append_log(f"📂 已选择【待更新单语书目录】：{dp}")
            self._refresh_summary_now()

    def _browse_book_files(self) -> None:
        files = filedialog.askopenfilenames(
            title="选择一篇或多篇待更新单语书 (.docx)",
            filetypes=[("Word 文档", "*.docx"), ("所有文件", "*.*")],
        )
        if files:
            self._consume_autoclear()
            cleaned = [str(Path(f).resolve()) for f in files if not Path(f).name.startswith("~$")]
            if cleaned:
                self.book_input_var.set("; ".join(cleaned))
                self._auto_default_output_dir(Path(cleaned[0]).parent.parent)
                self._append_log(f"📄 已选择 {len(cleaned)} 篇待更新单语书 (.docx)")
                self._refresh_summary_now()

    def _browse_corpus_dir(self) -> None:
        d = filedialog.askdirectory(title="选择「最新三语总库」目录（含多卷及零散三语 .docx）")
        if d:
            self._consume_autoclear()
            dp = Path(d).resolve()
            self.corpus_dir_var.set(str(dp))
            self._apply_lang_hint(dp.name)
            self._auto_default_output_dir(dp.parent)
            self._append_log(f"📚 已选择【最新三语总库】：{dp}")
            self._refresh_summary_now()

    def _browse_baseline_file(self) -> None:
        f = filedialog.askopenfilename(
            title="选择《旧版引文段落底表》(.csv / .xlsx)",
            filetypes=[("表格文件 (.csv / .xlsx)", "*.csv *.xlsx"), ("CSV 表格", "*.csv"), ("Excel 表格", "*.xlsx")],
        )
        if f:
            self._consume_autoclear()
            fp = Path(f).resolve()
            _ensure_book_updater_loaded()
            if callable(is_optional_edits_table):
                try:
                    has_grps = bool(callable(inspect_baseline_table_groups) and inspect_baseline_table_groups(fp))
                    if not has_grps and is_optional_edits_table(fp):
                        self.optional_edits_file_var.set(str(fp))
                        self._auto_default_output_dir(fp.parent)
                        self._refresh_summary_now()
                        self._append_log(f"📝 检测到改前/改后列，已自动载入至【可选改点表】：{fp.name}")
                        return
                except Exception:
                    pass
            self.baseline_file_var.set(str(fp))
            self._apply_lang_hint(fp.stem)
            self._auto_default_output_dir(fp.parent)
            self._refresh_baseline_groups_now()
            self._refresh_summary_now()
            self._append_log(f"📊 已载入【旧版引文底表】：{fp.name}")

    def _browse_baseline_dir(self) -> None:
        d = filedialog.askdirectory(title="选择「旧版 Word 引文库」文件夹（含旧版三语或单语 .docx）")
        if d:
            self._consume_autoclear()
            dp = Path(d).resolve()
            self.baseline_file_var.set(str(dp))
            self._apply_lang_hint(dp.name)
            self._auto_default_output_dir(dp.parent)
            self._refresh_baseline_groups_now()
            self._refresh_summary_now()
            self._append_log(f"📂 已载入【旧版 Word 引文库目录】：{dp}")

    def _browse_optional_edits_file(self) -> None:
        f = filedialog.askopenfilename(
            title="选择可选改点表 (.xlsx / .csv，自动识别「改前」「改后」列进行全书替换)",
            filetypes=[("Excel / CSV 表格", "*.xlsx *.csv"), ("Excel 表格", "*.xlsx"), ("CSV 表格", "*.csv")],
        )
        if f:
            self._consume_autoclear()
            fp = Path(f).resolve()
            self.optional_edits_file_var.set(str(fp))
            self._auto_default_output_dir(fp.parent)
            self._refresh_summary_now()
            self._append_log(f"📝 已载入【可选改点表】：{fp.name}")

    def _clear_optional_edits_file(self) -> None:
        self._consume_autoclear()
        self.optional_edits_file_var.set("")
        self._refresh_summary_now()
        self._append_log("ℹ️ 已清空可选改点表。")

    def _clear_baseline_file(self) -> None:
        self._consume_autoclear()
        self.baseline_file_var.set("")
        self._last_detected_baseline_label = ""
        self._refresh_baseline_groups_now()
        self._refresh_summary_now()
        self._append_log("ℹ️ 已清空段落检查底表，当前将使用「无底表总库直连检索模式」。")

    def _browse_output_dir(self) -> None:
        d = filedialog.askdirectory(title="选择书籍更新结果输出保存目录")
        if d:
            self._consume_autoclear()
            self.output_dir_var.set(str(Path(d).resolve()))

    def _open_output_dir(self) -> None:
        candidates = [self._last_out_dir, self.output_dir_var.get().strip()]
        for c in candidates:
            if c and Path(c).is_dir():
                open_path_in_os(c)
                return
        messagebox.showinfo("提示", "请先选择真实存在的输出保存目录，或先执行一次更新自动创建目录。")

    # ---------------- Baseline Group Inspection & Live Summary ----------------

    def _on_baseline_path_changed(self, *_args: Any) -> None:
        self._last_detected_baseline_label = ""
        self._schedule_summary_refresh()

    def _schedule_summary_refresh(self, *_args: Any) -> None:
        root = self._ui_root()
        if self._summary_after_id is not None:
            try:
                root.after_cancel(self._summary_after_id)
            except Exception:
                pass
        try:
            self._summary_after_id = root.after(120, self._on_debounced_refresh)
        except Exception:
            self._summary_after_id = None

    def _on_debounced_refresh(self) -> None:
        self._summary_after_id = None
        self._refresh_baseline_groups_now()
        self._refresh_summary_now()

    def _get_baseline_groups(self, path_str: str) -> List[Dict[str, Any]]:
        raw = (path_str or "").strip()
        if not raw:
            self._baseline_groups_cache = ("", [])
            return []
        try:
            fp = Path(raw).resolve()
        except Exception:
            return []
        if fp.is_dir():
            return [{"label": f"旧版Word库({fp.name})", "zh_col": 0, "en_col": 1, "tgt_col": 2, "is_docx_dir": True}]
        if not fp.is_file() or fp.suffix.lower() not in (".csv", ".xlsx"):
            self._baseline_groups_cache = ("", [])
            return []
        cache_key = f"{os.path.normcase(str(fp))}:{fp.stat().st_mtime_ns}:{fp.stat().st_size}"
        if self._baseline_groups_cache[0] == cache_key:
            return self._baseline_groups_cache[1]

        _ensure_book_updater_loaded()
        groups: List[Dict[str, Any]] = []
        if callable(inspect_baseline_table_groups):
            try:
                raw_groups = inspect_baseline_table_groups(fp)
                if isinstance(raw_groups, list):
                    groups = [g for g in raw_groups if isinstance(g, dict) and str(g.get("label", "")).strip()]
            except Exception:
                groups = []
        self._baseline_groups_cache = (cache_key, groups)
        return groups

    def _refresh_baseline_groups_now(self) -> None:
        if not hasattr(self, "baseline_group_cb"):
            return
        raw_base = self.baseline_file_var.get().strip()
        groups = self._get_baseline_groups(raw_base)
        disp_map: Dict[str, str] = {}
        values: List[str] = [AUTO_BASELINE_LABEL]
        seen_disp: Set[str] = {AUTO_BASELINE_LABEL}

        for g in groups:
            lbl = str(g.get("label") or "").strip()
            if not lbl:
                continue
            zh_c = g.get("zh_col")
            tgt_c = g.get("tgt_col")
            if g.get("is_docx_dir"):
                disp = lbl
            elif g.get("single_col") and isinstance(tgt_c, int):
                disp = f"{lbl} (第{tgt_c + 1}列)"
            elif isinstance(zh_c, int) and isinstance(tgt_c, int):
                disp = f"{lbl} (第{zh_c + 1}-{tgt_c + 1}列)"
            else:
                disp = lbl
            if disp in seen_disp:
                disp = f"{disp}#{len(values)}"
            seen_disp.add(disp)
            disp_map[disp] = lbl
            disp_map[lbl] = lbl
            values.append(disp)

        self._baseline_display_to_label = disp_map
        self.baseline_group_cb.configure(values=values)
        cur = self.baseline_group_var.get().strip()
        if cur not in seen_disp:
            if cur in disp_map:
                # Match raw label to display label
                matched_disp = next((k for k, v in disp_map.items() if v == cur and k in seen_disp), AUTO_BASELINE_LABEL)
                self.baseline_group_var.set(matched_disp)
            else:
                self.baseline_group_var.set(AUTO_BASELINE_LABEL)

    def _resolve_baseline_group_arg(self) -> str:
        cur = self.baseline_group_var.get().strip()
        if not cur or cur == AUTO_BASELINE_LABEL or cur.lower() == "auto":
            return "auto"
        return self._baseline_display_to_label.get(cur, cur)

    @staticmethod
    def _parse_book_inputs_and_files(raw_book_str: str) -> Tuple[List[Path], List[Path], str]:
        """
        Return `(pipeline_book_inputs, detected_docx_files, display_source_label)` from `raw_book_str`.
        Supports either a directory path or semicolon-separated `.docx` file paths.
        """
        raw = (raw_book_str or "").strip()
        if not raw:
            return [], [], ""
        parts = [seg.strip().strip('"').strip("'") for seg in raw.split(";") if seg.strip().strip('"').strip("'")]
        if len(parts) == 1:
            try:
                p = Path(parts[0]).resolve()
            except Exception:
                return [], [], ""
            if p.is_dir():
                top_docx = sorted(x for x in p.glob("*.docx") if not x.name.startswith(("~$", ".")))
                if not top_docx:
                    top_docx = sorted(x for x in p.rglob("*.docx") if not x.name.startswith(("~$", ".")))
                return [p], top_docx, p.name
            if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"):
                return [p], [p], p.name
            return [], [], ""

        files: List[Path] = []
        for seg in parts:
            try:
                fp = Path(seg).resolve()
                if fp.is_file() and fp.suffix.lower() == ".docx" and not fp.name.startswith("~$"):
                    files.append(fp)
            except Exception:
                continue
        label = f"{files[0].parent.name} 等选定文件" if files else ""
        return files, files, label

    @staticmethod
    def _infer_filename_mmdd_hint(docx_files: Sequence[Path], groups: Sequence[Dict[str, Any]]) -> str:
        """Quickly hint which baseline group matches the book filenames' `MMDD` date (e.g. `20261123` -> `1123`)."""
        if not docx_files or not groups:
            return ""
        group_labels = [str(g.get("label", "")).strip() for g in groups if str(g.get("label", "")).strip()]
        if len(group_labels) == 1:
            return group_labels[0]
        mmdd_counts: Dict[str, int] = {}
        for fp in docx_files[:10]:
            for m8 in re.findall(r"20\d{2}(\d{4})", fp.stem):
                mmdd_counts[m8] = mmdd_counts.get(m8, 0) + 1
            for m4 in re.findall(r"(?<!\d)(\d{4})(?!\d)", fp.stem):
                mmdd_counts[m4] = mmdd_counts.get(m4, 0) + 1
        for lbl in group_labels:
            if lbl in mmdd_counts:
                return lbl
        return ""

    def _refresh_summary_now(self) -> None:
        _, docx_files, book_src = self._parse_book_inputs_and_files(self.book_input_var.get())
        corpus_raw = self.corpus_dir_var.get().strip()
        base_raw = self.baseline_file_var.get().strip()
        opt_raw = self.optional_edits_file_var.get().strip()

        if not docx_files and not corpus_raw and not base_raw and not opt_raw:
            self.summary_var.set(
                "当前尚未选入单语书与总库  ｜  支持拖入「书籍更新」上级总目录一键自动识别全部路径"
            )
            return

        if docx_files:
            book_part = f"待更新单语书：{len(docx_files)} 篇 .docx（{book_src}）"
        elif self.book_input_var.get().strip():
            book_part = "待更新单语书：0 篇有效 .docx（请核对路径）"
        else:
            book_part = "待更新单语书：未选择"

        if corpus_raw and Path(corpus_raw).is_dir():
            corpus_part = f"最新三语总库：{Path(corpus_raw).resolve().name}"
        elif corpus_raw:
            corpus_part = "最新三语总库：路径不存在"
        else:
            corpus_part = "最新三语总库：未选择"

        if base_raw and Path(base_raw).is_dir():
            mode_part = f"锁定段落·原句精准替换 [旧版Word库: {Path(base_raw).name}]"
        elif base_raw and Path(base_raw).is_file():
            groups = self._get_baseline_groups(base_raw)
            chosen_lbl = self._resolve_baseline_group_arg()
            if chosen_lbl != "auto":
                col_tag = f"基准列: {chosen_lbl}"
            elif self._last_detected_baseline_label:
                col_tag = f"基准列: {self._last_detected_baseline_label}"
            else:
                hint_lbl = self._infer_filename_mmdd_hint(docx_files, groups)
                if hint_lbl:
                    col_tag = f"基准列: {hint_lbl} (自动识别)"
                elif groups:
                    cand = "/".join(str(g.get("label", "")) for g in groups[:4])
                    col_tag = f"基准列: 自动识别 ({cand})"
                else:
                    col_tag = "基准列: 自动识别"
            mode_part = f"锁定段落·原句精准替换 [{col_tag}]"
        elif base_raw:
            mode_part = "旧版底表/旧库路径无效（请重选或清空）"
        else:
            mode_part = "无旧版底表·总库直连检索模式"

        if opt_raw and Path(opt_raw).is_file():
            mode_part += f" + 可选改点表 ({Path(opt_raw).name})"

        self.summary_var.set(f"{book_part}  ｜  {corpus_part}  ｜  {mode_part}")

    # ---------------- Reset, Auto-Clear & Timer ----------------

    def reset_state(self) -> None:
        """Clear all task paths, logs, and progress (called on manual reset or post-run auto-clear)."""
        if self._running:
            return
        self._needs_autoclear = False
        self._last_detected_baseline_label = ""
        self.book_input_var.set("")
        self.corpus_dir_var.set("")
        self.baseline_file_var.set("")
        self.baseline_group_var.set(AUTO_BASELINE_LABEL)
        self.optional_edits_file_var.set("")
        self.output_dir_var.set("")
        self.lang_var.set(AUTO_COMBO_LABEL)
        self.date_var.set(datetime.now().strftime("%Y%m%d"))
        self._refresh_baseline_groups_now()
        self._refresh_summary_now()
        self.progress_var.set(0.0)
        self.pct_timer_var.set("0%")
        self.stage_var.set("状态：就绪（上次任务记录已清空，请拖入或选择新一批书籍与总库）")
        self._clear_log()

    def on_parent_tab_switched(self) -> None:
        if not self._running and self._needs_autoclear:
            self.reset_state()

    def _consume_autoclear(self) -> None:
        if not self._running and self._needs_autoclear:
            self.reset_state()

    def _start_elapsed_timer(self) -> None:
        self._run_start_ts = time.perf_counter()
        self._current_pct = 0.0
        self._tick_timer()

    def _stop_elapsed_timer(self) -> None:
        if self._timer_after_id is not None:
            try:
                self._ui_root().after_cancel(self._timer_after_id)
            except Exception:
                pass
            self._timer_after_id = None

    def _tick_timer(self) -> None:
        if not self._running:
            return
        elapsed = max(0, int(time.perf_counter() - self._run_start_ts))
        mm, ss = divmod(elapsed, 60)
        self.pct_timer_var.set(f"{int(round(self._current_pct))}%  ({mm:02d}:{ss:02d})")
        try:
            self._timer_after_id = self._ui_root().after(250, self._tick_timer)
        except Exception:
            self._timer_after_id = None

    # ---------------- Logging & Thread-Safe UI Updates ----------------

    def _clear_log(self) -> None:
        if hasattr(self, "log_box"):
            self.log_box.configure(state=tk.NORMAL)
            self.log_box.delete("1.0", tk.END)
            self.log_box.configure(state=tk.DISABLED)

    def _append_log_sync(self, msg: str) -> None:
        if not hasattr(self, "log_box"):
            return
        self.log_box.configure(state=tk.NORMAL)
        self.log_box.insert(tk.END, msg + "\n")
        self.log_box.see(tk.END)
        self.log_box.configure(state=tk.DISABLED)

    def _append_log(self, msg: str) -> None:
        self._ui_after(lambda m=msg: self._append_log_sync(m))

    def _set_progress(self, pct: float, stage_text: str) -> None:
        def _do() -> None:
            clamped = max(0.0, min(100.0, float(pct)))
            self._current_pct = clamped
            self.progress_var.set(clamped)
            elapsed = max(0, int(time.perf_counter() - self._run_start_ts)) if self._run_start_ts > 0 else 0
            mm, ss = divmod(elapsed, 60)
            self.pct_timer_var.set(f"{int(round(clamped))}%  ({mm:02d}:{ss:02d})")
            if stage_text:
                prefix = "" if stage_text.startswith(("状态：", "✅", "❌", "⚠️")) else "状态："
                self.stage_var.set(f"{prefix}{stage_text}")

        self._ui_after(_do)

    def _set_busy(self, busy: bool) -> None:
        self._running = busy
        st = tk.DISABLED if busy else tk.NORMAL
        try:
            self.btn_run.configure(state=st)
        except Exception:
            pass
        if busy:
            self._start_elapsed_timer()
        else:
            self._stop_elapsed_timer()

    def _get_ai_pool_and_model(self) -> Tuple[Any, str, str]:
        keys_fn = getattr(self.app, "_get_all_keys_list", None)
        rot_fn = getattr(self.app, "_get_rotation_mode_code", None)
        mod_fn = getattr(self.app, "_get_model_id", None)
        mode_fn = getattr(self.app, "_get_api_mode_code", None)
        keys = list(keys_fn()) if callable(keys_fn) else []
        rot = str(rot_fn()) if callable(rot_fn) else "round_robin"
        model_id = normalize_allowed_model_id(str(mod_fn()) if callable(mod_fn) else "gemini-3.5-flash-lite")
        api_mode = str(mode_fn()) if callable(mode_fn) else "auto"
        pool = get_shared_key_pool(keys, rotation_mode=rot) if keys else None
        return pool, (model_id or "gemini-3.5-flash-lite"), (api_mode or "auto")

    # ---------------- Pipeline Execution ----------------

    def _start_run(self) -> None:
        if self._running:
            return
        if not _ensure_book_updater_loaded() or not callable(run_book_update_pipeline):
            messagebox.showerror("模块未就绪", "未找到 book_updater.run_book_update_pipeline 核心引擎模块，请检查程序完整性。")
            return

        book_inputs, docx_files, _ = self._parse_book_inputs_and_files(self.book_input_var.get())
        corpus_raw = self.corpus_dir_var.get().strip()
        base_raw = self.baseline_file_var.get().strip()
        opt_raw = self.optional_edits_file_var.get().strip()
        out_raw = self.output_dir_var.get().strip()

        if not book_inputs or not docx_files:
            messagebox.showwarning(
                "提示",
                "请先选择或拖入【待更新单语书】（包含单语书 .docx 的文件夹，或多篇 .docx 文件）。",
            )
            return
        if not corpus_raw or not Path(corpus_raw).is_dir():
            messagebox.showwarning("提示", "请先选择或拖入有效的【最新三语总库】文件夹。")
            return
        if base_raw and not Path(base_raw).exists():
            messagebox.showwarning(
                "提示",
                "所填写的【旧版引文底表/旧库】不存在！请重新选择有效的 .csv / .xlsx 文件或旧版 Word 库文件夹，或点击「清空」。",
            )
            return
        if opt_raw and not Path(opt_raw).is_file():
            messagebox.showwarning(
                "提示",
                "所填写的【可选改点表】文件不存在！请重新选择有效的 .xlsx / .csv 改点表文件，或点击「清空」。",
            )
            return

        corpus_p = Path(corpus_raw).resolve()
        if base_raw and Path(base_raw).is_dir():
            if os.path.normcase(str(Path(base_raw).resolve())) == os.path.normcase(str(corpus_p)):
                messagebox.showwarning("提示", "【旧版 Word 引文库目录】与【最新三语总库目录】不能是同一个文件夹！")
                return
        for bi in book_inputs:
            if bi.is_dir() and os.path.normcase(str(bi.resolve())) == os.path.normcase(str(corpus_p)):
                messagebox.showwarning("提示", "【待更新单语书目录】与【最新三语总库目录】不能是同一个文件夹！")
                return

        if not out_raw:
            ref_p = book_inputs[0].parent if book_inputs[0].is_dir() else book_inputs[0].parent.parent
            out_raw = str(ref_p / "书籍更新输出")
            self.output_dir_var.set(out_raw)

        out_p = Path(out_raw).resolve()
        for bi in book_inputs:
            bi_dir = bi.resolve() if bi.is_dir() else bi.resolve().parent
            if os.path.normcase(str(out_p)) == os.path.normcase(str(bi_dir)):
                messagebox.showwarning("提示", "为保护原稿安全，【输出保存目录】不能与【待更新单语书】所在目录完全相同！")
                return

        baseline_p: Optional[Path] = Path(base_raw).resolve() if base_raw else None
        opt_edits_p: Optional[Path] = Path(opt_raw).resolve() if opt_raw else None
        baseline_label = self._resolve_baseline_group_arg() if baseline_p is not None else "auto"
        date_s = self.date_var.get().strip() or datetime.now().strftime("%Y%m%d")
        export_hl = bool(self.export_highlight_var.get())
        export_snap = bool(self.export_baseline_snap_var.get())
        insert_comments = False
        want_ai = bool(self.enable_ai_conflict_var.get())
        pool, model_name, api_mode = self._get_ai_pool_and_model()
        use_ai = bool(want_ai and pool is not None)
        lang_code = self._resolve_selected_lang_code()

        self._save_app_settings()
        self._last_out_dir = str(out_p)
        self._set_busy(True)

        mode_banner = (
            f"锁定段落·原句精准替换模式（旧版基准：{baseline_p.name}，列/库：{baseline_label}）"
            if baseline_p is not None
            else "无旧版底表·总库直连检索模式（自动导出最新快照底表与复查表）"
        )
        if opt_edits_p is not None:
            mode_banner += f" + 可选改点表全文替换（{opt_edits_p.name}）"
        self._append_log("=" * 70)
        self._append_log(f"🚀 启动【书籍改点更新】 ｜ 单语书 {len(docx_files)} 篇 ｜ {mode_banner}")
        if use_ai and pool is not None:
            self._append_log(f"🤖 AI 复杂断句边界对齐（1拆N / N合1 防错位）已开启：共接入 {len(pool)} 个 API Key（模型：{model_name}）")
        elif want_ai and pool is None:
            self._append_log("ℹ️ 当前未配置 API Key，将使用本地动态规划（DP）完整句级防错位对齐引擎。")

        def _worker() -> None:
            t0 = time.perf_counter()
            try:
                res = _call_compatible(
                    run_book_update_pipeline,
                    book_inputs=book_inputs,
                    corpus_dir=corpus_p,
                    output_dir=out_p,
                    baseline_table_path=baseline_p,
                    baseline_group_label=baseline_label,
                    optional_edits_table_path=opt_edits_p,
                    date_suffix=date_s,
                    export_highlight_copy=export_hl,
                    export_baseline_snapshot=export_snap,
                    insert_word_comments=insert_comments,
                    enable_ai_conflict_assist=use_ai,
                    api_key_pool=pool if use_ai else None,
                    model_name=model_name,
                    api_mode=api_mode,
                    lang=lang_code,
                    log_fn=self._append_log,
                    progress_fn=self._set_progress,
                )
                elapsed_s = time.perf_counter() - t0
                self._on_pipeline_succeeded(res, elapsed_s)
            except Exception as ex:
                err_txt = str(ex).strip() or repr(ex)
                self._append_log(f"❌ 书籍改点更新执行失败：{err_txt}")
                self._set_progress(0.0, f"❌ 执行失败：{err_txt.splitlines()[0]}")
                self._ui_after(lambda m=err_txt: messagebox.showerror("书籍改点更新失败", m))
            finally:
                self._ui_after(lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_pipeline_succeeded(self, res: Dict[str, Any], elapsed_s: float) -> None:
        mode_code = str(res.get("mode") or "")
        sel_lbl = str(res.get("selected_baseline_label") or "").strip()
        book_cnt = int(res.get("book_count") or 0)
        total_scanned = int(res.get("total_quotes_scanned") or 0)
        unchanged_cnt = int(res.get("exact_unchanged_count") or 0)
        changed_paras = int(res.get("changed_corpus_paras_count") or 0)
        outside_skip = int(res.get("outside_excerpt_skipped_count") or 0)
        upd_quotes = int(res.get("updated_quotes_count") or 0)
        upd_sents = int(res.get("updated_sentences_count") or 0)
        opt_rep_cnt = int(res.get("optional_edits_replaced_count") or 0)
        opt_used_str = str(res.get("optional_edits_used") or "").strip()
        preserved_edits = int(res.get("preserved_book_edits_count") or 0)
        manual_rev = int(res.get("manual_review_count") or 0)
        injected_cmts = int(res.get("injected_comments_count") or 0)
        sc_passed = bool(res.get("self_check_passed", True))
        out_dir_str = str(res.get("output_dir") or self._last_out_dir)

        ver_xlsx = str(res.get("verification_report_xlsx") or "")
        sent_xlsx = str(res.get("sentence_diff_xlsx") or "")
        para_xlsx = str(res.get("para_summary_xlsx") or "")
        snap_xlsx = str(res.get("updated_baseline_xlsx") or res.get("updated_baseline_csv") or "")
        vstats = res.get("verification_stats") or {}
        v_exact = int(vstats.get("exact_match_count") or 0)
        v_case = int(vstats.get("case_or_quote_only_count") or 0)
        v_benign = int(vstats.get("benign_book_edit_no_change_count") or 0)
        v_focus = int(vstats.get("focus_need_human_check_count") or manual_rev)

        if mode_code in ("baseline_exact_sentence", "baseline_three_way") or sel_lbl:
            mode_disp = f"锁定段落·原句精准替换模式 [旧版基准: {sel_lbl or '自动'}]"
        else:
            mode_disp = "无旧版底表·总库直连检索模式"

        sc_text = (
            "✅ 闭环自检 100% 通过（导出后重读校验全部更新引文、页下注与 […] 完好一致）"
            if sc_passed
            else "⚠️ 闭环自检存在需关注项（请查看《改前改后句子对照表》第 3 页统计详情）"
        )
        stage_done = (
            f"✅ 更新完成！共 {book_cnt} 册（扫描 {total_scanned} 处引文，精准替换 {upd_quotes} 处 / {upd_sents} 句，"
            f"回搜完全匹配 {v_exact} 处，需重点人工核对 {v_focus} 条）"
        )
        self._set_progress(100.0, stage_done)
        self._append_log(f"🎉 {stage_done}（耗时 {elapsed_s:.1f}s）")
        self._append_log(sc_text)

        files_lines: List[str] = []
        if ver_xlsx:
            files_lines.append(f"• 人工复查核对表：{Path(ver_xlsx).name}")
        if sent_xlsx:
            files_lines.append(f"• 改前改后句表：{Path(sent_xlsx).name}")
        if para_xlsx:
            files_lines.append(f"• 涉及改点段表：{Path(para_xlsx).name}")
        if snap_xlsx:
            files_lines.append(f"• 最新底表快照：{Path(snap_xlsx).name}")
        files_block = "\n".join(files_lines) if files_lines else f"• 输出目录：{out_dir_str}"

        popup_msg = (
            f"运行模式：{mode_disp}\n"
            f"处理分册：{book_cnt} 册  ｜  扫描引文片段：{total_scanned} 处\n"
            f"────────────────────────────────────\n"
            f"• 新旧总库一致直接跳过：{unchanged_cnt} 处（100% 保护原书一切微调）\n"
            f"• 总库他句有改但本处未摘取跳过：{outside_skip} 处（涉及总库改动段 {changed_paras} 段）\n"
            f"• 锁定段落原句精准替换：{upd_quotes} 处（共替换 {upd_sents} 条）\n"
            + (f"• 可选改点表全文搜索替换：{opt_rep_cnt} 处\n" if opt_used_str else "")
            + f"────────────────────────────────────\n"
            f"🔎 更新后全书引文回搜最新总库核对：\n"
            f"• 完全匹配 (Match)：{v_exact} 处\n"
            f"• 仅首字母大小写 / 闭合引号微调：{v_case} 处（无需修改）\n"
            f"• 原书改主语 / 删连词（本句本次无改点）：{v_benign} 处（无需修改）\n"
            f"• ⚠️ 需重点人工核对（本句有微调且总库有新改点）：{v_focus} 条（详见复查表第1页）\n"
            f"────────────────────────────────────\n"
            f"{sc_text}\n\n"
            f"📂 输出目录：{out_dir_str}\n"
            f"{files_block}"
        )

        def _finish_ui() -> None:
            if sel_lbl:
                self._last_detected_baseline_label = sel_lbl
                self._refresh_summary_now()
            self._needs_autoclear = True
            messagebox.showinfo("书籍改点更新完成", popup_msg)

        self._ui_after(_finish_ui)
