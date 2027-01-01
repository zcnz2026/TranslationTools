# -*- coding: utf-8 -*-
"""「第三列掺杂外文检查」页面（经典界面；网页界面通过 web_bridge 使用同一个面板对象）。"""
from __future__ import annotations

import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Any, List, Sequence

from foreign_mix_checker import parse_allow_words, run_foreign_mix_check
from quality_tab_ui import (
    _MONO_FONT,
    _PT_9,
    _UI_FONT,
    AUTO_COMBO_LABEL,
    DEFAULT_LANGUAGES,
    ThemedProgressBar,
    _bind_drop_target,
    _make_drop_banner,
    append_semantic_log,
    get_combo_values,
    get_prioritized_combo_values,
    make_primary_button,
    make_secondary_button,
    make_subtle_button,
    open_path_in_os,
    resolve_combo_to_code,
    style_semantic_log_widget,
)


class ForeignMixTabPanel:
    """检查定稿三语稿第三列是否混入其他语言。"""

    def __init__(self, app: Any, parent: ttk.Frame):
        self.app = app
        self.parent = parent
        self._running = False
        self._last_out_dir = ""
        self._needs_autoclear = False
        cfg = getattr(app, "settings", {}) or {}
        self.lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.out_dir_var = tk.StringVar(value="")
        self.allow_words_var = tk.StringVar(value=str(cfg.get("foreign_mix_allow_words", "")))
        self.export_marked_var = tk.BooleanVar(value=bool(cfg.get("foreign_mix_export_marked", True)))
        self.progress_var = tk.DoubleVar(value=0.0)
        self.pct_timer_var = tk.StringVar(value="0%")
        self.stage_var = tk.StringVar(value="状态：就绪（请拖入定稿三语稿或文件夹）")
        self._build_ui()
        self.refresh_lang_combo()
        dnd = getattr(app, "dnd", None)
        if dnd is not None:
            self.register_dnd_targets(dnd)

    # ---------------- app hooks ----------------

    def _ui_root(self) -> tk.Misc:
        return getattr(self.app, "root", None) or self.parent

    def _languages(self) -> List[dict]:
        return list(getattr(self.app, "languages", None) or DEFAULT_LANGUAGES)

    def refresh_lang_combo(self) -> None:
        langs = self._languages()
        try:
            vals = get_prioritized_combo_values(
                langs,
                recent_codes=getattr(self.app, "recent_langs", None),
                favorite_codes=getattr(self.app, "favorite_langs", None),
            )
        except Exception:
            vals = [AUTO_COMBO_LABEL] + get_combo_values(langs)
        self.lang_cb.configure(values=vals)
        if not self.lang_var.get().strip():
            self.lang_var.set(AUTO_COMBO_LABEL)

    def export_settings_dict(self) -> dict:
        return {
            "foreign_mix_allow_words": self.allow_words_var.get().strip(),
            "foreign_mix_export_marked": bool(self.export_marked_var.get()),
        }

    def _save_app_settings(self) -> None:
        fn = getattr(self.app, "_save_settings", None)
        if callable(fn):
            try:
                fn()
            except Exception:
                pass

    def reset_state(self) -> None:
        """清空稿件、进度和日志；「不用报的词」属于设置，保留。"""
        if self._running:
            return
        self._needs_autoclear = False
        self._last_out_dir = ""
        self.lang_var.set(AUTO_COMBO_LABEL)
        self.out_dir_var.set("")
        self.inputs_txt.delete("1.0", tk.END)
        self.progress_var.set(0.0)
        self.pct_timer_var.set("0%")
        self.stage_var.set("状态：就绪（请拖入定稿三语稿或文件夹）")
        self.log_box.configure(state=tk.NORMAL)
        self.log_box.delete("1.0", tk.END)
        self.log_box.configure(state=tk.DISABLED)

    def on_parent_tab_switched(self) -> None:
        self._consume_autoclear()

    def _consume_autoclear(self) -> None:
        if not self._running and self._needs_autoclear:
            self.reset_state()

    # ---------------- UI ----------------

    def _build_ui(self) -> None:
        pw = ttk.Panedwindow(self.parent, orient=tk.VERTICAL)
        pw.pack(fill=tk.BOTH, expand=True)
        top = ttk.Frame(pw, padding=10)
        bottom = ttk.Frame(pw)
        pw.add(top, weight=3)
        pw.add(bottom, weight=2)
        top.columnconfigure(1, weight=1)

        self.drop_banner = _make_drop_banner(
            top, "📥 拖入定稿三语稿 .docx 或文件夹，检查第三列里有没有混进中文、英文或其他语种", self._add_files
        )
        self.drop_banner.grid(row=0, column=0, columnspan=3, sticky=tk.EW, pady=(0, 6))

        self.lbl_inputs = ttk.Label(top, text="定稿三语稿 / 文件夹：")
        self.lbl_inputs.grid(row=1, column=0, sticky=tk.NW, pady=3)
        self.inputs_txt = scrolledtext.ScrolledText(top, height=5, font=(_MONO_FONT, _PT_9))
        self.inputs_txt.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=3)
        btns = ttk.Frame(top)
        btns.grid(row=1, column=2, sticky=tk.NW, pady=3)
        ttk.Button(btns, text="选文件(多选)", width=11, command=self._add_files).pack(fill=tk.X, pady=(0, 3))
        ttk.Button(btns, text="选文件夹", width=11, command=self._add_dir).pack(fill=tk.X)

        opt = ttk.Frame(top)
        opt.grid(row=2, column=0, columnspan=3, sticky=tk.EW, pady=4)
        ttk.Label(opt, text="第三列语种：").pack(side=tk.LEFT)
        self.lang_cb = ttk.Combobox(opt, textvariable=self.lang_var, width=28, state="readonly")
        self.lang_cb.pack(side=tk.LEFT, padx=(4, 12))
        ttk.Checkbutton(
            opt, text="另存一份标出问题的稿件（浅红底色，原稿不改动）",
            variable=self.export_marked_var, command=self._save_app_settings,
        ).pack(side=tk.LEFT)

        ttk.Label(top, text="不用报的词（可选）：").grid(row=3, column=0, sticky=tk.W, pady=3)
        ttk.Entry(top, textvariable=self.allow_words_var).grid(row=3, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Label(top, text="用逗号隔开").grid(row=3, column=2, sticky=tk.W)

        self.lbl_out = ttk.Label(top, text="结果输出目录（可选）：")
        self.lbl_out.grid(row=4, column=0, sticky=tk.W, pady=3)
        self.ent_out = ttk.Entry(top, textvariable=self.out_dir_var)
        self.ent_out.grid(row=4, column=1, sticky=tk.EW, padx=4, pady=3)
        ttk.Button(top, text="选择目录", width=11, command=self._pick_out_dir).grid(row=4, column=2, sticky=tk.W)

        self.btn_run = make_primary_button(top, text="🚀 开始检查第三列", group_key="media", command=self._run)
        self.btn_run.grid(row=5, column=0, columnspan=3, sticky=tk.EW, pady=(8, 2))

        card = ttk.LabelFrame(bottom, style="Media.TLabelframe", text=" 检查进度与运行日志 ", padding=8)
        card.pack(fill=tk.BOTH, expand=True, pady=(4, 0))
        row = ttk.Frame(card)
        row.pack(fill=tk.X, pady=(0, 4))
        ttk.Label(row, textvariable=self.stage_var, foreground="#6d28d9", font=(_UI_FONT, _PT_9, "bold")).pack(side=tk.LEFT)
        make_subtle_button(row, text="清空", padx=8, pady=3, command=self.reset_state).pack(side=tk.RIGHT, padx=(6, 0))
        make_secondary_button(
            row, text="📂 打开输出目录", group_key="media", padx=10, pady=3, command=self._open_last_output
        ).pack(side=tk.RIGHT)
        ttk.Label(row, textvariable=self.pct_timer_var, foreground="#0f172a", font=(_MONO_FONT, _PT_9, "bold")).pack(
            side=tk.RIGHT, padx=(8, 10)
        )
        ThemedProgressBar(
            card, variable=self.progress_var, maximum=100.0, group_key="media",
            pct_timer_var=self.pct_timer_var, auto_timer=True,
        ).pack(fill=tk.X, pady=(0, 6))
        self.log_box = scrolledtext.ScrolledText(
            card, height=8, font=(_MONO_FONT, _PT_9), wrap=tk.WORD, state=tk.DISABLED
        )
        style_semantic_log_widget(self.log_box)
        self.log_box.pack(fill=tk.BOTH, expand=True)

    # ---------------- inputs ----------------

    def register_dnd_targets(self, dnd: Any) -> None:
        for w in (self.drop_banner, self.lbl_inputs, self.inputs_txt):
            _bind_drop_target(dnd, w, self.handle_fallback_drop)
        for w in (self.lbl_out, self.ent_out):
            _bind_drop_target(dnd, w, self._drop_out_dir)

    def handle_fallback_drop(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        existing = {ln.strip() for ln in self.inputs_txt.get("1.0", tk.END).splitlines() if ln.strip()}
        added = 0
        for p in paths:
            rp = Path(p).resolve()
            if str(rp) not in existing and (rp.is_dir() or (rp.is_file() and rp.suffix.lower() == ".docx")):
                self.inputs_txt.insert(tk.END, str(rp) + "\n")
                existing.add(str(rp))
                added += 1
        if added:
            self._append_log(f"📥 已载入 {added} 项。")

    def _drop_out_dir(self, paths: Sequence[Path]) -> None:
        self._consume_autoclear()
        for p in paths:
            d = Path(p).resolve()
            d = d if d.is_dir() else d.parent
            if d.is_dir():
                self.out_dir_var.set(str(d))
                return

    def _add_files(self) -> None:
        paths = filedialog.askopenfilenames(filetypes=[("Word 文档", "*.docx")])
        if paths:
            self.handle_fallback_drop([Path(p) for p in paths])

    def _add_dir(self) -> None:
        d = filedialog.askdirectory()
        if d:
            self.handle_fallback_drop([Path(d)])

    def _pick_out_dir(self) -> None:
        d = filedialog.askdirectory()
        if d:
            self._consume_autoclear()
            self.out_dir_var.set(d)

    def _open_last_output(self) -> None:
        target = self._last_out_dir or self.out_dir_var.get().strip()
        if target and Path(target).is_dir():
            open_path_in_os(target)
        else:
            messagebox.showinfo("提示", "还没有检查结果，请先运行一次检查。")

    # ---------------- run ----------------

    def _append_log(self, msg: str) -> None:
        self._ui_root().after(0, lambda: append_semantic_log(self.log_box, msg))

    def _set_progress(self, pct: float, text: str) -> None:
        def _do() -> None:
            self.progress_var.set(max(0.0, min(100.0, float(pct))))
            self.stage_var.set(f"状态：{text}")

        self._ui_root().after(0, _do)

    def _set_busy(self, busy: bool) -> None:
        self._running = busy
        self.btn_run.configure(state=tk.DISABLED if busy else tk.NORMAL)

    def _run(self) -> None:
        if self._running:
            return
        inputs = [ln.strip() for ln in self.inputs_txt.get("1.0", tk.END).splitlines() if ln.strip()]
        if not inputs:
            messagebox.showwarning("提示", "请先选择或拖入定稿三语稿（.docx）或文件夹。")
            return
        code = resolve_combo_to_code(self.lang_var.get(), self._languages())
        code = "" if code == "AUTO" else code
        out_dir = self.out_dir_var.get().strip() or None
        allow = sorted(parse_allow_words(self.allow_words_var.get()))
        marked = bool(self.export_marked_var.get())
        self._save_app_settings()
        self._set_busy(True)
        self._append_log("🔎 开始检查第三列是否掺杂其他语言")

        def _worker() -> None:
            root = self._ui_root()
            try:
                res = run_foreign_mix_check(
                    inputs, output_dir=out_dir, lang_code=code, export_marked=marked, allow_words=allow,
                    log_fn=self._append_log, progress_fn=self._set_progress,
                )
                self._last_out_dir = res["output_dir"]
                lines = [f"共 {res['files']} 份稿件：确定 {res['sure']} 处，待确认 {res['maybe']} 处。"]
                if res["warned"]:
                    lines.append(f"⚠️ {res['warned']} 份的语种对不上或没认出来，见清单「各文件汇总」的备注。")
                if res["skipped"]:
                    lines.append(f"{res['skipped']} 份未检查（没有第三列或第三列为空）。")
                if res["failed"]:
                    lines.append(f"{res['failed']} 份读取失败，见日志。")
                lines.append(f"\n检查清单：\n{res['report_xlsx']}")
                if res["marked"]:
                    lines.append(f"\n标注稿 {len(res['marked'])} 份，在同一文件夹。")

                def _done() -> None:
                    self._needs_autoclear = True
                    messagebox.showinfo("第三列检查完成", "\n".join(lines))

                root.after(0, _done)
            except Exception as ex:
                self._append_log(f"❌ 检查失败：{ex}")
                root.after(0, lambda e=str(ex): messagebox.showerror("检查失败", e))
            finally:
                root.after(0, lambda: self._set_busy(False))

        threading.Thread(target=_worker, daemon=True).start()
