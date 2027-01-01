# -*- coding: utf-8 -*-
"""
Zero-Intrusion Bidirectional State, Action, Dialog & Native File-Drop Bridge
between `DesktopWebViewHost` (Modern Web Design System UI) and `ScatteredRevisionApp`.

100% of document processing pipelines, encryption, caching, OAuth, and validation
execute through the exact existing Python controllers without touching any business logic.
"""
from __future__ import annotations

import json
import os
from pathlib import Path
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox
from typing import Any, Callable, Dict, List, Optional, Tuple

from ai_client import API_MODES, ROTATION_MODES, parse_api_keys, test_all_api_keys
from fellowship_processor import QUOTE_MODES
from lang_registry import save_languages
from security_utils import open_path_in_os, redact_secrets
import updater
from web_host import DesktopWebViewHost
if sys.platform == "darwin":
    from mac_web_host import MacWebViewHost
else:
    MacWebViewHost = None  # type: ignore[assignment,misc]
from web_ui_bundle import get_inlined_web_ui_html
from win_dnd import summarize_dropped_paths


class WorkbenchWebBridge:
    """Synchronizes `ScatteredRevisionApp` + its 6 sub-panels with the Sage & Warm Alabaster Web UI."""

    def __init__(self, app: Any):
        self.app = app
        self.root: tk.Tk = app.root
        self.host: Any = None

        self._last_snapshot_json: str = ""
        self._last_logs: Dict[str, str] = {}
        # Per-log-box cheap change fingerprint: key -> Tk text index of "end-1c" ("line.col")
        self._log_end_idx: Dict[str, str] = {}
        self._poll_after_id: Optional[str] = None
        self._orig_msgbox: Dict[str, Callable] = {}
        self._key_test_running: bool = False
        self._prunable_keys: List[str] = []
        self._update_busy: bool = False

    def attach_and_start(self) -> bool:
        html_str = get_inlined_web_ui_html()
        if not html_str:
            return False
        host_cls = MacWebViewHost if (sys.platform == "darwin" and MacWebViewHost is not None) else DesktopWebViewHost
        self.host = host_cls(
            root=self.root,
            html_content=html_str,
            on_message=self._on_web_message,
            on_ready=self._on_web_ready,
            on_failed=self._on_web_failed,
            on_visibility_changed=self._on_host_visibility_changed,
        )
        ok = self.host.start()
        if ok:
            self._install_messagebox_interceptor()
            self._schedule_delta_poll()
        else:
            self.host = None
        return ok

    def shutdown(self) -> None:
        if self._poll_after_id is not None:
            try:
                self.root.after_cancel(self._poll_after_id)
            except Exception:
                pass
            self._poll_after_id = None
        self._restore_messagebox()
        if self.host is not None:
            self.host.close()
            self.host = None

    # ---------------- Non-Blocking Toast/Modal Interception ----------------

    def _install_messagebox_interceptor(self) -> None:
        for fn_name, level in (("showinfo", "success"), ("showwarning", "warning"), ("showerror", "error")):
            orig = getattr(messagebox, fn_name, None)
            if callable(orig) and fn_name not in self._orig_msgbox:
                self._orig_msgbox[fn_name] = orig

                def _make_hook(orig_fn, lvl):
                    def _hook(title="", message="", **kw):
                        has_toplevel = any(
                            isinstance(w, tk.Toplevel) and w.winfo_exists()
                            for w in self.root.winfo_children()
                        )
                        if (
                            self.host is not None
                            and self.host.is_active
                            and not kw.get("parent")
                            and not has_toplevel
                        ):
                            msg_txt = str(message or "")
                            condense = getattr(self.app, "_condense_popup_text", None)
                            if callable(condense):
                                try:
                                    msg_txt = condense(str(title or ""), msg_txt)
                                except Exception:
                                    pass
                            self.host.send_json({
                                # Info/completion notices -> non-blocking corner toast; warnings/errors -> compact modal
                                "type": "toast" if lvl == "success" else "toast_modal",
                                "level": lvl,
                                "title": str(title or "提示"),
                                "message": msg_txt,
                            })
                            return "ok"
                        return orig_fn(title, message, **kw)

                    return _hook

                setattr(messagebox, fn_name, _make_hook(orig, level))

    def _restore_messagebox(self) -> None:
        for fn_name, orig in self._orig_msgbox.items():
            setattr(messagebox, fn_name, orig)
        self._orig_msgbox.clear()

    def _on_host_visibility_changed(self, visible: bool) -> None:
        outer = getattr(self.app, "outer_frame", None)
        if outer is None:
            return
        try:
            if visible:
                outer.pack_forget()
            else:
                if not outer.winfo_ismapped():
                    outer.pack(fill=tk.BOTH, expand=True)
            self.root.update_idletasks()
        except Exception:
            pass

    def _on_web_ready(self) -> None:
        self._on_host_visibility_changed(True)
        self.push_full_state()

    def _on_web_failed(self, _reason: str) -> None:
        self._on_host_visibility_changed(False)
        self._restore_messagebox()
        if self.host is not None:
            self.host.close()
            self.host = None

    # ---------------- State Collection & Delta Streaming ----------------

    @staticmethod
    def _read_tree_rows(tree: Any) -> List[List[str]]:
        if tree is None:
            return []
        try:
            out: List[List[str]] = []
            for iid in tree.get_children():
                vals = tree.item(iid, "values") or ()
                out.append([str(x) for x in vals])
            return out
        except Exception:
            return []

    @staticmethod
    def _read_tree_selection(tree: Any) -> List[int]:
        if tree is None:
            return []
        try:
            children = list(tree.get_children())
            pos = {iid: i for i, iid in enumerate(children)}
            return sorted(pos[iid] for iid in tree.selection() if iid in pos)
        except Exception:
            return []

    @staticmethod
    def _read_text(tw: Any) -> str:
        if tw is None:
            return ""
        try:
            s = tw.get("1.0", "end-1c")
            return s
        except Exception:
            return ""

    @staticmethod
    def _write_text(tw: Any, content: str) -> None:
        if tw is None:
            return
        try:
            was_dis = str(tw.cget("state")).lower() == "disabled"
            if was_dis:
                tw.configure(state=tk.NORMAL)
            tw.delete("1.0", tk.END)
            if content:
                tw.insert("1.0", content)
            if was_dis:
                tw.configure(state=tk.DISABLED)
        except Exception:
            pass

    def _collect_vars_dict(self, obj: Any, skip: Tuple[str, ...] = ("api_key_var",)) -> Dict[str, Any]:
        out: Dict[str, Any] = {}
        if obj is None:
            return out
        for k, v in obj.__dict__.items():
            if k in skip:
                continue
            if isinstance(v, tk.Variable):
                try:
                    out[k] = v.get()
                except Exception:
                    pass
        return out

    def _get_subtab_index(self, nb: Any) -> int:
        if nb is None:
            return 0
        try:
            return int(nb.index(nb.select()))
        except Exception:
            return 0

    def collect_state_snapshot(self) -> Dict[str, Any]:
        a = self.app
        ing = getattr(a, "ingest_panel", None)
        bu = getattr(a, "book_update_panel", None)
        hr = getattr(a, "hymn_rev_panel", None)
        hi = getattr(a, "hymn_ingest_panel", None)
        mv = getattr(a, "movie_panel", None)
        ql = getattr(a, "quality_panel", None)
        fm = getattr(a, "foreign_mix_panel", None)

        lang_combos = a._get_combo_values() if hasattr(a, "_get_combo_values") else []
        bu_groups = ["自动识别 (推荐)"]
        if bu is not None and hasattr(bu, "baseline_group_combo"):
            try:
                vals = list(bu.baseline_group_combo.cget("values") or [])
                if vals:
                    bu_groups = [str(x) for x in vals]
            except Exception:
                pass

        any_running = bool(
            getattr(a, "is_running", False)
            or getattr(ing, "_running", False)
            or getattr(bu, "_running", False)
            or getattr(hr, "_running", False)
            or getattr(hi, "_running", False)
            or getattr(mv, "_running", False)
            or getattr(ql, "_running", False)
            or getattr(fm, "_running", False)
        )

        oauth_info = {"has_json": False, "json_filename": "", "project_id": "", "is_authorized": False, "email": ""}
        if ing is not None and hasattr(ing, "oauth"):
            oa = ing.oauth
            oauth_info = {
                "has_json": bool(oa.has_client_config),
                "json_filename": str(oa.json_filename or ""),
                "project_id": str(oa.project_id or ""),
                "is_authorized": bool(oa.is_authorized),
                "email": str(oa.user_email or ""),
            }

        return {
            "version": getattr(updater, "APP_VERSION", "2.2.4"),
            "active_tab": str(getattr(a, "active_tab_key", "main")),
            "any_running": any_running,
            "running_flags": {
                "app": bool(getattr(a, "is_running", False)),
                "ingest": bool(getattr(ing, "_running", False)),
                "book_update": bool(getattr(bu, "_running", False)),
                "hymn_rev": bool(getattr(hr, "_running", False)),
                "hymn_ingest": bool(getattr(hi, "_running", False)),
                "movie": bool(getattr(mv, "_running", False)),
                "quality": bool(getattr(ql, "_running", False)),
                "foreign_mix": bool(getattr(fm, "_running", False)),
            },
            "net_health": dict(getattr(a, "_last_net_health", {}) or {}),
            "update_info": getattr(a, "_latest_update_info", None),
            "oauth": oauth_info,
            "instance_no": int(getattr(a, "instance_no", 0) or 0),
            "sc1_path_history": (
                a._sc1_history_snapshot() if callable(getattr(a, "_sc1_history_snapshot", None)) else {}
            ),
            "options": {
                "lang_combos": list(lang_combos),
                "models": [m[0] for m in getattr(a, "dynamic_models", [])],
                "api_modes": [m[0] for m in API_MODES],
                "rotations": [m[0] for m in ROTATION_MODES],
                "fel_quotes": [q[0] for q in QUOTE_MODES],
                "bu_groups": bu_groups,
                "languages_raw": list(getattr(a, "languages", [])),
            },
            "subtabs": {
                "fel": self._get_subtab_index(getattr(a, "fel_sub_nb", None)),
                "ingest": self._get_subtab_index(getattr(ing, "sub_nb", None)),
                "movie": self._get_subtab_index(getattr(mv, "sub_nb", None)),
                "quality": self._get_subtab_index(getattr(ql, "sub_nb", None)),
            },
            "vars": {
                "app": self._collect_vars_dict(a),
                "ingest": self._collect_vars_dict(ing),
                "book_update": self._collect_vars_dict(bu),
                "hymn_rev": self._collect_vars_dict(hr),
                "hymn_ingest": self._collect_vars_dict(hi),
                "movie": self._collect_vars_dict(mv),
                "quality": self._collect_vars_dict(ql),
                "foreign_mix": self._collect_vars_dict(fm),
            },
            "texts": {
                "fa_titles": self._read_text(getattr(a, "fa_titles_text", None)),
                "sm_titles": self._read_text(getattr(a, "sm_titles_text", None)),
                "settings_keys": self._read_text(getattr(a, "settings_key_editor", None)),
                "in3a_proofread": self._read_text(getattr(ing, "a3_proofread_txt", None)),
                "in3b_links": self._read_text(getattr(ing, "b3_links_txt", None)),
                "hr_titles": self._read_text(getattr(hr, "titles_text", None)),
                "hi_sources": self._read_text(getattr(hi, "sources_txt", None)),
                "qa_inputs": self._read_text(getattr(ql, "qa_inputs_txt", None)),
                "qa_custom": self._read_text(getattr(ql, "qa_custom_terms_txt", None)),
                "perf_inputs": self._read_text(getattr(ql, "perf_inputs_txt", None)),
                "punct_inputs": self._read_text(getattr(ql, "punct_inputs_txt", None)),
                "fm_inputs": self._read_text(getattr(fm, "inputs_txt", None)),
            },
            "tables": {
                "rc": self._read_tree_rows(getattr(a, "rc_tree", None)),
                "dd": self._read_tree_rows(getattr(a, "dd_tree", None)),
                "wc": self._read_tree_rows(getattr(a, "wc_tree", None)),
                "fel": self._read_tree_rows(getattr(a, "fel_tree", None)),
                "fel_split": self._read_tree_rows(getattr(a, "fel_split_tree", None)),
                "hi_preview": self._read_tree_rows(getattr(hi, "preview_tree", None)),
                "sm_direct_count": len(getattr(a, "sm_direct_files", [])),
                "sm_chain_ready_count": len(a._sm_sc1_resolve_inputs()) if hasattr(a, "_sm_sc1_resolve_inputs") else 0,
            },
            # Backend-authoritative row selection (keeps Web highlight in sync after 上移/下移/拖动排序)
            "selections": {
                "fel": self._read_tree_selection(getattr(a, "fel_tree", None)),
            },
        }

    # Web log key -> (owner attribute path) ; owner None = app itself
    _LOG_WIDGETS: Tuple[Tuple[str, Optional[str], str], ...] = (
        ("main", None, "log_text"),
        ("recolor", None, "rc_log_text"),
        ("fa", None, "fa_log_text"),
        ("dd", None, "dd_log_text"),
        ("wc", None, "wc_log_text"),
        ("fel", None, "fel_log_text"),
        ("quote_check", None, "sm_log_text"),
        ("typeset", None, "ts_log_text"),
        ("ingest", "ingest_panel", "log_box"),
        ("book_update", "book_update_panel", "log_box"),
        ("hymn_rev", "hymn_rev_panel", "log_box"),
        ("hymn_ingest", "hymn_ingest_panel", "log_box"),
        ("movie_suite", "movie_panel", "log_box"),
        ("quality_suite", "quality_panel", "log_box"),
        ("foreign_mix", "foreign_mix_panel", "log_box"),
    )
    _APP_LOG_KEYS: Tuple[str, ...] = ("main", "recolor", "fa", "dd", "wc", "fel", "quote_check", "typeset")
    _RUN_FLAG_LOG_KEYS: Dict[str, Tuple[str, ...]] = {
        "ingest": ("ingest",),
        "book_update": ("book_update",),
        "hymn_rev": ("hymn_rev",),
        "hymn_ingest": ("hymn_ingest",),
        "movie": ("movie_suite",),
        "quality": ("quality_suite",),
        "foreign_mix": ("foreign_mix",),
    }
    POLL_MS_RUNNING = 250
    POLL_MS_IDLE = 450
    _TAIL_PROBE_CHARS = 64

    def _get_log_widget(self, key: str) -> Any:
        for k, owner_attr, w_attr in self._LOG_WIDGETS:
            if k == key:
                owner = self.app if owner_attr is None else getattr(self.app, owner_attr, None)
                return getattr(owner, w_attr, None) if owner is not None else None
        return None

    def _is_any_task_running(self) -> bool:
        a = self.app
        if getattr(a, "is_running", False):
            return True
        for attr in ("ingest_panel", "book_update_panel", "hymn_rev_panel", "hymn_ingest_panel", "movie_panel", "quality_panel", "foreign_mix_panel"):
            if getattr(getattr(a, attr, None), "_running", False):
                return True
        return False

    def _poll_log_keys(self) -> List[str]:
        """Only the visible page's log + the logs of pages with a task currently running are polled."""
        a = self.app
        keys: List[str] = []
        active = str(getattr(a, "active_tab_key", "main") or "main")
        if any(k == active for k, _o, _w in self._LOG_WIDGETS):
            keys.append(active)
        if getattr(a, "is_running", False):
            run_tab = str(getattr(a, "_running_tab_key", "") or "")
            for k in ((run_tab,) if run_tab in self._APP_LOG_KEYS else self._APP_LOG_KEYS):
                if k not in keys:
                    keys.append(k)
        panel_attr = {
            "ingest": "ingest_panel",
            "book_update": "book_update_panel",
            "hymn_rev": "hymn_rev_panel",
            "hymn_ingest": "hymn_ingest_panel",
            "movie": "movie_panel",
            "quality": "quality_panel",
            "foreign_mix": "foreign_mix_panel",
        }
        for flag, attr in panel_attr.items():
            if getattr(getattr(a, attr, None), "_running", False):
                for k in self._RUN_FLAG_LOG_KEYS[flag]:
                    if k not in keys:
                        keys.append(k)
        return keys

    def _refresh_log_cache(self, keys: Optional[List[str]] = None) -> Tuple[Dict[str, str], Dict[str, str]]:
        """
        Cheaply detect log changes via the Tk `index("end-1c")` fingerprint (no full-text copy when unchanged).
        When the box only grew (normal `_append_log`), read ONLY the new tail. Returns (full_replacements, appends)
        and keeps `self._last_logs` authoritative.
        """
        replaced: Dict[str, str] = {}
        appended: Dict[str, str] = {}
        wanted = set(keys) if keys is not None else None
        for k, _o, _w in self._LOG_WIDGETS:
            if wanted is not None and k not in wanted:
                continue
            tw = self._get_log_widget(k)
            if tw is None:
                if k not in self._last_logs:
                    self._last_logs[k] = ""
                continue
            try:
                end_idx = str(tw.index("end-1c"))
            except Exception:
                continue
            prev_idx = self._log_end_idx.get(k)
            prev_txt = self._last_logs.get(k)
            if prev_idx == end_idx and prev_txt is not None:
                continue
            new_txt: Optional[str] = None
            if prev_idx and prev_txt:
                try:
                    if tw.compare(prev_idx, "<", end_idx):
                        probe = tw.get(f"{prev_idx} - {self._TAIL_PROBE_CHARS} chars", prev_idx)
                        head = tw.get("1.0", f"1.0 + {self._TAIL_PROBE_CHARS} chars")
                        n_head = min(len(head), len(prev_txt))
                        if probe and prev_txt.endswith(probe) and head[:n_head] == prev_txt[:n_head]:
                            tail = tw.get(prev_idx, "end-1c")
                            self._last_logs[k] = prev_txt + tail
                            self._log_end_idx[k] = end_idx
                            if tail:
                                appended[k] = appended.get(k, "") + tail
                            continue
                except Exception:
                    new_txt = None
            new_txt = self._read_text(tw)
            self._log_end_idx[k] = end_idx
            if new_txt != prev_txt:
                self._last_logs[k] = new_txt
                replaced[k] = new_txt
        return replaced, appended

    def _collect_all_logs(self) -> Dict[str, str]:
        self._refresh_log_cache(None)
        return {k: self._last_logs.get(k, "") for k, _o, _w in self._LOG_WIDGETS}

    def push_full_state(self) -> None:
        if self.host is None:
            return
        snap = self.collect_state_snapshot()
        logs = self._collect_all_logs()
        self._last_snapshot_json = json.dumps(snap, ensure_ascii=False, sort_keys=True)
        self.host.send_json({"type": "full_state", "state": snap, "logs": logs})

    def _next_poll_delay_ms(self) -> int:
        return self.POLL_MS_RUNNING if self._is_any_task_running() else self.POLL_MS_IDLE

    def _schedule_delta_poll(self) -> None:
        if self.host is None or not self.root.winfo_exists():
            return
        self._poll_after_id = self.root.after(self._next_poll_delay_ms(), self._on_delta_tick)

    def _on_delta_tick(self) -> None:
        self._poll_after_id = None
        if self.host is None or not self.root.winfo_exists():
            return
        try:
            if self.host.is_active:
                snap = self.collect_state_snapshot()
                snap_json = json.dumps(snap, ensure_ascii=False, sort_keys=True)
                replaced, appended = self._refresh_log_cache(self._poll_log_keys())
                state_changed = snap_json != self._last_snapshot_json
                if state_changed or replaced or appended:
                    self._last_snapshot_json = snap_json
                    payload: Dict[str, Any] = {
                        "type": "state_sync",
                        # Only ship the (large) state object when it really changed; log-only ticks stay tiny
                        "state": snap if state_changed else None,
                        "logs": replaced,
                    }
                    if appended:
                        payload["logs_append"] = appended
                    self.host.send_json(payload)
        except Exception:
            pass
        finally:
            self._schedule_delta_poll()

    # ---------------- Treeview Selection Sync Helper ----------------

    @staticmethod
    def _select_tree_indices(tree: Any, indices: List[int]) -> None:
        if tree is None:
            return
        children = list(tree.get_children())
        picks = [children[i] for i in indices if 0 <= int(i) < len(children)]
        tree.selection_set(picks)

    # ---------------- Incoming Message & Drop Router ----------------

    def _resolve_scope_obj(self, scope: str) -> Any:
        a = self.app
        mapping = {
            "app": a,
            "ingest": getattr(a, "ingest_panel", None),
            "book_update": getattr(a, "book_update_panel", None),
            "hymn_rev": getattr(a, "hymn_rev_panel", None),
            "hymn_ingest": getattr(a, "hymn_ingest_panel", None),
            "movie": getattr(a, "movie_panel", None),
            "quality": getattr(a, "quality_panel", None),
            "foreign_mix": getattr(a, "foreign_mix_panel", None),
        }
        return mapping.get(scope)

    def _on_web_message(self, msg: Dict[str, Any], dropped_paths: List[str]) -> None:
        mtype = str(msg.get("type") or "")
        if mtype == "ui_ready":
            self.push_full_state()
            return
        if mtype == "switch_tab":
            tkey = str(msg.get("tab") or "main")
            self.app._switch_tab(tkey)
            self.push_full_state()
            return
        if mtype == "switch_subtab":
            sub_k = str(msg.get("group") or "")
            idx = int(msg.get("index") or 0)
            nb_map = {
                "fel": getattr(self.app, "fel_sub_nb", None),
                "ingest": getattr(getattr(self.app, "ingest_panel", None), "sub_nb", None),
                "movie": getattr(getattr(self.app, "movie_panel", None), "sub_nb", None),
                "quality": getattr(getattr(self.app, "quality_panel", None), "sub_nb", None),
            }
            nb = nb_map.get(sub_k)
            if nb is not None:
                try:
                    nb.select(idx)
                except Exception:
                    pass
            self.push_full_state()
            return
        if mtype == "set_var":
            v_scope = str(msg.get("scope") or "app")
            v_name = str(msg.get("name") or "")
            committed = bool(msg.get("commit"))
            note_fn = getattr(self.app, "_sc1_note_path_edit", None) if v_scope == "app" else None
            if callable(note_fn) and not committed:
                # Debounced keystrokes: mark the row as "being typed" BEFORE the value lands (no half paths remembered)
                note_fn(v_name, committed=False)
            self._handle_set_var(v_scope, v_name, msg.get("value"))
            if callable(note_fn) and committed:
                # Committed edit (blur / Enter -> `commit: true`): remember it right away
                note_fn(v_name, committed=True)
            return
        if mtype == "set_text":
            self._handle_set_text(str(msg.get("name") or ""), str(msg.get("value") or ""))
            return
        if mtype == "file_drop":
            raw_list = dropped_paths or [str(x) for x in (msg.get("paths") or []) if x]
            p_objs = [Path(p) for p in raw_list if str(p).strip()]
            zone = str(msg.get("zone") or "")
            label = str(msg.get("label") or "").strip()
            if p_objs:
                ok = True
                err_txt = ""
                before_sig = self._capture_drop_state_sig()
                try:
                    self._handle_file_drop(zone, p_objs)
                except Exception as ex:
                    ok = False
                    err_txt = str(ex)
                if ok:
                    after_sig = self._capture_drop_state_sig()
                    if after_sig == before_sig and not self._paths_already_in_sig(p_objs, after_sig):
                        ok = False
                        err_txt = "未识别到该位置支持的文件或文件夹类型，请检查格式或拖到对应输入栏。"
                self._send_drop_feedback(zone, label, p_objs, ok=ok, error=err_txt)
                self.push_full_state()
            else:
                self._send_drop_feedback(
                    zone,
                    label,
                    [],
                    ok=False,
                    error="未能读取拖入项目的本地路径（可能来自压缩包/网页/邮件附件）。请先解压到本地文件夹再拖入，或点击右侧「选择」按钮。",
                )
            return
        if mtype == "action":
            cmd = str(msg.get("cmd") or "")
            try:
                self._handle_action(cmd, msg)
            except Exception as ex:
                # The WebView hosts swallow callback errors; surface them so a click never fails silently.
                err_txt = redact_secrets(f"{type(ex).__name__}: {ex}")
                self._append_active_tab_log(f"❌ 操作执行失败（{cmd}）：{err_txt}")
                messagebox.showerror("操作执行失败", err_txt)
            self.push_full_state()
            return

    def _handle_set_var(self, scope: str, name: str, val: Any) -> None:
        obj = self._resolve_scope_obj(scope)
        if obj is None or not hasattr(obj, name):
            return
        var = getattr(obj, name)
        if not isinstance(var, tk.Variable):
            return
        try:
            if isinstance(var, tk.BooleanVar):
                var.set(bool(val))
            elif isinstance(var, tk.DoubleVar):
                var.set(float(val))
            elif isinstance(var, tk.IntVar):
                var.set(int(val))
            else:
                var.set(str(val if val is not None else ""))
        except Exception:
            return

        a = self.app
        # Trigger exact controller side-effects
        if scope == "app":
            if name == "sc1_remember_paths_var" and hasattr(a, "_on_sc1_remember_toggled"):
                a._on_sc1_remember_toggled()
            elif name in ("sc1_hl_base_var", "sc1_col1_underline_var"):
                a._sync_sc1_hl_mode_and_save()
            elif name in ("fa_hl_base_var", "fa_col1_underline_var"):
                a._sync_fa_hl_mode_and_save()
            elif name == "rc_col1_underline_var":
                a._sync_rc_hl_mode_and_save()
            elif name == "rc_highlight_mode_var":
                a.rc_col1_underline_var.set(str(val) == "all_three")
                a._save_settings()
            elif name == "fa_use_titles_var":
                a._on_fa_mode_toggled()
            elif name == "fa_keep_all_paras_var":
                a._on_fa_out_paras_toggled("all")
            elif name == "fa_keep_changed_only_var":
                a._on_fa_out_paras_toggled("changed")
            elif name == "lang_var":
                a._on_tab1_lang_selected()
            elif name == "fa_lang_var":
                a._on_fa_lang_selected()
            elif name == "rc_lang_var":
                a._on_rc_lang_selected()
            elif name == "wc_lang_var":
                a._on_wc_lang_selected()
            elif name == "fel_lang_var":
                a._fel_on_lang_changed()
            elif name == "fel_lock_lang_var":
                a._on_fel_lock_lang_toggled()
            elif name == "wc_exclude_blue_var":
                a._wc_on_exclude_blue_toggled()
            elif name.startswith("wc_"):
                a._wc_refresh_previews()
            elif name == "input_docx_var":
                a._refresh_input_docx_status()
            elif name == "library_dir_var":
                a._on_library_entry_committed()
            elif name == "fa_library_dir_var":
                a._on_fa_library_entry_committed()
            elif name in ("ts_before_dir_var", "ts_after_dir_var"):
                a._ts_refresh_summary()
            elif name == "yellow_gap_words_var":
                a._on_yellow_gap_changed()
            else:
                a._save_settings()
                a._refresh_top_status_summary()
        elif scope == "book_update":
            if name == "lang_var":
                obj._on_lang_selected()
            elif name == "baseline_file_var":
                obj._on_baseline_path_changed()
            else:
                obj._save_app_settings()
                obj._refresh_summary_now()
        elif scope == "hymn_rev":
            if name == "run_mode_var":
                obj._on_run_mode_changed()
            else:
                obj._save_app_settings()
        else:
            if hasattr(obj, "_save_app_settings"):
                obj._save_app_settings()

    def _handle_set_text(self, name: str, content: str) -> None:
        a = self.app
        ing = getattr(a, "ingest_panel", None)
        hr = getattr(a, "hymn_rev_panel", None)
        hi = getattr(a, "hymn_ingest_panel", None)
        ql = getattr(a, "quality_panel", None)
        fm = getattr(a, "foreign_mix_panel", None)

        if name == "fa_titles":
            self._write_text(getattr(a, "fa_titles_text", None), content)
            a._fa_update_title_count()
        elif name == "sm_titles":
            self._write_text(getattr(a, "sm_titles_text", None), content)
            a._sm_update_summary()
        elif name == "settings_keys":
            self._write_text(getattr(a, "settings_key_editor", None), content)
            a._on_settings_key_editor_modified()
        elif name == "in3a_proofread" and ing is not None:
            self._write_text(ing.a3_proofread_txt, content)
        elif name == "in3b_links" and ing is not None:
            self._write_text(ing.b3_links_txt, content)
        elif name == "hr_titles" and hr is not None:
            self._write_text(hr.titles_text, content)
            hr._update_titles_count()
        elif name == "hi_sources" and hi is not None:
            self._write_text(hi.sources_txt, content)
        elif name == "qa_inputs" and ql is not None:
            self._write_text(ql.qa_inputs_txt, content)
        elif name == "qa_custom" and ql is not None:
            self._write_text(ql.qa_custom_terms_txt, content)
        elif name == "perf_inputs" and ql is not None:
            self._write_text(ql.perf_inputs_txt, content)
        elif name == "punct_inputs" and ql is not None:
            self._write_text(ql.punct_inputs_txt, content)
        elif name == "fm_inputs" and fm is not None:
            self._write_text(fm.inputs_txt, content)

    def _build_drop_zone_map(self) -> Dict[str, Callable[[List[Path]], Any]]:
        """Web `data-drop-zone` -> exact existing controller drop handler (built fresh so panels always resolve)."""
        a = self.app
        ing = getattr(a, "ingest_panel", None)
        bu = getattr(a, "book_update_panel", None)
        hr = getattr(a, "hymn_rev_panel", None)
        hi = getattr(a, "hymn_ingest_panel", None)
        mv = getattr(a, "movie_panel", None)
        ql = getattr(a, "quality_panel", None)
        fm = getattr(a, "foreign_mix_panel", None)

        # Specific field drop zones
        zmap: Dict[str, Callable[[List[Path]], Any]] = {
            "sc1_smart": a._handle_tab1_drop,
            "sc1_input": a._on_drop_input_docx,
            "sc1_lib": a._on_drop_library_dir,
            "sc1_out": a._on_drop_output_dir,
            "sc1_master": a._on_drop_sc1_master_path,
            "sc1_dedup": a._on_drop_sc1_dedup_dir,
            "rc_smart": a._handle_recolor_drop,
            "rc_out": a._on_drop_rc_out_dir,
            "fa_smart": a._handle_tab2_drop,
            "fa_titles": a._on_drop_fa_titles_file,
            "fa_master": a._on_drop_fa_master_dir,
            "fa_lib": a._on_drop_fa_library_dir,
            "fa_out": a._on_drop_fa_output_dir,
            "fa_dedup": a._on_drop_fa_dedup_dir,
            "dd_smart": a._handle_tab3_drop,
            "dd_pkg": a._on_drop_dd_pkg_dir,
            "dd_out": a._on_drop_dd_out_dir,
            "wc_smart": a._wc_ingest_paths,
            "wc_copy_dir": a._on_drop_wc_copy_dir,
            "fel_smart": a._fel_ingest_paths,
            "fel_out": a._on_drop_fel_output_dir,
            "fel_sp_smart": a._fel_split_handle_drop,
            "fel_sp_ref": a._on_drop_fel_split_ref_dir,
            "fel_sp_out": a._on_drop_fel_split_out_dir,
            "sm_smart": a._handle_quote_check_drop,
            "sm_titles": a._on_drop_sm_titles_file,
            "sm_search": a._on_drop_sm_search_dir,
            "sm_lib": a._on_drop_sm_lib_dir,
            "sm_out": a._on_drop_sm_output_dir,
            "sm_sc1_lib": a._on_drop_sm_sc1_lib_dir,
            "sm_sc1_out": a._on_drop_sm_sc1_out_dir,
            "sm_sc1_dedup": a._on_drop_sm_sc1_dedup_dir,
            "ts_smart": a._handle_typeset_drop,
            "ts_before": a._on_drop_ts_before_dir,
            "ts_after": a._on_drop_ts_after_dir,
            "ts_out": a._on_drop_ts_output_dir,
        }
        if ing is not None:
            zmap.update({
                "in3a_smart": ing._handle_3a_smart_drop,
                "in3a_sent": lambda ps: ing._drop_file_or_dir_into_var(ps, ing.sent_path_var, "发稿"),
                "in3a_ret": lambda ps: ing._drop_file_or_dir_into_var(ps, ing.ret_path_var, "回稿"),
                "in3a_lib": lambda ps: ing._drop_dir_into_var(ps, ing.lib_dir_var, "三语总库目录"),
                "in3a_out": lambda ps: ing._drop_dir_into_var(ps, ing.out_dir_var, "输出目录"),
                "in3a_pr": ing._drop_into_3a_proofread,
                "in3b_smart": ing._handle_3b_smart_drop,
                "in3b_lib": lambda ps: ing._drop_dir_into_var(ps, ing.pr_lib_dir_var, "三语总库目录"),
                "in3b_out": lambda ps: ing._drop_dir_into_var(ps, ing.pr_out_dir_var, "输出目录"),
                "in3b_links": ing._drop_into_3b_links,
                "oauth_json": lambda ps: self._import_oauth_json_paths(ps),
            })
        if bu is not None:
            zmap.update({
                "bu_smart": bu._apply_smart_detect,
                "bu_book": bu._on_drop_book_input,
                "bu_corpus": bu._on_drop_corpus_dir,
                "bu_baseline": bu._on_drop_baseline_file,
                "bu_opt_edits": bu._on_drop_optional_edits_file,
                "bu_out": bu._on_drop_output_dir,
            })
        if hr is not None:
            zmap.update({
                "hr_smart": hr.handle_fallback_drop,
                "hr_titles": hr._drop_into_titles,
                "hr_preshaded": hr._drop_into_preshaded,
                "hr_comp": hr._drop_into_comp,
                "hr_master": hr._drop_into_master,
                "hr_lib": hr._drop_into_lib,
                "hr_out": hr._drop_into_out,
            })
        if hi is not None:
            zmap.update({
                "hi_smart": hi.handle_fallback_drop,
                "hi_lib": lambda ps: hi._drop_dir_into_var(ps, hi.lib_dir_var, "三语总库目录"),
                "hi_out": lambda ps: hi._drop_dir_into_var(ps, hi.out_dir_var, "输出目录"),
                "hi_sources": hi._drop_into_sources,
            })
        if mv is not None:
            # NOTE: movie_tab_ui signatures are `_drop_file(paths, var, exts, sub_i, label)`,
            # `_drop_file_or_dir/_drop_dir(paths, var, sub_i, label)` and `_smart_drop_subtab(sub_i, paths)`.
            # Always pass keyword arguments so a positional mix-up can never silently break 6A/6B/9A/9B drops.
            def _mv_file(var_name: str, exts: Tuple[str, ...], label: str, sub_i: int):
                return lambda ps: mv._drop_file(ps, var=getattr(mv, var_name), exts=exts, sub_i=sub_i, label=label)

            def _mv_file_or_dir(var_name: str, label: str, sub_i: int):
                return lambda ps: mv._drop_file_or_dir(ps, var=getattr(mv, var_name), sub_i=sub_i, label=label)

            def _mv_dir(var_name: str, label: str, sub_i: int):
                return lambda ps: mv._drop_dir(ps, var=getattr(mv, var_name), sub_i=sub_i, label=label)

            def _mv_smart(sub_i: int):
                return lambda ps: mv._smart_drop_subtab(sub_i=sub_i, paths=ps)

            def _mv_9b_trilingual(ps: List[Path]) -> None:
                fn = getattr(mv, "_drop_9b_trilingual_lib", None)
                if callable(fn):
                    fn(ps)
                elif isinstance(getattr(mv, "m9b_trilingual_lib_var", None), tk.Variable):
                    mv._drop_dir(ps, var=mv.m9b_trilingual_lib_var, sub_i=3, label="外文三语稿总库")

            zmap.update({
                "m6a_smart": _mv_smart(0),
                "m6a_script": _mv_file("m6a_script_var", (".xlsx", ".docx"), "电影剧本/选段", 0),
                "m6a_lib": _mv_file_or_dir("m6a_lib_var", "最新中英/三语总库", 0),
                "m6a_out": _mv_dir("m6a_out_var", "输出目录", 0),
                "m6a_rev_lib": _mv_dir("m6a_rev_lib_var", "零散改点三语总库", 0),
                "m6b_smart": _mv_smart(1),
                "m6b_script": _mv_file("m6b_script_var", (".xlsx", ".docx"), "电影剧本", 1),
                "m6b_lib": _mv_file("m6b_quote_lib_var", (".xlsx", ".docx"), "《圣经库》", 1),
                "m6b_out": _mv_dir("m6b_out_var", "输出目录", 1),
                "m9a_smart": _mv_smart(2),
                "m9a_script": _mv_file("m9a_script_var", (".xlsx", ".docx"), "改编稿剧本", 2),
                "m9a_lib": _mv_dir("m9a_lib_var", "最新三语总库目录", 2),
                "m9a_out": _mv_dir("m9a_out_var", "输出目录", 2),
                "m9b_smart": _mv_smart(3),
                "m9b_script": _mv_file("m9b_script_var", (".xlsx", ".docx"), "音频稿剧本", 3),
                "m9b_lib": _mv_dir("m9b_lib_var", "最新总库目录", 3),
                "m9b_trilingual_lib": _mv_9b_trilingual,
                "m9b_out": _mv_dir("m9b_out_var", "输出目录", 3),
            })
        if ql is not None:
            zmap.update({
                "qa_smart": ql._handle_qa_smart_drop,
                "qa_inputs": lambda ps: ql._drop_paths_into_text(ps, ql.qa_inputs_txt, 0),
                "qa_idiom": lambda ps: ql._drop_single_file_var(ps, ql.qa_idiom_db_var, "俗语库", 0),
                "qa_quote": lambda ps: ql._drop_single_file_var(ps, ql.qa_quote_db_var, "圣经库", 0),
                "qa_custom": ql._drop_custom_terms,
                "qa_out": lambda ps: ql._drop_dir_var(ps, ql.qa_out_dir_var, "报告输出目录", 0),
                "perf_smart": lambda ps: ql._drop_paths_into_text(ps, ql.perf_inputs_txt, 1),
                "perf_out": lambda ps: ql._drop_dir_var(ps, ql.perf_out_dir_var, "优化输出目录", 1),
                "punct_smart": lambda ps: ql._drop_paths_into_text(ps, ql.punct_inputs_txt, 2),
                "punct_out": lambda ps: ql._drop_dir_var(ps, ql.punct_out_dir_var, "标点检查输出目录", 2),
            })
        if fm is not None:
            zmap.update({
                "fm_smart": fm.handle_fallback_drop,
                "fm_out": fm._drop_out_dir,
            })
        return zmap

    def _handle_file_drop(self, zone: str, paths: List[Path]) -> None:
        a = self.app
        zmap = self._build_drop_zone_map()

        # Sidebar tab direct drop (`nav_main`, `nav_recolor`, etc.)
        if zone.startswith("nav_"):
            target_tab = zone[4:]
            a._switch_tab(target_tab)
            a._on_drop_fallback(paths)
            return

        fn = zmap.get(zone)
        if callable(fn):
            fn(paths)
        else:
            a._on_drop_fallback(paths)

    def _import_oauth_json_paths(self, paths: List[Path]) -> None:
        ing = getattr(self.app, "ingest_panel", None)
        if ing is None:
            return
        jsons = [p for p in paths if p.is_file() and p.suffix.lower() == ".json"]
        if not jsons:
            messagebox.showwarning("提示", "请拖入有效的 Google OAuth .json 授权文件。")
            return
        try:
            info = ing.oauth.import_json_file(jsons[0])
            self._sync_all_oauth_labels()
            ing._save_app_settings()
            messagebox.showinfo("导入成功", f"已导入 Google 授权 JSON：{info.get('filename', jsons[0].name)}")
        except Exception as ex:
            messagebox.showerror("导入 JSON 失败", str(ex))

    def _sync_all_oauth_labels(self) -> None:
        for pn in ("ingest_panel", "hymn_ingest_panel", "movie_panel"):
            p = getattr(self.app, pn, None)
            if p is not None and hasattr(p, "_refresh_oauth_label"):
                try:
                    p._refresh_oauth_label()
                except Exception:
                    pass

    # ---------------- Full Action Command Dispatcher ----------------

    def _build_direct_action_map(self) -> Dict[str, Optional[Callable[[], Any]]]:
        a = self.app
        ing = getattr(a, "ingest_panel", None)
        bu = getattr(a, "book_update_panel", None)
        hr = getattr(a, "hymn_rev_panel", None)
        hi = getattr(a, "hymn_ingest_panel", None)
        mv = getattr(a, "movie_panel", None)
        ql = getattr(a, "quality_panel", None)
        fm = getattr(a, "foreign_mix_panel", None)
        # Direct no-arg method table across all 15 tabs
        direct: Dict[str, Optional[Callable[[], Any]]] = {
            # Tab 1: Scattered Revision
            "sc1_browse_input_file": a._browse_input,
            "sc1_browse_input_dir": a._browse_input_dir,
            "sc1_refresh_input": a._refresh_input_docx_status,
            "sc1_browse_lib": a._browse_library,
            "sc1_refresh_lib": lambda: a._refresh_library_index_manual(a.library_dir_var.get(), "main"),
            "sc1_browse_out": a._browse_output,
            "sc1_open_out": a._open_output_dir,
            "sc1_browse_master_file": a._browse_sc1_master_file,
            "sc1_browse_master_dir": a._browse_sc1_master_dir,
            "sc1_browse_dedup": a._browse_sc1_dedup_dir,
            "sc1_run": a._on_run_oneclick,
            # Tab 1B: Recolor
            "rc_add_files": a._rc_add_files,
            "rc_add_folder": a._rc_add_folder,
            "rc_clear_all": a._rc_clear_all,
            "rc_browse_out": a._rc_browse_out_dir,
            "rc_open_out": a._rc_open_out_dir,
            "rc_run": a._on_run_recolor_sync,
            # Tab 2: Full Article
            "fa_import_titles": a._fa_import_titles_file,
            "fa_clear_titles": a._fa_clear_titles,
            "fa_browse_master": a._fa_browse_master_dir,
            "fa_refresh_master": a._refresh_master_index_manual,
            "fa_browse_lib": a._fa_browse_library_dir,
            "fa_refresh_lib": lambda: a._refresh_library_index_manual(a.fa_library_dir_var.get(), "fa"),
            "fa_browse_out": a._fa_browse_output_dir,
            "fa_open_out": a._fa_open_output_dir,
            "fa_browse_dedup": a._fa_browse_dedup_dir,
            "fa_run": a._on_run_full_article,
            # Tab 3: Dedup
            "dd_add_files": a._dd_add_files,
            "dd_add_folder": a._dd_add_folder,
            "dd_clear_all": a._dd_clear_all,
            "dd_browse_pkg": a._dd_browse_pkg_dir,
            "dd_browse_out": a._dd_browse_out_dir,
            "dd_open_out": a._dd_open_out_dir,
            "dd_run": a._on_run_dedup,
            # Tab 5: Word Counter
            "wc_add_files": a._wc_add_files,
            "wc_add_folder": a._wc_add_folder,
            "wc_clear_all": a._wc_clear_all,
            "wc_browse_copy_dir": a._wc_browse_copy_dir,
            "wc_refresh": a._wc_refresh_previews,
            "wc_run": a._wc_execute_rename,
            # Tab 6: Fellowship Part Merge / Split
            "fel_add_folder": a._fel_add_folder,
            "fel_add_files": a._fel_add_files,
            "fel_auto_resort": a._fel_auto_resort,
            "fel_clear_all": a._fel_clear_all,
            "fel_browse_out": a._fel_browse_output,
            "fel_open_out": a._fel_open_output_dir,
            "fel_run": a._on_run_fellowship,
            "fel_sp_add_files": a._fel_split_add_whole_files,
            "fel_sp_add_folder": a._fel_split_add_whole_folder,
            "fel_sp_clear_all": a._fel_split_clear_all,
            "fel_sp_browse_ref": a._fel_split_browse_ref,
            "fel_sp_browse_out": a._fel_split_browse_out,
            "fel_sp_open_out": a._fel_split_open_out,
            "fel_sp_run": a._on_run_fellowship_split,
            # Tab 7: Sermon Quote Checker
            "sm_import_titles": a._sm_import_titles_file,
            "sm_add_files": a._sm_add_files,
            "sm_add_folder": a._sm_add_folder,
            "sm_clear_all": a._sm_clear_all,
            "sm_browse_search": a._sm_browse_search_dir,
            "sm_browse_lib": a._sm_browse_lib_dir,
            "sm_refresh_lib": a._sm_refresh_lib_index,
            "sm_browse_out": a._sm_browse_output_dir,
            "sm_open_out": a._sm_open_output_dir,
            "sm_run": a._on_run_quote_checker,
            "sm_sc1_browse_lib": a._sm_sc1_browse_lib,
            "sm_sc1_refresh_lib": a._sm_sc1_refresh_lib,
            "sm_sc1_browse_out": a._sm_sc1_browse_out,
            "sm_sc1_open_out": a._sm_sc1_open_out,
            "sm_sc1_browse_dedup": a._sm_sc1_browse_dedup,
            "sm_run_chain_sc1": a._on_run_sm_chain_sc1,
            "sm_send_to_sc1": a._sm_send_to_sc1,
            # Tab 8: Typeset Registrar
            "ts_browse_smart": a._ts_browse_smart_or_before,
            "ts_browse_before": a._ts_browse_before_dir,
            "ts_browse_after": a._ts_browse_after_dir,
            "ts_swap_dirs": a._ts_swap_dirs,
            "ts_refresh_pair": a._ts_refresh_summary,
            "ts_browse_out": a._ts_browse_output_dir,
            "ts_open_out": a._ts_open_output_dir,
            "ts_run": a._on_run_typeset_registrar,
            # Tab 14: Settings
            "settings_save": a._on_save_settings_clicked,
            "settings_test_one": a._on_test_api,
            "settings_clear_keys": a._on_clear_settings_keys,
            "settings_refresh_models": a._on_refresh_models_clicked,
        }
        if ing is not None:
            direct.update({
                "in3a_pick_sent_file": lambda: ing._pick_file(ing.sent_path_var, [("Word", "*.docx")]),
                "in3a_pick_sent_dir": lambda: ing._pick_dir(ing.sent_path_var),
                "in3a_pick_ret_file": lambda: ing._pick_file(ing.ret_path_var, [("Word", "*.docx")]),
                "in3a_pick_ret_dir": lambda: ing._pick_dir(ing.ret_path_var),
                "in3a_pick_lib_dir": lambda: ing._pick_dir(ing.lib_dir_var),
                "in3a_pick_out_dir": lambda: ing._pick_dir(ing.out_dir_var),
                "in3a_add_xlsx": ing._add_3a_xlsx,
                "in3a_run": lambda: ing._run_3a(check_only=False),
                "in3a_check": lambda: ing._run_3a(check_only=True),
                "in3b_pick_lib_dir": lambda: ing._pick_dir(ing.pr_lib_dir_var),
                "in3b_pick_out_dir": lambda: ing._pick_dir(ing.pr_out_dir_var),
                "in3b_add_sheet": ing._add_3b_local_sheet,
                "in3b_run": ing._run_3b,
                "in_open_out": ing._open_last_output,
                "in_open_col_dialog": ing._open_col_dialog,
                "in_open_punct_dialog": ing._open_punct_regex_dialog,
            })
        if bu is not None:
            direct.update({
                "bu_browse_smart": bu._browse_smart_folder,
                "bu_browse_book_dir": bu._browse_book_dir,
                "bu_browse_book_files": bu._browse_book_files,
                "bu_browse_corpus": bu._browse_corpus_dir,
                "bu_browse_baseline_file": bu._browse_baseline_file,
                "bu_browse_baseline_dir": bu._browse_baseline_dir,
                "bu_clear_baseline": bu._clear_baseline_file,
                "bu_browse_opt_edits": bu._browse_optional_edits_file,
                "bu_clear_opt_edits": bu._clear_optional_edits_file,
                "bu_browse_out": bu._browse_output_dir,
                "bu_open_out": bu._open_output_dir,
                "bu_run": bu._start_run,
            })
        if hr is not None:
            direct.update({
                "hr_import_titles": hr._import_titles_file,
                "hr_clear_titles": hr._clear_titles,
                "hr_pick_preshaded": lambda: hr._pick_file(hr.preshaded_path_var, [("Word 文档", "*.docx")]),
                "hr_clear_preshaded": lambda: hr.preshaded_path_var.set(""),
                "hr_pick_comp": lambda: hr._pick_file(hr.comp_path_var, [("Word 文档", "*.docx")]),
                "hr_clear_comp": lambda: hr.comp_path_var.set(""),
                "hr_pick_master_file": lambda: hr._pick_file(hr.master_path_var, [("Word 文档", "*.docx")]),
                "hr_pick_master_dir": lambda: hr._pick_dir(hr.master_path_var),
                "hr_pick_lib_dir": lambda: hr._pick_dir(hr.lib_dir_var),
                "hr_pick_out_dir": lambda: hr._pick_dir(hr.out_dir_var),
                "hr_open_out": hr._open_last_output,
                "hr_run": lambda: hr._start_run(force_bilingual_only=None),
                "hr_run_bilingual": lambda: hr._start_run(force_bilingual_only=True),
            })
        if hi is not None:
            direct.update({
                "hi_pick_lib_dir": lambda: hi._pick_dir(hi.lib_dir_var),
                "hi_pick_out_dir": lambda: hi._pick_dir(hi.out_dir_var),
                "hi_add_summary": hi._add_summary_file,
                "hi_add_folder": hi._add_local_folder,
                "hi_preview": hi._preview_inputs,
                "hi_clear_sources": hi._clear_sources,
                "hi_open_col_dialog": hi._open_col_mapping_dialog,
                "hi_open_out": hi._open_last_output,
                "hi_open_report": hi._open_last_report,
                "hi_run": hi._run_ingest,
            })
        if mv is not None:
            direct.update({
                "m6a_pick_script": lambda: mv._pick_file(mv.m6a_script_var, [("剧本/选段", "*.xlsx *.docx")], 0),
                "m6a_pick_lib_file": lambda: mv._pick_file(mv.m6a_lib_var, [("Word", "*.docx")], 0),
                "m6a_pick_lib_dir": lambda: mv._pick_dir(mv.m6a_lib_var, 0),
                "m6a_pick_out_dir": lambda: mv._pick_dir(mv.m6a_out_var, 0),
                "m6a_pick_rev_lib_dir": lambda: mv._pick_dir(mv.m6a_rev_lib_var, 0),
                "m6a_run": mv._run_6a,
                "m6b_pick_script": lambda: mv._pick_file(mv.m6b_script_var, [("剧本", "*.xlsx *.docx")], 1),
                "m6b_pick_lib": lambda: mv._pick_file(mv.m6b_quote_lib_var, [("圣经库", "*.xlsx *.docx")], 1),
                "m6b_pick_out_dir": lambda: mv._pick_dir(mv.m6b_out_var, 1),
                "m6b_run": mv._run_6b,
                "m9a_pick_script": lambda: mv._pick_file(mv.m9a_script_var, [("剧本", "*.xlsx *.docx")], 2),
                "m9a_pick_lib_dir": lambda: mv._pick_dir(mv.m9a_lib_var, 2),
                "m9a_pick_out_dir": lambda: mv._pick_dir(mv.m9a_out_var, 2),
                "m9a_reset_cols": mv._reset_9a_cols,
                "m9a_run": mv._run_9a,
                "m9b_pick_script": lambda: mv._pick_file(mv.m9b_script_var, [("剧本", "*.xlsx *.docx")], 3),
                "m9b_pick_lib_dir": lambda: mv._pick_dir(mv.m9b_lib_var, 3),
                "m9b_pick_out_dir": lambda: mv._pick_dir(mv.m9b_out_var, 3),
                "m9b_pick_trilingual_lib_dir": lambda: (
                    mv._pick_9b_trilingual_lib()
                    if callable(getattr(mv, "_pick_9b_trilingual_lib", None))
                    else mv._pick_dir(mv.m9b_trilingual_lib_var, 3)
                ),
                "m9b_run": mv._run_9b,
                "mv_open_out": mv._open_last_output,
            })
        if ql is not None:
            direct.update({
                "qa_add_files": ql._add_qa_files,
                "qa_add_dir": ql._add_qa_dir,
                "qa_pick_idiom": lambda: ql._pick_single_file(ql.qa_idiom_db_var, [("Excel / Word", "*.xlsx *.csv *.docx")], 0),
                "qa_pick_quote": lambda: ql._pick_single_file(ql.qa_quote_db_var, [("Excel / Word", "*.xlsx *.csv *.docx")], 0),
                "qa_import_custom": ql._import_custom_terms_file,
                "qa_pick_out": lambda: ql._pick_dir(ql.qa_out_dir_var, 0),
                "qa_run": ql._run_consistency_qa,
                "perf_add_files": ql._add_perf_files,
                "perf_add_dir": ql._add_perf_dir,
                "perf_pick_out": lambda: ql._pick_dir(ql.perf_out_dir_var, 1),
                "perf_run": ql._run_perf_opt,
                "punct_add_files": ql._add_punct_files,
                "punct_add_dir": ql._add_punct_dir,
                "punct_pick_out": lambda: ql._pick_dir(ql.punct_out_dir_var, 2),
                "punct_open_manager": ql._open_punct_manager,
                "punct_run": ql._run_punct_regex_qa,
                "ql_open_out": ql._open_last_output,
            })
        if fm is not None:
            direct.update({
                "fm_add_files": fm._add_files,
                "fm_add_dir": fm._add_dir,
                "fm_pick_out": fm._pick_out_dir,
                "fm_run": fm._run,
                "fm_open_out": fm._open_last_output,
            })
        return direct

    def _handle_action(self, cmd: str, msg: Dict[str, Any]) -> None:
        a = self.app
        ing = getattr(a, "ingest_panel", None)
        bu = getattr(a, "book_update_panel", None)
        hr = getattr(a, "hymn_rev_panel", None)
        hi = getattr(a, "hymn_ingest_panel", None)
        mv = getattr(a, "movie_panel", None)
        ql = getattr(a, "quality_panel", None)
        fm = getattr(a, "foreign_mix_panel", None)
        indices = [int(x) for x in (msg.get("indices") or []) if str(x).isdigit()]

        # Global shell actions
        if cmd == "switch_classic_ui":
            if self.host is not None:
                self.host.set_visible(False)
            return
        if cmd == "clear_caches":
            a._on_clear_all_caches()
            return
        if cmd == "open_new_window":
            if callable(getattr(a, "_open_new_workbench_window", None)):
                a._open_new_workbench_window()
            return
        if cmd in ("sc1_history_pick", "sc1_history_remove", "sc1_history_clear"):
            field = str(msg.get("field") or "")
            path_val = str(msg.get("path") or "")
            if cmd == "sc1_history_pick" and callable(getattr(a, "_sc1_history_pick", None)):
                var_name = str(msg.get("var") or "")
                if var_name in getattr(a, "_SM_SC1_HISTORY_TARGETS", {}):
                    a._sm_sc1_history_pick(var_name, path_val)
                else:
                    a._sc1_history_pick(field, path_val)
            elif cmd == "sc1_history_remove" and callable(getattr(a, "_sc1_history_remove", None)):
                a._sc1_history_remove(field, path_val)
            elif cmd == "sc1_history_clear" and callable(getattr(a, "_sc1_history_clear", None)):
                a._sc1_history_clear(field)
            return
        if cmd == "check_network":
            a._on_network_indicator_clicked()
            return
        if cmd == "open_dir_direct":
            raw_p = str(msg.get("path") or "").strip()
            if raw_p and Path(raw_p).exists():
                open_path_in_os(Path(raw_p))
            else:
                messagebox.showinfo("提示", "请先选择或生成真实存在的输出目录。")
            return
        if cmd == "reset_tab":
            tkey = str(msg.get("tab") or a.active_tab_key)
            a._reset_tab_state(tkey)
            return
        if cmd == "clear_log":
            tkey = str(msg.get("tab") or a.active_tab_key)
            lmap = {
                "main": getattr(a, "log_text", None),
                "recolor": getattr(a, "rc_log_text", None),
                "fa": getattr(a, "fa_log_text", None),
                "dd": getattr(a, "dd_log_text", None),
                "wc": getattr(a, "wc_log_text", None),
                "fel": getattr(a, "fel_log_text", None),
                "quote_check": getattr(a, "sm_log_text", None),
                "typeset": getattr(a, "ts_log_text", None),
                "ingest": getattr(ing, "log_box", None),
                "book_update": getattr(bu, "log_box", None),
                "hymn_rev": getattr(hr, "log_box", None),
                "hymn_ingest": getattr(hi, "log_box", None),
                "movie_suite": getattr(mv, "log_box", None),
                "quality_suite": getattr(ql, "log_box", None),
                "foreign_mix": getattr(fm, "log_box", None),
            }
            self._write_text(lmap.get(tkey), "")
            return

        direct = self._build_direct_action_map()

        if cmd in direct and callable(direct[cmd]):
            direct[cmd]()
            return

        # Table row selection commands
        if cmd == "rc_remove_selected":
            self._select_tree_indices(a.rc_tree, indices)
            a._rc_remove_selected()
        elif cmd == "dd_remove_selected":
            self._select_tree_indices(a.dd_tree, indices)
            a._dd_remove_selected()
        elif cmd == "wc_remove_selected":
            self._select_tree_indices(a.wc_tree, indices)
            a._wc_remove_selected()
        elif cmd == "fel_remove_selected":
            self._select_tree_indices(a.fel_tree, indices)
            a._fel_remove_selected()
        elif cmd == "fel_move_up":
            self._select_tree_indices(a.fel_tree, indices)
            a._fel_move_up()
        elif cmd == "fel_move_down":
            self._select_tree_indices(a.fel_tree, indices)
            a._fel_move_down()
        elif cmd == "fel_reorder":
            try:
                target = int(msg.get("target"))
            except (TypeError, ValueError):
                target = -1
            if indices and target >= 0 and hasattr(a, "_fel_move_rows_to"):
                a._fel_move_rows_to(indices, target)
        elif cmd == "fel_sp_remove_selected":
            self._select_tree_indices(a.fel_split_tree, indices)
            a._fel_split_remove_selected()
        elif cmd == "open_list_item_dir":
            list_name = str(msg.get("list_name") or "")
            idx = int(msg.get("index") or 0)
            arr = getattr(a, list_name, [])
            if 0 <= idx < len(arr):
                p = Path(arr[idx])
                open_path_in_os(p.parent if p.is_file() else p)

        # Web Modal RPCs: API Key Batch Test, Language Manager, Google OAuth, Software Update
        elif cmd == "web_test_all_keys":
            self._run_web_key_batch_test()
        elif cmd == "web_prune_failed_keys":
            self._prune_web_failed_keys()
        elif cmd == "lang_toggle_fav":
            self._lang_toggle_fav(str(msg.get("code") or ""))
        elif cmd == "lang_upsert":
            self._lang_upsert(msg.get("entry") or {})
        elif cmd == "lang_delete":
            self._lang_delete(str(msg.get("code") or ""))
        elif cmd == "oauth_pick_json":
            f = filedialog.askopenfilename(title="选择 Google OAuth JSON 授权文件", filetypes=[("JSON", "*.json")])
            if f:
                self._import_oauth_json_paths([Path(f)])
        elif cmd == "oauth_authorize":
            self._run_oauth_browser_login()
        elif cmd == "oauth_logout" and ing is not None:
            ing.oauth.logout()
            self._sync_all_oauth_labels()
            ing._save_app_settings()
        elif cmd == "oauth_clear" and ing is not None:
            ing.oauth.clear_all()
            self._sync_all_oauth_labels()
            ing._save_app_settings()
        elif cmd == "web_check_update":
            self._run_web_update_check()
        elif cmd == "web_apply_update":
            self._run_web_update_apply()

    # ---------------- Web Modal Backend Helpers ----------------

    def _run_web_key_batch_test(self) -> None:
        if self._key_test_running or self.host is None:
            return
        raw = self._read_text(getattr(self.app, "settings_key_editor", None))
        keys = parse_api_keys(raw)
        if not keys:
            messagebox.showwarning("提示", "请先在密钥列表输入至少 1 个 API Key。")
            return
        self._key_test_running = True
        self._prunable_keys = []
        model_id = self.app._get_model_id()
        api_mode = self.app._get_api_mode_code()
        self.host.send_json({
            "type": "key_test_event",
            "phase": "start",
            "total": len(keys),
            "model": model_id,
        })

        def _each(done_i: int, tot: int, item: dict):
            st_k = str(item.get("status_kind") or "")
            if item["ok"] and st_k == "server_busy":
                badge, lvl = "有效·503繁忙", "ok"
            elif item["ok"]:
                badge, lvl = "可用", "ok"
            elif st_k == "rate_limited":
                badge, lvl = "有效·429保护", "warn"
            elif st_k in ("model_not_found", "network_error"):
                badge, lvl = "网络/模型异常", "warn"
            else:
                badge, lvl = "永久失效", "err"
            detail = redact_secrets(str(item.get("detail", "")).splitlines()[0][:120], extra_secret=keys)
            if self.host is not None:
                self.root.after(0, lambda d=done_i, t=tot, m=item["masked"], b=badge, l=lvl, dt=detail: self.host.send_json({
                    "type": "key_test_event",
                    "phase": "item",
                    "done": d,
                    "total": t,
                    "pct": int(round((d / max(1, t)) * 100)),
                    "masked": m,
                    "badge": b,
                    "level": l,
                    "detail": dt,
                }))

        def _worker():
            t0 = time.perf_counter()
            try:
                reps = test_all_api_keys(keys, model=model_id, api_mode=api_mode, on_each_cb=_each)
                elapsed = time.perf_counter() - t0
                ok_cnt = sum(1 for r in reps if r["ok"])
                rate_cnt = sum(1 for r in reps if not r["ok"] and r.get("status_kind") == "rate_limited")
                prunable = [r["key"] for r in reps if r.get("prunable")]
                self._prunable_keys = prunable
                summary = f"检测完成（耗时 {elapsed:.1f}s）：可用 {ok_cnt} 个 · 429受限保护 {rate_cnt} 个 · 永久失效 {len(prunable)} 个"
            except Exception as ex:
                prunable = []
                summary = f"检测中止：{ex}"
            finally:
                self._key_test_running = False
            if self.host is not None:
                self.root.after(0, lambda s=summary, p_cnt=len(prunable): self.host.send_json({
                    "type": "key_test_event",
                    "phase": "done",
                    "pct": 100,
                    "summary": s,
                    "prunable_count": p_cnt,
                }))

        threading.Thread(target=_worker, daemon=True).start()

    def _prune_web_failed_keys(self) -> None:
        if not self._prunable_keys:
            return
        bad_set = set(self._prunable_keys)
        raw = self._read_text(getattr(self.app, "settings_key_editor", None))
        kept_lines = []
        for ln in raw.splitlines():
            ks = parse_api_keys(ln)
            if ks and all(k in bad_set for k in ks):
                continue
            kept_lines.append(ln)
        new_txt = "\n".join(kept_lines).strip()
        self._handle_set_text("settings_keys", (new_txt + "\n") if new_txt else "")
        removed = len(bad_set)
        self._prunable_keys = []
        self.app._save_settings()
        messagebox.showinfo("清理完成", f"已自动剔除 {removed} 个永久失效 (401/403) 的 API Key。")

    def _lang_toggle_fav(self, code: str) -> None:
        c = code.strip().upper()
        if not c:
            return
        for ent in self.app.languages:
            if str(ent.get("code", "")).strip().upper() == c:
                ent["favorite"] = not bool(ent.get("favorite"))
                break
        self.app.favorite_langs = [str(e.get("code", "")).strip().upper() for e in self.app.languages if e.get("favorite")]
        save_languages(self.app.languages)
        self.app._refresh_all_lang_combos()
        self.app._refresh_fav_summary()
        self.app._save_settings()

    def _lang_upsert(self, entry: Dict[str, Any]) -> None:
        code = str(entry.get("code") or "").strip().upper()
        name = str(entry.get("name") or "").strip()
        if not code or not name:
            messagebox.showwarning("提示", "语种代号与显示名称不能为空。")
            return
        updated = False
        for ent in self.app.languages:
            if str(ent.get("code", "")).strip().upper() == code:
                ent["name"] = name
                ent["font"] = str(entry.get("font") or ent.get("font") or "Times New Roman").strip()
                ent["title_sz"] = int(entry.get("title_sz") or ent.get("title_sz") or 32)
                ent["body_sz"] = int(entry.get("body_sz") or ent.get("body_sz") or 24)
                ent["citation_sz"] = int(entry.get("citation_sz") or ent.get("citation_sz") or 21)
                ent["favorite"] = bool(entry.get("favorite", ent.get("favorite", False)))
                updated = True
                break
        if not updated:
            self.app.languages.append({
                "code": code,
                "name": name,
                "keywords": [code.lower(), name],
                "font": str(entry.get("font") or "Times New Roman").strip(),
                "title_sz": int(entry.get("title_sz") or 32),
                "body_sz": int(entry.get("body_sz") or 24),
                "citation_sz": int(entry.get("citation_sz") or 21),
                "favorite": bool(entry.get("favorite", False)),
            })
        self.app.favorite_langs = [str(e.get("code", "")).strip().upper() for e in self.app.languages if e.get("favorite")]
        save_languages(self.app.languages)
        self.app._refresh_all_lang_combos()
        self.app._refresh_fav_summary()
        self.app._save_settings()

    def _lang_delete(self, code: str) -> None:
        c = code.strip().upper()
        if not c:
            return
        self.app.languages = [e for e in self.app.languages if str(e.get("code", "")).strip().upper() != c]
        self.app.favorite_langs = [str(e.get("code", "")).strip().upper() for e in self.app.languages if e.get("favorite")]
        save_languages(self.app.languages)
        self.app._refresh_all_lang_combos()
        self.app._refresh_fav_summary()
        self.app._save_settings()

    def _run_oauth_browser_login(self) -> None:
        ing = getattr(self.app, "ingest_panel", None)
        if ing is None:
            return
        if not ing.oauth.has_client_config:
            messagebox.showwarning("提示", "请先导入 Google OAuth credentials.json 文件。")
            return

        def _worker():
            try:
                ing.oauth.authorize_interactive()
                self.root.after(0, lambda: (
                    self._sync_all_oauth_labels(),
                    ing._save_app_settings(),
                    self.push_full_state(),
                    messagebox.showinfo("授权成功", f"Google 账户已成功登录授权：{ing.oauth.user_email}"),
                ))
            except Exception as ex:
                self.root.after(0, lambda e=str(ex): messagebox.showerror("Google 授权失败", e))

        threading.Thread(target=_worker, daemon=True).start()

    def _run_web_update_check(self) -> None:
        if self._update_busy or self.host is None:
            return
        self._update_busy = True
        self.host.send_json({"type": "update_event", "phase": "checking"})

        def _worker():
            def _send(payload: Dict[str, Any]) -> None:
                if self.host is not None:
                    self.host.send_json(payload)

            try:
                info = updater.check_for_updates(current_version=updater.APP_VERSION)
                self.app._latest_update_info = info
                self.root.after(0, lambda i=info: (
                    _send({"type": "update_event", "phase": "checked", "info": i}),
                    self.push_full_state(),
                ))
            except Exception as ex:
                self.root.after(0, lambda e=str(ex): _send({"type": "update_event", "phase": "error", "error": e}))
            finally:
                self._update_busy = False

        threading.Thread(target=_worker, daemon=True).start()

    def _capture_drop_state_sig(self) -> Tuple[Any, ...]:
        """Lightweight snapshot of loaded inputs/lists to detect whether a drop actually loaded anything."""
        try:
            snap = self.collect_state_snapshot()
            return (
                json.dumps(snap.get("vars") or {}, ensure_ascii=False, sort_keys=True),
                json.dumps(snap.get("texts") or {}, ensure_ascii=False, sort_keys=True),
                json.dumps(snap.get("tables") or {}, ensure_ascii=False, sort_keys=True),
            )
        except Exception:
            return ()

    @staticmethod
    def _paths_already_in_sig(p_objs: List[Path], sig: Tuple[Any, ...]) -> bool:
        if not sig or not p_objs:
            return False
        blob = "\n".join(str(x) for x in sig).lower().replace("\\\\", "\\")
        for p in p_objs:
            try:
                norm = str(p.resolve()).lower()
            except Exception:
                norm = str(p).lower()
            raw = str(p).lower()
            name = p.name.lower()
            if (norm and norm in blob) or (raw and raw in blob) or (len(name) >= 3 and name in blob):
                return True
        return False

    def _run_web_update_apply(self) -> None:
        if self._update_busy or self.host is None:
            return
        info = self.app._latest_update_info
        if not isinstance(info, dict) or not info.get("has_update") or info.get("needs_full_install"):
            self._run_web_update_check()
            return
        any_running_fn = getattr(type(self.app), "_any_task_running", None)
        is_busy = bool(any_running_fn(self.app)) if callable(any_running_fn) else bool(getattr(self.app, "is_running", False))
        if is_busy:
            self.host.send_json({
                "type": "update_event",
                "phase": "error",
                "error": "当前后台有文档整理任务正在运行，请等待任务完成后再执行自动更新重启。",
            })
            return
        self._update_busy = True
        info_snapshot = dict(info)

        def _send_safe(payload: Dict[str, Any]) -> None:
            if self.host is not None:
                self.host.send_json(payload)

        def _post_ui(fn: Callable[[], Any]) -> None:
            try:
                self.root.after(0, fn)
            except Exception:
                pass

        def _prog(pct: float, msg_txt: str):
            try:
                p_val = int(round(max(0.0, min(100.0, float(pct)))))
            except (TypeError, ValueError):
                p_val = 0
            _post_ui(lambda p=p_val, m=str(msg_txt or ""): _send_safe({
                "type": "update_event",
                "phase": "downloading",
                "pct": p,
                "message": m,
            }))

        def _worker():
            try:
                # Keyword MUST match `updater.download_and_apply_update(update_info, progress_fn=..., timeout=...)`
                res = updater.download_and_apply_update(info_snapshot, progress_fn=_prog)
                self._update_busy = False
                res_d = res if isinstance(res, dict) else {}
                if res_d.get("ready_to_restart"):
                    _post_ui(lambda: (
                        self.app._save_settings(),
                        self.shutdown(),
                        self.root.after(150, self.app._exit_for_update_restart),
                    ))
                else:
                    _post_ui(lambda r=res_d: _send_safe({
                        "type": "update_event",
                        "phase": "staged",
                        "message": f"源码运行模式：更新包 v{r.get('version', '')} 校验通过，未安装。",
                    }))
            except Exception as ex:
                self._update_busy = False
                err_line = (str(ex).strip().splitlines() or [ex.__class__.__name__])[0]
                _post_ui(lambda e=err_line: _send_safe({"type": "update_event", "phase": "error", "error": e}))

        threading.Thread(target=_worker, daemon=True).start()

    # ---------------- Drag & Drop Visual Feedback ----------------

    _TAB_LOG_KEYS = {
        "main": "main",
        "recolor": "recolor",
        "fa": "fa",
        "dd": "dd",
        "wc": "wc",
        "fel": "fel",
        "quote_check": "quote_check",
        "typeset": "typeset",
    }

    def _append_active_tab_log(self, line: str) -> None:
        a = self.app
        tab = str(getattr(a, "active_tab_key", "main") or "main")
        try:
            fn_any = getattr(a, "_append_log_any_tab", None)
            if callable(fn_any):
                fn_any(line, tab)
            elif tab in self._TAB_LOG_KEYS and hasattr(a, "_append_log"):
                a._append_log(line, target_tab=tab)
        except Exception:
            pass

    def _send_drop_feedback(self, zone: str, label: str, paths: List[Path], ok: bool = True, error: str = "") -> None:
        """Toast + row badge + log line so users always see WHAT was dropped and WHERE it went."""
        if zone.startswith("nav_"):
            tab_key = zone[4:]
            label = label or f"「{tab_key}」页面"
        target_lbl = label or "当前页面（智能识别）"
        info: Dict[str, Any] = {"summary": "", "items": []}
        if paths:
            try:
                info = summarize_dropped_paths(paths)
            except Exception:
                info = {"summary": f"{len(paths)} 项", "items": [str(p) for p in paths[:6]]}
        summary = str(info.get("summary") or "")
        if ok and paths:
            self._append_active_tab_log(f"📥 拖入到【{target_lbl}】：{summary}")
        elif error:
            self._append_active_tab_log(f"⚠️ 拖入到【{target_lbl}】未成功：{error}")
        if self.host is not None:
            self.host.send_json({
                "type": "drop_feedback",
                "zone": zone,
                "label": target_lbl,
                "ok": bool(ok and paths),
                "summary": summary,
                "items": list(info.get("items") or [])[:8],
                "error": str(error or ""),
            })
