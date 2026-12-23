"""Native Windows Explorer file & folder drag-and-drop for Tkinter (100% stdlib ctypes).

Hooks WM_DROPFILES on the top-level HWND using 64-bit-safe GetWindowLongPtrW / SetWindowLongPtrW /
CallWindowProcW, extracts full UTF-16 Unicode paths via DragQueryFileW, and enqueues drop events
into a lock-free SimpleQueue polled by Tkinter's normal event loop (strictly avoiding any _tkinter
calls inside the raw Win32 WndProc callback, which would corrupt _tkinter's GIL thread state).
"""

import ctypes
import os
from pathlib import Path
import queue
import sys
import time
import tkinter as tk
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

if sys.platform == "win32":
    from ctypes import wintypes
else:
    wintypes = None  # type: ignore[assignment]


def create_tk_root() -> tk.Tk:
    """Create a Tk root window, enabling native Finder/X11 drag-and-drop via tkinterdnd2 when available."""
    if sys.platform != "win32":
        try:
            from tkinterdnd2 import TkinterDnD  # type: ignore[import-not-found]

            return TkinterDnD.Tk()
        except Exception:
            pass
    return tk.Tk()


_DOC_EXTS = (".docx", ".xlsx", ".csv", ".txt", ".json")


def _scan_dir_counts(root: Path, time_budget_s: float = 0.8, max_entries: int = 20000) -> Dict[str, Any]:
    """Bounded recursive scan (time + entry budget) so huge library folders never freeze the UI."""
    counts: Dict[str, int] = {}
    sub_dirs = 0
    seen = 0
    truncated = False
    t_end = time.perf_counter() + max(0.05, float(time_budget_s))
    try:
        for cur, dirs, files in os.walk(str(root)):
            dirs[:] = [d for d in dirs if not d.startswith(".")]
            if cur != str(root):
                sub_dirs += 1
            for fn in files:
                seen += 1
                if fn.startswith("~$") or fn.startswith("."):
                    continue
                ext = os.path.splitext(fn)[1].lower()
                if ext in _DOC_EXTS:
                    counts[ext] = counts.get(ext, 0) + 1
            if seen >= max_entries or time.perf_counter() > t_end:
                truncated = True
                break
    except Exception:
        pass
    return {"counts": counts, "sub_dirs": sub_dirs, "truncated": truncated}


def _fmt_counts(counts: Dict[str, int], truncated: bool) -> str:
    parts = [f"{counts[ext]} 份 {ext}" for ext in _DOC_EXTS if counts.get(ext)]
    plus = "+" if truncated else ""
    if not parts:
        return "未发现 .docx/.xlsx 文档" + ("（仅快速扫描了前部分）" if truncated else "")
    return "、".join(parts) + plus


def summarize_dropped_paths(paths: Sequence[Path], time_budget_s: float = 1.2) -> Dict[str, Any]:
    """
    Human-readable summary of dropped files/folders for toast / badge / log feedback, e.g.
    `文件夹「外文三语总库」（含 128 份 .docx，6 个子文件夹）` or `3 项：文件夹 2 个、文件 1 个（共 25 份 .docx）`.
    """
    items: List[str] = []
    dirs: List[Path] = []
    files: List[Path] = []
    missing: List[Path] = []
    for p in paths:
        try:
            pp = Path(p)
            if pp.is_dir():
                dirs.append(pp)
            elif pp.is_file():
                files.append(pp)
            else:
                missing.append(pp)
        except Exception:
            missing.append(Path(str(p)))

    per_dir_budget = max(0.1, float(time_budget_s) / max(1, len(dirs)))
    total_counts: Dict[str, int] = {}
    any_trunc = False
    dir_infos: List[Tuple[Path, Dict[str, Any]]] = []
    for d in dirs:
        info = _scan_dir_counts(d, time_budget_s=per_dir_budget)
        dir_infos.append((d, info))
        any_trunc = any_trunc or bool(info["truncated"])
        for k, v in info["counts"].items():
            total_counts[k] = total_counts.get(k, 0) + v
        sub_txt = f"，{info['sub_dirs']} 个子文件夹" if info["sub_dirs"] else ""
        items.append(f"📁 {d}（{_fmt_counts(info['counts'], info['truncated'])}{sub_txt}）")
    for f in files:
        ext = f.suffix.lower()
        if ext in _DOC_EXTS:
            total_counts[ext] = total_counts.get(ext, 0) + 1
        items.append(f"📄 {f}")
    for m in missing:
        items.append(f"❓ {m}（路径不存在或无法访问）")

    if len(dirs) == 1 and not files and not missing:
        d, info = dir_infos[0]
        sub_txt = f"，{info['sub_dirs']} 个子文件夹" if info["sub_dirs"] else ""
        summary = f"文件夹「{d.name or d}」（含 {_fmt_counts(info['counts'], info['truncated'])}{sub_txt}）"
    elif len(files) == 1 and not dirs and not missing:
        summary = f"文件「{files[0].name}」"
    else:
        kinds: List[str] = []
        if dirs:
            kinds.append(f"文件夹 {len(dirs)} 个")
        if files:
            kinds.append(f"文件 {len(files)} 个")
        if missing:
            kinds.append(f"无效路径 {len(missing)} 个")
        total_n = len(dirs) + len(files) + len(missing)
        summary = f"{total_n} 项：" + "、".join(kinds)
        if total_counts:
            summary += f"（共 {_fmt_counts(total_counts, any_trunc)}）"
    return {
        "summary": summary,
        "items": items,
        "dir_count": len(dirs),
        "file_count": len(files),
        "missing_count": len(missing),
        "counts": total_counts,
    }


WM_DROPFILES = 0x0233
WM_COPYDATA = 0x004A
WM_COPYGLOBALDATA = 0x0049
MSGFLT_ALLOW = 1
GWLP_WNDPROC = -4

LRESULT = ctypes.c_ssize_t
if sys.platform == "win32":
    WNDPROC = ctypes.WINFUNCTYPE(
        LRESULT,
        wintypes.HWND,
        wintypes.UINT,
        wintypes.WPARAM,
        wintypes.LPARAM,
    )
else:
    WNDPROC = None


class WinFileDropManager:
    """Manages native Windows file/folder drag-and-drop across a Tkinter root window."""

    def __init__(
        self,
        root: tk.Tk,
        fallback_cb: Optional[Callable[[List[Path]], None]] = None,
    ):
        self.root = root
        self.fallback_cb = fallback_cb
        # Optional feedback hook `(resolved_paths, hit_widget)` fired after every dispatched drop
        self.on_dispatched: Optional[Callable[[List[Path], Optional[tk.Misc]], None]] = None
        self._targets: List[Tuple[tk.Misc, Callable[[List[Path]], None]]] = []
        self._drop_queue: "queue.SimpleQueue[Tuple[List[str], int, int]]" = queue.SimpleQueue()
        self._hwnd: Optional[int] = None
        self._old_wndproc: Optional[int] = None
        self._new_wndproc_ref = None
        self._hooked = False
        self._after_id: Optional[str] = None

        if sys.platform == "win32":
            self._init_win32_apis()

    def _init_win32_apis(self):
        self._user32 = ctypes.windll.user32
        self._shell32 = ctypes.windll.shell32

        self._user32.GetParent.argtypes = [wintypes.HWND]
        self._user32.GetParent.restype = wintypes.HWND

        if ctypes.sizeof(ctypes.c_void_p) == 8 and hasattr(self._user32, "SetWindowLongPtrW"):
            self._get_wnd_long_ptr = self._user32.GetWindowLongPtrW
            self._set_wnd_long_ptr = self._user32.SetWindowLongPtrW
        else:
            self._get_wnd_long_ptr = self._user32.GetWindowLongW
            self._set_wnd_long_ptr = self._user32.SetWindowLongW

        self._get_wnd_long_ptr.argtypes = [wintypes.HWND, ctypes.c_int]
        self._get_wnd_long_ptr.restype = ctypes.c_void_p
        self._set_wnd_long_ptr.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
        self._set_wnd_long_ptr.restype = ctypes.c_void_p

        self._user32.CallWindowProcW.argtypes = [
            ctypes.c_void_p,
            wintypes.HWND,
            wintypes.UINT,
            wintypes.WPARAM,
            wintypes.LPARAM,
        ]
        self._user32.CallWindowProcW.restype = LRESULT

        self._user32.DefWindowProcW.argtypes = [
            wintypes.HWND,
            wintypes.UINT,
            wintypes.WPARAM,
            wintypes.LPARAM,
        ]
        self._user32.DefWindowProcW.restype = LRESULT

        self._user32.ClientToScreen.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.POINT)]
        self._user32.ClientToScreen.restype = wintypes.BOOL

        self._shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
        self._shell32.DragAcceptFiles.restype = None

        self._shell32.DragQueryFileW.argtypes = [
            ctypes.c_void_p,
            wintypes.UINT,
            wintypes.LPWSTR,
            wintypes.UINT,
        ]
        self._shell32.DragQueryFileW.restype = wintypes.UINT

        self._shell32.DragQueryPoint.argtypes = [ctypes.c_void_p, ctypes.POINTER(wintypes.POINT)]
        self._shell32.DragQueryPoint.restype = wintypes.BOOL

        self._shell32.DragFinish.argtypes = [ctypes.c_void_p]
        self._shell32.DragFinish.restype = None

        self._change_msg_filter = getattr(self._user32, "ChangeWindowMessageFilterEx", None)
        if self._change_msg_filter is not None:
            self._change_msg_filter.argtypes = [
                wintypes.HWND,
                wintypes.UINT,
                wintypes.DWORD,
                ctypes.c_void_p,
            ]
            self._change_msg_filter.restype = wintypes.BOOL

    def register_target(self, widget: tk.Misc, callback: Callable[[List[Path]], None]):
        """Register a widget (and all its visual children) as a specific drop zone."""
        self._targets.append((widget, callback))

    def install(self) -> bool:
        """Install native file drop hook on the top-level window. Call before root.mainloop()."""
        if self._hooked:
            return True
        if sys.platform != "win32":
            if hasattr(self.root, "drop_target_register") and hasattr(self.root, "dnd_bind"):
                try:
                    self.root.drop_target_register("DND_Files")  # type: ignore[attr-defined]
                    self.root.dnd_bind("<<Drop>>", self._on_tkdnd_drop)  # type: ignore[attr-defined]
                    self._hooked = True
                    return True
                except Exception:
                    return False
            return False

        self.root.update_idletasks()
        child_hwnd = self.root.winfo_id()
        top_hwnd = self._user32.GetParent(child_hwnd) or child_hwnd
        if not top_hwnd:
            return False

        orig_ptr = self._get_wnd_long_ptr(top_hwnd, GWLP_WNDPROC)
        if not orig_ptr:
            return False

        if self._change_msg_filter is not None:
            for msg_id in (WM_DROPFILES, WM_COPYDATA, WM_COPYGLOBALDATA):
                try:
                    self._change_msg_filter(top_hwnd, msg_id, MSGFLT_ALLOW, None)
                except Exception:
                    pass

        self._hwnd = top_hwnd
        self._old_wndproc = orig_ptr

        # IMPORTANT: Never call any self.root.* (_tkinter) method inside _wnd_proc!
        # _tkinter releases the GIL in Tcl_DoOneEvent while holding its internal Tcl state;
        # calling back into _tkinter from a raw ctypes WNDPROC corrupts _tkinter's saved
        # PyThreadState (causing Fatal Python error: PyEval_RestoreThread -> 0xc0000409).
        def _wnd_proc(hwnd, msg, wparam, lparam):
            if msg == WM_DROPFILES:
                try:
                    self._enqueue_wm_dropfiles(hwnd, wparam)
                except Exception:
                    pass
                return 0
            old_p = self._old_wndproc
            if old_p:
                return self._user32.CallWindowProcW(old_p, hwnd, msg, wparam, lparam)
            return self._user32.DefWindowProcW(hwnd, msg, wparam, lparam)

        self._new_wndproc_ref = WNDPROC(_wnd_proc)
        proc_ptr = ctypes.cast(self._new_wndproc_ref, ctypes.c_void_p).value
        prev_ptr = self._set_wnd_long_ptr(top_hwnd, GWLP_WNDPROC, proc_ptr)
        if not prev_ptr:
            self._hwnd = None
            self._old_wndproc = None
            self._new_wndproc_ref = None
            return False

        self._old_wndproc = prev_ptr
        self._shell32.DragAcceptFiles(top_hwnd, True)
        self._hooked = True
        self._schedule_poll()
        return True

    def _schedule_poll(self):
        if not self._hooked:
            return
        try:
            if self.root.winfo_exists():
                self._after_id = self.root.after(60, self._poll_drop_queue)
        except Exception:
            pass

    def _poll_drop_queue(self):
        self._after_id = None
        if not self._hooked:
            return
        try:
            while not self._drop_queue.empty():
                paths, screen_x, screen_y = self._drop_queue.get_nowait()
                try:
                    self.dispatch_drop(paths, screen_x, screen_y)
                except Exception:
                    pass
        finally:
            self._schedule_poll()

    def unhook(self):
        """Restore original WndProc cleanly before window destruction."""
        if not self._hooked:
            return
        if sys.platform != "win32":
            self._hooked = False
            return
        self._hooked = False
        if self._after_id is not None:
            try:
                self.root.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        try:
            if self._hwnd:
                self._shell32.DragAcceptFiles(self._hwnd, False)
                if self._old_wndproc:
                    self._set_wnd_long_ptr(self._hwnd, GWLP_WNDPROC, self._old_wndproc)
        except Exception:
            pass
        finally:
            self._hwnd = None
            self._old_wndproc = None
            # Keep _new_wndproc_ref alive briefly in case an in-flight message unwinds

    def _enqueue_wm_dropfiles(self, hwnd: int, hdrop: int):
        pt = wintypes.POINT(0, 0)
        paths: List[str] = []
        try:
            self._shell32.DragQueryPoint(hdrop, ctypes.byref(pt))
            self._user32.ClientToScreen(hwnd, ctypes.byref(pt))

            count = self._shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
            for idx in range(count):
                char_len = self._shell32.DragQueryFileW(hdrop, idx, None, 0)
                if char_len <= 0:
                    continue
                buf = ctypes.create_unicode_buffer(char_len + 2)
                self._shell32.DragQueryFileW(hdrop, idx, buf, char_len + 2)
                if buf.value:
                    paths.append(buf.value)
        finally:
            self._shell32.DragFinish(hdrop)

        if paths:
            self._drop_queue.put((paths, int(pt.x), int(pt.y)))

    def _on_tkdnd_drop(self, event):
        try:
            raw_data = getattr(event, "data", "") or ""
            if not raw_data:
                return
            raw_paths = [str(x) for x in self.root.tk.splitlist(raw_data) if str(x).strip()]
            sx = int(getattr(event, "x_root", 0) or 0)
            sy = int(getattr(event, "y_root", 0) or 0)
            self.dispatch_drop(raw_paths, sx, sy)
        except Exception:
            pass

    def resolve_callback_for_widget(
        self, widget: Optional[tk.Misc]
    ) -> Optional[Callable[[List[Path]], None]]:
        """Find the most specific registered callback owning `widget` (walking up `.master`)."""
        if widget is None:
            return self.fallback_cb

        reg_map = {w: cb for w, cb in self._targets}
        cur: Optional[tk.Misc] = widget
        visited = set()
        while cur is not None and id(cur) not in visited:
            visited.add(id(cur))
            if cur in reg_map:
                return reg_map[cur]
            cur = getattr(cur, "master", None)
        return self.fallback_cb

    def dispatch_drop(self, raw_paths: List[str], screen_x: int, screen_y: int):
        resolved_paths = []
        seen = set()
        for rp in raw_paths:
            s = str(rp).strip().strip('"')
            if not s:
                continue
            p = Path(s)
            key = str(p).lower()
            if key not in seen:
                seen.add(key)
                resolved_paths.append(p)

        if not resolved_paths:
            return

        hit_widget = None
        try:
            hit_widget = self.root.winfo_containing(screen_x, screen_y)
        except Exception:
            hit_widget = None

        cb = self.resolve_callback_for_widget(hit_widget)
        if cb is not None:
            cb(resolved_paths)
        if callable(self.on_dispatched):
            try:
                self.on_dispatched(resolved_paths, hit_widget)
            except Exception:
                pass
