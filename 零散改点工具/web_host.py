# -*- coding: utf-8 -*-
"""
Pure-stdlib Native Desktop WebView2 (Windows) Host for Multi-Language Document Workbench.
  - Zero bundled third-party DLLs (loads Windows 10/11 built-in Microsoft-signed
    `EmbeddedBrowserWebView.dll` directly from the system EdgeWebView runtime directory).
  - Zero temporary `.html` / `.js` / `.css` files extracted to `%TEMP%` (renders the complete
    Scheme A UI directly from memory via `ICoreWebView2::NavigateToString`).
  - Zero open TCP/HTTP ports (communicates via in-memory `PostWebMessageAsJson` <->
    `window.chrome.webview.postMessage[WithAdditionalObjects]`).
  - Extracts real local file AND folder paths from HTML5 drag-and-drop via `ICoreWebView2File::get_Path`.
  - Strictly enqueues all COM callback events into a lock-free `queue.SimpleQueue` drained by Tkinter's
    normal event loop.
"""
from __future__ import annotations

import ctypes
from ctypes import (
    POINTER,
    Structure,
    byref,
    c_bool,
    c_int,
    c_long,
    c_longlong,
    c_ubyte,
    c_uint,
    c_ulong,
    c_ushort,
    c_void_p,
    c_wchar_p,
)
import json
import os
from pathlib import Path
import platform
import queue
import shutil
import sys
import tkinter as tk
from typing import Any, Callable, Dict, List, Optional, Tuple
import uuid

from security_utils import get_user_app_data_dir, is_pid_alive

IS_WIN = sys.platform == "win32"
WEBVIEW2_CLIENT_GUID = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
WEBVIEW2_UDF_DIRNAME = "webview2_data"
_ISOLATED_UDF_PREFIX = "inst_"


def get_shared_webview2_udf_dir() -> Path:
    """Shared WebView2 user-data folder (concurrent workbench windows normally share one browser process)."""
    d = get_user_app_data_dir() / WEBVIEW2_UDF_DIRNAME
    d.mkdir(parents=True, exist_ok=True)
    return d


def prune_stale_isolated_udf_dirs(base: Optional[Path] = None) -> int:
    """Remove `webview2_data/inst_<pid>` folders whose owning workbench process has already exited."""
    root = Path(base) if base is not None else get_shared_webview2_udf_dir()
    removed = 0
    try:
        children = list(root.iterdir())
    except OSError:
        return 0
    for child in children:
        name = child.name
        if not name.startswith(_ISOLATED_UDF_PREFIX) or not child.is_dir() or child.is_symlink():
            continue
        try:
            owner = int(name[len(_ISOLATED_UDF_PREFIX):])
        except ValueError:
            continue
        if owner == os.getpid() or is_pid_alive(owner):
            continue
        shutil.rmtree(child, ignore_errors=True)
        if not child.exists():
            removed += 1
    return removed


def resolve_webview2_udf_dir(isolated: bool = False) -> Path:
    """
    Return the WebView2 user-data folder for this process.
      - default: the shared `webview2_data` folder (safe for several concurrent workbench windows);
      - `isolated=True`: a private `webview2_data/inst_<pid>` folder, used automatically as a fallback when
        the shared folder cannot be opened (e.g. locked by a crashed/incompatible browser process).
    Stale `inst_<pid>` folders of exited processes are cleaned up on every call.
    """
    base = get_shared_webview2_udf_dir()
    try:
        prune_stale_isolated_udf_dirs(base)
    except Exception:
        pass
    if not isolated:
        return base
    inst = base / f"{_ISOLATED_UDF_PREFIX}{os.getpid()}"
    inst.mkdir(parents=True, exist_ok=True)
    return inst

if IS_WIN:
    from ctypes import wintypes
    import winreg

    HRESULT = c_long
    WINFUNCTYPE = ctypes.WINFUNCTYPE

    class GUID(Structure):
        _fields_ = [
            ("Data1", c_ulong),
            ("Data2", c_ushort),
            ("Data3", c_ushort),
            ("Data4", c_ubyte * 8),
        ]

        @classmethod
        def from_str(cls, s: str) -> "GUID":
            u = uuid.UUID(s)
            return cls(u.time_low, u.time_mid, u.time_hi_version, (c_ubyte * 8)(*u.bytes[8:]))

    class EventRegistrationToken(Structure):
        _fields_ = [("value", c_longlong)]

    class COREWEBVIEW2_COLOR(Structure):
        _fields_ = [("A", c_ubyte), ("R", c_ubyte), ("G", c_ubyte), ("B", c_ubyte)]

    IID_ICoreWebView2Controller2 = GUID.from_str("C979903E-D4CA-4228-92EB-47EE3FA96EAB")
    IID_EventArgs2 = GUID.from_str("06FC7AB7-C90C-4297-9389-33CA01CF6D5E")
    IID_CoreWebView2File = GUID.from_str("F2C19559-6BC1-4583-A757-90021BE9AFEC")

    _QIProto = WINFUNCTYPE(HRESULT, c_void_p, POINTER(GUID), POINTER(c_void_p))
    _AddRefProto = WINFUNCTYPE(c_ulong, c_void_p)
    _RelProto = WINFUNCTYPE(c_ulong, c_void_p)
    _EnvDoneProto = WINFUNCTYPE(HRESULT, c_void_p, HRESULT, c_void_p)
    _TwoPtrProto = WINFUNCTYPE(HRESULT, c_void_p, c_void_p, c_void_p)
    _ExecScriptDoneProto = WINFUNCTYPE(HRESULT, c_void_p, HRESULT, c_wchar_p)

    class _ComHandler:
        """Prevent GC of ctypes function pointers & COM vtables while WebView2 is alive."""

        def __init__(self, invoke_proto, py_fn):
            self._ref = 1
            self._py_fn = py_fn

            def _qi(this, _riid, ppv):
                if not ppv:
                    return -2147467261  # E_POINTER
                ppv[0] = this
                self._ref += 1
                return 0

            def _add(this):
                self._ref += 1
                return self._ref

            def _rel(this):
                self._ref = max(0, self._ref - 1)
                return self._ref

            def _inv(this, a, b):
                try:
                    return int(self._py_fn(a, b) or 0)
                except Exception:
                    return 0

            self._c_qi = _QIProto(_qi)
            self._c_add = _AddRefProto(_add)
            self._c_rel = _RelProto(_rel)
            self._c_inv = invoke_proto(_inv)
            self._vtbl = (c_void_p * 4)(
                ctypes.cast(self._c_qi, c_void_p),
                ctypes.cast(self._c_add, c_void_p),
                ctypes.cast(self._c_rel, c_void_p),
                ctypes.cast(self._c_inv, c_void_p),
            )
            self._lp = ctypes.pointer(self._vtbl)
            self.ptr = ctypes.cast(ctypes.pointer(self._lp), c_void_p)

    def _vtbl_call(obj_ptr: int, index: int, restype, *argtypes_and_args):
        argtypes = [c_void_p] + [a[0] for a in argtypes_and_args]
        args = [obj_ptr] + [a[1] for a in argtypes_and_args]
        vtbl_ptr = ctypes.cast(obj_ptr, POINTER(POINTER(c_void_p))).contents
        return WINFUNCTYPE(restype, *argtypes)(vtbl_ptr[index])(*args)


def _process_eb_arch() -> str:
    mach = (platform.machine() or "").strip().lower()
    if mach in ("arm64", "aarch64"):
        return "arm64"
    return "x64" if ctypes.sizeof(c_void_p) == 8 else "x86"


def _parse_ver_tuple(ver_name: str) -> Tuple[int, ...]:
    parts = [int(x) for x in ver_name.split(".") if x.isdigit()]
    return tuple(parts) if len(parts) >= 2 else ()


def find_system_webview2_core_dll() -> Optional[Path]:
    """
    Locate Microsoft's system-installed `EmbeddedBrowserWebView.dll` directly in Windows's
    EdgeWebView runtime folders (zero bundled third-party DLLs unpacked to `%TEMP%`).
    """
    if not IS_WIN:
        return None
    arch = _process_eb_arch()
    app_roots: List[Path] = []

    # 1. Check official EdgeUpdate Registry keys (Per-Machine & Per-User)
    reg_targets = [
        (winreg.HKEY_LOCAL_MACHINE, rf"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{WEBVIEW2_CLIENT_GUID}"),
        (winreg.HKEY_LOCAL_MACHINE, rf"SOFTWARE\Microsoft\EdgeUpdate\Clients\{WEBVIEW2_CLIENT_GUID}"),
        (winreg.HKEY_CURRENT_USER, rf"Software\Microsoft\EdgeUpdate\Clients\{WEBVIEW2_CLIENT_GUID}"),
    ]
    for hive, subkey in reg_targets:
        try:
            with winreg.OpenKey(hive, subkey) as k:
                loc, _ = winreg.QueryValueEx(k, "location")
                pv, _ = winreg.QueryValueEx(k, "pv")
                if loc and pv and str(pv) != "0.0.0.0":
                    cand = Path(str(loc)) / str(pv) / "EBWebView" / arch / "EmbeddedBrowserWebView.dll"
                    if cand.is_file():
                        return cand
                if loc:
                    p_loc = Path(str(loc))
                    if p_loc.is_dir() and p_loc not in app_roots:
                        app_roots.append(p_loc)
        except OSError:
            pass

    # 2. Check standard Evergreen WebView2 installation directories
    for env_key, default_base in (
        ("ProgramFiles(x86)", r"C:\Program Files (x86)"),
        ("ProgramFiles", r"C:\Program Files"),
        ("LOCALAPPDATA", ""),
    ):
        base = os.environ.get(env_key, default_base)
        if base:
            ap = Path(base) / "Microsoft" / "EdgeWebView" / "Application"
            if ap.is_dir() and ap not in app_roots:
                app_roots.append(ap)

    versioned: List[Tuple[Tuple[int, ...], Path]] = []
    for root_dir in app_roots:
        try:
            for child in root_dir.iterdir():
                if not child.is_dir():
                    continue
                vt = _parse_ver_tuple(child.name)
                if not vt:
                    continue
                dll_p = child / "EBWebView" / arch / "EmbeddedBrowserWebView.dll"
                if dll_p.is_file():
                    versioned.append((vt, dll_p))
        except OSError:
            pass

    if not versioned:
        return None
    versioned.sort(key=lambda item: item[0], reverse=True)
    return versioned[0][1]


def is_webview2_runtime_installed() -> bool:
    return find_system_webview2_core_dll() is not None


class DesktopWebViewHost:
    """Embeds Edge WebView2 seamlessly over `root` using pure in-memory HTML & system runtime DLL."""

    def __init__(
        self,
        root: tk.Tk,
        html_content: str,
        on_message: Callable[[Dict[str, Any], List[str]], None],
        on_ready: Optional[Callable[[], None]] = None,
        on_failed: Optional[Callable[[str], None]] = None,
        on_visibility_changed: Optional[Callable[[bool], None]] = None,
    ):
        self.root = root
        self.html_content = html_content
        self.on_message = on_message
        self.on_ready = on_ready
        self.on_failed = on_failed
        self.on_visibility_changed = on_visibility_changed

        self._dll = None
        self._hwnd: int = 0
        self._cached_w: int = 1200
        self._cached_h: int = 850
        self._env_ptr: int = 0
        self._ctrl_ptr: int = 0
        self._wv_ptr: int = 0
        self._visible: bool = True
        self._closed: bool = False
        self._ready: bool = False
        self._outbound_queue: List[str] = []
        self._inbound_queue: "queue.SimpleQueue[Tuple[Any, ...]]" = queue.SimpleQueue()
        self._drain_after_id: Optional[str] = None
        self._handlers: List[Any] = []
        self._pending_exec_handlers: Dict[int, Any] = {}
        self._exec_seq: int = 0
        self._create_env_fn: Any = None
        self._udf_isolated: bool = os.environ.get("SRT_WEBVIEW2_ISOLATED_UDF", "").strip() == "1"
        self.udf_dir: Optional[Path] = None

    @property
    def is_active(self) -> bool:
        return bool(self._ctrl_ptr and self._wv_ptr and self._visible and not self._closed)

    def start(self) -> bool:
        if not IS_WIN or not self.html_content:
            return False
        sys_dll_path = find_system_webview2_core_dll()
        if sys_dll_path is None:
            return False

        try:
            # Ensure Apartment-Threaded COM is initialized on the UI thread
            ctypes.windll.ole32.CoInitializeEx(None, 2)
            self.root.update_idletasks()
            self._cached_w = max(800, int(self.root.winfo_width() or 1200))
            self._cached_h = max(600, int(self.root.winfo_height() or 850))
            self._hwnd = int(self.root.winfo_id())
            if not self._hwnd:
                return False

            self._dll = ctypes.WinDLL(str(sys_dll_path))
            create_env_internal = self._dll.CreateWebViewEnvironmentWithOptionsInternal
            create_env_internal.argtypes = [c_bool, c_int, c_wchar_p, c_void_p, c_void_p]
            create_env_internal.restype = HRESULT
            self._create_env_fn = create_env_internal

            if not self._create_environment():
                if self._udf_isolated:
                    return False
                # Shared user-data folder unusable (e.g. held by an incompatible process) -> private per-PID folder
                self._udf_isolated = True
                if not self._create_environment():
                    return False

            self.root.bind("<Configure>", self._on_root_configure, add="+")
            self._schedule_inbound_drain()
            return True
        except Exception as ex:
            if callable(self.on_failed):
                self.on_failed(str(ex))
            return False

    def _create_environment(self) -> bool:
        """Kick off async WebView2 environment creation in the current (shared or isolated) user-data folder."""
        if self._create_env_fn is None:
            return False
        udf_dir = resolve_webview2_udf_dir(isolated=self._udf_isolated)
        self.udf_dir = udf_dir
        env_cb = _ComHandler(_EnvDoneProto, self._on_env_created)
        self._handlers.append(env_cb)
        hr = self._create_env_fn(True, 0, str(udf_dir), None, env_cb.ptr)
        return hr == 0

    def _schedule_inbound_drain(self) -> None:
        if self._closed:
            return
        try:
            if self.root.winfo_exists():
                self._drain_after_id = self.root.after(25, self._drain_inbound_queue)
        except Exception:
            pass

    def _drain_inbound_queue(self) -> None:
        self._drain_after_id = None
        if self._closed:
            return
        try:
            while not self._inbound_queue.empty():
                item = self._inbound_queue.get_nowait()
                kind = item[0]
                if kind == "retry_isolated":
                    if self._closed:
                        continue
                    self._udf_isolated = True
                    try:
                        ok_retry = self._create_environment()
                    except Exception as ex_retry:
                        ok_retry = False
                        item = ("failed", str(ex_retry))
                    if not ok_retry and callable(self.on_failed):
                        self.on_failed(str(item[1]) if len(item) > 1 else "WebView2 isolated UDF retry failed")
                elif kind == "failed":
                    if callable(self.on_failed):
                        self.on_failed(str(item[1]))
                elif kind == "exec_done":
                    seq_id, cb, res_str = item[1], item[2], item[3]
                    self._pending_exec_handlers.pop(seq_id, None)
                    if callable(cb):
                        cb(res_str)
                elif kind == "msg":
                    parsed, dropped_paths = item[1], item[2]
                    if isinstance(parsed, dict) and parsed.get("type") == "ui_ready" and not self._ready:
                        self._ready = True
                        if self._visible and callable(self.on_visibility_changed):
                            self.on_visibility_changed(True)
                        self.sync_bounds()
                        while self._outbound_queue:
                            self._post_raw_json(self._outbound_queue.pop(0))
                        if callable(self.on_ready):
                            self.on_ready()
                    self.on_message(parsed, dropped_paths)
        except Exception:
            pass
        finally:
            self._schedule_inbound_drain()

    def _get_client_rect_pure_win32(self) -> "wintypes.RECT":
        rc = wintypes.RECT(0, 0, self._cached_w, self._cached_h)
        if self._hwnd:
            ctypes.windll.user32.GetClientRect(wintypes.HWND(self._hwnd), byref(rc))
        if rc.right <= 10 or rc.bottom <= 10:
            rc.right = self._cached_w
            rc.bottom = self._cached_h
        return rc

    def _on_env_created(self, err: int, env_ptr: int) -> int:
        if not self._closed and (err != 0 or not env_ptr) and not self._udf_isolated:
            # Shared folder rejected by the runtime (another process with incompatible options/locks):
            # retry once on the UI thread with a private `webview2_data/inst_<pid>` folder.
            self._inbound_queue.put(("retry_isolated", f"WebView2 Environment init failed: {hex(err & 0xFFFFFFFF)}"))
            return 0
        if self._closed or err != 0 or not env_ptr:
            self._inbound_queue.put(("failed", f"WebView2 Environment init failed: {hex(err & 0xFFFFFFFF)}"))
            return 0
        _vtbl_call(env_ptr, 1, c_ulong)
        self._env_ptr = env_ptr

        ctrl_cb = _ComHandler(_EnvDoneProto, self._on_ctrl_created)
        self._handlers.append(ctrl_cb)
        hr = _vtbl_call(env_ptr, 3, HRESULT, (c_void_p, c_void_p(self._hwnd)), (c_void_p, ctrl_cb.ptr))
        if hr != 0:
            self._inbound_queue.put(("failed", f"CreateCoreWebView2Controller failed: {hex(hr & 0xFFFFFFFF)}"))
        return 0

    def _on_ctrl_created(self, err: int, ctrl_ptr: int) -> int:
        if self._closed or err != 0 or not ctrl_ptr:
            self._inbound_queue.put(("failed", f"WebView2 Controller creation failed: {hex(err & 0xFFFFFFFF)}"))
            return 0

        _vtbl_call(ctrl_ptr, 1, c_ulong)
        self._ctrl_ptr = ctrl_ptr

        c2 = c_void_p()
        if _vtbl_call(ctrl_ptr, 0, HRESULT, (POINTER(GUID), byref(IID_ICoreWebView2Controller2)), (POINTER(c_void_p), byref(c2))) == 0 and c2.value:
            bg_col = COREWEBVIEW2_COLOR(255, 243, 245, 242)
            try:
                _vtbl_call(c2.value, 27, HRESULT, (COREWEBVIEW2_COLOR, bg_col))
            except Exception:
                pass
            _vtbl_call(c2.value, 2, c_ulong)

        rc = self._get_client_rect_pure_win32()
        _vtbl_call(ctrl_ptr, 6, HRESULT, (wintypes.RECT, rc))
        _vtbl_call(ctrl_ptr, 4, HRESULT, (c_int, 1 if self._visible else 0))

        wv = c_void_p()
        hr_wv = _vtbl_call(ctrl_ptr, 25, HRESULT, (POINTER(c_void_p), byref(wv)))
        if hr_wv != 0 or not wv.value:
            self._inbound_queue.put(("failed", "get_CoreWebView2 failed"))
            return 0
        _vtbl_call(wv.value, 1, c_ulong)
        self._wv_ptr = wv.value

        st = c_void_p()
        if _vtbl_call(wv.value, 3, HRESULT, (POINTER(c_void_p), byref(st))) == 0 and st.value:
            _vtbl_call(st.value, 16, HRESULT, (c_int, 0))  # IsStatusBarEnabled = False
            _vtbl_call(st.value, 2, c_ulong)

        msg_cb = _ComHandler(_TwoPtrProto, self._on_web_message)
        self._handlers.append(msg_cb)
        tok = EventRegistrationToken()
        _vtbl_call(wv.value, 34, HRESULT, (c_void_p, msg_cb.ptr), (POINTER(EventRegistrationToken), byref(tok)))

        # NavigateToString (index 6): 100% pure in-memory HTML, zero `%TEMP%` .html/.js file access!
        _vtbl_call(wv.value, 6, HRESULT, (c_wchar_p, self.html_content))
        return 0

    def _on_web_message(self, _sender: int, args_ptr: int) -> int:
        if self._closed or not args_ptr:
            return 0
        ole32 = ctypes.windll.ole32
        msg_p = c_void_p()
        raw_json = ""
        if _vtbl_call(args_ptr, 4, HRESULT, (POINTER(c_void_p), byref(msg_p))) == 0 and msg_p.value:
            raw_json = ctypes.wstring_at(msg_p.value)
            ole32.CoTaskMemFree(msg_p)

        dropped_paths: List[str] = []
        a2 = c_void_p()
        if _vtbl_call(args_ptr, 0, HRESULT, (POINTER(GUID), byref(IID_EventArgs2)), (POINTER(c_void_p), byref(a2))) == 0 and a2.value:
            coll = c_void_p()
            if _vtbl_call(a2.value, 6, HRESULT, (POINTER(c_void_p), byref(coll))) == 0 and coll.value:
                cnt = c_uint(0)
                _vtbl_call(coll.value, 3, HRESULT, (POINTER(c_uint), byref(cnt)))
                for idx in range(int(cnt.value)):
                    item = c_void_p()
                    if _vtbl_call(coll.value, 4, HRESULT, (c_uint, idx), (POINTER(c_void_p), byref(item))) == 0 and item.value:
                        f_obj = c_void_p()
                        if _vtbl_call(item.value, 0, HRESULT, (POINTER(GUID), byref(IID_CoreWebView2File)), (POINTER(c_void_p), byref(f_obj))) == 0 and f_obj.value:
                            p_ptr = c_void_p()
                            if _vtbl_call(f_obj.value, 3, HRESULT, (POINTER(c_void_p), byref(p_ptr))) == 0 and p_ptr.value:
                                fp_str = ctypes.wstring_at(p_ptr.value)
                                ole32.CoTaskMemFree(p_ptr)
                                if fp_str:
                                    dropped_paths.append(fp_str)
                            _vtbl_call(f_obj.value, 2, c_ulong)
                        _vtbl_call(item.value, 2, c_ulong)
                _vtbl_call(coll.value, 2, c_ulong)
            _vtbl_call(a2.value, 2, c_ulong)

        try:
            parsed = json.loads(raw_json) if raw_json else {}
        except Exception:
            parsed = {}
        if not isinstance(parsed, dict):
            parsed = {"value": parsed}

        self._inbound_queue.put(("msg", parsed, dropped_paths))
        return 0

    def execute_script(self, script: str, on_done: Optional[Callable[[str], None]] = None) -> None:
        if not IS_WIN or self._closed or not self._wv_ptr:
            if callable(on_done):
                on_done("")
            return
        self._exec_seq += 1
        seq_id = self._exec_seq

        def _done_cb(_err: int, json_res: Optional[str]) -> int:
            self._inbound_queue.put(("exec_done", seq_id, on_done, str(json_res or "")))
            return 0

        h = _ComHandler(_ExecScriptDoneProto, _done_cb)
        self._pending_exec_handlers[seq_id] = h
        _vtbl_call(self._wv_ptr, 29, HRESULT, (c_wchar_p, script), (c_void_p, h.ptr))

    def _post_raw_json(self, raw_json: str) -> None:
        if self._closed or not self._wv_ptr:
            return
        try:
            _vtbl_call(self._wv_ptr, 32, HRESULT, (c_wchar_p, raw_json))
        except Exception:
            pass

    def send_json(self, payload: Dict[str, Any]) -> None:
        if self._closed:
            return
        raw = json.dumps(payload, ensure_ascii=False)
        if not self._ready or not self._wv_ptr:
            self._outbound_queue.append(raw)
            if len(self._outbound_queue) > 600:
                self._outbound_queue = self._outbound_queue[-600:]
            return
        self._post_raw_json(raw)

    def sync_bounds(self) -> None:
        if self._closed or not self._ctrl_ptr:
            return
        try:
            rc = self._get_client_rect_pure_win32()
            _vtbl_call(self._ctrl_ptr, 6, HRESULT, (wintypes.RECT, rc))
            _vtbl_call(self._ctrl_ptr, 23, HRESULT)
        except Exception:
            pass

    def _on_root_configure(self, _event=None) -> None:
        try:
            w = int(self.root.winfo_width())
            h = int(self.root.winfo_height())
            if w > 50 and h > 50:
                self._cached_w = w
                self._cached_h = h
        except Exception:
            pass
        if self._ctrl_ptr and self._visible and not self._closed:
            self.sync_bounds()

    def set_visible(self, visible: bool) -> None:
        self._visible = bool(visible)
        if callable(self.on_visibility_changed):
            try:
                self.on_visibility_changed(self._visible)
            except Exception:
                pass
        if self._closed or not self._ctrl_ptr:
            return
        try:
            _vtbl_call(self._ctrl_ptr, 4, HRESULT, (c_int, 1 if self._visible else 0))
            if self._visible:
                self.sync_bounds()
                child = ctypes.windll.user32.GetWindow(wintypes.HWND(self._hwnd), 5)
                if child:
                    ctypes.windll.user32.SetWindowPos(
                        wintypes.HWND(child), wintypes.HWND(0), 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0040
                    )
        except Exception:
            pass

    def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        if self._drain_after_id is not None:
            try:
                self.root.after_cancel(self._drain_after_id)
            except Exception:
                pass
            self._drain_after_id = None
        try:
            if self._ctrl_ptr:
                _vtbl_call(self._ctrl_ptr, 24, HRESULT)
                _vtbl_call(self._ctrl_ptr, 2, c_ulong)
                self._ctrl_ptr = 0
            if self._wv_ptr:
                _vtbl_call(self._wv_ptr, 2, c_ulong)
                self._wv_ptr = 0
            if self._env_ptr:
                _vtbl_call(self._env_ptr, 2, c_ulong)
                self._env_ptr = 0
        except Exception:
            pass
        self._pending_exec_handlers.clear()
        self._handlers.clear()
