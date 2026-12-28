# -*- coding: utf-8 -*-
"""
Pure-stdlib Native macOS WKWebView Host for Multi-Language Document Workbench.
  - Zero third-party runtime dependencies (uses system `libobjc.dylib`, `AppKit`, `WebKit`,
    and `Foundation` via `ctypes`).
  - Zero temporary `.html` / `.js` / `.css` files extracted to disk (renders the complete
    Scheme A UI directly from memory via `WKWebView loadHTMLString:baseURL:`).
  - Zero open TCP/HTTP ports (communicates via `WKScriptMessageHandler` <->
    `evaluateJavaScript:`).
  - Extracts real local POSIX file AND folder paths from native macOS drag-and-drop
    via a lightweight `WKWebView` subclass (`draggingEntered:` / `performDragOperation:`).
  - Strictly enqueues all inbound events onto `queue.SimpleQueue` drained by Tkinter's
    normal event loop so modal dialogs/file pickers never nest inside WebKit callbacks.
"""
from __future__ import annotations

import ctypes
from ctypes import (
    CFUNCTYPE,
    POINTER,
    Structure,
    byref,
    c_bool,
    c_byte,
    c_char_p,
    c_double,
    c_int,
    c_long,
    c_uint,
    c_ulong,
    c_void_p,
)
import json
import platform
import queue
import sys
import time
import tkinter as tk
from typing import Any, Callable, Dict, List, Optional, Tuple

IS_MAC = sys.platform == "darwin"
_IS_X86_64 = platform.machine().lower() in ("x86_64", "amd64")

_MSG_HANDLER_NAME = "srtHost"
_MSG_HANDLER_CLASS_NAME = b"SRTScriptMessageHandler"
_WEBVIEW_CLASS_NAME = b"SRTWKWebView"

# AppKit / WebKit constants
_NS_VIEW_WIDTH_SIZABLE = 1 << 1
_NS_VIEW_HEIGHT_SIZABLE = 1 << 4
_NS_VIEW_AUTORESIZE_FILL = _NS_VIEW_WIDTH_SIZABLE | _NS_VIEW_HEIGHT_SIZABLE
_NS_DRAG_OPERATION_NONE = 0
_NS_DRAG_OPERATION_COPY = 1
_WK_USER_SCRIPT_AT_DOCUMENT_START = 0
_NS_EVENT_MOD_SHIFT = 1 << 17
_NS_EVENT_MOD_CONTROL = 1 << 18
_NS_EVENT_MOD_OPTION = 1 << 19
_NS_EVENT_MOD_COMMAND = 1 << 20

# JS shim injected before app.js so window.chrome.webview works identically to Windows WebView2
_WEBVIEW_SHIM_JS = """(function () {
  if (window.chrome && window.chrome.webview && window.chrome.webview.__isMacShim) return;
  const listeners = [];
  window.chrome = window.chrome || {};
  window.chrome.webview = {
    __isMacShim: true,
    postMessage(msg) {
      try {
        const h = window.webkit && window.webkit.messageHandlers && window.webkit.messageHandlers.srtHost;
        if (h && typeof h.postMessage === "function") {
          h.postMessage(JSON.stringify(msg == null ? {} : msg));
        }
      } catch (e) {}
    },
    postMessageWithAdditionalObjects(msg, _objs) {
      try {
        const h = window.webkit && window.webkit.messageHandlers && window.webkit.messageHandlers.srtHost;
        if (h && typeof h.postMessage === "function") {
          h.postMessage(JSON.stringify(msg == null ? {} : msg));
        }
      } catch (e) {}
    },
    addEventListener(type, fn) {
      if (type === "message" && typeof fn === "function") listeners.push(fn);
    },
    removeEventListener(type, fn) {
      const i = listeners.indexOf(fn);
      if (i >= 0) listeners.splice(i, 1);
    },
  };
})();"""


class NSPoint(Structure):
    _fields_ = [("x", c_double), ("y", c_double)]


class NSSize(Structure):
    _fields_ = [("width", c_double), ("height", c_double)]


class NSRect(Structure):
    _fields_ = [("origin", NSPoint), ("size", NSSize)]


class ObjCSuper(Structure):
    _fields_ = [("receiver", c_void_p), ("super_class", c_void_p)]


# Keep module-level references so GC never collects Objective-C IMP callbacks
_OBJC_IMPS: List[Any] = []
_HANDLERS_BY_PTR: Dict[int, "MacWebViewHost"] = {}
_WEBVIEWS_BY_PTR: Dict[int, "MacWebViewHost"] = {}
_OBJC_STATE: Dict[str, Any] = {}


def _load_objc_runtime() -> Optional[Dict[str, Any]]:
    if not IS_MAC:
        return None
    if _OBJC_STATE.get("ready"):
        return _OBJC_STATE
    if _OBJC_STATE.get("failed"):
        return None

    try:
        objc = ctypes.cdll.LoadLibrary("/usr/lib/libobjc.dylib")
        ctypes.cdll.LoadLibrary("/System/Library/Frameworks/Foundation.framework/Foundation")
        ctypes.cdll.LoadLibrary("/System/Library/Frameworks/AppKit.framework/AppKit")
        ctypes.cdll.LoadLibrary("/System/Library/Frameworks/WebKit.framework/WebKit")

        objc.objc_getClass.argtypes = [c_char_p]
        objc.objc_getClass.restype = c_void_p
        objc.sel_registerName.argtypes = [c_char_p]
        objc.sel_registerName.restype = c_void_p
        objc.objc_allocateClassPair.argtypes = [c_void_p, c_char_p, c_ulong]
        objc.objc_allocateClassPair.restype = c_void_p
        objc.objc_registerClassPair.argtypes = [c_void_p]
        objc.objc_registerClassPair.restype = None
        objc.class_addMethod.argtypes = [c_void_p, c_void_p, c_void_p, c_char_p]
        objc.class_addMethod.restype = c_bool
        objc.class_addProtocol.argtypes = [c_void_p, c_void_p]
        objc.class_addProtocol.restype = c_bool
        objc.objc_getProtocol.argtypes = [c_char_p]
        objc.objc_getProtocol.restype = c_void_p
        objc.object_getClass.argtypes = [c_void_p]
        objc.object_getClass.restype = c_void_p
        objc.class_getSuperclass.argtypes = [c_void_p]
        objc.class_getSuperclass.restype = c_void_p

        msg_send_addr = ctypes.cast(objc.objc_msgSend, c_void_p).value
        msg_super_addr = ctypes.cast(objc.objc_msgSendSuper, c_void_p).value
        msg_stret_addr = None
        if _IS_X86_64:
            msg_stret_addr = ctypes.cast(objc.objc_msgSend_stret, c_void_p).value

        # Ensure required classes exist
        for req in (
            b"NSApplication",
            b"NSObject",
            b"NSString",
            b"NSArray",
            b"NSDictionary",
            b"NSNumber",
            b"NSURL",
            b"WKWebView",
            b"WKWebViewConfiguration",
            b"WKUserContentController",
            b"WKUserScript",
        ):
            if not objc.objc_getClass(req):
                _OBJC_STATE["failed"] = True
                return None

        _OBJC_STATE.update({
            "ready": True,
            "objc": objc,
            "msg_send_addr": msg_send_addr,
            "msg_super_addr": msg_super_addr,
            "msg_stret_addr": msg_stret_addr,
            "sel_cache": {},
            "cls_cache": {},
        })
        _register_objc_subclasses(_OBJC_STATE)
        return _OBJC_STATE
    except Exception:
        _OBJC_STATE["failed"] = True
        return None


def _sel(st: Dict[str, Any], name: bytes) -> int:
    cache = st["sel_cache"]
    s = cache.get(name)
    if s is None:
        s = st["objc"].sel_registerName(name)
        cache[name] = s
    return s


def _cls(st: Dict[str, Any], name: bytes) -> int:
    cache = st["cls_cache"]
    c = cache.get(name)
    if c is None:
        c = st["objc"].objc_getClass(name)
        cache[name] = c
    return c


def _msg(st: Dict[str, Any], obj: int, sel_name: bytes, restype: Any, *args: Tuple[Any, Any]) -> Any:
    if not obj:
        return None
    argtypes = [c_void_p, c_void_p] + [t for t, _ in args]
    vals = [c_void_p(obj), c_void_p(_sel(st, sel_name))] + [v for _, v in args]
    fn_type = CFUNCTYPE(restype, *argtypes)
    fn = fn_type(st["msg_send_addr"])
    return fn(*vals)


def _msg_rect(st: Dict[str, Any], obj: int, sel_name: bytes) -> NSRect:
    if not obj:
        return NSRect(NSPoint(0.0, 0.0), NSSize(0.0, 0.0))
    sel_v = c_void_p(_sel(st, sel_name))
    if _IS_X86_64 and st.get("msg_stret_addr"):
        out = NSRect()
        fn_type = CFUNCTYPE(None, POINTER(NSRect), c_void_p, c_void_p)
        fn = fn_type(st["msg_stret_addr"])
        fn(byref(out), c_void_p(obj), sel_v)
        return out
    fn_type = CFUNCTYPE(NSRect, c_void_p, c_void_p)
    fn = fn_type(st["msg_send_addr"])
    return fn(c_void_p(obj), sel_v)


def _msg_super_bool(st: Dict[str, Any], obj: int, sel_name: bytes, arg_ptr: int) -> bool:
    objc = st["objc"]
    sup_cls = objc.class_getSuperclass(objc.object_getClass(c_void_p(obj)))
    sup = ObjCSuper(c_void_p(obj), c_void_p(sup_cls))
    fn_type = CFUNCTYPE(c_byte, POINTER(ObjCSuper), c_void_p, c_void_p)
    fn = fn_type(st["msg_super_addr"])
    return bool(fn(byref(sup), c_void_p(_sel(st, sel_name)), c_void_p(arg_ptr)))


def _ns_string(st: Dict[str, Any], py_str: str) -> int:
    encoded = (py_str or "").encode("utf-8")
    return _msg(
        st,
        _cls(st, b"NSString"),
        b"stringWithUTF8String:",
        c_void_p,
        (c_char_p, encoded),
    ) or 0


def _py_string(st: Dict[str, Any], ns_str: int) -> str:
    if not ns_str:
        return ""
    utf8 = _msg(st, ns_str, b"UTF8String", c_char_p)
    if not utf8:
        return ""
    return utf8.decode("utf-8", errors="replace")


def _extract_file_paths_from_dragging_info(st: Dict[str, Any], sender: int) -> List[str]:
    pb = _msg(st, sender, b"draggingPasteboard", c_void_p)
    if not pb:
        return []
    paths: List[str] = []
    seen = set()

    # 1. Preferred modern API: readObjectsForClasses:@[NSURL] options:@{NSPasteboardURLReadingFileURLsOnlyKey: @YES}
    try:
        nsurl_cls = _cls(st, b"NSURL")
        classes = _msg(st, _cls(st, b"NSArray"), b"arrayWithObject:", c_void_p, (c_void_p, c_void_p(nsurl_cls)))
        key = _ns_string(st, "NSPasteboardURLReadingFileURLsOnlyKey")
        yes_num = _msg(st, _cls(st, b"NSNumber"), b"numberWithBool:", c_void_p, (c_byte, 1))
        opts = _msg(
            st,
            _cls(st, b"NSDictionary"),
            b"dictionaryWithObject:forKey:",
            c_void_p,
            (c_void_p, c_void_p(yes_num)),
            (c_void_p, c_void_p(key)),
        )
        objs = _msg(
            st,
            pb,
            b"readObjectsForClasses:options:",
            c_void_p,
            (c_void_p, c_void_p(classes)),
            (c_void_p, c_void_p(opts)),
        )
        if objs:
            cnt = int(_msg(st, objs, b"count", c_ulong) or 0)
            for i in range(cnt):
                url = _msg(st, objs, b"objectAtIndex:", c_void_p, (c_ulong, i))
                if not url:
                    continue
                is_file = bool(_msg(st, url, b"isFileURL", c_byte))
                if not is_file:
                    continue
                p_ns = _msg(st, url, b"path", c_void_p)
                p_str = _py_string(st, p_ns)
                if p_str and p_str not in seen:
                    seen.add(p_str)
                    paths.append(p_str)
    except Exception:
        pass

    # 2. Fallback: NSFilenamesPboardType
    if not paths:
        try:
            pb_type = _ns_string(st, "NSFilenamesPboardType")
            arr = _msg(st, pb, b"propertyListForType:", c_void_p, (c_void_p, c_void_p(pb_type)))
            if arr:
                cnt = int(_msg(st, arr, b"count", c_ulong) or 0)
                for i in range(cnt):
                    item = _msg(st, arr, b"objectAtIndex:", c_void_p, (c_ulong, i))
                    p_str = _py_string(st, item)
                    if p_str and p_str not in seen:
                        seen.add(p_str)
                        paths.append(p_str)
        except Exception:
            pass

    return paths


def _drag_point_in_webview(st: Dict[str, Any], wv_ptr: int, sender: int) -> Tuple[float, float]:
    loc = _msg(st, sender, b"draggingLocation", NSPoint)
    pt = _msg(st, wv_ptr, b"convertPoint:fromView:", NSPoint, (NSPoint, loc), (c_void_p, c_void_p(0)))
    is_flipped = bool(_msg(st, wv_ptr, b"isFlipped", c_byte))
    if is_flipped:
        return float(pt.x), float(pt.y)
    bounds = _msg_rect(st, wv_ptr, b"bounds")
    return float(pt.x), float(bounds.size.height - pt.y)


def _register_objc_subclasses(st: Dict[str, Any]) -> None:
    objc = st["objc"]

    # ---- 1. SRTScriptMessageHandler <WKScriptMessageHandler> ----
    if not objc.objc_getClass(_MSG_HANDLER_CLASS_NAME):
        ns_obj = _cls(st, b"NSObject")
        h_cls = objc.objc_allocateClassPair(c_void_p(ns_obj), _MSG_HANDLER_CLASS_NAME, 0)
        proto = objc.objc_getProtocol(b"WKScriptMessageHandler")
        if proto:
            objc.class_addProtocol(c_void_p(h_cls), c_void_p(proto))

        def _did_receive_msg(self_ptr: int, _cmd: int, _ucc: int, msg_obj: int) -> None:
            host = _HANDLERS_BY_PTR.get(int(self_ptr or 0))
            if host is None or host._closed or not msg_obj:
                return
            try:
                body = _msg(st, msg_obj, b"body", c_void_p)
                raw = _py_string(st, body)
                host._on_raw_js_message(raw)
            except Exception:
                pass

        imp_type = CFUNCTYPE(None, c_void_p, c_void_p, c_void_p, c_void_p)
        imp = imp_type(_did_receive_msg)
        _OBJC_IMPS.append(imp)
        objc.class_addMethod(
            c_void_p(h_cls),
            c_void_p(_sel(st, b"userContentController:didReceiveScriptMessage:")),
            ctypes.cast(imp, c_void_p),
            b"v@:@@",
        )
        objc.objc_registerClassPair(c_void_p(h_cls))

    # ---- 2. SRTWKWebView : WKWebView (native drag-and-drop + Cmd+C/V/X/A/Z) ----
    if not objc.objc_getClass(_WEBVIEW_CLASS_NAME):
        wk_cls = _cls(st, b"WKWebView")
        sub_cls = objc.objc_allocateClassPair(c_void_p(wk_cls), _WEBVIEW_CLASS_NAME, 0)

        def _dragging_entered(self_ptr: int, _cmd: int, sender: int) -> int:
            host = _WEBVIEWS_BY_PTR.get(int(self_ptr or 0))
            if host is None or host._closed:
                return _NS_DRAG_OPERATION_NONE
            try:
                if _extract_file_paths_from_dragging_info(st, sender):
                    x, y = _drag_point_in_webview(st, self_ptr, sender)
                    host._notify_drag_hover(x, y)
                    return _NS_DRAG_OPERATION_COPY
            except Exception:
                pass
            return _NS_DRAG_OPERATION_NONE

        def _dragging_updated(self_ptr: int, _cmd: int, sender: int) -> int:
            host = _WEBVIEWS_BY_PTR.get(int(self_ptr or 0))
            if host is None or host._closed:
                return _NS_DRAG_OPERATION_NONE
            try:
                if _extract_file_paths_from_dragging_info(st, sender):
                    x, y = _drag_point_in_webview(st, self_ptr, sender)
                    host._notify_drag_hover(x, y)
                    return _NS_DRAG_OPERATION_COPY
            except Exception:
                pass
            return _NS_DRAG_OPERATION_NONE

        def _dragging_exited(self_ptr: int, _cmd: int, _sender: int) -> None:
            host = _WEBVIEWS_BY_PTR.get(int(self_ptr or 0))
            if host is None or host._closed:
                return
            try:
                host._clear_drag_hover()
            except Exception:
                pass

        def _perform_drag_op(self_ptr: int, _cmd: int, sender: int) -> int:
            host = _WEBVIEWS_BY_PTR.get(int(self_ptr or 0))
            if host is None or host._closed:
                return 0
            try:
                paths = _extract_file_paths_from_dragging_info(st, sender)
                if not paths:
                    host._clear_drag_hover()
                    return 0
                x, y = _drag_point_in_webview(st, self_ptr, sender)
                host._on_native_drop(paths, x, y)
                return 1
            except Exception:
                return 0

        def _perform_key_equiv(self_ptr: int, _cmd: int, event_ptr: int) -> int:
            host = _WEBVIEWS_BY_PTR.get(int(self_ptr or 0))
            if host is not None and not host._closed and event_ptr:
                try:
                    flags = int(_msg(st, event_ptr, b"modifierFlags", c_ulong) or 0)
                    has_cmd = bool(flags & _NS_EVENT_MOD_COMMAND)
                    has_ctrl = bool(flags & _NS_EVENT_MOD_CONTROL)
                    has_opt = bool(flags & _NS_EVENT_MOD_OPTION)
                    if has_cmd and not has_ctrl and not has_opt:
                        chars_ns = _msg(st, event_ptr, b"charactersIgnoringModifiers", c_void_p)
                        ch = _py_string(st, chars_ns).lower()
                        action_sel: Optional[bytes] = None
                        if ch == "c":
                            action_sel = b"copy:"
                        elif ch == "v":
                            action_sel = b"paste:"
                        elif ch == "x":
                            action_sel = b"cut:"
                        elif ch == "a":
                            action_sel = b"selectAll:"
                        elif ch == "z":
                            action_sel = b"redo:" if (flags & _NS_EVENT_MOD_SHIFT) else b"undo:"
                        if action_sel is not None:
                            ns_app = _msg(st, _cls(st, b"NSApplication"), b"sharedApplication", c_void_p)
                            if ns_app:
                                _msg(
                                    st,
                                    ns_app,
                                    b"sendAction:to:from:",
                                    c_byte,
                                    (c_void_p, c_void_p(_sel(st, action_sel))),
                                    (c_void_p, c_void_p(0)),
                                    (c_void_p, c_void_p(self_ptr)),
                                )
                                return 1
                except Exception:
                    pass
            return 1 if _msg_super_bool(st, self_ptr, b"performKeyEquivalent:", event_ptr) else 0

        imp_drag_u = CFUNCTYPE(c_ulong, c_void_p, c_void_p, c_void_p)
        imp_drag_v = CFUNCTYPE(None, c_void_p, c_void_p, c_void_p)
        imp_drag_b = CFUNCTYPE(c_byte, c_void_p, c_void_p, c_void_p)

        f_enter = imp_drag_u(_dragging_entered)
        f_upd = imp_drag_u(_dragging_updated)
        f_exit = imp_drag_v(_dragging_exited)
        f_perf = imp_drag_b(_perform_drag_op)
        f_key = imp_drag_b(_perform_key_equiv)
        _OBJC_IMPS.extend([f_enter, f_upd, f_exit, f_perf, f_key])

        objc.class_addMethod(c_void_p(sub_cls), c_void_p(_sel(st, b"draggingEntered:")), ctypes.cast(f_enter, c_void_p), b"Q@:@")
        objc.class_addMethod(c_void_p(sub_cls), c_void_p(_sel(st, b"draggingUpdated:")), ctypes.cast(f_upd, c_void_p), b"Q@:@")
        objc.class_addMethod(c_void_p(sub_cls), c_void_p(_sel(st, b"draggingExited:")), ctypes.cast(f_exit, c_void_p), b"v@:@")
        objc.class_addMethod(c_void_p(sub_cls), c_void_p(_sel(st, b"performDragOperation:")), ctypes.cast(f_perf, c_void_p), b"B@:@")
        objc.class_addMethod(c_void_p(sub_cls), c_void_p(_sel(st, b"performKeyEquivalent:")), ctypes.cast(f_key, c_void_p), b"B@:@")
        objc.objc_registerClassPair(c_void_p(sub_cls))


def is_macos_wkwebview_available() -> bool:
    if not IS_MAC:
        return False
    return _load_objc_runtime() is not None


class MacWebViewHost:
    """Embeds native macOS `WKWebView` inside Tk's `NSWindow` using pure-stdlib `ctypes`."""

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

        self._st: Optional[Dict[str, Any]] = None
        self._ns_window: int = 0
        self._content_view: int = 0
        self._ucc: int = 0
        self._config: int = 0
        self._msg_handler: int = 0
        self._webview: int = 0
        self._visible: bool = True
        self._closed: bool = False
        self._ready: bool = False
        self._outbound_queue: List[str] = []
        self._inbound_queue: "queue.SimpleQueue[Tuple[Any, ...]]" = queue.SimpleQueue()
        self._drain_after_id: Optional[str] = None
        self._pending_drops: Dict[int, List[str]] = {}
        self._drop_seq: int = 0
        self._pending_exec_cbs: Dict[int, Callable[[str], None]] = {}
        self._exec_seq: int = 0
        self._last_drag_hover_ts: float = 0.0

    @property
    def is_active(self) -> bool:
        return bool(self._webview and self._visible and not self._closed)

    def _find_tk_ns_window(self, st: Dict[str, Any]) -> int:
        ns_app = _msg(st, _cls(st, b"NSApplication"), b"sharedApplication", c_void_p)
        if not ns_app:
            return 0
        orig_title = ""
        try:
            orig_title = self.root.title() or ""
        except Exception:
            pass
        marker = f"__SRT_BIND_{id(self)}__"
        tagged_title = f"{orig_title} [{marker}]"
        matched_win = 0
        try:
            self.root.title(tagged_title)
            self.root.update_idletasks()
            self.root.update()
            wins = _msg(st, ns_app, b"windows", c_void_p)
            if wins:
                cnt = int(_msg(st, wins, b"count", c_ulong) or 0)
                for i in range(cnt):
                    w = _msg(st, wins, b"objectAtIndex:", c_void_p, (c_ulong, i))
                    if not w:
                        continue
                    t_ns = _msg(st, w, b"title", c_void_p)
                    t_str = _py_string(st, t_ns)
                    if marker in t_str:
                        matched_win = int(w)
                        break
        finally:
            try:
                self.root.title(orig_title)
                self.root.update_idletasks()
            except Exception:
                pass
        return matched_win

    def start(self) -> bool:
        if not IS_MAC or not self.html_content:
            return False
        st = _load_objc_runtime()
        if st is None:
            return False
        self._st = st

        try:
            ns_win = self._find_tk_ns_window(st)
            if not ns_win:
                if callable(self.on_failed):
                    self.on_failed("Unable to locate Tk NSWindow")
                return False
            content_view = int(_msg(st, ns_win, b"contentView", c_void_p) or 0)
            if not content_view:
                if callable(self.on_failed):
                    self.on_failed("Tk NSWindow has no contentView")
                return False

            self._ns_window = ns_win
            self._content_view = content_view

            # Create WKUserContentController + inject window.chrome.webview shim
            ucc = int(_msg(st, _msg(st, _cls(st, b"WKUserContentController"), b"alloc", c_void_p), b"init", c_void_p) or 0)
            shim_ns = _ns_string(st, _WEBVIEW_SHIM_JS)
            user_script = int(
                _msg(
                    st,
                    _msg(st, _cls(st, b"WKUserScript"), b"alloc", c_void_p),
                    b"initWithSource:injectionTime:forMainFrameOnly:",
                    c_void_p,
                    (c_void_p, c_void_p(shim_ns)),
                    (c_long, _WK_USER_SCRIPT_AT_DOCUMENT_START),
                    (c_byte, 1),
                )
                or 0
            )
            if user_script:
                _msg(st, ucc, b"addUserScript:", None, (c_void_p, c_void_p(user_script)))
                _msg(st, user_script, b"release", None)

            # Register script message handler
            h_cls = _cls(st, _MSG_HANDLER_CLASS_NAME)
            msg_handler = int(_msg(st, _msg(st, h_cls, b"alloc", c_void_p), b"init", c_void_p) or 0)
            _HANDLERS_BY_PTR[msg_handler] = self
            h_name_ns = _ns_string(st, _MSG_HANDLER_NAME)
            _msg(
                st,
                ucc,
                b"addScriptMessageHandler:name:",
                None,
                (c_void_p, c_void_p(msg_handler)),
                (c_void_p, c_void_p(h_name_ns)),
            )

            # Create WKWebViewConfiguration
            cfg = int(_msg(st, _msg(st, _cls(st, b"WKWebViewConfiguration"), b"alloc", c_void_p), b"init", c_void_p) or 0)
            _msg(st, cfg, b"setUserContentController:", None, (c_void_p, c_void_p(ucc)))

            # Create SRTWKWebView sized to contentView.bounds
            bounds = _msg_rect(st, content_view, b"bounds")
            if bounds.size.width < 100 or bounds.size.height < 100:
                bounds = NSRect(NSPoint(0.0, 0.0), NSSize(1200.0, 820.0))

            wv_cls = _cls(st, _WEBVIEW_CLASS_NAME)
            wv = int(
                _msg(
                    st,
                    _msg(st, wv_cls, b"alloc", c_void_p),
                    b"initWithFrame:configuration:",
                    c_void_p,
                    (NSRect, bounds),
                    (c_void_p, c_void_p(cfg)),
                )
                or 0
            )
            if not wv:
                raise RuntimeError("Failed to create WKWebView instance")

            _WEBVIEWS_BY_PTR[wv] = self
            _msg(st, wv, b"setAutoresizingMask:", None, (c_ulong, _NS_VIEW_AUTORESIZE_FILL))
            _msg(st, wv, b"setHidden:", None, (c_byte, 0 if self._visible else 1))

            # Register dragged types for real local file & folder POSIX paths
            t_file_url = _ns_string(st, "public.file-url")
            t_filenames = _ns_string(st, "NSFilenamesPboardType")
            drag_types = _msg(
                st,
                _cls(st, b"NSArray"),
                b"arrayWithObjects:count:",
                c_void_p,
                (POINTER(c_void_p), (c_void_p * 2)(c_void_p(t_file_url), c_void_p(t_filenames))),
                (c_ulong, 2),
            )
            _msg(st, wv, b"registerForDraggedTypes:", None, (c_void_p, c_void_p(drag_types)))

            # Attach WKWebView as top subview inside Tk's contentView
            _msg(st, content_view, b"addSubview:", None, (c_void_p, c_void_p(wv)))
            _msg(st, ns_win, b"makeFirstResponder:", c_byte, (c_void_p, c_void_p(wv)))

            # Load complete in-memory HTML (zero temp files, zero open ports)
            html_ns = _ns_string(st, self.html_content)
            _msg(st, wv, b"loadHTMLString:baseURL:", c_void_p, (c_void_p, c_void_p(html_ns)), (c_void_p, c_void_p(0)))

            self._ucc = ucc
            self._config = cfg
            self._msg_handler = msg_handler
            self._webview = wv

            self.root.bind("<Configure>", self._on_root_configure, add="+")
            self._schedule_inbound_drain()
            return True
        except Exception as ex:
            self.close()
            if callable(self.on_failed):
                self.on_failed(str(ex))
            return False

    def _eval_js_raw(self, script: str) -> None:
        if self._closed or not self._webview or self._st is None:
            return
        try:
            js_ns = _ns_string(self._st, script)
            _msg(
                self._st,
                self._webview,
                b"evaluateJavaScript:completionHandler:",
                None,
                (c_void_p, c_void_p(js_ns)),
                (c_void_p, c_void_p(0)),
            )
        except Exception:
            pass

    def _notify_drag_hover(self, x: float, y: float) -> None:
        now = time.monotonic()
        if now - self._last_drag_hover_ts < 0.05:
            return
        self._last_drag_hover_ts = now
        self._eval_js_raw(f"window.__macNativeDrag&&window.__macNativeDrag.hover({x:.1f},{y:.1f});")

    def _clear_drag_hover(self) -> None:
        self._eval_js_raw("window.__macNativeDrag&&window.__macNativeDrag.leave();")

    def _on_native_drop(self, paths: List[str], x: float, y: float) -> None:
        self._drop_seq += 1
        drop_id = self._drop_seq
        self._pending_drops[drop_id] = list(paths)
        from pathlib import Path as _P
        names_json = json.dumps([_P(p).name or p for p in paths], ensure_ascii=False)
        js = (
            "(function(){"
            "var r={zone:'fallback',label:''};"
            f"if(window.__macNativeDrag)r=window.__macNativeDrag.drop({x:.1f},{y:.1f},{names_json})||r;"
            "var h=window.webkit&&window.webkit.messageHandlers&&window.webkit.messageHandlers.srtHost;"
            f"if(h)h.postMessage(JSON.stringify({{type:'__mac_drop_resolved',drop_id:{drop_id},zone:r.zone||'fallback',label:r.label||''}}));"
            "})();"
        )
        self._eval_js_raw(js)

    def _on_raw_js_message(self, raw_json: str) -> None:
        if self._closed:
            return
        try:
            parsed = json.loads(raw_json) if raw_json else {}
        except Exception:
            parsed = {}
        if not isinstance(parsed, dict):
            parsed = {"value": parsed}

        mtype = parsed.get("type")
        if mtype == "__mac_drop_resolved":
            drop_id = int(parsed.get("drop_id") or 0)
            paths = self._pending_drops.pop(drop_id, [])
            if paths:
                zone = str(parsed.get("zone") or "")
                label = str(parsed.get("label") or "")
                self._inbound_queue.put(("msg", {"type": "file_drop", "zone": zone, "label": label}, paths))
            return
        if mtype == "__mac_exec_done":
            seq_id = int(parsed.get("seq_id") or 0)
            res_str = str(parsed.get("result") or "")
            self._inbound_queue.put(("exec_done", seq_id, res_str))
            return

        self._inbound_queue.put(("msg", parsed, []))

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
                if kind == "exec_done":
                    seq_id, res_str = item[1], item[2]
                    cb = self._pending_exec_cbs.pop(seq_id, None)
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

    def execute_script(self, script: str, on_done: Optional[Callable[[str], None]] = None) -> None:
        if self._closed or not self._webview:
            if callable(on_done):
                on_done("")
            return
        if not callable(on_done):
            self._eval_js_raw(script)
            return
        self._exec_seq += 1
        seq_id = self._exec_seq
        self._pending_exec_cbs[seq_id] = on_done
        wrapped = (
            "(function(){var __r='';try{__r=String(eval("
            + json.dumps(script, ensure_ascii=False)
            + ")||'');}catch(e){__r='';}"
            "var h=window.webkit&&window.webkit.messageHandlers&&window.webkit.messageHandlers.srtHost;"
            f"if(h)h.postMessage(JSON.stringify({{type:'__mac_exec_done',seq_id:{seq_id},result:__r}}));"
            "})();"
        )
        self._eval_js_raw(wrapped)

    def _post_raw_json(self, raw_json: str) -> None:
        if self._closed or not self._webview:
            return
        safe_json = raw_json.replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
        js = f"window.__receiveHostMessage && window.__receiveHostMessage({safe_json});"
        self._eval_js_raw(js)

    def send_json(self, payload: Dict[str, Any]) -> None:
        if self._closed:
            return
        raw = json.dumps(payload, ensure_ascii=False)
        if not self._ready or not self._webview:
            self._outbound_queue.append(raw)
            if len(self._outbound_queue) > 600:
                self._outbound_queue = self._outbound_queue[-600:]
            return
        self._post_raw_json(raw)

    def sync_bounds(self) -> None:
        if self._closed or not self._webview or not self._content_view or self._st is None:
            return
        try:
            bounds = _msg_rect(self._st, self._content_view, b"bounds")
            if bounds.size.width > 10 and bounds.size.height > 10:
                _msg(self._st, self._webview, b"setFrame:", None, (NSRect, bounds))
        except Exception:
            pass

    def _on_root_configure(self, _event=None) -> None:
        if self._webview and self._visible and not self._closed:
            self.sync_bounds()

    def set_visible(self, visible: bool) -> None:
        self._visible = bool(visible)
        if callable(self.on_visibility_changed):
            try:
                self.on_visibility_changed(self._visible)
            except Exception:
                pass
        if self._closed or not self._webview or self._st is None:
            return
        try:
            _msg(self._st, self._webview, b"setHidden:", None, (c_byte, 0 if self._visible else 1))
            if self._visible:
                self.sync_bounds()
                if self._ns_window:
                    _msg(self._st, self._ns_window, b"makeFirstResponder:", c_byte, (c_void_p, c_void_p(self._webview)))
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
        st = self._st
        try:
            if self._ucc and st is not None:
                h_name_ns = _ns_string(st, _MSG_HANDLER_NAME)
                _msg(st, self._ucc, b"removeScriptMessageHandlerForName:", None, (c_void_p, c_void_p(h_name_ns)))
            if self._webview and st is not None:
                _WEBVIEWS_BY_PTR.pop(self._webview, None)
                _msg(st, self._webview, b"stopLoading", None)
                _msg(st, self._webview, b"removeFromSuperview", None)
                _msg(st, self._webview, b"release", None)
                self._webview = 0
            if self._msg_handler and st is not None:
                _HANDLERS_BY_PTR.pop(self._msg_handler, None)
                _msg(st, self._msg_handler, b"release", None)
                self._msg_handler = 0
            if self._config and st is not None:
                _msg(st, self._config, b"release", None)
                self._config = 0
            if self._ucc and st is not None:
                _msg(st, self._ucc, b"release", None)
                self._ucc = 0
        except Exception:
            pass
        self._pending_drops.clear()
        self._pending_exec_cbs.clear()
