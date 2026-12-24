import base64
import ctypes
import hashlib
import hmac
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
from typing import Optional
import urllib.parse

if sys.platform == "win32":
    from ctypes import wintypes
else:
    wintypes = None  # type: ignore[assignment]

ALLOWED_API_HOSTS = frozenset({
    "aiplatform.googleapis.com",
    "generativelanguage.googleapis.com",
})

_MODEL_ID_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$")
_KEY_PATTERNS = [
    re.compile(r"AIza[0-9A-Za-z_-]{16,}"),
    re.compile(r"AQ\.[0-9A-Za-z._-]{16,}"),
    re.compile(r"ya29\.[0-9A-Za-z._-]{16,}"),
    re.compile(r"GOCSPX-[0-9A-Za-z_-]{16,}"),
    re.compile(r"1//[0-9A-Za-z_-]{20,}"),
    re.compile(r"ed25519-priv:v1:[0-9a-fA-F]{32,}"),
    re.compile(r"(?:dpapi|posix):v1:[A-Za-z0-9+/=:_-]{12,}"),
    re.compile(r"(?i)(x-goog-api-key|authorization|client_secret|refresh_token|access_token)\s*[:=]\s*['\"]?[^\s,'\"&]+"),
]

_DPAPI_PREFIX = "dpapi:v1:"
_POSIX_ENC_PREFIX = "posix:v1:"
_DPAPI_ENTROPY = b"ScatteredRevisionTool::APIKey::v1"
_CRYPTPROTECT_UI_FORBIDDEN = 0x01
_FILE_ATTRIBUTE_REPARSE_POINT = 0x0400

if sys.platform == "win32":
    class _DATA_BLOB(ctypes.Structure):
        _fields_ = [
            ("cbData", wintypes.DWORD),
            ("pbData", ctypes.POINTER(ctypes.c_char)),
        ]

    def _make_blob(data: bytes):
        buf = ctypes.create_string_buffer(data, len(data))
        blob = _DATA_BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
        return blob, buf


def get_user_app_data_dir() -> Path:
    """
    Return the per-user application data directory across Windows, macOS, and Linux:
      - Windows: `%LOCALAPPDATA%\\ScatteredRevisionTool`
      - macOS:   `~/Library/Application Support/ScatteredRevisionTool`
      - Linux:   `$XDG_DATA_HOME/ScatteredRevisionTool` or `~/.local/share/ScatteredRevisionTool`
    """
    if sys.platform == "win32":
        local_app = os.environ.get("LOCALAPPDATA", "").strip()
        base = Path(local_app) if local_app else Path(tempfile.gettempdir())
    elif sys.platform == "darwin":
        base = Path.home() / "Library" / "Application Support"
    else:
        xdg = os.environ.get("XDG_DATA_HOME", "").strip()
        base = Path(xdg) if xdg else (Path.home() / ".local" / "share")
    app_dir = base / "ScatteredRevisionTool"
    try:
        app_dir.mkdir(parents=True, exist_ok=True)
        if sys.platform != "win32":
            try:
                os.chmod(app_dir, 0o700)
            except OSError:
                pass
        return app_dir
    except OSError:
        fb = Path(tempfile.gettempdir()) / "ScatteredRevisionTool"
        fb.mkdir(parents=True, exist_ok=True)
        return fb


def open_path_in_os(target: Path | str) -> None:
    """Open a local file or directory in Windows Explorer, macOS Finder, or Linux desktop."""
    p_str = str(target)
    if sys.platform == "win32":
        os.startfile(p_str)  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["/usr/bin/open", p_str], close_fds=True)
    else:
        subprocess.Popen(["xdg-open", p_str], close_fds=True)


def _get_or_create_posix_master_key() -> bytes:
    """Load or create a 0o600 32-byte random master secret in the user's private App Support dir."""
    app_dir = get_user_app_data_dir()
    key_file = app_dir / ".master_key"
    if key_file.is_symlink():
        raise RuntimeError(f"Refusing symlinked master key file: {key_file}")
    if key_file.is_file():
        raw = key_file.read_bytes()
        if len(raw) == 32:
            return raw
    secret = os.urandom(32)
    fd = os.open(str(key_file), os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    try:
        os.write(fd, secret)
    finally:
        os.close(fd)
    try:
        os.chmod(key_file, 0o600)
    except OSError:
        pass
    return secret


def _posix_ctr_xor(key: bytes, nonce: bytes, data: bytes) -> bytes:
    out = bytearray(len(data))
    counter = 0
    off = 0
    while off < len(data):
        block = hmac.new(key, nonce + counter.to_bytes(8, "big") + _DPAPI_ENTROPY, hashlib.sha256).digest()
        take = min(32, len(data) - off)
        for i in range(take):
            out[off + i] = data[off + i] ^ block[i]
        off += take
        counter += 1
    return bytes(out)


def _posix_encrypt_str(plaintext: str) -> str:
    master = _get_or_create_posix_master_key()
    enc_key = hmac.new(master, b"enc::v1", hashlib.sha256).digest()
    mac_key = hmac.new(master, b"mac::v1", hashlib.sha256).digest()
    nonce = os.urandom(16)
    ct = _posix_ctr_xor(enc_key, nonce, plaintext.encode("utf-8"))
    tag = hmac.new(mac_key, nonce + ct + _DPAPI_ENTROPY, hashlib.sha256).hexdigest()
    return f"{_POSIX_ENC_PREFIX}{nonce.hex()}:{base64.b64encode(ct).decode('ascii')}:{tag}"


def _posix_decrypt_str(token: str) -> str:
    body = token[len(_POSIX_ENC_PREFIX) :]
    parts = body.split(":")
    if len(parts) != 3:
        return ""
    try:
        nonce = bytes.fromhex(parts[0])
        ct = base64.b64decode(parts[1], validate=True)
        tag = parts[2].lower()
    except Exception:
        return ""
    if len(nonce) != 16:
        return ""
    try:
        master = _get_or_create_posix_master_key()
    except Exception:
        return ""
    enc_key = hmac.new(master, b"enc::v1", hashlib.sha256).digest()
    mac_key = hmac.new(master, b"mac::v1", hashlib.sha256).digest()
    expected_tag = hmac.new(mac_key, nonce + ct + _DPAPI_ENTROPY, hashlib.sha256).hexdigest()
    if not hmac.compare_digest(tag, expected_tag):
        return ""
    try:
        return _posix_ctr_xor(enc_key, nonce, ct).decode("utf-8")
    except Exception:
        return ""


def dpapi_encrypt_str(plaintext: str) -> str:
    """Encrypt string with Windows CurrentUser DPAPI on Windows, or 0o600 authenticated keystore on macOS/Linux."""
    s = (plaintext or "").strip()
    if not s:
        return ""
    if sys.platform != "win32":
        return _posix_encrypt_str(s)

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        wintypes.LPCWSTR,
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    in_blob, _in_buf = _make_blob(s.encode("utf-8"))
    ent_blob, _ent_buf = _make_blob(_DPAPI_ENTROPY)
    out_blob = _DATA_BLOB()

    ok = crypt32.CryptProtectData(
        ctypes.byref(in_blob),
        "ScatteredRevisionTool",
        ctypes.byref(ent_blob),
        None,
        None,
        _CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise OSError("Windows DPAPI CryptProtectData failed.")
    try:
        raw = ctypes.string_at(out_blob.pbData, out_blob.cbData)
        return _DPAPI_PREFIX + base64.b64encode(raw).decode("ascii")
    finally:
        if out_blob.pbData:
            kernel32.LocalFree(ctypes.cast(out_blob.pbData, ctypes.c_void_p))


def dpapi_decrypt_str(token: str) -> str:
    """Decrypt a dpapi:v1:... (Windows) or posix:v1:... (macOS/Linux) token. Returns '' on failure."""
    t = (token or "").strip()
    if not t:
        return ""
    if t.startswith(_POSIX_ENC_PREFIX):
        return _posix_decrypt_str(t)
    if not t.startswith(_DPAPI_PREFIX) or sys.platform != "win32":
        return ""
    try:
        enc_bytes = base64.b64decode(t[len(_DPAPI_PREFIX) :], validate=True)
    except Exception:
        return ""
    if not enc_bytes:
        return ""

    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.POINTER(_DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(_DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p

    in_blob, _in_buf = _make_blob(enc_bytes)
    ent_blob, _ent_buf = _make_blob(_DPAPI_ENTROPY)
    out_blob = _DATA_BLOB()

    ok = crypt32.CryptUnprotectData(
        ctypes.byref(in_blob),
        None,
        ctypes.byref(ent_blob),
        None,
        None,
        _CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(out_blob),
    )
    if not ok:
        return ""
    try:
        raw = ctypes.string_at(out_blob.pbData, out_blob.cbData)
        return raw.decode("utf-8")
    except Exception:
        return ""
    finally:
        if out_blob.pbData:
            kernel32.LocalFree(ctypes.cast(out_blob.pbData, ctypes.c_void_p))


def load_api_key_from_env(app_dir: Path) -> str:
    """Load API key from environment variables or local .env file if configured."""
    for env_name in ("VERTEX_API_KEY", "GEMINI_API_KEY", "GOOGLE_API_KEY", "SCATTERED_REV_API_KEY"):
        val = os.environ.get(env_name, "").strip()
        if val:
            return val

    dotenv_path = app_dir / ".env"
    if dotenv_path.is_file():
        try:
            for line in dotenv_path.read_text(encoding="utf-8", errors="ignore").splitlines():
                s = line.strip()
                if not s or s.startswith("#") or "=" not in s:
                    continue
                k, v = s.split("=", 1)
                k = k.strip()
                v = v.strip().strip("'\"")
                if k in ("VERTEX_API_KEY", "GEMINI_API_KEY", "GOOGLE_API_KEY", "SCATTERED_REV_API_KEY") and v:
                    return v
        except Exception:
            pass
    return ""


def validate_model_id(model: str) -> str:
    """Strictly validate model identifier to block URL path traversal / query / CRLF injection."""
    m = (model or "").strip()
    if not _MODEL_ID_RE.fullmatch(m) or ".." in m:
        raise ValueError(f"非法的模型名称格式：{m!r}（仅允许字母、数字、点、下划线与连字符）。")
    return m


_REGIONAL_VERTEX_HOST_RE = re.compile(r"^[a-z0-9-]+-aiplatform\.googleapis\.com$")


def validate_https_endpoint(url: str) -> None:
    """Ensure outbound API requests only target allowlisted Google HTTPS endpoints."""
    parsed = urllib.parse.urlsplit(url)
    host = (parsed.hostname or "").lower()
    is_trusted_host = host in ALLOWED_API_HOSTS or bool(_REGIONAL_VERTEX_HOST_RE.fullmatch(host))
    if parsed.scheme != "https" or not is_trusted_host:
        raise ValueError(f"已拦截非受信任的 API 请求地址：{url!r}")


def parse_api_keys(raw_input) -> list[str]:
    """
    Parse an unlimited number of API keys from multi-line text, comma/semicolon/pipe-separated
    strings, or an iterable of strings. Supports '# comment' remarks and deduplicates in order.
    """
    if not raw_input:
        return []
    if isinstance(raw_input, (list, tuple, set)):
        raw_text = "\n".join(str(x) for x in raw_input if x)
    else:
        raw_text = str(raw_input)

    keys: list[str] = []
    seen: set[str] = set()
    for raw_line in raw_text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        if "#" in line:
            line = line.split("#", 1)[0].strip()
        for tok in re.split(r"[\s,，;；|]+", line):
            clean = tok.strip().strip("'\"")
            if not clean:
                continue
            if any(ch in clean for ch in ("\r", "\n", "\x00")):
                continue
            if clean not in seen:
                seen.add(clean)
                keys.append(clean)
    return keys


def mask_key_label(idx: int, key: str) -> str:
    """Return a safe display label for a key (e.g. 'Key #1(尾号9xK2)') without leaking key prefix/body."""
    k = (key or "").strip()
    if len(k) >= 12:
        return f"Key #{idx + 1}(尾号{k[-4:]})"
    return f"Key #{idx + 1}"


def redact_secrets(text: str, extra_secret="") -> str:
    """Mask single or multiple API keys and auth headers before displaying logs or error popups."""
    if not text:
        return ""
    out = str(text)
    for sec in parse_api_keys(extra_secret):
        if len(sec) >= 8 and sec in out:
            out = out.replace(sec, "[REDACTED_KEY]")
    for rx in _KEY_PATTERNS:
        out = rx.sub(
            lambda m: f"{m.group(1)}: [REDACTED_KEY]" if m.lastindex else "[REDACTED_KEY]",
            out,
        )
    return out


def _is_reparse_or_symlink(p: Path) -> bool:
    if p.is_symlink():
        return True
    if sys.platform == "win32" and p.exists():
        try:
            attrs = ctypes.windll.kernel32.GetFileAttributesW(str(p))
            if attrs != 0xFFFFFFFF and (attrs & _FILE_ATTRIBUTE_REPARSE_POINT):
                return True
        except Exception:
            pass
    return False


def _resolve_secure_work_root() -> Path:
    tool_root = get_user_app_data_dir()
    app_root = tool_root / "work"

    for check_p in (tool_root, app_root):
        if check_p.exists() and _is_reparse_or_symlink(check_p):
            raise RuntimeError(f"检测到不安全的符号链接或重解析点工作目录，已拒绝访问：{check_p}")

    app_root.mkdir(parents=True, exist_ok=True)
    if _is_reparse_or_symlink(app_root):
        raise RuntimeError(f"工作目录校验异常（疑似重解析点）：{app_root}")
    return app_root


# ---------------------------------------------------------------------------
# Multi-instance safety: PID liveness, workdir owner markers, instance slots
# ---------------------------------------------------------------------------

WORKDIR_PID_FILENAME = ".pid"
_EPHEMERAL_DIR_RE = re.compile(r"_\d{8}_\d{6}_[0-9a-f]{8,12}$")


def is_pid_alive(pid: int) -> bool:
    """Return True when a process with `pid` is currently running on this machine."""
    try:
        pid = int(pid)
    except (TypeError, ValueError):
        return False
    if pid <= 0:
        return False
    if pid == os.getpid():
        return True
    if sys.platform == "win32":
        try:
            kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)
            kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
            kernel32.OpenProcess.restype = wintypes.HANDLE
            kernel32.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
            kernel32.GetExitCodeProcess.restype = wintypes.BOOL
            kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
            handle = kernel32.OpenProcess(0x1000, False, pid)  # PROCESS_QUERY_LIMITED_INFORMATION
            if not handle:
                # ERROR_ACCESS_DENIED (5) means the process exists but belongs to another security context
                return ctypes.get_last_error() == 5
            try:
                code = wintypes.DWORD(0)
                if not kernel32.GetExitCodeProcess(handle, ctypes.byref(code)):
                    return True
                return int(code.value) == 259  # STILL_ACTIVE
            finally:
                kernel32.CloseHandle(handle)
        except Exception:
            return False
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    except OSError:
        return False
    return True


def write_workdir_pid_marker(workdir: Path, pid: Optional[int] = None) -> None:
    """Record the owning process id inside `workdir/.pid` (multi-window cleanup protection)."""
    try:
        (Path(workdir) / WORKDIR_PID_FILENAME).write_text(str(int(pid or os.getpid())), encoding="ascii")
    except OSError:
        pass


def read_workdir_owner_pid(workdir: Path) -> int:
    """Return the owner PID recorded in `workdir/.pid`, or 0 when absent/unreadable."""
    marker = Path(workdir) / WORKDIR_PID_FILENAME
    try:
        if marker.is_symlink() or not marker.is_file():
            return 0
        return int(marker.read_text(encoding="ascii", errors="ignore").strip() or 0)
    except (OSError, ValueError):
        return 0


def is_workdir_owned_by_other_live_process(workdir: Path) -> bool:
    """True when `workdir/.pid` names a different process that is still running (must NOT be deleted)."""
    owner = read_workdir_owner_pid(workdir)
    return bool(owner) and owner != os.getpid() and is_pid_alive(owner)


def _instances_root() -> Path:
    root = get_user_app_data_dir() / "instances"
    if root.exists() and _is_reparse_or_symlink(root):
        raise RuntimeError(f"检测到不安全的符号链接或重解析点实例目录，已拒绝访问：{root}")
    root.mkdir(parents=True, exist_ok=True)
    return root


def claim_instance_slot(max_slots: int = 64, root: Optional[Path] = None) -> int:
    """
    Claim the lowest free workbench window number (1 = first window, 2 = second concurrent window, ...).
    Slots held by exited processes are reclaimed automatically. Returns 0 on failure.
    """
    try:
        base = Path(root) if root is not None else _instances_root()
        base.mkdir(parents=True, exist_ok=True)
    except Exception:
        return 0
    my_pid = os.getpid()
    for n in range(1, max(1, int(max_slots)) + 1):
        slot = base / f"slot_{n}.pid"
        for _attempt in range(2):
            try:
                fd = os.open(str(slot), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            except FileExistsError:
                try:
                    owner = int(slot.read_text(encoding="ascii", errors="ignore").strip() or 0)
                except (OSError, ValueError):
                    owner = 0
                if owner == my_pid:
                    return n
                if owner and is_pid_alive(owner):
                    break
                try:
                    slot.unlink()
                except OSError:
                    break
                continue
            except OSError:
                return 0
            try:
                os.write(fd, str(my_pid).encode("ascii"))
            finally:
                os.close(fd)
            return n
    return 0


def release_instance_slot(slot_no: int, root: Optional[Path] = None) -> None:
    """Release a slot previously returned by `claim_instance_slot` (only if this process still owns it)."""
    if not slot_no:
        return
    try:
        base = Path(root) if root is not None else _instances_root()
        slot = base / f"slot_{int(slot_no)}.pid"
        if int(slot.read_text(encoding="ascii", errors="ignore").strip() or 0) == os.getpid():
            slot.unlink()
    except (OSError, ValueError, RuntimeError):
        pass


def count_live_instances(root: Optional[Path] = None) -> int:
    """Number of currently running workbench windows that hold an instance slot."""
    try:
        base = Path(root) if root is not None else _instances_root()
        live = 0
        for slot in base.glob("slot_*.pid"):
            try:
                if is_pid_alive(int(slot.read_text(encoding="ascii", errors="ignore").strip() or 0)):
                    live += 1
            except (OSError, ValueError):
                continue
        return live
    except Exception:
        return 0


def _prune_stale_workdirs(app_root: Path, max_age_seconds: float = 6 * 3600, prune_all: bool = False) -> int:
    """
    Opportunistically remove sibling workdirs in `app_root` older than `max_age_seconds` (default 6h).
    Workdirs whose `.pid` marker names ANOTHER still-running process are always skipped, so a second
    concurrent window clicking「清理缓存」can never delete the files the first window is processing.
    """
    if not app_root.is_dir():
        return 0
    if max_age_seconds <= 0 and not prune_all:
        return 0
    max_age_seconds = max(0.0, float(max_age_seconds))
    cutoff = time.time() - float(max_age_seconds)
    pruned = 0
    try:
        with os.scandir(app_root) as it:
            entries = list(it)
    except OSError:
        return 0

    for entry in entries:
        try:
            p = Path(entry.path)
            if not entry.is_dir(follow_symlinks=False) or _is_reparse_or_symlink(p):
                continue
            if is_workdir_owned_by_other_live_process(p):
                continue
            if prune_all and max_age_seconds <= 0:
                # 「清理缓存」: only per-run ephemeral dirs (`<stem>_YYYYmmdd_HHMMSS_<hex>`); keep deterministic session dirs
                if _EPHEMERAL_DIR_RE.search(p.name):
                    shutil.rmtree(p, ignore_errors=True)
                    pruned += 1
                continue
            st = os.stat(p)
            latest_mtime = st.st_mtime
            if latest_mtime < cutoff:
                try:
                    with os.scandir(p) as sub_it:
                        for sub in sub_it:
                            try:
                                sub_mt = os.stat(sub.path).st_mtime
                                if sub_mt > latest_mtime:
                                    latest_mtime = sub_mt
                            except OSError:
                                pass
                except OSError:
                    pass
            if latest_mtime < cutoff:
                shutil.rmtree(p, ignore_errors=True)
                pruned += 1
        except OSError:
            continue
    return pruned


def get_secure_user_workdir(stem: str) -> Path:
    """
    Create and return a per-user private working directory under %LOCALAPPDATA%,
    rejecting symlink or NTFS junction reparse points (mitigates CWE-377 / CWE-59).
    """
    app_root = _resolve_secure_work_root()
    safe_stem = re.sub(r"[^\w\u4e00-\u9fff-]+", "_", stem or "").strip("_")[:36] or "doc"
    digest = hashlib.sha256((stem or "").encode("utf-8")).hexdigest()[:12]
    target = app_root / f"{safe_stem}_{digest}"

    if target.exists() and _is_reparse_or_symlink(target):
        raise RuntimeError(f"检测到不安全的符号链接或重解析点工作目录，已拒绝访问：{target}")

    target.mkdir(parents=True, exist_ok=True)
    if _is_reparse_or_symlink(target):
        raise RuntimeError(f"工作目录校验异常（疑似重解析点）：{target}")
    write_workdir_pid_marker(target)
    return target


def create_ephemeral_workdir(stem: str, max_age_hours: float = 6.0) -> Path:
    """
    Create and return a 100% fresh, unique per-run working directory under
    `%LOCALAPPDATA%\\ScatteredRevisionTool\\work\\` using timestamp + `os.urandom(4).hex()`,
    while opportunistically pruning stale sibling workdirs older than `max_age_hours` (default 6h).
    """
    app_root = _resolve_secure_work_root()
    _prune_stale_workdirs(app_root, max_age_seconds=max(0.0, float(max_age_hours)) * 3600.0)

    safe_stem = re.sub(r"[^\w\u4e00-\u9fff-]+", "_", stem or "").strip("_")[:28] or "doc"
    for _ in range(8):
        ts_str = time.strftime("%Y%m%d_%H%M%S")
        rand_hex = os.urandom(4).hex()
        target = app_root / f"{safe_stem}_{ts_str}_{rand_hex}"
        if target.exists():
            continue
        target.mkdir(parents=True, exist_ok=False)
        if _is_reparse_or_symlink(target):
            raise RuntimeError(f"工作目录校验异常（疑似重解析点）：{target}")
        write_workdir_pid_marker(target)
        return target

    raise RuntimeError(f"无法创建唯一临时工作目录：{app_root}")


def create_secure_update_stagedir(max_age_hours: float = 2.0) -> Path:
    """
    Create and return a per-user update staging directory under
    `ScatteredRevisionTool/updates/`, rejecting symlink or NTFS
    reparse points on every ancestor/target directory (mitigates CWE-377 / CWE-59).
    """
    tool_root = get_user_app_data_dir()
    updates_root = tool_root / "updates"

    for check_p in (tool_root, updates_root):
        if check_p.exists() and _is_reparse_or_symlink(check_p):
            raise RuntimeError(f"检测到不安全的符号链接或重解析点更新目录，已拒绝访问：{check_p}")

    updates_root.mkdir(parents=True, exist_ok=True)
    if _is_reparse_or_symlink(updates_root):
        raise RuntimeError(f"更新暂存根目录校验异常（疑似重解析点）：{updates_root}")

    _prune_stale_workdirs(updates_root, max_age_seconds=max(0.0, float(max_age_hours)) * 3600.0)

    for _ in range(8):
        ts_str = time.strftime("%Y%m%d_%H%M%S")
        rand_hex = os.urandom(6).hex()
        target = updates_root / f"upd_{ts_str}_{rand_hex}"
        if target.exists():
            continue
        target.mkdir(parents=True, exist_ok=False)
        if _is_reparse_or_symlink(target):
            raise RuntimeError(f"更新暂存目录校验异常（疑似重解析点）：{target}")
        return target.resolve()

    raise RuntimeError(f"无法创建安全的更新暂存目录：{updates_root}")


def cleanup_stale_ephemeral_workdirs(max_age_seconds: float = 0.0) -> int:
    """
    Prune ephemeral workdirs under `%LOCALAPPDATA%\\ScatteredRevisionTool\\work` (`max_age_seconds <= 0`
    = every workdir). Directories owned (`.pid`) by another still-running workbench window are skipped.
    """
    try:
        app_root = _resolve_secure_work_root()
        age = max(0.0, float(max_age_seconds))
        return _prune_stale_workdirs(app_root, max_age_seconds=age, prune_all=age <= 0)
    except Exception:
        return 0


# ---------------------------------------------------------------------------
# Pure-Stdlib RFC 8032 Ed25519 Digital Signatures (Detached Release Signing)
# ---------------------------------------------------------------------------

_ED25519_P = (1 << 255) - 19
_ED25519_L = (1 << 252) + 27742317777372353535851937790883648493
_ED25519_D = (-121665 * pow(121666, _ED25519_P - 2, _ED25519_P)) % _ED25519_P
_ED25519_I = pow(2, (_ED25519_P - 1) // 4, _ED25519_P)


def _ed25519_xrecover(y: int) -> Optional[int]:
    yy = (y * y) % _ED25519_P
    u = (yy - 1) % _ED25519_P
    v = (_ED25519_D * yy + 1) % _ED25519_P
    xx = (u * pow(v, _ED25519_P - 2, _ED25519_P)) % _ED25519_P
    x = pow(xx, (_ED25519_P + 3) // 8, _ED25519_P)
    if (x * x - xx) % _ED25519_P != 0:
        x = (x * _ED25519_I) % _ED25519_P
    if (x * x - xx) % _ED25519_P != 0:
        return None
    if x & 1:
        x = _ED25519_P - x
    return x


_ED25519_BY = (4 * pow(5, _ED25519_P - 2, _ED25519_P)) % _ED25519_P
_ED25519_BX = _ed25519_xrecover(_ED25519_BY) or 0
_ED25519_B = (_ED25519_BX, _ED25519_BY, 1, (_ED25519_BX * _ED25519_BY) % _ED25519_P)
_ED25519_NEUTRAL = (0, 1, 1, 0)


def _ed25519_point_add(p1: tuple[int, int, int, int], p2: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
    """RFC 8032 §5.1.4 complete extended twisted Edwards addition."""
    x1, y1, z1, t1 = p1
    x2, y2, z2, t2 = p2
    p = _ED25519_P
    a = ((y1 - x1) * (y2 - x2)) % p
    b = ((y1 + x1) * (y2 + x2)) % p
    c = (2 * t1 * t2 * _ED25519_D) % p
    d = (2 * z1 * z2) % p
    e = (b - a) % p
    f = (d - c) % p
    g = (d + c) % p
    h = (b + a) % p
    return (e * f) % p, (g * h) % p, (f * g) % p, (e * h) % p


def _ed25519_scalar_mult(s: int, pt: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
    acc = _ED25519_NEUTRAL
    addend = pt
    k = s
    while k > 0:
        if k & 1:
            acc = _ed25519_point_add(acc, addend)
        addend = _ed25519_point_add(addend, addend)
        k >>= 1
    return acc


def _ed25519_point_eq(p1: tuple[int, int, int, int], p2: tuple[int, int, int, int]) -> bool:
    x1, y1, z1, _ = p1
    x2, y2, z2, _ = p2
    p = _ED25519_P
    return ((x1 * z2 - x2 * z1) % p == 0) and ((y1 * z2 - y2 * z1) % p == 0)


def _ed25519_encode_point(pt: tuple[int, int, int, int]) -> bytes:
    x, y, z, _ = pt
    z_inv = pow(z, _ED25519_P - 2, _ED25519_P)
    ax = (x * z_inv) % _ED25519_P
    ay = (y * z_inv) % _ED25519_P
    enc = bytearray(ay.to_bytes(32, "little"))
    if ax & 1:
        enc[31] |= 0x80
    return bytes(enc)


def _ed25519_decode_point(raw: bytes) -> Optional[tuple[int, int, int, int]]:
    if len(raw) != 32:
        return None
    y_int = int.from_bytes(raw, "little")
    x_sign = (y_int >> 255) & 1
    y = y_int & ((1 << 255) - 1)
    if y >= _ED25519_P:
        return None
    x = _ed25519_xrecover(y)
    if x is None:
        return None
    if x == 0 and x_sign == 1:
        return None
    if (x & 1) != x_sign:
        x = _ED25519_P - x
    return (x, y, 1, (x * y) % _ED25519_P)


def ed25519_public_key_from_seed(seed32: bytes) -> bytes:
    """Derive 32-byte RFC 8032 Ed25519 public key from a 32-byte private seed."""
    if not isinstance(seed32, (bytes, bytearray)) or len(seed32) != 32:
        raise ValueError("Ed25519 private seed must be exactly 32 bytes.")
    h = hashlib.sha512(bytes(seed32)).digest()
    a = int.from_bytes(h[:32], "little")
    a &= (1 << 254) - 8
    a |= 1 << 254
    return _ed25519_encode_point(_ed25519_scalar_mult(a, _ED25519_B))


def ed25519_sign(seed32: bytes, message: bytes) -> bytes:
    """Compute deterministic 64-byte RFC 8032 Ed25519 signature over `message`."""
    if not isinstance(seed32, (bytes, bytearray)) or len(seed32) != 32:
        raise ValueError("Ed25519 private seed must be exactly 32 bytes.")
    msg = bytes(message)
    h = hashlib.sha512(bytes(seed32)).digest()
    a = int.from_bytes(h[:32], "little")
    a &= (1 << 254) - 8
    a |= 1 << 254
    prefix = h[32:]
    pub_bytes = _ed25519_encode_point(_ed25519_scalar_mult(a, _ED25519_B))
    r = int.from_bytes(hashlib.sha512(prefix + msg).digest(), "little") % _ED25519_L
    r_bytes = _ed25519_encode_point(_ed25519_scalar_mult(r, _ED25519_B))
    k = int.from_bytes(hashlib.sha512(r_bytes + pub_bytes + msg).digest(), "little") % _ED25519_L
    s = (r + k * a) % _ED25519_L
    return r_bytes + s.to_bytes(32, "little")


def ed25519_verify(public_key32: bytes, message: bytes, signature64: bytes) -> bool:
    """
    Strictly verify a 64-byte RFC 8032 Ed25519 signature against `public_key32` and `message`.
    Enforces canonical point encoding, canonical scalar `0 <= S < L`, and rejects small-order public keys.
    """
    if (
        not isinstance(public_key32, (bytes, bytearray))
        or len(public_key32) != 32
        or not isinstance(signature64, (bytes, bytearray))
        or len(signature64) != 64
    ):
        return False
    pub_b = bytes(public_key32)
    sig_b = bytes(signature64)
    a_pt = _ed25519_decode_point(pub_b)
    if a_pt is None:
        return False
    # Reject small-order / identity public keys (8 * A == neutral)
    if _ed25519_point_eq(_ed25519_scalar_mult(8, a_pt), _ED25519_NEUTRAL):
        return False
    r_bytes = sig_b[:32]
    r_pt = _ed25519_decode_point(r_bytes)
    if r_pt is None:
        return False
    s_int = int.from_bytes(sig_b[32:], "little")
    if s_int >= _ED25519_L:
        return False
    k = int.from_bytes(hashlib.sha512(r_bytes + pub_b + bytes(message)).digest(), "little") % _ED25519_L
    lhs = _ed25519_scalar_mult(s_int, _ED25519_B)
    rhs = _ed25519_point_add(r_pt, _ed25519_scalar_mult(k, a_pt))
    return _ed25519_point_eq(lhs, rhs)
