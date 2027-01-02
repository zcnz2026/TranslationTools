import hashlib
import os
from pathlib import Path
import platform
import re
import shutil
import ssl
import subprocess
import sys
import threading
import time
from typing import Callable, Optional, Tuple
import urllib.error
import urllib.parse
import urllib.request

try:
    from security_utils import ed25519_verify
except ImportError:
    ed25519_verify = None  # type: ignore[assignment]

import code_patch

APP_VERSION = "2.4.1"

ZIP_ASSET_NAME = "ScatteredRevisionTool-Windows-x64.zip"
MAC_ARM64_ZIP_ASSET_NAME = "ScatteredRevisionTool-macOS-arm64.zip"
MAC_X64_ZIP_ASSET_NAME = "ScatteredRevisionTool-macOS-x64.zip"
RELEASE_SIGNING_PUBLIC_KEY_HEX = code_patch.UPDATE_PUBLIC_KEY_HEX
HELPER_EXE_SUFFIX = "_update_helper.exe"


def get_platform_zip_asset_name(
    sys_platform: Optional[str] = None,
    machine: Optional[str] = None,
) -> str:
    """Return the full-install ZIP filename matching the current OS and CPU architecture."""
    plat = (sys_platform or sys.platform).lower()
    if plat == "darwin":
        arch = (machine or platform.machine() or "").strip().lower()
        if arch in ("arm64", "aarch64"):
            return MAC_ARM64_ZIP_ASSET_NAME
        return MAC_X64_ZIP_ASSET_NAME
    return ZIP_ASSET_NAME

_DRIVE_HOST = "drive.usercontent.google.com"
_ALLOWED_UPDATE_HOSTS = frozenset({"drive.google.com", _DRIVE_HOST})
_ALLOWED_UPDATE_HOST_SUFFIXES = (".googleusercontent.com",)

_SEMVER_RE = re.compile(
    r"^\s*[vV]?(\d+)(?:\.(\d+))?(?:\.(\d+))?(?:\.(\d+))?(?:[-+]([0-9A-Za-z.-]+))?\s*$"
)
_SHA256_LINE_RE = re.compile(r"^([0-9a-fA-F]{64})\s+\*?(.+?)\s*$")


def validate_update_https_url(url: str) -> str:
    """Ensure update URLs strictly use HTTPS and belong to Google Drive download hosts."""
    clean = (url or "").strip()
    parsed = urllib.parse.urlsplit(clean)
    host = (parsed.hostname or "").lower().rstrip(".")
    if parsed.scheme != "https" or not host:
        raise ValueError(f"已拦截非安全的更新地址（仅允许 HTTPS）：{url!r}")
    if host not in _ALLOWED_UPDATE_HOSTS and not host.endswith(_ALLOWED_UPDATE_HOST_SUFFIXES):
        if host == "accounts.google.com":
            raise ValueError("云端更新包没有开放“知道链接的人可查看”，请联系发布人。")
        raise ValueError(f"已拦截非受信任的更新域名：{host!r}")
    return clean


def normalize_version_str(ver: str) -> str:
    s = (ver or "").strip()
    if s.startswith(("v", "V")):
        s = s[1:].strip()
    return s or "0.0.0"


def parse_version_key(ver: str) -> Tuple[Tuple[int, int, int, int], int, str]:
    """
    Convert a semantic version tag (e.g. 'v1.7.0', '1.8.0-rc1') into a comparable tuple.
    Stable releases sort higher than pre-release suffixes of the same numeric version.
    """
    m = _SEMVER_RE.match(ver or "")
    if not m:
        nums = [int(x) for x in re.findall(r"\d+", ver or "")[:4]]
        while len(nums) < 4:
            nums.append(0)
        return (nums[0], nums[1], nums[2], nums[3]), 1, ""
    c1 = int(m.group(1) or 0)
    c2 = int(m.group(2) or 0)
    c3 = int(m.group(3) or 0)
    c4 = int(m.group(4) or 0)
    prerelease = (m.group(5) or "").strip()
    is_stable = 0 if prerelease else 1
    return (c1, c2, c3, c4), is_stable, prerelease.lower()


def is_newer_version(latest_version: str, current_version: str) -> bool:
    """Return True strictly when `latest_version` > `current_version`."""
    if not (latest_version or "").strip():
        return False
    return parse_version_key(latest_version) > parse_version_key(current_version)


def parse_sha256sums(sums_text: str, target_filename: str = ZIP_ASSET_NAME) -> str:
    """Extract lowercase 64-char SHA-256 digest for `target_filename` from `SHA256SUMS.txt` content."""
    if not sums_text:
        return ""
    want = Path(target_filename).name.lower()
    clean_text = sums_text.lstrip("\ufeff")
    for raw_line in clean_text.splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#"):
            continue
        m = _SHA256_LINE_RE.match(line)
        if not m:
            continue
        digest, fname = m.group(1).lower(), m.group(2).strip()
        entry_name = Path(fname.replace("\\", "/")).name.lower()
        if entry_name == want:
            return digest
    return ""


def compute_file_sha256(file_path: Path) -> str:
    h = hashlib.sha256()
    with open(file_path, "rb") as fp:
        for chunk in iter(lambda: fp.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().lower()


def build_release_signing_payload(version_str: str, sums_text: str) -> bytes:
    """
    Construct the canonical domain-separated byte payload signed by `release_signer.py`.
    Binds `version_str` to `SHA256SUMS.txt` so an older release's valid signature cannot be replayed on a newer tag.
    """
    ver_clean = normalize_version_str(version_str)
    norm_lines = []
    for raw_ln in (sums_text or "").lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n").splitlines():
        s = raw_ln.strip()
        if s and not s.startswith("#"):
            norm_lines.append(s)
    canonical_body = "\n".join(norm_lines)
    return f"ScatteredRevisionTool-Release-Signature-v1\nversion:{ver_clean}\n{canonical_body}\n".encode("utf-8")


def verify_release_sha256sums_signature(
    sums_text: str,
    sig_text: str,
    version_str: str,
    public_key_hex: str = RELEASE_SIGNING_PUBLIC_KEY_HEX,
) -> None:
    """
    Strictly verify `SHA256SUMS.txt.sig` (Ed25519 / RFC 8032) against embedded public key (fail-closed).
    Raises `ValueError` immediately if signature is missing, malformed, wrong version, or tampered.
    """
    if not callable(ed25519_verify):
        raise ValueError("客户端缺少 Ed25519 签名验证组件，已安全中止自动更新。")
    pub_clean = (public_key_hex or "").strip()
    if len(pub_clean) != 64:
        raise ValueError("内置更新公钥格式异常，已安全中止自动更新。")
    try:
        pub_bytes = bytes.fromhex(pub_clean)
    except ValueError as exc:
        raise ValueError("内置更新公钥十六进制解析失败。") from exc

    sig_line = ""
    for ln in (sig_text or "").lstrip("\ufeff").splitlines():
        s = ln.strip()
        if s and not s.startswith("#"):
            sig_line = s
            break
    if sig_line.lower().startswith("ed25519:v1:"):
        sig_line = sig_line[len("ed25519:v1:") :].strip()
    if len(sig_line) != 128:
        raise ValueError("官方更新签名文件 (SHA256SUMS.txt.sig) 格式无效，已拦截自动更新。")
    try:
        sig_bytes = bytes.fromhex(sig_line)
    except ValueError as exc:
        raise ValueError("官方更新签名文件十六进制格式损坏，已拦截自动更新。") from exc

    payload = build_release_signing_payload(version_str, sums_text)
    if not ed25519_verify(pub_bytes, payload, sig_bytes):
        raise ValueError("更新包 Ed25519 数字签名校验失败（疑似文件被篡改或版本重放），已安全拦截自动更新！")


class _SafeUpdateRedirectHandler(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        resolved_url = urllib.parse.urljoin(req.full_url, newurl)
        validate_update_https_url(resolved_url)
        return super().redirect_request(req, fp, code, msg, headers, resolved_url)


def _build_update_opener(use_system_proxy: bool = True) -> urllib.request.OpenerDirector:
    try:
        from ai_client import create_verified_ssl_context

        ctx = create_verified_ssl_context()
    except Exception:
        ctx = ssl.create_default_context()
        ctx.minimum_version = ssl.TLSVersion.TLSv1_2
        if sys.platform == "darwin" and os.path.isfile("/etc/ssl/cert.pem"):
            try:
                ctx.load_verify_locations(cafile="/etc/ssl/cert.pem")
            except Exception:
                pass
    proxy_handler = urllib.request.ProxyHandler() if use_system_proxy else urllib.request.ProxyHandler({})
    return urllib.request.build_opener(
        proxy_handler,
        urllib.request.HTTPSHandler(context=ctx),
        _SafeUpdateRedirectHandler(),
    )


def _open_with_proxy_fallback(req: urllib.request.Request, timeout: float):
    validate_update_https_url(req.full_url)
    try:
        from ai_client import open_url_with_proxy_resilience
        return open_url_with_proxy_resilience(
            req,
            timeout=timeout,
            redirect_handler=_SafeUpdateRedirectHandler(),
        )
    except ImportError:
        pass
    try:
        opener = _build_update_opener(use_system_proxy=True)
        return opener.open(req, timeout=timeout)
    except urllib.error.HTTPError:
        raise
    except urllib.error.URLError:
        opener_direct = _build_update_opener(use_system_proxy=False)
        return opener_direct.open(req, timeout=timeout)


def _user_agent_header(version_str: str = APP_VERSION) -> str:
    v = normalize_version_str(version_str) or APP_VERSION
    return f"ScatteredRevisionTool/{v}"


_last_package: Optional[code_patch.CodePackage] = None


def _download_package(
    progress_fn: Optional[Callable[[float, str], None]] = None,
    timeout: float = 20.0,
) -> code_patch.CodePackage:
    """从谷歌云端下载更新包并验签。"""
    file_id = code_patch.UPDATE_DRIVE_FILE_ID.strip()
    if not file_id:
        raise RuntimeError("更新地址尚未设置，请联系发布人。")
    query = urllib.parse.urlencode({"id": file_id, "export": "download", "confirm": "t"})
    req = urllib.request.Request(
        f"https://{_DRIVE_HOST}/download?{query}",
        headers={"User-Agent": _user_agent_header(APP_VERSION), "Cache-Control": "no-cache"},
        method="GET",
    )
    limit = code_patch.MAX_PACKAGE_BYTES
    buf = bytearray()
    try:
        with _open_with_proxy_fallback(req, timeout=timeout) as resp:
            cl = (resp.headers.get("Content-Length") or "").strip()
            total = int(cl) if cl.isdigit() else 0
            while True:
                chunk = resp.read(65536)
                if not chunk:
                    break
                buf += chunk
                if len(buf) > limit:
                    raise ValueError("更新包体积超过上限，已停止更新。")
                if progress_fn:
                    frac = min(1.0, len(buf) / total) if total else 0.5
                    progress_fn(5.0 + frac * 75.0, f"正在下载更新包：{len(buf) / 1048576:.1f} MB...")
    except urllib.error.HTTPError as he:
        code = he.code
        he.close()
        if code in (401, 403, 404):
            raise RuntimeError(f"无法下载云端更新包（HTTP {code}），文件可能已移动或没有开放查看权限，请联系发布人。") from he
        raise RuntimeError(f"谷歌云端返回错误（HTTP {code}），请稍后再试。") from he
    except ValueError:
        raise
    except Exception as ex:
        reason = (str(ex).splitlines() or [ex.__class__.__name__])[0]
        raise RuntimeError(f"无法连接谷歌云端（{reason}）。") from ex

    raw = bytes(buf)
    if raw[:512].lstrip()[:1] == b"<":
        raise RuntimeError("谷歌云端返回的是网页而不是更新包，可能是查看权限没开或下载次数过多，请稍后再试或联系发布人。")
    return code_patch.parse_package(raw)


_NOTES_HEAD_RE = re.compile(r"^【v(\d+(?:\.\d+)+)】[ \t]*$", re.M)


def notes_since(notes: str, current_version: str) -> str:
    """更新包里带有每一版的说明（【v2.4.1】开头），只留下比当前版本新的几版，跳级更新也能看全。"""
    heads = list(_NOTES_HEAD_RE.finditer(notes))
    parts = [
        notes[m.start() : (heads[i + 1].start() if i + 1 < len(heads) else len(notes))].strip()
        for i, m in enumerate(heads)
        if is_newer_version(m.group(1), current_version)
    ]
    return "\n\n".join(parts) or notes


def check_for_updates(current_version: str = APP_VERSION, timeout: float = 20.0) -> dict:
    """下载云端更新包（约 3 MB）、验签，并与当前版本比较。"""
    global _last_package
    cur_clean = normalize_version_str(current_version or APP_VERSION)
    pkg = _download_package(timeout=timeout)
    has_upd = is_newer_version(pkg.version, cur_clean)
    _last_package = pkg if has_upd else None
    notes = notes_since(str(pkg.manifest.get("notes") or "").strip(), cur_clean)
    needs_full = False
    if has_upd:
        try:
            code_patch.check_compatible(pkg)
        except code_patch.NeedsFullInstall as ex:
            needs_full = True
            notes = f"{ex}请向发布人索取完整安装包。\n\n{notes}"
        if code_patch.was_rolled_back(pkg.version):
            notes = f"注意：这个版本上次在本机启动失败，已自动退回。可以再试一次；如果仍然失败，请联系发布人。\n\n{notes}"
    return {
        "has_update": has_upd,
        "needs_full_install": needs_full,
        "current_version": cur_clean,
        "latest_version": pkg.version,
        "release_notes": notes,
    }


def download_and_apply_update(
    update_info: dict,
    progress_fn: Optional[Callable[[float, str], None]] = None,
    timeout: float = 30.0,
) -> dict:
    """安装检查更新时下载并验签过的更新包；重启后生效。"""
    if not isinstance(update_info, dict):
        raise ValueError("更新信息格式无效。")
    wanted = normalize_version_str(str(update_info.get("latest_version") or ""))
    pkg = _last_package
    if pkg is None or pkg.version != wanted:
        pkg = _download_package(progress_fn=progress_fn, timeout=timeout)
    if not is_newer_version(pkg.version, APP_VERSION):
        raise ValueError("云端更新包不比当前版本新，无需更新。")
    if progress_fn:
        progress_fn(85.0, "签名校验通过，正在保存更新...")
    if not bool(getattr(sys, "frozen", False)):
        code_patch.check_compatible(pkg)
        return {"ready_to_restart": False, "version": pkg.version}
    code_patch.install_package(pkg)
    if progress_fn:
        progress_fn(100.0, "更新完成，正在重启软件...")
    return {"ready_to_restart": True, "version": pkg.version}


def _build_clean_relaunch_env() -> dict:
    """
    Strip PyInstaller single-file runtime environment variables (`_PYI_*`, `_MEI*`, `PYINSTALLER_*`)
    and Tcl/Tk overrides so a newly launched executable unpacks its own archive cleanly.
    """
    clean_env = {}
    blocked_prefixes = ("_PYI_", "_MEI", "PYINSTALLER_", "TCL_LIBRARY", "TK_LIBRARY")
    for k, v in os.environ.items():
        if k.upper().startswith(blocked_prefixes):
            continue
        clean_env[k] = v
    clean_env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return clean_env


def cleanup_stale_update_backups(exe_path: Optional[Path] = None, wait_first: float = 0.0) -> None:
    """
    Remove leftover `*_update_helper.exe` or `.old` update files in the application folder
    using a non-blocking background thread.
    """
    if exe_path is None:
        if not bool(getattr(sys, "frozen", False)):
            return
        exe_path = Path(sys.executable)

    try:
        resolved = exe_path.resolve()
        parent = resolved.parent
        stem = resolved.stem
    except Exception:
        return
    if not parent.is_dir():
        return

    def _worker():
        if wait_first > 0:
            time.sleep(wait_first)
        patterns = (
            f"{stem}{HELPER_EXE_SUFFIX}",
            f"*{HELPER_EXE_SUFFIX}",
            f"{stem}.old*.exe",
        )
        for _ in range(15):
            remaining = False
            for pat in patterns:
                for cand in parent.glob(pat):
                    if cand == resolved:
                        continue
                    try:
                        cand.unlink()
                    except OSError:
                        remaining = True
            if not remaining:
                break
            time.sleep(0.4)

    threading.Thread(target=_worker, daemon=True).start()


def run_finish_update_mode(target_exe_arg: str) -> int:
    """
    Executed by the newly downloaded `<stem>_update_helper.exe` in pure Python (no external shell):
      1. Waits until the previous `<stem>.exe` finishes exiting and releases its file lock;
      2. Copies itself (`sys.executable`) cleanly over `<stem>.exe`;
      3. Launches the updated `<stem>.exe` with clean environment variables and exits.
    """
    if not bool(getattr(sys, "frozen", False)):
        return 1
    try:
        current_exe = Path(sys.executable).resolve()
        target_exe = Path(target_exe_arg).resolve()
    except Exception:
        return 1

    if (
        target_exe == current_exe
        or target_exe.parent != current_exe.parent
        or target_exe.suffix.lower() != ".exe"
    ):
        return 1

    copied = False
    for _ in range(80):
        try:
            shutil.copy2(current_exe, target_exe)
            copied = True
            break
        except OSError:
            time.sleep(0.3)

    if not copied:
        return 2

    clean_env = _build_clean_relaunch_env()
    subprocess.Popen(
        [str(target_exe), "--cleanup-helper"],
        cwd=str(target_exe.parent),
        env=clean_env,
        close_fds=True,
    )
    return 0
