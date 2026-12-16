import hashlib
import json
import os
from pathlib import Path
import platform
import re
import shutil
import ssl
import stat
import subprocess
import sys
import tempfile
import threading
import time
from typing import Callable, Optional, Tuple
import urllib.error
import urllib.parse
import urllib.request
import zipfile

try:
    from security_utils import create_secure_update_stagedir, ed25519_verify
except ImportError:
    create_secure_update_stagedir = None
    ed25519_verify = None  # type: ignore[assignment]

APP_VERSION = "2.2.0"
GITHUB_REPO = "zcnz2026/TranslationTools"

ZIP_ASSET_NAME = "ScatteredRevisionTool-Windows-x64.zip"
MAC_ARM64_ZIP_ASSET_NAME = "ScatteredRevisionTool-macOS-arm64.zip"
MAC_X64_ZIP_ASSET_NAME = "ScatteredRevisionTool-macOS-x64.zip"
MAC_APP_BUNDLE_NAME = "零散改点整理工具.app"
SHA256_ASSET_NAME = "SHA256SUMS.txt"
SHA256_SIG_ASSET_NAME = "SHA256SUMS.txt.sig"
RELEASE_SIGNING_PUBLIC_KEY_HEX = "c95c66f947f8c0480fdfd49584c6964d481a31dc94ddd827354217f45536cd4a"
EXE_ENTRY_NAME = "零散改点整理工具.exe"
HELPER_EXE_SUFFIX = "_update_helper.exe"


def get_platform_zip_asset_name(
    sys_platform: Optional[str] = None,
    machine: Optional[str] = None,
) -> str:
    """Return the GitHub Release ZIP asset filename matching the current OS and CPU architecture."""
    plat = (sys_platform or sys.platform).lower()
    if plat == "darwin":
        arch = (machine or platform.machine() or "").strip().lower()
        if arch in ("arm64", "aarch64"):
            return MAC_ARM64_ZIP_ASSET_NAME
        return MAC_X64_ZIP_ASSET_NAME
    return ZIP_ASSET_NAME

MAX_RELEASE_JSON_BYTES = 2 * 1024 * 1024     # 2 MB upper bound for GitHub release metadata
MAX_UPDATE_ZIP_BYTES = 250 * 1024 * 1024     # 250 MB upper bound for portable ZIP download
MAX_EXTRACTED_EXE_BYTES = 300 * 1024 * 1024  # 300 MB upper bound for extracted EXE

_ALLOWED_EXACT_HOSTS = frozenset({
    "github.com",
    "api.github.com",
    "githubusercontent.com",
})
_ALLOWED_HOST_SUFFIXES = (
    ".github.com",
    ".githubusercontent.com",
)

_SEMVER_RE = re.compile(
    r"^\s*[vV]?(\d+)(?:\.(\d+))?(?:\.(\d+))?(?:\.(\d+))?(?:[-+]([0-9A-Za-z.-]+))?\s*$"
)
_SHA256_LINE_RE = re.compile(r"^([0-9a-fA-F]{64})\s+\*?(.+?)\s*$")

_ARCHIVE_TEMP_PART_PATTERNS = (
    re.compile(r"(?i)^temp\d+_.*\.zip$"),
    re.compile(r"(?i)^rar\$ex"),
    re.compile(r"(?i)^7z[oe][0-9a-f]+"),
    re.compile(r"(?i)^bnz\.[0-9a-f]+"),
    re.compile(r"(?i)^wz[0-9a-f]{4,}$"),
)


def validate_github_https_url(url: str) -> str:
    """Ensure update URLs strictly use HTTPS and belong to GitHub / GitHubUserContent domains."""
    clean = (url or "").strip()
    parsed = urllib.parse.urlsplit(clean)
    host = (parsed.hostname or "").lower().rstrip(".")
    if parsed.scheme != "https" or not host:
        raise ValueError(f"已拦截非安全的更新地址（仅允许 HTTPS GitHub 官方域名）：{url!r}")
    if host not in _ALLOWED_EXACT_HOSTS and not any(host.endswith(sfx) for sfx in _ALLOWED_HOST_SUFFIXES):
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


class _SafeGitHubRedirectHandler(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        resolved_url = urllib.parse.urljoin(req.full_url, newurl)
        validate_github_https_url(resolved_url)
        return super().redirect_request(req, fp, code, msg, headers, resolved_url)


def _build_github_opener(use_system_proxy: bool = True) -> urllib.request.OpenerDirector:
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
        _SafeGitHubRedirectHandler(),
    )


def _open_with_proxy_fallback(req: urllib.request.Request, timeout: float):
    validate_github_https_url(req.full_url)
    try:
        from ai_client import open_url_with_proxy_resilience
        return open_url_with_proxy_resilience(
            req,
            timeout=timeout,
            redirect_handler=_SafeGitHubRedirectHandler(),
        )
    except ImportError:
        pass
    try:
        opener = _build_github_opener(use_system_proxy=True)
        return opener.open(req, timeout=timeout)
    except urllib.error.HTTPError:
        raise
    except urllib.error.URLError:
        opener_direct = _build_github_opener(use_system_proxy=False)
        return opener_direct.open(req, timeout=timeout)


def _user_agent_header(version_str: str = APP_VERSION) -> str:
    v = normalize_version_str(version_str) or APP_VERSION
    return f"ScatteredRevisionTool/{v}"


def check_for_updates(current_version: str = APP_VERSION, timeout: float = 8.0) -> dict:
    """
    Query GitHub Releases API for the latest published release of `GITHUB_REPO`.
    """
    cur_clean = normalize_version_str(current_version or APP_VERSION)
    api_url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
    validate_github_https_url(api_url)

    req = urllib.request.Request(
        api_url,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": _user_agent_header(APP_VERSION),
        },
        method="GET",
    )

    try:
        with _open_with_proxy_fallback(req, timeout=timeout) as resp:
            raw_bytes = resp.read(MAX_RELEASE_JSON_BYTES + 1)
    except urllib.error.HTTPError as he:
        try:
            he.close()
        except Exception:
            pass
        raise RuntimeError(f"检查更新失败：GitHub 接口返回 HTTP {he.code}。") from he
    except Exception as ex:
        raise RuntimeError(f"检查更新失败：无法连接 GitHub 服务器（{str(ex).splitlines()[0]}）。") from ex

    if len(raw_bytes) > MAX_RELEASE_JSON_BYTES:
        raise RuntimeError("检查更新失败：版本元数据体积超出安全上限。")

    data = json.loads(raw_bytes.decode("utf-8"))
    tag_name = str(data.get("tag_name") or "").strip()
    latest_clean = normalize_version_str(tag_name) if tag_name else cur_clean
    release_notes = str(data.get("body") or "").strip()
    html_url = str(data.get("html_url") or f"https://github.com/{GITHUB_REPO}/releases").strip()
    if html_url:
        validate_github_https_url(html_url)

    target_zip_name = get_platform_zip_asset_name()
    zip_url = ""
    sha256_url = ""
    sha256_sig_url = ""
    for asset in data.get("assets") or []:
        if not isinstance(asset, dict):
            continue
        aname = str(asset.get("name") or "").strip()
        dl_url = str(asset.get("browser_download_url") or "").strip()
        if not aname or not dl_url:
            continue
        try:
            validate_github_https_url(dl_url)
        except ValueError:
            continue
        if aname.lower() == target_zip_name.lower():
            zip_url = dl_url
        elif aname.lower() == SHA256_ASSET_NAME.lower():
            sha256_url = dl_url
        elif aname.lower() == SHA256_SIG_ASSET_NAME.lower():
            sha256_sig_url = dl_url

    has_upd = is_newer_version(latest_clean, cur_clean)
    return {
        "has_update": has_upd,
        "current_version": cur_clean,
        "latest_version": latest_clean,
        "release_notes": release_notes,
        "html_url": html_url,
        "asset_name": target_zip_name,
        "zip_url": zip_url,
        "sha256_url": sha256_url,
        "sha256_sig_url": sha256_sig_url,
    }


def _validate_and_extract_exe_from_zip(zip_path: Path, stage_dir: Path) -> Path:
    """
    Validate ZIP entries against Zip Slip & Zip Bomb attacks, and extract ONLY `零散改点整理工具.exe`
    directly into `stage_dir / EXE_ENTRY_NAME`.
    """
    target_info = None
    total_uncompressed = 0

    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            fname = info.filename
            if "\x00" in fname or fname.startswith(("/", "\\")) or ":" in fname:
                raise ValueError(f"更新压缩包含有不安全的路径条目：{fname!r}")
            parts = fname.replace("\\", "/").split("/")
            if ".." in parts:
                raise ValueError(f"检测到 Zip Slip 路径穿越风险，已拦截更新包条目：{fname!r}")
            if info.file_size < 0 or info.file_size > MAX_EXTRACTED_EXE_BYTES:
                raise ValueError(f"更新压缩包内文件体积异常：{fname!r}")
            total_uncompressed += info.file_size
            if total_uncompressed > MAX_EXTRACTED_EXE_BYTES * 2:
                raise ValueError("更新压缩包解压总大小超出安全上限。")

            if not info.is_dir() and parts[-1] == EXE_ENTRY_NAME:
                target_info = info

        if target_info is None:
            raise ValueError(f"更新包中未找到主程序文件：{EXE_ENTRY_NAME}")

        staged_exe = (stage_dir / EXE_ENTRY_NAME).resolve()
        if staged_exe.parent != stage_dir.resolve():
            raise ValueError("提取目标路径校验失败。")

        written = 0
        with zf.open(target_info, "r") as src_fp, open(staged_exe, "wb") as dst_fp:
            while True:
                chunk = src_fp.read(256 * 1024)
                if not chunk:
                    break
                written += len(chunk)
                if written > MAX_EXTRACTED_EXE_BYTES:
                    raise ValueError("主程序解压体积超出安全上限。")
                dst_fp.write(chunk)

    with open(staged_exe, "rb") as f_chk:
        magic = f_chk.read(2)
    if magic != b"MZ":
        raise ValueError("提取的更新程序不是合法的 Windows 可执行文件 (PE MZ)。")

    return staged_exe


def _check_not_running_inside_archive_temp(target_exe: Path) -> None:
    """Detect when a user double-clicked the EXE directly inside WinRAR/7-Zip/Explorer ZIP preview."""
    try:
        resolved = target_exe.resolve()
        temp_root = Path(tempfile.gettempdir()).resolve()
        rel_parts = resolved.relative_to(temp_root).parts
    except Exception:
        return
    for part in rel_parts[:-1]:
        if any(rx.search(part) for rx in _ARCHIVE_TEMP_PART_PATTERNS):
            raise ValueError(
                "检测到您当前是直接在压缩包临时目录中打开的程序！\n"
                "请先将压缩包完整解压到桌面或普通文件夹后再运行软件，否则更新无法写回原压缩包。"
            )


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


def _find_running_macos_app_bundle(exe_path: Path) -> Optional[Path]:
    """Locate the enclosing `.app` bundle path when running frozen on macOS."""
    try:
        resolved = exe_path.resolve()
    except Exception:
        resolved = exe_path
    for p in (resolved, *resolved.parents):
        if p.name.lower().endswith(".app"):
            return p
    return None


def _check_macos_app_writable(app_bundle: Path) -> None:
    s = str(app_bundle)
    if s.startswith("/Volumes/") or "/AppTranslocation/" in s:
        raise ValueError(
            "检测到程序当前在只读磁盘镜像或 macOS 系统隔离临时目录中运行！\n"
            f"请先将「{MAC_APP_BUNDLE_NAME}」拖入「应用程序 (Applications)」或桌面文件夹后再执行自动更新。"
        )


def _validate_and_extract_macos_app_from_zip(zip_path: Path, stage_dir: Path) -> Path:
    """Validate macOS ZIP archive safety (including symlink targets) and extract `零散改点整理工具.app`."""
    total_uncompressed = 0
    max_bundle_bytes = MAX_EXTRACTED_EXE_BYTES * 3
    extract_dir = (stage_dir / "mac_extract").resolve()
    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            fname = info.filename
            if "\x00" in fname or fname.startswith(("/", "\\")) or ":" in fname:
                raise ValueError(f"更新压缩包含有不安全的路径条目：{fname!r}")
            norm_rel = fname.replace("\\", "/")
            parts = norm_rel.split("/")
            if ".." in parts:
                raise ValueError(f"检测到 Zip Slip 路径穿越风险，已拦截更新包条目：{fname!r}")
            if info.file_size < 0 or info.file_size > MAX_EXTRACTED_EXE_BYTES:
                raise ValueError(f"更新压缩包内文件体积异常：{fname!r}")
            total_uncompressed += info.file_size
            if total_uncompressed > max_bundle_bytes:
                raise ValueError("更新压缩包解压总大小超出安全上限。")

            unix_mode = (info.external_attr >> 16) & 0xFFFF
            if stat.S_ISLNK(unix_mode):
                if info.file_size > 4096:
                    raise ValueError(f"更新压缩包内符号链接目标长度异常：{fname!r}")
                with zf.open(info, "r") as lfp:
                    raw_target = lfp.read(4097)
                if len(raw_target) > 4096 or b"\x00" in raw_target:
                    raise ValueError(f"更新压缩包内符号链接目标非法：{fname!r}")
                link_target = raw_target.decode("utf-8", errors="strict").strip()
                if not link_target or link_target.startswith(("/", "\\")) or ":" in link_target:
                    raise ValueError(f"检测到指向外部绝对路径的符号链接，已拦截：{fname!r} -> {link_target!r}")
                entry_parent = Path(*[p for p in parts[:-1] if p and p != "."])
                norm_target = Path(os.path.normpath(str(extract_dir / entry_parent / link_target)))
                if norm_target != extract_dir and extract_dir not in norm_target.parents:
                    raise ValueError(f"检测到符号链接逃逸解压目录风险，已拦截：{fname!r} -> {link_target!r}")

    extract_dir.mkdir(parents=True, exist_ok=True)
    subprocess.run(
        ["/usr/bin/ditto", "-x", "-k", str(zip_path), str(extract_dir)],
        check=True,
        timeout=120,
    )

    for root_w, dirs_w, files_w in os.walk(extract_dir, followlinks=False):
        for entry_nm in (*dirs_w, *files_w):
            cand_p = Path(root_w) / entry_nm
            if cand_p.is_symlink():
                resolved_t = Path(os.path.normpath(str(cand_p.parent / os.readlink(cand_p))))
                if resolved_t != extract_dir and extract_dir not in resolved_t.parents:
                    raise ValueError(f"解压后发现越界符号链接，已中止更新：{cand_p}")

    staged_app = extract_dir / MAC_APP_BUNDLE_NAME
    if not staged_app.is_dir():
        found_apps = list(extract_dir.glob(f"*/{MAC_APP_BUNDLE_NAME}")) + list(extract_dir.glob("*.app"))
        if found_apps:
            staged_app = found_apps[0]
    macos_bin_dir = staged_app / "Contents" / "MacOS"
    if not staged_app.is_dir() or not macos_bin_dir.is_dir():
        raise ValueError(f"macOS 更新包中未找到合法的应用程序包：{MAC_APP_BUNDLE_NAME}")

    try:
        subprocess.run(["/usr/bin/xattr", "-cr", str(staged_app)], check=False, timeout=30)
    except Exception:
        pass
    return staged_app


def download_and_apply_update(
    update_info: dict,
    progress_fn: Optional[Callable[[float, str], None]] = None,
    timeout: float = 30.0,
) -> dict:
    """
    Download release ZIP, strictly enforce SHA-256 verification against `SHA256SUMS.txt`
    (fail-closed), and apply native platform self-update (Windows `.exe` helper or macOS `.app` bundle).
    """
    if not isinstance(update_info, dict):
        raise ValueError("更新信息格式无效。")

    is_macos = sys.platform == "darwin"
    is_frozen = bool(getattr(sys, "frozen", False))
    if is_frozen:
        if is_macos:
            cur_app_chk = _find_running_macos_app_bundle(Path(sys.executable))
            if cur_app_chk is not None:
                _check_macos_app_writable(cur_app_chk)
        else:
            _check_not_running_inside_archive_temp(Path(sys.executable))

    target_zip_name = str(update_info.get("asset_name") or get_platform_zip_asset_name()).strip()
    zip_url = str(update_info.get("zip_url") or "").strip()
    sha256_url = str(update_info.get("sha256_url") or "").strip()
    sha256_sig_url = str(update_info.get("sha256_sig_url") or "").strip()
    html_url = str(update_info.get("html_url") or f"https://github.com/{GITHUB_REPO}/releases").strip()
    latest_ver = normalize_version_str(str(update_info.get("latest_version") or ""))

    if not zip_url:
        plat_label = "macOS" if is_macos else "Windows"
        raise ValueError(f"当前新版本 (v{latest_ver}) 尚未包含 {plat_label} 更新包附件 ({target_zip_name})。")
    if not sha256_url:
        raise ValueError(f"当前新版本 (v{latest_ver}) 缺少官方安全校验文件 ({SHA256_ASSET_NAME})，已拒绝自动更新。")
    if RELEASE_SIGNING_PUBLIC_KEY_HEX and not sha256_sig_url:
        raise ValueError(
            f"当前新版本 (v{latest_ver}) 缺少官方 Ed25519 数字签名文件 ({SHA256_SIG_ASSET_NAME})，已安全拒绝自动更新。"
        )
    validate_github_https_url(zip_url)
    validate_github_https_url(sha256_url)
    if sha256_sig_url:
        validate_github_https_url(sha256_sig_url)
    if html_url:
        validate_github_https_url(html_url)

    if callable(create_secure_update_stagedir):
        stage_dir = create_secure_update_stagedir()
    else:
        stage_dir = Path(tempfile.mkdtemp(prefix="scattered_rev_update_")).resolve()
    zip_path = stage_dir / target_zip_name

    try:
        if progress_fn:
            progress_fn(3.0, "正在获取官方 SHA-256 校验清单与 Ed25519 数字签名...")
        req_sha = urllib.request.Request(
            sha256_url,
            headers={"User-Agent": _user_agent_header(APP_VERSION)},
            method="GET",
        )
        with _open_with_proxy_fallback(req_sha, timeout=timeout) as resp_sha:
            sums_raw = resp_sha.read(65536).decode("utf-8", errors="replace")

        if RELEASE_SIGNING_PUBLIC_KEY_HEX:
            req_sig = urllib.request.Request(
                sha256_sig_url,
                headers={"User-Agent": _user_agent_header(APP_VERSION)},
                method="GET",
            )
            with _open_with_proxy_fallback(req_sig, timeout=timeout) as resp_sig:
                sig_raw = resp_sig.read(8192).decode("utf-8", errors="replace")
            verify_release_sha256sums_signature(sums_raw, sig_raw, latest_ver)

        expected_zip_sha = parse_sha256sums(sums_raw, target_zip_name)
        expected_exe_sha = "" if is_macos else parse_sha256sums(sums_raw, EXE_ENTRY_NAME)
        if not expected_zip_sha:
            raise ValueError(f"SHA256SUMS.txt 中未找到更新包 ({target_zip_name}) 的校验值，已安全中止。")
        if not is_macos and not expected_exe_sha:
            raise ValueError("SHA256SUMS.txt 中未找到主程序的 SHA-256 校验值，已安全中止。")

        if progress_fn:
            progress_fn(6.0, f"正在下载更新包 v{latest_ver} ({target_zip_name})...")

        req_zip = urllib.request.Request(
            zip_url,
            headers={"User-Agent": _user_agent_header(APP_VERSION)},
            method="GET",
        )
        hasher = hashlib.sha256()
        downloaded = 0
        with _open_with_proxy_fallback(req_zip, timeout=timeout) as resp_zip, open(zip_path, "wb") as fp_out:
            cl_header = resp_zip.headers.get("Content-Length", "").strip()
            total_bytes = int(cl_header) if cl_header.isdigit() and int(cl_header) > 0 else 0
            if total_bytes > MAX_UPDATE_ZIP_BYTES:
                raise ValueError("更新包体积超过安全上限，已中止下载。")

            while True:
                chunk = resp_zip.read(65536)
                if not chunk:
                    break
                downloaded += len(chunk)
                if downloaded > MAX_UPDATE_ZIP_BYTES:
                    raise ValueError("更新包下载体积超过安全上限，已中止。")
                fp_out.write(chunk)
                hasher.update(chunk)
                if progress_fn:
                    mb_done = downloaded / (1024 * 1024)
                    if total_bytes > 0:
                        frac = min(1.0, downloaded / total_bytes)
                        mb_tot = total_bytes / (1024 * 1024)
                        progress_fn(
                            6.0 + frac * 76.0,
                            f"正在下载更新包：{mb_done:.1f} / {mb_tot:.1f} MB ({frac * 100:.0f}%)...",
                        )
                    else:
                        approx_frac = min(0.95, downloaded / (20 * 1024 * 1024))
                        progress_fn(6.0 + approx_frac * 76.0, f"正在下载更新包：已下载 {mb_done:.1f} MB...")

        if downloaded == 0:
            raise ValueError("下载的更新包为空文件。")

        actual_zip_sha = hasher.hexdigest().lower()
        if progress_fn:
            progress_fn(85.0, "正在校验更新包完整性与安全性 (SHA-256)...")
        if actual_zip_sha != expected_zip_sha:
            raise ValueError(
                f"更新包 SHA-256 校验失败（期望 {expected_zip_sha[:12]}...，实际 {actual_zip_sha[:12]}...），已中止更新！"
            )

        if is_macos:
            if progress_fn:
                progress_fn(91.0, f"正在解压并验证新版 macOS 应用包 ({MAC_APP_BUNDLE_NAME})...")
            staged_app = _validate_and_extract_macos_app_from_zip(zip_path, stage_dir)
            try:
                zip_path.unlink(missing_ok=True)
            except OSError:
                pass

            cur_app = _find_running_macos_app_bundle(Path(sys.executable)) if is_frozen else None
            if is_frozen and cur_app is not None:
                _check_macos_app_writable(cur_app)
                backup_app = cur_app.with_name(cur_app.name + ".old")
                if progress_fn:
                    progress_fn(96.0, "正在替换本地应用程序包...")
                try:
                    if backup_app.exists():
                        shutil.rmtree(backup_app, ignore_errors=True)
                    shutil.move(str(cur_app), str(backup_app))
                    try:
                        shutil.move(str(staged_app), str(cur_app))
                    except Exception:
                        if backup_app.exists() and not cur_app.exists():
                            shutil.move(str(backup_app), str(cur_app))
                        raise
                    shutil.rmtree(backup_app, ignore_errors=True)
                except PermissionError as pe:
                    raise PermissionError(
                        f"当前应用所在目录（{cur_app.parent}）没有写入权限，无法直接自动替换。\n"
                        "请将应用移至桌面或具有写入权限的文件夹后重试，或点击「打开 GitHub 发布页」手动下载替换。"
                    ) from pe

                shutil.rmtree(stage_dir, ignore_errors=True)
                if progress_fn:
                    progress_fn(100.0, "更新完成，正在启动新版 macOS 应用程序...")
                clean_env = _build_clean_relaunch_env()
                subprocess.Popen(
                    ["/usr/bin/open", "-n", str(cur_app)],
                    env=clean_env,
                    close_fds=True,
                )
                return {
                    "ready_to_restart": True,
                    "staged_exe": str(cur_app),
                    "html_url": html_url,
                }

            if progress_fn:
                progress_fn(100.0, f"当前为源码运行模式，新版 macOS 应用已提取至：{staged_app}")
            return {
                "ready_to_restart": False,
                "staged_exe": str(staged_app),
                "html_url": html_url,
            }

        if progress_fn:
            progress_fn(91.0, f"正在安全提取新版主程序 ({EXE_ENTRY_NAME})...")
        staged_exe = _validate_and_extract_exe_from_zip(zip_path, stage_dir)

        actual_exe_sha = compute_file_sha256(staged_exe)
        if actual_exe_sha != expected_exe_sha:
            raise ValueError("解压后的主程序 SHA-256 校验不匹配，已安全中止更新！")

        try:
            zip_path.unlink(missing_ok=True)
        except OSError:
            pass

        if is_frozen:
            target_exe = Path(sys.executable).resolve()
            helper_exe = target_exe.parent / f"{target_exe.stem}{HELPER_EXE_SUFFIX}"
            if progress_fn:
                progress_fn(96.0, "正在写入新版程序并校验完整性...")
            try:
                shutil.copy2(staged_exe, helper_exe)
            except PermissionError as pe:
                raise PermissionError(
                    f"当前程序所在目录（{target_exe.parent}）需要管理员写入权限，无法直接写入新版本。\n"
                    "请将软件文件夹移至桌面或普通磁盘目录后重试，或点击「打开 GitHub 发布页」手动下载覆盖。"
                ) from pe

            if compute_file_sha256(helper_exe) != expected_exe_sha:
                helper_exe.unlink(missing_ok=True)
                raise ValueError("写入本地目录的新版程序 SHA-256 校验异常，已安全中止。")

            shutil.rmtree(stage_dir, ignore_errors=True)

            if progress_fn:
                progress_fn(99.0, "正在启动新版程序完成自动替换...")
            clean_env = _build_clean_relaunch_env()
            subprocess.Popen(
                [str(helper_exe), "--finish-update", str(target_exe)],
                cwd=str(target_exe.parent),
                env=clean_env,
                close_fds=True,
            )
            if progress_fn:
                progress_fn(100.0, "更新就绪，正在自动重启至新版本...")
            return {
                "ready_to_restart": True,
                "staged_exe": str(helper_exe),
                "html_url": html_url,
            }

        if progress_fn:
            progress_fn(100.0, f"当前为源码运行模式，新版 EXE 已下载提取至：{staged_exe}")
        return {
            "ready_to_restart": False,
            "staged_exe": str(staged_exe),
            "html_url": html_url,
        }
    except Exception:
        shutil.rmtree(stage_dir, ignore_errors=True)
        raise
