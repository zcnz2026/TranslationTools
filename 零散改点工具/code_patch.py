"""
小更新包（.srtpkg）的验签、保存、加载与自动退回。

安装包 = 基础程序（Python 运行环境 + launcher.py + 本文件 + 一份内置功能代码）。
平时发布只更新功能代码：软件从谷歌云端下载一个约 3 MB 的签名包，存到用户数据目录，
下次启动时由 `boot()` 验签后优先加载；新版启动失败会自动退回上一个可用版本。

文件格式： MAGIC + 64 字节 Ed25519 签名 + ZIP（manifest.json、m/<模块>.bin、r/<资源>）
签名覆盖整个 ZIP 的 SHA-256，版本号写在 ZIP 内，所以内容和版本都不能被改动。
"""

import hashlib
import importlib.abc
import importlib.util
import io
import json
import marshal
import os
from pathlib import Path
import re
import sys
import threading
from typing import Dict, List, Optional
import zipfile

# ---- 发布前必须填写（为空时软件会提示“更新地址尚未设置”，正式打包会直接报错）----
UPDATE_PUBLIC_KEY_HEX = "4f16717320bc42367d4ff9321a0cbb9f946787eb5adde78ddcf98b7df9c20769"  # 签名公钥，由 build_update_package.py keygen 生成
UPDATE_DRIVE_FILE_ID = "1GuerEuaCBhhUL5jk_qnribXUM8P5VKOW"  # 谷歌云端更新包的文件 ID（分享链接 /d/ 后面那一段）

# ---- 基础程序信息：只有重新发布完整安装包时才改 ----
BASE_VERSION = "2.4.0"  # 完整安装包的版本号
BASE_LEVEL = 1  # 基础程序兼容级别；换 Python 版本、新增系统组件时 +1

MAGIC = b"SRTPKG1\n"
SIGN_PREFIX = b"ScatteredRevisionTool-Code-Package-v1\n"
SIG_LEN = 64
MAX_PACKAGE_BYTES = 20 * 1024 * 1024
MAX_UNPACKED_BYTES = 120 * 1024 * 1024
MAX_FAILED_STARTS = 2
STATE_DIR_NAME = "code_updates"

_VERSION_RE = re.compile(r"^\d+(?:\.\d+){1,3}$")
_MODULE_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_]*$")
_STATE_LOCK = threading.Lock()


class PackageError(ValueError):
    """更新包不可用（损坏、被改动或与本机基础程序不兼容）。"""


class NeedsFullInstall(PackageError):
    """更新包本身有效，但基础程序太旧，需要安装完整安装包。"""


def version_key(ver: str) -> tuple:
    nums = [int(x) for x in ver.split(".")]
    return tuple(nums + [0] * (4 - len(nums)))


def signing_message(body: bytes) -> bytes:
    return SIGN_PREFIX + hashlib.sha256(body).hexdigest().encode("ascii")


class CodePackage:
    """已通过验签的更新包。"""

    def __init__(self, raw: bytes, manifest: dict, modules: Dict[str, bytes], resources: Dict[str, bytes]):
        self.raw = raw
        self.manifest = manifest
        self.version: str = manifest["version"]
        self.modules = modules
        self.resources = resources


def parse_package(raw: bytes, public_key_hex: Optional[str] = None) -> CodePackage:
    """先验签，再解析内容；任何一步不符合都抛出 PackageError。"""
    from security_utils import ed25519_verify

    key_hex = UPDATE_PUBLIC_KEY_HEX if public_key_hex is None else public_key_hex
    try:
        pub = bytes.fromhex(key_hex)
    except ValueError:
        pub = b""
    if len(pub) != 32:
        raise PackageError("软件内没有有效的更新签名公钥，已停止更新。")
    if len(raw) > MAX_PACKAGE_BYTES:
        raise PackageError("更新包体积超过上限，已停止更新。")
    if not raw.startswith(MAGIC) or len(raw) <= len(MAGIC) + SIG_LEN:
        raise PackageError("下载到的不是有效的更新包。")
    sig = raw[len(MAGIC) : len(MAGIC) + SIG_LEN]
    body = raw[len(MAGIC) + SIG_LEN :]
    if not ed25519_verify(pub, signing_message(body), sig):
        raise PackageError("更新包签名不正确（可能已损坏或被改动），已停止更新。")

    try:
        modules: Dict[str, bytes] = {}
        resources: Dict[str, bytes] = {}
        with zipfile.ZipFile(io.BytesIO(body)) as zf:
            if sum(i.file_size for i in zf.infolist()) > MAX_UNPACKED_BYTES:
                raise PackageError("更新包解压后体积超过上限，已停止更新。")
            manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
            for name in zf.namelist():
                if name.startswith("m/") and name.endswith(".bin"):
                    mod = name[2:-4]
                    if not _MODULE_RE.match(mod):
                        raise PackageError("更新包内有不合规的模块名。")
                    modules[mod] = zf.read(name)
                elif name.startswith("r/"):
                    resources[name[2:]] = zf.read(name)
        version = manifest["version"]
        manifest["min_base"] = int(manifest["min_base"])
        if not isinstance(version, str) or not _VERSION_RE.match(version) or "app_gui" not in modules:
            raise PackageError("更新包内容不完整。")
    except PackageError:
        raise
    except Exception as ex:
        raise PackageError(f"更新包内容无法读取：{ex}") from ex
    return CodePackage(raw, manifest, modules, resources)


# ---------------- 与本机基础程序的兼容性 ----------------


def runtime_info() -> dict:
    """基础程序信息。运行更新后的代码时，以启动时基础程序记录的为准。"""
    return getattr(sys, "_srt_runtime", None) or {
        "base_level": BASE_LEVEL,
        "base_version": BASE_VERSION,
        "active_version": "",
    }


def check_compatible(pkg: CodePackage) -> None:
    if pkg.manifest["min_base"] > int(runtime_info()["base_level"]):
        raise NeedsFullInstall("这次更新需要重新安装完整安装包。")
    if pkg.manifest.get("py_magic") != importlib.util.MAGIC_NUMBER.hex():
        raise NeedsFullInstall("这次更新与当前安装包的运行环境不匹配，需要重新安装完整安装包。")


# ---------------- 本机保存与状态 ----------------


def state_dir() -> Path:
    from security_utils import get_user_app_data_dir

    d = get_user_app_data_dir() / STATE_DIR_NAME
    d.mkdir(parents=True, exist_ok=True)
    return d


def _atomic_write(path: Path, data: bytes) -> None:
    tmp = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    try:
        with open(tmp, "wb") as fp:
            fp.write(data)
            fp.flush()
            os.fsync(fp.fileno())
        os.replace(tmp, path)
    finally:
        try:
            tmp.unlink()
        except OSError:
            pass


def load_state(root: Path) -> dict:
    try:
        data = json.loads((root / "state.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        data = {}
    if not isinstance(data, dict):
        data = {}

    def _versions(val) -> List[str]:
        return [v for v in (val if isinstance(val, list) else []) if isinstance(v, str) and _VERSION_RE.match(v)]

    starts = data.get("starts")
    return {
        "installed": _versions(data.get("installed")),  # 最新的在最前，最多 2 个
        "bad": _versions(data.get("bad")),
        "starts": {
            k: v for k, v in (starts if isinstance(starts, dict) else {}).items() if isinstance(v, int)
        },
    }


def _save_state(root: Path, state: dict) -> None:
    _atomic_write(root / "state.json", json.dumps(state, ensure_ascii=False, indent=1).encode("utf-8"))


def _package_path(root: Path, version: str) -> Path:
    return root / f"code-{version}.srtpkg"


def install_package(pkg: CodePackage, root: Optional[Path] = None) -> None:
    """保存更新包并设为下次启动使用；保留当前版本用于退回。"""
    check_compatible(pkg)
    root = root or state_dir()
    with _STATE_LOCK:
        _atomic_write(_package_path(root, pkg.version), pkg.raw)
        state = load_state(root)
        # 失败过的版本不能占用“可退回版本”的位置
        keep = [v for v in state["installed"] if v != pkg.version and v not in state["bad"]]
        state["installed"] = [pkg.version] + keep[:1]
        state["bad"] = [v for v in state["bad"] if v != pkg.version]
        state["starts"].pop(pkg.version, None)
        _save_state(root, state)
        wanted = {_package_path(root, v).name for v in state["installed"]}
        for old in root.glob("code-*.srtpkg"):
            if old.name not in wanted:
                try:
                    old.unlink()
                except OSError:
                    pass


def mark_bad(version: str, root: Optional[Path] = None) -> None:
    root = root or state_dir()
    with _STATE_LOCK:
        state = load_state(root)
        if version not in state["bad"]:
            state["bad"] = ([version] + state["bad"])[:10]
        state["starts"].pop(version, None)
        _save_state(root, state)


def mark_healthy(root: Optional[Path] = None) -> None:
    """窗口正常运行后调用：清除本版本的启动失败计数。"""
    version = str(runtime_info().get("active_version") or "")
    if not version:
        return
    runtime_info()["healthy"] = True
    try:
        root = root or state_dir()
        with _STATE_LOCK:
            state = load_state(root)
            if state["starts"].pop(version, None) is not None:
                _save_state(root, state)
    except OSError:
        pass


def was_rolled_back(version: str) -> bool:
    try:
        return version in load_state(state_dir())["bad"]
    except OSError:
        return False


def select_package(root: Path, public_key_hex: Optional[str] = None) -> Optional[CodePackage]:
    """选出本次启动要用的更新包；没有可用的就返回 None（使用安装包内置代码）。"""
    state = load_state(root)
    for version in state["installed"]:
        if version in state["bad"] or version_key(version) <= version_key(BASE_VERSION):
            continue
        if state["starts"].get(version, 0) >= MAX_FAILED_STARTS:
            mark_bad(version, root)
            continue
        try:
            path = _package_path(root, version)
            if path.stat().st_size > MAX_PACKAGE_BYTES:
                continue
            pkg = parse_package(path.read_bytes(), public_key_hex)
            check_compatible(pkg)
        except (OSError, PackageError):
            continue
        if pkg.version == version:
            return pkg
    return None


# ---------------- 加载 ----------------


class PackageFinder(importlib.abc.MetaPathFinder, importlib.abc.Loader):
    """让更新包里的模块优先于安装包内置的同名模块。"""

    def __init__(self, pkg: CodePackage):
        self._modules = pkg.modules
        self._base = Path(getattr(sys, "_MEIPASS", None) or Path(__file__).resolve().parent)

    def find_spec(self, fullname, path=None, target=None):
        if fullname not in self._modules:
            return None
        spec = importlib.util.spec_from_loader(fullname, self, origin=str(self._base / f"{fullname}.py"))
        spec.has_location = True  # 让模块带有 __file__，与内置代码一致
        return spec

    def create_module(self, spec):
        return None

    def exec_module(self, module):
        exec(marshal.loads(self._modules[module.__spec__.name]), module.__dict__)


def activate(pkg: CodePackage) -> None:
    sys._srt_runtime = {
        "base_level": BASE_LEVEL,
        "base_version": BASE_VERSION,
        "active_version": pkg.version,
        "healthy": False,
    }
    sys._srt_patch_resources = dict(pkg.resources)
    sys.meta_path.insert(0, PackageFinder(pkg))
    # 验签时已载入的内置模块要让位给更新包里的版本
    for name in pkg.modules:
        if name != "__main__":
            sys.modules.pop(name, None)


def _relaunch() -> None:
    import subprocess

    exe = Path(sys.executable).resolve()
    env = {
        k: v
        for k, v in os.environ.items()
        if not k.upper().startswith(("_PYI_", "_MEI", "PYINSTALLER_", "TCL_LIBRARY", "TK_LIBRARY"))
    }
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    subprocess.Popen([str(exe), *sys.argv[1:]], env=env, close_fds=True)


def boot() -> None:
    """安装包入口（launcher.py 调用）。"""
    args = sys.argv[1:]
    if len(args) == 2 and args[0] == "--self-test-package":
        # 发布前检查：用真实安装包加载指定更新包并运行自检（仍须通过验签）
        pkg = parse_package(Path(args[1]).read_bytes())
        check_compatible(pkg)
        activate(pkg)
        import app_gui

        sys.exit(app_gui._run_frozen_self_test())

    pkg = None
    root = None
    if not args or args[0] not in ("--self-test", "--finish-update"):
        try:
            root = state_dir()
            pkg = select_package(root)
            if pkg is not None:
                with _STATE_LOCK:
                    state = load_state(root)
                    state["starts"][pkg.version] = state["starts"].get(pkg.version, 0) + 1
                    _save_state(root, state)
        except Exception:
            pkg = None  # 更新目录有问题时，始终能用内置代码启动

    if pkg is None:
        import app_gui

        app_gui.main()
        return

    activate(pkg)
    try:
        import app_gui

        app_gui.main()
    except SystemExit:
        raise
    except BaseException:
        if runtime_info().get("healthy"):
            raise
        mark_bad(pkg.version, root)
        _relaunch()
        sys.exit(1)
