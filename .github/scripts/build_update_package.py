"""
生成签名的小更新包（.srtpkg），用来替换谷歌云端上的旧更新包。

第一次使用，先生成签名密钥（只做一次，私钥存在仓库之外）：
    python3 .github/scripts/build_update_package.py keygen

每次发布小更新：
    python3 .github/scripts/build_update_package.py build

发布新的完整安装包之前（更新 BASE_VERSION / BASE_LEVEL 后）：
    python3 .github/scripts/build_update_package.py baseline
"""

import argparse
import ast
import importlib.util
import io
import json
import marshal
import os
from pathlib import Path
import plistlib
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

SCRIPT_DIR = Path(__file__).resolve().parent
REPO_ROOT = SCRIPT_DIR.parents[1]
TOOL_DIR = REPO_ROOT / "零散改点工具"
SKILL_DIR = REPO_ROOT / ".agents" / "skills" / "scattered-revision"
NOTES_FILE = TOOL_DIR / "更新说明.md"
BASELINE_FILE = SCRIPT_DIR / "base_imports.json"
DEFAULT_KEY_FILE = Path.home() / ".scattered_revision_signing" / "update_signing_ed25519.key"
OUTPUT_FILE = REPO_ROOT / "artifact_out" / "scattered-revision-update.srtpkg"
MAC_APP = Path("/Applications/零散改点整理工具.app")
TARGET_PYTHON = (3, 13)  # 必须与打包完整安装包用的 Python 版本一致
EXCLUDED_MODULES = {"launcher"}

sys.path[:0] = [str(SCRIPT_DIR), str(TOOL_DIR)]

import code_patch  # noqa: E402
import release_signer  # noqa: E402
from security_utils import ed25519_public_key_from_seed, ed25519_sign  # noqa: E402

SECRET_RX = re.compile(
    r"(AIza[0-9A-Za-z_-]{16,}|AQ\.[0-9A-Za-z._-]{16,}|ya29\.[0-9A-Za-z._-]{16,}|GOCSPX-[0-9A-Za-z_-]{16,}|"
    r"ed25519-priv:v1:[0-9a-fA-F]{32,}|dpapi:v1:[A-Za-z0-9+/=]{12,}|posix:v1:[A-Za-z0-9+/=:]{12,})"
)


def fail(msg: str) -> None:
    raise SystemExit(f"\n未生成更新包：{msg}")


def source_files() -> dict:
    files = {}
    for folder in (TOOL_DIR, SKILL_DIR / "scripts"):
        for p in sorted(folder.glob("*.py")):
            if p.stem not in EXCLUDED_MODULES:
                files[p.stem] = p
    return files


def collect_imports(files: dict) -> list:
    """功能代码用到的外部模块。安装包里没有打包进去的模块，小更新包不能使用。"""
    found = set()
    for path in files.values():
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
            if isinstance(node, ast.Import):
                found.update(a.name for a in node.names)
            elif isinstance(node, ast.ImportFrom) and node.module and not node.level:
                found.add(node.module)
                if node.module.split(".")[0] not in sys.stdlib_module_names:
                    continue  # 第三方模块是否装在本机不确定，只记录模块名，保证结果一致
                for a in node.names:
                    try:
                        if importlib.util.find_spec(f"{node.module}.{a.name}") is not None:
                            found.add(f"{node.module}.{a.name}")
                    except (ImportError, ValueError, AttributeError):
                        pass
    return sorted(n for n in found if n.split(".")[0] not in files and n.split(".")[0] not in EXCLUDED_MODULES)


def read_notes(version: str) -> str:
    text = NOTES_FILE.read_text(encoding="utf-8") if NOTES_FILE.is_file() else ""
    sections = re.findall(r"^## v(\d+(?:\.\d+)+)[ \t]*\n(.*?)(?=^## v|\Z)", text, re.S | re.M)
    if not any(v == version and body.strip() for v, body in sections):
        fail(f"请先在 {NOTES_FILE.name} 里写上「## v{version}」这一版的更新内容。")
    # 带上完整安装包之后的每一版，跳级更新的人也能看到中间几版改了什么
    base = code_patch.version_key(code_patch.BASE_VERSION)
    return "\n\n".join(
        f"【v{v}】\n{body.strip()}" for v, body in sections if code_patch.version_key(v) > base or v == version
    )


def make_package(files: dict, version: str, notes: str, seed: bytes, min_base: int) -> bytes:
    buf = io.BytesIO()
    manifest = {
        "version": version,
        "min_base": min_base,
        "py_magic": importlib.util.MAGIC_NUMBER.hex(),
        "notes": notes,
    }
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        zf.writestr("manifest.json", json.dumps(manifest, ensure_ascii=False))
        for name, path in files.items():
            code = compile(path.read_bytes(), f"{name}.py", "exec", dont_inherit=True, optimize=0)
            zf.writestr(f"m/{name}.bin", marshal.dumps(code))
        zf.write(SKILL_DIR / "resources" / "config.json", "r/config.json")
    body = buf.getvalue()
    return code_patch.MAGIC + ed25519_sign(seed, code_patch.signing_message(body)) + body


def cmd_keygen(_args) -> None:
    release_signer.cmd_keygen(argparse.Namespace(out=str(DEFAULT_KEY_FILE), force=False))
    print("\n请把上面 PUBLIC_KEY_HEX 后面的公钥填进 code_patch.py 的 UPDATE_PUBLIC_KEY_HEX。")
    print("私钥文件不要发给任何人；请另外备份一份，丢了就只能让所有人重新安装完整安装包。")


def cmd_baseline(_args) -> None:
    data = {
        "base_version": code_patch.BASE_VERSION,
        "base_level": code_patch.BASE_LEVEL,
        "imports": collect_imports(source_files()),
    }
    BASELINE_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    print(f"已记录基础程序 v{data['base_version']} 用到的 {len(data['imports'])} 个系统模块。")


def ensure_target_python(args) -> None:
    if sys.version_info[:2] == TARGET_PYTHON or args.allow_any_python:
        return
    ver = ".".join(map(str, TARGET_PYTHON))
    uv = shutil.which("uv")
    if not uv or os.environ.get("SRT_PY_REEXEC"):
        fail(f"需要 Python {ver}（与安装包一致），当前是 {sys.version.split()[0]}。")
    print(f"改用 Python {ver} 运行（没有的话 uv 会自动下载）...", flush=True)
    env = dict(os.environ, SRT_PY_REEXEC="1")
    raise SystemExit(
        subprocess.call([uv, "run", "--no-project", "--python", ver, str(Path(__file__).resolve()), *sys.argv[1:]], env=env)
    )


def cmd_build(args) -> None:
    ensure_target_python(args)
    import updater

    version = updater.APP_VERSION
    files = source_files()
    if not code_patch.UPDATE_DRIVE_FILE_ID:
        print("提醒：code_patch.py 里还没有填写谷歌云端文件 ID（UPDATE_DRIVE_FILE_ID）。")

    print("[1/4] 检查代码...", flush=True)
    for name, path in files.items():
        if SECRET_RX.search(path.read_text(encoding="utf-8")):
            fail(f"{path.name} 里疑似有密钥。")
    baseline = json.loads(BASELINE_FILE.read_text(encoding="utf-8"))
    if (baseline["base_version"], baseline["base_level"]) != (code_patch.BASE_VERSION, code_patch.BASE_LEVEL):
        fail("基础程序版本已改动，请先运行 baseline，并重新发布完整安装包。")
    new_imports = sorted(set(collect_imports(files)) - set(baseline["imports"]))
    if new_imports:
        fail(
            f"新代码用到了安装包里可能没有的系统模块：{', '.join(new_imports)}。\n"
            "这次需要发布完整安装包（BASE_LEVEL 加 1）。"
        )
    subprocess.check_call([sys.executable, str(TOOL_DIR / "web_ui_bundle.py"), "--check"])
    subprocess.check_call([sys.executable, str(TOOL_DIR / "app_gui.py"), "--self-test"])

    print("[2/4] 生成并签名...", flush=True)
    key_file = Path(args.key_file).expanduser()
    if not key_file.is_file():
        fail(f"找不到签名私钥：{key_file}")
    seed = release_signer._parse_private_seed(key_file.read_text(encoding="utf-8"))
    if ed25519_public_key_from_seed(seed).hex() != code_patch.UPDATE_PUBLIC_KEY_HEX.lower():
        fail("签名私钥与软件里的公钥（UPDATE_PUBLIC_KEY_HEX）不是一对。")
    raw = make_package(files, version, read_notes(version), seed, code_patch.BASE_LEVEL)

    print("[3/4] 重新验签...", flush=True)
    code_patch.parse_package(raw)

    print("[4/4] 用已安装的软件试运行...", flush=True)
    app_bin = Path(args.app) / "Contents" / "MacOS" / "ScatteredRevisionTool"
    app_version = "0.0.0"
    if app_bin.is_file():
        with open(Path(args.app) / "Contents" / "Info.plist", "rb") as fp:
            app_version = str(plistlib.load(fp).get("CFBundleShortVersionString") or app_version)
    if app_bin.is_file() and updater.is_newer_version(code_patch.BASE_VERSION, app_version):
        # 旧版不认识更新包，运行它只会打开软件窗口
        print(f"      已跳过：已安装的是 v{app_version}，装好 v{code_patch.BASE_VERSION} 后才能试运行。")
    elif app_bin.is_file():
        with tempfile.TemporaryDirectory() as td:
            pkg_path, log = Path(td) / "test.srtpkg", Path(td) / "error.log"
            pkg_path.write_bytes(raw)
            env = dict(os.environ, SCATTERED_SELF_TEST_LOG=str(log))
            rc = subprocess.call([str(app_bin), "--self-test-package", str(pkg_path)], env=env, timeout=180)
            if rc != 0:
                print(log.read_text(encoding="utf-8", errors="replace") if log.is_file() else "")
                fail(f"已安装的软件加载这个更新包时自检不通过（代码 {rc}）。")
        print("      通过。")
    else:
        print(f"      已跳过：没有找到 {args.app}")

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT_FILE.write_bytes(raw)
    print(f"\n已生成 v{version} 更新包（{len(raw) / 1048576:.2f} MB）：\n{OUTPUT_FILE}")
    print("下一步：在谷歌云端右键旧的更新包 → 文件信息 → 管理版本 → 上传新版本，选择上面这个文件。")


def main() -> None:
    parser = argparse.ArgumentParser(description="生成签名的小更新包")
    sub = parser.add_subparsers(dest="cmd", required=True)
    sub.add_parser("keygen", help="生成签名密钥（只做一次）").set_defaults(fn=cmd_keygen)
    sub.add_parser("baseline", help="记录完整安装包包含的系统模块").set_defaults(fn=cmd_baseline)
    b = sub.add_parser("build", help="生成更新包")
    b.add_argument("--key-file", default=str(DEFAULT_KEY_FILE))
    b.add_argument("--app", default=str(MAC_APP), help="用来试运行的已安装软件")
    b.add_argument("--allow-any-python", action="store_true", help=argparse.SUPPRESS)
    b.set_defaults(fn=cmd_build)
    args = parser.parse_args()
    args.fn(args)


if __name__ == "__main__":
    main()
