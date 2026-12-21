import hashlib
import os
import py_compile
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

TOOL_DIR_NAME = "\u96f6\u6563\u6539\u70b9\u5de5\u5177"  # 零散改点工具
EXE_FINAL_NAME = "\u96f6\u6563\u6539\u70b9\u6574\u7406\u5de5\u5177.exe"  # 零散改点整理工具.exe
DOC_MANUAL_NAME = "\u4f7f\u7528\u8bf4\u660e.md"  # 使用说明.md

SECRET_RX = re.compile(
    r"(AIza[0-9A-Za-z_-]{16,}|AQ\.[0-9A-Za-z._-]{16,}|ya29\.[0-9A-Za-z._-]{16,}|"
    r"GOCSPX-[0-9A-Za-z_-]{16,}|ed25519-priv:v1:[0-9a-fA-F]{32,}|"
    r"dpapi:v1:[A-Za-z0-9+/=]{12,}|posix:v1:[A-Za-z0-9+/=:]{12,})"
)


def sha256_file(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest().lower()


def main() -> None:
    check_only = "--check-only" in sys.argv
    repo_root = Path(__file__).resolve().parents[2]
    tool_dir = repo_root / TOOL_DIR_NAME
    skill_dir = repo_root / ".agents" / "skills" / "scattered-revision"
    skill_scripts_dir = skill_dir / "scripts"
    skill_resources_dir = skill_dir / "resources"
    req_file = tool_dir / "requirements-build.txt"

    if not tool_dir.is_dir():
        raise FileNotFoundError(f"Tool directory not found: {tool_dir}")
    if not skill_scripts_dir.is_dir():
        raise FileNotFoundError(f"Skill scripts directory not found: {skill_scripts_dir}")

    print("[1/5] Running static syntax, eager-annotation & secret-leak checks...", flush=True)
    py_files = sorted(list(tool_dir.rglob("*.py")) + list(skill_scripts_dir.rglob("*.py")))
    for pf in py_files:
        py_compile.compile(str(pf), doraise=True)
        txt = pf.read_text(encoding="utf-8")
        if SECRET_RX.search(txt):
            raise RuntimeError(f"Hardcoded secret pattern detected in {pf.name}!")
    # Verify all module imports & type annotations resolve cleanly (prevents Python 3.13 vs 3.14+ PEP 649 drift)
    import builtins
    import inspect
    import symtable

    builtin_set = set(dir(builtins))
    sys.path.insert(0, str(tool_dir))
    sys.path.insert(0, str(skill_scripts_dir))
    ann_lib = None
    try:
        import annotationlib as _al  # Python 3.14+
        ann_lib = _al
    except ImportError:
        pass
    for pf in py_files:
        mod = __import__(pf.stem)
        st_top = symtable.symtable(pf.read_text(encoding="utf-8"), str(pf), "exec")
        top_defined = {s.get_name() for s in st_top.get_symbols() if s.is_local() or s.is_imported()}
        mod_globals = set(mod.__dict__.keys()) | top_defined | builtin_set

        def _check_symtable(tbl, enclosing_defs):
            local_defs = set(enclosing_defs)
            for sym in tbl.get_symbols():
                if sym.is_local() or sym.is_parameter() or sym.is_imported() or sym.is_declared_global():
                    if not sym.is_declared_global():
                        local_defs.add(sym.get_name())
            if tbl.get_type() == "function":
                for sym in tbl.get_symbols():
                    nm = sym.get_name()
                    if sym.is_global() and sym.is_referenced() and nm not in mod_globals and nm not in local_defs:
                        raise RuntimeError(
                            f"Undefined global symbol {nm!r} in {pf.name}:{tbl.get_name()} (line {tbl.get_lineno()})"
                        )
            next_defs = local_defs if tbl.get_type() == "function" else enclosing_defs
            for child in tbl.get_children():
                _check_symtable(child, next_defs)

        _check_symtable(st_top, set())
        if ann_lib is not None:
            for _, obj in inspect.getmembers(mod):
                if inspect.isfunction(obj) or inspect.isclass(obj):
                    ann_lib.get_annotations(obj, format=ann_lib.Format.VALUE)
                if inspect.isclass(obj):
                    for _, m in inspect.getmembers(obj, inspect.isfunction):
                        ann_lib.get_annotations(m, format=ann_lib.Format.VALUE)
    print(f"      Passed ({len(py_files)} Python files verified clean).", flush=True)

    if check_only:
        return

    print("[2/5] Installing pinned PyInstaller build dependencies...")
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade", "pip"], env=env)
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", str(req_file)], env=env)

    print("[3/5] Building standalone Windows x64 executable with PyInstaller...")
    work_root = repo_root / "ci_build_tmp"
    if work_root.exists():
        shutil.rmtree(work_root)
    dist_dir = work_root / "dist"
    work_dir = work_root / "work"
    spec_dir = work_root / "spec"

    add_scripts_arg = f"{skill_scripts_dir}{os.pathsep}skill_scripts"
    add_resources_arg = f"{skill_resources_dir}{os.pathsep}resources"
    version_file = tool_dir / "version_info.txt"
    pyi_cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--noupx",
        "--onefile",
        "--windowed",
        "--name",
        "ScatteredRevisionTool",
        "--version-file",
        str(version_file),
        "--distpath",
        str(dist_dir),
        "--workpath",
        str(work_dir),
        "--specpath",
        str(spec_dir),
        "--paths",
        str(tool_dir),
        "--paths",
        str(skill_scripts_dir),
        "--add-data",
        add_scripts_arg,
        "--add-data",
        add_resources_arg,
        "--hidden-import",
        "docx_xml_utils",
        "--hidden-import",
        "library_index",
        "--hidden-import",
        "step1_extract_and_diff",
        "--hidden-import",
        "step1_render_draft",
        "--hidden-import",
        "step2_parse_reviewed",
        "--hidden-import",
        "step2_render_final",
        "--hidden-import",
        "ai_client",
        "--hidden-import",
        "lang_registry",
        "--hidden-import",
        "lang_punct_rules",
        "--hidden-import",
        "security_utils",
        "--hidden-import",
        "word_counter",
        "--hidden-import",
        "win_dnd",
        "--hidden-import",
        "fellowship_processor",
        "--hidden-import",
        "pipeline",
        "--hidden-import",
        "master_sync",
        "--hidden-import",
        "full_article_processor",
        "--hidden-import",
        "recolor_sync",
        "--hidden-import",
        "dedup_checker",
        "--hidden-import",
        "sheets_reader",
        "--hidden-import",
        "library_ingester",
        "--hidden-import",
        "proofread_ingester",
        "--hidden-import",
        "ingest_tab_ui",
        "--hidden-import",
        "corpus_tokens",
        "--hidden-import",
        "quote_checker",
        "--hidden-import",
        "typeset_registrar",
        "--hidden-import",
        "hymn_revision_processor",
        "--hidden-import",
        "hymn_rev_tab_ui",
        "--hidden-import",
        "hymn_base_ingester",
        "--hidden-import",
        "hymn_ingest_tab_ui",
        "--hidden-import",
        "movie_script_processor",
        "--hidden-import",
        "movie_tab_ui",
        "--hidden-import",
        "consistency_checker",
        "--hidden-import",
        "docx_perf_optimizer",
        "--hidden-import",
        "quality_tab_ui",
        "--hidden-import",
        "book_updater",
        "--hidden-import",
        "book_update_tab_ui",
        "--hidden-import",
        "ui_theme",
        "--hidden-import",
        "updater",
        str(tool_dir / "app_gui.py"),
    ]
    subprocess.check_call(pyi_cmd, env=env)

    built_exe = dist_dir / "ScatteredRevisionTool.exe"
    if not built_exe.is_file():
        raise RuntimeError(f"Expected built EXE not found: {built_exe}")

    print("[3.5/5] Verifying frozen EXE self-test (bundled config.json & modules)...", flush=True)
    self_test_log = work_root / "self_test_error.log"
    env_st = dict(env)
    env_st["SCATTERED_SELF_TEST_LOG"] = str(self_test_log)
    try:
        subprocess.run([str(built_exe), "--self-test"], env=env_st, check=True, timeout=60)
    except Exception:
        if self_test_log.is_file():
            print("=== Frozen EXE self-test traceback ===", flush=True)
            print(self_test_log.read_text(encoding="utf-8", errors="replace"), flush=True)
        raise
    print("      Frozen EXE self-test passed!", flush=True)

    print("[4/5] Packaging portable ZIP with UTF-8 filenames...")
    art_dir = repo_root / "artifact_out"
    if art_dir.exists():
        shutil.rmtree(art_dir)
    art_dir.mkdir(parents=True, exist_ok=True)

    zip_path = art_dir / "ScatteredRevisionTool-Windows-x64.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        zf.write(built_exe, arcname=EXE_FINAL_NAME)
        zf.write(tool_dir / "languages.json", arcname="languages.json")
        zf.write(tool_dir / DOC_MANUAL_NAME, arcname=DOC_MANUAL_NAME)
        zf.write(tool_dir / ".env.example", arcname=".env.example")

    print("[5/5] Generating SHA256SUMS.txt & RELEASE_NOTES.md...")
    exe_sha = sha256_file(built_exe)
    zip_sha = sha256_file(zip_path)
    sums_txt = f"{exe_sha}  {EXE_FINAL_NAME}\n{zip_sha}  ScatteredRevisionTool-Windows-x64.zip\n"
    (art_dir / "SHA256SUMS.txt").write_text(sums_txt, encoding="utf-8")

    notes_md = (
        "## 多语种整理工作台（改点与分part稿自动整理工具）v2.2.4 (Windows & macOS 双平台免安装版)\n\n"
        "### 📥 下载与运行指引（按电脑系统选择对应压缩包）\n"
        "- **Windows 电脑 (`x64`)**：下载 `ScatteredRevisionTool-Windows-x64.zip`，解压后直接双击 `零散改点整理工具.exe` 即可运行。\n"
        "- **Mac 电脑 — Apple M1 / M2 / M3 / M4 芯片 (`arm64`)**：下载 `ScatteredRevisionTool-macOS-arm64.zip`，解压后打开 `零散改点整理工具.app`（建议拖入「应用程序 / Applications」文件夹使用）。\n"
        "- **Mac 电脑 — Intel 芯片机型 (`x64`)**：下载 `ScatteredRevisionTool-macOS-x64.zip`，解压后打开 `零散改点整理工具.app`。\n"
        "- **💡 Mac 首次打开提示**：首次在 Mac 打开若弹出「无法验证开发者 / 未打开」提示，请**按住 `Control` 右键点击 `零散改点整理工具.app` → 选择「打开」**（或在 `系统设置 → 隐私与安全性` 底部点击「仍要打开」，亦可在终端执行一次 `xattr -cr \"零散改点整理工具.app\"`），之后即可正常双击启动与在线自动更新。\n"
        "- **⚠️ 升级说明**：Windows 端与 Mac 端用户直接在软件左下角点击「检查软件更新 → 立即更新」即可一键自动升级重启至 `v2.2.4`。\n\n"
        "### 🆕 v2.2.4 更新要点\n"
        "- **全软件视觉统一与进度反馈强化（零业务改动）**：工作区统一升级为浅灰蓝底板 + 纯白卡片分层与四大板块主题色联动顶栏；全部 15 个页面与 11 个子页签统一三级主/次/辅助按钮与高亮分段子页签栏；为「英文字数统计」「密钥池批量测速」「后台建库」新增实时进度条，并为全部子面板补齐动态进度条、百分比与运行耗时读数及彩色语义日志。\n"
        "- **全面恢复原项目与子模块名称**：在线更新版全面恢复「讲道稿排查神话」「电影排查与改编稿（6A 电影剧本排查神话 · 6B 电影剧本圣经匹配 · 9A 排查改编稿神话 · 9B 音频稿改点对比）」「圣经库一致性」「神话段落检查底表 / 全书神话回搜总表」等全部原始项目名称。\n"
        "- **零散改点 & 同步标记目标语颜色**：段内重翻（青色 `RV`）之间仅夹 1 句无改点句子时自动并入青色 `RV`；「同步标记目标语颜色」严格 100% 按第 2 列人工定好的黄/青高亮重标第 3 列外文底色。\n"
        "- **分 part 稿整理/合并**：自动修复表格边框错位行（`gridBefore`/`gridAfter`/`gridSpan`）对齐为标准三列；恢复未勾选「删除全部批注」时的引文批注智能核对（核对一致自动清理、不一致保留）；折叠段中多余连续空格（泰语保留双空格）；修复希腊语、缅甸语等组合音标与跨样式行首前缀的标蓝/加粗同步，默认输出模式设为仅生成单篇合并稿。\n"
        "- **排版组登记改点**：单独成行或段末同字号短出处括号内存在改点时，自动将整条出处（含括号）标黄并整体登记。\n"
        "- **3A 改点返稿入库**：修复发稿第 3 列清空整段重翻时的回写遗漏；`改后/` 输出统一添加 `改后_` 前缀；`入库后自检/` 自动汇总为《提取后_汇总》与《自检对比修订稿_汇总》2 份总表，并新增《改前按发稿提取稿》与《发稿与改前对比修订稿》。\n"
        "- **书籍改点更新 & 导航栏视觉升级**：新增「可选改点表（`.xlsx`/`.csv`）」全书联动替换；复查总表 Sheet 3 新增「截取对应内容」「所在完整内容」两列，快照底表新增 `=IF(EXACT(C2,F2),\"Match\",\"No\")` 公式列；左侧四大功能分组升级独立主题色与层级卡片。\n\n"
        "### ✨ 核心功能模块\n"
        "- **零散改点整理 & 同步标记目标语颜色**：多语种三列 Word（`.docx`）选段对比、自动同步《最新中英底稿》与三语总库、生成英文原生修订痕迹（`<w:ins>`/`<w:del>`）并按精细边界规则同步标记黄（`UP`）/青（`RV`）高亮与字数统计。\n"
        "- **全篇改点整理 & 改点稿查重**：支持按标题列表提取或双文件夹直连逐篇对比，支持四级中文查重与自动过滤无改点篇目。\n"
        "- **改点入库与通读定稿 & 歌词底稿入库**：支持 3A 改点返稿验收与句级无损回写、3B 在线表格（Google Sheets / `.xlsx`）通读定稿精确同步及多语种标点与正则质检。\n"
        "- **分 part 稿合并整理 & 排版组登记改点 & 书籍改点更新**：支持多篇分 Part 表格合并与 50+ 语种字体排版拉齐、改前/改后双文件夹富文本登记表（`.xlsx`/`.docx`）导出，以及多卷单语书引文三步确定性同步与人工复查核对表导出。\n"
        "- **文稿引文排查、选段改点、台词行级对比与术语一致性巡检**：支持蓝色内联引文提取与总库去重定位、带底色选段参照同步、多列台词表格差异对比及跨篇术语一致性与 `.docx` 防卡顿瘦身优化。\n"
    )
    (art_dir / "RELEASE_NOTES.md").write_text(notes_md, encoding="utf-8")
    print(sums_txt.strip())


if __name__ == "__main__":
    main()
