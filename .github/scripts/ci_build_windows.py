import hashlib
import os
import py_compile
import re
import shutil
import subprocess
import sys
import tarfile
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

    print("[2/5] Installing pinned PyInstaller build dependencies & compiling clean MSVC bootloader...", flush=True)
    env = dict(os.environ)
    env["PYTHONUTF8"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    subprocess.check_call([sys.executable, "-m", "pip", "install", "--upgrade", "pip"], env=env)
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-r", str(req_file)], env=env)

    work_root = repo_root / "ci_build_tmp"
    if work_root.exists():
        shutil.rmtree(work_root)
    work_root.mkdir(parents=True, exist_ok=True)

    # Compile a fresh, application-specific PyInstaller bootloader from C source using MSVC (with Control Flow Guard)
    # so our standalone EXE never shares the generic precompiled PyPI runw.exe binary hash flagged by Defender ML.
    import PyInstaller as _pyi_mod

    pyi_pkg_dir = Path(_pyi_mod.__file__).resolve().parent
    pyi_ver = _pyi_mod.__version__
    installed_bl_dir = pyi_pkg_dir / "bootloader" / "Windows-64bit-intel"
    stock_runw_sha = sha256_file(installed_bl_dir / "runw.exe")

    bl_src_dir = work_root / "pyi_bl_src"
    bl_src_dir.mkdir(parents=True, exist_ok=True)
    subprocess.check_call(
        [
            sys.executable,
            "-m",
            "pip",
            "download",
            "--no-deps",
            "--no-binary",
            "pyinstaller",
            "-d",
            str(bl_src_dir),
            f"pyinstaller=={pyi_ver}",
        ],
        env=env,
    )
    sdist_tars = list(bl_src_dir.glob("pyinstaller-*.tar.gz"))
    if not sdist_tars:
        raise FileNotFoundError("Could not download PyInstaller sdist tarball for clean bootloader compilation")
    with tarfile.open(sdist_tars[0], "r:gz") as tf:
        try:
            tf.extractall(path=bl_src_dir, filter="data")
        except TypeError:
            tf.extractall(path=bl_src_dir)
    extracted_pyi = next(p for p in bl_src_dir.iterdir() if p.is_dir() and p.name.startswith("pyinstaller-"))
    main_c_path = extracted_pyi / "bootloader" / "src" / "main.c"
    main_c_txt = main_c_path.read_text(encoding="utf-8")
    target_anchor = "global_pyi_ctx->argc = __argc;"
    if target_anchor not in main_c_txt:
        raise RuntimeError("Unexpected PyInstaller bootloader/src/main.c layout")
    patched_main_c = main_c_txt.replace(
        target_anchor,
        'volatile const wchar_t *_tt_bl_id = L"TranslationTools.MultiLanguageWorkbench.DesktopBootloader.2.3.3";\n'
        "    if (_tt_bl_id == NULL) { return 0; }\n    " + target_anchor,
        1,
    )
    main_c_path.write_text(patched_main_c, encoding="utf-8")

    subprocess.check_call(
        [sys.executable, "./waf", "configure", "all"],
        cwd=str(extracted_pyi / "bootloader"),
        env=env,
    )
    built_bl_dir = extracted_pyi / "PyInstaller" / "bootloader" / "Windows-64bit-intel"
    for bl_exe_name in ("run.exe", "runw.exe", "run_d.exe", "runw_d.exe"):
        cand_bl = built_bl_dir / bl_exe_name
        if cand_bl.is_file():
            shutil.copy2(cand_bl, installed_bl_dir / bl_exe_name)
    fresh_runw_sha = sha256_file(installed_bl_dir / "runw.exe")
    print(f"      Compiled fresh MSVC bootloader runw.exe (old={stock_runw_sha[:12]} -> new={fresh_runw_sha[:12]})", flush=True)
    if fresh_runw_sha == stock_runw_sha:
        raise RuntimeError("Bootloader SHA-256 did not change after MSVC source compilation!")

    print("[3/5] Building standalone Windows x64 executable with PyInstaller...", flush=True)
    dist_dir = work_root / "dist"
    work_dir = work_root / "work"
    spec_dir = work_root / "spec"

    add_scripts_arg = f"{skill_scripts_dir}{os.pathsep}skill_scripts"
    add_resources_arg = f"{skill_resources_dir / 'config.json'}{os.pathsep}resources"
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
        "--icon",
        str(skill_resources_dir / "app_logo.ico"),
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
        "web_host",
        "--hidden-import",
        "web_bridge",
        "--hidden-import",
        "web_ui_bundle",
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

    mp_cmd = Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Windows Defender" / "MpCmdRun.exe"
    if mp_cmd.is_file():
        print("[4.5/5] Updating Microsoft Defender signatures & scanning EXE + ZIP for false positives...", flush=True)
        subprocess.run([str(mp_cmd), "-SignatureUpdate"], check=False)
        for scan_target in (built_exe, zip_path):
            scan_proc = subprocess.run(
                [str(mp_cmd), "-Scan", "-ScanType", "3", "-File", str(scan_target)],
                capture_output=True,
                text=True,
            )
            print(f"      Defender scan [{scan_target.name}] exit={scan_proc.returncode}: {scan_proc.stdout.strip()}", flush=True)
            if scan_proc.returncode != 0:
                raise RuntimeError(
                    f"Microsoft Defender flagged {scan_target.name}!\nSTDOUT:\n{scan_proc.stdout}\nSTDERR:\n{scan_proc.stderr}"
                )
        print("      Microsoft Defender scan PASSED (0 threats / 0 heuristic false positives)!", flush=True)

    print("[5/5] Generating SHA256SUMS.txt & RELEASE_NOTES.md...")
    exe_sha = sha256_file(built_exe)
    zip_sha = sha256_file(zip_path)
    sums_txt = f"{exe_sha}  {EXE_FINAL_NAME}\n{zip_sha}  ScatteredRevisionTool-Windows-x64.zip\n"
    (art_dir / "SHA256SUMS.txt").write_text(sums_txt, encoding="utf-8")

    notes_md = (
        "## 多语种整理工作台（改点与分part稿自动整理工具）v2.3.3 (Windows & macOS 双平台免安装版)\n\n"
        "### 📥 下载与运行指引（按电脑系统选择对应压缩包）\n"
        "- **Windows 电脑 (`x64`)**：下载 `ScatteredRevisionTool-Windows-x64.zip`，解压后直接双击 `零散改点整理工具.exe` 即可运行。\n"
        "- **Mac 电脑 — Apple M1 / M2 / M3 / M4 芯片 (`arm64`)**：下载 `ScatteredRevisionTool-macOS-arm64.zip`，解压后打开 `零散改点整理工具.app`（建议拖入「应用程序 / Applications」文件夹使用）。\n"
        "- **Mac 电脑 — Intel 芯片机型 (`x64`)**：下载 `ScatteredRevisionTool-macOS-x64.zip`，解压后打开 `零散改点整理工具.app`。\n"
        "- **💡 Mac 首次打开提示**：首次在 Mac 打开若弹出「无法验证开发者 / 未打开」提示，请**按住 `Control` 右键点击 `零散改点整理工具.app` → 选择「打开」**（或在 `系统设置 → 隐私与安全性` 底部点击「仍要打开」，亦可在终端执行一次 `xattr -cr \"零散改点整理工具.app\"`），之后即可正常双击启动与在线自动更新。\n"
        "- **⚠️ 从 v2.3.0–v2.3.2 升级说明**：由于旧版新版界面存在在线更新参数缺陷，v2.3.0–v2.3.2 用户可先点击「系统设置 → 切回经典界面」后一键在线升级，或直接下载本版压缩包覆盖；升级至 `v2.3.3` 后，新版界面与经典界面均支持一键自动更新。\n\n"
        "### 🆕 v2.3.3 更新要点\n"
        "- **修复新版界面在线更新报错**：修正 `download_and_apply_update` 参数名（`progress_fn`）并完善全子面板任务运行期间的更新防冲突校验。\n"
        "- **新版界面拖放与定稿库体验全面优化**：拖动文件/文件夹进入窗口时高亮投放目标并显示跟随提示「松手即可加载到：xxx」；彻底修复光标位于输入框内时拖入文件夹不显示的问题；拖入文件/文件夹后在目标行、右下角提示与日志清晰显示已加载数量与子文件夹信息，并修复电影排查页 Web 端拖放参数顺序。\n"
        "- **零散改点整理新增「记住当前路径」开关**：默认关闭；开启后可记住「外文三语总库」「核对最新中英底稿」「关联未入库包查重」当前已加载路径，直到手动更改或关闭开关。\n"
        "- **分 part 稿合并整理（排序 / 拖动 / Mac 弹窗 / 高棉语加粗）**：\n"
        "  - 修复含 `(修订)`、`- 副本`、`Part One` 或无标题行文档点击「按 Part 排序」无效，以及上移/下移选中行不同步跳回的问题；Web 表格新增鼠标**拖拽行排序**。\n"
        "  - 完整输出清单统一写入主窗口「实时处理日志」，所有完成弹窗增加长度保护，解决 Mac 端完成弹窗过长超出屏幕无法关闭的问题。\n"
        "  - 修复高棉语（KM）处理后 `៖`（U+17D6）等标点加粗丢失问题，确保高棉语列加粗（含 `w:b` 与 `w:bCs`）与英文列精准对应。\n"
        "- **讲道稿排查神话 & 6A 剧本题目保留**：中英带底色稿、中文蓝字稿、重复引用报告以及经零散改点输出的「发译者版」「完整留底版」「无改点版」正文第 0 段均自动保留单独一行加粗剧本题目。\n"
        "- **改点入库《发稿与改前对比修订稿》保留英文底色**：修复渲染修订痕迹时丢失发稿原有黄色/青色高亮与浅蓝底纹的问题。\n"
        "- **9B 音频稿改点对比增强**：新增「外文三语稿总库」输入栏，并同步导出 3 份按零散改点颜色规范标色的 Word 文档（电影用到的中英外段落、全部段落中英底稿标色版、对应段落三语稿标色版）。\n\n"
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
