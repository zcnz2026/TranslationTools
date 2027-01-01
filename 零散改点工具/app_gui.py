from __future__ import annotations

import ctypes
from datetime import datetime
import inspect
import json
import os
import queue
import re
import sys
import threading
import time
import traceback
from pathlib import Path

if "--self-test" in sys.argv:
    def _headless_self_test_excepthook(exc_type, exc_value, exc_tb):
        tb_txt = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        log_p = os.environ.get("SCATTERED_SELF_TEST_LOG", "").strip()
        if log_p:
            try:
                Path(log_p).write_text(tb_txt, encoding="utf-8")
            except OSError:
                pass
        try:
            sys.stderr.write(tb_txt)
            sys.stderr.flush()
        except Exception:
            pass
        os._exit(1)

    sys.excepthook = _headless_self_test_excepthook
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import xml.etree.ElementTree as ET
import zipfile

import ui_theme as _ui_theme
from ui_theme import (
    GROUP_PALETTES,
    TAB_TO_GROUP,
    SegmentedNotebookBar,
    ThemedProgressBar,
    apply_workbench_ttk_styles,
    get_group_palette,
    make_primary_button,
    make_secondary_button,
    make_subtle_button,
    make_themed_drop_banner,
    style_semantic_log_widget,
)

from ai_client import (
    API_MODES,
    ROTATION_MODES,
    SUPPORTED_MODELS,
    ApiKeyPool,
    get_shared_key_pool,
    is_allowed_min35_model,
    normalize_allowed_model_id,
    test_all_api_keys,
    test_api_connection,
)
import ai_client as _ai_client_mod

fetch_available_models = getattr(_ai_client_mod, "fetch_available_models", None)
check_network_health = getattr(_ai_client_mod, "check_network_health", None)
set_network_proxy = getattr(_ai_client_mod, "set_network_proxy", None)
normalize_proxy_setting = getattr(_ai_client_mod, "normalize_proxy_setting", None)

try:
    from ai_client import format_friendly_api_error
except ImportError:
    def format_friendly_api_error(ex, total_keys: int = 1) -> str:  # type: ignore[misc]
        lines = str(ex).strip().splitlines()
        return lines[0] if lines else str(ex)

from fellowship_processor import (
    OUTPUT_MODES,
    QUOTE_MODES,
    build_fellowship_output_name,
    extract_fellowship_article_group_key,
    extract_part_num_from_filename,
    find_post_quote_citation_spans,
    inspect_fellowship_docx_quick,
    natural_sort_docx_paths,
    parse_title_and_part,
    run_fellowship_pipeline,
    split_whole_articles_by_reference_parts,
)
import fellowship_processor as _fel_proc_mod
import lang_registry as _lang_reg_mod
from lang_registry import (
    AUTO_COMBO_LABEL,
    DEFAULT_LANGUAGES,
    build_keywords_list,
    detect_lang_code_from_hint,
    find_lang_display_name,
    format_combo_label,
    get_combo_values,
    get_languages_file,
    get_tri_prefix,
    load_languages,
    resolve_combo_to_code,
    save_languages,
)

get_lang_typography = getattr(_lang_reg_mod, "get_lang_typography", None)
_ext_get_prioritized_combo_values = getattr(_lang_reg_mod, "get_prioritized_combo_values", None)
_ext_record_recent_language = getattr(_lang_reg_mod, "record_recent_language", None)

import pipeline as _pipeline_mod

run_oneclick_pipeline = getattr(_pipeline_mod, "run_oneclick_pipeline", None)
run_step2_pipeline = getattr(_pipeline_mod, "run_step2_pipeline", None)
resolve_sc1_input_docx_list = getattr(_pipeline_mod, "resolve_sc1_input_docx_list", None)
ensure_library_index = getattr(_pipeline_mod, "ensure_library_index", None)

try:
    import recolor_sync as _recolor_mod
except ImportError:
    _recolor_mod = None

run_recolor_sync = getattr(_recolor_mod, "run_recolor_sync", None)


def _ensure_recolor_mod() -> None:
    global _recolor_mod, run_recolor_sync
    if _recolor_mod is None or not callable(run_recolor_sync):
        try:
            import importlib

            if _recolor_mod is None:
                import recolor_sync as _rc_loaded

                _recolor_mod = _rc_loaded
            else:
                _recolor_mod = importlib.reload(_recolor_mod)
            run_recolor_sync = getattr(_recolor_mod, "run_recolor_sync", None)
        except ImportError:
            pass

try:
    import master_sync as _master_sync_mod
except ImportError:
    _master_sync_mod = None

sync_pending_with_latest_master = getattr(_master_sync_mod, "sync_pending_with_latest_master", None)

try:
    import full_article_processor as _fa_mod
except ImportError:
    _fa_mod = None

parse_titles_text_or_file = getattr(_fa_mod, "parse_titles_text_or_file", None)
parse_titles_multiline = getattr(_fa_mod, "parse_titles_multiline", None)
refresh_master_index = getattr(_fa_mod, "refresh_master_index", None)
resolve_full_articles = getattr(_fa_mod, "resolve_full_articles", None)
resolve_direct_folder_articles = getattr(_fa_mod, "resolve_direct_folder_articles", None)
run_full_article_pipeline = getattr(_fa_mod, "run_full_article_pipeline", None)

try:
    import dedup_checker as _dd_mod
except ImportError:
    _dd_mod = None

check_and_export_duplicates = getattr(_dd_mod, "check_and_export_duplicates", None)

try:
    import ingest_tab_ui as _ingest_ui_mod
except ImportError:
    _ingest_ui_mod = None

IngestTabPanel = getattr(_ingest_ui_mod, "IngestTabPanel", None)

try:
    import hymn_rev_tab_ui as _hymn_rev_ui_mod
except ImportError:
    _hymn_rev_ui_mod = None

HymnRevisionTabPanel = getattr(_hymn_rev_ui_mod, "HymnRevisionTabPanel", None)

try:
    import hymn_ingest_tab_ui as _hymn_ingest_ui_mod
except ImportError:
    _hymn_ingest_ui_mod = None

HymnBaseIngestTabPanel = getattr(_hymn_ingest_ui_mod, "HymnBaseIngestTabPanel", None)

try:
    import movie_tab_ui as _movie_ui_mod
except ImportError:
    _movie_ui_mod = None

MovieSuiteTabPanel = getattr(_movie_ui_mod, "MovieSuiteTabPanel", None)

try:
    import quality_tab_ui as _quality_ui_mod
except ImportError:
    _quality_ui_mod = None

QualitySuiteTabPanel = getattr(_quality_ui_mod, "QualitySuiteTabPanel", None)

try:
    import foreign_mix_tab_ui as _foreign_mix_ui_mod
except ImportError:
    _foreign_mix_ui_mod = None

ForeignMixTabPanel = getattr(_foreign_mix_ui_mod, "ForeignMixTabPanel", None)

try:
    import book_update_tab_ui as _book_upd_ui_mod
except ImportError:
    _book_upd_ui_mod = None

BookUpdateTabPanel = getattr(_book_upd_ui_mod, "BookUpdateTabPanel", None)

try:
    import quote_checker as _quote_mod
except ImportError:
    _quote_mod = None

run_doc_quotes_pipeline = getattr(_quote_mod, "run_doc_quotes_pipeline", None)
parse_doc_titles_file = getattr(_quote_mod, "parse_doc_titles_file", None)
parse_doc_titles_multiline = getattr(_quote_mod, "parse_doc_titles_multiline", None)
load_bilingual_library_index = getattr(_quote_mod, "load_bilingual_library_index", None)

try:
    import typeset_registrar as _typeset_mod
except ImportError:
    _typeset_mod = None

pair_typeset_folders = getattr(_typeset_mod, "pair_typeset_folders", None)
run_typeset_registration_pipeline = getattr(_typeset_mod, "run_typeset_registration_pipeline", None)


def _ensure_typeset_mod() -> None:
    global _typeset_mod, pair_typeset_folders, run_typeset_registration_pipeline
    if _typeset_mod is None or not callable(run_typeset_registration_pipeline) or not callable(pair_typeset_folders):
        try:
            import importlib

            if _typeset_mod is None:
                import typeset_registrar as _ts_loaded

                _typeset_mod = _ts_loaded
            else:
                _typeset_mod = importlib.reload(_typeset_mod)
            pair_typeset_folders = getattr(_typeset_mod, "pair_typeset_folders", None)
            run_typeset_registration_pipeline = getattr(_typeset_mod, "run_typeset_registration_pipeline", None)
        except ImportError:
            pass


try:
    import updater as _updater_mod
except ImportError:
    _updater_mod = None

try:
    from web_bridge import WorkbenchWebBridge
except ImportError:
    WorkbenchWebBridge = None  # type: ignore[assignment]

RAW_APP_VERSION = "2.4.1"
APP_VERSION = f"v{RAW_APP_VERSION}"
check_for_updates = getattr(_updater_mod, "check_for_updates", None)
download_and_apply_update = getattr(_updater_mod, "download_and_apply_update", None)
cleanup_stale_update_backups = getattr(_updater_mod, "cleanup_stale_update_backups", None)
run_finish_update_mode = getattr(_updater_mod, "run_finish_update_mode", None)

from security_utils import (
    claim_instance_slot,
    cleanup_stale_ephemeral_workdirs,
    dpapi_decrypt_str,
    dpapi_encrypt_str,
    get_user_app_data_dir,
    is_pid_alive,
    load_api_key_from_env,
    open_path_in_os,
    parse_api_keys,
    redact_secrets,
    release_instance_slot,
)
from word_counter import (
    analyze_docx_word_count,
    apply_word_count_filename,
    format_counted_docx_name,
    parse_doc_filename,
)
from win_dnd import WinFileDropManager, create_tk_root

try:
    from win_dnd import summarize_dropped_paths
except ImportError:  # pragma: no cover - older win_dnd
    summarize_dropped_paths = None  # type: ignore[assignment]

UI_FONT_FAMILY = "PingFang SC" if sys.platform == "darwin" else "Microsoft YaHei UI"
MONO_FONT_FAMILY = "Menlo" if sys.platform == "darwin" else "Consolas"


def _ui_pt(pt: int) -> int:
    return pt + 3 if sys.platform == "darwin" else pt


_BUILTIN_FONT_FALLBACKS: dict[str, str] = {
    "FR": "Georgia",
    "PT": "Georgia",
    "ES": "Georgia",
    "IT": "Georgia",
    "TL": "Georgia",
    "RO": "Georgia",
    "BG": "Georgia",
    "PL": "Georgia",
    "PO": "Georgia",
    "GR": "Georgia",
    "SR": "Georgia",
    "HR": "Georgia",
    "NL": "Georgia",
    "HMN": "Georgia",
    "SW": "Georgia",
    "RU": "Times New Roman",
    "ID": "Times New Roman",
    "VI": "Times New Roman",
    "HU": "Times New Roman",
    "MN": "Times New Roman",
    "DE": "Times New Roman",
    "SK": "Times New Roman",
    "UK": "Arial",
    "HI": "Mangal",
    "NE": "Mangal",
    "MY": "Myanmar Text",
    "AR": "Simplified Arabic",
    "TH": "Angsana New",
    "KO": "Malgun Gothic",
    "HE": "FrankRuehl",
    "KM": "Leelawadee UI",
    "LO": "DokChampa",
    "HY": "Noto Sans Armenian",
    "KA": "Sylfaen",
}

_COMMON_STANDARD_FONTS: list[str] = [
    "",
    "Georgia",
    "Times New Roman",
    "Arial",
    "Angsana New",
    "Mangal",
    "Myanmar Text",
    "Simplified Arabic",
    "Malgun Gothic",
    "FrankRuehl",
    "Leelawadee UI",
    "DokChampa",
    "Noto Sans Armenian",
    "Sylfaen",
]


def _call_compatible(fn, *args, **kwargs):
    """Call `fn` forwarding all supported keyword arguments cleanly across module versions."""
    try:
        sig = inspect.signature(fn)
        has_var_kw = any(p.kind == inspect.Parameter.VAR_KEYWORD for p in sig.parameters.values())
        if has_var_kw:
            return fn(*args, **kwargs)
        filtered_kw = {k: v for k, v in kwargs.items() if k in sig.parameters}
        return fn(*args, **filtered_kw)
    except (ValueError, TypeError):
        return fn(*args, **kwargs)


def _resolve_combo_code(text: str, entries: list[dict]) -> str:
    """Resolve combobox label (including `★ ` / `⏱ ` prefixes) cleanly to canonical language code."""
    cleaned = re.sub(r"^[★☆⏱\s]+", "", str(text or "")).strip()
    return resolve_combo_to_code(cleaned, entries)


def get_prioritized_combo_values(
    entries: list[dict],
    recent_codes: list[str] | None = None,
    favorite_codes: list[str] | None = None,
) -> list[str]:
    """Return language combobox items ordered: AUTO -> ★ Favorites -> ⏱ Recent -> Remaining."""
    if callable(_ext_get_prioritized_combo_values):
        return list(
            _call_compatible(
                _ext_get_prioritized_combo_values,
                entries,
                recent_codes=recent_codes,
                favorite_codes=favorite_codes,
            )
        )
    fav_set = {str(c).strip().upper() for c in (favorite_codes or []) if str(c).strip()}
    for e in entries:
        if e.get("favorite"):
            fav_set.add(str(e.get("code", "")).strip().upper())

    by_code = {str(e.get("code", "")).strip().upper(): e for e in entries if str(e.get("code", "")).strip()}
    out: list[str] = [AUTO_COMBO_LABEL]
    listed: set[str] = set()

    # 1. Favorites (preserving entries order)
    for e in entries:
        c = str(e.get("code", "")).strip().upper()
        if c and c in fav_set and c not in listed:
            out.append(f"★ {e['code']} - {e['name']}")
            listed.add(c)

    # 2. Recently used (MRU order, excluding favorites)
    for rc in recent_codes or []:
        c = str(rc or "").strip().upper()
        if not c or c in ("AUTO", "XX") or c in listed:
            continue
        ent = by_code.get(c)
        if ent is not None:
            out.append(f"⏱ {ent['code']} - {ent['name']}")
            listed.add(c)

    # 3. Remaining entries
    for e in entries:
        c = str(e.get("code", "")).strip().upper()
        if c and c not in listed:
            out.append(f"{e['code']} - {e['name']}")
            listed.add(c)

    return out


def record_recent_language(code: str, recent_codes: list[str] | None = None, max_items: int = 5) -> list[str]:
    """Record `code` at head of MRU list (ignoring AUTO/XX/empty), capped at `max_items`."""
    if callable(_ext_record_recent_language):
        return list(_call_compatible(_ext_record_recent_language, code, list(recent_codes or []), max_items=max_items))
    c = re.sub(r"^[★☆⏱\s]+", "", str(code or "")).strip().upper()
    existing = [
        str(x).strip().upper()
        for x in (recent_codes or [])
        if str(x).strip() and str(x).strip().upper() not in ("AUTO", "XX")
    ]
    dedup_existing: list[str] = []
    for x in existing:
        if x not in dedup_existing:
            dedup_existing.append(x)
    if not c or c in ("AUTO", "XX"):
        return dedup_existing[: max(1, int(max_items))]
    updated = [c] + [x for x in dedup_existing if x != c]
    return updated[: max(1, int(max_items))]


def _fallback_parse_titles_multiline(raw_text: str) -> list[str]:
    if callable(parse_titles_multiline):
        return list(parse_titles_multiline(raw_text))
    seen: set[str] = set()
    out: list[str] = []
    for raw_ln in (raw_text or "").splitlines():
        s = raw_ln.strip().strip("\ufeff")
        if not s:
            continue
        if s not in seen:
            seen.add(s)
            out.append(s)
    return out


def _fallback_parse_titles_file(file_path: str | Path) -> list[str]:
    if callable(parse_titles_text_or_file):
        return list(parse_titles_text_or_file(file_path))
    p = Path(file_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到标题文档：{p}")
    if p.suffix.lower() == ".docx":
        import docx_xml_utils as _dxu

        root, _, _ = _dxu.load_docx_xml(p)
        w_ns = f"{{{_dxu.W_URI}}}"
        lines: list[str] = []
        for p_el in root.iter(f"{w_ns}p"):
            txt = "".join(t.text or "" for t in p_el.iter(f"{w_ns}t")).strip()
            if txt:
                lines.append(txt)
        return _fallback_parse_titles_multiline("\n".join(lines))
    raw = p.read_text(encoding="utf-8-sig", errors="replace")
    return _fallback_parse_titles_multiline(raw)


def _clean_single_line_message(raw_obj) -> str:
    raw = str(raw_obj or "").strip()
    if not raw:
        return "未知错误"
    kept = []
    for ln in raw.splitlines():
        s = ln.strip()
        if not s:
            continue
        if s.startswith("Traceback (most recent call last)") or s.startswith('File "'):
            continue
        if s.startswith("{") or s.startswith("}") or s.startswith("]"):
            continue
        if re.match(r'^"[A-Za-z0-9_]+":', s):
            continue
        kept.append(s)
    first = kept[0] if kept else raw.splitlines()[0].strip()
    first = re.sub(r"[:：\s]*\{.*$", "", first).strip()
    return first or "处理异常，请检查文档或配置后重试"


def _format_exception_concise(
    ex: BaseException,
    keys: list[str] | None = None,
    api_related: bool = False,
) -> str:
    secret_list = keys or []
    total_keys = max(1, len(secret_list))
    if isinstance(ex, PermissionError):
        fname = getattr(ex, "filename", None)
        hint = f"（{Path(fname).name}）" if fname else ""
        return redact_secrets(
            f"文件写入受阻{hint}：目标文档可能正在 Word 中打开，请先关闭后重试。",
            extra_secret=secret_list,
        )
    if isinstance(ex, FileNotFoundError):
        return redact_secrets(_clean_single_line_message(ex), extra_secret=secret_list)

    raw = str(ex or "").strip()
    looks_api = (
        api_related
        or hasattr(ex, "http_status")
        or any(
            tok in raw
            for tok in (
                "HTTP ",
                "API Key",
                "API key",
                "api_key",
                "generativelanguage",
                "aiplatform",
                "OAuth2",
                "RESOURCE_EXHAUSTED",
                "UNAVAILABLE",
                "UNAUTHENTICATED",
                "PERMISSION_DENIED",
                "INVALID_ARGUMENT",
                "urlopen error",
                "timed out",
                "SSLError",
                "密钥池",
            )
        )
    )
    if looks_api:
        try:
            friendly = format_friendly_api_error(ex, total_keys=total_keys)
        except TypeError:
            friendly = format_friendly_api_error(ex, total_keys)
        return redact_secrets(_clean_single_line_message(friendly), extra_secret=secret_list)

    return redact_secrets(_clean_single_line_message(ex), extra_secret=secret_list)


def _enable_high_dpi():
    if sys.platform == "win32":
        try:
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
                "TranslationTools.ScatteredRevisionWorkbench.2.3"
            )
        except Exception:
            pass
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def _apply_app_window_icon(root: tk.Tk) -> None:
    try:
        from web_ui_bundle import get_logo_png_b64

        img_256 = tk.PhotoImage(data=get_logo_png_b64(256))
        img_32 = tk.PhotoImage(data=get_logo_png_b64(32))
        img_16 = tk.PhotoImage(data=get_logo_png_b64(16))
        setattr(root, "_app_icon_imgs", (img_256, img_32, img_16))
        root.iconphoto(True, img_256, img_32, img_16)
    except Exception:
        pass


def _app_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        if sys.platform == "darwin":
            return get_user_app_data_dir()
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _env_search_dirs() -> list[Path]:
    dirs = [_app_base_dir()]
    if getattr(sys, "frozen", False) and sys.platform == "darwin":
        try:
            exe_p = Path(sys.executable).resolve()
            for p in exe_p.parents:
                if p.name.lower().endswith(".app") and p.parent not in dirs:
                    dirs.append(p.parent)
                    break
        except Exception:
            pass
    return dirs


SETTINGS_FILE = _app_base_dir() / "app_settings.json"


# ---------------- Tab 1 常用路径历史 (multi-path memory) ----------------

SC1_HISTORY_FIELDS: tuple[str, ...] = ("library_dir", "master_path", "dedup_dir")
SC1_HISTORY_MAX = 12
SC1_HISTORY_SETTINGS_KEY = "sc1_path_history"


def _sc1_path_key(p) -> str:
    """Case/sep-insensitive identity used to de-duplicate remembered paths."""
    s = str(p or "").strip()
    if not s:
        return ""
    try:
        return os.path.normcase(os.path.normpath(s))
    except Exception:
        return s.lower()


def _clean_history_path(p) -> str:
    s = str(p or "").strip().strip('"').strip()
    if not s or len(s) > 1024 or any(ch in s for ch in ("\r", "\n", "\x00")):
        return ""
    return s


def sanitize_sc1_path_history(raw, max_items: int = SC1_HISTORY_MAX) -> dict[str, list[str]]:
    """Validate a persisted `sc1_path_history` payload into {field: [unique non-empty paths, newest first]}."""
    out: dict[str, list[str]] = {f: [] for f in SC1_HISTORY_FIELDS}
    if not isinstance(raw, dict):
        return out
    for field in SC1_HISTORY_FIELDS:
        items = raw.get(field)
        if not isinstance(items, (list, tuple)):
            continue
        seen: set[str] = set()
        for it in items:
            clean = _clean_history_path(it)
            k = _sc1_path_key(clean)
            if clean and k not in seen:
                seen.add(k)
                out[field].append(clean)
            if len(out[field]) >= max_items:
                break
    return out


def push_sc1_path_history(items: list[str], path, max_items: int = SC1_HISTORY_MAX) -> list[str]:
    """Return a new list with `path` moved/inserted at the front (deduplicated, capped)."""
    clean = _clean_history_path(path)
    if not clean:
        return list(items or [])[:max_items]
    k = _sc1_path_key(clean)
    rest = [x for x in (items or []) if _sc1_path_key(x) != k]
    return ([clean] + rest)[:max_items]


def merge_sc1_path_history(ours, disk, removed: dict | None = None, max_items: int = SC1_HISTORY_MAX) -> dict[str, list[str]]:
    """
    Union-merge two windows' path histories: this window's order first, then paths only the other window
    remembered (minus paths this window explicitly deleted). Nothing another window just learned is lost.
    """
    a = sanitize_sc1_path_history(ours, max_items=max_items)
    b = sanitize_sc1_path_history(disk, max_items=max_items)
    out: dict[str, list[str]] = {}
    for field in SC1_HISTORY_FIELDS:
        dead = {_sc1_path_key(x) for x in ((removed or {}).get(field) or ())}
        merged: list[str] = []
        seen: set[str] = set()
        for p in a[field] + b[field]:
            k = _sc1_path_key(p)
            if k in seen or k in dead:
                continue
            seen.add(k)
            merged.append(p)
        out[field] = merged[:max_items]
    return out


_ENC_TOKEN_PREFIXES = ("dpapi:v1:", "posix:v1:")


def _settings_values_equal(a, b) -> bool:
    if a == b:
        return True
    if isinstance(a, str) and isinstance(b, str) and a.startswith(_ENC_TOKEN_PREFIXES) and b.startswith(_ENC_TOKEN_PREFIXES):
        # DPAPI ciphertexts are randomized per call: compare the protected plaintext instead
        try:
            return dpapi_decrypt_str(a) == dpapi_decrypt_str(b)
        except Exception:
            return False
    return False


def merge_settings_for_save(disk: dict, ours: dict, baseline: dict, history_removed: dict | None = None) -> dict:
    """
    Multi-window safe settings merge.
      - keys THIS window changed (vs. what it loaded/last saved = `baseline`) -> this window's value;
      - keys this window did not touch -> keep the latest on-disk value (another window may have changed it);
      - keys only another window added -> kept; keys this window dropped (legacy / cleared) -> dropped;
      - `sc1_path_history` -> union of both windows' histories (minus paths deleted here).
    """
    disk = disk if isinstance(disk, dict) else {}
    baseline = baseline if isinstance(baseline, dict) else {}
    hist_key = SC1_HISTORY_SETTINGS_KEY
    if not disk:
        merged = dict(ours)
    else:
        merged = {}
        for k in list(ours.keys()) + [k for k in disk.keys() if k not in ours]:
            if k == hist_key:
                continue
            if k in ours:
                if k not in baseline or not _settings_values_equal(ours[k], baseline[k]):
                    merged[k] = ours[k]
                elif k in disk:
                    merged[k] = disk[k]
                # else: unchanged here but deleted by another window -> drop
            elif k not in baseline:
                merged[k] = disk[k]
    if hist_key in ours or hist_key in disk:
        merged[hist_key] = merge_sc1_path_history(ours.get(hist_key), disk.get(hist_key), history_removed)
    return merged


def read_settings_file(path: Path) -> dict:
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


class _SettingsFileLock:
    """Tiny cross-process advisory lock (`<settings>.lock`, O_EXCL) with stale-lock recovery."""

    def __init__(self, target: Path, timeout: float = 3.0, stale_after: float = 15.0):
        self.lock_path = Path(str(target) + ".lock")
        self.timeout = timeout
        self.stale_after = stale_after
        self.acquired = False

    def __enter__(self) -> "_SettingsFileLock":
        deadline = time.monotonic() + max(0.0, self.timeout)
        while True:
            try:
                fd = os.open(str(self.lock_path), os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
                try:
                    os.write(fd, str(os.getpid()).encode("ascii"))
                finally:
                    os.close(fd)
                self.acquired = True
                return self
            except FileExistsError:
                if self._is_stale():
                    try:
                        os.unlink(self.lock_path)
                    except OSError:
                        pass
                    continue
            except OSError:
                return self  # read-only dir etc.: proceed best-effort without the lock
            if time.monotonic() >= deadline:
                return self  # never block the UI forever; atomic replace still prevents torn JSON
            time.sleep(0.02)

    def _is_stale(self) -> bool:
        try:
            age = time.time() - os.stat(self.lock_path).st_mtime
            owner = int(self.lock_path.read_text(encoding="ascii", errors="ignore").strip() or 0)
        except (OSError, ValueError):
            return False
        if age > self.stale_after:
            return True
        if owner and owner != os.getpid() and is_pid_alive is not None and not is_pid_alive(owner):
            return True
        return False

    def __exit__(self, *_exc) -> None:
        if self.acquired:
            try:
                os.unlink(self.lock_path)
            except OSError:
                pass
            self.acquired = False


def atomic_write_settings_file(path: Path, cfg: dict) -> None:
    """Write JSON to a sibling temp file, fsync, then `os.replace()` (readers never see a torn file)."""
    path = Path(path)
    tmp = path.with_name(f".{path.name}.{os.getpid()}.{os.urandom(3).hex()}.tmp")
    data = json.dumps(cfg, ensure_ascii=False, indent=2).encode("utf-8")
    fd = os.open(str(tmp), os.O_WRONLY | os.O_CREAT | os.O_EXCL | getattr(os, "O_BINARY", 0), 0o600)
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(data)
            f.flush()
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        last_err: Exception | None = None
        for _ in range(40):
            try:
                os.replace(tmp, path)
                last_err = None
                break
            except PermissionError as ex:  # Windows: target momentarily open by another window's reader
                last_err = ex
                time.sleep(0.025)
        if last_err is not None:
            raise last_err
        if sys.platform != "win32":
            try:
                os.chmod(path, 0o600)
            except OSError:
                pass
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


def save_settings_merged(path: Path, ours: dict, baseline: dict, history_removed: dict | None = None) -> dict:
    """Lock -> read latest on-disk settings -> merge this window's changes -> atomic write. Returns merged dict."""
    path = Path(path)
    with _SettingsFileLock(path):
        disk = read_settings_file(path) if path.exists() else {}
        merged = merge_settings_for_save(disk, ours, baseline, history_removed)
        atomic_write_settings_file(path, merged)
    return merged


# ---------------- 多开工作台 (multi-window) ----------------


def _find_macos_app_bundle(exe: Path) -> Path | None:
    for p in [exe] + list(exe.parents):
        if p.name.lower().endswith(".app"):
            return p
    return None


def build_new_instance_command() -> list[str]:
    """Command line that starts another independent workbench window (frozen EXE / macOS .app / source)."""
    if getattr(sys, "frozen", False):
        exe = Path(sys.executable).resolve()
        if sys.platform == "darwin":
            bundle = _find_macos_app_bundle(exe)
            if bundle is not None:
                return ["open", "-n", str(bundle)]
        return [str(exe)]
    return [sys.executable, str(Path(__file__).resolve())]


def launch_new_workbench_instance() -> "subprocess.Popen":
    import subprocess

    cmd = build_new_instance_command()
    clean_env_fn = getattr(_updater_mod, "_build_clean_relaunch_env", None)
    env = clean_env_fn() if callable(clean_env_fn) else dict(os.environ)
    kwargs: dict = {"cwd": str(_app_base_dir()), "env": env, "close_fds": True}
    if sys.platform == "win32":
        # DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP: fully independent window, no console flash
        kwargs["creationflags"] = 0x00000008 | 0x00000200
        kwargs["stdin"] = subprocess.DEVNULL
        kwargs["stdout"] = subprocess.DEVNULL
        kwargs["stderr"] = subprocess.DEVNULL
    else:
        kwargs["start_new_session"] = True
    return subprocess.Popen(cmd, **kwargs)


class _WinRect(ctypes.Structure):
    _fields_ = [
        ("left", ctypes.c_long),
        ("top", ctypes.c_long),
        ("right", ctypes.c_long),
        ("bottom", ctypes.c_long),
    ]


def _get_work_area(win: tk.Misc) -> tuple[int, int, int, int]:
    """Return (left, top, width, height) of the usable desktop work area excluding the Windows taskbar."""
    if sys.platform == "win32":
        try:
            rect = _WinRect()
            ok = ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0)
            if ok and rect.right > rect.left and rect.bottom > rect.top:
                return (
                    int(rect.left),
                    int(rect.top),
                    int(rect.right - rect.left),
                    int(rect.bottom - rect.top),
                )
        except Exception:
            pass
    sw = max(800, int(win.winfo_screenwidth()))
    sh = max(600, int(win.winfo_screenheight()) - 48)
    return (0, 0, sw, sh)


def _fit_and_center_window(
    win: tk.Wm,
    base_w: int,
    base_h: int,
    min_w: int,
    min_h: int,
    parent: tk.Misc | None = None,
) -> tuple[int, int]:
    """Size `win` adaptively for DPI + required widget metrics and center within the usable work area."""
    win.update_idletasks()
    try:
        dpi = float(win.winfo_fpixels("1i"))
    except Exception:
        dpi = 96.0
    scale = max(1.0, dpi / 96.0)

    work_left, work_top, work_w, work_h = _get_work_area(win)
    avail_w = max(480, work_w - 32)
    avail_h = max(360, work_h - 48)

    req_w = int(win.winfo_reqwidth())
    req_h = int(win.winfo_reqheight())

    w = min(avail_w, max(int(round(base_w * scale)), req_w + 24))
    h = min(avail_h, max(int(round(base_h * scale)), req_h + 20))

    eff_min_w = min(w, min(avail_w, max(int(round(min_w * scale)), min(avail_w, req_w))))
    eff_min_h = min(h, min(avail_h, int(round(min_h * scale))))
    win.minsize(eff_min_w, eff_min_h)

    if parent is not None and parent.winfo_exists():
        try:
            parent.update_idletasks()
            pw = int(parent.winfo_width())
            ph = int(parent.winfo_height())
            if pw > 120 and ph > 120:
                px = int(parent.winfo_rootx()) + (pw - w) // 2
                py = int(parent.winfo_rooty()) + (ph - h) // 2
            else:
                px = work_left + (work_w - w) // 2
                py = work_top + max(8, (avail_h - h) // 2)
        except Exception:
            px = work_left + (work_w - w) // 2
            py = work_top + max(8, (avail_h - h) // 2)
    else:
        px = work_left + (work_w - w) // 2
        py = work_top + max(8, (avail_h - h) // 2)

    max_x = max(work_left + 8, work_left + work_w - w - 16)
    max_y = max(work_top + 8, work_top + work_h - h - 44)
    px = max(work_left + 8, min(px, max_x))
    py = max(work_top + 8, min(py, max_y))

    win.geometry(f"{w}x{h}+{px}+{py}")
    win.update_idletasks()
    return w, h


if sys.platform == "darwin":

    class PrimaryButton(tk.Label):
        """macOS Aqua-safe primary CTA button (tk.Label avoids Aqua white-bezel white-on-white text bug)."""

        _BG_NORMAL = "#2563eb"
        _BG_HOVER = "#1d4ed8"
        _BG_ACTIVE = "#1e40af"
        _BG_DISABLED = "#94a3b8"
        _FG_NORMAL = "#ffffff"
        _FG_DISABLED = "#f1f5f9"

        def __init__(
            self,
            master: tk.Misc,
            text: str = "",
            command=None,
            padx: int = 18,
            pady: int = 6,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            state: str = tk.NORMAL,
            **kwargs,
        ):
            self._command = command
            self._btn_state = tk.DISABLED if str(state).lower() == "disabled" else tk.NORMAL
            self._hovered = False
            self._pressed = False
            for unsupported_key in ("default", "overrelief", "repeatdelay", "repeatinterval"):
                kwargs.pop(unsupported_key, None)
            is_dis = self._btn_state == tk.DISABLED
            init_bg = self._BG_DISABLED if is_dis else self._BG_NORMAL
            init_fg = self._FG_DISABLED if is_dis else self._FG_NORMAL
            super().__init__(
                master,
                text=text,
                font=font,
                bg=init_bg,
                fg=init_fg,
                relief=tk.FLAT,
                bd=0,
                padx=padx,
                pady=pady,
                cursor="arrow" if is_dis else "pointinghand",
                highlightthickness=1,
                highlightbackground=init_bg,
                highlightcolor="#93c5fd",
                takefocus=0 if is_dis else 1,
                **kwargs,
            )
            self.bind("<Enter>", self._on_enter, add="+")
            self.bind("<Leave>", self._on_leave, add="+")
            self.bind("<ButtonPress-1>", self._on_press, add="+")
            self.bind("<ButtonRelease-1>", self._on_release, add="+")
            self.bind("<Return>", self._on_key_activate, add="+")
            self.bind("<space>", self._on_key_activate, add="+")

        def _is_disabled(self) -> bool:
            return str(self._btn_state).lower() == "disabled"

        def _sync_visual_state(self):
            if self._is_disabled():
                super().configure(
                    bg=self._BG_DISABLED,
                    fg=self._FG_DISABLED,
                    highlightbackground=self._BG_DISABLED,
                    cursor="arrow",
                    takefocus=0,
                )
            else:
                if self._pressed and self._hovered:
                    target_bg = self._BG_ACTIVE
                elif self._hovered:
                    target_bg = self._BG_HOVER
                else:
                    target_bg = self._BG_NORMAL
                super().configure(
                    bg=target_bg,
                    fg=self._FG_NORMAL,
                    highlightbackground=target_bg,
                    cursor="pointinghand",
                    takefocus=1,
                )

        def _on_enter(self, _event=None):
            self._hovered = True
            self._sync_visual_state()

        def _on_leave(self, _event=None):
            self._hovered = False
            self._pressed = False
            self._sync_visual_state()

        def _on_press(self, _event=None):
            if not self._is_disabled():
                self._pressed = True
                self._sync_visual_state()

        def _on_release(self, event=None):
            was_pressed = self._pressed
            self._pressed = False
            if self._is_disabled():
                self._sync_visual_state()
                return
            inside = self._hovered
            if event is not None:
                try:
                    inside = 0 <= int(event.x) <= int(self.winfo_width()) and 0 <= int(event.y) <= int(self.winfo_height())
                except Exception:
                    pass
            self._hovered = inside
            self._sync_visual_state()
            if was_pressed and inside and callable(self._command):
                self._command()

        def _on_key_activate(self, _event=None):
            if not self._is_disabled() and callable(self._command):
                self._command()

        def invoke(self):
            if not self._is_disabled() and callable(self._command):
                return self._command()
            return None

        def cget(self, key: str):
            if key == "state":
                return self._btn_state
            if key == "command":
                return self._command
            return super().cget(key)

        def configure(self, cnf=None, **kw):
            merged = {}
            if isinstance(cnf, dict):
                merged.update(cnf)
            merged.update(kw)
            state_changed = False
            if "state" in merged:
                st = merged.pop("state")
                self._btn_state = tk.DISABLED if str(st).lower() == "disabled" else tk.NORMAL
                state_changed = True
            if "command" in merged:
                self._command = merged.pop("command")
            res = super().configure(**merged) if merged else None
            if state_changed:
                self._sync_visual_state()
            return res

        config = configure

        def __setitem__(self, key: str, value):
            self.configure(**{key: value})

else:

    class PrimaryButton(tk.Button):
        """Consistent primary CTA button with crisp CJK width metrics and full hover/focus/active/disabled states."""

        _BG_NORMAL = "#2563eb"
        _BG_HOVER = "#1d4ed8"
        _BG_ACTIVE = "#1e40af"
        _BG_DISABLED = "#94a3b8"
        _FG_NORMAL = "#ffffff"
        _FG_DISABLED = "#f1f5f9"

        def __init__(
            self,
            master: tk.Misc,
            text: str = "",
            command=None,
            padx: int = 18,
            pady: int = 6,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            state: str = tk.NORMAL,
            **kwargs,
        ):
            is_disabled = str(state).lower() == "disabled"
            init_bg = self._BG_DISABLED if is_disabled else self._BG_NORMAL
            init_cursor = "arrow" if is_disabled else "hand2"
            super().__init__(
                master,
                text=text,
                command=command,
                font=font,
                bg=init_bg,
                fg=self._FG_NORMAL,
                activebackground=self._BG_ACTIVE,
                activeforeground=self._FG_NORMAL,
                disabledforeground=self._FG_DISABLED,
                relief=tk.FLAT,
                bd=0,
                padx=padx,
                pady=pady,
                cursor=init_cursor,
                highlightthickness=1,
                highlightbackground=init_bg,
                highlightcolor="#93c5fd",
                state=state,
                **kwargs,
            )
            self._hovered = False
            self.bind("<Enter>", self._on_enter, add="+")
            self.bind("<Leave>", self._on_leave, add="+")

        def _is_disabled(self) -> bool:
            try:
                return str(self.cget("state")).lower() == "disabled"
            except Exception:
                return False

        def _sync_visual_state(self):
            if self._is_disabled():
                super().configure(
                    bg=self._BG_DISABLED,
                    highlightbackground=self._BG_DISABLED,
                    cursor="arrow",
                )
            else:
                target_bg = self._BG_HOVER if self._hovered else self._BG_NORMAL
                super().configure(
                    bg=target_bg,
                    highlightbackground=target_bg,
                    cursor="hand2",
                )

        def _on_enter(self, _event=None):
            self._hovered = True
            if not self._is_disabled():
                super().configure(bg=self._BG_HOVER, highlightbackground=self._BG_HOVER)

        def _on_leave(self, _event=None):
            self._hovered = False
            if not self._is_disabled():
                super().configure(bg=self._BG_NORMAL, highlightbackground=self._BG_NORMAL)

        def configure(self, cnf=None, **kw):
            res = super().configure(cnf, **kw)
            if (isinstance(cnf, dict) and "state" in cnf) or "state" in kw:
                self._sync_visual_state()
            return res

        config = configure

        def __setitem__(self, key: str, value):
            super().__setitem__(key, value)
            if key == "state":
                self._sync_visual_state()


def _make_primary_btn(
    parent: tk.Misc,
    text: str,
    command=None,
    padx: int = 18,
    pady: int = 6,
    font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
    state: str = tk.NORMAL,
    group_key: str = "core",
    **kwargs,
):
    return make_primary_button(
        parent,
        text=text,
        command=command,
        group_key=group_key,
        padx=padx,
        pady=pady,
        font=font,
        state=state,
        **kwargs,
    )


def _make_vertical_paned(
    parent: tk.Misc,
    upper_weight: int = 0,
    lower_weight: int = 1,
    min_top: int = 140,
    min_bottom: int = 120,
) -> tuple[ttk.PanedWindow, ttk.Frame, ttk.Frame]:
    """Create a vertical `ttk.PanedWindow` with DPI-aware minimum top/bottom drag clamping."""
    try:
        scale = max(1.0, float(parent.winfo_fpixels("1i")) / 96.0)
    except Exception:
        scale = 1.0
    eff_min_top = int(round(min_top * scale))
    eff_min_bot = int(round(min_bottom * scale))

    pw = ttk.PanedWindow(parent, orient=tk.VERTICAL)
    pw.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
    upper = ttk.Frame(pw)
    lower = ttk.Frame(pw)
    pw.add(upper, weight=upper_weight)
    pw.add(lower, weight=lower_weight)

    def _clamp_sash(_event=None):
        try:
            total_h = int(pw.winfo_height())
            if total_h <= (eff_min_top + eff_min_bot + 12):
                return
            pos = int(pw.sashpos(0))
            max_pos = total_h - eff_min_bot
            if pos < eff_min_top:
                pw.sashpos(0, eff_min_top)
            elif pos > max_pos:
                pw.sashpos(0, max_pos)
        except Exception:
            pass

    pw.bind("<B1-Motion>", lambda _e: pw.after_idle(_clamp_sash), add="+")
    pw.bind("<ButtonRelease-1>", lambda _e: pw.after_idle(_clamp_sash), add="+")
    return pw, upper, lower


class ApiKeyPoolDialog(tk.Toplevel):
    """Modal dialog for managing an unlimited pool of API keys, channel/encryption settings, and health testing."""

    def __init__(
        self,
        parent: tk.Tk,
        initial_raw_text: str = "",
        rotation_label_var: tk.StringVar | None = None,
        model_id: str = "gemini-3.5-flash-lite",
        api_mode: str = "auto",
        on_save_cb=None,
        api_mode_label_var: tk.StringVar | None = None,
        remember_key_var: tk.BooleanVar | None = None,
    ):
        super().__init__(parent)
        self.withdraw()
        self.title("API 密钥池管理（支持无限个 Key 轮换与报错自动切换）")
        self.transient(parent)

        self.initial_raw_text = initial_raw_text or ""
        init_rot = rotation_label_var.get() if rotation_label_var is not None else ROTATION_MODES[0][0]
        self.rotation_var = tk.StringVar(value=init_rot)
        self._ext_api_mode_var = api_mode_label_var
        self._ext_remember_var = remember_key_var

        init_mode_lbl = API_MODES[0][0]
        if api_mode_label_var is not None and api_mode_label_var.get().strip():
            init_mode_lbl = api_mode_label_var.get().strip()
        else:
            for disp, code in API_MODES:
                if api_mode == code or api_mode == disp:
                    init_mode_lbl = disp
                    break
        self.api_mode_var = tk.StringVar(value=init_mode_lbl)
        self.remember_var = tk.BooleanVar(
            value=bool(remember_key_var.get()) if remember_key_var is not None else True
        )

        self.model_id = model_id
        self.api_mode = api_mode
        self.on_save_cb = on_save_cb

        self.count_var = tk.StringVar(value="当前共识别到 0 个不重复的 API Key")
        self._testing = False
        self._failed_keys_set: set[str] = set()
        self._ui_queue: queue.Queue = queue.Queue()

        self._build_ui()
        if self.initial_raw_text.strip():
            self.editor.insert("1.0", self.initial_raw_text.strip() + "\n")
        self._update_count()
        _fit_and_center_window(self, base_w=780, base_h=580, min_w=680, min_h=480, parent=parent)
        self.deiconify()
        try:
            self.grab_set()
        except tk.TclError:
            pass
        self._poll_ui_queue()

    def _resolve_current_api_mode(self) -> str:
        lbl = self.api_mode_var.get().strip()
        for disp, code in API_MODES:
            if lbl == disp or lbl == code:
                return code
        return self.api_mode or "auto"

    def _build_ui(self):
        wrap = ttk.Frame(self, padding=14)
        wrap.pack(fill=tk.BOTH, expand=True)

        tip = ttk.Label(
            wrap,
            text=(
                "支持填入无限个 API Key（推荐每行 1 个，支持逗号/分号/竖线分隔及 # 备注，自动去重）。\n"
                "可混填 Vertex AI Key (AQ.开头) 与 Gemini Key (AIza开头)；运行中遇超额 (429) 或异常将自动切换下一个 Key。"
            ),
            foreground="#475569",
        )
        tip.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

        # Pack bottom action bar FIRST so bottom buttons NEVER clip at any window height
        btns = ttk.Frame(wrap)
        btns.pack(side=tk.BOTTOM, fill=tk.X)

        self.btn_cancel = ttk.Button(btns, text="取消", command=self.destroy)
        self.btn_cancel.pack(side=tk.RIGHT)
        self.btn_save = _make_primary_btn(btns, text="保存并应用密钥池", group_key="config", command=self._on_save)
        self.btn_save.pack(side=tk.RIGHT, padx=(0, 8))

        self.btn_test_all = make_secondary_button(btns, text="⚡ 批量检测全部 Key", group_key="config", command=self._on_test_all)
        self.btn_test_all.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_prune = make_secondary_button(
            btns, text="一键剔除失效 Key", group_key="core", state=tk.DISABLED, command=self._on_prune_failed
        )
        self.btn_prune.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_clear = make_subtle_button(btns, text="清空输入", command=self._on_clear)
        self.btn_clear.pack(side=tk.LEFT)

        tk.Frame(wrap, bg="#e2e8f0", height=1).pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 10))

        chk_frame = ttk.LabelFrame(wrap, text=f" 批量可用性检测结果（检测模型：{self.model_id}） ", padding=6)
        chk_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 4))

        self.test_prog_var = tk.DoubleVar(value=0.0)
        self.test_pct_var = tk.StringVar(value="检测进度：就绪")
        chk_prog_hdr = ttk.Frame(chk_frame)
        chk_prog_hdr.pack(side=tk.TOP, fill=tk.X, pady=(0, 3))
        ttk.Label(
            chk_prog_hdr,
            textvariable=self.test_pct_var,
            font=(MONO_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#b45309",
        ).pack(side=tk.RIGHT)
        ttk.Label(
            chk_prog_hdr,
            text="多线程并发测速与额度状态实时进度：",
            foreground="#475569",
        ).pack(side=tk.LEFT)
        ThemedProgressBar(
            chk_frame,
            variable=self.test_prog_var,
            maximum=100.0,
            group_key="config",
            height=10,
        ).pack(side=tk.TOP, fill=tk.X, pady=(0, 5))

        self.chk_text = tk.Text(
            chk_frame,
            height=5,
            wrap=tk.WORD,
            font=(UI_FONT_FAMILY, _ui_pt(9)),
            bg="#f8fafc",
            fg="#0f172a",
            relief=tk.SOLID,
            borderwidth=1,
            padx=6,
            pady=4,
        )
        self.chk_text.tag_configure("ok", foreground="#15803d")
        self.chk_text.tag_configure("warn", foreground="#b45309")
        self.chk_text.tag_configure("bad", foreground="#b91c1c")
        self.chk_text.tag_configure("info", foreground="#1d4ed8", font=(UI_FONT_FAMILY, _ui_pt(9), "bold"))
        chk_vsb = ttk.Scrollbar(chk_frame, orient=tk.VERTICAL, command=self.chk_text.yview)
        self.chk_text.configure(yscrollcommand=chk_vsb.set)
        self.chk_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        chk_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.chk_text.insert(
            tk.END,
            "点击下方「批量检测全部 Key」可多线程并发验证所有密钥；「一键剔除失效 Key」仅清理永久无效(401/403)密钥，绝不误删 429/503 有效密钥。\n",
        )

        cfg_box = ttk.Frame(wrap)
        cfg_box.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 8))

        stat_row = ttk.Frame(cfg_box)
        stat_row.pack(fill=tk.X, pady=(0, 6))
        ttk.Checkbutton(
            stat_row,
            text="本机加密记住密钥池 (Windows DPAPI)",
            variable=self.remember_var,
        ).pack(side=tk.RIGHT)
        ttk.Label(
            stat_row,
            textvariable=self.count_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT)

        chan_row = ttk.Frame(cfg_box)
        chan_row.pack(fill=tk.X)
        chan_row.columnconfigure(1, weight=1)
        chan_row.columnconfigure(3, weight=1)

        ttk.Label(chan_row, text="接口通道：").grid(row=0, column=0, sticky=tk.W)
        ttk.Combobox(
            chan_row,
            textvariable=self.api_mode_var,
            values=[m[0] for m in API_MODES],
            state="readonly",
            width=28,
        ).grid(row=0, column=1, sticky=tk.EW, padx=(4, 14))

        ttk.Label(chan_row, text="调度策略：").grid(row=0, column=2, sticky=tk.W)
        ttk.Combobox(
            chan_row,
            textvariable=self.rotation_var,
            values=[m[0] for m in ROTATION_MODES],
            state="readonly",
            width=30,
        ).grid(row=0, column=3, sticky=tk.EW, padx=(4, 0))

        # Pack flexible editor LAST so it smoothly absorbs vertical resize
        ed_frame = ttk.LabelFrame(wrap, text=" 密钥列表（每行 1 个 Key，支持 # 账号备注，数量无上限） ", padding=8)
        ed_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 8))

        hsb = ttk.Scrollbar(ed_frame, orient=tk.HORIZONTAL, command=lambda *a: self.editor.xview(*a))
        hsb.pack(side=tk.BOTTOM, fill=tk.X)

        ed_inner = ttk.Frame(ed_frame)
        ed_inner.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.editor = tk.Text(
            ed_inner,
            height=8,
            wrap=tk.NONE,
            font=(MONO_FONT_FAMILY, _ui_pt(9)),
            bg="#ffffff",
            fg="#0f172a",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=6,
            undo=True,
        )
        vsb = ttk.Scrollbar(ed_inner, orient=tk.VERTICAL, command=self.editor.yview)
        self.editor.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.editor.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.editor.bind("<KeyRelease>", lambda _e: self._update_count())
        self.editor.bind("<<Paste>>", lambda _e: self.after(20, self._update_count))

    def _get_raw_text(self) -> str:
        return self.editor.get("1.0", tk.END).strip()

    def _update_count(self):
        keys = parse_api_keys(self._get_raw_text())
        self.count_var.set(f"当前共识别到 {len(keys)} 个不重复的 API Key")

    def _on_clear(self):
        if self._get_raw_text() and not messagebox.askyesno("确认清空", "确定要清空输入框中的所有 API Key 吗？", parent=self):
            return
        self.editor.delete("1.0", tk.END)
        self._failed_keys_set.clear()
        self.btn_prune.configure(state=tk.DISABLED)
        self._update_count()

    def _poll_ui_queue(self):
        if not self.winfo_exists():
            return
        try:
            while True:
                try:
                    kind, payload = self._ui_queue.get_nowait()
                except queue.Empty:
                    break
                if kind == "line":
                    txt, tag, done_i, tot_i = payload
                    self.btn_test_all.configure(text=f"并发检测中 ({done_i}/{tot_i})...")
                    pct_v = (done_i / max(1, tot_i)) * 100.0
                    self.test_prog_var.set(pct_v)
                    self.test_pct_var.set(f"检测进度：{done_i}/{tot_i} ({int(round(pct_v))}%)")
                    if tag:
                        self.chk_text.insert(tk.END, txt + "\n", tag)
                    else:
                        self.chk_text.insert(tk.END, txt + "\n")
                    self.chk_text.see(tk.END)
                elif kind == "done":
                    summary_txt, prunable_keys = payload
                    self._testing = False
                    self.test_prog_var.set(100.0)
                    self.test_pct_var.set("检测进度：100% ✓")
                    self.btn_test_all.configure(state=tk.NORMAL, text="⚡ 批量检测全部 Key")
                    self._failed_keys_set = set(prunable_keys)
                    self.btn_prune.configure(state=tk.NORMAL if prunable_keys else tk.DISABLED)
                    self.chk_text.insert(tk.END, summary_txt + "\n", "info")
                    self.chk_text.see(tk.END)
        finally:
            if self.winfo_exists():
                self.after(60, self._poll_ui_queue)

    def _on_test_all(self):
        if self._testing:
            return
        keys = parse_api_keys(self._get_raw_text())
        if not keys:
            messagebox.showwarning("提示", "请先输入至少 1 个 API Key。", parent=self)
            return

        eff_mode = self._resolve_current_api_mode()
        workers_n = max(1, min(6, len(keys)))
        self._testing = True
        self._failed_keys_set.clear()
        self.test_prog_var.set(1.0)
        self.test_pct_var.set(f"检测进度：0/{len(keys)} (0%)")
        self.btn_prune.configure(state=tk.DISABLED)
        self.btn_test_all.configure(state=tk.DISABLED, text=f"并发检测中 (0/{len(keys)})...")
        self.chk_text.delete("1.0", tk.END)
        self.chk_text.insert(
            tk.END,
            f"⚡ 启动 {workers_n} 线程并发检测共 {len(keys)} 个 API Key（模型：{self.model_id}）...\n",
            "info",
        )

        def _each(done_i: int, tot: int, item: dict):
            st_k = str(item.get("status_kind") or "")
            if item["ok"] and st_k == "server_busy":
                prefix, tag = "[有效·503繁忙]", "ok"
            elif item["ok"]:
                prefix, tag = "[通过]", "ok"
            elif st_k == "rate_limited":
                prefix, tag = "[有效·429受限]", "warn"
            elif st_k in ("model_not_found", "network_error"):
                prefix, tag = "[非Key故障]", "warn"
            else:
                prefix, tag = "[永久失效]", "bad"
            raw_detail = str(item.get("detail", ""))
            detail = redact_secrets(_clean_single_line_message(raw_detail), extra_secret=keys)
            self._ui_queue.put(("line", (f"[{done_i}/{tot}] {prefix} {item['masked']}：{detail}", tag, done_i, tot)))

        def worker():
            t0 = time.perf_counter()
            try:
                reps = test_all_api_keys(
                    keys,
                    model=self.model_id,
                    api_mode=eff_mode,
                    on_each_cb=_each,
                )
                elapsed = time.perf_counter() - t0
                ok_direct = sum(1 for r in reps if r["ok"] and r.get("status_kind") == "ok")
                ok_busy = sum(1 for r in reps if r["ok"] and r.get("status_kind") == "server_busy")
                rate_cnt = sum(1 for r in reps if not r["ok"] and r.get("status_kind") == "rate_limited")
                prunable_keys = [r["key"] for r in reps if r.get("prunable")]
                other_cnt = len(reps) - ok_direct - ok_busy - rate_cnt - len(prunable_keys)

                segs = [f"✅ 可用 {ok_direct} 个"]
                if ok_busy:
                    segs.append(f"⏳ Key有效(当前模型503繁忙) {ok_busy} 个")
                if rate_cnt:
                    segs.append(f"⚠️ 额度受限(429,已保护不删) {rate_cnt} 个")
                segs.append(f"❌ 永久失效(401/403) {len(prunable_keys)} 个")
                if other_cnt > 0:
                    segs.append(f"网络/模型异常 {other_cnt} 个")
                summary = f"检测完毕（耗时 {elapsed:.1f}s）：" + "  |  ".join(segs) + "。"
                if prunable_keys:
                    summary += f"（点击「一键剔除失效 Key」仅清理永久失效的 {len(prunable_keys)} 个）"
                self._ui_queue.put(("done", (summary, prunable_keys)))
            except Exception as ex:
                safe_err = _format_exception_concise(ex, keys=keys, api_related=True)
                self._ui_queue.put(("line", (f"[失败] 检测出错：{safe_err}", "bad", 0, len(keys))))
                self._ui_queue.put(("done", (f"检测中止：{safe_err}", [])))

        threading.Thread(target=worker, daemon=True).start()


    def _on_prune_failed(self):
        if not self._failed_keys_set:
            return
        raw_lines = self._get_raw_text().splitlines()
        kept_lines = []
        removed_cnt = 0
        seen_good: set[str] = set()

        for raw_line in raw_lines:
            stripped = raw_line.strip()
            if not stripped or stripped.startswith("#"):
                kept_lines.append(raw_line)
                continue
            comment_part = ""
            body = stripped
            if "#" in stripped:
                body, cmt = stripped.split("#", 1)
                comment_part = f"  # {cmt.strip()}"
            tokens = [t.strip().strip("'\"") for t in re.split(r"[\s,，;；|]+", body) if t.strip().strip("'\"")]
            good_tokens = []
            for t in tokens:
                if t in self._failed_keys_set:
                    removed_cnt += 1
                elif t not in seen_good:
                    seen_good.add(t)
                    good_tokens.append(t)
            if good_tokens:
                if len(good_tokens) == 1:
                    kept_lines.append(good_tokens[0] + comment_part)
                else:
                    kept_lines.append(" | ".join(good_tokens) + comment_part)

        self.editor.delete("1.0", tk.END)
        new_txt = "\n".join(kept_lines).strip()
        if new_txt:
            self.editor.insert("1.0", new_txt + "\n")
        self._failed_keys_set.clear()
        self.btn_prune.configure(state=tk.DISABLED)
        self._update_count()
        messagebox.showinfo("清理完成", f"已自动剔除 {removed_cnt} 个检测失败的 API Key！", parent=self)

    def _on_save(self):
        if self._ext_api_mode_var is not None:
            self._ext_api_mode_var.set(self.api_mode_var.get())
        if self._ext_remember_var is not None:
            self._ext_remember_var.set(bool(self.remember_var.get()))
        raw_txt = self._get_raw_text()
        if callable(self.on_save_cb):
            self.on_save_cb(raw_txt, self.rotation_var.get())
        self.destroy()


class LanguageManagerDialog(tk.Toplevel):
    """Modal dialog for viewing, adding, editing, pinning favorite languages, and managing standard fonts."""

    def __init__(
        self,
        parent: tk.Tk,
        entries: list,
        on_saved_callback,
        favorite_codes: list[str] | None = None,
        initial_code: str | None = None,
    ):
        super().__init__(parent)
        self.withdraw()
        self.title("语种库、标准字体与特殊语种字号/行距存档管理")
        self.transient(parent)

        fav_set = {str(c).strip().upper() for c in (favorite_codes or []) if str(c).strip()}
        self.entries = []
        for x in entries:
            item = dict(x)
            code_u = str(item.get("code") or "").strip().upper()
            item["favorite"] = bool(item.get("favorite") or code_u in fav_set)
            self.entries.append(item)
        self.on_saved_callback = on_saved_callback

        self.code_var = tk.StringVar()
        self.name_var = tk.StringVar()
        self.font_var = tk.StringVar()
        self.title_pt_var = tk.StringVar()
        self.body_pt_var = tk.StringVar()
        self.citation_pt_var = tk.StringVar()
        self.line_pt_var = tk.StringVar()
        self.kw_var = tk.StringVar()
        self.fav_var = tk.BooleanVar(value=False)
        self.summary_var = tk.StringVar(value="")

        self._build_ui()
        self._refresh_tree(keep_code=initial_code if initial_code and initial_code != "AUTO" else None)
        if initial_code and initial_code != "AUTO":
            self._on_select_row()
        _fit_and_center_window(self, base_w=920, base_h=630, min_w=780, min_h=520, parent=parent)
        self.deiconify()
        try:
            self.grab_set()
        except tk.TclError:
            pass

    @staticmethod
    def _effective_entry_font(entry: dict) -> str:
        if "font" in entry:
            return str(entry.get("font") or "").strip()
        code = str(entry.get("code") or "").strip().upper()
        return _BUILTIN_FONT_FALLBACKS.get(code, "")

    @staticmethod
    def _is_entry_fav(entry: dict) -> bool:
        return bool(entry.get("favorite"))

    def _build_ui(self):
        wrap = ttk.Frame(self, padding=14)
        wrap.pack(fill=tk.BOTH, expand=True)

        tip = ttk.Label(
            wrap,
            text=(
                "支持将高频语种设为「★ 常用」置顶（与最近使用的语种自动排在所有板块下拉框最上方），配置实时保存在 languages.json 与系统设置中。\n"
                "• 语种代码：用于定稿文件名前缀（如 GR_、TH_、PL_）及自动识别；标准字体留空表示保留原稿第 3 列字体。"
            ),
            foreground="#475569",
        )
        tip.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

        # Pack bottom action bar FIRST so bottom buttons NEVER clip
        btns = ttk.Frame(wrap)
        btns.pack(side=tk.BOTTOM, fill=tk.X)

        ttk.Button(btns, text="关闭", command=self.destroy).pack(side=tk.RIGHT)
        _make_primary_btn(btns, text="新增 / 保存语种", command=self._on_add_or_update).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        self.btn_toggle_fav = ttk.Button(
            btns,
            text="切换选中语种常用置顶",
            command=self._on_toggle_favorite,
        )
        self.btn_toggle_fav.pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(btns, text="删除选中语种", command=self._on_delete).pack(side=tk.LEFT)

        tk.Frame(wrap, bg="#e2e8f0", height=1).pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 10))

        form = ttk.LabelFrame(wrap, text=" 新增 / 修改语种与标准字体（点击上方列表行可直接载入编辑） ", padding=10)
        form.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 4))
        form.columnconfigure(5, weight=1)

        ttk.Label(form, text="语种代码(缩写)：").grid(row=0, column=0, sticky=tk.W, pady=4)
        ttk.Entry(form, textvariable=self.code_var, width=10).grid(row=0, column=1, sticky=tk.W, pady=4, padx=(4, 12))

        ttk.Label(form, text="语种名称(中文)：").grid(row=0, column=2, sticky=tk.W, pady=4)
        ttk.Entry(form, textvariable=self.name_var, width=16).grid(row=0, column=3, sticky=tk.W, pady=4, padx=(4, 12))

        ttk.Label(form, text="标准字体(选填)：").grid(row=0, column=4, sticky=tk.W, pady=4)
        self.font_cb = ttk.Combobox(
            form,
            textvariable=self.font_var,
            values=_COMMON_STANDARD_FONTS,
            width=22,
        )
        self.font_cb.grid(row=0, column=5, sticky=tk.EW, pady=4, padx=4)

        ttk.Label(form, text="自动识别关键词：").grid(row=1, column=0, sticky=tk.W, pady=4)
        ttk.Entry(form, textvariable=self.kw_var).grid(row=1, column=1, columnspan=5, sticky=tk.EW, pady=4, padx=4)

        sz_row = ttk.Frame(form)
        sz_row.grid(row=2, column=0, columnspan=6, sticky=tk.EW, pady=4)
        ttk.Label(sz_row, text="特殊语种参数存档（留空用默认 14 / 12 / 10.5 / 20）：").pack(side=tk.LEFT)
        ttk.Label(sz_row, text="标题pt：").pack(side=tk.LEFT, padx=(6, 2))
        ttk.Entry(sz_row, textvariable=self.title_pt_var, width=6).pack(side=tk.LEFT)
        ttk.Label(sz_row, text="正文pt：").pack(side=tk.LEFT, padx=(10, 2))
        ttk.Entry(sz_row, textvariable=self.body_pt_var, width=6).pack(side=tk.LEFT)
        ttk.Label(sz_row, text="摘自pt：").pack(side=tk.LEFT, padx=(10, 2))
        ttk.Entry(sz_row, textvariable=self.citation_pt_var, width=6).pack(side=tk.LEFT)
        ttk.Label(sz_row, text="行距(磅)：").pack(side=tk.LEFT, padx=(10, 2))
        ttk.Entry(sz_row, textvariable=self.line_pt_var, width=6).pack(side=tk.LEFT)

        fav_row = ttk.Frame(form)
        fav_row.grid(row=3, column=0, columnspan=6, sticky=tk.EW, pady=(2, 0))
        self.chk_fav = ttk.Checkbutton(
            fav_row,
            text="设为常用语种（下拉框置顶）",
            variable=self.fav_var,
        )
        self.chk_fav.pack(side=tk.LEFT, padx=(0, 14))
        ttk.Label(
            fav_row,
            text="多个关键词用逗号分隔（如：波兰语, 波语, 中英波, PO）；标准字体留空则保留原字体",
            foreground="#475569",
        ).pack(side=tk.LEFT)

        tbl_toolbar = ttk.Frame(wrap)
        tbl_toolbar.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        ttk.Button(
            tbl_toolbar,
            text="打开 languages.json",
            style="Compact.TButton",
            command=self._on_open_json,
        ).pack(side=tk.RIGHT)
        ttk.Button(
            tbl_toolbar,
            text="补全内置默认语种",
            style="Compact.TButton",
            command=self._on_merge_defaults,
        ).pack(side=tk.RIGHT, padx=(0, 6))
        ttk.Label(
            tbl_toolbar,
            textvariable=self.summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT)

        tbl_frame = ttk.Frame(wrap)
        tbl_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 8))

        cols = ("fav", "code", "name", "font", "keywords")
        self.tree = ttk.Treeview(tbl_frame, columns=cols, show="headings", selectmode="browse", height=8)
        self.tree.heading("fav", text="常用置顶")
        self.tree.heading("code", text="语种代码 (前缀)")
        self.tree.heading("name", text="语种名称")
        self.tree.heading("font", text="标准字体 (如 Georgia / Angsana New)")
        self.tree.heading("keywords", text="自动识别关键词（目录名 / 文件名包含任一词即可）")

        self.tree.column("fav", width=80, anchor=tk.CENTER)
        self.tree.column("code", width=105, anchor=tk.CENTER)
        self.tree.column("name", width=110, anchor=tk.CENTER)
        self.tree.column("font", width=240, anchor=tk.CENTER)
        self.tree.column("keywords", width=295, anchor=tk.W)
        self.tree.tag_configure("fav_row", foreground="#1d4ed8")

        vsb = ttk.Scrollbar(tbl_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<<TreeviewSelect>>", self._on_select_row)
        self.tree.bind("<Double-1>", lambda _e: self._on_toggle_favorite())

    def _refresh_tree(self, keep_code: str | None = None):
        for item in self.tree.get_children():
            self.tree.delete(item)
        fav_cnt = 0
        select_iid: str | None = None
        for idx, e in enumerate(self.entries):
            is_fav = self._is_entry_fav(e)
            if is_fav:
                fav_cnt += 1
            fav_disp = "★ 常用" if is_fav else "-"
            f_val = self._effective_entry_font(e)
            has_custom_sz = any(e.get(k) is not None for k in ("title_pt", "body_pt", "citation_pt", "line_pt"))
            if has_custom_sz:
                t_pt = e.get("title_pt", 14)
                b_pt = e.get("body_pt", 12)
                c_pt = e.get("citation_pt", 10.5)
                l_pt = e.get("line_pt", 20)
                l_tag = f", 行距{l_pt}pt" if e.get("line_pt") is not None else ""
                base_f = f_val if f_val else "原字体"
                f_disp = f"{base_f} ({t_pt}/{b_pt}/{c_pt}pt{l_tag})"
            else:
                f_disp = f_val if f_val else "（保留原字体）"
            iid = str(idx)
            tags = ("fav_row",) if is_fav else ()
            self.tree.insert(
                "",
                tk.END,
                iid=iid,
                values=(fav_disp, e["code"], e["name"], f_disp, ", ".join(e.get("keywords", []))),
                tags=tags,
            )
            if keep_code and str(e.get("code", "")).upper() == keep_code.upper():
                select_iid = iid
        self.summary_var.set(f"当前共 {len(self.entries)} 个语种  |  已设常用置顶：{fav_cnt} 个（双击行也可快速切换）")
        if select_iid is not None:
            self.tree.selection_set(select_iid)
            self.tree.see(select_iid)

    def _on_select_row(self, _event=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.entries):
            e = self.entries[idx]
            self.code_var.set(e["code"])
            self.name_var.set(e["name"])
            self.font_var.set(self._effective_entry_font(e))
            self.title_pt_var.set("" if e.get("title_pt") is None else str(e.get("title_pt")))
            self.body_pt_var.set("" if e.get("body_pt") is None else str(e.get("body_pt")))
            self.citation_pt_var.set("" if e.get("citation_pt") is None else str(e.get("citation_pt")))
            self.line_pt_var.set("" if e.get("line_pt") is None else str(e.get("line_pt")))
            self.kw_var.set(", ".join(e.get("keywords", [])))
            self.fav_var.set(self._is_entry_fav(e))

    def _on_toggle_favorite(self):
        sel = self.tree.selection()
        target_idx = -1
        if sel:
            cand = int(sel[0])
            if 0 <= cand < len(self.entries):
                target_idx = cand
        elif self.code_var.get().strip():
            code_u = re.sub(r"[^A-Za-z0-9_-]", "", self.code_var.get().strip()).upper()
            for i, e in enumerate(self.entries):
                if str(e.get("code", "")).upper() == code_u:
                    target_idx = i
                    break
        if target_idx < 0:
            messagebox.showinfo("提示", "请先在列表中点击选中一个语种，再切换常用置顶。", parent=self)
            return

        entry = dict(self.entries[target_idx])
        new_fav = not self._is_entry_fav(entry)
        entry["favorite"] = new_fav
        self.entries[target_idx] = entry
        self.fav_var.set(new_fav)
        save_languages(self.entries)
        self._refresh_tree(keep_code=entry["code"])
        self.on_saved_callback(self.entries, selected_code=None)

    def _on_add_or_update(self):
        raw_code = re.sub(r"[^A-Za-z0-9_-]", "", self.code_var.get().strip()).upper()
        name = self.name_var.get().strip()
        font_val = self.font_var.get().strip()
        is_fav = bool(self.fav_var.get())
        if not raw_code or raw_code == "AUTO":
            messagebox.showwarning("提示", "请填写有效的英文语种代码（例如 TH、NL、SR，不能为 AUTO）。", parent=self)
            return
        if not name:
            messagebox.showwarning("提示", "请填写语种中文名称（例如 泰语、塞尔维亚语）。", parent=self)
            return

        kws = build_keywords_list(name, self.kw_var.get())

        custom_pts: dict = {}
        for pt_key, var_obj, lbl_cn in (
            ("title_pt", self.title_pt_var, "标题字号"),
            ("body_pt", self.body_pt_var, "正文字号"),
            ("citation_pt", self.citation_pt_var, "摘自字号"),
            ("line_pt", self.line_pt_var, "行距磅数"),
        ):
            raw_s = var_obj.get().strip()
            if raw_s:
                try:
                    val_f = float(raw_s)
                    if val_f <= 0 or val_f > 72:
                        raise ValueError()
                    custom_pts[pt_key] = int(val_f) if val_f.is_integer() else val_f
                except ValueError:
                    messagebox.showwarning("提示", f"「{lbl_cn}」请输入大于 0 的数字（或留空使用默认值）。", parent=self)
                    return

        updated = False
        for i, e in enumerate(self.entries):
            if e["code"] == raw_code:
                merged_entry = dict(e)
                for rm_k in ("title_pt", "body_pt", "citation_pt", "line_pt"):
                    merged_entry.pop(rm_k, None)
                merged_entry.update(
                    {
                        "code": raw_code,
                        "name": name,
                        "keywords": kws,
                        "font": font_val,
                        "favorite": is_fav,
                        **custom_pts,
                    }
                )
                self.entries[i] = merged_entry
                updated = True
                break
        if not updated:
            self.entries.insert(
                0,
                {
                    "code": raw_code,
                    "name": name,
                    "keywords": kws,
                    "font": font_val,
                    "favorite": is_fav,
                    **custom_pts,
                },
            )

        save_languages(self.entries)
        self._refresh_tree(keep_code=raw_code)
        self.on_saved_callback(self.entries, selected_code=raw_code)
        action_str = "已更新" if updated else "已新增"
        font_disp = font_val or "保留原稿字体"
        fav_disp = "★ 常用置顶" if is_fav else "普通排序"
        messagebox.showinfo(
            "保存成功",
            f"{action_str}语种：{raw_code} - {name}（{fav_disp}）\n标准字体：{font_disp}\n识别关键词：{', '.join(kws)}",
            parent=self,
        )

    def _on_delete(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先在列表中选中要删除的语种。", parent=self)
            return
        idx = int(sel[0])
        e = self.entries[idx]
        if not messagebox.askyesno("确认删除", f"确定要从列表中移除【{e['code']} - {e['name']}】吗？", parent=self):
            return
        self.entries.pop(idx)
        save_languages(self.entries)
        self._refresh_tree()
        self.on_saved_callback(self.entries, selected_code=None)

    def _on_merge_defaults(self):
        existing_by_code = {e["code"]: e for e in self.entries}
        added = 0
        backfilled = 0
        for d in DEFAULT_LANGUAGES:
            code = d["code"]
            if code not in existing_by_code:
                entry_copy = dict(d)
                if "font" not in entry_copy:
                    entry_copy["font"] = _BUILTIN_FONT_FALLBACKS.get(code, "")
                entry_copy.setdefault("favorite", False)
                self.entries.append(entry_copy)
                added += 1
            else:
                cur = existing_by_code[code]
                def_font = d.get("font", _BUILTIN_FONT_FALLBACKS.get(code, ""))
                if not cur.get("font") and def_font:
                    cur["font"] = def_font
                    backfilled += 1
                for k_pt in ("title_pt", "body_pt", "citation_pt"):
                    if k_pt in d and k_pt not in cur:
                        cur[k_pt] = d[k_pt]
        save_languages(self.entries)
        self._refresh_tree()
        self.on_saved_callback(self.entries, selected_code=None)
        messagebox.showinfo(
            "完成",
            f"已补全 {added} 个内置语种，同步补齐 {backfilled} 项默认标准字体（您自定义的语种、常用置顶与字体均保留）。",
            parent=self,
        )

    def _on_open_json(self):
        p = get_languages_file().resolve()
        if not p.exists():
            save_languages(self.entries)
        if p.is_file() and p.suffix.lower() == ".json":
            open_path_in_os(p)


LangManagerDialog = LanguageManagerDialog


class AmbiguousArticleDialog(tk.Toplevel):
    """Modal disambiguation dialog when a full-article title query (e.g. '第一篇') matches multiple chapters."""

    def __init__(self, parent: tk.Tk, ambiguous_items: list[dict], resolved_count: int = 0):
        super().__init__(parent)
        self.withdraw()
        self.title("多篇同名标题选择确认（请勾选本次需要提取对比的具体篇目）")
        self.transient(parent)

        self.ambiguous_items = ambiguous_items or []
        self.resolved_count = resolved_count
        self.selected_candidates: list[dict] = []
        self.cancelled: bool = True

        self._cand_records: list[tuple[tk.BooleanVar, dict, str]] = []
        self.count_var = tk.StringVar(value="当前已勾选 0 篇候选篇目")

        self._build_ui()
        self._update_count()
        self.protocol("WM_DELETE_WINDOW", self._on_cancel)
        _fit_and_center_window(self, base_w=820, base_h=560, min_w=700, min_h=440, parent=parent)
        self.deiconify()
        try:
            self.grab_set()
        except tk.TclError:
            pass

    @staticmethod
    def _format_candidate_label(cand: dict) -> str:
        disp = str(cand.get("display_label") or "").strip()
        if disp:
            return disp
        parts = []
        master_f = cand.get("master_rel_path") or cand.get("master_file") or ""
        if master_f:
            parts.append(f"[{Path(str(master_f)).name}]")
        vol = str(cand.get("volume_title") or cand.get("section_path") or "").strip()
        if vol:
            parts.append(vol)
        cn_t = str(cand.get("cn_title") or cand.get("title") or "").strip()
        if cn_t:
            parts.append(cn_t)
        en_t = str(cand.get("en_title") or "").strip()
        if en_t:
            parts.append(f"({en_t})")
        rc = cand.get("row_count")
        if rc is not None:
            parts.append(f"— 共 {rc} 行")
        return " / ".join(parts) if parts else str(cand)

    def _build_ui(self):
        wrap = ttk.Frame(self, padding=14)
        wrap.pack(fill=tk.BOTH, expand=True)

        extra_note = (
            f"（另有 {self.resolved_count} 篇唯一命中的标题已自动就绪）" if self.resolved_count > 0 else ""
        )
        ttk.Label(
            wrap,
            text=(
                f"检测到以下搜索标题在中英底稿目录中对应多篇不同卷/分部的同名篇目{extra_note}。\n"
                "请勾选您本次实际需要提取对比的篇目（支持单选或多选），确认后将逐篇独立导出完整版与仅改点版："
            ),
            foreground="#0f172a",
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
        ).pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

        # Pack bottom action bar FIRST so bottom buttons NEVER clip
        bot = ttk.Frame(wrap)
        bot.pack(side=tk.BOTTOM, fill=tk.X)

        ttk.Button(bot, text="取消任务", command=self._on_cancel).pack(side=tk.RIGHT)
        _make_primary_btn(
            bot,
            text="确认选择并继续对比",
            command=self._on_confirm,
        ).pack(side=tk.RIGHT, padx=(0, 8))

        ttk.Button(bot, text="全选全部候选", command=lambda: self._set_all(True)).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(bot, text="清空全部勾选", command=lambda: self._set_all(False)).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(
            bot,
            textvariable=self.count_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT)

        tk.Frame(wrap, bg="#e2e8f0", height=1).pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 10))

        list_outer = ttk.Frame(wrap, relief=tk.SOLID, borderwidth=1)
        list_outer.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 4))

        self.canvas = tk.Canvas(list_outer, bg="#f8fafc", highlightthickness=0)
        vsb = ttk.Scrollbar(list_outer, orient=tk.VERTICAL, command=self.canvas.yview)
        self.scroll_inner = tk.Frame(self.canvas, bg="#f8fafc", padx=10, pady=8)

        self.scroll_inner.bind(
            "<Configure>",
            lambda _e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self._canvas_win = self.canvas.create_window((0, 0), window=self.scroll_inner, anchor="nw")
        self.canvas.bind(
            "<Configure>",
            lambda e: self.canvas.itemconfigure(self._canvas_win, width=e.width),
        )
        self.canvas.configure(yscrollcommand=vsb.set)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        for g_idx, amb in enumerate(self.ambiguous_items):
            q_str = str(amb.get("query") or f"标题 #{g_idx + 1}")
            cands = list(amb.get("candidates") or [])
            group_key = f"g_{g_idx}"

            grp = ttk.LabelFrame(
                self.scroll_inner,
                text=f" 搜索标题：「{q_str}」（匹配到 {len(cands)} 篇候选） ",
                padding=8,
            )
            grp.pack(fill=tk.X, pady=(0, 8))

            grp_bar = ttk.Frame(grp)
            grp_bar.pack(fill=tk.X, pady=(0, 4))
            ttk.Button(
                grp_bar,
                text="全选本组",
                command=lambda gk=group_key: self._set_group(gk, True),
            ).pack(side=tk.LEFT, padx=(0, 6))
            ttk.Button(
                grp_bar,
                text="清空本组",
                command=lambda gk=group_key: self._set_group(gk, False),
            ).pack(side=tk.LEFT)

            for cand in cands:
                var = tk.BooleanVar(value=False)
                lbl = self._format_candidate_label(cand)
                cb = ttk.Checkbutton(
                    grp,
                    text=lbl,
                    variable=var,
                    command=self._update_count,
                )
                cb.pack(fill=tk.X, anchor=tk.W, pady=2)
                self._cand_records.append((var, cand, group_key))

    def _set_group(self, group_key: str, val: bool):
        for var, _cand, gk in self._cand_records:
            if gk == group_key:
                var.set(val)
        self._update_count()

    def _set_all(self, val: bool):
        for var, _cand, _gk in self._cand_records:
            var.set(val)
        self._update_count()

    def _update_count(self):
        n = sum(1 for var, _c, _gk in self._cand_records if var.get())
        self.count_var.set(f"当前已勾选 {n} 篇候选篇目")

    def _on_confirm(self):
        chosen = [cand for var, cand, _gk in self._cand_records if var.get()]
        if not chosen and self.resolved_count == 0:
            messagebox.showwarning("提示", "请至少勾选 1 篇需要提取对比的候选篇目（或点击「取消任务」）。", parent=self)
            return
        if not chosen and self.resolved_count > 0:
            if not messagebox.askyesno(
                "确认跳过同名标题",
                f"当前未勾选任何同名候选篇目，是否仅继续处理其余 {self.resolved_count} 篇已唯一命中的标题？",
                parent=self,
            ):
                return
        self.selected_candidates = chosen
        self.cancelled = False
        self.destroy()

    def _on_cancel(self):
        self.selected_candidates = []
        self.cancelled = True
        self.destroy()


class SoftwareUpdateDialog(tk.Toplevel):
    """Dialog for checking the signed update package on Google Drive and installing it in one click."""

    def __init__(self, parent: tk.Tk, app: "ScatteredRevisionApp", initial_info: dict | None = None):
        super().__init__(parent)
        self.withdraw()
        self.title(f"检查软件更新（当前版本：{APP_VERSION}）")
        self.transient(parent)

        self.app = app
        self.update_info: dict | None = initial_info
        self._busy = False
        self._ui_queue: queue.Queue = queue.Queue()

        self.header_var = tk.StringVar(value="正在检查最新版本...")
        self.status_var = tk.StringVar(value="准备就绪")
        self.prog_var = tk.DoubleVar(value=0.0)

        self._build_ui()
        _fit_and_center_window(self, base_w=680, base_h=480, min_w=580, min_h=400, parent=parent)
        self.deiconify()
        try:
            self.grab_set()
        except tk.TclError:
            pass
        self._poll_queue()

        if self.update_info is not None:
            self._render_update_info(self.update_info)
        else:
            self._start_check()

    def _build_ui(self):
        wrap = ttk.Frame(self, padding=14)
        wrap.pack(fill=tk.BOTH, expand=True)

        self.lbl_header = ttk.Label(
            wrap,
            textvariable=self.header_var,
            font=(UI_FONT_FAMILY, _ui_pt(10), "bold"),
            foreground="#1d4ed8",
        )
        self.lbl_header.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))

        # Pack bottom action bar FIRST so bottom buttons NEVER clip
        btns = ttk.Frame(wrap)
        btns.pack(side=tk.BOTTOM, fill=tk.X)

        ttk.Button(btns, text="关闭", command=self.destroy).pack(side=tk.RIGHT)
        self.btn_apply = _make_primary_btn(
            btns,
            text="立即下载更新并自动重启",
            state=tk.DISABLED,
            command=self._start_download_and_apply,
        )
        self.btn_apply.pack(side=tk.RIGHT, padx=(0, 8))

        self.btn_recheck = ttk.Button(btns, text="重新检查", command=self._start_check)
        self.btn_recheck.pack(side=tk.LEFT, padx=(0, 8))

        tk.Frame(wrap, bg="#e2e8f0", height=1).pack(side=tk.BOTTOM, fill=tk.X, pady=(10, 10))

        prog_box = ttk.Frame(wrap)
        prog_box.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 4))
        ttk.Label(prog_box, textvariable=self.status_var, foreground="#475569").pack(fill=tk.X, pady=(0, 4))
        self.prog_bar = ThemedProgressBar(prog_box, maximum=100.0, variable=self.prog_var, group_key="core")
        self.prog_bar.pack(fill=tk.X)

        notes_frame = ttk.LabelFrame(wrap, text=" 版本更新说明 (Release Notes) ", padding=8)
        notes_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 8))

        self.notes_text = tk.Text(
            notes_frame,
            height=9,
            wrap=tk.WORD,
            font=(UI_FONT_FAMILY, _ui_pt(9)),
            bg="#f8fafc",
            fg="#0f172a",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=6,
        )
        vsb = ttk.Scrollbar(notes_frame, orient=tk.VERTICAL, command=self.notes_text.yview)
        self.notes_text.configure(yscrollcommand=vsb.set)
        self.notes_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

    def _set_notes(self, content: str):
        self.notes_text.configure(state=tk.NORMAL)
        self.notes_text.delete("1.0", tk.END)
        self.notes_text.insert("1.0", (content or "").strip() or "暂无详细版本说明。")
        self.notes_text.configure(state=tk.DISABLED)

    def _render_update_info(self, info: dict):
        self.update_info = info
        has_upd = bool(info.get("has_update"))
        latest_v = str(info.get("latest_version") or RAW_APP_VERSION).lstrip("vV")
        notes = str(info.get("release_notes") or "").strip()
        if has_upd:
            self.header_var.set(f"发现新版本 v{latest_v}（当前版本：{APP_VERSION}）")
            self.lbl_header.configure(foreground="#1d4ed8")
            self.status_var.set("更新包已通过签名校验；更新会完整保留您本机的 API Key 池与语种设置。")
            self.prog_var.set(0.0)
            self._set_notes(notes)
            if info.get("needs_full_install"):
                self.status_var.set("这次更新需要重新安装完整安装包，不能在线升级。")
                self.btn_apply.configure(state=tk.DISABLED, text="需要完整安装包")
            else:
                self.btn_apply.configure(state=tk.NORMAL, text="立即更新并自动重启")
            self.app._show_update_banner(info)
        else:
            self.header_var.set(f"当前已是最新版本（v{latest_v}）")
            self.lbl_header.configure(foreground="#15803d")
            self.status_var.set("无需更新。")
            self.prog_var.set(100.0)
            self._set_notes(notes or f"当前运行版本 {APP_VERSION} 已是最新正式版。")
            self.btn_apply.configure(state=tk.DISABLED, text="当前已是最新版")

    def _start_check(self):
        if self._busy:
            return
        if not callable(check_for_updates):
            self.header_var.set("更新组件未就绪")
            self.lbl_header.configure(foreground="#b45309")
            self._set_notes("当前环境未加载 updater 模块，请联系发布人。")
            return

        self._busy = True
        self.btn_recheck.configure(state=tk.DISABLED)
        self.btn_apply.configure(state=tk.DISABLED)
        self.prog_var.set(15.0)
        self.header_var.set("正在连接谷歌云端检查最新版本...")
        self.lbl_header.configure(foreground="#1d4ed8")
        self.status_var.set("正在下载并校验更新包（约 3 MB）...")
        self._set_notes("正在获取最新版本信息，请稍候...")

        def worker():
            try:
                info = check_for_updates(current_version=RAW_APP_VERSION)
                self._ui_queue.put(("checked_ok", info))
            except Exception as ex:
                self._ui_queue.put(("checked_err", _clean_single_line_message(ex)))

        threading.Thread(target=worker, daemon=True).start()


    def _start_download_and_apply(self):
        if self._busy or not isinstance(self.update_info, dict):
            return
        if self.app._any_task_running():
            messagebox.showwarning(
                "任务运行中",
                "当前后台有文档整理任务正在运行，请等待任务完成后再执行自动更新重启。",
                parent=self,
            )
            return
        if not callable(download_and_apply_update):
            messagebox.showerror("组件缺失", "更新组件缺失，请联系发布人获取完整安装包。", parent=self)
            return

        self._busy = True
        self.btn_recheck.configure(state=tk.DISABLED)
        self.btn_apply.configure(state=tk.DISABLED, text="正在下载更新...")
        self.prog_var.set(2.0)
        self.status_var.set("正在准备下载更新包...")

        info_snapshot = dict(self.update_info)

        def _prog_cb(pct: float, msg: str):
            self._ui_queue.put(("dl_prog", (pct, msg)))

        def worker():
            try:
                res = download_and_apply_update(info_snapshot, progress_fn=_prog_cb)
                self._ui_queue.put(("dl_done", res))
            except Exception as ex:
                self._ui_queue.put(("dl_err", _clean_single_line_message(ex)))

        threading.Thread(target=worker, daemon=True).start()


    def _poll_queue(self):
        if not self.winfo_exists():
            return
        try:
            while True:
                try:
                    kind, payload = self._ui_queue.get_nowait()
                except queue.Empty:
                    break

                if kind == "checked_ok":
                    self._busy = False
                    self.btn_recheck.configure(state=tk.NORMAL)
                    self._render_update_info(payload)
                elif kind == "checked_err":
                    self._busy = False
                    self.btn_recheck.configure(state=tk.NORMAL)
                    self.prog_var.set(0.0)
                    self.header_var.set("检查更新失败")
                    self.lbl_header.configure(foreground="#b91c1c")
                    self.status_var.set(str(payload))
                    self._set_notes(
                        f"{payload}\n\n"
                        "请检查网络（需要能访问谷歌）后点击「重新检查」。"
                    )
                elif kind == "dl_prog":
                    pct, msg = payload
                    self.prog_var.set(max(0.0, min(100.0, float(pct))))
                    self.status_var.set(str(msg))
                elif kind == "dl_done":
                    self._busy = False
                    self.prog_var.set(100.0)
                    res = payload if isinstance(payload, dict) else {}
                    if res.get("ready_to_restart"):
                        self.status_var.set("更新包替换校验通过！正在保存配置并自动重启新版本...")
                        self.app._save_settings()
                        self.after(200, self.app._exit_for_update_restart)
                        return
                    else:
                        self.btn_recheck.configure(state=tk.NORMAL)
                        self.status_var.set("源码运行模式：更新包校验通过，未安装。")
                        messagebox.showinfo("校验完成", "当前以源码方式运行，更新包已校验通过，但不会安装。", parent=self)
                elif kind == "dl_err":
                    self._busy = False
                    self.btn_recheck.configure(state=tk.NORMAL)
                    self.btn_apply.configure(state=tk.NORMAL, text="立即更新并自动重启")
                    self.status_var.set(f"自动更新失败：{payload}")
                    messagebox.showerror(
                        "自动更新失败",
                        f"{payload}\n\n当前版本不受影响，可稍后再试。",
                        parent=self,
                    )
        finally:
            if self.winfo_exists():
                self.after(80, self._poll_queue)


class ScatteredRevisionApp:
    _SECTION_TITLES: dict[str, str] = {
        "main": "零散改点整理",
        "recolor": "同步标记目标语颜色",
        "fa": "全篇改点整理",
        "dd": "改点稿查重",
        "ingest": "改点入库与通读定稿",
        "wc": "英文字数统计",
        "fel": "分part稿整理/合并",
        "quote_check": "讲道稿排查神话",
        "typeset": "排版组登记改点",
        "book_update": "书籍改点更新",
        "hymn_rev": "诗歌改点",
        "hymn_ingest": "诗歌改底稿",
        "movie_suite": "电影排查与改编稿  ·  6A / 6B / 9A / 9B",
        "quality_suite": "术语一致性与防卡顿",
        "foreign_mix": "第三列掺杂外文检查",
        "settings": "系统设置",
    }

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title(
            f"多语种整理工作台 {APP_VERSION}  (零散改点 · 同步标色 · 全篇对比 · 改点查重 · 改点入库 · 字数统计 · 分part合并 · 讲道稿排查神话 · 排版组登记改点 · 书籍改点更新)"
        )

        self.log_queue: queue.Queue = queue.Queue()
        self.is_running = False
        self._running_tab_key: str = "main"
        self.task_start_ts: float = 0.0
        self.current_pct: float = 0.0
        self.languages: list = load_languages()
        self.favorite_langs: list[str] = [
            str(e.get("code", "")).strip().upper() for e in self.languages if e.get("favorite")
        ]
        self.recent_langs: list[str] = []

        self._pool_multiline_text: str = ""
        self._syncing_key_var: bool = False
        self._syncing_settings_editor: bool = False
        self.settings_key_editor: tk.Text | None = None
        self.rc_files: list[str] = []
        self.dd_files: list[str] = []
        self.wc_files: list[str] = []
        self.fel_files: list[str] = []
        self._fel_inspect_cache: dict[str, dict] = {}
        self.active_tab_key: str = "main"
        self._nav_items: dict = {}
        self._nav_sb_visible: bool = False
        self._sidebar_hover: bool = False
        self.key_entry = None
        self.pool_btn = None
        self.test_btn = None
        self.fa_pool_btn = None
        self.fel_pool_btn = None
        self.btn_refresh_input = None
        self.btn_fa_refresh_master = None
        self.btn_settings_test = None
        self.btn_settings_test_all = None
        self._indexing_lock = threading.Lock()
        self._indexing_inflight: set[str] = set()
        self._last_typed_lib_norm: str = ""
        self._last_typed_fa_lib_norm: str = ""
        self._latest_update_info: dict | None = None
        self._closing: bool = False
        self._poll_after_id: str | None = None
        self._timer_after_id: str | None = None
        self._upd_after_id: str | None = None
        self.settings: dict = self._read_raw_settings_dict()
        # What this window loaded/last wrote: lets `_save_settings` merge only ITS OWN changes (multi-window safe)
        self._settings_baseline: dict = dict(self.settings)
        self.instance_no: int = 0
        self.dnd = WinFileDropManager(self.root, fallback_cb=self._on_drop_fallback)

        self._setup_styles()
        _apply_app_window_icon(self.root)
        self._init_vars()
        self._load_settings()
        self._install_sc1_remember_traces()
        self._build_ui()
        self._setup_drag_and_drop()
        self._install_popup_overflow_guard()
        self._refresh_key_pool_badge()
        self._refresh_fav_summary()
        self._refresh_top_status_summary()
        _fit_and_center_window(self.root, base_w=1200, base_h=850, min_w=1050, min_h=700, parent=None)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._poll_log_queue()
        self._tick_elapsed_timer()

        init_lib = self.library_dir_var.get().strip()
        if init_lib and Path(init_lib).is_dir():
            self._warm_library_index_async(init_lib, target_tab="main")

        init_fa_lib = self.fa_library_dir_var.get().strip()
        if init_fa_lib and Path(init_fa_lib).is_dir():
            if not init_lib or os.path.normcase(str(Path(init_fa_lib).resolve())) != os.path.normcase(
                str(Path(init_lib).resolve()) if Path(init_lib).exists() else ""
            ):
                self._warm_library_index_async(init_fa_lib, target_tab="fa")

        self._upd_after_id = self.root.after(700, self._start_auto_update_check_async)
        self._net_check_after_id: str | None = self.root.after(250, self._periodic_network_health_tick)
        self.web_bridge = None
        if (
            WorkbenchWebBridge is not None
            and "--classic" not in sys.argv
            and "--self-test" not in sys.argv
            and str(self.root.state()) != "withdrawn"
        ):
            try:
                _wb = WorkbenchWebBridge(self)
                if _wb.attach_and_start():
                    self.web_bridge = _wb
            except Exception:
                self.web_bridge = None

    def _switch_to_modern_ui(self) -> None:
        if getattr(self, "web_bridge", None) is not None and self.web_bridge.host is not None:
            self.web_bridge.host.set_visible(True)
            self.web_bridge.push_full_state()
            return
        if WorkbenchWebBridge is not None:
            try:
                _wb = WorkbenchWebBridge(self)
                if _wb.attach_and_start():
                    self.web_bridge = _wb
            except Exception as ex:
                messagebox.showwarning("提示", f"当前系统环境未能启用新版界面，将继续使用经典界面：{ex}")

    @staticmethod
    def _read_raw_settings_dict() -> dict:
        if SETTINGS_FILE.exists():
            try:
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if isinstance(data, dict):
                    return data
            except Exception:
                pass
        return {}

    @staticmethod
    def _sanitize_yellow_gap(raw_val) -> int:
        try:
            v = int(float(str(raw_val).strip()))
        except (ValueError, TypeError):
            return 3
        return max(0, min(20, v))

    def _get_yellow_gap_words(self) -> int:
        return self._sanitize_yellow_gap(self.yellow_gap_words_var.get())

    def _setup_styles(self):
        apply_workbench_ttk_styles(self.root)

    def _init_vars(self):
        # Global workbench, System Settings & shared API vars
        self.active_section_title_var = tk.StringVar(value=self._SECTION_TITLES["main"])
        self.top_status_summary_var = tk.StringVar(value="")
        self.api_mode_label = tk.StringVar(value=API_MODES[0][0])
        self.rotation_label = tk.StringVar(value=ROTATION_MODES[0][0])
        self.api_key_var = tk.StringVar(value="")
        self.pool_btn_text_var = tk.StringVar(value="API 密钥池 (0 个)")
        self.settings_key_count_var = tk.StringVar(value="当前共识别到 0 个不重复的 API Key")
        self.settings_save_status_var = tk.StringVar(
            value="提示：修改模型、通道或黄标连片间隔后自动同步至各工作台；点击「保存设置」可立即加密落盘"
        )
        self.fav_summary_var = tk.StringVar(value="")
        self.show_key_var = tk.BooleanVar(value=False)
        self.remember_key_var = tk.BooleanVar(value=True)
        self.dynamic_models: list[tuple[str, str]] = list(SUPPORTED_MODELS)
        self.model_label = tk.StringVar(value=SUPPORTED_MODELS[0][0])
        self.yellow_gap_words_var = tk.StringVar(
            value=str(self._sanitize_yellow_gap(self.settings.get("yellow_gap_words", 3)))
        )
        self.network_proxy_var = tk.StringVar(value=str(self.settings.get("network_proxy", "") or ""))
        self.net_status_text_var = tk.StringVar(value="检测中")
        self._last_net_health: dict = {"state": "checking", "ai_ok": True, "detail": "正在后台检测网络连接状态..."}
        self._net_probe_inflight = False

        # Tab 1: Scattered Revision (零散改点整理) — all task paths start empty on fresh launch
        self.input_docx_var = tk.StringVar(value="")
        self.library_dir_var = tk.StringVar(value="")
        self.output_dir_var = tk.StringVar(value="")
        self.sc1_sync_master_var = tk.BooleanVar(value=False)
        self.sc1_master_path_var = tk.StringVar(value="")
        self.lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.sc1_naming_mode_var = tk.StringVar(value="scattered")
        self.sc1_keyword_var = tk.StringVar(value="")
        self.doc_name_var = tk.StringVar(value="")
        self.dual_outputs_var = tk.BooleanVar(value=True)
        self.sc1_split_up_rv_var = tk.BooleanVar(value=False)
        self.sc1_balance_cols_var = tk.BooleanVar(value=True)
        self.sc1_hl_base_var = tk.StringVar(value="mark_colors")
        self.sc1_col1_underline_var = tk.BooleanVar(value=True)
        self.sc1_highlight_mode_var = tk.StringVar(value="all_three")
        self.sc1_export_raw_var = tk.BooleanVar(value=True)
        self.sc1_enable_ai_var = tk.BooleanVar(value=True)
        self.sc1_exclude_blue_var = tk.BooleanVar(value=False)
        self.sc1_enable_dedup_var = tk.BooleanVar(value=False)
        self.sc1_dedup_dir_var = tk.StringVar(value="")
        # 「记住当前路径」开关（默认关闭）：开启后记住 外文三语总库 / 核对最新中英底稿 / 关联未入库包查重 三栏
        self.sc1_remember_paths_var = tk.BooleanVar(value=False)
        self._sc1_remember_save_after_id: Optional[str] = None
        # 常用路径历史（每栏最多 12 条，最近使用在前）+ 本窗口删除过的路径（合并落盘时不再复活）
        self._sc1_path_history: dict[str, list[str]] = {f: [] for f in SC1_HISTORY_FIELDS}
        self._sc1_history_removed: dict[str, set[str]] = {f: set() for f in SC1_HISTORY_FIELDS}
        self._sc1_typing_ts: dict[str, float] = {}

        self.progress_var = tk.DoubleVar(value=0.0)
        self.stage_var = tk.StringVar(value="状态：就绪（请选择文档与目录后点击「一键输出定稿」）")
        self.pct_timer_var = tk.StringVar(value="0%")

        # Tab Recolor: Sync Target Language Colors (同步标记目标语颜色) — exclude_blue always defaults False
        self._rc_batch_completed = False
        self.rc_output_dir_var = tk.StringVar(value="")
        self.rc_lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.rc_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.rc_col1_underline_var = tk.BooleanVar(value=True)
        self.rc_highlight_mode_var = tk.StringVar(value="all_three")
        self.rc_enable_ai_var = tk.BooleanVar(value=True)
        self.rc_balance_cols_var = tk.BooleanVar(value=True)
        self.rc_dual_outputs_var = tk.BooleanVar(value=False)
        self.rc_exclude_blue_var = tk.BooleanVar(value=False)
        self.rc_summary_var = tk.StringVar(
            value="当前待同步列表共 0 份文档  |  支持拖入已人工调整第 2 列修订或黄/青高亮的 .docx 或文件夹"
        )
        self.rc_progress_var = tk.DoubleVar(value=0.0)
        self.rc_stage_var = tk.StringVar(
            value="状态：就绪（拖入人工修改过第 2 列修订或高亮的三语改点稿后点击开始）"
        )
        self.rc_pct_timer_var = tk.StringVar(value="0%")
        self.btn_rc_run = None

        # Tab 2: Full-Article Revision (全篇改点整理)
        self.fa_use_titles_var = tk.BooleanVar(value=True)
        self.fa_master_dir_var = tk.StringVar(value="")
        self.fa_library_dir_var = tk.StringVar(value="")
        self.fa_output_dir_var = tk.StringVar(value="")
        self.fa_enable_dedup_var = tk.BooleanVar(value=False)
        self.fa_dedup_dir_var = tk.StringVar(value="")
        self.fa_lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.fa_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.fa_balance_cols_var = tk.BooleanVar(value=True)
        self.fa_keep_all_paras_var = tk.BooleanVar(value=True)
        self.fa_keep_changed_only_var = tk.BooleanVar(value=False)
        self.fa_split_up_rv_var = tk.BooleanVar(value=False)
        self.fa_hl_base_var = tk.StringVar(value="mark_colors")
        self.fa_col1_underline_var = tk.BooleanVar(value=True)
        self.fa_highlight_mode_var = tk.StringVar(value="all_three")
        self.fa_enable_ai_var = tk.BooleanVar(value=True)
        self.fa_exclude_blue_var = tk.BooleanVar(value=False)
        self.fa_title_count_var = tk.StringVar(value="当前共输入 0 个待提取篇目标题")

        self.fa_progress_var = tk.DoubleVar(value=0.0)
        self.fa_stage_var = tk.StringVar(value="状态：就绪（粘贴或导入篇目标题并设定目录后点击开始）")
        self.fa_pct_timer_var = tk.StringVar(value="0%")

        # Tab 3: Standalone Dedup Checker (改点稿查重) — all task paths start empty on fresh launch
        self.dd_pkg_dir_var = tk.StringVar(value="")
        self.dd_out_dir_var = tk.StringVar(value="")
        self.dd_export_deduped_var = tk.BooleanVar(value=True)
        self.dd_balance_cols_var = tk.BooleanVar(value=True)
        self.dd_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.dd_summary_var = tk.StringVar(value="当前待查重列表共 0 份文档  |  支持拖入待查重 .docx 或文件夹")

        self.dd_progress_var = tk.DoubleVar(value=0.0)
        self.dd_stage_var = tk.StringVar(value="状态：就绪（拖入待查重文档并选择未入库改点包目录后开始查重）")
        self.dd_pct_timer_var = tk.StringVar(value="0%")

        # Tab 4: English Word Count & Renamer (英文字数统计) — all task inputs start empty on fresh launch
        self.wc_lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.wc_keep_existing_lang_var = tk.BooleanVar(value=True)
        self.wc_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.wc_keep_existing_date_var = tk.BooleanVar(value=False)
        self.wc_strip_draft_var = tk.BooleanVar(value=True)
        self.wc_naming_mode_var = tk.StringVar(value="keep")
        self.wc_keyword_var = tk.StringVar(value="")
        self.wc_update_headers_var = tk.BooleanVar(value=False)
        self.wc_exclude_blue_var = tk.BooleanVar(value=False)
        # "highlight" | "en_full" | "cn_full" (see word_counter.COUNT_MODE_*)
        self.wc_count_mode_var = tk.StringVar(value="highlight")
        self.wc_save_mode_var = tk.StringVar(value="inplace")
        self.wc_copy_dir_var = tk.StringVar(value="")
        self.wc_summary_var = tk.StringVar(
            value="当前共 0 份文档  |  第 2 列英文合计：RV 0 words, UP 0 words"
        )

        # Tab 5: Part Manuscript Formatting & Merging (分part稿整理/合并)
        self._tab_needs_autoclear: set[str] = set()
        self._fel_batch_completed = False
        self._fel_output_was_auto = False
        self._fel_manual_order = False
        self._fel_drag_idx: Optional[int] = None
        self._dd_batch_completed = False
        self._wc_batch_completed = False
        self.fel_output_dir_var = tk.StringVar(value="")
        self.fel_lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.fel_tri_prefix_var = tk.StringVar(value="")
        self.fel_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.fel_quote_label_var = tk.StringVar(value=QUOTE_MODES[0][0])
        self.fel_output_mode_var = tk.StringVar(value="single_only")
        self.fel_lock_lang_var = tk.BooleanVar(value=False)
        self.fel_delete_comments_var = tk.BooleanVar(value=False)
        self.fel_export_monolingual_var = tk.BooleanVar(value=True)
        self.fel_enable_ai_var = tk.BooleanVar(value=True)
        self.fel_sync_red_var = tk.BooleanVar(value=True)
        # Sub-tab 5B: 整篇按参考稿批量拆part
        self.fel_split_whole_files: list[str] = []
        self.fel_split_ref_dir_var = tk.StringVar(value="")
        self.fel_split_out_dir_var = tk.StringVar(value="")
        self.fel_split_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.fel_split_summary_var = tk.StringVar(value="当前待拆整篇：0 篇 ｜ 拖入整篇文档/文件夹与旧分part参考目录即可按原边界批量拆分")
        self.btn_fel_split_run = None
        self.fel_summary_var = tk.StringVar(
            value="当前共 0 份文档  |  支持多篇 Part 1..N 排序合并，或单文档内多 Part 表格一键合并"
        )
        self.fel_progress_var = tk.DoubleVar(value=0.0)
        self.fel_stage_var = tk.StringVar(value="状态：就绪（拖入分篇文件夹或含多 Part 表格的 .docx 稿件后点击执行）")
        self.fel_pct_timer_var = tk.StringVar(value="0%")

        # Tab 7: Sermon God's-Words Checker (讲道稿排查神话) — all task inputs start empty on fresh launch
        self.sm_direct_files: list[str] = []
        self.sm_search_dir_var = tk.StringVar(value="")
        self.sm_lib_dir_var = tk.StringVar(value="")
        self.sm_output_dir_var = tk.StringVar(value="")
        self.sm_output_mode_var = tk.StringVar(value="merged")
        self.sm_enable_ai_var = tk.BooleanVar(value=True)
        self.sm_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.sm_summary_var = tk.StringVar(value="当前共输入 0 个讲道稿篇名  ｜  直接选入 0 份讲道稿文档")
        self.sm_progress_var = tk.DoubleVar(value=0.0)
        self.sm_stage_var = tk.StringVar(value="状态：就绪（输入讲道稿篇目并指定文件夹，或直接拖入讲道稿与中英神话总库后开始排查）")
        self.sm_pct_timer_var = tk.StringVar(value="0%")
        # Chained Step 3: Scattered Revision directly after sermon quote checking
        self.sm_chain_sc1_var = tk.BooleanVar(value=False)
        self.sm_sc1_lib_dir_var = tk.StringVar(value="")
        self.sm_sc1_output_dir_var = tk.StringVar(value="")
        self.sm_sc1_lang_var = tk.StringVar(value=AUTO_COMBO_LABEL)
        self.sm_sc1_keyword_var = tk.StringVar(value="")
        self.sm_sc1_hl_base_var = tk.StringVar(value="mark_colors")
        self.sm_sc1_col1_underline_var = tk.BooleanVar(value=True)
        self.sm_sc1_balance_cols_var = tk.BooleanVar(value=True)
        self.sm_sc1_dual_outputs_var = tk.BooleanVar(value=True)
        self.sm_sc1_split_up_rv_var = tk.BooleanVar(value=False)
        self.sm_sc1_export_raw_var = tk.BooleanVar(value=True)
        self.sm_sc1_exclude_blue_var = tk.BooleanVar(value=False)
        self.sm_sc1_enable_dedup_var = tk.BooleanVar(value=False)
        self.sm_sc1_dedup_dir_var = tk.StringVar(value="")
        self.sm_last_merged_path: str = ""
        self.sm_last_extracted_paths: list[str] = []
        self.sm_chain_status_var = tk.StringVar(
            value="提示：排查完成后将自动把去重合并的「讲道稿神话摘取*.docx」接入本步骤作为中英原稿（无需手动再选）"
        )
        self.btn_sm_run = None
        self.btn_sm_refresh_lib = None

        # Tab 8: Typesetting Group Revision Registrar (排版组登记改点) — all task inputs start empty on fresh launch
        self.ts_before_dir_var = tk.StringVar(value="")
        self.ts_after_dir_var = tk.StringVar(value="")
        self.ts_output_dir_var = tk.StringVar(value="")
        self.ts_scheme_var = tk.StringVar(value="scheme1")
        self.ts_date_var = tk.StringVar(value=datetime.now().strftime("%Y%m%d"))
        self.ts_summary_var = tk.StringVar(
            value="当前尚未选入文件夹  ｜  支持同时拖入「改前 + 改后」文件夹，或直接拖入包含两者的上级总文件夹"
        )
        self.ts_progress_var = tk.DoubleVar(value=0.0)
        self.ts_stage_var = tk.StringVar(value="状态：就绪（请拖入或选择「改前文件夹」与「改后文件夹」后点击开始）")
        self.ts_pct_timer_var = tk.StringVar(value="0%")
        self.btn_ts_run = None
        self._ts_summary_after_id: str | None = None

        self.ts_before_dir_var.trace_add("write", self._ts_schedule_summary_refresh)
        self.ts_after_dir_var.trace_add("write", self._ts_schedule_summary_refresh)
        self.api_key_var.trace_add("write", self._on_key_entry_changed)

    def _on_key_entry_changed(self, *_args):
        if self._syncing_key_var:
            return
        keys = parse_api_keys(self.api_key_var.get())
        self._pool_multiline_text = "\n".join(keys)
        self._sync_settings_editor_from_pool()
        self._refresh_key_pool_badge()

    def _sync_settings_editor_from_pool(self):
        if self._syncing_settings_editor or self.settings_key_editor is None:
            return
        try:
            if not self.settings_key_editor.winfo_exists():
                return
            self._syncing_settings_editor = True
            self.settings_key_editor.delete("1.0", tk.END)
            if self._pool_multiline_text.strip():
                self.settings_key_editor.insert("1.0", self._pool_multiline_text.strip() + "\n")
        except Exception:
            pass
        finally:
            self._syncing_settings_editor = False

    def _set_pool_multiline_and_sync_entry(self, raw_multiline: str):
        self._pool_multiline_text = (raw_multiline or "").strip()
        keys = parse_api_keys(self._pool_multiline_text)
        self._syncing_key_var = True
        try:
            self.api_key_var.set(" | ".join(keys))
        finally:
            self._syncing_key_var = False
        self._sync_settings_editor_from_pool()
        self._refresh_key_pool_badge()

    def _get_all_keys_list(self) -> list[str]:
        if self._pool_multiline_text.strip():
            parsed = parse_api_keys(self._pool_multiline_text)
            if parsed:
                return parsed
        return parse_api_keys(self.api_key_var.get())

    def _refresh_key_pool_badge(self):
        n = len(self._get_all_keys_list())
        self.pool_btn_text_var.set(f"API 密钥池 ({n} 个)")
        self.settings_key_count_var.set(f"当前共识别到 {n} 个不重复的 API Key")
        self._refresh_top_status_summary()

    def _refresh_top_status_summary(self):
        n = len(self._get_all_keys_list())
        gap_w = self._get_yellow_gap_words()
        mid = self._get_model_id()
        self.top_status_summary_var.set(f"模型: {mid} | Key: {n} 个 | 黄标连片: ≤{gap_w}词")

    def _refresh_fav_summary(self):
        fav_set = {c.upper() for c in self.favorite_langs if c}
        fav_labels = [
            f"★ {e['code']} - {e['name']}"
            for e in self.languages
            if e.get("favorite") or str(e.get("code", "")).upper() in fav_set
        ]
        rec_labels = []
        by_code = {str(e.get("code", "")).upper(): e for e in self.languages}
        for rc in self.recent_langs:
            rc_u = str(rc).upper()
            if rc_u not in fav_set and rc_u in by_code:
                ent = by_code[rc_u]
                rec_labels.append(f"⏱ {ent['code']} - {ent['name']}")

        if fav_labels:
            shown_fav = "  |  ".join(fav_labels[:6])
            if len(fav_labels) > 6:
                shown_fav += f" 等共 {len(fav_labels)} 个"
            fav_line = f"常用置顶（{len(fav_labels)} 个）：{shown_fav}"
        else:
            fav_line = "常用置顶：暂未设置（点击右侧按钮可将高频语种设为「★ 常用」置顶）"

        if rec_labels:
            fav_line += f"\n最近使用（自动排前）：{'  |  '.join(rec_labels[:5])}"
        self.fav_summary_var.set(fav_line)

    def _get_combo_values(self) -> list[str]:
        return get_prioritized_combo_values(
            self.languages,
            recent_codes=self.recent_langs,
            favorite_codes=self.favorite_langs,
        )

    def _refresh_all_lang_combos(self):
        vals = self._get_combo_values()
        pairs = [
            (getattr(self, "lang_cb", None), self.lang_var),
            (getattr(self, "rc_lang_cb", None), self.rc_lang_var),
            (getattr(self, "fa_lang_cb", None), self.fa_lang_var),
            (getattr(self, "wc_lang_cb", None), self.wc_lang_var),
            (getattr(self, "fel_lang_cb", None), self.fel_lang_var),
            (None, self.sm_sc1_lang_var),
        ]
        for cb, var in pairs:
            cur_code = _resolve_combo_code(var.get(), self.languages)
            if cb is not None:
                cb.configure(values=vals)
            var.set(self._code_to_combo_display(cur_code))
        for _p_attr, _m_name in (
            ("hymn_rev_panel", "refresh_lang_combo"),
            ("quality_panel", "_refresh_lang_combo"),
            ("foreign_mix_panel", "refresh_lang_combo"),
            ("book_update_panel", "refresh_lang_combo"),
        ):
            _p_obj = getattr(self, _p_attr, None)
            if _p_obj is not None and callable(getattr(_p_obj, _m_name, None)):
                try:
                    getattr(_p_obj, _m_name)()
                except Exception:
                    pass
        self._refresh_fav_summary()

    def _record_recent_lang_and_refresh(self, code: str, save: bool = True):
        c = re.sub(r"^[★☆⏱\s]+", "", str(code or "")).strip().upper()
        if not c or c in ("AUTO", "XX"):
            return
        known = {str(e.get("code", "")).upper() for e in self.languages}
        if c not in known:
            return
        self.recent_langs = record_recent_language(c, self.recent_langs, max_items=5)
        self._refresh_all_lang_combos()
        if save:
            self._save_settings()

    def _get_api_mode_code(self) -> str:
        lbl = self.api_mode_label.get().strip()
        for disp, code in API_MODES:
            if lbl == disp or lbl == code:
                return code
        return "auto"

    def _get_rotation_mode_code(self) -> str:
        lbl = self.rotation_label.get().strip()
        for disp, code in ROTATION_MODES:
            if lbl == disp or lbl == code:
                return code
        return "round_robin"

    def _get_model_id(self) -> str:
        lbl = self.model_label.get().strip()
        for disp, mid in list(getattr(self, "dynamic_models", ())) + list(SUPPORTED_MODELS):
            if lbl == disp or lbl == mid:
                return normalize_allowed_model_id(mid)
        m_br = re.search(r"\[([A-Za-z0-9][A-Za-z0-9._-]{0,63})\]\s*$", lbl)
        if m_br:
            return normalize_allowed_model_id(m_br.group(1))
        return normalize_allowed_model_id(lbl or "gemini-3.5-flash-lite")

    def _get_selected_lang_code(self) -> str:
        return _resolve_combo_code(self.lang_var.get(), self.languages)

    def _get_rc_lang_code(self) -> str:
        return _resolve_combo_code(self.rc_lang_var.get(), self.languages)

    def _get_fa_lang_code(self) -> str:
        return _resolve_combo_code(self.fa_lang_var.get(), self.languages)

    def _get_wc_lang_code(self) -> str:
        return _resolve_combo_code(self.wc_lang_var.get(), self.languages)

    def _get_fel_lang_code(self) -> str:
        return _resolve_combo_code(self.fel_lang_var.get(), self.languages)

    def _get_fel_quote_mode_code(self) -> str:
        lbl = self.fel_quote_label_var.get().strip()
        for disp, code in QUOTE_MODES:
            if lbl == disp or lbl == code:
                return code
        return "auto"

    def _code_to_combo_display(self, code: str) -> str:
        c = re.sub(r"^[★☆⏱\s]+", "", str(code or "")).strip().upper()
        if not c or c == "AUTO":
            return AUTO_COMBO_LABEL
        for item in self._get_combo_values():
            if item != AUTO_COMBO_LABEL and _resolve_combo_code(item, self.languages) == c:
                return item
        for e in self.languages:
            if e["code"] == c:
                return format_combo_label(e)
        return c

    def _load_settings(self):
        migrated_plaintext = False
        loaded_key_raw = ""
        if SETTINGS_FILE.exists():
            try:
                with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                if isinstance(cfg, dict):
                    self.settings = dict(cfg)
                self.remember_key_var.set(bool(cfg.get("remember_key", True)))
                enc_token = str(cfg.get("api_key_dpapi", "")).strip()
                if enc_token:
                    loaded_key_raw = dpapi_decrypt_str(enc_token)
                legacy_plain = str(cfg.get("api_key", "")).strip()
                if legacy_plain:
                    if not loaded_key_raw:
                        loaded_key_raw = legacy_plain
                    migrated_plaintext = True

                saved_mode = cfg.get("api_mode_label", "")
                if saved_mode in {m[0] for m in API_MODES}:
                    self.api_mode_label.set(saved_mode)
                elif "Vertex" in str(saved_mode):
                    self.api_mode_label.set(API_MODES[1][0])
                elif "Gemini" in str(saved_mode):
                    self.api_mode_label.set(API_MODES[2][0])
                saved_rot = cfg.get("rotation_label", "")
                if saved_rot in {m[0] for m in ROTATION_MODES}:
                    self.rotation_label.set(saved_rot)
                raw_cached_models = cfg.get("cached_models", [])
                if isinstance(raw_cached_models, list) and raw_cached_models:
                    restored_m: list[tuple[str, str]] = []
                    seen_m: set[str] = set()
                    for pair in raw_cached_models:
                        if isinstance(pair, (list, tuple)) and len(pair) == 2:
                            d_s, m_s = str(pair[0]).strip(), str(pair[1]).strip()
                            if d_s and m_s and is_allowed_min35_model(m_s) and m_s not in seen_m:
                                restored_m.append((d_s, m_s))
                                seen_m.add(m_s)
                    for d_b, m_b in SUPPORTED_MODELS:
                        if m_b not in seen_m:
                            restored_m.append((d_b, m_b))
                            seen_m.add(m_b)
                    if restored_m:
                        self.dynamic_models = restored_m
                saved_model = str(cfg.get("model_label", "")).strip()
                if saved_model:
                    # Map any legacy < 3.5 label (e.g. 3.1 / 2.5 / 2.0) cleanly to allowed >= 3.5 model label
                    m_br_saved = re.search(r"\[([A-Za-z0-9][A-Za-z0-9._-]{0,63})\]\s*$", saved_model)
                    raw_saved_id = m_br_saved.group(1) if m_br_saved else saved_model
                    norm_saved_id = (
                        normalize_allowed_model_id(raw_saved_id)
                        if (
                            "gemini-" in raw_saved_id.lower()
                            or "3.1" in saved_model
                            or "2.5" in saved_model
                            or "2.0" in saved_model
                        )
                        else ""
                    )
                    mapped_lbl = SUPPORTED_MODELS[0][0]
                    for d_cur, m_cur in self.dynamic_models:
                        if (
                            (is_allowed_min35_model(m_cur) and (saved_model == m_cur or saved_model == d_cur))
                            or (norm_saved_id and m_cur == norm_saved_id)
                            or ("3.5 Flash Lite" in saved_model and m_cur == "gemini-3.5-flash-lite")
                        ):
                            mapped_lbl = d_cur
                            break
                    self.model_label.set(mapped_lbl)
                self.yellow_gap_words_var.set(str(self._sanitize_yellow_gap(cfg.get("yellow_gap_words", 3))))
                saved_proxy = str(cfg.get("network_proxy", "") or "").strip()
                self.network_proxy_var.set(saved_proxy)
                if callable(set_network_proxy):
                    try:
                        set_network_proxy(saved_proxy)
                    except Exception:
                        pass

                # Favorite & Recent Languages (Item #5)
                raw_favs = cfg.get("favorite_langs", [])
                merged_favs: list[str] = []
                for fc in list(raw_favs if isinstance(raw_favs, list) else []) + [
                    e.get("code", "") for e in self.languages if e.get("favorite")
                ]:
                    cu = str(fc or "").strip().upper()
                    if cu and cu not in ("AUTO", "XX") and cu not in merged_favs:
                        merged_favs.append(cu)
                self.favorite_langs = merged_favs
                fav_set = set(self.favorite_langs)
                for e in self.languages:
                    if str(e.get("code", "")).upper() in fav_set:
                        e["favorite"] = True

                raw_rec = cfg.get("recent_langs", [])
                clean_rec: list[str] = []
                for rc in raw_rec if isinstance(raw_rec, list) else []:
                    cu = str(rc or "").strip().upper()
                    if cu and cu not in ("AUTO", "XX") and cu not in clean_rec:
                        clean_rec.append(cu)
                self.recent_langs = clean_rec[:5]

                # Per-task paths, libraries, folders, keywords, and language selections are
                # intentionally NOT restored on fresh launch so every session starts clean (`都清空`).
                # Only general non-path workflow toggles default cleanly:
                self.dual_outputs_var.set(bool(cfg.get("dual_outputs", True)))
                self.sc1_split_up_rv_var.set(bool(cfg.get("sc1_split_up_rv", False)))
                self.sc1_balance_cols_var.set(bool(cfg.get("sc1_balance_cols", True)))
                self.sc1_hl_base_var.set("mark_colors")
                self.sc1_col1_underline_var.set(True)
                self._sync_sc1_hl_mode_vars()
                self.sc1_export_raw_var.set(bool(cfg.get("sc1_export_raw", True)))
                self.sc1_enable_ai_var.set(bool(cfg.get("sc1_enable_ai", True)))
                # Tab 1「记住当前路径」：仅当用户主动开启时才恢复上次加载的三栏路径（默认关闭 = 每次启动空白）
                self.sc1_remember_paths_var.set(self._as_strict_bool(cfg.get("sc1_remember_paths", False)))
                if self.sc1_remember_paths_var.get():
                    self._restore_sc1_remembered_paths(cfg.get("sc1_remembered_paths"))
                # 常用路径历史始终加载（仅供下拉选择；是否自动回填仍由「记住常用路径」开关决定）
                self._sc1_path_history = sanitize_sc1_path_history(cfg.get(SC1_HISTORY_SETTINGS_KEY))

                self.fa_use_titles_var.set(bool(cfg.get("fa_use_titles", True)))
                self.fa_balance_cols_var.set(bool(cfg.get("fa_balance_cols", True)))
                fa_keep_all = bool(cfg.get("fa_keep_all_paras", True))
                fa_keep_chg = bool(cfg.get("fa_keep_changed_only", False))
                if not fa_keep_all and not fa_keep_chg:
                    fa_keep_all = True
                self.fa_keep_all_paras_var.set(fa_keep_all)
                self.fa_keep_changed_only_var.set(fa_keep_chg)
                self.fa_split_up_rv_var.set(bool(cfg.get("fa_split_up_rv", False)))
                self.fa_hl_base_var.set("mark_colors")
                self.fa_col1_underline_var.set(True)
                self._sync_fa_hl_mode_vars()
                self.fa_enable_ai_var.set(bool(cfg.get("fa_enable_ai", True)))

                self.dd_export_deduped_var.set(bool(cfg.get("dd_export_deduped", True)))
                self.dd_balance_cols_var.set(bool(cfg.get("dd_balance_cols", True)))
                self.rc_enable_ai_var.set(bool(cfg.get("rc_enable_ai", True)))
                self.rc_balance_cols_var.set(bool(cfg.get("rc_balance_cols", True)))
                self.rc_dual_outputs_var.set(bool(cfg.get("rc_dual_outputs", False)))
                self.rc_col1_underline_var.set(True)
                self._sync_rc_hl_mode_vars()
                # Blue-font exclusion checkboxes MUST ALWAYS default to False on startup
                self.sc1_exclude_blue_var.set(False)
                self.fa_exclude_blue_var.set(False)
                self.wc_exclude_blue_var.set(False)
                self.rc_exclude_blue_var.set(False)
                self.fel_enable_ai_var.set(bool(cfg.get("fel_enable_ai", True)))
                self.fel_lock_lang_var.set(bool(cfg.get("fel_lock_lang", False)))
                self.fel_delete_comments_var.set(bool(cfg.get("fel_delete_comments", False)))
                self.fel_export_monolingual_var.set(bool(cfg.get("fel_export_monolingual", True)))
                if self.fel_lock_lang_var.get():
                    saved_fel_lang = str(cfg.get("fel_locked_lang_label") or "").strip()
                    saved_fel_pfx = str(cfg.get("fel_locked_tri_prefix") or "").strip()
                    if saved_fel_lang:
                        self.fel_lang_var.set(saved_fel_lang)
                    if saved_fel_pfx:
                        self.fel_tri_prefix_var.set(saved_fel_pfx)
                self.sm_enable_ai_var.set(bool(cfg.get("sm_enable_ai", True)))
                self.sm_chain_sc1_var.set(bool(cfg.get("sm_chain_sc1", False)))
                if str(cfg.get("sm_sc1_hl_base", "")) in ("mark_colors", "revisions_only"):
                    self.sm_sc1_hl_base_var.set(str(cfg.get("sm_sc1_hl_base")))
                self.sm_sc1_col1_underline_var.set(bool(cfg.get("sm_sc1_col1_underline", True)))
                self.sm_sc1_balance_cols_var.set(bool(cfg.get("sm_sc1_balance_cols", True)))
                self.sm_sc1_dual_outputs_var.set(bool(cfg.get("sm_sc1_dual_outputs", True)))
                self.sm_sc1_split_up_rv_var.set(bool(cfg.get("sm_sc1_split_up_rv", False)))
                self.sm_sc1_export_raw_var.set(bool(cfg.get("sm_sc1_export_raw", True)))
                self.sm_sc1_exclude_blue_var.set(bool(cfg.get("sm_sc1_exclude_blue", False)))
            except Exception:
                pass

        if not loaded_key_raw:
            for env_d in _env_search_dirs():
                loaded_key_raw = load_api_key_from_env(env_d)
                if loaded_key_raw:
                    break
        self._set_pool_multiline_and_sync_entry(loaded_key_raw)

        if migrated_plaintext:
            self._save_settings()

    def _sync_sc1_hl_mode_vars(self):
        if self.sc1_hl_base_var.get() == "revisions_only":
            self.sc1_highlight_mode_var.set("revisions_only")
            if getattr(self, "sc1_col1_ul_chk", None) is not None:
                self.sc1_col1_ul_chk.configure(state=tk.DISABLED)
        else:
            self.sc1_highlight_mode_var.set("all_three" if self.sc1_col1_underline_var.get() else "en_foreign")
            if getattr(self, "sc1_col1_ul_chk", None) is not None:
                self.sc1_col1_ul_chk.configure(state=tk.NORMAL)

    def _sync_sc1_hl_mode_and_save(self):
        self._sync_sc1_hl_mode_vars()
        self._save_settings()

    def _sync_fa_hl_mode_vars(self):
        if self.fa_hl_base_var.get() == "revisions_only":
            self.fa_highlight_mode_var.set("revisions_only")
            if getattr(self, "fa_col1_ul_chk", None) is not None:
                self.fa_col1_ul_chk.configure(state=tk.DISABLED)
        else:
            self.fa_highlight_mode_var.set("all_three" if self.fa_col1_underline_var.get() else "en_foreign")
            if getattr(self, "fa_col1_ul_chk", None) is not None:
                self.fa_col1_ul_chk.configure(state=tk.NORMAL)

    def _sync_fa_hl_mode_and_save(self):
        self._sync_fa_hl_mode_vars()
        self._save_settings()

    def _sync_rc_hl_mode_vars(self):
        self.rc_highlight_mode_var.set("all_three" if self.rc_col1_underline_var.get() else "en_foreign")

    def _sync_rc_hl_mode_and_save(self):
        self._sync_rc_hl_mode_vars()
        self._save_settings()

    # ---------------- Tab 1「记住当前路径」(外文三语总库 / 核对最新中英底稿 / 关联未入库包查重) ----------------

    _SC1_REMEMBER_KEYS = (
        ("library_dir", "library_dir_var"),
        ("master_path", "sc1_master_path_var"),
        ("sync_master", "sc1_sync_master_var"),
        ("dedup_dir", "sc1_dedup_dir_var"),
        ("enable_dedup", "sc1_enable_dedup_var"),
    )

    def _sc1_remember_active(self) -> bool:
        var = getattr(self, "sc1_remember_paths_var", None)
        try:
            return bool(var.get()) if var is not None else False
        except Exception:
            return False

    def _collect_sc1_remembered_paths(self) -> dict:
        out: dict = {}
        for key, attr in self._SC1_REMEMBER_KEYS:
            var = getattr(self, attr, None)
            if var is None:
                continue
            try:
                val = var.get()
            except Exception:
                continue
            out[key] = bool(val) if isinstance(var, tk.BooleanVar) else str(val or "").strip()
        return out

    @staticmethod
    def _as_strict_bool(val, default: bool = False) -> bool:
        if isinstance(val, bool):
            return val
        if isinstance(val, (int, float)):
            return bool(val)
        if isinstance(val, str):
            low = val.strip().lower()
            if low in ("true", "1", "yes", "on"):
                return True
            if low in ("false", "0", "no", "off", ""):
                return False
        return default

    def _restore_sc1_remembered_paths(self, data) -> None:
        if not isinstance(data, dict):
            return
        for key, attr in self._SC1_REMEMBER_KEYS:
            if key not in data:
                continue
            var = getattr(self, attr, None)
            if var is None:
                continue
            try:
                if isinstance(var, tk.BooleanVar):
                    var.set(self._as_strict_bool(data.get(key), False))
                else:
                    var.set(str(data.get(key) or "").strip())
            except Exception:
                pass

    def _install_sc1_remember_traces(self) -> None:
        for _key, attr in self._SC1_REMEMBER_KEYS:
            var = getattr(self, attr, None)
            if var is not None:
                try:
                    var.trace_add("write", self._on_sc1_remembered_path_changed)
                except Exception:
                    pass

    def _on_sc1_remembered_path_changed(self, *_args) -> None:
        """用户手动修改/拖入/清空三栏路径时，若已开启「记住当前路径」则延迟合并落盘（只记当前加载的那一份）。"""
        if not self._sc1_remember_active() or getattr(self, "_closing", False):
            return
        try:
            if self._sc1_remember_save_after_id is not None:
                self.root.after_cancel(self._sc1_remember_save_after_id)
        except Exception:
            pass
        try:
            self._sc1_remember_save_after_id = self.root.after(500, self._flush_sc1_remember_save)
        except Exception:
            self._sc1_remember_save_after_id = None

    def _flush_sc1_remember_save(self) -> None:
        self._sc1_remember_save_after_id = None
        if not getattr(self, "_closing", False):
            self._save_settings()

    # ----- 常用路径历史（多路径记忆下拉菜单）-----

    _SC1_HISTORY_VARS: dict = {
        "library_dir": "library_dir_var",
        "master_path": "sc1_master_path_var",
        "dedup_dir": "sc1_dedup_dir_var",
    }
    _SC1_HISTORY_CHECK_VARS: dict = {
        "master_path": "sc1_sync_master_var",
        "dedup_dir": "sc1_enable_dedup_var",
    }
    _SC1_HISTORY_LABELS: dict = {
        "library_dir": "外文三语总库",
        "master_path": "核对最新中英底稿",
        "dedup_dir": "关联未入库包查重",
    }
    # Rows on 讲道稿排查神话 step 3 that share the same history lists: var -> (field, checkbox var)
    _SM_SC1_HISTORY_TARGETS: dict = {
        "sm_sc1_lib_dir_var": ("library_dir", ""),
        "sm_sc1_dedup_dir_var": ("dedup_dir", "sm_sc1_enable_dedup_var"),
    }
    _SC1_TYPING_GRACE_S = 1.5

    def _sc1_history_snapshot(self) -> dict:
        hist = getattr(self, "_sc1_path_history", None) or {}
        return {f: list(hist.get(f) or []) for f in SC1_HISTORY_FIELDS}

    def _sc1_field_for_var(self, var_name: str) -> str:
        for field, attr in self._SC1_HISTORY_VARS.items():
            if attr == var_name:
                return field
        return ""

    def _sc1_record_path(self, field: str, path) -> bool:
        """Push `path` to the front of `field`'s history (only while「记住常用路径」is ON). Returns True if changed."""
        if field not in SC1_HISTORY_FIELDS or not self._sc1_remember_active():
            return False
        clean = _clean_history_path(path)
        if not clean:
            return False
        cur = list(self._sc1_path_history.get(field) or [])
        new = push_sc1_path_history(cur, clean)
        self._sc1_history_removed.setdefault(field, set()).discard(_sc1_path_key(clean))
        if new == cur:
            return False
        self._sc1_path_history[field] = new
        return True

    def _sc1_remember_path(self, field: str, path) -> None:
        """Remember a path used outside the main tab's own rows (e.g. 讲道稿排查神话 step 3) and persist it."""
        if self._sc1_record_path(field, path):
            self._save_settings()

    def _sc1_is_user_typing(self, field: str) -> bool:
        """True while the user is still typing into the field (Tk entry focused / recent Web keystrokes)."""
        if time.time() - float(self._sc1_typing_ts.get(field, 0.0)) < self._SC1_TYPING_GRACE_S:
            return True
        ent = {
            "library_dir": getattr(self, "ent_library_dir", None),
            "master_path": getattr(self, "ent_sc1_master_path", None),
            "dedup_dir": getattr(self, "ent_sc1_dedup_dir", None),
        }.get(field)
        if ent is None:
            return False
        try:
            return self.root.focus_get() is ent
        except Exception:
            return False

    def _sc1_capture_paths_into_history(self, force: bool = False) -> bool:
        """
        Record the three rows' current non-empty paths. Non-forced captures (every settings save) skip half-typed
        values and values already captured before (so a path the user just deleted/cleared from the list is not
        silently re-added while it still sits in the box); `force` (run start) always records.
        """
        if not self._sc1_remember_active():
            return False
        last = self.__dict__.setdefault("_sc1_last_captured", {})
        changed = False
        for field, attr in self._SC1_HISTORY_VARS.items():
            var = getattr(self, attr, None)
            if var is None:
                continue
            try:
                val = str(var.get() or "").strip()
            except Exception:
                continue
            if not val or (not force and self._sc1_is_user_typing(field)):
                continue
            key = _sc1_path_key(val)
            if not force and last.get(field) == key:
                continue
            last[field] = key
            changed = self._sc1_record_path(field, val) or changed
        return changed

    def _sc1_note_path_edit(self, var_name: str, committed: bool = False) -> None:
        """Web/Tk edit hook: keystrokes only mark 'typing'; a committed edit (blur/Enter) is remembered at once."""
        field = self._sc1_field_for_var(var_name)
        if not field:
            return
        if not committed:
            self._sc1_typing_ts[field] = time.time()
            return
        self._sc1_typing_ts.pop(field, None)
        var = getattr(self, self._SC1_HISTORY_VARS[field], None)
        if var is not None and self._sc1_record_path(field, var.get()):
            self.__dict__.setdefault("_sc1_last_captured", {})[field] = _sc1_path_key(var.get())
            self._save_settings()

    def _sc1_commit_entry(self, field: str, _event=None) -> None:
        self._sc1_note_path_edit(self._SC1_HISTORY_VARS.get(field, ""), committed=True)

    def _sm_sc1_history_pick(self, var_name: str, path: str) -> None:
        """Fill a 讲道稿排查神话 step 3 row from the shared history (leaves the main tab's rows untouched)."""
        field, chk_attr = self._SM_SC1_HISTORY_TARGETS[var_name]
        clean = _clean_history_path(path)
        if not clean:
            return
        getattr(self, var_name).set(clean)
        if chk_attr:
            getattr(self, chk_attr).set(True)
        self._sc1_record_path(field, clean)
        self._save_settings()
        if not Path(clean).exists():
            self._append_log(
                f"⚠️ 已从常用历史回填「{self._SC1_HISTORY_LABELS.get(field, field)}」，但该路径当前不存在：{clean}（可在下拉菜单中点 × 删除）",
                target_tab="quote_check",
            )
        elif field == "library_dir":
            self._warm_library_index_async(clean, target_tab="quote_check")

    def _sc1_history_pick(self, field: str, path: str) -> None:
        """Fill the row from a remembered path (and auto-tick the row's checkbox for 底稿 / 查重包)."""
        attr = self._SC1_HISTORY_VARS.get(field)
        clean = _clean_history_path(path)
        if not attr or not clean:
            return
        self._sc1_typing_ts.pop(field, None)
        getattr(self, attr).set(clean)
        chk_attr = self._SC1_HISTORY_CHECK_VARS.get(field)
        if chk_attr and getattr(self, chk_attr, None) is not None:
            getattr(self, chk_attr).set(True)
        if field == "library_dir":
            try:
                self._on_library_entry_committed()
            except Exception:
                pass
        self._sc1_record_path(field, clean)
        self.__dict__.setdefault("_sc1_last_captured", {})[field] = _sc1_path_key(clean)
        self._save_settings()
        if not Path(clean).exists():
            self._append_log(
                f"⚠️ 已从常用历史回填「{self._SC1_HISTORY_LABELS.get(field, field)}」，但该路径当前不存在：{clean}（可在下拉菜单中点 × 删除）",
                target_tab="main",
            )

    def _sc1_history_remove(self, field: str, path: str) -> None:
        if field not in SC1_HISTORY_FIELDS:
            return
        k = _sc1_path_key(path)
        if not k:
            return
        self._sc1_path_history[field] = [x for x in self._sc1_path_history.get(field, []) if _sc1_path_key(x) != k]
        self._sc1_history_removed.setdefault(field, set()).add(k)
        self._save_settings()

    def _sc1_history_clear(self, field: str) -> None:
        if field not in SC1_HISTORY_FIELDS:
            return
        dead = self._sc1_history_removed.setdefault(field, set())
        for x in self._sc1_path_history.get(field, []):
            dead.add(_sc1_path_key(x))
        self._sc1_path_history[field] = []
        self._save_settings()

    def _sc1_show_history_menu(self, field: str, anchor_widget=None) -> None:
        """Classic Tk UI: pop up the「常用历史 ▾」menu (pick / delete single / clear this row)."""
        items = list(self._sc1_path_history.get(field) or [])
        menu = tk.Menu(self.root, tearoff=0)
        if not items:
            hint = "（暂无记录）" if self._sc1_remember_active() else "（暂无记录：请先勾选「记住常用路径」）"
            menu.add_command(label=hint, state=tk.DISABLED)
        for p in items:
            name = Path(p).name or p
            menu.add_command(
                label=f"{name}    —  {p}",
                command=lambda pp=p: self._sc1_history_pick(field, pp),
            )
        if items:
            menu.add_separator()
            del_menu = tk.Menu(menu, tearoff=0)
            for p in items:
                del_menu.add_command(label=f"×  {p}", command=lambda pp=p: self._sc1_history_remove(field, pp))
            menu.add_cascade(label="删除单条记录", menu=del_menu)
            menu.add_command(label="清空本栏记录", command=lambda: self._sc1_history_clear(field))
        try:
            w = anchor_widget
            if w is not None:
                x, y = w.winfo_rootx(), w.winfo_rooty() + w.winfo_height()
            else:
                x, y = self.root.winfo_pointerx(), self.root.winfo_pointery()
            menu.tk_popup(x, y)
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass

    def _make_sc1_history_button(self, parent, field: str):
        btn = ttk.Button(parent, text="历史▾", style="Compact.TButton", width=6)
        btn.configure(command=lambda b=btn: self._sc1_show_history_menu(field, b))
        return btn

    # ----- 多开工作台窗口 -----

    def _open_new_workbench_window(self) -> None:
        """Start another independent workbench window (separate process, own tasks / languages)."""
        try:
            self._save_settings()  # the new window starts from this window's latest paths/history
        except Exception:
            pass
        try:
            launch_new_workbench_instance()
        except Exception as ex:
            messagebox.showerror("多开窗口失败", f"未能启动新的工作台窗口：{ex}")
            return
        self._append_log(
            "🪟 已启动新的工作台窗口（独立进程）：可同时处理不同语系/任务，各窗口临时目录互不干扰，设置与常用路径安全合并保存。",
            target_tab=str(getattr(self, "active_tab_key", "main") or "main")
            if getattr(self, "active_tab_key", "main") != "settings"
            else "main",
        )

    def _apply_instance_title(self, instance_no: int) -> None:
        self.instance_no = int(instance_no or 0)
        if self.instance_no >= 2:
            try:
                base = str(self.root.title() or "")
                if "窗口 #" not in base:
                    self.root.title(f"[窗口 #{self.instance_no}] {base}")
            except Exception:
                pass

    def _on_sc1_remember_toggled(self) -> None:
        if self._sc1_remember_active():
            self._sc1_last_captured = {}  # enabling remembers the paths currently loaded in the three rows
        self._save_settings()
        if self._sc1_remember_active():
            self._append_log(
                "📌 已开启「记住常用路径」：外文三语总库 / 核对最新中英底稿 / 关联未入库包查重 三栏用过的路径会加入各栏「常用历史 ▾」下拉（每栏最多 12 条，切换别的语种也不会忘记旧路径），并在批处理结束、切换重跑及下次启动时自动保留当前路径。",
                target_tab="main",
            )
        else:
            self._append_log("📌 已关闭「记住常用路径」：下次启动三栏路径将保持空白、不再新增历史记录（已存的历史仍可在「常用历史 ▾」中选择或删除）。", target_tab="main")

    def _save_settings(self):
        raw_to_store = self._pool_multiline_text.strip() or "\n".join(self._get_all_keys_list())
        enc_token = ""
        if self.remember_key_var.get() and raw_to_store:
            try:
                enc_token = dpapi_encrypt_str(raw_to_store)
            except Exception:
                enc_token = ""

        gap_val = self._get_yellow_gap_words()
        self._sync_sc1_hl_mode_vars()
        self._sync_fa_hl_mode_vars()
        self._sync_rc_hl_mode_vars()
        self._refresh_top_status_summary()
        if hasattr(self, "_sc1_path_history"):
            self._sc1_capture_paths_into_history(force=False)

        raw_proxy = self.network_proxy_var.get().strip() if hasattr(self, "network_proxy_var") else ""
        if callable(set_network_proxy):
            try:
                norm_p = set_network_proxy(raw_proxy)
                if raw_proxy and norm_p != "direct":
                    raw_proxy = norm_p
                    self.network_proxy_var.set(raw_proxy)
            except Exception:
                pass

        # Persist ONLY global settings (API keys, model/channel, favorites/recents, OAuth, column aliases);
        # strip all task paths/folders/libraries so every new launch opens completely clean.
        cfg = {
            "remember_key": self.remember_key_var.get(),
            "api_key_dpapi": enc_token,
            "api_mode_label": self.api_mode_label.get(),
            "rotation_label": self.rotation_label.get(),
            "model_label": self.model_label.get(),
            "cached_models": [[d, m] for d, m in getattr(self, "dynamic_models", SUPPORTED_MODELS)],
            "yellow_gap_words": gap_val,
            "network_proxy": raw_proxy,
            "favorite_langs": list(self.favorite_langs),
            "recent_langs": list(self.recent_langs),
            "dual_outputs": self.dual_outputs_var.get(),
            "sc1_split_up_rv": self.sc1_split_up_rv_var.get(),
            "sc1_balance_cols": self.sc1_balance_cols_var.get(),
            "sc1_export_raw": self.sc1_export_raw_var.get(),
            "sc1_enable_ai": self.sc1_enable_ai_var.get(),
            "sc1_remember_paths": self._sc1_remember_active(),
            "sc1_remembered_paths": self._collect_sc1_remembered_paths() if self._sc1_remember_active() else {},
            SC1_HISTORY_SETTINGS_KEY: self._sc1_history_snapshot(),
            "rc_enable_ai": self.rc_enable_ai_var.get(),
            "rc_balance_cols": self.rc_balance_cols_var.get(),
            "rc_dual_outputs": self.rc_dual_outputs_var.get(),
            "fa_use_titles": self.fa_use_titles_var.get(),
            "fa_balance_cols": self.fa_balance_cols_var.get(),
            "fa_keep_all_paras": self.fa_keep_all_paras_var.get(),
            "fa_keep_changed_only": self.fa_keep_changed_only_var.get(),
            "fa_split_up_rv": self.fa_split_up_rv_var.get(),
            "fa_enable_ai": self.fa_enable_ai_var.get(),
            "dd_export_deduped": self.dd_export_deduped_var.get(),
            "dd_balance_cols": self.dd_balance_cols_var.get(),
            "fel_enable_ai": self.fel_enable_ai_var.get(),
            "fel_lock_lang": self.fel_lock_lang_var.get(),
            "fel_locked_lang_label": self.fel_lang_var.get() if self.fel_lock_lang_var.get() else "",
            "fel_locked_tri_prefix": self.fel_tri_prefix_var.get().strip() if self.fel_lock_lang_var.get() else "",
            "fel_delete_comments": self.fel_delete_comments_var.get(),
            "fel_export_monolingual": self.fel_export_monolingual_var.get(),
            "sm_enable_ai": self.sm_enable_ai_var.get(),
            "sm_chain_sc1": self.sm_chain_sc1_var.get(),
            "sm_sc1_hl_base": self.sm_sc1_hl_base_var.get(),
            "sm_sc1_col1_underline": self.sm_sc1_col1_underline_var.get(),
            "sm_sc1_balance_cols": self.sm_sc1_balance_cols_var.get(),
            "sm_sc1_dual_outputs": self.sm_sc1_dual_outputs_var.get(),
            "sm_sc1_split_up_rv": self.sm_sc1_split_up_rv_var.get(),
            "sm_sc1_export_raw": self.sm_sc1_export_raw_var.get(),
            "sm_sc1_exclude_blue": self.sm_sc1_exclude_blue_var.get(),
        }
        for keep_key in (
            "ing_google_oauth_dpapi",
            "ing_col_mapping",
            "hymn_ing_google_oauth_dpapi",
            "hymn_ing_lang",
        ):
            if keep_key in self.settings:
                cfg[keep_key] = self.settings[keep_key]
        for _panel_attr in (
            "ingest_panel",
            "hymn_rev_panel",
            "hymn_ingest_panel",
            "movie_panel",
            "quality_panel",
            "foreign_mix_panel",
            "book_update_panel",
        ):
            _panel_obj = getattr(self, _panel_attr, None)
            if _panel_obj is not None and callable(getattr(_panel_obj, "export_settings_dict", None)):
                try:
                    cfg.update(_panel_obj.export_settings_dict())
                except Exception:
                    pass
        self.settings = dict(cfg)
        try:
            merged = save_settings_merged(
                SETTINGS_FILE,
                cfg,
                getattr(self, "_settings_baseline", {}) or {},
                getattr(self, "_sc1_history_removed", None),
            )
            self._settings_baseline = dict(cfg)
            self.settings = dict(merged)
            if isinstance(merged.get(SC1_HISTORY_SETTINGS_KEY), dict):
                # Pick up paths another concurrent window remembered meanwhile
                self._sc1_path_history = sanitize_sc1_path_history(merged[SC1_HISTORY_SETTINGS_KEY])
        except Exception:
            pass

    # ---------------- UI Construction ----------------

    def _build_ui(self):
        outer = tk.Frame(self.root, bg="#F3F5F2")
        self.outer_frame = outer
        outer.pack(fill=tk.BOTH, expand=True)

        try:
            dpi_scale = max(1.0, float(self.root.winfo_fpixels("1i")) / 96.0)
        except Exception:
            dpi_scale = 1.0
        sidebar_w = int(round(212 * dpi_scale))

        # Left Scalable Sidebar (DPI-scaled 212pt logical width, #F8F9F7 surface + crisp 1px #DFE4DF right border)
        self.sidebar = tk.Frame(outer, bg="#F8F9F7", width=sidebar_w)
        self.sidebar.pack(side=tk.LEFT, fill=tk.Y)
        self.sidebar.pack_propagate(False)

        tk.Frame(outer, bg="#DFE4DF", width=1).pack(side=tk.LEFT, fill=tk.Y)

        # Top Compact Brand Header
        brand_box = tk.Frame(self.sidebar, bg="#F8F9F7", padx=12, pady=12)
        brand_box.pack(side=tk.TOP, fill=tk.X)
        tk.Label(
            brand_box,
            text=APP_VERSION,
            font=(MONO_FONT_FAMILY, _ui_pt(8), "bold"),
            fg="#3D7A68",
            bg="#ECF4F1",
            padx=6,
            pady=1,
        ).pack(side=tk.RIGHT)
        try:
            from web_ui_bundle import get_logo_png_b64

            self._sidebar_logo_img = tk.PhotoImage(data=get_logo_png_b64(32))
            tk.Label(brand_box, image=self._sidebar_logo_img, bg="#F8F9F7", bd=0).pack(
                side=tk.LEFT, padx=(0, 6)
            )
        except Exception:
            pass
        tk.Label(
            brand_box,
            text="多语种整理工作台",
            font=(UI_FONT_FAMILY, _ui_pt(10), "bold"),
            fg="#1F2A26",
            bg="#F8F9F7",
            anchor=tk.W,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        tk.Frame(self.sidebar, bg="#e2e8f0", height=1).pack(side=tk.TOP, fill=tk.X, padx=12, pady=(0, 4))

        # Bottom Anchored Footer (packed BEFORE middle scrollable nav so it NEVER clips)
        sidebar_footer = tk.Frame(self.sidebar, bg="#f8fafc", padx=12, pady=10)
        sidebar_footer.pack(side=tk.BOTTOM, fill=tk.X)
        tk.Frame(sidebar_footer, bg="#e2e8f0", height=1).pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            sidebar_footer,
            text="支持拖拽文件或目录至窗口",
            font=(UI_FONT_FAMILY, _ui_pt(8)),
            fg="#475569",
            bg="#f8fafc",
            anchor=tk.W,
        ).pack(fill=tk.X, pady=(0, 6))
        upd_row = tk.Frame(sidebar_footer, bg="#f8fafc")
        upd_row.pack(fill=tk.X)

        dot_px = max(9, int(round(10 * dpi_scale)))
        self.net_status_pill = tk.Frame(
            upd_row,
            bg="#f1f5f9",
            highlightbackground="#cbd5e1",
            highlightthickness=1,
            padx=6,
            pady=3,
            cursor="hand2",
        )
        self.net_status_pill.pack(side=tk.RIGHT, padx=(6, 0))
        self.net_dot_canvas = tk.Canvas(
            self.net_status_pill,
            width=dot_px,
            height=dot_px,
            bg="#f1f5f9",
            highlightthickness=0,
            bd=0,
            cursor="hand2",
        )
        self.net_dot_canvas.pack(side=tk.LEFT, padx=(0, 4))
        self._net_dot_oval = self.net_dot_canvas.create_oval(
            1, 1, dot_px - 1, dot_px - 1, fill="#94a3b8", outline=""
        )
        self.net_status_lbl = tk.Label(
            self.net_status_pill,
            textvariable=self.net_status_text_var,
            font=(UI_FONT_FAMILY, _ui_pt(8), "bold"),
            fg="#475569",
            bg="#f1f5f9",
            cursor="hand2",
        )
        self.net_status_lbl.pack(side=tk.LEFT)
        for _nw in (self.net_status_pill, self.net_dot_canvas, self.net_status_lbl):
            _nw.bind("<Button-1>", lambda _e: self._on_network_indicator_clicked())

        self.btn_check_update = ttk.Button(
            upd_row,
            text="检查更新",
            style="Compact.TButton",
            command=self._on_manual_check_update,
        )
        self.btn_check_update.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Middle Scrollable Navigation List (auto-hiding scrollbar + mousewheel when hovered)
        nav_host = tk.Frame(self.sidebar, bg="#f8fafc")
        nav_host.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.nav_canvas = tk.Canvas(nav_host, bg="#f8fafc", highlightthickness=0, bd=0)
        self.nav_vsb = ttk.Scrollbar(nav_host, orient=tk.VERTICAL, command=self.nav_canvas.yview)
        self.nav_inner = tk.Frame(self.nav_canvas, bg="#f8fafc", padx=8, pady=2)
        self._nav_canvas_win = self.nav_canvas.create_window((0, 0), window=self.nav_inner, anchor="nw")
        self.nav_canvas.configure(yscrollcommand=self.nav_vsb.set)
        self.nav_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        def _sync_nav_scroll(_event=None):
            if not self.nav_canvas.winfo_exists():
                return
            self.nav_canvas.configure(scrollregion=self.nav_canvas.bbox("all"))
            req_h = int(self.nav_inner.winfo_reqheight())
            vis_h = int(self.nav_canvas.winfo_height())
            need_sb = vis_h > 24 and req_h > (vis_h + 2)
            if need_sb and not self._nav_sb_visible:
                self.nav_vsb.pack(side=tk.RIGHT, fill=tk.Y)
                self._nav_sb_visible = True
            elif not need_sb and self._nav_sb_visible:
                self.nav_vsb.pack_forget()
                self._nav_sb_visible = False

        def _on_nav_canvas_cfg(event):
            self.nav_canvas.itemconfigure(self._nav_canvas_win, width=event.width)
            _sync_nav_scroll()

        self.nav_inner.bind("<Configure>", _sync_nav_scroll)
        self.nav_canvas.bind("<Configure>", _on_nav_canvas_cfg)

        def _on_sidebar_wheel(event):
            if not self._nav_sb_visible or not self.nav_canvas.winfo_exists():
                return
            delta = int(getattr(event, "delta", 0))
            if delta:
                step = -1 if delta > 0 else 1
                self.nav_canvas.yview_scroll(step, "units")

        def _bind_sidebar_wheel(_e=None):
            self._sidebar_hover = True
            self.nav_canvas.bind_all("<MouseWheel>", _on_sidebar_wheel)

        def _unbind_sidebar_wheel(_e=None):
            self._sidebar_hover = False
            self.nav_canvas.unbind_all("<MouseWheel>")

        nav_host.bind("<Enter>", _bind_sidebar_wheel)
        nav_host.bind("<Leave>", _unbind_sidebar_wheel)

        self._create_sidebar_group_header("核心改点与查重", group_key="core", first=True)
        self.nav_btn_main = self._create_sidebar_tab(key="main", title="零散改点整理", group_key="core")
        self.nav_btn_recolor = self._create_sidebar_tab(key="recolor", title="同步标记目标语颜色", group_key="core")
        self.nav_btn_fa = self._create_sidebar_tab(key="fa", title="全篇改点整理", group_key="core")
        self.nav_btn_dd = self._create_sidebar_tab(key="dd", title="改点稿查重", group_key="core")
        self.nav_btn_ingest = self._create_sidebar_tab(key="ingest", title="改点入库与通读定稿", group_key="core")

        self._create_sidebar_group_header("字数与分篇定稿", group_key="final", first=False)
        self.nav_btn_wc = self._create_sidebar_tab(key="wc", title="英文字数统计", group_key="final")
        self.nav_btn_fel = self._create_sidebar_tab(key="fel", title="分part稿合并/拆分", group_key="final")
        self.nav_btn_quote_check = self._create_sidebar_tab(key="quote_check", title="讲道稿排查神话", group_key="final")
        self.nav_btn_typeset = self._create_sidebar_tab(key="typeset", title="排版组登记改点", group_key="final")
        self.nav_btn_book_update = self._create_sidebar_tab(key="book_update", title="书籍改点更新", group_key="final")

        self._create_sidebar_group_header("影视诗歌与质检", group_key="media", first=False)
        self.nav_btn_hymn_rev = self._create_sidebar_tab(key="hymn_rev", title="诗歌改点", group_key="media")
        self.nav_btn_hymn_ingest = self._create_sidebar_tab(key="hymn_ingest", title="诗歌改底稿", group_key="media")
        self.nav_btn_movie_suite = self._create_sidebar_tab(key="movie_suite", title="电影排查与改编稿", group_key="media")
        self.nav_btn_quality_suite = self._create_sidebar_tab(key="quality_suite", title="术语一致性与防卡顿", group_key="media")
        self.nav_btn_foreign_mix = self._create_sidebar_tab(key="foreign_mix", title="第三列掺杂外文检查", group_key="media")

        self._create_sidebar_group_header("全局配置", group_key="config", first=False)
        self.nav_btn_settings = self._create_sidebar_tab(key="settings", title="系统设置", group_key="config")

        # Right Content Area (cool slate-100 canvas so pure-white LabelFrame cards stand out cleanly)
        self.content_area = ttk.Frame(outer, style="Workspace.TFrame", padding=(12, 8, 12, 10))
        self.content_area.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.content_area.rowconfigure(2, weight=1)
        self.content_area.columnconfigure(0, weight=1)

        # Row 0: Sleek Elevated White Global Top Bar — Group color bar + Group badge + Active page title on left
        self.top_toolbar = tk.Frame(
            self.content_area,
            bg="#ffffff",
            highlightbackground="#cbd5e1",
            highlightthickness=1,
            padx=0,
            pady=0,
        )
        self.top_toolbar.grid(row=0, column=0, sticky=tk.EW, pady=(0, 8))

        self.top_group_accent_bar = tk.Frame(self.top_toolbar, bg="#2563eb", width=4)
        self.top_group_accent_bar.pack(side=tk.LEFT, fill=tk.Y)

        top_inner = tk.Frame(self.top_toolbar, bg="#ffffff", padx=12, pady=6)
        top_inner.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # Pack right-side compact buttons FIRST so they never clip horizontally
        if sys.platform == "win32":
            self.top_modern_ui_btn = make_secondary_button(
                top_inner,
                text="切换新版界面",
                group_key="core",
                padx=10,
                pady=3,
                command=self._switch_to_modern_ui,
            )
            self.top_modern_ui_btn.pack(side=tk.RIGHT, padx=(6, 0))

        self.top_lang_btn = make_secondary_button(
            top_inner,
            text="🌐 语种库",
            group_key="core",
            padx=10,
            pady=3,
            command=self._open_lang_manager,
        )
        self.top_lang_btn.pack(side=tk.RIGHT)

        self.top_settings_btn = make_secondary_button(
            top_inner,
            text="⚙️ 系统设置",
            group_key="config",
            padx=10,
            pady=3,
            command=lambda: self._switch_tab("settings"),
        )
        self.top_settings_btn.pack(side=tk.RIGHT, padx=(0, 6))

        self.top_clear_cache_btn = make_subtle_button(
            top_inner,
            text="🧹 清理缓存",
            padx=9,
            pady=3,
            command=self._on_clear_all_caches,
        )
        self.top_clear_cache_btn.pack(side=tk.RIGHT, padx=(0, 6))

        self.top_new_window_btn = make_subtle_button(
            top_inner,
            text="🪟 多开窗口",
            padx=9,
            pady=3,
            command=self._open_new_workbench_window,
        )
        self.top_new_window_btn.pack(side=tk.RIGHT, padx=(0, 6))

        self.top_status_lbl = tk.Label(
            top_inner,
            textvariable=self.top_status_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9)),
            fg="#475569",
            bg="#ffffff",
            cursor="hand2",
        )
        self.top_status_lbl.pack(side=tk.RIGHT, padx=(0, 10))
        self.top_status_lbl.bind("<Button-1>", lambda _e: self._switch_tab("settings"))

        self.top_indexing_var = tk.StringVar(value="")
        self.top_indexing_lbl = tk.Label(
            top_inner,
            textvariable=self.top_indexing_var,
            font=(UI_FONT_FAMILY, _ui_pt(8), "bold"),
            fg="#1d4ed8",
            bg="#eff6ff",
            padx=7,
            pady=2,
        )

        self.top_group_badge_lbl = tk.Label(
            top_inner,
            text="核心改点与查重",
            font=(UI_FONT_FAMILY, _ui_pt(8), "bold"),
            fg="#1e3a8a",
            bg="#dbeafe",
            padx=7,
            pady=2,
        )
        self.top_group_badge_lbl.pack(side=tk.LEFT, padx=(0, 8))

        tk.Label(
            top_inner,
            textvariable=self.active_section_title_var,
            font=(UI_FONT_FAMILY, _ui_pt(10), "bold"),
            fg="#0f172a",
            bg="#ffffff",
            anchor=tk.W,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Row 1: Sleek Top Update Notification Bar (hidden unless new version found)
        self.update_banner = tk.Frame(
            self.content_area,
            bg="#eff6ff",
            highlightbackground="#60a5fa",
            highlightthickness=1,
            padx=12,
            pady=6,
        )
        ttk.Button(
            self.update_banner,
            text="关闭",
            style="Compact.TButton",
            command=self.update_banner.grid_remove,
        ).pack(side=tk.RIGHT)

        _make_primary_btn(
            self.update_banner,
            text="查看说明并立即自动更新",
            padx=12,
            pady=3,
            command=lambda: self._open_update_dialog(self._latest_update_info),
        ).pack(side=tk.RIGHT, padx=(8, 8))

        self.update_banner_lbl = tk.Label(
            self.update_banner,
            text="发现新版本",
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            fg="#1d4ed8",
            bg="#eff6ff",
            anchor=tk.W,
        )
        self.update_banner_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Row 2: Tab Frames
        self.tab_main = ttk.Frame(self.content_area)
        self.tab_recolor = ttk.Frame(self.content_area)
        self.tab_fa = ttk.Frame(self.content_area)
        self.tab_dd = ttk.Frame(self.content_area)
        self.tab_ingest = ttk.Frame(self.content_area)
        self.tab_wc = ttk.Frame(self.content_area)
        self.tab_fel = ttk.Frame(self.content_area)
        self.tab_quote_check = ttk.Frame(self.content_area)
        self.tab_typeset = ttk.Frame(self.content_area)
        self.tab_book_update = ttk.Frame(self.content_area)
        self.tab_hymn_rev = ttk.Frame(self.content_area)
        self.tab_hymn_ingest = ttk.Frame(self.content_area)
        self.tab_movie_suite = ttk.Frame(self.content_area)
        self.tab_quality_suite = ttk.Frame(self.content_area)
        self.tab_foreign_mix = ttk.Frame(self.content_area)
        self.tab_settings = ttk.Frame(self.content_area)

        for tf in (
            self.tab_main,
            self.tab_recolor,
            self.tab_fa,
            self.tab_dd,
            self.tab_ingest,
            self.tab_wc,
            self.tab_fel,
            self.tab_quote_check,
            self.tab_typeset,
            self.tab_book_update,
            self.tab_hymn_rev,
            self.tab_hymn_ingest,
            self.tab_movie_suite,
            self.tab_quality_suite,
            self.tab_foreign_mix,
            self.tab_settings,
        ):
            tf.grid(row=2, column=0, sticky=tk.NSEW)

        self._build_tab1_pipeline(self.tab_main)
        self._build_tab_recolor(self.tab_recolor)
        self._build_tab2_full_article(self.tab_fa)
        self._build_tab3_dedup(self.tab_dd)
        self.ingest_panel = IngestTabPanel(self, self.tab_ingest) if IngestTabPanel is not None else None
        self._build_tab4_word_counter(self.tab_wc)
        self._build_tab5_part_merge(self.tab_fel)
        self._build_tab7_quote_checker(self.tab_quote_check)
        self._build_tab8_typeset_registrar(self.tab_typeset)
        self.book_update_panel = (
            BookUpdateTabPanel(self, self.tab_book_update) if BookUpdateTabPanel is not None else None
        )
        self.hymn_rev_panel = HymnRevisionTabPanel(self, self.tab_hymn_rev) if HymnRevisionTabPanel is not None else None
        self.hymn_ingest_panel = (
            HymnBaseIngestTabPanel(self, self.tab_hymn_ingest) if HymnBaseIngestTabPanel is not None else None
        )
        self.movie_panel = MovieSuiteTabPanel(self, self.tab_movie_suite) if MovieSuiteTabPanel is not None else None
        self.quality_panel = (
            QualitySuiteTabPanel(self, self.tab_quality_suite) if QualitySuiteTabPanel is not None else None
        )
        self.foreign_mix_panel = (
            ForeignMixTabPanel(self, self.tab_foreign_mix) if ForeignMixTabPanel is not None else None
        )
        self._build_tab6_settings(self.tab_settings)

        self._switch_tab("main")

    _SIDEBAR_GROUP_THEMES = {
        "core": {
            "hdr_bg": "#E8F1EE",
            "hdr_border": "#C5DCD3",
            "hdr_bar": "#3D7A68",
            "hdr_fg": "#2B5E4E",
            "act_bg": "#FFFFFF",
            "act_bar": "#3D7A68",
            "act_fg": "#3D7A68",
            "hov_bg": "#EDF2EF",
            "hov_bar": "#75A898",
            "idle_rail": "#D5E2DD",
        },
        "final": {
            "hdr_bg": "#EAEFF2",
            "hdr_border": "#CCD8E0",
            "hdr_bar": "#5A788A",
            "hdr_fg": "#3B5868",
            "act_bg": "#FFFFFF",
            "act_bar": "#3D7A68",
            "act_fg": "#3D7A68",
            "hov_bg": "#EDF2EF",
            "hov_bar": "#75A898",
            "idle_rail": "#D5DCE0",
        },
        "media": {
            "hdr_bg": "#EFEBF2",
            "hdr_border": "#D9D0E0",
            "hdr_bar": "#7D6B8D",
            "hdr_fg": "#5B4B6A",
            "act_bg": "#FFFFFF",
            "act_bar": "#3D7A68",
            "act_fg": "#3D7A68",
            "hov_bg": "#EDF2EF",
            "hov_bar": "#75A898",
            "idle_rail": "#DDD7E3",
        },
        "config": {
            "hdr_bg": "#F3EFE8",
            "hdr_border": "#E2D7C6",
            "hdr_bar": "#9A7B56",
            "hdr_fg": "#6B5339",
            "act_bg": "#FFFFFF",
            "act_bar": "#3D7A68",
            "act_fg": "#3D7A68",
            "hov_bg": "#EDF2EF",
            "hov_bar": "#75A898",
            "idle_rail": "#E3DCD1",
        },
    }

    def _create_sidebar_group_header(self, text: str, group_key: str = "core", first: bool = False):
        theme = self._SIDEBAR_GROUP_THEMES.get(group_key, self._SIDEBAR_GROUP_THEMES["core"])
        if not first:
            sep = tk.Frame(self.nav_inner, bg="#e2e8f0", height=1)
            sep.pack(fill=tk.X, padx=2, pady=(10, 6))
        hdr_card = tk.Frame(
            self.nav_inner,
            bg=theme["hdr_bg"],
            highlightbackground=theme["hdr_border"],
            highlightthickness=1,
        )
        hdr_card.pack(fill=tk.X, pady=(4 if first else 0, 4))
        hdr_bar = tk.Frame(hdr_card, bg=theme["hdr_bar"], width=4)
        hdr_bar.pack(side=tk.LEFT, fill=tk.Y)
        tk.Label(
            hdr_card,
            text=f"◆ {text}",
            font=(UI_FONT_FAMILY, _ui_pt(8), "bold"),
            fg=theme["hdr_fg"],
            bg=theme["hdr_bg"],
            anchor=tk.W,
            padx=8,
            pady=4,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _create_sidebar_tab(self, key: str, title: str, subtitle: str = "", group_key: str = "core") -> tk.Frame:
        theme = self._SIDEBAR_GROUP_THEMES.get(group_key, self._SIDEBAR_GROUP_THEMES["core"])
        item = tk.Frame(self.nav_inner, bg="#f8fafc", cursor="hand2")
        item.pack(fill=tk.X, padx=(8, 0), pady=1)

        bar = tk.Frame(item, bg=theme["idle_rail"], width=3)
        bar.pack(side=tk.LEFT, fill=tk.Y)

        lbl_title = tk.Label(
            item,
            text=title,
            font=(UI_FONT_FAMILY, _ui_pt(9)),
            fg="#334155",
            bg="#f8fafc",
            anchor=tk.W,
            padx=10,
            pady=7,
            cursor="hand2",
        )
        lbl_title.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self._nav_items[key] = {
            "card": item,
            "bar": bar,
            "title": lbl_title,
            "theme": theme,
        }

        def _on_click(_e=None):
            self._switch_tab(key)

        def _on_enter(_e=None):
            if self.active_tab_key != key:
                item.configure(bg=theme["hov_bg"])
                lbl_title.configure(bg=theme["hov_bg"], fg="#0f172a")
                bar.configure(bg=theme["hov_bar"])

        def _on_leave(_e=None):
            if self.active_tab_key != key:
                item.configure(bg="#f8fafc")
                lbl_title.configure(bg="#f8fafc", fg="#334155")
                bar.configure(bg=theme["idle_rail"])

        for w in (item, bar, lbl_title):
            w.bind("<Button-1>", _on_click)
        item.bind("<Enter>", _on_enter)
        item.bind("<Leave>", _on_leave)
        return item

    def _reset_tab_state(self, tab_key: str):
        """Completely clear all previous-run traces (files, paths, output dirs, language, prefix, logs) for `tab_key`."""
        today_str = datetime.now().strftime("%Y%m%d")
        self._tab_needs_autoclear.discard(tab_key)

        if tab_key == "main":
            self.input_docx_var.set("")
            self.output_dir_var.set("")
            if not self._sc1_remember_active():
                # 未开启「记住当前路径」时保持原有行为：批处理结束 / 切换重跑时一并清空三栏路径
                self.library_dir_var.set("")
                self.sc1_sync_master_var.set(False)
                self.sc1_master_path_var.set("")
                self.sc1_enable_dedup_var.set(False)
                self.sc1_dedup_dir_var.set("")
            self.sc1_exclude_blue_var.set(False)
            self.lang_var.set(AUTO_COMBO_LABEL)
            self.sc1_naming_mode_var.set("scattered")
            self.sc1_keyword_var.set("")
            self.doc_name_var.set("")
            self.progress_var.set(0.0)
            self.pct_timer_var.set("0%")
            self.stage_var.set("状态：就绪（上次任务记录已自动清空，请选择新文档与目录）")
            if getattr(self, "log_text", None) is not None:
                self._clear_log_widget(self.log_text)
        elif tab_key == "recolor":
            self.rc_files.clear()
            self._rc_batch_completed = False
            self.rc_output_dir_var.set("")
            self.rc_lang_var.set(AUTO_COMBO_LABEL)
            self.rc_date_var.set(today_str)
            self.rc_exclude_blue_var.set(False)
            if hasattr(self, "rc_tree"):
                self._rc_refresh_tree()
            self.rc_progress_var.set(0.0)
            self.rc_pct_timer_var.set("0%")
            self.rc_stage_var.set("状态：就绪（上次任务记录已自动清空，请拖入人工调整后的三语改点稿）")
            if getattr(self, "rc_log_text", None) is not None:
                self._clear_log_widget(self.rc_log_text)
        elif tab_key == "fa":
            if getattr(self, "fa_titles_text", None) is not None:
                self.fa_titles_text.configure(state=tk.NORMAL)
                self.fa_titles_text.delete("1.0", tk.END)
                if not self.fa_use_titles_var.get():
                    self.fa_titles_text.configure(state=tk.DISABLED)
            self.fa_master_dir_var.set("")
            self.fa_library_dir_var.set("")
            self.fa_output_dir_var.set("")
            self.fa_enable_dedup_var.set(False)
            self.fa_dedup_dir_var.set("")
            self.fa_exclude_blue_var.set(False)
            self.fa_lang_var.set(AUTO_COMBO_LABEL)
            self.fa_date_var.set(today_str)
            self._fa_update_title_count()
            self.fa_progress_var.set(0.0)
            self.fa_pct_timer_var.set("0%")
            self.fa_stage_var.set("状态：就绪（上次任务记录已自动清空，请设定新篇目与目录）")
            if getattr(self, "fa_log_text", None) is not None:
                self._clear_log_widget(self.fa_log_text)
        elif tab_key == "dd":
            self.dd_files.clear()
            self._dd_batch_completed = False
            self.dd_pkg_dir_var.set("")
            self.dd_out_dir_var.set("")
            self.dd_date_var.set(today_str)
            if hasattr(self, "dd_tree"):
                self._dd_refresh_tree()
            self.dd_progress_var.set(0.0)
            self.dd_pct_timer_var.set("0%")
            self.dd_stage_var.set("状态：就绪（上次任务记录已自动清空，请拖入待查重文档）")
            if getattr(self, "dd_log_text", None) is not None:
                self._clear_log_widget(self.dd_log_text)
        elif tab_key == "ingest":
            if getattr(self, "ingest_panel", None) is not None:
                self.ingest_panel.reset_subtab(None)
        elif tab_key == "wc":
            self.wc_files.clear()
            self._wc_batch_completed = False
            self.wc_lang_var.set(AUTO_COMBO_LABEL)
            self.wc_date_var.set(today_str)
            self.wc_naming_mode_var.set("keep")
            self.wc_keyword_var.set("")
            self.wc_save_mode_var.set("inplace")
            self.wc_copy_dir_var.set("")
            # wc_count_mode_var / wc_exclude_blue_var are kept, so the next batch is counted the same way
            if getattr(self, "wc_log_text", None) is not None:
                self._clear_log_widget(self.wc_log_text)
            if hasattr(self, "wc_tree"):
                self._wc_refresh_previews()
        elif tab_key == "fel":
            self.fel_files.clear()
            self._fel_inspect_cache.clear()
            self._fel_batch_completed = False
            self._fel_output_was_auto = False
            self.fel_output_dir_var.set("")
            if not self.fel_lock_lang_var.get():
                self.fel_lang_var.set(AUTO_COMBO_LABEL)
                self.fel_tri_prefix_var.set("")
            self.fel_date_var.set(today_str)
            self.fel_split_whole_files.clear()
            self.fel_split_ref_dir_var.set("")
            self.fel_split_out_dir_var.set("")
            self.fel_split_date_var.set(today_str)
            if hasattr(self, "fel_split_tree"):
                self._fel_split_refresh_list()
            if hasattr(self, "fel_tree"):
                self._fel_refresh_previews()
            self.fel_progress_var.set(0.0)
            self.fel_pct_timer_var.set("0%")
            self.fel_stage_var.set("状态：就绪（上次任务记录已自动清空，请拖入新一批文稿）")
            if getattr(self, "fel_log_text", None) is not None:
                self._clear_log_widget(self.fel_log_text)
        elif tab_key == "quote_check":
            self.sm_direct_files.clear()
            if getattr(self, "sm_titles_text", None) is not None:
                self.sm_titles_text.delete("1.0", tk.END)
            self.sm_search_dir_var.set("")
            self.sm_lib_dir_var.set("")
            self.sm_output_dir_var.set("")
            self.sm_output_mode_var.set("merged")
            self.sm_date_var.set(today_str)
            self.sm_last_merged_path = ""
            self.sm_last_extracted_paths.clear()
            self.sm_sc1_output_dir_var.set("")
            self.sm_sc1_keyword_var.set("")
            self._sm_update_chain_status()
            self._sm_update_summary()
            self.sm_progress_var.set(0.0)
            self.sm_pct_timer_var.set("0%")
            self.sm_stage_var.set("状态：就绪（上次任务记录已自动清空，请设定讲道稿与中英神话总库后开始排查）")
            if getattr(self, "sm_log_text", None) is not None:
                self._clear_log_widget(self.sm_log_text)
        elif tab_key == "typeset":
            self.ts_before_dir_var.set("")
            self.ts_after_dir_var.set("")
            self.ts_output_dir_var.set("")
            self.ts_scheme_var.set("scheme1")
            self.ts_date_var.set(today_str)
            self._ts_refresh_summary()
            self.ts_progress_var.set(0.0)
            self.ts_pct_timer_var.set("0%")
            self.ts_stage_var.set("状态：就绪（上次任务记录已自动清空，请拖入或选择「改前 / 改后」文件夹）")
            if getattr(self, "ts_log_text", None) is not None:
                self._clear_log_widget(self.ts_log_text)
        elif tab_key == "hymn_rev":
            if getattr(self, "hymn_rev_panel", None) is not None:
                self.hymn_rev_panel.reset_state()
        elif tab_key == "hymn_ingest":
            if getattr(self, "hymn_ingest_panel", None) is not None:
                self.hymn_ingest_panel.reset_state()
        elif tab_key == "movie_suite":
            if getattr(self, "movie_panel", None) is not None:
                self.movie_panel.reset_state()
        elif tab_key == "quality_suite":
            if getattr(self, "quality_panel", None) is not None:
                self.quality_panel.reset_state()
        elif tab_key == "foreign_mix":
            if getattr(self, "foreign_mix_panel", None) is not None:
                self.foreign_mix_panel.reset_state()
        elif tab_key == "book_update":
            if getattr(self, "book_update_panel", None) is not None:
                self.book_update_panel.reset_state()

    def _consume_tab_autoclear(self, tab_key: str) -> bool:
        """If `tab_key` completed a previous run, reset all its fields cleanly before accepting new inputs."""
        if not self.is_running and tab_key in self._tab_needs_autoclear:
            self._reset_tab_state(tab_key)
            return True
        return False

    def _switch_tab(self, key: str):
        prev_key = self.active_tab_key
        if not self.is_running:
            if prev_key != key and prev_key in self._tab_needs_autoclear:
                self._reset_tab_state(prev_key)
            if key in self._tab_needs_autoclear:
                self._reset_tab_state(key)
            if (prev_key == "ingest" or key == "ingest") and getattr(self, "ingest_panel", None) is not None:
                self.ingest_panel.on_parent_tab_switched()
            for _pk, _pa in (
                ("hymn_rev", "hymn_rev_panel"),
                ("hymn_ingest", "hymn_ingest_panel"),
                ("movie_suite", "movie_panel"),
                ("quality_suite", "quality_panel"),
                ("foreign_mix", "foreign_mix_panel"),
                ("book_update", "book_update_panel"),
            ):
                if (prev_key == _pk or key == _pk) and getattr(self, _pa, None) is not None:
                    getattr(self, _pa).on_parent_tab_switched()
        self.active_tab_key = key
        self.active_section_title_var.set(self._SECTION_TITLES.get(key, "多语种整理工作台"))
        grp_k = TAB_TO_GROUP.get(key, "core")
        grp_pal = get_group_palette(grp_k)
        if hasattr(self, "top_group_accent_bar"):
            self.top_group_accent_bar.configure(bg=grp_pal["accent"])
        if hasattr(self, "top_group_badge_lbl"):
            self.top_group_badge_lbl.configure(
                text=grp_pal["label"],
                bg=grp_pal["badge_bg"],
                fg=grp_pal["badge_fg"],
            )
        tab_map = {
            "main": self.tab_main,
            "recolor": self.tab_recolor,
            "fa": self.tab_fa,
            "dd": self.tab_dd,
            "ingest": self.tab_ingest,
            "wc": self.tab_wc,
            "fel": self.tab_fel,
            "quote_check": self.tab_quote_check,
            "typeset": self.tab_typeset,
            "book_update": self.tab_book_update,
            "hymn_rev": self.tab_hymn_rev,
            "hymn_ingest": self.tab_hymn_ingest,
            "movie_suite": self.tab_movie_suite,
            "quality_suite": self.tab_quality_suite,
            "foreign_mix": self.tab_foreign_mix,
            "settings": self.tab_settings,
        }
        for k, frame in tab_map.items():
            if k == key:
                frame.grid(row=2, column=0, sticky=tk.NSEW)
            else:
                frame.grid_remove()

        for k, parts in self._nav_items.items():
            is_act = k == key
            theme = parts.get("theme") or self._SIDEBAR_GROUP_THEMES["core"]
            bg = theme["act_bg"] if is_act else "#f8fafc"
            bar_c = theme["act_bar"] if is_act else theme["idle_rail"]
            fg_t = theme["act_fg"] if is_act else "#334155"
            fnt = (UI_FONT_FAMILY, _ui_pt(9), "bold") if is_act else (UI_FONT_FAMILY, _ui_pt(9))

            parts["card"].configure(bg=bg)
            parts["bar"].configure(bg=bar_c, width=(4 if is_act else 3))
            parts["title"].configure(bg=bg, fg=fg_t, font=fnt)

    # ---------------- Auto-Update Banner & Dialog Triggers ----------------

    def _show_update_banner(self, info: dict):
        self._latest_update_info = info
        v_str = str(info.get("latest_version") or "").lstrip("vV")
        if not v_str:
            return
        self.update_banner_lbl.configure(text=f"发现新版本 v{v_str}（点击即可更新）")
        self.update_banner.grid(row=1, column=0, sticky=tk.EW, pady=(0, 8))

    def _start_auto_update_check_async(self):
        if not callable(check_for_updates):
            return

        def _bg():
            try:
                info = check_for_updates(current_version=RAW_APP_VERSION)
                if isinstance(info, dict) and info.get("has_update"):
                    self.log_queue.put(("update_available", info))
            except Exception:
                pass

        threading.Thread(target=_bg, daemon=True).start()

    def _open_update_dialog(self, initial_info: dict | None = None):
        SoftwareUpdateDialog(self.root, app=self, initial_info=initial_info)

    def _on_manual_check_update(self):
        self._trigger_network_health_check_async(show_popup=False)
        self._open_update_dialog(initial_info=None)

    def _apply_net_indicator_visual(self, info: dict):
        self._last_net_health = dict(info or {})
        state = str(info.get("state") or "checking")
        short_lbl = str(info.get("short_label") or "网络正常")
        if state == "ok":
            pill_bg, border_c, dot_c, fg_c, txt = "#dcfce7", "#86efac", "#16a34a", "#15803d", short_lbl
        elif state == "ai_blocked":
            pill_bg, border_c, dot_c, fg_c, txt = "#fef3c7", "#fcd34d", "#d97706", "#b45309", "AI受限"
        elif state == "offline":
            pill_bg, border_c, dot_c, fg_c, txt = "#fee2e2", "#fca5a5", "#dc2626", "#b91c1c", "无网络"
        else:
            pill_bg, border_c, dot_c, fg_c, txt = "#f1f5f9", "#cbd5e1", "#94a3b8", "#475569", "检测中"

        self.net_status_text_var.set(txt)
        try:
            if hasattr(self, "net_status_pill") and self.net_status_pill.winfo_exists():
                self.net_status_pill.configure(bg=pill_bg, highlightbackground=border_c)
                self.net_dot_canvas.configure(bg=pill_bg)
                self.net_dot_canvas.itemconfigure(self._net_dot_oval, fill=dot_c)
                self.net_status_lbl.configure(bg=pill_bg, fg=fg_c)
        except Exception:
            pass

    def _trigger_network_health_check_async(self, show_popup: bool = False):
        if not callable(check_network_health):
            return
        if self._net_probe_inflight and not show_popup:
            return
        self._net_probe_inflight = True
        if show_popup:
            self._apply_net_indicator_visual({"state": "checking", "short_label": "检测中"})

        def _probe_worker():
            try:
                res = check_network_health(timeout=4.5)
            except Exception as ex:
                res = {
                    "state": "offline",
                    "ai_ok": False,
                    "github_ok": False,
                    "short_label": "无网络",
                    "detail": f"🔴 网络连通性检测异常：{ex}",
                }
            finally:
                self._net_probe_inflight = False
            self.log_queue.put(("net_health_result", (res, show_popup)))

        threading.Thread(target=_probe_worker, daemon=True).start()

    def _periodic_network_health_tick(self):
        self._net_check_after_id = None
        if self._closing or not self.root.winfo_exists():
            return
        self._trigger_network_health_check_async(show_popup=False)
        self._net_check_after_id = self.root.after(45000, self._periodic_network_health_tick)

    def _on_network_indicator_clicked(self):
        if hasattr(self, "network_proxy_var") and callable(normalize_proxy_setting):
            raw_p = self.network_proxy_var.get().strip()
            if raw_p:
                try:
                    norm_p = normalize_proxy_setting(raw_p)
                    if callable(set_network_proxy):
                        set_network_proxy(norm_p)
                except ValueError as ve:
                    messagebox.showwarning("网络代理格式有误", str(ve))
                    self._switch_tab("settings")
                    return
            elif callable(set_network_proxy):
                set_network_proxy("")
        self._save_settings()
        self._trigger_network_health_check_async(show_popup=True)

    @staticmethod
    def _make_interactive_drop_zone(parent: tk.Misc, text: str, on_click, group_key: str = "core") -> tk.Frame:
        return make_themed_drop_banner(parent, text=text, on_click=on_click, group_key=group_key)

    # ---------------- Tab 1: 零散改点整理 ----------------

    def _build_tab1_pipeline(self, main: ttk.Frame):
        _pw, upper, lower = _make_vertical_paned(
            main, upper_weight=0, lower_weight=1, min_top=250, min_bottom=100
        )

        # 1. Paths, Naming, Column Balance & Dedup Options Frame
        path_frame = ttk.LabelFrame(
            upper,
            text=" 1. 文档、总库路径、最新中英底稿核对与命名/查重设置（支持拖拽文件或文件夹到对应输入框） ",
            padding=8,
        )
        path_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        path_frame.columnconfigure(1, weight=1)

        self.lbl_input_docx = ttk.Label(path_frame, text="待整理文档/目录：")
        self.lbl_input_docx.grid(row=0, column=0, sticky=tk.W, pady=2)
        self.ent_input_docx = ttk.Entry(path_frame, textvariable=self.input_docx_var)
        self.ent_input_docx.grid(row=0, column=1, sticky=tk.EW, pady=2, padx=4)
        inp_btns = ttk.Frame(path_frame)
        inp_btns.grid(row=0, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(inp_btns, text="选文件...", style="Compact.TButton", command=self._browse_input).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(inp_btns, text="选文件夹...", style="Compact.TButton", command=self._browse_input_dir).pack(
            side=tk.LEFT, padx=2
        )
        self.btn_refresh_input = ttk.Button(
            inp_btns,
            text="刷新",
            style="Compact.TButton",
            command=self._refresh_input_docx_status,
        )
        self.btn_refresh_input.pack(side=tk.LEFT, padx=2)

        self.lbl_library_dir = ttk.Label(path_frame, text="对应语种总库目录：")
        self.lbl_library_dir.grid(row=1, column=0, sticky=tk.W, pady=2)
        self.ent_library_dir = ttk.Entry(path_frame, textvariable=self.library_dir_var)
        self.ent_library_dir.grid(row=1, column=1, sticky=tk.EW, pady=2, padx=4)
        self.ent_library_dir.bind("<Return>", self._on_library_entry_committed)
        self.ent_library_dir.bind("<FocusOut>", self._on_library_entry_committed)
        self.ent_library_dir.bind("<Return>", lambda e: self._sc1_commit_entry("library_dir", e), add="+")
        self.ent_library_dir.bind("<FocusOut>", lambda e: self._sc1_commit_entry("library_dir", e), add="+")
        lib_btns = ttk.Frame(path_frame)
        lib_btns.grid(row=1, column=2, columnspan=2, sticky=tk.W)
        self.btn_sc1_lib_history = self._make_sc1_history_button(lib_btns, "library_dir")
        self.btn_sc1_lib_history.pack(side=tk.LEFT, padx=2)
        ttk.Button(lib_btns, text="浏览...", style="Compact.TButton", command=self._browse_library).pack(
            side=tk.LEFT, padx=2
        )
        self.btn_refresh_lib = ttk.Button(
            lib_btns,
            text="刷新总库",
            style="Compact.TButton",
            command=lambda: self._refresh_library_index_manual(self.library_dir_var.get(), target_tab="main"),
        )
        self.btn_refresh_lib.pack(side=tk.LEFT, padx=2)
        self.chk_sc1_remember_paths = ttk.Checkbutton(
            lib_btns,
            text="记住常用路径",
            variable=self.sc1_remember_paths_var,
            command=self._on_sc1_remember_toggled,
        )
        self.chk_sc1_remember_paths.pack(side=tk.LEFT, padx=(6, 2))

        self.lbl_output_dir = ttk.Label(path_frame, text="输出保存目录：")
        self.lbl_output_dir.grid(row=2, column=0, sticky=tk.W, pady=2)
        self.ent_output_dir = ttk.Entry(path_frame, textvariable=self.output_dir_var)
        self.ent_output_dir.grid(row=2, column=1, sticky=tk.EW, pady=2, padx=4)
        out_btns = ttk.Frame(path_frame)
        out_btns.grid(row=2, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(out_btns, text="浏览...", style="Compact.TButton", command=self._browse_output).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(out_btns, text="打开目录", style="Compact.TButton", command=self._open_output_dir).pack(
            side=tk.LEFT, padx=2
        )

        # Item #6: Sync Pending Manuscript with Latest CN-EN Master (File or Folder)
        self.chk_sc1_master = ttk.Checkbutton(
            path_frame,
            text="核对最新中英底稿：",
            variable=self.sc1_sync_master_var,
            command=self._save_settings,
        )
        self.chk_sc1_master.grid(row=3, column=0, sticky=tk.W, pady=2)
        self.ent_sc1_master_path = ttk.Entry(path_frame, textvariable=self.sc1_master_path_var)
        self.ent_sc1_master_path.grid(row=3, column=1, sticky=tk.EW, pady=2, padx=4)
        self.ent_sc1_master_path.bind("<Return>", lambda e: self._sc1_commit_entry("master_path", e), add="+")
        self.ent_sc1_master_path.bind("<FocusOut>", lambda e: self._sc1_commit_entry("master_path", e), add="+")
        master_btns = ttk.Frame(path_frame)
        master_btns.grid(row=3, column=2, columnspan=2, sticky=tk.W)
        self.btn_sc1_master_history = self._make_sc1_history_button(master_btns, "master_path")
        self.btn_sc1_master_history.pack(side=tk.LEFT, padx=2)
        ttk.Button(
            master_btns,
            text="选文件...",
            style="Compact.TButton",
            command=self._browse_sc1_master_file,
        ).pack(side=tk.LEFT, padx=2)
        ttk.Button(
            master_btns,
            text="选文件夹...",
            style="Compact.TButton",
            command=self._browse_sc1_master_dir,
        ).pack(side=tk.LEFT, padx=2)

        # Optional Dedup Package Row
        self.chk_sc1_dedup = ttk.Checkbutton(
            path_frame,
            text="关联「未入库改点包」查重：",
            variable=self.sc1_enable_dedup_var,
            command=self._save_settings,
        )
        self.chk_sc1_dedup.grid(row=4, column=0, sticky=tk.W, pady=2)
        self.ent_sc1_dedup_dir = ttk.Entry(path_frame, textvariable=self.sc1_dedup_dir_var)
        self.ent_sc1_dedup_dir.grid(row=4, column=1, sticky=tk.EW, pady=2, padx=4)
        self.ent_sc1_dedup_dir.bind("<Return>", lambda e: self._sc1_commit_entry("dedup_dir", e), add="+")
        self.ent_sc1_dedup_dir.bind("<FocusOut>", lambda e: self._sc1_commit_entry("dedup_dir", e), add="+")
        dedup_btns = ttk.Frame(path_frame)
        dedup_btns.grid(row=4, column=2, columnspan=2, sticky=tk.W)
        self.btn_sc1_dedup_history = self._make_sc1_history_button(dedup_btns, "dedup_dir")
        self.btn_sc1_dedup_history.pack(side=tk.LEFT, padx=2)
        ttk.Button(dedup_btns, text="浏览...", style="Compact.TButton", command=self._browse_sc1_dedup_dir).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Label(dedup_btns, text="自动剔除发译者版重复段", foreground="#475569").pack(side=tk.LEFT, padx=4)

        # Target Language + Core Output Options Row
        opt_row1 = ttk.Frame(path_frame)
        opt_row1.grid(row=5, column=0, columnspan=4, sticky=tk.EW, pady=(4, 1))

        ttk.Label(opt_row1, text="目标语种：").pack(side=tk.LEFT)
        self.lang_cb = ttk.Combobox(
            opt_row1,
            textvariable=self.lang_var,
            values=self._get_combo_values(),
            width=28,
        )
        self.lang_cb.pack(side=tk.LEFT, padx=(4, 6))
        self.lang_cb.bind("<<ComboboxSelected>>", self._on_tab1_lang_selected)
        ttk.Button(
            opt_row1,
            text="管理语种...",
            style="Compact.TButton",
            command=self._open_lang_manager,
        ).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Checkbutton(
            opt_row1,
            text="三语列宽自动拉齐",
            variable=self.sc1_balance_cols_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Checkbutton(
            opt_row1,
            text="同时输出完整留底版与无改点版",
            variable=self.dual_outputs_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Checkbutton(
            opt_row1,
            text="分开输出改点(UP)与重译(RV)文档",
            variable=self.sc1_split_up_rv_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT)

        # Highlight Mode + Default Col 1 Chinese Underline Checkbox + Raw Trilingual Export Checkbox
        opt_row_hl = ttk.Frame(path_frame)
        opt_row_hl.grid(row=6, column=0, columnspan=4, sticky=tk.EW, pady=1)
        ttk.Label(opt_row_hl, text="标色选项：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            opt_row_hl,
            text="英外标色（英黄/青 ｜ 外浅蓝底纹/浅灰）",
            value="mark_colors",
            variable=self.sc1_hl_base_var,
            command=self._sync_sc1_hl_mode_and_save,
        ).pack(side=tk.LEFT, padx=(2, 6))
        self.sc1_col1_ul_chk = ttk.Checkbutton(
            opt_row_hl,
            text="中文列对应改点标记下划线",
            variable=self.sc1_col1_underline_var,
            command=self._sync_sc1_hl_mode_and_save,
        )
        self.sc1_col1_ul_chk.pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(
            opt_row_hl,
            text="仅输出对比修订",
            value="revisions_only",
            variable=self.sc1_hl_base_var,
            command=self._sync_sc1_hl_mode_and_save,
        ).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(
            opt_row_hl,
            text="导出对比前的「提取三语原稿」供核对",
            variable=self.sc1_export_raw_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT)

        # Naming Mode Selector Row
        opt_row_name = ttk.Frame(path_frame)
        opt_row_name.grid(row=7, column=0, columnspan=4, sticky=tk.EW, pady=1)

        ttk.Label(opt_row_name, text="命名模式：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            opt_row_name,
            text=f"零散标准命名 ({"God's words"} [in 关键词])",
            value="scattered",
            variable=self.sc1_naming_mode_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(4, 6))
        ttk.Label(opt_row_name, text="关键词(可留空)：", foreground="#475569").pack(side=tk.LEFT)
        ent_kw = ttk.Entry(opt_row_name, textvariable=self.sc1_keyword_var, width=12)
        ent_kw.pack(side=tk.LEFT, padx=(2, 14))
        ent_kw.bind("<KeyRelease>", self._on_sc1_keyword_typed)

        ttk.Radiobutton(
            opt_row_name,
            text="自定义 / 原文档名：",
            value="keep",
            variable=self.sc1_naming_mode_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 4))
        ent_custom = ttk.Entry(opt_row_name, textvariable=self.doc_name_var, width=18)
        ent_custom.pack(side=tk.LEFT)
        ent_custom.bind("<KeyRelease>", self._on_sc1_custom_name_typed)

        opt_row3 = ttk.Frame(path_frame)
        opt_row3.grid(row=8, column=0, columnspan=4, sticky=tk.EW, pady=(1, 0))
        ttk.Checkbutton(
            opt_row3,
            text="使用 AI 辅助分级与中/外精准对齐（无 Key 或受限自动切换本地估算标色）",
            variable=self.sc1_enable_ai_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 14))
        self.chk_sc1_exclude_blue = ttk.Checkbutton(
            opt_row3,
            text="算字数时排除英文列蓝色字体",
            variable=self.sc1_exclude_blue_var,
        )
        self.chk_sc1_exclude_blue.pack(side=tk.LEFT)

        # 2. One-Click Primary Action & Determinate Progress Frame
        act_frame = ttk.LabelFrame(
            upper,
            text=" 2. 一键执行与实时进度（最新底稿无损核对 · 三列同步标色 · 原稿蓝/红字逐字保留 · 单文件平铺输出） ",
            padding=8,
        )
        act_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))

        btn_row = ttk.Frame(act_frame)
        btn_row.pack(fill=tk.X)
        btn_row.columnconfigure(0, weight=1)

        self.btn_oneclick = _make_primary_btn(
            btn_row,
            text="一键输出定稿",
            font=(UI_FONT_FAMILY, _ui_pt(10), "bold"),
            pady=7,
            command=self._on_run_oneclick,
        )
        self.btn_oneclick.grid(row=0, column=0, sticky=tk.EW)
        self.btn_all = self.btn_oneclick

        prog_info = ttk.Frame(act_frame)
        prog_info.pack(fill=tk.X, pady=(6, 2))

        self.pct_lbl = ttk.Label(
            prog_info,
            textvariable=self.pct_timer_var,
            font=("Consolas", 9, "bold"),
            foreground="#0f172a",
        )
        self.pct_lbl.pack(side=tk.RIGHT, padx=(8, 0))

        self.stage_lbl = ttk.Label(
            prog_info,
            textvariable=self.stage_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        )
        self.stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.progress = ThemedProgressBar(
            act_frame,
            maximum=100.0,
            variable=self.progress_var,
            group_key="core",
        )
        self.progress.pack(fill=tk.X)

        # 3. Log Frame (Lower Resizable Pane)
        log_frame = ttk.LabelFrame(lower, text=" 3. 实时运行日志（可拖动上方分隔条调节高度） ", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        log_top = ttk.Frame(log_frame)
        log_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            log_top,
            text="清空日志",
            style="Compact.TButton",
            command=lambda: self._clear_log_widget(self.log_text),
        ).pack(side=tk.RIGHT)
        ttk.Label(
            log_top,
            text="后台总库索引、最新中英底稿同步、未入库查重、多 Key 轮换及输出路径实时显示：",
            foreground="#475569",
        ).pack(side=tk.LEFT)

        log_body = ttk.Frame(log_frame)
        log_body.pack(fill=tk.BOTH, expand=True)

        self.log_text = self._create_styled_log_text(log_body, height=6)

        key_cnt = len(self._get_all_keys_list())
        self._append_log(
            f"欢迎使用多语种整理工作台 {APP_VERSION}！已载入 {key_cnt} 个 API Key、{len(self.languages)} 种语言；可在左侧「系统设置」配置密钥池、模型与黄标连片间隔。",
            target_tab="main",
        )

    # ---------------- Tab Recolor: 同步标记目标语颜色 ----------------

    def _build_tab_recolor(self, parent: ttk.Frame):
        _pw, upper, lower = _make_vertical_paned(
            parent, upper_weight=1, lower_weight=1, min_top=265, min_bottom=145
        )

        cfg_frame = ttk.LabelFrame(
            upper,
            text=" 1. 待同步改点稿与标色参数（人工调整第 2 列英文修订或黄/青高亮后 · 自动洗净旧色并重新同步第 3 列标色与字数） ",
            padding=8,
        )
        cfg_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        self.rc_drop_zone = self._make_interactive_drop_zone(
            cfg_frame,
            "直接拖入已人工调整第 2 列英文修订或黄/青高亮的三语 .docx 文档或文件夹即可载入（点击此处也可选择文件）",
            self._rc_add_files,
        )
        self.rc_drop_zone.pack(fill=tk.X, pady=(0, 6))

        btn_bar = ttk.Frame(cfg_frame)
        btn_bar.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(
            btn_bar,
            text="选择改点稿 (.docx)...",
            style="Action.TButton",
            command=self._rc_add_files,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            btn_bar,
            text="选择文件夹批量载入...",
            style="Action.TButton",
            command=self._rc_add_folder,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="移除选中", command=self._rc_remove_selected).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="清空列表", command=self._rc_clear_all).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(
            btn_bar,
            textvariable=self.rc_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        paths_grid = ttk.Frame(cfg_frame)
        paths_grid.pack(fill=tk.X)
        paths_grid.columnconfigure(1, weight=1)

        self.lbl_rc_out_dir = ttk.Label(paths_grid, text="输出保存目录：")
        self.lbl_rc_out_dir.grid(row=0, column=0, sticky=tk.W, pady=2)
        self.ent_rc_out_dir = ttk.Entry(paths_grid, textvariable=self.rc_output_dir_var)
        self.ent_rc_out_dir.grid(row=0, column=1, sticky=tk.EW, pady=2, padx=4)
        rc_out_btns = ttk.Frame(paths_grid)
        rc_out_btns.grid(row=0, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(rc_out_btns, text="浏览...", style="Compact.TButton", command=self._rc_browse_out_dir).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(rc_out_btns, text="打开目录", style="Compact.TButton", command=self._rc_open_out_dir).pack(
            side=tk.LEFT, padx=2
        )

        opt_row1 = ttk.Frame(cfg_frame)
        opt_row1.pack(fill=tk.X, pady=(4, 1))
        ttk.Label(opt_row1, text="目标语种：").pack(side=tk.LEFT)
        self.rc_lang_cb = ttk.Combobox(
            opt_row1,
            textvariable=self.rc_lang_var,
            values=self._get_combo_values(),
            width=28,
        )
        self.rc_lang_cb.pack(side=tk.LEFT, padx=(4, 6))
        self.rc_lang_cb.bind("<<ComboboxSelected>>", self._on_rc_lang_selected)
        ttk.Button(opt_row1, text="管理语种...", style="Compact.TButton", command=self._open_lang_manager).pack(
            side=tk.LEFT, padx=(0, 14)
        )
        ttk.Label(opt_row1, text="日期(YYYYMMDD)：").pack(side=tk.LEFT)
        ttk.Entry(opt_row1, textvariable=self.rc_date_var, width=10).pack(side=tk.LEFT, padx=(4, 14))
        ttk.Checkbutton(
            opt_row1,
            text="三语列宽自动拉齐",
            variable=self.rc_balance_cols_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Checkbutton(
            opt_row1,
            text="同时导出完整留底版（发译者仅改点版 + 完整版）",
            variable=self.rc_dual_outputs_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT)

        opt_row2 = ttk.Frame(cfg_frame)
        opt_row2.pack(fill=tk.X, pady=1)
        ttk.Label(opt_row2, text="标色范围：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            opt_row2,
            text="三列同步标色（英黄/青 ｜ 外浅蓝底纹/浅灰 ｜ 中文改点下划线）",
            value="all_three",
            variable=self.rc_highlight_mode_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(4, 14))
        ttk.Radiobutton(
            opt_row2,
            text="仅英外标色（中文不标下划线）",
            value="en_foreign",
            variable=self.rc_highlight_mode_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT)

        opt_row3 = ttk.Frame(cfg_frame)
        opt_row3.pack(fill=tk.X, pady=(1, 0))
        ttk.Checkbutton(
            opt_row3,
            text="使用 AI 精准对齐目标语颜色（复用系统设置密钥池与模型；需有效 API Key）",
            variable=self.rc_enable_ai_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 14))
        self.chk_rc_exclude_blue = ttk.Checkbutton(
            opt_row3,
            text="算字数时排除英文列蓝色字体（含紧贴标点）",
            variable=self.rc_exclude_blue_var,
        )
        self.chk_rc_exclude_blue.pack(side=tk.LEFT)

        tbl_box = ttk.LabelFrame(
            upper,
            text=" 2. 待同步标记目标语颜色的 Word 文档队列（双击行可打开所在文件夹） ",
            padding=6,
        )
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 4))

        cols = ("seq", "filename", "folder", "status")
        self.rc_tree = ttk.Treeview(tbl_box, columns=cols, show="headings", selectmode="extended", height=4)
        self.rc_tree.heading("seq", text="序号")
        self.rc_tree.heading("filename", text="待同步改点稿文档名")
        self.rc_tree.heading("folder", text="所在目录")
        self.rc_tree.heading("status", text="状态")

        self.rc_tree.column("seq", width=55, anchor=tk.CENTER)
        self.rc_tree.column("filename", width=360, anchor=tk.W)
        self.rc_tree.column("folder", width=360, anchor=tk.W)
        self.rc_tree.column("status", width=150, anchor=tk.CENTER)

        rc_vsb = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.rc_tree.yview)
        self.rc_tree.configure(yscrollcommand=rc_vsb.set)
        self.rc_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        rc_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.rc_tree.bind("<Double-1>", self._rc_open_selected_folder)

        act_box = ttk.LabelFrame(
            lower,
            text=" 3. 同步标色执行、邻句一致性预警与实时日志（可拖动上方分隔条调节高度） ",
            padding=8,
        )
        act_box.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        run_row = ttk.Frame(act_box)
        run_row.pack(side=tk.TOP, fill=tk.X)
        run_row.columnconfigure(0, weight=1)
        self.btn_rc_run = _make_primary_btn(
            run_row,
            text="开始同步标记目标语颜色",
            font=(UI_FONT_FAMILY, _ui_pt(10), "bold"),
            pady=7,
            command=self._on_run_recolor_sync,
        )
        self.btn_rc_run.grid(row=0, column=0, sticky=tk.EW)

        p_info = ttk.Frame(act_box)
        p_info.pack(side=tk.TOP, fill=tk.X, pady=(6, 2))
        ttk.Label(
            p_info,
            textvariable=self.rc_pct_timer_var,
            font=("Consolas", 9, "bold"),
            foreground="#0f172a",
        ).pack(side=tk.RIGHT, padx=(8, 0))
        self.rc_stage_lbl = ttk.Label(
            p_info,
            textvariable=self.rc_stage_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        )
        self.rc_stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ThemedProgressBar(
            act_box,
            maximum=100.0,
            variable=self.rc_progress_var,
            group_key="core",
        ).pack(side=tk.TOP, fill=tk.X, pady=(0, 5))

        rc_log_bar = ttk.Frame(act_box)
        rc_log_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 3))
        ttk.Button(
            rc_log_bar,
            text="清空日志",
            style="Compact.TButton",
            command=lambda: self._clear_log_widget(self.rc_log_text),
        ).pack(side=tk.RIGHT)
        ttk.Label(
            rc_log_bar,
            text="第 2 列修订与高亮识别、第 3 列旧色清洗与新色对齐、字数重算及邻句核对预警：",
            foreground="#475569",
        ).pack(side=tk.LEFT)

        log_wrap = ttk.Frame(act_box)
        log_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.rc_log_text = self._create_styled_log_text(log_wrap, height=4)
        self.rc_log_text.insert(
            tk.END,
            "提示：当人工在 Word 中重新修改了第 2 列英文修订或调整了黄/青高亮后，拖入此处即可保留第 2 列修订文字、洗净旧改点底色并重新同步第 3 列目标语颜色、重算字数重命名。\n",
            "dim",
        )

    # ---------------- Tab 2: 全篇改点整理 ----------------

    def _build_tab2_full_article(self, parent: ttk.Frame):
        _pw, upper, lower = _make_vertical_paned(
            parent, upper_weight=0, lower_weight=1, min_top=320, min_bottom=95
        )

        # Anchor Step 3 & Step 2 at bottom of `upper` so dragging sash down expands `fa_titles_text` cleanly
        act_frame = ttk.LabelFrame(
            upper,
            text=" 3. 全篇对比执行（单篇平铺输出 / 多篇自动分包 · 无改点篇目自动汇总报告） ",
            padding=8,
        )
        act_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 4))

        btn_row = ttk.Frame(act_frame)
        btn_row.pack(fill=tk.X)
        btn_row.columnconfigure(0, weight=1)
        self.btn_fa_run = _make_primary_btn(
            btn_row,
            text="开始全篇提取对比（逐篇输出完整版 + 仅改点版）",
            font=(UI_FONT_FAMILY, _ui_pt(10), "bold"),
            pady=7,
            command=self._on_run_full_article,
        )
        self.btn_fa_run.grid(row=0, column=0, sticky=tk.EW)

        p_info = ttk.Frame(act_frame)
        p_info.pack(fill=tk.X, pady=(6, 2))
        ttk.Label(
            p_info,
            textvariable=self.fa_pct_timer_var,
            font=("Consolas", 9, "bold"),
            foreground="#0f172a",
        ).pack(side=tk.RIGHT, padx=(8, 0))
        self.fa_stage_lbl = ttk.Label(
            p_info,
            textvariable=self.fa_stage_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        )
        self.fa_stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ThemedProgressBar(
            act_frame,
            maximum=100.0,
            variable=self.fa_progress_var,
            group_key="core",
        ).pack(fill=tk.X)

        # 2. Directories & Options Frame
        cfg_frame = ttk.LabelFrame(
            upper,
            text=" 2. 最新中英底稿库、外文三语总库与输出设置（支持直接拖拽文件夹到各输入框） ",
            padding=8,
        )
        cfg_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 6))
        cfg_frame.columnconfigure(1, weight=1)

        self.lbl_fa_master_dir = ttk.Label(cfg_frame, text="最新中英底稿目录：")
        self.lbl_fa_master_dir.grid(row=0, column=0, sticky=tk.W, pady=2)
        self.ent_fa_master_dir = ttk.Entry(cfg_frame, textvariable=self.fa_master_dir_var)
        self.ent_fa_master_dir.grid(row=0, column=1, sticky=tk.EW, pady=2, padx=4)
        fa_master_btns = ttk.Frame(cfg_frame)
        fa_master_btns.grid(row=0, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(fa_master_btns, text="浏览...", style="Compact.TButton", command=self._fa_browse_master_dir).pack(
            side=tk.LEFT, padx=2
        )
        self.btn_fa_refresh_master = ttk.Button(
            fa_master_btns,
            text="刷新底稿",
            style="Compact.TButton",
            command=self._refresh_master_index_manual,
        )
        self.btn_fa_refresh_master.pack(side=tk.LEFT, padx=2)

        self.lbl_fa_library_dir = ttk.Label(cfg_frame, text="外文三语总库目录：")
        self.lbl_fa_library_dir.grid(row=1, column=0, sticky=tk.W, pady=2)
        self.ent_fa_library_dir = ttk.Entry(cfg_frame, textvariable=self.fa_library_dir_var)
        self.ent_fa_library_dir.grid(row=1, column=1, sticky=tk.EW, pady=2, padx=4)
        self.ent_fa_library_dir.bind("<Return>", self._on_fa_library_entry_committed)
        self.ent_fa_library_dir.bind("<FocusOut>", self._on_fa_library_entry_committed)
        fa_lib_btns = ttk.Frame(cfg_frame)
        fa_lib_btns.grid(row=1, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(fa_lib_btns, text="浏览...", style="Compact.TButton", command=self._fa_browse_library_dir).pack(
            side=tk.LEFT, padx=2
        )
        self.btn_fa_refresh_lib = ttk.Button(
            fa_lib_btns,
            text="刷新总库",
            style="Compact.TButton",
            command=lambda: self._refresh_library_index_manual(self.fa_library_dir_var.get(), target_tab="fa"),
        )
        self.btn_fa_refresh_lib.pack(side=tk.LEFT, padx=2)

        self.lbl_fa_output_dir = ttk.Label(cfg_frame, text="输出保存目录：")
        self.lbl_fa_output_dir.grid(row=2, column=0, sticky=tk.W, pady=2)
        self.ent_fa_output_dir = ttk.Entry(cfg_frame, textvariable=self.fa_output_dir_var)
        self.ent_fa_output_dir.grid(row=2, column=1, sticky=tk.EW, pady=2, padx=4)
        fa_out_btns = ttk.Frame(cfg_frame)
        fa_out_btns.grid(row=2, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(fa_out_btns, text="浏览...", style="Compact.TButton", command=self._fa_browse_output_dir).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(fa_out_btns, text="打开目录", style="Compact.TButton", command=self._fa_open_output_dir).pack(
            side=tk.LEFT, padx=2
        )

        self.chk_fa_dedup = ttk.Checkbutton(
            cfg_frame,
            text="关联「未入库改点包」自动查重剔除：",
            variable=self.fa_enable_dedup_var,
            command=self._save_settings,
        )
        self.chk_fa_dedup.grid(row=3, column=0, sticky=tk.W, pady=2)
        self.ent_fa_dedup_dir = ttk.Entry(cfg_frame, textvariable=self.fa_dedup_dir_var)
        self.ent_fa_dedup_dir.grid(row=3, column=1, sticky=tk.EW, pady=2, padx=4)
        fa_dd_btns = ttk.Frame(cfg_frame)
        fa_dd_btns.grid(row=3, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(fa_dd_btns, text="浏览...", style="Compact.TButton", command=self._fa_browse_dedup_dir).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Label(fa_dd_btns, text="仅改点版自动去重", foreground="#475569").pack(side=tk.LEFT, padx=4)

        opt_row1 = ttk.Frame(cfg_frame)
        opt_row1.grid(row=4, column=0, columnspan=4, sticky=tk.EW, pady=(4, 1))
        ttk.Label(opt_row1, text="目标语种：").pack(side=tk.LEFT)
        self.fa_lang_cb = ttk.Combobox(
            opt_row1,
            textvariable=self.fa_lang_var,
            values=self._get_combo_values(),
            width=28,
        )
        self.fa_lang_cb.pack(side=tk.LEFT, padx=(4, 6))
        self.fa_lang_cb.bind("<<ComboboxSelected>>", self._on_fa_lang_selected)
        ttk.Button(opt_row1, text="管理语种...", style="Compact.TButton", command=self._open_lang_manager).pack(
            side=tk.LEFT, padx=(0, 14)
        )

        ttk.Label(opt_row1, text="日期(YYYYMMDD)：").pack(side=tk.LEFT)
        ttk.Entry(opt_row1, textvariable=self.fa_date_var, width=10).pack(side=tk.LEFT, padx=(4, 14))

        ttk.Checkbutton(
            opt_row1,
            text="三语列宽自动拉齐",
            variable=self.fa_balance_cols_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 12))

        opt_row_out = ttk.Frame(cfg_frame)
        opt_row_out.grid(row=5, column=0, columnspan=4, sticky=tk.EW, pady=(2, 1))
        ttk.Label(opt_row_out, text="输出段落：", font=(UI_FONT_FAMILY, _ui_pt(9), "bold")).pack(side=tk.LEFT)
        self.chk_fa_keep_all = ttk.Checkbutton(
            opt_row_out,
            text="保留所有的段落（完整留底版）",
            variable=self.fa_keep_all_paras_var,
            command=self._on_fa_out_paras_toggled,
        )
        self.chk_fa_keep_all.pack(side=tk.LEFT, padx=(4, 14))
        self.chk_fa_keep_changed = ttk.Checkbutton(
            opt_row_out,
            text="只保留有改点的段落（给译者版）",
            variable=self.fa_keep_changed_only_var,
            command=self._on_fa_out_paras_toggled,
        )
        self.chk_fa_keep_changed.pack(side=tk.LEFT, padx=(0, 14))
        self.chk_fa_split_up_rv = ttk.Checkbutton(
            opt_row_out,
            text="分开输出改点(UP)与重译(RV)文档",
            variable=self.fa_split_up_rv_var,
            command=self._save_settings,
        )
        self.chk_fa_split_up_rv.pack(side=tk.LEFT)
        self._sync_fa_split_chk_state()

        opt_row2 = ttk.Frame(cfg_frame)
        opt_row2.grid(row=6, column=0, columnspan=4, sticky=tk.EW, pady=(1, 0))
        ttk.Label(opt_row2, text="标色选项：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            opt_row2,
            text="英外标色（英黄/青 ｜ 外浅蓝底纹/浅灰）",
            value="mark_colors",
            variable=self.fa_hl_base_var,
            command=self._sync_fa_hl_mode_and_save,
        ).pack(side=tk.LEFT, padx=(2, 6))
        self.fa_col1_ul_chk = ttk.Checkbutton(
            opt_row2,
            text="中文列对应改点标记下划线",
            variable=self.fa_col1_underline_var,
            command=self._sync_fa_hl_mode_and_save,
        )
        self.fa_col1_ul_chk.pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(
            opt_row2,
            text="仅输出对比修订",
            value="revisions_only",
            variable=self.fa_hl_base_var,
            command=self._sync_fa_hl_mode_and_save,
        ).pack(side=tk.LEFT, padx=(0, 12))

        opt_row3 = ttk.Frame(cfg_frame)
        opt_row3.grid(row=7, column=0, columnspan=4, sticky=tk.EW, pady=(2, 0))
        ttk.Checkbutton(
            opt_row3,
            text="使用 AI 辅助分级与精准对齐目标语（标色模式需有效 API Key）",
            variable=self.fa_enable_ai_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 14))
        self.chk_fa_exclude_blue = ttk.Checkbutton(
            opt_row3,
            text="算字数时排除英文列蓝色字体",
            variable=self.fa_exclude_blue_var,
        )
        self.chk_fa_exclude_blue.pack(side=tk.LEFT)

        # 1. Mode Switch & Multiline Titles Input Frame (expands when sash is dragged down)
        title_frame = ttk.LabelFrame(
            upper,
            text=" 1. 全篇对比模式与待提取篇目标题（支持粘贴/导入标题清单，或取消勾选直接对比两个现成文件包） ",
            padding=8,
        )
        title_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 6))

        mode_bar = ttk.Frame(title_frame)
        mode_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))
        self.chk_fa_use_titles = ttk.Checkbutton(
            mode_bar,
            text="按标题列表提取篇目（取消勾选则直接将「最新中英底稿包」与「外文三语文件包」按顺序逐篇对比）",
            variable=self.fa_use_titles_var,
            command=self._on_fa_mode_toggled,
        )
        self.chk_fa_use_titles.pack(side=tk.LEFT)

        t_bar = ttk.Frame(title_frame)
        t_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))
        self.btn_fa_import_titles = ttk.Button(
            t_bar,
            text="导入标题文档 (.docx / .txt)...",
            style="Action.TButton",
            command=self._fa_import_titles_file,
        )
        self.btn_fa_import_titles.pack(side=tk.LEFT, padx=(0, 8))
        self.btn_fa_clear_titles = ttk.Button(t_bar, text="清空", command=self._fa_clear_titles)
        self.btn_fa_clear_titles.pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(
            t_bar,
            textvariable=self.fa_title_count_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT)

        ed_wrap = ttk.Frame(title_frame)
        ed_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.fa_titles_text = tk.Text(
            ed_wrap,
            height=3,
            wrap=tk.WORD,
            font=(UI_FONT_FAMILY, _ui_pt(9)),
            bg="#ffffff",
            fg="#0f172a",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=5,
            undo=True,
        )
        fa_tvsb = ttk.Scrollbar(ed_wrap, orient=tk.VERTICAL, command=self.fa_titles_text.yview)
        self.fa_titles_text.configure(yscrollcommand=fa_tvsb.set)
        self.fa_titles_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        fa_tvsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.fa_titles_text.bind("<KeyRelease>", lambda _e: self._fa_update_title_count())
        self.fa_titles_text.bind("<<Paste>>", lambda _e: self.root.after(20, self._fa_update_title_count))

        # 4. Real-Time Log (Lower Resizable Pane)
        log_frame = ttk.LabelFrame(lower, text=" 4. 全篇提取对比实时日志（可拖动上方分隔条调节高度） ", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(2, 0))
        log_top = ttk.Frame(log_frame)
        log_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            log_top,
            text="清空日志",
            style="Compact.TButton",
            command=lambda: self._clear_log_widget(self.fa_log_text),
        ).pack(side=tk.RIGHT)
        ttk.Label(
            log_top,
            text="底稿定位、同名消歧、逐篇全段对比、无改点篇目汇总报告与分包导出详情：",
            foreground="#475569",
        ).pack(side=tk.LEFT)
        log_body = ttk.Frame(log_frame)
        log_body.pack(fill=tk.BOTH, expand=True)
        self.fa_log_text = self._create_styled_log_text(log_body, height=5)
        self.fa_log_text.insert(
            tk.END,
            "提示：支持粘贴带编号标题（如“3-1-39 032 示例章节标题（选段）”）提取对比，或取消勾选上方模式直接对比两个现成文件夹。\n",
            "dim",
        )
        self._apply_fa_mode_ui()

    # ---------------- Tab 3: 改点稿查重 ----------------

    def _build_tab3_dedup(self, parent: ttk.Frame):
        _pw, upper, lower = _make_vertical_paned(
            parent, upper_weight=1, lower_weight=1, min_top=220, min_bottom=150
        )

        cfg_frame = ttk.LabelFrame(
            upper,
            text=" 1. 待查重文档列表与「未入库改点包」路径设置（依据第 1 列中文：整段 -> 段首 -> 段尾 -> 着色片段四级极速查重） ",
            padding=8,
        )
        cfg_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        drop_zone = self._make_interactive_drop_zone(
            cfg_frame,
            "直接拖入待查重的 .docx 文档或文件夹即可载入列表（点击此处也可选择待查重文件）",
            self._dd_add_files,
        )
        drop_zone.pack(fill=tk.X, pady=(0, 6))

        btn_bar = ttk.Frame(cfg_frame)
        btn_bar.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(
            btn_bar,
            text="选择待查重文档...",
            style="Action.TButton",
            command=self._dd_add_files,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            btn_bar,
            text="选择待查重文件夹...",
            style="Action.TButton",
            command=self._dd_add_folder,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="移除选中", command=self._dd_remove_selected).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="清空列表", command=self._dd_clear_all).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(
            btn_bar,
            textvariable=self.dd_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        paths_grid = ttk.Frame(cfg_frame)
        paths_grid.pack(fill=tk.X)
        paths_grid.columnconfigure(1, weight=1)

        self.lbl_dd_pkg_dir = ttk.Label(paths_grid, text="未入库改点包目录：")
        self.lbl_dd_pkg_dir.grid(row=0, column=0, sticky=tk.W, pady=3)
        self.ent_dd_pkg_dir = ttk.Entry(paths_grid, textvariable=self.dd_pkg_dir_var)
        self.ent_dd_pkg_dir.grid(row=0, column=1, sticky=tk.EW, pady=3, padx=4)
        ttk.Button(paths_grid, text="浏览...", style="Compact.TButton", command=self._dd_browse_pkg_dir).grid(
            row=0, column=2, sticky=tk.W, padx=2
        )

        self.lbl_dd_out_dir = ttk.Label(paths_grid, text="查重报告与去重稿输出目录：")
        self.lbl_dd_out_dir.grid(row=1, column=0, sticky=tk.W, pady=3)
        self.ent_dd_out_dir = ttk.Entry(paths_grid, textvariable=self.dd_out_dir_var)
        self.ent_dd_out_dir.grid(row=1, column=1, sticky=tk.EW, pady=3, padx=4)
        dd_out_btns = ttk.Frame(paths_grid)
        dd_out_btns.grid(row=1, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(dd_out_btns, text="浏览...", style="Compact.TButton", command=self._dd_browse_out_dir).pack(
            side=tk.LEFT, padx=2
        )
        ttk.Button(dd_out_btns, text="打开目录", style="Compact.TButton", command=self._dd_open_out_dir).pack(
            side=tk.LEFT, padx=2
        )

        opt_row = ttk.Frame(cfg_frame)
        opt_row.pack(fill=tk.X, pady=(5, 0))
        ttk.Checkbutton(
            opt_row,
            text="同时导出剔除重复段落后的发译者定稿（自动重算字数并更新文件名）",
            variable=self.dd_export_deduped_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 16))
        ttk.Checkbutton(
            opt_row,
            text="三语列宽自动拉齐",
            variable=self.dd_balance_cols_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 16))
        ttk.Label(opt_row, text="日期：").pack(side=tk.LEFT)
        ttk.Entry(opt_row, textvariable=self.dd_date_var, width=10).pack(side=tk.LEFT, padx=(3, 0))

        # 2. Pending Files Treeview
        tbl_box = ttk.LabelFrame(
            upper,
            text=" 2. 待查重 Word 文档队列（双击行可打开所在文件夹） ",
            padding=6,
        )
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 4))

        cols = ("seq", "filename", "folder", "status")
        self.dd_tree = ttk.Treeview(tbl_box, columns=cols, show="headings", selectmode="extended", height=5)
        self.dd_tree.heading("seq", text="序号")
        self.dd_tree.heading("filename", text="待查重文档名")
        self.dd_tree.heading("folder", text="所在目录")
        self.dd_tree.heading("status", text="状态")

        self.dd_tree.column("seq", width=55, anchor=tk.CENTER)
        self.dd_tree.column("filename", width=340, anchor=tk.W)
        self.dd_tree.column("folder", width=380, anchor=tk.W)
        self.dd_tree.column("status", width=140, anchor=tk.CENTER)

        dd_vsb = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.dd_tree.yview)
        self.dd_tree.configure(yscrollcommand=dd_vsb.set)
        self.dd_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        dd_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.dd_tree.bind("<Double-1>", self._dd_open_selected_folder)

        # 3. Execute & Log Frame (Lower Resizable Pane)
        act_box = ttk.LabelFrame(lower, text=" 3. 四级中文查重执行与日志汇总（可拖动上方分隔条调节高度） ", padding=8)
        act_box.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        run_row = ttk.Frame(act_box)
        run_row.pack(side=tk.TOP, fill=tk.X)
        run_row.columnconfigure(0, weight=1)
        self.btn_dd_run = _make_primary_btn(
            run_row,
            text="开始第一列中文四级查重并导出报告",
            font=(UI_FONT_FAMILY, _ui_pt(10), "bold"),
            pady=7,
            command=self._on_run_dedup,
        )
        self.btn_dd_run.grid(row=0, column=0, sticky=tk.EW)

        p_info = ttk.Frame(act_box)
        p_info.pack(side=tk.TOP, fill=tk.X, pady=(6, 2))
        ttk.Label(
            p_info,
            textvariable=self.dd_pct_timer_var,
            font=("Consolas", 9, "bold"),
            foreground="#0f172a",
        ).pack(side=tk.RIGHT, padx=(8, 0))
        self.dd_stage_lbl = ttk.Label(
            p_info,
            textvariable=self.dd_stage_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        )
        self.dd_stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ThemedProgressBar(
            act_box,
            maximum=100.0,
            variable=self.dd_progress_var,
            group_key="core",
        ).pack(side=tk.TOP, fill=tk.X, pady=(0, 5))

        dd_log_bar = ttk.Frame(act_box)
        dd_log_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 3))
        ttk.Button(
            dd_log_bar,
            text="清空日志",
            style="Compact.TButton",
            command=lambda: self._clear_log_widget(self.dd_log_text),
        ).pack(side=tk.RIGHT)
        ttk.Label(dd_log_bar, text="查重匹配详情与导出结果：", foreground="#475569").pack(side=tk.LEFT)

        log_wrap = ttk.Frame(act_box)
        log_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.dd_log_text = self._create_styled_log_text(log_wrap, height=4)
        self.dd_log_text.insert(
            tk.END,
            "提示：本板块完全离线运行（无需 API Key），自动输出《查重结果明细报告_YYYYMMDD.docx》及去重重算字数后的定稿。\n",
            "dim",
        )

    # ---------------- Tab 4: 英文字数统计 ----------------

    def _build_tab4_word_counter(self, parent: ttk.Frame):
        # Pack bottom action + progress bar FIRST so primary CTA NEVER clips at any height
        bot_wrap = ttk.Frame(parent, padding=(8, 6))
        bot_wrap.pack(side=tk.BOTTOM, fill=tk.X)

        self.wc_progress_var = tk.DoubleVar(value=0.0)
        self.wc_pct_var = tk.StringVar(value="进度：就绪")

        bot = ttk.Frame(bot_wrap)
        bot.pack(side=tk.TOP, fill=tk.X, pady=(0, 5))

        _make_primary_btn(
            bot,
            text="▶ 计算字数并立即更新文件名",
            group_key="final",
            command=self._wc_execute_rename,
        ).pack(side=tk.RIGHT)
        make_secondary_button(
            bot,
            text="🔄 重新计算并刷新预览",
            group_key="final",
            command=self._wc_refresh_previews,
        ).pack(side=tk.RIGHT, padx=(0, 8))

        ttk.Label(
            bot,
            textvariable=self.wc_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#047857",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        wc_prog_row = ttk.Frame(bot_wrap)
        wc_prog_row.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(
            wc_prog_row,
            textvariable=self.wc_pct_var,
            font=(MONO_FONT_FAMILY, _ui_pt(8), "bold"),
            foreground="#047857",
        ).pack(side=tk.RIGHT, padx=(8, 0))
        ThemedProgressBar(
            wc_prog_row,
            variable=self.wc_progress_var,
            maximum=100.0,
            group_key="final",
            height=9,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        tk.Frame(parent, bg="#cbd5e1", height=1).pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 4))

        _pw, upper, lower = _make_vertical_paned(
            parent, upper_weight=0, lower_weight=1, min_top=220, min_bottom=120
        )

        # 1. Rules banner
        banner = ttk.LabelFrame(upper, text=" 统计与文件重命名规则说明（本地毫秒级解析 · 0 词自动省略 · 可选同步顶部说明行） ", padding=8)
        banner.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        ttk.Label(
            banner,
            text=(
                "• 统计口径：仅统计表格【第 2 列（英文列）】修订后正文的英文单词数（标点不计，已删除修订自动排除；UP = 黄色高亮，RV = 青色高亮）。\n"
                f"• 0 词省略与命名：RV=0 或 UP=0 时自动省略 0 词项；支持保留原名、取首行加粗英文标题、或零散标准命名 {"God's words"} [in 关键词]。"
            ),
            foreground="#334155",
        ).pack(fill=tk.X)

        # 2. File picker & naming parameters
        cfg_frame = ttk.LabelFrame(upper, text=" 1. 拖拽 / 选择文档与命名参数 ", padding=8)
        cfg_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))

        drop_zone = self._make_interactive_drop_zone(
            cfg_frame,
            "📥 直接把一个或多个 .docx 文档、文件夹拖拽到此窗口任意位置即可自动载入（点击此处也可选择文件）",
            self._wc_add_files,
            group_key="final",
        )
        drop_zone.pack(fill=tk.X, pady=(0, 6))

        file_btns = ttk.Frame(cfg_frame)
        file_btns.pack(fill=tk.X, pady=(0, 6))

        ttk.Button(
            file_btns,
            text="选择 Word 文档...",
            style="Action.TButton",
            command=self._wc_add_files,
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            file_btns,
            text="选择文件夹批量载入...",
            style="Action.TButton",
            command=self._wc_add_folder,
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(file_btns, text="移除选中行", command=self._wc_remove_selected).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(file_btns, text="清空列表", command=self._wc_clear_all).pack(side=tk.LEFT)

        row_lang = ttk.Frame(cfg_frame)
        row_lang.pack(fill=tk.X, pady=3)

        ttk.Label(row_lang, text="语言代号：").pack(side=tk.LEFT)
        self.wc_lang_cb = ttk.Combobox(
            row_lang,
            textvariable=self.wc_lang_var,
            values=self._get_combo_values(),
            width=28,
        )
        self.wc_lang_cb.pack(side=tk.LEFT, padx=(4, 6))
        self.wc_lang_cb.bind("<<ComboboxSelected>>", self._on_wc_lang_selected)

        ttk.Button(row_lang, text="管理语种...", style="Compact.TButton", command=self._open_lang_manager).pack(
            side=tk.LEFT, padx=(0, 14)
        )

        ttk.Checkbutton(
            row_lang,
            text="原文件名已有语言代号（如 GR_）时优先保留",
            variable=self.wc_keep_existing_lang_var,
            command=self._wc_refresh_previews,
        ).pack(side=tk.LEFT)

        # Naming Mode Radio Group Row
        row_naming = ttk.Frame(cfg_frame)
        row_naming.pack(fill=tk.X, pady=3)
        ttk.Label(row_naming, text="文档名规则：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            row_naming,
            text="保留原文档名",
            value="keep",
            variable=self.wc_naming_mode_var,
            command=self._wc_refresh_previews,
        ).pack(side=tk.LEFT, padx=(4, 12))
        ttk.Radiobutton(
            row_naming,
            text="全篇改点：取首行第2列加粗英文标题",
            value="full",
            variable=self.wc_naming_mode_var,
            command=self._wc_refresh_previews,
        ).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Radiobutton(
            row_naming,
            text=f"零散改点：{"God's words"} [in 关键词]",
            value="scattered",
            variable=self.wc_naming_mode_var,
            command=self._wc_refresh_previews,
        ).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Label(row_naming, text="关键词：", foreground="#475569").pack(side=tk.LEFT)
        wc_kw_ent = ttk.Entry(row_naming, textvariable=self.wc_keyword_var, width=14)
        wc_kw_ent.pack(side=tk.LEFT, padx=(2, 0))
        wc_kw_ent.bind("<KeyRelease>", self._on_wc_keyword_typed)

        row_date = ttk.Frame(cfg_frame)
        row_date.pack(fill=tk.X, pady=3)

        ttk.Label(row_date, text="日期 (YYYYMMDD)：").pack(side=tk.LEFT)
        date_ent = ttk.Entry(row_date, textvariable=self.wc_date_var, width=10)
        date_ent.pack(side=tk.LEFT, padx=(4, 12))
        date_ent.bind("<KeyRelease>", lambda _e: self._wc_refresh_previews())

        ttk.Checkbutton(
            row_date,
            text="保留原 8 位日期",
            variable=self.wc_keep_existing_date_var,
            command=self._wc_refresh_previews,
        ).pack(side=tk.LEFT, padx=(0, 12))

        ttk.Checkbutton(
            row_date,
            text="去除“初筛_”前缀",
            variable=self.wc_strip_draft_var,
            command=self._wc_refresh_previews,
        ).pack(side=tk.LEFT, padx=(0, 14))

        ttk.Checkbutton(
            row_date,
            text="同步更新开头高亮说明行（Blue / Yellow highlighted parts...）",
            variable=self.wc_update_headers_var,
            command=self._wc_refresh_previews,
        ).pack(side=tk.LEFT)

        row_count = ttk.Frame(cfg_frame)
        row_count.pack(fill=tk.X, pady=3)
        ttk.Label(row_count, text="统计内容：").pack(side=tk.LEFT)
        for txt, val in (
            ("只算有底色的英文（整列都没底色就全算）", "highlight"),
            ("全部英文（算单词数）", "en_full"),
            ("全部中文（算字符数）", "cn_full"),
        ):
            ttk.Radiobutton(
                row_count, text=txt, value=val, variable=self.wc_count_mode_var, command=self._wc_refresh_previews
            ).pack(side=tk.LEFT, padx=(4, 8))

        row_blue = ttk.Frame(cfg_frame)
        row_blue.pack(fill=tk.X, pady=3)
        self.chk_wc_exclude_blue = ttk.Checkbutton(
            row_blue,
            text="扣除蓝色的字（连同紧贴的引号、标点）",
            variable=self.wc_exclude_blue_var,
            command=self._wc_on_exclude_blue_toggled,
        )
        self.chk_wc_exclude_blue.pack(side=tk.LEFT)
        ttk.Label(
            cfg_frame,
            text="底色规则：黄底算 UP；青底、蓝底、绿底算 RV。这里说的是文字背后的底色，不是字本身的颜色。",
            foreground="#475569",
        ).pack(anchor=tk.W, pady=(0, 3))

        row_mode = ttk.Frame(cfg_frame)
        row_mode.pack(fill=tk.X, pady=(3, 0))

        ttk.Button(row_mode, text="浏览...", style="Compact.TButton", command=self._wc_browse_copy_dir).pack(
            side=tk.RIGHT
        )
        ttk.Label(row_mode, text="保存方式：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            row_mode,
            text="直接就地更新原文档（推荐）",
            value="inplace",
            variable=self.wc_save_mode_var,
        ).pack(side=tk.LEFT, padx=(4, 14))
        self.wc_copy_radio = ttk.Radiobutton(
            row_mode,
            text="另存副本到指定文件夹：",
            value="copy",
            variable=self.wc_save_mode_var,
        )
        self.wc_copy_radio.pack(side=tk.LEFT)
        self.wc_copy_dir_entry = ttk.Entry(row_mode, textvariable=self.wc_copy_dir_var, width=28)
        self.wc_copy_dir_entry.pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

        # 3. Compact Log + Preview & Results Treeview (Lower Resizable Pane)
        wc_log_frame = ttk.LabelFrame(
            lower,
            text=" 3. 统计与排除蓝字日志提示 ",
            padding=4,
        )
        wc_log_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 0))
        self.wc_log_text = self._create_styled_log_text(wc_log_frame, height=3)
        self.wc_log_text.insert(
            tk.END,
            "提示：默认只算有底色的英文；勾选「扣除蓝色的字」后，会显示每份文档扣掉多少蓝字。\n",
            "dim",
        )

        tbl_box = ttk.LabelFrame(
            lower,
            text=" 2. 第 2 列英文字数统计与新文件名预览（支持拖入文件/文件夹；双击行可打开目录） ",
            padding=8,
        )
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(2, 0))

        cols = ("old_name", "lang", "up_words", "rv_words", "total_words", "new_name", "status")
        self.wc_tree = ttk.Treeview(tbl_box, columns=cols, show="headings", selectmode="extended", height=7)
        self.wc_tree.heading("old_name", text="原文件名")
        self.wc_tree.heading("lang", text="语言代号")
        self.wc_tree.heading("up_words", text="UP 单词数")
        self.wc_tree.heading("rv_words", text="RV 单词数")
        self.wc_tree.heading("total_words", text="总字数")
        self.wc_tree.heading("new_name", text="计算后目标文件名")
        self.wc_tree.heading("status", text="状态")

        self.wc_tree.column("old_name", width=215, anchor=tk.W)
        self.wc_tree.column("lang", width=70, anchor=tk.CENTER)
        self.wc_tree.column("up_words", width=105, anchor=tk.CENTER)
        self.wc_tree.column("rv_words", width=105, anchor=tk.CENTER)
        self.wc_tree.column("total_words", width=115, anchor=tk.CENTER)
        self.wc_tree.column("new_name", width=320, anchor=tk.W)
        self.wc_tree.column("status", width=120, anchor=tk.CENTER)

        hsb = ttk.Scrollbar(tbl_box, orient=tk.HORIZONTAL, command=self.wc_tree.xview)
        vsb = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.wc_tree.yview)
        self.wc_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        self.wc_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.wc_tree.bind("<Double-1>", self._wc_open_selected_folder)

    # ---------------- Tab 5: 分part稿整理/合并 & 批量拆part ----------------

    def _build_tab5_part_merge(self, parent: ttk.Frame):
        _pw, upper, lower = _make_vertical_paned(
            parent, upper_weight=1, lower_weight=1, min_top=265, min_bottom=140
        )

        self.fel_sub_nb = ttk.Notebook(upper)

        sub_merge = ttk.Frame(self.fel_sub_nb, padding=4)
        sub_split = ttk.Frame(self.fel_sub_nb, padding=4)
        self.fel_sub_nb.add(sub_merge, text="  5A. 分part稿整理 / 多文件夹批量合并  ")
        self.fel_sub_nb.add(sub_split, text="  5B. 整篇按旧参考稿拆分为分part（批量拆part）  ")

        self.fel_seg_bar = SegmentedNotebookBar(upper, self.fel_sub_nb, group_key="final")
        self.fel_seg_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        self.fel_sub_nb.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 4))

        # -------- Sub-tab 5A: 分part稿整理/合并 --------
        cfg_frame = ttk.LabelFrame(
            sub_merge,
            style="Final.TLabelframe",
            text=" 1. 分part稿整理/合并设置（支持多子文件夹批量分别合并 · 蓝/红/加粗精准同步 · 可选输出外文单语稿） ",
            padding=8,
        )
        cfg_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        drop_zone = self._make_interactive_drop_zone(
            cfg_frame,
            "📥 直接拖入分篇文件夹（或含多个篇目子文件夹的总目录）、多个 Part .docx（自动按篇目分组排序合并）",
            self._fel_add_folder,
            group_key="final",
        )
        drop_zone.pack(fill=tk.X, pady=(0, 6))

        btn_bar = ttk.Frame(cfg_frame)
        btn_bar.pack(fill=tk.X, pady=(0, 6))

        ttk.Button(
            btn_bar,
            text="选择文件夹批量载入...",
            style="Action.TButton",
            command=self._fel_add_folder,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            btn_bar,
            text="选择 Word 文档...",
            style="Action.TButton",
            command=self._fel_add_files,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="⬆ 上移", style="Compact.TButton", command=self._fel_move_up).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(btn_bar, text="⬇ 下移", style="Compact.TButton", command=self._fel_move_down).pack(side=tk.LEFT, padx=(0, 4))
        ttk.Button(btn_bar, text="🔄 按Part自动排序", style="Compact.TButton", command=self._fel_auto_resort).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="移除选中", command=self._fel_remove_selected).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="清空列表", command=self._fel_clear_all).pack(side=tk.LEFT)

        out_row = ttk.Frame(cfg_frame)
        out_row.pack(fill=tk.X, pady=3)
        ttk.Button(out_row, text="打开目录", style="Compact.TButton", command=self._fel_open_output_dir).pack(
            side=tk.RIGHT, padx=(2, 0)
        )
        ttk.Button(out_row, text="浏览...", style="Compact.TButton", command=self._fel_browse_output).pack(
            side=tk.RIGHT, padx=2
        )
        self.lbl_fel_output_dir = ttk.Label(out_row, text="输出保存目录：")
        self.lbl_fel_output_dir.pack(side=tk.LEFT)
        self.ent_fel_output_dir = ttk.Entry(out_row, textvariable=self.fel_output_dir_var)
        self.ent_fel_output_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=4)

        opt_row = ttk.Frame(cfg_frame)
        opt_row.pack(fill=tk.X, pady=3)

        ttk.Label(opt_row, text="目标语种：").pack(side=tk.LEFT)
        self.fel_lang_cb = ttk.Combobox(
            opt_row,
            textvariable=self.fel_lang_var,
            values=self._get_combo_values(),
            width=18,
        )
        self.fel_lang_cb.pack(side=tk.LEFT, padx=(4, 4))
        self.fel_lang_cb.bind("<<ComboboxSelected>>", self._fel_on_lang_changed)

        ttk.Checkbutton(
            opt_row,
            text="固定语种",
            variable=self.fel_lock_lang_var,
            command=self._on_fel_lock_lang_toggled,
        ).pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(opt_row, text="管理语种/字体...", style="Compact.TButton", command=self._open_lang_manager).pack(
            side=tk.LEFT, padx=(0, 10)
        )

        ttk.Label(opt_row, text="三语前缀：").pack(side=tk.LEFT)
        fel_pfx_ent = ttk.Entry(opt_row, textvariable=self.fel_tri_prefix_var, width=9)
        fel_pfx_ent.pack(side=tk.LEFT, padx=(3, 10))
        fel_pfx_ent.bind("<KeyRelease>", lambda _e: self._fel_refresh_previews())

        ttk.Label(opt_row, text="日期：").pack(side=tk.LEFT)
        fel_dt_ent = ttk.Entry(opt_row, textvariable=self.fel_date_var, width=9)
        fel_dt_ent.pack(side=tk.LEFT, padx=(3, 10))
        fel_dt_ent.bind("<KeyRelease>", lambda _e: self._fel_refresh_previews())

        ttk.Label(opt_row, text="引号规则：").pack(side=tk.LEFT)
        ttk.Combobox(
            opt_row,
            textvariable=self.fel_quote_label_var,
            values=[q[0] for q in QUOTE_MODES],
            state="readonly",
            width=20,
        ).pack(side=tk.LEFT, padx=(3, 0), fill=tk.X, expand=True)

        mode_row = ttk.Frame(cfg_frame)
        mode_row.pack(fill=tk.X, pady=(4, 2))
        ttk.Label(mode_row, text="输出方式：", font=(UI_FONT_FAMILY, _ui_pt(9), "bold")).pack(side=tk.LEFT)
        for disp_txt, mode_val in OUTPUT_MODES:
            ttk.Radiobutton(
                mode_row,
                text=disp_txt,
                value=mode_val,
                variable=self.fel_output_mode_var,
                command=self._fel_refresh_previews,
            ).pack(side=tk.LEFT, padx=(6, 10))

        extra_chk_row = ttk.Frame(cfg_frame)
        extra_chk_row.pack(fill=tk.X, pady=(2, 1))
        ttk.Checkbutton(
            extra_chk_row,
            text="同时输出外文单语稿（仅保留第 3 列目标语言纯文本排版，供交通使用）",
            variable=self.fel_export_monolingual_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 18))
        ttk.Checkbutton(
            extra_chk_row,
            text="强制删除全部批注（默认不勾选：自动删一致批注，保留不一致批注供审查）",
            variable=self.fel_delete_comments_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT)

        ai_opt_row = ttk.Frame(cfg_frame)
        ai_opt_row.pack(fill=tk.X, pady=(2, 1))
        ttk.Checkbutton(
            ai_opt_row,
            text="使用 AI 自动同步第 3 列段内局部引文蓝字/加粗（严格镜像第 2 列，不误加粗普通叙述）",
            variable=self.fel_enable_ai_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT, padx=(0, 16))
        ttk.Checkbutton(
            ai_opt_row,
            text="同步标记红色字体到第 3 列",
            variable=self.fel_sync_red_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT)

        # 2. Sorted Part List & Output Filename Preview Treeview
        tbl_box = ttk.LabelFrame(
            sub_merge,
            text=" 2. 分篇顺序与输出定稿命名预览（支持 Part 0~10+ 自动排序 · 鼠标按住行上下拖动或点上移/下移可手动调序） ",
            padding=6,
        )
        tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 2))

        cols = ("seq", "old_name", "part_tag", "rows", "preview_name")
        self.fel_tree = ttk.Treeview(tbl_box, columns=cols, show="headings", selectmode="extended", height=4)
        self.fel_tree.heading("seq", text="排序")
        self.fel_tree.heading("old_name", text="原文档名")
        self.fel_tree.heading("part_tag", text="分篇号")
        self.fel_tree.heading("rows", text="表格行数")
        self.fel_tree.heading("preview_name", text="预计输出文件名")

        self.fel_tree.column("seq", width=52, anchor=tk.CENTER)
        self.fel_tree.column("old_name", width=265, anchor=tk.W)
        self.fel_tree.column("part_tag", width=68, anchor=tk.CENTER)
        self.fel_tree.column("rows", width=72, anchor=tk.CENTER)
        self.fel_tree.column("preview_name", width=385, anchor=tk.W)

        fel_vsb = ttk.Scrollbar(tbl_box, orient=tk.VERTICAL, command=self.fel_tree.yview)
        self.fel_tree.configure(yscrollcommand=fel_vsb.set)
        self.fel_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        fel_vsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.fel_tree.bind("<Double-1>", self._fel_open_selected_folder)
        self.fel_tree.bind("<ButtonPress-1>", self._fel_on_drag_start, add="+")
        self.fel_tree.bind("<B1-Motion>", self._fel_on_drag_motion, add="+")
        self.fel_tree.bind("<ButtonRelease-1>", self._fel_on_drag_end, add="+")

        merge_run_bar = ttk.Frame(sub_merge)
        merge_run_bar.pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 0))
        self.btn_fel_run = _make_primary_btn(
            merge_run_bar,
            text="▶ 开始分part稿整理 / 合并",
            group_key="final",
            command=self._on_run_fellowship,
        )
        self.btn_fel_run.pack(side=tk.RIGHT, padx=(10, 0))
        ttk.Label(
            merge_run_bar,
            textvariable=self.fel_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#0f172a",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # -------- Sub-tab 5B: 整篇按旧分part参考稿批量拆分为分part稿 --------
        sp_cfg = ttk.LabelFrame(
            sub_split,
            text=" 1. 批量拆part设置（输入多篇完整文档 + 旧分part参考文件夹 → 按原边界自动拆成对应分part子文件夹） ",
            padding=8,
        )
        sp_cfg.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        sp_drop = self._make_interactive_drop_zone(
            sp_cfg,
            "📥 直接将「待拆分整篇 .docx / 整篇文件夹」拖入此处载入（支持多篇批量同时拆分）",
            self._fel_split_add_whole_files,
            group_key="final",
        )
        sp_drop.pack(fill=tk.X, pady=(0, 6))

        sp_btns = ttk.Frame(sp_cfg)
        sp_btns.pack(fill=tk.X, pady=(0, 6))
        ttk.Button(sp_btns, text="添加整篇文档...", style="Action.TButton", command=self._fel_split_add_whole_files).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(sp_btns, text="添加整篇文件夹...", style="Action.TButton", command=self._fel_split_add_whole_folder).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(sp_btns, text="移除选中", command=self._fel_split_remove_selected).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(sp_btns, text="清空列表", command=self._fel_split_clear_all).pack(side=tk.LEFT)

        sp_grid = ttk.Frame(sp_cfg)
        sp_grid.pack(fill=tk.X)
        sp_grid.columnconfigure(1, weight=1)

        self.lbl_fel_split_ref = ttk.Label(sp_grid, text="旧分part参考目录：")
        self.lbl_fel_split_ref.grid(row=0, column=0, sticky=tk.W, pady=2)
        self.ent_fel_split_ref = ttk.Entry(sp_grid, textvariable=self.fel_split_ref_dir_var)
        self.ent_fel_split_ref.grid(row=0, column=1, sticky=tk.EW, padx=4, pady=2)
        ttk.Button(sp_grid, text="浏览...", style="Compact.TButton", command=self._fel_split_browse_ref).grid(row=0, column=2, padx=2)

        self.lbl_fel_split_out = ttk.Label(sp_grid, text="拆part输出目录：")
        self.lbl_fel_split_out.grid(row=1, column=0, sticky=tk.W, pady=2)
        self.ent_fel_split_out = ttk.Entry(sp_grid, textvariable=self.fel_split_out_dir_var)
        self.ent_fel_split_out.grid(row=1, column=1, sticky=tk.EW, padx=4, pady=2)
        sp_out_b = ttk.Frame(sp_grid)
        sp_out_b.grid(row=1, column=2, columnspan=2, sticky=tk.W)
        ttk.Button(sp_out_b, text="浏览...", style="Compact.TButton", command=self._fel_split_browse_out).pack(side=tk.LEFT, padx=2)
        ttk.Button(sp_out_b, text="打开目录", style="Compact.TButton", command=self._fel_split_open_out).pack(side=tk.LEFT, padx=2)

        sp_opt = ttk.Frame(sp_cfg)
        sp_opt.pack(fill=tk.X, pady=(3, 0))
        ttk.Label(sp_opt, text="输出日期 (YYYYMMDD)：").pack(side=tk.LEFT)
        ttk.Entry(sp_opt, textvariable=self.fel_split_date_var, width=10).pack(side=tk.LEFT, padx=(4, 14))
        ttk.Label(sp_opt, text="说明：每篇整稿自动匹配对应参考分part组，在输出目录下生成各自独立子文件夹（内含 01..N 各 part）。", foreground="#475569").pack(side=tk.LEFT)

        sp_tbl_box = ttk.LabelFrame(sub_split, text=" 2. 待拆分整篇队列 ", padding=6)
        sp_tbl_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 2))
        sp_cols = ("seq", "filename", "folder")
        self.fel_split_tree = ttk.Treeview(sp_tbl_box, columns=sp_cols, show="headings", selectmode="extended", height=4)
        self.fel_split_tree.heading("seq", text="序号")
        self.fel_split_tree.heading("filename", text="待拆分整篇文档名")
        self.fel_split_tree.heading("folder", text="所在目录")
        self.fel_split_tree.column("seq", width=55, anchor=tk.CENTER)
        self.fel_split_tree.column("filename", width=360, anchor=tk.W)
        self.fel_split_tree.column("folder", width=420, anchor=tk.W)
        sp_vsb = ttk.Scrollbar(sp_tbl_box, orient=tk.VERTICAL, command=self.fel_split_tree.yview)
        self.fel_split_tree.configure(yscrollcommand=sp_vsb.set)
        self.fel_split_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sp_vsb.pack(side=tk.RIGHT, fill=tk.Y)

        split_run_bar = ttk.Frame(sub_split)
        split_run_bar.pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 0))
        self.btn_fel_split_run = _make_primary_btn(
            split_run_bar,
            text="▶ 开始按参考稿批量拆分为分part稿",
            group_key="final",
            command=self._on_run_fellowship_split,
        )
        self.btn_fel_split_run.pack(side=tk.RIGHT, padx=(10, 0))
        ttk.Label(
            split_run_bar,
            textvariable=self.fel_split_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#0f172a",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 3. Shared Progress & Log Frame (Lower Resizable Pane)
        act_box = ttk.LabelFrame(lower, text=" 3. 实时进度与执行日志（可拖动上方分隔条调节高度） ", padding=8)
        act_box.pack(fill=tk.BOTH, expand=True, pady=(2, 0))

        p_info = ttk.Frame(act_box)
        p_info.pack(side=tk.TOP, fill=tk.X, pady=(6, 2))
        ttk.Label(
            p_info,
            textvariable=self.fel_pct_timer_var,
            font=("Consolas", 9, "bold"),
            foreground="#0f172a",
        ).pack(side=tk.RIGHT, padx=(8, 0))
        self.fel_stage_lbl = ttk.Label(
            p_info,
            textvariable=self.fel_stage_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        )
        self.fel_stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ThemedProgressBar(
            act_box,
            maximum=100.0,
            variable=self.fel_progress_var,
            group_key="final",
        ).pack(side=tk.TOP, fill=tk.X, pady=(0, 5))

        fel_log_bar = ttk.Frame(act_box)
        fel_log_bar.pack(side=tk.TOP, fill=tk.X, pady=(0, 3))
        ttk.Button(
            fel_log_bar,
            text="清空日志",
            style="Compact.TButton",
            command=lambda: self._clear_log_widget(self.fel_log_text),
        ).pack(side=tk.RIGHT)
        ttk.Label(fel_log_bar, text="合并排版、样式同步与导出日志：", foreground="#475569").pack(side=tk.LEFT)

        log_wrap = ttk.Frame(act_box)
        log_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.fel_log_text = self._create_styled_log_text(log_wrap, height=4)
        self.fel_log_text.insert(
            tk.END,
            "提示：支持多份分篇文档（Part 1..N）按序整理/合并，也支持单个文档内包含多段 Part 标题与表格自动合并统一列宽。\n",
            "dim",
        )

    # ---------------- Tab 6: 系统设置 ----------------

    def _build_tab6_settings(self, parent: ttk.Frame):
        # Pack Area 3 & Area 2 at BOTTOM first so fixed sections NEVER clip, while Area 1's key editor expands smoothly
        lang_box = ttk.LabelFrame(
            parent,
            text=" 3. 常用语种置顶与标准字体库（常用与最近使用语种自动排在所有板块下拉框顶部） ",
            padding=10,
        )
        lang_box.pack(side=tk.BOTTOM, fill=tk.X)

        lang_row = ttk.Frame(lang_box)
        lang_row.pack(fill=tk.X)
        ttk.Button(
            lang_row,
            text="管理常用语种与标准字体库...",
            style="Action.TButton",
            command=self._open_lang_manager,
        ).pack(side=tk.RIGHT, padx=(12, 0))
        self.lbl_fav_summary = ttk.Label(
            lang_row,
            textvariable=self.fav_summary_var,
            foreground="#334155",
            justify=tk.LEFT,
            wraplength=640,
        )
        self.lbl_fav_summary.pack(side=tk.LEFT, fill=tk.X, expand=True)
        lang_row.bind(
            "<Configure>",
            lambda e: self.lbl_fav_summary.configure(wraplength=max(260, int(e.width) - 230)),
        )

        rule_box = ttk.LabelFrame(
            parent,
            text=" 2. 改点高亮与排版规则参数 ",
            padding=10,
        )
        rule_box.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 8))

        gap_row = ttk.Frame(rule_box)
        gap_row.pack(fill=tk.X)
        ttk.Label(
            gap_row,
            text="两处黄色高亮自动连片最大间隔词数：",
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#0f172a",
        ).pack(side=tk.LEFT)
        self.spin_yellow_gap = ttk.Spinbox(
            gap_row,
            from_=0,
            to=20,
            textvariable=self.yellow_gap_words_var,
            width=8,
            command=self._on_yellow_gap_changed,
        )
        self.spin_yellow_gap.pack(side=tk.LEFT, padx=(6, 12))
        self.spin_yellow_gap.bind("<KeyRelease>", lambda _e: self._refresh_top_status_summary())
        self.spin_yellow_gap.bind("<FocusOut>", self._on_yellow_gap_changed)
        self.spin_yellow_gap.bind("<Return>", self._on_yellow_gap_changed)

        ttk.Label(
            rule_box,
            text="同一段内两处黄色高亮之间未标色英文词数 ≤ 此数值时自动连起来标记高亮（默认 3，填 0 则不自动连片）",
            foreground="#475569",
        ).pack(fill=tk.X, pady=(5, 0))

        # Area 1: API Key Pool, Channel & Model Settings
        api_box = ttk.LabelFrame(
            parent,
            text=" 1. API 密钥池、通道与模型设置（跨所有工作台共享生效） ",
            padding=10,
        )
        api_box.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 8))

        combo_grid = ttk.Frame(api_box)
        combo_grid.pack(side=tk.TOP, fill=tk.X, pady=(0, 8))
        combo_grid.columnconfigure(1, weight=1)
        combo_grid.columnconfigure(3, weight=1)

        ttk.Label(combo_grid, text="选择模型：").grid(row=0, column=0, sticky=tk.W, pady=3)
        model_row_box = ttk.Frame(combo_grid)
        model_row_box.grid(row=0, column=1, sticky=tk.EW, pady=3, padx=(4, 16))
        model_row_box.columnconfigure(0, weight=1)
        self.settings_model_cb = ttk.Combobox(
            model_row_box,
            textvariable=self.model_label,
            values=[m[0] for m in self.dynamic_models],
            state="normal",
            width=26,
        )
        self.settings_model_cb.grid(row=0, column=0, sticky=tk.EW)
        self.settings_model_cb.bind("<<ComboboxSelected>>", lambda _e: self._save_settings())
        self.settings_model_cb.bind("<FocusOut>", lambda _e: self._save_settings())
        self.settings_model_cb.bind("<Return>", lambda _e: self._save_settings())
        self.btn_refresh_models = ttk.Button(
            model_row_box,
            text="🔄 加载最新模型",
            style="Compact.TButton",
            command=self._on_refresh_models_clicked,
        )
        self.btn_refresh_models.grid(row=0, column=1, padx=(4, 0))

        ttk.Label(combo_grid, text="接口通道：").grid(row=0, column=2, sticky=tk.W, pady=3)
        self.settings_api_mode_cb = ttk.Combobox(
            combo_grid,
            textvariable=self.api_mode_label,
            values=[m[0] for m in API_MODES],
            state="readonly",
            width=26,
        )
        self.settings_api_mode_cb.grid(row=0, column=3, sticky=tk.EW, pady=3, padx=(4, 0))
        self.settings_api_mode_cb.bind("<<ComboboxSelected>>", lambda _e: self._save_settings())

        ttk.Label(combo_grid, text="多 Key 调度策略：").grid(row=1, column=0, sticky=tk.W, pady=3)
        self.settings_rotation_cb = ttk.Combobox(
            combo_grid,
            textvariable=self.rotation_label,
            values=[m[0] for m in ROTATION_MODES],
            state="readonly",
            width=28,
        )
        self.settings_rotation_cb.grid(row=1, column=1, sticky=tk.EW, pady=3, padx=(4, 16))
        self.settings_rotation_cb.bind("<<ComboboxSelected>>", lambda _e: self._save_settings())

        ttk.Checkbutton(
            combo_grid,
            text="本机加密记住密钥池 (Windows DPAPI)",
            variable=self.remember_key_var,
            command=self._save_settings,
        ).grid(row=1, column=2, columnspan=2, sticky=tk.W, pady=3)

        ttk.Label(combo_grid, text="网络代理(选填)：").grid(row=2, column=0, sticky=tk.W, pady=3)
        proxy_row_box = ttk.Frame(combo_grid)
        proxy_row_box.grid(row=2, column=1, columnspan=3, sticky=tk.EW, pady=3, padx=(4, 0))
        proxy_row_box.columnconfigure(0, weight=1)
        self.ent_network_proxy = ttk.Entry(proxy_row_box, textvariable=self.network_proxy_var)
        self.ent_network_proxy.grid(row=0, column=0, sticky=tk.EW)
        self.ent_network_proxy.bind("<FocusOut>", lambda _e: self._save_settings())
        self.ent_network_proxy.bind("<Return>", lambda _e: self._on_network_indicator_clicked())
        ttk.Button(
            proxy_row_box,
            text="🌐 检测网络",
            style="Compact.TButton",
            command=self._on_network_indicator_clicked,
        ).grid(row=0, column=1, padx=(6, 8))
        ttk.Label(
            proxy_row_box,
            text="留空=自动识别系统代理并支持直连回退；未开系统代理时可填如 http://127.0.0.1:7890",
            foreground="#64748b",
        ).grid(row=0, column=2, sticky=tk.W)

        # Pack bottom buttons & status inside Area 1 BEFORE flexible Text editor so buttons NEVER clip
        api_btns = ttk.Frame(api_box)
        api_btns.pack(side=tk.BOTTOM, fill=tk.X, pady=(6, 0))

        self.btn_settings_save = _make_primary_btn(
            api_btns,
            text="💾 保存设置",
            group_key="config",
            command=self._on_save_settings_clicked,
        )
        self.btn_settings_save.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_settings_test = make_secondary_button(
            api_btns,
            text="🔌 测试连接",
            group_key="config",
            command=self._on_test_api,
        )
        self.btn_settings_test.pack(side=tk.LEFT, padx=(0, 8))
        self.test_btn = self.btn_settings_test

        self.btn_settings_test_all = make_secondary_button(
            api_btns,
            text="⚡ 批量检测全部 Key",
            group_key="config",
            command=self._open_key_pool_dialog,
        )
        self.btn_settings_test_all.pack(side=tk.LEFT, padx=(0, 8))
        self.pool_btn = self.btn_settings_test_all

        self.btn_settings_clear_keys = make_subtle_button(
            api_btns,
            text="清空输入",
            command=self._on_clear_settings_keys,
        )
        self.btn_settings_clear_keys.pack(side=tk.LEFT)

        self.settings_status_lbl = ttk.Label(
            api_box,
            textvariable=self.settings_save_status_var,
            foreground="#475569",
        )
        self.settings_status_lbl.pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 0))

        key_hdr = ttk.Frame(api_box)
        key_hdr.pack(side=tk.TOP, fill=tk.X, pady=(0, 4))
        ttk.Label(
            key_hdr,
            textvariable=self.settings_key_count_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.RIGHT)
        ttk.Label(
            key_hdr,
            text="API Key 池列表（每行 1 个 Key，支持 # 备注，与弹窗实时同步）：",
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#0f172a",
        ).pack(side=tk.LEFT)

        ed_outer = ttk.Frame(api_box)
        ed_outer.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        ed_hsb = ttk.Scrollbar(
            ed_outer,
            orient=tk.HORIZONTAL,
            command=lambda *a: self.settings_key_editor.xview(*a) if self.settings_key_editor else None,
        )
        ed_hsb.pack(side=tk.BOTTOM, fill=tk.X)

        ed_inner = ttk.Frame(ed_outer)
        ed_inner.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        self.settings_key_editor = tk.Text(
            ed_inner,
            height=5,
            wrap=tk.NONE,
            font=(MONO_FONT_FAMILY, _ui_pt(9)),
            bg="#ffffff",
            fg="#0f172a",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=6,
            undo=True,
        )
        ed_vsb = ttk.Scrollbar(ed_inner, orient=tk.VERTICAL, command=self.settings_key_editor.yview)
        self.settings_key_editor.configure(yscrollcommand=ed_vsb.set, xscrollcommand=ed_hsb.set)
        self.settings_key_editor.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ed_vsb.pack(side=tk.RIGHT, fill=tk.Y)

        if self._pool_multiline_text.strip():
            self.settings_key_editor.insert("1.0", self._pool_multiline_text.strip() + "\n")

        self.settings_key_editor.bind("<KeyRelease>", self._on_settings_key_editor_modified)
        self.settings_key_editor.bind("<<Paste>>", lambda _e: self.root.after(20, self._on_settings_key_editor_modified))

    # ---------------- Tab 7: 讲道稿排查神话 ----------------

    def _build_tab7_quote_checker(self, parent: ttk.Frame):
        _pw, upper, lower = _make_vertical_paned(
            parent, upper_weight=2, lower_weight=1, min_top=290, min_bottom=140
        )

        # 1. Document Titles & Direct Files Input Frame
        src_frame = ttk.LabelFrame(
            upper,
            text=" 1. 待排查讲道稿来源（输入篇目名单去指定文件夹自动搜索，或直接拖入/选择中英讲道稿 .docx 与文件夹） ",
            padding=8,
        )
        src_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True, pady=(0, 6))

        drop_zone = self._make_interactive_drop_zone(
            src_frame,
            "直接拖入中英讲道稿 .docx、讲道稿文件夹或中英神话总库文件夹即可载入（点击也可选择讲道稿文件）",
            self._sm_add_files,
        )
        drop_zone.pack(fill=tk.X, pady=(0, 6))

        btn_bar = ttk.Frame(src_frame)
        btn_bar.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            btn_bar,
            text="导入篇目名单 (.docx / .txt)...",
            style="Action.TButton",
            command=self._sm_import_titles_file,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            btn_bar,
            text="直接选择讲道稿 (.docx)...",
            style="Action.TButton",
            command=self._sm_add_files,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(
            btn_bar,
            text="选择讲道稿文件夹...",
            style="Action.TButton",
            command=self._sm_add_folder,
        ).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(btn_bar, text="清空", command=self._sm_clear_all).pack(side=tk.LEFT, padx=(0, 12))
        ttk.Label(
            btn_bar,
            textvariable=self.sm_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        ed_wrap = ttk.Frame(src_frame)
        ed_wrap.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
        self.sm_titles_text = tk.Text(
            ed_wrap,
            height=4,
            wrap=tk.WORD,
            font=(UI_FONT_FAMILY, _ui_pt(9)),
            bg="#ffffff",
            fg="#0f172a",
            relief=tk.SOLID,
            borderwidth=1,
            padx=8,
            pady=5,
            undo=True,
        )
        sm_tvsb = ttk.Scrollbar(ed_wrap, orient=tk.VERTICAL, command=self.sm_titles_text.yview)
        self.sm_titles_text.configure(yscrollcommand=sm_tvsb.set)
        self.sm_titles_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sm_tvsb.pack(side=tk.RIGHT, fill=tk.Y)
        self.sm_titles_text.bind("<KeyRelease>", lambda _e: self._sm_update_summary())
        self.sm_titles_text.bind("<<Paste>>", lambda _e: self.root.after(20, self._sm_update_summary))

        # 2. Directories & Output Mode Frame
        cfg_frame = ttk.LabelFrame(
            upper,
            text=" 2. 讲道稿搜索目录、中英神话总库与输出方式（提取全部蓝色字并单独导出中文蓝字稿，神话使用部分标记深青淡色80%底纹） ",
            padding=8,
        )
        cfg_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))
        cfg_frame.columnconfigure(1, weight=1)

        self.lbl_sm_search_dir = ttk.Label(cfg_frame, text="讲道稿所在文件夹：")
        self.lbl_sm_search_dir.grid(row=0, column=0, sticky=tk.W, pady=2)
        self.ent_sm_search_dir = ttk.Entry(cfg_frame, textvariable=self.sm_search_dir_var)
        self.ent_sm_search_dir.grid(row=0, column=1, columnspan=2, sticky=tk.EW, pady=2, padx=(4, 6))
        ttk.Button(cfg_frame, text="浏览...", command=self._sm_browse_search_dir).grid(row=0, column=3, sticky=tk.EW, pady=2)

        self.lbl_sm_lib_dir = ttk.Label(cfg_frame, text="中英总库目录：")
        self.lbl_sm_lib_dir.grid(row=1, column=0, sticky=tk.W, pady=2)
        self.ent_sm_lib_dir = ttk.Entry(cfg_frame, textvariable=self.sm_lib_dir_var)
        self.ent_sm_lib_dir.grid(row=1, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        ttk.Button(cfg_frame, text="浏览...", command=self._sm_browse_lib_dir).grid(row=1, column=2, sticky=tk.EW, pady=2, padx=(0, 4))
        self.btn_sm_refresh_lib = ttk.Button(cfg_frame, text="刷新总库", command=self._sm_refresh_lib_index)
        self.btn_sm_refresh_lib.grid(row=1, column=3, sticky=tk.EW, pady=2)

        self.lbl_sm_output_dir = ttk.Label(cfg_frame, text="输出保存目录：")
        self.lbl_sm_output_dir.grid(row=2, column=0, sticky=tk.W, pady=2)
        self.ent_sm_output_dir = ttk.Entry(cfg_frame, textvariable=self.sm_output_dir_var)
        self.ent_sm_output_dir.grid(row=2, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        ttk.Button(cfg_frame, text="浏览...", command=self._sm_browse_output_dir).grid(row=2, column=2, sticky=tk.EW, pady=2, padx=(0, 4))
        ttk.Button(cfg_frame, text="打开目录", command=self._sm_open_output_dir).grid(row=2, column=3, sticky=tk.EW, pady=2)

        opt_row = ttk.Frame(cfg_frame)
        opt_row.grid(row=3, column=0, columnspan=4, sticky=tk.EW, pady=(4, 0))
        ttk.Label(opt_row, text="输出方式：").pack(side=tk.LEFT)
        ttk.Radiobutton(
            opt_row,
            text="汇总为一个总文档（推荐）",
            value="merged",
            variable=self.sm_output_mode_var,
        ).pack(side=tk.LEFT, padx=(4, 10))
        ttk.Radiobutton(
            opt_row,
            text="按讲道稿分别单独输出",
            value="per_doc",
            variable=self.sm_output_mode_var,
        ).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Radiobutton(
            opt_row,
            text="同时输出汇总与单篇文档",
            value="both",
            variable=self.sm_output_mode_var,
        ).pack(side=tk.LEFT, padx=(0, 16))

        opt_row2 = ttk.Frame(cfg_frame)
        opt_row2.grid(row=4, column=0, columnspan=4, sticky=tk.EW, pady=(2, 0))
        ttk.Label(opt_row2, text="后缀日期：").pack(side=tk.LEFT)
        ttk.Entry(opt_row2, textvariable=self.sm_date_var, width=10).pack(side=tk.LEFT, padx=(4, 16))
        ttk.Checkbutton(
            opt_row2,
            text="使用 AI 精准核对中英段落与标色边界（推荐）",
            variable=self.sm_enable_ai_var,
            command=self._save_settings,
        ).pack(side=tk.LEFT)

        # 3. Action & Progress Bar
        run_frame = ttk.Frame(upper)
        run_frame.pack(side=tk.TOP, fill=tk.X, pady=(2, 2))
        self.btn_sm_run = _make_primary_btn(
            run_frame,
            text="▶ 开始排查讲道稿神话并导出",
            group_key="final",
            padx=18,
            pady=6,
            command=self._on_run_quote_checker,
        )
        self.btn_sm_run.pack(side=tk.LEFT, padx=(0, 12))

        prog_right = ttk.Frame(run_frame)
        prog_right.pack(side=tk.LEFT, fill=tk.X, expand=True)
        status_top = ttk.Frame(prog_right)
        status_top.pack(fill=tk.X)
        self.sm_stage_lbl = ttk.Label(
            status_top,
            textvariable=self.sm_stage_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#334155",
        )
        self.sm_stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(
            status_top,
            textvariable=self.sm_pct_timer_var,
            font=(MONO_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.RIGHT)
        ThemedProgressBar(
            prog_right,
            variable=self.sm_progress_var,
            maximum=100.0,
            group_key="final",
        ).pack(fill=tk.X, pady=(3, 0))

        # 4. Log Pane
        log_frame = ttk.LabelFrame(lower, text=" 3. 讲道稿排查神话与去重合并实时日志 ", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(2, 0))
        log_top = ttk.Frame(log_frame)
        log_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            log_top,
            text="清空日志",
            style="Compact.TButton",
            command=lambda: self._clear_log_widget(self.sm_log_text),
        ).pack(side=tk.RIGHT)
        ttk.Label(
            log_top,
            text="讲道稿检索定位、蓝色文字提取导出、中英神话总库段落匹配、深青淡色80%底纹标色与跨篇重复报告详情：",
            foreground="#475569",
        ).pack(side=tk.LEFT)
        log_body = ttk.Frame(log_frame)
        log_body.pack(fill=tk.BOTH, expand=True)
        self.sm_log_text = self._create_styled_log_text(log_body, height=5)
        self.sm_log_text.insert(
            tk.END,
            "提示：自动提取文稿全部蓝色文字（剥离引导语与摘自出处、跳过作者署名），同步导出「中文蓝色文字整理稿」与「中英总库引文摘取稿（深青个性色1淡色80%底纹）」，仅不同篇目重复引用同一段时才写入重复报告。\n",
            "dim",
        )

    # ---------------- Tab 8: 排版组登记改点 ----------------

    def _build_tab8_typeset_registrar(self, parent: ttk.Frame):
        _pw, upper, lower = _make_vertical_paned(
            parent, upper_weight=0, lower_weight=1, min_top=270, min_bottom=140
        )

        # 1. Folders & Live Pairing Frame
        dir_frame = ttk.LabelFrame(
            upper,
            text=" 1. 改前 / 改后文件夹与输出目录设置（支持拖入「改前」「改后」目录，或直接拖入包含两者的上级总文件夹一键识别） ",
            padding=8,
        )
        dir_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        self.ts_drop_zone = self._make_interactive_drop_zone(
            dir_frame,
            "📥 直接拖入「改前」与「改后」文件夹，或拖入同时含 改前/ 与 改后/ 的上级文件夹即可自动配对（点击可浏览选择）",
            self._ts_browse_smart_or_before,
            group_key="final",
        )
        self.ts_drop_zone.pack(fill=tk.X, pady=(0, 6))

        paths_grid = ttk.Frame(dir_frame)
        paths_grid.pack(fill=tk.X)
        paths_grid.columnconfigure(1, weight=1)

        self.lbl_ts_before_dir = ttk.Label(paths_grid, text="改前文件夹：")
        self.lbl_ts_before_dir.grid(row=0, column=0, sticky=tk.W, pady=2)
        self.ent_ts_before_dir = ttk.Entry(paths_grid, textvariable=self.ts_before_dir_var)
        self.ent_ts_before_dir.grid(row=0, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        ttk.Button(
            paths_grid, text="浏览...", style="Compact.TButton", command=self._ts_browse_before_dir
        ).grid(row=0, column=2, sticky=tk.EW, pady=2, padx=(0, 4))
        self.btn_ts_swap = ttk.Button(
            paths_grid, text="⇄ 互换改前/改后", style="Compact.TButton", command=self._ts_swap_dirs
        )
        self.btn_ts_swap.grid(row=0, column=3, sticky=tk.EW, pady=2)

        self.lbl_ts_after_dir = ttk.Label(paths_grid, text="改后文件夹：")
        self.lbl_ts_after_dir.grid(row=1, column=0, sticky=tk.W, pady=2)
        self.ent_ts_after_dir = ttk.Entry(paths_grid, textvariable=self.ts_after_dir_var)
        self.ent_ts_after_dir.grid(row=1, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        ttk.Button(
            paths_grid, text="浏览...", style="Compact.TButton", command=self._ts_browse_after_dir
        ).grid(row=1, column=2, sticky=tk.EW, pady=2, padx=(0, 4))
        self.btn_ts_refresh_pair = ttk.Button(
            paths_grid, text="刷新配对", style="Compact.TButton", command=self._ts_refresh_summary
        )
        self.btn_ts_refresh_pair.grid(row=1, column=3, sticky=tk.EW, pady=2)

        self.lbl_ts_output_dir = ttk.Label(paths_grid, text="输出保存目录：")
        self.lbl_ts_output_dir.grid(row=2, column=0, sticky=tk.W, pady=2)
        self.ent_ts_output_dir = ttk.Entry(paths_grid, textvariable=self.ts_output_dir_var)
        self.ent_ts_output_dir.grid(row=2, column=1, sticky=tk.EW, pady=2, padx=(4, 6))
        ttk.Button(
            paths_grid, text="浏览...", style="Compact.TButton", command=self._ts_browse_output_dir
        ).grid(row=2, column=2, sticky=tk.EW, pady=2, padx=(0, 4))
        ttk.Button(
            paths_grid, text="打开目录", style="Compact.TButton", command=self._ts_open_output_dir
        ).grid(row=2, column=3, sticky=tk.EW, pady=2)

        sum_row = ttk.Frame(dir_frame)
        sum_row.pack(fill=tk.X, pady=(5, 0))
        self.lbl_ts_summary = ttk.Label(
            sum_row,
            textvariable=self.ts_summary_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        )
        self.lbl_ts_summary.pack(side=tk.LEFT, fill=tk.X, expand=True)

        # 2. Scheme & Date Options Frame
        opt_frame = ttk.LabelFrame(
            upper,
            text=" 2. 登记方案与输出设置（按文档独立分项 · 保留原稿字体/字号/颜色/加粗 · 同步输出 Excel 与 Word 登记表 + 黄底对比稿） ",
            padding=8,
        )
        opt_frame.pack(side=tk.TOP, fill=tk.X, pady=(0, 6))

        sch_row1 = ttk.Frame(opt_frame)
        sch_row1.pack(fill=tk.X, pady=(0, 2))
        date_box = ttk.Frame(sch_row1)
        date_box.pack(side=tk.RIGHT)
        ttk.Label(date_box, text="后缀日期：").pack(side=tk.LEFT)
        ttk.Entry(date_box, textvariable=self.ts_date_var, width=10).pack(side=tk.LEFT, padx=(4, 0))

        ttk.Label(sch_row1, text="登记方案：", font=(UI_FONT_FAMILY, _ui_pt(9), "bold")).pack(side=tk.LEFT)
        ttk.Radiobutton(
            sch_row1,
            text="方案一：按文档分项顺序登记（仅合并同一文档内五号字体，跨文档不合并）+ 输出黄底对比稿",
            value="scheme1",
            variable=self.ts_scheme_var,
        ).pack(side=tk.LEFT, padx=(4, 8))

        sch_row2 = ttk.Frame(opt_frame)
        sch_row2.pack(fill=tk.X)
        ttk.Label(sch_row2, text="　　　　　").pack(side=tk.LEFT)
        ttk.Radiobutton(
            sch_row2,
            text="方案二：按文档分项登记，同一文档内重复改点全部合并（长句排前面，跨文档不合并）+ 输出黄底对比稿",
            value="scheme2",
            variable=self.ts_scheme_var,
        ).pack(side=tk.LEFT, padx=(4, 8))

        # 3. Primary CTA & Progress Bar
        run_frame = ttk.Frame(upper)
        run_frame.pack(side=tk.TOP, fill=tk.X, pady=(2, 2))
        self.btn_ts_run = _make_primary_btn(
            run_frame,
            text="▶ 开始提取登记改点并自检",
            group_key="final",
            padx=18,
            pady=6,
            command=self._on_run_typeset_registrar,
        )
        self.btn_ts_run.pack(side=tk.LEFT, padx=(0, 12))

        prog_right = ttk.Frame(run_frame)
        prog_right.pack(side=tk.LEFT, fill=tk.X, expand=True)
        status_top = ttk.Frame(prog_right)
        status_top.pack(fill=tk.X)
        self.ts_stage_lbl = ttk.Label(
            status_top,
            textvariable=self.ts_stage_var,
            font=(UI_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#334155",
        )
        self.ts_stage_lbl.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(
            status_top,
            textvariable=self.ts_pct_timer_var,
            font=(MONO_FONT_FAMILY, _ui_pt(9), "bold"),
            foreground="#1d4ed8",
        ).pack(side=tk.RIGHT)
        ThemedProgressBar(
            prog_right,
            variable=self.ts_progress_var,
            maximum=100.0,
            group_key="final",
        ).pack(fill=tk.X, pady=(3, 0))

        # 4. Real-Time Log Pane
        log_frame = ttk.LabelFrame(
            lower,
            text=" 3. 排版组改点提取、栏目分类与闭环替换自检实时日志（可拖动上方分隔条调节高度） ",
            padding=6,
        )
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(2, 0))
        log_top = ttk.Frame(log_frame)
        log_top.pack(fill=tk.X, pady=(0, 4))
        ttk.Button(
            log_top,
            text="清空日志",
            style="Compact.TButton",
            command=lambda: self._clear_log_widget(self.ts_log_text),
        ).pack(side=tk.RIGHT)
        ttk.Label(
            log_top,
            text="章节配对、五号字/有摘自拆分、九类栏目备注、黄底对比稿生成与闭环替换自检详情：",
            foreground="#475569",
        ).pack(side=tk.LEFT)
        log_body = ttk.Frame(log_frame)
        log_body.pack(fill=tk.BOTH, expand=True)
        self.ts_log_text = self._create_styled_log_text(log_body, height=5)
        self.ts_log_text.insert(
            tk.END,
            "提示：\n"
            "• 方案一 vs 方案二：方案一按文档与段落次序登记（仅自动合并重复的「五号字体」改点）；方案二将全部相同重复改点合并登记并按字数由多到少排序。\n"
            "• 五号字 / 有摘自规则：纯五号字（10.5pt/10pt）改点归入「五号字体」区块；小四正文后接五号字出处时，若出处未改则自动拆开仅登记正文，若出处亦有改动则保留整体并备注「有摘自」。\n"
            "• 九类栏目备注、对比稿与闭环自检：自动识别九大固定栏目（多语种固定栏目标题）及对应子项标题/脚注备注；仅对有改点的文档导出黄底「对比稿」，并在导出后按登记表逐条模拟替换「改前稿」与「改后原稿」进行 100% 闭环自检。\n",
            "dim",
        )

    @staticmethod
    def _create_styled_log_text(parent: tk.Misc, height: int = 8) -> tk.Text:
        tw = tk.Text(
            parent,
            height=height,
            wrap=tk.WORD,
        )
        style_semantic_log_widget(tw)
        tw.tag_configure("retry", foreground="#b45309")
        sb = ttk.Scrollbar(parent, orient=tk.VERTICAL, command=tw.yview)
        tw.configure(yscrollcommand=sb.set)
        tw.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        return tw

    @staticmethod
    def _clear_log_widget(tw: tk.Text):
        tw.delete("1.0", tk.END)

    # ---------------- Drag & Drop & Library Indexing ----------------

    def _sync_indexing_badge_ui(self):
        try:
            if not hasattr(self, "top_indexing_lbl") or not self.top_indexing_lbl.winfo_exists():
                return
            with self._indexing_lock:
                cnt = len(self._indexing_inflight)
            if cnt > 0:
                self.top_indexing_var.set(f"🔄 正在后台建库 ({cnt})...")
                self.top_indexing_lbl.pack(side=tk.RIGHT, padx=(0, 8))
            else:
                self.top_indexing_var.set("")
                self.top_indexing_lbl.pack_forget()
        except Exception:
            pass

    def _warm_library_index_async(self, lib_dir: str, force_rebuild: bool = False, target_tab: str = "main"):
        raw = (lib_dir or "").strip()
        if not raw or ensure_library_index is None:
            return
        try:
            rp = Path(raw).resolve()
        except Exception:
            return
        if not rp.is_dir():
            if force_rebuild:
                messagebox.showwarning("提示", "请先选择真实存在的语种总库文件夹目录。")
            return

        norm_key = os.path.normcase(str(rp))
        if target_tab == "fa":
            self._last_typed_fa_lib_norm = norm_key
        else:
            self._last_typed_lib_norm = norm_key

        with self._indexing_lock:
            if norm_key in self._indexing_inflight:
                if force_rebuild:
                    self._log("⏳ 该总库目录正在后台扫描建库中，请稍候...", target_tab=target_tab)
                return
            self._indexing_inflight.add(norm_key)

        self.root.after(0, self._sync_indexing_badge_ui)

        if force_rebuild:
            self._log(f"🔄 正在强制重新扫描并刷新语种总库索引：{rp} ...", target_tab=target_tab)

        def _bg_worker():
            t0 = time.perf_counter()
            try:
                info = _call_compatible(ensure_library_index, str(rp), force_rebuild=force_rebuild)
                if isinstance(info, dict):
                    total_files = info.get("total_files", 0)
                    total_rows = info.get("total_rows", 0)
                    rebuilt = info.get("rebuilt_files", 0)
                    elapsed_sec = float(info.get("elapsed_sec", time.perf_counter() - t0))
                    if force_rebuild:
                        self._log(
                            f"✅ 总库索引已强制刷新至最新状态：共 {total_files} 篇文档（{total_rows} 段，重解析 {rebuilt} 篇，耗时 {elapsed_sec:.1f}s）",
                            target_tab=target_tab,
                        )
                    else:
                        self._log(
                            f"📚 总库后台索引已就绪：共 {total_files} 篇文档（{total_rows} 段），支持无标题极速检索（耗时 {elapsed_sec:.1f}s）",
                            target_tab=target_tab,
                        )
            except Exception as ex:
                clean_msg = _format_exception_concise(ex)
                self._log(f"⚠️ 总库索引刷新跳过：{clean_msg}", target_tab=target_tab)
            finally:
                with self._indexing_lock:
                    self._indexing_inflight.discard(norm_key)
                try:
                    self.root.after(0, self._sync_indexing_badge_ui)
                except Exception:
                    pass

        threading.Thread(target=_bg_worker, daemon=True).start()

    def _refresh_library_index_manual(self, lib_dir: str, target_tab: str = "main"):
        raw = (lib_dir or "").strip()
        if not raw:
            messagebox.showinfo("提示", "请先选择【语种总库目录】，再点击「刷新总库」。")
            return
        self._save_settings()
        self._warm_library_index_async(raw, force_rebuild=True, target_tab=target_tab)

    def _on_library_entry_committed(self, _event=None):
        raw = self.library_dir_var.get().strip()
        if not raw:
            return
        try:
            rp = Path(raw).resolve()
        except Exception:
            return
        if not rp.is_dir():
            return
        norm_key = os.path.normcase(str(rp))
        if norm_key != self._last_typed_lib_norm:
            self._save_settings()
            self._warm_library_index_async(str(rp), target_tab="main")

    def _on_fa_library_entry_committed(self, _event=None):
        raw = self.fa_library_dir_var.get().strip()
        if not raw:
            return
        try:
            rp = Path(raw).resolve()
        except Exception:
            return
        if not rp.is_dir():
            return
        norm_key = os.path.normcase(str(rp))
        if norm_key != self._last_typed_fa_lib_norm:
            self._save_settings()
            self._warm_library_index_async(str(rp), target_tab="fa")

    def _setup_drag_and_drop(self):
        # Left sidebar navigation buttons
        self.dnd.register_target(self.nav_btn_main, lambda ps: (self._switch_tab("main"), self._handle_tab1_drop(ps)))
        self.dnd.register_target(
            self.nav_btn_recolor, lambda ps: (self._switch_tab("recolor"), self._handle_recolor_drop(ps))
        )
        self.dnd.register_target(self.nav_btn_fa, lambda ps: (self._switch_tab("fa"), self._handle_tab2_drop(ps)))
        self.dnd.register_target(self.nav_btn_dd, lambda ps: (self._switch_tab("dd"), self._handle_tab3_drop(ps)))
        if getattr(self, "ingest_panel", None) is not None:
            self.dnd.register_target(
                self.nav_btn_ingest,
                lambda ps: (self._switch_tab("ingest"), self.ingest_panel.handle_fallback_drop(ps)),
            )
            self.ingest_panel.register_dnd_targets(self.dnd)
        self.dnd.register_target(self.nav_btn_wc, lambda ps: (self._switch_tab("wc"), self._wc_ingest_paths(ps)))
        self.dnd.register_target(self.nav_btn_fel, lambda ps: (self._switch_tab("fel"), self._fel_ingest_paths(ps)))
        self.dnd.register_target(self.nav_btn_quote_check, lambda ps: (self._switch_tab("quote_check"), self._handle_quote_check_drop(ps)))
        self.dnd.register_target(self.nav_btn_typeset, lambda ps: (self._switch_tab("typeset"), self._handle_typeset_drop(ps)))
        for _pk, _nb, _pa in (
            ("book_update", self.nav_btn_book_update, getattr(self, "book_update_panel", None)),
            ("hymn_rev", self.nav_btn_hymn_rev, getattr(self, "hymn_rev_panel", None)),
            ("hymn_ingest", self.nav_btn_hymn_ingest, getattr(self, "hymn_ingest_panel", None)),
            ("movie_suite", self.nav_btn_movie_suite, getattr(self, "movie_panel", None)),
            ("quality_suite", self.nav_btn_quality_suite, getattr(self, "quality_panel", None)),
            ("foreign_mix", self.nav_btn_foreign_mix, getattr(self, "foreign_mix_panel", None)),
        ):
            if _pa is not None:
                self.dnd.register_target(
                    _nb,
                    lambda ps, __pk=_pk, __pa=_pa: (self._switch_tab(__pk), __pa.handle_fallback_drop(ps)),
                )
                _pa.register_dnd_targets(self.dnd)

        # Tab 1 specific input rows
        for w in (self.lbl_input_docx, self.ent_input_docx):
            self.dnd.register_target(w, self._on_drop_input_docx)
        for w in (self.lbl_library_dir, self.ent_library_dir):
            self.dnd.register_target(w, self._on_drop_library_dir)
        for w in (self.lbl_output_dir, self.ent_output_dir):
            self.dnd.register_target(w, self._on_drop_output_dir)
        for w in (self.chk_sc1_master, self.ent_sc1_master_path):
            self.dnd.register_target(w, self._on_drop_sc1_master_path)
        for w in (self.chk_sc1_dedup, self.ent_sc1_dedup_dir):
            self.dnd.register_target(w, self._on_drop_sc1_dedup_dir)

        # Tab Recolor specific input rows
        for w in (getattr(self, "rc_drop_zone", None), getattr(self, "rc_tree", None)):
            if w is not None:
                self.dnd.register_target(w, self._rc_ingest_paths)
        for w in (getattr(self, "lbl_rc_out_dir", None), getattr(self, "ent_rc_out_dir", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_rc_out_dir)

        # Tab 2 specific input rows
        self.dnd.register_target(self.fa_titles_text, self._on_drop_fa_titles_file)
        for w in (self.lbl_fa_master_dir, self.ent_fa_master_dir):
            self.dnd.register_target(w, self._on_drop_fa_master_dir)
        for w in (self.lbl_fa_library_dir, self.ent_fa_library_dir):
            self.dnd.register_target(w, self._on_drop_fa_library_dir)
        for w in (self.lbl_fa_output_dir, self.ent_fa_output_dir):
            self.dnd.register_target(w, self._on_drop_fa_output_dir)
        for w in (self.chk_fa_dedup, self.ent_fa_dedup_dir):
            self.dnd.register_target(w, self._on_drop_fa_dedup_dir)

        # Tab 3 specific input rows
        for w in (self.lbl_dd_pkg_dir, self.ent_dd_pkg_dir):
            self.dnd.register_target(w, self._on_drop_dd_pkg_dir)
        for w in (self.lbl_dd_out_dir, self.ent_dd_out_dir):
            self.dnd.register_target(w, self._on_drop_dd_out_dir)

        # Tab 4 specific copy-folder target
        for w in (self.wc_copy_radio, self.wc_copy_dir_entry):
            self.dnd.register_target(w, self._on_drop_wc_copy_dir)

        # Tab 5 specific output-folder target
        for w in (self.lbl_fel_output_dir, self.ent_fel_output_dir):
            self.dnd.register_target(w, self._on_drop_fel_output_dir)
        for w in (getattr(self, "lbl_fel_split_ref", None), getattr(self, "ent_fel_split_ref", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_fel_split_ref_dir)
        for w in (getattr(self, "lbl_fel_split_out", None), getattr(self, "ent_fel_split_out", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_fel_split_out_dir)

        # Tab 7 (Document Quote Checker) specific targets
        if getattr(self, "sm_titles_text", None) is not None:
            self.dnd.register_target(self.sm_titles_text, self._on_drop_sm_titles_file)
        for w in (getattr(self, "lbl_sm_search_dir", None), getattr(self, "ent_sm_search_dir", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_sm_search_dir)
        for w in (getattr(self, "lbl_sm_lib_dir", None), getattr(self, "ent_sm_lib_dir", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_sm_lib_dir)
        for w in (getattr(self, "lbl_sm_output_dir", None), getattr(self, "ent_sm_output_dir", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_sm_output_dir)

        # Tab 8 (Typeset Registrar) specific targets
        if getattr(self, "ts_drop_zone", None) is not None:
            self.dnd.register_target(self.ts_drop_zone, self._handle_typeset_drop)
        for w in (getattr(self, "lbl_ts_before_dir", None), getattr(self, "ent_ts_before_dir", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_ts_before_dir)
        for w in (getattr(self, "lbl_ts_after_dir", None), getattr(self, "ent_ts_after_dir", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_ts_after_dir)
        for w in (getattr(self, "lbl_ts_output_dir", None), getattr(self, "ent_ts_output_dir", None)):
            if w is not None:
                self.dnd.register_target(w, self._on_drop_ts_output_dir)

        self.dnd.on_dispatched = self._on_classic_drop_dispatched
        self.dnd.install()

    def _on_classic_drop_dispatched(self, paths: list[Path], _hit_widget=None) -> None:
        """经典界面拖入反馈：在当前页「实时处理日志」写入本次拖入的文件/文件夹及其包含的文档数量。"""
        if not callable(summarize_dropped_paths) or not paths:
            return
        try:
            info = summarize_dropped_paths(paths)
            self._append_log_any_tab(f"📂 本次拖入：{info.get('summary', '')}", self.active_tab_key)
        except Exception:
            pass

    def _on_drop_fallback(self, paths: list[Path]):
        if self.active_tab_key == "recolor":
            self._handle_recolor_drop(paths)
        elif self.active_tab_key == "fa":
            self._handle_tab2_drop(paths)
        elif self.active_tab_key == "dd":
            self._handle_tab3_drop(paths)
        elif self.active_tab_key == "ingest":
            if getattr(self, "ingest_panel", None) is not None:
                self.ingest_panel.handle_fallback_drop(paths)
        elif self.active_tab_key == "wc":
            self._wc_ingest_paths(paths)
        elif self.active_tab_key == "fel":
            if getattr(self, "fel_sub_nb", None) is not None and self.fel_sub_nb.index(self.fel_sub_nb.select()) == 1:
                self._fel_split_handle_drop(paths)
            else:
                self._fel_ingest_paths(paths)
        elif self.active_tab_key == "quote_check":
            self._handle_quote_check_drop(paths)
        elif self.active_tab_key == "typeset":
            self._handle_typeset_drop(paths)
        elif self.active_tab_key == "book_update":
            if getattr(self, "book_update_panel", None) is not None:
                self.book_update_panel.handle_fallback_drop(paths)
        elif self.active_tab_key == "hymn_rev":
            if getattr(self, "hymn_rev_panel", None) is not None:
                self.hymn_rev_panel.handle_fallback_drop(paths)
        elif self.active_tab_key == "hymn_ingest":
            if getattr(self, "hymn_ingest_panel", None) is not None:
                self.hymn_ingest_panel.handle_fallback_drop(paths)
        elif self.active_tab_key == "movie_suite":
            if getattr(self, "movie_panel", None) is not None:
                self.movie_panel.handle_fallback_drop(paths)
        elif self.active_tab_key == "quality_suite":
            if getattr(self, "quality_panel", None) is not None:
                self.quality_panel.handle_fallback_drop(paths)
        elif self.active_tab_key == "foreign_mix":
            if getattr(self, "foreign_mix_panel", None) is not None:
                self.foreign_mix_panel.handle_fallback_drop(paths)
        elif self.active_tab_key == "settings":
            return
        else:
            self._handle_tab1_drop(paths)

    @staticmethod
    def _extract_docx_from_paths(paths: list[Path]) -> list[Path]:
        out: list[Path] = []
        for p in paths:
            try:
                rp = p.resolve()
                if rp.is_file() and rp.suffix.lower() == ".docx" and not rp.name.startswith("~$"):
                    out.append(rp)
                elif rp.is_dir():
                    top = sorted(x for x in rp.glob("*.docx") if not x.name.startswith("~$"))
                    if top:
                        out.extend(top)
                    else:
                        out.extend(sorted(x for x in rp.rglob("*.docx") if not x.name.startswith("~$")))
            except Exception:
                continue
        return out

    # ---- Tab 1 Drop & Helpers ----

    def _on_tab1_lang_selected(self, _event=None):
        code = self._get_selected_lang_code()
        if code and code != "AUTO":
            self._record_recent_lang_and_refresh(code, save=True)
        else:
            self._save_settings()

    def _refresh_input_docx_status(self):
        raw = self.input_docx_var.get().strip()
        if not raw:
            messagebox.showinfo("提示", "请先选择或拖入【待整理文档 / 文件夹】。")
            return
        files = resolve_sc1_input_docx_list(raw) if callable(resolve_sc1_input_docx_list) else []
        if not files:
            msg = f"未在指定路径中找到有效的 .docx 文档：{raw}"
            self._append_log(f"⚠️ {msg}", target_tab="main")
            messagebox.showwarning("未找到文档", msg)
            return
        if len(files) == 1:
            p = files[0]
            st = p.stat()
            mtime_str = datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
            size_kb = max(1, int(round(st.st_size / 1024.0)))
            log_msg = (
                f"🔄 已刷新待整理文档状态：{p.name}（最后修改：{mtime_str}，大小：{size_kb} KB；每次点击运行均自动读取磁盘最新内容）"
            )
            self._append_log(log_msg, target_tab="main")
            self.stage_var.set(f"已刷新待整理文档状态：{p.name}（最后修改 {mtime_str}）")
        else:
            latest_m = max(f.stat().st_mtime for f in files)
            mtime_str = datetime.fromtimestamp(latest_m).strftime("%Y-%m-%d %H:%M:%S")
            preview_names = "、".join(f.name for f in files[:3]) + (f" 等 {len(files)} 份" if len(files) > 3 else "")
            log_msg = f"🔄 已刷新待整理批量列表：共检测到 {len(files)} 份 .docx 文档（{preview_names} | 最近修改：{mtime_str}）"
            self._append_log(log_msg, target_tab="main")
            self.stage_var.set(f"已载入 {len(files)} 份待整理文档（最近修改 {mtime_str}）")

    def _browse_sc1_master_file(self):
        p = filedialog.askopenfilename(
            title="选择最新中英底稿 Word 文档 (.docx)",
            filetypes=[("Word 文档", "*.docx")],
        )
        if p:
            self._consume_tab_autoclear("main")
            self.sc1_master_path_var.set(p)
            self.sc1_sync_master_var.set(True)
            self._save_settings()
            self._append_log(f"📥 已选择【最新中英底稿文件】：{p}", target_tab="main")

    def _browse_sc1_master_dir(self):
        d = filedialog.askdirectory(title="选择包含最新中英底稿的文件夹")
        if d:
            self._consume_tab_autoclear("main")
            self.sc1_master_path_var.set(d)
            self.sc1_sync_master_var.set(True)
            self._save_settings()
            self._append_log(f"📥 已选择【最新中英底稿文件夹】：{d}", target_tab="main")

    def _on_drop_sc1_master_path(self, paths: list[Path]):
        for raw_p in paths:
            try:
                rp = raw_p.resolve()
            except Exception:
                continue
            if rp.is_dir() or (rp.is_file() and rp.suffix.lower() == ".docx" and not rp.name.startswith("~$")):
                self._consume_tab_autoclear("main")
                self.sc1_master_path_var.set(str(rp))
                self.sc1_sync_master_var.set(True)
                self._save_settings()
                kind = "文件夹" if rp.is_dir() else "文件"
                self._append_log(f"📥 已拖入【最新中英底稿{kind}】：{rp}", target_tab="main")
                self.stage_var.set(f"📥 已设定最新中英底稿：{rp.name}")
                return
        messagebox.showinfo("拖拽提示", "【核对最新中英底稿】请拖入最新中英底稿 .docx 文件或所在文件夹。")

    def _on_sc1_keyword_typed(self, _event=None):
        if self.sc1_keyword_var.get().strip():
            self.sc1_naming_mode_var.set("scattered")
        self._save_settings()

    def _on_sc1_custom_name_typed(self, _event=None):
        if self.doc_name_var.get().strip():
            self.sc1_naming_mode_var.set("keep")
        self._save_settings()

    def _browse_sc1_dedup_dir(self):
        d = filedialog.askdirectory(title="选择「未入库改点包」文件夹")
        if d:
            self.sc1_dedup_dir_var.set(d)
            self.sc1_enable_dedup_var.set(True)
            self._save_settings()

    def _on_drop_sc1_dedup_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target_dir = p if p.is_dir() else p.parent
        if target_dir.is_dir():
            self.sc1_dedup_dir_var.set(str(target_dir))
            self.sc1_enable_dedup_var.set(True)
            self._save_settings()
            self._append_log(f"📥 已设定【未入库改点包目录】：{target_dir}", target_tab="main")

    def _on_drop_input_docx(self, paths: list[Path]):
        self._consume_tab_autoclear("main")
        if len(paths) == 1 and paths[0].resolve().is_dir():
            d_resolved = paths[0].resolve()
            docxs = resolve_sc1_input_docx_list(d_resolved) if callable(resolve_sc1_input_docx_list) else self._extract_docx_from_paths([d_resolved])
            if not docxs:
                messagebox.showinfo("拖拽提示", f"文件夹中未找到待整理的 .docx 文档：\n{d_resolved}")
                return
            self.input_docx_var.set(str(d_resolved))
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(str(d_resolved.parent / f"{d_resolved.name}_整理输出"))
            self._save_settings()
            self._append_log(
                f"📥 已拖入【待整理文件夹】：{d_resolved}（共识别到 {len(docxs)} 份 .docx 文档）",
                target_tab="main",
            )
            self.stage_var.set(f"📥 已载入待整理文件夹：{d_resolved.name}（共 {len(docxs)} 份文档）")
            return

        docxs = self._extract_docx_from_paths(paths)
        if not docxs:
            messagebox.showinfo("拖拽提示", "【待整理文档/目录】请拖入 .docx 文档或包含多个 .docx 的文件夹。")
            return
        if len(docxs) == 1:
            picked = docxs[0]
            self.input_docx_var.set(str(picked))
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(str(picked.parent))
            self._save_settings()
            self._append_log(f"📥 已拖入【待整理文档】：{picked}", target_tab="main")
            self.stage_var.set(f"📥 已载入待整理文档：{picked.name}")
        else:
            joined = " ; ".join(str(p) for p in docxs)
            self.input_docx_var.set(joined)
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(str(docxs[0].parent / "零散改点整理输出"))
            self._save_settings()
            self._append_log(
                f"📥 已批量拖入 {len(docxs)} 份【待整理文档】：{docxs[0].name} 等",
                target_tab="main",
            )
            self.stage_var.set(f"📥 已批量载入 {len(docxs)} 份待整理文档")

    def _on_drop_library_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target_dir = p if p.is_dir() else p.parent
        if not target_dir.is_dir():
            return
        self._consume_tab_autoclear("main")
        self.library_dir_var.set(str(target_dir))
        self._save_settings()
        self._append_log(f"📥 已拖入【对应语种总库目录】：{target_dir}", target_tab="main")
        self.stage_var.set(f"📥 已载入总库目录：{target_dir.name}")
        self._warm_library_index_async(str(target_dir), target_tab="main")

    def _on_drop_output_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target_dir = p if p.is_dir() else p.parent
        if not target_dir.is_dir():
            return
        self._consume_tab_autoclear("main")
        self.output_dir_var.set(str(target_dir))
        self._save_settings()
        self._append_log(f"📥 已拖入【输出保存目录】：{target_dir}", target_tab="main")
        self.stage_var.set(f"📥 已设定输出目录：{target_dir.name}")

    def _handle_tab1_drop(self, paths: list[Path]):
        self._consume_tab_autoclear("main")
        docx_files: list[Path] = []
        dirs: list[Path] = []
        for p in paths:
            try:
                rp = p.resolve()
                if rp.is_dir():
                    dirs.append(rp)
                elif rp.is_file() and rp.suffix.lower() == ".docx" and not rp.name.startswith("~$"):
                    docx_files.append(rp)
            except Exception:
                continue

        applied = []
        pending_inp_docs: list[Path] = []
        for df in docx_files:
            if any(tok in df.name for tok in ("最新中英", "标you")) and (
                self.input_docx_var.get().strip() or len(docx_files) >= 2
            ):
                self.sc1_master_path_var.set(str(df))
                self.sc1_sync_master_var.set(True)
                applied.append(f"最新中英底稿={df.name}")
                self._append_log(f"📥 已识别并载入【最新中英底稿】：{df}", target_tab="main")
            else:
                pending_inp_docs.append(df)

        if len(pending_inp_docs) == 1:
            df = pending_inp_docs[0]
            self.input_docx_var.set(str(df))
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(str(df.parent))
            applied.append(f"待整理文档={df.name}")
            self._append_log(f"📥 已载入【待整理文档】：{df}", target_tab="main")
        elif len(pending_inp_docs) > 1:
            self.input_docx_var.set(" ; ".join(str(x) for x in pending_inp_docs))
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(str(pending_inp_docs[0].parent / "零散改点整理输出"))
            applied.append(f"待整理文档={len(pending_inp_docs)}份")
            self._append_log(
                f"📥 已批量载入 {len(pending_inp_docs)} 份【待整理文档】：{pending_inp_docs[0].name} 等",
                target_tab="main",
            )

        def _looks_like_library_dir(dir_p: Path) -> bool:
            return any(tok in dir_p.name for tok in ['神话', '总库', '七卷', '1-1-1', '中英底稿', '神话库', '定稿', '定稿库', '系列'])

        if len(dirs) == 1:
            d = dirs[0]
            if "未入库" in d.name:
                self.sc1_dedup_dir_var.set(str(d))
                self.sc1_enable_dedup_var.set(True)
                applied.append(f"未入库改点包={d.name}")
                self._append_log(f"📥 已识别并载入【未入库改点包目录】：{d}", target_tab="main")
            elif any(tok in d.name for tok in ("最新中英", "中英底稿", "标you")):
                self.sc1_master_path_var.set(str(d))
                self.sc1_sync_master_var.set(True)
                applied.append(f"最新中英底稿目录={d.name}")
                self._append_log(f"📥 已识别并载入【最新中英底稿目录】：{d}", target_tab="main")
            elif any(tok in d.name.lower() for tok in ("输出", "output")):
                self.output_dir_var.set(str(d))
                applied.append(f"输出目录={d.name}")
                self._append_log(f"📥 已填入【输出保存目录】：{d}", target_tab="main")
            elif _looks_like_library_dir(d):
                self.library_dir_var.set(str(d))
                applied.append(f"总库目录={d.name}")
                self._append_log(f"📥 已载入【对应语种总库目录】：{d}", target_tab="main")
                self._warm_library_index_async(str(d), target_tab="main")
            elif not self.input_docx_var.get().strip() or any(tok in d.name for tok in ("待整理", "改点", "选段")):
                cnt_d = len(resolve_sc1_input_docx_list(d)) if callable(resolve_sc1_input_docx_list) else len(self._extract_docx_from_paths([d]))
                self.input_docx_var.set(str(d))
                if not self.output_dir_var.get().strip():
                    self.output_dir_var.set(str(d.parent / f"{d.name}_整理输出"))
                applied.append(f"待整理文件夹={d.name}({cnt_d}份)")
                self._append_log(f"📥 已载入【待整理文件夹】：{d}（共 {cnt_d} 份 .docx 文档）", target_tab="main")
            else:
                self.library_dir_var.set(str(d))
                applied.append(f"总库目录={d.name}")
                self._append_log(f"📥 已载入【对应语种总库目录】：{d}", target_tab="main")
                self._warm_library_index_async(str(d), target_tab="main")
        elif len(dirs) >= 2:
            lib_assigned = bool(self.library_dir_var.get().strip())
            inp_assigned = bool(self.input_docx_var.get().strip())
            for d in dirs:
                if "未入库" in d.name:
                    self.sc1_dedup_dir_var.set(str(d))
                    self.sc1_enable_dedup_var.set(True)
                    applied.append(f"未入库改点包={d.name}")
                    continue
                if any(tok in d.name for tok in ("最新中英", "中英底稿", "标you")):
                    self.sc1_master_path_var.set(str(d))
                    self.sc1_sync_master_var.set(True)
                    applied.append(f"最新中英底稿目录={d.name}")
                    continue
                if _looks_like_library_dir(d) or (inp_assigned and not lib_assigned):
                    self.library_dir_var.set(str(d))
                    lib_assigned = True
                    applied.append(f"总库目录={d.name}")
                    self._append_log(f"📥 已载入【对应语种总库目录】：{d}", target_tab="main")
                    self._warm_library_index_async(str(d), target_tab="main")
                elif not inp_assigned:
                    cnt_d = len(resolve_sc1_input_docx_list(d)) if callable(resolve_sc1_input_docx_list) else len(self._extract_docx_from_paths([d]))
                    self.input_docx_var.set(str(d))
                    inp_assigned = True
                    applied.append(f"待整理文件夹={d.name}({cnt_d}份)")
                    self._append_log(f"📥 已载入【待整理文件夹】：{d}（共 {cnt_d} 份 .docx 文档）", target_tab="main")
                elif not lib_assigned:
                    self.library_dir_var.set(str(d))
                    lib_assigned = True
                    applied.append(f"总库目录={d.name}")
                    self._append_log(f"📥 已载入【对应语种总库目录】：{d}", target_tab="main")
                    self._warm_library_index_async(str(d), target_tab="main")
                else:
                    self.output_dir_var.set(str(d))
                    applied.append(f"输出目录={d.name}")
                    self._append_log(f"📥 已填入【输出保存目录】：{d}", target_tab="main")

        if not applied:
            messagebox.showinfo("拖拽提示", "请拖入 .docx 文档或文件夹。")
            return

        self._save_settings()
        self.stage_var.set("📥 拖拽载入成功：" + "  |  ".join(applied))

    _on_drop_tab1_general = _handle_tab1_drop

    # ---- Tab 2 (Full-Article) Methods & Drop Handlers ----

    def _on_fa_lang_selected(self, _event=None):
        code = self._get_fa_lang_code()
        if code and code != "AUTO":
            self._record_recent_lang_and_refresh(code, save=True)
        else:
            self._save_settings()

    def _apply_fa_mode_ui(self):
        use_titles = bool(self.fa_use_titles_var.get())
        if use_titles:
            self.btn_fa_import_titles.configure(state=tk.NORMAL)
            self.btn_fa_clear_titles.configure(state=tk.NORMAL)
            self.fa_titles_text.configure(state=tk.NORMAL, bg="#ffffff", fg="#0f172a")
            self._fa_update_title_count()
            if not self.is_running:
                self.fa_stage_var.set("状态：就绪（粘贴或导入篇目标题并设定目录后点击开始）")
        else:
            self.btn_fa_import_titles.configure(state=tk.DISABLED)
            self.btn_fa_clear_titles.configure(state=tk.DISABLED)
            self.fa_titles_text.configure(state=tk.DISABLED, bg="#f1f5f9", fg="#64748b")
            self.fa_title_count_var.set(
                "当前为【现成双文件夹直连对比模式】：无需输入标题，点击开始即按顺序逐篇对比并以中英底稿命名"
            )
            if not self.is_running:
                self.fa_stage_var.set(
                    "状态：现成双文件夹直连对比模式（无需输入标题，点击开始即按顺序逐篇对比并以中英底稿命名）"
                )

    def _on_fa_mode_toggled(self):
        self._apply_fa_mode_ui()
        self._save_settings()

    def _refresh_master_index_manual(self):
        raw = self.fa_master_dir_var.get().strip()
        if not raw:
            messagebox.showinfo("提示", "请先选择【最新中英底稿目录】，再点击「刷新底稿」。")
            return
        try:
            rp = Path(raw).resolve()
        except Exception:
            messagebox.showwarning("提示", "【最新中英底稿目录】路径格式无效。")
            return
        if not rp.is_dir():
            messagebox.showwarning("提示", "请先选择真实存在的【最新中英底稿目录】。")
            return

        self._save_settings()
        norm_key = f"master::{os.path.normcase(str(rp))}"
        with self._indexing_lock:
            if norm_key in self._indexing_inflight:
                self._log("⏳ 中英底稿目录正在后台刷新中，请稍候...", target_tab="fa")
                return
            self._indexing_inflight.add(norm_key)

        self.root.after(0, self._sync_indexing_badge_ui)

        self._log(f"🔄 正在强制重新扫描并刷新最新中英底稿索引：{rp} ...", target_tab="fa")

        def _bg():
            t0 = time.perf_counter()
            try:
                if callable(refresh_master_index):
                    info = _call_compatible(
                        refresh_master_index,
                        str(rp),
                        log_fn=lambda m: self._log(m, target_tab="fa"),
                        force_rebuild=True,
                    )
                    elapsed_sec = float(
                        info.get("elapsed_sec", time.perf_counter() - t0) if isinstance(info, dict) else (time.perf_counter() - t0)
                    )
                    total_files = info.get("total_files", 0) if isinstance(info, dict) else 0
                    total_arts = info.get("total_articles", info.get("article_count", 0)) if isinstance(info, dict) else 0
                    extra = f"，解析篇目 {total_arts} 篇" if total_arts else ""
                    self._log(
                        f"✅ 最新中英底稿索引已强制刷新：共扫描 {total_files} 份底稿文件{extra}（耗时 {elapsed_sec:.1f}s）",
                        target_tab="fa",
                    )
                else:
                    docxs = [x for x in rp.rglob("*.docx") if not x.name.startswith("~$")]
                    for dx in docxs:
                        dx.stat()
                    elapsed_sec = time.perf_counter() - t0
                    self._log(
                        f"✅ 最新中英底稿目录已刷新校验：共发现 {len(docxs)} 份底稿文档（耗时 {elapsed_sec:.1f}s，每次运行均实时校验磁盘最新内容）",
                        target_tab="fa",
                    )
            except Exception as ex:
                self._log(f"⚠️ 刷新中英底稿索引出错：{_format_exception_concise(ex)}", target_tab="fa")
            finally:
                with self._indexing_lock:
                    self._indexing_inflight.discard(norm_key)
                try:
                    self.root.after(0, self._sync_indexing_badge_ui)
                except Exception:
                    pass

        threading.Thread(target=_bg, daemon=True).start()

    def _fa_get_titles_list(self) -> list[str]:
        raw = self.fa_titles_text.get("1.0", tk.END)
        return _fallback_parse_titles_multiline(raw)

    def _fa_update_title_count(self):
        if not self.fa_use_titles_var.get():
            self.fa_title_count_var.set(
                "当前为【现成双文件夹直连对比模式】：无需输入标题，点击开始即按顺序逐篇对比并以中英底稿命名"
            )
            return
        titles = self._fa_get_titles_list()
        self.fa_title_count_var.set(f"当前共输入 {len(titles)} 个待提取篇目标题")

    def _fa_append_titles(self, new_titles: list[str], source_label: str = ""):
        if not new_titles:
            messagebox.showinfo("提示", "未在所选文件中识别到非空标题行。")
            return
        self._consume_tab_autoclear("fa")
        if not self.fa_use_titles_var.get():
            self.fa_use_titles_var.set(True)
            self._apply_fa_mode_ui()
        existing = self._fa_get_titles_list()
        seen = set(existing)
        merged = list(existing)
        added = 0
        for t in new_titles:
            if t not in seen:
                seen.add(t)
                merged.append(t)
                added += 1
        self.fa_titles_text.configure(state=tk.NORMAL)
        self.fa_titles_text.delete("1.0", tk.END)
        self.fa_titles_text.insert("1.0", "\n".join(merged) + "\n")
        self._fa_update_title_count()
        if source_label:
            self._append_log(f"📥 已从《{source_label}》导入 {added} 个篇目标题（当前共 {len(merged)} 个）。", target_tab="fa")
            self.fa_stage_var.set(f"📥 已导入标题清单：共 {len(merged)} 个篇目")

    def _fa_import_titles_file(self):
        p = filedialog.askopenfilename(
            title="选择包含待对比篇目标题的 .docx 或 .txt 文档",
            filetypes=[("标题清单文档", "*.docx *.txt"), ("Word 文档", "*.docx"), ("文本文档", "*.txt")],
        )
        if not p:
            return
        try:
            titles = _fallback_parse_titles_file(p)
            self._fa_append_titles(titles, source_label=Path(p).name)
            if not self.fa_output_dir_var.get().strip():
                self.fa_output_dir_var.set(str(Path(p).resolve().parent))
                self._save_settings()
        except Exception as ex:
            messagebox.showerror("导入失败", _format_exception_concise(ex))

    def _fa_clear_titles(self):
        if not self.fa_use_titles_var.get():
            return
        self.fa_titles_text.delete("1.0", tk.END)
        self._fa_update_title_count()

    def _fa_browse_master_dir(self):
        d = filedialog.askdirectory(title="选择最新中英底稿目录（支持单篇或合集大文档目录）")
        if d:
            self._consume_tab_autoclear("fa")
            self.fa_master_dir_var.set(d)
            self._save_settings()

    def _fa_browse_library_dir(self):
        d = filedialog.askdirectory(title="选择外文三语总库目录")
        if d:
            self._consume_tab_autoclear("fa")
            self.fa_library_dir_var.set(d)
            self._save_settings()
            self._warm_library_index_async(d, target_tab="fa")

    def _fa_browse_output_dir(self):
        d = filedialog.askdirectory(title="选择全篇对比输出保存目录")
        if d:
            self._consume_tab_autoclear("fa")
            self.fa_output_dir_var.set(d)
            self._save_settings()

    def _fa_open_output_dir(self):
        d = self.fa_output_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择真实存在的输出保存目录。")

    def _fa_browse_dedup_dir(self):
        d = filedialog.askdirectory(title="选择「未入库改点包」文件夹")
        if d:
            self.fa_dedup_dir_var.set(d)
            self.fa_enable_dedup_var.set(True)
            self._save_settings()

    def _on_drop_fa_titles_file(self, paths: list[Path]):
        picked_files = [
            p.resolve()
            for p in paths
            if p.exists() and p.is_file() and p.suffix.lower() in (".docx", ".txt") and not p.name.startswith("~$")
        ]
        if not picked_files:
            messagebox.showinfo("拖拽提示", "标题输入框请拖入包含篇目标题的 .docx 或 .txt 文件。")
            return
        all_t: list[str] = []
        for pf in picked_files:
            all_t.extend(_fallback_parse_titles_file(pf))
        self._fa_append_titles(all_t, source_label=picked_files[0].name)

    def _on_drop_fa_master_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("fa")
            self.fa_master_dir_var.set(str(target))
            self._save_settings()
            self._append_log(f"📥 已设定【最新中英底稿目录】：{target}", target_tab="fa")

    def _on_drop_fa_library_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("fa")
            self.fa_library_dir_var.set(str(target))
            self._save_settings()
            self._append_log(f"📥 已设定【外文三语总库目录】：{target}", target_tab="fa")
            self._warm_library_index_async(str(target), target_tab="fa")

    def _on_drop_fa_output_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("fa")
            self.fa_output_dir_var.set(str(target))
            self._save_settings()
            self._append_log(f"📥 已设定【输出保存目录】：{target}", target_tab="fa")

    def _on_drop_fa_dedup_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("fa")
            self.fa_dedup_dir_var.set(str(target))
            self.fa_enable_dedup_var.set(True)
            self._save_settings()
            self._append_log(f"📥 已设定【未入库改点包目录】：{target}", target_tab="fa")

    def _handle_tab2_drop(self, paths: list[Path]):
        self._consume_tab_autoclear("fa")
        title_files: list[Path] = []
        dirs: list[Path] = []
        for p in paths:
            try:
                rp = p.resolve()
                if rp.is_dir():
                    dirs.append(rp)
                elif rp.is_file() and rp.suffix.lower() in (".docx", ".txt") and not rp.name.startswith("~$"):
                    title_files.append(rp)
            except Exception:
                continue

        if title_files:
            merged_t: list[str] = []
            for tf in title_files:
                merged_t.extend(_fallback_parse_titles_file(tf))
            self._fa_append_titles(merged_t, source_label=title_files[0].name)
            if not self.fa_output_dir_var.get().strip():
                self.fa_output_dir_var.set(str(title_files[0].parent))

        for d in dirs:
            dname = d.name
            if "未入库" in dname:
                self.fa_dedup_dir_var.set(str(d))
                self.fa_enable_dedup_var.set(True)
                self._append_log(f"📥 已识别并填入【未入库改点包目录】：{d}", target_tab="fa")
            elif detect_lang_code_from_hint(dname, self.languages) and (
                self.fa_master_dir_var.get().strip() or "中英" not in dname or len(dname) >= 2
            ) and not any(tok in dname for tok in ("标you", "底稿", "中文", "中英底稿")):
                self.fa_library_dir_var.set(str(d))
                self._append_log(f"📥 已识别并填入【外文三语总库目录】：{d}", target_tab="fa")
                self._warm_library_index_async(str(d), target_tab="fa")
            elif not self.fa_master_dir_var.get().strip() or any(tok in dname for tok in ("标you", "底稿", "出书")):
                self.fa_master_dir_var.set(str(d))
                self._append_log(f"📥 已填入【最新中英底稿目录】：{d}", target_tab="fa")
            elif not self.fa_library_dir_var.get().strip():
                self.fa_library_dir_var.set(str(d))
                self._append_log(f"📥 已填入【外文三语总库目录】：{d}", target_tab="fa")
                self._warm_library_index_async(str(d), target_tab="fa")
            else:
                self.fa_output_dir_var.set(str(d))
                self._append_log(f"📥 已填入【输出保存目录】：{d}", target_tab="fa")

        self._save_settings()

    def _sync_fa_split_chk_state(self):
        chk = getattr(self, "chk_fa_split_up_rv", None)
        if chk is not None:
            chk.configure(state=(tk.NORMAL if self.fa_keep_changed_only_var.get() else tk.DISABLED))

    def _on_fa_out_paras_toggled(self):
        self._sync_fa_split_chk_state()
        self._save_settings()

    def _on_run_full_article(self):
        self._save_settings()
        keep_all_paras = bool(self.fa_keep_all_paras_var.get())
        keep_changed_only = bool(self.fa_keep_changed_only_var.get())
        if not keep_all_paras and not keep_changed_only:
            messagebox.showwarning("提示", "请至少勾选一项「输出段落」选项：\n• 保留所有的段落（完整留底版）\n• 只保留有改点的段落（给译者版）")
            return
        use_titles = bool(self.fa_use_titles_var.get())
        titles = self._fa_get_titles_list() if use_titles else []
        if use_titles and not titles:
            messagebox.showwarning("提示", "请先输入或导入至少 1 个待提取对比的篇目标题（或取消勾选切换为双文件夹直连对比模式）。")
            return
        master_dir = self.fa_master_dir_var.get().strip()
        foreign_lib = self.fa_library_dir_var.get().strip()
        out_dir = self.fa_output_dir_var.get().strip()
        if not master_dir or not foreign_lib or not out_dir:
            messagebox.showwarning("提示", "请完整指定【最新中英底稿目录】、【外文三语总库目录】和【输出保存目录】。")
            return
        if not Path(master_dir).is_dir() or not Path(foreign_lib).is_dir():
            messagebox.showwarning("提示", "请确保【最新中英底稿目录】与【外文三语总库目录】均为真实存在的文件夹。")
            return

        dedup_dir = self.fa_dedup_dir_var.get().strip() if self.fa_enable_dedup_var.get() else ""
        if self.fa_enable_dedup_var.get() and (not dedup_dir or not Path(dedup_dir).is_dir()):
            messagebox.showwarning("提示", "已勾选关联「未入库改点包」查重，请选择有效的未入库改点包文件夹（或取消勾选）。")
            return

        if not callable(run_full_article_pipeline) or (use_titles and not callable(resolve_full_articles)):
            messagebox.showerror("组件未就绪", "未找到 full_article_processor 模块，请确认程序文件完整。")
            return
        if not use_titles and not callable(resolve_direct_folder_articles):
            messagebox.showerror("组件未就绪", "未找到 full_article_processor.resolve_direct_folder_articles，请确认已合并 v1.8.0 引擎模块。")
            return

        self._sync_fa_hl_mode_vars()
        highlight_mode = self.fa_highlight_mode_var.get() or "all_three"
        highlight_colors = highlight_mode != "revisions_only"
        hl_label = (
            "英外标色 + 中文改点下划线"
            if highlight_mode == "all_three"
            else ("仅英外标色（中文不标下划线）" if highlight_mode == "en_foreign" else "仅输出对比修订")
        )
        yellow_gap_words = self._get_yellow_gap_words()
        want_ai = bool(self.fa_enable_ai_var.get())
        keys = self._get_all_keys_list()
        effective_ai = bool(want_ai and keys and highlight_colors)
        model = self._get_model_id()
        api_mode = self._get_api_mode_code()
        rot_mode = self._get_rotation_mode_code()
        lang_code = self._get_fa_lang_code()
        if lang_code and lang_code != "AUTO":
            self._record_recent_lang_and_refresh(lang_code, save=True)
        dt_str = self.fa_date_var.get().strip()
        balance_cols = bool(self.fa_balance_cols_var.get())
        split_up_rv = bool(self.fa_split_up_rv_var.get())
        exclude_blue = bool(self.fa_exclude_blue_var.get())
        pool = get_shared_key_pool(keys, rotation_mode=rot_mode) if effective_ai else ""

        init_stage = (
            f"正在扫描中英底稿库并解析 {len(titles)} 个篇目标题..."
            if use_titles
            else "正在按现成双文件夹直连模式扫描并配对全部篇目..."
        )
        self._set_running(True, final_stage=init_stage, tab_key="fa")
        self._log("=" * 64, target_tab="fa")
        if not highlight_colors:
            mode_desc = f"{hl_label}（不标黄/青高亮，免调 AI）"
        elif effective_ai:
            mode_desc = f"{hl_label} | AI 辅助（{model} | {len(keys)} 个 Key | 黄标连片 ≤{yellow_gap_words}词）"
        else:
            mode_desc = f"{hl_label} | 本地位置估算模式（免 API Key | 黄标连片 ≤{yellow_gap_words}词）"
        if exclude_blue:
            mode_desc += " | 排除英文蓝字算词"
        out_scope_desc = (
            "保留所有段落 + 只保留改点段落"
            if (keep_all_paras and keep_changed_only)
            else ("保留所有的段落" if keep_all_paras else "只保留有改点的段落")
        )
        src_desc = f"按标题提取 {len(titles)} 篇" if use_titles else "现成双文件夹直连对比"
        self._log(
            f"⚡ 启动【全篇改点整理】 | {src_desc} | 输出：{out_scope_desc} | {mode_desc} | 语种：{lang_code}",
            target_tab="fa",
        )
        if highlight_colors and want_ai and not keys:
            self._log("ℹ️ 未填写 API Key，本次自动使用「本地位置估算模式」完成分级与标色", target_tab="fa")

        def worker():
            try:
                if use_titles:
                    self._progress(5.0, f"正在中英底稿目录中检索 {len(titles)} 个篇目标题...")
                    res_lookup = _call_compatible(
                        resolve_full_articles,
                        titles=titles,
                        cn_en_master_dir=master_dir,
                        foreign_lib_dir=foreign_lib,
                        log_fn=lambda m: self._log(m, target_tab="fa"),
                    )
                else:
                    self._progress(5.0, "正在按顺序配对「最新中英底稿包」与「外文三语文件包」...")
                    res_lookup = _call_compatible(
                        resolve_direct_folder_articles,
                        cn_en_master_dir=master_dir,
                        foreign_lib_dir=foreign_lib,
                        log_fn=lambda m: self._log(m, target_tab="fa"),
                    )
                resolved_list = list(res_lookup.get("resolved") or res_lookup.get("articles") or [])
                ambiguous_list = list(res_lookup.get("ambiguous") or [])
                unmatched_list = list(res_lookup.get("unmatched") or [])

                if unmatched_list:
                    self._log(
                        f"⚠️ 以下 {len(unmatched_list)} 项未匹配到对应篇目：{', '.join(str(x) for x in unmatched_list)}",
                        target_tab="fa",
                    )

                chosen_amb: list[dict] = []
                if ambiguous_list:
                    self._log(
                        f"🔎 检测到 {len(ambiguous_list)} 个同名多篇标题，正在等待弹窗确认具体卷/分部...",
                        target_tab="fa",
                    )
                    holder: dict = {"selected": [], "cancelled": True}
                    ev = threading.Event()
                    self.log_queue.put(("fa_disambiguate", (ambiguous_list, len(resolved_list), holder, ev)))
                    ev.wait()
                    if holder.get("cancelled"):
                        msg = "已取消多篇同名标题选择，任务中止。"
                        self._log(f"ℹ️ {msg}", target_tab="fa")
                        self.log_queue.put(("done", (False, msg, "fa")))
                        return
                    chosen_amb = list(holder.get("selected") or [])
                    self._log(f"✅ 已确认选择 {len(chosen_amb)} 篇同名候选篇目。", target_tab="fa")

                selected_articles = resolved_list + chosen_amb
                if not selected_articles:
                    unm_hint = f"（未命中：{', '.join(str(x) for x in unmatched_list)}）" if unmatched_list else ""
                    msg = f"未找到可对比的篇目{unm_hint}"
                    self._log(f"❌ {msg}", target_tab="fa")
                    self.log_queue.put(("done", (False, msg, "fa")))
                    self.log_queue.put(("popup_error", ("未匹配到篇目", msg)))
                    return

                pipe_res = _call_compatible(
                    run_full_article_pipeline,
                    selected_articles=selected_articles,
                    foreign_lib_dir=foreign_lib,
                    output_dir=out_dir,
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    lang=lang_code,
                    enable_ai=effective_ai,
                    balance_columns=balance_cols,
                    dedup_pkg_dir=dedup_dir,
                    date_str=dt_str,
                    use_title_list=use_titles,
                    highlight_colors=highlight_colors,
                    highlight_mode=highlight_mode,
                    yellow_gap_words=yellow_gap_words,
                    split_up_rv=split_up_rv,
                    exclude_blue_font=exclude_blue,
                    export_full_paragraphs=keep_all_paras,
                    export_changed_only=keep_changed_only,
                    log_fn=lambda m: self._log(m, target_tab="fa"),
                    progress_fn=self._progress,
                )
                saved_files = list(pipe_res.get("saved_files") or [])
                dup_reports = list(pipe_res.get("duplicate_reports") or [])
                unchanged_articles = list(pipe_res.get("unchanged_articles") or [])
                unchanged_report = str(
                    pipe_res.get("unchanged_report") or pipe_res.get("unchanged_report_path") or ""
                )
                if not unchanged_report:
                    for sf in saved_files:
                        if "无改点篇目汇总报告" in str(sf):
                            unchanged_report = str(sf)
                            break

                det_lang = pipe_res.get("lang_code") or lang_code
                if det_lang and str(det_lang).upper() not in ("AUTO", "XX"):
                    self.log_queue.put(("record_recent_lang", str(det_lang)))
                det_disp = find_lang_display_name(det_lang, self.languages)

                files_str = "\n".join(saved_files)
                extra_lines: list[str] = []
                if unchanged_articles or unchanged_report:
                    unch_cnt = len(unchanged_articles)
                    rep_note = f"\n   汇总报告：{unchanged_report}" if unchanged_report else ""
                    unch_msg = f"ℹ️ 英文对比无改点篇目：共 {unch_cnt} 篇（已自动跳过单篇导出并归入汇总报告）{rep_note}"
                    self._log(unch_msg, target_tab="fa")
                    extra_lines.append(unch_msg)

                report_alerts, fa_stage_flags = self._format_unmatched_and_neighbor_alerts(pipe_res)
                for alert_ln in report_alerts:
                    self._log(alert_ln, target_tab="fa")
                    extra_lines.append(alert_ln)

                if dup_reports:
                    extra_lines.append(f"🔍 已同步输出未入库查重明细报告：{len(dup_reports)} 份")
                if unmatched_list:
                    extra_lines.append(f"⚠️ 未命中标题项（{len(unmatched_list)} 个）：{', '.join(str(x) for x in unmatched_list)}")
                extra_txt = ("\n\n" + "\n".join(extra_lines)) if extra_lines else ""

                unch_tag = f"（含无改点 {len(unchanged_articles)} 篇）" if unchanged_articles else ""
                fa_flag_suffix = f"（{'，'.join(fa_stage_flags)}）" if fa_stage_flags else ""
                self._log(
                    f"🎉 全篇改点整理完成！（{det_disp}）共处理 {len(selected_articles)} 篇{unch_tag}，导出 {len(saved_files)} 份文档{fa_flag_suffix}：\n{files_str}",
                    target_tab="fa",
                )
                self.log_queue.put(
                    (
                        "done",
                        (
                            True,
                            f"全篇对比完成！共处理 {len(selected_articles)} 篇{unch_tag}，输出 {len(saved_files)} 份文档{fa_flag_suffix}",
                            "fa",
                        ),
                    )
                )
                self.log_queue.put(
                    (
                        "popup_info",
                        (
                            "全篇改点整理完成",
                            f"语种：{det_disp}  |  完成篇数：{len(selected_articles)} 篇{unch_tag}\n"
                            f"共输出 {len(saved_files)} 份文档：\n\n{files_str}{extra_txt}",
                        ),
                    )
                )
            except Exception as ex:
                err_msg = _format_exception_concise(ex, keys=keys)
                self._log(f"❌ 全篇改点整理出错：{err_msg}", target_tab="fa")
                self.log_queue.put(("done", (False, f"全篇对比出错：{err_msg}", "fa")))
                self.log_queue.put(("popup_error", ("全篇改点整理出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()


    # ---- Shared Report Alert Formatter + Tab Recolor (同步标记目标语颜色) Methods ----

    @staticmethod
    def _format_unmatched_and_neighbor_alerts(res: dict) -> tuple[list[str], list[str]]:
        """Build prominent log/popup lines and compact stage flags for unmatched rows, neighbor warnings, and excluded blue words."""
        alert_lines: list[str] = []
        stage_flags: list[str] = []
        if not isinstance(res, dict):
            return alert_lines, stage_flags

        unm_rep = str(res.get("unmatched_report_path") or "").strip()
        unm_cnt = int(res.get("unmatched_count") or res.get("skipped_count") or 0)
        if unm_rep or unm_cnt > 0:
            if unm_rep:
                cnt_lbl = unm_cnt if unm_cnt > 0 else "若干"
                alert_lines.append(
                    f"⚠️ 共有 {cnt_lbl} 个段落未在三语总库找到匹配（已从改点稿剔除），请查看报告：{Path(unm_rep).name}"
                )
            else:
                alert_lines.append(f"⚠️ 共有 {unm_cnt} 个段落未在三语总库找到匹配（已从改点稿剔除）")
            stage_flags.append(f"未匹配剔除 {unm_cnt} 段" if unm_cnt > 0 else "含未匹配段落报告")

        nb_rep = str(res.get("neighbor_report_path") or "").strip()
        raw_nw = res.get("neighbor_warnings")
        nb_cnt = len(raw_nw) if isinstance(raw_nw, (list, tuple)) else int(res.get("neighbor_warning_count") or 0)
        if nb_rep or nb_cnt > 0:
            if nb_rep and nb_cnt > 0:
                alert_lines.append(
                    f"⚠️ 改点前后邻句一致性预警：共发现 {nb_cnt} 处疑似邻句漏句/重句/错位，请核查预警报告：{Path(nb_rep).name}"
                )
            elif nb_rep:
                alert_lines.append(f"⚠️ 改点前后邻句一致性预警：请核查邻句预警报告：{Path(nb_rep).name}")
            else:
                alert_lines.append(f"⚠️ 改点前后邻句一致性预警：共发现 {nb_cnt} 处疑似邻句漏句/重句/错位，请结合运行日志核查")
            stage_flags.append(f"邻句预警 {nb_cnt} 处" if nb_cnt > 0 else "含邻句预警报告")

        excl_blue = int(res.get("excluded_blue_words") or 0)
        if excl_blue > 0:
            alert_lines.append(f"🔵 已按设置排除第 2 列英文蓝色字体（含紧贴标点）共 {excl_blue} words")

        return alert_lines, stage_flags

    def _on_rc_lang_selected(self, _event=None):
        code = self._get_rc_lang_code()
        if code and code != "AUTO":
            self._record_recent_lang_and_refresh(code, save=True)
        else:
            self._save_settings()

    def _rc_refresh_tree(self, status_map: dict[str, str] | None = None):
        if not hasattr(self, "rc_tree") or self.rc_tree is None:
            return
        for item in self.rc_tree.get_children():
            self.rc_tree.delete(item)
        smap = status_map or {}
        for idx, fp in enumerate(self.rc_files):
            p = Path(fp)
            st = smap.get(os.path.normcase(str(p)), "待同步标色")
            self.rc_tree.insert(
                "",
                tk.END,
                iid=str(idx),
                values=(f"#{idx + 1}", p.name, str(p.parent), st),
            )
        self.rc_summary_var.set(
            f"当前待同步列表共 {len(self.rc_files)} 份文档  |  支持拖入已人工调整第 2 列修订或黄/青高亮的 .docx 或文件夹"
        )

    def _rc_ingest_paths(self, paths: list[Path]):
        found = [
            p
            for p in self._extract_docx_from_paths(paths)
            if not p.name.startswith(("总库未找到段落报告", "改点前后邻句核对预警报告", "查重结果"))
        ]
        if found and (self._rc_batch_completed or "recolor" in self._tab_needs_autoclear):
            self._reset_tab_state("recolor")
            self._append_log("🧹 已自动清空上一轮已完成的同步标色记录，载入新一批改点稿。", target_tab="recolor")
        if not found:
            messagebox.showinfo("提示", "所选项目中未找到有效的 .docx 改点稿文档。")
            return
        existing_norm = {os.path.normcase(str(Path(x).resolve())) for x in self.rc_files}
        for rp in found:
            k = os.path.normcase(str(rp))
            if k not in existing_norm:
                existing_norm.add(k)
                self.rc_files.append(str(rp))
        if not self.rc_output_dir_var.get().strip() and self.rc_files:
            first_p = Path(self.rc_files[0]).resolve()
            if len(paths) == 1 and paths[0].exists() and paths[0].resolve().is_dir():
                d_in = paths[0].resolve()
                self.rc_output_dir_var.set(str(d_in.parent / "同步标色输出"))
            else:
                self.rc_output_dir_var.set(str(first_p.parent / "同步标色输出"))
        self._rc_refresh_tree()
        self._append_log(f"📥 已载入待同步标色文档：当前队列共 {len(self.rc_files)} 份。", target_tab="recolor")
        self.rc_stage_var.set(f"📥 已载入 {len(self.rc_files)} 份待同步改点稿")

    def _rc_add_files(self):
        ps = filedialog.askopenfilenames(
            title="选择已人工调整第 2 列修订或黄/青高亮的三语改点 Word 文档（支持多选）",
            filetypes=[("Word 文档", "*.docx")],
        )
        if ps:
            self._rc_ingest_paths([Path(x) for x in ps])

    def _rc_add_folder(self):
        d = filedialog.askdirectory(title="选择包含待同步标色 .docx 改点稿的文件夹")
        if d:
            self._rc_ingest_paths([Path(d)])

    def _rc_remove_selected(self):
        sel = self.rc_tree.selection()
        if not sel:
            return
        for idx in sorted((int(i) for i in sel), reverse=True):
            if 0 <= idx < len(self.rc_files):
                self.rc_files.pop(idx)
        self._rc_refresh_tree()

    def _rc_clear_all(self):
        self.rc_files.clear()
        self._rc_batch_completed = False
        self._tab_needs_autoclear.discard("recolor")
        self._rc_refresh_tree()

    def _rc_browse_out_dir(self):
        d = filedialog.askdirectory(title="选择同步标记目标语颜色输出保存目录")
        if d:
            self._consume_tab_autoclear("recolor")
            self.rc_output_dir_var.set(str(Path(d).resolve()))
            self._save_settings()

    def _rc_open_out_dir(self):
        d = self.rc_output_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择真实存在的输出目录（或执行一次同步标色自动创建目录）。")

    def _rc_open_selected_folder(self, _event=None):
        sel = self.rc_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.rc_files):
            p = Path(self.rc_files[idx])
            if p.parent.exists():
                open_path_in_os(p.parent)

    def _on_drop_rc_out_dir(self, paths: list[Path]):
        if not paths:
            return
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.rc_output_dir_var.set(str(target))
            self._append_log(f"📥 已设定【同步标色输出目录】：{target}", target_tab="recolor")

    def _handle_recolor_drop(self, paths: list[Path]):
        out_dirs = [
            p.resolve()
            for p in paths
            if p.exists() and p.is_dir() and ("输出" in p.name or "output" in p.name.lower()) and not list(p.glob("*.docx"))
        ]
        other_paths = [p for p in paths if p.resolve() not in out_dirs]
        if out_dirs:
            self.rc_output_dir_var.set(str(out_dirs[0]))
            self._append_log(f"📥 已识别并设定【同步标色输出目录】：{out_dirs[0]}", target_tab="recolor")
        if other_paths:
            self._rc_ingest_paths(other_paths)

    def _on_run_recolor_sync(self):
        self._save_settings()
        _ensure_recolor_mod()
        if not self.rc_files:
            messagebox.showwarning("提示", "请先选择或拖入已人工调整好第 2 列修订或黄/青高亮的三语改点 .docx 文档。")
            return
        out_dir = self.rc_output_dir_var.get().strip()
        if not out_dir:
            first_p = Path(self.rc_files[0]).resolve()
            out_dir = str(first_p.parent / "同步标色输出")
            self.rc_output_dir_var.set(out_dir)
        if not callable(run_recolor_sync):
            messagebox.showerror("组件未就绪", "未找到 recolor_sync.run_recolor_sync 模块，请确认程序文件完整。")
            return

        files_snapshot = list(self.rc_files)
        hl_mode = self.rc_highlight_mode_var.get() or "all_three"
        hl_label = "三列同步标色（含中文改点下划线）" if hl_mode == "all_three" else "仅英外标色（中文不标）"
        yellow_gap_words = self._get_yellow_gap_words()
        want_ai = bool(self.rc_enable_ai_var.get())
        keys = self._get_all_keys_list()
        effective_ai = bool(want_ai and keys)
        model = self._get_model_id()
        api_mode = self._get_api_mode_code()
        rot_mode = self._get_rotation_mode_code()
        lang_code = self._get_rc_lang_code()
        if lang_code and lang_code != "AUTO":
            self._record_recent_lang_and_refresh(lang_code, save=True)
        dt_str = self.rc_date_var.get().strip()
        balance_cols = bool(self.rc_balance_cols_var.get())
        dual_outputs = bool(self.rc_dual_outputs_var.get())
        exclude_blue = bool(self.rc_exclude_blue_var.get())
        pool = get_shared_key_pool(keys, rotation_mode=rot_mode) if effective_ai else ""

        ai_desc = (
            f"AI 精准对齐（{model} | {len(keys)} 个 Key | 黄标连片 ≤{yellow_gap_words}词）"
            if effective_ai
            else f"本地位置估算模式（免 API Key | 黄标连片 ≤{yellow_gap_words}词）"
        )
        blue_desc = " | 排除英文蓝字算词" if exclude_blue else ""
        self._set_running(
            True,
            final_stage=f"正在同步标记目标语颜色（共 {len(files_snapshot)} 份文档）...",
            tab_key="recolor",
        )
        self._log("=" * 64, target_tab="recolor")
        self._log(
            f"⚡ 启动【同步标记目标语颜色】 | 文档数：{len(files_snapshot)} | {hl_label} | {ai_desc}{blue_desc} | 语种：{lang_code}",
            target_tab="recolor",
        )
        if want_ai and not keys:
            self._log("ℹ️ 未填写 API Key，本次自动使用「本地位置估算模式」同步第 3 列目标语颜色", target_tab="recolor")

        def worker():
            try:
                res = _call_compatible(
                    run_recolor_sync,
                    input_paths=files_snapshot,
                    output_dir=out_dir,
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    lang=lang_code,
                    enable_ai=effective_ai,
                    highlight_mode=hl_mode,
                    yellow_gap_words=yellow_gap_words,
                    exclude_blue_font=exclude_blue,
                    balance_columns=balance_cols,
                    dual_outputs=dual_outputs,
                    date_str=dt_str,
                    log_fn=lambda m: self._log(m, target_tab="recolor"),
                    progress_fn=self._progress,
                )
                saved_files = list(res.get("saved_files") or [])
                tot_up = int(res.get("total_up_words", res.get("up_words", 0)) or 0)
                tot_rv = int(res.get("total_rv_words", res.get("rv_words", 0)) or 0)
                file_results = list(res.get("file_results") or [])

                det_lang = str(res.get("lang_code") or "").strip()
                if not det_lang and file_results and isinstance(file_results[0], dict):
                    det_lang = str(file_results[0].get("lang_code") or file_results[0].get("lang") or "").strip()
                if det_lang and det_lang.upper() not in ("AUTO", "XX"):
                    self.log_queue.put(("record_recent_lang", det_lang))

                report_alerts, rc_stage_flags = self._format_unmatched_and_neighbor_alerts(res)
                for alert_ln in report_alerts:
                    self._log(alert_ln, target_tab="recolor")

                files_str = "\n".join(saved_files)
                popup_files_str = (
                    "\n".join(saved_files[:14]) + f"\n...（其余 {len(saved_files) - 14} 份文件见输出目录）"
                    if len(saved_files) > 14
                    else files_str
                )
                flag_suffix = f"（{'，'.join(rc_stage_flags)}）" if rc_stage_flags else ""
                summary_line = (
                    f"同步标色完成！共输出 {len(saved_files)} 份文档 ｜ 第 2 列合计：RV {tot_rv} words, UP {tot_up} words{flag_suffix}"
                )
                self._log(f"🎉 {summary_line}\n{files_str}", target_tab="recolor")

                self.log_queue.put(("rc_mark_done", (tot_rv, tot_up)))
                self.log_queue.put(("done", (True, summary_line, "recolor")))
                notes_block = ("\n\n" + "\n".join(report_alerts)) if report_alerts else ""
                self.log_queue.put(
                    (
                        "popup_info",
                        (
                            "同步标记目标语颜色完成",
                            f"已处理输入文档：{len(files_snapshot)} 份\n"
                            f"第 2 列合计字数：RV {tot_rv} words, UP {tot_up} words\n\n"
                            f"共输出 {len(saved_files)} 份文档：\n{popup_files_str}{notes_block}",
                        ),
                    )
                )
            except SystemExit as se:
                msg = f"同步标色中止（退出码 {se.code}）：若目标文档已在 Word 中打开请先关闭后重试。"
                self._log(f"❌ {msg}", target_tab="recolor")
                self.log_queue.put(("done", (False, msg, "recolor")))
                self.log_queue.put(("popup_error", ("同步标色中止", msg)))
            except Exception as ex:
                err_msg = _format_exception_concise(ex, keys=keys)
                self._log(f"❌ 同步标色出错：{err_msg}", target_tab="recolor")
                self.log_queue.put(("done", (False, f"同步标色出错：{err_msg}", "recolor")))
                self.log_queue.put(("popup_error", ("同步标色出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()


    # ---- Tab 3 (Standalone Dedup Checker) Methods & Drop Handlers ----

    def _dd_refresh_tree(self, status_map: dict[str, str] | None = None):
        for item in self.dd_tree.get_children():
            self.dd_tree.delete(item)
        smap = status_map or {}
        for idx, fp in enumerate(self.dd_files):
            p = Path(fp)
            st = smap.get(os.path.normcase(str(p)), "待查重")
            self.dd_tree.insert(
                "",
                tk.END,
                iid=str(idx),
                values=(f"#{idx + 1}", p.name, str(p.parent), st),
            )
        self.dd_summary_var.set(f"当前待查重列表共 {len(self.dd_files)} 份文档  |  支持拖入待查重 .docx 或文件夹")

    def _dd_ingest_paths(self, paths: list[Path]):
        found = [
            p
            for p in self._extract_docx_from_paths(paths)
            if not p.name.startswith("查重结果")
        ]
        if found and (self._dd_batch_completed or "dd" in self._tab_needs_autoclear):
            self._reset_tab_state("dd")
            self._append_log("🧹 已自动清空上一轮已完成查重记录，载入新文档。", target_tab="dd")
        if not found:
            messagebox.showinfo("提示", "所选项目中未找到待查重的有效 .docx 文档。")
            return
        existing_norm = {os.path.normcase(str(Path(x).resolve())) for x in self.dd_files}
        for rp in found:
            k = os.path.normcase(str(rp))
            if k not in existing_norm:
                existing_norm.add(k)
                self.dd_files.append(str(rp))
        if not self.dd_out_dir_var.get().strip() and self.dd_files:
            self.dd_out_dir_var.set(str(Path(self.dd_files[0]).parent))
            self._save_settings()
        self._dd_refresh_tree()
        self._append_log(f"📥 已载入待查重文档：当前队列共 {len(self.dd_files)} 份。", target_tab="dd")

    def _dd_add_files(self):
        ps = filedialog.askopenfilenames(
            title="选择待查重的改点 Word 文档（支持多选）",
            filetypes=[("Word 文档", "*.docx")],
        )
        if ps:
            self._dd_ingest_paths([Path(x) for x in ps])

    def _dd_add_folder(self):
        d = filedialog.askdirectory(title="选择包含待查重 .docx 文档的文件夹")
        if d:
            self._dd_ingest_paths([Path(d)])

    def _dd_remove_selected(self):
        sel = self.dd_tree.selection()
        if not sel:
            return
        for idx in sorted((int(i) for i in sel), reverse=True):
            if 0 <= idx < len(self.dd_files):
                self.dd_files.pop(idx)
        self._dd_refresh_tree()

    def _dd_clear_all(self):
        self.dd_files.clear()
        self._dd_refresh_tree()

    def _dd_browse_pkg_dir(self):
        d = filedialog.askdirectory(title="选择「未入库改点包」文件夹")
        if d:
            self.dd_pkg_dir_var.set(d)
            self._save_settings()

    def _dd_browse_out_dir(self):
        d = filedialog.askdirectory(title="选择查重报告与去重稿输出保存目录")
        if d:
            self.dd_out_dir_var.set(d)
            self._save_settings()

    def _dd_open_out_dir(self):
        d = self.dd_out_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择真实存在的输出目录。")

    def _dd_open_selected_folder(self, _event=None):
        sel = self.dd_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.dd_files):
            p = Path(self.dd_files[idx])
            if p.parent.exists():
                open_path_in_os(p.parent)

    def _on_drop_dd_pkg_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.dd_pkg_dir_var.set(str(target))
            self._save_settings()
            self._append_log(f"📥 已设定【未入库改点包目录】：{target}", target_tab="dd")

    def _on_drop_dd_out_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.dd_out_dir_var.set(str(target))
            self._save_settings()
            self._append_log(f"📥 已设定【查重输出目录】：{target}", target_tab="dd")

    def _handle_tab3_drop(self, paths: list[Path]):
        pkg_dirs = [p.resolve() for p in paths if p.exists() and p.is_dir() and "未入库" in p.name]
        other_paths = [p for p in paths if not (p.exists() and p.is_dir() and "未入库" in p.name)]
        if pkg_dirs:
            self.dd_pkg_dir_var.set(str(pkg_dirs[0]))
            self._save_settings()
            self._append_log(f"📥 已识别并填入【未入库改点包目录】：{pkg_dirs[0]}", target_tab="dd")
        if other_paths:
            self._dd_ingest_paths(other_paths)

    def _on_run_dedup(self):
        self._save_settings()
        if not self.dd_files:
            messagebox.showwarning("提示", "请先选择或拖入需要查重的改点 .docx 文档。")
            return
        pkg_dir = self.dd_pkg_dir_var.get().strip()
        out_dir = self.dd_out_dir_var.get().strip()
        if not pkg_dir or not Path(pkg_dir).is_dir():
            messagebox.showwarning("提示", "请选择真实存在的【未入库改点包目录】。")
            return
        if not out_dir:
            messagebox.showwarning("提示", "请指定【查重报告与去重稿输出目录】。")
            return
        if not callable(check_and_export_duplicates):
            messagebox.showerror("组件未就绪", "未找到 dedup_checker.check_and_export_duplicates，请检查程序文件完整性。")
            return

        files_snapshot = list(self.dd_files)
        export_dedup = bool(self.dd_export_deduped_var.get())
        balance_cols = bool(self.dd_balance_cols_var.get())
        dt_str = self.dd_date_var.get().strip()

        self._set_running(True, final_stage=f"正在执行第 1 列中文四级查重（共 {len(files_snapshot)} 份文档）...", tab_key="dd")
        self._log("=" * 64, target_tab="dd")
        self._log(
            f"🔍 启动【改点稿查重】 | 待查重文档：{len(files_snapshot)} 份 | 未入库包：{pkg_dir}",
            target_tab="dd",
        )

        def worker():
            try:
                res = _call_compatible(
                    check_and_export_duplicates,
                    input_files=files_snapshot,
                    unmerged_pkg_dir=pkg_dir,
                    output_dir=out_dir,
                    export_deduped_files=export_dedup,
                    balance_columns=balance_cols,
                    date_str=dt_str,
                    log_fn=lambda m: self._log(m, target_tab="dd"),
                    progress_fn=self._progress,
                )
                rep_path = str(res.get("report_path") or "")
                deduped = list(res.get("deduped_files") or [])
                tot_rows = int(res.get("total_checked_rows") or 0)
                dup_cnt = int(res.get("duplicate_count") or 0)

                summary_line = (
                    f"查重完成！共检查 {tot_rows} 段，发现重复段落 {dup_cnt} 处；报告已生成：{Path(rep_path).name if rep_path else out_dir}"
                )
                self._log(f"🎉 {summary_line}", target_tab="dd")
                if rep_path:
                    self._log(f"📄 查重明细报告：{rep_path}", target_tab="dd")
                for df in deduped:
                    self._log(f"✅ 去重定稿：{df}", target_tab="dd")

                self.log_queue.put(("dd_mark_done", dup_cnt))
                self.log_queue.put(("done", (True, summary_line, "dd")))
                dedup_block = ("\n\n已导出去重定稿：\n" + "\n".join(deduped)) if deduped else ""
                self.log_queue.put(
                    (
                        "popup_info",
                        (
                            "改点稿查重完成",
                            f"共检查文档：{len(files_snapshot)} 份（合计 {tot_rows} 个段落）\n"
                            f"命中未入库重复段落：{dup_cnt} 处\n\n"
                            f"查重结果明细报告：\n{rep_path}{dedup_block}",
                        ),
                    )
                )
            except Exception as ex:
                err_msg = _format_exception_concise(ex)
                self._log(f"❌ 查重执行出错：{err_msg}", target_tab="dd")
                self.log_queue.put(("done", (False, f"查重出错：{err_msg}", "dd")))
                self.log_queue.put(("popup_error", ("查重执行出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()


    # ---- Tab 4 & Tab 5 Drop Helpers ----

    def _on_drop_wc_copy_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target_dir = p if p.is_dir() else p.parent
        if target_dir.is_dir():
            self.wc_copy_dir_var.set(str(target_dir))
            self.wc_save_mode_var.set("copy")

    def _on_drop_fel_output_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target_dir = p if p.is_dir() else p.parent
        if target_dir.is_dir():
            self.fel_output_dir_var.set(str(target_dir))
            self._save_settings()
            self._append_log(f"📥 已设定【分part稿输出目录】：{target_dir}", target_tab="fel")
            self.fel_stage_var.set(f"📥 已设定输出目录：{target_dir.name}")

    # ---------------- Tab 5: Part Manuscript Formatting & Merging Methods ----------------

    def _on_fel_lock_lang_toggled(self):
        if self.fel_lock_lang_var.get():
            self._fel_auto_sync_prefix(force=False)
        self._save_settings()

    def _fel_collect_recursive_docx(self, paths: list[Path]) -> list[Path]:
        out: list[Path] = []
        for p in paths:
            try:
                rp = p.resolve()
                if rp.is_file() and rp.suffix.lower() == ".docx" and not rp.name.startswith("~$"):
                    out.append(rp)
                elif rp.is_dir():
                    out.extend(sorted(x.resolve() for x in rp.rglob("*.docx") if not x.name.startswith("~$") and not x.name.startswith(".")))
            except Exception:
                continue
        return out

    def _fel_ingest_paths(self, paths: list[Path]):
        has_dir = any(p.is_dir() for p in paths)
        raw_docx = self._fel_collect_recursive_docx(paths)
        if has_dir:
            # Exclude already-merged non-part `*-三语稿-*.docx` or monolingual outputs (legacy `-外文单语稿-` or new tableless `{CODE}_...-{YYYYMMDD}.docx`), while KEEPING `-01-三语稿-` part files!
            def _is_monolingual_doc(p: Path) -> bool:
                if "外文单语稿" in p.stem:
                    return True
                if re.match(r"^[A-Z]{2,4}_.+-20\d{6}$", p.stem) and "三语稿" not in p.stem:
                    try:
                        info = inspect_fellowship_docx_quick(p)
                        if int(info.get("table_count") or 0) == 0:
                            return True
                    except Exception:
                        pass
                return False

            def _is_already_merged_output(p: Path) -> bool:
                if _is_monolingual_doc(p):
                    return True
                if re.search(r"[\s\-—–_]三语稿(?:[\s\-—–_]*20\d{6})?$", p.stem):
                    return extract_part_num_from_filename(p.name) is None
                return False

            found_docx = [p for p in raw_docx if not _is_already_merged_output(p)]
            if not found_docx:
                found_docx = [p for p in raw_docx if not _is_monolingual_doc(p)] or raw_docx
        else:
            found_docx = raw_docx
        if not found_docx:
            messagebox.showinfo("提示", "拖入或选择的项目中未找到任何有效的 .docx 文档。")
            return

        # Anti-mixing (`防串稿`): if the previous batch already finished running, reset ALL tab traces before loading new files!
        if self._fel_batch_completed or "fel" in self._tab_needs_autoclear:
            self._reset_tab_state("fel")
            self._append_log("🧹 已自动清空上一轮已完成的分part记录与输出设置，载入新一批文稿。", target_tab="fel")

        existing_norm = {os.path.normcase(str(Path(x).resolve())) for x in self.fel_files}
        for rp in found_docx:
            key = os.path.normcase(str(rp))
            if key not in existing_norm:
                existing_norm.add(key)
                self.fel_files.append(str(rp))

        if not self._fel_manual_order:
            # 按「篇目分组 + Part 编号」确定性排序（与「按Part排序」按钮完全同一套逻辑）
            self.fel_files = self._fel_part_sorted_files(self.fel_files)
            sorted_ps = [Path(x) for x in self.fel_files]
            grp_order = list(dict.fromkeys(self._fel_effective_group_keys(self.fel_files)))
        else:
            sorted_ps = [Path(x) for x in self.fel_files]
            grp_order = list(dict.fromkeys((os.path.normcase(str(p.parent.resolve())), "__manual__") for p in sorted_ps))

        if not self.fel_output_dir_var.get().strip() and sorted_ps:
            first_dir = next((p.resolve() for p in paths if p.is_dir()), sorted_ps[0].parent)
            self.fel_output_dir_var.set(str(first_dir))
            self._fel_output_was_auto = True

        if not self.fel_lock_lang_var.get():
            self._fel_auto_sync_prefix()
        self._fel_refresh_previews()
        self._append_log(
            f"📥 【分part稿整理/合并】已载入 {len(self.fel_files)} 份文档（识别为 {len(grp_order)} 篇分part组）。",
            target_tab="fel",
        )
        self.fel_stage_var.set(f"📥 已就绪：共载入 {len(self.fel_files)} 份文档（{len(grp_order)} 篇）")

    def _fel_auto_sync_prefix(self, force: bool = False):
        if not force and self.fel_tri_prefix_var.get().strip():
            return
        sel_code = self._get_fel_lang_code()
        if sel_code == "AUTO" and self.fel_files:
            p0 = Path(self.fel_files[0])
            hint_blob = " ".join([p0.parent.name] + [Path(x).name for x in self.fel_files[:3]])
            det = detect_lang_code_from_hint(hint_blob, self.languages)
            if det:
                sel_code = det
        if sel_code and sel_code != "AUTO":
            self.fel_tri_prefix_var.set(get_tri_prefix(sel_code, self.languages))

    def _fel_on_lang_changed(self, _event=None):
        code = self._get_fel_lang_code()
        if code and code != "AUTO":
            self._record_recent_lang_and_refresh(code, save=False)
        self._fel_auto_sync_prefix(force=True)
        self._fel_refresh_previews()

    def _fel_resolve_effective_prefix(self) -> str:
        manual = self.fel_tri_prefix_var.get().strip().rstrip("_")
        if manual:
            return manual
        sel_code = self._get_fel_lang_code()
        if sel_code == "AUTO" and self.fel_files:
            p0 = Path(self.fel_files[0])
            hint_blob = " ".join([p0.parent.name] + [Path(x).name for x in self.fel_files[:3]])
            det = detect_lang_code_from_hint(hint_blob, self.languages)
            if det:
                sel_code = det
        return get_tri_prefix(sel_code, self.languages)

    def _fel_add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择待整理/合并的分part Word 文档（支持单篇多Part或多文件）",
            filetypes=[("Word 文档", "*.docx")],
        )
        if paths:
            self._fel_ingest_paths([Path(x) for x in paths])

    def _fel_add_folder(self):
        d = filedialog.askdirectory(title="选择包含各分篇 (.docx) 的文件夹")
        if d:
            self._fel_ingest_paths([Path(d)])

    def _fel_remove_selected(self):
        sel = self.fel_tree.selection()
        if not sel:
            return
        indices = sorted((int(iid) for iid in sel), reverse=True)
        for idx in indices:
            if 0 <= idx < len(self.fel_files):
                removed = self.fel_files.pop(idx)
                self._fel_inspect_cache.pop(removed, None)
        self._fel_refresh_previews()

    def _fel_clear_all(self):
        self.fel_files.clear()
        self._fel_inspect_cache.clear()
        self._fel_batch_completed = False
        self._fel_output_was_auto = False
        self._fel_manual_order = False
        self._fel_drag_idx = None
        self._tab_needs_autoclear.discard("fel")
        self.fel_output_dir_var.set("")
        if not self.fel_lock_lang_var.get():
            self.fel_lang_var.set(AUTO_COMBO_LABEL)
            self.fel_tri_prefix_var.set("")
        self._fel_refresh_previews()

    def _fel_effective_part_num(self, fp_str: str) -> Optional[int]:
        """Part 编号以列表「分篇号」列实际显示的编号为准（文档标题行优先，其次文件名）。"""
        pnum = None
        try:
            pnum = self._fel_inspect_cached(fp_str).get("part_num")
        except Exception:
            pnum = None
        if pnum is None:
            try:
                pnum = extract_part_num_from_filename(Path(fp_str).name)
            except Exception:
                pnum = None
        try:
            return int(pnum) if pnum is not None else None
        except (TypeError, ValueError):
            return None

    def _fel_effective_group_keys(self, files: list[str]) -> list[tuple[str, str]]:
        """与合并管线 `group_fellowship_docs_for_merge` 一致：同一文件夹内「文件名篇目键」或「文档标题」任一相同即归为同一篇。"""
        keys: list[tuple[str, str]] = []
        title_to_key: dict[tuple[str, str], tuple[str, str]] = {}
        for fp in files:
            p = Path(fp)
            bt = ""
            try:
                bt = str(self._fel_inspect_cached(fp).get("base_title") or "").strip()
            except Exception:
                bt = ""
            try:
                g_key = extract_fellowship_article_group_key(p, bt)
            except Exception:
                g_key = (os.path.normcase(str(p.parent)), p.stem.lower())
            bt_norm = re.sub(r"[\s_\-—–《》“”\"']+", "", bt).lower()
            if bt_norm and (g_key[0], bt_norm) in title_to_key:
                g_key = title_to_key[(g_key[0], bt_norm)]
            if bt_norm:
                title_to_key.setdefault((g_key[0], bt_norm), g_key)
            keys.append(g_key)
        return keys

    def _fel_part_sorted_files(self, files: list[str]) -> list[str]:
        """
        确定性「按 Part 排序」（与当前列表顺序无关，反复点击结果一致）：
          1. 先按篇目分组（文件夹 + 篇目键/文档标题合并，避免 Part 1 文件名带「(修订)」等尾缀时被拆成另一组排到最后）；
          2. 组内若每份文档都有互不重复的 Part 编号，则严格按编号 1→2→3→…→10+ 排序；
             否则（大纲式 I./II. A. 等多级子节）按自然排序键（层级 → 未分part引言 → Part 编号）；
          3. 组与组之间按文件夹路径、再按各组首篇的自然排序位置排列。
        """
        if not files:
            return []
        paths = [Path(x) for x in files]
        try:
            nat_rank = {str(p): i for i, p in enumerate(natural_sort_docx_paths(list(paths)))}
        except Exception:
            nat_rank = {str(p): i for i, p in enumerate(sorted(paths, key=lambda q: q.name.lower()))}
        split_fn = getattr(_fel_proc_mod, "_split_stem_section_and_part", None)
        tok_fn = getattr(_fel_proc_mod, "_tokenize_section_for_natural_sort", None)

        group_keys = self._fel_effective_group_keys(files)
        groups: dict[tuple[str, str], list[str]] = {}
        for fp, gk in zip(files, group_keys):
            groups.setdefault(gk, []).append(fp)

        def _member_key(fp: str):
            p = Path(fp)
            eff = self._fel_effective_part_num(fp)
            sec_tokens: list = []
            if callable(split_fn) and callable(tok_fn):
                try:
                    sec_str, _fn_part = split_fn(p.name)
                    sec_tokens = list(tok_fn(sec_str))
                except Exception:
                    sec_tokens = []
            return (sec_tokens, 0 if eff is None else 1, eff if eff is not None else 0, nat_rank.get(str(p), 0), p.name.lower())

        sorted_groups: list[tuple[tuple, list[str]]] = []
        for gk, members in groups.items():
            nums = [self._fel_effective_part_num(fp) for fp in members]
            if len(members) > 1 and all(n is not None for n in nums) and len(set(nums)) == len(nums):
                ordered = [fp for _n, fp in sorted(zip(nums, members), key=lambda t: (t[0], nat_rank.get(str(Path(t[1])), 0)))]
            else:
                try:
                    ordered = sorted(members, key=_member_key)
                except TypeError:
                    ordered = sorted(members, key=lambda fp: nat_rank.get(str(Path(fp)), 0))
            first_rank = min(nat_rank.get(str(Path(fp)), 0) for fp in members)
            sorted_groups.append(((gk[0], first_rank), ordered))
        sorted_groups.sort(key=lambda item: item[0])
        out: list[str] = []
        for _k, ordered in sorted_groups:
            out.extend(ordered)
        return out

    def _fel_auto_resort(self):
        if not self.fel_files:
            return
        self._fel_manual_order = False
        before = list(self.fel_files)
        self.fel_files = self._fel_part_sorted_files(self.fel_files)
        self._fel_refresh_previews()
        try:
            self.fel_tree.selection_set(())
        except Exception:
            pass
        moved = sum(1 for a, b in zip(before, self.fel_files) if a != b)
        n_grp = len(set(self._fel_effective_group_keys(self.fel_files)))
        self._append_log(
            f"🔢 已按 Part 编号重新排序：共 {len(self.fel_files)} 份、{n_grp} 篇分组"
            + (f"（调整了 {moved} 个位置）。" if moved else "（顺序已是正确的 Part 顺序）。"),
            target_tab="fel",
        )

    def _fel_move_rows_to(self, indices: list[int], target: int) -> list[int]:
        """将选中行整体移动到插入位置 `target`（0..n，按移动前的列表索引计），返回移动后新的索引。"""
        n = len(self.fel_files)
        picks = sorted({int(i) for i in indices if 0 <= int(i) < n})
        if not picks:
            return []
        target = max(0, min(n, int(target)))
        moved_items = [self.fel_files[i] for i in picks]
        pick_set = set(picks)
        remaining = [fp for j, fp in enumerate(self.fel_files) if j not in pick_set]
        adj_target = target - sum(1 for i in picks if i < target)
        adj_target = max(0, min(len(remaining), adj_target))
        new_list = remaining[:adj_target] + moved_items + remaining[adj_target:]
        new_idx = list(range(adj_target, adj_target + len(moved_items)))
        if new_list != self.fel_files:
            self.fel_files = new_list
            self._fel_manual_order = True
            self._fel_refresh_previews()
        try:
            self.fel_tree.selection_set([str(i) for i in new_idx])
            self.fel_tree.see(str(new_idx[0]))
        except Exception:
            pass
        return new_idx

    def _fel_move_up(self):
        sel = sorted(int(iid) for iid in self.fel_tree.selection() if str(iid).isdigit())
        if not sel or sel[0] <= 0:
            return
        new_sel = []
        for idx in sel:
            self.fel_files[idx - 1], self.fel_files[idx] = self.fel_files[idx], self.fel_files[idx - 1]
            new_sel.append(str(idx - 1))
        self._fel_manual_order = True
        self._fel_refresh_previews()
        self.fel_tree.selection_set(new_sel)
        self.fel_tree.see(new_sel[0])

    def _fel_move_down(self):
        sel = sorted((int(iid) for iid in self.fel_tree.selection() if str(iid).isdigit()), reverse=True)
        if not sel or sel[0] >= len(self.fel_files) - 1:
            return
        new_sel = []
        for idx in sel:
            self.fel_files[idx + 1], self.fel_files[idx] = self.fel_files[idx], self.fel_files[idx + 1]
            new_sel.append(str(idx + 1))
        self._fel_manual_order = True
        self._fel_refresh_previews()
        self.fel_tree.selection_set(new_sel)
        self.fel_tree.see(new_sel[0])

    def _fel_on_drag_start(self, event):
        region = self.fel_tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            self._fel_drag_idx = None
            return
        iid = self.fel_tree.identify_row(event.y)
        self._fel_drag_idx = int(iid) if (iid and str(iid).isdigit()) else None

    def _fel_on_drag_motion(self, event):
        if self._fel_drag_idx is None or len(self.fel_files) < 2:
            return
        target_iid = self.fel_tree.identify_row(event.y)
        if not target_iid or not str(target_iid).isdigit():
            return
        target_idx = int(target_iid)
        src_idx = self._fel_drag_idx
        if target_idx == src_idx or not (0 <= src_idx < len(self.fel_files)) or not (0 <= target_idx < len(self.fel_files)):
            return
        try:
            self.fel_tree.configure(cursor="fleur")
        except Exception:
            pass
        moved = self.fel_files.pop(src_idx)
        self.fel_files.insert(target_idx, moved)
        self._fel_drag_idx = target_idx
        self._fel_manual_order = True
        self._fel_refresh_previews()
        self.fel_tree.selection_set(str(target_idx))
        self.fel_tree.see(str(target_idx))

    def _fel_on_drag_end(self, _event):
        self._fel_drag_idx = None
        try:
            self.fel_tree.configure(cursor="")
        except Exception:
            pass

    def _fel_browse_output(self):
        d = filedialog.askdirectory(title="选择分part稿整理/合并输出保存目录")
        if d:
            self.fel_output_dir_var.set(d)
            self._fel_output_was_auto = False
            self._save_settings()

    def _fel_open_output_dir(self):
        d = self.fel_output_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择真实存在的输出保存目录。")

    def _fel_open_selected_folder(self, _event=None):
        sel = self.fel_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.fel_files):
            p = Path(self.fel_files[idx])
            if p.parent.exists():
                open_path_in_os(p.parent)

    def _fel_inspect_cached(self, fp_str: str) -> dict:
        cached = self._fel_inspect_cache.get(fp_str)
        if cached is not None:
            return cached
        info = inspect_fellowship_docx_quick(Path(fp_str))
        self._fel_inspect_cache[fp_str] = info
        return info

    def _fel_refresh_previews(self):
        self._save_settings()
        for item in self.fel_tree.get_children():
            self.fel_tree.delete(item)

        pfx = self._fel_resolve_effective_prefix()
        dt = self.fel_date_var.get().strip() or datetime.now().strftime("%Y%m%d")
        mode = self.fel_output_mode_var.get()
        total_files = len(self.fel_files)
        first_base_title = ""
        total_rows = 0

        # Count unnumbered files sharing identical base_title so unique full-section files (like Section I.)
        # keep `part_num=None` instead of getting a fake sequential `-01`/`-06` suffix!
        none_title_counts: dict[str, int] = {}
        for fp_str in self.fel_files:
            try:
                inf_pre = self._fel_inspect_cached(fp_str)
                if inf_pre["part_num"] is None:
                    tk_norm = str(inf_pre["base_title"] or "").strip().lower()
                    none_title_counts[tk_norm] = none_title_counts.get(tk_norm, 0) + 1
            except Exception:
                pass
        none_title_seq: dict[str, int] = {}

        for idx, fp_str in enumerate(self.fel_files):
            p = Path(fp_str)
            try:
                info = self._fel_inspect_cached(fp_str)
                base_title = info["base_title"]
                if idx == 0:
                    first_base_title = base_title
                pnum = info["part_num"]
                if pnum is None and total_files > 1:
                    tk_norm = str(base_title or "").strip().lower()
                    if none_title_counts.get(tk_norm, 0) > 1:
                        seq_i = none_title_seq.get(tk_norm, 0) + 1
                        none_title_seq[tk_norm] = seq_i
                        pnum = seq_i
                part_disp = f"-{pnum:02d}" if pnum is not None else "单篇/整节"
                total_rows += info["row_count"]
                single_preview = build_fellowship_output_name(pfx, base_title, dt, part_num=pnum)
                if mode == "merged_only":
                    shown_preview = f"[合并源 #{idx + 1}] → 汇总至合并总文档"
                else:
                    shown_preview = single_preview
                self.fel_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx),
                    values=(
                        f"#{idx + 1}",
                        p.name,
                        part_disp,
                        f"{info['row_count']} 行",
                        shown_preview,
                    ),
                )
            except Exception as ex:
                clean_ex = _format_exception_concise(ex)
                self.fel_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx),
                    values=(f"#{idx + 1}", p.name, "-", "-", f"解析失败：{clean_ex}"),
                )

        if self._fel_manual_order:
            grp_keys = {(os.path.normcase(str(Path(fp).parent.resolve())), "__manual__") for fp in self.fel_files}
        else:
            grp_keys = {extract_fellowship_article_group_key(Path(fp)) for fp in self.fel_files}
        n_groups = max(1, len(grp_keys))
        mono_note = " + 外文单语稿" if self.fel_export_monolingual_var.get() else ""
        order_note = "（已按手动调序）" if self._fel_manual_order else ""
        if not self.fel_files:
            self.fel_summary_var.set("当前共 0 份文档  |  支持 Part 0~10+ 自动排序，或鼠标拖动列表行手动调序合并")
        elif mode == "single_only":
            self.fel_summary_var.set(f"共 {total_files} 份文档（合计 {total_rows} 行）{order_note} | 模式：输出各篇整理稿{mono_note}")
        elif mode == "merged_only":
            if n_groups > 1:
                self.fel_summary_var.set(f"共 {total_files} 份分篇{order_note} → 自动按文件夹分别合并为 {n_groups} 份总文档{mono_note}")
            else:
                merged_fn = build_fellowship_output_name(pfx, first_base_title or "合并定稿", dt, part_num=None)
                self.fel_summary_var.set(f"共 {total_files} 份{order_note} → 合并输出 1 份总文档{mono_note}：{merged_fn}")
        else:
            self.fel_summary_var.set(f"共 {total_files} 份单篇 + {n_groups} 份合并总文档{order_note}{mono_note}")

    def _on_run_fellowship(self):
        self._save_settings()
        if not self.fel_files:
            messagebox.showwarning("提示", "请先拖入或选择需要整理/合并的分part .docx 文档或文件夹。")
            return
        out_dir = self.fel_output_dir_var.get().strip()
        if not out_dir:
            messagebox.showwarning("提示", "请先指定【输出保存目录】。")
            return

        use_ai = self.fel_enable_ai_var.get()
        sync_red = bool(self.fel_sync_red_var.get())
        keys = self._get_all_keys_list()
        if use_ai and not keys:
            proceed = messagebox.askyesno(
                "未配置 API Key 提醒",
                "当前已勾选「使用 AI 自动同步第 3 列段内局部引文蓝字/加粗」，但尚未填写 API Key。\n\n"
                "• 拆内容控件、关修订清批注、单篇/多篇 Part 表格合并、防错位三列拉齐、弯引号规范、语系标准字体（如泰语 Angsana New 18/16/14pt）及整格/冒号前缀（如 Question 10:）蓝粗均可【本地直接完成】。\n"
                "• 段内局部引文或红色文字对齐在无 Key 时将采用本地估算或跳过 AI。\n\n"
                "是否直接以纯本地极速模式继续执行？",
            )
            if not proceed:
                return

        model = self._get_model_id()
        api_mode = self._get_api_mode_code()
        rot_mode = self._get_rotation_mode_code()
        lang_code = self._get_fel_lang_code()
        if lang_code and lang_code != "AUTO":
            self._record_recent_lang_and_refresh(lang_code, save=True)
        tri_pfx = self.fel_tri_prefix_var.get().strip()
        quote_mode = self._get_fel_quote_mode_code()
        out_mode = self.fel_output_mode_var.get()
        dt_str = self.fel_date_var.get().strip()
        del_cmts = bool(self.fel_delete_comments_var.get())
        exp_mono = bool(self.fel_export_monolingual_var.get())
        pool = get_shared_key_pool(keys, rotation_mode=rot_mode) if (use_ai and keys) else None
        self._fel_inspect_cache.clear()
        manual_order_snapshot = bool(self._fel_manual_order)
        files_snapshot = list(self.fel_files)

        ai_tag = "AI开启" if (use_ai and keys) else "纯本地离线极速模式"
        red_tag = " | 同步红字" if sync_red else ""
        cmt_tag = " | 删除批注" if del_cmts else " | 保留批注"
        mono_tag = " | 同步导出外文单语稿" if exp_mono else ""
        self._set_running(True, final_stage=f"正在启动【分part稿整理/合并】（共 {len(files_snapshot)} 份文档）...", tab_key="fel")
        self._log("=" * 64, target_tab="fel")
        self._log(
            f"⚡ 启动【分part稿整理/合并】 | 文档数：{len(files_snapshot)} | 模式：{out_mode} | 语种：{lang_code} | {ai_tag}{red_tag}{cmt_tag}{mono_tag}",
            target_tab="fel",
        )

        def worker():
            try:
                res = _call_compatible(
                    run_fellowship_pipeline,
                    input_files=files_snapshot,
                    output_dir=out_dir,
                    output_mode=out_mode,
                    lang_code=lang_code,
                    preserve_input_order=True,
                    force_merge_by_folder=manual_order_snapshot,
                    tri_prefix_override=tri_pfx,
                    quote_mode=quote_mode,
                    date_yyyymmdd=dt_str,
                    enable_ai_col3=bool(use_ai and keys),
                    sync_red=sync_red,
                    delete_comments=del_cmts,
                    export_monolingual=exp_mono,
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    log_fn=lambda m: self._log(m, target_tab="fel"),
                    progress_fn=self._progress,
                )
                saved = res["saved_files"]
                failed_ai = res.get("ai_failed_items") or []
                retained_cmts = res.get("retained_comments") or []
                files_str = "\n".join(saved)
                self._log(f"🎉 分part稿整理/合并全部完成！共输出 {len(saved)} 份文档（修订状态：关闭）：\n{files_str}", target_tab="fel")
                warn_block = ""
                if retained_cmts:
                    rc_list = "\n".join(f"• {x}" for x in retained_cmts)
                    warn_block += f"\n\n📌 批注核对提醒（以下行批注与正文/颜色不一致，已原样保留供复核）：\n{rc_list}"
                if failed_ai:
                    warn_list = "\n".join(f"• {x}" for x in failed_ai)
                    warn_block += f"\n\n⚠️ 以下段落因模型接口繁忙暂未调用 AI 对齐段内局部样式（其余全部已完成导出，建议在 Word 中核对该行）：\n{warn_list}"
                self.log_queue.put(("done", (True, f"整理/合并完成！共输出 {len(saved)} 份文档（修订: 关闭）", "fel")))
                # 完整输出清单与批注/AI 提醒全部写入主窗口「实时处理日志」，弹窗只给 3~4 行极简摘要（防止 Mac 上超长弹窗溢出屏幕无法关闭）
                if warn_block:
                    self._log(warn_block.strip("\n"), target_tab="fel")
                notes: list[str] = []
                if retained_cmts:
                    notes.append(f"📌 {len(retained_cmts)} 处批注待复核")
                if failed_ai:
                    notes.append(f"⚠️ {len(failed_ai)} 段未完成 AI 对齐")
                out_dir_disp = str(Path(saved[0]).parent) if saved else out_dir
                self.log_queue.put(
                    (
                        "popup_info",
                        (
                            "分part稿整理/合并完成",
                            f"已输出 {len(saved)} 份定稿文档（前缀：{res['tri_prefix']}，横向 A4 · 修订已关闭）"
                            + (f"；{'；'.join(notes)}" if notes else "")
                            + f"\n输出目录：{out_dir_disp}\n完整文件清单与提醒明细已写入主窗口「实时处理日志」。",
                            "fel",
                        ),
                    )
                )
            except SystemExit as se:
                msg = f"整理/合并中止（退出码 {se.code}）：若目标文档已在 Word 中打开，请先关闭后重试。"
                self._log(f"❌ {msg}", target_tab="fel")
                self.log_queue.put(("done", (False, msg, "fel")))
                self.log_queue.put(("popup_error", ("分part稿整理/合并中止", msg)))
            except Exception as ex:
                err_msg = _format_exception_concise(ex, keys=keys)
                self._log(f"❌ 分part稿整理/合并出错：{err_msg}", target_tab="fel")
                self.log_queue.put(("done", (False, f"整理出错：{err_msg}", "fel")))
                self.log_queue.put(("popup_error", ("分part稿整理/合并出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()

    # -------- Sub-tab 5B: Batch Whole-Article Splitter (`整篇按参考稿批量拆part`) Methods --------

    def _fel_split_refresh_list(self):
        if not hasattr(self, "fel_split_tree"):
            return
        for iid in self.fel_split_tree.get_children():
            self.fel_split_tree.delete(iid)
        for idx, fp in enumerate(self.fel_split_whole_files):
            p = Path(fp)
            self.fel_split_tree.insert("", tk.END, iid=str(idx), values=(f"#{idx + 1}", p.name, str(p.parent)))
        self.fel_split_summary_var.set(
            f"当前待拆整篇：{len(self.fel_split_whole_files)} 篇 ｜ 每篇将按参考分part边界输出独立子文件夹"
        )

    def _fel_split_ingest_whole(self, paths: list[Path]):
        if self._fel_batch_completed or "fel" in self._tab_needs_autoclear:
            self._reset_tab_state("fel")
        found = self._fel_collect_recursive_docx(paths)
        if not found:
            messagebox.showinfo("提示", "未找到有效的整篇 .docx 文档。")
            return
        seen = {os.path.normcase(str(Path(x).resolve())) for x in self.fel_split_whole_files}
        for f in found:
            nk = os.path.normcase(str(f))
            if nk not in seen:
                seen.add(nk)
                self.fel_split_whole_files.append(str(f))
        if not self.fel_split_out_dir_var.get().strip():
            base_d = paths[0].resolve() if paths[0].is_dir() else found[0].parent
            self.fel_split_out_dir_var.set(str(base_d / "拆part输出"))
        self._fel_split_refresh_list()
        self._append_log(f"📥 【批量拆part】已载入待拆整篇共 {len(self.fel_split_whole_files)} 篇。", target_tab="fel")

    def _fel_split_handle_drop(self, paths: list[Path]):
        # Smart routing on 5B: if whole files already loaded and user drops a folder of parts, fill ref dir!
        if self.fel_split_whole_files and not self.fel_split_ref_dir_var.get().strip() and len(paths) == 1 and paths[0].is_dir():
            self._on_drop_fel_split_ref_dir(paths)
            return
        self._fel_split_ingest_whole(paths)

    def _on_drop_fel_split_ref_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.fel_split_ref_dir_var.set(str(target))
            self._append_log(f"📥 已设定【旧分part参考目录】：{target}", target_tab="fel")

    def _on_drop_fel_split_out_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.fel_split_out_dir_var.set(str(target))
            self._append_log(f"📥 已设定【拆part输出目录】：{target}", target_tab="fel")

    def _fel_split_add_whole_files(self):
        ps = filedialog.askopenfilenames(title="选择待拆分的整篇 Word 文档（可多选）", filetypes=[("Word 文档", "*.docx")])
        if ps:
            self._fel_split_ingest_whole([Path(x) for x in ps])

    def _fel_split_add_whole_folder(self):
        d = filedialog.askdirectory(title="选择包含待拆分整篇 (.docx) 的文件夹")
        if d:
            self._fel_split_ingest_whole([Path(d)])

    def _fel_split_remove_selected(self):
        sel = self.fel_split_tree.selection()
        if not sel:
            return
        for idx in sorted((int(i) for i in sel), reverse=True):
            if 0 <= idx < len(self.fel_split_whole_files):
                self.fel_split_whole_files.pop(idx)
        self._fel_split_refresh_list()

    def _fel_split_clear_all(self):
        self.fel_split_whole_files.clear()
        self.fel_split_ref_dir_var.set("")
        self.fel_split_out_dir_var.set("")
        self._fel_split_refresh_list()

    def _fel_split_browse_ref(self):
        d = filedialog.askdirectory(title="选择旧分part参考目录（可包含单篇或多篇分part子文件夹）")
        if d:
            self.fel_split_ref_dir_var.set(d)

    def _fel_split_browse_out(self):
        d = filedialog.askdirectory(title="选择拆part输出保存目录")
        if d:
            self.fel_split_out_dir_var.set(d)

    def _fel_split_open_out(self):
        d = self.fel_split_out_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择或生成有效的拆part输出目录。")

    def _on_run_fellowship_split(self):
        if not self.fel_split_whole_files:
            messagebox.showwarning("提示", "请先添加或拖入待拆分的整篇 .docx 文档（或文件夹）。")
            return
        ref_d = self.fel_split_ref_dir_var.get().strip()
        if not ref_d or not Path(ref_d).exists():
            messagebox.showwarning("提示", "请选择或拖入有效的【旧分part参考目录】。")
            return
        out_d = self.fel_split_out_dir_var.get().strip()
        if not out_d:
            messagebox.showwarning("提示", "请指定【拆part输出目录】。")
            return
        dt_s = self.fel_split_date_var.get().strip()
        whole_snap = list(self.fel_split_whole_files)

        self._set_running(True, final_stage=f"正在批量拆分 {len(whole_snap)} 篇整稿...", tab_key="fel")
        self._log("=" * 64, target_tab="fel")
        self._log(f"✂️ 启动【整篇按参考稿批量拆part】 | 整篇数：{len(whole_snap)} | 参考目录：{ref_d}", target_tab="fel")

        def worker():
            try:
                res = split_whole_articles_by_reference_parts(
                    whole_inputs=whole_snap,
                    reference_parts_dir=ref_d,
                    output_dir=out_d,
                    date_yyyymmdd=dt_s,
                    log_fn=lambda m: self._log(m, target_tab="fel"),
                    progress_fn=self._progress,
                )
                saved = res.get("saved_files") or []
                folders = res.get("article_folders") or []
                unmatched = res.get("unmatched_articles") or []
                unm_note = ("\n\n⚠️ 未匹配到参考分part组的篇目：\n" + "\n".join(f"• {u}" for u in unmatched)) if unmatched else ""
                folders_str = "\n".join(folders)
                summary = f"批量拆 part 完成！成功拆分 {len(folders)} 篇（共生成 {len(saved)} 份分part文档）"
                self._log(f"🎉 {summary}", target_tab="fel")
                if folders_str:
                    self._log(f"📁 输出子文件夹（{len(folders)} 个）：\n{folders_str}", target_tab="fel")
                if saved:
                    self._log("📄 生成的分part文档：\n" + "\n".join(str(x) for x in saved), target_tab="fel")
                if unm_note:
                    self._log(unm_note.strip("\n"), target_tab="fel")
                self.log_queue.put(("done", (True, summary, "fel")))
                self.log_queue.put((
                    "popup_info",
                    (
                        "批量拆 part 完成",
                        f"{summary}"
                        + (f"\n⚠️ {len(unmatched)} 篇未匹配到参考分part组" if unmatched else "")
                        + f"\n输出目录：{out_d}\n完整子文件夹与文件清单已写入主窗口「实时处理日志」。",
                        "fel",
                    ),
                ))
            except Exception as ex:
                err_msg = _format_exception_concise(ex)
                self._log(f"❌ 批量拆 part 失败：{err_msg}", target_tab="fel")
                self.log_queue.put(("done", (False, f"拆part出错：{err_msg}", "fel")))
                self.log_queue.put(("popup_error", ("批量拆 part 失败", err_msg)))

        threading.Thread(target=worker, daemon=True).start()

    # ---------------- Tab 4: Word Counter Methods ----------------

    def _on_wc_lang_selected(self, _event=None):
        code = self._get_wc_lang_code()
        if code and code != "AUTO":
            self._record_recent_lang_and_refresh(code, save=False)
        self._wc_refresh_previews()

    def _on_wc_keyword_typed(self, _event=None):
        if self.wc_keyword_var.get().strip() and self.wc_naming_mode_var.get() != "scattered":
            self.wc_naming_mode_var.set("scattered")
        self._wc_refresh_previews()

    def _wc_ingest_paths(self, paths: list[Path]):
        found_docx = self._extract_docx_from_paths(paths)
        if not found_docx:
            messagebox.showinfo("提示", "拖入或选择的项目中未找到任何有效的 .docx 文档。")
            return
        if self._wc_batch_completed or "wc" in self._tab_needs_autoclear:
            self._reset_tab_state("wc")
        existing_norm = {os.path.normcase(str(Path(x).resolve())) for x in self.wc_files}
        for rp in found_docx:
            key = os.path.normcase(str(rp))
            if key not in existing_norm:
                existing_norm.add(key)
                self.wc_files.append(str(rp))
        self._wc_refresh_previews()

    def _wc_add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择要统计英文字数的 Word 文档（可多选）",
            filetypes=[("Word 文档", "*.docx")],
        )
        if not paths:
            return
        self._wc_ingest_paths([Path(x) for x in paths])

    def _wc_add_folder(self):
        d = filedialog.askdirectory(title="选择包含 Word 文档的文件夹")
        if not d:
            return
        self._wc_ingest_paths([Path(d)])

    def _wc_remove_selected(self):
        sel = self.wc_tree.selection()
        if not sel:
            return
        indices = sorted((int(iid) for iid in sel), reverse=True)
        for idx in indices:
            if 0 <= idx < len(self.wc_files):
                self.wc_files.pop(idx)
        self._wc_refresh_previews()

    def _wc_clear_all(self):
        self.wc_files.clear()
        self._wc_refresh_previews()

    def _wc_browse_copy_dir(self):
        d = filedialog.askdirectory(title="选择另存副本的目标文件夹")
        if d:
            self.wc_copy_dir_var.set(d)
            self.wc_save_mode_var.set("copy")

    def _wc_open_selected_folder(self, _event=None):
        sel = self.wc_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.wc_files):
            p = Path(self.wc_files[idx])
            target_dir = p.parent if p.parent.exists() else None
            if target_dir:
                open_path_in_os(target_dir)

    def _wc_on_exclude_blue_toggled(self):
        if self.wc_files:
            state_lbl = "已勾选「扣除蓝色的字」" if self.wc_exclude_blue_var.get() else "已取消「扣除蓝色的字」，蓝字照常计入"
            self._append_log(f"🔄 {state_lbl}，正在实时刷新字数与目标文件名预览...", target_tab="wc")
        self._wc_refresh_previews()

    def _wc_analyze_one(self, file_path: str) -> dict:
        return _call_compatible(
            analyze_docx_word_count,
            docx_path=Path(file_path),
            default_lang_code=self._get_wc_lang_code(),
            keep_existing_lang=self.wc_keep_existing_lang_var.get(),
            date_yyyymmdd=self.wc_date_var.get().strip(),
            keep_existing_date=self.wc_keep_existing_date_var.get(),
            strip_draft_prefix=self.wc_strip_draft_var.get(),
            lang_entries=self.languages,
            naming_mode=self.wc_naming_mode_var.get(),
            scattered_keyword=self.wc_keyword_var.get().strip(),
            update_header_lines=self.wc_update_headers_var.get(),
            exclude_blue_font=bool(self.wc_exclude_blue_var.get()),
            green_as_rv=True,
            count_mode=self.wc_count_mode_var.get(),
        )

    def _wc_scope_and_unit(self) -> tuple[str, str]:
        """(counted column, unit) shown in the summary, log and result popup."""
        if self.wc_count_mode_var.get() == "cn_full":
            return "第 1 列中文", "characters"
        return "英文列", "words"

    def _wc_refresh_previews(self):
        self._save_settings()
        for item in self.wc_tree.get_children():
            self.wc_tree.delete(item)
        if getattr(self, "wc_log_text", None) is not None and not self.wc_files:
            self._clear_log_widget(self.wc_log_text)
            self.wc_log_text.insert(
                tk.END,
                "提示：默认只算有底色的英文；勾选「扣除蓝色的字」后，会显示每份文档扣掉多少蓝字。\n",
                "dim",
            )

        sum_up = 0
        sum_rv = 0
        sum_full = 0
        sum_excl_blue = 0
        has_any_hl = False
        has_any_no_hl = False
        upd_hdr = bool(self.wc_update_headers_var.get())
        excl_blue_on = bool(self.wc_exclude_blue_var.get())
        scope_lbl, unit = self._wc_scope_and_unit()

        if getattr(self, "wc_log_text", None) is not None and self.wc_files:
            self._clear_log_widget(self.wc_log_text)

        tot_wc = len(self.wc_files)
        if hasattr(self, "wc_progress_var"):
            self.wc_progress_var.set(0.0)
            self.wc_pct_var.set("进度：就绪" if tot_wc == 0 else f"预览统计：0/{tot_wc} (0%)")

        for idx, fp in enumerate(self.wc_files):
            if hasattr(self, "wc_progress_var") and tot_wc > 0:
                pct_now = ((idx + 1) / tot_wc) * 100.0
                self.wc_progress_var.set(pct_now)
                self.wc_pct_var.set(f"预览统计：{idx + 1}/{tot_wc} ({int(round(pct_now))}%)")
                if tot_wc >= 4 and (idx % 3 == 0 or idx + 1 == tot_wc):
                    self.root.update_idletasks()
            p = Path(fp)
            try:
                info = self._wc_analyze_one(fp)
                has_hl = bool(info.get("has_highlights", True))
                excl_w = int(info.get("excluded_blue_words") or 0)
                sum_excl_blue += excl_w
                if has_hl:
                    has_any_hl = True
                    sum_up += int(info["up_words"])
                    sum_rv += int(info["rv_words"])
                    up_disp = f"{info['up_words']} words"
                    rv_disp = f"{info['rv_words']} words"
                    total_disp = f"{info['total_words']} words"
                else:
                    has_any_no_hl = True
                    fw = int(info.get("full_words", info.get("total_words", 0)) or 0)
                    sum_full += fw
                    up_disp = "-"
                    rv_disp = "-"
                    total_disp = f"{fw} {unit}"

                if excl_blue_on and excl_w > 0:
                    if has_hl:
                        self._append_log(
                            f"ℹ️ 《{p.name}》已排除第 2 列蓝色字体（含紧贴标点）{excl_w} words → 计入 RV {info['rv_words']} words, UP {info['up_words']} words",
                            target_tab="wc",
                        )
                    else:
                        fw = int(info.get("full_words", info.get("total_words", 0)) or 0)
                        self._append_log(
                            f"ℹ️ 《{p.name}》已排除{scope_lbl}蓝色字体（含紧贴标点）{excl_w} {unit} → 全文计入 {fw} {unit}",
                            target_tab="wc",
                        )

                if info["old_name"] == info["new_name"]:
                    st = "📝 待同步说明行" if upd_hdr else "✅ 已是最新"
                elif info["had_word_count"]:
                    st = "🔄 待更新字数"
                else:
                    st = "➕ 待新增字数"
                if excl_blue_on and excl_w > 0:
                    st += f" (排蓝-{excl_w})"
                lang_disp = (
                    "-"
                    if (
                        str(info.get("lang_code") or "") == "XX"
                        and not str(info.get("new_name") or "").upper().startswith("XX_")
                    )
                    else (info.get("lang_code") or "-")
                )
                self.wc_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx),
                    values=(
                        info["old_name"],
                        lang_disp,
                        up_disp,
                        rv_disp,
                        total_disp,
                        info["new_name"],
                        st,
                    ),
                )
            except Exception as ex:
                clean_ex = _format_exception_concise(ex)
                self.wc_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx),
                    values=(p.name, "-", "-", "-", "-", f"解析失败：{clean_ex}", "❌ 错误"),
                )

        if has_any_no_hl and not has_any_hl:
            word_part = f"{scope_lbl}全文合计：{sum_full} {unit}"
        elif has_any_no_hl and has_any_hl:
            word_part = f"第 2 列合计：RV {sum_rv} words, UP {sum_up} words ｜ 全文无高亮：{sum_full} words"
        else:
            word_part = f"第 2 列英文合计：RV {sum_rv} words, UP {sum_up} words"

        blue_part = ""
        if excl_blue_on and self.wc_files:
            blue_part = f"  |  🔵 已排除蓝字：{sum_excl_blue} {unit}"
            if sum_excl_blue == 0:
                self._append_log(f"ℹ️ 当前列表文档{scope_lbl}未检测到需要排除的蓝色字体。", target_tab="wc")
        elif getattr(self, "wc_log_text", None) is not None and self.wc_files:
            self._append_log(f"✅ 已完成 {len(self.wc_files)} 份文档字数预览（当前未勾选排除蓝色字体）。", target_tab="wc")

        self.wc_summary_var.set(f"当前共 {len(self.wc_files)} 份文档  |  {word_part}{blue_part}")

    def _wc_execute_rename(self):
        self._save_settings()
        if not self.wc_files:
            messagebox.showwarning("提示", "请先点击「选择 Word 文档...」添加需要计算字数的 .docx 文件。")
            return

        copy_dir = None
        if self.wc_save_mode_var.get() == "copy":
            raw_cd = self.wc_copy_dir_var.get().strip()
            if not raw_cd:
                messagebox.showwarning("提示", "已选择“另存副本”，请先指定目标文件夹路径。")
                return
            copy_dir = Path(raw_cd).resolve()

        for item in self.wc_tree.get_children():
            self.wc_tree.delete(item)

        ok_cnt = 0
        err_msgs = []
        sum_up = 0
        sum_rv = 0
        sum_full = 0
        sum_excl_blue = 0
        has_any_hl = False
        has_any_no_hl = False
        upd_hdr = bool(self.wc_update_headers_var.get())
        excl_blue_on = bool(self.wc_exclude_blue_var.get())
        scope_lbl, unit = self._wc_scope_and_unit()

        tot_exec = len(self.wc_files)
        if hasattr(self, "wc_progress_var"):
            self.wc_progress_var.set(0.0)
            self.wc_pct_var.set(f"执行进度：0/{tot_exec} (0%)")

        for idx, fp in enumerate(list(self.wc_files)):
            if hasattr(self, "wc_progress_var") and tot_exec > 0:
                pct_now = ((idx + 1) / tot_exec) * 100.0
                self.wc_progress_var.set(pct_now)
                self.wc_pct_var.set(f"执行进度：{idx + 1}/{tot_exec} ({int(round(pct_now))}%)")
                if tot_exec >= 3 and (idx % 2 == 0 or idx + 1 == tot_exec):
                    self.root.update_idletasks()
            p = Path(fp)
            try:
                info = self._wc_analyze_one(fp)
                has_hl = bool(info.get("has_highlights", True))
                excl_w = int(info.get("excluded_blue_words") or 0)
                sum_excl_blue += excl_w
                if has_hl:
                    has_any_hl = True
                    sum_up += int(info["up_words"])
                    sum_rv += int(info["rv_words"])
                    up_disp = f"{info['up_words']} words"
                    rv_disp = f"{info['rv_words']} words"
                    total_disp = f"{info['total_words']} words"
                else:
                    has_any_no_hl = True
                    fw = int(info.get("full_words", info.get("total_words", 0)) or 0)
                    sum_full += fw
                    up_disp = "-"
                    rv_disp = "-"
                    total_disp = f"{fw} {unit}"

                final_p, status_txt = _call_compatible(
                    apply_word_count_filename,
                    docx_path=p,
                    new_filename=info["new_name"],
                    copy_to_dir=copy_dir,
                    update_header_lines=upd_hdr,
                    exclude_blue_font=excl_blue_on,
                )
                if excl_blue_on and excl_w > 0:
                    self._append_log(
                        f"✅ 《{final_p.name}》已更新（排除{scope_lbl}蓝色字体及紧贴标点 {excl_w} {unit}）",
                        target_tab="wc",
                    )
                if copy_dir is None:
                    self.wc_files[idx] = str(final_p)
                if info.get("lang_code") and str(info["lang_code"]).upper() not in ("AUTO", "XX", "-"):
                    self._record_recent_lang_and_refresh(str(info["lang_code"]), save=False)
                ok_cnt += 1
                lang_disp = (
                    "-"
                    if (
                        str(info.get("lang_code") or "") == "XX"
                        and not final_p.name.upper().startswith("XX_")
                    )
                    else (info.get("lang_code") or "-")
                )
                self.wc_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx),
                    values=(
                        info["old_name"],
                        lang_disp,
                        up_disp,
                        rv_disp,
                        total_disp,
                        final_p.name,
                        status_txt,
                    ),
                )
            except Exception as ex:
                clean_ex = _format_exception_concise(ex)
                err_msgs.append(f"• {p.name}：{clean_ex}")
                self.wc_tree.insert(
                    "",
                    tk.END,
                    iid=str(idx),
                    values=(p.name, "-", "-", "-", "-", clean_ex, "❌ 失败"),
                )

        if hasattr(self, "wc_pct_var"):
            self.wc_pct_var.set(f"已完成：{ok_cnt}/{len(self.wc_files)} (100% ✓)")
        self._wc_batch_completed = True
        self._tab_needs_autoclear.add("wc")
        self._save_settings()
        if has_any_no_hl and not has_any_hl:
            word_part = f"全文合计：{sum_full} {unit}"
        elif has_any_no_hl and has_any_hl:
            word_part = f"合计：RV {sum_rv} words, UP {sum_up} words ｜ 全文：{sum_full} words"
        else:
            word_part = f"合计：RV {sum_rv} words, UP {sum_up} words"
        blue_part = f"  |  🔵 已排除蓝字：{sum_excl_blue} {unit}" if (excl_blue_on and sum_excl_blue > 0) else ""
        self.wc_summary_var.set(f"处理完成：成功 {ok_cnt}/{len(self.wc_files)} 份  |  {word_part}{blue_part}")
        if err_msgs:
            messagebox.showwarning(
                "部分文档未能处理",
                f"成功处理 {ok_cnt} 份，失败 {len(err_msgs)} 份：\n\n" + "\n".join(err_msgs[:10]),
            )
        else:
            hdr_note = "\n（已同步更新文档开头高亮说明行）" if upd_hdr else ""
            blue_note = (
                f"\n（已排除{scope_lbl}蓝色字体及紧贴标点共 {sum_excl_blue} {unit}）"
                if (excl_blue_on and sum_excl_blue > 0)
                else ""
            )
            messagebox.showinfo(
                "字数统计与重命名完成",
                f"已全部处理完成（共 {ok_cnt} 份文档）！\n"
                f"{scope_lbl}统计：{word_part}。{blue_note}{hdr_note}",
            )

    # ---------------- System Settings & Shared Methods ----------------

    def _on_settings_key_editor_modified(self, _event=None):
        if self._syncing_settings_editor or self.settings_key_editor is None:
            return
        raw_txt = self.settings_key_editor.get("1.0", tk.END).strip()
        self._pool_multiline_text = raw_txt
        keys = parse_api_keys(raw_txt)
        self._syncing_key_var = True
        try:
            self.api_key_var.set(" | ".join(keys))
        finally:
            self._syncing_key_var = False
        self._refresh_key_pool_badge()

    def _on_yellow_gap_changed(self, _event=None):
        val = self._get_yellow_gap_words()
        self.yellow_gap_words_var.set(str(val))
        self._save_settings()

    def _on_save_settings_clicked(self):
        if self.settings_key_editor is not None and self.settings_key_editor.winfo_exists():
            self._on_settings_key_editor_modified()
        if hasattr(self, "network_proxy_var") and callable(normalize_proxy_setting):
            raw_p = self.network_proxy_var.get().strip()
            if raw_p:
                try:
                    norm_p = normalize_proxy_setting(raw_p)
                    if norm_p != "direct":
                        self.network_proxy_var.set(norm_p)
                except ValueError as ve:
                    messagebox.showwarning("网络代理格式有误", str(ve))
                    return
        val = self._get_yellow_gap_words()
        self.yellow_gap_words_var.set(str(val))
        self._save_settings()
        self._trigger_network_health_check_async(show_popup=False)
        key_cnt = len(self._get_all_keys_list())
        ts = datetime.now().strftime("%H:%M:%S")
        p_disp = self.network_proxy_var.get().strip() or "自动"
        msg = f"✅ 全局设置已保存生效（{ts}  |  Key: {key_cnt} 个  |  代理: {p_disp}  |  黄标连片: ≤{val}词）"
        self.settings_save_status_var.set(msg)
        if hasattr(self, "settings_status_lbl"):
            self.settings_status_lbl.configure(foreground="#15803d")
        self._append_log(msg, target_tab="main")

    def _on_clear_settings_keys(self):
        if self._get_all_keys_list() and not messagebox.askyesno(
            "确认清空",
            "确定要清空当前输入的所有 API Key 吗？",
            parent=self.root,
        ):
            return
        self._set_pool_multiline_and_sync_entry("")
        self._save_settings()
        self.settings_save_status_var.set("已清空输入框中的所有 API Key 并保存")
        if hasattr(self, "settings_status_lbl"):
            self.settings_status_lbl.configure(foreground="#475569")

    def _on_paste_into_key_entry(self, _event=None):
        try:
            clip = self.root.clipboard_get()
        except Exception:
            return None
        if "\n" not in clip and "\r" not in clip:
            return None

        pasted_keys = parse_api_keys(clip)
        if not pasted_keys:
            return "break"

        existing_keys = []
        if self.key_entry is not None:
            try:
                sel_first = self.key_entry.index(tk.SEL_FIRST)
                sel_last = self.key_entry.index(tk.SEL_LAST)
                cur_txt = self.api_key_var.get()
                rem_txt = cur_txt[:sel_first] + cur_txt[sel_last:]
                existing_keys = parse_api_keys(rem_txt)
            except tk.TclError:
                existing_keys = parse_api_keys(self.api_key_var.get())
        else:
            existing_keys = parse_api_keys(self.api_key_var.get())

        merged = parse_api_keys(existing_keys + pasted_keys)
        if not existing_keys:
            self._set_pool_multiline_and_sync_entry(clip)
        else:
            self._set_pool_multiline_and_sync_entry("\n".join(merged))
        self._save_settings()
        self._append_log(f"已从剪贴板粘贴多行密钥，当前密钥池共 {len(merged)} 个不重复 Key。", target_tab="main")
        return "break"

    def _open_key_pool_dialog(self):
        if self.settings_key_editor is not None and self.settings_key_editor.winfo_exists():
            self._on_settings_key_editor_modified()
        init_txt = self._pool_multiline_text.strip() or "\n".join(self._get_all_keys_list())

        def _on_saved(new_raw_txt: str, new_rot_label: str):
            self.rotation_label.set(new_rot_label)
            self._set_pool_multiline_and_sync_entry(new_raw_txt)
            self._save_settings()
            cnt = len(self._get_all_keys_list())
            status_txt = f"✅ 密钥池已同步保存：当前共 {cnt} 个 API Key | 通道：{self.api_mode_label.get()} | 策略：{new_rot_label}"
            self.settings_save_status_var.set(status_txt)
            if hasattr(self, "settings_status_lbl"):
                self.settings_status_lbl.configure(foreground="#15803d")
            self._append_log(status_txt, target_tab=self.active_tab_key)

        ApiKeyPoolDialog(
            self.root,
            initial_raw_text=init_txt,
            rotation_label_var=self.rotation_label,
            model_id=self._get_model_id(),
            api_mode=self._get_api_mode_code(),
            on_save_cb=_on_saved,
            api_mode_label_var=self.api_mode_label,
            remember_key_var=self.remember_key_var,
        )

    def _open_lang_manager(self):
        loaded = load_languages()
        fav_set = {c.upper() for c in self.favorite_langs if c}
        for e in loaded:
            if e.get("favorite"):
                fav_set.add(str(e.get("code", "")).upper())
            elif str(e.get("code", "")).upper() in fav_set:
                e["favorite"] = True
        self.languages = loaded

        def _on_saved(updated_list: list, selected_code=None):
            self.languages = [dict(x) for x in updated_list]
            self.favorite_langs = [
                str(e.get("code", "")).strip().upper()
                for e in self.languages
                if e.get("favorite") and str(e.get("code", "")).strip()
            ]
            if selected_code:
                self.recent_langs = record_recent_language(selected_code, self.recent_langs, max_items=5)
            self._refresh_all_lang_combos()
            if selected_code:
                disp = self._code_to_combo_display(selected_code)
                self.lang_var.set(disp)
                self.rc_lang_var.set(disp)
                self.fa_lang_var.set(disp)
                self.wc_lang_var.set(disp)
                self.fel_lang_var.set(disp)
                self._fel_auto_sync_prefix(force=True)
            self._save_settings()
            self._wc_refresh_previews()
            self._fel_refresh_previews()
            self._append_log(
                f"✅ 语种与标准字体库已更新：共 {len(self.languages)} 个语种（常用置顶 {len(self.favorite_langs)} 个）。",
                target_tab=self.active_tab_key,
            )

        cur_code = "AUTO"
        if self.active_tab_key == "fel":
            cur_code = self._get_fel_lang_code()
        elif self.active_tab_key == "recolor":
            cur_code = self._get_rc_lang_code()
        elif self.active_tab_key == "fa":
            cur_code = self._get_fa_lang_code()
        elif self.active_tab_key == "wc":
            cur_code = self._get_wc_lang_code()
        else:
            cur_code = self._get_selected_lang_code()

        LanguageManagerDialog(
            self.root,
            self.languages,
            _on_saved,
            favorite_codes=self.favorite_langs,
            initial_code=cur_code,
        )

    def _clear_log(self):
        self.log_text.delete("1.0", tk.END)

    def _any_task_running(self) -> bool:
        if bool(getattr(self, "is_running", False)):
            return True
        return any(
            bool(getattr(getattr(self, _pa, None), "_running", False))
            for _pa in (
                "ingest_panel",
                "hymn_rev_panel",
                "hymn_ingest_panel",
                "movie_panel",
                "quality_panel",
                "foreign_mix_panel",
                "book_update_panel",
            )
        )

    def _on_clear_all_caches(self):
        if self._any_task_running():
            messagebox.showwarning("任务执行中", "当前正在后台处理文稿，请等待任务完成后再点击「清理缓存」。")
            return

        cleared_items: list[str] = []
        try:
            import library_index as _li_mod
            mem_cnt = len(getattr(_li_mod, "_MEM_INDEX_CACHE", {}))
            if hasattr(_li_mod, "_MEM_INDEX_CACHE"):
                _li_mod._MEM_INDEX_CACHE.clear()
            cleared_items.append(f"总库内存索引 ({mem_cnt} 项)")
        except Exception:
            pass

        try:
            import full_article_processor as _fap_mod
            for cache_attr in ("_MASTER_MEM_CACHE", "_MEM_MASTER_CACHE"):
                if hasattr(_fap_mod, cache_attr) and isinstance(getattr(_fap_mod, cache_attr), dict):
                    getattr(_fap_mod, cache_attr).clear()
        except Exception:
            pass

        try:
            import quote_checker as _sm_mod
            if hasattr(_sm_mod, "_LIB_INDEX_CACHE") and isinstance(_sm_mod._LIB_INDEX_CACHE, dict):
                _sm_mod._LIB_INDEX_CACHE.clear()
        except Exception:
            pass

        try:
            cleanup_stale_ephemeral_workdirs(max_age_seconds=0)
            cleared_items.append("临时工作目录")
        except Exception:
            pass

        # Clear inspect cache & reset all task tabs completely to prevent cross-document mixing
        self._fel_inspect_cache.clear()
        had_files = (
            len(self.rc_files)
            + len(self.fel_files)
            + len(self.dd_files)
            + len(self.wc_files)
            + len(self.sm_direct_files)
        )
        for tk_reset in (
            "main",
            "recolor",
            "fa",
            "dd",
            "ingest",
            "wc",
            "fel",
            "quote_check",
            "typeset",
            "book_update",
            "hymn_rev",
            "hymn_ingest",
            "movie_suite",
            "quality_suite",
            "foreign_mix",
        ):
            self._reset_tab_state(tk_reset)
        cleared_items.append(f"全部板块输入路径与文档列表 ({had_files} 份)")

        msg = "🧹 已一键清理：" + "、".join(cleared_items) + "。"
        self._append_log(msg, target_tab=self.active_tab_key)
        messagebox.showinfo("缓存清理完成", msg + "\n\n（API 密钥池与系统语种设置已安全保留）")

    def _toggle_key_visibility(self):
        if self.key_entry is not None:
            self.key_entry.configure(show="" if self.show_key_var.get() else "•")

    def _browse_input(self):
        ps = filedialog.askopenfilenames(
            title="选择待整理 Word 文档（可按住 Ctrl/Shift 多选）",
            filetypes=[("Word 文档", "*.docx")],
        )
        if ps:
            self._consume_tab_autoclear("main")
            if len(ps) == 1:
                self.input_docx_var.set(ps[0])
                if not self.output_dir_var.get().strip():
                    self.output_dir_var.set(str(Path(ps[0]).parent))
                self._append_log(f"📥 已选择【待整理文档】：{ps[0]}", target_tab="main")
            else:
                self.input_docx_var.set(" ; ".join(ps))
                if not self.output_dir_var.get().strip():
                    self.output_dir_var.set(str(Path(ps[0]).parent / "零散改点整理输出"))
                self._append_log(f"📥 已批量选择 {len(ps)} 份【待整理文档】", target_tab="main")
            self._save_settings()

    def _browse_input_dir(self):
        d = filedialog.askdirectory(title="选择包含待整理 .docx 文档的文件夹")
        if d:
            self._consume_tab_autoclear("main")
            d_p = Path(d).resolve()
            cnt = len(resolve_sc1_input_docx_list(d_p)) if callable(resolve_sc1_input_docx_list) else len(self._extract_docx_from_paths([d_p]))
            self.input_docx_var.set(str(d_p))
            if not self.output_dir_var.get().strip():
                self.output_dir_var.set(str(d_p.parent / f"{d_p.name}_整理输出"))
            self._save_settings()
            self._append_log(f"📥 已选择【待整理文件夹】：{d_p}（共识别到 {cnt} 份 .docx 文档）", target_tab="main")
            self.stage_var.set(f"📥 已载入待整理文件夹：{d_p.name}（共 {cnt} 份文档）")

    def _browse_library(self):
        d = filedialog.askdirectory(title="选择对应语种多卷总库文件夹")
        if d:
            self._consume_tab_autoclear("main")
            self.library_dir_var.set(d)
            self._save_settings()
            self._warm_library_index_async(d, target_tab="main")

    def _browse_output(self):
        d = filedialog.askdirectory(title="选择输出保存文件夹")
        if d:
            self._consume_tab_autoclear("main")
            self.output_dir_var.set(d)
            self._save_settings()

    def _open_output_dir(self):
        d = self.output_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择真实存在的输出文件夹目录。")

    def _log(self, msg: str, target_tab: str | None = None):
        tab = target_tab or (self._running_tab_key if self.is_running else self.active_tab_key)
        self.log_queue.put(("log", (msg, tab)))

    def _progress(self, pct: float, stage: str):
        self.log_queue.put(("progress", (pct, stage, self._running_tab_key)))

    def _format_pct_timer(self) -> str:
        pct_i = int(round(max(0.0, min(100.0, self.current_pct))))
        if self.task_start_ts > 0:
            elapsed = max(0, int(time.time() - self.task_start_ts))
            mm, ss = divmod(elapsed, 60)
            return f"{pct_i:3d}%  |  已耗时 {mm:02d}:{ss:02d}"
        return f"{pct_i}%"

    def _get_tab_status_widgets(self, tab_key: str):
        mapping = {
            "main": (self.progress_var, self.stage_var, self.stage_lbl, self.pct_timer_var),
            "recolor": (self.rc_progress_var, self.rc_stage_var, self.rc_stage_lbl, self.rc_pct_timer_var),
            "fa": (self.fa_progress_var, self.fa_stage_var, self.fa_stage_lbl, self.fa_pct_timer_var),
            "dd": (self.dd_progress_var, self.dd_stage_var, self.dd_stage_lbl, self.dd_pct_timer_var),
            "fel": (self.fel_progress_var, self.fel_stage_var, self.fel_stage_lbl, self.fel_pct_timer_var),
            "quote_check": (self.sm_progress_var, self.sm_stage_var, self.sm_stage_lbl, self.sm_pct_timer_var),
            "typeset": (self.ts_progress_var, self.ts_stage_var, self.ts_stage_lbl, self.ts_pct_timer_var),
        }
        return mapping.get(tab_key, mapping["main"])

    def _tick_elapsed_timer(self):
        if self._closing or not self.root.winfo_exists():
            return
        try:
            if self.is_running and self.task_start_ts > 0:
                fmt = self._format_pct_timer()
                _pvar, _svar, _slbl, tvar = self._get_tab_status_widgets(self._running_tab_key)
                tvar.set(fmt)
        except Exception:
            pass
        finally:
            if not self._closing and self.root.winfo_exists():
                self._timer_after_id = self.root.after(500, self._tick_elapsed_timer)

    # ---------------- Concise Completion Popups (detail goes to the main log panel) ----------------

    _APP_LOG_ATTRS = {
        "main": "log_text",
        "recolor": "rc_log_text",
        "fa": "fa_log_text",
        "dd": "dd_log_text",
        "wc": "wc_log_text",
        "fel": "fel_log_text",
        "quote_check": "sm_log_text",
        "typeset": "ts_log_text",
    }
    _PANEL_TAB_ATTRS = {
        "ingest": "ingest_panel",
        "book_update": "book_update_panel",
        "hymn_rev": "hymn_rev_panel",
        "hymn_ingest": "hymn_ingest_panel",
        "movie_suite": "movie_panel",
        "quality_suite": "quality_panel",
        "foreign_mix": "foreign_mix_panel",
    }
    POPUP_MAX_LINES = 6
    POPUP_MAX_CHARS = 420
    POPUP_KEEP_LINES = 4

    def _read_tab_log_text(self, tab_key: str | None) -> str:
        tw = None
        if tab_key in self._PANEL_TAB_ATTRS:
            tw = getattr(getattr(self, self._PANEL_TAB_ATTRS[tab_key], None), "log_box", None)
        else:
            tw = getattr(self, self._APP_LOG_ATTRS.get(tab_key or "main", "log_text"), None)
        if tw is None:
            return ""
        try:
            return str(tw.get("1.0", "end-1c"))
        except Exception:
            return ""

    def _append_log_any_tab(self, msg: str, tab_key: str | None) -> None:
        if tab_key in self._PANEL_TAB_ATTRS:
            panel = getattr(self, self._PANEL_TAB_ATTRS[tab_key], None)
            fn = getattr(panel, "_append_log", None)
            if callable(fn):
                try:
                    fn(msg)
                    return
                except Exception:
                    pass
        self._append_log(msg, target_tab=tab_key if tab_key in self._APP_LOG_ATTRS else "main")

    def _condense_popup_text(self, title: str, text: str, tab_key: str | None = None) -> str:
        """
        Keep popups to at most ~4 short lines (idempotent if called more than once). Any detail lines
        that are not already present in the tab's「实时处理日志」are appended there, so long output lists
        never overflow the screen (macOS `messagebox` dialogs that grow taller than the display cannot be closed).
        """
        txt = str(text or "")
        if "已写入主窗口「实时处理日志」" in txt:
            return txt
        lines = txt.splitlines()
        if len(lines) <= self.POPUP_MAX_LINES and len(txt) <= self.POPUP_MAX_CHARS:
            return txt
        tab = tab_key or getattr(self, "active_tab_key", "main") or "main"
        non_empty = [ln for ln in lines if ln.strip()]
        keep: list[str] = []
        for ln in non_empty[: self.POPUP_KEEP_LINES]:
            s = ln.strip()
            keep.append(s if len(s) <= 84 else s[:82] + "…")
        omitted = max(0, len(non_empty) - len(keep))
        try:
            existing = self._read_tab_log_text(tab)
            missing = [ln for ln in non_empty if ln.strip() and ln.strip() not in existing]
            if missing:
                self._append_log_any_tab(f"📋 【{title or '提示'}】完整明细：\n" + "\n".join(missing), tab)
        except Exception:
            pass
        tail = (
            f"……（其余 {omitted} 行明细已写入主窗口「实时处理日志」，可在日志中查看/复制）"
            if omitted
            else "（完整内容已写入主窗口「实时处理日志」）"
        )
        return "\n".join(keep) + "\n" + tail

    def _install_popup_overflow_guard(self) -> None:
        """Clamp every `messagebox` dialog (all tabs, all panels, all platforms)."""
        if getattr(messagebox, "_srt_overflow_guard", False):
            return
        for fn_name in ("showinfo", "showwarning", "showerror", "askyesno", "askokcancel"):
            orig = getattr(messagebox, fn_name, None)
            if not callable(orig):
                continue

            def _make(orig_fn):
                def _guarded(title=None, message=None, **kw):
                    if message is not None:
                        try:
                            message = self._condense_popup_text(str(title or ""), str(message), tab_key=None)
                        except Exception:
                            pass
                    return orig_fn(title, message, **kw)

                _guarded.__wrapped__ = orig_fn  # type: ignore[attr-defined]
                return _guarded

            setattr(messagebox, fn_name, _make(orig))
        try:
            messagebox._srt_overflow_guard = True  # type: ignore[attr-defined]
        except Exception:
            pass

    def _append_log(self, msg: str, target_tab: str | None = None):
        if not msg:
            return
        safe_msg = redact_secrets(msg, extra_secret=self._get_all_keys_list())
        stripped = safe_msg.lstrip("\n")

        tab_log_map = {
            "main": getattr(self, "log_text", None),
            "recolor": getattr(self, "rc_log_text", None),
            "fa": getattr(self, "fa_log_text", None),
            "dd": getattr(self, "dd_log_text", None),
            "wc": getattr(self, "wc_log_text", None),
            "fel": getattr(self, "fel_log_text", None),
            "quote_check": getattr(self, "sm_log_text", None),
            "typeset": getattr(self, "ts_log_text", None),
        }
        chosen = tab_log_map.get(target_tab or "main") or getattr(self, "log_text", None)
        widgets = [w for w in [chosen] if w is not None]

        if stripped.startswith("=" * 10):
            for tw in widgets:
                tw.insert(tk.END, "\n" + stripped + "\n", "dim")
                tw.see(tk.END)
            return

        ts = datetime.now().strftime("%H:%M:%S")
        tag = None
        lead = stripped.lstrip()
        if any(k in stripped for k in ("▶", "⚡", "ℹ️", "🔎")):
            tag = "header"
        elif any(k in stripped for k in ("✅", "🎉", "📚", "Successfully aligned", "Final Document Saved")):
            tag = "ok"
        elif lead.startswith("⚠️") or any(k in stripped for k in ("↻", "⏳")):
            tag = "retry"
        elif any(k in stripped for k in ("❌", "ERROR", "失败", "出错", "中止")):
            tag = "err"
        elif any(k in stripped for k in ("⚠️", "提示", "提醒", "跳过")):
            tag = "retry"

        line = f"[{ts}] {stripped}\n"
        for tw in widgets:
            if tag:
                tw.insert(tk.END, line, tag)
            else:
                tw.insert(tk.END, line)
            tw.see(tk.END)

    def _poll_log_queue(self):
        try:
            while True:
                try:
                    item = self.log_queue.get_nowait()
                except queue.Empty:
                    break

                try:
                    kind = item[0]
                    payload = item[1] if len(item) == 2 else item[1:]
                    all_secs = self._get_all_keys_list()

                    if kind == "log":
                        if isinstance(payload, tuple) and len(payload) == 2:
                            m_txt, t_key = payload
                            self._append_log(str(m_txt), target_tab=t_key)
                        else:
                            self._append_log(str(payload))
                    elif kind == "progress":
                        if len(payload) == 3:
                            pct, stage_text, t_key = payload
                        else:
                            pct, stage_text = payload
                            t_key = self._running_tab_key
                        self.current_pct = max(0.0, min(100.0, float(pct)))
                        pvar, svar, _slbl, tvar = self._get_tab_status_widgets(t_key)
                        pvar.set(self.current_pct)
                        disp_stage = (
                            f"⏳ {stage_text}" if self.is_running and self.current_pct < 100 else f"✅ {stage_text}"
                        )
                        svar.set(disp_stage)
                        tvar.set(self._format_pct_timer())
                    elif kind == "done":
                        if len(payload) == 3:
                            ok_flag, final_stage, t_key = payload
                        else:
                            ok_flag, final_stage = payload
                            t_key = self._running_tab_key
                        self._set_running(False, ok=ok_flag, final_stage=final_stage, tab_key=t_key)
                    elif kind == "fa_disambiguate":
                        ambiguous_list, resolved_cnt, holder, done_ev = payload
                        try:
                            dlg = AmbiguousArticleDialog(self.root, ambiguous_list, resolved_count=resolved_cnt)
                            self.root.wait_window(dlg)
                            holder["selected"] = dlg.selected_candidates
                            holder["cancelled"] = dlg.cancelled
                        finally:
                            done_ev.set()
                    elif kind == "dd_mark_done":
                        dup_cnt = int(payload)
                        st_lbl = "✅ 已完成查重" if dup_cnt == 0 else f"✅ 已查重(共 {dup_cnt} 处重复)"
                        smap = {os.path.normcase(str(Path(x))): st_lbl for x in self.dd_files}
                        self._dd_refresh_tree(status_map=smap)
                    elif kind == "rc_mark_done":
                        tot_rv_done, tot_up_done = payload
                        st_lbl = f"✅ 已同步 (RV {tot_rv_done}, UP {tot_up_done})"
                        smap = {os.path.normcase(str(Path(x))): st_lbl for x in self.rc_files}
                        self._rc_refresh_tree(status_map=smap)
                    elif kind == "record_recent_lang":
                        self._record_recent_lang_and_refresh(str(payload), save=True)
                    elif kind == "settings_status":
                        st_txt, st_color = payload
                        self.settings_save_status_var.set(str(st_txt))
                        if hasattr(self, "settings_status_lbl"):
                            self.settings_status_lbl.configure(foreground=str(st_color))
                    elif kind == "models_refreshed":
                        new_models, status_msg = payload
                        self.dynamic_models = list(new_models)
                        if hasattr(self, "settings_model_cb") and self.settings_model_cb is not None:
                            self.settings_model_cb.configure(values=[m[0] for m in self.dynamic_models])
                        cur_mid = self._get_model_id()
                        matched_disp = next((d for d, m in self.dynamic_models if m == cur_mid), "")
                        if matched_disp:
                            self.model_label.set(matched_disp)
                        elif self.dynamic_models:
                            self.model_label.set(self.dynamic_models[0][0])
                        self._save_settings()
                        self.settings_save_status_var.set(f"✅ {status_msg}")
                        if hasattr(self, "settings_status_lbl"):
                            self.settings_status_lbl.configure(foreground="#15803d")
                    elif kind == "update_available":
                        if isinstance(payload, dict) and payload.get("has_update"):
                            self._show_update_banner(payload)
                    elif kind == "net_health_result":
                        net_info, want_popup = payload
                        self._apply_net_indicator_visual(net_info)
                        if want_popup:
                            st_k = str(net_info.get("state") or "")
                            det_txt = str(net_info.get("detail") or "")
                            if st_k == "ok":
                                messagebox.showinfo("网络连通性诊断", det_txt)
                            else:
                                go_cfg = messagebox.askyesno(
                                    "网络连接异常诊断",
                                    det_txt + "\n\n是否前往「系统设置」检查或填写本地网络代理端口？",
                                )
                                if go_cfg:
                                    self._switch_tab("settings")
                    elif kind == "popup_info":
                        title, text = payload[0], payload[1]
                        p_tab = payload[2] if len(payload) > 2 else getattr(self, "_running_tab_key", None)
                        safe_txt = redact_secrets(str(text), extra_secret=all_secs)
                        messagebox.showinfo(title, self._condense_popup_text(title, safe_txt, tab_key=p_tab))
                    elif kind == "popup_error":
                        title, text = payload[0], payload[1]
                        p_tab = payload[2] if len(payload) > 2 else getattr(self, "_running_tab_key", None)
                        safe_txt = redact_secrets(str(text), extra_secret=all_secs)
                        messagebox.showerror(title, self._condense_popup_text(title, safe_txt, tab_key=p_tab))
                except Exception as inner_ex:
                    self._append_log(f"❌ 界面队列处理异常：{_format_exception_concise(inner_ex)}")
        finally:
            if not self._closing and self.root.winfo_exists():
                self._poll_after_id = self.root.after(80, self._poll_log_queue)

    def _set_running(self, running: bool, ok: bool = True, final_stage: str = "", tab_key: str = "main"):
        self.is_running = running
        if running:
            self._running_tab_key = tab_key
        elif ok:
            self._tab_needs_autoclear.add(tab_key)
            if tab_key == "fel":
                self._fel_batch_completed = True
            elif tab_key == "dd":
                self._dd_batch_completed = True
            elif tab_key == "recolor":
                self._rc_batch_completed = True
        state = tk.DISABLED if running else tk.NORMAL
        for b in (
            self.btn_oneclick,
            self.btn_rc_run,
            self.test_btn,
            self.pool_btn,
            self.btn_refresh_input,
            self.btn_refresh_lib,
            self.btn_fa_run,
            self.fa_pool_btn,
            self.btn_fa_refresh_master,
            self.btn_fa_refresh_lib,
            self.btn_dd_run,
            self.btn_fel_run,
            getattr(self, "btn_fel_split_run", None),
            self.fel_pool_btn,
            self.btn_sm_run,
            self.btn_sm_refresh_lib,
            self.btn_ts_run,
            getattr(self, "btn_ts_swap", None),
            getattr(self, "btn_ts_refresh_pair", None),
            self.btn_settings_test,
            self.btn_settings_test_all,
        ):
            if b is not None:
                b.configure(state=state)

        pvar, svar, slbl, tvar = self._get_tab_status_widgets(tab_key)
        if running:
            self.task_start_ts = time.time()
            self.current_pct = 2.0
            pvar.set(2.0)
            slbl.configure(foreground="#1d4ed8")
            if final_stage:
                svar.set(f"⏳ {final_stage}")
            tvar.set(self._format_pct_timer())
        else:
            if ok:
                self.current_pct = 100.0
                pvar.set(100.0)
                slbl.configure(foreground="#15803d")
                if final_stage:
                    svar.set(f"✅ {final_stage}")
            else:
                slbl.configure(foreground="#b91c1c")
                if final_stage:
                    svar.set(f"❌ {final_stage}")
            tvar.set(self._format_pct_timer())

    def _on_refresh_models_clicked(self):
        if self.settings_key_editor is not None and self.settings_key_editor.winfo_exists():
            self._on_settings_key_editor_modified()
        self._save_settings()
        keys = self._get_all_keys_list()
        mode = self._get_api_mode_code()
        if not keys:
            messagebox.showwarning("提示", "请先在下方 API Key 池列表中粘贴至少 1 个 Gemini 或 Vertex 收费版 API Key，再加载最新模型列表。")
            return
        if not callable(fetch_available_models):
            messagebox.showerror("组件未就绪", "未找到 fetch_available_models 函数。")
            return

        if hasattr(self, "btn_refresh_models") and self.btn_refresh_models is not None:
            self.btn_refresh_models.configure(state=tk.DISABLED)
        self.settings_save_status_var.set("⏳ 正在从官方接口拉取最新可用模型列表...")
        if hasattr(self, "settings_status_lbl"):
            self.settings_status_lbl.configure(foreground="#1d4ed8")

        def _worker():
            try:
                models_list, msg = fetch_available_models(keys, api_mode=mode)
                self.log_queue.put(("models_refreshed", (models_list, msg)))
                self.log_queue.put(("popup_info", ("模型列表已更新", msg + "\n\n现可在「选择模型」下拉框中自由选择最新模型。")))
            except Exception as ex:
                friendly = _format_exception_concise(ex, keys=keys, api_related=True)
                self.log_queue.put(("settings_status", (f"❌ 加载模型列表失败：{friendly}", "#b91c1c")))
                self.log_queue.put(("popup_error", ("加载模型列表失败", friendly)))
            finally:
                if not self._closing and self.root.winfo_exists():
                    self.root.after(
                        0,
                        lambda: self.btn_refresh_models.configure(state=tk.NORMAL)
                        if getattr(self, "btn_refresh_models", None) is not None
                        else None,
                    )

        threading.Thread(target=_worker, daemon=True).start()

    def _on_test_api(self):
        if self.settings_key_editor is not None and self.settings_key_editor.winfo_exists():
            self._on_settings_key_editor_modified()
        self._save_settings()
        keys = self._get_all_keys_list()
        model = self._get_model_id()
        mode = self._get_api_mode_code()
        if not keys:
            self._switch_tab("settings")
            messagebox.showwarning("提示", "请先在「系统设置」的 API Key 池列表中填入至少 1 个 Gemini 或 Vertex API Key。")
            return

        log_tab = (
            self.active_tab_key
            if self.active_tab_key in ("main", "recolor", "fa", "dd", "fel", "quote_check", "typeset")
            else "main"
        )
        workers_n = max(1, min(6, len(keys)))
        self.settings_save_status_var.set(f"⏳ 启动 {workers_n} 线程并发测试 {len(keys)} 个 API Key（0/{len(keys)}，模型 {model}）...")
        if hasattr(self, "settings_status_lbl"):
            self.settings_status_lbl.configure(foreground="#1d4ed8")
        self._set_running(True, final_stage=f"正在并发测试 {len(keys)} 个 API Key 与模型 {model} ...", tab_key=log_tab)
        self._progress(10.0, f"正在 {workers_n} 线程并发验证密钥池（0/{len(keys)}）...")
        self._log(f"▶ 启动 {workers_n} 线程并发测试 API 密钥池（共 {len(keys)} 个 Key | 模型：{model}）...", target_tab=log_tab)

        live_counts = {"ok": 0, "rate": 0, "inv": 0}
        cnt_lock = threading.Lock()

        def _on_prog(done_i: int, tot: int, item: dict):
            with cnt_lock:
                if item.get("ok"):
                    live_counts["ok"] += 1
                elif item.get("status_kind") == "rate_limited":
                    live_counts["rate"] += 1
                elif item.get("prunable"):
                    live_counts["inv"] += 1
                ok_c, rt_c, iv_c = live_counts["ok"], live_counts["rate"], live_counts["inv"]
            pct = 10.0 + 85.0 * (done_i / max(1, tot))
            live_msg = (
                f"⏳ 并发检测中 ({done_i}/{tot})：✅可用 {ok_c} | ⚠️429受限 {rt_c} | ❌永久失效 {iv_c}"
                f" —— 最新：{item.get('masked', '')}"
            )
            self.log_queue.put(("settings_status", (live_msg, "#1d4ed8")))
            self._progress(pct, live_msg)

        def worker():
            try:
                msg = _call_compatible(
                    test_api_connection,
                    keys,
                    model,
                    mode,
                    log_fn=lambda m: self._log(m, target_tab=log_tab),
                    progress_cb=_on_prog,
                )
                self._log(f"✅ {msg}", target_tab=log_tab)
                self._trigger_network_health_check_async(show_popup=False)
                self.log_queue.put(("settings_status", (f"✅ {msg}", "#15803d")))
                self.log_queue.put(("done", (True, msg, log_tab)))
                self.log_queue.put(("popup_info", ("连接测试通过", msg)))
            except Exception as ex:
                friendly = redact_secrets(_clean_single_line_message(str(ex)), extra_secret=keys)
                self._log(f"❌ {friendly}", target_tab=log_tab)
                self._trigger_network_health_check_async(show_popup=False)
                self.log_queue.put(("settings_status", (f"❌ {friendly}", "#b91c1c")))
                self.log_queue.put(("done", (False, friendly, log_tab)))
                self.log_queue.put(("popup_error", ("API 连接检测结果", friendly)))

        threading.Thread(target=worker, daemon=True).start()


    def _on_run_oneclick(self):
        self._sc1_capture_paths_into_history(force=True)
        self._save_settings()
        inp = self.input_docx_var.get().strip()
        lib = self.library_dir_var.get().strip()
        out = self.output_dir_var.get().strip()
        if not inp or not lib or not out:
            messagebox.showwarning("提示", "请先选择【待整理文档/目录】、【对应语种总库目录】和【输出保存目录】。")
            return
        resolved_inp_files = (
            resolve_sc1_input_docx_list(inp)
            if callable(resolve_sc1_input_docx_list)
            else ([Path(inp).resolve()] if Path(inp).is_file() else [])
        )
        if not resolved_inp_files:
            messagebox.showwarning("提示", f"未在指定路径或文件夹中找到待整理的 .docx 文档：\n{inp}")
            return
        if run_oneclick_pipeline is None:
            messagebox.showerror("组件未就绪", "未找到 pipeline.run_oneclick_pipeline，请检查程序文件完整性。")
            return

        sync_master = bool(self.sc1_sync_master_var.get())
        latest_master_path = self.sc1_master_path_var.get().strip() if sync_master else ""
        if sync_master:
            mp = Path(latest_master_path) if latest_master_path else None
            if mp is None or not (mp.is_dir() or (mp.is_file() and mp.suffix.lower() == ".docx")):
                messagebox.showwarning(
                    "提示",
                    "已勾选「核对最新中英底稿」，请选择真实存在的最新中英底稿 .docx 文件或所在文件夹（或取消勾选）。",
                )
                return

        dedup_dir = self.sc1_dedup_dir_var.get().strip() if self.sc1_enable_dedup_var.get() else ""
        if self.sc1_enable_dedup_var.get() and (not dedup_dir or not Path(dedup_dir).is_dir()):
            messagebox.showwarning("提示", "已勾选关联「未入库改点包」查重，请先选择有效的未入库改点包文件夹（或取消勾选）。")
            return

        self._sync_sc1_hl_mode_vars()
        highlight_mode = self.sc1_highlight_mode_var.get() or "all_three"
        highlight_colors = highlight_mode != "revisions_only"
        hl_label = (
            "英外标色 + 中文改点下划线"
            if highlight_mode == "all_three"
            else ("仅英外标色（中文不标下划线）" if highlight_mode == "en_foreign" else "仅输出对比修订")
        )
        export_raw_trilingual = bool(self.sc1_export_raw_var.get())
        yellow_gap_words = self._get_yellow_gap_words()
        want_ai = bool(self.sc1_enable_ai_var.get())
        keys = self._get_all_keys_list()
        model = self._get_model_id()
        mode = self._get_api_mode_code()
        rot_mode = self._get_rotation_mode_code()
        lang = self._get_selected_lang_code()
        if lang and lang != "AUTO":
            self._record_recent_lang_and_refresh(lang, save=True)
        naming_mode = self.sc1_naming_mode_var.get()
        sc_kw = self.sc1_keyword_var.get().strip()
        doc_name = self.doc_name_var.get().strip() if naming_mode == "keep" else ""
        dual = self.dual_outputs_var.get()
        split_up_rv = bool(self.sc1_split_up_rv_var.get())
        balance_cols = bool(self.sc1_balance_cols_var.get())
        exclude_blue = bool(self.sc1_exclude_blue_var.get())

        auto_no_key_local = False
        if not highlight_colors:
            effective_enable_ai = False
        elif want_ai and keys:
            effective_enable_ai = True
        else:
            effective_enable_ai = False
            auto_no_key_local = bool(want_ai and not keys)

        pool = get_shared_key_pool(keys, rotation_mode=rot_mode) if (effective_enable_ai and keys) else ""

        self._set_running(True, final_stage="正在启动一键输出定稿...", tab_key="main")
        self._log("=" * 64, target_tab="main")
        if not highlight_colors:
            mode_summary = f"{hl_label}（不标黄/青高亮，免调 AI）"
        elif effective_enable_ai:
            mode_summary = f"{hl_label} | AI 辅助（模型：{model} | 密钥池：{len(keys)} 个 Key | 黄标连片 ≤{yellow_gap_words}词）"
        else:
            mode_summary = f"{hl_label} | 本地位置估算模式（免 API Key | 黄标连片 ≤{yellow_gap_words}词）"
        if exclude_blue:
            mode_summary += " | 排除英文蓝字算词"
        def_sc_name = "God's words"
        name_desc = (
            f"{def_sc_name} in {sc_kw}"
            if (naming_mode == "scattered" and sc_kw)
            else (def_sc_name if naming_mode == "scattered" else (doc_name or "原文档名"))
        )
        master_tag = f" | 核对最新底稿：{Path(latest_master_path).name}" if latest_master_path else ""
        self._log(
            f"⚡ 启动【一键输出定稿】 | {mode_summary} | 语种：{lang} | 命名：{name_desc}{master_tag}",
            target_tab="main",
        )
        if not highlight_colors:
            self._log("ℹ️ 当前为「仅输出对比修订」模式：本次仅保留第 2 列修订痕迹，不输出黄/青高亮颜色", target_tab="main")
        elif auto_no_key_local:
            self._log("ℹ️ 未填写 API Key，本次自动使用「本地位置估算模式」完成标色并导出定稿", target_tab="main")
        elif not want_ai:
            self._log("ℹ️ 已关闭 AI 辅助开关，本次使用「本地位置估算模式」离线完成标色并导出定稿", target_tab="main")

        def worker():
            try:
                res = _call_compatible(
                    run_oneclick_pipeline,
                    input_docx=inp,
                    library_dir=lib,
                    output_dir=out,
                    api_key=pool,
                    model=model,
                    api_mode=mode,
                    rotation_mode=rot_mode,
                    lang=lang,
                    doc_name=doc_name,
                    dual_outputs=dual,
                    enable_ai=effective_enable_ai,
                    naming_mode=naming_mode,
                    scattered_keyword=sc_kw,
                    balance_columns=balance_cols,
                    dedup_pkg_dir=dedup_dir,
                    date_str="",
                    latest_master_path=latest_master_path,
                    highlight_colors=highlight_colors,
                    highlight_mode=highlight_mode,
                    yellow_gap_words=yellow_gap_words,
                    export_raw_trilingual=export_raw_trilingual,
                    split_up_rv=split_up_rv,
                    exclude_blue_font=exclude_blue,
                    log_fn=lambda m: self._log(m, target_tab="main"),
                    progress_fn=self._progress,
                )
                saved_files = list(res.get("saved_files") or [])
                proc_docs = int(res.get("processed_docs_count") or 1)
                total_inp_docs = int(res.get("total_input_docs") or proc_docs)
                failed_docs = list(res.get("failed_docs") or [])
                det_lang = res.get("lang_code") or lang
                if det_lang and str(det_lang).upper() not in ("AUTO", "XX"):
                    self.log_queue.put(("record_recent_lang", str(det_lang)))
                det_disp = find_lang_display_name(det_lang, self.languages)
                used_local_fallback = bool(res.get("used_local_fallback", False))
                up_words = res.get("up_words")
                rv_words = res.get("rv_words")
                dup_cnt = int(res.get("duplicate_count") or res.get("dedup_removed_count") or 0)
                dup_rep = str(res.get("duplicate_report") or res.get("dedup_report") or "")

                files_str = "\n".join(saved_files)
                popup_files_str = (
                    "\n".join(saved_files[:14]) + f"\n...（其余 {len(saved_files) - 14} 份文件已保存在输出目录）"
                    if len(saved_files) > 14
                    else files_str
                )
                extra_notes: list[str] = []
                if failed_docs:
                    extra_notes.append("⚠️ 部分文档处理失败：\n" + "\n".join(failed_docs[:6]))
                if not highlight_colors:
                    extra_notes.append("ℹ️ 输出模式：仅保留第 2 列英文对比修订痕迹（未标记黄/青高亮）")
                elif effective_enable_ai and used_local_fallback:
                    fb_note = (
                        "⚠️ 标色说明：因 API Key 失效、额度受限或网络异常，已自动切换「本地位置估算模式」完成多列标色。"
                    )
                    self._log(fb_note, target_tab="main")
                    extra_notes.append(fb_note)
                elif not effective_enable_ai:
                    extra_notes.append("ℹ️ 标色模式：本地位置估算模式（离线大概位置标色）")

                report_alerts, rep_stage_flags = self._format_unmatched_and_neighbor_alerts(res)
                for alert_ln in report_alerts:
                    self._log(alert_ln, target_tab="main")
                    extra_notes.append(alert_ln)

                if dup_cnt > 0 or dup_rep:
                    dup_note = f"🔍 未入库包查重：已从发译者版自动剔除 {dup_cnt} 处重复段落" + (
                        f"（明细报告：{dup_rep}）" if dup_rep else ""
                    )
                    self._log(dup_note, target_tab="main")
                    extra_notes.append(dup_note)

                wc_line = ""
                if up_words is not None and rv_words is not None and highlight_colors:
                    wc_line = f"\n第 2 列合计统计：RV {rv_words} words, UP {up_words} words" if total_inp_docs > 1 else f"\n第 2 列统计：RV {rv_words} words, UP {up_words} words"

                batch_prefix = f"已整理 {proc_docs}/{total_inp_docs} 份待整理文档，" if total_inp_docs > 1 else ""
                self._log(
                    f"🎉 一键输出定稿完成！（语种：{det_disp}）{batch_prefix}共输出 {len(saved_files)} 份文件：\n{files_str}",
                    target_tab="main",
                )

                stage_flags = []
                if not highlight_colors:
                    stage_flags.append("仅修订痕迹")
                elif effective_enable_ai and used_local_fallback:
                    stage_flags.append("已自动切换本地估算标色")
                elif not effective_enable_ai:
                    stage_flags.append("本地估算标色")
                stage_flags.extend(rep_stage_flags)
                if dup_cnt > 0:
                    stage_flags.append(f"剔除 {dup_cnt} 处重复")
                if failed_docs:
                    stage_flags.append(f"失败 {len(failed_docs)} 份")
                flag_suffix = f"；{'，'.join(stage_flags)}" if stage_flags else ""

                self.log_queue.put(
                    ("done", (True, f"一键输出定稿完成！（{det_disp}，{batch_prefix}共 {len(saved_files)} 份文件{flag_suffix}）", "main"))
                )
                notes_block = ("\n\n" + "\n".join(extra_notes)) if extra_notes else ""
                self.log_queue.put(
                    (
                        "popup_info",
                        (
                            "一键输出定稿完成",
                            f"语种：{det_disp}{wc_line}\n{batch_prefix}已成功生成 {len(saved_files)} 份定稿文档：\n\n{popup_files_str}{notes_block}",
                        ),
                    )
                )
            except SystemExit as se:
                msg = f"执行中止（退出码 {se.code}）：请查看运行日志；若目标文档已在 Word 中打开请先关闭后重试。"
                self._log(f"❌ {msg}", target_tab="main")
                self.log_queue.put(("done", (False, msg, "main")))
                self.log_queue.put(("popup_error", ("执行中止", msg)))
            except Exception as ex:
                err_msg = _format_exception_concise(ex, keys=keys)
                self._log(f"❌ 执行出错：{err_msg}", target_tab="main")
                self.log_queue.put(("done", (False, f"执行出错：{err_msg}", "main")))
                self.log_queue.put(("popup_error", ("执行出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()


    def _invoke_step2_pipeline(self, **kwargs):
        """Compatible wrapper around `pipeline.run_step2_pipeline` forwarding `exclude_blue_font`."""
        if not callable(run_step2_pipeline):
            raise RuntimeError("pipeline.run_step2_pipeline 未就绪")
        kwargs.setdefault("exclude_blue_font", bool(self.sc1_exclude_blue_var.get()))
        return _call_compatible(run_step2_pipeline, **kwargs)

    _on_run_all = _on_run_oneclick

    # ---- Tab 7 (讲道稿排查神话) Methods & Runner ----

    def _sm_get_titles_list(self) -> list[str]:
        if getattr(self, "sm_titles_text", None) is None:
            return []
        raw = self.sm_titles_text.get("1.0", tk.END)
        if callable(parse_doc_titles_multiline):
            return parse_doc_titles_multiline(raw)
        return _fallback_parse_titles_multiline(raw)

    def _sm_update_summary(self):
        titles = self._sm_get_titles_list()
        f_cnt = len(self.sm_direct_files)
        self.sm_summary_var.set(f"当前共输入 {len(titles)} 个讲道稿篇名  ｜  直接选入 {f_cnt} 份讲道稿文档")

    def _sm_append_titles(self, new_titles: list[str], source_label: str = ""):
        self._consume_tab_autoclear("quote_check")
        existing = self._sm_get_titles_list()
        seen = set(existing)
        merged = list(existing)
        added = 0
        for t in new_titles:
            if t not in seen:
                seen.add(t)
                merged.append(t)
                added += 1
        self.sm_titles_text.delete("1.0", tk.END)
        if merged:
            self.sm_titles_text.insert("1.0", "\n".join(merged) + "\n")
        self._sm_update_summary()
        if source_label:
            self._append_log(f"📥 已从《{source_label}》导入 {added} 个讲道稿篇名（当前共 {len(merged)} 个）。", target_tab="quote_check")

    def _sm_import_titles_file(self):
        p = filedialog.askopenfilename(
            title="选择包含讲道稿篇目名单的 .docx 或 .txt 文档",
            filetypes=[("标题清单文档", "*.docx *.txt"), ("Word 文档", "*.docx"), ("文本文档", "*.txt")],
        )
        if not p:
            return
        try:
            titles = parse_doc_titles_file(p) if callable(parse_doc_titles_file) else _fallback_parse_titles_file(p)
            self._sm_append_titles(titles, source_label=Path(p).name)
            if not self.sm_output_dir_var.get().strip():
                self.sm_output_dir_var.set(str(Path(p).resolve().parent / "讲道稿排查神话输出"))
        except Exception as ex:
            messagebox.showerror("导入失败", _format_exception_concise(ex))

    def _sm_add_files(self):
        ps = filedialog.askopenfilenames(
            title="选择待排查的中英讲道稿 Word 文档（可多选）",
            filetypes=[("Word 文档", "*.docx")],
        )
        if not ps:
            return
        self._consume_tab_autoclear("quote_check")
        seen = {os.path.normcase(str(Path(x).resolve())) for x in self.sm_direct_files}
        added = 0
        for raw_p in ps:
            rp = Path(raw_p).resolve()
            nk = os.path.normcase(str(rp))
            if nk not in seen:
                seen.add(nk)
                self.sm_direct_files.append(str(rp))
                added += 1
        self._sm_update_summary()
        if not self.sm_output_dir_var.get().strip():
            self.sm_output_dir_var.set(str(Path(ps[0]).resolve().parent / "讲道稿排查神话输出"))
        self._append_log(f"📥 已直接添加 {added} 份讲道稿文档（当前共 {len(self.sm_direct_files)} 份）。", target_tab="quote_check")

    def _sm_add_folder(self):
        d = filedialog.askdirectory(title="选择包含待排查讲道稿的文件夹")
        if not d:
            return
        self._consume_tab_autoclear("quote_check")
        dp = Path(d).resolve()
        self.sm_search_dir_var.set(str(dp))
        if not self.sm_output_dir_var.get().strip():
            self.sm_output_dir_var.set(str(dp.parent / f"{dp.name}_排查神话输出"))
        self._append_log(f"📥 已设定【讲道稿所在文件夹】：{dp}", target_tab="quote_check")
        self.sm_stage_var.set(f"📥 已设定讲道稿文件夹：{dp.name}")

    def _sm_clear_all(self):
        self.sm_direct_files.clear()
        if getattr(self, "sm_titles_text", None) is not None:
            self.sm_titles_text.delete("1.0", tk.END)
        self._sm_update_summary()
        self.sm_stage_var.set("状态：已清空讲道稿篇目名单与直接选入列表")

    def _sm_browse_search_dir(self):
        d = filedialog.askdirectory(title="选择待搜索的讲道稿所在文件夹")
        if d:
            self._consume_tab_autoclear("quote_check")
            dp = Path(d).resolve()
            self.sm_search_dir_var.set(str(dp))
            if not self.sm_output_dir_var.get().strip():
                self.sm_output_dir_var.set(str(dp.parent / "讲道稿排查神话输出"))

    def _sm_browse_lib_dir(self):
        d = filedialog.askdirectory(title="选择中英两列总库目录")
        if d:
            self._consume_tab_autoclear("quote_check")
            self.sm_lib_dir_var.set(str(Path(d).resolve()))
            self._sm_warm_lib_async(d)

    def _sm_warm_lib_async(self, lib_dir: str, force_rebuild: bool = False):
        if not callable(load_bilingual_library_index):
            return
        raw = (lib_dir or "").strip()
        if not raw or not Path(raw).is_dir():
            if force_rebuild:
                messagebox.showwarning("提示", "请先选择真实存在的【中英总库目录】。")
            return
        if force_rebuild and _quote_mod is not None and hasattr(_quote_mod, "_LIB_INDEX_CACHE"):
            _quote_mod._LIB_INDEX_CACHE.clear()

        def _bg():
            try:
                load_bilingual_library_index(raw, log_fn=lambda m: self._log(m, target_tab="quote_check"))
            except Exception as ex:
                self._log(f"⚠️ 预热中英总库索引异常：{_format_exception_concise(ex)}", target_tab="quote_check")

        threading.Thread(target=_bg, daemon=True).start()

    def _sm_refresh_lib_index(self):
        self._sm_warm_lib_async(self.sm_lib_dir_var.get().strip(), force_rebuild=True)

    def _sm_browse_output_dir(self):
        d = filedialog.askdirectory(title="选择讲道稿排查神话输出保存目录")
        if d:
            self._consume_tab_autoclear("quote_check")
            self.sm_output_dir_var.set(str(Path(d).resolve()))

    def _sm_open_output_dir(self):
        d = self.sm_output_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择真实存在的输出保存目录。")

    def _on_drop_sm_titles_file(self, paths: list[Path]):
        picked = [
            p.resolve()
            for p in paths
            if p.exists() and p.is_file() and p.suffix.lower() in (".docx", ".txt") and not p.name.startswith("~$")
        ]
        if not picked:
            return
        all_t: list[str] = []
        for pf in picked:
            t_sub = parse_doc_titles_file(pf) if callable(parse_doc_titles_file) else _fallback_parse_titles_file(pf)
            all_t.extend(t_sub)
        self._sm_append_titles(all_t, source_label=picked[0].name)

    def _on_drop_sm_search_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("quote_check")
            self.sm_search_dir_var.set(str(target))
            self._append_log(f"📥 已设定【讲道稿所在文件夹】：{target}", target_tab="quote_check")

    def _on_drop_sm_lib_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("quote_check")
            self.sm_lib_dir_var.set(str(target))
            self._append_log(f"📥 已设定【中英总库目录】：{target}", target_tab="quote_check")
            self._sm_warm_lib_async(str(target))

    def _on_drop_sm_output_dir(self, paths: list[Path]):
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("quote_check")
            self.sm_output_dir_var.set(str(target))
            self._append_log(f"📥 已设定【输出保存目录】：{target}", target_tab="quote_check")

    def _handle_quote_check_drop(self, paths: list[Path]):
        self._consume_tab_autoclear("quote_check")
        docx_files: list[Path] = []
        dirs: list[Path] = []
        for p in paths:
            try:
                rp = p.resolve()
                if rp.is_dir():
                    dirs.append(rp)
                elif rp.is_file() and rp.suffix.lower() == ".docx" and not rp.name.startswith("~$"):
                    docx_files.append(rp)
            except Exception:
                continue

        if docx_files:
            seen = {os.path.normcase(str(Path(x).resolve())) for x in self.sm_direct_files}
            added = 0
            for df in docx_files:
                nk = os.path.normcase(str(df))
                if nk not in seen:
                    seen.add(nk)
                    self.sm_direct_files.append(str(df))
                    added += 1
            self._sm_update_summary()
            if not self.sm_output_dir_var.get().strip():
                self.sm_output_dir_var.set(str(docx_files[0].parent / "讲道稿排查神话输出"))
            self._append_log(f"📥 已拖入 {added} 份讲道稿文档（当前共 {len(self.sm_direct_files)} 份）。", target_tab="quote_check")

        lib_kw = tuple(['神话', '总库', '七卷', '1-1-1', '中英底稿', '神话库', '定稿', '定稿库', '系列'])
        for d in dirs:
            if any(k in d.name for k in lib_kw):
                self.sm_lib_dir_var.set(str(d))
                self._append_log(f"📥 已识别并设定【中英总库目录】：{d}", target_tab="quote_check")
                self._sm_warm_lib_async(str(d))
            elif not self.sm_search_dir_var.get().strip():
                self.sm_search_dir_var.set(str(d))
                if not self.sm_output_dir_var.get().strip():
                    self.sm_output_dir_var.set(str(d.parent / f"{d.name}_排查神话输出"))
                self._append_log(f"📥 已设定【讲道稿所在文件夹】：{d}", target_tab="quote_check")
            elif not self.sm_lib_dir_var.get().strip():
                self.sm_lib_dir_var.set(str(d))
                self._append_log(f"📥 已设定【中英总库目录】：{d}", target_tab="quote_check")
                self._sm_warm_lib_async(str(d))
            else:
                self.sm_output_dir_var.set(str(d))
                self._append_log(f"📥 已设定【输出保存目录】：{d}", target_tab="quote_check")

    def _sm_update_chain_status(self):
        inputs = self._sm_sc1_resolve_inputs()
        if not inputs:
            self.sm_chain_status_var.set(
                "提示：排查完成后将自动把去重合并的「讲道稿神话摘取*.docx」接入本步骤作为中英原稿（无需手动再选）"
            )
            return
        if len(inputs) == 1:
            self.sm_chain_status_var.set(
                f"已就绪（合并摘取稿）：{Path(inputs[0]).name}  ｜  填好外文三语总库即可点「接续生成三语对比定稿」"
            )
        else:
            self.sm_chain_status_var.set(
                f"已就绪（{len(inputs)} 份单篇摘取稿）：{Path(inputs[0]).name} 等  ｜  点击「接续生成三语对比定稿」批量出稿"
            )

    def _sm_sc1_resolve_inputs(self) -> list[str]:
        mp = (self.sm_last_merged_path or "").strip()
        if mp and Path(mp).is_file():
            return [mp]
        return [p for p in self.sm_last_extracted_paths if p and Path(p).is_file()]

    def _sm_sc1_browse_lib(self):
        d = filedialog.askdirectory(title="选择外文三语总库目录（接续零散改点用）")
        if d:
            dp = str(Path(d).resolve())
            self.sm_sc1_lib_dir_var.set(dp)
            self._sc1_remember_path("library_dir", dp)
            self._warm_library_index_async(dp, target_tab="quote_check")
            self._append_log(f"📥 已设定【外文三语总库】：{dp}", target_tab="quote_check")

    def _sm_sc1_refresh_lib(self):
        self._refresh_library_index_manual(self.sm_sc1_lib_dir_var.get().strip(), target_tab="quote_check")

    def _sm_sc1_browse_out(self):
        d = filedialog.askdirectory(title="选择三语对比定稿输出目录")
        if d:
            dp = str(Path(d).resolve())
            self.sm_sc1_output_dir_var.set(dp)
            self._append_log(f"📥 已设定【三语对比定稿输出目录】：{dp}", target_tab="quote_check")

    def _sm_sc1_open_out(self):
        raw = self.sm_sc1_output_dir_var.get().strip()
        if not raw:
            base = self.sm_output_dir_var.get().strip()
            if base:
                cand = Path(base).resolve() / "三语对比定稿"
                raw = str(cand if cand.is_dir() else Path(base).resolve())
        p = Path(raw).resolve() if raw else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先运行生成或选择真实存在的输出目录。")

    def _sm_sc1_browse_dedup(self):
        d = filedialog.askdirectory(title="选择未入库改点包文件夹（查重剔除用）")
        if d:
            dp = str(Path(d).resolve())
            self.sm_sc1_enable_dedup_var.set(True)
            self.sm_sc1_dedup_dir_var.set(dp)
            self._sc1_remember_path("dedup_dir", dp)
            self._append_log(f"📥 已设定【关联未入库包查重】：{dp}", target_tab="quote_check")

    def _on_drop_sm_sc1_lib_dir(self, paths: list[Path]):
        if not paths:
            return
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.sm_sc1_lib_dir_var.set(str(target))
            self._sc1_remember_path("library_dir", str(target))
            self._warm_library_index_async(str(target), target_tab="quote_check")
            self._append_log(f"📥 已设定【外文三语总库】：{target}", target_tab="quote_check")

    def _on_drop_sm_sc1_out_dir(self, paths: list[Path]):
        if not paths:
            return
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.sm_sc1_output_dir_var.set(str(target))
            self._append_log(f"📥 已设定【三语对比定稿输出目录】：{target}", target_tab="quote_check")

    def _on_drop_sm_sc1_dedup_dir(self, paths: list[Path]):
        if not paths:
            return
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self.sm_sc1_enable_dedup_var.set(True)
            self.sm_sc1_dedup_dir_var.set(str(target))
            self._sc1_remember_path("dedup_dir", str(target))
            self._append_log(f"📥 已设定【关联未入库包查重】：{target}", target_tab="quote_check")

    def _sm_send_to_sc1(self):
        inputs = self._sm_sc1_resolve_inputs()
        if not inputs:
            messagebox.showinfo("提示", "尚未生成可载入的「讲道稿神话摘取」文档，请先运行排查神话。")
            return
        self.input_docx_var.set(inputs[0] if len(inputs) == 1 else " ; ".join(inputs))
        if self.sm_sc1_lib_dir_var.get().strip():
            self.library_dir_var.set(self.sm_sc1_lib_dir_var.get().strip())
        out_raw = self.sm_sc1_output_dir_var.get().strip()
        if out_raw:
            self.output_dir_var.set(out_raw)
        elif self.sm_output_dir_var.get().strip():
            self.output_dir_var.set(str(Path(self.sm_output_dir_var.get().strip()).resolve() / "三语对比定稿"))
        if self.sm_sc1_lang_var.get().strip():
            self.lang_var.set(self.sm_sc1_lang_var.get().strip())
        self.sc1_keyword_var.set(self.sm_sc1_keyword_var.get().strip())
        self.sc1_hl_base_var.set(self.sm_sc1_hl_base_var.get() or "mark_colors")
        self.sc1_col1_underline_var.set(bool(self.sm_sc1_col1_underline_var.get()))
        self.sc1_balance_cols_var.set(bool(self.sm_sc1_balance_cols_var.get()))
        self.dual_outputs_var.set(bool(self.sm_sc1_dual_outputs_var.get()))
        self.sc1_split_up_rv_var.set(bool(self.sm_sc1_split_up_rv_var.get()))
        self.sc1_export_raw_var.set(bool(self.sm_sc1_export_raw_var.get()))
        self.sc1_exclude_blue_var.set(bool(self.sm_sc1_exclude_blue_var.get()))
        self.sc1_enable_dedup_var.set(bool(self.sm_sc1_enable_dedup_var.get()))
        self.sc1_dedup_dir_var.set(self.sm_sc1_dedup_dir_var.get().strip())
        self._switch_tab("main")
        self._append_log(
            f"📥 已从「讲道稿排查神话」载入 {len(inputs)} 份去重合并摘取稿到零散改点整理。",
            target_tab="main",
        )

    def _sm_execute_chain_sc1_sync(
        self,
        sc1_inputs: list[str],
        sc1_lib: str,
        sc1_out: str,
        *,
        prog_start: float = 0.0,
        prog_span: float = 100.0,
    ) -> dict:
        if run_oneclick_pipeline is None:
            raise RuntimeError("未找到 pipeline.run_oneclick_pipeline，请检查程序文件完整性。")
        Path(sc1_out).mkdir(parents=True, exist_ok=True)
        want_ai = bool(self.sm_enable_ai_var.get())
        keys = self._get_all_keys_list()
        model = self._get_model_id()
        api_mode = self._get_api_mode_code()
        rot_mode = self._get_rotation_mode_code()
        hl_base = self.sm_sc1_hl_base_var.get() or "mark_colors"
        highlight_colors = hl_base != "revisions_only"
        col1_underline = bool(self.sm_sc1_col1_underline_var.get())
        highlight_mode = "revisions_only" if not highlight_colors else ("all_three" if col1_underline else "col23_only")
        effective_enable_ai = bool(highlight_colors and want_ai and keys)
        pool = get_shared_key_pool(keys, rotation_mode=rot_mode) if effective_enable_ai else ""
        lang = _resolve_combo_code(self.sm_sc1_lang_var.get(), self.languages) or "AUTO"
        if lang and lang != "AUTO":
            self.log_queue.put(("record_recent_lang", str(lang)))
        sc_kw = self.sm_sc1_keyword_var.get().strip()
        dedup_dir = self.sm_sc1_dedup_dir_var.get().strip() if self.sm_sc1_enable_dedup_var.get() else ""
        yellow_gap_words = self._get_yellow_gap_words()
        dt_str = self.sm_date_var.get().strip()

        def _scaled_prog(pct: float, msg: str):
            p = prog_start + (max(0.0, min(100.0, float(pct))) / 100.0) * prog_span
            self._progress(p, f"[接续零散改点] {msg}")

        self._log("-" * 64, target_tab="quote_check")
        self._log(
            f"⚡ [步骤 3：接续零散改点] 输入：{len(sc1_inputs)} 份（{Path(sc1_inputs[0]).name}）｜ 外文总库：{Path(sc1_lib).name} ｜ 语种：{lang}",
            target_tab="quote_check",
        )
        res = _call_compatible(
            run_oneclick_pipeline,
            input_docx=sc1_inputs[0] if len(sc1_inputs) == 1 else sc1_inputs,
            library_dir=sc1_lib,
            output_dir=sc1_out,
            api_key=pool,
            model=model,
            api_mode=api_mode,
            rotation_mode=rot_mode,
            lang=lang,
            doc_name="",
            dual_outputs=bool(self.sm_sc1_dual_outputs_var.get()),
            enable_ai=effective_enable_ai,
            naming_mode="scattered",
            scattered_keyword=sc_kw,
            balance_columns=bool(self.sm_sc1_balance_cols_var.get()),
            dedup_pkg_dir=dedup_dir,
            date_str=dt_str,
            highlight_colors=highlight_colors,
            highlight_mode=highlight_mode,
            yellow_gap_words=yellow_gap_words,
            export_raw_trilingual=bool(self.sm_sc1_export_raw_var.get()),
            split_up_rv=bool(self.sm_sc1_split_up_rv_var.get()),
            exclude_blue_font=bool(self.sm_sc1_exclude_blue_var.get()),
            log_fn=lambda m: self._log(m, target_tab="quote_check"),
            progress_fn=_scaled_prog,
        )
        det_lang = res.get("lang_code") or lang
        if det_lang and str(det_lang).upper() not in ("AUTO", "XX"):
            self.log_queue.put(("record_recent_lang", str(det_lang)))
        return res

    def _on_run_sm_chain_sc1(self):
        sc1_inputs = self._sm_sc1_resolve_inputs()
        if not sc1_inputs:
            messagebox.showwarning("提示", "尚未找到待接续的「讲道稿神话摘取*.docx」，请先运行排查神话。")
            return
        sc1_lib = self.sm_sc1_lib_dir_var.get().strip()
        if not sc1_lib or not Path(sc1_lib).exists():
            messagebox.showwarning("提示", "请先在步骤 3 选择真实存在的【外文三语总库】目录。")
            return
        if self.sm_sc1_enable_dedup_var.get():
            dd_dir = self.sm_sc1_dedup_dir_var.get().strip()
            if not dd_dir or not Path(dd_dir).is_dir():
                messagebox.showwarning("提示", "已勾选【关联未入库包查重】，请选择真实存在的未入库改点包文件夹。")
                return
        sc1_out = self.sm_sc1_output_dir_var.get().strip()
        if not sc1_out:
            base_out = self.sm_output_dir_var.get().strip() or str(Path(sc1_inputs[0]).parent)
            sc1_out = str(Path(base_out).resolve() / "三语对比定稿")
            self.sm_sc1_output_dir_var.set(sc1_out)
        self._sc1_remember_path("library_dir", sc1_lib)
        if self.sm_sc1_enable_dedup_var.get():
            self._sc1_remember_path("dedup_dir", self.sm_sc1_dedup_dir_var.get().strip())

        self._set_running(True, final_stage="正在接续执行零散改点生成三语对比定稿...", tab_key="quote_check")
        keys = self._get_all_keys_list()

        def worker():
            try:
                res2 = self._sm_execute_chain_sc1_sync(sc1_inputs, sc1_lib, sc1_out, prog_start=0.0, prog_span=100.0)
                saved2 = list(res2.get("saved_files") or [])
                up_w = res2.get("up_words")
                rv_w = res2.get("rv_words")
                dup_cnt = int(res2.get("duplicate_count") or res2.get("dedup_removed_count") or 0)
                word_tag = f"（UP {up_w} 词 / RV {rv_w} 词）" if (up_w is not None and rv_w is not None) else ""
                dup_tag = f" ｜ 自动剔重 {dup_cnt} 段" if dup_cnt else ""
                summary = f"三语对比定稿生成完成！导出 {len(saved2)} 份文件{word_tag}{dup_tag}"
                files_str = "\n".join(saved2[:14]) + (f"\n...（其余 {len(saved2) - 14} 份见输出目录）" if len(saved2) > 14 else "")
                self._log(f"🎉 {summary}", target_tab="quote_check")
                self.log_queue.put(("done", (True, summary, "quote_check")))
                self.log_queue.put(("popup_info", ("接续零散改点完成", f"{summary}\n\n输出目录：{sc1_out}\n\n已生成文件：\n{files_str}")))
            except Exception as ex:
                err_msg = _format_exception_concise(ex, keys=keys)
                self._log(f"❌ 接续零散改点出错：{err_msg}", target_tab="quote_check")
                self.log_queue.put(("done", (False, f"接续零散改点出错：{err_msg}", "quote_check")))
                self.log_queue.put(("popup_error", ("接续零散改点出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_run_quote_checker(self):
        if not callable(run_doc_quotes_pipeline):
            messagebox.showerror("组件未就绪", "未找到 quote_checker.run_doc_quotes_pipeline 模块。")
            return
        titles = self._sm_get_titles_list()
        search_dir = self.sm_search_dir_var.get().strip()
        direct_files = list(self.sm_direct_files)
        lib_dir = self.sm_lib_dir_var.get().strip()
        out_dir = self.sm_output_dir_var.get().strip()
        out_mode = self.sm_output_mode_var.get() or "merged"
        dt_str = self.sm_date_var.get().strip()
        chain_sc1 = bool(self.sm_chain_sc1_var.get())
        sc1_lib = self.sm_sc1_lib_dir_var.get().strip()
        sc1_out = self.sm_sc1_output_dir_var.get().strip()

        if not titles and not direct_files and not search_dir:
            messagebox.showwarning("提示", "请先粘贴【讲道稿篇目名单】并选择【讲道稿所在文件夹】，或直接拖入/选择讲道稿文档。")
            return
        if titles and not search_dir and not direct_files:
            messagebox.showwarning("提示", "已输入讲道稿篇目名单，请选择【讲道稿所在文件夹】以便自动搜索文档。")
            return
        if not lib_dir or not Path(lib_dir).exists():
            messagebox.showwarning("提示", "请选择真实存在的【中英总库目录】（两列中英 Word 总库）。")
            return
        if chain_sc1:
            if not sc1_lib or not Path(sc1_lib).exists():
                messagebox.showwarning("提示", "已开启【自动接续零散改点】，请在步骤 3 选择真实存在的【外文三语总库】目录。")
                return
            if self.sm_sc1_enable_dedup_var.get():
                dd_dir = self.sm_sc1_dedup_dir_var.get().strip()
                if not dd_dir or not Path(dd_dir).is_dir():
                    messagebox.showwarning("提示", "已勾选【关联未入库包查重】，请选择真实存在的未入库改点包文件夹。")
                    return
            self._sc1_remember_path("library_dir", sc1_lib)
            if self.sm_sc1_enable_dedup_var.get():
                self._sc1_remember_path("dedup_dir", self.sm_sc1_dedup_dir_var.get().strip())
        if not out_dir:
            base_ref = Path(search_dir) if search_dir else (Path(direct_files[0]).parent if direct_files else Path(lib_dir).parent)
            out_dir = str(base_ref / "讲道稿排查神话输出")
            self.sm_output_dir_var.set(out_dir)
        if chain_sc1 and not sc1_out:
            sc1_out = str(Path(out_dir).resolve() / "三语对比定稿")
            self.sm_sc1_output_dir_var.set(sc1_out)

        mode_label_map = {
            "merged": "汇总为一个总文档",
            "per_doc": "按讲道稿分别单独输出",
            "both": "同时输出汇总与单篇文档",
        }
        want_ai = bool(self.sm_enable_ai_var.get())
        keys = self._get_all_keys_list()
        model = self._get_model_id()
        api_mode = self._get_api_mode_code()
        rot_mode = self._get_rotation_mode_code()
        effective_enable_ai = bool(want_ai and keys)
        pool = get_shared_key_pool(keys, rotation_mode=rot_mode) if effective_enable_ai else ""
        ai_tag = (
            f"AI 精准核对（{model}，{len(keys)} 个 Key）"
            if effective_enable_ai
            else ("未填 API Key，自动高精度本地对齐" if want_ai else "本地对齐模式")
        )
        chain_tag = " ｜ 完成后自动接续零散改点" if chain_sc1 else ""

        self._set_running(True, final_stage="正在启动讲道稿排查神话...", tab_key="quote_check")
        self._log("=" * 64, target_tab="quote_check")
        self._log(
            f"⚡ 启动【讲道稿排查神话】 ｜ 篇目名单：{len(titles)} 个 ｜ 直接选入：{len(direct_files)} 份 ｜ 模式：{mode_label_map.get(out_mode, out_mode)} ｜ {ai_tag}{chain_tag}",
            target_tab="quote_check",
        )

        def _sm_prog(pct: float, msg: str):
            if chain_sc1:
                self._progress(max(0.0, min(100.0, float(pct))) * 0.5, f"[排查神话] {msg}")
            else:
                self._progress(pct, msg)

        def worker():
            try:
                res = _call_compatible(
                    run_doc_quotes_pipeline,
                    bilingual_lib_dir=lib_dir,
                    output_dir=out_dir,
                    titles_list=titles,
                    doc_search_dir=search_dir,
                    direct_doc_paths=direct_files,
                    output_mode=out_mode,
                    date_str=dt_str,
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    enable_ai=effective_enable_ai,
                    log_fn=lambda m: self._log(m, target_tab="quote_check"),
                    progress_fn=_sm_prog,
                )
                saved = list(res.get("saved_files") or [])
                merged_p = str(res.get("merged_extracted_path") or "")
                ext_list = [str(x) for x in (res.get("extracted_doc_paths") or []) if x]
                if not merged_p and not ext_list:
                    rep_p = str(res.get("report_path") or "")
                    blue_set = {str(x) for x in (res.get("blue_text_files") or [])}
                    ext_list = [p for p in saved if p != rep_p and p not in blue_set and str(p).lower().endswith(".docx")]
                self.sm_last_merged_path = merged_p
                self.sm_last_extracted_paths = ext_list
                self.root.after(0, self._sm_update_chain_status)

                s_cnt = int(res.get("doc_count") or 0)
                u_cnt = int(res.get("unique_paras_extracted") or 0)
                d_cnt = int(res.get("duplicate_paras_count") or 0)
                unm_q = int(res.get("unmatched_quotes_count") or 0)
                cls_q = int(res.get("classic_quotes_count") or 0)
                ai_adj = int(res.get("ai_adjusted_count") or 0)
                unm_t = list(res.get("unmatched_titles") or [])

                extra = []
                if cls_q:
                    extra.append(f"📖 已自动过滤圣经经文引文：{cls_q} 处（详见报告）")
                if unm_t:
                    extra.append(f"⚠️ 未找到篇目的讲道稿：{len(unm_t)} 篇（已列入报告）")
                if unm_q:
                    extra.append(f"⚠️ 未在总库匹配到的片段：{unm_q} 处（已列入报告供核对）")

                summary = (
                    f"排查完成！共排查 {s_cnt} 篇讲道稿，导出中文蓝字稿并去重摘取神话唯一段落 {u_cnt} 段"
                    f"（不同篇目跨篇重复 {d_cnt} 段"
                    + (f"，AI 校准边界 {ai_adj} 段）" if effective_enable_ai else "）")
                )
                self._log(f"🎉 {summary}", target_tab="quote_check")

                if chain_sc1:
                    sc1_inputs = [merged_p] if (merged_p and Path(merged_p).is_file()) else [p for p in ext_list if Path(p).is_file()]
                    if not sc1_inputs or u_cnt == 0:
                        warn_txt = "排查神话未摘取到可供对比的有效神话段落，已跳过接续零散改点。"
                        self._log(f"ℹ️ {warn_txt}", target_tab="quote_check")
                        extra.append(f"ℹ️ {warn_txt}")
                        files_str = "\n".join(saved[:14]) + (f"\n...（其余 {len(saved) - 14} 份见输出目录）" if len(saved) > 14 else "")
                        extra_txt = ("\n\n" + "\n".join(extra)) if extra else ""
                        self.log_queue.put(("done", (True, summary, "quote_check")))
                        self.log_queue.put(("popup_info", ("讲道稿排查神话完成", f"{summary}\n\n已生成文件：\n{files_str}{extra_txt}")))
                        return
                    res2 = self._sm_execute_chain_sc1_sync(sc1_inputs, sc1_lib, sc1_out, prog_start=50.0, prog_span=50.0)
                    saved2 = list(res2.get("saved_files") or [])
                    up_w = res2.get("up_words")
                    rv_w = res2.get("rv_words")
                    dup_cnt2 = int(res2.get("duplicate_count") or res2.get("dedup_removed_count") or 0)
                    word_tag = f"（UP {up_w} 词 / RV {rv_w} 词）" if (up_w is not None and rv_w is not None) else ""
                    dup_tag = f"，自动剔重 {dup_cnt2} 段" if dup_cnt2 else ""
                    summary_all = f"{summary}\n已自动接续零散改点生成三语对比定稿：{len(saved2)} 份{word_tag}{dup_tag}"
                    files_str2 = "\n".join(saved2[:12]) + (f"\n...（其余 {len(saved2) - 12} 份见三语对比定稿目录）" if len(saved2) > 12 else "")
                    extra_txt = ("\n\n" + "\n".join(extra)) if extra else ""
                    self._log(f"🎉 一键全流程完成！三语对比定稿已输出至：{sc1_out}", target_tab="quote_check")
                    self.log_queue.put(("done", (True, f"全流程完成！摘取 {u_cnt} 段并生成 {len(saved2)} 份对比定稿", "quote_check")))
                    self.log_queue.put(
                        (
                            "popup_info",
                            (
                                "排查神话 + 三语对比定稿完成",
                                f"{summary_all}\n\n对比定稿目录：{sc1_out}\n已生成对比定稿：\n{files_str2}{extra_txt}",
                            ),
                        )
                    )
                    return

                files_str = "\n".join(saved[:14]) + (f"\n...（其余 {len(saved) - 14} 份见输出目录）" if len(saved) > 14 else "")
                extra_txt = ("\n\n" + "\n".join(extra)) if extra else ""
                if self._sm_sc1_resolve_inputs():
                    extra_txt += "\n\n💡 下一步：合并摘取稿已自动就绪，可在页面步骤 3 直接点「接续生成三语对比定稿」！"
                self.log_queue.put(("done", (True, summary, "quote_check")))
                self.log_queue.put(
                    (
                        "popup_info",
                        (
                            "讲道稿排查神话完成",
                            f"{summary}\n\n已生成文件：\n{files_str}{extra_txt}",
                        ),
                    )
                )
            except Exception as ex:
                err_msg = _format_exception_concise(ex, keys=keys)
                self._log(f"❌ 执行出错：{err_msg}", target_tab="quote_check")
                self.log_queue.put(("done", (False, f"执行出错：{err_msg}", "quote_check")))
                self.log_queue.put(("popup_error", ("执行出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()


    # ---- Tab 8 (排版组登记改点) Methods & Runner ----

    @staticmethod
    def _ts_find_before_after_subfolders(parent_dir: Path) -> tuple[Path | None, Path | None]:
        """If `parent_dir` contains both `改前` (or `旧`) and `改后` (or `新`) subfolders, return `(before, after)`."""
        if not parent_dir.is_dir():
            return None, None
        try:
            subdirs = [
                x
                for x in sorted(parent_dir.iterdir(), key=lambda p: p.name)
                if x.is_dir()
                and not x.name.startswith((".", "~$"))
                and not any(ig in x.name for ig in ("对比稿", "输出", "结果"))
                and "output" not in x.name.lower()
            ]
        except OSError:
            return None, None

        sub_before: Path | None = None
        sub_after: Path | None = None
        for sd in subdirs:
            if sd.name == "改前":
                sub_before = sd
            elif sd.name == "改后":
                sub_after = sd
        if sub_before is None:
            for sd in subdirs:
                nm_l = sd.name.lower()
                if sd != sub_after and ("改前" in sd.name or "旧" in sd.name or "before" in nm_l):
                    sub_before = sd
                    break
        if sub_after is None:
            for sd in subdirs:
                nm_l = sd.name.lower()
                if sd != sub_before and ("改后" in sd.name or "新" in sd.name or "after" in nm_l):
                    sub_after = sd
                    break

        if sub_before is not None and sub_after is not None and sub_before != sub_after:
            return sub_before.resolve(), sub_after.resolve()
        return None, None

    def _ts_auto_default_output_dir(self, ref_parent: Path | None = None):
        if self.ts_output_dir_var.get().strip():
            return
        base_parent = ref_parent
        if base_parent is None:
            b_raw = self.ts_before_dir_var.get().strip()
            a_raw = self.ts_after_dir_var.get().strip()
            if b_raw and Path(b_raw).exists():
                base_parent = Path(b_raw).resolve().parent
            elif a_raw and Path(a_raw).exists():
                base_parent = Path(a_raw).resolve().parent
        if base_parent is not None:
            self.ts_output_dir_var.set(str(base_parent / "排版组登记改点输出"))

    def _ts_schedule_summary_refresh(self, *_args):
        if self._closing or not self.root.winfo_exists():
            return
        if self._ts_summary_after_id is not None:
            try:
                self.root.after_cancel(self._ts_summary_after_id)
            except Exception:
                pass
        self._ts_summary_after_id = self.root.after(100, self._ts_refresh_summary)

    def _ts_set_summary_visual(self, text: str, color: str = "#1d4ed8"):
        self.ts_summary_var.set(text)
        if getattr(self, "lbl_ts_summary", None) is not None:
            try:
                self.lbl_ts_summary.configure(foreground=color)
            except Exception:
                pass

    def _ts_refresh_summary(self):
        self._ts_summary_after_id = None
        _ensure_typeset_mod()
        b_raw = self.ts_before_dir_var.get().strip()
        a_raw = self.ts_after_dir_var.get().strip()
        if not b_raw and not a_raw:
            self._ts_set_summary_visual(
                "当前尚未选入文件夹  ｜  支持同时拖入「改前 + 改后」文件夹，或直接拖入包含两者的上级总文件夹",
                "#1d4ed8",
            )
            return
        if b_raw and not Path(b_raw).is_dir():
            self._ts_set_summary_visual(f"⚠️ 改前文件夹路径不存在：{b_raw}", "#b45309")
            return
        if a_raw and not Path(a_raw).is_dir():
            self._ts_set_summary_visual(f"⚠️ 改后文件夹路径不存在：{a_raw}", "#b45309")
            return
        if b_raw and not a_raw:
            self._ts_set_summary_visual(f"已选改前文件夹（{Path(b_raw).name}）  ｜  请继续拖入或选择「改后文件夹」", "#1d4ed8")
            return
        if a_raw and not b_raw:
            self._ts_set_summary_visual(f"已选改后文件夹（{Path(a_raw).name}）  ｜  请继续拖入或选择「改前文件夹」", "#1d4ed8")
            return

        bp = Path(b_raw).resolve()
        ap = Path(a_raw).resolve()
        if os.path.normcase(str(bp)) == os.path.normcase(str(ap)):
            self._ts_set_summary_visual("⚠️ 「改前文件夹」与「改后文件夹」不能为同一个目录！", "#b91c1c")
            return

        if callable(pair_typeset_folders):
            try:
                info = pair_typeset_folders(bp, ap)
                pairs = list(info.get("pairs") or [])
                unm_b = list(info.get("unmatched_before") or [])
                unm_a = list(info.get("unmatched_after") or [])
                rev = bool(info.get("suspected_reversed"))

                sec_preview = ""
                sec_labels = [
                    str(it.get("section_label") or "").strip()
                    for it in pairs
                    if isinstance(it, dict) and str(it.get("section_label") or "").strip()
                ]
                if sec_labels:
                    shown = "、".join(sec_labels[:8])
                    if len(sec_labels) > 8:
                        shown += "…"
                    sec_preview = f"（章节：{shown}）"

                msg = f"已配对 {len(pairs)} 组改前/改后文档{sec_preview}"
                if unm_b or unm_a:
                    msg += f"  ｜  ⚠️ 未配对：改前 {len(unm_b)} 份、改后 {len(unm_a)} 份"
                if rev:
                    msg += "  ｜  ⚠️ 疑似「改前/改后」顺序放反（改后文件名含“旧”），建议点击「⇄ 互换改前/改后」！"
                    self._ts_set_summary_visual(msg, "#b91c1c")
                elif not pairs or unm_b or unm_a:
                    self._ts_set_summary_visual(msg, "#b45309")
                else:
                    self._ts_set_summary_visual(f"✅ {msg}", "#15803d")
                return
            except Exception as ex:
                self._ts_set_summary_visual(f"⚠️ 配对扫描提示：{_clean_single_line_message(ex)}", "#b45309")
                return

        b_docs = [x for x in bp.glob("*.docx") if not x.name.startswith(("~$", "."))]
        a_docs = [x for x in ap.glob("*.docx") if not x.name.startswith(("~$", "."))]
        a_old = any(x.name.startswith("旧") for x in a_docs) and not any(x.name.startswith("旧") for x in b_docs)
        if a_old:
            self._ts_set_summary_visual(
                f"改前 {len(b_docs)} 份 / 改后 {len(a_docs)} 份 .docx  ｜  ⚠️ 疑似「改前/改后」放反（改后含“旧”前缀），请点击「⇄ 互换改前/改后」！",
                "#b91c1c",
            )
        else:
            self._ts_set_summary_visual(f"已选入：改前 {len(b_docs)} 份 .docx  ｜  改后 {len(a_docs)} 份 .docx", "#15803d")

    def _ts_browse_smart_or_before(self):
        d = filedialog.askdirectory(title="选择包含 改前/改后 的上级文件夹，或选择「改前文件夹」")
        if not d:
            return
        self._consume_tab_autoclear("typeset")
        dp = Path(d).resolve()
        sub_b, sub_a = self._ts_find_before_after_subfolders(dp)
        if sub_b is not None and sub_a is not None:
            self.ts_before_dir_var.set(str(sub_b))
            self.ts_after_dir_var.set(str(sub_a))
            self._ts_auto_default_output_dir(ref_parent=dp)
            self._ts_refresh_summary()
            self._append_log(f"📥 已从上级目录自动识别【改前】：{sub_b.name} 与【改后】：{sub_a.name}", target_tab="typeset")
            self.ts_stage_var.set(f"📥 已自动识别改前与改后目录：{dp.name}")
            return

        nm_l = dp.name.lower()
        if ("改后" in dp.name or "新" in dp.name or "after" in nm_l) and not ("改前" in dp.name or "旧" in dp.name):
            self.ts_after_dir_var.set(str(dp))
            self._append_log(f"📥 已设定【改后文件夹】：{dp}", target_tab="typeset")
        elif self.ts_before_dir_var.get().strip() and not self.ts_after_dir_var.get().strip():
            self.ts_after_dir_var.set(str(dp))
            self._append_log(f"📥 已设定【改后文件夹】：{dp}", target_tab="typeset")
        else:
            self.ts_before_dir_var.set(str(dp))
            self._append_log(f"📥 已设定【改前文件夹】：{dp}", target_tab="typeset")
        self._ts_auto_default_output_dir(ref_parent=dp.parent)
        self._ts_refresh_summary()

    def _ts_browse_before_dir(self):
        d = filedialog.askdirectory(title="选择「改前文件夹」（修改前的旧稿目录）")
        if d:
            self._consume_tab_autoclear("typeset")
            dp = Path(d).resolve()
            sub_b, sub_a = self._ts_find_before_after_subfolders(dp)
            if sub_b is not None and sub_a is not None and not list(dp.glob("*.docx")):
                self.ts_before_dir_var.set(str(sub_b))
                self.ts_after_dir_var.set(str(sub_a))
                self._ts_auto_default_output_dir(ref_parent=dp)
                self._append_log(f"📥 已从上级目录自动识别【改前】与【改后】：{dp}", target_tab="typeset")
            else:
                self.ts_before_dir_var.set(str(dp))
                self._ts_auto_default_output_dir(ref_parent=dp.parent)
                self._append_log(f"📥 已设定【改前文件夹】：{dp}", target_tab="typeset")
            self._ts_refresh_summary()

    def _ts_browse_after_dir(self):
        d = filedialog.askdirectory(title="选择「改后文件夹」（修改后的新稿目录）")
        if d:
            self._consume_tab_autoclear("typeset")
            dp = Path(d).resolve()
            sub_b, sub_a = self._ts_find_before_after_subfolders(dp)
            if sub_b is not None and sub_a is not None and not list(dp.glob("*.docx")):
                self.ts_before_dir_var.set(str(sub_b))
                self.ts_after_dir_var.set(str(sub_a))
                self._ts_auto_default_output_dir(ref_parent=dp)
                self._append_log(f"📥 已从上级目录自动识别【改前】与【改后】：{dp}", target_tab="typeset")
            else:
                self.ts_after_dir_var.set(str(dp))
                self._ts_auto_default_output_dir(ref_parent=dp.parent)
                self._append_log(f"📥 已设定【改后文件夹】：{dp}", target_tab="typeset")
            self._ts_refresh_summary()

    def _ts_swap_dirs(self):
        b_cur = self.ts_before_dir_var.get().strip()
        a_cur = self.ts_after_dir_var.get().strip()
        if not b_cur and not a_cur:
            return
        self.ts_before_dir_var.set(a_cur)
        self.ts_after_dir_var.set(b_cur)
        self._ts_refresh_summary()
        self._append_log("⇄ 已互换【改前文件夹】与【改后文件夹】。", target_tab="typeset")
        self.ts_stage_var.set("状态：已互换改前与改后文件夹")

    def _ts_browse_output_dir(self):
        d = filedialog.askdirectory(title="选择排版组登记改点输出保存目录")
        if d:
            self._consume_tab_autoclear("typeset")
            self.ts_output_dir_var.set(str(Path(d).resolve()))

    def _ts_open_output_dir(self):
        d = self.ts_output_dir_var.get().strip()
        p = Path(d).resolve() if d else None
        if p and p.exists() and p.is_dir():
            open_path_in_os(p)
        else:
            messagebox.showinfo("提示", "请先选择真实存在的输出保存目录（或执行一次提取自动生成目录）。")

    def _on_drop_ts_before_dir(self, paths: list[Path]):
        if not paths:
            return
        if len(paths) >= 2:
            self._handle_typeset_drop(paths)
            return
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("typeset")
            sub_b, sub_a = self._ts_find_before_after_subfolders(target)
            if sub_b is not None and sub_a is not None and not list(target.glob("*.docx")):
                self.ts_before_dir_var.set(str(sub_b))
                self.ts_after_dir_var.set(str(sub_a))
                self._ts_auto_default_output_dir(ref_parent=target)
                self._append_log(f"📥 已从上级目录同时识别【改前】与【改后】：{target}", target_tab="typeset")
            else:
                self.ts_before_dir_var.set(str(target))
                self._ts_auto_default_output_dir(ref_parent=target.parent)
                self._append_log(f"📥 已设定【改前文件夹】：{target}", target_tab="typeset")
            self._ts_refresh_summary()

    def _on_drop_ts_after_dir(self, paths: list[Path]):
        if not paths:
            return
        if len(paths) >= 2:
            self._handle_typeset_drop(paths)
            return
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("typeset")
            sub_b, sub_a = self._ts_find_before_after_subfolders(target)
            if sub_b is not None and sub_a is not None and not list(target.glob("*.docx")):
                self.ts_before_dir_var.set(str(sub_b))
                self.ts_after_dir_var.set(str(sub_a))
                self._ts_auto_default_output_dir(ref_parent=target)
                self._append_log(f"📥 已从上级目录同时识别【改前】与【改后】：{target}", target_tab="typeset")
            else:
                self.ts_after_dir_var.set(str(target))
                self._ts_auto_default_output_dir(ref_parent=target.parent)
                self._append_log(f"📥 已设定【改后文件夹】：{target}", target_tab="typeset")
            self._ts_refresh_summary()

    def _on_drop_ts_output_dir(self, paths: list[Path]):
        if not paths:
            return
        p = paths[0].resolve()
        target = p if p.is_dir() else p.parent
        if target.is_dir():
            self._consume_tab_autoclear("typeset")
            self.ts_output_dir_var.set(str(target))
            self._append_log(f"📥 已设定【输出保存目录】：{target}", target_tab="typeset")

    def _handle_typeset_drop(self, paths: list[Path]):
        self._consume_tab_autoclear("typeset")
        dirs: list[Path] = []
        seen_d: set[str] = set()
        for p in paths:
            try:
                rp = p.resolve()
                cand_d = rp if rp.is_dir() else (rp.parent if rp.is_file() else None)
                if cand_d is not None and cand_d.is_dir():
                    nk = os.path.normcase(str(cand_d))
                    if nk not in seen_d:
                        seen_d.add(nk)
                        dirs.append(cand_d)
            except Exception:
                continue

        if not dirs:
            messagebox.showinfo("拖拽提示", "请拖入「改前 / 改后」文件夹，或包含两者的上级总文件夹。")
            return

        applied: list[str] = []
        for d in dirs:
            sub_b, sub_a = self._ts_find_before_after_subfolders(d)
            if sub_b is not None and sub_a is not None:
                self.ts_before_dir_var.set(str(sub_b))
                self.ts_after_dir_var.set(str(sub_a))
                self._ts_auto_default_output_dir(ref_parent=d)
                applied.append(f"改前={sub_b.name}")
                applied.append(f"改后={sub_a.name}")
                self._append_log(
                    f"📥 已从上级总文件夹《{d.name}》自动载入【改前】：{sub_b} ｜ 【改后】：{sub_a}",
                    target_tab="typeset",
                )
                continue

            nm = d.name
            nm_l = nm.lower()
            if "输出" in nm or "output" in nm_l:
                self.ts_output_dir_var.set(str(d))
                applied.append(f"输出目录={nm}")
                self._append_log(f"📥 已设定【输出保存目录】：{d}", target_tab="typeset")
            elif ("改前" in nm or "旧" in nm or "before" in nm_l) and not ("改后" in nm or "新" in nm):
                self.ts_before_dir_var.set(str(d))
                self._ts_auto_default_output_dir(ref_parent=d.parent)
                applied.append(f"改前={nm}")
                self._append_log(f"📥 已自动识别并设定【改前文件夹】：{d}", target_tab="typeset")
            elif ("改后" in nm or "新" in nm or "after" in nm_l) and not ("改前" in nm or "旧" in nm):
                self.ts_after_dir_var.set(str(d))
                self._ts_auto_default_output_dir(ref_parent=d.parent)
                applied.append(f"改后={nm}")
                self._append_log(f"📥 已自动识别并设定【改后文件夹】：{d}", target_tab="typeset")
            else:
                docx_in_d = [x for x in d.glob("*.docx") if not x.name.startswith(("~$", "."))]
                looks_old = bool(docx_in_d) and any(x.name.startswith("旧") for x in docx_in_d)
                if looks_old and not self.ts_before_dir_var.get().strip():
                    self.ts_before_dir_var.set(str(d))
                    self._ts_auto_default_output_dir(ref_parent=d.parent)
                    applied.append(f"改前={nm}")
                    self._append_log(f"📥 已根据“旧”前缀识别并设定【改前文件夹】：{d}", target_tab="typeset")
                elif not self.ts_before_dir_var.get().strip():
                    self.ts_before_dir_var.set(str(d))
                    self._ts_auto_default_output_dir(ref_parent=d.parent)
                    applied.append(f"改前={nm}")
                    self._append_log(f"📥 已设定【改前文件夹】：{d}", target_tab="typeset")
                elif not self.ts_after_dir_var.get().strip():
                    self.ts_after_dir_var.set(str(d))
                    self._ts_auto_default_output_dir(ref_parent=d.parent)
                    applied.append(f"改后={nm}")
                    self._append_log(f"📥 已设定【改后文件夹】：{d}", target_tab="typeset")
                else:
                    self.ts_output_dir_var.set(str(d))
                    applied.append(f"输出目录={nm}")
                    self._append_log(f"📥 已设定【输出保存目录】：{d}", target_tab="typeset")

        self._ts_refresh_summary()
        if applied:
            self.ts_stage_var.set("📥 拖拽载入成功：" + "  |  ".join(applied))

    def _on_run_typeset_registrar(self):
        _ensure_typeset_mod()
        if not callable(run_typeset_registration_pipeline):
            messagebox.showerror("组件未就绪", "未找到 typeset_registrar.run_typeset_registration_pipeline 模块，请确认程序文件完整。")
            return

        before_dir = self.ts_before_dir_var.get().strip()
        after_dir = self.ts_after_dir_var.get().strip()
        out_dir = self.ts_output_dir_var.get().strip()
        scheme = self.ts_scheme_var.get().strip() or "scheme1"
        dt_str = self.ts_date_var.get().strip()

        if not before_dir or not after_dir:
            messagebox.showwarning("提示", "请先选择或拖入【改前文件夹】与【改后文件夹】（可直接拖入包含两者的上级总文件夹）。")
            return
        if not Path(before_dir).is_dir() or not Path(after_dir).is_dir():
            messagebox.showwarning("提示", "请确保【改前文件夹】与【改后文件夹】均为真实存在的目录。")
            return
        if os.path.normcase(str(Path(before_dir).resolve())) == os.path.normcase(str(Path(after_dir).resolve())):
            messagebox.showwarning("提示", "【改前文件夹】与【改后文件夹】不能是同一个目录！")
            return

        if callable(pair_typeset_folders):
            try:
                pair_chk = pair_typeset_folders(before_dir, after_dir)
            except Exception as ex:
                messagebox.showerror("配对检查失败", _format_exception_concise(ex))
                return

            if bool(pair_chk.get("suspected_reversed")):
                swap_first = messagebox.askyesno(
                    "疑似「改前 / 改后」文件夹放反提醒",
                    "检测到【改后文件夹】中的文档名带有“旧”标识，而【改前文件夹】未带，疑似「改前 / 改后」文件夹顺序放反！\n\n"
                    "• 点击【是】：先自动互换「改前 / 改后」文件夹，再继续提取登记\n"
                    "• 点击【否】：保持当前所选顺序，直接继续提取登记",
                )
                if swap_first:
                    self._ts_swap_dirs()
                    before_dir = self.ts_before_dir_var.get().strip()
                    after_dir = self.ts_after_dir_var.get().strip()
                    pair_chk = pair_typeset_folders(before_dir, after_dir)

            if not list(pair_chk.get("pairs") or []):
                messagebox.showwarning(
                    "未找到可配对文档",
                    "在所选【改前文件夹】与【改后文件夹】中未找到可一一配对的 .docx 文档，请检查两个目录内的文件名是否对应。",
                )
                return

        if not out_dir:
            self._ts_auto_default_output_dir(ref_parent=Path(before_dir).resolve().parent)
            out_dir = self.ts_output_dir_var.get().strip()

        scheme_label = (
            "方案一：按文档分项顺序登记（仅合并同文档内五号字体）"
            if scheme == "scheme1"
            else "方案二：按文档分项登记，同文档内重复改点全部合并（长句排前）"
        )
        keys = self._get_all_keys_list()
        model = self._get_model_id()
        api_mode = self._get_api_mode_code()
        rot_mode = self._get_rotation_mode_code()
        enable_ai = bool(keys)
        pool = get_shared_key_pool(keys, rotation_mode=rot_mode) if enable_ai else ""
        ai_tag = f"AI 辅助栏目识别（{model}，{len(keys)} 个 Key）" if enable_ai else "纯本地多语种栏目识别模式"

        self._set_running(True, final_stage="正在启动排版组登记改点与闭环自检...", tab_key="typeset")
        self._log("=" * 64, target_tab="typeset")
        self._log(
            f"⚡ 启动【排版组登记改点】 ｜ {scheme_label} ｜ {ai_tag}",
            target_tab="typeset",
        )

        def worker():
            try:
                res = _call_compatible(
                    run_typeset_registration_pipeline,
                    before_dir=before_dir,
                    after_dir=after_dir,
                    output_dir=out_dir,
                    scheme=scheme,
                    date_str=dt_str,
                    api_key=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rot_mode,
                    enable_ai=bool(keys),
                    log_fn=lambda m: self._log(m, target_tab="typeset"),
                    progress_fn=self._progress,
                )
                xlsx_p = str(res.get("xlsx_path") or "")
                docx_tbl_p = str(res.get("docx_table_path") or "")
                comp_files = list(res.get("comparison_files") or [])
                saved = list(res.get("saved_files") or ([p for p in (xlsx_p, docx_tbl_p) if p] + comp_files))
                paired_cnt = int(res.get("paired_count") or 0)
                changed_cnt = int(res.get("changed_doc_count") or 0)
                unchanged_docs = [str(x) for x in (res.get("unchanged_docs") or []) if str(x).strip()]
                reg_rows = int(res.get("registered_rows_count") or 0)
                wuhao_rows = int(res.get("wuhao_rows_count") or 0)
                sc_passed = bool(res.get("self_check_passed", True))
                sc_details = list(res.get("self_check_details") or [])

                if sc_passed:
                    sc_line = "✅ 自检通过：按登记表替换改前后与改后原稿 100% 完全一致"
                else:
                    bad_secs = [
                        f"{d.get('section', '')}《{d.get('doc_title', '')}》(差异 {d.get('diff_count', '?')} 处)"
                        for d in sc_details
                        if isinstance(d, dict) and not d.get("passed", True)
                    ]
                    bad_str = "、".join(bad_secs) if bad_secs else "详见运行日志"
                    sc_line = f"⚠️ 闭环自检提醒：存在未完全一致篇目（{bad_str}），请人工复核"

                unch_note = ""
                if unchanged_docs:
                    unch_note = f"（无改点篇目已在登记表标「无改点」：{', '.join(unchanged_docs)}）"

                stage_summary = (
                    f"提取完成！配对 {paired_cnt} 篇、有改点 {changed_cnt} 篇，共登记 {reg_rows} 条（五号字体 {wuhao_rows} 条） ｜ "
                    + ("自检 100% 通过" if sc_passed else "自检发现差异需复核")
                )
                self._log(f"🎉 {stage_summary}", target_tab="typeset")
                self._log(sc_line, target_tab="typeset")

                comp_block = (
                    "\n".join(comp_files[:12])
                    + (f"\n...（其余 {len(comp_files) - 12} 份见对比稿目录）" if len(comp_files) > 12 else "")
                ) if comp_files else "（本次所有文档均无改点，未生成对比稿）"

                popup_body = (
                    f"登记方案：{scheme_label}\n"
                    f"配对文档：{paired_cnt} 篇  ｜  有改点文档：{changed_cnt} 篇{unch_note}\n"
                    f"登记总条数：{reg_rows} 条（跨文档不合并；其中五号字体：{wuhao_rows} 条）\n"
                    f"{sc_line}\n\n"
                    f"📊 富文本登记表 (.xlsx，保留原稿字体/字号/颜色/加粗)：\n{xlsx_p or '（见输出目录）'}\n\n"
                    f"📄 备用 Word 版登记表 (.docx，保留原稿字体/字号/颜色/加粗)：\n{docx_tbl_p or '（见输出目录）'}\n\n"
                    f"📝 生成黄底对比稿（共 {len(comp_files)} 份）：\n{comp_block}"
                )
                self._tab_needs_autoclear.add("typeset")
                self.log_queue.put(("done", (True, stage_summary, "typeset")))
                self.log_queue.put(("popup_info", ("排版组登记改点完成", popup_body)))
            except Exception as ex:
                err_msg = _format_exception_concise(ex, keys=keys)
                self._log(f"❌ 排版组登记改点出错：{err_msg}", target_tab="typeset")
                self.log_queue.put(("done", (False, f"提取登记出错：{err_msg}", "typeset")))
                self.log_queue.put(("popup_error", ("排版组登记改点出错", err_msg)))

        threading.Thread(target=worker, daemon=True).start()


    def _on_close(self):
        self._closing = True
        self._save_settings()
        if getattr(self, "_instance_slot_owned", False):
            try:
                release_instance_slot(self.instance_no)
            except Exception:
                pass
            self._instance_slot_owned = False
        for aid in (
            self._poll_after_id,
            self._timer_after_id,
            self._upd_after_id,
            getattr(self, "_net_check_after_id", None),
            self._ts_summary_after_id,
        ):
            if aid is not None:
                try:
                    self.root.after_cancel(aid)
                except Exception:
                    pass
        if getattr(self, "web_bridge", None) is not None:
            try:
                self.web_bridge.shutdown()
            except Exception:
                pass
        try:
            self.dnd.unhook()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

    def _exit_for_update_restart(self):
        self._on_close()
        launch_new_workbench_instance()
        sys.exit(0)


def _run_frozen_self_test() -> int:
    import docx_xml_utils
    import library_index
    import step1_extract_and_diff  # noqa: F401
    import step1_render_draft  # noqa: F401
    import step2_parse_reviewed  # noqa: F401
    import step2_render_final  # noqa: F401
    import win_dnd  # noqa: F401
    from ai_client import format_friendly_api_error as _ai_friendly_err
    from ai_client import local_align_col3_spans

    if RAW_APP_VERSION != "2.4.1":
        raise RuntimeError(f"RAW_APP_VERSION expected '2.4.1', got {RAW_APP_VERSION!r}")

    is_frozen = bool(getattr(sys, "frozen", False))
    if is_frozen and hasattr(sys, "_MEIPASS"):
        meipass_res = Path(sys._MEIPASS) / "resources"
        bundled_cfg = meipass_res / "config.json"
        if not bundled_cfg.is_file():
            raise FileNotFoundError(f"Bundled config.json missing inside EXE: {bundled_cfg}")
        # Anti-false-positive guard: ensure NO .dll, .js, .html, or .icns files are unpacked into %TEMP%\_MEI*\resources
        for _forbidden in ("WebView2Loader.dll", "app_logo.icns"):
            if (meipass_res / _forbidden).exists():
                raise RuntimeError(f"Forbidden binary {_forbidden} must NOT be unpacked into _MEIPASS!")
        if (meipass_res / "web_ui").exists():
            raise RuntimeError("web_ui scripts must be served from in-memory bundle, not unpacked to _MEIPASS!")

    import web_host as _wh_test
    import web_bridge as _wb_test
    import web_ui_bundle as _wub_test
    _inlined_html = _wub_test.get_inlined_web_ui_html()
    if (
        not callable(getattr(_wh_test, "find_system_webview2_core_dll", None))
        or getattr(_wb_test, "WorkbenchWebBridge", None) is None
        or len(_inlined_html) < 50000
        or "多语种整理工作台" not in _inlined_html
    ):
        raise RuntimeError("web_host / web_bridge / web_ui_bundle self-test failed")

    if not callable(getattr(library_index, "ensure_library_index", None)):
        raise RuntimeError("library_index.ensure_library_index missing in self-test")
    _ = library_index._resolve_cache_path(Path.cwd())

    cfg = docx_xml_utils.load_config()
    if cfg.get("col2_up_highlight") != "yellow" or not cfg.get("language_code_map"):
        raise RuntimeError(f"Invalid config loaded in self-test: {cfg}")
    langs = load_languages()
    if not langs:
        raise RuntimeError("Empty language registry in self-test")

    # Verify v1.8.0 favorite + recent language prioritization & code resolution
    prio_vals = get_prioritized_combo_values(langs, recent_codes=["BG", "PL"], favorite_codes=["PL"])
    if (
        len(prio_vals) < 4
        or prio_vals[0] != AUTO_COMBO_LABEL
        or not prio_vals[1].startswith("★ PL - ")
        or not prio_vals[2].startswith("⏱ BG - ")
    ):
        raise RuntimeError(f"get_prioritized_combo_values self-test failed: {prio_vals[:5]!r}")
    if _resolve_combo_code(prio_vals[1], langs) != "PL" or _resolve_combo_code(prio_vals[2], langs) != "BG":
        raise RuntimeError("Prioritized combo code resolution self-test failed")
    rec_updated = record_recent_language("TH", ["BG", "TH", "PL"], max_items=5)
    if rec_updated[:3] != ["TH", "BG", "PL"] or record_recent_language("AUTO", rec_updated, max_items=5) != rec_updated:
        raise RuntimeError(f"record_recent_language self-test failed: {rec_updated!r}")

    pool = ApiKeyPool(["self_test_placeholder_1", "self_test_placeholder_2"])
    if len(pool) != 2:
        raise RuntimeError("ApiKeyPool self-test failed")

    # Verify cross-platform SSLContext has trusted Root CAs loaded (catches macOS frozen OpenSSL cert.pem omission!)
    _ssl_ctx_test = _ai_client_mod.create_verified_ssl_context()
    _ca_count = int(_ssl_ctx_test.cert_store_stats().get("x509_ca", 0))
    if _ca_count < 10:
        raise RuntimeError(f"create_verified_ssl_context loaded too few Root CAs ({_ca_count}) in self-test")

    # Verify format_friendly_api_error strips raw JSON & produces concise Chinese message
    friendly_sample = _ai_friendly_err(
        'HTTP 401: {"error": {"code": 401, "message": "API key not valid"}}',
        total_keys=3,
    )
    if not isinstance(friendly_sample, str) or not friendly_sample.strip() or "\n" in friendly_sample or "{" in friendly_sample:
        raise RuntimeError(f"format_friendly_api_error self-test failed: {friendly_sample!r}")

    # Verify local_align_col3_spans offline approximate Col 3 alignment
    sample_old_en = "First sentence remains untouched. Second sentence contains a local phrase update here."
    sample_col3 = "Première phrase reste intacte. Deuxième phrase contient une mise à jour locale ici."
    phrase = "local phrase update"
    c_start = sample_old_en.index(phrase)
    c_end = c_start + len(phrase)
    local_res = local_align_col3_spans(
        sample_col3,
        sample_old_en,
        [
            {
                "span_id": "r0_s0",
                "type": "up",
                "old_en_in_col3": phrase,
                "old_en_char_start": c_start,
                "old_en_char_end": c_end,
                "left_old_context": sample_old_en[:c_start],
                "right_old_context": sample_old_en[c_end:],
            }
        ],
        docx_xml_utils.find_fuzzy_substring_span,
    )
    aligned_sub = local_res.get("r0_s0", "") if isinstance(local_res, dict) else ""
    if not aligned_sub or docx_xml_utils.find_fuzzy_substring_span(sample_col3, aligned_sub) is None:
        raise RuntimeError(f"local_align_col3_spans self-test failed: {local_res!r}")

    # Verify word_counter filename parser & formatter (RV first, UP second, cleaning `( words)` & `_完整版`)
    _sc_curly = 'God’s Words'
    p1 = parse_doc_filename(f"GR_{_sc_curly}_(UP 10 words, RV 20 words)_20261114", known_codes={"GR"})
    if p1["orig_name"] != _sc_curly or p1["existing_lang"] != "GR" or not p1["had_word_count"]:
        raise RuntimeError(f"Filename parser self-test failed: {p1}")
    p2 = parse_doc_filename(
        "UA_3-4-09 100 Prepare Sufficient Good Deeds for Your Destination_( words)_20261025_完整版_(UP 440 words, RV 708 words)_20261118",
        known_codes={"UA"},
    )
    if p2["orig_name"] != "3-4-09 100 Prepare Sufficient Good Deeds for Your Destination" or p2["existing_lang"] != "UA":
        raise RuntimeError(f"Legacy suffix cleanup self-test failed: {p2}")
    fn_both = format_counted_docx_name("GR", _sc_curly, 128, 64, "20261115")
    if fn_both != f"GR_{_sc_curly}_(RV 64 words, UP 128 words)_20261115.docx":
        raise RuntimeError(f"Filename formatter (both>0, RV first) self-test failed: {fn_both}")

    # Determine whether full v1.7.0 / v1.8.0 sibling modules are present (always True in frozen EXE & merged repo)
    base_d = _app_base_dir()
    require_v17_siblings = is_frozen or (base_d / "full_article_processor.py").is_file()
    require_v18_siblings = is_frozen or (base_d / "master_sync.py").is_file()

    if require_v17_siblings:
        fn_up_only = format_counted_docx_name("GR", _sc_curly, 96, 0, "20261115")
        if fn_up_only != f"GR_{_sc_curly}_(UP 96 words)_20261115.docx":
            raise RuntimeError(f"0-word RV omission self-test failed: {fn_up_only}")
        fn_rv_only = format_counted_docx_name("GR", _sc_curly, 0, 55, "20261115")
        if fn_rv_only != f"GR_{_sc_curly}_(RV 55 words)_20261115.docx":
            raise RuntimeError(f"0-word UP omission self-test failed: {fn_rv_only}")
        fn_zero = format_counted_docx_name("GR", _sc_curly, 0, 0, "20261115")
        if fn_zero != f"GR_{_sc_curly}_20261115.docx":
            raise RuntimeError(f"0-word both-zero omission self-test failed: {fn_zero}")

        import full_article_processor as _fap_test
        import dedup_checker as _dd_test
        import updater as _upd_test
        import sheets_reader as _sr_test
        import library_ingester as _li_test
        import proofread_ingester as _pi_test
        import ingest_tab_ui as _iui_test

        if not callable(getattr(_sr_test, "parse_google_sheet_url", None)):
            raise RuntimeError("sheets_reader.parse_google_sheet_url missing in self-test")
        if not callable(getattr(_li_test, "run_library_ingestion_pipeline", None)):
            raise RuntimeError("library_ingester.run_library_ingestion_pipeline missing in self-test")
        if not callable(getattr(_pi_test, "run_proofread_ingestion_pipeline", None)):
            raise RuntimeError("proofread_ingester.run_proofread_ingestion_pipeline missing in self-test")
        if getattr(_iui_test, "IngestTabPanel", None) is None:
            raise RuntimeError("ingest_tab_ui.IngestTabPanel missing in self-test")

        # Self-test Scenario 3A comment attachment (`MarkupIdAllocator.next_id()`) & v1.9.3 core helpers
        _test_doc = ET.Element(f"{docx_xml_utils.W}document")
        _test_body = ET.SubElement(_test_doc, f"{docx_xml_utils.W}body")
        _test_tbl = ET.SubElement(_test_body, f"{docx_xml_utils.W}tbl")
        _test_tr = ET.SubElement(_test_tbl, f"{docx_xml_utils.W}tr")
        for _sample_txt in ['神的话语', "God's words", 'Słowa Boga']:
            _c = ET.SubElement(_test_tr, f"{docx_xml_utils.W}tc")
            _p = ET.SubElement(_c, f"{docx_xml_utils.W}p")
            _p.append(docx_xml_utils.make_run(_sample_txt))
        _test_tc = _test_tr.findall(f"{docx_xml_utils.W}tc")[0]
        _test_cmts = docx_xml_utils.new_comments_root()
        _test_alloc = docx_xml_utils.CommentIdAllocator(doc_root=_test_doc, comments_root=_test_cmts)
        if _test_alloc.allocate() < 1:
            raise RuntimeError("MarkupIdAllocator.allocate() backward-compat alias failed")
        _li_test.add_comment_to_cell(_test_tc, "测试验收批注", _test_cmts, _test_alloc)
        if len(_test_cmts.findall(f"{docx_xml_utils.W}comment")) != 1:
            raise RuntimeError("library_ingester.add_comment_to_cell self-test failed")
        if docx_xml_utils.balance_trilingual_table_widths(_test_doc) != 1:
            raise RuntimeError("balance_trilingual_table_widths self-test failed")
        docx_xml_utils.apply_highlights_to_col3_cell(_test_tc, [(0, 2, "u:single")])
        if _test_tc.find(f".//{docx_xml_utils.W}u") is None or _test_tc.find(f".//{docx_xml_utils.W}highlight") is not None:
            raise RuntimeError("Col 1 u:single underline self-test failed")
        # Self-test v1.9.4 universal OOXML sanitizer & fellowship comment verification
        _hl_bad = ET.SubElement(_test_tc.find(f"{docx_xml_utils.W}p"), f"{docx_xml_utils.W}hyperlink", {f"{{{docx_xml_utils.R_URI}}}id": "rId_missing"})
        _hl_bad.append(docx_xml_utils.make_run("bad_link"))
        docx_xml_utils.sanitize_document_ooxml(_test_doc, _test_cmts, valid_hyperlink_rids=set(), declared_ns_prefixes={"w", "r"})
        if _test_doc.find(f".//{docx_xml_utils.W}hyperlink") is not None:
            raise RuntimeError("sanitize_document_ooxml did not unwrap broken hyperlink")
        import fellowship_processor as _fp_test
        if not callable(getattr(_fp_test, "verify_and_retain_fellowship_comments", None)):
            raise RuntimeError("fellowship_processor.verify_and_retain_fellowship_comments missing in self-test")
        if not callable(getattr(_li_test, "analyze_sent_col2_vs_library", None)) or not callable(
            getattr(_li_test, "evaluate_proofread_sheet_rows", None)
        ):
            raise RuntimeError("library_ingester 3A/proofread validators missing in self-test")

        for req_fn in ("parse_titles_text_or_file", "parse_titles_multiline", "resolve_full_articles", "run_full_article_pipeline"):
            if not callable(getattr(_fap_test, req_fn, None)):
                raise RuntimeError(f"full_article_processor.{req_fn} missing in self-test")
        parsed_t = _fap_test.parse_titles_multiline("第一篇\n\n1-01 专题文章重要性与路途\n")
        if len(parsed_t) != 2 or "1-01 专题文章重要性与路途" not in parsed_t[1]:
            raise RuntimeError(f"parse_titles_multiline self-test failed: {parsed_t!r}")

        if not callable(getattr(_dd_test, "check_and_export_duplicates", None)):
            raise RuntimeError("dedup_checker.check_and_export_duplicates missing in self-test")

        if not callable(resolve_sc1_input_docx_list):
            raise RuntimeError("pipeline.resolve_sc1_input_docx_list missing in self-test")

        upd_ver = str(getattr(_upd_test, "APP_VERSION", "")).lstrip("vV")
        expected_vers = ("2.4.1",) if require_v18_siblings else ("1.7.0", "1.8.0", "1.8.1", "1.9.0", "1.9.1", "1.9.2", "1.9.3", "1.9.4", "1.9.5", "1.9.6", "1.9.7", "1.9.8", "1.9.9", "2.0.0", "2.0.1", "2.0.2", "2.0.3", "2.0.4", "2.0.5", "2.0.6", "2.0.7", "2.0.8", "2.0.9", "2.1.0", "2.1.1", "2.1.2", "2.1.3", "2.1.4", "2.1.5", "2.1.6", "2.1.7", "2.1.8", "2.1.9", "2.2.0", "2.2.1", "2.2.2", "2.2.3", "2.2.4", "2.3.0", "2.3.1", "2.3.2", "2.3.3", "2.3.4", "2.3.5", "2.3.6", "2.3.7", "2.4.0", "2.4.1")
        if upd_ver not in expected_vers:
            raise RuntimeError(f"updater.APP_VERSION mismatch: {getattr(_upd_test, 'APP_VERSION', None)!r}")
        if is_frozen or (base_d / "typeset_registrar.py").is_file():
            import typeset_registrar as _ts_test

            if not callable(getattr(_ts_test, "run_typeset_registration_pipeline", None)) or not callable(
                getattr(_ts_test, "write_typeset_registration_docx", None)
            ):
                raise RuntimeError("typeset_registrar pipeline or docx writer missing in self-test")
            if _ts_test.classify_section_heading_text("Kapcsolódó énekek") != '相关诗歌':
                raise RuntimeError("typeset_registrar Hungarian section heading classification self-test failed")
            _, _, _ts_cands = _ts_test.compute_paragraph_units_and_candidates(
                "Quote old. (Vol. 14:6)",
                ["24"] * 10 + ["21"] * 12,
                "Quote new. (Vol. 14:6)",
                ["24"] * 10 + ["21"] * 12,
                is_footnote=False,
            )
            if len(_ts_cands) != 1 or _ts_cands[0][:4] != (0, 10, 0, 10) or _ts_cands[0][4] != {"normal"}:
                raise RuntimeError(f"typeset_registrar font-split self-test failed: {_ts_cands!r}")
        if is_frozen or (base_d / "recolor_sync.py").is_file():
            import recolor_sync as _rc_test

            if not callable(getattr(_rc_test, "run_recolor_sync", None)):
                raise RuntimeError("recolor_sync.run_recolor_sync missing in self-test")
        _ft_test_bytes = docx_xml_utils.synthesize_font_table_xml(_test_doc)
        if b"<w:fonts" not in _ft_test_bytes or b"Myanmar Text" not in _ft_test_bytes:
            raise RuntimeError("docx_xml_utils.synthesize_font_table_xml self-test failed")
        _doc_ns_bytes = docx_xml_utils.serialize_document_xml_with_standard_ns(_test_doc)
        if b'xmlns:r=' not in _doc_ns_bytes or b'standalone="yes"' not in _doc_ns_bytes:
            raise RuntimeError("docx_xml_utils.serialize_document_xml_with_standard_ns self-test failed")
        # Regression check: preserve required attributes on Word extension elements (e.g. w14:ligatures/@w14:val)
        # while stripping w14:paraId on w:p and healing damaged empty <w14:ligatures/>
        _w14_uri = "http://schemas.microsoft.com/office/word/2010/wordml"
        _reg_doc = ET.fromstring(
            f'<w:document xmlns:w="{docx_xml_utils.W_URI}" xmlns:w14="{_w14_uri}">'
            f'<w:body><w:p w14:paraId="1234ABCD">'
            f'<w:r><w:rPr><w14:ligatures w14:val="none"/><w:b/></w:rPr><w:t>ok</w:t></w:r>'
            f'<w:r><w:rPr><w14:ligatures/></w:rPr><w:t>heal</w:t></w:r>'
            f'</w:p></w:body></w:document>'
        )
        docx_xml_utils.sanitize_document_ooxml(_reg_doc, None, declared_ns_prefixes={"w", "w14"})
        _reg_bytes = docx_xml_utils.serialize_document_xml_with_standard_ns(_reg_doc)
        if b'paraId=' in _reg_bytes or b'w14:val="none"' not in _reg_bytes or b'ligatures/>' in _reg_bytes or b'ligatures />' in _reg_bytes:
            raise RuntimeError(f"docx_xml_utils w14:ligatures OOXML regression self-test failed: {_reg_bytes!r}")
        # Regression check: sentence-level boundary isolation prevents shading/edit bleed across neighboring sentences
        _src_b = "The work of revision is your great progress. All of you(pl) live in a busy city."
        _inp_b = "The work of revision is tremendous progress for you(pl). You(pl) all live in a busy city."
        _fills_b = [None] * _inp_b.index("You(pl) all") + ["DEEAF6"] * (len(_inp_b) - _inp_b.index("You(pl) all"))
        _regs_b = docx_xml_utils.split_into_bg_regions_with_offsets(_src_b, _inp_b, _fills_b)
        if len(_regs_b) != 2 or _regs_b[0][0] is not None or not _src_b[_regs_b[0][1]:_regs_b[0][2]].strip().endswith("progress."):
            raise RuntimeError(f"docx_xml_utils sentence-boundary region split self-test failed: {_regs_b!r}")
        import quote_checker as _sm_test
        if (
            not callable(getattr(_sm_test, "run_doc_quotes_pipeline", None))
            or not callable(getattr(_sm_test, "render_chinese_blue_text_docx", None))
            or getattr(_sm_test, "USED_SHD_HEX", "") != "C1E4F5"
        ):
            raise RuntimeError("quote_checker symbols/shading self-test failed")
        if not callable(getattr(step2_render_final, "split_translator_docx_into_up_and_rv", None)):
            raise RuntimeError("step2_render_final.split_translator_docx_into_up_and_rv missing in self-test")
        _ = _fap_test._resolve_master_cache_path(Path.cwd())
        plat_fn = getattr(_upd_test, "get_platform_zip_asset_name", None)
        if not callable(plat_fn):
            raise RuntimeError("updater.get_platform_zip_asset_name missing in self-test")
        if (
            plat_fn("win32", "AMD64") != "ScatteredRevisionTool-Windows-x64.zip"
            or plat_fn("darwin", "arm64") != "ScatteredRevisionTool-macOS-arm64.zip"
            or plat_fn("darwin", "x86_64") != "ScatteredRevisionTool-macOS-x64.zip"
        ):
            raise RuntimeError("updater.get_platform_zip_asset_name platform matrix failed")
        if not callable(getattr(_upd_test, "check_for_updates", None)) or not callable(
            getattr(_upd_test, "download_and_apply_update", None)
        ):
            raise RuntimeError("updater functions missing in self-test")
        clean_env_fn = getattr(_upd_test, "_build_clean_relaunch_env", None)
        if not callable(clean_env_fn):
            raise RuntimeError("updater._build_clean_relaunch_env missing in self-test")
        sample_clean_env = clean_env_fn()
        if sample_clean_env.get("PYINSTALLER_RESET_ENVIRONMENT") != "1" or any(
            k.upper().startswith(("_PYI_", "_MEI")) for k in sample_clean_env
        ):
            raise RuntimeError(f"_build_clean_relaunch_env did not sanitize _PYI_/_MEI vars: {sample_clean_env!r}")

        # Verify RFC 8032 §7.1 official Ed25519 Test Vectors (Test 1 & Test 2) + Updater Release Signature Enforcement
        from security_utils import ed25519_public_key_from_seed, ed25519_sign, ed25519_verify

        _rfc_seed_1 = bytes.fromhex("9d61b19deffd5a60ba844af492ec2cc44449c5697b326919703bac031cae7f60")
        _rfc_pub_1 = bytes.fromhex("d75a980182b10ab7d54bfed3c964073a0ee172f3daa62325af021a68f707511a")
        _rfc_sig_1 = bytes.fromhex(
            "e5564300c360ac729086e2cc806e828a84877f1eb8e5d974d873e06522490155"
            "5fb8821590a33bacc61e39701cf9b46bd25bf5f0595bbe24655141438e7a100b"
        )
        if ed25519_public_key_from_seed(_rfc_seed_1) != _rfc_pub_1:
            raise RuntimeError("RFC 8032 §7.1 Test 1 public key derivation self-test failed")
        if ed25519_sign(_rfc_seed_1, b"") != _rfc_sig_1 or not ed25519_verify(_rfc_pub_1, b"", _rfc_sig_1):
            raise RuntimeError("RFC 8032 §7.1 Test 1 sign/verify self-test failed")

        _rfc_seed_2 = bytes.fromhex("4ccd089b28ff96da9db6c346ec114e0f5b8a319f35aba624da8cf6ed4fb8a6fb")
        _rfc_pub_2 = bytes.fromhex("3d4017c3e843895a92b70aa74d1b7ebc9c982ccf2ec4968cc0cd55f12af4660c")
        _rfc_sig_2 = bytes.fromhex(
            "92a009a9f0d4cab8720e820b5f642540a2b27b5416503f8fb3762223ebdb69da"
            "085ac1e43e15996e458f3613d0f11d8c387b2eaeb4302aeeb00d291612bb0c00"
        )
        if ed25519_public_key_from_seed(_rfc_seed_2) != _rfc_pub_2 or ed25519_sign(_rfc_seed_2, b"\x72") != _rfc_sig_2:
            raise RuntimeError("RFC 8032 §7.1 Test 2 sign/verify self-test failed")

        _sample_sums = f"{'a' * 64}  ScatteredRevisionTool-Windows-x64.zip\n{'b' * 64}  零散改点整理工具.exe\n"
        _sample_payload = _upd_test.build_release_signing_payload("v2.2.0", _sample_sums)
        _sample_sig_hex = ed25519_sign(_rfc_seed_1, _sample_payload).hex()
        _upd_test.verify_release_sha256sums_signature(
            _sample_sums, f"ed25519:v1:{_sample_sig_hex}", "2.2.0", public_key_hex=_rfc_pub_1.hex()
        )
        for _bad_sums, _bad_ver in ((_sample_sums.replace("a", "c", 1), "2.2.0"), (_sample_sums, "2.3.0")):
            try:
                _upd_test.verify_release_sha256sums_signature(
                    _bad_sums, f"ed25519:v1:{_sample_sig_hex}", _bad_ver, public_key_hex=_rfc_pub_1.hex()
                )
                raise RuntimeError("verify_release_sha256sums_signature failed to reject tampered/replayed payload")
            except ValueError:
                pass

    if require_v18_siblings:
        import master_sync as _ms_test
        import full_article_processor as _fap_v18

        if not callable(getattr(_ms_test, "sync_pending_with_latest_master", None)):
            raise RuntimeError("master_sync.sync_pending_with_latest_master missing in self-test")
        for req_v18_fn in ("refresh_master_index", "resolve_direct_folder_articles"):
            if not callable(getattr(_fap_v18, req_v18_fn, None)):
                raise RuntimeError(f"full_article_processor.{req_v18_fn} missing in self-test")
        if is_frozen:
            import ai_client as _ai_v18

            if not callable(getattr(_lang_reg_mod, "get_prioritized_combo_values", None)):
                raise RuntimeError("lang_registry.get_prioritized_combo_values missing in frozen self-test")
            if not callable(getattr(_ai_v18, "local_align_col1_spans", None)):
                raise RuntimeError("ai_client.local_align_col1_spans missing in frozen self-test")

    if require_v17_siblings or callable(get_lang_typography):
        from lang_registry import get_lang_typography as _get_typo

        th_typo = _get_typo("TH")
        if (
            not isinstance(th_typo, dict)
            or th_typo.get("font") != "Angsana New"
            or (th_typo.get("title_sz"), th_typo.get("body_sz"), th_typo.get("citation_sz")) != (36, 32, 28)
        ):
            raise RuntimeError(f"get_lang_typography('TH') self-test failed: {th_typo!r}")

    # Verify Scenario 4 / Part-Merge fellowship_processor self-test
    import fellowship_processor  # noqa: F401

    bt, pn = parse_title_and_part("怎样分辨各种问题（二）Part 1")
    if bt != "怎样分辨各种问题（二）" or pn != 1:
        raise RuntimeError(f"Fellowship title parser self-test failed: {(bt, pn)}")
    fel_fn = build_fellowship_output_name("中英缅", "《专题文稿选编（二）》-讨论纪要 2026年11月2日", "20261115", part_num=1)
    if fel_fn != "中英缅_《专题文稿选编（二）》-讨论纪要 2026年11月2日-01-三语稿-20261115.docx":
        raise RuntimeError(f"Fellowship filename self-test failed: {fel_fn}")
    cit_s = find_post_quote_citation_spans('„Защото който не е против нас“ (Лука 9:50).')
    if cit_s != [(31, 42)]:
        raise RuntimeError(f"Fellowship citation self-test failed: {cit_s}")
    if find_post_quote_citation_spans('到现在《话在肉身显现》已经有七卷书了') != []:
        raise RuntimeError("Fellowship narrative exclusion self-test failed")

    # Verify New Workflows & Quality Suite (Modules 6-9 + Consistency & Anti-Lag)
    if is_frozen or (base_d / "hymn_revision_processor.py").is_file():
        import hymn_revision_processor as _hrp_test
        import hymn_rev_tab_ui as _hrv_ui_test
        import hymn_base_ingester as _hbi_test
        import hymn_ingest_tab_ui as _hbi_ui_test
        import movie_script_processor as _msp_test
        import movie_tab_ui as _msp_ui_test
        import consistency_checker as _cc_test
        import docx_perf_optimizer as _dpo_test
        import quality_tab_ui as _q_ui_test

        if not callable(getattr(_hrp_test, "run_hymn_revision_pipeline", None)):
            raise RuntimeError("hymn_revision_processor.run_hymn_revision_pipeline missing in self-test")
        if getattr(_hrv_ui_test, "HymnRevisionTabPanel", None) is None:
            raise RuntimeError("hymn_rev_tab_ui.HymnRevisionTabPanel missing in self-test")
        if not callable(getattr(_hbi_test, "run_hymn_base_ingestion_pipeline", None)):
            raise RuntimeError("hymn_base_ingester.run_hymn_base_ingestion_pipeline missing in self-test")
        _hbi_test.self_test()
        for _hr_eq, _hr_ins, _hr_exp in ((25, 14, "yellow"), (2, 2, "yellow"), (7, 9, "cyan"), (0, 0, "yellow")):
            if docx_xml_utils.half_rule_sentence_action({"has_edit": True, "eq_words": _hr_eq, "ins_words": _hr_ins}) != _hr_exp:
                raise RuntimeError("half_rule_sentence_action self-test failed")
        _py_ops = docx_xml_utils.diff_tokens(
            "Who is it? (They have perceptiveness.) Perceptiveness is crucial, no matter what method or tone of voice I use here, I do so.",
            "Who is it? (They have perceptiveness.) Having perceptiveness is crucial, no matter what method or what tone of voice I use here, I do so.",
        )
        _py_hl = "".join(t for k, t, h in docx_xml_utils.compute_precision_yellow(_py_ops, max_gap_words=0) if h and k != "del")
        if "They have" in _py_hl or "or what tone of voice I use here," not in _py_hl:
            raise RuntimeError(f"compute_precision_yellow clause self-test failed: {_py_hl!r}")
        if not step1_extract_and_diff._footnote_pair_score("a. The name Zheng is old.", "a. The name Zheng is ancient.") or (
            step1_extract_and_diff._footnote_pair_score("Footnotes:", "a. The name Zheng is old.")
        ):
            raise RuntimeError("footnote pairing self-test failed")
        if getattr(_hbi_ui_test, "HymnBaseIngestTabPanel", None) is None:
            raise RuntimeError("hymn_ingest_tab_ui.HymnBaseIngestTabPanel missing in self-test")
        # Regression self-test for hymn base header detection (language codes, Row 2 headers, unhidden Col A..G prose dumps)
        _hbi_sample_rows = [
            ["", "", "三语稿链接", "", "", "", "", "字数：554words", "", "", "", "已设函数"],
            ["Chinese Text", "English Text", "Source Text (translated from the English source text)", "中文歌词", "英文第一人称-截取", "Original CH", "Original EN", "行号", "Chinese Lyrics", "English Lyrics", "BG", "TR's Version 改后", "Team Note"],
            ["474 全篇正文...", "Full EN...", "Full BG...", "标题", "Title", "", "", "3", "标题", "Title", "BG Title", "", ""],
            ["", "", "", "第一行", "Line 1", "", "", "5", "第一行", "Line 1", "BG Old", "BG New", "note"],
        ]
        _hbi_r_idx, _hbi_cmap = _hbi_test.detect_hymn_sheet_columns(_hbi_sample_rows, hidden_cols=set())
        if _hbi_r_idx != 1 or _hbi_cmap.get("cn") != 8 or _hbi_cmap.get("foreign_before") != 10 or _hbi_cmap.get("foreign_after") != 11:
            raise RuntimeError(f"hymn_base_ingester BG column detection self-test failed: {(_hbi_r_idx, _hbi_cmap)}")
        _hbi_pt_rows = [
            ["Chinese lyrics", "Original English text", "Portuguese lyrics", "葡语改后", "备注"],
            ["远方的旅人", "Travelers from Afar", "PT Old", "PT New", ""],
        ]
        _, _hbi_pt_cmap = _hbi_test.detect_hymn_sheet_columns(_hbi_pt_rows)
        if _hbi_pt_cmap.get("foreign_before") != 2 or _hbi_pt_cmap.get("foreign_after") != 3:
            raise RuntimeError(f"hymn_base_ingester PT column detection self-test failed: {_hbi_pt_cmap}")
        _hbi_ents = _hbi_test.parse_hymn_summary_inputs("春天里的第一缕阳光\nhttps://docs.google.com/spreadsheets/d/1erZDjm4UkGGP05CrbVUmR0UEUqQXTtyK0TNEBFhNFCI/edit?gid=1032054102")
        if len(_hbi_ents) != 1 or _hbi_ents[0].hymn_title != "春天里的第一缕阳光":
            raise RuntimeError(f"hymn_base_ingester multiline title-URL parser self-test failed: {_hbi_ents}")
        for _m_fn in (
            "t2s",
            "is_google_doc_or_sheet_url",
            "resolve_movie_source",
            "align_movie_shaded_spans_with_ai",
            "run_movie_quotes_pipeline",
            "run_movie_classic_quotes_pipeline",
            "run_adapted_script_diff_pipeline",
            "run_audio_substantive_diff_pipeline",
        ):
            if not callable(getattr(_msp_test, _m_fn, None)):
                raise RuntimeError(f"movie_script_processor.{_m_fn} missing in self-test")
        if _msp_test.t2s('末後的基督 在於 死屍 傢夥 乾淨 乾坤 著名 因著') != '末后的基督 在于 死尸 家伙 干净 乾坤 著名 因着':
            raise RuntimeError("t2s comprehensive Traditional-to-Simplified self-test failed")
        for _g_url in (
            "https://docs.google.com/spreadsheets/d/1erZDjm4UkGGP05CrbVUmR0UEUqQXTtyK0TNEBFhNFCI/edit?gid=1004",
            "https://docs.google.com/document/d/1erZDjm4UkGGP05CrbVUmR0UEUqQXTtyK0TNEBFhNFCI/edit?rtpof=true",
            "https://drive.google.com/file/d/1erZDjm4UkGGP05CrbVUmR0UEUqQXTtyK0TNEBFhNFCI/view?usp=sharing",
            "https://drive.google.com/open?id=1erZDjm4UkGGP05CrbVUmR0UEUqQXTtyK0TNEBFhNFCI",
        ):
            if not _msp_test.is_google_doc_or_sheet_url(_g_url):
                raise RuntimeError(f"is_google_doc_or_sheet_url failed on {_g_url}")
        _st_hdr_tail = ['Chinese', 'English (标you 列)', '20261009更新英文神话', '20261009保加语神话', '', 'Adaptation', '神話聖經篩選列']
        _m_hdr_rows = [[
            {"value": "Line"}, {"value": "In Time"}, {"value": "Out Time"}, {"value": "Character"},
            {"value": _st_hdr_tail[0]}, {"value": _st_hdr_tail[1]}, {"value": _st_hdr_tail[2]},
            {"value": "Update English"}, {"value": "Shortened English(old)"}, {"value": "Target Language"},
            {"value": _st_hdr_tail[3]}, {"value": _st_hdr_tail[4]}, {"value": _st_hdr_tail[5]}, {"value": _st_hdr_tail[6]},
        ], [
            {"value": "1"}, {"value": "00:00:01:00"}, {"value": "00:00:02:00"}, {"value": "A"},
            {"value": "兩千年前"}, {"value": "Two thousand"}, {"value": ""}, {"value": ""}, {"value": ""},
            {"value": "Преди"}, {"value": ""}, {"value": ""}, {"value": "Преди 2000"}, {"value": "God's word"},
        ]]
        _, _m_cmap = _msp_test.detect_script_columns(_m_hdr_rows, col_overrides={"cn": "E", "en": "F", "target": "J"})
        if _m_cmap.get("cn") != 4 or _m_cmap.get("en") != 5 or _m_cmap.get("target") != 9 or _m_cmap.get("filter") != 13:
            raise RuntimeError(f"detect_script_columns E/F/J + Traditional filter self-test failed: {_m_cmap}")
        for _old_en, _new_en in (
            ("you are ready", "you(s) are ready"),
            ("you are ready", "you(pl) are ready"),
            ("you've seen", "you(s)'ve seen"),
            ("You, who study", "You(s), who study"),
        ):
            _d_str, _, _ = _msp_test._format_word_diff_summary(_old_en, _new_en, is_english=True)
            if _d_str != "无变动":
                raise RuntimeError(f"pronoun diff filter self-test failed on {_old_en!r} vs {_new_en!r}: {_d_str}")
        _st_en, _st_tg = _msp_test._strip_spoken_introducers_for_line(
            '全能神的話說：「耶穌來在人中間',
            'Almighty God says, "Though Jesus came among man',
            'Though Jesus came among man',
            'Всемогъщият Бог казва: „Въпреки че Исус дойде',
            'Въпреки че Исус дойде',
        )
        if _msp_test._format_word_diff_summary(_st_en, 'Though Jesus came among man', is_english=True)[0] != "无变动":
            raise RuntimeError(f"Spoken introducer filter self-test failed: {_st_en!r}")
        if _msp_test._format_word_diff_summary(_st_tg, 'Въпреки че Исус дойде', is_english=False)[0] != "无变动":
            raise RuntimeError(f"Target spoken introducer filter self-test failed: {_st_tg!r}")
        _local_movie_recs = [
            {
                "row": {"cn_text": "甲乙。丙丁。", "en_text": "Alpha beta. Gamma delta.", "target_text": "Uno dos. Tres cuatro."},
                "merged_zh_spans": [(0, 3)],
                "merged_en_spans": [(0, 11)],
                "merged_target_spans": [],
            }
        ]
        _local_movie_res = _msp_test.align_movie_shaded_spans_with_ai(
            _local_movie_recs,
            api_key="",
            align_target=True,
        )
        if _local_movie_res.get("ai_aligned") != 0 or not _local_movie_recs[0].get("merged_target_spans"):
            raise RuntimeError(f"align_movie_shaded_spans_with_ai local fallback self-test failed: {_local_movie_recs!r}")
        import quote_checker as _sc_span_test

        _sc_cn_full = "前句。所以，我说大家重视这事是因前期积累太多，大家重视这事是因从中获益太多。后句。"
        _sc_en_full = (
            "Prev sentence. Thus, I say that people value this because the prior accumulation is too abundant, "
            "and that people value this because there are too many benefits to practicing it. Next sentence."
        )
        _sc_es, _sc_ee = _sc_span_test.locate_en_used_span(
            _sc_en_full,
            "Thus, I say that people value this because we have accumulated so much, and there is far too much to gain.",
            (3, 38),
            len(_sc_cn_full),
            lib_cn=_sc_cn_full,
        )
        if not _sc_en_full[_sc_es:_sc_ee].strip().endswith("practicing it."):
            raise RuntimeError(f"locate_en_used_span expanded sentence self-test failed: {_sc_en_full[_sc_es:_sc_ee]!r}")
        _q_cn_1 = "但是“新阶段”与旧阶段并不相同。"
        if _sc_span_test._expand_span_terminal_punct(_q_cn_1, 3, len(_q_cn_1) - 1) != (2, len(_q_cn_1)):
            raise RuntimeError("_expand_span_terminal_punct leading inner opening-quote snap failed")
        _q_cn_2 = "他说：“第一句。第二句。”"
        if _sc_span_test._expand_span_terminal_punct(_q_cn_2, 4, 7) != (4, 8):
            raise RuntimeError("_expand_span_terminal_punct falsely grabbed unclosed outer dialogue quote")
        _m3_src = (
            "It will not be two hundred years before this phase comes to an end. "
            "This is because this phase is about concluding the entire cycle. "
            "It is about completing and ending the long-term development plan, and concluding the team’s journey of exploration. "
            "It is not about taking the whole project into the next stage or allowing the old process to continue. "
            "If the work carried on like this, resources would be exhausted."
        )
        _m3_pre = "It will not be two hundred years before this phase comes to an end. "
        _m3_shd = (
            "This is because this phase is about concluding the entire stage, fully completing and ending the long-term development plan, "
            "and concluding the team’s journey of exploration—it is not about taking the whole project into the next stage, "
            "nor is it about allowing the old process to continue."
        )
        _m3_post = " If the work carried on like this, resources would be exhausted."
        _m3_inp = _m3_pre + _m3_shd + _m3_post
        _m3_fills = [None] * len(_m3_pre) + ["DDEBF7"] * len(_m3_shd) + [None] * len(_m3_post)
        _m3_regs = docx_xml_utils.split_into_bg_regions_with_offsets(_m3_src, _m3_inp, _m3_fills)
        _m3_shaded_srcs = [_m3_src[s1:s2].strip() for f_hex, s1, s2, _, _ in _m3_regs if f_hex == "DDEBF7"]
        if len(_m3_shaded_srcs) != 1 or not _m3_shaded_srcs[0].startswith("This is because this phase is about concluding the entire cycle."):
            raise RuntimeError(f"3-to-1 sentence merge bg region self-test failed: {_m3_shaded_srcs}")
        if getattr(_msp_ui_test, "MovieSuiteTabPanel", None) is None:
            raise RuntimeError("movie_tab_ui.MovieSuiteTabPanel missing in self-test")
        if not callable(getattr(_cc_test, "run_consistency_check", None)):
            raise RuntimeError("consistency_checker.run_consistency_check missing in self-test")
        if not callable(getattr(_dpo_test, "optimize_docx_performance", None)):
            raise RuntimeError("docx_perf_optimizer.optimize_docx_performance missing in self-test")
        if getattr(_q_ui_test, "QualitySuiteTabPanel", None) is None:
            raise RuntimeError("quality_tab_ui.QualitySuiteTabPanel missing in self-test")
        import foreign_mix_checker as _fmc_test
        import foreign_mix_tab_ui as _fmc_ui_test

        _fmc_test.self_test()
        if getattr(_fmc_ui_test, "ForeignMixTabPanel", None) is None:
            raise RuntimeError("foreign_mix_tab_ui.ForeignMixTabPanel missing in self-test")
        import lang_punct_rules as _lpr_test

        _fr_probe = _lpr_test.clean_punct_spaces_for_lang(
            "ces choses-là\u00a0: l’homme\u202f? «\u2009père\u2009» !", lang_code="FR"
        )
        if _fr_probe != "ces choses-là : l’homme ? « père » !":
            raise RuntimeError(f"French punct space self-test failed: {_fr_probe!r}")

    if is_frozen or (base_d / "book_updater.py").is_file():
        import book_updater as _bu_test
        import book_update_tab_ui as _bu_ui_test

        for _bu_fn in (
            "inspect_baseline_table_groups",
            "smart_detect_book_update_inputs",
            "run_book_update_pipeline",
        ):
            if not callable(getattr(_bu_test, _bu_fn, None)):
                raise RuntimeError(f"book_updater.{_bu_fn} missing in self-test")
        if getattr(_bu_ui_test, "BookUpdateTabPanel", None) is None:
            raise RuntimeError("book_update_tab_ui.BookUpdateTabPanel missing in self-test")

    # Verify atomic ApiKeyPool anti-collision, 429 subtype classification & proxy normalizer
    import ai_client as _ai_pool_test

    _p_many = _ai_pool_test.ApiKeyPool([f"self_test_key_{idx:02d}_abcd" for idx in range(6)], rotation_mode="round_robin")
    _acq_set = set()
    for _ in range(6):
        _ki, _cdw, _stgw = _p_many.acquire_key(model_id="gemini-3.5-flash")
        if _ki is None or _ki in _acq_set or _cdw > 0.0:
            raise RuntimeError(f"ApiKeyPool.acquire_key round-robin collision self-test failed: ki={_ki}, set={_acq_set}")
        _acq_set.add(_ki)
    if len(_acq_set) != 6:
        raise RuntimeError("ApiKeyPool.acquire_key did not distribute across all 6 keys without collision")
    if _p_many.mark_failure(0, 429, 'HTTP 429: Quota exceeded for metric, limit: 0', model_id="gemini-3.5-flash") != "model_limit_zero":
        raise RuntimeError("ApiKeyPool limit:0 429 classification failed")
    if _p_many.mark_failure(1, 429, 'HTTP 429: GenerateRequestsPerDayPerProjectPerModel exceeded', model_id="gemini-3.5-flash") != "model_daily_exhausted":
        raise RuntimeError("ApiKeyPool daily RPD 429 classification failed")
    if _p_many.mark_failure(2, 429, 'HTTP 429: rate limit exceeded, "retryDelay": "22s"', model_id="gemini-3.5-flash") != "rate_cooldown":
        raise RuntimeError("ApiKeyPool rate_limit 429 classification failed")
    if _p_many.mark_failure(3, 503, "HTTP 503: The model is currently overloaded", model_id="gemini-3.5-flash") != "server_busy":
        raise RuntimeError("ApiKeyPool 503 server_busy classification failed")
    for _rem_i in (4, 5):
        _p_many.mark_success(_rem_i, model_id="gemini-3.5-flash", latency_ms=250)
    _p_stats = _p_many.get_per_key_stats()
    if (
        len(_p_stats) != 6
        or _p_stats[0]["err_429_limit0"] != 1
        or _p_stats[1]["err_429_rpd"] != 1
        or _p_stats[2]["err_429_rpm"] != 1
        or _p_stats[3]["err_5xx"] != 1
        or _p_stats[3]["state"] != "healthy"
        or _p_stats[4]["success_calls"] != 1
    ):
        raise RuntimeError(f"ApiKeyPool independent per-key stats ledger self-test failed: {_p_stats}")
    # Key 0 (`limit_zero`) and Key 1 (`daily_quota`) must be excluded on `gemini-3.5-flash`, while still eligible on `gemini-3.6-flash`!
    _cands_35 = _p_many.get_candidate_order(model_id="gemini-3.5-flash")
    _cands_36 = _p_many.get_candidate_order(model_id="gemini-3.6-flash")
    if 0 in _cands_35 or 1 in _cands_35 or 0 not in _cands_36 or 1 not in _cands_36:
        raise RuntimeError(f"ApiKeyPool per-model quota isolation failed: 3.5={_cands_35}, 3.6={_cands_36}")
    if _ai_pool_test.normalize_allowed_model_id("gemini-2.5-flash") != "gemini-3.5-flash-lite":
        raise RuntimeError("normalize_allowed_model_id 2.5->3.5 guard failed")
    if _ai_pool_test.normalize_allowed_model_id("gemini-3.1-flash-lite") != "gemini-3.5-flash-lite":
        raise RuntimeError("normalize_allowed_model_id 3.1->3.5 guard failed")
    if _ai_pool_test.normalize_allowed_model_id("gemini-3.1-pro-preview") != "gemini-3.8-flash":
        raise RuntimeError("normalize_allowed_model_id 3.1-pro->3.8-flash guard failed")
    if _ai_pool_test.is_allowed_min35_model("gemini-3.1-flash-lite") or _ai_pool_test.is_allowed_min35_model("gemini-2.5-flash"):
        raise RuntimeError("is_allowed_min35_model must reject < 3.5 models")
    if _ai_pool_test.normalize_proxy_setting("https://127.0.0.1:7890") != "http://127.0.0.1:7890":
        raise RuntimeError("normalize_proxy_setting local https->http CONNECT fix failed")
    if _ai_pool_test.normalize_proxy_setting("127.0.0.1:10809") != "http://127.0.0.1:10809":
        raise RuntimeError("normalize_proxy_setting bare host:port normalization failed")
    if not callable(getattr(_ai_pool_test, "check_network_health", None)):
        raise RuntimeError("ai_client.check_network_health missing in self-test")

    # Verify 36-language capitalization classification & Policy A (replace+report) / Policy B (block+report)
    from lang_punct_rules import detect_effective_lang_code as _det_lang_st
    from lang_punct_rules import is_case_checked_language as _is_case_lang_st
    from library_ingester import evaluate_proofread_sheet_rows as _eval_pr_st
    from sheets_reader import ParsedSheetData as _PSD_ST, ProofreadRow as _PR_ST

    _EXPECTED_36_LANGS = [
        ("英文", "EN", True),
        ("菲语", "TL", True),
        ("法语", "FR", True),
        ("格鲁吉亚", "KA", False),
        ("俄语", "RU", True),
        ("韩语", "KO", False),
        ("西语", "ES", True),
        ("尼泊尔", "NE", False),
        ("苗语", "HMN", True),
        ("斯洛伐克", "SK", True),
        ("罗语", "RO", True),
        ("阿拉伯语", "AR", False),
        ("缅甸", "MY", False),
        ("保加利亚", "BG", True),
        ("亚美尼亚", "HY", True),
        ("波语", "PL", True),
        ("斯瓦希里", "SW", True),
        ("克利奥", "HT", True),
        ("越南语", "VI", True),
        ("乌克兰", "UK", True),
        ("葡语", "PT", True),
        ("意大利语", "IT", True),
        ("泰语", "TH", False),
        ("高棉", "KM", False),
        ("立陶宛", "LT", True),
        ("印地语", "HI", False),
        ("塞尔维亚", "SR", True),
        ("马扎尔语", "HU", True),
        ("荷兰", "NL", True),
        ("希伯来", "HE", False),
        ("印尼语", "ID", True),
        ("希腊语", "GR", True),
        ("德语", "DE", True),
        ("克罗地亚", "HR", True),
        ("蒙语", "MN", True),
        ("老挝", "LO", False),
    ]
    for _cn_hint, _exp_code, _exp_cased in _EXPECTED_36_LANGS:
        _got_code = _det_lang_st("", path_hints=[_cn_hint])
        if _got_code != _exp_code:
            raise RuntimeError(f"36-lang hint detection mismatch for {_cn_hint!r}: expected {_exp_code!r}, got {_got_code!r}")
        if _is_case_lang_st(_exp_code) != _exp_cased or _is_case_lang_st("", path_hints=[_cn_hint]) != _exp_cased:
            raise RuntimeError(f"36-lang case flag mismatch for {_cn_hint} ({_exp_code}): expected {_exp_cased}")

    # Verify Georgian Mkhedruli Unicode quirk protection & `okIN_... in HY_...` filename protection
    if _is_case_lang_st("", text_samples=["ეს არის ქართული ტექსტი, რომელიც არ იცვლება."]):
        raise RuntimeError("Georgian Mkhedruli text sample must NOT be treated as case-sensitive")
    if _det_lang_st("", path_hints=["okIN_Sample_words in HY_(UP 10 words)_20261121.docx"]) != "ID":
        raise RuntimeError("Filename `okIN_... in HY_...` must resolve to ID, not HY")

    # Policy A: Row 1 changes comma -> period (Row 1 itself is valid), Row 2 unedited and lowercase -> Row 1 REPLACED + warns
    _psd_pol_a = _PSD_ST(
        source="EN_sheet.xlsx",
        sheet_name="Sheet1",
        header_row_idx=0,
        column_indices={"cn": 0, "en": 1, "target": 2, "final": 3, "changes": 4},
        rows=[
            _PR_ST(2, "第一句。", "First clause.", "First clause,", "First clause.", "First clause.", "Sheet1"),
            _PR_ST(3, "第二句。", "Second sentence.", "second sentence.", "", "second sentence.", "Sheet1"),
        ],
    )
    _rep_a, _blk_a = _eval_pr_st(_psd_pol_a, lang_code="EN")
    if len(_rep_a) != 1 or len(_blk_a) != 0 or not any("下一行" in w and "小写" in w for w in _rep_a[0]["warnings"]):
        raise RuntimeError(f"Policy A cross-row replace+warn self-test failed: rep={_rep_a}, blk={_blk_a}")

    # Policy B (3a / 3b / 4): Current row itself has capitalization error -> BLOCKED (not replaced) + reported
    _psd_pol_b = _PSD_ST(
        source="EN_sheet.xlsx",
        sheet_name="Sheet1",
        header_row_idx=0,
        column_indices={"cn": 0, "en": 1, "target": 2, "final": 3, "changes": 4},
        rows=[
            # Row 2: lowercase sentence start -> block
            _PR_ST(2, "开头句。", "Opening sentence.", "Opening sentence.", "opening sentence now.", "opening sentence now.", "Sheet1"),
            # Row 3: ends with comma (unedited)
            _PR_ST(3, "前半句，", "When morning came,", "When morning came,", "", "When morning came,", "Sheet1"),
            # Row 4: after comma, same leading word capitalized -> block
            _PR_ST(4, "后半句。", "and everyone arrived.", "and everyone arrived.", "And everyone arrived.", "And everyone arrived.", "Sheet1"),
            # Row 5: intra-row period followed by lowercase -> block
            _PR_ST(5, "两句话。", "They arrived. They rested.", "They arrived, they rested.", "They arrived. they rested.", "They arrived. they rested.", "Sheet1"),
            # Row 6: valid quoted dialogue tag after `?` -> allow!
            _PR_ST(6, "对话句。", '"Where now?" asked Tom.', '"Where?" asked Tom.', '"Where now?" asked Tom.', '"Where now?" asked Tom.', "Sheet1"),
        ],
    )
    _rep_b, _blk_b = _eval_pr_st(_psd_pol_b, lang_code="EN")
    if len(_rep_b) != 1 or _rep_b[0]["row"].row_number != 6 or len(_blk_b) != 3:
        raise RuntimeError(f"Policy B self-error block+report self-test failed: rep={_rep_b}, blk={_blk_b}")

    # Armenian (`HY`) & Greek (`GR`) & Georgian (`KA`) punctuation/case verification
    _psd_hy = _PSD_ST(
        source="HY_sheet.xlsx",
        sheet_name="Sheet1",
        header_row_idx=0,
        column_indices={"cn": 0, "en": 1, "target": 2, "final": 3, "changes": 4},
        rows=[
            # Armenian `.` is semicolon (lowercase after `.` is VALID!), while `։` (U+0589) is period (lowercase after `։` is BLOCKED!)
            _PR_ST(2, "亚美分号句。", "Clause one; clause two.", "Առաջին մաս, երկրորդ մաս։", "Առաջին մաս. երկրորդ մաս։", "Առաջին մաս. երկրորդ մաս։", "Sheet1"),
            _PR_ST(3, "亚美句号错。", "Sent one. Sent two.", "Առաջին նախադասություն, երկրորդ մաս։", "Առաջին նախադասություն։ երկրորդ մաս։", "Առաջին նախադասություն։ երկրորդ մաս։", "Sheet1"),
        ],
    )
    _rep_hy, _blk_hy = _eval_pr_st(_psd_hy, lang_code="HY")
    if len(_rep_hy) != 1 or _rep_hy[0]["row"].row_number != 2 or len(_blk_hy) != 1:
        raise RuntimeError(f"Armenian HY semicolon vs full-stop case check failed: rep={_rep_hy}, blk={_blk_hy}")

    _psd_gr = _PSD_ST(
        source="GR_sheet.xlsx",
        sheet_name="Sheet1",
        header_row_idx=0,
        column_indices={"cn": 0, "en": 1, "target": 2, "final": 3, "changes": 4},
        rows=[
            # Greek `;` is question mark (SENT): lowercase after `;` inside row must be BLOCKED!
            _PR_ST(2, "腊语问号错。", "Why now? Because it is time.", "Γιατί τώρα, επειδή ήρθε η ώρα.", "Γιατί τώρα; επειδή ήρθε η ώρα.", "Γιατί τώρα; επειδή ήρθε η ώρα.", "Sheet1"),
        ],
    )
    _rep_gr, _blk_gr = _eval_pr_st(_psd_gr, lang_code="GR")
    if len(_rep_gr) != 0 or len(_blk_gr) != 1:
        raise RuntimeError(f"Greek GR question-mark `;` case check failed: rep={_rep_gr}, blk={_blk_gr}")

    _psd_ka = _PSD_ST(
        source="KA_sheet.xlsx",
        sheet_name="Sheet1",
        header_row_idx=0,
        column_indices={"cn": 0, "en": 1, "target": 2, "final": 3, "changes": 4},
        rows=[
            _PR_ST(2, "格鲁吉亚句。", "First sentence. Second sentence.", "პირველი ნაწილი, მეორე ნაწილი.", "პირველი ნაწილი. მეორე ნაწილი.", "პირველი ნაწილი. მეორე ნაწილი.", "Sheet1"),
        ],
    )
    _rep_ka, _blk_ka = _eval_pr_st(_psd_ka, lang_code="KA")
    if len(_rep_ka) != 1 or len(_blk_ka) != 0:
        raise RuntimeError(f"Georgian KA non-cased bypass failed: rep={_rep_ka}, blk={_blk_ka}")

    return 0


def main():
    if "--self-test" in sys.argv:
        sys.exit(_run_frozen_self_test())
    if len(sys.argv) >= 3 and sys.argv[1] == "--finish-update":
        if callable(run_finish_update_mode):
            sys.exit(run_finish_update_mode(sys.argv[2]))
        sys.exit(1)
    if callable(cleanup_stale_update_backups):
        try:
            cleanup_stale_update_backups(wait_first=1.5 if "--cleanup-helper" in sys.argv else 0.0)
        except Exception:
            pass
    _enable_high_dpi()
    root = create_tk_root()
    app = ScatteredRevisionApp(root)
    try:
        slot_no = claim_instance_slot()
    except Exception:
        slot_no = 0
    if slot_no:
        import atexit

        app._instance_slot_owned = True
        app._apply_instance_title(slot_no)
        atexit.register(release_instance_slot, slot_no)
    if _updater_mod is not None:
        # 窗口稳定运行 5 秒后，才认定更新后的版本启动成功
        root.after(5000, _updater_mod.code_patch.mark_healthy)
    root.mainloop()
    if _updater_mod is not None:
        _updater_mod.code_patch.mark_healthy()


if __name__ == "__main__":
    main()
