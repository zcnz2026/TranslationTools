"""Scenario 7 — Sermon God's-Words Extraction, Bilingual Library Matching & Dedup Report (讲道稿排查神话).

Workflow:
1. Locate input sermon `.docx` files (中英两列讲道稿):
   - Supports searching a local folder (`sermon_search_dir`) by pasted/imported article titles AND/OR
     directly dragging/selecting `.docx` files or folders.
2. Scan each sermon `.docx` for quoted God's words styled in Blue + Bold (`#0000FF` / blue hue + `<w:b/>`):
   - Skips sermon title/byline header rows.
   - Extracts paired `(zh_quote, en_quote, citation_hint)` passages (handling multi-quote cells, internal
     unbolded punctuation bridges, and cross-row split quotes).
3. Match each quote against the 2-column `[中文 | 英文]` God's-Words Master Library (`bilingual_lib_dir`):
   - Fast multi-threaded 4-gram inverted index with citation-hint & English-overlap disambiguation.
   - Locates the exact used character spans in BOTH Col 0 (Chinese) and Col 1 (English), tolerating
     `you(s)`/`you(pl)` tags and minor punctuation/wording variations.
4. Cross-sermon deduplication & span union:
   - When multiple sermons (or multiple places) quote the same library paragraph (whether identical sentences
     or different sentences within the same paragraph, e.g. Sentence 1 + Sentence 5), the library paragraph is
     extracted ONLY ONCE, shading the union of all used spans with Paint-Bucket Light-Blue (`#DEEBF6`,
     Office Theme Accent 5 Lighter 80%).
   - Outputs grouped by library article title (`篇目名` placed outside above each 2-column `[中文 | 英文]` table).
   - Supports `merged` (all sermons in 1 `.docx`), `per_sermon` (separate `.docx` per sermon without repeating
     already-extracted paragraphs), or `both`, plus a Word `.docx` Duplicate & Verification Report.
"""

from concurrent.futures import ThreadPoolExecutor
import copy
from datetime import datetime
import difflib
from html import escape as xml_escape
import os
from pathlib import Path
import re
import sys
import threading
import time
from typing import Callable, Dict, List, Optional, Sequence, Tuple, Union
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts():
    candidates = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        candidates.append(Path(sys._MEIPASS) / "skill_scripts")
        candidates.append(Path(sys._MEIPASS))
    here = Path(__file__).resolve().parent
    candidates.append(here.parent / ".agents" / "skills" / "scattered-revision" / "scripts")
    candidates.append(here / "skill_scripts")
    for p in candidates:
        if p.exists() and str(p) not in sys.path:
            sys.path.insert(0, str(p))


_ensure_skill_scripts()

import docx_xml_utils  # noqa: E402
from library_index import normalize_cn, normalize_cn_loose  # noqa: E402

W = docx_xml_utils.W
W_URI = docx_xml_utils.W_URI
R_URI = docx_xml_utils.R_URI
XML_SPACE = docx_xml_utils.XML_SPACE
PKG_REL_URI = docx_xml_utils.PKG_REL_URI
CONTENT_TYPES_URI = docx_xml_utils.CONTENT_TYPES_URI
NS = docx_xml_utils.NS

# Exact Office Theme Color: Blue, Accent 5, Lighter 80% (Screenshot 3 Paint-Bucket Shading)
USED_SHD_HEX = "DEEBF6"
USED_SHD_MARK = f"shd:{USED_SHD_HEX}"

_WS_RE = re.compile(r"[\s\u3000\u200b\u200c\ufeff]+")
_BULLET_PREFIX_RE = re.compile(
    r"^\s*(?:[•●▪▸►*]+|\(\s*\d+\s*\)|（\s*\d+\s*）)\s*"
)
_LEADING_SERMON_NUM_RE = re.compile(r"^\s*(\d{1,4})(?:\s*[\.、．\-_]\s*|\s+)(.+)$")
_TRAILING_DATE_TAG_RE = re.compile(
    r"(?:[\s_]*(?:（[^）]{1,18}）|\([^)]{1,18}\)|【[^】]{1,24}】|\[[^\]]{1,24}\]|(?:19|20)\d{6}))+[\s_]*$"
)
_LANG_FILE_PREFIX_RE = re.compile(r"^(?:中英[^\W\d_]{0,4}|[A-Z]{2,4})[\s_]+")
_PUNCT_BRIDGE_ONLY_RE = re.compile(r"^[\s\u3000，,。；;：:？！?!、—–\-…·]+$")
_QUOTE_BOUNDARY_SPLIT_RE = re.compile(r'[”"』」]\s*(?:《[^》]*》|\([^)]*\)|（[^）]*）)?\s*[“"『「]')
_OUTER_QUOTES_CHARS = "“”\"'‘’「」『』«»"
_CITATION_BOOK_RE = re.compile(r"《([^》]{2,100})》")
_EN_CITATION_PAREN_RE = re.compile(r"\((?:The\s+Word|Vol\.)[^)]{3,160}\)", re.IGNORECASE)
_PRONOUN_TAG_RE = re.compile(r"\(\s*(?:s|pl)\s*\)", re.IGNORECASE)
_EN_WORD_SPAN_RE = re.compile(r"[A-Za-z0-9]+(?:[’'][A-Za-z0-9]+)*")
_CN_LOOSE_KEEP_CHAR_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]")

_LIB_CACHE_LOCK = threading.Lock()
_LIB_INDEX_CACHE: Dict[str, Tuple[tuple, "BilingualLibraryIndex"]] = {}


def _local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


# ---------------------------------------------------------------------------
# 1. Title List Parsing & Sermon File Discovery
# ---------------------------------------------------------------------------

def parse_sermon_titles_multiline(raw_text: str) -> List[str]:
    out: List[str] = []
    seen: set = set()
    for line in (raw_text or "").splitlines():
        s = _BULLET_PREFIX_RE.sub("", line.strip().lstrip("\ufeff")).strip()
        if s.startswith("《") and s.endswith("》") and s.count("《") == 1 and s.count("》") == 1:
            s = s[1:-1].strip()
        if s and s not in seen:
            seen.add(s)
            out.append(s)
    return out


def parse_sermon_titles_file(file_path: Union[str, Path]) -> List[str]:
    p = Path(file_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到标题清单文件：{p}")
    if p.suffix.lower() == ".docx":
        with zipfile.ZipFile(p, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            raw_xml = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(raw_xml)
        lines = []
        for para in root.iter(f"{W}p"):
            txt = "".join(t.text or "" for t in para.findall(f".//{W}t")).strip()
            if txt:
                lines.append(txt)
        return parse_sermon_titles_multiline("\n".join(lines))
    raw_txt = p.read_text(encoding="utf-8-sig", errors="replace")
    return parse_sermon_titles_multiline(raw_txt)


def _norm_sermon_title_pair(raw: str) -> Tuple[str, str, str]:
    """Return `(full_norm, num_prefix, core_norm)` for flexible sermon title matching."""
    s = (raw or "").strip().strip("《》“”\"'")
    s = _LANG_FILE_PREFIX_RE.sub("", s).strip(" _")
    s = _TRAILING_DATE_TAG_RE.sub("", s).strip(" _")
    s_clean_punct = re.sub(r"[^\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+", "", s).lower()
    m = _LEADING_SERMON_NUM_RE.match(s)
    if m:
        num_p = str(int(m.group(1)))
        core = re.sub(r"[^\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+", "", m.group(2)).lower()
        return s_clean_punct, num_p, core
    return s_clean_punct, "", s_clean_punct


def _is_generated_sermon_artifact(name: str) -> bool:
    nm = (name or "").strip()
    if not nm or nm.startswith("~$") or nm.startswith("."):
        return True
    skip_toks = (
        "讲道稿排查神话",
        "神话摘取",
        "重复引用报告",
        "_提取三语原稿_",
        "_完整留底版",
        "_无改点版",
        "查重结果明细报告",
    )
    return any(t in nm for t in skip_toks)


def _extract_cell_text_accepted(tc: ET.Element) -> str:
    p_texts: List[str] = []

    def _walk(node: ET.Element, buf: List[str]):
        for ch in node:
            loc = _local_name(ch.tag)
            if loc in ("del", "moveFrom", "rPr", "pPr", "tcPr"):
                continue
            if loc == "t":
                if ch.text:
                    buf.append(ch.text)
            elif loc == "tab":
                buf.append("\t")
            elif loc == "noBreakHyphen":
                buf.append("-")
            elif loc == "br" and ch.attrib.get(f"{W}type", "") not in ("page", "column"):
                buf.append("\n")
            else:
                _walk(ch, buf)

    for p in tc.findall("w:p", NS):
        buf: List[str] = []
        _walk(p, buf)
        p_texts.append("".join(buf))
    return "\n".join(p_texts)


def _peek_docx_sermon_titles(docx_path: Path) -> List[str]:
    """Quickly extract candidate titles from filename stem, top heading <w:p>, and Table 0 Row 0."""
    cands = [docx_path.stem.strip()]
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            raw_xml = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(raw_xml)
        body = root.find("w:body", NS)
        if body is not None:
            for ch in body:
                loc = _local_name(ch.tag)
                if loc == "p":
                    pt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
                    if pt and len(pt) <= 160:
                        cands.append(pt)
                        break
                elif loc == "tbl":
                    break
            tbl0 = body.find("w:tbl", NS)
            if tbl0 is not None:
                trs = tbl0.findall("w:tr", NS)
                if trs:
                    for tc in trs[0].findall("w:tc", NS)[:2]:
                        ct = _extract_cell_text_accepted(tc).strip()
                        if ct and len(ct) <= 200:
                            cands.append(ct)
    except Exception:
        pass
    out = []
    for c in cands:
        if c and c not in out:
            out.append(c)
    return out


def resolve_sermon_input_files(
    titles_list: Sequence[str] = (),
    sermon_search_dir: Union[str, Path] = "",
    direct_paths: Sequence[Union[str, Path]] = (),
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict:
    """
    Resolve sermon `.docx` files from:
      1) `titles_list` searched recursively inside `sermon_search_dir`, AND/OR
      2) `direct_paths` (explicit `.docx` files or folders).
    Returns `{'resolved_files': List[Path], 'unmatched_titles': List[str]}`.
    """
    resolved: List[Path] = []
    seen_norm: set = set()
    unmatched_titles: List[str] = []

    def _nat_key(p: Path):
        return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", p.name)]

    def _add_path(fp: Path):
        rp = fp.resolve()
        nk = os.path.normcase(str(rp))
        if nk not in seen_norm:
            seen_norm.add(nk)
            resolved.append(rp)

    clean_titles = [t.strip() for t in (titles_list or ()) if str(t or "").strip()]
    sdir_str = str(sermon_search_dir or "").strip()

    if clean_titles:
        if not sdir_str:
            raise ValueError("已输入讲道稿篇目名单，请同时指定【讲道稿所在文件夹】以便自动搜索定位文档。")
        sdir = Path(sdir_str).resolve()
        if not sdir.is_dir():
            raise FileNotFoundError(f"找不到讲道稿所在文件夹：{sdir}")

        all_candidates: List[Dict] = []
        for root_d, dirnames, filenames in os.walk(sdir):
            dirnames[:] = [
                d for d in sorted(dirnames)
                if not d.startswith(".") and not any(k in d.lower() for k in ("output", "temp", "排查神话"))
            ]
            for fn in sorted(filenames):
                if not fn.lower().endswith(".docx") or _is_generated_sermon_artifact(fn):
                    continue
                fp = (Path(root_d) / fn).resolve()
                cand_titles = _peek_docx_sermon_titles(fp)
                norm_entries = [_norm_sermon_title_pair(ct) for ct in cand_titles]
                all_candidates.append({
                    "path": fp,
                    "titles": cand_titles,
                    "norms": norm_entries,
                })

        if log_fn:
            log_fn(f"🔎 已扫描讲道稿目录：{len(all_candidates)} 份候选 .docx 文档，开始匹配 {len(clean_titles)} 个篇目...")

        for q_title in clean_titles:
            q_full, q_num, q_core = _norm_sermon_title_pair(q_title)
            best_fp: Optional[Path] = None
            best_score = -1.0

            for cand in all_candidates:
                for c_full, c_num, c_core in cand["norms"]:
                    if not c_full:
                        continue
                    score = 0.0
                    if q_full and q_full == c_full:
                        score = 100.0
                    elif q_core and c_core and q_core == c_core:
                        if q_num and c_num:
                            score = 98.0 if q_num == c_num else 84.0
                        else:
                            score = 95.0
                    elif q_core and c_core and len(q_core) >= 4 and (q_core in c_core or c_core in q_core):
                        ratio_len = min(len(q_core), len(c_core)) / max(len(q_core), len(c_core))
                        num_bonus = 4.0 if (q_num and q_num == c_num) else 0.0
                        score = 78.0 + ratio_len * 14.0 + num_bonus
                    elif q_core and c_core:
                        sim = difflib.SequenceMatcher(None, q_core, c_core, autojunk=False).ratio()
                        if sim >= 0.80:
                            score = sim * 85.0
                    if score > best_score:
                        best_score = score
                        best_fp = cand["path"]

            if best_fp is not None and best_score >= 75.0:
                _add_path(best_fp)
                if log_fn:
                    log_fn(f"  ✅ 匹配篇目《{q_title}》 -> {best_fp.name}")
            else:
                unmatched_titles.append(q_title)
                if log_fn:
                    log_fn(f"  ⚠️ 未在文件夹中找到篇目：《{q_title}》")

    for dp in (direct_paths or ()):
        s_dp = str(dp or "").strip()
        if not s_dp:
            continue
        p = Path(s_dp).resolve()
        if p.is_file() and p.suffix.lower() == ".docx" and not _is_generated_sermon_artifact(p.name):
            _add_path(p)
        elif p.is_dir():
            sub_files = sorted(
                (f for f in p.rglob("*.docx") if f.is_file() and not _is_generated_sermon_artifact(f.name)),
                key=_nat_key,
            )
            for sf in sub_files:
                _add_path(sf)

    # Also support folder-only mode when user selected `sermon_search_dir` without typing specific titles or direct files
    if not clean_titles and not resolved and sdir_str:
        sdir = Path(sdir_str).resolve()
        if sdir.is_dir():
            sub_files = sorted(
                (f for f in sdir.rglob("*.docx") if f.is_file() and not _is_generated_sermon_artifact(f.name)),
                key=_nat_key,
            )
            for sf in sub_files:
                _add_path(sf)

    return {
        "resolved_files": resolved,
        "unmatched_titles": unmatched_titles,
    }


# ---------------------------------------------------------------------------
# 2. Blue + Bold God's-Words Quote Extraction from Sermon `.docx`
# ---------------------------------------------------------------------------

def _is_blue_hex_color(val: Optional[str]) -> bool:
    if not val:
        return False
    s = val.strip().lstrip("#").lower()
    if s in ("blue", "darkblue", "mediumblue", "royalblue"):
        return True
    if len(s) != 6 or not all(c in "0123456789abcdef" for c in s):
        return False
    r = int(s[0:2], 16)
    g = int(s[2:4], 16)
    b = int(s[4:6], 16)
    # Matches #0000FF, #0000CC, #1155CC, #0070C0, #2F5496, #4472C4, #0563C1 while rejecting black/gray/red/green
    return b >= 130 and (b - r) >= 40 and (b - g) >= 15


def _flag_el_truthy(rpr: Optional[ET.Element], tag_local: str) -> Optional[bool]:
    if rpr is None:
        return None
    el = rpr.find(f"{W}{tag_local}")
    if el is None:
        return None
    v = (el.attrib.get(f"{W}val") or "1").strip().lower()
    return v not in ("0", "false", "off", "none")


def _extract_rpr_color(rpr: Optional[ET.Element]) -> Optional[str]:
    if rpr is None:
        return None
    c_el = rpr.find(f"{W}color")
    if c_el is None:
        return None
    v = (c_el.attrib.get(f"{W}val") or "").strip()
    return v if v and v.lower() != "auto" else None


def _build_style_rpr_map(styles_bytes: Optional[bytes]) -> Dict[str, Tuple[Optional[bool], Optional[str]]]:
    """Map styleId -> (is_bold, color_hex) resolved across `basedOn` chain."""
    if not styles_bytes:
        return {}
    try:
        s_root = docx_xml_utils.parse_safe_openxml_bytes(styles_bytes)
    except Exception:
        return {}
    raw_styles: Dict[str, Tuple[Optional[str], Optional[ET.Element], Optional[ET.Element]]] = {}
    for st in s_root.findall(f"{W}style"):
        sid = st.attrib.get(f"{W}styleId", "").strip()
        if not sid:
            continue
        based_el = st.find(f"{W}basedOn")
        based_id = based_el.attrib.get(f"{W}val", "").strip() if based_el is not None else None
        p_rpr = st.find(f"{W}pPr/{W}rPr")
        s_rpr = st.find(f"{W}rPr")
        raw_styles[sid] = (based_id, p_rpr, s_rpr)

    resolved_map: Dict[str, Tuple[Optional[bool], Optional[str]]] = {}

    def _resolve(sid: str, visited: set) -> Tuple[Optional[bool], Optional[str]]:
        if sid in resolved_map:
            return resolved_map[sid]
        if sid not in raw_styles or sid in visited:
            return (None, None)
        visited.add(sid)
        based_id, p_rpr, s_rpr = raw_styles[sid]
        b_val, c_val = _resolve(based_id, visited) if based_id else (None, None)
        for rpr_cand in (p_rpr, s_rpr):
            fb = _flag_el_truthy(rpr_cand, "b")
            if fb is not None:
                b_val = fb
            fc = _extract_rpr_color(rpr_cand)
            if fc is not None:
                c_val = fc
        resolved_map[sid] = (b_val, c_val)
        return (b_val, c_val)

    for k in raw_styles:
        _resolve(k, set())
    return resolved_map


def _extract_cell_blue_bold_spans(
    tc: ET.Element,
    style_map: Dict[str, Tuple[Optional[bool], Optional[str]]],
) -> Tuple[str, List[Dict]]:
    """
    Extract plain text and contiguous Blue+Bold spans from `tc`.
    Returns `(full_text, spans)` where each span is:
      `{'text': str, 'raw_start': int, 'raw_end': int, 'citation_hint': str, 'starts_at_zero': bool, 'ends_at_end': bool}`.
    """
    chars: List[str] = []
    bb_mask: List[bool] = []

    p_list = tc.findall("w:p", NS)
    for p_idx, p in enumerate(p_list):
        if p_idx > 0:
            chars.append("\n")
            bb_mask.append(False)

        pPr = p.find("w:pPr", NS)
        p_style_b, p_style_c = (None, None)
        if pPr is not None:
            ps_el = pPr.find("w:pStyle", NS)
            if ps_el is not None:
                ps_id = ps_el.attrib.get(f"{W}val", "").strip()
                p_style_b, p_style_c = style_map.get(ps_id, (None, None))
            p_rpr = pPr.find("w:rPr", NS)
            # Note: paragraph mark rPr applies to the paragraph mark itself in Word, not runs,
            # unless style set it; keep p_style_b / p_style_c from pStyle only.
            _ = p_rpr

        def _walk_p(node: ET.Element):
            for ch in node:
                loc = _local_name(ch.tag)
                if loc in ("pPr", "del", "moveFrom", "rPrChange", "pPrChange"):
                    continue
                if loc == "r":
                    rPr = ch.find("w:rPr", NS)
                    r_b, r_c = p_style_b, p_style_c
                    if rPr is not None:
                        rs_el = rPr.find("w:rStyle", NS)
                        if rs_el is not None:
                            rs_id = rs_el.attrib.get(f"{W}val", "").strip()
                            sb, sc = style_map.get(rs_id, (None, None))
                            if sb is not None:
                                r_b = sb
                            if sc is not None:
                                r_c = sc
                        fb = _flag_el_truthy(rPr, "b")
                        if fb is not None:
                            r_b = fb
                        fc = _extract_rpr_color(rPr)
                        if fc is not None:
                            r_c = fc
                    is_bb = bool(r_b) and _is_blue_hex_color(r_c)
                    for sub in ch:
                        sloc = _local_name(sub.tag)
                        if sloc == "t" and sub.text:
                            for c_ch in sub.text:
                                chars.append(c_ch)
                                bb_mask.append(is_bb)
                        elif sloc == "tab":
                            chars.append("\t")
                            bb_mask.append(is_bb)
                        elif sloc == "noBreakHyphen":
                            chars.append("-")
                            bb_mask.append(is_bb)
                        elif sloc == "br" and sub.attrib.get(f"{W}type", "") not in ("page", "column"):
                            chars.append("\n")
                            bb_mask.append(is_bb)
                else:
                    _walk_p(ch)

        _walk_p(p)

    full_text = "".join(chars)
    n = len(full_text)
    if n == 0:
        return "", []

    raw_ranges: List[Tuple[int, int]] = []
    i = 0
    while i < n:
        if bb_mask[i]:
            j = i + 1
            while j < n and bb_mask[j]:
                j += 1
            raw_ranges.append((i, j))
            i = j
        else:
            i += 1

    if not raw_ranges:
        return full_text, []

    # Merge adjacent blue+bold spans separated only by internal unbolded punctuation/whitespace
    # (never merging across closing-quote + opening-quote boundary `” ... “`)
    merged_ranges: List[Tuple[int, int]] = [raw_ranges[0]]
    for s_cur, e_cur in raw_ranges[1:]:
        s_prev, e_prev = merged_ranges[-1]
        gap_Window = full_text[max(0, e_prev - 1) : min(n, s_cur + 1)]
        gap = full_text[e_prev:s_cur]
        if (
            len(gap) <= 8
            and _PUNCT_BRIDGE_ONLY_RE.match(gap)
            and not _QUOTE_BOUNDARY_SPLIT_RE.search(gap_Window)
        ):
            merged_ranges[-1] = (s_prev, e_cur)
        else:
            merged_ranges.append((s_cur, e_cur))

    spans_out: List[Dict] = []
    non_ws_first = len(full_text) - len(full_text.lstrip(" \t\r\n\u3000“\"'‘「『"))
    non_ws_last = len(full_text.rstrip(" \t\r\n\u3000”\"'’」』"))

    for s0, e0 in merged_ranges:
        # Trim outer quotes & whitespace while preserving internal quotes (e.g. 论到“信”)
        s_trim, e_trim = s0, e0
        while s_trim < e_trim and (full_text[s_trim].isspace() or full_text[s_trim] in "“\"‘「『«"):
            s_trim += 1
        while e_trim > s_trim and (full_text[e_trim - 1].isspace() or full_text[e_trim - 1] in "”\"’」』»"):
            e_trim -= 1
        seg = full_text[s_trim:e_trim].strip()
        if not seg:
            continue

        # Capture citation hint right after the quote (`《话・卷一…・论到“信”，你怎么认识》` or `(The Word, Vol. 1...)`)
        tail_ctx = full_text[e0 : min(n, e0 + 140)]
        cit_hint = ""
        m_bk = _CITATION_BOOK_RE.search(tail_ctx[:100])
        if m_bk:
            bk_inner = m_bk.group(1).strip()
            parts = [p.strip() for p in re.split(r"[・·•/]+", bk_inner) if p.strip()]
            cit_hint = parts[-1] if parts else bk_inner
        else:
            m_en_cit = _EN_CITATION_PAREN_RE.search(tail_ctx)
            if m_en_cit:
                cit_hint = m_en_cit.group(0)

        spans_out.append({
            "text": seg,
            "raw_start": s_trim,
            "raw_end": e_trim,
            "citation_hint": cit_hint,
            "starts_at_zero": s0 <= non_ws_first + 2,
            "ends_at_end": e0 >= non_ws_last - 2,
        })

    return full_text, spans_out


def _is_sermon_header_or_byline_row(
    r_idx: int,
    zh_txt: str,
    en_txt: str,
    sermon_title_norms: set,
) -> bool:
    if r_idx > 2:
        return False
    zh_s = zh_txt.strip()
    en_s = en_txt.strip()
    if not zh_s and not en_s:
        return True
    f_norm, _, c_norm = _norm_sermon_title_pair(zh_s)
    if r_idx == 0:
        if f_norm in sermon_title_norms or c_norm in sermon_title_norms:
            return True
        if len(zh_s) <= 60 and "“" not in zh_s and '"' not in zh_s and "。" not in zh_s:
            return True
    if r_idx == 1 and len(zh_s) <= 40 and "。" not in zh_s:
        if re.match(r"^(?:By\s+|Author\b)", en_s, re.IGNORECASE):
            return True
    return False


def extract_sermon_quotes(docx_path: Path) -> Dict:
    """
    Extract all quoted Blue+Bold God's words from a sermon `.docx` (2-column `[中文 | 英文]` or standalone).
    Returns `{'sermon_title': str, 'docx_path': str, 'quotes': List[Dict]}`.
    """
    p = Path(docx_path).resolve()
    with zipfile.ZipFile(p, "r") as zf:
        docx_xml_utils._validate_docx_zip(zf)
        doc_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        styles_bytes = (
            docx_xml_utils.read_docx_member_bounded(zf, "word/styles.xml")
            if "word/styles.xml" in zf.namelist()
            else None
        )

    root = docx_xml_utils.parse_safe_openxml_bytes(doc_bytes)
    style_map = _build_style_rpr_map(styles_bytes)
    body = root.find("w:body", NS)
    if body is None:
        return {"sermon_title": p.stem, "docx_path": str(p), "quotes": []}

    top_heading = ""
    for ch in body:
        loc = _local_name(ch.tag)
        if loc == "p":
            pt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if pt and len(pt) <= 160:
                top_heading = pt
                break
        elif loc == "tbl":
            break

    tbls = body.findall("w:tbl", NS)
    sermon_title = top_heading
    if not sermon_title and tbls:
        trs0 = tbls[0].findall("w:tr", NS)
        if trs0 and trs0[0].findall("w:tc", NS):
            r0_t = _extract_cell_text_accepted(trs0[0].findall("w:tc", NS)[0]).strip()
            if r0_t and len(r0_t) <= 120:
                sermon_title = r0_t
    if not sermon_title:
        sermon_title = p.stem.strip()

    title_norms = set()
    for cand_t in (sermon_title, p.stem):
        fn, _, cn = _norm_sermon_title_pair(cand_t)
        if fn:
            title_norms.add(fn)
        if cn:
            title_norms.add(cn)

    raw_row_items: List[Dict] = []
    if tbls:
        for t_idx, tbl in enumerate(tbls):
            trs = tbl.findall("w:tr", NS)
            for r_idx, tr in enumerate(trs):
                tcs = tr.findall("w:tc", NS)
                if not tcs:
                    continue
                zh_full, zh_spans = _extract_cell_blue_bold_spans(tcs[0], style_map)
                en_full, en_spans = (
                    _extract_cell_blue_bold_spans(tcs[1], style_map)
                    if len(tcs) >= 2
                    else ("", [])
                )
                if t_idx == 0 and _is_sermon_header_or_byline_row(r_idx, zh_full, en_full, title_norms):
                    continue
                # Filter out tiny noise (< 4 Chinese/alnum chars)
                zh_spans = [s for s in zh_spans if len(normalize_cn_loose(s["text"])) >= 4]
                en_spans = [s for s in en_spans if len(re.sub(r"\W+", "", s["text"])) >= 6]
                if not zh_spans:
                    continue
                raw_row_items.append({
                    "tbl_idx": t_idx,
                    "row_idx": r_idx,
                    "zh_full": zh_full,
                    "en_full": en_full,
                    "zh_spans": zh_spans,
                    "en_spans": en_spans,
                })
    else:
        # Fallback for single-column paragraphs if a sermon has no table
        fake_tc = ET.Element(f"{W}tc")
        for ch_p in body.findall("w:p", NS)[1 if top_heading else 0 :]:
            fake_tc.append(copy.deepcopy(ch_p))
        zh_full, zh_spans = _extract_cell_blue_bold_spans(fake_tc, style_map)
        zh_spans = [s for s in zh_spans if len(normalize_cn_loose(s["text"])) >= 4]
        if zh_spans:
            raw_row_items.append({
                "tbl_idx": 0,
                "row_idx": 1,
                "zh_full": zh_full,
                "en_full": "",
                "zh_spans": zh_spans,
                "en_spans": [],
            })

    quotes: List[Dict] = []
    for item in raw_row_items:
        z_list = item["zh_spans"]
        e_list = item["en_spans"]
        if len(z_list) == len(e_list):
            paired = [(z_list[k], e_list[k]["text"]) for k in range(len(z_list))]
        elif len(z_list) == 1 and len(e_list) > 1:
            paired = [(z_list[0], " ".join(x["text"] for x in e_list))]
        else:
            paired = [
                (z_list[k], e_list[k]["text"] if k < len(e_list) else "")
                for k in range(len(z_list))
            ]

        for sub_i, (z_sp, e_txt) in enumerate(paired):
            quotes.append({
                "tbl_idx": item["tbl_idx"],
                "row_idx": item["row_idx"],
                "sub_idx": sub_i,
                "zh_quote": z_sp["text"],
                "en_quote": e_txt,
                "all_row_en_quotes": [x["text"] for x in e_list],
                "citation_hint": z_sp["citation_hint"],
                "starts_at_zero": bool(z_sp["starts_at_zero"] and sub_i == 0),
                "ends_at_end": bool(z_sp["ends_at_end"] and sub_i == len(paired) - 1),
            })

    return {
        "sermon_title": sermon_title,
        "docx_path": str(p),
        "quotes": quotes,
    }


# ---------------------------------------------------------------------------
# 3. Fast 2-Column `[中文 | 英文]` God's-Words Master Library Index & Matcher
# ---------------------------------------------------------------------------

def _clean_library_article_display_title(raw_title: str) -> str:
    s = (raw_title or "").strip().strip("《》")
    s = _LANG_FILE_PREFIX_RE.sub("", s).strip(" _")
    # Strip trailing _2026xxxx dates while keeping meaningful parenthetical suffixes if part of title
    s = re.sub(r"[\s_]+(?:19|20)\d{6}[\s_]*$", "", s).strip(" _")
    return s


def _norm_lib_title_key(title: str) -> str:
    s = _clean_library_article_display_title(title)
    s = re.sub(r"^(?:\d+(?:-\d+)*(?:[\s_]+\d{2,4})?[\s_]+)", "", s)
    s = _TRAILING_DATE_TAG_RE.sub("", s)
    return re.sub(r"[^\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+", "", s).lower()


def _build_cn_loose_with_map(raw_cn: str) -> Tuple[str, List[int]]:
    loose_chars: List[str] = []
    idx_map: List[int] = []
    for i, ch in enumerate(raw_cn):
        if _CN_LOOSE_KEEP_CHAR_RE.match(ch):
            loose_chars.append(ch.lower())
            idx_map.append(i)
    return "".join(loose_chars), idx_map


def _parse_single_bilingual_lib_docx(task: Tuple[int, str, str]) -> List[Dict]:
    file_order, rel_posix, abs_path_str = task
    p = Path(abs_path_str)
    stem_disp = _clean_library_article_display_title(p.stem)
    try:
        with zipfile.ZipFile(abs_path_str, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
    except Exception:
        return []

    body = root.find("w:body", NS)
    if body is None:
        return []

    tbl_count = len(body.findall("w:tbl", NS))
    rows_out: List[Dict] = []
    pending_headings: List[str] = []
    tbl_seq = 0

    for ch in body:
        loc = _local_name(ch.tag)
        if loc == "p":
            pt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if pt and len(pt) <= 200:
                pending_headings.append(pt)
        elif loc == "tbl":
            trs = ch.findall("w:tr", NS)
            # Determine best display article title for this table
            if tbl_count == 1 and stem_disp:
                art_title = stem_disp
            elif pending_headings:
                art_title = _clean_library_article_display_title(pending_headings[-1])
            else:
                art_title = stem_disp

            if trs:
                tcs0 = trs[0].findall("w:tc", NS)
                if tcs0:
                    r0_cn = _extract_cell_text_accepted(tcs0[0]).strip()
                    if tbl_count > 1 and not pending_headings and r0_cn and len(r0_cn) <= 90:
                        art_title = _clean_library_article_display_title(r0_cn)

            title_keys = set()
            for cand_t in ([art_title, stem_disp] + pending_headings[-2:]):
                nk = _norm_lib_title_key(cand_t)
                if nk:
                    title_keys.add(nk)
                for sub_t in re.split(r"[・·•>›/]+", cand_t):
                    snk = _norm_lib_title_key(sub_t)
                    if snk:
                        title_keys.add(snk)

            cur_art_title = art_title
            for r_idx, tr in enumerate(trs):
                tcs = tr.findall("w:tc", NS)
                if len(tcs) < 2:
                    continue
                cn_txt = _extract_cell_text_accepted(tcs[0])
                en_txt = _extract_cell_text_accepted(tcs[1])
                cn_loose, loose_map = _build_cn_loose_with_map(cn_txt)
                if not cn_loose:
                    continue

                # If an anthology table has inline chapter title rows, update cur_art_title dynamically
                if tbl_count == 1 and len(trs) > 40 and len(cn_txt.strip()) <= 50 and "。" not in cn_txt and "\n" not in cn_txt.strip():
                    # Possible inline section/article header inside a volume-wide table
                    if re.match(r"^(?:第[一二三四五六七八九十百\d]+篇|\d+(?:-\d+)*\s+\S+)", cn_txt.strip()):
                        cur_art_title = _clean_library_article_display_title(cn_txt.strip())

                row_title_keys = set(title_keys)
                rnk = _norm_lib_title_key(cur_art_title)
                if rnk:
                    row_title_keys.add(rnk)

                rows_out.append({
                    "para_key": f"{normalize_cn(cur_art_title)}::{normalize_cn(cn_txt)}",
                    "sort_key": (file_order, tbl_seq, r_idx),
                    "abs_path": abs_path_str,
                    "rel_path": rel_posix,
                    "tbl_idx": tbl_seq,
                    "row_idx": r_idx,
                    "article_title": cur_art_title or stem_disp,
                    "title_keys": frozenset(row_title_keys),
                    "cn_text": cn_txt,
                    "en_text": en_txt,
                    "cn_loose": cn_loose,
                    "loose_to_raw": loose_map,
                })
            pending_headings = []
            tbl_seq += 1

    return rows_out


class BilingualLibraryIndex:
    def __init__(self, rows: List[Dict], file_count: int):
        self.rows = rows
        self.file_count = file_count
        self.gram4_postings: Dict[str, List[int]] = {}
        self.title_to_rows: Dict[str, List[int]] = {}

        for idx, r in enumerate(rows):
            for tk in r["title_keys"]:
                self.title_to_rows.setdefault(tk, []).append(idx)
            s = r["cn_loose"]
            n = len(s)
            if n >= 4:
                seen_g = set()
                # Stride 1 for short paragraphs, stride 2 for long paragraphs while query probes all 4-grams!
                step = 1 if n <= 120 else 2
                for pos in range(0, n - 3, step):
                    g = s[pos : pos + 4]
                    if g not in seen_g:
                        seen_g.add(g)
                        self.gram4_postings.setdefault(g, []).append(idx)
                last_g = s[n - 4 : n]
                if last_g not in seen_g:
                    self.gram4_postings.setdefault(last_g, []).append(idx)

    def retrieve_candidates(self, query_cn: str, citation_hint: str = "", top_k: int = 35) -> List[Dict]:
        q_loose = normalize_cn_loose(query_cn)
        cand_scores: Dict[int, int] = {}

        if len(q_loose) >= 4:
            q_grams = {q_loose[i : i + 4] for i in range(len(q_loose) - 3)}
            for g in q_grams:
                plist = self.gram4_postings.get(g)
                if plist:
                    for r_i in plist:
                        cand_scores[r_i] = cand_scores.get(r_i, 0) + 1

        hint_key = _norm_lib_title_key(citation_hint) if citation_hint else ""
        if hint_key:
            for tk, r_list in self.title_to_rows.items():
                if hint_key == tk or (len(hint_key) >= 3 and (hint_key in tk or tk in hint_key)):
                    for r_i in r_list:
                        cand_scores[r_i] = cand_scores.get(r_i, 0) + 6

        if not cand_scores:
            if len(q_loose) >= 2:
                return [r for r in self.rows if q_loose in r["cn_loose"]][:top_k]
            return []

        ranked = sorted(cand_scores.items(), key=lambda kv: kv[1], reverse=True)[:top_k]
        return [self.rows[r_i] for r_i, _ in ranked]


def load_bilingual_library_index(
    bilingual_lib_dir: Union[str, Path],
    log_fn: Optional[Callable[[str], None]] = None,
) -> BilingualLibraryIndex:
    t0 = time.perf_counter()
    lib_p = Path(bilingual_lib_dir).resolve()
    if not lib_p.exists():
        raise FileNotFoundError(f"找不到中英神话总库路径：{lib_p}")

    files_meta: List[Tuple[str, str, int, int]] = []
    if lib_p.is_file():
        st = lib_p.stat()
        files_meta.append((lib_p.name, str(lib_p), st.st_mtime_ns, st.st_size))
    else:
        for root_d, dirnames, filenames in os.walk(lib_p):
            dirnames[:] = [
                d for d in sorted(dirnames)
                if not d.startswith(".") and not any(k in d.lower() for k in ("output", "temp", "初筛", "排查神话"))
            ]
            for fn in sorted(filenames):
                if not fn.lower().endswith(".docx") or _is_generated_sermon_artifact(fn):
                    continue
                fp = Path(root_d) / fn
                try:
                    st = fp.stat()
                except OSError:
                    continue
                rel = fp.relative_to(lib_p).as_posix()
                files_meta.append((rel, str(fp.resolve()), st.st_mtime_ns, st.st_size))

    def _nat_rel_key(item):
        return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", item[0])]

    files_meta.sort(key=_nat_rel_key)
    sig = tuple((rel, mt, sz) for rel, _, mt, sz in files_meta)
    cache_key = os.path.normcase(str(lib_p))

    with _LIB_CACHE_LOCK:
        cached = _LIB_INDEX_CACHE.get(cache_key)
        if cached is not None and cached[0] == sig:
            if log_fn:
                log_fn(
                    f"📚 中英总库索引已命中内存缓存：共 {cached[1].file_count} 份文档、"
                    f"{len(cached[1].rows)} 个神话段落（0.00s）"
                )
            return cached[1]

        tasks = [(i, rel, abs_s) for i, (rel, abs_s, _, _) in enumerate(files_meta)]
        all_rows: List[Dict] = []
        if tasks:
            workers = max(1, min(8, len(tasks)))
            if workers == 1:
                parsed = [_parse_single_bilingual_lib_docx(tasks[0])]
            else:
                with ThreadPoolExecutor(max_workers=workers) as ex:
                    parsed = list(ex.map(_parse_single_bilingual_lib_docx, tasks))
            for r_sub in parsed:
                all_rows.extend(r_sub)

        idx_obj = BilingualLibraryIndex(all_rows, len(files_meta))
        _LIB_INDEX_CACHE[cache_key] = (sig, idx_obj)
        if log_fn:
            log_fn(
                f"📚 中英总库索引加载完成：共 {len(files_meta)} 份文档、{len(all_rows)} 个神话段落"
                f"（耗时 {time.perf_counter() - t0:.2f}s）"
            )
        return idx_obj


def _expand_span_terminal_punct(text: str, s: int, e: int) -> Tuple[int, int]:
    n = len(text)
    s = max(0, min(n, s))
    e = max(s, min(n, e))
    # Include trailing sentence punctuation (`。？！；.?!;`) immediately following matched quote
    while e < n and text[e] in "。？！；.?!;":
        e += 1
    # If an opening quote immediately precedes `s` and a closing quote immediately follows `e`, wrap both symmetrically
    if s > 0 and e < n and text[s - 1] in "“‘「『" and text[e] in "”’」』":
        s -= 1
        e += 1
    elif e < n and text[e] in "”’」』" and any(q in text[s:e] for q in "“‘「『"):
        e += 1
    return s, e


def _en_lexical_overlap(en_quote: str, lib_en: str) -> float:
    if not en_quote or not lib_en:
        return 0.0
    q_clean = _PRONOUN_TAG_RE.sub("", en_quote.lower())
    l_clean = _PRONOUN_TAG_RE.sub("", lib_en.lower())
    q_words = [m.group(0) for m in _EN_WORD_SPAN_RE.finditer(q_clean) if len(m.group(0)) >= 3]
    if not q_words:
        return 0.0
    l_set = {m.group(0) for m in _EN_WORD_SPAN_RE.finditer(l_clean)}
    hits = sum(1 for w in q_words if w in l_set)
    return hits / len(q_words)


def locate_en_used_span(
    lib_en: str,
    en_quote: str,
    zh_span: Tuple[int, int],
    lib_cn_len: int,
) -> Tuple[int, int]:
    """
    Locate `[en_s, en_e)` in `lib_en` corresponding to `en_quote` (tolerating `you(s)`/`you(pl)` tags,
    smart vs straight quotes, and minor wording updates), falling back to proportional sentence mapping.
    """
    n_en = len(lib_en)
    if n_en == 0:
        return (0, 0)

    clean_q = (en_quote or "").strip().strip(_OUTER_QUOTES_CHARS).strip()
    if clean_q:
        # 1. Fast fuzzy substring match
        direct = docx_xml_utils.find_fuzzy_substring_span(lib_en, clean_q)
        if direct is not None:
            return _expand_span_terminal_punct(lib_en, direct[0], direct[1])

        # 2. Pronoun-tag (`(s)`/`(pl)`) & punctuation agnostic word-token sequence alignment
        lib_tokens: List[Tuple[int, int, str]] = []
        i = 0
        while i < n_en:
            m_w = _EN_WORD_SPAN_RE.match(lib_en, i)
            if m_w:
                w_start, w_end = m_w.start(), m_w.end()
                w_norm = m_w.group(0).lower().replace("’", "'")
                m_tag = _PRONOUN_TAG_RE.match(lib_en, w_end)
                if m_tag:
                    w_end = m_tag.end()
                lib_tokens.append((w_start, w_end, w_norm))
                i = w_end
            else:
                i += 1

        q_clean_no_tag = _PRONOUN_TAG_RE.sub("", clean_q)
        q_words = [m.group(0).lower().replace("’", "'") for m in _EN_WORD_SPAN_RE.finditer(q_clean_no_tag)]

        if lib_tokens and q_words:
            lib_words = [t[2] for t in lib_tokens]
            m_len = len(q_words)
            # Check exact contiguous word match after stripping `(s)`/`(pl)`
            for k in range(0, len(lib_words) - m_len + 1):
                if lib_words[k : k + m_len] == q_words:
                    return _expand_span_terminal_punct(lib_en, lib_tokens[k][0], lib_tokens[k + m_len - 1][1])

            # Sliding-window SequenceMatcher over word tokens for minor translation revisions
            win_len = min(len(lib_words), max(m_len + 16, int(m_len * 1.35)))
            step = max(1, m_len // 4)
            best_ratio = 0.0
            best_tok_range: Optional[Tuple[int, int]] = None
            for w0 in range(0, max(1, len(lib_words) - win_len + 1), step):
                sub_w = lib_words[w0 : w0 + win_len]
                sm = difflib.SequenceMatcher(None, q_words, sub_w, autojunk=False)
                blocks = [b for b in sm.get_matching_blocks() if b.size > 0]
                matched = sum(b.size for b in blocks)
                ratio = matched / max(1, m_len)
                if blocks and ratio > best_ratio:
                    best_ratio = ratio
                    best_tok_range = (w0 + blocks[0].b, w0 + blocks[-1].b + blocks[-1].size - 1)
            # Also check tail window explicitly
            if len(lib_words) > win_len:
                w0 = len(lib_words) - win_len
                sub_w = lib_words[w0:]
                sm = difflib.SequenceMatcher(None, q_words, sub_w, autojunk=False)
                blocks = [b for b in sm.get_matching_blocks() if b.size > 0]
                matched = sum(b.size for b in blocks)
                ratio = matched / max(1, m_len)
                if blocks and ratio > best_ratio:
                    best_ratio = ratio
                    best_tok_range = (w0 + blocks[0].b, w0 + blocks[-1].b + blocks[-1].size - 1)

            if best_tok_range is not None and best_ratio >= 0.62:
                t_s, t_e = best_tok_range
                return _expand_span_terminal_punct(lib_en, lib_tokens[t_s][0], lib_tokens[t_e][1])

    # 3. Fallback: proportional sentence mapping from Chinese `[zh_s, zh_e)` onto English sentences
    if lib_cn_len > 0:
        r0 = max(0.0, min(1.0, zh_span[0] / lib_cn_len))
        r1 = max(r0, min(1.0, zh_span[1] / lib_cn_len))
        if r0 <= 0.03 and r1 >= 0.97:
            return (0, n_en)
        en_sents: List[Tuple[int, int]] = []
        cur = 0
        for m_s in re.finditer(r"[.?!]+(?:[”’\"'\)\]]*)\s*", lib_en):
            en_sents.append((cur, m_s.end()))
            cur = m_s.end()
        if cur < n_en:
            en_sents.append((cur, n_en))
        if en_sents:
            est_a = int(round(r0 * n_en))
            est_b = max(est_a + 1, int(round(r1 * n_en)))
            picked = [
                (sa, sb)
                for (sa, sb) in en_sents
                if sb > est_a and sa < est_b
            ]
            if not picked:
                mid = (est_a + est_b) * 0.5
                picked = [min(en_sents, key=lambda pair: abs(((pair[0] + pair[1]) * 0.5) - mid))]
            s_out = picked[0][0]
            e_out = picked[-1][1]
            while e_out > s_out and lib_en[e_out - 1].isspace():
                e_out -= 1
            return (s_out, e_out)

    return (0, n_en)


def match_quote_to_library(
    zh_quote: str,
    en_quote: str,
    citation_hint: str,
    lib_idx: BilingualLibraryIndex,
    all_row_en_quotes: Sequence[str] = (),
) -> Optional[Dict]:
    """
    Match `(zh_quote, en_quote, citation_hint)` against `lib_idx`.
    Returns `{'row': dict, 'zh_span': (s, e), 'en_span': (s, e), 'matched_en_quote': str, 'score': float}` or None.
    """
    q_loose = normalize_cn_loose(zh_quote)
    if len(q_loose) < 4:
        return None

    cands = lib_idx.retrieve_candidates(zh_quote, citation_hint=citation_hint, top_k=40)
    if not cands:
        return None

    hint_key = _norm_lib_title_key(citation_hint) if citation_hint else ""

    def _title_bonus(cand: Dict) -> float:
        if not hint_key:
            return 0.0
        for tk in cand["title_keys"]:
            if hint_key == tk:
                return 0.35
            if len(hint_key) >= 3 and (hint_key in tk or tk in hint_key):
                return 0.25
        return 0.0

    best_match: Optional[Dict] = None
    best_total_score = 0.0

    for cand in cands:
        c_loose = cand["cn_loose"]
        l_map = cand["loose_to_raw"]
        if len(c_loose) < max(4, int(len(q_loose) * 0.75)):
            continue

        zh_raw_span: Optional[Tuple[int, int]] = None
        cn_sim = 0.0

        pos = c_loose.find(q_loose)
        if pos >= 0:
            cn_sim = 1.0
            zh_raw_span = (l_map[pos], l_map[pos + len(q_loose) - 1] + 1)
        else:
            # Sliding-window SequenceMatcher over `c_loose`
            q_len = len(q_loose)
            win = min(len(c_loose), max(q_len + 24, int(q_len * 1.25)))
            step = max(1, q_len // 3)
            best_local_ratio = 0.0
            best_l_range: Optional[Tuple[int, int]] = None
            offsets = list(range(0, max(1, len(c_loose) - win + 1), step))
            if len(c_loose) > win and (len(c_loose) - win) not in offsets:
                offsets.append(len(c_loose) - win)
            for off in offsets:
                sub_c = c_loose[off : off + win]
                sm = difflib.SequenceMatcher(None, q_loose, sub_c, autojunk=False)
                blocks = [b for b in sm.get_matching_blocks() if b.size >= 2]
                matched = sum(b.size for b in blocks)
                ratio = matched / q_len
                if blocks and ratio > best_local_ratio:
                    best_local_ratio = ratio
                    best_l_range = (off + blocks[0].b, off + blocks[-1].b + blocks[-1].size - 1)
            if best_l_range is not None and best_local_ratio >= 0.82:
                cn_sim = best_local_ratio
                zh_raw_span = (l_map[best_l_range[0]], l_map[best_l_range[1]] + 1)

        if zh_raw_span is None or cn_sim < 0.82:
            continue

        # Pick best English quote if row had unequal zh/en span counts
        chosen_en_q = en_quote
        en_ov = _en_lexical_overlap(chosen_en_q, cand["en_text"])
        if all_row_en_quotes and (not chosen_en_q or en_ov < 0.35):
            for alt_eq in all_row_en_quotes:
                alt_ov = _en_lexical_overlap(alt_eq, cand["en_text"])
                if alt_ov > en_ov:
                    en_ov = alt_ov
                    chosen_en_q = alt_eq

        total_sc = cn_sim + _title_bonus(cand) + en_ov * 0.25
        if total_sc > best_total_score:
            best_total_score = total_sc
            zh_exp = _expand_span_terminal_punct(cand["cn_text"], zh_raw_span[0], zh_raw_span[1])
            en_exp = locate_en_used_span(
                cand["en_text"],
                chosen_en_q,
                zh_exp,
                len(cand["cn_text"]),
            )
            best_match = {
                "row": cand,
                "zh_span": zh_exp,
                "en_span": en_exp,
                "matched_en_quote": chosen_en_q,
                "cn_sim": cn_sim,
                "score": total_sc,
            }

    return best_match


def _merge_intervals(spans: Sequence[Tuple[int, int]]) -> List[Tuple[int, int]]:
    valid = sorted((int(a), int(b)) for a, b in spans if int(b) > int(a))
    if not valid:
        return []
    merged = [valid[0]]
    for s, e in valid[1:]:
        ps, pe = merged[-1]
        if s <= pe + 1:
            merged[-1] = (ps, max(pe, e))
        else:
            merged.append((s, e))
    return merged


# ---------------------------------------------------------------------------
# 4. Standard Word 2016+ Bilingual Output & Duplicate Report `.docx` Writer
# ---------------------------------------------------------------------------

def _write_standard_word_package(out_path: Path, doc_root: ET.Element) -> Path:
    """Write a 100% OPC-valid Word 2016+ `.docx` package (passes python-docx, .NET OPC & 网传)."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc_bytes = docx_xml_utils.serialize_document_xml_with_standard_ns(doc_root)
    ft_bytes = docx_xml_utils.synthesize_font_table_xml(doc_root)
    now_iso = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")

    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<Types xmlns="{CONTENT_TYPES_URI}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        '<Override PartName="/word/webSettings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.webSettings+xml"/>'
        '<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        "</Types>"
    ).encode("utf-8")

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<Relationships xmlns="{PKG_REL_URI}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<Relationships xmlns="{PKG_REL_URI}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings" Target="webSettings.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<w:styles xmlns:w="{W_URI}">'
        '<w:docDefaults>'
        '<w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Georgia" w:eastAsia="宋体" w:hAnsi="Georgia" w:cs="Georgia"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        '<w:lang w:val="en-US" w:eastAsia="zh-CN"/>'
        '</w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="400" w:lineRule="exact"/></w:pPr></w:pPrDefault>'
        '</w:docDefaults>'
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>'
        '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
        '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar>'
        '</w:tblPr></w:style>'
        "</w:styles>"
    ).encode("utf-8")

    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<w:settings xmlns:w="{W_URI}">'
        '<w:zoom w:percent="100"/>'
        '<w:defaultTabStop w:val="720"/>'
        '<w:characterSpacingControl w:val="doNotCompress"/>'
        '<w:compat>'
        '<w:useFELayout/>'
        '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>'
        '</w:compat>'
        "</w:settings>"
    ).encode("utf-8")

    web_settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<w:webSettings xmlns:w="{W_URI}"><w:allowPNG/></w:webSettings>'
    ).encode("utf-8")

    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        "<dc:creator>整理组</dc:creator>"
        "<cp:lastModifiedBy>整理组</cp:lastModifiedBy>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>'
        "</cp:coreProperties>"
    ).encode("utf-8")

    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Template>Normal.dotm</Template>"
        "<Application>Microsoft Office Word</Application>"
        "<AppVersion>16.0000</AppVersion>"
        "</Properties>"
    ).encode("utf-8")

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("word/document.xml", doc_bytes)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/settings.xml", settings_xml)
        zf.writestr("word/webSettings.xml", web_settings_xml)
        zf.writestr("word/fontTable.xml", ft_bytes)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("docProps/app.xml", app_xml)

    return out_path


def _make_article_heading_paragraph(title_text: str, space_before: int = 160) -> ET.Element:
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
    ET.SubElement(
        pPr,
        f"{W}spacing",
        {f"{W}before": str(space_before), f"{W}after": "60", f"{W}line": "400", f"{W}lineRule": "exact"},
    )
    ET.SubElement(pPr, f"{W}outlineLvl", {f"{W}val": "1"})
    r = ET.SubElement(p, f"{W}r")
    rPr = ET.SubElement(r, f"{W}rPr")
    ET.SubElement(
        rPr,
        f"{W}rFonts",
        {f"{W}ascii": "Georgia", f"{W}hAnsi": "Georgia", f"{W}eastAsia": "宋体", f"{W}cs": "Georgia"},
    )
    ET.SubElement(rPr, f"{W}b")
    ET.SubElement(rPr, f"{W}bCs")
    ET.SubElement(rPr, f"{W}color", {f"{W}val": "0000FF"})
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "28"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "28"})
    t = ET.SubElement(r, f"{W}t")
    if title_text.startswith(" ") or title_text.endswith(" "):
        t.attrib[XML_SPACE] = "preserve"
    t.text = title_text
    return p


def _make_shaded_cell(
    width_dxa: int,
    full_text: str,
    used_spans: Sequence[Tuple[int, int]],
    is_english: bool = False,
    first_line_indent: int = 480,
    font_sz_half_pt: str = "24",
    bold: bool = False,
    header_fill: Optional[str] = None,
) -> ET.Element:
    tc = ET.Element(f"{W}tc")
    tcPr = ET.SubElement(tc, f"{W}tcPr")
    ET.SubElement(tcPr, f"{W}tcW", {f"{W}w": str(width_dxa), f"{W}type": "dxa"})
    if header_fill:
        ET.SubElement(tcPr, f"{W}shd", {f"{W}val": "clear", f"{W}color": "auto", f"{W}fill": header_fill})
    ET.SubElement(tcPr, f"{W}vAlign", {f"{W}val": "top"})

    lines = full_text.split("\n") if full_text else [""]
    font_ascii = "Georgia" if is_english else "宋体"
    base_rPr = ET.Element(f"{W}rPr")
    ET.SubElement(
        base_rPr,
        f"{W}rFonts",
        {f"{W}ascii": font_ascii, f"{W}hAnsi": font_ascii, f"{W}eastAsia": "宋体", f"{W}cs": font_ascii},
    )
    if bold:
        ET.SubElement(base_rPr, f"{W}b")
        ET.SubElement(base_rPr, f"{W}bCs")
    ET.SubElement(base_rPr, f"{W}sz", {f"{W}val": font_sz_half_pt})
    ET.SubElement(base_rPr, f"{W}szCs", {f"{W}val": font_sz_half_pt})

    for line_txt in lines:
        p = ET.SubElement(tc, f"{W}p")
        pPr = ET.SubElement(p, f"{W}pPr")
        ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
        ET.SubElement(
            pPr,
            f"{W}spacing",
            {f"{W}before": "0", f"{W}after": "0", f"{W}line": "400", f"{W}lineRule": "exact"},
        )
        if first_line_indent > 0:
            ET.SubElement(pPr, f"{W}ind", {f"{W}firstLine": str(first_line_indent)})
        ET.SubElement(pPr, f"{W}jc", {f"{W}val": "both"})
        if line_txt:
            p.append(docx_xml_utils.make_run(line_txt, base_rPr=base_rPr))

    if used_spans and full_text:
        hl_tuples = [(s, e, USED_SHD_MARK) for s, e in used_spans if e > s]
        if hl_tuples:
            docx_xml_utils.apply_highlights_to_col3_cell(tc, hl_tuples)
            # Also add themeFill="accent5" themeFillTint="33" onto <w:shd> so Word's Paint Bucket picker highlights the exact swatch
            for shd_el in tc.findall(f".//{W}rPr/{W}shd"):
                if (shd_el.attrib.get(f"{W}fill") or "").upper() == USED_SHD_HEX:
                    shd_el.attrib[f"{W}themeFill"] = "accent5"
                    shd_el.attrib[f"{W}themeFillTint"] = "33"

    return tc


def _make_bordered_table(col_widths: Sequence[int]) -> ET.Element:
    tbl = ET.Element(f"{W}tbl")
    tblPr = ET.SubElement(tbl, f"{W}tblPr")
    ET.SubElement(tblPr, f"{W}tblW", {f"{W}w": str(sum(col_widths)), f"{W}type": "dxa"})
    ET.SubElement(tblPr, f"{W}tblInd", {f"{W}w": "0", f"{W}type": "dxa"})
    bdrs = ET.SubElement(tblPr, f"{W}tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        ET.SubElement(
            bdrs,
            f"{W}{side}",
            {f"{W}val": "single", f"{W}sz": "4", f"{W}space": "0", f"{W}color": "000000"},
        )
    ET.SubElement(tblPr, f"{W}tblLayout", {f"{W}type": "fixed"})
    tblGrid = ET.SubElement(tbl, f"{W}tblGrid")
    for cw in col_widths:
        ET.SubElement(tblGrid, f"{W}gridCol", {f"{W}w": str(cw)})
    return tbl


def _append_landscape_sectpr(body: ET.Element) -> None:
    sectPr = ET.SubElement(body, f"{W}sectPr")
    ET.SubElement(sectPr, f"{W}pgSz", {f"{W}w": "16838", f"{W}h": "11906", f"{W}orient": "landscape"})
    ET.SubElement(
        sectPr,
        f"{W}pgMar",
        {
            f"{W}top": "1134",
            f"{W}right": "1134",
            f"{W}bottom": "1134",
            f"{W}left": "1134",
            f"{W}header": "850",
            f"{W}footer": "992",
            f"{W}gutter": "0",
        },
    )


def render_extracted_god_words_docx(
    para_records: Sequence[Dict],
    out_path: Path,
) -> Path:
    """
    Render extracted `[中文 | 英文]` library paragraphs grouped by `article_title` (placed outside above
    each 2-column table), with used portions shaded in Paint-Bucket Light-Blue (`#DEEBF6`).
    """
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")

    # Group by `article_title` preserving natural library order
    sorted_records = sorted(para_records, key=lambda rec: rec["row"]["sort_key"])
    grouped: List[Tuple[str, List[Dict]]] = []
    title_idx_map: Dict[str, int] = {}
    for rec in sorted_records:
        art_t = rec["row"]["article_title"]
        if art_t not in title_idx_map:
            title_idx_map[art_t] = len(grouped)
            grouped.append((art_t, []))
        grouped[title_idx_map[art_t]][1].append(rec)

    col_w = (5828, 8742)  # 40% Chinese, 60% English = 14570 dxa total on Landscape A4
    for g_i, (art_title, items) in enumerate(grouped):
        body.append(_make_article_heading_paragraph(art_title, space_before=60 if g_i == 0 else 200))
        tbl = _make_bordered_table(col_w)
        for rec in items:
            row = rec["row"]
            tr = ET.SubElement(tbl, f"{W}tr")
            tr.append(
                _make_shaded_cell(
                    width_dxa=col_w[0],
                    full_text=row["cn_text"],
                    used_spans=rec["merged_zh_spans"],
                    is_english=False,
                    first_line_indent=480,
                )
            )
            tr.append(
                _make_shaded_cell(
                    width_dxa=col_w[1],
                    full_text=row["en_text"],
                    used_spans=rec["merged_en_spans"],
                    is_english=True,
                    first_line_indent=480,
                )
            )
        body.append(tbl)

    if not grouped:
        body.append(_make_article_heading_paragraph("未在所选讲道稿中检出可匹配总库的蓝色加粗神话段落", space_before=60))

    body.append(ET.Element(f"{W}p"))
    _append_landscape_sectpr(body)
    return _write_standard_word_package(out_path, doc_root)


def render_sermon_dedup_report_docx(
    report_path: Path,
    sermon_summaries: Sequence[Dict],
    total_quotes_found: int,
    unique_paras_extracted: int,
    duplicate_records: Sequence[Dict],
    unmatched_quotes: Sequence[Dict],
    unmatched_titles: Sequence[str],
) -> Path:
    """Render a structured Word `.docx` verification & duplicate-citation report."""
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")

    body.append(_make_article_heading_paragraph("讲道稿排查神话 · 重复引用与排查汇总报告", space_before=40))

    summary_lines = (
        f"排查讲道稿篇数：{len(sermon_summaries)} 篇  ｜  "
        f"识别蓝色加粗神话总处数：{total_quotes_found} 处  ｜  "
        f"去重后摘取总库唯一段落数：{unique_paras_extracted} 段  ｜  "
        f"重复引用合并段落数：{len(duplicate_records)} 段"
    )
    p_sum = ET.Element(f"{W}p")
    pPr_s = ET.SubElement(p_sum, f"{W}pPr")
    ET.SubElement(pPr_s, f"{W}spacing", {f"{W}before": "0", f"{W}after": "100", f"{W}line": "360", f"{W}lineRule": "exact"})
    p_sum.append(docx_xml_utils.make_run(summary_lines))
    body.append(p_sum)

    if unmatched_titles:
        body.append(_make_article_heading_paragraph(f"一、未在指定文件夹找到的讲道稿篇目（共 {len(unmatched_titles)} 篇）", space_before=120))
        for ut in unmatched_titles:
            pu = ET.Element(f"{W}p")
            pu.append(docx_xml_utils.make_run(f"• {ut}"))
            body.append(pu)

    sec_dup_title = (
        f"重复引用与同段多句合并明细（共 {len(duplicate_records)} 段，均已去重合并摘取一次）"
        if duplicate_records
        else "重复引用明细（本次排查的所有神话段落均无跨篇/重复引用）"
    )
    body.append(_make_article_heading_paragraph(sec_dup_title, space_before=140))

    if duplicate_records:
        col_w = (900, 2700, 5200, 5770)  # Total = 14570 dxa
        tbl = _make_bordered_table(col_w)
        hdr_tr = ET.SubElement(tbl, f"{W}tr")
        for w_c, h_txt in zip(
            col_w,
            ("序号", "总库来源篇目名", "涉及讲道稿篇名及各自引用内容", "总库完整段落（浅蓝底纹为合并标色范围）"),
        ):
            hdr_tr.append(
                _make_shaded_cell(
                    width_dxa=w_c,
                    full_text=h_txt,
                    used_spans=[],
                    is_english=False,
                    first_line_indent=0,
                    font_sz_half_pt="22",
                    bold=True,
                    header_fill="E2E8F0",
                )
            )

        for idx, rec in enumerate(duplicate_records, start=1):
            row = rec["row"]
            occs = rec["occurrences"]
            unique_spans_set = {occ["zh_span"] for occ in occs}
            dup_kind = "【同一段不同句合并】" if len(unique_spans_set) > 1 else "【相同内容重复引用】"
            occ_lines = [dup_kind]
            for o_i, occ in enumerate(occs, start=1):
                q_prev = occ["zh_quote"]
                if len(q_prev) > 90:
                    q_prev = q_prev[:88] + "……"
                occ_lines.append(f"{o_i}. 讲道稿《{occ['sermon_title']}》：\n   “{q_prev}”")

            tr = ET.SubElement(tbl, f"{W}tr")
            tr.append(_make_shaded_cell(col_w[0], str(idx), [], first_line_indent=0, font_sz_half_pt="21"))
            tr.append(_make_shaded_cell(col_w[1], row["article_title"], [], first_line_indent=0, font_sz_half_pt="21"))
            tr.append(_make_shaded_cell(col_w[2], "\n".join(occ_lines), [], first_line_indent=0, font_sz_half_pt="21"))
            tr.append(
                _make_shaded_cell(
                    col_w[3],
                    row["cn_text"],
                    rec["merged_zh_spans"],
                    first_line_indent=0,
                    font_sz_half_pt="21",
                )
            )
        body.append(tbl)

    if unmatched_quotes:
        body.append(
            _make_article_heading_paragraph(
                f"附：未在所给中英总库中匹配到的蓝色加粗片段（共 {len(unmatched_quotes)} 处，请核查总库是否包含对应篇目）",
                space_before=180,
            )
        )
        u_col_w = (900, 3200, 5235, 5235)
        u_tbl = _make_bordered_table(u_col_w)
        u_hdr = ET.SubElement(u_tbl, f"{W}tr")
        for w_c, h_txt in zip(u_col_w, ("序号", "讲道稿篇名", "讲道稿蓝色加粗中文内容", "讲道稿蓝色加粗英文内容")):
            u_hdr.append(
                _make_shaded_cell(
                    width_dxa=w_c,
                    full_text=h_txt,
                    used_spans=[],
                    first_line_indent=0,
                    font_sz_half_pt="22",
                    bold=True,
                    header_fill="FEF3C7",
                )
            )
        for u_i, uq in enumerate(unmatched_quotes, start=1):
            utr = ET.SubElement(u_tbl, f"{W}tr")
            utr.append(_make_shaded_cell(u_col_w[0], str(u_i), [], first_line_indent=0, font_sz_half_pt="21"))
            cit_s = f"\n（原文标注出处：{uq['citation_hint']}）" if uq.get("citation_hint") else ""
            utr.append(_make_shaded_cell(u_col_w[1], f"{uq['sermon_title']}{cit_s}", [], first_line_indent=0, font_sz_half_pt="21"))
            utr.append(_make_shaded_cell(u_col_w[2], uq["zh_quote"], [], first_line_indent=0, font_sz_half_pt="21"))
            utr.append(_make_shaded_cell(u_col_w[3], uq.get("en_quote") or "", [], is_english=True, first_line_indent=0, font_sz_half_pt="21"))
        body.append(u_tbl)

    body.append(ET.Element(f"{W}p"))
    _append_landscape_sectpr(body)
    return _write_standard_word_package(report_path, doc_root)


# ---------------------------------------------------------------------------
# 5. End-to-End Sermon God's-Words Pipeline Entry Point
# ---------------------------------------------------------------------------

def run_sermon_god_words_pipeline(
    bilingual_lib_dir: Union[str, Path],
    output_dir: Union[str, Path],
    titles_list: Sequence[str] = (),
    sermon_search_dir: Union[str, Path] = "",
    direct_sermon_paths: Sequence[Union[str, Path]] = (),
    output_mode: str = "merged",  # 'merged' | 'per_sermon' | 'both'
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict:
    """
    Execute the complete 讲道稿排查神话 pipeline:
      - Resolves sermon `.docx` files via title search and/or direct paths;
      - Indexes the 2-column `[中文 | 英文]` master library;
      - Extracts Blue+Bold God's words, matches full library paragraphs, merges duplicate/same-paragraph
        spans with Paint-Bucket Light-Blue (`#DEEBF6`) shading, outputs grouped by `篇目名`, and writes
        the Word Duplicate & Verification Report.
    """
    def _log(msg: str):
        if log_fn:
            log_fn(msg)

    def _prog(pct: float, stage: str):
        if progress_fn:
            progress_fn(pct, stage)

    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = docx_xml_utils.sanitize_filename_part(
        (date_str or "").strip() or datetime.now().strftime("%Y%m%d"),
        fallback=datetime.now().strftime("%Y%m%d"),
        max_len=16,
    )

    _prog(3.0, "正在定位待排查的讲道稿文档...")
    disc = resolve_sermon_input_files(
        titles_list=titles_list,
        sermon_search_dir=sermon_search_dir,
        direct_paths=direct_sermon_paths,
        log_fn=log_fn,
    )
    sermon_files: List[Path] = disc["resolved_files"]
    unmatched_titles: List[str] = disc["unmatched_titles"]
    if not sermon_files:
        if unmatched_titles:
            raise FileNotFoundError(
                f"未能在指定文件夹中找到任何匹配的讲道稿文档（未找到篇目：{', '.join(unmatched_titles[:5])}）。"
            )
        raise ValueError("未找到任何待排查的讲道稿 .docx 文档，请先输入篇目名单并指定文件夹，或直接拖入讲道稿文档。")

    _prog(10.0, "正在加载中英神话总库检索索引...")
    lib_idx = load_bilingual_library_index(bilingual_lib_dir, log_fn=log_fn)
    if not lib_idx.rows:
        raise ValueError(f"在中英神话总库目录中未解析到有效的两列中英段落：{bilingual_lib_dir}")

    para_registry: Dict[str, Dict] = {}
    unmatched_quotes: List[Dict] = []
    sermon_summaries: List[Dict] = []
    total_quotes_found = 0

    total_sermons = len(sermon_files)
    for s_idx, s_path in enumerate(sermon_files):
        pct = 15.0 + (s_idx / max(1, total_sermons)) * 65.0
        _prog(pct, f"[{s_idx + 1}/{total_sermons}] 正在排查讲道稿：{s_path.name}...")
        _log(f"\n📄 === [{s_idx + 1}/{total_sermons}] 排查讲道稿：{s_path.name} ===")

        ext = extract_sermon_quotes(s_path)
        s_title = ext["sermon_title"]
        q_list = ext["quotes"]

        # Check if any adjacent cross-row quotes (`ends_at_end` -> `starts_at_zero`) belong to 1 library paragraph
        merged_q_list: List[Dict] = []
        qi = 0
        while qi < len(q_list):
            cur_q = q_list[qi]
            if (
                qi + 1 < len(q_list)
                and cur_q["tbl_idx"] == q_list[qi + 1]["tbl_idx"]
                and q_list[qi + 1]["row_idx"] == cur_q["row_idx"] + 1
                and cur_q["ends_at_end"]
                and q_list[qi + 1]["starts_at_zero"]
            ):
                nxt_q = q_list[qi + 1]
                comb_zh = cur_q["zh_quote"] + nxt_q["zh_quote"]
                comb_en = (cur_q["en_quote"] + " " + nxt_q["en_quote"]).strip()
                comb_hit = match_quote_to_library(
                    comb_zh,
                    comb_en,
                    nxt_q["citation_hint"] or cur_q["citation_hint"],
                    lib_idx,
                )
                if comb_hit is not None and comb_hit["cn_sim"] >= 0.90:
                    merged_q_list.append({
                        **cur_q,
                        "zh_quote": comb_zh,
                        "en_quote": comb_en,
                        "citation_hint": nxt_q["citation_hint"] or cur_q["citation_hint"],
                        "pre_matched": comb_hit,
                    })
                    qi += 2
                    continue
            merged_q_list.append(cur_q)
            qi += 1

        matched_in_sermon = 0
        first_owned_keys: List[str] = []

        for q_item in merged_q_list:
            total_quotes_found += 1
            hit = q_item.get("pre_matched") or match_quote_to_library(
                q_item["zh_quote"],
                q_item["en_quote"],
                q_item["citation_hint"],
                lib_idx,
                all_row_en_quotes=q_item.get("all_row_en_quotes") or (),
            )
            if hit is None:
                unmatched_quotes.append({
                    "sermon_idx": s_idx,
                    "sermon_title": s_title,
                    "sermon_file": s_path.name,
                    "zh_quote": q_item["zh_quote"],
                    "en_quote": q_item["en_quote"],
                    "citation_hint": q_item["citation_hint"],
                })
                _log(f"  ⚠️ 未在总库匹配到蓝色加粗片段：“{q_item['zh_quote'][:45]}……”")
                continue

            matched_in_sermon += 1
            lib_row = hit["row"]
            pkey = lib_row["para_key"]
            occ_entry = {
                "sermon_idx": s_idx,
                "sermon_title": s_title,
                "sermon_file": s_path.name,
                "zh_quote": q_item["zh_quote"],
                "en_quote": hit["matched_en_quote"],
                "zh_span": hit["zh_span"],
                "en_span": hit["en_span"],
            }
            if pkey not in para_registry:
                para_registry[pkey] = {
                    "para_key": pkey,
                    "row": lib_row,
                    "first_sermon_idx": s_idx,
                    "first_sermon_title": s_title,
                    "occurrences": [occ_entry],
                }
                first_owned_keys.append(pkey)
                _log(f"  ✅ 匹配总库《{lib_row['article_title']}》段落（首次摘取）")
            else:
                para_registry[pkey]["occurrences"].append(occ_entry)
                prev_owner = para_registry[pkey]["first_sermon_title"]
                _log(f"  🔁 检出相同总库段落《{lib_row['article_title']}》（已与《{prev_owner}》合并标色，不重复摘取）")

        sermon_summaries.append({
            "sermon_idx": s_idx,
            "sermon_title": s_title,
            "sermon_file": s_path.name,
            "quotes_count": len(merged_q_list),
            "matched_count": matched_in_sermon,
            "first_owned_keys": first_owned_keys,
        })

    # Compute union of used spans (`merged_zh_spans` & `merged_en_spans`) per unique library paragraph
    all_unique_records: List[Dict] = []
    duplicate_records: List[Dict] = []
    for pkey, rec in para_registry.items():
        rec["merged_zh_spans"] = _merge_intervals([o["zh_span"] for o in rec["occurrences"]])
        rec["merged_en_spans"] = _merge_intervals([o["en_span"] for o in rec["occurrences"]])
        all_unique_records.append(rec)
        if len(rec["occurrences"]) >= 2:
            duplicate_records.append(rec)

    all_unique_records.sort(key=lambda r: r["row"]["sort_key"])
    duplicate_records.sort(key=lambda r: r["row"]["sort_key"])

    saved_files: List[str] = []
    mode_norm = (output_mode or "merged").strip().lower()

    _prog(84.0, "正在生成神话摘取标色文档...")
    if mode_norm in ("merged", "both"):
        if len(sermon_summaries) == 1:
            s_lbl = docx_xml_utils.sanitize_filename_part(sermon_summaries[0]["sermon_title"], fallback="讲道稿", max_len=80)
            merged_name = f"神话摘取_{s_lbl}_{eff_date}.docx"
        else:
            merged_name = f"讲道稿神话摘取汇总_共{len(sermon_summaries)}篇_{eff_date}.docx"
        merged_path = docx_xml_utils.safe_join_output_file(out_d, merged_name)
        render_extracted_god_words_docx(all_unique_records, merged_path)
        saved_files.append(str(merged_path))
        _log(f"\n📘 已生成神话摘取汇总文档：{merged_path.name}（共去重摘取 {len(all_unique_records)} 段）")

    if mode_norm in ("per_sermon", "both"):
        per_dir = (out_d / "单篇神话摘取") if mode_norm == "both" else out_d
        per_dir.mkdir(parents=True, exist_ok=True)
        for s_sum in sermon_summaries:
            owned_recs = [para_registry[k] for k in s_sum["first_owned_keys"]]
            s_lbl = docx_xml_utils.sanitize_filename_part(s_sum["sermon_title"], fallback="讲道稿", max_len=90)
            if not owned_recs and s_sum["matched_count"] > 0:
                _log(f"  ℹ️ 《{s_sum['sermon_title']}》引用的神话段落均已在前序讲道稿中摘取合并，跳过重复生成单篇文档（详见报告）。")
                continue
            s_out_name = f"神话摘取_{s_lbl}_{eff_date}.docx"
            s_out_p = docx_xml_utils.safe_join_output_file(per_dir, s_out_name)
            render_extracted_god_words_docx(owned_recs, s_out_p)
            saved_files.append(str(s_out_p))
            _log(f"  📄 已生成单篇摘取文档：{s_out_p.name}（摘取 {len(owned_recs)} 段）")

    _prog(93.0, "正在生成重复引用与排查汇总报告...")
    rep_name = f"讲道稿排查神话_重复引用报告_{eff_date}.docx"
    rep_path = docx_xml_utils.safe_join_output_file(out_d, rep_name)
    render_sermon_dedup_report_docx(
        report_path=rep_path,
        sermon_summaries=sermon_summaries,
        total_quotes_found=total_quotes_found,
        unique_paras_extracted=len(all_unique_records),
        duplicate_records=duplicate_records,
        unmatched_quotes=unmatched_quotes,
        unmatched_titles=unmatched_titles,
    )
    saved_files.append(str(rep_path))
    _log(f"📋 已生成排查与重复引用报告：{rep_path.name}")

    _prog(100.0, f"排查完成：共摘取 {len(all_unique_records)} 段唯一神话，合并重复 {len(duplicate_records)} 段！")
    return {
        "saved_files": saved_files,
        "report_path": str(rep_path),
        "sermon_count": len(sermon_summaries),
        "total_quotes_found": total_quotes_found,
        "unique_paras_extracted": len(all_unique_records),
        "duplicate_paras_count": len(duplicate_records),
        "unmatched_quotes_count": len(unmatched_quotes),
        "unmatched_titles": unmatched_titles,
    }
