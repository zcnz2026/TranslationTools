"""Scenario 7 — Document Blue-Quote Extraction, Bilingual Library Matching & Dedup Report (讲道稿排查神话).

Workflow:
1. Locate input document `.docx` files (中英两列文稿):
   - Supports searching a local folder (`doc_search_dir`) by pasted/imported article titles AND/OR
     directly dragging/selecting `.docx` files or folders.
2. Scan each document `.docx` for quoted passages styled in Blue (`#0000FF` / blue hue):
   - Skips document title/byline header rows.
   - Extracts paired `(zh_quote, en_quote, citation_hint)` passages (handling multi-quote cells, internal
     unbolded punctuation bridges, and cross-row split quotes).
3. Match each quote against the 2-column `[中文 | 英文]` Master Library (`bilingual_lib_dir`):
   - Fast multi-threaded 4-gram inverted index with citation-hint & English-overlap disambiguation.
   - Locates the exact used character spans in BOTH Col 0 (Chinese) and Col 1 (English), tolerating
     `you(s)`/`you(pl)` tags and minor punctuation/wording variations.
4. Cross-document deduplication & span union:
   - When multiple documents (or multiple places) quote the same library paragraph (whether identical sentences
     or different sentences within the same paragraph, e.g. Sentence 1 + Sentence 5), the library paragraph is
     extracted ONLY ONCE, shading the union of all used spans with Dark Teal Accent 1 Lighter 80% (`#C1E4F5`).
   - Outputs grouped by library article title (`篇目名` placed outside above each 2-column `[中文 | 英文]` table).
   - Supports `merged` (all documents in 1 `.docx`), `per_doc` (separate `.docx` per document without repeating
     already-extracted paragraphs), or `both`, plus a Word `.docx` Duplicate & Verification Report.
"""

from concurrent.futures import ThreadPoolExecutor
import copy
from datetime import datetime
import difflib
from html import escape as xml_escape
import json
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
    candidates.append(here / "skill_scripts")
    candidates.append(here.parent / ".agents" / "skills" / "scattered-revision" / "scripts")
    for p in candidates:
        if p.exists() and str(p) not in sys.path:
            sys.path.insert(0, str(p))


_ensure_skill_scripts()

import docx_xml_utils  # noqa: E402
from library_index import normalize_cn, normalize_cn_loose, t2s  # noqa: E402

try:
    from ai_client import (
        ApiKeyPool,
        call_gemini_json,
        compute_adaptive_ai_workers,
        format_friendly_api_error,
        get_shared_key_pool,
    )
except ImportError:
    ApiKeyPool = None  # type: ignore
    call_gemini_json = None  # type: ignore
    compute_adaptive_ai_workers = None  # type: ignore
    format_friendly_api_error = None  # type: ignore

W = docx_xml_utils.W
W_URI = docx_xml_utils.W_URI
R_URI = docx_xml_utils.R_URI
XML_SPACE = docx_xml_utils.XML_SPACE
PKG_REL_URI = docx_xml_utils.PKG_REL_URI
CONTENT_TYPES_URI = docx_xml_utils.CONTENT_TYPES_URI
NS = docx_xml_utils.NS

# Exact Office 2024+ Theme Color: Dark Teal, Accent 1, Lighter 80% ("深青，个性色 1，淡色 80%")
USED_SHD_HEX = "C1E4F5"
USED_SHD_THEME_FILL = "accent1"
USED_SHD_THEME_TINT = "33"
USED_SHD_MARK = f"shd:{USED_SHD_HEX}"

_WS_RE = re.compile(r"[\s\u3000\u200b\u200c\ufeff]+")
_BULLET_PREFIX_RE = re.compile(
    r"^\s*(?:[•●▪▸►*]+|\(\s*\d+\s*\)|（\s*\d+\s*）)\s*"
)
_LEADING_DOC_NUM_RE = re.compile(r"^\s*(\d{1,4})(?:\s*[\.、．\-_]\s*|\s+)(.+)$")
_TRAILING_DATE_TAG_RE = re.compile(
    r"(?:[\s_]*(?:（[^）]{1,18}）|\([^)]{1,18}\)|【[^】]{1,24}】|\[[^\]]{1,24}\]|(?:19|20)\d{6}))+[\s_]*$"
)
_LANG_FILE_PREFIX_RE = re.compile(r"^(?:中英[^\W\d_]{0,4}|[A-Z]{2,4})[\s_]+")
_PUNCT_BRIDGE_ONLY_RE = re.compile(
    r"^(?:[ \t\u3000，,。；;：:？！?!、—–\-…·]+|（或作[：:][^）]{1,16}）|\(or\s+[^)]{1,24}\))+$",
    re.IGNORECASE,
)
_QUOTE_BOUNDARY_SPLIT_RE = re.compile(r'[”"』」]\s*(?:《[^》]*》|\([^)]*\)|（[^）]*）)?\s*[“"『「]')
_OUTER_QUOTES_CHARS = "“”\"'‘’「」『』«»"
_CITATION_BOOK_RE = re.compile(r"《([^》]{1,120})》")
_EN_CITATION_PAREN_RE = re.compile('\\(\\s*(?:The\\s+Word|Vol\\.|Adapted\\s+from|Excerpted\\s+from|Follow\\s+the\\s+Lamb)[^)]{2,200}\\)', re.IGNORECASE)
_LEADING_QUOTE_INTRO_CN_RE = re.compile('^[\\s\\u3000，,。；;—\\-]*(?:正如|就像|诚如|如)?(?:全能神|主耶稣|耶稣基督|耶稣|耶和华神|耶和华|经上|圣经上|神的话|神话语|主的话|神|主)[^\\n“”\\"『「。？！]{0,14}?(?:说|道|记载|记着说|所说|揭示|警告|告诫|要求|应许|预言|教导|交通|解剖|斥责[^\\n“”\\"：:]{0,10})?\\s*[：:,，]\\s*')
_LEADING_QUOTE_INTRO_EN_RE = re.compile('^[\\s,;.\\-—]*(?:As\\s+)?(?:Almighty\\s+God|The\\s+Lord\\s+Jesus|Lord\\s+Jesus|Jesus\\s+Christ|Jesus|Jehovah\\s+God|Jehovah|God’s\\s+words?|God\'s\\s+words?|God|The\\s+Scriptures?|The\\s+Bible)[^:\\n“”\\"]{0,36}?(?:says?|said|states?|stated|warns?|warned|rebuked[^:\\n“”\\"]{0,25}|prophesied|taught|declares?|declared|fellowshipped|asked)\\s*[,:]\\s*', re.IGNORECASE)
_TRAILING_CITATION_STRIP_RE = re.compile('(?:[\\s\\u3000—\\-―·・]*(?:（\\s*(?:摘自|选自|出自|改编自)?\\s*《[^》]+》[^）]*）|《[^》]+》|\\(\\s*(?:The\\s+Word|Vol\\.|Adapted\\s+from|Excerpted\\s+from|Follow\\s+the\\s+Lamb)[^)]*\\)))+[\\s\\u3000。.，,；;]*$', re.IGNORECASE)
_PURE_CITATION_SEGMENT_RE = re.compile('^[\\s\\u3000—\\-―·・。.，,；;:：”\\"\'’（）\\(\\)]*(?:摘自|选自|出自|改编自)?[\\s\\u3000]*(?:《[^》]*》|\\(\\s*(?:The\\s+Word|Vol\\.|Adapted\\s+from|Excerpted\\s+from|Follow\\s+the\\s+Lamb)[^)]*\\))[\\s\\u3000—\\-―·・。.，,；;:：”\\"\'’（）\\(\\)]*$', re.IGNORECASE)
_CLASSIC_REF_CN_RE = re.compile('[（\\(]\\s*((?:马太福音|马可福音|路加福音|约翰福音|使徒行传|罗马书|哥林多[前后]书|启示录|创世记|出埃及记|诗篇|箴言|约伯记|太|可|路|约[一二三]?|徒|罗|林[前后]|加|弗|腓|西|帖[前后]|提[前后]|多|门|来|雅|彼[前后]|犹|启|创|出|利|民|申|书|士|得|撒[上下]|王[上下]|代[上下]|拉|尼|斯|伯|诗|箴|传|歌|赛|耶|哀|结|但|何|珥|摩|俄|拿|弥|鸿|哈|番|该|亚|玛)\\s*\\d+\\s*[:：]\\s*\\d+(?:\\s*[-–—~～,，]\\s*\\d+)*)\\s*[）\\)]')
_CLASSIC_REF_EN_RE = re.compile('\\(\\s*((?:[123]\\s*)?(?:Matthew|Mark|Luke|John|Acts|Romans|Corinthians|Galatians|Ephesians|Philippians|Colossians|Thessalonians|Timothy|Titus|Philemon|Hebrews|James|Peter|Jude|Revelation|Genesis|Exodus|Leviticus|Numbers|Deuteronomy|Joshua|Judges|Ruth|Samuel|Kings|Chronicles|Ezra|Nehemiah|Esther|Job|Psalms?|Proverbs|Ecclesiastes|Isaiah|Jeremiah|Ezekiel|Daniel)\\s+\\d+:\\d+(?:\\s*[-–—~]\\s*\\d+)*)\\s*\\)', re.IGNORECASE)
_ELLIPSIS_SPLIT_RE = re.compile(r"(?:…+|\.{3,}|(?:\.\s+){2,}\.)")
_PRONOUN_TAG_RE = re.compile(r"\(\s*(?:s|pl)\s*\)", re.IGNORECASE)
_FOOTNOTE_BRACKET_TAG_RE = re.compile(r"\[[a-z]\]", re.IGNORECASE)
_EN_WORD_SPAN_RE = re.compile(r"[A-Za-z0-9]+(?:[’'][A-Za-z0-9]+)*")
_CN_LOOSE_KEEP_CHAR_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]")

_LIB_CACHE_LOCK = threading.Lock()
_LIB_INDEX_CACHE: Dict[str, Tuple[tuple, "BilingualLibraryIndex"]] = {}


def _local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


# ---------------------------------------------------------------------------
# 1. Title List Parsing & Document File Discovery
# ---------------------------------------------------------------------------

def parse_doc_titles_multiline(raw_text: str) -> List[str]:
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


def parse_doc_titles_file(file_path: Union[str, Path]) -> List[str]:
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
        return parse_doc_titles_multiline("\n".join(lines))
    raw_txt = p.read_text(encoding="utf-8-sig", errors="replace")
    return parse_doc_titles_multiline(raw_txt)


def _norm_doc_title_pair(raw: str) -> Tuple[str, str, str]:
    """Return `(full_norm, num_prefix, core_norm)` for flexible document title matching."""
    s = (raw or "").strip().strip("《》“”\"'")
    s = _LANG_FILE_PREFIX_RE.sub("", s).strip(" _")
    s = _TRAILING_DATE_TAG_RE.sub("", s).strip(" _")
    s_clean_punct = re.sub(r"[^\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+", "", s).lower()
    m = _LEADING_DOC_NUM_RE.match(s)
    if m:
        num_p = str(int(m.group(1)))
        core = re.sub(r"[^\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+", "", m.group(2)).lower()
        return s_clean_punct, num_p, core
    return s_clean_punct, "", s_clean_punct


def _is_generated_quote_artifact(name: str) -> bool:
    nm = (name or "").strip()
    if not nm or nm.startswith("~$") or nm.startswith("."):
        return True
    skip_toks = (
        *['讲道稿排查神话', '神话摘取', '排查神话'],
        "中文蓝色文字",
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


def _peek_docx_doc_titles(docx_path: Path) -> List[str]:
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


def resolve_doc_input_files(
    titles_list: Sequence[str] = (),
    doc_search_dir: Union[str, Path] = "",
    direct_paths: Sequence[Union[str, Path]] = (),
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict:
    """
    Resolve input `.docx` files from:
      1) `titles_list` searched recursively inside `doc_search_dir`, AND/OR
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
    sdir_str = str(doc_search_dir or "").strip()
    skip_dir_toks = ("output", "temp", *['讲道稿排查神话', '神话摘取', '排查神话'])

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
                if not d.startswith(".") and not any(k in d.lower() for k in skip_dir_toks)
            ]
            for fn in sorted(filenames):
                if not fn.lower().endswith(".docx") or _is_generated_quote_artifact(fn):
                    continue
                fp = (Path(root_d) / fn).resolve()
                cand_titles = _peek_docx_doc_titles(fp)
                norm_entries = [_norm_doc_title_pair(ct) for ct in cand_titles]
                all_candidates.append({
                    "path": fp,
                    "titles": cand_titles,
                    "norms": norm_entries,
                })

        if log_fn:
            log_fn(f"🔎 已扫描讲道稿目录：{len(all_candidates)} 份候选 .docx 文档，开始匹配 {len(clean_titles)} 个篇目...")

        for q_title in clean_titles:
            q_full, q_num, q_core = _norm_doc_title_pair(q_title)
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
        if p.is_file() and p.suffix.lower() == ".docx" and not _is_generated_quote_artifact(p.name):
            _add_path(p)
        elif p.is_dir():
            sub_files = sorted(
                (f for f in p.rglob("*.docx") if f.is_file() and not _is_generated_quote_artifact(f.name)),
                key=_nat_key,
            )
            for sf in sub_files:
                _add_path(sf)

    # Also support folder-only mode when user selected `doc_search_dir` without typing specific titles or direct files
    if not clean_titles and not resolved and sdir_str:
        sdir = Path(sdir_str).resolve()
        if sdir.is_dir():
            sub_files = sorted(
                (f for f in sdir.rglob("*.docx") if f.is_file() and not _is_generated_quote_artifact(f.name)),
                key=_nat_key,
            )
            for sf in sub_files:
                _add_path(sf)

    return {
        "resolved_files": resolved,
        "unmatched_titles": unmatched_titles,
    }


# ---------------------------------------------------------------------------
# 2. Blue Quote Extraction from Document `.docx`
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


def _parse_citation_and_classic_ref_from_tail(snippet: str) -> Tuple[str, str, int]:
    """
    Inspect `snippet` immediately following a quote/segment to extract `(citation_hint, classic_ref, consumed_len)`.
    Handles book/volume citations `《…》`, `——《…》`, `(Vol. ...)`, and chapter:verse refs.
    """
    if not snippet:
        return "", "", 0
    pos = 0
    n_s = len(snippet)
    cit_hint = ""
    classic_ref = ""

    while pos < n_s:
        # Skip whitespace, dashes, closing quotes, or stray periods before citation tag
        m_ws = re.match(r"^[\s\u3000—\-―·・。.，,；;”\"'’」』]+", snippet[pos:])
        ws_len = m_ws.end() if m_ws else 0
        probe = snippet[pos + ws_len :]
        if not probe:
            break

        m_cls = _CLASSIC_REF_CN_RE.match(probe) or _CLASSIC_REF_EN_RE.match(probe)
        if m_cls:
            classic_ref = classic_ref or m_cls.group(1).strip()
            pos += ws_len + m_cls.end()
            continue

        m_wrap_cit = re.match(r"^（\s*(?:摘自|选自|出自|改编自)?\s*《([^》]{1,120})》[^）]*）", probe)
        if m_wrap_cit:
            bk_inner = m_wrap_cit.group(1).strip()
            parts = [p.strip() for p in re.split(r"[・·•/]+", bk_inner) if p.strip()]
            cit_hint = cit_hint or (parts[-1] if parts else bk_inner)
            pos += ws_len + m_wrap_cit.end()
            continue

        m_bk_pref = re.match(r"^(?:摘自|选自|出自|改编自)?\s*《([^》]{1,120})》", probe)
        if m_bk_pref:
            bk_inner = m_bk_pref.group(1).strip()
            parts = [p.strip() for p in re.split(r"[・·•/]+", bk_inner) if p.strip()]
            cit_hint = cit_hint or (parts[-1] if parts else bk_inner)
            pos += ws_len + m_bk_pref.end()
            continue

        m_en_c = _EN_CITATION_PAREN_RE.match(probe)
        if m_en_c:
            cit_hint = cit_hint or m_en_c.group(0)
            pos += ws_len + m_en_c.end()
            continue

        break

    if pos > 0:
        # Also consume trailing sentence period/comma right after the citation tag
        m_tr = re.match(r"^[\s\u3000。.，,；;]*", snippet[pos:])
        if m_tr:
            pos += m_tr.end()
    return cit_hint, classic_ref, pos


def _strip_introducer_prefix(seg: str) -> Tuple[str, bool]:
    """Strip leading speaker introducers before quote content."""
    s = seg
    had_intro = False
    for rx in (_LEADING_QUOTE_INTRO_CN_RE, _LEADING_QUOTE_INTRO_EN_RE):
        m = rx.match(s)
        if m:
            s = s[m.end() :]
            had_intro = True
    return s, had_intro


def _extract_cell_blue_spans(
    tc: ET.Element,
    style_map: Dict[str, Tuple[Optional[bool], Optional[str]]],
) -> Tuple[str, List[Dict], str]:
    """
    Extract all Blue text segments (regardless of bold!) from `tc`, automatically:
      - Splitting back-to-back outer quotes (`“...”《...》“...”`) into individual clean items;
      - Stripping speaker introducers, outer quotes `“...”`, and citation attributions;
      - Dropping pure standalone citation/book-title tags (`不要摘自`), while returning `standalone_citation`
        so preceding unquoted stanzas inherit the book/chapter hint!
    Returns `(full_text, spans, standalone_citation)`.
    """
    chars: List[str] = []
    blue_mask: List[bool] = []
    bold_mask: List[bool] = []

    p_list = tc.findall("w:p", NS)
    for p_idx, p in enumerate(p_list):
        if p_idx > 0:
            chars.append("\n")
            blue_mask.append(False)
            bold_mask.append(False)

        pPr = p.find("w:pPr", NS)
        p_style_b, p_style_c = (None, None)
        if pPr is not None:
            ps_el = pPr.find("w:pStyle", NS)
            if ps_el is not None:
                ps_id = ps_el.attrib.get(f"{W}val", "").strip()
                p_style_b, p_style_c = style_map.get(ps_id, (None, None))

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
                    is_bl = _is_blue_hex_color(r_c)
                    is_bd = bool(r_b)
                    for sub in ch:
                        sloc = _local_name(sub.tag)
                        if sloc == "t" and sub.text:
                            for c_ch in sub.text:
                                chars.append(c_ch)
                                blue_mask.append(is_bl)
                                bold_mask.append(is_bd)
                        elif sloc == "tab":
                            chars.append("\t")
                            blue_mask.append(is_bl)
                            bold_mask.append(is_bd)
                        elif sloc == "noBreakHyphen":
                            chars.append("-")
                            blue_mask.append(is_bl)
                            bold_mask.append(is_bd)
                        elif sloc == "br" and sub.attrib.get(f"{W}type", "") not in ("page", "column"):
                            chars.append("\n")
                            blue_mask.append(False)
                            bold_mask.append(False)
                else:
                    _walk_p(ch)

        _walk_p(p)

    full_text = "".join(chars)
    n = len(full_text)
    if n == 0:
        return "", [], ""

    raw_ranges: List[Tuple[int, int]] = []
    i = 0
    while i < n:
        if blue_mask[i]:
            j = i + 1
            while j < n and blue_mask[j]:
                j += 1
            raw_ranges.append((i, j))
            i = j
        else:
            i += 1

    if not raw_ranges:
        return full_text, [], ""

    # Bridge tiny non-blue horizontal whitespace/punctuation inside the same paragraph (e.g. `(B:'3') (None:'  ') (B:'If you...')`)
    merged_ranges: List[Tuple[int, int]] = [raw_ranges[0]]
    for s_cur, e_cur in raw_ranges[1:]:
        s_prev, e_prev = merged_ranges[-1]
        gap = full_text[e_prev:s_cur]
        gap_window = full_text[max(0, e_prev - 1) : min(n, s_cur + 1)]
        if (
            "\n" not in gap
            and len(gap) <= 16
            and _PUNCT_BRIDGE_ONLY_RE.match(gap)
            and not _QUOTE_BOUNDARY_SPLIT_RE.search(gap_window)
        ):
            merged_ranges[-1] = (s_prev, e_cur)
        else:
            merged_ranges.append((s_cur, e_cur))

    spans_out: List[Dict] = []
    standalone_citation = ""
    non_ws_first = len(full_text) - len(full_text.lstrip(" \t\r\n\u3000“\"'‘「『"))
    non_ws_last = len(full_text.rstrip(" \t\r\n\u3000”\"'’」』"))

    def _clean_inner_content(raw_seg: str) -> str:
        s = re.sub(r"（或作[：:][^）]{1,16}）|\(or\s+[^)]{1,24}\)", "", raw_seg, flags=re.IGNORECASE)
        s = _TRAILING_CITATION_STRIP_RE.sub("", s)
        return s.strip()

    for s0, e0 in merged_ranges:
        # Skip inline book-title mentions wrapped in black `《...》`
        if s0 > 0 and e0 < n and full_text[s0 - 1] == "《" and full_text[e0] == "》":
            continue

        block = full_text[s0:e0]
        # Check if this entire blue block is ONLY a standalone citation / 摘自 line (e.g. `——《卷六・篇名》`)
        if _PURE_CITATION_SEGMENT_RE.match(block):
            c_h, _, _ = _parse_citation_and_classic_ref_from_tail(block)
            if c_h and not standalone_citation:
                standalone_citation = c_h
            continue

        cur = 0
        b_len = len(block)
        while cur < b_len:
            # Skip leading whitespace / stray punctuation between back-to-back segments
            while cur < b_len and (block[cur].isspace() or block[cur] in "，,。；;"):
                cur += 1
            if cur >= b_len:
                break

            sub_rem = block[cur:]
            if _PURE_CITATION_SEGMENT_RE.match(sub_rem):
                c_h, _, _ = _parse_citation_and_classic_ref_from_tail(sub_rem)
                if c_h and not standalone_citation:
                    standalone_citation = c_h
                break

            # Strip leading speaker introducer
            after_intro, had_intro = _strip_introducer_prefix(sub_rem)
            if had_intro:
                cur += len(sub_rem) - len(after_intro)
                while cur < b_len and block[cur].isspace():
                    cur += 1
                if cur >= b_len:
                    break

            # Case A: Segment starts with an outer opening quote `“` / `"` / `「` / `『`
            if block[cur] in '“"「『«':
                open_ch = block[cur]
                close_chars = '”"」』»' if open_ch != '"' else '"'
                q_content_start = cur + 1
                # Find matching outer closing quote (nested quotes inside use `‘...’`)
                close_pos = -1
                k = q_content_start
                while k < b_len:
                    if block[k] in close_chars:
                        close_pos = k
                        break
                    k += 1

                if close_pos >= 0:
                    raw_inner = block[q_content_start:close_pos]
                    abs_s = s0 + q_content_start
                    abs_e = s0 + close_pos
                    cit_h, cls_r, consumed_after = _parse_citation_and_classic_ref_from_tail(block[close_pos + 1 :])
                    # If citation wasn't blue (colored black right after blue `”`), also inspect `full_text[e0:]`!
                    if not cit_h and not cls_r and (close_pos + 1 + consumed_after) >= b_len - 1:
                        cit_h, cls_r, _ = _parse_citation_and_classic_ref_from_tail(full_text[e0 : min(n, e0 + 140)])
                    clean_seg = _clean_inner_content(raw_inner)
                    if clean_seg and not _PURE_CITATION_SEGMENT_RE.match(clean_seg):
                        spans_out.append({
                            "text": clean_seg,
                            "raw_start": abs_s,
                            "raw_end": abs_e,
                            "citation_hint": cit_h,
                            "classic_ref": cls_r,
                            "has_bold": any(bold_mask[abs_s:abs_e]),
                            "has_attribution": bool(had_intro or cit_h or cls_r),
                            "unclosed_quote": False,
                            "continued_quote": False,
                            "starts_at_zero": s0 <= non_ws_first + 2 and cur == 0,
                            "ends_at_end": e0 >= non_ws_last - 2 and (close_pos + 1 + consumed_after) >= b_len - 1,
                        })
                    cur = close_pos + 1 + consumed_after
                    continue
                else:
                    # Unclosed outer quote running to the end of cell (cross-row split quote Part 1!)
                    raw_inner = block[q_content_start:]
                    abs_s = s0 + q_content_start
                    abs_e = e0
                    clean_seg = _clean_inner_content(raw_inner)
                    if clean_seg and not _PURE_CITATION_SEGMENT_RE.match(clean_seg):
                        spans_out.append({
                            "text": clean_seg,
                            "raw_start": abs_s,
                            "raw_end": abs_e,
                            "citation_hint": "",
                            "classic_ref": "",
                            "has_bold": any(bold_mask[abs_s:abs_e]),
                            "has_attribution": bool(had_intro),
                            "unclosed_quote": True,
                            "continued_quote": False,
                            "starts_at_zero": s0 <= non_ws_first + 2 and cur == 0,
                            "ends_at_end": e0 >= non_ws_last - 2,
                        })
                    break

            # Case B: Segment does NOT start with an opening quote
            next_open = -1
            next_close = -1
            for k in range(cur, b_len):
                if block[k] in '“「『«' and next_open < 0:
                    next_open = k
                elif block[k] in '”」』»' and next_close < 0:
                    next_close = k

            if next_close >= 0 and (next_open < 0 or next_close < next_open):
                # Runs up to an unmatched closing `”` (either cross-row continuation or uncolored opening quote)
                raw_inner = block[cur:next_close]
                abs_s = s0 + cur
                abs_e = s0 + next_close
                cit_h, cls_r, consumed_after = _parse_citation_and_classic_ref_from_tail(block[next_close + 1 :])
                if not cit_h and not cls_r and (next_close + 1 + consumed_after) >= b_len - 1:
                    cit_h, cls_r, _ = _parse_citation_and_classic_ref_from_tail(full_text[e0 : min(n, e0 + 140)])
                clean_seg = _clean_inner_content(raw_inner)
                is_cont = bool(s0 <= non_ws_first + 2 and cur == 0)
                if clean_seg and not _PURE_CITATION_SEGMENT_RE.match(clean_seg):
                    spans_out.append({
                        "text": clean_seg,
                        "raw_start": abs_s,
                        "raw_end": abs_e,
                        "citation_hint": cit_h,
                        "classic_ref": cls_r,
                        "has_bold": any(bold_mask[abs_s:abs_e]),
                        "has_attribution": bool(cit_h or cls_r),
                        "unclosed_quote": False,
                        "continued_quote": is_cont,
                        "starts_at_zero": is_cont,
                        "ends_at_end": e0 >= non_ws_last - 2 and (next_close + 1 + consumed_after) >= b_len - 1,
                    })
                cur = next_close + 1 + consumed_after
                continue

            if next_open > cur:
                # Non-quote prefix before an opening quote `“`
                prefix_raw = block[cur:next_open]
                _, is_pure_intro = _strip_introducer_prefix(prefix_raw)
                if is_pure_intro or len(normalize_cn_loose(prefix_raw)) < 4:
                    cur = next_open
                    continue
                abs_s = s0 + cur
                abs_e = s0 + next_open
                clean_seg = _clean_inner_content(prefix_raw)
                if clean_seg and not _PURE_CITATION_SEGMENT_RE.match(clean_seg):
                    spans_out.append({
                        "text": clean_seg,
                        "raw_start": abs_s,
                        "raw_end": abs_e,
                        "citation_hint": "",
                        "classic_ref": "",
                        "has_bold": any(bold_mask[abs_s:abs_e]),
                        "has_attribution": False,
                        "unclosed_quote": False,
                        "continued_quote": False,
                        "starts_at_zero": s0 <= non_ws_first + 2 and cur == 0,
                        "ends_at_end": False,
                    })
                cur = next_open
                continue

            # Pure unquoted blue block (e.g. numbered stanza or unquoted paragraph)
            raw_inner = block[cur:]
            abs_s = s0 + cur
            abs_e = e0
            # Extract trailing inline citation if any before stripping it
            cit_h = ""
            cls_r = ""
            m_tr_cit = _TRAILING_CITATION_STRIP_RE.search(raw_inner)
            if m_tr_cit:
                cit_h, cls_r, _ = _parse_citation_and_classic_ref_from_tail(m_tr_cit.group(0))
            if not cit_h and not cls_r:
                cit_h, cls_r, _ = _parse_citation_and_classic_ref_from_tail(full_text[e0 : min(n, e0 + 140)])
            clean_seg = _clean_inner_content(raw_inner)
            if clean_seg and not _PURE_CITATION_SEGMENT_RE.match(clean_seg):
                spans_out.append({
                    "text": clean_seg,
                    "raw_start": abs_s,
                    "raw_end": abs_e,
                    "citation_hint": cit_h,
                    "classic_ref": cls_r,
                    "has_bold": any(bold_mask[abs_s:abs_e]),
                    "has_attribution": bool(had_intro or cit_h or cls_r),
                    "unclosed_quote": False,
                    "continued_quote": False,
                    "starts_at_zero": s0 <= non_ws_first + 2 and cur == 0,
                    "ends_at_end": e0 >= non_ws_last - 2,
                })
            break

    return full_text, spans_out, standalone_citation


# Backward-compatible alias
_extract_cell_blue_bold_spans = _extract_cell_blue_spans


def _is_doc_header_or_byline_row(
    r_idx: int,
    zh_txt: str,
    en_txt: str,
    doc_title_norms: set,
) -> bool:
    zh_s = zh_txt.strip()
    en_s = en_txt.strip()
    if not zh_s and not en_s:
        return True
    if r_idx <= 2:
        f_norm, _, c_norm = _norm_doc_title_pair(zh_s)
        if r_idx == 0:
            if f_norm in doc_title_norms or c_norm in doc_title_norms:
                return True
            if len(zh_s) <= 60 and "“" not in zh_s and '"' not in zh_s and "。" not in zh_s:
                return True
        if r_idx == 1 and len(zh_s) <= 45 and "。" not in zh_s and "？" not in zh_s and "！" not in zh_s:
            # Author/region byline row
            if re.match(r"^(?:By\s+|Author\b)", en_s, re.IGNORECASE) or not en_s or len(zh_s) <= 24:
                return True
    # Also skip standalone section sub-heading rows inside a document
    if (
        len(zh_s) <= 36
        and "\n" not in zh_s
        and not any(p in zh_s for p in "。？！；：“”\"'‘’")
        and len(en_s) <= 140
        and not any(p in en_s for p in ".?!;:\"“”")
    ):
        return True
    return False


def extract_doc_quotes(docx_path: Path) -> Dict:
    """
    Extract all Blue text segments from a document/script `.docx` (skipping title & author byline rows,
    and stripping speaker introducers, outer quotes, & citation attributions).
    Returns:
      - `doc_title`: str
      - `docx_path`: str
      - `quotes`: List[Dict] (paired `[zh_quote, en_quote]` items for Master Library matching)
      - `zh_blue_items`: List[str] (all clean Chinese blue text segments in reading order for standalone export)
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
        return {"doc_title": p.stem, "docx_path": str(p), "quotes": [], "zh_blue_items": []}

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
    doc_title = top_heading
    if not doc_title and tbls:
        trs0 = tbls[0].findall("w:tr", NS)
        if trs0 and trs0[0].findall("w:tc", NS):
            r0_t = _extract_cell_text_accepted(trs0[0].findall("w:tc", NS)[0]).strip()
            if r0_t and len(r0_t) <= 120:
                doc_title = r0_t
    if not doc_title:
        doc_title = p.stem.strip()

    title_norms = set()
    for cand_t in (doc_title, p.stem):
        fn, _, cn = _norm_doc_title_pair(cand_t)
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
                zh_full, zh_spans, zh_standalone_cit = _extract_cell_blue_spans(tcs[0], style_map)
                en_full, en_spans, _ = (
                    _extract_cell_blue_spans(tcs[1], style_map)
                    if len(tcs) >= 2
                    else ("", [], "")
                )
                if t_idx == 0 and _is_doc_header_or_byline_row(r_idx, zh_full, en_full, title_norms):
                    continue

                # If this row was ONLY a standalone citation, propagate `zh_standalone_cit` backward to preceding rows!
                if not zh_spans and zh_standalone_cit:
                    for prev_item in reversed(raw_row_items):
                        if prev_item["tbl_idx"] != t_idx or (r_idx - prev_item["row_idx"]) > 6:
                            break
                        updated_any = False
                        for sp_prev in prev_item["zh_spans"]:
                            if not sp_prev["citation_hint"]:
                                sp_prev["citation_hint"] = zh_standalone_cit
                                sp_prev["has_attribution"] = True
                                updated_any = True
                        if not updated_any:
                            break
                    continue

                zh_spans = [s for s in zh_spans if len(normalize_cn_loose(s["text"])) >= 2]
                en_spans = [s for s in en_spans if len(re.sub(r"\W+", "", s["text"])) >= 3]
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
        # Single-column non-table document/script `.docx`: skip title (p0) and author byline (p1 if short)
        all_ps = body.findall("w:p", NS)
        start_pi = 1 if top_heading else 0
        if start_pi < len(all_ps):
            p1_txt = "".join(t.text or "" for t in all_ps[start_pi].findall(".//w:t", NS)).strip()
            if p1_txt and len(p1_txt) <= 28 and not any(ch in p1_txt for ch in "。？！；：“”"):
                start_pi += 1
        for pi_idx, ch_p in enumerate(all_ps[start_pi:], start=start_pi):
            fake_tc = ET.Element(f"{W}tc")
            fake_tc.append(copy.deepcopy(ch_p))
            zh_full, zh_spans, zh_standalone_cit = _extract_cell_blue_spans(fake_tc, style_map)
            if not zh_spans and zh_standalone_cit:
                for prev_item in reversed(raw_row_items):
                    if (pi_idx - prev_item["row_idx"]) > 6:
                        break
                    for sp_prev in prev_item["zh_spans"]:
                        if not sp_prev["citation_hint"]:
                            sp_prev["citation_hint"] = zh_standalone_cit
                            sp_prev["has_attribution"] = True
                continue
            zh_spans = [s for s in zh_spans if len(normalize_cn_loose(s["text"])) >= 2]
            if zh_spans:
                raw_row_items.append({
                    "tbl_idx": 0,
                    "row_idx": pi_idx,
                    "zh_full": zh_full,
                    "en_full": "",
                    "zh_spans": zh_spans,
                    "en_spans": [],
                })

    raw_quotes: List[Dict] = []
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
            z_txt = z_sp["text"]
            loose_len = len(normalize_cn_loose(z_txt))
            is_short_unattributed = bool(
                loose_len <= 28
                and not z_sp.get("has_bold", False)
                and not z_sp.get("has_attribution", False)
                and not z_sp.get("unclosed_quote", False)
                and not z_sp.get("continued_quote", False)
            )
            raw_quotes.append({
                "tbl_idx": item["tbl_idx"],
                "row_idx": item["row_idx"],
                "sub_idx": sub_i,
                "zh_quote": z_txt,
                "en_quote": e_txt,
                "all_row_en_quotes": [x["text"] for x in e_list],
                "citation_hint": z_sp["citation_hint"],
                "classic_ref": z_sp.get("classic_ref", ""),
                "has_bold": bool(z_sp.get("has_bold", False)),
                "has_attribution": bool(z_sp.get("has_attribution", False)),
                "is_short_unattributed": is_short_unattributed,
                "unclosed_quote": bool(z_sp.get("unclosed_quote", False) and sub_i == len(paired) - 1),
                "continued_quote": bool(z_sp.get("continued_quote", False) and sub_i == 0),
                "starts_at_zero": bool(z_sp["starts_at_zero"] and sub_i == 0),
                "ends_at_end": bool(z_sp["ends_at_end"] and sub_i == len(paired) - 1),
            })

    # Reassemble deterministic cross-row split quotes (`unclosed_quote` at end of Row r + `continued_quote` at start of Row r+1)
    quotes: List[Dict] = []
    qi = 0
    while qi < len(raw_quotes):
        cur_q = raw_quotes[qi]
        if (
            qi + 1 < len(raw_quotes)
            and cur_q["tbl_idx"] == raw_quotes[qi + 1]["tbl_idx"]
            and raw_quotes[qi + 1]["row_idx"] == cur_q["row_idx"] + 1
            and cur_q["unclosed_quote"]
            and raw_quotes[qi + 1]["continued_quote"]
        ):
            nxt_q = raw_quotes[qi + 1]
            comb_zh = cur_q["zh_quote"] + nxt_q["zh_quote"]
            comb_en = (cur_q["en_quote"] + " " + nxt_q["en_quote"]).strip()
            quotes.append({
                **cur_q,
                "zh_quote": comb_zh,
                "en_quote": comb_en,
                "citation_hint": nxt_q["citation_hint"] or cur_q["citation_hint"],
                "classic_ref": nxt_q.get("classic_ref") or cur_q.get("classic_ref", ""),
                "has_bold": cur_q["has_bold"] or nxt_q["has_bold"],
                "has_attribution": cur_q["has_attribution"] or nxt_q["has_attribution"],
                "is_short_unattributed": False,
                "unclosed_quote": False,
                "continued_quote": False,
                "ends_at_end": nxt_q["ends_at_end"],
            })
            qi += 2
            continue
        quotes.append(cur_q)
        qi += 1

    zh_blue_items = [q["zh_quote"] for q in quotes if q["zh_quote"].strip()]

    return {
        "doc_title": doc_title,
        "docx_path": str(p),
        "quotes": quotes,
        "zh_blue_items": zh_blue_items,
    }


# ---------------------------------------------------------------------------
# 3. Fast 2-Column `[中文 | 英文]` Master Library Index & Matcher
# ---------------------------------------------------------------------------

def _clean_library_article_display_title(raw_title: str) -> str:
    s = (raw_title or "").strip().strip("《》_")
    s = _LANG_FILE_PREFIX_RE.sub("", s).strip(" _")
    # Strip trailing workflow suffixes (`_标you稿`, `-新增分段`, `-有新分段`, `【标you】`, `_2026xxxx`)
    s = re.sub(r"(?:[\s_\-]*(?:标you汇总稿|标you稿|【标you】|\[标you\]|有新分段|新增分段|更新|(?:\d{8})(?:-\d+)?))+[\s_]*$", "", s, flags=re.IGNORECASE).strip(" _")
    # Strip numeric file-index prefixes like `1-10_`, `2-47_`, `08 `, `10_` while keeping `第一条` / `选段59`
    s = re.sub(r"^\d+(?:-\d+)*[\s_]+(?=[\u4e00-\u9fff《“])", "", s).strip(" _")
    return s


def _norm_lib_title_key(title: str) -> str:
    s = _clean_library_article_display_title(t2s(title or ""))
    s = re.sub(r"^(?:\d+(?:-\d+)*(?:[\s_]+\d{2,4})?[\s_]+)", "", s)
    s = _TRAILING_DATE_TAG_RE.sub("", s)
    return re.sub(r"[^\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+", "", s).lower()


def _build_cn_loose_with_map(raw_cn: str) -> Tuple[str, List[int]]:
    loose_chars: List[str] = []
    idx_map: List[int] = []
    conv_cn = t2s(raw_cn or "")
    for i, ch in enumerate(conv_cn):
        if _CN_LOOSE_KEEP_CHAR_RE.match(ch):
            loose_chars.append(ch.lower())
            idx_map.append(i)
    return "".join(loose_chars), idx_map


def _parse_single_bilingual_lib_docx(task: Tuple[int, str, str]) -> List[Dict]:
    file_order, rel_posix, abs_path_str = task
    p = Path(abs_path_str)
    stem_disp = _clean_library_article_display_title(p.stem)
    is_vol3_part3 = bool(re.match(r"^3-\d+", p.name.strip()))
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
    section_topic_title: str = ""
    tbl_seq = 0
    main_vol_rx = re.compile(rf"^(?:{re.escape('话在肉身显现')}|第[一二三四五六七八九十]+卷|卷[一二三四五六七八九十]+)")

    for ch in body:
        loc = _local_name(ch.tag)
        if loc == "p":
            pt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if pt and len(pt) <= 200:
                pending_headings.append(pt)
                clean_pt = _clean_library_article_display_title(pt)
                if (
                    clean_pt
                    and re.search(r"[\u4e00-\u9fff]", clean_pt)
                    and not re.match(r"^选段\s*\d+$", clean_pt)
                    and not main_vol_rx.match(clean_pt)
                ):
                    section_topic_title = clean_pt
        elif loc == "tbl":
            trs = ch.findall("w:tr", NS)
            r0_cn = ""
            if trs:
                tcs0 = trs[0].findall("w:tc", NS)
                if tcs0:
                    r0_cn = _extract_cell_text_accepted(tcs0[0]).strip()

            # Prefer canonical Chinese heading inside the document over English or numbered filenames!
            if pending_headings and re.search(r"[\u4e00-\u9fff]", pending_headings[-1]):
                art_title = _clean_library_article_display_title(pending_headings[-1])
            elif (
                r0_cn
                and len(r0_cn) <= 90
                and "\n" not in r0_cn
                and "。" not in r0_cn
                and re.search(r"[\u4e00-\u9fff]", r0_cn)
            ):
                art_title = _clean_library_article_display_title(r0_cn)
            elif pending_headings:
                art_title = _clean_library_article_display_title(pending_headings[-1])
            else:
                art_title = stem_disp

            # Disambiguate bare `选段59` with its parent topic heading (`如何经历失败跌倒、试炼熬炼的话语 · 选段59`)
            if re.match(r"^选段\s*\d+$", art_title) and section_topic_title and section_topic_title != art_title:
                art_title = f"{section_topic_title} · {art_title}"

            title_keys = set()
            extra_cands = [art_title, stem_disp, section_topic_title] + pending_headings[-2:]
            if is_vol3_part3:
                extra_cands.append("第三部分")
            for cand_t in extra_cands:
                if not cand_t:
                    continue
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

                # Skip pure article-title header row (`Row 0`) so short title cells aren't mistaken for body paragraphs
                if (
                    r_idx == 0
                    and len(trs) >= 2
                    and len(cn_txt.strip()) <= 90
                    and not any(p_ch in cn_txt for p_ch in "。？！；")
                    and _norm_lib_title_key(cn_txt) in title_keys
                ):
                    continue

                # If an anthology table has inline chapter title rows, update cur_art_title dynamically
                if tbl_count == 1 and len(trs) > 40 and len(cn_txt.strip()) <= 50 and "。" not in cn_txt and "\n" not in cn_txt.strip():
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
        raise FileNotFoundError(f"找不到中英总库路径：{lib_p}")

    files_meta: List[Tuple[str, str, int, int]] = []
    skip_dir_toks = ("output", "temp", "初筛", *['讲道稿排查神话', '神话摘取', '排查神话'])
    if lib_p.is_file():
        st = lib_p.stat()
        files_meta.append((lib_p.name, str(lib_p), st.st_mtime_ns, st.st_size))
    else:
        for root_d, dirnames, filenames in os.walk(lib_p):
            dirnames[:] = [
                d for d in sorted(dirnames)
                if not d.startswith(".") and not any(k in d.lower() for k in skip_dir_toks)
            ]
            for fn in sorted(filenames):
                if not fn.lower().endswith(".docx") or _is_generated_quote_artifact(fn):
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
                    f"{len(cached[1].rows)} 个总库段落（0.00s）"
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
                f"📚 中英总库索引加载完成：共 {len(files_meta)} 份文档、{len(all_rows)} 个总库段落"
                f"（耗时 {time.perf_counter() - t0:.2f}s）"
            )
        return idx_obj


_OPEN_TO_CLOSE_QUOTE = {"“": "”", "‘": "’", "「": "」", "『": "』"}
_CLOSE_TO_OPEN_QUOTE = {v: k for k, v in _OPEN_TO_CLOSE_QUOTE.items()}


def _expand_span_terminal_punct(text: str, s: int, e: int) -> Tuple[int, int]:
    n = len(text)
    s = max(0, min(n, s))
    e = max(s, min(n, e))
    # Include trailing sentence punctuation (`。？！；.?!;`) immediately following matched quote
    while e < n and text[e] in "。？！；.?!;":
        e += 1
    # Include inline footnote marker like `[a]` right after punctuation if present
    m_fn = _FOOTNOTE_BRACKET_TAG_RE.match(text, e)
    if m_fn:
        e = m_fn.end()
    # If an opening quote immediately precedes `s` and a closing quote immediately follows `e`, wrap both symmetrically
    if s > 0 and e < n and text[s - 1] in _OPEN_TO_CLOSE_QUOTE and text[e] == _OPEN_TO_CLOSE_QUOTE[text[s - 1]]:
        s -= 1
        e += 1
    else:
        if s > 0 and text[s - 1] in _OPEN_TO_CLOSE_QUOTE:
            oq = text[s - 1]
            cq = _OPEN_TO_CLOSE_QUOTE[oq]
            sub = text[s:e]
            if sub.count(cq) > sub.count(oq):
                s -= 1
        if e < n and text[e] in _CLOSE_TO_OPEN_QUOTE:
            cq = text[e]
            oq = _CLOSE_TO_OPEN_QUOTE[cq]
            sub = text[s:e]
            if sub.count(oq) > sub.count(cq):
                e += 1
    return s, e


def _tokenize_en_clean(lib_en: str) -> List[Tuple[int, int, str]]:
    """Tokenize English text into `(char_start, char_end, lower_word)` skipping `(s)`/`(pl)` and `[a]` footnote tags."""
    tokens: List[Tuple[int, int, str]] = []
    n_en = len(lib_en)
    i = 0
    while i < n_en:
        m_fn = _FOOTNOTE_BRACKET_TAG_RE.match(lib_en, i)
        if m_fn:
            i = m_fn.end()
            continue
        m_pr = _PRONOUN_TAG_RE.match(lib_en, i)
        if m_pr:
            i = m_pr.end()
            continue
        m_w = _EN_WORD_SPAN_RE.match(lib_en, i)
        if m_w:
            w_start, w_end = m_w.start(), m_w.end()
            w_norm = m_w.group(0).lower().replace("’", "'")
            m_tag = _PRONOUN_TAG_RE.match(lib_en, w_end)
            if m_tag:
                w_end = m_tag.end()
            tokens.append((w_start, w_end, w_norm))
            i = w_end
        else:
            i += 1
    return tokens


def _prune_outlier_edge_blocks(blocks: List[difflib.Match], max_small_size: int = 2) -> List[difflib.Match]:
    """Prune 1–2 token accidental boundary matches separated by huge gaps in target text."""
    pruned = list(blocks)
    while len(pruned) >= 2:
        b0, b1 = pruned[0], pruned[1]
        gap_a = b1.a - (b0.a + b0.size)
        gap_b = b1.b - (b0.b + b0.size)
        if b0.size <= max_small_size and gap_b > max(gap_a * 2 + 3, gap_a + 5):
            pruned.pop(0)
        else:
            break
    while len(pruned) >= 2:
        bn2, bn1 = pruned[-2], pruned[-1]
        gap_a = bn1.a - (bn2.a + bn2.size)
        gap_b = bn1.b - (bn2.b + bn2.size)
        if bn1.size <= max_small_size and gap_b > max(gap_a * 2 + 3, gap_a + 5):
            pruned.pop()
        else:
            break
    return pruned


def _en_lexical_overlap(en_quote: str, lib_en: str) -> float:
    if not en_quote or not lib_en:
        return 0.0
    q_clean = _FOOTNOTE_BRACKET_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", en_quote.lower()))
    l_clean = _FOOTNOTE_BRACKET_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", lib_en.lower()))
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
    lib_cn: str = "",
) -> Tuple[int, int]:
    """
    Locate `[en_s, en_e)` in `lib_en` corresponding to `en_quote` & `zh_span`:
      - Full-paragraph & start/end boundary locks when Chinese starts at 0 or ends at paragraph end;
      - Pronoun-tag `(s)`/`(pl)` & footnote `[a]` agnostic word-token alignment with F1 + position prior;
      - Outlier boundary token pruning (prevents common words like 'What'/'You' from jumping sentences);
      - Sentence-boundary snapping when Chinese starts/ends on a full sentence boundary and 1–5 edge words were retranslated.
    """
    n_en = len(lib_en)
    if n_en == 0:
        return (0, 0)

    zh_starts_zero = zh_span[0] <= 1
    zh_ends_end = lib_cn_len > 0 and zh_span[1] >= lib_cn_len - 1
    if zh_starts_zero and zh_ends_end:
        return (0, n_en)

    zh_at_sent_start = zh_starts_zero
    zh_at_sent_end = zh_ends_end
    zh_ends_full_stop = zh_ends_end
    zh_ends_clause_delim = zh_ends_end
    zh_lock_zero = zh_starts_zero and zh_ends_end
    if lib_cn:
        zh_slice = lib_cn[max(0, zh_span[0]) : min(len(lib_cn), zh_span[1])]
        if zh_starts_zero and any(p in zh_slice for p in "。？！；\n"):
            zh_lock_zero = True
        left_cn = lib_cn[: zh_span[0]].rstrip(" \t\r\n\u3000“‘「『")
        zh_at_sent_start = (len(left_cn) == 0) or (left_cn[-1] in "。？！；：）”’」』\n")
        right_prev = lib_cn[: zh_span[1]].rstrip(" \t\r\n\u3000”’」』")
        zh_ends_full_stop = (zh_span[1] >= len(lib_cn)) or (bool(right_prev) and right_prev[-1] in "。？！\n")
        zh_at_sent_end = zh_ends_full_stop or (bool(right_prev) and right_prev[-1] == "；")
        right_after = lib_cn[zh_span[1] : min(len(lib_cn), zh_span[1] + 4)]
        zh_ends_clause_delim = zh_at_sent_end or (bool(right_prev) and right_prev[-1] in "，、：") or any(
            c in right_after for c in "，；。？！\n"
        )

    clean_q = (en_quote or "").strip().strip(_OUTER_QUOTES_CHARS).strip()
    if clean_q:
        # 1. Fast fuzzy substring match
        direct = docx_xml_utils.find_fuzzy_substring_span(lib_en, clean_q)
        if direct is not None:
            ds, de = _expand_span_terminal_punct(lib_en, direct[0], direct[1])
            if zh_lock_zero:
                ds = 0
            if zh_ends_end:
                de = n_en
            return (ds, de)

        # 2. Pronoun-tag (`(s)`/`(pl)`) & footnote `[a]` agnostic word-token sequence alignment
        lib_tokens = _tokenize_en_clean(lib_en)
        q_clean_no_tag = _FOOTNOTE_BRACKET_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", clean_q))
        q_words = [m.group(0).lower().replace("’", "'") for m in _EN_WORD_SPAN_RE.finditer(q_clean_no_tag)]

        if lib_tokens and q_words:
            lib_words = [t[2] for t in lib_tokens]
            m_len = len(q_words)
            # Check exact contiguous word match after stripping `(s)`/`(pl)`/`[a]`
            for k in range(0, len(lib_words) - m_len + 1):
                if lib_words[k : k + m_len] == q_words:
                    es, ee = _expand_span_terminal_punct(lib_en, lib_tokens[k][0], lib_tokens[k + m_len - 1][1])
                    if zh_lock_zero:
                        es = 0
                    if zh_ends_end:
                        ee = n_en
                    return (es, ee)

            # Sliding-window SequenceMatcher with outlier pruning + F1 + Chinese relative position prior
            exp_r0 = (zh_span[0] / lib_cn_len) if lib_cn_len > 0 else 0.0
            exp_r1 = (zh_span[1] / lib_cn_len) if lib_cn_len > 0 else 1.0
            win_len = min(len(lib_words), max(m_len + 24, int(m_len * 1.40)))
            step = max(1, m_len // 5)
            offsets = list(range(0, max(1, len(lib_words) - win_len + 1), step))
            if len(lib_words) > win_len and (len(lib_words) - win_len) not in offsets:
                offsets.append(len(lib_words) - win_len)

            best_score = 0.0
            best_info: Optional[Tuple[int, int, int, int, float]] = None  # (t_s, t_e, lead_unm, tail_unm, recall)

            for w0 in offsets:
                sub_w = lib_words[w0 : w0 + win_len]
                sm = difflib.SequenceMatcher(None, q_words, sub_w, autojunk=False)
                raw_blocks = [b for b in sm.get_matching_blocks() if b.size > 0]
                blocks = _prune_outlier_edge_blocks(raw_blocks, max_small_size=2)
                if not blocks:
                    continue
                matched = sum(b.size for b in blocks)
                recall = matched / max(1, m_len)
                if recall < 0.56:
                    continue
                t_s = w0 + blocks[0].b
                t_e = w0 + blocks[-1].b + blocks[-1].size - 1
                span_w_len = max(1, t_e - t_s + 1)
                f1 = (2.0 * matched) / (m_len + span_w_len)
                cand_r0 = lib_tokens[t_s][0] / max(1, n_en)
                cand_r1 = lib_tokens[t_e][1] / max(1, n_en)
                pos_pen = 0.16 * (abs(cand_r0 - exp_r0) + abs(cand_r1 - exp_r1)) if lib_cn_len > 0 else 0.0
                sc = f1 - pos_pen
                if sc > best_score:
                    best_score = sc
                    lead_unm = blocks[0].a
                    tail_unm = m_len - (blocks[-1].a + blocks[-1].size)
                    best_info = (t_s, t_e, lead_unm, tail_unm, recall)

            if best_info is not None and best_info[4] >= 0.58:
                t_s, t_e, lead_unm, tail_unm, _ = best_info

                # Snap retranslated sentence start (e.g. `What people seek` -> `What people pursue`)
                if zh_at_sent_start and t_s > 0:
                    prev_gap = lib_en[lib_tokens[t_s - 1][1] : lib_tokens[t_s][0]]
                    if lead_unm > 0 or not any(p_ch in prev_gap for p_ch in ".?!;)\n"):
                        max_back = min(t_s, max(lead_unm * 3 + 12, 20) if lead_unm > 0 else 8)
                        snap_s = None
                        for back in range(1, max_back + 1):
                            prev_tok_idx = t_s - back
                            gap_txt = lib_en[lib_tokens[prev_tok_idx][1] : lib_tokens[prev_tok_idx + 1][0]]
                            if any(p_ch in gap_txt for p_ch in ".?!;)\n"):
                                snap_s = prev_tok_idx + 1
                                break
                            if prev_tok_idx == 0:
                                snap_s = 0
                                break
                        if snap_s is not None and snap_s < t_s:
                            t_s = snap_s

                # Snap retranslated sentence end (never cut off mid-sentence when Chinese ends on a full sentence stop!)
                if zh_at_sent_end and t_e + 1 < len(lib_tokens):
                    stop_chars = ".?!\n" if zh_ends_full_stop else ".?!;\n"
                    cur_tail_txt = lib_en[
                        lib_tokens[t_e][1] : (lib_tokens[t_e + 1][0] if t_e + 1 < len(lib_tokens) else n_en)
                    ]
                    if not any(p_ch in cur_tail_txt for p_ch in stop_chars):
                        max_fwd = min(
                            len(lib_tokens) - 1 - t_e,
                            max(tail_unm * 3 + 18, 30) if zh_ends_full_stop else max(tail_unm * 2 + 12, 18),
                        )
                        snap_e = None
                        for fwd in range(1, max_fwd + 1):
                            nxt_tok_idx = t_e + fwd
                            after_txt = lib_en[
                                lib_tokens[nxt_tok_idx][1] : (
                                    lib_tokens[nxt_tok_idx + 1][0] if nxt_tok_idx + 1 < len(lib_tokens) else n_en
                                )
                            ]
                            if any(p_ch in after_txt for p_ch in stop_chars) or nxt_tok_idx == len(lib_tokens) - 1:
                                snap_e = nxt_tok_idx
                                break
                        if snap_e is not None and snap_e > t_e:
                            t_e = snap_e
                elif zh_ends_clause_delim and t_e + 1 < len(lib_tokens):
                    # Avoid leaving a dangling conjunction/preposition/auxiliary like `humiliation and` when clause order shifted
                    dangling_words = {
                        "and", "or", "nor", "but", "to", "of", "in", "on", "for", "with", "by", "at", "from",
                        "into", "upon", "the", "a", "an", "is", "are", "was", "were", "be", "too", "very",
                        "that", "which", "who", "whom", "whose",
                    }
                    cur_tail_txt = lib_en[lib_tokens[t_e][1] : lib_tokens[t_e + 1][0]]
                    if (lib_tokens[t_e][2] in dangling_words or tail_unm > 0) and not any(
                        p_ch in cur_tail_txt for p_ch in ",;.?!—–\n"
                    ):
                        max_fwd_cl = min(len(lib_tokens) - 1 - t_e, max(tail_unm * 2 + 10, 14))
                        for fwd in range(1, max_fwd_cl + 1):
                            nxt_tok_idx = t_e + fwd
                            after_txt = lib_en[
                                lib_tokens[nxt_tok_idx][1] : (
                                    lib_tokens[nxt_tok_idx + 1][0] if nxt_tok_idx + 1 < len(lib_tokens) else n_en
                                )
                            ]
                            if any(p_ch in after_txt for p_ch in ",;.?!—–\n"):
                                t_e = nxt_tok_idx
                                break

                es, ee = _expand_span_terminal_punct(lib_en, lib_tokens[t_s][0], lib_tokens[t_e][1])
                if zh_lock_zero:
                    es = 0
                if zh_ends_end:
                    ee = n_en
                return (es, ee)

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
            s_out = 0 if zh_starts_zero else picked[0][0]
            e_out = n_en if zh_ends_end else picked[-1][1]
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
    preferred_para_key: str = "",
    preferred_title_keys: Sequence[str] = (),
    min_raw_zh_offset: int = 0,
) -> Optional[Dict]:
    """
    Match `(zh_quote, en_quote, citation_hint)` against `lib_idx`.
    Returns `{'row': dict, 'zh_span': (s, e), 'en_span': (s, e), 'matched_en_quote': str, 'cn_sim': float, 'score': float}` or None.
    """
    q_loose = normalize_cn_loose(zh_quote)
    if len(q_loose) < 4:
        return None

    cands = lib_idx.retrieve_candidates(zh_quote, citation_hint=citation_hint, top_k=36)
    if preferred_title_keys:
        seen_ids = {id(c) for c in cands}
        for ptk in preferred_title_keys:
            for r_i in lib_idx.title_to_rows.get(ptk, ()):
                row_obj = lib_idx.rows[r_i]
                if id(row_obj) not in seen_ids:
                    cands.append(row_obj)
                    seen_ids.add(id(row_obj))
    if not cands:
        return None

    hint_key = _norm_lib_title_key(citation_hint) if citation_hint else ""
    pref_tset = set(preferred_title_keys or ())
    q_grams = {q_loose[i : i + 4] for i in range(len(q_loose) - 3)} if len(q_loose) >= 4 else set()

    def _title_bonus(cand: Dict) -> float:
        bonus = 0.0
        if preferred_para_key and cand["para_key"] == preferred_para_key:
            bonus += 0.42
        elif pref_tset and (cand["title_keys"] & pref_tset):
            bonus += 0.28
        if hint_key:
            for tk in cand["title_keys"]:
                if hint_key == tk:
                    bonus += 0.35
                    break
                if len(hint_key) >= 3 and (hint_key in tk or tk in hint_key):
                    bonus += 0.25
                    break
        return bonus

    best_match: Optional[Dict] = None
    best_total_score = 0.0

    for cand in cands:
        c_loose = cand["cn_loose"]
        l_map = cand["loose_to_raw"]
        if len(c_loose) < max(4, int(len(q_loose) * 0.72)):
            continue

        # Search offset inside `c_loose` when matching sequential sub-quotes within the same paragraph
        start_loose_idx = 0
        if preferred_para_key and cand["para_key"] == preferred_para_key and min_raw_zh_offset > 0:
            for li_k, raw_k in enumerate(l_map):
                if raw_k >= min_raw_zh_offset:
                    start_loose_idx = li_k
                    break

        zh_raw_span: Optional[Tuple[int, int]] = None
        matched_loose_span_len = 0
        cn_sim = 0.0

        pos = c_loose.find(q_loose, start_loose_idx)
        if pos < 0 and start_loose_idx > 0:
            pos = c_loose.find(q_loose)
        if pos >= 0:
            cn_sim = 1.0
            matched_loose_span_len = len(q_loose)
            zh_raw_span = (l_map[pos], l_map[pos + len(q_loose) - 1] + 1)
        else:
            # Fast 4-gram prefilter before running `SequenceMatcher` so non-matching candidates skip in microseconds
            if len(q_grams) >= 8:
                gram_hits = sum(1 for g in q_grams if g in c_loose)
                if gram_hits / len(q_grams) < 0.25:
                    continue

            q_len = len(q_loose)
            win = min(len(c_loose), max(q_len + 18, int(q_len * 1.24)))
            step = max(1, q_len // 4)
            best_f1 = 0.0
            best_recall = 0.0
            best_l_range: Optional[Tuple[int, int]] = None
            offsets = list(range(start_loose_idx, max(start_loose_idx + 1, len(c_loose) - win + 1), step))
            if len(c_loose) > win and (len(c_loose) - win) not in offsets:
                offsets.append(len(c_loose) - win)
            for off in offsets:
                sub_c = c_loose[off : off + win]
                sm = difflib.SequenceMatcher(None, q_loose, sub_c, autojunk=False)
                raw_b = [b for b in sm.get_matching_blocks() if b.size >= 2 or (q_len <= 10 and b.size >= 1)]
                blocks = _prune_outlier_edge_blocks(raw_b, max_small_size=2)
                if not blocks:
                    continue
                matched = sum(b.size for b in blocks)
                recall = matched / q_len
                if recall < 0.80:
                    continue
                l_s = off + blocks[0].b
                l_e = off + blocks[-1].b + blocks[-1].size - 1
                sp_len = max(1, l_e - l_s + 1)
                f1 = (2.0 * matched) / (q_len + sp_len)
                if f1 > best_f1:
                    best_f1 = f1
                    best_recall = recall
                    best_l_range = (l_s, l_e)
            if best_l_range is not None and best_recall >= 0.82 and best_f1 >= 0.78:
                cn_sim = best_f1
                matched_loose_span_len = best_l_range[1] - best_l_range[0] + 1
                zh_raw_span = (l_map[best_l_range[0]], l_map[best_l_range[1]] + 1)

        if zh_raw_span is None or cn_sim < 0.78:
            continue

        # Pick best English quote if row/ellipsis had multiple English segments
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
                lib_cn=cand["cn_text"],
            )
            best_match = {
                "row": cand,
                "zh_span": zh_exp,
                "en_span": en_exp,
                "matched_en_quote": chosen_en_q,
                "matched_zh_quote": zh_quote,
                "matched_loose_span_len": matched_loose_span_len,
                "cn_sim": cn_sim,
                "score": total_sc,
            }

    return best_match


def match_quote_with_ellipsis_support(
    zh_quote: str,
    en_quote: str,
    citation_hint: str,
    lib_idx: BilingualLibraryIndex,
    all_row_en_quotes: Sequence[str] = (),
) -> List[Dict]:
    """
    Match a quote against `lib_idx`, automatically detecting whether `……` / `…` / `...` is:
      - Original punctuation in the Master Library -> 1 contiguous hit; OR
      - Document omission skipping middle sentences or spanning adjacent paragraphs -> split & match each used segment!
    """
    has_zh_ell = bool(_ELLIPSIS_SPLIT_RE.search(zh_quote or ""))
    if not has_zh_ell:
        single = match_quote_to_library(
            zh_quote,
            en_quote,
            citation_hint,
            lib_idx,
            all_row_en_quotes=all_row_en_quotes,
        )
        # Also try stripping leading hymn/list stanza number (e.g. `1　一个人活着的价值是什么？`) if prose paragraph has no number
        m_stanza = re.match(r"^\s*\d{1,2}[\s\u3000\.．、]+(.+)$", zh_quote or "", flags=re.DOTALL)
        if m_stanza and (single is None or single["cn_sim"] < 0.96):
            en_nostanza = re.sub(r"^\s*\d{1,2}[\.\s]+", "", en_quote or "").strip()
            alt_single = match_quote_to_library(
                m_stanza.group(1).strip(),
                en_nostanza,
                citation_hint,
                lib_idx,
                all_row_en_quotes=all_row_en_quotes,
            )
            if alt_single is not None and (single is None or alt_single["score"] > single["score"]):
                single = alt_single
        return [single] if single is not None else []

    # First check if the unsplit quote matches a library paragraph that ITSELF contains `……` at the same length
    whole_hit = match_quote_to_library(
        zh_quote,
        en_quote,
        citation_hint,
        lib_idx,
        all_row_en_quotes=all_row_en_quotes,
    )
    if whole_hit is not None and whole_hit["cn_sim"] >= 0.93:
        r_cn = whole_hit["row"]["cn_text"]
        zs, ze = whole_hit["zh_span"]
        q_l_len = len(normalize_cn_loose(zh_quote))
        if _ELLIPSIS_SPLIT_RE.search(r_cn[zs:ze]) and abs(whole_hit["matched_loose_span_len"] - q_l_len) <= 10:
            return [whole_hit]

    # Split on `……` / `…` / `...` into contiguous verbatim sub-quotes
    raw_zh_parts = [
        p.strip().strip(_OUTER_QUOTES_CHARS).strip()
        for p in _ELLIPSIS_SPLIT_RE.split(zh_quote or "")
    ]
    zh_parts = [p for p in raw_zh_parts if len(normalize_cn_loose(p)) >= 4]
    if len(zh_parts) <= 1:
        return [whole_hit] if whole_hit is not None else []

    raw_en_parts = [
        p.strip().strip(_OUTER_QUOTES_CHARS).strip()
        for p in _ELLIPSIS_SPLIT_RE.split(en_quote or "")
    ]
    en_parts = [p for p in raw_en_parts if len(re.sub(r"\W+", "", p)) >= 4]
    cand_en_pool = list(en_parts) + [x for x in (all_row_en_quotes or ()) if x]

    hits_out: List[Dict] = []
    anchor_pkey = ""
    anchor_tkeys: Tuple[str, ...] = ()
    last_zh_end_in_anchor = 0

    for idx_p, zp in enumerate(zh_parts):
        paired_ep = en_parts[idx_p] if len(en_parts) == len(zh_parts) else (en_parts[idx_p] if idx_p < len(en_parts) else "")
        sub_hit = match_quote_to_library(
            zp,
            paired_ep,
            citation_hint,
            lib_idx,
            all_row_en_quotes=cand_en_pool,
            preferred_para_key=anchor_pkey,
            preferred_title_keys=anchor_tkeys,
            min_raw_zh_offset=last_zh_end_in_anchor,
        )
        if sub_hit is not None:
            hits_out.append(sub_hit)
            if not anchor_pkey:
                anchor_pkey = sub_hit["row"]["para_key"]
                anchor_tkeys = tuple(sub_hit["row"]["title_keys"])
                last_zh_end_in_anchor = sub_hit["zh_span"][1]
            elif sub_hit["row"]["para_key"] == anchor_pkey:
                last_zh_end_in_anchor = max(last_zh_end_in_anchor, sub_hit["zh_span"][1])

    if hits_out:
        return hits_out
    return [whole_hit] if whole_hit is not None else []


# ---------------------------------------------------------------------------
# 3B. Gemini AI Verification & Bilingual Shading Span Calibration
# ---------------------------------------------------------------------------

_AI_RESCUE_SCHEMA = {
    "type": "object",
    "properties": {
        "matched_candidate_id": {"type": "integer"},
        "is_classic_quote": {"type": "boolean"},
        "zh_start": {"type": "string"},
        "zh_end": {"type": "string"},
        "en_start": {"type": "string"},
        "en_end": {"type": "string"},
    },
    "required": ["matched_candidate_id", "is_classic_quote", "zh_start", "zh_end", "en_start", "en_end"],
}

_AI_SPAN_AUDIT_SCHEMA = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "para_id": {"type": "integer"},
                    "verdict": {"type": "string", "enum": ["exact", "adjusted"]},
                    "spans": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "zh_start": {"type": "string"},
                                "zh_end": {"type": "string"},
                                "en_start": {"type": "string"},
                                "en_end": {"type": "string"},
                            },
                            "required": ["zh_start", "zh_end", "en_start", "en_end"],
                        },
                    },
                },
                "required": ["para_id", "verdict", "spans"],
            },
        }
    },
    "required": ["items"],
}


def _find_anchor_snippet_pos(
    full_text: str,
    snippet: str,
    is_end: bool,
    search_from: int = 0,
    is_english: bool = False,
) -> Optional[int]:
    """Deterministically locate `snippet` inside `full_text[search_from:]` (tolerating smart quotes & `you(s)`/`(pl)`)."""
    snip = (snippet or "").strip()
    if not snip or not full_text:
        return None
    n = len(full_text)
    search_from = max(0, min(n, search_from))

    # 1) Exact match
    p_exact = full_text.find(snip, search_from)
    if p_exact >= 0:
        return (p_exact + len(snip)) if is_end else p_exact

    # 2) Whitespace / quote-normalized fuzzy match
    f_loc = docx_xml_utils.find_fuzzy_substring_span(full_text[search_from:], snip)
    if f_loc is not None:
        return (search_from + f_loc[1]) if is_end else (search_from + f_loc[0])

    # 3) Language-specific loose token match
    if is_english:
        toks = _tokenize_en_clean(full_text[search_from:])
        q_clean = _FOOTNOTE_BRACKET_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", snip))
        q_w = [m.group(0).lower().replace("’", "'") for m in _EN_WORD_SPAN_RE.finditer(q_clean)]
        if toks and q_w:
            t_words = [t[2] for t in toks]
            m_l = len(q_w)
            for k in range(0, len(t_words) - m_l + 1):
                if t_words[k : k + m_l] == q_w:
                    if is_end:
                        raw_e = search_from + toks[k + m_l - 1][1]
                        return _expand_span_terminal_punct(full_text, search_from + toks[k][0], raw_e)[1]
                    return search_from + toks[k][0]
    else:
        sub_loose, sub_map = _build_cn_loose_with_map(full_text[search_from:])
        q_l = normalize_cn_loose(snip)
        if sub_loose and q_l:
            idx_l = sub_loose.find(q_l)
            if idx_l >= 0:
                if is_end:
                    raw_e = search_from + sub_map[idx_l + len(q_l) - 1] + 1
                    return _expand_span_terminal_punct(full_text, search_from + sub_map[idx_l], raw_e)[1]
                return search_from + sub_map[idx_l]
    return None


def _resolve_ai_anchors_to_spans(
    lib_text: str,
    anchor_pairs: Sequence[Tuple[str, str]],
    is_english: bool,
) -> Optional[List[Tuple[int, int]]]:
    """Convert AI `(start_snippet, end_snippet)` pairs into validated monotonic `(s, e)` spans in `lib_text`."""
    if not anchor_pairs:
        return None
    out: List[Tuple[int, int]] = []
    cursor = 0
    n = len(lib_text)
    for st_s, ed_s in anchor_pairs:
        s_pos = _find_anchor_snippet_pos(lib_text, st_s, is_end=False, search_from=cursor, is_english=is_english)
        if s_pos is None and cursor > 0:
            s_pos = _find_anchor_snippet_pos(lib_text, st_s, is_end=False, search_from=0, is_english=is_english)
        if s_pos is None:
            return None
        e_pos = _find_anchor_snippet_pos(lib_text, ed_s, is_end=True, search_from=s_pos, is_english=is_english)
        if e_pos is None or e_pos <= s_pos or e_pos > n:
            return None
        s_exp, e_exp = _expand_span_terminal_punct(lib_text, s_pos, e_pos)
        out.append((s_exp, e_exp))
        cursor = e_exp
    return _merge_intervals(out)


def verify_doc_spans_with_ai(
    all_unique_records: List[Dict],
    pool: "ApiKeyPool",
    model: str,
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict:
    """
    Audit & calibrate `(merged_zh_spans, merged_en_spans)` for every extracted library paragraph via Gemini AI:
      - Ensures 100% semantic correspondence between shaded Chinese and shaded English (even when the source document
        used an older English translation and the Master Library has revised wording + `you(s)`/`you(pl)` tags);
      - Ensures omitted `……` middle passages and unquoted parenthetical responses `(Yes.)` are NEVER shaded.
    """
    if not all_unique_records or not callable(call_gemini_json):
        return {"audited": 0, "adjusted": 0, "failed_batches": 0}

    sys_prompt = (
        "你是专业的中英文献校对与双语对齐核查专家。现在正在执行【讲道稿排查神话】的标色核对任务：\n"
        "每个条目包含：\n"
        "1. `lib_cn` 与 `lib_en`：从中英总库提取出的完整中文段落与完整英文段落（`lib_en` 带有 `you(s)`/`you(pl)` 等标记）；\n"
        "2. `doc_quotes`：文稿中实际引用的蓝色中英片段（注意：文稿中的英文可能是旧版译文，与总库新版英译措辞/语序存在改译差异）；\n"
        "3. `draft_spans`：本地算法初筛出的总库标色片段（`zh_shaded` 为拟标色的总库中文，`en_shaded` 为拟标色的总库英文）。\n\n"
        "请你逐条严格核对 `draft_spans` 是否 **100% 精准**：\n"
        "【核心核对准则】\n"
        "1. **中英标色范围语义严格一致**：`lib_en` 中标色的英文句子/分句必须与 `lib_cn` 中标色的中文句子/分句在语义上完全对应！\n"
        "   - 绝不能因为旧版译文首尾换词而漏标总库对应英文句子的开头或结尾（例如中文从句首开始引用，即使旧译 `In their practice...` 改译为 `What people pursue in their practice...`，英文也必须从 `What people pursue` 完整开始标色；旧译 `position?` 改译为 `attitude?`，英文结尾必须包含 `attitude?`）；\n"
        "   - 绝不能把未引用的前一句或后一句误吸进标色范围！\n"
        "2. **省略号跳过内容严禁标色**：若文稿引用了同一段的前后两处、中间未引用（用 `……` 省略），总库中被省略的中间句子在中英文里都绝不能标色，必须保持为分开的多段 `spans`。\n"
        "3. **括号答话同步规则**：总库中的括号答话如 `（是。）`、`（不是。）`、`（触及到人的利益了。）` / `(Yes.)` 等，若 `doc_quotes` 中包含了该括号答话，则总库中英文对应的括号答话也必须一并连续标色；仅当 `doc_quotes` 中省略未包含该答话时才保持不标色。\n"
        "4. **返回格式**：\n"
        "   - 若某条目的所有 `draft_spans` 中英文首尾边界已 100% 精准无误，设 `verdict = \"exact\"`，`spans` 返回空数组 `[]` 即可；\n"
        "   - 若有任何一处中文或英文首尾多标/漏标，设 `verdict = \"adjusted\"`，并在 `spans` 中按顺序列出该段所有应标色区间，每个区间必须**原封不动逐字复制** `lib_cn` 中的开头 8~18 个字 (`zh_start`) 与结尾 8~18 个字 (`zh_end`)，以及 `lib_en` 中的开头 5~10 个词 (`en_start`) 与结尾 5~10 个词含句末标点 (`en_end`，保留原文的 `you(s)`/`you(pl)`)。"
    )

    batch_size = 3
    batches: List[List[Tuple[int, Dict]]] = []
    indexed = list(enumerate(all_unique_records))
    for i in range(0, len(indexed), batch_size):
        batches.append(indexed[i : i + batch_size])

    total_batches = len(batches)
    completed_batches = 0
    done_lock = threading.Lock()
    adjusted_count = 0
    audited_count = 0
    failed_batches = 0

    def _run_batch(batch_items: List[Tuple[int, Dict]]):
        payload_items = []
        for pid, rec in batch_items:
            row = rec["row"]
            lib_cn = row["cn_text"]
            lib_en = row["en_text"]
            quotes_seen = []
            seen_q_set = set()
            for occ in rec["occurrences"]:
                zq = occ.get("matched_zh_quote") or occ["zh_quote"]
                eq = occ.get("en_quote") or ""
                if (zq, eq) not in seen_q_set:
                    seen_q_set.add((zq, eq))
                    quotes_seen.append({"zh": zq, "en": eq})
            draft_s = []
            max_sp = max(len(rec["merged_zh_spans"]), len(rec["merged_en_spans"]))
            for k in range(max_sp):
                zs_txt = lib_cn[rec["merged_zh_spans"][k][0] : rec["merged_zh_spans"][k][1]] if k < len(rec["merged_zh_spans"]) else ""
                es_txt = lib_en[rec["merged_en_spans"][k][0] : rec["merged_en_spans"][k][1]] if k < len(rec["merged_en_spans"]) else ""
                draft_s.append({"zh_shaded": zs_txt, "en_shaded": es_txt})
            payload_items.append({
                "para_id": pid,
                "article_title": row["article_title"],
                "lib_cn": lib_cn,
                "lib_en": lib_en,
                "doc_quotes": quotes_seen,
                "draft_spans": draft_s,
            })

        user_prompt = json.dumps({"paragraphs": payload_items}, ensure_ascii=False)
        resp = call_gemini_json(
            api_key=pool,
            model=model,
            system_instruction=sys_prompt,
            user_prompt=user_prompt,
            json_schema=_AI_SPAN_AUDIT_SCHEMA,
            api_mode=api_mode,
            max_retries=3,
            rotation_mode=rotation_mode,
            log_fn=log_fn,
        )
        return resp.get("items") or []

    workers = (
        compute_adaptive_ai_workers(len(pool), total_batches)
        if callable(compute_adaptive_ai_workers)
        else max(1, min(2 if len(pool) > 2 else 1, total_batches))
    )
    id_to_rec = {idx: rec for idx, rec in indexed}

    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = [(batch, ex.submit(_run_batch, batch)) for batch in batches]
        for batch, fut in futs:
            try:
                ai_items = fut.result()
                with done_lock:
                    completed_batches += 1
                    audited_count += len(batch)
                    if progress_fn:
                        pct = 62.0 + (completed_batches / max(1, total_batches)) * 22.0
                        progress_fn(pct, f"🤖 AI 正在逐段核对中英标色边界 ({completed_batches}/{total_batches} 批)...")

                for item in ai_items:
                    pid = item.get("para_id")
                    if pid not in id_to_rec:
                        continue
                    rec = id_to_rec[pid]
                    verdict = (item.get("verdict") or "").strip().lower()
                    sp_list = item.get("spans") or []
                    if verdict != "adjusted" or not sp_list:
                        continue

                    lib_cn = rec["row"]["cn_text"]
                    lib_en = rec["row"]["en_text"]
                    zh_pairs = [(x.get("zh_start", ""), x.get("zh_end", "")) for x in sp_list]
                    en_pairs = [(x.get("en_start", ""), x.get("en_end", "")) for x in sp_list]

                    new_zh = _resolve_ai_anchors_to_spans(lib_cn, zh_pairs, is_english=False)
                    new_en = _resolve_ai_anchors_to_spans(lib_en, en_pairs, is_english=True)

                    # Validate length sanity before applying AI calibration
                    old_zh_total = sum(b - a for a, b in rec["merged_zh_spans"])
                    if new_zh:
                        new_zh_total = sum(b - a for a, b in new_zh)
                        if old_zh_total > 0 and not (0.65 * old_zh_total <= new_zh_total <= 1.45 * old_zh_total + 25):
                            new_zh = None
                    eff_zh = new_zh if new_zh else rec["merged_zh_spans"]
                    eff_zh_total = max(1, sum(b - a for a, b in eff_zh))

                    if new_en:
                        new_en_total = sum(b - a for a, b in new_en)
                        # Typical English/Chinese char length ratio is ~3.5x–5.5x; guard against wild truncation
                        if not (1.4 * eff_zh_total <= new_en_total <= 9.5 * eff_zh_total + 60):
                            new_en = None

                    changed = False
                    if new_zh and new_zh != rec["merged_zh_spans"]:
                        rec["merged_zh_spans"] = new_zh
                        changed = True
                    if new_en and new_en != rec["merged_en_spans"]:
                        rec["merged_en_spans"] = new_en
                        changed = True
                    if changed:
                        adjusted_count += 1
                        if log_fn:
                            log_fn(f"  🤖 AI 校准标色边界：《{rec['row']['article_title']}》中英底纹已精准对齐")
            except Exception as ex_b:
                failed_batches += 1
                if log_fn:
                    err_s = format_friendly_api_error(ex_b, total_keys=len(pool)) if callable(format_friendly_api_error) else str(ex_b)
                    log_fn(f"  ⚠️ AI 批次核对受限，该批保持高精度本地对齐结果（{err_s}）")

    return {
        "audited": audited_count,
        "adjusted": adjusted_count,
        "failed_batches": failed_batches,
    }


def rescue_unmatched_quote_with_ai(
    zh_quote: str,
    en_quote: str,
    citation_hint: str,
    lib_idx: BilingualLibraryIndex,
    pool: "ApiKeyPool",
    model: str,
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
) -> Optional[Dict]:
    """Use Gemini AI to check if a heavily-revised quote matches one of the top candidate paragraphs in `lib_idx`."""
    if not callable(call_gemini_json):
        return None
    cands = lib_idx.retrieve_candidates(zh_quote, citation_hint=citation_hint, top_k=5)
    if not cands:
        return None

    sys_p = (
        "你是专业文献引文查证专家。请判断文稿中的这段蓝色引文是否出自候选的中英总库段落之一（注意：新版总库可能对旧版引文做过较大字词修订），"
        "还是属于外部经典章句引用（含卷章节号类经典文献）或总库未收录内容。\n"
        "- 若确认出自某个候选段落，设 `matched_candidate_id` 为其编号（0~4）、`is_classic_quote=false`，并逐字原样复制该候选段 `cn_text` 中对应句子开头 8~16 字 (`zh_start`) 与结尾 8~16 字 (`zh_end`)，以及 `en_text` 中对应句子开头 5~10 词 (`en_start`) 与结尾 5~10 词 (`en_end`)；\n"
        "- 若均不匹配，设 `matched_candidate_id=-1`，四个锚点填空字符串 `\"\"`，并根据内容判断是否为外部经典章句引用 (`is_classic_quote`)。"
    )
    user_p = json.dumps(
        {
            "quote_zh": zh_quote,
            "quote_en": en_quote,
            "citation_hint": citation_hint,
            "candidates": [
                {
                    "id": idx_c,
                    "title": c["article_title"],
                    "cn_text": c["cn_text"][:2600],
                    "en_text": c["en_text"][:4500],
                }
                for idx_c, c in enumerate(cands)
            ],
        },
        ensure_ascii=False,
    )
    try:
        res = call_gemini_json(
            api_key=pool,
            model=model,
            system_instruction=sys_p,
            user_prompt=user_p,
            json_schema=_AI_RESCUE_SCHEMA,
            api_mode=api_mode,
            max_retries=2,
            rotation_mode=rotation_mode,
        )
        cid = int(res.get("matched_candidate_id", -1))
        if bool(res.get("is_classic_quote", False)):
            return {"is_classic_quote": True}
        if 0 <= cid < len(cands):
            chosen = cands[cid]
            ai_zh = _resolve_ai_anchors_to_spans(chosen["cn_text"], [(res.get("zh_start", ""), res.get("zh_end", ""))], is_english=False)
            ai_en = _resolve_ai_anchors_to_spans(chosen["en_text"], [(res.get("en_start", ""), res.get("en_end", ""))], is_english=True)
            if ai_zh:
                z_exp = ai_zh[0]
                e_exp = ai_en[0] if ai_en else locate_en_used_span(
                    chosen["en_text"],
                    en_quote,
                    z_exp,
                    len(chosen["cn_text"]),
                    lib_cn=chosen["cn_text"],
                )
                return {
                    "row": chosen,
                    "zh_span": z_exp,
                    "en_span": e_exp,
                    "matched_en_quote": en_quote,
                    "matched_zh_quote": zh_quote,
                    "matched_loose_span_len": len(normalize_cn_loose(zh_quote)),
                    "cn_sim": 0.90,
                    "score": 1.0,
                }
            # Fallback window alignment inside `chosen`
            q_loose = normalize_cn_loose(zh_quote)
            c_loose = chosen["cn_loose"]
            l_map = chosen["loose_to_raw"]
            sm = difflib.SequenceMatcher(None, q_loose, c_loose, autojunk=False)
            blocks = _prune_outlier_edge_blocks([b for b in sm.get_matching_blocks() if b.size >= 2], max_small_size=2)
            if blocks:
                matched = sum(b.size for b in blocks)
                if matched / max(1, len(q_loose)) >= 0.38:
                    z_raw = (l_map[blocks[0].b], l_map[blocks[-1].b + blocks[-1].size - 1] + 1)
                    z_exp = _expand_span_terminal_punct(chosen["cn_text"], z_raw[0], z_raw[1])
                    e_exp = locate_en_used_span(
                        chosen["en_text"],
                        en_quote,
                        z_exp,
                        len(chosen["cn_text"]),
                        lib_cn=chosen["cn_text"],
                    )
                    return {
                        "row": chosen,
                        "zh_span": z_exp,
                        "en_span": e_exp,
                        "matched_en_quote": en_quote,
                        "matched_zh_quote": zh_quote,
                        "matched_loose_span_len": len(q_loose),
                        "cn_sim": matched / max(1, len(q_loose)),
                        "score": 1.0,
                    }
    except Exception:
        return None
    return None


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

_OFFICE_2024_DARK_TEAL_THEME_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office 主题">'
    '<a:themeElements>'
    '<a:clrScheme name="Office">'
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
    '<a:dk2><a:srgbClr val="0E2841"/></a:dk2>'
    '<a:lt2><a:srgbClr val="E8E8E8"/></a:lt2>'
    '<a:accent1><a:srgbClr val="156082"/></a:accent1>'
    '<a:accent2><a:srgbClr val="E97132"/></a:accent2>'
    '<a:accent3><a:srgbClr val="196B24"/></a:accent3>'
    '<a:accent4><a:srgbClr val="0F9ED5"/></a:accent4>'
    '<a:accent5><a:srgbClr val="A02B93"/></a:accent5>'
    '<a:accent6><a:srgbClr val="4EA72E"/></a:accent6>'
    '<a:hlink><a:srgbClr val="467886"/></a:hlink>'
    '<a:folHlink><a:srgbClr val="96607D"/></a:folHlink>'
    '</a:clrScheme>'
    '<a:fontScheme name="Office">'
    '<a:majorFont><a:latin typeface="Aptos Display"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="等线 Light"/></a:majorFont>'
    '<a:minorFont><a:latin typeface="Aptos"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="等线"/></a:minorFont>'
    '</a:fontScheme>'
    '<a:fmtScheme name="Office">'
    '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
    '<a:lnStyleLst>'
    '<a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>'
    '<a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>'
    '<a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>'
    '</a:lnStyleLst>'
    '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
    '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
    '</a:fmtScheme>'
    '</a:themeElements>'
    '<a:objectDefaults/><a:extraClrSchemeLst/>'
    '</a:theme>'
).encode("utf-8")


def _write_standard_word_package(out_path: Path, doc_root: ET.Element) -> Path:
    """Write a 100% OPC-valid Word 2016+/2024 `.docx` package (passes python-docx, .NET OPC & 网传)."""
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
        '<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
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
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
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
        "<dc:creator>Workbench</dc:creator>"
        "<cp:lastModifiedBy>Workbench</cp:lastModifiedBy>"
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

    target_p = out_path
    for attempt in range(1, 20):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", ct_xml)
                zf.writestr("_rels/.rels", root_rels_xml)
                zf.writestr("word/document.xml", doc_bytes)
                zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
                zf.writestr("word/styles.xml", styles_xml)
                zf.writestr("word/settings.xml", settings_xml)
                zf.writestr("word/webSettings.xml", web_settings_xml)
                zf.writestr("word/fontTable.xml", ft_bytes)
                zf.writestr("word/theme/theme1.xml", _OFFICE_2024_DARK_TEAL_THEME_XML)
                zf.writestr("docProps/core.xml", core_xml)
                zf.writestr("docProps/app.xml", app_xml)
            return target_p
        except PermissionError:
            target_p = out_path.with_name(f"{out_path.stem}_新{attempt if attempt > 1 else ''}{out_path.suffix}")
    raise PermissionError(f"无法写入文档（目标文件可能正在 Word 中打开）：{out_path}")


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


DOC_TITLE_PARA_MARKER = "SermonDocTitle"


def _compose_doc_titles_line(doc_titles: Sequence[str]) -> str:
    """Single title -> verbatim; multiple (merged output) -> `《A》、《B》` (order-preserving, de-duplicated)."""
    uniq: List[str] = []
    for t in doc_titles or ():
        s = str(t or "").strip()
        if s and s not in uniq:
            uniq.append(s)
    if not uniq:
        return ""
    if len(uniq) == 1:
        return uniq[0]
    return "、".join(f"《{s.strip('《》')}》" for s in uniq)


def _make_doc_title_paragraph(title_text: str) -> ET.Element:
    """
    Sermon / script title as the VERY FIRST body paragraph: one standalone, bold, centered line
    (宋体/Georgia 16pt, black). Tagged with a zero-length bookmark `SermonDocTitle` so downstream
    零散改点 (`pipeline.py`) can recognise & carry it into 发译者版 / 完整留底版 / 无改点版.
    """
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(pPr, f"{W}keepNext")
    ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
    ET.SubElement(
        pPr,
        f"{W}spacing",
        {f"{W}before": "0", f"{W}after": "160", f"{W}line": "440", f"{W}lineRule": "exact"},
    )
    ET.SubElement(pPr, f"{W}jc", {f"{W}val": "center"})
    ET.SubElement(pPr, f"{W}outlineLvl", {f"{W}val": "0"})
    ET.SubElement(p, f"{W}bookmarkStart", {f"{W}id": "9001", f"{W}name": DOC_TITLE_PARA_MARKER})
    ET.SubElement(p, f"{W}bookmarkEnd", {f"{W}id": "9001"})
    r = ET.SubElement(p, f"{W}r")
    rPr = ET.SubElement(r, f"{W}rPr")
    ET.SubElement(
        rPr,
        f"{W}rFonts",
        {f"{W}ascii": "Georgia", f"{W}hAnsi": "Georgia", f"{W}eastAsia": "宋体", f"{W}cs": "Georgia"},
    )
    ET.SubElement(rPr, f"{W}b")
    ET.SubElement(rPr, f"{W}bCs")
    ET.SubElement(rPr, f"{W}color", {f"{W}val": "000000"})
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "32"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "32"})
    t = ET.SubElement(r, f"{W}t")
    if title_text != title_text.strip():
        t.attrib[XML_SPACE] = "preserve"
    t.text = title_text
    return p


def _prepend_doc_title(body: ET.Element, doc_titles: Sequence[str]) -> str:
    """Insert the bold doc-title line as body paragraph 0 (no-op when no title). Returns the line text."""
    line = _compose_doc_titles_line(doc_titles)
    if line:
        body.insert(0, _make_doc_title_paragraph(line))
    return line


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
            # Also add themeFill="accent1" themeFillTint="33" onto <w:shd> ("底纹：深青，个性色 1，淡色 80%")
            for shd_el in tc.findall(f".//{W}rPr/{W}shd"):
                if (shd_el.attrib.get(f"{W}fill") or "").upper() == USED_SHD_HEX:
                    shd_el.attrib[f"{W}themeFill"] = USED_SHD_THEME_FILL
                    shd_el.attrib[f"{W}themeFillTint"] = USED_SHD_THEME_TINT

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


def _append_portrait_sectpr(body: ET.Element) -> None:
    sectPr = ET.SubElement(body, f"{W}sectPr")
    ET.SubElement(sectPr, f"{W}pgSz", {f"{W}w": "11906", f"{W}h": "16838"})
    ET.SubElement(
        sectPr,
        f"{W}pgMar",
        {
            f"{W}top": "1440",
            f"{W}right": "1440",
            f"{W}bottom": "1440",
            f"{W}left": "1440",
            f"{W}header": "850",
            f"{W}footer": "992",
            f"{W}gutter": "0",
        },
    )


def render_chinese_blue_text_docx(
    doc_blue_records: Sequence[Dict],
    out_path: Path,
) -> Path:
    """
    Render standalone Chinese Blue-Text compilation `.docx` organized document by document:
      - Heading per document (`doc_title`);
      - Clean Chinese blue body content (`#0000FF`, 宋体 12pt) with NO author byline,
        NO speaker introducers, NO outer quotes `“”`, and NO citation attributions.
    """
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")

    blue_rPr = ET.Element(f"{W}rPr")
    ET.SubElement(
        blue_rPr,
        f"{W}rFonts",
        {f"{W}ascii": "宋体", f"{W}hAnsi": "宋体", f"{W}eastAsia": "宋体", f"{W}cs": "宋体"},
    )
    ET.SubElement(blue_rPr, f"{W}color", {f"{W}val": "0000FF"})
    ET.SubElement(blue_rPr, f"{W}sz", {f"{W}val": "24"})
    ET.SubElement(blue_rPr, f"{W}szCs", {f"{W}val": "24"})

    top_line = _prepend_doc_title(body, [r.get("doc_title") or "" for r in doc_blue_records])
    single_titled = bool(top_line) and len(doc_blue_records) == 1

    rendered_any = False
    for idx_s, s_rec in enumerate(doc_blue_records):
        s_title = (s_rec.get("doc_title") or "").strip() or "未命名讲道稿"
        items = [x.strip() for x in (s_rec.get("zh_blue_items") or ()) if x and x.strip()]
        if not single_titled:
            # Single-document output already opens with the bold title line -> no duplicate heading
            body.append(_make_article_heading_paragraph(s_title, space_before=40 if idx_s == 0 else 240))
        rendered_any = True
        if not items:
            p_empty = ET.Element(f"{W}p")
            pPr_e = ET.SubElement(p_empty, f"{W}pPr")
            ET.SubElement(pPr_e, f"{W}spacing", {f"{W}before": "0", f"{W}after": "60", f"{W}line": "400", f"{W}lineRule": "exact"})
            ET.SubElement(pPr_e, f"{W}ind", {f"{W}firstLine": "480"})
            p_empty.append(docx_xml_utils.make_run("（本篇未检出中文蓝色正文内容）"))
            body.append(p_empty)
            continue

        for item_txt in items:
            for line_txt in item_txt.split("\n"):
                ln = line_txt.strip()
                if not ln:
                    continue
                p = ET.Element(f"{W}p")
                pPr = ET.SubElement(p, f"{W}pPr")
                ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
                ET.SubElement(
                    pPr,
                    f"{W}spacing",
                    {f"{W}before": "0", f"{W}after": "60", f"{W}line": "400", f"{W}lineRule": "exact"},
                )
                ET.SubElement(pPr, f"{W}ind", {f"{W}firstLine": "480"})
                ET.SubElement(pPr, f"{W}jc", {f"{W}val": "both"})
                p.append(docx_xml_utils.make_run(ln, base_rPr=blue_rPr))
                body.append(p)

    if not rendered_any:
        body.append(_make_article_heading_paragraph("未在所选讲道稿中检出中文蓝色文字", space_before=60))

    body.append(ET.Element(f"{W}p"))
    _append_portrait_sectpr(body)
    return _write_standard_word_package(out_path, doc_root)


def render_extracted_quotes_docx(
    para_records: Sequence[Dict],
    out_path: Path,
    doc_titles: Sequence[str] = (),
) -> Path:
    """
    Render extracted `[中文 | 英文]` library paragraphs in strict citation order
    (coalescing only consecutively adjacent paragraphs from the same `article_title` under one heading,
    while paragraphs merged from the same library paragraph stay at their first-cited position),
    with used portions shaded in Dark Teal Accent 1 Lighter 80% (`#C1E4F5`).
    """
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    if not doc_titles:
        doc_titles = [str(r.get("first_doc_title") or "") for r in para_records]
    _prepend_doc_title(body, doc_titles)

    # Preserve strict chronological citation order (`first_seq`), grouping ONLY consecutive items sharing `article_title`
    ordered_records = sorted(
        enumerate(para_records),
        key=lambda pair: (pair[1].get("first_seq", pair[0]), pair[0]),
    )
    grouped: List[Tuple[str, List[Dict]]] = []
    for _, rec in ordered_records:
        art_t = rec["row"]["article_title"]
        if grouped and grouped[-1][0] == art_t:
            grouped[-1][1].append(rec)
        else:
            grouped.append((art_t, [rec]))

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
        body.append(_make_article_heading_paragraph("未在所选讲道稿中检出可匹配总库的蓝色神话段落", space_before=60))

    body.append(ET.Element(f"{W}p"))
    _append_landscape_sectpr(body)
    return _write_standard_word_package(out_path, doc_root)


def render_doc_dedup_report_docx(
    report_path: Path,
    doc_summaries: Sequence[Dict],
    total_quotes_found: int,
    unique_paras_extracted: int,
    cross_duplicate_records: Sequence[Dict],
    intra_merged_records: Sequence[Dict] = (),
    unmatched_quotes: Sequence[Dict] = (),
    classic_quotes: Sequence[Dict] = (),
    unmatched_titles: Sequence[str] = (),
    ai_audit_note: str = "",
    doc_titles: Sequence[str] = (),
) -> Path:
    """
    Render a clean Word `.docx` cross-document duplicate-citation report:
      - Intra-document repeats within the same document are NEVER reported (silently merged in extraction);
      - Only paragraphs shared by >= 2 distinct documents are reported, and each document is listed ONCE per paragraph.
    """
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    _prepend_doc_title(body, doc_titles or [str(s.get("doc_title") or "") for s in doc_summaries])

    body.append(_make_article_heading_paragraph("讲道稿排查神话 · 跨篇重复引用与排查报告", space_before=40))

    summary_lines = (
        f"排查讲道稿篇数：{len(doc_summaries)} 篇  ｜  "
        f"识别神话引用：{total_quotes_found} 处  ｜  "
        f"去重摘取总库唯一段落：{unique_paras_extracted} 段  ｜  "
        f"不同篇目重复引用段落：{len(cross_duplicate_records)} 段"
    )
    if ai_audit_note:
        summary_lines += f"\n核对模式：{ai_audit_note}"

    p_sum = ET.Element(f"{W}p")
    pPr_s = ET.SubElement(p_sum, f"{W}pPr")
    ET.SubElement(pPr_s, f"{W}spacing", {f"{W}before": "0", f"{W}after": "100", f"{W}line": "360", f"{W}lineRule": "exact"})
    p_sum.append(docx_xml_utils.make_run(summary_lines))
    body.append(p_sum)

    if unmatched_titles:
        body.append(_make_article_heading_paragraph(f"未在指定文件夹找到的讲道稿篇目（共 {len(unmatched_titles)} 篇）", space_before=120))
        for ut in unmatched_titles:
            pu = ET.Element(f"{W}p")
            pu.append(docx_xml_utils.make_run(f"• {ut}"))
            body.append(pu)

    def _append_cross_dup_table(records: Sequence[Dict]):
        col_w = (900, 2800, 5100, 5770)  # Total = 14570 dxa
        tbl = _make_bordered_table(col_w)
        hdr_tr = ET.SubElement(tbl, f"{W}tr")
        for w_c, h_txt in zip(
            col_w,
            ("序号", "总库来源篇目名", "涉及讲道稿篇名及各自引用内容（每篇仅列一次）", "总库完整段落（深青淡色80%底纹为合并标色范围）"),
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

        for idx, rec in enumerate(records, start=1):
            row = rec["row"]
            occs = rec["occurrences"]
            # Group occurrences by `doc_idx` so each document is reported AT MOST ONCE per paragraph
            per_doc_map: Dict[int, Dict] = {}
            per_doc_order: List[int] = []
            for occ in occs:
                s_id = occ["doc_idx"]
                if s_id not in per_doc_map:
                    per_doc_order.append(s_id)
                    per_doc_map[s_id] = {
                        "doc_title": occ["doc_title"],
                        "spans": [],
                        "quotes": [],
                    }
                per_doc_map[s_id]["spans"].append(occ["zh_span"])
                q_raw = (occ.get("matched_zh_quote") or occ["zh_quote"] or "").strip()
                if q_raw and q_raw not in per_doc_map[s_id]["quotes"]:
                    per_doc_map[s_id]["quotes"].append(q_raw)

            per_doc_merged_spans = {
                tuple(_merge_intervals(per_doc_map[s_id]["spans"]))
                for s_id in per_doc_order
            }
            dup_kind = "【跨篇同段不同句合并】" if len(per_doc_merged_spans) > 1 else "【跨篇相同内容重复引用】"
            occ_lines = [dup_kind]
            for o_i, s_id in enumerate(per_doc_order, start=1):
                entry = per_doc_map[s_id]
                joined_q = " …… ".join(entry["quotes"])
                if len(joined_q) > 110:
                    joined_q = joined_q[:108] + "……"
                occ_lines.append(f"{o_i}. 讲道稿《{entry['doc_title']}》：\n   “{joined_q}”")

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

    # Section 1: Multi-document cross-article duplicates ONLY (single-document internal repeats are NOT reported)
    sec1_title = (
        f"一、不同篇目跨篇重复引用明细（共 {len(cross_duplicate_records)} 段，已自动去重并合并标色）"
        if cross_duplicate_records
        else f"一、不同篇目跨篇重复引用明细（本次排查的 {len(doc_summaries)} 篇讲道稿之间无跨篇重复引用的神话段落）"
    )
    body.append(_make_article_heading_paragraph(sec1_title, space_before=140))
    if cross_duplicate_records:
        _append_cross_dup_table(cross_duplicate_records)

    # Section 2: Genuine unmatched quotes vs recognized external classic quotes
    if unmatched_quotes:
        body.append(
            _make_article_heading_paragraph(
                f"附一：未在当前中英总库匹配到的神话片段（共 {len(unmatched_quotes)} 处，请核查总库是否缺少对应分篇）",
                space_before=180,
            )
        )
        u_col_w = (900, 3200, 5235, 5235)
        u_tbl = _make_bordered_table(u_col_w)
        u_hdr = ET.SubElement(u_tbl, f"{W}tr")
        for w_c, h_txt in zip(u_col_w, ("序号", "讲道稿篇名与标注出处", "讲道稿蓝色中文内容", "讲道稿蓝色英文内容")):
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
            utr.append(_make_shaded_cell(u_col_w[1], f"{uq['doc_title']}{cit_s}", [], first_line_indent=0, font_sz_half_pt="21"))
            utr.append(_make_shaded_cell(u_col_w[2], uq["zh_quote"], [], first_line_indent=0, font_sz_half_pt="21"))
            utr.append(_make_shaded_cell(u_col_w[3], uq.get("en_quote") or "", [], is_english=True, first_line_indent=0, font_sz_half_pt="21"))
        body.append(u_tbl)

    if classic_quotes:
        sec_b_prefix = "附二" if unmatched_quotes else "附"
        body.append(
            _make_article_heading_paragraph(
                f"{sec_b_prefix}：识别到的圣经经文引文（共 {len(classic_quotes)} 处，非当前总库段落，不纳入摘取）",
                space_before=160,
            )
        )
        b_col_w = (900, 3200, 5235, 5235)
        b_tbl = _make_bordered_table(b_col_w)
        b_hdr = ET.SubElement(b_tbl, f"{W}tr")
        for w_c, h_txt in zip(b_col_w, ("序号", "讲道稿篇名与经文出处", "蓝色中文引文", "蓝色英文引文")):
            b_hdr.append(
                _make_shaded_cell(
                    width_dxa=w_c,
                    full_text=h_txt,
                    used_spans=[],
                    first_line_indent=0,
                    font_sz_half_pt="22",
                    bold=True,
                    header_fill="E0F2FE",
                )
            )
        for b_i, bq in enumerate(classic_quotes, start=1):
            btr = ET.SubElement(b_tbl, f"{W}tr")
            btr.append(_make_shaded_cell(b_col_w[0], str(b_i), [], first_line_indent=0, font_sz_half_pt="21"))
            bref = f"\n（引文出处：{bq['classic_ref']}）" if bq.get("classic_ref") else "\n（圣经经文）"
            btr.append(_make_shaded_cell(b_col_w[1], f"{bq['doc_title']}{bref}", [], first_line_indent=0, font_sz_half_pt="21"))
            btr.append(_make_shaded_cell(b_col_w[2], bq["zh_quote"], [], first_line_indent=0, font_sz_half_pt="21"))
            btr.append(_make_shaded_cell(b_col_w[3], bq.get("en_quote") or "", [], is_english=True, first_line_indent=0, font_sz_half_pt="21"))
        body.append(b_tbl)

    body.append(ET.Element(f"{W}p"))
    _append_landscape_sectpr(body)
    return _write_standard_word_package(report_path, doc_root)


# ---------------------------------------------------------------------------
# 5. End-to-End Document Quotes Pipeline Entry Point
# ---------------------------------------------------------------------------

def run_doc_quotes_pipeline(
    bilingual_lib_dir: Union[str, Path],
    output_dir: Union[str, Path],
    titles_list: Sequence[str] = (),
    doc_search_dir: Union[str, Path] = "",
    direct_doc_paths: Sequence[Union[str, Path]] = (),
    output_mode: str = "merged",  # 'merged' | 'per_doc' | 'both'
    date_str: str = "",
    api_key: Union[str, List[str], "ApiKeyPool"] = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    enable_ai: bool = True,
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict:
    """
    Execute the complete 讲道稿排查神话 pipeline:
      - Resolves input `.docx` files via title search and/or direct paths;
      - Indexes the 2-column `[中文 | 英文]` master library;
      - Extracts ALL Blue text (regardless of bold), strips speaker introducers & citation attributions, skips author byline;
      - Exports standalone Chinese Blue-Text `.docx` (merged or per-document matching `output_mode`);
      - Matches full library paragraphs & calibrates Chinese + English `#C1E4F5` (深青，个性色1，淡色80%) bounds via Gemini AI;
      - Outputs grouped by `篇目名` and writes the Word Cross-Document Duplicate Report (skipping intra-document repeats).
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

    pool = None
    if enable_ai and api_key and ApiKeyPool is not None:
        try:
            pool = api_key if isinstance(api_key, ApiKeyPool) else get_shared_key_pool(api_key, rotation_mode=rotation_mode)
        except Exception:
            pool = None

    _prog(3.0, "正在定位待排查的讲道稿文档...")
    disc = resolve_doc_input_files(
        titles_list=titles_list,
        doc_search_dir=doc_search_dir,
        direct_paths=direct_doc_paths,
        log_fn=log_fn,
    )
    doc_files: List[Path] = disc["resolved_files"]
    unmatched_titles: List[str] = disc["unmatched_titles"]
    if not doc_files:
        if unmatched_titles:
            raise FileNotFoundError(
                f"未能在指定文件夹中找到任何匹配的讲道稿文档（未找到篇目：{', '.join(unmatched_titles[:5])}）。"
            )
        raise ValueError("未找到任何待排查的讲道稿 .docx 文档，请先输入篇目名单并指定文件夹，或直接拖入讲道稿文档。")

    _prog(10.0, "正在加载中英总库检索索引...")
    lib_idx = load_bilingual_library_index(bilingual_lib_dir, log_fn=log_fn)
    if not lib_idx.rows:
        raise ValueError(f"在中英总库目录中未解析到有效的两列中英段落：{bilingual_lib_dir}")

    para_registry: Dict[str, Dict] = {}
    unmatched_quotes: List[Dict] = []
    classic_quotes: List[Dict] = []
    doc_summaries: List[Dict] = []
    doc_blue_records: List[Dict] = []
    total_quotes_found = 0

    def _register_hit(hit_obj: Dict, s_idx: int, s_title: str, s_fname: str, orig_zh_q: str, first_owned_keys: List[str]):
        lib_row = hit_obj["row"]
        pkey = lib_row["para_key"]
        occ_entry = {
            "doc_idx": s_idx,
            "doc_title": s_title,
            "doc_file": s_fname,
            "zh_quote": orig_zh_q,
            "matched_zh_quote": hit_obj.get("matched_zh_quote") or orig_zh_q,
            "en_quote": hit_obj["matched_en_quote"],
            "zh_span": hit_obj["zh_span"],
            "en_span": hit_obj["en_span"],
        }
        if pkey not in para_registry:
            para_registry[pkey] = {
                "para_key": pkey,
                "row": lib_row,
                "first_seq": len(para_registry),
                "first_doc_idx": s_idx,
                "first_doc_title": s_title,
                "occurrences": [occ_entry],
            }
            first_owned_keys.append(pkey)
            _log(f"  ✅ 匹配总库《{lib_row['article_title']}》段落（首次摘取）")
        else:
            existing_doc_ids = {o["doc_idx"] for o in para_registry[pkey]["occurrences"]}
            para_registry[pkey]["occurrences"].append(occ_entry)
            prev_owner = para_registry[pkey]["first_doc_title"]
            if s_idx not in existing_doc_ids:
                _log(f"  🔁 检出跨篇重复段落《{lib_row['article_title']}》（已与《{prev_owner}》合并标色，不重复摘取）")
            else:
                _log(f"  🔗 同篇内同段合并标色：《{lib_row['article_title']}》")

    total_docs = len(doc_files)
    for s_idx, s_path in enumerate(doc_files):
        pct = 15.0 + (s_idx / max(1, total_docs)) * 45.0
        _prog(pct, f"[{s_idx + 1}/{total_docs}] 正在排查讲道稿：{s_path.name}...")
        _log(f"\n📄 === [{s_idx + 1}/{total_docs}] 排查讲道稿：{s_path.name} ===")

        ext = extract_doc_quotes(s_path)
        s_title = ext["doc_title"]
        q_list = ext["quotes"]

        # Reassemble adjacent cross-row split quotes (`ends_at_end` -> `starts_at_zero`) when they belong to 1 paragraph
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
                comb_hits = match_quote_with_ellipsis_support(
                    comb_zh,
                    comb_en,
                    nxt_q["citation_hint"] or cur_q["citation_hint"],
                    lib_idx,
                )
                if len(comb_hits) == 1 and comb_hits[0]["cn_sim"] >= 0.90:
                    merged_q_list.append({
                        **cur_q,
                        "zh_quote": comb_zh,
                        "en_quote": comb_en,
                        "citation_hint": nxt_q["citation_hint"] or cur_q["citation_hint"],
                        "classic_ref": nxt_q.get("classic_ref") or cur_q.get("classic_ref", ""),
                        "is_short_unattributed": False,
                        "pre_matched_list": comb_hits,
                    })
                    qi += 2
                    continue
            merged_q_list.append(cur_q)
            qi += 1

        clean_zh_blue_items = [q["zh_quote"] for q in merged_q_list if q["zh_quote"].strip()]
        doc_blue_records.append({
            "doc_idx": s_idx,
            "doc_title": s_title,
            "doc_file": s_path.name,
            "zh_blue_items": clean_zh_blue_items,
        })

        matched_in_doc = 0
        first_owned_keys: List[str] = []

        for q_item in merged_q_list:
            # Explicit classic chapter:verse citation
            if q_item.get("classic_ref"):
                classic_quotes.append({
                    "doc_idx": s_idx,
                    "doc_title": s_title,
                    "doc_file": s_path.name,
                    "zh_quote": q_item["zh_quote"],
                    "en_quote": q_item["en_quote"],
                    "classic_ref": q_item["classic_ref"],
                })
                _log(f"  📖 识别为圣经经文（{q_item['classic_ref']}），自动跳过总库摘取")
                continue

            # Short unbolded unattributed proverbs belong in the Chinese Blue-Text
            # compilation, NOT as Master Library pulls or false unmatched warnings
            if q_item.get("is_short_unattributed"):
                continue

            hits = q_item.get("pre_matched_list") or match_quote_with_ellipsis_support(
                q_item["zh_quote"],
                q_item["en_quote"],
                q_item["citation_hint"],
                lib_idx,
                all_row_en_quotes=q_item.get("all_row_en_quotes") or (),
            )

            # AI rescue if local matching returned empty and API Key is active
            if not hits and pool is not None:
                ai_resc = rescue_unmatched_quote_with_ai(
                    q_item["zh_quote"],
                    q_item["en_quote"],
                    q_item["citation_hint"],
                    lib_idx,
                    pool=pool,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=rotation_mode,
                )
                if ai_resc is not None:
                    if ai_resc.get("is_classic_quote"):
                        classic_quotes.append({
                            "doc_idx": s_idx,
                            "doc_title": s_title,
                            "doc_file": s_path.name,
                            "zh_quote": q_item["zh_quote"],
                            "en_quote": q_item["en_quote"],
                            "classic_ref": "AI 识别圣经经文",
                        })
                        _log(f"  📖 AI 核实为圣经经文，自动跳过总库摘取：“{q_item['zh_quote'][:35]}……”")
                        continue
                    hits = [ai_resc]

            total_quotes_found += 1
            if not hits:
                unmatched_quotes.append({
                    "doc_idx": s_idx,
                    "doc_title": s_title,
                    "doc_file": s_path.name,
                    "zh_quote": q_item["zh_quote"],
                    "en_quote": q_item["en_quote"],
                    "citation_hint": q_item["citation_hint"],
                })
                _log(f"  ⚠️ 未在总库匹配到蓝色片段：“{q_item['zh_quote'][:45]}……”")
                continue

            matched_in_doc += 1
            for h_sub in hits:
                _register_hit(h_sub, s_idx, s_title, s_path.name, q_item["zh_quote"], first_owned_keys)

        doc_summaries.append({
            "doc_idx": s_idx,
            "doc_title": s_title,
            "doc_file": s_path.name,
            "quotes_count": len(merged_q_list),
            "blue_items_count": len(clean_zh_blue_items),
            "matched_count": matched_in_doc,
            "first_owned_keys": first_owned_keys,
        })

    # Compute union of used spans (`merged_zh_spans` & `merged_en_spans`) per unique library paragraph
    all_unique_records: List[Dict] = []
    cross_duplicate_records: List[Dict] = []
    intra_merged_records: List[Dict] = []

    for pkey, rec in para_registry.items():
        rec["merged_zh_spans"] = _merge_intervals([o["zh_span"] for o in rec["occurrences"]])
        rec["merged_en_spans"] = _merge_intervals([o["en_span"] for o in rec["occurrences"]])
        all_unique_records.append(rec)
        distinct_docs = {o["doc_idx"] for o in rec["occurrences"]}
        if len(distinct_docs) >= 2:
            cross_duplicate_records.append(rec)
        elif len(rec["occurrences"]) >= 2:
            intra_merged_records.append(rec)

    # Keep strict chronological order of first citation in the document(s); only same-paragraph citations are merged
    all_unique_records.sort(key=lambda r: r.get("first_seq", 0))
    cross_duplicate_records.sort(key=lambda r: r.get("first_seq", 0))
    intra_merged_records.sort(key=lambda r: r.get("first_seq", 0))

    # Phase 2: Gemini AI 逐段核对中英标色边界
    used_local_fallback = False
    ai_adjusted_count = 0
    ai_audit_note = "高精度本地中英句界对齐模式（未配置 API Key 或已关闭 AI 开关）"
    if pool is not None and all_unique_records:
        _prog(62.0, f"🤖 正在使用 AI ({model}) 逐段核对 {len(all_unique_records)} 段中英标色边界...")
        _log(f"\n🤖 启动 AI 双语标色核对（模型：{model}，共 {len(all_unique_records)} 段）...")
        ai_stats = verify_doc_spans_with_ai(
            all_unique_records=all_unique_records,
            pool=pool,
            model=model,
            api_mode=api_mode,
            rotation_mode=rotation_mode,
            log_fn=log_fn,
            progress_fn=progress_fn,
        )
        ai_adjusted_count = ai_stats["adjusted"]
        if ai_stats["audited"] > 0:
            ai_audit_note = f"AI 双语核对已完成（模型：{model}，逐段核实 {ai_stats['audited']} 段，微调校准 {ai_adjusted_count} 段）"
            _log(f"✅ {ai_audit_note}")
        else:
            used_local_fallback = True
            ai_audit_note = "AI 接口暂时受限，已自动使用高精度本地中英句界对齐结果"

    saved_files: List[str] = []
    blue_text_files: List[str] = []
    mode_norm = (output_mode or "merged").strip().lower()

    _prog(84.0, "正在生成中文蓝色文字整理文档...")
    if mode_norm in ("merged", "both"):
        if len(doc_blue_records) == 1:
            s_lbl = docx_xml_utils.sanitize_filename_part(doc_blue_records[0]["doc_title"], fallback="讲道稿", max_len=80)
            blue_merged_name = f"中文蓝色文字_{s_lbl}_{eff_date}.docx"
        else:
            blue_merged_name = f"讲道稿中文蓝色文字汇总_共{len(doc_blue_records)}篇_{eff_date}.docx"
        blue_merged_path = docx_xml_utils.safe_join_output_file(out_d, blue_merged_name)
        blue_merged_path = render_chinese_blue_text_docx(doc_blue_records, blue_merged_path)
        blue_text_files.append(str(blue_merged_path))
        saved_files.append(str(blue_merged_path))
        total_blue_cnt = sum(len(r["zh_blue_items"]) for r in doc_blue_records)
        _log(f"\n🟦 已生成中文蓝色文字整理文档：{blue_merged_path.name}（共提取 {total_blue_cnt} 段中文蓝字）")

    if mode_norm in ("per_doc", "both"):
        blue_per_dir = (out_d / "单篇中文蓝色文字") if mode_norm == "both" else out_d
        blue_per_dir.mkdir(parents=True, exist_ok=True)
        for b_rec in doc_blue_records:
            s_lbl = docx_xml_utils.sanitize_filename_part(b_rec["doc_title"], fallback="讲道稿", max_len=90)
            b_out_name = f"中文蓝色文字_{s_lbl}_{eff_date}.docx"
            b_out_p = docx_xml_utils.safe_join_output_file(blue_per_dir, b_out_name)
            b_out_p = render_chinese_blue_text_docx([b_rec], b_out_p)
            blue_text_files.append(str(b_out_p))
            saved_files.append(str(b_out_p))
            _log(f"  🟦 已生成单篇中文蓝字文档：{b_out_p.name}（提取 {len(b_rec['zh_blue_items'])} 段）")

    _prog(89.0, "正在生成讲道稿神话摘取标色文档...")
    merged_extracted_path = ""
    extracted_doc_paths: List[str] = []
    if mode_norm in ("merged", "both"):
        if len(doc_summaries) == 1:
            s_lbl = docx_xml_utils.sanitize_filename_part(doc_summaries[0]["doc_title"], fallback="讲道稿", max_len=80)
            merged_name = f"讲道稿神话摘取_{s_lbl}_{eff_date}.docx"
        else:
            merged_name = f"讲道稿神话摘取汇总_共{len(doc_summaries)}篇_{eff_date}.docx"
        merged_path = docx_xml_utils.safe_join_output_file(out_d, merged_name)
        merged_path = render_extracted_quotes_docx(
            all_unique_records, merged_path, doc_titles=[s["doc_title"] for s in doc_summaries]
        )
        merged_extracted_path = str(merged_path)
        saved_files.append(str(merged_path))
        _log(f"📘 已生成讲道稿神话摘取汇总文档：{merged_path.name}（共去重摘取 {len(all_unique_records)} 段）")

    if mode_norm in ("per_doc", "both"):
        per_dir = (out_d / "单篇讲道稿神话摘取") if mode_norm == "both" else out_d
        per_dir.mkdir(parents=True, exist_ok=True)
        for s_sum in doc_summaries:
            owned_recs = [para_registry[k] for k in s_sum["first_owned_keys"]]
            s_lbl = docx_xml_utils.sanitize_filename_part(s_sum["doc_title"], fallback="讲道稿", max_len=90)
            if not owned_recs and s_sum["matched_count"] > 0:
                _log(f"  ℹ️ 《{s_sum['doc_title']}》引用的总库段落均已在前序文稿中摘取合并，跳过重复生成单篇文档（详见报告）。")
                continue
            s_out_name = f"讲道稿神话摘取_{s_lbl}_{eff_date}.docx"
            s_out_p = docx_xml_utils.safe_join_output_file(per_dir, s_out_name)
            s_out_p = render_extracted_quotes_docx(owned_recs, s_out_p, doc_titles=[s_sum["doc_title"]])
            extracted_doc_paths.append(str(s_out_p))
            saved_files.append(str(s_out_p))
            _log(f"  📄 已生成单篇摘取文档：{s_out_p.name}（摘取 {len(owned_recs)} 段）")

    _prog(95.0, "正在生成跨篇重复引用报告...")
    rep_name = f"讲道稿排查神话_重复引用报告_{eff_date}.docx"
    rep_path = docx_xml_utils.safe_join_output_file(out_d, rep_name)
    rep_path = render_doc_dedup_report_docx(
        report_path=rep_path,
        doc_summaries=doc_summaries,
        total_quotes_found=total_quotes_found,
        unique_paras_extracted=len(all_unique_records),
        cross_duplicate_records=cross_duplicate_records,
        unmatched_quotes=unmatched_quotes,
        classic_quotes=classic_quotes,
        unmatched_titles=unmatched_titles,
        ai_audit_note=ai_audit_note,
    )
    saved_files.append(str(rep_path))
    _log(f"📋 已生成跨篇重复引用报告：{rep_path.name}")

    _prog(100.0, f"排查完成：共摘取 {len(all_unique_records)} 段唯一总库段落，跨篇重复 {len(cross_duplicate_records)} 段！")
    return {
        "saved_files": saved_files,
        "blue_text_files": blue_text_files,
        "merged_extracted_path": merged_extracted_path,
        "extracted_doc_paths": extracted_doc_paths,
        "report_path": str(rep_path),
        "doc_count": len(doc_summaries),
        "total_quotes_found": total_quotes_found,
        "unique_paras_extracted": len(all_unique_records),
        "duplicate_paras_count": len(cross_duplicate_records),
        "intra_merged_count": len(intra_merged_records),
        "unmatched_quotes_count": len(unmatched_quotes),
        "classic_quotes_count": len(classic_quotes),
        "ai_adjusted_count": ai_adjusted_count,
        "used_local_fallback": used_local_fallback,
        "unmatched_titles": unmatched_titles,
    }
