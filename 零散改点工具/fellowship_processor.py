"""Scenario 4 — Multi-Part Manuscript Merging & Formatting Processor (分part稿整理/合并).

Capabilities:
1. Safe XML Pre-cleaning & OOXML Integrity (Zero Data Loss, Zero Word Warnings):
   - Unwraps all <w:sdt> content controls innermost-first so inner text/runs are never lost.
   - Turns OFF Word Track Changes mode (<w:trackRevisions/> removed in word/settings.xml -> '修订: 关闭').
   - Accepts all remaining <w:ins>/<w:del>/*Change revisions.
   - Removes all review comments & people.xml (commentRangeStart/End, commentReference, word/comments*.xml,
     word/people.xml + rels + content-types), cleans internal/orphaned bookmarks & w14:paraId, and enforces
     globally unique w:id attributes.
2. Single-Doc & Multi-Doc Multi-Part Table Merging + Header Normalization:
   - Automatically detects and merges internal Part 1 / Part 2 / Part 3 tables inside a single .docx into 1 unified
     table (stripping 'part1' suffix, deleting intermediate 'Part 2'/'Part 3' headings & blank separators, and
     aligning all vertical borders).
   - Strips translator / header remarks above the main table and cleans noise ('片段', 'Part N',
     'Cleaned File') from base titles.
3. Smart Quote Normalization + Cell Trailing Whitespace & Empty Paragraph Cleanup:
   - Strips trailing spaces from paragraph ends and removes trailing empty <w:p> elements at the bottom of non-empty
     cells while preserving intentional whole-row blank separator rows (['', '', '']).
   - Converts straight quotes (" and ') to curly quotes (“ ” and ‘ ’), with French « » preservation.
4. Decoupled Col 3 Blue (#0000FF), Red (#FF0000 when sync_red=True) & Bold (<w:b/>) Synchronization:
   - Strictly mirrors Col 2's exact (color, bold) per span — never bundling blue + bold blindly!
   - Deterministic leading prefix synchronization ('Question 10:' -> 'Swali la 10:', 'Answer:', '1.', 'I.', etc.).
   - Deterministic quote-pair & inter-quote narrative bridge synchronization (keeping narrative bridges like
     'Ο Ησαΐας απάντησε:' unstyled even if input Col 3 was erroneously all-bold).
   - Red font synchronization (sync_red=True): preserves existing Col 3 red runs if present; otherwise aligns Col 2's
     red spans via AI or offline proportional clause/word fallback (local_align_col3_spans).
5. Standard Multilingual Fonts, Thai Typography (18/16/14pt), Landscape A4 & Citation Sizing:
   - Forces Landscape A4 (<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>).
   - Applies standard fonts per language from 各语系字体.xlsx (Col 1 宋体, Col 2 Georgia, Col 3 get_lang_typography).
   - Sizes: default 28 / 24 / 21 half-pts (14pt / 12pt / 10.5pt); Thai (TH) Angsana New 36 / 32 / 28 (18 / 16 / 14pt).
   - Detects multi-script chapter:verse citations (with or without preceding quote) AND cross-column source citations
     ('摘自' / '(The Word, ...)' / sz=21), applying citation_sz + unbold + Col 2's exact color.
   - Strips staggered gridSpan/gridBefore/vMerge artifacts and balances 3-column widths cleanly.
"""

import copy
from datetime import datetime
import difflib
import json
import os
from pathlib import Path
import re
import sys
import tempfile
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union
import unicodedata
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts_fp():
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


_ensure_skill_scripts_fp()
import docx_xml_utils  # noqa: E402

from ai_client import (
    ApiKeyPool,
    call_gemini_json,
    format_friendly_api_error,
    local_align_col3_spans,
)
from lang_registry import (
    detect_lang_code_from_hint,
    get_lang_typography,
    get_tri_prefix,
    load_languages,
)


MAX_DOCX_ENTRIES = 5000
MAX_DOCX_MEMBER_BYTES = 100 * 1024 * 1024
MAX_DOCX_UNCOMPRESSED_BYTES = 300 * 1024 * 1024
_DTD_RE = re.compile(rb"<!\s*(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)


def _read_zip_member_bounded(zf: zipfile.ZipFile, member: str | zipfile.ZipInfo, max_bytes: int = MAX_DOCX_MEMBER_BYTES) -> bytes:
    """Read a ZIP member enforcing an actual decompressed stream byte limit (defends against forged ZIP headers)."""
    with zf.open(member, "r") as fp:
        data = fp.read(max_bytes + 1)
    if len(data) > max_bytes:
        mname = member.filename if isinstance(member, zipfile.ZipInfo) else str(member)
        raise ValueError(f"文档内部成员解压流体积超过安全上限 ({max_bytes // (1024 * 1024)}MB)：{mname}")
    return data


def _parse_safe_xml_bytes(xml_bytes: bytes, max_bytes: int = MAX_DOCX_MEMBER_BYTES) -> ET.Element:
    """Reject DTD / ENTITY declarations and oversized XML payloads before ElementTree parsing."""
    if len(xml_bytes) > max_bytes:
        raise ValueError("XML 内容体积超过安全上限。")
    if _DTD_RE.search(xml_bytes):
        raise ValueError("检测到不安全的 XML DOCTYPE/ENTITY 声明，已拒绝解析。")
    return ET.fromstring(xml_bytes)


def validate_docx_archive(docx_path: Path) -> None:
    """Validate .docx zip archive against zip-bomb / path-traversal / missing document.xml."""
    p = Path(docx_path)
    if not p.is_file():
        raise FileNotFoundError(f"未找到文档：{p}")
    with zipfile.ZipFile(p, "r") as zf:
        infos = zf.infolist()
        if len(infos) > MAX_DOCX_ENTRIES:
            raise ValueError(f"文档内部条目数异常 ({len(infos)})：{p.name}")
        total_uncompressed = 0
        has_doc_xml = False
        for info in infos:
            raw_fn = info.filename
            if "\x00" in raw_fn or ":" in raw_fn or raw_fn.startswith(("/", "\\")):
                raise ValueError(f"文档包含不安全的归档路径：{raw_fn}")
            fn = raw_fn.replace("\\", "/")
            if ".." in fn.split("/"):
                raise ValueError(f"文档包含路径穿越风险条目：{raw_fn}")
            if info.file_size < 0 or info.file_size > MAX_DOCX_MEMBER_BYTES:
                raise ValueError(f"文档单条目体积超过安全上限 (100MB)：{raw_fn}")
            total_uncompressed += info.file_size
            if total_uncompressed > MAX_DOCX_UNCOMPRESSED_BYTES:
                raise ValueError(f"文档解压体积超过安全上限 (300MB)：{p.name}")
            if fn == "word/document.xml":
                has_doc_xml = True
        if not has_doc_xml:
            raise ValueError(f"不是有效的 Word (.docx) 文档（缺少 word/document.xml）：{p.name}")


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
REL_PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
XML_NS = "http://www.w3.org/XML/1998/namespace"

MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
W = f"{{{W_NS}}}"
R_ATTR = f"{{{R_NS}}}"
WP = f"{{{WP_NS}}}"
W14 = f"{{{W14_NS}}}"
MC = f"{{{MC_NS}}}"
XML_SPACE = f"{{{XML_NS}}}space"

COMMON_NAMESPACES = {
    "w": W_NS,
    "r": R_NS,
    "wp": WP_NS,
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "mc": MC_NS,
    "w14": W14_NS,
    "w15": "http://schemas.microsoft.com/office/word/2012/wordml",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "v": "urn:schemas-microsoft-com:vml",
    "o": "urn:schemas-microsoft-com:office:office",
}
for _pfx, _uri in COMMON_NAMESPACES.items():
    ET.register_namespace(_pfx, _uri)

# Strict ECMA-376 CT_PPr child element ordering so Word never flags out-of-order paragraph properties
_PPR_TAG_ORDER: Dict[str, int] = {
    name: idx
    for idx, name in enumerate(
        [
            "pStyle",
            "keepNext",
            "keepLines",
            "pageBreakBefore",
            "framePr",
            "widowControl",
            "numPr",
            "suppressLineNumbers",
            "pBdr",
            "shd",
            "tabs",
            "suppressAutoHyphens",
            "kinsoku",
            "wordWrap",
            "overflowPunct",
            "topLinePunct",
            "autoSpaceDE",
            "autoSpaceDN",
            "bidi",
            "adjustRightInd",
            "snapToGrid",
            "spacing",
            "ind",
            "contextualSpacing",
            "mirrorIndents",
            "suppressOverlap",
            "jc",
            "textDirection",
            "textAlignment",
            "textboxTightWrap",
            "outlineLvl",
            "divId",
            "cnfStyle",
            "rPr",
            "sectPr",
            "pPrChange",
        ]
    )
}

# Strict ECMA-376 CT_RPr child element ordering so Word never flags out-of-order run properties
_RPR_TAG_ORDER: Dict[str, int] = {
    name: idx
    for idx, name in enumerate(
        [
            "rStyle",
            "rFonts",
            "b",
            "bCs",
            "i",
            "iCs",
            "caps",
            "smallCaps",
            "strike",
            "dstrike",
            "outline",
            "shadow",
            "emboss",
            "imprint",
            "noProof",
            "snapToGrid",
            "vanish",
            "webHidden",
            "color",
            "spacing",
            "w",
            "kern",
            "position",
            "sz",
            "szCs",
            "highlight",
            "u",
            "effect",
            "bdr",
            "shd",
            "fitText",
            "vertAlign",
            "rtl",
            "cs",
            "em",
            "lang",
            "eastAsianLayout",
            "specVanish",
            "oMath",
        ]
    )
}


OUTPUT_MODES = [
    ("仅输出各单篇（默认，单文档含多part自动合并）", "single_only"),
    ("仅输出汇总合并总文档（按顺序合并为 1 份，去掉序号）", "merged_only"),
    ("各单篇 + 汇总合并总文档同时输出", "both"),
]

QUOTE_MODES = [
    ("自动规范化为弯引号 “” ‘’（法语保留 « »）", "auto"),
    ("强制统一替换为弯引号 “” ‘’", "curly"),
    ("保持原文档引号不替换", "skip"),
]

CLOSING_QUOTE_CHARS: Set[str] = {
    "”",  # U+201D right double quotation mark
    '"',  # U+0022 straight double quote
    "’",  # U+2019 right single quotation mark
    "'",  # U+0027 straight single quote
    "»",  # U+00BB right-pointing double angle quotation mark
    "“",  # U+201C left double quotation mark (used as CLOSING quote in German/Bulgarian/Czech/Polish „...“)
    "‟",  # U+201F double high-reversed-9 quotation mark
    "›",  # U+203A single right-pointing angle quotation mark
    "」",  # U+300D CJK corner bracket
    "』",  # U+300F CJK white corner bracket
}

ALL_OUTER_QUOTE_CHARS: Set[str] = CLOSING_QUOTE_CHARS | {
    "„",  # U+201E double low-9 quotation mark
    "«",  # U+00AB left-pointing double angle quotation mark
    "‘",  # U+2018 left single quotation mark
    "‚",  # U+201A single low-9 quotation mark
    "‹",  # U+2039 single left-pointing angle quotation mark
    "「",  # U+300C
    "『",  # U+300E
}

BRACKET_PAIRS: Dict[str, str] = {
    "(": ")",
    "（": "）",
    "[": "]",
    "［": "］",
    "〔": "〕",
    "【": "】",
}
CLOSING_TO_OPENING_BRACKET: Dict[str, str] = {v: k for k, v in BRACKET_PAIRS.items()}

# Multi-script colon marks: Latin `:` / CJK fullwidth `：` / Khmer `៖` (U+17D6) / Ethiopic `፥` `፦` / small & vertical forms.
# Khmer `សំណួរទី៣៖` / `ចម្លើយ៖` must be recognized as the same colon-terminated prefix as English `Question 3:` / `Answer:`.
COLON_CHARS: str = ":：\u17d6\u1365\u1366\ufe55\ufe13"
_COLON_RE_CLASS: str = re.escape(COLON_CHARS)

# Multi-script sentence/clause-terminal punctuation (non-word chars) that belongs to the preceding styled word run:
# Khmer `។ ៕ ៚ ៖`, Myanmar `။ ၊`, Devanagari `। ॥`, Armenian `։`, Arabic/Urdu `، ؛ ؟ ۔`, Greek `; ·`, Ethiopic `። ፣ ፤ ፧`, Tibetan `།`.
MULTI_SCRIPT_END_PUNCT_CHARS: str = (
    ".?!;" + COLON_CHARS + "。？！；"
    "\u17d4\u17d5\u17da"  # Khmer ។ ៕ ៚
    "\u104a\u104b"  # Myanmar ၊ ။
    "\u0964\u0965"  # Devanagari । ॥
    "\u0589"  # Armenian ։
    "\u061b\u061f\u06d4"  # Arabic ؛ ؟ ۔
    "\u037e\u0387"  # Greek ; ·
    "\u1362\u1364\u1367"  # Ethiopic ። ፤ ፧
    "\u0f0d"  # Tibetan །
)
# Same as above plus commas / closing brackets (used when absorbing trailing punctuation into a styled word run)
TRAILING_RUN_PUNCT_CHARS: Set[str] = set(MULTI_SCRIPT_END_PUNCT_CHARS) | set(",，)）]\u060c\u1363")
# Span-terminal punctuation used when trimming / memorizing locally aligned Col 3 spans
_SPAN_END_PUNCT: str = MULTI_SCRIPT_END_PUNCT_CHARS + ")"

BOILERPLATE_HEADER_PATTERNS = [
    re.compile('notice\\s+from\\s+the\\s+church', re.I),
    re.compile(r"three\s+types\s+of\s+[“\"']?you", re.I),
    re.compile(r"you\(pl\)", re.I),
    re.compile(r"you\(s\)", re.I),
    re.compile(r"differences\s+between\s+english\s+and\s+chinese", re.I),
    re.compile(r"proper\s+grammar\s+in\s+your\s+language", re.I),
    re.compile(r"no\s+need\s+to\s+review\s+the\s+part\s+in\s+blue\s+font", re.I),
    re.compile(r"words\s+in\s+blue\s+font\s+are\s+already\s+translated", re.I),
    re.compile(r"high[\-\s]*frequency\s+vocabular", re.I),
    re.compile(r"^(?:译者备注|审校说明|交接说明|翻译说明|注意|备注)[:：]"),
    re.compile(r"^note\s*:", re.I),
]


def _local_tag(el: ET.Element) -> str:
    t = el.tag
    return t.split("}", 1)[1] if "}" in t else t


def _get_p_text(p: ET.Element) -> str:
    return "".join(t.text or "" for t in p.findall(f".//{W}t"))


def _get_tc_text(tc: ET.Element) -> str:
    return "\n".join(_get_p_text(p) for p in tc.findall(f"{W}p"))


def sanitize_filename_part(s: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', " ", (s or "").strip())
    cleaned = re.sub(r"\s+", " ", cleaned).strip().rstrip(".")
    return cleaned or "整理稿"


# ---------------- Part Number, Noise Cleaning & Script Detection ----------------

_EN_PART_WORDS_PAT = (
    r"one|two|three|four|five|six|seven|eight|nine|ten|"
    r"eleven|twelve|thirteen|fourteen|fifteen|sixteen|seventeen|eighteen|nineteen|twenty|"
    r"first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth"
)
_TITLE_PART_WORD_RE = re.compile(r"[\s\-—–_]*(?:[Pp]art|[Pp]t\.?)\s*0*(\d{1,3})\s*$")
_FILE_PART_WORD_RE = re.compile(
    rf"(?:(?:[Pp]art|[Pp]t\.?)\s*(?:0*(\d{{1,3}})|({_EN_PART_WORDS_PAT})\b)|第\s*0*(\d{{1,3}})\s*(?:部分|分篇)|分篇\s*0*(\d{{1,3}}))(?!\d)",
    re.IGNORECASE,
)
_WORD_COUNT_PAREN_RE = re.compile(
    r"[\s_]*\((?:\d+(?:st|nd|rd|th)\s+)?(?:UP|RV|PR|TD|\d[\d,]*\s*words)[^)]*\)",
    re.IGNORECASE,
)
_LEADING_BATCH_NOISE_RE = re.compile(
    r"^(?:[\[(（][^\]）)]*[\])）]\s*)*(?:(?:审核)?定稿\s+|净稿\s+|初稿\s+|Final\s+|Clean(?:ed)?\s+|\(\s*clean\s*\)\s*|\d+\s*(?:\(\s*clean\s*\)\s*)?)+(?=[A-Z]{2,4}[_\-\s]+|中英)",
    re.IGNORECASE,
)
_ROMAN_TOKEN_RE = re.compile(r"^M{0,3}(?:CM|CD|D?C{0,3})(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})$")
_ROMAN_VALS = {"I": 1, "V": 5, "X": 10, "L": 50, "C": 100, "D": 500, "M": 1000}
_EN_NUMBER_WORDS: Dict[str, int] = {
    "one": 1, "two": 2, "three": 3, "four": 4, "five": 5,
    "six": 6, "seven": 7, "eight": 8, "nine": 9, "ten": 10,
    "eleven": 11, "twelve": 12, "thirteen": 13, "fourteen": 14, "fifteen": 15,
    "sixteen": 16, "seventeen": 17, "eighteen": 18, "nineteen": 19, "twenty": 20,
    "thirty": 30, "forty": 40, "fifty": 50,
    "first": 1, "second": 2, "third": 3, "fourth": 4, "fifth": 5,
    "sixth": 6, "seventh": 7, "eighth": 8, "ninth": 9, "tenth": 10,
}
_CN_DIGITS = {"零": 0, "〇": 0, "一": 1, "二": 2, "两": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}


def _roman_to_int(tok: str) -> Optional[int]:
    s = (tok or "").strip()
    if not s or not _ROMAN_TOKEN_RE.match(s):
        return None
    total = 0
    prev = 0
    for ch in reversed(s):
        v = _ROMAN_VALS[ch]
        if v < prev:
            total -= v
        else:
            total += v
            prev = v
    return total if 1 <= total <= 200 else None


def _cn_numeral_to_int(s: str) -> Optional[int]:
    if not s:
        return None
    total = 0
    cur = 0
    for ch in s:
        if ch in _CN_DIGITS:
            cur = _CN_DIGITS[ch]
        elif ch == "十":
            total += (cur if cur > 0 else 1) * 10
            cur = 0
        elif ch == "百":
            total += (cur if cur > 0 else 1) * 100
            cur = 0
        else:
            return None
    total += cur
    return total if total > 0 else None


def _strip_filename_trailing_noise(stem: str) -> str:
    s = re.sub(r"\s+", " ", (stem or "").strip())
    s = _WORD_COUNT_PAREN_RE.sub("", s).strip()
    while s:
        prev = s
        s = re.sub(r"[\s\-—–_]*(?:三语稿|外文单语稿)(?:[\s\-—–_]*20\d{6})?\s*$", "", s).strip()
        s = re.sub(
            r"[\s\-—–_]*(?:[Cc]lean(?:ed)?(?:\s+[Ff]ile|[\-_\s]+[A-Za-z0-9]{1,4})?|[Ff]inal|(?:审核)?定稿|净稿|-\s*[Cc]opy|[-—–_\s]+副本|[（(]\s*(?:修订|修订版|修改|副本|copy|\d{1,2})\s*[)）])\s*$",
            "",
            s,
            flags=re.IGNORECASE,
        ).strip()
        s = _WORD_COUNT_PAREN_RE.sub("", s).strip()
        s = re.sub(
            r"[\s\-—–_]*20\d{6}(?:[\s\-_]*[Cc]lean(?:ed)?(?:[\-_\s]+[A-Za-z0-9]{1,4})?)?\s*(?:片段)?\s*$",
            "",
            s,
        ).strip()
        s = re.sub(r"[\s\-—–_]*片段\s*$", "", s).strip()
        s = s.strip(" _-—–")
        if s == prev:
            break
    return s.strip(" _-—–")


def clean_title_noise(raw: str, is_filename_stem: bool = False) -> str:
    """Clean 'Cleaned File', word-count tags, trailing date/片段 noise, and Part markers from a title."""
    s = _strip_filename_trailing_noise(raw or "")
    if not s:
        return ""
    if is_filename_stem:
        s = _LEADING_BATCH_NOISE_RE.sub("", s).strip()
        s = re.sub(r"^中英[^\s_\-]{1,4}[_\-\s]+", "", s).strip()
        s = re.sub(r"^\d+\s+(?=[A-Z]{2,3}[_\-])", "", s).strip()
        s = re.sub(r"^[A-Z]{2,3}[_\-]+", "", s).strip()
        s = re.sub(r"^\d{1,3}[_\-]+(?=[\u4e00-\u9fff《])", "", s).strip()
    return s.strip(" _-—–")


def _split_stem_section_and_part(filename_or_stem: str) -> Tuple[str, Optional[int]]:
    """
    Split a filename into `(normalized_section_prefix, part_number_or_None)`.
    Strictly distinguishes true `Part N` / trailing `-01` part suffixes from mid-filename
    article/chapter numbers such as `Final AM_35_Item Thirteen_I. ...`!
    """
    raw_stem = Path(filename_or_stem).stem if filename_or_stem.lower().endswith(".docx") else filename_or_stem
    s = _strip_filename_trailing_noise(raw_stem)
    s = _LEADING_BATCH_NOISE_RE.sub("", s).strip()

    # Match trailing/true split-part markers (skip parenthetical volume/item qualifiers like `Item Ten (Part One)_I. A...`)
    best_m = None
    for cand_m in _FILE_PART_WORD_RE.finditer(s):
        before_c = s[: cand_m.start()]
        after_c = s[cand_m.end() :]
        # If enclosed in `(...)` right before an `_I.` / `_A.` subsection or long title tail, it's part of the item title!
        if before_c.endswith("(") and after_c.startswith(")") and len(after_c.strip(") _-—–")) >= 4:
            continue
        if len(after_c.strip(" _-—–")) >= 16 and re.search(r"[A-Za-z\u4e00-\u9fff]{4,}", after_c):
            continue
        best_m = cand_m
    if best_m:
        raw_tok = next(g for g in best_m.groups() if g is not None)
        pnum = int(raw_tok) if raw_tok.isdigit() else _EN_NUMBER_WORDS.get(raw_tok.lower())
        if pnum is not None:
            sec = (s[: best_m.start()].rstrip(" _-—–(") + " " + s[best_m.end() :].lstrip(") _-—–")).strip(" _-—–")
            return sec, pnum

    m_date_part = re.search(r"^(.*?日)[\s\-—–_]*0*(\d{1,2})\s*$", s)
    if m_date_part:
        return m_date_part.group(1).strip(" _-—–"), int(m_date_part.group(2))

    # Only accept a bare `-01` / `_02` at the VERY END of the cleaned stem when preceded by a real title
    # (never `[LANG]_35` or `2026-11` or `(1-2)`).
    m_end = re.match(r"^(.*?)(?:[\s]*[\-—–_]\s*0*(\d{1,2}))\s*$", s)
    if m_end:
        prefix = m_end.group(1).strip()
        if (
            len(prefix) >= 4
            and not re.match(r"^[A-Za-z]{2,4}$", prefix)
            and not re.search(r"(?:19|20)\d{2}$", prefix)
            and not re.search(r"选段\s*\d+$", prefix)
        ):
            return prefix.strip(" _-—–"), int(m_end.group(2))

    return s, None


def extract_part_num_from_filename(filename: str) -> Optional[int]:
    _, pnum = _split_stem_section_and_part(filename)
    return pnum


def parse_title_and_part(raw_title: str, fallback_filename: str = "") -> Tuple[str, Optional[int]]:
    """Parse top title line into (base_title_without_part, part_number_int_or_None)."""
    t = clean_title_noise(raw_title, is_filename_stem=False)

    m1 = _TITLE_PART_WORD_RE.search(t)
    if m1:
        base = clean_title_noise(t[: m1.start()], is_filename_stem=False)
        return base, int(m1.group(1))

    m2 = re.search(r"(.*?)(?:[\s]*[\-—–_]\s*0*(\d{1,2}))\s*$", t)
    if m2:
        prefix = m2.group(1).strip()
        if (
            len(prefix) >= 4
            and not re.match(r"^[A-Za-z]{2,4}$", prefix)
            and not re.search(r"20\d{2}[\-—–_]\d{1,2}$", prefix)
        ):
            return clean_title_noise(prefix, is_filename_stem=False), int(m2.group(2))

    fn_part = extract_part_num_from_filename(fallback_filename) if fallback_filename else None
    return t, fn_part


def _tokenize_section_for_natural_sort(section_str: str) -> List[Tuple[int, object]]:
    """
    Tokenize a section/title prefix into comparable `(kind, val)` tuples (`kind=0` for numbers,
    `kind=1` for text) supporting Arabic digits, standalone Roman numerals (`I.`, `II.`, `IV.`, `IX.`),
    Chinese numerals (`第一篇`, `（二十四）`, `一、`), and English number words (`Item Thirteen`, `Twenty-Four`).
    """
    tokens: List[Tuple[int, object]] = []
    raw_parts = re.findall(
        r"\d+|[零〇一二两三四五六七八九十百]+|[A-Za-z]+(?:\.[A-Za-z]+)*\.?|[\u4e00-\u9fff]",
        section_str or "",
    )
    n = len(raw_parts)
    i = 0
    while i < n:
        tok = raw_parts[i]
        if tok.isdigit():
            tokens.append((0, int(tok)))
            i += 1
            continue

        cn_val = _cn_numeral_to_int(tok)
        if cn_val is not None:
            tokens.append((0, cn_val))
            i += 1
            continue

        # Check standalone uppercase Roman numeral (`I.`, `II.`, `III.`, `IV.`, `V.`...)
        # Note: Single letters C/D/L/M (100/500/50/1000) or A./B./C. immediately after a Roman section `I.` are outline letters, NOT Roman numerals!
        has_dot = tok.endswith(".")
        bare = tok[:-1] if has_dot else tok
        prev_is_num = bool(tokens and tokens[-1][0] == 0)
        if bare.isupper() and (has_dot or len(bare) >= 2) and bare not in ("C", "D", "L", "M"):
            if not (len(bare) == 1 and prev_is_num):
                prev_word = str(tokens[-1][1]) if (tokens and tokens[-1][0] == 1) else ""
                if (
                    has_dot
                    or bare in ("II", "III", "IV", "VI", "VII", "VIII", "IX", "XI", "XII", "XIII", "XIV", "XV", "XVI", "XVII", "XVIII", "XIX", "XX")
                    or prev_word in ("part", "section", "item", "chapter", "vol", "volume")
                ):
                    r_val = _roman_to_int(bare)
                    if r_val is not None and r_val <= 50:
                        tokens.append((0, r_val))
                        i += 1
                        continue

        low = bare.lower()
        if low in _EN_NUMBER_WORDS:
            val = _EN_NUMBER_WORDS[low]
            # Combine compound English tens + units like 'twenty' + 'four' -> 24
            if val in (20, 30, 40, 50) and i + 1 < n:
                nxt_low = raw_parts[i + 1].rstrip(".").lower()
                if nxt_low in _EN_NUMBER_WORDS and 1 <= _EN_NUMBER_WORDS[nxt_low] <= 9:
                    val += _EN_NUMBER_WORDS[nxt_low]
                    i += 1
            tokens.append((0, val))
            i += 1
            continue

        tokens.append((1, low))
        i += 1

    return tokens


def natural_sort_docx_paths(paths: List[Path]) -> List[Path]:
    """
    Sort multi-part & hierarchical outline `.docx` files in strict logical reading order:
      1. First by normalized article/outline hierarchy (`I.` -> `II. A.` -> `II. B.`, `01` -> `20`, `（一）` -> `（二）`);
      2. Within the same section/article, unsplit intro (`part_num=None`) before `Part 1` -> `Part 2` -> `Part 3` -> `Part 10`.
    """
    def _key(p: Path):
        sec_str, pnum = _split_stem_section_and_part(p.name)
        sec_tokens = _tokenize_section_for_natural_sort(sec_str)
        return (sec_tokens, 0 if pnum is None else 1, pnum if pnum is not None else 0, p.name.lower())

    return sorted(paths, key=_key)


def detect_lang_code_from_col3_script(sample_text: str) -> str:
    """Fallback Unicode script detector when filename/folder hint does not specify language."""
    if not sample_text:
        return ""
    counts: Dict[str, int] = {}
    for ch in sample_text:
        cp = ord(ch)
        if 0x0E00 <= cp <= 0x0E7F:
            counts["TH"] = counts.get("TH", 0) + 1
        elif 0x0E80 <= cp <= 0x0EFF:
            counts["LO"] = counts.get("LO", 0) + 1
        elif 0x1000 <= cp <= 0x109F:
            counts["MY"] = counts.get("MY", 0) + 1
        elif 0x1780 <= cp <= 0x17FF:
            counts["KM"] = counts.get("KM", 0) + 1
        elif 0x0370 <= cp <= 0x03FF or 0x1F00 <= cp <= 0x1FFF:
            counts["GR"] = counts.get("GR", 0) + 1
        elif 0xAC00 <= cp <= 0xD7AF:
            counts["KO"] = counts.get("KO", 0) + 1
        elif 0x0590 <= cp <= 0x05FF:
            counts["HE"] = counts.get("HE", 0) + 1
        elif 0x0530 <= cp <= 0x058F:
            counts["HY"] = counts.get("HY", 0) + 1
        elif 0x10A0 <= cp <= 0x10FF:
            counts["KA"] = counts.get("KA", 0) + 1
        elif 0x0900 <= cp <= 0x097F:
            counts["HI"] = counts.get("HI", 0) + 1
        elif 0x3040 <= cp <= 0x30FF:
            counts["JA"] = counts.get("JA", 0) + 1
        elif 0x0980 <= cp <= 0x09FF:
            counts["BN"] = counts.get("BN", 0) + 1
        elif 0x0B80 <= cp <= 0x0BFF:
            counts["TA"] = counts.get("TA", 0) + 1
        elif 0x0A00 <= cp <= 0x0A7F:
            counts["PA"] = counts.get("PA", 0) + 1
        elif 0x0C00 <= cp <= 0x0C7F:
            counts["TE"] = counts.get("TE", 0) + 1
        elif 0x1200 <= cp <= 0x137F:
            counts["AM"] = counts.get("AM", 0) + 1
    if not counts:
        return ""
    best_lang, best_cnt = max(counts.items(), key=lambda kv: kv[1])
    return best_lang if best_cnt >= 3 else ""


# ---------------- Step 1: XML Pre-Cleaning & OOXML Integrity Sanitizer ----------------

def unwrap_all_sdts(root: ET.Element) -> int:
    """Safely unwrap all <w:sdt> content controls innermost-first without losing a single run or paragraph."""
    unwrapped = 0
    while True:
        parent_map = {child: parent for parent in root.iter() for child in parent}
        sdts = root.findall(f".//{W}sdt")
        if not sdts:
            break
        target_sdt = None
        for s in sdts:
            if not s.findall(f".//{W}sdt"):
                target_sdt = s
                break
        if target_sdt is None:
            target_sdt = sdts[-1]

        parent = parent_map.get(target_sdt)
        if parent is None:
            break
        siblings = list(parent)
        idx = siblings.index(target_sdt)
        sdt_content = target_sdt.find(f"{W}sdtContent")

        parent_tag = _local_tag(parent)
        children_to_hoist: List[ET.Element] = []
        if sdt_content is not None:
            raw_children = list(sdt_content)
            if parent_tag in ("body", "tc") and raw_children and all(_local_tag(c) == "r" for c in raw_children):
                wrap_p = ET.Element(f"{W}p")
                for rc in raw_children:
                    wrap_p.append(rc)
                children_to_hoist = [wrap_p]
            elif parent_tag == "p" and any(_local_tag(c) == "p" for c in raw_children):
                for c in raw_children:
                    if _local_tag(c) == "p":
                        for sub in list(c):
                            if _local_tag(sub) != "pPr":
                                children_to_hoist.append(sub)
                    else:
                        children_to_hoist.append(c)
            else:
                children_to_hoist = raw_children

        parent.remove(target_sdt)
        for offset, ch in enumerate(children_to_hoist):
            parent.insert(idx + offset, ch)
        unwrapped += 1
    return unwrapped


def strip_comment_markers_from_root(root: ET.Element) -> int:
    """Remove all commentRangeStart/End, commentReference, and empty CommentReference runs from `root`."""
    COMMENT_TAGS = {"commentRangeStart", "commentRangeEnd", "commentReference"}
    cmt_count = 0
    changed = True
    while changed:
        changed = False
        for parent in list(root.iter()):
            for child in list(parent):
                if _local_tag(child) in COMMENT_TAGS:
                    parent.remove(child)
                    cmt_count += 1
                    changed = True

    for p in root.findall(f".//{W}p"):
        for r in list(p.findall(f"{W}r")):
            rpr = r.find(f"{W}rPr")
            if rpr is not None:
                rstyle = rpr.find(f"{W}rStyle")
                if rstyle is not None and "CommentReference" in rstyle.attrib.get(f"{W}val", ""):
                    has_content = any(_local_tag(c) not in ("rPr",) for c in r)
                    if not has_content:
                        p.remove(r)
    return cmt_count


def accept_revisions_and_strip_comments(root: ET.Element, strip_comments: bool = True) -> Tuple[int, int]:
    """Accept all <w:ins>/<w:del>/*Change revisions and strip highlights (and optionally comment markers)."""
    rev_count = 0
    cmt_count = 0

    DROP_TAGS = {
        "del",
        "moveFrom",
        "moveFromRangeStart",
        "moveFromRangeEnd",
        "moveToRangeStart",
        "moveToRangeEnd",
        "rPrChange",
        "pPrChange",
        "tblPrChange",
        "tblGridChange",
        "trPrChange",
        "tcPrChange",
        "sectPrChange",
        "proofErr",
        "permStart",
        "permEnd",
    }
    UNWRAP_TAGS = {"ins", "moveTo", "customXml"}
    COMMENT_TAGS = {"commentRangeStart", "commentRangeEnd", "commentReference"} if strip_comments else set()

    changed = True
    while changed:
        changed = False
        for parent in list(root.iter()):
            for child in list(parent):
                lt = _local_tag(child)
                if lt in DROP_TAGS:
                    parent.remove(child)
                    rev_count += 1
                    changed = True
                elif lt in UNWRAP_TAGS:
                    idx = list(parent).index(child)
                    hoist = list(child)
                    parent.remove(child)
                    for off, sub in enumerate(hoist):
                        parent.insert(idx + off, sub)
                    rev_count += 1
                    changed = True
                elif lt in COMMENT_TAGS:
                    parent.remove(child)
                    cmt_count += 1
                    changed = True

    for p in root.findall(f".//{W}p"):
        ppr = p.find(f"{W}pPr")
        if ppr is not None:
            pr_rpr = ppr.find(f"{W}rPr")
            if pr_rpr is not None:
                for hl in list(pr_rpr.findall(f"{W}highlight")):
                    pr_rpr.remove(hl)
            p_shd = ppr.find(f"{W}shd")
            if p_shd is not None:
                ppr.remove(p_shd)

        for r in list(p.findall(f"{W}r")):
            rpr = r.find(f"{W}rPr")
            if rpr is not None:
                for hl in list(rpr.findall(f"{W}highlight")):
                    rpr.remove(hl)
                r_shd = rpr.find(f"{W}shd")
                if r_shd is not None:
                    rpr.remove(r_shd)
                if strip_comments:
                    rstyle = rpr.find(f"{W}rStyle")
                    if rstyle is not None and "CommentReference" in rstyle.attrib.get(f"{W}val", ""):
                        has_content = any(_local_tag(c) not in ("rPr",) for c in r)
                        if not has_content:
                            p.remove(r)
                            continue

    for tcPr in root.findall(f".//{W}tcPr"):
        for shd in list(tcPr.findall(f"{W}shd")):
            tcPr.remove(shd)

    return rev_count, cmt_count


def _sort_ppr_children(ppr: ET.Element) -> None:
    """Sort `<w:pPr>` children strictly according to ECMA-376 CT_PPr schema sequence."""
    children = list(ppr)
    if len(children) <= 1:
        return
    ordered = sorted(
        enumerate(children),
        key=lambda pair: (_PPR_TAG_ORDER.get(_local_tag(pair[1]), 900), pair[0]),
    )
    if [c for _, c in ordered] != children:
        for ch in children:
            ppr.remove(ch)
        for _, ch in ordered:
            ppr.append(ch)


def _upsert_ppr_child(ppr: ET.Element, local_name: str) -> ET.Element:
    existing = ppr.find(f"{W}{local_name}")
    if existing is not None:
        return existing
    el = ET.Element(f"{W}{local_name}")
    target_rank = _PPR_TAG_ORDER.get(local_name, 900)
    inserted = False
    for idx, ch in enumerate(list(ppr)):
        if _PPR_TAG_ORDER.get(_local_tag(ch), 900) > target_rank:
            ppr.insert(idx, el)
            inserted = True
            break
    if not inserted:
        ppr.append(el)
    return el


def sanitize_fellowship_ooxml(root: ET.Element, valid_rel_ids: Optional[Set[str]] = None) -> None:
    """Guarantee 100% valid Word OOXML: clean bookmarks, broken rels, w14/w15/w16 attrs, mc:Ignorable, and CT_PPr/CT_RPr order."""
    # 1. Strip Word 2010..2024 extension metadata attributes ONLY on standard `W` elements
    #    (preserving `w14:val` etc. on `<w14:ligatures>` and other extension elements!)
    ext_ns_prefixes = (
        "{http://schemas.microsoft.com/office/word/2010/",
        "{http://schemas.microsoft.com/office/word/2012/",
        "{http://schemas.microsoft.com/office/word/2015/",
        "{http://schemas.microsoft.com/office/word/2016/",
        "{http://schemas.microsoft.com/office/word/2018/",
        "{http://schemas.microsoft.com/office/word/2020/",
        "{http://schemas.microsoft.com/office/word/2023/",
        "{http://schemas.microsoft.com/office/word/2024/",
        "{http://schemas.microsoft.com/office/drawing/2010/",
    )
    for el in root.iter():
        if el.text:
            el.text = docx_xml_utils.strip_illegal_xml_chars(el.text)
        if el.tail:
            el.tail = docx_xml_utils.strip_illegal_xml_chars(el.tail)
        el_is_w = el.tag.startswith(W)
        for attr_k in list(el.attrib.keys()):
            if el_is_w and attr_k.startswith(ext_ns_prefixes):
                el.attrib.pop(attr_k, None)
            else:
                el.attrib[attr_k] = docx_xml_utils.strip_illegal_xml_chars(el.attrib[attr_k])
    for parent in list(root.iter()):
        for ch in list(parent):
            if (
                ch.tag.startswith(ext_ns_prefixes)
                and _local_tag(ch) in docx_xml_utils._DAMAGED_EMPTY_WORD_EXT_TAGS
                and len(ch) == 0
                and len(ch.attrib) == 0
            ):
                parent.remove(ch)

    # 2. Unwrap <w:hyperlink> whose r:id is missing in target document.xml.rels
    if valid_rel_ids is not None:
        r_id_attr = f"{R_ATTR}id"
        for parent in list(root.iter()):
            for child in list(parent):
                if _local_tag(child) == "hyperlink":
                    rid = child.attrib.get(r_id_attr, "")
                    if rid and rid not in valid_rel_ids:
                        idx = list(parent).index(child)
                        hoist = list(child)
                        parent.remove(child)
                        for off, sub in enumerate(hoist):
                            parent.insert(idx + off, sub)

    # 3. Clean hidden bookmarks (_GoBack, _Hlk*, _Toc*, _*) & orphaned half-bookmarks, then renumber uniquely
    bm_starts: Dict[str, List[Tuple[ET.Element, ET.Element]]] = {}
    bm_ends: Dict[str, List[Tuple[ET.Element, ET.Element]]] = {}
    for parent in root.iter():
        for child in list(parent):
            lt = _local_tag(child)
            if lt == "bookmarkStart":
                bid = child.attrib.get(f"{W}id", "")
                bname = child.attrib.get(f"{W}name", "")
                if not bid or bname.startswith("_"):
                    parent.remove(child)
                else:
                    bm_starts.setdefault(bid, []).append((parent, child))
            elif lt == "bookmarkEnd":
                bid = child.attrib.get(f"{W}id", "")
                if not bid:
                    parent.remove(child)
                else:
                    bm_ends.setdefault(bid, []).append((parent, child))

    all_bids = set(bm_starts.keys()) | set(bm_ends.keys())
    next_wid = 1
    for bid in sorted(all_bids):
        s_list = bm_starts.get(bid, [])
        e_list = bm_ends.get(bid, [])
        if len(s_list) == 1 and len(e_list) == 1:
            new_id_str = str(next_wid)
            next_wid += 1
            s_list[0][1].attrib[f"{W}id"] = new_id_str
            e_list[0][1].attrib[f"{W}id"] = new_id_str
        else:
            for p_el, c_el in s_list + e_list:
                if c_el in list(p_el):
                    p_el.remove(c_el)

    # 4. Ensure globally unique wp:docPr id on any inline drawings
    next_docpr_id = 1
    for doc_pr in root.findall(f".//{WP}docPr"):
        doc_pr.attrib["id"] = str(next_docpr_id)
        next_docpr_id += 1

    # 5. Enforce strict ECMA-376 CT_PPr and CT_RPr child element ordering
    for ppr in root.findall(f".//{W}pPr"):
        _sort_ppr_children(ppr)
    for rpr in root.findall(f".//{W}rPr"):
        r_children = list(rpr)
        if len(r_children) > 1:
            r_ord = sorted(
                enumerate(r_children),
                key=lambda pair: (_RPR_TAG_ORDER.get(_local_tag(pair[1]), 999), pair[0]),
            )
            if [c for _, c in r_ord] != r_children:
                for ch in r_children:
                    rpr.remove(ch)
                for _, ch in r_ord:
                    rpr.append(ch)

    # 6. CRITICAL: Clean `mc:Ignorable` so NO undeclared namespace prefix remains when ElementTree serializes!
    #    (Word throws '发现无法读取的内容' if `mc:Ignorable` lists any prefix without a matching `xmlns:<prefix>`!)
    mc_ig_attr = f"{MC}Ignorable"
    if mc_ig_attr in root.attrib:
        used_uris: Set[str] = set()
        for el in root.iter():
            if el.tag.startswith("{"):
                used_uris.add(el.tag[1 : el.tag.index("}")])
            for ak in el.attrib:
                if ak != mc_ig_attr and ak.startswith("{"):
                    used_uris.add(ak[1 : ak.index("}")])
        uri_to_pfx = {uri: pfx for pfx, uri in COMMON_NAMESPACES.items()}
        declared_pfxs = {uri_to_pfx[u] for u in used_uris if u in uri_to_pfx}
        kept_ig = [p for p in root.attrib[mc_ig_attr].split() if p in declared_pfxs]
        if kept_ig:
            root.attrib[mc_ig_attr] = " ".join(kept_ig)
        else:
            root.attrib.pop(mc_ig_attr, None)


def disable_track_revisions_in_settings_xml(settings_bytes: bytes) -> bytes:
    """Remove <w:trackRevisions/> from word/settings.xml so Word opens with '修订: 关闭'."""
    try:
        s_root = _parse_safe_xml_bytes(settings_bytes)
        removed = False
        for tr_el in list(s_root.findall(f".//{W}trackRevisions")):
            for parent in s_root.iter():
                if tr_el in list(parent):
                    parent.remove(tr_el)
                    removed = True
                    break
        if removed:
            return docx_xml_utils._serialize_xml_preserving_root_ns(s_root, settings_bytes)
        return settings_bytes
    except Exception:
        return settings_bytes


def strip_comment_and_people_rels_bytes(rels_bytes: bytes) -> Tuple[bytes, Set[str]]:
    """Strip comments* and people* relationships from document.xml.rels and return (bytes, remaining_rel_ids)."""
    valid_ids: Set[str] = set()
    try:
        ET.register_namespace("", REL_PKG_NS)
        r_root = _parse_safe_xml_bytes(rels_bytes)
        changed = False
        for rel in list(r_root):
            target = rel.attrib.get("Target", "").lower()
            rtype = rel.attrib.get("Type", "").lower()
            if "comment" in target or "comment" in rtype or "people" in target or "/people" in rtype:
                r_root.remove(rel)
                changed = True
            else:
                rid = rel.attrib.get("Id", "")
                if rid:
                    valid_ids.add(rid)
        if changed:
            return ET.tostring(r_root, encoding="utf-8", xml_declaration=True), valid_ids
        return rels_bytes, valid_ids
    except Exception:
        return rels_bytes, valid_ids


def strip_comment_and_people_content_types_bytes(ct_bytes: bytes) -> bytes:
    try:
        ET.register_namespace("", CT_NS)
        c_root = _parse_safe_xml_bytes(ct_bytes)
        changed = False
        for ov in list(c_root):
            pn = ov.attrib.get("PartName", "").lower()
            if "/word/comments" in pn or pn == "/word/people.xml":
                c_root.remove(ov)
                changed = True
        if changed:
            return ET.tostring(c_root, encoding="utf-8", xml_declaration=True)
        return ct_bytes
    except Exception:
        return ct_bytes


# ---------------- Step 2: Single-Doc Multi-Part Merge, Header Cleanup & Landscape Page ----------------

def _is_boilerplate_header_paragraph(text: str) -> bool:
    s = text.strip()
    if not s:
        return True
    for pat in BOILERPLATE_HEADER_PATTERNS:
        if pat.search(s):
            return True
    return False


def _is_all_empty_row(tr: ET.Element) -> bool:
    tcs = tr.findall(f"{W}tc")
    if not tcs:
        return True
    return all(
        all(_is_effectively_empty_paragraph(p) for p in tc.findall(f"{W}p"))
        for tc in tcs
    )


def _is_section_heading_row(tr: ET.Element) -> bool:
    """Detect short section/question heading rows (e.g. '4．第四节核心问题', '第一条基本原则')."""
    tcs = tr.findall(f"{W}tc")
    if not tcs:
        return False
    c1 = _get_tc_text(tcs[0]).strip()
    if not c1 or len(c1) > 85:
        return False
    for r in tcs[0].findall(f".//{W}r"):
        if is_run_bold(r) or is_run_blue(r):
            return True
    if re.match(r"^(?:[0-9一二三四五六七八九十]+[．.、]|第[一二三四五六七八九十0-9]+条|[（(][一二三四五六七八九十0-9]+[)）])", c1):
        return True
    return False


def _is_duplicate_header_row_in_subsequent_part(cand_tr: ET.Element, part1_header_rows: List[ET.Element]) -> bool:
    """Check if `cand_tr` in Part 2..N is a repeated main title / date header row already in Part 1."""
    tcs_c = cand_tr.findall(f"{W}tc")
    if not tcs_c:
        return False
    c1_cand = re.sub(r"\s+", "", _get_tc_text(tcs_c[0]))
    if not c1_cand or len(c1_cand) > 60:
        return False
    for h_tr in part1_header_rows:
        tcs_h = h_tr.findall(f"{W}tc")
        if tcs_h:
            c1_h = re.sub(r"\s+", "", _get_tc_text(tcs_h[0]))
            if c1_cand == c1_h:
                return True
    return False


def strip_staggered_grid_props_from_table(tbl: ET.Element) -> int:
    """Normalize staggered-border 3-column tables (including 4+ cell rows where Word inserted empty
    margin/spacer `<w:tc>` cells due to misaligned left/right borders), and strip `<w:gridSpan>`,
    `<w:gridBefore>`, `<w:gridAfter>`, `<w:wBefore>`, `<w:wAfter>`, `<w:vMerge>`, `<w:hMerge>`, and `<w:tblPrEx>`
    so merged/normalized tables never exhibit staircase borders or column shifts.
    """
    BAD_TCPR_TAGS = {"gridSpan", "gridBefore", "gridAfter", "wBefore", "wAfter", "vMerge", "hMerge"}
    BAD_TRPR_TAGS = {"gridBefore", "gridAfter", "wBefore", "wAfter"}
    removed = 0

    def _tc_is_empty(tc_el: ET.Element) -> bool:
        ps = tc_el.findall(f"{W}p")
        return (not ps) or all(_is_effectively_empty_paragraph(p) for p in ps)

    def _move_tc_markers(src_tc: ET.Element, dst_tc: ET.Element, at_start: bool) -> None:
        dst_ps = dst_tc.findall(f"{W}p")
        if not dst_ps:
            dst_p = ET.SubElement(dst_tc, f"{W}p")
        else:
            dst_p = dst_ps[0] if at_start else dst_ps[-1]
        for sp in src_tc.findall(f"{W}p"):
            _relocate_markers_before_removing_empty_p(sp, dst_p, at_start=at_start)

    for tr in tbl.findall(f"{W}tr"):
        for tbl_pr_ex in list(tr.findall(f"{W}tblPrEx")):
            tr.remove(tbl_pr_ex)
            removed += 1
        trPr = tr.find(f"{W}trPr")
        if trPr is not None:
            for ch in list(trPr):
                if _local_tag(ch) in BAD_TRPR_TAGS:
                    trPr.remove(ch)
                    removed += 1

        tcs = tr.findall(f"{W}tc")
        if len(tcs) > 3:
            if _is_all_empty_row(tr):
                for extra_tc in tcs[3:]:
                    _move_tc_markers(extra_tc, tcs[2], at_start=False)
                    tr.remove(extra_tc)
                    removed += 1
                tcs = tr.findall(f"{W}tc")
            else:
                # Prune empty border-stagger spacer `<w:tc>` cells (left, right, or interior) down to 3 logical columns
                while len(tcs) > 3:
                    non_empty_cnt = sum(1 for c in tcs if not _tc_is_empty(c))
                    if _tc_is_empty(tcs[0]) and non_empty_cnt >= 1:
                        _move_tc_markers(tcs[0], tcs[1], at_start=True)
                        tr.remove(tcs[0])
                        removed += 1
                    elif _tc_is_empty(tcs[-1]) and non_empty_cnt >= 1:
                        _move_tc_markers(tcs[-1], tcs[-2], at_start=False)
                        tr.remove(tcs[-1])
                        removed += 1
                    else:
                        empty_mid = next((idx for idx in range(1, len(tcs) - 1) if _tc_is_empty(tcs[idx])), None)
                        if empty_mid is not None and non_empty_cnt <= 3:
                            _move_tc_markers(tcs[empty_mid], tcs[empty_mid - 1], at_start=False)
                            tr.remove(tcs[empty_mid])
                            removed += 1
                        else:
                            break
                    tcs = tr.findall(f"{W}tc")

        if len(tcs) == 3:
            for tc in tcs:
                tcPr = tc.find(f"{W}tcPr")
                if tcPr is not None:
                    for ch in list(tcPr):
                        if _local_tag(ch) in BAD_TCPR_TAGS:
                            tcPr.remove(ch)
                            removed += 1

    # Ensure <w:tblGrid> matches 3 columns when all non-empty rows are 3-column rows
    all_trs = tbl.findall(f"{W}tr")
    if all_trs and all(len(r.findall(f"{W}tc")) == 3 for r in all_trs):
        tbl_grid = tbl.find(f"{W}tblGrid")
        if tbl_grid is not None:
            gcols = tbl_grid.findall(f"{W}gridCol")
            if len(gcols) != 3:
                for gc in list(gcols):
                    tbl_grid.remove(gc)
                for _ in range(3):
                    ET.SubElement(tbl_grid, f"{W}gridCol", {f"{W}w": "4850"})
                removed += 1
    return removed


def _append_part_rows_into_table(
    target_tbl: ET.Element,
    extra_tbl: ET.Element,
    p1_headers: List[ET.Element],
    deep_copy: bool = False,
) -> int:
    """Append rows from `extra_tbl` into `target_tbl`, deduplicating repeated headers and double-blank boundaries."""
    extra_rows = list(extra_tbl.findall(f"{W}tr"))
    appended = 0
    seen_content_in_extra = False

    for er_i, er in enumerate(extra_rows):
        if not seen_content_in_extra and er_i < 2 and _is_duplicate_header_row_in_subsequent_part(er, p1_headers):
            continue

        if not seen_content_in_extra and _is_all_empty_row(er):
            cur_target_rows = target_tbl.findall(f"{W}tr")
            last_is_empty = bool(cur_target_rows) and _is_all_empty_row(cur_target_rows[-1])
            if last_is_empty:
                continue
            # Keep leading empty row ONLY if the next row in extra_tbl is a legitimate section heading
            next_tr = extra_rows[er_i + 1] if er_i + 1 < len(extra_rows) else None
            if next_tr is None or not _is_section_heading_row(next_tr):
                continue

        if not _is_all_empty_row(er):
            seen_content_in_extra = True

        row_to_add = copy.deepcopy(er) if deep_copy else er
        target_tbl.append(row_to_add)
        appended += 1

    return appended


# ---------------- Mid-document Footnotes Relocation (合并 part 时中间脚注挪到文末) ----------------

_FOOTNOTE_HEADER_EN_RE = re.compile(r"^(?:foot\s*notes?|notes?)\s*[:：]?$", re.IGNORECASE)
_FOOTNOTE_HEADER_CN_RE = re.compile(r"^(?:注|注释|註釋|脚注|腳注|脚註|註腳|注脚|附注)\s*[:：]?$")


def _row_cell_texts(tr: ET.Element) -> List[str]:
    return [re.sub(r"\s+", " ", _EMPTY_PARA_WS_RE.sub(" ", _get_tc_text(tc))).strip() for tc in tr.findall(f"{W}tc")]


def _is_footnotes_header_row(tr: ET.Element) -> bool:
    """`['' | 注：, 'Footnotes:' / 'Notes:' / 'Footnote:', <any foreign label>]` header row."""
    cells = _row_cell_texts(tr)
    if len(cells) < 2:
        return False
    c1, c2 = cells[0], cells[1]
    if c1 and not _FOOTNOTE_HEADER_CN_RE.match(c1):
        return False
    return bool(_FOOTNOTE_HEADER_EN_RE.match(c2))


def _is_footnote_item_row(tr: ET.Element) -> bool:
    """Footnote entry / continuation row: Col 1 (Chinese) empty, Col 2 or Col 3 non-empty."""
    cells = _row_cell_texts(tr)
    if len(cells) < 2 or cells[0]:
        return False
    return any(cells[1:])


def _make_blank_row_like(tr: ET.Element) -> ET.Element:
    """Clone `tr` keeping row/cell properties (borders, widths) and paragraph props, but no text runs."""
    new_tr = copy.deepcopy(tr)
    for tc in new_tr.findall(f"{W}tc"):
        ps = tc.findall(f"{W}p")
        keep_ppr = None
        if ps:
            ppr0 = ps[0].find(f"{W}pPr")
            keep_ppr = copy.deepcopy(ppr0) if ppr0 is not None else None
        for ch in list(tc):
            if _local_tag(ch) != "tcPr":
                tc.remove(ch)
        new_p = ET.SubElement(tc, f"{W}p")
        if keep_ppr is not None:
            new_p.append(keep_ppr)
    return new_tr


def relocate_mid_document_footnotes_to_end(tbl: Optional[ET.Element]) -> int:
    """
    After merging Part tables, move every `Footnotes:` block that sits in the MIDDLE of the merged table
    (i.e. followed by more body/date rows) to the very end of the table, after the closing date row.

    - Block = optional blank row directly above + header row (`'' | Footnotes: | Забележка:`) + following
      footnote rows (Col 1 empty, Col 2/3 non-empty) up to the next Col-1 body row / blank row / table end.
    - All blocks (including one already at the tail) are merged into ONE block: the first header row (with its
      original XML/run styling) followed by every footnote entry in document order.
    - Exactly one blank row is kept directly above the relocated header; no double blank rows are left at the
      original positions.

    Returns the number of mid-document blocks relocated (0 = table untouched).
    """
    if tbl is None:
        return 0
    rows = tbl.findall(f"{W}tr")
    n = len(rows)
    blocks: List[Dict[str, Any]] = []
    i = 0
    while i < n:
        if _is_footnotes_header_row(rows[i]):
            j = i + 1
            while j < n and not _is_all_empty_row(rows[j]) and _is_footnote_item_row(rows[j]) and not _is_footnotes_header_row(rows[j]):
                j += 1
            spacer = rows[i - 1] if i - 1 >= 0 and _is_all_empty_row(rows[i - 1]) else None
            tail = all(_is_all_empty_row(r) for r in rows[j:])
            blocks.append({"spacer": spacer, "header": rows[i], "items": rows[i + 1 : j], "tail": tail})
            i = j
            continue
        i += 1

    if not any(not b["tail"] for b in blocks):
        return 0
    mid_cnt = sum(1 for b in blocks if not b["tail"])

    # Detach every block (mid + tail) and close up the seams so no double blank rows remain.
    blank_template: Optional[ET.Element] = None
    for b in blocks:
        cur = list(tbl.findall(f"{W}tr"))
        hdr_idx = next(k for k, r in enumerate(cur) if r is b["header"])
        start = hdr_idx - 1 if (b["spacer"] is not None and hdr_idx - 1 >= 0 and cur[hdr_idx - 1] is b["spacer"]) else hdr_idx
        end = hdr_idx + 1 + len(b["items"])
        for r in cur[start:end]:
            tbl.remove(r)
        if b["spacer"] is not None and blank_template is None:
            blank_template = b["spacer"]
        after = list(tbl.findall(f"{W}tr"))
        if 0 < start < len(after) and _is_all_empty_row(after[start - 1]) and _is_all_empty_row(after[start]):
            tbl.remove(after[start])

    # Strip trailing blank rows so exactly ONE blank row precedes the relocated Footnotes header.
    remaining = list(tbl.findall(f"{W}tr"))
    while remaining and _is_all_empty_row(remaining[-1]):
        if blank_template is None:
            blank_template = remaining[-1]
        tbl.remove(remaining[-1])
        remaining.pop()

    if blank_template is None:
        existing_blank = next((r for r in remaining if _is_all_empty_row(r)), None)
        blank_template = copy.deepcopy(existing_blank) if existing_blank is not None else _make_blank_row_like(blocks[0]["header"])

    if remaining:
        tbl.append(blank_template)
    tbl.append(blocks[0]["header"])
    for b in blocks:
        for it in b["items"]:
            tbl.append(it)
    return mid_cnt


def merge_internal_part_tables_in_body(
    root: ET.Element,
    output_mode: str = "single_only",
) -> Tuple[bool, int]:
    """Detect and merge multiple Part tables inside a single .docx into the first <w:tbl>.

    Returns `(was_internally_merged, merged_extra_table_count)`.
    """
    body = root.find(f"{W}body")
    if body is None:
        return False, 0

    children = list(body)
    tbl_indices = [i for i, el in enumerate(children) if _local_tag(el) == "tbl"]
    if len(tbl_indices) < 2:
        return False, 0

    # Inspect headings before tbl[0] and between tbl[k] and tbl[k+1]
    has_part_heading = False
    inter_texts: List[str] = []
    for pos in range(tbl_indices[0]):
        if _local_tag(children[pos]) == "p":
            tx = _get_p_text(children[pos]).strip()
            if tx and _TITLE_PART_WORD_RE.search(tx):
                has_part_heading = True

    for t_pos_i in range(len(tbl_indices) - 1):
        seg_els = children[tbl_indices[t_pos_i] + 1 : tbl_indices[t_pos_i + 1]]
        for el in seg_els:
            if _local_tag(el) == "p":
                tx = _get_p_text(el).strip()
                if tx:
                    inter_texts.append(tx)
                    if _TITLE_PART_WORD_RE.search(tx) or re.search(r"(?:[Pp]art|[Pp]t\.?)\s*\d+", tx):
                        has_part_heading = True

    should_merge = has_part_heading or output_mode in ("merged_only", "both")
    if not should_merge:
        # Also merge if all tables are 3-column tables separated only by blank paragraphs
        if not inter_texts:
            should_merge = True

    if not should_merge:
        return False, 0

    first_tbl = children[tbl_indices[0]]
    p1_rows = first_tbl.findall(f"{W}tr")
    p1_headers = p1_rows[:2] if len(p1_rows) >= 2 else p1_rows[:1]

    extra_tbl_cnt = 0
    # Remove intermediate paragraphs & merge subsequent tables into first_tbl
    for k in range(1, len(tbl_indices)):
        prev_idx = tbl_indices[k - 1]
        cur_idx = tbl_indices[k]
        for mid_el in children[prev_idx + 1 : cur_idx]:
            if mid_el in list(body):
                body.remove(mid_el)

        extra_tbl = children[cur_idx]
        _append_part_rows_into_table(first_tbl, extra_tbl, p1_headers, deep_copy=False)
        if extra_tbl in list(body):
            body.remove(extra_tbl)
        extra_tbl_cnt += 1

    relocate_mid_document_footnotes_to_end(first_tbl)
    strip_staggered_grid_props_from_table(first_tbl)
    return True, extra_tbl_cnt


def enforce_landscape_page_setup(root: ET.Element) -> None:
    """Force document page setup to Landscape A4 (w=16838, h=11906, orient=landscape)."""
    body = root.find(f"{W}body")
    if body is None:
        return

    # Remove any intermediate paragraph-level section breaks so the whole document is 1 unified section
    for ppr in body.findall(f".//{W}pPr"):
        for inner_sect in list(ppr.findall(f"{W}sectPr")):
            ppr.remove(inner_sect)

    sect = body.find(f"{W}sectPr")
    if sect is None:
        sect = ET.SubElement(body, f"{W}sectPr")

    pgSz = sect.find(f"{W}pgSz")
    if pgSz is None:
        pgSz = ET.Element(f"{W}pgSz")
        pgMar = sect.find(f"{W}pgMar")
        if pgMar is not None:
            sect.insert(list(sect).index(pgMar), pgSz)
        else:
            sect.insert(0, pgSz)

    pgSz.attrib[f"{W}w"] = "16838"
    pgSz.attrib[f"{W}h"] = "11906"
    pgSz.attrib[f"{W}orient"] = "landscape"

    pgMar = sect.find(f"{W}pgMar")
    if pgMar is None:
        pgMar = ET.Element(f"{W}pgMar")
        pgMar.attrib[f"{W}top"] = "1134"
        pgMar.attrib[f"{W}right"] = "1134"
        pgMar.attrib[f"{W}bottom"] = "1134"
        pgMar.attrib[f"{W}left"] = "1134"
        pgMar.attrib[f"{W}header"] = "851"
        pgMar.attrib[f"{W}footer"] = "992"
        pgMar.attrib[f"{W}gutter"] = "0"
        sect.insert(list(sect).index(pgSz) + 1, pgMar)


def clean_body_header_and_extract_title(
    root: ET.Element,
    fallback_filename: str = "",
    force_strip_part: bool = False,
) -> Tuple[str, Optional[int], ET.Element]:
    """Clean all boilerplate above first <w:tbl>, returning (base_title, part_num, kept_title_p)."""
    body = root.find(f"{W}body")
    if body is None:
        raise ValueError("Invalid Word document: missing <w:body>")

    children = list(body)
    first_tbl_idx = None
    for i, el in enumerate(children):
        if _local_tag(el) == "tbl":
            first_tbl_idx = i
            break

    if first_tbl_idx is None:
        raise ValueError(f"文档中未找到三列表格：{fallback_filename}")

    pre_ps = [el for el in children[:first_tbl_idx] if _local_tag(el) == "p"]
    candidate_ps: List[ET.Element] = []
    for p in pre_ps:
        tx = _get_p_text(p).strip()
        if not _is_boilerplate_header_paragraph(tx):
            # Exclude numbered vocabulary items under a 'Note:' header (e.g. '1. achieve a tacit understanding')
            if re.match(r"^\d+\.\s+[a-z]", tx):
                continue
            candidate_ps.append(p)

    kept_p: Optional[ET.Element] = None
    raw_title = ""
    if candidate_ps:
        kept_p = candidate_ps[-1]
        raw_title = _get_p_text(kept_p).strip()

    tbl = children[first_tbl_idx]
    rows = tbl.findall(f"{W}tr")
    if not raw_title and rows:
        next_r = rows[1] if len(rows) > 1 else None
        if _is_main_title_table_row(rows[0], next_r):
            tcs0 = rows[0].findall(f"{W}tc")
            r0_c1 = _get_tc_text(tcs0[0]).strip() if tcs0 else ""
            r1_c1 = ""
            if len(rows) > 1:
                tcs1 = rows[1].findall(f"{W}tc")
                cand_r1 = _get_tc_text(tcs1[0]).strip() if tcs1 else ""
                if 0 < len(cand_r1) <= 50 and ("交通" in cand_r1 or "202" in cand_r1):
                    r1_c1 = re.sub(r"\s+", " ", cand_r1)
            if r0_c1 and r1_c1:
                t_part = r0_c1 if r0_c1.startswith("《") else f"《{r0_c1}》"
                raw_title = f"{t_part}-{r1_c1}"
            else:
                raw_title = r0_c1
        if not raw_title:
            raw_title = clean_title_noise(Path(fallback_filename).stem, is_filename_stem=True)

    base_title, part_num = parse_title_and_part(raw_title, fallback_filename)
    if force_strip_part:
        part_num = None

    for el in children[:first_tbl_idx]:
        body.remove(el)

    if kept_p is None:
        kept_p = ET.Element(f"{W}p")

    set_clean_top_title_paragraph(
        kept_p,
        f"{base_title}-{part_num:02d}" if part_num is not None else base_title,
    )
    body.insert(0, kept_p)

    post_els = list(body)
    last_tbl_idx = max(i for i, el in enumerate(post_els) if _local_tag(el) == "tbl")
    trailing_ps = [el for el in post_els[last_tbl_idx + 1 :] if _local_tag(el) == "p"]
    if len(trailing_ps) > 1:
        for extra_p in trailing_ps[1:]:
            if _is_effectively_empty_paragraph(extra_p):
                body.remove(extra_p)

    return base_title, part_num, kept_p


def set_clean_top_title_paragraph(p: ET.Element, title_text: str):
    """Format the single top title paragraph above the table cleanly (Blue #0000FF, Bold, 14pt, Outline Level 2 '二层级')."""
    ppr = p.find(f"{W}pPr")
    if ppr is None:
        ppr = ET.Element(f"{W}pPr")

    for ch in list(p):
        p.remove(ch)

    sp = _upsert_ppr_child(ppr, "spacing")
    for rm_attr in ("beforeLines", "afterLines", "beforeAutospacing", "afterAutospacing"):
        sp.attrib.pop(f"{W}{rm_attr}", None)
    sp.attrib[f"{W}before"] = "0"
    sp.attrib[f"{W}after"] = "60"
    sp.attrib[f"{W}line"] = "400"
    sp.attrib[f"{W}lineRule"] = "exact"

    # Set Outline Level 2 (w:val="1" in 0-indexed OOXML -> Word 导航窗格显示为 2 级标题)
    ol = _upsert_ppr_child(ppr, "outlineLvl")
    ol.attrib[f"{W}val"] = "1"
    _sort_ppr_children(ppr)

    p.append(ppr)
    r = ET.SubElement(p, f"{W}r")
    rpr = ET.SubElement(r, f"{W}rPr")
    rf = ET.SubElement(rpr, f"{W}rFonts")
    rf.attrib[f"{W}ascii"] = "Georgia"
    rf.attrib[f"{W}hAnsi"] = "Georgia"
    rf.attrib[f"{W}eastAsia"] = "宋体"
    rf.attrib[f"{W}cs"] = "Georgia"
    ET.SubElement(rpr, f"{W}b")
    ET.SubElement(rpr, f"{W}bCs")
    c_el = ET.SubElement(rpr, f"{W}color")
    c_el.attrib[f"{W}val"] = "0000FF"
    sz = ET.SubElement(rpr, f"{W}sz")
    sz.attrib[f"{W}val"] = "28"
    sz_cs = ET.SubElement(rpr, f"{W}szCs")
    sz_cs.attrib[f"{W}val"] = "28"

    t_el = ET.SubElement(r, f"{W}t")
    if title_text.startswith(" ") or title_text.endswith(" "):
        t_el.attrib[XML_SPACE] = "preserve"
    t_el.text = title_text


# ---------------- Step 3: Cell Trailing Spaces / Empty Paragraphs & Smart Curly Quotes ----------------

_EMPTY_PARA_WS_CHARS = (
    " \t\r\n\x0b\x0c"
    "\u00a0\u1680"
    "\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a"
    "\u200b\u200c\u200d"
    "\u2028\u2029\u202f\u205f\u2060"
    "\u3000\ufeff"
)
_EMPTY_PARA_WS_RE = re.compile(f"[{re.escape(_EMPTY_PARA_WS_CHARS)}]+")
_MARKER_REF_RUN_TAGS = frozenset({"commentReference", "annotationRef", "footnoteReference", "endnoteReference"})


def _p_has_drawing_or_object(p: ET.Element) -> bool:
    for el in p.iter():
        if _local_tag(el) in ("drawing", "pict", "object"):
            return True
    return False


def _is_effectively_empty_paragraph(p: ET.Element) -> bool:
    """Return True if <w:p> has no drawings/objects and its concatenated text is empty after stripping all spaces/zero-width chars."""
    if _p_has_drawing_or_object(p):
        return False
    for br in p.findall(f".//{W}br"):
        if br.attrib.get(f"{W}type", "") in ("page", "column"):
            return False
    raw = _get_p_text(p)
    if not raw:
        return True
    return _EMPTY_PARA_WS_RE.sub("", raw) == ""


def _is_zero_width_marker_run(r: ET.Element) -> bool:
    non_rpr = [c for c in r if _local_tag(c) != "rPr"]
    return bool(non_rpr) and all(_local_tag(c) in _MARKER_REF_RUN_TAGS for c in non_rpr)


def _relocate_markers_before_removing_empty_p(empty_p: ET.Element, target_p: ET.Element, at_start: bool) -> None:
    """Preserve any comment anchors or user bookmarks inside `empty_p` by moving them onto adjacent `target_p`."""
    if empty_p is target_p:
        return
    preserved: List[ET.Element] = []
    for ch in list(empty_p):
        lt = _local_tag(ch)
        if lt in ("commentRangeStart", "commentRangeEnd"):
            empty_p.remove(ch)
            preserved.append(ch)
        elif lt == "bookmarkStart":
            if not ch.attrib.get(f"{W}name", "").startswith("_"):
                empty_p.remove(ch)
                preserved.append(ch)
        elif lt == "bookmarkEnd":
            empty_p.remove(ch)
            preserved.append(ch)
        elif lt == "r" and _is_zero_width_marker_run(ch):
            empty_p.remove(ch)
            preserved.append(ch)
    if not preserved:
        return
    if at_start:
        ppr = target_p.find(f"{W}pPr")
        ins_idx = 1 if (ppr is not None and len(target_p) > 0 and target_p[0] is ppr) else 0
        for off, el in enumerate(preserved):
            target_p.insert(ins_idx + off, el)
    else:
        for el in preserved:
            target_p.append(el)


def _clear_empty_paragraph_runs(p: ET.Element) -> None:
    """Clean an intentionally kept empty <w:p> (in a blank separator row or empty cell) so no stray whitespace runs remain."""
    for ch in list(p):
        lt = _local_tag(ch)
        if lt == "pPr":
            for inner_sect in list(ch.findall(f"{W}sectPr")):
                ch.remove(inner_sect)
            continue
        if lt in ("commentRangeStart", "commentRangeEnd", "bookmarkStart", "bookmarkEnd"):
            continue
        if lt == "r" and _is_zero_width_marker_run(ch):
            continue
        p.remove(ch)


def strip_trailing_spaces_in_paragraph(p: ET.Element) -> int:
    """Strip leading soft breaks/newlines and trailing spaces (' ', '\\t', '\\r', '\\n', '\\u3000', '\\u00a0', '\\u200b', '\\ufeff') & soft <w:br/>/<w:cr/>/<w:tab/> from <w:p>."""
    removed_chars = 0
    _unwrap_inline_wrappers_in_p(p)

    # 1. Strip leading soft <w:br/> / <w:cr/> or leading \r\n before the first visible text run
    while True:
        content_runs = [r for r in p.findall(f"{W}r") if not _is_zero_width_marker_run(r)]
        if not content_runs:
            break
        first_r = content_runs[0]
        non_rpr = [c for c in first_r if _local_tag(c) != "rPr"]
        if not non_rpr:
            p.remove(first_r)
            continue
        first_child = non_rpr[0]
        flt = _local_tag(first_child)
        if (flt == "br" and first_child.attrib.get(f"{W}type", "") not in ("page", "column")) or flt == "cr":
            first_r.remove(first_child)
            removed_chars += 1
            if not [c for c in first_r if _local_tag(c) != "rPr"]:
                p.remove(first_r)
            continue
        if flt == "t":
            orig0 = first_child.text or ""
            trimmed0 = orig0.lstrip("\r\n\u200b\ufeff")
            if len(trimmed0) < len(orig0):
                removed_chars += len(orig0) - len(trimmed0)
                first_child.text = trimmed0
                if trimmed0.startswith(" ") or trimmed0.endswith(" "):
                    first_child.attrib[XML_SPACE] = "preserve"
                else:
                    first_child.attrib.pop(XML_SPACE, None)
            if trimmed0 == "":
                first_r.remove(first_child)
                if not [c for c in first_r if _local_tag(c) != "rPr"]:
                    p.remove(first_r)
                continue
        break

    # 2. Strip trailing whitespace, invisible chars, <w:tab/>, <w:cr/>, and soft <w:br/> at end of paragraph
    while True:
        content_runs = [r for r in p.findall(f"{W}r") if not _is_zero_width_marker_run(r)]
        if not content_runs:
            break
        last_r = content_runs[-1]
        non_rpr = [c for c in last_r if _local_tag(c) != "rPr"]
        if not non_rpr:
            p.remove(last_r)
            continue
        last_child = non_rpr[-1]
        lt = _local_tag(last_child)
        if (lt == "br" and last_child.attrib.get(f"{W}type", "") not in ("page", "column")) or lt in ("cr", "tab"):
            last_r.remove(last_child)
            removed_chars += 1
            if not [c for c in last_r if _local_tag(c) != "rPr"]:
                p.remove(last_r)
            continue
        if lt == "t":
            orig = last_child.text or ""
            trimmed = orig.rstrip(_EMPTY_PARA_WS_CHARS)
            if len(trimmed) < len(orig):
                removed_chars += len(orig) - len(trimmed)
                last_child.text = trimmed
                if trimmed.startswith(" ") or trimmed.endswith(" "):
                    last_child.attrib[XML_SPACE] = "preserve"
                else:
                    last_child.attrib.pop(XML_SPACE, None)
            if trimmed == "":
                last_r.remove(last_child)
                if not [c for c in last_r if _local_tag(c) != "rPr"]:
                    p.remove(last_r)
                continue
        break

    # Also trim trailing whitespace on trailing <w:hyperlink> if it is the last visible inline element in <w:p>
    inline_els = [
        ch for ch in p
        if _local_tag(ch) in ("r", "hyperlink") and not (_local_tag(ch) == "r" and _is_zero_width_marker_run(ch))
    ]
    if inline_els and _local_tag(inline_els[-1]) == "hyperlink":
        hl_ts = inline_els[-1].findall(f".//{W}t")
        if hl_ts:
            orig_hl = hl_ts[-1].text or ""
            trim_hl = orig_hl.rstrip(_EMPTY_PARA_WS_CHARS)
            if len(trim_hl) < len(orig_hl):
                removed_chars += len(orig_hl) - len(trim_hl)
                hl_ts[-1].text = trim_hl

    return removed_chars


_NBSP_TRANSLATE_MAP = str.maketrans({
    ch: " "
    for ch in "\u00a0\u202f\u2007\u2009\u200a\u2002\u2003\u2004\u2005\u2006\u2008\u205f"
})
_ZW_JUNK_MAP = str.maketrans("", "", "\u200b\ufeff\u2060\u00ad")


def normalize_nonbreaking_spaces_in_root(root: Optional[ET.Element], lang_code: str = "") -> int:
    """
    Deterministically replace 100% of non-breaking & typographic thin spaces
    (`U+00A0`, `U+202F`, `U+2009`, `U+2007`, etc.) with standard ASCII spaces (`U+0020`)
    and strip zero-width box/soft-hyphen artifacts (`U+200B`, `U+00AD`, `U+FEFF`, preserving
    `U+200C`/`U+200D` ZWJ/ZWNJ and `U+3000` CJK full-width space) across all `<w:t>` and `<w:delText>`.
    Returns total number of special space / zero-width characters sanitized.
    """
    if root is None:
        return 0
    try:
        from lang_punct_rules import normalize_special_spaces_in_xml_root
        sp_c, jk_c = normalize_special_spaces_in_xml_root(root, lang_code=lang_code, strip_zero_width_junk=True)
        return sp_c + jk_c
    except Exception:
        pass
    replaced_cnt = 0
    for tag_nm in ("t", "delText"):
        for t_el in root.findall(f".//{W}{tag_nm}"):
            txt = t_el.text
            if not txt:
                continue
            new_txt = txt.translate(_NBSP_TRANSLATE_MAP).translate(_ZW_JUNK_MAP)
            if new_txt != txt:
                replaced_cnt += sum(
                    txt.count(c) for c in "\u00a0\u202f\u2007\u2009\u200a\u200b\ufeff\u2060\u00ad"
                )
                t_el.text = new_txt
                if new_txt and (new_txt[0].isspace() or new_txt[-1].isspace() or "  " in new_txt):
                    t_el.set(XML_SPACE, "preserve")
    return replaced_cnt


def collapse_consecutive_spaces_in_paragraph(p: ET.Element, preserve_double_spaces: bool = False) -> int:
    """Collapse internal consecutive ASCII spaces (`' '`) across all `<w:t>` nodes of `<w:p>`
    (e.g. Khmer `     ` -> `' '`; when `preserve_double_spaces=True` for Thai, `3+` -> `'  '`),
    and strip leading ASCII spaces before the first visible character of each line,
    without touching full-width CJK `\\u3000` or run formatting/comment markers.
    """
    removed = 0
    at_line_start = True
    space_streak = 0
    max_keep = 2 if preserve_double_spaces else 1

    for r in p.findall(f"{W}r"):
        if _is_zero_width_marker_run(r):
            continue
        for ch_el in list(r):
            lt = _local_tag(ch_el)
            if lt in ("br", "cr"):
                at_line_start = True
                space_streak = 0
            elif lt == "tab":
                at_line_start = False
                space_streak = 0
            elif lt == "t" and ch_el.text:
                src = ch_el.text
                buf: List[str] = []
                for c in src:
                    if c == " ":
                        if at_line_start:
                            removed += 1
                            continue
                        space_streak += 1
                        if space_streak <= max_keep:
                            buf.append(c)
                        else:
                            removed += 1
                    elif c in "\r\n":
                        buf.append(c)
                        at_line_start = True
                        space_streak = 0
                    else:
                        buf.append(c)
                        at_line_start = False
                        space_streak = 0
                new_t = "".join(buf)
                if new_t != src:
                    ch_el.text = new_t
                if new_t and (new_t.startswith(" ") or new_t.endswith(" ") or "  " in new_t):
                    ch_el.attrib[XML_SPACE] = "preserve"
    return removed


_THAI_CHAR_RE = re.compile(r"[\u0E00-\u0E7F]")


def _ends_with_double_space(p: ET.Element) -> bool:
    return bool(re.search(r"\S.*[ \u00a0]{2}$", _get_p_text(p), re.S))


def _append_double_space(p: ET.Element) -> None:
    """Put a Thai paragraph's closing double space back after the generic trailing-whitespace cleanup."""
    texts = [t for t in p.iter(f"{W}t") if t.text]
    if texts:
        texts[-1].text = texts[-1].text.rstrip(" ") + "  "
        texts[-1].attrib[XML_SPACE] = "preserve"


def clean_table_trailing_spaces_and_empty_paragraphs(
    tbl: Optional[ET.Element],
    preserve_double_spaces: bool = False,
) -> Tuple[int, int]:
    """In every non-empty table cell: strip trailing spaces and collapse consecutive ASCII spaces on each paragraph,
    and thoroughly remove all leading, trailing, and internal empty <w:p>s (including '\\u00a0', '\\u3000', '\\u200b', '\\ufeff'
    blank paragraphs), while keeping intentional whole-row blank separator rows (['', '', '']) with 1 clean <w:p> per cell.

    Thai (`TH` / `[\\u0E00-\\u0E7F]`) in Col 3 is ALWAYS auto-detected so double spaces (`'  '`) are strictly preserved
    and only 3+ consecutive spaces are collapsed to `'  '`; that includes a double space at the end of a paragraph.
    """
    if tbl is None:
        return 0, 0
    stripped_p_cnt = 0
    removed_empty_p_cnt = 0

    table_has_thai_col3 = bool(preserve_double_spaces)
    if not table_has_thai_col3:
        for _tr in tbl.findall(f"{W}tr"):
            _tcs = _tr.findall(f"{W}tc")
            if len(_tcs) >= 3 and _THAI_CHAR_RE.search(_get_tc_text(_tcs[2])):
                table_has_thai_col3 = True
                break

    for tr in tbl.findall(f"{W}tr"):
        tcs = tr.findall(f"{W}tc")
        if _is_all_empty_row(tr):
            # Intentional blank separator row: keep row, ensure exactly 1 clean empty <w:p> per cell
            for tc in tcs:
                ps = tc.findall(f"{W}p")
                if not ps:
                    ET.SubElement(tc, f"{W}p")
                    continue
                keep_p = ps[0]
                for extra_p in ps[1:]:
                    _relocate_markers_before_removing_empty_p(extra_p, keep_p, at_start=False)
                    tc.remove(extra_p)
                    removed_empty_p_cnt += 1
                _clear_empty_paragraph_runs(keep_p)
            continue

        for ci, tc in enumerate(tcs):
            ps = tc.findall(f"{W}p")
            if not ps:
                ET.SubElement(tc, f"{W}p")
                continue
            keep_dbl_col = bool((table_has_thai_col3 and ci == 2) or _THAI_CHAR_RE.search(_get_tc_text(tc)))
            for p in ps:
                keep_tail = keep_dbl_col and _ends_with_double_space(p)
                c_tr = strip_trailing_spaces_in_paragraph(p)
                c_in = collapse_consecutive_spaces_in_paragraph(p, preserve_double_spaces=keep_dbl_col)
                c_tr2 = strip_trailing_spaces_in_paragraph(p) if c_in > 0 else 0
                if keep_tail:
                    _append_double_space(p)
                if (c_tr + c_in + c_tr2) > 0:
                    stripped_p_cnt += 1

            non_empty_idxs = [idx for idx, p in enumerate(ps) if not _is_effectively_empty_paragraph(p)]
            if not non_empty_idxs:
                # This cell is empty inside a row where another column has content: keep 1 clean <w:p> for valid OOXML
                keep_p = ps[0]
                for extra_p in ps[1:]:
                    _relocate_markers_before_removing_empty_p(extra_p, keep_p, at_start=False)
                    tc.remove(extra_p)
                    removed_empty_p_cnt += 1
                _clear_empty_paragraph_runs(keep_p)
                continue

            # Non-empty cell: remove all leading, internal, and trailing empty <w:p>s!
            first_ne_idx = non_empty_idxs[0]
            first_ne_p = ps[first_ne_idx]
            last_kept_ne_p = first_ne_p
            non_empty_set = set(non_empty_idxs)
            for idx, p in enumerate(ps):
                if idx in non_empty_set:
                    last_kept_ne_p = p
                    continue
                if idx < first_ne_idx:
                    _relocate_markers_before_removing_empty_p(p, first_ne_p, at_start=True)
                else:
                    _relocate_markers_before_removing_empty_p(p, last_kept_ne_p, at_start=False)
                tc.remove(p)
                removed_empty_p_cnt += 1

    return stripped_p_cnt, removed_empty_p_cnt


_OPEN_CONTEXT_CHARS = set(" \t\n\r\u00a0\u3000([｛{〔【«„—–-/:：;；")


def smart_curly_quotes_in_paragraph(p: ET.Element):
    """Convert straight quotes (" and ') across all <w:t> nodes of <w:p> into curly quotes (“ ” and ‘ ’)."""
    t_nodes = p.findall(f".//{W}t")
    if not t_nodes:
        return
    full = "".join(t.text or "" for t in t_nodes)
    if '"' not in full and "'" not in full:
        return

    out_chars = list(full)
    n = len(out_chars)
    in_double = False
    in_single = False

    for i, ch in enumerate(out_chars):
        prev_c = out_chars[i - 1] if i > 0 else ""
        next_c = out_chars[i + 1] if i + 1 < n else ""

        if ch == '"':
            if i == 0 or prev_c in _OPEN_CONTEXT_CHARS or (not in_double and prev_c in "‘‚"):
                out_chars[i] = "“"
                in_double = True
            else:
                out_chars[i] = "”"
                in_double = False
        elif ch == "'":
            if prev_c and prev_c.isalnum() and next_c and next_c.isalnum():
                out_chars[i] = "’"
            elif prev_c and prev_c.isalnum() and not in_single:
                out_chars[i] = "’"
            elif i == 0 or prev_c in _OPEN_CONTEXT_CHARS or prev_c == "“":
                out_chars[i] = "‘"
                in_single = True
            else:
                out_chars[i] = "’"
                in_single = False

    replaced = "".join(out_chars)
    pos = 0
    for t in t_nodes:
        orig_len = len(t.text or "")
        if orig_len > 0:
            seg = replaced[pos : pos + orig_len]
            t.text = seg
            if seg.startswith(" ") or seg.endswith(" "):
                t.attrib[XML_SPACE] = "preserve"
            pos += orig_len


# ---------------- Step 4: XML Run Splitting & Strict Ordered <w:rPr> Setters ----------------

def _unwrap_inline_wrappers_in_p(p: ET.Element):
    for parent in list(p.iter()):
        for ch in list(parent):
            if _local_tag(ch) in ("smartTag", "fldSimple"):
                idx = list(parent).index(ch)
                subs = list(ch)
                parent.remove(ch)
                for off, s in enumerate(subs):
                    parent.insert(idx + off, s)


def _normalize_single_t_per_run(p: ET.Element):
    _unwrap_inline_wrappers_in_p(p)
    for r in list(p.findall(f"{W}r")):
        # Strip transient Word pagination cache `<w:lastRenderedPageBreak/>` so it never blocks run splitting!
        for lrpb in list(r.findall(f"{W}lastRenderedPageBreak")):
            r.remove(lrpb)
        non_rpr = [c for c in r if _local_tag(c) != "rPr"]
        if len(non_rpr) > 1 and all(_local_tag(c) == "t" for c in non_rpr):
            combined = "".join(c.text or "" for c in non_rpr)
            first_t = non_rpr[0]
            for extra_t in non_rpr[1:]:
                r.remove(extra_t)
            first_t.text = combined
            if combined.startswith(" ") or combined.endswith(" "):
                first_t.attrib[XML_SPACE] = "preserve"
        elif len(non_rpr) > 1 and any(_local_tag(c) == "t" for c in non_rpr):
            # Split mixed `<w:br/>` / `<w:tab/>` + `<w:t>` runs into atomic sibling `<w:r>` runs
            idx_in_p = list(p).index(r)
            rpr = r.find(f"{W}rPr")
            p.remove(r)
            ins_off = 0
            t_buf: List[str] = []

            def _flush_t_buf() -> None:
                nonlocal ins_off, t_buf
                if not t_buf:
                    return
                comb = "".join(t_buf)
                t_buf = []
                nr = ET.Element(f"{W}r")
                if rpr is not None:
                    nr.append(copy.deepcopy(rpr))
                nt = ET.SubElement(nr, f"{W}t")
                if comb.startswith(" ") or comb.endswith(" ") or "  " in comb:
                    nt.attrib[XML_SPACE] = "preserve"
                nt.text = comb
                p.insert(idx_in_p + ins_off, nr)
                ins_off += 1

            for sub_c in non_rpr:
                if _local_tag(sub_c) == "t":
                    t_buf.append(sub_c.text or "")
                else:
                    _flush_t_buf()
                    nr_o = ET.Element(f"{W}r")
                    if rpr is not None:
                        nr_o.append(copy.deepcopy(rpr))
                    nr_o.append(copy.deepcopy(sub_c))
                    p.insert(idx_in_p + ins_off, nr_o)
                    ins_off += 1
            _flush_t_buf()


def split_paragraph_runs_at_offsets(p: ET.Element, cut_offsets: Set[int]) -> List[Tuple[int, int, ET.Element]]:
    """Split <w:r> children of <w:p> at exact character offsets, returning [(start, end, run_el), ...]."""
    _normalize_single_t_per_run(p)
    valid_cuts = sorted(c for c in cut_offsets if c > 0)

    pos = 0
    children_snapshot = list(p)
    for child in children_snapshot:
        if _local_tag(child) != "r":
            continue
        non_rpr = [c for c in child if _local_tag(c) != "rPr"]
        if len(non_rpr) != 1 or _local_tag(non_rpr[0]) != "t":
            t_len = sum(len(c.text or "") for c in non_rpr if _local_tag(c) == "t")
            pos += t_len
            continue

        txt = non_rpr[0].text or ""
        r_start = pos
        r_end = pos + len(txt)
        pos = r_end
        if not txt:
            continue

        inner_cuts = [c for c in valid_cuts if r_start < c < r_end]
        if not inner_cuts:
            continue

        boundaries = [r_start] + inner_cuts + [r_end]
        idx_in_p = list(p).index(child)
        rpr = child.find(f"{W}rPr")
        p.remove(child)

        for seg_i in range(len(boundaries) - 1):
            s0 = boundaries[seg_i] - r_start
            s1 = boundaries[seg_i + 1] - r_start
            piece = txt[s0:s1]
            new_r = ET.Element(f"{W}r")
            if rpr is not None:
                new_r.append(copy.deepcopy(rpr))
            new_t = ET.SubElement(new_r, f"{W}t")
            if piece.startswith(" ") or piece.endswith(" "):
                new_t.attrib[XML_SPACE] = "preserve"
            new_t.text = piece
            p.insert(idx_in_p + seg_i, new_r)

    result: List[Tuple[int, int, ET.Element]] = []
    cur = 0
    for child in p:
        if _local_tag(child) != "r":
            continue
        ts = child.findall(f"{W}t")
        seg_txt = "".join(t.text or "" for t in ts)
        if seg_txt:
            result.append((cur, cur + len(seg_txt), child))
            cur += len(seg_txt)
    return result


def _ensure_rpr(r: ET.Element) -> ET.Element:
    rpr = r.find(f"{W}rPr")
    if rpr is None:
        rpr = ET.Element(f"{W}rPr")
        r.insert(0, rpr)
    return rpr


def _upsert_rpr_child(rpr: ET.Element, local_name: str) -> ET.Element:
    existing = rpr.find(f"{W}{local_name}")
    if existing is not None:
        return existing
    new_el = ET.Element(f"{W}{local_name}")
    target_rank = _RPR_TAG_ORDER.get(local_name, 999)
    insert_pos = len(rpr)
    for idx, ch in enumerate(rpr):
        ch_rank = _RPR_TAG_ORDER.get(_local_tag(ch), 999)
        if ch_rank > target_rank:
            insert_pos = idx
            break
    rpr.insert(insert_pos, new_el)
    return new_el


def set_rpr_font_family(rpr: ET.Element, font_name: str, col_idx: int) -> None:
    """Apply standard font family onto `<w:rPr>/<w:rFonts>`, stripping theme font overrides (including camelCase `csTheme`)."""
    if not font_name:
        return
    rf = _upsert_rpr_child(rpr, "rFonts")
    for theme_attr in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "csTheme", "cstheme"):
        rf.attrib.pop(f"{W}{theme_attr}", None)
    if col_idx == 0:
        rf.attrib[f"{W}ascii"] = font_name
        rf.attrib[f"{W}hAnsi"] = font_name
        rf.attrib[f"{W}eastAsia"] = font_name
        rf.attrib[f"{W}cs"] = font_name
    elif col_idx == 1:
        rf.attrib[f"{W}ascii"] = font_name
        rf.attrib[f"{W}hAnsi"] = font_name
        rf.attrib[f"{W}eastAsia"] = "宋体"
        rf.attrib[f"{W}cs"] = font_name
    else:
        rf.attrib[f"{W}ascii"] = font_name
        rf.attrib[f"{W}hAnsi"] = font_name
        rf.attrib[f"{W}eastAsia"] = font_name
        rf.attrib[f"{W}cs"] = font_name


def set_run_font_family(r: ET.Element, font_name: str, col_idx: int) -> None:
    if not font_name:
        return
    set_rpr_font_family(_ensure_rpr(r), font_name, col_idx)


def set_rpr_font_size(rpr: ET.Element, half_pt_str: str) -> None:
    for tag_name in ("sz", "szCs"):
        el = _upsert_rpr_child(rpr, tag_name)
        el.attrib[f"{W}val"] = half_pt_str


def set_run_font_size(r: ET.Element, half_pt_str: str):
    set_rpr_font_size(_ensure_rpr(r), half_pt_str)


def set_run_bold(r: ET.Element, bold: bool):
    rpr = _ensure_rpr(r)
    for tag_name in ("b", "bCs"):
        el = rpr.find(f"{W}{tag_name}")
        if bold:
            el = _upsert_rpr_child(rpr, tag_name)
            el.attrib.pop(f"{W}val", None)
        else:
            if el is not None:
                rpr.remove(el)


def is_blue_hex(val: str) -> bool:
    v = (val or "").strip().lstrip("#").lower()
    if v == "blue":
        return True
    if len(v) == 6 and all(c in "0123456789abcdef" for c in v):
        r_c = int(v[0:2], 16)
        g_c = int(v[2:4], 16)
        b_c = int(v[4:6], 16)
        return b_c >= 140 and b_c > r_c * 1.4 and b_c >= g_c
    return False


def is_red_hex(val: str) -> bool:
    v = (val or "").strip().lstrip("#").lower()
    if v in ("red", "darkred"):
        return True
    if len(v) == 6 and all(c in "0123456789abcdef" for c in v):
        r_c = int(v[0:2], 16)
        g_c = int(v[2:4], 16)
        b_c = int(v[4:6], 16)
        return r_c >= 150 and r_c > g_c * 1.8 and r_c > b_c * 1.8
    return False


def get_run_color_kind(r: ET.Element) -> str:
    """Return 'blue', 'red', or 'none' for a <w:r>."""
    rpr = r.find(f"{W}rPr")
    if rpr is None:
        return "none"
    c_el = rpr.find(f"{W}color")
    if c_el is None:
        return "none"
    raw = c_el.attrib.get(f"{W}val", "")
    if is_blue_hex(raw):
        return "blue"
    if is_red_hex(raw):
        return "red"
    return "none"


def set_run_color_kind(r: ET.Element, color_kind: str) -> None:
    """Set run color strictly to 'blue' (#0000FF), 'red' (#FF0000), or 'none' (default black/auto)."""
    rpr = _ensure_rpr(r)
    c_el = rpr.find(f"{W}color")
    if color_kind == "blue":
        c_el = _upsert_rpr_child(rpr, "color")
        c_el.attrib.clear()
        c_el.attrib[f"{W}val"] = "0000FF"
    elif color_kind == "red":
        c_el = _upsert_rpr_child(rpr, "color")
        existing_hex = c_el.attrib.get(f"{W}val", "")
        c_el.attrib.clear()
        c_el.attrib[f"{W}val"] = existing_hex.upper() if is_red_hex(existing_hex) else "FF0000"
    else:
        if c_el is not None:
            rpr.remove(c_el)


def set_run_blue(r: ET.Element, blue: bool):
    rpr = _ensure_rpr(r)
    c_el = rpr.find(f"{W}color")
    if blue:
        c_el = _upsert_rpr_child(rpr, "color")
        c_el.attrib.clear()
        c_el.attrib[f"{W}val"] = "0000FF"
    else:
        if c_el is not None and is_blue_hex(c_el.attrib.get(f"{W}val", "")):
            rpr.remove(c_el)


def is_run_blue(r: ET.Element) -> bool:
    return get_run_color_kind(r) == "blue"


def is_run_red(r: ET.Element) -> bool:
    return get_run_color_kind(r) == "red"


def is_run_bold(r: ET.Element) -> bool:
    rpr = r.find(f"{W}rPr")
    if rpr is None:
        return False
    b_el = rpr.find(f"{W}b")
    if b_el is not None:
        return b_el.attrib.get(f"{W}val", "true").lower() not in ("0", "false", "off")
    bcs_el = rpr.find(f"{W}bCs")
    if bcs_el is not None:
        return bcs_el.attrib.get(f"{W}val", "true").lower() not in ("0", "false", "off")
    return False


def get_run_sz_val(r: ET.Element) -> Optional[str]:
    rpr = r.find(f"{W}rPr")
    if rpr is None:
        return None
    sz_el = rpr.find(f"{W}sz")
    if sz_el is None:
        return None
    return sz_el.attrib.get(f"{W}val")


# ---------------- Step 5: Multi-Script Chapter:Verse & Source ('摘自') Citation Detector ----------------

_MULTI_DIGIT_CLASS = (
    r"0-9"
    r"\u0966-\u096f"  # Devanagari ०-९
    r"\u09e6-\u09ef"  # Bengali ০-৯
    r"\u1040-\u1049"  # Myanmar ၀-၉
    r"\u17e0-\u17e9"  # Khmer ០-៩
    r"\u0e50-\u0e59"  # Thai ๐-๙
    r"\u0ed0-\u0ed9"  # Lao ໐-໙
    r"\u0660-\u0669"  # Arabic-Indic ٠-٩
    r"\u06f0-\u06f9"  # Extended Arabic-Indic ۰-۹
)
_ANY_MULTI_DIGIT_RE = re.compile(f"[{_MULTI_DIGIT_CLASS}]")

# Standalone chapter:verse inside (...) / （...） / [...]:
# e.g. '(βλ. Ησαΐας 6:8)', '(Ch. 7:23)', '(Առակներ 10։21)', '(३:१६)', '(7:23)'
_STANDALONE_COLON_VERSE_INNER_RE = re.compile(
    rf"^[^()（）\[\]]*?[^\W\d_][^()（）\[\]]*[:：։]\s*[{_MULTI_DIGIT_CLASS}][{_MULTI_DIGIT_CLASS}~–—\-\.,;\s]{{0,18}}$",
    re.UNICODE,
)
# European comma chapter,verse style e.g. '(Mt 7, 23)', '(1 Kor 13, 4-7)' — requires chapter digits BEFORE comma
_STANDALONE_COMMA_VERSE_INNER_RE = re.compile(
    rf"^[^()（）\[\]]*?[^\W\d_][^()（）\[\]]*?\s*[{_MULTI_DIGIT_CLASS}]{{1,3}}\s*,\s*([{_MULTI_DIGIT_CLASS}]{{1,3}}(?:[~–—\-.\s]+[{_MULTI_DIGIT_CLASS}]{{1,3}})?)\s*$",
    re.UNICODE,
)

# Explicit source-citation prefixes inside (...) / （...） / [...] even without preceding quote
_EXPLICIT_SOURCE_INNER_RE = re.compile(
    r"^(?:摘自|选自|引自|参看|参(?=[《\sA-Za-z\u4e00-\u9fff])|《(?:话|話)"
    r"|(?:cf\.|see|from|βλ\.|πρβλ\.|см\.|zob\.|por\.|vgl\.)\s+\S+"
    r"|[«\"“„]?\s*(?:The\s+Word|La\s+Palabra|A\s+Palavra|La\s+Parole|Das\s+Wort|La\s+Parola|Ο\s+Λόγος|Слово|Słowo|Ny\s+Teny|Neno|พระวจนะ|वचन)\b.*(?:Vol|Tome|Tomo|Bd|Boky|Juz|เล่ม|खंड|τόμ|том|t\.|\d))",
    re.I,
)

_CITATION_KEYWORDS_RE = re.compile(
    r"(?:摘自|选自|引自|vol\.?|bd\.?|tome|tomo|boky|juz\.?|เล่ม|खंड|τόμ\.?|том|ks\.|卷|篇|章|话|話"
    r"|word|wort|palabras?|palavra|parole|слово|słowo|λόγος|พระวจนะ|वचन|[:：։])",
    re.I,
)

_SHORT_RESPONSE_EXCLUSION_RE = re.compile(
    r"^(?:pl|s|yes|no|right|amen|true|false|correct|ok|okay|it\s+is|they\s+are|we\s+do|we\s+cannot|we\s+can"
    r"|mengerti|kami\s+mengerti|kami\s+tahu|benar|betul|amin|ya|tidak|bisa|memang|memang\s+demikian"
    r"|amém|sim|não|certo|vero|evet|hayır|đúng|vâng|oo|hindi|sawa"
    r"|eny|tsia|ndiyo|hapana|la|sí|si|oui|non|ja|nein|да|нет|так|ні|jest|nie|zgadza\s+się|हाँ|नहीं|ใช่|ไม่ใช่"
    r"|是|不是|对|不对|没有|有|能|不能|行|不行|好|明白了|明白|阿们|阿們|实际|不实际|可以|不可以|算|不算|重要|可怕)[.。!！?？\s]*$",
    re.I,
)


def _is_valid_citation_inner(inner_text: str) -> bool:
    s = inner_text.strip()
    if len(s) < 2 or len(s) > 220:
        return False
    # A multi-quote block containing speech + nested source brackets `(Speaker says: “...” (Vol. ...))` is NEVER a single citation,
    # EXCEPT short parenthesized volume/section numbers like Burmese `အတွဲ (၃)` / `(3)` / `(I)` inside a genuine book citation!
    s_no_short_num_parens = re.sub(
        rf"[（(]\s*(?:[{_MULTI_DIGIT_CLASS}IVXLCDM一二三四五六七八九十]{{1,5}})\s*[)）]",
        "",
        s,
    )
    if any(ch in s_no_short_num_parens for ch in ("(", ")", "（", "）")) and sum(
        1 for ch in s if ch in ALL_OUTER_QUOTE_CHARS
    ) >= 2:
        return False
    if _SHORT_RESPONSE_EXCLUSION_RE.match(s):
        return False
    if s.lower() in ("pl", "s", "1", "2", "3", "i", "ii", "iii", "iv"):
        return False
    if _ANY_MULTI_DIGIT_RE.search(s):
        return True
    if len(s) >= 4 and _CITATION_KEYWORDS_RE.search(s):
        return True
    return False


def _is_standalone_bracket_citation_inner(inner_text: str) -> bool:
    s = inner_text.strip()
    if len(s) < 3 or len(s) > 220:
        return False
    if _SHORT_RESPONSE_EXCLUSION_RE.match(s):
        return False
    if _STANDALONE_COLON_VERSE_INNER_RE.match(s):
        return True
    m_comma = _STANDALONE_COMMA_VERSE_INNER_RE.match(s)
    if m_comma:
        verse_part = m_comma.group(1).strip()
        if not re.match(r"^(?:19|20)\d{2}$", verse_part):
            return True
    if _EXPLICIT_SOURCE_INNER_RE.search(s):
        return True
    return False


def _find_balanced_bracket_end(text: str, open_pos: int) -> int:
    """Given `text[open_pos]` in `BRACKET_PAIRS`, return index right AFTER matching closing bracket, or -1."""
    open_br = text[open_pos]
    close_br = BRACKET_PAIRS.get(open_br)
    if not close_br:
        return -1
    depth = 1
    k = open_pos + 1
    n = len(text)
    while k < n and depth > 0:
        if text[k] == open_br:
            depth += 1
        elif text[k] == close_br:
            depth -= 1
        k += 1
    return k if depth == 0 else -1


def find_post_quote_citation_spans(full_text: str) -> List[Tuple[int, int]]:
    """Return sorted, non-overlapping [(start, end), ...] character spans of inline & source citations.

    Supports:
    - Multi-script digits [0-9०-९০-৯၀-၉០-៩๐-๙...] and colons/commas inside (...)/（...）/[...], even if
      preceded by '.' or without any preceding quotation mark (e.g. '(βλ. Ησαΐας 6:8).').
    - Explicit source citations like '（摘自《...》）', '(The Word, Vol. 1...)'.
    - Post-quote citations right after closing quotes (allowing optional '.'/'。' before bracket or '《话・...》').
    - Tortoise-shell brackets '〔...〕' and trailing '——摘自《...》'.
    Strictly keeps trailing external sentence periods (., 。, ։) OUTSIDE the returned span.
    """
    raw_spans: List[Tuple[int, int]] = []
    n = len(full_text)
    i = 0

    while i < n:
        ch = full_text[i]

        # Case A: Tortoise-shell brackets 〔...〕
        if ch == "〔":
            close_idx = full_text.find("〕", i + 1)
            if close_idx != -1 and len(full_text[i + 1 : close_idx].strip()) >= 2:
                raw_spans.append((i, close_idx + 1))
                i = close_idx + 1
                continue

        # Case B: Post-quote bracket or 《话・...》 citation (allowing optional spaces & optional '.'/'。' after quote)
        if ch in CLOSING_QUOTE_CHARS:
            j = i + 1
            while j < n and full_text[j] in " \t\u00a0\u3000":
                j += 1
            j_after_dot = j
            if j_after_dot < n and full_text[j_after_dot] in ".。":
                j_after_dot += 1
                while j_after_dot < n and full_text[j_after_dot] in " \t\u00a0\u3000":
                    j_after_dot += 1

            for cand_j in (j, j_after_dot):
                if cand_j < n and full_text[cand_j] in BRACKET_PAIRS:
                    k = _find_balanced_bracket_end(full_text, cand_j)
                    if k != -1:
                        inner = full_text[cand_j + 1 : k - 1]
                        if _is_valid_citation_inner(inner):
                            raw_spans.append((cand_j, k))
                            # Do NOT jump `i = k` if `inner` itself contains quotes, otherwise nested citations get skipped!
                            i = (cand_j + 1) if any(q in inner for q in CLOSING_QUOTE_CHARS) else k
                            break
            else:
                if j_after_dot < n and full_text[j_after_dot] == "《":
                    end_book = full_text.find("》", j_after_dot + 1)
                    if end_book != -1:
                        book_inner = full_text[j_after_dot + 1 : end_book]
                        if any(tag in book_inner for tag in ("话", "話", "卷", "・", "·")):
                            raw_spans.append((j_after_dot, end_book + 1))
                            i = end_book + 1
                            continue
                i += 1
                continue
            continue

        # Case C: Standalone bracketed chapter:verse / source citation anywhere (even without preceding quote!)
        if ch in BRACKET_PAIRS:
            k = _find_balanced_bracket_end(full_text, i)
            if k != -1:
                inner = full_text[i + 1 : k - 1]
                if _is_standalone_bracket_citation_inner(inner):
                    raw_spans.append((i, k))
                    i = k
                    continue

        i += 1

    # Case D: Trailing '——摘自《...》' or '——《话·...》' at end of paragraph
    m_dash_zh = re.search(r"(?:——|—|--)\s*(?:摘自)?《[^》]{2,120}》\s*$", full_text)
    if m_dash_zh:
        raw_spans.append((m_dash_zh.start(), m_dash_zh.end()))

    if not raw_spans:
        return []

    raw_spans.sort(key=lambda x: (x[0], -(x[1] - x[0])))
    merged: List[Tuple[int, int]] = []
    for s0, s1 in raw_spans:
        if merged and s0 < merged[-1][1]:
            if s1 > merged[-1][1]:
                merged[-1] = (merged[-1][0], s1)
        else:
            merged.append((s0, s1))
    return merged


def extract_paragraph_source_citation_hints(
    p_zh: Optional[ET.Element],
    p_en: Optional[ET.Element],
) -> Dict:
    """Inspect Col 1 & Col 2 BEFORE font-size normalization to detect source citations
    (including runs originally marked w:sz='21', '摘自', '《话...》', '(The Word, ...)', '(from ...)').

    Returns:
      {
        "whole_para_citation": bool,
        "whole_para_blue": bool,
        "trailing_citation": bool,
        "trailing_blue": bool,
        "post_quote_ratios": List[Tuple[float, bool]],  # (rel_pos_in_en_or_zh, is_blue)
      }
    """
    info = {
        "whole_para_citation": False,
        "whole_para_blue": False,
        "trailing_citation": False,
        "trailing_blue": False,
        "post_quote_ratios": [],
    }

    zh_txt = _get_p_text(p_zh) if p_zh is not None else ""
    en_txt = _get_p_text(p_en) if p_en is not None else ""

    def _collect_sz21_and_color(p_el: Optional[ET.Element], full_len: int):
        if p_el is None or full_len == 0:
            return [False] * full_len, [False] * full_len
        is_21 = [False] * full_len
        is_bl = [False] * full_len
        pos = 0
        for r in p_el.findall(f"{W}r"):
            seg = "".join(t.text or "" for t in r.findall(f"{W}t"))
            if not seg:
                continue
            sz_v = get_run_sz_val(r)
            bl_v = is_run_blue(r)
            end_p = min(full_len, pos + len(seg))
            for k in range(pos, end_p):
                if sz_v == "21":
                    is_21[k] = True
                if bl_v:
                    is_bl[k] = True
            pos = end_p
        return is_21, is_bl

    zh_21, zh_bl = _collect_sz21_and_color(p_zh, len(zh_txt))
    en_21, en_bl = _collect_sz21_and_color(p_en, len(en_txt))

    # 1. Check whole-paragraph standalone source line (e.g. '——摘自《卷一·第一章》' or all sz=21 source)
    zh_strip = zh_txt.strip()
    en_strip = en_txt.strip()
    if zh_strip and len(zh_strip) <= 160:
        zh_non_ws = [k for k, c in enumerate(zh_txt) if not c.isspace()]
        all_zh_21 = bool(zh_non_ws) and all(zh_21[k] for k in zh_non_ws)
        if re.match(r"^(?:——|—|--)?\s*(?:[（(\[])?\s*摘自《.+》[)）\]]?\s*$", zh_strip) or (
            all_zh_21 and ("摘自" in zh_strip or "《话" in zh_strip or "《話" in zh_strip)
        ):
            en_non_ws = [k for k, c in enumerate(en_txt) if not c.isspace()]
            whole_bl = (any(en_bl[k] for k in en_non_ws) if en_non_ws else any(zh_bl[k] for k in zh_non_ws))
            info["whole_para_citation"] = True
            info["whole_para_blue"] = whole_bl
            return info

    # 2. Check trailing citation at the end of Col 1 or Col 2
    trailing_hit = False
    trailing_blue_val = False

    # Check Col 2 trailing bracket or sz=21 tail
    if en_strip:
        en_spans = find_post_quote_citation_spans(en_txt)
        # Also check any trailing balanced (...) / [...] at end of en_txt whose runs have sz=21 or 'from '/'The Word'
        en_rstripped = en_txt.rstrip(" \t\u00a0\u3000.。")
        if en_rstripped and en_rstripped[-1] in CLOSING_TO_OPENING_BRACKET:
            close_ch = en_rstripped[-1]
            open_ch = CLOSING_TO_OPENING_BRACKET[close_ch]
            depth = 1
            p_idx = len(en_rstripped) - 2
            while p_idx >= 0 and depth > 0:
                if en_rstripped[p_idx] == close_ch:
                    depth += 1
                elif en_rstripped[p_idx] == open_ch:
                    depth -= 1
                p_idx -= 1
            if depth == 0:
                b_s = p_idx + 1
                b_e = len(en_rstripped)
                inner_en = en_txt[b_s + 1 : b_e - 1].strip()
                has_21_in_br = any(en_21[k] for k in range(b_s, b_e) if not en_txt[k].isspace())
                looks_source = bool(
                    re.search(r"\b(?:The\s+Word|Vol\.\s*\d|Chapter\s+\d|Appears\s+in\s+the\s+Flesh)\b|^from\s+", inner_en, re.I)
                )
                if (has_21_in_br or looks_source or (b_s, b_e) in en_spans) and not _SHORT_RESPONSE_EXCLUSION_RE.match(inner_en) and len(inner_en) >= 3:
                    trailing_hit = True
                    trailing_blue_val = any(en_bl[k] for k in range(b_s, b_e) if not en_txt[k].isspace())

        for s0, s1 in en_spans:
            sp_bl = any(en_bl[k] for k in range(s0, s1) if not en_txt[k].isspace())
            if s1 >= len(en_txt.rstrip(" \t\u00a0\u3000.。")):
                trailing_hit = True
                trailing_blue_val = sp_bl
            else:
                info["post_quote_ratios"].append(((s0 + s1) / (2.0 * max(1, len(en_txt))), sp_bl))

    # Check Col 1 trailing '（摘自...）' / '《话・...》' / sz=21 tail
    if zh_strip:
        m_zh_tail = re.search(
            r"(?:[（(\[]\s*(?:摘自|选自|引自)?《?[^()（）\[\]]{2,150}》?\s*[)）\]]|(?:——|—|--)?\s*(?:摘自)?《(?:话|話)[^》]{2,150}》)[.。]?\s*$",
            zh_txt,
        )
        if m_zh_tail:
            s0, s1 = m_zh_tail.start(), m_zh_tail.end()
            seg_zh = zh_txt[s0:s1].strip(" .。()（）[]")
            has_zh_21 = any(zh_21[k] for k in range(s0, s1) if not zh_txt[k].isspace())
            if ("摘自" in seg_zh or "《话" in zh_txt[s0:s1] or "《話" in zh_txt[s0:s1] or has_zh_21) and not _SHORT_RESPONSE_EXCLUSION_RE.match(seg_zh):
                if not trailing_hit:
                    trailing_hit = True
                    # Prefer Col 2's color at paragraph tail if Col 2 exists, else Col 1's color
                    if en_txt.strip():
                        tail_start_en = max(0, len(en_txt) - 40)
                        trailing_blue_val = any(en_bl[k] for k in range(tail_start_en, len(en_txt)) if not en_txt[k].isspace())
                    else:
                        trailing_blue_val = any(zh_bl[k] for k in range(s0, s1) if not zh_txt[k].isspace())

        if not info["post_quote_ratios"]:
            for s0, s1 in find_post_quote_citation_spans(zh_txt):
                if s1 < len(zh_txt.rstrip(" \t\u00a0\u3000.。")):
                    sp_bl = any(zh_bl[k] for k in range(s0, s1) if not zh_txt[k].isspace())
                    info["post_quote_ratios"].append(((s0 + s1) / (2.0 * max(1, len(zh_txt))), sp_bl))

    info["trailing_citation"] = trailing_hit
    info["trailing_blue"] = trailing_blue_val
    return info


def find_col3_citation_spans_with_hints(
    fl_txt: str,
    hints: Optional[Dict] = None,
) -> List[Tuple[int, int, Optional[bool]]]:
    """Return [(start, end, override_blue_or_None), ...] citation spans in Col 3 `fl_txt`."""
    if not fl_txt:
        return []

    if hints and hints.get("whole_para_citation"):
        return [(0, len(fl_txt), bool(hints.get("whole_para_blue", False)))]

    base_spans = find_post_quote_citation_spans(fl_txt)
    out_map: Dict[Tuple[int, int], Optional[bool]] = {(s0, s1): None for s0, s1 in base_spans}

    if hints:
        # 1. Trailing source citation from Col 1 / Col 2 -> match trailing balanced (...) / （...） / [...] in Col 3
        if hints.get("trailing_citation"):
            t_blue = bool(hints.get("trailing_blue", False))
            rstripped = fl_txt.rstrip(" \t\u00a0\u3000.。։।॥")
            matched_tail: Optional[Tuple[int, int]] = None
            if rstripped and rstripped[-1] in CLOSING_TO_OPENING_BRACKET:
                close_ch = rstripped[-1]
                open_ch = CLOSING_TO_OPENING_BRACKET[close_ch]
                depth = 1
                p_idx = len(rstripped) - 2
                while p_idx >= 0 and depth > 0:
                    if rstripped[p_idx] == close_ch:
                        depth += 1
                    elif rstripped[p_idx] == open_ch:
                        depth -= 1
                    p_idx -= 1
                if depth == 0:
                    b_s = p_idx + 1
                    b_e = len(rstripped)
                    inner = fl_txt[b_s + 1 : b_e - 1].strip()
                    if len(inner) >= 3 and not _SHORT_RESPONSE_EXCLUSION_RE.match(inner):
                        matched_tail = (b_s, b_e)
            if matched_tail is not None:
                out_map[matched_tail] = t_blue
            else:
                # Check if base_spans already had a span near the very end and attach t_blue
                for s0, s1 in list(out_map.keys()):
                    if s1 >= len(rstripped) - 2:
                        out_map[(s0, s1)] = t_blue

        # 2. Mid-paragraph post-quote source citations from Col 1 / Col 2 (even when Col 3 book title has no digits)
        pq_ratios: List[Tuple[float, bool]] = hints.get("post_quote_ratios") or []
        if pq_ratios:
            n = len(fl_txt)
            cand_pq_brackets: List[Tuple[int, int]] = []
            idx = 0
            while idx < n:
                if fl_txt[idx] in CLOSING_QUOTE_CHARS:
                    j = idx + 1
                    while j < n and fl_txt[j] in " \t\u00a0\u3000.。":
                        j += 1
                    if j < n and fl_txt[j] in BRACKET_PAIRS:
                        k = _find_balanced_bracket_end(fl_txt, j)
                        if k != -1:
                            inner = fl_txt[j + 1 : k - 1].strip()
                            if 5 <= len(inner) <= 220 and not _SHORT_RESPONSE_EXCLUSION_RE.match(inner) and not (
                                any(ch in inner for ch in ("(", ")", "（", "）")) and sum(1 for ch in inner if ch in ALL_OUTER_QUOTE_CHARS) >= 2
                            ):
                                cand_pq_brackets.append((j, k))
                                idx = k
                                continue
                idx += 1

            for ratio, pq_blue in pq_ratios:
                best_br = None
                best_dist = 0.38
                for b_s, b_e in cand_pq_brackets:
                    b_ratio = (b_s + b_e) / (2.0 * max(1, n))
                    dist = abs(b_ratio - ratio)
                    if dist < best_dist:
                        best_dist = dist
                        best_br = (b_s, b_e)
                if best_br is not None:
                    out_map[best_br] = pq_blue

    # Merge overlapping intervals
    items = sorted(out_map.items(), key=lambda kv: (kv[0][0], -(kv[0][1] - kv[0][0])))
    merged: List[Tuple[int, int, Optional[bool]]] = []
    for (s0, s1), bl_override in items:
        if merged and s0 < merged[-1][1]:
            prev_s0, prev_s1, prev_bl = merged[-1]
            merged[-1] = (prev_s0, max(prev_s1, s1), bl_override if bl_override is not None else prev_bl)
        else:
            merged.append((s0, s1, bl_override))
    return merged


# ---------------- Step 6: Decoupled Col 3 Blue, Red & Bold Synchronization ----------------

def _extract_char_styles(p: ET.Element, include_red: bool = True) -> Tuple[str, List[str], List[bool]]:
    """Return `(full_text, char_color_list, char_bold_list)` where color is 'blue' | 'red' | 'none'."""
    chunks: List[str] = []
    colors: List[str] = []
    bolds: List[bool] = []
    for r in p.findall(f"{W}r"):
        seg = "".join(t.text or "" for t in r.findall(f"{W}t"))
        if not seg:
            continue
        ck = get_run_color_kind(r)
        if ck == "red" and not include_red:
            ck = "none"
        bd = is_run_bold(r)
        chunks.append(seg)
        colors.extend([ck] * len(seg))
        bolds.extend([bd] * len(seg))
    return "".join(chunks), colors, bolds


def _compress_style_segments(text: str, colors: List[str], bolds: List[bool], start: int = 0) -> List[Tuple[str, str, bool]]:
    """Compress per-char arrays from `start` into contiguous `(substr, color_kind, is_bold)` segments."""
    segs: List[Tuple[str, str, bool]] = []
    n = len(text)
    if start >= n:
        return segs
    cur_s = start
    cur_c = colors[start]
    cur_b = bolds[start]
    for i in range(start + 1, n):
        if colors[i] != cur_c or bolds[i] != cur_b:
            segs.append((text[cur_s:i], cur_c, cur_b))
            cur_s = i
            cur_c = colors[i]
            cur_b = bolds[i]
    segs.append((text[cur_s:n], cur_c, cur_b))
    return segs


def _is_followed_by_post_quote_citation(text: str, after_idx: int) -> bool:
    """Detect if `text[after_idx:]` immediately begins a post-quote citation like `(الكلمة، ج. 1...)`, `(The Word...)`, `——《话...`."""
    tail = text[after_idx : after_idx + 90].lstrip()
    if not tail:
        return False
    if tail[0] in "([（【—–-《":
        cits = find_post_quote_citation_spans(text[max(0, after_idx - 2) : min(len(text), after_idx + 220)])
        if cits and cits[0][0] <= 8:
            return True
        if re.match(r"^[\(\[（【]\s*(?:الكلمة|The\s+Word|话[・·]|Vol\.|ج\.)", tail, re.IGNORECASE):
            return True
    return False


def find_top_level_quotes(
    text: str,
    start: int = 0,
    exclude_citation_quotes: bool = True,
) -> List[Tuple[int, int, int, int]]:
    """Find top-level quotation spans in `text[start:]` -> `[(open_idx, inner_start, inner_end, close_end), ...]`.
    Supports “...”, «...», „...“ / „...”, 「...」, and nested straight "..." (including Arabic merged end-quotes before citations).
    When `exclude_citation_quotes=True` (default), excludes book/article title quotes nested strictly inside post-quote
    source citation brackets like Greek `(«Ο Λόγος», τόμ. 1: «Η εμφάνιση...»)` or Burmese `(နှုတ်ကပတ်တော်၊ အတွဲ (၃)၊ “...”)`.
    """
    QUOTE_OPEN_TO_CLOSERS = {
        "“": ("”",),
        "«": ("»",),
        "„": ("“", "”"),
        "「": ("」",),
        '"': ('"',),
    }
    spans: List[Tuple[int, int, int, int]] = []
    n = len(text)
    i = max(0, start)
    while i < n:
        ch = text[i]
        if ch in QUOTE_OPEN_TO_CLOSERS:
            closers = QUOTE_OPEN_TO_CLOSERS[ch]
            if ch == '"':
                prev_c = text[i - 1] if i > 0 else ""
                next_c = text[i + 1] if i + 1 < n else ""
                if i > 0 and prev_c not in _OPEN_CONTEXT_CHARS and next_c in " \t\n\r.,!?;:،؛؟)]}":
                    i += 1
                    continue
                depth = 1
                k = i + 1
                while k < n and depth > 0:
                    if text[k] == '"':
                        pk = text[k - 1] if k > 0 else ""
                        nk = text[k + 1] if k + 1 < n else ""
                        is_open_k = (pk in _OPEN_CONTEXT_CHARS) and bool(nk and not nk.isspace())
                        if is_open_k:
                            depth += 1
                        else:
                            depth -= 1
                            if depth > 0 and _is_followed_by_post_quote_citation(text, k + 1):
                                depth = 0
                            if depth == 0:
                                break
                    k += 1
                if k < n and depth == 0:
                    spans.append((i, i + 1, k, k + 1))
                    i = k + 1
                    continue
                close_pos = text.find('"', i + 1)
                if close_pos != -1:
                    spans.append((i, i + 1, close_pos, close_pos + 1))
                    i = close_pos + 1
                    continue
            else:
                depth = 1
                k = i + 1
                while k < n and depth > 0:
                    if text[k] == ch and ch not in closers:
                        depth += 1
                    elif text[k] in closers:
                        depth -= 1
                        if depth > 0 and _is_followed_by_post_quote_citation(text, k + 1):
                            depth = 0
                        if depth == 0:
                            break
                    k += 1
                if k < n and depth == 0:
                    spans.append((i, i + 1, k, k + 1))
                    i = k + 1
                    continue
                if ch == "“":
                    # Fallback when translator opened with `“` and closed with straight `"`
                    fb_close = text.find('"', i + 1)
                    next_open = text.find("“", i + 1)
                    if fb_close != -1 and (next_open == -1 or fb_close < next_open):
                        spans.append((i, i + 1, fb_close, fb_close + 1))
                        i = fb_close + 1
                        continue
        i += 1

    if exclude_citation_quotes and spans:
        cit_spans = find_post_quote_citation_spans(text)
        if cit_spans:
            spans = [
                q for q in spans
                if not any(cs < q[0] and q[3] <= ce for cs, ce in cit_spans)
            ]
    return spans


def _detect_leading_styled_prefix(
    en_txt: str,
    en_colors: List[str],
    en_bolds: List[bool],
    fl_txt: str,
) -> Optional[Tuple[int, int, str, bool]]:
    """Detect leading styled prefix in Col 2 (e.g. 'Question 10:', 'Answer:', '1.', 'I.') and match in Col 3.

    Returns `(en_pfx_end, fl_pfx_end, pfx_color, pfx_bold)` or None.
    """
    n_en = len(en_txt)
    if n_en == 0 or not fl_txt.strip():
        return None

    i0 = 0
    while i0 < n_en and en_txt[i0].isspace():
        i0 += 1
    if i0 >= n_en:
        return None

    c0, b0 = en_colors[i0], en_bolds[i0]
    if c0 == "none" and not b0:
        return None

    # Walk contiguous non-plain prefix in en_txt (allowing spaces inside 'Question 10:')
    i_end = i0
    while i_end < n_en:
        if en_txt[i_end].isspace():
            # Peek next non-space char
            pk = i_end
            while pk < n_en and en_txt[pk].isspace():
                pk += 1
            if pk < n_en and (en_colors[pk], en_bolds[pk]) == (c0, b0) and (pk - i0) <= 45:
                i_end = pk
                continue
            break
        if (en_colors[i_end], en_bolds[i_end]) == (c0, b0):
            i_end += 1
        elif en_txt[i_end] in COLON_CHARS and i_end > i0:
            # Include trailing colon even if colon had blue-only or plain style right after bold 'Question 10'
            i_end += 1
            break
        else:
            break

    if i_end >= n_en:
        return None  # Whole paragraph styled -> handled by whole-paragraph branch

    # Verify a distinct style (plain or differently styled body, e.g. `<BL>Question 1:</BL> <BD>When we...</BD>`) follows the prefix in Col 2
    probe = i_end
    while probe < n_en and en_txt[probe].isspace():
        probe += 1
    if probe >= n_en or (en_colors[probe], en_bolds[probe]) == (c0, b0):
        return None

    pfx_str = en_txt[i0:i_end].strip()
    if not pfx_str or len(pfx_str) > 48:
        return None

    # Pattern A: Colon prefix ('Question 10:', 'Q10:', 'Answer:', 'Item 1:', etc. — including Burmese hyphen-colon `အဖြေ- ` / `မေးခွန်း ၁၁- `)
    if pfx_str.endswith(tuple(COLON_CHARS)) or re.match(
        rf"^(?:Question|Q|Answer|A|Problem|Item)\s*\d*\s*[.{_COLON_RE_CLASS}\-–—]?$", pfx_str, re.I
    ):
        # Multi-script colon (incl. Khmer `៖` U+17D6) so `សំណួរទី៣៖` / `ចម្លើយ៖` is captured INCLUDING its colon
        m_fl_colon = re.match(rf"^(\s*[^{_COLON_RE_CLASS}\n]{{1,60}}[{_COLON_RE_CLASS}])", fl_txt)
        if m_fl_colon:
            return i_end, m_fl_colon.end(1), c0, b0
        m_fl_dash = re.match(
            rf"^(\s*[^\n{_COLON_RE_CLASS}\-–—]{{1,36}}(?:[-–—](?=\s)|(?<=[\u1000-\u109f\u1780-\u17ff])[-–—]))",
            fl_txt,
        )
        if m_fl_dash:
            return i_end, m_fl_dash.end(1), c0, b0
        m_fl_num_dot = re.match(rf"^(\s*[^\d\n]{{0,35}}[{_MULTI_DIGIT_CLASS}]+\s*[.．])", fl_txt)
        if m_fl_num_dot:
            return i_end, m_fl_num_dot.end(1), c0, b0
        return None

    # Pattern B: Bare numbered / Roman / parenthesized subheading marker ('1.', 'I.', '(1)', '（一）')
    if re.match(r"^(?:[IVXLCDM]+\.|[0-9]+[.)]|[（(][0-9一二三四五六七八九十]+[)）])$", pfx_str):
        m_fl_mk = re.match(
            rf"^(\s*(?:[IVXLCDM]+[．.]|[{_MULTI_DIGIT_CLASS}]+[．.)]|[（(][^()（）\n]{{1,8}}[)）]))",
            fl_txt,
        )
        if m_fl_mk:
            return i_end, m_fl_mk.end(1), c0, b0

    return None


def _extract_pre_quote_introducer_style(
    en_txt: str,
    en_colors: List[str],
    en_bolds: List[bool],
    s0: int,
    s1: int,
) -> Optional[Tuple[str, bool, int]]:
    """
    Detect a 2-state pre-quote gap where plain narrative is followed immediately by a styled
    quote-introducer ending right at the opening quote (e.g. `... Earlier, <BL>the speaker said:</BL> `).
    Returns `(intro_col, intro_bold, en_intro_word_count)` if matched, else None.
    """
    non_ws = [k for k in range(s0, s1) if not en_txt[k].isspace()]
    if len(non_ws) < 2:
        return None

    # Walk transitions across non-whitespace chars in [s0, s1)
    runs: List[Tuple[str, bool, int, int]] = []
    for k in non_ws:
        ck = "blue" if en_colors[k] == "blue" else "none"
        bd = bool(en_bolds[k])
        if not runs or (runs[-1][0], runs[-1][1]) != (ck, bd):
            runs.append((ck, bd, k, k + 1))
        else:
            runs[-1] = (ck, bd, runs[-1][2], k + 1)

    if len(runs) == 2 and runs[0][0] == "none" and not runs[0][1]:
        intro_col, intro_bd, i_s, i_e = runs[1]
        en_intro_str = en_txt[i_s:i_e].strip()
        w_cnt = max(1, len(en_intro_str.split()))
        return intro_col, intro_bd, w_cnt
    return None


def _apply_fl_pre_quote_introducer(
    fl_txt: str,
    s0: int,
    s1: int,
    intro_col: str,
    intro_bd: bool,
    en_intro_words: int,
    out_colors: List[str],
    out_bolds: List[bool],
    preserve_fl_red: List[bool],
) -> None:
    """
    In Col 3 gap `[s0, s1)` right before an opening quote, keep leading narrative plain and apply
    `(intro_col, intro_bd)` ONLY to the trailing quote-introducer clause (e.g. `प्रभु यीशु ने कहा था : `).
    """
    # 1. Initialize entire gap to plain
    for k in range(s0, s1):
        out_colors[k] = "red" if preserve_fl_red[k] else "none"
        out_bolds[k] = False

    gap_sub = fl_txt[s0:s1]
    if not gap_sub.strip():
        return

    # Strip trailing colon / dash / spaces at the very end when searching for preceding clause boundary
    trimmed_end = len(gap_sub.rstrip())
    body_end = trimmed_end
    while body_end > 0 and gap_sub[body_end - 1] in COLON_CHARS + "—–-,， ":
        body_end -= 1

    # Prefer last sentence/clause boundary before the introducer (e.g. `,` / Greek `;`/`;`/`·` / Myanmar `။`/`၊` / Khmer `។`)
    boundary_chars = "।.?!;;··।？！；。，,)）။၊។៕\n"
    last_brk = -1
    for idx in range(body_end - 1, -1, -1):
        if gap_sub[idx] in boundary_chars:
            last_brk = idx
            break

    if last_brk != -1:
        cand_rel = last_brk + 1
        while cand_rel < len(gap_sub) and gap_sub[cand_rel].isspace():
            cand_rel += 1
        # Sanity check: ensure trailing clause isn't abnormally tiny or empty
        if cand_rel < trimmed_end:
            intro_start = s0 + cand_rel
        else:
            intro_start = s0
    else:
        # Space-delimited or proportional fallback at tail of gap
        words = list(re.finditer(r"\S+", gap_sub[:trimmed_end]))
        if len(words) > en_intro_words + 1:
            take_n = min(len(words), max(2, round(en_intro_words * 1.25)))
            intro_start = s0 + words[-take_n].start()
        else:
            intro_start = s0 + (len(gap_sub) - len(gap_sub.lstrip()))

    b_end = s0 + trimmed_end
    for k in range(intro_start, s1):
        out_colors[k] = intro_col
        out_bolds[k] = bool(intro_bd and not fl_txt[k].isspace() and k < b_end)


def _is_word_char(ch: str) -> bool:
    return bool(ch) and (ch.isalnum() or unicodedata.category(ch)[0] in ("L", "M", "N"))


def _find_all_post_quote_citations_inclusive(
    text: str,
    quotes: List[Tuple[int, int, int, int]],
    require_valid_citation: bool = False,
) -> List[Tuple[int, int]]:
    """Union `find_post_quote_citation_spans` with any balanced `(...)`/`（...）`/`[...]` immediately after a closing quote."""
    spans = list(find_post_quote_citation_spans(text))
    n = len(text)
    for _, _, _, fqc in quotes:
        j = fqc
        while j < n and text[j] in " \t\u00a0\u3000.。":
            j += 1
        if j < n and 0 <= j - fqc <= 4 and text[j] in BRACKET_PAIRS:
            k = _find_balanced_bracket_end(text, j)
            if k != -1:
                inner = text[j + 1 : k - 1].strip()
                if len(inner) >= 4 and not _SHORT_RESPONSE_EXCLUSION_RE.match(inner):
                    if not require_valid_citation or _is_valid_citation_inner(inner):
                        spans.append((fqc, k))
    return spans


def _match_quote_pairs_monotonic(
    en_txt: str,
    en_start: int,
    en_quotes: List[Tuple[int, int, int, int]],
    fl_txt: str,
    fl_start: int,
    fl_quotes: List[Tuple[int, int, int, int]],
    en_end: Optional[int] = None,
    fl_end: Optional[int] = None,
) -> List[Tuple[int, int]]:
    """
    Monotonically pair top-level quotes in `en_txt[en_start:en_end]` with `fl_txt[fl_start:fl_end]`.
    Supports both equal quote counts (`len(en_quotes) == len(fl_quotes)`) AND unequal quote counts
    (via sequence-alignment DP on relative position, relative span length, and terminal punctuation).
    """
    e_hi = len(en_txt) if en_end is None else min(len(en_txt), en_end)
    f_hi = len(fl_txt) if fl_end is None else min(len(fl_txt), fl_end)
    eqs = [(idx, q) for idx, q in enumerate(en_quotes) if en_start <= q[0] and q[3] <= e_hi]
    fqs = [(idx, q) for idx, q in enumerate(fl_quotes) if fl_start <= q[0] and q[3] <= f_hi]
    m = len(eqs)
    k = len(fqs)
    if m == 0 or k == 0:
        return []

    en_len = max(1, e_hi - en_start)
    fl_len = max(1, f_hi - fl_start)
    max_total = max(en_len, fl_len)

    if m == k:
        if max_total <= 360:
            return [(eqs[i][0], fqs[i][0]) for i in range(m)]
        all_close = True
        for i in range(m):
            _, (eo, _, _, ec) = eqs[i]
            _, (fo, _, _, fc) = fqs[i]
            mid_e = (((eo + ec) / 2.0) - en_start) / en_len
            mid_f = (((fo + fc) / 2.0) - fl_start) / fl_len
            if abs(mid_e - mid_f) > 0.45:
                all_close = False
                break
        if all_close:
            return [(eqs[i][0], fqs[i][0]) for i in range(m)]

    max_pos_diff = 0.60 if max_total <= 360 else 0.35
    gains: List[List[float]] = [[-1e9] * k for _ in range(m)]
    for i in range(m):
        _, (eo, eis, eie, ec) = eqs[i]
        mid_e = (((eo + ec) / 2.0) - en_start) / en_len
        frac_e = max(0.005, (eie - eis) / en_len)
        e_tail = en_txt[eis:eie].rstrip()[-1:]
        for j in range(k):
            _, (fo, fis, fie, fc) = fqs[j]
            mid_f = (((fo + fc) / 2.0) - fl_start) / fl_len
            pos_diff = abs(mid_e - mid_f)
            if pos_diff > max_pos_diff:
                continue
            frac_f = max(0.005, (fie - fis) / fl_len)
            size_ratio = min(frac_e, frac_f) / max(frac_e, frac_f)
            if size_ratio < 0.14 and abs((eie - eis) - (fie - fis)) > 35:
                continue
            f_tail = fl_txt[fis:fie].rstrip()[-1:]
            punct_bonus = 0.0
            if (e_tail in "?？" and f_tail in "?？;;") or (e_tail in "!！" and f_tail in "!！"):
                punct_bonus = 0.15
            g = 1.0 - 1.6 * pos_diff + 0.35 * size_ratio + punct_bonus
            if g >= 0.25:
                gains[i][j] = g

    dp: List[List[float]] = [[0.0] * (k + 1) for _ in range(m + 1)]
    choice: List[List[int]] = [[0] * (k + 1) for _ in range(m + 1)]  # 1: pair, 2: skip i, 3: skip j
    for i in range(m - 1, -1, -1):
        for j in range(k - 1, -1, -1):
            best = dp[i + 1][j]
            ch_code = 2
            if dp[i][j + 1] > best:
                best = dp[i][j + 1]
                ch_code = 3
            if gains[i][j] > 0.0 and gains[i][j] + dp[i + 1][j + 1] > best + 1e-9:
                best = gains[i][j] + dp[i + 1][j + 1]
                ch_code = 1
            dp[i][j] = best
            choice[i][j] = ch_code

    pairs: List[Tuple[int, int]] = []
    ci, cj = 0, 0
    while ci < m and cj < k:
        c = choice[ci][cj]
        if c == 1:
            pairs.append((eqs[ci][0], fqs[cj][0]))
            ci += 1
            cj += 1
        elif c == 2:
            ci += 1
        else:
            cj += 1
    return pairs


def _inspect_en_quote_style(
    en_txt: str,
    en_cols: List[str],
    en_bds: List[bool],
    eq_open: int,
    eq_in_s: int,
    eq_in_e: int,
    eq_close: int,
) -> Tuple[str, str, bool, str]:
    """
    Inspect the style inside an English quote `[eq_in_s, eq_in_e)`.
    Returns `(mode, inner_col, inner_bd, outer_col)` where `mode` is `'uniform'` or `'mixed'`.
    """
    word_styles = [
        ("blue" if en_cols[k] == "blue" else "none", bool(en_bds[k]))
        for k in range(eq_in_s, eq_in_e)
        if _is_word_char(en_txt[k])
    ]
    if not word_styles:
        word_styles = [
            ("blue" if en_cols[k] == "blue" else "none", bool(en_bds[k]))
            for k in range(eq_in_s, eq_in_e)
            if not en_txt[k].isspace()
        ]
    if not word_styles:
        outer_c = "blue" if (en_cols[eq_open] == "blue" or en_cols[eq_close - 1] == "blue") else "none"
        return ("uniform", "none", False, outer_c)
    distinct = set(word_styles)
    if len(distinct) == 1:
        in_col, in_bd = next(iter(distinct))
        outer_c = "blue" if (in_col == "blue" or en_cols[eq_open] == "blue" or en_cols[eq_close - 1] == "blue") else "none"
        return ("uniform", in_col, in_bd, outer_c)
    outer_c = "blue" if (en_cols[eq_open] == "blue" and en_cols[eq_close - 1] == "blue") else "none"
    return ("mixed", "none", False, outer_c)


def _get_word_separated_true_runs(
    flags: List[bool],
    text: str,
    start: int = 0,
    end: Optional[int] = None,
) -> List[Tuple[int, int]]:
    """
    Group styled (`flags[i] == True`) word characters into distinct semantic runs separated ONLY when
    at least one unstyled (`flags[i] == False`) word character intervenes.
    """
    hi = len(text) if end is None else min(len(text), end)
    runs: List[Tuple[int, int]] = []
    cur_s: Optional[int] = None
    last_e = start
    for i in range(max(0, start), hi):
        if not _is_word_char(text[i]):
            continue
        if flags[i]:
            if cur_s is None:
                cur_s = i
                while cur_s > start and flags[cur_s - 1] and text[cur_s - 1] in ALL_OUTER_QUOTE_CHARS:
                    cur_s -= 1
            last_e = i + 1
            # Absorb trailing styled punctuation INCLUDING multi-script marks (Khmer `៖`/`។`, Myanmar `။`, Hindi `।`, ...)
            while last_e < hi and flags[last_e] and (text[last_e] in ALL_OUTER_QUOTE_CHARS or text[last_e] in TRAILING_RUN_PUNCT_CHARS):
                last_e += 1
        else:
            if cur_s is not None:
                runs.append((cur_s, last_e))
                cur_s = None
    if cur_s is not None:
        runs.append((cur_s, last_e))
    return runs


def _compress_word_merged_style_segments(
    text: str,
    colors: List[str],
    bolds: List[bool],
    start: int = 0,
    end: Optional[int] = None,
) -> List[Tuple[str, str, bool]]:
    """
    Compress per-character `(color, bold)` arrays on `text[start:end]` while absorbing 0-word
    punctuation/quote-mark style transitions (such as `<BL>“</BL><BB>bless you greatly.</BB><BL>”</BL>`)
    into their adjacent styled word segment so 0-word quote marks are NEVER aligned as standalone spans!
    """
    hi = len(text) if end is None else min(len(text), end)
    if start >= hi:
        return []
    raw = _compress_style_segments(text[:hi], colors[:hi], bolds[:hi], start=start)
    if not raw:
        return []

    items = [[s, c, b] for s, c, b in raw]

    # Pass 1: Attach leading 0-word styled punctuation/quote (e.g. `<BL>“</BL>`) onto following same-color word span
    i = 0
    while i < len(items) - 1:
        s_txt, ck, bd = items[i]
        has_w = any(_is_word_char(ch) for ch in s_txt)
        if not has_w and (ck != "none" or bd):
            nxt_txt, nxt_ck, nxt_bd = items[i + 1]
            nxt_has_w = any(_is_word_char(ch) for ch in nxt_txt)
            if nxt_has_w and ((ck != "none" and ck == nxt_ck) or (ck == "none" and bd and nxt_bd)):
                items[i + 1][0] = s_txt + nxt_txt
                items.pop(i)
                continue
        i += 1

    # Pass 2: Attach trailing 0-word styled punctuation/quote (e.g. `<BL>”</BL>` / `<BL>”,</BL>`) onto preceding same-color word span
    i = 1
    while i < len(items):
        s_txt, ck, bd = items[i]
        has_w = any(_is_word_char(ch) for ch in s_txt)
        if not has_w and (ck != "none" or bd):
            prv_txt, prv_ck, prv_bd = items[i - 1]
            prv_has_w = any(_is_word_char(ch) for ch in prv_txt)
            if prv_has_w and ((ck != "none" and ck == prv_ck) or (ck == "none" and bd and prv_bd)):
                items[i - 1][0] = prv_txt + s_txt
                items.pop(i)
                continue
        i += 1

    # Pass 3: Clear any orphaned 0-word styled punctuation/whitespace glitch with no adjacent styled word
    for it in items:
        if (it[1] != "none" or it[2]) and not any(_is_word_char(ch) for ch in it[0]):
            it[1] = "none"
            it[2] = False

    # Coalesce adjacent identical `(ck, bd)` segments
    merged: List[Tuple[str, str, bool]] = []
    for s_txt, ck, bd in items:
        if not s_txt:
            continue
        if merged and merged[-1][1] == ck and merged[-1][2] == bd:
            merged[-1] = (merged[-1][0] + s_txt, ck, bd)
        else:
            merged.append((s_txt, ck, bd))
    return merged


def _col3_existing_violates_quote_bounds(
    en_txt: str,
    en_cols: List[str],
    en_bds: List[bool],
    en_start: int,
    fl_txt: str,
    fl_start: int,
    work_cols: List[str],
    work_bds: List[bool],
    en_end: Optional[int] = None,
    fl_end: Optional[int] = None,
) -> bool:
    """Return True if Col 3's existing blue/bold bleeds outside quotes or only partially covers inner quotes."""
    e_hi = len(en_txt) if en_end is None else min(len(en_txt), en_end)
    f_hi = len(fl_txt) if fl_end is None else min(len(fl_txt), fl_end)
    en_qs = [q for q in find_top_level_quotes(en_txt, start=en_start) if q[3] <= e_hi]
    fl_qs = [q for q in find_top_level_quotes(fl_txt, start=fl_start) if q[3] <= f_hi]
    if not en_qs or not fl_qs:
        return False

    en_cits = _find_all_post_quote_citations_inclusive(en_txt, en_qs, require_valid_citation=True)
    fl_cits = _find_all_post_quote_citations_inclusive(fl_txt, fl_qs, require_valid_citation=not bool(en_cits))

    en_word_idxs = [i for i in range(en_start, e_hi) if _is_word_char(en_txt[i])]
    en_bd_words = [i for i in en_word_idxs if en_bds[i]]
    en_bl_words = [i for i in en_word_idxs if en_cols[i] == "blue"]

    en_bd_in_q = bool(en_bd_words) and all(any(qs <= i < qe for _, qs, qe, _ in en_qs) for i in en_bd_words)
    en_bl_in_qc = bool(en_bl_words) and all(
        any(qo <= i < qc for qo, _, _, qc in en_qs) or any(cs <= i < ce for cs, ce in en_cits)
        for i in en_bl_words
    )

    for k in range(fl_start, f_hi):
        if not _is_word_char(fl_txt[k]):
            continue
        in_fq_inner = any(qs <= k < qe for _, qs, qe, _ in fl_qs)
        in_fq_outer = any(qo <= k < qc for qo, _, _, qc in fl_qs)
        in_fcit = any(cs <= k < ce for cs, ce in fl_cits)
        if en_bd_in_q and work_bds[k] and not in_fq_inner:
            return True
        if en_bl_in_qc and work_cols[k] == "blue" and not (in_fq_outer or in_fcit):
            return True

    # Per-matched-quote check (works even when the paragraph also contains unquoted blue/bold elsewhere!)
    q_pairs = _match_quote_pairs_monotonic(en_txt, en_start, en_qs, fl_txt, fl_start, fl_qs, en_end=e_hi, fl_end=f_hi)
    for ei, fi in q_pairs:
        eqo, eqs, eqe, eqc = en_qs[ei]
        fqo, fqs, fqe, fqc = fl_qs[fi]
        q_mode, in_col, in_bd, outer_col = _inspect_en_quote_style(en_txt, en_cols, en_bds, eqo, eqs, eqe, eqc)
        fq_words = [k for k in range(fqs, fqe) if _is_word_char(fl_txt[k])]
        if q_mode == "uniform" and fq_words:
            want_bl = in_col == "blue"
            if any((work_cols[k] == "blue") != want_bl for k in fq_words):
                return True
            if any(bool(work_bds[k]) != in_bd for k in fq_words):
                return True
            if outer_col == "blue" and (work_cols[fqo] != "blue" or work_cols[fqc - 1] != "blue"):
                return True
        # Check immediate pre-quote bleed: if English words right before `eqo` are plain, Col 3 right before `fqo` must be plain
        prev_en_w = [k for k in range(max(en_start, eqo - 28), eqo) if _is_word_char(en_txt[k])]
        if prev_en_w and en_cols[prev_en_w[-1]] != "blue" and not en_bds[prev_en_w[-1]]:
            prev_fl_w = [k for k in range(max(fl_start, fqo - 28), fqo) if _is_word_char(fl_txt[k])]
            if prev_fl_w and (work_cols[prev_fl_w[-1]] == "blue" or work_bds[prev_fl_w[-1]]):
                return True

    # Check partial inner coverage inside any Col 3 quote when corresponding Col 2 quotes are uniformly styled
    matched_fi_map = dict((fi, ei) for ei, fi in q_pairs)
    for fi, (_, fqs, fqe, _) in enumerate(fl_qs):
        if fi in matched_fi_map:
            eqo, eqs, eqe, eqc = en_qs[matched_fi_map[fi]]
            if _inspect_en_quote_style(en_txt, en_cols, en_bds, eqo, eqs, eqe, eqc)[0] == "mixed":
                continue
        q_words = [k for k in range(fqs, fqe) if _is_word_char(fl_txt[k])]
        if not q_words:
            continue
        bl_cnt = sum(1 for k in q_words if work_cols[k] == "blue")
        bd_cnt = sum(1 for k in q_words if work_bds[k])
        if 0 < bl_cnt < len(q_words) or 0 < bd_cnt < len(q_words):
            return True
    return False


def _subrange_col3_existing_is_trustworthy(
    en_txt: str,
    en_cols: List[str],
    en_bds: List[bool],
    en_s: int,
    en_e: int,
    fl_txt: str,
    fl_s: int,
    fl_e: int,
    work_cols: List[str],
    work_bds: List[bool],
) -> bool:
    """
    Strictly validate whether existing Col 3 blue/bold inside `[fl_s, fl_e)` matches Col 2 `[en_s, en_e)`
    in distinct word-separated run counts, quote boundaries, relative position, and length proportion.
    """
    en_bl_runs = _get_word_separated_true_runs([c == "blue" for c in en_cols], en_txt, start=en_s, end=en_e)
    fl_bl_runs = _get_word_separated_true_runs([c == "blue" for c in work_cols], fl_txt, start=fl_s, end=fl_e)
    if len(en_bl_runs) != len(fl_bl_runs):
        return False

    en_bd_runs = _get_word_separated_true_runs(en_bds, en_txt, start=en_s, end=en_e)
    fl_bd_runs = _get_word_separated_true_runs(work_bds, fl_txt, start=fl_s, end=fl_e)
    if len(en_bd_runs) != len(fl_bd_runs):
        return False

    if _col3_existing_violates_quote_bounds(
        en_txt, en_cols, en_bds, en_s, fl_txt, fl_s, work_cols, work_bds, en_end=en_e, fl_end=fl_e
    ):
        return False

    en_len = max(1, en_e - en_s)
    fl_len = max(1, fl_e - fl_s)
    check_pos = max(en_len, fl_len) >= 120

    for run_pairs in (zip(en_bl_runs, fl_bl_runs), zip(en_bd_runs, fl_bd_runs)):
        for (es0, es1), (fs0, fs1) in run_pairs:
            if check_pos:
                en_mid = (((es0 + es1) / 2.0) - en_s) / en_len
                fl_mid = (((fs0 + fs1) / 2.0) - fl_s) / fl_len
                if abs(en_mid - fl_mid) > 0.25:
                    return False
            en_cov = (es1 - es0) / en_len
            fl_cov = (fs1 - fs0) / fl_len
            if fl_cov > max(en_cov * 2.1, en_cov + 0.18):
                return False
            if en_cov >= 0.08 and fl_cov < en_cov * 0.35:
                return False

    return True


def _enforce_quote_boundary_consistency(
    en_txt: str,
    en_cols: List[str],
    en_bds: List[bool],
    en_start: int,
    fl_txt: str,
    fl_start: int,
    work_cols: List[str],
    work_bds: List[bool],
    en_end: Optional[int] = None,
    fl_end: Optional[int] = None,
) -> None:
    """
    Post-alignment deterministic Quote-Boundary Clamping & Per-Quote Locking:
      1. Global guard: when all bold/blue in `[en_start, en_end)` sits strictly inside quotes (+ citations),
         strip ANY bold/blue outside quotes/citations in `[fl_start, fl_end)`.
      2. Per-matched-quote lock: for EVERY matched quote pair `(E_i, F_j)`, if `E_i` has uniform inner `(color, bold)`,
         deterministically lock `F_j` from opening quote to closing quote (`[fqo, fqc)`) so words like `“sangat`
         are never missed, strip any bleed onto plain pre-quote words (`bahwa Tuhan akan`), and clear any plain
         inter-quote gap (`Apakah engkau mengerti? (Mengerti.)`)!
    """
    e_hi = len(en_txt) if en_end is None else min(len(en_txt), en_end)
    f_hi = len(fl_txt) if fl_end is None else min(len(fl_txt), fl_end)
    en_qs = [q for q in find_top_level_quotes(en_txt, start=en_start) if q[3] <= e_hi]
    fl_qs = [q for q in find_top_level_quotes(fl_txt, start=fl_start) if q[3] <= f_hi]
    if not en_qs or not fl_qs:
        return

    en_cits = _find_all_post_quote_citations_inclusive(en_txt, en_qs, require_valid_citation=True)
    fl_cits = _find_all_post_quote_citations_inclusive(fl_txt, fl_qs, require_valid_citation=not bool(en_cits))

    en_word_idxs = [i for i in range(en_start, e_hi) if _is_word_char(en_txt[i])]
    en_bd_words = [i for i in en_word_idxs if en_bds[i]]
    en_bl_words = [i for i in en_word_idxs if en_cols[i] == "blue"]

    en_bd_strictly_in_q = bool(en_bd_words) and all(
        any(qs <= i < qe for _, qs, qe, _ in en_qs) for i in en_bd_words
    )
    en_bl_strictly_in_qc = bool(en_bl_words) and all(
        any(qo <= i < qc for qo, _, _, qc in en_qs) or any(cs <= i < ce for cs, ce in en_cits)
        for i in en_bl_words
    )

    for k in range(fl_start, f_hi):
        in_fq_inner = any(qs <= k < qe for _, qs, qe, _ in fl_qs)
        in_fq_outer = any(qo <= k < qc for qo, _, _, qc in fl_qs)
        in_fcit = any(cs <= k < ce for cs, ce in fl_cits) or (
            fl_txt[k] in ".。։।" and k > fl_start and any(cs <= k - 1 < ce for cs, ce in fl_cits)
        )
        if en_bd_strictly_in_q and not in_fq_inner:
            work_bds[k] = False
        if en_bl_strictly_in_qc and work_cols[k] == "blue" and not (in_fq_outer or in_fcit):
            work_cols[k] = "none"

    q_pairs = _match_quote_pairs_monotonic(en_txt, en_start, en_qs, fl_txt, fl_start, fl_qs, en_end=e_hi, fl_end=f_hi)
    if q_pairs:
        for p_ord, (ei, fi) in enumerate(q_pairs):
            eqo, eqs, eqe, eqc = en_qs[ei]
            fqo, fqs, fqe, fqc = fl_qs[fi]
            q_mode, in_col, in_bd, outer_col = _inspect_en_quote_style(en_txt, en_cols, en_bds, eqo, eqs, eqe, eqc)

            if q_mode == "uniform":
                b_s, b_e = fqs, fqe
                while b_s < b_e and fl_txt[b_s].isspace():
                    b_s += 1
                while b_e > b_s and fl_txt[b_e - 1].isspace():
                    b_e -= 1
                for k in range(fqs, fqe):
                    if work_cols[k] != "red":
                        work_cols[k] = in_col
                    work_bds[k] = bool(in_bd and (b_s <= k < b_e))
                for k in list(range(fqo, fqs)) + list(range(fqe, fqc)):
                    if work_cols[k] != "red":
                        work_cols[k] = outer_col
                    work_bds[k] = False

            # Clamp plain gap between previous matched quote (or en_start) and current quote
            prev_eq_end = en_start
            prev_fq_end = fl_start
            if p_ord > 0:
                p_ei, p_fi = q_pairs[p_ord - 1]
                prev_eq_end = en_qs[p_ei][3]
                prev_fq_end = fl_qs[p_fi][3]
                for cs, ce in en_cits:
                    if 0 <= cs - prev_eq_end <= 4:
                        prev_eq_end = ce + (1 if ce < e_hi and en_txt[ce] in ".。" else 0)
                        break
                for cs, ce in fl_cits:
                    if 0 <= cs - prev_fq_end <= 4:
                        prev_fq_end = ce + (1 if ce < f_hi and fl_txt[ce] in ".。։।" else 0)
                        break

            gap_en_words = [k for k in range(prev_eq_end, eqo) if _is_word_char(en_txt[k])]
            gap_fl_words = [k for k in range(prev_fq_end, fqo) if _is_word_char(fl_txt[k])]
            if not any(en_cols[k] == "blue" or en_bds[k] for k in gap_en_words):
                # Check no SOV empty-after inversion on previous quote
                if gap_en_words or not gap_fl_words or p_ord == 0:
                    for k in range(prev_fq_end, fqo):
                        if work_cols[k] == "blue":
                            work_cols[k] = "none"
                        if work_cols[k] != "red":
                            work_bds[k] = False
            else:
                # Even when an earlier sentence in the gap had blue/bold, if the words immediately before `eqo` are plain,
                # strip any blue/bold run that touches right up against `fqo`!
                tail_plain_words = 0
                for k in reversed(gap_en_words):
                    if en_cols[k] != "blue" and not en_bds[k]:
                        tail_plain_words += 1
                    else:
                        break
                if tail_plain_words >= 2 and gap_fl_words:
                    idx_trim = fqo - 1
                    while idx_trim >= prev_fq_end and not _is_word_char(fl_txt[idx_trim]):
                        if work_cols[idx_trim] == "blue":
                            work_cols[idx_trim] = "none"
                        work_bds[idx_trim] = False
                        idx_trim -= 1
                    # If the very last word right before `fqo` bled into blue/bold, peel back that contiguous bleed clause
                    if idx_trim >= prev_fq_end and (work_cols[idx_trim] == "blue" or work_bds[idx_trim]):
                        # Only peel if there is an earlier blue/bold span in the gap OR all blue in the gap bled to `fqo`
                        bleed_s = idx_trim
                        while bleed_s > prev_fq_end and fl_txt[bleed_s - 1] not in ".?!;。？！；\n" and (
                            work_cols[bleed_s - 1] == "blue" or work_bds[bleed_s - 1] or fl_txt[bleed_s - 1].isspace()
                        ):
                            bleed_s -= 1
                        has_earlier_styled = any(
                            work_cols[x] == "blue" or work_bds[x]
                            for x in range(prev_fq_end, bleed_s)
                            if _is_word_char(fl_txt[x])
                        )
                        if has_earlier_styled:
                            for k in range(bleed_s, fqo):
                                if work_cols[k] == "blue":
                                    work_cols[k] = "none"
                                if work_cols[k] != "red":
                                    work_bds[k] = False

        # Also clamp tail after the last matched quote if English tail is plain (and no SOV inversion from pre-quote)
        last_ei, last_fi = q_pairs[-1]
        tail_eq_s = en_qs[last_ei][3]
        tail_fq_s = fl_qs[last_fi][3]
        for cs, ce in en_cits:
            if 0 <= cs - tail_eq_s <= 4:
                tail_eq_s = ce + (1 if ce < e_hi and en_txt[ce] in ".。" else 0)
                break
        for cs, ce in fl_cits:
            if 0 <= cs - tail_fq_s <= 4:
                tail_fq_s = ce + (1 if ce < f_hi and fl_txt[ce] in ".。։।" else 0)
                break
        tail_en_words = [k for k in range(tail_eq_s, e_hi) if _is_word_char(en_txt[k])]
        pre_last_fq_s = fl_qs[q_pairs[-2][1]][3] if len(q_pairs) >= 2 else fl_start
        pre_last_fl_has_words = any(_is_word_char(fl_txt[k]) for k in range(pre_last_fq_s, fl_qs[last_fi][0]))
        pre_last_eq_s = en_qs[q_pairs[-2][0]][3] if len(q_pairs) >= 2 else en_start
        pre_last_en_has_styled = any(
            (en_cols[k] == "blue" or en_bds[k]) and _is_word_char(en_txt[k])
            for k in range(pre_last_eq_s, en_qs[last_ei][0])
        )
        sov_inverted = pre_last_en_has_styled and not pre_last_fl_has_words and not tail_en_words
        if not sov_inverted and not any(en_cols[k] == "blue" or en_bds[k] for k in tail_en_words):
            for k in range(tail_fq_s, f_hi):
                if work_cols[k] == "blue":
                    work_cols[k] = "none"
                if work_cols[k] != "red":
                    work_bds[k] = False


def _try_quote_pair_blue_bold_alignment(
    en_txt: str,
    en_colors: List[str],
    en_bolds: List[bool],
    en_start: int,
    fl_txt: str,
    fl_start: int,
    out_colors: List[str],
    out_bolds: List[bool],
    preserve_fl_red: List[bool],
) -> bool:
    """When Col 2's Blue/Bold spans correspond cleanly to top-level quotation spans and `len(en_quotes) == len(fl_quotes)`,
    deterministically map every quote's outer marks, inner speech, inter-quote narrative bridge, pre-quote introducer
    (e.g. `Earlier, <BL>the speaker said:</BL>`), and post-quote citation onto Col 3 — guaranteeing 100%
    complete bold/blue inside quotes and zero bleed onto SOV post-quote clauses (e.g. Hindi `का क्या अर्थ है?`)!
    """
    en_quotes = find_top_level_quotes(en_txt, start=en_start)
    fl_quotes = find_top_level_quotes(fl_txt, start=fl_start)
    if not en_quotes or len(en_quotes) != len(fl_quotes):
        return False

    en_cits = _find_all_post_quote_citations_inclusive(en_txt, en_quotes, require_valid_citation=True)
    fl_cits_strict = find_post_quote_citation_spans(fl_txt)
    fl_cits_loose = _find_all_post_quote_citations_inclusive(fl_txt, fl_quotes, require_valid_citation=False)

    def _is_in_spans(idx: int, sp_list: List[Tuple[int, int]]) -> bool:
        return any(s0 <= idx < s1 for s0, s1 in sp_list)

    def _region_bb_uniform(s0: int, s1: int, skip_cits: bool = False, is_gap: bool = False) -> Optional[Tuple[str, bool]]:
        word_seen: Set[Tuple[str, bool]] = set()
        any_seen: Set[Tuple[str, bool]] = set()
        for k in range(s0, s1):
            ch = en_txt[k]
            if ch.isspace():
                continue
            if skip_cits and _is_in_spans(k, en_cits):
                continue
            if skip_cits and ch in ".。" and k > s0 and _is_in_spans(k - 1, en_cits):
                continue
            ck = "blue" if en_colors[k] == "blue" else "none"
            any_seen.add((ck, en_bolds[k]))
            if _is_word_char(ch):
                word_seen.add((ck, en_bolds[k]))
        if is_gap and not word_seen:
            # A wordless punctuation-only gap between quotes (e.g. stray blue comma `, `) must NOT dye foreign words blue!
            return ("none", False)
        target_seen = word_seen if word_seen else any_seen
        if not target_seen:
            return ("none", False)
        if len(target_seen) == 1:
            return next(iter(target_seen))
        return None

    # Inspect each non-quote gap: allow either uniform `(col, bold)` OR 2-state `plain + pre-quote introducer`!
    gap_specs: List[Tuple[str, Tuple]] = []
    prev_e = en_start
    for q_open, q_in_s, q_in_e, q_close in en_quotes:
        for cs, ce in en_cits:
            if 0 <= cs - prev_e <= 4:
                prev_e = ce + (1 if ce < len(en_txt) and en_txt[ce] in ".。" else 0)
                break
        g_style = _region_bb_uniform(prev_e, q_open, skip_cits=True, is_gap=True)
        if g_style is not None:
            gap_specs.append(("uniform", g_style))
        else:
            intro_spec = _extract_pre_quote_introducer_style(en_txt, en_colors, en_bolds, prev_e, q_open)
            if intro_spec is None:
                return False
            gap_specs.append(("intro", intro_spec))
        prev_e = q_close

    for cs, ce in en_cits:
        if 0 <= cs - prev_e <= 4:
            prev_e = ce + (1 if ce < len(en_txt) and en_txt[ce] in ".。" else 0)
            break
    tail_style = _region_bb_uniform(prev_e, len(en_txt), skip_cits=True, is_gap=True)
    if tail_style is None:
        return False
    gap_specs.append(("uniform", tail_style))

    # Check SOV empty-gap inversion on introducers (if English has pre-quote introducer while Col 3 pre-quote gap has 0 words)
    fl_probe_prev = fl_start
    for qi, (fq_open, _, _, fq_close) in enumerate(fl_quotes):
        if gap_specs[qi][0] == "intro" and not any(_is_word_char(fl_txt[k]) for k in range(fl_probe_prev, fq_open)):
            return False
        fl_probe_prev = fq_close

    # Verify inside each quote in en_txt has a uniform inner (blue/none, bold) style
    quote_inner_styles: List[Tuple[str, bool, str]] = []
    for q_open, q_in_s, q_in_e, q_close in en_quotes:
        in_st = _region_bb_uniform(q_in_s, q_in_e, skip_cits=False, is_gap=False)
        if in_st is None:
            return False
        q_open_bl = "blue" if (en_colors[q_open] == "blue" or en_colors[q_close - 1] == "blue" or in_st[0] == "blue") else "none"
        quote_inner_styles.append((in_st[0], in_st[1], q_open_bl))

    def _set_fl_range(s0: int, s1: int, col_val: str, bd_val: bool):
        if s0 >= s1:
            return
        b_start, b_end = s0, s1
        if bd_val:
            while b_start < b_end and fl_txt[b_start].isspace():
                b_start += 1
            while b_end > b_start and fl_txt[b_end - 1].isspace():
                b_end -= 1
        for k in range(s0, s1):
            if preserve_fl_red[k] and col_val == "none":
                out_colors[k] = "red"
            else:
                out_colors[k] = col_val
            out_bolds[k] = bd_val and (b_start <= k < b_end)

    fl_prev = fl_start
    for qi, (fq_open, fq_in_s, fq_in_e, fq_close) in enumerate(fl_quotes):
        g_kind, g_payload = gap_specs[qi]
        if g_kind == "uniform":
            g_col, g_bd = g_payload
            _set_fl_range(fl_prev, fq_open, g_col, g_bd)
        else:
            i_col, i_bd, i_words = g_payload
            _apply_fl_pre_quote_introducer(
                fl_txt, fl_prev, fq_open, i_col, i_bd, i_words, out_colors, out_bolds, preserve_fl_red
            )

        in_col, in_bd, outer_col = quote_inner_styles[qi]
        _set_fl_range(fq_open, fq_in_s, outer_col, False)
        _set_fl_range(fq_in_s, fq_in_e, in_col, in_bd)
        _set_fl_range(fq_in_e, fq_close, outer_col, False)

        eq_close = en_quotes[qi][3]
        en_post_cit = next(((cs, ce) for cs, ce in en_cits if 0 <= cs - eq_close <= 4), None)
        active_fl_cits = fl_cits_loose if en_post_cit is not None else fl_cits_strict
        fl_post_cit = next(((cs, ce) for cs, ce in active_fl_cits if 0 <= cs - fq_close <= 4), None)
        if fl_post_cit is not None:
            cs_f, ce_f = fl_post_cit
            if en_post_cit is not None:
                cs_e, ce_e = en_post_cit
                cit_col = "blue" if any(en_colors[x] == "blue" for x in range(cs_e, ce_e) if not en_txt[x].isspace()) else "none"
            else:
                cit_col = outer_col
            _set_fl_range(fq_close, ce_f, cit_col, False)
            if ce_f < len(fl_txt) and fl_txt[ce_f] in ".。։।":
                _set_fl_range(ce_f, ce_f + 1, cit_col, False)
                fl_prev = ce_f + 1
            else:
                fl_prev = ce_f
        else:
            fl_prev = fq_close

    _, (t_col, t_bd) = gap_specs[-1]
    _set_fl_range(fl_prev, len(fl_txt), t_col, t_bd)
    return True


def _partition_and_sync_col3_bb(
    en_txt: str,
    en_colors: List[str],
    en_bolds: List[bool],
    en_start: int,
    fl_txt: str,
    fl_start: int,
    out_colors: List[str],
    out_bolds: List[bool],
    preserve_fl_red: List[bool],
) -> Tuple[bool, List[Tuple[int, int, int, int]]]:
    """
    General Quote-Anchored Partitioning Synchronizer:
      1. Fast path: tries full `_try_quote_pair_blue_bold_alignment`.
      2. General path (works even when `len(en_quotes) != len(fl_quotes)`, or when some gaps contain unquoted
         blue phrases, or when one quote is partially styled!):
         - Pairs matching top-level quotes via `_match_quote_pairs_monotonic`;
         - Deterministically locks every matched uniform quote `[fq_open, fq_close)` (+ post-quote citation);
         - Deterministically clears/styles every uniform inter-quote / pre-quote / post-quote gap;
         - Returns `(all_resolved, unresolved_subranges)` where only mixed non-uniform subranges `(en_s, en_e, fl_s, fl_e)`
           need AI or bounded local fallback!
    """
    if _try_quote_pair_blue_bold_alignment(
        en_txt, en_colors, en_bolds, en_start, fl_txt, fl_start, out_colors, out_bolds, preserve_fl_red
    ):
        return True, []

    en_quotes = find_top_level_quotes(en_txt, start=en_start)
    fl_quotes = find_top_level_quotes(fl_txt, start=fl_start)
    q_pairs = _match_quote_pairs_monotonic(en_txt, en_start, en_quotes, fl_txt, fl_start, fl_quotes)
    if not q_pairs:
        return False, [(en_start, len(en_txt), fl_start, len(fl_txt))]

    en_cits = _find_all_post_quote_citations_inclusive(en_txt, en_quotes, require_valid_citation=True)
    fl_cits_strict = find_post_quote_citation_spans(fl_txt)
    fl_cits_loose = _find_all_post_quote_citations_inclusive(fl_txt, fl_quotes, require_valid_citation=False)

    # Pre-compute quote unit boundaries (including attached post-quote citations) and check SOV empty-gap inversion
    unit_bounds: List[Tuple[int, int, int, int, Optional[Tuple[int, int]], Optional[Tuple[int, int]]]] = []
    for ei, fi in q_pairs:
        eqo, _, _, eqc = en_quotes[ei]
        fqo, _, _, fqc = fl_quotes[fi]
        en_pc = next(((cs, ce) for cs, ce in en_cits if 0 <= cs - eqc <= 4), None)
        act_fc = fl_cits_loose if en_pc is not None else fl_cits_strict
        fl_pc = next(((cs, ce) for cs, ce in act_fc if 0 <= cs - fqc <= 4), None)
        eq_u_end = eqc
        if en_pc is not None:
            eq_u_end = en_pc[1] + (1 if en_pc[1] < len(en_txt) and en_txt[en_pc[1]] in ".。" else 0)
        fq_u_end = fqc
        if fl_pc is not None:
            fq_u_end = fl_pc[1] + (1 if fl_pc[1] < len(fl_txt) and fl_txt[fl_pc[1]] in ".。։।" else 0)
        unit_bounds.append((eqo, eq_u_end, fqo, fq_u_end, en_pc, fl_pc))

    # Build paired gaps around matched quotes and check if any styled English gap maps to a 0-word foreign gap (SOV inversion)
    paired_gaps: List[Tuple[int, int, int, int]] = []
    cur_e, cur_f = en_start, fl_start
    for eqo, eq_u_end, fqo, fq_u_end, _, _ in unit_bounds:
        paired_gaps.append((cur_e, eqo, cur_f, fqo))
        cur_e, cur_f = eq_u_end, fq_u_end
    paired_gaps.append((cur_e, len(en_txt), cur_f, len(fl_txt)))

    for eg_s, eg_e, fg_s, fg_e in paired_gaps:
        en_has_styled_w = any(
            (en_colors[k] == "blue" or en_bolds[k]) and _is_word_char(en_txt[k])
            for k in range(eg_s, eg_e)
        )
        fl_has_any_w = any(_is_word_char(fl_txt[k]) for k in range(fg_s, fg_e))
        if en_has_styled_w and not fl_has_any_w:
            return False, [(en_start, len(en_txt), fl_start, len(fl_txt))]

    def _set_fl_range(s0: int, s1: int, col_val: str, bd_val: bool):
        if s0 >= s1:
            return
        b_start, b_end = s0, s1
        if bd_val:
            while b_start < b_end and fl_txt[b_start].isspace():
                b_start += 1
            while b_end > b_start and fl_txt[b_end - 1].isspace():
                b_end -= 1
        for k in range(s0, s1):
            if preserve_fl_red[k] and col_val == "none":
                out_colors[k] = "red"
            else:
                out_colors[k] = col_val
            out_bolds[k] = bd_val and (b_start <= k < b_end)

    matched_en_q_set = {ei for ei, _ in q_pairs}
    unresolved: List[Tuple[int, int, int, int]] = []

    for g_idx, (eg_s, eg_e, fg_s, fg_e) in enumerate(paired_gaps):
        # 1. Process gap `g_idx`
        if fg_s < fg_e:
            en_gap_words = [k for k in range(eg_s, eg_e) if _is_word_char(en_txt[k])]
            if not en_gap_words:
                _set_fl_range(fg_s, fg_e, "none", False)
            else:
                w_styles = {("blue" if en_colors[k] == "blue" else "none", bool(en_bolds[k])) for k in en_gap_words}
                if len(w_styles) == 1:
                    g_col, g_bd = next(iter(w_styles))
                    _set_fl_range(fg_s, fg_e, g_col, g_bd)
                    if g_bd:
                        for k in range(fg_s, fg_e):
                            if fl_txt[k] in ALL_OUTER_QUOTE_CHARS:
                                out_bolds[k] = False
                        for c0, c1 in fl_cits_strict:
                            if c0 >= fg_s and c1 <= fg_e:
                                for k in range(c0, c1):
                                    out_bolds[k] = False
                else:
                    has_unmatched_q = any(
                        eg_s <= uo and uc <= eg_e
                        for u_i, (uo, _, _, uc) in enumerate(en_quotes)
                        if u_i not in matched_en_q_set
                    )
                    intro_done = False
                    if g_idx < len(q_pairs) and not has_unmatched_q:
                        intro_spec = _extract_pre_quote_introducer_style(en_txt, en_colors, en_bolds, eg_s, eg_e)
                        if intro_spec is not None:
                            _apply_fl_pre_quote_introducer(
                                fl_txt, fg_s, fg_e, intro_spec[0], intro_spec[1], intro_spec[2],
                                out_colors, out_bolds, preserve_fl_red,
                            )
                            intro_done = True
                    if not intro_done:
                        unresolved.append((eg_s, eg_e, fg_s, fg_e))

        # 2. Process matched quote `g_idx` (if `g_idx < len(q_pairs)`)
        if g_idx < len(q_pairs):
            ei, fi = q_pairs[g_idx]
            eqo, eqs, eqe, eqc = en_quotes[ei]
            fqo, fqs, fqe, fqc = fl_quotes[fi]
            _, _, _, fq_u_end, en_pc, fl_pc = unit_bounds[g_idx]
            q_mode, in_col, in_bd, outer_col = _inspect_en_quote_style(en_txt, en_colors, en_bolds, eqo, eqs, eqe, eqc)
            if q_mode == "uniform":
                _set_fl_range(fqo, fqs, outer_col, False)
                _set_fl_range(fqs, fqe, in_col, in_bd)
                _set_fl_range(fqe, fqc, outer_col, False)
            else:
                _set_fl_range(fqo, fqs, outer_col, False)
                _set_fl_range(fqe, fqc, outer_col, False)
                if fqs < fqe:
                    unresolved.append((eqs, eqe, fqs, fqe))

            if fl_pc is not None:
                if en_pc is not None:
                    cit_col = "blue" if any(en_colors[x] == "blue" for x in range(en_pc[0], en_pc[1]) if not en_txt[x].isspace()) else "none"
                else:
                    cit_col = outer_col
                _set_fl_range(fqc, fq_u_end, cit_col, False)

    return len(unresolved) == 0, unresolved


def format_annotated_source_v2(
    segments: List[Tuple[str, str, bool]],
    include_blue_bold: bool = True,
    include_red: bool = False,
) -> str:
    parts = []
    for txt, ck, bd in segments:
        if ck == "blue" and include_blue_bold:
            parts.append(f"<BB>{txt}</BB>" if bd else f"<BL>{txt}</BL>")
        elif ck == "red" and include_red:
            parts.append(f"<RB>{txt}</RB>" if bd else f"<RD>{txt}</RD>")
        elif ck == "none" and bd and include_blue_bold:
            parts.append(f"<BD>{txt}</BD>")
        else:
            parts.append(txt)
    return "".join(parts)


def apply_whole_paragraph_style(p_fl: ET.Element, color_kind: str, bold: bool, preserve_existing_red: bool = False):
    for r in p_fl.findall(f"{W}r"):
        txt = "".join(t.text or "" for t in r.findall(f"{W}t"))
        if not txt:
            continue
        if preserve_existing_red and color_kind == "none" and is_run_red(r):
            pass
        else:
            set_run_color_kind(r, color_kind)
        set_run_bold(r, bold if txt.strip() else False)


def _trim_outer_quotes_from_bold_span(full_text: str, s0: int, s1: int) -> Tuple[int, int]:
    """Ensure outer quotation marks and surrounding spaces are NOT bolded, while keeping inner punctuation bold."""
    while s0 < s1 and (full_text[s0].isspace() or full_text[s0] in ALL_OUTER_QUOTE_CHARS):
        s0 += 1
    while s1 > s0 and (full_text[s1 - 1].isspace() or full_text[s1 - 1] in ALL_OUTER_QUOTE_CHARS):
        s1 -= 1
    return s0, s1


def _fold_diacritics_char(c: str) -> str:
    """Map accented/diacritic character to a single base char (preserving 1:1 string length when possible)."""
    if c in ('"', "“", "”", "„", "«", "»"):
        return '"'
    if c in ("'", "‘", "’", "‚"):
        return "'"
    if c in ("\u00a0", "\u3000", "\t"):
        return " "
    if c in ("–", "—", "−"):
        return "-"
    # Special single-codepoint stroke letters not decomposed by NFKD (e.g. Polish ł/Ł, Danish ø/Ø, German ß)
    stroke_map = {"ł": "l", "Ł": "L", "ø": "o", "Ø": "O", "đ": "d", "Đ": "D"}
    if c in stroke_map:
        return stroke_map[c]
    decomp = unicodedata.normalize("NFKD", c)
    base = "".join(ch for ch in decomp if not unicodedata.combining(ch))
    return base if len(base) == 1 else c


def _locate_substring_fuzzy(
    haystack: str,
    needle: str,
    start_cursor: int = 0,
    search_from: Optional[int] = None,
) -> Optional[Tuple[int, int]]:
    if not needle:
        return None
    cur = max(0, search_from if search_from is not None else start_cursor)
    idx = haystack.find(needle, cur)
    if idx != -1:
        return idx, idx + len(needle)
    idx_any = haystack.find(needle)
    if idx_any != -1 and search_from is None:
        return idx_any, idx_any + len(needle)

    # 1:1 quote, dash, whitespace, case, and diacritic-folded lookup (handles Polish ą/ę/ł/ś, French, etc.)
    h_fold = "".join(_fold_diacritics_char(c) for c in haystack).lower()
    n_fold = "".join(_fold_diacritics_char(c) for c in needle).lower()
    if len(h_fold) == len(haystack) and len(n_fold) == len(needle):
        idx2 = h_fold.find(n_fold, cur)
        if idx2 != -1:
            return idx2, idx2 + len(n_fold)
        if search_from is None:
            idx3 = h_fold.find(n_fold)
            if idx3 != -1:
                return idx3, idx3 + len(n_fold)

    # Whitespace/punctuation-tolerant regex span lookup via docx_xml_utils
    fz = docx_xml_utils.find_fuzzy_substring_span(haystack, needle, search_from=cur)
    if fz is not None and fz[0] >= cur:
        return fz
    if search_from is None and fz is not None:
        return fz

    # Diacritic-folded + collapsed-whitespace regex lookup for multi-space / soft-hyphen variance
    tokens = [re.escape(tok) for tok in n_fold.split() if tok]
    if tokens:
        pat = re.compile(r"\s+".join(tokens))
        m = pat.search(h_fold, cur)
        if m is not None:
            return m.start(), m.end()
        if search_from is None:
            m2 = pat.search(h_fold)
            if m2 is not None:
                return m2.start(), m2.end()
    return None


def _coalesce_adjacent_identical_runs_in_paragraph(p: ET.Element) -> None:
    """Merge adjacent simple `<w:r>` children in `p` that share identical `<w:rPr>` XML (eliminating 1000+ fragmented word runs in Arabic/Indic docs)."""
    children = list(p)
    if len(children) < 3:
        return
    new_children: List[ET.Element] = []
    prev_r: Optional[ET.Element] = None
    prev_key: Optional[str] = None
    for ch in children:
        if _local_tag(ch) != "r":
            prev_r = None
            prev_key = None
            new_children.append(ch)
            continue
        non_rpr = [c for c in ch if _local_tag(c) != "rPr"]
        if len(non_rpr) != 1 or _local_tag(non_rpr[0]) != "t":
            prev_r = None
            prev_key = None
            new_children.append(ch)
            continue
        rpr = ch.find(f"{W}rPr")
        key = ET.tostring(rpr, encoding="unicode") if rpr is not None else "__NONE__"
        txt = non_rpr[0].text or ""
        if prev_r is not None and key == prev_key:
            prev_t = prev_r.find(f"{W}t")
            if prev_t is not None:
                merged = (prev_t.text or "") + txt
                prev_t.text = merged
                if merged.startswith(" ") or merged.endswith(" ") or "  " in merged:
                    prev_t.attrib[XML_SPACE] = "preserve"
                continue
        prev_r = ch
        prev_key = key
        new_children.append(ch)
    if len(new_children) < len(children):
        for ch in children:
            p.remove(ch)
        for ch in new_children:
            p.append(ch)


def _write_char_styles_to_paragraph(
    p_fl: ET.Element,
    char_colors: List[str],
    char_bolds: List[bool],
) -> None:
    full_txt = _get_p_text(p_fl)
    n = len(full_txt)
    if n == 0 or len(char_colors) != n or len(char_bolds) != n:
        return

    # Bridge short horizontal whitespace gaps between identically styled runs (prevents 200+ alternating word/space runs in Arabic!)
    colors_norm = list(char_colors)
    bolds_norm = list(char_bolds)
    idx_ws = 0
    while idx_ws < n:
        if full_txt[idx_ws] in " \t\u00a0":
            j_ws = idx_ws + 1
            while j_ws < n and full_txt[j_ws] in " \t\u00a0":
                j_ws += 1
            if idx_ws > 0 and j_ws < n:
                if colors_norm[idx_ws - 1] == colors_norm[j_ws]:
                    for k_ws in range(idx_ws, j_ws):
                        colors_norm[k_ws] = colors_norm[idx_ws - 1]
                if bolds_norm[idx_ws - 1] == bolds_norm[j_ws]:
                    for k_ws in range(idx_ws, j_ws):
                        bolds_norm[k_ws] = bolds_norm[idx_ws - 1]
            idx_ws = j_ws
        else:
            idx_ws += 1

    cuts: Set[int] = set()
    for i in range(1, n):
        if colors_norm[i] != colors_norm[i - 1] or bolds_norm[i] != bolds_norm[i - 1]:
            cuts.add(i)

    sliced = split_paragraph_runs_at_offsets(p_fl, cuts)
    for r_s, _r_e, r_el in sliced:
        set_run_color_kind(r_el, colors_norm[r_s])
        set_run_bold(r_el, bolds_norm[r_s])
    _coalesce_adjacent_identical_runs_in_paragraph(p_fl)


def _split_simple_sentence_chunks(text: str) -> List[Tuple[int, int]]:
    """Split `text` into trimmed sentence chunks `(s, e)` on `.?!。？！` (keeping closing quotes/brackets attached)."""
    n = len(text)
    if n == 0:
        return []
    terms = set(".?!。？！;")
    trailers = ALL_OUTER_QUOTE_CHARS | set(")）]】〕}")
    chunks: List[Tuple[int, int]] = []
    seg_s = 0
    i = 0
    while i < n:
        ch = text[i]
        if ch == "\n":
            a, b = seg_s, i
            while a < b and text[a].isspace():
                a += 1
            while b > a and text[b - 1].isspace():
                b -= 1
            if a < b:
                chunks.append((a, b))
            seg_s = i + 1
            i += 1
            continue
        if ch in terms:
            if ch == "." and i > 0 and i + 1 < n and text[i - 1].isdigit() and text[i + 1].isdigit():
                i += 1
                continue
            j = i + 1
            while j < n and text[j] in terms:
                j += 1
            while j < n and text[j] in trailers:
                j += 1
            a, b = seg_s, j
            while a < b and text[a].isspace():
                a += 1
            while b > a and text[b - 1].isspace():
                b -= 1
            if a < b:
                chunks.append((a, b))
            seg_s = j
            i = j
            continue
        i += 1
    a, b = seg_s, n
    while a < b and text[a].isspace():
        a += 1
    while b > a and text[b - 1].isspace():
        b -= 1
    if a < b:
        chunks.append((a, b))
    return chunks


def _is_standalone_parenthetical_chunk(chunk_str: str) -> bool:
    s = chunk_str.strip()
    if len(s) < 2 or s[0] not in BRACKET_PAIRS:
        return False
    end_k = _find_balanced_bracket_end(s, 0)
    if end_k == -1:
        return False
    tail = s[end_k:].strip()
    return tail == "" or all(c in ".。!！?？" for c in tail)


def _chunk_ends_with_question(chunk_str: str) -> bool:
    s = chunk_str.rstrip()
    while s and (s[-1] in ALL_OUTER_QUOTE_CHARS or s[-1] in ")）]】"):
        s = s[:-1].rstrip()
    return bool(s and s[-1] in "?？;")


def _trim_spurious_qa_or_paren_sentences(sub_fl: str, en_piece: str) -> str:
    """
    Prevent a declarative non-parenthetical English span from accidentally swallowing an adjacent
    standalone question sentence (e.g. `Apakah engkau mengerti?`) or standalone parenthetical Q&A
    response (e.g. `(Mengerti.)`) when `sub_fl` spans multiple sentences.
    """
    if not sub_fl or not sub_fl.strip():
        return sub_fl
    chunks = _split_simple_sentence_chunks(sub_fl)
    if len(chunks) < 2:
        return sub_fl

    en_has_q = ("?" in en_piece) or ("？" in en_piece)
    en_l = en_piece.lstrip()
    en_r = en_piece.rstrip()
    en_starts_paren = bool(en_l and en_l[0] in BRACKET_PAIRS)
    en_ends_paren = bool(en_r and en_r[-1] in CLOSING_TO_OPENING_BRACKET)

    lo = 0
    hi = len(chunks)
    while hi - lo >= 2:
        first_s = sub_fl[chunks[lo][0] : chunks[lo][1]]
        if (not en_has_q and _chunk_ends_with_question(first_s)) or (
            not en_starts_paren and _is_standalone_parenthetical_chunk(first_s)
        ):
            lo += 1
            continue
        break

    while hi - lo >= 2:
        last_s = sub_fl[chunks[hi - 1][0] : chunks[hi - 1][1]]
        if (not en_has_q and _chunk_ends_with_question(last_s)) or (
            not en_ends_paren and _is_standalone_parenthetical_chunk(last_s)
        ):
            hi -= 1
            continue
        break

    # Prevent trailing 1-3 word spillover across a sentence boundary when `en_piece` ends cleanly at `.?!`
    en_chunks = _split_simple_sentence_chunks(en_piece)
    if hi - lo >= 2 and len(en_chunks) == 1 and en_r and en_r[-1] in ".?!。？！":
        prev_s = sub_fl[chunks[hi - 2][0] : chunks[hi - 2][1]].rstrip()
        last_s = sub_fl[chunks[hi - 1][0] : chunks[hi - 1][1]].rstrip()
        last_words = len(re.findall(r"\S+", last_s))
        if prev_s and prev_s[-1] in ".?!。？！\"”»)" and last_s and last_s[-1] not in ".?!。？！\"”»)" and last_words <= 3:
            hi -= 1

    # If `en_piece` is a single sentence and the first remaining foreign sentence already has >= 95% of `en_piece`'s word count,
    # drop trailing extra full neighbor sentence(s) that `local_align_col3_spans` overlapped by character ratio
    if hi - lo == 2 and len(en_chunks) == 1:
        en_w_cnt = len([m for m in re.finditer(r"\S+", en_piece) if any(_is_word_char(c) for c in m.group(0))])
        first_rem = sub_fl[chunks[lo][0] : chunks[lo][1]]
        first_w_cnt = len([m for m in re.finditer(r"\S+", first_rem) if any(_is_word_char(c) for c in m.group(0))])
        if en_w_cnt >= 6 and first_w_cnt >= round(en_w_cnt * 0.95):
            hi -= 1

    if lo == 0 and hi == len(chunks):
        return sub_fl
    trimmed = sub_fl[chunks[lo][0] : chunks[hi - 1][1]]
    return trimmed if trimmed.strip() else sub_fl


def _sanitize_ai_span_items(
    span_items: List[Dict],
    en_txt: str,
    en_cols: List[str],
    en_bds: List[bool],
    en_s: int,
    en_e: int,
) -> List[Dict]:
    """
    Guard AI-returned span dicts against merging two separate quotes across plain inter-quote text
    (such as `Do you understand this? (We do.)` / `Apakah engkau mengerti? (Mengerti.)`) or swallowing
    adjacent standalone `?` / `(…)` Q&A sentences.
    """
    if not span_items:
        return []

    en_qs = [q for q in find_top_level_quotes(en_txt, start=en_s) if q[3] <= en_e]
    en_bridges_quotes = False
    if len(en_qs) >= 2:
        for qi in range(len(en_qs) - 1):
            gap_s, gap_e = en_qs[qi][3], en_qs[qi + 1][0]
            gap_words = [k for k in range(gap_s, gap_e) if _is_word_char(en_txt[k])]
            if gap_words and all(en_cols[k] == "blue" or en_bds[k] for k in gap_words):
                en_bridges_quotes = True
                break

    en_styled_text = " ".join(
        seg_t
        for seg_t, ck, bd in _compress_word_merged_style_segments(en_txt, en_cols, en_bds, start=en_s, end=en_e)
        if ck != "none" or bd
    )

    cleaned: List[Dict] = []
    for item in span_items:
        if not isinstance(item, dict):
            continue
        sub = str(item.get("text", ""))
        if not sub.strip():
            continue
        bl = bool(item.get("blue", False))
        rd = bool(item.get("red", False))
        bd = bool(item.get("bold", False))
        if not bl and not rd and not bd:
            continue

        if not en_bridges_quotes and (bl or bd):
            sub_qs = find_top_level_quotes(sub)
            if len(sub_qs) >= 2:
                has_inter_words = any(
                    any(_is_word_char(sub[k]) for k in range(sub_qs[qi][3], sub_qs[qi + 1][0]))
                    for qi in range(len(sub_qs) - 1)
                )
                if has_inter_words:
                    for sqo, _, _, sqc in sub_qs:
                        cleaned.append({"text": sub[sqo:sqc], "blue": bl, "red": rd, "bold": bd})
                    continue

        if en_styled_text:
            sub = _trim_spurious_qa_or_paren_sentences(sub, en_styled_text)
        cleaned.append({"text": sub, "blue": bl, "red": rd, "bold": bd})

    return cleaned


def _apply_span_dicts_onto_arrays(
    fl_txt: str,
    fl_start: int,
    span_items: List[Dict],
    char_colors: List[str],
    char_bolds: List[bool],
    en_allows_bold: bool,
    fl_end: Optional[int] = None,
) -> int:
    """Apply [{'text': ..., 'blue': bool, 'red': bool, 'bold': bool}, ...] onto `char_colors`/`char_bolds` within `[fl_start, fl_end)`."""
    f_hi = len(fl_txt) if fl_end is None else min(len(fl_txt), fl_end)
    if fl_start >= f_hi:
        return 0
    fl_slice = fl_txt[:f_hi]
    cursor = fl_start
    matched_cnt = 0

    for item in span_items:
        sub = str(item.get("text", ""))
        if not sub.strip():
            continue
        bl = bool(item.get("blue", False))
        rd = bool(item.get("red", False))
        bd = bool(item.get("bold", False)) and en_allows_bold
        if not bl and not rd and not bd:
            continue

        loc = _locate_substring_fuzzy(fl_slice, sub, start_cursor=cursor, search_from=cursor)
        if loc is None:
            loc = _locate_substring_fuzzy(fl_slice, sub.strip(), start_cursor=cursor, search_from=cursor)
        if loc is None:
            loc_any = _locate_substring_fuzzy(fl_slice, sub.strip(), start_cursor=fl_start, search_from=fl_start)
            if loc_any is not None and loc_any[0] >= fl_start:
                loc = loc_any
        if loc is None or loc[0] < fl_start or loc[1] > f_hi:
            continue

        s0, s1 = loc
        if s1 > cursor:
            cursor = s1
        matched_cnt += 1

        if rd:
            for idx in range(s0, s1):
                char_colors[idx] = "red"
        elif bl:
            for idx in range(s0, s1):
                char_colors[idx] = "blue"

        if bd:
            b0, b1 = _trim_outer_quotes_from_bold_span(fl_txt, s0, s1)
            for idx in range(s0, s1):
                char_bolds[idx] = b0 <= idx < b1
        else:
            for idx in range(s0, s1):
                char_bolds[idx] = False

    if matched_cnt == 0:
        return 0

    # Auto-extend blue to immediately adjacent outer quotation marks if omitted
    for i in range(max(1, fl_start + 1), f_hi):
        if char_colors[i] == "blue" and char_colors[i - 1] == "none" and fl_txt[i - 1] in ALL_OUTER_QUOTE_CHARS:
            char_colors[i - 1] = "blue"
    for i in range(f_hi - 2, fl_start - 1, -1):
        if char_colors[i] == "blue" and char_colors[i + 1] == "none" and fl_txt[i + 1] in ALL_OUTER_QUOTE_CHARS:
            char_colors[i + 1] = "blue"

    # Outer quotes & post-quote citations are never bold
    for i in range(fl_start, f_hi):
        if fl_txt[i] in ALL_OUTER_QUOTE_CHARS:
            char_bolds[i] = False
    for c0, c1 in find_post_quote_citation_spans(fl_txt):
        if c0 >= fl_start and c1 <= f_hi:
            for idx in range(c0, c1):
                char_bolds[idx] = False

    return matched_cnt


def _fill_missing_red_spans_locally(
    en_txt: str,
    en_colors: List[str],
    en_bolds: List[bool],
    en_start: int,
    fl_txt: str,
    fl_start: int,
    char_colors: List[str],
    char_bolds: List[bool],
    en_allows_bold: bool,
    en_end: Optional[int] = None,
    fl_end: Optional[int] = None,
) -> int:
    """
    Ensure every distinct red (`<RD>` / `<RB>`) span in `en_txt[en_start:en_end]` has a corresponding red span
    in `fl_txt[fl_start:fl_end]`. If some red spans were already matched (e.g. span 1 of 2), only fills the
    unmatched red span(s) in the non-overlapping window without clobbering already-matched spans!
    """
    e_hi = len(en_txt) if en_end is None else min(len(en_txt), en_end)
    f_hi = len(fl_txt) if fl_end is None else min(len(fl_txt), fl_end)
    en_sub_full = en_txt[en_start:e_hi]
    fl_sub_full = fl_txt[fl_start:f_hi]
    if not en_sub_full.strip() or not fl_sub_full.strip():
        return 0

    raw_segs = _compress_word_merged_style_segments(en_txt, en_colors, en_bolds, start=en_start, end=e_hi)
    red_reqs: List[Dict] = []
    meta_list: List[Tuple[bool, str, int, int]] = []
    rel_pos = 0
    for seg_txt, ck, bd in raw_segs:
        seg_len = len(seg_txt)
        s0, s1 = rel_pos, rel_pos + seg_len
        rel_pos = s1
        if ck == "red" and seg_txt.strip():
            sid = f"rd_{len(red_reqs)}"
            red_reqs.append(
                {
                    "span_id": sid,
                    "type": "up",
                    "old_en_in_col3": seg_txt,
                    "old_en_char_start": s0,
                    "old_en_char_end": s1,
                    "left_old_context": en_sub_full[max(0, s0 - 30) : s0],
                    "right_old_context": en_sub_full[s1 : min(len(en_sub_full), s1 + 30)],
                }
            )
            meta_list.append((bd and en_allows_bold, seg_txt, s0, s1))

    if not red_reqs:
        return 0

    got_red_runs = _count_distinct_true_runs([c == "red" for c in char_colors[:f_hi]], fl_txt[:f_hi], start=fl_start)
    if got_red_runs >= len(red_reqs):
        return 0

    aligned_map = local_align_col3_spans(fl_sub_full, en_sub_full, red_reqs, _locate_substring_fuzzy)
    if not aligned_map:
        return 0

    added = 0
    search_cur = fl_start
    fl_slice = fl_txt[:f_hi]
    for idx_r, req in enumerate(red_reqs):
        want_bd, _, _, _ = meta_list[idx_r]
        val = aligned_map.get(req["span_id"], "")
        sub = val.get("col3_substring", "") if isinstance(val, dict) else str(val or "")
        if not sub.strip():
            continue
        loc = _locate_substring_fuzzy(fl_slice, sub, start_cursor=search_cur, search_from=search_cur)
        if loc is None:
            loc = _locate_substring_fuzzy(fl_slice, sub.strip(), start_cursor=search_cur, search_from=search_cur)
        if loc is None or loc[0] < fl_start or loc[1] > f_hi:
            continue
        ms, me = loc
        search_cur = me
        existing_red_chars = sum(1 for k in range(ms, me) if not fl_txt[k].isspace() and char_colors[k] == "red")
        non_ws_len = max(1, sum(1 for k in range(ms, me) if not fl_txt[k].isspace()))
        if existing_red_chars / non_ws_len >= 0.45:
            continue
        for k in range(ms, me):
            char_colors[k] = "red"
            if want_bd and not fl_txt[k].isspace() and fl_txt[k] not in ALL_OUTER_QUOTE_CHARS:
                char_bolds[k] = True
        added += 1
    return added


def _align_spans_locally_onto_arrays(
    en_txt: str,
    en_colors: List[str],
    en_bolds: List[bool],
    en_start: int,
    fl_txt: str,
    fl_start: int,
    char_colors: List[str],
    char_bolds: List[bool],
    align_blue_bold: bool,
    align_red: bool,
    en_end: Optional[int] = None,
    fl_end: Optional[int] = None,
) -> int:
    """Offline quote-aware + proportional clause/word fallback alignment using `local_align_col3_spans`."""
    e_hi = len(en_txt) if en_end is None else min(len(en_txt), en_end)
    f_hi = len(fl_txt) if fl_end is None else min(len(fl_txt), fl_end)
    en_sub_full = en_txt[en_start:e_hi]
    fl_sub_full = fl_txt[fl_start:f_hi]
    if not en_sub_full.strip() or not fl_sub_full.strip():
        return 0

    # Pre-compute matched quote pairs inside `[en_start, e_hi)` <-> `[fl_start, f_hi)` for direct quote-locking!
    en_qs_sub = find_top_level_quotes(en_sub_full, start=0)
    fl_qs_sub = find_top_level_quotes(fl_sub_full, start=0)
    q_pair_map = dict(
        _match_quote_pairs_monotonic(en_sub_full, 0, en_qs_sub, fl_sub_full, 0, fl_qs_sub)
    )

    merged_segs = _compress_word_merged_style_segments(en_txt, en_colors, en_bolds, start=en_start, end=e_hi)
    spans_req: List[Dict] = []
    meta_by_id: Dict[str, Tuple[str, bool, str, Optional[int]]] = {}
    rel_pos = 0
    for seg_txt, ck, bd in merged_segs:
        seg_len = len(seg_txt)
        s0 = rel_pos
        s1 = rel_pos + seg_len
        rel_pos = s1
        if not seg_txt.strip() or not any(_is_word_char(c) for c in seg_txt):
            continue
        want = False
        if ck == "red" and align_red:
            want = True
        elif (ck == "blue" or (ck == "none" and bd)) and align_blue_bold:
            want = True
        if not want:
            continue

        # Check if `[s0, s1)` matches an entire top-level quote `en_qs_sub[ei]` (with or without outer quote marks)
        ts0, ts1 = s0, s1
        while ts0 < ts1 and en_sub_full[ts0].isspace():
            ts0 += 1
        while ts1 > ts0 and en_sub_full[ts1 - 1].isspace():
            ts1 -= 1
        matched_fi: Optional[int] = None
        for ei, (eqo, eqis, eqie, eqc) in enumerate(en_qs_sub):
            if ei in q_pair_map and abs(ts0 - eqo) <= 2 and abs(ts1 - eqc) <= 2:
                if ts0 <= eqis and ts1 >= eqie:
                    matched_fi = q_pair_map[ei]
                    break

        sid = f"sp_{len(spans_req)}"
        spans_req.append(
            {
                "span_id": sid,
                "type": "up",
                "old_en_in_col3": seg_txt,
                "old_en_char_start": s0,
                "old_en_char_end": s1,
                "left_old_context": en_sub_full[max(0, s0 - 30) : s0],
                "right_old_context": en_sub_full[s1 : min(len(en_sub_full), s1 + 30)],
            }
        )
        meta_by_id[sid] = (ck, bd, seg_txt, matched_fi)

    if not spans_req:
        return 0

    aligned_map = (
        local_align_col3_spans(fl_sub_full, en_sub_full, spans_req, _locate_substring_fuzzy)
        if any(meta_by_id[r["span_id"]][3] is None for r in spans_req)
        else {}
    )

    phrase_memory: Dict[str, str] = {}
    span_items: List[Dict] = []
    fl_search_cur = 0

    for req in spans_req:
        sid = req["span_id"]
        ck, bd, en_piece, matched_fi = meta_by_id[sid]
        norm_en_key = re.sub(r"[\s.,?!;:“”\"'’()]+", " ", en_piece.strip().lower()).strip()

        if matched_fi is not None:
            fqo, _, _, fqc = fl_qs_sub[matched_fi]
            sub_fl = fl_sub_full[fqo:fqc]
            fl_search_cur = max(fl_search_cur, fqc)
        else:
            sub_fl = aligned_map.get(sid, "") if aligned_map else ""
            if norm_en_key and " " in norm_en_key and norm_en_key in phrase_memory:
                prev_fl_phrase = phrase_memory[norm_en_key]
                repeat_pos = fl_sub_full.find(prev_fl_phrase, fl_search_cur)
                if repeat_pos != -1:
                    sub_fl = prev_fl_phrase
                    if (
                        en_piece.rstrip().endswith(".")
                        and repeat_pos + len(prev_fl_phrase) < len(fl_sub_full)
                        and fl_sub_full[repeat_pos + len(prev_fl_phrase)] == "."
                    ):
                        sub_fl = prev_fl_phrase + "."

            if not sub_fl:
                continue

            sub_fl = _trim_spurious_qa_or_paren_sentences(sub_fl, en_piece)

            # Trim trailing sentence punctuation on local match if Col 2 span did NOT end with punctuation
            en_r = en_piece.rstrip()
            if en_r and en_r[-1] not in _SPAN_END_PUNCT and sub_fl[-1] in _SPAN_END_PUNCT:
                trimmed_fl = sub_fl.rstrip(_SPAN_END_PUNCT)
                if trimmed_fl.strip():
                    sub_fl = trimmed_fl

            loc_adv = _locate_substring_fuzzy(fl_sub_full, sub_fl, start_cursor=fl_search_cur, search_from=fl_search_cur)
            if loc_adv is not None:
                fl_search_cur = loc_adv[1]

        if norm_en_key and " " in norm_en_key and norm_en_key not in phrase_memory:
            clean_mem = sub_fl.rstrip(MULTI_SCRIPT_END_PUNCT_CHARS)
            if len(clean_mem) >= 4:
                phrase_memory[norm_en_key] = clean_mem

        span_items.append(
            {
                "text": sub_fl,
                "blue": ck == "blue",
                "red": ck == "red",
                "bold": bd,
            }
        )

    en_allows_bold = any(en_bolds[k] for k in range(en_start, e_hi))
    return _apply_span_dicts_onto_arrays(
        fl_txt,
        fl_start,
        span_items,
        char_colors,
        char_bolds,
        en_allows_bold=en_allows_bold,
        fl_end=f_hi,
    )


_FELLOWSHIP_ALIGN_SYSTEM_PROMPT = """You are a precision multilingual typesetting alignment engine for trilingual manuscripts (Column 1: Chinese, Column 2: English with formatting tags, Column 3: Target Foreign Language).

In Column 2 (English), styled spans are marked with:
- <BB>...</BB> : Blue font (#0000FF) AND Bold (`"blue": true, "red": false, "bold": true`)
- <BL>...</BL> : Blue font ONLY, NOT Bold (`"blue": true, "red": false, "bold": false`)
- <BD>...</BD> : Bold ONLY, NOT Blue/Red (`"blue": false, "red": false, "bold": true`)
- <RB>...</RB> : Red font (#FF0000) AND Bold (`"blue": false, "red": true, "bold": true`)
- <RD>...</RD> : Red font ONLY, NOT Bold (`"blue": false, "red": true, "bold": false`)

Your task:
For each item, locate the EXACT corresponding verbatim substrings inside `col3_text` in their exact order of appearance, and return JSON:
{
  "results": [
    {
      "id": <item_id>,
      "spans": [
        {"text": "<exact verbatim substring copied from col3_text>", "blue": true, "red": false, "bold": false},
        {"text": "<exact verbatim substring copied from col3_text>", "blue": true, "red": false, "bold": true}
      ]
    }
  ]
}

STRICT RULES:
1. Every `text` MUST be copied character-for-character from `col3_text`. Do NOT translate or alter spelling/punctuation.
2. NEVER set `"bold": true` on `<BL>` or `<RD>` spans! Strictly mirror English's exact `(blue, red, bold)` combination!
3. Narrative text or Q&A sentences BETWEEN two styled spans (e.g. 'Do you understand this? (We do.)' / 'Apakah engkau mengerti? (Mengerti.)' / 'Isaiah answered:') that are unstyled in English MUST NEVER be merged into styled spans — keep each styled span separate so unstyled bridges stay plain!
4. When an English styled span is enclosed in quotation marks (`“...”` / `"..."` / `«...»`), its `col3_text` span MUST start right at the matching opening quote and end right at the matching closing quote (including the first word inside the quote, never bleeding onto preceding introducer words like 'that God will' / 'bahwa Tuhan akan')!
5. Outer quotation marks (“ ” « » „ “ ‘ ’) and citation parentheses like `(Matio 7:23)` MUST have `"bold": false`, while punctuation INSIDE a bolded quote stays inside the `"bold": true` span.
"""

_FELLOWSHIP_ALIGN_SCHEMA = {
    "type": "object",
    "properties": {
        "results": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "spans": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "text": {"type": "string"},
                                "blue": {"type": "boolean"},
                                "red": {"type": "boolean"},
                                "bold": {"type": "boolean"},
                            },
                            "required": ["text", "blue", "red", "bold"],
                        },
                    },
                },
                "required": ["id", "spans"],
            },
        }
    },
    "required": ["results"],
}


def _get_distinct_true_run_spans(flags: List[bool], text: str, start: int = 0) -> List[Tuple[int, int]]:
    spans: List[Tuple[int, int]] = []
    cur_s: Optional[int] = None
    last_t = start
    for i in range(start, len(flags)):
        if text[i].isspace():
            continue
        if flags[i]:
            if cur_s is None:
                cur_s = i
            last_t = i + 1
        else:
            if cur_s is not None:
                spans.append((cur_s, last_t))
                cur_s = None
    if cur_s is not None:
        spans.append((cur_s, last_t))
    return spans


def _count_distinct_true_runs(flags: List[bool], text: str, start: int = 0) -> int:
    return len(_get_distinct_true_run_spans(flags, text, start=start))


def _punct_class(ch: str) -> str:
    """Map multi-script punctuation onto a script-neutral class so Col 2 `:` pairs with Khmer `៖`, `.` with `។`/`။`/`।`, etc."""
    if ch in COLON_CHARS:
        return "colon"
    if ch in ".。\u17d4\u17d5\u104b\u0964\u0965\u0589\u06d4\u1362\u0f0d":
        return "stop"
    if ch in "?？\u061f\u037e\u1367":
        return "question"
    if ch in "!！":
        return "exclaim"
    if ch in ";；\u061b\u0387\u1364":
        return "semicolon"
    if ch in ",，\u060c\u1363\u104a":
        return "comma"
    if ch in ")）]":
        return "close"
    return ch


def _set_bold_at_char_offsets(p: ET.Element, idxs: Set[int]) -> int:
    """Turn ON bold (`<w:b/>` + `<w:bCs/>`) exactly for chars at `idxs` of `p` without touching any other run property."""
    if not idxs:
        return 0
    cuts: Set[int] = set()
    for i in idxs:
        cuts.add(i)
        cuts.add(i + 1)
    changed = 0
    for r_s, r_e, r_el in split_paragraph_runs_at_offsets(p, cuts):
        if r_e - r_s == 1 and r_s in idxs:
            set_run_bold(r_el, True)
            changed += 1
    if changed:
        _coalesce_adjacent_identical_runs_in_paragraph(p)
    return changed


def _mirror_en_punct_and_quote_bold_onto_col3(p_en: ET.Element, p_fl: ET.Element) -> int:
    """
    Final safety pass mirroring Col 2 bold onto Col 3 punctuation / quotation marks that the span aligners leave out:
      1. Trailing punctuation (Khmer `៖` `។`, Myanmar `။`, Hindi `।`, `:` `?` ...) directly after a bold word in Col 3 is bolded
         when Col 2 consistently bolds the punctuation that follows its bold words (e.g. `<b>Answer:</b>` -> `<b>ចម្លើយ៖</b>`)
         and never leaves such punctuation unbolded.
      2. Quotation marks of a matched quote pair are bolded in Col 3 when the corresponding Col 2 quotation mark is bold
         and the adjacent inner Col 3 text is bold.
    Only ADDS bold (`<w:b/>` + `<w:bCs/>`, required for complex scripts such as Khmer); never removes it.
    """
    en_txt, _en_cols, en_bds = _extract_char_styles(p_en, include_red=True)
    fl_txt, _fl_cols, fl_bds = _extract_char_styles(p_fl, include_red=True)
    if not en_txt.strip() or not fl_txt.strip() or not any(en_bds) or not any(fl_bds):
        return 0

    targets: Set[int] = set()

    # 1. Trailing punctuation inheriting bold from the preceding bold word (per punctuation class: colon / stop / ...)
    en_bold_follow: Set[str] = set()
    en_plain_follow: Set[str] = set()
    for k in range(1, len(en_txt)):
        if en_txt[k] in TRAILING_RUN_PUNCT_CHARS and en_bds[k - 1] and _is_word_char(en_txt[k - 1]):
            (en_bold_follow if en_bds[k] else en_plain_follow).add(_punct_class(en_txt[k]))
    mirror_classes = en_bold_follow - en_plain_follow
    if mirror_classes:
        for k in range(1, len(fl_txt)):
            if (
                not fl_bds[k]
                and fl_txt[k] in TRAILING_RUN_PUNCT_CHARS
                and _punct_class(fl_txt[k]) in mirror_classes
                and fl_bds[k - 1]
                and _is_word_char(fl_txt[k - 1])
            ):
                targets.add(k)

    # 2. Quotation marks mirrored per matched quote pair
    en_qs = find_top_level_quotes(en_txt)
    fl_qs = find_top_level_quotes(fl_txt)
    if en_qs and fl_qs:
        for ei, fi in _match_quote_pairs_monotonic(en_txt, 0, en_qs, fl_txt, 0, fl_qs):
            eqo, _eqs, _eqe, eqc = en_qs[ei]
            fqo, fqs, fqe, fqc = fl_qs[fi]
            if fqs >= fqe:
                continue
            first_in = fqs
            while first_in < fqe and fl_txt[first_in].isspace():
                first_in += 1
            last_in = fqe - 1
            while last_in > fqs and fl_txt[last_in].isspace():
                last_in -= 1
            if en_bds[eqo] and first_in < fqe and fl_bds[first_in] and not fl_bds[fqo]:
                targets.add(fqo)
            if en_bds[eqc - 1] and fl_bds[last_in] and not fl_bds[fqc - 1]:
                targets.add(fqc - 1)

    return _set_bold_at_char_offsets(p_fl, targets)


def sync_table_col3_blue_and_bold(
    tbl: ET.Element,
    api_pool: Optional[ApiKeyPool],
    model: str,
    api_mode: str,
    enable_ai_col3: bool = True,
    sync_red: bool = True,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict:
    """Synchronize Col 3 blue (#0000FF), optional red (#FF0000 when `sync_red=True`), and bold (<w:b/>)
    strictly mirroring Col 2 across all rows of `tbl`.
    """
    rows = tbl.findall(f"{W}tr")
    tier1_synced = 0
    skipped_existing = 0
    local_fallback_synced = 0
    ai_tasks: List[Dict] = []

    for r_idx, tr in enumerate(rows):
        tcs = tr.findall(f"{W}tc")
        if len(tcs) < 3:
            continue
        ps_zh = tcs[0].findall(f"{W}p")
        ps_en = tcs[1].findall(f"{W}p")
        ps_fl = tcs[2].findall(f"{W}p")

        next_tr = rows[r_idx + 1] if r_idx + 1 < len(rows) else None
        if r_idx == 0 and _is_main_title_table_row(tr, next_tr):
            en0_txt, en0_cols, _ = _extract_char_styles(ps_en[0], include_red=sync_red) if ps_en else ("", [], [])
            title_blue = (not en0_txt.strip()) or any(c == "blue" for c in en0_cols)
            title_red = sync_red and any(c == "red" for c in en0_cols) and not title_blue
            ck_title = "blue" if title_blue else ("red" if title_red else "none")
            for p_fl in ps_fl:
                apply_whole_paragraph_style(p_fl, color_kind=ck_title, bold=True)
            tier1_synced += 1
            continue

        pair_count = min(len(ps_en), len(ps_fl))
        for p_i in range(pair_count):
            p_en = ps_en[p_i]
            p_fl = ps_fl[p_i]
            p_zh = ps_zh[p_i] if p_i < len(ps_zh) else None

            en_txt, en_cols, en_bds = _extract_char_styles(p_en, include_red=sync_red)
            fl_txt, fl_orig_cols, fl_orig_bds = _extract_char_styles(p_fl, include_red=True)
            if not fl_txt.strip() or not en_txt.strip():
                continue

            en_non_ws = [i for i, ch in enumerate(en_txt) if not ch.isspace()]
            if not en_non_ws:
                continue

            # 1. Check whole-paragraph uniform style in Col 2
            distinct_en_styles = {(en_cols[i], en_bds[i]) for i in en_non_ws}
            if len(distinct_en_styles) == 1:
                u_col, u_bd = next(iter(distinct_en_styles))
                if (u_col, u_bd) == ("none", False):
                    zh_txt_chk, zh_cols_chk, zh_bds_chk = _extract_char_styles(p_zh, include_red=sync_red) if p_zh is not None else ("", [], [])
                    zh_plain = not any(c != "none" or b for ch, c, b in zip(zh_txt_chk, zh_cols_chk, zh_bds_chk) if not ch.isspace())
                    if zh_plain and (any(c == "blue" for c in fl_orig_cols) or any(fl_orig_bds)):
                        apply_whole_paragraph_style(p_fl, color_kind="none", bold=False, preserve_existing_red=not sync_red)
                    continue
                else:
                    apply_whole_paragraph_style(p_fl, color_kind=u_col, bold=u_bd)
                    fl_cits = find_post_quote_citation_spans(fl_txt)
                    if fl_cits and u_bd:
                        _, cur_c, cur_b = _extract_char_styles(p_fl, include_red=True)
                        for idx_c, ch_c in enumerate(fl_txt):
                            if ch_c in ALL_OUTER_QUOTE_CHARS:
                                cur_b[idx_c] = False
                        for cs, ce in fl_cits:
                            for idx_c in range(cs, ce):
                                cur_b[idx_c] = False
                        _write_char_styles_to_paragraph(p_fl, cur_c, cur_b)
                    tier1_synced += 1
                    continue

            # 1b. Numbered hymn stanza / item (`3  As far as...` -> `3.  فيما يتعلق...`) where number is unbolded and entire body is bold!
            m_en_stanza = re.match(r"^(\s*\d+[.．、)]?\s+)(\S.*)$", en_txt, re.DOTALL)
            m_fl_stanza = re.match(r"^(\s*[\d\u0660-\u0669\u06f0-\u06f9]+[.．、)]?\s+)(\S.*)$", fl_txt, re.DOTALL)
            if m_en_stanza and m_fl_stanza:
                en_num_idxs = [i for i in range(m_en_stanza.start(1), m_en_stanza.end(1)) if not en_txt[i].isspace()]
                en_body_idxs = [i for i in range(m_en_stanza.start(2), len(en_txt)) if not en_txt[i].isspace()]
                if en_num_idxs and en_body_idxs and not any(en_bds[i] for i in en_num_idxs) and all(en_bds[i] for i in en_body_idxs):
                    num_col = en_cols[en_num_idxs[0]]
                    body_styles = {(en_cols[i], en_bds[i]) for i in en_body_idxs}
                    if len(body_styles) == 1:
                        b_col, b_bd = next(iter(body_styles))
                        fl_split = m_fl_stanza.end(1)
                        fl_cols_new = [num_col] * fl_split + [b_col] * (len(fl_txt) - fl_split)
                        fl_bds_new = [False] * fl_split + [b_bd] * (len(fl_txt) - fl_split)
                        _write_char_styles_to_paragraph(p_fl, fl_cols_new, fl_bds_new)
                        tier1_synced += 1
                        continue

            # Prepare working style arrays for Col 3
            n_fl = len(fl_txt)
            preserve_fl_red = [c == "red" for c in fl_orig_cols]
            work_cols = list(fl_orig_cols)
            work_bds = list(fl_orig_bds)

            # 2. Deterministic Leading Prefix Synchronizer ('Question 10:' -> 'Swali la 10:', 'Answer:', '1.', etc.)
            en_rem_start = 0
            fl_rem_start = 0
            pfx_hit = _detect_leading_styled_prefix(en_txt, en_cols, en_bds, fl_txt)
            if pfx_hit is not None:
                en_rem_start, fl_rem_start, pfx_col, pfx_bd = pfx_hit
                fl_lead_ws = 0
                while fl_lead_ws < fl_rem_start and fl_txt[fl_lead_ws].isspace():
                    fl_lead_ws += 1
                for k in range(0, fl_rem_start):
                    if k < fl_lead_ws:
                        work_cols[k] = "none"
                        work_bds[k] = False
                    else:
                        work_cols[k] = pfx_col
                        work_bds[k] = pfx_bd

            # Check what styles exist in Col 2's remainder [en_rem_start:]
            en_rem_non_ws = [i for i in range(en_rem_start, len(en_txt)) if not en_txt[i].isspace()]
            en_rem_words = [i for i in en_rem_non_ws if _is_word_char(en_txt[i])]
            active_en_idxs = en_rem_words if en_rem_words else en_rem_non_ws
            en_rem_has_blue = any(en_cols[i] == "blue" for i in active_en_idxs)
            en_rem_has_bold = any(en_bds[i] for i in active_en_idxs)
            en_rem_has_red = sync_red and any(en_cols[i] == "red" for i in active_en_idxs)

            # If Col 2 remainder is completely plain, clear blue/bold on Col 3 remainder and finish!
            if not en_rem_has_blue and not en_rem_has_bold and not en_rem_has_red:
                for k in range(fl_rem_start, n_fl):
                    work_cols[k] = "red" if (not sync_red and preserve_fl_red[k]) else "none"
                    work_bds[k] = False
                _write_char_styles_to_paragraph(p_fl, work_cols, work_bds)
                tier1_synced += 1
                continue

            # If Col 2 remainder after a leading prefix (e.g. `<BL>Question 1:</BL> <BD>Entire question...</BD>`)
            # has 100% uniform style across all words, apply that uniform style deterministically to Col 3 remainder!
            rem_word_styles = {(en_cols[i], en_bds[i]) for i in active_en_idxs}
            if en_rem_start > 0 and fl_rem_start > 0 and len(rem_word_styles) == 1:
                r_col, r_bd = next(iter(rem_word_styles))
                r_bs, r_be = fl_rem_start, n_fl
                while r_bs < r_be and fl_txt[r_bs].isspace():
                    r_bs += 1
                while r_be > r_bs and fl_txt[r_be - 1].isspace():
                    r_be -= 1
                fl_cits_rem = find_post_quote_citation_spans(fl_txt) if r_bd else []
                for k in range(fl_rem_start, n_fl):
                    if r_col == "none" and not sync_red and preserve_fl_red[k]:
                        work_cols[k] = "red"
                    else:
                        work_cols[k] = r_col
                    is_outer_q = fl_txt[k] in ALL_OUTER_QUOTE_CHARS
                    is_in_cit = any(cs <= k < ce for cs, ce in fl_cits_rem)
                    work_bds[k] = bool(r_bd and (r_bs <= k < r_be) and not is_outer_q and not is_in_cit)
                _write_char_styles_to_paragraph(p_fl, work_cols, work_bds)
                tier1_synced += 1
                continue

            # 3. Strict Decoupling Guards on Col 3 remainder
            if not en_rem_has_bold:
                for k in range(fl_rem_start, n_fl):
                    work_bds[k] = False
            if not en_rem_has_blue:
                for k in range(fl_rem_start, n_fl):
                    if work_cols[k] == "blue":
                        work_cols[k] = "none"

            if en_rem_has_bold:
                en_qs_chk = find_top_level_quotes(en_txt, start=en_rem_start)
                fl_qs_chk = find_top_level_quotes(fl_txt, start=fl_rem_start)
                if en_qs_chk and all(
                    any(qi_s <= idx < qi_e for _, qi_s, qi_e, _ in en_qs_chk)
                    for idx in active_en_idxs
                    if en_bds[idx]
                ):
                    for k in range(fl_rem_start, n_fl):
                        if not any(fqi_s <= k < fqi_e for _, fqi_s, fqi_e, _ in fl_qs_chk):
                            work_bds[k] = False

            en_red_runs = _count_distinct_true_runs([c == "red" for c in en_cols], en_txt, start=en_rem_start) if sync_red else 0
            fl_red_runs = _count_distinct_true_runs([c == "red" for c in fl_orig_cols], fl_txt, start=fl_rem_start)
            fl_rem_has_red = fl_red_runs > 0
            need_align_red = en_rem_has_red and (fl_red_runs < en_red_runs)

            # 4. Quote-Anchored Partitioning & Deterministic Quote-Pair Locking
            need_align_bb = en_rem_has_blue or en_rem_has_bold
            bb_unresolved: List[Tuple[int, int, int, int]] = []
            if need_align_bb:
                bb_all_done, bb_unresolved = _partition_and_sync_col3_bb(
                    en_txt,
                    en_cols,
                    en_bds,
                    en_rem_start,
                    fl_txt,
                    fl_rem_start,
                    work_cols,
                    work_bds,
                    preserve_fl_red,
                )
                if bb_all_done:
                    need_align_bb = False
                    tier1_synced += 1

            # 5. For any remaining unresolved Blue/Bold subranges, validate existing Col 3 strictly or queue alignment
            pending_bb_subranges: List[Tuple[int, int, int, int]] = []
            if need_align_bb:
                for es, ee, fs, fe in bb_unresolved:
                    sub_en_words = [i for i in range(es, ee) if _is_word_char(en_txt[i])]
                    sub_has_bl = any(en_cols[i] == "blue" for i in sub_en_words)
                    sub_has_bd = any(en_bds[i] for i in sub_en_words)
                    if not sub_has_bl and not sub_has_bd:
                        for k in range(fs, fe):
                            if work_cols[k] == "blue":
                                work_cols[k] = "none"
                            if not (fl_rem_has_red and work_cols[k] == "red"):
                                work_bds[k] = False
                        continue

                    if not sub_has_bd:
                        for k in range(fs, fe):
                            if not (fl_rem_has_red and work_cols[k] == "red"):
                                work_bds[k] = False
                    if not sub_has_bl:
                        for k in range(fs, fe):
                            if work_cols[k] == "blue":
                                work_cols[k] = "none"

                    # Mirror bold onto matching blue runs first if Col 2 bold sits strictly inside Col 2 blue
                    if sub_has_bl:
                        en_bl_wruns = _get_word_separated_true_runs([c == "blue" for c in en_cols], en_txt, start=es, end=ee)
                        fl_bl_wruns = _get_word_separated_true_runs([c == "blue" for c in work_cols], fl_txt, start=fs, end=fe)
                        en_bd_only_in_bl = all(en_cols[i] == "blue" for i in sub_en_words if en_bds[i])
                        if len(en_bl_wruns) == len(fl_bl_wruns) > 0 and en_bd_only_in_bl:
                            fl_qs_loc = [q for q in find_top_level_quotes(fl_txt, start=fs) if q[3] <= fe]
                            fl_cits_loc = find_post_quote_citation_spans(fl_txt)
                            for k in range(fs, fe):
                                if not (fl_rem_has_red and work_cols[k] == "red"):
                                    work_bds[k] = False
                            for (eb0, eb1), (fb0, fb1) in zip(en_bl_wruns, fl_bl_wruns):
                                want_bd = any(en_bds[i] for i in range(eb0, eb1) if _is_word_char(en_txt[i]))
                                if want_bd:
                                    for k in range(fb0, fb1):
                                        if (
                                            fl_txt[k].isspace()
                                            or fl_txt[k] in ALL_OUTER_QUOTE_CHARS
                                            or any(cs <= k < ce for cs, ce in fl_cits_loc)
                                            or any(k == ce and fl_txt[k] in ".。։।" for _, ce in fl_cits_loc)
                                        ):
                                            continue
                                        work_bds[k] = True

                    if _subrange_col3_existing_is_trustworthy(
                        en_txt, en_cols, en_bds, es, ee, fl_txt, fs, fe, work_cols, work_bds
                    ):
                        for k in range(fs, fe):
                            if fl_txt[k] in ALL_OUTER_QUOTE_CHARS:
                                work_bds[k] = False
                        for c0, c1 in find_post_quote_citation_spans(fl_txt):
                            if c0 >= fs and c1 <= fe:
                                for k in range(c0, c1):
                                    work_bds[k] = False
                        skipped_existing += 1
                    else:
                        pending_bb_subranges.append((es, ee, fs, fe))

                if not pending_bb_subranges:
                    need_align_bb = False

            if not need_align_bb and not need_align_red:
                _write_char_styles_to_paragraph(p_fl, work_cols, work_bds)
                continue

            zh_full_str = _get_p_text(p_zh) if p_zh is not None else ""

            # If a single full-remainder BB subrange is pending, combine BB + Red into one unified task
            if (
                need_align_bb
                and len(pending_bb_subranges) == 1
                and pending_bb_subranges[0] == (en_rem_start, len(en_txt), fl_rem_start, n_fl)
            ):
                for k in range(fl_rem_start, n_fl):
                    if work_cols[k] == "blue":
                        work_cols[k] = "none"
                    if not (fl_rem_has_red and work_cols[k] == "red"):
                        work_bds[k] = False
                    if need_align_red and not fl_rem_has_red and work_cols[k] == "red":
                        work_cols[k] = "none"
                ai_tasks.append(
                    {
                        "row_idx": r_idx,
                        "p_fl": p_fl,
                        "en_txt": en_txt,
                        "en_cols": en_cols,
                        "en_bds": en_bds,
                        "en_rem_start": en_rem_start,
                        "en_rem_end": len(en_txt),
                        "en_rem_has_bold": en_rem_has_bold,
                        "en_red_runs": en_red_runs,
                        "fl_txt": fl_txt,
                        "fl_rem_start": fl_rem_start,
                        "fl_rem_end": n_fl,
                        "work_cols": work_cols,
                        "work_bds": work_bds,
                        "need_align_bb": True,
                        "need_align_red": need_align_red,
                        "annotated_en": format_annotated_source_v2(
                            _compress_word_merged_style_segments(en_txt, en_cols, en_bds, start=en_rem_start),
                            include_blue_bold=True,
                            include_red=need_align_red,
                        ),
                        "zh_text": zh_full_str,
                    }
                )
            else:
                # Queue bounded subrange BB task(s) without disturbing already-locked quotes/gaps!
                for es, ee, fs, fe in pending_bb_subranges:
                    for k in range(fs, fe):
                        if work_cols[k] == "blue":
                            work_cols[k] = "none"
                        if not (fl_rem_has_red and work_cols[k] == "red"):
                            work_bds[k] = False
                    sub_has_bd = any(en_bds[i] for i in range(es, ee) if _is_word_char(en_txt[i]))
                    ai_tasks.append(
                        {
                            "row_idx": r_idx,
                            "p_fl": p_fl,
                            "en_txt": en_txt,
                            "en_cols": en_cols,
                            "en_bds": en_bds,
                            "en_rem_start": es,
                            "en_rem_end": ee,
                            "en_rem_has_bold": sub_has_bd,
                            "en_red_runs": 0,
                            "fl_txt": fl_txt,
                            "fl_rem_start": fs,
                            "fl_rem_end": fe,
                            "work_cols": work_cols,
                            "work_bds": work_bds,
                            "need_align_bb": True,
                            "need_align_red": False,
                            "annotated_en": format_annotated_source_v2(
                                _compress_word_merged_style_segments(en_txt, en_cols, en_bds, start=es, end=ee),
                                include_blue_bold=True,
                                include_red=False,
                            ),
                            "zh_text": zh_full_str,
                        }
                    )
                if need_align_red:
                    if not fl_rem_has_red:
                        for k in range(fl_rem_start, n_fl):
                            if work_cols[k] == "red":
                                work_cols[k] = "none"
                    ai_tasks.append(
                        {
                            "row_idx": r_idx,
                            "p_fl": p_fl,
                            "en_txt": en_txt,
                            "en_cols": en_cols,
                            "en_bds": en_bds,
                            "en_rem_start": en_rem_start,
                            "en_rem_end": len(en_txt),
                            "en_rem_has_bold": en_rem_has_bold,
                            "en_red_runs": en_red_runs,
                            "fl_txt": fl_txt,
                            "fl_rem_start": fl_rem_start,
                            "fl_rem_end": n_fl,
                            "work_cols": work_cols,
                            "work_bds": work_bds,
                            "need_align_bb": False,
                            "need_align_red": True,
                            "annotated_en": format_annotated_source_v2(
                                _compress_word_merged_style_segments(en_txt, en_cols, en_bds, start=en_rem_start),
                                include_blue_bold=False,
                                include_red=True,
                            ),
                            "zh_text": zh_full_str,
                        }
                    )

    ai_synced = 0
    failed_rows: List[int] = []
    if ai_tasks:
        row_nums = sorted({t["row_idx"] + 1 for t in ai_tasks})
        can_use_ai = bool(enable_ai_col3 and api_pool is not None and len(api_pool) > 0)

        def _run_local_task(task: Dict) -> int:
            applied = _align_spans_locally_onto_arrays(
                task["en_txt"],
                task["en_cols"],
                task["en_bds"],
                task["en_rem_start"],
                task["fl_txt"],
                task["fl_rem_start"],
                task["work_cols"],
                task["work_bds"],
                align_blue_bold=task["need_align_bb"],
                align_red=task["need_align_red"],
                en_end=task["en_rem_end"],
                fl_end=task["fl_rem_end"],
            )
            if task["need_align_bb"]:
                _enforce_quote_boundary_consistency(
                    task["en_txt"],
                    task["en_cols"],
                    task["en_bds"],
                    task["en_rem_start"],
                    task["fl_txt"],
                    task["fl_rem_start"],
                    task["work_cols"],
                    task["work_bds"],
                    en_end=task["en_rem_end"],
                    fl_end=task["fl_rem_end"],
                )
            _write_char_styles_to_paragraph(task["p_fl"], task["work_cols"], task["work_bds"])
            return applied

        if not can_use_ai:
            for task in ai_tasks:
                if _run_local_task(task) > 0:
                    local_fallback_synced += 1
            if log_fn:
                mode_note = "纯本地模式" if not enable_ai_col3 else "未填写 API Key"
                log_fn(
                    f"   ℹ️ {mode_note}：第 {row_nums} 行段内引文/红蓝字已通过本地分句与引号对齐完成 {local_fallback_synced} 段同步。"
                )
        else:
            BATCH_SIZE = 3
            ai_dead = False
            for b_start in range(0, len(ai_tasks), BATCH_SIZE):
                batch = ai_tasks[b_start : b_start + BATCH_SIZE]
                if ai_dead:
                    for task in batch:
                        if _run_local_task(task) > 0:
                            local_fallback_synced += 1
                    continue

                payload_items = []
                for local_id, task in enumerate(batch):
                    payload_items.append(
                        {
                            "id": local_id,
                            "col1_chinese_ref": task["zh_text"][:1500],
                            "col2_annotated_english": task["annotated_en"],
                            "col3_text": task["fl_txt"][task["fl_rem_start"] : task["fl_rem_end"]],
                        }
                    )
                user_prompt = (
                    "Align the <BB>, <BL>, <BD>, <RB>, and <RD> spans from `col2_annotated_english` onto `col3_text`:\n"
                    + json.dumps(payload_items, ensure_ascii=False, indent=2)
                )
                try:
                    resp = call_gemini_json(
                        api_key=api_pool,
                        model=model,
                        system_instruction=_FELLOWSHIP_ALIGN_SYSTEM_PROMPT,
                        user_prompt=user_prompt,
                        json_schema=_FELLOWSHIP_ALIGN_SCHEMA,
                        api_mode=api_mode,
                        log_fn=log_fn,
                    )
                    res_list = resp.get("results", []) if isinstance(resp, dict) else []
                    by_id = {int(x.get("id", -1)): x.get("spans", []) for x in res_list if isinstance(x, dict)}
                    for local_id, task in enumerate(batch):
                        raw_spans = by_id.get(local_id, [])
                        spans = _sanitize_ai_span_items(
                            raw_spans,
                            task["en_txt"],
                            task["en_cols"],
                            task["en_bds"],
                            task["en_rem_start"],
                            task["en_rem_end"],
                        )
                        applied_n = _apply_span_dicts_onto_arrays(
                            task["fl_txt"],
                            task["fl_rem_start"],
                            spans,
                            task["work_cols"],
                            task["work_bds"],
                            en_allows_bold=task["en_rem_has_bold"],
                            fl_end=task["fl_rem_end"],
                        )
                        if applied_n == 0:
                            applied_n = _align_spans_locally_onto_arrays(
                                task["en_txt"],
                                task["en_cols"],
                                task["en_bds"],
                                task["en_rem_start"],
                                task["fl_txt"],
                                task["fl_rem_start"],
                                task["work_cols"],
                                task["work_bds"],
                                align_blue_bold=task["need_align_bb"],
                                align_red=task["need_align_red"],
                                en_end=task["en_rem_end"],
                                fl_end=task["fl_rem_end"],
                            )
                        else:
                            if task["need_align_bb"]:
                                has_any_bb_now = any(
                                    task["work_cols"][k] == "blue" or task["work_bds"][k]
                                    for k in range(task["fl_rem_start"], task["fl_rem_end"])
                                    if not task["fl_txt"][k].isspace()
                                )
                                if not has_any_bb_now:
                                    applied_n += _align_spans_locally_onto_arrays(
                                        task["en_txt"],
                                        task["en_cols"],
                                        task["en_bds"],
                                        task["en_rem_start"],
                                        task["fl_txt"],
                                        task["fl_rem_start"],
                                        task["work_cols"],
                                        task["work_bds"],
                                        align_blue_bold=True,
                                        align_red=False,
                                        en_end=task["en_rem_end"],
                                        fl_end=task["fl_rem_end"],
                                    )
                            if task["need_align_red"]:
                                applied_n += _fill_missing_red_spans_locally(
                                    task["en_txt"],
                                    task["en_cols"],
                                    task["en_bds"],
                                    task["en_rem_start"],
                                    task["fl_txt"],
                                    task["fl_rem_start"],
                                    task["work_cols"],
                                    task["work_bds"],
                                    en_allows_bold=task["en_rem_has_bold"],
                                    en_end=task["en_rem_end"],
                                    fl_end=task["fl_rem_end"],
                                )
                        if task["need_align_bb"]:
                            _enforce_quote_boundary_consistency(
                                task["en_txt"],
                                task["en_cols"],
                                task["en_bds"],
                                task["en_rem_start"],
                                task["fl_txt"],
                                task["fl_rem_start"],
                                task["work_cols"],
                                task["work_bds"],
                                en_end=task["en_rem_end"],
                                fl_end=task["fl_rem_end"],
                            )
                        _write_char_styles_to_paragraph(task["p_fl"], task["work_cols"], task["work_bds"])
                        if applied_n > 0:
                            ai_synced += 1
                            if log_fn:
                                log_fn(f"   ✓ 第 {task['row_idx'] + 1} 行第 3 列已精准还原 {applied_n} 处红蓝/加粗标记")
                except Exception as ai_ex:
                    ai_dead = True
                    friendly = format_friendly_api_error(ai_ex, total_keys=len(api_pool))
                    if log_fn:
                        log_fn(f"   ⚠️ {friendly} -> 已自动切换「本地位置估算模式」继续完成第 3 列标记")
                    for task in batch:
                        if _run_local_task(task) > 0:
                            local_fallback_synced += 1

    # Final pass: Col 3 punctuation / quotation marks follow Col 2 bold exactly (e.g. Khmer `៖` after bold `ចម្លើយ`)
    punct_bold_fixed = 0
    for tr in rows:
        tcs = tr.findall(f"{W}tc")
        if len(tcs) < 3:
            continue
        for p_en, p_fl in zip(tcs[1].findall(f"{W}p"), tcs[2].findall(f"{W}p")):
            punct_bold_fixed += _mirror_en_punct_and_quote_bold_onto_col3(p_en, p_fl)

    return {
        "tier1_synced": tier1_synced,
        "punct_bold_fixed": punct_bold_fixed,
        "skipped_existing": skipped_existing,
        "ai_paragraphs_total": len(ai_tasks),
        "ai_synced": ai_synced,
        "local_fallback_synced": local_fallback_synced,
        "failed_rows": sorted(set(failed_rows)),
    }


# ---------------- Step 7: Spacing, Standard Fonts, Thai Sizes & 3-Column Width Balancing ----------------

def _is_main_title_table_row(tr: ET.Element, next_tr: Optional[ET.Element] = None) -> bool:
    """Detect if Row 0 of a table is the Main Title Row (保留四号 14pt / 泰语 18pt)."""
    tcs = tr.findall(f"{W}tc")
    if len(tcs) < 2:
        return False
    c1_txt = _get_tc_text(tcs[0]).strip()
    c2_txt = _get_tc_text(tcs[1]).strip()
    if not c1_txt or len(c1_txt) > 80 or len(c2_txt) > 180:
        return False
    if '上面的交通' in c1_txt or 'Fellowship From' in c2_txt:
        return False
    # Exclude numbered subheadings / questions
    if re.match(r"^(?:[0-9IVX]+[．.、]|第[一二三四五六七八九十0-9]+条|问题\s*\d+|Question\s+\d+)", c1_txt, re.I):
        return False
    p0 = tcs[0].find(f"{W}p")
    if p0 is not None:
        jc = p0.find(f"{W}pPr/{W}jc")
        if jc is not None and jc.attrib.get(f"{W}val") == "center":
            return True
    for r in tcs[0].findall(f".//{W}r"):
        sz = r.find(f"{W}rPr/{W}sz")
        if sz is not None and sz.attrib.get(f"{W}val") in ("28", "36"):
            return True
    # Also recognize Row 0 main title when all non-ws runs in Col 1 & Col 2 are bold and followed by blank Row 1
    c1_runs = [r for r in tcs[0].findall(f".//{W}r") if "".join(t.text or "" for t in r.findall(f"{W}t")).strip()]
    c2_runs = [r for r in tcs[1].findall(f".//{W}r") if "".join(t.text or "" for t in r.findall(f"{W}t")).strip()]
    if c1_runs and all(is_run_bold(r) for r in c1_runs) and (not c2_runs or all(is_run_bold(r) for r in c2_runs)):
        if next_tr is None or _is_all_empty_row(next_tr):
            return True
    return False


def apply_curly_quotes_to_table(
    tbl: ET.Element,
    apply_curly_quotes_col2: bool = True,
    apply_curly_quotes_col3: bool = True,
) -> None:
    """Normalize straight quotes (" and ') to curly quotes (“ ” and ‘ ’) on Col 2 & Col 3 prior to span alignment."""
    for tr in tbl.findall(f"{W}tr"):
        tcs = tr.findall(f"{W}tc")
        for c_idx, tc in enumerate(tcs):
            if c_idx == 1 and apply_curly_quotes_col2:
                for p in tc.findall(f"{W}p"):
                    smart_curly_quotes_in_paragraph(p)
            elif c_idx == 2 and apply_curly_quotes_col3:
                for p in tc.findall(f"{W}p"):
                    smart_curly_quotes_in_paragraph(p)


def apply_font_sizes_to_paragraph(
    p: ET.Element,
    is_main_title_row: bool = False,
    col_idx: int = 2,
    font_name: str = "",
    title_sz: int = 28,
    body_sz: int = 24,
    citation_sz: int = 21,
    citation_hints: Optional[Dict] = None,
) -> int:
    """Apply standard font family + title/body/citation font sizes onto `p` (and its paragraph mark `<w:pPr>/<w:rPr>`)."""
    title_sz_s = str(title_sz)
    body_sz_s = str(body_sz)
    cit_sz_s = str(citation_sz)

    # Sync paragraph mark <w:pPr>/<w:rPr> font & size so Word's trailing pilcrow matches
    ppr = p.find(f"{W}pPr")
    if ppr is not None:
        p_rpr = ppr.find(f"{W}rPr")
        if p_rpr is None and font_name:
            p_rpr = ET.SubElement(ppr, f"{W}rPr")
        if p_rpr is not None:
            if font_name:
                set_rpr_font_family(p_rpr, font_name, col_idx)
            set_rpr_font_size(p_rpr, title_sz_s if is_main_title_row else body_sz_s)

    if is_main_title_row:
        for r in p.findall(f"{W}r"):
            if font_name:
                set_run_font_family(r, font_name, col_idx)
            set_run_font_size(r, title_sz_s)
        return 0

    full_txt = _get_p_text(p)
    if not full_txt:
        for r in p.findall(f"{W}r"):
            if font_name:
                set_run_font_family(r, font_name, col_idx)
            set_run_font_size(r, body_sz_s)
        return 0

    if col_idx == 2:
        cit_items = find_col3_citation_spans_with_hints(full_txt, hints=citation_hints)
    else:
        base_cits = find_post_quote_citation_spans(full_txt)
        if citation_hints and citation_hints.get("whole_para_citation"):
            cit_items = [(0, len(full_txt), None)]
        else:
            cit_items = [(s0, s1, None) for s0, s1 in base_cits]

    if not cit_items:
        for r in p.findall(f"{W}r"):
            if font_name:
                set_run_font_family(r, font_name, col_idx)
            set_run_font_size(r, body_sz_s)
        _coalesce_adjacent_identical_runs_in_paragraph(p)
        return 0

    cuts: Set[int] = set()
    for s0, s1, _ in cit_items:
        cuts.add(s0)
        cuts.add(s1)

    sliced_runs = split_paragraph_runs_at_offsets(p, cuts)
    for r_s, r_e, r_el in sliced_runs:
        if font_name:
            set_run_font_family(r_el, font_name, col_idx)
        matched_cit = next(((c0, c1, bl_ov) for c0, c1, bl_ov in cit_items if r_s >= c0 and r_e <= c1), None)
        if matched_cit is not None:
            set_run_font_size(r_el, cit_sz_s)
            if col_idx == 2:
                # Citations in Col 3 are NEVER bold, and match Col 2's blue/non-blue state
                set_run_bold(r_el, False)
                _, _, bl_ov = matched_cit
                if bl_ov is True:
                    set_run_color_kind(r_el, "blue")
                elif bl_ov is False:
                    set_run_color_kind(r_el, "none")
        else:
            set_run_font_size(r_el, body_sz_s)

    # Also ensure non-text runs (if any) get font family
    if font_name:
        for r in p.findall(f"{W}r"):
            set_run_font_family(r, font_name, col_idx)
    _coalesce_adjacent_identical_runs_in_paragraph(p)

    return len(cit_items)


def capture_table_citation_hints(tbl: ET.Element) -> Dict[Tuple[int, int], Dict]:
    """Pre-capture Col 1 & Col 2 citation hints (including original w:sz='21') per `(row_idx, p_idx)`."""
    hints_map: Dict[Tuple[int, int], Dict] = {}
    for r_idx, tr in enumerate(tbl.findall(f"{W}tr")):
        tcs = tr.findall(f"{W}tc")
        if len(tcs) < 3:
            continue
        ps_zh = tcs[0].findall(f"{W}p")
        ps_en = tcs[1].findall(f"{W}p")
        ps_fl = tcs[2].findall(f"{W}p")
        for p_i in range(len(ps_fl)):
            p_zh = ps_zh[p_i] if p_i < len(ps_zh) else None
            p_en = ps_en[p_i] if p_i < len(ps_en) else None
            hints_map[(r_idx, p_i)] = extract_paragraph_source_citation_hints(p_zh, p_en)
    return hints_map


def enforce_table_spacing_and_typography(
    tbl: ET.Element,
    apply_curly_quotes_col2: bool = False,
    apply_curly_quotes_col3: bool = False,
    lang_code: str = "AUTO",
    lang_typo: Optional[Dict] = None,
    citation_hints_map: Optional[Dict[Tuple[int, int], Dict]] = None,
) -> int:
    """Apply standard fonts (Col 1 宋体, Col 2 Georgia, Col 3 get_lang_typography), Thai/standard sizes,
    cross-column & multi-script citation sizing, and exact 20pt line spacing.
    """
    if apply_curly_quotes_col2 or apply_curly_quotes_col3:
        apply_curly_quotes_to_table(tbl, apply_curly_quotes_col2, apply_curly_quotes_col3)

    if citation_hints_map is None:
        citation_hints_map = capture_table_citation_hints(tbl)

    typo = lang_typo if lang_typo is not None else get_lang_typography(lang_code)
    col3_font = str(typo.get("font", "")).strip()
    col3_title_sz = int(typo.get("title_sz", 28))
    col3_body_sz = int(typo.get("body_sz", 24))
    col3_cit_sz = int(typo.get("citation_sz", 21))
    col3_line_dxa = int(typo.get("line_dxa", 400))

    rows = tbl.findall(f"{W}tr")
    citation_total = 0

    for r_idx, tr in enumerate(rows):
        next_tr = rows[r_idx + 1] if r_idx + 1 < len(rows) else None
        is_title_row = r_idx == 0 and _is_main_title_table_row(tr, next_tr)
        tcs = tr.findall(f"{W}tc")
        for c_idx, tc in enumerate(tcs):
            if c_idx == 0:
                c_font, c_tsz, c_bsz, c_csz, c_ldxa = "宋体", 28, 24, 21, 400
            elif c_idx == 1:
                c_font, c_tsz, c_bsz, c_csz, c_ldxa = "Georgia", 28, 24, 21, 400
            else:
                c_font, c_tsz, c_bsz, c_csz, c_ldxa = col3_font, col3_title_sz, col3_body_sz, col3_cit_sz, col3_line_dxa

            for p_idx, p in enumerate(tc.findall(f"{W}p")):
                ppr = p.find(f"{W}pPr")
                if ppr is None:
                    ppr = ET.Element(f"{W}pPr")
                    p.insert(0, ppr)
                sp = _upsert_ppr_child(ppr, "spacing")
                for rm_attr in ("beforeLines", "afterLines", "beforeAutospacing", "afterAutospacing"):
                    sp.attrib.pop(f"{W}{rm_attr}", None)
                sp.attrib[f"{W}before"] = "0"
                sp.attrib[f"{W}after"] = "0"
                sp.attrib[f"{W}line"] = str(c_ldxa)
                sp.attrib[f"{W}lineRule"] = "exact"
                _sort_ppr_children(ppr)

                p_hints = citation_hints_map.get((r_idx, p_idx))
                citation_total += apply_font_sizes_to_paragraph(
                    p,
                    is_main_title_row=is_title_row,
                    col_idx=c_idx,
                    font_name=c_font,
                    title_sz=c_tsz,
                    body_sz=c_bsz,
                    citation_sz=c_csz,
                    citation_hints=p_hints,
                )

    return citation_total


def _estimate_visual_dxa_length(text: str, half_pt_sz: int = 24) -> float:
    """
    Estimate effective horizontal unwrapped line length (in dxa, including word-wrap raggedness)
    for a single paragraph at `half_pt_sz` (default 24 = 12pt) to equalize vertical column heights
    across ALL scripts (CJK, Latin/Cyrillic, Khmer, Lao, Thai, Myanmar, Devanagari, Arabic, etc.).
    """
    if not text:
        return 0.0
    sz_scale = max(0.6, float(half_pt_sz) / 24.0)
    total = 0.0
    se_asian_chars = 0
    latin_chars = 0
    non_ws_chars = 0

    prev_is_coeng = False
    for ch in text:
        if ch in "\r\n":
            continue
        cat = unicodedata.category(ch)
        cp = ord(ch)
        if cp == 0x17D2:  # Khmer coeng (makes next consonant subscript, 0 horizontal advance)
            prev_is_coeng = True
            continue
        if prev_is_coeng:
            prev_is_coeng = False
            continue
        if cat in ("Mn", "Me", "Cf"):
            continue
        if ch == " ":
            total += 68.0 * sz_scale
            continue
        non_ws_chars += 1
        if cat == "Mc":
            # Spacing vowel signs (Khmer ា, ើ, ៅ, Devanagari ी, ा, etc.) DO occupy horizontal width!
            total += 82.0 * sz_scale
        elif (
            0x4E00 <= cp <= 0x9FFF
            or 0x3400 <= cp <= 0x4DBF
            or 0x3000 <= cp <= 0x303F
            or 0xFF00 <= cp <= 0xFFEF
            or 0xAC00 <= cp <= 0xD7AF
        ):
            total += 240.0 * sz_scale
        elif 0x1780 <= cp <= 0x17FF:  # Khmer (Leelawadee UI wide glyphs + cluster wrapping)
            total += 168.0 * sz_scale
            se_asian_chars += 1
        elif 0x0E80 <= cp <= 0x0EFF:  # Lao (DokChampa wide rounded glyphs + phrase wrapping)
            total += 162.0 * sz_scale
            se_asian_chars += 1
        elif 0x1000 <= cp <= 0x109F:  # Myanmar
            total += 155.0 * sz_scale
            se_asian_chars += 1
        elif 0x0E00 <= cp <= 0x0E7F:  # Thai (Note: Angsana New is condensed per pt)
            total += 112.0 * sz_scale
            se_asian_chars += 1
        elif 0x0900 <= cp <= 0x0DFF:  # Devanagari / Indic scripts
            total += 145.0 * sz_scale
            latin_chars += 1
        elif ch.isupper():
            total += 152.0 * sz_scale
            latin_chars += 1
        else:
            total += 122.0 * sz_scale
            latin_chars += 1

    if non_ws_chars > 0:
        # Word-wrap ragged right margin factor: CJK wraps at any char (~1.03x); space/cluster scripts
        # leave unused space at the end of wrapped lines (~1.12x for Latin, ~1.22x for Khmer/Lao phrases).
        if se_asian_chars > non_ws_chars * 0.35:
            total *= 1.22
        elif latin_chars > non_ws_chars * 0.35:
            total *= 1.11
        else:
            total *= 1.03
    return total


def _solve_equal_height_widths(
    row_para_dxa: List[Tuple[List[float], List[float], List[float]]],
    line_dxas: Tuple[int, int, int],
    total_w: int,
) -> Tuple[int, int, int]:
    """
    Find `(w1, w2, w3)` summing to `total_w` that minimizes total row-by-row vertical height
    discrepancy across all 3 columns after content wrapping — adapting automatically to ANY
    language (whether `20:35:45`, `18:27:55`, or `30:33:37`)!
    """
    CELL_PAD_DXA = 216
    if not row_para_dxa:
        w1 = int(round(total_w * 0.26))
        w2 = int(round(total_w * 0.37))
        return w1, w2, total_w - w1 - w2

    def _loss(r1: float, r2: float) -> float:
        r3 = 1.0 - r1 - r2
        u1 = max(1200.0, total_w * r1 - CELL_PAD_DXA)
        u2 = max(1400.0, total_w * r2 - CELL_PAD_DXA)
        u3 = max(1500.0, total_w * r3 - CELL_PAD_DXA)
        usables = (u1, u2, u3)
        total_loss = 0.0
        col_totals = [0.0, 0.0, 0.0]
        for p_lists in row_para_dxa:
            h_cols = [0.0, 0.0, 0.0]
            for c_i in range(3):
                u_c = usables[c_i]
                ld = line_dxas[c_i]
                lines_c = 0
                for pdxa in p_lists[c_i]:
                    if pdxa <= 1.0:
                        lines_c += 1
                    else:
                        lines_c += max(1, int((pdxa + u_c - 1.0) // u_c))
                h_cols[c_i] = lines_c * ld
                col_totals[c_i] += h_cols[c_i]
            gap = max(h_cols) - min(h_cols)
            total_loss += gap * gap
        # Also penalize overall cumulative column height imbalance across the whole table
        tot_gap = max(col_totals) - min(col_totals)
        return total_loss + 0.35 * (tot_gap * tot_gap) / max(1, len(row_para_dxa))

    # Coarse grid search (step = 0.01) within readable column bounds:
    # Col 1 Chinese: 16% .. 38% | Col 2 English: 20% .. 48% | Col 3 Foreign: 22% .. 60%
    best_r1, best_r2 = 0.25, 0.36
    best_score = float("inf")
    for i1 in range(16, 39):
        r1 = i1 / 100.0
        for i2 in range(20, 49):
            r2 = i2 / 100.0
            r3 = 1.0 - r1 - r2
            if r3 < 0.22 or r3 > 0.60:
                continue
            sc = _loss(r1, r2)
            if sc < best_score:
                best_score = sc
                best_r1, best_r2 = r1, r2

    # Fine local refinement (step = 0.0025)
    for d1 in range(-4, 5):
        r1 = best_r1 + d1 * 0.0025
        if not (0.16 <= r1 <= 0.38):
            continue
        for d2 in range(-4, 5):
            r2 = best_r2 + d2 * 0.0025
            r3 = 1.0 - r1 - r2
            if not (0.20 <= r2 <= 0.48 and 0.22 <= r3 <= 0.60):
                continue
            sc = _loss(r1, r2)
            if sc < best_score:
                best_score = sc
                best_r1, best_r2 = r1, r2

    w1 = int(round(total_w * best_r1))
    w2 = int(round(total_w * best_r2))
    w3 = total_w - w1 - w2
    return w1, w2, w3


def _ensure_standard_table_borders(tblPr: ET.Element) -> None:
    tblBorders = tblPr.find(f"{W}tblBorders")
    if tblBorders is not None:
        return
    tblBorders = ET.Element(f"{W}tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b_el = ET.SubElement(tblBorders, f"{W}{side}")
        b_el.attrib[f"{W}val"] = "single"
        b_el.attrib[f"{W}sz"] = "4"
        b_el.attrib[f"{W}space"] = "0"
        b_el.attrib[f"{W}color"] = "auto"
    tblLayout = tblPr.find(f"{W}tblLayout")
    if tblLayout is not None:
        tblPr.insert(list(tblPr).index(tblLayout), tblBorders)
    else:
        tblPr.append(tblBorders)


# ---------------- Paragraph Layout: keep first-line indent & justification ----------------

_IND_FIRST_ATTRS = ("firstLine", "firstLineChars")
_IND_BLOCK_ATTRS = ("left", "leftChars", "start", "startChars", "hanging", "hangingChars")


def _ind_val(ind: Optional[ET.Element], names: Sequence[str]) -> bool:
    if ind is None:
        return False
    return any((ind.attrib.get(f"{W}{n}") or "0").strip() not in ("", "0") for n in names)


def bake_style_indent_and_alignment(root: ET.Element, styles_root: Optional[ET.Element]) -> int:
    """
    Write the `w:ind` / `w:jc` a table paragraph inherits from its own document's styles onto the paragraph itself.
    Merged parts are saved with Part 1's styles.xml, so anything left in Part 2..N's styles would silently disappear.
    """
    if styles_root is None:
        return 0
    styles: Dict[str, ET.Element] = {}
    default_id = ""
    for st in styles_root.findall(f"{W}style"):
        if st.attrib.get(f"{W}type") != "paragraph":
            continue
        sid = st.attrib.get(f"{W}styleId", "")
        styles[sid] = st
        if st.attrib.get(f"{W}default") in ("1", "true"):
            default_id = sid
    doc_ppr = styles_root.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr")

    cache: Dict[str, Tuple[Dict[str, str], Optional[str]]] = {}

    def _resolve(sid: str) -> Tuple[Dict[str, str], Optional[str]]:
        if sid in cache:
            return cache[sid]
        chain: List[Optional[ET.Element]] = []
        cur, seen = sid, set()
        while cur in styles and cur not in seen:
            seen.add(cur)
            chain.append(styles[cur].find(f"{W}pPr"))
            based = styles[cur].find(f"{W}basedOn")
            cur = based.attrib.get(f"{W}val", "") if based is not None else ""
        chain.append(doc_ppr)
        ind_attrs: Dict[str, str] = {}
        jc_val: Optional[str] = None
        for ppr in reversed(chain):
            if ppr is None:
                continue
            ind = ppr.find(f"{W}ind")
            if ind is not None:
                ind_attrs.update(ind.attrib)
            jc = ppr.find(f"{W}jc")
            if jc is not None:
                jc_val = jc.attrib.get(f"{W}val") or jc_val
        cache[sid] = (ind_attrs, jc_val)
        return cache[sid]

    changed = 0
    for tbl in root.iter(f"{W}tbl"):
        for p in tbl.iter(f"{W}p"):
            ppr = p.find(f"{W}pPr")
            ps = ppr.find(f"{W}pStyle") if ppr is not None else None
            sid = ps.attrib.get(f"{W}val", "") if ps is not None else ""
            ind_attrs, jc_val = _resolve(sid if sid in styles else default_id)
            # A list paragraph gets its indent from numbering.xml, which outranks the style
            is_list = ppr is not None and ppr.find(f"{W}numPr") is not None
            need_ind = bool(ind_attrs) and not is_list
            need_jc = bool(jc_val) and (ppr is None or ppr.find(f"{W}jc") is None)
            if not need_ind and not need_jc:
                continue
            if ppr is None:
                ppr = ET.Element(f"{W}pPr")
                p.insert(0, ppr)
            if need_ind:
                ind = _upsert_ppr_child(ppr, "ind")
                own_first = any(f"{W}{a}" in ind.attrib for a in _IND_FIRST_ATTRS + ("hanging", "hangingChars"))
                for k, v in ind_attrs.items():
                    if own_first and _local_attr(k) in _IND_FIRST_ATTRS + ("hanging", "hangingChars"):
                        continue
                    ind.attrib.setdefault(k, v)
            if need_jc:
                _upsert_ppr_child(ppr, "jc").attrib[f"{W}val"] = str(jc_val)
            changed += 1
    return changed


def _local_attr(name: str) -> str:
    return name.rsplit("}", 1)[-1]


# Hebrew, Arabic (incl. Persian / Urdu letters), Syriac, Thaana, N'Ko and the Arabic / Hebrew presentation forms
_RTL_CHAR_RE = re.compile(r"[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]")


def _is_rtl_text(text: str) -> bool:
    letters = [ch for ch in text if ch.isalpha()]
    return bool(letters) and sum(bool(_RTL_CHAR_RE.match(ch)) for ch in letters) / len(letters) >= 0.3


def _turn_on(el: ET.Element) -> None:
    el.attrib.pop(f"{W}val", None)


def apply_rtl_layout_to_col3(tbl: Optional[ET.Element]) -> int:
    """
    Make right-to-left Col 3 text (Arabic, Hebrew, Persian, Urdu) read right to left as a whole and in every run:
    `w:bidi` on the paragraph, `w:rtl` on its runs, justified unless centered. Runs holding only Latin text stay LTR.
    """
    if tbl is None:
        return 0
    changed = 0
    for tr in tbl.findall(f"{W}tr"):
        tcs = tr.findall(f"{W}tc")
        if len(tcs) < 3:
            continue
        for p in tcs[2].findall(f"{W}p"):
            if not _is_rtl_text(_get_p_text(p)):
                continue
            before = ET.tostring(p)
            ppr = p.find(f"{W}pPr")
            if ppr is None:
                ppr = ET.Element(f"{W}pPr")
                p.insert(0, ppr)
            _turn_on(_upsert_ppr_child(ppr, "bidi"))
            # In a bidi paragraph Word reads jc="right" as the END side, i.e. the left edge, so a paragraph that was
            # merely right-aligned to imitate RTL has to be justified instead.
            jc = _upsert_ppr_child(ppr, "jc")
            if jc.attrib.get(f"{W}val") != "center":
                jc.attrib[f"{W}val"] = "both"
            mark = ppr.find(f"{W}rPr")
            if mark is not None:
                _turn_on(_upsert_rpr_child(mark, "rtl"))
            for run in p.iter(f"{W}r"):
                txt = "".join(t.text or "" for t in run.findall(f"{W}t"))
                if not txt or (not _RTL_CHAR_RE.search(txt) and any(ch.isalpha() for ch in txt)):
                    continue
                rpr = _ensure_rpr(run)
                # RTL runs are drawn with the complex-script twins of bold / size / font
                if is_run_bold(run):
                    _turn_on(_upsert_rpr_child(rpr, "bCs"))
                sz = rpr.find(f"{W}sz")
                if sz is not None and rpr.find(f"{W}szCs") is None:
                    _upsert_rpr_child(rpr, "szCs").attrib[f"{W}val"] = sz.attrib.get(f"{W}val", "24")
                fonts = rpr.find(f"{W}rFonts")
                if fonts is not None and not any(_local_attr(k).lower() in ("cs", "cstheme") for k in fonts.attrib):
                    font = fonts.attrib.get(f"{W}ascii")
                    if font:
                        fonts.attrib[f"{W}cs"] = font
                _turn_on(_upsert_rpr_child(rpr, "rtl"))
            changed += ET.tostring(p) != before
    return changed


def restore_col3_indent_and_justification(tbl: Optional[ET.Element]) -> int:
    """
    Give Col 3 body paragraphs the first-line indent and justification of the matching Col 2 (else Col 1) paragraph
    when the translator's copy lost them. Centered / right-aligned, list and block-indented paragraphs are left alone.
    """
    if tbl is None:
        return 0
    changed = 0
    for tr in tbl.findall(f"{W}tr"):
        tcs = tr.findall(f"{W}tc")
        if len(tcs) < 3:
            continue
        cols = [
            [p for p in tc.findall(f"{W}p") if not _is_effectively_empty_paragraph(p)] for tc in tcs[:3]
        ]
        for idx, p in enumerate(cols[2]):
            ppr = p.find(f"{W}pPr")
            if ppr is not None and ppr.find(f"{W}numPr") is not None:
                continue
            jc = ppr.find(f"{W}jc") if ppr is not None else None
            jc_val = jc.attrib.get(f"{W}val", "") if jc is not None else ""
            if jc_val in ("center", "right", "end", "distribute"):
                continue
            ref_pprs = [
                ref.find(f"{W}pPr")
                for col in (cols[1], cols[0])
                if col
                for ref in (col[min(idx, len(col) - 1)],)
            ]
            ref_pprs = [x for x in ref_pprs if x is not None]
            ref_jcs = [x.find(f"{W}jc") for x in ref_pprs]
            ref_jc_vals = [x.attrib.get(f"{W}val", "") for x in ref_jcs if x is not None]
            if "center" in ref_jc_vals:
                continue
            touched = False
            ind = ppr.find(f"{W}ind") if ppr is not None else None
            if not _ind_val(ind, _IND_FIRST_ATTRS + _IND_BLOCK_ATTRS):
                ref_ind = next(
                    (x.find(f"{W}ind") for x in ref_pprs if _ind_val(x.find(f"{W}ind"), _IND_FIRST_ATTRS)), None
                )
                if ref_ind is not None:
                    if ppr is None:
                        ppr = ET.Element(f"{W}pPr")
                        p.insert(0, ppr)
                    new_ind = _upsert_ppr_child(ppr, "ind")
                    for a in _IND_FIRST_ATTRS:
                        v = ref_ind.attrib.get(f"{W}{a}")
                        if v is not None:
                            new_ind.attrib[f"{W}{a}"] = v
                    touched = True
            if jc_val != "both" and "both" in ref_jc_vals:
                if ppr is None:
                    ppr = ET.Element(f"{W}pPr")
                    p.insert(0, ppr)
                _upsert_ppr_child(ppr, "jc").attrib[f"{W}val"] = "both"
                touched = True
            changed += touched
    return changed


def balance_three_column_widths(
    root: ET.Element,
    tbl: ET.Element,
    lang_typo: Optional[Dict] = None,
) -> Tuple[int, int, int]:
    """Strip any staggered gridSpan/gridBefore/vMerge props, rebuild a strict 3-column <w:tblGrid>,
    and dynamically solve for `(w1, w2, w3)` using TrueType-calibrated discrete token-wrap simulation
    & CJK integer-character grid alignment so rendered heights of all 3 columns match tightly.
    """
    strip_staggered_grid_props_from_table(tbl)

    total_w = 0
    sect = root.find(f".//{W}sectPr")
    if sect is not None:
        pgSz = sect.find(f"{W}pgSz")
        pgMar = sect.find(f"{W}pgMar")
        if pgSz is not None:
            try:
                pw = int(float(pgSz.attrib.get(f"{W}w", "16838")))
                ml = int(float(pgMar.attrib.get(f"{W}left", "1134"))) if pgMar is not None else 1134
                mr = int(float(pgMar.attrib.get(f"{W}right", "1134"))) if pgMar is not None else 1134
                if pw - ml - mr >= 6000:
                    total_w = pw - ml - mr
            except ValueError:
                pass

    tblPr = tbl.find(f"{W}tblPr")
    if tblPr is None:
        tblPr = ET.Element(f"{W}tblPr")
        tbl.insert(0, tblPr)

    if total_w < 6000:
        tblW_existing = tblPr.find(f"{W}tblW")
        if tblW_existing is not None and tblW_existing.attrib.get(f"{W}type") == "dxa":
            try:
                total_w = int(float(tblW_existing.attrib.get(f"{W}w", "0")))
            except ValueError:
                total_w = 0
    if total_w < 6000:
        total_w = 14570

    col3_bsz = int((lang_typo or {}).get("body_sz", 24))
    col3_ldxa = int((lang_typo or {}).get("line_dxa", 400))
    col3_font = str((lang_typo or {}).get("font", "") or "")
    col_szs = (24, 24, col3_bsz)
    line_dxas = (400, 400, col3_ldxa)

    extract_fn = getattr(docx_xml_utils, "_extract_cell_wrap_paragraphs", None)
    solve_fn = getattr(docx_xml_utils, "solve_equal_height_three_col_widths", None)
    pad_fn = getattr(docx_xml_utils, "_extract_table_cell_padding_dxa", None)
    det_font_fn = getattr(docx_xml_utils, "_detect_col_dominant_font_name", None)
    valign_fn = getattr(docx_xml_utils, "_normalize_body_row_valign_top", None)

    if callable(extract_fn) and callable(solve_fn):
        cell_pad_dxa = pad_fn(tbl) if callable(pad_fn) else 216
        rows_3 = [tr for tr in tbl.findall(f"{W}tr") if len(tr.findall(f"{W}tc")) == 3]
        f0 = det_font_fn(rows_3, 0, default_font="宋体") if callable(det_font_fn) else "宋体"
        f1 = det_font_fn(rows_3, 1, default_font="Georgia") if callable(det_font_fn) else "Georgia"
        f2 = col3_font or (det_font_fn(rows_3, 2, default_font="") if callable(det_font_fn) else "")
        col_fonts = (f0, f1, f2)
        row_models = []
        for tr in rows_3:
            tcs = tr.findall(f"{W}tc")
            if callable(valign_fn):
                valign_fn(tr, tcs)
            r_cols = []
            has_any = False
            for c_i in range(3):
                pm_c, ok_c = extract_fn(
                    tcs[c_i],
                    default_half_pt_sz=col_szs[c_i],
                    default_font=col_fonts[c_i],
                    default_line_dxa=line_dxas[c_i],
                    include_deletions=False,
                )
                if ok_c:
                    has_any = True
                r_cols.append(pm_c)
            if has_any:
                row_models.append((r_cols[0], r_cols[1], r_cols[2]))
        w1, w2, w3 = solve_fn(row_models, total_w=total_w, cell_pad_dxa=cell_pad_dxa, col0_char_dxa=240.0)
    else:
        row_para_dxa: List[Tuple[List[float], List[float], List[float]]] = []
        for tr in tbl.findall(f"{W}tr"):
            tcs = tr.findall(f"{W}tc")
            if len(tcs) < 3:
                continue
            p_lists: List[List[float]] = [[], [], []]
            has_any = False
            for c_i in range(3):
                for p in tcs[c_i].findall(f"{W}p"):
                    ptxt = _get_p_text(p)
                    if ptxt.strip():
                        has_any = True
                    p_lists[c_i].append(_estimate_visual_dxa_length(ptxt, half_pt_sz=col_szs[c_i]))
            if has_any:
                row_para_dxa.append((p_lists[0], p_lists[1], p_lists[2]))
        w1, w2, w3 = _solve_equal_height_widths(row_para_dxa, line_dxas=line_dxas, total_w=total_w)

    tblW = tblPr.find(f"{W}tblW")
    if tblW is None:
        tblW = ET.SubElement(tblPr, f"{W}tblW")
    tblW.attrib[f"{W}w"] = str(total_w)
    tblW.attrib[f"{W}type"] = "dxa"

    # Normalize tblInd so merged rows never shift horizontally
    tblInd = tblPr.find(f"{W}tblInd")
    if tblInd is not None:
        tblInd.attrib[f"{W}w"] = "0"
        tblInd.attrib[f"{W}type"] = "dxa"

    _ensure_standard_table_borders(tblPr)

    tblLayout = tblPr.find(f"{W}tblLayout")
    if tblLayout is None:
        tblLayout = ET.SubElement(tblPr, f"{W}tblLayout")
    tblLayout.attrib[f"{W}type"] = "fixed"

    # Rebuild strict 3-column <w:tblGrid>
    tblGrid = tbl.find(f"{W}tblGrid")
    if tblGrid is None:
        tblGrid = ET.Element(f"{W}tblGrid")
        tbl.insert(1, tblGrid)
    for ch in list(tblGrid):
        tblGrid.remove(ch)
    for col_w in (w1, w2, w3):
        gc = ET.SubElement(tblGrid, f"{W}gridCol")
        gc.attrib[f"{W}w"] = str(col_w)

    # Set uniform <w:tcW> at top of <w:tcPr> across all 3 cells in every row
    widths_tuple = (w1, w2, w3)
    for tr in tbl.findall(f"{W}tr"):
        tcs = tr.findall(f"{W}tc")
        if len(tcs) == 3:
            for c_i, tc in enumerate(tcs):
                tcPr = tc.find(f"{W}tcPr")
                if tcPr is None:
                    tcPr = ET.Element(f"{W}tcPr")
                    tc.insert(0, tcPr)
                for nw in list(tcPr.findall(f"{W}noWrap")):
                    tcPr.remove(nw)
                tcW = tcPr.find(f"{W}tcW")
                if tcW is None:
                    tcW = ET.Element(f"{W}tcW")
                    insert_idx = 1 if (len(tcPr) > 0 and _local_tag(tcPr[0]) == "cnfStyle") else 0
                    tcPr.insert(insert_idx, tcW)
                tcW.attrib[f"{W}w"] = str(widths_tuple[c_i])
                tcW.attrib[f"{W}type"] = "dxa"

    return widths_tuple


# ---------------- Step 7.5: 3-Type Fellowship Comment Verification & Selective Retention ----------------

_EXCERPT_COMMENT_HEADER_RE = re.compile(
    r"^\s*(?:please\s+)?(?:extract|take|select|use|trim|keep)\b[^\n.!?]*\b(?:excerpt|corresponding\s+translation|english)\b[^\n.!?]*[.!?:]?\s*",
    re.IGNORECASE,
)
_ABOVE_CONSISTENCY_COMMENT_RE = re.compile(
    r"\b(?:consistent\s+with|quote\b.*\babove|extract\b.*\babove|same\s+as\b.*\babove|translation\b.*\babove|text\s+above|verse\s+above|from\s+above|in\s+the\s+above|as\s+translated\s+above)\b",
    re.IGNORECASE,
)
_ALL_QUOTE_GLYPHS_RE = re.compile(r'[„“”«»"‟‹›‚‘’\']')
_NORM_WS_RE = re.compile(r"[\s\u00a0\u3000]+")


def _norm_myanmar_visual_order(s: str) -> str:
    t = unicodedata.normalize("NFC", s)
    return t.replace("\u103a\u1037", "\u1037\u103a")


def _norm_quote_neutral_str(s: str) -> str:
    """Normalize Unicode NFC/Myanmar diacritics, quote glyphs, dashes, and whitespace while keeping every word intact."""
    if not s:
        return ""
    t = _norm_myanmar_visual_order(s)
    t = t.replace("–", "-").replace("—", "-").replace("−", "-")
    t = re.sub(r'[„“”«»"‟]', '"', t)
    t = re.sub(r"[‚‘’]", "'", t)
    t = _NORM_WS_RE.sub(" ", t).strip()
    return t


def _norm_inner_quote_cmp(s: str) -> str:
    """Normalize inner quote text (stripping outer quotes and outer sentence-final period/whitespace) for exact word matching."""
    t = _norm_quote_neutral_str(s)
    t = t.strip(' "\'').strip()
    t = t.rstrip(".。။។").strip()
    return t


def _norm_en_phrase_key(s: str) -> str:
    t = _ALL_QUOTE_GLYPHS_RE.sub("", s or "")
    t = re.sub(r"[.,?!;:—–\-()\[\]]+", " ", t.lower())
    return _NORM_WS_RE.sub(" ", t).strip()


def load_fellowship_comments_dict(zf: zipfile.ZipFile) -> Dict[str, Dict]:
    """Load `{cid: {'id', 'author', 'date', 'initials', 'text', 'xml_el'}}` from `word/comments.xml` if present."""
    if "word/comments.xml" not in zf.namelist():
        return {}
    try:
        c_root = _parse_safe_xml_bytes(_read_zip_member_bounded(zf, "word/comments.xml"))
    except Exception:
        return {}
    out: Dict[str, Dict] = {}
    for c_el in c_root.findall(f"{W}comment"):
        cid = c_el.attrib.get(f"{W}id", "").strip()
        if not cid:
            continue
        paras = ["".join(p.itertext()).strip() for p in c_el.findall(f"{W}p")]
        txt = "\n".join(p for p in paras if p).strip()
        if not txt:
            continue
        out[cid] = {
            "id": cid,
            "author": c_el.attrib.get(f"{W}author", "Reviewer"),
            "date": c_el.attrib.get(f"{W}date", ""),
            "initials": c_el.attrib.get(f"{W}initials", ""),
            "text": txt,
            "xml_el": copy.deepcopy(c_el),
        }
    return out


def extract_table_comment_records(tbl: Optional[ET.Element], comments_dict: Dict[str, Dict]) -> List[Dict]:
    """
    Extract structured comment anchors from `tbl` (after internal Part table merging & revision acceptance,
    before stripping comment markers) so each comment can be verified against final Col 2 & Col 3!
    """
    if tbl is None or not comments_dict:
        return []
    records: List[Dict] = []
    seen_cids: Set[str] = set()
    trs = tbl.findall(f"{W}tr")
    for r_idx, tr in enumerate(trs):
        tcs = tr.findall(f"{W}tc")
        if len(tcs) < 3:
            continue
        for c_idx in range(min(3, len(tcs))):
            ps = tcs[c_idx].findall(f"{W}p")
            for p_idx, p_el in enumerate(ps):
                char_pos = 0
                open_starts: Dict[str, int] = {}
                done_ranges: List[Tuple[str, int, int]] = []
                for sub in p_el.iter():
                    lt = _local_tag(sub)
                    if lt == "commentRangeStart":
                        cid = sub.attrib.get(f"{W}id", "").strip()
                        if cid in comments_dict and cid not in open_starts:
                            open_starts[cid] = char_pos
                    elif lt == "commentRangeEnd":
                        cid = sub.attrib.get(f"{W}id", "").strip()
                        if cid in open_starts:
                            done_ranges.append((cid, open_starts.pop(cid), char_pos))
                    elif lt == "commentReference":
                        cid = sub.attrib.get(f"{W}id", "").strip()
                        if cid in comments_dict and cid not in seen_cids and not any(x[0] == cid for x in done_ranges):
                            s0 = open_starts.pop(cid, char_pos)
                            done_ranges.append((cid, s0, char_pos))
                    elif lt == "t" and sub.text:
                        char_pos += len(sub.text)
                for cid, s0 in open_starts.items():
                    done_ranges.append((cid, s0, char_pos))

                p_plain = _get_p_text(p_el)
                for cid, a_s, a_e in done_ranges:
                    if cid in seen_cids or cid not in comments_dict:
                        continue
                    seen_cids.add(cid)
                    cmeta = comments_dict[cid]
                    records.append(
                        {
                            "cid": cid,
                            "row_idx": r_idx,
                            "col_idx": c_idx,
                            "p_idx": p_idx,
                            "anchor_start": a_s,
                            "anchor_end": a_e,
                            "anchor_text": p_plain[a_s:a_e],
                            "comment_text": cmeta["text"],
                            "author": cmeta["author"],
                            "date": cmeta["date"],
                            "initials": cmeta["initials"],
                            "xml_el": cmeta["xml_el"],
                        }
                    )
    return records


def _expand_col2_anchor_context(
    en_txt: str,
    en_cols: List[str],
    a_start: int,
    a_end: int,
) -> Dict:
    """
    Expand a (possibly 1-word or quote-mark-only, e.g. `<<The>>`, `<<we>>`, `<<“>>`) Col 2 comment anchor
    to its enclosing top-level quotation `(q_open, q_in_s, q_in_e, q_close)` (+ post-quote citation if any),
    and compute the expected semantic color (`'blue'` | `'red'` | `'none'`).
    """
    n = len(en_txt)
    a0 = max(0, min(n, a_start))
    a1 = max(a0, min(n, a_end))
    en_qs = find_top_level_quotes(en_txt)
    en_cits = find_post_quote_citation_spans(en_txt)

    for q_ord, (qo, qis, qie, qc) in enumerate(en_qs):
        # Anchor overlaps or touches opening quote of this quote
        if (qo <= a0 <= qc) or (a0 < qc and a1 > qo) or (0 <= qo - a1 <= 2 and en_txt[a0:qc].strip()):
            post_cit = next(((cs, ce) for cs, ce in en_cits if 0 <= cs - qc <= 4), None)
            full_e = post_cit[1] if post_cit else qc
            word_cols = [en_cols[k] for k in range(qis, qie) if not en_txt[k].isspace() and en_cols[k] in ("blue", "red")]
            exp_col = "none"
            if word_cols:
                exp_col = "red" if word_cols.count("red") >= word_cols.count("blue") else "blue"
            return {
                "is_quote": True,
                "quote_ord": q_ord,
                "total_en_quotes": len(en_qs),
                "span_start": qo,
                "span_end": full_e,
                "quote_inner": en_txt[qis:qie],
                "quote_outer": en_txt[qo:qc],
                "citation": en_txt[post_cit[0] : post_cit[1]] if post_cit else "",
                "expected_color": exp_col,
            }

    # Unquoted anchor span: expand to word boundaries
    s0, s1 = a0, max(a1, min(n, a0 + 1))
    while s0 > 0 and en_txt[s0 - 1].isalnum():
        s0 -= 1
    while s1 < n and en_txt[s1].isalnum():
        s1 += 1
    word_cols = [en_cols[k] for k in range(s0, s1) if not en_txt[k].isspace() and en_cols[k] in ("blue", "red")]
    exp_col = "none"
    if word_cols:
        exp_col = "red" if word_cols.count("red") >= word_cols.count("blue") else "blue"
    return {
        "is_quote": False,
        "quote_ord": -1,
        "total_en_quotes": len(en_qs),
        "span_start": s0,
        "span_end": s1,
        "quote_inner": en_txt[s0:s1].strip(),
        "quote_outer": en_txt[s0:s1].strip(),
        "citation": "",
        "expected_color": exp_col,
    }


def _check_fl_span_matches_expected_color(
    fl_txt: str,
    fl_cols: List[str],
    s0: int,
    s1: int,
    expected_color: str,
) -> bool:
    """Verify that the matched foreign text (focusing on inner quote words if quoted) has `expected_color` ('blue'|'red')."""
    if expected_color not in ("blue", "red"):
        return True
    sub_qs = find_top_level_quotes(fl_txt[s0:s1])
    if sub_qs:
        check_indices = [
            s0 + k
            for _, qis, qie, _ in sub_qs
            for k in range(qis, qie)
            if (fl_txt[s0 + k].isalnum() or unicodedata.category(fl_txt[s0 + k]).startswith("L"))
        ]
    else:
        check_indices = [
            k
            for k in range(s0, s1)
            if (fl_txt[k].isalnum() or unicodedata.category(fl_txt[k]).startswith("L"))
        ]
    if not check_indices:
        return True
    matched = sum(1 for k in check_indices if fl_cols[k] == expected_color)
    return (matched / len(check_indices)) >= 0.80


def _find_quote_neutral_span(haystack: str, needle: str, start_pos: int = 0) -> Optional[Tuple[int, int]]:
    """Find `needle` inside `haystack` normalizing quote styles (`„“` / `“”` / `«»` / `""`), NFC/Myanmar order, and dashes, requiring exact words!"""
    if not needle or not needle.strip() or not haystack:
        return None
    n_clean = _norm_quote_neutral_str(needle).rstrip(".。။។").strip()
    if not n_clean:
        return None

    # Build regex from `n_clean` where quote chars match any quote glyph, dashes match any dash, spaces match \s+,
    # and Myanmar `\u1037\u103a` matches either `\u1037\u103a` or `\u103a\u1037` directly on original `haystack` indices!
    pat_parts: List[str] = []
    idx_n = 0
    while idx_n < len(n_clean):
        if n_clean[idx_n : idx_n + 2] == "\u1037\u103a":
            pat_parts.append(r"(?:\u1037\u103a|\u103a\u1037)")
            idx_n += 2
            continue
        ch = n_clean[idx_n]
        if ch == '"':
            pat_parts.append(r'[„“”«»"‟]')
        elif ch == "'":
            pat_parts.append(r"[‚‘’']")
        elif ch == "-":
            pat_parts.append(r"[-–—−]")
        elif ch == " ":
            pat_parts.append(r"[\s\u00a0\u200b\u3000]+")
        else:
            pat_parts.append(re.escape(ch))
        idx_n += 1
    rx = re.compile("".join(pat_parts))
    m = rx.search(haystack, max(0, start_pos))
    if m is not None:
        return m.start(), m.end()
    if start_pos > 0:
        m2 = rx.search(haystack)
        if m2 is not None:
            return m2.start(), m2.end()
    return None


def _find_above_reference_translation(
    target_en_inner: str,
    prior_para_pairs: List[Tuple[str, str]],
    cur_en_prefix: str,
    cur_fl_txt: str,
    cur_fl_quote_limit_idx: int,
) -> Optional[Tuple[str, str]]:
    """
    Search earlier text (current paragraph prefix first, then preceding rows & Parts in reverse order)
    for `target_en_inner`. Returns `('exact_quote', fl_quote_inner)` or `('super_quote', fl_long_quote_inner)`.
    """
    target_key = _norm_en_phrase_key(target_en_inner)
    if len(target_key) < 4:
        return None

    # Build candidate `(en_block, fl_block, max_fl_quotes)` list from closest above to farthest above
    search_blocks: List[Tuple[str, str, Optional[int]]] = []
    if cur_en_prefix.strip():
        search_blocks.append((cur_en_prefix, cur_fl_txt, cur_fl_quote_limit_idx))
    for p_en, p_fl in reversed(prior_para_pairs):
        if p_en.strip() and p_fl.strip():
            search_blocks.append((p_en, p_fl, None))

    for blk_en, blk_fl, fl_q_limit in search_blocks:
        en_qs = find_top_level_quotes(blk_en)
        fl_qs = find_top_level_quotes(blk_fl)
        if fl_q_limit is not None:
            fl_qs = fl_qs[: max(0, fl_q_limit)]
        if not en_qs or not fl_qs:
            continue

        # Pass A: Exact quote match in earlier Col 2
        for qi in range(len(en_qs) - 1, -1, -1):
            _, qis, qie, _ = en_qs[qi]
            cand_en = blk_en[qis:qie]
            if _norm_en_phrase_key(cand_en) == target_key:
                # Map to corresponding fl_qs index (exact index if quote counts match, else proportional)
                f_qi = qi if qi < len(fl_qs) else min(len(fl_qs) - 1, round(qi * len(fl_qs) / max(1, len(en_qs))))
                _, fqis, fqie, _ = fl_qs[f_qi]
                return ("exact_quote", blk_fl[fqis:fqie])

        # Pass B: `target_en_inner` is a clause/sentence inside a longer earlier quote!
        for qi in range(len(en_qs) - 1, -1, -1):
            _, qis, qie, _ = en_qs[qi]
            cand_en = blk_en[qis:qie]
            cand_key = _norm_en_phrase_key(cand_en)
            if len(cand_key) > len(target_key) and target_key in cand_key:
                f_qi = qi if qi < len(fl_qs) else min(len(fl_qs) - 1, round(qi * len(fl_qs) / max(1, len(en_qs))))
                _, fqis, fqie, _ = fl_qs[f_qi]
                return ("super_quote", blk_fl[fqis:fqie])

    return None


def verify_single_fellowship_comment(
    rec: Dict,
    en_txt: str,
    en_cols: List[str],
    fl_txt: str,
    fl_cols: List[str],
    prior_para_pairs: List[Tuple[str, str]],
) -> Tuple[bool, str]:
    """
    Verify one fellowship comment against final Col 2 & Col 3 text and colors:
      - Returns `(True, reason)` when verified 100% consistent (-> safe to delete comment).
      - Returns `(False, reason)` when mismatched or uncertain (-> MUST retain comment for human review).
    """
    cmt_raw = (rec.get("comment_text") or "").strip()
    if not cmt_raw:
        return True, "empty"

    ctx = _expand_col2_anchor_context(en_txt, en_cols, rec["anchor_start"], rec["anchor_end"])
    exp_col = ctx["expected_color"]
    en_q_inner = ctx["quote_inner"]
    fl_qs = find_top_level_quotes(fl_txt)

    # ------------------------------------------------------------------
    # Type ②: Excerpt extraction comment (`Please extract the corresponding translation based on the English excerpt...`)
    # ------------------------------------------------------------------
    if _EXCERPT_COMMENT_HEADER_RE.search(cmt_raw):
        body_after_hdr = _EXCERPT_COMMENT_HEADER_RE.sub("", cmt_raw, count=1).strip()
        if not body_after_hdr or not en_q_inner:
            return False, "excerpt_comment_unparseable"

        # Locate full English sentence vs full Foreign reference inside `body_after_hdr`
        en_probe = _norm_quote_neutral_str(en_q_inner).strip(' "\'').rstrip(".!?")
        probe_loc = _locate_substring_fuzzy(body_after_hdr, en_probe[: min(40, len(en_probe))])
        cmt_full_en = ""
        cmt_full_fl = body_after_hdr
        if probe_loc is not None:
            # Find where the foreign translation begins (first foreign opening quote `„`/`«`/`“` or non-ASCII letter after probe_loc)
            split_pos = -1
            for k in range(probe_loc[1], len(body_after_hdr)):
                ch = body_after_hdr[k]
                if ch in ("„", "«", "「") or (ord(ch) > 127 and unicodedata.category(ch).startswith("L")):
                    split_pos = k
                    # Step back 1 char if preceded immediately by opening quote `“` or `"`
                    if split_pos > probe_loc[1] and body_after_hdr[split_pos - 1] in ('"', "“"):
                        split_pos -= 1
                    break
                if ch == "\n":
                    split_pos = k
                    break
            if split_pos != -1:
                cmt_full_en = body_after_hdr[probe_loc[0] : split_pos].strip()
                cmt_full_fl = body_after_hdr[split_pos:].strip()

        cmt_fl_qs = find_top_level_quotes(cmt_full_fl)
        if cmt_fl_qs:
            _, cf_is, cf_ie, cf_qc = cmt_fl_qs[0]
            cmt_fl_inner = cmt_full_fl[cf_is:cf_ie]
            cmt_cits = find_post_quote_citation_spans(cmt_full_fl)
            cmt_fl_cit = cmt_full_fl[cmt_cits[0][0] : cmt_cits[0][1]] if cmt_cits else ""
        else:
            cmt_fl_inner = cmt_full_fl
            cmt_fl_cit = ""

        norm_cmt_fl_inner = _norm_inner_quote_cmp(cmt_fl_inner)
        if not norm_cmt_fl_inner or not fl_qs:
            return False, "excerpt_missing_fl_quote"

        # Identify candidate quote(s) in Col 3 (preferring matching quote ordinal if quote counts match)
        cand_q_indices = list(range(len(fl_qs)))
        if ctx["is_quote"] and 0 <= ctx["quote_ord"] < len(fl_qs) and ctx["total_en_quotes"] == len(fl_qs):
            cand_q_indices = [ctx["quote_ord"]] + [i for i in range(len(fl_qs)) if i != ctx["quote_ord"]]

        en_was_trimmed = bool(cmt_full_en) and (
            len(_norm_en_phrase_key(en_q_inner).split()) + 1 < len(_norm_en_phrase_key(cmt_full_en).split())
        )
        fl_cits_all = find_post_quote_citation_spans(fl_txt)

        for fqi in cand_q_indices:
            fqo, fqis, fqie, fqc = fl_qs[fqi]
            cand_fl_inner = _norm_inner_quote_cmp(fl_txt[fqis:fqie])
            if not cand_fl_inner or len(cand_fl_inner) < 4:
                continue
            if cand_fl_inner not in norm_cmt_fl_inner:
                continue
            # If English quote was trimmed shorter than full English, Col 3 quote MUST also be trimmed shorter!
            if en_was_trimmed and len(cand_fl_inner) >= len(norm_cmt_fl_inner):
                return False, "excerpt_not_trimmed_in_col3"
            # Check post-quote citation if both Col 2 and comment carry a citation
            if ctx["citation"] and cmt_fl_cit:
                adj_cit = next(((cs, ce) for cs, ce in fl_cits_all if 0 <= cs - fqc <= 4), None)
                if adj_cit is None:
                    return False, "excerpt_citation_missing"
                if _norm_inner_quote_cmp(fl_txt[adj_cit[0] : adj_cit[1]]) != _norm_inner_quote_cmp(cmt_fl_cit):
                    return False, "excerpt_citation_mismatch"
            if not _check_fl_span_matches_expected_color(fl_txt, fl_cols, fqo, fqc, exp_col):
                return False, "excerpt_color_mismatch"
            return True, "excerpt_verified"

        return False, "excerpt_mismatch"

    # ------------------------------------------------------------------
    # Type ③: English editorial instruction (`Needs to be consistent with...above` / `Please quote...above`)
    # ------------------------------------------------------------------
    has_non_ascii_letters = any(ord(c) > 127 and unicodedata.category(c).startswith("L") for c in cmt_raw)
    if _ABOVE_CONSISTENCY_COMMENT_RE.search(cmt_raw):
        if not en_q_inner:
            return False, "above_anchor_empty"
        cur_q_ord = ctx["quote_ord"] if ctx["is_quote"] else len(fl_qs)
        mapped_fl_q_limit = (
            cur_q_ord
            if (ctx["is_quote"] and ctx["total_en_quotes"] == len(fl_qs))
            else len(fl_qs)
        )
        above_ref = _find_above_reference_translation(
            target_en_inner=en_q_inner,
            prior_para_pairs=prior_para_pairs,
            cur_en_prefix=en_txt[: ctx["span_start"]],
            cur_fl_txt=fl_txt,
            cur_fl_quote_limit_idx=mapped_fl_q_limit,
        )
        if above_ref is None:
            return False, "above_ref_not_found"

        ref_kind, ref_fl_text = above_ref
        norm_ref_fl = _norm_inner_quote_cmp(ref_fl_text)
        if not norm_ref_fl:
            return False, "above_ref_empty"

        # Determine search start in current `fl_txt` (after earlier quotes in the same paragraph if applicable)
        fl_search_from = 0
        if ctx["is_quote"] and 0 < cur_q_ord <= len(fl_qs) and ctx["total_en_quotes"] == len(fl_qs):
            fl_search_from = fl_qs[cur_q_ord - 1][3]

        if ref_kind == "exact_quote":
            span = _find_quote_neutral_span(fl_txt, norm_ref_fl, start_pos=fl_search_from)
            if span is None:
                return False, "above_exact_quote_mismatch"
            if not _check_fl_span_matches_expected_color(fl_txt, fl_cols, span[0], span[1], exp_col):
                return False, "above_color_mismatch"
            return True, "above_exact_verified"

        # `super_quote`: current Col 3 quote must be a verbatim contiguous substring of `norm_ref_fl`
        cand_indices = (
            [cur_q_ord]
            if (ctx["is_quote"] and 0 <= cur_q_ord < len(fl_qs) and ctx["total_en_quotes"] == len(fl_qs))
            else [i for i in range(len(fl_qs)) if fl_qs[i][0] >= fl_search_from] or list(range(len(fl_qs)))
        )
        for fqi in cand_indices:
            fqo, fqis, fqie, fqc = fl_qs[fqi]
            cur_fl_q = _norm_inner_quote_cmp(fl_txt[fqis:fqie])
            if len(cur_fl_q) >= 5 and cur_fl_q in norm_ref_fl:
                if not _check_fl_span_matches_expected_color(fl_txt, fl_cols, fqo, fqc, exp_col):
                    return False, "above_subquote_color_mismatch"
                return True, "above_subquote_verified"
        return False, "above_subquote_mismatch"

    # Any other pure-ASCII English editorial instruction that is NOT a foreign-language reference -> retain safely!
    if not has_non_ascii_letters and re.search(
        r"\b(?:please|need|needs|check|verify|revise|modify|correct|note|should|must|translate|retranslate)\b",
        cmt_raw,
        re.I,
    ):
        return False, "custom_english_instruction_retained"

    # ------------------------------------------------------------------
    # Type ①: Direct Foreign Reference Text in Comment
    # ------------------------------------------------------------------
    span = _find_quote_neutral_span(fl_txt, cmt_raw, start_pos=0)
    if span is None:
        return False, "foreign_text_mismatch"
    if not _check_fl_span_matches_expected_color(fl_txt, fl_cols, span[0], span[1], exp_col):
        return False, "foreign_color_mismatch"
    return True, "foreign_exact_verified"


def _anchor_retained_comment_on_paragraph(p_el: ET.Element, span_start: int, span_end: int, new_cid: str) -> None:
    """Insert `<w:commentRangeStart/> ... <w:commentRangeEnd/> <w:commentReference/>` cleanly onto `p_el`."""
    full_t = _get_p_text(p_el)
    n = len(full_t)
    s0 = max(0, min(n, span_start))
    s1 = max(s0, min(n, span_end if span_end > span_start else min(n, s0 + 1)))

    if n == 0:
        ppr = p_el.find(f"{W}pPr")
        ins_i = 1 if (ppr is not None and len(p_el) > 0 and p_el[0] is ppr) else 0
        p_el.insert(ins_i, ET.Element(f"{W}commentRangeStart", {f"{W}id": new_cid}))
        p_el.append(ET.Element(f"{W}commentRangeEnd", {f"{W}id": new_cid}))
        ref_r = ET.Element(f"{W}r")
        ref_rpr = ET.SubElement(ref_r, f"{W}rPr")
        ET.SubElement(ref_rpr, f"{W}rStyle", {f"{W}val": "CommentReference"})
        ET.SubElement(ref_r, f"{W}commentReference", {f"{W}id": new_cid})
        p_el.append(ref_r)
        return

    cuts = {c for c in (s0, s1) if 0 < c < n}
    if cuts:
        split_paragraph_runs_at_offsets(p_el, cuts)

    # Locate child indices for s0 and s1
    cur_off = 0
    start_child_el = None
    end_after_el = None
    for ch in list(p_el):
        if _local_tag(ch) != "r":
            continue
        r_txt = "".join(t.text or "" for t in ch.findall(f"{W}t"))
        r_len = len(r_txt)
        if start_child_el is None and cur_off + r_len > s0:
            start_child_el = ch
        if cur_off + r_len >= s1 and end_after_el is None:
            end_after_el = ch
        cur_off += r_len

    children_now = list(p_el)
    if start_child_el is not None and start_child_el in children_now:
        idx_s = children_now.index(start_child_el)
    else:
        ppr = p_el.find(f"{W}pPr")
        idx_s = 1 if (ppr is not None and len(children_now) > 0 and children_now[0] is ppr) else 0
    p_el.insert(idx_s, ET.Element(f"{W}commentRangeStart", {f"{W}id": new_cid}))

    children_now = list(p_el)
    if end_after_el is not None and end_after_el in children_now:
        idx_e = children_now.index(end_after_el) + 1
    else:
        idx_e = len(children_now)
    p_el.insert(idx_e, ET.Element(f"{W}commentRangeEnd", {f"{W}id": new_cid}))
    ref_r = ET.Element(f"{W}r")
    ref_rpr = ET.SubElement(ref_r, f"{W}rPr")
    ET.SubElement(ref_rpr, f"{W}rStyle", {f"{W}val": "CommentReference"})
    ET.SubElement(ref_r, f"{W}commentReference", {f"{W}id": new_cid})
    p_el.insert(idx_e + 1, ref_r)


def verify_and_retain_fellowship_comments(
    tbl: Optional[ET.Element],
    comment_records: List[Dict],
    prior_doc_para_pairs: List[Tuple[str, str]],
    next_cid_start: int = 1,
    retain_all: bool = False,
) -> Tuple[Optional[ET.Element], int, int, List[int], List[Tuple[str, str]], int]:
    """
    Verify (or unconditionally retain when `retain_all=True`) extracted comments in `tbl` after Col 3 styling/typography completes.
    Returns `(comments_root_or_None, verified_deleted_cnt, retained_cnt, retained_row_1based_list, updated_para_pairs, next_cid)`.
    """
    para_history = list(prior_doc_para_pairs)
    if tbl is None:
        return None, 0, 0, [], para_history, next_cid_start

    trs = tbl.findall(f"{W}tr")
    by_row: Dict[int, List[Dict]] = {}
    for rec in comment_records:
        by_row.setdefault(rec["row_idx"], []).append(rec)

    verified_cnt = 0
    retained_cnt = 0
    retained_rows: List[int] = []
    comments_root = docx_xml_utils.new_comments_root()
    cur_cid = max(1, next_cid_start)

    for r_idx, tr in enumerate(trs):
        tcs = tr.findall(f"{W}tc")
        if len(tcs) < 3:
            continue
        ps_en = tcs[1].findall(f"{W}p")
        ps_fl = tcs[2].findall(f"{W}p")
        row_recs = by_row.get(r_idx, [])

        max_p = max(len(ps_en), len(ps_fl))
        for p_i in range(max_p):
            p_en = ps_en[p_i] if p_i < len(ps_en) else None
            p_fl = ps_fl[p_i] if p_i < len(ps_fl) else (ps_fl[-1] if ps_fl else None)
            en_txt, en_cols, _ = _extract_char_styles(p_en, include_red=True) if p_en is not None else ("", [], [])
            fl_txt, fl_cols, _ = _extract_char_styles(p_fl, include_red=True) if p_fl is not None else ("", [], [])

            p_recs = [rc for rc in row_recs if rc["p_idx"] == p_i]
            for rc in p_recs:
                if retain_all:
                    ok = False
                else:
                    ok, _reason = verify_single_fellowship_comment(
                        rec=rc,
                        en_txt=en_txt,
                        en_cols=en_cols,
                        fl_txt=fl_txt,
                        fl_cols=fl_cols,
                        prior_para_pairs=para_history,
                    )
                if ok:
                    verified_cnt += 1
                else:
                    retained_cnt += 1
                    retained_rows.append(r_idx + 1)
                    new_cid_str = str(cur_cid)
                    cur_cid += 1
                    target_tc = tcs[rc["col_idx"]] if 0 <= rc["col_idx"] < len(tcs) else tcs[1]
                    target_ps = target_tc.findall(f"{W}p")
                    target_p = target_ps[p_i] if p_i < len(target_ps) else (target_ps[-1] if target_ps else None)
                    if target_p is not None:
                        if rc["col_idx"] == 1:
                            ctx_a = _expand_col2_anchor_context(en_txt, en_cols, rc["anchor_start"], rc["anchor_end"])
                            a0, a1 = ctx_a["span_start"], ctx_a["span_end"]
                        else:
                            a0, a1 = rc["anchor_start"], rc["anchor_end"]
                        _anchor_retained_comment_on_paragraph(target_p, a0, a1, new_cid_str)
                        c_copy = docx_xml_utils.sanitize_comment_element(copy.deepcopy(rc["xml_el"]), int(new_cid_str))
                        comments_root.append(c_copy)

            if en_txt.strip() or fl_txt.strip():
                para_history.append((en_txt, fl_txt))

        # Handle any comment whose original p_idx exceeded len(ps_en)/len(ps_fl) safely by retaining on last paragraph
        for rc in row_recs:
            if rc["p_idx"] >= max_p and ps_en:
                en_cell_txt = "\n".join(_get_p_text(p) for p in ps_en)
                fl_cell_txt = "\n".join(_get_p_text(p) for p in ps_fl)
                if retain_all:
                    ok = False
                else:
                    ok, _ = verify_single_fellowship_comment(
                        rec=rc,
                        en_txt=en_cell_txt,
                        en_cols=["none"] * len(en_cell_txt),
                        fl_txt=fl_cell_txt,
                        fl_cols=["none"] * len(fl_cell_txt),
                        prior_para_pairs=para_history,
                    )
                if ok:
                    verified_cnt += 1
                else:
                    retained_cnt += 1
                    retained_rows.append(r_idx + 1)
                    new_cid_str = str(cur_cid)
                    cur_cid += 1
                    _anchor_retained_comment_on_paragraph(ps_en[-1], 0, min(10, len(_get_p_text(ps_en[-1]))), new_cid_str)
                    c_copy = docx_xml_utils.sanitize_comment_element(copy.deepcopy(rc["xml_el"]), int(new_cid_str))
                    comments_root.append(c_copy)

    if retained_cnt == 0:
        return None, verified_cnt, 0, [], para_history, cur_cid
    return comments_root, verified_cnt, retained_cnt, sorted(set(retained_rows)), para_history, cur_cid


# ---------------- Step 8: Package I/O, Preview Inspection & Full Pipeline ----------------

def write_cleaned_docx(
    src_docx: Path,
    dst_docx: Path,
    doc_root: ET.Element,
    comments_root: Optional[ET.Element] = None,
    preserve_double_spaces: bool = False,
):
    dst_docx.parent.mkdir(parents=True, exist_ok=True)

    fd, tmp_name = tempfile.mkstemp(prefix=".fel_", suffix=".docx", dir=str(dst_docx.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(src_docx, "r") as zin, zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            kept_names_low = {
                it.filename.replace("\\", "/").lower()
                for it in zin.infolist()
                if not docx_xml_utils._is_slimmed_bloat_member(it.filename)
                and not it.filename.replace("\\", "/").lower().startswith("word/comments")
                and it.filename.replace("\\", "/").lower() != "word/people.xml"
            }
            kept_names_low.add("word/document.xml")
            kept_names_low.add("word/fonttable.xml")

            raw_rels: Optional[bytes] = None
            pre_rels_bytes: Optional[bytes] = None
            valid_rel_ids: Optional[Set[str]] = None
            zin_low_map = {n.replace("\\", "/").lower(): n for n in zin.namelist()}
            if "word/_rels/document.xml.rels" in zin_low_map:
                raw_rels = _read_zip_member_bounded(zin, zin_low_map["word/_rels/document.xml.rels"])
                pre_rels_bytes = docx_xml_utils._patch_document_rels_xml(
                    raw_rels,
                    ensure_comments_rel=False,
                    keep_people=False,
                    existing_parts_low=kept_names_low,
                    ensure_font_table_rel=True,
                )
                _, valid_rel_ids = strip_comment_and_people_rels_bytes(pre_rels_bytes)

            normalize_nonbreaking_spaces_in_root(doc_root)
            if comments_root is not None:
                normalize_nonbreaking_spaces_in_root(comments_root)
            for tbl_el in doc_root.findall(f".//{W}tbl"):
                clean_table_trailing_spaces_and_empty_paragraphs(
                    tbl_el, preserve_double_spaces=preserve_double_spaces
                )

            sanitize_fellowship_ooxml(doc_root, valid_rel_ids=valid_rel_ids)
            all_decl_pfxs = set(COMMON_NAMESPACES.keys()) | {
                pfx for pfx, _ in docx_xml_utils.STANDARD_DOC_ROOT_NS_DECLS
            }
            eff_comments = docx_xml_utils.sanitize_document_ooxml(
                doc_root,
                comments_root,
                valid_hyperlink_rids=docx_xml_utils._extract_valid_hyperlink_rids_from_rels_bytes(pre_rels_bytes or b""),
                declared_ns_prefixes=all_decl_pfxs,
            )
            has_active_comments = eff_comments is not None and len(eff_comments.findall(f"{W}comment")) > 0
            comments_bytes = docx_xml_utils._serialize_comments_xml(eff_comments) if has_active_comments else None
            if has_active_comments and comments_bytes is not None:
                kept_names_low.add("word/comments.xml")

            cleaned_rels_bytes: Optional[bytes] = None
            if raw_rels is not None:
                cleaned_rels_bytes = docx_xml_utils._patch_document_rels_xml(
                    raw_rels,
                    ensure_comments_rel=has_active_comments,
                    keep_people=False,
                    existing_parts_low=kept_names_low,
                    ensure_font_table_rel=True,
                )

            doc_bytes = docx_xml_utils.serialize_document_xml_with_standard_ns(
                doc_root,
                extra_ns_pairs=list(COMMON_NAMESPACES.items()),
            )

            has_emf = any(n.endswith(".emf") for n in kept_names_low)
            has_wmf = any(n.endswith(".wmf") for n in kept_names_low)
            wrote_rels = False
            wrote_ct = False
            wrote_ft = False

            for item in zin.infolist():
                fn = item.filename
                fn_low = fn.replace("\\", "/").lower()
                if (
                    fn_low.startswith("word/comments")
                    or fn_low == "word/people.xml"
                    or docx_xml_utils._is_slimmed_bloat_member(fn)
                ):
                    continue

                zi = docx_xml_utils._clone_deflated_zipinfo(item)
                if fn_low == "word/document.xml":
                    zout.writestr(zi, doc_bytes, compress_type=zipfile.ZIP_DEFLATED)
                    continue

                raw = _read_zip_member_bounded(zin, item)
                if fn_low == "word/settings.xml":
                    zout.writestr(
                        zi,
                        docx_xml_utils._slim_settings_xml(
                            raw,
                            disable_track_revisions=True,
                            normalize_zoom_100=True,
                        ),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )
                elif fn_low == "word/fonttable.xml":
                    zout.writestr(
                        zi,
                        docx_xml_utils._slim_font_table_xml(raw),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )
                    wrote_ft = True
                elif fn_low == "docprops/app.xml":
                    zout.writestr(
                        zi,
                        docx_xml_utils._normalize_docprops_app_xml(raw),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )
                elif fn_low == "_rels/.rels":
                    zout.writestr(
                        zi,
                        docx_xml_utils._slim_root_rels_xml(raw, existing_parts_low=kept_names_low),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )
                elif fn_low == "word/_rels/document.xml.rels" and cleaned_rels_bytes is not None:
                    zout.writestr(zi, cleaned_rels_bytes, compress_type=zipfile.ZIP_DEFLATED)
                    wrote_rels = True
                elif fn_low == "[content_types].xml":
                    ct_slim = docx_xml_utils._patch_content_types_xml(
                        raw,
                        ensure_comments_ct=has_active_comments,
                        keep_people=False,
                        has_emf_media=has_emf,
                        has_wmf_media=has_wmf,
                        existing_parts_low=kept_names_low,
                        ensure_font_table_ct=True,
                    )
                    zout.writestr(zi, ct_slim, compress_type=zipfile.ZIP_DEFLATED)
                    wrote_ct = True
                else:
                    zout.writestr(zi, raw, compress_type=zipfile.ZIP_DEFLATED)

            if not wrote_ft:
                zout.writestr(
                    "word/fontTable.xml",
                    docx_xml_utils.synthesize_font_table_xml(doc_root),
                    compress_type=zipfile.ZIP_DEFLATED,
                )

            if has_active_comments and comments_bytes is not None:
                zout.writestr("word/comments.xml", comments_bytes, compress_type=zipfile.ZIP_DEFLATED)

            if not wrote_rels:
                empty_rels = (
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                    f'<Relationships xmlns="{REL_PKG_NS}"/>'
                ).encode("utf-8")
                zout.writestr(
                    "word/_rels/document.xml.rels",
                    docx_xml_utils._patch_document_rels_xml(
                        empty_rels,
                        ensure_comments_rel=has_active_comments,
                        keep_people=False,
                        existing_parts_low=kept_names_low,
                        ensure_font_table_rel=True,
                    ),
                    compress_type=zipfile.ZIP_DEFLATED,
                )

            if not wrote_ct:
                empty_ct = (
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                    f'<Types xmlns="{CT_NS}">'
                    f'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                    f'<Default Extension="xml" ContentType="application/xml"/>'
                    f'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                    f'</Types>'
                ).encode("utf-8")
                zout.writestr(
                    "[Content_Types].xml",
                    docx_xml_utils._patch_content_types_xml(
                        empty_ct,
                        ensure_comments_ct=has_active_comments,
                        keep_people=False,
                        has_emf_media=has_emf,
                        has_wmf_media=has_wmf,
                        existing_parts_low=kept_names_low,
                        ensure_font_table_ct=True,
                    ),
                    compress_type=zipfile.ZIP_DEFLATED,
                )
        os.replace(str(tmp_path), str(dst_docx))
    except Exception:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        raise


def inspect_fellowship_docx_quick(docx_path: Path) -> Dict:
    """Fast local inspection for GUI preview table (title, part_num, row_count, internal_parts)."""
    validate_docx_archive(docx_path)
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = _parse_safe_xml_bytes(_read_zip_member_bounded(zf, "word/document.xml"))
    body = root.find(f"{W}body")
    tbls = body.findall(f"{W}tbl") if body is not None else []
    for t_q in tbls:
        strip_staggered_grid_props_from_table(t_q)
    row_cnt = sum(len(t.findall(f"{W}tr")) for t in tbls)

    raw_title = ""
    if body is not None:
        for el in body:
            if _local_tag(el) == "tbl":
                break
            if _local_tag(el) == "p":
                tx = _get_p_text(el).strip()
                if tx and not _is_boilerplate_header_paragraph(tx) and not re.match(r"^\d+\.\s+[a-z]", tx):
                    raw_title = tx
    if not raw_title and tbls and len(tbls[0].findall(f"{W}tr")) > 0:
        trs0 = tbls[0].findall(f"{W}tr")
        if _is_main_title_table_row(trs0[0], trs0[1] if len(trs0) > 1 else None):
            tcs0 = trs0[0].findall(f"{W}tc")
            if tcs0:
                raw_title = _get_tc_text(tcs0[0]).strip()
    if not raw_title:
        raw_title = clean_title_noise(docx_path.stem, is_filename_stem=True)

    base_title, part_num = parse_title_and_part(raw_title, docx_path.name)
    if len(tbls) >= 2:
        part_num = None
    return {
        "path": str(docx_path),
        "filename": docx_path.name,
        "base_title": base_title or clean_title_noise(docx_path.stem, is_filename_stem=True),
        "part_num": part_num,
        "row_count": row_cnt,
        "table_count": len(tbls),
    }


def build_fellowship_output_name(
    tri_prefix: str,
    base_title: str,
    date_yyyymmdd: str,
    part_num: Optional[int] = None,
) -> str:
    """Format output filename per spec:
    Single part: 中英缅_《专题文稿选编（二）》-讨论纪要 2026年11月2日-01-三语稿-20261115.docx
    Merged:      中英缅_《专题文稿选编（二）》-讨论纪要 2026年11月2日-三语稿-20261115.docx
    """
    pfx = sanitize_filename_part(tri_prefix).rstrip("_")
    clean_title = sanitize_filename_part(clean_title_noise(base_title, is_filename_stem=False) or base_title)
    dt = re.sub(r"[^0-9]", "", date_yyyymmdd or "") or datetime.now().strftime("%Y%m%d")
    if part_num is not None:
        return f"{pfx}_{clean_title}-{part_num:02d}-三语稿-{dt}.docx"
    return f"{pfx}_{clean_title}-三语稿-{dt}.docx"


_MONO_TITLE_MAX_LEN = 72
_MONO_FILENAME_MAX_LEN = 120


def _is_unsafe_cut_char(ch: str) -> bool:
    """True if a cut placed right BEFORE `ch` would split a grapheme (combining marks, ZWJ/ZWNJ, variation selectors)."""
    if not ch:
        return False
    if unicodedata.category(ch) in ("Mn", "Mc", "Me"):
        return True
    return ch in ("\u200c", "\u200d") or 0xFE00 <= ord(ch) <= 0xFE0F


def _is_virama_like(ch: str) -> bool:
    return bool(ch) and (unicodedata.combining(ch) == 9 or "VIRAMA" in unicodedata.name(ch, "") or ch == "\u17d2")


def truncate_title_with_ellipsis(title: str, max_len: int = _MONO_TITLE_MAX_LEN) -> str:
    """
    Shorten `title` to at most `max_len` characters (including the trailing `...`).
    Prefers the last word boundary (space); otherwise cuts on a safe grapheme boundary so Bengali / Khmer /
    Myanmar / Hindi combining vowel signs and viramas are never split from their base consonant.
    """
    s = re.sub(r"\s+", " ", title or "").strip()
    if max_len <= 3 or len(s) <= max_len:
        return s
    budget = max_len - 3
    head = s[:budget]
    cut = -1
    if s[budget] == " ":
        cut = budget
    else:
        sp = head.rfind(" ")
        if sp >= max(1, int(budget * 0.5)):
            cut = sp
    if cut < 0:
        cut = budget
        while cut > 1 and (_is_unsafe_cut_char(s[cut]) or _is_virama_like(s[cut - 1])):
            cut -= 1
    out = s[:cut].rstrip(" ,;:，；：、-—–_.。")
    return (out or s[:budget]) + "..."


def _looks_like_title_text(cn: str, en: str, fl: str) -> bool:
    if not fl or len(fl) > 200:
        return False
    if cn:
        if len(cn) > 80:
            return False
        if len(re.findall(r"[。！？!?]", cn)) >= 2 or cn.endswith("。") or re.search(r"[：:]\s*[“\"]", cn):
            return False
    if en and (len(en) > 180 or len(re.findall(r"[.!?](?:\s|$)", en)) >= 2):
        return False
    if len(re.findall(r"[.!?।။។ฯ](?:\s|$)", fl)) >= 2:
        return False
    return True


_SEQ_PREFIX_RE = re.compile(
    r"^(?P<seq>\d{1,4}(?:-\d{1,4}){1,2}(?!\d)|\d{1,3}(?=[\s_.．、\-]))(?P<sep>[\s_.．、\-]*)(?=\S)"
)


def extract_leading_sequence_no(filename: str) -> str:
    """
    Return the article number in front of the title in a source filename, exactly as written:
    `中英孟 1-20_宝爱神话是信神的基础_20261217.docx` -> `1-20`, `中英乌_07_什么是…` -> `07`; '' when there is none.
    """
    s = Path(filename).stem if filename.lower().endswith(".docx") else filename
    s = _LEADING_BATCH_NOISE_RE.sub("", s.strip()).strip()
    s = re.sub(r"^(?:中英[^\s_\-\d]{0,4}|[A-Za-z]{2,4})[_\-\s]+", "", s).strip()
    m = _SEQ_PREFIX_RE.match(s)
    if not m or re.match(r"^(?:19|20)\d{2}-", m.group("seq")):
        return ""
    return m.group("seq")


def extract_monolingual_col3_title(tri_root: ET.Element, fallback_title: str = "") -> str:
    """
    Return the foreign (Col 3) main title from Row 0 of the first table of `tri_root`, e.g.
    `Как човек да се стреми към истината (39)`, sanitized for filenames. Falls back to `fallback_title` when Row 0 is
    a body paragraph (e.g. Part 2/3 files without a title row) or no table exists.
    """
    fb = sanitize_filename_part(fallback_title) if (fallback_title or "").strip() else ""
    if tri_root is None:
        return fb
    tbl = tri_root.find(f".//{W}tbl")
    if tbl is None:
        return fb
    rows = tbl.findall(f"{W}tr")
    if not rows:
        return fb
    tr0 = rows[0]
    tcs = tr0.findall(f"{W}tc")
    if len(tcs) < 3:
        return fb
    cn, en, fl = _row_cell_texts(tr0)[:3]
    if not fl:
        return fb
    next_tr = rows[1] if len(rows) > 1 else None
    is_title = _looks_like_title_text(cn, en, fl)
    if not is_title:
        try:
            is_title = _is_main_title_table_row(tr0, next_tr) and len(fl) <= 200
        except Exception:
            is_title = False
    if not is_title and fallback_title and cn:
        ratio = difflib.SequenceMatcher(None, re.sub(r"\s+", "", cn), re.sub(r"\s+", "", fallback_title)).ratio()
        is_title = ratio >= 0.8 and len(fl) <= 200
    if not is_title:
        return fb
    fl = _TITLE_PART_WORD_RE.sub("", fl).strip(" _-—–")
    return sanitize_filename_part(fl) if fl else fb


def build_monolingual_output_name(
    lang_code: str,
    base_title: str,
    date_yyyymmdd: str,
    part_num: Optional[int] = None,
    col3_title: str = "",
    max_title_len: int = _MONO_TITLE_MAX_LEN,
    seq_no: str = "",
) -> str:
    """Format target-language monolingual output filename alongside trilingual output.

    `BN_সুসমাচার প্রচার করা হল ...-20261224.docx` / `BG_Как човек ... (39)-02-20261225.docx`: prefers the Col 3
    foreign title (`col3_title`), falls back to `base_title`, no `-外文单语稿` suffix, long titles end with `...`.
    `seq_no` (the source file's article number, e.g. `1-20`) goes in front of the title: `BN_1-20_<外文标题>-日期.docx`.
    """
    code = sanitize_filename_part((lang_code or "XX").strip().upper()).rstrip("_") or "XX"
    if (col3_title or "").strip():
        clean_title = sanitize_filename_part(col3_title)
    else:
        clean_title = sanitize_filename_part(clean_title_noise(base_title, is_filename_stem=False) or base_title)
    dt = re.sub(r"[^0-9]", "", date_yyyymmdd or "") or datetime.now().strftime("%Y%m%d")
    part_seg = f"-{part_num:02d}" if part_num is not None else ""
    seq_seg = ""
    if seq_no:
        # Drop the same number when the title itself already starts with it (`72. Що стоїть…`)
        clean_title = re.sub(rf"^{re.escape(seq_no)}(?!\d)[\s_.．、\-]*(?=\S)", "", clean_title)
        seq_seg = f"{seq_no}_"
    overhead = len(code) + 1 + len(seq_seg) + len(part_seg) + 1 + len(dt) + len(".docx")
    title_budget = max(12, min(max_title_len, _MONO_FILENAME_MAX_LEN - overhead))
    final_title = truncate_title_with_ellipsis(clean_title, title_budget)
    return f"{code}_{seq_seg}{final_title}{part_seg}-{dt}.docx"


_MONO_MARGIN_DXA = "1134"  # 2 cm


def _set_mono_body_layout(p: ET.Element) -> None:
    """First-line indent of 2 characters + justified, unless the paragraph is centered / right-aligned or a list item."""
    ppr = p.find(f"{W}pPr")
    if ppr is None:
        ppr = ET.Element(f"{W}pPr")
        p.insert(0, ppr)
    jc = ppr.find(f"{W}jc")
    if jc is not None and jc.attrib.get(f"{W}val") in ("center", "right", "end"):
        return
    if ppr.find(f"{W}numPr") is not None:
        return
    sizes = [int(v) for v in (get_run_sz_val(r) for r in p.findall(f"{W}r")) if v and v.isdigit()]
    half_pt = max(sizes) if sizes else 24
    ind = _upsert_ppr_child(ppr, "ind")
    ind.attrib.clear()
    ind.attrib[f"{W}firstLineChars"] = "200"
    ind.attrib[f"{W}firstLine"] = str(half_pt * 20)  # 2 characters at this font size
    _upsert_ppr_child(ppr, "jc").attrib[f"{W}val"] = "both"
    _sort_ppr_children(ppr)


def _is_mono_heading_row(tr: ET.Element, foreign_ps: List[ET.Element]) -> bool:
    """Short row whose foreign text is entirely bold: a section heading, which stays flush left."""
    runs = [r for p in foreign_ps for r in p.findall(f"{W}r") if "".join(t.text or "" for t in r.findall(f"{W}t")).strip()]
    return bool(runs) and all(is_run_bold(r) for r in runs) and _is_section_heading_row(tr)


def export_monolingual_col3_docx(
    src_docx: Path,
    dst_docx: Path,
    tri_root: ET.Element,
    lang_code: str = "",
) -> Path:
    """
    Build a clean Portrait A4 target-language-only monolingual Word `.docx` from Col 3 of `tri_root`'s table,
    preserving all target-language fonts, font sizes, bold/blue/red styling, citations, and RTL bidi alignment.
    """
    mono_root = copy.deepcopy(tri_root)
    strip_comment_markers_from_root(mono_root)
    body = mono_root.find(f"{W}body")
    if body is None:
        write_cleaned_docx(src_docx, dst_docx, mono_root, comments_root=None)
        return dst_docx

    sect_pr = body.find(f"{W}sectPr")
    tbls = body.findall(f"{W}tbl")
    extracted_paras: List[ET.Element] = []
    is_rtl_lang = (lang_code or "").strip().upper() in ("AR", "HE", "FA", "UR")

    if tbls:
        prev_was_spacer = True
        for tbl_idx, tbl in enumerate(tbls):
            tbl_rows = tbl.findall(f"{W}tr")
            for r_idx, tr in enumerate(tbl_rows):
                tcs = tr.findall(f"{W}tc")
                if not tcs:
                    continue
                if _is_all_empty_row(tr):
                    if not prev_was_spacer:
                        sp_p = ET.Element(f"{W}p")
                        if is_rtl_lang:
                            sp_ppr = ET.SubElement(sp_p, f"{W}pPr")
                            ET.SubElement(sp_ppr, f"{W}bidi")
                        extracted_paras.append(sp_p)
                        prev_was_spacer = True
                    continue
                target_tc = tcs[2] if len(tcs) >= 3 else tcs[-1]
                cell_ps = target_tc.findall(f"{W}p")
                non_empty_ps = [p for p in cell_ps if not _is_effectively_empty_paragraph(p)]
                next_tr = tbl_rows[r_idx + 1] if r_idx + 1 < len(tbl_rows) else None
                is_heading = (tbl_idx == 0 and r_idx == 0 and _is_main_title_table_row(tr, next_tr)) or (
                    _is_mono_heading_row(tr, non_empty_ps)
                )
                for p_el in non_empty_ps:
                    cp = copy.deepcopy(p_el)
                    if not is_heading:
                        _set_mono_body_layout(cp)
                    if is_rtl_lang:
                        ppr = cp.find(f"{W}pPr")
                        if ppr is None:
                            ppr = ET.Element(f"{W}pPr")
                            cp.insert(0, ppr)
                        _upsert_ppr_child(ppr, "bidi")
                        _sort_ppr_children(ppr)
                    extracted_paras.append(cp)
                    prev_was_spacer = False

    # Trim trailing blank spacer paragraphs
    while extracted_paras and _is_effectively_empty_paragraph(extracted_paras[-1]):
        extracted_paras.pop()

    for ch in list(body):
        if ch is not sect_pr:
            body.remove(ch)

    if not extracted_paras:
        extracted_paras.append(ET.Element(f"{W}p"))

    ins_idx = 0
    for p_el in extracted_paras:
        body.insert(ins_idx, p_el)
        ins_idx += 1

    # Portrait A4 page setup for comfortable monolingual fellowship reading
    if sect_pr is None:
        sect_pr = ET.SubElement(body, f"{W}sectPr")
    pg_sz = sect_pr.find(f"{W}pgSz")
    if pg_sz is None:
        pg_sz = ET.SubElement(sect_pr, f"{W}pgSz")
    pg_sz.attrib.pop(f"{W}orient", None)
    pg_sz.attrib[f"{W}w"] = "11906"
    pg_sz.attrib[f"{W}h"] = "16838"
    pg_mar = sect_pr.find(f"{W}pgMar")
    if pg_mar is None:
        pg_mar = ET.SubElement(sect_pr, f"{W}pgMar")
    for k, v in (("top", _MONO_MARGIN_DXA), ("right", _MONO_MARGIN_DXA), ("bottom", _MONO_MARGIN_DXA), ("left", _MONO_MARGIN_DXA), ("header", "720"), ("footer", "720"), ("gutter", "0")):
        pg_mar.attrib[f"{W}{k}"] = v

    write_cleaned_docx(src_docx, dst_docx, mono_root, comments_root=None)
    return dst_docx


def extract_fellowship_article_group_key(src_path: Path, base_title: str = "") -> Tuple[str, str]:
    """
    Compute `(parent_dir_norm, article_root_key)` so:
      1. Files in different article subfolders (`合并part/篇目A/`, `合并part/篇目B/`) stay in distinct groups;
      2. Hierarchical outline sub-parts in the same folder (`24_Item Ten (Part One)_I. 0...`, `_I. A...`, `_I. C... Part 1`)
         share the same `article_root_key` (`24_item ten (part one)`), while unrelated files in that folder
         (`中英阿_22_第二十二章（二十二）`) get their own separate group!
    """
    parent_norm = os.path.normcase(str(src_path.parent.resolve()))
    sec_str, _ = _split_stem_section_and_part(src_path.name)
    # Strip leading trilingual/language prefixes (`中英缅_`, `LT_`, `Final_`)
    root_s = re.sub(r"^(?:中英[^\s_\-]{1,4}|[A-Za-z]{2,4})[_\-\s]+", "", sec_str).strip()
    # Strip trailing `-三语稿` noise
    root_s = re.sub(r"[\s\-—–_]*三语稿[\s\-—–_]*$", "", root_s).strip()
    # Strip hierarchical outline suffix after underscore/dash, e.g. `24_Item Ten (Part One)_I. A. Despising...` -> `24_Item Ten (Part One)`
    m_outline = re.match(r"^(.{4,}?)[_\-—–]+\s*(?:[IVX]+\.|[A-Z]\.|[（(]\d+[)）]|\d+[．.、])\s*.+$", root_s)
    if m_outline:
        root_s = m_outline.group(1).strip()
    norm_root = re.sub(r"[\s_\-—–《》“”\"']+", "", root_s).lower()
    if not norm_root and base_title:
        norm_root = re.sub(r"[\s_\-—–《》“”\"']+", "", base_title).lower()
    return parent_norm, (norm_root or src_path.stem.lower())


def group_fellowship_docs_for_merge(
    processed_docs: List[Dict],
    preserve_input_order: bool = False,
    force_merge_by_folder: bool = False,
) -> List[List[Dict]]:
    """
    Group `processed_docs` into ordered article groups.
    When `preserve_input_order=True`, keeps the exact user-specified order within each group (never overriding manual drag-and-drop).
    When `force_merge_by_folder=True`, groups strictly by parent folder so manually ordered files with non-standard/non-Part names
    in the same folder merge into a single combined document in exact list order.
    """
    groups_map: Dict[Tuple[str, str], List[Dict]] = {}
    group_order: List[Tuple[str, str]] = []
    title_to_key: Dict[Tuple[str, str], Tuple[str, str]] = {}

    for item in processed_docs:
        sp: Path = item["src_path"]
        bt: str = str(item.get("base_title") or "").strip()
        if force_merge_by_folder:
            p_norm = os.path.normcase(str(sp.parent.resolve()))
            g_key = (p_norm, "__manual_folder_group__")
        else:
            p_norm, art_k = extract_fellowship_article_group_key(sp, bt)
            bt_norm = re.sub(r"[\s_\-—–《》“”\"']+", "", bt).lower()
            g_key = (p_norm, art_k)
            if bt_norm and (p_norm, bt_norm) in title_to_key:
                g_key = title_to_key[(p_norm, bt_norm)]
            if bt_norm:
                title_to_key.setdefault((p_norm, bt_norm), g_key)
        if g_key not in groups_map:
            groups_map[g_key] = []
            group_order.append(g_key)
        groups_map[g_key].append(item)

    out_groups: List[List[Dict]] = []
    for gk in group_order:
        grp = groups_map[gk]
        if preserve_input_order or force_merge_by_folder:
            out_groups.append(list(grp))
        else:
            sorted_src = natural_sort_docx_paths([it["src_path"] for it in grp])
            rank = {p: idx for idx, p in enumerate(sorted_src)}
            grp_sorted = sorted(grp, key=lambda it: rank.get(it["src_path"], 0))
            out_groups.append(grp_sorted)
    return out_groups


def run_fellowship_pipeline(
    input_files: List[str],
    output_dir: str,
    output_mode: str = "single_only",  # "single_only", "merged_only", "both"
    lang_code: str = "AUTO",
    tri_prefix_override: str = "",
    quote_mode: str = "auto",  # "auto", "curly", "skip"
    date_yyyymmdd: str = "",
    enable_ai_col3: bool = True,
    sync_red: bool = True,
    delete_comments: bool = False,
    export_monolingual: bool = False,
    api_key=None,
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
    preserve_input_order: bool = False,
    force_merge_by_folder: bool = False,
) -> Dict:
    """Execute Multi-Part / Fellowship Manuscript cleaning, styling, typography, and merging."""

    def log(msg: str):
        if log_fn:
            log_fn(msg)

    def prog(pct: float, stage: str):
        if progress_fn:
            progress_fn(pct, stage)

    raw_paths = [Path(x).resolve() for x in input_files if str(x).strip()]
    sorted_paths = list(raw_paths) if preserve_input_order else natural_sort_docx_paths(raw_paths)
    if not sorted_paths:
        raise ValueError("未提供任何待整理的 .docx 文档。")

    out_dir_p = Path(output_dir).resolve()
    out_dir_p.mkdir(parents=True, exist_ok=True)

    langs = load_languages()
    resolved_code = (lang_code or "AUTO").strip().upper()
    if resolved_code == "AUTO":
        hint_blob = " ".join([sorted_paths[0].parent.name] + [p.name for p in sorted_paths[:3]])
        det = detect_lang_code_from_hint(hint_blob, langs)
        if det:
            resolved_code = det

    # Fallback script detection from first document's Col 3 text when filename had no language keyword/code
    if resolved_code == "AUTO":
        try:
            validate_docx_archive(sorted_paths[0])
            with zipfile.ZipFile(sorted_paths[0], "r") as zf0:
                r0_xml = _parse_safe_xml_bytes(_read_zip_member_bounded(zf0, "word/document.xml"))
            tbl0 = r0_xml.find(f".//{W}tbl")
            if tbl0 is not None:
                c3_sample = "".join(
                    _get_tc_text(tr.findall(f"{W}tc")[2])[:400]
                    for tr in tbl0.findall(f"{W}tr")[:6]
                    if len(tr.findall(f"{W}tc")) >= 3
                )
                det_script = detect_lang_code_from_col3_script(c3_sample)
                if det_script:
                    resolved_code = det_script
        except Exception:
            pass

    lang_typo = get_lang_typography(resolved_code, langs)

    tri_prefix = (tri_prefix_override or "").strip().rstrip("_")
    if not tri_prefix:
        tri_prefix = get_tri_prefix(resolved_code, langs)

    dt_str = re.sub(r"[^0-9]", "", date_yyyymmdd or "") or datetime.now().strftime("%Y%m%d")

    pool = None
    if enable_ai_col3:
        if isinstance(api_key, ApiKeyPool):
            pool = api_key
        elif api_key:
            try:
                pool = ApiKeyPool(api_key, rotation_mode=rotation_mode)
            except ValueError:
                pool = None

    # Check missing Part numbers strictly within each distinct section group
    sec_part_groups: Dict[str, List[int]] = {}
    for p in sorted_paths:
        sec_k, pn_k = _split_stem_section_and_part(p.name)
        if pn_k is not None:
            sec_part_groups.setdefault(sec_k.lower(), []).append(pn_k)
    for sec_k, pnums_grp in sec_part_groups.items():
        if len(pnums_grp) >= 2:
            expected = list(range(min(pnums_grp), max(pnums_grp) + 1))
            missing = sorted(set(expected) - set(pnums_grp))
            if missing:
                log(f"⚠️ 提醒：分篇组「{sec_k[:40]}」检测到序号跳号，缺失 Part {missing}，请留意是否漏拖文件！")

    apply_q_col2 = quote_mode != "skip"
    if quote_mode == "skip":
        apply_q_col3 = False
    elif quote_mode == "curly":
        apply_q_col3 = True
    else:
        apply_q_col3 = resolved_code != "FR"

    processed_docs: List[Dict] = []
    ai_failed_items: List[str] = []
    retained_comment_summary: List[str] = []
    prior_para_pairs: List[Tuple[str, str]] = []
    global_next_cid = 1
    total_files = len(sorted_paths)

    for idx, src_p in enumerate(sorted_paths):
        base_pct = 5.0 + (idx / max(1, total_files)) * 75.0
        prog(base_pct, f"正在清洗并还原格式 [{idx + 1}/{total_files}]：{src_p.name}")
        log(f"▶ [{idx + 1}/{total_files}] 处理文档：{src_p.name}")

        validate_docx_archive(src_p)
        with zipfile.ZipFile(src_p, "r") as zf:
            doc_root = _parse_safe_xml_bytes(_read_zip_member_bounded(zf, "word/document.xml"))
            raw_comments_dict = load_fellowship_comments_dict(zf)
        bake_style_indent_and_alignment(doc_root, docx_xml_utils.load_docx_styles_xml(src_p))

        # 1. Unwrap <w:sdt> content controls
        sdt_n = unwrap_all_sdts(doc_root)
        # 2. Accept track changes & strip highlights while keeping comment anchors temporarily for row-accurate extraction
        rev_n, _ = accept_revisions_and_strip_comments(doc_root, strip_comments=False)
        # 2.5 Replace 100% of non-breaking spaces (`\u00A0`, `\u202F`, `\u2007`) with normal ASCII spaces (`' '`)
        nbsp_n = normalize_nonbreaking_spaces_in_root(doc_root)
        # 2.6 Normalize any staggered-border 4+ cell rows in every `<w:tbl>` to clean 3-column rows BEFORE header/merge/style steps!
        for _tbl_pre in doc_root.findall(f".//{W}tbl"):
            strip_staggered_grid_props_from_table(_tbl_pre)
        # 3. Single-doc multi-part detection & internal table merge (Feedback #3)
        was_internally_merged, merged_extra_tbls = merge_internal_part_tables_in_body(
            doc_root, output_mode=output_mode
        )
        # 4. Enforce Landscape A4 page setup
        enforce_landscape_page_setup(doc_root)
        # 5. Clean boilerplate header & normalize title (stripping part1 if single-doc multi-part merged)
        base_title, part_num, title_p = clean_body_header_and_extract_title(
            doc_root,
            src_p.name,
            force_strip_part=(was_internally_merged and total_files == 1),
        )

        body = doc_root.find(f"{W}body")
        tbl = body.find(f"{W}tbl")
        if tbl is None:
            # e.g. a previously exported monolingual `BG_<外文标题>-YYYYMMDD.docx` (no `-外文单语稿` tag anymore) re-dragged in
            log(f"   ⚠️ 跳过：{src_p.name} 中未找到三语表格（可能是已导出的外文单语稿），不参与整理/合并。")
            continue

        # Resolve effective language per file early so consecutive-space normalization & typography know `doc_lang_code`
        doc_lang_code = (lang_code or "AUTO").strip().upper()
        if doc_lang_code == "AUTO":
            det_f = detect_lang_code_from_hint(f"{src_p.parent.name} {src_p.name}", langs)
            if det_f:
                doc_lang_code = det_f
            elif tbl is not None:
                c3_s = "".join(
                    _get_tc_text(tr.findall(f"{W}tc")[2])[:400]
                    for tr in tbl.findall(f"{W}tr")[:6]
                    if len(tr.findall(f"{W}tc")) >= 3
                )
                det_sc = detect_lang_code_from_col3_script(c3_s)
                if det_sc:
                    doc_lang_code = det_sc
        if doc_lang_code == "AUTO":
            doc_lang_code = resolved_code
        doc_lang_typo = get_lang_typography(doc_lang_code, langs)
        doc_tri_prefix = (tri_prefix_override or "").strip().rstrip("_") or get_tri_prefix(doc_lang_code, langs)
        is_thai_doc = (doc_lang_code == "TH")

        # 6. Strip trailing spaces, collapse consecutive mid-paragraph spaces (e.g. Khmer), & remove empty paragraphs
        clean_table_trailing_spaces_and_empty_paragraphs(tbl, preserve_double_spaces=is_thai_doc)

        # 6.5 Extract structured comment records on merged/cleaned `tbl`, then strip raw comment markers before run styling
        extracted_cmts = extract_table_comment_records(tbl, raw_comments_dict)
        cmt_n = strip_comment_markers_from_root(doc_root)

        # 7. Pre-capture Col 1 & Col 2 source citation hints (including original sz=21) BEFORE size overwrite
        cit_hints_map = capture_table_citation_hints(tbl)

        # Auto-detect guillemets « » in auto quote mode so French/Greek guillemets are preserved cleanly
        use_q_col3 = apply_q_col3
        if quote_mode == "auto" and use_q_col3:
            sample_c3 = "".join(
                _get_tc_text(tr.findall(f"{W}tc")[2])[:300]
                for tr in tbl.findall(f"{W}tr")[:5]
                if len(tr.findall(f"{W}tc")) >= 3
            )
            if "«" in sample_c3 and "»" in sample_c3:
                use_q_col3 = False

        # 8. Curly quotes on Col 2 & Col 3 BEFORE span alignment
        apply_curly_quotes_to_table(
            tbl=tbl,
            apply_curly_quotes_col2=apply_q_col2,
            apply_curly_quotes_col3=use_q_col3,
        )

        # 9. Sync Col 3 blue (#0000FF), optional red (#FF0000), & bold (<w:b/>) BEFORE citation font-size slicing
        sync_stats = sync_table_col3_blue_and_bold(
            tbl=tbl,
            api_pool=pool,
            model=model,
            api_mode=api_mode,
            enable_ai_col3=enable_ai_col3,
            sync_red=sync_red,
            log_fn=log,
        )
        if sync_stats.get("failed_rows"):
            ai_failed_items.append(f"{src_p.name}（第 {sync_stats['failed_rows']} 行）")

        # 10. Standard fonts + Thai/default sizes + multi-script & source citations + exact 20pt spacing
        cit_cnt = enforce_table_spacing_and_typography(
            tbl=tbl,
            lang_code=doc_lang_code,
            lang_typo=doc_lang_typo,
            citation_hints_map=cit_hints_map,
        )

        # 10.5 Smart Comment Verification (`delete_comments=True` strips 100%; `False` auto-deletes verified matching
        #      God's-word/scripture quote comments and retains ONLY mismatched/editorial comments for human review!)
        if delete_comments:
            retained_cmts_root = None
            verified_del_cnt = len(extracted_cmts)
            retained_cmt_cnt = 0
            retained_rows_1b = []
        else:
            (
                retained_cmts_root,
                verified_del_cnt,
                retained_cmt_cnt,
                retained_rows_1b,
                prior_para_pairs,
                global_next_cid,
            ) = verify_and_retain_fellowship_comments(
                tbl=tbl,
                comment_records=extracted_cmts,
                prior_doc_para_pairs=prior_para_pairs,
                next_cid_start=global_next_cid,
                retain_all=False,
            )
            if retained_rows_1b:
                retained_comment_summary.append(
                    f"{src_p.name}（保留 {retained_cmt_cnt} 条不一致/提示批注，位于第 {retained_rows_1b} 行）"
                )

        # 10.8 Col 3 first-line indent & justification follow Col 2 / Col 1 when the translator's copy lost them
        rtl_n = apply_rtl_layout_to_col3(tbl)
        if rtl_n:
            log(f"   ↪ 第 3 列已统一为从右到左、两端对齐 {rtl_n} 段")
        layout_n = restore_col3_indent_and_justification(tbl)
        if layout_n:
            log(f"   ↪ 第 3 列已补回首行缩进/两端对齐 {layout_n} 段（与同行英文/中文一致）")

        # 11. Final cell empty-paragraph & whitespace sweep + strip staggered gridSpan props & balance 3-column widths
        clean_table_trailing_spaces_and_empty_paragraphs(tbl, preserve_double_spaces=is_thai_doc)
        w_tuple = balance_three_column_widths(doc_root, tbl, lang_typo=doc_lang_typo)

        merge_note = f" | 文档内合并 {merged_extra_tbls + 1} 个part表" if was_internally_merged else ""
        font_note = f" | 外文字体 {doc_lang_typo['font']}" if doc_lang_typo.get("font") else ""
        if extracted_cmts:
            if delete_comments:
                cmt_note = f"已强制删除批注 {verified_del_cnt} 条"
            else:
                cmt_note = f"核对批注(一致已删 {verified_del_cnt} 条, 留审 {retained_cmt_cnt} 条)"
        else:
            cmt_note = f"清修订 {rev_n} 处"
        nbsp_note = f" | 净化不间断空格 {nbsp_n} 处" if nbsp_n > 0 else ""
        log(
            f"   ✓ 拆控件 {sdt_n} 处 | {cmt_note}{nbsp_note}{merge_note} | "
            f"第3列样式同步(确定性 {sync_stats['tier1_synced']} 处, AI/本地 {sync_stats['ai_synced'] + sync_stats.get('local_fallback_synced', 0)} 段) | "
            f"摘自字号 {cit_cnt} 处{font_note} | 列宽 {w_tuple}"
        )

        processed_docs.append(
            {
                "src_path": src_p,
                "root": doc_root,
                "comments_root": retained_cmts_root,
                "base_title": base_title,
                "part_num": part_num,
                "title_p": title_p,
                "tbl": tbl,
                "was_internally_merged": was_internally_merged,
                "doc_lang_code": doc_lang_code,
                "doc_lang_typo": doc_lang_typo,
                "doc_tri_prefix": doc_tri_prefix,
            }
        )

    # Assign synthetic sequential part numbers ONLY when multiple unnumbered files share the exact same base_title
    title_none_counts: Dict[str, int] = {}
    for item in processed_docs:
        if item["part_num"] is None:
            tk_norm = item["base_title"].strip().lower()
            title_none_counts[tk_norm] = title_none_counts.get(tk_norm, 0) + 1
    title_seq_tracker: Dict[str, int] = {}
    for item in processed_docs:
        if item["part_num"] is None:
            tk_norm = item["base_title"].strip().lower()
            if title_none_counts.get(tk_norm, 0) > 1:
                seq_n = title_seq_tracker.get(tk_norm, 0) + 1
                title_seq_tracker[tk_norm] = seq_n
                item["part_num"] = seq_n

    # Foreign Col 3 title per doc for monolingual filenames; Part 2..N without a title row borrow the title of a
    # sibling part (same base title) so all parts share `BG_<外文标题>-NN-日期.docx`.
    if export_monolingual:
        for item in processed_docs:
            item["col3_title"] = extract_monolingual_col3_title(item["root"], fallback_title="")
        title_to_col3: Dict[str, str] = {}
        for item in processed_docs:
            if item["col3_title"]:
                title_to_col3.setdefault(item["base_title"].strip().lower(), item["col3_title"])
        for item in processed_docs:
            if not item["col3_title"]:
                item["col3_title"] = title_to_col3.get(item["base_title"].strip().lower(), "")

    saved_files: List[str] = []
    saved_paths_seen: Set[str] = set()
    monolingual_files: List[str] = []

    if output_mode in ("single_only", "both"):
        prog(84.0, "正在导出单篇整理定稿（修订模式：关闭）...")
        for item in processed_docs:
            if output_mode == "both" and total_files == 1 and item["part_num"] is None:
                continue
            it_pfx = item.get("doc_tri_prefix") or tri_prefix
            it_code = item.get("doc_lang_code") or resolved_code
            out_name = build_fellowship_output_name(
                tri_prefix=it_pfx,
                base_title=item["base_title"],
                date_yyyymmdd=dt_str,
                part_num=item["part_num"],
            )
            dst_p = out_dir_p / out_name
            if item["part_num"] is not None:
                set_clean_top_title_paragraph(item["title_p"], f"{item['base_title']}-{item['part_num']:02d}")
            else:
                set_clean_top_title_paragraph(item["title_p"], item["base_title"])
            write_cleaned_docx(
                item["src_path"],
                dst_p,
                item["root"],
                comments_root=item["comments_root"],
                preserve_double_spaces=(it_code == "TH"),
            )
            saved_files.append(str(dst_p))
            saved_paths_seen.add(str(dst_p))
            log(f"✅ 已输出单篇：{dst_p.name}")

            if export_monolingual and output_mode == "single_only":
                mono_name = build_monolingual_output_name(
                    lang_code=it_code,
                    base_title=item["base_title"],
                    date_yyyymmdd=dt_str,
                    part_num=item["part_num"],
                    col3_title=item.get("col3_title", ""),
                    seq_no=extract_leading_sequence_no(item["src_path"].name),
                )
                mono_dst = out_dir_p / mono_name
                export_monolingual_col3_docx(item["src_path"], mono_dst, item["root"], lang_code=it_code)
                if str(mono_dst) not in saved_paths_seen:
                    saved_files.append(str(mono_dst))
                    saved_paths_seen.add(str(mono_dst))
                monolingual_files.append(str(mono_dst))
                log(f"📄 已同步输出外文单语稿：{mono_dst.name}")

    if output_mode in ("merged_only", "both"):
        article_groups = group_fellowship_docs_for_merge(
            processed_docs,
            preserve_input_order=preserve_input_order,
            force_merge_by_folder=force_merge_by_folder,
        )
        prog(92.0, f"正在按顺序合并 {len(article_groups)} 篇总文档并全局均衡三列宽度...")
        for g_idx, grp_docs in enumerate(article_groups, 1):
            first = grp_docs[0]
            grp_pfx = first.get("doc_tri_prefix") or tri_prefix
            grp_code = first.get("doc_lang_code") or resolved_code
            grp_typo = first.get("doc_lang_typo") or lang_typo

            merged_root = copy.deepcopy(first["root"])
            merged_comments_root = None if delete_comments else docx_xml_utils.new_comments_root()
            if merged_comments_root is not None and first["comments_root"] is not None:
                for c_el in first["comments_root"].findall(f"{W}comment"):
                    merged_comments_root.append(copy.deepcopy(c_el))
            enforce_landscape_page_setup(merged_root)
            merged_body = merged_root.find(f"{W}body")
            merged_title_p = merged_body.find(f"{W}p")
            merged_tbl = merged_body.find(f"{W}tbl")

            if merged_title_p is not None:
                set_clean_top_title_paragraph(merged_title_p, first["base_title"])

            p1_rows = merged_tbl.findall(f"{W}tr")
            seen_headers: List[ET.Element] = list(p1_rows[:2] if len(p1_rows) >= 2 else p1_rows[:1])

            for extra in grp_docs[1:]:
                extra_rows = extra["tbl"].findall(f"{W}tr")
                _append_part_rows_into_table(merged_tbl, extra["tbl"], seen_headers, deep_copy=True)
                if extra_rows:
                    seen_headers.extend(extra_rows[:2] if len(extra_rows) >= 2 else extra_rows[:1])
                if merged_comments_root is not None and extra["comments_root"] is not None:
                    for c_el in extra["comments_root"].findall(f"{W}comment"):
                        merged_comments_root.append(copy.deepcopy(c_el))

            # Move mid-document `Footnotes:` blocks (e.g. at the end of Part 3) to the very end, after the date row
            fn_moved = relocate_mid_document_footnotes_to_end(merged_tbl)
            if fn_moved:
                log(f"   ↪ 已将中间 part 的 {fn_moved} 处 Footnotes 脚注区块挪到全文末尾（日期之后）")

            if merged_comments_root is not None and len(merged_comments_root.findall(f"{W}comment")) == 0:
                merged_comments_root = None

            clean_table_trailing_spaces_and_empty_paragraphs(merged_tbl, preserve_double_spaces=(grp_code == "TH"))
            merged_widths = balance_three_column_widths(merged_root, merged_tbl, lang_typo=grp_typo)
            total_merged_rows = len(merged_tbl.findall(f"{W}tr"))

            merged_name = build_fellowship_output_name(
                tri_prefix=grp_pfx,
                base_title=first["base_title"],
                date_yyyymmdd=dt_str,
                part_num=None,
            )
            merged_dst = out_dir_p / merged_name
            write_cleaned_docx(
                first["src_path"],
                merged_dst,
                merged_root,
                comments_root=merged_comments_root,
                preserve_double_spaces=(grp_code == "TH"),
            )
            if str(merged_dst) not in saved_paths_seen:
                saved_files.append(str(merged_dst))
                saved_paths_seen.add(str(merged_dst))
            log(
                f"🎉 [{g_idx}/{len(article_groups)}] 已输出汇总合并总文档（由 {len(grp_docs)} 个分篇合并，共 {total_merged_rows} 行 | 列宽 {merged_widths}）：{merged_dst.name}"
            )

            if export_monolingual:
                grp_col3_title = extract_monolingual_col3_title(merged_root, fallback_title="") or next(
                    (d.get("col3_title", "") for d in grp_docs if d.get("col3_title")), ""
                )
                # Parts of one article share its number; a merge of differently numbered articles has no single number
                grp_seqs = {extract_leading_sequence_no(d["src_path"].name) for d in grp_docs} - {""}
                mono_name = build_monolingual_output_name(
                    lang_code=grp_code,
                    base_title=first["base_title"],
                    date_yyyymmdd=dt_str,
                    part_num=None,
                    col3_title=grp_col3_title,
                    seq_no=grp_seqs.pop() if len(grp_seqs) == 1 else "",
                )
                mono_dst = out_dir_p / mono_name
                export_monolingual_col3_docx(first["src_path"], mono_dst, merged_root, lang_code=grp_code)
                if str(mono_dst) not in saved_paths_seen:
                    saved_files.append(str(mono_dst))
                    saved_paths_seen.add(str(mono_dst))
                monolingual_files.append(str(mono_dst))
                log(f"📄 [{g_idx}/{len(article_groups)}] 已同步输出外文单语稿：{mono_dst.name}")

    prog(100.0, f"整理完成！共输出 {len(saved_files)} 份文档")
    return {
        "saved_files": saved_files,
        "monolingual_files": monolingual_files,
        "tri_prefix": tri_prefix,
        "lang_code": resolved_code,
        "font": lang_typo.get("font", ""),
        "ai_failed_items": ai_failed_items,
        "retained_comments": retained_comment_summary,
    }


# ---------------- Step 9: Standalone Batch Split Whole Articles by Reference Parts (`拆part`) ----------------

def _norm_split_match_cn(s: str) -> str:
    return re.sub(r"[\s\u3000\W_]+", "", (s or "")).lower()


def _norm_split_match_en(s: str) -> str:
    s_clean = re.sub(r"\(\s*(?:s|pl)\s*\)", "", (s or ""), flags=re.IGNORECASE)
    words = re.findall(r"[A-Za-z0-9]+", s_clean.lower())
    return " ".join(words)


def _extract_docx_match_units(docx_path: Path) -> Dict[str, Any]:
    """
    Extract ordered content units (table rows or body paragraphs) + n-gram fingerprint for matching
    whole-article `.docx` files against reference part `.docx` files (whether 3-col, 2-col, or 1-col English/Chinese).
    """
    validate_docx_archive(docx_path)
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = _parse_safe_xml_bytes(_read_zip_member_bounded(zf, "word/document.xml"))
    unwrap_all_sdts(root)
    accept_revisions_and_strip_comments(root, strip_comments=False)

    body = root.find(f"{W}body")
    tbl = body.find(f"{W}tbl") if body is not None else None
    units: List[Dict[str, Any]] = []
    cn_grams: Set[str] = set()
    en_grams: Set[str] = set()

    def _add_grams(cn_t: str, en_t: str):
        nc = _norm_split_match_cn(cn_t)
        if len(nc) >= 10:
            step = max(4, len(nc) // 25)
            for k in range(0, len(nc) - 9, step):
                cn_grams.add(nc[k : k + 10])
        ne = _norm_split_match_en(en_t)
        ew = ne.split()
        if len(ew) >= 5:
            step_e = max(2, len(ew) // 25)
            for k in range(0, len(ew) - 4, step_e):
                en_grams.add(" ".join(ew[k : k + 5]))

    if tbl is not None:
        for r_i, tr in enumerate(tbl.findall(f"{W}tr")):
            tcs = tr.findall(f"{W}tc")
            c1 = _get_tc_text(tcs[0]).strip() if len(tcs) >= 1 else ""
            c2 = _get_tc_text(tcs[1]).strip() if len(tcs) >= 2 else ""
            c3 = _get_tc_text(tcs[2]).strip() if len(tcs) >= 3 else ""
            # If 1-col table or English monolingual table, detect whether c1 is English
            has_cjk = bool(re.search(r"[\u4e00-\u9fff]", c1))
            cn_val = c1 if has_cjk else ""
            en_val = c2 if has_cjk else (c1 if re.search(r"[A-Za-z]{3,}", c1) else c2)
            is_empty = not (c1 or c2 or c3)
            units.append({
                "idx": r_i,
                "cn": cn_val,
                "en": en_val,
                "cn_norm": _norm_split_match_cn(cn_val),
                "en_norm": _norm_split_match_en(en_val),
                "is_empty": is_empty,
                "is_short_header": (not is_empty) and len(cn_val or en_val) <= 65 and r_i <= 2,
            })
            _add_grams(cn_val, en_val)
    elif body is not None:
        for p_i, p_el in enumerate(body.findall(f"{W}p")):
            tx = _get_p_text(p_el).strip()
            if _is_boilerplate_header_paragraph(tx):
                continue
            has_cjk = bool(re.search(r"[\u4e00-\u9fff]", tx))
            cn_val = tx if has_cjk else ""
            en_val = "" if has_cjk else tx
            units.append({
                "idx": p_i,
                "cn": cn_val,
                "en": en_val,
                "cn_norm": _norm_split_match_cn(cn_val),
                "en_norm": _norm_split_match_en(en_val),
                "is_empty": not bool(tx),
                "is_short_header": bool(tx) and len(tx) <= 65 and p_i <= 2,
            })
            _add_grams(cn_val, en_val)

    return {
        "path": docx_path,
        "has_table": tbl is not None,
        "units": units,
        "cn_grams": cn_grams,
        "en_grams": en_grams,
    }


def _collect_whole_docx_list(inputs: Sequence[Union[str, Path]]) -> List[Path]:
    out: List[Path] = []
    seen: Set[str] = set()
    for item in inputs:
        s = str(item or "").strip()
        if not s:
            continue
        p = Path(s).resolve()
        cands = (
            [f for f in sorted(p.rglob("*.docx")) if not f.name.startswith("~$") and not f.name.startswith(".")]
            if p.is_dir()
            else ([p] if (p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$")) else [])
        )
        for c in cands:
            nk = os.path.normcase(str(c.resolve()))
            if nk not in seen:
                seen.add(nk)
                out.append(c.resolve())
    return out


def _collect_reference_part_groups(ref_dir: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Scan `ref_dir` for reference part `.docx` groups:
      - Subfolders containing `.docx` parts form distinct reference groups;
      - `.docx` files in the same folder are sub-grouped via `extract_fellowship_article_group_key` so multiple
        reference articles in one folder still group cleanly!
    """
    rp = Path(ref_dir).resolve()
    if not rp.exists():
        raise FileNotFoundError(f"未找到旧分part参考路径：{rp}")
    all_files = (
        [rp]
        if (rp.is_file() and rp.suffix.lower() == ".docx")
        else [f.resolve() for f in sorted(rp.rglob("*.docx")) if not f.name.startswith("~$") and not f.name.startswith(".")]
    )
    if not all_files:
        raise ValueError(f"在参考路径中未找到任何 .docx 分part文档：{rp}")

    grouped: Dict[Tuple[str, str], List[Path]] = {}
    order: List[Tuple[str, str]] = []
    for f in all_files:
        gk = extract_fellowship_article_group_key(f)
        if gk not in grouped:
            grouped[gk] = []
            order.append(gk)
        grouped[gk].append(f)

    ref_groups: List[Dict[str, Any]] = []
    for gk in order:
        parts_sorted = natural_sort_docx_paths(grouped[gk])
        part_infos = [_extract_docx_match_units(pf) for pf in parts_sorted]
        cn_all: Set[str] = set()
        en_all: Set[str] = set()
        for pi in part_infos:
            cn_all |= pi["cn_grams"]
            en_all |= pi["en_grams"]
        label = parts_sorted[0].parent.name if parts_sorted[0].parent != rp else extract_fellowship_article_group_key(parts_sorted[0])[1]
        ref_groups.append({
            "group_key": gk,
            "label": label,
            "part_paths": parts_sorted,
            "part_infos": part_infos,
            "cn_grams": cn_all,
            "en_grams": en_all,
        })
    return ref_groups


def _unit_similarity(u_whole: Dict[str, Any], u_ref: Dict[str, Any]) -> float:
    best = 0.0
    wc, rc = u_whole["cn_norm"], u_ref["cn_norm"]
    if wc and rc:
        if wc == rc:
            return 1.0
        if len(rc) >= 10 and (rc in wc or wc in rc):
            best = max(best, 0.93)
        else:
            best = max(best, difflib.SequenceMatcher(None, wc[:260], rc[:260], autojunk=False).ratio())
    we, re_s = u_whole["en_norm"], u_ref["en_norm"]
    if we and re_s:
        if we == re_s:
            return 1.0
        if len(re_s) >= 20 and (re_s in we or we in re_s):
            best = max(best, 0.93)
        else:
            best = max(best, difflib.SequenceMatcher(None, we[:350], re_s[:350], autojunk=False).ratio())
    return best


def _find_part_start_index_in_whole(
    whole_units: List[Dict[str, Any]],
    ref_units: List[Dict[str, Any]],
    min_idx: int,
    max_idx: int,
    whole_header_norms: Set[str],
) -> int:
    """Locate the starting unit index in `whole_units[min_idx : max_idx]` corresponding to `ref_units`."""
    # Pick first 3 substantive non-repeated-header units from `ref_units`
    anchors: List[Dict[str, Any]] = []
    for ru in ref_units:
        if ru["is_empty"]:
            continue
        key_r = ru["cn_norm"] or ru["en_norm"]
        if not key_r:
            continue
        if ru["is_short_header"] and key_r in whole_header_norms:
            continue
        anchors.append(ru)
        if len(anchors) >= 3:
            break
    if not anchors:
        return min_idx

    first_anc = anchors[0]
    best_i = min_idx
    best_sc = -1.0
    for i in range(min_idx, max(min_idx + 1, max_idx)):
        wu = whole_units[i]
        if wu["is_empty"]:
            continue
        sc = _unit_similarity(wu, first_anc)
        if sc >= 0.45 and len(anchors) >= 2:
            # Bonus if subsequent non-empty whole unit also matches anchors[1]
            nxt_non_empty = next((whole_units[j] for j in range(i + 1, min(len(whole_units), i + 4)) if not whole_units[j]["is_empty"]), None)
            if nxt_non_empty is not None:
                sc += 0.25 * _unit_similarity(nxt_non_empty, anchors[1])
        if sc > best_sc:
            best_sc = sc
            best_i = i

    # Include immediately preceding section-heading row if `first_anc` matched body paragraph right below a new heading
    if best_i > min_idx and whole_units[best_i - 1]["is_empty"]:
        pass
    return best_i


def split_whole_articles_by_reference_parts(
    whole_inputs: Sequence[Union[str, Path]],
    reference_parts_dir: Union[str, Path],
    output_dir: Union[str, Path],
    date_yyyymmdd: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Standalone Batch Part Splitter (`整篇按旧分part参考稿批量拆分为分part稿`):
      - Auto-matches each whole-article `.docx` to its reference part group by content overlap + title similarity;
      - Aligns part start/end row boundaries monotonically across `Part 1 .. Part K` so 100% of rows are preserved;
      - Outputs 1 subfolder per article inside `output_dir`, containing `K` split part `.docx` files ready for proofreading.
    """
    def log(msg: str):
        if log_fn:
            log_fn(msg)

    def prog(pct: float, stage: str):
        if progress_fn:
            progress_fn(pct, stage)

    whole_files = _collect_whole_docx_list(whole_inputs)
    if not whole_files:
        raise ValueError("未找到任何待拆分的整篇 .docx 文档。")

    out_root = Path(output_dir).resolve()
    out_root.mkdir(parents=True, exist_ok=True)
    dt_str = re.sub(r"[^0-9]", "", date_yyyymmdd or "") or datetime.now().strftime("%Y%m%d")

    prog(5.0, "正在扫描并解析旧分part参考目录...")
    ref_groups = _collect_reference_part_groups(reference_parts_dir)
    log(f"📂 已加载待拆分整篇：{len(whole_files)} 篇 ｜ 参考分part组：{len(ref_groups)} 组")

    saved_files: List[str] = []
    article_folders: List[str] = []
    unmatched_articles: List[str] = []
    used_ref_idxs: Set[int] = set()

    for w_idx, wf in enumerate(whole_files):
        pct_b = 10.0 + (w_idx / max(1, len(whole_files))) * 85.0
        prog(pct_b, f"正在匹配并拆分 [{w_idx + 1}/{len(whole_files)}]：{wf.name}")
        w_info = _extract_docx_match_units(wf)
        w_units = w_info["units"]
        if not w_units:
            unmatched_articles.append(f"{wf.name}（文档无有效内容）")
            log(f"⚠️ 跳过空文档：{wf.name}")
            continue

        # Score against all reference groups
        best_g_idx = -1
        best_score = 0.0
        _, w_art_k = extract_fellowship_article_group_key(wf)
        for g_i, rg in enumerate(ref_groups):
            cn_ov = (
                len(w_info["cn_grams"] & rg["cn_grams"]) / max(1, min(len(w_info["cn_grams"]), len(rg["cn_grams"])))
                if (w_info["cn_grams"] and rg["cn_grams"])
                else 0.0
            )
            en_ov = (
                len(w_info["en_grams"] & rg["en_grams"]) / max(1, min(len(w_info["en_grams"]), len(rg["en_grams"])))
                if (w_info["en_grams"] and rg["en_grams"])
                else 0.0
            )
            content_sc = max(cn_ov, en_ov)
            title_sc = difflib.SequenceMatcher(None, w_art_k, rg["group_key"][1], autojunk=False).ratio()
            sc = content_sc * 0.80 + title_sc * 0.20
            if g_i in used_ref_idxs and len(whole_files) <= len(ref_groups):
                sc -= 0.05
            if sc > best_score:
                best_score = sc
                best_g_idx = g_i

        if best_g_idx < 0 or (best_score < 0.18 and not (len(whole_files) == 1 and len(ref_groups) == 1)):
            unmatched_articles.append(wf.name)
            log(f"⚠️ 未在参考目录中找到与《{wf.name}》匹配的分part参考稿（最高匹配度 {best_score:.2f}），已跳过。")
            continue

        used_ref_idxs.add(best_g_idx)
        rg = ref_groups[best_g_idx]
        part_infos = rg["part_infos"]
        k_parts = len(part_infos)
        log(f"\n✂️ [{w_idx + 1}/{len(whole_files)}] 拆分《{wf.name}》 ↔ 参考组「{rg['label']}」（共 {k_parts} 个 Part）")

        # Determine header norms from first 2 units of whole doc so repeated titles in Part 2..K don't false-match Row 0
        whole_hdr_norms = {
            (u["cn_norm"] or u["en_norm"])
            for u in w_units[:2]
            if not u["is_empty"] and (u["cn_norm"] or u["en_norm"])
        }

        total_u = len(w_units)
        split_starts = [0]
        cur_min = 1
        for p_k in range(1, k_parts):
            rem_parts = k_parts - p_k
            max_allowed = max(cur_min + 1, total_u - rem_parts + 1)
            s_idx = _find_part_start_index_in_whole(
                whole_units=w_units,
                ref_units=part_infos[p_k]["units"],
                min_idx=min(cur_min, total_u - 1),
                max_idx=min(total_u, max_allowed),
                whole_header_norms=whole_hdr_norms,
            )
            split_starts.append(s_idx)
            cur_min = min(total_u - 1, s_idx + 1)
        split_starts.append(total_u)

        # Clean base stem for article subfolder & part filenames
        clean_stem = re.sub(r"[\s_\-—–]*20\d{6}\s*$", "", wf.stem).strip()
        clean_stem = re.sub(r"[\s_\-—–]*三语稿\s*$", "", clean_stem).strip() or wf.stem
        art_sub_dir = out_root / sanitize_filename_part(clean_stem)
        art_sub_dir.mkdir(parents=True, exist_ok=True)
        article_folders.append(str(art_sub_dir))

        with zipfile.ZipFile(wf, "r") as zf_w:
            orig_root = _parse_safe_xml_bytes(_read_zip_member_bounded(zf_w, "word/document.xml"))
            orig_cmts = load_fellowship_comments_dict(zf_w)
        orig_tbl = orig_root.find(f"{W}body/{W}tbl")
        if apply_rtl_layout_to_col3(orig_tbl):
            bake_style_indent_and_alignment(orig_root, docx_xml_utils.load_docx_styles_xml(wf))
            restore_col3_indent_and_justification(orig_tbl)

        for p_idx in range(k_parts):
            u_s, u_e = split_starts[p_idx], split_starts[p_idx + 1]
            part_root = copy.deepcopy(orig_root)
            p_body = part_root.find(f"{W}body")
            p_tbl = p_body.find(f"{W}tbl") if p_body is not None else None

            if p_tbl is not None:
                all_trs = list(p_tbl.findall(f"{W}tr"))
                keep_indices = set(range(u_s, min(len(all_trs), u_e)))
                for r_i, tr_el in enumerate(all_trs):
                    if r_i not in keep_indices:
                        p_tbl.remove(tr_el)
                # Trim leading/trailing blank rows in split part (except keeping Row 1 blank spacer after Row 0 title in Part 1)
                rem_trs = list(p_tbl.findall(f"{W}tr"))
                while p_idx > 0 and len(rem_trs) > 1 and _is_all_empty_row(rem_trs[0]):
                    p_tbl.remove(rem_trs[0])
                    rem_trs.pop(0)
                while len(rem_trs) > 1 and _is_all_empty_row(rem_trs[-1]):
                    p_tbl.remove(rem_trs[-1])
                    rem_trs.pop()
            elif p_body is not None:
                non_bp_ps = [
                    p_el for p_el in p_body.findall(f"{W}p")
                    if not _is_boilerplate_header_paragraph(_get_p_text(p_el).strip())
                ]
                keep_ps = set(non_bp_ps[u_s:u_e])
                for p_el in list(p_body.findall(f"{W}p")):
                    if p_el not in keep_ps:
                        p_body.remove(p_el)

            # Filter comments_root to only comments referenced in `part_root`
            part_cmts_root = None
            if orig_cmts:
                referenced_cids = {
                    el.attrib.get(f"{W}id", "").strip()
                    for el in part_root.iter()
                    if _local_tag(el) in ("commentRangeStart", "commentRangeEnd", "commentReference")
                }
                referenced_cids.discard("")
                if referenced_cids:
                    part_cmts_root = docx_xml_utils.new_comments_root()
                    for cid in sorted(referenced_cids, key=lambda x: int(x) if x.isdigit() else 0):
                        if cid in orig_cmts:
                            part_cmts_root.append(copy.deepcopy(orig_cmts[cid]["xml_el"]))
                    if len(part_cmts_root.findall(f"{W}comment")) == 0:
                        part_cmts_root = None

            # Update top title paragraph if present
            top_p = next((ch for ch in (p_body or []) if _local_tag(ch) == "p" and _get_p_text(ch).strip()), None)
            if top_p is not None and p_tbl is not None:
                base_t, _ = parse_title_and_part(_get_p_text(top_p).strip(), wf.name)
                if base_t:
                    set_clean_top_title_paragraph(top_p, f"{base_t}-{p_idx + 1:02d}")

            part_fname = f"{sanitize_filename_part(clean_stem)}-{p_idx + 1:02d}-三语稿-{dt_str}.docx"
            part_dst = art_sub_dir / part_fname
            write_cleaned_docx(wf, part_dst, part_root, comments_root=part_cmts_root)
            saved_files.append(str(part_dst))
            log(f"   ✅ Part {p_idx + 1:02d}/{k_parts:02d}（行 {u_s + 1}..{u_e}）-> {part_dst.name}")

    prog(100.0, f"批量拆 part 完成！共拆分 {len(article_folders)} 篇（输出 {len(saved_files)} 份分part文档）")
    return {
        "saved_files": saved_files,
        "article_folders": article_folders,
        "unmatched_articles": unmatched_articles,
    }
