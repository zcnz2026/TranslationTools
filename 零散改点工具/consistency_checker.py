"""
Pure Python stdlib trilingual consistency & terminology QA checker
(单篇 & 跨篇术语 / 红蓝字 / 高频词 / 俗语库 / 圣经库 一致性巡检).

Features:
  1. Accepts 1 or multiple trilingual `.docx` files or folders (chapters/volumes).
  2. Extracts:
       (a) Colored red terms & blue short phrases from `.docx` XML runs (and pairs Col 2 / Col 3 colored anchors).
       (b) Statistical Chinese high-frequency terms (2-6 chars) across all paragraphs with boundary & substring filtering.
       (c) User-supplied custom terms.
  3. Aligns occurrences to English (Col 2) & target-language (Col 3) translations via explicit color pairing,
     sentence-level alignment, and cross-row co-occurrence lift scoring.
  4. Applies inflection/morphology tolerance (lowercase, strip articles/prepositions, stem & common-prefix ratio)
     to distinguish `合法词形变形` from genuine `译法不一致`, across both single-article and cross-article scopes.
  5. Optional AI-assisted clustering verification via `ai_client.ApiKeyPool`.
  6. Optional scanning against 《俗语库》 (`.xlsx`/`.docx`) and 《圣经库》 (`.xlsx`/`.docx`).
  7. Exports multi-sheet `一致性巡检报告.xlsx` (汇总概览 / 高频词与红蓝字不一致 / 跨篇术语分布 / 俗语与圣经库异常)
     and `一致性巡检报告.docx` summary report using pure stdlib OOXML.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from datetime import datetime
import difflib
import os
from pathlib import Path
import re
import sys
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union
import unicodedata
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts() -> None:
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
from ai_client import ApiKeyPool, call_gemini_json  # noqa: E402
from lang_registry import load_languages  # noqa: E402
from sheets_reader import read_xlsx_rows  # noqa: E402
from word_counter import detect_lang_from_text, parse_doc_filename  # noqa: E402

W_URI = docx_xml_utils.W_URI
W = docx_xml_utils.W
NS = docx_xml_utils.NS

_REPORT_PREFIX = "一致性巡检报告"
_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_WS_RE = re.compile(r"[\s\u3000\u200b\u200c\ufeff]+")
_CJK_CHUNK_RE = re.compile(r"[\u4e00-\u9fff]{2,}")
_CN_NORM_RE = re.compile(r"[\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]+")
_SENT_SPLIT_CN_RE = re.compile(r"(?<=[。？！!?；;\n])(?:[”’\"'」』）\)]*)")
_SENT_SPLIT_FOR_RE = re.compile(r"(?<=[.!?;\n])(?:[”’\"'»\)\]]*)\s+")
_TOKEN_RE = re.compile(
    r"[^\s\u3000.,;:!?¡¿()\[\]{}\"“”«»„‚‹›—–\-/\\|<>@#$%^&*+=~`。，、；：？！（）【】《》「」『』]+"
)
_CLASSIC_REF_RE = re.compile('(?:创世记|出埃及记|利未记|民数记|申命记|约书亚记|士师记|路得记|撒母耳记[上下]|列王纪[上下]|历代志[上下]|以斯拉记|尼希米记|以斯帖记|约伯记|诗篇|箴言|传道书|雅歌|以赛亚书|耶利米书|耶利米哀歌|以西结书|但以理书|何西阿书|约珥书|阿摩司书|俄巴底亚书|约拿书|弥迦书|那鸿书|哈巴谷书|西番雅书|哈该书|撒迦利亚书|玛拉基书|马太福音|马可福音|路加福音|约翰福音|使徒行传|罗马书|哥林多[前后]书|加拉太书|以弗所书|腓立比书|歌罗西书|帖撒罗尼迦[前后]书|提摩太[前后]书|提多书|腓利门书|希伯来书|雅各书|彼得[前后]书|约翰[一二三]书|犹大书|启示录|[\\u4e00-\\u9fff]{1,3})\\s*\\d+\\s*[:：]\\s*\\d+')

# Chinese boundary characters that rarely start/end a standalone domain term
_CN_EDGE_STOPS = frozenset(
    "的了着过吗呢吧啊呀哇嘛之于与和或及而但却是都在有不没这那哪谁什么怎样也都还只又很最更被把给让从向对跟"
)

_CN_GENERIC_STOP_TERMS = frozenset({
    "我们", "你们", "他们", "她们", "自己", "什么", "怎么", "这样", "那样", "所以",
    "因为", "如果", "虽然", "但是", "而且", "或者", "只要", "只有", "已经", "可以",
    "应该", "必须", "一切", "所有", "许多", "任何", "一个", "一种", "一样", "时候",
    "地方", "方面", "问题", "事情", "东西", "这里", "那里", "为什么", "怎么样",
    "是不是", "有没有", "并不是", "不只是", "这就是", "那就是", "之所以", "因此",
    "然而", "不过", "其实", "甚至", "尤其", "特别", "完全", "真正", "里面", "外面",
    "面前", "背后", "之中", "之间", "之上", "之下", "以后", "以前", "之后", "之前",
    "现在", "如今", "当时", "才能", "能够", "不会", "不能", "不是", "没有", "就是",
})

# Articles, prepositions, auxiliaries & pronouns stripped from edges & candidate selection
_FOREIGN_STOPS = frozenset({
    # English
    "a", "an", "the", "of", "to", "in", "on", "at", "by", "for", "with", "from",
    "into", "onto", "upon", "as", "or", "and", "is", "are", "was", "were", "be", "been", "being",
    "has", "have", "had", "do", "does", "did", "will", "would", "shall", "should",
    "can", "could", "may", "might", "must", "not", "no", "so", "too", "very", "also",
    "then", "now", "when", "where", "who", "what", "which", "if", "but", "yet", "just", "only",
    "all", "any", "some", "each", "every", "more", "most", "other", "such", "than",
    "i", "we", "you", "he", "she", "it", "they", "me", "us", "him", "her", "them",
    "his", "its", "their", "our", "your", "my", "this", "that", "these", "those",
    "said", "say", "says", "one", "ones", "man's", "people", "person",
    # Portuguese / Spanish / French / Italian / Romanian
    "o", "os", "as", "um", "uma", "uns", "umas", "de", "do", "da", "dos", "das",
    "em", "no", "na", "nos", "nas", "ao", "aos", "à", "às", "pelo", "pela", "pelos", "pelas",
    "por", "para", "com", "sem", "seu", "sua", "seus", "suas", "e", "ou", "é", "são", "foi", "foram",
    "ser", "estar", "está", "estão", "ter", "tem", "têm", "como", "que", "quem", "qual", "quais",
    "quando", "onde", "se", "não", "sim", "já", "mais", "muito", "também", "ainda", "só", "apenas",
    "todo", "toda", "todos", "todas", "dele", "dela", "deles", "delas", "nosso", "nossa", "nossos", "nossas",
    "eu", "tu", "ele", "ela", "nós", "vós", "eles", "elas", "isso", "isto", "aquilo",
    "esse", "essa", "este", "esta", "qualquer", "cada", "mesmo", "mesma",
    "el", "la", "los", "las", "un", "una", "unos", "unas", "del", "al", "en", "con", "su", "sus",
    "le", "les", "du", "des", "au", "aux", "dans", "pour", "par", "avec", "sur", "il", "elle",
    "lo", "gli", "della", "dello", "dei", "degli", "delle", "nel", "nella",
    # Croatian / Serbian / Slavic
    "u", "na", "za", "od", "do", "iz", "po", "sa", "s", "k", "ka", "pri", "pred",
    "nad", "pod", "uz", "bez", "kod", "i", "ili", "je", "su", "biti", "sam", "si", "smo", "ste",
    "bio", "bila", "bilo", "ima", "imaju", "kao", "što", "koji", "koja", "koje", "kad", "kada", "gdje",
    "ako", "ali", "ne", "već", "još", "samo", "sve", "svi", "svih", "svoj", "svoja", "svoje",
    "mi", "vi", "oni", "one", "ono", "taj", "ta", "to", "ovaj", "ova", "ovo", "tako", "vrlo",
    "njegov", "njegova", "njegovo", "njegovi", "njegove",
    # German / Dutch
    "der", "die", "das", "den", "dem", "des", "ein", "eine", "einen", "einem", "einer",
    "und", "oder", "von", "zu", "mit", "auf", "für", "het", "een", "van", "met",
})


@dataclass
class DocRowRecord:
    doc_name: str
    doc_path: str
    article_title: str
    table_no: int
    row_no: int
    cn_text: str
    en_text: str
    tgt_text: str
    cn_colored: List[Tuple[str, str]] = field(default_factory=list)   # [(color_kind, span_text)]
    en_colored: List[Tuple[str, str]] = field(default_factory=list)
    tgt_colored: List[Tuple[str, str]] = field(default_factory=list)


@dataclass
class IdiomEntry:
    cn: str
    en: str = ""
    target: str = ""
    deprecated: List[str] = field(default_factory=list)


@dataclass
class ClassicQuoteEntry:
    ref: str
    cn: str
    en: str = ""
    target: str = ""


def _local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def _classify_color_hex(color_val: str) -> str:
    """Classify a WordprocessingML hex color or highlight name into `'red'`, `'blue'`, or `''`."""
    c = (color_val or "").strip().lower().lstrip("#")
    if not c or c in ("auto", "000000", "black", "ffffff", "white", "none"):
        return ""
    if c in ("red", "darkred"):
        return "red"
    if c in ("blue", "darkblue", "cyan", "darkcyan"):
        return "blue"
    if len(c) == 6 and all(ch in "0123456789abcdef" for ch in c):
        r = int(c[0:2], 16)
        g = int(c[2:4], 16)
        b = int(c[4:6], 16)
        if r >= 160 and g <= 95 and b <= 95 and (r - max(g, b)) >= 65:
            return "red"
        if b >= 145 and r <= 95 and (b - r) >= 55 and b >= g:
            return "blue"
    return ""


def _run_color_kind(r_el: ET.Element) -> str:
    rpr = r_el.find("w:rPr", NS)
    if rpr is None:
        return ""
    c_el = rpr.find("w:color", NS)
    if c_el is not None:
        kind = _classify_color_hex(c_el.attrib.get(f"{W}val", ""))
        if kind:
            return kind
    hl_el = rpr.find("w:highlight", NS)
    if hl_el is not None:
        kind = _classify_color_hex(hl_el.attrib.get(f"{W}val", ""))
        if kind:
            return kind
    return ""


def _extract_cell_text_and_colored(tc: Optional[ET.Element]) -> Tuple[str, List[Tuple[str, str]]]:
    """
    Extract visible plain text (excluding `<w:del>`) and merged `(color_kind, span_text)`
    from a table cell `<w:tc>`.
    """
    if tc is None:
        return "", []
    para_texts: List[str] = []
    colored_spans: List[Tuple[str, str]] = []

    for p in tc.findall("w:p", NS):
        p_chars: List[str] = []
        p_kinds: List[str] = []

        def _walk(node: ET.Element, in_del: bool, cur_kind: str) -> None:
            loc = _local_name(node.tag)
            if loc == "del":
                return
            if loc == "r":
                rk = _run_color_kind(node) or cur_kind
                for sub in node:
                    sloc = _local_name(sub.tag)
                    if sloc == "t" and sub.text:
                        for ch in sub.text:
                            p_chars.append(ch)
                            p_kinds.append(rk)
                    elif sloc == "tab":
                        p_chars.append(" ")
                        p_kinds.append(rk)
                    elif sloc in ("br", "cr"):
                        p_chars.append("\n")
                        p_kinds.append("")
                return
            for ch in node:
                _walk(ch, in_del, cur_kind)

        _walk(p, False, "")
        p_str = "".join(p_chars)
        para_texts.append(p_str)

        # Merge contiguous colored runs inside this paragraph
        n = len(p_chars)
        i = 0
        while i < n:
            k = p_kinds[i]
            if k:
                j = i + 1
                while j < n:
                    if p_kinds[j] == k:
                        j += 1
                    elif j + 1 < n and p_kinds[j + 1] == k and p_chars[j] in (" ", "-", "'", "’"):
                        j += 1
                    else:
                        break
                seg = "".join(p_chars[i:j]).strip()
                if seg:
                    colored_spans.append((k, seg))
                i = j
            else:
                i += 1

    full_text = "\n".join(para_texts).strip()
    return full_text, colored_spans


def _is_pure_header_row(cn: str, en: str, tgt: str) -> bool:
    c_low = _WS_RE.sub("", cn).lower()
    e_low = _WS_RE.sub("", en).lower()
    if c_low in ("中文", "中文原文", "原文", "cn") and e_low in ("英文", "english", "en"):
        return True
    return False


def _resolve_docx_files(input_paths: Union[str, Path, Sequence[Union[str, Path]]]) -> List[Path]:
    items = [input_paths] if isinstance(input_paths, (str, Path)) else list(input_paths or [])
    out: List[Path] = []
    seen: Set[str] = set()
    for it in items:
        s = str(it or "").strip()
        if not s:
            continue
        p = Path(s).resolve()
        cands = sorted(p.rglob("*.docx")) if p.is_dir() else ([p] if p.is_file() else [])
        for cp in cands:
            if cp.name.startswith("~$") or cp.name.startswith(".") or cp.name.startswith(_REPORT_PREFIX):
                continue
            key = os.path.normcase(str(cp))
            if key not in seen:
                seen.add(key)
                out.append(cp)
    return out


def _parse_trilingual_docx(docx_path: Path) -> List[DocRowRecord]:
    root, _, _ = docx_xml_utils.load_docx_xml(docx_path)
    body = root.find("w:body", NS)
    if body is None:
        return []

    records: List[DocRowRecord] = []
    cur_title = docx_path.stem
    tbl_no = 0

    for ch in list(body):
        loc = _local_name(ch.tag)
        if loc == "p":
            txt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if txt and len(txt) <= 140 and "highlighted parts" not in txt.lower():
                cur_title = txt
        elif loc == "tbl":
            tbl_no += 1
            for r_idx, tr in enumerate(ch.findall("w:tr", NS), start=1):
                tcs = tr.findall("w:tc", NS)
                if len(tcs) < 2:
                    continue
                cn_txt, cn_col = _extract_cell_text_and_colored(tcs[0])
                en_txt, en_col = _extract_cell_text_and_colored(tcs[1])
                tgt_txt, tgt_col = (
                    _extract_cell_text_and_colored(tcs[2]) if len(tcs) >= 3 else ("", [])
                )
                if tgt_txt.strip() == docx_xml_utils.SKIPPED_ROW_MARKER:
                    continue
                if not cn_txt.strip() and not en_txt.strip() and not tgt_txt.strip():
                    continue
                if _is_pure_header_row(cn_txt, en_txt, tgt_txt):
                    continue
                if r_idx == 1 and len(_CN_NORM_RE.findall(cn_txt)) <= 1 and len(cn_txt) <= 40:
                    cur_title = cn_txt.strip() or cur_title
                records.append(
                    DocRowRecord(
                        doc_name=docx_path.name,
                        doc_path=str(docx_path),
                        article_title=cur_title,
                        table_no=tbl_no,
                        row_no=r_idx,
                        cn_text=cn_txt,
                        en_text=en_txt,
                        tgt_text=tgt_txt,
                        cn_colored=cn_col,
                        en_colored=en_col,
                        tgt_colored=tgt_col,
                    )
                )

    return records


# ---------------------------------------------------------------------------
# Morphological Normalization, Stemming & Clustering
# ---------------------------------------------------------------------------

def _tokenize_foreign(text: str) -> List[str]:
    if not text:
        return []
    norm = unicodedata.normalize("NFC", text).lower()
    raw_tokens = _TOKEN_RE.findall(norm)
    # Fallback for unspaced scripts (Myanmar, Khmer, Thai, Lao, CJK)
    if raw_tokens and sum(len(t) for t in raw_tokens) / max(1, len(raw_tokens)) > 24:
        chunks: List[str] = []
        for tok in raw_tokens:
            if len(tok) > 20:
                for idx in range(0, len(tok), 4):
                    chunks.append(tok[idx : idx + 6])
            else:
                chunks.append(tok)
        return chunks
    return [t.strip("'’-") for t in raw_tokens if t.strip("'’-")]


def _strip_outer_stops(tokens: Sequence[str]) -> List[str]:
    s = 0
    e = len(tokens)
    while s < e and tokens[s] in _FOREIGN_STOPS:
        s += 1
    while e > s and tokens[e - 1] in _FOREIGN_STOPS:
        e -= 1
    return list(tokens[s:e])


def _stem_token(tok: str) -> str:
    """Lightweight multilingual inflection stemmer (EN + Romance + Slavic)."""
    w = unicodedata.normalize("NFC", tok).lower().strip("'’-")
    if len(w) <= 3:
        return w
    # Possessive
    if w.endswith("'s") or w.endswith("’s"):
        w = w[:-2]
    # English & Romance suffixes (order: longest first)
    for sfx, rep in (
        ("mente", ""),
        ("ations", "at"),
        ("ation", "at"),
        ("ções", "ca"),
        ("ção", "ca"),
        ("ões", "ao"),
        ("ães", "ao"),
        ("eis", "el"),
        ("ies", "y"),
        ("ing", ""),
        ("ima", ""),
        ("ama", ""),
        ("nog", ""),
        ("noj", ""),
        ("nju", ""),
        ("nje", ""),
        ("jih", ""),
        ("es", ""),
        ("ed", ""),
        ("ly", ""),
        ("os", ""),
        ("as", ""),
        ("ih", ""),
        ("om", ""),
        ("em", ""),
        ("s", ""),
        ("a", ""),
        ("e", ""),
        ("o", ""),
        ("i", ""),
        ("u", ""),
    ):
        if w.endswith(sfx) and len(w) - len(sfx) >= 3:
            return w[: -len(sfx)] + rep
    return w


def _common_prefix_ratio(a: str, b: str) -> float:
    if not a or not b:
        return 0.0
    lim = min(len(a), len(b))
    lcp = 0
    while lcp < lim and a[lcp] == b[lcp]:
        lcp += 1
    return lcp / max(len(a), len(b))


def _content_tokens(phrase: str) -> List[str]:
    toks = _tokenize_foreign(phrase)
    stripped = _strip_outer_stops(toks)
    content = [t for t in stripped if t not in _FOREIGN_STOPS]
    return content or stripped or toks


def _variants_morph_equivalent(var_a: str, var_b: str) -> bool:
    """
    Determine whether two foreign translation strings belong to the SAME root cluster
    (`合法词形变形`: singular/plural, article/preposition differences, conjugation/case endings)
    vs genuinely different lexical roots (`译法不一致`).
    """
    if not var_a or not var_b:
        return False
    na = " ".join(_content_tokens(var_a))
    nb = " ".join(_content_tokens(var_b))
    if na == nb:
        return True

    ca = _content_tokens(var_a)
    cb = _content_tokens(var_b)
    if not ca or not cb:
        return na == nb

    # If token counts differ by > 1, treat as distinct phrases unless very high string similarity
    if len(ca) != len(cb):
        if abs(len(ca) - len(cb)) == 1:
            sa = [_stem_token(t) for t in ca]
            sb = [_stem_token(t) for t in cb]
            shorter, longer = (sa, sb) if len(sa) < len(sb) else (sb, sa)
            if all(any(_common_prefix_ratio(x, y) >= 0.72 or x == y for y in longer) for x in shorter):
                return difflib.SequenceMatcher(None, na, nb).ratio() >= 0.78
        return False

    for ta, tb in zip(ca, cb):
        if ta == tb:
            continue
        sa, sb = _stem_token(ta), _stem_token(tb)
        if sa == sb:
            continue
        if min(len(ta), len(tb)) >= 3 and _common_prefix_ratio(ta, tb) >= 0.65:
            continue
        if min(len(ta), len(tb)) >= 4 and difflib.SequenceMatcher(None, ta, tb).ratio() >= 0.78:
            continue
        return False

    return True


def _morph_cluster_key(phrase: str) -> str:
    toks = _content_tokens(phrase)
    return " ".join(_stem_token(t) for t in toks)


def _cluster_surface_variants(variants_counter: Counter) -> List[List[Tuple[str, int]]]:
    """
    Cluster surface translation variants into morphological equivalence groups
    sorted by total cluster frequency descending.
    """
    items = variants_counter.most_common()
    n = len(items)
    if n == 0:
        return []
    parent = list(range(n))

    def _find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def _union(a: int, b: int) -> None:
        ra, rb = _find(a), _find(b)
        if ra != rb:
            parent[rb] = ra

    for i in range(n):
        for j in range(i + 1, n):
            if _variants_morph_equivalent(items[i][0], items[j][0]):
                _union(i, j)

    groups: Dict[int, List[Tuple[str, int]]] = defaultdict(list)
    for idx, pair in enumerate(items):
        groups[_find(idx)].append(pair)

    ordered = sorted(
        groups.values(),
        key=lambda grp: sum(cnt for _, cnt in grp),
        reverse=True,
    )
    return ordered


# ---------------------------------------------------------------------------
# Chinese Term Extraction (Red/Blue Colored + Statistical 2-6 chars + Custom)
# ---------------------------------------------------------------------------

def _parse_custom_terms(custom_terms: Union[str, Path, Sequence[str], None]) -> List[str]:
    if not custom_terms:
        return []
    raw_lines: List[str] = []
    if isinstance(custom_terms, Path) or (
        isinstance(custom_terms, str)
        and "\n" not in custom_terms
        and len(custom_terms) < 260
        and Path(custom_terms).is_file()
    ):
        p = Path(custom_terms)
        suf = p.suffix.lower()
        if suf in (".xlsx", ".csv"):
            _, rows = read_xlsx_rows(p)
            for row in rows:
                if row and row[0].strip():
                    raw_lines.append(row[0].strip())
        elif suf == ".docx":
            root, _, _ = docx_xml_utils.load_docx_xml(p)
            for p_el in root.findall(".//w:p", NS):
                txt = "".join(t.text or "" for t in p_el.findall(".//w:t", NS)).strip()
                if txt:
                    raw_lines.append(txt)
        else:
            raw_lines.extend(p.read_text(encoding="utf-8-sig", errors="replace").splitlines())
    elif isinstance(custom_terms, str):
        raw_lines.extend(re.split(r"[\n,;，；]+", custom_terms))
    else:
        for item in custom_terms:
            s = str(item or "").strip()
            if s:
                raw_lines.append(s)

    seen: Set[str] = set()
    out: List[str] = []
    for ln in raw_lines:
        t = _WS_RE.sub("", ln).strip()
        if len(t) >= 2 and t not in seen:
            seen.add(t)
            out.append(t)
    return out


def _extract_statistical_cn_terms(
    records: Sequence[DocRowRecord],
    min_freq: int = 3,
    max_terms: int = 200,
) -> List[str]:
    """Extract statistical Chinese high-frequency terms (2-6 chars) across `records`."""
    c1: Counter = Counter()
    gram_counts: Counter = Counter()
    left_chars: Dict[str, Set[str]] = defaultdict(set)
    right_chars: Dict[str, Set[str]] = defaultdict(set)
    total_chars = 0

    for rec in records:
        for chunk in _CJK_CHUNK_RE.findall(rec.cn_text):
            L = len(chunk)
            total_chars += L
            for ch in chunk:
                c1[ch] += 1
            for n in range(2, min(7, L + 1)):
                for i in range(0, L - n + 1):
                    g = chunk[i : i + n]
                    gram_counts[g] += 1
                    if len(left_chars[g]) < 12:
                        left_chars[g].add(chunk[i - 1] if i > 0 else "^")
                    if len(right_chars[g]) < 12:
                        right_chars[g].add(chunk[i + n] if i + n < L else "$")

    if total_chars == 0:
        return []

    eff_min = max(2, int(min_freq or 3))
    cands: List[Tuple[str, int, float]] = []
    for g, cnt in gram_counts.items():
        if cnt < eff_min:
            continue
        if g in _CN_GENERIC_STOP_TERMS:
            continue
        if any(pron in g for pron in ("我们", "你们", "他们", "她们", "自己", "什么", "怎么", "这样", "那样")):
            continue
        if g[0] in _CN_EDGE_STOPS or g[-1] in _CN_EDGE_STOPS:
            continue
        # Reject single repeated characters like 好好好
        if len(set(g)) == 1:
            continue
        l_div = len(left_chars[g])
        r_div = len(right_chars[g])
        if l_div < 2 and r_div < 2 and cnt < eff_min + 2:
            continue
        if len(g) == 2:
            denom = max(1, c1[g[0]] * c1[g[1]])
            pmi_like = (cnt * total_chars) / denom
            if pmi_like < 1.2 and cnt < eff_min + 2:
                continue
        score = cnt * (1.0 + 0.18 * (len(g) - 2)) * (1.0 + 0.1 * min(l_div, r_div))
        cands.append((g, cnt, score))

    # Suppress shorter substrings absorbed almost entirely by longer candidates
    accepted: List[Tuple[str, int, float]] = []
    by_len_desc = sorted(cands, key=lambda x: (len(x[0]), x[1]), reverse=True)
    for g, cnt, score in by_len_desc:
        absorbed = False
        for ag, acnt, _ in accepted:
            if len(ag) > len(g) and g in ag and cnt <= acnt * 1.15:
                absorbed = True
                break
        if not absorbed:
            accepted.append((g, cnt, score))

    accepted.sort(key=lambda x: x[2], reverse=True)
    return [g for g, _, _ in accepted[:max_terms]]


# ---------------------------------------------------------------------------
# Cross-Column Alignment (Chinese Term -> EN & Target Phrases per Row)
# ---------------------------------------------------------------------------

def _narrow_sentence_context(rec: DocRowRecord, cn_term: str) -> Tuple[str, str]:
    """Pick sentence-aligned `(en_context, tgt_context)` when sentence counts align."""
    cn_sents = [s for s in _SENT_SPLIT_CN_RE.split(rec.cn_text.strip()) if s.strip()]
    if len(cn_sents) <= 1:
        return rec.en_text, rec.tgt_text

    hit_idxs = [i for i, cs in enumerate(cn_sents) if cn_term in _WS_RE.sub("", cs)]
    if not hit_idxs:
        return rec.en_text, rec.tgt_text

    en_sents = [s for s in _SENT_SPLIT_FOR_RE.split(rec.en_text.strip()) if s.strip()]
    tgt_sents = [s for s in _SENT_SPLIT_FOR_RE.split(rec.tgt_text.strip()) if s.strip()]

    en_ctx = (
        " ".join(en_sents[i] for i in hit_idxs if i < len(en_sents))
        if len(en_sents) == len(cn_sents)
        else rec.en_text
    )
    tgt_ctx = (
        " ".join(tgt_sents[i] for i in hit_idxs if i < len(tgt_sents))
        if len(tgt_sents) == len(cn_sents)
        else rec.tgt_text
    )
    return en_ctx or rec.en_text, tgt_ctx or rec.tgt_text


def _extract_candidate_ngrams(text: str, max_n: int = 4) -> List[Tuple[str, str]]:
    """
    Return `[(surface_phrase, morph_cluster_key), ...]` for 1..max_n word n-grams in `text`
    (with outer stopwords stripped and pure stopword grams excluded).
    """
    toks = _tokenize_foreign(text)
    if not toks:
        return []
    seen_surface: Set[str] = set()
    out: List[Tuple[str, str]] = []
    n_toks = len(toks)
    for i in range(n_toks):
        for span_len in range(1, min(max_n, n_toks - i) + 1):
            sub = _strip_outer_stops(toks[i : i + span_len])
            if not sub or all(t in _FOREIGN_STOPS or len(t) <= 1 for t in sub):
                continue
            surf = " ".join(sub)
            if surf in seen_surface:
                continue
            seen_surface.add(surf)
            mkey = _morph_cluster_key(surf)
            if mkey:
                out.append((surf, mkey))
    return out


def _build_corpus_cluster_bg(contexts: Sequence[str]) -> Counter:
    bg: Counter = Counter()
    for txt in contexts:
        keys_in_row = {mkey for _, mkey in _extract_candidate_ngrams(txt, max_n=4)}
        for mk in keys_in_row:
            bg[mk] += 1
    return bg


def _align_term_across_rows(
    term: str,
    source_kind: str,
    occ_indices: Sequence[int],
    records: Sequence[DocRowRecord],
    en_bg: Counter,
    tgt_bg: Counter,
    use_tgt: bool,
) -> Dict[str, Any]:
    """
    Align `term` across `occ_indices` to EN and Target translations, then cluster variants
    under morphological tolerance.
    """
    total_occ = len(occ_indices)
    doc_names = [records[i].doc_name for i in occ_indices]
    unique_docs = list(dict.fromkeys(doc_names))

    def _align_side(side: str, bg_counter: Counter) -> Tuple[Dict[int, str], Counter, List[List[Tuple[str, int]]]]:
        row_to_surface: Dict[int, str] = {}
        row_cands: Dict[int, List[Tuple[str, str]]] = {}
        cluster_occ_rows: Dict[str, Set[int]] = defaultdict(set)
        cluster_surf_counts: Dict[str, Counter] = defaultdict(Counter)

        for r_idx in occ_indices:
            rec = records[r_idx]
            # 1. Explicit color anchor if term is colored in Col 1 and corresponding color exists in EN/TGT
            if source_kind in ("红字词条", "蓝字短语"):
                want_col = "red" if source_kind == "红字词条" else "blue"
                col_list = rec.en_colored if side == "en" else rec.tgt_colored
                matched_colored = [sp for ck, sp in col_list if ck == want_col]
                if not matched_colored and len(col_list) == 1:
                    matched_colored = [col_list[0][1]]
                if matched_colored:
                    chosen = matched_colored[0].strip()
                    if chosen:
                        row_to_surface[r_idx] = chosen
                        continue

            en_ctx, tgt_ctx = _narrow_sentence_context(rec, term)
            ctx_txt = en_ctx if side == "en" else tgt_ctx
            cands = _extract_candidate_ngrams(ctx_txt, max_n=4)
            row_cands[r_idx] = cands
            seen_mk: Set[str] = set()
            for surf, mk in cands:
                cluster_surf_counts[mk][surf] += 1
                if mk not in seen_mk:
                    seen_mk.add(mk)
                    cluster_occ_rows[mk].add(r_idx)

        uncovered = [i for i in occ_indices if i not in row_to_surface]
        if uncovered and len(occ_indices) >= 2:
            # Greedy set-cover by specificity lift so minority inconsistent translations are also captured!
            remaining = set(uncovered)
            cand_scores: List[Tuple[float, str]] = []
            for mk, hit_set in cluster_occ_rows.items():
                hits_uncov = len(hit_set & remaining)
                if hits_uncov == 0:
                    continue
                bg_df = max(hits_uncov, bg_counter.get(mk, hits_uncov))
                # Specificity lift * coverage * slight phrase-length bonus (2-3 word terms preferred over 1-word pieces)
                tok_cnt = len(mk.split())
                len_bonus = 1.18 if 2 <= tok_cnt <= 3 else (1.0 if tok_cnt == 1 else 0.92)
                lift = (hits_uncov / bg_df) ** 0.7
                sc = hits_uncov * lift * len_bonus
                cand_scores.append((sc, mk))
            cand_scores.sort(reverse=True)

            # Pick top-1 dominant cluster, then only pick competing clusters with genuine signal
            dominant_surf = ""
            for _, mk in cand_scores:
                if not remaining:
                    break
                hit_rem = cluster_occ_rows[mk] & remaining
                if not hit_rem:
                    continue
                bg_df = max(1, bg_counter.get(mk, 1))
                if not dominant_surf:
                    # Top-1 dominant translation anchor
                    if len(hit_rem) / bg_df < 0.08 and len(hit_rem) < 2:
                        continue
                    matching0 = [s for r_i in hit_rem for s, m in row_cands.get(r_i, []) if m == mk]
                    dominant_surf = matching0[0] if matching0 else ""
                else:
                    # Secondary competing cluster: require >=2 hits OR shared root stem with dominant OR high specificity in small set
                    dom_stems = {_stem_token(t) for t in _content_tokens(dominant_surf)}
                    cand_stems = {_stem_token(t) for t in mk.split()}
                    shares_root = bool(dom_stems & cand_stems) or any(
                        _common_prefix_ratio(a, b) >= 0.65 for a in dom_stems for b in cand_stems if min(len(a), len(b)) >= 4
                    )
                    if len(hit_rem) == 1:
                        if not shares_root and not (len(occ_indices) <= 4 and bg_df <= 2):
                            continue
                    elif len(hit_rem) / bg_df < 0.15 and not shares_root:
                        continue

                for r_i in hit_rem:
                    matching_surfs = [s for s, m in row_cands.get(r_i, []) if m == mk]
                    if matching_surfs:
                        row_to_surface[r_i] = matching_surfs[0]
                remaining -= hit_rem

        elif uncovered and len(occ_indices) == 1:
            r_idx = uncovered[0]
            en_ctx, tgt_ctx = _narrow_sentence_context(records[r_idx], term)
            ctx_txt = en_ctx if side == "en" else tgt_ctx
            if ctx_txt.strip():
                row_to_surface[r_idx] = ctx_txt.strip()[:90]

        surf_counter: Counter = Counter()
        for r_idx in occ_indices:
            sv = row_to_surface.get(r_idx, "")
            if sv:
                surf_counter[sv] += 1

        clusters = _cluster_surface_variants(surf_counter)
        return row_to_surface, surf_counter, clusters

    en_map, en_cnt, en_clusters = _align_side("en", en_bg)
    if use_tgt:
        tgt_map, tgt_cnt, tgt_clusters = _align_side("tgt", tgt_bg)
    else:
        tgt_map, tgt_cnt, tgt_clusters = {}, Counter(), []

    def _side_status(clusters: List[List[Tuple[str, int]]]) -> str:
        if total_occ <= 1:
            return "单次出现"
        if not clusters:
            return "未对齐"
        if len(clusters) == 1:
            return "合法词形变形" if len(clusters[0]) > 1 else "一致"
        return "译法不一致"

    en_status = _side_status(en_clusters)
    tgt_status = _side_status(tgt_clusters) if use_tgt else "无第3列"

    if "译法不一致" in (tgt_status, en_status):
        overall_status = "译法不一致"
    elif "合法词形变形" in (tgt_status, en_status):
        overall_status = "合法词形变形"
    elif total_occ <= 1:
        overall_status = "单次出现"
    else:
        overall_status = "一致"

    # Per-article distribution
    per_doc_rows: Dict[str, List[int]] = defaultdict(list)
    for r_idx in occ_indices:
        per_doc_rows[records[r_idx].doc_name].append(r_idx)

    return {
        "term": term,
        "source_kind": source_kind,
        "total_occ": total_occ,
        "doc_count": len(unique_docs),
        "overall_status": overall_status,
        "en_status": en_status,
        "tgt_status": tgt_status,
        "en_clusters": en_clusters,
        "tgt_clusters": tgt_clusters,
        "en_map": en_map,
        "tgt_map": tgt_map,
        "per_doc_rows": per_doc_rows,
        "occ_indices": list(occ_indices),
    }


def _format_clusters_summary(clusters: List[List[Tuple[str, int]]], max_items: int = 6) -> str:
    if not clusters:
        return "—"
    parts: List[str] = []
    for c_idx, grp in enumerate(clusters[:max_items], start=1):
        grp_str = " / ".join(f"{s}({n})" for s, n in grp[:4])
        if len(clusters) > 1:
            parts.append(f"[组{c_idx}] {grp_str}")
        else:
            parts.append(grp_str)
    if len(clusters) > max_items:
        parts.append(f"...共{len(clusters)}组")
    return " | ".join(parts)


# ---------------------------------------------------------------------------
# Optional AI-Assisted Clustering Verification
# ---------------------------------------------------------------------------

def _ai_verify_inconsistent_terms(
    term_items: List[Dict[str, Any]],
    records: Sequence[DocRowRecord],
    api_key: Union[str, List[str], ApiKeyPool],
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    log_fn: Optional[Callable[[str], None]] = None,
) -> None:
    """Ask Gemini to verify ambiguous/inconsistent term clusters and refine status/notes in place."""
    if not term_items:
        return
    targets = [it for it in term_items if it["overall_status"] == "译法不一致"][:20]
    if not targets:
        return

    payload_items = []
    for it in targets:
        samples = []
        for r_idx in it["occ_indices"][:5]:
            rec = records[r_idx]
            samples.append({
                "doc": rec.doc_name,
                "cn": rec.cn_text[:160],
                "en": rec.en_text[:180],
                "tgt": rec.tgt_text[:180],
            })
        payload_items.append({
            "term": it["term"],
            "en_variants": _format_clusters_summary(it["en_clusters"]),
            "tgt_variants": _format_clusters_summary(it["tgt_clusters"]),
            "samples": samples,
        })

    sys_inst = (
        "你是资深多语种宗教/文学本地化审校专家。请核对以下中文术语在不同段落中的英文与目标语译法，"
        "判断它们是真正的【译法不一致】（需要统一术语），还是【合法词形变形】（单复数/冠词/格变化/时态）。"
        "请严格返回 JSON 数组。"
    )
    user_prompt = (
        "请逐条核对以下术语变体并输出 JSON：\n"
        '{"items": [{"term": "...", "verdict": "译法不一致|合法词形变形|一致", "recommended_en": "...", "recommended_tgt": "...", "note": "..."}]}\n\n'
        f"待核对列表：\n{payload_items}"
    )
    schema = {
        "type": "OBJECT",
        "properties": {
            "items": {
                "type": "ARRAY",
                "items": {
                    "type": "OBJECT",
                    "properties": {
                        "term": {"type": "STRING"},
                        "verdict": {"type": "STRING"},
                        "recommended_en": {"type": "STRING"},
                        "recommended_tgt": {"type": "STRING"},
                        "note": {"type": "STRING"},
                    },
                    "required": ["term", "verdict"],
                },
            }
        },
        "required": ["items"],
    }
    try:
        res = call_gemini_json(
            api_key=api_key,
            model=model,
            system_instruction=sys_inst,
            user_prompt=user_prompt,
            json_schema=schema,
            api_mode=api_mode,
            log_fn=log_fn,
        )
        by_term = {str(x.get("term", "")): x for x in (res.get("items") or []) if isinstance(x, dict)}
        for it in targets:
            ai_rec = by_term.get(it["term"])
            if not ai_rec:
                continue
            verdict = str(ai_rec.get("verdict", "")).strip()
            if verdict in ("译法不一致", "合法词形变形", "一致"):
                it["overall_status"] = verdict
            note = str(ai_rec.get("note", "")).strip()
            rec_en = str(ai_rec.get("recommended_en", "")).strip()
            rec_tgt = str(ai_rec.get("recommended_tgt", "")).strip()
            extra_parts = [p for p in (f"建议EN:{rec_en}" if rec_en else "", f"建议外文:{rec_tgt}" if rec_tgt else "", note) if p]
            if extra_parts:
                it["ai_note"] = "；".join(extra_parts)
    except Exception as ex:
        if log_fn:
            log_fn(f"⚠️ AI 辅助聚类核验跳过（已保留规则聚类结果）：{ex}")


# ---------------------------------------------------------------------------
# 《俗语库》 & 《圣经库》 Loaders and Scanners
# ---------------------------------------------------------------------------

def _detect_header_col(row: Sequence[str], hints: Sequence[str]) -> Optional[int]:
    for idx, cell in enumerate(row):
        norm = _WS_RE.sub("", str(cell or "")).lower()
        for h in hints:
            if h.lower() in norm:
                return idx
    return None


def load_idiom_library(path: Union[str, Path]) -> List[IdiomEntry]:
    p = Path(path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到《俗语库》文件：{p}")
    entries: List[IdiomEntry] = []

    if p.suffix.lower() in (".xlsx", ".csv"):
        _, rows = read_xlsx_rows(p, preferred_hints=("俗语", "定稿", "Sheet1"))
        if not rows:
            return []
        hdr = rows[0]
        cn_i = _detect_header_col(hdr, ("中文", "俗语", "成语", "词条", "原文", "cn"))
        en_i = _detect_header_col(hdr, ("英文", "english", "en"))
        tgt_i = _detect_header_col(hdr, ("外文", "目标语", "译文", "定稿", "target"))
        dep_i = _detect_header_col(hdr, ("旧译", "禁用", "错误", "deprecated", "old"))
        start_r = 1 if (cn_i is not None or en_i is not None or tgt_i is not None) else 0
        if cn_i is None:
            cn_i = 0
        if en_i is None and len(hdr) >= 2:
            en_i = 1
        if tgt_i is None and len(hdr) >= 3:
            tgt_i = 2
        elif tgt_i is None and en_i == 1 and len(hdr) == 2:
            tgt_i = 1
            en_i = None

        for r in rows[start_r:]:
            cn_val = str(r[cn_i]).strip() if cn_i < len(r) else ""
            if not cn_val:
                continue
            en_val = str(r[en_i]).strip() if (en_i is not None and en_i < len(r)) else ""
            tgt_val = str(r[tgt_i]).strip() if (tgt_i is not None and tgt_i < len(r)) else ""
            dep_raw = str(r[dep_i]).strip() if (dep_i is not None and dep_i < len(r)) else ""
            deps = [d.strip() for d in re.split(r"[/|;；,，\n]+", dep_raw) if d.strip()]
            entries.append(IdiomEntry(cn=cn_val, en=en_val, target=tgt_val, deprecated=deps))
    elif p.suffix.lower() == ".docx":
        root, _, _ = docx_xml_utils.load_docx_xml(p)
        for tr in root.findall(".//w:tr", NS):
            tcs = tr.findall("w:tc", NS)
            if len(tcs) < 2:
                continue
            vals = [docx_xml_utils.get_cell_plain_text(c).strip() for c in tcs]
            if _is_pure_header_row(vals[0], vals[1], vals[2] if len(vals) >= 3 else ""):
                continue
            if not vals[0]:
                continue
            if len(vals) >= 3:
                entries.append(IdiomEntry(cn=vals[0], en=vals[1], target=vals[2]))
            else:
                entries.append(IdiomEntry(cn=vals[0], en="", target=vals[1]))
    else:
        raise ValueError(f"《俗语库》仅支持 .xlsx / .csv / .docx 格式：{p.name}")

    return entries


def load_classic_quote_library(path: Union[str, Path]) -> List[ClassicQuoteEntry]:
    p = Path(path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到《圣经库》文件：{p}")
    entries: List[ClassicQuoteEntry] = []

    if p.suffix.lower() in (".xlsx", ".csv"):
        _, rows = read_xlsx_rows(p, preferred_hints=tuple(['圣经', '经文', 'Bible', '经典', '引文', 'Sheet1']))
        if not rows:
            return []
        hdr = rows[0]
        ref_i = _detect_header_col(hdr, ("出处", "章节", "节", "ref", "verse"))
        cn_i = _detect_header_col(hdr, tuple(['中文', '和合本', '经文', '原文', 'cn']))
        en_i = _detect_header_col(hdr, ("英文", "english", "en"))
        tgt_i = _detect_header_col(hdr, ("外文", "目标语", "译文", "定稿", "target"))
        has_hdr = any(x is not None for x in (ref_i, cn_i, en_i, tgt_i))
        start_r = 1 if has_hdr else 0
        if cn_i is None:
            cn_i = 1 if (ref_i == 0 or len(hdr) >= 4) else 0
        if en_i is None:
            en_i = cn_i + 1
        if tgt_i is None:
            tgt_i = en_i + 1

        for r in rows[start_r:]:
            cn_val = str(r[cn_i]).strip() if cn_i < len(r) else ""
            if not cn_val:
                continue
            ref_val = str(r[ref_i]).strip() if (ref_i is not None and ref_i < len(r)) else ""
            en_val = str(r[en_i]).strip() if en_i < len(r) else ""
            tgt_val = str(r[tgt_i]).strip() if tgt_i < len(r) else ""
            entries.append(ClassicQuoteEntry(ref=ref_val, cn=cn_val, en=en_val, target=tgt_val))
    elif p.suffix.lower() == ".docx":
        root, _, _ = docx_xml_utils.load_docx_xml(p)
        for tr in root.findall(".//w:tr", NS):
            tcs = tr.findall("w:tc", NS)
            if len(tcs) < 2:
                continue
            vals = [docx_xml_utils.get_cell_plain_text(c).strip() for c in tcs]
            if _is_pure_header_row(vals[0], vals[1], vals[2] if len(vals) >= 3 else ""):
                continue
            if len(vals) >= 4:
                entries.append(ClassicQuoteEntry(ref=vals[0], cn=vals[1], en=vals[2], target=vals[3]))
            elif len(vals) == 3:
                entries.append(ClassicQuoteEntry(ref="", cn=vals[0], en=vals[1], target=vals[2]))
            else:
                entries.append(ClassicQuoteEntry(ref="", cn=vals[0], en="", target=vals[1]))
    else:
        raise ValueError(f"《圣经库》仅支持 .xlsx / .csv / .docx 格式：{p.name}")

    return entries


def _fuzzy_phrase_in_text(phrase: str, text: str) -> float:
    """Return best morphological / token-overlap score (0..1) of `phrase` inside `text`."""
    p_toks = _content_tokens(phrase)
    t_toks = _tokenize_foreign(text)
    if not p_toks or not t_toks:
        return 0.0
    p_stems = [_stem_token(x) for x in p_toks]
    t_stems = [_stem_token(x) for x in t_toks]
    t_stem_set = set(t_stems)
    hit = sum(1 for ps in p_stems if ps in t_stem_set or any(_common_prefix_ratio(ps, ts) >= 0.72 for ts in t_stem_set))
    return hit / len(p_stems)


def _scan_idioms_and_quotes(
    records: Sequence[DocRowRecord],
    idioms: Sequence[IdiomEntry],
    verses: Sequence[ClassicQuoteEntry],
) -> List[Dict[str, str]]:
    anomalies: List[Dict[str, str]] = []

    # 1. Idioms scan
    if idioms:
        for rec in records:
            cn_clean = _WS_RE.sub("", rec.cn_text)
            for idm in idioms:
                idm_cn = _WS_RE.sub("", idm.cn)
                if len(idm_cn) < 2 or idm_cn not in cn_clean:
                    continue
                tgt_check_str = rec.tgt_text or rec.en_text
                # Check deprecated translations first
                hit_dep = ""
                for dep in idm.deprecated:
                    if dep and dep.lower() in tgt_check_str.lower():
                        hit_dep = dep
                        break
                if hit_dep:
                    anomalies.append({
                        "kind": "俗语使用旧译",
                        "location": f"{rec.doc_name} 表{rec.table_no}第{rec.row_no}行",
                        "cn_or_ref": idm.cn,
                        "expected": idm.target or idm.en,
                        "actual": tgt_check_str[:220],
                        "detail": f"命中旧译/禁用译法：{hit_dep}",
                    })
                    continue

                std_tgt = idm.target or idm.en
                if std_tgt:
                    score = _fuzzy_phrase_in_text(std_tgt, tgt_check_str)
                    if score < 0.65:
                        anomalies.append({
                            "kind": "俗语未按库译",
                            "location": f"{rec.doc_name} 表{rec.table_no}第{rec.row_no}行",
                            "cn_or_ref": idm.cn,
                            "expected": std_tgt,
                            "actual": tgt_check_str[:220],
                            "detail": f"目标语未检出标准俗语译法（词汇匹配度 {score:.0%}）",
                        })

    # 2. Classic quotes scan (3-gram CN index)
    if verses:
        gram_index: Dict[str, List[int]] = defaultdict(list)
        norm_verses: List[str] = []
        for idx_v, v in enumerate(verses):
            nv = "".join(_CN_NORM_RE.findall(v.cn))
            norm_verses.append(nv)
            for i in range(max(0, len(nv) - 2)):
                gram_index[nv[i : i + 3]].append(idx_v)

        hint_word = '圣经'
        for rec in records:
            nc = "".join(_CN_NORM_RE.findall(rec.cn_text))
            if len(nc) < 6:
                continue
            has_quote_hint = bool(_CLASSIC_REF_RE.search(rec.cn_text)) or ("“" in rec.cn_text) or (hint_word in rec.cn_text)
            cand_hits: Counter = Counter()
            for i in range(0, len(nc) - 2):
                for vi in gram_index.get(nc[i : i + 3], ()):
                    cand_hits[vi] += 1
            if not cand_hits:
                continue
            for vi, _ in cand_hits.most_common(3):
                nv = norm_verses[vi]
                if len(nv) < 6:
                    continue
                if nv in nc:
                    cn_sim = 1.0
                else:
                    if not has_quote_hint and cand_hits[vi] < max(4, len(nv) // 3):
                        continue
                    sm = difflib.SequenceMatcher(None, nv, nc, autojunk=False)
                    matched = sum(b.size for b in sm.get_matching_blocks())
                    cn_sim = matched / len(nv)
                if cn_sim < 0.78:
                    continue

                entry = verses[vi]
                if entry.target and rec.tgt_text:
                    t_score = _fuzzy_phrase_in_text(entry.target, rec.tgt_text)
                    if t_score < 0.70:
                        anomalies.append({
                            "kind": "圣经经文外文异常",
                            "location": f"{rec.doc_name} 表{rec.table_no}第{rec.row_no}行",
                            "cn_or_ref": f"{entry.ref} {entry.cn[:60]}".strip(),
                            "expected": entry.target[:220],
                            "actual": rec.tgt_text[:220],
                            "detail": f"外文引文与《圣经库》匹配度偏低（{t_score:.0%}），疑为旧译或错译",
                        })
                elif entry.en and rec.en_text:
                    e_score = _fuzzy_phrase_in_text(entry.en, rec.en_text)
                    if e_score < 0.72:
                        anomalies.append({
                            "kind": "圣经经文英文异常",
                            "location": f"{rec.doc_name} 表{rec.table_no}第{rec.row_no}行",
                            "cn_or_ref": f"{entry.ref} {entry.cn[:60]}".strip(),
                            "expected": entry.en[:220],
                            "actual": rec.en_text[:220],
                            "detail": f"英文引文与《圣经库》匹配度偏低（{e_score:.0%}）",
                        })

    return anomalies


# ---------------------------------------------------------------------------
# Stdlib Multi-Sheet OOXML `.xlsx` & `.docx` Report Writers
# ---------------------------------------------------------------------------

def _col_letter(col_num: int) -> str:
    res = ""
    n = col_num
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _xml_escape_cell(val: str) -> str:
    cleaned = _XML_ILLEGAL_RE.sub("", str(val or ""))
    return (
        cleaned.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def _build_xlsx_sheet_xml(
    rows_data: Sequence[Tuple[Sequence[str], int]],
    col_widths: Sequence[float],
    freeze_top_row: bool = True,
) -> bytes:
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    ]
    if freeze_top_row:
        lines.append(
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            "</sheetView></sheetViews>"
        )
    lines.append("<cols>")
    for idx, w in enumerate(col_widths, start=1):
        lines.append(f'<col min="{idx}" max="{idx}" width="{w}" customWidth="1"/>')
    lines.append("</cols><sheetData>")

    for r_i, (cells, st_id) in enumerate(rows_data, start=1):
        lines.append(f'<row r="{r_i}">')
        for c_i, val in enumerate(cells, start=1):
            c_ref = f"{_col_letter(c_i)}{r_i}"
            esc = _xml_escape_cell(str(val or ""))
            lines.append(
                f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>'
            )
        lines.append("</row>")

    lines.append("</sheetData></worksheet>")
    return "".join(lines).encode("utf-8")


def write_consistency_report_xlsx(
    xlsx_path: Path,
    sheets: Sequence[Tuple[str, Sequence[Tuple[Sequence[str], int]], Sequence[float]]],
) -> Path:
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    n_sheets = len(sheets)

    ct_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    wb_sheets = []
    wb_rels = []
    sheet_bytes_list: List[Tuple[str, bytes]] = []

    for idx, (sh_name, rows_data, col_widths) in enumerate(sheets, start=1):
        safe_nm = _xml_escape_cell(sh_name[:31])
        ct_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
            f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        wb_sheets.append(f'<sheet name="{safe_nm}" sheetId="{idx}" r:id="rId{idx}"/>')
        wb_rels.append(
            f'<Relationship Id="rId{idx}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
        sheet_bytes_list.append((f"xl/worksheets/sheet{idx}.xml", _build_xlsx_sheet_xml(rows_data, col_widths)))

    wb_rels.append(
        f'<Relationship Id="rId{n_sheets + 1}" '
        f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    )

    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(ct_overrides)
        + "</Types>"
    ).encode("utf-8")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>" + "".join(wb_sheets) + "</sheets></workbook>"
    ).encode("utf-8")

    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(wb_rels)
        + "</Relationships>"
    ).encode("utf-8")

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Arial"/></font>'
        '<font><b/><sz val="11"/><name val="Arial"/></font>'
        "</fonts>"
        '<fills count="6">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border>'
        '<left style="thin"><color rgb="FFCBD5E1"/></left>'
        '<right style="thin"><color rgb="FFCBD5E1"/></right>'
        '<top style="thin"><color rgb="FFCBD5E1"/></top>'
        '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
        "<diagonal/></border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="5">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        "</cellXfs>"
        "</styleSheet>"
    ).encode("utf-8")

    target_p = xlsx_path
    for attempt in range(1, 15):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", ct_xml)
                zf.writestr("_rels/.rels", root_rels)
                zf.writestr("xl/workbook.xml", wb_xml)
                zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
                zf.writestr("xl/styles.xml", styles_xml)
                for member_nm, payload in sheet_bytes_list:
                    zf.writestr(member_nm, payload)
            return target_p
        except PermissionError:
            target_p = xlsx_path.with_name(f"{xlsx_path.stem}_新{attempt if attempt > 1 else ''}{xlsx_path.suffix}")
    raise PermissionError(f"无法写入巡检报告（可能已在 Excel 中打开）：{xlsx_path}")


# ---------------------------------------------------------------------------
# End-to-End Consistency Pipeline
# ---------------------------------------------------------------------------

def run_consistency_check(
    input_paths: Union[str, Path, Sequence[Union[str, Path]]],
    output_dir: Optional[Union[str, Path]] = None,
    idiom_db_path: Optional[Union[str, Path]] = None,
    quote_db_path: Optional[Union[str, Path]] = None,
    custom_terms: Union[str, Path, Sequence[str], None] = None,
    min_freq: int = 3,
    lang_code: str = "",
    enable_ai: bool = False,
    api_key: Union[str, List[str], ApiKeyPool] = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Run single-article & cross-article consistency QA across 1 or multiple trilingual `.docx` files.
    Exports `一致性巡检报告.xlsx` and `一致性巡检报告.docx` into `output_dir`.
    """
    doc_files = _resolve_docx_files(input_paths)
    if not doc_files:
        raise ValueError("未找到任何有效的待巡检 .docx 文档。")

    out_d = (
        Path(output_dir).resolve()
        if (output_dir and str(output_dir).strip())
        else doc_files[0].parent
    )
    out_d.mkdir(parents=True, exist_ok=True)

    if progress_fn:
        progress_fn(5.0, f"正在解析 {len(doc_files)} 份三语文档...")
    if log_fn:
        log_fn(f"📂 共加载 {len(doc_files)} 份文档进行{'跨篇+' if len(doc_files) > 1 else ''}单篇一致性巡检...")

    records: List[DocRowRecord] = []
    doc_stats: List[Dict[str, Any]] = []
    for idx_f, fp in enumerate(doc_files):
        recs = _parse_trilingual_docx(fp)
        records.extend(recs)
        red_c = sum(1 for r in recs for ck, _ in r.cn_colored if ck == "red")
        blue_c = sum(1 for r in recs for ck, _ in r.cn_colored if ck == "blue")
        doc_stats.append({
            "doc_name": fp.name,
            "rows": len(recs),
            "red_spans": red_c,
            "blue_spans": blue_c,
        })
        if progress_fn:
            progress_fn(5.0 + ((idx_f + 1) / len(doc_files)) * 25.0, f"已读取 {fp.name} ({len(recs)} 段)")

    if not records:
        raise ValueError("所选 .docx 文档中未找到有效的三语/双语表格段落。")

    # Infer target language code if blank
    eff_lang = (lang_code or "").strip().upper()
    if not eff_lang or eff_lang in ("AUTO", "XX"):
        known_codes = {str(e.get("code", "")).upper() for e in load_languages() if e.get("code")}
        parsed_meta = parse_doc_filename(doc_files[0], known_codes=known_codes)
        eff_lang = parsed_meta.get("lang_code", "") or detect_lang_from_text(
            " ".join(r.tgt_text for r in records[:25])
        ) or "XX"

    use_tgt = any(bool(r.tgt_text.strip()) for r in records)

    if progress_fn:
        progress_fn(35.0, "正在提取红蓝字词条、高频词与自定义术语...")

    # Collect terms with provenance
    term_sources: Dict[str, str] = {}
    red_terms_seen: Set[str] = set()
    blue_terms_seen: Set[str] = set()
    for rec in records:
        for ck, sp in rec.cn_colored:
            clean_sp = _WS_RE.sub("", sp)
            if ck == "red" and 1 <= len(clean_sp) <= 20 and re.search(r"[\u4e00-\u9fffA-Za-z]", clean_sp):
                red_terms_seen.add(clean_sp)
                term_sources.setdefault(clean_sp, "红字词条")
            elif ck == "blue" and 2 <= len(clean_sp) <= 45 and not clean_sp.startswith("——"):
                blue_terms_seen.add(clean_sp)
                term_sources.setdefault(clean_sp, "蓝字短语")

    custom_list = _parse_custom_terms(custom_terms)
    for ct in custom_list:
        term_sources[ct] = "自定义术语"

    stat_terms = _extract_statistical_cn_terms(records, min_freq=max(2, int(min_freq or 3)), max_terms=200)
    for st in stat_terms:
        term_sources.setdefault(st, "统计高频词")

    if log_fn:
        log_fn(
            f"🔎 提取词条完成：红字 {len(red_terms_seen)} 个 | 蓝字 {len(blue_terms_seen)} 个 | "
            f"高频词 {len(stat_terms)} 个 | 自定义 {len(custom_list)} 个"
        )

    if progress_fn:
        progress_fn(48.0, "正在构建外文词干背景索引与句子级对齐...")

    en_bg = _build_corpus_cluster_bg([r.en_text for r in records])
    tgt_bg = _build_corpus_cluster_bg([r.tgt_text for r in records]) if use_tgt else Counter()

    # Pre-index occurrence rows per term
    norm_cn_rows = [_WS_RE.sub("", r.cn_text) for r in records]
    term_results: List[Dict[str, Any]] = []
    all_terms = list(term_sources.keys())

    for t_idx, term in enumerate(all_terms):
        src_kind = term_sources[term]
        occ_indices = [i for i, nc in enumerate(norm_cn_rows) if term in nc]
        if not occ_indices:
            continue
        if src_kind == "统计高频词" and len(occ_indices) < max(2, int(min_freq or 3)):
            continue
        res_item = _align_term_across_rows(
            term=term,
            source_kind=src_kind,
            occ_indices=occ_indices,
            records=records,
            en_bg=en_bg,
            tgt_bg=tgt_bg,
            use_tgt=use_tgt,
        )
        term_results.append(res_item)
        if progress_fn and (t_idx % 20 == 0):
            progress_fn(50.0 + (t_idx / max(1, len(all_terms))) * 25.0, f"正在对齐分析术语 ({t_idx + 1}/{len(all_terms)})...")

    # Sort: 译法不一致 first, then 合法词形变形, then by frequency desc
    status_rank = {"译法不一致": 0, "合法词形变形": 1, "一致": 2, "未对齐": 3, "单次出现": 4}
    term_results.sort(key=lambda x: (status_rank.get(x["overall_status"], 9), -x["doc_count"], -x["total_occ"]))

    if enable_ai and api_key:
        if progress_fn:
            progress_fn(78.0, "正在调用 AI 辅助核验疑似不一致词条...")
        _ai_verify_inconsistent_terms(
            term_results,
            records=records,
            api_key=api_key,
            model=model,
            api_mode=api_mode,
            log_fn=log_fn,
        )
        term_results.sort(key=lambda x: (status_rank.get(x["overall_status"], 9), -x["doc_count"], -x["total_occ"]))

    # Optional Idiom & Classic Quote library scan
    idioms: List[IdiomEntry] = []
    verses: List[ClassicQuoteEntry] = []
    if idiom_db_path and str(idiom_db_path).strip():
        idioms = load_idiom_library(idiom_db_path)
        if log_fn:
            log_fn(f"📚 已加载《俗语库》：{len(idioms)} 条")
    if quote_db_path and str(quote_db_path).strip():
        verses = load_classic_quote_library(quote_db_path)
        if log_fn:
            log_fn(f"📖 已加载《圣经库》：{len(verses)} 条")

    if progress_fn:
        progress_fn(86.0, "正在扫描《俗语库》与《圣经库》匹配异常...")
    lib_anomalies = _scan_idioms_and_quotes(records, idioms, verses)

    # Metrics summary
    inconsistent_items = [x for x in term_results if x["overall_status"] == "译法不一致"]
    morph_items = [x for x in term_results if x["overall_status"] == "合法词形变形"]
    cross_doc_inconsistent = [x for x in inconsistent_items if x["doc_count"] > 1]

    # Build Sheet 1: 汇总概览
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    s1_rows: List[Tuple[Sequence[str], int]] = [
        (("巡检项目", "统计结果 / 说明"), 1),
        (("巡检时间", now_str), 0),
        (("目标语种", eff_lang), 0),
        (("检查文档数", f"{len(doc_files)} 份"), 0),
        (("总对照段落数", f"{len(records)} 段"), 0),
        (("最小高频阈值", f"{min_freq} 次"), 0),
        (("提取术语与红蓝字总数", f"{len(term_results)} 项（红字 {len(red_terms_seen)} / 蓝字 {len(blue_terms_seen)} / 高频词 {len(stat_terms)} / 自定义 {len(custom_list)}）"), 0),
        (("译法不一致（需统一）", f"{len(inconsistent_items)} 项（其中跨篇不一致 {len(cross_doc_inconsistent)} 项）"), 2 if inconsistent_items else 0),
        (("合法词形变形（已容错归并）", f"{len(morph_items)} 项"), 3 if morph_items else 0),
        (("《俗语库》&《圣经库》异常", f"{len(lib_anomalies)} 处（俗语库 {len(idioms)} 条 / 圣经库 {len(verses)} 条）"), 2 if lib_anomalies else 0),
        (("逐文档扫描明细", ""), 4),
        (("文档名称", "段落数 / 红字数 / 蓝字数"), 1),
    ]
    for ds in doc_stats:
        s1_rows.append(
            ((ds["doc_name"], f"段落 {ds['rows']} | 红字 {ds['red_spans']} | 蓝字 {ds['blue_spans']}"), 0)
        )

    # Build Sheet 2: 高频词与红蓝字不一致
    s2_rows: List[Tuple[Sequence[str], int]] = [
        (("词条 / 短语", "来源类型", "总频次", "出现篇数", "一致性判定", "英文译法聚类", "外文译法聚类", "代表示例与位置 / AI备注"), 1)
    ]
    for it in term_results:
        st_lbl = it["overall_status"]
        st_id = 2 if st_lbl == "译法不一致" else (3 if st_lbl == "合法词形变形" else 0)
        ex_parts: List[str] = []
        for r_idx in it["occ_indices"][:3]:
            rec = records[r_idx]
            en_v = it["en_map"].get(r_idx, "")
            tgt_v = it["tgt_map"].get(r_idx, "")
            ex_parts.append(f"[{rec.doc_name}#表{rec.table_no}行{rec.row_no}] EN:{en_v} | 外:{tgt_v}")
        if it.get("ai_note"):
            ex_parts.append(f"AI: {it['ai_note']}")
        s2_rows.append((
            (
                it["term"],
                it["source_kind"],
                str(it["total_occ"]),
                str(it["doc_count"]),
                st_lbl,
                _format_clusters_summary(it["en_clusters"]),
                _format_clusters_summary(it["tgt_clusters"]) if use_tgt else "—",
                "\n".join(ex_parts),
            ),
            st_id,
        ))

    # Build Sheet 3: 跨篇术语分布
    s3_rows: List[Tuple[Sequence[str], int]] = [
        (("词条 / 短语", "总体判定", "篇目名称", "本篇频次", "本篇主要英文译法", "本篇主要外文译法", "是否偏离主流译法"), 1)
    ]
    for it in term_results:
        if it["doc_count"] < 2 and len(doc_files) > 1:
            continue
        dom_en = it["en_clusters"][0][0][0] if it["en_clusters"] and it["en_clusters"][0] else ""
        dom_tgt = it["tgt_clusters"][0][0][0] if it["tgt_clusters"] and it["tgt_clusters"][0] else ""
        for doc_nm, r_list in it["per_doc_rows"].items():
            en_c = Counter(it["en_map"].get(ri, "") for ri in r_list if it["en_map"].get(ri, ""))
            tgt_c = Counter(it["tgt_map"].get(ri, "") for ri in r_list if it["tgt_map"].get(ri, ""))
            top_en = ", ".join(f"{k}({v})" for k, v in en_c.most_common(3)) or "—"
            top_tgt = ", ".join(f"{k}({v})" for k, v in tgt_c.most_common(3)) or "—"
            deviates = False
            if dom_tgt and tgt_c:
                best_doc_tgt = tgt_c.most_common(1)[0][0]
                if not _variants_morph_equivalent(dom_tgt, best_doc_tgt):
                    deviates = True
            elif dom_en and en_c:
                best_doc_en = en_c.most_common(1)[0][0]
                if not _variants_morph_equivalent(dom_en, best_doc_en):
                    deviates = True
            st_id = 2 if deviates else 0
            s3_rows.append((
                (
                    it["term"],
                    it["overall_status"],
                    doc_nm,
                    str(len(r_list)),
                    top_en,
                    top_tgt,
                    "是（偏离主流）" if deviates else "否",
                ),
                st_id,
            ))

    # Build Sheet 4: 俗语与圣经库异常
    s4_rows: List[Tuple[Sequence[str], int]] = [
        (("异常类型", "所在文档与位置", "中文词条 / 引文出处", "标准库参考译文", "文档实际译文", "异常说明"), 1)
    ]
    if lib_anomalies:
        for an in lib_anomalies:
            s4_rows.append((
                (an["kind"], an["location"], an["cn_or_ref"], an["expected"], an["actual"], an["detail"]),
                2,
            ))
    else:
        note_msg = (
            "未检出《俗语库》或《圣经库》异常"
            if (idioms or verses)
            else "本次未提供《俗语库》或《圣经库》文件"
        )
        s4_rows.append((("提示", "—", "—", "—", "—", note_msg), 0))

    if progress_fn:
        progress_fn(93.0, "正在导出 一致性巡检报告.xlsx 与 一致性巡检报告.docx...")

    xlsx_out = write_consistency_report_xlsx(
        out_d / f"{_REPORT_PREFIX}.xlsx",
        sheets=[
            ("汇总概览", s1_rows, (34.0, 72.0)),
            ("高频词与红蓝字不一致", s2_rows, (18.0, 14.0, 10.0, 10.0, 15.0, 34.0, 34.0, 52.0)),
            ("跨篇术语分布", s3_rows, (18.0, 14.0, 34.0, 10.0, 30.0, 30.0, 16.0)),
            ("俗语与圣经库异常", s4_rows, (18.0, 30.0, 28.0, 36.0, 36.0, 34.0)),
        ],
    )

    # Also export Word summary report
    docx_rows: List[List[str]] = []
    for idx_i, it in enumerate(inconsistent_items[:80], start=1):
        docx_rows.append([
            str(idx_i),
            it["term"],
            f"{it['source_kind']}\n{it['total_occ']}次 / {it['doc_count']}篇",
            it["overall_status"],
            _format_clusters_summary(it["en_clusters"]),
            _format_clusters_summary(it["tgt_clusters"]) if use_tgt else "—",
        ])
    for an in lib_anomalies[:40]:
        docx_rows.append([
            "库异常",
            an["cn_or_ref"],
            an["location"],
            an["kind"],
            an["expected"][:120],
            f"实际: {an['actual'][:100]}\n({an['detail']})",
        ])
    if not docx_rows:
        docx_rows.append(["—", "全篇一致", f"{len(doc_files)} 篇 / {len(records)} 段", "未发现译法不一致", "—", "—"])

    subtitle = (
        f"巡检日期：{datetime.now().strftime('%Y-%m-%d')}   ｜   语种：{eff_lang}   ｜   "
        f"文档：{len(doc_files)} 份（{len(records)} 段）   ｜   "
        f"译法不一致：{len(inconsistent_items)} 项   ｜   合法词形变形：{len(morph_items)} 项   ｜   "
        f"俗语/圣经经文异常：{len(lib_anomalies)} 处"
    )
    docx_out = docx_xml_utils.write_standalone_landscape_report_docx(
        report_path=out_d / f"{_REPORT_PREFIX}.docx",
        title_text="多语种术语 / 俗语 / 圣经一致性巡检汇总报告",
        subtitle_text=subtitle,
        col_specs=[
            ("序号", 750),
            ("词条 / 引文", 2200),
            ("来源与分布", 1800),
            ("判定状态", 1450),
            ("英文译法 / 标准参考", 4150),
            ("外文译法聚类 / 异常详情", 4200),
        ],
        rows_data=docx_rows,
    )

    if progress_fn:
        progress_fn(100.0, "一致性巡检完成！")
    if log_fn:
        log_fn(
            f"✅ 巡检完成！译法不一致 {len(inconsistent_items)} 项（跨篇 {len(cross_doc_inconsistent)} 项），"
            f"合法词形变形 {len(morph_items)} 项，俗语/圣经经文异常 {len(lib_anomalies)} 处。\n"
            f"📊 Excel 报告：{xlsx_out}\n📄 Word 报告：{docx_out}"
        )

    return {
        "lang_code": eff_lang,
        "docs_count": len(doc_files),
        "rows_count": len(records),
        "terms_count": len(term_results),
        "red_terms_count": len(red_terms_seen),
        "blue_terms_count": len(blue_terms_seen),
        "inconsistent_count": len(inconsistent_items),
        "cross_doc_inconsistent_count": len(cross_doc_inconsistent),
        "morph_variant_count": len(morph_items),
        "lib_anomalies_count": len(lib_anomalies),
        "xlsx_report": str(xlsx_out),
        "docx_report": str(docx_out),
        "term_results": term_results,
        "lib_anomalies": lib_anomalies,
    }
