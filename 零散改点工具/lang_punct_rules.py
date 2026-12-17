"""
Multi-Language Punctuation Space Protection, Non-Breaking/Invisible Space Normalization,
and Extensible Per-Language Regex Punctuation Inspector (34+ Languages).

Built from the translation & typesetting team's official 34+ language manuals:
  - Prevents destructive deletion of valid language-specific punctuation spaces during ingestion
    (e.g., French `FR` spaces before `; : ! ? » %` and after `«`, Hindi/Nepali `HI`/`NE` spaces
    before `:`, Thai `TH` double spaces, Khmer `KM` space around `។ល។`, Japanese `JA` full-width
    space `U+3000` after mid-sentence `？！`, Indonesian/German/Dutch ellipsis spaces, etc.).
  - Normalizes non-breaking & typographic thin spaces (`U+00A0` `^s`, `U+202F`, `U+2009` `« Dieu`,
    `U+2007`, `U+200A`, `U+2002..U+2006`, `U+2008`, `U+205F`) -> regular space `U+0020`, and strips
    invisible box/junk chars (`U+200B` `^x`, `U+FEFF`, `U+2060`, `U+00AD` `^-`, plus stray LTR/RTL
    marks in non-RTL scripts) while strictly preserving `U+200C`/`U+200D` (Indic/Persian/Khmer
    ligatures) and `U+3000` (CJK full-width space).
  - Provides built-in per-language regex inspection rules for 34+ languages, persistent user
    customization in `punct_regex_rules.json`, and direct `.docx` / `.txt` / `.json` regex-doc import.
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
import json
from pathlib import Path
import re
import sys
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple, Union
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts() -> None:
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
from lang_registry import (  # noqa: E402
    DEFAULT_LANGUAGES,
    detect_lang_code_from_hint,
    find_lang_display_name,
    get_app_base_dir,
    load_languages,
)

W_URI = docx_xml_utils.W_URI
W = docx_xml_utils.W
NS = docx_xml_utils.NS
XML_SPACE = docx_xml_utils.XML_SPACE

# ---------------------------------------------------------------------------
# 1. Non-Breaking Spaces & Invisible Control Character Normalization
# ---------------------------------------------------------------------------

# All non-breaking & typographic narrow/figure spaces that should become ASCII ' ' (U+0020).
# NOTE: U+3000 (Ideographic Full-Width Space) is intentionally EXCLUDED so Japanese `？　` / `！　`
# and Chinese full-width indentation are never corrupted!
SPECIAL_NBSP_CHARS = (
    "\u00A0"  # NO-BREAK SPACE (Word ^s: SK, CS, PL, RU, UK, SR, HR, BG, FR, DE, ES, HU...)
    "\u202F"  # NARROW NO-BREAK SPACE (French before ? ! : ; % and inside « »)
    "\u2007"  # FIGURE SPACE (thousand-separator space)
    "\u2009"  # THIN SPACE (`ifie « texte` in French/Google Docs)
    "\u200A"  # HAIR SPACE
    "\u2002"  # EN SPACE
    "\u2003"  # EM SPACE
    "\u2004"  # THREE-PER-EM SPACE
    "\u2005"  # FOUR-PER-EM SPACE
    "\u2006"  # SIX-PER-EM SPACE
    "\u2008"  # PUNCTUATION SPACE
    "\u205F"  # MEDIUM MATHEMATICAL SPACE
)
_SPECIAL_SPACE_TRANS = str.maketrans({ch: " " for ch in SPECIAL_NBSP_CHARS})
_SPECIAL_SPACE_RE = re.compile(f"[{re.escape(SPECIAL_NBSP_CHARS)}]")

# Invisible zero-width junk characters that render as broken boxes (`າ​ໂ` / `^x`) or break search.
# NOTE: U+200C (ZWNJ) and U+200D (ZWJ) are STRICTLY PRESERVED for Devanagari (`परमेश्‍वर`), Persian, Khmer, etc.!
ZERO_WIDTH_JUNK_CHARS = (
    "\u200B"  # ZERO WIDTH SPACE (Word ^x / broken square box in Lao/Khmer/Russian/Thai)
    "\uFEFF"  # ZERO WIDTH NO-BREAK SPACE / BOM
    "\u2060"  # WORD JOINER
    "\u00AD"  # SOFT HYPHEN (Word ^- optional hyphen)
)
_BIDI_MARK_CHARS = "\u200E\u200F"  # LRM (^h) & RLM (^r) — stripped only in non-RTL texts
_ZW_JUNK_TRANS = str.maketrans("", "", ZERO_WIDTH_JUNK_CHARS)
_ZW_JUNK_PLUS_BIDI_TRANS = str.maketrans("", "", ZERO_WIDTH_JUNK_CHARS + _BIDI_MARK_CHARS)

_RTL_LANG_CODES = frozenset({"AR", "FA", "HE", "IW", "UR"})
_RTL_SCRIPT_RE = re.compile(r"[\u0590-\u06FF\u0750-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]")


def is_rtl_context(lang_code: str = "", text: str = "") -> bool:
    code = normalize_lang_code(lang_code)
    if code in _RTL_LANG_CODES:
        return True
    return bool(text and _RTL_SCRIPT_RE.search(text))


def normalize_special_spaces_in_text(
    text: str,
    lang_code: str = "",
    strip_zero_width_junk: bool = True,
) -> str:
    """
    Convert all non-breaking & typographic thin spaces (`U+00A0`, `U+202F`, `U+2009`, `U+2007`, etc.)
    to regular space `' '` (`U+0020`), and optionally strip zero-width junk (`U+200B`, `U+FEFF`,
    `U+2060`, `U+00AD`, plus stray `U+200E`/`U+200F` in non-RTL scripts).
    Preserves `U+200C`/`U+200D` (ZWJ/ZWNJ) and `U+3000` (CJK full-width space).
    """
    if not text:
        return ""
    s = str(text).translate(_SPECIAL_SPACE_TRANS)
    if strip_zero_width_junk:
        if is_rtl_context(lang_code, s):
            s = s.translate(_ZW_JUNK_TRANS)
        else:
            s = s.translate(_ZW_JUNK_PLUS_BIDI_TRANS)
    return s


def normalize_special_spaces_in_xml_root(
    root: Optional[ET.Element],
    lang_code: str = "",
    strip_zero_width_junk: bool = True,
) -> Tuple[int, int]:
    """
    Walk every `<w:t>` and `<w:delText>` in `root`:
      - Replaces all non-breaking & thin spaces (`SPECIAL_NBSP_CHARS`) with `' '` (`U+0020`)
      - Strips zero-width box/junk chars (`ZERO_WIDTH_JUNK_CHARS`, and `U+200E`/`U+200F` when non-RTL)
      - Ensures `xml:space="preserve"` on any `<w:t>` / `<w:delText>` with leading/trailing/consecutive spaces.
    Returns `(replaced_space_count, stripped_junk_count)`.
    """
    if root is None:
        return 0, 0
    t_tags = {f"{W}t", f"{W}delText"}
    replaced_spaces = 0
    stripped_junk = 0
    rtl_lang = normalize_lang_code(lang_code) in _RTL_LANG_CODES

    for el in root.iter():
        if el.tag not in t_tags or not el.text:
            continue
        orig = el.text
        sp_cnt = sum(orig.count(ch) for ch in SPECIAL_NBSP_CHARS)
        s = orig.translate(_SPECIAL_SPACE_TRANS) if sp_cnt else orig
        jk_cnt = 0
        if strip_zero_width_junk:
            is_rtl = rtl_lang or bool(_RTL_SCRIPT_RE.search(s))
            junk_pool = ZERO_WIDTH_JUNK_CHARS if is_rtl else (ZERO_WIDTH_JUNK_CHARS + _BIDI_MARK_CHARS)
            jk_cnt = sum(s.count(ch) for ch in junk_pool)
            if jk_cnt:
                s = s.translate(_ZW_JUNK_TRANS if is_rtl else _ZW_JUNK_PLUS_BIDI_TRANS)
        if s != orig:
            el.text = s
            replaced_spaces += sp_cnt
            stripped_junk += jk_cnt
        if el.text and (el.text[0].isspace() or el.text[-1].isspace() or "  " in el.text or "\t" in el.text):
            el.set(XML_SPACE, "preserve")
    return replaced_spaces, stripped_junk


# ---------------------------------------------------------------------------
# 2. Language Code Normalization & Multi-Signal Auto-Detection
# ---------------------------------------------------------------------------

_CODE_ALIASES: Dict[str, str] = {
    "PO": "PL",
    "UA": "UK",
    "EL": "GR",
    "FIL": "TL",
    "FP": "TL",
    "IN": "ID",
    "KR": "KO",
    "CR": "HT",
    "HM": "HMN",
    "IW": "HE",
    "KH": "KM",
    "CAM": "KM",
    "LA": "LO",
    "LAO": "LO",
    "BM": "MY",
    "BUR": "MY",
    "CZ": "CS",
    "ARM": "HY",
    "GEO": "KA",
    "MONG": "MN",
}

_KNOWN_CODES = frozenset(item["code"] for item in DEFAULT_LANGUAGES) | frozenset({"EN", "ZH"})

# Filename token pattern: e.g. `FR_37_...`, `okIN_...`, `27 FR_...`, `10 (clean) ES_WDX...`, `审核定稿 13 SK_...`
_FILENAME_CODE_TOKEN_RE = re.compile(
    r"(?:^|[\s_\-\(\)\[\]【】])(?:ok)?"
    r"(EN|FR|PT|ES|DE|IT|GR|EL|RU|UK|UA|KO|KR|JA|TH|VI|ID|IN|MS|TL|FP|FIL|MY|KM|KH|LO|AR|TR|FA|HE|IW|"
    r"HI|NE|UR|BN|TA|PA|TE|MR|PL|PO|NL|RO|CS|CZ|SK|HU|BG|SR|HR|SL|LT|SV|MN|HMN|HM|SW|HT|CR|AM|HY|KA)"
    r"(?=[_\-\s\(\)\[\].]|$)"
)

_DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]")
_THAI_RE = re.compile(r"[\u0E00-\u0E7F]")
_LAO_RE = re.compile(r"[\u0E80-\u0EFF]")
_KHMER_RE = re.compile(r"[\u1780-\u17FF]")
_MYANMAR_RE = re.compile(r"[\u1000-\u109F]")
_HANGUL_RE = re.compile(r"[\uAC00-\uD7AF]")
_KANA_RE = re.compile(r"[\u3040-\u30FF]")
_ARMENIAN_RE = re.compile(r"[\u0530-\u058F]")
_GEORGIAN_RE = re.compile(r"[\u10A0-\u10FF\u1C90-\u1CBF\u2D00-\u2D2F]")
_HEBREW_RE = re.compile(r"[\u0590-\u05FF]")
_ARABIC_RE = re.compile(r"[\u0600-\u06FF]")
_TAMIL_RE = re.compile(r"[\u0B80-\u0BFF]")
_GREEK_RE = re.compile(r"[\u0370-\u03FF]")
_FRENCH_CLITIC_RE = re.compile(
    r"\b(?:qu|c|n|l|d|j|s|m|t|jusqu|lorsqu|puisqu)[’'][A-Za-zÀ-ÖØ-öø-ÿŒœ]",
    re.IGNORECASE,
)
_FRENCH_WORD_RE = re.compile(
    r"\b(?:est-ce|n’est-ce|n'est-ce|c’est|c'est|qu’est-ce|qu'est-ce|avec|dans|pour|mais|tout|sont|cette|leurs?|nous|vous)\b",
    re.IGNORECASE,
)


def normalize_lang_code(code: str) -> str:
    raw = (code or "").strip().upper()
    if not raw or raw.startswith("AUTO"):
        return ""
    if " - " in raw:
        raw = raw.split(" - ", 1)[0].strip()
    return _CODE_ALIASES.get(raw, raw)


def detect_lang_from_text_sample(text: str) -> str:
    """Best-effort script & orthographic detection from target-language body text."""
    if not text:
        return ""
    s = text[:4000]
    if _THAI_RE.search(s):
        return "TH"
    if _LAO_RE.search(s):
        return "LO"
    if _KHMER_RE.search(s):
        return "KM"
    if _MYANMAR_RE.search(s):
        return "MY"
    if _DEVANAGARI_RE.search(s):
        return "HI"
    if _HANGUL_RE.search(s):
        return "KO"
    if _KANA_RE.search(s):
        return "JA"
    if _ARMENIAN_RE.search(s):
        return "HY"
    if _GEORGIAN_RE.search(s):
        return "KA"
    if _HEBREW_RE.search(s):
        return "HE"
    if _ARABIC_RE.search(s):
        return "AR"
    if _TAMIL_RE.search(s):
        return "TA"
    if _GREEK_RE.search(s):
        return "GR"
    # French orthographic signature (clitics l’/d’/qu’/c’est + French function words or spaced double punct)
    fr_clitics = len(_FRENCH_CLITIC_RE.findall(s))
    fr_words = len(_FRENCH_WORD_RE.findall(s))
    if (fr_clitics >= 2 and fr_words >= 2) or ("« " in s and " »" in s and fr_words >= 1):
        return "FR"
    return ""


def detect_effective_lang_code(
    lang_code: str = "",
    path_hints: Sequence[Union[str, Path]] = (),
    text_samples: Sequence[str] = (),
) -> str:
    """
    Resolve canonical target language code (`FR`, `SK`, `HI`, `TH`, etc.) from:
      1. Explicit `lang_code` (if not empty / `AUTO`)
      2. Directory / filename keyword hints (`中英法`, `法语`, `斯洛伐克`, etc.)
      3. Filename uppercase language code tokens (`FR_...`, `27 FR_...`, `13 SK_...`)
      4. Target-language text script/orthographic heuristics.
    """
    norm = normalize_lang_code(lang_code)
    if norm and norm in _KNOWN_CODES:
        return norm

    try:
        entries = load_languages()
    except Exception:
        entries = list(DEFAULT_LANGUAGES)

    for h in path_hints:
        if not h:
            continue
        hs = str(h)
        by_kw = detect_lang_code_from_hint(hs, entries)
        if by_kw:
            return normalize_lang_code(by_kw)

    for h in path_hints:
        if not h:
            continue
        name = Path(str(h)).name
        for m in _FILENAME_CODE_TOKEN_RE.finditer(name):
            raw_tok = m.group(1)
            prefix_before = name[: m.start()]
            if raw_tok == "HY" and re.search(r"(?:^|[\s_])(?:in|LS)$", prefix_before, re.IGNORECASE):
                continue
            cand = normalize_lang_code(raw_tok)
            if cand in _KNOWN_CODES:
                return cand

    for smp in text_samples:
        if smp:
            det = detect_lang_from_text_sample(smp)
            if det:
                return det

    return norm


# ---------------------------------------------------------------------------
# 2B. Per-Language Capitalization Registry & Sentence Case Inspection (36+ Languages)
# ---------------------------------------------------------------------------

# 26 user-confirmed case-sensitive languages (+ standard cased European/Latin registry codes):
#   英文(EN), 菲语(TL), 法语(FR), 俄语(RU), 西语(ES), 苗语(HMN), 斯洛伐克(SK), 罗语(RO),
#   保加利亚(BG), 亚美尼亚(HY), 波语(PL), 斯瓦希里(SW), 克利奥(HT), 越南语(VI), 乌克兰(UK),
#   葡语(PT), 意大利语(IT), 立陶宛(LT), 塞尔维亚(SR), 马扎尔语(HU), 荷兰(NL), 印尼语(ID),
#   希腊语(GR), 德语(DE), 克罗地亚(HR), 蒙语(MN)
CASE_SENSITIVE_LANG_CODES = frozenset({
    "EN", "TL", "FR", "RU", "ES", "HMN", "SK", "RO", "BG", "HY",
    "PL", "SW", "HT", "VI", "UK", "PT", "IT", "LT", "SR", "HU",
    "NL", "ID", "GR", "DE", "HR", "MN",
    # Other standard cased languages in registry
    "CS", "SL", "SV", "TR", "MS",
})

# 10 user-confirmed non-case languages (+ other unicameral scripts in registry):
#   格鲁吉亚(KA), 韩语(KO), 尼泊尔(NE), 阿拉伯语(AR), 缅甸(MY), 泰语(TH), 高棉(KM),
#   印地语(HI), 希伯来(HE), 老挝(LO)
NON_CASE_LANG_CODES = frozenset({
    "KA", "KO", "NE", "AR", "MY", "TH", "KM", "HI", "HE", "LO",
    # Other unicameral scripts in registry
    "JA", "ZH", "FA", "UR", "BN", "TA", "PA", "TE", "MR", "AM",
})

_NON_CASED_SCRIPT_CHAR_RE = re.compile(
    r"[\u0590-\u06FF\u0750-\u08FF\u0900-\u0DFF\u0E00-\u0EFF\u1000-\u10FF"
    r"\u1200-\u137F\u1780-\u17FF\u1C90-\u1CBF\u2D00-\u2D2F\u3040-\u30FF"
    r"\u3400-\u9FFF\uAC00-\uD7AF]"
)


def is_georgian_char(ch: str) -> bool:
    """
    Modern Georgian Mkhedruli (`U+10D0..U+10FA`) is unicameral in standard prose,
    even though Unicode 11.0 mapped Mtavruli (`U+1C90..U+1CBF`) causing Python `.islower()`
    to return `True`. Explicitly exclude all Georgian blocks from cased checks!
    """
    if not ch:
        return False
    cp = ord(ch[0])
    return (0x10A0 <= cp <= 0x10FF) or (0x1C90 <= cp <= 0x1CBF) or (0x2D00 <= cp <= 0x2D2F)


def is_cased_lower(ch: str) -> bool:
    if not ch or is_georgian_char(ch):
        return False
    c = ch[0]
    return c.isalpha() and c != c.upper() and c == c.lower()


def is_cased_upper(ch: str) -> bool:
    if not ch or is_georgian_char(ch):
        return False
    c = ch[0]
    return c.isalpha() and (c.isupper() or c.istitle()) and c != c.lower()


def is_cased_letter(ch: str) -> bool:
    return is_cased_lower(ch) or is_cased_upper(ch)


def is_case_checked_language(
    lang_code: str = "",
    path_hints: Sequence[Union[str, Path]] = (),
    text_samples: Sequence[str] = (),
) -> bool:
    """
    Determine whether capitalization checks apply to the target language:
      - Returns `False` for all 10 non-case languages (`KA`, `KO`, `NE`, `AR`, `MY`, `TH`, `KM`, `HI`, `HE`, `LO`)
        and any unicameral script sample.
      - Returns `True` for all 26 case-sensitive languages (`EN`, `TL`, `FR`, `RU`, `ES`, `HMN`, `SK`, `RO`,
        `BG`, `HY`, `PL`, `SW`, `HT`, `VI`, `UK`, `PT`, `IT`, `LT`, `SR`, `HU`, `NL`, `ID`, `GR`, `DE`, `HR`, `MN`).
    """
    eff = detect_effective_lang_code(lang_code=lang_code, path_hints=path_hints, text_samples=text_samples)
    if eff in NON_CASE_LANG_CODES:
        return False
    if eff in CASE_SENSITIVE_LANG_CODES:
        return True

    sample_blob = "\n".join(str(x or "")[:600] for x in text_samples if x)[:4000]
    if sample_blob:
        non_cased_cnt = len(_NON_CASED_SCRIPT_CHAR_RE.findall(sample_blob))
        cased_cnt = sum(1 for ch in sample_blob if is_cased_letter(ch))
        if non_cased_cnt > 0 and non_cased_cnt >= cased_cnt:
            return False
        if cased_cnt > 0:
            return True
    return False


_CASE_CLOSING_WRAPPERS = '”"’\'」』）)》】»“„›］]}'
_CASE_SENT_END_DEFAULT = frozenset(".?!。？！…။।॥។۔؟።։")
_CASE_CLAUSE_END_DEFAULT = frozenset(",;:，；：、—–-၊")

_LEADING_ELLIPSIS_RE = re.compile(
    r'^\s*[“”"‘’\'«»„‟‚‹›\(\[\{（【—–\-―¿¡\s]*(?:…|\.{2,}|\.\s+\.\s+\.|\[\s*(?:…|\.{2,})\s*\]|\(\s*(?:…|\.{2,})\s*\))'
)
_LEADING_FOOTNOTE_INDEX_RE = re.compile(
    r"^\s*(?:\[\s*[0-9A-Za-zԱ-Ֆա-ֆА-Яа-яΑ-Ωα-ω]{1,3}\s*\]|[0-9]{1,3}[\.\)]|[a-zա-ֆ][\.\)])\s+(?=\S)"
)
_OPENING_QUOTE_CHARS = frozenset('“"‘\'«„‟‚‹「『')
_LEADING_NON_WORD_CHARS = '“”"‘’\'«»„‟‚‹›「」『』()[]{}（）【】〔〕—–-―¿¡*• \t\r\n'
_DUTCH_APOSTROPHE_START_RE = re.compile(r"^\s*[“\"«„‘\(\[\s]*['’][stST]\s+([A-ZÀ-ÖØ-Þ])")


def classify_sentence_or_clause_end_for_lang(
    text: str,
    lang_code: str = "",
) -> Tuple[str, str]:
    """
    Language-aware ending punctuation classifier (ignoring trailing closing quotes/brackets):
      - Greek (`GR`): `;` and `;` (`U+037E`) are question marks (`SENT`), while `·` (`U+0387`) / `·` are semicolons (`CLAUSE`).
      - Armenian (`HY`): `։` (`U+0589`) is full stop (`SENT`), while `.` (`U+002E`), `․` (`U+2024`), `՝` (`U+055D`), `,` are `CLAUSE`;
        if an Armenian row has no trailing clause punctuation and contains `՞` (`U+055E`) or `՜` (`U+055C`) in its final clause, treat as `SENT`.
      - Default: `. ? ! …` -> `SENT`, `, ; : —` -> `CLAUSE`.
    """
    eff = normalize_lang_code(lang_code)
    s = (text or "").strip().rstrip(_CASE_CLOSING_WRAPPERS).rstrip()
    if not s:
        return "NONE", ""
    # Strip trailing bracketed footnote markers like `([1])` or `[a]` before checking sentence punctuation if punctuation preceded it,
    # or inside `s` if footnote is at end after punctuation
    s_clean = re.sub(r"\s*(?:\(\[[0-9A-Za-zԱ-Ֆա-ֆ]+\]\)|\[[0-9A-Za-zԱ-Ֆա-ֆ]+\])\s*$", "", s).rstrip(_CASE_CLOSING_WRAPPERS).rstrip()
    if s_clean:
        s = s_clean
    last_ch = s[-1]

    if eff == "GR":
        if last_ch in (".", "!", ";", "\u037E", "?", "…"):
            return "SENT", last_ch
        if last_ch in (",", "\u0387", "\u00B7", ":", "—", "–", "-"):
            return "CLAUSE", last_ch
        return "NONE", ""

    if eff == "HY":
        if last_ch in ("\u0589", "!", "?", "…"):
            return "SENT", last_ch
        if last_ch in (",", ".", "\u2024", "\u055D", ";", ":", "—", "–", "-"):
            return "CLAUSE", last_ch
        # Armenian question (`՞` U+055E) & exclamation (`՜` U+055C) sit on the stressed vowel inside the word, not at the end!
        tail_clause = s.rsplit(",", 1)[-1]
        if "\u055E" in tail_clause:
            return "SENT", "\u055E"
        if "\u055C" in tail_clause:
            return "SENT", "\u055C"
        return "NONE", ""

    if last_ch in _CASE_SENT_END_DEFAULT:
        return "SENT", last_ch
    if last_ch in _CASE_CLAUSE_END_DEFAULT:
        return "CLAUSE", last_ch
    return "NONE", ""


def ends_with_strict_sentence_stop(text: str, lang_code: str = "") -> Tuple[bool, str]:
    """
    Return `(True, punct)` ONLY when `text` ends with a definitive sentence-ending stop
    that requires the next sentence to start with an uppercase letter (excludes trailing ellipsis `…` / `...`
    and common mid-sentence abbreviations like `e.g.`, `i.e.`, `Mr.`, `Dr.`, `vs.`).
    """
    s_raw = (text or "").strip().rstrip(_CASE_CLOSING_WRAPPERS).rstrip()
    if not s_raw:
        return False, ""
    if s_raw.endswith("…") or s_raw.endswith(".."):
        return False, ""
    kind, p = classify_sentence_or_clause_end_for_lang(text, lang_code=lang_code)
    if kind != "SENT" or p == "…":
        return False, ""
    if p == ".":
        m_w = re.search(r"([0-9A-Za-zÀ-ÖØ-öø-ÿĀ-žА-Яа-яЁёЄІЇҐєіїґЂЉЊЋЏђљњћџӨҮөүΑ-Ωα-ωΆ-ώԱ-Ֆա-ֆ\.]+)\.$", s_raw)
        if m_w:
            tok = m_w.group(1)
            if tok.isdigit() or _is_known_abbreviation_before_dot(tok):
                return False, ""
    return True, p


def extract_leading_case_info(text: str, lang_code: str = "") -> Dict[str, Any]:
    """
    Inspect the leading alphabetic token of `text`:
      `{"kind": "LOWER"|"UPPER"|"ELLIPSIS"|"DIGIT"|"NONE", "first_char": str, "first_word": str, "opened_quote": bool}`
    """
    s = (text or "").strip()
    if not s:
        return {"kind": "NONE", "first_char": "", "first_word": "", "opened_quote": False}

    if _LEADING_ELLIPSIS_RE.match(s):
        return {"kind": "ELLIPSIS", "first_char": "…", "first_word": "", "opened_quote": False}

    eff = normalize_lang_code(lang_code)
    if eff == "NL":
        m_nl = _DUTCH_APOSTROPHE_START_RE.match(s)
        if m_nl:
            ch_u = m_nl.group(1)
            return {"kind": "UPPER", "first_char": ch_u, "first_word": ch_u, "opened_quote": any(c in _OPENING_QUOTE_CHARS for c in s[:3])}

    # Skip leading footnote index like `a. The original...` or `ա. Բնագիր...` ONLY when followed by an uppercase sentence start
    m_fn = _LEADING_FOOTNOTE_INDEX_RE.match(s)
    if m_fn:
        rem_after_fn = s[m_fn.end() :].lstrip(_LEADING_NON_WORD_CHARS)
        if rem_after_fn and is_cased_upper(rem_after_fn[0]):
            s = s[m_fn.end() :]

    opened_quote = False
    i = 0
    n = len(s)
    while i < n and s[i] in _LEADING_NON_WORD_CHARS:
        if s[i] in _OPENING_QUOTE_CHARS:
            opened_quote = True
        i += 1

    if i >= n:
        return {"kind": "NONE", "first_char": "", "first_word": "", "opened_quote": opened_quote}

    first_ch = s[i]
    if first_ch.isdigit():
        return {"kind": "DIGIT", "first_char": first_ch, "first_word": "", "opened_quote": opened_quote}

    # Extract full first word
    j = i
    while j < n and (s[j].isalpha() or s[j] in ("'", "’", "-")):
        j += 1
    first_word = s[i:j].strip("'’-") or first_ch

    if is_cased_lower(first_ch):
        return {"kind": "LOWER", "first_char": first_ch, "first_word": first_word, "opened_quote": opened_quote}
    if is_cased_upper(first_ch):
        return {"kind": "UPPER", "first_char": first_ch, "first_word": first_word, "opened_quote": opened_quote}
    return {"kind": "NONE", "first_char": first_ch, "first_word": first_word, "opened_quote": opened_quote}


# Multilingual abbreviations whose trailing `.` does NOT force the next word to be uppercase
_KNOWN_ABBREV_STEMS = frozenset({
    # English / International
    "etc", "vs", "cf", "al", "approx", "ca", "chap", "ch", "vol", "vols", "no", "nos",
    "fig", "figs", "eq", "sec", "art", "arts", "par", "pp", "pg", "ed", "eds", "trans",
    "rev", "st", "mr", "mrs", "ms", "dr", "prof", "jr", "sr", "inc", "ltd", "co", "corp",
    # French / Spanish / Portuguese / Italian / Romanian
    "env", "av", "apr", "fasc", "fév", "janv", "juill", "sept", "oct", "nov", "déc",
    "pág", "págs", "núm", "cap", "caps", "aprox", "ud", "uds", "sra", "srta", "dra", "sto", "sta",
    "ecc", "es", "pag", "pagg", "cfr", "dott", "sig", "sigg", "urm", "nr", "cca", "dl", "dna", "sf",
    # German / Dutch
    "usw", "bzw", "vgl", "ggf", "evtl", "inkl", "exkl", "zzgl", "abs", "sog", "bspw",
    "enz", "bijv", "blz", "dhr", "mevr", "ds",
    # Polish / Slovak / Czech / Croatian / Serbian / Lithuanian / Hungarian
    "itd", "itp", "np", "tj", "tzn", "tzw", "ok", "ul", "św", "mgr", "inż", "str", "rozdz",
    "rys", "pkt", "ust", "poz", "atd", "atď", "apod", "např", "napr", "mj", "roč", "sv",
    "odd", "odst", "písm", "zv", "št", "npr", "sl", "br", "izd",
    "pvz", "tūkst", "mln", "sky", "psl", "žr",
    "stb", "pl", "kb", "uo", "ld", "szerk", "évf", "sz",
    # Indonesian / Tagalog / Vietnamese / Swahili
    "hlm", "dst", "dll", "dsb", "dkk", "tgl", "bln", "thn", "hal", "gng", "atbp", "blg", "mf", "nk",
    # Russian / Ukrainian / Bulgarian / Serbian Cyrillic / Mongolian
    "г", "гг", "в", "вв", "см", "ср", "стр", "рис", "табл", "гл", "разд", "п", "пп",
    "др", "пр", "им", "обл", "ул", "д", "кв", "тыс", "млн", "млрд", "руб", "коп", "мин", "сек",
    "год", "ст", "тис", "мэт", "орч", "зур",
    # Greek / Armenian
    "κλπ", "δηλ", "σελ", "κεφ", "βλ", "πρβλ", "πχ",
    "թ", "եբր", "հմմտ", "էջ",
})


def _is_known_abbreviation_before_dot(token_without_final_dot: str) -> bool:
    t = (token_without_final_dot or "").strip()
    if not t:
        return False
    # Multi-period abbreviation like `e.g`, `i.e`, `v.v`, `т.е`, `т.д`, `κ.λπ`, `κ.ο.κ`, `z.B`, `u.a`, `t.j`
    if "." in t:
        parts = [p for p in t.split(".") if p]
        if parts and all(len(p) <= 4 for p in parts):
            return True
    # Single-letter initial (`A.`, `B.`, `г.`, `թ.`)
    if len(t) == 1 and t.isalpha():
        return True
    return t.lower() in _KNOWN_ABBREV_STEMS


def find_intra_row_lowercase_after_sent_end(
    old_text: str,
    new_text: str,
    lang_code: str = "",
) -> List[str]:
    """
    Scan `new_text` for internal sentence-ending punctuation (`. ? !`, or `;`/`;` in `GR`, or `։` in `HY`)
    followed by whitespace and a lowercase sentence-initial letter (Scenario 4 — blocks replacement).
    Excludes:
      - Ellipses (`...`, `…`)
      - Digits/ordinals before `.` (`5. mája`, `1992. április`, `1.5`)
      - Single-letter initials and multilingual abbreviations (`etc.`, `e.g.`, `v.v.`, `т.д.`, `κ.λπ.`)
      - Quoted question/exclamation followed by lowercase speech-attribution tags (`"Where?" asked he`, `«Куда?» — спросил он`)
      - Pre-existing `<word_before>. <word_after>` abbreviations carried over unchanged from `old_text`
      - Dutch `'s` / `'t` sentence starts (`'s Morgens`).
    """
    s = (new_text or "").strip()
    if not s:
        return []
    eff = normalize_lang_code(lang_code)
    old_s = (old_text or "").strip()

    if eff == "HY":
        # In Armenian, `.` is semicolon/colon (`CLAUSE`, followed by lowercase!); ONLY `։` (U+0589) is full stop!
        sent_pat = re.compile(r"(\u0589)([”\"’'»\)\]]*)(\s+)(\S+)")
    elif eff == "GR":
        sent_pat = re.compile(r"(\.|!|;|\u037E|\?)([”\"’'»\)\]]*)(\s+)(\S+)")
    else:
        sent_pat = re.compile(r"(\.|!|\?)([”\"’'»\)\]]*)(\s+)(\S+)")

    findings: List[str] = []
    for m in sent_pat.finditer(s):
        punct = m.group(1)
        closing_q = m.group(2)
        ws = m.group(3)
        after_start = m.start(4)

        # 1. Exclude multi-dot ellipsis (`...`, `..`) or adjacent `…`
        if punct == ".":
            if (m.start(1) > 0 and s[m.start(1) - 1] in (".", "…")) or (
                m.end(1) < len(s) and s[m.end(1)] in (".", "…")
            ):
                continue

        # 2. Exclude ordinals (`1992. április`, `5. mája`) and abbreviations before `.`
        prev_word = ""
        if punct == ".":
            before_slice = s[: m.start(1)]
            m_prev = re.search(
                r"([0-9A-Za-zÀ-ÖØ-öø-ÿĀ-žА-Яа-яЁёЄІЇҐєіїґЂЉЊЋЏђљњћџӨҮөүΑ-Ωα-ωΆ-ώԱ-Ֆա-ֆ\.]+)$",
                before_slice,
            )
            if m_prev:
                prev_word = m_prev.group(1)
                if prev_word.isdigit() or any(ch.isdigit() for ch in prev_word):
                    continue
                if _is_known_abbreviation_before_dot(prev_word):
                    continue

        # 3. Exclude quoted `?` / `!` / `;(GR)` followed by lowercase dialogue attribution (`"Where?" asked John`, `«Où ?» dit-il`, `«Куда?» — спросил он`)
        tail_sub = s[after_start:]
        if punct in ("?", "!", ";", "\u037E"):
            if any(q in closing_q for q in '”"»’\'') or tail_sub.startswith(("—", "–", "-")):
                continue

        # 4. Inspect the leading token of `tail_sub`
        lead = extract_leading_case_info(tail_sub, lang_code=eff)
        if lead["kind"] != "LOWER":
            continue

        # 5. For `.`, if the exact `<prev_word>.<closing_q> <next_word>` already existed unchanged in `old_text`
        #    and `prev_word` is short (<= 5 chars, likely a local/domain abbreviation), do not falsely block!
        next_w = lead["first_word"]
        if punct == "." and prev_word and len(prev_word) <= 5 and old_s:
            exact_span = f"{prev_word}.{closing_q}{ws}{next_w}"
            alt_span = f"{prev_word}.{closing_q} {next_w}"
            if exact_span in old_s or alt_span in old_s:
                continue

        ctx_left = s[max(0, m.start(1) - 18) : m.end(2)]
        ctx_right = tail_sub[:22]
        findings.append(
            f"句末标点「{punct}」后新句子首字母「{lead['first_char']}」未大写（片段：「{ctx_left} {ctx_right}」）"
        )
    return findings


# ---------------------------------------------------------------------------
# 3. Language-Aware Punctuation Space Protection & Cleaning
# ---------------------------------------------------------------------------

# Default Western/General: remove stray space before `, ; : ! ? )` and single `.` (preserving `...`)
_PUNCT_SPACE_DEFAULT_RE = re.compile(r"[ \t]+([,;:!?，。；：！？،؛؟։]|\.(?!\.))")
# French (`FR`, `HT`): ONLY remove stray space before `,` or single `.` or `)` — NEVER before `; : ! ? » %`!
_PUNCT_SPACE_FRENCH_RE = re.compile(r"[ \t]+([,，。]|\.(?!\.))")
# Hindi / Nepali / Marathi (`HI`, `NE`, `MR`): preserve single space before `:`, strip before `, ; ! ? । ॥`
_PUNCT_SPACE_INDIC_RE = re.compile(r"[ \t]+([,;!?।॥，。；！？]|\.(?!\.))")
# Thai (`TH`): strip space before `: ? ! ) ” ’ — ๆ` (while preserving double spaces AFTER `? !` and between clauses!)
_PUNCT_SPACE_THAI_RE = re.compile(r"[ \t]+([:?!)”’—ๆ])")
# Khmer (`KM`): strip space before `៖ ? ! ) » , ;` and standalone `។` (EXCEPT ` ។ល។` which requires leading space!)
_PUNCT_SPACE_KHMER_RE = re.compile(r"[ \t]+([,;:?!៖)»]|។(?!ល។)|\.(?!\.))")
# Japanese (`JA`): strip ASCII space before Japanese full-width punctuation (preserving U+3000 after `？！`)
_PUNCT_SPACE_JA_RE = re.compile(r"[ \t]+([、。，．：；？！）』」])")

_DOUBLE_ASCII_SPACE_RE = re.compile(r"[ \t]{2,}")
_TRIPLE_ASCII_SPACE_RE = re.compile(r"[ \t]{3,}")


def clean_punct_spaces_for_lang(
    text: str,
    lang_code: str = "",
    preserve_double_spaces: bool = False,
) -> str:
    """
    Language-aware punctuation & whitespace cleaner for cell text during ingestion:
      - Normalizes all NBSP / thin spaces (`U+00A0`, `U+202F`, `U+2009`, `U+2007`, etc.) -> `' '`
        and strips zero-width box/soft-hyphen junk (`U+200B`, `U+00AD`, `U+FEFF`).
      - French (`FR`, `HT`): preserves single space before `; : ! ? » %` and after `«`.
      - Hindi / Nepali / Marathi (`HI`, `NE`, `MR` or Devanagari script): preserves single space before `:`.
      - Thai (`TH` or `preserve_double_spaces=True`): preserves double spaces (`  `), only collapses 3+ spaces -> `  `.
      - Khmer (`KM`): preserves ` ។ល។` leading space while stripping stray spaces before ordinary `។` / `៖`.
      - Japanese (`JA`): preserves full-width space `U+3000` (`　`) after mid-sentence `？` / `！`.
    """
    if not text:
        return ""
    eff_lang = normalize_lang_code(lang_code)
    if not eff_lang:
        eff_lang = detect_lang_from_text_sample(text)

    s = normalize_special_spaces_in_text(text, lang_code=eff_lang, strip_zero_width_junk=True)
    is_thai = preserve_double_spaces or eff_lang == "TH" or bool(_THAI_RE.search(s))

    if is_thai:
        s = _TRIPLE_ASCII_SPACE_RE.sub("  ", s)
        s = _PUNCT_SPACE_THAI_RE.sub(r"\1", s)
        return s

    # Collapse multiple horizontal ASCII spaces/tabs to single space (does NOT touch \n or \u3000)
    s = _DOUBLE_ASCII_SPACE_RE.sub(" ", s)

    if eff_lang in ("FR", "HT"):
        s = _PUNCT_SPACE_FRENCH_RE.sub(r"\1", s)
        # Keep translator's valid French spaces around `; : ! ? « » %` 100% intact!
        return s

    if eff_lang in ("HI", "NE", "MR") or _DEVANAGARI_RE.search(s):
        s = _PUNCT_SPACE_INDIC_RE.sub(r"\1", s)
        return s

    if eff_lang == "KM" or _KHMER_RE.search(s):
        s = _PUNCT_SPACE_KHMER_RE.sub(r"\1", s)
        return s

    if eff_lang == "JA" or _KANA_RE.search(s):
        s = _PUNCT_SPACE_JA_RE.sub(r"\1", s)
        return s

    return _PUNCT_SPACE_DEFAULT_RE.sub(r"\1", s)


# ---------------------------------------------------------------------------
# 4. Built-in 34+ Language Punctuation & Regex Rulebook + Custom Rule Persistence
# ---------------------------------------------------------------------------

def _mk_rule(
    rule_id: str,
    name: str,
    pattern: str,
    description: str,
    case_sensitive: bool = True,
    enabled: bool = True,
    mask_patterns: Optional[List[str]] = None,
    source: str = "builtin",
) -> Dict[str, Any]:
    return {
        "rule_id": rule_id,
        "name": name,
        "pattern": pattern,
        "description": description,
        "case_sensitive": bool(case_sensitive),
        "enabled": bool(enabled),
        "mask_patterns": list(mask_patterns or []),
        "source": source,
    }


def _common_space_rules(allow_double_space: bool = False) -> List[Dict[str, Any]]:
    rules = [
        _mk_rule(
            "COMMON_NBSP_INVISIBLE",
            "不间断空格/窄空格/零宽方框/制表符残留",
            r"[\u00A0\u202F\u2007\u2009\u200A\u200B\uFEFF\u2060\u00AD\t]",
            "检出 ^s 不间断空格(U+00A0)、法语窄空格(U+202F/U+2009)、^x 零宽方框(U+200B)、^- 软连字符(U+00AD)或制表符(^t)",
        ),
        _mk_rule(
            "COMMON_LEAD_TRAIL_SPACE",
            "段首或段尾多余空格",
            r"(?:^[ \t]+|[ \t]+$)",
            "段落开头或段落末尾存在多余半角空格/制表符",
        ),
    ]
    if allow_double_space:
        rules.append(
            _mk_rule(
                "TH_TRIPLE_SPACE",
                "连续3个及以上空格",
                r" {3,}",
                "泰语双空格表示句末停顿，但出现 3 个及以上连续空格属于多余空格",
            )
        )
    else:
        rules.append(
            _mk_rule(
                "COMMON_DOUBLE_SPACE",
                "连续双空格/多空格",
                r" {2,}",
                "正文中存在连续 2 个及以上半角空格",
            )
        )
    return rules


def _build_default_lang_rules_map() -> Dict[str, List[Dict[str, Any]]]:
    """Construct the built-in per-language regex rules distilled from the 34+ official language manuals."""
    m: Dict[str, List[Dict[str, Any]]] = {}

    # 1. French (FR) & Haitian Creole (HT) — 法语整理书籍注意事项-2024.docx
    fr_rules = _common_space_rules() + [
        _mk_rule(
            "FR_MISSING_SPACE_BEFORE_DOUBLE_PUNCT",
            "法语双标点(; ? ! »)前缺少空格",
            r"(?<![\s«(\[?!…])([;!?»])",
            "法语分号(;)、问号(?)、感叹号(!)、右双引号(»)前必须空 1 格（?! / ?… 连用除外）",
        ),
        _mk_rule(
            "FR_MISSING_SPACE_BEFORE_COLON",
            "法语冒号(:)前缺少空格",
            r"(?<![\s(\[\d]):(?!\d)",
            "法语正文冒号(:)前后均需空 1 格（章节数字间的冒号如 11:33 前后不空格）",
        ),
        _mk_rule(
            "FR_MISSING_SPACE_AFTER_OPEN_GUILLEMET",
            "法语左双引号(«)后缺少空格",
            r"«(?![\s»])",
            "法语双引号 « » 内侧前后均需空 1 格（如 « père »）",
        ),
        _mk_rule(
            "FR_SPACE_BEFORE_COMMA_DOT",
            "逗号/句号/右括号前多余空格",
            r" (?:[,)]|\.(?!\.))",
            "法语逗号(,)、句号(.)、右括号())前不能有空格",
            mask_patterns=[r"\[\…\]", r"\(\.\.\.\)"],
        ),
        _mk_rule(
            "FR_CHAPTER_COLON_SPACE",
            "章节数字冒号前后多余空格",
            r"(?:\d+ +:\s*\d+|\d+:\s+\d+)",
            "章节数字间的冒号前后不能有空格（正确如 11:33-34）",
        ),
        _mk_rule(
            "FR_WRONG_QUOTES",
            "错误竖直引号/撇号或德式引号",
            r"[\"'„‟ʺ]",
            "法语书籍应使用 « »、蝌蚪双引号 “” 及弯省音撇 ’，不应出现竖直引号/竖直撇号(' \")",
        ),
        _mk_rule(
            "FR_WRONG_DASH",
            "错误破折号(应使用短破折号 –)",
            r"[—─−‒]",
            "法语破折号应使用 –（前后空 1 格），不应使用长破折号 —",
        ),
        _mk_rule(
            "FR_SEPARATE_ELLIPSIS",
            "分开的三个点省略号(...)",
            r"(?<!\.)\.{3}(?!\.)",
            "法语省略号应使用连体 …（摘选省略用 […]），不应使用三个分开的句点 ...",
        ),
        _mk_rule(
            "FR_PERCENT_NO_SPACE",
            "百分号(%)前缺少空格",
            r"\d%",
            "法语数字与百分号之间应有 1 个空格（如 100 %、0,1 %）",
        ),
        _mk_rule(
            "FR_OPEN_BRACKET_SPACE",
            "前括号/单引号/连字符后多余空格",
            r"[(“‘-] ",
            "法语左括号 (、左单引号 “ / ‘、连字符 - 后不能有空格",
        ),
    ]
    m["FR"] = fr_rules
    m["HT"] = [dict(r, rule_id=r["rule_id"].replace("FR_", "HT_")) for r in fr_rules]

    # 2. Slovak (SK) & Czech (CS) — 斯洛伐克书籍整理注意事项.docx
    sk_rules = _common_space_rules() + [
        _mk_rule(
            "SK_WRONG_QUOTES",
            "错误引号(应为 „ “ 与 ‚ ‘)",
            r"[»«'\"”’]",
            "斯洛伐克语双引号应为 „ “（99下-66上）、单引号为 ‚ ‘，不应使用竖直引号或 ” ’ » «",
        ),
        _mk_rule(
            "SK_WRONG_DASH",
            "错误长破折号(应为 – 前后空格)",
            r"[─―−—]",
            "斯洛伐克语破折号应使用 –（前后加空格），不应使用长破折号 —",
        ),
        _mk_rule(
            "SK_SPACE_BEFORE_PUNCT",
            "标点前多余空格",
            r" [-,;:?!)…“‘]|\s+\.(?!\.)",
            "句号、逗号、分号、冒号、问号、感叹号、后引号 “ ‘、右括号前不能有空格",
        ),
        _mk_rule(
            "SK_SPACE_AFTER_OPEN",
            "前括号/前引号/连字符后多余空格",
            r"[-(„‚] ",
            "前括号 (、前引号 „ ‚、连字符 - 后不能有空格",
        ),
        _mk_rule(
            "SK_MISSING_SPACE_AFTER_PUNCT",
            "标点后缺少空格",
            r"[,;:.?!“‘)][A-Za-zÁ-Žá-ž]",
            "标点符号后紧贴字母缺少空格（排除数字小数点与缩写时请核查）",
            mask_patterns=[r"\d+[.,]\d+"],
        ),
        _mk_rule(
            "SK_SEPARATE_ELLIPSIS",
            "分开的三个点省略号(...)",
            r"(?<!\.)\.{3}(?!\.)",
            "斯洛伐克语省略号应为连续一体的 …",
        ),
        _mk_rule(
            "SK_PERCENT_NO_SPACE",
            "百分号(%)前缺少空格",
            r"\d%",
            "斯洛伐克语百分号与数字中间需空 1 格",
        ),
    ]
    m["SK"] = sk_rules
    m["CS"] = [dict(r, rule_id=r["rule_id"].replace("SK_", "CS_")) for r in sk_rules]

    # 3. Polish (PL) — 波兰语整理书籍注意事项.docx
    m["PL"] = _common_space_rules() + [
        _mk_rule("PL_WRONG_QUOTES", "错误引号(应为 „” 与 »«)", r"[\"“'ˮ‟ʺ‘’]", "波兰语双引号为 „”、单引号为 »«"),
        _mk_rule("PL_WRONG_DASH", "错误破折号(应为 – 前后空格)", r"[—─−]", "波兰语破折号应使用 –（前后加空格）"),
        _mk_rule("PL_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)”«]|\s+\.(?!\.)", "标点与后引号前不能有空格"),
        _mk_rule("PL_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(»„] ", "前括号 (、前引号 „ / » 后不能有空格"),
        _mk_rule("PL_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[.,][”«]", "波兰语逗号、句号应放在引号外面（如 „...”.）"),
        _mk_rule("PL_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\()\.{3}(?!\))", "波兰语省略号应为连体 … 或 (…)"),
        _mk_rule("PL_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "波兰语章节数字冒号后无空格（如 24:23）"),
        _mk_rule("PL_PERCENT_SPACE", "百分号(%)前多余空格", r"\d %", "波兰语百分号前不加空格（如 0,1%、100%）"),
    ]

    # 4. Russian (RU) — 🍒俄语标点+正则表达式.docx
    m["RU"] = _common_space_rules() + [
        _mk_rule("RU_WRONG_QUOTES", "错误引号(应为 «» 与 „“)", r"[\"'‟”‘’]", "俄语双引号应为 «»、单引号为 „“"),
        _mk_rule("RU_CONNECTED_ELLIPSIS", "错误连体省略号(俄语应用分开三点 ...)", r"…", "俄语省略号应使用英文状态三个分开的点 ...（段间省略 <...>）"),
        _mk_rule("RU_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,;:?!)»“]", "标点与后引号 » / “ 前不能有空格"),
        _mk_rule("RU_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(«„] ", "前括号 (、前引号 « / „ 后不能有空格"),
        _mk_rule("RU_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[,.][»“]", "俄语逗号、句号一般放在引号外（如 «...».）", mask_patterns=[r"\.\.\."]),
        _mk_rule("RU_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 1:26）"),
        _mk_rule("RU_PERCENT_NO_SPACE", "百分号(%)前缺少空格", r"\d%", "俄语数字与百分号之间需空 1 格"),
        _mk_rule("RU_FOUR_DOTS", "四个句点(....)", r"\.{4,}", "俄语省略号只有 3 个点 ...（或 ?.. / !..），不应出现 4 个点"),
    ]

    # 5. Ukrainian (UK) — 🔮 【乌克兰】标点+正则.docx
    m["UK"] = _common_space_rules() + [
        _mk_rule("UK_WRONG_QUOTES", "错误竖直引号", r"[‟\"']", "乌克兰语双引号为 «»、单引号为 “”（三层含 ‘ ’），不用竖直引号"),
        _mk_rule("UK_WRONG_DASH", "错误长破折号(应为 –)", r"[—−]", "乌克兰语破折号应使用 –（前后空格），不用长破折号 —"),
        _mk_rule("UK_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "乌克兰语省略号应使用连体 …"),
        _mk_rule("UK_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,;:?!)»”’]|\s+\.(?!\.)", "标点与后引号前不能有空格"),
        _mk_rule("UK_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(«“‘] ", "前括号、前引号 « / “ / ‘ 后不能有空格"),
        _mk_rule("UK_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[.,][»”]", "乌克兰语逗号、句号应放在引号外面"),
        _mk_rule("UK_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 1:26）"),
        _mk_rule("UK_PERCENT_NO_SPACE", "百分号(%)前缺少空格", r"\d%", "乌克兰语百分号前需空 1 格（如 100 %）"),
    ]

    # 6. Bulgarian (BG) — 保加利亚语标点-持续更新.docx
    m["BG"] = _common_space_rules() + [
        _mk_rule("BG_WRONG_QUOTES", "错误引号(保语应用 „“)", r"[«»”'\"]", "保加利亚语统一使用 „“（双套双），不用 «» 或竖直引号"),
        _mk_rule("BG_WRONG_DASH", "错误短破折号(保语应用 — 前后空格)", r"(?<=\s)–(?=\s)|[─―−]", "保加利亚语正文破折号应为长破折号 —（前后空 1 格）"),
        _mk_rule("BG_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "保加利亚语省略号应为连体 …（摘选省略用 […]）"),
        _mk_rule("BG_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,;:?!)“]|\s+\.(?!\.)", "标点与后引号 “ 前不能有空格"),
        _mk_rule("BG_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(„] ", "前括号 (、前引号 „、连字符 - 后不能有空格"),
        _mk_rule("BG_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[.,]“", "保加利亚语逗号、句号应放在后引号 “ 外面"),
        _mk_rule("BG_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 1:26）"),
    ]

    # 7. Serbian (SR) & Croatian (HR) & Slovenian (SL)
    sr_hr_rules = _common_space_rules() + [
        _mk_rule("SH_WRONG_QUOTES", "错误引号(应为 „”)", r"[«»“'\"‘‟]", "塞语/克罗地亚语双引号应使用 „”，不用竖直引号或 «»"),
        _mk_rule("SH_WRONG_DASH", "错误长破折号(应为 – 前后空格)", r"[─―−—]", "塞语/克罗地亚语破折号应使用 –（前后加空格）"),
        _mk_rule("SH_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\()\.{3}(?!\))", "省略号应为连体 … 或 (…)"),
        _mk_rule("SH_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,;:?!)…”’]|\s+\.(?!\.)", "标点与后引号前不能有空格"),
        _mk_rule("SH_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(„‚] ", "前括号、前引号、连字符后不能有空格"),
        _mk_rule("SH_COMMA_INSIDE_QUOTE", "逗号误放引号内", r",[”’]", "逗号应放在引号外面"),
    ]
    m["SR"] = [dict(r, rule_id=r["rule_id"].replace("SH_", "SR_")) for r in sr_hr_rules]
    m["HR"] = [dict(r, rule_id=r["rule_id"].replace("SH_", "HR_")) for r in sr_hr_rules]
    m["SL"] = [dict(r, rule_id=r["rule_id"].replace("SH_", "SL_")) for r in sr_hr_rules]

    # 8. Romanian (RO) — ☘️罗语整理书籍注意事项（标点&正则）-新版.docx
    m["RO"] = _common_space_rules() + [
        _mk_rule("RO_WRONG_QUOTES", "错误引号(应为 „” 与 «»)", r"[\"“'ˮ‟ʺ‘’]", "罗语双引号为 „”、单引号为 «»"),
        _mk_rule("RO_WRONG_DASH", "错误长破折号(应为 – 前后空格)", r"[─−―‒—]", "罗语破折号应使用 –（前后空 1 格）"),
        _mk_rule("RO_OLD_CEDILLA", "旧版软音符字母(ş/ţ 应替换为 ș/ț)", r"[şţŞŢ]", "罗语规范字母应使用下逗号 ș ț Ș Ț，不应使用旧版软音符 ş ţ"),
        _mk_rule("RO_SPACE_BEFORE_PUNCT", "标点/百分号前多余空格", r" [-,;:?!)…”»%]|\s+\.(?!\.)", "罗语标点、后引号与百分号(%)前不能有空格"),
        _mk_rule("RO_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(„«] ", "前括号、前引号 „ / «、连字符后不能有空格"),
        _mk_rule("RO_COMMA_INSIDE_QUOTE", "逗号误放引号内", r",[”»]", "罗语逗号应放在引号外面"),
        _mk_rule("RO_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "罗语省略号应为连体 … 或 […]"),
        _mk_rule("RO_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 1:26）"),
    ]

    # 9. Hungarian / Magyar (HU) — 马扎尔语书籍整理注意事项.docx
    m["HU"] = _common_space_rules() + [
        _mk_rule("HU_WRONG_QUOTES", "错误引号(应为 „” 与 »«)", r"[\"“'ˮ‟]", "马扎尔语双引号为 „”、单引号为 »«（三层用 ’）"),
        _mk_rule("HU_WRONG_DASH_ELLIPSIS", "错误长破折号或连体省略号(应为 – 与 ...)", r"[─―−—…]", "马扎尔语破折号用 –，省略号用独立的三个点 ... 或 [...]"),
        _mk_rule("HU_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)”«]", "标点与后引号 ” / « 前不能有空格"),
        _mk_rule("HU_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(»„] ", "前括号 (、前引号 „ / » 后不能有空格"),
        _mk_rule("HU_COMMA_INSIDE_QUOTE", "逗号误放引号内", r",[”«]", "马扎尔语逗号应放在引号外面"),
        _mk_rule("HU_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 1:26）"),
    ]

    # 10. German (DE) — 德语标点符号使用.docx
    m["DE"] = _common_space_rules() + [
        _mk_rule("DE_WRONG_QUOTES", "错误引号(应为 „“ 与 ‚‘)", r"[«»”'\"]", "德语双引号为 „“、单引号为 ‚‘"),
        _mk_rule("DE_WRONG_DASH", "错误长破折号(应为 – 前后空格)", r"[—−]", "德语破折号应使用 –（前后加空格）"),
        _mk_rule("DE_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "德语省略号应为连体 …"),
        _mk_rule("DE_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)“‘]|\s+\.(?!\.)", "标点与后引号 “ / ‘ 前不能有空格"),
        _mk_rule("DE_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(„‚] ", "前括号 (、前引号 „ / ‚ 后不能有空格"),
        _mk_rule("DE_COMMA_INSIDE_QUOTE", "逗号误放引号内", r",[“‘]", "德语逗号应放在后引号外面（如 „...“, sagte er）"),
        _mk_rule("DE_PERCENT_NO_SPACE", "百分号(%)前缺少空格", r"\d%", "德语数字与百分号之间需加空格"),
    ]

    # 11. Portuguese (PT) — 🍇葡语标点文档-2026.docx
    m["PT"] = _common_space_rules() + [
        _mk_rule("PT_WRONG_QUOTES", "错误竖直引号或角引号", r"[‟\"'«»]", "葡语书籍应使用蝌蚪引号 “” 与 ‘’"),
        _mk_rule("PT_WRONG_DASH", "错误短破折号(葡语应用长破折号 — 前后空格)", r"(?<=\s)–(?=\s)|[─−]", "葡语正文破折号应为长破折号 —（前后空格）"),
        _mk_rule("PT_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "葡语省略号应为连体 …（段间省略用 […]）"),
        _mk_rule("PT_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,;:?!)”’]|\s+\.(?!\.)", "葡语标点前不能有空格"),
        _mk_rule("PT_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(“‘] ", "前括号、前引号、连字符后不能有空格"),
        _mk_rule("PT_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 24:23-24）"),
        _mk_rule("PT_PERCENT_SPACE", "百分号(%)前多余空格", r"\d %", "葡语数字连着百分号无空格"),
    ]

    # 12. Spanish (ES) — ☘️西语书籍整理注意事项☘️【NEW-20241125】.docx
    m["ES"] = _common_space_rules() + [
        _mk_rule("ES_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'»«„‟ʺ]", "西语书籍应使用蝌蚪引号 “” 与 ‘’"),
        _mk_rule("ES_WRONG_DASH", "错误短破折号(西语应用长破折号 —)", r"(?<=\s)–(?=\s)|[─−―]", "西语破折号应使用长破折号 —"),
        _mk_rule("ES_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "西语省略号应为连体 …（摘选省略用 […]）"),
        _mk_rule("ES_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)”’]|\s+\.(?!\.)", "西语结尾标点前不能有空格"),
        _mk_rule("ES_SPACE_AFTER_OPEN", "前问号/前叹号/前括号/前引号后多余空格", r"[¿¡(“‘] ", "西语 ¿ ¡ ( “ ‘ 后不能有空格"),
        _mk_rule("ES_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[.,][”’]", "西语逗号与句号应放在引号后面（如 “texto”.）"),
        _mk_rule("ES_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 24:23）"),
    ]

    # 13. Italian (IT) — 意语标点符号&正则表达式.docx
    m["IT"] = _common_space_rules() + [
        _mk_rule("IT_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'ˮ‟«»]", "意语书籍统一使用蝌蚪引号 “” 与 ‘’（撇号用 ’）"),
        _mk_rule("IT_WRONG_DASH", "错误长破折号(意语应用 – 前后空格)", r"[─―−—]", "意语破折号应使用 –（前后各 1 个空格），不用 —"),
        _mk_rule("IT_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\[)\.{3}(?!\])", "意语原文省略号应为连体 …（引用省略用 […]）"),
        _mk_rule("IT_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,;:?!)”’]|\s+\.(?!\.)", "意语标点前不能有空格", mask_patterns=[r"\b(?:po|da|va|fa|di|sta|be)’ "]),
        _mk_rule("IT_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(“‘] ", "前括号、前引号、连字符后不能有空格"),
        _mk_rule("IT_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[.,][”’]", "意语逗号和句号一般放在引号外面", mask_patterns=[r"[A-Za-zÀ-ÿ]’"]),
        _mk_rule("IT_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 1:2）"),
    ]

    # 14. Dutch (NL) — 荷兰语标点符号 20260526更新 .docx
    m["NL"] = _common_space_rules() + [
        _mk_rule("NL_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'»«„‟ʺ]", "荷兰语书籍应使用蝌蚪引号 “” 与 ‘’"),
        _mk_rule("NL_WRONG_DASH", "错误长破折号(荷兰语标准应用 – 前后空格)", r"[─―−—]", "荷兰语标准破折号为 –（前后空 1 格）"),
        _mk_rule("NL_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "荷兰语省略号应为连体 … 或 […]"),
        _mk_rule(
            "NL_SPACE_BEFORE_PUNCT",
            "标点/百分号前多余空格",
            r" [,;:?!)”’%]|\s+\.(?!\.)",
            "荷兰语标点与百分号前不加空格（排除 ’s / ’t 缩写）",
            mask_patterns=[r" ’(?:s|t)\b"],
        ),
        _mk_rule("NL_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(“‘] ", "前括号 (、前引号 “ / ‘ 后不能有空格"),
        _mk_rule("NL_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 7:22）"),
    ]

    # 15. Greek (GR / EL) — 希腊语 标点符号.docx
    m["GR"] = _common_space_rules() + [
        _mk_rule("GR_WRONG_QUOTES", "错误竖直引号", r"[\"'ˮ‟ʺ]", "希腊语书籍双引号用 «»、单引号用 “”（三层 ‘’）"),
        _mk_rule("GR_WRONG_DASH", "错误短破折号(希腊语应用长破折号 —)", r"[–─−‒]", "希腊语破折号应使用长破折号 —"),
        _mk_rule("GR_ENGLISH_QUESTION", "误用英文问号(?)", r"\?", "希腊语问号应为 ;（英文分号形状），不应出现英文问号 ?"),
        _mk_rule("GR_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "希腊语省略号应为连体 …（引用省略用 […]）"),
        _mk_rule("GR_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[.,][»”]", "希腊语句号与逗号应放在引号外（如 «...».）"),
        _mk_rule("GR_EXTRA_DOT_AFTER_QUOTE", "问号/叹号+引号后多余句点", r"[;!»][»”]\.", "希腊语引号内以问号(;)或叹号(!)结尾时引号外不再加句点"),
        _mk_rule("GR_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [.,;:·»\-\!\)”]", "希腊语标点与右引号前不能有空格"),
        _mk_rule("GR_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[(“«‘-] ", "前括号、前引号 « / “、连字符后不能有空格"),
        _mk_rule("GR_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格（如 17:24-25）"),
    ]

    # 16. Hindi (HI) & Marathi (MR) — HI 印地语书籍整理注意事项.docx
    hi_rules = _common_space_rules() + [
        _mk_rule("HI_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'«»„]", "印地语书籍应使用蝌蚪引号 “” 与 ‘’"),
        _mk_rule("HI_WRONG_DASH", "错误短破折号(印地语应用 — 前后无空格)", r"[–─−―]", "印地语破折号应使用 —（前后无空格）"),
        _mk_rule("HI_CONNECTED_ELLIPSIS", "错误连体省略号(印地语应用分开三点 ...)", r"…", "印地语省略号是三个分开的点 ...（段间 12 个点）"),
        _mk_rule("HI_SPACE_BEFORE_PUNCT", "标点/破折号前多余空格(冒号除外)", r" [-,।;?!)”’–—]", "印地语除句中冒号( : )外，句号(।)、逗号、问号、叹号、破折号前无空格"),
        _mk_rule("HI_DASH_AFTER_SPACE", "连字符/破折号后多余空格", r"[-–—] ", "印地语连字符与破折号前后均无空格"),
        _mk_rule("HI_PUNCT_OUTSIDE_QUOTE", "句号(।)/逗号误放引号外", r"[”’][,।]", "印地语逗号与句号(।)应放在引号里面"),
        _mk_rule("HI_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": [0-9०-९]", "章节数字间的冒号后无空格"),
    ]
    m["HI"] = hi_rules
    m["MR"] = [dict(r, rule_id=r["rule_id"].replace("HI_", "MR_")) for r in hi_rules]

    # 17. Nepali (NE) — 尼泊尔语书籍整理注意事项.docx
    m["NE"] = _common_space_rules() + [
        _mk_rule("NE_WRONG_QUOTES", "错误竖直引号或角引号", r"[«»'\"‟ˮ]", "尼泊尔语书籍应使用蝌蚪引号 “” 与 ‘’"),
        _mk_rule("NE_WRONG_DASH", "错误短破折号(应为 — 前后无空格)", r"[–─−]", "尼泊尔语破折号应使用 —（前后无空格）"),
        _mk_rule("NE_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "尼泊尔语省略号与英文一致，使用连体 …"),
        _mk_rule("NE_SPACE_BEFORE_PUNCT", "标点/破折号前多余空格(冒号除外)", r" [-,।;?!)”’–—]", "句号(।)、逗号、问号、叹号、破折号前无空格"),
        _mk_rule("NE_DASH_OPEN_AFTER_SPACE", "前括号/前引号/破折号后多余空格", r"[-–—(“‘] ", "前括号、前引号、连字符、破折号后无空格"),
        _mk_rule("NE_PUNCT_OUTSIDE_QUOTE", "句号(।)/逗号误放引号外", r"[”’][,।]", "尼泊尔语逗号与句号(।)应放在引号里面"),
        _mk_rule("NE_UNNORMALIZED_PARAMESHWAR", "परमेश्वर 未统一为带连字形式 परमेश्‍वर", r"परमेश्वर", "按尼泊尔语规范建议统一替换为 परमेश्‍वर（含 ZWJ）"),
    ]

    # 18. Thai (TH) — Thai 泰语标点正则文档.docx
    m["TH"] = _common_space_rules(allow_double_space=True) + [
        _mk_rule("TH_WRONG_QUOTES", "错误竖直引号或角引号", r"[«»'\"‟ˮ]", "泰语应使用蝌蚪形引号 “” 与 ‘’"),
        _mk_rule("TH_WRONG_DASH", "错误短破折号", r"[─―−=–]", "泰语破折号应与英文一致使用 —（前后不空格）"),
        _mk_rule("TH_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "泰语省略号应为连体 …"),
        _mk_rule("TH_SPACE_BEFORE_PUNCT", "标点或 ๆ 前多余空格", r" [-:?!)”’—ๆ]", "泰语 : ? ! ) ” ’ — 及 ๆ 前不需要空格"),
        _mk_rule("TH_SPACE_AFTER_OPEN", "前括号/前引号/破折号后多余空格", r"[-(“‘—] ", "泰语前括号、前引号、连字符、破折号后不加空格"),
        _mk_rule("TH_CHAPTER_COLON_SPACE", "章节数字冒号前后多余空格", r"(?:: \d|\d :)", "章节数字冒号前后无空格"),
    ]

    # 19. Myanmar / Burmese (MY) — ☘️缅语书籍整理注意事项☘️【NEW-20241125】.docx
    m["MY"] = _common_space_rules() + [
        _mk_rule("MY_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'»«„]", "缅甸语应使用蝌蚪引号 “” 与 ‘’"),
        _mk_rule("MY_CONNECTED_ELLIPSIS", "错误连体省略号或西文问号/叹号/分号", r"[…?!;]", "缅甸语省略号为分开的三个点 ...（前后无空格），正文不用西文 ? ! ;"),
        _mk_rule("MY_SPACE_BEFORE_PUNCT", "句号(။)/逗号(၊)/后引号/省略号前多余空格", r" (?:[၊:။’”)]|\.{3})", "缅甸语 ၊ ။ 后引号、右括号及省略号 ... 前无空格"),
        _mk_rule("MY_SPACE_AFTER_OPEN", "前括号/前引号/省略号后多余空格", r"(?:[(“]|\.{3}) ", "缅甸语前括号、前引号及省略号 ... 后无空格"),
        _mk_rule("MY_PUNCT_OUTSIDE_QUOTE", "句号(။)/逗号(၊)在引号外", r"[”’)][၊။]", "缅甸语句号 ။ 一般放在引号内（特殊摘自除外，请核查）"),
        _mk_rule("MY_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": [0-9၀-၉]", "缅甸语章节数字冒号后无空格（如 ၁:၂၆）"),
    ]

    # 20. Khmer (KM) — 高棉语-标点文档.docx
    m["KM"] = _common_space_rules() + [
        _mk_rule("KM_WRONG_QUOTES", "错误竖直引号", r"[\"'„]", "高棉语双引号用 «»、单引号用 “”"),
        _mk_rule("KM_FORBIDDEN_DASH", "误用破折号(高棉语无破折号)", r"[—–]", "高棉语没有破折号（应改为空格、冒号 ៖ 或括号）"),
        _mk_rule("KM_CONNECTED_ELLIPSIS", "错误连体省略号(高棉语应用分开三点 ...)", r"…", "高棉语省略号为分开的三个点 ..."),
        _mk_rule("KM_ASCII_COMMA", "高棉文中间误用逗号(,)", r"[\u1780-\u17FF]\s*,\s*[\u1780-\u17FF]", "高棉语没有逗号，停顿用空格表示"),
        _mk_rule("KM_PERIOD_INSIDE_QUOTE", "句号(។)误放双引号内", r"។»", "高棉语句号 ។ 应放在双引号 » 外面"),
        _mk_rule("KM_SPACE_BEFORE_PUNCT", "句号(។)/冒号(៖)前多余空格", r" (?:[៖?!)»]|។(?!ល។))", "高棉语 ។ 与 ៖ 前无空格（។ល។ 除外）"),
        _mk_rule("KM_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(«] ", "前括号 (、前双引号 «、连字符 - 后无空格"),
    ]

    # 21. Lao (LO) — 🇱🇦 老挝语书籍整理注意事项.docx
    m["LO"] = _common_space_rules() + [
        _mk_rule("LO_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'«»„]", "老挝语应使用蝌蚪形引号 “” 与 ‘’"),
        _mk_rule("LO_FORBIDDEN_DASH_ELLIPSIS", "误用破折号或连体省略号", r"[–—…]", "老挝语无破折号，且省略号应使用独立的三个点 ..."),
        _mk_rule("LO_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)”’]|\s+\.(?!\.)", "老挝语标点前无空格"),
        _mk_rule("LO_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(“‘] ", "前括号、前引号、连字符后无空格"),
        _mk_rule("LO_PUNCT_INSIDE_QUOTE", "逗号/句号误放引号内", r"[,.][”’]", "老挝语逗号和句号必须放在引号外面", mask_patterns=[r"\.\.\."]),
        _mk_rule("LO_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格"),
    ]

    # 22. Vietnamese (VI) — 📕越南语整理书籍注意事项（标点&正则）-新.docx
    m["VI"] = _common_space_rules() + [
        _mk_rule("VI_WRONG_QUOTES", "错误竖直引号或角引号", r"[«»'\"‟ˮ]", "越南语书籍应使用蝌蚪形引号 “” 与 ‘’"),
        _mk_rule("VI_WRONG_DASH", "错误长破折号(越南语应用 – 前后空格)", r"[─―−—]", "越南语破折号应使用 –（前后空 1 格）"),
        _mk_rule("VI_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\()\.{3}(?!\))", "越南语省略号应为连体 …（段间省略 (…)）", mask_patterns=[r"v\.v\.{2,3}"]),
        _mk_rule("VI_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)”’]|\s+\.(?!\.)", "越南语标点前不能有空格"),
        _mk_rule("VI_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(“‘] ", "前括号 (、前引号 “ / ‘ 后不能有空格"),
        _mk_rule("VI_PUNCT_INSIDE_QUOTE", "句号/逗号误放引号内", r"[.,][”’]", "越南语句号、逗号应放在引号外"),
    ]

    # 23. Indonesian (ID) & Malay (MS) — 🎀【印尼语】书籍整理注意事项.docx
    id_rules = _common_space_rules() + [
        _mk_rule("ID_WRONG_QUOTES", "错误竖直引号或角引号", r"[«»'\"‟ˮ]", "印尼语定稿书籍应使用蝌蚪形引号 “” 与 ‘’"),
        _mk_rule("ID_WRONG_DASH", "错误短破折号(应为 — 前后无空格)", r"[─−–―]", "印尼语破折号应使用 —（前后无空格；数字范围除外请核查）", mask_patterns=[r"\d–\d"]),
        _mk_rule("ID_CONNECTED_ELLIPSIS", "错误连体省略号(印尼语应用分开三点 ...)", r"…", "印尼语省略号应使用三个分开的点 ...（且与前词空 1 格）"),
        _mk_rule("ID_SPACE_BEFORE_PUNCT", "标点前多余空格(省略号除外)", r" [,;:?!)”’—]|\s+\.(?!\.)", "标点与破折号前不能有空格（... 前需保留空格）"),
        _mk_rule("ID_SPACE_AFTER_OPEN", "前括号/前引号/破折号后多余空格", r"[-(“‘—] ", "前括号、前引号、连字符、破折号后无空格"),
        _mk_rule("ID_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格"),
    ]
    m["ID"] = id_rules
    m["MS"] = [dict(r, rule_id=r["rule_id"].replace("ID_", "MS_")) for r in id_rules]

    # 24. Tagalog / Filipino (TL), Hmong (HMN), Swahili (SW)
    tl_like_rules = _common_space_rules() + [
        _mk_rule("TL_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'„‟ʺ»«]", "书籍应使用蝌蚪形引号 “” 与 ‘’"),
        _mk_rule("TL_WRONG_DASH", "错误短破折号(应为 — 前后无空格)", r"[―─−‒]", "破折号应使用 —（前后无空格）"),
        _mk_rule("TL_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "省略号应为连体 …"),
        _mk_rule("TL_SPACE_BEFORE_PUNCT", "标点/破折号前多余空格", r" [-,;:?!—)”’–]|\s+\.(?!\.)", "标点前无空格"),
        _mk_rule("TL_SPACE_AFTER_OPEN", "前括号/前引号/破折号后多余空格", r"[-—–(“‘] ", "前括号、前引号、连字符、破折号后无空格"),
        _mk_rule("TL_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格"),
    ]
    m["TL"] = tl_like_rules
    m["HMN"] = [dict(r, rule_id=r["rule_id"].replace("TL_", "HMN_")) for r in tl_like_rules]
    m["SW"] = [dict(r, rule_id=r["rule_id"].replace("TL_", "SW_")) for r in tl_like_rules]

    # 25. Arabic (AR) & Persian (FA) & Urdu (UR) — 阿拉伯语 标点+正则表达式 2022.docx
    ar_rules = _common_space_rules() + [
        _mk_rule("AR_WRONG_QUOTES", "错误蝌蚪引号/角引号/单引号(阿语统一用竖直双引号 \")", r"[«»“”ˮ‟ʺ‘’]", "阿拉伯语不用单引号与蝌蚪引号，统一使用竖直双引号 \""),
        _mk_rule("AR_WRONG_DASH", "错误长破折号(阿语应用 – 前后空格)", r"[−‒─—―]", "阿拉伯语破折号应使用 –（前后有空格）"),
        _mk_rule("AR_CONNECTED_ELLIPSIS", "错误连体省略号(阿语应用分开三点 ...)", r"…", "阿拉伯语省略号是三个独立的点 ..."),
        _mk_rule("AR_LATIN_COMMA_SEMI_Q", "阿文中间误用英文逗号/分号/问号", r"[\u0600-\u06FF]\s*[,;?]", "阿拉伯语应使用阿文逗号(،)、分号(؛)、问号(؟)"),
        _mk_rule("AR_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [،؛:؟!)]|\s+\.(?!\.)", "阿拉伯语标点前无空格"),
        _mk_rule("AR_CHAPTER_COLON_NO_SPACE", "阿语章节数字冒号后缺少空格", r"(?<=[\u0600-\u06FF]\s\d):(?=\d)|(?<=\d):(?=\d)", "阿语出处冒号后需加 1 个空格（如 11: 45）", enabled=False),
    ]
    m["AR"] = ar_rules
    m["FA"] = [dict(r, rule_id=r["rule_id"].replace("AR_", "FA_")) for r in ar_rules[:5]]
    m["UR"] = [dict(r, rule_id=r["rule_id"].replace("AR_", "UR_")) for r in ar_rules[:5]]

    # 26. Hebrew (HE) — 希伯来语标点+正则.docx
    m["HE"] = _common_space_rules() + [
        _mk_rule("HE_WRONG_QUOTES_DASH_ELLIPSIS", "错误蝌蚪引号/长破折号/连体省略号", r"[─−―—…“”‘’״«»]", "希伯来语使用竖直引号 \" / '、短破折号 –（两端空格）及分开三点 ..."),
        _mk_rule("HE_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)]|\s+\.(?!\.)", "标点前无空格"),
    ]

    # 27. Korean (KO) — 韩语标点文档+正则表达式 202410新版.docx
    m["KO"] = _common_space_rules() + [
        _mk_rule("KO_WRONG_QUOTES_DASH", "错误竖直引号或西文连字符/连接号", r"[\"'«»„–]", "韩语使用『』、“”、‘’、≪≫、＜＞、破折号 ―(前后空1格)与波浪线 ~"),
        _mk_rule("KO_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "韩语省略号应使用连体 …（段间 ……）"),
        _mk_rule("KO_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)’”』≫＞~]|\s+\.(?!\.)", "句号、逗号、问号、叹号、后引号、波浪号前无空格"),
        _mk_rule("KO_SPACE_AFTER_OPEN", "前引号/前括号/波浪号后多余空格", r"[‘“~(<『≪＜] ", "前引号、前括号、波浪号后无空格"),
        _mk_rule("KO_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "韩语章节数字冒号前后不空格（如 1:26）"),
    ]

    # 28. Japanese (JA) — 日语标点符号&正则表达式.docx
    m["JA"] = _common_space_rules() + [
        _mk_rule("JA_HALFWIDTH_PUNCT", "误用半角标点或西文引号/破折号", r"[,;?!()—–\"'“”‘’]", "日语除序号点(.)和章节冒号(:)外，标点与括号应使用全角，引号用「」『』，破折号用 ――"),
        _mk_rule("JA_SPACE_BEFORE_PUNCT", "日文标点前多余空格", r"[ 　]+[-、。：？！――）』」]", "日语标点前不能有半角或全角空格"),
        _mk_rule("JA_SPACE_AFTER_PUNCT", "日文句逗/引号后多余空格(？！除外)", r"[、。）』」――：][ 　]", "日语除句中 ？！ 后加全角空格外，其余标点后不加空格"),
        _mk_rule("JA_Q_EXCLAIM_NO_FULLSPACE", "句中 ？！ 后未空全角空格", r"[？！](?![」』）……？！　\s]|$)", "日语问号/感叹号在句中时，后面应空一格全角空格(　)"),
        _mk_rule("JA_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格"),
    ]

    # 29. Mongolian (MN) — 🍋 蒙语标点符号.docx
    m["MN"] = _common_space_rules() + [
        _mk_rule("MN_WRONG_QUOTES", "错误竖直引号或角引号", r"[\"'«»„]", "蒙语使用蝌蚪型引号 “” 与 ‘’"),
        _mk_rule("MN_WRONG_DASH", "错误破折号", r"[─−―]", "蒙语破折号使用 —（前后无空格），章节/数字范围用 –（两端无空格）"),
        _mk_rule("MN_SEPARATE_ELLIPSIS", "分开的三个点省略号(...)", r"(?<!\.)\.{3}(?!\.)", "蒙语省略号为连体 …（段间省略为 9 个 …）"),
        _mk_rule("MN_SPACE_BEFORE_PUNCT", "标点/破折号前多余空格", r" [-,;:?!—)”’–]|\s+\.(?!\.)", "标点与破折号前无空格"),
        _mk_rule("MN_SPACE_AFTER_OPEN", "破折号/连字符/前括号/前引号后多余空格", r"[-—–(“‘] ", "破折号、连字符、前括号、前引号后无空格"),
    ]

    # 30. Armenian (HY) — 亚美尼亚语  标点文档.docx
    m["HY"] = _common_space_rules() + [
        _mk_rule("HY_WRONG_QUOTES", "错误引号(亚美尼亚语统一用 «»)", r"[‟\"'“”‘’„‚`]", "亚美尼亚语单双引号统一使用 «»"),
        _mk_rule("HY_WRONG_DASH", "错误破折号", r"[─−]", "亚美尼亚语句中破折号使用 —（前后空格），数字范围用 –（无空格）"),
        _mk_rule("HY_ASCII_COLON_AS_PERIOD", "亚美尼亚文后误用英文冒号(:)代替句号(։)", r"[\u0531-\u0587]:", "亚美尼亚语句号应为 ։ (U+0589)，仅章节数字间使用英文冒号 :"),
        _mk_rule("HY_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,.՞՜)»~։]", "亚美尼亚语标点与右引号 » 前无空格"),
        _mk_rule("HY_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-~(«] ", "前括号 (、前引号 «、连字符 - 后无空格"),
    ]

    # 31. Georgian (KA) — 格鲁吉亚语整理书籍注意事项.docx
    m["KA"] = _common_space_rules() + [
        _mk_rule("KA_WRONG_QUOTES", "错误竖直引号", r"[\"'‘’]", "格鲁吉亚语双引号用 „ “、单引号用 «»"),
        _mk_rule("KA_WRONG_DASH", "错误短破折号(应为 — 前后空格)", r"[―─−‒]", "格鲁吉亚语破折号使用 —（前后空 1 格）"),
        _mk_rule("KA_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [-,;:?!)…“»]|\s+\.(?!\.)", "格鲁吉亚语标点前无空格"),
        _mk_rule("KA_SPACE_AFTER_OPEN", "前括号/前引号/连字符后多余空格", r"[-(„«] ", "前括号、前引号、连字符后无空格"),
    ]

    # 32. Tamil (TA), Bengali (BN), Punjabi (PA), Telugu (TE), Amharic (AM), Lithuanian (LT), Swedish (SV), Turkish (TR), English (EN)
    generic_west = _common_space_rules() + [
        _mk_rule("GEN_WRONG_STRAIGHT_QUOTES", "竖直引号/撇号残留", r"[\"']", "书籍正文通常应使用弯引号 “” / ‘’ 而非竖直引号 \" / '"),
        _mk_rule("GEN_SPACE_BEFORE_PUNCT", "标点前多余空格", r" [,;:?!)]|\s+\.(?!\.)", "句逗等标点前不应有空格"),
        _mk_rule("GEN_SPACE_AFTER_OPEN", "前括号/前引号后多余空格", r"[(“‘] ", "前括号、前引号后不应有空格"),
        _mk_rule("GEN_CHAPTER_COLON_SPACE", "章节数字冒号后多余空格", r": \d", "章节数字冒号后无空格"),
    ]
    for c_gen in ("TA", "BN", "PA", "TE", "AM", "LT", "SV", "TR", "EN"):
        m[c_gen] = [dict(r, rule_id=r["rule_id"].replace("GEN_", f"{c_gen}_")) for r in generic_west]

    return m


BUILTIN_LANG_REGEX_RULES: Dict[str, List[Dict[str, Any]]] = _build_default_lang_rules_map()


def get_punct_rules_file() -> Path:
    """Return path to persistent user-customizable `punct_regex_rules.json`."""
    return get_app_base_dir() / "punct_regex_rules.json"


def load_all_punct_regex_rules() -> Dict[str, List[Dict[str, Any]]]:
    """
    Load merged per-language regex rules: starts with `BUILTIN_LANG_REGEX_RULES`, then overlays
    any user customizations / imported `.docx` regex rules stored in `punct_regex_rules.json`.
    """
    merged: Dict[str, List[Dict[str, Any]]] = {
        k: [dict(r) for r in v] for k, v in BUILTIN_LANG_REGEX_RULES.items()
    }
    cfg_p = get_punct_rules_file()
    if not cfg_p.is_file():
        return merged
    try:
        raw = json.loads(cfg_p.read_text(encoding="utf-8"))
        langs_obj = raw.get("languages", raw) if isinstance(raw, dict) else {}
        if isinstance(langs_obj, dict):
            for k, rlist in langs_obj.items():
                code = normalize_lang_code(k) or str(k).strip().upper()
                if not code or not isinstance(rlist, list):
                    continue
                cleaned_list: List[Dict[str, Any]] = []
                for idx, it in enumerate(rlist):
                    if not isinstance(it, dict):
                        continue
                    pat = str(it.get("pattern", ""))
                    if not pat:
                        continue
                    try:
                        re.compile(pat)
                    except re.error:
                        continue
                    cleaned_list.append({
                        "rule_id": str(it.get("rule_id") or f"{code}_USR_{idx + 1}"),
                        "name": str(it.get("name") or f"自定义规则 #{idx + 1}"),
                        "pattern": pat,
                        "description": str(it.get("description") or ""),
                        "case_sensitive": bool(it.get("case_sensitive", True)),
                        "enabled": bool(it.get("enabled", True)),
                        "mask_patterns": [str(x) for x in (it.get("mask_patterns") or []) if str(x)],
                        "source": str(it.get("source") or "user"),
                    })
                merged[code] = cleaned_list
    except Exception:
        pass
    return merged


def save_all_punct_regex_rules(rules_map: Dict[str, List[Dict[str, Any]]]) -> Path:
    cfg_p = get_punct_rules_file()
    payload = {
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "languages": rules_map,
    }
    cfg_p.parent.mkdir(parents=True, exist_ok=True)
    cfg_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return cfg_p


def get_rules_for_lang(lang_code: str, all_rules: Optional[Dict[str, List[Dict[str, Any]]]] = None) -> List[Dict[str, Any]]:
    rmap = all_rules if all_rules is not None else load_all_punct_regex_rules()
    code = normalize_lang_code(lang_code) or "EN"
    if code in rmap:
        return [dict(r) for r in rmap[code]]
    return [dict(r) for r in rmap.get("EN", _common_space_rules())]


def reset_lang_rules_to_default(lang_code: str) -> List[Dict[str, Any]]:
    code = normalize_lang_code(lang_code) or "EN"
    rmap = load_all_punct_regex_rules()
    default_list = [dict(r) for r in BUILTIN_LANG_REGEX_RULES.get(code, BUILTIN_LANG_REGEX_RULES["EN"])]
    rmap[code] = default_list
    save_all_punct_regex_rules(rmap)
    return default_list


# ---------------------------------------------------------------------------
# 5. Direct Importer for Team's Per-Language Regex Word Docs (.docx / .txt / .json)
# ---------------------------------------------------------------------------

_REGEX_SECTION_HDR_RE = re.compile(r"(正则|常規表達式|公式|regex)", re.IGNORECASE)
_INLINE_LABEL_REGEX_RE = re.compile(
    r"^\s*(?:[0-9①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮]+[\.、）\)]*\s*)?"
    r"([^：:\n]{2,36}?)[：:]\s*([^\n]+?)\s*$"
)
_EXPLAIN_TAIL_SPLIT_RE = re.compile(r"\s*(?:👈|👉|【|（注意|注意：|备注：)")


def _extract_docx_lines_for_regex_import(docx_path: Path) -> List[str]:
    lines: List[str] = []
    root, _, _ = docx_xml_utils.load_docx_xml(Path(docx_path))
    body = root.find("w:body", NS)
    if body is None:
        return lines
    for ch in body:
        tag = ch.tag.split("}")[-1]
        if tag == "p":
            txt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip("\r\n")
            if txt.strip():
                lines.append(txt)
        elif tag == "tbl":
            for tr in ch.findall("w:tr", NS):
                cells = [
                    " ".join(
                        "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()
                        for p in tc.findall("w:p", NS)
                    ).strip()
                    for tc in tr.findall("w:tc", NS)
                ]
                non_empty = [c for c in cells if c]
                if len(non_empty) >= 2:
                    lines.append(f"{non_empty[0]}：{non_empty[1]}")
    return lines


def _looks_like_actionable_regex(cand: str) -> bool:
    """Filter genuine regex formulas from prose, cut-paste macros (`👉`), or Word wildcards (`^p`, `^13`)."""
    s = cand.strip()
    if len(s) < 2 or len(s) > 160:
        return False
    # Skip multi-step OpenOffice cut-paste chains (`[...]👉[...]`) or Word non-regex wildcards (`^p`, `^s`, `^t`, `^13`)
    if "👉" in s or "^p" in s or "^l" in s or "^s" in s or "^t" in s or "^13" in s or "^#" in s:
        return False
    if "http://" in s or "https://" in s:
        return False
    # Must contain regex metacharacters (`[...]`, `\s`, `\d`, `^`, `$`, `(?:`, `(?<`, etc.)
    if not re.search(r"(\[[^\]]+\]|\\[sdwSDW]|^\^|\$$|\(\?<|\(\?!)", s):
        return False
    # Reject trivial catch-alls that match every normal word (e.g. `[a-z]`, `^([ ]|\t)*` which matches empty string!)
    try:
        rx = re.compile(s)
    except re.error:
        return False
    if rx.search("") is not None:
        return False
    return True


def import_regex_rules_from_file(
    file_path: Union[str, Path],
    lang_code: str = "",
) -> Dict[str, Any]:
    """
    Import per-language punctuation regex rules from:
      - `.json`: exported `punct_regex_rules.json` format or `[{"name": ..., "pattern": ...}]`
      - `.docx` / `.txt`: team's language punctuation & regex specification documents
        (e.g. `法语整理书籍注意事项-2024.docx`, `斯洛伐克书籍整理注意事项.docx`, etc.).
    Merges non-duplicate valid regex patterns into `punct_regex_rules.json` and returns stats.
    """
    p = Path(file_path)
    if not p.is_file():
        raise FileNotFoundError(f"未找到规则文档：{p}")

    rmap = load_all_punct_regex_rules()
    ext = p.suffix.lower()

    if ext == ".json":
        raw = json.loads(p.read_text(encoding="utf-8"))
        imported_cnt = 0
        touched_langs: List[str] = []
        if isinstance(raw, dict) and ("languages" in raw or any(normalize_lang_code(k) in _KNOWN_CODES for k in raw)):
            src_map = raw.get("languages", raw)
            for k, rlist in src_map.items():
                c = normalize_lang_code(k)
                if not c or not isinstance(rlist, list):
                    continue
                cur = rmap.setdefault(c, get_rules_for_lang(c, rmap))
                existing_pats = {r["pattern"] for r in cur}
                for it in rlist:
                    if isinstance(it, dict) and it.get("pattern") and it["pattern"] not in existing_pats:
                        try:
                            re.compile(str(it["pattern"]))
                        except re.error:
                            continue
                        cur.append({
                            "rule_id": str(it.get("rule_id") or f"{c}_IMP_{len(cur) + 1}"),
                            "name": str(it.get("name") or "导入规则"),
                            "pattern": str(it["pattern"]),
                            "description": str(it.get("description") or f"导入自 {p.name}"),
                            "case_sensitive": bool(it.get("case_sensitive", True)),
                            "enabled": bool(it.get("enabled", True)),
                            "mask_patterns": list(it.get("mask_patterns") or []),
                            "source": f"imported:{p.name}",
                        })
                        existing_pats.add(str(it["pattern"]))
                        imported_cnt += 1
                if c not in touched_langs:
                    touched_langs.append(c)
        elif isinstance(raw, list):
            eff_c = detect_effective_lang_code(lang_code, [p.name]) or "EN"
            cur = rmap.setdefault(eff_c, get_rules_for_lang(eff_c, rmap))
            existing_pats = {r["pattern"] for r in cur}
            for it in raw:
                if isinstance(it, dict) and it.get("pattern") and it["pattern"] not in existing_pats:
                    try:
                        re.compile(str(it["pattern"]))
                    except re.error:
                        continue
                    cur.append({
                        "rule_id": str(it.get("rule_id") or f"{eff_c}_IMP_{len(cur) + 1}"),
                        "name": str(it.get("name") or "导入规则"),
                        "pattern": str(it["pattern"]),
                        "description": str(it.get("description") or f"导入自 {p.name}"),
                        "case_sensitive": bool(it.get("case_sensitive", True)),
                        "enabled": bool(it.get("enabled", True)),
                        "mask_patterns": list(it.get("mask_patterns") or []),
                        "source": f"imported:{p.name}",
                    })
                    existing_pats.add(str(it["pattern"]))
                    imported_cnt += 1
            touched_langs.append(eff_c)
        save_all_punct_regex_rules(rmap)
        return {"lang_codes": touched_langs, "added_count": imported_cnt, "file_name": p.name}

    # Parse `.docx` or `.txt`
    if ext == ".docx":
        lines = _extract_docx_lines_for_regex_import(p)
    else:
        lines = [ln.rstrip("\r\n") for ln in p.read_text(encoding="utf-8", errors="replace").splitlines() if ln.strip()]

    eff_lang = detect_effective_lang_code(lang_code, [p.name], lines[:40])
    if not eff_lang:
        raise ValueError(
            f"无法从文件名「{p.name}」自动识别语种，请先在下拉框指定目标语种后再导入该正则文档。"
        )

    cur_rules = rmap.setdefault(eff_lang, get_rules_for_lang(eff_lang, rmap))
    existing_pats = {r["pattern"] for r in cur_rules}

    # Prefer lines inside the `正则表达式` section if such a heading exists; otherwise scan all lines.
    start_idx = 0
    for idx, ln in enumerate(lines):
        if len(ln.strip()) <= 30 and _REGEX_SECTION_HDR_RE.search(ln):
            start_idx = idx
            break

    added_rules: List[Dict[str, Any]] = []
    pending_label = ""
    for ln in lines[start_idx:]:
        raw_ln = ln.strip()
        if not raw_ln:
            continue
        m_kv = _INLINE_LABEL_REGEX_RE.match(raw_ln)
        cand_label = ""
        cand_expr = ""
        cand_note = ""
        if m_kv:
            cand_label = m_kv.group(1).strip()
            rhs = m_kv.group(2)
            parts = _EXPLAIN_TAIL_SPLIT_RE.split(rhs, maxsplit=1)
            cand_expr = parts[0].strip() if parts else ""
            if len(parts) > 1:
                cand_note = parts[1].strip(" 】）")
            # Preserve intentional single leading space before `[...]` in team docs like `标点前空格： [-,;:?!]`
            raw_after_colon = re.split(r"[：:]", ln, maxsplit=1)
            if len(raw_after_colon) == 2:
                rhs_raw = _EXPLAIN_TAIL_SPLIT_RE.split(raw_after_colon[1], maxsplit=1)[0].rstrip()
                if rhs_raw.startswith(" [") or ("前" in cand_label and "空格" in cand_label and cand_expr.startswith("[")):
                    cand_expr = " " + cand_expr.lstrip()
                elif ("后" in cand_label and "有空格" in cand_label and cand_expr.endswith("]")):
                    cand_expr = cand_expr + " "
        else:
            parts = _EXPLAIN_TAIL_SPLIT_RE.split(raw_ln, maxsplit=1)
            expr0 = parts[0].strip()
            if _looks_like_actionable_regex(expr0):
                cand_label = pending_label or "文档导入正则规则"
                cand_expr = expr0
                if len(parts) > 1:
                    cand_note = parts[1].strip(" 】）")
            else:
                if len(raw_ln) <= 45 and not raw_ln.startswith(("1.", "2.", "简体叫")):
                    pending_label = re.sub(r"^[0-9①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮]+[\.、）\)]*\s*", "", raw_ln).strip("：:")
                continue

        if not _looks_like_actionable_regex(cand_expr):
            if cand_label and len(cand_label) <= 36:
                pending_label = cand_label
            continue

        # Skip cut/remove helper pre-filters (`剪切或替换空白`, `先把...去掉`) so they don't report valid sentences as errors!
        full_ctx = f"{cand_label} {cand_note} {raw_ln}"
        if any(kw in full_ctx for kw in ("剪切", "替换空白", "先去掉", "先把", "涂上颜色", "提取带")):
            continue

        if cand_expr in existing_pats:
            pending_label = ""
            continue

        case_sens = ("区分大小写" in full_ctx) or bool(re.search(r"\[A-Z|\[Α-Ω|\[А-Я", cand_expr))
        rule_obj = _mk_rule(
            rule_id=f"{eff_lang}_DOC_{len(cur_rules) + 1}",
            name=cand_label[:40] or f"导入规则 #{len(cur_rules) + 1}",
            pattern=cand_expr,
            description=(cand_note or f"导入自《{p.name}》")[:140],
            case_sensitive=case_sens,
            enabled=True,
            source=f"imported:{p.name}",
        )
        cur_rules.append(rule_obj)
        added_rules.append(rule_obj)
        existing_pats.add(cand_expr)
        pending_label = ""

    save_all_punct_regex_rules(rmap)
    return {
        "lang_codes": [eff_lang],
        "added_count": len(added_rules),
        "total_rules_for_lang": len(cur_rules),
        "file_name": p.name,
    }


# ---------------------------------------------------------------------------
# 6. Paired Quote / Bracket Symmetry Check & Regex Paragraph Scanner
# ---------------------------------------------------------------------------

_LANG_PAIR_CHECKS: Dict[str, List[Tuple[str, str, str]]] = {
    "FR": [("(", ")", "圆括号()"), ("«", "»", "法语双引号«»"), ("“", "”", "单引号“”")],
    "HT": [("(", ")", "圆括号()"), ("«", "»", "双引号«»"), ("“", "”", "单引号“”")],
    "SK": [("(", ")", "圆括号()"), ("„", "“", "双引号„“"), ("‚", "‘", "单引号‚‘")],
    "CS": [("(", ")", "圆括号()"), ("„", "“", "双引号„“"), ("‚", "‘", "单引号‚‘")],
    "DE": [("(", ")", "圆括号()"), ("„", "“", "双引号„“"), ("‚", "‘", "单引号‚‘")],
    "BG": [("(", ")", "圆括号()"), ("„", "“", "双引号„“")],
    "KA": [("(", ")", "圆括号()"), ("„", "“", "双引号„“"), ("«", "»", "单引号«»")],
    "PL": [("(", ")", "圆括号()"), ("„", "”", "双引号„”"), ("»", "«", "单引号»«")],
    "HU": [("(", ")", "圆括号()"), ("„", "”", "双引号„”"), ("»", "«", "单引号»«")],
    "RO": [("(", ")", "圆括号()"), ("„", "”", "双引号„”"), ("«", "»", "单引号«»")],
    "SR": [("(", ")", "圆括号()"), ("„", "”", "双引号„”")],
    "HR": [("(", ")", "圆括号()"), ("„", "”", "双引号„”")],
    "SL": [("(", ")", "圆括号()"), ("„", "”", "双引号„”")],
    "RU": [("(", ")", "圆括号()"), ("«", "»", "双引号«»"), ("„", "“", "单引号„“")],
    "UK": [("(", ")", "圆括号()"), ("«", "»", "双引号«»"), ("“", "”", "单引号“”")],
    "GR": [("(", ")", "圆括号()"), ("«", "»", "双引号«»"), ("“", "”", "单引号“”")],
    "KM": [("(", ")", "圆括号()"), ("«", "»", "双引号«»"), ("“", "”", "单引号“”")],
    "HY": [("(", ")", "圆括号()"), ("«", "»", "引号«»")],
    "ES": [("(", ")", "圆括号()"), ("“", "”", "双引号“”"), ("¿", "?", "西语问号¿?"), ("¡", "!", "西语感叹号¡!")],
    "JA": [("（", "）", "全角括号（）"), ("「", "」", "单引号「」"), ("『", "』", "双引号『』")],
    "KO": [("(", ")", "圆括号()"), ("『", "』", "框引号『』"), ("“", "”", "双引号“”"), ("≪", "≫", "书名号≪≫")],
}
_DEFAULT_PAIR_CHECK: List[Tuple[str, str, str]] = [("(", ")", "圆括号()"), ("“", "”", "双引号“”")]


@dataclass
class PunctIssue:
    doc_name: str
    location: str
    rule_id: str
    rule_name: str
    matched_text: str
    context_snippet: str
    description: str


def _format_visible_match(s: str) -> str:
    """Make invisible whitespace/control characters readable in QA reports."""
    rep = (
        s.replace("\u00A0", "[NBSP不间断空格]")
        .replace("\u202F", "[窄NBSP]")
        .replace("\u2009", "[细空格U+2009]")
        .replace("\u2007", "[数字空格]")
        .replace("\u200B", "[零宽方框U+200B]")
        .replace("\uFEFF", "[BOM]")
        .replace("\u2060", "[WJ]")
        .replace("\u00AD", "[软连字符^-]")
        .replace("\t", "[Tab]")
    )
    if rep.strip(" ") == "" and " " in rep:
        return f"[空格×{len(rep)}]"
    return rep


def inspect_paragraph_with_compiled_rules(
    para_text: str,
    compiled_rules: Sequence[Tuple[Dict[str, Any], re.Pattern, List[re.Pattern]]],
    doc_name: str,
    location: str,
    max_hits_per_rule_per_para: int = 3,
) -> List[PunctIssue]:
    issues: List[PunctIssue] = []
    if not para_text:
        return issues

    for rule_dict, rx, mask_rxs in compiled_rules:
        work_s = para_text
        if mask_rxs:
            for mrx in mask_rxs:
                work_s = mrx.sub(lambda mo: "\uE000" * (mo.end() - mo.start()), work_s)
        hits = 0
        for mo in rx.finditer(work_s):
            a, b = mo.start(), mo.end()
            raw_hit = para_text[a:b]
            ctx_l = max(0, a - 18)
            ctx_r = min(len(para_text), b + 18)
            snippet = (
                ("…" if ctx_l > 0 else "")
                + para_text[ctx_l:a]
                + "【"
                + _format_visible_match(raw_hit)
                + "】"
                + para_text[b:ctx_r]
                + ("…" if ctx_r < len(para_text) else "")
            )
            issues.append(
                PunctIssue(
                    doc_name=doc_name,
                    location=location,
                    rule_id=rule_dict["rule_id"],
                    rule_name=rule_dict["name"],
                    matched_text=_format_visible_match(raw_hit),
                    context_snippet=snippet.replace("\n", " "),
                    description=rule_dict.get("description", ""),
                )
            )
            hits += 1
            if hits >= max_hits_per_rule_per_para:
                break
    return issues


def check_cell_bracket_quote_balance(
    cell_text: str,
    lang_code: str,
    doc_name: str,
    location: str,
) -> List[PunctIssue]:
    """
    Check bracket & quotation symmetry at the CELL level (so multi-paragraph continuous quotes,
    where languages like EN/HI/SK open quotes on each paragraph and close on the last, or PT/ES/FR/RU
    open on para 1 and close on last para, are checked fairly across the whole cell).
    """
    issues: List[PunctIssue] = []
    if not cell_text:
        return issues
    code = normalize_lang_code(lang_code)
    pairs = _LANG_PAIR_CHECKS.get(code, _DEFAULT_PAIR_CHECK)
    for op_ch, cl_ch, label in pairs:
        if op_ch == cl_ch:
            continue
        c_open = cell_text.count(op_ch)
        c_close = cell_text.count(cl_ch)
        if c_open != c_close:
            # English/Hindi/Slovak multi-paragraph quotes allow `c_open > c_close == 1` when >=2 paragraphs start with `op_ch`
            if c_close >= 1 and c_open > c_close and "\n" in cell_text:
                para_starts = sum(1 for ln in cell_text.splitlines() if ln.lstrip().startswith(op_ch))
                if para_starts >= 2 and (c_open - c_close) <= (para_starts - 1):
                    continue
            issues.append(
                PunctIssue(
                    doc_name=doc_name,
                    location=location,
                    rule_id=f"{code or 'GEN'}_UNBALANCED_PAIR",
                    rule_name=f"{label}数量不成对",
                    matched_text=f"{op_ch}×{c_open} vs {cl_ch}×{c_close}",
                    context_snippet=cell_text[:70].replace("\n", " / ") + ("…" if len(cell_text) > 70 else ""),
                    description=f"单元格内左符号 {op_ch}（{c_open} 个）与右符号 {cl_ch}（{c_close} 个）数量不一致，请核查是否漏引号/括号",
                )
            )
    return issues


def compile_enabled_rules(rules: Sequence[Dict[str, Any]]) -> List[Tuple[Dict[str, Any], re.Pattern, List[re.Pattern]]]:
    compiled: List[Tuple[Dict[str, Any], re.Pattern, List[re.Pattern]]] = []
    for r in rules:
        if not r.get("enabled", True):
            continue
        pat = str(r.get("pattern", ""))
        if not pat:
            continue
        flags = 0 if r.get("case_sensitive", True) else re.IGNORECASE
        try:
            rx = re.compile(pat, flags)
            masks = [re.compile(mp, flags) for mp in (r.get("mask_patterns") or []) if mp]
            compiled.append((r, rx, masks))
        except re.error:
            continue
    return compiled


def inspect_docx_files_punct(
    docx_paths: Sequence[Union[str, Path]],
    lang_code: str = "",
    only_row_indices_by_file: Optional[Dict[str, set]] = None,
    check_symmetry: bool = True,
) -> Tuple[str, List[PunctIssue], int]:
    """
    Scan target-language text across `.docx` files (trilingual Col 3, 2-col Col 2, or monolingual body paragraphs)
    against the enabled regex rules for `lang_code`.
    Returns `(resolved_lang_code, issues_list, scanned_segments_count)`.
    """
    paths = [Path(p) for p in docx_paths if Path(p).is_file()]
    if not paths:
        return normalize_lang_code(lang_code) or "EN", [], 0

    # Collect quick text sample from first doc if lang_code is AUTO
    sample_texts: List[str] = []
    if not normalize_lang_code(lang_code):
        try:
            r0, _, _ = docx_xml_utils.load_docx_xml(paths[0])
            trs0 = r0.findall(".//w:tbl/w:tr", NS)
            if trs0:
                for tr in trs0[:12]:
                    tcs = tr.findall("w:tc", NS)
                    if len(tcs) >= 2:
                        sample_texts.append(docx_xml_utils.get_cell_plain_text(tcs[-1]))
            else:
                for p_el in r0.findall(".//w:body/w:p", NS)[:20]:
                    sample_texts.append("".join(t.text or "" for t in p_el.findall(".//w:t", NS)))
        except Exception:
            pass

    eff_lang = detect_effective_lang_code(
        lang_code,
        path_hints=[paths[0].parent.name] + [p.name for p in paths[:10]],
        text_samples=["\n".join(sample_texts)],
    ) or "EN"

    rules = get_rules_for_lang(eff_lang)
    compiled = compile_enabled_rules(rules)
    all_issues: List[PunctIssue] = []
    scanned_count = 0

    for dp in paths:
        row_filter = None
        if only_row_indices_by_file is not None:
            row_filter = only_row_indices_by_file.get(dp.name)
            if row_filter is not None and len(row_filter) == 0:
                continue

        root, _, _ = docx_xml_utils.load_docx_xml(dp)
        tables = root.findall(".//w:body/w:tbl", NS)
        if tables:
            flat_row_idx = 0
            for t_i, tbl in enumerate(tables):
                for r_i, tr in enumerate(tbl.findall("w:tr", NS)):
                    tcs = tr.findall("w:tc", NS)
                    cur_flat = flat_row_idx
                    flat_row_idx += 1
                    if len(tcs) < 2:
                        continue
                    if row_filter is not None and cur_flat not in row_filter:
                        continue
                    tgt_tc = tcs[2] if len(tcs) >= 3 else tcs[1]
                    paras = [
                        "".join(t.text or "" for t in p_el.findall(".//w:t", NS))
                        for p_el in tgt_tc.findall("w:p", NS)
                    ]
                    non_empty_paras = [x for x in paras if x.strip()]
                    if not non_empty_paras:
                        continue
                    scanned_count += 1
                    loc = f"表{t_i + 1} 第{r_i + 1}行" if len(tables) > 1 else f"第{r_i + 1}行"
                    for p_txt in non_empty_paras:
                        all_issues.extend(
                            inspect_paragraph_with_compiled_rules(p_txt, compiled, dp.name, loc)
                        )
                    if check_symmetry:
                        all_issues.extend(
                            check_cell_bracket_quote_balance("\n".join(non_empty_paras), eff_lang, dp.name, loc)
                        )
        else:
            # Monolingual `.docx` body paragraphs
            body = root.find("w:body", NS)
            if body is None:
                continue
            for p_i, p_el in enumerate(body.findall("w:p", NS)):
                p_txt = "".join(t.text or "" for t in p_el.findall(".//w:t", NS))
                if not p_txt.strip():
                    continue
                scanned_count += 1
                loc = f"第{p_i + 1}段"
                all_issues.extend(
                    inspect_paragraph_with_compiled_rules(p_txt, compiled, dp.name, loc)
                )
                if check_symmetry:
                    all_issues.extend(
                        check_cell_bracket_quote_balance(p_txt, eff_lang, dp.name, loc)
                    )

    return eff_lang, all_issues, scanned_count


# ---------------------------------------------------------------------------
# 7. Standalone Report Exporter (.docx & .xlsx) + Optional Space-Cleaned Docx Export
# ---------------------------------------------------------------------------

def write_punct_inspection_docx_report(
    out_path: Path,
    lang_code: str,
    issues: Sequence[PunctIssue],
    scanned_files_count: int,
    scanned_segments_count: int,
    scope_note: str = "",
) -> Path:
    """Write a clean pure-stdlib Word report summarizing multi-language punctuation & regex findings."""
    from collections import Counter

    try:
        _entries = load_languages()
    except Exception:
        _entries = list(DEFAULT_LANGUAGES)
    lang_disp = find_lang_display_name(lang_code, _entries) or lang_code
    by_rule = Counter((it.rule_id, it.rule_name, it.description) for it in issues)

    W_NS = W_URI
    doc_el = ET.Element(f"{{{W_NS}}}document")
    body = ET.SubElement(doc_el, f"{{{W_NS}}}body")

    def _add_para(text: str, bold: bool = False, size_half_pt: int = 21, color: str = "1E293B", space_after: int = 100):
        p = ET.SubElement(body, f"{{{W_NS}}}p")
        pPr = ET.SubElement(p, f"{{{W_NS}}}pPr")
        ET.SubElement(pPr, f"{{{W_NS}}}spacing", {f"{{{W_NS}}}after": str(space_after)})
        r = ET.SubElement(p, f"{{{W_NS}}}r")
        rPr = ET.SubElement(r, f"{{{W_NS}}}rPr")
        ET.SubElement(
            rPr,
            f"{{{W_NS}}}rFonts",
            {
                f"{{{W_NS}}}ascii": "Microsoft YaHei",
                f"{{{W_NS}}}hAnsi": "Microsoft YaHei",
                f"{{{W_NS}}}eastAsia": "Microsoft YaHei",
            },
        )
        if bold:
            ET.SubElement(rPr, f"{{{W_NS}}}b")
        ET.SubElement(rPr, f"{{{W_NS}}}color", {f"{{{W_NS}}}val": color})
        ET.SubElement(rPr, f"{{{W_NS}}}sz", {f"{{{W_NS}}}val": str(size_half_pt)})
        t = ET.SubElement(r, f"{{{W_NS}}}t")
        t.set(XML_SPACE, "preserve")
        t.text = text

    def _add_table(headers: Sequence[str], rows_data: Sequence[Sequence[str]], widths: Sequence[int]):
        tbl = ET.SubElement(body, f"{{{W_NS}}}tbl")
        tblPr = ET.SubElement(tbl, f"{{{W_NS}}}tblPr")
        ET.SubElement(tblPr, f"{{{W_NS}}}tblW", {f"{{{W_NS}}}w": str(sum(widths)), f"{{{W_NS}}}type": "dxa"})
        borders = ET.SubElement(tblPr, f"{{{W_NS}}}tblBorders")
        for b_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
            ET.SubElement(
                borders,
                f"{{{W_NS}}}{b_name}",
                {f"{{{W_NS}}}val": "single", f"{{{W_NS}}}sz": "4", f"{{{W_NS}}}space": "0", f"{{{W_NS}}}color": "CBD5E1"},
            )
        grid = ET.SubElement(tbl, f"{{{W_NS}}}tblGrid")
        for w in widths:
            ET.SubElement(grid, f"{{{W_NS}}}gridCol", {f"{{{W_NS}}}w": str(w)})

        def _append_row(cells: Sequence[str], is_hdr: bool = False):
            tr = ET.SubElement(tbl, f"{{{W_NS}}}tr")
            for ci, val in enumerate(cells):
                tc = ET.SubElement(tr, f"{{{W_NS}}}tc")
                tcPr = ET.SubElement(tc, f"{{{W_NS}}}tcPr")
                ET.SubElement(tcPr, f"{{{W_NS}}}tcW", {f"{{{W_NS}}}w": str(widths[ci]), f"{{{W_NS}}}type": "dxa"})
                if is_hdr:
                    ET.SubElement(tcPr, f"{{{W_NS}}}shd", {f"{{{W_NS}}}val": "clear", f"{{{W_NS}}}color": "auto", f"{{{W_NS}}}fill": "EFF6FF"})
                p = ET.SubElement(tc, f"{{{W_NS}}}p")
                r = ET.SubElement(p, f"{{{W_NS}}}r")
                rPr = ET.SubElement(r, f"{{{W_NS}}}rPr")
                if is_hdr:
                    ET.SubElement(rPr, f"{{{W_NS}}}b")
                ET.SubElement(rPr, f"{{{W_NS}}}sz", {f"{{{W_NS}}}val": "19"})
                t = ET.SubElement(r, f"{{{W_NS}}}t")
                t.set(XML_SPACE, "preserve")
                t.text = str(val or "")

        _append_row(headers, is_hdr=True)
        for rd in rows_data:
            _append_row(rd, is_hdr=False)

    _add_para(f"多语种标点与正则检查报告 — {lang_disp}", bold=True, size_half_pt=28, color="0F172A", space_after=120)
    _add_para(
        f"检查语种：{lang_disp}  |  扫描文档：{scanned_files_count} 份（{scanned_segments_count} 段）  |  检出提醒：{len(issues)} 处"
        + (f"  |  范围：{scope_note}" if scope_note else ""),
        size_half_pt=20,
        color="334155",
    )

    if not issues:
        _add_para("✅ 全部扫描段落均符合当前语种标点与正则规范，未检出异常！", bold=True, size_half_pt=22, color="15803D")
    else:
        _add_para("一、按正则规则分类汇总", bold=True, size_half_pt=23, color="1D4ED8", space_after=80)
        sum_rows = [
            [rid, rname, str(cnt), desc]
            for (rid, rname, desc), cnt in sorted(by_rule.items(), key=lambda kv: (-kv[1], kv[0][0]))
        ]
        _add_table(["规则编号", "规则名称", "命中次数", "规则说明"], sum_rows, [2100, 3100, 1300, 7500])

        _add_para("二、逐处命中上下文明细（【 】内为命中位置）", bold=True, size_half_pt=23, color="1D4ED8", space_after=80)
        det_rows = [
            [it.doc_name, it.location, it.rule_name, it.matched_text, it.context_snippet]
            for it in issues[:1500]
        ]
        _add_table(["文档名", "位置", "命中规则", "命中字符", "上下文片段"], det_rows, [2900, 1400, 2600, 1700, 5400])

    sectPr = ET.SubElement(body, f"{{{W_NS}}}sectPr")
    ET.SubElement(
        sectPr,
        f"{{{W_NS}}}pgSz",
        {f"{{{W_NS}}}w": "16838", f"{{{W_NS}}}h": "11906", f"{{{W_NS}}}orient": "landscape"},
    )
    ET.SubElement(
        sectPr,
        f"{{{W_NS}}}pgMar",
        {
            f"{{{W_NS}}}top": "1134",
            f"{{{W_NS}}}right": "1134",
            f"{{{W_NS}}}bottom": "1134",
            f"{{{W_NS}}}left": "1134",
            f"{{{W_NS}}}header": "720",
            f"{{{W_NS}}}footer": "720",
            f"{{{W_NS}}}gutter": "0",
        },
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_xml = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + ET.tostring(doc_el, encoding="utf-8")
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", doc_xml)
    return out_path


def _write_punct_report_xlsx(out_path: Path, sheet_title: str, rows: Sequence[Sequence[str]]) -> Path:
    """Write a pure-stdlib `.xlsx` worksheet containing `rows`."""
    from xml.sax.saxutils import escape as _xml_esc

    def _col_let(idx0: int) -> str:
        res = ""
        n = idx0 + 1
        while n > 0:
            n, rem = divmod(n - 1, 26)
            res = chr(65 + rem) + res
        return res

    safe_title = re.sub(r"[\[\]:*?/\\]", "_", (sheet_title or "标点正则检查"))[:31] or "标点正则检查"
    row_xmls: List[str] = []
    for r_i, row in enumerate(rows, start=1):
        cells_xml: List[str] = []
        for c_i, val in enumerate(row):
            s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(val or ""))
            ref = f"{_col_let(c_i)}{r_i}"
            style_attr = ' s="1"' if r_i == 1 else ""
            cells_xml.append(f'<c r="{ref}" t="inlineStr"{style_attr}><is><t xml:space="preserve">{_xml_esc(s)}</t></is></c>')
        row_xmls.append(f'<row r="{r_i}">{"".join(cells_xml)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<cols>"
        '<col min="1" max="1" width="32" customWidth="1"/>'
        '<col min="2" max="2" width="14" customWidth="1"/>'
        '<col min="3" max="3" width="24" customWidth="1"/>'
        '<col min="4" max="4" width="28" customWidth="1"/>'
        '<col min="5" max="5" width="18" customWidth="1"/>'
        '<col min="6" max="6" width="56" customWidth="1"/>'
        '<col min="7" max="7" width="44" customWidth="1"/>'
        "</cols>"
        f'<sheetData>{"".join(row_xmls)}</sheetData>'
        "</worksheet>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Microsoft YaHei"/></font>'
        '<font><b/><sz val="11"/><name val="Microsoft YaHei"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>'
        "</fills>"
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment wrapText="1" vertical="top"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"><alignment wrapText="1" vertical="center"/></xf>'
        "</cellXfs>"
        "</styleSheet>"
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{_xml_esc(safe_title)}" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return out_path


def run_punct_regex_batch_pipeline(
    inputs: Sequence[Union[str, Path]],
    output_dir: Optional[Union[str, Path]] = None,
    lang_code: str = "",
    export_cleaned_docx: bool = False,
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Standalone batch workflow for the Quality Suite's「多语种标点与正则检查」tab:
      1. Collects all `.docx` files from `inputs` (files or folders).
      2. Optionally exports a clean copy with all non-breaking spaces (`U+00A0`, `U+202F`, `U+2009`, `U+2007`)
         normalized to `' '` and zero-width boxes/soft-hyphens (`U+200B`, `U+00AD`, `U+FEFF`) stripped,
         AND runs the regex inspection on the target documents.
      3. Exports `多语种标点正则检查报告_{语种}_{日期}.docx` and `.xlsx`.
    """
    docx_list: List[Path] = []
    seen = set()
    for raw_in in inputs:
        p = Path(raw_in)
        if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"):
            rp = p.resolve()
            if rp not in seen:
                seen.add(rp)
                docx_list.append(p)
        elif p.is_dir():
            for sub in sorted(p.rglob("*.docx")):
                if sub.name.startswith("~$") or "标点正则检查报告" in sub.name:
                    continue
                rp = sub.resolve()
                if rp not in seen:
                    seen.add(rp)
                    docx_list.append(sub)

    if not docx_list:
        raise ValueError("未找到可检查的 .docx 文档，请先选择或拖入 Word 文档/文件夹。")

    first_base = docx_list[0].parent
    out_d = Path(output_dir) if output_dir and str(output_dir).strip() else (first_base / "标点正则检查输出")
    out_d.mkdir(parents=True, exist_ok=True)
    date_tag = datetime.now().strftime("%Y%m%d")

    if progress_fn:
        progress_fn(10.0, f"正在扫描 {len(docx_list)} 份文档的语种标点与正则规则...")

    cleaned_dir: Optional[Path] = None
    cleaned_files = 0
    total_nbsp_fixed = 0
    total_junk_fixed = 0

    # First detect effective language across batch
    eff_lang, issues_before, scanned_segs = inspect_docx_files_punct(docx_list, lang_code=lang_code)
    if log_fn:
        try:
            _entries_log = load_languages()
        except Exception:
            _entries_log = list(DEFAULT_LANGUAGES)
        lang_disp = find_lang_display_name(eff_lang, _entries_log) or eff_lang
        log_fn(f"🌐 识别检查语种：{lang_disp} | 加载启用规则：{len([r for r in get_rules_for_lang(eff_lang) if r.get('enabled', True)])} 条")

    target_scan_list = docx_list
    if export_cleaned_docx:
        cleaned_dir = out_d / "净化特殊空格后文档"
        cleaned_dir.mkdir(parents=True, exist_ok=True)
        new_scan_list: List[Path] = []
        for idx, dp in enumerate(docx_list):
            if progress_fn:
                progress_fn(15.0 + 45.0 * ((idx + 1) / len(docx_list)), f"正在净化特殊空格 [{idx + 1}/{len(docx_list)}]：{dp.name}")
            root, _, orig_ns = docx_xml_utils.load_docx_xml(dp)
            sp_c, jk_c = normalize_special_spaces_in_xml_root(root, lang_code=eff_lang, strip_zero_width_junk=True)
            total_nbsp_fixed += sp_c
            total_junk_fixed += jk_c
            dst_p = docx_xml_utils.safe_join_output_file(cleaned_dir, dp.name)
            docx_xml_utils.save_docx_xml(dp, dst_p, root, orig_ns)
            cleaned_files += 1
            new_scan_list.append(dst_p)
        target_scan_list = new_scan_list
        if log_fn:
            log_fn(
                f"🧹 已导出特殊空格净化后文档 {cleaned_files} 份：共替换不间断/窄空格 {total_nbsp_fixed} 处，清除零宽方框/软连字符 {total_junk_fixed} 处"
            )
        _, issues, scanned_segs = inspect_docx_files_punct(target_scan_list, lang_code=eff_lang)
    else:
        issues = issues_before

    if progress_fn:
        progress_fn(82.0, "正在生成多语种标点与正则检查报告 (.docx + .xlsx)...")

    rep_docx = docx_xml_utils.safe_join_output_file(out_d, f"多语种标点正则检查报告_{eff_lang}_{date_tag}.docx")
    write_punct_inspection_docx_report(
        out_path=rep_docx,
        lang_code=eff_lang,
        issues=issues,
        scanned_files_count=len(target_scan_list),
        scanned_segments_count=scanned_segs,
        scope_note="净化特殊空格后复检" if export_cleaned_docx else "原稿直检",
    )

    rep_xlsx = docx_xml_utils.safe_join_output_file(out_d, f"多语种标点正则检查报告_{eff_lang}_{date_tag}.xlsx")
    xlsx_rows: List[List[str]] = [["文档名", "位置", "规则编号", "命中规则", "命中字符", "上下文片段", "规则说明"]]
    for it in issues:
        xlsx_rows.append([it.doc_name, it.location, it.rule_id, it.rule_name, it.matched_text, it.context_snippet, it.description])
    if len(xlsx_rows) == 1:
        xlsx_rows.append(["(全部通过)", "-", "-", "未检出异常", "-", "所有扫描段落均符合当前语种正则规范", ""])
    _write_punct_report_xlsx(rep_xlsx, f"{eff_lang}标点正则检查", xlsx_rows)

    if log_fn:
        log_fn(f"✅ 检查完成：扫描 {len(target_scan_list)} 份文档（{scanned_segs} 段），共检出 {len(issues)} 处标点提醒。")
        log_fn(f"📄 Word 报告：{rep_docx.name}  |  Excel 报告：{rep_xlsx.name}")
    if progress_fn:
        progress_fn(100.0, f"标点正则检查完成（检出 {len(issues)} 处提醒）")

    return {
        "lang_code": eff_lang,
        "issues_count": len(issues),
        "scanned_files": len(target_scan_list),
        "scanned_segments": scanned_segs,
        "report_docx": str(rep_docx),
        "report_xlsx": str(rep_xlsx),
        "cleaned_dir": str(cleaned_dir) if cleaned_dir else "",
        "nbsp_fixed": total_nbsp_fixed,
        "junk_fixed": total_junk_fixed,
    }
