import copy
from datetime import datetime
import os
from pathlib import Path
import re
import shutil
import sys
from typing import Optional
import unicodedata
import xml.etree.ElementTree as ET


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
from lang_registry import load_languages  # noqa: E402

# Matches new & legacy word-count tags, including:
#   - `(RV 708 words, UP 440 words)`, `(UP 120 words, RV 45 words)`
#   - `(RV 4827 words, Quotes)`, `(TR 3811 words)`, `(PR 279 words)`
#   - bare `(123 words)`, empty `( words)`, compact `(up452 rv609)`
# Does NOT match article/part numbers like `(1)` or `(5)`.
_WORD_COUNT_TAG_RE = re.compile(
    r"[\s_]*\(\s*(?:\d+\s*characters?|"
    r"(?:(?:UP|RV|PR|TR)\s*\d+\s*(?:words?)?|(?:UP|RV|PR|TR)\s+words?|\d*\s*words?)"
    r"(?:\s*[,，/&\s]\s*(?:(?:UP|RV|PR|TR)\s*\d+\s*(?:words?)?|\d+\s*words?))*"
    r"(?:\s*[,，]\s*[^()0-9][^()]*)?"
    r"|"
    r"(?:up|rv|pr|tr)\s*\d+(?:\s+(?:up|rv|pr|tr)\s*\d+)*"
    r")\s*\)",
    re.IGNORECASE,
)
_SINGLE_WC_TAG_META_RE = re.compile(
    r"^(?:(?P<pfx>UP|RV|PR|TR)\s+)?\d*\s*words?(?P<note>\s*[,，]\s*[^()]+)?$"
    r"|^(?P<pfx2>UP|RV|PR|TR)\s*\d+$",
    re.IGNORECASE,
)
_MULTI_WC_SECOND_PART_RE = re.compile(
    r"^\s*[,，/&\s]\s*(?:(?:UP|RV|PR|TR)\s*\d*\s*(?:words?)?|\d+\s*words?)\s*$",
    re.IGNORECASE,
)

_TRAILING_DATE_RE = re.compile(r"_((?:19|20)\d{6}|\d{4})(?:--[^\s/\\]+)?$")
_TRAILING_ROLE_SUFFIX_RE = re.compile(
    r"[\s_]+(?:完整版|完整留底版|给译者版|中英最新底稿|提取三语原稿)$"
)
_CJK_CHAR_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")

_TOP_INSTRUCTION_NORMS = frozenset({
    "blue highlighted parts need to be reviewed",
    "yellow highlighted parts need to be updated",
})


# ---------------------------------------------------------------------------
# Cross-branch XML helpers (delegate to docx_xml_utils when available, with
# identical local fallbacks so standalone tests pass before branch merge)
# ---------------------------------------------------------------------------

def format_up_rv_count_tag(up_words: int, rv_words: int) -> str:
    """
    Format RV/UP word count tag (`RV` first, `UP` second; omitting zero counts):
      - rv > 0, up > 0 -> '(RV Y words, UP X words)'
      - rv > 0, up == 0 -> '(RV Y words)'
      - rv == 0, up > 0 -> '(UP X words)'
      - rv == 0, up == 0 -> ''
    """
    fn = getattr(docx_xml_utils, "format_up_rv_count_tag", None)
    if callable(fn):
        return fn(int(up_words or 0), int(rv_words or 0))
    u = max(0, int(up_words or 0))
    r = max(0, int(rv_words or 0))
    if r > 0 and u > 0:
        return f"(RV {r} words, UP {u} words)"
    if r > 0:
        return f"(RV {r} words)"
    if u > 0:
        return f"(UP {u} words)"
    return ""


def is_top_highlight_instruction_text(text: str) -> bool:
    norm = re.sub(r"\s+", " ", (text or "").strip()).rstrip(".").strip().lower()
    return norm in _TOP_INSTRUCTION_NORMS


def extract_full_article_en_title(root: ET.Element) -> str:
    """
    Extract clean English chapter title from Row 0 Col 2 of the first <w:tbl> in `root`
    when Row 0 looks like a chapter title row.
    """
    fn = getattr(docx_xml_utils, "extract_full_article_en_title", None)
    if callable(fn):
        res = fn(root)
        if res:
            return re.sub(r"\s+", " ", res).strip()

    ns = docx_xml_utils.NS
    tbl = root.find(".//w:tbl", ns)
    if tbl is None:
        return ""
    trs = tbl.findall("w:tr", ns)
    if not trs:
        return ""
    tcs0 = trs[0].findall("w:tc", ns)
    if len(tcs0) < 2:
        return ""

    cn0 = re.sub(r"\s+", " ", docx_xml_utils.get_cell_plain_text(tcs0[0])).strip()
    en0 = re.sub(r"\s+", " ", docx_xml_utils.get_cell_plain_text(tcs0[1])).strip()
    if not en0 or len(en0) > 200:
        return ""

    # Handle 2-row Appendix headers (e.g. Row 0 = 'Appendix 1:', Row 1 = 'The Appearance of God...', Row 2 = '')
    if len(trs) >= 3 and en0.endswith(":") and len(en0) <= 24:
        tcs2 = trs[2].findall("w:tc", ns)
        row2_blank = bool(tcs2) and all(not docx_xml_utils.get_cell_plain_text(c).strip() for c in tcs2)
        if row2_blank:
            tcs1 = trs[1].findall("w:tc", ns)
            if len(tcs1) >= 2:
                en1 = re.sub(r"\s+", " ", docx_xml_utils.get_cell_plain_text(tcs1[1])).strip()
                if en1 and len(en1) <= 180:
                    return f"{en0} {en1}"

    has_bold = (
        tcs0[1].find(".//w:b", ns) is not None
        or tcs0[0].find(".//w:b", ns) is not None
        or tcs0[0].find(".//w:outlineLvl", ns) is not None
        or tcs0[1].find(".//w:outlineLvl", ns) is not None
    )
    row1_blank = False
    if len(trs) >= 2:
        tcs1 = trs[1].findall("w:tc", ns)
        row1_blank = bool(tcs1) and all(not docx_xml_utils.get_cell_plain_text(c).strip() for c in tcs1)

    short_heading_shape = (
        len(en0) <= 180
        and len(cn0) <= 60
        and "。" not in cn0
        and not en0.endswith(".")
    )
    if has_bold or row1_blank or short_heading_shape:
        return en0
    return ""


def _make_top_instruction_paragraph(text: str, highlight_val: str) -> ET.Element:
    W = docx_xml_utils.W
    p_el = ET.Element(f"{W}p")
    r_el = ET.Element(f"{W}r")
    rPr = ET.Element(f"{W}rPr")
    ET.SubElement(
        rPr,
        f"{W}rFonts",
        {
            f"{W}ascii": "Georgia",
            f"{W}eastAsia": "宋体",
            f"{W}hAnsi": "Georgia",
            f"{W}cs": "Georgia",
        },
    )
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "28"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "28"})
    ET.SubElement(rPr, f"{W}highlight", {f"{W}val": highlight_val})
    r_el.append(rPr)
    t_el = ET.Element(f"{W}t")
    t_el.text = text
    r_el.append(t_el)
    p_el.append(r_el)
    return p_el


def update_top_highlight_instruction_lines(root: ET.Element, has_up: bool, has_rv: bool) -> None:
    """
    Synchronize leading 'Blue/Yellow highlighted parts...' instruction lines at the top of `w:body`.
    """
    fn = getattr(docx_xml_utils, "update_top_highlight_instruction_lines", None)
    if callable(fn):
        fn(root, bool(has_up), bool(has_rv))
        return

    ns = docx_xml_utils.NS
    body = root.find("w:body", ns)
    if body is None:
        return

    for ch in list(body):
        loc = ch.tag.split("}")[-1]
        if loc == "tbl":
            break
        if loc == "p":
            ptxt = "".join(t.text or "" for t in ch.findall(".//w:t", ns)).strip()
            if is_top_highlight_instruction_text(ptxt):
                body.remove(ch)

    to_insert = []
    if has_rv:
        to_insert.append(_make_top_instruction_paragraph("Blue highlighted parts need to be reviewed.", "cyan"))
    if has_up:
        to_insert.append(_make_top_instruction_paragraph("Yellow highlighted parts need to be updated.", "yellow"))

    for idx, p_el in enumerate(to_insert):
        body.insert(idx, p_el)


def balance_trilingual_table_widths(root: ET.Element) -> int:
    """
    Adaptively balance 3-column table widths (`三语拉齐`) across all 3-cell tables in `root`.
    """
    fn = getattr(docx_xml_utils, "balance_trilingual_table_widths", None)
    if callable(fn):
        return int(fn(root))

    ns = docx_xml_utils.NS
    W = docx_xml_utils.W
    span_tags = {"gridSpan", "gridBefore", "gridAfter", "wBefore", "wAfter"}
    total_dxa = 14560
    balanced_cnt = 0

    def _text_weight(txt: str) -> float:
        if not txt:
            return 0.0
        non_ws = re.sub(r"\s+", "", txt)
        if not non_ws:
            return 0.0
        cjk = len(_CJK_CHAR_RE.findall(non_ws))
        other = len(non_ws) - cjk
        return cjk * 1.8 + other * 1.0

    for tbl in root.findall(".//w:tbl", ns):
        trs = tbl.findall("w:tr", ns)
        three_cell_trs = [tr for tr in trs if len(tr.findall("w:tc", ns)) == 3]
        if not three_cell_trs:
            continue

        weights = [0.0, 0.0, 0.0]
        for tr in three_cell_trs:
            tcs = tr.findall("w:tc", ns)
            for c_i in range(3):
                weights[c_i] += _text_weight(docx_xml_utils.get_cell_plain_text(tcs[c_i]))

        tot_w = sum(weights)
        if tot_w <= 0:
            pcts = [1250, 1850, 1900]
        else:
            raw = [round(5000.0 * w / tot_w) for w in weights]
            bounds = [(1100, 1450), (1650, 2000), (1750, 2100)]
            pcts = [max(lo, min(hi, val)) for val, (lo, hi) in zip(raw, bounds)]
            diff = 5000 - sum(pcts)
            # Distribute remainder across columns that still have headroom within bounds
            for _ in range(10):
                if diff == 0:
                    break
                for idx_c in (2, 1, 0):
                    if diff == 0:
                        break
                    lo, hi = bounds[idx_c]
                    if diff > 0 and pcts[idx_c] < hi:
                        add = min(diff, hi - pcts[idx_c])
                        pcts[idx_c] += add
                        diff -= add
                    elif diff < 0 and pcts[idx_c] > lo:
                        sub = min(-diff, pcts[idx_c] - lo)
                        pcts[idx_c] -= sub
                        diff += sub
            if sum(pcts) != 5000:
                pcts[2] += 5000 - sum(pcts)

        dxa_cols = [round(total_dxa * pcts[0] / 5000), round(total_dxa * pcts[1] / 5000)]
        dxa_cols.append(total_dxa - dxa_cols[0] - dxa_cols[1])

        tblPr = tbl.find("w:tblPr", ns)
        if tblPr is None:
            tblPr = ET.Element(f"{W}tblPr")
            tbl.insert(0, tblPr)
        tblW = tblPr.find("w:tblW", ns)
        if tblW is None:
            tblW = ET.SubElement(tblPr, f"{W}tblW")
        tblW.attrib.clear()
        tblW.set(f"{W}w", str(total_dxa))
        tblW.set(f"{W}type", "dxa")
        tblLayout = tblPr.find("w:tblLayout", ns)
        if tblLayout is None:
            tblLayout = ET.SubElement(tblPr, f"{W}tblLayout")
        tblLayout.attrib.clear()
        tblLayout.set(f"{W}type", "fixed")

        tblGrid = tbl.find("w:tblGrid", ns)
        if tblGrid is None:
            tblGrid = ET.Element(f"{W}tblGrid")
            ins_idx = 1 if len(tbl) > 0 and tbl[0] is tblPr else 0
            tbl.insert(ins_idx, tblGrid)
        else:
            for ch in list(tblGrid):
                tblGrid.remove(ch)
        for dxa_v in dxa_cols:
            ET.SubElement(tblGrid, f"{W}gridCol", {f"{W}w": str(dxa_v)})

        for tr in three_cell_trs:
            trPr = tr.find("w:trPr", ns)
            if trPr is not None:
                for ch in list(trPr):
                    if ch.tag.split("}")[-1] in span_tags:
                        trPr.remove(ch)
            for idx_c, tc in enumerate(tr.findall("w:tc", ns)):
                tcPr = tc.find("w:tcPr", ns)
                if tcPr is None:
                    tcPr = ET.Element(f"{W}tcPr")
                    tc.insert(0, tcPr)
                for ch in list(tcPr):
                    if ch.tag.split("}")[-1] in span_tags:
                        tcPr.remove(ch)
                tcW = tcPr.find("w:tcW", ns)
                if tcW is None:
                    tcW = ET.Element(f"{W}tcW")
                    tcPr.insert(0, tcW)
                tcW.attrib.clear()
                tcW.set(f"{W}w", str(dxa_cols[idx_c]))
                tcW.set(f"{W}type", "dxa")

        balanced_cnt += 1

    return balanced_cnt


def ensure_three_column_tables_and_landscape(root: ET.Element) -> int:
    """
    Ensure Landscape A4 page orientation and auto-expand any 2-column <w:tbl> into 3 columns.
    """
    fn = getattr(docx_xml_utils, "ensure_three_column_tables_and_landscape", None)
    if callable(fn):
        return int(fn(root))

    ns = docx_xml_utils.NS
    W = docx_xml_utils.W
    body = root.find("w:body", ns)
    if body is None:
        return 0

    # 1. Ensure Landscape A4 on all sectPr elements (and body trailing sectPr)
    sect_list = root.findall(".//w:sectPr", ns)
    if not sect_list:
        sect_el = ET.SubElement(body, f"{W}sectPr")
        sect_list = [sect_el]
    for sect in sect_list:
        pgSz = sect.find("w:pgSz", ns)
        if pgSz is None:
            pgSz = ET.Element(f"{W}pgSz")
            sect.insert(0, pgSz)
        try:
            cur_w = int(pgSz.attrib.get(f"{W}w", "0"))
            cur_h = int(pgSz.attrib.get(f"{W}h", "0"))
        except ValueError:
            cur_w, cur_h = 0, 0
        if cur_w <= 0 or cur_h <= 0 or cur_w < cur_h:
            pgSz.set(f"{W}w", "16838")
            pgSz.set(f"{W}h", "11906")
            pgSz.set(f"{W}orient", "landscape")

    # 2. Strip stray gridSpan/gridBefore/wBefore and expand 2-cell tables to 3 cells
    span_tags = {"gridSpan", "gridBefore", "gridAfter", "wBefore", "wAfter"}
    expanded = 0
    for tbl in body.findall("w:tbl", ns):
        trs = tbl.findall("w:tr", ns)
        if not trs:
            continue
        for tr in trs:
            tcs = tr.findall("w:tc", ns)
            if len(tcs) in (2, 3):
                trPr = tr.find("w:trPr", ns)
                if trPr is not None:
                    for ch in list(trPr):
                        if ch.tag.split("}")[-1] in span_tags:
                            trPr.remove(ch)
                for tc in tcs:
                    tcPr = tc.find("w:tcPr", ns)
                    if tcPr is not None:
                        for ch in list(tcPr):
                            if ch.tag.split("}")[-1] in span_tags:
                                tcPr.remove(ch)

        has_2col = any(len(tr.findall("w:tc", ns)) == 2 for tr in trs)
        if not has_2col:
            continue

        tblGrid = tbl.find("w:tblGrid", ns)
        if tblGrid is None:
            tblGrid = ET.Element(f"{W}tblGrid")
            tblPr = tbl.find("w:tblPr", ns)
            ins_pos = 1 if (tblPr is not None and len(tbl) > 0 and tbl[0] is tblPr) else 0
            tbl.insert(ins_pos, tblGrid)
        else:
            for ch in list(tblGrid):
                tblGrid.remove(ch)
        for col_w in ("3057", "5533", "5970"):
            ET.SubElement(tblGrid, f"{W}gridCol", {f"{W}w": col_w})

        for tr in trs:
            tcs = tr.findall("w:tc", ns)
            if len(tcs) == 2:
                donor_tcPr = tcs[1].find("w:tcPr", ns)
                new_tc = ET.Element(f"{W}tc")
                new_tcPr = ET.SubElement(new_tc, f"{W}tcPr")
                ET.SubElement(new_tcPr, f"{W}tcW", {f"{W}w": "5970", f"{W}type": "dxa"})
                if donor_tcPr is not None:
                    bdr = donor_tcPr.find("w:tcBorders", ns)
                    if bdr is not None:
                        new_tcPr.append(copy.deepcopy(bdr))
                ET.SubElement(new_tc, f"{W}p")
                tr.append(new_tc)
        expanded += 1

    return expanded


# ---------------------------------------------------------------------------
# Blue Font Detection & Character-Level Word Count Engine
# ---------------------------------------------------------------------------

_STANDARD_BLUE_HEXES = frozenset({
    "BLUE",
    "DARKBLUE",
    "0000FF",
    "0000CC",
    "0070C0",
    "0563C1",
    "2F5597",
    "4472C4",
    "000080",
    "002060",
    "1F497D",
    "1F4E79",
})
_NON_BLUE_TOKENS = frozenset({"", "AUTO", "NONE", "000000", "FFFFFF"})
_HEX6_RE = re.compile(r"^[0-9A-F]{6}$")
_HEX3_RE = re.compile(r"^[0-9A-F]{3}$")

_ZW_CHARS = frozenset({"\u200b", "\u200c", "\u200d", "\ufeff", "\u00ad"})
_TRAILING_CLAUSE_PUNCT = frozenset({
    ":", ";", ",", ".", "?", "!", "…",
    "：", "；", "，", "。", "？", "！",
    ")", "]", "}", "”", "’", "»", "›", "」", "』", "）", "】", "》",
})
_RV_HIGHLIGHT_ALIASES = frozenset({"cyan", "blue", "darkCyan"})
_WC_SKIP_TAGS = frozenset({
    "del", "moveFrom", "rPrChange", "pPrChange", "tblPrChange", "trPrChange", "tcPrChange",
})
_PURE_PRONOUN_TAG_RE = re.compile(r"^\s*\((?:s|pl)\)\s*$", re.IGNORECASE)


# Counting modes: "highlight" counts UP/RV highlights when present (else the full column); the other two always count
# the full English / Chinese column, no matter which highlights it contains. Blue font is a separate switch
# (`exclude_blue_font`) that applies to every mode.
COUNT_MODE_HIGHLIGHT = "highlight"
COUNT_MODE_EN_FULL = "en_full"
COUNT_MODE_CN_FULL = "cn_full"
_FULL_COLUMN_MODES = frozenset({COUNT_MODE_EN_FULL, COUNT_MODE_CN_FULL})

_EN_FUNCTION_WORDS = frozenset(
    "the and of to in is that you it for not this are be with as they have god what your do".split()
)


def _looks_like_english(text: str) -> bool:
    """True when `text` is English prose (used to tell 中英 two-column tables from 中韩 / 中+other-language ones)."""
    letters = [ch for ch in text if ch.isalpha()]
    if not letters or sum(ch.isascii() for ch in letters) / len(letters) < 0.9:
        return False
    words = re.findall(r"[a-z]+", text.lower())
    if len(words) < 12:
        # Too short to judge by vocabulary (title-only tables): pure ASCII letters are taken as English
        return all(ch.isascii() for ch in letters)
    return sum(w in _EN_FUNCTION_WORDS for w in words) / len(words) >= 0.15


def is_blue_color_hex(color_val: Optional[str]) -> bool:
    """
    Return True if `color_val` (from `w:color/@w:val`) represents a blue font color:
      - Standard Word blue values (`0000FF`, `0000CC`, `0070C0`, `0563C1`, `2F5597`, `4472C4`, etc.)
      - Or 6-digit hex RGB where blue clearly dominates (`b >= 140 and b > r * 1.35 and b > g * 1.15`),
        strictly excluding black, auto, white, grey, and red.
    """
    if not color_val:
        return False
    s = str(color_val).strip().lstrip("#").upper()
    if s in _NON_BLUE_TOKENS:
        return False
    if s in _STANDARD_BLUE_HEXES:
        return True
    if _HEX3_RE.fullmatch(s):
        s = "".join(ch * 2 for ch in s)
    if not _HEX6_RE.fullmatch(s):
        return False
    r = int(s[0:2], 16)
    g = int(s[2:4], 16)
    b = int(s[4:6], 16)
    return bool(b >= 140 and b > r * 1.35 and b > g * 1.15)


def _extract_w_color_val(rPr: Optional[ET.Element]) -> Optional[str]:
    if rPr is None:
        return None
    ns = docx_xml_utils.NS
    W = docx_xml_utils.W
    col = rPr.find("w:color", ns)
    if col is None:
        return None
    val = (col.attrib.get(f"{W}val") or col.attrib.get("val") or "").strip()
    if val:
        return val
    theme = (col.attrib.get(f"{W}themeColor") or col.attrib.get("themeColor") or "").strip().lower()
    if theme in ("hyperlink", "followedhyperlink"):
        return "0563C1"
    return None


def _extract_w_highlight_val(rPr: Optional[ET.Element]) -> Optional[str]:
    if rPr is None:
        return None
    ns = docx_xml_utils.NS
    W = docx_xml_utils.W
    hl = rPr.find("w:highlight", ns)
    if hl is None:
        return None
    val = (hl.attrib.get(f"{W}val") or hl.attrib.get("val") or "").strip()
    return val or None


def _run_shading_kind(rPr: Optional[ET.Element]) -> str:
    """
    Classify character shading (底纹) used in place of a highlight: "yellow", "cyan" (cyan / vivid blue), "green" or "".
    Pale fills such as this tool's own `C1E4F5` reference shading are deliberately not matched.
    """
    shd = rPr.find("w:shd", docx_xml_utils.NS) if rPr is not None else None
    fill = (shd.attrib.get(f"{docx_xml_utils.W}fill") or "").strip().upper() if shd is not None else ""
    if not _HEX6_RE.fullmatch(fill):
        return ""
    red, green, blue = (int(fill[i : i + 2], 16) for i in (0, 2, 4))
    if red >= 230 and green >= 230 and blue <= 120:
        return "yellow"
    if green >= 150 and green > red * 1.3 and green > blue * 1.3:
        return "green"
    if blue >= 128 and blue > red * 1.5 and blue >= green * 0.8:
        return "cyan"
    return ""


def _build_styles_lookup(styles_root: Optional[ET.Element]) -> dict:
    info = {
        "doc_color": None,
        "doc_hl": None,
        "p_styles": {},
        "c_styles": {},
        "default_p_id": None,
        "default_c_id": None,
    }
    if styles_root is None:
        return info
    ns = docx_xml_utils.NS
    W = docx_xml_utils.W
    doc_rpr = styles_root.find("./w:docDefaults/w:rPrDefault/w:rPr", ns)
    info["doc_color"] = _extract_w_color_val(doc_rpr)
    info["doc_hl"] = _extract_w_highlight_val(doc_rpr)
    for st in styles_root.findall(f"{W}style"):
        stype = (st.attrib.get(f"{W}type") or "").strip()
        sid = (st.attrib.get(f"{W}styleId") or "").strip()
        if not sid:
            continue
        is_def = (st.attrib.get(f"{W}default") or "").strip().lower() in ("1", "true")
        if stype == "paragraph":
            info["p_styles"][sid] = st
            if is_def and info["default_p_id"] is None:
                info["default_p_id"] = sid
        elif stype == "character":
            info["c_styles"][sid] = st
            if is_def and info["default_c_id"] is None:
                info["default_c_id"] = sid
    return info


def _resolve_style_chain_prop(style_id: str, styles_map: dict, extractor) -> Optional[str]:
    if not style_id or style_id not in styles_map:
        return None
    W = docx_xml_utils.W
    ns = docx_xml_utils.NS
    seen = set()
    cur = style_id
    while cur and cur in styles_map and cur not in seen:
        seen.add(cur)
        st = styles_map[cur]
        val = extractor(st.find("w:rPr", ns))
        if val is not None:
            return val
        based = st.find("w:basedOn", ns)
        cur = (based.attrib.get(f"{W}val") or "").strip() if based is not None else ""
    return None


def _resolve_paragraph_inherited_color_and_hl(p_el: ET.Element, styles_info: dict) -> tuple[Optional[str], Optional[str]]:
    ns = docx_xml_utils.NS
    W = docx_xml_utils.W
    p_style_el = p_el.find("./w:pPr/w:pStyle", ns)
    p_sid = (p_style_el.attrib.get(f"{W}val") or "").strip() if p_style_el is not None else ""

    p_color = _resolve_style_chain_prop(p_sid, styles_info["p_styles"], _extract_w_color_val)
    if p_color is None and styles_info["default_p_id"] and styles_info["default_p_id"] != p_sid:
        p_color = _resolve_style_chain_prop(styles_info["default_p_id"], styles_info["p_styles"], _extract_w_color_val)
    if p_color is None:
        p_color = styles_info["doc_color"]

    p_hl = _resolve_style_chain_prop(p_sid, styles_info["p_styles"], _extract_w_highlight_val)
    if p_hl is None and styles_info["default_p_id"] and styles_info["default_p_id"] != p_sid:
        p_hl = _resolve_style_chain_prop(styles_info["default_p_id"], styles_info["p_styles"], _extract_w_highlight_val)
    if p_hl is None:
        p_hl = styles_info["doc_hl"]

    return p_color, p_hl


def _resolve_run_color_and_hl(
    r_el: ET.Element,
    p_color: Optional[str],
    p_hl: Optional[str],
    styles_info: dict,
    in_hyperlink: bool = False,
) -> tuple[Optional[str], Optional[str]]:
    ns = docx_xml_utils.NS
    W = docx_xml_utils.W
    rPr = r_el.find("w:rPr", ns)
    r_sid = ""
    if rPr is not None:
        rs = rPr.find("w:rStyle", ns)
        if rs is not None:
            r_sid = (rs.attrib.get(f"{W}val") or "").strip()

    color_val = _extract_w_color_val(rPr)
    if color_val is None and r_sid:
        color_val = _resolve_style_chain_prop(r_sid, styles_info["c_styles"], _extract_w_color_val)
    if color_val is None and in_hyperlink:
        color_val = "0563C1"
    if color_val is None:
        color_val = p_color

    hl_val = _extract_w_highlight_val(rPr)
    if hl_val is None and r_sid:
        hl_val = _resolve_style_chain_prop(r_sid, styles_info["c_styles"], _extract_w_highlight_val)
    if hl_val is None:
        hl_val = p_hl
    if hl_val and hl_val.lower() == "none":
        hl_val = None

    return color_val, hl_val


def _is_word_char(ch: str) -> bool:
    if not ch or ch in _ZW_CHARS or ch.isspace():
        return False
    cat = unicodedata.category(ch)
    return cat[0] in ("L", "N", "M")


def _is_punct_or_symbol_char(ch: str) -> bool:
    if not ch or ch in _ZW_CHARS or ch.isspace():
        return False
    cat = unicodedata.category(ch)
    return cat[0] in ("P", "S")


def _mask_blue_and_adjacent_punct(chars: list[str], blue_flags: list[bool]) -> list[bool]:
    """
    Character-level mask for a single paragraph's accepted English text stream:
      - Marks every contiguous blue-font span `[raw_s, raw_e)` as excluded.
      - Expands LEFT across all tightly attached punctuation (quotes, brackets, dashes, etc.)
        without eating a preceding non-blue word or its attached clause colon/comma
        (e.g. `requirement:“honor` strips `“` while keeping `requirement:` intact as 1 word).
      - Expands RIGHT across all tightly attached punctuation (`.`, `,`, `?`, `!`, `;`, `:`,
        closing quotes `”`/`'`/`"`, closing brackets `)`/`]`/`}`, ellipsis `…`, etc.),
        regardless of whether the punctuation itself was colored blue or left black.
    """
    n = len(chars)
    excluded = [False] * n
    i = 0
    while i < n:
        if not blue_flags[i]:
            i += 1
            continue
        raw_s = i
        while i < n and blue_flags[i]:
            i += 1
        raw_e = i
        for k in range(raw_s, raw_e):
            excluded[k] = True

        vis_s = raw_s
        while vis_s < raw_e and (chars[vis_s].isspace() or chars[vis_s] in _ZW_CHARS):
            vis_s += 1
        vis_e = raw_e
        while vis_e > vis_s and (chars[vis_e - 1].isspace() or chars[vis_e - 1] in _ZW_CHARS):
            vis_e -= 1
        if vis_s >= vis_e:
            # Pure whitespace blue run: do not strip neighboring black sentence punctuation
            continue

        has_leading_ws = any(chars[k].isspace() for k in range(raw_s, vis_s))
        if not has_leading_ws:
            L = raw_s
            while L > 0:
                pch = chars[L - 1]
                if pch in _ZW_CHARS:
                    excluded[L - 1] = True
                    L -= 1
                    continue
                if pch.isspace() or _is_word_char(pch):
                    break
                if _is_punct_or_symbol_char(pch):
                    prev_idx = L - 2
                    while prev_idx >= 0 and chars[prev_idx] in _ZW_CHARS:
                        prev_idx -= 1
                    if (
                        pch in _TRAILING_CLAUSE_PUNCT
                        and prev_idx >= 0
                        and not blue_flags[prev_idx]
                        and _is_word_char(chars[prev_idx])
                    ):
                        break
                    excluded[L - 1] = True
                    L -= 1
                else:
                    break

        has_trailing_ws = any(chars[k].isspace() for k in range(vis_e, raw_e))
        if not has_trailing_ws:
            R = raw_e
            while R < n:
                nch = chars[R]
                if nch in _ZW_CHARS:
                    excluded[R] = True
                    R += 1
                    continue
                if nch.isspace() or _is_word_char(nch):
                    break
                if _is_punct_or_symbol_char(nch):
                    excluded[R] = True
                    R += 1
                else:
                    break
    return excluded


def _is_pure_pronoun_ins(ins_txt: str) -> bool:
    fn = getattr(docx_xml_utils, "is_pure_pronoun_tag_op", None)
    if callable(fn):
        return bool(fn("ins", ins_txt))
    return bool(_PURE_PRONOUN_TAG_RE.match(ins_txt or ""))


def _count_en_words(text: str) -> int:
    fn = getattr(docx_xml_utils, "count_msword_en_words", None)
    if callable(fn):
        return int(fn(text))
    if not text or not text.strip():
        return 0
    tokens = re.split(r"[\s—–]+", text.strip())
    return sum(1 for tok in tokens if re.search(r"[A-Za-z0-9]", tok))


def _count_cn_units(text: str) -> int:
    fn = getattr(docx_xml_utils, "count_msword_cn_units", None)
    if callable(fn):
        return int(fn(text))
    if not text:
        return 0
    return len(re.findall(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|[A-Za-z0-9]+(?:[’'][A-Za-z0-9]+)*", text))


def count_col2_words_with_options(
    root: ET.Element,
    styles_root: Optional[ET.Element] = None,
    exclude_blue_font: bool = False,
    up_color: Optional[str] = None,
    rv_color: Optional[str] = None,
    green_as_rv: bool = False,
    count_mode: str = COUNT_MODE_HIGHLIGHT,
    include_shading: bool = False,
) -> dict:
    """
    Unified word counter across all tables in `root` supporting `exclude_blue_font`:
      - Standard 3-column tables (`[中文 | 英文 | 外文]`): counts English words in Column 2 (`tcs[1]`),
        skipping rows marked `SKIPPED_ROW_MARKER` in Column 3 (`tcs[2]`).
      - English 2-column tables (`[中文 | 英文]`): counts English words in Column 2 as well.
      - Korean 2-column tables (`[中文 | 韩文]`): counts Chinese units in Column 1 (`tcs[0]`),
        skipping rows marked `SKIPPED_ROW_MARKER` in Column 2 (`tcs[1]`).
      - `green_as_rv`: count green highlights as RV (off for the other tabs, whose output never uses green).
      - `include_shading`: treat yellow / cyan / green character shading like the matching highlight.
      - `count_mode`: `en_full` / `cn_full` ignore highlights and count the full English column (words) or
        the full Chinese column (characters, no spaces, punctuation included).
      - Returns:
        {
            "unit": str,                # "words" or "characters"
            "doc_has_highlights": bool, # Highlights present in the document, regardless of `count_mode`
            "up_words": int,            # Yellow UP words (0 when has_highlights=False)
            "rv_words": int,            # Cyan RV words (0 when has_highlights=False)
            "full_words": int,          # Full Col 2 words (with blue font & adjacent punct excluded if exclude_blue_font=True)
            "total_words": int,         # (up_words + rv_words) if has_highlights else full_words
            "has_highlights": bool,     # True if any UP or RV highlighted text exists in the counted column
            "excluded_blue_words": int, # Words reduced by excluding blue font (0 when exclude_blue_font=False)
        }
    """
    cfg = docx_xml_utils.load_config()
    eff_up_color = up_color or cfg.get("col2_up_highlight", "yellow")
    eff_rv_color = rv_color or cfg.get("col2_rv_highlight", "cyan")
    rv_vals = {eff_rv_color} | _RV_HIGHLIGHT_ALIASES

    ns = docx_xml_utils.NS
    skipped_marker = getattr(docx_xml_utils, "SKIPPED_ROW_MARKER", "【未在总库匹配到原文，已跳过】")
    styles_info = _build_styles_lookup(styles_root)

    raw_up_en_chunks: list[str] = []
    raw_rv_en_chunks: list[str] = []
    raw_full_en_chunks: list[str] = []

    excl_up_en_chunks: list[str] = []
    excl_rv_en_chunks: list[str] = []
    excl_full_en_chunks: list[str] = []

    up_cn_chunks: list[str] = []
    rv_cn_chunks: list[str] = []
    full_cn_chunks: list[str] = []

    has_highlights = False
    full_column_mode = count_mode in _FULL_COLUMN_MODES
    cn_chars_mode = count_mode == COUNT_MODE_CN_FULL
    raw_cn_chars = 0
    kept_cn_chars = 0

    two_col_is_en = _looks_like_english(
        " ".join(
            docx_xml_utils.get_cell_plain_text(tcs[1])
            for tr in root.iter(f"{docx_xml_utils.W}tr")
            for tcs in (tr.findall("w:tc", ns),)
            if len(tcs) == 2
        )
    )

    def _collect_p_stream(
        node: ET.Element,
        p_color: Optional[str],
        p_hl: Optional[str],
        chars_out: list[str],
        hl_out: list[str],
        blue_out: list[bool],
        in_hyperlink: bool = False,
    ) -> None:
        nonlocal has_highlights
        for ch in node:
            local = ch.tag.split("}")[-1]
            if local in _WC_SKIP_TAGS:
                continue
            if local == "ins":
                ins_txt = "".join(t.text or "" for t in ch.findall(".//w:t", ns))
                if _is_pure_pronoun_ins(ins_txt):
                    continue
            if local == "r":
                c_val, h_val = _resolve_run_color_and_hl(
                    ch, p_color, p_hl, styles_info, in_hyperlink=in_hyperlink
                )
                is_blue = is_blue_color_hex(c_val)
                shd_kind = _run_shading_kind(ch.find("w:rPr", ns)) if include_shading and h_val is None else ""
                if h_val == eff_up_color or shd_kind == "yellow":
                    h_kind = "up"
                elif h_val in rv_vals or shd_kind == "cyan":
                    h_kind = "rv"
                elif h_val == "green" or shd_kind == "green":
                    h_kind = "rv" if green_as_rv else "none"
                else:
                    h_kind = "none"

                parts: list[str] = []
                for sub in ch:
                    slocal = sub.tag.split("}")[-1]
                    if slocal == "t" and sub.text:
                        parts.append(sub.text)
                    elif slocal in ("tab", "br", "cr"):
                        parts.append(" ")
                    elif slocal == "noBreakHyphen":
                        parts.append("-")
                wt = "".join(parts)
                if not wt:
                    continue
                if h_kind in ("up", "rv") and wt.strip():
                    has_highlights = True
                for c_ch in wt:
                    chars_out.append(c_ch)
                    hl_out.append(h_kind)
                    blue_out.append(is_blue)
            else:
                _collect_p_stream(
                    ch,
                    p_color,
                    p_hl,
                    chars_out,
                    hl_out,
                    blue_out,
                    in_hyperlink=(in_hyperlink or local == "hyperlink"),
                )

    for tbl in root.findall(".//w:tbl", ns):
        for tr in tbl.findall("w:tr", ns):
            tcs = tr.findall("w:tc", ns)
            if len(tcs) < 2:
                continue
            if len(tcs) == 2:
                if docx_xml_utils.get_cell_plain_text(tcs[1]).strip() == skipped_marker:
                    continue
                tc_src = tcs[1] if two_col_is_en else tcs[0]
                is_cn_mode = not two_col_is_en
            else:
                if docx_xml_utils.get_cell_plain_text(tcs[2]).strip() == skipped_marker:
                    continue
                tc_src = tcs[1]
                is_cn_mode = False
            if cn_chars_mode:
                tc_src = tcs[0]

            for p in tc_src.findall("w:p", ns):
                p_color, p_hl = _resolve_paragraph_inherited_color_and_hl(p, styles_info)
                p_chars: list[str] = []
                p_hls: list[str] = []
                p_blues: list[bool] = []
                _collect_p_stream(p, p_color, p_hl, p_chars, p_hls, p_blues)
                if not p_chars:
                    continue

                if cn_chars_mode:
                    cn_mask = (
                        _mask_blue_and_adjacent_punct(p_chars, p_blues) if exclude_blue_font else [False] * len(p_chars)
                    )
                    visible = [not (ch.isspace() or ch in _ZW_CHARS) for ch in p_chars]
                    raw_cn_chars += sum(visible)
                    kept_cn_chars += sum(v and not ex for v, ex in zip(visible, cn_mask))
                    continue

                if is_cn_mode:
                    full_cn_chunks.append("".join(p_chars))
                    u_s = "".join(ch if hk == "up" else " " for ch, hk in zip(p_chars, p_hls))
                    r_s = "".join(ch if hk == "rv" else " " for ch, hk in zip(p_chars, p_hls))
                    if u_s.strip():
                        up_cn_chunks.append(u_s)
                    if r_s.strip():
                        rv_cn_chunks.append(r_s)
                    continue

                raw_full_en_chunks.append("".join(p_chars))
                raw_u_s = "".join(ch if hk == "up" else " " for ch, hk in zip(p_chars, p_hls))
                raw_r_s = "".join(ch if hk == "rv" else " " for ch, hk in zip(p_chars, p_hls))
                if raw_u_s.strip():
                    raw_up_en_chunks.append(raw_u_s)
                if raw_r_s.strip():
                    raw_rv_en_chunks.append(raw_r_s)

                if exclude_blue_font:
                    excl_mask = _mask_blue_and_adjacent_punct(p_chars, p_blues)
                    excl_full_en_chunks.append(
                        "".join(" " if ex else ch for ch, ex in zip(p_chars, excl_mask))
                    )
                    excl_u_s = "".join(
                        ch if (hk == "up" and not ex) else " "
                        for ch, hk, ex in zip(p_chars, p_hls, excl_mask)
                    )
                    excl_r_s = "".join(
                        ch if (hk == "rv" and not ex) else " "
                        for ch, hk, ex in zip(p_chars, p_hls, excl_mask)
                    )
                    if excl_u_s.strip():
                        excl_up_en_chunks.append(excl_u_s)
                    if excl_r_s.strip():
                        excl_rv_en_chunks.append(excl_r_s)

    cn_up = _count_cn_units(" ".join(up_cn_chunks))
    cn_rv = _count_cn_units(" ".join(rv_cn_chunks))
    cn_full = _count_cn_units(" ".join(full_cn_chunks))

    raw_up = _count_en_words(" ".join(raw_up_en_chunks)) + cn_up
    raw_rv = _count_en_words(" ".join(raw_rv_en_chunks)) + cn_rv
    raw_full = _count_en_words(" ".join(raw_full_en_chunks)) + cn_full

    if exclude_blue_font:
        final_up = _count_en_words(" ".join(excl_up_en_chunks)) + cn_up
        final_rv = _count_en_words(" ".join(excl_rv_en_chunks)) + cn_rv
        final_full = _count_en_words(" ".join(excl_full_en_chunks)) + cn_full
    else:
        final_up = raw_up
        final_rv = raw_rv
        final_full = raw_full

    if cn_chars_mode:
        raw_full, final_full = raw_cn_chars, kept_cn_chars

    doc_has_highlights = has_highlights
    if full_column_mode:
        has_highlights = False

    if not has_highlights:
        final_up = 0
        final_rv = 0
        total_words = final_full
        excluded_blue_words = max(0, raw_full - final_full) if exclude_blue_font else 0
    else:
        total_words = final_up + final_rv
        excluded_blue_words = max(0, (raw_up + raw_rv) - (final_up + final_rv)) if exclude_blue_font else 0

    return {
        "up_words": int(final_up),
        "rv_words": int(final_rv),
        "full_words": int(final_full),
        "total_words": int(total_words),
        "has_highlights": bool(has_highlights),
        "excluded_blue_words": int(excluded_blue_words),
        "unit": "characters" if cn_chars_mode else "words",
        "doc_has_highlights": bool(doc_has_highlights),
    }


# ---------------------------------------------------------------------------
# Word Counter & Standardized Naming Functions
# ---------------------------------------------------------------------------

def _extract_single_wc_tag_meta(tag_raw: str) -> tuple[str, str]:
    """
    Extract `(prefix, trailing_note)` from a single word-count parenthetical block:
      - `_(RV 4827 words, Quotes)` -> `('RV', ', Quotes')`
      - `_(TR 3811 words)`        -> `('TR', '')`
      - `_(3811 words)`           -> `('', '')`
      - `_(RV 708 words, UP 440 words)` -> `('', '')` (multi-part UP+RV)
    """
    inner = (tag_raw or "").strip(" _")
    if inner.startswith("(") and inner.endswith(")"):
        inner = inner[1:-1].strip()
    m = _SINGLE_WC_TAG_META_RE.match(inner)
    if not m:
        return "", ""
    note = m.group("note") or ""
    if note and _MULTI_WC_SECOND_PART_RE.match(note):
        return "", ""
    pfx = (m.group("pfx") or m.group("pfx2") or "").strip().upper()
    clean_note = ""
    if note:
        note_body = re.sub(r"^\s*[,，]\s*", "", note).strip()
        if note_body:
            clean_note = f", {note_body}"
    return pfx, clean_note


def parse_doc_filename(
    stem: str,
    known_codes: Optional[set[str]] = None,
    strip_draft_prefix: bool = True,
) -> dict:
    """
    Parse a .docx filename stem into structured components:
      - existing_lang: e.g. 'GR' if prefixed with 'GR_', else ''
      - orig_name: clean original document title (without lang prefix, word count tag, or trailing date)
      - existing_date: 8-digit YYYYMMDD if present at the end, else ''
      - had_word_count: True if stem already contained a word count block
      - existing_wc_prefix: e.g. 'RV' / 'TR' / 'PR' / 'UP' if single word-count tag had a prefix
      - existing_wc_note: e.g. ', Quotes' if single word-count tag had a comma note
    """
    s = (stem or "").strip()
    if strip_draft_prefix and s.startswith("初筛_"):
        s = s[len("初筛_") :].strip()

    codes_upper = {c.upper() for c in (known_codes or set())}

    # 1 & 2. Iteratively strip trailing dates, word-count tags (incl. `( words)`), and role suffixes (`_完整版`)
    existing_date = ""
    had_word_count = False
    existing_wc_prefix = ""
    existing_wc_note = ""
    while True:
        prev_s = s
        m_date = _TRAILING_DATE_RE.search(s)
        if m_date:
            raw_dt = m_date.group(1)
            if len(raw_dt) == 8 and not existing_date:
                existing_date = raw_dt
            s = s[: m_date.start()].strip(" _")

        m_wc = _WORD_COUNT_TAG_RE.search(s)
        if m_wc:
            had_word_count = True
            if not existing_wc_prefix and not existing_wc_note:
                existing_wc_prefix, existing_wc_note = _extract_single_wc_tag_meta(m_wc.group(0))
            s = _WORD_COUNT_TAG_RE.sub("", s).strip(" _")

        m_role = _TRAILING_ROLE_SUFFIX_RE.search(s)
        if m_role:
            s = s[: m_role.start()].strip(" _")

        if s == prev_s:
            break

    # 3. Extract leading language code (e.g. 'GR_Document_Title')
    existing_lang = ""
    m_lang = re.match(r"^([A-Za-z]{2,5})_(.+)$", s)
    if m_lang:
        cand_code = m_lang.group(1)
        rest_name = m_lang.group(2).strip()
        if rest_name and (cand_code.upper() in codes_upper or re.fullmatch(r"[A-Z]{2,3}", cand_code)):
            existing_lang = cand_code.upper()
            s = rest_name

    orig_name = s.strip() or (stem or "Document").strip()
    return {
        "existing_lang": existing_lang,
        "orig_name": orig_name,
        "existing_date": existing_date,
        "had_word_count": had_word_count,
        "existing_wc_prefix": existing_wc_prefix,
        "existing_wc_note": existing_wc_note,
    }


def detect_lang_from_text(text: str, lang_entries: list[dict]) -> str:
    t_low = (text or "").lower()
    best_code = ""
    best_len = 0
    for entry in lang_entries:
        code = entry.get("code", "")
        for kw in entry.get("keywords", []):
            k_low = kw.lower().strip()
            if not k_low or len(k_low) <= best_len:
                continue
            if k_low.isascii() and k_low.isalpha():
                if not re.search(rf"(?<![a-z]){re.escape(k_low)}(?![a-z])", t_low):
                    continue
            elif k_low not in t_low:
                continue
            best_code = code
            best_len = len(k_low)
    return best_code


def format_full_words_count_tag(
    full_words: int,
    prefix: str = "",
    note: str = "",
    unit: str = "words",
) -> str:
    """
    Format word-count tag for unhighlighted full-text manuscripts (`has_highlights=False`):
      - prefix='RV', note=', Quotes' -> '(RV 4827 words, Quotes)'
      - prefix='TR', note=''        -> '(TR 3811 words)'
      - prefix='',   note=''        -> '(3811 words)'
    """
    w = max(0, int(full_words or 0))
    if w <= 0:
        return ""
    clean_pfx = re.sub(r"[^A-Za-z]", "", (prefix or "")).upper()
    clean_note = ""
    if note:
        nb = re.sub(r"^\s*[,，]\s*", "", note).strip()
        nb = docx_xml_utils.sanitize_filename_part(nb, fallback="", max_len=40)
        if nb:
            clean_note = f", {nb}"
    if clean_pfx:
        return f"({clean_pfx} {w} {unit}{clean_note})"
    return f"({w} {unit}{clean_note})"


def format_counted_docx_name(
    lang_code: str,
    orig_name: str,
    up_words: int,
    rv_words: int,
    date_yyyymmdd: str,
    custom_count_tag: Optional[str] = None,
    omit_empty_lang_prefix: bool = False,
) -> str:
    """
    Format standard output filename (omitting zero word counts):
      - rv > 0, up > 0 -> {LANG}_{ORIG_NAME}_(RV {rv} words, UP {up} words)_{YYYYMMDD}.docx
      - rv > 0, up == 0 -> {LANG}_{ORIG_NAME}_(RV {rv} words)_{YYYYMMDD}.docx
      - rv == 0, up > 0 -> {LANG}_{ORIG_NAME}_(UP {up} words)_{YYYYMMDD}.docx
      - rv == 0, up == 0 -> {LANG}_{ORIG_NAME}_{YYYYMMDD}.docx
    """
    raw_lang = (lang_code or "").strip().upper()
    has_real_lang = bool(raw_lang) and not (omit_empty_lang_prefix and raw_lang == "XX")
    safe_lang = (
        docx_xml_utils.sanitize_filename_part(raw_lang or "XX", fallback="XX", max_len=16)
        if (has_real_lang or not omit_empty_lang_prefix)
        else ""
    )
    raw_orig = (orig_name or "Document").strip()
    _ellipsis_tok = "\x01ELLIPSIS3\x01"
    # Preserve inline 3-dot ellipsis (e.g. `Questions ... (1)`) while still blocking `..` path traversal
    orig_with_tok = re.sub(r"(?<!\.)\.\.\.(?!\.)", _ellipsis_tok, raw_orig)
    safe_orig = docx_xml_utils.sanitize_filename_part(
        orig_with_tok.replace(_ellipsis_tok, "___ELLIPSIS3___"),
        fallback="Document",
        max_len=155,
    ).replace("___ELLIPSIS3___", "...").strip(" .") or "Document"
    today_str = datetime.now().strftime("%Y%m%d")
    safe_date = docx_xml_utils.sanitize_filename_part((date_yyyymmdd or today_str).strip(), fallback=today_str, max_len=16)
    count_tag = custom_count_tag if custom_count_tag is not None else format_up_rv_count_tag(up_words, rv_words)
    parts = []
    if safe_lang:
        parts.append(safe_lang)
    parts.append(safe_orig)
    if count_tag:
        parts.append(count_tag)
    parts.append(safe_date)
    return "_".join(parts) + ".docx"


def resolve_doc_naming_label(
    naming_mode: str,
    fallback_orig_name: str,
    scattered_keyword: str = "",
    doc_root: Optional[ET.Element] = None,
    docx_path: Optional[Path] = None,
) -> str:
    """
    Compute document label according to `naming_mode` ('keep' | 'full' | 'scattered'):
      - 'full': Row 0 Col 2 English title from `doc_root` / `docx_path` (fallback to `fallback_orig_name`)
      - 'scattered': standard scattered label with optional ` in {kw}` suffix
      - 'keep': `fallback_orig_name`
    """
    mode = (naming_mode or "keep").strip().lower()
    if mode == "scattered":
        base_lbl = "God's words"
        kw = (scattered_keyword or "").strip()
        return f"{base_lbl} in {kw}" if kw else base_lbl
    if mode == "full":
        root_el = doc_root
        if root_el is None and docx_path is not None and Path(docx_path).is_file():
            try:
                root_el, _, _ = docx_xml_utils.load_docx_xml(Path(docx_path))
            except Exception:
                root_el = None
        if root_el is not None:
            en_title = extract_full_article_en_title(root_el)
            if en_title:
                return en_title
        return fallback_orig_name
    return fallback_orig_name


def analyze_docx_word_count(
    docx_path: Path,
    default_lang_code: str = "AUTO",
    keep_existing_lang: bool = True,
    date_yyyymmdd: str = "",
    keep_existing_date: bool = False,
    strip_draft_prefix: bool = True,
    lang_entries: Optional[list[dict]] = None,
    naming_mode: str = "keep",
    scattered_keyword: str = "",
    update_header_lines: bool = False,
    exclude_blue_font: bool = False,
    green_as_rv: bool = False,
    count_mode: str = COUNT_MODE_HIGHLIGHT,
) -> dict:
    """
    Count Col 2 English words (UP=yellow, RV=cyan, or full-text when unhighlighted; punctuation excluded)
    in `docx_path` with optional `exclude_blue_font` (excluding Col 2 blue font + tightly attached punctuation),
    and compute its standardized target filename under `naming_mode` ('keep' | 'full' | 'scattered').
    """
    p = Path(docx_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到文件：{p}")

    entries = lang_entries if lang_entries is not None else load_languages()
    known_codes = {e["code"].upper() for e in entries if e.get("code")}

    cfg = docx_xml_utils.load_config()
    col2_up = cfg.get("col2_up_highlight", "yellow")
    col2_rv = cfg.get("col2_rv_highlight", "cyan")

    root, _, _ = docx_xml_utils.load_docx_xml(p)
    styles_root = docx_xml_utils.load_docx_styles_xml(p)
    wc_stats = count_col2_words_with_options(
        root,
        styles_root=styles_root,
        exclude_blue_font=bool(exclude_blue_font),
        up_color=col2_up,
        rv_color=col2_rv,
        green_as_rv=green_as_rv,
        count_mode=count_mode,
        include_shading=True,
    )
    up_words = wc_stats["up_words"]
    rv_words = wc_stats["rv_words"]
    full_words = wc_stats["full_words"]
    total_words = wc_stats["total_words"]
    has_highlights = wc_stats["has_highlights"]
    excluded_blue_words = wc_stats["excluded_blue_words"]

    parsed = parse_doc_filename(p.stem, known_codes=known_codes, strip_draft_prefix=strip_draft_prefix)

    # Resolve target language code (avoid prepending 'XX_' when original had no lang prefix & AUTO undetected)
    sel_code = (default_lang_code or "AUTO").strip().upper()
    omit_lang_prefix = False
    if keep_existing_lang and parsed["existing_lang"]:
        final_lang = parsed["existing_lang"]
    elif sel_code and sel_code != "AUTO":
        final_lang = sel_code
    else:
        det = detect_lang_from_text(f"{p.parent.name} {parsed['orig_name']}", entries)
        if det or parsed["existing_lang"]:
            final_lang = det or parsed["existing_lang"]
        else:
            final_lang = "XX"
            omit_lang_prefix = True

    # Resolve target date (YYYYMMDD)
    today_str = datetime.now().strftime("%Y%m%d")
    if keep_existing_date and parsed["existing_date"]:
        final_date = parsed["existing_date"]
    else:
        final_date = (date_yyyymmdd or "").strip() or today_str

    target_orig = resolve_doc_naming_label(
        naming_mode=naming_mode,
        fallback_orig_name=parsed["orig_name"],
        scattered_keyword=scattered_keyword,
        doc_root=root,
    )

    custom_tag: Optional[str] = None
    if not has_highlights:
        # A full-column count of a highlighted document must not inherit its old `RV` / `UP` label
        keep_label = wc_stats["unit"] == "words" and not wc_stats["doc_has_highlights"]
        custom_tag = format_full_words_count_tag(
            full_words=full_words,
            prefix=parsed.get("existing_wc_prefix", "") if keep_label else "",
            note=parsed.get("existing_wc_note", "") if keep_label else "",
            unit=wc_stats["unit"],
        )

    new_filename = format_counted_docx_name(
        lang_code=final_lang,
        orig_name=target_orig,
        up_words=up_words,
        rv_words=rv_words,
        date_yyyymmdd=final_date,
        custom_count_tag=custom_tag,
        omit_empty_lang_prefix=omit_lang_prefix,
    )

    return {
        "path": str(p),
        "old_name": p.name,
        "new_name": new_filename,
        "lang_code": final_lang,
        "orig_name": target_orig,
        "raw_orig_name": parsed["orig_name"],
        "naming_mode": (naming_mode or "keep").strip().lower(),
        "update_header_lines": bool(update_header_lines),
        "exclude_blue_font": bool(exclude_blue_font),
        "date_str": final_date,
        "up_words": up_words,
        "rv_words": rv_words,
        "full_words": full_words,
        "total_words": total_words,
        "has_highlights": has_highlights,
        "excluded_blue_words": excluded_blue_words,
        "unit": wc_stats["unit"],
        "had_word_count": parsed["had_word_count"],
    }


def apply_word_count_filename(
    docx_path: Path,
    new_filename: str,
    copy_to_dir: Optional[Path] = None,
    update_header_lines: bool = False,
    exclude_blue_font: bool = False,
) -> tuple[Path, str]:
    """
    Rename `docx_path` in place (or copy to `copy_to_dir`) with `new_filename`.
    When `update_header_lines=True`, also updates the top 'Blue/Yellow highlighted parts...'
    instruction lines inside the saved `.docx`.
    Returns (final_path, action_description).
    """
    src = Path(docx_path).resolve()
    if not src.is_file():
        raise FileNotFoundError(f"原文档不存在：{src}")

    if copy_to_dir is not None:
        out_dir = Path(copy_to_dir).resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        dst = docx_xml_utils.safe_join_output_file(out_dir, new_filename)
        if update_header_lines:
            cfg = docx_xml_utils.load_config()
            col2_up = cfg.get("col2_up_highlight", "yellow")
            col2_rv = cfg.get("col2_rv_highlight", "cyan")
            root, _, ns_pairs = docx_xml_utils.load_docx_xml(src)
            styles_root = docx_xml_utils.load_docx_styles_xml(src)
            comments_root = docx_xml_utils.load_docx_comments_xml(src)
            wc = count_col2_words_with_options(
                root,
                styles_root=styles_root,
                exclude_blue_font=bool(exclude_blue_font),
                up_color=col2_up,
                rv_color=col2_rv,
                include_shading=True,
            )
            update_top_highlight_instruction_lines(root, has_up=(wc["up_words"] > 0), has_rv=(wc["rv_words"] > 0))
            docx_xml_utils.save_docx_xml(src, dst, root, ns_pairs, comments_root=comments_root)
            return dst, "✅ 已更新说明行并另存副本"
        docx_xml_utils.slim_docx_file(src, dst)
        return dst, "✅ 已另存副本（已自动瘦身）"

    dst = docx_xml_utils.safe_join_output_file(src.parent, new_filename)
    same_name = src.name == dst.name

    # Check collision with a DIFFERENT file in the same directory
    if not same_name and dst.exists() and os.path.normcase(str(src)) != os.path.normcase(str(dst)):
        raise FileExistsError(f"同目录下已存在同名文件，为防覆盖已跳过：{dst.name}")

    if update_header_lines:
        cfg = docx_xml_utils.load_config()
        col2_up = cfg.get("col2_up_highlight", "yellow")
        col2_rv = cfg.get("col2_rv_highlight", "cyan")
        root, _, ns_pairs = docx_xml_utils.load_docx_xml(src)
        styles_root = docx_xml_utils.load_docx_styles_xml(src)
        comments_root = docx_xml_utils.load_docx_comments_xml(src)
        wc = count_col2_words_with_options(
            root,
            styles_root=styles_root,
            exclude_blue_font=bool(exclude_blue_font),
            up_color=col2_up,
            rv_color=col2_rv,
            include_shading=True,
        )
        update_top_highlight_instruction_lines(root, has_up=(wc["up_words"] > 0), has_rv=(wc["rv_words"] > 0))
        try:
            docx_xml_utils.save_docx_xml(src, src, root, ns_pairs, comments_root=comments_root)
            if not same_name:
                src.rename(dst)
        except PermissionError as pe:
            raise PermissionError(f"文件正在被 Word 或其他程序占用，请先关闭文档后重试：{src.name}") from pe
        if same_name:
            return src, "✅ 已更新开头说明行（文件名已是最新）"
        return dst, "✅ 已更新说明行与文件名"

    try:
        docx_xml_utils.slim_docx_file(src, src)
        if not same_name:
            src.rename(dst)
    except PermissionError as pe:
        raise PermissionError(f"文件正在被 Word 或其他程序占用，请先关闭文档后重试：{src.name}") from pe

    if same_name:
        return src, "✅ 文件名已是最新（已自动瘦身）"
    return dst, "✅ 已更新文件名"
