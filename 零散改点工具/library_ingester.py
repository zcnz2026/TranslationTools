"""
Scenario 3A: 改点入库（发稿 + 回稿 + 总库 + 可选通读定稿表）

Strict safety & fidelity guarantees:
  1. ZERO mutation to the 3-language library directory (`library_dir` is strictly read-only).
  2. Outputs clean `改前/` (verbatim copies), `改后/` (exact original filenames & dates, surgical
     sentence-level write-back preserving styles/blue quotes/red text/existing shadings),
     `修订稿/` (track changes shown on `改后`, with single / batch-N / per-article options),
     and Step 1A/1B verification reports + annotated diff `.docx`.
  3. Preserves Col 1 Chinese shading color from `回稿` and overlays ONLY onto the corresponding
     span in `改后/` without clearing any pre-existing shadings elsewhere in the library cell.
"""

from __future__ import annotations

import copy
from datetime import datetime
import difflib
import os
from pathlib import Path
import re
import shutil
import sys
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
import library_index  # noqa: E402
import step1_extract_and_diff  # noqa: E402
from ai_client import ApiKeyPool, call_gemini_json  # noqa: E402
from lang_punct_rules import (  # noqa: E402
    classify_sentence_or_clause_end_for_lang,
    clean_punct_spaces_for_lang,
    detect_effective_lang_code,
    ends_with_strict_sentence_stop,
    extract_leading_case_info,
    find_intra_row_lowercase_after_sent_end,
    inspect_docx_files_punct,
    is_case_checked_language,
    normalize_lang_code,
    normalize_special_spaces_in_text,
    normalize_special_spaces_in_xml_root,
    write_punct_inspection_docx_report,
)
from pipeline import ensure_library_index  # noqa: E402
from sheets_reader import (  # noqa: E402
    ColumnMappingConfig,
    GoogleOAuthManager,
    ParsedSheetData,
    ProofreadRow,
    _THAI_HINT_RE,
    clean_cell_spaces,
    has_thai_chars,
    is_google_sheet_url,
    load_proofread_table,
    parse_title_link_table,
)

W = docx_xml_utils.W
W_URI = docx_xml_utils.W_URI
R_URI = docx_xml_utils.R_URI
NS = docx_xml_utils.NS
XML_SPACE = docx_xml_utils.XML_SPACE

RV_HIGHLIGHT_VALS = {"cyan", "blue", "darkCyan"}
STRIP_COL23_HIGHLIGHTS = {"yellow", "cyan", "blue", "darkCyan", "lightGray", "darkGray"}
STRIP_COL23_SHD_FILLS = {"D9EEF7", "DAE9F7", "D9E2F3", "DEEAF6", "BDD7EE", "FFFF00"}
_NO_CHANGE_COMMENT_RE = re.compile(
    r"(不需要改|无需修改|不用改|不用修改|保持原样|原文已准确|无须修改|no\s*change|no\s*need\s*to\s*change|keep\s*original|already\s*accurate)",
    re.IGNORECASE,
)
_SENT_SPLIT_RE = re.compile(r"(?<=[.!?。？！；;।॥။۔؟])\s+")
_PUNCT_SPACE_RE = re.compile(r"[ \t]+([,;:!?，。；：！？]|\.(?!\.))")
_PUNCT_SPACE_NO_COLON_RE = re.compile(r"[ \t]+([,;!?，。；！？]|\.(?!\.))")
_DEVANAGARI_RE = re.compile(r"[\u0900-\u097F]")
_DOUBLE_SPACE_RE = re.compile(r"[ \t]{2,}")
_TOKEN_RE = re.compile(r"\S+|\s+")
_CN_CHAR_OR_WORD_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|[A-Za-z0-9]+|\s+|[^\w\s]")


def has_devanagari_chars(text: str) -> bool:
    """Return True if `text` contains Devanagari script (`U+0900..U+097F`, e.g. Hindi/Nepali/Marathi)."""
    return bool(text and _DEVANAGARI_RE.search(str(text)))


def _clean_punct_spaces_lang_aware(text: str, lang_code: str = "") -> str:
    """
    Language-aware horizontal space & punctuation cleaner:
      - French (`FR` / `HT`): strictly preserves single spaces before `; : ! ? » %` and after `«`.
      - Devanagari (`HI` / `NE` / `MR`): strictly preserves single spaces before `:`.
      - Thai (`TH`): strictly preserves double spaces.
      - Khmer (`KM`): strictly preserves space before `។ល។`.
      - Japanese (`JA`): strictly preserves full-width space `U+3000` after mid-sentence `？！`.
    """
    if not text:
        return ""
    return clean_punct_spaces_for_lang(text, lang_code=lang_code)


def _needs_xml_space_preserve(text: Optional[str]) -> bool:
    """Return True if `<w:t>` / `<w:delText>` needs `xml:space="preserve"` (leading/trailing ws, double spaces, or tabs)."""
    if not text:
        return False
    return bool(text[0].isspace() or text[-1].isspace() or "  " in text or "\t" in text)


def ensure_xml_space_preserve_in_element(root: Optional[ET.Element]) -> None:
    """Ensure every `<w:t>` and `<w:delText>` with leading/trailing or consecutive spaces sets `xml:space="preserve"`."""
    if root is None:
        return
    t_tags = {f"{W}t", f"{W}delText"}
    for el in root.iter():
        if el.tag in t_tags and _needs_xml_space_preserve(el.text):
            el.set(XML_SPACE, "preserve")


def is_thai_target(lang_code: str = "", *names_or_texts: str) -> bool:
    """Return True if `lang_code == 'TH'`, any path/filename hints Thai, or any text contains Thai script (`U+0E00..U+0E7F`)."""
    if (lang_code or "").strip().upper() == "TH":
        return True
    for item in names_or_texts:
        if not item:
            continue
        s = str(item)
        if has_thai_chars(s) or _THAI_HINT_RE.search(s):
            return True
    return False


# ---------------------------------------------------------------------------
# Low-level XML helpers (reject revisions, unwrap SDT, comments, surgical diff)
# ---------------------------------------------------------------------------

_BLOCK_LEVEL_CONTAINER_LOCALS = {"body", "tc", "txbxContent", "comment", "ftr", "hdr", "footnote", "endnote"}
_INLINE_RUN_LOCALS = {
    "r", "ins", "del", "hyperlink", "fldSimple", "smartTag",
    "commentRangeStart", "commentRangeEnd", "bookmarkStart", "bookmarkEnd", "proofErr",
}


def unwrap_sdt_in_element(el: Optional[ET.Element]) -> int:
    """
    Schema-safely unwrap all `<w:sdt>` content controls inside `el` (innermost-first):
      - Inside `<w:p>`: hoists inner `<w:p>` children directly so `<w:p>` never nests inside `<w:p>`.
      - Inside `<w:tc>` / `<w:body>`: wraps orphan inline runs (`<w:r>`, `<w:commentRangeStart>`, etc.)
        in `<w:p>` so Word never reports "无法读取的内容" (corrupt block-level run).
    """
    if el is None:
        return 0
    unwrapped = 0
    while True:
        parent_map = {child: parent for parent in el.iter() for child in parent}
        target_pair: Optional[Tuple[ET.Element, ET.Element]] = None
        for cand in el.iter():
            if cand is not el and cand.tag.split("}")[-1] == "sdt":
                has_nested = any(sub is not cand and sub.tag.split("}")[-1] == "sdt" for sub in cand.iter())
                if not has_nested:
                    par = parent_map.get(cand)
                    if par is not None:
                        target_pair = (par, cand)
                        break
        if target_pair is None:
            break
        parent, sdt = target_pair
        p_loc = parent.tag.split("}")[-1]
        idx = list(parent).index(sdt)
        sdt_content = sdt.find("w:sdtContent", NS)
        raw_children = list(sdt_content) if sdt_content is not None else []
        replacement: List[ET.Element] = []
        if p_loc == "p":
            for ch in raw_children:
                c_loc = ch.tag.split("}")[-1]
                if c_loc == "p":
                    for sub in list(ch):
                        if sub.tag.split("}")[-1] != "pPr":
                            replacement.append(sub)
                elif c_loc != "tbl":
                    replacement.append(ch)
        elif p_loc in _BLOCK_LEVEL_CONTAINER_LOCALS:
            inline_buf: List[ET.Element] = []
            for ch in raw_children:
                c_loc = ch.tag.split("}")[-1]
                if c_loc in _INLINE_RUN_LOCALS:
                    inline_buf.append(ch)
                else:
                    if inline_buf:
                        wrap_p = ET.Element(f"{W}p")
                        for it in inline_buf:
                            wrap_p.append(it)
                        replacement.append(wrap_p)
                        inline_buf = []
                    replacement.append(ch)
            if inline_buf:
                wrap_p = ET.Element(f"{W}p")
                for it in inline_buf:
                    wrap_p.append(it)
                replacement.append(wrap_p)
        else:
            replacement = raw_children

        parent.remove(sdt)
        for offset, new_ch in enumerate(replacement):
            parent.insert(idx + offset, new_ch)
        unwrapped += 1
    return unwrapped


def reject_all_revisions_in_cell(tc: ET.Element) -> None:
    """
    Reject all Word track changes in `tc`:
      - Remove `<w:ins>` elements completely.
      - Unwrap `<w:del>` elements and convert `<w:delText>` back to `<w:t>`.
    """
    unwrap_sdt_in_element(tc)
    for p in tc.findall(".//w:p", NS):
        new_children: List[ET.Element] = []
        for ch in list(p):
            loc = ch.tag.split("}")[-1]
            if loc == "ins":
                continue
            elif loc == "del":
                for sub in list(ch):
                    sub_loc = sub.tag.split("}")[-1]
                    if sub_loc == "r":
                        for dt in sub.findall("w:delText", NS):
                            dt.tag = f"{W}t"
                            if _needs_xml_space_preserve(dt.text):
                                dt.set(XML_SPACE, "preserve")
                        new_children.append(sub)
                    elif sub_loc in ("commentRangeStart", "commentRangeEnd"):
                        new_children.append(sub)
            else:
                new_children.append(ch)
        for ch in list(p):
            p.remove(ch)
        for ch in new_children:
            p.append(ch)


def accept_all_revisions_in_cell_safe(tc: ET.Element) -> None:
    """Unwrap `<w:sdt>`, accept all track changes in `tc`, and preserve `xml:space` on multi-space `<w:t>` runs."""
    unwrap_sdt_in_element(tc)
    docx_xml_utils.accept_all_revisions_in_cell(tc)
    ensure_xml_space_preserve_in_element(tc)


def strip_comments_in_cell(tc: ET.Element) -> None:
    """Remove all `<w:commentRangeStart>`, `<w:commentRangeEnd>`, and `<w:commentReference>` runs from `tc`."""
    for p in tc.findall(".//w:p", NS):
        for ch in list(p):
            loc = ch.tag.split("}")[-1]
            if loc in ("commentRangeStart", "commentRangeEnd"):
                p.remove(ch)
            elif loc == "r":
                for cref in list(ch.findall("w:commentReference", NS)):
                    ch.remove(cref)
                if not ch.findall("w:t", NS) and not ch.findall("w:delText", NS) and not ch.findall("w:br", NS) and not ch.findall("w:tab", NS):
                    if all(sub.tag.split("}")[-1] == "rPr" for sub in ch):
                        p.remove(ch)


def get_cell_comment_texts(tc: ET.Element, comments_map: Dict[str, ET.Element]) -> List[str]:
    """Return plain text strings of all Word comments anchored in `tc`."""
    if not comments_map:
        return []
    ids: List[str] = []
    for tag in ("commentRangeStart", "commentReference"):
        for el in tc.findall(f".//w:{tag}", NS):
            cid = el.attrib.get(f"{W}id", "")
            if cid and cid not in ids:
                ids.append(cid)
    out: List[str] = []
    for cid in ids:
        c_el = comments_map.get(cid)
        if c_el is not None:
            txt = "".join(t.text or "" for t in c_el.findall(".//w:t", NS)).strip()
            if txt:
                out.append(txt)
    return out


def extract_non_cyan_rejected_text(tc: ET.Element) -> Tuple[str, bool]:
    """
    Return `(rejected_text_excluding_cyan_runs, has_cyan)` from a sent-draft Col 2 cell.
    Cyan (`RV`) regions in `发稿` are allowed to differ from the library, so Step 1A compares
    only the non-cyan portion when checking whether the library changed since dispatch.
    """
    work = copy.deepcopy(tc)
    has_cyan = False
    for hl in work.findall(".//w:rPr/w:highlight", NS):
        if hl.attrib.get(f"{W}val") in RV_HIGHLIGHT_VALS:
            has_cyan = True
            break
    reject_all_revisions_in_cell(work)
    if not has_cyan:
        return docx_xml_utils.get_cell_plain_text(work), False

    para_parts: List[str] = []
    for p in work.findall("w:p", NS):
        buf: List[str] = []
        for r in p.findall(".//w:r", NS):
            hl = r.find("./w:rPr/w:highlight", NS)
            if hl is not None and hl.attrib.get(f"{W}val") in RV_HIGHLIGHT_VALS:
                continue
            buf.append("".join(t.text or "" for t in r.findall("w:t", NS)))
        para_parts.append("".join(buf))
    return "\n".join(para_parts), True


def cell_has_sent_edits(tc2: ET.Element) -> bool:
    """Return True if sent-draft Col 2 cell contains track changes or UP/RV highlights."""
    if tc2.find(".//w:ins", NS) is not None or tc2.find(".//w:del", NS) is not None:
        return True
    for hl in tc2.findall(".//w:rPr/w:highlight", NS):
        if hl.attrib.get(f"{W}val") in ({"yellow"} | RV_HIGHLIGHT_VALS):
            return True
    return False


def cell_has_cyan_rv(tc2: ET.Element) -> bool:
    for hl in tc2.findall(".//w:rPr/w:highlight", NS):
        if hl.attrib.get(f"{W}val") in RV_HIGHLIGHT_VALS:
            return True
    return False


def _norm_compare_text(s: str, preserve_double_spaces: bool = False) -> str:
    raw = (s or "").replace("\u00A0", " ").replace("\r\n", "\n").replace("\r", "\n")
    keep_dbl = preserve_double_spaces or has_thai_chars(raw)
    if not keep_dbl:
        raw = re.sub(r"[ \t]+", " ", raw)
    lines = [ln.strip(" \t") for ln in raw.split("\n") if ln.strip()]
    return "\n".join(lines)


def _norm_compare_flat_ws(s: str, preserve_double_spaces: bool = False, lang_code: str = "") -> str:
    """
    Normalize text for consistency comparison by treating paragraph breaks (`\\n`) and multiple spaces
    identically to single spaces (unless `preserve_double_spaces` / Thai, where internal double spaces are significant
    sentence stops and must NOT be equated to single spaces!).
    """
    raw = normalize_special_spaces_in_text(s or "", lang_code=lang_code)
    if preserve_double_spaces or has_thai_chars(raw):
        flat = re.sub(r"[ \t]*[\r\n]+[ \t]*", "  ", raw).strip(" \t\r\n")
        return flat
    s_clean = re.sub(r"\s+", " ", raw).strip()
    s_clean = _clean_punct_spaces_lang_aware(s_clean, lang_code=lang_code)
    return s_clean


def _align_sent_text_breaks_to_library(sent_text: str, lib_text: str, preserve_double_spaces: bool = False) -> str:
    """
    If `sent_text` has identical wording to `lib_text` modulo artificial paragraph breaks (`\\n\\n`),
    return `lib_text` so Step 1B / Step 3 diffs never produce fake newline revisions or boundary collisions.
    """
    if not sent_text or not lib_text:
        return sent_text
    keep_dbl = preserve_double_spaces or has_thai_chars(sent_text) or has_thai_chars(lib_text)
    if keep_dbl:
        l_norm = (lib_text or "").replace("\u00A0", " ").strip()
        s_norm = (sent_text or "").replace("\u00A0", " ").strip()
        if s_norm == l_norm:
            return lib_text
        # Check if artificial RV `\n+` breaks in `sent_text` correspond to `"  "` or `" "` in `lib_text`
        for joiner in ("  ", " "):
            if re.sub(r"[ \t]*[\r\n]+[ \t]*", joiner, s_norm).strip() == l_norm:
                return lib_text
        # Also allow mixed `" "` / `"  "` ONLY at `\n+` break positions while keeping all non-newline spaces exact
        parts = [re.escape(p) for p in re.split(r"[ \t]*[\r\n]+[ \t]*", s_norm) if p]
        if len(parts) >= 2:
            pat = r"^(?:" + r"[ ]{1,2}".join(parts) + r")$"
            if re.match(pat, l_norm):
                return lib_text
        return sent_text
    if _norm_compare_flat_ws(sent_text) == _norm_compare_flat_ws(lib_text):
        return lib_text
    return sent_text


def _extract_rejected_cyan_segments(tc2: ET.Element) -> Tuple[str, bool, List[Tuple[str, bool]]]:
    """
    Reject all Word revisions in `tc2` first, then extract contiguous `(text, is_cyan_rv)` segments
    (bridging pure whitespace between two adjacent cyan runs so each cyan sentence forms a single segment).
    """
    work = copy.deepcopy(tc2)
    reject_all_revisions_in_cell(work)
    full_rej = docx_xml_utils.get_cell_plain_text(work)

    raw_chunks: List[Tuple[str, bool]] = []
    paras = work.findall("w:p", NS)
    for p_i, p in enumerate(paras):
        for r in p.findall(".//w:r", NS):
            txt = "".join(t.text or "" for t in r.findall("w:t", NS))
            if not txt:
                continue
            hl = r.find("./w:rPr/w:highlight", NS)
            is_rv = bool(hl is not None and hl.attrib.get(f"{W}val") in RV_HIGHLIGHT_VALS)
            if raw_chunks and raw_chunks[-1][1] == is_rv:
                raw_chunks[-1] = (raw_chunks[-1][0] + txt, is_rv)
            else:
                raw_chunks.append((txt, is_rv))
        if p_i < len(paras) - 1:
            if raw_chunks and not raw_chunks[-1][1]:
                raw_chunks[-1] = (raw_chunks[-1][0] + "\n", False)
            else:
                raw_chunks.append(("\n", False))

    if not any(ic for _, ic in raw_chunks):
        return full_rej, False, [(full_rej, False)] if full_rej else []

    # Bridge whitespace-only chunks sandwiched between two cyan chunks
    bridged = list(raw_chunks)
    for idx in range(1, len(bridged) - 1):
        txt_c, ic_c = bridged[idx]
        if not ic_c and not txt_c.strip() and bridged[idx - 1][1] and bridged[idx + 1][1]:
            bridged[idx] = (txt_c, True)

    merged: List[Tuple[str, bool]] = []
    for txt_c, ic_c in bridged:
        if merged and merged[-1][1] == ic_c:
            merged[-1] = (merged[-1][0] + txt_c, ic_c)
        else:
            merged.append((txt_c, ic_c))

    return full_rej, True, merged


def analyze_sent_col2_vs_library(sent_tc2: ET.Element, lib_c2_text: str) -> dict:
    """
    Step 1A + Step 1B English Analyzer:
      1. Rejects all `<w:ins>` / `<w:del>` revisions on `sent_tc2`.
      2. Compares rejected `sent_tc2` against `lib_c2_text` (`三语总库` current Col 2):
         - Cyan (`RV`) spans in `发稿` naturally differ from `lib_c2_text` (generating revisions on cyan);
         - Automatically ACCEPTS those Cyan (`RV`) revisions;
         - Checks whether ANY remaining non-cyan revisions exist (`has_remaining_diff`).
      3. Simultaneously reconstructs:
         - `step1a_target`: text with Cyan (`RV`) revisions accepted, so `render_diff_track_changes_into_cell(s_c2_rej, step1a_target)`
           renders ONLY the remaining non-cyan library mismatches!
         - `true_old_baseline`: pre-dispatch English text where non-cyan parts come from `sent_tc2` (rejected)
           and Cyan (`RV`) parts come from `lib_c2_text` (the library's original English before RV rewrite),
           so Step 1B (`true_old_baseline -> ret_c2_clean`) shows full revisions on Cyan (`RV`) sentences AND
           Step 3 `merge_keep_library_text` never reverts Cyan (`RV`) back to old library English!
    """
    s_rej, has_cyan, segs = _extract_rejected_cyan_segments(sent_tc2)
    norm_s_flat = _norm_compare_flat_ws(s_rej)
    norm_l_flat = _norm_compare_flat_ws(lib_c2_text)

    if not lib_c2_text.strip():
        return {
            "sent_rej": s_rej,
            "has_cyan": has_cyan,
            "is_excerpt": False,
            "has_remaining_diff": False,
            "step1a_target": s_rej,
            "true_old_baseline": s_rej,
        }

    if not has_cyan:
        is_exc = bool(norm_s_flat and norm_s_flat != norm_l_flat and norm_s_flat in norm_l_flat)
        eq_flat = (norm_s_flat == norm_l_flat)
        has_diff = (not eq_flat) and (not is_exc)
        return {
            "sent_rej": s_rej,
            "has_cyan": False,
            "is_excerpt": is_exc,
            "has_remaining_diff": has_diff,
            "step1a_target": lib_c2_text if has_diff else s_rej,
            "true_old_baseline": _align_sent_text_breaks_to_library(s_rej, lib_c2_text) if eq_flat else s_rej,
        }

    # All-cyan cell (100% of sent_tc2 is highlighted cyan, zero non-cyan anchors)
    nc_indices = [i for i, (tx, ic) in enumerate(segs) if not ic and tx.strip()]
    if not nc_indices:
        is_exc = len(lib_c2_text.strip()) > len(s_rej.strip()) * 2.5 + 120
        return {
            "sent_rej": s_rej,
            "has_cyan": True,
            "is_excerpt": is_exc,
            "has_remaining_diff": False,  # Accepting cyan leaves 0 remaining revisions
            "step1a_target": s_rej,
            "true_old_baseline": s_rej if is_exc else lib_c2_text,
        }

    # Anchor each non-empty non-cyan segment in `lib_c2_text` in monotonic order
    anchors: Dict[int, Tuple[int, int]] = {}
    search_cur = 0
    all_nc_exact = True
    for idx in nc_indices:
        seg_txt = segs[idx][0]
        core = seg_txt.strip()
        loc = docx_xml_utils.find_fuzzy_substring_span(lib_c2_text, core, search_from=search_cur)
        if loc is not None:
            anchors[idx] = loc
            search_cur = loc[1]
        else:
            all_nc_exact = False

    if all_nc_exact and len(anchors) == len(nc_indices):
        first_nc = nc_indices[0]
        last_nc = nc_indices[-1]
        first_starts_at_zero = (first_nc == 0)
        last_ends_at_end = (last_nc == len(segs) - 1)
        leading_unquoted = lib_c2_text[: anchors[first_nc][0]].strip() if first_starts_at_zero else ""
        trailing_unquoted = lib_c2_text[anchors[last_nc][1] :].strip() if last_ends_at_end else ""
        is_exc = bool(leading_unquoted or trailing_unquoted)

        # Build `true_old_baseline` by replacing each cyan span with the exact library gap between surrounding non-cyan anchors!
        baseline_parts: List[str] = []
        for i, (tx, ic) in enumerate(segs):
            if not ic:
                baseline_parts.append(tx)
            else:
                # Find nearest preceding & following anchored non-cyan segments
                prev_nc = max((k for k in anchors if k < i), default=None)
                next_nc = min((k for k in anchors if k > i), default=None)
                gap_s = anchors[prev_nc][1] if prev_nc is not None else 0
                gap_e = anchors[next_nc][0] if next_nc is not None else len(lib_c2_text)
                lib_gap = lib_c2_text[gap_s:gap_e]
                # Preserve leading/trailing spaces consistently with `tx`
                lead_ws = tx[: len(tx) - len(tx.lstrip())]
                trail_ws = tx[len(tx.rstrip()) :]
                baseline_parts.append(lead_ws + lib_gap.strip() + trail_ws if lib_gap.strip() else tx)

        return {
            "sent_rej": s_rej,
            "has_cyan": True,
            "is_excerpt": is_exc,
            "has_remaining_diff": False,
            "step1a_target": s_rej,
            "true_old_baseline": "".join(baseline_parts),
        }

    # At least one non-cyan segment differed from `lib_c2_text` -> real library modification in non-cyan region!
    # Reconstruct `step1a_target` (accepting cyan segments while keeping library's modified non-cyan segments)
    # and `true_old_baseline` via token-level alignment of non-cyan tokens.
    s_tok_pairs: List[Tuple[str, bool]] = []
    for tx, ic in segs:
        for tk_s in _TOKEN_RE.findall(tx):
            s_tok_pairs.append((tk_s, ic))
    s_toks = [t for t, _ in s_tok_pairs]
    l_toks = _TOKEN_RE.findall(lib_c2_text)
    sm = difflib.SequenceMatcher(None, s_toks, l_toks, autojunk=False)

    step1a_out: List[str] = []
    baseline_out: List[str] = []
    has_rem = False

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        s_piece = "".join(s_toks[i1:i2])
        l_piece = "".join(l_toks[j1:j2])
        if tag == "equal":
            step1a_out.append(s_piece)
            baseline_out.append(s_piece)
            continue
        if _norm_compare_flat_ws(s_piece) == _norm_compare_flat_ws(l_piece):
            step1a_out.append(s_piece)
            baseline_out.append(l_piece)
            continue
        touches_cyan = any(ic for _, ic in s_tok_pairs[i1:i2] if _.strip())
        if not touches_cyan and not s_piece.strip():
            left_cy = next((ic for tx, ic in reversed(s_tok_pairs[:i1]) if tx.strip()), False)
            right_cy = next((ic for tx, ic in s_tok_pairs[i2:] if tx.strip()), False)
            touches_cyan = bool(left_cy or right_cy)
        if touches_cyan:
            # Accept cyan revision for Step 1A; record library old English for Step 1B/3 baseline
            step1a_out.append(s_piece)
            baseline_out.append(l_piece)
        else:
            has_rem = True
            step1a_out.append(l_piece)
            baseline_out.append(s_piece)

    return {
        "sent_rej": s_rej,
        "has_cyan": True,
        "is_excerpt": False,
        "has_remaining_diff": has_rem,
        "step1a_target": "".join(step1a_out),
        "true_old_baseline": "".join(baseline_out),
    }


def _norm_cn_key(s: str) -> str:
    return re.sub(r"[\s\u3000\u00A0]+", "", (s or "").strip())


def _make_after_prefixed_filename(name: str) -> str:
    """Ensure every output file under `改后/` is prefixed with `改后_` while avoiding double-prefixing."""
    nm = (name or "").strip()
    return nm if nm.startswith("改后_") else f"改后_{nm}"


def extract_col1_shading_spans(tc1: ET.Element) -> Tuple[Optional[str], List[Tuple[str, str]]]:
    """
    Extract non-marker Col 1 Chinese shading colors from `回稿`:
      - Ignores scattered-revision extraction filter light-blue markers (`STRIP_COL23_SHD_FILLS` such as `DAE9F7`),
        so library original Col 1 shadings/highlights remain untouched unless custom non-marker shading exists.
      - Returns `(cell_level_fill_hex_or_None, [(shaded_text_snippet, fill_hex), ...])`.
    """
    ignore_fills = {"AUTO", "FFFFFF", "NONE"} | STRIP_COL23_SHD_FILLS
    cell_fill: Optional[str] = None
    tc_pr = tc1.find("w:tcPr", NS)
    if tc_pr is not None:
        shd = tc_pr.find("w:shd", NS)
        if shd is not None:
            fv = (shd.attrib.get(f"{W}fill") or "").strip().upper()
            if fv and fv not in ignore_fills:
                cell_fill = fv

    run_spans: List[Tuple[str, str]] = []
    for p in tc1.findall("w:p", NS):
        p_fill: Optional[str] = None
        p_pr = p.find("w:pPr", NS)
        if p_pr is not None:
            pshd = p_pr.find("w:shd", NS)
            if pshd is not None:
                fv = (pshd.attrib.get(f"{W}fill") or "").strip().upper()
                if fv and fv not in ignore_fills:
                    p_fill = fv
        if p_fill:
            ptxt = "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()
            if ptxt:
                run_spans.append((ptxt, p_fill))
                continue

        cur_txt = ""
        cur_fill = ""
        for r in p.findall(".//w:r", NS):
            txt = "".join(t.text or "" for t in r.findall("w:t", NS))
            if not txt:
                continue
            rshd = r.find("./w:rPr/w:shd", NS)
            fv = (rshd.attrib.get(f"{W}fill") or "").strip().upper() if rshd is not None else ""
            if fv in ignore_fills:
                fv = ""
            if fv == cur_fill:
                cur_txt += txt
            else:
                if cur_fill and cur_txt.strip():
                    run_spans.append((cur_txt.strip(), cur_fill))
                cur_fill = fv
                cur_txt = txt
        if cur_fill and cur_txt.strip():
            run_spans.append((cur_txt.strip(), cur_fill))

    return cell_fill, run_spans


def apply_col1_shading_overlay(
    target_tc1: ET.Element,
    cell_fill: Optional[str],
    run_spans: Sequence[Tuple[str, str]],
) -> int:
    """
    Overlay Col 1 Chinese shading colors onto `target_tc1` WITHOUT clearing any pre-existing
    shadings/highlights elsewhere in `target_tc1`.
    Returns count of overlaid spans.
    """
    applied = 0
    if cell_fill:
        tc_pr = target_tc1.find("w:tcPr", NS)
        if tc_pr is None:
            tc_pr = ET.Element(f"{W}tcPr")
            target_tc1.insert(0, tc_pr)
        for old_shd in list(tc_pr.findall("w:shd", NS)):
            tc_pr.remove(old_shd)
        ET.SubElement(tc_pr, f"{W}shd", {f"{W}val": "clear", f"{W}color": "auto", f"{W}fill": cell_fill})
        applied += 1

    if not run_spans:
        return applied

    full_txt = docx_xml_utils.get_cell_plain_text(target_tc1)
    if not full_txt.strip():
        return applied

    char_spans: List[Tuple[int, int, str]] = []
    cursor = 0
    for snippet, fill_hex in run_spans:
        loc = docx_xml_utils.find_fuzzy_substring_span(full_txt, snippet, search_from=cursor)
        if loc is None and cursor > 0:
            loc = docx_xml_utils.find_fuzzy_substring_span(full_txt, snippet, search_from=0)
        if loc is not None:
            s_i, e_i = loc
            char_spans.append((s_i, e_i, f"shd:{fill_hex}"))
            cursor = e_i
            applied += 1

    if char_spans:
        # Apply overlay WITHOUT stripping existing shadings/highlights outside `char_spans`
        _overlay_run_shading_preserve_existing(target_tc1, char_spans)
    return applied


def _overlay_run_shading_preserve_existing(
    tc: ET.Element,
    char_spans: Sequence[Tuple[int, int, str]],
) -> None:
    """Apply `shd:HEX` to exact `[start, end)` character intervals in `tc` while preserving all existing formatting & shadings outside those intervals."""
    if not char_spans:
        return

    full_len = len(docx_xml_utils.get_cell_plain_text(tc))
    overlay_arr: List[Optional[str]] = [None] * full_len
    for s_i, e_i, spec in char_spans:
        fill = spec[4:] if spec.startswith("shd:") else spec
        for idx in range(max(0, s_i), min(full_len, e_i)):
            overlay_arr[idx] = fill

    pos = 0
    paras = tc.findall("w:p", NS)
    for p_idx, p in enumerate(paras):
        new_children: List[ET.Element] = []
        for ch in list(p):
            loc = ch.tag.split("}")[-1]
            if loc != "r":
                new_children.append(ch)
                continue
            r_txt = "".join(t.text or "" for t in ch.findall("w:t", NS))
            if not r_txt:
                new_children.append(ch)
                continue
            r_len = len(r_txt)
            seg_fills = [overlay_arr[pos + i] if (pos + i) < full_len else None for i in range(r_len)]
            pos += r_len
            if all(f is None for f in seg_fills):
                new_children.append(ch)
                continue
            base_rPr = ch.find("w:rPr", NS)
            # Group consecutive chars with identical overlay fill
            i = 0
            while i < r_len:
                j = i + 1
                while j < r_len and seg_fills[j] == seg_fills[i]:
                    j += 1
                piece = r_txt[i:j]
                ov_fill = seg_fills[i]
                if ov_fill is None:
                    r_copy = copy.deepcopy(ch)
                    for old_t in list(r_copy.findall("w:t", NS)):
                        r_copy.remove(old_t)
                    t_el = ET.SubElement(r_copy, f"{W}t")
                    t_el.text = piece
                    if _needs_xml_space_preserve(piece):
                        t_el.set(XML_SPACE, "preserve")
                    new_children.append(r_copy)
                else:
                    r_copy = copy.deepcopy(ch)
                    for old_t in list(r_copy.findall("w:t", NS)):
                        r_copy.remove(old_t)
                    rPr = r_copy.find("w:rPr", NS)
                    if rPr is None:
                        rPr = ET.Element(f"{W}rPr")
                        r_copy.insert(0, rPr)
                    docx_xml_utils.insert_rpr_child_ordered(
                        rPr,
                        ET.Element(f"{W}shd", {f"{W}val": "clear", f"{W}color": "auto", f"{W}fill": ov_fill}),
                    )
                    t_el = ET.SubElement(r_copy, f"{W}t")
                    t_el.text = piece
                    if _needs_xml_space_preserve(piece):
                        t_el.set(XML_SPACE, "preserve")
                    new_children.append(r_copy)
                i = j
        for ch in list(p):
            p.remove(ch)
        for ch in new_children:
            p.append(ch)
        if p_idx < len(paras) - 1:
            pos += 1  # newline between paragraphs


# ---------------------------------------------------------------------------
# Surgical Sentence/Token-Level Write-Back (Preserves Library Inline Styles!)
# ---------------------------------------------------------------------------

def _flatten_paragraph_chars(p: ET.Element) -> List[Tuple[str, Optional[ET.Element]]]:
    """Return list of `(char, rPr_element_or_None)` for all `<w:r>/<w:t>` text in paragraph `p`."""
    out: List[Tuple[str, Optional[ET.Element]]] = []
    for r in p.findall(".//w:r", NS):
        rPr = r.find("w:rPr", NS)
        txt = "".join(t.text or "" for t in r.findall("w:t", NS))
        for ch in txt:
            out.append((ch, rPr))
    return out


def _build_runs_from_char_styles(
    items: Sequence[Tuple[str, Optional[ET.Element]]],
    fallback_rPr: Optional[ET.Element],
) -> List[ET.Element]:
    """Coalesce adjacent `(char, rPr)` pairs sharing identical XML rPr into `<w:r>` elements."""
    if not items:
        return []
    runs: List[ET.Element] = []
    cur_txt: List[str] = []
    cur_key: Optional[str] = None
    cur_rPr: Optional[ET.Element] = None

    def _flush():
        if not cur_txt:
            return
        s = "".join(cur_txt)
        r_el = ET.Element(f"{W}r")
        use_rPr = cur_rPr if cur_rPr is not None else fallback_rPr
        if use_rPr is not None:
            r_el.append(copy.deepcopy(use_rPr))
        t_el = ET.SubElement(r_el, f"{W}t")
        t_el.text = s
        if _needs_xml_space_preserve(s):
            t_el.set(XML_SPACE, "preserve")
        runs.append(r_el)

    for ch, rPr in items:
        key = ET.tostring(rPr, encoding="unicode") if rPr is not None else "__NONE__"
        if cur_txt and key == cur_key:
            cur_txt.append(ch)
        else:
            _flush()
            cur_txt = [ch]
            cur_key = key
            cur_rPr = rPr
    _flush()
    return runs


def surgical_update_paragraph_text(
    p: ET.Element,
    new_text: str,
    fallback_rPr: Optional[ET.Element] = None,
    char_granular: bool = False,
) -> bool:
    """
    Surgically update paragraph `p` from its current text to `new_text` using token-level diff
    (or CJK character-level diff when `char_granular=True`), preserving every untouched run's
    exact `<w:rPr>` (font, size, blue quotes, red text, bold, italic, existing shading/highlights).
    Inserted/replaced tokens inherit the nearest neighboring run's `<w:rPr>`!
    Returns True if text actually changed.
    """
    char_styles = _flatten_paragraph_chars(p)
    old_text = "".join(c for c, _ in char_styles)
    if old_text == new_text:
        return False

    tok_re = _CN_CHAR_OR_WORD_RE if char_granular else _TOKEN_RE
    old_tokens = tok_re.findall(old_text)
    new_tokens = tok_re.findall(new_text)

    # Map each old token to its slice in char_styles
    old_tok_slices: List[List[Tuple[str, Optional[ET.Element]]]] = []
    pos = 0
    for tok in old_tokens:
        old_tok_slices.append(char_styles[pos : pos + len(tok)])
        pos += len(tok)

    sm = difflib.SequenceMatcher(None, old_tokens, new_tokens, autojunk=False)
    out_chars: List[Tuple[str, Optional[ET.Element]]] = []
    default_rPr = char_styles[0][1] if char_styles else fallback_rPr

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for oi in range(i1, i2):
                out_chars.extend(old_tok_slices[oi])
        elif tag in ("replace", "insert"):
            # Pick inherited style from replaced span first, else nearest preceding/following token
            inh_rPr = default_rPr
            if tag == "replace" and i1 < i2 and old_tok_slices[i1]:
                inh_rPr = old_tok_slices[i1][0][1]
            elif i1 > 0 and old_tok_slices[i1 - 1]:
                inh_rPr = old_tok_slices[i1 - 1][-1][1]
            elif i2 < len(old_tok_slices) and old_tok_slices[i2]:
                inh_rPr = old_tok_slices[i2][0][1]
            for nj in range(j1, j2):
                for ch in new_tokens[nj]:
                    out_chars.append((ch, inh_rPr))
        elif tag == "delete":
            continue

    pPr = p.find("w:pPr", NS)
    preserved_note_runs = [
        copy.deepcopy(r_n)
        for r_n in p.findall("w:r", NS)
        if (r_n.find("w:footnoteReference", NS) is not None or r_n.find("w:endnoteReference", NS) is not None)
        and not r_n.findall("w:t", NS)
    ]
    for ch in list(p):
        if ch is not pPr:
            p.remove(ch)
    for r_el in _build_runs_from_char_styles(out_chars, fallback_rPr=default_rPr):
        p.append(r_el)
    for r_n in preserved_note_runs:
        p.append(r_n)
    return True


def surgical_update_cell_text(tc: ET.Element, new_text: str, char_granular: bool = False) -> bool:
    """
    Update cell `tc` to `new_text` surgically paragraph-by-paragraph without clobbering
    untouched paragraphs or inline formatting (blue quotes, red text, existing shadings/highlights).
    """
    accept_all_revisions_in_cell_safe(tc)
    paras = tc.findall("w:p", NS)
    old_lines = ["".join(t.text or "" for t in p.findall(".//w:t", NS)) for p in paras]
    new_lines = (new_text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")

    if old_lines == new_lines:
        return False

    tpl_pPr = copy.deepcopy(paras[0].find("w:pPr", NS)) if (paras and paras[0].find("w:pPr", NS) is not None) else None
    tpl_rPr = docx_xml_utils.get_first_run_rpr(tc)

    changed = False
    if len(old_lines) == len(new_lines):
        for p, nl in zip(paras, new_lines):
            if surgical_update_paragraph_text(p, nl, fallback_rPr=tpl_rPr, char_granular=char_granular):
                changed = True
        return changed

    # Paragraph count differs: align paragraphs via SequenceMatcher so untouched paragraphs stay 100% verbatim!
    sm = difflib.SequenceMatcher(None, old_lines, new_lines, autojunk=False)
    new_para_els: List[ET.Element] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for oi in range(i1, i2):
                new_para_els.append(paras[oi])
        elif tag == "replace":
            common = min(i2 - i1, j2 - j1)
            for k in range(common):
                p_cur = paras[i1 + k]
                surgical_update_paragraph_text(
                    p_cur, new_lines[j1 + k], fallback_rPr=tpl_rPr, char_granular=char_granular
                )
                new_para_els.append(p_cur)
                changed = True
            for k in range(common, j2 - j1):
                p_new = ET.Element(f"{W}p")
                if tpl_pPr is not None:
                    p_new.append(copy.deepcopy(tpl_pPr))
                r_el = docx_xml_utils.make_run(new_lines[j1 + k], base_rPr=tpl_rPr)
                p_new.append(r_el)
                new_para_els.append(p_new)
                changed = True
        elif tag == "insert":
            for nj in range(j1, j2):
                p_new = ET.Element(f"{W}p")
                if tpl_pPr is not None:
                    p_new.append(copy.deepcopy(tpl_pPr))
                r_el = docx_xml_utils.make_run(new_lines[nj], base_rPr=tpl_rPr)
                p_new.append(r_el)
                new_para_els.append(p_new)
                changed = True
        elif tag == "delete":
            changed = True

    if not new_para_els:
        p_empty = ET.Element(f"{W}p")
        if tpl_pPr is not None:
            p_empty.append(copy.deepcopy(tpl_pPr))
        new_para_els.append(p_empty)

    tcPr = tc.find("w:tcPr", NS)
    for ch in list(tc):
        if ch is not tcPr:
            tc.remove(ch)
    for p_el in new_para_els:
        tc.append(p_el)
    return changed


def merge_keep_library_text(sent_rejected: str, lib_current: str, returned_clean: str) -> str:
    """
    3-way merge for conflict policy ① (`keep_library`):
      - `sent_rejected` is the base.
      - `lib_current` has changes made in the library since dispatch -> KEEP these!
      - `returned_clean` has the translator's edits -> APPLY where they don't collide with `lib_current`.
    """
    if not (sent_rejected or "").strip():
        return returned_clean if (returned_clean or "").strip() else lib_current
    base_t = _TOKEN_RE.findall(sent_rejected or "")
    lib_t = _TOKEN_RE.findall(lib_current or "")
    ret_t = _TOKEN_RE.findall(returned_clean or "")

    # Identify base token indices modified in `lib_current`
    lib_ops = difflib.SequenceMatcher(None, base_t, lib_t, autojunk=False).get_opcodes()
    ret_ops = difflib.SequenceMatcher(None, base_t, ret_t, autojunk=False).get_opcodes()

    lib_edits: Dict[int, Tuple[int, List[str]]] = {}
    for tag, i1, i2, j1, j2 in lib_ops:
        if tag != "equal":
            lib_edits[i1] = (i2, lib_t[j1:j2])

    ret_edits: Dict[int, Tuple[int, List[str]]] = {}
    for tag, i1, i2, j1, j2 in ret_ops:
        if tag != "equal":
            ret_edits[i1] = (i2, ret_t[j1:j2])

    out: List[str] = []
    idx = 0
    n = len(base_t)
    while idx <= n:
        if idx in lib_edits:
            end_i, rep = lib_edits[idx]
            out.extend(rep)
            idx = max(end_i, idx + 1) if end_i > idx else idx
            if end_i == idx:
                if idx < n:
                    out.append(base_t[idx])
                idx += 1
            continue
        if idx in ret_edits:
            end_i, rep = ret_edits[idx]
            # Check if any index in [idx, end_i) collides with a library edit
            collides = any(k in lib_edits for k in range(idx, max(idx + 1, end_i)))
            if not collides:
                out.extend(rep)
                idx = max(end_i, idx + 1) if end_i > idx else idx
                if end_i == idx:
                    if idx < n:
                        out.append(base_t[idx])
                    idx += 1
                continue
        if idx < n:
            out.append(base_t[idx])
        idx += 1
    return "".join(out)


def render_diff_track_changes_into_cell(
    tc: ET.Element,
    old_text: str,
    new_text: str,
    author: str = "Review",
    date_iso: str = "",
    rev_id_counter: Optional[List[int]] = None,
) -> bool:
    """
    Replace `tc` paragraphs with native Word `<w:del>` / `<w:ins>` track changes showing
    the diff from `old_text` -> `new_text` while keeping `tc`'s existing paragraph & run styles.
    Returns True if any diff exists.
    """
    if not date_iso:
        date_iso = datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
    if rev_id_counter is None:
        rev_id_counter = [100]

    old_norm = (old_text or "").replace("\r\n", "\n").replace("\r", "\n")
    new_norm = (new_text or "").replace("\r\n", "\n").replace("\r", "\n")
    if old_norm == new_norm:
        return False

    tpl_pPr = docx_xml_utils.get_cell_template_ppr(tc)
    tpl_rPr = docx_xml_utils.get_first_run_rpr(tc)

    old_lines = old_norm.split("\n")
    new_lines = new_norm.split("\n")
    max_lines = max(len(old_lines), len(new_lines))

    new_paras: List[ET.Element] = []
    for li in range(max_lines):
        ol = old_lines[li] if li < len(old_lines) else ""
        nl = new_lines[li] if li < len(new_lines) else ""
        p_el = ET.Element(f"{W}p")
        if tpl_pPr is not None:
            p_el.append(copy.deepcopy(tpl_pPr))
        if ol == nl:
            if nl:
                p_el.append(docx_xml_utils.make_run(nl, base_rPr=tpl_rPr))
        else:
            tok_pat = _CN_CHAR_OR_WORD_RE if re.search(r"[\u3400-\u4dbf\u4e00-\u9fff]", ol + nl) else _TOKEN_RE
            o_toks = tok_pat.findall(ol)
            n_toks = tok_pat.findall(nl)
            sm = difflib.SequenceMatcher(None, o_toks, n_toks, autojunk=False)
            for tag, i1, i2, j1, j2 in sm.get_opcodes():
                if tag == "equal":
                    s = "".join(o_toks[i1:i2])
                    if s:
                        p_el.append(docx_xml_utils.make_run(s, base_rPr=tpl_rPr))
                elif tag == "delete":
                    s = "".join(o_toks[i1:i2])
                    if s:
                        rev_id_counter[0] += 1
                        p_el.append(
                            docx_xml_utils.make_track_el(
                                "del",
                                rev_id_counter[0],
                                author,
                                date_iso,
                                docx_xml_utils.make_run(s, base_rPr=tpl_rPr, is_del=True),
                            )
                        )
                elif tag == "insert":
                    s = "".join(n_toks[j1:j2])
                    if s:
                        rev_id_counter[0] += 1
                        p_el.append(
                            docx_xml_utils.make_track_el(
                                "ins",
                                rev_id_counter[0],
                                author,
                                date_iso,
                                docx_xml_utils.make_run(s, base_rPr=tpl_rPr),
                            )
                        )
                elif tag == "replace":
                    s_del = "".join(o_toks[i1:i2])
                    s_ins = "".join(n_toks[j1:j2])
                    if s_del:
                        rev_id_counter[0] += 1
                        p_el.append(
                            docx_xml_utils.make_track_el(
                                "del",
                                rev_id_counter[0],
                                author,
                                date_iso,
                                docx_xml_utils.make_run(s_del, base_rPr=tpl_rPr, is_del=True),
                            )
                        )
                    if s_ins:
                        rev_id_counter[0] += 1
                        p_el.append(
                            docx_xml_utils.make_track_el(
                                "ins",
                                rev_id_counter[0],
                                author,
                                date_iso,
                                docx_xml_utils.make_run(s_ins, base_rPr=tpl_rPr),
                            )
                        )
        new_paras.append(p_el)

    tcPr = tc.find("w:tcPr", NS)
    for ch in list(tc):
        if ch is not tcPr:
            tc.remove(ch)
    for p_el in new_paras:
        tc.append(p_el)
    return True


_CELL_DIFF_TOK_RE = re.compile(
    r"\n|[\u3400-\u4dbf\u4e00-\u9fff]|[^\W_]+(?:'[^\W_]+)*|[ \t]+|.",
    re.UNICODE | re.DOTALL,
)


def _make_run_verbatim_rpr(text: str, rPr: Optional[ET.Element], is_del: bool = False) -> ET.Element:
    """
    Build `<w:r>` cloning `rPr` VERBATIM (keeping `<w:highlight>` yellow/cyan, `<w:shd>` fills, colors, fonts),
    unlike `docx_xml_utils.make_run`, which strips highlight/shading unless explicitly re-specified.
    Stale `<w:rPrChange>` (old tracked formatting) is dropped so Word never shows phantom format revisions.
    """
    r = ET.Element(f"{W}r")
    if rPr is not None:
        rp = copy.deepcopy(rPr)
        for chg in list(rp.findall("w:rPrChange", NS)):
            rp.remove(chg)
        if len(rp) > 0:
            r.append(rp)
    t = ET.SubElement(r, f"{W}delText" if is_del else f"{W}t")
    if _needs_xml_space_preserve(text):
        t.set(XML_SPACE, "preserve")
    t.text = text
    return r


def render_diff_on_rejected_sent_cell_preserving_rpr(
    tc: ET.Element,
    target_text: str,
    author: str = "改前对比",
    date_iso: str = "",
    rev_id_counter: Optional[List[int]] = None,
) -> bool:
    """
    Compare `tc` (already rejected of old revisions on `发稿`) against `target_text` (`改前` library text)
    directly ON `发稿`, strictly preserving `发稿`'s per-character `<w:rPr>` formatting
    (yellow/cyan `<w:highlight>`, gray `<w:shd>`, blue/red `<w:color>`, bold, fonts) on all equal & deleted runs.
    Returns True if any diff exists.
    """
    if not date_iso:
        date_iso = datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")
    if rev_id_counter is None:
        rev_id_counter = [100]

    paras = tc.findall("w:p", NS)
    cur_chars: List[str] = []
    char_rprs: List[Optional[ET.Element]] = []
    for p_i, p in enumerate(paras):
        if p_i > 0:
            cur_chars.append("\n")
            char_rprs.append(None)
        for r in p.findall(".//w:r", NS):
            r_pr = r.find("w:rPr", NS)
            r_txt = "".join(t.text or "" for t in r.findall("w:t", NS))
            r_txt = r_txt.replace("\r\n", "\n").replace("\r", "\n")
            for ch_c in r_txt:
                cur_chars.append(ch_c)
                char_rprs.append(r_pr)

    old_norm = "".join(cur_chars)
    new_norm = (target_text or "").replace("\r\n", "\n").replace("\r", "\n")
    if old_norm == new_norm:
        return False

    tpl_pPr = docx_xml_utils.get_cell_template_ppr(tc)
    raw_tpl_rPr = docx_xml_utils.get_first_run_rpr(tc)
    clean_ins_rPr = copy.deepcopy(raw_tpl_rPr) if raw_tpl_rPr is not None else None
    if clean_ins_rPr is not None:
        for tag_rm in ("highlight", "shd"):
            for el_rm in list(clean_ins_rPr.findall(f"w:{tag_rm}", NS)):
                clean_ins_rPr.remove(el_rm)

    o_matches = list(_CELL_DIFF_TOK_RE.finditer(old_norm))
    o_toks = [m.group(0) for m in o_matches]
    o_spans = [(m.start(), m.end()) for m in o_matches]
    n_toks = _CELL_DIFF_TOK_RE.findall(new_norm)

    new_paras: List[ET.Element] = []

    def _new_p() -> ET.Element:
        p_el = ET.Element(f"{W}p")
        if tpl_pPr is not None:
            p_el.append(copy.deepcopy(tpl_pPr))
        new_paras.append(p_el)
        return p_el

    def _emit_styled_range(parent_el: ET.Element, c_s: int, c_e: int, is_del: bool) -> None:
        # NOTE: `docx_xml_utils.make_run(text, base_rPr=...)` STRIPS `<w:highlight>` / `<w:shd>` whenever
        # `highlight` / `shd_fill` are not passed explicitly, which wiped every yellow (UP) / cyan (RV)
        # highlight and light-blue run shading of `发稿` from this comparison. Clone `发稿` `<w:rPr>` verbatim.
        if c_s >= c_e:
            return
        seg_chars: List[str] = [old_norm[c_s]]
        seg_rpr = char_rprs[c_s]
        for idx_c in range(c_s + 1, c_e):
            rp_c = char_rprs[idx_c]
            if rp_c is seg_rpr:
                seg_chars.append(old_norm[idx_c])
            else:
                parent_el.append(_make_run_verbatim_rpr("".join(seg_chars), seg_rpr, is_del=is_del))
                seg_chars = [old_norm[idx_c]]
                seg_rpr = rp_c
        parent_el.append(_make_run_verbatim_rpr("".join(seg_chars), seg_rpr, is_del=is_del))

    def _marks_of(rp: Optional[ET.Element]) -> Tuple[Optional[ET.Element], Optional[ET.Element]]:
        if rp is None:
            return None, None
        hl_el = rp.find("w:highlight", NS)
        if hl_el is not None and (hl_el.attrib.get(f"{W}val") or "none") == "none":
            hl_el = None
        shd_el = rp.find("w:shd", NS)
        if shd_el is not None:
            fill_v = (shd_el.attrib.get(f"{W}fill") or "").strip().lower()
            if fill_v in ("", "auto", "ffffff") and (shd_el.attrib.get(f"{W}val") or "clear") in ("clear", "nil"):
                shd_el = None
        return hl_el, shd_el

    def _marks_key(marks: Tuple[Optional[ET.Element], Optional[ET.Element]]) -> Tuple[str, str]:
        hl_el, shd_el = marks
        return (
            (hl_el.attrib.get(f"{W}val") or "") if hl_el is not None else "",
            (shd_el.attrib.get(f"{W}fill") or "").upper() if shd_el is not None else "",
        )

    def _nearest_rpr(pos: int, step: int) -> Tuple[bool, Optional[ET.Element]]:
        """Return `(found, rPr)` of the nearest non-paragraph-break char from `pos` walking by `step`."""
        k = pos
        while 0 <= k < len(old_norm):
            if old_norm[k] == "\n":
                return False, None
            if not old_norm[k].isspace():
                return True, char_rprs[k]
            k += step
        return False, None

    def _ins_rpr_for(i1: int, i2: int) -> Optional[ET.Element]:
        """
        Inserted `改前` text inherits `发稿`'s yellow/cyan `<w:highlight>` / `<w:shd>` of the position it lands on:
          - `replace`: the marks of the replaced `发稿` span;
          - pure `insert`: only when it lands INSIDE a marked region (both neighbours share the same marks,
            or the only neighbour at a cell/paragraph edge is marked).
        """
        marks: Tuple[Optional[ET.Element], Optional[ET.Element]] = (None, None)
        if i1 < i2:
            c_s = o_spans[i1][0]
            c_e = o_spans[i2 - 1][1]
            for k in range(c_s, c_e):
                if old_norm[k] != "\n" and not old_norm[k].isspace():
                    marks = _marks_of(char_rprs[k])
                    break
        else:
            c_pos = o_spans[i1][0] if i1 < len(o_spans) else len(old_norm)
            has_prev, prev_rp = _nearest_rpr(c_pos - 1, -1)
            has_next, next_rp = _nearest_rpr(c_pos, 1)
            prev_m = _marks_of(prev_rp) if has_prev else (None, None)
            next_m = _marks_of(next_rp) if has_next else (None, None)
            if has_prev and has_next:
                if _marks_key(prev_m) == _marks_key(next_m):
                    marks = prev_m
            elif has_prev:
                marks = prev_m
            elif has_next:
                marks = next_m
        hl_el, shd_el = marks
        if hl_el is None and shd_el is None:
            return clean_ins_rPr
        ins_rpr = copy.deepcopy(clean_ins_rPr) if clean_ins_rPr is not None else ET.Element(f"{W}rPr")
        if hl_el is not None:
            docx_xml_utils.insert_rpr_child_ordered(ins_rpr, copy.deepcopy(hl_el))
        if shd_el is not None:
            docx_xml_utils.insert_rpr_child_ordered(ins_rpr, copy.deepcopy(shd_el))
        return ins_rpr

    cur_p = _new_p()

    def _emit_delete_tokens(i1: int, i2: int) -> None:
        if i1 >= i2:
            return
        c_start = o_spans[i1][0]
        c_end = o_spans[i2 - 1][1]
        sub_s = c_start
        del_chunks: List[Tuple[int, int]] = []
        for k in range(c_start, c_end):
            if old_norm[k] == "\n":
                if sub_s < k:
                    del_chunks.append((sub_s, k))
                sub_s = k + 1
        if sub_s < c_end:
            del_chunks.append((sub_s, c_end))
        for ds, de in del_chunks:
            rev_id_counter[0] += 1
            del_el = ET.Element(
                f"{W}del",
                {f"{W}id": str(rev_id_counter[0]), f"{W}author": author, f"{W}date": date_iso},
            )
            _emit_styled_range(del_el, ds, de, is_del=True)
            cur_p.append(del_el)

    def _emit_insert_tokens(j1: int, j2: int, i1: int, i2: int) -> None:
        nonlocal cur_p
        if j1 >= j2:
            return
        ins_rPr = _ins_rpr_for(i1, i2)
        s_ins = "".join(n_toks[j1:j2])
        ins_lines = s_ins.split("\n")
        for li_ins, part_ins in enumerate(ins_lines):
            if li_ins > 0:
                cur_p = _new_p()
            if part_ins:
                rev_id_counter[0] += 1
                cur_p.append(
                    docx_xml_utils.make_track_el(
                        "ins",
                        rev_id_counter[0],
                        author,
                        date_iso,
                        _make_run_verbatim_rpr(part_ins, ins_rPr, is_del=False),
                    )
                )

    sm = difflib.SequenceMatcher(None, o_toks, n_toks, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal" and i1 < i2:
            c_start = o_spans[i1][0]
            c_end = o_spans[i2 - 1][1]
            sub_s = c_start
            for k in range(c_start, c_end):
                if old_norm[k] == "\n":
                    _emit_styled_range(cur_p, sub_s, k, is_del=False)
                    cur_p = _new_p()
                    sub_s = k + 1
            _emit_styled_range(cur_p, sub_s, c_end, is_del=False)
        elif tag == "delete":
            _emit_delete_tokens(i1, i2)
        elif tag == "insert":
            _emit_insert_tokens(j1, j2, i1, i1)
        elif tag == "replace":
            _emit_delete_tokens(i1, i2)
            _emit_insert_tokens(j1, j2, i1, i2)

    tcPr = tc.find("w:tcPr", NS)
    for ch in list(tc):
        if ch is not tcPr:
            tc.remove(ch)
    for p_el in new_paras:
        tc.append(p_el)
    return True


def add_comment_to_cell(
    tc: ET.Element,
    comment_text: str,
    comments_root: ET.Element,
    id_allocator: docx_xml_utils.CommentIdAllocator,
    author: str = "验收检查",
) -> None:
    """Attach a native Word comment (`<w:comment>`) spanning the first paragraph of `tc`."""
    p = tc.find("w:p", NS)
    if p is None:
        p = ET.SubElement(tc, f"{W}p")
    cid = str(id_allocator.next_id())
    date_iso = datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")

    c_el = ET.SubElement(
        comments_root,
        f"{W}comment",
        {f"{W}id": cid, f"{W}author": author, f"{W}date": date_iso, f"{W}initials": "QA"},
    )
    for ln in (comment_text or "").splitlines():
        cp = ET.SubElement(c_el, f"{W}p")
        cr = ET.SubElement(cp, f"{W}r")
        ct = ET.SubElement(cr, f"{W}t")
        ct.text = ln
        if _needs_xml_space_preserve(ln):
            ct.set(XML_SPACE, "preserve")

    pPr = p.find("w:pPr", NS)
    ins_pos = 1 if (pPr is not None and len(p) > 0 and p[0] is pPr) else 0
    p.insert(ins_pos, ET.Element(f"{W}commentRangeStart", {f"{W}id": cid}))
    p.append(ET.Element(f"{W}commentRangeEnd", {f"{W}id": cid}))
    ref_r = ET.Element(f"{W}r")
    ET.SubElement(ref_r, f"{W}commentReference", {f"{W}id": cid})
    p.append(ref_r)


def save_docx_without_track_revisions_flag(
    src_path: Path,
    dst_path: Path,
    root: ET.Element,
    ns_pairs: Sequence[Tuple[str, str]],
    comments_root: Optional[ET.Element] = None,
    lang_code: str = "",
) -> None:
    """Save `.docx`, sanitize all non-breaking/invisible spaces, preserve multi-space `<w:t>`, and disable `<w:trackRevisions/>`."""
    normalize_special_spaces_in_xml_root(root, lang_code=lang_code, strip_zero_width_junk=True)
    if comments_root is not None:
        normalize_special_spaces_in_xml_root(comments_root, lang_code=lang_code, strip_zero_width_junk=True)
    ensure_xml_space_preserve_in_element(root)
    ensure_xml_space_preserve_in_element(comments_root)
    docx_xml_utils.save_docx_xml(
        src_path,
        dst_path,
        root,
        ns_pairs,
        comments_root=comments_root,
        disable_track_revisions=True,
    )


# ---------------------------------------------------------------------------
# Auto-Pairing of Sent (`发稿`) and Returned (`回稿`) Files
# ---------------------------------------------------------------------------

def _collect_docx_files(path_str: Union[str, Path]) -> List[Path]:
    p = Path(path_str).resolve()
    if p.is_file():
        return [p] if p.suffix.lower() == ".docx" else []
    if p.is_dir():
        return sorted(
            f
            for f in p.rglob("*.docx")
            if not f.name.startswith("~$") and not f.name.startswith(".")
        )
    return []


def _extract_doc_cn_signature(docx_path: Path) -> set:
    try:
        root, _, _ = docx_xml_utils.load_docx_xml(docx_path)
        unwrap_sdt_in_element(root)
        sig = set()
        for tr in root.findall(".//w:tbl/w:tr", NS):
            tcs = tr.findall("w:tc", NS)
            if len(tcs) >= 2:
                k = _norm_cn_key(docx_xml_utils.get_cell_plain_text(tcs[0]))
                if len(k) >= 6:
                    sig.add(k[:40])
        return sig
    except Exception:
        return set()


def pair_sent_and_returned_files(
    sent_path: Union[str, Path],
    returned_path: Union[str, Path],
) -> Tuple[List[Tuple[Path, Path]], List[Path], List[Path]]:
    """
    Auto-pair single or batch folders of `发稿` and `回稿` using filename similarity + Col 1 Chinese overlap.
    Returns `(paired_list, unpaired_sent, unpaired_returned)`.
    """
    sent_files = _collect_docx_files(sent_path)
    ret_files = _collect_docx_files(returned_path)
    if not sent_files:
        raise FileNotFoundError(f"未在发稿路径中找到 .docx 文档：{sent_path}")
    if not ret_files:
        raise FileNotFoundError(f"未在回稿路径中找到 .docx 文档：{returned_path}")

    sent_sigs = {f: _extract_doc_cn_signature(f) for f in sent_files}
    ret_sigs = {f: _extract_doc_cn_signature(f) for f in ret_files}

    if len(sent_files) == 1 and len(ret_files) == 1:
        s0, r0 = sent_files[0], ret_files[0]
        ss0, rs0 = sent_sigs[s0], ret_sigs[r0]
        if ss0 and rs0 and len(ss0 & rs0) == 0:
            return [], [s0], [r0]
        return [(s0, r0)], [], []

    def _clean_name_for_pair(name: str) -> str:
        s = re.sub(r"^\d+\s+", "", name)
        s = re.sub(r"(?:[-_\s]*(?:净稿|修订稿|回稿|定稿|发稿|送翻稿|副本|\(\d+\)|\（\d+\）))+$", "", s)
        cleaned = re.sub(r"[\s_\-]+", "", s).lower()
        return cleaned if cleaned else re.sub(r"[\s_\-]+", "", name).lower()

    scored: List[Tuple[float, float, Path, Path]] = []
    for sf in sent_files:
        sn = _clean_name_for_pair(sf.stem)
        ss = sent_sigs[sf]
        for rf in ret_files:
            rn = _clean_name_for_pair(rf.stem)
            rs = ret_sigs[rf]
            name_sim = difflib.SequenceMatcher(None, sn, rn).ratio() if (sn and rn) else 0.0
            overlap = (len(ss & rs) / max(1, min(len(ss), len(rs)))) if (ss and rs) else 0.0
            # Never pair two documents that both have Chinese paragraph signatures yet 0% Chinese overlap!
            if ss and rs and overlap == 0.0:
                continue
            total = overlap * 0.75 + name_sim * 0.25
            scored.append((total, overlap, sf, rf))

    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    used_s = set()
    used_r = set()
    pairs: List[Tuple[Path, Path]] = []
    for score, overlap, sf, rf in scored:
        if sf in used_s or rf in used_r:
            continue
        if score >= 0.35 or overlap >= 0.30:
            pairs.append((sf, rf))
            used_s.add(sf)
            used_r.add(rf)

    unpaired_s = [f for f in sent_files if f not in used_s]
    unpaired_r = [f for f in ret_files if f not in used_r]
    return pairs, unpaired_s, unpaired_r


# ---------------------------------------------------------------------------
# Step 1B: Anomaly Heuristics on Returned Col 3
# ---------------------------------------------------------------------------

def _detect_col3_anomalies(
    sent_tc2: ET.Element,
    sent_col2_rej: str,
    ret_col2_clean: str,
    sent_col3_clean: str,
    ret_col3_clean: str,
    ret_col3_comments: Sequence[str],
    is_thai: bool = False,
) -> List[str]:
    """
    Detect structural/severe errors in translator's Col 3 revision (NOT grammar/wording nitpicking):
      1. Missed edit (Col 2 changed, Col 3 untouched, and no '不需要改' translator comment).
      2. Excessive sentence deletion / truncation on non-cyan small edits.
      3. Duplicate consecutive sentence accidentally pasted.
      4. Wrong-location edit (Col 2 edit in one half of paragraph, Col 3 edit in opposite half).
      5. Cyan RV boundary / severe sentence-count mismatch.
    """
    issues: List[str] = []
    has_c2_edit = _norm_compare_text(sent_col2_rej) != _norm_compare_text(ret_col2_clean) or cell_has_sent_edits(sent_tc2)
    c3_changed = _norm_compare_text(sent_col3_clean, preserve_double_spaces=is_thai) != _norm_compare_text(
        ret_col3_clean, preserve_double_spaces=is_thai
    )
    is_cyan = cell_has_cyan_rv(sent_tc2)

    if not has_c2_edit:
        return issues

    # 1. Missed edit check (unless translator left a "不需要改" comment)
    if not c3_changed:
        has_valid_excuse = any(_NO_CHANGE_COMMENT_RE.search(c) for c in ret_col3_comments)
        if not has_valid_excuse:
            issues.append("【疑似漏改】发稿第 2 列英文有改点，但回稿第 3 列外文未作任何修改（且无「不需要改」类批注说明）。")
        return issues

    # 2. Check sentence deletion / truncation
    old_sents = [x["text"] for x in split_sentences_with_spans(sent_col3_clean.strip(), is_thai=is_thai)]
    new_sents = [x["text"] for x in split_sentences_with_spans(ret_col3_clean.strip(), is_thai=is_thai)]
    en_old_len = max(1, len(sent_col2_rej.strip()))
    en_new_len = max(1, len(ret_col2_clean.strip()))
    en_ratio = en_new_len / en_old_len
    f_old_len = max(1, len(sent_col3_clean.strip()))
    f_new_len = max(1, len(ret_col3_clean.strip()))
    f_ratio = f_new_len / f_old_len

    if len(old_sents) >= 3 and len(new_sents) <= len(old_sents) - 2 and en_ratio > 0.85:
        issues.append(
            f"【疑似多删句子】外文原句数 {len(old_sents)} 句，改后仅剩 {len(new_sents)} 句（英文篇幅基本未缩减），请核对是否误删整句。"
        )
    elif not is_cyan and f_old_len >= 80 and f_ratio < 0.65 and en_ratio > 0.85:
        issues.append(
            f"【疑似大段误删】非青色局部改点，但外文篇幅缩减超过 35%（{f_old_len} -> {f_new_len} 字符），请核对是否误删内容。"
        )

    # 3. Duplicate consecutive sentence check
    for idx in range(len(new_sents) - 1):
        s_a = re.sub(r"\s+", " ", new_sents[idx]).lower()
        s_b = re.sub(r"\s+", " ", new_sents[idx + 1]).lower()
        if len(s_a) >= 25 and s_a == s_b:
            issues.append("【疑似重复句】回稿第 3 列出现连续完全相同的长句，请核对是否重复粘贴。")
            break

    # 4. Wrong-location edit check (only on longer paragraphs with localized single edit)
    if not is_cyan and len(sent_col2_rej) >= 120 and len(sent_col3_clean) >= 120:
        en_ops = [op for op in difflib.SequenceMatcher(None, sent_col2_rej, ret_col2_clean, autojunk=False).get_opcodes() if op[0] != "equal"]
        f_ops = [op for op in difflib.SequenceMatcher(None, sent_col3_clean, ret_col3_clean, autojunk=False).get_opcodes() if op[0] != "equal"]
        if en_ops and f_ops:
            en_center = ((en_ops[0][1] + en_ops[-1][2]) * 0.5) / en_old_len
            f_center = ((f_ops[0][1] + f_ops[-1][2]) * 0.5) / f_old_len
            en_span = (en_ops[-1][2] - en_ops[0][1]) / en_old_len
            f_span = (f_ops[-1][2] - f_ops[0][1]) / f_old_len
            if en_span < 0.25 and f_span < 0.25 and abs(en_center - f_center) > 0.48:
                issues.append(
                    f"【疑似改错位置】英文改点位于段落约 {int(en_center * 100)}% 处，但外文改动出现在约 {int(f_center * 100)}% 处，请核对是否误改到了其他类似短语。"
                )

    # 5. Cyan RV boundary & full-paragraph English-vs-Foreign sentence count check
    en_new_sents = [x["text"] for x in split_sentences_with_spans(ret_col2_clean.strip(), is_thai=False)]
    en_old_sents = [x["text"] for x in split_sentences_with_spans(sent_col2_rej.strip(), is_thai=False)]
    old_diff = len(old_sents) - len(en_old_sents)
    new_diff = len(new_sents) - len(en_new_sents)
    if len(en_new_sents) >= 2 and abs(new_diff) >= 2 and abs(new_diff - old_diff) >= 2:
        issues.append(
            f"【整段英外句数不一致】改后第 2 列英文共 {len(en_new_sents)} 句，第 3 列外文共 {len(new_sents)} 句"
            f"（改前英 {len(en_old_sents)} 句 / 外 {len(old_sents)} 句），句数偏差明显，请核对有无漏译整句或旧译句漏删。"
        )
    elif is_cyan:
        if f_new_len < f_old_len * 0.45 and en_ratio > 0.75:
            issues.append("【青色重翻衔接异常】青色重翻片段改后外文篇幅明显过短，请重点核对前后文衔接句是否遗漏。")
        elif abs(len(old_sents) - len(new_sents)) >= 3 and abs(len(en_old_sents) - len(en_new_sents)) <= 1:
            issues.append("【青色重翻句数差异】青色重翻外文句数变化较大，请核对前后文衔接处是否与中英一致。")

    return issues


# ---------------------------------------------------------------------------
# Step 1B+: RV (Cyan) & UP (Yellow) Adjacent Sentence Consistency Checker
# ---------------------------------------------------------------------------

NEIGHBOR_REPORT_HEADERS = [
    "回稿文档 / 涉及篇目",
    "段落行",
    "改点类型",
    "问题原因",
    "英文前后邻句摘要",
    "外文前后邻句摘要",
]
NEIGHBOR_REPORT_WIDTHS = [2400, 850, 950, 3370, 3500, 3500]

_ABBREV_WORDS = {"vol", "mr", "mrs", "ms", "dr", "st", "vs", "etc", "no", "fig", "chap", "ch", "pt", "p", "pp"}
_CLOSING_CHARS_SET = set('”"’\'」』）)》】»“„›]')
_SENT_FINAL_PUNCT_SET = set(".?!。？！…။।॥។۔؟።")
_INCOMPLETE_TRAIL_PUNCT_SET = set("—–-,;:，；：、")
_CJK_SCRIPT_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff\u3040-\u30ff]")
_HANGUL_SCRIPT_RE = re.compile(r"[\uac00-\ud7af]")
_SE_ASIAN_NOSPACE_RE = re.compile(r"[\u0e00-\u0e7f\u0e80-\u0eff\u1000-\u109f\u1780-\u17ff]")


def split_sentences_with_spans(text: str, is_thai: bool = False) -> List[dict]:
    """
    Split `text` into sentence dicts `{"idx", "start", "end", "text"}`.
    Handles Western `.?!`, CJK `。？！`, Myanmar/Hindi/Khmer stops, paragraph breaks,
    and Thai double-space sentence boundaries (`"  "`).
    """
    s = text or ""
    n = len(s)
    if not s.strip():
        return []
    eff_thai = is_thai or has_thai_chars(s)
    boundaries: List[int] = []
    i = 0
    while i < n:
        ch = s[i]
        if ch == "\n":
            j = i + 1
            while j < n and s[j] in " \t\r\n":
                j += 1
            boundaries.append(j)
            i = j
            continue

        if eff_thai and ch == " " and i + 1 < n and s[i + 1] == " ":
            j = i + 2
            while j < n and s[j] == " ":
                j += 1
            boundaries.append(j)
            i = j
            continue

        if ch in _SENT_FINAL_PUNCT_SET:
            j = i + 1
            while j < n and s[j] in _SENT_FINAL_PUNCT_SET:
                j += 1
            if ch == "." and j - i == 1:
                if j < n and s[j].isalnum():
                    i = j
                    continue
                w_end = i
                w_start = i
                while w_start > 0 and s[w_start - 1].isalpha():
                    w_start -= 1
                prev_word = s[w_start:w_end].lower()
                if prev_word in _ABBREV_WORDS or (len(prev_word) == 1 and s[w_start:w_end].isupper()):
                    i = j
                    continue
            while j < n and s[j] in _CLOSING_CHARS_SET:
                j += 1
            is_cjk_stop = ch in "。？！…။।॥។۔؟።"
            if is_cjk_stop or j >= n or s[j].isspace():
                while j < n and s[j] in " \t":
                    j += 1
                boundaries.append(j)
                i = j
                continue
        i += 1

    cuts = [0] + [b for b in boundaries if 0 < b < n] + [n]
    out: List[dict] = []
    for k in range(len(cuts) - 1):
        a, b = cuts[k], cuts[k + 1]
        while a < b and s[a].isspace():
            a += 1
        while b > a and s[b - 1].isspace():
            b -= 1
        if a < b:
            out.append({"idx": len(out), "start": a, "end": b, "text": s[a:b]})
    return out


def extract_cell_edit_spans(tc: ET.Element, is_sent_col3: bool = False) -> Tuple[str, List[Tuple[int, int, str]]]:
    """
    Accept revisions on a working copy of `tc` while capturing character intervals `(start, end, kind)`
    where `kind` is `'RV'` (`cyan`/`blue`/`darkCyan`, or `lightGray`/`darkGray` in `发稿` Col 3)
    or `'UP'` (`yellow` highlight, `<w:ins>`/`<w:del>` track changes, or `shd:D9EEF7` in `发稿` Col 3).
    """
    work = copy.deepcopy(tc)
    unwrap_sdt_in_element(work)

    # Mark unhighlighted <w:ins> runs as UP (`yellow`) before accepting track changes
    for ins_el in work.findall(".//w:ins", NS):
        for r in ins_el.findall(".//w:r", NS):
            rPr = r.find("w:rPr", NS)
            if rPr is None:
                rPr = ET.Element(f"{W}rPr")
                r.insert(0, rPr)
            if rPr.find("w:highlight", NS) is None:
                docx_xml_utils.insert_rpr_child_ordered(
                    rPr, ET.Element(f"{W}highlight", {f"{W}val": "yellow"})
                )

    # If standalone <w:del> exists without adjacent <w:ins>, mark nearest neighbor run as UP
    for p in work.findall(".//w:p", NS):
        ch_list = list(p)
        for idx_c, ch in enumerate(ch_list):
            if ch.tag.split("}")[-1] == "del":
                has_adj_ins = (
                    (idx_c > 0 and ch_list[idx_c - 1].tag.split("}")[-1] == "ins")
                    or (idx_c + 1 < len(ch_list) and ch_list[idx_c + 1].tag.split("}")[-1] == "ins")
                )
                if not has_adj_ins:
                    for off in (idx_c + 1, idx_c - 1):
                        if 0 <= off < len(ch_list) and ch_list[off].tag.split("}")[-1] == "r":
                            rPr = ch_list[off].find("w:rPr", NS)
                            if rPr is None:
                                rPr = ET.Element(f"{W}rPr")
                                ch_list[off].insert(0, rPr)
                            if rPr.find("w:highlight", NS) is None:
                                docx_xml_utils.insert_rpr_child_ordered(
                                    rPr, ET.Element(f"{W}highlight", {f"{W}val": "yellow"})
                                )
                            break

    accept_all_revisions_in_cell_safe(work)

    chars: List[str] = []
    tags: List[str] = []
    paras = work.findall("w:p", NS)
    for p_i, p in enumerate(paras):
        for r in p.findall(".//w:r", NS):
            txt = "".join(t.text or "" for t in r.findall("w:t", NS))
            if not txt:
                continue
            hl = r.find("./w:rPr/w:highlight", NS)
            shd = r.find("./w:rPr/w:shd", NS)
            hl_val = hl.attrib.get(f"{W}val", "") if hl is not None else ""
            shd_val = (shd.attrib.get(f"{W}fill", "") if shd is not None else "").upper()
            kind = ""
            if hl_val in RV_HIGHLIGHT_VALS or (is_sent_col3 and hl_val in ("lightGray", "darkGray")):
                kind = "RV"
            elif hl_val == "yellow":
                kind = "UP"
            elif is_sent_col3 and shd_val == "D9EEF7":
                kind = "UP"
            for ch in txt:
                chars.append(ch)
                tags.append(kind)
        if p_i < len(paras) - 1:
            chars.append("\n")
            tags.append("")

    # Bridge tiny whitespace/punctuation gaps between identical non-empty tags
    n = len(tags)
    i = 0
    while i < n:
        if not tags[i]:
            j = i
            while j < n and not tags[j]:
                j += 1
            gap = "".join(chars[i:j])
            if i > 0 and j < n and tags[i - 1] == tags[j] and tags[i - 1] and len(gap.strip()) <= 2:
                for k in range(i, j):
                    tags[k] = tags[i - 1]
            i = j
        else:
            i += 1

    spans: List[Tuple[int, int, str]] = []
    i = 0
    while i < n:
        if tags[i]:
            k = tags[i]
            j = i + 1
            while j < n and tags[j] == k:
                j += 1
            s_i, e_i = i, j
            while s_i < e_i and chars[s_i].isspace():
                s_i += 1
            while e_i > s_i and chars[e_i - 1].isspace():
                e_i -= 1
            if s_i < e_i:
                spans.append((s_i, e_i, k))
            i = j
        else:
            i += 1

    return "".join(chars), spans


def _sent_similarity(a: str, b: str) -> float:
    na = re.sub(r"\s+", " ", (a or "").strip()).lower()
    nb = re.sub(r"\s+", " ", (b or "").strip()).lower()
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    return difflib.SequenceMatcher(None, na, nb, autojunk=False).ratio()


def _best_window_containment(needle: str, haystack: str) -> float:
    """Measure how much of `needle` is preserved inside `haystack` (handles `;` / `,` sentence merges)."""
    nd = re.sub(r"\s+", " ", (needle or "").strip()).lower()
    hy = re.sub(r"\s+", " ", (haystack or "").strip()).lower()
    if not nd or not hy:
        return 0.0
    if nd in hy:
        return 1.0
    if len(hy) <= len(nd) * 1.25:
        return difflib.SequenceMatcher(None, nd, hy, autojunk=False).ratio()
    sm = difflib.SequenceMatcher(None, nd, hy, autojunk=False)
    matched = sum(b.size for b in sm.get_matching_blocks())
    return matched / max(1, len(nd))


def _effective_en_comparable_len(text: str) -> float:
    """Scale character count of `text` to an English-comparable length across CJK / Hangul / SE Asian / Latin scripts."""
    s = (text or "").strip()
    if not s:
        return 0.0
    no_ws = re.sub(r"\s+", "", s)
    if _CJK_SCRIPT_RE.search(no_ws):
        return len(no_ws) * 2.6
    if _HANGUL_SCRIPT_RE.search(no_ws):
        return len(no_ws) * 1.85
    if _SE_ASIAN_NOSPACE_RE.search(no_ws):
        return len(no_ws) * 1.15
    return float(len(s))


def _ends_with_complete_sentence(text: str, is_thai: bool = False) -> Tuple[bool, str]:
    raw = text or ""
    if not raw.strip():
        return False, ""
    if (is_thai or has_thai_chars(raw)) and re.search(r"[ ]{2,}$", raw.rstrip("\r\n\t")):
        return True, "  "
    s = raw.rstrip()
    while s and s[-1] in _CLOSING_CHARS_SET:
        s = s[:-1].rstrip()
    if not s:
        return False, ""
    ch = s[-1]
    return (ch in _SENT_FINAL_PUNCT_SET), ch


def _infer_diff_spans_when_unhighlighted(
    old_text: str,
    new_text: str,
    default_kind: str = "UP",
) -> List[Tuple[int, int, str]]:
    """Fallback span detector when `回稿` Col 3 had highlights/revisions stripped cleanly."""
    if not old_text.strip() or not new_text.strip() or old_text == new_text:
        return []
    o_toks = _TOKEN_RE.findall(old_text)
    n_toks = _TOKEN_RE.findall(new_text)
    n_offsets: List[Tuple[int, int]] = []
    pos = 0
    for tk in n_toks:
        n_offsets.append((pos, pos + len(tk)))
        pos += len(tk)
    sm = difflib.SequenceMatcher(None, o_toks, n_toks, autojunk=False)
    spans: List[Tuple[int, int, str]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag in ("replace", "insert") and j1 < j2:
            s_c = n_offsets[j1][0]
            e_c = n_offsets[j2 - 1][1]
            if new_text[s_c:e_c].strip():
                spans.append((s_c, e_c, default_kind))
    return spans


def _spans_to_sentence_blocks(sents: List[dict], spans: Sequence[Tuple[int, int, str]]) -> List[dict]:
    """Group sentence-overlapping `(start, end, kind)` spans into contiguous sentence-level RV/UP blocks."""
    if not sents or not spans:
        return []
    sent_kinds: List[str] = [""] * len(sents)
    sent_raw_bounds: List[Optional[Tuple[int, int]]] = [None] * len(sents)
    for sp_s, sp_e, kind in spans:
        for si, st in enumerate(sents):
            if min(sp_e, st["end"]) > max(sp_s, st["start"]):
                if sent_kinds[si] != "RV":
                    sent_kinds[si] = kind
                cur_b = sent_raw_bounds[si]
                sent_raw_bounds[si] = (
                    min(cur_b[0], sp_s) if cur_b else sp_s,
                    max(cur_b[1], sp_e) if cur_b else sp_e,
                )

    blocks: List[dict] = []
    i = 0
    while i < len(sents):
        if sent_kinds[i]:
            k = sent_kinds[i]
            j = i + 1
            while j < len(sents) and sent_kinds[j] == k:
                j += 1
            raw_s = min(sent_raw_bounds[x][0] for x in range(i, j) if sent_raw_bounds[x] is not None)
            raw_e = max(sent_raw_bounds[x][1] for x in range(i, j) if sent_raw_bounds[x] is not None)
            blocks.append({
                "kind": k,
                "s_start": i,
                "s_end": j,
                "raw_start": raw_s,
                "raw_end": raw_e,
                "text": " ".join(sents[x]["text"] for x in range(i, j)),
                "prev_sent": sents[i - 1]["text"] if i > 0 else "",
                "next_sent": sents[j]["text"] if j < len(sents) else "",
            })
            i = j
        else:
            i += 1
    return blocks


def check_row_neighbor_consistency(
    sent_tc2: ET.Element,
    ret_tc2: ET.Element,
    sent_tc3: ET.Element,
    ret_tc3: ET.Element,
    sent_c2_rej: str,
    ret_c2_clean: str,
    sent_c3_clean: str,
    ret_c3_clean: str,
    is_thai: bool = False,
) -> List[dict]:
    """
    Inspect every Cyan (`RV`) and Yellow (`UP`) edit block in a row, verifying the immediately
    preceding sentence (`前一句`) and following sentence (`后一句`) between Col 2 and Col 3:
      1. Old-translation forgot-to-delete / duplicate sentence (`疑似旧译文漏删导致重句/错位`);
      2. Adjacent unedited normal sentence lost / overwritten (`疑似误删或覆盖了改点前/后的正常外文句`);
      3. Neighbor existence, incomplete clause/dash truncation (e.g. `image1.png`), and
         3x+ length/word imbalance (`疑似改点前/后漏句` / `疑似改点前/后漏译/半句截断` / `长度比异常`).
    """
    findings: List[dict] = []
    eff_thai = is_thai or has_thai_chars(sent_c3_clean) or has_thai_chars(ret_c3_clean)

    en_txt_r, en_spans = extract_cell_edit_spans(ret_tc2, is_sent_col3=False)
    if not en_spans:
        en_txt_s, en_spans_s = extract_cell_edit_spans(sent_tc2, is_sent_col3=False)
        if en_spans_s:
            en_txt_r, en_spans = en_txt_s, en_spans_s
        else:
            en_txt_r = ret_c2_clean
            en_spans = _infer_diff_spans_when_unhighlighted(sent_c2_rej, ret_c2_clean, "UP")
    if not en_spans:
        return findings

    s_f_txt, s_f_spans = extract_cell_edit_spans(sent_tc3, is_sent_col3=True)
    r_f_txt, r_f_spans = extract_cell_edit_spans(ret_tc3, is_sent_col3=False)
    if not r_f_spans:
        r_f_txt = ret_c3_clean
        def_k = "RV" if (any(k == "RV" for _, _, k in en_spans) and len(en_spans) == 1) else "UP"
        r_f_spans = _infer_diff_spans_when_unhighlighted(s_f_txt or sent_c3_clean, r_f_txt, def_k)
    if not r_f_spans:
        return findings

    en_sents = split_sentences_with_spans(en_txt_r, is_thai=False)
    s_f_sents = split_sentences_with_spans(s_f_txt or sent_c3_clean, is_thai=eff_thai)
    r_f_sents = split_sentences_with_spans(r_f_txt, is_thai=eff_thai)

    en_blocks = _spans_to_sentence_blocks(en_sents, en_spans)
    s_f_rv_blocks = [
        b for b in _spans_to_sentence_blocks(s_f_sents, [sp for sp in s_f_spans if sp[2] == "RV"]) if b["kind"] == "RV"
    ]
    r_f_blocks = _spans_to_sentence_blocks(r_f_sents, r_f_spans)
    if not en_blocks or not r_f_blocks:
        return findings

    s_f_rv_indices = set()
    for sb in s_f_rv_blocks:
        for idx_s in range(sb["s_start"], sb["s_end"]):
            s_f_rv_indices.add(idx_s)

    # Pair English edit blocks with Returned Foreign edit blocks
    paired_blocks: List[Tuple[dict, dict]] = []
    if len(en_blocks) == len(r_f_blocks):
        paired_blocks = list(zip(en_blocks, r_f_blocks))
    else:
        en_tot = max(1, len(en_sents))
        rf_tot = max(1, len(r_f_sents))
        used_rf = set()
        for eb in en_blocks:
            e_rel = eb["s_start"] / en_tot
            best_j = -1
            best_dist = 999.0
            for j, rb in enumerate(r_f_blocks):
                if j in used_rf:
                    continue
                kind_pen = 0.0 if rb["kind"] == eb["kind"] else 0.35
                dist = abs((rb["s_start"] / rf_tot) - e_rel) + kind_pen
                if dist < best_dist:
                    best_dist = dist
                    best_j = j
            if best_j >= 0 and best_dist < 0.48:
                used_rf.add(best_j)
                paired_blocks.append((eb, r_f_blocks[best_j]))

    s_norm_list = [re.sub(r"\s+", " ", x["text"].strip()).lower() for x in s_f_sents]
    r_norm_list = [re.sub(r"\s+", " ", x["text"].strip()).lower() for x in r_f_sents]
    sm_sents = difflib.SequenceMatcher(None, s_norm_list, r_norm_list, autojunk=False)
    r_to_s_exact: Dict[int, int] = {}
    for tag, i1, i2, j1, j2 in sm_sents.get_opcodes():
        if tag == "equal":
            for off in range(i2 - i1):
                r_to_s_exact[j1 + off] = i1 + off

    reported_lost_norms: set = set()

    def _record(
        kind: str,
        issue_type: str,
        reason: str,
        eb: dict,
        rb: dict,
        side: str = "both",
        f_prev_override: Optional[str] = None,
        f_next_override: Optional[str] = None,
        suspect_snippet: str = "",
    ):
        key = (kind, issue_type, rb["s_start"], rb["s_end"])
        if any(f.get("_dedup") == key for f in findings):
            return
        findings.append({
            "_dedup": key,
            "kind": kind,
            "side": side,
            "issue_type": issue_type,
            "reason": reason,
            "en_block": eb["text"],
            "f_block": rb["text"],
            "en_prev": eb["prev_sent"],
            "en_next": eb["next_sent"],
            "f_prev": rb["prev_sent"] if f_prev_override is None else f_prev_override,
            "f_next": rb["next_sent"] if f_next_override is None else f_next_override,
            "suspect_snippet": suspect_snippet,
        })

    for eb_idx, (eb, rb) in enumerate(paired_blocks):
        kind = "RV" if (eb["kind"] == "RV" or rb["kind"] == "RV") else "UP"

        # 1A. Old RV sentence forgot-to-delete check
        if kind == "RV":
            for sb in s_f_rv_blocks:
                sim_prev_old = _sent_similarity(rb["prev_sent"], sb["text"])
                sim_next_old = _sent_similarity(rb["next_sent"], sb["text"])
                if sim_prev_old >= 0.60:
                    _record(
                        kind,
                        "疑似旧译文漏删导致重句/错位",
                        f"青色(RV)改点块的【前一句】与发稿待重翻旧译文高度重合（相似度 {sim_prev_old:.0%}），译者疑似忘记删掉旧译句而直接追加/覆盖了新译句。",
                        eb,
                        rb,
                        side="prev",
                        suspect_snippet=rb["prev_sent"],
                    )
                    if sb["next_sent"] and eb["next_sent"]:
                        best_match_r = max((_sent_similarity(sb["next_sent"], x["text"]) for x in r_f_sents), default=0.0)
                        if best_match_r < 0.55 and _best_window_containment(sb["next_sent"], r_f_txt) < 0.55:
                            reported_lost_norms.add(re.sub(r"\s+", " ", sb["next_sent"].strip()).lower()[:60])
                            _record(
                                kind,
                                "疑似误删或覆盖了改点后的正常外文句",
                                f"发稿中紧随青色(RV)旧句之后的正常未改外文句「{sb['next_sent'][:90]}」（对应英文后句「{eb['next_sent'][:90]}」）在回稿中彻底消失，疑似被新译文覆盖！",
                                eb,
                                rb,
                                side="next",
                                suspect_snippet=rb["text"][:100],
                            )
                if sim_next_old >= 0.60:
                    _record(
                        kind,
                        "疑似旧译文漏删导致重句/错位",
                        f"青色(RV)改点块的【后一句】与发稿待重翻旧译文高度重合（相似度 {sim_next_old:.0%}），译者疑似忘记删除旧译句。",
                        eb,
                        rb,
                        side="next",
                        suspect_snippet=rb["next_sent"],
                    )
                    if sb["prev_sent"] and eb["prev_sent"]:
                        best_match_r = max((_sent_similarity(sb["prev_sent"], x["text"]) for x in r_f_sents), default=0.0)
                        if best_match_r < 0.55 and _best_window_containment(sb["prev_sent"], r_f_txt) < 0.55:
                            reported_lost_norms.add(re.sub(r"\s+", " ", sb["prev_sent"].strip()).lower()[:60])
                            _record(
                                kind,
                                "疑似误删或覆盖了改点前的正常外文句",
                                f"发稿中紧邻青色(RV)旧句之前的正常未改外文句「{sb['prev_sent'][:90]}」（对应英文前句「{eb['prev_sent'][:90]}」）在回稿中彻底消失，疑似被新译文覆盖！",
                                eb,
                                rb,
                                side="prev",
                                suspect_snippet=rb["text"][:100],
                            )

        # 1B. Self-duplication check (for BOTH RV and UP): adjacent sentence highly similar to edited block itself
        if len(rb["text"]) >= 20:
            sim_self_prev = _sent_similarity(rb["prev_sent"], rb["text"])
            en_self_prev = _sent_similarity(eb["prev_sent"], eb["text"])
            if sim_self_prev >= 0.60 and en_self_prev < 0.50:
                _record(
                    kind,
                    "疑似旧译文漏删导致重句/错位",
                    f"{kind}改点块的【前一句】与当前新改译句高度重复（相似度 {sim_self_prev:.0%}），疑似旧译句漏删导致重句。",
                    eb,
                    rb,
                    side="prev",
                    suspect_snippet=rb["prev_sent"],
                )
            sim_self_next = _sent_similarity(rb["next_sent"], rb["text"])
            en_self_next = _sent_similarity(eb["next_sent"], eb["text"])
            if sim_self_next >= 0.60 and en_self_next < 0.50:
                _record(
                    kind,
                    "疑似旧译文漏删导致重句/错位",
                    f"{kind}改点块的【后一句】与当前新改译句高度重复（相似度 {sim_self_next:.0%}），疑似旧译句漏删导致重句。",
                    eb,
                    rb,
                    side="next",
                    suspect_snippet=rb["next_sent"],
                )

        # 2. Adjacent unedited normal sentence in `发稿` lost/overwritten in `回稿` (for BOTH RV and UP)
        if s_f_sents:
            r_anchor_left = max((ri for ri in r_to_s_exact if ri < rb["s_start"]), default=None)
            r_anchor_right = min((ri for ri in r_to_s_exact if ri >= rb["s_end"]), default=None)
            s_bound_left = (r_to_s_exact[r_anchor_left] + 1) if r_anchor_left is not None else 0
            s_bound_right = r_to_s_exact[r_anchor_right] if r_anchor_right is not None else len(s_f_sents)

            if 0 <= s_bound_left < s_bound_right <= len(s_f_sents):
                r_win_lo = (r_anchor_left + 1) if r_anchor_left is not None else 0
                r_win_hi = r_anchor_right if r_anchor_right is not None else len(r_f_sents)
                r_win_blob = " ".join(r_f_sents[x]["text"] for x in range(r_win_lo, r_win_hi))
                # Estimate old center of the edit inside [s_bound_left, s_bound_right)
                rv_in_win = [x for x in range(s_bound_left, s_bound_right) if x in s_f_rv_indices]
                if rv_in_win:
                    old_edit_mid = (rv_in_win[0] + rv_in_win[-1]) * 0.5
                else:
                    best_s_match = max(
                        range(s_bound_left, s_bound_right),
                        key=lambda si: _sent_similarity(s_f_sents[si]["text"], rb["text"]),
                    )
                    old_edit_mid = float(best_s_match)

                for s_idx in range(s_bound_left, s_bound_right):
                    if s_idx in s_f_rv_indices:
                        continue
                    old_cand = s_f_sents[s_idx]["text"]
                    if len(old_cand) < 10:
                        continue
                    norm_key_60 = re.sub(r"\s+", " ", old_cand.strip()).lower()[:60]
                    if norm_key_60 in reported_lost_norms:
                        continue
                    max_sim_r = max(
                        (
                            _sent_similarity(old_cand, x["text"])
                            for x in r_f_sents[max(0, r_win_lo - 1) : min(len(r_f_sents), r_win_hi + 1)]
                        ),
                        default=0.0,
                    )
                    win_cov = _best_window_containment(old_cand, r_win_blob)
                    if max_sim_r < 0.48 and win_cov < 0.52:
                        is_before = (s_idx < old_edit_mid) and bool(eb["prev_sent"])
                        if not eb["next_sent"] and eb["prev_sent"]:
                            is_before = True
                        pos_lbl = "前" if is_before else "后"
                        en_ref = eb["prev_sent"] if is_before else (eb["next_sent"] or eb["prev_sent"])
                        reported_lost_norms.add(norm_key_60)
                        _record(
                            kind,
                            f"疑似误删或覆盖了改点{pos_lbl}的正常外文句",
                            f"发稿中紧邻{kind}改点块{pos_lbl}的正常未改外文句「{old_cand[:90]}」（对应英文{pos_lbl}句「{en_ref[:90]}」）在回稿中消失，疑似被误删或覆盖！",
                            eb,
                            rb,
                            side="prev" if is_before else "next",
                            suspect_snippet=rb["prev_sent"] if is_before else rb["text"][:80],
                        )

        # 3. English-vs-Foreign Neighbor Existence, Incomplete Dash/Clause Truncation (`image1.png`), & Length Ratio
        en_prefix = en_txt_r[: eb["raw_start"]]
        f_prefix = r_f_txt[: rb["raw_start"]]
        en_suffix = en_txt_r[eb["raw_end"] :]
        f_suffix = r_f_txt[rb["raw_end"] :]

        en_starts_new_sent = (not en_prefix.strip()) or _ends_with_complete_sentence(en_prefix, is_thai=False)[0]
        en_ends_full_sent = _ends_with_complete_sentence(en_txt_r[: eb["raw_end"]], is_thai=False)[0]

        # 3A. Existence mismatch at paragraph start / end
        if en_starts_new_sent and eb["prev_sent"] and len(eb["prev_sent"]) >= 8 and not f_prefix.strip():
            _record(
                kind,
                "疑似改点前漏句（外文改点前无前句）",
                f"英文在{kind}改点块前有完整前句「{eb['prev_sent'][:90]}」，但外文改点块直接位于段首（缺少前一句）！",
                eb,
                rb,
                side="prev",
                f_prev_override="（空/已到段首）",
                suspect_snippet=rb["text"][:80],
            )

        if en_ends_full_sent and eb["next_sent"] and len(eb["next_sent"]) >= 8 and not f_suffix.strip():
            _record(
                kind,
                "疑似改点后漏句（外文改点后无后句）",
                f"英文在{kind}改点块后仍有完整后句「{eb['next_sent'][:90]}」，但外文改点块已到段尾（缺少后一句）！",
                eb,
                rb,
                side="next",
                f_next_override="（空/已到段尾）",
                suspect_snippet=rb["text"][-80:],
            )

        # 3B. Incomplete dash / clause truncation right before sentence-starting edit block (`image1.png` morphology!)
        if en_starts_new_sent and eb["prev_sent"] and f_prefix.strip():
            f_prev_complete, f_last_ch = _ends_with_complete_sentence(f_prefix, is_thai=eff_thai)
            if not f_prev_complete and f_last_ch in _INCOMPLETE_TRAIL_PUNCT_SET:
                prev_sents_in_prefix = split_sentences_with_spans(f_prefix, is_thai=eff_thai)
                trunc_frag = prev_sents_in_prefix[-1]["text"] if prev_sents_in_prefix else f_prefix.strip()[-80:]
                _record(
                    kind,
                    "疑似改点前漏译/半句截断",
                    f"英文在{kind}改点块前为完整句「{eb['prev_sent'][:90]}」，但外文改点块紧邻前文停在未完标点「{f_last_ch}」（「{trunc_frag[-80:]}」），疑似漏掉了改点前的半句/短句！",
                    eb,
                    rb,
                    side="prev",
                    f_prev_override=trunc_frag,
                    suspect_snippet=trunc_frag[-60:],
                )
        # Also catch unhighlighted `image1.png` morphology where `—` merged preceding truncated sentence into `rb["text"]`
        if (
            eb["s_start"] >= 1
            and rb["s_start"] == eb["s_start"] - 1
            and ("—" in eb["prev_sent"] or "–" in eb["prev_sent"])
            and ("—" in rb["text"] or "–" in rb["text"])
            and "—" not in eb["text"]
        ):
            _record(
                kind,
                "疑似改点前漏译/半句截断",
                f"英文{kind}改点块前一句含破折号子句「{eb['prev_sent'][:90]}」，但外文破折号后直接连入了改点句「{rb['text'][:90]}」，疑似漏译破折号后的前句内容！",
                eb,
                rb,
                side="prev",
                suspect_snippet=rb["text"][:80],
            )

        # 3C. Neighbor sentence length / word-ratio severe imbalance (clause-aware to avoid `;` false alarms)
        prev_en_gap = eb["s_start"] - (paired_blocks[eb_idx - 1][0]["s_end"] if eb_idx > 0 else 0)
        prev_rf_gap = rb["s_start"] - (paired_blocks[eb_idx - 1][1]["s_end"] if eb_idx > 0 else 0)
        next_en_gap = (paired_blocks[eb_idx + 1][0]["s_start"] if eb_idx + 1 < len(paired_blocks) else len(en_sents)) - eb["s_end"]
        next_rf_gap = (paired_blocks[eb_idx + 1][1]["s_start"] if eb_idx + 1 < len(paired_blocks) else len(r_f_sents)) - rb["s_end"]

        if prev_en_gap >= 1 and prev_rf_gap == 0 and eb["prev_sent"]:
            _record(
                kind,
                "疑似改点前漏句（相邻正常句缺失）",
                f"英文在此{kind}改点块前存在 {prev_en_gap} 句未改前句（「{eb['prev_sent'][:90]}」），但外文对应间隔为 0 句！",
                eb,
                rb,
                side="prev",
                suspect_snippet=rb["prev_sent"] or rb["text"][:60],
            )
        elif en_starts_new_sent and eb["prev_sent"] and rb["prev_sent"]:
            en_l = float(len(eb["prev_sent"].strip()))
            f_l = _effective_en_comparable_len(rb["prev_sent"])
            if max(en_l, f_l) >= 36 and min(en_l, f_l) > 0:
                ratio = f_l / en_l
                has_en_semi = any(sep in eb["prev_sent"] for sep in (";", "；", "—"))
                has_f_semi = any(sep in rb["prev_sent"] for sep in (";", "；", "—"))
                has_f_multi_clause = rb["prev_sent"].count(",") + rb["prev_sent"].count("，") >= 2
                sent_cnt_balanced = abs(len(en_sents) - len(r_f_sents)) <= 1 or (has_f_multi_clause and len(r_f_sents) < len(en_sents))
                gap_dropped = (1 <= prev_rf_gap < prev_en_gap <= 5) and not has_f_semi and not has_f_multi_clause
                if ((ratio >= 3.0 and not has_f_semi and not (has_f_multi_clause and sent_cnt_balanced))
                    or (ratio <= 0.30 and not has_en_semi)
                    or (gap_dropped and ratio >= 2.15)):
                    _record(
                        kind,
                        "疑似改点前邻句错位或漏句（篇幅比异常）",
                        f"{kind}改点块【前一句】英外长度严重失衡（折算比 {ratio:.2f}x）：英文前句「{eb['prev_sent'][:80]}」 vs 外文前句「{rb['prev_sent'][:80]}」，疑似漏译前句导致错位！",
                        eb,
                        rb,
                        side="prev",
                        suspect_snippet=rb["prev_sent"],
                    )

        if next_en_gap >= 1 and next_rf_gap == 0 and eb["next_sent"]:
            _record(
                kind,
                "疑似改点后漏句（相邻正常句缺失）",
                f"英文在此{kind}改点块后存在 {next_en_gap} 句未改后句（「{eb['next_sent'][:90]}」），但外文对应间隔为 0 句！",
                eb,
                rb,
                side="next",
                suspect_snippet=rb["next_sent"] or rb["text"][-60:],
            )
        elif en_ends_full_sent and eb["next_sent"] and rb["next_sent"]:
            en_l = float(len(eb["next_sent"].strip()))
            f_l = _effective_en_comparable_len(rb["next_sent"])
            if max(en_l, f_l) >= 36 and min(en_l, f_l) > 0:
                ratio = f_l / en_l
                has_en_semi = any(sep in eb["next_sent"] for sep in (";", "；", "—"))
                has_f_semi = any(sep in rb["next_sent"] for sep in (";", "；", "—"))
                has_f_multi_clause = rb["next_sent"].count(",") + rb["next_sent"].count("，") >= 2
                sent_cnt_balanced = abs(len(en_sents) - len(r_f_sents)) <= 1 or (has_f_multi_clause and len(r_f_sents) < len(en_sents))
                gap_dropped = (1 <= next_rf_gap < next_en_gap <= 5) and not has_f_semi and not has_f_multi_clause
                if ((ratio >= 3.0 and not has_f_semi and not (has_f_multi_clause and sent_cnt_balanced))
                    or (ratio <= 0.30 and not has_en_semi)
                    or (gap_dropped and ratio >= 2.15)):
                    _record(
                        kind,
                        "疑似改点后邻句错位或漏句（篇幅比异常）",
                        f"{kind}改点块【后一句】英外长度严重失衡（折算比 {ratio:.2f}x）：英文后句「{eb['next_sent'][:80]}」 vs 外文后句「{rb['next_sent'][:80]}」，疑似漏译后句导致错位！",
                        eb,
                        rb,
                        side="next",
                        suspect_snippet=rb["next_sent"],
                    )

    for f_item in findings:
        f_item.pop("_dedup", None)
    return findings


def _batch_verify_neighbor_pairs_with_ai(
    candidates: Sequence[dict],
    api_key: Union[str, List[str], ApiKeyPool],
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
) -> Dict[int, Tuple[bool, str]]:
    """
    Optional AI semantic verification for RV/UP preceding & following sentence pairs `(en_adj, f_adj)`.
    Returns `{cand_id: (is_consistent, reason)}`.
    """
    results: Dict[int, Tuple[bool, str]] = {}
    if not candidates or not api_key:
        return results

    batch_size = 10
    for b_start in range(0, len(candidates), batch_size):
        chunk = candidates[b_start : b_start + batch_size]
        prompt_lines = [
            "你是多语种书稿改点入库验收专家。请核对以下改点块紧邻的【英文邻句】与【外文邻句】在语义上是否对应同一句话：",
            "只抓严重错位/漏句/重句问题（不挑剔翻译文风润色）：",
            "1) 外文邻句实际翻译的是更前面或更后面的别的句子（说明中间漏句或覆盖了正常句）；",
            "2) 外文邻句漏掉了英文邻句中的半句（如破折号后半句缺失）；",
            "3) 外文邻句其实是改点本身的旧译文残留重句，根本不对应英文邻句。",
            '请严格仅返回 JSON：{"items": [{"id": 整数ID, "consistent": true或false, "reason": "若不一致请用一句话指出漏了哪句或错位原因"}]}',
            "",
        ]
        for c in chunk:
            prompt_lines.append(
                f"[ID={c['id']}] ({c['kind']}改点的{c['pos_label']})\n"
                f"英文邻句：{c['en_sent']}\n"
                f"外文邻句：{c['f_sent']}\n"
            )
        try:
            resp = call_gemini_json(
                api_key=api_key,
                model=model or "gemini-3.5-flash-lite",
                system_instruction="你是严谨的多语种改点入库邻句核验助手，只输出合法 JSON。",
                user_prompt="\n".join(prompt_lines),
                api_mode=api_mode or "auto",
            )
            if isinstance(resp, dict) and isinstance(resp.get("items"), list):
                for obj in resp["items"]:
                    if isinstance(obj, dict) and "id" in obj:
                        cid = int(obj["id"])
                        ok = bool(obj.get("consistent", True))
                        rsn = str(obj.get("reason") or "").strip()
                        results[cid] = (ok, rsn)
        except Exception:
            continue
    return results


def _highlight_suspect_neighbor_in_qa_cell(tc: ET.Element, snippets: Sequence[str]) -> None:
    """Highlight suspect neighbor text runs in yellow inside `步1B_英外改动痕迹验收稿` Col 3 so reviewers spot them immediately."""
    clean_snips = [s.strip() for s in snippets if s and s.strip() and not s.startswith("（空/")]
    if not clean_snips:
        return
    vis_txt = docx_xml_utils.get_cell_plain_text(tc)
    if not vis_txt.strip():
        return
    spans: List[Tuple[int, int]] = []
    for sn in clean_snips:
        probe = sn[:80]
        loc = docx_xml_utils.find_fuzzy_substring_span(vis_txt, probe)
        if loc is not None and loc[1] > loc[0]:
            spans.append(loc)
    if not spans:
        return

    mark = [False] * len(vis_txt)
    for a, b in spans:
        for k in range(max(0, a), min(len(vis_txt), b)):
            mark[k] = True

    pos = 0
    paras = tc.findall("w:p", NS)
    for p_i, p in enumerate(paras):
        for r in p.findall(".//w:r", NS):
            # Skip deleted runs (<w:delText>) since `vis_txt` counts `<w:t>` runs
            t_els = r.findall("w:t", NS)
            if not t_els:
                continue
            r_txt = "".join(t.text or "" for t in t_els)
            r_len = len(r_txt)
            if r_len > 0 and any(mark[pos + k] for k in range(r_len) if (pos + k) < len(vis_txt)):
                rPr = r.find("w:rPr", NS)
                if rPr is None:
                    rPr = ET.Element(f"{W}rPr")
                    r.insert(0, rPr)
                docx_xml_utils.insert_rpr_child_ordered(
                    rPr, ET.Element(f"{W}highlight", {f"{W}val": "yellow"})
                )
            pos += r_len
        if p_i < len(paras) - 1:
            pos += 1


# ---------------------------------------------------------------------------
# Step 2: Clean Formatting & Apply Optional Proofread Table Updates
# ---------------------------------------------------------------------------

def clean_cell_text_artifacts(text: str, preserve_double_spaces: bool = False, lang_code: str = "") -> str:
    """Strip double spaces (unless Thai), normalize NBSP/zero-width boxes, and clean spaces before punctuation per `lang_code`."""
    raw = text or ""
    keep_dbl = preserve_double_spaces or has_thai_chars(raw) or (lang_code or "").strip().upper() == "TH"
    lines = raw.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    out: List[str] = []
    for ln in lines:
        s = clean_punct_spaces_for_lang(ln, lang_code=lang_code, preserve_double_spaces=keep_dbl)
        s = s.strip(" \t")
        if s:
            out.append(s)
    return "\n".join(out)


def clean_col23_highlights_and_artifacts(
    tc: ET.Element,
    preserve_double_spaces: bool = False,
    lang_code: str = "",
) -> None:
    """
    Clean Col 2 or Col 3 cell in `回稿`:
      - Accept all track changes & unwrap `<w:sdt>`
      - Strip comments
      - Strip yellow/cyan/blue/gray `<w:highlight>` & UP light-blue `<w:shd>`
      - Normalize double spaces (unless Thai / `preserve_double_spaces`), space-before-punct, and empty trailing paragraphs.
    """
    accept_all_revisions_in_cell_safe(tc)
    strip_comments_in_cell(tc)
    for rPr in tc.findall(".//w:rPr", NS):
        hl = rPr.find("w:highlight", NS)
        if hl is not None and hl.attrib.get(f"{W}val") in STRIP_COL23_HIGHLIGHTS:
            rPr.remove(hl)
        shd = rPr.find("w:shd", NS)
        if shd is not None and (shd.attrib.get(f"{W}fill") or "").upper() in STRIP_COL23_SHD_FILLS:
            rPr.remove(shd)
    tcPr = tc.find("w:tcPr", NS)
    if tcPr is not None:
        shd = tcPr.find("w:shd", NS)
        if shd is not None and (shd.attrib.get(f"{W}fill") or "").upper() in STRIP_COL23_SHD_FILLS:
            tcPr.remove(shd)

    # Remove empty redundant paragraphs (keep at least 1 paragraph per cell for valid OOXML)
    paras = tc.findall("w:p", NS)
    non_empty = [p for p in paras if "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()]
    if non_empty and len(non_empty) < len(paras):
        for p in paras:
            if p not in non_empty:
                tc.remove(p)

    # Clean double spaces & space-before-punctuation inside text runs (strictly respecting target language rules!)
    for p in tc.findall("w:p", NS):
        cur_txt = "".join(t.text or "" for t in p.findall(".//w:t", NS))
        keep_dbl = preserve_double_spaces or has_thai_chars(cur_txt)
        cleaned = clean_cell_text_artifacts(cur_txt, preserve_double_spaces=keep_dbl, lang_code=lang_code)
        if cleaned != cur_txt:
            surgical_update_paragraph_text(p, cleaned)
        ensure_xml_space_preserve_in_element(p)


PROOFREAD_5COL_HEADERS = [
    "来源表格与行号",
    "状态 / 异常说明",
    "中文",
    "English",
    "改前列（目标语）",
    "定稿列（Final Version-全）",
    "改动列（Final Version-改动行）",
]
PROOFREAD_5COL_WIDTHS = [1550, 2020, 2000, 2200, 2260, 2270, 2270]

_CLOSING_WRAPPERS = '”"’\'」』）)》】»“„›'
_SENT_END_CHARS = set(".?!。？！…။।॥។۔؟።։")
_CLAUSE_END_CHARS = set(",;:，；：、—–-၊")


def extract_proofread_sources_list(raw_sources: Optional[Sequence[str]]) -> List[str]:
    """
    Extract all Google Sheets URLs (each preserving its `#gid=...`) and local `.xlsx/.csv` paths
    from multi-line text, 2-column `篇目标题\\t链接` paste, or comma/semicolon-separated inputs.
    """
    if not raw_sources:
        return []
    blob = "\n".join(str(x or "") for x in raw_sources if str(x or "").strip())
    if not blob.strip():
        return []
    out: List[str] = []
    seen = set()

    # First try structured 2-column / multi-URL parser
    for _, urls in parse_title_link_table(blob):
        for u in urls:
            u_clean = u.strip().strip('"').strip("'")
            if u_clean and u_clean not in seen:
                if is_google_sheet_url(u_clean) or Path(u_clean).suffix.lower() in (".xlsx", ".csv"):
                    seen.add(u_clean)
                    out.append(u_clean)

    # Also scan raw lines directly in case of standalone local paths or URLs
    for raw_ln in blob.splitlines():
        ln = raw_ln.strip()
        if not ln:
            continue
        urls = re.findall(r"https?://[^\s,，;；\t]+", ln)
        if urls:
            for u in urls:
                if u not in seen:
                    seen.add(u)
                    out.append(u)
        else:
            for seg in raw_ln.split("\t"):
                cand = seg.strip().strip('"').strip("'")
                if cand and cand not in seen and Path(cand).suffix.lower() in (".xlsx", ".csv"):
                    seen.add(cand)
                    out.append(cand)
    return out


def _classify_clause_or_sentence_end(text: str, lang_code: str = "") -> Tuple[str, str]:
    """
    Classify the ending punctuation of `text` (ignoring trailing closing quotes/brackets),
    respecting language-specific punctuation rules (e.g. Greek `;`/`;` = question mark `SENT`
    and `·` = semicolon `CLAUSE`; Armenian `։` = period `SENT` and `.`/`․`/`՝` = `CLAUSE`).
    """
    return classify_sentence_or_clause_end_for_lang(text, lang_code=lang_code)


def _count_sentence_stops(text: str, lang_code: str = "") -> int:
    s = (text or "").strip()
    if not s:
        return 0
    eff = normalize_lang_code(lang_code)
    s_norm = re.sub(r"\.{2,}", "…", s)
    if eff == "HY":
        hy_stops = frozenset("\u0589\u055E\u055C!?…")
        cnt = sum(1 for ch in s_norm if ch in hy_stops)
    elif eff == "GR":
        gr_stops = _SENT_END_CHARS | frozenset({";", "\u037E"})
        cnt = sum(1 for ch in s_norm if ch in gr_stops)
    else:
        cnt = sum(1 for ch in s_norm if ch in _SENT_END_CHARS)
    return max(1, cnt) if cnt > 0 else 0


def pick_proofread_new_text(pr: ProofreadRow, preserve_double_spaces: bool = False) -> str:
    """
    Pick the effective post-proofread target text from `ProofreadRow`:
      - Prefer `改动列` (`pr.changes`) when non-empty and different from `pr.target`;
      - Otherwise use `定稿列` (`pr.final`) when non-empty and different from `pr.target`.
    """
    keep_dbl = preserve_double_spaces or has_thai_chars(pr.target) or has_thai_chars(pr.changes) or has_thai_chars(pr.final)
    old_s = clean_cell_spaces(pr.target, preserve_double_spaces=keep_dbl)
    chg_s = clean_cell_spaces(pr.changes, preserve_double_spaces=keep_dbl)
    fin_s = clean_cell_spaces(pr.final, preserve_double_spaces=keep_dbl)
    if chg_s and chg_s != old_s:
        return chg_s
    if fin_s and fin_s != old_s:
        return fin_s
    return ""


def make_proofread_5col_row(
    source_pos: str,
    status_reason: str,
    pr: ProofreadRow,
    preserve_double_spaces: bool = False,
) -> List[str]:
    """Format a 7-cell report row containing location, status/reason, and all 5 original proofread columns."""
    keep_dbl = preserve_double_spaces or has_thai_chars(pr.target) or has_thai_chars(pr.changes) or has_thai_chars(pr.final)
    return [
        source_pos,
        status_reason,
        clean_cell_spaces(pr.cn),
        clean_cell_spaces(pr.en),
        clean_cell_spaces(pr.target, preserve_double_spaces=keep_dbl),
        clean_cell_spaces(pr.final, preserve_double_spaces=keep_dbl),
        clean_cell_spaces(pr.changes, preserve_double_spaces=keep_dbl),
    ]


def _batch_check_proofread_semantic_with_ai(
    items: Sequence[Tuple[int, ProofreadRow, str, str]],
    api_key: Union[str, List[str], ApiKeyPool],
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
) -> Dict[int, Tuple[bool, str]]:
    """
    Batch-verify changed proofread rows against Chinese (`r.cn`) & English (`r.en`) via Gemini:
    checks whether meaning matches Chinese, or whether a full sentence became half a sentence / vice versa.
    Returns `{item_idx: (is_consistent, reason)}`.
    """
    results: Dict[int, Tuple[bool, str]] = {}
    if not items or not api_key:
        return results

    batch_size = 10
    for b_start in range(0, len(items), batch_size):
        chunk = items[b_start : b_start + batch_size]
        lines_prompt = [
            "你是多语种翻译定稿质检专家。请逐条核对以下通读修改行的【改后外文】是否与【中文原文】（及英文参考）在意思和句子完整性上吻合：",
            "重点排查：1) 原来是一整句被误删成半句（漏译）；2) 原来是半句被误扩成一整句或串入了上下行内容；3) 改后意思与中文原文不符或相反。",
            "若只是正常的近义词润色、语法微调且意思完整吻合，请判为 `consistent: true`。",
            '请严格只返回 JSON：{"items": [{"id": 整数ID, "consistent": true或false, "reason": "若不一致请简明指出原因，一致则留空"}]}',
            "",
        ]
        for item_id, pr, old_t, new_t in chunk:
            lines_prompt.append(
                f"[ID={item_id}]\n"
                f"中文：{clean_cell_spaces(pr.cn)}\n"
                f"English：{clean_cell_spaces(pr.en)}\n"
                f"改前外文：{old_t}\n"
                f"改后外文：{new_t}\n"
            )
        try:
            resp = call_gemini_json(
                api_key=api_key,
                model=model or "gemini-3.5-flash-lite",
                system_instruction="你是严谨的多语种翻译通读质检助手，只输出合法 JSON。",
                user_prompt="\n".join(lines_prompt),
                api_mode=api_mode or "auto",
            )
            if isinstance(resp, dict) and isinstance(resp.get("items"), list):
                for obj in resp["items"]:
                    if isinstance(obj, dict) and "id" in obj:
                        iid = int(obj["id"])
                        ok = bool(obj.get("consistent", True))
                        rsn = str(obj.get("reason") or "").strip()
                        results[iid] = (ok, rsn)
        except Exception:
            continue
    return results


def evaluate_proofread_sheet_rows(
    parsed: ParsedSheetData,
    chapter_label: str = "",
    enable_ai: bool = False,
    api_key: Union[str, List[str], ApiKeyPool] = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    preserve_double_spaces: bool = False,
    lang_code: str = "",
) -> Tuple[List[dict], List[List[str]]]:
    """
    Unified strict validator for both Scenario 3A and Scenario 3B proofread sheets:
      1. `改动列 == 改前列` (when `改动列` is non-empty) -> DO NOT replace, report all 5 columns.
      2. `改动列 != 定稿列` (when both columns exist/are populated) -> DO NOT replace, report all 5 columns.
      3. Per-language capitalization checks (enabled ONLY for the 26 case-sensitive languages;
         strictly skipped for the 10 non-case languages such as KA/KO/NE/AR/MY/TH/KM/HI/HE/LO):
         - Current row itself has a capitalization error (lowercase sentence start, accidental uppercase
           continuation after comma, or intra-row lowercase after `. ? !` / Greek `;` / Armenian `։`)
           -> DO NOT replace current row; report in `blocked_5col_rows`.
         - Current row itself is valid, e.g. changed trailing `,` -> `.`, while the NEXT row still starts
           with lowercase (or `.` -> `,` while NEXT row still starts uppercase)
           -> ALLOW replacing current row normally, and emit warning report with all 5 columns.
      4. Semantic / clause completeness / length ratio / AI batch verification warnings.
    Returns `(replaceable_items, blocked_5col_rows)` where each item in `replaceable_items` is:
      `{"row": ProofreadRow, "source_pos": str, "old_text": str, "new_text": str, "warnings": List[str]}`.
    """
    src_short = parsed.sheet_name or Path(parsed.source).name
    if chapter_label:
        src_prefix = f"{chapter_label} [{src_short}]"
    else:
        src_prefix = src_short

    sheet_is_thai = preserve_double_spaces or is_thai_target(lang_code, parsed.source, parsed.sheet_name) or any(
        has_thai_chars(r.target) or has_thai_chars(r.final) or has_thai_chars(r.changes)
        for r in parsed.rows[:40]
    )

    sample_targets = [
        clean_cell_spaces(r.target, preserve_double_spaces=sheet_is_thai)
        or clean_cell_spaces(r.final, preserve_double_spaces=sheet_is_thai)
        or clean_cell_spaces(r.changes, preserve_double_spaces=sheet_is_thai)
        for r in parsed.rows[:40]
        if (r.target or r.final or r.changes)
    ]
    hint_list = [x for x in (parsed.source, parsed.sheet_name, chapter_label) if x]
    eff_lang = "TH" if sheet_is_thai else detect_effective_lang_code(
        lang_code=lang_code,
        path_hints=hint_list,
        text_samples=sample_targets,
    )
    case_check_enabled = (not sheet_is_thai) and is_case_checked_language(
        lang_code=eff_lang or lang_code,
        path_hints=hint_list,
        text_samples=sample_targets,
    )

    has_changes_col = ("changes" in parsed.column_indices) and any(
        bool(clean_cell_spaces(r.changes, preserve_double_spaces=sheet_is_thai)) for r in parsed.rows
    )
    has_final_col = ("final" in parsed.column_indices) and any(
        bool(clean_cell_spaces(r.final, preserve_double_spaces=sheet_is_thai)) for r in parsed.rows
    )

    # Pre-scan row texts & preliminary column-consistent edits so cross-row checks know neighbor state
    n_rows = len(parsed.rows)
    row_old_list: List[str] = [""] * n_rows
    row_fin_list: List[str] = [""] * n_rows
    row_chg_list: List[str] = [""] * n_rows
    row_prelim_new: List[str] = [""] * n_rows
    row_is_divider: List[bool] = [False] * n_rows
    row_accepted_text: List[str] = [""] * n_rows

    for i_p, r_p in enumerate(parsed.rows):
        ot = clean_cell_spaces(r_p.target, preserve_double_spaces=sheet_is_thai)
        ft = clean_cell_spaces(r_p.final, preserve_double_spaces=sheet_is_thai)
        ct = clean_cell_spaces(r_p.changes, preserve_double_spaces=sheet_is_thai)
        row_old_list[i_p] = ot
        row_fin_list[i_p] = ft
        row_chg_list[i_p] = ct
        if not ot and not ft and not ct:
            row_is_divider[i_p] = True
            row_accepted_text[i_p] = ""
            continue
        # Preliminary effective new text if column-consistency passes
        col_ok = True
        if ct and ct == ot:
            col_ok = False
        elif ct and ft and ct != ft:
            col_ok = False
        elif has_changes_col and has_final_col:
            if (ft and ft != ot and not ct) or (ct and ct != ot and not ft):
                col_ok = False
        p_new = ""
        if col_ok and ot:
            if ct and ct != ot:
                p_new = ct
            elif (not has_changes_col) and ft and ft != ot:
                p_new = ft
        row_prelim_new[i_p] = p_new
        row_accepted_text[i_p] = p_new if p_new else ot

    replaceable: List[dict] = []
    blocked_5col_rows: List[List[str]] = []
    ai_candidates: List[Tuple[int, ProofreadRow, str, str]] = []

    for idx, r in enumerate(parsed.rows):
        old_t = row_old_list[idx]
        fin_t = row_fin_list[idx]
        chg_t = row_chg_list[idx]
        pos_label = f"{src_prefix} 第{r.row_number}行"

        if not old_t and not fin_t and not chg_t:
            continue

        # Rule 3b: `改动列` non-empty and identical to `改前列` -> report 5 columns, do NOT replace
        if chg_t and chg_t == old_t:
            row_accepted_text[idx] = old_t
            blocked_5col_rows.append(
                make_proofread_5col_row(
                    pos_label, "未替换：改动列与改前列内容相同（无实际改动）", r, preserve_double_spaces=sheet_is_thai
                )
            )
            continue

        # Rule 3a: `改动列` and `定稿列` differ -> CANNOT replace, report 5 columns
        if chg_t and fin_t and chg_t != fin_t:
            row_accepted_text[idx] = old_t
            blocked_5col_rows.append(
                make_proofread_5col_row(
                    pos_label, "禁止替换：改动列与定稿列内容不一致", r, preserve_double_spaces=sheet_is_thai
                )
            )
            continue

        if has_changes_col and has_final_col:
            if fin_t and fin_t != old_t and not chg_t:
                row_accepted_text[idx] = old_t
                blocked_5col_rows.append(
                    make_proofread_5col_row(
                        pos_label, "禁止替换：定稿列有改动但改动列为空（改动列与定稿列不一致）", r, preserve_double_spaces=sheet_is_thai
                    )
                )
                continue
            if chg_t and chg_t != old_t and not fin_t:
                row_accepted_text[idx] = old_t
                blocked_5col_rows.append(
                    make_proofread_5col_row(
                        pos_label, "禁止替换：改动列有改动但定稿列为空（改动列与定稿列不一致）", r, preserve_double_spaces=sheet_is_thai
                    )
                )
                continue

        # Determine effective new text for genuinely modified rows
        if chg_t and chg_t != old_t:
            eff_new = chg_t
        elif (not has_changes_col) and fin_t and fin_t != old_t:
            eff_new = fin_t
        else:
            row_accepted_text[idx] = old_t
            continue

        if not old_t:
            row_accepted_text[idx] = ""
            blocked_5col_rows.append(
                make_proofread_5col_row(
                    pos_label, "禁止替换：改前列为空，无法定位原句", r, preserve_double_spaces=sheet_is_thai
                )
            )
            continue

        warnings: List[str] = []

        # ------------------------------------------------------------------
        # Policy B: Current-Row Self Capitalization Validation (26 cased languages ONLY)
        #   If the edited row ITSELF has a capitalization mistake, DO NOT replace it; only report!
        # ------------------------------------------------------------------
        if case_check_enabled:
            case_block_reasons: List[str] = []
            old_lead = extract_leading_case_info(old_t, lang_code=eff_lang)
            new_lead = extract_leading_case_info(eff_new, lang_code=eff_lang)
            en_lead = extract_leading_case_info(clean_cell_spaces(r.en), lang_code="EN")

            prev_is_divider_or_start = (idx == 0) or row_is_divider[idx - 1]
            prev_eff_text = "" if prev_is_divider_or_start else row_accepted_text[idx - 1]
            prev_was_edited = (not prev_is_divider_or_start) and (row_accepted_text[idx - 1] != row_old_list[idx - 1])
            prev_kind, prev_p = (
                ("NONE", "")
                if prev_is_divider_or_start
                else _classify_clause_or_sentence_end(prev_eff_text, lang_code=eff_lang)
            )
            prev_strict_sent, prev_sent_p = (
                (False, "")
                if prev_is_divider_or_start
                else ends_with_strict_sentence_stop(prev_eff_text, lang_code=eff_lang)
            )

            # Scenario 3a: Current row starts a sentence, yet `eff_new` begins with a lowercase cased letter
            if new_lead["kind"] == "LOWER":
                if prev_is_divider_or_start and (
                    old_lead["kind"] == "UPPER"
                    or (old_lead["kind"] != "LOWER" and en_lead["kind"] == "UPPER")
                ):
                    case_block_reasons.append(
                        f"本行句首字母「{new_lead['first_char']}」未大写（首词「{new_lead['first_word']}」）"
                    )
                elif (not prev_is_divider_or_start) and prev_strict_sent and (
                    prev_was_edited
                    or old_lead["kind"] == "UPPER"
                    or en_lead["kind"] != "LOWER"
                    or prev_sent_p != "."
                ):
                    case_block_reasons.append(
                        f"上一行以整句标点「{prev_sent_p}」结尾，本行句首字母「{new_lead['first_char']}」未大写（首词「{new_lead['first_word']}」）"
                    )
                elif (
                    (not prev_is_divider_or_start)
                    and (not prev_strict_sent)
                    and prev_kind != "CLAUSE"
                    and old_lead["kind"] == "UPPER"
                ):
                    case_block_reasons.append(
                        f"本行原为大写句首，改后首字母「{new_lead['first_char']}」误改为小写（首词「{new_lead['first_word']}」）"
                    )

            # Scenario 3b: Previous row ends with comma/semicolon pause, `old_t` started lowercase,
            #              and `eff_new` mistakenly capitalized a non-proper-noun continuation word
            elif (
                (not prev_is_divider_or_start)
                and prev_kind == "CLAUSE"
                and prev_p in (",", ";", "，", "；", "\u0387", "\u00B7", "\u055D", "\u2024")
                and old_lead["kind"] == "LOWER"
                and new_lead["kind"] == "UPPER"
                and (not new_lead["opened_quote"])
            ):
                nw = new_lead["first_word"]
                ow = old_lead["first_word"]
                is_all_caps_acronym = len(nw) >= 2 and nw.isupper()
                is_english_pronoun_i = nw == "I" or nw.startswith(("I'", "I’"))
                if not is_all_caps_acronym and not is_english_pronoun_i:
                    if nw.lower() == ow.lower():
                        case_block_reasons.append(
                            f"上一行末尾为半句标点「{prev_p}」，本行承接半句但首词「{nw}」首字母误改为大写"
                        )
                    elif eff_lang != "DE":
                        # Check if `nw.lower()` appears as a lowercase common word in `old_t` or `eff_new`
                        # and `nw` did NOT appear capitalized mid-sentence in `old_t`
                        nw_pat_exact = re.compile(rf"(?<!\w){re.escape(nw)}(?!\w)")
                        nw_pat_lower = re.compile(rf"(?<!\w){re.escape(nw.lower())}(?!\w)")
                        seen_cap_in_old = bool(nw_pat_exact.search(old_t[1:]))
                        seen_lower_as_common = bool(nw_pat_lower.search(old_t) or nw_pat_lower.search(eff_new[len(nw) :]))
                        if (not seen_cap_in_old) and seen_lower_as_common:
                            case_block_reasons.append(
                                f"上一行末尾为半句标点「{prev_p}」，本行承接半句但首词「{nw}」首字母误改为大写"
                            )
                        elif (not seen_cap_in_old) and en_lead["kind"] == "LOWER":
                            warnings.append(
                                f"【半句首字母大写提醒】上一行末尾为半句标点「{prev_p}」，本行改后首词「{nw}」首字母变为大写，若非专有名词/尊称代词请核查"
                            )

            # Scenario 4: Intra-row lowercase letter immediately starting a new sentence after `. ? !` (or `;` in GR, `։` in HY)
            intra_errs = find_intra_row_lowercase_after_sent_end(old_t, eff_new, lang_code=eff_lang)
            if intra_errs:
                case_block_reasons.extend(intra_errs)

            if case_block_reasons:
                row_accepted_text[idx] = old_t
                blocked_5col_rows.append(
                    make_proofread_5col_row(
                        pos_label,
                        "禁止替换（大小写错误）：" + "；".join(case_block_reasons),
                        r,
                        preserve_double_spaces=sheet_is_thai,
                    )
                )
                continue

        # Current row passed Policy B checks -> accept `eff_new` for replacement
        row_accepted_text[idx] = eff_new

        # ------------------------------------------------------------------
        # Policy A & Rule 3c: Compare `改前` vs `改后` on valid replaced rows
        #   (half-sentence <-> full-sentence + next-row capitalization warnings, length, punctuation)
        # ------------------------------------------------------------------
        old_kind, old_p = _classify_clause_or_sentence_end(old_t, lang_code=eff_lang)
        new_kind, new_p = _classify_clause_or_sentence_end(eff_new, lang_code=eff_lang)
        old_strict_stop, _ = ends_with_strict_sentence_stop(old_t, lang_code=eff_lang)
        new_strict_stop, _ = ends_with_strict_sentence_stop(eff_new, lang_code=eff_lang)

        if old_kind in ("CLAUSE", "NONE") and new_kind == "SENT":
            msg = f"【半句变整句】改前末尾为半句（{f'标点「{old_p}」' if old_p else '无句末标点'}），改后变为整句标点「{new_p}」，请核对是否与中文吻合"
            if case_check_enabled and new_strict_stop and idx + 1 < n_rows and (not row_is_divider[idx + 1]):
                nxt = parsed.rows[idx + 1]
                nxt_txt = row_accepted_text[idx + 1]
                nxt_lead = extract_leading_case_info(nxt_txt, lang_code=eff_lang)
                if nxt_lead["kind"] == "LOWER":
                    msg += (
                        f"（本行已正常替换；但下一行第{nxt.row_number}行句首字母「{nxt_lead['first_char']}」"
                        f"（首词「{nxt_lead['first_word']}」）仍为小写，请核查修改下一行首字母为大写）"
                    )
            warnings.append(msg)
        elif (
            case_check_enabled
            and (not old_strict_stop)
            and new_strict_stop
            and idx + 1 < n_rows
            and (not row_is_divider[idx + 1])
        ):
            # e.g., trailing `…` changed to `.` while next row still begins with lowercase
            nxt = parsed.rows[idx + 1]
            nxt_txt = row_accepted_text[idx + 1]
            nxt_lead = extract_leading_case_info(nxt_txt, lang_code=eff_lang)
            if nxt_lead["kind"] == "LOWER":
                warnings.append(
                    f"【跨行大小写提醒】本行末尾改为整句标点「{new_p}」（本行已正常替换），"
                    f"但下一行第{nxt.row_number}行句首字母「{nxt_lead['first_char']}」（首词「{nxt_lead['first_word']}」）仍为小写，请核查下一行首字母"
                )
        elif old_kind == "SENT" and new_kind in ("CLAUSE", "NONE"):
            msg = (
                f"【整句变半句】改前为完整句（末尾「{old_p}」），"
                f"改后变为{f'半句标点「{new_p}」' if new_p else '无末尾标点'}，请核对是否漏译或与中文不符"
            )
            if (
                case_check_enabled
                and new_kind == "CLAUSE"
                and new_p not in (":", "：", "—", "–", "-")
                and idx + 1 < n_rows
                and (not row_is_divider[idx + 1])
            ):
                nxt = parsed.rows[idx + 1]
                nxt_txt = row_accepted_text[idx + 1]
                nxt_lead = extract_leading_case_info(nxt_txt, lang_code=eff_lang)
                if (
                    nxt_lead["kind"] == "UPPER"
                    and (not nxt_lead["opened_quote"])
                    and nxt_lead["first_word"] != "I"
                ):
                    msg += (
                        f"（本行已正常替换；且下一行第{nxt.row_number}行首词「{nxt_lead['first_word']}」首字母仍为大写，"
                        f"若非专有名词请核查是否需改为小写）"
                    )
            warnings.append(msg)
        elif old_kind == "CLAUSE" and new_kind == "NONE":
            warnings.append(f"【末尾标点丢失】改前末尾有标点「{old_p}」，改后末尾标点缺失")

        old_sc = _count_sentence_stops(old_t, lang_code=eff_lang)
        new_sc = _count_sentence_stops(eff_new, lang_code=eff_lang)
        if old_sc >= 1 and new_sc >= 1 and old_sc != new_sc and not any("半句" in w for w in warnings):
            warnings.append(f"【句数变化】改前约 {old_sc} 句变为改后 {new_sc} 句，请核对是否与中文一致")

        len_ratio = len(eff_new) / max(1, len(old_t))
        old_words = old_t.split()
        new_words = eff_new.split()
        word_sim = (
            difflib.SequenceMatcher(None, [w.lower() for w in old_words], [w.lower() for w in new_words], autojunk=False).ratio()
            if old_words
            else 1.0
        )

        if len(old_t) >= 16 and len_ratio < 0.68:
            warnings.append(
                f"【疑似一句变半句/大幅删减】长度由 {len(old_t)} 缩减至 {len(eff_new)} 字符（-{int((1 - len_ratio) * 100)}%），请对照中文核对有无漏译"
            )
        elif len(old_t) >= 16 and len_ratio > 1.45:
            warnings.append(
                f"【疑似半句扩写/大幅增加】长度由 {len(old_t)} 增加至 {len(eff_new)} 字符（+{int((len_ratio - 1) * 100)}%），请对照中文核对是否多译或串行"
            )

        rec_idx = len(replaceable)
        replaceable.append({
            "row": r,
            "source_pos": pos_label,
            "old_text": old_t,
            "new_text": eff_new,
            "warnings": warnings,
            "word_sim": word_sim,
        })
        if enable_ai and api_key and clean_cell_spaces(r.cn):
            ai_candidates.append((rec_idx, r, old_t, eff_new))
        elif len(old_words) >= 5 and word_sim < 0.55:
            warnings.append(f"【大幅改动需核对中文】词相似度较低（{word_sim:.2f}），请人工核对改后意思是否与中文一致")

    if ai_candidates:
        ai_res = _batch_check_proofread_semantic_with_ai(ai_candidates, api_key=api_key, model=model, api_mode=api_mode)
        for rec_idx, pr, _, _ in ai_candidates:
            if rec_idx in ai_res:
                is_ok, rsn = ai_res[rec_idx]
                if not is_ok:
                    replaceable[rec_idx]["warnings"].append(
                        f"【与中文意思不吻合（AI核对）】{rsn or '改后译文与中文原文存在语义或完整性差异，请人工复核'}"
                    )
            else:
                ws = replaceable[rec_idx]["word_sim"]
                if len(replaceable[rec_idx]["old_text"].split()) >= 5 and ws < 0.55:
                    replaceable[rec_idx]["warnings"].append(
                        f"【大幅改动需核对中文】词相似度较低（{ws:.2f}），请人工核对改后意思是否与中文一致"
                    )

    return replaceable, blocked_5col_rows


# ---------------------------------------------------------------------------
# Report & Aggregated Revision Document Builders
# ---------------------------------------------------------------------------

def _write_simple_report_docx(
    out_path: Path,
    title: str,
    summary_lines: Sequence[str],
    headers: Sequence[str],
    rows_data: Sequence[Sequence[str]],
    col_widths: Optional[Sequence[int]] = None,
    extra_sections: Optional[Sequence[Tuple[str, Sequence[str], Sequence[Sequence[str]], Optional[Sequence[int]]]]] = None,
) -> Path:
    doc = ET.Element(f"{W}document")
    body = ET.SubElement(doc, f"{W}body")

    def _add_p(text: str, bold: bool = False, sz: str = "22", color: str = ""):
        clean_t = docx_xml_utils.strip_illegal_xml_chars(str(text or ""))
        p = ET.SubElement(body, f"{W}p")
        r = ET.SubElement(p, f"{W}r")
        rPr = ET.SubElement(r, f"{W}rPr")
        ET.SubElement(rPr, f"{W}rFonts", {f"{W}ascii": "Georgia", f"{W}eastAsia": "宋体", f"{W}hAnsi": "Georgia"})
        if bold:
            ET.SubElement(rPr, f"{W}b")
        if color:
            ET.SubElement(rPr, f"{W}color", {f"{W}val": color})
        ET.SubElement(rPr, f"{W}sz", {f"{W}val": sz})
        ET.SubElement(rPr, f"{W}szCs", {f"{W}val": sz})
        t = ET.SubElement(r, f"{W}t")
        t.text = clean_t
        if _needs_xml_space_preserve(clean_t):
            t.set(XML_SPACE, "preserve")

    def _add_table(
        sec_headers: Sequence[str],
        sec_rows: Sequence[Sequence[str]],
        sec_widths: Optional[Sequence[int]] = None,
    ):
        if not sec_headers or not sec_rows:
            return
        tbl = ET.SubElement(body, f"{W}tbl")
        tblPr = ET.SubElement(tbl, f"{W}tblPr")
        ET.SubElement(tblPr, f"{W}tblW", {f"{W}w": "14570", f"{W}type": "dxa"})
        ET.SubElement(tblPr, f"{W}tblLayout", {f"{W}type": "fixed"})
        borders = ET.SubElement(tblPr, f"{W}tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            ET.SubElement(borders, f"{W}{side}", {f"{W}val": "single", f"{W}sz": "4", f"{W}space": "0", f"{W}color": "BFBFBF"})

        if sec_widths and len(sec_widths) == len(sec_headers):
            widths = [int(w) for w in sec_widths]
        else:
            default_w = max(1000, 14570 // len(sec_headers))
            widths = [default_w] * len(sec_headers)

        grid = ET.SubElement(tbl, f"{W}tblGrid")
        for w_val in widths:
            ET.SubElement(grid, f"{W}gridCol", {f"{W}w": str(w_val)})

        font_sz = "17" if len(sec_headers) >= 6 else "19"

        def _add_row(vals: Sequence[str], is_hdr: bool = False):
            tr = ET.SubElement(tbl, f"{W}tr")
            for c_idx, v in enumerate(vals):
                w_cur = widths[c_idx] if c_idx < len(widths) else widths[-1]
                tc = ET.SubElement(tr, f"{W}tc")
                tcPr = ET.SubElement(tc, f"{W}tcPr")
                ET.SubElement(tcPr, f"{W}tcW", {f"{W}w": str(w_cur), f"{W}type": "dxa"})
                if is_hdr:
                    ET.SubElement(tcPr, f"{W}shd", {f"{W}val": "clear", f"{W}color": "auto", f"{W}fill": "D9E2F3"})
                lines_cell = docx_xml_utils.strip_illegal_xml_chars(str(v or "")).splitlines() or [""]
                for ln_txt in lines_cell:
                    p = ET.SubElement(tc, f"{W}p")
                    r = ET.SubElement(p, f"{W}r")
                    rPr = ET.SubElement(r, f"{W}rPr")
                    ET.SubElement(rPr, f"{W}rFonts", {f"{W}ascii": "Georgia", f"{W}eastAsia": "宋体", f"{W}hAnsi": "Georgia"})
                    if is_hdr:
                        ET.SubElement(rPr, f"{W}b")
                    ET.SubElement(rPr, f"{W}sz", {f"{W}val": font_sz})
                    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": font_sz})
                    t = ET.SubElement(r, f"{W}t")
                    t.text = ln_txt
                    if _needs_xml_space_preserve(ln_txt):
                        t.set(XML_SPACE, "preserve")

        _add_row(sec_headers, is_hdr=True)
        for row_vals in sec_rows:
            _add_row(row_vals, is_hdr=False)

    _add_p(title, bold=True, sz="28", color="1F4E79")
    for line in summary_lines:
        _add_p(line, bold=False, sz="20")

    _add_table(headers, rows_data, col_widths)

    if extra_sections:
        for sec_title, sec_hdrs, sec_rows, sec_ws in extra_sections:
            if not sec_rows:
                continue
            _add_p("", bold=False, sz="16")
            _add_p(sec_title, bold=True, sz="24", color="1F4E79")
            _add_table(sec_hdrs, sec_rows, sec_ws)

    sect = ET.SubElement(body, f"{W}sectPr")
    ET.SubElement(sect, f"{W}pgSz", {f"{W}w": "16838", f"{W}h": "11906", f"{W}orient": "landscape"})
    ET.SubElement(
        sect,
        f"{W}pgMar",
        {f"{W}top": "1134", f"{W}right": "1134", f"{W}bottom": "1247", f"{W}left": "1134", f"{W}header": "720", f"{W}footer": "720", f"{W}gutter": "0"},
    )

    with docx_xml_utils._ET_NS_LOCK:
        ET.register_namespace("w", W_URI)
        ET.register_namespace("r", R_URI)
        doc_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + ET.tostring(doc, encoding="unicode")).encode("utf-8")

    styles_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        f'<w:styles xmlns:w="{W_URI}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>'
    ).encode("utf-8")
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '</Types>'
    ).encode("utf-8")
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    ).encode("utf-8")
    drels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    ).encode("utf-8")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", rels_xml)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/_rels/document.xml.rels", drels_xml)
    return out_path


def _merge_revision_docs(
    rev_doc_paths: Sequence[Tuple[str, Path]],
    out_path: Path,
    disable_track_revisions: bool = False,
    lang_code: str = "",
) -> Path:
    """
    Merge multiple revision `.docx` documents into one combined `.docx` preserving all `<w:ins>`/`<w:del>`
    track changes, stripping unmerged chapter comment refs, and re-sequencing `w:id` globally so Word
    never reports duplicate markup IDs or missing comment targets.
    """
    if not rev_doc_paths:
        return out_path
    first_title, first_p = rev_doc_paths[0]
    base_root, _, ns_pairs = docx_xml_utils.load_docx_xml(first_p)
    base_body = base_root.find("w:body", NS)
    sect_pr = base_body.find("w:sectPr", NS)
    if sect_pr is not None:
        base_body.remove(sect_pr)

    def _make_banner_p(text: str) -> ET.Element:
        p = ET.Element(f"{W}p")
        r = ET.SubElement(p, f"{W}r")
        rPr = ET.SubElement(r, f"{W}rPr")
        ET.SubElement(rPr, f"{W}b")
        ET.SubElement(rPr, f"{W}color", {f"{W}val": "1F4E79"})
        ET.SubElement(rPr, f"{W}sz", {f"{W}val": "26"})
        ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "26"})
        t = ET.SubElement(r, f"{W}t")
        t.text = f"═══ {text} ═══"
        return p

    base_body.insert(0, _make_banner_p(first_title))

    def _strip_cross_doc_part_refs(subtree: ET.Element) -> None:
        """Remove part-dependent refs (footnotes, endnotes, drawings, inline sectPr) when merging secondary chapters into `first_p`."""
        drop_locs = {"footnoteReference", "endnoteReference", "drawing", "pict", "object"}
        for par in list(subtree.iter()):
            for sub_c in list(par):
                sloc = sub_c.tag.split("}")[-1]
                if sloc in drop_locs:
                    par.remove(sub_c)
                elif sloc == "sectPr" and par.tag.split("}")[-1] == "pPr":
                    par.remove(sub_c)

    for title, doc_p in rev_doc_paths[1:]:
        sub_root, _, _ = docx_xml_utils.load_docx_xml(doc_p)
        sub_body = sub_root.find("w:body", NS)
        if sub_body is None:
            continue
        pb_p = ET.Element(f"{W}p")
        pb_r = ET.SubElement(pb_p, f"{W}r")
        ET.SubElement(pb_r, f"{W}br", {f"{W}type": "page"})
        base_body.append(pb_p)
        base_body.append(_make_banner_p(title))
        for ch in list(sub_body):
            if ch.tag.split("}")[-1] != "sectPr":
                ch_copy = copy.deepcopy(ch)
                _strip_cross_doc_part_refs(ch_copy)
                base_body.append(ch_copy)

    # Strip library comment anchors on the combined preview copy & renumber all revision w:id uniquely
    for tc in base_body.findall(".//w:tc", NS):
        strip_comments_in_cell(tc)
    next_rev_id = 1
    for el in base_body.iter():
        if el.tag.split("}")[-1] in ("ins", "del"):
            el.set(f"{W}id", str(next_rev_id))
            next_rev_id += 1

    if sect_pr is not None:
        base_body.append(sect_pr)
    if disable_track_revisions:
        save_docx_without_track_revisions_flag(
            first_p, out_path, base_root, ns_pairs, comments_root=None, lang_code=lang_code
        )
    else:
        ensure_xml_space_preserve_in_element(base_root)
        docx_xml_utils.save_docx_xml(first_p, out_path, base_root, ns_pairs, comments_root=None)
    return out_path


def _extract_rows_with_titles(doc_root: ET.Element) -> List[Tuple[str, ET.Element]]:
    """
    Walk `w:body` in document order, tracking preceding `<w:p>` chapter titles before each `<w:tbl>`.
    Returns `[(chapter_title_hint, tr_element), ...]` for all rows with >= 2 cells (supports both 3-col and 2-col Korean).
    """
    body = doc_root.find("w:body", NS)
    if body is None:
        return [("", tr) for tr in doc_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]

    out: List[Tuple[str, ET.Element]] = []
    cur_title = ""
    for ch in body:
        loc = ch.tag.split("}")[-1]
        if loc == "p":
            ptxt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if ptxt:
                # Strip common workflow suffixes such as "通读", "改点" while keeping actual chapter title
                cleaned_t = re.sub(r"(?:\s*[-—_]*\s*(?:通读|改点|初筛|定稿))+$", "", ptxt).strip()
                cur_title = cleaned_t or ptxt
        elif loc == "tbl":
            for tr in ch.findall("w:tr", NS):
                if len(tr.findall("w:tc", NS)) >= 2:
                    out.append((cur_title, tr))
    return out


# ---------------------------------------------------------------------------
# Main Scenario 3A Orchestrator: `run_library_ingestion_pipeline`
# ---------------------------------------------------------------------------

def run_library_ingestion_pipeline(
    sent_path: Union[str, Path],
    returned_path: Union[str, Path],
    library_dir: Union[str, Path],
    output_dir: Union[str, Path],
    conflict_policy: str = "keep_library",  # "keep_library" | "skip_paragraph"
    revision_merge_mode: str = "single",    # "single" | "batch" | "per_article"
    revision_batch_size: int = 10,
    check_only: bool = False,
    proofread_sources: Optional[Sequence[str]] = None,
    col_config: Optional[ColumnMappingConfig] = None,
    oauth: Optional[GoogleOAuthManager] = None,
    api_key: Union[str, List[str], ApiKeyPool] = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    date_str: str = "",
    lang_code: str = "",
    enable_punct_regex_check: bool = True,
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> dict:
    """
    Execute Scenario 3A (`改点入库`) end-to-end:
      - Step 1A: Reject revisions on `发稿`, compare with `library_dir` (normalizing artificial Col 3 `\\n` breaks),
                 automatically ACCEPT normal Cyan (`RV`) English diffs, and output ONLY remaining non-cyan/foreign diffs.
      - Step 1B: Diff `true_old_baseline` (library old English on Cyan + rejected `发稿` on non-Cyan) vs `回稿`
                 so both UP and Cyan RV show track changes, and detect structural anomalies with Word comments.
      - Step 2: Clean formatting artifacts on `回稿` + validate & strictly exact-match replace multi-link proofread tables
                (reporting full 5 columns whenever `改动列!=定稿列`, `改动列==改前列`, not found in `回稿`, or clause/meaning anomaly).
      - Step 3: Extract matched library chapters to `改前/`, perform surgical write-back to `改后/`
                (preserving original filenames, dates, inline styles, & overlaying Col 1 Chinese shading),
                and generate `修订稿/` (shown on `改后`).
    """
    lib_p = Path(library_dir).resolve()
    out_d = Path(output_dir).resolve()
    if not lib_p.is_dir():
        raise FileNotFoundError(f"找不到语种总库目录：{lib_p}")
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = docx_xml_utils.sanitize_filename_part(
        (date_str or "").strip() or datetime.now().strftime("%Y%m%d"),
        fallback=datetime.now().strftime("%Y%m%d"),
        max_len=16,
    )

    if progress_fn:
        progress_fn(3.0, "正在配对发稿与回稿并加载语种总库索引...")
    pairs, unpaired_s, unpaired_r = pair_sent_and_returned_files(sent_path, returned_path)
    if log_fn:
        log_fn(f"📂 自动配对完成：成功配对 {len(pairs)} 组发稿/回稿")
        for sf, rf in pairs:
            log_fn(f"   • 发稿：{sf.name}  ↔  回稿：{rf.name}")
        if unpaired_s:
            log_fn(f"⚠️ 未配对发稿 ({len(unpaired_s)})：{', '.join(f.name for f in unpaired_s)}")
        if unpaired_r:
            log_fn(f"⚠️ 未配对回稿 ({len(unpaired_r)})：{', '.join(f.name for f in unpaired_r)}")

    if not pairs:
        raise ValueError("未能配对任何发稿与回稿文档，请检查文件路径或命名。")

    idx_stats = ensure_library_index(str(lib_p), log_fn=log_fn)
    lib_index = library_index.get_library_index(lib_p)
    if log_fn:
        log_fn(f"📚 总库索引就绪：共 {idx_stats.get('total_files', 0)} 篇文档（{idx_stats.get('total_rows', 0)} 段）")

    rel_keys_probe = list(getattr(lib_index, "files_map", {}).keys()) or []
    is_thai_lib = bool(
        is_thai_target(lang_code, str(lib_p))
        or any(is_thai_target("", str(rk)) for rk in rel_keys_probe[:30])
    )
    if is_thai_lib:
        eff_lang_code = "TH"
    else:
        eff_lang_code = detect_effective_lang_code(
            lang_code,
            path_hints=[lib_p.name, str(lib_p)]
            + [sf.name for sf, _ in pairs[:10]]
            + [rf.name for _, rf in pairs[:10]]
            + [str(rk) for rk in rel_keys_probe[:20]],
        )
    if log_fn and eff_lang_code:
        log_fn(f"🌐 识别目标语种规则：{eff_lang_code}")

    # Optional: load & strictly validate multiple Google Sheets links / local `.xlsx/.csv` proofread tables
    clean_pr_sources = extract_proofread_sources_list(proofread_sources)
    pending_pr_items: List[dict] = []
    proofread_5col_rows: List[List[str]] = []
    all_parsed_pr_sheets: List[Tuple[str, object]] = []

    for s_idx, s_clean in enumerate(clean_pr_sources):
        try:
            parsed = load_proofread_table(s_clean, col_config=col_config, oauth=oauth, lang_code=eff_lang_code)
            all_parsed_pr_sheets.append((s_clean, parsed))
            rep_items, blocked_5col = evaluate_proofread_sheet_rows(
                parsed=parsed,
                chapter_label="",
                enable_ai=bool(api_key),
                api_key=api_key,
                model=model,
                api_mode=api_mode,
                preserve_double_spaces=is_thai_lib,
                lang_code=eff_lang_code,
            )
            for it in rep_items:
                it["matched"] = False
                pending_pr_items.append(it)
            proofread_5col_rows.extend(blocked_5col)
            if log_fn:
                log_fn(
                    f"📊 已读取通读表 [{s_idx + 1}/{len(clean_pr_sources)}]（{parsed.sheet_name}）："
                    f"共 {len(parsed.rows)} 行，有效待替换 {len(rep_items)} 条，列校验拦截 {len(blocked_5col)} 条"
                )
        except Exception as ex:
            err_pr = ProofreadRow(row_number=0, cn="", en="", target="", changes="", final="", source_label=s_clean)
            proofread_5col_rows.append(make_proofread_5col_row(s_clean[:60], f"读取通读表失败：{ex}", err_pr))
            if log_fn:
                log_fn(f"⚠️ 读取通读表失败：{s_clean} -> {ex}")

    lib_doc_cache: Dict[Path, Tuple[ET.Element, List[ET.Element]]] = {}

    def _get_lib_rows(lib_file: Path) -> List[ET.Element]:
        if lib_file not in lib_doc_cache:
            lr, _, _ = docx_xml_utils.load_docx_xml(lib_file)
            unwrap_sdt_in_element(lr)
            lib_doc_cache[lib_file] = (lr, lr.findall(".//w:tbl/w:tr", NS))
        return lib_doc_cache[lib_file][1]

    # Collect per-library-file updates: {lib_file: [update_spec, ...]}
    lib_updates: Dict[Path, List[dict]] = {}
    ret_row_target_map: Dict[Tuple[Path, int], dict] = {}
    step1a_mismatches: List[dict] = []
    step1b_anomalies: List[dict] = []
    neighbor_anomalies: List[dict] = []
    saved_reports: List[str] = []
    pre_extract_files: List[str] = []
    sent_vs_before_rev_files: List[str] = []
    per_pair_pre_ext_docs: List[Tuple[str, Path]] = []
    per_pair_pre_cmp_docs: List[Tuple[str, Path]] = []
    proofread_applied_total = 0

    for p_idx, (sf, rf) in enumerate(pairs):
        pct_base = 8.0 + (p_idx / max(1, len(pairs))) * 45.0
        if progress_fn:
            progress_fn(pct_base, f"正在验收检查 [{p_idx + 1}/{len(pairs)}]：{rf.name}")
        if log_fn:
            log_fn(f"\n🔍 === [{p_idx + 1}/{len(pairs)}] 第一步验收检查：{rf.name} ===")

        is_thai_pair = is_thai_lib or is_thai_target(eff_lang_code, sf.name, rf.name)

        s_root, _, s_ns = docx_xml_utils.load_docx_xml(sf)
        r_root, _, r_ns = docx_xml_utils.load_docx_xml(rf)
        unwrap_sdt_in_element(s_root)
        unwrap_sdt_in_element(r_root)
        r_comments_map = docx_xml_utils.load_docx_comments_map(rf)

        s_titled_rows = _extract_rows_with_titles(s_root)
        r_rows = [tr for tr in r_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]

        # Build lookup of returned rows by Col 1 Chinese key + indexed list for verified fuzzy fallback
        r_by_cn: Dict[str, List[Tuple[int, ET.Element]]] = {}
        r_cn_keys: List[str] = []
        for r_idx_el, r_tr in enumerate(r_rows):
            r_tcs = r_tr.findall("w:tc", NS)
            r_c1 = copy.deepcopy(r_tcs[0])
            accept_all_revisions_in_cell_safe(r_c1)
            k = _norm_cn_key(docx_xml_utils.get_cell_plain_text(r_c1))
            r_cn_keys.append(k)
            if k:
                r_by_cn.setdefault(k, []).append((r_idx_el, r_tr))
        used_r_indices: set = set()

        # Prepare Step 1B annotated diff document (cloned from `发稿`, with Col 1 revisions rejected cleanly)
        qa_root = copy.deepcopy(s_root)
        for _tc_qa in qa_root.findall(".//w:tbl/w:tr/w:tc", NS):
            reject_all_revisions_in_cell(_tc_qa)
            strip_comments_in_cell(_tc_qa)
        qa_rows = [tr for tr in qa_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]
        qa_comments_root = docx_xml_utils.new_comments_root()
        qa_id_alloc = docx_xml_utils.CommentIdAllocator(doc_root=qa_root, comments_root=qa_comments_root)
        rev_counter = [100]

        # Prepare Step 1A mismatch diff document (FIRST reject ALL `发稿` revisions across all cells!)
        mism_root = copy.deepcopy(s_root)
        for _tc_m in mism_root.findall(".//w:tbl/w:tr/w:tc", NS):
            reject_all_revisions_in_cell(_tc_m)
            strip_comments_in_cell(_tc_m)
        mism_rows = [tr for tr in mism_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]
        mism_row_indices_kept: set = set()
        mism_has_any = False

        # Pre-pass: match all rows of `(sf, rf)` so exact proofread items can match by CN first, then exact Col 3 fallback
        pair_row_contexts: List[dict] = []
        for r_i, (row_title_hint, s_tr) in enumerate(s_titled_rows):
            s_tcs = s_tr.findall("w:tc", NS)
            s_c1_copy = copy.deepcopy(s_tcs[0])
            reject_all_revisions_in_cell(s_c1_copy)
            s_c1_rej_text = docx_xml_utils.get_cell_plain_text(s_c1_copy)
            cn_text = s_c1_rej_text.strip()
            s_c1_acc = copy.deepcopy(s_tcs[0])
            accept_all_revisions_in_cell_safe(s_c1_acc)
            cn_acc_key = _norm_cn_key(docx_xml_utils.get_cell_plain_text(s_c1_acc))
            cn_key = _norm_cn_key(cn_text) or cn_acc_key
            if not cn_key:
                continue

            r_tr = None
            matched_r_idx = -1

            def _pop_unused_from_bucket(k_lookup: str) -> Optional[Tuple[int, ET.Element]]:
                bucket = r_by_cn.get(k_lookup)
                if not bucket:
                    return None
                while bucket:
                    cand_ri, cand_tr = bucket.pop(0)
                    if cand_ri not in used_r_indices:
                        return cand_ri, cand_tr
                return None

            hit_exact = _pop_unused_from_bucket(cn_acc_key) if cn_acc_key else None
            if hit_exact is None and cn_key:
                hit_exact = _pop_unused_from_bucket(cn_key)
            if hit_exact is not None:
                matched_r_idx, r_tr = hit_exact
            else:
                # Verified fuzzy Chinese match ONLY (NEVER blind positional overwrite across unrelated articles!)
                probe_k = cn_acc_key or cn_key
                best_ri = -1
                best_sim = 0.0
                for cand_ri, cand_k in enumerate(r_cn_keys):
                    if cand_ri in used_r_indices or not cand_k:
                        continue
                    if len(probe_k) >= 10 and len(cand_k) >= 10 and (probe_k in cand_k or cand_k in probe_k):
                        sim = 0.90 + (0.05 if cand_ri == r_i else 0.0)
                    else:
                        sim = difflib.SequenceMatcher(None, probe_k, cand_k, autojunk=False).ratio()
                        if cand_ri == r_i:
                            sim += 0.03
                    if sim > best_sim:
                        best_sim = sim
                        best_ri = cand_ri
                min_req_sim = 0.58 if len(probe_k) >= 8 else 0.75
                if best_ri >= 0 and best_sim >= min_req_sim:
                    matched_r_idx = best_ri
                    r_tr = r_rows[best_ri]

            if r_tr is None:
                step1b_anomalies.append({
                    "file": rf.name,
                    "chapter": row_title_hint or sf.stem,
                    "row_idx": r_i + 1,
                    "cn_preview": cn_text[:45],
                    "issues": "【回稿缺失对应段落】发稿中的该段落未在回稿中找到匹配的中文行，已自动跳过回写以防窜段覆盖总库。",
                })
                if log_fn:
                    log_fn(
                        f"⚠️ [防窜段保护] {sf.name} 第 {r_i + 1} 行（「{cn_text[:30]}」）在回稿 {rf.name} 中无对应段落，已跳过绝不覆盖总库！"
                    )
                continue
            if matched_r_idx >= 0:
                used_r_indices.add(matched_r_idx)
            r_tcs = r_tr.findall("w:tc", NS)
            is_2col_row = len(s_tcs) == 2 or len(r_tcs) == 2

            r_c1_clean = copy.deepcopy(r_tcs[0])
            accept_all_revisions_in_cell_safe(r_c1_clean)
            r_c1_clean_text = docx_xml_utils.get_cell_plain_text(r_c1_clean)

            if is_2col_row:
                r_c2_clean = r_c1_clean_text
                r_c3_comments = get_cell_comment_texts(r_tcs[1], r_comments_map)
                r_c3_clean_tc = copy.deepcopy(r_tcs[1])
                pair_lang = eff_lang_code or detect_effective_lang_code("", [sf.name, rf.name], [docx_xml_utils.get_cell_plain_text(r_c3_clean_tc)])
                clean_col23_highlights_and_artifacts(
                    r_c3_clean_tc, preserve_double_spaces=is_thai_pair, lang_code=pair_lang
                )
                r_c3_clean = normalize_special_spaces_in_text(
                    docx_xml_utils.get_cell_plain_text(r_c3_clean_tc), lang_code=pair_lang
                )
            else:
                r_c2_clean_tc = copy.deepcopy(r_tcs[1])
                clean_col23_highlights_and_artifacts(r_c2_clean_tc, preserve_double_spaces=False, lang_code="EN")
                r_c2_clean = normalize_special_spaces_in_text(
                    docx_xml_utils.get_cell_plain_text(r_c2_clean_tc), lang_code="EN"
                )

                r_c3_comments = get_cell_comment_texts(r_tcs[2], r_comments_map)
                r_c3_clean_tc = copy.deepcopy(r_tcs[2])
                pair_lang = eff_lang_code or detect_effective_lang_code("", [sf.name, rf.name], [docx_xml_utils.get_cell_plain_text(r_c3_clean_tc)])
                if not eff_lang_code and pair_lang:
                    eff_lang_code = pair_lang
                clean_col23_highlights_and_artifacts(
                    r_c3_clean_tc, preserve_double_spaces=is_thai_pair, lang_code=pair_lang
                )
                r_c3_clean = normalize_special_spaces_in_text(
                    docx_xml_utils.get_cell_plain_text(r_c3_clean_tc), lang_code=pair_lang
                )

            pair_row_contexts.append({
                "r_i": r_i,
                "matched_r_idx": matched_r_idx,
                "is_2col_row": is_2col_row,
                "row_title_hint": row_title_hint,
                "s_tcs": s_tcs,
                "r_tcs": r_tcs,
                "s_c1_copy": s_c1_copy,
                "s_c1_rej_text": s_c1_rej_text,
                "r_c1_clean_text": r_c1_clean_text,
                "cn_text": cn_text,
                "cn_key": cn_key,
                "r_c2_clean": r_c2_clean,
                "r_c3_clean": r_c3_clean,
                "r_c3_comments": r_c3_comments,
            })

        # Apply strict exact-match proofread replacements (`改前列` must match `回稿` 100% verbatim!)
        if pending_pr_items and pair_row_contexts:
            # Pass 1: CN key overlap + 100% exact target match in `r_c3_clean`
            for item in pending_pr_items:
                if item["matched"]:
                    continue
                old_exact = item["old_text"]
                new_exact = item["new_text"]
                pr_cn_k = _norm_cn_key(item["row"].cn)
                if not pr_cn_k:
                    continue
                for ctx in pair_row_contexts:
                    if (pr_cn_k in ctx["cn_key"] or ctx["cn_key"] in pr_cn_k) and (old_exact in ctx["r_c3_clean"]):
                        ctx["r_c3_clean"] = ctx["r_c3_clean"].replace(old_exact, new_exact, 1)
                        item["matched"] = True
                        proofread_applied_total += 1
                        break

            # Pass 2: Fallback 100% exact target match across `pair_row_contexts` when CN in sheet was blank/partial
            for item in pending_pr_items:
                if item["matched"]:
                    continue
                old_exact = item["old_text"]
                new_exact = item["new_text"]
                for ctx in pair_row_contexts:
                    if old_exact in ctx["r_c3_clean"]:
                        ctx["r_c3_clean"] = ctx["r_c3_clean"].replace(old_exact, new_exact, 1)
                        item["matched"] = True
                        proofread_applied_total += 1
                        break

        ai_neighbor_queue: List[dict] = []
        sent_row_lib_match: Dict[int, dict] = {}

        for ctx in pair_row_contexts:
            r_i = ctx["r_i"]
            is_2col_row = bool(ctx.get("is_2col_row"))
            row_title_hint = ctx["row_title_hint"]
            s_tcs = ctx["s_tcs"]
            r_tcs = ctx["r_tcs"]
            s_c1_copy = ctx["s_c1_copy"]
            s_c1_rej_text = ctx["s_c1_rej_text"]
            r_c1_clean_text = ctx["r_c1_clean_text"]
            cn_text = ctx["cn_text"]
            r_c2_clean = ctx["r_c2_clean"]
            r_c3_clean = ctx["r_c3_clean"]
            r_c3_comments = ctx["r_c3_comments"]

            # Extract rejected `发稿` diff column & Foreign column
            if is_2col_row:
                s_c2_rej_full_tc = s_c1_copy
                s_c2_rej_full = s_c1_rej_text
                s_c3_rej_tc = copy.deepcopy(s_tcs[1])
                reject_all_revisions_in_cell(s_c3_rej_tc)
                s_c3_rej = docx_xml_utils.get_cell_plain_text(s_c3_rej_tc)
            else:
                s_c2_rej_full_tc = copy.deepcopy(s_tcs[1])
                reject_all_revisions_in_cell(s_c2_rej_full_tc)
                s_c2_rej_full = docx_xml_utils.get_cell_plain_text(s_c2_rej_full_tc)

                s_c3_rej_tc = copy.deepcopy(s_tcs[2])
                reject_all_revisions_in_cell(s_c3_rej_tc)
                s_c3_rej = docx_xml_utils.get_cell_plain_text(s_c3_rej_tc)

            # Locate in library via 5-stage library index search (with title disambiguation + fallback)
            matched_row, _, _ = step1_extract_and_diff.search_library_row_5stage(
                cur_title=row_title_hint,
                tc1=s_c1_copy,
                tc2=s_tcs[1] if not is_2col_row else s_c1_copy,
                inp_cn=cn_text,
                inp_en="" if is_2col_row else s_c2_rej_full,
                lib_index=lib_index,
            )
            if matched_row is None and row_title_hint:
                matched_row, _, _ = step1_extract_and_diff.search_library_row_5stage(
                    cur_title="",
                    tc1=s_c1_copy,
                    tc2=s_tcs[1] if not is_2col_row else s_c1_copy,
                    inp_cn=cn_text,
                    inp_en="" if is_2col_row else s_c2_rej_full,
                    lib_index=lib_index,
                )

            lib_file_p: Optional[Path] = None
            lib_row_idx: int = -1
            lib_c1_text = ""
            lib_c2_text = ""
            lib_c3_text = ""
            is_mismatch = False
            mismatch_reason = ""
            c1_is_excerpt = False
            c2_is_excerpt = False
            c3_is_excerpt = False
            true_old_c2 = s_c2_rej_full
            s_c3_aligned = s_c3_rej
            is_thai_row = is_thai_pair or has_thai_chars(s_c3_rej) or has_thai_chars(r_c3_clean)

            if matched_row is not None:
                lib_file_p = lib_index.resolve_file_path(matched_row["rel_path"]).resolve()
                lib_row_idx = int(matched_row["row_idx"])
                lib_trs = _get_lib_rows(lib_file_p)
                if 0 <= lib_row_idx < len(lib_trs):
                    ltcs = lib_trs[lib_row_idx].findall("w:tc", NS)
                    lib_row_2col = len(ltcs) == 2
                    if len(ltcs) >= 2:
                        lt1 = copy.deepcopy(ltcs[0])
                        accept_all_revisions_in_cell_safe(lt1)
                        lib_c1_text = docx_xml_utils.get_cell_plain_text(lt1)
                        if lib_row_2col or is_2col_row:
                            is_2col_row = True
                            lt3 = copy.deepcopy(ltcs[1])
                            accept_all_revisions_in_cell_safe(lt3)
                            lib_c2_text = lib_c1_text
                            lib_c3_text = docx_xml_utils.get_cell_plain_text(lt3)
                            c2_info = analyze_sent_col2_vs_library(s_tcs[0], lib_c1_text)
                        else:
                            lt2 = copy.deepcopy(ltcs[1])
                            lt3 = copy.deepcopy(ltcs[2])
                            accept_all_revisions_in_cell_safe(lt2)
                            accept_all_revisions_in_cell_safe(lt3)
                            lib_c2_text = docx_xml_utils.get_cell_plain_text(lt2)
                            lib_c3_text = docx_xml_utils.get_cell_plain_text(lt3)
                            c2_info = analyze_sent_col2_vs_library(s_tcs[1], lib_c2_text)

                        en_diff = bool(c2_info["has_remaining_diff"])
                        c2_is_excerpt = bool(c2_info["is_excerpt"])
                        step1a_c2_target = str(c2_info["step1a_target"])
                        true_old_c2 = str(c2_info["true_old_baseline"])

                        is_thai_row = (
                            is_thai_pair
                            or is_thai_target("", lib_file_p.name)
                            or has_thai_chars(s_c3_rej)
                            or has_thai_chars(lib_c3_text)
                            or has_thai_chars(r_c3_clean)
                        )

                        # Step 1A Foreign col: treat isolated RV blank-line splits (`\n\n`) identically to single/Thai-double spaces!
                        # Special case: full-paragraph retranslation where `发稿` Col 3 was intentionally cleared (`""`) while `回稿` provides the new translation.
                        sent_col3_was_blank = (not s_c3_rej.strip()) and bool(r_c3_clean.strip())
                        if sent_col3_was_blank:
                            s_c3_aligned = lib_c3_text
                            c3_is_excerpt = False
                            f_diff = False
                        else:
                            norm_s3_flat = _norm_compare_flat_ws(s_c3_rej, preserve_double_spaces=is_thai_row)
                            norm_l3_flat = _norm_compare_flat_ws(lib_c3_text, preserve_double_spaces=is_thai_row)
                            s_c3_aligned = _align_sent_text_breaks_to_library(
                                s_c3_rej, lib_c3_text, preserve_double_spaces=is_thai_row
                            )
                            c3_is_excerpt = bool(norm_s3_flat and norm_s3_flat != norm_l3_flat and norm_s3_flat in norm_l3_flat)
                            f_diff = (s_c3_aligned != lib_c3_text and norm_s3_flat != norm_l3_flat) and not c3_is_excerpt

                        norm_s1 = _norm_cn_key(s_c1_rej_text)
                        norm_r1 = _norm_cn_key(r_c1_clean_text)
                        norm_l1 = _norm_cn_key(lib_c1_text)
                        c1_is_excerpt = bool(
                            c2_is_excerpt
                            or c3_is_excerpt
                            or (
                                norm_s1
                                and norm_l1
                                and norm_s1 != norm_l1
                                and len(norm_l1) > max(len(norm_s1), len(norm_r1)) * 1.45 + 24
                            )
                        )

                        # If library Col 3 is single-paragraph and `发稿` only had artificial RV `\n\n` breaks,
                        # collapse any leftover `\n` in `r_c3_clean` back to library's sentence separator
                        # (preserving `"  "` 2-space sentence boundary for Thai!)
                        if "\n" not in lib_c3_text.strip() and "\n" in s_c3_rej.strip() and not f_diff and "\n" in r_c3_clean.strip():
                            nl_joiner = "  " if (is_thai_row and ("  " in lib_c3_text or "  " in r_c3_clean)) else ("  " if is_thai_row else " ")
                            r_c3_clean = re.sub(r"[ \t]*\n+[ \t]*", nl_joiner, r_c3_clean).strip()

                        if en_diff or f_diff:
                            is_mismatch = True
                            mism_has_any = True
                            mism_row_indices_kept.add(r_i)
                            reasons = []
                            if en_diff:
                                reasons.append(("中文" if is_2col_row else "英文") + "(接受青色修订后剩余部分)与总库不一致")
                            if f_diff:
                                reasons.append("外文与总库不一致")
                            mismatch_reason = "；".join(reasons)
                            step1a_mismatches.append({
                                "sent_file": sf.name,
                                "chapter": lib_file_p.name,
                                "row_idx": lib_row_idx + 1,
                                "cn_preview": cn_text[:50],
                                "reason": mismatch_reason,
                            })
                            if r_i < len(mism_rows):
                                m_tcs = mism_rows[r_i].findall("w:tc", NS)
                                if is_2col_row:
                                    if en_diff:
                                        render_diff_track_changes_into_cell(
                                            m_tcs[0], s_c2_rej_full, step1a_c2_target, author="总库现状", rev_id_counter=rev_counter
                                        )
                                    if f_diff and len(m_tcs) >= 2:
                                        render_diff_track_changes_into_cell(
                                            m_tcs[1], s_c3_aligned, lib_c3_text, author="总库现状", rev_id_counter=rev_counter
                                        )
                                else:
                                    if en_diff and len(m_tcs) >= 2:
                                        render_diff_track_changes_into_cell(
                                            m_tcs[1], s_c2_rej_full, step1a_c2_target, author="总库现状", rev_id_counter=rev_counter
                                        )
                                    if f_diff and len(m_tcs) >= 3:
                                        render_diff_track_changes_into_cell(
                                            m_tcs[2], s_c3_aligned, lib_c3_text, author="总库现状", rev_id_counter=rev_counter
                                        )

            # Step 1B: Diff `true_old_c2` vs `回稿`, check structural anomalies & RV/UP neighbor consistency
            if r_i < len(qa_rows):
                qa_tcs = qa_rows[r_i].findall("w:tc", NS)
                if is_2col_row and len(qa_tcs) >= 2:
                    render_diff_track_changes_into_cell(
                        qa_tcs[0], true_old_c2, r_c1_clean_text, author="中外验收", rev_id_counter=rev_counter
                    )
                    render_diff_track_changes_into_cell(
                        qa_tcs[1], s_c3_aligned, r_c3_clean, author="中外验收", rev_id_counter=rev_counter
                    )
                    anoms = _detect_col3_anomalies(
                        sent_tc2=s_tcs[0],
                        sent_col2_rej=true_old_c2,
                        ret_col2_clean=r_c1_clean_text,
                        sent_col3_clean=s_c3_aligned,
                        ret_col3_clean=r_c3_clean,
                        ret_col3_comments=r_c3_comments,
                        is_thai=is_thai_row,
                    )
                    nbr_findings = check_row_neighbor_consistency(
                        sent_tc2=s_tcs[0],
                        ret_tc2=r_tcs[0],
                        sent_tc3=s_tcs[1],
                        ret_tc3=r_tcs[1],
                        sent_c2_rej=true_old_c2,
                        ret_c2_clean=r_c1_clean_text,
                        sent_c3_clean=s_c3_aligned,
                        ret_c3_clean=r_c3_clean,
                        is_thai=is_thai_row,
                    )
                    qa_cmt_tc = qa_tcs[1]
                else:
                    render_diff_track_changes_into_cell(
                        qa_tcs[1], true_old_c2, r_c2_clean, author="英外验收", rev_id_counter=rev_counter
                    )
                    render_diff_track_changes_into_cell(
                        qa_tcs[2], s_c3_aligned, r_c3_clean, author="英外验收", rev_id_counter=rev_counter
                    )
                    anoms = _detect_col3_anomalies(
                        sent_tc2=s_tcs[1],
                        sent_col2_rej=true_old_c2,
                        ret_col2_clean=r_c2_clean,
                        sent_col3_clean=s_c3_aligned,
                        ret_col3_clean=r_c3_clean,
                        ret_col3_comments=r_c3_comments,
                        is_thai=is_thai_row,
                    )
                    nbr_findings = check_row_neighbor_consistency(
                        sent_tc2=s_tcs[1],
                        ret_tc2=r_tcs[1],
                        sent_tc3=s_tcs[2],
                        ret_tc3=r_tcs[2],
                        sent_c2_rej=true_old_c2,
                        ret_c2_clean=r_c2_clean,
                        sent_c3_clean=s_c3_aligned,
                        ret_c3_clean=r_c3_clean,
                        is_thai=is_thai_row,
                    )
                    qa_cmt_tc = qa_tcs[2]

                chapter_lbl = lib_file_p.name if lib_file_p else "未定位篇目"
                combined_row_comments: List[str] = list(anoms)
                suspect_snips: List[str] = []

                for nf in nbr_findings:
                    kind_disp = "RV(青色)" if nf["kind"] == "RV" else "UP(黄色)"
                    nbr_summary = f"【邻句一致性告警 - {kind_disp}】{nf['issue_type']}：{nf['reason']}"
                    combined_row_comments.append(
                        f"{nbr_summary}\n"
                        f"  • 英文前句：{nf['en_prev'][:120] or '（无）'}\n"
                        f"  • 外文前句：{nf['f_prev'][:120] or '（无）'}\n"
                        f"  • 英文后句：{nf['en_next'][:120] or '（无）'}\n"
                        f"  • 外文后句：{nf['f_next'][:120] or '（无）'}"
                    )
                    if nf.get("suspect_snippet"):
                        suspect_snips.append(str(nf["suspect_snippet"]))
                    neighbor_anomalies.append({
                        "file": rf.name,
                        "chapter": chapter_lbl,
                        "row_idx": r_i + 1,
                        "kind": kind_disp,
                        "issue_type": nf["issue_type"],
                        "reason": nf["reason"],
                        "en_prev": nf["en_prev"],
                        "en_next": nf["en_next"],
                        "en_block": nf["en_block"],
                        "f_prev": nf["f_prev"],
                        "f_next": nf["f_next"],
                        "f_block": nf["f_block"],
                    })
                    if log_fn:
                        log_fn(
                            f"⚠️ [邻句一致性告警] {rf.name}（{chapter_lbl} 第 {r_i + 1} 行）[{kind_disp}] "
                            f"{nf['issue_type']}：{nf['reason']}"
                        )

                # Queue optional AI semantic verification for unflagged RV/UP neighbor pairs when API Key is provided
                if api_key:
                    en_src_tc = s_tcs[0] if is_2col_row else r_tcs[1]
                    f_src_tc = r_tcs[1] if is_2col_row else r_tcs[2]
                    en_t_ai, en_sp_ai = extract_cell_edit_spans(en_src_tc, is_sent_col3=False)
                    if not en_sp_ai and not is_2col_row:
                        en_t_ai, en_sp_ai = extract_cell_edit_spans(s_tcs[1], is_sent_col3=False)
                    rf_t_ai, rf_sp_ai = extract_cell_edit_spans(f_src_tc, is_sent_col3=False)
                    if not rf_sp_ai:
                        rf_t_ai = r_c3_clean
                        rf_sp_ai = _infer_diff_spans_when_unhighlighted(s_c3_aligned, r_c3_clean, "UP")
                    if en_sp_ai and rf_sp_ai:
                        ebs_ai = _spans_to_sentence_blocks(split_sentences_with_spans(en_t_ai, is_thai=False), en_sp_ai)
                        rbs_ai = _spans_to_sentence_blocks(split_sentences_with_spans(rf_t_ai, is_thai=is_thai_row), rf_sp_ai)
                        if len(ebs_ai) == len(rbs_ai):
                            flagged_sides = {(nf["kind"], nf.get("side", "")) for nf in nbr_findings}
                            for eb_a, rb_a in zip(ebs_ai, rbs_ai):
                                k_a = "RV" if (eb_a["kind"] == "RV" or rb_a["kind"] == "RV") else "UP"
                                if eb_a["prev_sent"] and rb_a["prev_sent"] and (k_a, "prev") not in flagged_sides:
                                    ai_neighbor_queue.append({
                                        "id": len(ai_neighbor_queue),
                                        "row_idx": r_i + 1,
                                        "cn_preview": cn_text[:45],
                                        "chapter": chapter_lbl,
                                        "qa_cmt_tc": qa_cmt_tc,
                                        "kind": k_a,
                                        "pos_label": "前一句",
                                        "en_sent": eb_a["prev_sent"],
                                        "f_sent": rb_a["prev_sent"],
                                        "eb": eb_a,
                                        "rb": rb_a,
                                    })
                                if eb_a["next_sent"] and rb_a["next_sent"] and (k_a, "next") not in flagged_sides:
                                    ai_neighbor_queue.append({
                                        "id": len(ai_neighbor_queue),
                                        "row_idx": r_i + 1,
                                        "cn_preview": cn_text[:45],
                                        "chapter": chapter_lbl,
                                        "qa_cmt_tc": qa_cmt_tc,
                                        "kind": k_a,
                                        "pos_label": "后一句",
                                        "en_sent": eb_a["next_sent"],
                                        "f_sent": rb_a["next_sent"],
                                        "eb": eb_a,
                                        "rb": rb_a,
                                    })

                if suspect_snips:
                    _highlight_suspect_neighbor_in_qa_cell(qa_cmt_tc, suspect_snips)
                if combined_row_comments:
                    comment_msg = "\n".join(combined_row_comments)
                    add_comment_to_cell(qa_cmt_tc, comment_msg, qa_comments_root, qa_id_alloc)
                    issue_briefs = list(anoms) + [
                        f"【{'RV' if nf['kind'] == 'RV' else 'UP'}邻句告警】{nf['issue_type']}：{nf['reason']}"
                        for nf in nbr_findings
                    ]
                    step1b_anomalies.append({
                        "file": rf.name,
                        "chapter": chapter_lbl,
                        "row_idx": r_i + 1,
                        "cn_preview": cn_text[:45],
                        "issues": " | ".join(issue_briefs),
                    })

            sent_row_lib_match[r_i] = {
                "matched": bool(lib_file_p is not None and lib_row_idx >= 0),
                "lib_c1": lib_c1_text,
                "lib_c2": lib_c2_text,
                "lib_c3": lib_c3_text,
                "is_2col": is_2col_row,
            }

            # Queue Step 3 write-back update if matched in library
            if lib_file_p is not None and lib_row_idx >= 0:
                if is_mismatch and conflict_policy == "skip_paragraph":
                    continue
                upd_spec = {
                    "row_idx": lib_row_idx,
                    "is_2col": is_2col_row,
                    "sent_c1_base": true_old_c2 if is_2col_row else s_c1_rej_text,
                    "ret_c1_clean": r_c1_clean_text,
                    "c1_is_excerpt": c1_is_excerpt,
                    "sent_c2_base": true_old_c2,
                    "sent_c3_base": s_c3_aligned,
                    "ret_c2_clean": r_c2_clean,
                    "ret_c3_clean": r_c3_clean,
                    "c2_is_excerpt": c2_is_excerpt,
                    "c3_is_excerpt": c3_is_excerpt,
                    "had_conflict": is_mismatch,
                    "conflict_policy": conflict_policy,
                }
                lib_updates.setdefault(lib_file_p, []).append(upd_spec)
                if int(ctx.get("matched_r_idx", -1)) >= 0:
                    ret_row_target_map[(rf, int(ctx["matched_r_idx"]))] = {
                        "lib_file": lib_file_p,
                        "lib_row_idx": lib_row_idx,
                        "c1_is_excerpt": c1_is_excerpt,
                        "c2_is_excerpt": c2_is_excerpt,
                        "c3_is_excerpt": c3_is_excerpt,
                    }

        # Optional batch AI semantic verification of neighbor pairs before saving `qa_out`
        if api_key and ai_neighbor_queue:
            ai_nbr_res = _batch_verify_neighbor_pairs_with_ai(
                ai_neighbor_queue, api_key=api_key, model=model, api_mode=api_mode
            )
            for cand in ai_neighbor_queue:
                cid = cand["id"]
                if cid in ai_nbr_res and not ai_nbr_res[cid][0]:
                    ai_rsn = ai_nbr_res[cid][1] or "英外邻句语义不对应，疑似存在漏句、重句或错位"
                    kind_disp = "RV(青色)" if cand["kind"] == "RV" else "UP(黄色)"
                    issue_tp = f"AI核对改点{cand['pos_label']}语义不对应"
                    eb_a = cand["eb"]
                    rb_a = cand["rb"]
                    qa_tc_a = cand["qa_cmt_tc"]
                    _highlight_suspect_neighbor_in_qa_cell(qa_tc_a, [cand["f_sent"]])
                    add_comment_to_cell(
                        qa_tc_a,
                        f"【邻句一致性告警 - {kind_disp}】{issue_tp}：{ai_rsn}\n"
                        f"  • 英文{cand['pos_label']}：{cand['en_sent'][:120]}\n"
                        f"  • 外文{cand['pos_label']}：{cand['f_sent'][:120]}",
                        qa_comments_root,
                        qa_id_alloc,
                    )
                    neighbor_anomalies.append({
                        "file": rf.name,
                        "chapter": cand["chapter"],
                        "row_idx": cand["row_idx"],
                        "kind": kind_disp,
                        "issue_type": issue_tp,
                        "reason": ai_rsn,
                        "en_prev": eb_a["prev_sent"],
                        "en_next": eb_a["next_sent"],
                        "en_block": eb_a["text"],
                        "f_prev": rb_a["prev_sent"],
                        "f_next": rb_a["next_sent"],
                        "f_block": rb_a["text"],
                    })
                    step1b_anomalies.append({
                        "file": rf.name,
                        "chapter": cand["chapter"],
                        "row_idx": cand["row_idx"],
                        "cn_preview": cand["cn_preview"],
                        "issues": f"【{cand['kind']}邻句AI告警】{issue_tp}：{ai_rsn}",
                    })
                    if log_fn:
                        log_fn(
                            f"⚠️ [邻句AI核验告警] {rf.name}（{cand['chapter']} 第 {cand['row_idx']} 行）[{kind_disp}] "
                            f"{issue_tp}：{ai_rsn}"
                        )

        # Save Step 1B annotated diff doc
        safe_stem = docx_xml_utils.sanitize_filename_part(rf.stem, fallback="回稿", max_len=100)
        qa_out = docx_xml_utils.safe_join_output_file(out_d, f"步1B_英外改动痕迹验收稿_{safe_stem}_{eff_date}.docx")
        final_qa_cmts = qa_comments_root if len(qa_comments_root.findall(f"{W}comment")) > 0 else None
        ensure_xml_space_preserve_in_element(qa_root)
        ensure_xml_space_preserve_in_element(final_qa_cmts)
        docx_xml_utils.save_docx_xml(sf, qa_out, qa_root, s_ns, comments_root=final_qa_cmts)
        saved_reports.append(str(qa_out))

        # Save Step 1A mismatch diff doc ONLY if remaining mismatches exist (removing clean rows so only mismatched rows remain!)
        if mism_has_any:
            row_idx_map = {id(tr): idx_r for idx_r, tr in enumerate(mism_rows)}
            for tbl_m in list(mism_root.findall(".//w:tbl", NS)):
                for tr_m in list(tbl_m.findall("w:tr", NS)):
                    idx_m = row_idx_map.get(id(tr_m))
                    if idx_m is not None and idx_m not in mism_row_indices_kept:
                        tbl_m.remove(tr_m)
                if len(tbl_m.findall("w:tr", NS)) == 0:
                    m_body = mism_root.find("w:body", NS)
                    if m_body is not None and tbl_m in list(m_body):
                        m_body.remove(tbl_m)
            mism_out = docx_xml_utils.safe_join_output_file(out_d, f"步1A_发稿与总库不一致核对稿_{safe_stem}_{eff_date}.docx")
            ensure_xml_space_preserve_in_element(mism_root)
            docx_xml_utils.save_docx_xml(sf, mism_out, mism_root, s_ns)
            saved_reports.append(str(mism_out))

        # Generate Pre-Ingestion `改前按发稿提取稿` & `发稿与改前对比修订稿` (diff rendered directly on `发稿` preserving `发稿` highlights!)
        pre_ext_root = copy.deepcopy(s_root)
        pre_cmp_root = copy.deepcopy(s_root)
        pair_lang_pre = eff_lang_code or detect_effective_lang_code("", [sf.name, rf.name])
        for tr_pe in pre_ext_root.findall(".//w:tbl/w:tr", NS):
            tcs_pe = tr_pe.findall("w:tc", NS)
            for ci_pe, tc_pe in enumerate(tcs_pe):
                is_last_pe = (ci_pe == len(tcs_pe) - 1)
                clean_col23_highlights_and_artifacts(
                    tc_pe,
                    preserve_double_spaces=(is_thai_pair and is_last_pe),
                    lang_code=(pair_lang_pre if is_last_pe else ("EN" if ci_pe == 1 else "")),
                )
                tc_pr_pe = tc_pe.find("w:tcPr", NS)
                if tc_pr_pe is not None:
                    for shd_pe in list(tc_pr_pe.findall("w:shd", NS)):
                        fv_pe = (shd_pe.attrib.get(f"{W}fill") or "").strip().upper()
                        if fv_pe in STRIP_COL23_SHD_FILLS:
                            tc_pr_pe.remove(shd_pe)
                strip_comments_in_cell(tc_pe)
        for _tc_pc in pre_cmp_root.findall(".//w:tbl/w:tr/w:tc", NS):
            reject_all_revisions_in_cell(_tc_pc)
            strip_comments_in_cell(_tc_pc)

        pre_ext_rows = [tr for tr in pre_ext_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]
        pre_cmp_rows = [tr for tr in pre_cmp_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]
        pre_cmp_rev_ctr = [300]

        for r_i_pre, (row_title_pre, s_tr_pre) in enumerate(s_titled_rows):
            if r_i_pre >= len(pre_ext_rows) or r_i_pre >= len(pre_cmp_rows):
                break
            pe_tcs = pre_ext_rows[r_i_pre].findall("w:tc", NS)
            pc_tcs = pre_cmp_rows[r_i_pre].findall("w:tc", NS)
            s_tcs_pre = s_tr_pre.findall("w:tc", NS)
            row_2c_pre = len(s_tcs_pre) == 2

            s_c1_pre = copy.deepcopy(s_tcs_pre[0])
            reject_all_revisions_in_cell(s_c1_pre)
            cn_pre_txt = docx_xml_utils.get_cell_plain_text(s_c1_pre).strip()
            if not _norm_cn_key(cn_pre_txt):
                continue

            m_info_pre = sent_row_lib_match.get(r_i_pre)
            if m_info_pre is None:
                # Fallback library lookup for any row in `发稿` that was not paired in `pair_row_contexts`
                s_c2_pre = s_c1_pre if row_2c_pre else copy.deepcopy(s_tcs_pre[1])
                if not row_2c_pre:
                    reject_all_revisions_in_cell(s_c2_pre)
                inp_en_pre = "" if row_2c_pre else docx_xml_utils.get_cell_plain_text(s_c2_pre)
                mr_pre, _, _ = step1_extract_and_diff.search_library_row_5stage(
                    cur_title=row_title_pre,
                    tc1=s_c1_pre,
                    tc2=s_tcs_pre[1] if not row_2c_pre else s_c1_pre,
                    inp_cn=cn_pre_txt,
                    inp_en=inp_en_pre,
                    lib_index=lib_index,
                )
                if mr_pre is None and row_title_pre:
                    mr_pre, _, _ = step1_extract_and_diff.search_library_row_5stage(
                        cur_title="",
                        tc1=s_c1_pre,
                        tc2=s_tcs_pre[1] if not row_2c_pre else s_c1_pre,
                        inp_cn=cn_pre_txt,
                        inp_en=inp_en_pre,
                        lib_index=lib_index,
                    )
                m_info_pre = {"matched": False, "lib_c1": "", "lib_c2": "", "lib_c3": "", "is_2col": row_2c_pre}
                if mr_pre is not None:
                    lf_pre = lib_index.resolve_file_path(mr_pre["rel_path"]).resolve()
                    lri_pre = int(mr_pre["row_idx"])
                    ltrs_pre = _get_lib_rows(lf_pre)
                    if 0 <= lri_pre < len(ltrs_pre):
                        ltcs_pre = ltrs_pre[lri_pre].findall("w:tc", NS)
                        if len(ltcs_pre) >= 2:
                            lt1_p = copy.deepcopy(ltcs_pre[0])
                            accept_all_revisions_in_cell_safe(lt1_p)
                            lc1_p = docx_xml_utils.get_cell_plain_text(lt1_p)
                            if len(ltcs_pre) == 2 or row_2c_pre:
                                lt3_p = copy.deepcopy(ltcs_pre[1])
                                accept_all_revisions_in_cell_safe(lt3_p)
                                m_info_pre = {
                                    "matched": True,
                                    "lib_c1": lc1_p,
                                    "lib_c2": lc1_p,
                                    "lib_c3": docx_xml_utils.get_cell_plain_text(lt3_p),
                                    "is_2col": True,
                                }
                            else:
                                lt2_p = copy.deepcopy(ltcs_pre[1])
                                lt3_p = copy.deepcopy(ltcs_pre[2])
                                accept_all_revisions_in_cell_safe(lt2_p)
                                accept_all_revisions_in_cell_safe(lt3_p)
                                m_info_pre = {
                                    "matched": True,
                                    "lib_c1": lc1_p,
                                    "lib_c2": docx_xml_utils.get_cell_plain_text(lt2_p),
                                    "lib_c3": docx_xml_utils.get_cell_plain_text(lt3_p),
                                    "is_2col": False,
                                }

            if m_info_pre.get("matched"):
                lc1_v = str(m_info_pre.get("lib_c1") or "")
                lc2_v = str(m_info_pre.get("lib_c2") or "")
                lc3_v = str(m_info_pre.get("lib_c3") or "")
                surgical_update_cell_text(pe_tcs[0], lc1_v, char_granular=True)
                render_diff_on_rejected_sent_cell_preserving_rpr(
                    pc_tcs[0], lc1_v, author="改前对比", rev_id_counter=pre_cmp_rev_ctr
                )
                if row_2c_pre or len(pe_tcs) == 2:
                    surgical_update_cell_text(pe_tcs[1], lc3_v)
                    render_diff_on_rejected_sent_cell_preserving_rpr(
                        pc_tcs[1], lc3_v, author="改前对比", rev_id_counter=pre_cmp_rev_ctr
                    )
                else:
                    surgical_update_cell_text(pe_tcs[1], lc2_v)
                    surgical_update_cell_text(pe_tcs[2], lc3_v)
                    render_diff_on_rejected_sent_cell_preserving_rpr(
                        pc_tcs[1], lc2_v, author="改前对比", rev_id_counter=pre_cmp_rev_ctr
                    )
                    render_diff_on_rejected_sent_cell_preserving_rpr(
                        pc_tcs[2], lc3_v, author="改前对比", rev_id_counter=pre_cmp_rev_ctr
                    )
            else:
                unm_msg = "【未在改前总库匹配到该段落】"
                tgt_idx_pre = 1 if (row_2c_pre or len(pe_tcs) == 2) else 2
                surgical_update_cell_text(pe_tcs[tgt_idx_pre], unm_msg)
                render_diff_on_rejected_sent_cell_preserving_rpr(
                    pc_tcs[tgt_idx_pre], unm_msg, author="改前对比", rev_id_counter=pre_cmp_rev_ctr
                )

        safe_sf_stem = docx_xml_utils.sanitize_filename_part(sf.stem, fallback="发稿", max_len=100)
        if len(pairs) == 1:
            pre_ext_p = docx_xml_utils.safe_join_output_file(out_d, f"改前按发稿提取稿_{safe_sf_stem}_{eff_date}.docx")
            pre_cmp_p = docx_xml_utils.safe_join_output_file(out_d, f"发稿与改前对比修订稿_{safe_sf_stem}_{eff_date}.docx")
        else:
            pre_ext_p = docx_xml_utils.safe_join_output_file(out_d, f"_tmp_pre_ext_{p_idx}_{safe_sf_stem}.docx")
            pre_cmp_p = docx_xml_utils.safe_join_output_file(out_d, f"_tmp_pre_cmp_{p_idx}_{safe_sf_stem}.docx")
        save_docx_without_track_revisions_flag(sf, pre_ext_p, pre_ext_root, s_ns, lang_code=pair_lang_pre)
        ensure_xml_space_preserve_in_element(pre_cmp_root)
        docx_xml_utils.save_docx_xml(sf, pre_cmp_p, pre_cmp_root, s_ns)
        per_pair_pre_ext_docs.append((sf.stem, pre_ext_p))
        per_pair_pre_cmp_docs.append((sf.stem, pre_cmp_p))

    if per_pair_pre_ext_docs:
        if len(per_pair_pre_ext_docs) == 1:
            fin_pre_ext_p = per_pair_pre_ext_docs[0][1]
            fin_pre_cmp_p = per_pair_pre_cmp_docs[0][1]
        else:
            fin_pre_ext_p = docx_xml_utils.safe_join_output_file(
                out_d, f"改前按发稿提取稿_汇总_{len(per_pair_pre_ext_docs)}份_{eff_date}.docx"
            )
            fin_pre_cmp_p = docx_xml_utils.safe_join_output_file(
                out_d, f"发稿与改前对比修订稿_汇总_{len(per_pair_pre_cmp_docs)}份_{eff_date}.docx"
            )
            _merge_revision_docs(
                per_pair_pre_ext_docs, fin_pre_ext_p, disable_track_revisions=True, lang_code=eff_lang_code
            )
            _merge_revision_docs(per_pair_pre_cmp_docs, fin_pre_cmp_p, disable_track_revisions=False)
            for _, tp in per_pair_pre_ext_docs:
                tp.unlink(missing_ok=True)
            for _, tp in per_pair_pre_cmp_docs:
                tp.unlink(missing_ok=True)
        pre_extract_files.append(str(fin_pre_ext_p))
        sent_vs_before_rev_files.append(str(fin_pre_cmp_p))
        saved_reports.append(str(fin_pre_ext_p))
        saved_reports.append(str(fin_pre_cmp_p))
        if log_fn:
            log_fn(
                f"📑 已生成改前按发稿提取稿与发稿对比修订稿（对比在发稿上）：\n"
                f"   • 改前提取稿：{fin_pre_ext_p.name}\n"
                f"   • 发稿与改前对比修订稿：{fin_pre_cmp_p.name}"
            )

    # Finalize Proofread 5-Column Audit Ledger:
    #   - Matched items with clause/meaning warnings -> report all 5 columns for review
    #   - Unmatched items (`找不到完全和回稿一致的`) -> DO NOT replace, report all 5 columns!
    pr_unmatched_cnt = 0
    pr_warn_cnt = 0
    for item in pending_pr_items:
        r_obj = item["row"]
        warns = item["warnings"]
        if not item["matched"]:
            pr_unmatched_cnt += 1
            reason_txt = "未替换：回稿中未找到与改前列完全一致的内容"
            if warns:
                reason_txt += "；另发现：" + "；".join(warns)
            proofread_5col_rows.append(
                make_proofread_5col_row(item["source_pos"], reason_txt, r_obj, preserve_double_spaces=is_thai_lib)
            )
        elif warns:
            pr_warn_cnt += 1
            proofread_5col_rows.append(
                make_proofread_5col_row(
                    item["source_pos"], "已替换（请人工复核异常）：" + "；".join(warns), r_obj, preserve_double_spaces=is_thai_lib
                )
            )

    if clean_pr_sources and log_fn:
        log_fn(
            f"📊 通读定稿表核销汇总：成功精确替换 {proofread_applied_total} 条，"
            f"未找到完全一致/列不一致未替换 {len(proofread_5col_rows) - pr_warn_cnt} 条，改后异常提醒 {pr_warn_cnt} 条。"
        )

    # Write combined Step 1A/1B + Neighbor Consistency + Proofread 5-Column summary report
    rep_rows = []
    for m in step1a_mismatches:
        rep_rows.append(["Step 1A 发稿vs总库", m["chapter"], str(m["row_idx"]), m["cn_preview"], m["reason"]])
    for a in step1b_anomalies:
        rep_rows.append(["Step 1B 回稿验收", a["chapter"], str(a["row_idx"]), a["cn_preview"], a["issues"]])

    extra_secs = []
    if neighbor_anomalies:
        nbr_rows = []
        for na in neighbor_anomalies:
            en_digest = (
                f"【前句】{na['en_prev'][:110] or '（段首无前句）'}\n"
                f"【改点】{na['en_block'][:90]}\n"
                f"【后句】{na['en_next'][:110] or '（段尾无后句）'}"
            )
            f_digest = (
                f"【前句】{na['f_prev'][:110] or '（段首无前句）'}\n"
                f"【改点】{na['f_block'][:90]}\n"
                f"【后句】{na['f_next'][:110] or '（段尾无后句）'}"
            )
            nbr_rows.append([
                f"{na['file']}\n（篇目：{na['chapter']}）",
                f"第 {na['row_idx']} 行",
                na["kind"],
                f"【{na['issue_type']}】\n{na['reason']}",
                en_digest,
                f_digest,
            ])
        extra_secs.append((
            f"二、青色(RV)与黄色(UP)改点前后邻句英外一致性核查异常明细（共 {len(neighbor_anomalies)} 处）",
            NEIGHBOR_REPORT_HEADERS,
            nbr_rows,
            NEIGHBOR_REPORT_WIDTHS,
        ))

    if proofread_5col_rows:
        sec_num = "三" if neighbor_anomalies else "二"
        extra_secs.append((
            f"{sec_num}、通读定稿表核查与未替换/异常明细（共 {len(proofread_5col_rows)} 条，完整列出 5 列）",
            PROOFREAD_5COL_HEADERS,
            proofread_5col_rows,
            PROOFREAD_5COL_WIDTHS,
        ))

    summary_rep_path = docx_xml_utils.safe_join_output_file(out_d, f"步1_改点入库验收报告_{eff_date}.docx")
    _write_simple_report_docx(
        out_path=summary_rep_path,
        title=f"改点入库验收检查报告（{eff_date}）",
        summary_lines=[
            f"配对文档数：{len(pairs)} 组 | 定位涉及总库篇目：{len(lib_updates)} 篇",
            f"Step 1A 发稿与总库不一致段落（已拒绝发稿修订并接受青色正常差异）：{len(step1a_mismatches)} 处（策略：{'保留总库改动' if conflict_policy == 'keep_library' else '跳过不一致段落'}）",
            f"Step 1B 回稿结构/漏改/衔接总异常：{len(step1b_anomalies)} 处（其中 RV/UP 前后邻句英外一致性异常：{len(neighbor_anomalies)} 处，已在验收痕迹稿高亮并添加 Word 批注）",
            f"通读定稿表：共读取 {len(clean_pr_sources)} 个表格，成功精确替换 {proofread_applied_total} 条，需人工核查/未替换汇报 {len(proofread_5col_rows)} 条",
        ],
        headers=["检查阶段", "涉及篇目", "段落行", "中文预览", "检查结果 / 异常说明"],
        rows_data=rep_rows or [["全部通过", "-", "-", "-", "未发现总库冲突或回稿结构/邻句异常，可放心入库。"]],
        col_widths=[2100, 3300, 1100, 3270, 4800],
        extra_sections=extra_secs,
    )
    saved_reports.append(str(summary_rep_path))

    if log_fn:
        log_fn(
            f"📋 验收报告已生成：总库不一致 {len(step1a_mismatches)} 处，回稿异常 {len(step1b_anomalies)} 处"
            f"（含改点前后邻句异常 {len(neighbor_anomalies)} 处），通读表汇报项 {len(proofread_5col_rows)} 条。"
        )

    if check_only:
        if progress_fn:
            progress_fn(100.0, "仅验收检查完成（未执行入库回写）。")
        return {
            "saved_reports": saved_reports,
            "before_dir": "",
            "after_dir": "",
            "revision_files": [],
            "mismatches_count": len(step1a_mismatches),
            "anomalies_count": len(step1b_anomalies),
            "neighbor_anomalies_count": len(neighbor_anomalies),
            "neighbor_anomalies": neighbor_anomalies,
            "updated_chapters": 0,
            "updated_rows": 0,
            "proofread_applied": proofread_applied_total,
            "proofread_report_count": len(proofread_5col_rows),
            "pre_extract_files": pre_extract_files,
            "sent_vs_before_rev_files": sent_vs_before_rev_files,
        }

    # ------------------------------------------------------------------
    # Step 3: Zero-mutation extract to `改前/`, surgical write-back to `改后/`,
    #         and generate `修订稿/` (shown on `改后`)
    # ------------------------------------------------------------------
    before_dir = out_d / "改前"
    after_dir = out_d / "改后"
    rev_dir = out_d / "修订稿"
    before_dir.mkdir(parents=True, exist_ok=True)
    after_dir.mkdir(parents=True, exist_ok=True)
    rev_dir.mkdir(parents=True, exist_ok=True)

    updated_chapters = 0
    updated_rows_total = 0
    per_chapter_rev_docs: List[Tuple[str, Path]] = []
    touched_rows_by_after_name: Dict[str, set] = {}
    lib_files_sorted = sorted(lib_updates.keys(), key=lambda p: p.name.lower())
    global_rev_ctr = [2000]

    def _resolve_updated_cell_text(
        cur_cell_text: str,
        sent_base: str,
        ret_clean: str,
        is_excerpt: bool,
        had_conflict: bool,
        pol: str,
    ) -> str:
        if is_excerpt:
            # Substitute only the quoted excerpt inside `cur_cell_text` (preserving unquoted stanzas/paragraphs)
            s_trim = (sent_base or "").strip()
            r_trim = (ret_clean or "").strip()
            if s_trim and s_trim in cur_cell_text:
                return cur_cell_text.replace(s_trim, r_trim, 1)
            loc = docx_xml_utils.find_fuzzy_substring_span(cur_cell_text, s_trim) if s_trim else None
            if loc is not None:
                return cur_cell_text[: loc[0]] + r_trim + cur_cell_text[loc[1] :]
        if had_conflict and pol == "keep_library":
            return merge_keep_library_text(sent_base, cur_cell_text, ret_clean)
        return ret_clean

    for c_idx, lib_file in enumerate(lib_files_sorted):
        if progress_fn:
            progress_fn(
                55.0 + (c_idx / max(1, len(lib_files_sorted))) * 38.0,
                f"正在回写篇目 [{c_idx + 1}/{len(lib_files_sorted)}]：{lib_file.name}",
            )
        # 1. Losslessly slimmed copy to `改前/` (NEVER touch `lib_file`!)
        before_copy = docx_xml_utils.safe_join_output_file(before_dir, lib_file.name)
        docx_xml_utils.slim_docx_file(lib_file, before_copy)

        # 2. Load from `before_copy` to produce `改后/` (prefixed with `改后_`!)
        after_copy = docx_xml_utils.safe_join_output_file(after_dir, _make_after_prefixed_filename(lib_file.name))
        root_after, _, ns_after = docx_xml_utils.load_docx_xml(before_copy)
        unwrap_sdt_in_element(root_after)
        cmts_after = docx_xml_utils.load_docx_comments_xml(before_copy)
        trs_after = root_after.findall(".//w:tbl/w:tr", NS)

        # Also prepare a revision copy where track changes are shown on `改后`
        root_rev = copy.deepcopy(root_after)
        trs_rev = root_rev.findall(".//w:tbl/w:tr", NS)
        orig_row_texts: Dict[int, Tuple[str, str, str, bool]] = {}
        touched_row_indices: List[int] = []
        chapter_changed = False

        def _resolve_updated_col1_cn_text(
            cur_c1_text: str,
            sent_c1_base: str,
            ret_c1_clean: str,
            is_c1_exc: bool,
        ) -> str:
            r1_s = (ret_c1_clean or "").strip()
            s1_s = (sent_c1_base or "").strip()
            if not r1_s:
                return cur_c1_text
            if is_c1_exc:
                # Partial-paragraph excerpt (e.g. single hymn stanza): never overwrite unquoted stanzas!
                if _norm_cn_key(s1_s) == _norm_cn_key(r1_s):
                    if r1_s in cur_c1_text or docx_xml_utils.find_fuzzy_substring_span(cur_c1_text, r1_s) is not None:
                        return cur_c1_text
                if s1_s and s1_s in cur_c1_text:
                    return cur_c1_text.replace(s1_s, r1_s, 1)
                loc1 = docx_xml_utils.find_fuzzy_substring_span(cur_c1_text, s1_s) if s1_s else None
                if loc1 is not None:
                    return cur_c1_text[: loc1[0]] + r1_s + cur_c1_text[loc1[1] :]
                return cur_c1_text
            # Full-paragraph Col 1 update: avoid introducing artificial blank lines if wording is 100% identical
            if _norm_compare_flat_ws(ret_c1_clean) == _norm_compare_flat_ws(cur_c1_text) and "\n" not in cur_c1_text.strip() and "\n" in ret_c1_clean.strip():
                return cur_c1_text
            return ret_c1_clean

        for upd in lib_updates[lib_file]:
            r_idx = int(upd["row_idx"])
            if not (0 <= r_idx < len(trs_after)):
                continue
            tcs_a = trs_after[r_idx].findall("w:tc", NS)
            tcs_r = trs_rev[r_idx].findall("w:tc", NS)
            is_2c = bool(upd.get("is_2col")) or len(tcs_a) == 2
            if len(tcs_a) < (2 if is_2c else 3):
                continue

            if r_idx not in orig_row_texts:
                c1_init = copy.deepcopy(tcs_a[0])
                accept_all_revisions_in_cell_safe(c1_init)
                if is_2c:
                    c3_init = copy.deepcopy(tcs_a[1])
                    accept_all_revisions_in_cell_safe(c3_init)
                    orig_row_texts[r_idx] = (
                        docx_xml_utils.get_cell_plain_text(c1_init),
                        "",
                        docx_xml_utils.get_cell_plain_text(c3_init),
                        True,
                    )
                else:
                    c2_init = copy.deepcopy(tcs_a[1])
                    c3_init = copy.deepcopy(tcs_a[2])
                    accept_all_revisions_in_cell_safe(c2_init)
                    accept_all_revisions_in_cell_safe(c3_init)
                    orig_row_texts[r_idx] = (
                        docx_xml_utils.get_cell_plain_text(c1_init),
                        docx_xml_utils.get_cell_plain_text(c2_init),
                        docx_xml_utils.get_cell_plain_text(c3_init),
                        False,
                    )

            cur_c1 = docx_xml_utils.get_cell_plain_text(tcs_a[0])
            new_c1 = _resolve_updated_col1_cn_text(
                cur_c1,
                str(upd.get("sent_c1_base") or ""),
                str(upd.get("ret_c1_clean") or ""),
                bool(upd.get("c1_is_excerpt")),
            )
            # Overwrite ONLY Col 1 text value while strictly preserving all existing Col 1 colors/highlights/shadings!
            ch1 = surgical_update_cell_text(tcs_a[0], new_c1, char_granular=True)

            if is_2c:
                cur_c3 = docx_xml_utils.get_cell_plain_text(tcs_a[1])
                new_c3 = _resolve_updated_cell_text(
                    cur_c3,
                    upd["sent_c3_base"],
                    upd["ret_c3_clean"],
                    bool(upd.get("c3_is_excerpt")),
                    bool(upd.get("had_conflict")),
                    str(upd.get("conflict_policy") or "keep_library"),
                )
                ch2 = False
                ch3 = surgical_update_cell_text(tcs_a[1], new_c3)
            else:
                cur_c2 = docx_xml_utils.get_cell_plain_text(tcs_a[1])
                cur_c3 = docx_xml_utils.get_cell_plain_text(tcs_a[2])
                new_c2 = _resolve_updated_cell_text(
                    cur_c2,
                    upd["sent_c2_base"],
                    upd["ret_c2_clean"],
                    bool(upd.get("c2_is_excerpt")),
                    bool(upd.get("had_conflict")),
                    str(upd.get("conflict_policy") or "keep_library"),
                )
                new_c3 = _resolve_updated_cell_text(
                    cur_c3,
                    upd["sent_c3_base"],
                    upd["ret_c3_clean"],
                    bool(upd.get("c3_is_excerpt")),
                    bool(upd.get("had_conflict")),
                    str(upd.get("conflict_policy") or "keep_library"),
                )
                ch2 = surgical_update_cell_text(tcs_a[1], new_c2)
                ch3 = surgical_update_cell_text(tcs_a[2], new_c3)

            if ch1 or ch2 or ch3:
                chapter_changed = True
                if r_idx not in touched_row_indices:
                    touched_row_indices.append(r_idx)
                    updated_rows_total += 1

        for r_idx in touched_row_indices:
            tcs_a = trs_after[r_idx].findall("w:tc", NS)
            tcs_r = trs_rev[r_idx].findall("w:tc", NS)
            orig_c1, orig_c2, orig_c3, row_is_2c = orig_row_texts[r_idx]
            fin_c1 = docx_xml_utils.get_cell_plain_text(tcs_a[0])
            if orig_c1 != fin_c1:
                render_diff_track_changes_into_cell(tcs_r[0], orig_c1, fin_c1, author="改点入库", rev_id_counter=global_rev_ctr)
            if row_is_2c:
                fin_c3 = docx_xml_utils.get_cell_plain_text(tcs_a[1])
                if orig_c3 != fin_c3:
                    render_diff_track_changes_into_cell(tcs_r[1], orig_c3, fin_c3, author="改点入库", rev_id_counter=global_rev_ctr)
            else:
                fin_c2 = docx_xml_utils.get_cell_plain_text(tcs_a[1])
                fin_c3 = docx_xml_utils.get_cell_plain_text(tcs_a[2])
                if orig_c2 != fin_c2:
                    render_diff_track_changes_into_cell(tcs_r[1], orig_c2, fin_c2, author="改点入库", rev_id_counter=global_rev_ctr)
                if orig_c3 != fin_c3:
                    render_diff_track_changes_into_cell(tcs_r[2], orig_c3, fin_c3, author="改点入库", rev_id_counter=global_rev_ctr)

        save_docx_without_track_revisions_flag(
            before_copy, after_copy, root_after, ns_after, comments_root=cmts_after, lang_code=eff_lang_code
        )
        if chapter_changed:
            touched_rows_by_after_name[after_copy.name] = set(touched_row_indices)
            updated_chapters += 1
            rev_single_p = docx_xml_utils.safe_join_output_file(rev_dir, f"修订对比_{lib_file.name}")
            ensure_xml_space_preserve_in_element(root_rev)
            ensure_xml_space_preserve_in_element(cmts_after)
            docx_xml_utils.save_docx_xml(before_copy, rev_single_p, root_rev, ns_after, comments_root=cmts_after)
            per_chapter_rev_docs.append((lib_file.stem, rev_single_p))

    # Aggregate revision docs according to `revision_merge_mode`
    revision_files: List[str] = []
    if per_chapter_rev_docs:
        mode = (revision_merge_mode or "single").strip().lower()
        if mode == "single":
            merged_p = docx_xml_utils.safe_join_output_file(rev_dir, f"改前后修订对比汇总_{len(per_chapter_rev_docs)}篇_{eff_date}.docx")
            _merge_revision_docs(per_chapter_rev_docs, merged_p)
            revision_files.append(str(merged_p))
            for _, sp in per_chapter_rev_docs:
                sp.unlink(missing_ok=True)
        elif mode == "batch":
            bsz = max(1, int(revision_batch_size or 10))
            for b_start in range(0, len(per_chapter_rev_docs), bsz):
                chunk = per_chapter_rev_docs[b_start : b_start + bsz]
                b_num = (b_start // bsz) + 1
                bp = docx_xml_utils.safe_join_output_file(
                    rev_dir,
                    f"改前后修订对比汇总_第{b_num}批({len(chunk)}篇)_{eff_date}.docx",
                )
                _merge_revision_docs(chunk, bp)
                revision_files.append(str(bp))
            for _, sp in per_chapter_rev_docs:
                sp.unlink(missing_ok=True)
        else:
            revision_files.extend(str(sp) for _, sp in per_chapter_rev_docs)

    # ------------------------------------------------------------------
    # Step 4: Post-Ingestion Closed-Loop Verification (`入库后闭环自检`)
    #   - Branch A (Pure revision return, no proofread links):
    #       Re-extract every row of `回稿` live from the generated `改后/` docs -> save `提取后_{回稿}.docx`,
    #       diff `回稿` vs `提取后` -> save `自检对比修订稿_{回稿}_{日期}.docx`!
    #   - Branch B (With proofread links/sheets):
    #       Search EVERY edited row's `改后列(定稿列)` in `改后/` Col 3 AND its `英文列` in `改后/` Col 2,
    #       reporting any row whose target edit or English sentence cannot be found in `改后/`!
    # ------------------------------------------------------------------
    selfcheck_dir = out_d / "入库后自检"
    post_extract_files: List[str] = []
    post_extract_rev_files: List[str] = []
    post_extract_diff_rows = 0
    post_pr_missing_target_cnt = 0
    post_pr_missing_en_cnt = 0

    # Load all saved `改后/` docs live from disk once for closed-loop verification
    after_live_rows_by_name: Dict[str, List[Tuple[str, str, str, bool]]] = {}
    after_all_rows_flat: List[Tuple[str, int, str, str, str, str, bool]] = []
    for af_p in sorted(after_dir.glob("*.docx"), key=lambda x: x.name.lower()):
        if af_p.name.startswith("~$"):
            continue
        af_root, _, _ = docx_xml_utils.load_docx_xml(af_p)
        unwrap_sdt_in_element(af_root)
        af_trs = af_root.findall(".//w:tbl/w:tr", NS)
        row_tuples: List[Tuple[str, str, str, bool]] = []
        for af_ri, af_tr in enumerate(af_trs):
            af_tcs = af_tr.findall("w:tc", NS)
            if len(af_tcs) < 2:
                row_tuples.append(("", "", "", False))
                continue
            af_is_2c = len(af_tcs) == 2
            c1_v = docx_xml_utils.get_cell_plain_text(af_tcs[0])
            if af_is_2c:
                c2_v = ""
                c3_v = docx_xml_utils.get_cell_plain_text(af_tcs[1]).replace("\u00A0", " ")
            else:
                c2_v = docx_xml_utils.get_cell_plain_text(af_tcs[1])
                c3_v = docx_xml_utils.get_cell_plain_text(af_tcs[2]).replace("\u00A0", " ")
            row_tuples.append((c1_v, c2_v, c3_v, af_is_2c))
            cn_k_af = _norm_cn_key(c1_v)
            if cn_k_af:
                after_all_rows_flat.append((af_p.name, af_ri, cn_k_af, c1_v, c2_v, c3_v, af_is_2c))
        after_live_rows_by_name[af_p.name] = row_tuples

    if not clean_pr_sources:
        selfcheck_dir.mkdir(parents=True, exist_ok=True)
        sc_rev_ctr = [5000]
        total_checked_ret_rows = 0
        staged_ext_docs: List[Tuple[str, Path]] = []
        staged_rev_docs: List[Tuple[str, Path]] = []
        for sc_idx, (sf, rf) in enumerate(pairs):
            is_thai_p = is_thai_lib or is_thai_target(eff_lang_code, sf.name, rf.name)
            ext_root, _, ext_ns = docx_xml_utils.load_docx_xml(rf)
            unwrap_sdt_in_element(ext_root)
            pair_lang_sc = eff_lang_code or detect_effective_lang_code("", [sf.name, rf.name])
            for tr_clean_e in ext_root.findall(".//w:tbl/w:tr", NS):
                tcs_clean_e = tr_clean_e.findall("w:tc", NS)
                for ci_e, tc_clean_e in enumerate(tcs_clean_e):
                    if ci_e == 0:
                        accept_all_revisions_in_cell_safe(tc_clean_e)
                    elif len(tcs_clean_e) >= 3 and ci_e == 1:
                        clean_col23_highlights_and_artifacts(tc_clean_e, preserve_double_spaces=False, lang_code="EN")
                    else:
                        clean_col23_highlights_and_artifacts(
                            tc_clean_e, preserve_double_spaces=is_thai_p, lang_code=pair_lang_sc
                        )
                    strip_comments_in_cell(tc_clean_e)
            rev_chk_root = copy.deepcopy(ext_root)

            ext_trs = [tr for tr in ext_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]
            rev_chk_trs = [tr for tr in rev_chk_root.findall(".//w:tbl/w:tr", NS) if len(tr.findall("w:tc", NS)) >= 2]
            pair_diff_cnt = 0

            for r_idx_el, (e_tr, rc_tr) in enumerate(zip(ext_trs, rev_chk_trs)):
                e_tcs = e_tr.findall("w:tc", NS)
                rc_tcs = rc_tr.findall("w:tc", NS)
                row_is_2c = len(e_tcs) == 2
                ret_c1_v = docx_xml_utils.get_cell_plain_text(e_tcs[0])
                ret_cn_k = _norm_cn_key(ret_c1_v)
                if not ret_cn_k:
                    continue
                total_checked_ret_rows += 1
                ret_c2_v = "" if row_is_2c else docx_xml_utils.get_cell_plain_text(e_tcs[1])
                ret_c3_v = docx_xml_utils.get_cell_plain_text(e_tcs[1 if row_is_2c else 2]).replace("\u00A0", " ")

                # Locate matching row live inside `改后/` (`after_dir`)
                mapped_info = ret_row_target_map.get((rf, r_idx_el))
                matched_after = None
                c1_exc = bool(mapped_info.get("c1_is_excerpt")) if mapped_info else False
                c2_exc = bool(mapped_info.get("c2_is_excerpt")) if mapped_info else False
                c3_exc = bool(mapped_info.get("c3_is_excerpt")) if mapped_info else False

                if mapped_info is not None:
                    af_nm = _make_after_prefixed_filename(mapped_info["lib_file"].name)
                    af_ri = int(mapped_info["lib_row_idx"])
                    cand_rows = after_live_rows_by_name.get(af_nm) or []
                    if 0 <= af_ri < len(cand_rows):
                        cand_c1, cand_c2, cand_c3, cand_2c = cand_rows[af_ri]
                        cand_k = _norm_cn_key(cand_c1)
                        if cand_k and (
                            ret_cn_k == cand_k
                            or ret_cn_k in cand_k
                            or cand_k in ret_cn_k
                            or difflib.SequenceMatcher(None, ret_cn_k, cand_k, autojunk=False).ratio() >= 0.72
                        ):
                            matched_after = (cand_c1, cand_c2, cand_c3, cand_2c)

                if matched_after is None:
                    # Live search across all `改后/` rows by Chinese + English overlap
                    best_sc = 0.0
                    for _, _, cand_k, cand_c1, cand_c2, cand_c3, cand_2c in after_all_rows_flat:
                        if ret_cn_k == cand_k:
                            matched_after = (cand_c1, cand_c2, cand_c3, cand_2c)
                            break
                        if len(ret_cn_k) >= 8 and (ret_cn_k in cand_k or cand_k in ret_cn_k):
                            sc = 0.92
                        else:
                            if abs(len(cand_k) - len(ret_cn_k)) > max(40, int(len(ret_cn_k) * 0.6)):
                                continue
                            sc = difflib.SequenceMatcher(None, ret_cn_k, cand_k, autojunk=False).ratio()
                        if sc > best_sc and sc >= 0.75:
                            best_sc = sc
                            matched_after = (cand_c1, cand_c2, cand_c3, cand_2c)

                if matched_after is None:
                    pair_diff_cnt += 1
                    post_extract_diff_rows += 1
                    tgt_rc = rc_tcs[1 if row_is_2c else 2]
                    render_diff_track_changes_into_cell(
                        tgt_rc, ret_c3_v, "【入库后自检：未在改后篇目中匹配到该段】", author="入库自检", rev_id_counter=sc_rev_ctr
                    )
                    continue

                af_c1, af_c2, af_c3, _ = matched_after
                # Write re-extracted `改后` text into `提取后_{rf.name}`
                surgical_update_cell_text(e_tcs[0], af_c1, char_granular=True)
                if row_is_2c:
                    surgical_update_cell_text(e_tcs[1], af_c3)
                else:
                    surgical_update_cell_text(e_tcs[1], af_c2)
                    surgical_update_cell_text(e_tcs[2], af_c3)

                # Compare `回稿` vs `改后提取稿` (handling partial-paragraph excerpts cleanly)
                def _cmp_col(ret_v: str, af_v: str, is_exc: bool, keep_dbl: bool = False) -> Tuple[bool, str]:
                    rv_n = _norm_compare_text(ret_v, preserve_double_spaces=keep_dbl)
                    av_n = _norm_compare_text(af_v, preserve_double_spaces=keep_dbl)
                    if rv_n == av_n:
                        return True, af_v
                    if is_exc and rv_n and rv_n in av_n:
                        return True, ret_v
                    if not keep_dbl and _norm_compare_flat_ws(ret_v) == _norm_compare_flat_ws(af_v):
                        return True, af_v
                    return False, af_v

                ok1, cmp1 = _cmp_col(ret_c1_v, af_c1, c1_exc, keep_dbl=False)
                if row_is_2c:
                    ok2, cmp2 = True, ""
                    ok3, cmp3 = _cmp_col(ret_c3_v, af_c3, c3_exc, keep_dbl=is_thai_p)
                else:
                    ok2, cmp2 = _cmp_col(ret_c2_v, af_c2, c2_exc, keep_dbl=False)
                    ok3, cmp3 = _cmp_col(ret_c3_v, af_c3, c3_exc, keep_dbl=is_thai_p)

                surgical_update_cell_text(rc_tcs[0], cmp1, char_granular=True)
                if row_is_2c:
                    surgical_update_cell_text(rc_tcs[1], cmp3)
                else:
                    surgical_update_cell_text(rc_tcs[1], cmp2)
                    surgical_update_cell_text(rc_tcs[2], cmp3)

                if not (ok1 and ok2 and ok3):
                    pair_diff_cnt += 1
                    post_extract_diff_rows += 1
                    if not ok1:
                        render_diff_track_changes_into_cell(rc_tcs[0], ret_c1_v, cmp1, author="入库自检", rev_id_counter=sc_rev_ctr)
                    if row_is_2c:
                        if not ok3:
                            render_diff_track_changes_into_cell(rc_tcs[1], ret_c3_v, cmp3, author="入库自检", rev_id_counter=sc_rev_ctr)
                    else:
                        if not ok2:
                            render_diff_track_changes_into_cell(rc_tcs[1], ret_c2_v, cmp2, author="入库自检", rev_id_counter=sc_rev_ctr)
                        if not ok3:
                            render_diff_track_changes_into_cell(rc_tcs[2], ret_c3_v, cmp3, author="入库自检", rev_id_counter=sc_rev_ctr)

            safe_rf_stem = docx_xml_utils.sanitize_filename_part(rf.stem, fallback="回稿", max_len=100)
            tmp_ext_p = docx_xml_utils.safe_join_output_file(selfcheck_dir, f"_tmp_ext_{sc_idx}_{safe_rf_stem}.docx")
            save_docx_without_track_revisions_flag(rf, tmp_ext_p, ext_root, ext_ns, lang_code=pair_lang_sc)
            staged_ext_docs.append((rf.stem, tmp_ext_p))

            tmp_rev_p = docx_xml_utils.safe_join_output_file(selfcheck_dir, f"_tmp_rev_{sc_idx}_{safe_rf_stem}.docx")
            ensure_xml_space_preserve_in_element(rev_chk_root)
            docx_xml_utils.save_docx_xml(rf, tmp_rev_p, rev_chk_root, ext_ns)
            staged_rev_docs.append((rf.stem, tmp_rev_p))

            if log_fn:
                if pair_diff_cnt == 0:
                    log_fn(
                        f"  ✅ [入库后反向提取自检] 《{rf.name}》从「改后/」提取核对完毕：全部段落与回稿 100% 一致（0 差异）！"
                    )
                else:
                    log_fn(
                        f"  ⚠️ [入库后反向提取自检] 《{rf.name}》从「改后/」提取对比发现 {pair_diff_cnt} 段存在差异（请打开自检对比修订稿_汇总核查）！"
                    )

        if staged_ext_docs:
            merged_ext_p = docx_xml_utils.safe_join_output_file(selfcheck_dir, f"提取后_汇总_{eff_date}.docx")
            merged_rev_p = docx_xml_utils.safe_join_output_file(selfcheck_dir, f"自检对比修订稿_汇总_{eff_date}.docx")
            if len(staged_ext_docs) == 1:
                staged_ext_docs[0][1].replace(merged_ext_p)
                staged_rev_docs[0][1].replace(merged_rev_p)
            else:
                _merge_revision_docs(
                    staged_ext_docs, merged_ext_p, disable_track_revisions=True, lang_code=eff_lang_code
                )
                _merge_revision_docs(staged_rev_docs, merged_rev_p, disable_track_revisions=False)
                for _, tp in staged_ext_docs:
                    tp.unlink(missing_ok=True)
                for _, tp in staged_rev_docs:
                    tp.unlink(missing_ok=True)
            post_extract_files.append(str(merged_ext_p))
            post_extract_rev_files.append(str(merged_rev_p))
            if log_fn:
                log_fn(
                    f"  📦 [入库后自检汇总] 已在「入库后自检/」生成 2 份汇总核对稿：\n"
                    f"     • 提取稿汇总：{merged_ext_p.name}\n"
                    f"     • 自检对比修订稿汇总：{merged_rev_p.name}"
                )
    else:
        # Branch B: Proofread sheet bi-directional search across `改后/` (`改后列 -> Col 3` AND `英文列 -> Col 2`)
        def _norm_pr_search(s: str, keep_dbl: bool = False) -> str:
            raw = (s or "").replace("\u00A0", " ")
            if keep_dbl:
                return re.sub(r"[ \t]*[\r\n]+[ \t]*", " ", raw).strip(" \t\r\n")
            return re.sub(r"\s+", " ", raw).strip()

        def _strip_pron_tags(s: str) -> str:
            return re.sub(r"\s+", " ", re.sub(r"\(\s*(?:s|pl)\s*\)", "", s or "", flags=re.IGNORECASE)).strip()

        after_c3_blobs: List[str] = []
        after_c2_blobs: List[str] = []
        after_c2_nopro_blobs: List[str] = []
        for af_nm, r_tups in after_live_rows_by_name.items():
            is_th_af = is_thai_lib or is_thai_target(eff_lang_code, af_nm)
            c3_joined = "\n".join(_norm_pr_search(c3, keep_dbl=is_th_af) for _, _, c3, _ in r_tups if c3.strip())
            c2_joined = "\n".join(_norm_pr_search(c2, keep_dbl=False) for _, c2, _, _ in r_tups if c2.strip())
            if c3_joined:
                after_c3_blobs.append(c3_joined)
            if c2_joined:
                after_c2_blobs.append(c2_joined)
                after_c2_nopro_blobs.append(_strip_pron_tags(c2_joined))

        missing_tgt_rows_5col: List[List[str]] = []
        missing_en_rows_5col: List[List[str]] = []
        checked_edited_rows = 0

        for src_lbl, parsed_sh in all_parsed_pr_sheets:
            sh_nm = getattr(parsed_sh, "sheet_name", "") or Path(src_lbl).stem
            sh_rows = getattr(parsed_sh, "rows", []) or []
            is_th_sh = is_thai_lib or any(
                has_thai_chars(r.target) or has_thai_chars(r.final) or has_thai_chars(r.changes)
                for r in sh_rows[:40]
            )
            for pr in sh_rows:
                old_t = clean_cell_spaces(pr.target, preserve_double_spaces=is_th_sh)
                new_t = pick_proofread_new_text(pr, preserve_double_spaces=is_th_sh)
                if not new_t or new_t == old_t:
                    continue
                checked_edited_rows += 1
                pos_lbl = f"{sh_nm} 第{pr.row_number}行"

                # 1. Search `new_t` (`通读定稿改后列`) across `改后/` Col 3
                q_tgt = _norm_pr_search(new_t, keep_dbl=is_th_sh)
                found_tgt = bool(q_tgt) and any(q_tgt in b3 for b3 in after_c3_blobs)
                if not found_tgt:
                    post_pr_missing_target_cnt += 1
                    missing_tgt_rows_5col.append(
                        make_proofread_5col_row(
                            pos_lbl,
                            "改后篇目第 3 列未找到该通读改后内容（请核查是否未替换或跨行）",
                            pr,
                            preserve_double_spaces=is_th_sh,
                        )
                    )

                # 2. Search `pr.en` (`改动行对应的英文列`) across `改后/` Col 2
                q_en = _norm_pr_search(pr.en, keep_dbl=False)
                if q_en:
                    found_en_exact = any(q_en in b2 for b2 in after_c2_blobs)
                    if not found_en_exact:
                        post_pr_missing_en_cnt += 1
                        q_en_np = _strip_pron_tags(q_en)
                        only_pron_diff = bool(q_en_np) and any(q_en_np in b2np for b2np in after_c2_nopro_blobs)
                        en_rsn = (
                            "改后篇目第 2 列未找到完全一致英文句（注：去掉 you(s)/you(pl) 后可匹配）"
                            if only_pron_diff
                            else "改后篇目第 2 列未找到完全一致的英文句子（请核对通读表英文版本与三语稿是否一致）"
                        )
                        missing_en_rows_5col.append(
                            make_proofread_5col_row(pos_lbl, en_rsn, pr, preserve_double_spaces=is_th_sh)
                        )

        pr_sc_sections = []
        if missing_tgt_rows_5col:
            pr_sc_sections.append((
                f"一、改后篇目第 3 列未找到的通读改后行（共 {len(missing_tgt_rows_5col)} 条）",
                PROOFREAD_5COL_HEADERS,
                missing_tgt_rows_5col,
                PROOFREAD_5COL_WIDTHS,
            ))
        if missing_en_rows_5col:
            sec_pfx_en = "二" if missing_tgt_rows_5col else "一"
            pr_sc_sections.append((
                f"{sec_pfx_en}、改动行对应英文列在改后篇目第 2 列未找到完全一致句子的明细（共 {len(missing_en_rows_5col)} 条）",
                PROOFREAD_5COL_HEADERS,
                missing_en_rows_5col,
                PROOFREAD_5COL_WIDTHS,
            ))

        pr_sc_rep_path = docx_xml_utils.safe_join_output_file(
            out_d, f"步4_通读定稿入库后搜索自检报告_{eff_date}.docx"
        )
        pr_sc_overview_rows = []
        if not missing_tgt_rows_5col and not missing_en_rows_5col:
            pr_sc_overview_rows.append([
                "全部通过",
                f"共核验 {checked_edited_rows} 条改动行",
                "正常",
                "通读定稿表所有有改动的行（外文改后列 + 对应英文列）在「改后/」篇目中均 100% 搜索命中！",
            ])
        else:
            if missing_tgt_rows_5col:
                pr_sc_overview_rows.append([
                    "外文改后列搜索",
                    f"未找到 {len(missing_tgt_rows_5col)} / {checked_edited_rows} 条",
                    "需核查",
                    "部分通读改动行的改后译文未在「改后/」篇目第 3 列找到，详见下方 5 列明细表。",
                ])
            if missing_en_rows_5col:
                pr_sc_overview_rows.append([
                    "改动行对应英文列搜索",
                    f"未找到 {len(missing_en_rows_5col)} / {checked_edited_rows} 条",
                    "需核查",
                    "部分通读改动行对应的英文句未在「改后/」篇目第 2 列找到完全一致句子，详见下方 5 列明细表。",
                ])

        _write_simple_report_docx(
            out_path=pr_sc_rep_path,
            title=f"改点入库 · 通读定稿双向搜索自检报告（{eff_date}）",
            summary_lines=[
                f"核验通读表格数：{len(all_parsed_pr_sheets)} 个 | 核验有改动总行数：{checked_edited_rows} 条",
                f"1. 外文改后列在「改后/」篇目第 3 列未找到：{post_pr_missing_target_cnt} 条",
                f"2. 改动行对应英文列在「改后/」篇目第 2 列未找到完全一致句子：{post_pr_missing_en_cnt} 条",
            ],
            headers=["自检项目", "统计结果", "状态", "说明"],
            rows_data=pr_sc_overview_rows,
            col_widths=[3000, 2600, 1800, 7170],
            extra_sections=pr_sc_sections,
        )
        saved_reports.append(str(pr_sc_rep_path))
        if log_fn:
            if post_pr_missing_target_cnt == 0 and post_pr_missing_en_cnt == 0:
                log_fn(
                    f"  ✅ [入库后通读双向搜索自检] 全部 {checked_edited_rows} 条改动行的外文改后列与对应英文列在「改后/」篇目中均 100% 找到！（报告：{pr_sc_rep_path.name}）"
                )
            else:
                log_fn(
                    f"  ⚠️ [入库后通读双向搜索自检] 共核验 {checked_edited_rows} 条改动行：外文改后列未找到 {post_pr_missing_target_cnt} 条，"
                    f"对应英文列未找到 {post_pr_missing_en_cnt} 条（详见：{pr_sc_rep_path.name}）"
                )

    # ------------------------------------------------------------------
    # Step 5: Post-Ingestion Per-Language Regex Punctuation Inspection (`改后/` 更新行标点检查)
    # ------------------------------------------------------------------
    punct_report_path = ""
    punct_issues_cnt = 0
    if enable_punct_regex_check and touched_rows_by_after_name:
        updated_after_docs = [
            after_dir / fn for fn in sorted(touched_rows_by_after_name.keys()) if (after_dir / fn).is_file()
        ]
        if updated_after_docs:
            det_lang, p_issues, p_segs = inspect_docx_files_punct(
                updated_after_docs,
                lang_code=eff_lang_code,
                only_row_indices_by_file=touched_rows_by_after_name,
            )
            punct_issues_cnt = len(p_issues)
            p_rep = docx_xml_utils.safe_join_output_file(
                out_d, f"步5_多语种标点正则检查报告_{det_lang}_{eff_date}.docx"
            )
            write_punct_inspection_docx_report(
                out_path=p_rep,
                lang_code=det_lang,
                issues=p_issues,
                scanned_files_count=len(updated_after_docs),
                scanned_segments_count=p_segs,
                scope_note="改点入库本次更新段落",
            )
            punct_report_path = str(p_rep)
            saved_reports.append(punct_report_path)
            if log_fn:
                if punct_issues_cnt == 0:
                    log_fn(f"  ✅ [多语种标点正则自检 ({det_lang})] 本次更新的 {p_segs} 段全部通过标点与正则检查！")
                else:
                    log_fn(
                        f"  ⚠️ [多语种标点正则自检 ({det_lang})] 在本次更新的 {p_segs} 段中检出 {punct_issues_cnt} 处标点/引号/空格提醒（报告：{p_rep.name}）"
                    )

    if progress_fn:
        progress_fn(100.0, f"改点入库完成：已更新 {updated_chapters} 篇（{updated_rows_total} 段），原总库零改动！")
    if log_fn:
        log_fn(f"\n✅ 改点入库完成！已提取 {len(lib_files_sorted)} 篇至「改前/」，回写 {updated_chapters} 篇至「改后/」，生成修订稿 {len(revision_files)} 份。")

    return {
        "saved_reports": saved_reports,
        "before_dir": str(before_dir),
        "after_dir": str(after_dir),
        "revision_dir": str(rev_dir),
        "revision_files": revision_files,
        "mismatches_count": len(step1a_mismatches),
        "anomalies_count": len(step1b_anomalies),
        "neighbor_anomalies_count": len(neighbor_anomalies),
        "neighbor_anomalies": neighbor_anomalies,
        "updated_chapters": updated_chapters,
        "updated_rows": updated_rows_total,
        "proofread_applied": proofread_applied_total,
        "proofread_report_count": len(proofread_5col_rows),
        "pre_extract_files": pre_extract_files,
        "sent_vs_before_rev_files": sent_vs_before_rev_files,
        "post_extract_files": post_extract_files,
        "post_extract_rev_files": post_extract_rev_files,
        "post_extract_diff_rows": post_extract_diff_rows,
        "post_pr_missing_target_count": post_pr_missing_target_cnt,
        "post_pr_missing_en_count": post_pr_missing_en_cnt,
        "punct_report_path": punct_report_path,
        "punct_issues_count": punct_issues_cnt,
    }
