import argparse
import difflib
import json
import re
from datetime import datetime
from pathlib import Path
import xml.etree.ElementTree as ET

from docx_xml_utils import (
    NS,
    SKIPPED_ROW_MARKER,
    W,
    _is_top_instruction_paragraph_text,
    accept_all_revisions_in_cell,
    apply_highlights_to_col3_cell,
    balance_trilingual_table_widths,
    cell_has_substantive_revisions,
    compute_col2_up_rv_words,
    count_msword_en_words,
    enforce_col2_western_fonts_in_cell,
    extract_char_shading,
    find_fuzzy_substring_span,
    format_up_rv_count_tag,
    get_cell_plain_text,
    insert_rpr_child_ordered,
    is_two_row_chapter_header,
    load_config,
    load_docx_comments_xml,
    load_docx_styles_xml,
    load_docx_xml,
    make_run,
    remove_rows_and_prune_empty_tables,
    safe_join_output_file,
    sanitize_filename_part,
    save_docx_xml,
    strip_all_highlights_in_cell,
    update_top_highlight_instruction_lines,
)

RV_HIGHLIGHT_VALS = {"cyan", "blue", "darkCyan"}
_CN_SENT_END_RE = re.compile(r"[。？！!?；;\n]+(?:[”’\"'」』）\)]*)")
_CN_CLAUSE_END_RE = re.compile(r"[，,、：:；;。？！!?\n]+(?:[”’\"'」』）\)]*)")


def is_skipped_row(tr: ET.Element) -> bool:
    tcs = tr.findall("w:tc", NS)
    if len(tcs) == 2:
        return get_cell_plain_text(tcs[1]).strip() == SKIPPED_ROW_MARKER
    if len(tcs) < 3:
        return False
    return get_cell_plain_text(tcs[2]).strip() == SKIPPED_ROW_MARKER


def remove_skipped_rows_in_body(body: ET.Element, keep_first_title_row: bool = False) -> int:
    """Remove all skipped rows (`【未在总库匹配到原文，已跳过】` in Col 3) and prune emptied tables + orphan titles."""
    rem_rows, _ = remove_rows_and_prune_empty_tables(
        body,
        remove_skipped_marker_rows=True,
        keep_first_title_row=keep_first_title_row,
    )
    return rem_rows


def normalize_rv_highlights_in_col2(tc2: ET.Element, target_rv_color: str = "cyan"):
    """
    Normalize any RV highlight aliases (e.g. blue / darkCyan set manually in Word) to target_rv_color
    WITHOUT accepting or stripping <w:del> / <w:ins> track changes inside cyan regions.
    """
    for r in tc2.findall(".//w:r", NS):
        rPr = r.find("w:rPr", NS)
        if rPr is None:
            continue
        hl = rPr.find("w:highlight", NS)
        hval = hl.attrib.get(f"{W}val") if hl is not None else None
        if hval in RV_HIGHLIGHT_VALS and hval != target_rv_color:
            insert_rpr_child_ordered(rPr, ET.Element(f"{W}highlight", {f"{W}val": target_rv_color}))


def accept_rv_revisions_in_col2(tc2: ET.Element, target_rv_color: str = "cyan"):
    """
    Accept all track changes (remove w:del, unwrap w:ins) where highlight is RV (cyan/blue),
    leaving yellow (UP) track changes intact.
    """
    for p in tc2.findall("w:p", NS):
        new_children = []
        for ch in list(p):
            local = ch.tag.split("}")[-1]
            if local == "del":
                kept_runs = []
                for r in list(ch):
                    if r.tag.split("}")[-1] != "r":
                        continue
                    hl = r.find("./w:rPr/w:highlight", NS)
                    hval = hl.attrib.get(f"{W}val") if hl is not None else None
                    if hval not in RV_HIGHLIGHT_VALS:
                        kept_runs.append(r)
                if kept_runs:
                    for r in list(ch):
                        ch.remove(r)
                    for r in kept_runs:
                        ch.append(r)
                    new_children.append(ch)
            elif local == "ins":
                pending_non_rv = []
                for r in list(ch):
                    rloc = r.tag.split("}")[-1]
                    if rloc in ("commentRangeStart", "commentRangeEnd"):
                        if pending_non_rv:
                            ins_copy = ET.Element(ch.tag, dict(ch.attrib))
                            for pr in pending_non_rv:
                                ins_copy.append(pr)
                            new_children.append(ins_copy)
                            pending_non_rv = []
                        new_children.append(r)
                        continue
                    if rloc != "r":
                        continue
                    hl = r.find("./w:rPr/w:highlight", NS)
                    hval = hl.attrib.get(f"{W}val") if hl is not None else None
                    if hval in RV_HIGHLIGHT_VALS:
                        if pending_non_rv:
                            ins_copy = ET.Element(ch.tag, dict(ch.attrib))
                            for pr in pending_non_rv:
                                ins_copy.append(pr)
                            new_children.append(ins_copy)
                            pending_non_rv = []
                        rPr = r.find("w:rPr", NS)
                        if rPr is not None:
                            insert_rpr_child_ordered(rPr, ET.Element(f"{W}highlight", {f"{W}val": target_rv_color}))
                        new_children.append(r)
                    else:
                        pending_non_rv.append(r)
                if pending_non_rv:
                    ins_copy = ET.Element(ch.tag, dict(ch.attrib))
                    for pr in pending_non_rv:
                        ins_copy.append(pr)
                    new_children.append(ins_copy)
            else:
                if local == "r":
                    hl = ch.find("./w:rPr/w:highlight", NS)
                    hval = hl.attrib.get(f"{W}val") if hl is not None else None
                    if hval in RV_HIGHLIGHT_VALS and hval != target_rv_color:
                        insert_rpr_child_ordered(ch.find("w:rPr", NS), ET.Element(f"{W}highlight", {f"{W}val": target_rv_color}))
                new_children.append(ch)

        for ch in list(p):
            p.remove(ch)
        for ch in new_children:
            p.append(ch)


def row_has_col2_changes(tr: ET.Element, active_hl_vals: set = None, highlights_only: bool = False) -> bool:
    """
    Return True if table row `tr` is non-skipped and has substantive track changes (`<w:ins>`/`<w:del>`,
    excluding standalone pure `(s)`/`(pl)` tags unless `highlights_only=True`), active UP/RV highlights
    in the diff column, OR non-empty source text with missing target-language translation in the target column.
    """
    if is_skipped_row(tr):
        return False
    tcs = tr.findall("w:tc", NS)
    if len(tcs) < 2:
        return False
    tc_diff = tcs[0] if len(tcs) == 2 else tcs[1]
    tc_tgt = tcs[1] if len(tcs) == 2 else tcs[2]
    if active_hl_vals:
        for hl in tc_diff.findall(".//w:rPr/w:highlight", NS):
            if hl.attrib.get(f"{W}val") in active_hl_vals:
                return True
    if not highlights_only and cell_has_substantive_revisions(tc_diff):
        return True
    if get_cell_plain_text(tc_diff).strip() and not get_cell_plain_text(tc_tgt).strip():
        return True
    return False


def _is_blank_row(tr: ET.Element, active_hl_vals: set = None) -> bool:
    if row_has_col2_changes(tr, active_hl_vals):
        return False
    for tc in tr.findall("w:tc", NS):
        if get_cell_plain_text(tc).strip():
            return False
    return True


def table_has_col2_changes(tbl_el: ET.Element, active_hl_vals: set = None) -> bool:
    return any(row_has_col2_changes(tr, active_hl_vals) for tr in tbl_el.findall("w:tr", NS))


def filter_tables_in_body(
    body: ET.Element,
    up_color: str,
    rv_color: str,
    keep_changed: bool,
    keep_first_title_row: bool = False,
    no_highlight_colors: bool = False,
    highlights_only: bool = False,
) -> tuple[int, int]:
    """
    Row-level & table-level filtering in `body`:
      - `keep_changed=True` (`给译者版` `--remove-unchanged-tables`):
          Inside EVERY `<w:tbl>`, delete every `<w:tr>` where `not row_has_col2_changes(tr, active_hl_vals)`
          (keeping Row 0 + optional blank Row 1 ONLY if `keep_first_title_row=True` AND at least one row in that table has changes)!
          If 0 changed rows exist in `<w:tbl>`, remove the entire `<w:tbl>` + preceding title `<w:p>`(s) + blank `<w:p>`(s).
      - `keep_changed=False` (`无改点版` `--only-unchanged-tables`):
          Inside EVERY `<w:tbl>`, delete changed `<w:tr>`s so only unchanged rows remain (and remove emptied tables + titles).
    Returns `(kept_tables, removed_tables)`.
    """
    active_hl_vals = set() if no_highlight_colors else ({up_color, rv_color} | RV_HIGHLIGHT_VALS)
    children = list(body)
    n = len(children)
    to_remove = set()
    removed_tables = 0
    kept_tables = 0

    def _is_blank_p(el: ET.Element) -> bool:
        if el.tag.split("}")[-1] != "p":
            return False
        return "".join(t.text or "" for t in el.findall(".//w:t", NS)).strip() == ""

    def _is_title_p(el: ET.Element) -> bool:
        if el.tag.split("}")[-1] != "p":
            return False
        ptxt = "".join(t.text or "" for t in el.findall(".//w:t", NS)).strip()
        return bool(ptxt) and not _is_top_instruction_paragraph_text(ptxt)

    for idx, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "tbl":
            continue
        rem_trs = ch.findall("w:tr", NS)
        if not rem_trs:
            should_remove = True
        else:
            header_idxs = set()
            if keep_first_title_row and len(rem_trs) >= 1:
                header_idxs.add(0)
                if is_two_row_chapter_header(rem_trs):
                    header_idxs.add(1)
                    if len(rem_trs) >= 3 and _is_blank_row(rem_trs[2], active_hl_vals):
                        header_idxs.add(2)
                elif len(rem_trs) >= 2 and _is_blank_row(rem_trs[1], active_hl_vals):
                    header_idxs.add(1)

            if keep_changed:
                changed_idxs = {
                    i for i, tr in enumerate(rem_trs)
                    if row_has_col2_changes(tr, active_hl_vals, highlights_only=highlights_only)
                }
                if not changed_idxs:
                    should_remove = True
                else:
                    keep_idxs = changed_idxs | header_idxs
                    for i, tr in enumerate(rem_trs):
                        if i not in keep_idxs:
                            ch.remove(tr)
                    should_remove = len(ch.findall("w:tr", NS)) == 0
            else:
                for tr in rem_trs:
                    if row_has_col2_changes(tr, active_hl_vals, highlights_only=highlights_only):
                        ch.remove(tr)
                surviving = ch.findall("w:tr", NS)
                if keep_first_title_row:
                    surviving_set = set(surviving)
                    body_unchanged = [
                        rem_trs[i]
                        for i in range(len(rem_trs))
                        if i not in header_idxs and rem_trs[i] in surviving_set and not _is_blank_row(rem_trs[i], active_hl_vals)
                    ]
                    should_remove = len(body_unchanged) == 0
                else:
                    has_nonblank = any(not _is_blank_row(tr, active_hl_vals) for tr in surviving)
                    should_remove = (not surviving) or (not has_nonblank)

        if should_remove:
            removed_tables += 1
            to_remove.add(idx)
            b_idx = idx - 1
            # Remove optional blank paragraph(s) between title <w:p> and <w:tbl>
            tmp_blanks = []
            while b_idx >= 0 and _is_blank_p(children[b_idx]):
                tmp_blanks.append(b_idx)
                b_idx -= 1
            if b_idx >= 0 and _is_title_p(children[b_idx]):
                for bi in tmp_blanks:
                    to_remove.add(bi)
                while b_idx >= 0 and _is_title_p(children[b_idx]):
                    to_remove.add(b_idx)
                    b_idx -= 1
            f_idx = idx + 1
            while f_idx < n and _is_blank_p(children[f_idx]):
                to_remove.add(f_idx)
                f_idx += 1
        else:
            kept_tables += 1

    if to_remove:
        for idx in sorted(to_remove, reverse=True):
            body.remove(children[idx])

    rem_children = list(body)
    if rem_children and rem_children[-1].tag.split("}")[-1] == "sectPr":
        while len(rem_children) >= 3 and _is_blank_p(rem_children[-2]) and _is_blank_p(rem_children[-3]):
            body.remove(rem_children[-2])
            rem_children = list(body)

    # ECMA-376 safety: ensure at least one <w:p> exists before <w:sectPr> if all tables were removed
    non_sect = [c for c in list(body) if c.tag.split("}")[-1] != "sectPr"]
    if not non_sect:
        body.insert(0, ET.Element(f"{W}p"))

    return kept_tables, removed_tables


def _full_nonws_char_spans(text: str, hl_color: str) -> list:
    if not text or not text.strip():
        return []
    lead = len(text) - len(text.lstrip())
    trail = len(text) - len(text.rstrip())
    end = max(lead, len(text) - trail)
    return [(lead, end, hl_color)] if end > lead else []


def _split_ranges_by_regex(text: str, sep_re: re.Pattern) -> list[tuple[int, int]]:
    ranges = []
    cur = 0
    for m in sep_re.finditer(text):
        end_p = m.end()
        if text[cur:end_p].strip():
            ranges.append((cur, end_p))
            cur = end_p
    if cur < len(text) and text[cur:].strip():
        ranges.append((cur, len(text)))
    return ranges or [(0, len(text))]


def _fallback_col1_span_range(
    col1_text: str,
    old_en_full: str,
    sp: dict,
    search_from: int = 0,
    failed_target: str = "",
) -> tuple[int, int] | None:
    """
    Resilient local Col 1 Chinese span locator used when `col1_substring` was omitted (e.g. legacy string map)
    or had minor quote/character divergence from `col1_text`.
    """
    n_cn = len(col1_text)
    if n_cn == 0 or not col1_text.strip():
        return None

    # 1. If a non-empty target missed exact/regex fuzzy match, try bounded SequenceMatcher alignment first
    clean_t = (failed_target or "").strip()
    if len(clean_t) >= 2:
        sub_h = col1_text[search_from:] if search_from < n_cn else col1_text
        base_off = search_from if search_from < n_cn else 0
        sm = difflib.SequenceMatcher(None, clean_t, sub_h, autojunk=False)
        blocks = [b for b in sm.get_matching_blocks() if b.size > 0]
        matched = sum(b.size for b in blocks)
        if blocks and matched >= max(2, int(len(clean_t) * 0.65)):
            s_i = base_off + blocks[0].b
            e_i = base_off + blocks[-1].b + blocks[-1].size
            if e_i > s_i:
                return (s_i, e_i)

    # 2. Proportional sentence / clause mapping from Col 2 English offsets onto Col 1 Chinese
    en_total = max(1, len(old_en_full))
    c_start = int(sp.get("old_en_char_start", 0))
    c_end = int(sp.get("old_en_char_end", c_start))
    r_start = max(0.0, min(1.0, c_start / en_total))
    r_end = max(r_start, min(1.0, c_end / en_total))
    est_center = max(search_from, min(n_cn - 1, round(((r_start + r_end) * 0.5) * n_cn)))
    est_start = max(search_from, min(n_cn - 1, round(r_start * n_cn)))
    est_end = max(est_start + 1, min(n_cn, round(r_end * n_cn)))

    if sp.get("type") == "rv":
        sents = _split_ranges_by_regex(col1_text, _CN_SENT_END_RE)
        chosen = [
            (s_a, s_b)
            for (s_a, s_b) in sents
            if s_b > search_from and (
                (s_a < est_end and s_b > est_start)
                or (s_a <= est_center < s_b)
            )
        ]
        if not chosen:
            avail = [(s_a, s_b) for (s_a, s_b) in sents if s_b > search_from] or sents
            best_s = min(avail, key=lambda pair: abs(((pair[0] + pair[1]) * 0.5) - est_center))
            chosen = [best_s]
        s_out = max(search_from, chosen[0][0])
        e_out = chosen[-1][1]
        while s_out < e_out and col1_text[s_out].isspace():
            s_out += 1
        return (s_out, e_out) if e_out > s_out else None

    clauses = _split_ranges_by_regex(col1_text, _CN_CLAUSE_END_RE)
    avail_cl = [(c_a, c_b) for (c_a, c_b) in clauses if c_b > search_from] or clauses
    best_cl = min(avail_cl, key=lambda pair: abs(((pair[0] + pair[1]) * 0.5) - est_center))
    cl_a, cl_b = max(search_from, best_cl[0]), best_cl[1]
    en_words = max(1, count_msword_en_words(sp.get("new_en") or sp.get("old_en_in_col3") or "word"))
    if en_words <= 4 and (cl_b - cl_a) > 12:
        win_len = min(cl_b - cl_a, max(4, en_words * 2 + 2))
        rel = (est_center - cl_a) / max(1, cl_b - cl_a)
        s_out = cl_a + max(0, min((cl_b - cl_a) - win_len, round(rel * ((cl_b - cl_a) - win_len))))
        e_out = min(cl_b, s_out + win_len)
    else:
        s_out, e_out = cl_a, cl_b
    while s_out < e_out and col1_text[s_out].isspace():
        s_out += 1
    return (s_out, e_out) if e_out > s_out else None


def row_change_bucket(tr: ET.Element, up_color: str = "yellow", rv_color: str = "cyan") -> str | None:
    """
    Classify a table row for split UP / RV translator outputs:
      - Returns None if the row is skipped or has no substantive changes/highlights.
      - Returns 'rv' if ANY highlight in the diff column is cyan/RV (including mixed yellow + cyan rows:
        '只要有青色出现的，都放到一起').
      - Returns 'up' if the row has substantive changes / yellow highlight and NO cyan/RV highlight
        ('纯黄色的段落放到一个文档').
    """
    active_hl_vals = {up_color, rv_color} | RV_HIGHLIGHT_VALS
    if not row_has_col2_changes(tr, active_hl_vals):
        return None
    tcs = tr.findall("w:tc", NS)
    if len(tcs) < 2:
        return None
    tc_diff = tcs[0] if len(tcs) == 2 else tcs[1]
    rv_set = {rv_color} | RV_HIGHLIGHT_VALS
    for hl in tc_diff.findall(".//w:rPr/w:highlight", NS):
        if hl.attrib.get(f"{W}val") in rv_set:
            return "rv"
    return "up"


def _neutralize_header_row_for_other_bucket(tr: ET.Element) -> None:
    """If a preserved table header row (Row 0) belonged to the other bucket, strip its highlights & accept revisions so its words aren't counted."""
    for tc in tr.findall("w:tc", NS):
        accept_all_revisions_in_cell(tc)
        strip_all_highlights_in_cell(tc)


def filter_body_by_change_bucket(
    body: ET.Element,
    target_bucket: str,
    up_color: str = "yellow",
    rv_color: str = "cyan",
    keep_first_title_row: bool = False,
) -> int:
    """
    Filter `body` in-place to retain ONLY rows matching `target_bucket` ('up' or 'rv').
    Preserves Row 0 (+ two-row chapter header) when `keep_first_title_row=True` and the table has >= 1 matching row.
    Removes tables with 0 matching rows along with their preceding title paragraph(s).
    Returns total number of matching changed rows kept across `body`.
    """
    active_hl_vals = {up_color, rv_color} | RV_HIGHLIGHT_VALS
    children = list(body)
    n = len(children)
    to_remove = set()
    kept_matching_rows = 0

    def _is_blank_p(el: ET.Element) -> bool:
        if el.tag.split("}")[-1] != "p":
            return False
        return "".join(t.text or "" for t in el.findall(".//w:t", NS)).strip() == ""

    def _is_title_p(el: ET.Element) -> bool:
        if el.tag.split("}")[-1] != "p":
            return False
        ptxt = "".join(t.text or "" for t in el.findall(".//w:t", NS)).strip()
        return bool(ptxt) and not _is_top_instruction_paragraph_text(ptxt)

    for idx, ch in enumerate(children):
        if ch.tag.split("}")[-1] != "tbl":
            continue
        rem_trs = ch.findall("w:tr", NS)
        if not rem_trs:
            should_remove = True
        else:
            header_idxs = set()
            if keep_first_title_row and len(rem_trs) >= 1:
                header_idxs.add(0)
                if is_two_row_chapter_header(rem_trs):
                    header_idxs.add(1)
                    if len(rem_trs) >= 3 and _is_blank_row(rem_trs[2], active_hl_vals):
                        header_idxs.add(2)
                elif len(rem_trs) >= 2 and _is_blank_row(rem_trs[1], active_hl_vals):
                    header_idxs.add(1)

            match_idxs = {
                i
                for i, tr in enumerate(rem_trs)
                if row_change_bucket(tr, up_color=up_color, rv_color=rv_color) == target_bucket
            }
            if not match_idxs:
                should_remove = True
            else:
                kept_matching_rows += len(match_idxs)
                keep_idxs = match_idxs | header_idxs
                for i, tr in enumerate(rem_trs):
                    if i not in keep_idxs:
                        ch.remove(tr)
                    elif i in header_idxs and i not in match_idxs:
                        if row_change_bucket(tr, up_color=up_color, rv_color=rv_color) is not None:
                            _neutralize_header_row_for_other_bucket(tr)
                should_remove = len(ch.findall("w:tr", NS)) == 0

        if should_remove:
            to_remove.add(idx)
            b_idx = idx - 1
            tmp_blanks = []
            while b_idx >= 0 and _is_blank_p(children[b_idx]):
                tmp_blanks.append(b_idx)
                b_idx -= 1
            if b_idx >= 0 and _is_title_p(children[b_idx]):
                for bi in tmp_blanks:
                    to_remove.add(bi)
                while b_idx >= 0 and _is_title_p(children[b_idx]):
                    to_remove.add(b_idx)
                    b_idx -= 1
            f_idx = idx + 1
            while f_idx < n and _is_blank_p(children[f_idx]):
                to_remove.add(f_idx)
                f_idx += 1

    if to_remove:
        for idx in sorted(to_remove, reverse=True):
            body.remove(children[idx])

    rem_children = list(body)
    if rem_children and rem_children[-1].tag.split("}")[-1] == "sectPr":
        while len(rem_children) >= 3 and _is_blank_p(rem_children[-2]) and _is_blank_p(rem_children[-3]):
            body.remove(rem_children[-2])
            rem_children = list(body)

    non_sect = [c for c in list(body) if c.tag.split("}")[-1] != "sectPr"]
    if not non_sect:
        body.insert(0, ET.Element(f"{W}p"))

    return kept_matching_rows


def split_translator_docx_into_up_and_rv(
    translator_docx_path: Path,
    lang_code: str,
    doc_label: str,
    date_yyyymmdd: str,
    keep_first_title_row: bool = False,
    balance_columns: bool = True,
    exclude_blue_font: bool = False,
) -> list[dict]:
    """
    Split a rendered translator `.docx` in-place into up to two side-by-side documents in the same directory:
      1. Pure-yellow UP document (`bucket='up'`): rows with yellow UP changes and NO cyan RV highlight.
      2. Cyan/RV document (`bucket='rv'`): all rows containing any cyan RV highlight (including mixed yellow+cyan rows).
    If only one bucket is non-empty, only that single document is produced (no empty document is created).
    Removes the original combined `translator_docx_path` if replaced by distinct split file(s).
    Returns list of dicts: `[{'bucket': 'up'|'rv', 'path': Path, 'up_words': int, 'rv_words': int, 'rows': int}, ...]`.
    """
    import copy
    import os

    src_p = Path(translator_docx_path).resolve()
    if not src_p.is_file():
        return []

    cfg = load_config()
    col2_up = cfg.get("col2_up_highlight", "yellow")
    col2_rv = cfg.get("col2_rv_highlight", "cyan")

    orig_root, _, ns_pairs = load_docx_xml(src_p)
    orig_cmts = load_docx_comments_xml(src_p)
    orig_styles = load_docx_styles_xml(src_p)
    out_dir = src_p.parent

    clean_lang = sanitize_filename_part((lang_code or "XX").strip().upper(), fallback="XX", max_len=16)
    clean_label = sanitize_filename_part((doc_label or "Document").strip(), fallback="Document", max_len=140)
    clean_date = sanitize_filename_part(
        (date_yyyymmdd or "").strip() or datetime.now().strftime("%Y%m%d"),
        fallback=datetime.now().strftime("%Y%m%d"),
        max_len=16,
    )

    outputs: list[dict] = []
    written_norms: set[str] = set()

    for bucket in ("up", "rv"):
        b_root = copy.deepcopy(orig_root)
        b_body = b_root.find("w:body", NS)
        if b_body is None:
            continue
        remove_skipped_rows_in_body(b_body, keep_first_title_row=keep_first_title_row)
        kept_rows = filter_body_by_change_bucket(
            b_body,
            target_bucket=bucket,
            up_color=col2_up,
            rv_color=col2_rv,
            keep_first_title_row=keep_first_title_row,
        )
        if kept_rows <= 0:
            continue

        u_w, r_w = compute_col2_up_rv_words(
            b_root,
            up_color=col2_up,
            rv_color=col2_rv,
            exclude_blue_font=bool(exclude_blue_font),
            styles_root=orig_styles,
        )
        raw_u, raw_r = compute_col2_up_rv_words(b_root, up_color=col2_up, rv_color=col2_rv)
        if balance_columns:
            balance_trilingual_table_widths(b_root)
        update_top_highlight_instruction_lines(b_root, has_up=(raw_u > 0 or u_w > 0), has_rv=(raw_r > 0 or r_w > 0))

        count_tag = format_up_rv_count_tag(u_w, r_w)
        if count_tag:
            fname = f"{clean_lang}_{clean_label}_{count_tag}_{clean_date}.docx"
        else:
            suffix_fb = "UP" if bucket == "up" else "RV"
            fname = f"{clean_lang}_{clean_label}_{suffix_fb}_{clean_date}.docx"

        dst_p = safe_join_output_file(out_dir, fname)
        dst_norm = os.path.normcase(str(dst_p.resolve()))
        if dst_norm in written_norms:
            stem_base = dst_p.stem
            dst_p = safe_join_output_file(out_dir, f"{stem_base}_{bucket.upper()}.docx")
            dst_norm = os.path.normcase(str(dst_p.resolve()))

        b_cmts = copy.deepcopy(orig_cmts) if orig_cmts is not None else None
        save_docx_xml(src_p, dst_p, b_root, ns_pairs, comments_root=b_cmts)
        written_norms.add(dst_norm)
        outputs.append({
            "bucket": bucket,
            "path": dst_p,
            "up_words": int(u_w),
            "rv_words": int(r_w),
            "rows": int(kept_rows),
        })

    src_norm = os.path.normcase(str(src_p))
    if outputs and src_norm not in written_norms:
        try:
            src_p.unlink(missing_ok=True)
        except OSError:
            pass

    return outputs


def compute_final_col2_word_counts(
    root: ET.Element,
    up_color: str,
    rv_color: str,
    exclude_blue_font: bool = False,
    styles_root: ET.Element = None,
):
    return compute_col2_up_rv_words(
        root,
        up_color=up_color,
        rv_color=rv_color,
        exclude_blue_font=bool(exclude_blue_font),
        styles_root=styles_root,
    )


def main():
    parser = argparse.ArgumentParser(description="Step 2b: Highlight Col 1 & Col 3 (UP+RV), count Col 2 English words & output final docx.")
    parser.add_argument("--tasks", required=True, help="Path to step2_align_tasks.json")
    parser.add_argument("--alignments", required=True, help="Path to step2_alignments.json")
    parser.add_argument("--outdir", required=True, help="Output directory for final .docx")
    parser.add_argument("--lang", required=True, help="Language code, e.g. GR, FR, PT")
    parser.add_argument("--doc-name", required=True, help="Original document name for filename")
    parser.add_argument("--date", default="", help="Optional YYYYMMDD string, defaults to current local YYYYMMDD")
    parser.add_argument("--remove-unchanged-tables", action="store_true", help="Keep only changed rows/tables (translator version)")
    parser.add_argument("--only-unchanged-tables", action="store_true", help="Keep only unchanged rows/tables (unchanged-only version)")
    parser.add_argument("--keep-first-title-row", action="store_true", help="Full-article mode: preserve Row 0 chapter title row in changed tables")
    parser.add_argument("--no-highlight-colors", action="store_true", help="Skip Col 1/Col 3 highlights and top instruction lines")
    parser.add_argument("--no-col1-highlights", action="store_true", help="Skip Col 1 Chinese yellow/cyan highlights (highlight Col 2 & Col 3 only)")
    parser.add_argument("--preserve-col1-marks", action="store_true", help="Preserve existing Col 1 highlights and shadings without stripping")
    parser.add_argument("--no-balance-columns", action="store_true", help="Disable automatic adaptive 3-column width balancing")
    parser.add_argument("--no-header-lines", action="store_true", help="Disable automatic top Blue/Yellow highlight instruction lines")
    parser.add_argument("--exclude-blue-font", action="store_true", help="Exclude Col 2 blue-font words & attached punctuation from word counts")
    parser.add_argument("--filter-by-highlights-only", action="store_true", help="Filter changed rows strictly by active highlights in Col 2")
    args = parser.parse_args()

    cfg = load_config()
    col2_up = cfg.get("col2_up_highlight", "yellow")
    col2_rv = cfg.get("col2_rv_highlight", "cyan")
    col3_up = cfg.get("col3_up_highlight", "shd:D9EEF7")
    col3_rv = cfg.get("col3_rv_highlight", "lightGray")
    use_hl = not bool(args.no_highlight_colors)
    highlight_col1 = use_hl and not bool(args.no_col1_highlights)

    with open(args.tasks, "r", encoding="utf-8") as f:
        tasks_data = json.load(f)
    with open(args.alignments, "r", encoding="utf-8") as f:
        align_map = json.load(f)

    draft_path = Path(tasks_data["draft_docx"])
    root, _, ns_pairs = load_docx_xml(draft_path)
    draft_styles = load_docx_styles_xml(draft_path)
    body = root.find("w:body", NS)

    # 1. Accept any unaccepted Col 1 Chinese track changes (3-col mode), enforce Col 2 Western fonts, & normalize/accept RV highlights
    accept_rv = cfg.get("accept_col2_rv_revisions", False)
    for tbl in body.findall("w:tbl", NS):
        for tr in tbl.findall("w:tr", NS):
            tcs = tr.findall("w:tc", NS)
            is_2col_tr = len(tcs) == 2
            if tcs and not is_2col_tr:
                accept_all_revisions_in_cell(tcs[0])
                if not args.preserve_col1_marks and not args.no_col1_highlights:
                    strip_all_highlights_in_cell(tcs[0])
                if len(tcs) >= 2:
                    enforce_col2_western_fonts_in_cell(tcs[1], styles_root=draft_styles)
            if not use_hl:
                for tc_c in tcs:
                    strip_all_highlights_in_cell(tc_c)
                continue
            if is_skipped_row(tr):
                continue
            if len(tcs) >= 2:
                tc_diff = tcs[0] if is_2col_tr else tcs[1]
                if accept_rv:
                    accept_rv_revisions_in_col2(tc_diff, target_rv_color=col2_rv)
                else:
                    normalize_rv_highlights_in_col2(tc_diff, target_rv_color=col2_rv)

    # 2. Apply Col 1 Chinese single underline (`u:single`, 3-col mode only) & target Foreign (`shd:D9EEF7` for UP, `lightGray` for RV)
    unmatched = []
    matched_count = 0
    if use_hl:
        # Also underline Col 1 Chinese (`u:single`) on 3-col missing-target RV rows (where Col 3 is empty so no Step 2 align task was needed)
        if highlight_col1:
            rv_hl_set = {col2_rv} | RV_HIGHLIGHT_VALS
            for tbl_mt in body.findall("w:tbl", NS):
                for tr_mt in tbl_mt.findall("w:tr", NS):
                    if is_skipped_row(tr_mt):
                        continue
                    tcs_mt = tr_mt.findall("w:tc", NS)
                    if len(tcs_mt) >= 3 and not get_cell_plain_text(tcs_mt[2]).strip():
                        has_rv_hl = any(
                            hl.attrib.get(f"{W}val") in rv_hl_set
                            for hl in tcs_mt[1].findall(".//w:rPr/w:highlight", NS)
                        )
                        if has_rv_hl:
                            c1_txt_mt, c1_fills_mt = extract_char_shading(tcs_mt[0])
                            if c1_txt_mt.strip():
                                # Check if Col 2 has any unhighlighted non-whitespace visible runs (partial vs full-cell cyan)
                                col2_has_unhl_word = False
                                for r_c2 in tcs_mt[1].findall(".//w:r", NS):
                                    t_c2 = "".join(t.text or "" for t in r_c2.findall("w:t", NS))
                                    if not t_c2.strip():
                                        continue
                                    hl_c2 = r_c2.find("./w:rPr/w:highlight", NS)
                                    if hl_c2 is None or hl_c2.attrib.get(f"{W}val") not in rv_hl_set:
                                        col2_has_unhl_word = True
                                        break
                                n_c1_mt = min(len(c1_txt_mt), len(c1_fills_mt))
                                has_c1_shd = any(
                                    c1_fills_mt[k] is not None
                                    for k in range(n_c1_mt)
                                    if not c1_txt_mt[k].isspace()
                                )
                                has_c1_unshd = any(
                                    c1_fills_mt[k] is None
                                    for k in range(n_c1_mt)
                                    if not c1_txt_mt[k].isspace()
                                )
                                if col2_has_unhl_word and has_c1_shd and has_c1_unshd:
                                    # Partial cyan in Col 2 + partial shading in Col 1: underline ONLY the shaded portion!
                                    c1_shd_spans = []
                                    cur_s_i = None
                                    for k in range(n_c1_mt):
                                        is_marked = (not c1_txt_mt[k].isspace()) and (c1_fills_mt[k] is not None)
                                        if is_marked and cur_s_i is None:
                                            cur_s_i = k
                                        elif not is_marked and cur_s_i is not None:
                                            c1_shd_spans.append((cur_s_i, k, "u:single"))
                                            cur_s_i = None
                                    if cur_s_i is not None:
                                        c1_shd_spans.append((cur_s_i, n_c1_mt, "u:single"))
                                    if c1_shd_spans:
                                        apply_highlights_to_col3_cell(tcs_mt[0], c1_shd_spans)
                                else:
                                    apply_highlights_to_col3_cell(tcs_mt[0], _full_nonws_char_spans(c1_txt_mt, "u:single"))

        for rt in tasks_data.get("row_tasks", []):
            tbl_el = body[rt["body_idx"]]
            tr = tbl_el.findall("w:tr", NS)[rt["row_idx"]]
            if is_skipped_row(tr):
                continue
            tcs = tr.findall("w:tc", NS)
            is_row_2col = bool(rt.get("bilingual_2col") or len(tcs) == 2)
            tc1 = tcs[0]
            tc3 = tcs[1] if is_row_2col else tcs[2]
            highlight_col1_row = highlight_col1 and not is_row_2col
            col1_text = get_cell_plain_text(tc1)
            col3_text = get_cell_plain_text(tc3)

            if rt.get("is_full_cell_rv"):
                if highlight_col1_row:
                    c1_full = _full_nonws_char_spans(col1_text, "u:single")
                    apply_highlights_to_col3_cell(tc1, c1_full)
                c3_full = _full_nonws_char_spans(col3_text, col3_rv)
                apply_highlights_to_col3_cell(tc3, c3_full)
                matched_count += len(rt.get("spans", []))
                continue

            col1_char_spans = []
            col3_char_spans = []
            col1_cursor = 0
            col3_cursor = 0
            old_en_full = rt.get("old_en_full", "")

            for sp in rt["spans"]:
                sid = sp["span_id"]
                entry = align_map.get(sid, "")
                if isinstance(entry, dict):
                    col1_target = entry.get("col1_substring") or ""
                    col3_target = entry.get("col3_substring") or ""
                else:
                    col1_target = ""
                    col3_target = str(entry or "")

                # Synchronous Col 1 Chinese single underline (never yellow/cyan highlight) when highlight_col1_row is enabled
                if highlight_col1_row and col1_text.strip():
                    hl_c1 = "u:single"
                    loc1 = (
                        find_fuzzy_substring_span(col1_text, col1_target, search_from=col1_cursor)
                        if col1_target.strip()
                        else None
                    )
                    if loc1 is None:
                        loc1 = _fallback_col1_span_range(
                            col1_text=col1_text,
                            old_en_full=old_en_full,
                            sp=sp,
                            search_from=col1_cursor,
                            failed_target=col1_target,
                        )
                    if loc1 is not None:
                        s1, e1 = loc1
                        col1_char_spans.append((s1, e1, hl_c1))
                        col1_cursor = e1

                # Synchronous Col 3 Foreign highlight (soft light-blue shading for 'up', lightGray for 'rv')
                if not col3_target or not col3_target.strip():
                    unmatched.append((sid, "EMPTY_ALIGNMENT", sp["old_en_in_col3"][:60]))
                    continue

                loc3 = find_fuzzy_substring_span(col3_text, col3_target, search_from=col3_cursor)
                if loc3 is None:
                    unmatched.append((sid, col3_target, sp["old_en_in_col3"][:60]))
                    continue

                s3, e3 = loc3
                hl_c3 = col3_rv if sp["type"] == "rv" else col3_up
                col3_char_spans.append((s3, e3, hl_c3))
                col3_cursor = e3
                matched_count += 1

            if highlight_col1_row:
                apply_highlights_to_col3_cell(tc1, col1_char_spans)
            apply_highlights_to_col3_cell(tc3, col3_char_spans)

    if unmatched:
        print(f"WARNING: {len(unmatched)} span(s) failed to match in Col 3 and were skipped:")
        for sid, tstr, oen in unmatched:
            print(f"  - {sid}: target={tstr!r} (from old_en={oen!r})")

    # 2.5 Unconditionally remove any unmatched/skipped rows (and emptied tables + orphan titles) across ALL outputs
    rem_skip = remove_skipped_rows_in_body(body, keep_first_title_row=bool(args.keep_first_title_row))

    if args.only_unchanged_tables:
        kept_cnt, removed_cnt = filter_tables_in_body(
            body,
            col2_up,
            col2_rv,
            keep_changed=False,
            keep_first_title_row=bool(args.keep_first_title_row),
            no_highlight_colors=not use_hl,
            highlights_only=bool(args.filter_by_highlights_only),
        )
        print(f"Kept {kept_cnt} unchanged tables (removed {removed_cnt} changed/empty tables, {rem_skip} skipped rows).")
    elif args.remove_unchanged_tables:
        kept_cnt, removed_cnt = filter_tables_in_body(
            body,
            col2_up,
            col2_rv,
            keep_changed=True,
            keep_first_title_row=bool(args.keep_first_title_row),
            no_highlight_colors=not use_hl,
            highlights_only=bool(args.filter_by_highlights_only),
        )
        print(f"Kept {kept_cnt} changed tables (removed {removed_cnt} unchanged/empty tables, {rem_skip} skipped rows).")

    # 3. Compute exact UP & RV English word counts from Col 2 (punctuation & skipped rows excluded)
    if use_hl:
        up_words, rv_words = compute_final_col2_word_counts(
            root,
            col2_up,
            col2_rv,
            exclude_blue_font=bool(args.exclude_blue_font),
            styles_root=draft_styles,
        )
        raw_up_w, raw_rv_w = compute_final_col2_word_counts(root, col2_up, col2_rv)
    else:
        up_words, rv_words = 0, 0
        raw_up_w, raw_rv_w = 0, 0

    # 3.5 Adaptive trilingual 3-column width balancing & top highlight instruction lines
    if not args.no_balance_columns:
        balance_trilingual_table_widths(root)

    if not use_hl:
        update_top_highlight_instruction_lines(root, has_up=False, has_rv=False)
        for p_top in body.findall("w:p", NS):
            for rpr_top in p_top.findall(f".//{W}rPr"):
                if rpr_top.find(f"{W}highlight") is not None:
                    for hl_el in list(rpr_top.findall(f"{W}highlight")):
                        rpr_top.remove(hl_el)
    elif not args.no_header_lines:
        update_top_highlight_instruction_lines(
            root,
            has_up=(raw_up_w > 0 or up_words > 0),
            has_rv=(raw_rv_w > 0 or rv_words > 0),
        )
    else:
        header_paras = cfg.get("header_paragraphs", [])
        if header_paras:
            for idx, hp_text in enumerate(header_paras):
                p_el = ET.Element(f"{W}p")
                p_el.append(make_run(hp_text))
                body.insert(idx, p_el)

    count_tag = format_up_rv_count_tag(up_words, rv_words) if use_hl else ""

    date_str = sanitize_filename_part(
        args.date.strip() or datetime.now().strftime("%Y%m%d"),
        fallback=datetime.now().strftime("%Y%m%d"),
        max_len=16,
    )
    lang_str = sanitize_filename_part(args.lang.strip().upper(), fallback="XX", max_len=16)
    doc_label = sanitize_filename_part(args.doc_name.strip(), fallback="Document", max_len=140)
    if count_tag:
        out_filename = f"{lang_str}_{doc_label}_{count_tag}_{date_str}.docx"
    else:
        out_filename = f"{lang_str}_{doc_label}_{date_str}.docx"

    outdir = Path(args.outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    out_path = safe_join_output_file(outdir, out_filename)

    save_docx_xml(draft_path, out_path, root, ns_pairs)
    total_attempted = matched_count + len(unmatched)
    print(f"Successfully aligned {matched_count}/{total_attempted} Col 3 spans ({len(unmatched)} unmatched).")
    print(f"Final Col 2 Word Counts: UP = {up_words} words, RV = {rv_words} words")
    print(f"Final Document Saved: {out_path}")


if __name__ == "__main__":
    main()
