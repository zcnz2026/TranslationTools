import argparse
import difflib
import json
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

from docx_xml_utils import (
    NS,
    W,
    accept_all_revisions_in_cell,
    cn_sentence_unit_stats,
    count_msword_cn_units,
    count_msword_en_words,
    diff_cn_tokens,
    diff_tokens,
    encode_inline_style_spans,
    ensure_three_column_tables_and_landscape,
    ensure_two_column_tables_and_landscape,
    extract_cell_char_inline_styles,
    extract_char_shading,
    extract_ops_inline_styles,
    extract_preexisting_pronoun_tag_spans,
    get_cell_plain_text,
    inject_preexisting_pronoun_tag_ops,
    is_strict_rv_cn_sentence,
    is_strict_rv_sentence,
    load_config,
    load_docx_comments_xml,
    load_docx_xml,
    merge_same_doc_duplicate_rows,
    project_unquoted_inline_styles,
    promote_dense_cn_sentence_runs_to_cyan,
    promote_dense_sentence_runs_to_cyan,
    save_docx_xml,
    segment_cn_diff_into_sentences,
    segment_diff_into_sentences,
    sentence_unit_stats,
    should_promote_cn_region_to_cyan,
    should_promote_region_to_cyan,
    split_into_bg_regions,
    split_into_bg_regions_with_offsets,
)
from library_index import (
    LibraryIndex,
    get_library_index,
    is_excluded_library_file,
    normalize_cn,
    normalize_cn_loose,
    split_cn_sentences,
)

CN_NUM_CHARS = "一二三四五六七八九十百零"

_EN_WORD_RE = re.compile(r"[A-Za-z0-9]+(?:[’'][A-Za-z0-9]+)*")
_EN_STOPWORDS = frozenset({
    "the", "and", "that", "this", "with", "from", "have", "they", "their",
    "your", "what", "when", "will", "into", "only", "even", "more", "than",
    "some", "such", "were", "been", "which", "there", "would", "could",
    "should", "about", "for", "are", "was", "not", "but", "you", "all",
    "can", "had", "her", "his", "one", "our", "out", "who", "has", "him",
    "how", "man", "men", "god", "people", "things", "these", "those", "them",
    "then", "also", "must", "does", "did", "upon", "unto", "very", "just",
})


def detect_lang_code(library_dir: Path, matched_files: list, cfg: dict) -> str:
    lang_map = cfg.get("language_code_map", {})
    search_str = str(library_dir) + " " + " ".join(p.name for p in matched_files)
    for kw, code in lang_map.items():
        if kw in search_str:
            return code
    return "XX"


def index_library_files(library_dir: Path, exclude_keywords: list) -> list:
    files = []
    for p in library_dir.rglob("*.docx"):
        rel_p = p.relative_to(library_dir)
        if is_excluded_library_file(rel_p, exclude_keywords):
            continue
        files.append(p)
    return files


def _leaf_matches_stem(leaf: str, stem: str) -> bool:
    norm_leaf = normalize_cn(leaf)
    norm_stem = normalize_cn(stem)
    if not norm_leaf or not norm_stem:
        return False
    pos = norm_stem.find(norm_leaf)
    while pos != -1:
        end_pos = pos + len(norm_leaf)
        # Prevent '十' from matching prefix of '十一', '二十' from '二十一', etc.
        if norm_leaf and norm_leaf[-1] in CN_NUM_CHARS and end_pos < len(norm_stem) and norm_stem[end_pos] in CN_NUM_CHARS:
            pos = norm_stem.find(norm_leaf, pos + 1)
            continue
        return True
    return False


def match_title_to_index_rels(title: str, lib_index: LibraryIndex) -> List[str]:
    """
    Match `title` against indexed library files using both file stems AND header paragraphs inside each .docx.
    Returns ordered list of candidate `rel_path` strings (empty list if unmatched).
    """
    clean_title = (title or "").strip().strip("《》")
    if not clean_title:
        return []

    parts = [p.strip().strip("《》") for p in re.split(r"[・·]", clean_title) if p.strip()]
    leaf = parts[-1] if parts else clean_title

    sub_leaf_m = re.match(r"^附篇[一二三四五六七八九十百零]+[\s\u3000]+(.+)$", leaf)
    leaf_variants = [leaf]
    if sub_leaf_m:
        leaf_variants.append(sub_leaf_m.group(1).strip())
    if clean_title not in leaf_variants:
        leaf_variants.append(clean_title)

    all_rels = list(lib_index.files_map.keys())
    pool = all_rels
    if len(parts) >= 2:
        for qual in parts[:-1]:
            q_norm = normalize_cn(qual)
            synonyms = [q_norm]
            if "基督起初的发表" in q_norm:
                synonyms.append("起初")
            elif "神向全宇的说话" in q_norm:
                synonyms.append("全宇")
            elif "对神奥秘的揭示" in q_norm:
                synonyms.append("揭示")
            filtered = [
                rel_p for rel_p in pool
                if any(syn in normalize_cn(rel_p) for syn in synonyms)
            ]
            if filtered:
                pool = filtered

    def _search_pool(cand_pool: List[str]) -> List[str]:
        matched = []
        for lv in leaf_variants:
            for rel_p in cand_pool:
                f_info = lib_index.files_map[rel_p]
                titles = f_info.get("titles") or [Path(rel_p).stem]
                if any(_leaf_matches_stem(lv, t_cand) for t_cand in titles):
                    if rel_p not in matched:
                        matched.append(rel_p)
            if matched:
                break
        return matched

    hits = _search_pool(pool)
    if not hits and pool is not all_rels:
        hits = _search_pool(all_rels)

    hits.sort(
        key=lambda rp: (
            0 if "零散" not in Path(rp).name else 1,
            0 if "/" in rp.replace("\\", "/") else 1,
            len(Path(rp).stem),
            -lib_index.get_file_mtime_ns(rp),
        )
    )
    return hits


def match_library_file(title: str, lib_files: list, first_row_cn: str = "", src_xml_cache: dict = None):
    """Legacy-compatible file matcher."""
    if not title or not title.strip():
        return None
    clean_title = title.strip().strip("《》")
    parts = [p.strip().strip("《》") for p in re.split(r"[・·]", clean_title) if p.strip()]
    leaf = parts[-1] if parts else clean_title

    sub_leaf_m = re.match(r"^附篇[一二三四五六七八九十百零]+[\s\u3000]+(.+)$", leaf)
    leaf_variants = [leaf]
    if sub_leaf_m:
        leaf_variants.append(sub_leaf_m.group(1).strip())

    pool = lib_files
    if len(parts) >= 2:
        for qual in parts[:-1]:
            q_norm = normalize_cn(qual)
            synonyms = [q_norm]
            if "基督起初的发表" in q_norm:
                synonyms.append("起初")
            elif "神向全宇的说话" in q_norm:
                synonyms.append("全宇")
            elif "对神奥秘的揭示" in q_norm:
                synonyms.append("揭示")
            filtered = [p for p in pool if any(syn in normalize_cn(str(p)) for syn in synonyms)]
            if filtered:
                pool = filtered

    hits = []
    for lv in leaf_variants:
        hits = [p for p in pool if _leaf_matches_stem(lv, p.stem)]
        if hits:
            break
    if not hits and pool is not lib_files:
        for lv in leaf_variants:
            hits = [p for p in lib_files if _leaf_matches_stem(lv, p.stem)]
            if hits:
                break

    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        hits.sort(key=lambda p: len(p.stem))
        if first_row_cn and src_xml_cache is not None:
            best_f = None
            best_sc = -1.0
            for cand in hits:
                if cand not in src_xml_cache:
                    s_root, _, _ = load_docx_xml(cand)
                    src_xml_cache[cand] = s_root
                _, s_tcs, sc = find_matching_source_row(first_row_cn, src_xml_cache[cand])
                if s_tcs is not None and sc > best_sc:
                    best_sc = sc
                    best_f = cand
                if best_sc == 1.0:
                    break
            if best_f is not None:
                return best_f
        return hits[0]
    return None


def find_matching_source_row(inp_cn: str, src_root):
    """Legacy XML row matcher retained for backward compatibility."""
    inp_norm = normalize_cn(inp_cn)
    best_score = 0.0
    best_row = None
    best_idx = -1

    all_rows = src_root.findall(".//w:tbl/w:tr", NS)
    for idx, tr in enumerate(all_rows):
        tcs = tr.findall("w:tc", NS)
        if len(tcs) < 3:
            continue
        src_cn = get_cell_plain_text(tcs[0])
        src_norm = normalize_cn(src_cn)
        if not src_norm:
            continue
        if src_norm == inp_norm:
            return idx, tcs, 1.0
        if inp_norm in src_norm or src_norm in inp_norm:
            score = min(len(inp_norm), len(src_norm)) / max(len(inp_norm), len(src_norm))
            if score > best_score:
                best_score = score
                best_row = tcs
                best_idx = idx
        else:
            if abs(len(src_norm) - len(inp_norm)) / max(1, len(inp_norm)) < 0.35:
                score = difflib.SequenceMatcher(None, inp_norm, src_norm).ratio()
                if score > best_score:
                    best_score = score
                    best_row = tcs
                    best_idx = idx

    if best_score >= 0.75:
        return best_idx, best_row, round(best_score, 4)
    return -1, None, 0.0


def _has_visual_color_on_props(prop_el: Optional[ET.Element]) -> bool:
    """Return True if <w:rPr>, <w:pPr>, or <w:tcPr> has non-white shading, highlight, or non-black font color."""
    if prop_el is None:
        return False
    shd = prop_el.find("w:shd", NS)
    if shd is not None:
        fill = (shd.attrib.get(f"{W}fill") or "").strip().lower()
        val = (shd.attrib.get(f"{W}val") or "").strip().lower()
        col = (shd.attrib.get(f"{W}color") or "").strip().lower()
        if fill not in ("", "auto", "ffffff", "none"):
            return True
        if val not in ("", "clear", "nil") and col not in ("", "auto", "ffffff", "none"):
            return True

    hl = prop_el.find("w:highlight", NS)
    if hl is not None:
        hval = (hl.attrib.get(f"{W}val") or "").strip().lower()
        if hval not in ("", "none", "white"):
            return True

    col_el = prop_el.find("w:color", NS)
    if col_el is not None:
        cval = (col_el.attrib.get(f"{W}val") or "").strip().lower()
        theme = (col_el.attrib.get(f"{W}themeColor") or "").strip().lower()
        if cval not in ("", "auto", "000000", "black", "ffffff"):
            return True
        if theme and theme not in ("text1", "dark1", "background1", "light1"):
            return True
    return False


def extract_colored_segments(tc: ET.Element) -> List[str]:
    """
    Extract visually colored text segments (`有颜色的句子部分`) from a table cell `tc`:
    runs, paragraphs, or cells with non-white `w:shd`, `w:highlight`, or non-black/non-auto `w:color`.
    """
    if tc is None:
        return []

    tc_colored = _has_visual_color_on_props(tc.find("w:tcPr", NS))
    char_list: List[str] = []
    flag_list: List[bool] = []

    for p_i, p in enumerate(tc.findall("w:p", NS)):
        if p_i > 0:
            char_list.append("\n")
            flag_list.append(False)
        pPr = p.find("w:pPr", NS)
        p_colored = _has_visual_color_on_props(pPr) or (
            pPr is not None and _has_visual_color_on_props(pPr.find("w:rPr", NS))
        )
        for r in p.findall(".//w:r", NS):
            # Ignore deleted track-change runs if any exist in input
            txt = "".join(t.text or "" for t in r.findall("w:t", NS))
            if not txt:
                continue
            rPr = r.find("w:rPr", NS)
            is_col = p_colored or _has_visual_color_on_props(rPr)
            for ch in txt:
                char_list.append(ch)
                flag_list.append(is_col)

    full_txt = "".join(char_list)
    if not full_txt.strip():
        return []

    segments: List[str] = []
    if any(flag_list):
        n = len(char_list)
        i = 0
        while i < n:
            if flag_list[i]:
                j = i + 1
                # Bridge tiny 1-2 char uncolored punctuation/spaces between colored runs in the same sentence
                while j < n:
                    if flag_list[j]:
                        j += 1
                    elif (
                        j + 1 < n
                        and flag_list[j + 1]
                        and char_list[j] not in "\n。？！.!?"
                        and char_list[j].strip() in ("", "，", ",", "、", "“", "”", '"', "'", "’")
                    ):
                        j += 1
                    else:
                        break
                seg = "".join(char_list[i:j]).strip()
                if seg:
                    segments.append(seg)
                    # If the colored run is a short phrase inside a Chinese clause, also include its enclosing sentence
                    seg_loose = normalize_cn_loose(seg)
                    if 2 <= len(seg_loose) < 12:
                        s_bound = i
                        while s_bound > 0 and char_list[s_bound - 1] not in "。？！!?\n；;":
                            s_bound -= 1
                        e_bound = j
                        while e_bound < n and char_list[e_bound] not in "。？！!?\n；;":
                            e_bound += 1
                        if e_bound < n and char_list[e_bound] in "。？！!?；;":
                            e_bound += 1
                        enclosing = "".join(char_list[s_bound:e_bound]).strip()
                        if enclosing and enclosing != seg:
                            segments.append(enclosing)
                i = j
            else:
                i += 1
    elif tc_colored:
        segments.append(full_txt.strip())

    # Deduplicate preserving order, preferring longer informative segments first
    dedup: List[str] = []
    seen = set()
    for s in sorted(segments, key=lambda x: len(normalize_cn_loose(x)), reverse=True):
        key = normalize_cn(s)
        if key and key not in seen:
            seen.add(key)
            dedup.append(s)
    return dedup


def compute_en_overlap_score(inp_en: str, cand_en: str, colored_en_segs: Optional[List[str]] = None) -> float:
    """
    Stage 5 verification signal: compute English lexical + 3-gram phrase overlap between input Col 2 and library Col 2.
    Returns score in [0.0, 1.0] (returns 0.0 when input has English words and library Col 2 is empty;
    returns 0.5 neutral only when input has no English words, e.g. 2-col Korean mode).
    """
    inp_words = [m.group(0).lower() for m in _EN_WORD_RE.finditer(inp_en or "") if len(m.group(0)) >= 2]
    lib_words = [m.group(0).lower() for m in _EN_WORD_RE.finditer(cand_en or "") if len(m.group(0)) >= 2]
    if not inp_words:
        return 0.5
    if not lib_words:
        return 0.0

    inp_set = set(inp_words)
    lib_set = set(lib_words)
    word_containment = len(inp_set & lib_set) / max(1, min(len(inp_set), len(lib_set)))

    inp_cw = {w for w in inp_set if len(w) >= 4 and w not in _EN_STOPWORDS}
    lib_cw = {w for w in lib_set if len(w) >= 4 and w not in _EN_STOPWORDS}
    cw_containment = (
        len(inp_cw & lib_cw) / max(1, min(len(inp_cw), len(lib_cw)))
        if (inp_cw and lib_cw)
        else word_containment
    )

    inp_3g = {tuple(inp_words[i : i + 3]) for i in range(max(0, len(inp_words) - 2))}
    lib_3g = {tuple(lib_words[i : i + 3]) for i in range(max(0, len(lib_words) - 2))}
    trigram_hits = len(inp_3g & lib_3g)
    trigram_score = min(1.0, trigram_hits / max(1.0, min(4.0, len(inp_3g) * 0.35))) if inp_3g and lib_3g else 0.0

    col_bonus = 0.0
    if colored_en_segs:
        for cseg in colored_en_segs[:3]:
            cw = {
                m.group(0).lower()
                for m in _EN_WORD_RE.finditer(cseg)
                if len(m.group(0)) >= 4 and m.group(0).lower() not in _EN_STOPWORDS
            }
            if len(cw) >= 2:
                ov = len(cw & lib_cw) / len(cw)
                if ov > col_bonus:
                    col_bonus = ov

    return min(1.0, max(word_containment * 0.75, cw_containment, trigram_score * 0.9, col_bonus * 0.85))


def _is_heading_like_cn(inp_cn: str) -> bool:
    """Return True if `inp_cn` is a short standalone heading / subheading / principle / date line without prose sentence punctuation."""
    s = (inp_cn or "").strip()
    if not s:
        return False
    if any(ch in s for ch in "。？！!?"):
        return False
    return len(normalize_cn(s)) <= 55


def _candidate_respects_heading_guard(
    inp_cn: str,
    inp_en: str,
    cand_cn_norm: str,
    cand_en: str,
    bilingual_2col: bool = False,
) -> bool:
    """Prevent short standalone headings/subheadings (e.g. `放下对道成肉身的观念想象`) from matching long body paragraphs."""
    if not _is_heading_like_cn(inp_cn):
        return True
    inp_norm = normalize_cn(inp_cn)
    if len(cand_cn_norm) > max(int(len(inp_norm) * 2.2) + 15, 68):
        return False
    if not bilingual_2col:
        inp_words = [m.group(0) for m in _EN_WORD_RE.finditer(inp_en or "") if len(m.group(0)) >= 2]
        lib_words = [m.group(0) for m in _EN_WORD_RE.finditer(cand_en or "") if len(m.group(0)) >= 2]
        if inp_words and len(lib_words) > max(int(len(inp_words) * 2.5) + 15, 50):
            return False
    return True


def check_col2_en_compatibility(
    inp_en: str,
    cand_en: str,
    colored_en_segs: Optional[List[str]] = None,
    is_exact_cn: bool = False,
    bilingual_2col: bool = False,
) -> Tuple[bool, str]:
    """
    Strictly verify that a candidate library row's Column 2 English actually corresponds to `inp_en`
    in 3-column mode (`bilingual_2col=False`), preventing false matches driven purely by partial/similar Chinese.
    Returns `(is_compatible, reject_reason)`.
    """
    if bilingual_2col:
        return True, ""

    inp_clean = (inp_en or "").strip()
    cand_clean = (cand_en or "").strip()
    inp_words = [m.group(0).lower() for m in _EN_WORD_RE.finditer(inp_clean) if len(m.group(0)) >= 2]
    lib_words = [m.group(0).lower() for m in _EN_WORD_RE.finditer(cand_clean) if len(m.group(0)) >= 2]

    if not cand_clean or (inp_words and not lib_words):
        return False, "总库第 2 列英文为空"

    if len(inp_words) >= 6:
        esc = compute_en_overlap_score(inp_clean, cand_clean, colored_en_segs)
        inp_cw = {w for w in inp_words if len(w) >= 4 and w not in _EN_STOPWORDS}
        lib_cw = {w for w in lib_words if len(w) >= 4 and w not in _EN_STOPWORDS}
        shared_cw = len(inp_cw & lib_cw)

        if esc < 0.12 and shared_cw == 0:
            return False, "总库第 2 列英文未找到匹配内容"
        if not is_exact_cn:
            if esc < 0.12:
                return False, "总库第 2 列英文未找到匹配内容"
            if len(inp_cw) >= 3 and len(lib_cw) >= 3 and shared_cw == 0 and esc < 0.22:
                return False, "总库第 2 列英文未找到匹配内容"
            if len(inp_words) >= 16 and len(lib_words) < max(4, int(len(inp_words) * 0.16)):
                return False, "总库第 2 列英文内容残缺不匹配"

    return True, ""


def best_local_cn_similarity(needle: str, haystack: str) -> float:
    """
    Compute best local substring similarity of `needle` inside `haystack` (on loose CJK/alnum text),
    returning [0.0, 1.0]. Fast O(N) substring / 3-gram window locating followed by bounded SequenceMatcher.
    """
    q = normalize_cn_loose(needle)
    h = normalize_cn_loose(haystack)
    if not q or not h:
        return 0.0
    if q in h:
        return 1.0
    if h in q:
        return len(h) / len(q)

    lq = len(q)
    lh = len(h)
    if lh <= int(lq * 1.35) + 12:
        sm = difflib.SequenceMatcher(None, q, h, autojunk=False)
        matched = sum(blk.size for blk in sm.get_matching_blocks())
        return matched / lq

    # Locate top candidate windows in `h` via 3-gram density
    win_len = min(lh, int(lq * 1.25) + 8)
    step = max(1, lq // 4)
    q_grams = {q[i : i + 3] for i in range(max(0, lq - 2))}
    best_starts = [0]
    if q_grams:
        scored_wins = []
        pos = 0
        while pos < lh:
            sub = h[pos : pos + win_len]
            hits = sum(1 for g in q_grams if g in sub)
            scored_wins.append((hits, pos))
            if pos + win_len >= lh:
                break
            pos += step
        scored_wins.sort(key=lambda x: x[0], reverse=True)
        if scored_wins and scored_wins[0][0] == 0:
            return 0.0
        best_starts = [p for _, p in scored_wins[:2]]

    best_sim = 0.0
    for st in best_starts:
        sub = h[st : st + win_len]
        sm = difflib.SequenceMatcher(None, q, sub, autojunk=False)
        matched = sum(blk.size for blk in sm.get_matching_blocks())
        sim = matched / lq
        if sim > best_sim:
            best_sim = sim
            if best_sim >= 0.98:
                break
    return best_sim


def _iter_scope_rows(lib_index: LibraryIndex, allowed_rels: Optional[Set[str]]) -> List[dict]:
    if allowed_rels is None:
        return lib_index.rows
    out = []
    for rp in allowed_rels:
        out.extend(lib_index.rows_by_rel.get(rp, ()))
    return out


def _search_stages_2_to_5(
    inp_cn: str,
    inp_en: str,
    colored_cn_segs: List[str],
    colored_en_segs: List[str],
    lib_index: LibraryIndex,
    allowed_rels: Optional[Set[str]] = None,
    bilingual_2col: bool = False,
) -> Tuple[Optional[dict], float, str, str]:
    """
    Execute Stages 2 -> 3 -> 4 + Stage 5 Candidate Verification within `allowed_rels` (or full library when None).
    Returns `(matched_row_dict_or_None, confidence, stage_label, reject_reason_if_unmatched)`.
    """
    inp_norm = normalize_cn(inp_cn)
    inp_loose = normalize_cn_loose(inp_cn)
    if not inp_norm or not inp_loose:
        return None, 0.0, "", ""

    scope_rows = _iter_scope_rows(lib_index, allowed_rels)
    if not scope_rows:
        return None, 0.0, "", ""

    en_reject_reason = ""

    def _en_sc(cand_row: dict) -> float:
        if bilingual_2col:
            return 0.5
        return compute_en_overlap_score(inp_en, cand_row.get("en_plain", ""), colored_en_segs)

    def _en_ok(cand_row: dict, is_exact_cn: bool = False) -> bool:
        nonlocal en_reject_reason
        if not _candidate_respects_heading_guard(
            inp_cn=inp_cn,
            inp_en=inp_en,
            cand_cn_norm=cand_row.get("cn_norm", ""),
            cand_en=cand_row.get("en_plain", ""),
            bilingual_2col=bilingual_2col,
        ):
            return False
        ok, rsn = check_col2_en_compatibility(
            inp_en=inp_en,
            cand_en=cand_row.get("en_plain", ""),
            colored_en_segs=colored_en_segs,
            is_exact_cn=is_exact_cn,
            bilingual_2col=bilingual_2col,
        )
        if not ok and rsn and not en_reject_reason:
            en_reject_reason = rsn
        return ok

    # ------------------------------------------------------------------
    # STAGE 2A: Exact or Full-Paragraph Col 1 Chinese Match + Stage 5
    # ------------------------------------------------------------------
    raw_exact_hits = [
        r for r in lib_index.exact_cn_map.get(inp_norm, ()) if (allowed_rels is None or r["rel_path"] in allowed_rels)
    ]
    exact_hits = [r for r in raw_exact_hits if _en_ok(r, is_exact_cn=True)]
    if exact_hits:
        if len(exact_hits) == 1 and (len(inp_loose) >= 6 or _en_sc(exact_hits[0]) >= 0.20):
            return exact_hits[0], 1.0, "stage2_full_exact", ""
        if len(inp_loose) >= 15:
            viable_ex = [r for r in exact_hits if _en_sc(r) >= 0.20] or exact_hits
            scored_ex = sorted(
                viable_ex,
                key=lambda r: (1 if r.get("has_col3", True) else 0, lib_index.file_priority_key(r["rel_path"]), _en_sc(r)),
                reverse=True,
            )
        else:
            scored_ex = sorted(
                exact_hits,
                key=lambda r: (1 if r.get("has_col3", True) else 0, round(_en_sc(r), 2), lib_index.file_priority_key(r["rel_path"])),
                reverse=True,
            )
        best_r = scored_ex[0]
        if len(inp_loose) >= 6 or _en_sc(best_r) >= 0.20:
            return best_r, 1.0, "stage2_full_exact", ""

    full_cands = lib_index.retrieve_trigram_candidates(inp_cn, top_k=25, allowed_rels=allowed_rels)
    best_full = None
    best_full_key = None
    best_full_sim = 0.0
    for r in full_cands:
        r_norm = r["cn_norm"]
        if inp_norm in r_norm or r_norm in inp_norm:
            c_sim = min(len(inp_norm), len(r_norm)) / max(1, max(len(inp_norm), len(r_norm)))
        elif abs(len(r_norm) - len(inp_norm)) / max(1, len(inp_norm)) <= 0.42:
            c_sim = difflib.SequenceMatcher(None, inp_norm, r_norm, autojunk=False).ratio()
        else:
            continue
        if c_sim < 0.74:
            continue
        if not _en_ok(r, is_exact_cn=(inp_norm == r_norm)):
            continue
        esc = _en_sc(r)
        if (bilingual_2col and c_sim >= 0.86) or (c_sim >= 0.74 and esc >= 0.12):
            rank = 0.70 * c_sim + 0.30 * esc
            cand_key = (round(rank, 3), 1 if r.get("has_col3", True) else 0, lib_index.file_priority_key(r["rel_path"]), rank)
            if best_full_key is None or cand_key > best_full_key:
                best_full_key = cand_key
                best_full_sim = c_sim
                best_full = r
    if best_full is not None:
        return best_full, round(best_full_sim, 4), "stage2_full_fuzzy", ""

    # ------------------------------------------------------------------
    # STAGE 2B: Opening 1-3 Sentences (`前几句话` Prefix / Fuzzy Anchor) + Stage 5
    # ------------------------------------------------------------------
    cn_sents = split_cn_sentences(inp_cn)
    open_queries: List[str] = []
    for k_cnt in (3, 2, 1):
        if len(cn_sents) >= k_cnt:
            q_s = "".join(cn_sents[:k_cnt])
            if len(normalize_cn_loose(q_s)) >= 10 and q_s not in open_queries:
                open_queries.append(q_s)
    for prefix_len in (60, 32, 18):
        if len(inp_norm) >= prefix_len:
            q_p = inp_norm[:prefix_len]
            if len(normalize_cn_loose(q_p)) >= 10 and q_p not in open_queries:
                open_queries.append(q_p)

    best_open = None
    best_open_rank = 0.0
    best_open_sim = 0.0
    for oq in open_queries:
        oq_loose = normalize_cn_loose(oq)
        oq_len = len(oq_loose)
        cands_map: Dict[Tuple[str, int], dict] = {}
        for r in scope_rows:
            if oq in r["cn_norm"][: max(120, len(oq) * 2)]:
                cands_map[(r["rel_path"], r["row_idx"])] = r
        for r in lib_index.retrieve_trigram_candidates(oq, top_k=20, allowed_rels=allowed_rels):
            cands_map[(r["rel_path"], r["row_idx"])] = r

        for r in cands_map.values():
            head_target = "".join(r.get("opening_sentences") or [])
            head_slice = r["cn_norm"][: max(len(head_target), int(len(oq) * 1.6) + 24)]
            osim = best_local_cn_similarity(oq, head_slice)
            if osim < 0.82:
                continue
            if not _en_ok(r, is_exact_cn=False):
                continue
            esc = _en_sc(r)
            if esc >= 0.12 or (bilingual_2col and oq_len >= 22 and osim >= 0.92):
                rank = 0.62 * osim + 0.38 * esc + min(0.05, oq_len / 1000.0)
                if rank > best_open_rank:
                    best_open_rank = rank
                    best_open_sim = osim
                    best_open = r
        if best_open is not None and best_open_sim >= 0.92 and best_open_rank >= 0.72:
            break
    if best_open is not None:
        return best_open, round(best_open_sim, 4), "stage2_opening", ""

    # ------------------------------------------------------------------
    # STAGE 3: Colored Sentence / Run Parts (`有颜色的句子部分`) + Stage 5
    # ------------------------------------------------------------------
    best_col = None
    best_col_rank = 0.0
    best_col_sim = 0.0

    for cseg in colored_cn_segs:
        c_norm = normalize_cn(cseg)
        c_loose = normalize_cn_loose(cseg)
        clen = len(c_loose)
        if clen < 6:
            continue
        cands_map = {}
        for r in scope_rows:
            if c_norm in r["cn_norm"]:
                cands_map[(r["rel_path"], r["row_idx"])] = r
        for r in lib_index.retrieve_trigram_candidates(cseg, top_k=25, allowed_rels=allowed_rels):
            cands_map[(r["rel_path"], r["row_idx"])] = r

        for r in cands_map.values():
            csim = 1.0 if c_norm in r["cn_norm"] else best_local_cn_similarity(cseg, r["cn_norm"])
            if csim < 0.78:
                continue
            if not _en_ok(r, is_exact_cn=False):
                continue
            esc = _en_sc(r)
            accepted = (
                (clen >= 8 and (esc >= 0.12 or (bilingual_2col and clen >= 16 and csim >= 0.90)))
                or (clen >= 6 and csim >= 0.95 and esc >= 0.25)
            )
            if accepted:
                rank = 0.60 * csim + 0.40 * esc + min(0.06, clen / 800.0)
                if rank > best_col_rank:
                    best_col_rank = rank
                    best_col_sim = csim
                    best_col = r
        if best_col is not None and best_col_sim >= 0.95 and best_col_rank >= 0.72:
            break

    # Secondary Stage 3: If Col 2 had colored English segments while Col 1 had uncolored middle sentences
    if best_col is None and len(cn_sents) >= 3:
        mid_sents = [s for s in cn_sents[1:-1] if len(normalize_cn_loose(s)) >= 12]
        for mseg in sorted(mid_sents, key=len, reverse=True)[:3]:
            mlen = len(normalize_cn_loose(mseg))
            cands_map = {}
            for r in scope_rows:
                if mseg in r["cn_norm"]:
                    cands_map[(r["rel_path"], r["row_idx"])] = r
            for r in lib_index.retrieve_trigram_candidates(mseg, top_k=20, allowed_rels=allowed_rels):
                cands_map[(r["rel_path"], r["row_idx"])] = r
            for r in cands_map.values():
                msim = 1.0 if mseg in r["cn_norm"] else best_local_cn_similarity(mseg, r["cn_norm"])
                if msim < 0.85:
                    continue
                if not _en_ok(r, is_exact_cn=False):
                    continue
                esc = _en_sc(r)
                if esc >= 0.16 or (mlen >= 22 and msim >= 0.95 and esc >= 0.12):
                    rank = 0.58 * msim + 0.42 * esc
                    if rank > best_col_rank:
                        best_col_rank = rank
                        best_col_sim = msim
                        best_col = r

    if best_col is not None:
        return best_col, round(best_col_sim, 4), "stage3_colored", ""

    # ------------------------------------------------------------------
    # STAGE 4: Paragraph Ending (`段落结尾`: Last 1-3 Sentences / Trailing 25-80 Chars) + Stage 5
    # ------------------------------------------------------------------
    close_queries: List[str] = []
    for k_cnt in (3, 2, 1):
        if len(cn_sents) >= k_cnt:
            q_c = "".join(cn_sents[-k_cnt:])
            if len(normalize_cn_loose(q_c)) >= 10 and q_c not in close_queries:
                close_queries.append(q_c)
    for tail_len in (80, 45, 25):
        if len(inp_norm) >= tail_len:
            q_t = inp_norm[-tail_len:]
            if len(normalize_cn_loose(q_t)) >= 10 and q_t not in close_queries:
                close_queries.append(q_t)

    best_close = None
    best_close_rank = 0.0
    best_close_sim = 0.0
    for cq in close_queries:
        cq_loose = normalize_cn_loose(cq)
        cq_len = len(cq_loose)
        cands_map = {}
        for r in scope_rows:
            if r["cn_norm"].endswith(cq) or cq in r["cn_norm"][-max(140, len(cq) * 2) :]:
                cands_map[(r["rel_path"], r["row_idx"])] = r
        for r in lib_index.retrieve_trigram_candidates(cq, top_k=25, allowed_rels=allowed_rels):
            cands_map[(r["rel_path"], r["row_idx"])] = r

        for r in cands_map.values():
            tail_target = "".join(r.get("closing_sentences") or [])
            tail_slice = r["cn_norm"][-max(len(tail_target) + 20, int(len(cq) * 1.6) + 30) :]
            tsim = 1.0 if cq in tail_slice else best_local_cn_similarity(cq, tail_slice)
            if tsim < 0.80:
                continue
            if not _en_ok(r, is_exact_cn=False):
                continue
            esc = _en_sc(r)
            if esc >= 0.12 or (bilingual_2col and cq_len >= 20 and tsim >= 0.90):
                rank = 0.62 * tsim + 0.38 * esc + min(0.05, cq_len / 1000.0)
                if rank > best_close_rank:
                    best_close_rank = rank
                    best_close_sim = tsim
                    best_close = r
        if best_close is not None and best_close_sim >= 0.92 and best_close_rank >= 0.72:
            break

    if best_close is not None:
        return best_close, round(best_close_sim, 4), "stage4_ending", ""

    return None, 0.0, "", en_reject_reason


def search_library_row_5stage(
    cur_title: str,
    tc1: ET.Element,
    tc2: ET.Element,
    inp_cn: str,
    inp_en: str,
    lib_index: LibraryIndex,
    bilingual_2col: bool = False,
    return_reason: bool = False,
):
    """
    5-Stage Cascading Search for a single input row:
      Stage 1: Search inside `cur_title`-matched library file(s) first; automatically fall back to full library!
      Stage 2: Full Col 1 Chinese paragraph + opening 1-3 sentences (`前几句话`).
      Stage 3: Colored sentence/run parts (`有颜色的句子部分`) from Col 1 (and Col 2).
      Stage 4: Paragraph ending (`段落结尾`, last 1-3 Chinese sentences / trailing ~25-80 chars).
      Stage 5: Candidate verification combining Chinese segment similarity with Col 2 English token overlap.
    Never raises on missing/non-standard title or unmatched row.
    """
    colored_cn_segs = extract_colored_segments(tc1)
    colored_en_segs = [] if bilingual_2col else extract_colored_segments(tc2)
    scoped_reason = ""

    title_rels = match_title_to_index_rels(cur_title, lib_index) if cur_title else []
    if title_rels:
        matched_row, conf, stage, scoped_reason = _search_stages_2_to_5(
            inp_cn=inp_cn,
            inp_en=inp_en,
            colored_cn_segs=colored_cn_segs,
            colored_en_segs=colored_en_segs,
            lib_index=lib_index,
            allowed_rels=set(title_rels),
            bilingual_2col=bilingual_2col,
        )
        if matched_row is not None:
            # If the title-matched file has this row with empty Col 3 (`has_col3=False`), check ONLY if another file
            # in the same library already has an EXACT Stage 2A translation (`has_col3=True`); never fall into fuzzy stages!
            if not matched_row.get("has_col3", True):
                inp_norm_chk = normalize_cn(inp_cn)
                other_exact = [
                    r for r in lib_index.exact_cn_map.get(inp_norm_chk, ())
                    if r.get("has_col3", True)
                    and _candidate_respects_heading_guard(inp_cn, inp_en, r.get("cn_norm", ""), r.get("en_plain", ""), bilingual_2col=bilingual_2col)
                    and check_col2_en_compatibility(inp_en, r.get("en_plain", ""), colored_en_segs, is_exact_cn=True, bilingual_2col=bilingual_2col)[0]
                ]
                if other_exact:
                    other_exact.sort(
                        key=lambda r: (lib_index.file_priority_key(r["rel_path"]), compute_en_overlap_score(inp_en, r.get("en_plain", ""), colored_en_segs)),
                        reverse=True,
                    )
                    if len(normalize_cn_loose(inp_cn)) >= 6 or bilingual_2col or compute_en_overlap_score(inp_en, other_exact[0].get("en_plain", ""), colored_en_segs) >= 0.20:
                        if return_reason:
                            return other_exact[0], 1.0, "full_library:stage2_full_exact", ""
                        return other_exact[0], 1.0, "full_library:stage2_full_exact"
            if return_reason:
                return matched_row, conf, f"title_scoped:{stage}", ""
            return matched_row, conf, f"title_scoped:{stage}"

    # Fallback: full-library index search across all files
    matched_row, conf, stage, full_reason = _search_stages_2_to_5(
        inp_cn=inp_cn,
        inp_en=inp_en,
        colored_cn_segs=colored_cn_segs,
        colored_en_segs=colored_en_segs,
        lib_index=lib_index,
        allowed_rels=None,
        bilingual_2col=bilingual_2col,
    )
    if matched_row is not None:
        if return_reason:
            return matched_row, conf, f"full_library:{stage}", ""
        return matched_row, conf, f"full_library:{stage}"

    final_reason = scoped_reason or full_reason or "三语总库未找到对应段落"
    if return_reason:
        return None, 0.0, "", final_reason
    return None, 0.0, ""


def _has_word_lock_file(src_file: Path) -> bool:
    if (src_file.parent / f"~${src_file.name}").exists():
        return True
    if len(src_file.name) >= 8 and src_file.name[:2].isascii():
        if (src_file.parent / f"~${src_file.name[2:]}").exists():
            return True
    return False


def _resolve_live_source_row(
    live_trs: List[ET.Element],
    expected_row_idx: int,
    inp_cn: str,
    inp_en: str,
    matched_cn_norm: str = "",
    bilingual_2col: bool = False,
) -> Tuple[int, Optional[List[ET.Element]]]:
    """
    Re-verify `expected_row_idx` against the live `src_file` XML on disk.
    If the file was edited since indexing (e.g. rows inserted/deleted or Chinese text modified),
    search `live_trs` live so we NEVER extract a shifted, stale, or English-mismatched row!
    """
    inp_norm = normalize_cn(inp_cn)
    min_cols = 2 if bilingual_2col else 3
    tgt_idx = 1 if bilingual_2col else 2

    if 0 <= expected_row_idx < len(live_trs):
        tcs0 = live_trs[expected_row_idx].findall("w:tc", NS)
        if len(tcs0) >= min_cols:
            live_norm0 = normalize_cn(get_cell_plain_text(tcs0[0]))
            live_en0 = "" if bilingual_2col else get_cell_plain_text(tcs0[1])
            has_tgt0 = bool(get_cell_plain_text(tcs0[tgt_idx]).strip())
            if live_norm0 and (bilingual_2col or has_tgt0 or live_en0.strip()):
                en_ok0, _ = check_col2_en_compatibility(
                    inp_en=inp_en,
                    cand_en=live_en0,
                    is_exact_cn=(live_norm0 == inp_norm),
                    bilingual_2col=bilingual_2col,
                )
                guard_ok0 = _candidate_respects_heading_guard(
                    inp_cn=inp_cn,
                    inp_en=inp_en,
                    cand_cn_norm=live_norm0,
                    cand_en=live_en0,
                    bilingual_2col=bilingual_2col,
                )
                if en_ok0 and guard_ok0 and (
                    live_norm0 == inp_norm
                    or (matched_cn_norm and live_norm0 == matched_cn_norm)
                    or best_local_cn_similarity(inp_cn, live_norm0) >= 0.85
                ):
                    return expected_row_idx, tcs0

    # Live fallback search across all rows in src_file
    best_idx = -1
    best_tcs = None
    best_rank = 0.0
    for idx, tr in enumerate(live_trs):
        tcs = tr.findall("w:tc", NS)
        if len(tcs) < min_cols:
            continue
        live_cn = get_cell_plain_text(tcs[0])
        live_norm = normalize_cn(live_cn)
        if not live_norm:
            continue
        has_tgt = bool(get_cell_plain_text(tcs[tgt_idx]).strip())
        live_en = "" if bilingual_2col else get_cell_plain_text(tcs[1])
        if not bilingual_2col and not has_tgt and not live_en.strip():
            continue
        if not _candidate_respects_heading_guard(inp_cn, inp_en, live_norm, live_en, bilingual_2col=bilingual_2col):
            continue
        is_ex_cn = bool(live_norm == inp_norm or (matched_cn_norm and live_norm == matched_cn_norm))
        en_ok, _ = check_col2_en_compatibility(
            inp_en=inp_en,
            cand_en=live_en,
            is_exact_cn=is_ex_cn,
            bilingual_2col=bilingual_2col,
        )
        if not en_ok:
            continue
        if is_ex_cn and has_tgt:
            return idx, tcs
        csim = 1.0 if is_ex_cn else best_local_cn_similarity(inp_cn, live_norm)
        if csim < 0.72:
            continue
        esc = 0.5 if bilingual_2col else compute_en_overlap_score(inp_en, live_en)
        if not bilingual_2col and esc < 0.12 and not is_ex_cn:
            continue
        rank = 0.72 * csim + 0.28 * esc + (0.03 if has_tgt else 0.0)
        if rank > best_rank:
            best_rank = rank
            best_idx = idx
            best_tcs = tcs

    if best_tcs is not None:
        return best_idx, best_tcs
    return -1, None


def main():
    parser = argparse.ArgumentParser(description="Step 1a: Extract library rows and compute sentence diffs.")
    parser.add_argument("--input", required=True, help="Path to 英文底稿.docx")
    parser.add_argument("--library", required=True, help="Path to target language total library directory")
    parser.add_argument("--workdir", required=True, help="Directory to store intermediate JSON manifest")
    parser.add_argument("--lang", default="", help="Optional explicit language code (e.g. FR, PT)")
    parser.add_argument("--source-doc-name", default="", help="Optional original input document display name")
    parser.add_argument(
        "--force-full-diff",
        action="store_true",
        help="Full-article comparison mode: compare every paragraph in full regardless of shading",
    )
    args = parser.parse_args()

    cfg = load_config()
    inp_path = Path(args.input).resolve()
    source_doc_name = (args.source_doc_name or "").strip() or inp_path.name
    lib_dir = Path(args.library).resolve()
    workdir = Path(args.workdir).resolve()
    workdir.mkdir(parents=True, exist_ok=True)

    lib_index = get_library_index(lib_dir, log_fn=print)
    inp_root, _, inp_ns_pairs = load_docx_xml(inp_path)
    inp_comments_root = load_docx_comments_xml(inp_path)

    all_idx_files = [lib_index.resolve_file_path(rp) for rp in list(lib_index.files_map.keys())[:20]]
    prelim_lang = args.lang.strip().upper() or detect_lang_code(lib_dir, all_idx_files, cfg)
    sample_lib_rows = lib_index.rows[:50]
    lib_is_2col = bool(sample_lib_rows) and sum(1 for r in sample_lib_rows if r.get("col_count") == 2) > (len(sample_lib_rows) // 2)
    bilingual_2col = (prelim_lang in ("KO", "KR")) or lib_is_2col

    # Preprocess input: accept Col 1 Chinese track changes, normalize 2-col (Korean) or 3-col + Landscape A4, and merge duplicate rows
    xml_before_preproc = ET.tostring(inp_root, encoding="unicode")
    if bilingual_2col:
        exp_cnt = ensure_two_column_tables_and_landscape(inp_root)
    else:
        exp_cnt = ensure_three_column_tables_and_landscape(inp_root)
    col1_accepted_cnt = 0
    for tr_pre in inp_root.findall(".//w:tbl/w:tr", NS):
        tcs_pre = tr_pre.findall("w:tc", NS)
        if tcs_pre:
            col1_accepted_cnt += accept_all_revisions_in_cell(tcs_pre[0])
    merged_cnt = merge_same_doc_duplicate_rows(inp_root, log_fn=print, comments_root=inp_comments_root)
    preproc_modified = (
        exp_cnt > 0
        or col1_accepted_cnt > 0
        or merged_cnt > 0
        or (ET.tostring(inp_root, encoding="unicode") != xml_before_preproc)
    )

    effective_inp_path = inp_path
    if preproc_modified:
        preproc_path = workdir / "_preprocessed_input.docx"
        save_docx_xml(inp_path, preproc_path, inp_root, inp_ns_pairs, comments_root=inp_comments_root)
        effective_inp_path = preproc_path
        inp_root, _, _ = load_docx_xml(effective_inp_path)
        if exp_cnt > 0:
            if bilingual_2col:
                print(f"📐 已自动将 {exp_cnt} 个表格规范化为中韩两列横向 A4 布局。")
            else:
                print(f"📐 已自动将 {exp_cnt} 个两列表格扩展为三列表格并设为横向 A4 页面。")
        if col1_accepted_cnt > 0:
            print(f"✅ 已自动接受第 1 列中文中的 {col1_accepted_cnt} 处修订痕迹。")

    body = inp_root.find("w:body", NS)

    # Check if ANY shading exists across all tables in input Col 2 (3-col English mode only)
    any_doc_shading = False
    if not bilingual_2col and not args.force_full_diff:
        for tbl in body.findall("w:tbl", NS):
            for tr in tbl.findall("w:tr", NS):
                tcs = tr.findall("w:tc", NS)
                if len(tcs) >= 2:
                    _, fills = extract_char_shading(tcs[1])
                    if any(f is not None for f in fills):
                        any_doc_shading = True
                        break

    cur_title = ""
    tbl_counter = 0
    rows_manifest = []
    skipped_rows = []
    missing_target_count = 0
    matched_lib_paths: List[Path] = []
    live_src_cache: Dict[Path, List[ET.Element]] = {}
    warned_open_files: Set[Path] = set()
    min_cols_req = 2 if bilingual_2col else 3
    tgt_col_idx = 1 if bilingual_2col else 2

    def _strip_chapter_num_prefix(s: str) -> str:
        s0 = re.sub(r"^\s*\d+(?:-\d+)*(?:[\s_]+\d{2,4})?[\s_\u3000]*", "", (s or "").strip())
        return normalize_cn(s0) or normalize_cn(s)

    for body_idx, ch in enumerate(body):
        local = ch.tag.split("}")[-1]
        if local == "p":
            txt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if txt:
                cur_title = txt
        elif local == "tbl":
            # Pass 1: Collect non-blank rows & run 5-stage search + live source verification
            tbl_row_records = []
            for r_idx, tr in enumerate(ch.findall("w:tr", NS)):
                tcs = tr.findall("w:tc", NS)
                if len(tcs) < min_cols_req:
                    continue
                inp_cn = get_cell_plain_text(tcs[0])
                if bilingual_2col:
                    inp_en = ""
                    inp_fills = []
                    if not normalize_cn(inp_cn):
                        continue
                else:
                    inp_en, inp_fills = extract_char_shading(tcs[1])
                    if not normalize_cn(inp_cn) and not inp_en.strip():
                        continue
                    if args.force_full_diff or not any_doc_shading:
                        inp_fills = ["NONE_FULL"] * len(inp_en)

                matched_row, match_conf, match_stage, reject_reason = search_library_row_5stage(
                    cur_title=cur_title,
                    tc1=tcs[0],
                    tc2=tcs[1],
                    inp_cn=inp_cn,
                    inp_en=inp_en,
                    lib_index=lib_index,
                    bilingual_2col=bilingual_2col,
                    return_reason=True,
                )

                src_file: Optional[Path] = None
                s_row_idx: int = -1
                live_tcs: Optional[List[ET.Element]] = None

                if matched_row is not None:
                    cand_src = lib_index.resolve_file_path(matched_row["rel_path"])
                    if cand_src.exists():
                        if cand_src not in warned_open_files:
                            warned_open_files.add(cand_src)
                            if _has_word_lock_file(cand_src):
                                print(
                                    f"⚠️ 检测到总库文件《{cand_src.name}》正在 Word 中打开，若刚作修改请确认已在 Word 中按 Ctrl+S 保存！"
                                )
                        if cand_src not in live_src_cache:
                            s_root_live, _, _ = load_docx_xml(cand_src)
                            live_src_cache[cand_src] = s_root_live.findall(".//w:tbl/w:tr", NS)
                        s_row_idx, live_tcs = _resolve_live_source_row(
                            live_trs=live_src_cache[cand_src],
                            expected_row_idx=int(matched_row["row_idx"]),
                            inp_cn=inp_cn,
                            inp_en=inp_en,
                            matched_cn_norm=matched_row.get("cn_norm", ""),
                            bilingual_2col=bilingual_2col,
                        )
                        if live_tcs is not None:
                            src_file = cand_src

                tbl_row_records.append({
                    "r_idx": r_idx,
                    "tcs": tcs,
                    "inp_cn": inp_cn,
                    "inp_en": inp_en,
                    "inp_fills": inp_fills,
                    "src_file": src_file,
                    "s_row_idx": s_row_idx,
                    "live_tcs": live_tcs,
                    "match_conf": match_conf,
                    "match_stage": match_stage,
                    "reject_reason": reject_reason,
                })

            # Pass 1.5A: Recover Row 0 / Row 1 chapter title from dominant `src_file` if short title (e.g. '后记') missed 5-stage
            dominant_src = next((rec["src_file"] for rec in tbl_row_records if rec["src_file"] is not None), None)
            if dominant_src is None and cur_title:
                t_rels_fb = match_title_to_index_rels(cur_title, lib_index)
                if t_rels_fb:
                    cand_dom = lib_index.resolve_file_path(t_rels_fb[0])
                    if cand_dom.exists():
                        if cand_dom not in live_src_cache:
                            s_r_dom, _, _ = load_docx_xml(cand_dom)
                            live_src_cache[cand_dom] = s_r_dom.findall(".//w:tbl/w:tr", NS)
                        dominant_src = cand_dom

            if dominant_src is not None and dominant_src in live_src_cache:
                dom_trs = live_src_cache[dominant_src]
                for rec in tbl_row_records:
                    if rec["live_tcs"] is None and rec["r_idx"] in (0, 1) and rec["r_idx"] < len(dom_trs):
                        raw_c0 = rec["inp_cn"].strip()
                        if len(raw_c0) <= 60 and "。" not in raw_c0:
                            s_tcs_r0 = dom_trs[rec["r_idx"]].findall("w:tc", NS)
                            if len(s_tcs_r0) >= min_cols_req:
                                ic_core = _strip_chapter_num_prefix(raw_c0)
                                sc_core = _strip_chapter_num_prefix(get_cell_plain_text(s_tcs_r0[0]))
                                same_app = (rec["r_idx"] == 0 and ic_core.startswith("附篇") and sc_core.startswith("附篇"))
                                if ic_core and sc_core and (ic_core == sc_core or ic_core in sc_core or sc_core in ic_core or same_app):
                                    rec["src_file"] = dominant_src
                                    rec["s_row_idx"] = rec["r_idx"]
                                    rec["live_tcs"] = s_tcs_r0
                                    rec["match_conf"] = 1.0
                                    rec["match_stage"] = "chapter_title_row0"

            # Pass 1.5B: Anti-stealing guard — prevent newly added short rows from stealing a library row
            # that another row in the same table already matched as a full paragraph (`stage2_full_exact` / `stage2_full_fuzzy`)!
            claimed_full_src_rows: Set[Tuple[Path, int]] = set()
            for rec in tbl_row_records:
                if rec["live_tcs"] is not None and rec["src_file"] is not None:
                    st_lbl = rec["match_stage"] or ""
                    if "stage2_full_exact" in st_lbl or "stage2_full_fuzzy" in st_lbl or st_lbl == "chapter_title_row0":
                        claimed_full_src_rows.add((rec["src_file"], rec["s_row_idx"]))

            for rec in tbl_row_records:
                if rec["live_tcs"] is not None and rec["src_file"] is not None:
                    st_lbl = rec["match_stage"] or ""
                    is_full_m = ("stage2_full_exact" in st_lbl or "stage2_full_fuzzy" in st_lbl or st_lbl == "chapter_title_row0")
                    if not is_full_m and (rec["src_file"], rec["s_row_idx"]) in claimed_full_src_rows:
                        inp_len = len(normalize_cn(rec["inp_cn"]))
                        src_len = len(normalize_cn(get_cell_plain_text(rec["live_tcs"][0])))
                        if _is_heading_like_cn(rec["inp_cn"]) or inp_len < int(src_len * 0.55):
                            rec["src_file"] = None
                            rec["s_row_idx"] = -1
                            rec["live_tcs"] = None
                            rec["match_conf"] = 0.0
                            rec["match_stage"] = ""

            # Pass 2: Build diff regions (or full-cell cyan RV when target language is missing / row is newly added)
            for rec in tbl_row_records:
                r_idx = rec["r_idx"]
                tcs = rec["tcs"]
                inp_cn = rec["inp_cn"]
                inp_en = rec["inp_en"]
                inp_fills = rec["inp_fills"]
                src_file = rec["src_file"]
                s_row_idx = rec["s_row_idx"]
                live_tcs = rec["live_tcs"]
                match_conf = rec["match_conf"]
                match_stage = rec["match_stage"]

                if src_file is not None and src_file not in matched_lib_paths:
                    matched_lib_paths.append(src_file)

                has_live_target = (live_tcs is not None) and bool(get_cell_plain_text(live_tcs[tgt_col_idx]).strip())

                if not has_live_target:
                    # Either row exists in trilingual file with empty Col 3, OR row is absent from trilingual file:
                    # Retain Col 1 & Col 2; in scattered shaded mode mark ONLY shaded English as cyan (`RV`),
                    # unless the whole cell or a non-shaded doc/Col-1-shaded row is targeted.
                    missing_target_count += 1
                    tc_diff_inp = tcs[0] if bilingual_2col else tcs[1]
                    inp_diff_exact, inp_diff_styles = extract_cell_char_inline_styles(tc_diff_inp)

                    mt_regions = []
                    total_rv_w_mt = 0
                    partial_shaded_mt = False
                    if (not bilingual_2col) and any_doc_shading and (not args.force_full_diff):
                        tok_pat_mt = (
                            re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]|[A-Za-z0-9]+|[^\s\u3400-\u4dbf\u4e00-\u9fff]")
                            if re.search(r"[\u3400-\u4dbf\u4e00-\u9fff]", inp_diff_exact)
                            else re.compile(r"\S+")
                        )
                        mt_matches = list(tok_pat_mt.finditer(inp_diff_exact))
                        n_fills = len(inp_fills)
                        mt_w_fills = [
                            (inp_fills[m.start()] if m.start() < n_fills else None)
                            for m in mt_matches
                        ]
                        has_any_shd_c2 = any(f is not None for f in mt_w_fills)
                        has_any_unshd_c2 = any(f is None for f in mt_w_fills)
                        if has_any_shd_c2 and has_any_unshd_c2:
                            partial_shaded_mt = True
                            runs_mt = []
                            cur_f_mt = mt_w_fills[0]
                            st_j_mt = 0
                            for j_mt in range(1, len(mt_w_fills)):
                                if (mt_w_fills[j_mt] is not None) != (cur_f_mt is not None):
                                    runs_mt.append((cur_f_mt, st_j_mt, j_mt))
                                    cur_f_mt = mt_w_fills[j_mt]
                                    st_j_mt = j_mt
                            runs_mt.append((cur_f_mt, st_j_mt, len(mt_w_fills)))
                            for r_idx_mt, (fv_mt, j1_mt, j2_mt) in enumerate(runs_mt):
                                c1_mt = 0 if r_idx_mt == 0 else mt_matches[j1_mt].start()
                                c2_mt = len(inp_diff_exact) if r_idx_mt == len(runs_mt) - 1 else mt_matches[j2_mt].start()
                                seg_txt = inp_diff_exact[c1_mt:c2_mt]
                                seg_st = inp_diff_styles[c1_mt:c2_mt]
                                if fv_mt is None:
                                    unq_mt = {
                                        "region_idx": r_idx_mt,
                                        "is_quoted": False,
                                        "fill_hex": None,
                                        "src_text": seg_txt,
                                    }
                                    st_spans_mt = encode_inline_style_spans(seg_st)
                                    if st_spans_mt:
                                        unq_mt["style_spans"] = st_spans_mt
                                    mt_regions.append(unq_mt)
                                else:
                                    w_sub = count_msword_en_words(seg_txt)
                                    total_rv_w_mt += w_sub
                                    ops_sub = [("eq", seg_txt)]
                                    op_st_sub = extract_ops_inline_styles(
                                        ops_sub, seg_txt, seg_st, seg_txt, seg_st
                                    )
                                    s_sub = {
                                        "sent_id": f"T{tbl_counter}_R{r_idx}_G{r_idx_mt}_S0",
                                        "suggested_action": "cyan",
                                        "force_rv_missing_target": True,
                                        "has_edit": False,
                                        "is_cn": False,
                                        "change_ratio": 1.0,
                                        "edit_hunks": 1,
                                        "del_words": 0,
                                        "ins_words": w_sub,
                                        "eq_words": 0,
                                        "new_words": w_sub,
                                        "new_text": seg_txt,
                                        "diff_preview": f"[缺外文待补翻] {seg_txt.strip()[:80]}",
                                        "ops": ops_sub,
                                    }
                                    if any(op_st_sub):
                                        s_sub["op_styles"] = op_st_sub
                                    mt_regions.append({
                                        "region_idx": r_idx_mt,
                                        "is_quoted": True,
                                        "fill_hex": fv_mt,
                                        "sentences": [s_sub],
                                    })
                        elif not has_any_shd_c2:
                            # Neither Col 2 has shading; check if Col 1 Chinese was shaded by editor
                            c1_txt_chk, c1_fills_chk = extract_char_shading(tcs[0])
                            has_c1_shd = any(
                                (c1_fills_chk[k] is not None)
                                for k, ch_chk in enumerate(c1_txt_chk)
                                if not ch_chk.isspace()
                            )
                            if not has_c1_shd:
                                unq_all = {
                                    "region_idx": 0,
                                    "is_quoted": False,
                                    "fill_hex": None,
                                    "src_text": inp_diff_exact,
                                }
                                st_spans_all = encode_inline_style_spans(inp_diff_styles)
                                if st_spans_all:
                                    unq_all["style_spans"] = st_spans_all
                                mt_regions.append(unq_all)

                    if not mt_regions:
                        ops_mt = [("eq", inp_diff_exact)]
                        op_styles_mt = extract_ops_inline_styles(
                            ops_mt, inp_diff_exact, inp_diff_styles, inp_diff_exact, inp_diff_styles
                        )
                        w_cnt = (
                            count_msword_cn_units(inp_diff_exact)
                            if bilingual_2col
                            else count_msword_en_words(inp_diff_exact)
                        )
                        total_rv_w_mt = w_cnt
                        s_entry_mt = {
                            "sent_id": f"T{tbl_counter}_R{r_idx}_G0_S0",
                            "suggested_action": "cyan",
                            "force_rv_missing_target": True,
                            "has_edit": False,
                            "is_cn": bool(bilingual_2col),
                            "change_ratio": 1.0,
                            "edit_hunks": 1,
                            "del_words": 0,
                            "ins_words": w_cnt,
                            "eq_words": 0,
                            "new_words": w_cnt,
                            "new_text": inp_diff_exact,
                            "diff_preview": f"[缺外文待补翻] {inp_diff_exact.strip()[:80]}",
                            "ops": ops_mt,
                        }
                        if any(op_styles_mt):
                            s_entry_mt["op_styles"] = op_styles_mt
                        shd_full = next((f for f in inp_fills if f is not None and f != "NONE_FULL"), None) if not bilingual_2col else None
                        mt_regions.append({
                            "region_idx": 0,
                            "is_quoted": True,
                            "fill_hex": shd_full,
                            "sentences": [s_entry_mt],
                        })

                    miss_kind = "三语稿缺第3列目标语言" if live_tcs is not None else "三语稿无此行（新增待翻）"
                    cn_prev = normalize_cn(inp_cn)[:60]
                    hl_mode_lbl = (
                        "保留原文（无底色标题/段落，0 词）"
                        if total_rv_w_mt == 0
                        else f"按底色局部标青计入 RV（{total_rv_w_mt} 词）"
                        if partial_shaded_mt
                        else f"整格标青计入 RV（{total_rv_w_mt} 词）"
                    )
                    print(f"ℹ️ [{miss_kind}] 表格 {tbl_counter + 1} 第 {r_idx + 1} 行已保留中英并{hl_mode_lbl}: {cn_prev}")
                    rows_manifest.append({
                        "tbl_idx": tbl_counter,
                        "body_idx": body_idx,
                        "row_idx": r_idx,
                        "article_title": cur_title,
                        "source_file": str(src_file) if (live_tcs is not None and src_file is not None) else "",
                        "source_row_idx": s_row_idx if live_tcs is not None else -1,
                        "match_confidence": match_conf if live_tcs is not None else 0.0,
                        "match_stage": f"{match_stage}:empty_col3" if live_tcs is not None else "missing_in_library",
                        "missing_target": True,
                        "col3_preview": "",
                        "regions": mt_regions,
                    })
                    continue

                if bilingual_2col:
                    inp_cn_exact, inp_cn_styles = extract_cell_char_inline_styles(tcs[0])
                    src_cn_exact, src_cn_styles = extract_cell_char_inline_styles(live_tcs[0])
                    col3_preview = get_cell_plain_text(live_tcs[1])[:120]
                    ops = diff_cn_tokens(src_cn_exact, inp_cn_exact)
                    all_op_styles = extract_ops_inline_styles(
                        ops, src_cn_exact, src_cn_styles, inp_cn_exact, inp_cn_styles
                    )
                    sent_op_lists = segment_cn_diff_into_sentences(ops)
                    sent_items = []
                    op_cursor = 0
                    for s_i, s_ops in enumerate(sent_op_lists):
                        s_op_styles = all_op_styles[op_cursor : op_cursor + len(s_ops)]
                        op_cursor += len(s_ops)
                        stats = cn_sentence_unit_stats(s_ops)
                        sent_id = f"T{tbl_counter}_R{r_idx}_G0_S{s_i}"
                        if not stats["has_edit"]:
                            suggested = "none"
                        elif is_strict_rv_cn_sentence(stats):
                            suggested = "cyan"
                        else:
                            suggested = "yellow"
                        s_entry = {
                            "sent_id": sent_id,
                            "suggested_action": suggested,
                            **stats,
                            "ops": s_ops,
                        }
                        if any(s_op_styles):
                            s_entry["op_styles"] = s_op_styles
                        sent_items.append(s_entry)

                    init_acts = [si["suggested_action"] for si in sent_items]
                    prom_acts = promote_dense_cn_sentence_runs_to_cyan(sent_items, init_acts)
                    if should_promote_cn_region_to_cyan(sent_items, prom_acts):
                        prom_acts = ["cyan" if si["has_edit"] or len(sent_items) >= 2 else si["suggested_action"] for si in sent_items]
                        if all(a in ("cyan", "none") for a in prom_acts) and any(a == "cyan" for a in prom_acts):
                            prom_acts = ["cyan"] * len(sent_items)
                    for si, pa in zip(sent_items, prom_acts):
                        si["suggested_action"] = pa

                    region_entries = [{
                        "region_idx": 0,
                        "is_quoted": True,
                        "fill_hex": None,
                        "sentences": sent_items,
                    }]
                else:
                    _, inp_styles = extract_cell_char_inline_styles(tcs[1])
                    pre_pron_spans = extract_preexisting_pronoun_tag_spans(tcs[1])
                    src_en, src_styles = extract_cell_char_inline_styles(live_tcs[1])
                    col3_preview = get_cell_plain_text(live_tcs[2])[:120]

                    bilingual_2col_bw = []
                    # (boundary_warnings populated below for 3-col shaded regions)
                    regions, row_boundary_warnings = split_into_bg_regions_with_offsets(
                        src_en, inp_en, inp_fills, return_boundary_warnings=True
                    )
                    region_entries = []
                    for reg_idx, (fill_hex, s_c1, s_c2, t_c1, t_c2) in enumerate(regions):
                        src_seg = src_en[s_c1:s_c2]
                        inp_seg = inp_en[t_c1:t_c2]
                        s_st_slice = src_styles[s_c1:s_c2]
                        i_st_slice = inp_styles[t_c1:t_c2]
                        if fill_hex is None:
                            unq_entry = {
                                "region_idx": reg_idx,
                                "is_quoted": False,
                                "fill_hex": None,
                                "src_text": src_seg,
                            }
                            st_spans = project_unquoted_inline_styles(src_seg, s_st_slice, inp_seg, i_st_slice)
                            if st_spans:
                                unq_entry["style_spans"] = st_spans
                            region_entries.append(unq_entry)
                        else:
                            actual_fill = None if fill_hex == "NONE_FULL" else fill_hex
                            reg_pron_spans = [
                                (pa - t_c1, pb - t_c1)
                                for (pa, pb) in pre_pron_spans
                                if t_c1 <= pa < pb <= t_c2
                            ]
                            ops = inject_preexisting_pronoun_tag_ops(
                                diff_tokens(src_seg, inp_seg),
                                reg_pron_spans,
                            )
                            all_op_styles = extract_ops_inline_styles(ops, src_seg, s_st_slice, inp_seg, i_st_slice)
                            sent_op_lists = segment_diff_into_sentences(ops)
                            sent_items = []
                            op_cursor = 0
                            for s_i, s_ops in enumerate(sent_op_lists):
                                s_op_styles = all_op_styles[op_cursor : op_cursor + len(s_ops)]
                                op_cursor += len(s_ops)
                                stats = sentence_unit_stats(s_ops)
                                sent_id = f"T{tbl_counter}_R{r_idx}_G{reg_idx}_S{s_i}"
                                if not stats["has_edit"]:
                                    suggested = "none"
                                elif is_strict_rv_sentence(stats):
                                    suggested = "cyan"
                                else:
                                    suggested = "yellow"
                                s_entry = {
                                    "sent_id": sent_id,
                                    "suggested_action": suggested,
                                    **stats,
                                    "ops": s_ops,
                                }
                                if any(s_op_styles):
                                    s_entry["op_styles"] = s_op_styles
                                sent_items.append(s_entry)

                            # Promote contiguous dense multi-sentence blocks & heavily rewritten whole paragraphs
                            init_acts = [si["suggested_action"] for si in sent_items]
                            prom_acts = promote_dense_sentence_runs_to_cyan(sent_items, init_acts)
                            if should_promote_region_to_cyan(sent_items, prom_acts):
                                prom_acts = ["cyan" if si["has_edit"] or len(sent_items) >= 2 else si["suggested_action"] for si in sent_items]
                                if all(a in ("cyan", "none") for a in prom_acts) and any(a == "cyan" for a in prom_acts):
                                    prom_acts = ["cyan"] * len(sent_items)
                            for si, pa in zip(sent_items, prom_acts):
                                si["suggested_action"] = pa

                            region_entries.append({
                                "region_idx": reg_idx,
                                "is_quoted": True,
                                "fill_hex": actual_fill,
                                "sentences": sent_items,
                            })

                row_obj_out = {
                    "tbl_idx": tbl_counter,
                    "body_idx": body_idx,
                    "row_idx": r_idx,
                    "article_title": cur_title,
                    "source_file": str(src_file),
                    "source_row_idx": s_row_idx,
                    "match_confidence": match_conf,
                    "match_stage": match_stage,
                    "missing_target": False,
                    "col3_preview": col3_preview,
                    "regions": region_entries,
                }
                if (not bilingual_2col) and row_boundary_warnings:
                    row_obj_out["boundary_warnings"] = row_boundary_warnings
                rows_manifest.append(row_obj_out)
            tbl_counter += 1

    lang_code = args.lang.strip().upper() or detect_lang_code(lib_dir, matched_lib_paths or all_idx_files, cfg)
    if bilingual_2col and lang_code == "XX":
        lang_code = "KO"
    manifest = {
        "input_docx": str(effective_inp_path),
        "original_input_docx": str(inp_path),
        "library_dir": str(lib_dir),
        "lang_code": lang_code,
        "bilingual_2col": bilingual_2col,
        "any_doc_shading": any_doc_shading,
        "force_full_diff": bool(args.force_full_diff),
        "expanded_2col_tables": exp_cnt,
        "merged_duplicate_rows": merged_cnt,
        "missing_target_count": missing_target_count,
        "rows": rows_manifest,
        "skipped_rows": skipped_rows,
    }
    manifest_path = workdir / "diff_manifest.json"
    with open(manifest_path, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)

    # Also write a lightweight summary for Agent inspection (including sentence sequence context)
    summary_items = []
    for rm in rows_manifest:
        for reg in rm["regions"]:
            if not reg["is_quoted"]:
                continue
            for s in reg["sentences"]:
                if s.get("force_rv_missing_target"):
                    summary_items.append({
                        "sent_id": s["sent_id"],
                        "article": rm["article_title"],
                        "row_idx": rm["row_idx"],
                        "has_edit": False,
                        "force_rv_missing_target": True,
                        "suggested": "cyan",
                        "new_words": s["new_words"],
                        "text_preview": s["new_text"][:80],
                    })
                elif s["has_edit"]:
                    summary_items.append({
                        "sent_id": s["sent_id"],
                        "article": rm["article_title"],
                        "row_idx": rm["row_idx"],
                        "has_edit": True,
                        "suggested": s["suggested_action"],
                        "change_ratio": s["change_ratio"],
                        "edit_hunks": s["edit_hunks"],
                        "eq_words": s.get("eq_words", 0),
                        "shared_content_words": s.get("shared_content_words", 0),
                        "max_consec_eq_words": s.get("max_consec_eq_words", 0),
                        "new_words": s["new_words"],
                        "diff_preview": s["diff_preview"],
                    })
                else:
                    summary_items.append({
                        "sent_id": s["sent_id"],
                        "article": rm["article_title"],
                        "row_idx": rm["row_idx"],
                        "has_edit": False,
                        "suggested": "none",
                        "new_words": s["new_words"],
                        "text_preview": s["new_text"][:80],
                    })
    summary_path = workdir / "step1_review_items.json"
    with open(summary_path, "w", encoding="utf-8") as f:
        json.dump(summary_items, f, ensure_ascii=False, indent=2)

    print(f"Manifest written to: {manifest_path}")
    print(
        f"Review items ({len(summary_items)} sentences across {len(rows_manifest)} matched/retained rows, "
        f"{missing_target_count} missing-target RV rows, {len(skipped_rows)} skipped rows) written to: {summary_path}"
    )
    print(f"Detected language code: {lang_code}")


if __name__ == "__main__":
    main()
