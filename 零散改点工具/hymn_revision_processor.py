"""
Scenario 7 (诗歌改点): Hymn Excerpt Revision Processor (100% Python stdlib).

End-to-end workflow:
  1. Parse hymn title list from multiline text or `.docx` / `.txt`.
  2. Parse hymn compilation `.docx` (strictly distinguishing body hymn entries
     `Heading3` / `w:sz == 28` + lyric paragraphs + `——《...》` citations from TOC entries),
     reporting duplicate/variant titles (e.g. `【套曲版本】`) and unmatched titles explicitly.
  3. Locate matched hymn stanzas in the latest CN-EN master `.docx` or folder (preferring the
     cited article with part/section disambiguation, falling back to full `BilingualLibraryIndex`),
     handling omitted leading vocatives and partial-paragraph / multi-sentence excerpts.
  4. Map matched Chinese spans to English spans via bilingual sentence-boundary DP alignment
     with proper-noun / anchor cues (fallback to `quote_checker.locate_en_used_span`).
  5. Render intermediate 2-column CN-EN `.docx` (`#DDEBF7` soft-blue shading on used spans).
  6. Optionally chain seamlessly into `pipeline.run_oneclick_pipeline(...)` against target-language
     trilingual library to output counted trilingual `.docx`
     plus optional unmatched/duplicate/variant report `.docx`.
"""

import copy
from datetime import datetime
import difflib
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union


def _ensure_skill_scripts_on_path() -> None:
    here = Path(__file__).resolve()
    candidates = [
        here / "skill_scripts",
        here.parent / "skill_scripts",
        here.parent.parent / ".agents" / "skills" / "scattered-revision" / "scripts",
    ]
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass = Path(getattr(sys, "_MEIPASS"))
        candidates.insert(0, meipass / "skill_scripts")
    for cand in candidates:
        if cand.is_dir() and str(cand) not in sys.path:
            sys.path.insert(0, str(cand))


_ensure_skill_scripts_on_path()

import docx_xml_utils  # noqa: E402
from library_index import normalize_cn, normalize_cn_loose, split_cn_sentences  # noqa: E402
import master_sync  # noqa: E402
import pipeline  # noqa: E402
import quote_checker  # noqa: E402


W = docx_xml_utils.W
NS = docx_xml_utils.NS
SOFT_BLUE_SHD_HEX = "DDEBF7"
SOFT_BLUE_MARK = f"shd:{SOFT_BLUE_SHD_HEX}"
DEFAULT_HYMN_DOC_NAME = "update God's words in hymn"

_LEADING_NUM_RE = re.compile(r"^\s*\d{1,4}[\s\u3000\.．、]+")
_VARIANT_TAG_RE = re.compile(r"(?:【[^】]+】|\[[^\]]+\]|（[^）]*(?:版|套曲|合唱|独唱|朗诵)[^）]*）|\([^\)]*(?:版|套曲)[^\)]*\))\s*$")
_CITATION_LINE_RE = re.compile(r"^\s*(?:——|—{1,2}|-{2,})\s*(.+)$")
_ELLIPSIS_RE = re.compile(r"(?:……|…|\.{3,})")

_BI_ANCHORS: Tuple[Tuple[str, Tuple[str, ...]], ...] = tuple(
    (str(pair[0]), tuple(str(x) for x in pair[1]))
    for pair in [['以色列', ['israel']], ['迦南', ['canaan']], ['东方', ['east']], ['西方', ['west']], ['撒但', ['satan']], ['魔鬼', ['devil']], ['大红龙', ['great red dragon', 'red dragon']], ['耶和华', ['jehovah']], ['弥赛亚', ['messiah']], ['耶稣', ['jesus']], ['基督', ['christ']], ['圣灵', ['holy spirit']], ['罗得', ['lot']], ['挪亚', ['noah']], ['秦国', ['qin']], ['犹太', ['judea', 'jew']], ['锡安', ['zion']], ['非拉铁非', ['philadelphia']], ['全能神', ['almighty god']], ['肉身', ['flesh']], ['国度', ['kingdom']], ['荣耀', ['glory', 'glorious']], ['审判', ['judgment', 'judge', 'judged']], ['饥寒', ['hunger and cold', 'hungry', 'cold']], ['白云', ['white cloud']], ['夫子', ['master']], ['社会学家', ['sociologist']], ['科学', ['science']], ['自由', ['freedom', 'free']], ['民主', ['democracy']]]
)


# ---------------------------------------------------------------------------
# Step 1: Parse Hymn Title List
# ---------------------------------------------------------------------------


def _strip_leading_hymn_num(title: str) -> str:
    return _LEADING_NUM_RE.sub("", (title or "").strip()).strip()


def _strip_variant_tag(title: str) -> Tuple[str, str]:
    s = (title or "").strip()
    m = _VARIANT_TAG_RE.search(s)
    if m:
        return s[: m.start()].strip(), m.group(0).strip()
    return s, ""


def _norm_hymn_title_key(title: str) -> str:
    s = (title or "").strip().strip("《》")
    s = re.sub(r"[\s\u3000·・•,，。．.!！？?：:；;“”\"'‘’、\-—_]+", "", s)
    return s.lower()


def _extract_anthem_subtitle_key(clean_title: str) -> str:
    """Allow exact sub-title matching for prefixed anthem headings (strictly exact, never fuzzy)."""
    m = re.match('^国度礼歌[\\s\\u3000·・\\-—_:：]+(.+)$', (clean_title or "").strip())
    return _norm_hymn_title_key(m.group(1)) if m else ""


def parse_hymn_titles_multiline(raw_text: str) -> List[str]:
    """Parse hymn titles from multiline text, deduplicating while preserving order."""
    out: List[str] = []
    seen: Set[str] = set()
    for line in (raw_text or "").splitlines():
        clean = re.sub(r"^[\s\u3000•·\-*]+", "", line).strip()
        if not clean:
            continue
        key = _norm_hymn_title_key(clean)
        if key and key not in seen:
            seen.add(key)
            out.append(clean)
    return out


def parse_hymn_titles_file(file_path: Union[str, Path]) -> List[str]:
    """Parse hymn title list from a `.docx` or `.txt` file."""
    p = Path(file_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到诗歌题目列表文件：{p}")
    ext = p.suffix.lower()
    if ext == ".txt":
        raw = p.read_text(encoding="utf-8-sig", errors="replace")
        return parse_hymn_titles_multiline(raw)
    if ext == ".docx":
        root, _, _ = docx_xml_utils.load_docx_xml(p)
        body = root.find("w:body", NS)
        lines: List[str] = []
        if body is not None:
            for p_el in body.findall(".//w:p", NS):
                txt = "".join(t.text or "" for t in p_el.findall(".//w:t", NS)).strip()
                if txt:
                    lines.append(txt)
        return parse_hymn_titles_multiline("\n".join(lines))
    raise ValueError(f"不支持的诗歌题目文件格式（仅支持 .docx / .txt）：{p.name}")


# ---------------------------------------------------------------------------
# Step 2: Parse Hymn Compilation `.docx` (Body vs TOC Distinction)
# ---------------------------------------------------------------------------


def _get_para_style_and_sizes(p_el: ET.Element) -> Tuple[str, Set[str], bool]:
    pPr = p_el.find("w:pPr", NS)
    p_style = ""
    has_outline_lvl = False
    sizes: Set[str] = set()
    if pPr is not None:
        ps_el = pPr.find("w:pStyle", NS)
        if ps_el is not None:
            p_style = (ps_el.attrib.get(f"{W}val") or "").strip()
        if pPr.find("w:outlineLvl", NS) is not None:
            has_outline_lvl = True
        pr_rpr = pPr.find("w:rPr", NS)
        if pr_rpr is not None:
            sz_el = pr_rpr.find("w:sz", NS)
            if sz_el is not None and sz_el.attrib.get(f"{W}val"):
                sizes.add(sz_el.attrib[f"{W}val"].strip())
    for r in p_el.findall(".//w:r", NS):
        rPr = r.find("w:rPr", NS)
        if rPr is not None:
            sz_el = rPr.find("w:sz", NS)
            if sz_el is not None and sz_el.attrib.get(f"{W}val"):
                sizes.add(sz_el.attrib[f"{W}val"].strip())
    return p_style, sizes, has_outline_lvl


def _is_toc_like_paragraph(p_el: ET.Element, p_style: str) -> bool:
    ps_low = (p_style or "").lower()
    if ps_low.startswith("toc") or "目录" in ps_low:
        return True
    for hl in p_el.findall(".//w:hyperlink", NS):
        anc = (hl.attrib.get(f"{W}anchor") or "").strip()
        if anc.startswith("_Toc"):
            return True
    for instr in p_el.findall(".//w:instrText", NS):
        if instr.text and "PAGEREF" in instr.text.upper():
            return True
    return False


def _is_section_divider_title(text: str, p_style: str, sizes: Set[str]) -> bool:
    t = (text or "").strip()
    if not t:
        return True
    if t in ("目录", "说明") or t.startswith("说明："):
        return True
    if re.match(r"^第[一二三四五六七八九十百零\d]+部分(?:[\s\u3000]|$)", t):
        return True
    if "32" in sizes and "28" not in sizes and not re.match(r"^\d+[\s\u3000]", t):
        return True
    if p_style in ("Heading1", "1", "Title") and not re.match(r"^\d+[\s\u3000]", t):
        return True
    return False


def derive_short_source_label(citation_line: str) -> str:
    """
    Convert full compilation citation into short source label (`起初-第二十六篇`, `全宇-第六篇`, etc.).
    """
    raw = (citation_line or "").strip()
    m_cit = _CITATION_LINE_RE.match(raw)
    inner = (m_cit.group(1) if m_cit else raw).strip().strip("《》").strip()
    if not inner:
        return ""
    parts = [p.strip("《》 \t\u3000") for p in re.split(r"[・·]", inner) if p.strip("《》 \t\u3000")]
    if not parts:
        return inner
    leaf = parts[-1]
    sub_m = re.match(r"^附篇[一二三四五六七八九十百零\d]+[\s\u3000]+(.+)$", leaf)
    if sub_m:
        return sub_m.group(1).strip()

    part_pfx = ""
    for p in parts[:-1]:
        if '基督起初的发表' in p:
            part_pfx = "起初"
        elif '神向全宇的说话' in p:
            part_pfx = "全宇"
        elif "奥秘" in p and "揭示" in p:
            part_pfx = "揭示"
    if part_pfx and re.match(r"^(?:附加[：:]?)?第[一二三四五六七八九十百零\d]+篇$", leaf):
        return f"{part_pfx}-{leaf}"
    return leaf


def parse_hymn_compilation_docx(compilation_docx: Union[str, Path]) -> Dict[str, Any]:
    """
    Parse hymn compilation `.docx` into body hymn entries while strictly filtering out TOC entries.
    Returns:
      {
        "entries": [dict, ...],
        "toc_titles": [str, ...],
        "body_title_count": int,
      }
    """
    p = Path(compilation_docx).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到诗歌定稿汇总文档：{p}")

    root, _, _ = docx_xml_utils.load_docx_xml(p)
    body = root.find("w:body", NS)
    if body is None:
        raise ValueError(f"诗歌定稿汇总文档缺少正文结构：{p.name}")

    paras = body.findall("w:p", NS)
    entries: List[Dict[str, Any]] = []
    toc_titles: List[str] = []

    cur_entry: Optional[Dict[str, Any]] = None
    in_body_region = False

    def _flush_current() -> None:
        nonlocal cur_entry
        if cur_entry is None:
            return
        lines = cur_entry.pop("_lines")
        cit = ""
        stanzas: List[str] = []
        for ln in lines:
            if _CITATION_LINE_RE.match(ln):
                cit = ln
            else:
                stanzas.append(ln)
        cur_entry["citation"] = cit
        cur_entry["short_source"] = derive_short_source_label(cit)
        cur_entry["stanzas"] = stanzas
        if stanzas or cit:
            entries.append(cur_entry)
        else:
            # Heading with no lyrics and no citation was a TOC/orphan line
            toc_titles.append(cur_entry["full_title"])
        cur_entry = None

    for idx, p_el in enumerate(paras):
        text = "".join(t.text or "" for t in p_el.findall(".//w:t", NS)).strip()
        if not text:
            continue
        p_style, sizes, _ = _get_para_style_and_sizes(p_el)

        if _is_toc_like_paragraph(p_el, p_style):
            toc_titles.append(text)
            continue

        if _is_section_divider_title(text, p_style, sizes):
            _flush_current()
            continue

        is_h3_style = p_style in ("Heading3", "Heading 3", "3", "heading 3")
        is_sz28 = "28" in sizes
        is_heading_candidate = (is_h3_style or is_sz28) and len(text) <= 120 and "。" not in text

        if is_heading_candidate:
            in_body_region = True
            _flush_current()
            num_m = _LEADING_NUM_RE.match(text)
            h_num = num_m.group(0).strip() if num_m else ""
            clean_t = _strip_leading_hymn_num(text)
            base_t, variant_tag = _strip_variant_tag(clean_t)
            cur_entry = {
                "full_title": text,
                "number": h_num,
                "clean_title": clean_t,
                "base_title": base_t,
                "variant_tag": variant_tag,
                "body_para_idx": idx,
                "p_style": p_style,
                "_lines": [],
            }
            continue

        if cur_entry is not None:
            cur_entry["_lines"].append(text)
        elif not in_body_region:
            toc_titles.append(text)

    _flush_current()
    return {
        "entries": entries,
        "toc_titles": toc_titles,
        "body_title_count": len(entries),
    }


def match_hymn_titles_to_compilation(
    requested_titles: Sequence[str],
    compilation_data: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Match requested hymn titles against parsed body entries (NEVER TOC entries).
    Handles duplicate titles and variant versions (e.g. `【套曲版本】`), returning
    explicit warnings for duplicates/variants and unmatched / TOC-only titles.
    """
    entries: List[Dict[str, Any]] = compilation_data.get("entries") or []
    toc_titles: List[str] = compilation_data.get("toc_titles") or []

    by_full_key: Dict[str, List[Dict[str, Any]]] = {}
    by_clean_key: Dict[str, List[Dict[str, Any]]] = {}
    by_base_key: Dict[str, List[Dict[str, Any]]] = {}

    for ent in entries:
        fk = _norm_hymn_title_key(ent["full_title"])
        ck = _norm_hymn_title_key(ent["clean_title"])
        bk = _norm_hymn_title_key(ent["base_title"])
        sub_k = _extract_anthem_subtitle_key(ent["clean_title"])
        if fk:
            by_full_key.setdefault(fk, []).append(ent)
        if ck:
            by_clean_key.setdefault(ck, []).append(ent)
        if sub_k:
            by_clean_key.setdefault(sub_k, []).append(ent)
        if bk:
            by_base_key.setdefault(bk, []).append(ent)

    toc_clean_keys: Set[str] = set()
    for tt in toc_titles:
        toc_clean_keys.add(_norm_hymn_title_key(tt))
        toc_clean_keys.add(_norm_hymn_title_key(_strip_leading_hymn_num(tt)))

    matched: List[Dict[str, Any]] = []
    unmatched: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []

    for q_title in requested_titles:
        q_raw = (q_title or "").strip()
        if not q_raw:
            continue
        q_full_k = _norm_hymn_title_key(q_raw)
        q_clean_s = _strip_leading_hymn_num(q_raw)
        q_clean_k = _norm_hymn_title_key(q_clean_s)
        q_sub_k = _extract_anthem_subtitle_key(q_clean_s)
        q_base_s, q_var_tag = _strip_variant_tag(q_clean_s)
        q_base_k = _norm_hymn_title_key(q_base_s)

        cands: List[Dict[str, Any]] = []
        match_mode = "exact"

        # STRICT title matching ONLY (punctuation/whitespace/leading-number tolerant; NEVER fuzzy-match a different song!)
        if q_full_k and q_full_k in by_full_key:
            cands = list(by_full_key[q_full_k])
        elif q_clean_k and q_clean_k in by_clean_key:
            cands = list(by_clean_key[q_clean_k])
            if q_base_k in by_base_key and len(by_base_key[q_base_k]) > len(cands):
                extra_vars = [e for e in by_base_key[q_base_k] if e not in cands]
                if extra_vars:
                    warnings.append({
                        "type": "variant_exists",
                        "requested_title": q_raw,
                        "selected_title": cands[0]["full_title"],
                        "other_titles": [e["full_title"] for e in extra_vars],
                        "message": f"题目「{q_raw}」存在变体版本：{', '.join(e['full_title'] for e in extra_vars)}（已优先选用正文严格匹配「{cands[0]['full_title']}」）",
                    })
        elif q_sub_k and q_sub_k in by_clean_key:
            cands = list(by_clean_key[q_sub_k])
        elif (not q_var_tag) and q_base_k and q_base_k in by_base_key:
            cands = list(by_base_key[q_base_k])
            match_mode = "base_variant"

        if not cands:
            in_toc = (q_full_k in toc_clean_keys) or (q_clean_k in toc_clean_keys)
            reason = (
                "仅在目录中检测到该题目，正文中未找到严格匹配的歌词段落"
                if in_toc
                else "在诗歌定稿汇总正文中未找到严格匹配的题目（歌名要求文字严格一致，仅忽略标点与前导编号）"
            )
            unmatched.append({
                "requested_title": q_raw,
                "in_toc_only": in_toc,
                "reason": reason,
            })
            warnings.append({
                "type": "unmatched_title",
                "requested_title": q_raw,
                "selected_title": "",
                "other_titles": [],
                "message": f"未匹配题目「{q_raw}」：{reason}",
            })
            continue

        if len(cands) > 1:
            warnings.append({
                "type": "duplicate_or_multi_match",
                "requested_title": q_raw,
                "selected_title": cands[0]["full_title"],
                "other_titles": [e["full_title"] for e in cands[1:]],
                "message": f"题目「{q_raw}」在正文中命中 {len(cands)} 处：{', '.join(e['full_title'] for e in cands)}（已选用第一处，其余已列入提示）",
            })

        chosen = dict(cands[0])
        chosen["requested_title"] = q_raw
        chosen["match_mode"] = match_mode
        matched.append(chosen)

    return {
        "matched": matched,
        "unmatched": unmatched,
        "warnings": warnings,
    }


def is_preshaded_hymn_summary_docx(docx_path: Union[str, Path]) -> bool:
    """
    Detect whether `docx_path` is a pre-shaded CN-EN hymn excerpt summary `.docx`
    (such as `诗歌选段汇总（带底色）.docx`), containing >= 2 tables with bilingual cells and non-white shading.
    """
    p = Path(docx_path).resolve()
    if not p.is_file() or p.suffix.lower() != ".docx":
        return False
    try:
        root, _, _ = docx_xml_utils.load_docx_xml(p)
    except Exception:
        return False
    body = root.find("w:body", NS)
    if body is None:
        return False
    tbls = body.findall("w:tbl", NS)
    if not tbls:
        return False
    shaded_tbls = 0
    for tbl in tbls[:30]:
        trs = tbl.findall("w:tr", NS)
        if not trs:
            continue
        tcs0 = trs[0].findall("w:tc", NS)
        if len(tcs0) < 2:
            continue
        has_shd = False
        for shd_el in tbl.findall(".//w:rPr/w:shd", NS):
            fl = (shd_el.attrib.get(f"{W}fill") or "").upper()
            if fl not in ("", "AUTO", "FFFFFF"):
                has_shd = True
                break
        if has_shd:
            shaded_tbls += 1
            if shaded_tbls >= 1:
                return True
    return False


def _trim_table_to_two_bilingual_columns(tbl_el: ET.Element) -> ET.Element:
    """Ensure an extracted pre-shaded hymn table has strictly 2 columns (`[中文 | 英文]`), trimming any stray 3rd column."""
    cloned = copy.deepcopy(tbl_el)
    docx_xml_utils._strip_unsafe_attrs_recursive(cloned)
    max_cols = max((len(tr.findall("w:tc", NS)) for tr in cloned.findall("w:tr", NS)), default=0)
    if max_cols <= 2:
        return cloned
    grid = cloned.find("w:tblGrid", NS)
    if grid is not None:
        gcols = grid.findall("w:gridCol", NS)
        for extra_gc in gcols[2:]:
            grid.remove(extra_gc)
        kept_gc = grid.findall("w:gridCol", NS)
        if len(kept_gc) == 2:
            kept_gc[0].set(f"{W}w", "5828")
            kept_gc[1].set(f"{W}w", "8742")
    for tr in cloned.findall("w:tr", NS):
        tcs = tr.findall("w:tc", NS)
        for extra_tc in tcs[2:]:
            tr.remove(extra_tc)
        kept_tcs = tr.findall("w:tc", NS)
        if len(kept_tcs) == 2:
            for ci, w_val in enumerate(("5828", "8742")):
                tcw = kept_tcs[ci].find("./w:tcPr/w:tcW", NS)
                if tcw is not None:
                    tcw.set(f"{W}w", w_val)
                    tcw.set(f"{W}type", "dxa")
    return cloned


def parse_preshaded_hymn_summary_docx(preshaded_docx: Union[str, Path]) -> Dict[str, Any]:
    """
    Parse `诗歌选段汇总（带底色）.docx` into structured hymn blocks:
      each entry holds `full_title`, `clean_title`, `base_title`, `sub_paras` (e.g. source title `pStyle='21'`),
      and `tables` (`<w:tbl>` XML elements with intact `#DDEBF7` shading).
    """
    p = Path(preshaded_docx).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到中英带底色诗歌选段汇总文档：{p}")

    root, _, ns_pairs = docx_xml_utils.load_docx_xml(p)
    styles_root = docx_xml_utils.load_docx_styles_xml(p)
    body = root.find("w:body", NS)
    if body is None:
        raise ValueError(f"带底色诗歌选段汇总文档缺少正文结构：{p.name}")

    # Resolve Heading 1 style IDs from styles.xml (e.g. `1`, `Heading1`, `heading 1`)
    h1_style_ids: Set[str] = {"1", "Heading1", "Heading 1", "heading 1"}
    if styles_root is not None:
        for st in styles_root.findall("w:style", NS):
            sid = (st.attrib.get(f"{W}styleId") or "").strip()
            nm_el = st.find("w:name", NS)
            nm = ((nm_el.attrib.get(f"{W}val") if nm_el is not None else "") or "").strip().lower()
            if nm in ("heading 1", "标题 1"):
                h1_style_ids.add(sid)

    entries: List[Dict[str, Any]] = []
    cur_ent: Optional[Dict[str, Any]] = None

    def _flush() -> None:
        nonlocal cur_ent
        if cur_ent is not None:
            if cur_ent["tables"]:
                entries.append(cur_ent)
            cur_ent = None

    for ch in body:
        loc = ch.tag.split("}")[-1]
        if loc == "p":
            txt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if not txt:
                continue
            p_style, _, _ = _get_para_style_and_sizes(ch)
            if _is_toc_like_paragraph(ch, p_style):
                continue
            is_hymn_title = (p_style in h1_style_ids) or (
                bool(_LEADING_NUM_RE.match(txt)) and len(txt) <= 120 and "。" not in txt and p_style not in ("21", "Heading2", "Heading 2")
            )
            if is_hymn_title:
                _flush()
                clean_t = _strip_leading_hymn_num(txt)
                base_t, var_tag = _strip_variant_tag(clean_t)
                cur_ent = {
                    "full_title": txt,
                    "clean_title": clean_t,
                    "base_title": base_t,
                    "variant_tag": var_tag,
                    "title_para": copy.deepcopy(ch),
                    "sub_paras": [],
                    "tables": [],
                }
            elif cur_ent is not None:
                cur_ent["sub_paras"].append((txt, copy.deepcopy(ch)))
        elif loc == "tbl":
            if cur_ent is not None:
                cur_ent["tables"].append(_trim_table_to_two_bilingual_columns(ch))

    _flush()
    return {
        "source_path": p,
        "ns_pairs": ns_pairs,
        "entries": entries,
        "entry_count": len(entries),
    }


def extract_hymns_from_preshaded_summary(
    requested_titles: Sequence[str],
    preshaded_data: Dict[str, Any],
    out_bilingual_path: Union[str, Path],
) -> Dict[str, Any]:
    """
    Strictly match `requested_titles` (ignoring punctuation & leading numbers ONLY — zero fuzzy guessing!)
    against `preshaded_data` (`诗歌选段汇总（带底色）.docx`), writing matched pre-shaded tables verbatim
    to `out_bilingual_path` and returning unmatched titles explicitly as `带底色汇总稿中未找到该诗歌`.
    """
    entries: List[Dict[str, Any]] = preshaded_data.get("entries") or []
    src_p: Path = preshaded_data["source_path"]
    ns_pairs = preshaded_data["ns_pairs"]

    by_full: Dict[str, List[Dict[str, Any]]] = {}
    by_clean: Dict[str, List[Dict[str, Any]]] = {}
    by_base: Dict[str, List[Dict[str, Any]]] = {}
    for ent in entries:
        fk = _norm_hymn_title_key(ent["full_title"])
        ck = _norm_hymn_title_key(ent["clean_title"])
        bk = _norm_hymn_title_key(ent["base_title"])
        sub_k = _extract_anthem_subtitle_key(ent["clean_title"])
        if fk:
            by_full.setdefault(fk, []).append(ent)
        if ck:
            by_clean.setdefault(ck, []).append(ent)
        if sub_k:
            by_clean.setdefault(sub_k, []).append(ent)
        if bk:
            by_base.setdefault(bk, []).append(ent)

    matched_entries: List[Dict[str, Any]] = []
    unmatched: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []

    for q_title in requested_titles:
        q_raw = (q_title or "").strip()
        if not q_raw:
            continue
        q_fk = _norm_hymn_title_key(q_raw)
        q_cs = _strip_leading_hymn_num(q_raw)
        q_ck = _norm_hymn_title_key(q_cs)
        q_sub = _extract_anthem_subtitle_key(q_cs)
        q_bs, q_vtag = _strip_variant_tag(q_cs)
        q_bk = _norm_hymn_title_key(q_bs)

        cands: List[Dict[str, Any]] = []
        if q_fk and q_fk in by_full:
            cands = list(by_full[q_fk])
        elif q_ck and q_ck in by_clean:
            cands = list(by_clean[q_ck])
        elif q_sub and q_sub in by_clean:
            cands = list(by_clean[q_sub])
        elif (not q_vtag) and q_bk and q_bk in by_base:
            cands = list(by_base[q_bk])

        if not cands:
            msg_not_found = "带底色汇总稿中未找到该诗歌（请提供中文的诗歌汇总与最新中英底稿再继续进行）"
            unmatched.append({
                "requested_title": q_raw,
                "in_toc_only": False,
                "reason": msg_not_found,
            })
            warnings.append({
                "type": "unmatched_title",
                "requested_title": q_raw,
                "selected_title": "",
                "other_titles": [],
                "message": f"带底色汇总稿中未找到该诗歌：「{q_raw}」",
            })
            continue

        if len(cands) > 1:
            warnings.append({
                "type": "duplicate_or_multi_match",
                "requested_title": q_raw,
                "selected_title": cands[0]["full_title"],
                "other_titles": [e["full_title"] for e in cands[1:]],
                "message": f"题目「{q_raw}」在带底色汇总稿中命中 {len(cands)} 处：{', '.join(e['full_title'] for e in cands)}（已全部按序提取）",
            })
        for chosen in cands:
            ec = dict(chosen)
            ec["requested_title"] = q_raw
            matched_entries.append(ec)

    out_p = Path(out_bilingual_path).resolve()
    total_rows = 0
    if matched_entries:
        # Clone source document skeleton so styles.xml / fonts / Landscape A4 page setup are preserved verbatim
        out_root, _, _ = docx_xml_utils.load_docx_xml(src_p)
        out_body = out_root.find("w:body", NS)
        sect_pr = out_body.find("w:sectPr", NS)
        kept_sect = copy.deepcopy(sect_pr) if sect_pr is not None else None
        for ch in list(out_body):
            out_body.remove(ch)

        for idx_e, ent in enumerate(matched_entries):
            out_body.append(_make_hymn_heading_para(ent["full_title"], is_first=(idx_e == 0)))
            for sub_txt, _ in ent["sub_paras"]:
                out_body.append(_make_source_label_para(sub_txt))
            for tbl_el in ent["tables"]:
                t_copy = copy.deepcopy(tbl_el)
                total_rows += len(t_copy.findall("w:tr", NS))
                out_body.append(t_copy)

        out_body.append(ET.Element(f"{W}p"))
        if kept_sect is not None:
            out_body.append(kept_sect)
        else:
            quote_checker._append_landscape_sectpr(out_body)
        docx_xml_utils.ensure_two_column_tables_and_landscape(out_root)
        docx_xml_utils.save_docx_xml(src_p, out_p, out_root, ns_pairs, comments_root=None)

    return {
        "matched_entries": matched_entries,
        "matched_hymns_count": len(matched_entries),
        "matched_rows_count": total_rows,
        "unmatched_titles": unmatched,
        "warnings": warnings,
        "bilingual_docx_path": str(out_p) if matched_entries else "",
    }


# ---------------------------------------------------------------------------
# Step 3: Index CN-EN Master `.docx` / Folder & Match Hymn Lyrics
# ---------------------------------------------------------------------------


def _parse_citation_hints(citation_line: str) -> Tuple[str, str]:
    """Return `(part_hint, leaf_clean)` from a structured book citation string."""
    raw = (citation_line or "").strip()
    m_cit = _CITATION_LINE_RE.match(raw)
    inner = (m_cit.group(1) if m_cit else raw).strip().strip("《》").strip()
    if not inner:
        return "", ""
    parts = [p.strip("《》 \t\u3000") for p in re.split(r"[・·]", inner) if p.strip("《》 \t\u3000")]
    if not parts:
        return "", ""
    leaf = parts[-1]
    sub_m = re.match(r"^附篇[一二三四五六七八九十百零\d]+[\s\u3000]+(.+)$", leaf)
    leaf_clean = sub_m.group(1).strip() if sub_m else leaf

    part_hint = ""
    for p in parts[:-1]:
        if '基督起初的发表' in p:
            part_hint = "起初"
        elif '神向全宇的说话' in p:
            part_hint = "全宇"
        elif "奥秘" in p and "揭示" in p:
            part_hint = "揭示"
        elif '基督在众教会行走' in p:
            part_hint = "三部分"
    return part_hint, leaf_clean


def _detect_part_from_heading(heading_text: str, rel_path: str = "") -> str:
    combined = f"{rel_path} {heading_text}"
    if '基督起初的发表' in combined or "起初" in rel_path:
        return "起初"
    if '神向全宇的说话' in combined and "奥秘" not in combined:
        return "全宇"
    if ("奥秘" in combined and "揭示" in combined) or "揭示" in rel_path:
        return "揭示"
    if '基督在众教会行走' in combined or "三部分" in rel_path:
        return "三部分"
    return ""


def load_master_bilingual_articles(
    master_path: Union[str, Path],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """
    Load CN-EN master `.docx` file or directory into:
      - `articles`: part-aware list of articles & their `(row_idx, cn_text, en_text, tc_cn, tc_en)`
      - `lib_index`: `quote_checker.BilingualLibraryIndex` for fast full-index fallback
    """
    mp = Path(master_path).resolve()
    if not mp.exists():
        raise FileNotFoundError(f"找不到最新中英底稿路径：{mp}")

    lib_index = quote_checker.load_bilingual_library_index(mp, log_fn=log_fn)

    doc_files: List[Path] = []
    if mp.is_file():
        doc_files.append(mp)
    else:
        for root_d, dirnames, filenames in os.walk(mp):
            dirnames[:] = [d for d in sorted(dirnames) if not d.startswith(".")]
            for fn in sorted(filenames):
                if fn.lower().endswith(".docx") and not fn.startswith("~$"):
                    doc_files.append(Path(root_d) / fn)

    articles: List[Dict[str, Any]] = []
    for fp in doc_files:
        rel_p = fp.name if mp.is_file() else fp.relative_to(mp).as_posix()
        try:
            root, _, _ = docx_xml_utils.load_docx_xml(fp)
        except Exception:
            continue
        body = root.find("w:body", NS)
        if body is None:
            continue

        cur_part = _detect_part_from_heading("", rel_p)
        pending_headings: List[str] = []
        tbl_seq = 0

        for ch in body:
            loc = ch.tag.split("}")[-1]
            if loc == "p":
                t = "".join(x.text or "" for x in ch.findall(".//w:t", NS)).strip()
                if t and len(t) <= 200:
                    p_part = _detect_part_from_heading(t, rel_p)
                    if p_part:
                        cur_part = p_part
                    pending_headings.append(t)
            elif loc == "tbl":
                art_title = pending_headings[-1] if pending_headings else fp.stem
                clean_art = quote_checker._clean_library_article_display_title(art_title)
                rows_list: List[Dict[str, Any]] = []
                for ri, tr in enumerate(ch.findall("w:tr", NS)):
                    tcs = tr.findall("w:tc", NS)
                    if len(tcs) < 2:
                        continue
                    cn_txt = quote_checker._extract_cell_text_accepted(tcs[0])
                    en_txt = quote_checker._extract_cell_text_accepted(tcs[1])
                    cn_loose, loose_map = quote_checker._build_cn_loose_with_map(cn_txt)
                    if not cn_loose:
                        continue
                    if (
                        ri == 0
                        and len(cn_txt.strip()) <= 90
                        and not any(p_c in cn_txt for p_c in "。？！；")
                        and quote_checker._norm_lib_title_key(cn_txt) == quote_checker._norm_lib_title_key(clean_art)
                    ):
                        continue
                    rows_list.append({
                        "para_key": f"{normalize_cn(clean_art)}::{normalize_cn(cn_txt)}",
                        "sort_key": (len(articles), tbl_seq, ri),
                        "rel_path": rel_p,
                        "tbl_idx": tbl_seq,
                        "row_idx": ri,
                        "article_title": clean_art,
                        "part": cur_part,
                        "cn_text": cn_txt,
                        "en_text": en_txt,
                        "cn_loose": cn_loose,
                        "loose_to_raw": loose_map,
                    })
                if rows_list:
                    articles.append({
                        "part": cur_part,
                        "article_title": clean_art,
                        "title_norm": normalize_cn(clean_art),
                        "rel_path": rel_p,
                        "tbl_idx": tbl_seq,
                        "rows": rows_list,
                    })
                pending_headings = []
                tbl_seq += 1

    return {
        "articles": articles,
        "lib_index": lib_index,
    }


def _find_cited_article_rows(
    citation_line: str,
    articles: Sequence[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    part_hint, leaf_clean = _parse_citation_hints(citation_line)
    if not leaf_clean:
        return []
    leaf_norm = normalize_cn(leaf_clean)
    if not leaf_norm:
        return []

    def _matches_art(art: Dict[str, Any], require_part: bool) -> bool:
        if require_part and part_hint and art.get("part") and art["part"] != part_hint:
            return False
        tn = art.get("title_norm") or ""
        if not tn:
            return False
        if tn == leaf_norm:
            return True
        if leaf_norm in tn or tn in leaf_norm:
            # Avoid `第一篇` matching `第十一篇`
            cn_num = "一二三四五六七八九十百零"
            pos = tn.find(leaf_norm)
            if pos >= 0 and leaf_norm[-1] in cn_num:
                end_p = pos + len(leaf_norm)
                if end_p < len(tn) and tn[end_p] in cn_num:
                    return False
            return True
        return False

    hits = [a for a in articles if _matches_art(a, require_part=True)]
    if not hits and part_hint:
        hits = [a for a in articles if _matches_art(a, require_part=False)]
    rows_out: List[Dict[str, Any]] = []
    for a in hits:
        rows_out.extend(a["rows"])
    return rows_out


def _merge_spans(spans: Sequence[Tuple[int, int]], max_gap: int = 4) -> List[Tuple[int, int]]:
    if not spans:
        return []
    ordered = sorted((min(a, b), max(a, b)) for a, b in spans if b > a)
    if not ordered:
        return []
    merged: List[List[int]] = [[ordered[0][0], ordered[0][1]]]
    for s, e in ordered[1:]:
        if s <= merged[-1][1] + max_gap:
            merged[-1][1] = max(merged[-1][1], e)
        else:
            merged.append([s, e])
    return [(a, b) for a, b in merged]


def _match_sentence_in_rows(
    sent_text: str,
    rows: Sequence[Dict[str, Any]],
    preferred_para_key: str = "",
    min_raw_offset: int = 0,
) -> Optional[Tuple[Dict[str, Any], Tuple[int, int], float]]:
    q_loose = normalize_cn_loose(sent_text)
    if len(q_loose) < 2:
        return None

    ordered_rows = list(rows)
    if preferred_para_key:
        ordered_rows.sort(key=lambda r: 0 if r["para_key"] == preferred_para_key else 1)

    # 1. Exact loose substring match (preferring forward cursor in preferred_para_key)
    for r in ordered_rows:
        c_loose = r["cn_loose"]
        l_map = r["loose_to_raw"]
        start_li = 0
        if r["para_key"] == preferred_para_key and min_raw_offset > 0:
            for li_k, raw_k in enumerate(l_map):
                if raw_k >= min_raw_offset:
                    start_li = li_k
                    break
        pos = c_loose.find(q_loose, start_li)
        if pos < 0 and start_li > 0:
            pos = c_loose.find(q_loose)
        if pos >= 0:
            raw_s = l_map[pos]
            raw_e = l_map[pos + len(q_loose) - 1] + 1
            exp_span = quote_checker._expand_span_terminal_punct(r["cn_text"], raw_s, raw_e)
            return r, exp_span, 1.0

    # 2. Bounded fuzzy SequenceMatcher fallback
    best_res: Optional[Tuple[Dict[str, Any], Tuple[int, int], float]] = None
    best_sim = 0.0
    q_len = len(q_loose)
    for r in ordered_rows:
        c_loose = r["cn_loose"]
        l_map = r["loose_to_raw"]
        if len(c_loose) < max(3, int(q_len * 0.65)):
            continue
        win = min(len(c_loose), max(q_len + 16, int(q_len * 1.30)))
        step = max(1, q_len // 4)
        offsets = list(range(0, max(1, len(c_loose) - win + 1), step))
        if len(c_loose) > win and (len(c_loose) - win) not in offsets:
            offsets.append(len(c_loose) - win)
        for off in offsets:
            sub_c = c_loose[off : off + win]
            sm = difflib.SequenceMatcher(None, q_loose, sub_c, autojunk=False)
            blocks = [b for b in sm.get_matching_blocks() if b.size >= (2 if q_len >= 6 else 1)]
            if not blocks:
                continue
            matched_chars = sum(b.size for b in blocks)
            recall = matched_chars / q_len
            if recall < 0.72:
                continue
            ls = off + blocks[0].b
            le = off + blocks[-1].b + blocks[-1].size - 1
            f1 = (2.0 * matched_chars) / (q_len + max(1, le - ls + 1))
            if f1 >= 0.70 and f1 > best_sim:
                best_sim = f1
                raw_s = l_map[ls]
                raw_e = l_map[le] + 1
                exp_span = quote_checker._expand_span_terminal_punct(r["cn_text"], raw_s, raw_e)
                best_res = (r, exp_span, f1)
    return best_res


# ---------------------------------------------------------------------------
# Step 4: Bilingual Sentence-Boundary DP Alignment (CN span -> EN span)
# ---------------------------------------------------------------------------


def _split_cn_sents_with_spans(text: str) -> List[Tuple[int, int, str]]:
    out: List[Tuple[int, int, str]] = []
    cur = 0
    for m in re.finditer(r"[。？！!?；;\n]+(?:[”’\"'」』）\)]*)", text or ""):
        end = m.end()
        if text[cur:end].strip():
            s = cur
            while s < end and text[s].isspace():
                s += 1
            out.append((s, end, text[s:end]))
            cur = end
    if cur < len(text or "") and text[cur:].strip():
        s = cur
        while s < len(text) and text[s].isspace():
            s += 1
        out.append((s, len(text), text[s:]))
    return out


def _split_en_sents_with_spans(text: str) -> List[Tuple[int, int, str]]:
    out: List[Tuple[int, int, str]] = []
    cur = 0
    for m in re.finditer(r"[.?!;]+(?:[”’\"'\)\]]*)(?=\s|$)", text or ""):
        end = m.end()
        if text[cur:end].strip():
            s = cur
            while s < end and text[s].isspace():
                s += 1
            out.append((s, end, text[s:end]))
            cur = end
    if cur < len(text or "") and text[cur:].strip():
        s = cur
        while s < len(text) and text[s].isspace():
            s += 1
        out.append((s, len(text), text[s:]))
    return out


def _align_cn_en_sentences(
    cn_sents: Sequence[Tuple[int, int, str]],
    en_sents: Sequence[Tuple[int, int, str]],
) -> List[Tuple[List[int], List[int]]]:
    n, m = len(cn_sents), len(en_sents)
    if n == 0 or m == 0:
        return []
    if n == 1 and m == 1:
        return [([0], [0])]

    tot_c = sum(len(x[2]) for x in cn_sents) or 1
    tot_e = sum(len(x[2]) for x in en_sents) or 1
    c_cum = [0.0]
    for _, _, t in cn_sents:
        c_cum.append(c_cum[-1] + len(t) / tot_c)
    e_cum = [0.0]
    for _, _, t in en_sents:
        e_cum.append(e_cum[-1] + len(t) / tot_e)

    def _cost(i0: int, i1: int, j0: int, j1: int) -> float:
        cl = c_cum[i1] - c_cum[i0]
        el = e_cum[j1] - e_cum[j0]
        c_mid = 0.5 * (c_cum[i0] + c_cum[i1])
        e_mid = 0.5 * (e_cum[j0] + e_cum[j1])
        cost = abs(cl - el) * 2.5 + abs(c_mid - e_mid) * 1.4
        c_txt = "".join(cn_sents[k][2] for k in range(i0, i1))
        e_txt = " ".join(en_sents[k][2] for k in range(j0, j1)).lower()
        c_end = cn_sents[i1 - 1][2][-1] if cn_sents[i1 - 1][2] else ""
        e_end = en_sents[j1 - 1][2][-1] if en_sents[j1 - 1][2] else ""
        if (c_end in "？?") != (e_end == "?"):
            cost += 0.15
        if (c_end in "！!") != (e_end == "!"):
            cost += 0.08
        for cn_kw, en_kws in _BI_ANCHORS:
            in_c = cn_kw in c_txt
            in_e = any(ek in e_txt for ek in en_kws)
            if in_c and in_e:
                cost -= 0.12
            elif in_c != in_e:
                cost += 0.10
        return cost

    ratio = m / max(1, n)
    max_dj = max(3, min(6, int(round(ratio * 2.2))))
    max_di = max(2, min(4, int(round((1.0 / max(0.2, ratio)) * 2.0))))
    moves = [(1, k) for k in range(1, max_dj + 1)] + [(k, 1) for k in range(2, max_di + 1)]

    inf = 1e9
    dp: List[List[float]] = [[inf] * (m + 1) for _ in range(n + 1)]
    back: List[List[Optional[Tuple[int, int]]]] = [[None] * (m + 1) for _ in range(n + 1)]
    dp[0][0] = 0.0

    for i in range(n + 1):
        for j in range(m + 1):
            cur_v = dp[i][j]
            if cur_v >= inf:
                continue
            for di, dj in moves:
                ni, nj = i + di, j + dj
                if ni <= n and nj <= m:
                    cand_c = cur_v + _cost(i, ni, j, nj) + 0.015 * abs(dj - di * ratio)
                    if cand_c < dp[ni][nj]:
                        dp[ni][nj] = cand_c
                        back[ni][nj] = (i, j)

    pairs: List[Tuple[List[int], List[int]]] = []
    ci, cj = n, m
    while ci > 0 or cj > 0:
        prev = back[ci][cj]
        if prev is None:
            break
        pi, pj = prev
        pairs.append((list(range(pi, ci)), list(range(pj, cj))))
        ci, cj = pi, pj
    pairs.reverse()
    return pairs


def map_cn_spans_to_en_spans(
    cn_text: str,
    en_text: str,
    zh_spans: Sequence[Tuple[int, int]],
) -> List[Tuple[int, int]]:
    """
    Map used Chinese character intervals `zh_spans` to corresponding English intervals
    using bilingual sentence-boundary DP alignment, keeping unused middle sentences unshaded.
    """
    n_cn = len(cn_text or "")
    n_en = len(en_text or "")
    if n_cn == 0 or n_en == 0 or not zh_spans:
        return []

    cn_sents = _split_cn_sents_with_spans(cn_text)
    en_sents = _split_en_sents_with_spans(en_text)
    pairs = _align_cn_en_sentences(cn_sents, en_sents)

    en_spans_out: List[Tuple[int, int]] = []
    for zs, ze in zh_spans:
        if zs <= 3 and ze >= n_cn - 2:
            en_spans_out.append((0, n_en))
            continue

        matched_en_idxs: List[int] = []
        if pairs:
            for ci_list, ei_list in pairs:
                c_a = cn_sents[ci_list[0]][0]
                c_b = cn_sents[ci_list[-1]][1]
                ov = min(ze, c_b) - max(zs, c_a)
                c_len = max(1, c_b - c_a)
                if ov > 0 and (ov >= 4 or ov / c_len >= 0.4):
                    matched_en_idxs.extend(ei_list)

        if matched_en_idxs:
            es = en_sents[min(matched_en_idxs)][0]
            ee = en_sents[max(matched_en_idxs)][1]
            while ee > es and en_text[ee - 1].isspace():
                ee -= 1
            if zs <= 3:
                es = 0
            if ze >= n_cn - 2:
                ee = n_en
            if ee > es:
                en_spans_out.append((es, ee))
        else:
            es, ee = quote_checker.locate_en_used_span(
                en_text,
                "",
                (zs, ze),
                n_cn,
                lib_cn=cn_text,
            )
            if ee > es:
                en_spans_out.append((es, ee))

    # Merge adjacent English spans ONLY if the corresponding Chinese spans had no substantial unshaded gap
    if len(en_spans_out) <= 1 or len(en_spans_out) != len(zh_spans):
        return _merge_spans(en_spans_out, max_gap=4)

    paired = sorted(zip(en_spans_out, zh_spans), key=lambda x: (x[0][0], x[0][1]))
    merged_en: List[List[int]] = [[paired[0][0][0], paired[0][0][1]]]
    prev_ze = paired[0][1][1]
    for (es, ee), (zs, ze) in paired[1:]:
        cn_gap_txt = cn_text[min(prev_ze, zs) : max(prev_ze, zs)] if zs > prev_ze else ""
        has_real_unshaded_cn_gap = len(normalize_cn_loose(cn_gap_txt)) >= 8
        if es < merged_en[-1][1] or (es <= merged_en[-1][1] + 4 and not has_real_unshaded_cn_gap):
            merged_en[-1][1] = max(merged_en[-1][1], ee)
        else:
            merged_en.append([es, ee])
        prev_ze = max(prev_ze, ze)
    return [(a, b) for a, b in merged_en]


# ---------------------------------------------------------------------------
# Match Hymns to Master Rows
# ---------------------------------------------------------------------------


def match_hymns_to_master(
    matched_hymns: Sequence[Dict[str, Any]],
    master_data: Dict[str, Any],
) -> Dict[str, Any]:
    """
    Match every stanza of every compilation-matched hymn to CN-EN master paragraphs.
    Returns:
      {
        "hymn_records": [...],
        "unmatched_stanzas": [...],
        "warnings": [...],
      }
    """
    articles: List[Dict[str, Any]] = master_data.get("articles") or []
    lib_index: quote_checker.BilingualLibraryIndex = master_data["lib_index"]

    hymn_records: List[Dict[str, Any]] = []
    unmatched_stanzas: List[Dict[str, Any]] = []
    warnings: List[Dict[str, Any]] = []

    for h in matched_hymns:
        full_title = h["full_title"]
        cit = h.get("citation") or ""
        short_src = h.get("short_source") or full_title
        stanzas: List[str] = h.get("stanzas") or []
        cited_rows = _find_cited_article_rows(cit, articles)

        # row_key -> {"row": dict, "zh_spans": [...]}
        row_acc: Dict[Tuple[int, int, int], Dict[str, Any]] = {}
        pending_unmatched_stanzas: List[Tuple[int, str, List[str]]] = []

        for st_idx, raw_stanza in enumerate(stanzas, 1):
            st_clean = _strip_leading_hymn_num(raw_stanza)
            if not st_clean:
                continue

            # Split ellipsis if present, then sentences
            sub_chunks = [c.strip() for c in _ELLIPSIS_RE.split(st_clean) if len(normalize_cn_loose(c)) >= 2]
            if not sub_chunks:
                sub_chunks = [st_clean]

            matched_any = False
            pref_pkey = ""
            cursor_off = 0

            # Fast whole-stanza exact/near-exact check inside cited_rows (handles omitted leading vocatives cleanly)
            if cited_rows and len(sub_chunks) == 1:
                whole_hit = _match_sentence_in_rows(st_clean, cited_rows)
                if whole_hit is not None:
                    r_obj, sp, sim = whole_hit
                    if sim >= 0.90:
                        r_key = tuple(r_obj["sort_key"])
                        row_acc.setdefault(r_key, {"row": r_obj, "zh_spans": []})["zh_spans"].append(sp)
                        matched_any = True

            # Sentence-by-sentence match inside cited_rows (handles non-contiguous lyric excerpts!)
            if not matched_any and cited_rows:
                sent_hits_ok = 0
                all_sents: List[str] = []
                for chunk in sub_chunks:
                    all_sents.extend(split_cn_sentences(chunk) or [chunk])
                for sent in all_sents:
                    s_hit = _match_sentence_in_rows(
                        sent,
                        cited_rows,
                        preferred_para_key=pref_pkey,
                        min_raw_offset=cursor_off,
                    )
                    if s_hit is not None:
                        r_obj, sp, _ = s_hit
                        r_key = tuple(r_obj["sort_key"])
                        row_acc.setdefault(r_key, {"row": r_obj, "zh_spans": []})["zh_spans"].append(sp)
                        pref_pkey = r_obj["para_key"]
                        cursor_off = sp[1]
                        sent_hits_ok += 1
                if sent_hits_ok > 0:
                    matched_any = True
                    if sent_hits_ok < len(all_sents):
                        warnings.append({
                            "type": "partial_stanza_match",
                            "requested_title": h.get("requested_title", full_title),
                            "selected_title": full_title,
                            "message": f"诗歌《{full_title}》第 {st_idx} 段匹配 {sent_hits_ok}/{len(all_sents)} 句。",
                        })

            # Full-index fallback via quote_checker if cited article missing or failed
            if not matched_any:
                fb_hits = quote_checker.match_quote_with_ellipsis_support(
                    st_clean,
                    "",
                    cit,
                    lib_index,
                )
                if fb_hits:
                    for fh in fb_hits:
                        r_obj = fh["row"]
                        r_key = tuple(r_obj["sort_key"])
                        row_acc.setdefault(r_key, {"row": r_obj, "zh_spans": []})["zh_spans"].append(fh["zh_span"])
                    matched_any = True
                    if not cited_rows:
                        warnings.append({
                            "type": "full_index_fallback",
                            "requested_title": h.get("requested_title", full_title),
                            "selected_title": full_title,
                            "message": f"诗歌《{full_title}》第 {st_idx} 段未按出处定位到文章，已通过全库检索匹配。",
                        })
                else:
                    # Sentence-level full-index fallback (also keep remaining unmatched sentences for Pass 2 article-scoped recovery!)
                    all_sents = []
                    for chunk in sub_chunks:
                        all_sents.extend(split_cn_sentences(chunk) or [chunk])
                    fb_sent_cnt = 0
                    missed_sents_for_pass2: List[str] = []
                    for sent in all_sents:
                        if len(normalize_cn_loose(sent)) < 4:
                            continue
                        sh = quote_checker.match_quote_to_library(sent, "", cit, lib_index)
                        if sh is not None:
                            r_obj = sh["row"]
                            r_key = tuple(r_obj["sort_key"])
                            row_acc.setdefault(r_key, {"row": r_obj, "zh_spans": []})["zh_spans"].append(sh["zh_span"])
                            fb_sent_cnt += 1
                        else:
                            missed_sents_for_pass2.append(sent)
                    if fb_sent_cnt > 0:
                        matched_any = True
                        if missed_sents_for_pass2:
                            pending_unmatched_stanzas.append((st_idx, st_clean, missed_sents_for_pass2))
                        warnings.append({
                            "type": "full_index_fallback",
                            "requested_title": h.get("requested_title", full_title),
                            "selected_title": full_title,
                            "message": f"诗歌《{full_title}》第 {st_idx} 段通过全库逐句匹配命中 {fb_sent_cnt}/{len(all_sents)} 句。",
                        })

            if not matched_any:
                all_s_p2: List[str] = []
                for chunk in sub_chunks:
                    all_s_p2.extend(split_cn_sentences(chunk) or [chunk])
                pending_unmatched_stanzas.append((st_idx, st_clean, all_s_p2 or [st_clean]))

        # Pass 2: Recover any missed opening/lyric-adapted stanza or sentence inside the article(s) ALREADY matched by other stanzas of this hymn!
        if pending_unmatched_stanzas:
            dom_art_idxs = {rk[0] for rk in row_acc}
            scoped_dom_rows: List[Dict[str, Any]] = []
            for a_idx in sorted(dom_art_idxs):
                if 0 <= a_idx < len(articles):
                    scoped_dom_rows.extend(articles[a_idx]["rows"])
            for st_idx_p2, st_clean_p2, sents_p2 in pending_unmatched_stanzas:
                recovered_p2 = False
                if scoped_dom_rows:
                    whole_p2 = _match_sentence_in_rows(st_clean_p2, scoped_dom_rows)
                    if whole_p2 is not None and whole_p2[2] >= 0.72:
                        r_obj_p2, sp_p2, _ = whole_p2
                        row_acc.setdefault(tuple(r_obj_p2["sort_key"]), {"row": r_obj_p2, "zh_spans": []})["zh_spans"].append(sp_p2)
                        recovered_p2 = True
                    else:
                        for s_p2 in sents_p2:
                            hit_p2 = _match_sentence_in_rows(s_p2, scoped_dom_rows)
                            if hit_p2 is not None:
                                r_obj_p2, sp_p2, _ = hit_p2
                                row_acc.setdefault(tuple(r_obj_p2["sort_key"]), {"row": r_obj_p2, "zh_spans": []})["zh_spans"].append(sp_p2)
                                recovered_p2 = True
                            else:
                                # Clause-level recovery for lyric-adapted sentences (e.g. `每个人来到人世间都有使命...`)
                                for cl_p2 in re.split(r"[，,；;\n]+", s_p2):
                                    if len(normalize_cn_loose(cl_p2)) >= 6:
                                        cl_hit = _match_sentence_in_rows(cl_p2, scoped_dom_rows)
                                        if cl_hit is not None and cl_hit[2] >= 0.80:
                                            r_obj_p2, sp_p2, _ = cl_hit
                                            row_acc.setdefault(tuple(r_obj_p2["sort_key"]), {"row": r_obj_p2, "zh_spans": []})["zh_spans"].append(sp_p2)
                                            recovered_p2 = True
                if not recovered_p2 and st_clean_p2 == "".join(sents_p2) or (not recovered_p2 and len(sents_p2) > 0 and all(s in st_clean_p2 for s in sents_p2)):
                    # Only report truly unmatched whole stanzas (skip partial sentence follow-ups that already logged)
                    if not any(w.get("type") == "full_index_fallback" and f"第 {st_idx_p2} 段" in w.get("message", "") for w in warnings):
                        unmatched_stanzas.append({
                            "hymn_title": full_title,
                            "stanza_idx": st_idx_p2,
                            "citation": cit,
                            "preview": st_clean_p2[:80],
                        })
                        warnings.append({
                            "type": "unmatched_stanza",
                            "requested_title": h.get("requested_title", full_title),
                            "selected_title": full_title,
                            "message": f"诗歌《{full_title}》第 {st_idx_p2} 段未在中英底稿中匹配到原文：{st_clean_p2[:40]}...",
                        })

        rows_out: List[Dict[str, Any]] = []
        for r_key in sorted(row_acc):
            item = row_acc[r_key]
            r_obj = item["row"]
            zh_sps = _merge_spans(item["zh_spans"], max_gap=4)
            en_sps = map_cn_spans_to_en_spans(r_obj["cn_text"], r_obj["en_text"], zh_sps)
            rows_out.append({
                "row": r_obj,
                "zh_spans": zh_sps,
                "en_spans": en_sps,
            })

        if rows_out:
            hymn_records.append({
                "full_title": full_title,
                "requested_title": h.get("requested_title", full_title),
                "citation": cit,
                "short_source": short_src,
                "rows": rows_out,
            })

    return {
        "hymn_records": hymn_records,
        "unmatched_stanzas": unmatched_stanzas,
        "warnings": warnings,
    }


# ---------------------------------------------------------------------------
# Step 5: Render Intermediate 2-Column CN-EN Shaded `.docx` & Optional Report
# ---------------------------------------------------------------------------


def _make_hymn_heading_para(text: str, is_first: bool = False) -> ET.Element:
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(pPr, f"{W}keepNext")
    ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
    ET.SubElement(
        pPr,
        f"{W}spacing",
        {f"{W}before": "0" if is_first else "160", f"{W}after": "40", f"{W}line": "400", f"{W}lineRule": "exact"},
    )
    r = ET.SubElement(p, f"{W}r")
    rPr = ET.SubElement(r, f"{W}rPr")
    ET.SubElement(
        rPr,
        f"{W}rFonts",
        {f"{W}ascii": "宋体", f"{W}eastAsia": "宋体", f"{W}hAnsi": "宋体", f"{W}cs": "宋体"},
    )
    ET.SubElement(rPr, f"{W}b")
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "24"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "24"})
    t = ET.SubElement(r, f"{W}t")
    if text.startswith(" ") or text.endswith(" "):
        t.attrib[docx_xml_utils.XML_SPACE] = "preserve"
    t.text = text
    return p


def _make_source_label_para(text: str) -> ET.Element:
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(pPr, f"{W}keepNext")
    ET.SubElement(pPr, f"{W}outlineLvl", {f"{W}val": "1"})
    ET.SubElement(
        pPr,
        f"{W}spacing",
        {f"{W}before": "0", f"{W}after": "40", f"{W}line": "360", f"{W}lineRule": "exact"},
    )
    r = ET.SubElement(p, f"{W}r")
    rPr = ET.SubElement(r, f"{W}rPr")
    ET.SubElement(
        rPr,
        f"{W}rFonts",
        {f"{W}ascii": "Georgia", f"{W}eastAsia": "宋体", f"{W}hAnsi": "Georgia", f"{W}cs": "Georgia"},
    )
    ET.SubElement(rPr, f"{W}b")
    ET.SubElement(rPr, f"{W}bCs")
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "22"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "22"})
    t = ET.SubElement(r, f"{W}t")
    if text.startswith(" ") or text.endswith(" "):
        t.attrib[docx_xml_utils.XML_SPACE] = "preserve"
    t.text = text
    return p


def render_hymn_bilingual_shaded_docx(
    hymn_records: Sequence[Dict[str, Any]],
    out_path: Union[str, Path],
) -> Path:
    """
    Render intermediate 2-column CN-EN `.docx` matching the answer structure:
      - Per hymn: heading paragraph (e.g. `17　第十七首诗歌标题`)
        + short source line (e.g. `起初-第二十六篇`)
        + 2-column bordered table with actual used Chinese & English spans shaded `#DDEBF7`.
    """
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")

    col_w = (5828, 8742)
    for idx, hrec in enumerate(hymn_records):
        body.append(_make_hymn_heading_para(hrec["full_title"], is_first=(idx == 0)))
        if hrec.get("short_source"):
            body.append(_make_source_label_para(hrec["short_source"]))
        tbl = quote_checker._make_bordered_table(col_w)
        for ritem in hrec["rows"]:
            row = ritem["row"]
            tr = ET.SubElement(tbl, f"{W}tr")
            tc_cn = quote_checker._make_shaded_cell(
                width_dxa=col_w[0],
                full_text=row["cn_text"],
                used_spans=[],
                is_english=False,
                first_line_indent=480,
            )
            if ritem["zh_spans"]:
                docx_xml_utils.apply_highlights_to_col3_cell(
                    tc_cn,
                    [(s, e, SOFT_BLUE_MARK) for s, e in ritem["zh_spans"] if e > s],
                )
            tc_en = quote_checker._make_shaded_cell(
                width_dxa=col_w[1],
                full_text=row["en_text"],
                used_spans=[],
                is_english=True,
                first_line_indent=480,
            )
            if ritem["en_spans"]:
                docx_xml_utils.apply_highlights_to_col3_cell(
                    tc_en,
                    [(s, e, SOFT_BLUE_MARK) for s, e in ritem["en_spans"] if e > s],
                )
            tr.append(tc_cn)
            tr.append(tc_en)
        body.append(tbl)

    if not hymn_records:
        body.append(_make_hymn_heading_para("未匹配到任何可排查的诗歌段落", is_first=True))

    body.append(ET.Element(f"{W}p"))
    quote_checker._append_landscape_sectpr(body)
    return quote_checker._write_standard_word_package(Path(out_path).resolve(), doc_root)


def render_hymn_warnings_report_docx(
    out_path: Union[str, Path],
    title_match_res: Dict[str, Any],
    master_match_res: Dict[str, Any],
) -> Optional[Path]:
    """Write an explicit `.docx` report when unmatched titles, TOC-only titles, variants, or unmatched stanzas exist."""
    all_warnings: List[Dict[str, Any]] = []
    all_warnings.extend(title_match_res.get("warnings") or [])
    all_warnings.extend(master_match_res.get("warnings") or [])
    if not all_warnings:
        return None

    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")

    body.append(_make_hymn_heading_para("诗歌改点排查异常与重名/变体提示报告", is_first=True))
    tbl = quote_checker._make_bordered_table((1800, 2600, 5200))
    hdr = ET.SubElement(tbl, f"{W}tr")
    for w_dxa, htxt in ((1800, "提示类别"), (2600, "涉及诗歌题目"), (5200, "详细说明")):
        hdr.append(
            quote_checker._make_shaded_cell(
                width_dxa=w_dxa,
                full_text=htxt,
                used_spans=[],
                is_english=False,
                first_line_indent=0,
                bold=True,
                header_fill="E2E8F0",
            )
        )

    type_labels = {
        "unmatched_title": "未匹配题目",
        "duplicate_or_multi_match": "重名/多处匹配",
        "variant_exists": "存在套曲/变体版本",
        "fuzzy_title": "模糊题名匹配",
        "partial_stanza_match": "段落部分句匹配",
        "full_index_fallback": "全库回退匹配",
        "unmatched_stanza": "歌词未匹配底稿",
        "master_unmatched_row": "最新底稿未找到段落",
    }

    for w in all_warnings:
        tr = ET.SubElement(tbl, f"{W}tr")
        lbl = type_labels.get(w.get("type", ""), w.get("type", "提示"))
        t_name = w.get("requested_title") or w.get("selected_title") or ""
        msg = w.get("message") or ""
        for w_dxa, val in ((1800, lbl), (2600, t_name), (5200, msg)):
            tr.append(
                quote_checker._make_shaded_cell(
                    width_dxa=w_dxa,
                    full_text=val,
                    used_spans=[],
                    is_english=False,
                    first_line_indent=0,
                )
            )
    body.append(tbl)
    body.append(ET.Element(f"{W}p"))
    quote_checker._append_portrait_sectpr(body)
    return quote_checker._write_standard_word_package(Path(out_path).resolve(), doc_root)


# ---------------------------------------------------------------------------
# End-to-End Pipeline Orchestrator
# ---------------------------------------------------------------------------


def run_hymn_revision_pipeline(
    hymn_titles: Union[str, Sequence[str]],
    compilation_docx: Union[str, Path] = "",
    master_path: Union[str, Path] = "",
    output_dir: Union[str, Path] = "",
    library_dir: Union[str, Path] = "",
    preshaded_summary_docx: Union[str, Path] = "",
    export_bilingual_only: bool = False,
    lang: str = "AUTO",
    doc_name: str = DEFAULT_HYMN_DOC_NAME,
    dual_outputs: bool = True,
    enable_ai: bool = True,
    strict_ai: bool = False,
    api_key: Union[str, List[str], Any] = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    balance_columns: bool = True,
    highlight_mode: Optional[str] = None,
    yellow_gap_words: int = 3,
    export_raw_trilingual: bool = True,
    write_report: bool = True,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Full Scenario 7 (诗歌改点) pipeline:
      - `master_path` (`最新中英底稿`) is ALWAYS required so output CN & EN text is 100% synced to the latest revisions!
      - Mode A (`preshaded_summary_docx` provided, or `compilation_docx` auto-detected as `诗歌选段汇总（带底色）.docx`):
        1. Strictly match requested hymn titles against the pre-shaded CN-EN summary `.docx` (reference only for
           paragraph identity & `#DDEBF7` shaded excerpt boundaries; missing hymns report `带底色汇总稿中未找到该诗歌`,
           or fall back to `compilation_docx` if also provided);
        2. Match those reference paragraphs against `master_path` (`最新中英底稿`) via `master_sync`, updating
           all CN & EN text (with revisions accepted to latest final text) while preserving the exact shaded range;
      - Mode B (`compilation_docx` + `master_path`):
        1. Strictly match hymn titles in Chinese compilation `.docx` (body only, ignoring TOC);
        2. Match lyrics against `master_path` (`最新中英底稿`) and render 2-column CN-EN shaded (`#DDEBF7`) `.docx`.
      - Finally, if `export_bilingual_only=False`, match the updated CN-EN shaded `.docx` against `library_dir`
        (`目标语种三语总库目录`) via `pipeline.run_oneclick_pipeline(...)`.
    """
    def _log(msg: str) -> None:
        if log_fn is not None:
            log_fn(msg)

    def _prog(pct: float, stage: str) -> None:
        if progress_fn is not None:
            progress_fn(pct, stage)

    out_s = str(output_dir or "").strip()
    if not out_s:
        raise ValueError("请选择或拖入「输出保存目录」（必选项，不能为空）。")
    out_d = Path(out_s).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = docx_xml_utils.sanitize_filename_part(
        (date_str or "").strip() or datetime.now().strftime("%Y%m%d"),
        fallback=datetime.now().strftime("%Y%m%d"),
        max_len=16,
    )

    # 1. Parse hymn titles
    if isinstance(hymn_titles, str):
        titles_list = parse_hymn_titles_multiline(hymn_titles)
    else:
        titles_list = parse_hymn_titles_multiline("\n".join(str(x) for x in hymn_titles))
    if not titles_list:
        raise ValueError("请先输入或导入至少一个需要排查的诗歌题目。")

    # Validate required `master_path` (`最新中英底稿`) across ALL modes!
    master_s = str(master_path or "").strip()
    if not master_s or not Path(master_s).exists():
        raise FileNotFoundError("请选择或拖入有效的「最新中英底稿 (文件/目录)」（必选项，用于同步提取修订后的最新中英内容）。")

    # Validate `library_dir` upfront when running full trilingual pipeline
    lib_s = str(library_dir or "").strip()
    if not export_bilingual_only and (not lib_s or not Path(lib_s).is_dir()):
        raise FileNotFoundError(f"请选择或拖入有效的「目标语种三语总库目录」（必选项）：{library_dir}")

    # Detect pre-shaded CN-EN summary mode (`诗歌选段汇总（带底色）.docx`) vs Chinese compilation `.docx`
    eff_preshaded = str(preshaded_summary_docx or "").strip()
    comp_s = str(compilation_docx or "").strip()
    if not eff_preshaded and comp_s and Path(comp_s).is_file() and is_preshaded_hymn_summary_docx(comp_s):
        eff_preshaded = comp_s
        comp_s = ""

    has_valid_preshaded = bool(eff_preshaded and Path(eff_preshaded).is_file())
    has_valid_comp = bool(comp_s and Path(comp_s).is_file())
    if not has_valid_preshaded and not has_valid_comp:
        raise FileNotFoundError("请提供「中英带底色选段汇总 (.docx)」或「中文诗歌定稿汇总 (.docx)」（二选一必选其一）。")

    if has_valid_preshaded:
        _prog(6.0, f"正在从带底色选段汇总提取选段与底色范围参照（共 {len(titles_list)} 首待查诗歌）...")
        _log(f"▶ [1/3] 从参照稿《{Path(eff_preshaded).name}》按严格歌名提取选段与底色范围（共 {len(titles_list)} 首待查诗歌）...")
        ps_data = parse_preshaded_hymn_summary_docx(eff_preshaded)
        _log(f"  📚 带底色选段汇总解析完成：共收录 {ps_data['entry_count']} 首诗歌选段参照。")

        bilingual_path = docx_xml_utils.safe_join_output_file(
            out_d,
            f"诗歌排查中英标蓝底稿_{eff_date}.docx",
        )
        from security_utils import create_ephemeral_workdir

        tmp_ref_dir = create_ephemeral_workdir("hymn_preshaded_ref")
        try:
            raw_ref_path = tmp_ref_dir / "带底色选段参照提取稿.docx"
            ext_res = extract_hymns_from_preshaded_summary(titles_list, ps_data, raw_ref_path)
            unmatched_titles = list(ext_res["unmatched_titles"])
            all_warns = list(ext_res["warnings"])
            matched_hymns_cnt = int(ext_res["matched_hymns_count"])
            total_rows = int(ext_res["matched_rows_count"])

            # Optional fallback: if some hymns were absent from preshaded summary AND user ALSO supplied `中文诗歌定稿汇总`
            fallback_hymn_records: List[Dict[str, Any]] = []
            if unmatched_titles and has_valid_comp and Path(comp_s).resolve() != Path(eff_preshaded).resolve():
                miss_req_titles = [u["requested_title"] for u in unmatched_titles if u.get("requested_title")]
                _log(f"  ℹ️ 带底色汇总未收录 {len(miss_req_titles)} 首诗歌，正在使用《{Path(comp_s).name}》+《最新中英底稿》补充定位...")
                comp_fb = parse_hymn_compilation_docx(comp_s)
                tm_fb = match_hymn_titles_to_compilation(miss_req_titles, comp_fb)
                if tm_fb["matched"]:
                    master_data_fb = load_master_bilingual_articles(master_s, log_fn=log_fn)
                    mm_fb = match_hymns_to_master(tm_fb["matched"], master_data_fb)
                    fallback_hymn_records = list(mm_fb.get("hymn_records") or [])
                    if fallback_hymn_records and enable_ai:
                        import movie_script_processor as _movie_mod_fb

                        ai_fb_recs = [
                            {"row": ritem["row"], "merged_zh_spans": list(ritem["zh_spans"]), "merged_en_spans": list(ritem["en_spans"])}
                            for hrec in fallback_hymn_records
                            for ritem in hrec["rows"]
                        ]
                        ai_fb_refs = [ritem for hrec in fallback_hymn_records for ritem in hrec["rows"]]
                        _movie_mod_fb.align_movie_shaded_spans_with_ai(
                            para_records=ai_fb_recs,
                            api_key=api_key,
                            model=model,
                            api_mode=api_mode,
                            rotation_mode=rotation_mode,
                            enable_ai=bool(enable_ai),
                            align_target=False,
                            strict_ai=bool(strict_ai),
                            task_label="诗歌改点补充定位",
                            log_fn=log_fn,
                        )
                        for ritem_fb, ai_r_fb in zip(ai_fb_refs, ai_fb_recs):
                            c_sps = ai_r_fb.get("merged_en_spans")
                            if c_sps and len(c_sps) >= len(ritem_fb["en_spans"]):
                                ritem_fb["en_spans"] = c_sps
                    recovered_set = {m["requested_title"] for m in tm_fb["matched"]}
                    unmatched_titles = list(tm_fb["unmatched"])
                    all_warns = [
                        w for w in all_warns
                        if not (w.get("type") == "unmatched_title" and w.get("requested_title") in recovered_set)
                    ]
                    all_warns.extend(tm_fb.get("warnings") or [])
                    all_warns.extend(mm_fb.get("warnings") or [])
                    matched_hymns_cnt += len(fallback_hymn_records)
                    total_rows += sum(len(hr["rows"]) for hr in fallback_hymn_records)

            for w in all_warns:
                _log(f"  ⚠️ {w['message']}")
            _log(f"  ✅ 选段参照提取完成：命中 {matched_hymns_cnt} 首（{total_rows} 个段落） | 未找到 {len(unmatched_titles)} 首")

            if matched_hymns_cnt == 0:
                report_path_err = ""
                if write_report and all_warns:
                    rep_err = render_hymn_warnings_report_docx(
                        docx_xml_utils.safe_join_output_file(out_d, f"诗歌排查异常与未找到报告_{eff_date}.docx"),
                        {"warnings": all_warns},
                        {"warnings": []},
                    )
                    if rep_err is not None:
                        report_path_err = str(rep_err)
                miss_names = "、".join(f"《{u['requested_title']}》" for u in unmatched_titles)
                raise RuntimeError(
                    f"带底色汇总稿中未找到该诗歌：{miss_names}\n"
                    "请提供中文的诗歌定稿汇总与最新中英底稿后再继续进行。"
                    + (f"\n（已生成报告：{Path(report_path_err).name}）" if report_path_err else "")
                )

            # Step 2: Match extracted pre-shaded reference rows against `master_path` (`最新中英底稿`)
            # so CN & EN text are updated to the latest accepted revisions while preserving the exact shaded excerpt range!
            if raw_ref_path.is_file():
                _prog(22.0, "正在用参照选段匹配《最新中英底稿》，提取修订后的最新中英文本并保留底色范围...")
                _log(f"▶ [2/3] 用带底色参照段落匹配《最新中英底稿》（{Path(master_s).name}），同步提取最新修订后中英内容...")
                sync_res = master_sync.sync_pending_with_latest_master(
                    pending_docx=raw_ref_path,
                    latest_master_path=master_s,
                    output_dir=tmp_ref_dir,
                    date_str=eff_date,
                    log_fn=log_fn,
                )
                synced_docx_p = Path(sync_res["updated_docx_path"])
                shutil.copy2(synced_docx_p, bilingual_path)
                _log(
                    f"  ✅ 最新中英底稿提取同步完成：共匹配 {sync_res['matched_rows']} 段"
                    f"（更新为最新修订文字 {sync_res['updated_rows']} 段，底色范围保持准确）"
                )
                if int(sync_res.get("unmatched_rows", 0)) > 0:
                    unm_m_cnt = int(sync_res["unmatched_rows"])
                    warn_m_msg = (
                        f"有 {unm_m_cnt} 个带底色参照段落在所选《最新中英底稿》中未找到对应段落"
                        "（暂保留汇总稿原文字，请核对《最新中英底稿》是否包含对应卷次）"
                    )
                    _log(f"  ⚠️ {warn_m_msg}")
                    all_warns.append({
                        "type": "master_unmatched_row",
                        "requested_title": "最新中英底稿核对",
                        "selected_title": "",
                        "other_titles": [],
                        "message": warn_m_msg,
                    })
                if fallback_hymn_records:
                    fb_tmp_p = tmp_ref_dir / "_fb_comp_shaded.docx"
                    render_hymn_bilingual_shaded_docx(fallback_hymn_records, fb_tmp_p)
                    base_r, _, base_ns = docx_xml_utils.load_docx_xml(bilingual_path)
                    fb_r, _, _ = docx_xml_utils.load_docx_xml(fb_tmp_p)
                    base_body = base_r.find("w:body", NS)
                    fb_body = fb_r.find("w:body", NS)
                    sect_el = base_body.find("w:sectPr", NS)
                    ins_pos = list(base_body).index(sect_el) if sect_el is not None else len(list(base_body))
                    for ch_fb in list(fb_body):
                        if ch_fb.tag.split("}")[-1] != "sectPr":
                            base_body.insert(ins_pos, copy.deepcopy(ch_fb))
                            ins_pos += 1
                    docx_xml_utils.ensure_two_column_tables_and_landscape(base_r)
                    docx_xml_utils.save_docx_xml(bilingual_path, bilingual_path, base_r, base_ns)
            elif fallback_hymn_records:
                render_hymn_bilingual_shaded_docx(fallback_hymn_records, bilingual_path)
        finally:
            shutil.rmtree(tmp_ref_dir, ignore_errors=True)

        report_path_str = ""
        if write_report and all_warns:
            rep_p = render_hymn_warnings_report_docx(
                docx_xml_utils.safe_join_output_file(out_d, f"诗歌排查异常与未找到报告_{eff_date}.docx"),
                {"warnings": all_warns},
                {"warnings": []},
            )
            if rep_p is not None:
                report_path_str = str(rep_p)
                _log(f"  📋 已生成提示报告：{rep_p.name}")

        _log(f"  📄 已保存同步最新中英内容的带底色底稿：{bilingual_path.name}")
        saved_files = [str(bilingual_path)]
        if report_path_str:
            saved_files.append(report_path_str)

        if export_bilingual_only:
            _prog(100.0, "已同步最新中英底稿并导出两列中英带底色稿！")
            return {
                "mode": "bilingual_only",
                "used_preshaded_summary": True,
                "bilingual_docx_path": str(bilingual_path),
                "report_path": report_path_str,
                "saved_files": saved_files,
                "matched_hymns_count": matched_hymns_cnt,
                "matched_rows_count": total_rows,
                "unmatched_titles": unmatched_titles,
                "unmatched_stanzas": [],
                "warnings": all_warns,
                "up_words": 0,
                "rv_words": 0,
            }

        master_match = {"unmatched_stanzas": [], "warnings": []}
        title_match = {"warnings": all_warns}
        hymn_records_len = matched_hymns_cnt
        used_preshaded_flag = True
    else:
        used_preshaded_flag = False
        _prog(5.0, f"正在解析诗歌定稿汇总文档（共 {len(titles_list)} 首待查诗歌）...")
        _log(f"▶ [1/4] 解析待排查诗歌题目（共 {len(titles_list)} 首）并读取诗歌定稿汇总...")

        comp_data = parse_hymn_compilation_docx(compilation_docx)
        _log(
            f"  📚 诗歌汇总解析完成：正文共 {comp_data['body_title_count']} 首诗歌"
            f"（已自动过滤 {len(comp_data['toc_titles'])} 条目录/前置段落）"
        )

        title_match = match_hymn_titles_to_compilation(titles_list, comp_data)
        matched_hymns = title_match["matched"]
        unmatched_titles = title_match["unmatched"]
        for w in title_match["warnings"]:
            _log(f"  ⚠️ {w['message']}")
        _log(f"  ✅ 题目正文严格匹配完成：命中 {len(matched_hymns)} 首 | 未命中 {len(unmatched_titles)} 首")

        if not matched_hymns:
            report_p = (
                render_hymn_warnings_report_docx(
                    out_d / f"诗歌排查异常报告_{eff_date}.docx",
                    title_match,
                    {"warnings": []},
                )
                if write_report
                else None
            )
            miss_names = "、".join(f"《{u['requested_title']}》" for u in unmatched_titles)
            raise RuntimeError(
                f"在诗歌定稿汇总正文中未找到严格匹配的诗歌：{miss_names}"
                + (f"\n（已生成异常报告：{report_p.name}）" if report_p else "")
            )

        # 2. Index CN-EN master and match stanzas
        _prog(18.0, "正在检索最新中英底稿并定位歌词对应段落与起止范围...")
        _log("▶ [2/4] 加载最新中英底稿并匹配诗歌歌词（支持省略称呼与跨句节选）...")
        master_data = load_master_bilingual_articles(master_path, log_fn=log_fn)
        master_match = match_hymns_to_master(matched_hymns, master_data)
        hymn_records = master_match["hymn_records"]
        for w in master_match["warnings"]:
            _log(f"  ⚠️ {w['message']}")

        total_rows = sum(len(hr["rows"]) for hr in hymn_records)
        hymn_records_len = len(hymn_records)
        _log(f"  ✅ 中英底稿定位完成：共 {hymn_records_len} 首诗歌、{total_rows} 个原文段落")

        # 2.5 AI semantic CN->EN shading alignment for partial paragraphs
        if hymn_records:
            import movie_script_processor as _movie_mod

            ai_para_records: List[Dict[str, Any]] = []
            ai_row_refs: List[Dict[str, Any]] = []
            for hrec in hymn_records:
                for ritem in hrec["rows"]:
                    ai_para_records.append(
                        {
                            "row": ritem["row"],
                            "merged_zh_spans": list(ritem["zh_spans"]),
                            "merged_en_spans": list(ritem["en_spans"]),
                        }
                    )
                    ai_row_refs.append(ritem)

            _prog(26.0, "正在对齐诗歌选段的中英文浅蓝底色起止边界...")
            _movie_mod.align_movie_shaded_spans_with_ai(
                para_records=ai_para_records,
                api_key=api_key,
                model=model,
                api_mode=api_mode,
                rotation_mode=rotation_mode,
                enable_ai=bool(enable_ai),
                align_target=False,
                strict_ai=bool(strict_ai),
                task_label="诗歌改点选段对齐",
                log_fn=log_fn,
            )
            for ritem, ai_rec in zip(ai_row_refs, ai_para_records):
                cand_en_sps = ai_rec.get("merged_en_spans")
                # Guard: never allow an empty or fewer-span overwrite to drop opening/closing shaded blocks!
                if cand_en_sps and len(cand_en_sps) >= len(ritem["en_spans"]):
                    ritem["en_spans"] = cand_en_sps

        # 3. Render intermediate 2-column CN-EN shaded `.docx`
        _prog(35.0, "正在生成两列中英标浅蓝底色（#DDEBF7）诗歌底稿...")
        _log("▶ [3/4] 导出两列中英标浅蓝底色（#DDEBF7）中间稿...")
        bilingual_path = docx_xml_utils.safe_join_output_file(
            out_d,
            f"诗歌排查中英标蓝底稿_{eff_date}.docx",
        )
        bilingual_path = render_hymn_bilingual_shaded_docx(hymn_records, bilingual_path)
        _log(f"  📄 已保存两列中英标蓝底稿：{bilingual_path.name}")

        saved_files = [str(bilingual_path)]
        report_path_str = ""
        if write_report:
            rep_p = render_hymn_warnings_report_docx(
                docx_xml_utils.safe_join_output_file(out_d, f"诗歌排查异常与重名报告_{eff_date}.docx"),
                title_match,
                master_match,
            )
            if rep_p is not None:
                report_path_str = str(rep_p)
                saved_files.append(report_path_str)
                _log(f"  📋 已生成未匹配/变体提示报告：{rep_p.name}")

        if export_bilingual_only:
            _prog(100.0, "两列中英标浅蓝底稿导出完成！")
            return {
                "mode": "bilingual_only",
                "used_preshaded_summary": False,
                "bilingual_docx_path": str(bilingual_path),
                "report_path": report_path_str,
                "saved_files": saved_files,
                "matched_hymns_count": hymn_records_len,
                "matched_rows_count": total_rows,
                "unmatched_titles": unmatched_titles,
                "unmatched_stanzas": master_match["unmatched_stanzas"],
                "warnings": title_match["warnings"] + master_match["warnings"],
                "up_words": 0,
                "rv_words": 0,
            }

    # 4. Chain into `pipeline.run_oneclick_pipeline(...)`
    lib_s = str(library_dir or "").strip()
    if not lib_s or not Path(lib_s).is_dir():
        raise FileNotFoundError(f"找不到目标语种三语总库文件夹：{library_dir}")

    _prog(42.0, "正在衔接零散改点流水线，对比语种总库并生成三语诗歌改点稿...")
    _log("▶ [4/4] 衔接零散改点流水线（对比语种总库 → 黄/青标色 → 算字数输出定稿）...")

    def _sub_prog(pct: float, msg: str) -> None:
        _prog(42.0 + (pct / 100.0) * 58.0, msg)

    eff_doc_name = (doc_name or "").strip() or DEFAULT_HYMN_DOC_NAME
    pipe_res = pipeline.run_oneclick_pipeline(
        input_docx=str(bilingual_path),
        library_dir=lib_s,
        output_dir=str(out_d),
        api_key=api_key,
        model=model,
        api_mode=api_mode,
        rotation_mode=rotation_mode,
        lang=lang,
        doc_name=eff_doc_name,
        dual_outputs=bool(dual_outputs),
        enable_ai=bool(enable_ai),
        naming_mode="keep",
        balance_columns=bool(balance_columns),
        date_str=eff_date,
        log_fn=log_fn,
        progress_fn=_sub_prog,
        highlight_mode=highlight_mode,
        yellow_gap_words=yellow_gap_words,
        export_raw_trilingual=bool(export_raw_trilingual),
    )

    for fp in pipe_res.get("saved_files") or []:
        if fp and fp not in saved_files:
            saved_files.append(fp)

    _prog(100.0, "诗歌改点排查与三语定稿输出已完成！")
    return {
        "mode": "full_trilingual",
        "used_preshaded_summary": used_preshaded_flag,
        "bilingual_docx_path": str(bilingual_path),
        "report_path": report_path_str,
        "saved_files": saved_files,
        "step2_files": list(pipe_res.get("step2_files") or []),
        "lang_code": pipe_res.get("lang_code", ""),
        "matched_hymns_count": hymn_records_len,
        "matched_rows_count": total_rows,
        "unmatched_titles": unmatched_titles,
        "unmatched_stanzas": master_match["unmatched_stanzas"],
        "warnings": title_match["warnings"] + master_match["warnings"],
        "up_words": int(pipe_res.get("up_words", 0)),
        "rv_words": int(pipe_res.get("rv_words", 0)),
        "skipped_count": int(pipe_res.get("skipped_count", 0)),
        "used_local_fallback": bool(pipe_res.get("used_local_fallback", False)),
        "fallback_reason": pipe_res.get("fallback_reason", ""),
    }
