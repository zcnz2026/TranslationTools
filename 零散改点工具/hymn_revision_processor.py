"""
Scenario 7 (诗歌改点): Hymn God's-Words Revision Processor (100% Python stdlib).

End-to-end workflow:
  1. Parse hymn title list from multiline text or `.docx` / `.txt`.
  2. Parse hymn compilation `.docx` (strictly distinguishing body hymn entries
     `Heading3` / `w:sz == 28` + lyric paragraphs + `——《...》` citations from TOC entries),
     reporting duplicate/variant titles (e.g. `【套曲版本】`) and unmatched titles explicitly.
  3. Locate matched hymn stanzas in the latest CN-EN master `.docx` or folder (preferring the
     cited article with part/section disambiguation, falling back to full `BilingualLibraryIndex`),
     handling omitted leading vocatives and partial-paragraph / multi-sentence excerpts.
  4. Map matched Chinese spans to English spans via bilingual sentence-boundary DP alignment
     with proper-noun / anchor cues (fallback to `sermon_checker.locate_en_used_span`).
  5. Render intermediate 2-column CN-EN `.docx` (`#DDEBF7` soft-blue shading on used spans).
  6. Optionally chain seamlessly into `pipeline.run_oneclick_pipeline(...)` against target-language
     trilingual library to output `{LANG}_update God's words in hymn_(RV X words, UP Y words)_{YYYYMMDD}.docx`
     plus optional unmatched/duplicate/variant report `.docx`.
"""

from datetime import datetime
import difflib
import os
from pathlib import Path
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union


def _ensure_skill_scripts_on_path() -> None:
    here = Path(__file__).resolve()
    candidates = [
        here.parent.parent / ".agents" / "skills" / "scattered-revision" / "scripts",
        here.parent / "skill_scripts",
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
import pipeline  # noqa: E402
import sermon_checker  # noqa: E402


W = docx_xml_utils.W
NS = docx_xml_utils.NS
SOFT_BLUE_SHD_HEX = "DDEBF7"
SOFT_BLUE_MARK = f"shd:{SOFT_BLUE_SHD_HEX}"
DEFAULT_HYMN_DOC_NAME = "update God's words in hymn"

_LEADING_NUM_RE = re.compile(r"^\s*\d{1,4}[\s\u3000\.．、]+")
_VARIANT_TAG_RE = re.compile(r"(?:【[^】]+】|\[[^\]]+\]|（[^）]*(?:版|套曲|合唱|独唱|朗诵)[^）]*）|\([^\)]*(?:版|套曲)[^\)]*\))\s*$")
_CITATION_LINE_RE = re.compile(r"^\s*(?:——|—{1,2}|-{2,})\s*(.+)$")
_ELLIPSIS_RE = re.compile(r"(?:……|…|\.{3,})")

_BI_ANCHORS: Tuple[Tuple[str, Tuple[str, ...]], ...] = (
    ("以色列", ("israel",)),
    ("迦南", ("canaan",)),
    ("东方", ("east",)),
    ("西方", ("west",)),
    ("撒但", ("satan",)),
    ("魔鬼", ("devil",)),
    ("大红龙", ("great red dragon", "red dragon")),
    ("耶和华", ("jehovah",)),
    ("弥赛亚", ("messiah",)),
    ("耶稣", ("jesus",)),
    ("基督", ("christ",)),
    ("圣灵", ("holy spirit",)),
    ("罗得", ("lot",)),
    ("挪亚", ("noah",)),
    ("秦国", ("qin",)),
    ("犹太", ("judea", "jew")),
    ("锡安", ("zion",)),
    ("非拉铁非", ("philadelphia",)),
    ("全能神", ("almighty god",)),
    ("肉身", ("flesh",)),
    ("国度", ("kingdom",)),
    ("荣耀", ("glory", "glorious")),
    ("审判", ("judgment", "judge", "judged")),
    ("饥寒", ("hunger and cold", "hungry", "cold")),
    ("白云", ("white cloud",)),
    ("夫子", ("master",)),
    ("社会学家", ("sociologist",)),
    ("科学", ("science",)),
    ("自由", ("freedom", "free")),
    ("民主", ("democracy",)),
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
    Convert full compilation citation e.g.
      `——《话・卷一　神的显现与作工・基督起初的发表・第二十六篇》`
    into short source label matching `1-1-1 神话系列` / answer format:
      `起初-第二十六篇`, `全宇-第六篇`, `神的显现带来了新的时代`, etc.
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
        if "基督起初的发表" in p:
            part_pfx = "起初"
        elif "神向全宇的说话" in p:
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
        if fk:
            by_full_key.setdefault(fk, []).append(ent)
        if ck:
            by_clean_key.setdefault(ck, []).append(ent)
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
        q_clean_k = _norm_hymn_title_key(_strip_leading_hymn_num(q_raw))
        q_base_s, _ = _strip_variant_tag(_strip_leading_hymn_num(q_raw))
        q_base_k = _norm_hymn_title_key(q_base_s)

        cands: List[Dict[str, Any]] = []
        match_mode = "exact"

        if q_full_k in by_full_key:
            cands = list(by_full_key[q_full_k])
        elif q_clean_k in by_clean_key:
            cands = list(by_clean_key[q_clean_k])
            if q_base_k in by_base_key and len(by_base_key[q_base_k]) > len(cands):
                extra_vars = [e for e in by_base_key[q_base_k] if e not in cands]
                if extra_vars:
                    warnings.append({
                        "type": "variant_exists",
                        "requested_title": q_raw,
                        "selected_title": cands[0]["full_title"],
                        "other_titles": [e["full_title"] for e in extra_vars],
                        "message": f"题目「{q_raw}」存在变体版本：{', '.join(e['full_title'] for e in extra_vars)}（已优先选用正文精确匹配「{cands[0]['full_title']}」）",
                    })
        elif q_base_k in by_base_key:
            cands = list(by_base_key[q_base_k])
            match_mode = "base_variant"

        if not cands and q_clean_k:
            # Fuzzy fallback across body titles only
            best_sim = 0.0
            best_ents: List[Dict[str, Any]] = []
            for ck, ent_list in by_clean_key.items():
                sim = difflib.SequenceMatcher(None, q_clean_k, ck, autojunk=False).ratio()
                if sim > best_sim:
                    best_sim = sim
                    best_ents = ent_list
            if best_sim >= 0.85 and best_ents:
                cands = list(best_ents)
                match_mode = f"fuzzy({best_sim:.2f})"
                warnings.append({
                    "type": "fuzzy_title",
                    "requested_title": q_raw,
                    "selected_title": cands[0]["full_title"],
                    "other_titles": [],
                    "message": f"题目「{q_raw}」通过模糊匹配命中正文「{cands[0]['full_title']}」（相似度 {best_sim:.2f}）",
                })

        if not cands:
            in_toc = (q_full_k in toc_clean_keys) or (q_clean_k in toc_clean_keys)
            reason = (
                "仅在目录中检测到该题目，正文中未找到对应歌词段落"
                if in_toc
                else "在诗歌定稿汇总正文中未找到该题目"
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


# ---------------------------------------------------------------------------
# Step 3: Index CN-EN Master `.docx` / Folder & Match Hymn Lyrics
# ---------------------------------------------------------------------------


def _parse_citation_hints(citation_line: str) -> Tuple[str, str]:
    """Return `(part_hint, leaf_clean)` from a citation string like `——《话・卷一...・基督起初的发表・第二十六篇》`."""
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
        if "基督起初的发表" in p:
            part_hint = "起初"
        elif "神向全宇的说话" in p:
            part_hint = "全宇"
        elif "奥秘" in p and "揭示" in p:
            part_hint = "揭示"
        elif "基督在众教会行走" in p:
            part_hint = "三部分"
    return part_hint, leaf_clean


def _detect_part_from_heading(heading_text: str, rel_path: str = "") -> str:
    combined = f"{rel_path} {heading_text}"
    if "基督起初的发表" in combined or "起初" in rel_path:
        return "起初"
    if "神向全宇的说话" in combined and "奥秘" not in combined:
        return "全宇"
    if ("奥秘" in combined and "揭示" in combined) or "揭示" in rel_path:
        return "揭示"
    if "基督在众教会行走" in combined or "三部分" in rel_path:
        return "三部分"
    return ""


def load_master_bilingual_articles(
    master_path: Union[str, Path],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """
    Load CN-EN master `.docx` file or directory into:
      - `articles`: part-aware list of articles & their `(row_idx, cn_text, en_text, tc_cn, tc_en)`
      - `lib_index`: `sermon_checker.BilingualLibraryIndex` for fast full-index fallback
    """
    mp = Path(master_path).resolve()
    if not mp.exists():
        raise FileNotFoundError(f"找不到最新中英底稿路径：{mp}")

    lib_index = sermon_checker.load_bilingual_library_index(mp, log_fn=log_fn)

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
                clean_art = sermon_checker._clean_library_article_display_title(art_title)
                rows_list: List[Dict[str, Any]] = []
                for ri, tr in enumerate(ch.findall("w:tr", NS)):
                    tcs = tr.findall("w:tc", NS)
                    if len(tcs) < 2:
                        continue
                    cn_txt = sermon_checker._extract_cell_text_accepted(tcs[0])
                    en_txt = sermon_checker._extract_cell_text_accepted(tcs[1])
                    cn_loose, loose_map = sermon_checker._build_cn_loose_with_map(cn_txt)
                    if not cn_loose:
                        continue
                    if (
                        ri == 0
                        and len(cn_txt.strip()) <= 90
                        and not any(p_c in cn_txt for p_c in "。？！；")
                        and sermon_checker._norm_lib_title_key(cn_txt) == sermon_checker._norm_lib_title_key(clean_art)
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
            exp_span = sermon_checker._expand_span_terminal_punct(r["cn_text"], raw_s, raw_e)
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
                exp_span = sermon_checker._expand_span_terminal_punct(r["cn_text"], raw_s, raw_e)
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
    if n == m:
        return [([i], [i]) for i in range(n)]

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
            es, ee = sermon_checker.locate_en_used_span(
                en_text,
                "",
                (zs, ze),
                n_cn,
                lib_cn=cn_text,
            )
            if ee > es:
                en_spans_out.append((es, ee))

    return _merge_spans(en_spans_out, max_gap=4)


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
    lib_index: sermon_checker.BilingualLibraryIndex = master_data["lib_index"]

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

            # Full-index fallback via sermon_checker if cited article missing or failed
            if not matched_any:
                fb_hits = sermon_checker.match_quote_with_ellipsis_support(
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
                    # Sentence-level full-index fallback
                    all_sents = []
                    for chunk in sub_chunks:
                        all_sents.extend(split_cn_sentences(chunk) or [chunk])
                    fb_sent_cnt = 0
                    for sent in all_sents:
                        if len(normalize_cn_loose(sent)) < 6:
                            continue
                        sh = sermon_checker.match_quote_to_library(sent, "", cit, lib_index)
                        if sh is not None:
                            r_obj = sh["row"]
                            r_key = tuple(r_obj["sort_key"])
                            row_acc.setdefault(r_key, {"row": r_obj, "zh_spans": []})["zh_spans"].append(sh["zh_span"])
                            fb_sent_cnt += 1
                    if fb_sent_cnt > 0:
                        matched_any = True
                        warnings.append({
                            "type": "full_index_fallback",
                            "requested_title": h.get("requested_title", full_title),
                            "selected_title": full_title,
                            "message": f"诗歌《{full_title}》第 {st_idx} 段通过全库逐句匹配命中 {fb_sent_cnt}/{len(all_sents)} 句。",
                        })

            if not matched_any:
                unmatched_stanzas.append({
                    "hymn_title": full_title,
                    "stanza_idx": st_idx,
                    "citation": cit,
                    "preview": st_clean[:80],
                })
                warnings.append({
                    "type": "unmatched_stanza",
                    "requested_title": h.get("requested_title", full_title),
                    "selected_title": full_title,
                    "message": f"诗歌《{full_title}》第 {st_idx} 段未在中英底稿中匹配到原文：{st_clean[:40]}...",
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
      - Per hymn: heading paragraph (e.g. `17　神是人唯一的救赎主`)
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
        tbl = sermon_checker._make_bordered_table(col_w)
        for ritem in hrec["rows"]:
            row = ritem["row"]
            tr = ET.SubElement(tbl, f"{W}tr")
            tc_cn = sermon_checker._make_shaded_cell(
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
            tc_en = sermon_checker._make_shaded_cell(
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
    sermon_checker._append_landscape_sectpr(body)
    return sermon_checker._write_standard_word_package(Path(out_path).resolve(), doc_root)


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
    tbl = sermon_checker._make_bordered_table((1800, 2600, 5200))
    hdr = ET.SubElement(tbl, f"{W}tr")
    for w_dxa, htxt in ((1800, "提示类别"), (2600, "涉及诗歌题目"), (5200, "详细说明")):
        hdr.append(
            sermon_checker._make_shaded_cell(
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
    }

    for w in all_warnings:
        tr = ET.SubElement(tbl, f"{W}tr")
        lbl = type_labels.get(w.get("type", ""), w.get("type", "提示"))
        t_name = w.get("requested_title") or w.get("selected_title") or ""
        msg = w.get("message") or ""
        for w_dxa, val in ((1800, lbl), (2600, t_name), (5200, msg)):
            tr.append(
                sermon_checker._make_shaded_cell(
                    width_dxa=w_dxa,
                    full_text=val,
                    used_spans=[],
                    is_english=False,
                    first_line_indent=0,
                )
            )
    body.append(tbl)
    body.append(ET.Element(f"{W}p"))
    sermon_checker._append_portrait_sectpr(body)
    return sermon_checker._write_standard_word_package(Path(out_path).resolve(), doc_root)


# ---------------------------------------------------------------------------
# End-to-End Pipeline Orchestrator
# ---------------------------------------------------------------------------


def run_hymn_revision_pipeline(
    hymn_titles: Union[str, Sequence[str]],
    compilation_docx: Union[str, Path],
    master_path: Union[str, Path],
    output_dir: Union[str, Path],
    library_dir: Union[str, Path] = "",
    export_bilingual_only: bool = False,
    lang: str = "AUTO",
    doc_name: str = DEFAULT_HYMN_DOC_NAME,
    dual_outputs: bool = True,
    enable_ai: bool = True,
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
      1) Parse requested hymn titles;
      2) Parse hymn compilation `.docx` (body only, ignoring TOC);
      3) Match lyrics against CN-EN master `.docx`/folder;
      4) Render intermediate 2-column CN-EN shaded (`#DDEBF7`) `.docx`;
      5) If `export_bilingual_only=False`, chain into `pipeline.run_oneclick_pipeline(...)`.
    """
    def _log(msg: str) -> None:
        if log_fn is not None:
            log_fn(msg)

    def _prog(pct: float, stage: str) -> None:
        if progress_fn is not None:
            progress_fn(pct, stage)

    out_d = Path(output_dir).resolve()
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
    _log(f"  ✅ 题目正文匹配完成：命中 {len(matched_hymns)} 首 | 未命中 {len(unmatched_titles)} 首")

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
        raise RuntimeError(
            "所有诗歌题目均未在诗歌定稿汇总正文中找到匹配项。"
            + (f"（已生成异常报告：{report_p.name}）" if report_p else "")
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
    _log(f"  ✅ 中英底稿定位完成：共 {len(hymn_records)} 首诗歌、{total_rows} 个神话段落")

    # 3. Render intermediate 2-column CN-EN shaded `.docx`
    _prog(35.0, "正在生成两列中英标浅蓝底色（#DDEBF7）诗歌底稿...")
    _log("▶ [3/4] 导出两列中英标浅蓝底色（#DDEBF7）中间稿...")
    bilingual_path = docx_xml_utils.safe_join_output_file(
        out_d,
        f"诗歌排查中英标蓝底稿_{eff_date}.docx",
    )
    bilingual_path = render_hymn_bilingual_shaded_docx(hymn_records, bilingual_path)
    _log(f"  📄 已保存两列中英标蓝底稿：{bilingual_path.name}")

    saved_files: List[str] = [str(bilingual_path)]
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
            "bilingual_docx_path": str(bilingual_path),
            "report_path": report_path_str,
            "saved_files": saved_files,
            "matched_hymns_count": len(hymn_records),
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
        "bilingual_docx_path": str(bilingual_path),
        "report_path": report_path_str,
        "saved_files": saved_files,
        "step2_files": list(pipe_res.get("step2_files") or []),
        "lang_code": pipe_res.get("lang_code", ""),
        "matched_hymns_count": len(hymn_records),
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
