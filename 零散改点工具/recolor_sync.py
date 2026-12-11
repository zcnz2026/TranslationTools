import copy
from datetime import datetime
import json
import os
from pathlib import Path
import re
import shutil
import sys
from typing import Callable, Dict, List, Optional, Sequence, Tuple, Union
import xml.etree.ElementTree as ET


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
import step2_parse_reviewed  # noqa: E402
import step2_render_final  # noqa: E402
from ai_client import ApiKeyPool, align_step2_spans  # noqa: E402
from lang_registry import _CODE_ALIASES, find_lang_display_name, load_languages  # noqa: E402
from pipeline import (  # noqa: E402
    _disambiguate_batch_dest,
    _postprocess_rendered_docx,
    _prepare_optional_pool,
    _run_module_main,
    _script_supports_cli_flag,
    count_docx_col2_up_rv,
    emit_neighbor_report_if_needed,
    resolve_highlight_mode,
    run_neighbor_consistency_check,
)
from security_utils import create_ephemeral_workdir  # noqa: E402
from word_counter import (  # noqa: E402
    detect_lang_from_text,
    parse_doc_filename,
)

W = docx_xml_utils.W
NS = docx_xml_utils.NS
XML_SPACE = docx_xml_utils.XML_SPACE

_RV_ALIASES = frozenset({"cyan", "blue", "darkCyan"})
_WORD_CHAR_RE = re.compile(r"[A-Za-z0-9\u4e00-\u9fff\u3400-\u4dbf]")
_EN_WORD_SPLIT_RE = re.compile(r"(\S+|\s+)")
_LATIN_TOKEN_RE = re.compile(r"[a-zA-ZÀ-ÿĀ-žḀ-ỿ]+")

_SKIP_REPORT_TOKENS = (
    "总库未找到段落报告",
    "改点前后邻句核对预警报告",
    "查重结果明细报告",
    "全篇对比_英文无改点",
    "_提取三语原稿_",
    "_无改点版",
)

# High-precision function-word signatures for Latin-script target languages in Col 3
_LATIN_LANG_STOPWORDS: Dict[str, frozenset] = {
    "ID": frozenset({
        "yang", "dan", "tidak", "dengan", "untuk", "dalam", "kepada", "manusia",
        "tuhan", "mereka", "bahwa", "adalah", "akan", "dari", "pada", "itu", "ini",
        "karena", "atau", "sebagai", "dapat", "oleh", "jika", "hanya",
    }),
    "MS": frozenset({
        "kerana", "daripada", "bagaimana", "adakah", "selepas", "sahaja", "tetapi",
    }),
    "TL": frozenset({
        "ang", "mga", "nang", "hindi", "para", "kanyang", "diyos", "ito", "iyon",
        "kung", "upang", "dahil", "kanilang", "siya", "tayong", "walang", "kapag",
    }),
    "FR": frozenset({
        "les", "des", "dans", "pour", "avec", "pas", "plus", "sont", "dieu", "mais",
        "cette", "aux", "tout", "comme", "leur", "sans", "être", "fait", "même", "vous",
    }),
    "ES": frozenset({
        "los", "las", "del", "para", "una", "por", "como", "pero", "dios", "más",
        "sus", "esta", "todo", "cuando", "también", "entre", "sin", "sobre", "hombres",
    }),
    "PT": frozenset({
        "não", "uma", "para", "dos", "das", "pelo", "pela", "mais", "deus", "são",
        "como", "mas", "está", "isso", "também", "seus", "suas", "quando", "muito",
    }),
    "DE": frozenset({
        "der", "die", "das", "und", "nicht", "mit", "sich", "auf", "für", "ist",
        "gott", "dem", "den", "ein", "eine", "auch", "als", "werden", "menschen",
    }),
    "IT": frozenset({
        "che", "non", "per", "una", "sono", "della", "nella", "più", "dio", "delle",
        "degli", "questo", "questa", "anche", "essere", "loro", "tutto", "uomo",
    }),
    "NL": frozenset({
        "het", "een", "niet", "van", "voor", "met", "zijn", "maar", "ook", "naar",
        "door", "worden", "mensen", "deze", "geen", "hun", "heeft",
    }),
    "PL": frozenset({
        "nie", "się", "jest", "aby", "jako", "tylko", "przez", "jego", "oraz", "czy",
        "bóg", "boga", "ludzie", "który", "która", "tym", "tego",
    }),
    "RO": frozenset({
        "sunt", "care", "pentru", "este", "doar", "prin", "dumnezeu", "fost", "unui",
        "unei", "acest", "această", "oamenii", "când", "fără",
    }),
    "TR": frozenset({
        "bir", "için", "ile", "olan", "değil", "olarak", "tanrı", "insan", "gibi",
        "daha", "çok", "ancak", "kendi", "onların", "bunu",
    }),
    "SW": frozenset({
        "kwa", "katika", "lakini", "kama", "kuwa", "hii", "mungu", "watu", "wake",
        "yao", "zaidi", "bila", "kwamba", "hivyo", "ndani",
    }),
    "HU": frozenset({
        "hogy", "nem", "azt", "csak", "mint", "vagy", "isten", "ember", "pedig",
        "mert", "ezt", "még", "olyan", "által",
    }),
    "CS": frozenset({
        "které", "který", "jsou", "jako", "nebo", "když", "není", "bůh", "lidé", "jejich",
    }),
}


def resolve_recolor_input_files(
    input_paths: Union[str, Path, Sequence[Union[str, Path]]],
) -> List[Path]:
    """
    Resolve `input_paths` (single `.docx`, sequence of paths, `;`/`\\n`-delimited string, or directory)
    into an ordered, deduplicated list of `.docx` files suitable for recoloring.
    """
    raw_items: List[str] = []
    if isinstance(input_paths, (str, Path)):
        s = str(input_paths or "").strip()
        if s:
            for part in re.split(r"[;\r\n]+", s):
                clean_p = part.strip().strip('"').strip("'")
                if clean_p:
                    raw_items.append(clean_p)
    else:
        for x in (input_paths or []):
            if str(x or "").strip():
                raw_items.append(str(x).strip())

    def _nat_key(p: Path):
        return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", p.name)]

    def _is_skipped_dir_doc(filename: str) -> bool:
        nm = (filename or "").strip()
        if not nm or nm.startswith("~$") or nm.startswith("."):
            return True
        return any(tok in nm for tok in _SKIP_REPORT_TOKENS)

    resolved: List[Path] = []
    seen_norm: set = set()

    def _add(fp: Path) -> None:
        rp = fp.resolve()
        nk = os.path.normcase(str(rp))
        if nk not in seen_norm:
            seen_norm.add(nk)
            resolved.append(rp)

    for item in raw_items:
        p = Path(item)
        if not p.exists():
            continue
        rp = p.resolve()
        if rp.is_file():
            if rp.suffix.lower() == ".docx" and not rp.name.startswith("~$"):
                _add(rp)
        elif rp.is_dir():
            top_docs = sorted(
                (f for f in rp.glob("*.docx") if f.is_file() and not _is_skipped_dir_doc(f.name)),
                key=_nat_key,
            )
            if top_docs:
                for f in top_docs:
                    _add(f)
            else:
                sub_docs = sorted(
                    (f for f in rp.rglob("*.docx") if f.is_file() and not _is_skipped_dir_doc(f.name)),
                    key=_nat_key,
                )
                for f in sub_docs:
                    _add(f)
    return resolved


def _detect_lang_from_foreign_script_and_words(sample_text: str) -> str:
    """
    Detect canonical language code from target foreign column text using Unicode script blocks
    and high-signal function-word / diacritic profiles.
    """
    txt = (sample_text or "").strip()
    if not txt:
        return ""

    counts: Dict[str, int] = {}
    for ch in txt:
        cp = ord(ch)
        if 0xAC00 <= cp <= 0xD7A3 or 0x1100 <= cp <= 0x11FF:
            counts["KO"] = counts.get("KO", 0) + 1
        elif 0x3040 <= cp <= 0x30FF:
            counts["JA"] = counts.get("JA", 0) + 1
        elif 0x0E00 <= cp <= 0x0E7F:
            counts["TH"] = counts.get("TH", 0) + 1
        elif 0x1000 <= cp <= 0x109F:
            counts["MY"] = counts.get("MY", 0) + 1
        elif 0x1780 <= cp <= 0x17FF:
            counts["KM"] = counts.get("KM", 0) + 1
        elif 0x0E80 <= cp <= 0x0EFF:
            counts["LO"] = counts.get("LO", 0) + 1
        elif 0x0370 <= cp <= 0x03FF or 0x1F00 <= cp <= 0x1FFF:
            counts["GR"] = counts.get("GR", 0) + 1
        elif 0x0590 <= cp <= 0x05FF:
            counts["HE"] = counts.get("HE", 0) + 1
        elif 0x0530 <= cp <= 0x058F:
            counts["HY"] = counts.get("HY", 0) + 1
        elif 0x10A0 <= cp <= 0x10FF:
            counts["KA"] = counts.get("KA", 0) + 1
        elif 0x1200 <= cp <= 0x137F:
            counts["AM"] = counts.get("AM", 0) + 1
        elif 0x0980 <= cp <= 0x09FF:
            counts["BN"] = counts.get("BN", 0) + 1
        elif 0x0A00 <= cp <= 0x0A7F:
            counts["PA"] = counts.get("PA", 0) + 1
        elif 0x0B80 <= cp <= 0x0BFF:
            counts["TA"] = counts.get("TA", 0) + 1
        elif 0x0C00 <= cp <= 0x0C7F:
            counts["TE"] = counts.get("TE", 0) + 1
        elif 0x0900 <= cp <= 0x097F:
            counts["DEVA"] = counts.get("DEVA", 0) + 1
        elif 0x0600 <= cp <= 0x06FF or 0x0750 <= cp <= 0x077F:
            counts["ARAB"] = counts.get("ARAB", 0) + 1
        elif 0x0400 <= cp <= 0x04FF:
            counts["CYRL"] = counts.get("CYRL", 0) + 1
        elif 0x1EA0 <= cp <= 0x1EF9 or ch in "ăĂâÂđĐơƠưƯ":
            counts["VI_DIAC"] = counts.get("VI_DIAC", 0) + 1

    # Check non-Latin scripts first
    non_latin_keys = [k for k in counts if k != "VI_DIAC"]
    if non_latin_keys:
        top_script = max(non_latin_keys, key=lambda k: counts[k])
        if counts[top_script] >= 6:
            if top_script == "DEVA":
                if any(tok in txt for tok in ("छ ", "छन्", "लाई", "गर्नु", "बाट", "भने")):
                    return "NE"
                return "HI"
            if top_script == "ARAB":
                if any(ch in txt for ch in ("ے", "ں", "ھ", "ٹ", "ڈ", "ڑ")):
                    return "UR"
                if any(ch in txt for ch in ("پ", "چ", "ژ", "گ", "ک", "ی")) and any(
                    w in txt for w in ("است", "های", "خدا", "چون", "اگر", "نیست")
                ):
                    return "FA"
                return "AR"
            if top_script == "CYRL":
                low_c = txt.lower()
                if any(ch in low_c for ch in ("іїєґ")) and sum(low_c.count(c) for c in "іїєґ") >= 3:
                    return "UK"
                if any(ch in low_c for ch in ("өү")) and sum(low_c.count(c) for c in "өү") >= 3:
                    return "MN"
                if any(w in f" {low_c} " for w in (" със ", " като ", " затова ", " са ", " няма ")):
                    return "BG"
                return "RU"
            return top_script

    if counts.get("VI_DIAC", 0) >= 3:
        return "VI"

    # Latin-script function-word scoring
    words = [m.group(0).lower() for m in _LATIN_TOKEN_RE.finditer(txt)]
    if len(words) < 4:
        return ""

    scores: Dict[str, int] = {}
    for code, sw_set in _LATIN_LANG_STOPWORDS.items():
        sc = sum(1 for w in words if w in sw_set)
        if sc > 0:
            scores[code] = sc

    if not scores:
        return ""

    best_code = max(scores, key=lambda k: (scores[k], 1 if k == "ID" else 0))
    if scores[best_code] >= 2:
        # Distinguish MS vs ID only if Malaysian-exclusive markers clearly appear
        if best_code == "ID" and scores.get("MS", 0) >= 3:
            return "MS"
        return best_code
    return ""


def _resolve_recolor_lang_code(
    explicit_lang: str,
    docx_path: Path,
    root: ET.Element,
    lang_entries: List[dict],
) -> str:
    known_codes = {str(e.get("code") or "").strip().upper() for e in lang_entries if e.get("code")}
    known_codes.update(_CODE_ALIASES.keys())

    raw_lang = (explicit_lang or "").strip()
    if raw_lang:
        head = re.split(r"[\s\-—–(（]", raw_lang, maxsplit=1)[0].strip().upper()
        if head and head != "AUTO":
            canon = _CODE_ALIASES.get(head, head)
            if canon != "XX":
                return canon

    parsed = parse_doc_filename(docx_path.stem, known_codes=known_codes, strip_draft_prefix=True)
    if parsed.get("existing_lang"):
        cand = _CODE_ALIASES.get(parsed["existing_lang"].upper(), parsed["existing_lang"].upper())
        if cand and cand != "XX":
            return cand

    meta_hit = detect_lang_from_text(f"{docx_path.stem} {docx_path.parent.name}", lang_entries)
    if meta_hit:
        return _CODE_ALIASES.get(meta_hit.upper(), meta_hit.upper())

    # Sample target foreign column text (Col 3 in 3-col tables, or Col 2 in 2-col bilingual tables)
    foreign_chunks: List[str] = []
    char_budget = 0
    for tr in root.findall(".//w:tbl/w:tr", NS):
        tcs = tr.findall("w:tc", NS)
        if len(tcs) < 2:
            continue
        tc_f = tcs[1] if len(tcs) == 2 else tcs[2]
        t_str = docx_xml_utils.get_cell_plain_text(tc_f).strip()
        if not t_str or t_str == docx_xml_utils.SKIPPED_ROW_MARKER:
            continue
        foreign_chunks.append(t_str)
        char_budget += len(t_str)
        if char_budget >= 3600:
            break

    sample_foreign = "\n".join(foreign_chunks)
    if sample_foreign:
        kw_hit = detect_lang_from_text(sample_foreign[:1200], lang_entries)
        if kw_hit:
            return _CODE_ALIASES.get(kw_hit.upper(), kw_hit.upper())
        script_hit = _detect_lang_from_foreign_script_and_words(sample_foreign)
        if script_hit:
            return _CODE_ALIASES.get(script_hit.upper(), script_hit.upper())

    return "XX"


def _set_run_highlight(r_el: ET.Element, hl_val: Optional[str]) -> None:
    rPr = r_el.find("w:rPr", NS)
    if hl_val is None:
        if rPr is not None:
            docx_xml_utils.remove_rpr_child(rPr, "highlight")
        return
    if rPr is None:
        rPr = ET.Element(f"{W}rPr")
        r_el.insert(0, rPr)
    docx_xml_utils.insert_rpr_child_ordered(rPr, ET.Element(f"{W}highlight", {f"{W}val": hl_val}))


def _get_run_text(r_el: ET.Element, is_del: bool = False) -> str:
    parts: List[str] = []
    for ch in r_el:
        loc = ch.tag.split("}")[-1]
        if is_del:
            if loc in ("delText", "t") and ch.text:
                parts.append(ch.text)
        else:
            if loc == "t" and ch.text:
                parts.append(ch.text)
        if loc in ("tab", "br", "cr"):
            parts.append(" ")
        elif loc == "noBreakHyphen":
            parts.append("-")
    return "".join(parts)


def _split_plain_run_words(r_el: ET.Element) -> List[Tuple[str, bool]]:
    """Split a plain `<w:r>`'s text into `(chunk, has_word_chars)` pieces preserving exact text."""
    txt = _get_run_text(r_el, is_del=False)
    if not txt:
        return []
    out: List[Tuple[str, bool]] = []
    for m in _EN_WORD_SPLIT_RE.finditer(txt):
        tok = m.group(0)
        out.append((tok, bool(_WORD_CHAR_RE.search(tok))))
    return out


def _clone_plain_run_with_text(template_r: ET.Element, text: str, hl_val: Optional[str]) -> ET.Element:
    new_r = ET.Element(f"{W}r")
    old_rPr = template_r.find("w:rPr", NS)
    if old_rPr is not None:
        new_r.append(copy.deepcopy(old_rPr))
    t_el = ET.Element(f"{W}t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t_el.set(XML_SPACE, "preserve")
    t_el.text = text
    new_r.append(t_el)
    _set_run_highlight(new_r, hl_val)
    return new_r


def _expand_punct_only_yellow_islands_in_para(p_el: ET.Element, up_color: str, target_words: int = 3) -> None:
    """
    If a paragraph in Col 2 has an isolated `yellow` island containing ONLY punctuation/spaces
    (0 alphanumeric/CJK characters, e.g. user edited `,` -> `;`), expand `yellow` onto ~`target_words`
    adjacent plain `<w:r>` words in `p_el` WITHOUT modifying or splitting any `<w:ins>`/`<w:del>` element.
    """
    children = list(p_el)
    if not children:
        return

    # Inspect top-level items of p_el to find yellow islands
    def _item_info(el: ET.Element) -> Tuple[str, str, Optional[str]]:
        loc = el.tag.split("}")[-1]
        if loc == "r":
            rPr = el.find("w:rPr", NS)
            hl_el = rPr.find("w:highlight", NS) if rPr is not None else None
            hv = hl_el.attrib.get(f"{W}val") if hl_el is not None else None
            return "r", _get_run_text(el, is_del=False), hv
        if loc in ("ins", "del", "moveTo", "moveFrom"):
            is_d = loc in ("del", "moveFrom")
            sub_rs = el.findall(".//w:r", NS)
            txt = "".join(_get_run_text(r, is_del=is_d) for r in sub_rs)
            hvs = set()
            for r in sub_rs:
                rPr = r.find("w:rPr", NS)
                hl_el = rPr.find("w:highlight", NS) if rPr is not None else None
                if hl_el is not None and hl_el.attrib.get(f"{W}val"):
                    hvs.add(hl_el.attrib.get(f"{W}val"))
            hv = up_color if up_color in hvs else (next(iter(hvs)) if hvs else None)
            return loc, txt, hv
        return "other", "", None

    infos = [_item_info(ch) for ch in children]
    n = len(children)
    i = 0
    replacements: Dict[int, List[ET.Element]] = {}

    while i < n:
        kind, txt, hv = infos[i]
        if hv == up_color:
            j = i
            island_txt_parts = []
            while j < n and (infos[j][2] == up_color or infos[j][0] == "other"):
                if infos[j][2] == up_color:
                    island_txt_parts.append(infos[j][1])
                j += 1
            island_txt = "".join(island_txt_parts)
            if island_txt.strip() and not _WORD_CHAR_RE.search(island_txt):
                need = target_words
                # Expand left into immediately preceding unhighlighted plain `<w:r>`s
                left_idx = i - 1
                while left_idx >= 0 and need > 0:
                    lk, ltxt, lhv = infos[left_idx]
                    if lk == "other":
                        left_idx -= 1
                        continue
                    if lk != "r" or lhv is not None or left_idx in replacements:
                        break
                    pieces = _split_plain_run_words(children[left_idx])
                    word_positions = [idx_p for idx_p, (_, is_w) in enumerate(pieces) if is_w]
                    if not word_positions:
                        _set_run_highlight(children[left_idx], up_color)
                        infos[left_idx] = (lk, ltxt, up_color)
                        left_idx -= 1
                        continue
                    if len(word_positions) <= need:
                        _set_run_highlight(children[left_idx], up_color)
                        infos[left_idx] = (lk, ltxt, up_color)
                        need -= len(word_positions)
                        left_idx -= 1
                    else:
                        cut_pos = word_positions[-need]
                        pre_txt = "".join(t for t, _ in pieces[:cut_pos])
                        hl_txt = "".join(t for t, _ in pieces[cut_pos:])
                        new_els = []
                        if pre_txt:
                            new_els.append(_clone_plain_run_with_text(children[left_idx], pre_txt, None))
                        if hl_txt:
                            new_els.append(_clone_plain_run_with_text(children[left_idx], hl_txt, up_color))
                        replacements[left_idx] = new_els
                        need = 0
                        break

                # If still need words, expand right into immediately following unhighlighted plain `<w:r>`s
                right_idx = j
                while right_idx < n and need > 0:
                    rk, rtxt, rhv = infos[right_idx]
                    if rk == "other":
                        right_idx += 1
                        continue
                    if rk != "r" or rhv is not None or right_idx in replacements:
                        break
                    pieces = _split_plain_run_words(children[right_idx])
                    word_positions = [idx_p for idx_p, (_, is_w) in enumerate(pieces) if is_w]
                    if not word_positions:
                        _set_run_highlight(children[right_idx], up_color)
                        infos[right_idx] = (rk, rtxt, up_color)
                        right_idx += 1
                        continue
                    if len(word_positions) <= need:
                        _set_run_highlight(children[right_idx], up_color)
                        infos[right_idx] = (rk, rtxt, up_color)
                        need -= len(word_positions)
                        right_idx += 1
                    else:
                        last_w_pos = word_positions[need - 1]
                        hl_txt = "".join(t for t, _ in pieces[: last_w_pos + 1])
                        post_txt = "".join(t for t, _ in pieces[last_w_pos + 1 :])
                        new_els = []
                        if hl_txt:
                            new_els.append(_clone_plain_run_with_text(children[right_idx], hl_txt, up_color))
                        if post_txt:
                            new_els.append(_clone_plain_run_with_text(children[right_idx], post_txt, None))
                        replacements[right_idx] = new_els
                        need = 0
                        break
            i = j
        else:
            i += 1

    if replacements:
        for idx_c in sorted(replacements.keys(), reverse=True):
            old_ch = children[idx_c]
            pos = list(p_el).index(old_ch)
            p_el.remove(old_ch)
            for offset, new_ch in enumerate(replacements[idx_c]):
                p_el.insert(pos + offset, new_ch)


def _smart_complete_col2_highlights_in_cell(
    tc_diff: ET.Element,
    up_color: str = "yellow",
    rv_color: str = "cyan",
    yellow_gap_words: int = 3,
    is_cn_2col: bool = False,
) -> None:
    """
    100% preserve Col 2 text & `<w:ins>`/`<w:del>` revisions while smartly normalizing highlights:
      - Normalize RV highlight aliases (`blue`/`darkCyan` -> `rv_color`).
      - Strip isolated pure-whitespace-only highlight islands (0 visible/deleted non-space chars).
      - Auto-highlight any unhighlighted substantive `<w:ins>`/`<w:del>` run (`rv_color` if directly
        inside a cyan span, else `up_color`).
      - Expand punctuation-only `yellow` islands to ~3 surrounding English words.
      - Bridge unhighlighted gaps of `<= yellow_gap_words` words between two `yellow` spans in the same `<w:p>`.
    """
    skip_meta = {"rPrChange", "pPrChange", "tblPrChange", "trPrChange", "tcPrChange"}

    for p_el in tc_diff.findall("w:p", NS):
        pPr = p_el.find("w:pPr", NS)
        if pPr is not None:
            p_rPr = pPr.find("w:rPr", NS)
            if p_rPr is not None:
                docx_xml_utils.remove_rpr_child(p_rPr, "highlight")

        records: List[dict] = []

        def _collect_runs(container: ET.Element, rev_kind: str = "none", rev_parent: Optional[ET.Element] = None) -> None:
            for ch in container:
                loc = ch.tag.split("}")[-1]
                if loc in skip_meta:
                    continue
                if loc in ("ins", "moveTo"):
                    _collect_runs(ch, "ins", ch)
                elif loc in ("del", "moveFrom"):
                    _collect_runs(ch, "del", ch)
                elif loc == "r":
                    is_d = rev_kind == "del"
                    txt = _get_run_text(ch, is_del=is_d)
                    if not txt:
                        continue
                    rPr = ch.find("w:rPr", NS)
                    hl_el = rPr.find("w:highlight", NS) if rPr is not None else None
                    raw_hl = (hl_el.attrib.get(f"{W}val") or "").strip() if hl_el is not None else ""
                    if raw_hl == up_color:
                        norm_hl: Optional[str] = up_color
                    elif raw_hl in _RV_ALIASES or raw_hl == rv_color:
                        norm_hl = rv_color
                        if raw_hl != rv_color:
                            _set_run_highlight(ch, rv_color)
                    else:
                        norm_hl = None
                    records.append({
                        "r": ch,
                        "rev_kind": rev_kind,
                        "rev_parent": rev_parent,
                        "text": txt,
                        "hl": norm_hl,
                    })
                else:
                    _collect_runs(ch, rev_kind, rev_parent)

        _collect_runs(p_el)
        if not records:
            continue

        # 1. Remove isolated pure-whitespace-only highlight islands
        idx = 0
        while idx < len(records):
            if records[idx]["hl"] is not None:
                h_cur = records[idx]["hl"]
                j = idx
                grp_txt = []
                while j < len(records) and records[j]["hl"] == h_cur:
                    grp_txt.append(records[j]["text"])
                    j += 1
                if not "".join(grp_txt).strip():
                    for k in range(idx, j):
                        records[k]["hl"] = None
                        _set_run_highlight(records[k]["r"], None)
                idx = j
            else:
                idx += 1

        # 2. Auto-highlight unhighlighted substantive `<w:ins>` / `<w:del>` runs
        parent_text_cache: Dict[int, str] = {}
        for i_rec, rec in enumerate(records):
            if rec["rev_kind"] not in ("ins", "del") or rec["hl"] is not None:
                continue
            if not rec["text"].strip():
                continue
            rp = rec["rev_parent"]
            if rp is not None:
                pid = id(rp)
                if pid not in parent_text_cache:
                    is_d_p = rec["rev_kind"] == "del"
                    parent_text_cache[pid] = "".join(
                        _get_run_text(sub_r, is_del=is_d_p) for sub_r in rp.findall(".//w:r", NS)
                    )
                full_rev_txt = parent_text_cache[pid]
            else:
                full_rev_txt = rec["text"]

            if not is_cn_2col and docx_xml_utils.is_pure_pronoun_tag_op(rec["rev_kind"], full_rev_txt):
                continue

            # Determine if directly sandwiched inside an RV (`cyan`) sentence
            prev_hl = None
            for p_i in range(i_rec - 1, -1, -1):
                if records[p_i]["text"].strip():
                    prev_hl = records[p_i]["hl"]
                    break
            next_hl = None
            for n_i in range(i_rec + 1, len(records)):
                if records[n_i]["text"].strip():
                    next_hl = records[n_i]["hl"]
                    break

            chosen_hl = rv_color if (prev_hl == rv_color and next_hl == rv_color) else up_color
            rec["hl"] = chosen_hl
            _set_run_highlight(rec["r"], chosen_hl)

        # 3. Expand punctuation-only yellow islands onto ~3 surrounding English words
        if not is_cn_2col:
            _expand_punct_only_yellow_islands_in_para(p_el, up_color=up_color, target_words=3)
            # Re-collect records after any plain `<w:r>` boundary splits
            records.clear()
            _collect_runs(p_el)

        # 4. Bridge pure whitespace between identically highlighted runs & `<= yellow_gap_words` between yellow spans
        for i_rec in range(1, len(records) - 1):
            if records[i_rec]["hl"] is None and not records[i_rec]["text"].strip():
                h_l = records[i_rec - 1]["hl"]
                h_r = records[i_rec + 1]["hl"]
                if h_l is not None and h_l == h_r:
                    records[i_rec]["hl"] = h_l
                    _set_run_highlight(records[i_rec]["r"], h_l)

        clamped_gap = max(0, int(yellow_gap_words if yellow_gap_words is not None else 3))
        if clamped_gap > 0:
            i_g = 0
            while i_g < len(records):
                if records[i_g]["hl"] == up_color:
                    j_g = i_g + 1
                    has_rv_between = False
                    vis_gap_parts: List[str] = []
                    while j_g < len(records) and records[j_g]["hl"] != up_color:
                        if records[j_g]["hl"] == rv_color:
                            has_rv_between = True
                            break
                        if records[j_g]["rev_kind"] != "del":
                            vis_gap_parts.append(records[j_g]["text"])
                        j_g += 1
                    if not has_rv_between and j_g < len(records) and j_g > i_g + 1:
                        gap_str = "".join(vis_gap_parts)
                        gap_wc = (
                            len(re.findall(r"[\u4e00-\u9fff]|[A-Za-z0-9]+", gap_str))
                            if is_cn_2col
                            else docx_xml_utils.count_msword_en_words(gap_str)
                        )
                        if gap_wc <= clamped_gap:
                            for k_g in range(i_g + 1, j_g):
                                records[k_g]["hl"] = up_color
                                _set_run_highlight(records[k_g]["r"], up_color)
                            i_g = j_g
                            continue
                i_g += 1


def _strip_old_col1_marks_in_cell(tc_cn: ET.Element, strip_underlines: bool = True) -> None:
    """
    Clean stale revision underlines (`u:single`) on Col 1 Chinese when `strip_underlines=True`,
    while STRICTLY PRESERVING Col 1's existing background shadings (`<w:shd>`, e.g. `#DAE9F7`/`#DDEBF7`),
    highlights (`<w:highlight>`), `#0000FF` blue, `#FF0000` red, bold, comments, and CJK font.
    """
    if not strip_underlines:
        return

    for p_el in tc_cn.findall("w:p", NS):
        pPr = p_el.find("w:pPr", NS)
        if pPr is not None:
            p_rPr = pPr.find("w:rPr", NS)
            if p_rPr is not None:
                docx_xml_utils.remove_rpr_child(p_rPr, "u")

    for r_el in tc_cn.findall(".//w:r", NS):
        rPr = r_el.find("w:rPr", NS)
        if rPr is not None:
            docx_xml_utils.remove_rpr_child(rPr, "u")


def _strip_old_col3_marks_in_cell(tc_foreign: ET.Element) -> None:
    """
    Clean old revision marks on Col 3 Foreign (`#D9EEF7` light-blue shading and `yellow`/`lightGray`/`cyan`
    highlights) while strictly preserving `#0000FF` blue, `#FF0000` red, bold, italic, comments, and foreign font.
    """
    tcPr = tc_foreign.find("w:tcPr", NS)
    if tcPr is not None:
        shd = tcPr.find("w:shd", NS)
        if shd is not None:
            tcPr.remove(shd)

    for p_el in tc_foreign.findall("w:p", NS):
        pPr = p_el.find("w:pPr", NS)
        if pPr is not None:
            p_shd = pPr.find("w:shd", NS)
            if p_shd is not None:
                pPr.remove(p_shd)
            p_rPr = pPr.find("w:rPr", NS)
            if p_rPr is not None:
                docx_xml_utils.remove_rpr_child(p_rPr, "highlight")
                docx_xml_utils.remove_rpr_child(p_rPr, "shd")

    for r_el in tc_foreign.findall(".//w:r", NS):
        rPr = r_el.find("w:rPr", NS)
        if rPr is not None:
            docx_xml_utils.remove_rpr_child(rPr, "highlight")
            docx_xml_utils.remove_rpr_child(rPr, "shd")


def _preprocess_recolor_working_copy(
    src_docx: Path,
    dst_working_docx: Path,
    up_color: str,
    rv_color: str,
    yellow_gap_words: int,
    refresh_col1_underlines: bool = True,
) -> Tuple[ET.Element, Optional[ET.Element]]:
    """
    Build a preprocessed working copy `.docx` ready for `step2_parse_reviewed` + `step2_render_final`:
      - 100% preserves Col 1 existing shadings (`#DAE9F7`/`#DDEBF7`) & highlights (only refreshing `u:single` when requested);
      - 100% preserves Col 2 text & `<w:ins>`/`<w:del>` revisions and blue/red font colors;
      - Enforces explicit non-CJK Western font (`Georgia` / original Western font) on all Col 2 runs;
      - Smartly completes unhighlighted revisions & bridges `<= yellow_gap_words` yellow gaps in Col 2;
      - Completely strips stale revision highlights/shading from Col 3 before re-syncing.
    """
    root, _, ns_pairs = docx_xml_utils.load_docx_xml(src_docx)
    styles_root = docx_xml_utils.load_docx_styles_xml(src_docx)
    comments_root = docx_xml_utils.load_docx_comments_xml(src_docx)

    for tbl in root.findall(".//w:tbl", NS):
        for tr in tbl.findall("w:tr", NS):
            tcs = tr.findall("w:tc", NS)
            if len(tcs) < 2:
                continue
            if len(tcs) == 2:
                if docx_xml_utils.get_cell_plain_text(tcs[1]).strip() == docx_xml_utils.SKIPPED_ROW_MARKER:
                    continue
                _smart_complete_col2_highlights_in_cell(
                    tcs[0],
                    up_color=up_color,
                    rv_color=rv_color,
                    yellow_gap_words=yellow_gap_words,
                    is_cn_2col=True,
                )
                _strip_old_col3_marks_in_cell(tcs[1])
            else:
                if docx_xml_utils.get_cell_plain_text(tcs[2]).strip() == docx_xml_utils.SKIPPED_ROW_MARKER:
                    continue
                _strip_old_col1_marks_in_cell(tcs[0], strip_underlines=refresh_col1_underlines)
                docx_xml_utils.enforce_col2_western_fonts_in_cell(tcs[1], styles_root=styles_root)
                _smart_complete_col2_highlights_in_cell(
                    tcs[1],
                    up_color=up_color,
                    rv_color=rv_color,
                    yellow_gap_words=yellow_gap_words,
                    is_cn_2col=False,
                )
                _strip_old_col3_marks_in_cell(tcs[2])

    docx_xml_utils.save_docx_xml(src_docx, dst_working_docx, root, ns_pairs, comments_root=comments_root)
    return root, styles_root


def run_recolor_sync(
    input_paths: Union[str, Path, Sequence[Union[str, Path]]],
    output_dir: Union[str, Path],
    api_key: Union[str, List[str], ApiKeyPool] = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    lang: str = "AUTO",
    enable_ai: bool = True,
    highlight_mode: str = "all_three",
    yellow_gap_words: int = 3,
    exclude_blue_font: bool = False,
    balance_columns: bool = True,
    dual_outputs: bool = False,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> dict:
    """
    Standalone target-language highlight synchronization engine (`同步标记目标语颜色`):
      - Preserves 100% of Col 2 text, `<w:ins>`/`<w:del>` track changes, Western fonts, and blue/red text;
      - Auto-completes missing yellow highlights on manually added Col 2 revisions & bridges yellow gaps;
      - Strips stale revision underlines/shading/highlights on Col 1 & Col 3 while keeping blue/red text & comments;
      - Re-aligns Col 2 UP (`yellow`) & RV (`cyan`) spans to Col 3 Foreign (and Col 1 per `highlight_mode`),
        checks neighbor sentence consistency, and recalculates UP/RV word counts (honoring `exclude_blue_font`).
    """
    input_files = resolve_recolor_input_files(input_paths)
    if not input_files:
        raise FileNotFoundError(f"未在输入路径中找到可处理的 .docx 文档：{input_paths}")

    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)

    eff_hl_mode, use_hl, highlight_col1 = resolve_highlight_mode(highlight_mode, highlight_colors=True)
    eff_enable_ai = bool(enable_ai and use_hl)
    pool_or_keys, eff_rot, has_keys, effective_ai = _prepare_optional_pool(
        api_key=api_key,
        rotation_mode=rotation_mode,
        enable_ai=eff_enable_ai,
    )

    eff_date = docx_xml_utils.sanitize_filename_part(
        (date_str or "").strip() or datetime.now().strftime("%Y%m%d"),
        fallback=datetime.now().strftime("%Y%m%d"),
        max_len=16,
    )

    cfg = docx_xml_utils.load_config()
    col2_up = cfg.get("col2_up_highlight", "yellow")
    col2_rv = cfg.get("col2_rv_highlight", "cyan")
    lang_entries = load_languages()
    known_codes = {str(e.get("code") or "").strip().upper() for e in lang_entries if e.get("code")}
    known_codes.update(_CODE_ALIASES.keys())

    supports_no_bal = _script_supports_cli_flag(
        step2_render_final, "--no-balance-columns", "balance_trilingual_table_widths"
    )
    supports_no_hl2 = _script_supports_cli_flag(step2_render_final, "--no-highlight-colors")
    supports_no_col1 = _script_supports_cli_flag(step2_render_final, "--no-col1-highlights")
    supports_preserve_col1 = _script_supports_cli_flag(step2_render_final, "--preserve-col1-marks")
    supports_excl_blue = _script_supports_cli_flag(step2_render_final, "--exclude-blue-font")
    step2_native_v17 = supports_no_bal and callable(getattr(docx_xml_utils, "format_up_rv_count_tag", None))

    total_docs = len(input_files)
    is_batch = total_docs > 1
    translator_dir = (out_d / "给译者版") if (is_batch and dual_outputs) else out_d
    archive_dir = (out_d / "完整留底版") if (is_batch and dual_outputs) else out_d

    saved_files: List[str] = []
    file_results: List[dict] = []
    all_neighbor_warnings: List[dict] = []
    total_up_words = 0
    total_rv_words = 0
    total_excl_blue_words = 0
    any_local_fallback = False
    last_fb_reason = ""
    last_lang_code = "XX"
    last_doc_label = "Document"

    if use_hl and (not enable_ai or not has_keys):
        raise RuntimeError(
            "「同步标记目标语颜色」需要配置有效的 AI API Key 才能精准对齐多语种位置（当前未填写 API Key 或未启用 AI）。\n"
            "为避免离线估算导致目标语言标错位置，已停止处理，请先在「系统设置」配置可用的 API Key 后重试。"
        )

    for doc_idx, inp_p in enumerate(input_files):
        base_pct = 4.0 + (doc_idx / max(1, total_docs)) * 92.0
        span_pct = 92.0 / max(1, total_docs)

        if log_fn:
            log_fn(f"\n🎨 === [{doc_idx + 1}/{total_docs}] 正在同步标记目标语颜色：{inp_p.name} ===")
        if progress_fn:
            progress_fn(base_pct, f"[{doc_idx + 1}/{total_docs}] 正在预处理并清理旧标记：{inp_p.name}...")

        tmp_root = create_ephemeral_workdir(f"recolor_{doc_idx + 1}")
        try:
            working_draft = tmp_root / "_recolor_working_draft.docx"
            workdir = tmp_root / "work"
            workdir.mkdir(parents=True, exist_ok=True)

            pre_root, _ = _preprocess_recolor_working_copy(
                src_docx=inp_p,
                dst_working_docx=working_draft,
                up_color=col2_up,
                rv_color=col2_rv,
                yellow_gap_words=yellow_gap_words,
                refresh_col1_underlines=bool(highlight_col1),
            )

            det_lang = _resolve_recolor_lang_code(
                explicit_lang=lang,
                docx_path=inp_p,
                root=pre_root,
                lang_entries=lang_entries,
            )
            if det_lang != "XX":
                last_lang_code = det_lang

            parsed_nm = parse_doc_filename(inp_p.stem, known_codes=known_codes, strip_draft_prefix=True)
            doc_label = docx_xml_utils.sanitize_filename_part(
                parsed_nm.get("orig_name") or inp_p.stem,
                fallback="Document",
                max_len=140,
            )
            last_doc_label = doc_label

            # 1. Parse Col 2 yellow/cyan spans from preprocessed working copy
            argv2a = [
                "step2_parse_reviewed.py",
                "--draft", str(working_draft),
                "--workdir", str(workdir),
            ]
            _run_module_main(step2_parse_reviewed.main, argv2a, log_fn=log_fn)

            tasks_path = workdir / "step2_align_tasks.json"
            tasks_data = json.loads(tasks_path.read_text(encoding="utf-8"))
            total_spans = sum(len(r.get("spans", [])) for r in tasks_data.get("row_tasks", []))

            # 2. Align Col 2 spans to Col 3 Foreign (& Col 1 Chinese)
            s2_stats: dict = {}
            if not use_hl or total_spans == 0:
                alignments = {}
            else:
                def _align_prog(frac: float, msg: str, _b=base_pct, _s=span_pct, _i=doc_idx + 1):
                    if progress_fn:
                        progress_fn(_b + _s * (0.15 + frac * 0.65), f"[{_i}/{total_docs}] {msg}")

                lang_hint = find_lang_display_name(det_lang, lang_entries)
                alignments = align_step2_spans(
                    tasks_data=tasks_data,
                    find_fuzzy_fn=docx_xml_utils.find_fuzzy_substring_span,
                    api_key=pool_or_keys,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=eff_rot,
                    log_fn=log_fn,
                    progress_fn=_align_prog,
                    target_lang_hint=lang_hint,
                    enable_ai=effective_ai,
                    stats_out=s2_stats,
                    strict_ai=True,
                )
                if s2_stats.get("used_local_fallback") or not effective_ai:
                    any_local_fallback = True
                    last_fb_reason = s2_stats.get("fallback_reason") or last_fb_reason

            alignments_path = workdir / "step2_alignments.json"
            alignments_path.write_text(json.dumps(alignments, ensure_ascii=False, indent=2), encoding="utf-8")

            # 3. Check neighbor sentence consistency around UP & RV spans
            doc_nb_warnings: List[dict] = []
            if use_hl and total_spans > 0:
                doc_nb_warnings = run_neighbor_consistency_check(
                    tasks_data=tasks_data,
                    alignments=alignments,
                    source_doc_name=inp_p.name,
                    api_key=pool_or_keys,
                    model=model,
                    api_mode=api_mode,
                    rotation_mode=eff_rot,
                    enable_ai=effective_ai,
                    log_fn=log_fn,
                )
                if doc_nb_warnings:
                    all_neighbor_warnings.extend(doc_nb_warnings)

            # 4. Render final recolored `.docx` output(s) via temporary stage folder to avoid any in-place collision
            stage_out = tmp_root / "stage_out"
            stage_out.mkdir(parents=True, exist_ok=True)

            if dual_outputs:
                variants = [
                    ("", "--remove-unchanged-tables", translator_dir),
                    ("" if is_batch else "_完整留底版", None, archive_dir),
                ]
            else:
                variants = [
                    ("", None, out_d),
                ]

            doc_saved_paths: List[str] = []
            doc_up: Optional[int] = None
            doc_rv: Optional[int] = None
            doc_excl_blue = 0

            for v_idx, (suffix, filter_flag, dest_folder) in enumerate(variants):
                v_stage = stage_out / f"v_{v_idx}"
                v_stage.mkdir(parents=True, exist_ok=True)
                target_lbl = f"{doc_label}{suffix}"
                argv2b = [
                    "step2_render_final.py",
                    "--tasks", str(tasks_path),
                    "--alignments", str(alignments_path),
                    "--outdir", str(v_stage),
                    "--lang", det_lang,
                    "--doc-name", target_lbl,
                    "--date", eff_date,
                ]
                if filter_flag:
                    argv2b.append(filter_flag)
                if not balance_columns and supports_no_bal:
                    argv2b.append("--no-balance-columns")
                if not use_hl and supports_no_hl2:
                    argv2b.append("--no-highlight-colors")
                elif use_hl and not highlight_col1 and supports_no_col1:
                    argv2b.append("--no-col1-highlights")
                if supports_preserve_col1:
                    argv2b.append("--preserve-col1-marks")
                if exclude_blue_font and supports_excl_blue:
                    argv2b.append("--exclude-blue-font")

                out_txt = _run_module_main(step2_render_final.main, argv2b, log_fn=log_fn)
                m = re.search(r"Final Document Saved:\s*(.+)", out_txt)
                if not m:
                    raise RuntimeError(f"写出重标色文档失败：{inp_p.name}")

                raw_saved = Path(m.group(1).strip())
                staged_p, u_w, r_w = _postprocess_rendered_docx(
                    saved_path=raw_saved,
                    lang_code=det_lang,
                    target_label=target_lbl,
                    date_yyyymmdd=eff_date,
                    balance_columns=bool(balance_columns),
                    step2_native_v17=step2_native_v17,
                    highlight_colors=bool(use_hl),
                    step2_supports_no_hl=supports_no_hl2,
                    exclude_blue_font=bool(exclude_blue_font),
                )

                if v_idx == 0 and exclude_blue_font and use_hl and staged_p.is_file():
                    try:
                        ex_r, _, _ = docx_xml_utils.load_docx_xml(staged_p)
                        ex_s = docx_xml_utils.load_docx_styles_xml(staged_p)
                        _, _, doc_excl_blue = count_docx_col2_up_rv(
                            ex_r,
                            styles_root=ex_s,
                            exclude_blue_font=True,
                            up_color=col2_up,
                            rv_color=col2_rv,
                        )
                    except Exception:
                        pass

                dest_folder.mkdir(parents=True, exist_ok=True)
                if is_batch:
                    final_dst = _disambiguate_batch_dest(dest_folder, staged_p.name, doc_label[:32])
                    # Guard against disambiguating over an earlier file only — allow overwriting if none in batch
                else:
                    final_dst = docx_xml_utils.safe_join_output_file(dest_folder, staged_p.name)
                    if final_dst.exists() and os.path.normcase(str(final_dst.resolve())) != os.path.normcase(str(inp_p.resolve())):
                        final_dst.unlink(missing_ok=True)
                    elif final_dst.exists() and os.path.normcase(str(final_dst.resolve())) == os.path.normcase(str(inp_p.resolve())):
                        final_dst.unlink(missing_ok=True)

                shutil.move(str(staged_p), str(final_dst))
                doc_saved_paths.append(str(final_dst))
                saved_files.append(str(final_dst))
                if v_idx == 0:
                    doc_up, doc_rv = int(u_w), int(r_w)

            doc_up_final = int(doc_up or 0)
            doc_rv_final = int(doc_rv or 0)
            total_up_words += doc_up_final
            total_rv_words += doc_rv_final
            total_excl_blue_words += int(doc_excl_blue)

            if log_fn:
                excl_note = f"（已排除蓝字 {doc_excl_blue} 词）" if (exclude_blue_font and doc_excl_blue > 0) else ""
                log_fn(
                    f"  ✅ 已完成重标色：{Path(doc_saved_paths[0]).name} "
                    f"[语种 {det_lang} | RV {doc_rv_final} words, UP {doc_up_final} words]{excl_note}"
                )

            file_results.append({
                "input_file": str(inp_p),
                "saved_files": doc_saved_paths,
                "lang_code": det_lang,
                "up_words": doc_up_final,
                "rv_words": doc_rv_final,
                "excluded_blue_words": int(doc_excl_blue),
                "total_spans": total_spans,
                "neighbor_warning_count": len(doc_nb_warnings),
            })
        finally:
            shutil.rmtree(tmp_root, ignore_errors=True)

    rep_lbl = last_doc_label if total_docs == 1 else f"同步标色{total_docs}篇"
    neighbor_report_path = emit_neighbor_report_if_needed(
        warnings=all_neighbor_warnings,
        out_dir=out_d,
        lang_code=last_lang_code,
        doc_label=rep_lbl,
        date_str=eff_date,
        log_fn=log_fn,
    )
    if neighbor_report_path and neighbor_report_path not in saved_files:
        saved_files.append(neighbor_report_path)

    if enable_ai and use_hl and not has_keys and not last_fb_reason:
        last_fb_reason = "未填写 API Key"

    if progress_fn:
        progress_fn(
            100.0,
            f"同步标记目标语颜色已完成：共处理 {total_docs} 份文档（UP {total_up_words} 词 / RV {total_rv_words} 词）！",
        )

    return {
        "saved_files": saved_files,
        "total_up_words": int(total_up_words),
        "total_rv_words": int(total_rv_words),
        "up_words": int(total_up_words),
        "rv_words": int(total_rv_words),
        "excluded_blue_words": int(total_excl_blue_words),
        "file_results": file_results,
        "neighbor_warnings": all_neighbor_warnings,
        "neighbor_report_path": neighbor_report_path,
        "used_local_fallback": bool(any_local_fallback),
        "fallback_reason": last_fb_reason,
    }
