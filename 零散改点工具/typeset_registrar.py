import copy
from datetime import datetime
import difflib
import heapq
import json
import os
from pathlib import Path
import re
import sys
import time
from typing import Callable, Dict, List, Optional, Sequence, Set, Tuple, Union
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts_tr() -> None:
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


_ensure_skill_scripts_tr()

try:
    import docx_xml_utils
except ImportError:
    docx_xml_utils = None  # type: ignore[assignment]

try:
    from ai_client import ApiKeyPool, call_gemini_json, get_shared_key_pool
except ImportError:
    ApiKeyPool = None  # type: ignore[assignment]
    call_gemini_json = None  # type: ignore[assignment]

W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_URI}}}"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# ---------------------------------------------------------------------------
# 1. Nine Fixed Section Categories & Multilingual Recognition
# ---------------------------------------------------------------------------

SECTION_CLASSIC_WORDS = '圣经中的话'
SECTION_CLASSIC_PRIMARY_WORDS = '圣经中神的话'
SECTION_PRIMARY_WORDS = '末世全能神的话语'
SECTION_RELATED_MOVIES = '相关电影'
SECTION_RELATED_MOVIE_EXTRACTS = '相关电影片段'
SECTION_RELATED_VIDEOS = '相关视频'
SECTION_RELATED_TESTIMONIES = '相关经历见证'
SECTION_RELATED_ARTICLES = '相关讲章'
SECTION_RELATED_HYMNS = '相关诗歌'

ALL_NINE_SECTIONS: Tuple[str, ...] = (
    SECTION_CLASSIC_WORDS,
    SECTION_CLASSIC_PRIMARY_WORDS,
    SECTION_PRIMARY_WORDS,
    SECTION_RELATED_MOVIES,
    SECTION_RELATED_MOVIE_EXTRACTS,
    SECTION_RELATED_VIDEOS,
    SECTION_RELATED_TESTIMONIES,
    SECTION_RELATED_ARTICLES,
    SECTION_RELATED_HYMNS,
)

SECTION_CHILD_REMARK_MAP: Dict[str, str] = {
    SECTION_RELATED_MOVIES: "电影标题",
    SECTION_RELATED_MOVIE_EXTRACTS: "电影片段标题",
    SECTION_RELATED_VIDEOS: "视频标题",
    SECTION_RELATED_TESTIMONIES: "经历见证标题",
    SECTION_RELATED_ARTICLES: '讲章标题',
    SECTION_RELATED_HYMNS: "诗歌标题",
}

# Normalized lowercase exact/phrase table across major languages
_MULTILINGUAL_SECTION_EXACT: Dict[str, str] = dict({'圣经中的话': '圣经中的话', '圣经中神的话': '圣经中神的话', '末世全能神的话语': '末世全能神的话语', '相关电影': '相关电影', '相关电影片段': '相关电影片段', '相关视频': '相关视频', '相关经历见证': '相关经历见证', '相关讲章': '相关讲章', '相关诗歌': '相关诗歌', 'words from the bible': '圣经中的话', "god's words from the bible": '圣经中神的话', 'god’s words from the bible': '圣经中神的话', 'words of almighty god of the last days': '末世全能神的话语', 'related movies': '相关电影', 'related movie extracts': '相关电影片段', 'related movie clips': '相关电影片段', 'related videos': '相关视频', 'related experiential testimonies': '相关经历见证', 'related sermons': '相关讲章', 'related hymns': '相关诗歌', 'szavak a bibliából': '圣经中的话', 'isten szavai a bibliából': '圣经中神的话', 'az utolsó napok mindenható istenének szavai': '末世全能神的话语', 'kapcsolódó filmek': '相关电影', 'kapcsolódó filmrészletek': '相关电影片段', 'kapcsolódó videók': '相关视频', 'kapcsolódó tapasztalati tanúságtételek': '相关经历见证', 'kapcsolódó prédikációk': '相关讲章', 'kapcsolódó énekek': '相关诗歌', 'palabras de la biblia': '圣经中的话', 'palabras de dios en la biblia': '圣经中神的话', 'palabras de dios todopoderoso de los últimos días': '末世全能神的话语', 'películas relacionadas': '相关电影', 'extractos de películas relacionados': '相关电影片段', 'fragmentos de películas relacionados': '相关电影片段', 'videos relacionados': '相关视频', 'vídeos relacionados': '相关视频', 'testimonios experienciales relacionados': '相关经历见证', 'sermones relacionados': '相关讲章', 'himnos relacionados': '相关诗歌', 'palavras da bíblia': '圣经中的话', 'palavras de deus da bíblia': '圣经中神的话', 'palavras de deus todo-poderoso dos últimos dias': '末世全能神的话语', 'filmes relacionados': '相关电影', 'trechos de filmes relacionados': '相关电影片段', 'testemunhos experienciais relacionados': '相关经历见证', 'sermões relacionados': '相关讲章', 'hinos relacionados': '相关诗歌', 'paroles de la bible': '圣经中的话', 'paroles de dieu dans la bible': '圣经中神的话', 'paroles de dieu tout-puissant des derniers jours': '末世全能神的话语', 'films associés': '相关电影', 'extraits de films associés': '相关电影片段', 'vidéos associées': '相关视频', "témoignages d'expérience associés": '相关经历见证', 'témoignages d’expérience associés': '相关经历见证', 'sermons associés': '相关讲章', 'hymnes associés': '相关诗歌', 'cantiques associés': '相关诗歌', 'worte aus der bibel': '圣经中的话', 'gottes worte aus der bibel': '圣经中神的话', 'worte des allmächtigen gottes der letzten tage': '末世全能神的话语', 'zugehörige filme': '相关电影', 'zugehörige filmausschnitte': '相关电影片段', 'zugehörige videos': '相关视频', 'zugehörige erfahrungszeugnisse': '相关经历见证', 'zugehörige predigten': '相关讲章', 'zugehörige hymnen': '相关诗歌', 'слова из библии': '圣经中的话', 'слова бога из библии': '圣经中神的话', 'слова всемогущего бога последних дней': '末世全能神的话语', 'связанные фильмы': '相关电影', 'связанные отрывки из фильмов': '相关电影片段', 'связанные видео': '相关视频', 'связанные свидетельства опыта': '相关经历见证', 'связанные проповеди': '相关讲章', 'связанные гимны': '相关诗歌', '성경 말씀': '圣经中的话', '성경 속 하나님의 말씀': '圣经中神的话', '말세 전능하신 하나님의 말씀': '末世全能神的话语', '관련 영화': '相关电影', '관련 영화 클립': '相关电影片段', '관련 동영상': '相关视频', '관련 간증': '相关经历见证', '관련 설교': '相关讲章', '관련 찬송': '相关诗歌', '聖書の中の言葉': '圣经中的话', '聖書の中の神の言葉': '圣经中神的话', '終わりの日の全能神の言葉': '末世全能神的话语', '関連映画': '相关电影', '関連映画抜粋': '相关电影片段', '関連動画': '相关视频', '関連体験証し': '相关经历见证', '関連説教': '相关讲章', '関連賛美歌': '相关诗歌'})


def classify_section_heading_text(text: str) -> Optional[str]:
    s = re.sub(r"\s+", " ", (text or "").strip())
    if not s or len(s) > 100:
        return None
    low = s.lower().rstrip(":：.")
    if low in _MULTILINGUAL_SECTION_EXACT:
        return _MULTILINGUAL_SECTION_EXACT[low]
    # Keyword stem heuristics for additional languages (ZH, RO, PL, BG, TR, ID, VI, NL, CS, etc.)
    if SECTION_RELATED_MOVIE_EXTRACTS in low:
        return SECTION_RELATED_MOVIE_EXTRACTS
    if SECTION_RELATED_MOVIES in low:
        return SECTION_RELATED_MOVIES
    if SECTION_RELATED_VIDEOS in low:
        return SECTION_RELATED_VIDEOS
    if SECTION_RELATED_TESTIMONIES in low:
        return SECTION_RELATED_TESTIMONIES
    if SECTION_RELATED_ARTICLES in low:
        return SECTION_RELATED_ARTICLES
    if SECTION_RELATED_HYMNS in low:
        return SECTION_RELATED_HYMNS
    if '末世全能神的话' in low:
        return SECTION_PRIMARY_WORDS
    if SECTION_CLASSIC_PRIMARY_WORDS in low:
        return SECTION_CLASSIC_PRIMARY_WORDS
    if SECTION_CLASSIC_WORDS in low:
        return SECTION_CLASSIC_WORDS
    if any(k in low for k in ("hymn", "ének", "himn", "hino", "cantique", "찬송", "賛美歌", "гимн", "pieśn", "imn", "lagu pujian", "thánh ca", "ilahi")):
        return SECTION_RELATED_HYMNS
    if any(k in low for k in ("filmrészlet", "movie extract", "movie clip", "extrait", "filmausschnitt", "отрывки из фильм", "fragmenty film", "cuplikan film", "trích đoạn phim")):
        return SECTION_RELATED_MOVIE_EXTRACTS
    if any(k in low for k in ("related movie", "kapcsolódó film", "películas relacionad", "filmes relacionad", "films associé", "связанные фильм", "film terkait", "phim liên quan")):
        return SECTION_RELATED_MOVIES
    if any(k in low for k in ("videó", "video", "vidéo", "видео", "wideo", "동영상", "動画")):
        if len(low) <= 45:
            return SECTION_RELATED_VIDEOS
    if any(k in low for k in ['prédikáció', 'sermon', 'sermón', 'sermão', 'predigt', 'проповед', 'kazani', 'predic', 'khotbah', 'bài giảng', '설교', '説教']):
        if len(low) <= 50:
            return SECTION_RELATED_ARTICLES
    if any(k in low for k in ("tanúságtétel", "testimon", "témoignage", "zeugnis", "свидетельств", "świadectw", "mărturi", "kesaksian", "chứng道", "간증", "証し")):
        if len(low) <= 65:
            return SECTION_RELATED_TESTIMONIES
    return None


# ---------------------------------------------------------------------------
# 2. Input Folder Discovery & Pairing (`pair_typeset_folders`)
# ---------------------------------------------------------------------------

_CN_NUM_CHARS = "一二三四五六七八九十百零〇"
_LEADING_OLD_NEW_RE = re.compile(r"^(?:旧|新|改前|改后|old|new)[\s_\-]*", re.IGNORECASE)
_TRAILING_DATE_RE = re.compile(r"[\s_\-]*(?:20\d{6}|\d{8})$")
_LEADING_INDEX_RE = re.compile(
    rf"^\s*(?:0*(\d{{1,3}}))?[\s_\-\.．、]*(?:([{_CN_NUM_CHARS}]{{1,4}})(?=[\s_\-\.．、]|$))?\s*(.*)$"
)
_NUMBERED_SUBTOPIC_RE = re.compile(
    r"^\s*(?:\d{1,3}[\.\s．、]|[a-zA-Z][\.\)]\s|[（\(]\d{1,3}[）\)]|[一二三四五六七八九十]+[、．\.\s]|[IVXLCDM]+[\.\s])"
)


def _is_skipped_docx_name(name: str) -> bool:
    nm = (name or "").strip()
    if not nm or nm.startswith("~$") or nm.startswith("."):
        return True
    low = nm.lower()
    if not low.endswith(".docx"):
        return True
    if any(k in nm for k in ("_对比稿", "对比稿_", "排版组登记改点", "改点登记表")):
        return True
    return False


def _parse_doc_key_info(filepath: Path) -> Dict:
    stem = filepath.stem.strip()
    starts_with_jiu = bool(re.match(r"^(?:旧|old[\s_\-])", stem, re.IGNORECASE))
    clean = _LEADING_OLD_NEW_RE.sub("", stem).strip()
    no_date = _TRAILING_DATE_RE.sub("", clean).strip()
    doc_heading = no_date or clean or stem
    m = _LEADING_INDEX_RE.match(no_date)
    num_str = m.group(1) or "" if m else ""
    cn_num = m.group(2) or "" if m else ""
    rest_title = (m.group(3) or no_date).strip(" _-.") if m else no_date

    cn_map = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}
    order_num = int(num_str) if num_str.isdigit() else cn_map.get(cn_num, 9999)
    sec_lbl = cn_num if cn_num else (str(int(num_str)) if num_str.isdigit() else doc_heading[:12])
    norm_core = re.sub(r"[\s_\-\.．、]+", "", (cn_num + rest_title) if rest_title else no_date).lower()
    return {
        "path": filepath.resolve(),
        "name": filepath.name,
        "starts_with_jiu": starts_with_jiu,
        "order_num": order_num,
        "num_str": str(int(num_str)) if num_str.isdigit() else "",
        "cn_num": cn_num,
        "section_label": sec_lbl,
        "doc_title": doc_heading,
        "doc_heading": doc_heading,
        "norm_core": norm_core,
    }


def pair_typeset_folders(
    before_dir: Union[str, Path],
    after_dir: Union[str, Path],
) -> Dict:
    b_dir = Path(before_dir).resolve()
    a_dir = Path(after_dir).resolve()
    if not b_dir.is_dir():
        raise FileNotFoundError(f"找不到【改前】文件夹：{b_dir}")
    if not a_dir.is_dir():
        raise FileNotFoundError(f"找不到【改后】文件夹：{a_dir}")

    b_infos = [_parse_doc_key_info(p) for p in sorted(b_dir.iterdir()) if p.is_file() and not _is_skipped_docx_name(p.name)]
    a_infos = [_parse_doc_key_info(p) for p in sorted(a_dir.iterdir()) if p.is_file() and not _is_skipped_docx_name(p.name)]

    b_infos.sort(key=lambda x: (x["order_num"], x["name"]))
    a_infos.sort(key=lambda x: (x["order_num"], x["name"]))

    used_a: Set[int] = set()
    pairs: List[Dict] = []
    unmatched_b: List[str] = []

    for bi in b_infos:
        matched_j = None
        # Stage 1: exact norm_core match
        for j, ai in enumerate(a_infos):
            if j not in used_a and bi["norm_core"] and bi["norm_core"] == ai["norm_core"]:
                matched_j = j
                break
        # Stage 2: exact order_num match (< 9999)
        if matched_j is None and bi["order_num"] < 9999:
            cands = [j for j, ai in enumerate(a_infos) if j not in used_a and ai["order_num"] == bi["order_num"]]
            if len(cands) == 1:
                matched_j = cands[0]
        # Stage 3: high fuzzy stem similarity
        if matched_j is None:
            best_sc, best_j = 0.0, None
            for j, ai in enumerate(a_infos):
                if j in used_a:
                    continue
                sc = difflib.SequenceMatcher(None, bi["norm_core"], ai["norm_core"]).ratio()
                if sc > best_sc:
                    best_sc, best_j = sc, j
            if best_j is not None and best_sc >= 0.72:
                matched_j = best_j

        if matched_j is not None:
            used_a.add(matched_j)
            ai = a_infos[matched_j]
            heading_txt = ai["doc_heading"] or bi["doc_heading"]
            pairs.append({
                "index": len(pairs) + 1,
                "section_label": ai["section_label"] or bi["section_label"] or str(len(pairs) + 1),
                "doc_title": heading_txt,
                "doc_heading": heading_txt,
                "before_path": bi["path"],
                "after_path": ai["path"],
                "_b_jiu": bi["starts_with_jiu"],
                "_a_jiu": ai["starts_with_jiu"],
            })
        else:
            unmatched_b.append(bi["name"])

    unmatched_a = [ai["name"] for j, ai in enumerate(a_infos) if j not in used_a]
    suspected_reversed = bool(
        pairs
        and sum(1 for p in pairs if p["_a_jiu"] and not p["_b_jiu"]) >= max(1, len(pairs) // 2)
    )
    for p in pairs:
        p.pop("_b_jiu", None)
        p.pop("_a_jiu", None)

    return {
        "pairs": pairs,
        "unmatched_before": unmatched_b,
        "unmatched_after": unmatched_a,
        "suspected_reversed": suspected_reversed,
    }


# ---------------------------------------------------------------------------
# 3. OOXML Full Style Resolution (Font, Size, Color, Bold/Italic/Underline) & Unit Extraction
# ---------------------------------------------------------------------------

# 7-tuple: (font_ea, font_ascii, sz_half_pt, color_hex_or_None, bold, italic, underline)
RichFmtTuple = Tuple[str, str, str, Optional[str], bool, bool, bool]
RichSegment = Tuple[str, RichFmtTuple]

A_URI = "http://schemas.openxmlformats.org/drawingml/2006/main"
A_NS = f"{{{A_URI}}}"
_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def is_wuhao_sz(sz: Optional[str]) -> bool:
    return str(sz or "") in ("20", "21")


def has_cjk(text: str) -> bool:
    for ch in text:
        cp = ord(ch)
        if 0x4E00 <= cp <= 0x9FFF or 0x3400 <= cp <= 0x4DBF or 0x3000 <= cp <= 0x303F or 0xFF00 <= cp <= 0xFFEF:
            return True
    return False


def _parse_theme_from_zf(zf: zipfile.ZipFile) -> Tuple[Dict[str, str], Dict[str, str]]:
    """Return `(theme_colors, theme_fonts)` parsed from `word/theme/theme1.xml` if present."""
    theme_colors: Dict[str, str] = {}
    theme_fonts: Dict[str, str] = {}
    tname = next((n for n in zf.namelist() if n.startswith("word/theme/") and n.endswith(".xml")), None)
    if not tname:
        return theme_colors, theme_fonts
    try:
        raw_t = docx_xml_utils.read_docx_member_bounded(zf, tname) if docx_xml_utils else zf.read(tname)
        troot = docx_xml_utils.parse_safe_openxml_bytes(raw_t) if docx_xml_utils else ET.fromstring(raw_t)
        clr_scheme = troot.find(f".//{A_NS}clrScheme")
        if clr_scheme is not None:
            for ch in clr_scheme:
                cname = ch.tag.split("}")[-1]
                srgb = ch.find(f"{A_NS}srgbClr")
                sys_c = ch.find(f"{A_NS}sysClr")
                val = None
                if srgb is not None and srgb.get("val"):
                    val = srgb.get("val")
                elif sys_c is not None and sys_c.get("lastClr"):
                    val = sys_c.get("lastClr")
                if val and _HEX6_RE.match(val):
                    up = val.upper()
                    theme_colors[cname] = up
                    if cname == "dk1":
                        theme_colors["text1"] = up
                    elif cname == "lt1":
                        theme_colors["background1"] = up
                    elif cname == "dk2":
                        theme_colors["text2"] = up
                    elif cname == "lt2":
                        theme_colors["background2"] = up
        fnt_scheme = troot.find(f".//{A_NS}fontScheme")
        if fnt_scheme is not None:
            for tag_k, prefix in (("majorFont", "major"), ("minorFont", "minor")):
                fnode = fnt_scheme.find(f"{A_NS}{tag_k}")
                if fnode is None:
                    continue
                lat = fnode.find(f"{A_NS}latin")
                if lat is not None and lat.get("typeface"):
                    theme_fonts[f"{prefix}_ascii"] = lat.get("typeface") or ""
                ea = fnode.find(f"{A_NS}ea")
                if ea is not None and ea.get("typeface"):
                    theme_fonts[f"{prefix}_ea"] = ea.get("typeface") or ""
                for fsub in fnode.findall(f"{A_NS}font"):
                    if fsub.get("script") == "Hans" and fsub.get("typeface") and not theme_fonts.get(f"{prefix}_ea"):
                        theme_fonts[f"{prefix}_ea"] = fsub.get("typeface") or ""
    except Exception:
        pass
    return theme_colors, theme_fonts


def _extract_rpr_props(
    rpr: Optional[ET.Element],
    theme_colors: Dict[str, str],
    theme_fonts: Dict[str, str],
) -> Dict[str, object]:
    """Extract partial formatting overrides from an `rPr` element."""
    out: Dict[str, object] = {
        "font_ea": None,
        "font_ascii": None,
        "sz": None,
        "color": None,
        "b": None,
        "i": None,
        "u": None,
    }
    if rpr is None:
        return out

    rf = rpr.find(f"{W}rFonts")
    if rf is not None:
        ea = rf.get(f"{W}eastAsia")
        if not ea:
            eat = (rf.get(f"{W}eastAsiaTheme") or "").lower()
            if "major" in eat:
                ea = theme_fonts.get("major_ea") or None
            elif "minor" in eat:
                ea = theme_fonts.get("minor_ea") or None
        asc = rf.get(f"{W}ascii") or rf.get(f"{W}hAnsi") or rf.get(f"{W}cs")
        if not asc:
            asct = (rf.get(f"{W}asciiTheme") or rf.get(f"{W}hAnsiTheme") or "").lower()
            if "major" in asct:
                asc = theme_fonts.get("major_ascii") or None
            elif "minor" in asct:
                asc = theme_fonts.get("minor_ascii") or None
        if ea:
            out["font_ea"] = ea.strip()
        if asc:
            out["font_ascii"] = asc.strip()

    sz_el = rpr.find(f"{W}sz")
    if sz_el is None:
        sz_el = rpr.find(f"{W}szCs")
    if sz_el is not None and sz_el.get(f"{W}val"):
        out["sz"] = sz_el.get(f"{W}val")

    b_el = rpr.find(f"{W}b")
    if b_el is not None:
        out["b"] = (b_el.get(f"{W}val", "1") or "1").lower() not in ("0", "false", "off")

    i_el = rpr.find(f"{W}i")
    if i_el is not None:
        out["i"] = (i_el.get(f"{W}val", "1") or "1").lower() not in ("0", "false", "off")

    u_el = rpr.find(f"{W}u")
    if u_el is not None:
        uval = (u_el.get(f"{W}val", "single") or "single").lower()
        out["u"] = uval not in ("none", "0", "false", "off")

    c_el = rpr.find(f"{W}color")
    if c_el is not None:
        cval = (c_el.get(f"{W}val") or "").strip()
        tcol = (c_el.get(f"{W}themeColor") or "").strip()
        if cval.lower() == "auto":
            out["color"] = "AUTO"
        elif _HEX6_RE.match(cval):
            up = cval.upper()
            out["color"] = "AUTO" if up == "000000" else up
        elif tcol and tcol in theme_colors:
            up = theme_colors[tcol]
            out["color"] = "AUTO" if up == "000000" else up

    return out


def _merge_style_dicts(parent: Dict[str, object], child: Dict[str, object]) -> Dict[str, object]:
    merged = dict(parent)
    for k in ("font_ea", "font_ascii", "sz", "color", "b", "i", "u"):
        if child.get(k) is not None:
            merged[k] = child[k]
    return merged


def _parse_styles_from_zf(
    zf: zipfile.ZipFile,
) -> Tuple[Dict[str, object], Optional[str], Dict[str, Dict[str, object]], Dict[str, str], Dict[str, str]]:
    theme_colors, theme_fonts = _parse_theme_from_zf(zf)
    defaults: Dict[str, object] = {
        "font_ea": theme_fonts.get("minor_ea") or "",
        "font_ascii": theme_fonts.get("minor_ascii") or "",
        "sz": "24",
        "color": "AUTO",
        "b": False,
        "i": False,
        "u": False,
    }
    default_pstyle = None
    raw_styles: Dict[str, Dict[str, object]] = {}
    if "word/styles.xml" not in zf.namelist():
        return defaults, default_pstyle, {}, theme_colors, theme_fonts

    raw_s = docx_xml_utils.read_docx_member_bounded(zf, "word/styles.xml") if docx_xml_utils else zf.read("word/styles.xml")
    sroot = docx_xml_utils.parse_safe_openxml_bytes(raw_s) if docx_xml_utils else ET.fromstring(raw_s)

    dd = sroot.find(f".//{W}docDefaults/{W}rPrDefault/{W}rPr")
    if dd is not None:
        defaults = _merge_style_dicts(defaults, _extract_rpr_props(dd, theme_colors, theme_fonts))

    for st in sroot.findall(f"{W}style"):
        sid = st.get(f"{W}styleId")
        if not sid:
            continue
        stype = st.get(f"{W}type")
        is_def = (st.get(f"{W}default") or "").lower() in ("1", "true")
        if stype == "paragraph" and is_def:
            default_pstyle = sid
        based = st.find(f"{W}basedOn")
        bval = based.get(f"{W}val") if based is not None else None
        props = _extract_rpr_props(st.find(f"{W}rPr"), theme_colors, theme_fonts)
        props["basedOn"] = bval
        raw_styles[sid] = props

    empty_props: Dict[str, object] = {
        "font_ea": None,
        "font_ascii": None,
        "sz": None,
        "color": None,
        "b": None,
        "i": None,
        "u": None,
    }

    def _resolve(sid: Optional[str], seen: Optional[Set[str]] = None) -> Dict[str, object]:
        if not sid or sid not in raw_styles:
            return dict(empty_props)
        if seen is None:
            seen = set()
        if sid in seen:
            return dict(empty_props)
        seen.add(sid)
        st = raw_styles[sid]
        parent_p = _resolve(st.get("basedOn"), seen)  # type: ignore[arg-type]
        return _merge_style_dicts(parent_p, st)

    resolved = {sid: _resolve(sid) for sid in raw_styles}
    return defaults, default_pstyle, resolved, theme_colors, theme_fonts


def _finalize_fmt_tuple(merged: Dict[str, object]) -> RichFmtTuple:
    f_ea = str(merged.get("font_ea") or "").strip()
    f_asc = str(merged.get("font_ascii") or "").strip()
    if not f_ea and f_asc:
        f_ea = f_asc
    if not f_asc and f_ea:
        f_asc = f_ea
    sz = str(merged.get("sz") or "24").strip()
    col_raw = merged.get("color")
    col = None if (not col_raw or col_raw == "AUTO" or str(col_raw).upper() == "000000") else str(col_raw).upper()
    return (
        f_ea,
        f_asc,
        sz,
        col,
        bool(merged.get("b", False)),
        bool(merged.get("i", False)),
        bool(merged.get("u", False)),
    )


def slice_unit_rich_runs(
    unit: Optional[Dict],
    start: int,
    end: int,
) -> List[RichSegment]:
    """Slice `unit["text"][start:end]` + `unit["fmts"][start:end]` into coalesced `(substring, RichFmtTuple)` runs."""
    if not unit:
        return []
    txt = unit.get("text") or ""
    s = max(0, min(len(txt), start))
    e = max(s, min(len(txt), end))
    if e <= s:
        return []
    sub_txt = txt[s:e]
    fmts: Sequence[RichFmtTuple] = unit.get("fmts") or ()
    if len(fmts) < e:
        def_fmt: RichFmtTuple = ("", "", "24", None, False, False, False)
        return [(sub_txt, def_fmt)]
    out: List[RichSegment] = []
    cur_s = s
    cur_f = fmts[s]
    for idx in range(s + 1, e):
        if fmts[idx] != cur_f:
            out.append((txt[cur_s:idx], cur_f))
            cur_s = idx
            cur_f = fmts[idx]
    out.append((txt[cur_s:e], cur_f))
    return out


def _extract_paragraph_data(
    p_el: ET.Element,
    defaults: Dict[str, object],
    def_pstyle: Optional[str],
    styles: Dict[str, Dict[str, object]],
    theme_colors: Dict[str, str],
    theme_fonts: Dict[str, str],
    mode: str = "after",
    collect_rpr: bool = False,
) -> Dict:
    ppr = p_el.find(f"{W}pPr")
    pstyle = def_pstyle
    if ppr is not None:
        ps_el = ppr.find(f"{W}pStyle")
        if ps_el is not None and ps_el.get(f"{W}val"):
            pstyle = ps_el.get(f"{W}val")
    base_props = _merge_style_dicts(defaults, styles.get(pstyle or "", {}))

    chars: List[str] = []
    szs: List[str] = []
    bolds: List[bool] = []
    rprs: List[Optional[ET.Element]] = []
    fmts: List[RichFmtTuple] = []

    def _visit_run(r_el: ET.Element, in_del: bool = False) -> None:
        rpr = r_el.find(f"{W}rPr")
        run_props = dict(base_props)
        if rpr is not None:
            rs_el = rpr.find(f"{W}rStyle")
            if rs_el is not None and rs_el.get(f"{W}val"):
                run_props = _merge_style_dicts(run_props, styles.get(rs_el.get(f"{W}val") or "", {}))
            run_props = _merge_style_dicts(run_props, _extract_rpr_props(rpr, theme_colors, theme_fonts))
        fmt_tup = _finalize_fmt_tuple(run_props)
        r_sz = fmt_tup[2]
        r_b = fmt_tup[4]
        rpr_copy = copy.deepcopy(rpr) if (collect_rpr and rpr is not None) else None
        for ch_el in r_el:
            ctag = ch_el.tag.split("}")[-1]
            if ctag == "t" and not in_del:
                for ch in (ch_el.text or ""):
                    chars.append(ch)
                    szs.append(r_sz)
                    bolds.append(r_b)
                    if collect_rpr:
                        rprs.append(rpr_copy)
                        fmts.append(fmt_tup)
            elif ctag == "delText" and in_del:
                for ch in (ch_el.text or ""):
                    chars.append(ch)
                    szs.append(r_sz)
                    bolds.append(r_b)
                    if collect_rpr:
                        rprs.append(rpr_copy)
                        fmts.append(fmt_tup)
            elif ctag == "tab":
                chars.append("\t")
                szs.append(r_sz)
                bolds.append(r_b)
                if collect_rpr:
                    rprs.append(rpr_copy)
                    fmts.append(fmt_tup)
            elif ctag in ("br", "cr"):
                chars.append("\n")
                szs.append(r_sz)
                bolds.append(r_b)
                if collect_rpr:
                    rprs.append(rpr_copy)
                    fmts.append(fmt_tup)

    def _walk(node: ET.Element, in_del: bool = False) -> None:
        for child in node:
            ctag = child.tag.split("}")[-1]
            if ctag == "r":
                _visit_run(child, in_del=in_del)
            elif ctag == "ins":
                if mode == "after":
                    _walk(child, in_del=False)
            elif ctag == "del":
                if mode == "before":
                    _walk(child, in_del=True)
            elif ctag in ("hyperlink", "smartTag", "sdt", "sdtContent", "customXml"):
                _walk(child, in_del=in_del)

    _walk(p_el, in_del=False)
    return {
        "text": "".join(chars),
        "szs": szs,
        "bolds": bolds,
        "rprs": rprs,
        "fmts": fmts,
    }


def extract_doc_units(
    docx_path: Path,
    mode: str = "after",
    collect_rpr: bool = False,
    ai_heading_map: Optional[Dict[str, str]] = None,
) -> List[Dict]:
    """
    Extract ordered paragraph units from `word/document.xml` (including table cells) and `word/footnotes.xml`,
    annotating each unit with per-character `szs`, `fmts`, `section_category` (9 categories), `is_section_heading`, and `is_footnote`.
    """
    with zipfile.ZipFile(docx_path, "r") as zf:
        if docx_xml_utils:
            docx_xml_utils._validate_docx_zip(zf)
        defaults, def_pstyle, styles, theme_colors, theme_fonts = _parse_styles_from_zf(zf)
        raw_doc = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml") if docx_xml_utils else zf.read("word/document.xml")
        doc_root = docx_xml_utils.parse_safe_openxml_bytes(raw_doc) if docx_xml_utils else ET.fromstring(raw_doc)

        units: List[Dict] = []
        active_section: Optional[str] = None
        body = doc_root.find(f"{W}body")

        def _append_body_p(p_el: ET.Element, loc_kind: str, loc_idx: int) -> None:
            nonlocal active_section
            pdata = _extract_paragraph_data(
                p_el, defaults, def_pstyle, styles, theme_colors, theme_fonts, mode=mode, collect_rpr=collect_rpr
            )
            txt = pdata["text"]
            stripped = txt.strip()
            non_ws_szs = {pdata["szs"][i] for i, ch in enumerate(txt) if not ch.isspace()}
            non_ws_bold = bool(stripped) and all(pdata["bolds"][i] for i, ch in enumerate(txt) if not ch.isspace())

            is_sec_hdr = False
            sec_hdr_cat: Optional[str] = None

            if stripped:
                low_exact = re.sub(r"\s+", " ", stripped).lower().rstrip(":：.")
                # Check exact 9-category match even if heading font size >= 26; otherwise sz >= 26 resets section
                if non_ws_bold and len(stripped) <= 95 and not _NUMBERED_SUBTOPIC_RE.match(stripped) and low_exact in _MULTILINGUAL_SECTION_EXACT:
                    det_exact = _MULTILINGUAL_SECTION_EXACT[low_exact]
                    active_section = det_exact
                    is_sec_hdr = True
                    sec_hdr_cat = det_exact
                elif any(s.isdigit() and int(s) >= 26 for s in non_ws_szs):
                    active_section = None
                elif non_ws_bold and len(stripped) <= 95 and not _NUMBERED_SUBTOPIC_RE.match(stripped):
                    det = classify_section_heading_text(stripped)
                    if det is None and ai_heading_map:
                        det = ai_heading_map.get(stripped)
                    if det is not None:
                        active_section = det
                        is_sec_hdr = True
                        sec_hdr_cat = det

            is_fn_line = bool(re.match(r"^[a-z]\.\s+\S", stripped)) and len(stripped) <= 300 and (
                non_ws_szs <= {"20", "21"} or active_section == SECTION_PRIMARY_WORDS
            )

            units.append({
                "part": "word/document.xml",
                "loc_kind": loc_kind,
                "loc_idx": loc_idx,
                "text": txt,
                "szs": pdata["szs"],
                "bolds": pdata["bolds"],
                "rprs": pdata["rprs"],
                "fmts": pdata["fmts"],
                "section_category": sec_hdr_cat if is_sec_hdr else active_section,
                "is_section_heading": is_sec_hdr,
                "is_footnote": is_fn_line,
            })

        p_counter = 0
        if body is not None:
            for ch in body:
                ctag = ch.tag.split("}")[-1]
                if ctag == "p":
                    _append_body_p(ch, "body_p", p_counter)
                    p_counter += 1
                elif ctag == "tbl":
                    for p_cell in ch.findall(f".//{W}tc/{W}p"):
                        _append_body_p(p_cell, "tbl_p", p_counter)
                        p_counter += 1

        if "word/footnotes.xml" in zf.namelist():
            raw_fn = docx_xml_utils.read_docx_member_bounded(zf, "word/footnotes.xml") if docx_xml_utils else zf.read("word/footnotes.xml")
            fn_root = docx_xml_utils.parse_safe_openxml_bytes(raw_fn) if docx_xml_utils else ET.fromstring(raw_fn)
            fn_counter = 0
            for fn_el in fn_root.findall(f"{W}footnote"):
                fn_type = (fn_el.get(f"{W}type") or "").lower()
                if fn_type in ("separator", "continuationseparator"):
                    continue
                for p_fn in fn_el.findall(f".//{W}p"):
                    pdata = _extract_paragraph_data(
                        p_fn, defaults, def_pstyle, styles, theme_colors, theme_fonts, mode=mode, collect_rpr=collect_rpr
                    )
                    units.append({
                        "part": "word/footnotes.xml",
                        "loc_kind": "footnote_p",
                        "loc_idx": fn_counter,
                        "text": pdata["text"],
                        "szs": pdata["szs"],
                        "bolds": pdata["bolds"],
                        "rprs": pdata["rprs"],
                        "fmts": pdata["fmts"],
                        "section_category": None,
                        "is_section_heading": False,
                        "is_footnote": True,
                    })
                    fn_counter += 1

    return units


def classify_unknown_headings_with_ai(
    docx_paths: Sequence[Path],
    pool: object,
    model: str,
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
) -> Dict[str, str]:
    """Optional 1-shot classification for rare-language bold sz=24 standalone section headings."""
    if not pool or not callable(call_gemini_json):
        return {}
    unknowns: List[str] = []
    seen: Set[str] = set()
    for p in docx_paths[:2]:
        try:
            with zipfile.ZipFile(p, "r") as zf:
                if docx_xml_utils:
                    docx_xml_utils._validate_docx_zip(zf)
                defaults, def_pstyle, styles, theme_colors, theme_fonts = _parse_styles_from_zf(zf)
                raw_doc = (
                    docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
                    if docx_xml_utils
                    else zf.read("word/document.xml")
                )
                doc_root = (
                    docx_xml_utils.parse_safe_openxml_bytes(raw_doc)
                    if docx_xml_utils
                    else ET.fromstring(raw_doc)
                )
                for p_el in doc_root.findall(f".//{W}body/{W}p"):
                    pd = _extract_paragraph_data(
                        p_el, defaults, def_pstyle, styles, theme_colors, theme_fonts, mode="after", collect_rpr=False
                    )
                    st = pd["text"].strip()
                    if not st or len(st) > 85 or _NUMBERED_SUBTOPIC_RE.match(st):
                        continue
                    szs = {pd["szs"][i] for i, c in enumerate(pd["text"]) if not c.isspace()}
                    blds = all(pd["bolds"][i] for i, c in enumerate(pd["text"]) if not c.isspace())
                    if blds and szs == {"24"} and classify_section_heading_text(st) is None and st not in seen:
                        seen.add(st)
                        unknowns.append(st)
        except Exception:
            continue
    if not unknowns or len(unknowns) > 30:
        return {}

    schema = {
        "type": "object",
        "properties": {
            "mappings": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "heading": {"type": "string"},
                        "category": {"type": "string"},
                    },
                    "required": ["heading", "category"],
                },
            }
        },
        "required": ["mappings"],
    }
    sec_json = json.dumps(list(ALL_NINE_SECTIONS), ensure_ascii=False)
    sys_p = (
        f"请判断下列外文小标题是否属于以下 9 个固定书籍栏目名之一：{sec_json}。"
        "若属于其中之一，返回对应的中文栏目名；若不属于，category 返回空字符串 \"\"。"
    )
    try:
        resp = call_gemini_json(
            api_key=pool,
            model=model,
            system_instruction=sys_p,
            user_prompt=json.dumps({"headings": unknowns}, ensure_ascii=False),
            json_schema=schema,
            api_mode=api_mode,
            max_retries=2,
            rotation_mode=rotation_mode,
        )
        out: Dict[str, str] = {}
        valid_set = set(ALL_NINE_SECTIONS)
        for item in (resp.get("mappings") or []):
            h = (item.get("heading") or "").strip()
            c = (item.get("category") or "").strip()
            if h and c in valid_set:
                out[h] = c
        return out
    except Exception:
        return {}


# ---------------------------------------------------------------------------
# 4. Sentence-Level Diff, Nearby-Change Merging & Font-Size Splitting
# ---------------------------------------------------------------------------

_TOKEN_RE = re.compile(
    r"[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]"
    r"|[A-Za-z0-9\u00C0-\u024F\u1E00-\u1EFF\u0370-\u03FF\u0400-\u04FF]+"
    r"|\s+"
    r"|[^\w\s]",
    re.UNICODE,
)

_CLOSING_AFTER_TERM = frozenset('”"’\'»』」）)】]')
_CJK_TERM = frozenset("。？！")
_LATIN_TERM = frozenset(".?!")

_ABBREV_WORDS = frozenset({
    "köt", "pl", "st", "dr", "mr", "mrs", "ms", "prof", "jr", "sr", "vs",
    "etc", "cf", "vol", "vols", "no", "nos", "ch", "chap", "fig", "figs",
    "p", "pp", "ed", "eds", "al", "approx", "ca", "cca", "sz", "ún", "stb",
    "ill", "kb", "uo", "ld", "szerk", "ford", "bzw", "usw", "evtl", "sog",
    "vgl", "str", "ul", "гл", "ст", "см", "ср", "пр", "рис", "табл",
})
_ROMAN_RE = re.compile(r"^[IVXLCDM]+$")


def tokenize_with_offsets(text: str) -> Tuple[List[str], List[Tuple[int, int]]]:
    tokens: List[str] = []
    offsets: List[Tuple[int, int]] = []
    for m in _TOKEN_RE.finditer(text):
        tokens.append(m.group(0))
        offsets.append((m.start(), m.end()))
    return tokens, offsets


def _is_dot_abbreviation(text: str, dot_idx: int) -> bool:
    if dot_idx + 1 < len(text) and text[dot_idx + 1] in (".", "]"):
        return True
    if dot_idx > 0 and text[dot_idx - 1] in (".", "["):
        k = dot_idx
        while k > 0 and text[k - 1] == ".":
            k -= 1
        if k > 0 and text[k - 1] == "[":
            return True
    j = dot_idx
    while j > 0 and (text[j - 1].isalnum() or text[j - 1] == "."):
        j -= 1
    prev_tok = text[j:dot_idx]
    if not prev_tok:
        return False
    if prev_tok.isdigit() or _ROMAN_RE.match(prev_tok):
        return True
    if len(prev_tok) == 1 and prev_tok.isalpha():
        if prev_tok.isupper() or not text[:j].strip(" \t(（[【"):
            return True
    if prev_tok.rstrip(".").lower() in _ABBREV_WORDS:
        return True
    if "." in prev_tok:
        return True
    return False


def find_sentence_cut_offsets(text: str, start: int, end: int) -> List[int]:
    cuts: List[int] = []
    i = start
    n = len(text)
    while i < end:
        ch = text[i]
        if ch in _CJK_TERM:
            k = i + 1
            while k < n and text[k] in _CLOSING_AFTER_TERM:
                k += 1
            if start < k <= end:
                cuts.append(k)
            i = max(i + 1, k)
            continue
        if ch in _LATIN_TERM:
            if ch == "." and _is_dot_abbreviation(text, i):
                i += 1
                continue
            last_p = i
            if ch == ".":
                while last_p + 1 < n and text[last_p + 1] == ".":
                    last_p += 1
                if last_p + 1 < n and text[last_p + 1] == "]":
                    i = last_p + 2
                    continue
            k = last_p + 1
            while k < n and text[k] in _CLOSING_AFTER_TERM:
                k += 1
            if k < n and not text[k].isspace():
                i = last_p + 1
                continue
            m = k
            while m < n and text[m].isspace():
                m += 1
            if m < n and ch == "." and text[m].isalpha() and text[m].islower():
                i = last_p + 1
                continue
            if start < k <= end:
                cuts.append(k)
            i = max(last_p + 1, k)
            continue
        i += 1
    return cuts


_SHORT_CITATION_MAX_CHARS = 180
_SHORT_CITATION_HINT_RE = re.compile(
    r"(?:摘自|选自|引自|《|》|Vol\.?|Bd\.?|Tome|Tomo|kötet|τόμ\.?|том|เล่ม|खंड|အတွဲ|[IVXLCDM]+\.\s|[:：–—]|\d)",
    re.IGNORECASE,
)
_OPEN_TO_CLOSE_CITE_BR = {"(": ")", "（": "）", "〔": "〕", "[": "]"}
_CLOSE_TO_OPEN_CITE_BR = {v: k for k, v in _OPEN_TO_CLOSE_CITE_BR.items()}


def _span_has_uniform_font(
    txt: str,
    szs: Sequence[str],
    s: int,
    e: int,
    fmts: Optional[Sequence[RichFmtTuple]] = None,
) -> bool:
    """Return True if all non-whitespace characters in `txt[s:e]` share the exact same font family and font size."""
    seen = set()
    for k in range(max(0, s), min(len(txt), e)):
        if txt[k].isspace():
            continue
        if fmts is not None and k < len(fmts):
            f = fmts[k]
            seen.add((f[0].lower(), f[1].lower(), f[2]))
        elif k < len(szs):
            seen.add(("", "", szs[k]))
        if len(seen) > 1:
            return False
    return len(seen) == 1


def _looks_like_standalone_short_citation_line(txt_slice: str, is_all_wuhao: bool) -> bool:
    s = txt_slice.strip()
    if not s or len(s) > _SHORT_CITATION_MAX_CHARS:
        return False
    s_no_dot = s.rstrip(".。 ")
    if not s_no_dot:
        return False
    is_bracket_wrapped = (
        (s_no_dot[0] in _OPEN_TO_CLOSE_CITE_BR and s_no_dot[-1] == _OPEN_TO_CLOSE_CITE_BR[s_no_dot[0]])
        or (s_no_dot.startswith(("——", "—", "--", "摘自", "选自", "引自", "《")) and (s_no_dot.endswith(("》", ")", "）", "〕", "]")) or "摘自" in s_no_dot))
    )
    if is_all_wuhao and (is_bracket_wrapped or _SHORT_CITATION_HINT_RE.search(s_no_dot)):
        return True
    if is_bracket_wrapped and _SHORT_CITATION_HINT_RE.search(s_no_dot):
        return True
    return False


def _find_trailing_balanced_short_citation(
    txt: str,
    szs: Sequence[str],
    fmts: Optional[Sequence[RichFmtTuple]] = None,
) -> Optional[Tuple[int, int]]:
    """If `txt` ends with a short (`<= 180` chars), uniform-font balanced bracketed citation `(...)`/`（...）`/`〔...〕`, return `(s0, s1)`."""
    r_end = len(txt.rstrip())
    if r_end < 4:
        return None
    probe_end = r_end
    if txt[probe_end - 1] in ".。" and probe_end >= 5 and txt[probe_end - 2] in _CLOSE_TO_OPEN_CITE_BR:
        close_pos = probe_end - 2
    elif txt[probe_end - 1] in _CLOSE_TO_OPEN_CITE_BR:
        close_pos = probe_end - 1
    else:
        return None

    close_ch = txt[close_pos]
    open_ch = _CLOSE_TO_OPEN_CITE_BR[close_ch]
    depth = 1
    idx = close_pos - 1
    while idx >= 0 and depth > 0:
        if txt[idx] == close_ch:
            depth += 1
        elif txt[idx] == open_ch:
            depth -= 1
        idx -= 1
    if depth != 0:
        return None
    open_pos = idx + 1
    span_end = r_end
    if (span_end - open_pos) > _SHORT_CITATION_MAX_CHARS:
        return None
    inner = txt[open_pos + 1 : close_pos].strip()
    if len(inner) < 3 or not _SHORT_CITATION_HINT_RE.search(inner):
        return None
    if not _span_has_uniform_font(txt, szs, open_pos, span_end, fmts=fmts):
        return None
    return (open_pos, span_end)


def compute_paragraph_units_and_candidates(
    b_text: str,
    b_szs: Sequence[str],
    a_text: str,
    a_szs: Sequence[str],
    is_footnote: bool = False,
    b_fmts: Optional[Sequence[RichFmtTuple]] = None,
    a_fmts: Optional[Sequence[RichFmtTuple]] = None,
) -> Tuple[List[Tuple[str, int, int, int, int]], List[List], List[Tuple[int, int, int, int, Set[str], List[int]]]]:
    """
    Returns `(char_ops, sentence_units, candidate_groups)`:
      - `char_ops`: token-aligned `(tag, b1, b2, a1, a2)`
      - `sentence_units`: synchronized atomic sentence/font units `[b1, b2, a1, a2, has_ed, font_set, is_eq_ws]`
      - `candidate_groups`: `(bs, be, as_, ae, font_set, unit_indices)`
    """
    if b_text == a_text:
        return [], [], []

    b_toks, b_offs = tokenize_with_offsets(b_text)
    a_toks, a_offs = tokenize_with_offsets(a_text)
    sm = difflib.SequenceMatcher(None, b_toks, a_toks, autojunk=False)
    char_ops: List[Tuple[str, int, int, int, int]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        b1 = b_offs[i1][0] if i1 < len(b_offs) else len(b_text)
        b2 = b_offs[i2 - 1][1] if i2 > i1 else b1
        a1 = a_offs[j1][0] if j1 < len(a_offs) else len(a_text)
        a2 = a_offs[j2 - 1][1] if j2 > j1 else a1
        char_ops.append((tag, b1, b2, a1, a2))

    sub_ops: List[Tuple[str, int, int, int, int]] = []
    for tag, b1, b2, a1, a2 in char_ops:
        if tag != "equal" or b1 == b2:
            sub_ops.append((tag, b1, b2, a1, a2))
            continue
        length = b2 - b1
        split_rels: Set[int] = {0, length}
        if not is_footnote:
            for r in range(1, length):
                bw_prev = is_wuhao_sz(b_szs[b1 + r - 1])
                bw_cur = is_wuhao_sz(b_szs[b1 + r])
                aw_prev = is_wuhao_sz(a_szs[a1 + r - 1])
                aw_cur = is_wuhao_sz(a_szs[a1 + r])
                if bw_prev != bw_cur or aw_prev != aw_cur:
                    split_rels.add(r)

        b_cuts = set(c - b1 for c in find_sentence_cut_offsets(b_text, b1, b2))
        a_cuts = set(c - a1 for c in find_sentence_cut_offsets(a_text, a1, a2))
        for sc in (b_cuts & a_cuts):
            if 0 <= sc <= length:
                split_rels.add(sc)
            ws_end = sc
            while ws_end < length and b_text[b1 + ws_end].isspace():
                ws_end += 1
            if ws_end > sc:
                split_rels.add(ws_end)

        if b1 > 0 and a1 > 0:
            ws0 = 0
            while ws0 < length and b_text[b1 + ws0].isspace():
                ws0 += 1
            if 0 < ws0 < length:
                b_prev = b_text[:b1].rstrip("".join(_CLOSING_AFTER_TERM))
                a_prev = a_text[:a1].rstrip("".join(_CLOSING_AFTER_TERM))
                if (
                    b_prev
                    and a_prev
                    and (b_prev[-1] in _LATIN_TERM or b_prev[-1] in _CJK_TERM)
                    and (a_prev[-1] in _LATIN_TERM or a_prev[-1] in _CJK_TERM)
                ):
                    split_rels.add(ws0)

        sorted_rels = sorted(split_rels)
        for k in range(len(sorted_rels) - 1):
            r1, r2 = sorted_rels[k], sorted_rels[k + 1]
            if r2 > r1:
                sub_ops.append(("equal", b1 + r1, b1 + r2, a1 + r1, a1 + r2))

    def _get_font_set(b1: int, b2: int, a1: int, a2: int) -> Set[str]:
        if is_footnote:
            return {"normal"}
        s: Set[str] = set()
        for idx in range(b1, b2):
            if not b_text[idx].isspace():
                s.add("wuhao" if is_wuhao_sz(b_szs[idx]) else "normal")
        for idx in range(a1, a2):
            if not a_text[idx].isspace():
                s.add("wuhao" if is_wuhao_sz(a_szs[idx]) else "normal")
        return s

    units: List[List] = []
    for tag, b1, b2, a1, a2 in sub_ops:
        is_eq_ws = (tag == "equal" and b_text[b1:b2].isspace())
        fset = _get_font_set(b1, b2, a1, a2)
        has_ed = (tag != "equal")
        if not units:
            units.append([b1, b2, a1, a2, has_ed, set(fset), is_eq_ws])
            continue

        prev = units[-1]
        must_break = False
        if prev[6]:
            must_break = True
        if is_eq_ws and tag == "equal":
            b_prev = b_text[:b1].rstrip("".join(_CLOSING_AFTER_TERM))
            a_prev = a_text[:a1].rstrip("".join(_CLOSING_AFTER_TERM))
            if (
                b_prev
                and a_prev
                and (b_prev[-1] in _LATIN_TERM or b_prev[-1] in _CJK_TERM)
                and (a_prev[-1] in _LATIN_TERM or a_prev[-1] in _CJK_TERM)
            ):
                if not (b_prev[-1] == "." and _is_dot_abbreviation(b_text, len(b_prev) - 1)):
                    must_break = True
        if not must_break and (tag == "equal" or not prev[4]):
            if (
                b1 in find_sentence_cut_offsets(b_text, max(0, b1 - 6), min(len(b_text), b1 + 2))
                and a1 in find_sentence_cut_offsets(a_text, max(0, a1 - 6), min(len(a_text), a1 + 2))
            ):
                must_break = True
        if not is_footnote and not must_break and fset and prev[5]:
            # Break whenever transitioning to or from an unchanged segment of a different font size!
            if (tag == "equal" or not prev[4]) and fset != prev[5]:
                must_break = True

        if must_break:
            units.append([b1, b2, a1, a2, has_ed, set(fset), is_eq_ws])
        else:
            prev[1] = b2
            prev[3] = a2
            prev[4] = prev[4] or has_ed
            prev[5] |= fset
            prev[6] = prev[6] and is_eq_ws

    changed_indices = [u_i for u_i, u in enumerate(units) if u[4]]
    if not changed_indices:
        return char_ops, units, []

    merged_groups: List[List[int]] = [[changed_indices[0]]]
    for nxt_i in changed_indices[1:]:
        prev_i = merged_groups[-1][-1]
        u_prev = units[prev_i]
        u_nxt = units[nxt_i]
        between = units[prev_i + 1 : nxt_i]
        gap_b = "".join(b_text[u[0] : u[1]] for u in between)
        gap_a = "".join(a_text[u[2] : u[3]] for u in between)
        gap_fonts: Set[str] = set()
        for u in between:
            gap_fonts |= u[5]

        grp_fonts: Set[str] = set()
        for gi in merged_groups[-1]:
            grp_fonts |= units[gi][5]

        can_merge = False
        if grp_fonts == u_nxt[5] and len(grp_fonts) == 1:
            # Uniform font size: merge if unchanged gap contains NO other font size and is within ~4-5 book lines
            if not (gap_fonts - grp_fonts):
                cjk_flag = has_cjk(b_text[u_prev[0] : u_nxt[1]]) or has_cjk(a_text[u_prev[2] : u_nxt[3]])
                limit = 115 if cjk_flag else 200
                if max(len(gap_b.strip()), len(gap_a.strip())) <= limit:
                    can_merge = True
        else:
            # Both body text AND adjacent 五号字体 citation have edits -> merge into 1 row (`有摘自`) ONLY when directly adjacent
            if not gap_fonts or re.fullmatch(r"[\s,，.。;；:：!！?？—–\-”\"’'）)】\]«»„“‘]*", gap_b):
                if len(gap_b) <= 10 and len(gap_a) <= 10:
                    can_merge = True

        if can_merge:
            merged_groups[-1].append(nxt_i)
        else:
            merged_groups.append([nxt_i])

    raw_results: List[Tuple[int, int, int, int, Set[str], List[int]]] = []
    b_l_all = len(b_text) - len(b_text.lstrip())
    b_r_all = len(b_text.rstrip())
    a_l_all = len(a_text) - len(a_text.lstrip())
    a_r_all = len(a_text.rstrip())
    non_ws_unit_idxs = [u_i for u_i, u in enumerate(units) if not u[6]]

    # Pre-check whole-paragraph short uniform-font citation line (e.g. `(Az Ige, I. kötet – ... Előszó -> Bevezető szavak)`)
    is_whole_short_cite = False
    if (
        not is_footnote
        and b_r_all > b_l_all
        and a_r_all > a_l_all
        and max(b_r_all - b_l_all, a_r_all - a_l_all) <= _SHORT_CITATION_MAX_CHARS
        and _span_has_uniform_font(b_text, b_szs, b_l_all, b_r_all, fmts=b_fmts)
        and _span_has_uniform_font(a_text, a_szs, a_l_all, a_r_all, fmts=a_fmts)
    ):
        para_fset = _get_font_set(b_l_all, b_r_all, a_l_all, a_r_all)
        all_wh = (para_fset == {"wuhao"})
        if _looks_like_standalone_short_citation_line(b_text[b_l_all:b_r_all], all_wh) or _looks_like_standalone_short_citation_line(
            a_text[a_l_all:a_r_all], all_wh
        ):
            is_whole_short_cite = True

    if is_whole_short_cite:
        fset_whole = _get_font_set(b_l_all, b_r_all, a_l_all, a_r_all)
        return char_ops, units, [(b_l_all, b_r_all, a_l_all, a_r_all, fset_whole, non_ws_unit_idxs or [0])]

    trail_b_cite = _find_trailing_balanced_short_citation(b_text, b_szs, fmts=b_fmts) if not is_footnote else None
    trail_a_cite = _find_trailing_balanced_short_citation(a_text, a_szs, fmts=a_fmts) if not is_footnote else None

    for grp in merged_groups:
        bs, be = units[grp[0]][0], units[grp[-1]][1]
        as_, ae = units[grp[0]][2], units[grp[-1]][3]
        bs, be, as_, ae = _trim_synchronized_edges(b_text, a_text, sub_ops, bs, be, as_, ae)
        fset_all: Set[str] = set()
        if not is_footnote:
            for gi in grp:
                fset_all |= units[gi][5]
        grp_out = list(grp)

        if not is_footnote:
            # 1. Contiguous `wuhao` (五号字) short citation block expansion: expand to the entire uniform-font `wuhao` citation!
            if "wuhao" in fset_all:
                wh_positions = [gi for gi in grp_out if units[gi][5] == {"wuhao"}]
                if wh_positions:
                    w0 = min(wh_positions)
                    w1 = max(wh_positions)
                    while w0 - 1 >= 0 and (units[w0 - 1][5] == {"wuhao"} or (units[w0 - 1][6] and w0 - 2 >= 0 and units[w0 - 2][5] == {"wuhao"})):
                        w0 -= 1
                    while w1 + 1 < len(units) and (units[w1 + 1][5] == {"wuhao"} or (units[w1 + 1][6] and w1 + 2 < len(units) and units[w1 + 2][5] == {"wuhao"})):
                        w1 += 1
                    while w0 <= w1 and units[w0][6]:
                        w0 += 1
                    while w1 >= w0 and units[w1][6]:
                        w1 -= 1
                    if w0 <= w1:
                        wb_s, wb_e, wa_s, wa_e = _sync_trim_ws_span(
                            b_text, a_text, units[w0][0], units[w1][1], units[w0][2], units[w1][3]
                        )
                        if (
                            max(wb_e - wb_s, wa_e - wa_s) <= _SHORT_CITATION_MAX_CHARS
                            and _span_has_uniform_font(b_text, b_szs, wb_s, wb_e, fmts=b_fmts)
                            and _span_has_uniform_font(a_text, a_szs, wa_s, wa_e, fmts=a_fmts)
                        ):
                            if fset_all == {"wuhao"}:
                                bs, be, as_, ae = wb_s, wb_e, wa_s, wa_e
                                grp_out = list(range(w0, w1 + 1))
                            else:
                                # `有摘自`: preserve start of body change, ensure trailing short citation isn't cut in half
                                if wb_e > be or wa_e > ae:
                                    be = max(be, wb_e)
                                    ae = max(ae, wa_e)
                                    grp_out = list(range(min(grp_out[0], w0), max(grp_out[-1], w1) + 1))

            # 2. Trailing balanced bracketed short citation `(...)` with uniform font (even when non-wuhao)
            if trail_b_cite is not None and trail_a_cite is not None:
                tb_s, tb_e = trail_b_cite
                ta_s, ta_e = trail_a_cite
                if bs >= tb_s and be <= tb_e and as_ >= ta_s and ae <= ta_e:
                    bs, be, as_, ae = tb_s, tb_e, ta_s, ta_e
                    cov_u = [
                        u_i for u_i, u in enumerate(units)
                        if not u[6] and u[1] > tb_s and u[0] < tb_e
                    ]
                    if cov_u:
                        grp_out = cov_u
                    fset_all = _get_font_set(bs, be, as_, ae)

        raw_results.append((bs, be, as_, ae, fset_all, grp_out))

    # Coalesce any expanded candidate groups that now overlap or touch identically
    results: List[Tuple[int, int, int, int, Set[str], List[int]]] = []
    for item_r in raw_results:
        bs, be, as_, ae, fset_r, grp_r = item_r
        if results and bs <= results[-1][1] and as_ <= results[-1][3]:
            p_bs, p_be, p_as, p_ae, p_fs, p_grp = results[-1]
            m_bs, m_be = min(p_bs, bs), max(p_be, be)
            m_as, m_ae = min(p_as, as_), max(p_ae, ae)
            m_grp = sorted(set(p_grp) | set(grp_r))
            results[-1] = (m_bs, m_be, m_as, m_ae, p_fs | fset_r, m_grp)
        else:
            results.append(item_r)

    return char_ops, units, results


def _trim_synchronized_edges(
    b_text: str,
    a_text: str,
    sub_ops: Sequence[Tuple[str, int, int, int, int]],
    bs: int,
    be: int,
    as_: int,
    ae: int,
) -> Tuple[int, int, int, int]:
    sub_slice = [
        op for op in sub_ops
        if (op[1] < be and op[2] > bs) or (op[1] == op[2] and bs <= op[1] <= be and as_ <= op[3] <= ae)
    ]
    while sub_slice and sub_slice[0][0] == "equal":
        _, ob1, ob2, oa1, oa2 = sub_slice[0]
        k = 0
        while ob1 + k < ob2 and b_text[ob1 + k].isspace() and a_text[oa1 + k].isspace():
            k += 1
        bs = ob1 + k
        as_ = oa1 + k
        if bs == ob2:
            sub_slice.pop(0)
        else:
            sub_slice[0] = ("equal", bs, ob2, as_, oa2)
            break

    while sub_slice and sub_slice[-1][0] == "equal":
        _, ob1, ob2, oa1, oa2 = sub_slice[-1]
        k = 0
        while ob2 - 1 - k >= ob1 and b_text[ob2 - 1 - k].isspace() and a_text[oa2 - 1 - k].isspace():
            k += 1
        be = ob2 - k
        ae = oa2 - k
        if be == ob1:
            sub_slice.pop()
        else:
            sub_slice[-1] = ("equal", ob1, be, oa1, ae)
            break

    # Trim unchanged leading/trailing `[...]` / `[…]` ellipsis markers
    bt_sub = b_text[bs:be]
    at_sub = a_text[as_:ae]
    m_lead = re.match(r"^(?:\[\.\.\.\]|\[…\])\s+", bt_sub)
    if m_lead and at_sub.startswith(m_lead.group(0)):
        step = len(m_lead.group(0))
        bs += step
        as_ += step
        bt_sub = b_text[bs:be]
        at_sub = a_text[as_:ae]
    m_trail = re.search(r"\s+(?:\[\.\.\.\]|\[…\])$", bt_sub)
    if m_trail and at_sub.endswith(m_trail.group(0)):
        step = len(m_trail.group(0))
        be -= step
        ae -= step

    return bs, be, as_, ae


# ---------------------------------------------------------------------------
# 5. Paragraph Alignment, Remark Classification & Collision Disambiguation
# ---------------------------------------------------------------------------

def align_doc_units(b_units: Sequence[Dict], a_units: Sequence[Dict]) -> List[Tuple[str, Optional[int], Optional[int]]]:
    """
    Align units within each XML part (`word/document.xml`, `word/footnotes.xml`) separately,
    returning list of `(op_kind, b_idx, a_idx)` where `op_kind` in `('equal', 'replace', 'delete', 'insert')`.
    """
    out: List[Tuple[str, Optional[int], Optional[int]]] = []
    parts_order: List[str] = []
    for u in list(b_units) + list(a_units):
        if u["part"] not in parts_order:
            parts_order.append(u["part"])

    for part_name in parts_order:
        b_idxs = [i for i, u in enumerate(b_units) if u["part"] == part_name]
        a_idxs = [j for j, u in enumerate(a_units) if u["part"] == part_name]
        b_txts = [b_units[i]["text"] for i in b_idxs]
        a_txts = [a_units[j]["text"] for j in a_idxs]

        sm = difflib.SequenceMatcher(None, b_txts, a_txts, autojunk=False)
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for k in range(i2 - i1):
                    out.append(("equal", b_idxs[i1 + k], a_idxs[j1 + k]))
            elif tag == "delete":
                for k in range(i1, i2):
                    out.append(("delete", b_idxs[k], None))
            elif tag == "insert":
                for k in range(j1, j2):
                    out.append(("insert", None, a_idxs[k]))
            elif tag == "replace":
                len_b = i2 - i1
                len_a = j2 - j1
                if len_b == len_a:
                    for k in range(len_b):
                        out.append(("replace", b_idxs[i1 + k], a_idxs[j1 + k]))
                else:
                    # Pair by monotonic similarity when paragraph counts differ slightly
                    bi_cur = 0
                    aj_cur = 0
                    while bi_cur < len_b and aj_cur < len_a:
                        bt = b_txts[i1 + bi_cur]
                        at = a_txts[j1 + aj_cur]
                        sim_cur = difflib.SequenceMatcher(None, bt[:400], at[:400]).ratio()
                        sim_next_b = (
                            difflib.SequenceMatcher(None, b_txts[i1 + bi_cur + 1][:400], at[:400]).ratio()
                            if bi_cur + 1 < len_b
                            else -1.0
                        )
                        sim_next_a = (
                            difflib.SequenceMatcher(None, bt[:400], a_txts[j1 + aj_cur + 1][:400]).ratio()
                            if aj_cur + 1 < len_a
                            else -1.0
                        )
                        if sim_cur >= max(sim_next_b, sim_next_a) and sim_cur >= 0.28:
                            out.append(("replace", b_idxs[i1 + bi_cur], a_idxs[j1 + aj_cur]))
                            bi_cur += 1
                            aj_cur += 1
                        elif sim_next_b >= sim_next_a and sim_next_b >= 0.35:
                            out.append(("delete", b_idxs[i1 + bi_cur], None))
                            bi_cur += 1
                        elif sim_next_a >= 0.35:
                            out.append(("insert", None, a_idxs[j1 + aj_cur]))
                            aj_cur += 1
                        else:
                            out.append(("replace", b_idxs[i1 + bi_cur], a_idxs[j1 + aj_cur]))
                            bi_cur += 1
                            aj_cur += 1
                    while bi_cur < len_b:
                        out.append(("delete", b_idxs[i1 + bi_cur], None))
                        bi_cur += 1
                    while aj_cur < len_a:
                        out.append(("insert", None, a_idxs[j1 + aj_cur]))
                        aj_cur += 1
    return out


def resolve_item_base_remark(
    font_set: Set[str],
    b_unit: Optional[Dict],
    a_unit: Optional[Dict],
    op_kind: str = "replace",
) -> Tuple[str, bool]:
    """
    Determine `(base_remark, is_wuhao_only)` for a single extracted revision span.
    """
    ref_u = a_unit if a_unit is not None else b_unit
    is_fn = bool((b_unit and b_unit.get("is_footnote")) or (a_unit and a_unit.get("is_footnote")))
    is_sec_hdr = bool((b_unit and b_unit.get("is_section_heading")) or (a_unit and a_unit.get("is_section_heading")))
    sec_cat = (ref_u.get("section_category") if ref_u else None) or (b_unit.get("section_category") if b_unit else None)

    parts: List[str] = []
    is_wuhao_only = (font_set == {"wuhao"}) and not is_fn

    if op_kind == "delete":
        parts.append("整段删除")
    elif op_kind == "insert":
        parts.append("新增段落")

    if is_fn:
        parts.append("脚注")
    elif is_wuhao_only:
        parts.append("五号字体")
    elif "wuhao" in font_set and "normal" in font_set:
        parts.append("有摘自")

    if is_sec_hdr and sec_cat:
        parts.append(f"{sec_cat}（栏目名）")
    elif sec_cat in SECTION_CHILD_REMARK_MAP and not is_wuhao_only and not is_fn:
        parts.append(SECTION_CHILD_REMARK_MAP[sec_cat])

    return "，".join(parts), is_wuhao_only


def format_remark_with_count(base_remark: str, count: int) -> str:
    if count <= 1:
        return base_remark
    if base_remark:
        return f"{base_remark}，替换{count}处"
    return f"替换{count}处"


def _sync_trim_ws_span(
    b_txt: str,
    a_txt: str,
    bs: int,
    be: int,
    as_: int,
    ae: int,
) -> Tuple[int, int, int, int]:
    while bs < be and as_ < ae and b_txt[bs].isspace() and a_txt[as_].isspace() and b_txt[bs] == a_txt[as_]:
        bs += 1
        as_ += 1
    while be > bs and ae > as_ and b_txt[be - 1].isspace() and a_txt[ae - 1].isspace() and b_txt[be - 1] == a_txt[ae - 1]:
        be -= 1
        ae -= 1
    return bs, be, as_, ae


def _refresh_item_font_and_remark(item: Dict) -> None:
    bu = item.get("_b_unit")
    au = item.get("_a_unit")
    is_fn = bool((bu and bu.get("is_footnote")) or (au and au.get("is_footnote")))
    if is_fn:
        fset = {"normal"}
    else:
        fset = set()
        if bu:
            for k in range(item["bs"], item["be"]):
                if not bu["text"][k].isspace():
                    fset.add("wuhao" if is_wuhao_sz(bu["szs"][k]) else "normal")
        if au:
            for k in range(item["as"], item["ae"]):
                if not au["text"][k].isspace():
                    fset.add("wuhao" if is_wuhao_sz(au["szs"][k]) else "normal")
    base_rem, is_wh = resolve_item_base_remark(fset, bu, au, op_kind=item["op_kind"])
    item["font_set"] = fset
    item["base_remark"] = base_rem
    item["is_wuhao_only"] = is_wh


def _expand_item_one_step(item: Dict, allow_cross_font: bool = False) -> bool:
    """Expand `item` by 1 adjacent sentence unit inside its paragraph (preferring same font size)."""
    units = item.get("_p_units")
    grp: List[int] = item.get("_grp") or []
    b_txt: str = item.get("_full_b") or ""
    a_txt: str = item.get("_full_a") or ""
    if not units or not grp:
        return False

    target_fset = item["font_set"]
    first_i = grp[0]
    last_i = grp[-1]

    # Try left expansion across whitespace + 1 sentence unit
    l_idx = first_i - 1
    while l_idx >= 0 and units[l_idx][6]:
        l_idx -= 1
    if l_idx >= 0 and (allow_cross_font or not target_fset or units[l_idx][5] <= target_fset):
        new_grp = list(range(l_idx, last_i + 1))
        bs, be = units[new_grp[0]][0], units[new_grp[-1]][1]
        as_, ae = units[new_grp[0]][2], units[new_grp[-1]][3]
        bs, be, as_, ae = _sync_trim_ws_span(b_txt, a_txt, bs, be, as_, ae)
        item["_grp"] = new_grp
        item["bs"], item["be"], item["as"], item["ae"] = bs, be, as_, ae
        item["before"] = b_txt[bs:be]
        item["after"] = a_txt[as_:ae]
        if allow_cross_font:
            _refresh_item_font_and_remark(item)
        return True

    # Try right expansion across whitespace + 1 sentence unit
    r_idx = last_i + 1
    while r_idx < len(units) and units[r_idx][6]:
        r_idx += 1
    if r_idx < len(units) and (allow_cross_font or not target_fset or units[r_idx][5] <= target_fset):
        new_grp = list(range(first_i, r_idx + 1))
        bs, be = units[new_grp[0]][0], units[new_grp[-1]][1]
        as_, ae = units[new_grp[0]][2], units[new_grp[-1]][3]
        bs, be, as_, ae = _sync_trim_ws_span(b_txt, a_txt, bs, be, as_, ae)
        item["_grp"] = new_grp
        item["bs"], item["be"], item["as"], item["ae"] = bs, be, as_, ae
        item["before"] = b_txt[bs:be]
        item["after"] = a_txt[as_:ae]
        if allow_cross_font:
            _refresh_item_font_and_remark(item)
        return True

    return False


def _refresh_item_rich_runs(item: Dict) -> None:
    bu = item.get("_b_unit")
    au = item.get("_a_unit")
    op_k = item.get("op_kind", "replace")
    if op_k == "delete" and bu is not None:
        item["before_runs"] = slice_unit_rich_runs(bu, 0, len(bu["text"]))
        item["after_runs"] = []
    elif op_k == "insert" and au is not None:
        item["before_runs"] = []
        item["after_runs"] = slice_unit_rich_runs(au, 0, len(au["text"]))
    else:
        item["before_runs"] = slice_unit_rich_runs(bu, item["bs"], item["be"]) if bu is not None else []
        item["after_runs"] = slice_unit_rich_runs(au, item["as"], item["ae"]) if au is not None else []


def disambiguate_extracted_items(
    all_items: List[Dict],
    docs_b_units: Sequence[Sequence[Dict]],
    scheme: str,
) -> None:
    """
    Expand context within the same paragraph (preserving uniform font size) whenever an item's `before`
    string would collide with an unchanged occurrence (or a differently-edited occurrence) WITHIN THE SAME DOCUMENT.
    """
    for _round in range(6):
        any_expanded = False
        for it in all_items:
            nb = it["before"]
            na = it["after"]
            if not nb:
                continue
            d_i = it["doc_idx"]
            u_i = it["b_unit_idx"]

            if scheme == "scheme1" and not it["is_wuhao_only"]:
                # In Scheme 1 sequential per-doc mode: check if `nb` occurs unchanged BEFORE `(u_i, it['bs'])`
                # inside the SAME document `d_i`!
                collision = False
                for prev_u in range(0, u_i):
                    prev_txt = docs_b_units[d_i][prev_u]["text"]
                    if nb in prev_txt:
                        cov = any(
                            x["doc_idx"] == d_i and x["b_unit_idx"] == prev_u and nb in x["before"]
                            for x in all_items
                        )
                        if not cov:
                            collision = True
                            break
                if not collision and u_i is not None:
                    prefix_txt = docs_b_units[d_i][u_i]["text"][: it["bs"]]
                    if nb in prefix_txt:
                        cov = any(
                            x["doc_idx"] == d_i and x["b_unit_idx"] == u_i and x["be"] <= it["bs"] and nb in x["before"]
                            for x in all_items
                        )
                        if not cov:
                            collision = True
                if collision and (_expand_item_one_step(it, allow_cross_font=False) or _expand_item_one_step(it, allow_cross_font=True)):
                    any_expanded = True
            else:
                # Per-document replace-all semantics (Scheme 2 OR Scheme 1 merged wuhao within document `d_i`):
                doc_items = [x for x in all_items if x["doc_idx"] == d_i]
                total_occ = sum(u["text"].count(nb) for u in docs_b_units[d_i])
                covered_occ = sum(
                    x["before"].count(nb)
                    for x in doc_items
                    if (x["before"] == nb and x["after"] == na) or (nb in x["before"] and x["before"] != nb)
                )
                diff_after_conflict = any(
                    x["before"] == nb and x["after"] != na for x in doc_items
                )
                if (total_occ > covered_occ or diff_after_conflict) and (
                    _expand_item_one_step(it, allow_cross_font=False) or _expand_item_one_step(it, allow_cross_font=True)
                ):
                    any_expanded = True

        if not any_expanded:
            break

    # Deduplicate/merge overlapping expanded spans inside the SAME `(doc_idx, b_unit_idx)` if expansion caused overlap
    by_para: Dict[Tuple[int, Optional[int]], List[Dict]] = {}
    for it in all_items:
        by_para.setdefault((it["doc_idx"], it["b_unit_idx"]), []).append(it)

    rebuilt: List[Dict] = []
    for key_p, plist in by_para.items():
        if key_p[1] is None or len(plist) <= 1:
            rebuilt.extend(plist)
            continue
        plist.sort(key=lambda x: x["bs"])
        merged_p = [plist[0]]
        for cur in plist[1:]:
            prv = merged_p[-1]
            if cur["bs"] < prv["be"]:
                bs = min(prv["bs"], cur["bs"])
                be = max(prv["be"], cur["be"])
                as_ = min(prv["as"], cur["as"])
                ae = max(prv["ae"], cur["ae"])
                prv["bs"], prv["be"], prv["as"], prv["ae"] = bs, be, as_, ae
                prv["before"] = prv["_full_b"][bs:be]
                prv["after"] = prv["_full_a"][as_:ae]
                if prv.get("_grp") and cur.get("_grp"):
                    prv["_grp"] = list(range(min(prv["_grp"][0], cur["_grp"][0]), max(prv["_grp"][-1], cur["_grp"][-1]) + 1))
                _refresh_item_font_and_remark(prv)
            else:
                merged_p.append(cur)
        rebuilt.extend(merged_p)

    for it in rebuilt:
        _refresh_item_rich_runs(it)
    all_items[:] = rebuilt


# ---------------------------------------------------------------------------
# 6. Per-Document Scheme 1 & Scheme 2 Table Construction + Closed-Loop Self-Check (`自检`)
# ---------------------------------------------------------------------------

def _doc_heading_for_pair(pair: Dict, d_idx: int) -> str:
    return str(pair.get("doc_heading") or pair.get("doc_title") or pair.get("section_label") or f"第{d_idx + 1}篇").strip()


def build_scheme1_rows(
    all_items: Sequence[Dict],
    doc_pairs: Sequence[Dict],
) -> List[Dict]:
    """
    Scheme 1 (`方案一` — 按文档分组，跨文档绝不合并):
      - Emits a section header row per paired document (`doc_heading`, or `{doc_heading}（无改点）`);
      - Non-wuhao rows listed in exact appearance order within each document (Col A left blank);
      - `五号字体` (`is_wuhao_only`) rows merged ONLY within the same document!
    """
    rows_out: List[Dict] = []

    for d_idx, pair in enumerate(doc_pairs):
        hdr_title = _doc_heading_for_pair(pair, d_idx)
        d_items = [it for it in all_items if it["doc_idx"] == d_idx]
        if not d_items:
            rows_out.append({
                "row_type": "section_header",
                "section": f"{hdr_title}（无改点）",
                "has_changes": False,
                "doc_idx": d_idx,
                "before": "",
                "after": "",
                "remark": "",
                "count": 0,
                "is_wuhao_only": False,
                "op_kind": "header",
                "before_runs": [],
                "after_runs": [],
            })
            continue

        wuhao_counts: Dict[Tuple[str, str, str], int] = {}
        for it in d_items:
            if it["is_wuhao_only"]:
                k = (it["before"], it["after"], it["base_remark"])
                wuhao_counts[k] = wuhao_counts.get(k, 0) + 1

        seen_wuhao: Set[Tuple[str, str, str]] = set()
        sec_rows: List[Dict] = []
        for it in d_items:
            if it["is_wuhao_only"]:
                k = (it["before"], it["after"], it["base_remark"])
                if k in seen_wuhao:
                    continue
                seen_wuhao.add(k)
                cnt = wuhao_counts[k]
                sec_rows.append({
                    "row_type": "item",
                    "section": "",
                    "doc_idx": d_idx,
                    "before": it["before"],
                    "after": it["after"],
                    "remark": format_remark_with_count(it["base_remark"], cnt),
                    "count": cnt,
                    "is_wuhao_only": True,
                    "op_kind": it["op_kind"],
                    "before_runs": list(it.get("before_runs") or []),
                    "after_runs": list(it.get("after_runs") or []),
                })
            else:
                sec_rows.append({
                    "row_type": "item",
                    "section": "",
                    "doc_idx": d_idx,
                    "before": it["before"],
                    "after": it["after"],
                    "remark": it["base_remark"],
                    "count": 1,
                    "is_wuhao_only": False,
                    "op_kind": it["op_kind"],
                    "before_runs": list(it.get("before_runs") or []),
                    "after_runs": list(it.get("after_runs") or []),
                })

        if sec_rows:
            rows_out.append({
                "row_type": "section_header",
                "section": hdr_title,
                "has_changes": True,
                "doc_idx": d_idx,
                "before": "",
                "after": "",
                "remark": "",
                "count": 0,
                "is_wuhao_only": False,
                "op_kind": "header",
                "before_runs": [],
                "after_runs": [],
            })
            rows_out.extend(sec_rows)
        else:
            rows_out.append({
                "row_type": "section_header",
                "section": f"{hdr_title}（无改点）",
                "has_changes": False,
                "doc_idx": d_idx,
                "before": "",
                "after": "",
                "remark": "",
                "count": 0,
                "is_wuhao_only": False,
                "op_kind": "header",
                "before_runs": [],
                "after_runs": [],
            })

    return rows_out


def _build_scheme2_rows_for_single_doc(
    d_idx: int,
    d_items: Sequence[Dict],
    doc_b_units: Sequence[Dict],
) -> List[Dict]:
    """Merge identical items WITHIN `d_idx` only, order overlapping longer-first, and simulate on `doc_b_units`."""
    uniq_groups: List[Dict] = []
    seen_map: Dict[Tuple[str, str], int] = {}
    for it in d_items:
        if it["op_kind"] == "insert":
            uniq_groups.append({
                "before": it["before"],
                "after": it["after"],
                "base_remark": it["base_remark"],
                "is_wuhao_only": it["is_wuhao_only"],
                "op_kind": "insert",
                "doc_idx": d_idx,
                "a_unit_idx": it.get("a_unit_idx"),
                "first_idx": len(uniq_groups),
                "before_runs": list(it.get("before_runs") or []),
                "after_runs": list(it.get("after_runs") or []),
            })
            continue
        key = (it["before"], it["after"])
        if key not in seen_map:
            seen_map[key] = len(uniq_groups)
            uniq_groups.append({
                "before": it["before"],
                "after": it["after"],
                "base_remark": it["base_remark"],
                "is_wuhao_only": it["is_wuhao_only"],
                "op_kind": it["op_kind"],
                "first_idx": len(uniq_groups),
                "before_runs": list(it.get("before_runs") or []),
                "after_runs": list(it.get("after_runs") or []),
            })
        else:
            existing = uniq_groups[seen_map[key]]
            if not existing["base_remark"] and it["base_remark"]:
                existing["base_remark"] = it["base_remark"]

    n_u = len(uniq_groups)
    adj_undir: List[Set[int]] = [set() for _ in range(n_u)]
    for i in range(n_u):
        bi, ai = uniq_groups[i]["before"], uniq_groups[i]["after"]
        if not bi:
            continue
        cjk_i = has_cjk(bi)
        min_lcs = 12 if cjk_i else 25
        for j in range(i + 1, n_u):
            bj, aj = uniq_groups[j]["before"], uniq_groups[j]["after"]
            if not bj:
                continue
            ov = (bi in bj) or (bj in bi) or (bj in ai) or (bi in aj)
            if not ov and min(len(bi), len(bj)) >= min_lcs:
                m = difflib.SequenceMatcher(None, bi, bj, autojunk=False).find_longest_match(0, len(bi), 0, len(bj))
                if m.size >= min_lcs:
                    ov = True
            if ov:
                adj_undir[i].add(j)
                adj_undir[j].add(i)

    visited = [False] * n_u
    ordered_candidates: List[Dict] = []
    for start in range(n_u):
        if visited[start]:
            continue
        comp: List[int] = []
        stack = [start]
        visited[start] = True
        while stack:
            curr = stack.pop()
            comp.append(curr)
            for nxt in adj_undir[curr]:
                if not visited[nxt]:
                    visited[nxt] = True
                    stack.append(nxt)
        if len(comp) == 1:
            ordered_candidates.append(uniq_groups[comp[0]])
            continue

        dag: Dict[int, Set[int]] = {u: set() for u in comp}
        indeg: Dict[int, int] = {u: 0 for u in comp}
        for u in comp:
            for v in comp:
                if u == v:
                    continue
                bu, au = uniq_groups[u]["before"], uniq_groups[u]["after"]
                bv, av = uniq_groups[v]["before"], uniq_groups[v]["after"]
                if not bu or not bv:
                    continue
                if (bv in bu and bu != bv) or (bu in av and bu not in bv):
                    if v not in dag[u]:
                        dag[u].add(v)
                        indeg[v] += 1

        heap = [(-len(uniq_groups[u]["before"]), uniq_groups[u]["first_idx"], u) for u in comp if indeg[u] == 0]
        heapq.heapify(heap)
        comp_out: List[int] = []
        while heap:
            _, _, u = heapq.heappop(heap)
            comp_out.append(u)
            for v in dag[u]:
                indeg[v] -= 1
                if indeg[v] == 0:
                    heapq.heappush(heap, (-len(uniq_groups[v]["before"]), uniq_groups[v]["first_idx"], v))
        if len(comp_out) < len(comp):
            rem = [u for u in comp if u not in set(comp_out)]
            rem.sort(key=lambda u: (-len(uniq_groups[u]["before"]), uniq_groups[u]["first_idx"]))
            comp_out.extend(rem)

        for u in comp_out:
            ordered_candidates.append(uniq_groups[u])

    sim_paras = [u["text"] for u in doc_b_units]
    sec_rows: List[Dict] = []

    for cand in ordered_candidates:
        if cand["op_kind"] == "insert":
            sec_rows.append({
                "row_type": "item",
                "section": "",
                "doc_idx": d_idx,
                "before": "",
                "after": cand["after"],
                "remark": cand["base_remark"] or "新增段落",
                "count": 1,
                "is_wuhao_only": cand["is_wuhao_only"],
                "op_kind": "insert",
                "a_unit_idx": cand.get("a_unit_idx"),
                "before_runs": list(cand.get("before_runs") or []),
                "after_runs": list(cand.get("after_runs") or []),
            })
            continue

        nb = cand["before"]
        na = cand["after"]
        if not nb:
            continue
        eff_cnt = 0
        for p_i in range(len(sim_paras)):
            if cand["op_kind"] == "delete":
                if sim_paras[p_i] == nb:
                    sim_paras[p_i] = "__DELETED_PARA__"
                    eff_cnt += 1
            else:
                occ = sim_paras[p_i].count(nb)
                if occ > 0:
                    sim_paras[p_i] = sim_paras[p_i].replace(nb, na)
                    eff_cnt += occ

        if eff_cnt == 0:
            continue
        sec_rows.append({
            "row_type": "item",
            "section": "",
            "doc_idx": d_idx,
            "before": nb,
            "after": na,
            "remark": format_remark_with_count(cand["base_remark"], eff_cnt),
            "count": eff_cnt,
            "is_wuhao_only": cand["is_wuhao_only"],
            "op_kind": cand["op_kind"],
            "before_runs": list(cand.get("before_runs") or []),
            "after_runs": list(cand.get("after_runs") or []),
        })

    return sec_rows


def build_scheme2_rows(
    all_items: Sequence[Dict],
    docs_b_units: Sequence[Sequence[Dict]],
    doc_pairs: Optional[Sequence[Dict]] = None,
) -> List[Dict]:
    """
    Scheme 2 (`方案二` — 按文档分组，同一文档内重复改点全部合并，跨文档绝不合并):
      - Emits a section header row per paired document (`doc_heading`, or `{doc_heading}（无改点）`);
      - Merges all identical `(before, after)` items ONLY within the same document;
      - Overlapping rows inside the same document ordered longer-first (`-len(before)`) + topologically safe;
      - Simulated sequentially per document to compute exact effective replacement counts (`替换X处`).
    """
    rows_out: List[Dict] = []
    num_docs = len(doc_pairs) if doc_pairs is not None else len(docs_b_units)

    for d_idx in range(num_docs):
        pair = doc_pairs[d_idx] if (doc_pairs is not None and d_idx < len(doc_pairs)) else {"doc_heading": f"第{d_idx + 1}篇"}
        hdr_title = _doc_heading_for_pair(pair, d_idx)
        d_items = [it for it in all_items if it["doc_idx"] == d_idx]
        if not d_items:
            rows_out.append({
                "row_type": "section_header",
                "section": f"{hdr_title}（无改点）",
                "has_changes": False,
                "doc_idx": d_idx,
                "before": "",
                "after": "",
                "remark": "",
                "count": 0,
                "is_wuhao_only": False,
                "op_kind": "header",
                "before_runs": [],
                "after_runs": [],
            })
            continue

        sec_rows = _build_scheme2_rows_for_single_doc(d_idx, d_items, docs_b_units[d_idx])
        if sec_rows:
            rows_out.append({
                "row_type": "section_header",
                "section": hdr_title,
                "has_changes": True,
                "doc_idx": d_idx,
                "before": "",
                "after": "",
                "remark": "",
                "count": 0,
                "is_wuhao_only": False,
                "op_kind": "header",
                "before_runs": [],
                "after_runs": [],
            })
            rows_out.extend(sec_rows)
        else:
            rows_out.append({
                "row_type": "section_header",
                "section": f"{hdr_title}（无改点）",
                "has_changes": False,
                "doc_idx": d_idx,
                "before": "",
                "after": "",
                "remark": "",
                "count": 0,
                "is_wuhao_only": False,
                "op_kind": "header",
                "before_runs": [],
                "after_runs": [],
            })

    return rows_out


def verify_registration_by_replacement(
    table_rows: Sequence[Dict],
    docs_b_units: Sequence[Sequence[Dict]],
    docs_a_units: Sequence[Sequence[Dict]],
    doc_pairs: Sequence[Dict],
    scheme: str,
) -> Tuple[bool, List[Dict]]:
    """
    Closed-loop Self-Check (`自检` — strictly per document):
      Applies each document's registered rows onto a fresh copy of that document's `改前`
      and verifies 100% paragraph-by-paragraph equality with that document's `改后`!
    """
    sim = [[u["text"] for u in doc_u] for doc_u in docs_b_units]
    doc_count_mismatch = [False] * len(doc_pairs)

    if scheme == "scheme1":
        cursors = {d_i: [0, 0] for d_i in range(len(doc_pairs))}  # [p_idx, char_offset]
        for row in table_rows:
            if row["row_type"] != "item":
                continue
            d_i = int(row.get("doc_idx") or 0)
            op_k = row.get("op_kind", "replace")
            nb = row["before"]
            na = row["after"]
            cnt = int(row.get("count") or 1)

            if op_k == "insert":
                sim[d_i].insert(cursors[d_i][0], na)
                cursors[d_i] = [cursors[d_i][0] + 1, 0]
                continue

            if row.get("is_wuhao_only"):
                # Merged 五号字体 row within document `d_i` ONLY
                rem = cnt
                for p_i in range(len(sim[d_i])):
                    while rem > 0 and nb in sim[d_i][p_i]:
                        pos = sim[d_i][p_i].find(nb)
                        sim[d_i][p_i] = sim[d_i][p_i][:pos] + na + sim[d_i][p_i][pos + len(nb) :]
                        rem -= 1
                if rem != 0:
                    doc_count_mismatch[d_i] = True
                continue

            cur_p, cur_off = cursors[d_i]
            found = False
            for p_i in range(cur_p, len(sim[d_i])):
                if op_k == "delete":
                    if sim[d_i][p_i] == nb:
                        sim[d_i][p_i] = "__DELETED_PARA__"
                        cursors[d_i] = [p_i + 1, 0]
                        found = True
                        break
                    continue
                start_off = cur_off if p_i == cur_p else 0
                pos = sim[d_i][p_i].find(nb, start_off)
                if pos != -1:
                    sim[d_i][p_i] = sim[d_i][p_i][:pos] + na + sim[d_i][p_i][pos + len(nb) :]
                    cursors[d_i] = [p_i, pos + len(na)]
                    found = True
                    break
            if not found:
                doc_count_mismatch[d_i] = True
    else:
        for row in table_rows:
            if row["row_type"] != "item":
                continue
            d_i = int(row.get("doc_idx") or 0)
            op_k = row.get("op_kind", "replace")
            nb = row["before"]
            na = row["after"]
            exp_cnt = int(row.get("count") or 1)
            if op_k == "insert":
                a_u = row.get("a_unit_idx")
                ins_at = min(len(sim[d_i]), int(a_u)) if a_u is not None else len(sim[d_i])
                sim[d_i].insert(ins_at, na)
                continue
            actual_cnt = 0
            for p_i in range(len(sim[d_i])):
                if op_k == "delete":
                    if sim[d_i][p_i] == nb and actual_cnt < exp_cnt:
                        sim[d_i][p_i] = "__DELETED_PARA__"
                        actual_cnt += 1
                else:
                    while actual_cnt < exp_cnt and nb in sim[d_i][p_i]:
                        pos = sim[d_i][p_i].find(nb)
                        sim[d_i][p_i] = sim[d_i][p_i][:pos] + na + sim[d_i][p_i][pos + len(nb) :]
                        actual_cnt += 1
            if actual_cnt != exp_cnt:
                doc_count_mismatch[d_i] = True

    details: List[Dict] = []
    all_passed = True
    for d_i, pair in enumerate(doc_pairs):
        sim_clean = [t for t in sim[d_i] if t != "__DELETED_PARA__"]
        target_clean = [u["text"] for u in docs_a_units[d_i]]
        if sim_clean == target_clean and not doc_count_mismatch[d_i]:
            diff_cnt = 0
            passed = True
        else:
            sm = difflib.SequenceMatcher(None, sim_clean, target_clean, autojunk=False)
            diff_cnt = sum(max(i2 - i1, j2 - j1) for tag, i1, i2, j1, j2 in sm.get_opcodes() if tag != "equal")
            if diff_cnt == 0 and doc_count_mismatch[d_i]:
                diff_cnt = 1
            passed = False
            all_passed = False
        details.append({
            "section": pair["section_label"],
            "doc_title": pair["doc_title"],
            "passed": passed,
            "diff_count": diff_cnt,
        })

    return all_passed, details


# ---------------------------------------------------------------------------
# 7. Yellow-Highlighted Tracked-Change Comparison `.docx` Writer (`对比稿`)
# ---------------------------------------------------------------------------

def _strip_all_highlights_in_tree(root: ET.Element) -> None:
    for rpr in root.findall(f".//{W}rPr"):
        for hl in list(rpr.findall(f"{W}highlight")):
            rpr.remove(hl)


def _clone_rpr_with_yellow(base_rpr: Optional[ET.Element], yellow: bool) -> ET.Element:
    rpr = copy.deepcopy(base_rpr) if base_rpr is not None else ET.Element(f"{W}rPr")
    for hl in list(rpr.findall(f"{W}highlight")):
        rpr.remove(hl)
    if yellow:
        hl_el = ET.Element(f"{W}highlight", {f"{W}val": "yellow"})
        if docx_xml_utils is not None:
            docx_xml_utils.insert_rpr_child_ordered(rpr, hl_el)
        else:
            rpr.append(hl_el)
    return rpr


def _make_text_or_del_run(text: str, rpr: ET.Element, is_del: bool = False) -> List[ET.Element]:
    if not text:
        return []
    runs: List[ET.Element] = []
    parts = re.split(r"([\t\n])", text)
    for part in parts:
        if not part:
            continue
        r_el = ET.Element(f"{W}r")
        r_el.append(copy.deepcopy(rpr))
        if part == "\t":
            ET.SubElement(r_el, f"{W}tab")
        elif part == "\n":
            ET.SubElement(r_el, f"{W}br")
        else:
            t_tag = f"{W}delText" if is_del else f"{W}t"
            t_el = ET.SubElement(r_el, t_tag)
            if part.startswith(" ") or part.endswith(" "):
                t_el.set(XML_SPACE, "preserve")
            t_el.text = part
        runs.append(r_el)
    return runs


def _rebuild_diff_paragraph(
    orig_p: ET.Element,
    b_unit: Dict,
    a_unit: Dict,
    char_ops: Sequence[Tuple[str, int, int, int, int]],
    reg_spans: Sequence[Tuple[int, int, int, int]],
    rev_id_counter: List[int],
    now_iso: str,
) -> None:
    """Replace `orig_p` contents (keeping `w:pPr`) with tracked changes (`w:del`/`w:ins`) + yellow strictly on `reg_spans`."""
    ppr = orig_p.find(f"{W}pPr")
    ppr_copy = copy.deepcopy(ppr) if ppr is not None else None
    for ch in list(orig_p):
        orig_p.remove(ch)
    if ppr_copy is not None:
        for rpr_p in ppr_copy.findall(f"{W}rPr"):
            for hl in list(rpr_p.findall(f"{W}highlight")):
                rpr_p.remove(hl)
        orig_p.append(ppr_copy)

    b_txt = b_unit["text"]
    a_txt = a_unit["text"]
    b_rprs = b_unit["rprs"]
    a_rprs = a_unit["rprs"]

    b_ylw = [False] * len(b_txt)
    a_ylw = [False] * len(a_txt)
    for bs, be, as_, ae in reg_spans:
        for i in range(max(0, bs), min(len(b_txt), be)):
            b_ylw[i] = True
        for j in range(max(0, as_), min(len(a_txt), ae)):
            a_ylw[j] = True

    def _emit_char_range(container: ET.Element, txt: str, rprs_arr: Sequence[Optional[ET.Element]], ylw_arr: Sequence[bool], s: int, e: int, is_del: bool) -> None:
        if e <= s:
            return
        cur_start = s
        for idx in range(s + 1, e + 1):
            same = False
            if idx < e:
                r1 = rprs_arr[cur_start] if cur_start < len(rprs_arr) else None
                r2 = rprs_arr[idx] if idx < len(rprs_arr) else None
                s1 = ET.tostring(r1, encoding="unicode") if r1 is not None else ""
                s2 = ET.tostring(r2, encoding="unicode") if r2 is not None else ""
                same = (ylw_arr[cur_start] == ylw_arr[idx]) and (s1 == s2)
            if not same:
                base_r = rprs_arr[cur_start] if cur_start < len(rprs_arr) else None
                eff_rpr = _clone_rpr_with_yellow(base_r, ylw_arr[cur_start])
                for r_node in _make_text_or_del_run(txt[cur_start:idx], eff_rpr, is_del=is_del):
                    container.append(r_node)
                cur_start = idx

    for tag, b1, b2, a1, a2 in char_ops:
        if tag == "equal":
            # In equal op, highlight yellow ONLY when BOTH b_ylw and a_ylw are True for that char
            comb_ylw = [bool(b_ylw[b1 + k] and a_ylw[a1 + k]) for k in range(b2 - b1)]
            sub_rprs = [b_rprs[b1 + k] if (b1 + k) < len(b_rprs) else None for k in range(b2 - b1)]
            _emit_char_range(orig_p, b_txt[b1:b2], sub_rprs, comb_ylw, 0, b2 - b1, is_del=False)
        else:
            if b2 > b1:
                rev_id_counter[0] += 1
                del_el = ET.SubElement(
                    orig_p,
                    f"{W}del",
                    {f"{W}id": str(rev_id_counter[0]), f"{W}author": "整理组", f"{W}date": now_iso},
                )
                _emit_char_range(del_el, b_txt, b_rprs, b_ylw, b1, b2, is_del=True)
            if a2 > a1:
                rev_id_counter[0] += 1
                ins_el = ET.SubElement(
                    orig_p,
                    f"{W}ins",
                    {f"{W}id": str(rev_id_counter[0]), f"{W}author": "整理组", f"{W}date": now_iso},
                )
                _emit_char_range(ins_el, a_txt, a_rprs, a_ylw, a1, a2, is_del=False)


def render_typeset_comparison_docx(
    before_path: Path,
    out_path: Path,
    b_units: Sequence[Dict],
    a_units: Sequence[Dict],
    para_diff_map: Dict[int, Tuple[int, List[Tuple[str, int, int, int, int]], List[Tuple[int, int, int, int]]]],
    deleted_b_idxs: Set[int],
    inserted_a_list: Sequence[Tuple[int, int]],
) -> Path:
    """
    Generate yellow-highlighted tracked-change `对比稿` `.docx` from `before_path`,
    ensuring yellow highlights match the registered spans 100%.
    """
    out_path.parent.mkdir(parents=True, exist_ok=True)
    now_iso = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    rev_id = [100]

    with zipfile.ZipFile(before_path, "r") as zin:
        if docx_xml_utils:
            docx_xml_utils._validate_docx_zip(zin)
            members = {
                name: docx_xml_utils.read_docx_member_bounded(zin, name)
                for name in zin.namelist()
            }
        else:
            members = {name: zin.read(name) for name in zin.namelist()}

    doc_root = (
        docx_xml_utils.parse_safe_openxml_bytes(members["word/document.xml"])
        if docx_xml_utils
        else ET.fromstring(members["word/document.xml"])
    )
    _strip_all_highlights_in_tree(doc_root)

    # Collect body paragraphs in exact `loc_idx` order
    body = doc_root.find(f"{W}body")
    body_p_list: List[ET.Element] = []
    if body is not None:
        for ch in body:
            ctag = ch.tag.split("}")[-1]
            if ctag == "p":
                body_p_list.append(ch)
            elif ctag == "tbl":
                body_p_list.extend(ch.findall(f".//{W}tc/{W}p"))

    fn_root = (
        (
            docx_xml_utils.parse_safe_openxml_bytes(members["word/footnotes.xml"])
            if docx_xml_utils
            else ET.fromstring(members["word/footnotes.xml"])
        )
        if "word/footnotes.xml" in members
        else None
    )
    fn_p_list: List[ET.Element] = []
    if fn_root is not None:
        _strip_all_highlights_in_tree(fn_root)
        for fn_el in fn_root.findall(f"{W}footnote"):
            if (fn_el.get(f"{W}type") or "").lower() in ("separator", "continuationseparator"):
                continue
            fn_p_list.extend(fn_el.findall(f".//{W}p"))

    for b_idx, b_u in enumerate(b_units):
        p_node = (
            body_p_list[b_u["loc_idx"]]
            if b_u["part"] == "word/document.xml" and b_u["loc_idx"] < len(body_p_list)
            else (fn_p_list[b_u["loc_idx"]] if b_u["part"] == "word/footnotes.xml" and b_u["loc_idx"] < len(fn_p_list) else None)
        )
        if p_node is None:
            continue

        if b_idx in para_diff_map:
            a_idx, char_ops, reg_spans = para_diff_map[b_idx]
            _rebuild_diff_paragraph(p_node, b_u, a_units[a_idx], char_ops, reg_spans, rev_id, now_iso)
        elif b_idx in deleted_b_idxs and b_u["text"]:
            char_ops_del = [("delete", 0, len(b_u["text"]), 0, 0)]
            reg_del = [(0, len(b_u["text"]), 0, 0)]
            empty_a = {"text": "", "rprs": []}
            _rebuild_diff_paragraph(p_node, b_u, empty_a, char_ops_del, reg_del, rev_id, now_iso)

    # Handle whole inserted paragraphs in body if any
    if body is not None and inserted_a_list:
        for ins_after_b_idx, a_idx in reversed(list(inserted_a_list)):
            a_u = a_units[a_idx]
            new_p = ET.Element(f"{W}p")
            rev_id[0] += 1
            ins_el = ET.SubElement(
                new_p,
                f"{W}ins",
                {f"{W}id": str(rev_id[0]), f"{W}author": "整理组", f"{W}date": now_iso},
            )
            eff_rpr = _clone_rpr_with_yellow(a_u["rprs"][0] if a_u["rprs"] else None, True)
            for r_node in _make_text_or_del_run(a_u["text"], eff_rpr, is_del=False):
                ins_el.append(r_node)
            body_children = list(body)
            insert_pos = min(len(body_children), max(0, ins_after_b_idx + 1))
            body.insert(insert_pos, new_p)

    if docx_xml_utils:
        valid_hl = set()
        if "word/_rels/document.xml.rels" in members:
            valid_hl = docx_xml_utils._extract_valid_hyperlink_rids_from_rels_bytes(
                members["word/_rels/document.xml.rels"]
            )
        _, src_ns_pairs = docx_xml_utils.register_xml_namespaces(members["word/document.xml"])
        decl_pfxs = {
            pfx
            for pfx, _ in list(docx_xml_utils.STANDARD_DOC_ROOT_NS_DECLS) + list(src_ns_pairs or ())
            if pfx
        }
        cmts_root = None
        if "word/comments.xml" in members:
            try:
                cmts_root = docx_xml_utils.parse_safe_openxml_bytes(members["word/comments.xml"])
            except Exception:
                cmts_root = None
        docx_xml_utils.sanitize_document_ooxml(
            doc_root,
            cmts_root,
            valid_hyperlink_rids=valid_hl,
            declared_ns_prefixes=decl_pfxs,
        )
        members["word/document.xml"] = docx_xml_utils.serialize_document_xml_with_standard_ns(
            doc_root, extra_ns_pairs=src_ns_pairs
        )
    else:
        members["word/document.xml"] = ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)

    if fn_root is not None:
        if docx_xml_utils:
            valid_fn_hl = set()
            if "word/_rels/footnotes.xml.rels" in members:
                valid_fn_hl = docx_xml_utils._extract_valid_hyperlink_rids_from_rels_bytes(
                    members["word/_rels/footnotes.xml.rels"]
                )
            docx_xml_utils._enforce_canonical_ooxml_structure(
                fn_root, valid_hyperlink_rids=valid_fn_hl, is_comments_part=False
            )
            members["word/footnotes.xml"] = docx_xml_utils._serialize_xml_preserving_root_ns(
                fn_root, members["word/footnotes.xml"]
            )
        else:
            members["word/footnotes.xml"] = ET.tostring(fn_root, encoding="utf-8", xml_declaration=True)

    target_p = out_path
    for attempt in range(1, 20):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zout:
                for mname, mbytes in members.items():
                    zout.writestr(mname, mbytes)
            return target_p
        except PermissionError:
            target_p = out_path.with_name(f"{out_path.stem}_新{attempt if attempt > 1 else ''}{out_path.suffix}")
    raise PermissionError(f"无法写入对比稿（可能已在 Word 中打开）：{out_path}")


# ---------------------------------------------------------------------------
# 8. Rich-Text OOXML `.xlsx` & `.docx` Registration Table Writers
# ---------------------------------------------------------------------------

def _xml_escape_cell(text: str) -> str:
    # Strip illegal XML 1.0 control chars except \t, \n, \r
    cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text or "")
    return (
        cleaned.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _col_letter(col_idx_1based: int) -> str:
    res = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _half_pt_to_pt_str(sz_half_pt: str) -> str:
    try:
        hp = int(str(sz_half_pt or "24").strip())
        if hp <= 4:
            hp = 24
    except ValueError:
        hp = 24
    return str(hp // 2) if hp % 2 == 0 else f"{hp / 2:.1f}"


def _split_cjk_ascii_subruns(seg_text: str, fmt: RichFmtTuple) -> List[Tuple[str, str]]:
    """Return `(sub_text, chosen_font_name)` pairs so CJK uses `font_ea` and Latin uses `font_ascii` in Excel."""
    f_ea, f_asc = fmt[0], fmt[1]
    if not seg_text:
        return []
    if f_ea and f_asc and f_ea != f_asc:
        def _is_neutral(ch: str) -> bool:
            return ch.isspace() or ch in "—–―·・…“”‘’\"'()（）[]【】《》〈〉:：;；,，.。!！?？-—"

        first_cjk = has_cjk(seg_text)
        for ch0 in seg_text:
            if not _is_neutral(ch0):
                first_cjk = has_cjk(ch0)
                break
        out: List[Tuple[str, str]] = []
        cur_s = 0
        cur_cjk = first_cjk
        for idx in range(1, len(seg_text)):
            ch = seg_text[idx]
            c_cjk = cur_cjk if _is_neutral(ch) else has_cjk(ch)
            if c_cjk != cur_cjk:
                out.append((seg_text[cur_s:idx], f_ea if cur_cjk else f_asc))
                cur_s = idx
                cur_cjk = c_cjk
        out.append((seg_text[cur_s:], f_ea if cur_cjk else f_asc))
        return out
    chosen = f_ea or f_asc or ("宋体" if has_cjk(seg_text) else "Arial")
    return [(seg_text, chosen)]


def _build_xlsx_cell_xml(
    c_ref: str,
    st_id: int,
    plain_val: str,
    rich_runs: Optional[Sequence[RichSegment]] = None,
) -> str:
    if not rich_runs or not plain_val:
        esc = _xml_escape_cell(str(plain_val or ""))
        return f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>'

    parts = [f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is>']
    emitted = 0
    for seg_txt, fmt in rich_runs:
        if not seg_txt:
            continue
        _, _, sz_hp, col_hex, is_b, is_i, is_u = fmt
        pt_s = _half_pt_to_pt_str(sz_hp)
        rgb_argb = f"FF{col_hex}" if (col_hex and _HEX6_RE.match(col_hex)) else "FF000000"
        for sub_txt, f_name in _split_cjk_ascii_subruns(seg_txt, fmt):
            if not sub_txt:
                continue
            emitted += 1
            f_esc = _xml_escape_cell(f_name or "Arial")
            t_esc = _xml_escape_cell(sub_txt)
            # Strict ECMA-376 §18.4.7 CT_RPrElt child order: rFont -> b -> i -> color -> sz -> u
            rpr_bits = [f'<rFont val="{f_esc}"/>']
            if is_b:
                rpr_bits.append("<b/>")
            if is_i:
                rpr_bits.append("<i/>")
            rpr_bits.append(f'<color rgb="{rgb_argb}"/>')
            rpr_bits.append(f'<sz val="{pt_s}"/>')
            if is_u:
                rpr_bits.append("<u/>")
            parts.append(f"<r><rPr>{''.join(rpr_bits)}</rPr><t xml:space=\"preserve\">{t_esc}</t></r>")

    if emitted == 0:
        esc = _xml_escape_cell(str(plain_val or ""))
        return f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>'

    parts.append("</is></c>")
    return "".join(parts)


def _build_worksheet_xml(
    rows_data: Sequence[Tuple[Sequence[str], int, Optional[Dict[int, Sequence[RichSegment]]]]],
    col_widths: Sequence[float],
    freeze_top_row: bool = True,
) -> bytes:
    """
    `rows_data`: sequence of `(cell_strings, style_id, optional_rich_map_by_1based_col)` where `style_id`:
      - `1`: header row (bold, slate fill `#E2E8F0`, centered/left)
      - `2`: section divider row (bold, warm cream fill `#FFF2CC`)
      - `0`: normal data row (wrapText=1, top-aligned, thin borders)
    """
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
    lines.append("</cols>")
    lines.append("<sheetData>")

    for r_i, (cells, st_id, rich_map) in enumerate(rows_data, start=1):
        lines.append(f'<row r="{r_i}">')
        for c_i, val in enumerate(cells, start=1):
            c_ref = f"{_col_letter(c_i)}{r_i}"
            r_runs = rich_map.get(c_i) if rich_map else None
            lines.append(_build_xlsx_cell_xml(c_ref, st_id, str(val or ""), rich_runs=r_runs))
        lines.append("</row>")

    lines.append("</sheetData></worksheet>")
    return "".join(lines).encode("utf-8")


def write_typeset_registration_xlsx(
    xlsx_path: Path,
    table_rows: Sequence[Dict],
    scheme: str,
    summary_info: Dict,
) -> Path:
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    sheet1_rows: List[Tuple[Sequence[str], int, Optional[Dict[int, Sequence[RichSegment]]]]] = [
        (("篇章 / 文档", "改前", "改后", "备注"), 1, None)
    ]
    for r in table_rows:
        if r["row_type"] == "section_header":
            sheet1_rows.append(((r["section"], "", "", ""), 2, None))
        else:
            rmap: Dict[int, Sequence[RichSegment]] = {}
            if r.get("before_runs"):
                rmap[2] = r["before_runs"]
            if r.get("after_runs"):
                rmap[3] = r["after_runs"]
            sheet1_rows.append(((r.get("section", ""), r["before"], r["after"], r["remark"]), 0, rmap or None))

    scheme_name = (
        "方案一（按文档分组 · 仅合并同文档内五号字体）"
        if scheme == "scheme1"
        else "方案二（按文档分组 · 同文档内重复全部合并且长句排前）"
    )
    sc_status = "✅ 自检通过（按各文档登记内容和次数替换改前后，与改后全文 100% 完全一致）" if summary_info["self_check_passed"] else "⚠️ 自检存在差异，请核查明细"

    sheet2_rows: List[Tuple[Sequence[str], int, Optional[Dict[int, Sequence[RichSegment]]]]] = [
        (("核查项目", "结果 / 说明"), 1, None),
        (("登记方案", scheme_name), 0, None),
        (("配对文档总数", f"{summary_info['paired_count']} 对"), 0, None),
        (("有改点文档数", f"{summary_info['changed_doc_count']} 篇"), 0, None),
        (("无改点文档（表内已标无改点）", "、".join(summary_info["unchanged_docs"]) if summary_info["unchanged_docs"] else "无"), 0, None),
        (("登记表改点总条数", f"{summary_info['registered_rows_count']} 条（跨文档独立不合并）"), 0, None),
        (("五号字体条数", f"{summary_info['wuhao_rows_count']} 条"), 0, None),
        (("闭环替换自检结果", sc_status), 2, None),
    ]
    for det in summary_info.get("self_check_details", []):
        st_str = "✅ 100% 完全一致" if det["passed"] else f"❌ 剩余差异段落 {det['diff_count']} 处"
        sheet2_rows.append(((f"{det['doc_title']}", st_str), 0, None))

    s1_bytes = _build_worksheet_xml(sheet1_rows, col_widths=(30.0, 66.0, 66.0, 22.0), freeze_top_row=True)
    s2_bytes = _build_worksheet_xml(sheet2_rows, col_widths=(44.0, 66.0), freeze_top_row=True)

    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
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
        "<sheets>"
        '<sheet name="改点登记" sheetId="1" r:id="rId1"/>'
        '<sheet name="自检与统计汇总" sheetId="2" r:id="rId2"/>'
        "</sheets></workbook>"
    ).encode("utf-8")

    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    # Fill 3 = warm light cream `#FFF2CC` matching typesetting group section header rows
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="微软雅黑"/></font>'
        '<font><b/><sz val="11"/><name val="微软雅黑"/></font>'
        "</fonts>"
        '<fills count="4">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        "<border>"
        '<left style="thin"><color rgb="FFCBD5E1"/></left>'
        '<right style="thin"><color rgb="FFCBD5E1"/></right>'
        '<top style="thin"><color rgb="FFCBD5E1"/></top>'
        '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
        "<diagonal/></border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        "</cellXfs>"
        "</styleSheet>"
    ).encode("utf-8")

    target_p = xlsx_path
    for attempt in range(1, 20):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", ct_xml)
                zf.writestr("_rels/.rels", root_rels)
                zf.writestr("xl/workbook.xml", wb_xml)
                zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
                zf.writestr("xl/styles.xml", styles_xml)
                zf.writestr("xl/worksheets/sheet1.xml", s1_bytes)
                zf.writestr("xl/worksheets/sheet2.xml", s2_bytes)
            return target_p
        except PermissionError:
            target_p = xlsx_path.with_name(f"{xlsx_path.stem}_新{attempt if attempt > 1 else ''}{xlsx_path.suffix}")
    raise PermissionError(f"无法写入登记表（可能已在 Excel 中打开）：{xlsx_path}")


def _build_word_rpr_xml(fmt: RichFmtTuple) -> str:
    """Build strict ECMA-376 compliant `<w:rPr>` XML preserving font family, size, color, bold, italic, underline."""
    f_ea, f_asc, sz_hp, col_hex, is_b, is_i, is_u = fmt
    ea = _xml_escape_cell(f_ea or f_asc or "宋体")
    asc = _xml_escape_cell(f_asc or f_ea or "Times New Roman")
    try:
        hp = int(str(sz_hp or "24").strip())
        if hp <= 4:
            hp = 24
    except ValueError:
        hp = 24
    # Strict ECMA-376 WML `CT_RPr` order: rFonts -> b -> bCs -> i -> iCs -> color -> sz -> szCs -> u
    bits = [f'<w:rFonts w:ascii="{asc}" w:hAnsi="{asc}" w:eastAsia="{ea}" w:cs="{asc}"/>']
    if is_b:
        bits.append("<w:b/><w:bCs/>")
    if is_i:
        bits.append("<w:i/><w:iCs/>")
    if col_hex and _HEX6_RE.match(col_hex):
        bits.append(f'<w:color w:val="{col_hex.upper()}"/>')
    else:
        bits.append('<w:color w:val="000000"/>')
    bits.append(f'<w:sz w:val="{hp}"/><w:szCs w:val="{hp}"/>')
    if is_u:
        bits.append('<w:u w:val="single"/>')
    return f"<w:rPr>{''.join(bits)}</w:rPr>"


def _build_word_runs_for_text(text: str, rpr_xml: str) -> str:
    if not text:
        return ""
    out: List[str] = []
    for part in re.split(r"([\t\n])", text):
        if not part:
            continue
        if part == "\t":
            out.append(f"<w:r>{rpr_xml}<w:tab/></w:r>")
        elif part == "\n":
            out.append(f"<w:r>{rpr_xml}<w:br/></w:r>")
        else:
            esc = _xml_escape_cell(part)
            sp = ' xml:space="preserve"' if (part.startswith(" ") or part.endswith(" ")) else ""
            out.append(f"<w:r>{rpr_xml}<w:t{sp}>{esc}</w:t></w:r>")
    return "".join(out)


def _build_word_cell_xml(
    width_dxa: int,
    plain_val: str,
    rich_runs: Optional[Sequence[RichSegment]] = None,
    fill_hex: Optional[str] = None,
    bold_plain: bool = False,
    sz_plain_hp: int = 21,
) -> str:
    shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill_hex}"/>' if fill_hex else ""
    tc_pr = f'<w:tcPr><w:tcW w:w="{width_dxa}" w:type="dxa"/>{shd}<w:vAlign w:val="top"/></w:tcPr>'
    p_pr = '<w:pPr><w:spacing w:before="40" w:after="40" w:line="276" w:lineRule="auto"/></w:pPr>'

    if rich_runs and plain_val:
        r_chunks = [_build_word_runs_for_text(seg_t, _build_word_rpr_xml(fmt)) for seg_t, fmt in rich_runs if seg_t]
        body_runs = "".join(r_chunks)
    elif plain_val:
        p_fmt: RichFmtTuple = ("微软雅黑", "Arial", str(sz_plain_hp), None, bold_plain, False, False)
        body_runs = _build_word_runs_for_text(plain_val, _build_word_rpr_xml(p_fmt))
    else:
        body_runs = ""

    return f"<w:tc>{tc_pr}<w:p>{p_pr}{body_runs}</w:p></w:tc>"


def write_typeset_registration_docx(
    docx_path: Path,
    table_rows: Sequence[Dict],
    scheme: str,
    summary_info: Dict,
) -> Path:
    """
    Export companion Word `.docx` registration table (A4 Landscape, 4 columns)
    preserving 100% original font family, font size, color (blue/red/black), and bold/italic/underline!
    """
    docx_path.parent.mkdir(parents=True, exist_ok=True)
    col_ws = (2500, 5400, 5400, 2098)  # Total = 15398 dxa on A4 Landscape (16838 - 2*720 margins)
    total_w = sum(col_ws)

    tr_list: List[str] = []
    # Header row
    hdr_cells = [
        _build_word_cell_xml(col_ws[0], "篇章 / 文档", fill_hex="E2E8F0", bold_plain=True, sz_plain_hp=22),
        _build_word_cell_xml(col_ws[1], "改前", fill_hex="E2E8F0", bold_plain=True, sz_plain_hp=22),
        _build_word_cell_xml(col_ws[2], "改后", fill_hex="E2E8F0", bold_plain=True, sz_plain_hp=22),
        _build_word_cell_xml(col_ws[3], "备注", fill_hex="E2E8F0", bold_plain=True, sz_plain_hp=22),
    ]
    tr_list.append(f"<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>{''.join(hdr_cells)}</w:tr>")

    for r in table_rows:
        if r["row_type"] == "section_header":
            sec_cells = [
                _build_word_cell_xml(col_ws[0], r["section"], fill_hex="FFF2CC", bold_plain=True, sz_plain_hp=22),
                _build_word_cell_xml(col_ws[1], "", fill_hex="FFF2CC"),
                _build_word_cell_xml(col_ws[2], "", fill_hex="FFF2CC"),
                _build_word_cell_xml(col_ws[3], "", fill_hex="FFF2CC"),
            ]
            tr_list.append(f"<w:tr><w:trPr><w:cantSplit/></w:trPr>{''.join(sec_cells)}</w:tr>")
        else:
            item_cells = [
                _build_word_cell_xml(col_ws[0], r.get("section", ""), sz_plain_hp=21),
                _build_word_cell_xml(col_ws[1], r["before"], rich_runs=r.get("before_runs"), sz_plain_hp=24),
                _build_word_cell_xml(col_ws[2], r["after"], rich_runs=r.get("after_runs"), sz_plain_hp=24),
                _build_word_cell_xml(col_ws[3], r["remark"], sz_plain_hp=21),
            ]
            tr_list.append(f"<w:tr>{''.join(item_cells)}</w:tr>")

    sc_txt = (
        f"闭环自检通过：共配对 {summary_info['paired_count']} 篇（有改点 {summary_info['changed_doc_count']} 篇），"
        f"登记 {summary_info['registered_rows_count']} 条改点，按文档替换改前后与改后全文 100% 完全一致。"
        if summary_info["self_check_passed"]
        else "闭环自检提醒：存在细微差异，请核查 Excel 汇总页明细。"
    )
    foot_fmt: RichFmtTuple = ("微软雅黑", "Arial", "20", "334155", False, False, False)
    foot_p = f'<w:p><w:pPr><w:spacing w:before="120" w:after="60"/></w:pPr>{_build_word_runs_for_text(sc_txt, _build_word_rpr_xml(foot_fmt))}</w:p>'

    grid_cols = "".join(f'<w:gridCol w:w="{w}"/>' for w in col_ws)
    tbl_xml = (
        "<w:tbl>"
        "<w:tblPr>"
        f'<w:tblW w:w="{total_w}" w:type="dxa"/>'
        '<w:tblBorders>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        "</w:tblBorders>"
        '<w:tblCellMar>'
        '<w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/>'
        "</w:tblCellMar>"
        "</w:tblPr>"
        f"<w:tblGrid>{grid_cols}</w:tblGrid>"
        f"{''.join(tr_list)}"
        "</w:tbl>"
    )

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<w:body>"
        f"{tbl_xml}"
        f"{foot_p}"
        '<w:sectPr>'
        '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
        '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/>'
        "</w:sectPr>"
        "</w:body></w:document>"
    ).encode("utf-8")

    styles_doc = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:cs="Times New Roman"/>'
        '<w:sz w:val="24"/><w:szCs w:val="24"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        "</w:styles>"
    ).encode("utf-8")

    ct_doc = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    ).encode("utf-8")

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    ).encode("utf-8")

    target_p = docx_path
    for attempt in range(1, 20):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", ct_doc)
                zf.writestr("_rels/.rels", root_rels)
                zf.writestr("word/document.xml", doc_xml)
                zf.writestr("word/_rels/document.xml.rels", doc_rels)
                zf.writestr("word/styles.xml", styles_doc)
            return target_p
        except PermissionError:
            target_p = docx_path.with_name(f"{docx_path.stem}_新{attempt if attempt > 1 else ''}{docx_path.suffix}")
    raise PermissionError(f"无法写入 Word 版登记表（可能已在 Word 中打开）：{docx_path}")


# ---------------------------------------------------------------------------
# 9. End-to-End Pipeline Entry Point (`run_typeset_registration_pipeline`)
# ---------------------------------------------------------------------------

def run_typeset_registration_pipeline(
    before_dir: Union[str, Path],
    after_dir: Union[str, Path],
    output_dir: Union[str, Path],
    scheme: str = "scheme1",
    date_str: str = "",
    api_key: Union[str, List[str], object] = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    enable_ai: bool = False,
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict:
    t0 = time.perf_counter()

    def _log(msg: str) -> None:
        if log_fn:
            log_fn(msg)

    def _prog(pct: float, stage: str) -> None:
        if progress_fn:
            progress_fn(pct, stage)

    scheme_norm = "scheme2" if str(scheme or "").strip().lower() in ("scheme2", "2", "方案二") else "scheme1"
    scheme_tag = "方案二" if scheme_norm == "scheme2" else "方案一"
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    raw_dt = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")
    eff_date = docx_xml_utils.sanitize_filename_part(raw_dt, fallback=datetime.now().strftime("%Y%m%d"), max_len=16) if docx_xml_utils else re.sub(r"[^\w\-]", "", raw_dt)[:16]

    _prog(4.0, "正在扫描并配对【改前】与【改后】文档...")
    pair_res = pair_typeset_folders(before_dir, after_dir)
    doc_pairs: List[Dict] = pair_res["pairs"]
    if not doc_pairs:
        raise ValueError("未能在【改前】与【改后】文件夹中找到可配对的 .docx 文档，请检查文件夹路径。")

    if pair_res["unmatched_before"]:
        _log(f"⚠️ 改前文件夹未配对文档：{', '.join(pair_res['unmatched_before'])}")
    if pair_res["unmatched_after"]:
        _log(f"⚠️ 改后文件夹未配对文档：{', '.join(pair_res['unmatched_after'])}")
    if pair_res["suspected_reversed"]:
        _log("⚠️ 提示：检测到【改后】文件夹文件名带有“旧”前缀，请注意核对【改前/改后】是否放反。")

    pool = None
    if enable_ai and api_key and ApiKeyPool is not None:
        try:
            pool = api_key if isinstance(api_key, ApiKeyPool) else get_shared_key_pool(api_key, rotation_mode=rotation_mode)
        except Exception:
            pool = None

    ai_hmap: Dict[str, str] = {}
    if pool is not None:
        ai_hmap = classify_unknown_headings_with_ai(
            [p["after_path"] for p in doc_pairs],
            pool=pool,
            model=model,
            api_mode=api_mode,
            rotation_mode=rotation_mode,
        )

    docs_b_units: List[List[Dict]] = []
    docs_a_units: List[List[Dict]] = []
    all_items: List[Dict] = []
    per_doc_char_ops: List[Dict[int, Tuple[int, List[Tuple[str, int, int, int, int]]]]] = []
    per_doc_deleted: List[Set[int]] = []
    per_doc_inserted: List[List[Tuple[int, int]]] = []
    unchanged_docs: List[str] = []
    changed_doc_count = 0

    total_docs = len(doc_pairs)
    for d_idx, pair in enumerate(doc_pairs):
        pct = 10.0 + (d_idx / max(1, total_docs)) * 45.0
        _prog(pct, f"[{d_idx + 1}/{total_docs}] 正在对比提取改点：{pair['doc_title']}...")
        _log(f"\n📄 [{d_idx + 1}/{total_docs}] 对比文档【{pair['doc_title']}】：{pair['before_path'].name}  ->  {pair['after_path'].name}")

        b_units = extract_doc_units(pair["before_path"], mode="before", collect_rpr=True, ai_heading_map=ai_hmap)
        a_units = extract_doc_units(pair["after_path"], mode="after", collect_rpr=True, ai_heading_map=ai_hmap)
        docs_b_units.append(b_units)
        docs_a_units.append(a_units)

        aligned = align_doc_units(b_units, a_units)
        doc_ops_map: Dict[int, Tuple[int, List[Tuple[str, int, int, int, int]]]] = {}
        del_set: Set[int] = set()
        ins_list: List[Tuple[int, int]] = []
        last_seen_b = -1
        doc_item_cnt = 0

        for op_kind, bi, aj in aligned:
            if bi is not None:
                last_seen_b = bi
            if op_kind == "equal":
                continue
            if op_kind == "delete" and bi is not None:
                bt = b_units[bi]["text"].strip()
                if not bt:
                    continue
                del_set.add(bi)
                fset = {"wuhao" if is_wuhao_sz(s) else "normal" for k, s in enumerate(b_units[bi]["szs"]) if not b_units[bi]["text"][k].isspace()}
                base_rem, _ = resolve_item_base_remark(fset, b_units[bi], None, op_kind="delete")
                all_items.append({
                    "doc_idx": d_idx,
                    "b_unit_idx": bi,
                    "a_unit_idx": None,
                    "bs": 0,
                    "be": len(b_units[bi]["text"]),
                    "as": 0,
                    "ae": 0,
                    "before": b_units[bi]["text"],
                    "after": "",
                    "font_set": fset,
                    "base_remark": base_rem,
                    "is_wuhao_only": False,
                    "op_kind": "delete",
                    "_p_units": None,
                    "_grp": None,
                    "_b_unit": b_units[bi],
                    "_a_unit": None,
                    "_full_b": b_units[bi]["text"],
                    "_full_a": "",
                })
                doc_item_cnt += 1
            elif op_kind == "insert" and aj is not None:
                at = a_units[aj]["text"].strip()
                if not at:
                    continue
                ins_list.append((last_seen_b, aj))
                fset = {"wuhao" if is_wuhao_sz(s) else "normal" for k, s in enumerate(a_units[aj]["szs"]) if not a_units[aj]["text"][k].isspace()}
                base_rem, _ = resolve_item_base_remark(fset, None, a_units[aj], op_kind="insert")
                all_items.append({
                    "doc_idx": d_idx,
                    "b_unit_idx": None,
                    "a_unit_idx": aj,
                    "bs": 0,
                    "be": 0,
                    "as": 0,
                    "ae": len(a_units[aj]["text"]),
                    "before": "",
                    "after": a_units[aj]["text"],
                    "font_set": fset,
                    "base_remark": base_rem,
                    "is_wuhao_only": False,
                    "op_kind": "insert",
                    "_p_units": None,
                    "_grp": None,
                    "_b_unit": None,
                    "_a_unit": a_units[aj],
                    "_full_b": "",
                    "_full_a": a_units[aj]["text"],
                })
                doc_item_cnt += 1
            elif op_kind == "replace" and bi is not None and aj is not None:
                bu = b_units[bi]
                au = a_units[aj]
                if bu["text"] == au["text"]:
                    continue
                is_fn = bool(bu["is_footnote"] or au["is_footnote"])
                char_ops, p_units, cands = compute_paragraph_units_and_candidates(
                    bu["text"],
                    bu["szs"],
                    au["text"],
                    au["szs"],
                    is_footnote=is_fn,
                    b_fmts=bu.get("fmts"),
                    a_fmts=au.get("fmts"),
                )
                if not cands:
                    continue
                doc_ops_map[bi] = (aj, char_ops)
                for bs, be, as_, ae, fset, grp in cands:
                    base_rem, is_wh = resolve_item_base_remark(fset, bu, au, op_kind="replace")
                    all_items.append({
                        "doc_idx": d_idx,
                        "b_unit_idx": bi,
                        "a_unit_idx": aj,
                        "bs": bs,
                        "be": be,
                        "as": as_,
                        "ae": ae,
                        "before": bu["text"][bs:be],
                        "after": au["text"][as_:ae],
                        "font_set": fset,
                        "base_remark": base_rem,
                        "is_wuhao_only": is_wh,
                        "op_kind": "replace",
                        "_p_units": p_units,
                        "_grp": grp,
                        "_b_unit": bu,
                        "_a_unit": au,
                        "_full_b": bu["text"],
                        "_full_a": au["text"],
                    })
                    doc_item_cnt += 1

        per_doc_char_ops.append(doc_ops_map)
        per_doc_deleted.append(del_set)
        per_doc_inserted.append(ins_list)

        if doc_item_cnt == 0:
            unchanged_docs.append(pair["doc_title"])
            _log(f"  ℹ️ 本篇无改点（登记表将保留标题行并标「无改点」）：{pair['doc_title']}")
        else:
            changed_doc_count += 1
            _log(f"  ✅ 提取改点片段：{doc_item_cnt} 处")

    _prog(62.0, "正在校验单文档上下文唯一性并构建分项富文本登记表...")
    disambiguate_extracted_items(all_items, docs_b_units, scheme=scheme_norm)

    if scheme_norm == "scheme1":
        table_rows = build_scheme1_rows(all_items, doc_pairs)
    else:
        table_rows = build_scheme2_rows(all_items, docs_b_units, doc_pairs=doc_pairs)

    reg_item_rows = [r for r in table_rows if r["row_type"] == "item"]
    wuhao_rows_cnt = sum(1 for r in reg_item_rows if r.get("is_wuhao_only"))

    _prog(72.0, "正在执行分文档闭环替换自检（验证按表替换各篇改前是否 100% 还原改后）...")
    sc_passed, sc_details = verify_registration_by_replacement(
        table_rows=table_rows,
        docs_b_units=docs_b_units,
        docs_a_units=docs_a_units,
        doc_pairs=doc_pairs,
        scheme=scheme_norm,
    )
    if sc_passed:
        _log(f"\n🔍 闭环自检通过：按各文档独立替换共 {len(reg_item_rows)} 条改点至【改前】后，与【改后】全套 {total_docs} 篇文档 100% 完全一致！")
    else:
        _log("\n⚠️ 闭环自检提醒：部分段落替换后仍存在细微差异，请查看汇总表自检明细。")

    # Render yellow-highlighted comparison `.docx` files (`对比稿/`)
    _prog(82.0, "正在生成黄底修订对比稿 (.docx)...")
    comp_dir = out_d / "对比稿"
    comp_dir.mkdir(parents=True, exist_ok=True)
    comparison_files: List[str] = []

    for d_idx, pair in enumerate(doc_pairs):
        d_items = [it for it in all_items if it["doc_idx"] == d_idx]
        if not d_items:
            continue
        spans_by_b: Dict[int, List[Tuple[int, int, int, int]]] = {}
        for it in d_items:
            if it["b_unit_idx"] is not None and it["op_kind"] == "replace":
                spans_by_b.setdefault(it["b_unit_idx"], []).append((it["bs"], it["be"], it["as"], it["ae"]))

        para_diff_full: Dict[int, Tuple[int, List[Tuple[str, int, int, int, int]], List[Tuple[int, int, int, int]]]] = {}
        for bi, (aj, cops) in per_doc_char_ops[d_idx].items():
            para_diff_full[bi] = (aj, cops, spans_by_b.get(bi, []))

        sec_safe = docx_xml_utils.sanitize_filename_part(pair["section_label"], fallback=str(d_idx + 1), max_len=24) if docx_xml_utils else pair["section_label"]
        comp_path = comp_dir / f"{sec_safe}_对比稿_{eff_date}.docx"
        saved_comp = render_typeset_comparison_docx(
            before_path=pair["before_path"],
            out_path=comp_path,
            b_units=docs_b_units[d_idx],
            a_units=docs_a_units[d_idx],
            para_diff_map=para_diff_full,
            deleted_b_idxs=per_doc_deleted[d_idx],
            inserted_a_list=per_doc_inserted[d_idx],
        )
        comparison_files.append(str(saved_comp))
        _log(f"  🟨 已生成黄底对比稿：{saved_comp.name}")

    _prog(92.0, "正在导出富文本改点登记表 (.xlsx + 备用 .docx)...")
    summary_info = {
        "paired_count": total_docs,
        "changed_doc_count": changed_doc_count,
        "unchanged_docs": unchanged_docs,
        "registered_rows_count": len(reg_item_rows),
        "wuhao_rows_count": wuhao_rows_cnt,
        "self_check_passed": sc_passed,
        "self_check_details": sc_details,
    }
    base_tbl_stem = f"排版组登记改点_{scheme_tag}_{eff_date}"
    saved_xlsx = write_typeset_registration_xlsx(
        xlsx_path=out_d / f"{base_tbl_stem}.xlsx",
        table_rows=table_rows,
        scheme=scheme_norm,
        summary_info=summary_info,
    )
    saved_docx_tbl = write_typeset_registration_docx(
        docx_path=out_d / f"{base_tbl_stem}.docx",
        table_rows=table_rows,
        scheme=scheme_norm,
        summary_info=summary_info,
    )
    _log(f"📊 已导出富文本登记表 (.xlsx)：{saved_xlsx.name}（保留原稿字体/字号/颜色/加粗）")
    _log(f"📄 已导出备用 Word 版登记表 (.docx)：{saved_docx_tbl.name}（共登记 {len(reg_item_rows)} 条，耗时 {time.perf_counter() - t0:.2f}s）")

    saved_files = [str(saved_xlsx), str(saved_docx_tbl)] + comparison_files
    _prog(100.0, f"登记与自检完成：共 {len(reg_item_rows)} 条改点，闭环自检{' 100% 通过' if sc_passed else '需核查'}！")
    return {
        "saved_files": saved_files,
        "xlsx_path": str(saved_xlsx),
        "docx_table_path": str(saved_docx_tbl),
        "comparison_files": comparison_files,
        "paired_count": total_docs,
        "changed_doc_count": changed_doc_count,
        "unchanged_docs": unchanged_docs,
        "registered_rows_count": len(reg_item_rows),
        "wuhao_rows_count": wuhao_rows_cnt,
        "self_check_passed": sc_passed,
        "self_check_details": sc_details,
        "suspected_reversed": pair_res["suspected_reversed"],
    }
