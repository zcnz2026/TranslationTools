"""
书籍改点更新核心引擎（单语书 / 五大项同步最新三语总库更新）
  - 100% Python 3 标准库运行时实现（零第三方依赖，兼容 PEP 649 注解与 PyInstaller 单文件构建）
  - Mode A (`baseline_three_way`)：基于《神话段落检查底表 (.csv/.xlsx)》精准三路合并
    （未改动段 100% 跳过零误伤；截取范围外改点自动跳过；局部三路合并保留删连词大写/改主语/标点微调/本处上标页下注编号）
  - Mode B (`direct_corpus`)：无底表直连最新三语总库倒排检索合并 + 自动生成最新快照检查底表
  - 导出《更新后单语稿/》《更新黄底审阅稿/》《改前改后句子对照表_.xlsx》《涉及改点段落汇总表_.xlsx》《神话段落检查底表_最新快照_.csv/.xlsx》并执行 100% 闭环重读自检
"""

from collections import Counter, defaultdict
from concurrent.futures import ThreadPoolExecutor
import copy
import csv
from dataclasses import dataclass, field
from datetime import datetime
import difflib
import hashlib
import io
import os
from pathlib import Path
import re
import sys
import time
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Set, Tuple, Union
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts() -> None:
    candidates: List[Path] = []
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

try:
    import docx_xml_utils
except ImportError:
    docx_xml_utils = None  # type: ignore[assignment]

try:
    from ai_client import ApiKeyPool, call_gemini_json
except ImportError:
    ApiKeyPool = None  # type: ignore[assignment]
    call_gemini_json = None  # type: ignore[assignment]

try:
    from lang_registry import DEFAULT_LANGUAGES, detect_lang_code_from_hint, load_languages
except ImportError:
    DEFAULT_LANGUAGES = []  # type: ignore[assignment]
    detect_lang_code_from_hint = None  # type: ignore[assignment]
    load_languages = None  # type: ignore[assignment]

W_URI = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_URI = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_URI = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_URI}}}"
XML_SPACE = f"{{{XML_URI}}}space"

MAX_ZIP_MEMBER_BYTES = 160 * 1024 * 1024  # 160 MiB safety cap per XML member
MAX_ZIP_TOTAL_BYTES = 600 * 1024 * 1024

# Strict ECMA-376 CT_RPr child tag order
RPR_ORDER: Tuple[str, ...] = (
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof",
    "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern",
    "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
    "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
    "specVanish", "oMath", "rPrChange",
)
RPR_RANK: Dict[str, int] = {name: idx for idx, name in enumerate(RPR_ORDER)}

_XML_DTD_RE = re.compile(rb"<!\s*(?:DOCTYPE|ENTITY)\b", re.IGNORECASE)
_CELL_REF_COL_RE = re.compile(r"^([A-Za-z]+)")
_CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
_INLINE_FN_TEXT_RE = re.compile(r"\[\d{1,3}\]|\[[A-Za-z\u00C0-\u024F\u0370-\u03FF\u0400-\u04FF]{1,2}\]")
_SUPERSCRIPT_MARKER_RE = re.compile(
    r"^\s*(?:\[\d{1,3}\]|\[[A-Za-z\u00C0-\u024F\u0370-\u03FF\u0400-\u04FF]{1,3}\]|\(\d{1,3}\)|\d{1,3}|[*†‡§])\s*$"
)
_INLINE_ELLIPSIS_SPLIT_RE = re.compile(r"(\s*\[\s*(?:…|\.{3,})\s*\]\s*)")
_STANDALONE_ELLIPSIS_SET = frozenset({
    "[…]", "[...]", "…", "...", "……", "（……）", "(…)", "(...)", "[……]",
})
_FOOTNOTE_NOTE_PREFIX_RE = re.compile(
    r"^(?:Забележка|Note|Notes|Примечание|Примечания|Megjegyzés|Nota|Anmerkung|Remarque|Uwaga|Notă|注|註)\s*[:：]",
    re.IGNORECASE,
)

# Tokenization: word (with internal apostrophe/hyphen) | CJK single char | single punct/symbol, plus trailing spaces
_TOKEN_SCAN_RE = re.compile(
    r"([\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|[^\W\d_]+(?:[-'’][^\W\d_]+)*|\d+(?:[.,]\d+)*|[^\w\s])([ \t]*)",
    re.UNICODE,
)

_SENT_END_PUNCT_CHARS = frozenset(".!?。！？…")
_CLOSING_QUOTE_BRACKET_CHARS = frozenset('”"»’\')]）】』」›“')
_ABBREV_LOW_SET = frozenset({
    "т", "ч", "гл", "стр", "в", "г", "гр", "ул", "св", "проф", "д-р", "т.е", "т.нар",
    "mr", "mrs", "ms", "dr", "st", "vol", "no", "ch", "fig", "vs", "etc", "inc", "ltd", "jr", "sr", "p", "pp",
})

# Multilingual fixed section headings in single-language books ("末世全能神的话语", "圣经中的话", "相关诗歌", etc.)
_MULTILINGUAL_BANNERS_EXACT = frozenset({
    # Chinese
    "圣经中的话", "圣经中神的话", "末世全能神的话语",
    "相关电影", "相关电影片段", "相关视频", "相关经历见证", "相关讲章", "相关诗歌",
    # Bulgarian
    "слова от библията", "божии слова от библията", "слова на всемогъщия бог от последните дни",
    "свързани филми", "свързани откъси от филми", "свързани видеоклипове", "свързани видеа",
    "свързани свидетелства за преживяване", "свързани проповеди", "свързани химни",
    # English
    "words from the bible", "god's words from the bible", "god’s words from the bible",
    "words of almighty god of the last days",
    "related movies", "related movie extracts", "related movie clips", "related videos",
    "related experiential testimonies", "related sermons", "related hymns",
    # Russian / Ukrainian
    "слова из библии", "слова бога из библии", "слова всемогущего бога последних дней",
    "связанные фильмы", "связанные отрывки из фильмов", "связанные видео",
    "связанные свидетельства опыта", "связанные проповеди", "связанные гимны",
    "слова з біблії", "слова бога з біблії", "слова всемогутнього бога останніх днів",
    # Hungarian / Polish / Romanian / Czech / Slovak
    "szavak a bibliából", "isten szavai a bibliából", "az utolsó napok mindenható istenének szavai",
    "kapcsolódó filmek", "kapcsolódó filmrészletek", "kapcsolódó videók",
    "kapcsolódó tapasztalati tanúságtételek", "kapcsolódó prédikációk", "kapcsolódó énekek",
    "słowa z biblii", "słowa boga z biblii", "słowa boga wszechmogącego dni ostatecznych",
    "cuvinte din biblie", "cuvintele lui dumnezeu din biblie", "cuvintele lui dumnezeu atotputernic din zilele de pe urmă",
    # Spanish / Portuguese / French / German / Italian / Dutch
    "palabras de la biblia", "palabras de dios en la biblia", "palabras de dios todopoderoso de los últimos días",
    "películas relacionadas", "extractos de películas relacionados", "fragmentos de películas relacionados",
    "videos relacionados", "vídeos relacionados", "testimonios experienciales relacionados",
    "sermones relacionados", "himnos relacionados",
    "palavras da bíblia", "palavras de deus da bíblia", "palavras de deus todo-poderoso dos últimos dias",
    "filmes relacionados", "trechos de filmes relacionados", "testemunhos experienciais relacionados",
    "sermões relacionados", "hinos relacionados",
    "paroles de la bible", "paroles de dieu dans la bible", "paroles de dieu tout-puissant des derniers jours",
    "films associés", "extraits de films associés", "vidéos associées",
    "témoignages d'expérience associés", "témoignages d’expérience associés", "sermons associés", "hymnes associés", "cantiques associés",
    "worte aus der bibel", "gottes worte aus der bibel", "worte des allmächtigen gottes der letzten tage",
    "zugehörige filme", "zugehörige filmausschnitte", "zugehörige videos",
    "zugehörige erfahrungszeugnisse", "zugehörige predigten", "zugehörige hymnen",
    "parole della bibbia", "parole di dio nella bibbia", "parole di dio onnipotente degli ultimi giorni",
    # Korean / Japanese / Vietnamese / Indonesian / Tagalog
    "성경 말씀", "성경 속 하나님의 말씀", "말세 전능하신 하나님의 말씀",
    "관련 영화", "관련 영화 클립", "관련 동영상", "관련 간증", "관련 설교", "관련 찬송",
    "聖書の中の言葉", "聖書の中の神の言葉", "終わりの日の全能神の言葉",
    "関連映画", "関連映画抜粋", "関連動画", "関連体験証し", "関連説教", "関連賛美歌",
})

_PRONOUN_LOW_SET = frozenset({
    # Bulgarian / Slavic
    "той", "тя", "то", "те", "него", "нея", "тях", "му", "й", "ѝ", "им", "го", "я", "ги",
    "негов", "неговата", "неговото", "неговите", "нейния", "нейната", "техния", "тяхната", "си", "себе",
    "он", "она", "оно", "они", "его", "ее", "её", "их", "ему", "ей", "им",
    # English / Romance / Germanic
    "he", "she", "it", "they", "him", "her", "them", "his", "its", "their",
    "il", "elle", "ils", "elles", "lui", "leur", "el", "él", "ella", "ellos", "ellas", "ele", "ela", "eles", "elas",
    "er", "sie", "es", "ihm", "ihr",
})


# ---------------------------------------------------------------------------
# Dataclasses & Internal Models
# ---------------------------------------------------------------------------

@dataclass
class FootnoteAtom:
    """Preserves a book quote's local superscript footnote run (e.g. `[1]`, `[2]`, `[а]`) and exact XML."""
    offset: int  # character offset in footnote-stripped clean segment text
    marker_text: str
    run_el: ET.Element


@dataclass
class RichSegment:
    """One contiguous quote segment inside a `<w:p>` (split by inline `[…]` if present)."""
    seg_idx_in_para: int
    clean_text: str
    char_rprs: List[Optional[ET.Element]]
    footnotes: List[FootnoteAtom] = field(default_factory=list)


@dataclass
class BookParagraphQuote:
    """A God's-words `<w:p>` in a single-language book `.docx`."""
    book_idx: int
    book_name: str
    para_idx: int
    citation_text: str
    p_el: ET.Element
    base_rpr: Optional[ET.Element]
    segments: List[RichSegment]
    separators: List[Tuple[str, Optional[ET.Element]]]  # literal ` […] ` separators between segments


@dataclass
class MergeToken:
    """Word or punctuation token with trailing horizontal whitespace, case-folded form, and footnotes."""
    core: str
    ws: str
    low: str
    char_start: int
    char_end: int
    rpr: Optional[ET.Element] = None
    book_footnotes: List[FootnoteAtom] = field(default_factory=list)
    corpus_footnotes: List[str] = field(default_factory=list)


@dataclass
class CorpusRow:
    row_id: int
    zh: str
    en: str
    tgt: str
    src_file: str
    zh_norm: str
    en_norm: str
    tgt_norm: str
    words_low: List[str] = field(default_factory=list)
    word_set: Set[str] = field(default_factory=set)


@dataclass
class BaselineEntry:
    row_idx: int  # 0-based data row index (Row 1 in sheet = 0)
    sheet_row_num: int  # 1-based Excel/CSV row number (header = 1, first data row = 2)
    old_zh: str
    old_en: str
    old_tgt: str
    old_zh_norm: str
    old_en_norm: str
    old_tgt_norm: str
    latest_zh: str = ""
    latest_en: str = ""
    latest_tgt: str = ""
    latest_tgt_norm: str = ""
    src_file: str = ""
    matched_corpus: bool = False
    changed: bool = False
    words_low: List[str] = field(default_factory=list)
    word_set: Set[str] = field(default_factory=set)


@dataclass
class RenderedSegmentPlan:
    """Result of evaluating/merging one `RichSegment`."""
    updated: bool
    merged_clean_text: str
    # Ordered stream of `("text", str_val, rpr_or_None, is_highlight)` or `("fn", FootnoteAtom)`
    pieces: List[Tuple[Any, ...]] = field(default_factory=list)
    preserved_edits_count: int = 0
    manual_review_item: Optional[Dict[str, Any]] = None
    matched_ref_id: int = -1  # baseline row_idx (Mode A) or corpus row_id (Mode B)
    in_excerpt_changed: bool = False
    outside_excerpt_skipped: bool = False


# ---------------------------------------------------------------------------
# Safe ZIP & XML Utilities
# ---------------------------------------------------------------------------

def _local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def _validate_zip_safe(zf: zipfile.ZipFile) -> None:
    if docx_xml_utils is not None and hasattr(docx_xml_utils, "_validate_docx_zip"):
        docx_xml_utils._validate_docx_zip(zf)
        return
    total_uncompressed = 0
    for info in zf.infolist():
        norm_name = info.filename.replace("\\", "/")
        if norm_name.startswith("/") or ".." in norm_name.split("/"):
            raise ValueError(f"不安全的压缩包路径：{info.filename}")
        if info.file_size > MAX_ZIP_MEMBER_BYTES:
            raise ValueError(f"压缩包内单文件体积超限：{info.filename}")
        total_uncompressed += info.file_size
        if total_uncompressed > MAX_ZIP_TOTAL_BYTES:
            raise ValueError("压缩包解压总体积超过安全上限。")


def _read_zip_member_safe(zf: zipfile.ZipFile, member: str) -> bytes:
    info = zf.getinfo(member)
    if info.file_size > MAX_ZIP_MEMBER_BYTES:
        raise ValueError(f"XML 成员体积超过安全上限：{member}")
    with zf.open(info, "r") as fp:
        data = fp.read(MAX_ZIP_MEMBER_BYTES + 1)
    if len(data) > MAX_ZIP_MEMBER_BYTES:
        raise ValueError(f"XML 成员读取字节超过安全上限：{member}")
    return data


def _parse_xml_bytes_safe(xml_bytes: bytes) -> ET.Element:
    if _XML_DTD_RE.search(xml_bytes[:65536]) or _XML_DTD_RE.search(xml_bytes):
        raise ValueError("拒绝解析包含 DTD / ENTITY 声明的 XML 文件。")
    return ET.fromstring(xml_bytes)


def _norm_compare_text(text: str) -> str:
    """Normalize `\xa0` -> `' '`, strip inline footnote markers `[1]`/`[а]` (keeping `[…]`), collapse whitespace."""
    if not text:
        return ""
    s = text.replace("\u00a0", " ").replace("\u3000", " ")
    s = _INLINE_FN_TEXT_RE.sub("", s)
    return re.sub(r"\s+", " ", s).strip()


def _norm_ws_only(text: str) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", text.replace("\u00a0", " ")).strip()


def _is_section_banner_text(text: str) -> bool:
    s = re.sub(r"\s+", " ", (text or "").replace("\u00a0", " ").strip())
    if not s or len(s) > 110:
        return False
    low = s.lower().rstrip(":：.")
    if low in _MULTILINGUAL_BANNERS_EXACT:
        return True
    if any(k in low for k in (
        "末世全能神的话", "圣经中神的话", "圣经中的话", "相关诗歌", "相关电影", "相关视频", "相关经历见证", "相关讲章",
        "слова на всемогъщия бог", "божии слова от библията", "слова от библията",
        "свързани химни", "свързани филми", "свързани откъси от филми", "свързани свидетелства", "свързани проповеди",
        "words of almighty god of the last days",
    )):
        return True
    return False


# ---------------------------------------------------------------------------
# Pure-Stdlib CSV & XLSX Reader + Baseline Group Inspector
# ---------------------------------------------------------------------------

def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _read_table_rows_any(table_path: Union[str, Path]) -> List[List[str]]:
    p = Path(table_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到表格文件：{p}")
    suf = p.suffix.lower()
    if suf == ".csv":
        raw = p.read_bytes()
        text = ""
        for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if not text and raw:
            text = raw.decode("utf-8", errors="ignore")
        return [[str(c or "") for c in row] for row in csv.reader(io.StringIO(text))]

    if suf != ".xlsx":
        raise ValueError(f"不支持的底表文件格式（仅支持 .csv / .xlsx）：{p.name}")

    with zipfile.ZipFile(p, "r") as zf:
        _validate_zip_safe(zf)
        names_set = set(zf.namelist())
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names_set:
            ss_root = _parse_xml_bytes_safe(_read_zip_member_safe(zf, "xl/sharedStrings.xml"))
            for si in ss_root:
                if _local_name(si.tag) != "si":
                    continue
                shared_strings.append("".join(el.text or "" for el in si.iter() if _local_name(el.tag) == "t"))

        wb_root = _parse_xml_bytes_safe(_read_zip_member_safe(zf, "xl/workbook.xml"))
        rels_map: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names_set:
            rels_root = _parse_xml_bytes_safe(_read_zip_member_safe(zf, "xl/_rels/workbook.xml.rels"))
            for rel in rels_root:
                if _local_name(rel.tag) == "Relationship":
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "")
                    if rid and tgt:
                        rels_map[rid] = tgt.lstrip("/")

        sheets_info: List[Tuple[str, str]] = []
        for idx_s, sh in enumerate(wb_root.iter()):
            if _local_name(sh.tag) != "sheet":
                continue
            nm = sh.attrib.get("name", f"Sheet{idx_s + 1}")
            rid = ""
            for k, v in sh.attrib.items():
                if k.endswith("}id") or k == "r:id":
                    rid = v
                    break
            target = rels_map.get(rid, f"worksheets/sheet{idx_s + 1}.xml")
            if not target.startswith("xl/"):
                target = "xl/" + target.lstrip("/")
            sheets_info.append((nm, target))

        if not sheets_info:
            return []
        chosen_target = sheets_info[0][1]
        for nm, tgt in sheets_info:
            if any(h in nm for h in ("神话", "段落", "底表", "检查")):
                chosen_target = tgt
                break
        if chosen_target not in names_set:
            raise FileNotFoundError(f"Excel 工作表缺失：{chosen_target}")
        sh_root = _parse_xml_bytes_safe(_read_zip_member_safe(zf, chosen_target))

    rows_out: List[List[str]] = []
    for row_el in sh_root.iter():
        if _local_name(row_el.tag) != "row":
            continue
        row_dict: Dict[int, str] = {}
        max_col = -1
        auto_col = 0
        for c_el in row_el:
            if _local_name(c_el.tag) != "c":
                continue
            ref = c_el.attrib.get("r", "")
            m_col = _CELL_REF_COL_RE.match(ref)
            col_idx = _col_letters_to_index(m_col.group(1)) if m_col else auto_col
            auto_col = col_idx + 1
            ctype = c_el.attrib.get("t", "")
            val_str = ""
            if ctype == "inlineStr":
                val_str = "".join(el.text or "" for el in c_el.iter() if _local_name(el.tag) == "t")
            else:
                v_el = next((ch for ch in c_el if _local_name(ch.tag) == "v"), None)
                raw_v = (v_el.text or "") if v_el is not None else ""
                if ctype == "s":
                    try:
                        s_i = int(raw_v)
                        val_str = shared_strings[s_i] if 0 <= s_i < len(shared_strings) else ""
                    except ValueError:
                        val_str = ""
                elif ctype == "b":
                    val_str = "TRUE" if raw_v == "1" else "FALSE"
                else:
                    val_str = raw_v
            row_dict[col_idx] = val_str
            if col_idx > max_col:
                max_col = col_idx
        if max_col >= 0:
            rows_out.append([row_dict.get(i, "") for i in range(max_col + 1)])
        else:
            rows_out.append([])
    return rows_out


_BAD_GROUP_HEADER_SET = frozenset({
    "#ref!", "#n/a", "#value!", "#name?", "#err", "no", "yes", "match", "true", "false",
})


def _detect_groups_from_rows(rows: Sequence[Sequence[str]]) -> List[Dict[str, Any]]:
    if not rows:
        return []
    row0 = [str(c or "").strip() for c in rows[0]]
    sample_rows = rows[1:min(len(rows), 20)]
    ncols = max([len(row0)] + [len(r) for r in sample_rows]) if sample_rows else len(row0)
    if len(row0) < ncols:
        row0.extend([""] * (ncols - len(row0)))

    def _looks_like_trilingual_triple(c: int) -> bool:
        if not sample_rows:
            return True
        cjk_hits = 0
        tgt_hits = 0
        non_empty = 0
        for r in sample_rows:
            z = str(r[c] if c < len(r) else "").strip()
            e = str(r[c + 1] if c + 1 < len(r) else "").strip()
            t = str(r[c + 2] if c + 2 < len(r) else "").strip()
            if not (z or e or t):
                continue
            if z.lower().startswith("#ref"):
                continue
            non_empty += 1
            if _CJK_RE.search(z):
                cjk_hits += 1
            if t and not t.lower().startswith("#ref"):
                tgt_hits += 1
        if non_empty == 0:
            return False
        return cjk_hits >= max(1, non_empty // 3) and tgt_hits >= max(1, non_empty // 3)

    groups: List[Dict[str, Any]] = []
    c = 0
    while c + 2 < ncols:
        h0, h1, h2 = row0[c], row0[c + 1], row0[c + 2]
        h0_l, h1_l, h2_l = h0.lower(), h1.lower(), h2.lower()

        # Pattern 1: Repeated group label ['1123', '1123', '1123']
        if h0 and h0 == h1 == h2 and h0_l not in _BAD_GROUP_HEADER_SET and not h0_l.startswith("#"):
            if _looks_like_trilingual_triple(c):
                groups.append({"label": h0, "zh_col": c, "en_col": c + 1, "tgt_col": c + 2})
                c += 3
                continue

        # Pattern 2: Explicit 中文 / 英文 / 外文(目标语) headers (e.g. '1123_中文', '中文原文(1202)', '中文')
        is_zh_hdr = any(k in h0_l for k in ("中文", "原文", "chinese", "_zh", "zh_")) or h0_l in ("zh", "cn")
        is_en_hdr = any(k in h1_l for k in ("英文", "英语", "english", "_en", "en_")) or h1_l == "en"
        is_tg_hdr = any(k in h2_l for k in (
            "外文", "目标", "译文", "target", "保语", "保加", "西语", "法语", "俄语", "韩语", "日语", "德语", "葡语", "意语",
        )) or (is_zh_hdr and is_en_hdr and bool(h2) and h2_l not in _BAD_GROUP_HEADER_SET)
        if is_zh_hdr and is_en_hdr and is_tg_hdr and _looks_like_trilingual_triple(c):
            m_dt = re.search(r"(\d{4,8})", h0) or re.search(r"(\d{4,8})", h2)
            lbl = m_dt.group(1) if m_dt else (h2 if h2 not in ("外文", "目标语", "目标语言", "译文") else f"组{len(groups) + 1}")
            groups.append({"label": lbl, "zh_col": c, "en_col": c + 1, "tgt_col": c + 2})
            c += 3
            continue

        # Pattern 3: Merged first-cell label ['1123', '', ''] with valid trilingual data underneath
        if h0 and not h1 and not h2 and h0_l not in _BAD_GROUP_HEADER_SET and not h0_l.startswith("#"):
            if _looks_like_trilingual_triple(c):
                groups.append({"label": h0, "zh_col": c, "en_col": c + 1, "tgt_col": c + 2})
                c += 3
                continue

        c += 1

    # Fallback: headerless 3-column table where Row 0 itself is trilingual data
    if not groups and ncols >= 3 and _looks_like_trilingual_triple(0):
        r0_z = row0[0]
        if _CJK_RE.search(r0_z) and len(r0_z) >= 8:
            groups.append({"label": "默认列(1-3)", "zh_col": 0, "en_col": 1, "tgt_col": 2})

    return groups


def inspect_baseline_table_groups(table_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Inspect Row 0 of a `.csv` or `.xlsx` baseline paragraph check table and return all 3-column
    trilingual groups: `[{"label": str, "zh_col": int, "en_col": int, "tgt_col": int}, ...]`.
    """
    rows = _read_table_rows_any(table_path)
    return _detect_groups_from_rows(rows)


# ---------------------------------------------------------------------------
# Smart Input Auto-Detection (`smart_detect_book_update_inputs`)
# ---------------------------------------------------------------------------

def _classify_docx_kind(docx_path: Path) -> str:
    """
    Classify a `.docx` file quickly:
      - `'corpus'`: contains `<w:tbl>` with >=3 columns and CJK text in column 0
      - `'book'`: single-language document without 3-column trilingual tables
      - `'unknown'`: unreadable/corrupt
    """
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            if "word/document.xml" not in zf.namelist():
                return "unknown"
            raw = _read_zip_member_safe(zf, "word/document.xml")
        if b"<w:tbl" not in raw:
            return "book"
        root = _parse_xml_bytes_safe(raw)
        for tbl in root.findall(f".//{W}tbl")[:4]:
            for tr in tbl.findall(f"{W}tr")[:8]:
                tcs = tr.findall(f"{W}tc")
                if len(tcs) >= 3:
                    c0_txt = "".join(t.text or "" for t in tcs[0].findall(f".//{W}t")).strip()
                    c2_txt = "".join(t.text or "" for t in tcs[2].findall(f".//{W}t")).strip()
                    if _CJK_RE.search(c0_txt) and c2_txt:
                        return "corpus"
        return "book"
    except Exception:
        return "unknown"


_SKIP_DIR_KEYWORDS = ("更新后单语稿", "更新黄底审阅稿", "书籍更新输出", "输出结果", "对比稿", "__pycache__", ".git")
_SKIP_XLSX_PREFIXES = ("改前改后句子对照表", "涉及改点段落汇总表", "排版组登记改点")


def _infer_lang_from_texts_and_paths(hint_strings: Sequence[str], sample_docx: Optional[Path] = None) -> str:
    entries = list(DEFAULT_LANGUAGES)
    if callable(load_languages):
        try:
            loaded = load_languages()
            if loaded:
                entries = loaded
        except Exception:
            pass
    if callable(detect_lang_code_from_hint) and entries:
        for hs in hint_strings:
            if not hs:
                continue
            # Also normalize common short form "保加语" -> "保加利亚语"
            hs_expanded = hs.replace("保加语", "保加利亚语")
            code = detect_lang_code_from_hint(hs_expanded, entries)
            if code:
                return code

    # Script fallback from a sample single-language book paragraph if path had no language keyword
    if sample_docx is not None and sample_docx.is_file():
        try:
            with zipfile.ZipFile(sample_docx, "r") as zf:
                root = _parse_xml_bytes_safe(_read_zip_member_safe(zf, "word/document.xml"))
            sample_txt = " ".join(
                "".join(t.text or "" for t in p.findall(f".//{W}t"))
                for p in root.findall(f".//{W}p")[:40]
            )
            if "ъ" in sample_txt.lower() and ("на " in sample_txt.lower() or "бог" in sample_txt.lower()):
                return "BG"
            if re.search(r"[\uac00-\ud7af]", sample_txt):
                return "KO"
            if re.search(r"[\u3040-\u30ff]", sample_txt):
                return "JA"
            if re.search(r"[\u0e00-\u0e7f]", sample_txt):
                return "TH"
            if re.search(r"[\u0370-\u03ff]", sample_txt):
                return "GR"
        except Exception:
            pass
    return ""


def smart_detect_book_update_inputs(dropped_paths: Sequence[Union[str, Path]]) -> Dict[str, Any]:
    """
    Auto-detect `book_dir`, `book_files`, `corpus_dir`, `baseline_file`, and `lang_hint`
    from dropped umbrella folder(s) or individual folders/files.
    """
    result: Dict[str, Any] = {
        "book_dir": "",
        "book_files": [],
        "corpus_dir": "",
        "baseline_file": "",
        "lang_hint": "",
    }
    if not dropped_paths:
        return result

    resolved_inputs = [Path(p).resolve() for p in dropped_paths if p is not None and Path(p).exists()]
    if not resolved_inputs:
        return result

    cand_dirs: List[Path] = []
    cand_files: List[Path] = []

    # If a single umbrella folder (like `书籍更新`) is dropped, inspect both it and its immediate children
    if len(resolved_inputs) == 1 and resolved_inputs[0].is_dir():
        top = resolved_inputs[0]
        direct_docxs = sorted(x for x in top.glob("*.docx") if not x.name.startswith(("~$", ".")))
        sub_dirs = sorted(
            x for x in top.iterdir()
            if x.is_dir() and not x.name.startswith(".") and not any(k in x.name for k in _SKIP_DIR_KEYWORDS)
        )
        top_sheets = sorted(
            x for x in top.iterdir()
            if x.is_file() and x.suffix.lower() in (".csv", ".xlsx")
            and not x.name.startswith("~$")
            and not x.name.startswith(_SKIP_XLSX_PREFIXES)
        )
        if sub_dirs or top_sheets:
            cand_files.extend(top_sheets)
            if direct_docxs and not sub_dirs:
                cand_dirs.append(top)
            else:
                cand_dirs.extend(sub_dirs)
                if direct_docxs:
                    # Top folder itself might be corpus root (with both subdirs and scattered .docx, like `保加利亚\`)
                    sample_kind = _classify_docx_kind(direct_docxs[0])
                    if sample_kind == "corpus":
                        cand_dirs = [top]
        else:
            cand_dirs.append(top)
    else:
        for rp in resolved_inputs:
            if rp.is_dir():
                if not any(k in rp.name for k in _SKIP_DIR_KEYWORDS):
                    cand_dirs.append(rp)
            elif rp.is_file() and not rp.name.startswith("~$"):
                cand_files.append(rp)

    # 1. Detect baseline `.csv` / `.xlsx`
    baseline_candidates: List[Tuple[int, Path]] = []
    for cf in cand_files:
        if cf.suffix.lower() in (".csv", ".xlsx") and not cf.name.startswith(_SKIP_XLSX_PREFIXES):
            score = 0
            if any(k in cf.name for k in ("神话段落", "检查", "底表")):
                score += 10
            if "最新快照" in cf.name:
                score += 3
            try:
                grps = inspect_baseline_table_groups(cf)
                if grps:
                    score += 20
            except Exception:
                pass
            baseline_candidates.append((score, cf))
    if baseline_candidates:
        baseline_candidates.sort(key=lambda x: (x[0], x[1].stat().st_mtime), reverse=True)
        result["baseline_file"] = str(baseline_candidates[0][1])

    # 2. Classify candidate directories into `book_dir` vs `corpus_dir`
    for d in cand_dirs:
        direct_docxs = sorted(x for x in d.glob("*.docx") if not x.name.startswith(("~$", ".")))
        sample_list = direct_docxs[:3]
        if not sample_list:
            sub_docxs = [
                x for x in sorted(d.rglob("*.docx"))
                if not x.name.startswith(("~$", "."))
                and not any(k in str(x.relative_to(d)) for k in _SKIP_DIR_KEYWORDS)
            ]
            sample_list = sub_docxs[:4]
        if not sample_list:
            continue
        kinds = [_classify_docx_kind(sp) for sp in sample_list]
        if "corpus" in kinds:
            if not result["corpus_dir"]:
                result["corpus_dir"] = str(d)
        elif "book" in kinds:
            if not result["book_dir"]:
                result["book_dir"] = str(d)

    # 3. Classify individual `.docx` files if dropped
    dropped_book_files: List[str] = []
    for cf in cand_files:
        if cf.suffix.lower() == ".docx":
            kind = _classify_docx_kind(cf)
            if kind == "book":
                dropped_book_files.append(str(cf))
            elif kind == "corpus" and not result["corpus_dir"]:
                result["corpus_dir"] = str(cf.parent)
    if dropped_book_files and not result["book_dir"]:
        result["book_files"] = dropped_book_files

    # 4. Infer language hint
    hint_sources: List[str] = []
    if result["corpus_dir"]:
        hint_sources.append(Path(result["corpus_dir"]).name)
    if result["baseline_file"]:
        hint_sources.append(Path(result["baseline_file"]).stem)
    if result["book_dir"]:
        hint_sources.append(Path(result["book_dir"]).name)
        hint_sources.append(Path(result["book_dir"]).parent.name)
    for bf in result["book_files"][:3]:
        hint_sources.append(Path(bf).stem)

    sample_book_docx: Optional[Path] = None
    if result["book_dir"]:
        b_docxs = sorted(x for x in Path(result["book_dir"]).glob("*.docx") if not x.name.startswith("~$"))
        if b_docxs:
            sample_book_docx = b_docxs[0]
    elif result["book_files"]:
        sample_book_docx = Path(result["book_files"][0])

    result["lang_hint"] = _infer_lang_from_texts_and_paths(hint_sources, sample_docx=sample_book_docx)
    return result


# ---------------------------------------------------------------------------
# Book `.docx` Style Inheritance & Quote Block / Footnote Extractor
# ---------------------------------------------------------------------------

def _build_style_resolver(zf: zipfile.ZipFile) -> Callable[[Optional[ET.Element]], Tuple[Optional[str], int, bool]]:
    """
    Build a fast resolver `resolve_para(p_el) -> (effective_jc, effective_sz_half_pt, is_outline_heading)`
    accounting for `docDefaults`, default paragraph style, `pStyle` inheritance, `rStyle`, and run `<w:sz>`.
    """
    dd_sz = 24
    p_styles: Dict[str, Dict[str, Any]] = {}
    r_styles: Dict[str, Dict[str, Any]] = {}
    def_p_style: Optional[str] = None

    if "word/styles.xml" in zf.namelist():
        try:
            sroot = _parse_xml_bytes_safe(_read_zip_member_safe(zf, "word/styles.xml"))
            el_dd = sroot.find(f".//{W}docDefaults//{W}rPrDefault//{W}sz")
            if el_dd is not None and (el_dd.get(f"{W}val") or "").isdigit():
                dd_sz = int(el_dd.get(f"{W}val") or "24")
            for st in sroot.findall(f"{W}style"):
                stype = st.get(f"{W}type") or "paragraph"
                sid = st.get(f"{W}styleId") or ""
                is_def = st.get(f"{W}default") in ("1", "true")
                based_el = st.find(f"{W}basedOn")
                based = based_el.get(f"{W}val") if based_el is not None else None
                ppr = st.find(f"{W}pPr")
                rpr = st.find(f"{W}rPr")
                jc = ppr.find(f"{W}jc").get(f"{W}val") if ppr is not None and ppr.find(f"{W}jc") is not None else None
                out_lvl = ppr.find(f"{W}outlineLvl") is not None if ppr is not None else False
                sz_el = rpr.find(f"{W}sz") if rpr is not None else None
                sz = int(sz_el.get(f"{W}val") or "0") if sz_el is not None and (sz_el.get(f"{W}val") or "").isdigit() else None
                if stype == "paragraph":
                    p_styles[sid] = {"based": based, "jc": jc, "sz": sz, "outline": out_lvl}
                    if is_def:
                        def_p_style = sid
                elif stype == "character":
                    r_styles[sid] = {"based": based, "sz": sz}
        except Exception:
            pass

    def _resolve_p_style(sid: Optional[str]) -> Tuple[Optional[str], int, bool]:
        jc: Optional[str] = None
        sz: Optional[int] = None
        has_outline = False
        cur = sid or def_p_style
        seen: Set[str] = set()
        while cur and cur in p_styles and cur not in seen:
            seen.add(cur)
            info = p_styles[cur]
            if jc is None and info["jc"] is not None:
                jc = info["jc"]
            if sz is None and info["sz"] is not None:
                sz = info["sz"]
            if info["outline"]:
                has_outline = True
            cur = info["based"]
        return jc, (sz if sz is not None else dd_sz), has_outline

    def _resolve_r_style(sid: Optional[str]) -> Optional[int]:
        cur = sid
        seen: Set[str] = set()
        while cur and cur in r_styles and cur not in seen:
            seen.add(cur)
            if r_styles[cur]["sz"] is not None:
                return r_styles[cur]["sz"]
            cur = r_styles[cur]["based"]
        return None

    def _resolve_para(p_el: ET.Element) -> Tuple[Optional[str], int, bool]:
        if p_el is None:
            return None, dd_sz, False
        ppr = p_el.find(f"{W}pPr")
        pstyle_el = ppr.find(f"{W}pStyle") if ppr is not None else None
        pstyle = pstyle_el.get(f"{W}val") if pstyle_el is not None else None
        st_jc, st_sz, st_out = _resolve_p_style(pstyle)

        jc_el = ppr.find(f"{W}jc") if ppr is not None else None
        jc = jc_el.get(f"{W}val") if jc_el is not None else st_jc
        has_outline = st_out or (ppr is not None and ppr.find(f"{W}outlineLvl") is not None)

        p_rpr_sz_el = ppr.find(f"{W}rPr/{W}sz") if ppr is not None else None
        p_base_sz = (
            int(p_rpr_sz_el.get(f"{W}val") or "0")
            if p_rpr_sz_el is not None and (p_rpr_sz_el.get(f"{W}val") or "").isdigit()
            else st_sz
        )

        run_szs: List[int] = []
        for r_el in p_el.findall(f".//{W}r"):
            rpr = r_el.find(f"{W}rPr")
            if rpr is not None:
                va = rpr.find(f"{W}vertAlign")
                if va is not None and va.get(f"{W}val") in ("superscript", "subscript"):
                    continue
            rtxt = "".join(t.text or "" for t in r_el.findall(f"{W}t")).strip()
            if not rtxt:
                continue
            rsz_el = rpr.find(f"{W}sz") if rpr is not None else None
            if rsz_el is not None and (rsz_el.get(f"{W}val") or "").isdigit():
                run_szs.append(int(rsz_el.get(f"{W}val") or "0"))
            else:
                rst_el = rpr.find(f"{W}rStyle") if rpr is not None else None
                rsz = _resolve_r_style(rst_el.get(f"{W}val")) if rst_el is not None else None
                run_szs.append(rsz if rsz is not None else p_base_sz)

        eff_sz = max(run_szs) if run_szs else p_base_sz
        return jc, eff_sz, has_outline

    return _resolve_para


def _clone_rpr_clean(rpr: Optional[ET.Element], yellow_highlight: bool = False) -> Optional[ET.Element]:
    """Clone `<w:rPr>` stripping any existing `<w:highlight>`, optionally inserting `<w:highlight w:val='yellow'/>` in ECMA-376 order."""
    if rpr is None and not yellow_highlight:
        return None
    cloned = copy.deepcopy(rpr) if rpr is not None else ET.Element(f"{W}rPr")
    for ch in list(cloned):
        if _local_name(ch.tag) == "highlight":
            cloned.remove(ch)
    if yellow_highlight:
        hl = ET.Element(f"{W}highlight", {f"{W}val": "yellow"})
        hl_rank = RPR_RANK["highlight"]
        inserted = False
        for idx, ch in enumerate(list(cloned)):
            if RPR_RANK.get(_local_name(ch.tag), 999) > hl_rank:
                cloned.insert(idx, hl)
                inserted = True
                break
        if not inserted:
            cloned.append(hl)
    if len(cloned) == 0 and not cloned.attrib:
        return None
    return cloned


def _is_footnote_run(r_el: ET.Element) -> Tuple[bool, str]:
    """Return `(True, visible_marker_text)` if `r_el` is a superscript footnote marker or `<w:footnoteReference>`."""
    has_fn_ref = (
        r_el.find(f"{W}footnoteReference") is not None
        or r_el.find(f"{W}endnoteReference") is not None
    )
    txt = "".join(t.text or "" for t in r_el.findall(f"{W}t"))
    if has_fn_ref:
        return True, (txt or "[fn]")
    rpr = r_el.find(f"{W}rPr")
    if rpr is not None:
        va = rpr.find(f"{W}vertAlign")
        if va is not None and va.get(f"{W}val") == "superscript":
            if txt and _SUPERSCRIPT_MARKER_RE.match(txt):
                return True, txt
    return False, ""


def _parse_paragraph_rich_segments(
    p_el: ET.Element,
) -> Tuple[Optional[ET.Element], List[RichSegment], List[Tuple[str, Optional[ET.Element]]]]:
    """
    Parse a quote `<w:p>` into `(base_rpr, segments, separators)` preserving:
      - Per-character `<w:rPr>` across normal runs
      - Exact `<w:r>` XML elements for superscript footnote markers (`[1]`, `[2]`, `[а]`, `<w:footnoteReference>`)
      - Exact literal inline `[…]` separators (`separators[k]` sits between `segments[k]` and `segments[k+1]`)
    """
    chars: List[str] = []
    char_rprs: List[Optional[ET.Element]] = []
    fn_atoms: List[FootnoteAtom] = []
    base_rpr: Optional[ET.Element] = None

    def _walk_runs(container: ET.Element, in_del: bool = False) -> None:
        nonlocal base_rpr
        for ch in container:
            loc = _local_name(ch.tag)
            if loc == "del":
                continue
            if loc == "r":
                if in_del:
                    continue
                is_fn, fn_txt = _is_footnote_run(ch)
                if is_fn:
                    fn_atoms.append(FootnoteAtom(
                        offset=len(chars),
                        marker_text=fn_txt,
                        run_el=copy.deepcopy(ch),
                    ))
                    continue
                rpr = _clone_rpr_clean(ch.find(f"{W}rPr"), yellow_highlight=False)
                for sub in ch:
                    sloc = _local_name(sub.tag)
                    if sloc == "t" and sub.text:
                        if base_rpr is None and sub.text.strip():
                            base_rpr = copy.deepcopy(rpr) if rpr is not None else None
                        for c_ch in sub.text:
                            chars.append(c_ch)
                            char_rprs.append(rpr)
                    elif sloc == "tab":
                        chars.append("\t")
                        char_rprs.append(rpr)
                    elif sloc in ("br", "cr"):
                        chars.append("\n")
                        char_rprs.append(rpr)
            elif loc not in ("pPr", "proofErr", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd"):
                _walk_runs(ch, in_del=in_del)

    _walk_runs(p_el, in_del=False)
    full_clean = "".join(chars)

    # Split `full_clean` by inline `[…]` while slicing `char_rprs` and `fn_atoms` accurately
    segments: List[RichSegment] = []
    separators: List[Tuple[str, Optional[ET.Element]]] = []

    spans: List[Tuple[bool, int, int]] = []  # (is_sep, start, end)
    last_idx = 0
    for m in _INLINE_ELLIPSIS_SPLIT_RE.finditer(full_clean):
        ms, me = m.span(1)
        spans.append((False, last_idx, ms))
        spans.append((True, ms, me))
        last_idx = me
    spans.append((False, last_idx, len(full_clean)))

    # Filter leading/trailing empty segments if paragraph starts or ends with `[…]`
    # Maintain strict `segment_0, sep_0, segment_1, sep_1, ..., segment_k` invariant!
    raw_seg_Ranges: List[Tuple[int, int]] = []
    raw_sep_Ranges: List[Tuple[int, int]] = []

    # Build alternating list even if start/end has `[…]` (keep empty RichSegment at edge if needed so separator is never lost!)
    seg_counter = 0
    for is_sep, s_i, e_i in spans:
        if not is_sep:
            sub_txt = full_clean[s_i:e_i]
            sub_rprs = char_rprs[s_i:e_i]
            sub_fns: List[FootnoteAtom] = []
            for fa in fn_atoms:
                # Boundary ownership: attach footnote at `e_i` to preceding segment (`s_i < fa.offset <= e_i`),
                # or `fa.offset == 0` to very first segment.
                if (s_i == 0 and fa.offset == 0) or (s_i < fa.offset <= e_i):
                    sub_fns.append(FootnoteAtom(
                        offset=fa.offset - s_i,
                        marker_text=fa.marker_text,
                        run_el=fa.run_el,
                    ))
            segments.append(RichSegment(
                seg_idx_in_para=seg_counter,
                clean_text=sub_txt,
                char_rprs=sub_rprs,
                footnotes=sub_fns,
            ))
            seg_counter += 1
        else:
            sep_txt = full_clean[s_i:e_i]
            sep_rpr = char_rprs[s_i] if s_i < len(char_rprs) else base_rpr
            separators.append((sep_txt, sep_rpr))

    return base_rpr, segments, separators


def _extract_book_quotes(
    book_idx: int,
    docx_path: Path,
    known_match_probe: Optional[Callable[[str], bool]] = None,
) -> Tuple[Dict[str, bytes], ET.Element, List[BookParagraphQuote], Dict[int, str]]:
    """
    Open a single-language book `.docx`, parse `word/document.xml`, and extract all God's-words
    quote paragraphs immediately above right-aligned citation lines (`jc='right'`), NEVER touching
    headings, Bible verses, hymns, or `sz<=21` footnote explanation paragraphs.

    Returns `(zip_members, doc_root, quote_paras, footnote_note_paras_snapshot)`.
    """
    with zipfile.ZipFile(docx_path, "r") as zf:
        _validate_zip_safe(zf)
        members = {name: _read_zip_member_safe(zf, name) for name in zf.namelist()}
        resolve_para = _build_style_resolver(zf)

    if "word/document.xml" not in members:
        raise ValueError(f"无效的 Word 文档（缺少 word/document.xml）：{docx_path.name}")
    doc_root = _parse_xml_bytes_safe(members["word/document.xml"])
    body = doc_root.find(f"{W}body")
    if body is None:
        return members, doc_root, [], {}

    p_list = body.findall(f"{W}p")
    p_meta: List[Tuple[int, ET.Element, str, Optional[str], int, bool]] = []
    footnote_notes_map: Dict[int, str] = {}

    for i, p_el in enumerate(p_list):
        vis_txt = "".join(
            t.text or ""
            for ch in p_el.iter()
            if _local_name(ch.tag) != "del"
            for t in ([ch] if _local_name(ch.tag) == "t" else [])
        )
        # Safe visible text excluding <w:del>
        del_Check = p_el.find(f".//{W}del") is not None
        if del_Check:
            parts_v: List[str] = []
            def _collect_nd(node: ET.Element) -> None:
                if _local_name(node.tag) == "del":
                    return
                if _local_name(node.tag) == "t" and node.text:
                    parts_v.append(node.text)
                    return
                for c_n in node:
                    _collect_nd(c_n)
            _collect_nd(p_el)
            vis_txt = "".join(parts_v)

        stripped = vis_txt.strip()
        jc, eff_sz, is_out_h = resolve_para(p_el)
        p_meta.append((i, p_el, stripped, jc, eff_sz, is_out_h))
        if stripped and jc != "right" and eff_sz <= 21:
            footnote_notes_map[i] = stripped

    quote_paras: List[BookParagraphQuote] = []
    seen_para_indices: Set[int] = set()

    for idx, (i, _p_el, txt, jc, eff_sz, _is_out_h) in enumerate(p_meta):
        if not txt:
            continue
        is_citation = (
            jc == "right"
            and eff_sz <= 22
            and (
                txt.startswith(("(", "（", "—", "——", "–", "-", "―"))
                or txt.endswith((")", "）"))
            )
        )
        if not is_citation:
            continue

        citation_str = txt
        block_indices: List[int] = []
        j = idx - 1
        while j >= 0:
            pi, _pel_j, ptxt, pjc, psz, pout = p_meta[j]
            if not ptxt:
                j -= 1
                continue
            # Stop boundaries
            if pjc in ("right", "center"):
                break
            if psz >= 26 or pout:
                break
            if psz <= 21:
                break
            if psz <= 22 and _FOOTNOTE_NOTE_PREFIX_RE.match(ptxt):
                break
            if _is_section_banner_text(ptxt):
                break
            if ptxt in _STANDALONE_ELLIPSIS_SET:
                j -= 1
                continue
            block_indices.append(j)
            j -= 1

        if not block_indices:
            continue
        block_indices.reverse()

        # Structural topmost short-line banner guard (for unseen languages' "末世全能神的话语" header)
        if len(block_indices) >= 2:
            top_meta = p_meta[block_indices[0]]
            top_txt = top_meta[2]
            if (
                len(top_txt) < 90
                and not top_txt.endswith((".", "!", "?", "。", "！", "？", "”", "“", '"', "»", ")", "）", ":", "：", "…"))
            ):
                if known_match_probe is not None and not known_match_probe(top_txt):
                    block_indices = block_indices[1:]

        for b_j in block_indices:
            pi, pel_q, _ptxt_q, _pjc_q, _psz_q, _pout_q = p_meta[b_j]
            if pi in seen_para_indices:
                continue
            seen_para_indices.add(pi)
            base_rpr, segs, seps = _parse_paragraph_rich_segments(pel_q)
            quote_paras.append(BookParagraphQuote(
                book_idx=book_idx,
                book_name=docx_path.name,
                para_idx=pi,
                citation_text=citation_str,
                p_el=pel_q,
                base_rpr=base_rpr,
                segments=segs,
                separators=seps,
            ))

    return members, doc_root, quote_paras, footnote_notes_map


# ---------------------------------------------------------------------------
# Trilingual Corpus Loader & Fast Inverted Index
# ---------------------------------------------------------------------------

def _extract_cell_text_no_del(tc_el: ET.Element) -> str:
    paras: List[str] = []
    for p_el in tc_el.findall(f"{W}p"):
        parts: List[str] = []
        def _walk(node: ET.Element) -> None:
            loc = _local_name(node.tag)
            if loc in ("del", "instrText", "delInstrText"):
                return
            if loc == "t" and node.text:
                parts.append(node.text)
                return
            if loc == "tab":
                parts.append("\t")
                return
            if loc in ("br", "cr"):
                parts.append("\n")
                return
            for ch in node:
                _walk(ch)
        _walk(p_el)
        p_str = "".join(parts).strip()
        if p_str:
            paras.append(p_str)
    return "\n".join(paras)


def _read_single_corpus_docx(docx_path: Path) -> List[Tuple[str, str, str, str]]:
    out: List[Tuple[str, str, str, str]] = []
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            _validate_zip_safe(zf)
            if "word/document.xml" not in zf.namelist():
                return out
            raw = _read_zip_member_safe(zf, "word/document.xml")
        if b"<w:tbl" not in raw:
            return out
        root = _parse_xml_bytes_safe(raw)
        for tbl in root.findall(f".//{W}tbl"):
            for tr in tbl.findall(f"{W}tr"):
                tcs = tr.findall(f"{W}tc")
                if len(tcs) < 3:
                    continue
                zh = _extract_cell_text_no_del(tcs[0])
                en = _extract_cell_text_no_del(tcs[1])
                tgt = _extract_cell_text_no_del(tcs[2])
                if zh or tgt:
                    out.append((zh, en, tgt, docx_path.name))
    except Exception:
        return out
    return out


def _extract_words_lower(norm_text: str) -> List[str]:
    # Include both space-delimited words and CJK 2-grams if CJK script
    words = re.findall(r"[^\W_]+", norm_text.lower(), flags=re.UNICODE)
    if len(words) <= 2 and len(norm_text) >= 6 and _CJK_RE.search(norm_text):
        compact = re.sub(r"\s+", "", norm_text)
        return [compact[i:i + 2] for i in range(len(compact) - 1)]
    return words


def _load_trilingual_corpus(
    corpus_dir: Path,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[List[CorpusRow], Dict[str, CorpusRow], Dict[str, CorpusRow]]:
    docxs = [
        p for p in sorted(corpus_dir.rglob("*.docx"))
        if not p.name.startswith(("~$", "."))
        and not any(k in str(p.relative_to(corpus_dir)) for k in _SKIP_DIR_KEYWORDS)
    ]
    if not docxs:
        raise ValueError(f"在最新三语总库目录中未找到任何 .docx 文档：{corpus_dir}")

    max_w = min(8, max(1, os.cpu_count() or 4))
    with ThreadPoolExecutor(max_workers=max_w) as ex:
        per_file = list(ex.map(_read_single_corpus_docx, docxs))

    corpus_rows: List[CorpusRow] = []
    zh_map: Dict[str, CorpusRow] = {}
    en_map: Dict[str, CorpusRow] = {}

    row_id = 0
    for file_rows in per_file:
        for zh, en, tgt, fn in file_rows:
            zn = _norm_compare_text(zh)
            en_n = _norm_compare_text(en)
            tn = _norm_compare_text(tgt)
            if not zn and not tn:
                continue
            w_low = _extract_words_lower(tn)
            cr = CorpusRow(
                row_id=row_id,
                zh=zh,
                en=en,
                tgt=tgt,
                src_file=fn,
                zh_norm=zn,
                en_norm=en_n,
                tgt_norm=tn,
                words_low=w_low,
                word_set=set(w_low),
            )
            corpus_rows.append(cr)
            # Later sorted files (e.g. newer date suffix) override earlier duplicates cleanly
            if zn:
                zh_map[zn] = cr
            if en_n:
                en_map[en_n] = cr
            row_id += 1

    if not corpus_rows:
        raise ValueError(f"在目录 {corpus_dir} 的 .docx 文档中未能提取到任何三语三列表格段落。")
    if log_fn:
        log_fn(f"📚 已加载最新三语总库：{len(docxs)} 篇 .docx，共 {len(corpus_rows)} 个三语段落。")
    return corpus_rows, zh_map, en_map


class _FastParagraphIndex:
    """
    Word 4-gram + distinctive rare-word inverted index over target-language paragraphs
    (works for both BaselineEntry lists in Mode A and CorpusRow lists in Mode B).
    """

    def __init__(self, norm_texts: Sequence[str], words_lists: Sequence[List[str]]) -> None:
        self.norm_texts = norm_texts
        self.words_lists = words_lists
        self.word_sets: List[Set[str]] = [set(w) for w in words_lists]
        self.gram4_postings: Dict[Tuple[str, str, str, str], List[int]] = defaultdict(list)
        self.word_df: Counter[str] = Counter()
        self.rare_word_postings: Dict[str, List[int]] = defaultdict(list)

        n_docs = max(1, len(norm_texts))
        for idx, wlist in enumerate(words_lists):
            for w in set(wlist):
                if len(w) >= 3:
                    self.word_df[w] += 1
            if len(wlist) >= 4:
                seen_g: Set[Tuple[str, str, str, str]] = set()
                # Sample every 2nd 4-gram to keep memory compact and lookup blazingly fast
                step = 1 if len(wlist) <= 40 else 2
                for k in range(0, len(wlist) - 3, step):
                    g = (wlist[k], wlist[k + 1], wlist[k + 2], wlist[k + 3])
                    if g not in seen_g:
                        seen_g.add(g)
                        self.gram4_postings[g].append(idx)

        max_rare_df = max(25, n_docs // 12)
        for idx, wset in enumerate(self.word_sets):
            for w in wset:
                if len(w) >= 3 and self.word_df[w] <= max_rare_df:
                    self.rare_word_postings[w].append(idx)

    def has_any_match(self, raw_text: str) -> bool:
        ns = _norm_compare_text(raw_text)
        if not ns:
            return False
        idx, score = self.find_best(ns)
        return idx >= 0 and score >= 0.72

    def find_exact_substring_hits(self, norm_seg: str) -> List[int]:
        """Return indices `i` where `norm_seg in self.norm_texts[i]` (exact case-sensitive substring)."""
        if not norm_seg:
            return []
        wlist = _extract_words_lower(norm_seg)
        cand_set: Optional[Set[int]] = None
        if len(wlist) >= 4:
            # Check a few 4-grams from start, middle, end
            probe_positions = {0, max(0, len(wlist) // 2 - 2), max(0, len(wlist) - 4)}
            hits_union: Set[int] = set()
            for pos in probe_positions:
                g = (wlist[pos], wlist[pos + 1], wlist[pos + 2], wlist[pos + 3])
                for doc_i in self.gram4_postings.get(g, ()):
                    hits_union.add(doc_i)
                # Also check pos+1 in case step=2 skipped `pos` in target doc!
                if pos + 1 <= len(wlist) - 4:
                    g2 = (wlist[pos + 1], wlist[pos + 2], wlist[pos + 3], wlist[pos + 4])
                    for doc_i in self.gram4_postings.get(g2, ()):
                        hits_union.add(doc_i)
            if hits_union:
                exact = [i for i in hits_union if norm_seg in self.norm_texts[i]]
                if exact:
                    return exact

        # Rare-word candidate check
        rare_cands: Set[int] = set()
        long_words = sorted([w for w in set(wlist) if len(w) >= 3], key=lambda w: self.word_df.get(w, 999999))
        for w in long_words[:5]:
            for doc_i in self.rare_word_postings.get(w, ()):
                rare_cands.add(doc_i)
        if rare_cands:
            exact = [i for i in rare_cands if norm_seg in self.norm_texts[i]]
            if exact:
                return exact

        # Fallback linear substring check only for very short phrases
        if len(wlist) < 5:
            return [i for i, nt in enumerate(self.norm_texts) if norm_seg in nt]
        return []

    def find_best(self, norm_seg: str) -> Tuple[int, float]:
        """
        Return `(best_idx, confidence_score)` where `confidence_score`:
          - `1.0` for exact substring match (`norm_seg in norm_texts[i]`)
          - `[0.0 .. 0.99]` for fuzzy / edited segment match
        """
        if not norm_seg:
            return -1, 0.0
        exact_hits = self.find_exact_substring_hits(norm_seg)
        if exact_hits:
            # If multiple corpus paragraphs contain a short identical sentence, prefer shortest containing para or first
            return exact_hits[0], 1.0

        wlist = _extract_words_lower(norm_seg)
        if not wlist:
            return -1, 0.0
        wset = set(wlist)

        vote_counts: Counter[int] = Counter()
        if len(wlist) >= 4:
            for k in range(len(wlist) - 3):
                g = (wlist[k], wlist[k + 1], wlist[k + 2], wlist[k + 3])
                for doc_i in self.gram4_postings.get(g, ()):
                    vote_counts[doc_i] += 3

        rare_words = sorted([w for w in wset if len(w) >= 3], key=lambda w: self.word_df.get(w, 999999))
        for w in rare_words[:12]:
            for doc_i in self.rare_word_postings.get(w, ()):
                vote_counts[doc_i] += 1

        if vote_counts:
            top_cands = [doc_i for doc_i, _ in vote_counts.most_common(25)]
        else:
            # Very short segment fallback
            low_seg = norm_seg.lower()
            for idx, nt in enumerate(self.norm_texts):
                if low_seg in nt.lower():
                    return idx, 0.98
            top_cands = list(range(min(len(self.norm_texts), 300)))

        best_idx = -1
        best_score = 0.0
        for doc_i in top_cands:
            nt = self.norm_texts[doc_i]
            if norm_seg in nt:
                return doc_i, 1.0
            if norm_seg.lower() in nt.lower():
                sc = 0.99
            else:
                # Check 50-char interior slice hit + word-set containment
                mid_hit = len(norm_seg) >= 65 and norm_seg[15:65] in nt
                ov = len(wset & self.word_sets[doc_i]) / max(1, len(wset))
                sc = max(ov, 0.92 if mid_hit else 0.0)
            if sc > best_score:
                best_score = sc
                best_idx = doc_i

        # Refine top-3 candidates using SequenceMatcher local slice alignment ratio (`autojunk=False`)
        if best_idx >= 0 and best_score < 0.98 and vote_counts:
            scored_cands = sorted(
                top_cands[:6],
                key=lambda i: len(wset & self.word_sets[i]) / max(1, len(wset)),
                reverse=True,
            )[:3]
            for doc_i in scored_cands:
                dw = self.words_lists[doc_i]
                if not dw:
                    continue
                sm = difflib.SequenceMatcher(None, dw, wlist, autojunk=False)
                matched_w = sum(mb.size for mb in sm.get_matching_blocks())
                align_ratio = matched_w / max(1, len(wlist))
                if align_ratio > best_score:
                    best_score = align_ratio
                    best_idx = doc_i

        return best_idx, min(best_score, 0.99)


# ---------------------------------------------------------------------------
# Tokenization, Slice Projection & Conflict-Aware Three-Way Merge
# ---------------------------------------------------------------------------

def _tokenize_plain_with_footnotes(text: str) -> List[MergeToken]:
    """
    Tokenize a corpus/CSV paragraph string (which may contain plain-text `[8]`, `[9]`, `[а]` markers),
    attaching each footnote string onto the preceding token and normalizing `\xa0` -> `' '`.
    """
    if not text:
        return []
    s = text.replace("\u00a0", " ")
    # Record char offsets of inline footnote markers in stripped text
    fn_by_clean_offset: Dict[int, List[str]] = defaultdict(list)
    clean_parts: List[str] = []
    clean_len = 0
    last_pos = 0
    for m in _INLINE_FN_TEXT_RE.finditer(s):
        chunk = s[last_pos:m.start()]
        clean_parts.append(chunk)
        clean_len += len(chunk)
        fn_by_clean_offset[clean_len].append(m.group(0))
        last_pos = m.end()
    tail = s[last_pos:]
    clean_parts.append(tail)
    clean_str = "".join(clean_parts)

    # Tokenize `clean_str` while preserving exact offsets so `fn_by_clean_offset` maps cleanly!
    tokens: List[MergeToken] = []
    # Normalize runs of spaces/tabs/newlines to single space when building `ws`, while tracking raw offsets
    raw_scan_re = re.compile(
        r"([\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|[^\W\d_]+(?:[-'’][^\W\d_]+)*|\d+(?:[.,]\d+)*|[^\w\s])(\s*)",
        re.UNICODE,
    )
    leading_fns = list(fn_by_clean_offset.get(0, ()))
    for m in raw_scan_re.finditer(clean_str):
        core = m.group(1)
        raw_ws = m.group(2)
        c_start = m.start(1)
        c_end = m.end(1)
        ws_norm = " " if raw_ws else ""
        # Collect footnotes attached anywhere from `c_start + 1` through `m.end(2)` (usually right at `c_end`)
        attached: List[str] = []
        if leading_fns and not tokens:
            attached.extend(leading_fns)
            leading_fns.clear()
        for off in range(c_start + 1, m.end(2) + 1):
            if off in fn_by_clean_offset:
                attached.extend(fn_by_clean_offset[off])
        tokens.append(MergeToken(
            core=core,
            ws=ws_norm,
            low=core.lower(),
            char_start=c_start,
            char_end=c_end,
            corpus_footnotes=attached,
        ))
    return tokens


def _tokenize_rich_segment(seg: RichSegment, fallback_rpr: Optional[ET.Element]) -> List[MergeToken]:
    """
    Tokenize a book `RichSegment` keeping per-token `<w:rPr>` and attached `FootnoteAtom`s (`[1]`, `[2]`, `[а]`).
    """
    s = seg.clean_text
    if not s or not s.strip():
        return []
    fn_by_off: Dict[int, List[FootnoteAtom]] = defaultdict(list)
    for fa in seg.footnotes:
        clamped = max(0, min(len(s), fa.offset))
        fn_by_off[clamped].append(fa)

    raw_scan_re = re.compile(
        r"([\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|[^\W\d_]+(?:[-'’][^\W\d_]+)*|\d+(?:[.,]\d+)*|[^\w\s])(\s*)",
        re.UNICODE,
    )
    tokens: List[MergeToken] = []
    # Any footnotes before the first token core
    first_m = raw_scan_re.search(s)
    pending_fns: List[FootnoteAtom] = []
    if first_m:
        for off in range(0, first_m.start(1) + 1):
            if off in fn_by_off:
                pending_fns.extend(fn_by_off[off])

    for m in raw_scan_re.finditer(s):
        core = m.group(1)
        raw_ws = m.group(2)
        c_start = m.start(1)
        c_end = m.end(1)
        ws_norm = "\n" if "\n" in raw_ws else (" " if raw_ws else "")
        tok_rpr = seg.char_rprs[c_start] if c_start < len(seg.char_rprs) else fallback_rpr

        attached: List[FootnoteAtom] = []
        if pending_fns:
            attached.extend(pending_fns)
            pending_fns.clear()
        for off in range(c_start + 1, m.end(2) + 1):
            if off in fn_by_off:
                attached.extend(fn_by_off[off])

        tokens.append(MergeToken(
            core=core,
            ws=ws_norm,
            low=core.lower(),
            char_start=c_start,
            char_end=c_end,
            rpr=tok_rpr,
            book_footnotes=attached,
        ))
    if tokens:
        tokens[-1].ws = ""
    return tokens


def _locate_excerpt_slice_in_tokens(
    para_tokens: Sequence[MergeToken],
    book_tokens: Sequence[MergeToken],
) -> Tuple[int, int]:
    """
    Locate `[s_start, s_end)` in `para_tokens` corresponding to `book_tokens`
    using case-insensitive token matching (`autojunk=False`).
    """
    if not para_tokens or not book_tokens:
        return 0, len(para_tokens)
    if len(book_tokens) >= len(para_tokens) and [t.low for t in para_tokens] == [t.low for t in book_tokens]:
        return 0, len(para_tokens)

    p_low = [t.low for t in para_tokens]
    b_low = [t.low for t in book_tokens]
    sm = difflib.SequenceMatcher(None, p_low, b_low, autojunk=False)
    mblocks = [mb for mb in sm.get_matching_blocks() if mb.size > 0]
    if not mblocks:
        return 0, len(para_tokens)

    # Guard against tiny 1-token accidental noise blocks at far ends (e.g. a lone ',' or 'и' 500 words away!)
    if len(mblocks) >= 2:
        while len(mblocks) >= 2 and mblocks[0].size <= 1 and (mblocks[1].a - mblocks[0].a) > (mblocks[1].b - mblocks[0].b) + 8:
            mblocks.pop(0)
        while len(mblocks) >= 2 and mblocks[-1].size <= 1 and (mblocks[-1].a - (mblocks[-2].a + mblocks[-2].size)) > (mblocks[-1].b - (mblocks[-2].b + mblocks[-2].size)) + 8:
            mblocks.pop()

    first_mb = mblocks[0]
    if first_mb.b == 0:
        s0 = first_mb.a
    else:
        # Walk back at most `first_mb.b` tokens, stopping right after sentence-ending punctuation
        s0 = max(0, first_mb.a - first_mb.b)
        for k in range(first_mb.a - 1, s0 - 1, -1):
            if para_tokens[k].core in (".", "!", "?", "。", "！", "？", ";", "…"):
                s0 = k + 1
                break

    last_mb = mblocks[-1]
    end_a = last_mb.a + last_mb.size
    end_b = last_mb.b + last_mb.size
    rem_b = len(book_tokens) - end_b
    if rem_b == 0:
        s1 = end_a
    elif rem_b == 1 and not book_tokens[-1].core.isalnum():
        # Book excerpt ended with custom punctuation (e.g. `.` or `…` replacing `,` / `;` / `)`)
        if end_a < len(para_tokens) and not para_tokens[end_a].core.isalnum():
            s1 = end_a + 1
        else:
            s1 = end_a
    else:
        s1 = min(len(para_tokens), end_a + rem_b)
        for k in range(end_a, s1):
            if para_tokens[k].core in (".", "!", "?", "。", "！", "？") and k + 1 < s1:
                # Don't spill past sentence end if book only added 1-2 words
                pass

    s0 = max(0, min(s0, len(para_tokens)))
    s1 = max(s0, min(s1, len(para_tokens)))
    return s0, s1


def _project_slice_to_new_tokens(
    old_tokens: Sequence[MergeToken],
    new_tokens: Sequence[MergeToken],
    s0: int,
    s1: int,
) -> Tuple[int, int]:
    """
    Project `[s0, s1)` on `old_tokens` onto `[n0, n1)` on `new_tokens` using case-sensitive
    `SequenceMatcher(..., autojunk=False)` with sub-opcode refinement when a corpus edit straddles `s0` or `s1`.
    """
    if not old_tokens or not new_tokens:
        return 0, len(new_tokens)
    if s0 == 0 and s1 == len(old_tokens):
        return 0, len(new_tokens)

    sm = difflib.SequenceMatcher(
        None,
        [t.core for t in old_tokens],
        [t.core for t in new_tokens],
        autojunk=False,
    )
    opcodes = sm.get_opcodes()

    def _map_pos(pos: int, is_end: bool) -> int:
        if pos <= 0:
            return 0
        if pos >= len(old_tokens):
            return len(new_tokens)
        for tag, i1, i2, j1, j2 in opcodes:
            if tag == "equal":
                if i1 <= pos <= i2:
                    if pos == i2 and not is_end:
                        continue
                    return j1 + (pos - i1)
            else:
                if pos == i1:
                    return j1 if not is_end else j1
                if i1 < pos < i2:
                    # Refine using lowercase match inside the replaced block if possible
                    sub_sm = difflib.SequenceMatcher(
                        None,
                        [t.low for t in old_tokens[i1:i2]],
                        [t.low for t in new_tokens[j1:j2]],
                        autojunk=False,
                    )
                    rel = pos - i1
                    for stag, si1, si2, sj1, sj2 in sub_sm.get_opcodes():
                        if si1 <= rel <= si2:
                            if stag == "equal":
                                return j1 + sj1 + (rel - si1)
                            return j1 + (sj2 if is_end else sj1)
                    # Proportional fallback
                    ratio = (pos - i1) / max(1, i2 - i1)
                    return j1 + int(round(ratio * (j2 - j1)))
                if pos == i2 and is_end:
                    return j2
        return len(new_tokens) if is_end else 0

    n0 = _map_pos(s0, is_end=False)
    n1 = _map_pos(s1, is_end=True)
    n0 = max(0, min(n0, len(new_tokens)))
    n1 = max(n0, min(n1, len(new_tokens)))
    return n0, n1


def _tokens_slice_surface(tokens: Sequence[MergeToken]) -> str:
    if not tokens:
        return ""
    parts: List[str] = []
    last = len(tokens) - 1
    for idx, tok in enumerate(tokens):
        parts.append(tok.core)
        if idx < last and tok.ws:
            parts.append(tok.ws)
    return "".join(parts)


def _is_pure_initial_case_edit(old_word: str, book_word: str) -> Optional[str]:
    """
    If `book_word` differs from `old_word` ONLY in the case of its first character,
    return `'upper'` (e.g. `ако` -> `Ако`) or `'lower'` (e.g. `Когато` -> `когато`), else `None`.
    """
    if len(old_word) != len(book_word) or not old_word or old_word == book_word:
        return None
    if old_word[1:] != book_word[1:] or old_word[0].lower() != book_word[0].lower():
        return None
    if book_word[0].isupper() and old_word[0].islower():
        return "upper"
    if book_word[0].islower() and old_word[0].isupper():
        return "lower"
    return None


def _apply_initial_case(word: str, style: str) -> str:
    if not word:
        return word
    if style == "upper":
        return word[0].upper() + word[1:]
    if style == "lower":
        return word[0].lower() + word[1:]
    return word


def _extract_local_sentence_around_token(tokens: Sequence[MergeToken], tok_idx: int) -> str:
    if not tokens:
        return ""
    idx = max(0, min(len(tokens) - 1, tok_idx))
    left = idx
    while left > 0 and tokens[left - 1].core not in (".", "!", "?", "。", "！", "？", "\n"):
        left -= 1
    right = idx + 1
    while right < len(tokens) and tokens[right - 1].core not in (".", "!", "?", "。", "！", "？", "\n"):
        right += 1
    return _tokens_slice_surface(tokens[left:right])


def _assemble_pieces_from_emit_items(
    emit_items: Sequence[Tuple[MergeToken, bool]],
    leading_ws: str = "",
    trailing_ws: str = "",
    default_rpr: Optional[ET.Element] = None,
) -> Tuple[str, List[Tuple[Any, ...]]]:
    """
    Convert emitted `(MergeToken, is_changed_highlight)` items into:
      - `merged_clean_text` (footnote-stripped visible text, matching `RichSegment.clean_text` convention)
      - `pieces`: coalesced `("text", text_str, rpr_or_None, is_highlight)` and `("fn", FootnoteAtom)`
    """
    raw_stream: List[Tuple[Any, ...]] = []
    clean_parts: List[str] = []

    if leading_ws:
        first_rpr = emit_items[0][0].rpr if emit_items else default_rpr
        raw_stream.append(("text", leading_ws, first_rpr, False))
        clean_parts.append(leading_ws)

    last_idx = len(emit_items) - 1
    for idx, (tok, is_hl) in enumerate(emit_items):
        eff_rpr = tok.rpr if tok.rpr is not None else default_rpr
        if tok.core:
            raw_stream.append(("text", tok.core, eff_rpr, is_hl))
            clean_parts.append(tok.core)
        for fa in tok.book_footnotes:
            raw_stream.append(("fn", fa))
        ws_str = tok.ws if idx < last_idx else ""
        if ws_str:
            # Keep spaces unhighlighted unless adjacent tokens on both sides are highlighted
            next_hl = emit_items[idx + 1][1] if idx + 1 <= last_idx else False
            raw_stream.append(("text", ws_str, eff_rpr, bool(is_hl and next_hl)))
            clean_parts.append(ws_str)

    if trailing_ws:
        last_rpr = emit_items[-1][0].rpr if emit_items else default_rpr
        raw_stream.append(("text", trailing_ws, last_rpr, False))
        clean_parts.append(trailing_ws)

    # Coalesce adjacent text pieces with identical `(rpr_xml_bytes, is_hl)`
    coalesced: List[Tuple[Any, ...]] = []
    last_sig: Optional[Tuple[bytes, bool]] = None
    for item in raw_stream:
        if item[0] == "fn":
            coalesced.append(item)
            last_sig = None
            continue
        _, txt_s, rpr_el, hl_flag = item
        if not txt_s:
            continue
        rpr_bytes = ET.tostring(rpr_el, encoding="utf-8") if rpr_el is not None else b""
        sig = (rpr_bytes, bool(hl_flag))
        if coalesced and coalesced[-1][0] == "text" and last_sig == sig:
            prev = coalesced[-1]
            coalesced[-1] = ("text", prev[1] + txt_s, prev[2], prev[3])
        else:
            coalesced.append(("text", txt_s, rpr_el, bool(hl_flag)))
            last_sig = sig

    return "".join(clean_parts), coalesced


def _ai_assist_conflict_sentence(
    old_sent: str,
    book_sent: str,
    new_sent: str,
    api_key_pool: Any,
    model_name: str,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Optional[str]:
    if api_key_pool is None or not callable(call_gemini_json):
        return None
    sys_prompt = (
        "You are an expert multilingual theological book editor. "
        "A single-language book excerpt (`book_sentence`) made an intentional local adaptation (such as replacing a pronoun with a specific subject noun or deleting a leading conjunction) relative to `old_corpus_sentence`. "
        "Meanwhile, the trilingual master corpus updated the translation to `new_corpus_sentence`. "
        "Produce `merged_sentence` in the exact target language by applying the translation improvements of `new_corpus_sentence` while strictly preserving the book's intentional contextual subject/opening adaptation. "
        'Return strict JSON: {"merged_sentence": "..."}'
    )
    user_prompt = (
        f"old_corpus_sentence:\n{old_sent}\n\n"
        f"book_sentence (preserve its subject/opening adaptation):\n{book_sent}\n\n"
        f"new_corpus_sentence (apply its updated wording):\n{new_sent}\n"
    )
    try:
        resp = call_gemini_json(
            api_key=api_key_pool,
            model=model_name or "gemini-2.5-flash",
            system_instruction=sys_prompt,
            user_prompt=user_prompt,
            log_fn=log_fn,
        )
        merged = str((resp or {}).get("merged_sentence") or "").strip()
        return merged if merged else None
    except Exception as ex:
        if log_fn:
            log_fn(f"  ⚠️ AI 冲突句辅助融合调用未成功，已自动回退保守策略：{ex}")
        return None


def _three_way_merge_segment(
    seg: RichSegment,
    base_rpr: Optional[ET.Element],
    old_slice: Sequence[MergeToken],
    new_slice: Sequence[MergeToken],
    book_meta: Tuple[str, int, str],  # (book_name, para_idx, citation_text)
    enable_ai_conflict_assist: bool = False,
    api_key_pool: Any = None,
    model_name: str = "gemini-2.5-flash",
    log_fn: Optional[Callable[[str], None]] = None,
) -> RenderedSegmentPlan:
    """
    Token-level conflict-aware Three-Way Merge on `(old_slice, book_tokens, new_slice)`.
    """
    lead_m = re.match(r"^(\s*)", seg.clean_text)
    trail_m = re.search(r"(\s*)$", seg.clean_text)
    leading_ws = lead_m.group(1) if lead_m else ""
    trailing_ws = trail_m.group(1) if trail_m and seg.clean_text.strip() else ""

    b_tokens = _tokenize_rich_segment(seg, fallback_rpr=base_rpr)
    if not b_tokens or not old_slice:
        return RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text)

    o_cores = [t.core for t in old_slice]
    b_cores = [t.core for t in b_tokens]
    n_cores = [t.core for t in new_slice]

    ops_ob = difflib.SequenceMatcher(None, o_cores, b_cores, autojunk=False).get_opcodes()
    ops_on = difflib.SequenceMatcher(None, o_cores, n_cores, autojunk=False).get_opcodes()

    # Build change maps keyed by intervals on `O` (`0 .. len(old_slice)`)
    # Also build exact alignment for unchanged positions in `O` -> index in `B` and `N`
    o_to_b_eq: Dict[int, int] = {}
    b_hunks: List[Tuple[int, int, int, int]] = []
    for tag, i1, i2, j1, j2 in ops_ob:
        if tag == "equal":
            for off in range(i2 - i1):
                o_to_b_eq[i1 + off] = j1 + off
        else:
            b_hunks.append((i1, i2, j1, j2))

    o_to_n_eq: Dict[int, int] = {}
    n_hunks: List[Tuple[int, int, int, int]] = []
    for tag, i1, i2, j1, j2 in ops_on:
        if tag == "equal":
            for off in range(i2 - i1):
                o_to_n_eq[i1 + off] = j1 + off
        else:
            n_hunks.append((i1, i2, j1, j2))

    emit_items: List[Tuple[MergeToken, bool]] = []
    n_emit_suggestion: List[MergeToken] = []
    preserved_cnt = 0
    conflict_records: List[Tuple[str, str, str, str]] = []  # (book_sent, old_sent, new_sent, reason)

    bi_ptr = 0
    ni_ptr = 0
    o_pos = 0
    o_len = len(old_slice)

    def _clone_new_tok_with_rpr(
        ntok: MergeToken,
        ref_rpr: Optional[ET.Element],
        extra_fns: Optional[List[FootnoteAtom]] = None,
    ) -> MergeToken:
        return MergeToken(
            core=ntok.core,
            ws=ntok.ws,
            low=ntok.low,
            char_start=ntok.char_start,
            char_end=ntok.char_end,
            rpr=ref_rpr,
            book_footnotes=list(extra_fns) if extra_fns else [],
        )

    def _transfer_book_footnotes_to_new_span(
        b_span: Sequence[MergeToken],
        n_span: Sequence[MergeToken],
        ref_rpr: Optional[ET.Element],
    ) -> Tuple[List[MergeToken], List[FootnoteAtom]]:
        b_fns = [fa for bt in b_span for fa in bt.book_footnotes]
        out_toks = [_clone_new_tok_with_rpr(nt, ref_rpr) for nt in n_span]
        if not b_fns:
            return out_toks, []
        if not out_toks:
            return out_toks, b_fns
        # First pair with tokens in `n_span` that also had `corpus_footnotes` in `latest_tgt`
        corp_fn_slots = [idx for idx, nt in enumerate(n_span) if nt.corpus_footnotes]
        remaining = list(b_fns)
        for slot_i in corp_fn_slots:
            if not remaining:
                break
            out_toks[slot_i].book_footnotes.append(remaining.pop(0))
        # Attach any remaining local footnotes to the last word token (or last token) of `out_toks`
        if remaining:
            word_idxs = [idx for idx, t in enumerate(out_toks) if any(ch.isalnum() for ch in t.core)]
            target_i = word_idxs[-1] if word_idxs else (len(out_toks) - 1)
            out_toks[target_i].book_footnotes.extend(remaining)
        return out_toks, []

    orphan_fns: List[FootnoteAtom] = []

    while True:
        # Advance pointers past completed hunks? No, process hunks in lockstep at `o_pos`!
        has_bh = bi_ptr < len(b_hunks)
        has_nh = ni_ptr < len(n_hunks)

        next_b_start = b_hunks[bi_ptr][0] if has_bh else (o_len + 1)
        next_n_start = n_hunks[ni_ptr][0] if has_nh else (o_len + 1)
        next_event = min(next_b_start, next_n_start, o_len)

        # 1. Emit unchanged tokens in `[o_pos, next_event)`
        while o_pos < next_event:
            b_idx = o_to_b_eq[o_pos]
            n_idx = o_to_n_eq[o_pos]
            bt = copy.copy(b_tokens[b_idx])
            bt.book_footnotes = list(orphan_fns) + list(b_tokens[b_idx].book_footnotes)
            orphan_fns.clear()
            # Follow latest corpus horizontal spacing if corpus updated punctuation spacing next door
            if n_idx < len(new_slice) - 1:
                bt.ws = new_slice[n_idx].ws
            emit_items.append((bt, False))
            n_emit_suggestion.append(bt)
            o_pos += 1

        if next_event == o_len and not has_bh and not has_nh:
            break

        # 2. Gather coalesced hunk cluster starting at `o_pos`
        # Check if ONLY B changed cleanly before N starts, or ONLY N changed cleanly before B starts, or they overlap!
        if has_bh and (not has_nh or (b_hunks[bi_ptr][1] <= n_hunks[ni_ptr][0] and not (b_hunks[bi_ptr][0] == b_hunks[bi_ptr][1] == n_hunks[ni_ptr][0]))):
            # Pure BookEdit `[bi1, bi2) -> B[bj1:bj2]` while N is completely equal on `[bi1, bi2)`!
            bi1, bi2, bj1, bj2 = b_hunks[bi_ptr]
            bi_ptr += 1
            for k in range(bj1, bj2):
                bt = copy.copy(b_tokens[k])
                if orphan_fns:
                    bt.book_footnotes = list(orphan_fns) + list(bt.book_footnotes)
                    orphan_fns.clear()
                emit_items.append((bt, False))
                n_emit_suggestion.append(bt)
            preserved_cnt += 1
            o_pos = bi2
            continue

        if has_nh and (not has_bh or (n_hunks[ni_ptr][1] <= b_hunks[bi_ptr][0] and not (n_hunks[ni_ptr][0] == n_hunks[ni_ptr][1] == b_hunks[bi_ptr][0]))):
            # Pure CorpusUpdate `[ni1, ni2) -> N[nj1:nj2]` while B is completely equal on `[ni1, ni2)`!
            ni1, ni2, nj1, nj2 = n_hunks[ni_ptr]
            ni_ptr += 1
            b_corr = [b_tokens[o_to_b_eq[k]] for k in range(ni1, ni2) if k in o_to_b_eq]
            ref_rpr = (
                b_corr[0].rpr
                if b_corr and b_corr[0].rpr is not None
                else (emit_items[-1][0].rpr if emit_items else base_rpr)
            )
            mapped_n, leftover = _transfer_book_footnotes_to_new_span(b_corr, new_slice[nj1:nj2], ref_rpr)
            if orphan_fns and mapped_n:
                mapped_n[0].book_footnotes = list(orphan_fns) + mapped_n[0].book_footnotes
                orphan_fns.clear()
            orphan_fns.extend(leftover)
            for mt in mapped_n:
                emit_items.append((mt, True))
                n_emit_suggestion.append(mt)
            o_pos = ni2
            continue

        # 3. Overlapping BookEdit AND CorpusUpdate! Expand cluster until disjoint
        c_start = o_pos
        c_end = max(
            b_hunks[bi_ptr][1] if has_bh and b_hunks[bi_ptr][0] <= o_pos else o_pos,
            n_hunks[ni_ptr][1] if has_nh and n_hunks[ni_ptr][0] <= o_pos else o_pos,
        )
        b_involved: List[Tuple[int, int, int, int]] = []
        n_involved: List[Tuple[int, int, int, int]] = []
        changed_cluster = True
        while changed_cluster:
            changed_cluster = False
            while bi_ptr < len(b_hunks) and (b_hunks[bi_ptr][0] < c_end or (b_hunks[bi_ptr][0] == c_end and b_hunks[bi_ptr][0] == c_start and not b_involved)):
                bh = b_hunks[bi_ptr]
                bi_ptr += 1
                b_involved.append(bh)
                if bh[1] > c_end:
                    c_end = bh[1]
                    changed_cluster = True
            while ni_ptr < len(n_hunks) and (n_hunks[ni_ptr][0] < c_end or (n_hunks[ni_ptr][0] == c_end and n_hunks[ni_ptr][0] == c_start and not n_involved)):
                nh = n_hunks[ni_ptr]
                ni_ptr += 1
                n_involved.append(nh)
                if nh[1] > c_end:
                    c_end = nh[1]
                    changed_cluster = True

        # Reconstruct `b_sub` and `n_sub` covering `[c_start, c_end)` on `O`
        def _slice_side_for_o_range(
            side_tokens: Sequence[MergeToken],
            eq_map: Dict[int, int],
            hunks: Sequence[Tuple[int, int, int, int]],
        ) -> List[MergeToken]:
            res_sub: List[MergeToken] = []
            cur_k = c_start
            for hi1, hi2, hj1, hj2 in hunks:
                while cur_k < hi1:
                    res_sub.append(side_tokens[eq_map[cur_k]])
                    cur_k += 1
                res_sub.extend(side_tokens[hj1:hj2])
                cur_k = hi2
            while cur_k < c_end:
                res_sub.append(side_tokens[eq_map[cur_k]])
                cur_k += 1
            return res_sub

        o_sub = list(old_slice[c_start:c_end])
        b_sub = _slice_side_for_o_range(b_tokens, o_to_b_eq, b_involved)
        n_sub = _slice_side_for_o_range(new_slice, o_to_n_eq, n_involved)
        ref_rpr = b_sub[0].rpr if b_sub and b_sub[0].rpr is not None else (emit_items[-1][0].rpr if emit_items else base_rpr)

        # Sub-case A: Converged (`b_sub` == `n_sub`)
        if [t.core for t in b_sub] == [t.core for t in n_sub]:
            for bt in b_sub:
                emit_items.append((bt, False))
                n_emit_suggestion.append(bt)
            o_pos = c_end
            continue

        # Sub-case B: Pure initial-letter case adaptation (`ако` -> `Ако`) while corpus updated word(s)
        case_style = (
            _is_pure_initial_case_edit(o_sub[0].core, b_sub[0].core)
            if (o_sub and b_sub and len(o_sub) == len(b_sub) and [t.core for t in o_sub[1:]] == [t.core for t in b_sub[1:]])
            else None
        )
        if case_style is not None and n_sub:
            mapped_n, leftover = _transfer_book_footnotes_to_new_span(b_sub, n_sub, ref_rpr)
            mapped_n[0].core = _apply_initial_case(mapped_n[0].core, case_style)
            mapped_n[0].low = mapped_n[0].core.lower()
            orphan_fns.extend(leftover)
            for mt in mapped_n:
                emit_items.append((mt, True))
                n_emit_suggestion.append(mt)
            preserved_cnt += 1
            o_pos = c_end
            continue

        # Sub-case C: Pure terminal punctuation adaptation at segment end (e.g. `,` -> `.` or `…`)
        if (
            c_end == o_len
            and len(o_sub) == 1
            and len(b_sub) == 1
            and not o_sub[0].core.isalnum()
            and b_sub[0].core in (".", "…")
            and all(not t.core.isalnum() for t in n_sub)
        ):
            emit_items.append((b_sub[0], False))
            n_emit_suggestion.append(b_sub[0])
            preserved_cnt += 1
            o_pos = c_end
            continue

        # Sub-case D: True semantic overlap (Book edited words AND Corpus rewrote overlapping words)
        old_sent = _extract_local_sentence_around_token(old_slice, c_start)
        b_anchor = b_involved[0][2] if b_involved else 0
        n_anchor = n_involved[0][2] if n_involved else 0
        book_sent = _extract_local_sentence_around_token(b_tokens, min(b_anchor, len(b_tokens) - 1))
        new_sent = _extract_local_sentence_around_token(new_slice, min(n_anchor, len(new_slice) - 1)) if new_slice else ""

        mapped_n_sug, _ = _transfer_book_footnotes_to_new_span(b_sub, n_sub, ref_rpr)
        n_emit_suggestion.extend(mapped_n_sug)

        # Conservative safe emission on the conflicting hunk: keep book's adapted phrase `b_sub`,
        # while recording the full conflict + suggested text in `需人工复核清单`!
        for bt in b_sub:
            emit_items.append((bt, False))
        conflict_records.append((
            book_sent,
            old_sent,
            new_sent,
            "单语书局部改写（如改主语/衔接词）与总库新改点位置重叠，已保留单语书安全表述并请人工复核",
        ))
        o_pos = c_end

    if orphan_fns and emit_items:
        emit_items[-1][0].book_footnotes.extend(orphan_fns)
        orphan_fns.clear()

    merged_clean, pieces = _assemble_pieces_from_emit_items(
        emit_items,
        leading_ws=leading_ws,
        trailing_ws=trailing_ws,
        default_rpr=base_rpr,
    )
    suggestion_clean, _ = _assemble_pieces_from_emit_items(
        [(t, False) for t in n_emit_suggestion],
        leading_ws=leading_ws,
        trailing_ws=trailing_ws,
        default_rpr=base_rpr,
    )

    manual_item: Optional[Dict[str, Any]] = None
    if conflict_records:
        b_sent0, o_sent0, n_sent0, reason0 = conflict_records[0]
        ai_merged_sent: Optional[str] = None
        if enable_ai_conflict_assist and api_key_pool is not None:
            ai_merged_sent = _ai_assist_conflict_sentence(
                old_sent=o_sent0,
                book_sent=b_sent0,
                new_sent=n_sent0,
                api_key_pool=api_key_pool,
                model_name=model_name,
                log_fn=log_fn,
            )
            if ai_merged_sent and b_sent0 and b_sent0 in merged_clean:
                merged_clean_ai = merged_clean.replace(b_sent0, ai_merged_sent, 1)
                # Rebuild simple highlighted piece stream if AI fused the sentence cleanly (and no footnotes lost)
                if not seg.footnotes:
                    merged_clean = merged_clean_ai
                    pieces = [("text", merged_clean_ai, base_rpr, True)]
                suggestion_clean = ai_merged_sent
                reason0 = "AI已辅助融合单语书主语/衔接微调与总库新译文，请人工终审确认"

        manual_item = {
            "book_name": book_meta[0],
            "para_idx": book_meta[1],
            "citation": book_meta[2],
            "book_snippet": b_sent0 or _norm_ws_only(seg.clean_text),
            "old_snippet": o_sent0,
            "new_snippet": n_sent0,
            "suggested_text": ai_merged_sent or suggestion_clean.strip(),
            "reason": reason0,
        }

    actually_changed = (_norm_ws_only(merged_clean) != _norm_ws_only(seg.clean_text))
    return RenderedSegmentPlan(
        updated=actually_changed,
        merged_clean_text=merged_clean if actually_changed else seg.clean_text,
        pieces=pieces if actually_changed else [],
        preserved_edits_count=preserved_cnt,
        manual_review_item=manual_item,
        in_excerpt_changed=True,
    )


# ---------------------------------------------------------------------------
# Mode B (`direct_corpus`) Segment Merger (No Baseline Sheet)
# ---------------------------------------------------------------------------

def _direct_corpus_merge_segment(
    seg: RichSegment,
    base_rpr: Optional[ET.Element],
    corp_slice: Sequence[MergeToken],
    book_meta: Tuple[str, int, str],
) -> RenderedSegmentPlan:
    """
    Mode B (`direct_corpus`) comparison between `seg` (`B`) and `corp_slice` (`C` from latest corpus):
      - Preserves pure leading capitalization after conjunction removal (`Значението` vs `значението`, `Ако` vs `ако`)
      - Preserves terminal excerpt punctuation (`.` / `…`) and dash style (`—` vs `–`)
      - Protects suspected subject replacements (capitalized noun / multi-word noun in book vs pronoun in corpus) -> flags to `需人工复核清单`
      - Applies genuine internal translation updates!
    """
    lead_m = re.match(r"^(\s*)", seg.clean_text)
    trail_m = re.search(r"(\s*)$", seg.clean_text)
    leading_ws = lead_m.group(1) if lead_m else ""
    trailing_ws = trail_m.group(1) if trail_m and seg.clean_text.strip() else ""

    b_tokens = _tokenize_rich_segment(seg, fallback_rpr=base_rpr)
    if not b_tokens or not corp_slice:
        return RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text)

    c_cores = [t.core for t in corp_slice]
    b_cores = [t.core for t in b_tokens]
    sm = difflib.SequenceMatcher(None, c_cores, b_cores, autojunk=False)

    emit_items: List[Tuple[MergeToken, bool]] = []
    preserved_cnt = 0
    applied_corpus_updates = 0
    suspected_subjects: List[Tuple[str, str]] = []  # (book_sent, corp_sent)

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for off in range(i2 - i1):
                bt = copy.copy(b_tokens[j1 + off])
                if i1 + off < len(corp_slice) - 1:
                    bt.ws = corp_slice[i1 + off].ws
                emit_items.append((bt, False))
            continue

        c_sub = corp_slice[i1:i2]
        b_sub = b_tokens[j1:j2]

        # 1. Opening capitalization (e.g. `01 P202` `Значението` vs `значението`, `05 P740` `Ако` vs `ако`)
        if (
            j1 == 0
            and len(c_sub) == 1
            and len(b_sub) == 1
            and _is_pure_initial_case_edit(c_sub[0].core, b_sub[0].core) == "upper"
        ):
            emit_items.append((copy.copy(b_sub[0]), False))
            preserved_cnt += 1
            continue

        # 2. Terminal excerpt punctuation (e.g. `.` or `…` at end of excerpt) or dash variant (`—` vs `–`)
        if (
            j2 == len(b_tokens)
            and len(b_sub) == 1
            and b_sub[0].core in (".", "…")
            and all(not t.core.isalnum() for t in c_sub)
        ):
            emit_items.append((copy.copy(b_sub[0]), False))
            preserved_cnt += 1
            continue
        if len(c_sub) == 1 and len(b_sub) == 1 and c_sub[0].core in ("–", "—", "-") and b_sub[0].core in ("–", "—"):
            emit_items.append((copy.copy(b_sub[0]), False))
            preserved_cnt += 1
            continue

        # 3. Suspected pronoun -> proper noun / subject replacement in book:
        #    Corpus has a pronoun (`той`, `тя`, `те`, `него`, etc.) while Book has a capitalized noun or multi-word noun phrase!
        c_words = [t for t in c_sub if any(ch.isalpha() for ch in t.core)]
        b_words = [t for t in b_sub if any(ch.isalpha() for ch in t.core)]
        is_suspected_subject = (
            len(c_words) == 1
            and c_words[0].low in _PRONOUN_LOW_SET
            and len(b_words) >= 1
            and b_words[0].low not in _PRONOUN_LOW_SET
            and (b_words[0].core[0].isupper() or len(b_words) >= 2)
        )
        if is_suspected_subject:
            for bt in b_sub:
                emit_items.append((copy.copy(bt), False))
            preserved_cnt += 1
            b_sent = _extract_local_sentence_around_token(b_tokens, min(j1, len(b_tokens) - 1))
            c_sent = _extract_local_sentence_around_token(corp_slice, min(i1, len(corp_slice) - 1))
            suspected_subjects.append((b_sent, c_sent))
            continue

        # 4. Otherwise apply latest corpus translation update (preserving any local book FootnoteAtoms!)
        ref_rpr = b_sub[0].rpr if b_sub and b_sub[0].rpr is not None else (emit_items[-1][0].rpr if emit_items else base_rpr)
        b_fns = [fa for bt in b_sub for fa in bt.book_footnotes]
        out_c: List[MergeToken] = []
        for ct in c_sub:
            out_c.append(MergeToken(
                core=ct.core,
                ws=ct.ws,
                low=ct.low,
                char_start=ct.char_start,
                char_end=ct.char_end,
                rpr=ref_rpr,
            ))
        if b_fns:
            if out_c:
                out_c[-1].book_footnotes.extend(b_fns)
            elif emit_items:
                emit_items[-1][0].book_footnotes.extend(b_fns)
        for oc in out_c:
            emit_items.append((oc, True))
        applied_corpus_updates += 1

    manual_item: Optional[Dict[str, Any]] = None
    if suspected_subjects:
        bs0, cs0 = suspected_subjects[0]
        manual_item = {
            "book_name": book_meta[0],
            "para_idx": book_meta[1],
            "citation": book_meta[2],
            "book_snippet": bs0,
            "old_snippet": "（无检查底表）",
            "new_snippet": cs0,
            "suggested_text": bs0,
            "reason": "无底表模式：检测到单语书疑似改主语（具体名词替换代词），已自动保留原书主语并请人工确认",
        }

    if applied_corpus_updates == 0:
        return RenderedSegmentPlan(
            updated=False,
            merged_clean_text=seg.clean_text,
            preserved_edits_count=preserved_cnt,
            manual_review_item=manual_item,
            in_excerpt_changed=bool(manual_item),
        )

    merged_clean, pieces = _assemble_pieces_from_emit_items(
        emit_items,
        leading_ws=leading_ws,
        trailing_ws=trailing_ws,
        default_rpr=base_rpr,
    )
    actually_changed = (_norm_ws_only(merged_clean) != _norm_ws_only(seg.clean_text))
    return RenderedSegmentPlan(
        updated=actually_changed,
        merged_clean_text=merged_clean if actually_changed else seg.clean_text,
        pieces=pieces if actually_changed else [],
        preserved_edits_count=preserved_cnt,
        manual_review_item=manual_item,
        in_excerpt_changed=actually_changed or bool(manual_item),
    )


# ---------------------------------------------------------------------------
# XML Surgical Paragraph Rebuilder & DOCX Exporter
# ---------------------------------------------------------------------------

def _make_text_runs_from_str(text: str, rpr: Optional[ET.Element], highlight_yellow: bool) -> List[ET.Element]:
    """Build `<w:r>` node(s) splitting cleanly on `\t` and `\n` while preserving `<w:rPr>` and `xml:space='preserve'`."""
    if not text:
        return []
    eff_rpr = _clone_rpr_clean(rpr, yellow_highlight=highlight_yellow)
    runs_out: List[ET.Element] = []

    # Split keeping `\t` and `\n`
    chunks = re.split(r"([\t\n])", text)
    for ch_s in chunks:
        if not ch_s:
            continue
        r_el = ET.Element(f"{W}r")
        if eff_rpr is not None:
            r_el.append(copy.deepcopy(eff_rpr))
        if ch_s == "\t":
            ET.SubElement(r_el, f"{W}tab")
        elif ch_s == "\n":
            ET.SubElement(r_el, f"{W}br")
        else:
            t_el = ET.SubElement(r_el, f"{W}t")
            if ch_s[0].isspace() or ch_s[-1].isspace() or "  " in ch_s:
                t_el.set(XML_SPACE, "preserve")
            t_el.text = ch_s
        runs_out.append(r_el)
    return runs_out


def _build_original_segment_pieces(seg: RichSegment, fallback_rpr: Optional[ET.Element]) -> List[Tuple[Any, ...]]:
    """Convert an unchanged `RichSegment` into exact `pieces` preserving per-char `rPr` and `FootnoteAtom`s."""
    s = seg.clean_text
    fn_by_off: Dict[int, List[FootnoteAtom]] = defaultdict(list)
    for fa in seg.footnotes:
        fn_by_off[max(0, min(len(s), fa.offset))].append(fa)

    pieces: List[Tuple[Any, ...]] = []
    cur_chars: List[str] = []
    cur_rpr: Optional[ET.Element] = None
    cur_sig: Optional[bytes] = None

    def _flush() -> None:
        nonlocal cur_chars, cur_rpr, cur_sig
        if cur_chars:
            pieces.append(("text", "".join(cur_chars), cur_rpr, False))
            cur_chars = []
            cur_sig = None

    for idx in range(len(s) + 1):
        if idx in fn_by_off:
            _flush()
            for fa in fn_by_off[idx]:
                pieces.append(("fn", fa))
        if idx == len(s):
            break
        rpr_i = seg.char_rprs[idx] if idx < len(seg.char_rprs) else fallback_rpr
        sig_i = ET.tostring(rpr_i, encoding="utf-8") if rpr_i is not None else b""
        if cur_chars and sig_i == cur_sig:
            cur_chars.append(s[idx])
        else:
            _flush()
            cur_chars = [s[idx]]
            cur_rpr = rpr_i
            cur_sig = sig_i
    _flush()
    return pieces


def _surgically_replace_paragraph_runs(
    p_el: ET.Element,
    qp: BookParagraphQuote,
    seg_plans: Sequence[RenderedSegmentPlan],
    highlight_mode: bool,
) -> None:
    """
    Surgically replace runs inside `p_el` while keeping `<w:pPr>`, bookmarks, inline `[…]` separators,
    per-run `<w:rPr>`, and superscript `<w:r>` footnote elements (`[1]`, `[2]`, `[а]`) 100% intact.
    """
    ppr = p_el.find(f"{W}pPr")
    ppr_copy = copy.deepcopy(ppr) if ppr is not None else None
    leading_bookmarks = [
        copy.deepcopy(ch)
        for ch in p_el
        if _local_name(ch.tag) in ("bookmarkStart", "bookmarkEnd")
    ]

    p_el.clear()
    if ppr_copy is not None:
        p_el.append(ppr_copy)
    for bm in leading_bookmarks:
        if _local_name(bm.tag) == "bookmarkStart":
            p_el.append(bm)

    for s_idx, seg in enumerate(qp.segments):
        plan = seg_plans[s_idx]
        use_pieces = plan.pieces if plan.updated else _build_original_segment_pieces(seg, qp.base_rpr)
        for piece in use_pieces:
            if piece[0] == "fn":
                fn_atom: FootnoteAtom = piece[1]
                p_el.append(copy.deepcopy(fn_atom.run_el))
            else:
                _, txt_s, rpr_el, is_hl = piece
                for r_node in _make_text_runs_from_str(
                    txt_s,
                    rpr_el if rpr_el is not None else qp.base_rpr,
                    highlight_yellow=bool(highlight_mode and is_hl),
                ):
                    p_el.append(r_node)

        if s_idx < len(qp.separators):
            sep_txt, sep_rpr = qp.separators[s_idx]
            for r_node in _make_text_runs_from_str(
                sep_txt,
                sep_rpr if sep_rpr is not None else qp.base_rpr,
                highlight_yellow=False,
            ):
                p_el.append(r_node)

    for bm in leading_bookmarks:
        if _local_name(bm.tag) == "bookmarkEnd":
            p_el.append(bm)


def _serialize_doc_xml(doc_root: ET.Element) -> bytes:
    if docx_xml_utils is not None and hasattr(docx_xml_utils, "serialize_document_xml_with_standard_ns"):
        return docx_xml_utils.serialize_document_xml_with_standard_ns(doc_root)
    ET.register_namespace("w", W_URI)
    ET.register_namespace("r", R_URI)
    return ET.tostring(doc_root, encoding="utf-8", xml_declaration=True)


def _write_docx_members(out_path: Path, members: Dict[str, bytes], doc_xml_bytes: bytes) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for mname, mbytes in members.items():
            if mname == "word/document.xml":
                zout.writestr(mname, doc_xml_bytes)
            else:
                zout.writestr(mname, mbytes)
    return out_path


# ---------------------------------------------------------------------------
# Sentence-Level Diff Extractor (`改前改后句子对照表`)
# ---------------------------------------------------------------------------

def _format_segment_with_footnotes_visible(seg: RichSegment) -> str:
    """Re-insert visible local footnote markers (`[1]`, `[2]`, `[а]`) into `seg.clean_text` for readable reports."""
    if not seg.footnotes:
        return seg.clean_text
    s = seg.clean_text
    fn_by_off: Dict[int, List[str]] = defaultdict(list)
    for fa in seg.footnotes:
        fn_by_off[max(0, min(len(s), fa.offset))].append(fa.marker_text)
    out: List[str] = []
    for i in range(len(s) + 1):
        if i in fn_by_off:
            out.extend(fn_by_off[i])
        if i < len(s):
            out.append(s[i])
    return "".join(out)


def _format_pieces_with_footnotes_visible(pieces: Sequence[Tuple[Any, ...]]) -> str:
    out: List[str] = []
    for p in pieces:
        if p[0] == "fn":
            out.append(p[1].marker_text)
        else:
            out.append(p[1])
    return "".join(out)


def _split_sentences_multilingual(text: str) -> List[str]:
    """
    Split paragraph text into individual sentences without breaking abbreviations (`Т.1`, `гл. 4`, `Mr.`, etc.).
    """
    s = _norm_ws_only(text)
    if not s:
        return []
    sents: List[str] = []
    n = len(s)
    start = 0
    i = 0
    while i < n:
        ch = s[i]
        if ch in _SENT_END_PUNCT_CHARS:
            # Consume consecutive punctuation (`...`, `?!`)
            j = i + 1
            while j < n and s[j] in _SENT_END_PUNCT_CHARS:
                j += 1
            # Consume optional inline footnote `[1]` and closing quotes/brackets
            while j < n:
                m_fn = _INLINE_FN_TEXT_RE.match(s, j)
                if m_fn:
                    j = m_fn.end()
                    continue
                if s[j] in _CLOSING_QUOTE_BRACKET_CHARS:
                    j += 1
                    continue
                break

            # Check abbreviation right before `i` when `ch == '.'`
            is_abbrev = False
            if ch == "." and j - i == 1:
                m_prev = re.search(r"([^\W\d_]+(?:\.[^\W\d_]+)*)$", s[start:i], flags=re.UNICODE)
                if m_prev:
                    prev_w = m_prev.group(1)
                    if prev_w.lower() in _ABBREV_LOW_SET or (len(prev_w) == 1 and prev_w.isupper()):
                        is_abbrev = True
                # Also `Т.1` / `3.3` (no space after dot, digit follows)
                if j < n and not s[j].isspace() and ch not in "。！？":
                    is_abbrev = True

            if not is_abbrev and (j == n or s[j].isspace() or ch in "。！？"):
                sent = s[start:j].strip()
                if sent:
                    sents.append(sent)
                while j < n and s[j].isspace():
                    j += 1
                start = j
                i = j
                continue
        i += 1

    if start < n:
        tail = s[start:].strip()
        if tail:
            sents.append(tail)
    return sents


def _extract_sentence_diff_pairs(before_seg: str, after_seg: str) -> List[Tuple[str, str]]:
    sb = _split_sentences_multilingual(before_seg)
    sa = _split_sentences_multilingual(after_seg)
    if not sb and not sa:
        return []
    sm = difflib.SequenceMatcher(None, sb, sa, autojunk=False)
    pairs: List[Tuple[str, str]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        if tag == "replace" and (i2 - i1) == (j2 - j1):
            for off in range(i2 - i1):
                if sb[i1 + off] != sa[j1 + off]:
                    pairs.append((sb[i1 + off], sa[j1 + off]))
        else:
            b_join = " ".join(sb[i1:i2]).strip()
            a_join = " ".join(sa[j1:j2]).strip()
            if b_join != a_join:
                pairs.append((b_join, a_join))
    return pairs


# ---------------------------------------------------------------------------
# Pure-Stdlib Multi-Sheet OOXML `.xlsx` & `.csv` Writers
# ---------------------------------------------------------------------------

def _xml_escape_cell(text: str) -> str:
    cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text or ""))
    return (
        cleaned.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _col_letter_1based(col_idx_1based: int) -> str:
    res = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _build_sheet_xml_bytes(
    rows_with_style: Sequence[Tuple[Sequence[str], int]],
    col_widths: Sequence[float],
    freeze_top_row: bool = True,
) -> bytes:
    """
    `style_id`:
      - `1`: styled header row (bold, `#E2E8F0` slate fill, centered vertically, wrapText)
      - `2`: highlight/section banner row (bold, `#DBEAFE` soft blue fill, wrapText)
      - `0`: body data row (top-aligned, wrapText=1, thin borders)
    """
    parts: List[str] = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    ]
    if freeze_top_row:
        parts.append(
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            "</sheetView></sheetViews>"
        )
    if col_widths:
        parts.append("<cols>")
        for idx, w in enumerate(col_widths, start=1):
            parts.append(f'<col min="{idx}" max="{idx}" width="{w}" customWidth="1"/>')
        parts.append("</cols>")
    parts.append("<sheetData>")

    for r_i, (cells, st_id) in enumerate(rows_with_style, start=1):
        parts.append(f'<row r="{r_i}">')
        for c_i, val in enumerate(cells, start=1):
            c_ref = f"{_col_letter_1based(c_i)}{r_i}"
            esc = _xml_escape_cell(val)
            parts.append(
                f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>'
            )
        parts.append("</row>")

    parts.append("</sheetData></worksheet>")
    return "".join(parts).encode("utf-8")


def _write_multi_sheet_xlsx(
    xlsx_path: Path,
    sheets: Sequence[Tuple[str, Sequence[Tuple[Sequence[str], int]], Sequence[float]]],
) -> Path:
    """
    Write a valid, styled OOXML `.xlsx` workbook with arbitrary sheets:
    `sheets = [(sheet_title, rows_with_style, col_widths), ...]`.
    """
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    ct_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    wb_sheets_xml: List[str] = []
    wb_rels_xml: List[str] = []
    sheet_payloads: List[Tuple[str, bytes]] = []

    for idx, (sh_name, rows_st, widths) in enumerate(sheets, start=1):
        safe_sh = _xml_escape_cell(re.sub(r"[:\\/?*\[\]]", "_", sh_name)[:31] or f"Sheet{idx}")
        ct_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        wb_sheets_xml.append(f'<sheet name="{safe_sh}" sheetId="{idx}" r:id="rId{idx}"/>')
        wb_rels_xml.append(
            f'<Relationship Id="rId{idx}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
        sheet_payloads.append((
            f"xl/worksheets/sheet{idx}.xml",
            _build_sheet_xml_bytes(rows_st, widths, freeze_top_row=True),
        ))

    styles_rid = f"rId{len(sheets) + 1}"
    wb_rels_xml.append(
        f'<Relationship Id="{styles_rid}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )

    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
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
        "<sheets>"
        + "".join(wb_sheets_xml)
        + "</sheets></workbook>"
    ).encode("utf-8")

    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(wb_rels_xml)
        + "</Relationships>"
    ).encode("utf-8")

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="10.5"/><name val="Microsoft YaHei"/></font>'
        '<font><b/><sz val="10.5"/><name val="Microsoft YaHei"/></font>'
        "</fonts>"
        '<fills count="4">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>'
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
                for mname, mbytes in sheet_payloads:
                    zf.writestr(mname, mbytes)
            return target_p
        except PermissionError:
            target_p = xlsx_path.with_name(f"{xlsx_path.stem}_新{attempt if attempt > 1 else ''}{xlsx_path.suffix}")
    raise PermissionError(f"无法写入 Excel 文件（可能已在 Excel 中打开）：{xlsx_path}")


def _write_csv_utf8_bom(csv_path: Path, rows: Sequence[Sequence[str]]) -> Path:
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    target_p = csv_path
    for attempt in range(1, 20):
        try:
            with open(target_p, "w", encoding="utf-8-sig", newline="") as fp:
                writer = csv.writer(fp)
                writer.writerows(rows)
            return target_p
        except PermissionError:
            target_p = csv_path.with_name(f"{csv_path.stem}_新{attempt if attempt > 1 else ''}{csv_path.suffix}")
    raise PermissionError(f"无法写入 CSV 文件：{csv_path}")


# ---------------------------------------------------------------------------
# Closed-Loop Self-Check (`_run_closed_loop_self_check`)
# ---------------------------------------------------------------------------

def _run_closed_loop_self_check(
    book_files: Sequence[Path],
    updated_books_dir: Path,
    per_book_plans: Sequence[Tuple[List[BookParagraphQuote], List[List[RenderedSegmentPlan]], Dict[int, str]]],
    corpus_index: _FastParagraphIndex,
) -> Tuple[bool, List[Dict[str, Any]]]:
    """
    Re-open every generated `.docx` in `更新后单语稿/` and verify:
      1. Every non-conflict updated quote segment equals its expected merged text.
      2. Every untouched quote segment equals its original text AND preserved all superscript footnote markers.
      3. Every footnote explanation paragraph (`sz <= 21`, `jc != 'right'`) is 100% untouched.
      4. Every non-conflict updated segment aligns with the latest corpus (exact substring or modulo preserved book edits).
    """
    all_passed = True
    details: List[Dict[str, Any]] = []

    for b_idx, orig_path in enumerate(book_files):
        gen_path = updated_books_dir / orig_path.name
        orig_quotes, plans_2d, orig_fn_notes = per_book_plans[b_idx]
        if not gen_path.is_file():
            all_passed = False
            details.append({
                "book_name": orig_path.name,
                "passed": False,
                "checked_segments": 0,
                "updated_verified": 0,
                "message": "未找到导出的更新后单语稿文件",
            })
            continue

        _m_gen, gen_root, _q_gen, gen_fn_notes = _extract_book_quotes(b_idx, gen_path)
        body_gen = gen_root.find(f"{W}body")
        p_gen_list = body_gen.findall(f"{W}p") if body_gen is not None else []

        mismatches: List[str] = []

        # 1. Verify footnote explanation lines untouched
        if orig_fn_notes != gen_fn_notes:
            mismatches.append(f"页下注解释行发生意外变动（原 {len(orig_fn_notes)} 行 vs 新 {len(gen_fn_notes)} 行）")

        checked_segs = 0
        updated_verified = 0

        for q_i, qp in enumerate(orig_quotes):
            if qp.para_idx >= len(p_gen_list):
                mismatches.append(f"P{qp.para_idx} 段落索引越界")
                continue
            p_after = p_gen_list[qp.para_idx]
            _, after_segs, after_seps = _parse_paragraph_rich_segments(p_after)

            if len(after_seps) != len(qp.separators):
                mismatches.append(f"P{qp.para_idx} 段内 […] 省略号数量变化（原 {len(qp.separators)} vs 新 {len(after_seps)}）")
            if len(after_segs) != len(qp.segments):
                mismatches.append(f"P{qp.para_idx} 切分片段数不一致（原 {len(qp.segments)} vs 新 {len(after_segs)}）")
                continue

            for s_i, orig_seg in enumerate(qp.segments):
                plan = plans_2d[q_i][s_i]
                gen_seg = after_segs[s_i]
                if orig_seg.clean_text.strip():
                    checked_segs += 1

                # Verify local superscript footnote markers (`[1]`, `[2]`, `[а]`) preserved 100%!
                orig_fn_texts = [fa.marker_text for fa in orig_seg.footnotes]
                gen_fn_texts = [fa.marker_text for fa in gen_seg.footnotes]
                if orig_fn_texts != gen_fn_texts:
                    mismatches.append(
                        f"P{qp.para_idx} 上标页下注编号变化：{orig_fn_texts} -> {gen_fn_texts}"
                    )

                expected_txt = plan.merged_clean_text if plan.updated else orig_seg.clean_text
                if _norm_ws_only(gen_seg.clean_text) != _norm_ws_only(expected_txt):
                    mismatches.append(f"P{qp.para_idx} 导出文本与合并预期不一致")
                    continue

                if plan.updated and plan.manual_review_item is None:
                    updated_verified += 1
                    _, conf = corpus_index.find_best(_norm_compare_text(gen_seg.clean_text))
                    if conf < 0.75:
                        mismatches.append(f"P{qp.para_idx} 更新后文本与最新总库对齐度偏低 ({conf:.2f})")

        passed = (len(mismatches) == 0)
        if not passed:
            all_passed = False
        details.append({
            "book_name": orig_path.name,
            "passed": passed,
            "checked_segments": checked_segs,
            "updated_verified": updated_verified,
            "message": (
                f"✅ 100% 闭环一致（核验引文 {checked_segs} 处，更新核验 {updated_verified} 处，页下注与 […] 100% 完好）"
                if passed
                else f"⚠️ 发现 {len(mismatches)} 处异常：{'；'.join(mismatches[:3])}"
            ),
        })

    return all_passed, details


# ---------------------------------------------------------------------------
# Main End-to-End Pipeline (`run_book_update_pipeline`)
# ---------------------------------------------------------------------------

def _resolve_book_docx_files(book_inputs: Sequence[Union[str, Path]]) -> List[Path]:
    files: List[Path] = []
    seen: Set[str] = set()
    for item in book_inputs:
        if item is None:
            continue
        p = Path(item).resolve()
        if p.is_dir():
            cands = sorted(x for x in p.glob("*.docx") if not x.name.startswith(("~$", ".")))
            if not cands:
                cands = [
                    x for x in sorted(p.rglob("*.docx"))
                    if not x.name.startswith(("~$", "."))
                    and not any(k in str(x.relative_to(p)) for k in _SKIP_DIR_KEYWORDS)
                ]
            for fp in cands:
                key = os.path.normcase(str(fp.resolve()))
                if key not in seen:
                    seen.add(key)
                    files.append(fp.resolve())
        elif p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"):
            key = os.path.normcase(str(p))
            if key not in seen:
                seen.add(key)
                files.append(p)
    return files


def _auto_select_baseline_group(
    groups: Sequence[Dict[str, Any]],
    sheet_rows: Sequence[Sequence[str]],
    sample_segments: Sequence[str],
    book_files: Sequence[Path],
) -> Dict[str, Any]:
    if len(groups) == 1:
        return groups[0]

    # Collect MMDD date hints from book filenames (e.g. `_20261123.docx` -> `'1123'`)
    fn_dates: Set[str] = set()
    for fp in book_files:
        for m8 in re.findall(r"20\d{2}(\d{4})", fp.stem):
            fn_dates.add(m8)
        for m4 in re.findall(r"(?<!\d)(\d{4})(?!\d)", fp.stem):
            fn_dates.add(m4)

    best_grp = groups[0]
    best_key: Tuple[int, int, int] = (-1, -1, 0)
    data_rows = sheet_rows[1:]

    for idx_g, grp in enumerate(groups):
        tc = int(grp["tgt_col"])
        col_norms = [_norm_compare_text(r[tc]) for r in data_rows if tc < len(r) and r[tc].strip()]
        hits = 0
        for seg_n in sample_segments:
            if any(seg_n in cn for cn in col_norms):
                hits += 1
        lbl = str(grp.get("label") or "").strip()
        date_bonus = 1 if lbl in fn_dates else 0
        cand_key = (hits, date_bonus, -idx_g)
        if cand_key > best_key:
            best_key = cand_key
            best_grp = grp

    return best_grp


def run_book_update_pipeline(
    *,
    book_inputs: Sequence[Union[str, Path]],
    corpus_dir: Union[str, Path],
    output_dir: Union[str, Path],
    baseline_table_path: Optional[Union[str, Path]] = None,
    baseline_group_label: str = "auto",
    date_suffix: str = "",
    export_highlight_copy: bool = True,
    export_baseline_snapshot: bool = True,
    enable_ai_conflict_assist: bool = False,
    api_key_pool: Any = None,
    model_name: str = "gemini-2.5-flash",
    lang: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    End-to-end single-language book update pipeline against the latest trilingual corpus.
    """
    t0 = time.perf_counter()
    _ = lang  # optional language code hint accepted for UI compatibility

    def _log(msg: str) -> None:
        if log_fn is not None:
            log_fn(msg)

    def _prog(pct: float, stage: str) -> None:
        if progress_fn is not None:
            progress_fn(pct, stage)

    book_files = _resolve_book_docx_files(book_inputs)
    if not book_files:
        raise ValueError("未找到任何待更新的单语书 .docx 文档，请检查输入路径。")

    corp_p = Path(corpus_dir).resolve()
    if not corp_p.is_dir():
        raise FileNotFoundError(f"最新三语总库目录不存在：{corp_p}")

    out_p = Path(output_dir).resolve()
    updated_books_dir = out_p / "更新后单语稿"
    highlight_books_dir = out_p / "更新黄底审阅稿"

    # Protect original book files from ever being overwritten
    for bf in book_files:
        bf_parent = os.path.normcase(str(bf.parent.resolve()))
        if bf_parent in (
            os.path.normcase(str(out_p)),
            os.path.normcase(str(updated_books_dir)),
            os.path.normcase(str(highlight_books_dir)),
        ):
            raise ValueError(f"为保护原书安全，输出目录不能与待更新单语书所在文件夹相同：{bf.parent}")

    out_p.mkdir(parents=True, exist_ok=True)
    updated_books_dir.mkdir(parents=True, exist_ok=True)
    if export_highlight_copy:
        highlight_books_dir.mkdir(parents=True, exist_ok=True)

    raw_dt = re.sub(r"[^\w\-]", "", (date_suffix or "").strip())[:16]
    eff_date = raw_dt or datetime.now().strftime("%Y%m%d")
    snap_mmdd = eff_date[4:8] if re.fullmatch(r"20\d{6}", eff_date) else eff_date

    # 1. Load latest trilingual corpus & build inverted index
    _prog(8.0, "正在并发读取最新三语总库并构建倒排索引...")
    corpus_rows, zh_map, en_map = _load_trilingual_corpus(corp_p, log_fn=_log)
    corpus_index = _FastParagraphIndex(
        [cr.tgt_norm for cr in corpus_rows],
        [cr.words_low for cr in corpus_rows],
    )
    zh_index = _FastParagraphIndex(
        [cr.zh_norm for cr in corpus_rows],
        [_extract_words_lower(cr.zh_norm) for cr in corpus_rows],
    )

    # 2. Extract all God's-words quote paragraphs & segments across all single-language books
    _prog(22.0, f"正在解析 {len(book_files)} 册单语书的神话引文段落与上标页下注...")
    parsed_books: List[Tuple[Path, Dict[str, bytes], ET.Element, List[BookParagraphQuote], Dict[int, str]]] = []
    total_quotes_scanned = 0
    sample_seg_norms: List[str] = []

    for b_idx, bf in enumerate(book_files):
        members, doc_root, q_paras, fn_notes = _extract_book_quotes(
            b_idx,
            bf,
            known_match_probe=corpus_index.has_any_match,
        )
        seg_cnt = sum(1 for qp in q_paras for s in qp.segments if s.clean_text.strip())
        total_quotes_scanned += seg_cnt
        for qp in q_paras:
            for s in qp.segments:
                if len(sample_seg_norms) < 160:
                    ns = _norm_compare_text(s.clean_text)
                    if len(ns) >= 25:
                        sample_seg_norms.append(ns)
        parsed_books.append((bf, members, doc_root, q_paras, fn_notes))
        _log(f"  📖 [{b_idx + 1}/{len(book_files)}] {bf.name}：识别神话引文段落 {len(q_paras)} 段（{seg_cnt} 处连续引文片段）")

    has_baseline = bool(baseline_table_path and str(baseline_table_path).strip())
    mode_name = "baseline_three_way" if has_baseline else "direct_corpus"
    selected_baseline_label = ""

    exact_unchanged_count = 0
    changed_corpus_paras_count = 0
    outside_excerpt_skipped_count = 0
    updated_quotes_count = 0
    preserved_book_edits_count = 0
    manual_review_items: List[Dict[str, Any]] = []
    raw_sentence_diffs: List[Dict[str, Any]] = []

    # Track per-book plans for surgical DOCX writing & closed-loop self-check
    per_book_plans: List[Tuple[List[BookParagraphQuote], List[List[RenderedSegmentPlan]], Dict[int, str]]] = []

    # Track paragraph summary rows (`涉及改点段落汇总表`) and baseline snapshot data
    para_summary_records: List[Dict[str, Any]] = []
    baseline_raw_rows: List[List[str]] = []
    baseline_entries: List[BaselineEntry] = []
    baseline_groups: List[Dict[str, Any]] = []

    if mode_name == "baseline_three_way":
        base_p = Path(baseline_table_path).resolve()  # type: ignore[arg-type]
        _prog(35.0, f"正在读取《神话段落检查底表》：{base_p.name}...")
        baseline_raw_rows = _read_table_rows_any(base_p)
        baseline_groups = _detect_groups_from_rows(baseline_raw_rows)
        if not baseline_groups:
            raise ValueError(f"无法在检查底表第 1 行识别到有效的三语版本列组：{base_p.name}")

        want_lbl = (baseline_group_label or "auto").strip()
        chosen_grp: Optional[Dict[str, Any]] = None
        if want_lbl.lower() != "auto":
            chosen_grp = next((g for g in baseline_groups if str(g["label"]).strip() == want_lbl), None)
        if chosen_grp is None:
            chosen_grp = _auto_select_baseline_group(
                baseline_groups,
                baseline_raw_rows,
                sample_seg_norms,
                book_files,
            )
        selected_baseline_label = str(chosen_grp["label"])
        zc, ec, tc = int(chosen_grp["zh_col"]), int(chosen_grp["en_col"]), int(chosen_grp["tgt_col"])
        _log(f"🎯 底表基准版本列已选定：【{selected_baseline_label}】（第 {zc + 1}-{tc + 1} 列）")

        # Match every baseline row to latest trilingual corpus
        _prog(44.0, "正在将检查底表全部段落与最新三语总库对齐比对...")
        header_has_cjk_data = (
            len(baseline_groups) == 1
            and baseline_groups[0]["label"] == "默认列(1-3)"
            and _CJK_RE.search(str(baseline_raw_rows[0][0] if baseline_raw_rows and baseline_raw_rows[0] else ""))
        )
        data_start_r = 0 if header_has_cjk_data else 1

        for r_idx, row in enumerate(baseline_raw_rows[data_start_r:]):
            oz = str(row[zc] if zc < len(row) else "")
            oe = str(row[ec] if ec < len(row) else "")
            ot = str(row[tc] if tc < len(row) else "")
            ozn = _norm_compare_text(oz)
            oen = _norm_compare_text(oe)
            otn = _norm_compare_text(ot)
            w_low = _extract_words_lower(otn)

            hit = zh_map.get(ozn) if ozn else None
            if hit is None and oen:
                hit = en_map.get(oen)
            if hit is None and ozn:
                z_best_i, z_sc = zh_index.find_best(ozn)
                if z_best_i >= 0 and z_sc >= 0.90:
                    hit = corpus_rows[z_best_i]

            be = BaselineEntry(
                row_idx=r_idx,
                sheet_row_num=r_idx + data_start_r + 1,
                old_zh=oz,
                old_en=oe,
                old_tgt=ot,
                old_zh_norm=ozn,
                old_en_norm=oen,
                old_tgt_norm=otn,
                words_low=w_low,
                word_set=set(w_low),
            )
            if hit is not None:
                be.matched_corpus = True
                be.latest_zh = hit.zh
                be.latest_en = hit.en
                be.latest_tgt = hit.tgt
                be.latest_tgt_norm = hit.tgt_norm
                be.src_file = hit.src_file
                be.changed = bool(otn and hit.tgt_norm and otn != hit.tgt_norm)
            else:
                be.latest_zh = oz
                be.latest_en = oe
                be.latest_tgt = ot
                be.latest_tgt_norm = otn
                be.changed = False
            baseline_entries.append(be)

        changed_corpus_paras_count = sum(1 for be in baseline_entries if be.changed)
        _log(
            f"🔍 底表共 {len(baseline_entries)} 段：总库完全未改 {len(baseline_entries) - changed_corpus_paras_count} 段"
            f"（将 100% 原样保留），总库外文实质改动 {changed_corpus_paras_count} 段。"
        )

        base_index = _FastParagraphIndex(
            [be.old_tgt_norm for be in baseline_entries],
            [be.words_low for be in baseline_entries],
        )
        # Cache tokenized `(old_tokens, new_tokens)` only for the changed baseline rows!
        changed_tok_cache: Dict[int, Tuple[List[MergeToken], List[MergeToken]]] = {}
        for be in baseline_entries:
            if be.changed:
                changed_tok_cache[be.row_idx] = (
                    _tokenize_plain_with_footnotes(be.old_tgt),
                    _tokenize_plain_with_footnotes(be.latest_tgt),
                )

        # Track references to changed baseline rows across books for `涉及改点段落汇总表`
        ref_books_by_row: Dict[int, Counter[str]] = defaultdict(Counter)
        row_in_slice_updated: Set[int] = set()
        row_in_slice_conflict: Set[int] = set()

        # 3A. Merge every book segment in Mode A
        for b_idx, (bf, _members, _root, q_paras, fn_notes) in enumerate(parsed_books):
            pct = 52.0 + (b_idx / max(1, len(parsed_books))) * 22.0
            _prog(pct, f"正在三路合并第 {b_idx + 1}/{len(parsed_books)} 册：{bf.name}...")
            book_short = bf.stem
            book_plans_2d: List[List[RenderedSegmentPlan]] = []

            for qp in q_paras:
                seg_plans_for_p: List[RenderedSegmentPlan] = []
                for seg in qp.segments:
                    if not seg.clean_text.strip():
                        seg_plans_for_p.append(RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text))
                        continue

                    ns = _norm_compare_text(seg.clean_text)
                    best_ri, conf = base_index.find_best(ns)
                    if best_ri < 0 or conf < 0.60:
                        # Fallback check directly against latest corpus in case a quote wasn't in the baseline sheet
                        c_ri, c_conf = corpus_index.find_best(ns)
                        if c_ri >= 0 and c_conf == 1.0:
                            exact_unchanged_count += 1
                            seg_plans_for_p.append(RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text))
                            continue
                        m_item = {
                            "book_name": bf.name,
                            "para_idx": qp.para_idx,
                            "citation": qp.citation_text,
                            "book_snippet": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                            "old_snippet": "（未在检查底表中匹配到高置信度段落）",
                            "new_snippet": "",
                            "suggested_text": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                            "reason": "未在《神话段落检查底表》中匹配到对应段落，已原样保留并请人工核查",
                        }
                        manual_review_items.append(m_item)
                        seg_plans_for_p.append(RenderedSegmentPlan(
                            updated=False,
                            merged_clean_text=seg.clean_text,
                            manual_review_item=m_item,
                        ))
                        continue

                    be = baseline_entries[best_ri]
                    if not be.changed:
                        # CRITICAL GUARANTEE: Unchanged corpus paragraph -> DO NOTHING, 0 false diffs!
                        exact_unchanged_count += 1
                        seg_plans_for_p.append(RenderedSegmentPlan(
                            updated=False,
                            merged_clean_text=seg.clean_text,
                            matched_ref_id=best_ri,
                        ))
                        continue

                    ref_books_by_row[best_ri][book_short] += 1
                    old_toks, new_toks = changed_tok_cache[best_ri]
                    bk_toks = _tokenize_rich_segment(seg, fallback_rpr=qp.base_rpr)
                    s0, s1 = _locate_excerpt_slice_in_tokens(old_toks, bk_toks)
                    n0, n1 = _project_slice_to_new_tokens(old_toks, new_toks, s0, s1)
                    old_slice = old_toks[s0:s1]
                    new_slice = new_toks[n0:n1]

                    if [t.core for t in old_slice] == [t.core for t in new_slice]:
                        outside_excerpt_skipped_count += 1
                        seg_plans_for_p.append(RenderedSegmentPlan(
                            updated=False,
                            merged_clean_text=seg.clean_text,
                            matched_ref_id=best_ri,
                            outside_excerpt_skipped=True,
                        ))
                        continue

                    plan = _three_way_merge_segment(
                        seg=seg,
                        base_rpr=qp.base_rpr,
                        old_slice=old_slice,
                        new_slice=new_slice,
                        book_meta=(bf.name, qp.para_idx, qp.citation_text),
                        enable_ai_conflict_assist=enable_ai_conflict_assist,
                        api_key_pool=api_key_pool,
                        model_name=model_name,
                        log_fn=_log,
                    )
                    plan.matched_ref_id = best_ri
                    preserved_book_edits_count += plan.preserved_edits_count

                    if plan.manual_review_item is not None:
                        manual_review_items.append(plan.manual_review_item)
                        row_in_slice_conflict.add(best_ri)

                    if plan.updated:
                        updated_quotes_count += 1
                        row_in_slice_updated.add(best_ri)
                        vis_before = _format_segment_with_footnotes_visible(seg)
                        vis_after = _format_pieces_with_footnotes_visible(plan.pieces)
                        sent_pairs = _extract_sentence_diff_pairs(vis_before, vis_after)
                        status_lbl = "AI融合(待复核)" if plan.manual_review_item else "已自动同步"
                        rem_parts: List[str] = [f"底表第{be.sheet_row_num}行"]
                        if plan.preserved_edits_count > 0:
                            rem_parts.append(f"已保留原书局部微调 {plan.preserved_edits_count} 处")
                        if seg.footnotes:
                            rem_parts.append("已保留原书上标页下注")
                        for sb_s, sa_s in sent_pairs:
                            raw_sentence_diffs.append({
                                "book_name": bf.name,
                                "para_label": f"P{qp.para_idx}",
                                "citation": qp.citation_text,
                                "before_sent": sb_s,
                                "after_sent": sa_s,
                                "status": status_lbl,
                                "remark": "；".join(rem_parts),
                            })
                    else:
                        if plan.manual_review_item is None:
                            exact_unchanged_count += 1

                    seg_plans_for_p.append(plan)
                book_plans_2d.append(seg_plans_for_p)
            per_book_plans.append((q_paras, book_plans_2d, fn_notes))

        # Build `涉及改点段落汇总表` rows for all changed baseline paragraphs (referenced or in baseline)
        for be in baseline_entries:
            if not be.changed:
                continue
            ref_counter = ref_books_by_row.get(be.row_idx)
            if not ref_counter:
                continue
            ref_desc = "；".join(f"{bk} ({cnt}次)" for bk, cnt in ref_counter.items())
            if be.row_idx in row_in_slice_updated:
                scope_desc = "是（已同步更新单语稿截取片段）"
            elif be.row_idx in row_in_slice_conflict:
                scope_desc = "是（涉及重叠冲突，已列入人工复核清单）"
            else:
                scope_desc = "总库他处有改，本处截取范围未涉及（无需修改）"
            para_summary_records.append({
                "sheet_row": f"第 {be.sheet_row_num} 行",
                "src_file": be.src_file or "总库匹配",
                "ref_desc": ref_desc,
                "scope_desc": scope_desc,
                "zh": be.latest_zh or be.old_zh,
                "en": be.latest_en or be.old_en,
                "old_tgt": be.old_tgt,
                "new_tgt": be.latest_tgt,
            })

    else:
        # 3B. Mode B (`direct_corpus` — no baseline check sheet provided)
        _log("🧭 当前未提供历史《神话段落检查底表》，已启用「无底表总库直连倒排检索模式」。")
        corp_tok_cache: Dict[int, List[MergeToken]] = {}
        matched_corpus_order: List[int] = []
        matched_corpus_seen: Set[int] = set()
        ref_books_by_cid: Dict[int, Counter[str]] = defaultdict(Counter)
        changed_cids: Set[int] = set()
        conflict_cids: Set[int] = set()

        for b_idx, (bf, _members, _root, q_paras, fn_notes) in enumerate(parsed_books):
            pct = 40.0 + (b_idx / max(1, len(parsed_books))) * 34.0
            _prog(pct, f"正在直连三语总库检索合并第 {b_idx + 1}/{len(parsed_books)} 册：{bf.name}...")
            book_short = bf.stem
            book_plans_2d = []

            for qp in q_paras:
                seg_plans_for_p = []
                for seg in qp.segments:
                    if not seg.clean_text.strip():
                        seg_plans_for_p.append(RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text))
                        continue

                    ns = _norm_compare_text(seg.clean_text)
                    exact_hits = corpus_index.find_exact_substring_hits(ns)
                    if exact_hits:
                        cid = exact_hits[0]
                        if cid not in matched_corpus_seen:
                            matched_corpus_seen.add(cid)
                            matched_corpus_order.append(cid)
                        ref_books_by_cid[cid][book_short] += 1
                        exact_unchanged_count += 1
                        seg_plans_for_p.append(RenderedSegmentPlan(
                            updated=False,
                            merged_clean_text=seg.clean_text,
                            matched_ref_id=cid,
                        ))
                        continue

                    cid, conf = corpus_index.find_best(ns)
                    if cid < 0 or conf < 0.58:
                        m_item = {
                            "book_name": bf.name,
                            "para_idx": qp.para_idx,
                            "citation": qp.citation_text,
                            "book_snippet": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                            "old_snippet": "（无检查底表）",
                            "new_snippet": "",
                            "suggested_text": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                            "reason": "无底表模式：未在最新三语总库中检索到高置信度对应段落，已原样保留并请人工核查",
                        }
                        manual_review_items.append(m_item)
                        seg_plans_for_p.append(RenderedSegmentPlan(
                            updated=False,
                            merged_clean_text=seg.clean_text,
                            manual_review_item=m_item,
                        ))
                        continue

                    if cid not in matched_corpus_seen:
                        matched_corpus_seen.add(cid)
                        matched_corpus_order.append(cid)
                    ref_books_by_cid[cid][book_short] += 1

                    if cid not in corp_tok_cache:
                        corp_tok_cache[cid] = _tokenize_plain_with_footnotes(corpus_rows[cid].tgt)
                    c_toks = corp_tok_cache[cid]
                    b_toks = _tokenize_rich_segment(seg, fallback_rpr=qp.base_rpr)
                    c0, c1 = _locate_excerpt_slice_in_tokens(c_toks, b_toks)
                    c_slice = c_toks[c0:c1]

                    plan = _direct_corpus_merge_segment(
                        seg=seg,
                        base_rpr=qp.base_rpr,
                        corp_slice=c_slice,
                        book_meta=(bf.name, qp.para_idx, qp.citation_text),
                    )
                    plan.matched_ref_id = cid
                    preserved_book_edits_count += plan.preserved_edits_count

                    if plan.manual_review_item is not None:
                        manual_review_items.append(plan.manual_review_item)
                        conflict_cids.add(cid)

                    if plan.updated:
                        updated_quotes_count += 1
                        changed_cids.add(cid)
                        vis_before = _format_segment_with_footnotes_visible(seg)
                        vis_after = _format_pieces_with_footnotes_visible(plan.pieces)
                        sent_pairs = _extract_sentence_diff_pairs(vis_before, vis_after)
                        rem_parts = ["无底表直连更新"]
                        if plan.preserved_edits_count > 0:
                            rem_parts.append(f"已保留原书局部微调 {plan.preserved_edits_count} 处")
                        if seg.footnotes:
                            rem_parts.append("已保留原书上标页下注")
                        for sb_s, sa_s in sent_pairs:
                            raw_sentence_diffs.append({
                                "book_name": bf.name,
                                "para_label": f"P{qp.para_idx}",
                                "citation": qp.citation_text,
                                "before_sent": sb_s,
                                "after_sent": sa_s,
                                "status": "已直连同步(含复核项)" if plan.manual_review_item else "已直连同步",
                                "remark": "；".join(rem_parts),
                            })
                    else:
                        if plan.manual_review_item is None:
                            exact_unchanged_count += 1

                    seg_plans_for_p.append(plan)
                book_plans_2d.append(seg_plans_for_p)
            per_book_plans.append((q_paras, book_plans_2d, fn_notes))

        all_involved_cids = [cid for cid in matched_corpus_order if cid in changed_cids or cid in conflict_cids]
        changed_corpus_paras_count = len(all_involved_cids)
        for cid in all_involved_cids:
            cr = corpus_rows[cid]
            ref_desc = "；".join(f"{bk} ({cnt}次)" for bk, cnt in ref_books_by_cid[cid].items())
            scope_desc = "是（已同步更新单语稿截取片段）" if cid in changed_cids else "是（疑似改主语已保护，待人工确认）"
            para_summary_records.append({
                "sheet_row": f"总库#{cid + 1}",
                "src_file": cr.src_file,
                "ref_desc": ref_desc,
                "scope_desc": scope_desc,
                "zh": cr.zh,
                "en": cr.en,
                "old_tgt": "（无历史底表，参见改前改后句子对照表）",
                "new_tgt": cr.tgt,
            })

        # Synthesize baseline_entries from `matched_corpus_order` so Mode B exports a complete baseline snapshot!
        for seq_i, cid in enumerate(matched_corpus_order):
            cr = corpus_rows[cid]
            baseline_entries.append(BaselineEntry(
                row_idx=seq_i,
                sheet_row_num=seq_i + 2,
                old_zh=cr.zh,
                old_en=cr.en,
                old_tgt=cr.tgt,
                old_zh_norm=cr.zh_norm,
                old_en_norm=cr.en_norm,
                old_tgt_norm=cr.tgt_norm,
                latest_zh=cr.zh,
                latest_en=cr.en,
                latest_tgt=cr.tgt,
                latest_tgt_norm=cr.tgt_norm,
                src_file=cr.src_file,
                matched_corpus=True,
                changed=False,
            ))

    # 4. Write clean updated `.docx` (`更新后单语稿/`) and optional yellow-highlighted `.docx` (`更新黄底审阅稿/`)
    _prog(78.0, "正在外科手术式写入《更新后单语稿》" + ("与《更新黄底审阅稿》..." if export_highlight_copy else "..."))
    for b_idx, (bf, members, doc_root, _q_paras_orig, _fn_notes) in enumerate(parsed_books):
        q_paras, book_plans_2d, _ = per_book_plans[b_idx]
        any_para_updated = any(
            plan.updated
            for p_plans in book_plans_2d
            for plan in p_plans
        )
        if not any_para_updated:
            # Byte-identical copy when zero segments changed in this volume!
            _write_docx_members(updated_books_dir / bf.name, members, members["word/document.xml"])
            if export_highlight_copy:
                _write_docx_members(highlight_books_dir / bf.name, members, members["word/document.xml"])
            continue

        if export_highlight_copy:
            hl_root = copy.deepcopy(doc_root)
            hl_body = hl_root.find(f"{W}body")
            hl_p_list = hl_body.findall(f"{W}p") if hl_body is not None else []
            for q_i, qp in enumerate(q_paras):
                if any(pl.updated for pl in book_plans_2d[q_i]):
                    _surgically_replace_paragraph_runs(
                        hl_p_list[qp.para_idx],
                        qp,
                        book_plans_2d[q_i],
                        highlight_mode=True,
                    )
            _write_docx_members(highlight_books_dir / bf.name, members, _serialize_doc_xml(hl_root))

        # Mutate `doc_root` for clean `更新后单语稿/`
        for q_i, qp in enumerate(q_paras):
            if any(pl.updated for pl in book_plans_2d[q_i]):
                _surgically_replace_paragraph_runs(
                    qp.p_el,
                    qp,
                    book_plans_2d[q_i],
                    highlight_mode=False,
                )
        _write_docx_members(updated_books_dir / bf.name, members, _serialize_doc_xml(doc_root))

    _log(f"📄 已导出纯净版《更新后单语稿》：{len(book_files)} 册 -> {updated_books_dir.name}/")
    if export_highlight_copy:
        _log(f"🟨 已导出审阅版《更新黄底审阅稿》：{len(book_files)} 册 -> {highlight_books_dir.name}/")

    # 5. Closed-loop re-open & verification on `更新后单语稿/*.docx`
    _prog(88.0, "正在重读导出的全部《更新后单语稿》执行 100% 闭环校验...")
    self_check_passed, self_check_details = _run_closed_loop_self_check(
        book_files=book_files,
        updated_books_dir=updated_books_dir,
        per_book_plans=per_book_plans,
        corpus_index=corpus_index,
    )
    for det in self_check_details:
        _log(f"  🔍 [{det['book_name']}] {det['message']}")

    # 6. Export Excel & CSV Reports
    _prog(94.0, "正在导出《改前改后句子对照表》《涉及改点段落汇总表》与最新《神话段落检查底表》快照...")

    # Count cross-book occurrences of each changed sentence pair
    sent_pair_freq: Counter[Tuple[str, str]] = Counter(
        (item["before_sent"], item["after_sent"]) for item in raw_sentence_diffs
    )
    updated_sentences_count = len(raw_sentence_diffs)
    manual_review_count = len(manual_review_items)

    # Workbook 1: `改前改后句子对照表_{eff_date}.xlsx` (3 sheets)
    s1_rows: List[Tuple[Sequence[str], int]] = [(
        ("序号", "所属分册", "段落序号", "摘自出处", "改前句子（单语稿原句）", "改后句子（更新后句）", "同句全书引用次数", "状态", "备注"),
        1,
    )]
    for idx_s, item in enumerate(raw_sentence_diffs, start=1):
        freq = sent_pair_freq[(item["before_sent"], item["after_sent"])]
        s1_rows.append(((
            str(idx_s),
            item["book_name"],
            item["para_label"],
            item["citation"],
            item["before_sent"],
            item["after_sent"],
            str(freq),
            item["status"],
            item["remark"],
        ), 0))

    s2_rows: List[Tuple[Sequence[str], int]] = [(
        ("序号", "所属分册", "段落序号", "摘自出处", "单语稿当前片段", "旧版总库对应句", "最新总库对应句", "建议处理后文本", "复核原因"),
        1,
    )]
    for idx_m, m_it in enumerate(manual_review_items, start=1):
        s2_rows.append(((
            str(idx_m),
            str(m_it.get("book_name") or ""),
            f"P{m_it.get('para_idx', '')}",
            str(m_it.get("citation") or ""),
            str(m_it.get("book_snippet") or ""),
            str(m_it.get("old_snippet") or ""),
            str(m_it.get("new_snippet") or ""),
            str(m_it.get("suggested_text") or ""),
            str(m_it.get("reason") or ""),
        ), 0))

    mode_human = (
        f"Mode A — 底表精准三路合并模式（基准版本列：{selected_baseline_label}）"
        if mode_name == "baseline_three_way"
        else "Mode B — 无底表总库直连倒排检索模式"
    )
    sc_banner = (
        "✅ 闭环自检 100% 通过（全部更新引文、局部微调、上标页下注与段内 […] 均核验无误）"
        if self_check_passed
        else "⚠️ 闭环自检发现需关注项，请核对下方各册明细"
    )
    s3_rows: List[Tuple[Sequence[str], int]] = [
        (("统计 / 自检项目", "结果与说明"), 1),
        (("运行合并模式", mode_human), 0),
        (("处理单语书册数", f"{len(book_files)} 册"), 0),
        (("扫描神话引文片段总数", f"{total_quotes_scanned} 处"), 0),
        (("总库未改动直接原样保留", f"{exact_unchanged_count} 处（0 误伤保护原书一切微调）"), 0),
        (("涉及总库改动段落数", f"{changed_corpus_paras_count} 段"), 0),
        (("总库改动落在截取范围外自动跳过", f"{outside_excerpt_skipped_count} 处"), 0),
        (("实际同步更新引文片段数", f"{updated_quotes_count} 处"), 0),
        (("实际更新句子总条数", f"{updated_sentences_count} 句"), 0),
        (("合并中自动保留原书微调（删连词大写/标点/改主语）", f"{preserved_book_edits_count} 处"), 0),
        (("需人工复核清单条数", f"{manual_review_count} 条"), 0),
        (("导出文档重读闭环自检总结果", sc_banner), 2),
    ]
    for det in self_check_details:
        s3_rows.append(((f"分册自检：{det['book_name']}", det["message"]), 0))

    sentence_diff_xlsx = _write_multi_sheet_xlsx(
        out_p / f"改前改后句子对照表_{eff_date}.xlsx",
        sheets=[
            ("改前改后句子对照", s1_rows, (8.0, 28.0, 11.0, 36.0, 56.0, 56.0, 14.0, 14.0, 26.0)),
            ("需人工复核清单", s2_rows, (8.0, 26.0, 11.0, 32.0, 46.0, 46.0, 46.0, 46.0, 34.0)),
            ("闭环自检与统计汇总", s3_rows, (42.0, 74.0)),
        ],
    )

    # Workbook 2: `涉及改点段落汇总表_{eff_date}.xlsx`
    p_rows: List[Tuple[Sequence[str], int]] = [(
        ("序号", "底表行号", "来源总库文件", "引用分册及次数", "是否落在截取范围内", "中文原文(整段)", "最新英文(整段)", "旧版外文(整段)", "最新外文(整段)"),
        1,
    )]
    for idx_p, rec in enumerate(para_summary_records, start=1):
        p_rows.append(((
            str(idx_p),
            rec["sheet_row"],
            rec["src_file"],
            rec["ref_desc"],
            rec["scope_desc"],
            rec["zh"],
            rec["en"],
            rec["old_tgt"],
            rec["new_tgt"],
        ), 0))

    para_summary_xlsx = _write_multi_sheet_xlsx(
        out_p / f"涉及改点段落汇总表_{eff_date}.xlsx",
        sheets=[
            ("涉及改点段落汇总", p_rows, (8.0, 12.0, 30.0, 28.0, 32.0, 46.0, 46.0, 52.0, 52.0)),
        ],
    )

    # Archive Snapshot 3 & 4: `神话段落检查底表_最新快照_{eff_date}.csv` & `.xlsx`
    updated_baseline_csv_str = ""
    updated_baseline_xlsx_str = ""
    if export_baseline_snapshot:
        snap_rows: List[List[str]] = []
        if mode_name == "baseline_three_way" and baseline_raw_rows:
            existing_same = next(
                (g for g in baseline_groups if str(g.get("label") or "").strip() == snap_mmdd),
                None,
            )
            r0_orig = list(baseline_raw_rows[0])
            if existing_same is not None:
                ez, ee, et = int(existing_same["zh_col"]), int(existing_same["en_col"]), int(existing_same["tgt_col"])
                need_len = max(len(r0_orig), et + 1)
                r0_new = r0_orig + [""] * (need_len - len(r0_orig))
                r0_new[ez], r0_new[ee], r0_new[et] = snap_mmdd, snap_mmdd, snap_mmdd
                snap_rows.append(r0_new)
                for idx_e, be in enumerate(baseline_entries):
                    orig_r = list(baseline_raw_rows[idx_e + 1]) if idx_e + 1 < len(baseline_raw_rows) else []
                    if len(orig_r) < need_len:
                        orig_r.extend([""] * (need_len - len(orig_r)))
                    orig_r[ez] = be.latest_zh
                    orig_r[ee] = be.latest_en
                    orig_r[et] = be.latest_tgt
                    snap_rows.append(orig_r)
            else:
                snap_rows.append([snap_mmdd, snap_mmdd, snap_mmdd] + r0_orig)
                for idx_e, be in enumerate(baseline_entries):
                    orig_r = list(baseline_raw_rows[idx_e + 1]) if idx_e + 1 < len(baseline_raw_rows) else []
                    snap_rows.append([be.latest_zh, be.latest_en, be.latest_tgt] + orig_r)
        else:
            snap_rows.append([snap_mmdd, snap_mmdd, snap_mmdd])
            for be in baseline_entries:
                snap_rows.append([be.latest_zh, be.latest_en, be.latest_tgt])

        saved_csv = _write_csv_utf8_bom(out_p / f"神话段落检查底表_最新快照_{eff_date}.csv", snap_rows)
        snap_xlsx_rows: List[Tuple[Sequence[str], int]] = []
        max_snap_cols = max((len(r) for r in snap_rows), default=3)
        for r_i, sr in enumerate(snap_rows):
            snap_xlsx_rows.append((sr, 1 if r_i == 0 else 0))
        snap_widths = [44.0 if (c_i % 3 in (0, 1, 2) and c_i < 6) else 28.0 for c_i in range(max_snap_cols)]
        saved_snap_xlsx = _write_multi_sheet_xlsx(
            out_p / f"神话段落检查底表_最新快照_{eff_date}.xlsx",
            sheets=[("神话段落快照", snap_xlsx_rows, snap_widths)],
        )
        updated_baseline_csv_str = str(saved_csv)
        updated_baseline_xlsx_str = str(saved_snap_xlsx)
        _log(f"💾 已导出最新检查底表留底快照（列标签 {snap_mmdd}）：{saved_csv.name} / {saved_snap_xlsx.name}")

    elapsed = time.perf_counter() - t0
    _log(
        f"📊 统计完成（耗时 {elapsed:.2f}s）：扫描引文 {total_quotes_scanned} 处 ｜ 未改动原样跳过 {exact_unchanged_count} 处 ｜ "
        f"截取外改动跳过 {outside_excerpt_skipped_count} 处 ｜ 实际更新 {updated_quotes_count} 处（{updated_sentences_count} 句） ｜ "
        f"保留原书微调 {preserved_book_edits_count} 处 ｜ 人工复核 {manual_review_count} 处。"
    )
    _prog(100.0, "✅ 书籍同步更新与闭环校验全部完成！")

    return {
        "mode": mode_name,
        "selected_baseline_label": selected_baseline_label,
        "book_count": len(book_files),
        "total_quotes_scanned": total_quotes_scanned,
        "exact_unchanged_count": exact_unchanged_count,
        "changed_corpus_paras_count": changed_corpus_paras_count,
        "outside_excerpt_skipped_count": outside_excerpt_skipped_count,
        "updated_quotes_count": updated_quotes_count,
        "updated_sentences_count": updated_sentences_count,
        "preserved_book_edits_count": preserved_book_edits_count,
        "manual_review_count": manual_review_count,
        "self_check_passed": self_check_passed,
        "self_check_details": self_check_details,
        "output_dir": str(out_p),
        "updated_books_dir": str(updated_books_dir),
        "highlight_books_dir": str(highlight_books_dir) if export_highlight_copy else "",
        "sentence_diff_xlsx": str(sentence_diff_xlsx),
        "para_summary_xlsx": str(para_summary_xlsx),
        "updated_baseline_csv": updated_baseline_csv_str,
        "updated_baseline_xlsx": updated_baseline_xlsx_str,
    }
