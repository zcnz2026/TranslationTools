"""
书籍改点更新核心引擎（多卷单语书同步最新三语总库更新）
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
    candidates.append(here / "skill_scripts")
    candidates.append(here.parent / ".agents" / "skills" / "scattered-revision" / "scripts")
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
_FOOTNOTE_ITEM_PREFIX_RE = re.compile(
    r"^(?:(?:[a-z\u0430-\u044f\u0451]|[1-9]\d?)\.\s+|[\(\[]\s*(?:[a-z\u0430-\u044f\u0451]|[1-9]\d?)\s*[\)\]]\s+)",
    re.IGNORECASE,
)


def _is_footnote_explanation_para(txt: str) -> bool:
    """Return True if `txt` begins with a footnote/note item prefix (e.g. `a. `, `а. `, `1. `, `[1] `, `Nota:`)."""
    t = (txt or "").strip()
    if not t:
        return False
    return bool(_FOOTNOTE_NOTE_PREFIX_RE.match(t) or _FOOTNOTE_ITEM_PREFIX_RE.match(t))


def _is_citation_para(txt: str, jc: Optional[str], eff_sz: int) -> bool:
    """
    Identify right-aligned citation lines across languages (with or without parentheses/dashes,
    e.g. `(Словото, Т.1 – ...)`, `A Palavra, vol. 1: ...`, `— The Word, Vol. 1`).
    """
    if jc not in ("right", "end") or eff_sz > 22:
        return False
    t = (txt or "").strip()
    if len(t) < 4 or len(t) > 350:
        return False
    if re.fullmatch(r"[\d\s\-–—./·•]+", t):
        return False
    if _is_footnote_explanation_para(t):
        return False
    return True

# Tokenization: word (with internal apostrophe/hyphen) | CJK single char | single punct/symbol, plus trailing spaces
_TOKEN_SCAN_RE = re.compile(
    r"([\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|[^\W\d_]+(?:[-'’][^\W\d_]+)*|\d+(?:[.,]\d+)*|[^\w\s])([ \t]*)",
    re.UNICODE,
)

_SENT_END_PUNCT_CHARS = frozenset(".!?。！？…")
_CLOSING_QUOTE_BRACKET_CHARS = frozenset('”"»’\')]）】』」›“')
_ABBREV_LOW_SET = frozenset({
    "т", "ч", "гл", "стр", "в", "г", "гр", "ул", "св", "проф", "д-р", "т.е", "т.нар",
    "mr", "mrs", "ms", "dr", "dra", "sr", "sra", "st", "sta", "vol", "cap", "no", "n", "nº",
    "ch", "fig", "vs", "etc", "inc", "ltd", "jr", "p", "pp", "pág", "págs", "art", "cf", "ex",
})

# Multilingual fixed section headings in single-language books
_MULTILINGUAL_BANNERS_EXACT = frozenset(['圣经中的话', '圣经中神的话', '末世全能神的话语', '相关电影', '相关电影片段', '相关视频', '相关经历见证', '相关讲章', '相关诗歌', 'слова от библията', 'божии слова от библията', 'слова на всемогъщия бог от последните дни', 'свързани филми', 'свързани откъси от филми', 'свързани видеоклипове', 'свързани видеа', 'свързани свидетелства за преживяване', 'свързани проповеди', 'свързани химни', 'words from the bible', "god's words from the bible", 'god’s words from the bible', 'words of almighty god of the last days', 'related movies', 'related movie extracts', 'related movie clips', 'related videos', 'related experiential testimonies', 'related sermons', 'related hymns', 'слова из библии', 'слова бога из библии', 'слова всемогущего бога последних дней', 'связанные фильмы', 'связанные отрывки из фильмов', 'связанные видео', 'связанные свидетельства опыта', 'связанные проповеди', 'связанные гимны', 'слова з біблії', 'слова бога з біблії', 'слова всемогутнього бога останніх днів', 'szavak a bibliából', 'isten szavai a bibliából', 'az utolsó napok mindenható istenének szavai', 'kapcsolódó filmek', 'kapcsolódó filmrészletek', 'kapcsolódó videók', 'kapcsolódó tapasztalati tanúságtételek', 'kapcsolódó prédikációk', 'kapcsolódó énekek', 'słowa z biblii', 'słowa boga z biblii', 'słowa boga wszechmogącego dni ostatecznych', 'cuvinte din biblie', 'cuvintele lui dumnezeu din biblie', 'cuvintele lui dumnezeu atotputernic din zilele de pe urmă', 'palabras de la biblia', 'palabras de dios en la biblia', 'palabras de dios todopoderoso de los últimos días', 'películas relacionadas', 'extractos de películas relacionados', 'fragmentos de películas relacionados', 'videos relacionados', 'vídeos relacionados', 'testimonios experienciales relacionados', 'sermones relacionados', 'himnos relacionados', 'palavras da bíblia', 'palavras de deus da bíblia', 'palavras de deus todo-poderoso dos últimos dias', 'filmes relacionados', 'trechos de filmes relacionados', 'testemunhos experienciais relacionados', 'sermões relacionados', 'hinos relacionados', 'paroles de la bible', 'paroles de dieu dans la bible', 'paroles de dieu tout-puissant des derniers jours', 'films associés', 'extraits de films associés', 'vidéos associées', "témoignages d'expérience associés", 'témoignages d’expérience associés', 'sermons associés', 'hymnes associés', 'cantiques associés', 'worte aus der bibel', 'gottes worte aus der bibel', 'worte des allmächtigen gottes der letzten tage', 'zugehörige filme', 'zugehörige filmausschnitte', 'zugehörige videos', 'zugehörige erfahrungszeugnisse', 'zugehörige predigten', 'zugehörige hymnen', 'parole della bibbia', 'parole di dio nella bibbia', 'parole di dio onnipotente degli ultimi giorni', '성경 말씀', '성경 속 하나님의 말씀', '말세 전능하신 하나님의 말씀', '관련 영화', '관련 영화 클립', '관련 동영상', '관련 간증', '관련 설교', '관련 찬송', '聖書の中の言葉', '聖書の中の神の言葉', '終わりの日の全能神の言葉', '関連映画', '関連映画抜粋', '関連動画', '関連体験証し', '関連説教', '関連賛美歌'])

_PRONOUN_LOW_SET = frozenset({
    # Bulgarian / Slavic
    "той", "тя", "то", "те", "него", "нея", "тях", "му", "й", "ѝ", "им", "го", "я", "ги",
    "негов", "неговата", "неговото", "неговите", "нейния", "нейната", "техния", "тяхната", "си", "себе",
    "он", "она", "оно", "они", "его", "ее", "её", "их", "ему", "ей", "им",
    # English / Romance / Germanic
    "he", "she", "it", "they", "him", "her", "them", "his", "its", "their",
    "il", "elle", "ils", "elles", "lui", "leur", "el", "él", "ella", "ellos", "ellas", "ele", "ela", "eles", "elas",
    "er", "sie", "es", "ihm", "ihr",
    # Hungarian pronouns
    "ő", "ők", "őket", "neki", "nekik", "vele", "velük", "róla", "róluk", "tőle", "tőlük", "benne", "bennük", "az", "ez", "ehhez", "ahhoz", "ennek", "annak",
})

# Multilingual discourse connectors / transitional adverbs (both sentence-initial and Wackernagel 2nd-5th position)
_MULTILINGUAL_CONNECTOR_WORDS = frozenset({
    # Hungarian (frequently placed at 2nd-4th word position inside the clause!)
    "tehát", "ezért", "például", "azonban", "viszont", "ugyanis", "továbbá", "egyébként", "valójában",
    "nos", "így", "hát", "sőt", "másodszor", "először", "végül", "vagyis", "mindazonáltal",
    "természetesen", "általában", "ráadásul", "eközben", "ugyanakkor", "hiszen", "pedig", "is",
    # Bulgarian / Russian / Ukrainian
    "всъщност", "затова", "следователно", "обаче", "например", "освен", "това", "и", "така", "прочее",
    "наистина", "разбира", "се", "първо", "второ", "накрая", "при", "все", "но", "а",
    "итак", "поэтому", "однако", "кроме", "того", "действительно", "во-первых", "во-вторых", "наконец",
    "отже", "тому", "проте", "наприклад", "насправді", "крім",
    # English
    "so", "therefore", "thus", "hence", "however", "moreover", "furthermore", "for", "example", "instance",
    "in", "fact", "actually", "besides", "additionally", "secondly", "firstly", "finally", "that", "is", "to", "say",
    "meanwhile", "nevertheless", "nonetheless", "indeed", "of", "course", "certainly", "consequently", "but", "and",
    # Spanish / Portuguese / French / German / Italian / Polish / Romanian
    "entonces", "por", "lo", "tanto", "sin", "embargo", "ejemplo", "además", "de", "hecho", "así", "pues", "pero",
    "portanto", "contudo", "porém", "além", "disso", "fato", "assim", "pois", "mas",
    "donc", "cependant", "toutefois", "par", "exemple", "en", "fait", "plus", "ainsi", "or", "mais",
    "also", "daher", "deshalb", "jedoch", "aber", "zum", "beispiel", "außerdem", "tatsächlich", "denn", "folglich",
    "quindi", "pertanto", "tuttavia", "per", "esempio", "inoltre", "infatti", "dunque", "ma",
    "dlatego", "więc", "zatem", "jednak", "na", "przykład", "ponadto", "otóż",
    "deci", "prin", "urmare", "totuși", "exemplu", "fapt", "în", "plus",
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
class TemplateSegmentHint:
    """Optional 1-to-1 bilingual reference hint from bilingual excerpt template `.xlsx`."""
    zh_seg: str = ""
    en_seg: str = ""
    remarks: str = ""
    cite_zh: str = ""
    cite_en: str = ""


@dataclass
class RichSegment:
    """One contiguous quote segment inside a `<w:p>` (split by inline `[…]` if present)."""
    seg_idx_in_para: int
    clean_text: str
    char_rprs: List[Optional[ET.Element]]
    footnotes: List[FootnoteAtom] = field(default_factory=list)
    tmpl_hint: Optional[TemplateSegmentHint] = None


@dataclass
class BookParagraphQuote:
    """A primary quote `<w:p>` in a single-language book `.docx`."""
    book_idx: int
    book_name: str
    para_idx: int
    citation_text: str
    p_el: ET.Element
    base_rpr: Optional[ET.Element]
    segments: List[RichSegment]
    separators: List[Tuple[str, Optional[ET.Element]]]  # literal ` […] ` separators between segments
    citation_para_idx: int = -1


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
    rel_path: str = ""
    vol_num: int = 0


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
    rel_path: str = ""
    vol_num: int = 0
    matched_corpus: bool = False
    changed: bool = False
    words_low: List[str] = field(default_factory=list)
    word_set: Set[str] = field(default_factory=set)


@dataclass
class AlignedSentencePair:
    """One semantically aligned old-vs-new complete sentence unit (`1:1`, `1:N` split, or `N:1` merge)."""
    old_toks: List[MergeToken]
    new_toks: List[MergeToken]
    old_surface: str
    new_surface: str
    old_sent_count: int
    new_sent_count: int
    changed: bool


@dataclass
class RichExcelText:
    """Inline rich-text runs `[(text_chunk, rgb_hex_or_empty), ...]` for OOXML `.xlsx` word-diff highlighting."""
    runs: List[Tuple[str, str]]

    def plain_text(self) -> str:
        return "".join(t for t, _ in self.runs)


@dataclass
class ExcelFormula:
    """SpreadsheetML string-valued formula cell (`<c ... t="str"><f>...</f><v>...</v></c>`)."""
    formula: str
    cached: str = ""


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
    optional_edit_override: bool = False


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
    if any(k in low for k in ['末世全能神的话', '圣经中神的话', '圣经中的话', '相关诗歌', '相关电影', '相关视频', '相关经历见证', '相关讲章', 'слова на всемогъщия бог', 'божии слова от библията', 'слова от библията', 'свързани химни', 'свързани филми', 'свързани откъси от филми', 'свързани свидетелства', 'свързани проповеди', 'words of almighty god of the last days']):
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
            if any(h in nm for h in ['神话', '神话段落', '段落', '底表', '检查']):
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


def _parse_xlsx_sheet_rows(sh_root: ET.Element, shared_strings: Sequence[str]) -> List[List[str]]:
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


def _read_all_sheets_rows_any(table_path: Union[str, Path]) -> List[Tuple[str, List[List[str]]]]:
    """Read `[(sheet_name, rows), ...]` from `.csv` or multi-sheet `.xlsx`."""
    p = Path(table_path).resolve()
    suf = p.suffix.lower()
    if suf == ".csv":
        return [(p.stem, _read_table_rows_any(p))]
    if suf != ".xlsx":
        raise ValueError(f"不支持的表格格式（仅支持 .csv / .xlsx）：{p.name}")

    out_sheets: List[Tuple[str, List[List[str]]]] = []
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
            if target in names_set:
                sh_root = _parse_xml_bytes_safe(_read_zip_member_safe(zf, target))
                out_sheets.append((nm, _parse_xlsx_sheet_rows(sh_root, shared_strings)))
    return out_sheets


def _detect_before_after_cols_in_rows(rows: Sequence[Sequence[str]]) -> Optional[Tuple[int, int, int]]:
    """
    Scan top 12 rows for explicit `改前` and `改后` column headers.
    Returns `(header_row_idx, before_col_idx, after_col_idx)` or `None`.
    """
    before_keys = ("改前", "修改前", "替换前", "原文本", "原文改前", "旧文本", "旧译文", "before")
    after_keys = ("改后", "修改后", "替换后", "定稿", "新文本", "新译文", "after")
    for r_idx, row in enumerate(rows[:12]):
        b_col = -1
        a_col = -1
        for c_idx, raw_c in enumerate(row):
            h = re.sub(r"[\s:：()（）【】\[\]·•]+", "", str(raw_c or "")).lower()
            if not h:
                continue
            if b_col < 0 and "改后" not in h and "修改后" not in h and "替换后" not in h and "after" not in h:
                if any(k in h for k in before_keys):
                    b_col = c_idx
                    continue
            if a_col < 0 and "改前" not in h and "修改前" not in h and "替换前" not in h and "before" not in h:
                if any(k in h for k in after_keys):
                    a_col = c_idx
                    continue
        if b_col >= 0 and a_col >= 0 and b_col != a_col:
            return (r_idx, b_col, a_col)
    return None


def is_optional_edits_table(table_path: Union[str, Path]) -> bool:
    """Return True if `table_path` (.xlsx / .csv) contains `改前` and `改后` columns (and is not a generated report)."""
    p = Path(table_path)
    if not p.is_file() or p.suffix.lower() not in (".xlsx", ".csv"):
        return False
    if p.name.startswith(("~$", *_SKIP_XLSX_PREFIXES)):
        return False
    try:
        for _sh_nm, rows in _read_all_sheets_rows_any(p):
            if _detect_before_after_cols_in_rows(rows) is not None:
                return True
    except Exception:
        return False
    return False


def _clean_optional_edit_cell_text(val: str) -> str:
    s = str(val or "").replace("\r\n", "\n").replace("\r", "\n").replace("\u00A0", " ")
    # Trim leading/trailing blank lines or outer spaces while keeping internal spaces/newlines intact
    return s.strip()


def _load_optional_edits_pairs(table_path: Union[str, Path]) -> List[Tuple[str, str, str]]:
    """
    Parse all `(before_text, after_text, source_pos)` pairs from an optional edits `.xlsx` / `.csv` file.
    Raises ValueError if no sheet has recognizable `改前` / `改后` column headers.
    """
    p = Path(table_path).resolve()
    sheets = _read_all_sheets_rows_any(p)
    found_any_header = False
    raw_pairs: List[Tuple[str, str, str]] = []
    seen_before: Dict[str, Tuple[str, str]] = {}

    for sh_nm, rows in sheets:
        hdr_info = _detect_before_after_cols_in_rows(rows)
        if hdr_info is None:
            continue
        found_any_header = True
        hdr_r, b_col, a_col = hdr_info
        for offset_r, row in enumerate(rows[hdr_r + 1:], start=hdr_r + 2):
            b_raw = row[b_col] if b_col < len(row) else ""
            a_raw = row[a_col] if a_col < len(row) else ""
            b_txt = _clean_optional_edit_cell_text(b_raw)
            a_txt = _clean_optional_edit_cell_text(a_raw)
            if not b_txt or b_txt == a_txt:
                continue
            pos_lbl = f"{sh_nm} 第{offset_r}行"
            if b_txt in seen_before:
                continue
            seen_before[b_txt] = (a_txt, pos_lbl)
            raw_pairs.append((b_txt, a_txt, pos_lbl))

    if not found_any_header:
        raise ValueError(
            f"未能在可选改点表《{p.name}》的表头中识别到「改前」和「改后」列，请检查表头列名。"
        )
    # Sort longest `改前` first so longer specific phrases/sentences always win over shorter substrings
    raw_pairs.sort(key=lambda item: len(item[0]), reverse=True)
    return raw_pairs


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

    # Pattern 4: Additional standalone old/version target-language columns (e.g. Column F sharing Col A/B's zh/en)
    if groups and sample_rows:
        z0 = int(groups[0]["zh_col"])
        e0 = int(groups[0]["en_col"])
        claimed = {int(g[k]) for g in groups for k in ("zh_col", "en_col", "tgt_col")}
        for c_extra in range(ncols):
            if c_extra in claimed:
                continue
            hdr_ex = row0[c_extra].strip()
            hdr_ex_l = hdr_ex.lower()
            if hdr_ex_l in _BAD_GROUP_HEADER_SET or hdr_ex_l.startswith("#"):
                continue
            if any(k in hdr_ex_l for k in ("备注", "状态", "结果", "说明", "status", "remark", "note", "match")):
                continue
            vals_ex = [
                str(r[c_extra]).strip()
                for r in sample_rows
                if c_extra < len(r) and str(r[c_extra]).strip() and not str(r[c_extra]).strip().lower().startswith("#")
            ]
            if len(vals_ex) < max(2, len(sample_rows) // 3):
                continue
            avg_len = sum(len(v) for v in vals_ex) / max(1, len(vals_ex))
            if avg_len < 28:
                continue
            col_let = ""
            n_tmp = c_extra + 1
            while n_tmp > 0:
                n_tmp, rem_c = divmod(n_tmp - 1, 26)
                col_let = chr(65 + rem_c) + col_let
            lbl_ex = hdr_ex if hdr_ex else f"{col_let}列"
            groups.append({"label": lbl_ex, "zh_col": z0, "en_col": e0, "tgt_col": c_extra, "single_col": True})

    return groups


def inspect_baseline_table_groups(table_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Inspect a `.csv`/`.xlsx` baseline check table (or an old `.docx` corpus directory) and return
    selectable baseline groups: `[{"label": str, "zh_col": int, "en_col": int, "tgt_col": int}, ...]`.
    """
    p = Path(table_path).resolve()
    if p.is_dir():
        return [{"label": f"旧版Word库({p.name})", "zh_col": 0, "en_col": 1, "tgt_col": 2, "is_docx_dir": True}]
    rows = _read_table_rows_any(p)
    return _detect_groups_from_rows(rows)


def is_bilingual_template_table(table_path: Union[str, Path]) -> bool:
    """
    Return True if `table_path` is a Chinese-English excerpt/annotation reference template
    (with `底稿中文` / `底稿英文` headers or primary section banner + `——《` rows).
    """
    try:
        rows = _read_table_rows_any(table_path)
    except Exception:
        return False
    if not rows:
        return False
    r0_join = " | ".join(str(c).strip() for c in rows[0][:8])
    if "底稿中文" in r0_join or "底稿英文" in r0_join or ("标题类别" in r0_join and "备注" in r0_join):
        return True
    # Structural probe on first 80 rows
    has_banner = False
    has_zh_cite = False
    primary_banner = '末世全能神的话语'
    for r in rows[:80]:
        b = str(r[1]).strip() if len(r) > 1 else str(r[0]).strip()
        if b == primary_banner:
            has_banner = True
        if b.startswith("——《") or b.startswith("——"):
            has_zh_cite = True
    return has_banner and has_zh_cite


def _extract_vol_num_hint(cite_text: str) -> int:
    """Extract canonical volume number `1..7` (or `0` for fellowship/other) from any language citation string."""
    s = (cite_text or "").strip()
    m_zh = re.search(r"卷([一二三四五六七1-7])", s)
    if m_zh:
        mp = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7}
        ch = m_zh.group(1)
        return mp.get(ch, int(ch) if ch.isdigit() else 0)
    m_ar = re.search(r"(?:Vol\.?|Т\.?|Tom\.?|Band|Tome|Volumen)\s*([1-7])\b", s, re.IGNORECASE)
    if m_ar:
        return int(m_ar.group(1))
    m_rom = re.search(r"\b(VII|VI|IV|V|III|II|I)\.?\s*(?:kötet|tom|vol|부분|권)?\b", s)
    if m_rom:
        rmp = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6, "VII": 7}
        return rmp.get(m_rom.group(1), 0)
    return 0


def _load_bilingual_template_blocks(template_path: Union[str, Path]) -> Dict[int, List[Dict[str, Any]]]:
    """
    Parse bilingual excerpt template `.xlsx` into `{section_idx(1..5): [block_dict, ...]}` where each block
    represents one citation unit (`zh_paras`, `en_paras`, `remarks`, `cite_zh`, `cite_en`, `vol`).
    """
    rows = _read_table_rows_any(template_path)
    sec_blocks: Dict[int, List[Dict[str, Any]]] = {1: [], 2: [], 3: [], 4: [], 5: []}
    if not rows:
        return sec_blocks

    # Determine zh_col and en_col from header row
    zh_col, en_col, rem_cols = 1, 2, [3, 4]
    r0 = [str(x).strip() for x in rows[0]]
    for idx_c, cell_h in enumerate(r0):
        if "底稿中文" in cell_h:
            zh_col = idx_c
        elif "底稿英文" in cell_h:
            en_col = idx_c
    rem_cols = [c_i for c_i in (zh_col + 2, zh_col + 3) if c_i < 12]

    sec = 0
    in_primary = False
    cur_zh: List[str] = []
    cur_en: List[str] = []
    cur_rem: List[str] = []
    sec_map = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5}
    primary_banner = '末世全能神的话语'
    classic_banners = ('圣经中的话', '圣经中神的话')

    for r in rows[1:]:
        b = str(r[zh_col]).strip() if zh_col < len(r) else ""
        c = str(r[en_col]).strip() if en_col < len(r) else ""
        m_sec = re.match(r"^([一二三四五])\u3000", b)
        if m_sec:
            sec = sec_map[m_sec.group(1)]
            in_primary = False
            cur_zh, cur_en, cur_rem = [], [], []
            continue
        if not sec:
            continue
        if b == primary_banner:
            in_primary = True
            cur_zh, cur_en, cur_rem = [], [], []
            continue
        if in_primary:
            if (
                b.startswith("相关")
                or b in classic_banners
                or re.match(r"^\d+\u3000", b)
                or re.match(r"^（\d+）", b)
            ):
                in_primary = False
                cur_zh, cur_en, cur_rem = [], [], []
                continue
        if not in_primary:
            continue

        if b.startswith(("——", "—")) or c.startswith(("—", "——")):
            sec_blocks[sec].append({
                "cite_zh": b,
                "cite_en": c,
                "vol": _extract_vol_num_hint(b or c),
                "zh_paras": list(cur_zh),
                "en_paras": list(cur_en),
                "remarks": "\n".join(x for x in cur_rem if x),
            })
            cur_zh, cur_en, cur_rem = [], [], []
        elif b and not b.startswith(("注：", "註：")) and not re.match(r"^[①②③④⑤⑥⑦⑧⑨⑩ⓐⓑⓒ]", b):
            if b not in ("……", "…", "[…]", "[...]"):
                cur_zh.append(b)
                cur_en.append(c)
                r_notes = [str(r[rc]).strip() for rc in rem_cols if rc < len(r) and str(r[rc]).strip()]
                if r_notes:
                    cur_rem.append(" | ".join(r_notes))

    return sec_blocks


def _infer_book_section_index(book_name: str, cite_block_count: int, sec_blocks: Dict[int, List[Dict[str, Any]]]) -> int:
    """Infer major section `1..5` for a book file from filename prefix or citation block count."""
    bn = book_name.strip()
    m_num = re.match(r"^0*([1-5])(?:\D|$)", bn)
    if m_num:
        return int(m_num.group(1))
    for ch, idx_s in (("一", 1), ("二", 2), ("三", 3), ("四", 4), ("五", 5)):
        if re.search(rf"(?:^|[\s_\-]){ch}(?:[\s_\-\u3000]|$)", bn):
            return idx_s
    # Fallback: closest citation block count
    best_sec, best_diff = 0, 999999
    for s_i, blks in sec_blocks.items():
        if blks and abs(len(blks) - cite_block_count) < best_diff:
            best_diff = abs(len(blks) - cite_block_count)
            best_sec = s_i
    return best_sec if best_diff <= 15 else 0


def _attach_template_hints_to_books(
    parsed_books: Sequence[Tuple[Path, Dict[str, bytes], ET.Element, List[BookParagraphQuote], Dict[int, str]]],
    sec_blocks: Dict[int, List[Dict[str, Any]]],
    log_fn: Optional[Callable[[str], None]] = None,
) -> int:
    """
    Align each book's citation blocks 1-to-1 against `sec_blocks` (using direct index when counts match
    or volume-number `SequenceMatcher` when counts differ slightly) and attach `TemplateSegmentHint` to segments.
    Returns total segments enriched with template hints.
    """
    enriched = 0
    zh_ellipsis_re = re.compile(r"(?:\s*\[\s*(?:…|\.{3,})\s*\]\s*|\s*……+\s*)")

    for bf, _members, _root, q_paras, _fn_notes in parsed_books:
        if not q_paras:
            continue
        # Group q_paras by `citation_para_idx` preserving document order
        book_blocks: List[List[BookParagraphQuote]] = []
        cur_c_idx = -999
        for qp in q_paras:
            if not book_blocks or qp.citation_para_idx != cur_c_idx:
                book_blocks.append([qp])
                cur_c_idx = qp.citation_para_idx
            else:
                book_blocks[-1].append(qp)

        sec_i = _infer_book_section_index(bf.name, len(book_blocks), sec_blocks)
        tmpl_list = sec_blocks.get(sec_i) or []
        if not tmpl_list:
            continue

        pairings: List[Tuple[int, int]] = []
        if len(book_blocks) == len(tmpl_list):
            pairings = [(k, k) for k in range(len(book_blocks))]
        else:
            b_vols = [_extract_vol_num_hint(blk[0].citation_text) for blk in book_blocks]
            t_vols = [int(tb.get("vol", 0)) for tb in tmpl_list]
            sm = difflib.SequenceMatcher(None, b_vols, t_vols, autojunk=False)
            for tag, i1, i2, j1, j2 in sm.get_opcodes():
                if tag == "equal":
                    for off in range(i2 - i1):
                        pairings.append((i1 + off, j1 + off))
                elif tag == "replace" and (i2 - i1) == (j2 - j1):
                    for off in range(i2 - i1):
                        pairings.append((i1 + off, j1 + off))

        for b_bi, t_bi in pairings:
            b_qps = book_blocks[b_bi]
            tb = tmpl_list[t_bi]
            zh_ps: List[str] = tb.get("zh_paras") or []
            en_ps: List[str] = tb.get("en_paras") or []
            rem_str = str(tb.get("remarks") or "")
            cite_zh = str(tb.get("cite_zh") or "")
            cite_en = str(tb.get("cite_en") or "")

            # Flatten non-empty segments in `b_qps` and split template `zh_ps` / `en_ps` on inline ellipsis if counts match
            non_empty_segs = [s for qp in b_qps for s in qp.segments if s.clean_text.strip()]
            zh_flat: List[str] = []
            en_flat: List[str] = []
            for zp, ep in zip(zh_ps, en_ps + [""] * max(0, len(zh_ps) - len(en_ps))):
                z_parts = [x.strip() for x in zh_ellipsis_re.split(zp) if x.strip()]
                e_parts = [x.strip() for x in _INLINE_ELLIPSIS_SPLIT_RE.split(ep) if x.strip() and not _INLINE_ELLIPSIS_SPLIT_RE.fullmatch(x)]
                zh_flat.extend(z_parts if z_parts else [zp])
                if len(e_parts) == len(z_parts):
                    en_flat.extend(e_parts)
                else:
                    en_flat.extend([ep] * max(1, len(z_parts)))

            if len(non_empty_segs) == len(zh_flat):
                for s_obj, zs, es in zip(non_empty_segs, zh_flat, en_flat):
                    s_obj.tmpl_hint = TemplateSegmentHint(
                        zh_seg=zs, en_seg=es, remarks=rem_str, cite_zh=cite_zh, cite_en=cite_en
                    )
                    enriched += 1
            elif len(b_qps) == len(zh_ps):
                for qp_obj, zp, ep in zip(b_qps, zh_ps, en_ps + [""] * max(0, len(zh_ps) - len(en_ps))):
                    for s_obj in qp_obj.segments:
                        if s_obj.clean_text.strip():
                            s_obj.tmpl_hint = TemplateSegmentHint(
                                zh_seg=zp, en_seg=ep, remarks=rem_str, cite_zh=cite_zh, cite_en=cite_en
                            )
                            enriched += 1
            elif zh_ps:
                joined_z = "\n".join(zh_ps)
                joined_e = "\n".join(en_ps)
                for s_obj in non_empty_segs:
                    s_obj.tmpl_hint = TemplateSegmentHint(
                        zh_seg=joined_z, en_seg=joined_e, remarks=rem_str, cite_zh=cite_zh, cite_en=cite_en
                    )
                    enriched += 1

        if log_fn:
            log_fn(
                f"  📐 中英摘编模板对齐 [{bf.name}] -> 第 {sec_i} 部分：配对出处块 {len(pairings)}/{len(book_blocks)} 组"
            )
    return enriched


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
            _validate_zip_safe(zf)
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
_SKIP_XLSX_PREFIXES = tuple(['改前改后句子对照表', '涉及改点段落汇总表', '排版组登记改点', '五大项引文回搜', '书稿引文回搜', '书稿神话回搜', '人工复查核对表'])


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
                _validate_zip_safe(zf)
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
    Auto-detect `book_dir`, `book_files`, `corpus_dir`, `baseline_file`, `template_file`, and `lang_hint`
    from dropped umbrella folder(s) or individual folders/files.
    """
    result: Dict[str, Any] = {
        "book_dir": "",
        "book_files": [],
        "corpus_dir": "",
        "baseline_file": "",
        "template_file": "",
        "optional_edits_file": "",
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
        direct_docxs = sorted(
            x for x in top.glob("*.docx")
            if not x.name.startswith(("~$", ".")) and "问题反馈" not in x.name
        )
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

    # 1. Separate optional edits `.xlsx`/`.csv`, bilingual template `.xlsx`, vs trilingual baseline `.csv`/`.xlsx`
    baseline_candidates: List[Tuple[int, Path]] = []
    template_candidates: List[Tuple[int, Path]] = []
    opt_edits_candidates: List[Tuple[int, Path]] = []
    for cf in cand_files:
        if cf.suffix.lower() in (".csv", ".xlsx") and not cf.name.startswith(_SKIP_XLSX_PREFIXES):
            if is_bilingual_template_table(cf):
                t_score = 20 + (10 if "模板" in cf.name else 0)
                template_candidates.append((t_score, cf))
                continue
            if is_optional_edits_table(cf):
                o_score = 20 + (10 if "改点" in cf.name else 0)
                opt_edits_candidates.append((o_score, cf))
                continue
            score = 0
            if any(k in cf.name for k in ("旧稿", "旧版", "历史")):
                score += 15
            if any(k in cf.name for k in ['神话', '神话段落', '段落', '底表', '检查']):
                score += 10
            if "最新快照" in cf.name:
                score += 3
            has_valid_grps = False
            try:
                grps = inspect_baseline_table_groups(cf)
                if grps:
                    score += 20
                    has_valid_grps = True
            except Exception:
                pass
            if has_valid_grps:
                baseline_candidates.append((score, cf))
    if baseline_candidates:
        baseline_candidates.sort(key=lambda x: (x[0], x[1].stat().st_mtime), reverse=True)
        result["baseline_file"] = str(baseline_candidates[0][1])
    if template_candidates:
        template_candidates.sort(key=lambda x: (x[0], x[1].stat().st_mtime), reverse=True)
        result["template_file"] = str(template_candidates[0][1])
    if opt_edits_candidates:
        opt_edits_candidates.sort(key=lambda x: (x[0], x[1].stat().st_mtime), reverse=True)
        result["optional_edits_file"] = str(opt_edits_candidates[0][1])

    # 2. Classify candidate directories into `book_dir` vs `corpus_dir` (and optional old `.docx` corpus dir!)
    book_dir_candidates: List[Tuple[int, Path]] = []
    corpus_dir_candidates: List[Tuple[int, Path]] = []
    for d in cand_dirs:
        if any(k in d.name for k in ("软件更新", "人工更新", "人工改后", "改后", "更新后单语稿", "黄底审阅")):
            continue
        direct_docxs = sorted(
            x for x in d.glob("*.docx")
            if not x.name.startswith(("~$", ".")) and "问题反馈" not in x.name
        )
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
            is_old_hint = 1 if any(k in d.name.lower() for k in ("旧", "历史", "改前", "old", "prev")) else 0
            corpus_dir_candidates.append((is_old_hint, d))
        elif "book" in kinds:
            b_score = 10 if any(k in d.name for k in ("单语稿", "旧稿", "待更新", "改前")) else 0
            book_dir_candidates.append((b_score, d))
    if corpus_dir_candidates:
        # Non-old corpus dirs first for `corpus_dir`; if a second old corpus dir exists and no baseline table, use it as old corpus baseline!
        new_cands = [d for is_old, d in corpus_dir_candidates if not is_old]
        old_cands = [d for is_old, d in corpus_dir_candidates if is_old]
        if new_cands:
            result["corpus_dir"] = str(new_cands[0])
            if old_cands and not result["baseline_file"]:
                result["baseline_file"] = str(old_cands[0])
            elif len(new_cands) >= 2 and not result["baseline_file"]:
                by_mtime = sorted(new_cands, key=lambda x: x.stat().st_mtime, reverse=True)
                result["corpus_dir"] = str(by_mtime[0])
                result["baseline_file"] = str(by_mtime[-1])
        else:
            by_mtime = sorted([d for _, d in corpus_dir_candidates], key=lambda x: x.stat().st_mtime, reverse=True)
            result["corpus_dir"] = str(by_mtime[0])
            if len(by_mtime) >= 2 and not result["baseline_file"]:
                result["baseline_file"] = str(by_mtime[-1])
    if book_dir_candidates and not result["book_dir"]:
        book_dir_candidates.sort(key=lambda x: x[0], reverse=True)
        result["book_dir"] = str(book_dir_candidates[0][1])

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
                if ch.find(f"{W}commentReference") is not None:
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
    Open a single-language book `.docx`, parse `word/document.xml`, and extract all primary
    quote paragraphs immediately above right-aligned citation lines (`jc='right'`), NEVER touching
    headings, secondary quotes, hymns, or `sz<=21` footnote explanation paragraphs.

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
        if stripped and jc not in ("right", "end") and (
            (eff_sz <= 22 and _is_footnote_explanation_para(stripped))
            or (eff_sz <= 18 and len(stripped) < 350)
        ):
            footnote_notes_map[i] = stripped

    quote_paras: List[BookParagraphQuote] = []
    seen_para_indices: Set[int] = set()

    for idx, (i, _p_el, txt, jc, eff_sz, _is_out_h) in enumerate(p_meta):
        if not txt:
            continue
        is_citation = _is_citation_para(txt, jc, eff_sz)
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
            if pjc in ("right", "end", "center"):
                break
            if psz >= 26 or pout:
                break
            if psz <= 22 and _is_footnote_explanation_para(ptxt):
                break
            if psz <= 18 and len(ptxt) < 350:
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

        # Structural topmost short-line banner guard (for unseen languages' section banner header)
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
                citation_para_idx=i,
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


def _infer_vol_num_from_corpus_rel_path(rel_path_str: str) -> int:
    """Infer volume number `1..7` (or `0` for fellowship/fragments) from corpus relative file path."""
    s = (rel_path_str or "").replace("\\", "/")
    first_seg = s.split("/")[0] if "/" in s else s
    m_lead = re.match(r"^0*([1-7])(?:[\s\-_]|$)", first_seg)
    if m_lead:
        return int(m_lead.group(1))
    v_hint = _extract_vol_num_hint(s)
    if v_hint > 0:
        return v_hint
    if '话在肉身显现' in s:
        return 1
    if '关于认识神' in s:
        return 2
    if '末世基督座谈纪要' in s:
        return 3
    if '揭示敌基督' in s or '揭露敌基督' in s:
        return 4
    if '带领工人的职责' in s:
        return 5
    return 0


def _read_single_plain_docx_paras(docx_path: Path) -> List[Tuple[str, str]]:
    """Fallback reader for 1-column single-language old `.docx` files when no 3-column table is present."""
    out: List[Tuple[str, str]] = []
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            _validate_zip_safe(zf)
            if "word/document.xml" not in zf.namelist():
                return out
            raw = _read_zip_member_safe(zf, "word/document.xml")
        root = _parse_xml_bytes_safe(raw)
        for p_el in root.findall(f".//{W}p"):
            parts: List[str] = []
            def _walk_p(nd: ET.Element) -> None:
                loc = _local_name(nd.tag)
                if loc in ("del", "instrText", "delInstrText"):
                    return
                if loc == "t" and nd.text:
                    parts.append(nd.text)
                    return
                for ch in nd:
                    _walk_p(ch)
            _walk_p(p_el)
            txt = "".join(parts).strip()
            if len(txt) >= 12 and not _is_section_banner_text(txt) and not _is_footnote_explanation_para(txt):
                out.append((txt, docx_path.name))
    except Exception:
        return out
    return out


def _is_non_quote_footnote_row(oz_norm: str, ot_raw: str, ot_norm: str) -> bool:
    """Return True if a CSV/XLSX row is a translator footnote header/item with empty Chinese rather than a quote paragraph."""
    if oz_norm:
        return False
    if not ot_norm:
        return True
    if _is_footnote_explanation_para(ot_raw):
        return True
    low_hdr = ot_norm.lower().rstrip(":：.")
    if low_hdr in (
        "nota de rodapé", "notas de rodapé", "nota", "notas", "footnote", "footnotes", "note", "notes",
        "забележка", "забележки", "примечание", "примечания", "megjegyzés", "megjegyzések", "anmerkung",
    ):
        return True
    return len(ot_norm) < 25


def _load_trilingual_corpus(
    corpus_dir: Union[str, Path],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[List[CorpusRow], Dict[str, CorpusRow], Dict[str, CorpusRow]]:
    cdir = Path(corpus_dir).resolve()
    docxs = [
        p for p in sorted(cdir.rglob("*.docx"))
        if not p.name.startswith(("~$", "."))
        and not any(k in str(p.relative_to(cdir)) for k in _SKIP_DIR_KEYWORDS)
    ]
    if not docxs:
        raise ValueError(f"在最新三语总库目录中未找到任何 .docx 文档：{cdir}")

    max_w = min(8, max(1, os.cpu_count() or 4))
    with ThreadPoolExecutor(max_workers=max_w) as ex:
        per_file = list(ex.map(_read_single_corpus_docx, docxs))

    corpus_rows: List[CorpusRow] = []
    zh_map: Dict[str, CorpusRow] = {}
    en_map: Dict[str, CorpusRow] = {}

    row_id = 0
    for docx_p, file_rows in zip(docxs, per_file):
        rel_str = str(docx_p.relative_to(cdir)).replace("\\", "/")
        v_num = _infer_vol_num_from_corpus_rel_path(rel_str)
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
                rel_path=rel_str,
                vol_num=v_num,
            )
            corpus_rows.append(cr)
            # Later sorted files (e.g. newer date suffix) override earlier duplicates cleanly
            if zn:
                zh_map[zn] = cr
            if en_n:
                en_map[en_n] = cr
            row_id += 1

    if not corpus_rows:
        raise ValueError(f"在目录 {cdir} 的 .docx 文档中未能提取到任何三语三列表格段落。")
    if log_fn:
        log_fn(f"📚 已加载最新三语总库：{len(docxs)} 篇 .docx，共 {len(corpus_rows)} 个三语段落。")
    return corpus_rows, zh_map, en_map


def _load_old_docx_corpus_as_baseline(
    old_dir: Path,
    corpus_rows: Sequence[CorpusRow],
    zh_map: Dict[str, CorpusRow],
    en_map: Dict[str, CorpusRow],
    zh_index: "_FastParagraphIndex",
    corpus_index: "_FastParagraphIndex",
    log_fn: Optional[Callable[[str], None]] = None,
) -> List[BaselineEntry]:
    """
    Load an old `.docx` corpus directory (either 3-column trilingual `.docx` files or 1-column single-language
    `.docx` files) directly into `List[BaselineEntry]` paired 1-to-1 against `latest_corpus`.
    """
    odir = Path(old_dir).resolve()
    docxs = [
        p for p in sorted(odir.rglob("*.docx"))
        if not p.name.startswith(("~$", "."))
        and not any(k in str(p.relative_to(odir)) for k in _SKIP_DIR_KEYWORDS)
    ]
    if not docxs:
        raise ValueError(f"在旧版 Word 神话库目录中未找到任何 .docx 文档：{odir}")

    max_w = min(8, max(1, os.cpu_count() or 4))
    with ThreadPoolExecutor(max_workers=max_w) as ex:
        tri_per_file = list(ex.map(_read_single_corpus_docx, docxs))

    # Deduplicate by `ozn` (or `otn` when `ozn` is empty), keeping later sorted file
    dedup_records: Dict[str, Tuple[str, str, str, str, int]] = {}
    order_keys: List[str] = []

    has_trilingual = any(bool(fr) for fr in tri_per_file)
    if has_trilingual:
        for docx_p, f_rows in zip(docxs, tri_per_file):
            rel_s = str(docx_p.relative_to(odir)).replace("\\", "/")
            v_num = _infer_vol_num_from_corpus_rel_path(rel_s)
            for oz, oe, ot, _fn in f_rows:
                ozn = _norm_compare_text(oz)
                otn = _norm_compare_text(ot)
                if not otn or _is_non_quote_footnote_row(ozn, ot, otn):
                    continue
                k = f"zh:{ozn}" if ozn else f"tg:{otn}"
                if k not in dedup_records:
                    order_keys.append(k)
                dedup_records[k] = (oz, oe, ot, rel_s, v_num)
    else:
        with ThreadPoolExecutor(max_workers=max_w) as ex:
            plain_per_file = list(ex.map(_read_single_plain_docx_paras, docxs))
        for docx_p, p_rows in zip(docxs, plain_per_file):
            rel_s = str(docx_p.relative_to(odir)).replace("\\", "/")
            v_num = _infer_vol_num_from_corpus_rel_path(rel_s)
            for ot, _fn in p_rows:
                otn = _norm_compare_text(ot)
                if not otn:
                    continue
                k = f"tg:{otn}"
                if k not in dedup_records:
                    order_keys.append(k)
                dedup_records[k] = ("", "", ot, rel_s, v_num)

    entries: List[BaselineEntry] = []
    for r_idx, k in enumerate(order_keys):
        oz, oe, ot, rel_s, v_num = dedup_records[k]
        ozn = _norm_compare_text(oz)
        oen = _norm_compare_text(oe)
        otn = _norm_compare_text(ot)
        w_low = _extract_words_lower(otn)

        hit: Optional[CorpusRow] = zh_map.get(ozn) if ozn else None
        if hit is None and oen and len(oen) >= 20:
            hit = en_map.get(oen)
        if hit is None and ozn:
            zi, zsc = zh_index.find_best(ozn)
            if zi >= 0 and zsc >= 0.90:
                hit = corpus_rows[zi]
        if hit is None and not ozn and otn:
            ci, csc = corpus_index.find_best(otn)
            if ci >= 0 and csc >= 0.78:
                hit = corpus_rows[ci]

        be = BaselineEntry(
            row_idx=r_idx,
            sheet_row_num=r_idx + 1,
            old_zh=oz,
            old_en=oe,
            old_tgt=ot,
            old_zh_norm=ozn,
            old_en_norm=oen,
            old_tgt_norm=otn,
            rel_path=rel_s,
            vol_num=v_num,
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
            be.rel_path = hit.rel_path or rel_s
            be.vol_num = hit.vol_num or v_num
            be.changed = bool(otn and hit.tgt_norm and otn != hit.tgt_norm)
        else:
            be.latest_zh = oz
            be.latest_en = oe
            be.latest_tgt = ot
            be.latest_tgt_norm = otn
            be.src_file = Path(rel_s).name
            be.changed = False
        entries.append(be)

    if log_fn:
        log_fn(
            f"📂 已加载旧版 Word 神话库（{'三语表格' if has_trilingual else '单语段落'}）：{len(docxs)} 篇 .docx，"
            f"去重后共 {len(entries)} 个段落。"
        )
    return entries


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

    def find_best_with_context(
        self,
        norm_seg: str,
        doc_vols: Sequence[int],
        doc_src_files: Sequence[str],
        cite_vol: int = 0,
        sibling_src_files: Optional[Set[str]] = None,
        sibling_row_idxs: Optional[Sequence[int]] = None,
    ) -> Tuple[int, float]:
        """
        Disambiguate exact/fuzzy paragraph locks using citation volume (`cite_vol`) and sibling paragraphs
        under the same citation block (`sibling_src_files` / `sibling_row_idxs`), preventing short-sentence
        cross-chapter collisions (e.g. `P902` vs `P1073`).
        """
        if not norm_seg:
            return -1, 0.0
        exact_hits = self.find_exact_substring_hits(norm_seg)
        if exact_hits:
            if len(exact_hits) == 1:
                return exact_hits[0], 1.0

            def _exact_tie_key(doc_i: int) -> Tuple[int, int, int, int]:
                same_src = 1 if (sibling_src_files and doc_i < len(doc_src_files) and doc_src_files[doc_i] in sibling_src_files) else 0
                same_vol = 1 if (cite_vol > 0 and doc_i < len(doc_vols) and doc_vols[doc_i] == cite_vol) else 0
                near_sib = 0
                if sibling_row_idxs:
                    min_dist = min(abs(doc_i - s_i) for s_i in sibling_row_idxs)
                    near_sib = -min_dist if min_dist <= 30 else -999999
                return (same_src, same_vol, near_sib, -doc_i)

            chosen = max(exact_hits, key=_exact_tie_key)
            return chosen, 1.0

        # Non-exact: if cite_vol or sibling_src_files is available, check top candidates with context tie-break
        idx, sc = self.find_best(norm_seg)
        if idx < 0 or (cite_vol <= 0 and not sibling_src_files):
            return idx, sc
        if cite_vol > 0 and idx < len(doc_vols) and doc_vols[idx] > 0 and doc_vols[idx] != cite_vol:
            # Check if another high-scoring candidate matches `cite_vol` closely
            wlist = _extract_words_lower(norm_seg)
            wset = set(wlist)
            vote_counts: Counter[int] = Counter()
            if len(wlist) >= 4:
                for k in range(len(wlist) - 3):
                    g = (wlist[k], wlist[k + 1], wlist[k + 2], wlist[k + 3])
                    for doc_i in self.gram4_postings.get(g, ()):
                        vote_counts[doc_i] += 3
            for doc_i, _ in vote_counts.most_common(15):
                if doc_i < len(doc_vols) and doc_vols[doc_i] == cite_vol:
                    dw = self.words_lists[doc_i]
                    if dw:
                        sm = difflib.SequenceMatcher(None, dw, wlist, autojunk=False)
                        ar = sum(mb.size for mb in sm.get_matching_blocks()) / max(1, len(wlist))
                        ov = len(wset & self.word_sets[doc_i]) / max(1, len(wset))
                        alt_sc = max(ar, ov)
                        if alt_sc >= sc - 0.06 and alt_sc >= 0.62:
                            return doc_i, min(alt_sc, 0.99)
        return idx, sc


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
        ws_norm = "\n" if "\n" in raw_ws else (" " if raw_ws else "")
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


def _strip_cjk_punct_ws(s: str) -> str:
    return re.sub(r"[\s\u3000“”\"'‘’《》〈〉（）()\[\]【】—–\-….,!?;:，。！？；：]+", "", s or "")


def _compute_template_boundary_flags(
    tmpl_hint: Optional[TemplateSegmentHint],
    corpus_row: Optional[CorpusRow],
) -> Dict[str, bool]:
    """
    Compare `tmpl_hint.zh_seg` (or `en_seg`) against `corpus_row.zh` (or `en`) to determine:
      - `starts_at_para_start`: excerpt begins right at the start of the full corpus paragraph
      - `ends_at_para_end`: excerpt ends right at the end of the full corpus paragraph
      - `cut_after_colon`: excerpt starts immediately after a colon `：` / `:` in the corpus paragraph
      - `s1_editorial_rewrite`: Sentence 1 of `zh_seg` / `en_seg` modified words/subject vs `corpus_row`
    """
    flags = {
        "starts_at_para_start": False,
        "ends_at_para_end": False,
        "cut_after_colon": False,
        "s1_editorial_rewrite": False,
    }
    if tmpl_hint is None or corpus_row is None:
        return flags

    zh_seg = (tmpl_hint.zh_seg or "").strip()
    full_zh = (corpus_row.zh or "").strip()
    rem = (tmpl_hint.remarks or "").strip()

    if zh_seg and full_zh:
        zs_c = _strip_cjk_punct_ws(zh_seg)
        fz_c = _strip_cjk_punct_ws(full_zh)
        if len(zs_c) >= 8 and len(fz_c) >= 8:
            probe_head = zs_c[:min(14, len(zs_c))]
            probe_tail = zs_c[-min(14, len(zs_c)):]
            if fz_c.startswith(probe_head):
                flags["starts_at_para_start"] = True
            if fz_c.endswith(probe_tail):
                flags["ends_at_para_end"] = True

            # Check if `zh_seg` starts right after a colon in `full_zh`
            raw_head = re.sub(r"^[\s“\"'‘]+", "", zh_seg)[:10]
            if raw_head and raw_head in full_zh:
                pos_h = full_zh.find(raw_head)
                prefix_raw = full_zh[:pos_h].rstrip(' “"\'‘\t')
                if prefix_raw.endswith(("：", ":")):
                    flags["cut_after_colon"] = True

            # Check if Sentence 1 in `zh_seg` was editorially rewritten (not a verbatim substring of `full_zh`)
            m_s1 = re.search(r"[。！？!?]", zh_seg)
            zh_s1 = zh_seg[:m_s1.start()] if m_s1 else zh_seg
            zs1_c = _strip_cjk_punct_ws(zh_s1)
            if len(zs1_c) >= 6 and zs1_c not in fz_c:
                flags["s1_editorial_rewrite"] = True

    if any(k in rem for k in ("主语", "Original", "Excerpt", "修改")):
        flags["s1_editorial_rewrite"] = True
    return flags


def _locate_excerpt_slice_in_tokens(
    para_tokens: Sequence[MergeToken],
    book_tokens: Sequence[MergeToken],
    tmpl_hint: Optional[TemplateSegmentHint] = None,
    corpus_row: Optional[CorpusRow] = None,
) -> Tuple[int, int]:
    """
    Locate `[s_start, s_end)` in `para_tokens` corresponding to `book_tokens`
    using dominant-cluster matching (`autojunk=False`), local edge re-alignment,
    optional bilingual template boundary locks, and sentence/colon boundary snapping.
    """
    if not para_tokens or not book_tokens:
        return 0, len(para_tokens)
    if len(book_tokens) >= len(para_tokens) and [t.low for t in para_tokens] == [t.low for t in book_tokens]:
        return 0, len(para_tokens)

    t_flags = _compute_template_boundary_flags(tmpl_hint, corpus_row)

    p_low = [t.low for t in para_tokens]
    b_low = [t.low for t in book_tokens]
    sm = difflib.SequenceMatcher(None, p_low, b_low, autojunk=False)
    mblocks = [mb for mb in sm.get_matching_blocks() if mb.size > 0]
    if not mblocks:
        return 0, len(para_tokens)

    # 1. Dominant-cluster pruning: eliminate distant outlier matches (e.g. 2-3 words from a rewritten S1
    #    accidentally matching 300 words earlier in `para_tokens`, or 2 words matching 3 sentences after the end!)
    clusters: List[List[difflib.Match]] = [[mblocks[0]]]
    for mb in mblocks[1:]:
        prev = clusters[-1][-1]
        gap_a = mb.a - (prev.a + prev.size)
        gap_b = mb.b - (prev.b + prev.size)
        # Allow wider gap only if both `a` and `b` had a similarly sized retranslated sentence
        max_allowed_gap_a = max(24, gap_b * 2 + 18)
        if gap_a <= max_allowed_gap_a:
            clusters[-1].append(mb)
        else:
            clusters.append([mb])

    dom_cluster = max(clusters, key=lambda cl: sum(x.size for x in cl))
    # Still trim 1-token punctuation/article noise at exact cluster tips if stretched far
    while len(dom_cluster) >= 2 and dom_cluster[0].size <= 1 and (dom_cluster[1].a - dom_cluster[0].a) > (dom_cluster[1].b - dom_cluster[0].b) + 6:
        dom_cluster.pop(0)
    while len(dom_cluster) >= 2 and dom_cluster[-1].size <= 1 and (dom_cluster[-1].a - (dom_cluster[-2].a + dom_cluster[-2].size)) > (dom_cluster[-1].b - (dom_cluster[-2].b + dom_cluster[-2].size)) + 6:
        dom_cluster.pop()

    first_mb = dom_cluster[0]
    last_mb = dom_cluster[-1]

    # 2. Local left-edge window re-alignment: if `book_tokens[0]` was e.g. `'Amikor'` before omitted `'tehát'`,
    #    global `SequenceMatcher` may have matched `'amikor'` 200 words earlier (pruned above)! Re-align locally!
    if first_mb.b > 0 and first_mb.a > 0:
        win_start = max(0, first_mb.a - first_mb.b - 10)
        local_sm = difflib.SequenceMatcher(
            None,
            p_low[win_start:first_mb.a],
            b_low[0:first_mb.b],
            autojunk=False,
        )
        local_mbs = [
            difflib.Match(win_start + m.a, m.b, m.size)
            for m in local_sm.get_matching_blocks()
            if m.size > 0 and (first_mb.a - (win_start + m.a + m.size)) <= (first_mb.b - (m.b + m.size)) + 5
        ]
        if local_mbs:
            first_mb = local_mbs[0]

    # Local right-edge window re-alignment
    end_a = last_mb.a + last_mb.size
    end_b = last_mb.b + last_mb.size
    rem_b = len(book_tokens) - end_b
    if rem_b > 0 and end_a < len(para_tokens):
        win_end = min(len(para_tokens), end_a + rem_b + 10)
        local_r_sm = difflib.SequenceMatcher(
            None,
            p_low[end_a:win_end],
            b_low[end_b:],
            autojunk=False,
        )
        local_r_mbs = [
            difflib.Match(end_a + m.a, end_b + m.b, m.size)
            for m in local_r_sm.get_matching_blocks()
            if m.size > 0 and m.a <= m.b + 6
        ]
        if local_r_mbs:
            last_mb = local_r_mbs[-1]
            end_a = last_mb.a + last_mb.size
            end_b = last_mb.b + last_mb.size
            rem_b = len(book_tokens) - end_b

    # 3. Determine left boundary `s0` (snap cleanly to paragraph start, sentence boundary, or colon `:`!)
    if t_flags["starts_at_para_start"]:
        s0 = 0
    elif first_mb.b == 0:
        s0 = first_mb.a
        # Include immediately preceding opening quote if book didn't have it or corpus wraps sentence in quotes
    else:
        # Count how many full sentence-ending `.?!` marks precede `first_mb.b` in `book_tokens`
        # (e.g. `B02 P222` where Sentence 1 was completely retranslated so `first_mb` lands on Sentence 2!)
        skip_sent_ends = sum(
            1 for t in book_tokens[:first_mb.b] if t.core in (".", "!", "?", "。", "！", "？")
        )
        max_back = max(0, first_mb.a - max(first_mb.b * 3, 32))
        s0 = max_back
        found_sent_break = False
        for k in range(first_mb.a - 1, max_back - 1, -1):
            ck = para_tokens[k].core
            if ck in (".", "!", "?", "。", "！", "？", "…"):
                if skip_sent_ends > 0:
                    skip_sent_ends -= 1
                    continue
                cand_s0 = k + 1
                while cand_s0 < first_mb.a and para_tokens[cand_s0].core in ('”', '"', "»", "'", "’", ")", "）"):
                    cand_s0 += 1
                s0 = cand_s0
                found_sent_break = True
                break
            if ck in (";", "；") and skip_sent_ends == 0 and not t_flags["cut_after_colon"]:
                s0 = k + 1
                found_sent_break = True
                break
            if ck in (":", "：") and skip_sent_ends == 0:
                if t_flags["cut_after_colon"] or (
                    k >= first_mb.a - int(first_mb.b * 1.6) - 8
                    and any(ch.isupper() for ch in book_tokens[0].core[:2])
                ):
                    s0 = k + 1
                    found_sent_break = True
                    break
        if not found_sent_break and max_back == 0:
            s0 = 0

    # 4. Determine right boundary `s1` (STOP immediately at sentence end instead of spilling into next sentences!)
    if t_flags["ends_at_para_end"]:
        s1 = len(para_tokens)
    elif rem_b == 0:
        s1 = end_a
    elif rem_b == 1 and not any(ch.isalnum() for ch in book_tokens[-1].core):
        if end_a < len(para_tokens) and not any(ch.isalnum() for ch in para_tokens[end_a].core):
            s1 = end_a + 1
        else:
            s1 = end_a
    else:
        max_fwd = min(len(para_tokens), end_a + max(rem_b * 3, 28))
        s1 = min(len(para_tokens), end_a + rem_b)
        for k in range(end_a, max_fwd):
            if para_tokens[k].core in (".", "!", "?", "。", "！", "？"):
                cand_s1 = k + 1
                while cand_s1 < len(para_tokens) and para_tokens[cand_s1].core in ('”', '"', "»", "’", ")", "）"):
                    cand_s1 += 1
                s1 = cand_s1
                break

    s0 = max(0, min(s0, len(para_tokens)))
    s1 = max(s0, min(s1, len(para_tokens)))

    # 5. Guard against mid-sentence or preceding-sentence subject-borrowing false start (e.g. `B03 P546`, `PT_03 P1328`)
    if (
        0 < s0 < s1
        and not t_flags["starts_at_para_start"]
        and not t_flags["cut_after_colon"]
    ):
        sl_sents = _split_tokens_into_sentences(para_tokens[s0:s1])
        b_sents_loc = _split_tokens_into_sentences(book_tokens)
        if len(sl_sents) >= 2 and b_sents_loc and len(sl_sents) >= len(b_sents_loc) + 1:
            bs1_low = [t.low for t in book_tokens[b_sents_loc[0][0]:b_sents_loc[0][1]]]
            cs1_low = [t.low for t in para_tokens[s0 + sl_sents[0][0]:s0 + sl_sents[0][1]]]
            cs2_low = [t.low for t in para_tokens[s0 + sl_sents[1][0]:s0 + sl_sents[1][1]]]
            r_cs1 = difflib.SequenceMatcher(None, bs1_low, cs1_low, autojunk=False).ratio()
            r_cs2 = difflib.SequenceMatcher(None, bs1_low, cs2_low, autojunk=False).ratio()
            drop_first = (r_cs2 >= 0.52 and r_cs2 > r_cs1 + 0.12)
            if not drop_first and len(b_sents_loc) >= 2 and len(sl_sents) >= 3:
                bs2_low = [t.low for t in book_tokens[b_sents_loc[1][0]:b_sents_loc[1][1]]]
                cs3_low = [t.low for t in para_tokens[s0 + sl_sents[2][0]:s0 + sl_sents[2][1]]]
                r_b2_c2 = difflib.SequenceMatcher(None, bs2_low, cs2_low, autojunk=False).ratio()
                r_b2_c3 = difflib.SequenceMatcher(None, bs2_low, cs3_low, autojunk=False).ratio()
                if r_b2_c3 >= 0.80 and r_b2_c2 < 0.45 and r_cs1 < 0.50:
                    drop_first = True
            if drop_first:
                s0 = s0 + sl_sents[1][0]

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
            model=model_name or "gemini-3.5-flash-lite",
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
    model_name: str = "gemini-3.5-flash-lite",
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

def _split_tokens_into_sentences(tokens: Sequence[MergeToken]) -> List[Tuple[int, int]]:
    """
    Split `tokens` into `[start, end)` complete sentence spans at `.`, `!`, `?`, `。`, `！`, `？`
    (and `\n` hard breaks or sentence-ending `…`), without breaking abbreviations (`vol.`, `Т.1`, `Sr.`, etc.)
    or consuming the next sentence's opening quotation mark.
    """
    spans: List[Tuple[int, int]] = []
    n = len(tokens)
    if n == 0:
        return spans
    cur_s = 0
    i = 0
    closing_set = frozenset({'”', '"', "»", "’", "'", ")", "）", "】", "』", "」", "›"})
    end_punct_set = frozenset({".", "!", "?", "。", "！", "？"})

    while i < n:
        ck = tokens[i].core
        # 1. Hard newline break right after `tokens[i]` (when not already handled by sentence end)
        if "\n" in tokens[i].ws and ck not in end_punct_set and ck != "…":
            spans.append((cur_s, i + 1))
            cur_s = i + 1
            i += 1
            continue

        # 2. Standard sentence-ending punctuation
        if ck in end_punct_set:
            prev_core = tokens[i - 1].core if i > 0 else ""
            prev_low = tokens[i - 1].low if i > 0 else ""
            if ck == "." and (prev_low in _ABBREV_LOW_SET or (len(prev_core) == 1 and prev_core.isupper())):
                if "\n" not in tokens[i].ws:
                    i += 1
                    continue
            j = i + 1
            # Consume consecutive sentence-ending punctuation (`...`, `?!`, `!?`, `.…`)
            while j < n and tokens[j - 1].ws == "" and tokens[j].core in (end_punct_set | {"…"}):
                j += 1
            # Consume attached closing quotes/brackets (`ws == ""` on preceding token prevents eating next sentence's opening `"`)
            while j < n and tokens[j - 1].ws == "" and tokens[j].core in closing_set:
                j += 1
            spans.append((cur_s, j))
            cur_s = j
            i = j
            continue

        # 3. Ellipsis `…` acting as sentence terminator (end of text, before `\n`, or followed by uppercase sentence start)
        if ck == "…":
            j = i + 1
            while j < n and tokens[j - 1].ws == "" and tokens[j].core == "…":
                j += 1
            while j < n and tokens[j - 1].ws == "" and tokens[j].core in closing_set:
                j += 1
            is_sent_end = (j == n) or ("\n" in tokens[j - 1].ws)
            if not is_sent_end and j < n:
                nxt = tokens[j].core
                if nxt in ("“", "«", "„") and j + 1 < n:
                    nxt = tokens[j + 1].core
                if nxt and nxt[:1].isalpha() and nxt[:1].isupper():
                    is_sent_end = True
            if is_sent_end:
                spans.append((cur_s, j))
                cur_s = j
                i = j
                continue

        i += 1
    if cur_s < n:
        spans.append((cur_s, n))
    return spans


def _tokens_match_modulo_dash_and_init_case(
    a_toks: Sequence[MergeToken],
    b_toks: Sequence[MergeToken],
    allow_init_case_diff: bool = False,
) -> bool:
    if len(a_toks) != len(b_toks):
        return False
    for idx_t, (ta, tb) in enumerate(zip(a_toks, b_toks)):
        if ta.core == tb.core:
            continue
        if ta.core in ("–", "—", "-") and tb.core in ("–", "—", "-"):
            continue
        if idx_t == 0 and allow_init_case_diff and ta.low == tb.low:
            continue
        return False
    return True


def _check_opening_connector_omission(
    b_s1: Sequence[MergeToken],
    c_s1: Sequence[MergeToken],
) -> bool:
    """
    Return True if `b_s1` (Book Sentence 1) and `c_s1` (Corpus Sentence 1) are identical
    EXCEPT `b_s1` omitted 1..4 discourse-connector / transitional tokens (and optional comma/colon/dash)
    within the first 8 tokens of `c_s1` (covers both word-0 connectors like `So,` / `Освен това,` and
    2nd-5th position Wackernagel connectors like Hungarian `tehát`, `például`, `ezért`, `azonban`, `viszont`!).
    """
    if not b_s1 or not c_s1:
        return False
    if len(c_s1) <= len(b_s1) or (len(c_s1) - len(b_s1)) > 5:
        return False
    b_alpha_cnt = sum(1 for t in b_s1 if any(ch.isalpha() for ch in t.core))
    if b_alpha_cnt < 4:
        return False

    c_low = [t.low for t in c_s1]
    b_low = [t.low for t in b_s1]
    sm = difflib.SequenceMatcher(None, c_low, b_low, autojunk=False)
    deleted_words = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            # Verify exact case match on non-initial tokens (allowing dash equivalence)
            for off in range(i2 - i1):
                ca = c_s1[i1 + off].core
                ba = b_s1[j1 + off].core
                if ca == ba:
                    continue
                if ca in ("–", "—", "-") and ba in ("–", "—", "-"):
                    continue
                if (i1 + off == 0 or j1 + off == 0) and ca.lower() == ba.lower():
                    continue
                return False
        elif tag == "delete":
            if i2 > 8:
                return False
            for ct in c_s1[i1:i2]:
                if any(ch.isalnum() for ch in ct.core):
                    if ct.low not in _MULTILINGUAL_CONNECTOR_WORDS:
                        return False
                    deleted_words += 1
                elif ct.core not in (",", "，", ":", "：", ";", "；", "–", "—", "-"):
                    return False
        else:
            return False

    return 1 <= deleted_words <= 4


def _needs_closing_quote_preserved(book_clean: str, corp_slice: Sequence[MergeToken]) -> Tuple[str, bool]:
    """
    If `book_clean` ended with a closing quotation mark (`”`, `»`, `"`) — either at the very end (`szeretetét.”`)
    or immediately before terminal punctuation (`Criador”.` in Portuguese/British/French punctuation) —
    balancing an opening quote inside `book_clean`, while `corp_slice` omitted that closing quote,
    return `(closing_quote_char, before_terminal_punct)`. Otherwise return `("", False)`.
    """
    bs = (book_clean or "").rstrip()
    if not bs or not corp_slice:
        return "", False

    q_ch = ""
    before_punct = False
    body = ""
    tail_cores = [t.core for t in corp_slice[-2:]]

    if bs[-1] in ('”', '»', '"'):
        q_ch = bs[-1]
        if corp_slice[-1].core == q_ch or corp_slice[-1].core.endswith(q_ch):
            return "", False
        body = bs[:-1]
    elif len(bs) >= 2 and bs[-2] in ('”', '»', '"') and bs[-1] in (".", "!", "?", "。", "！", "？"):
        q_ch = bs[-2]
        before_punct = True
        if q_ch in tail_cores or any(c.endswith(q_ch) for c in tail_cores):
            return "", False
        body = bs[:-2]
    else:
        return "", False

    if q_ch == "”" and ("„" in body or "“" in body):
        if body.count("„") + body.count("“") > body.count("”"):
            return q_ch, before_punct
    elif q_ch == "»" and "«" in body and body.count("«") > body.count("»"):
        return q_ch, before_punct
    elif q_ch == '"' and (body.count('"') % 2 == 1):
        return q_ch, before_punct
    return "", False


def _s1_has_opening_divergence(
    b_s1: Sequence[MergeToken],
    c_s1: Sequence[MergeToken],
    prefix_words: int = 4,
) -> bool:
    """
    Return True if Sentence 1 diverges in its opening words (e.g. subject rewrite or connector adaptation),
    and False if at least the first `prefix_words` word tokens match identically (meaning the edit is a genuine
    mid/late-sentence retranslation such as `Ele opera... -> Deus opera...` rather than a subject adaptation).
    """
    bw = [t.low for t in b_s1 if any(ch.isalnum() for ch in t.core)]
    cw = [t.low for t in c_s1 if any(ch.isalnum() for ch in t.core)]
    if len(bw) >= prefix_words and len(cw) >= prefix_words and bw[:prefix_words] == cw[:prefix_words]:
        return False
    return True


def _merge_token_sequences_clean(
    b_tokens: Sequence[MergeToken],
    c_tokens: Sequence[MergeToken],
    base_rpr: Optional[ET.Element],
    protect_single_proper_subject: bool = False,
) -> Tuple[List[Tuple[MergeToken, bool]], int, int, List[Tuple[str, str]]]:
    """
    Token-level merge of `b_tokens` toward `c_tokens` without multi-word mid-sentence splicing bugs:
      - Preserves dash style (`—` vs `–`) and token-0 capitalization if `b_tokens[0]` was uppercase.
      - Preserves local `FootnoteAtom`s on replaced spans.
    """
    emit_items: List[Tuple[MergeToken, bool]] = []
    preserved_cnt = 0
    applied_updates = 0
    suspected_subjects: List[Tuple[str, str]] = []

    c_cores = [t.core for t in c_tokens]
    b_cores = [t.core for t in b_tokens]
    sm = difflib.SequenceMatcher(None, c_cores, b_cores, autojunk=False)

    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for off in range(i2 - i1):
                bt = copy.copy(b_tokens[j1 + off])
                if i1 + off < len(c_tokens) - 1:
                    bt.ws = c_tokens[i1 + off].ws
                emit_items.append((bt, False))
            continue

        c_sub = c_tokens[i1:i2]
        b_sub = b_tokens[j1:j2]

        if (
            j1 == 0
            and len(c_sub) == 1
            and len(b_sub) == 1
            and _is_pure_initial_case_edit(c_sub[0].core, b_sub[0].core) == "upper"
        ):
            bt0 = copy.copy(b_sub[0])
            bt0.ws = c_sub[0].ws if len(c_tokens) > 1 else bt0.ws
            emit_items.append((bt0, False))
            preserved_cnt += 1
            continue

        if len(c_sub) == 1 and len(b_sub) == 1 and c_sub[0].core in ("–", "—", "-") and b_sub[0].core in ("–", "—"):
            bt_d = copy.copy(b_sub[0])
            bt_d.ws = c_sub[0].ws
            emit_items.append((bt_d, False))
            preserved_cnt += 1
            continue

        # Only protect single capitalized proper noun replacing a single pronoun at sentence start if requested
        if protect_single_proper_subject and j1 <= 2:
            c_words = [t for t in c_sub if any(ch.isalpha() for ch in t.core)]
            b_words = [t for t in b_sub if any(ch.isalpha() for ch in t.core)]
            if (
                len(c_words) == 1
                and len(b_words) == 1
                and c_words[0].low in _PRONOUN_LOW_SET
                and b_words[0].low not in _PRONOUN_LOW_SET
                and b_words[0].core[:1].isupper()
            ):
                for bt in b_sub:
                    emit_items.append((copy.copy(bt), False))
                preserved_cnt += 1
                b_sent = _extract_local_sentence_around_token(b_tokens, min(j1, len(b_tokens) - 1))
                c_sent = _extract_local_sentence_around_token(c_tokens, min(i1, len(c_tokens) - 1))
                suspected_subjects.append((b_sent, c_sent))
                continue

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
        applied_updates += 1

    return emit_items, preserved_cnt, applied_updates, suspected_subjects


def _verify_ai_text_grounded_in_corpus(
    ai_text: str,
    corpus_tgt: str,
    book_s1_text: str = "",
) -> bool:
    """
    Ensure `ai_text` is 100% grounded in official `corpus_tgt` (or `book_s1_text` + `corpus_tgt`),
    allowing only initial-letter capitalization and optional terminal closing quote (`”`, `»`, `"`).
    Prevents any AI hallucination on canonical texts!
    """
    cand = _norm_compare_text(ai_text).rstrip('”»"')
    corp_n = _norm_compare_text(corpus_tgt)
    if not cand or not corp_n:
        return False
    if cand in corp_n or (cand[:1].lower() + cand[1:]) in corp_n:
        return True
    if book_s1_text:
        bs1_n = _norm_compare_text(book_s1_text)
        if bs1_n and cand.startswith(bs1_n):
            rem = cand[len(bs1_n):].lstrip()
            if not rem or rem in corp_n or (rem[:1].lower() + rem[1:]) in corp_n:
                return True
    return False


def _call_ai_mode_b_arbiter_single(
    book_text: str,
    cand_slice_text: str,
    corpus_row: CorpusRow,
    tmpl_hint: Optional[TemplateSegmentHint],
    api_key_pool: Any,
    model_name: str,
    api_mode: str = "auto",
) -> Optional[Dict[str, str]]:
    """
    Invoke Gemini AI (`call_gemini_json` across arbitrary-sized `api_key_pool`) to adjudicate
    hard excerpt boundaries, Wackernagel connector deletions, and opening subject adaptations!
    """
    if api_key_pool is None or not callable(call_gemini_json):
        return None

    sys_instruction = (
        "你是多语种摘编书籍改点同步与边界裁决专家。任务是将《最新三语总库》中的真实译文修订同步到《单语书节选片段》（old_book_excerpt），同时严格保护单语书成书时的【截取起止边界】、【删去句首/句中连接词】与【补充/改写句首主语】。\n"
        "请严格遵守以下 4 条裁决准则，返回 JSON：\n"
        "1. NO_UPDATE_KEEP_BOOK：如果单语书片段与最新总库对应部分在意思和译法上并无实质修订，差异仅仅是因为单语书节选时删去了连接词（如英文 So/For example/However，或匈牙利语/德语等夹在句中第2~4词位置的 tehát/például/ezért/azonban/viszont 等）、删去了 `, mások;`（are different;），或在节选开头补充/浓缩了明确主语（如把代词或长铺垫改为 `Minden ember...`、`A házasság...`、`A becsületes ember...`、`Hogyan érheted el, hogy...`），请返回 decision='NO_UPDATE_KEEP_BOOK'，updated_text 留空！绝不要把删掉的连词改回去，也绝不要把改好的主语冲掉！\n"
        "2. KEEP_BOOK_S1_UPDATE_REST：如果单语书片段的【第一句】做了上述改主语/删连词微调（且第一句本身无需重译），但【后面的句子】在最新总库中确实发生了译文更新，请返回 decision='KEEP_BOOK_S1_UPDATE_REST'，并在 updated_text 中输出【保留单语书原第一句 + 拼接最新总库对应后续句子（严格停在节选结尾句，绝不多截后面的句子）】的完整外文文本！\n"
        "3. APPLY_UPDATED_EXCERPT：如果单语书并未改写主语（可结合提供的《中英摘编参考》确认：例如中文摘编本来就是原段正开头或冒号 `：` 后原样截取），只是旧版译文与最新总库译文不同（如 `Csak szavakban vagytok hűségesek` 更新为 `Hűségetek nem több üres szavaknál`），请从 `latest_corpus_target_full` 中精准截取与 `old_book_excerpt`（及中英摘编参考）语义范围 100% 对应的外文片段填入 updated_text（注意：绝不能把冒号前的半句或结尾之后未摘取的句子带进来！若从冒号/分号后开始截取，首字母必须大写；若原片段末尾有闭合引号 `”` 需保留），返回 decision='APPLY_UPDATED_EXCERPT'！updated_text 的正文词句必须100%取自 latest_corpus_target_full，严禁自行自由翻译！\n"
        "4. AMBIGUOUS_NEEDS_HUMAN_COMMENT：如果同一句话既包含复杂的跨句提主语改写，同时最新总库又对这句话的核心词句做了大幅重译，导致自动拼接可能语义不通或丢失主语，请返回 decision='AMBIGUOUS_NEEDS_HUMAN_COMMENT'，并在 reason_zh 用简明中文写明原因供插入 Word 批注人工核对。\n"
        '输出严格 JSON 格式：{"decision": "...", "updated_text": "...", "reason_zh": "..."}'
    )

    tmpl_block = ""
    if tmpl_hint is not None and (tmpl_hint.zh_seg or tmpl_hint.en_seg or tmpl_hint.remarks):
        tmpl_block = (
            f"\n【中英摘编精确范围参考（用于100%锁定起止边界与是否改主语）】\n"
            f"- 摘编中文：{tmpl_hint.zh_seg}\n"
            f"- 摘编英文：{tmpl_hint.en_seg}\n"
            f"- 摘编备注：{tmpl_hint.remarks or '无'}\n"
        )

    user_prompt = (
        f"【最新三语总库·完整中文】：\n{corpus_row.zh}\n\n"
        f"【最新三语总库·完整英文】：\n{corpus_row.en}\n"
        f"{tmpl_block}\n"
        f"【最新三语总库·完整外文 (latest_corpus_target_full)】：\n{corpus_row.tgt}\n\n"
        f"【单语书当前外文片段 (old_book_excerpt)】：\n{book_text}\n\n"
        f"【初步定位切片参考】：\n{cand_slice_text}\n"
    )

    resp: Any = None
    last_err: Optional[Exception] = None
    for attempt in range(4):
        try:
            resp = call_gemini_json(
                api_key=api_key_pool,
                model=model_name or "gemini-3.5-flash-lite",
                system_instruction=sys_instruction,
                user_prompt=user_prompt,
                api_mode=api_mode or "auto",
            )
            last_err = None
            break
        except Exception as ex:
            last_err = ex
            err_s = str(ex)
            if attempt < 3 and any(code in err_s for code in ("429", "503", "超时", "繁忙", "额度", "timeout", "Timeout")):
                time.sleep(2.2 * (attempt + 1))
                continue
            raise
    if last_err is not None:
        raise last_err
    if not isinstance(resp, dict):
        return None
    return {
        "decision": str(resp.get("decision") or "").strip(),
        "updated_text": str(resp.get("updated_text") or "").strip(),
        "reason_zh": str(resp.get("reason_zh") or "").strip(),
    }


def _direct_corpus_merge_segment(
    seg: RichSegment,
    base_rpr: Optional[ET.Element],
    c_toks: Sequence[MergeToken],
    c0: int,
    c1: int,
    book_meta: Tuple[str, int, str],
    corpus_row: Optional[CorpusRow] = None,
    ai_verdict: Optional[Dict[str, str]] = None,
) -> RenderedSegmentPlan:
    """
    Upgraded Mode B (`direct_corpus`) merger:
      - Auto-capitalizes post-colon/semicolon excerpt starts (`: mivel` -> `Mivel`)
      - Preserves balancing closing quote at excerpt end (`szeretetét.”`)
      - Detects & preserves both word-0 and in-sentence (Wackernagel) discourse connector deletions (`tehát`, `például`, `azonban`, etc.)
      - Protects Sentence-1 editorial subject/opening adaptations (via AI verdict, bilingual template hint, and unchanged-body invariant)
      - Replaces updated sentences cleanly without mid-sentence pronoun splice corruption!
    """
    lead_m = re.match(r"^(\s*)", seg.clean_text)
    trail_m = re.search(r"(\s*)$", seg.clean_text)
    leading_ws = lead_m.group(1) if lead_m else ""
    trailing_ws = trail_m.group(1) if trail_m and seg.clean_text.strip() else ""

    b_tokens = _tokenize_rich_segment(seg, fallback_rpr=base_rpr)
    raw_slice = list(c_toks[c0:c1])
    if not b_tokens or not raw_slice:
        return RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text)

    # 1. Post-colon / sub-clause excerpt start capitalization (e.g. `: mivel Ő...` -> `Mivel Ő...` in B01 P210)
    corp_slice: List[MergeToken] = [copy.copy(t) for t in raw_slice]
    if (
        c0 > 0
        and c_toks[c0 - 1].core in (":", "：", ";", "；", ",", "，", "—", "–")
        and b_tokens[0].core[:1].isupper()
        and corp_slice[0].core[:1].islower()
    ):
        corp_slice[0].core = _apply_initial_case(corp_slice[0].core, "upper")

    # 2. Preserve balancing closing quote at end of mid-paragraph excerpt (`B05 P1222` `szeretetét.”`, `PT_05 P1222` `Criador”.`)
    closing_q, before_punct = _needs_closing_quote_preserved(seg.clean_text, corp_slice)
    if closing_q:
        if before_punct and len(corp_slice) >= 1 and corp_slice[-1].core in (".", "!", "?", "。", "！", "？"):
            term_tok = corp_slice[-1]
            if len(corp_slice) >= 2:
                corp_slice[-2].ws = ""
            term_tok.ws = ""
            q_tok = MergeToken(
                core=closing_q,
                ws="",
                low=closing_q,
                char_start=term_tok.char_start,
                char_end=term_tok.char_start,
                rpr=b_tokens[-2].rpr if len(b_tokens) >= 2 and b_tokens[-2].rpr is not None else base_rpr,
            )
            corp_slice.insert(len(corp_slice) - 1, q_tok)
        else:
            corp_slice[-1].ws = ""
            corp_slice.append(MergeToken(
                core=closing_q,
                ws="",
                low=closing_q,
                char_start=corp_slice[-1].char_end,
                char_end=corp_slice[-1].char_end,
                rpr=b_tokens[-1].rpr or base_rpr,
            ))
    else:
        corp_slice[-1].ws = ""

    # Fast check: already identical after post-colon cap & closing-quote normalization?
    if _tokens_match_modulo_dash_and_init_case(b_tokens, corp_slice, allow_init_case_diff=True):
        return RenderedSegmentPlan(
            updated=False,
            merged_clean_text=seg.clean_text,
            preserved_edits_count=1 if [t.core for t in b_tokens] != [t.core for t in raw_slice] else 0,
        )

    b_sents = _split_tokens_into_sentences(b_tokens)
    c_sents = _split_tokens_into_sentences(corp_slice)
    b_s1 = b_tokens[b_sents[0][0]:b_sents[0][1]] if b_sents else b_tokens
    c_s1 = corp_slice[c_sents[0][0]:c_sents[0][1]] if c_sents else corp_slice
    b_rest = b_tokens[b_sents[0][1]:] if len(b_sents) >= 2 else []
    c_rest = corp_slice[c_sents[0][1]:] if len(c_sents) >= 2 else []

    # 3. Handle AI Verdict first if Gemini AI adjudicated this segment!
    if ai_verdict is not None:
        dec = ai_verdict.get("decision", "")
        ai_txt = ai_verdict.get("updated_text", "").strip()
        ai_reason = ai_verdict.get("reason_zh", "").strip()

        if dec == "NO_UPDATE_KEEP_BOOK":
            # Protect Sentence 1's adaptation, AND if later sentences (`S2..end`) are 1-to-1 aligned and have real corpus updates, still apply `S2..end`!
            if (
                len(b_sents) >= 2
                and len(c_sents) == len(b_sents)
                and not _tokens_match_modulo_dash_and_init_case(b_rest, c_rest, allow_init_case_diff=False)
            ):
                emit_s1_ai: List[Tuple[MergeToken, bool]] = [(copy.copy(t), False) for t in b_s1]
                if emit_s1_ai and c_rest:
                    emit_s1_ai[-1][0].ws = " "
                emit_rest_ai, pres_rai, app_rai, _ = _merge_token_sequences_clean(
                    b_rest, c_rest, base_rpr=base_rpr, protect_single_proper_subject=False
                )
                if app_rai > 0:
                    merged_clean_nai, pieces_nai = _assemble_pieces_from_emit_items(
                        emit_s1_ai + emit_rest_ai, leading_ws=leading_ws, trailing_ws=trailing_ws, default_rpr=base_rpr
                    )
                    changed_nai = (_norm_ws_only(merged_clean_nai) != _norm_ws_only(seg.clean_text))
                    return RenderedSegmentPlan(
                        updated=changed_nai,
                        merged_clean_text=merged_clean_nai if changed_nai else seg.clean_text,
                        pieces=pieces_nai if changed_nai else [],
                        preserved_edits_count=1 + pres_rai,
                        in_excerpt_changed=changed_nai,
                    )
            return RenderedSegmentPlan(
                updated=False,
                merged_clean_text=seg.clean_text,
                preserved_edits_count=1,
            )
        if dec == "AMBIGUOUS_NEEDS_HUMAN_COMMENT":
            m_item = {
                "book_name": book_meta[0],
                "para_idx": book_meta[1],
                "citation": book_meta[2],
                "book_snippet": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                "old_snippet": _tokens_slice_surface(b_s1),
                "new_snippet": _tokens_slice_surface(corp_slice),
                "suggested_text": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                "reason": ai_reason or "涉及复杂截取/改主语且总库同句存在译文差异，已原样保留并请人工核对",
                "zh_ref": seg.tmpl_hint.zh_seg if seg.tmpl_hint else "",
            }
            return RenderedSegmentPlan(
                updated=False,
                merged_clean_text=seg.clean_text,
                preserved_edits_count=1,
                manual_review_item=m_item,
                in_excerpt_changed=True,
            )
        if dec == "KEEP_BOOK_S1_UPDATE_REST" and len(b_sents) >= 2 and len(c_sents) == len(b_sents) and len(b_tokens) > 180:
            # If `corp_slice` ALREADY stripped a pre-comma/colon ordinal/connector (`Másodszor, tudnotok...` -> `Tudnotok...`)
            # so `b_s1` and `c_s1` already share the exact same opening words, merge `b_s1 -> c_s1` too so mid-S1 updates (`szeret -> kedvel`) aren't lost!
            if len(b_s1) >= 3 and len(c_s1) >= 3 and [t.low for t in b_s1[:3]] == [t.low for t in c_s1[:3]]:
                emit_all_kl, pres_akl, app_akl, _ = _merge_token_sequences_clean(
                    b_tokens, corp_slice, base_rpr=base_rpr, protect_single_proper_subject=False
                )
                if app_akl > 0:
                    merged_clean_akl, pieces_akl = _assemble_pieces_from_emit_items(
                        emit_all_kl, leading_ws=leading_ws, trailing_ws=trailing_ws, default_rpr=base_rpr
                    )
                    changed_akl = (_norm_ws_only(merged_clean_akl) != _norm_ws_only(seg.clean_text))
                    return RenderedSegmentPlan(
                        updated=changed_akl,
                        merged_clean_text=merged_clean_akl if changed_akl else seg.clean_text,
                        pieces=pieces_akl if changed_akl else [],
                        preserved_edits_count=max(1, pres_akl),
                        in_excerpt_changed=changed_akl,
                    )
            emit_s1_long: List[Tuple[MergeToken, bool]] = [(copy.copy(t), False) for t in b_s1]
            if emit_s1_long and c_rest:
                emit_s1_long[-1][0].ws = " "
            emit_rest_long, pres_rl, app_rl, _ = _merge_token_sequences_clean(
                b_rest, c_rest, base_rpr=base_rpr, protect_single_proper_subject=False
            )
            if app_rl > 0:
                merged_clean_kl, pieces_kl = _assemble_pieces_from_emit_items(
                    emit_s1_long + emit_rest_long, leading_ws=leading_ws, trailing_ws=trailing_ws, default_rpr=base_rpr
                )
                changed_kl = (_norm_ws_only(merged_clean_kl) != _norm_ws_only(seg.clean_text))
                return RenderedSegmentPlan(
                    updated=changed_kl,
                    merged_clean_text=merged_clean_kl if changed_kl else seg.clean_text,
                    pieces=pieces_kl if changed_kl else [],
                    preserved_edits_count=1 + pres_rl,
                    in_excerpt_changed=changed_kl,
                )
        if dec in ("APPLY_UPDATED_EXCERPT", "KEEP_BOOK_S1_UPDATE_REST") and ai_txt and corpus_row is not None:
            b_s1_str = _tokens_slice_surface(b_s1)
            if closing_q and not ai_txt.endswith(closing_q):
                ai_txt = ai_txt + closing_q
            if _verify_ai_text_grounded_in_corpus(ai_txt, corpus_row.tgt, book_s1_text=b_s1_str if dec == "KEEP_BOOK_S1_UPDATE_REST" else ""):
                ai_toks = _tokenize_plain_with_footnotes(ai_txt)
                if ai_toks:
                    if b_tokens[0].core[:1].isupper() and ai_toks[0].core[:1].islower():
                        probe_pos = corpus_row.tgt.find(ai_txt[: min(40, len(ai_txt))])
                        prev_non_ws = corpus_row.tgt[:probe_pos].rstrip()[-1:] if probe_pos > 0 else ""
                        if prev_non_ws in (":", "：", ";", "；", ",", "，", "—", "–") or (
                            c0 > 0 and c_toks[c0 - 1].core in (":", "：", ";", "；", ",", "，", "—", "–")
                        ):
                            ai_toks[0].core = _apply_initial_case(ai_toks[0].core, "upper")
                    emit_ai, pres_ai, app_ai, _ = _merge_token_sequences_clean(
                        b_tokens, ai_toks, base_rpr=base_rpr, protect_single_proper_subject=False
                    )
                    if dec == "KEEP_BOOK_S1_UPDATE_REST":
                        pres_ai = max(1, pres_ai)
                    if app_ai > 0:
                        merged_clean_ai, pieces_ai = _assemble_pieces_from_emit_items(
                            emit_ai, leading_ws=leading_ws, trailing_ws=trailing_ws, default_rpr=base_rpr
                        )
                        changed_ai = (_norm_ws_only(merged_clean_ai) != _norm_ws_only(seg.clean_text))
                        return RenderedSegmentPlan(
                            updated=changed_ai,
                            merged_clean_text=merged_clean_ai if changed_ai else seg.clean_text,
                            pieces=pieces_ai if changed_ai else [],
                            preserved_edits_count=pres_ai,
                            in_excerpt_changed=changed_ai,
                        )
                    return RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text, preserved_edits_count=pres_ai)

    # 4. Deterministic Rule A: Opening / Wackernagel Connector Omission (`tehát`, `például`, `ezért`, `azonban`, `viszont`, etc.)
    if _check_opening_connector_omission(b_s1, c_s1):
        if _tokens_match_modulo_dash_and_init_case(b_rest, c_rest, allow_init_case_diff=False):
            return RenderedSegmentPlan(
                updated=False,
                merged_clean_text=seg.clean_text,
                preserved_edits_count=1,
            )
        # Sentence 1 omitted a connector, while later sentences (`b_rest` -> `c_rest`, e.g. `B05 P432`) updated!
        emit_s1: List[Tuple[MergeToken, bool]] = [(copy.copy(t), False) for t in b_s1]
        if emit_s1 and b_rest:
            emit_s1[-1][0].ws = " "
        emit_rest, pres_r, app_r, _ = _merge_token_sequences_clean(
            b_rest, c_rest, base_rpr=base_rpr, protect_single_proper_subject=False
        )
        full_emit = emit_s1 + emit_rest
        merged_clean_c, pieces_c = _assemble_pieces_from_emit_items(
            full_emit, leading_ws=leading_ws, trailing_ws=trailing_ws, default_rpr=base_rpr
        )
        changed_c = (_norm_ws_only(merged_clean_c) != _norm_ws_only(seg.clean_text))
        return RenderedSegmentPlan(
            updated=changed_c,
            merged_clean_text=merged_clean_c if changed_c else seg.clean_text,
            pieces=pieces_c if changed_c else [],
            preserved_edits_count=1 + pres_r,
            in_excerpt_changed=changed_c,
        )

    # 5. Deterministic Rule B: Editorial Subject / Clause Adaptation on Sentence 1
    if len(c_sents) > len(b_sents) and len(c_sents) >= 3 and len(b_sents) >= 2:
        bs1_l = [t.low for t in b_s1]
        cs1_l = [t.low for t in c_s1]
        cs2_l = [t.low for t in corp_slice[c_sents[1][0]:c_sents[1][1]]]
        r1 = difflib.SequenceMatcher(None, bs1_l, cs1_l, autojunk=False).ratio()
        r2 = difflib.SequenceMatcher(None, bs1_l, cs2_l, autojunk=False).ratio()
        align_shift = (r2 > r1 + 0.10 and r2 >= 0.45)
        if not align_shift:
            bs2_l = [t.low for t in b_tokens[b_sents[1][0]:b_sents[1][1]]]
            cs3_l = [t.low for t in corp_slice[c_sents[2][0]:c_sents[2][1]]]
            r_b2_c2 = difflib.SequenceMatcher(None, bs2_l, cs2_l, autojunk=False).ratio()
            r_b2_c3 = difflib.SequenceMatcher(None, bs2_l, cs3_l, autojunk=False).ratio()
            if r_b2_c3 >= 0.80 and r_b2_c2 < 0.45 and r1 < 0.50:
                align_shift = True
        if align_shift:
            corp_slice = corp_slice[c_sents[1][0]:]
            c_sents = _split_tokens_into_sentences(corp_slice)
            c_s1 = corp_slice[c_sents[0][0]:c_sents[0][1]] if c_sents else corp_slice
            c_rest = corp_slice[c_sents[0][1]:] if len(c_sents) >= 2 else []

    t_flags = _compute_template_boundary_flags(seg.tmpl_hint, corpus_row)
    rest_unchanged = bool(len(b_sents) >= 2 and len(b_rest) >= 12 and _tokens_match_modulo_dash_and_init_case(b_rest, c_rest))
    s1_diverged = not _tokens_match_modulo_dash_and_init_case(b_s1, c_s1, allow_init_case_diff=True)
    opening_div = _s1_has_opening_divergence(b_s1, c_s1)

    if s1_diverged and (t_flags["s1_editorial_rewrite"] or (rest_unchanged and c0 > 0 and opening_div)):
        if rest_unchanged:
            # S2..end are 100% untouched in corpus & S1 is a mid-paragraph excerpt/subject adaptation -> keep as-is!
            return RenderedSegmentPlan(
                updated=False,
                merged_clean_text=seg.clean_text,
                preserved_edits_count=1,
            )
        if t_flags["s1_editorial_rewrite"] and len(b_sents) >= 2 and len(c_sents) >= 2:
            # E.g. `B05 P1758`: S1 was rewritten (`Péter kiváló ember volt...`), S2..end updated in corpus!
            emit_s1_keep: List[Tuple[MergeToken, bool]] = [(copy.copy(t), False) for t in b_s1]
            if emit_s1_keep and c_rest:
                emit_s1_keep[-1][0].ws = " "
            emit_rest_u, pres_ru, app_ru, _ = _merge_token_sequences_clean(
                b_rest, c_rest, base_rpr=base_rpr, protect_single_proper_subject=False
            )
            if app_ru > 0:
                merged_clean_s1k, pieces_s1k = _assemble_pieces_from_emit_items(
                    emit_s1_keep + emit_rest_u, leading_ws=leading_ws, trailing_ws=trailing_ws, default_rpr=base_rpr
                )
                changed_s1k = (_norm_ws_only(merged_clean_s1k) != _norm_ws_only(seg.clean_text))
                return RenderedSegmentPlan(
                    updated=changed_s1k,
                    merged_clean_text=merged_clean_s1k if changed_s1k else seg.clean_text,
                    pieces=pieces_s1k if changed_s1k else [],
                    preserved_edits_count=1 + pres_ru,
                    in_excerpt_changed=changed_s1k,
                )

    # 6. Standard clean token merge across `b_tokens` and `corp_slice`
    emit_items, preserved_cnt, applied_corpus_updates, suspected_subjects = _merge_token_sequences_clean(
        b_tokens,
        corp_slice,
        base_rpr=base_rpr,
        protect_single_proper_subject=(not t_flags["starts_at_para_start"] and c0 > 0),
    )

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
            "reason": "无底表模式：检测到单语书句首疑似改主语（具体名词替换代词），已自动保留原书主语并请人工确认",
            "zh_ref": seg.tmpl_hint.zh_seg if seg.tmpl_hint else "",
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


def _sanity_validate_segment_plan(
    seg: RichSegment,
    plan: RenderedSegmentPlan,
    book_meta: Tuple[str, int, str],
) -> RenderedSegmentPlan:
    """
    Post-update sanity self-check (per feedback `[09:25 -> 09:58]`):
      - Rejects & rolls back any update that starts with a lowercase fragment when original started uppercase,
        or exhibits abnormal length/sentence explosion or truncation, marking it for human Word-comment review!
    """
    if not plan.updated:
        return plan
    orig_s = seg.clean_text.strip()
    new_s = plan.merged_clean_text.strip()
    if not orig_s or not new_s:
        return plan

    def _first_alpha_char(txt: str) -> str:
        for ch in txt:
            if ch.isalpha():
                return ch
        return ""

    orig_c0 = _first_alpha_char(orig_s)
    new_c0 = _first_alpha_char(new_s)
    bad_reason = ""

    if orig_c0 and orig_c0.isupper() and new_c0 and new_c0.islower():
        bad_reason = f"自检拦截：更新后段首变为小写单词（“{new_s[:35]}…”），疑似截取起点偏移，已自动回退保留原稿并请人工核对"
    elif len(orig_s) >= 120:
        ratio = len(new_s) / max(1, len(orig_s))
        if ratio > 1.35 and (len(new_s) - len(orig_s)) > 90:
            bad_reason = f"自检拦截：更新后篇幅异常暴增（原 {len(orig_s)} 字 -> {len(new_s)} 字），疑似多截入了前后未引用句，已自动回退保留原稿并请人工核对"
        elif ratio < 0.70 and (len(orig_s) - len(new_s)) > 80:
            bad_reason = f"自检拦截：更新后篇幅异常缩水（原 {len(orig_s)} 字 -> {len(new_s)} 字），疑似截丢了原有句子，已自动回退保留原稿并请人工核对"

    if not bad_reason:
        return plan

    m_item = {
        "book_name": book_meta[0],
        "para_idx": book_meta[1],
        "citation": book_meta[2],
        "book_snippet": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
        "old_snippet": orig_s[:240],
        "new_snippet": new_s[:240],
        "suggested_text": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
        "reason": bad_reason,
        "zh_ref": seg.tmpl_hint.zh_seg if seg.tmpl_hint else "",
    }
    return RenderedSegmentPlan(
        updated=False,
        merged_clean_text=seg.clean_text,
        pieces=[],
        preserved_edits_count=plan.preserved_edits_count,
        manual_review_item=m_item,
        matched_ref_id=plan.matched_ref_id,
        in_excerpt_changed=True,
    )


def _inject_word_comments_into_docx(
    members: Dict[str, bytes],
    doc_root: ET.Element,
    para_comment_items: Sequence[Tuple[ET.Element, Dict[str, Any]]],
    date_iso: str = "",
) -> Dict[str, bytes]:
    """
    Inject native Word `<w:comment>` annotations directly onto paragraphs in `doc_root` that require
    human verification, returning an updated shallow copy of `members` with valid `word/comments.xml`,
    `word/_rels/document.xml.rels`, and `[Content_Types].xml`.
    """
    if not para_comment_items:
        return members

    out_members = dict(members)
    dt_val = date_iso or datetime.now().strftime("%Y-%m-%dT%H:%M:%SZ")

    # Find highest existing `w:id` across `doc_root` and any existing `word/comments.xml`
    max_id = 0
    for el in doc_root.iter():
        wid = el.get(f"{W}id")
        if wid and wid.isdigit():
            max_id = max(max_id, int(wid))

    if "word/comments.xml" in out_members:
        comments_root = _parse_xml_bytes_safe(out_members["word/comments.xml"])
        for el in comments_root.iter():
            wid = el.get(f"{W}id")
            if wid and wid.isdigit():
                max_id = max(max_id, int(wid))
    else:
        comments_root = ET.Element(f"{W}comments")

    next_cid = max_id + 1
    for p_el, m_item in para_comment_items:
        cid_str = str(next_cid)
        next_cid += 1

        # Insert `<w:commentRangeStart>` right after `<w:pPr>` (or at index 0)
        insert_pos = 0
        if len(p_el) > 0 and _local_name(p_el[0].tag) == "pPr":
            insert_pos = 1
        crs = ET.Element(f"{W}commentRangeStart")
        crs.set(f"{W}id", cid_str)
        p_el.insert(insert_pos, crs)

        cre = ET.Element(f"{W}commentRangeEnd")
        cre.set(f"{W}id", cid_str)
        p_el.append(cre)

        r_ref = ET.Element(f"{W}r")
        cref = ET.SubElement(r_ref, f"{W}commentReference")
        cref.set(f"{W}id", cid_str)
        p_el.append(r_ref)

        # Build `<w:comment>` entry in `word/comments.xml`
        c_el = ET.SubElement(comments_root, f"{W}comment")
        c_el.set(f"{W}id", cid_str)
        c_el.set(f"{W}author", "书籍更新核查")
        c_el.set(f"{W}date", dt_val)
        c_el.set(f"{W}initials", "核查")

        lines = [f"【需人工核对】{m_item.get('reason', '')}"]
        new_snip = str(m_item.get("new_snippet") or "").strip()
        if new_snip:
            lines.append(f"▶ 最新总库对应句：{new_snip[:450]}")
        zh_ref = str(m_item.get("zh_ref") or "").strip()
        if zh_ref:
            lines.append(f"▶ 中英模板摘编中文：{zh_ref[:260]}")

        for ln in lines:
            cp = ET.SubElement(c_el, f"{W}p")
            cr_run = ET.SubElement(cp, f"{W}r")
            ct_el = ET.SubElement(cr_run, f"{W}t")
            ct_el.text = (
                docx_xml_utils.strip_illegal_xml_chars(ln)
                if docx_xml_utils is not None and hasattr(docx_xml_utils, "strip_illegal_xml_chars")
                else ln
            )

    ET.register_namespace("w", W_URI)
    ET.register_namespace("r", R_URI)
    if docx_xml_utils is not None and "word/comments.xml" in members:
        out_members["word/comments.xml"] = docx_xml_utils._serialize_xml_preserving_root_ns(
            comments_root, members["word/comments.xml"]
        )
    elif docx_xml_utils is not None and hasattr(docx_xml_utils, "_serialize_comments_xml"):
        out_members["word/comments.xml"] = docx_xml_utils._serialize_comments_xml(comments_root)
    else:
        out_members["word/comments.xml"] = ET.tostring(comments_root, encoding="utf-8", xml_declaration=True)

    # Strip out-of-sync extended comment parts if present so Word never reports mismatched comment IDs
    for ext_cpart in list(out_members.keys()):
        low_cp = ext_cpart.lower()
        if any(
            low_cp.endswith(sfx)
            for sfx in ("commentsextended.xml", "commentsids.xml", "commentsextensible.xml", "comments.xml.rels", "commentsextended.xml.rels")
        ):
            out_members.pop(ext_cpart, None)

    # Ensure `word/_rels/document.xml.rels` links `comments.xml`
    rels_name = "word/_rels/document.xml.rels"
    rels_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    comments_rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
    if rels_name in out_members:
        rels_root = _parse_xml_bytes_safe(out_members[rels_name])
    else:
        rels_root = ET.Element(f"{{{rels_ns}}}Relationships")
    for rel in list(rels_root):
        t_low = str(rel.get("Target") or "").lower()
        rt_low = str(rel.get("Type") or "").lower()
        if any(k in t_low or rt_low.endswith(k) for k in ("commentsextended", "commentsids", "commentsextensible")):
            rels_root.remove(rel)
            out_members[rels_name] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)
    has_c_rel = any(
        (rel.get("Type") == comments_rel_type or str(rel.get("Target", "")).endswith("comments.xml"))
        for rel in rels_root
    )
    if not has_c_rel:
        used_rids = {str(rel.get("Id") or "") for rel in rels_root}
        rid_num = 1
        while f"rId{rid_num}" in used_rids:
            rid_num += 1
        ET.register_namespace("", rels_ns)
        new_rel = ET.SubElement(rels_root, f"{{{rels_ns}}}Relationship")
        new_rel.set("Id", f"rId{rid_num}")
        new_rel.set("Type", comments_rel_type)
        new_rel.set("Target", "comments.xml")
        out_members[rels_name] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

    # Ensure `[Content_Types].xml` declares `/word/comments.xml`
    ct_name = "[Content_Types].xml"
    ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    comments_ct = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
    if ct_name in out_members:
        ct_root = _parse_xml_bytes_safe(out_members[ct_name])
        ct_modified = False
        for ov in list(ct_root):
            pn_low = str(ov.get("PartName") or "").lower()
            if any(pn_low.endswith(sfx) for sfx in ("commentsextended.xml", "commentsids.xml", "commentsextensible.xml")):
                ct_root.remove(ov)
                ct_modified = True
        has_ct = any(str(ov.get("PartName") or "").lower() == "/word/comments.xml" for ov in ct_root)
        if not has_ct:
            ET.register_namespace("", ct_ns)
            ov_el = ET.SubElement(ct_root, f"{{{ct_ns}}}Override")
            ov_el.set("PartName", "/word/comments.xml")
            ov_el.set("ContentType", comments_ct)
            ct_modified = True
        if ct_modified:
            ET.register_namespace("", ct_ns)
            out_members[ct_name] = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

    return out_members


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


def _build_optional_edits_matcher(
    opt_pairs: Sequence[Tuple[str, str, str]],
) -> Optional[Tuple[re.Pattern[str], List[Tuple[str, str, str]]]]:
    """
    Compile a single-pass longest-first regex matching any `改前` in `opt_pairs`
    (allowing normal space `' '` and non-breaking space `'\\u00A0'` interchangeably).
    """
    if not opt_pairs:
        return None
    sub_pats: List[str] = []
    for idx, (old_s, _new_s, _pos) in enumerate(opt_pairs):
        # Escape literal characters, then make horizontal space match `[ \u00A0]`
        esc = re.escape(old_s)
        esc = esc.replace(r"\ ", "[ \u00A0]")
        sub_pats.append(f"(?P<g{idx}>{esc})")
    master_re = re.compile("|".join(sub_pats))
    return master_re, list(opt_pairs)


def _replace_optional_edits_in_paragraph_xml(
    p_el: ET.Element,
    matcher: Tuple[re.Pattern[str], List[Tuple[str, str, str]]],
    highlight_mode: bool,
) -> List[Tuple[str, str, str]]:
    """
    Search and replace all `可选改点表` (`改前` -> `改后`) occurrences in ANY Word `<w:p>`
    (headings, citations `摘自`, scripture verses, body text, table cells, footnotes),
    preserving `<w:pPr>`, bookmarks, existing `<w:rPr>` (including existing yellow highlights on `hl_root`),
    and superscript footnote `<w:r>` elements (`[1]`, `<w:footnoteReference>`).
    Returns `[(matched_before, replaced_after, source_pos), ...]`.
    """
    master_re, opt_pairs = matcher
    chars: List[str] = []
    char_rprs: List[Optional[ET.Element]] = []
    fn_atoms: List[FootnoteAtom] = []
    base_rpr: Optional[ET.Element] = None

    def _walk(container: ET.Element, in_del: bool = False) -> None:
        nonlocal base_rpr
        for ch in container:
            loc = _local_name(ch.tag)
            if loc == "del":
                continue
            if loc == "r":
                if in_del or ch.find(f"{W}commentReference") is not None:
                    continue
                is_fn, fn_txt = _is_footnote_run(ch)
                if is_fn:
                    fn_atoms.append(FootnoteAtom(
                        offset=len(chars),
                        marker_text=fn_txt,
                        run_el=copy.deepcopy(ch),
                    ))
                    continue
                orig_rpr = ch.find(f"{W}rPr")
                rpr_copy = copy.deepcopy(orig_rpr) if orig_rpr is not None else None
                for sub in ch:
                    sloc = _local_name(sub.tag)
                    if sloc == "t" and sub.text:
                        if base_rpr is None and sub.text.strip():
                            base_rpr = copy.deepcopy(rpr_copy) if rpr_copy is not None else None
                        for c_ch in sub.text:
                            chars.append(c_ch)
                            char_rprs.append(rpr_copy)
                    elif sloc == "tab":
                        chars.append("\t")
                        char_rprs.append(rpr_copy)
                    elif sloc in ("br", "cr"):
                        chars.append("\n")
                        char_rprs.append(rpr_copy)
            elif loc not in ("pPr", "proofErr", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd"):
                _walk(ch, in_del=in_del)

    _walk(p_el, in_del=False)
    full_txt = "".join(chars)
    if not full_txt:
        return []

    matches: List[Tuple[int, int, str, str, str]] = []
    for m in master_re.finditer(full_txt):
        lg = m.lastgroup
        if not lg or not lg.startswith("g"):
            continue
        p_idx = int(lg[1:])
        _old_cfg, new_rep, src_pos = opt_pairs[p_idx]
        matches.append((m.start(), m.end(), m.group(0), new_rep, src_pos))

    if not matches:
        return []

    ppr = p_el.find(f"{W}pPr")
    ppr_copy = copy.deepcopy(ppr) if ppr is not None else None
    bookmarks = [
        copy.deepcopy(ch)
        for ch in p_el
        if _local_name(ch.tag) in ("bookmarkStart", "bookmarkEnd")
    ]
    comment_anchors_start = [
        copy.deepcopy(ch) for ch in p_el if _local_name(ch.tag) == "commentRangeStart"
    ]
    comment_anchors_end = [
        copy.deepcopy(ch)
        for ch in p_el
        if _local_name(ch.tag) == "commentRangeEnd"
        or (_local_name(ch.tag) == "r" and ch.find(f"{W}commentReference") is not None)
    ]

    p_el.clear()
    if ppr_copy is not None:
        p_el.append(ppr_copy)
    for bm in bookmarks:
        if _local_name(bm.tag) == "bookmarkStart":
            p_el.append(bm)
    for cs in comment_anchors_start:
        p_el.append(cs)

    fn_by_off: Dict[int, List[FootnoteAtom]] = defaultdict(list)
    for fa in fn_atoms:
        fn_by_off[max(0, min(len(full_txt), fa.offset))].append(fa)

    def _make_raw_runs_keep_existing_rpr(txt_chunk: str, rpr_el: Optional[ET.Element]) -> List[ET.Element]:
        if not txt_chunk:
            return []
        out_r: List[ET.Element] = []
        for ch_s in re.split(r"([\t\n])", txt_chunk):
            if not ch_s:
                continue
            r_node = ET.Element(f"{W}r")
            if rpr_el is not None:
                r_node.append(copy.deepcopy(rpr_el))
            if ch_s == "\t":
                ET.SubElement(r_node, f"{W}tab")
            elif ch_s == "\n":
                ET.SubElement(r_node, f"{W}br")
            else:
                t_node = ET.SubElement(r_node, f"{W}t")
                if ch_s[0].isspace() or ch_s[-1].isspace() or "  " in ch_s:
                    t_node.set(XML_SPACE, "preserve")
                t_node.text = ch_s
            out_r.append(r_node)
        return out_r

    def _emit_untouched_slice(s_pos: int, e_pos: int, emit_end_fns: bool) -> None:
        cur_c: List[str] = []
        cur_rpr: Optional[ET.Element] = None
        cur_sig: Optional[bytes] = None

        def _flush_c() -> None:
            nonlocal cur_c, cur_rpr, cur_sig
            if cur_c:
                for rn in _make_raw_runs_keep_existing_rpr("".join(cur_c), cur_rpr):
                    p_el.append(rn)
                cur_c = []
                cur_sig = None

        end_lim = e_pos + 1 if emit_end_fns else e_pos
        for k in range(s_pos, end_lim):
            if k in fn_by_off:
                _flush_c()
                for fa in fn_by_off[k]:
                    p_el.append(copy.deepcopy(fa.run_el))
            if k >= e_pos:
                break
            rp_k = char_rprs[k] if k < len(char_rprs) else base_rpr
            sig_k = ET.tostring(rp_k, encoding="utf-8") if rp_k is not None else b""
            if cur_c and sig_k == cur_sig:
                cur_c.append(full_txt[k])
            else:
                _flush_c()
                cur_c = [full_txt[k]]
                cur_rpr = rp_k
                cur_sig = sig_k
        _flush_c()

    prev_e = 0
    hits_out: List[Tuple[str, str, str]] = []
    for m_s, m_e, old_hit, new_rep, src_pos in matches:
        # Emit untouched text `[prev_e, m_s)` AND any footnote sitting right at `m_s`
        _emit_untouched_slice(prev_e, m_s, emit_end_fns=True)
        ref_rpr = char_rprs[m_s] if m_s < len(char_rprs) else base_rpr
        for rn in _make_text_runs_from_str(new_rep, ref_rpr, highlight_yellow=highlight_mode):
            p_el.append(rn)
        # Preserve any footnote that sat strictly inside `(m_s, m_e]` right after the replacement!
        for k_in in range(m_s + 1, m_e + 1):
            if k_in in fn_by_off:
                for fa in fn_by_off[k_in]:
                    p_el.append(copy.deepcopy(fa.run_el))
        # Clear `m_e` footnotes from `fn_by_off` so the next slice starting at `m_e` doesn't duplicate them
        if m_e in fn_by_off:
            fn_by_off.pop(m_e, None)
        hits_out.append((old_hit, new_rep, src_pos))
        prev_e = m_e

    _emit_untouched_slice(prev_e, len(full_txt), emit_end_fns=True)

    for ce in comment_anchors_end:
        p_el.append(ce)
    for bm in bookmarks:
        if _local_name(bm.tag) == "bookmarkEnd":
            p_el.append(bm)
    return hits_out


def _serialize_doc_xml(doc_root: ET.Element, members: Optional[Dict[str, bytes]] = None) -> bytes:
    if docx_xml_utils is not None and hasattr(docx_xml_utils, "serialize_document_xml_with_standard_ns"):
        src_ns_pairs = ()
        if members and "word/document.xml" in members:
            _, src_ns_pairs = docx_xml_utils.register_xml_namespaces(members["word/document.xml"])
            valid_hl = None
            if "word/_rels/document.xml.rels" in members:
                valid_hl = docx_xml_utils._extract_valid_hyperlink_rids_from_rels_bytes(
                    members["word/_rels/document.xml.rels"]
                )
            docx_xml_utils._enforce_canonical_ooxml_structure(
                doc_root, valid_hyperlink_rids=valid_hl, is_comments_part=False
            )
        return docx_xml_utils.serialize_document_xml_with_standard_ns(doc_root, extra_ns_pairs=src_ns_pairs)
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


def _token_slices_similarity(a_toks: Sequence[MergeToken], b_toks: Sequence[MergeToken]) -> float:
    """Compute lexical + length similarity `[0.0..1.0]` between two sentence token slices."""
    wa = [t.low for t in a_toks if any(ch.isalnum() for ch in t.core)]
    wb = [t.low for t in b_toks if any(ch.isalnum() for ch in t.core)]
    if not wa and not wb:
        ca = [t.core for t in a_toks]
        cb = [t.core for t in b_toks]
        return 1.0 if ca == cb else 0.0
    if not wa or not wb:
        return 0.0
    # For CJK single-token clauses without spaces, compare 2-gram characters
    if len(wa) <= 2 and len(wb) <= 2:
        sa = "".join(wa)
        sb = "".join(wb)
        if _CJK_RE.search(sa) or _CJK_RE.search(sb):
            wa = [sa[i:i + 2] for i in range(max(1, len(sa) - 1))]
            wb = [sb[i:i + 2] for i in range(max(1, len(sb) - 1))]
    sm = difflib.SequenceMatcher(None, wa, wb, autojunk=False)
    ratio = sm.ratio()
    len_r = min(len(wa), len(wb)) / max(len(wa), len(wb))
    return 0.76 * ratio + 0.24 * len_r


def _join_sent_token_slices(slices: Sequence[Sequence[MergeToken]]) -> List[MergeToken]:
    """Concatenate `1..N` adjacent sentence token slices, ensuring single-space separation between joined sentences."""
    out: List[MergeToken] = []
    for s_idx, sl in enumerate(slices):
        if not sl:
            continue
        if out and not out[-1].ws:
            out[-1].ws = " "
        for t_idx, tok in enumerate(sl):
            cp = copy.copy(tok)
            if s_idx == len(slices) - 1 and t_idx == len(sl) - 1:
                cp.ws = ""
            elif t_idx == len(sl) - 1 and not cp.ws:
                cp.ws = " "
            out.append(cp)
    if out:
        out[-1].ws = ""
    return out


def _dp_align_sentence_slices(
    a_slices: Sequence[List[MergeToken]],
    b_slices: Sequence[List[MergeToken]],
) -> Tuple[List[Tuple[List[int], List[int]]], float]:
    """
    Dynamic-programming semantic sentence alignment over `(1:1, 1:2, 1:3, 1:4, 2:1, 3:1, 4:1)`
    (with penalized `1:0` / `0:1` absorbed into adjacent pair so neither side is ever empty).
    Prevents both `Row 25/26` 1-to-2 split misalignment and giant multi-sentence block lumping!
    Returns `(index_group_pairs, min_pair_similarity)`.
    """
    m, k = len(a_slices), len(b_slices)
    if m == 0 or k == 0:
        if m == 0 and k == 0:
            return [], 1.0
        return [(list(range(m)), list(range(k)))], 0.0
    if m == 1 and k == 1:
        return [([0], [0])], _token_slices_similarity(a_slices[0], b_slices[0])
    if m == 1:
        return [([0], list(range(k)))], _token_slices_similarity(a_slices[0], _join_sent_token_slices(b_slices))
    if k == 1:
        return [(list(range(m)), [0])], _token_slices_similarity(_join_sent_token_slices(a_slices), b_slices[0])

    neg_inf = -1e9
    dp = [[neg_inf] * (k + 1) for _ in range(m + 1)]
    prev: List[List[Optional[Tuple[int, int]]]] = [[None] * (k + 1) for _ in range(m + 1)]
    dp[0][0] = 0.0

    moves = (
        (1, 1),
        (1, 2), (1, 3), (1, 4),
        (2, 1), (3, 1), (4, 1),
        (2, 2),
        (1, 0), (0, 1),
    )
    for i in range(m + 1):
        for j in range(k + 1):
            base_v = dp[i][j]
            if base_v <= neg_inf / 2:
                continue
            for di, dj in moves:
                ni, nj = i + di, j + dj
                if ni > m or nj > k:
                    continue
                if di == 0 or dj == 0:
                    val = base_v - 0.35
                else:
                    ja = a_slices[i] if di == 1 else _join_sent_token_slices(a_slices[i:ni])
                    jb = b_slices[j] if dj == 1 else _join_sent_token_slices(b_slices[j:nj])
                    sc = _token_slices_similarity(ja, jb)
                    weight = (di + dj) / 2.0
                    bonus = 0.04 if (di == 1 and dj == 1) else (-0.06 if (di == 2 and dj == 2) else 0.0)
                    val = base_v + sc * weight + bonus
                if val > dp[ni][nj]:
                    dp[ni][nj] = val
                    prev[ni][nj] = (i, j)

    if prev[m][k] is None:
        return [(list(range(m)), list(range(k)))], 0.0

    raw_steps: List[Tuple[List[int], List[int]]] = []
    ci, cj = m, k
    while (ci, cj) != (0, 0):
        step_p = prev[ci][cj]
        assert step_p is not None
        pi, pj = step_p
        raw_steps.append((list(range(pi, ci)), list(range(pj, cj))))
        ci, cj = pi, pj
    raw_steps.reverse()

    # Absorb any rare `1:0` or `0:1` orphan step into its adjacent step so every pair has non-empty old & new
    merged_steps: List[Tuple[List[int], List[int]]] = []
    for o_idxs, n_idxs in raw_steps:
        if (not o_idxs or not n_idxs) and merged_steps:
            po, pn = merged_steps[-1]
            merged_steps[-1] = (po + o_idxs, pn + n_idxs)
        else:
            merged_steps.append((o_idxs, n_idxs))
    if len(merged_steps) >= 2 and (not merged_steps[0][0] or not merged_steps[0][1]):
        o0, n0 = merged_steps.pop(0)
        merged_steps[0] = (o0 + merged_steps[0][0], n0 + merged_steps[0][1])

    min_sim = 1.0
    for o_idxs, n_idxs in merged_steps:
        if o_idxs and n_idxs:
            ja = _join_sent_token_slices([a_slices[x] for x in o_idxs])
            jb = _join_sent_token_slices([b_slices[y] for y in n_idxs])
            min_sim = min(min_sim, _token_slices_similarity(ja, jb))
    return merged_steps, min_sim


def _validate_ai_index_alignments(
    raw_alignments: Any,
    m: int,
    k: int,
) -> Optional[List[Tuple[List[int], List[int]]]]:
    """
    Strictly verify that AI's returned `alignments` form an exact, contiguous, monotonic, non-empty
    partition of `old` `[0..m-1]` and `new` `[0..k-1]`. Guarantees 0% text hallucination!
    """
    if not isinstance(raw_alignments, list) or not raw_alignments:
        return None
    out: List[Tuple[List[int], List[int]]] = []
    exp_o = 0
    exp_n = 0
    for item in raw_alignments:
        if not isinstance(item, dict):
            return None
        o_list = item.get("old")
        n_list = item.get("new")
        if not isinstance(o_list, list) or not isinstance(n_list, list) or not o_list or not n_list:
            return None
        try:
            o_ints = [int(x) for x in o_list]
            n_ints = [int(y) for y in n_list]
        except (TypeError, ValueError):
            return None
        if o_ints != list(range(exp_o, exp_o + len(o_ints))):
            return None
        if n_ints != list(range(exp_n, exp_n + len(n_ints))):
            return None
        exp_o += len(o_ints)
        exp_n += len(n_ints)
        out.append((o_ints, n_ints))
    if exp_o != m or exp_n != k:
        return None
    return out


def _call_ai_align_sentence_indices(
    old_sents_str: Sequence[str],
    new_sents_str: Sequence[str],
    zh_context: str,
    en_context: str,
    api_key_pool: Any,
    model_name: str,
    api_mode: str = "auto",
) -> Optional[List[Tuple[List[int], List[int]]]]:
    """
    Use Gemini AI (`call_gemini_json` across unlimited `api_key_pool`) ONLY to return sentence-index pairings
    `{"alignments": [{"old": [0], "new": [0, 1]}, ...]}` for heavily edited / re-punctuated blocks.
    """
    if api_key_pool is None or not callable(call_gemini_json):
        return None
    m, k = len(old_sents_str), len(new_sents_str)
    sys_instruction = (
        "你是多语种平行语料句子边界对齐专家。给定同一段落的【旧版外文句子列表】(编号 0..M-1) 与【新版外文句子列表】(编号 0..K-1)，"
        "请将它们按语义严格顺序一一对齐：\n"
        "1. 若旧版 1 句对应新版 1 句，输出 {\"old\": [i], \"new\": [j]}；\n"
        "2. 若旧版 1 句在新版中被断句拆成了 2 句（或多句），必须把新版这几句合并对应到旧版那 1 句：{\"old\": [i], \"new\": [j, j+1]}；\n"
        "3. 若旧版 2 句（或多句）在新版中被合并成了 1 句，必须把旧版这几句合并对应到新版那 1 句：{\"old\": [i, i+1], \"new\": [j]}；\n"
        "4. 严禁把互不相关的多个 1对1 句子笼统拼成一个大块！所有 old 编号必须从 0 到 M-1 连续无遗漏无重复，所有 new 编号必须从 0 到 K-1 连续无遗漏无重复，且每组 old 与 new 均不能为空。\n"
        '仅返回严格 JSON：{"alignments": [{"old": [0], "new": [0]}, ...]}'
    )
    old_lines = "\n".join(f"[{idx}] {s}" for idx, s in enumerate(old_sents_str))
    new_lines = "\n".join(f"[{idx}] {s}" for idx, s in enumerate(new_sents_str))
    ctx_parts: List[str] = []
    if zh_context:
        ctx_parts.append(f"【段落中文参考】：\n{zh_context[:1200]}")
    if en_context:
        ctx_parts.append(f"【段落英文参考】：\n{en_context[:1500]}")
    ctx_parts.append(f"【旧版外文句子 (共 {m} 句，编号 0..{m - 1})】：\n{old_lines}")
    ctx_parts.append(f"【新版外文句子 (共 {k} 句，编号 0..{k - 1})】：\n{new_lines}")
    user_prompt = "\n\n".join(ctx_parts)

    resp: Any = None
    for attempt in range(4):
        try:
            resp = call_gemini_json(
                api_key=api_key_pool,
                model=model_name or "gemini-3.5-flash-lite",
                system_instruction=sys_instruction,
                user_prompt=user_prompt,
                api_mode=api_mode or "auto",
            )
            break
        except Exception as ex:
            err_s = str(ex)
            if attempt < 3 and any(c in err_s for c in ("429", "503", "超时", "繁忙", "额度", "timeout", "Timeout")):
                time.sleep(2.0 * (attempt + 1))
                continue
            return None
    if not isinstance(resp, dict):
        return None
    return _validate_ai_index_alignments(resp.get("alignments"), m, k)


def _align_all_changed_baseline_paragraphs(
    baseline_entries: Sequence[BaselineEntry],
    eff_pool: Any = None,
    model_name: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    log_fn: Optional[Callable[[str], None]] = None,
    prog_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[int, List[AlignedSentencePair]]:
    """
    For every `be` with `be.changed == True`, split `old_tgt` and `latest_tgt` into complete sentences
    and align them (`1:1`, `1:N` split, `N:1` merge) using DP + concurrent AI index alignment on complex blocks.
    Returns `{row_idx: [AlignedSentencePair, ...]}` covering ALL sentences (both changed and unchanged) of `be`.
    """
    # Structure per changed row: list of either `("eq", old_sl, new_sl)` or `("blk", blk_id, a_slices, b_slices, dp_groups)`
    staged_by_row: Dict[int, List[Tuple[Any, ...]]] = {}
    ai_jobs: Dict[int, Tuple[List[str], List[str], str, str]] = {}
    next_blk_id = 0

    for be in baseline_entries:
        if not be.changed:
            continue
        o_toks = _tokenize_plain_with_footnotes(be.old_tgt)
        n_toks = _tokenize_plain_with_footnotes(be.latest_tgt)
        o_spans = _split_tokens_into_sentences(o_toks)
        n_spans = _split_tokens_into_sentences(n_toks)
        o_slices = [o_toks[s0:s1] for s0, s1 in o_spans]
        n_slices = [n_toks[s0:s1] for s0, s1 in n_spans]

        o_keys = [tuple(t.core for t in sl) for sl in o_slices]
        n_keys = [tuple(t.core for t in sl) for sl in n_slices]
        sm = difflib.SequenceMatcher(None, o_keys, n_keys, autojunk=False)

        row_stages: List[Tuple[Any, ...]] = []
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for off in range(i2 - i1):
                    row_stages.append(("eq", o_slices[i1 + off], n_slices[j1 + off]))
            else:
                a_sub = o_slices[i1:i2]
                b_sub = n_slices[j1:j2]
                dp_grps, min_sim = _dp_align_sentence_slices(a_sub, b_sub)
                bid = next_blk_id
                next_blk_id += 1
                row_stages.append(("blk", bid, a_sub, b_sub, dp_grps))
                # Invoke AI index alignment if multi-sentence block has sentence-count split/merge or heavy retranslation
                if eff_pool is not None and len(a_sub) >= 2 and len(b_sub) >= 2 and (
                    len(a_sub) != len(b_sub) or min_sim < 0.52
                ):
                    ai_jobs[bid] = (
                        [_tokens_slice_surface(sl) for sl in a_sub],
                        [_tokens_slice_surface(sl) for sl in b_sub],
                        be.latest_zh or be.old_zh,
                        be.latest_en or be.old_en,
                    )
        staged_by_row[be.row_idx] = row_stages

    ai_results: Dict[int, List[Tuple[List[int], List[int]]]] = {}
    if ai_jobs and eff_pool is not None:
        pool_workers = max(1, min(12, len(eff_pool)))
        if prog_fn:
            prog_fn(48.0, f"正在调用 AI 对齐 {len(ai_jobs)} 处断句拆合/重译复杂段落的句子边界...")
        if log_fn:
            log_fn(f"🤖 检测到 {len(ai_jobs)} 处存在断句拆合（1拆2 / 2合1）或大幅重译的段落块，启动 AI 句子边界语义对齐（{pool_workers} 并发）...")

        def _run_ai_blk(item: Tuple[int, Tuple[List[str], List[str], str, str]]) -> Tuple[int, Optional[List[Tuple[List[int], List[int]]]]]:
            b_id, (os_l, ns_l, z_c, e_c) = item
            res_g = _call_ai_align_sentence_indices(
                old_sents_str=os_l,
                new_sents_str=ns_l,
                zh_context=z_c,
                en_context=e_c,
                api_key_pool=eff_pool,
                model_name=model_name,
                api_mode=api_mode,
            )
            return b_id, res_g

        with ThreadPoolExecutor(max_workers=pool_workers) as ex_p:
            for b_id, g_res in ex_p.map(_run_ai_blk, list(ai_jobs.items())):
                if g_res is not None:
                    ai_results[b_id] = g_res
        if log_fn:
            log_fn(f"✅ AI 句子级边界对齐完成：成功校验 {len(ai_results)}/{len(ai_jobs)} 处复杂断句块。")

    aligned_by_row: Dict[int, List[AlignedSentencePair]] = {}
    for r_idx, stages in staged_by_row.items():
        pairs_out: List[AlignedSentencePair] = []
        for st in stages:
            if st[0] == "eq":
                _, osl, nsl = st
                osurf = _tokens_slice_surface(osl)
                nsurf = _tokens_slice_surface(nsl)
                pairs_out.append(AlignedSentencePair(
                    old_toks=list(osl),
                    new_toks=list(nsl),
                    old_surface=osurf,
                    new_surface=nsurf,
                    old_sent_count=1,
                    new_sent_count=1,
                    changed=False,
                ))
            else:
                _, bid, a_sub, b_sub, dp_grps = st
                chosen_grps = ai_results.get(bid, dp_grps)
                for o_idxs, n_idxs in chosen_grps:
                    osl_j = _join_sent_token_slices([a_sub[i] for i in o_idxs])
                    nsl_j = _join_sent_token_slices([b_sub[j] for j in n_idxs])
                    osurf = _tokens_slice_surface(osl_j)
                    nsurf = _tokens_slice_surface(nsl_j)
                    is_chg = ([t.core for t in osl_j] != [t.core for t in nsl_j])
                    pairs_out.append(AlignedSentencePair(
                        old_toks=osl_j,
                        new_toks=nsl_j,
                        old_surface=osurf,
                        new_surface=nsurf,
                        old_sent_count=len(o_idxs),
                        new_sent_count=len(n_idxs),
                        changed=is_chg,
                    ))
        aligned_by_row[r_idx] = pairs_out

    return aligned_by_row


def _format_align_mode_label(old_cnt: int, new_cnt: int) -> str:
    if old_cnt == 1 and new_cnt == 1:
        return "1句→1句"
    if old_cnt == 1 and new_cnt > 1:
        return f"1句拆为{new_cnt}句（合并防错位）"
    if old_cnt > 1 and new_cnt == 1:
        return f"{old_cnt}句合为1句（合并防错位）"
    return f"{old_cnt}句→{new_cnt}句"


def _transfer_footnotes_and_diff_highlight(
    b_span: Sequence[MergeToken],
    old_span: Sequence[MergeToken],
    new_span: Sequence[MergeToken],
    fallback_rpr: Optional[ET.Element],
) -> List[Tuple[MergeToken, bool]]:
    """
    Build emitted `(MergeToken, is_yellow_highlight)` items for replacing verbatim-matched `b_span`
    with `new_span`, transferring all `FootnoteAtom`s (`[1]`, `[а]`) from `b_span` and highlighting
    ONLY the changed tokens relative to `old_span` for `更新黄底审阅稿/`.
    """
    ref_rpr = b_span[0].rpr if (b_span and b_span[0].rpr is not None) else fallback_rpr
    b_fns = [fa for bt in b_span for fa in bt.book_footnotes]

    o_cores = [t.core for t in old_span]
    n_cores = [t.core for t in new_span]
    sm = difflib.SequenceMatcher(None, o_cores, n_cores, autojunk=False)
    changed_n_idxs: Set[int] = set()
    o_to_n_eq: Dict[int, int] = {}
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for off in range(i2 - i1):
                o_to_n_eq[i1 + off] = j1 + off
        else:
            for nj in range(j1, j2):
                changed_n_idxs.add(nj)

    out_toks: List[MergeToken] = []
    for nj, nt in enumerate(new_span):
        out_toks.append(MergeToken(
            core=nt.core,
            ws=nt.ws,
            low=nt.low,
            char_start=nt.char_start,
            char_end=nt.char_end,
            rpr=ref_rpr,
            book_footnotes=[],
        ))

    if b_fns and out_toks:
        # 1. If footnote sat on an unchanged token at index `bi` in `b_span` (where `len(b_span) == len(old_span)`), anchor directly!
        remaining: List[FootnoteAtom] = []
        for bi, bt in enumerate(b_span):
            if not bt.book_footnotes:
                continue
            if bi in o_to_n_eq and o_to_n_eq[bi] < len(out_toks):
                out_toks[o_to_n_eq[bi]].book_footnotes.extend(bt.book_footnotes)
            else:
                remaining.extend(bt.book_footnotes)
        if remaining:
            corp_slots = [idx for idx, nt in enumerate(new_span) if nt.corpus_footnotes]
            for sl_i in corp_slots:
                if not remaining:
                    break
                out_toks[sl_i].book_footnotes.append(remaining.pop(0))
        if remaining:
            word_idxs = [idx for idx, t in enumerate(out_toks) if any(ch.isalnum() for ch in t.core)]
            tgt_i = word_idxs[-1] if word_idxs else (len(out_toks) - 1)
            out_toks[tgt_i].book_footnotes.extend(remaining)

    return [(tok, (idx in changed_n_idxs)) for idx, tok in enumerate(out_toks)]


def _exact_replace_locked_segment(
    seg: RichSegment,
    base_rpr: Optional[ET.Element],
    aligned_pairs: Sequence[AlignedSentencePair],
) -> Tuple[RenderedSegmentPlan, List[Tuple[str, str, str]]]:
    """
    Paragraph-locked deterministic verbatim sentence replacer:
      - Only replaces complete sentences in `seg` that match `pair.old_toks` 100% verbatim!
      - Any sentence with editorial subject rewrite, deleted connector, or sub-clause cut is left 100% untouched
        (zero risk of boundary corruption, and automatically surfaced in Step 3's verification report!).
      - Returns `(RenderedSegmentPlan, [(before_sent_vis, after_sent_vis, align_mode_label), ...])`.
    """
    lead_m = re.match(r"^(\s*)", seg.clean_text)
    trail_m = re.search(r"(\s*)$", seg.clean_text)
    leading_ws = lead_m.group(1) if lead_m else ""
    trailing_ws = trail_m.group(1) if trail_m and seg.clean_text.strip() else ""

    b_tokens = _tokenize_rich_segment(seg, fallback_rpr=base_rpr)
    changed_pairs = [p for p in aligned_pairs if p.changed and p.old_toks]
    if not b_tokens or not changed_pairs:
        return RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text), []

    b_sents = _split_tokens_into_sentences(b_tokens)
    if not b_sents:
        return RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text), []

    # Sort candidate pairs by descending `old_sent_count` (and token length) so `N:1` merged pairs match first
    sorted_cands = sorted(changed_pairs, key=lambda p: (p.old_sent_count, len(p.old_toks)), reverse=True)
    cands_by_first_core: Dict[str, List[AlignedSentencePair]] = defaultdict(list)
    for cp in sorted_cands:
        cands_by_first_core[cp.old_toks[0].core].append(cp)

    emit_items: List[Tuple[MergeToken, bool]] = []
    replaced_records: List[Tuple[str, str, str]] = []
    preserved_unmatched_sents = 0

    u = 0
    num_bs = len(b_sents)
    while u < num_bs:
        bs0 = b_sents[u][0]
        first_core = b_tokens[bs0].core
        matched_pair: Optional[AlignedSentencePair] = None
        matched_span_c = 0
        matched_closing_q: Tuple[str, bool] = ("", False)

        for cand_p in cands_by_first_core.get(first_core, ()):
            span_c = cand_p.old_sent_count
            if u + span_c > num_bs:
                continue
            bs1 = b_sents[u + span_c - 1][1]
            b_cand = b_tokens[bs0:bs1]
            b_cores = [t.core for t in b_cand]
            o_cores = [t.core for t in cand_p.old_toks]

            if b_cores == o_cores:
                matched_pair = cand_p
                matched_span_c = span_c
                break

            # Allow single editorial balancing closing quote (`”`, `»`, `"`) at the very end of the excerpt segment
            if u + span_c == num_bs and len(b_cores) == len(o_cores) + 1:
                q_ch, before_p = _needs_closing_quote_preserved(seg.clean_text, cand_p.old_toks)
                if q_ch:
                    if not before_p and b_cores[-1] == q_ch and b_cores[:-1] == o_cores:
                        matched_pair = cand_p
                        matched_span_c = span_c
                        matched_closing_q = (q_ch, False)
                        break
                    if before_p and len(b_cores) >= 2 and b_cores[-2] == q_ch and (b_cores[:-2] + [b_cores[-1]]) == o_cores:
                        matched_pair = cand_p
                        matched_span_c = span_c
                        matched_closing_q = (q_ch, True)
                        break

        if matched_pair is not None:
            bs1 = b_sents[u + matched_span_c - 1][1]
            b_cand = b_tokens[bs0:bs1]
            inter_ws = b_tokens[bs1 - 1].ws if bs1 < len(b_tokens) else ""

            eff_new_toks = [copy.copy(t) for t in matched_pair.new_toks]
            q_ch, before_p = matched_closing_q
            if q_ch and eff_new_toks:
                if before_p and eff_new_toks[-1].core in (".", "!", "?", "。", "！", "？"):
                    term_t = eff_new_toks[-1]
                    if len(eff_new_toks) >= 2:
                        eff_new_toks[-2].ws = ""
                    q_tok = MergeToken(
                        core=q_ch, ws="", low=q_ch,
                        char_start=term_t.char_start, char_end=term_t.char_start,
                        rpr=b_cand[-2].rpr if len(b_cand) >= 2 else base_rpr,
                    )
                    eff_new_toks.insert(len(eff_new_toks) - 1, q_tok)
                else:
                    eff_new_toks[-1].ws = ""
                    eff_new_toks.append(MergeToken(
                        core=q_ch, ws="", low=q_ch,
                        char_start=eff_new_toks[-1].char_end, char_end=eff_new_toks[-1].char_end,
                        rpr=b_cand[-1].rpr or base_rpr,
                    ))

            rep_emits = _transfer_footnotes_and_diff_highlight(
                b_span=b_cand,
                old_span=matched_pair.old_toks,
                new_span=eff_new_toks,
                fallback_rpr=base_rpr,
            )
            if rep_emits:
                rep_emits[-1][0].ws = inter_ws
            emit_items.extend(rep_emits)

            # Build visible before/after sentence strings (including any preserved local footnote markers)
            before_vis, _ = _assemble_pieces_from_emit_items([(t, False) for t in b_cand], default_rpr=base_rpr)
            # Re-insert visible footnote markers on before/after strings for Excel audit clarity
            if any(t.book_footnotes for t in b_cand):
                b_parts: List[str] = []
                for idx_t, bt in enumerate(b_cand):
                    b_parts.append(bt.core)
                    for fa in bt.book_footnotes:
                        b_parts.append(fa.marker_text)
                    if idx_t < len(b_cand) - 1 and bt.ws:
                        b_parts.append(bt.ws)
                before_vis = "".join(b_parts)
                a_parts: List[str] = []
                for idx_t, (nt, _) in enumerate(rep_emits):
                    a_parts.append(nt.core)
                    for fa in nt.book_footnotes:
                        a_parts.append(fa.marker_text)
                    if idx_t < len(rep_emits) - 1 and nt.ws:
                        a_parts.append(nt.ws)
                after_vis = "".join(a_parts)
            else:
                after_vis = _tokens_slice_surface(eff_new_toks)

            replaced_records.append((
                before_vis.strip(),
                after_vis.strip(),
                _format_align_mode_label(matched_pair.old_sent_count, matched_pair.new_sent_count),
            ))
            u += matched_span_c
        else:
            bs1 = b_sents[u][1]
            for k_tok in range(bs0, bs1):
                emit_items.append((copy.copy(b_tokens[k_tok]), False))
            # Count if this sentence differed from every old sentence in `aligned_pairs` (i.e. editorial adaptation preserved)
            b_u_cores = [t.core for t in b_tokens[bs0:bs1]]
            if not any(b_u_cores == [t.core for t in ap.old_toks] for ap in aligned_pairs):
                preserved_unmatched_sents += 1
            u += 1

    if not replaced_records:
        return RenderedSegmentPlan(
            updated=False,
            merged_clean_text=seg.clean_text,
            preserved_edits_count=preserved_unmatched_sents,
            outside_excerpt_skipped=(preserved_unmatched_sents == 0),
        ), []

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
        preserved_edits_count=preserved_unmatched_sents,
        in_excerpt_changed=actually_changed,
    ), replaced_records


def _extract_sentence_diff_pairs(before_seg: str, after_seg: str) -> List[Tuple[str, str]]:
    o_toks = _tokenize_plain_with_footnotes(before_seg)
    n_toks = _tokenize_plain_with_footnotes(after_seg)
    o_spans = _split_tokens_into_sentences(o_toks)
    n_spans = _split_tokens_into_sentences(n_toks)
    o_slices = [o_toks[s0:s1] for s0, s1 in o_spans]
    n_slices = [n_toks[s0:s1] for s0, s1 in n_spans]
    if not o_slices and not n_slices:
        return []
    o_keys = [tuple(t.core for t in sl) for sl in o_slices]
    n_keys = [tuple(t.core for t in sl) for sl in n_slices]
    sm = difflib.SequenceMatcher(None, o_keys, n_keys, autojunk=False)
    pairs: List[Tuple[str, str]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        a_sub = o_slices[i1:i2]
        b_sub = n_slices[j1:j2]
        dp_grps, _ = _dp_align_sentence_slices(a_sub, b_sub)
        for o_idxs, n_idxs in dp_grps:
            bs = _tokens_slice_surface(_join_sent_token_slices([a_sub[i] for i in o_idxs])).strip()
            as_ = _tokens_slice_surface(_join_sent_token_slices([b_sub[j] for j in n_idxs])).strip()
            if bs != as_:
                pairs.append((bs, as_))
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


def _build_word_diff_rich_pair(
    text_a: str,
    text_b: str,
    color_a: str = "FFDC2626",
    color_b: str = "FF1D4ED8",
) -> Tuple[RichExcelText, RichExcelText]:
    """
    Build inline word-diff `RichExcelText` cells for `(text_a, text_b)`:
      - Unchanged words/punctuation render in standard black.
      - Differing words render in bold `color_a` (crimson red) in `text_a` and bold `color_b` (royal blue) in `text_b`.
    """
    if not text_a or not text_b or text_a == text_b:
        return RichExcelText([(text_a or "", "")]), RichExcelText([(text_b or "", "")])

    scan_re = re.compile(
        r"([\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]|[^\W\d_]+(?:[-'’][^\W\d_]+)*|\d+(?:[.,]\d+)*|[^\w\s])(\s*)",
        re.UNICODE,
    )
    toks_a = [(m.group(1), m.group(2)) for m in scan_re.finditer(text_a)]
    toks_b = [(m.group(1), m.group(2)) for m in scan_re.finditer(text_b)]
    if not toks_a or not toks_b:
        return RichExcelText([(text_a, color_a)]), RichExcelText([(text_b, color_b)])

    sm = difflib.SequenceMatcher(None, [c for c, _ in toks_a], [c for c, _ in toks_b], autojunk=False)

    def _coalesce_runs(raw_runs: Sequence[Tuple[str, str]]) -> RichExcelText:
        merged: List[Tuple[str, str]] = []
        for chunk, col in raw_runs:
            if not chunk:
                continue
            if merged and merged[-1][1] == col:
                merged[-1] = (merged[-1][0] + chunk, col)
            else:
                merged.append((chunk, col))
        return RichExcelText(merged)

    runs_a: List[Tuple[str, str]] = []
    runs_b: List[Tuple[str, str]] = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        col_a = "" if tag == "equal" else color_a
        col_b = "" if tag == "equal" else color_b
        for k_a in range(i1, i2):
            c_s, w_s = toks_a[k_a]
            runs_a.append((c_s, col_a))
            if w_s:
                runs_a.append((w_s, col_a if (k_a + 1 < i2 and col_a) else ""))
        for k_b in range(j1, j2):
            c_s, w_s = toks_b[k_b]
            runs_b.append((c_s, col_b))
            if w_s:
                runs_b.append((w_s, col_b if (k_b + 1 < j2 and col_b) else ""))

    return _coalesce_runs(runs_a), _coalesce_runs(runs_b)


def _render_cell_inline_str_xml(c_ref: str, st_id: int, val: Union[str, RichExcelText, ExcelFormula]) -> str:
    if isinstance(val, ExcelFormula):
        f_clean = (val.formula or "").strip()
        if f_clean.startswith("="):
            f_clean = f_clean[1:].strip()
        esc_f = (
            re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", f_clean)
            .replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
        )
        esc_v = _xml_escape_cell(val.cached)
        return f'<c r="{c_ref}" s="{st_id}" t="str"><f>{esc_f}</f><v>{esc_v}</v></c>'
    if isinstance(val, RichExcelText):
        if not val.runs:
            return f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve"></t></is></c>'
        if len(val.runs) == 1 and not val.runs[0][1]:
            esc0 = _xml_escape_cell(val.runs[0][0])
            return f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve">{esc0}</t></is></c>'
        r_xml: List[str] = []
        for txt_chunk, rgb_hex in val.runs:
            if not txt_chunk:
                continue
            esc_c = _xml_escape_cell(txt_chunk)
            if rgb_hex:
                r_xml.append(
                    f'<r><rPr><b/><sz val="10.5"/><color rgb="{rgb_hex}"/><rFont val="Microsoft YaHei"/></rPr>'
                    f'<t xml:space="preserve">{esc_c}</t></r>'
                )
            else:
                r_xml.append(
                    f'<r><rPr><sz val="10.5"/><color rgb="FF0F172A"/><rFont val="Microsoft YaHei"/></rPr>'
                    f'<t xml:space="preserve">{esc_c}</t></r>'
                )
        return f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is>{"".join(r_xml)}</is></c>'

    esc = _xml_escape_cell(val)
    return f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>'


def _build_sheet_xml_bytes(
    rows_with_style: Sequence[Tuple[Sequence[Union[str, RichExcelText]], int]],
    col_widths: Sequence[float],
    freeze_top_row: bool = True,
) -> bytes:
    """
    `style_id`:
      - `0`: body data row (top-aligned, wrapText=1, thin borders)
      - `1`: styled header row (bold, `#E2E8F0` slate fill, centered vertically, wrapText)
      - `2`: highlight/section banner row (bold, `#DBEAFE` soft blue fill, wrapText)
      - `3`: focus attention row (`#FEF9C3` soft warm amber fill, wrapText)
      - `4`: verified pass banner row (bold, `#DCFCE7` soft emerald fill, wrapText)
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
            parts.append(_render_cell_inline_str_xml(c_ref, st_id, val))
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
        '<fills count="6">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF9C3"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>'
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
        '<cellXfs count="5">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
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

def _strip_terminal_balancing_quote_norm(ns_txt: str) -> str:
    if not ns_txt:
        return ""
    if len(ns_txt) >= 2 and ns_txt[-2] in ('”', '»', '"') and ns_txt[-1] in (".", "!", "?", "。", "！", "？"):
        return ns_txt[:-2] + ns_txt[-1]
    return ns_txt.rstrip('”»"')


def _normalize_dashes_for_probe(ns_txt: str) -> str:
    return ns_txt.replace("–", "—")


def _check_segment_against_latest_norm(ns_seg: str, latest_norm: str) -> str:
    """
    Classify `ns_seg` against `latest_norm`:
      - `'EXACT'`: 100% verbatim case-sensitive substring in `latest_norm`
      - `'INIT_CASE'`: matches `latest_norm` except first character uppercase->lowercase
      - `'QUOTE_OR_DASH'`: matches `latest_norm` after normalizing balancing closing quote or en/em dash
      - `''`: differs in words/punctuation
    """
    if not ns_seg or not latest_norm:
        return ""
    if ns_seg in latest_norm:
        return "EXACT"
    ns_low = ns_seg[:1].lower() + ns_seg[1:]
    if ns_low in latest_norm:
        return "INIT_CASE"
    stripped = _strip_terminal_balancing_quote_norm(ns_seg)
    stripped_low = stripped[:1].lower() + stripped[1:] if stripped else ""
    if stripped and (stripped in latest_norm or stripped_low in latest_norm):
        return "QUOTE_OR_DASH"
    ln_dash = _normalize_dashes_for_probe(latest_norm)
    ns_dash = _normalize_dashes_for_probe(stripped)
    ns_dash_low = ns_dash[:1].lower() + ns_dash[1:] if ns_dash else ""
    if ns_dash and (ns_dash in ln_dash or ns_dash_low in ln_dash):
        return "QUOTE_OR_DASH"
    return ""


_BARE_ELLIPSIS_SUBSPLIT_RE = re.compile(r"(?:\s*……+\s*|\s*\.\.\.+\s*|\s+…\s+|(?<=[.!?。！？])\s*…\s*)")


def _export_post_update_verification_xlsx(
    out_xlsx_path: Path,
    book_files: Sequence[Path],
    per_book_plans: Sequence[Tuple[List[BookParagraphQuote], List[List[RenderedSegmentPlan]], Dict[int, str]]],
    mode_name: str,
    baseline_entries: Sequence[BaselineEntry],
    aligned_by_row: Dict[int, List[AlignedSentencePair]],
    corpus_rows: Sequence[CorpusRow],
    corpus_index: _FastParagraphIndex,
) -> Tuple[Path, Dict[str, int]]:
    """
    Step 3: Search EVERY quote segment (splitting inline `[…]` and bare `…`/`……` ellipsis omissions)
    from the updated books back against the Latest Trilingual Corpus, and export a 3-sheet
    rich-text Excel verification report (`书稿神话回搜最新总库_人工复查核对表_{eff_date}.xlsx`):
      - Sheet 1 `需重点核对(有新改点未替)`: Sentences that had editorial adaptation/sub-clause cut AND whose
        corresponding corpus sentence ALSO changed between Old and New (or unmatched quotes), with red/blue inline word diffs.
      - Sheet 2 `原书微调(本句本次无改点)`: Quotes with subject adaptations, deleted connectors, or post-colon
        capitalization / closing quotes where that specific sentence had NO translation update in this release.
      - Sheet 3 `全书神话回搜总表`: Complete 100% audit log of all quote sub-segments across all books.
    """
    corp_vols = [cr.vol_num for cr in corpus_rows]
    corp_srcs = [cr.src_file for cr in corpus_rows]
    corp_sent_cache: Dict[int, List[Tuple[List[MergeToken], str]]] = {}

    def _get_corpus_sents(cid: int) -> List[Tuple[List[MergeToken], str]]:
        if cid not in corp_sent_cache:
            ctoks = _tokenize_plain_with_footnotes(corpus_rows[cid].tgt)
            cspans = _split_tokens_into_sentences(ctoks)
            corp_sent_cache[cid] = [(ctoks[a:b], _tokens_slice_surface(ctoks[a:b])) for a, b in cspans]
        return corp_sent_cache[cid]

    focus_rows: List[Tuple[Sequence[Union[str, RichExcelText]], int]] = [(
        (
            "序号", "所属分册", "段落序号", "摘自出处", "核查分类",
            "更新后单语稿当前句（红字为与最新总库差异）",
            "旧版底稿对应原句（红字为改前旧词）",
            "最新三语总库对应原句（蓝字为最新译文）",
            "中文原文参考", "来源总库文件 / 底表位置",
        ),
        1,
    )]
    benign_rows: List[Tuple[Sequence[Union[str, RichExcelText]], int]] = [(
        (
            "序号", "所属分册", "段落序号", "摘自出处", "匹配状态", "本句新旧总库是否有改点",
            "更新后单语稿当前句/片段（红字为原书微调处）",
            "最新三语总库对应句/片段（蓝字为总库原词）",
            "来源总库文件 / 底表位置",
        ),
        1,
    )]
    all_audit_rows: List[Tuple[Sequence[Union[str, RichExcelText]], int]] = [(
        (
            "序号", "所属分册", "段落序号", "子段号", "摘自出处",
            "回搜最新总库结果", "本次是否自动替换", "更新后单语稿引文片段", "匹配总库来源文件",
            "截取对应内容", "所在完整内容",
        ),
        1,
    )]

    def _extract_matched_slice_from_latest_tgt(cur_seg_txt: str, full_latest_txt: str) -> str:
        """Locate the exact or closest corresponding substring slice inside `full_latest_txt` for `cur_seg_txt`."""
        c_ws = _norm_ws_only(cur_seg_txt)
        f_ws = _norm_ws_only(full_latest_txt)
        if not c_ws or not f_ws:
            return ""
        idx_ex = f_ws.find(c_ws)
        if idx_ex >= 0:
            return f_ws[idx_ex : idx_ex + len(c_ws)]
        f_low = f_ws.lower()
        idx_ci = f_low.find(c_ws.lower())
        if idx_ci >= 0:
            return f_ws[idx_ci : idx_ci + len(c_ws)]
        c_strip = _strip_terminal_balancing_quote_norm(c_ws)
        if c_strip:
            idx_st = f_ws.find(c_strip)
            if idx_st >= 0:
                return f_ws[idx_st : idx_st + len(c_strip)]
            idx_st_ci = f_low.find(c_strip.lower())
            if idx_st_ci >= 0:
                return f_ws[idx_st_ci : idx_st_ci + len(c_strip)]
            f_dash_low = _normalize_dashes_for_probe(f_ws).lower()
            c_dash_low = _normalize_dashes_for_probe(c_strip).lower()
            if len(f_dash_low) == len(f_ws):
                idx_d = f_dash_low.find(c_dash_low)
                if idx_d >= 0:
                    return f_ws[idx_d : idx_d + len(c_dash_low)]
        c_toks_sl = _tokenize_plain_with_footnotes(full_latest_txt)
        b_toks_sl = _tokenize_plain_with_footnotes(cur_seg_txt)
        if c_toks_sl and b_toks_sl:
            s0_i, s1_i = _locate_excerpt_slice_in_tokens(c_toks_sl, b_toks_sl)
            if 0 <= s0_i < s1_i <= len(c_toks_sl):
                return _tokens_slice_surface(c_toks_sl[s0_i:s1_i]).strip()
        return f_ws

    cnt_exact = 0
    cnt_case_or_quote = 0
    cnt_benign_edit = 0
    cnt_focus_human = 0
    focus_seq = 0
    benign_seq = 0
    audit_seq = 0

    is_baseline_mode = mode_name in ("baseline_exact_sentence", "baseline_three_way")

    for b_idx, orig_bf in enumerate(book_files):
        q_paras, plans_2d, _ = per_book_plans[b_idx]
        for q_i, qp in enumerate(q_paras):
            cite_vol = _extract_vol_num_hint(qp.citation_text)
            non_empty_pairs = [
                (s_i, qp.segments[s_i], plans_2d[q_i][s_i])
                for s_i in range(len(qp.segments))
                if qp.segments[s_i].clean_text.strip()
            ]
            # Expand any segment that has bare `…`/`……` ellipsis omission ONLY if whole segment is not exact/case match
            sub_units: List[Tuple[str, RenderedSegmentPlan, RichSegment]] = []
            for _si, seg_obj, pl_obj in non_empty_pairs:
                cur_clean = _norm_ws_only(pl_obj.merged_clean_text if pl_obj.updated else seg_obj.clean_text)
                ns_probe = _norm_compare_text(cur_clean)
                be_probe: Optional[BaselineEntry] = (
                    baseline_entries[pl_obj.matched_ref_id]
                    if (is_baseline_mode and 0 <= pl_obj.matched_ref_id < len(baseline_entries))
                    else None
                )
                lat_probe = be_probe.latest_tgt_norm if (be_probe and be_probe.matched_corpus) else ""
                whole_hit = bool(
                    (lat_probe and _check_segment_against_latest_norm(ns_probe, lat_probe))
                    or corpus_index.find_exact_substring_hits(ns_probe)
                )
                if not whole_hit and ("…" in cur_clean or "..." in cur_clean):
                    parts_e = [x.strip() for x in _BARE_ELLIPSIS_SUBSPLIT_RE.split(cur_clean) if x.strip()]
                    if len(parts_e) >= 2 and all(len(x) >= 10 for x in parts_e):
                        for pe in parts_e:
                            sub_units.append((pe, pl_obj, seg_obj))
                        continue
                sub_units.append((cur_clean, pl_obj, seg_obj))

            total_sub = max(1, len(sub_units))
            for sub_idx, (cur_text, pl, orig_seg) in enumerate(sub_units, start=1):
                audit_seq += 1
                sub_lbl = f"{sub_idx}/{total_sub}"
                rep_lbl = "是（已自动替换改点句）" if pl.updated else "否（保持原貌）"
                ns_after = _norm_compare_text(cur_text)

                be: Optional[BaselineEntry] = (
                    baseline_entries[pl.matched_ref_id]
                    if (is_baseline_mode and 0 <= pl.matched_ref_id < len(baseline_entries))
                    else None
                )
                cr: Optional[CorpusRow] = (
                    corpus_rows[pl.matched_ref_id]
                    if (not is_baseline_mode and 0 <= pl.matched_ref_id < len(corpus_rows))
                    else None
                )

                # Resolve latest target paragraph & source label
                latest_norm = ""
                latest_full_tgt = ""
                src_label = ""
                zh_ref_txt = ""
                if be is not None and be.matched_corpus:
                    latest_norm = be.latest_tgt_norm
                    latest_full_tgt = be.latest_tgt
                    src_label = f"{be.src_file}（底表第{be.sheet_row_num}行）" if be.src_file else f"底表第{be.sheet_row_num}行"
                    zh_ref_txt = be.latest_zh or be.old_zh
                elif cr is not None:
                    latest_norm = cr.tgt_norm
                    latest_full_tgt = cr.tgt
                    src_label = cr.src_file
                    zh_ref_txt = cr.zh

                # Also fallback search `corpus_index` directly if `latest_norm` wasn't matched or didn't contain `ns_after`
                exact_cids = corpus_index.find_exact_substring_hits(ns_after)
                if exact_cids:
                    cnt_exact += 1
                    best_c_src = src_label or corpus_rows[exact_cids[0]].src_file
                    full_ex_tgt = (
                        latest_full_tgt
                        if (latest_full_tgt and ns_after in latest_norm)
                        else corpus_rows[exact_cids[0]].tgt
                    )
                    slice_ex_tgt = _extract_matched_slice_from_latest_tgt(cur_text, full_ex_tgt)
                    all_audit_rows.append(((
                        str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                        "Match (完全匹配)", rep_lbl, cur_text, best_c_src, slice_ex_tgt, full_ex_tgt,
                    ), 0))
                    continue

                if not latest_norm:
                    c_best_i, c_best_sc = corpus_index.find_best_with_context(
                        ns_after, corp_vols, corp_srcs, cite_vol=cite_vol
                    )
                    if c_best_i >= 0 and c_best_sc >= 0.58:
                        cr = corpus_rows[c_best_i]
                        latest_norm = cr.tgt_norm
                        latest_full_tgt = cr.tgt
                        src_label = cr.src_file
                        zh_ref_txt = cr.zh

                seg_tier = _check_segment_against_latest_norm(ns_after, latest_norm)
                if seg_tier == "EXACT":
                    cnt_exact += 1
                    slice_t = _extract_matched_slice_from_latest_tgt(cur_text, latest_full_tgt)
                    all_audit_rows.append(((
                        str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                        "Match (完全匹配)", rep_lbl, cur_text, src_label, slice_t, latest_full_tgt,
                    ), 0))
                    continue

                if seg_tier in ("INIT_CASE", "QUOTE_OR_DASH"):
                    cnt_case_or_quote += 1
                    st_desc = "仅首字母大小写差异（无需修改）" if seg_tier == "INIT_CASE" else "仅末尾闭合引号/破折号微调（无需修改）"
                    slice_t = _extract_matched_slice_from_latest_tgt(cur_text, latest_full_tgt)
                    all_audit_rows.append(((
                        str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                        st_desc, rep_lbl, cur_text, src_label, slice_t, latest_full_tgt,
                    ), 0))
                    continue

                # Unmatched in corpus at all?
                if not latest_norm:
                    cnt_focus_human += 1
                    focus_seq += 1
                    focus_rows.append(((
                        str(focus_seq), orig_bf.name, f"P{qp.para_idx}", qp.citation_text,
                        "⚠️ 未在最新总库检索到匹配段落",
                        cur_text, "（未匹配到底表段落）", "（请人工在总库核查该段出处）",
                        orig_seg.tmpl_hint.zh_seg if orig_seg.tmpl_hint else "",
                        src_label or "未匹配",
                    ), 3))
                    all_audit_rows.append(((
                        str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                        "⚠️ 未匹配总库（需人工核查）", rep_lbl, cur_text, "未匹配", "", "",
                    ), 3))
                    continue

                # Tier 3: Inspect non-verbatim sentence(s) inside `cur_text` individually!
                cur_toks = _tokenize_plain_with_footnotes(cur_text)
                cur_sents = [
                    (cur_toks[a:b], _tokens_slice_surface(cur_toks[a:b]))
                    for a, b in _split_tokens_into_sentences(cur_toks)
                ]
                if not cur_sents:
                    cur_sents = [(cur_toks, cur_text)]

                has_unreplaced_changed_sent = False
                if be is not None and be.matched_corpus:
                    if not be.changed:
                        # Entire paragraph is 100% unchanged between Old Baseline and Latest Corpus!
                        o_toks_all = _tokenize_plain_with_footnotes(be.latest_tgt)
                        c_sents_all = [
                            (o_toks_all[a:b], _tokens_slice_surface(o_toks_all[a:b]))
                            for a, b in _split_tokens_into_sentences(o_toks_all)
                        ]
                        for bs_toks, bs_surf in cur_sents:
                            bs_n = _norm_compare_text(bs_surf)
                            if _check_segment_against_latest_norm(bs_n, latest_norm):
                                continue
                            best_cs_surf = bs_surf
                            if c_sents_all:
                                best_cs_surf = max(
                                    c_sents_all,
                                    key=lambda cs_it: _token_slices_similarity(bs_toks, cs_it[0]),
                                )[1]
                            rich_bk, rich_cp = _build_word_diff_rich_pair(bs_surf, best_cs_surf)
                            benign_seq += 1
                            benign_rows.append(((
                                str(benign_seq), orig_bf.name, f"P{qp.para_idx}", qp.citation_text,
                                "近似匹配（原书改主语/删连词/局部微调）",
                                "本段无改点（无需修改）",
                                rich_bk, rich_cp, src_label,
                            ), 0))
                        cnt_benign_edit += 1
                        slice_t = _extract_matched_slice_from_latest_tgt(cur_text, be.latest_tgt)
                        all_audit_rows.append(((
                            str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                            "近似匹配（原书微调 · 本段无改点）", rep_lbl, cur_text, src_label, slice_t, be.latest_tgt,
                        ), 0))
                        continue

                    # `be.changed` is True! Check each differing sentence against `aligned_by_row[be.row_idx]`
                    ap_list = aligned_by_row.get(be.row_idx, [])
                    for bs_toks, bs_surf in cur_sents:
                        bs_n = _norm_compare_text(bs_surf)
                        if _check_segment_against_latest_norm(bs_n, latest_norm):
                            continue
                        bs_strip = _strip_terminal_balancing_quote_norm(bs_n)
                        bs_low = bs_strip[:1].lower() + bs_strip[1:] if bs_strip else ""

                        best_ap: Optional[AlignedSentencePair] = None
                        # 1. Substring containment check (e.g. post-colon cut or connector deletion)
                        for ap in ap_list:
                            ap_on = _norm_compare_text(ap.old_surface)
                            if bs_strip and (bs_strip in ap_on or bs_low in ap_on):
                                best_ap = ap
                                break
                        # 2. Token similarity fallback
                        if best_ap is None and ap_list:
                            best_ap = max(
                                ap_list,
                                key=lambda ap: max(
                                    _token_slices_similarity(bs_toks, ap.old_toks),
                                    _token_slices_similarity(bs_toks, ap.new_toks),
                                ),
                            )

                        if best_ap is not None and best_ap.changed:
                            has_unreplaced_changed_sent = True
                            focus_seq += 1
                            rich_bk_vs_new, rich_new_vs_bk = _build_word_diff_rich_pair(bs_surf, best_ap.new_surface)
                            rich_old_vs_new, _ = _build_word_diff_rich_pair(best_ap.old_surface, best_ap.new_surface)
                            focus_rows.append(((
                                str(focus_seq), orig_bf.name, f"P{qp.para_idx}", qp.citation_text,
                                "⚠️ 本句有截取/改主语微调，且总库本句有新改点",
                                rich_bk_vs_new,
                                rich_old_vs_new,
                                rich_new_vs_bk,
                                (orig_seg.tmpl_hint.zh_seg if (orig_seg.tmpl_hint and orig_seg.tmpl_hint.zh_seg) else zh_ref_txt)[:600],
                                src_label,
                            ), 3))
                        elif best_ap is not None:
                            benign_seq += 1
                            rich_bk, rich_cp = _build_word_diff_rich_pair(bs_surf, best_ap.new_surface)
                            benign_rows.append(((
                                str(benign_seq), orig_bf.name, f"P{qp.para_idx}", qp.citation_text,
                                "近似匹配（原书改主语/删连词 · 同段他句有改）",
                                "本句无改点（无需修改）",
                                rich_bk, rich_cp, src_label,
                            ), 0))

                    slice_be_t = _extract_matched_slice_from_latest_tgt(cur_text, be.latest_tgt)
                    if has_unreplaced_changed_sent:
                        cnt_focus_human += 1
                        all_audit_rows.append(((
                            str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                            "⚠️ 近似匹配（本句有新改点未硬替 · 需核对）", rep_lbl, cur_text, src_label, slice_be_t, be.latest_tgt,
                        ), 3))
                    else:
                        cnt_benign_edit += 1
                        all_audit_rows.append(((
                            str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                            "近似匹配（原书微调 · 本句无改点）", rep_lbl, cur_text, src_label, slice_be_t, be.latest_tgt,
                        ), 0))
                else:
                    # Mode B fallback (no old baseline provided): show diff against closest sentence in `cr`
                    c_sents_b = _get_corpus_sents(cr.row_id) if cr is not None else []
                    for bs_toks, bs_surf in cur_sents:
                        bs_n = _norm_compare_text(bs_surf)
                        if _check_segment_against_latest_norm(bs_n, latest_norm):
                            continue
                        best_cs_surf = (
                            max(c_sents_b, key=lambda cs_it: _token_slices_similarity(bs_toks, cs_it[0]))[1]
                            if c_sents_b else ""
                        )
                        rich_bk, rich_cp = _build_word_diff_rich_pair(bs_surf, best_cs_surf)
                        focus_seq += 1
                        focus_rows.append(((
                            str(focus_seq), orig_bf.name, f"P{qp.para_idx}", qp.citation_text,
                            "近似匹配（无旧版底表模式 · 请核对主语/截取）",
                            rich_bk, "（无历史底表）", rich_cp,
                            zh_ref_txt[:600], src_label,
                        ), 3))
                    cnt_focus_human += 1
                    full_cr_t = cr.tgt if cr is not None else latest_full_tgt
                    slice_cr_t = _extract_matched_slice_from_latest_tgt(cur_text, full_cr_t)
                    all_audit_rows.append(((
                        str(audit_seq), orig_bf.name, f"P{qp.para_idx}", sub_lbl, qp.citation_text,
                        "近似匹配（请核对）", rep_lbl, cur_text, src_label, slice_cr_t, full_cr_t,
                    ), 3))

    if focus_seq == 0:
        focus_rows.append(((
            "—", "全部单语书", "—", "—", "✅ 全部通过",
            "全书所有引文均已 100% 匹配最新总库，或已确认局部改主语/删连词句在本次总库中无改点，无需人工补改！",
            "", "", "", "",
        ), 4))

    saved_ver_xlsx = _write_multi_sheet_xlsx(
        out_xlsx_path,
        sheets=[
            (
                "需重点核对(有新改点未替)",
                focus_rows,
                (7.0, 26.0, 10.0, 32.0, 28.0, 48.0, 48.0, 48.0, 38.0, 28.0),
            ),
            (
                "原书微调(本句本次无改点)",
                benign_rows,
                (7.0, 26.0, 10.0, 32.0, 28.0, 20.0, 50.0, 50.0, 28.0),
            ),
            (
                "全书神话回搜总表",
                all_audit_rows,
                (8.0, 26.0, 10.0, 9.0, 32.0, 30.0, 18.0, 54.0, 30.0, 54.0, 62.0),
            ),
        ],
    )
    stats = {
        "total_verified_subsegments": audit_seq,
        "exact_match_count": cnt_exact,
        "case_or_quote_only_count": cnt_case_or_quote,
        "benign_book_edit_no_change_count": cnt_benign_edit,
        "focus_need_human_check_count": focus_seq,
        "focus_need_human_segments_count": cnt_focus_human,
    }
    return saved_ver_xlsx, stats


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

                if plan.updated and plan.manual_review_item is None and not getattr(plan, "optional_edit_override", False):
                    updated_verified += 1
                    _, conf = corpus_index.find_best(_norm_compare_text(gen_seg.clean_text))
                    if conf < 0.75:
                        mismatches.append(f"P{qp.para_idx} 更新后文本与最新总库对齐度偏低 ({conf:.2f})")
                elif plan.updated and getattr(plan, "optional_edit_override", False):
                    updated_verified += 1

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
    template_xlsx_path: Optional[Union[str, Path]] = None,
    optional_edits_table_path: Optional[Union[str, Path]] = None,
    date_suffix: str = "",
    export_highlight_copy: bool = True,
    export_baseline_snapshot: bool = True,
    insert_word_comments: bool = False,
    enable_ai_conflict_assist: bool = True,
    api_key_pool: Any = None,
    model_name: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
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

    # Smart safeguard: if user placed an optional edits table or bilingual template into `baseline_table_path`,
    # automatically reroute it to `optional_edits_table_path` / `template_xlsx_path` instead of failing header detection!
    eff_baseline_path: Optional[Path] = Path(baseline_table_path).resolve() if (baseline_table_path and str(baseline_table_path).strip()) else None
    eff_template_path: Optional[Path] = Path(template_xlsx_path).resolve() if (template_xlsx_path and str(template_xlsx_path).strip()) else None
    eff_opt_edits_path: Optional[Path] = (
        Path(optional_edits_table_path).resolve()
        if (optional_edits_table_path and str(optional_edits_table_path).strip())
        else None
    )
    if eff_baseline_path is not None and eff_baseline_path.is_file():
        if is_optional_edits_table(eff_baseline_path) and not inspect_baseline_table_groups(eff_baseline_path):
            if eff_opt_edits_path is None:
                eff_opt_edits_path = eff_baseline_path
                _log(f"ℹ️ 识别到所选表格 `{eff_baseline_path.name}` 为《可选改点表（改前/改后）》，已自动切换为全文改点替换表。")
            eff_baseline_path = None
        elif is_bilingual_template_table(eff_baseline_path):
            if eff_template_path is None:
                eff_template_path = eff_baseline_path
                _log(f"ℹ️ 识别到所选底表 `{eff_baseline_path.name}` 为《中英摘编模板》，已自动切换为中英模板辅助定位模式。")
            eff_baseline_path = None

    opt_edit_pairs: List[Tuple[str, str, str]] = []
    opt_edits_matcher: Optional[Tuple[re.Pattern[str], List[Tuple[str, str, str]]]] = None
    if eff_opt_edits_path is not None:
        if not eff_opt_edits_path.is_file():
            raise FileNotFoundError(f"可选改点表文件不存在：{eff_opt_edits_path}")
        opt_edit_pairs = _load_optional_edits_pairs(eff_opt_edits_path)
        opt_edits_matcher = _build_optional_edits_matcher(opt_edit_pairs)
        _log(f"📝 已载入《可选改点表》：{eff_opt_edits_path.name}（有效改前→改后规则 {len(opt_edit_pairs)} 条，将在全书范围搜索替换）")

    # Normalize `api_key_pool` to support any number of keys (`1..N`)
    eff_pool: Optional[ApiKeyPool] = None
    if enable_ai_conflict_assist and api_key_pool is not None and ApiKeyPool is not None:
        try:
            eff_pool = api_key_pool if isinstance(api_key_pool, ApiKeyPool) else ApiKeyPool(api_key_pool)
        except Exception:
            eff_pool = None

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

    # 2. Extract all quote paragraphs & segments across all single-language books
    _prog(22.0, f"正在解析 {len(book_files)} 册单语书的引文段落与上标页下注...")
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
        _log(f"  📖 [{b_idx + 1}/{len(book_files)}] {bf.name}：识别引文段落 {len(q_paras)} 段（{seg_cnt} 处连续引文片段）")

    # 2.5 Attach 1-to-1 Bilingual Template Hints if available
    if eff_template_path is not None and eff_template_path.is_file():
        try:
            _prog(28.0, f"正在解析中英摘编模板：{eff_template_path.name}...")
            sec_blocks = _load_bilingual_template_blocks(eff_template_path)
            enriched_cnt = _attach_template_hints_to_books(parsed_books, sec_blocks, log_fn=_log)
            _log(f"✨ 中英摘编模板已挂载：共为 {enriched_cnt} 处外文引文片段提供精确中英边界与改主语参考。")
        except Exception as ex:
            _log(f"⚠️ 读取中英摘编模板失败（将继续使用纯总库检索）：{ex}")

    has_baseline_table = bool(eff_baseline_path is not None and eff_baseline_path.is_file())
    has_baseline_dir = bool(eff_baseline_path is not None and eff_baseline_path.is_dir())
    has_baseline = has_baseline_table or has_baseline_dir
    mode_name = "baseline_exact_sentence" if has_baseline else "direct_corpus"
    selected_baseline_label = ""

    exact_unchanged_count = 0
    changed_corpus_paras_count = 0
    outside_excerpt_skipped_count = 0
    updated_quotes_count = 0
    preserved_book_edits_count = 0
    manual_review_items: List[Dict[str, Any]] = []
    raw_sentence_diffs: List[Dict[str, Any]] = []
    all_corpus_changed_sent_records: List[Dict[str, Any]] = []
    aligned_by_row: Dict[int, List[AlignedSentencePair]] = {}

    # Track per-book plans for surgical DOCX writing & closed-loop self-check
    per_book_plans: List[Tuple[List[BookParagraphQuote], List[List[RenderedSegmentPlan]], Dict[int, str]]] = []

    # Track paragraph summary rows (`涉及改点段落汇总表`) and baseline snapshot data
    para_summary_records: List[Dict[str, Any]] = []
    baseline_raw_rows: List[List[str]] = []
    baseline_entries: List[BaselineEntry] = []
    baseline_groups: List[Dict[str, Any]] = []
    selected_old_tgt_col_in_raw: int = -1

    if mode_name == "baseline_exact_sentence":
        base_p = eff_baseline_path  # type: ignore[assignment]
        assert base_p is not None
        if has_baseline_dir:
            _prog(35.0, f"正在读取旧版 Word 神话库目录：{base_p.name}...")
            selected_baseline_label = f"旧版Word库({base_p.name})"
            baseline_entries = _load_old_docx_corpus_as_baseline(
                old_dir=base_p,
                corpus_rows=corpus_rows,
                zh_map=zh_map,
                en_map=en_map,
                zh_index=zh_index,
                corpus_index=corpus_index,
                log_fn=_log,
            )
        else:
            _prog(35.0, f"正在读取《旧版神话段落底表》：{base_p.name}...")
            baseline_raw_rows = _read_table_rows_any(base_p)
            baseline_groups = _detect_groups_from_rows(baseline_raw_rows)
            if not baseline_groups:
                raise ValueError(f"无法在旧版底表第 1 行识别到有效的版本列组：{base_p.name}")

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
            selected_old_tgt_col_in_raw = tc
            _log(f"🎯 旧版底表基准列已选定：【{selected_baseline_label}】（外文位于第 {tc + 1} 列）")

            # Match every baseline row to latest trilingual corpus
            _prog(42.0, "正在将旧版底表全部段落与最新三语总库逐段精准配对...")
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

                hit: Optional[CorpusRow] = None
                if not _is_non_quote_footnote_row(ozn, ot, otn):
                    hit = zh_map.get(ozn) if ozn else None
                    if hit is None and oen and len(oen) >= 20:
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
                    be.rel_path = hit.rel_path
                    be.vol_num = hit.vol_num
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
            f"🔍 旧版共 {len(baseline_entries)} 段：新旧完全一致 {len(baseline_entries) - changed_corpus_paras_count} 段"
            f"（100% 跳过不触碰），存在译文改点 {changed_corpus_paras_count} 段。"
        )

        # Step 1: Extract complete, non-misaligned sentence-level pairs (`1:1`, `1:N` split, `N:1` merge)
        _prog(46.0, "正在提取新旧改动段落的完整句级对照（含 1拆N / N合1 防错位对齐）...")
        aligned_by_row = _align_all_changed_baseline_paragraphs(
            baseline_entries=baseline_entries,
            eff_pool=eff_pool,
            model_name=model_name,
            api_mode=api_mode,
            log_fn=_log,
            prog_fn=_prog,
        )

        base_index = _FastParagraphIndex(
            [be.old_tgt_norm for be in baseline_entries],
            [be.words_low for be in baseline_entries],
        )
        base_vols = [be.vol_num for be in baseline_entries]
        base_srcs = [be.src_file for be in baseline_entries]

        ref_books_by_row: Dict[int, Counter[str]] = defaultdict(Counter)
        row_in_slice_updated: Set[int] = set()
        sent_hit_counter: Counter[Tuple[int, str, str]] = Counter()

        # Step 2: Lock each book quote paragraph (with volume + citation-block disambiguation) & replace verbatim sentences ONLY!
        for b_idx, (bf, _members, _root, q_paras, fn_notes) in enumerate(parsed_books):
            pct = 54.0 + (b_idx / max(1, len(parsed_books))) * 22.0
            _prog(pct, f"正在锁定段落并精准替换第 {b_idx + 1}/{len(parsed_books)} 册：{bf.name}...")
            book_short = bf.stem

            # Pre-group by `citation_para_idx` so unambiguous longer paragraphs in a citation block disambiguate short sibling quotes!
            block_sib_srcs: Dict[int, Set[str]] = defaultdict(set)
            block_sib_rows: Dict[int, List[int]] = defaultdict(list)
            for qp_pre in q_paras:
                for seg_pre in qp_pre.segments:
                    ns_pre = _norm_compare_text(seg_pre.clean_text)
                    if len(ns_pre) >= 40:
                        ex_h = base_index.find_exact_substring_hits(ns_pre)
                        if len(ex_h) == 1:
                            r0_i = ex_h[0]
                            if baseline_entries[r0_i].src_file:
                                block_sib_srcs[qp_pre.citation_para_idx].add(baseline_entries[r0_i].src_file)
                            block_sib_rows[qp_pre.citation_para_idx].append(r0_i)

            book_plans_2d: List[List[RenderedSegmentPlan]] = []
            for qp in q_paras:
                cite_vol = _extract_vol_num_hint(qp.citation_text)
                sib_srcs = block_sib_srcs.get(qp.citation_para_idx)
                sib_rows = block_sib_rows.get(qp.citation_para_idx)
                seg_plans_for_p: List[RenderedSegmentPlan] = []

                for seg in qp.segments:
                    if not seg.clean_text.strip():
                        seg_plans_for_p.append(RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text))
                        continue

                    ns = _norm_compare_text(seg.clean_text)
                    best_ri, conf = base_index.find_best_with_context(
                        ns,
                        doc_vols=base_vols,
                        doc_src_files=base_srcs,
                        cite_vol=cite_vol,
                        sibling_src_files=sib_srcs,
                        sibling_row_idxs=sib_rows,
                    )
                    if best_ri < 0 or conf < 0.58:
                        c_ri, c_conf = corpus_index.find_best(ns)
                        if c_ri >= 0 and c_conf == 1.0:
                            exact_unchanged_count += 1
                        seg_plans_for_p.append(RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text))
                        continue

                    be = baseline_entries[best_ri]
                    if not be.changed:
                        exact_unchanged_count += 1
                        seg_plans_for_p.append(RenderedSegmentPlan(
                            updated=False,
                            merged_clean_text=seg.clean_text,
                            matched_ref_id=best_ri,
                        ))
                        continue

                    ref_books_by_row[best_ri][book_short] += 1
                    ap_for_row = aligned_by_row.get(best_ri, [])
                    plan, rep_sents = _exact_replace_locked_segment(
                        seg=seg,
                        base_rpr=qp.base_rpr,
                        aligned_pairs=ap_for_row,
                    )
                    plan.matched_ref_id = best_ri
                    preserved_book_edits_count += plan.preserved_edits_count

                    if plan.updated:
                        updated_quotes_count += 1
                        row_in_slice_updated.add(best_ri)
                        loc_tag = f"旧库:{Path(be.rel_path).name}" if has_baseline_dir else f"底表第{be.sheet_row_num}行"
                        for sb_s, sa_s, align_lbl in rep_sents:
                            sent_hit_counter[(best_ri, sb_s, sa_s)] += 1
                            rem_parts = [loc_tag]
                            if plan.preserved_edits_count > 0:
                                rem_parts.append("同段改主语/删词句已原样保护")
                            if seg.footnotes:
                                rem_parts.append("已保留原书上标页下注")
                            raw_sentence_diffs.append({
                                "book_name": bf.name,
                                "para_label": f"P{qp.para_idx}",
                                "citation": qp.citation_text,
                                "before_sent": sb_s,
                                "after_sent": sa_s,
                                "align_mode": align_lbl,
                                "status": "原句精准替换",
                                "remark": "；".join(rem_parts),
                            })
                    else:
                        if plan.outside_excerpt_skipped:
                            outside_excerpt_skipped_count += 1
                        else:
                            exact_unchanged_count += 1

                    seg_plans_for_p.append(plan)
                book_plans_2d.append(seg_plans_for_p)
            per_book_plans.append((q_paras, book_plans_2d, fn_notes))

        # Populate `all_corpus_changed_sent_records` (Sheet 2 of `改前改后句子对照表`) & `para_summary_records` (`涉及改点段落汇总表`)
        for be in baseline_entries:
            if not be.changed:
                continue
            loc_str = f"旧库:{Path(be.rel_path).name}" if has_baseline_dir else f"第 {be.sheet_row_num} 行"
            for ap in aligned_by_row.get(be.row_idx, []):
                if not ap.changed:
                    continue
                hit_c = sent_hit_counter.get((be.row_idx, ap.old_surface.strip(), ap.new_surface.strip()), 0)
                all_corpus_changed_sent_records.append({
                    "sheet_row": loc_str,
                    "src_file": be.src_file or "最新总库",
                    "align_mode": _format_align_mode_label(ap.old_sent_count, ap.new_sent_count),
                    "hit_count": str(hit_c),
                    "old_sent": ap.old_surface.strip(),
                    "new_sent": ap.new_surface.strip(),
                })

            ref_counter = ref_books_by_row.get(be.row_idx)
            if not ref_counter and len(baseline_entries) > 2500:
                continue
            ref_desc = (
                "；".join(f"{bk} ({cnt}次)" for bk, cnt in ref_counter.items())
                if ref_counter else "当前单语书未检出引用"
            )
            if be.row_idx in row_in_slice_updated:
                scope_desc = "是（已锁定段落执行原句精准替换）"
            elif ref_counter:
                scope_desc = "总库他句有改（本处未摘取，或涉局部改主语详见复查核对表）"
            else:
                scope_desc = "未在当前单语书引用"
            para_summary_records.append({
                "sheet_row": loc_str,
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
        ai_status_str = f"已启用 AI 智能边界与主语裁决（并发密钥池：{len(eff_pool)} 个 Key）" if eff_pool is not None else "离线规则模式（未配置或未启用 AI Key）"
        _log(f"🧭 当前未提供历史外文底表，已启用「总库直连检索模式」｜ {ai_status_str}")
        corp_tok_cache: Dict[int, List[MergeToken]] = {}
        matched_corpus_order: List[int] = []
        matched_corpus_seen: Set[int] = set()
        ref_books_by_cid: Dict[int, Counter[str]] = defaultdict(Counter)
        changed_cids: Set[int] = set()
        conflict_cids: Set[int] = set()

        def _locate_best_corpus_cid(seg_obj: RichSegment, ns_txt: str) -> Tuple[int, float]:
            # If bilingual template hint is attached, try matching Chinese excerpt against corpus Chinese first!
            if seg_obj.tmpl_hint and seg_obj.tmpl_hint.zh_seg:
                zh_q = _norm_compare_text(seg_obj.tmpl_hint.zh_seg)
                if len(zh_q) >= 12:
                    zh_exact = zh_index.find_exact_substring_hits(zh_q)
                    if not zh_exact and len(zh_q) >= 28:
                        # Sentence 1 might have rewritten subject in Chinese; probe body tail!
                        zh_exact = zh_index.find_exact_substring_hits(zh_q[len(zh_q) // 3:])
                    if len(zh_exact) == 1:
                        return zh_exact[0], 0.99
                    if len(zh_exact) > 1:
                        # Tie-break among candidate rows by target-language word overlap
                        q_wset = set(_extract_words_lower(ns_txt))
                        best_c = max(zh_exact, key=lambda idx_c: len(q_wset & corpus_rows[idx_c].word_set))
                        return best_c, 0.98
                    z_cid, z_sc = zh_index.find_best(zh_q)
                    if z_cid >= 0 and z_sc >= 0.72:
                        return z_cid, z_sc
            return corpus_index.find_best(ns_txt)

        # Pass 1: Locate slices & collect deduplicated hard boundary/subject candidates for concurrent AI arbitration
        # Key: `(ns_txt, cid)` -> `(book_vis_txt, cand_slice_txt, CorpusRow, Optional[TemplateSegmentHint])`
        pending_ai_jobs: Dict[Tuple[str, int], Tuple[str, str, CorpusRow, Optional[TemplateSegmentHint]]] = {}
        precomputed_slices: Dict[Tuple[int, int, int], Tuple[int, float, int, int]] = {}

        for b_idx, (_bf, _members, _root, q_paras, _fn_notes) in enumerate(parsed_books):
            for q_i, qp in enumerate(q_paras):
                for s_i, seg in enumerate(qp.segments):
                    if not seg.clean_text.strip():
                        continue
                    ns = _norm_compare_text(seg.clean_text)
                    exact_hits = corpus_index.find_exact_substring_hits(ns)
                    if exact_hits:
                        precomputed_slices[(b_idx, q_i, s_i)] = (exact_hits[0], 1.0, -1, -1)
                        continue

                    cid, conf = _locate_best_corpus_cid(seg, ns)
                    if cid < 0 or conf < 0.55:
                        precomputed_slices[(b_idx, q_i, s_i)] = (-1, conf, 0, 0)
                        continue

                    if cid not in corp_tok_cache:
                        corp_tok_cache[cid] = _tokenize_plain_with_footnotes(corpus_rows[cid].tgt)
                    c_toks = corp_tok_cache[cid]
                    b_toks = _tokenize_rich_segment(seg, fallback_rpr=qp.base_rpr)
                    c0, c1 = _locate_excerpt_slice_in_tokens(
                        c_toks, b_toks, tmpl_hint=seg.tmpl_hint, corpus_row=corpus_rows[cid]
                    )
                    precomputed_slices[(b_idx, q_i, s_i)] = (cid, conf, c0, c1)

                    if eff_pool is not None and c1 > c0:
                        raw_sl = c_toks[c0:c1]
                        b_sents_chk = _split_tokens_into_sentences(b_toks)
                        c_sents_chk = _split_tokens_into_sentences(raw_sl)
                        b_s1_chk = b_toks[b_sents_chk[0][0]:b_sents_chk[0][1]] if b_sents_chk else b_toks
                        c_s1_chk = raw_sl[c_sents_chk[0][0]:c_sents_chk[0][1]] if c_sents_chk else raw_sl
                        b_rest_chk = b_toks[b_sents_chk[0][1]:] if len(b_sents_chk) >= 2 else []
                        c_rest_chk = raw_sl[c_sents_chk[0][1]:] if len(c_sents_chk) >= 2 else []

                        # Skip confirmed Wackernagel/opening connector omissions with 1-to-1 sentence alignment (handled 100% deterministically)
                        if _check_opening_connector_omission(b_s1_chk, c_s1_chk) and len(b_sents_chk) == len(c_sents_chk):
                            continue

                        t_fl = _compute_template_boundary_flags(seg.tmpl_hint, corpus_rows[cid])
                        # Skip pre-comma/colon ordinal/connector-stripped excerpts whose opening 3+ words already match 1-to-1 and sentence counts match (`Másodszor, tudnotok...` -> `Tudnotok...`)
                        if (
                            c0 > 0
                            and c_toks[c0 - 1].core in (",", "，", ":", "：", ";", "；")
                            and len(b_s1_chk) >= 3
                            and len(c_s1_chk) >= 3
                            and [t.low for t in b_s1_chk[:3]] == [t.low for t in c_s1_chk[:3]]
                            and len(b_sents_chk) == len(c_sents_chk)
                            and (c1 == len(c_toks) or t_fl["ends_at_para_end"])
                        ):
                            continue
                        if (
                            t_fl["starts_at_para_start"]
                            and t_fl["ends_at_para_end"]
                            and not t_fl["s1_editorial_rewrite"]
                            and c0 == 0
                            and c1 == len(c_toks)
                        ):
                            continue

                        s1_diff = not _tokens_match_modulo_dash_and_init_case(b_s1_chk, c_s1_chk, allow_init_case_diff=True)
                        sl_surface = _tokens_slice_surface(raw_sl)
                        len_ratio = len(sl_surface) / max(1, len(seg.clean_text.strip()))

                        needs_ai = (
                            (c0 > 0 and s1_diff)
                            or (c1 < len(c_toks) and len(b_sents_chk) != len(c_sents_chk))
                            or t_fl["s1_editorial_rewrite"]
                            or t_fl["cut_after_colon"]
                            or len_ratio < 0.86
                            or len_ratio > 1.16
                            or (s1_diff and len(b_sents_chk) >= 2 and _tokens_match_modulo_dash_and_init_case(b_rest_chk, c_rest_chk))
                            or (c0 > 0 and b_toks[0].low != raw_sl[0].low)
                        )
                        if needs_ai and (ns, cid) not in pending_ai_jobs:
                            pending_ai_jobs[(ns, cid)] = (
                                seg.clean_text.strip(),
                                sl_surface,
                                corpus_rows[cid],
                                seg.tmpl_hint,
                            )

        ai_verdict_cache: Dict[Tuple[str, int], Dict[str, str]] = {}
        if pending_ai_jobs and eff_pool is not None:
            pool_workers = max(1, min(12, len(eff_pool)))
            _prog(48.0, f"正在调用 AI 并发裁决 {len(pending_ai_jobs)} 处疑难截取/改主语边界（{len(eff_pool)} Key 并发）...")
            _log(f"🤖 启动 AI 智能边界与主语微调裁决：去重后共 {len(pending_ai_jobs)} 处疑难片段（并发线程：{pool_workers}）...")

            def _run_one_ai(job_item: Tuple[Tuple[str, int], Tuple[str, str, CorpusRow, Optional[TemplateSegmentHint]]]) -> Tuple[Tuple[str, int], Optional[Dict[str, str]]]:
                j_key, (b_txt, sl_txt, cr_obj, th_obj) = job_item
                try:
                    res_d = _call_ai_mode_b_arbiter_single(
                        book_text=b_txt,
                        cand_slice_text=sl_txt,
                        corpus_row=cr_obj,
                        tmpl_hint=th_obj,
                        api_key_pool=eff_pool,
                        model_name=model_name,
                        api_mode=api_mode,
                    )
                    return j_key, res_d
                except Exception as ex_ai:
                    _log(f"  ⚠️ AI 裁决单条回退本地规则：{ex_ai}")
                    return j_key, None

            with ThreadPoolExecutor(max_workers=pool_workers) as ex_pool:
                for j_k, j_res in ex_pool.map(_run_one_ai, list(pending_ai_jobs.items())):
                    if j_res is not None:
                        ai_verdict_cache[j_k] = j_res
            _log(f"✅ AI 疑难边界裁决完成：成功获取 {len(ai_verdict_cache)}/{len(pending_ai_jobs)} 条裁决结果。")

        # Pass 2: Execute segment merging & post-merge sanity self-check across all books
        for b_idx, (bf, _members, _root, q_paras, fn_notes) in enumerate(parsed_books):
            pct = 56.0 + (b_idx / max(1, len(parsed_books))) * 20.0
            _prog(pct, f"正在合并与自检第 {b_idx + 1}/{len(parsed_books)} 册：{bf.name}...")
            book_short = bf.stem
            book_plans_2d = []

            for q_i, qp in enumerate(q_paras):
                seg_plans_for_p = []
                for s_i, seg in enumerate(qp.segments):
                    if not seg.clean_text.strip():
                        seg_plans_for_p.append(RenderedSegmentPlan(updated=False, merged_clean_text=seg.clean_text))
                        continue

                    ns = _norm_compare_text(seg.clean_text)
                    cid, conf, c0, c1 = precomputed_slices.get((b_idx, q_i, s_i), (-1, 0.0, 0, 0))
                    if cid >= 0 and c0 == -1 and c1 == -1:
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

                    if cid < 0 or conf < 0.55:
                        m_item = {
                            "book_name": bf.name,
                            "para_idx": qp.para_idx,
                            "citation": qp.citation_text,
                            "book_snippet": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                            "old_snippet": "（无检查底表）",
                            "new_snippet": "",
                            "suggested_text": _norm_ws_only(_format_segment_with_footnotes_visible(seg)),
                            "reason": "无底表模式：未在最新三语总库中检索到高置信度对应段落，已原样保留并请人工核查",
                            "zh_ref": seg.tmpl_hint.zh_seg if seg.tmpl_hint else "",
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

                    c_toks = corp_tok_cache[cid]
                    ai_verd = ai_verdict_cache.get((ns, cid))
                    plan = _direct_corpus_merge_segment(
                        seg=seg,
                        base_rpr=qp.base_rpr,
                        c_toks=c_toks,
                        c0=c0,
                        c1=c1,
                        book_meta=(bf.name, qp.para_idx, qp.citation_text),
                        corpus_row=corpus_rows[cid],
                        ai_verdict=ai_verd,
                    )
                    plan.matched_ref_id = cid
                    plan = _sanity_validate_segment_plan(seg, plan, (bf.name, qp.para_idx, qp.citation_text))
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
                        rem_parts = ["AI+模板辅助同步" if ai_verd else "无底表直连更新"]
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
                                "status": "已同步(含批注复核)" if plan.manual_review_item else "已自动同步",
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
            scope_desc = "是（已同步更新单语稿截取片段）" if cid in changed_cids else "是（疑难截取/改主语已保护并加批注）"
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

    # 4. Write clean updated `.docx` (`更新后单语稿/`, with optional Word `<w:comment>` on review items)
    #    and optional yellow-highlighted `.docx` (`更新黄底审阅稿/`)
    _prog(78.0, "正在外科手术式写入《更新后单语稿》" + ("与《更新黄底审阅稿》..." if export_highlight_copy else "..."))
    total_comments_injected = 0
    optional_edits_replaced_count = 0
    for b_idx, (bf, members, doc_root, _q_paras_orig, _fn_notes) in enumerate(parsed_books):
        q_paras, book_plans_2d, fn_notes_map = per_book_plans[b_idx]
        any_para_updated = any(
            plan.updated
            for p_plans in book_plans_2d
            for plan in p_plans
        )
        has_review_comments = bool(insert_word_comments and any(
            plan.manual_review_item is not None
            for p_plans in book_plans_2d
            for plan in p_plans
        ))
        if not any_para_updated and not has_review_comments and opt_edits_matcher is None:
            _write_docx_members(updated_books_dir / bf.name, members, members["word/document.xml"])
            if export_highlight_copy:
                _write_docx_members(highlight_books_dir / bf.name, members, members["word/document.xml"])
            continue

        hl_root: Optional[ET.Element] = copy.deepcopy(doc_root) if export_highlight_copy else None
        hl_comments: List[Tuple[ET.Element, Dict[str, Any]]] = []
        if hl_root is not None:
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
                if insert_word_comments:
                    for pl in book_plans_2d[q_i]:
                        if pl.manual_review_item is not None and qp.para_idx < len(hl_p_list):
                            hl_comments.append((hl_p_list[qp.para_idx], pl.manual_review_item))
                            break

        # Mutate `doc_root` for clean `更新后单语稿/`
        clean_comments: List[Tuple[ET.Element, Dict[str, Any]]] = []
        for q_i, qp in enumerate(q_paras):
            if any(pl.updated for pl in book_plans_2d[q_i]):
                _surgically_replace_paragraph_runs(
                    qp.p_el,
                    qp,
                    book_plans_2d[q_i],
                    highlight_mode=False,
                )
            if insert_word_comments:
                for pl in book_plans_2d[q_i]:
                    if pl.manual_review_item is not None:
                        clean_comments.append((qp.p_el, pl.manual_review_item))
                        break

        # Full-document search & replace from `可选改点表` (covering titles, `摘自` citations, scripture verses, body text, tables, footnotes)
        book_opt_hits = 0
        extra_clean_parts: Dict[str, bytes] = {}
        extra_hl_parts: Dict[str, bytes] = {}
        if opt_edits_matcher is not None:
            body_clean = doc_root.find(f"{W}body")
            body_p_clean = body_clean.findall(f"{W}p") if body_clean is not None else []
            body_p_idx_map = {id(p_node): idx_p for idx_p, p_node in enumerate(body_p_clean)}
            qp_by_para_idx = {qp.para_idx: (q_i, qp) for q_i, qp in enumerate(q_paras)}
            touched_body_p_indices: Set[int] = set()

            all_clean_ps = doc_root.findall(f".//{W}p")
            all_hl_ps = hl_root.findall(f".//{W}p") if hl_root is not None else []

            for p_pos_i, p_node_c in enumerate(all_clean_ps):
                p_hits = _replace_optional_edits_in_paragraph_xml(p_node_c, opt_edits_matcher, highlight_mode=False)
                if hl_root is not None and p_pos_i < len(all_hl_ps):
                    _replace_optional_edits_in_paragraph_xml(all_hl_ps[p_pos_i], opt_edits_matcher, highlight_mode=True)
                if not p_hits:
                    continue
                book_opt_hits += len(p_hits)
                b_pi = body_p_idx_map.get(id(p_node_c), -1)
                if b_pi >= 0:
                    touched_body_p_indices.add(b_pi)
                para_lbl = f"P{b_pi}" if b_pi >= 0 else "表格/文本框"
                cite_lbl = qp_by_para_idx[b_pi][1].citation_text if b_pi in qp_by_para_idx else "全文替换(标题/摘自/经文/正文)"
                for old_h, new_h, pos_src in p_hits:
                    raw_sentence_diffs.append({
                        "book_name": bf.name,
                        "para_label": para_lbl,
                        "citation": cite_lbl,
                        "before_sent": old_h,
                        "after_sent": new_h,
                        "align_mode": "可选改点表替换",
                        "status": "可选改点表替换",
                        "remark": f"来自可选改点表（{pos_src}）",
                    })

            # Also apply `可选改点表` inside `word/footnotes.xml` and `word/endnotes.xml` if present
            for note_part in ("word/footnotes.xml", "word/endnotes.xml"):
                if note_part in members:
                    n_root_c = _parse_xml_bytes_safe(members[note_part])
                    n_root_h = copy.deepcopy(n_root_c) if hl_root is not None else None
                    n_ps_c = n_root_c.findall(f".//{W}p")
                    n_ps_h = n_root_h.findall(f".//{W}p") if n_root_h is not None else []
                    part_changed = False
                    for np_i, np_c in enumerate(n_ps_c):
                        nh = _replace_optional_edits_in_paragraph_xml(np_c, opt_edits_matcher, highlight_mode=False)
                        if n_root_h is not None and np_i < len(n_ps_h):
                            _replace_optional_edits_in_paragraph_xml(n_ps_h[np_i], opt_edits_matcher, highlight_mode=True)
                        if nh:
                            part_changed = True
                            book_opt_hits += len(nh)
                            for old_h, new_h, pos_src in nh:
                                raw_sentence_diffs.append({
                                    "book_name": bf.name,
                                    "para_label": "页下注/尾注",
                                    "citation": "全文替换(脚注/尾注)",
                                    "before_sent": old_h,
                                    "after_sent": new_h,
                                    "align_mode": "可选改点表替换",
                                    "status": "可选改点表替换",
                                    "remark": f"来自可选改点表（{pos_src}）",
                                })
                    if part_changed:
                        ET.register_namespace("w", W_URI)
                        ET.register_namespace("r", R_URI)
                        extra_clean_parts[note_part] = ET.tostring(n_root_c, encoding="utf-8", xml_declaration=True)
                        if n_root_h is not None:
                            extra_hl_parts[note_part] = ET.tostring(n_root_h, encoding="utf-8", xml_declaration=True)

            # Sync touched footnote explanation paragraphs & quote segment expectations for closed-loop self-check & verification report
            if touched_body_p_indices:
                for f_pi in list(fn_notes_map.keys()):
                    if f_pi in touched_body_p_indices and f_pi < len(body_p_clean):
                        fn_notes_map[f_pi] = "".join(
                            t.text or "" for t in body_p_clean[f_pi].findall(f".//{W}t")
                        ).strip()
                for qp_c in q_paras:
                    if qp_c.citation_para_idx in touched_body_p_indices and 0 <= qp_c.citation_para_idx < len(body_p_clean):
                        qp_c.citation_text = "".join(
                            t.text or "" for t in body_p_clean[qp_c.citation_para_idx].findall(f".//{W}t")
                        ).strip()
                for t_pi in touched_body_p_indices:
                    if t_pi in qp_by_para_idx:
                        q_i_t, qp_t = qp_by_para_idx[t_pi]
                        _, post_segs, _ = _parse_paragraph_rich_segments(qp_t.p_el)
                        if len(post_segs) == len(qp_t.segments):
                            for s_i_t, p_seg in enumerate(post_segs):
                                pl_t = book_plans_2d[q_i_t][s_i_t]
                                prev_exp = pl_t.merged_clean_text if pl_t.updated else qp_t.segments[s_i_t].clean_text
                                if _norm_ws_only(p_seg.clean_text) != _norm_ws_only(prev_exp):
                                    pl_t.merged_clean_text = p_seg.clean_text
                                    pl_t.updated = True
                                    pl_t.optional_edit_override = True

        optional_edits_replaced_count += book_opt_hits

        if not any_para_updated and not has_review_comments and book_opt_hits == 0:
            _write_docx_members(updated_books_dir / bf.name, members, members["word/document.xml"])
            if export_highlight_copy:
                _write_docx_members(highlight_books_dir / bf.name, members, members["word/document.xml"])
            continue

        if hl_root is not None:
            hl_base_members = dict(members)
            hl_base_members.update(extra_hl_parts)
            hl_members = _inject_word_comments_into_docx(hl_base_members, hl_root, hl_comments) if hl_comments else hl_base_members
            _write_docx_members(highlight_books_dir / bf.name, hl_members, _serialize_doc_xml(hl_root, hl_members))

        total_comments_injected += len(clean_comments)
        clean_base_members = dict(members)
        clean_base_members.update(extra_clean_parts)
        clean_members = _inject_word_comments_into_docx(clean_base_members, doc_root, clean_comments) if clean_comments else clean_base_members
        _write_docx_members(updated_books_dir / bf.name, clean_members, _serialize_doc_xml(doc_root, clean_members))

    if opt_edits_matcher is not None:
        _log(f"📝 《可选改点表》全书范围搜索替换完成：共命中并替换 {optional_edits_replaced_count} 处。")

    comment_note = f"（已为 {total_comments_injected} 处需人工核对段落插入 Word 批注）" if total_comments_injected else ""
    _log(f"📄 已导出纯净版《更新后单语稿》：{len(book_files)} 册 -> {updated_books_dir.name}/ {comment_note}")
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

    # 5.5 Step 3: Post-Update Full Quote Search Back Against Latest Trilingual Corpus (`书稿引文回搜最新总库_人工复查核对表`)
    _prog(91.0, "正在将更新后全书引文回搜最新总库，生成《人工复查核对表》...")
    verification_report_xlsx, ver_stats = _export_post_update_verification_xlsx(
        out_xlsx_path=out_p / f"书稿神话回搜最新总库_人工复查核对表_{eff_date}.xlsx",
        book_files=book_files,
        per_book_plans=per_book_plans,
        mode_name=mode_name,
        baseline_entries=baseline_entries,
        aligned_by_row=aligned_by_row,
        corpus_rows=corpus_rows,
        corpus_index=corpus_index,
    )
    _log(
        f"🔎 引文回搜最新总库核对完成（共 {ver_stats['total_verified_subsegments']} 处引文子段）："
        f"完全匹配(Match) {ver_stats['exact_match_count']} 处 ｜ "
        f"仅大小写/闭合引号微调 {ver_stats['case_or_quote_only_count']} 处 ｜ "
        f"原书改主语/删词(本句无改点) {ver_stats['benign_book_edit_no_change_count']} 处 ｜ "
        f"需重点核对(有新改点未硬替) {ver_stats['focus_need_human_check_count']} 条 -> {verification_report_xlsx.name}"
    )

    # 6. Export Excel & CSV Reports
    _prog(95.0, "正在导出《改前改后句子对照表》《涉及改点段落汇总表》与最新《神话段落检查底表》快照...")

    # Count cross-book occurrences of each changed sentence pair
    sent_pair_freq: Counter[Tuple[str, str]] = Counter(
        (item["before_sent"], item["after_sent"]) for item in raw_sentence_diffs
    )
    updated_sentences_count = len(raw_sentence_diffs)
    manual_review_count = (
        int(ver_stats["focus_need_human_check_count"])
        if mode_name == "baseline_exact_sentence"
        else len(manual_review_items)
    )

    # Workbook 1: `改前改后句子对照表_{eff_date}.xlsx` (3 sheets with inline red/blue word diff)
    s1_rows: List[Tuple[Sequence[Union[str, RichExcelText]], int]] = [(
        (
            "序号", "所属分册", "段落序号", "摘自出处",
            "改前句子（旧稿完整句 · 红字为改前）",
            "改后句子（最新完整句 · 蓝字为改后）",
            "句子对齐方式", "同句全书替换次数", "状态", "备注",
        ),
        1,
    )]
    for idx_s, item in enumerate(raw_sentence_diffs, start=1):
        freq = sent_pair_freq[(item["before_sent"], item["after_sent"])]
        rich_b, rich_a = _build_word_diff_rich_pair(item["before_sent"], item["after_sent"])
        s1_rows.append(((
            str(idx_s),
            item["book_name"],
            item["para_label"],
            item["citation"],
            rich_b,
            rich_a,
            str(item.get("align_mode") or "1句→1句"),
            str(freq),
            item["status"],
            item["remark"],
        ), 0))

    if mode_name == "baseline_exact_sentence":
        s2_title = "底表新旧全量改点句子库"
        s2_widths: Tuple[float, ...] = (8.0, 16.0, 30.0, 22.0, 16.0, 56.0, 56.0)
        s2_rows: List[Tuple[Sequence[Union[str, RichExcelText]], int]] = [(
            ("序号", "底表/旧库位置", "最新总库文件", "句子对齐方式", "单语书命中替换次数", "旧版完整句（红字改前）", "最新完整句（蓝字改后）"),
            1,
        )]
        for idx_c, crec in enumerate(all_corpus_changed_sent_records, start=1):
            rb_c, ra_c = _build_word_diff_rich_pair(crec["old_sent"], crec["new_sent"])
            s2_rows.append(((
                str(idx_c),
                crec["sheet_row"],
                crec["src_file"],
                crec["align_mode"],
                crec["hit_count"],
                rb_c,
                ra_c,
            ), 0))
    else:
        s2_title = "需人工复核清单"
        s2_widths = (8.0, 26.0, 11.0, 32.0, 46.0, 46.0, 46.0, 46.0, 34.0)
        s2_rows = [(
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
        f"锁定段落·原句一模一样精准替换模式（旧版基准：{selected_baseline_label}）"
        if mode_name == "baseline_exact_sentence"
        else "无底表总库直连倒排检索模式"
    )
    sc_banner = (
        "✅ 闭环自检 100% 通过（全部更新引文、局部微调保护、上标页下注与段内 […] 均核验无误）"
        if self_check_passed
        else "⚠️ 闭环自检发现需关注项，请核对下方各册明细"
    )
    s3_rows: List[Tuple[Sequence[Union[str, RichExcelText]], int]] = [
        (("统计 / 自检项目", "结果与说明"), 1),
        (("运行更新模式", mode_human), 0),
        (("处理单语书册数", f"{len(book_files)} 册"), 0),
        (("扫描引文片段总数", f"{total_quotes_scanned} 处"), 0),
        (("新旧总库一致直接跳过", f"{exact_unchanged_count} 处（0 误伤保护原书一切截取/改主语/删词）"), 0),
        (("涉及总库改动段落数", f"{changed_corpus_paras_count} 段"), 0),
        (("总库他句有改但本处未摘取跳过", f"{outside_excerpt_skipped_count} 处"), 0),
        (("实际精准替换引文片段数", f"{updated_quotes_count} 处"), 0),
        (("实际精准替换完整句条数", f"{updated_sentences_count} 条（其中可选改点表全文替换 {optional_edits_replaced_count} 处）" if opt_edits_matcher is not None else f"{updated_sentences_count} 句"), 0),
        (("回搜最新总库 · 完全匹配 (Match)", f"{ver_stats['exact_match_count']} 处"), 0),
        (("回搜最新总库 · 仅首字母大小写/闭合引号微调", f"{ver_stats['case_or_quote_only_count']} 处（无需修改）"), 0),
        (("回搜最新总库 · 原书改主语/删连词（本句本次无改点）", f"{ver_stats['benign_book_edit_no_change_count']} 处（无需修改）"), 0),
        (("回搜最新总库 · 需重点人工核对（本句有新改点未硬替）", f"{ver_stats['focus_need_human_check_count']} 条（详见《人工复查核对表》第1页）"), 3 if ver_stats["focus_need_human_check_count"] > 0 else 4),
        (("导出文档重读闭环自检总结果", sc_banner), 2),
    ]
    for det in self_check_details:
        s3_rows.append(((f"分册自检：{det['book_name']}", det["message"]), 0))

    sentence_diff_xlsx = _write_multi_sheet_xlsx(
        out_p / f"改前改后句子对照表_{eff_date}.xlsx",
        sheets=[
            ("单语书已替换句子对照", s1_rows, (8.0, 28.0, 10.0, 34.0, 56.0, 56.0, 20.0, 14.0, 14.0, 26.0)),
            (s2_title, s2_rows, s2_widths),
            ("闭环自检与统计汇总", s3_rows, (44.0, 74.0)),
        ],
    )

    # Workbook 2: `涉及改点段落汇总表_{eff_date}.xlsx`
    p_rows: List[Tuple[Sequence[Union[str, RichExcelText]], int]] = [(
        ("序号", "底表/旧库位置", "来源总库文件", "引用分册及次数", "单语稿命中与处理情况", "中文原文(整段)", "最新英文(整段)", "旧版外文(整段)", "最新外文(整段)"),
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
            ("涉及改点段落汇总", p_rows, (8.0, 14.0, 30.0, 28.0, 34.0, 46.0, 46.0, 54.0, 54.0)),
        ],
    )

    # Archive Snapshot 3 & 4: `神话段落检查底表_最新快照_{eff_date}.csv` & `.xlsx`
    updated_baseline_csv_str = ""
    updated_baseline_xlsx_str = ""
    if export_baseline_snapshot:
        snap_rows: List[List[str]] = []
        snap_new_tgt_col = -1
        snap_old_tgt_col = -1
        if has_baseline_table and baseline_raw_rows:
            existing_same = next(
                (
                    g for g in baseline_groups
                    if not g.get("single_col")
                    and str(g.get("label") or "").strip() == snap_mmdd
                    and int(g.get("tgt_col", -1)) != selected_old_tgt_col_in_raw
                ),
                None,
            )
            r0_orig = list(baseline_raw_rows[0])
            if existing_same is not None:
                ez, ee, et = int(existing_same["zh_col"]), int(existing_same["en_col"]), int(existing_same["tgt_col"])
                need_len = max(len(r0_orig), et + 1, selected_old_tgt_col_in_raw + 1)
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
                snap_new_tgt_col = et
                snap_old_tgt_col = selected_old_tgt_col_in_raw
            else:
                snap_rows.append([snap_mmdd, snap_mmdd, snap_mmdd] + r0_orig)
                for idx_e, be in enumerate(baseline_entries):
                    orig_r = list(baseline_raw_rows[idx_e + 1]) if idx_e + 1 < len(baseline_raw_rows) else []
                    snap_rows.append([be.latest_zh, be.latest_en, be.latest_tgt] + orig_r)
                snap_new_tgt_col = 2
                if selected_old_tgt_col_in_raw >= 0:
                    snap_old_tgt_col = 3 + selected_old_tgt_col_in_raw
        elif has_baseline_dir:
            # Old baseline was a Word corpus folder: include both latest snapshot (A-C) and old baseline (D-F) so Match/No formula works!
            cited_rows_set = set(ref_books_by_row.keys())
            snap_source = (
                [be for be in baseline_entries if be.row_idx in cited_rows_set or be.changed]
                if (len(baseline_entries) > 2500 and cited_rows_set)
                else list(baseline_entries)
            )
            old_lbl = selected_baseline_label or "旧版"
            snap_rows.append([snap_mmdd, snap_mmdd, snap_mmdd, old_lbl, old_lbl, old_lbl])
            for be in snap_source:
                snap_rows.append([be.latest_zh, be.latest_en, be.latest_tgt, be.old_zh, be.old_en, be.old_tgt])
            snap_new_tgt_col = 2
            snap_old_tgt_col = 5
        else:
            snap_rows.append([snap_mmdd, snap_mmdd, snap_mmdd])
            for be in baseline_entries:
                snap_rows.append([be.latest_zh, be.latest_en, be.latest_tgt])

        saved_csv = _write_csv_utf8_bom(out_p / f"神话段落检查底表_最新快照_{eff_date}.csv", snap_rows)
        snap_xlsx_rows: List[Tuple[Sequence[Union[str, RichExcelText, ExcelFormula]], int]] = []
        base_snap_cols = max((len(r) for r in snap_rows), default=3)
        add_match_formula = (
            snap_new_tgt_col >= 0
            and snap_old_tgt_col >= 0
            and snap_new_tgt_col != snap_old_tgt_col
            and snap_new_tgt_col < base_snap_cols
            and snap_old_tgt_col < base_snap_cols
        )
        new_col_let = _col_letter_1based(snap_new_tgt_col + 1) if add_match_formula else ""
        old_col_let = _col_letter_1based(snap_old_tgt_col + 1) if add_match_formula else ""

        for r_i, sr in enumerate(snap_rows):
            padded_r: List[Union[str, RichExcelText, ExcelFormula]] = list(sr) + [""] * max(0, base_snap_cols - len(sr))
            if add_match_formula:
                if r_i == 0:
                    padded_r.append("对比结果")
                else:
                    excel_row_num = r_i + 1
                    nv_s = str(padded_r[snap_new_tgt_col] or "")
                    ov_s = str(padded_r[snap_old_tgt_col] or "")
                    padded_r.append(ExcelFormula(
                        formula=f'IF(EXACT({new_col_let}{excel_row_num},{old_col_let}{excel_row_num}),"Match","No")',
                        cached="Match" if nv_s == ov_s else "No",
                    ))
            snap_xlsx_rows.append((padded_r, 1 if r_i == 0 else 0))

        snap_widths = [44.0 if (c_i % 3 in (0, 1, 2) and c_i < 6) else 28.0 for c_i in range(base_snap_cols)]
        if add_match_formula:
            snap_widths.append(14.0)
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
        f"截取外改动跳过 {outside_excerpt_skipped_count} 处 ｜ 精准替换 {updated_quotes_count} 处（{updated_sentences_count} 句） ｜ "
        f"回搜总库完全匹配 {ver_stats['exact_match_count']} 处 ｜ 需重点人工核对 {manual_review_count} 条。"
    )
    _prog(100.0, "✅ 书籍精准替换更新与回搜总库核对全部完成！")

    return {
        "mode": mode_name,
        "selected_baseline_label": selected_baseline_label,
        "template_used": str(eff_template_path) if eff_template_path is not None else "",
        "optional_edits_used": str(eff_opt_edits_path) if eff_opt_edits_path is not None else "",
        "optional_edits_replaced_count": optional_edits_replaced_count,
        "book_count": len(book_files),
        "total_quotes_scanned": total_quotes_scanned,
        "exact_unchanged_count": exact_unchanged_count,
        "changed_corpus_paras_count": changed_corpus_paras_count,
        "outside_excerpt_skipped_count": outside_excerpt_skipped_count,
        "updated_quotes_count": updated_quotes_count,
        "updated_sentences_count": updated_sentences_count,
        "preserved_book_edits_count": preserved_book_edits_count,
        "manual_review_count": manual_review_count,
        "injected_comments_count": total_comments_injected,
        "verification_stats": ver_stats,
        "self_check_passed": self_check_passed,
        "self_check_details": self_check_details,
        "output_dir": str(out_p),
        "updated_books_dir": str(updated_books_dir),
        "highlight_books_dir": str(highlight_books_dir) if export_highlight_copy else "",
        "verification_report_xlsx": str(verification_report_xlsx),
        "sentence_diff_xlsx": str(sentence_diff_xlsx),
        "para_summary_xlsx": str(para_summary_xlsx),
        "updated_baseline_csv": updated_baseline_csv_str,
        "updated_baseline_xlsx": updated_baseline_xlsx_str,
    }
