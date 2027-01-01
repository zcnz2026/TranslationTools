"""
Scenario 8: 诗歌改底稿入库（汇总表/链接/本地 .xlsx -> 改底稿表自动提取 -> 三语总库双通道安全回写）

Strict safety & fidelity guarantees:
  1. Pure Python stdlib ONLY (`zipfile`, `xml.etree.ElementTree`, `re`, `difflib`, `urllib`, `csv`).
  2. ZERO mutation to the 3-language library directory (`library_dir` is strictly read-only).
  3. Outputs clean `改前/`, `改后/` (exact original filenames), `修订稿/` (track changes via OOXML),
     and mandatory conflict reports `改前不一致异常报告.xlsx` + `改前不一致异常报告.docx`.
  4. Two-pass writeback:
     - Pass 1: Foreign Col 3 (`外文改前` -> `外文改后`)
     - Pass 2: English Col 2 (`英文改前` -> `英文改后`), when English edit columns exist
     Preserves Thai double spaces (`is_thai_target`), inline styles, blue quotes, red text,
     and existing shadings via `library_ingester.surgical_update_cell_text`.
  5. 拿得准才改：中文对得上、位置唯一才替换；新增内容、短词对不上、同一段出现多次、几处都对得上时不改，
     全部写进报告。总库已经是「改后」时跳过，不会重复替换。
  6. 报告按「未改，需处理 / 已改，请核对 / 其他出现位置 / 已改过，跳过」分类。
"""

import copy
from dataclasses import dataclass, field
from datetime import datetime
import difflib
from pathlib import Path
import re
import sys
import unicodedata
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile


def _ensure_skill_scripts() -> None:
    candidates: List[Path] = []
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        meipass = Path(getattr(sys, "_MEIPASS"))
        candidates.append(meipass / "skill_scripts")
        candidates.append(meipass)
    here = Path(__file__).resolve().parent
    candidates.append(here / "skill_scripts")
    candidates.append(here.parent / ".agents" / "skills" / "scattered-revision" / "scripts")
    for p in candidates:
        if p.exists() and str(p) not in sys.path:
            sys.path.insert(0, str(p))


_ensure_skill_scripts()

import docx_xml_utils  # noqa: E402
import lang_registry  # noqa: E402
import library_index  # noqa: E402
import step1_extract_and_diff  # noqa: E402
from library_ingester import (  # noqa: E402
    _write_simple_report_docx,
    accept_all_revisions_in_cell_safe,
    ensure_xml_space_preserve_in_element,
    is_thai_target,
    render_diff_track_changes_into_cell,
    save_docx_without_track_revisions_flag,
    surgical_update_cell_text,
)
from pipeline import ensure_library_index  # noqa: E402
from proofread_ingester import _match_library_file_by_title  # noqa: E402
from sheets_reader import (  # noqa: E402
    GoogleOAuthManager,
    _col_letters_to_index,
    _http_read_bounded,
    _norm_header,
    clean_cell_spaces,
    fetch_google_sheet_rows,
    has_thai_chars,
    is_google_sheet_url,
    list_xlsx_sheet_names,
    parse_google_sheet_url,
    read_csv_rows,
    read_xlsx_rows,
)

W = docx_xml_utils.W
NS = docx_xml_utils.NS

_CELL_REF_RE = re.compile(r"^([A-Za-z]+)(\d+)")
_HYPERLINK_FORMULA_RE = re.compile(r'HYPERLINK\(\s*"([^"]+)"', re.IGNORECASE)
_GSHEET_URL_RE = re.compile(r"https?://docs\.google\.com/spreadsheets/[^\s,，;；\"'<>]+", re.IGNORECASE)
_NOTED_ROWS_RE = re.compile(r"(?:改底稿|sheet|第|行|[-:：])\s*(\d+(?:\s*[/、,，~—\-]\s*\d+)*)", re.IGNORECASE)
_FORMULA_ERROR_SET = {"#ref!", "#n/a", "#value!", "#name?", "#div/0!", "#null!", "#num!"}

_EN_HDR_RE = re.compile(r"(英文|英语|english|^en$|en(?=[改原新前后\s\-_]))", re.IGNORECASE)
_CN_HDR_RE = re.compile(r"(中文|汉文|chinese|^cn$|^ch$|original\s*ch\b)", re.IGNORECASE)
_BEFORE_HDR_RE = re.compile(r"(改前|修改前|原译文|原文稿|原句|底稿原|before|\bold\b)", re.IGNORECASE)
_AFTER_HDR_RE = re.compile(
    r"(改后|修改后|改动后|新译文|定稿列|改动列|改动行|after|revised|final\s*version|"
    r"tr'?s?\s*version|your\s*version|reviewer'?s?\s*version|\brevision\b)",
    re.IGNORECASE,
)
_NON_EDIT_HDR_RE = re.compile('^(序号|行号|行数|字数|英文字数|词数|200倍数|倍数|对比|row|no|id|备注|说明|批注|状态|检查|检查人|修改人|登记人|审核人|确认|复查|时间|日期|问题|原因|性质|问题性质|类型|改点数|诗歌题目|神话题目|看稿|谷歌|google|拆词|分词翻译|短语翻译|术语|属灵术语|词条依据|gs|g\\+s|《话》涉及.*)$', re.IGNORECASE)
_NON_EDIT_SUBSTR_RE = re.compile("(谷歌|google\\s*translate|分词翻译|短语翻译|拆词|属灵术语|词条依据|准确度|\\bg\\+s\\b|看稿|三语稿链接|glossary|original\\s*audio|已设函数|更改原因|问题性质|\\bteam'?s?\\s*notes?\\b|\\btr'?s?\\s*notes?\\b|\\breviewer'?s?\\s*comments?\\b|\\byour\\s*reply\\b|\\bnotes?\\b|\\bcomments?\\b|\\breply\\b)", re.IGNORECASE)
_LINE_NO_HDR_RE = re.compile(r"^(行号|序号|row|line\s*no\.?|no\.?)$", re.IGNORECASE)
_METRIC_CELL_HDR_RE = re.compile(r"(字数|词数|倍数|行数|序号|行号|改点数|对比|word\s*count)", re.IGNORECASE)
_CITATION_BOOK_RE = re.compile(r"《话[・·.\s\u3000]*([^》]+)》")
_DOCX_HINT_RE = re.compile(r"([^\s/\\:\"<>|]+?\.docx)", re.IGNORECASE)

_ENGLISH_LANG_NAMES: Tuple[str, ...] = (
    "French", "Portuguese", "Spanish", "German", "Italian", "Greek", "Russian", "Ukrainian",
    "Korean", "Japanese", "Thai", "Vietnamese", "Indonesian", "Malay", "Tagalog", "Filipino",
    "Burmese", "Myanmar", "Khmer", "Cambodian", "Lao", "Laotian", "Arabic", "Turkish",
    "Persian", "Farsi", "Hebrew", "Hindi", "Nepali", "Urdu", "Bengali", "Bangla", "Tamil",
    "Punjabi", "Telugu", "Marathi", "Polish", "Dutch", "Romanian", "Czech", "Slovak",
    "Hungarian", "Bulgarian", "Serbian", "Croatian", "Slovenian", "Lithuanian", "Swedish",
    "Mongolian", "Hmong", "Swahili", "Creole", "Haitian", "Amharic", "Armenian", "Georgian",
)
_ENGLISH_LANG_NAME_RE = re.compile(
    r"\b(?:" + "|".join(re.escape(x) for x in _ENGLISH_LANG_NAMES) + r")\b",
    re.IGNORECASE,
)


def _collect_all_lang_codes() -> Set[str]:
    codes: Set[str] = set()
    for entry in getattr(lang_registry, "DEFAULT_LANGUAGES", []) or []:
        c = str(entry.get("code") or "").strip().upper()
        if c:
            codes.add(c)
    for alias_c, canon_c in (getattr(lang_registry, "_CODE_ALIASES", {}) or {}).items():
        if alias_c:
            codes.add(str(alias_c).strip().upper())
        if canon_c:
            codes.add(str(canon_c).strip().upper())
    try:
        for entry in lang_registry.load_languages() or []:
            c = str(entry.get("code") or "").strip().upper()
            if c:
                codes.add(c)
    except Exception:
        pass
    codes.discard("CN")
    codes.discard("CH")
    codes.discard("ZH")
    codes.discard("EN")
    codes.discard("AUTO")
    return codes


_ALL_LANG_CODES: Set[str] = _collect_all_lang_codes()
_LANG_CODE_QUALIFIER_RE = re.compile(
    r"^(?:lyrics?|translation|text|target|language|version|before|after|final|"
    r"改前|改后|改后版|修改前|修改后|定稿|原译文|新译文|译文|歌词|版)\b",
    re.IGNORECASE,
)


def _build_foreign_hdr_regex() -> re.Pattern:
    kws: List[str] = [
        "外文",
        "目标语",
        "目标语言",
        "原译文",
        "译文",
        "他语",
        "targetlanguage",
        "target",
        "foreign",
    ]
    for entry in getattr(lang_registry, "DEFAULT_LANGUAGES", []) or []:
        nm = str(entry.get("name") or "").strip()
        if nm:
            kws.append(nm)
            if nm.endswith("语") and len(nm) >= 3:
                kws.append(nm[:-1])
        for kw in entry.get("keywords") or []:
            ks = str(kw).strip()
            if ks and len(ks) >= 2 and not ks.isascii():
                kws.append(ks)
    # Also common short Chinese language names (including 保加, 印地, etc.)
    kws.extend([
        "葡语", "法语", "西语", "德语", "意语", "腊语", "乌语", "越语", "菲语", "缅语",
        "阿语", "土语", "波语", "荷语", "罗语", "匈语", "保语", "保加", "蒙语", "印地",
    ])
    uniq = sorted({re.escape(k) for k in kws if k}, key=len, reverse=True)
    return re.compile(r"(?:" + "|".join(uniq) + r")", re.IGNORECASE)


_FOREIGN_HDR_RE = _build_foreign_hdr_regex()


def _matches_foreign_lang_header(raw_cell: str, nh: str) -> bool:
    """
    Safely detect whether a spreadsheet header cell names a target/foreign language column
    (e.g. `BG`, `BG translation`, `PT--改前`, `Portuguese lyrics`, `Spanish translation`,
    `Source Text (translated from the English source text)`, `目标语言`, `外文改前`) without
    false-matching `TR's Version`, `TR's Note`, `Original English text`, or `Chinese Lyrics`.
    """
    if not raw_cell or not nh:
        return False
    first_line = raw_cell.strip().splitlines()[0].strip()
    if not first_line:
        return False

    # Never treat Chinese/English headers as foreign unless explicitly paired with "translated from"
    low_raw = raw_cell.lower()
    if "translated from" in low_raw and "source text" in low_raw:
        return True
    if _CN_HDR_RE.search(nh) or _EN_HDR_RE.search(nh):
        return False

    if _FOREIGN_HDR_RE.search(nh) or _ENGLISH_LANG_NAME_RE.search(raw_cell):
        return True

    # Generic standalone `translation` header (not machine translation / word-split translation)
    if re.search(r"\btranslation\b", first_line, re.IGNORECASE) and not re.search(
        r"(谷歌|google|分词|短语|拆词|english|chinese)", first_line, re.IGNORECASE
    ):
        return True

    # Short language code matching (`BG`, `BG translation`, `PT--改前`, `改前 PT`, etc.)
    up_first = first_line.upper().strip(" \t:：-—_()（）【】[]")
    if up_first in _ALL_LANG_CODES:
        return True

    m_lead = re.match(r"^([A-Za-z]{2,3})(?![A-Za-z'’])[\s\-—_:：/()（）【】\[\]]+(.+)$", first_line)
    if m_lead and m_lead.group(1).upper() in _ALL_LANG_CODES:
        rest = m_lead.group(2).strip(" \t-—_:：/()（）【】[]")
        if _LANG_CODE_QUALIFIER_RE.search(rest) or _BEFORE_HDR_RE.search(rest) or _AFTER_HDR_RE.search(rest):
            return True

    m_trail = re.match(r"^(.+?)[\s\-—_:：/()（）【】\[\]]+([A-Za-z]{2,3})$", first_line)
    if m_trail and m_trail.group(2).upper() in _ALL_LANG_CODES:
        lead = m_trail.group(1).strip()
        if _BEFORE_HDR_RE.search(lead) or _AFTER_HDR_RE.search(lead):
            return True

    return False


# ---------------------------------------------------------------------------
# Data Models
# ---------------------------------------------------------------------------

@dataclass
class HymnColumnMappingConfig:
    """User-customizable column header aliases for Hymn Base Ingestion (`诗歌改底稿入库`), supporting Row 1 or Row 2 headers."""
    cn: str = "中文原文, Chinese Lyrics, Chinese text, Chinese, 中文, 中文歌词, 汉文, 原文, CN"
    en_before: str = "英文改前, English Lyrics, Original English text, The English adapted Lyrics, 英文原句, 英文修改前, English Before, 英文, English"
    en_after: str = "英文改后, 英文定稿, 英文修改后, English After, English Final, Revised English"
    foreign_before: str = "外文改前, 目标语言, 目标语改前, 改前, 原译文, Target language, Foreign, 外文"
    foreign_after: str = "外文改后, TR's Version 改后, Your version 改后, TR's Version, Your version, Reviewer's version, 改后, 定稿列, 改动列, 新译文, Final Version"

    def aliases_for(self, key: str) -> List[str]:
        raw = str(getattr(self, key, "") or "").strip()
        parts = [p.strip() for p in re.split(r"[,，;；/\n]+", raw) if p.strip()]
        out: List[str] = []
        seen: Set[str] = set()
        for item in parts:
            low = _norm_header(item)
            if low and low not in seen:
                seen.add(low)
                out.append(item)
        return out

    def to_dict(self) -> Dict[str, str]:
        return {
            "cn": self.cn,
            "en_before": self.en_before,
            "en_after": self.en_after,
            "foreign_before": self.foreign_before,
            "foreign_after": self.foreign_after,
        }

    @classmethod
    def from_dict(cls, data: Optional[dict]) -> "HymnColumnMappingConfig":
        if not isinstance(data, dict):
            return cls()
        defaults = cls()
        legacy_defaults = {
            "cn": {"中文原文, Chinese, 中文, 汉文, 原文"},
            "en_before": {"英文改前, 英文原句, 英文修改前, English Before, 英文, English"},
            "en_after": {"英文改后, 英文定稿, 英文修改后, English After, English Final"},
            "foreign_before": {"外文改前, 目标语言, 目标语改前, 改前, 原译文, Target language, 外文"},
            "foreign_after": {"外文改后, 定稿列, 改动列, 改后, 新译文, 定稿, Final Version"},
        }

        def _pick(key: str) -> str:
            val = str(data.get(key) or "").strip()
            if not val or val in legacy_defaults.get(key, set()):
                return getattr(defaults, key)
            return val

        return cls(
            cn=_pick("cn"),
            en_before=_pick("en_before"),
            en_after=_pick("en_after"),
            foreign_before=_pick("foreign_before"),
            foreign_after=_pick("foreign_after"),
        )


@dataclass
class HymnSummaryEntry:
    row_number: int
    hymn_title: str
    source: str
    article_hint: str = ""
    note: str = ""
    noted_rows: List[int] = field(default_factory=list)
    change_count_hint: Optional[int] = None
    summary_file: str = ""


@dataclass
class HymnEditRow:
    row_number: int
    cn: str
    en_before: str
    en_after: str
    foreign_before: str
    foreign_after: str
    has_foreign_edit: bool
    has_en_edit: bool
    sheet_name: str = ""
    source: str = ""


@dataclass
class HymnSheetParseResult:
    source: str
    sheet_name: str
    header_row_idx: int
    column_indices: Dict[str, int]
    ignored_hidden_cols: List[int] = field(default_factory=list)
    all_rows_count: int = 0
    edit_rows: List[HymnEditRow] = field(default_factory=list)
    insert_rows: List[HymnEditRow] = field(default_factory=list)  # 改前为空、改后有字（has_* 表示哪一列是新增）
    blank_after_count: int = 0  # 改前有字、改后留空的行数（按「不用改」处理）
    is_thai: bool = False
    detected_article_hints: List[str] = field(default_factory=list)


@dataclass
class ConflictRecord:
    hymn_title: str
    article: str
    row_number: int
    column_side: str
    sheet_name: str
    sheet_before: str
    sheet_after: str
    library_current: str
    best_match_snippet: str
    similarity: float
    reason: str


@dataclass
class _LibRow:
    """三语总库里的一行（只读文本）。"""
    path: Path
    row_idx: int
    cn: str
    cn_key: str
    en: str
    foreign: str


@dataclass
class _EditDecision:
    """一处改点（某一列）的定位结果。status: apply / done / pending"""
    status: str
    row: Optional[_LibRow] = None
    span: Optional[Tuple[int, int]] = None
    review: str = ""
    reason: str = ""


# ---------------------------------------------------------------------------
# Low-level .xlsx XML Helpers (Hyperlinks + Hidden Columns)
# ---------------------------------------------------------------------------

def _resolve_xlsx_sheet_target(
    zf: zipfile.ZipFile,
    names_set: Set[str],
    sheet_name: Optional[str] = None,
    preferred_hints: Sequence[str] = ("改底稿", "汇总", "定稿", "Final", "final"),
) -> Tuple[str, str]:
    """Return `(chosen_sheet_name, zip_member_path)` inside an open `.xlsx` ZipFile."""
    wb_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/workbook.xml")
    wb_root = docx_xml_utils.parse_safe_openxml_bytes(wb_bytes)

    rels_map: Dict[str, str] = {}
    if "xl/_rels/workbook.xml.rels" in names_set:
        rels_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/_rels/workbook.xml.rels")
        rels_root = docx_xml_utils.parse_safe_openxml_bytes(rels_bytes)
        for rel in rels_root:
            if rel.tag.split("}")[-1] == "Relationship":
                rid = rel.attrib.get("Id", "")
                tgt = rel.attrib.get("Target", "")
                if rid and tgt:
                    rels_map[rid] = tgt.lstrip("/")

    sheets_info: List[Tuple[str, str]] = []
    for idx_s, sh in enumerate(wb_root.iter()):
        if sh.tag.split("}")[-1] != "sheet":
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
        raise ValueError("Excel 文件中未找到任何工作表。")

    chosen_name, chosen_target = sheets_info[0]
    if sheet_name:
        want = sheet_name.strip().lower()
        for nm, tgt in sheets_info:
            if nm.strip().lower() == want:
                chosen_name, chosen_target = nm, tgt
                break
    else:
        for hint in preferred_hints:
            hit = next(((nm, tgt) for nm, tgt in sheets_info if hint.lower() in nm.lower()), None)
            if hit is not None:
                chosen_name, chosen_target = hit
                break

    if chosen_target not in names_set:
        raise FileNotFoundError(f"工作表 XML 缺失：{chosen_target}")
    return chosen_name, chosen_target


def read_xlsx_sheet_with_metadata(
    xlsx_path: Path,
    sheet_name: Optional[str] = None,
    preferred_hints: Sequence[str] = ("改底稿", "汇总", "定稿", "Final", "final"),
) -> Dict[str, Any]:
    """
    Safely read an `.xlsx` worksheet using pure Python stdlib, returning:
      - `sheet_name`: str
      - `rows`: List[List[str]]
      - `hidden_cols`: Set[int] (0-based indices where `<col hidden="1">` / `hidden="true"`)
      - `hyperlinks`: Dict[Tuple[int, int], str] ((0-based row, 0-based col) -> URL)
    """
    p = Path(xlsx_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到表格文件：{p}")

    if p.suffix.lower() == ".csv":
        _, csv_rows = read_xlsx_rows(p)
        return {
            "sheet_name": p.stem,
            "rows": csv_rows,
            "hidden_cols": set(),
            "hyperlinks": {},
        }

    # Also read rows via sheets_reader helper to stay consistent with repo conventions
    with zipfile.ZipFile(p, "r") as zf:
        docx_xml_utils._validate_docx_zip(zf)
        names_set = set(zf.namelist())
        chosen_name, chosen_target = _resolve_xlsx_sheet_target(
            zf, names_set, sheet_name=sheet_name, preferred_hints=preferred_hints
        )

        sh_bytes = docx_xml_utils.read_docx_member_bounded(zf, chosen_target)
        sh_root = docx_xml_utils.parse_safe_openxml_bytes(sh_bytes)

        # Parse shared strings
        shared_strings: List[str] = []
        if "xl/sharedStrings.xml" in names_set:
            ss_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/sharedStrings.xml")
            ss_root = docx_xml_utils.parse_safe_openxml_bytes(ss_bytes)
            for si in ss_root:
                if si.tag.split("}")[-1] != "si":
                    continue
                parts = [el.text or "" for el in si.iter() if el.tag.split("}")[-1] == "t"]
                shared_strings.append("".join(parts))

        # Parse worksheet relationships for external hyperlink targets
        sh_path_obj = Path(chosen_target)
        rels_member = (sh_path_obj.parent / "_rels" / f"{sh_path_obj.name}.rels").as_posix()
        sh_rels: Dict[str, str] = {}
        if rels_member in names_set:
            r_bytes = docx_xml_utils.read_docx_member_bounded(zf, rels_member)
            r_root = docx_xml_utils.parse_safe_openxml_bytes(r_bytes)
            for rel in r_root:
                if rel.tag.split("}")[-1] == "Relationship":
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "")
                    if rid and tgt:
                        sh_rels[rid] = tgt

    # Hidden columns from <cols><col min=... max=... hidden="1"/></cols>
    hidden_cols: Set[int] = set()
    for col_el in sh_root.iter():
        if col_el.tag.split("}")[-1] != "col":
            continue
        hid = str(col_el.attrib.get("hidden", "")).strip().lower()
        if hid in ("1", "true", "yes"):
            try:
                c_min = int(col_el.attrib.get("min", "0"))
                c_max = int(col_el.attrib.get("max", str(c_min)))
                for c_1 in range(max(1, c_min), max(c_min, c_max) + 1):
                    hidden_cols.add(c_1 - 1)
            except ValueError:
                continue

    # Hyperlinks from <hyperlinks><hyperlink ref="D6" r:id="rId4" location="gid=..."/></hyperlinks>
    hyperlinks: Dict[Tuple[int, int], str] = {}
    for hl_el in sh_root.iter():
        if hl_el.tag.split("}")[-1] != "hyperlink":
            continue
        ref = (hl_el.attrib.get("ref") or "").split(":")[0].strip()
        m_ref = _CELL_REF_RE.match(ref)
        if not m_ref:
            continue
        c_idx = _col_letters_to_index(m_ref.group(1))
        r_idx = max(0, int(m_ref.group(2)) - 1)
        rid = ""
        for k, v in hl_el.attrib.items():
            if k.endswith("}id") or k == "r:id":
                rid = v
                break
        target_url = sh_rels.get(rid, "").strip()
        loc = (hl_el.attrib.get("location") or "").strip()
        if target_url and loc and "gid=" not in target_url and loc.startswith("gid="):
            sep = "&" if "?" in target_url else "?"
            target_url = f"{target_url}{sep}{loc}#{loc}"
        elif target_url and loc and f"#{loc}" not in target_url and loc.startswith("gid="):
            target_url = f"{target_url}#{loc}"
        if target_url:
            hyperlinks[(r_idx, c_idx)] = target_url

    # Extract rows (including formula HYPERLINK fallback) keeping exact 0-based row indices from `r`
    row_map: Dict[int, List[str]] = {}
    max_row_idx = -1
    for row_el in sh_root.iter():
        if row_el.tag.split("}")[-1] != "row":
            continue
        try:
            row_idx = max(0, int(row_el.attrib.get("r", "")) - 1)
        except ValueError:
            row_idx = max_row_idx + 1
        if row_idx > max_row_idx:
            max_row_idx = row_idx

        row_dict: Dict[int, str] = {}
        max_col = -1
        auto_col = 0
        for c_el in row_el:
            if c_el.tag.split("}")[-1] != "c":
                continue
            ref = c_el.attrib.get("r", "")
            m_col = _CELL_REF_RE.match(ref)
            col_idx = _col_letters_to_index(m_col.group(1)) if m_col else auto_col
            auto_col = col_idx + 1
            ctype = c_el.attrib.get("t", "")

            val_str = ""
            if ctype == "inlineStr":
                val_str = "".join(el.text or "" for el in c_el.iter() if el.tag.split("}")[-1] == "t")
            else:
                v_el = next((ch for ch in c_el if ch.tag.split("}")[-1] == "v"), None)
                f_el = next((ch for ch in c_el if ch.tag.split("}")[-1] == "f"), None)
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

                if f_el is not None and f_el.text:
                    m_hl = _HYPERLINK_FORMULA_RE.search(f_el.text)
                    if m_hl and (row_idx, col_idx) not in hyperlinks:
                        hyperlinks[(row_idx, col_idx)] = m_hl.group(1).strip()

            row_dict[col_idx] = val_str
            if col_idx > max_col:
                max_col = col_idx

        row_map[row_idx] = [row_dict.get(i, "") for i in range(max_col + 1)] if max_col >= 0 else []

    rows_out: List[List[str]] = [row_map.get(ri, []) for ri in range(max_row_idx + 1)] if max_row_idx >= 0 else []
    return {
        "sheet_name": chosen_name,
        "rows": rows_out,
        "hidden_cols": hidden_cols,
        "hyperlinks": hyperlinks,
    }


def parse_noted_rows_from_note(note: str) -> List[int]:
    """Parse spreadsheet row numbers from `L` column notes like `改底稿sheet-8/9/26行` or `改底稿sheet-6/18`."""
    s = (note or "").strip()
    if not s:
        return []
    nums: List[int] = []
    seen: Set[int] = set()
    for m in _NOTED_ROWS_RE.finditer(s):
        seg = m.group(1)
        for tok in re.findall(r"\d+", seg):
            val = int(tok)
            if val > 0 and val not in seen:
                seen.add(val)
                nums.append(val)
    return nums


# ---------------------------------------------------------------------------
# 1. Summary Workbook / CSV / Multiline Links / Local Folder Parser
# ---------------------------------------------------------------------------

def _is_summary_workbook_sheet(rows: Sequence[Sequence[str]], hidden_cols: Set[int], hyperlinks: Dict[Tuple[int, int], str]) -> bool:
    if hyperlinks:
        for url in hyperlinks.values():
            if is_google_sheet_url(url):
                return True
    for r_i, row in enumerate(rows[:20]):
        for c_i, cell in enumerate(row):
            if c_i in hidden_cols:
                continue
            txt = (cell or "").strip()
            if is_google_sheet_url(txt) or _GSHEET_URL_RE.search(txt):
                return True
            nh = _norm_header(txt)
            if nh in ("诗歌题目", "诗歌名称") and r_i < 10:
                return True
    return False


def _detect_summary_columns(rows: Sequence[Sequence[str]], hidden_cols: Set[int]) -> Tuple[int, Dict[str, int]]:
    """Locate header row and map `title`, `link`, `article`, `note`, `count` while preferring visible columns."""
    best_row = -1
    best_map: Dict[str, int] = {}
    best_score = -1

    for r_i in range(min(len(rows), 15)):
        row = rows[r_i]
        cur: Dict[str, int] = {}
        for c_i, cell in enumerate(row):
            if c_i in hidden_cols:
                continue
            nh = _norm_header(cell)
            if not nh:
                continue
            if "title" not in cur and (nh in ("诗歌题目", "诗歌名称", "诗歌", "hymntitle") or "诗歌题目" in nh):
                cur["title"] = c_i
            elif "link" not in cur and (nh in ("链接", "表格链接", "改底稿链接", "url", "link") or "链接" in nh):
                cur["link"] = c_i
            elif "article" not in cur and (
                any(sub in nh for sub in ['涉及的诗歌', '涉及神话', '话涉及', '涉及原文'])
                or nh in ['神话篇目', '篇目', '原文篇目']
            ):
                cur["article"] = c_i
            elif "note" not in cur and (nh in ("备注", "说明", "改底稿行", "note") or "备注" in nh):
                cur["note"] = c_i
            elif "count" not in cur and nh in ("改点数", "修改数"):
                cur["count"] = c_i
        score = len(cur)
        if score > best_score and ("title" in cur or "link" in cur):
            best_score = score
            best_row = r_i
            best_map = cur

    if best_row < 0:
        # Default fallback matching standard summary layout: B=1, D=3, K=10, L=11
        best_row = 0
        best_map = {"title": 1, "link": 3, "article": 10, "note": 11}
    else:
        best_map.setdefault("title", 1)
        best_map.setdefault("link", 3)
        if "article" not in best_map:
            best_map["article"] = 10
        if "note" not in best_map:
            best_map["note"] = 11
    return best_row, best_map


def parse_summary_xlsx_or_csv(file_path: Union[str, Path]) -> List[HymnSummaryEntry]:
    """
    Parse a summary `.xlsx` (like `诗歌改底稿测试.xlsx`) or `.csv` file.
    Reads BOTH cell text AND `<hyperlinks>` + `.rels` targets, ignoring `<col hidden="1">`.
    If the `.xlsx` is actually a direct hymn edit table (`外文改前`/`外文改后`), returns a single
    direct-file `HymnSummaryEntry`.
    """
    p = Path(file_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到表格文件：{p}")

    if p.suffix.lower() == ".csv":
        _, rows = read_xlsx_rows(p)
        meta = {"sheet_name": p.stem, "rows": rows, "hidden_cols": set(), "hyperlinks": {}}
    else:
        # Probe sheets in workbook; prefer sheet containing summary columns or links
        sheet_names = list_xlsx_sheet_names(p)
        chosen_meta: Optional[Dict[str, Any]] = None
        for sn in sheet_names:
            m = read_xlsx_sheet_with_metadata(p, sheet_name=sn)
            if _is_summary_workbook_sheet(m["rows"], m["hidden_cols"], m["hyperlinks"]):
                chosen_meta = m
                break
        if chosen_meta is None:
            chosen_meta = read_xlsx_sheet_with_metadata(p)
        meta = chosen_meta

    rows: List[List[str]] = meta["rows"]
    hidden_cols: Set[int] = meta["hidden_cols"]
    hyperlinks: Dict[Tuple[int, int], str] = meta["hyperlinks"]

    # Check if this workbook is actually a direct edit sheet rather than a summary index
    if not _is_summary_workbook_sheet(rows, hidden_cols, hyperlinks):
        try:
            detect_hymn_sheet_columns(rows, hidden_cols=hidden_cols)
            return [
                HymnSummaryEntry(
                    row_number=1,
                    hymn_title=p.stem,
                    source=str(p),
                    article_hint="",
                    note="本地改底稿表直接入库",
                    summary_file=p.name,
                )
            ]
        except ValueError:
            pass

    hdr_idx, col_map = _detect_summary_columns(rows, hidden_cols)
    entries: List[HymnSummaryEntry] = []

    def _cell_at(r_idx: int, c_idx: Optional[int]) -> str:
        if c_idx is None or r_idx >= len(rows):
            return ""
        row = rows[r_idx]
        if c_idx >= len(row):
            return ""
        val = str(row[c_idx] or "").strip()
        if val.lower() in _FORMULA_ERROR_SET:
            return ""
        return val

    for r_i in range(hdr_idx + 1, len(rows)):
        row = rows[r_i]
        title = _cell_at(r_i, col_map.get("title"))
        link_col = col_map.get("link")
        link_text = _cell_at(r_i, link_col)
        hl_url = hyperlinks.get((r_i, link_col), "") if link_col is not None else ""

        # Resolve best URL from cell text / hyperlink / any URL in row
        resolved_src = ""
        if is_google_sheet_url(link_text):
            resolved_src = link_text
        elif hl_url and is_google_sheet_url(hl_url):
            resolved_src = hl_url
        elif link_text and (link_text.lower().endswith((".xlsx", ".csv")) or Path(link_text).suffix.lower() in (".xlsx", ".csv")):
            resolved_src = link_text
        elif hl_url:
            resolved_src = hl_url
        else:
            # Scan all visible cells and hyperlinks on this row for a Google Sheets URL
            for c_i, cell_val in enumerate(row):
                if c_i in hidden_cols:
                    continue
                m_u = _GSHEET_URL_RE.search(str(cell_val or ""))
                if m_u:
                    resolved_src = m_u.group(0)
                    break
            if not resolved_src:
                for (hr, hc), h_val in hyperlinks.items():
                    if hr == r_i and hc not in hidden_cols and is_google_sheet_url(h_val):
                        resolved_src = h_val
                        break

        if not resolved_src and not title:
            continue
        if not resolved_src:
            # Skip template rows with empty title & empty link
            continue

        article_hint = _cell_at(r_i, col_map.get("article"))
        note = _cell_at(r_i, col_map.get("note"))
        cnt_raw = _cell_at(r_i, col_map.get("count"))
        cnt_hint: Optional[int] = None
        if cnt_raw:
            try:
                cnt_hint = int(float(cnt_raw))
            except ValueError:
                cnt_hint = None

        entries.append(
            HymnSummaryEntry(
                row_number=r_i + 1,
                hymn_title=title or f"诗歌第{r_i + 1}行",
                source=resolved_src,
                article_hint=article_hint,
                note=note,
                noted_rows=parse_noted_rows_from_note(note),
                change_count_hint=cnt_hint,
                summary_file=p.name,
            )
        )

    return entries


def parse_summary_docx(file_path: Union[str, Path]) -> List[HymnSummaryEntry]:
    """
    Parse a Word `.docx` link list (such as `链接.docx` containing hymn titles and Google Sheets links
    in paragraphs or Word `<w:hyperlink>` relationships). Returns `[]` if no Google Sheets links exist.
    """
    p = Path(file_path).resolve()
    if not p.is_file():
        return []
    lines_extracted: List[str] = []
    try:
        with zipfile.ZipFile(p, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            names_set = set(zf.namelist())
            if "word/document.xml" not in names_set:
                return []
            rels_map: Dict[str, str] = {}
            if "word/_rels/document.xml.rels" in names_set:
                r_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/_rels/document.xml.rels")
                r_root = docx_xml_utils.parse_safe_openxml_bytes(r_bytes)
                for rel in r_root:
                    if rel.tag.split("}")[-1] == "Relationship":
                        rid = rel.attrib.get("Id", "")
                        tgt = rel.attrib.get("Target", "")
                        if rid and tgt:
                            rels_map[rid] = tgt
            doc_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
            doc_root = docx_xml_utils.parse_safe_openxml_bytes(doc_bytes)
            for para in doc_root.iter(f"{W}p"):
                p_txt = "".join(t.text or "" for t in para.iter(f"{W}t")).strip()
                hl_urls: List[str] = []
                for hl in para.iter():
                    if hl.tag.split("}")[-1] == "hyperlink":
                        for k, v in hl.attrib.items():
                            if k.endswith("}id") or k == "r:id":
                                u = rels_map.get(v, "").strip()
                                if is_google_sheet_url(u) and u not in hl_urls:
                                    hl_urls.append(u)
                if p_txt:
                    if hl_urls and not _GSHEET_URL_RE.search(p_txt):
                        for u in hl_urls:
                            lines_extracted.append(f"{p_txt}\t{u}")
                    else:
                        lines_extracted.append(p_txt)
                elif hl_urls:
                    lines_extracted.extend(hl_urls)
    except Exception:
        return []

    joined = "\n".join(lines_extracted)
    if not _GSHEET_URL_RE.search(joined):
        return []
    out = parse_hymn_summary_inputs(lines_extracted)
    for ent in out:
        if not ent.summary_file:
            ent.summary_file = p.name
    return out


def parse_hymn_summary_inputs(raw_text_or_path: Union[str, Path, Sequence[Union[str, Path]]]) -> List[HymnSummaryEntry]:
    """
    Unified parser accepting:
      - a single summary `.xlsx` / `.csv` / `.txt` / `.docx` (link list) path
      - a local folder path of `.xlsx` / `.csv` / `.docx` link files
      - multiline pasted text (Google Sheets URLs, alternating `Title` + `URL` lines,
        tab-separated `Title\\tURL\\tArticle\\tNote`, `Title | URL`, or local paths)
      - a sequence of paths / lines
    """
    items: List[str] = []
    if isinstance(raw_text_or_path, Path):
        items = [str(raw_text_or_path)]
    elif isinstance(raw_text_or_path, str):
        items = [ln.strip() for ln in raw_text_or_path.splitlines() if ln.strip()]
    else:
        for it in raw_text_or_path:
            s = str(it).strip()
            if s:
                items.append(s)

    entries: List[HymnSummaryEntry] = []
    seen_keys: Set[Tuple[str, str]] = set()
    pending_title: str = ""

    def _add_entry(ent: HymnSummaryEntry) -> None:
        key = (ent.hymn_title.strip(), ent.source.strip())
        if key not in seen_keys:
            seen_keys.add(key)
            entries.append(ent)

    for line_idx, line in enumerate(items, start=1):
        clean_line = line.strip().strip('"').strip("'")
        # Check if line is an existing local path (file or directory)
        cand_p = Path(clean_line) if clean_line and not is_google_sheet_url(clean_line) and "\t" not in line else None
        if cand_p is not None and cand_p.exists():
            pending_title = ""
            rp = cand_p.resolve()
            if rp.is_dir():
                for sub in sorted(rp.glob("*.xlsx")):
                    if sub.name.startswith("~$") or sub.name.startswith("改前不一致异常报告"):
                        continue
                    for ent in parse_summary_xlsx_or_csv(sub):
                        _add_entry(ent)
                for sub_c in sorted(rp.glob("*.csv")):
                    for ent in parse_summary_xlsx_or_csv(sub_c):
                        _add_entry(ent)
                for sub_d in sorted(rp.glob("*.docx")):
                    if sub_d.name.startswith("~$") or sub_d.name.startswith(("改前不一致异常报告", "修订对比_")):
                        continue
                    for ent in parse_summary_docx(sub_d):
                        _add_entry(ent)
                continue
            if rp.is_file():
                suf = rp.suffix.lower()
                if suf in (".xlsx", ".csv"):
                    for ent in parse_summary_xlsx_or_csv(rp):
                        _add_entry(ent)
                    continue
                if suf == ".docx":
                    for ent in parse_summary_docx(rp):
                        _add_entry(ent)
                    continue
                if suf == ".txt":
                    txt = rp.read_text(encoding="utf-8-sig", errors="replace")
                    for ent in parse_hymn_summary_inputs(txt):
                        _add_entry(ent)
                    continue

        # Multiline text line parsing (TSV / Pipe / URL / Standalone Title)
        if "\t" in line:
            parts = [p.strip() for p in line.split("\t")]
            src = ""
            non_src: List[str] = []
            for pt in parts:
                if not src and (is_google_sheet_url(pt) or pt.lower().endswith((".xlsx", ".csv"))):
                    src = pt
                elif pt:
                    non_src.append(pt)
            if src:
                title = non_src[0] if non_src else (pending_title or (Path(src).stem if not is_google_sheet_url(src) else f"诗歌_{line_idx}"))
                art = non_src[1] if len(non_src) >= 2 else ""
                note = non_src[2] if len(non_src) >= 3 else ""
                pending_title = ""
                _add_entry(
                    HymnSummaryEntry(
                        row_number=line_idx,
                        hymn_title=title,
                        source=src,
                        article_hint=art,
                        note=note,
                        noted_rows=parse_noted_rows_from_note(note),
                    )
                )
            elif non_src:
                pending_title = non_src[0]
            continue

        if "|" in line and not line.startswith(("http://", "https://")):
            left, right = line.split("|", 1)
            src = right.strip()
            if src:
                pending_title = ""
                _add_entry(
                    HymnSummaryEntry(
                        row_number=line_idx,
                        hymn_title=left.strip() or f"诗歌_{line_idx}",
                        source=src,
                    )
                )
            continue

        m_url = _GSHEET_URL_RE.search(line)
        if m_url:
            url = m_url.group(0)
            prefix_title = line[: m_url.start()].strip(" \t:：-—|")
            eff_title = prefix_title or pending_title or f"诗歌_{line_idx}"
            pending_title = ""
            _add_entry(
                HymnSummaryEntry(
                    row_number=line_idx,
                    hymn_title=eff_title,
                    source=url,
                )
            )
            continue

        if clean_line.lower().endswith((".xlsx", ".csv")):
            eff_title = pending_title or Path(clean_line).stem
            pending_title = ""
            _add_entry(
                HymnSummaryEntry(
                    row_number=line_idx,
                    hymn_title=eff_title,
                    source=clean_line,
                )
            )
            continue

        if clean_line and not clean_line.startswith(("http://", "https://")):
            pending_title = clean_line

    return entries


# ---------------------------------------------------------------------------
# 2. Google Sheets & Local .xlsx Batch Fetcher (Auto-discover `改底稿` tab)
# ---------------------------------------------------------------------------

def _discover_public_gsheet_tabs(spreadsheet_id: str, timeout: float = 12.0) -> List[Tuple[str, str]]:
    """Best-effort discovery of `(tab_name, gid)` pairs on a publicly readable Google Sheet."""
    found: List[Tuple[str, str]] = []
    seen_gids: Set[str] = set()
    for suffix in ("htmlview", "edit"):
        probe_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/{suffix}"
        req = urllib.request.Request(probe_url, headers={"User-Agent": "Mozilla/5.0 ScatteredRevisionTool/2.1"})
        try:
            _, _, body = _http_read_bounded(req, timeout=timeout)
            html = body.decode("utf-8", errors="replace")
        except Exception:
            continue
        for m in re.finditer(r'name\s*:\s*"([^"]+)"[^}]{0,260}?gid\s*:\s*"?(\d+)"?', html):
            nm, gid = m.group(1), m.group(2)
            if gid not in seen_gids:
                seen_gids.add(gid)
                found.append((nm, gid))
        for m in re.finditer(r'"([^"\n]{1,80})"\s*,\s*(?:null|\d+|\[[^\]]*\])\s*,\s*"?(\d+)"?', html):
            nm, gid = m.group(1), m.group(2)
            if gid not in seen_gids and ("改底稿" in nm or "定稿" in nm or len(nm) <= 40):
                seen_gids.add(gid)
                found.append((nm, gid))
        if any("改底稿" in nm for nm, _ in found):
            break
    return found


def _discover_public_gsheet_revision_gid(spreadsheet_id: str, timeout: float = 12.0) -> Optional[Tuple[str, str]]:
    """Best-effort discovery of a worksheet tab containing `改底稿` on a publicly readable Google Sheet."""
    tabs = _discover_public_gsheet_tabs(spreadsheet_id, timeout=timeout)
    candidates = [(nm, gid) for nm, gid in tabs if "改底稿" in nm]
    if candidates:
        candidates.sort(key=lambda it: (0 if it[0].strip() == "改底稿" else 1, len(it[0])))
        return candidates[0]
    return None


def _rows_have_explicit_revision_header(rows: Sequence[Sequence[str]]) -> bool:
    """Check whether top rows already contain an explicit `改后` / revision edit header (and not a GS/notes tab)."""
    for row in rows[:8]:
        has_after = False
        has_gs_breakdown = False
        for cell in row:
            txt = (cell or "").strip()
            if not txt:
                continue
            if re.search(r"(改后|改底稿|PT--|foreign_after)", txt, re.IGNORECASE):
                has_after = True
            if re.search(r"(拆词|分词翻译|准确度\+语法)", txt):
                has_gs_breakdown = True
        if has_after and not has_gs_breakdown:
            return True
    return False


def _discover_oauth_gsheet_revision_tab(
    spreadsheet_id: str,
    orig_gid: str,
    oauth: GoogleOAuthManager,
    has_explicit_gid: bool = True,
    timeout: float = 25.0,
) -> Optional[Tuple[str, str, Set[int]]]:
    """Use Sheets API v4 metadata to discover a sheet containing `改底稿` (and hidden cols if readable)."""
    import json

    token = oauth.get_valid_access_token()
    if not token:
        return None
    meta_url = (
        f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}"
        "?fields=sheets(properties(sheetId,title,hidden))"
    )
    req = urllib.request.Request(meta_url, headers={"Authorization": f"Bearer {token}"})
    _, _, meta_bytes = _http_read_bounded(req, timeout=timeout)
    meta = json.loads(meta_bytes.decode("utf-8"))

    sheets = meta.get("sheets") or []
    rev_cands: List[Tuple[int, str, str]] = []
    orig_title = ""
    for sh in sheets:
        props = sh.get("properties") or {}
        sid = str(props.get("sheetId", ""))
        title = str(props.get("title") or "")
        is_hidden = bool(props.get("hidden", False))
        if sid == str(orig_gid):
            orig_title = title
        if "改底稿" in title:
            score = (0 if not is_hidden else 1, 0 if title.strip() == "改底稿" else 1, len(title))
            rev_cands.append((score[0] * 100 + score[1] * 10 + score[2], sid, title))

    chosen_gid = str(orig_gid)
    chosen_title = orig_title
    # Respect the URL's explicit gid when it ALREADY points to a `改底稿` tab (even if hidden later);
    # only auto-switch when the URL had no gid or pointed to another tab (e.g. `定稿` / `保加` / `汇演断行`).
    if not (has_explicit_gid and orig_title and "改底稿" in orig_title):
        if rev_cands:
            rev_cands.sort(key=lambda x: x[0])
            _, chosen_gid, chosen_title = rev_cands[0]

    hidden_cols: Set[int] = set()
    if chosen_title:
        try:
            q_rng = urllib.parse.quote(f"'{chosen_title}'", safe="")
            col_url = (
                f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}"
                f"?ranges={q_rng}&fields=sheets(data(columnMetadata(hiddenByUser,hiddenByFilter)))"
            )
            req_c = urllib.request.Request(col_url, headers={"Authorization": f"Bearer {token}"})
            _, _, c_bytes = _http_read_bounded(req_c, timeout=timeout)
            c_meta = json.loads(c_bytes.decode("utf-8"))
            for sh_d in c_meta.get("sheets") or []:
                for grid_d in sh_d.get("data") or []:
                    for c_i, cm in enumerate(grid_d.get("columnMetadata") or []):
                        if cm.get("hiddenByUser") or cm.get("hiddenByFilter"):
                            hidden_cols.add(c_i)
        except Exception:
            pass

    return chosen_gid, chosen_title, hidden_cols


def fetch_hymn_revision_sheet(
    source: str,
    oauth: Optional[GoogleOAuthManager] = None,
    sheet_name: Optional[str] = None,
) -> Tuple[str, List[List[str]], Set[int]]:
    """
    Fetch a hymn revision worksheet from a Google Sheets URL or local `.xlsx`/`.csv`:
      - Respects the URL's `gid` if it already points to a `改底稿` tab
      - Automatically discovers any worksheet tab containing `改底稿` when URL points elsewhere
      - Falls back to the URL's `gid` (or first/matching local sheet)
      - Returns `(sheet_title, rows, hidden_col_indices)`.
    """
    src = (source or "").strip()
    if is_google_sheet_url(src):
        spreadsheet_id, orig_gid = parse_google_sheet_url(src)
        has_explicit_gid = "gid=" in src.lower()
        target_url = src
        discovered_title = ""
        hidden_cols: Set[int] = set()

        if oauth is not None and oauth.is_authorized:
            try:
                disc = _discover_oauth_gsheet_revision_tab(
                    spreadsheet_id, orig_gid, oauth, has_explicit_gid=has_explicit_gid
                )
                if disc is not None:
                    chosen_gid, chosen_title, hidden_cols = disc
                    discovered_title = chosen_title
                    target_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit?gid={chosen_gid}"
            except Exception:
                pass
        else:
            try:
                pub_tabs = _discover_public_gsheet_tabs(spreadsheet_id)
                gid_to_name = {gid: nm for nm, gid in pub_tabs}
                rev_tabs = [(nm, gid) for nm, gid in pub_tabs if "改底稿" in nm]
                rev_tabs.sort(key=lambda it: (0 if it[0].strip() == "改底稿" else 1, len(it[0])))

                if has_explicit_gid and orig_gid in gid_to_name and "改底稿" in gid_to_name[orig_gid]:
                    discovered_title = gid_to_name[orig_gid]
                elif has_explicit_gid and orig_gid not in gid_to_name:
                    # `orig_gid` may be a hidden `改底稿` tab omitted from htmlview; probe it first!
                    sh_orig, rows_orig = fetch_google_sheet_rows(src, oauth=None)
                    if _rows_have_explicit_revision_header(rows_orig):
                        return sh_orig, rows_orig, set()
                    if rev_tabs:
                        discovered_title, chosen_gid = rev_tabs[0]
                        target_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit?gid={chosen_gid}"
                    else:
                        return sh_orig, rows_orig, set()
                elif rev_tabs:
                    discovered_title, chosen_gid = rev_tabs[0]
                    target_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit?gid={chosen_gid}"
            except Exception:
                pass

        try:
            sh_name, rows = fetch_google_sheet_rows(target_url, oauth=oauth)
            if discovered_title and sh_name.startswith("gid="):
                sh_name = f"{discovered_title} ({sh_name})"
            return sh_name, rows, hidden_cols
        except Exception:
            if target_url != src:
                sh_name, rows = fetch_google_sheet_rows(src, oauth=oauth)
                return sh_name, rows, set()
            raise

    # Local .xlsx / .csv
    p = Path(src).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到本地表格文件：{p}")
    if p.suffix.lower() == ".csv":
        sh_name, rows = read_xlsx_rows(p)
        return sh_name, rows, set()

    target_sheet = sheet_name
    if not target_sheet:
        all_sheets = list_xlsx_sheet_names(p)
        rev_sheets = [sn for sn in all_sheets if "改底稿" in sn]
        if rev_sheets:
            rev_sheets.sort(key=lambda s: (0 if s.strip() == "改底稿" else 1, len(s)))
            target_sheet = rev_sheets[0]

    meta = read_xlsx_sheet_with_metadata(
        p,
        sheet_name=target_sheet,
        preferred_hints=("改底稿", "定稿", "Final", "final"),
    )
    return str(meta["sheet_name"]), list(meta["rows"]), set(meta["hidden_cols"])


# ---------------------------------------------------------------------------
# 3. Dynamic Column Detection (Ignoring Hidden & Non-Edit Columns)
# ---------------------------------------------------------------------------

_SUPER_HDR_BANNER_SKIP_RE = re.compile(
    r"(字数|词数|\bwords?\b|三语稿链接|glossary|audio|已设函数|\.docx|《话|\d{4}[\-/年]\d{1,2}|行$)",
    re.IGNORECASE,
)


def _propagated_super_headers(row: Sequence[str]) -> List[str]:
    """Carry forward horizontal merged super-header labels (e.g. `英文` over `改前 | 改后`), ignoring Row 1 metadata banners."""
    out: List[str] = []
    last = ""
    for cell in row:
        txt = (cell or "").strip()
        if txt:
            if _SUPER_HDR_BANNER_SKIP_RE.search(txt):
                last = ""
            else:
                nh = _norm_header(txt)
                if _EN_HDR_RE.search(nh) or _matches_foreign_lang_header(txt, nh) or _CN_HDR_RE.search(nh):
                    last = txt
                else:
                    last = ""
        out.append(last)
    return out


def _looks_like_pure_ascii_english(samples: Sequence[str]) -> bool:
    non_empty = [s.strip() for s in samples if s and s.strip()]
    if not non_empty:
        return False
    non_ascii_chars = sum(1 for s in non_empty for ch in s if ord(ch) > 127 and ch not in "“”‘’—–…")
    total_chars = sum(len(s) for s in non_empty)
    return total_chars > 0 and (non_ascii_chars / total_chars) < 0.02


def _is_pure_numeric_column(rows: Sequence[Sequence[str]], start_row: int, col_idx: int) -> bool:
    """Return True if data cells in `col_idx` are predominantly pure numbers (`1, 2, 3...`), e.g. an `ID` / `行号` column."""
    vals: List[str] = []
    for ri in range(start_row, min(len(rows), start_row + 30)):
        if col_idx < len(rows[ri]):
            v = (rows[ri][col_idx] or "").strip()
            if v:
                vals.append(v)
    if len(vals) < 2:
        return False
    num_cnt = sum(1 for v in vals if re.fullmatch(r"\d+(?:\.0+)?", v))
    return (num_cnt / len(vals)) >= 0.8


def detect_hymn_sheet_columns(
    rows: Sequence[Sequence[str]],
    hidden_cols: Optional[Set[int]] = None,
    col_config: Optional[HymnColumnMappingConfig] = None,
) -> Tuple[int, Dict[str, int]]:
    """
    Dynamically detect column mapping (`cn`, `en_before`, `en_after`, `foreign_before`, `foreign_after`, `en_ref`)
    across top 15 rows (explicitly supporting header on Row 1 or Row 2, or merged Row 1 super-header + Row 2 sub-header)
    while strictly ignoring hidden columns (`<col hidden="1">`), word-count/metric/note/machine-translation columns,
    preferring active line-by-line columns after `行号` over unsplit reference prose dumps in Columns A..C,
    and honoring user custom column aliases (`col_config`).
    """
    hidden = set(hidden_cols or set())
    cfg = col_config or HymnColumnMappingConfig()
    custom_exact: Dict[str, Set[str]] = {
        k: {_norm_header(a) for a in cfg.aliases_for(k) if _norm_header(a)}
        for k in ("cn", "en_before", "en_after", "foreign_before", "foreign_after")
    }
    generic_en_tokens = {"英文", "english", "英语", "en"}
    generic_for_tokens = {"外文", "目标语", "目标语言", "targetlanguage", "译文", "foreign", "改前", "before"}
    generic_after_tokens = {"改后", "定稿", "定稿列", "改动列", "新译文", "after", "finalversion"}

    def _matches_custom_alias(key: str, raw_txt: str, nh: str) -> bool:
        if nh in custom_exact[key]:
            return True
        for alias in cfg.aliases_for(key):
            na = _norm_header(alias)
            if not na or na in generic_en_tokens or na in generic_for_tokens or na in generic_after_tokens:
                continue
            if alias.isascii() and len(na) <= 3:
                # Short ASCII custom code like `BG`: require word boundary and not `'s`
                if re.search(rf"(?<![A-Za-z]){re.escape(alias.strip())}(?![A-Za-z'’])", raw_txt, re.IGNORECASE):
                    return True
            elif len(na) >= 3 and na in nh:
                return True
        return False

    best_row = -1
    best_map: Dict[str, int] = {}
    best_score = -1
    single_col_hint_headers: List[str] = []

    scan_limit = min(len(rows), 15)
    for r_i in range(scan_limit):
        row = rows[r_i]
        super_hdrs = _propagated_super_headers(rows[r_i - 1]) if r_i > 0 else []

        line_no_col = -1
        for c_i, raw_cell in enumerate(row):
            if c_i in hidden:
                continue
            cell_txt = (raw_cell or "").strip()
            if cell_txt and _LINE_NO_HDR_RE.match(_norm_header(cell_txt)):
                line_no_col = c_i

        cn_cands: List[int] = []
        en_bef_cands: List[int] = []
        en_aft_cands: List[int] = []
        en_plain_cands: List[int] = []
        for_bef_cands: List[int] = []
        for_aft_cands: List[int] = []
        for_plain_cands: List[int] = []
        gen_before: List[int] = []
        gen_after: List[int] = []

        for c_i, raw_cell in enumerate(row):
            if c_i in hidden:
                continue
            cell_txt = (raw_cell or "").strip()
            nh = _norm_header(cell_txt)
            if not nh:
                continue

            has_explicit_bef = bool(_BEFORE_HDR_RE.search(nh))
            has_explicit_aft = bool(_AFTER_HDR_RE.search(cell_txt)) or (
                nh in custom_exact["foreign_after"] or nh in custom_exact["en_after"]
            )
            if (
                _NON_EDIT_HDR_RE.match(nh)
                or _METRIC_CELL_HDR_RE.search(nh)
                or _NON_EDIT_SUBSTR_RE.search(cell_txt)
            ) and not has_explicit_bef and not has_explicit_aft:
                continue

            if _is_pure_numeric_column(rows, r_i + 1, c_i):
                continue

            sup_txt = super_hdrs[c_i] if c_i < len(super_hdrs) else ""
            sup_nh = _norm_header(sup_txt)

            # Check specific user-configured before/after aliases first
            is_custom_en_aft = _matches_custom_alias("en_after", cell_txt, nh)
            is_custom_for_aft = _matches_custom_alias("foreign_after", cell_txt, nh) and not _EN_HDR_RE.search(nh)
            is_cn = bool(_CN_HDR_RE.search(nh)) or _matches_custom_alias("cn", cell_txt, nh)
            is_en = bool(_EN_HDR_RE.search(nh)) or (
                _matches_custom_alias("en_before", cell_txt, nh) and nh not in generic_en_tokens
            )
            is_for = _matches_foreign_lang_header(cell_txt, nh) or (
                _matches_custom_alias("foreign_before", cell_txt, nh)
                and nh not in generic_for_tokens
                and not is_cn
                and not is_en
            )
            is_bef = has_explicit_bef
            is_aft = has_explicit_aft or is_custom_en_aft or is_custom_for_aft

            if is_custom_en_aft or (is_en and is_aft):
                en_aft_cands.append(c_i)
                continue
            if is_for and is_aft:
                for_aft_cands.append(c_i)
                continue
            if is_cn and not is_bef and not is_aft:
                cn_cands.append(c_i)
                continue
            if is_en and is_bef:
                en_bef_cands.append(c_i)
                continue
            if is_for and is_bef:
                for_bef_cands.append(c_i)
                continue

            if is_bef and not is_en and not is_for:
                if sup_nh and _EN_HDR_RE.search(sup_nh):
                    en_bef_cands.append(c_i)
                elif sup_nh and _matches_foreign_lang_header(sup_txt, sup_nh):
                    for_bef_cands.append(c_i)
                else:
                    gen_before.append(c_i)
                continue

            if is_aft and not is_en and not is_for:
                if sup_nh and _EN_HDR_RE.search(sup_nh):
                    en_aft_cands.append(c_i)
                elif sup_nh and _matches_foreign_lang_header(sup_txt, sup_nh):
                    for_aft_cands.append(c_i)
                else:
                    gen_after.append(c_i)
                continue

            if is_en:
                en_plain_cands.append(c_i)
                continue
            if is_for:
                for_plain_cands.append(c_i)
                continue

        # Helper to score candidate columns against actual data rows & edit rows (defeating unhidden Col A..C prose dumps)
        data_end = min(len(rows), r_i + 80)

        def _non_empty_on_rows(col_idx: int, target_rows: Sequence[int]) -> int:
            return sum(
                1
                for ri in target_rows
                if ri < len(rows) and col_idx < len(rows[ri]) and (rows[ri][col_idx] or "").strip()
            )

        all_data_indices = list(range(r_i + 1, data_end))

        def _pick_best(cands: Sequence[int], ref_after_col: Optional[int], edit_rows_idx: Sequence[int]) -> Optional[int]:
            if not cands:
                return None
            if len(cands) == 1:
                return cands[0]

            def _col_score(ci: int) -> Tuple[int, int, int, int]:
                on_edits = _non_empty_on_rows(ci, edit_rows_idx) if edit_rows_idx else 0
                total_ne = _non_empty_on_rows(ci, all_data_indices)
                multi_row_bonus = 1 if total_ne >= 2 else 0
                after_lineno = 1 if (line_no_col >= 0 and ci > line_no_col) else 0
                if ref_after_col is not None and ci < ref_after_col:
                    prox = 100 - min(99, ref_after_col - ci)
                else:
                    prox = ci
                return (on_edits, after_lineno, multi_row_bonus, prox)

            return max(cands, key=_col_score)

        cur: Dict[str, int] = {}

        # 1. Resolve after columns first
        if en_aft_cands:
            cur["en_after"] = _pick_best(en_aft_cands, None, [])  # type: ignore[assignment]
        if for_aft_cands:
            cur["foreign_after"] = _pick_best(for_aft_cands, None, [])  # type: ignore[assignment]

        # Resolve generic `改前` / `改后` pairs when both EN & Foreign use bare `改前`/`改后`
        if (
            len(gen_before) >= 2
            and len(gen_after) >= 2
            and "en_after" not in cur
            and "foreign_after" not in cur
            and not for_bef_cands
            and not en_bef_cands
        ):
            pairs = list(zip(gen_before, gen_after))
            b0_samples = [rows[ri][pairs[0][0]] for ri in range(r_i + 1, min(len(rows), r_i + 25)) if pairs[0][0] < len(rows[ri])]
            b1_samples = [rows[ri][pairs[1][0]] for ri in range(r_i + 1, min(len(rows), r_i + 25)) if pairs[1][0] < len(rows[ri])]
            p0_ascii = _looks_like_pure_ascii_english(b0_samples)
            p1_ascii = _looks_like_pure_ascii_english(b1_samples)
            if p1_ascii and not p0_ascii:
                cur["foreign_before"], cur["foreign_after"] = pairs[0]
                cur["en_before"], cur["en_after"] = pairs[1]
            else:
                cur["en_before"], cur["en_after"] = pairs[0]
                cur["foreign_before"], cur["foreign_after"] = pairs[1]
        else:
            if "foreign_after" not in cur and gen_after:
                cur["foreign_after"] = _pick_best(gen_after, None, [])  # type: ignore[assignment]
                gen_after = [c for c in gen_after if c != cur["foreign_after"]]
            if "en_after" not in cur and gen_after:
                cur["en_after"] = _pick_best(gen_after, None, [])  # type: ignore[assignment]

        # Compute data rows where an `after` column is populated so we never pick Col A..C 1-cell prose dumps
        edit_row_indices: List[int] = []
        for aft_k in ("foreign_after", "en_after"):
            aft_ci = cur.get(aft_k)
            if aft_ci is not None:
                for ri in all_data_indices:
                    if aft_ci < len(rows[ri]) and (rows[ri][aft_ci] or "").strip():
                        edit_row_indices.append(ri)

        f_aft_ci = cur.get("foreign_after")
        e_aft_ci = cur.get("en_after")
        primary_aft_ci = f_aft_ci if f_aft_ci is not None else e_aft_ci

        # 2. Resolve foreign_before
        if "foreign_before" not in cur:
            fb_pool = list(for_bef_cands) or list(for_plain_cands) or list(gen_before)
            if f_aft_ci is not None:
                fb_pool = [c for c in fb_pool if c != f_aft_ci]
            picked_fb = _pick_best(fb_pool, f_aft_ci, edit_row_indices)
            if picked_fb is not None and f_aft_ci is not None:
                cur["foreign_before"] = picked_fb
                if picked_fb in gen_before:
                    gen_before.remove(picked_fb)

        # 3. Resolve en_before / en_ref
        if "en_before" not in cur:
            eb_pool = [c for c in (list(en_bef_cands) or list(en_plain_cands) or list(gen_before)) if c not in cur.values()]
            if e_aft_ci is not None:
                picked_eb = _pick_best(eb_pool, e_aft_ci, edit_row_indices)
                if picked_eb is not None:
                    cur["en_before"] = picked_eb
            else:
                ref_pool = [c for c in (list(en_bef_cands) + list(en_plain_cands)) if c not in cur.values()]
                picked_er = _pick_best(ref_pool, primary_aft_ci, edit_row_indices)
                if picked_er is not None:
                    cur["en_ref"] = picked_er

        # 4. Resolve cn
        if "cn" not in cur and cn_cands:
            cn_pool = [c for c in cn_cands if c not in cur.values()]
            picked_cn = _pick_best(cn_pool, primary_aft_ci, edit_row_indices)
            if picked_cn is not None:
                cur["cn"] = picked_cn

        has_edit_pair = (
            ("foreign_before" in cur and "foreign_after" in cur)
            or ("en_before" in cur and "en_after" in cur)
        )
        if not has_edit_pair:
            if (cn_cands or en_plain_cands) and (for_plain_cands or for_bef_cands) and not single_col_hint_headers:
                single_col_hint_headers = [
                    (row[ci] or "").strip().splitlines()[0]
                    for ci in range(len(row))
                    if ci not in hidden and (row[ci] or "").strip()
                ]
            continue

        score = len(cur) + (2 if "cn" in cur else 0) + (2 if "foreign_before" in cur and "foreign_after" in cur else 0)
        if score > best_score:
            best_score = score
            best_row = r_i
            best_map = cur

    if best_row < 0:
        if single_col_hint_headers:
            hdr_disp = " | ".join(single_col_hint_headers[:8])
            raise ValueError(
                f"当前工作表仅识别到单列译文表头（{hdr_disp}），缺少「改后 / TR's Version / 定稿修改」对比列。"
                "请确认该表格包含「改底稿」工作表（含改前与改后两列），或点击「⚙️ 自定义列名」配置改后列。"
            )
        raise ValueError(
            "未能在表格前 15 行（含第 1 行 / 第 2 行表头）识别出诗歌改底稿列名（如 中文 / 外文改前 / 外文改后 / 英文改前 / 英文改后）。"
            "可点击界面「⚙️ 自定义列名」配置对应表头。"
        )
    return best_row, best_map


def _extract_sheet_article_hints(raw_rows: Sequence[Sequence[str]]) -> List[str]:
    """
    Scan all cells (including hidden reference prose columns and footer citation rows) for:
      - `.docx` library filenames (e.g. `中英葡_03 第三篇主标题 二_20260607.docx`)
      - `《话・...》` book citations (e.g. `——《话・卷四・第九条（九）》`)
    """
    hints: List[str] = []
    seen: Set[str] = set()

    def _push(val: str) -> None:
        s = (val or "").strip()
        if s and s not in seen:
            seen.add(s)
            hints.append(s)

    for row in raw_rows:
        for cell in row:
            txt = (cell or "").strip()
            if not txt:
                continue
            if ".docx" in txt.lower():
                for m_d in _DOCX_HINT_RE.finditer(txt):
                    _push(Path(m_d.group(1)).stem)
            if "《话" in txt:
                for m_c in _CITATION_BOOK_RE.finditer(txt):
                    inner = m_c.group(1).strip()
                    parts = [p.strip() for p in re.split(r"[・·/]+", inner) if p.strip()]
                    if parts:
                        # Push most specific chapter title first, then parent+chapter
                        _push(parts[-1])
                        if len(parts) >= 2:
                            _push(f"{parts[-2]} {parts[-1]}")
                    _push(inner)
    return hints


def parse_hymn_revision_sheet(
    source: str,
    oauth: Optional[GoogleOAuthManager] = None,
    sheet_name: Optional[str] = None,
    lang_code: str = "",
    col_config: Optional[HymnColumnMappingConfig] = None,
) -> HymnSheetParseResult:
    """Fetch & parse one hymn revision sheet into structured `HymnEditRow` items (ignoring hidden columns)."""
    sh_name, raw_rows, hidden_cols = fetch_hymn_revision_sheet(source, oauth=oauth, sheet_name=sheet_name)
    hdr_idx, col_map = detect_hymn_sheet_columns(raw_rows, hidden_cols=hidden_cols, col_config=col_config)
    detected_hints = _extract_sheet_article_hints(raw_rows)

    is_thai = is_thai_target(lang_code, source, sh_name)
    if not is_thai:
        for r_probe in raw_rows[hdr_idx + 1 : min(len(raw_rows), hdr_idx + 50)]:
            for key in ("foreign_before", "foreign_after"):
                ci = col_map.get(key)
                if ci is not None and ci < len(r_probe) and has_thai_chars(r_probe[ci]):
                    is_thai = True
                    break
            if is_thai:
                break

    def _cell(row: Sequence[str], key: str, preserve_dbl: bool = False) -> str:
        ci = col_map.get(key)
        if ci is None or ci >= len(row):
            return ""
        return clean_cell_spaces(row[ci], preserve_double_spaces=preserve_dbl)

    edit_rows: List[HymnEditRow] = []
    insert_rows: List[HymnEditRow] = []
    blank_after_count = 0
    has_f_cols = col_map.get("foreign_before") is not None and col_map.get("foreign_after") is not None
    has_e_cols = col_map.get("en_after") is not None and (
        col_map.get("en_before") is not None or col_map.get("en_ref") is not None
    )
    for r_i in range(hdr_idx + 1, len(raw_rows)):
        row = raw_rows[r_i]
        cn_v = _cell(row, "cn", preserve_dbl=False)
        en_b = _cell(row, "en_before", preserve_dbl=False) or _cell(row, "en_ref", preserve_dbl=False)
        en_a = _cell(row, "en_after", preserve_dbl=False)
        f_b = _cell(row, "foreign_before", preserve_dbl=is_thai)
        f_a = _cell(row, "foreign_after", preserve_dbl=is_thai)

        has_f_edit = bool(f_b and f_a and f_b != f_a)
        has_e_edit = bool(en_b and en_a and en_b != en_a)
        f_insert = bool(has_f_cols and f_a and not f_b)
        e_insert = bool(has_e_cols and en_a and not en_b)
        if f_insert or e_insert:
            insert_rows.append(
                HymnEditRow(
                    row_number=r_i + 1,
                    cn=cn_v,
                    en_before=en_b,
                    en_after=en_a,
                    foreign_before=f_b,
                    foreign_after=f_a,
                    has_foreign_edit=f_insert,
                    has_en_edit=e_insert,
                    sheet_name=sh_name,
                    source=source,
                )
            )
        if not has_f_edit and not has_e_edit:
            if not f_insert and not e_insert and (
                (has_f_cols and f_b and not f_a) or (has_e_cols and en_b and not en_a)
            ):
                blank_after_count += 1
            continue

        edit_rows.append(
            HymnEditRow(
                row_number=r_i + 1,
                cn=cn_v,
                en_before=en_b,
                en_after=en_a,
                foreign_before=f_b,
                foreign_after=f_a,
                has_foreign_edit=has_f_edit,
                has_en_edit=has_e_edit,
                sheet_name=sh_name,
                source=source,
            )
        )

    return HymnSheetParseResult(
        source=source,
        sheet_name=sh_name,
        header_row_idx=hdr_idx,
        column_indices=col_map,
        ignored_hidden_cols=sorted(hidden_cols),
        all_rows_count=max(0, len(raw_rows) - hdr_idx - 1),
        edit_rows=edit_rows,
        insert_rows=insert_rows,
        blank_after_count=blank_after_count,
        is_thai=is_thai,
        detected_article_hints=detected_hints,
    )


# ---------------------------------------------------------------------------
# 4. Exact-or-Whitespace Span Matching & Conflict Diagnostics
# ---------------------------------------------------------------------------

# 词与词之间不加空格（或助词直接连写）的文字，无法做整词判断，只能靠中文核对
_NO_WORD_BOUNDARY_RE = re.compile(
    r"[\u0E00-\u0EFF\u0F00-\u109F\u1100-\u11FF\u1780-\u17FF\u3040-\u30FF\u3130-\u318F\u3400-\u9FFF\uAA60-\uAA7F\uAC00-\uD7AF]"
)


def _is_word_char(ch: str) -> bool:
    return ch.isalnum() or unicodedata.category(ch).startswith("M")


def _cuts_word(left: str, right: str) -> bool:
    """`left`、`right` 是相邻两个字符：从它们中间切开，会不会把一个单词切断。"""
    if not (_is_word_char(left) and _is_word_char(right)):
        return False
    return not (_NO_WORD_BOUNDARY_RE.match(left) or _NO_WORD_BOUNDARY_RE.match(right))


def find_occurrences(
    haystack: str,
    needle: str,
    is_thai: bool = False,
    whole_word: bool = True,
) -> List[Tuple[int, int]]:
    """
    找出 `needle` 在 `haystack` 里的所有位置。除空格、换行外必须逐字一致；
    泰语的双空格表示断句，所以泰语连空格数量也必须一致。
    """
    n_norm = (needle or "").replace("\r\n", "\n").replace("\r", "\n").replace("\u00A0", " ").strip()
    if not haystack or not n_norm:
        return []
    if is_thai:
        pat = "".join("[ \u00A0]" if ch == " " else re.escape(ch) for ch in n_norm)
    else:
        pat = r"[ \t\r\n\u00A0]+".join(re.escape(tok) for tok in re.split(r"[ \t\n]+", n_norm) if tok)
    rx = re.compile(pat)
    out: List[Tuple[int, int]] = []
    pos = 0
    while True:
        m = rx.search(haystack, pos)
        if m is None:
            return out
        st, en = m.span()
        pos = st + 1
        if whole_word and (
            (st > 0 and _cuts_word(haystack[st - 1], haystack[st]))
            or (en < len(haystack) and _cuts_word(haystack[en - 1], haystack[en]))
        ):
            continue
        out.append((st, en))


def _side_state(text: str, before: str, after: str, is_thai: bool) -> Tuple[List[Tuple[int, int]], bool]:
    """
    返回（真正还没改的「改前」位置, 是否已有「改后」文字）。
    「改后」里包含「改前」时（A 改成 A B），落在「改后」里面的「改前」不算还没改。
    """
    befores = find_occurrences(text, before, is_thai=is_thai)
    afters = find_occurrences(text, after, is_thai=is_thai)
    todo = [(b0, b1) for b0, b1 in befores if not any(a0 <= b0 and b1 <= a1 for a0, a1 in afters)]
    return todo, bool(afters)


def _is_distinctive(text: str) -> bool:
    """文字够长、够完整，单凭它自己就能认出是哪一句。"""
    t = (text or "").strip()
    if _NO_WORD_BOUNDARY_RE.search(t):
        return len(re.sub(r"\s+", "", t)) >= 12
    return len(t) >= 15 and len(t.split()) >= 4


def compute_best_match_snippet(needle: str, haystack: str) -> Tuple[str, float]:
    """Find the most similar sentence/window in `haystack` to `needle` and return `(snippet, similarity)`."""
    n_clean = (needle or "").strip()
    h_clean = (haystack or "").strip()
    if not n_clean or not h_clean:
        return h_clean[:200], 0.0

    if len(h_clean) <= max(240, int(len(n_clean) * 1.4)):
        sim = difflib.SequenceMatcher(None, n_clean, h_clean, autojunk=False).ratio()
        return h_clean, round(sim, 4)

    # Split into sentence-like segments & adjacent pairs
    parts = [s.strip() for s in re.split(r"(?<=[.!?。？！；;\n])\s+|\n+", h_clean) if s.strip()]
    candidates: List[str] = list(parts)
    for i in range(len(parts) - 1):
        candidates.append(f"{parts[i]} {parts[i + 1]}")

    # Also add sliding windows if paragraph has few punctuation stops (e.g. Thai / unpunctuated lyrics)
    if len(parts) <= 2 and len(h_clean) > len(n_clean) + 20:
        win = max(20, len(n_clean))
        step = max(8, win // 4)
        for st in range(0, max(1, len(h_clean) - win // 2), step):
            candidates.append(h_clean[st : st + win])

    best_snip = h_clean[:240]
    best_sim = -1.0
    n_low = n_clean.lower()
    for cand in candidates:
        s_low = difflib.SequenceMatcher(None, n_low, cand.lower(), autojunk=False).ratio()
        if s_low > best_sim:
            best_sim = s_low
            best_snip = cand
    exact_sim = difflib.SequenceMatcher(None, n_clean, best_snip, autojunk=False).ratio()
    return best_snip, round(max(0.0, exact_sim), 4)


# ---------------------------------------------------------------------------
# 5. Library Article & Row Locator
# ---------------------------------------------------------------------------

def _resolve_candidate_library_files(
    article_hint: Union[str, Sequence[str]],
    lib_index: Any,
) -> List[Path]:
    """Resolve `K` column article hint(s) and/or sheet-embedded `《话・...》` citations to matching `.docx` files inside `lib_index`."""
    raw_hints: List[str] = []
    if isinstance(article_hint, str):
        if article_hint.strip():
            raw_hints.append(article_hint.strip())
    else:
        for h in article_hint:
            if h and str(h).strip():
                raw_hints.append(str(h).strip())
    if not raw_hints:
        return []

    out: List[Path] = []
    seen: Set[Path] = set()

    def _add(p: Optional[Path]) -> None:
        if p is not None and p.is_file() and p not in seen:
            seen.add(p)
            out.append(p)

    for hint in raw_hints:
        for rel_p in step1_extract_and_diff.match_title_to_index_rels(hint, lib_index):
            _add(lib_index.resolve_file_path(rel_p).resolve())
        _add(_match_library_file_by_title(hint, lib_index))

        # Abbreviated citation fallback like `第九条（九）` -> `第九条 ...（九）` or `第一部分 第五十二篇` -> `起初_第五十二篇`
        files_map_obj = getattr(lib_index, "files_map", None)
        if not isinstance(files_map_obj, dict):
            files_map_obj = lib_index.get("files", {}) if isinstance(lib_index, dict) else {}
        all_rel_keys = list(files_map_obj.keys())

        m_item = re.search(r"(第[一二三四五六七八九十百\d]+[条篇集讲])\s*(?:.*?[（(]([一二三四五六七八九十\d]+)[)）])?", hint)
        if m_item:
            item_no, part_no = m_item.group(1), (m_item.group(2) or "")
            for rel_p in all_rel_keys:
                stem = Path(rel_p).stem
                if item_no in stem and (not part_no or f"（{part_no}）" in stem or f"({part_no})" in stem):
                    _add(lib_index.resolve_file_path(rel_p).resolve())

    return out


class _LibraryText:
    """按需读取总库各文件的三列文字并缓存；`row_idx` 与回写时 `.//w:tbl/w:tr` 的顺序一致。"""

    def __init__(self, lib_index: Any, skip_dirs: Sequence[Path] = ()):
        self.failed: Dict[Path, str] = {}
        self._cache: Dict[Path, List[_LibRow]] = {}
        files_map = getattr(lib_index, "files_map", None) or {}
        self.files: List[Path] = []
        for rel_p in files_map:
            fp = lib_index.resolve_file_path(rel_p).resolve()
            if fp not in self.files and not any(d in fp.parents for d in skip_dirs):
                self.files.append(fp)
        self._allowed = set(self.files)

    def rows(self, path: Path) -> List[_LibRow]:
        if path not in self._allowed:
            return []
        if path in self._cache:
            return self._cache[path]
        out: List[_LibRow] = []
        try:
            root, _, _ = docx_xml_utils.load_docx_xml(path)
            for r_i, tr in enumerate(root.findall(".//w:tbl/w:tr", NS)):
                tcs = tr.findall("w:tc", NS)
                if len(tcs) < 3:
                    continue
                c1, c2, c3 = (docx_xml_utils.get_cell_plain_text(tc) for tc in tcs[:3])
                if c1.strip() or c2.strip() or c3.strip():
                    out.append(_LibRow(path, r_i, c1, library_index.normalize_cn_loose(c1), c2, c3))
        except Exception as ex:
            self.failed[path] = str(ex).splitlines()[0][:160] if str(ex) else type(ex).__name__
        self._cache[path] = out
        return out

    def load_all(self, progress: Optional[Callable[[int, int], None]] = None) -> None:
        for i, fp in enumerate(self.files):
            self.rows(fp)
            if progress and (i % 20 == 0 or i + 1 == len(self.files)):
                progress(i + 1, len(self.files))

    def all_rows(self) -> List[_LibRow]:
        return [r for fp in self.files for r in self.rows(fp)]


def _cn_strong(cn_key: str, row: _LibRow) -> bool:
    """表格中文和总库中文对得上：一方完整包含另一方（忽略标点、空格和繁简）。"""
    if not cn_key or not row.cn_key:
        return False
    if cn_key == row.cn_key:
        return True
    # 太短的中文（如「爱神」）到处都有，只认整格相同
    return (len(cn_key) >= 4 and cn_key in row.cn_key) or (len(row.cn_key) >= 6 and row.cn_key in cn_key)


def _cn_similarity(cn_key: str, row: _LibRow) -> float:
    if len(cn_key) < 4 or len(row.cn_key) < 4:
        return 0.0
    if len(row.cn_key) <= int(len(cn_key) * 1.4):
        return difflib.SequenceMatcher(None, cn_key, row.cn_key, autojunk=False).ratio()
    return max(
        difflib.SequenceMatcher(None, cn_key, library_index.normalize_cn_loose(part), autojunk=False).ratio()
        for part in [row.cn, *re.split(r"[。！？；，、：!?;,:\n]+", row.cn)]
    )


def _describe_rows(rows: Sequence[_LibRow], limit: int = 5) -> str:
    txt = "；".join(f"{r.path.name} 第 {r.row_idx + 1} 行" for r in rows[:limit])
    return txt + (f"；等共 {len(rows)} 处" if len(rows) > limit else "")


def _decide_edit(
    er: HymnEditRow,
    side: str,
    tiers: Sequence[Set[Path]],
    lib_rows: Sequence[_LibRow],
    is_thai: bool,
) -> _EditDecision:
    """
    决定一处改点（side = "foreign" / "en"）改总库的哪一行。
    顺序：中文对得上的行（表格给出的篇目优先）→ 中文大致相近的行 → 全库只有一处的完整句子。
    分不出来就返回 pending，不猜。
    """
    thai = is_thai and side == "foreign"
    before, after = (er.foreign_before, er.foreign_after) if side == "foreign" else (er.en_before, er.en_after)
    other = er.en_before if side == "foreign" else er.foreign_before
    other_thai = is_thai and side == "en"
    cn_key = library_index.normalize_cn_loose(er.cn)

    def _text(r: _LibRow) -> str:
        return r.foreign if side == "foreign" else r.en

    def _other_ok(r: _LibRow) -> bool:
        return _is_distinctive(other) and bool(
            find_occurrences(r.en if side == "foreign" else r.foreign, other, is_thai=other_thai)
        )

    states = [(r, *_side_state(_text(r), before, after, thai)) for r in lib_rows]
    todo_rows = [(r, spans) for r, spans, _ in states if spans]
    done_rows = [r for r, spans, done in states if done and not spans]

    def _apply(r: _LibRow, spans: List[Tuple[int, int]], review: str = "") -> _EditDecision:
        if len(spans) > 1:
            return _EditDecision(
                "pending", r,
                reason=f"「改前」在这一段里出现 {len(spans)} 次，无法确定改哪一处，未改动",
            )
        return _EditDecision("apply", r, spans[0], review=review)

    def _done(r: _LibRow) -> _EditDecision:
        if _is_distinctive(after) or _text(r).strip() == after.strip():
            return _EditDecision("done", r, reason="总库里已经是「改后」的文字")
        return _EditDecision("pending", r, reason="找不到「改前」；段落里有「改后」的文字，可能已经改过，请核对")

    # 1. 中文对得上
    strong_todo = [(r, sp) for r, sp in todo_rows if _cn_strong(cn_key, r)]
    strong_done = [r for r in done_rows if _cn_strong(cn_key, r)]
    for tier in tiers:
        cands = [(r, sp) for r, sp in strong_todo if r.path in tier]
        if len(cands) > 1:
            cands = [c for c in cands if _other_ok(c[0])] or cands
        if len(cands) > 1 and len(cn_key) >= 6:
            # 中文完全相同的行，优先于只是包含这句中文的行
            cands = [c for c in cands if c[0].cn_key == cn_key] or cands
        if len(cands) == 1:
            return _apply(*cands[0])
        if cands:
            return _EditDecision(
                "pending", cands[0][0],
                reason="中文和「改前」都对得上的段落不止一处，无法确定改哪一处，未改动："
                + _describe_rows([r for r, _ in cands]),
            )
        done = [r for r in strong_done if r.path in tier]
        if done:
            return _done(done[0])

    # 2. 中文大致相近
    if cn_key and todo_rows:
        for tier in tiers:
            scored = [(_cn_similarity(cn_key, r), r, sp) for r, sp in todo_rows if r.path in tier]
            scored = sorted((x for x in scored if x[0] >= 0.65), key=lambda x: -x[0])
            if scored and (len(scored) == 1 or scored[0][0] - scored[1][0] >= 0.1):
                sim, r, sp = scored[0]
                return _apply(r, sp, review=f"中文只是相近（相似度 {sim * 100:.0f}%），请核对是不是这一句")
            if scored:
                return _EditDecision(
                    "pending", scored[0][1],
                    reason="有几段中文都相近，无法确定改哪一处，未改动：" + _describe_rows([x[1] for x in scored]),
                )

    # 3. 中文帮不上忙：只认完整的句子，而且必须只有一处
    why = "中文对不上" if cn_key else "表格没有中文，无法核对"
    if todo_rows:
        pool = todo_rows
        if len(pool) > 1 and not cn_key:
            for tier in tiers:
                in_tier = [(r, sp) for r, sp in todo_rows if r.path in tier]
                if in_tier:
                    pool = in_tier
                    break
        both = [(r, sp) for r, sp in pool if _other_ok(r)]
        if len(both) == 1:
            return _apply(*both[0], review=f"{why}，按英文和外文都一致找到这一处，请核对")
        if len(pool) == 1 and _is_distinctive(before):
            return _apply(*pool[0], review=f"{why}，按「改前」整句找到这一处，请核对")
        rows = [r for r, _ in pool]
        short = "「改前」太短，" if not _is_distinctive(before) else ""
        return _EditDecision("pending", rows[0], reason=f"{short}{why}，未改动。含有「改前」的段落：{_describe_rows(rows)}")
    if done_rows and _is_distinctive(after):
        return _done(done_rows[0])
    return _EditDecision("pending")


def _align_sides(
    er: HymnEditRow,
    decs: Dict[str, _EditDecision],
    is_thai: bool,
) -> None:
    """英文、外文同属一行：一边已确定位置、另一边拿不准时，到同一行里再找一次。"""
    if len(decs) != 2:
        return
    for side, other in (("foreign", "en"), ("en", "foreign")):
        d, ref = decs[side], decs[other]
        if ref.status not in ("apply", "done") or ref.review or ref.row is None:
            continue
        if d.status != "pending" and not d.review:
            continue
        if side == "foreign":
            text, before, after, thai = ref.row.foreign, er.foreign_before, er.foreign_after, is_thai
        else:
            text, before, after, thai = ref.row.en, er.en_before, er.en_after, False
        spans, has_after = _side_state(text, before, after, thai)
        if len(spans) == 1:
            decs[side] = _EditDecision("apply", ref.row, spans[0])
        elif len(spans) > 1:
            decs[side] = _EditDecision(
                "pending", ref.row, reason=f"「改前」在这一段里出现 {len(spans)} 次，无法确定改哪一处，未改动"
            )
        elif has_after and _is_distinctive(after):
            decs[side] = _EditDecision("done", ref.row, reason="总库里已经是「改后」的文字")


def _scan_doc_rows_for_edit(
    lib_text: _LibraryText,
    doc_path: Path,
    er: HymnEditRow,
    is_thai: bool,
) -> Optional[Tuple[int, float, str]]:
    """「改前」找不到时，在一个文件里找最接近的一行，供异常报告对照。返回 (row_idx, score, basis) 或 None。"""
    best: Optional[Tuple[int, float, str]] = None
    cn_key = library_index.normalize_cn_loose(er.cn)
    for r in lib_text.rows(doc_path):
        if er.foreign_before and find_occurrences(r.foreign, er.foreign_before, is_thai=is_thai):
            return r.row_idx, 2.5, "exact_foreign"
        score, basis = 0.0, ""
        if _cn_strong(cn_key, r) and len(r.cn_key) >= 4:
            score, basis = 1.6, "cn_substring"
        elif _is_distinctive(er.en_before) and find_occurrences(r.en, er.en_before):
            score, basis = 1.55, "exact_en"
        else:
            cn_sim = _cn_similarity(cn_key, r)
            if cn_sim >= 0.65:
                score, basis = cn_sim, "cn_fuzzy"
            for needle, hay, lbl in ((er.foreign_before, r.foreign, "foreign_fuzzy"), (er.en_before, r.en, "en_fuzzy")):
                if needle and hay.strip():
                    _, sim = compute_best_match_snippet(needle, hay)
                    if sim >= 0.55 and sim > score:
                        score, basis = sim, lbl
        if score >= 0.55 and (best is None or score > best[1]):
            best = (r.row_idx, score, basis)
    return best


def _locate_closest_row(
    lib_text: _LibraryText,
    er: HymnEditRow,
    candidate_files: Sequence[Path],
    article_hint: str,
    lib_index: Any,
    is_thai: bool,
) -> Tuple[Optional[Path], int, str]:
    """
    Find the closest row `(lib_file_path, row_idx_in_doc_trs, match_stage)` for an `er` whose 改前 is not in the
    library (used by the conflict report only, never for writing):
      1. Try candidate files resolved from `K` column (`article_hint`) first (accepting strong/exact hits).
      2. Fall back to full-library 5-stage index search (`cn` + `en_before`).
      3. Last-resort soft candidate match from `K` hint so conflict report still shows closest text.
    """
    best_k_soft: Optional[Tuple[Path, int, float, str]] = None
    for cand_p in candidate_files:
        hit = _scan_doc_rows_for_edit(lib_text, cand_p, er, is_thai=is_thai)
        if hit is not None:
            r_idx, score, basis = hit
            if score >= 1.5 or basis.startswith("exact"):
                return cand_p, r_idx, f"k_hint:{basis}"
            if best_k_soft is None or score > best_k_soft[2]:
                best_k_soft = (cand_p, r_idx, score, basis)

    # 2. Full-library 5-stage search via Chinese/English index
    if er.cn or er.en_before:
        dummy_tc = ET.Element(f"{W}tc")
        m_row, conf, stage = step1_extract_and_diff.search_library_row_5stage(
            cur_title=article_hint,
            tc1=dummy_tc,
            tc2=dummy_tc,
            inp_cn=er.cn,
            inp_en=er.en_before,
            lib_index=lib_index,
        )
        if m_row is not None:
            lp = lib_index.resolve_file_path(m_row["rel_path"]).resolve()
            if lp.is_file():
                lib_r_idx = int(m_row.get("row_idx", -1))
                hit_verify = _scan_doc_rows_for_edit(lib_text, lp, er, is_thai=is_thai)
                if hit_verify is not None and hit_verify[1] >= 1.5:
                    return lp, hit_verify[0], f"index_{stage}"
                if best_k_soft is not None and best_k_soft[2] >= 0.78:
                    return best_k_soft[0], best_k_soft[1], f"k_hint:{best_k_soft[3]}"
                if lib_r_idx >= 0:
                    return lp, lib_r_idx, f"index_{stage}"
                if hit_verify is not None:
                    return lp, hit_verify[0], f"index_{stage}"

    # 2B. Lyric-clause substring lookup across indexed library rows (when short hymn lines don't match full-paragraph 5-stage thresholds)
    idx_rows = getattr(lib_index, "rows", None) or (lib_index.get("rows", []) if isinstance(lib_index, dict) else [])
    if idx_rows:
        cn_clause = re.sub(r"[\s\u3000，,。！？!?;；：:“”‘’\"'（）()—\-]+", "", er.cn or "")
        en_clause = (er.en_before or "").strip().strip(",.;:!?\"'”’").lower()
        rel_scores: Dict[str, int] = {}
        for ir in idx_rows:
            rel_p = ir.get("rel_path", "")
            if not rel_p:
                continue
            sc = 0
            if len(en_clause) >= 12 and en_clause in (ir.get("en_plain") or "").lower():
                sc += 3
            if len(cn_clause) >= 4:
                cn_hay = re.sub(r"[，,。！？!?;；：:“”‘’\"'（）()—\-]+", "", ir.get("cn_norm") or "")
                if cn_clause in cn_hay:
                    sc += 2
            if sc > rel_scores.get(rel_p, 0):
                rel_scores[rel_p] = sc
        best_sub_hit: Optional[Tuple[Path, int, float, str]] = None
        for rel_p, _ in sorted(rel_scores.items(), key=lambda kv: kv[1], reverse=True)[:12]:
            lp = lib_index.resolve_file_path(rel_p).resolve()
            if not lp.is_file():
                continue
            hit_sub = _scan_doc_rows_for_edit(lib_text, lp, er, is_thai=is_thai)
            if hit_sub is not None:
                if hit_sub[1] >= 2.2 or hit_sub[2].startswith("exact"):
                    return lp, hit_sub[0], f"clause_sub:{hit_sub[2]}"
                if best_sub_hit is None or hit_sub[1] > best_sub_hit[2]:
                    best_sub_hit = (lp, hit_sub[0], hit_sub[1], hit_sub[2])
        if best_sub_hit is not None and best_sub_hit[2] >= 1.5:
            return best_sub_hit[0], best_sub_hit[1], f"clause_sub:{best_sub_hit[3]}"

    if best_k_soft is not None:
        return best_k_soft[0], best_k_soft[1], f"k_hint_soft:{best_k_soft[3]}"

    return None, -1, "unmatched"


# ---------------------------------------------------------------------------
# 6. Pure-Stdlib OOXML `.xlsx` & `.docx` Conflict Report Writers
# ---------------------------------------------------------------------------

def _xml_escape_cell(text: str) -> str:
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


def _build_xlsx_sheet_xml(
    rows_data: Sequence[Tuple[Sequence[str], int]],
    col_widths: Sequence[float],
) -> bytes:
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        "</sheetView></sheetViews>",
        "<cols>",
    ]
    for idx, w in enumerate(col_widths, start=1):
        lines.append(f'<col min="{idx}" max="{idx}" width="{w}" customWidth="1"/>')
    lines.append("</cols><sheetData>")
    for r_i, (cells, st_id) in enumerate(rows_data, start=1):
        lines.append(f'<row r="{r_i}">')
        for c_i, val in enumerate(cells, start=1):
            c_ref = f"{_col_letter(c_i)}{r_i}"
            esc = _xml_escape_cell(str(val or ""))
            lines.append(f'<c r="{c_ref}" s="{st_id}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>')
        lines.append("</row>")
    lines.append("</sheetData></worksheet>")
    return "".join(lines).encode("utf-8")


# 报告分类：(工作表名, 没有内容时的说明)
_REPORT_SHEETS: Tuple[Tuple[str, str, str], ...] = (
    ("pending", "未改，需处理", "没有需要人工处理的改点。"),
    ("review", "已改，请核对", "没有需要核对的改点。"),
    ("others", "其他出现位置", "没有在别处发现同样的「改前」。"),
    ("done", "已改过，跳过", "没有已经改过的改点。"),
)


def write_conflict_report_xlsx(
    xlsx_path: Path,
    conflicts: Sequence[ConflictRecord],
    summary_rows: Sequence[Tuple[str, str]],
    review: Sequence[ConflictRecord] = (),
    others: Sequence[ConflictRecord] = (),
    done: Sequence[ConflictRecord] = (),
) -> Path:
    """Write pure-stdlib OOXML `改前不一致异常报告.xlsx`: one sheet per category plus summary stats."""
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    headers = (
        "序号",
        "诗歌题目",
        "总库篇目 / 位置",
        "表格/工作表",
        "表格行号",
        "修改列",
        "表格改前",
        "表格改后",
        "总库当前文本",
        "最接近的片段",
        "相似度",
        "说明",
    )
    widths = (7.0, 26.0, 28.0, 20.0, 10.0, 14.0, 40.0, 40.0, 44.0, 38.0, 10.0, 36.0)
    groups = {"pending": conflicts, "review": review, "others": others, "done": done}
    sheets: List[Tuple[str, bytes]] = []
    for key, sheet_title, empty_note in _REPORT_SHEETS:
        rows: List[Tuple[Sequence[str], int]] = [(headers, 1)]
        for idx, cf in enumerate(groups[key], start=1):
            rows.append(
                (
                    (
                        str(idx),
                        cf.hymn_title,
                        cf.article,
                        cf.sheet_name,
                        str(cf.row_number) if cf.row_number > 0 else "-",
                        cf.column_side,
                        cf.sheet_before,
                        cf.sheet_after,
                        cf.library_current,
                        cf.best_match_snippet,
                        f"{cf.similarity * 100:.1f}%" if cf.best_match_snippet else "-",
                        cf.reason,
                    ),
                    0,
                )
            )
        if len(rows) == 1:
            rows.append((("-",) * 11 + (empty_note,), 2))
        sheets.append((sheet_title, _build_xlsx_sheet_xml(rows, col_widths=widths)))

    s_rows: List[Tuple[Sequence[str], int]] = [(("统计项", "结果 / 说明"), 1)]
    s_rows.extend(((k, v), 0) for k, v in summary_rows)
    sheets.append(("入库汇总统计", _build_xlsx_sheet_xml(s_rows, col_widths=(32.0, 72.0))))

    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        + "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        +         '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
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
        + "".join(
            f'<sheet name="{_xml_escape_cell(nm)}" sheetId="{i}" r:id="rId{i}"/>'
            for i, (nm, _) in enumerate(sheets, start=1)
        )
        + "</sheets></workbook>"
    ).encode("utf-8")
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        + f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    ).encode("utf-8")
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts>'
        '<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill></fills>'
        '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right>'
        '<top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        "</cellXfs></styleSheet>"
    ).encode("utf-8")

    target_p = xlsx_path
    for attempt in range(1, 15):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", ct_xml)
                zf.writestr("_rels/.rels", root_rels)
                zf.writestr("xl/workbook.xml", wb_xml)
                zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
                zf.writestr("xl/styles.xml", styles_xml)
                for i, (_, sheet_bytes) in enumerate(sheets, start=1):
                    zf.writestr(f"xl/worksheets/sheet{i}.xml", sheet_bytes)
            return target_p
        except PermissionError:
            target_p = xlsx_path.with_name(f"{xlsx_path.stem}_新{attempt if attempt > 1 else ''}{xlsx_path.suffix}")
    raise PermissionError(f"无法写入异常报告（文件可能正被 Excel 占用）：{xlsx_path}")


def write_conflict_report_docx(
    docx_path: Path,
    conflicts: Sequence[ConflictRecord],
    summary_lines: Sequence[str],
    applied_logs: Sequence[Sequence[str]],
    review: Sequence[ConflictRecord] = (),
    others: Sequence[ConflictRecord] = (),
    done: Sequence[ConflictRecord] = (),
) -> Path:
    """Write `改前不一致异常报告.docx` using `library_ingester._write_simple_report_docx`."""
    headers = ["诗歌题目 / 总库位置", "表格位置 / 修改列", "表格改前", "表格改后", "总库当前文本", "说明"]
    widths = [2200, 1700, 2700, 2700, 2770, 2500]

    def _rows(items: Sequence[ConflictRecord]) -> List[List[str]]:
        out: List[List[str]] = []
        for idx, cf in enumerate(items, start=1):
            note = cf.reason
            if cf.best_match_snippet:
                note += f"\n最接近的片段（相似度 {cf.similarity * 100:.1f}%）：{cf.best_match_snippet}"
            out.append([
                f"{idx}. {cf.hymn_title}\n{cf.article}",
                f"{cf.sheet_name}\n第 {cf.row_number} 行\n({cf.column_side})" if cf.row_number > 0 else f"{cf.sheet_name}\n({cf.column_side})",
                cf.sheet_before,
                cf.sheet_after,
                cf.library_current,
                note,
            ])
        return out

    numerals = iter("二三四五六")
    extra_sections = []
    for title, items in (("已改，请核对", review), ("其他出现位置", others), ("已改过，跳过", done)):
        if items:
            extra_sections.append((f"{next(numerals)}、{title}（共 {len(items)} 条）", headers, _rows(items), widths))
    if applied_logs:
        extra_sections.append((
            f"{next(numerals)}、成功入库改点明细（共 {len(applied_logs)} 条）",
            ["诗歌题目", "总库篇目", "表行 / 列", "入库说明"],
            list(applied_logs),
            [3000, 3800, 2200, 5570],
        ))

    return _write_simple_report_docx(
        out_path=docx_path,
        title="诗歌改底稿入库 — 改前不一致异常报告",
        summary_lines=[*summary_lines, f"一、未改，需处理（共 {len(conflicts)} 条）"],
        headers=headers,
        rows_data=_rows(conflicts) or [["-", "-", "-", "-", "-", "没有需要人工处理的改点。"]],
        col_widths=widths,
        extra_sections=extra_sections,
    )


# ---------------------------------------------------------------------------
# 7. Main Orchestrator: `run_hymn_base_ingestion_pipeline`
# ---------------------------------------------------------------------------

def run_hymn_base_ingestion_pipeline(
    summary_input: Union[str, Path, Sequence[Union[str, Path]]],
    library_dir: Union[str, Path],
    output_dir: Union[str, Path],
    oauth: Optional[GoogleOAuthManager] = None,
    col_config: Optional[HymnColumnMappingConfig] = None,
    lang_code: str = "",
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Execute Scenario 8 (`诗歌改底稿入库`) without ever modifying `library_dir`:
      1. Parse summary workbook / CSV / multiline links / local folder of `.xlsx`.
      2. Batch-fetch linked Google Sheets (discovering `改底稿` tab, fallback to URL `gid`) or local `.xlsx`.
      3. Detect columns dynamically ignoring hidden columns (`<col hidden="1">`), supporting both 4-col and 6-col (EN+Foreign).
      4. Locate target articles via `K` hint or full-library text search.
      5. Two-pass surgical writeback (Pass 1: Col 3 Foreign, Pass 2: Col 2 English) into `改后/`, copying
         untouched originals to `改前/` and generating track-changes OOXML `.docx` in `修订稿/`.
      6. Intercept every `改前不一致` conflict (never silently overwrite or drop) and export
         `改前不一致异常报告.xlsx` and `改前不一致异常报告.docx`.
    """
    lib_p = Path(library_dir).resolve()
    out_d = Path(output_dir).resolve()
    if not lib_p.is_dir():
        raise FileNotFoundError(f"找不到三语总库目录：{lib_p}")
    out_d.mkdir(parents=True, exist_ok=True)

    entries = parse_hymn_summary_inputs(summary_input)
    if not entries:
        raise ValueError("未能从输入中解析出任何诗歌改底稿条目或表格链接。")

    eff_date = docx_xml_utils.sanitize_filename_part(
        (date_str or "").strip() or datetime.now().strftime("%Y%m%d"),
        fallback=datetime.now().strftime("%Y%m%d"),
        max_len=16,
    )

    if progress_fn:
        progress_fn(5.0, "正在加载三语总库索引（只读模式）...")
    if log_fn:
        log_fn(f"📚 共解析出 {len(entries)} 首诗歌条目，正在加载三语总库索引：{lib_p}")

    ensure_library_index(str(lib_p), log_fn=log_fn)
    lib_index = library_index.get_library_index(lib_p)
    # 输出目录若放在总库里，上次的输出不能当成总库内容
    lib_text = _LibraryText(lib_index, skip_dirs=[out_d / d for d in ("改前", "改后", "修订稿")])

    def _load_prog(n_done: int, n_all: int) -> None:
        if progress_fn:
            progress_fn(5.0 + 20.0 * n_done / max(1, n_all), f"正在读取三语总库全文 [{n_done}/{n_all}]...")

    lib_text.load_all(_load_prog)
    lib_rows = lib_text.all_rows()
    for bad_p, bad_msg in lib_text.failed.items():
        if log_fn:
            log_fn(f"  ⚠️ 总库文件读不了，这次没有检查：{bad_p.name}（{bad_msg}）")
    is_thai_lib = is_thai_target(lang_code, str(lib_p))

    before_dir = out_d / "改前"
    after_dir = out_d / "改后"
    rev_dir = out_d / "修订稿"
    before_dir.mkdir(parents=True, exist_ok=True)
    after_dir.mkdir(parents=True, exist_ok=True)
    rev_dir.mkdir(parents=True, exist_ok=True)

    conflicts: List[ConflictRecord] = []  # 未改，需处理
    review: List[ConflictRecord] = []  # 已改，请核对
    others: List[ConflictRecord] = []  # 同样的「改前」还出现在哪里（没有改）
    done: List[ConflictRecord] = []  # 总库已经是「改后」
    applied_logs: List[List[str]] = []
    # {总库文件: {(行, "foreign"/"en"): [改点, ...]}}
    doc_tasks: Dict[Path, Dict[Tuple[int, str], List[Dict[str, Any]]]] = {}
    located: List[Dict[str, Any]] = []
    fetched_sheets_count = 0
    total_edit_rows = 0
    insert_count = 0
    blank_after_total = 0

    def _record(
        ent: HymnSummaryEntry,
        er: HymnEditRow,
        side: str,
        row: Optional[_LibRow],
        reason: str,
        show_closest: bool = False,
    ) -> ConflictRecord:
        before, after = (er.foreign_before, er.foreign_after) if side == "foreign" else (er.en_before, er.en_after)
        cur = "" if row is None else (row.foreign if side == "foreign" else row.en)
        snip, sim = compute_best_match_snippet(before, cur) if (show_closest and cur and before) else ("", 0.0)
        return ConflictRecord(
            hymn_title=ent.hymn_title,
            article=f"{row.path.name} 第 {row.row_idx + 1} 行" if row else (ent.article_hint or "未匹配"),
            row_number=er.row_number,
            column_side="外文(第3列)" if side == "foreign" else "英文(第2列)",
            sheet_name=er.sheet_name,
            sheet_before=before,
            sheet_after=after,
            library_current=cur,
            best_match_snippet=snip,
            similarity=sim,
            reason=reason,
        )

    for idx_e, ent in enumerate(entries):
        pct = 25.0 + (idx_e / max(1, len(entries))) * 30.0
        if progress_fn:
            progress_fn(pct, f"正在读取诗歌改底稿 [{idx_e + 1}/{len(entries)}]：{ent.hymn_title}")
        if log_fn:
            hint_disp = f" | 《话》：{ent.article_hint}" if ent.article_hint else ""
            note_disp = f" | 备注：{ent.note}" if ent.note else ""
            log_fn(f"\n🎵 [{idx_e + 1}/{len(entries)}] 《{ent.hymn_title}》{hint_disp}{note_disp}")

        try:
            parsed_sheet = parse_hymn_revision_sheet(ent.source, oauth=oauth, lang_code=lang_code, col_config=col_config)
            fetched_sheets_count += 1
            if log_fn:
                hid_msg = f"（已自动忽略隐藏列：{parsed_sheet.ignored_hidden_cols}）" if parsed_sheet.ignored_hidden_cols else ""
                log_fn(
                    f"  📄 已读取工作表「{parsed_sheet.sheet_name}」（表头第 {parsed_sheet.header_row_idx + 1} 行）："
                    f"识别列={parsed_sheet.column_indices} {hid_msg}，有效改点 {len(parsed_sheet.edit_rows)} 行"
                )
        except Exception as ex:
            msg = f"读取改底稿表格失败：{ex}"
            conflicts.append(
                ConflictRecord(
                    hymn_title=ent.hymn_title,
                    article=ent.article_hint or "未指定",
                    row_number=0,
                    column_side="表格读取失败",
                    sheet_name=ent.source[:80],
                    sheet_before="",
                    sheet_after="",
                    library_current="",
                    best_match_snippet="",
                    similarity=0.0,
                    reason=msg,
                )
            )
            if log_fn:
                log_fn(f"  ❌ {msg}")
            continue

        if ent.noted_rows:
            found_row_nums = {er.row_number for er in parsed_sheet.edit_rows}
            missing_noted = [rn for rn in ent.noted_rows if rn not in found_row_nums]
            if missing_noted and log_fn:
                log_fn(f"  ℹ️ 备注行号核对：L列备注行 {ent.noted_rows} 中第 {missing_noted} 行未检测到改前≠改后变动")

        all_hints: List[str] = []
        if ent.article_hint:
            all_hints.append(ent.article_hint)
        for dh in parsed_sheet.detected_article_hints:
            if dh not in all_hints:
                all_hints.append(dh)
        cand_files = _resolve_candidate_library_files(all_hints, lib_index)
        eff_article_hint = ent.article_hint or (parsed_sheet.detected_article_hints[0] if parsed_sheet.detected_article_hints else "")
        eff_thai = is_thai_lib or parsed_sheet.is_thai

        cand_set = set(cand_files)
        tier_hint = set(_resolve_candidate_library_files(ent.article_hint, lib_index)) if ent.article_hint else set()
        tiers = [t for t in (tier_hint, cand_set, set(lib_text.files)) if t]

        blank_after_total += parsed_sheet.blank_after_count
        if parsed_sheet.blank_after_count and log_fn:
            log_fn(f"  ℹ️ 有 {parsed_sheet.blank_after_count} 行「改后」留空，按「不用改」处理")

        for er in parsed_sheet.insert_rows:
            cn_key = library_index.normalize_cn_loose(er.cn)
            near = next((r for t in tiers for r in lib_rows if r.path in t and _cn_strong(cn_key, r)), None)
            for side, active in (("foreign", er.has_foreign_edit), ("en", er.has_en_edit)):
                if not active:
                    continue
                insert_count += 1
                after = er.foreign_after if side == "foreign" else er.en_after
                cur = "" if near is None else (near.foreign if side == "foreign" else near.en)
                if find_occurrences(cur, after, is_thai=eff_thai and side == "foreign") and _is_distinctive(after):
                    done.append(_record(ent, er, side, near, "「改前」为空；总库里已经有「改后」的文字"))
                    continue
                conflicts.append(_record(
                    ent, er, side, near,
                    "新增内容（「改前」为空），表格没写明插在哪里，未改动"
                    + ("；总库里这句中文在左边所列位置" if near else ""),
                ))

        for er in parsed_sheet.edit_rows:
            total_edit_rows += 1
            decs: Dict[str, _EditDecision] = {}
            for side, active in (("foreign", er.has_foreign_edit), ("en", er.has_en_edit)):
                if active:
                    decs[side] = _decide_edit(er, side, tiers, lib_rows, eff_thai)
            _align_sides(er, decs, eff_thai)

            closest: Optional[_LibRow] = None
            if any(d.status == "pending" and d.row is None for d in decs.values()):
                known = next((d.row for d in decs.values() if d.status in ("apply", "done")), None)
                if known is not None:
                    closest = known
                else:
                    c_file, c_idx, _ = _locate_closest_row(
                        lib_text, er=er, candidate_files=cand_files, article_hint=eff_article_hint,
                        lib_index=lib_index, is_thai=eff_thai,
                    )
                    if c_file is not None:
                        closest = next((r for r in lib_text.rows(c_file) if r.row_idx == c_idx), None)

            for side, d in decs.items():
                side_cn = "外文" if side == "foreign" else "英文"
                if d.status == "apply" and d.row is not None:
                    task = {"entry": ent, "edit_row": er, "row": d.row, "span": d.span, "review": d.review,
                            "is_thai": eff_thai and side == "foreign", "side": side}
                    doc_tasks.setdefault(d.row.path, {}).setdefault((d.row.row_idx, side), []).append(task)
                    located.append(task)
                    continue
                if d.status == "done":
                    done.append(_record(ent, er, side, d.row, d.reason))
                    located.append({"entry": ent, "edit_row": er, "row": d.row, "side": side,
                                    "is_thai": eff_thai and side == "foreign"})
                    continue
                row = d.row or closest
                reason = d.reason
                if not reason and row is None:
                    reason = "总库里没有找到这一句的中文、英文或外文"
                elif not reason:
                    before = er.foreign_before if side == "foreign" else er.en_before
                    cur = row.foreign if side == "foreign" else row.en
                    if find_occurrences(cur, before, is_thai=eff_thai and side == "foreign", whole_word=False):
                        reason = "「改前」只出现在别的单词中间，未改动"
                    else:
                        reason = f"表格「{side_cn}改前」和总库当前文本不一致，未改动"
                conflicts.append(_record(ent, er, side, row, reason, show_closest=True))
                if log_fn:
                    log_fn(f"  🛑 第 {er.row_number} 行 {side_cn} 未改：{reason[:160]}")

    # 同样的「改前」还出现在哪里：只列出来，不改
    target_cells = {(t["row"].path, t["row"].row_idx, t["side"]) for t in located}
    seen_others: Set[Tuple[str, str, str, Path, int]] = set()
    for t in located:
        er, side, row = t["edit_row"], t["side"], t["row"]
        before, after = (er.foreign_before, er.foreign_after) if side == "foreign" else (er.en_before, er.en_after)
        cn_key = library_index.normalize_cn_loose(er.cn)
        long_enough = _is_distinctive(before)
        for r in lib_rows:
            key = (side, before, after, r.path, r.row_idx)
            if key in seen_others or (r.path, r.row_idx, side) in target_cells:
                continue
            if not long_enough and not _cn_strong(cn_key, r):
                continue
            if _side_state(r.foreign if side == "foreign" else r.en, before, after, t["is_thai"])[0]:
                seen_others.add(key)
                others.append(_record(
                    t["entry"], er, side, r,
                    f"这里也有同样的「改前」，没有改。本次对应的是：{row.path.name} 第 {row.row_idx + 1} 行",
                ))

    updated_files: List[str] = []
    before_files: List[str] = []
    revision_files: List[str] = []
    applied_cnt = {"foreign": 0, "en": 0}
    global_rev_ctr = [3000]

    sorted_lib_files = sorted(doc_tasks.keys(), key=lambda p: p.name.lower())
    used_names: Set[str] = set()
    for f_idx, lib_file in enumerate(sorted_lib_files):
        pct = 55.0 + (f_idx / max(1, len(sorted_lib_files))) * 35.0
        if progress_fn:
            progress_fn(pct, f"正在写出改后稿 [{f_idx + 1}/{len(sorted_lib_files)}]：{lib_file.name}")

        # 总库不同子文件夹里有同名文件时，加上文件夹名，避免互相覆盖
        out_name = lib_file.name
        if out_name.lower() in used_names:
            out_name = f"{lib_file.parent.name}_{out_name}"
        used_names.add(out_name.lower())
        before_copy = docx_xml_utils.safe_join_output_file(before_dir, out_name)
        after_nm = out_name if out_name.startswith("改后_") else f"改后_{out_name}"
        after_copy = docx_xml_utils.safe_join_output_file(after_dir, after_nm)
        docx_xml_utils.slim_docx_file(lib_file, before_copy)
        before_files.append(str(before_copy))

        root_after, _, ns_after = docx_xml_utils.load_docx_xml(before_copy)
        cmts_after = docx_xml_utils.load_docx_comments_xml(before_copy)
        trs_after = root_after.findall(".//w:tbl/w:tr", NS)

        root_rev = copy.deepcopy(root_after)
        trs_rev = root_rev.findall(".//w:tbl/w:tr", NS)

        orig_texts_by_row: Dict[int, Tuple[str, str]] = {}
        touched_rows: List[int] = []
        file_changed = False

        # 先外文（第 3 列），再英文（第 2 列）
        for (r_idx, side), tasks in sorted(doc_tasks[lib_file].items(), key=lambda kv: (kv[0][1] != "foreign", kv[0][0])):
            col = 2 if side == "foreign" else 1
            tcs_a = trs_after[r_idx].findall("w:tc", NS) if 0 <= r_idx < len(trs_after) else []
            if len(tcs_a) < 3:
                conflicts.extend(
                    _record(t["entry"], t["edit_row"], side, t["row"], "写出时找不到这一行，未改动") for t in tasks
                )
                continue
            if r_idx not in orig_texts_by_row:
                c2_tmp = copy.deepcopy(tcs_a[1])
                c3_tmp = copy.deepcopy(tcs_a[2])
                accept_all_revisions_in_cell_safe(c2_tmp)
                accept_all_revisions_in_cell_safe(c3_tmp)
                orig_texts_by_row[r_idx] = (
                    docx_xml_utils.get_cell_plain_text(c2_tmp),
                    docx_xml_utils.get_cell_plain_text(c3_tmp),
                )
            accept_all_revisions_in_cell_safe(tcs_a[col])
            cur = docx_xml_utils.get_cell_plain_text(tcs_a[col])

            # 所有位置都按原文计算，再从后往前一起替换，前一处改动不会影响后一处
            chosen: List[Tuple[int, int, str, Dict[str, Any]]] = []
            for t in tasks:
                er = t["edit_row"]
                before, after = (er.foreign_before, er.foreign_after) if side == "foreign" else (er.en_before, er.en_after)
                span = t["span"]
                if cur != (t["row"].foreign if side == "foreign" else t["row"].en):
                    spans, _ = _side_state(cur, before, after, t["is_thai"])
                    span = spans[0] if len(spans) == 1 else None
                if span is None:
                    conflicts.append(_record(t["entry"], er, side, t["row"], "写出时「改前」对不上，未改动", show_closest=True))
                    continue
                clash = next((c for c in chosen if span[0] < c[1] and c[0] < span[1]), None)
                if clash is not None and clash[:3] == (span[0], span[1], after):
                    done.append(_record(t["entry"], er, side, t["row"], "和表格里另一条改点完全相同，已经改过一次"))
                elif clash is not None:
                    conflicts.append(_record(
                        t["entry"], er, side, t["row"],
                        f"和表格第 {clash[3]['edit_row'].row_number} 行的改点改的是同一处文字，只执行了那一条，这条未改动",
                    ))
                else:
                    chosen.append((span[0], span[1], after, t))

            new_text = cur
            for st, en, after, _ in sorted(chosen, key=lambda c: c[0], reverse=True):
                new_text = new_text[:st] + after + new_text[en:]
            if not chosen or not surgical_update_cell_text(tcs_a[col], new_text):
                continue
            file_changed = True
            if r_idx not in touched_rows:
                touched_rows.append(r_idx)
            for _, _, _, t in chosen:
                er, ent = t["edit_row"], t["entry"]
                before, after = (er.foreign_before, er.foreign_after) if side == "foreign" else (er.en_before, er.en_after)
                applied_cnt[side] += 1
                if t["review"]:
                    review.append(_record(ent, er, side, t["row"], t["review"]))
                applied_logs.append([
                    ent.hymn_title,
                    lib_file.name,
                    f"第 {er.row_number} 行 / {'外文(第3列)' if side == 'foreign' else '英文(第2列)'}",
                    f"已替换：{before[:40]} -> {after[:40]}",
                ])

        # Save `改后/` and render OOXML track changes into `修订稿/`
        save_docx_without_track_revisions_flag(before_copy, after_copy, root_after, ns_after, comments_root=cmts_after)
        if file_changed:
            updated_files.append(str(after_copy))
            for r_idx in touched_rows:
                tcs_a = trs_after[r_idx].findall("w:tc", NS)
                tcs_r = trs_rev[r_idx].findall("w:tc", NS)
                orig_c2, orig_c3 = orig_texts_by_row[r_idx]
                fin_c2 = docx_xml_utils.get_cell_plain_text(tcs_a[1])
                fin_c3 = docx_xml_utils.get_cell_plain_text(tcs_a[2])
                if orig_c2 != fin_c2:
                    render_diff_track_changes_into_cell(
                        tcs_r[1], orig_c2, fin_c2, author="诗歌改底稿", rev_id_counter=global_rev_ctr
                    )
                if orig_c3 != fin_c3:
                    render_diff_track_changes_into_cell(
                        tcs_r[2], orig_c3, fin_c3, author="诗歌改底稿", rev_id_counter=global_rev_ctr
                    )
            rev_p = docx_xml_utils.safe_join_output_file(rev_dir, f"修订对比_{out_name}")
            ensure_xml_space_preserve_in_element(root_rev)
            ensure_xml_space_preserve_in_element(cmts_after)
            docx_xml_utils.save_docx_xml(before_copy, rev_p, root_rev, ns_after, comments_root=cmts_after)
            revision_files.append(str(rev_p))
            if log_fn:
                log_fn(f"  ✅ 已输出改后与修订稿：{lib_file.name}（更新 {len(touched_rows)} 段）")
        else:
            if log_fn:
                log_fn(f"  ℹ️ {lib_file.name} 未发生实际文本变更")

    # Export mandatory conflict reports (`.xlsx` + `.docx`)
    if progress_fn:
        progress_fn(93.0, "正在生成《改前不一致异常报告》(.xlsx & .docx)...")

    foreign_applied_cnt, en_applied_cnt = applied_cnt["foreign"], applied_cnt["en"]
    summary_rows_xlsx = [
        ("处理日期", eff_date),
        ("三语总库目录（只读）", str(lib_p)),
        ("解析诗歌条目数", f"{len(entries)} 首"),
        ("成功读取改底稿表格数", f"{fetched_sheets_count} 个"),
        ("有效改点总行数", f"{total_edit_rows} 行"),
        ("已改 — 外文(第3列)", f"{foreign_applied_cnt} 处"),
        ("已改 — 英文(第2列)", f"{en_applied_cnt} 处"),
        ("未改，需处理", f"{len(conflicts)} 处（其中新增内容共检出 {insert_count} 处）" if insert_count else f"{len(conflicts)} 处"),
        ("已改，请核对", f"{len(review)} 处"),
        ("其他出现位置（没有改）", f"{len(others)} 处"),
        ("已改过，跳过", f"{len(done)} 处"),
        ("「改后」留空，按不用改处理", f"{blank_after_total} 行"),
        ("实际更新总库篇目数", f"{len(updated_files)} 篇"),
    ]
    if lib_text.failed:
        summary_rows_xlsx.append(("读不了、没有检查的总库文件", "；".join(p.name for p in lib_text.failed)))
    conflict_xlsx = write_conflict_report_xlsx(
        docx_xml_utils.safe_join_output_file(out_d, "改前不一致异常报告.xlsx"),
        conflicts=conflicts,
        summary_rows=summary_rows_xlsx,
        review=review,
        others=others,
        done=done,
    )
    conflict_docx = write_conflict_report_docx(
        docx_xml_utils.safe_join_output_file(out_d, "改前不一致异常报告.docx"),
        conflicts=conflicts,
        summary_lines=[f"{k}：{v}" for k, v in summary_rows_xlsx],
        applied_logs=applied_logs,
        review=review,
        others=others,
        done=done,
    )

    if progress_fn:
        progress_fn(
            100.0,
            f"诗歌改底稿入库完成！更新 {len(updated_files)} 篇（外文 {foreign_applied_cnt} / 英文 {en_applied_cnt}），需处理 {len(conflicts)} 处。",
        )
    if log_fn:
        log_fn(
            f"\n🏁 诗歌改底稿入库完成！\n"
            f"  • 更新篇目：{len(updated_files)} 篇（外文 {foreign_applied_cnt} 处，英文 {en_applied_cnt} 处）\n"
            f"  • 未改，需处理：{len(conflicts)} 处\n"
            f"  • 已改，请核对：{len(review)} 处\n"
            f"  • 其他出现位置（没有改）：{len(others)} 处\n"
            f"  • 已改过，跳过：{len(done)} 处\n"
            f"  • 报告：{conflict_xlsx.name} / {conflict_docx.name}"
        )

    return {
        "entries_count": len(entries),
        "fetched_sheets_count": fetched_sheets_count,
        "total_edit_rows": total_edit_rows,
        "foreign_applied": foreign_applied_cnt,
        "en_applied": en_applied_cnt,
        "conflicts_count": len(conflicts),
        "conflicts": conflicts,
        "review": review,
        "others": others,
        "done": done,
        "insert_count": insert_count,
        "blank_after_count": blank_after_total,
        "failed_library_files": [str(p) for p in lib_text.failed],
        "updated_files": updated_files,
        "before_files": before_files,
        "revision_files": revision_files,
        "before_dir": str(before_dir),
        "after_dir": str(after_dir),
        "revision_dir": str(rev_dir),
        "conflict_report_xlsx": str(conflict_xlsx),
        "conflict_report_docx": str(conflict_docx),
    }


def self_test() -> None:
    """Deterministic checks of the decide-where-to-edit rules (no files, no network)."""

    def _row(name: str, idx: int, cn: str, foreign: str) -> _LibRow:
        return _LibRow(
            path=Path(name), row_idx=idx, cn=cn, cn_key=library_index.normalize_cn_loose(cn), en="", foreign=foreign
        )

    def _decide(rows: List[_LibRow], cn: str, before: str, after: str) -> _EditDecision:
        er = HymnEditRow(
            sheet_name="s", row_number=2, cn=cn, en_before="", en_after="",
            foreign_before=before, foreign_after=after, has_foreign_edit=True, has_en_edit=False,
        )
        return _decide_edit(er, "foreign", [{r.path for r in rows}], rows, False)

    cn_a, cn_b = "主的爱何等深厚长存", "清晨我们起来歌唱赞美"
    r_a = _row("a.docx", 0, cn_a, "Profondo è l’amore del Signore")
    r_b = _row("a.docx", 1, cn_b, "Il canto dell’amore sale al mattino")
    cases = [
        ("中文对得上", _decide([r_a, r_b], cn_b, "amore", "affetto"), "apply", r_b),
        ("短词且中文对不上", _decide([r_a, r_b], "另外一句完全不同的话", "amore", "affetto"), "pending", None),
        ("已改过", _decide([r_a], cn_a, "Profondo è l’affetto del Signore", r_a.foreign), "done", r_a),
        ("改后包含改前", _decide([r_a], cn_a, "Profondo è l’amore", r_a.foreign), "done", r_a),
        ("同段出现两次", _decide([_row("a.docx", 0, cn_a, "amore e amore")], cn_a, "amore", "affetto"), "pending", None),
        ("两处都对得上", _decide([r_a, _row("b.docx", 0, cn_a, r_a.foreign)], cn_a, r_a.foreign, "Nuovo"), "pending", None),
    ]
    for name, got, status, row in cases:
        if got.status != status or (row is not None and got.row is not row):
            raise RuntimeError(f"hymn_base_ingester self-test failed: {name} -> {got}")
