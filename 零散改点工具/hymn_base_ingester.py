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
     Preserves Thai double spaces (`is_thai_target`), inline styles, blue scripture, red text,
     and existing shadings via `library_ingester.surgical_update_cell_text`.
  5. Mandatory "改前不一致" conflict interception: never silently overwrites or drops mismatched
     edits; logs full details (hymn title, article, row, sheet 改前/改后, current library text,
     best match snippet & similarity) to both `.xlsx` and `.docx` reports.
"""

import copy
from dataclasses import dataclass, field
from datetime import datetime
import difflib
from pathlib import Path
import re
import sys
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
    candidates.append(here.parent / ".agents" / "skills" / "scattered-revision" / "scripts")
    candidates.append(here / "skill_scripts")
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

_EN_HDR_RE = re.compile(r"(英文|英语|english|^en$|en(?=[改原新前后]))", re.IGNORECASE)
_CN_HDR_RE = re.compile(r"(中文|汉文|chinese|^cn$)", re.IGNORECASE)
_BEFORE_HDR_RE = re.compile(r"(改前|修改前|原译文|原文稿|原句|底稿原|before|old|original)", re.IGNORECASE)
_AFTER_HDR_RE = re.compile(r"(改后|修改后|改动后|新译文|定稿|改动列|改动行|after|new|revised|final)", re.IGNORECASE)
_NON_EDIT_HDR_RE = re.compile(
    r"^(序号|行号|行数|字数|英文字数|词数|200倍数|倍数|对比|row|no|id|备注|说明|批注|状态|检查|检查人|修改人|登记人|审核人|确认|复查|时间|日期|问题|原因|改点数|诗歌题目|神话题目|《话》涉及.*)$",
    re.IGNORECASE,
)
_METRIC_CELL_HDR_RE = re.compile(r"(字数|词数|倍数|行数|序号|行号|改点数|对比|word\s*count)", re.IGNORECASE)


def _build_foreign_hdr_regex() -> re.Pattern:
    kws: List[str] = [
        "外文",
        "目标语",
        "目标语言",
        "译文",
        "他语",
        "target",
        "foreign",
    ]
    for entry in getattr(lang_registry, "DEFAULT_LANGUAGES", []) or []:
        nm = str(entry.get("name") or "").strip()
        if nm:
            kws.append(nm)
        for kw in entry.get("keywords") or []:
            ks = str(kw).strip()
            if ks and len(ks) >= 2:
                kws.append(ks)
    # Also common short language names like 葡语/法语/西语/越语/泰语/俄语/德语/韩语/日语
    kws.extend(["葡语", "法语", "西语", "德语", "意语", "腊语", "乌语", "越语", "菲语", "缅语", "阿语", "土语", "波语", "荷语", "罗语", "匈语", "保语", "蒙语"])
    uniq = sorted({re.escape(k) for k in kws if k}, key=len, reverse=True)
    return re.compile(r"(?:" + "|".join(uniq) + r")", re.IGNORECASE)


_FOREIGN_HDR_RE = _build_foreign_hdr_regex()


# ---------------------------------------------------------------------------
# Data Models
# ---------------------------------------------------------------------------

@dataclass
class HymnColumnMappingConfig:
    """User-customizable column header aliases for Hymn Base Ingestion (`诗歌改底稿入库`), supporting Row 1 or Row 2 headers."""
    cn: str = "中文原文, Chinese, 中文, 汉文, 原文"
    en_before: str = "英文改前, 英文原句, 英文修改前, English Before, 英文, English"
    en_after: str = "英文改后, 英文定稿, 英文修改后, English After, English Final"
    foreign_before: str = "外文改前, 目标语言, 目标语改前, 改前, 原译文, Target language, 外文"
    foreign_after: str = "外文改后, 定稿列, 改动列, 改后, 新译文, 定稿, Final Version"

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
        return cls(
            cn=str(data.get("cn") or cls.cn),
            en_before=str(data.get("en_before") or cls.en_before),
            en_after=str(data.get("en_after") or cls.en_after),
            foreign_before=str(data.get("foreign_before") or cls.foreign_before),
            foreign_after=str(data.get("foreign_after") or cls.foreign_after),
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
    is_thai: bool = False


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
            elif "article" not in cur and ("涉及的诗歌" in nh or "涉及神话" in nh or "话涉及" in nh or nh in ("神话篇目", "篇目", "原文篇目")):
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


def parse_hymn_summary_inputs(raw_text_or_path: Union[str, Path, Sequence[Union[str, Path]]]) -> List[HymnSummaryEntry]:
    """
    Unified parser accepting:
      - a single summary `.xlsx` / `.csv` / `.txt` path
      - a local folder path of `.xlsx` / `.csv` files (summary workbooks or direct hymn revision sheets)
      - multiline pasted text (Google Sheets URLs, tab-separated `Title\\tURL\\tArticle\\tNote`, `Title | URL`, or local paths)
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
                continue
            if rp.is_file():
                suf = rp.suffix.lower()
                if suf in (".xlsx", ".csv"):
                    for ent in parse_summary_xlsx_or_csv(rp):
                        _add_entry(ent)
                    continue
                if suf == ".txt":
                    txt = rp.read_text(encoding="utf-8-sig", errors="replace")
                    for ent in parse_hymn_summary_inputs(txt):
                        _add_entry(ent)
                    continue

        # Multiline text line parsing (TSV / Pipe / URL)
        if "\t" in line:
            parts = [p.strip() for p in line.split("\t")]
            # Look for URL or local .xlsx in parts
            src = ""
            non_src: List[str] = []
            for pt in parts:
                if not src and (is_google_sheet_url(pt) or pt.lower().endswith((".xlsx", ".csv"))):
                    src = pt
                else:
                    non_src.append(pt)
            if src:
                title = non_src[0] if non_src else (Path(src).stem if not is_google_sheet_url(src) else f"诗歌_{line_idx}")
                art = non_src[1] if len(non_src) >= 2 else ""
                note = non_src[2] if len(non_src) >= 3 else ""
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
            continue

        if "|" in line and not line.startswith(("http://", "https://")):
            left, right = line.split("|", 1)
            src = right.strip()
            if src:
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
            _add_entry(
                HymnSummaryEntry(
                    row_number=line_idx,
                    hymn_title=prefix_title or f"诗歌_{line_idx}",
                    source=url,
                )
            )
            continue

        if clean_line.lower().endswith((".xlsx", ".csv")):
            _add_entry(
                HymnSummaryEntry(
                    row_number=line_idx,
                    hymn_title=Path(clean_line).stem,
                    source=clean_line,
                )
            )

    return entries


# ---------------------------------------------------------------------------
# 2. Google Sheets & Local .xlsx Batch Fetcher (Auto-discover `改底稿` tab)
# ---------------------------------------------------------------------------

def _discover_public_gsheet_revision_gid(spreadsheet_id: str, timeout: float = 12.0) -> Optional[Tuple[str, str]]:
    """Best-effort discovery of a worksheet tab containing `改底稿` on a publicly readable Google Sheet."""
    for suffix in ("htmlview", "edit"):
        probe_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/{suffix}"
        req = urllib.request.Request(probe_url, headers={"User-Agent": "Mozilla/5.0 ScatteredRevisionTool/2.0"})
        try:
            _, _, body = _http_read_bounded(req, timeout=timeout)
            html = body.decode("utf-8", errors="replace")
        except Exception:
            continue
        # Match patterns like: items.push({name: "改底稿", pageUrl: "...gid=12345", gid: "12345"})
        # or JSON metadata ["改底稿", ... gid]
        candidates: List[Tuple[str, str]] = []
        for m in re.finditer(r'name\s*:\s*"([^"]*改底稿[^"]*)"[^}]{0,260}?gid\s*:\s*"?(\d+)"?', html):
            candidates.append((m.group(1), m.group(2)))
        if not candidates:
            for m in re.finditer(r'"([^"]*改底稿[^"]*)"\s*,\s*(?:null|\d+|\[[^\]]*\])\s*,\s*"?(\d+)"?', html):
                candidates.append((m.group(1), m.group(2)))
        if candidates:
            # Prefer exact "改底稿" first
            candidates.sort(key=lambda it: (0 if it[0].strip() == "改底稿" else 1, len(it[0])))
            return candidates[0]
    return None


def _discover_oauth_gsheet_revision_tab(
    spreadsheet_id: str,
    orig_gid: str,
    oauth: GoogleOAuthManager,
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
      - Automatically discovers any worksheet tab containing `改底稿`
      - Falls back to the URL's `gid` (or first/matching local sheet)
      - Returns `(sheet_title, rows, hidden_col_indices)`.
    """
    src = (source or "").strip()
    if is_google_sheet_url(src):
        spreadsheet_id, orig_gid = parse_google_sheet_url(src)
        target_url = src
        discovered_title = ""
        hidden_cols: Set[int] = set()

        if oauth is not None and oauth.is_authorized:
            try:
                disc = _discover_oauth_gsheet_revision_tab(spreadsheet_id, orig_gid, oauth)
                if disc is not None:
                    chosen_gid, chosen_title, hidden_cols = disc
                    discovered_title = chosen_title
                    target_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit?gid={chosen_gid}"
            except Exception:
                pass
        else:
            try:
                pub_disc = _discover_public_gsheet_revision_gid(spreadsheet_id)
                if pub_disc is not None:
                    discovered_title, chosen_gid = pub_disc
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

def _propagated_super_headers(row: Sequence[str]) -> List[str]:
    """Carry forward horizontal merged super-header labels (e.g. `英文` over `改前 | 改后`)."""
    out: List[str] = []
    last = ""
    for cell in row:
        txt = (cell or "").strip()
        if txt:
            last = txt
        out.append(last)
    return out


def _looks_like_pure_ascii_english(samples: Sequence[str]) -> bool:
    non_empty = [s.strip() for s in samples if s and s.strip()]
    if not non_empty:
        return False
    non_ascii_chars = sum(1 for s in non_empty for ch in s if ord(ch) > 127 and ch not in "“”‘’—–…")
    total_chars = sum(len(s) for s in non_empty)
    return total_chars > 0 and (non_ascii_chars / total_chars) < 0.02


def detect_hymn_sheet_columns(
    rows: Sequence[Sequence[str]],
    hidden_cols: Optional[Set[int]] = None,
    col_config: Optional[HymnColumnMappingConfig] = None,
) -> Tuple[int, Dict[str, int]]:
    """
    Dynamically detect column mapping (`cn`, `en_before`, `en_after`, `foreign_before`, `foreign_after`, `en_ref`)
    across top 15 rows (explicitly supporting header on Row 1 or Row 2, or merged Row 1 super-header + Row 2 sub-header)
    while strictly ignoring hidden columns (`<col hidden="1">`), word-count/metric columns (`英文字数`, `200倍数`),
    and honoring user custom column aliases (`col_config`).
    """
    hidden = set(hidden_cols or set())
    cfg = col_config or HymnColumnMappingConfig()
    custom_exact: Dict[str, Set[str]] = {
        k: {_norm_header(a) for a in cfg.aliases_for(k) if _norm_header(a)}
        for k in ("cn", "en_before", "en_after", "foreign_before", "foreign_after")
    }
    best_row = -1
    best_map: Dict[str, int] = {}
    best_score = -1

    scan_limit = min(len(rows), 15)
    for r_i in range(scan_limit):
        row = rows[r_i]
        super_hdrs = _propagated_super_headers(rows[r_i - 1]) if r_i > 0 else []

        cur: Dict[str, int] = {}
        plain_en: List[int] = []
        plain_foreign: List[int] = []
        gen_before: List[int] = []
        gen_after: List[int] = []

        # Pass 1: Exact user-configured alias match (preferring more specific before/after keys first)
        for c_i, raw_cell in enumerate(row):
            if c_i in hidden:
                continue
            cell_txt = (raw_cell or "").strip()
            nh = _norm_header(cell_txt)
            if not nh or (_NON_EDIT_HDR_RE.match(nh) and not _BEFORE_HDR_RE.search(nh) and not _AFTER_HDR_RE.search(nh)):
                continue
            if _METRIC_CELL_HDR_RE.search(nh) and nh not in custom_exact["foreign_after"] and nh not in custom_exact["en_after"]:
                continue
            sup_nh = _norm_header(super_hdrs[c_i]) if c_i < len(super_hdrs) else ""
            # Avoid letting generic `英文` / `外文` in `en_before`/`foreign_before` steal super-header subcolumns
            for k_exact in ("en_after", "foreign_after", "cn"):
                if k_exact not in cur and nh in custom_exact[k_exact]:
                    cur[k_exact] = c_i
                    break
            else:
                if "en_before" not in cur and nh in custom_exact["en_before"] and nh not in ("英文", "english", "英语", "en"):
                    cur["en_before"] = c_i
                elif "foreign_before" not in cur and nh in custom_exact["foreign_before"] and not (
                    nh in ("改前", "before") and sup_nh and _EN_HDR_RE.search(sup_nh)
                ) and nh not in ("外文", "目标语", "目标语言", "targetlanguage", "译文"):
                    cur["foreign_before"] = c_i

        # Pass 2: Pattern & super-header detection (Row 1 or Row 2 headers)
        used_cols = set(cur.values())
        for c_i, raw_cell in enumerate(row):
            if c_i in hidden or c_i in used_cols:
                continue
            cell_txt = (raw_cell or "").strip()
            nh = _norm_header(cell_txt)
            if not nh:
                continue
            if (_NON_EDIT_HDR_RE.match(nh) or _METRIC_CELL_HDR_RE.search(nh)) and not _BEFORE_HDR_RE.search(nh) and not _AFTER_HDR_RE.search(nh):
                continue

            sup_nh = _norm_header(super_hdrs[c_i]) if c_i < len(super_hdrs) else ""

            is_cn = bool(_CN_HDR_RE.search(nh)) or nh in custom_exact["cn"]
            is_en = bool(_EN_HDR_RE.search(nh))
            is_for = bool(_FOREIGN_HDR_RE.search(nh)) or nh in custom_exact["foreign_before"]
            is_bef = bool(_BEFORE_HDR_RE.search(nh))
            is_aft = bool(_AFTER_HDR_RE.search(nh)) or nh in custom_exact["foreign_after"]

            if is_cn and not is_bef and not is_aft:
                cur.setdefault("cn", c_i)
                continue
            if is_en and is_bef:
                cur.setdefault("en_before", c_i)
                continue
            if is_en and is_aft:
                cur.setdefault("en_after", c_i)
                continue
            if is_for and is_bef:
                cur.setdefault("foreign_before", c_i)
                continue
            if is_for and is_aft:
                cur.setdefault("foreign_after", c_i)
                continue

            # Check super-header context for generic `改前` / `改后`
            if is_bef and not is_en and not is_for:
                if sup_nh and _EN_HDR_RE.search(sup_nh) and "en_before" not in cur:
                    cur["en_before"] = c_i
                elif sup_nh and _FOREIGN_HDR_RE.search(sup_nh) and "foreign_before" not in cur:
                    cur["foreign_before"] = c_i
                else:
                    gen_before.append(c_i)
                continue
            if is_aft and not is_en and not is_for:
                if sup_nh and _EN_HDR_RE.search(sup_nh) and "en_after" not in cur:
                    cur["en_after"] = c_i
                elif sup_nh and _FOREIGN_HDR_RE.search(sup_nh) and "foreign_after" not in cur:
                    cur["foreign_after"] = c_i
                else:
                    gen_after.append(c_i)
                continue

            if is_en:
                plain_en.append(c_i)
                continue
            if is_for:
                plain_foreign.append(c_i)
                continue

        # Resolve `英文` + `英文改后` or `外文` + `外文改后`
        if "en_after" in cur and "en_before" not in cur and plain_en:
            cur["en_before"] = plain_en.pop(0)
        if "foreign_after" in cur and "foreign_before" not in cur and plain_foreign:
            cur["foreign_before"] = plain_foreign.pop(0)

        # Resolve generic `改前` / `改后` pairs
        if len(gen_before) >= 2 and len(gen_after) >= 2 and "en_before" not in cur and "foreign_before" not in cur:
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
            if "foreign_before" not in cur and gen_before:
                cur["foreign_before"] = gen_before.pop(0)
            if "foreign_after" not in cur and gen_after:
                cur["foreign_after"] = gen_after.pop(0)
            if "en_before" not in cur and gen_before:
                cur["en_before"] = gen_before.pop(0)
            if "en_after" not in cur and gen_after:
                cur["en_after"] = gen_after.pop(0)

        if plain_en and "en_before" not in cur:
            cur["en_ref"] = plain_en[0]

        has_edit_pair = (
            ("foreign_before" in cur and "foreign_after" in cur)
            or ("en_before" in cur and "en_after" in cur)
        )
        if not has_edit_pair:
            continue

        score = len(cur) + (2 if "cn" in cur else 0) + (2 if "foreign_before" in cur and "foreign_after" in cur else 0)
        if score > best_score:
            best_score = score
            best_row = r_i
            best_map = cur

    if best_row < 0:
        raise ValueError(
            "未能在表格前 15 行（含第 1 行 / 第 2 行表头）识别出诗歌改底稿列名（如 中文 / 外文改前 / 外文改后 / 英文改前 / 英文改后）。"
            "可点击界面「⚙️ 自定义列名」配置对应表头。"
        )
    return best_row, best_map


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
    for r_i in range(hdr_idx + 1, len(raw_rows)):
        row = raw_rows[r_i]
        cn_v = _cell(row, "cn", preserve_dbl=False)
        en_b = _cell(row, "en_before", preserve_dbl=False) or _cell(row, "en_ref", preserve_dbl=False)
        en_a = _cell(row, "en_after", preserve_dbl=False)
        f_b = _cell(row, "foreign_before", preserve_dbl=is_thai)
        f_a = _cell(row, "foreign_after", preserve_dbl=is_thai)

        has_f_edit = bool(f_b and f_a and f_b != f_a)
        has_e_edit = bool(en_b and en_a and en_b != en_a)
        if not has_f_edit and not has_e_edit:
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
        is_thai=is_thai,
    )


# ---------------------------------------------------------------------------
# 4. Exact-or-Whitespace Span Matching & Conflict Diagnostics
# ---------------------------------------------------------------------------

def _collapse_ws_with_map(text: str) -> Tuple[str, List[int]]:
    """Collapse `[ \\t\\r\\n]+` to single `' '` while mapping every collapsed char index back to `text`."""
    out_chars: List[str] = []
    idx_map: List[int] = []
    in_ws = False
    for idx, ch in enumerate(text):
        if ch in (" ", "\t", "\r", "\n"):
            if not out_chars:
                continue
            if not in_ws:
                out_chars.append(" ")
                idx_map.append(idx)
                in_ws = True
        else:
            out_chars.append(ch)
            idx_map.append(idx)
            in_ws = False
    while out_chars and out_chars[-1] == " ":
        out_chars.pop()
        idx_map.pop()
    return "".join(out_chars), idx_map


def locate_exact_match_span(
    haystack: str,
    needle: str,
    is_thai: bool = False,
) -> Optional[Tuple[int, int]]:
    """
    Strictly locate `needle` inside `haystack`:
      1. Exact substring match (after normalizing `\\r\\n` -> `\\n` and `\\u00A0` -> `' '`).
      2. For non-Thai only, whitespace-collapsed match (`' '` vs `'\\n'` or `'  '`), ONLY if every
         non-whitespace character is 100% identical!
    Returns `(start, end)` indices in `haystack`, or `None` if mismatched (`改前不一致`).
    """
    if not haystack or not needle:
        return None
    h_norm = haystack.replace("\r\n", "\n").replace("\r", "\n").replace("\u00A0", " ")
    n_norm = needle.replace("\r\n", "\n").replace("\r", "\n").replace("\u00A0", " ").strip()
    if not n_norm:
        return None

    pos = h_norm.find(n_norm)
    if pos >= 0:
        return pos, pos + len(n_norm)

    if is_thai:
        # Thai double spaces are sentence stops — never equate double vs single spaces
        return None

    h_col, h_map = _collapse_ws_with_map(h_norm)
    n_col, _ = _collapse_ws_with_map(n_norm)
    if not n_col:
        return None
    c_pos = h_col.find(n_col)
    if c_pos >= 0:
        orig_start = h_map[c_pos]
        orig_end = h_map[c_pos + len(n_col) - 1] + 1
        return orig_start, orig_end
    return None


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
    article_hint: str,
    lib_index: Any,
) -> List[Path]:
    """Resolve `K` column article hint to matching `.docx` files inside `lib_index`."""
    hint = (article_hint or "").strip()
    if not hint:
        return []
    out: List[Path] = []
    seen: Set[Path] = set()

    for rel_p in step1_extract_and_diff.match_title_to_index_rels(hint, lib_index):
        p = lib_index.resolve_file_path(rel_p).resolve()
        if p.is_file() and p not in seen:
            seen.add(p)
            out.append(p)

    by_title = _match_library_file_by_title(hint, lib_index)
    if by_title is not None and by_title not in seen:
        seen.add(by_title)
        out.append(by_title)
    return out


def _scan_doc_rows_for_edit(
    doc_path: Path,
    er: HymnEditRow,
    is_thai: bool,
) -> Optional[Tuple[int, float, str]]:
    """
    Scan all >=3-col non-empty rows in `doc_path` to find the best matching row for `er`.
    Returns `(row_idx, score, match_basis)` or `None`.
    """
    try:
        root, _, _ = docx_xml_utils.load_docx_xml(doc_path)
    except Exception:
        return None
    trs = root.findall(".//w:tbl/w:tr", NS)
    best_idx = -1
    best_score = 0.0
    best_basis = ""

    cn_key = re.sub(r"[\s\u3000]+", "", er.cn or "")
    for r_i, tr in enumerate(trs):
        tcs = tr.findall("w:tc", NS)
        if len(tcs) < 3:
            continue
        c1 = docx_xml_utils.get_cell_plain_text(tcs[0])
        c2 = docx_xml_utils.get_cell_plain_text(tcs[1])
        c3 = docx_xml_utils.get_cell_plain_text(tcs[2])
        if not c1.strip() and not c2.strip() and not c3.strip():
            continue

        # Exact match on foreign_before or en_before gets top priority
        has_exact_f = bool(er.foreign_before and locate_exact_match_span(c3, er.foreign_before, is_thai=is_thai) is not None)
        has_exact_e = bool(er.en_before and locate_exact_match_span(c2, er.en_before, is_thai=False) is not None)
        if has_exact_f and has_exact_e:
            return r_i, 3.0, "exact_foreign_en"
        if has_exact_f:
            return r_i, 2.5, "exact_foreign"
        if has_exact_e:
            return r_i, 2.2, "exact_en"

        score = 0.0
        basis = ""
        c1_key = re.sub(r"[\s\u3000]+", "", c1 or "")
        if cn_key and c1_key and len(c1_key) >= 4:
            if cn_key in c1_key or (len(c1_key) >= 6 and c1_key in cn_key):
                score = 1.6
                basis = "cn_substring"
            else:
                _, cn_sim = compute_best_match_snippet(cn_key, c1_key)
                if cn_sim >= 0.65:
                    score = cn_sim
                    basis = "cn_fuzzy"
        if er.foreign_before and c3.strip():
            _, f_sim = compute_best_match_snippet(er.foreign_before, c3)
            if f_sim >= 0.55 and f_sim > score:
                score = f_sim
                basis = "foreign_fuzzy"
        if er.en_before and c2.strip():
            _, e_sim = compute_best_match_snippet(er.en_before, c2)
            if e_sim >= 0.55 and e_sim > score:
                score = e_sim
                basis = "en_fuzzy"

        if score > best_score:
            best_score = score
            best_idx = r_i
            best_basis = basis

    if best_idx >= 0 and best_score >= 0.55:
        return best_idx, best_score, best_basis
    return None


def _locate_edit_row_in_library(
    er: HymnEditRow,
    candidate_files: Sequence[Path],
    article_hint: str,
    lib_index: Any,
    is_thai: bool,
) -> Tuple[Optional[Path], int, str]:
    """
    Locate `(lib_file_path, row_idx_in_doc_trs, match_stage)` for `er`:
      1. Try candidate files resolved from `K` column (`article_hint`) first (accepting strong/exact hits).
      2. Fall back to full-library 5-stage index search (`cn` + `en_before`).
      3. Last-resort soft candidate match from `K` hint so conflict report still shows closest text.
    """
    best_k_soft: Optional[Tuple[Path, int, float, str]] = None
    for cand_p in candidate_files:
        hit = _scan_doc_rows_for_edit(cand_p, er, is_thai=is_thai)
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
                hit_verify = _scan_doc_rows_for_edit(lp, er, is_thai=is_thai)
                if hit_verify is not None and hit_verify[1] >= 1.5:
                    return lp, hit_verify[0], f"index_{stage}"
                if best_k_soft is not None and best_k_soft[2] >= 0.78:
                    return best_k_soft[0], best_k_soft[1], f"k_hint:{best_k_soft[3]}"
                if lib_r_idx >= 0:
                    return lp, lib_r_idx, f"index_{stage}"
                if hit_verify is not None:
                    return lp, hit_verify[0], f"index_{stage}"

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


def write_conflict_report_xlsx(
    xlsx_path: Path,
    conflicts: Sequence[ConflictRecord],
    summary_rows: Sequence[Tuple[str, str]],
) -> Path:
    """Write pure-stdlib OOXML `改前不一致异常报告.xlsx` with full conflict diagnostics & summary stats."""
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    headers = (
        "序号",
        "诗歌题目",
        "涉及神话篇目",
        "表格/工作表",
        "表格行号",
        "修改列",
        "表格改前",
        "表格改后",
        "总库当前文本",
        "最佳匹配片段",
        "相似度",
        "异常原因",
    )
    s1_rows: List[Tuple[Sequence[str], int]] = [(headers, 1)]
    if conflicts:
        for idx, cf in enumerate(conflicts, start=1):
            s1_rows.append(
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
                        f"{cf.similarity * 100:.1f}%",
                        cf.reason,
                    ),
                    0,
                )
            )
    else:
        s1_rows.append(
            (("1", "全部通过", "-", "-", "-", "-", "-", "-", "-", "-", "100.0%", "未发生改前不一致冲突，所有有效改点均已安全入库。"), 2)
        )

    s2_rows: List[Tuple[Sequence[str], int]] = [(("统计项", "结果 / 说明"), 1)]
    for k, v in summary_rows:
        s2_rows.append(((k, v), 0))

    s1_bytes = _build_xlsx_sheet_xml(s1_rows, col_widths=(7.0, 26.0, 28.0, 20.0, 10.0, 14.0, 40.0, 40.0, 44.0, 38.0, 10.0, 28.0))
    s2_bytes = _build_xlsx_sheet_xml(s2_rows, col_widths=(32.0, 72.0))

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
        '<sheet name="改前不一致异常明细" sheetId="1" r:id="rId1"/>'
        '<sheet name="入库汇总统计" sheetId="2" r:id="rId2"/>'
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
                zf.writestr("xl/worksheets/sheet1.xml", s1_bytes)
                zf.writestr("xl/worksheets/sheet2.xml", s2_bytes)
            return target_p
        except PermissionError:
            target_p = xlsx_path.with_name(f"{xlsx_path.stem}_新{attempt if attempt > 1 else ''}{xlsx_path.suffix}")
    raise PermissionError(f"无法写入异常报告（文件可能正被 Excel 占用）：{xlsx_path}")


def write_conflict_report_docx(
    docx_path: Path,
    conflicts: Sequence[ConflictRecord],
    summary_lines: Sequence[str],
    applied_logs: Sequence[Sequence[str]],
) -> Path:
    """Write `改前不一致异常报告.docx` using `library_ingester._write_simple_report_docx`."""
    rows_data: List[List[str]] = []
    for idx, cf in enumerate(conflicts, start=1):
        rows_data.append([
            f"{idx}. {cf.hymn_title}\n篇目：{cf.article}",
            f"{cf.sheet_name}\n第 {cf.row_number} 行\n({cf.column_side})" if cf.row_number > 0 else f"{cf.sheet_name}\n({cf.column_side})",
            cf.sheet_before,
            cf.sheet_after,
            cf.library_current,
            f"相似度：{cf.similarity * 100:.1f}%\n最佳片段：{cf.best_match_snippet}\n原因：{cf.reason}",
        ])

    extra_sections = []
    if applied_logs:
        extra_sections.append((
            f"二、成功入库改点明细（共 {len(applied_logs)} 条）",
            ["诗歌题目", "总库篇目", "表行 / 列", "入库说明"],
            list(applied_logs),
            [3000, 3800, 2200, 5570],
        ))

    return _write_simple_report_docx(
        out_path=docx_path,
        title="诗歌改底稿入库 — 改前不一致异常报告",
        summary_lines=summary_lines,
        headers=["诗歌题目 / 涉及篇目", "位置 / 修改列", "表格改前", "表格改后", "总库当前文本", "最佳匹配片段与相似度"],
        rows_data=rows_data or [["全部通过", "-", "-", "-", "-", "未发现改前不一致冲突，所有有效改点已安全入库。"]],
        col_widths=[2200, 1700, 2700, 2700, 2770, 2500],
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
    is_thai_lib = is_thai_target(lang_code, str(lib_p))

    before_dir = out_d / "改前"
    after_dir = out_d / "改后"
    rev_dir = out_d / "修订稿"
    before_dir.mkdir(parents=True, exist_ok=True)
    after_dir.mkdir(parents=True, exist_ok=True)
    rev_dir.mkdir(parents=True, exist_ok=True)

    conflicts: List[ConflictRecord] = []
    applied_logs: List[List[str]] = []
    # Map resolved library Path -> list of queued edit tasks
    doc_tasks: Dict[Path, List[Dict[str, Any]]] = {}
    fetched_sheets_count = 0
    total_edit_rows = 0

    for idx_e, ent in enumerate(entries):
        pct = 8.0 + (idx_e / max(1, len(entries))) * 45.0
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

        cand_files = _resolve_candidate_library_files(ent.article_hint, lib_index)
        eff_thai = is_thai_lib or parsed_sheet.is_thai

        for er in parsed_sheet.edit_rows:
            total_edit_rows += 1
            lib_file, row_idx, match_stage = _locate_edit_row_in_library(
                er=er,
                candidate_files=cand_files,
                article_hint=ent.article_hint,
                lib_index=lib_index,
                is_thai=eff_thai,
            )
            if lib_file is None or row_idx < 0:
                if er.has_foreign_edit:
                    conflicts.append(
                        ConflictRecord(
                            hymn_title=ent.hymn_title,
                            article=ent.article_hint or "未匹配",
                            row_number=er.row_number,
                            column_side="外文(第3列) / 篇目未匹配",
                            sheet_name=er.sheet_name,
                            sheet_before=er.foreign_before,
                            sheet_after=er.foreign_after,
                            library_current="",
                            best_match_snippet="",
                            similarity=0.0,
                            reason="未在三语总库中定位到对应篇目或中文/外文段落",
                        )
                    )
                if er.has_en_edit:
                    conflicts.append(
                        ConflictRecord(
                            hymn_title=ent.hymn_title,
                            article=ent.article_hint or "未匹配",
                            row_number=er.row_number,
                            column_side="英文(第2列) / 篇目未匹配",
                            sheet_name=er.sheet_name,
                            sheet_before=er.en_before,
                            sheet_after=er.en_after,
                            library_current="",
                            best_match_snippet="",
                            similarity=0.0,
                            reason="未在三语总库中定位到对应篇目或中文/英文段落",
                        )
                    )
                if log_fn:
                    log_fn(f"  ⚠️ 第 {er.row_number} 行未在总库定位到匹配段落，已记入异常报告。")
                continue

            doc_tasks.setdefault(lib_file, []).append({
                "entry": ent,
                "edit_row": er,
                "row_idx": row_idx,
                "match_stage": match_stage,
                "is_thai": eff_thai or is_thai_target(lang_code, lib_file.name),
            })

    # Apply two-pass updates per matched library file
    updated_files: List[str] = []
    before_files: List[str] = []
    revision_files: List[str] = []
    foreign_applied_cnt = 0
    en_applied_cnt = 0
    global_rev_ctr = [3000]

    sorted_lib_files = sorted(doc_tasks.keys(), key=lambda p: p.name.lower())
    for f_idx, lib_file in enumerate(sorted_lib_files):
        pct = 55.0 + (f_idx / max(1, len(sorted_lib_files))) * 35.0
        if progress_fn:
            progress_fn(pct, f"正在双通道安全回写 [{f_idx + 1}/{len(sorted_lib_files)}]：{lib_file.name}")

        before_copy = docx_xml_utils.safe_join_output_file(before_dir, lib_file.name)
        after_copy = docx_xml_utils.safe_join_output_file(after_dir, lib_file.name)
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

        tasks = doc_tasks[lib_file]

        # ---- Pass 1: Foreign Col 3 (外文改前 -> 外文改后) ----
        for task in tasks:
            er: HymnEditRow = task["edit_row"]
            ent: HymnSummaryEntry = task["entry"]
            r_idx: int = task["row_idx"]
            thai_flag: bool = task["is_thai"]

            if not (0 <= r_idx < len(trs_after)):
                continue
            tcs_a = trs_after[r_idx].findall("w:tc", NS)
            if len(tcs_a) < 3:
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

            if not er.has_foreign_edit:
                continue

            accept_all_revisions_in_cell_safe(tcs_a[2])
            cur_c3 = docx_xml_utils.get_cell_plain_text(tcs_a[2])
            span3 = locate_exact_match_span(cur_c3, er.foreign_before, is_thai=thai_flag)
            if span3 is None:
                snip3, sim3 = compute_best_match_snippet(er.foreign_before, cur_c3)
                conflicts.append(
                    ConflictRecord(
                        hymn_title=ent.hymn_title,
                        article=lib_file.name,
                        row_number=er.row_number,
                        column_side="外文(第3列)",
                        sheet_name=er.sheet_name,
                        sheet_before=er.foreign_before,
                        sheet_after=er.foreign_after,
                        library_current=cur_c3,
                        best_match_snippet=snip3,
                        similarity=sim3,
                        reason="表格「外文改前」与总库第3列当前文本不一致，已拦截未覆盖",
                    )
                )
                if log_fn:
                    log_fn(
                        f"  🛑 [改前不一致拦截-外文] 《{ent.hymn_title}》第 {er.row_number} 行 -> {lib_file.name} "
                        f"相似度 {sim3 * 100:.1f}%"
                    )
                continue

            new_c3 = cur_c3[: span3[0]] + er.foreign_after + cur_c3[span3[1] :]
            if surgical_update_cell_text(tcs_a[2], new_c3):
                file_changed = True
                foreign_applied_cnt += 1
                if r_idx not in touched_rows:
                    touched_rows.append(r_idx)
                applied_logs.append([
                    ent.hymn_title,
                    lib_file.name,
                    f"第 {er.row_number} 行 / 外文(第3列)",
                    f"已安全替换：{er.foreign_before[:40]} -> {er.foreign_after[:40]}",
                ])

        # ---- Pass 2: English Col 2 (英文改前 -> 英文改后) ----
        for task in tasks:
            er = task["edit_row"]
            ent = task["entry"]
            r_idx = task["row_idx"]
            if not er.has_en_edit or not (0 <= r_idx < len(trs_after)):
                continue
            tcs_a = trs_after[r_idx].findall("w:tc", NS)
            if len(tcs_a) < 3:
                continue

            accept_all_revisions_in_cell_safe(tcs_a[1])
            cur_c2 = docx_xml_utils.get_cell_plain_text(tcs_a[1])
            span2 = locate_exact_match_span(cur_c2, er.en_before, is_thai=False)
            if span2 is None:
                snip2, sim2 = compute_best_match_snippet(er.en_before, cur_c2)
                conflicts.append(
                    ConflictRecord(
                        hymn_title=ent.hymn_title,
                        article=lib_file.name,
                        row_number=er.row_number,
                        column_side="英文(第2列)",
                        sheet_name=er.sheet_name,
                        sheet_before=er.en_before,
                        sheet_after=er.en_after,
                        library_current=cur_c2,
                        best_match_snippet=snip2,
                        similarity=sim2,
                        reason="表格「英文改前」与总库第2列当前文本不一致，已拦截未覆盖",
                    )
                )
                if log_fn:
                    log_fn(
                        f"  🛑 [改前不一致拦截-英文] 《{ent.hymn_title}》第 {er.row_number} 行 -> {lib_file.name} "
                        f"相似度 {sim2 * 100:.1f}%"
                    )
                continue

            new_c2 = cur_c2[: span2[0]] + er.en_after + cur_c2[span2[1] :]
            if surgical_update_cell_text(tcs_a[1], new_c2):
                file_changed = True
                en_applied_cnt += 1
                if r_idx not in touched_rows:
                    touched_rows.append(r_idx)
                applied_logs.append([
                    ent.hymn_title,
                    lib_file.name,
                    f"第 {er.row_number} 行 / 英文(第2列)",
                    f"已安全替换：{er.en_before[:40]} -> {er.en_after[:40]}",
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
            rev_p = docx_xml_utils.safe_join_output_file(rev_dir, f"修订对比_{lib_file.name}")
            ensure_xml_space_preserve_in_element(root_rev)
            ensure_xml_space_preserve_in_element(cmts_after)
            docx_xml_utils.save_docx_xml(before_copy, rev_p, root_rev, ns_after, comments_root=cmts_after)
            revision_files.append(str(rev_p))
            if log_fn:
                log_fn(f"  ✅ 已输出改后与修订稿：{lib_file.name}（更新 {len(touched_rows)} 段）")
        else:
            if log_fn:
                log_fn(f"  ℹ️ {lib_file.name} 未发生实际文本变更（已输出只读副本至改前/改后）")

    # Export mandatory conflict reports (`.xlsx` + `.docx`)
    if progress_fn:
        progress_fn(93.0, "正在生成《改前不一致异常报告》(.xlsx & .docx)...")

    summary_rows_xlsx = [
        ("处理日期", eff_date),
        ("三语总库目录（只读）", str(lib_p)),
        ("解析诗歌条目数", f"{len(entries)} 首"),
        ("成功读取改底稿表格数", f"{fetched_sheets_count} 个"),
        ("扫描有效改点总行数", f"{total_edit_rows} 行"),
        ("成功入库 — 外文(第3列)", f"{foreign_applied_cnt} 处"),
        ("成功入库 — 英文(第2列)", f"{en_applied_cnt} 处"),
        ("改前不一致/异常拦截数", f"{len(conflicts)} 处"),
        ("实际更新总库篇目数", f"{len(updated_files)} 篇"),
    ]
    conflict_xlsx = write_conflict_report_xlsx(
        docx_xml_utils.safe_join_output_file(out_d, "改前不一致异常报告.xlsx"),
        conflicts=conflicts,
        summary_rows=summary_rows_xlsx,
    )
    conflict_docx = write_conflict_report_docx(
        docx_xml_utils.safe_join_output_file(out_d, "改前不一致异常报告.docx"),
        conflicts=conflicts,
        summary_lines=[f"{k}：{v}" for k, v in summary_rows_xlsx],
        applied_logs=applied_logs,
    )

    if progress_fn:
        progress_fn(
            100.0,
            f"诗歌改底稿入库完成！更新 {len(updated_files)} 篇（外文 {foreign_applied_cnt} / 英文 {en_applied_cnt}），冲突拦截 {len(conflicts)} 处。",
        )
    if log_fn:
        log_fn(
            f"\n🏁 诗歌改底稿入库完成！\n"
            f"  • 更新篇目：{len(updated_files)} 篇（外文替换 {foreign_applied_cnt} 处，英文替换 {en_applied_cnt} 处）\n"
            f"  • 改前不一致拦截：{len(conflicts)} 处\n"
            f"  • 异常报告：{conflict_xlsx.name} / {conflict_docx.name}"
        )

    return {
        "entries_count": len(entries),
        "fetched_sheets_count": fetched_sheets_count,
        "total_edit_rows": total_edit_rows,
        "foreign_applied": foreign_applied_cnt,
        "en_applied": en_applied_cnt,
        "conflicts_count": len(conflicts),
        "conflicts": conflicts,
        "updated_files": updated_files,
        "before_files": before_files,
        "revision_files": revision_files,
        "before_dir": str(before_dir),
        "after_dir": str(after_dir),
        "revision_dir": str(rev_dir),
        "conflict_report_xlsx": str(conflict_xlsx),
        "conflict_report_docx": str(conflict_docx),
    }
