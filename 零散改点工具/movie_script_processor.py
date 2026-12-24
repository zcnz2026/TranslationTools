"""
Movie Script & Quote Suite Processor (纯 Python 标准库实现):
  - Pure-stdlib OOXML `.xlsx` reader (with styles/bold, sharedStrings, inlineStr, hidden sheets, dynamic header detection) & multi-sheet writer
  - Built-in 2,000+ character Traditional-to-Simplified Chinese mapping (`t2s`)
  - 6A 电影剧本排查神话: Mode A (已有中文选段 .docx) & Mode B (剧本逐行 .xlsx) -> #DDEBF7 标色中英/三语底稿 (+ 可选一键零散改点 + 未匹配报告)
  - 6B 电影剧本圣经经文提取与《圣经库》匹配: 提取引文块、T2S/去标点/去前缀、句数差异与断句截取 (`库比中文多` / `库比中文少` / `标点或前缀差异` / `未找到`) -> .xlsx + 三列 .docx
  - 9A 排查改编稿神话（行级差异登记）: 引文分表与 Script 跨表按时间码/行号关联提取最新 Target/Adaptation，T2S+英文锚点匹配最新三语总库，逐行比对并输出 `改编稿神话改动登记表.xlsx` & `.docx`
  - 9B 音频稿实质性改点双栏对比: 逐段对比音频稿英文/外文与最新总库，过滤完全一致与纯标点差异，输出 `音频稿实质性改点对比表.xlsx` & `.docx`
"""

from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from datetime import datetime
import difflib
import json
import os
from pathlib import Path
import re
import shutil
import sys
import tempfile
import threading
import time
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

from ai_client import (  # noqa: E402
    ApiKeyPool,
    call_gemini_json,
    compute_adaptive_ai_workers,
    format_friendly_api_error,
    get_shared_key_pool,
)
import docx_xml_utils  # noqa: E402
from library_index import normalize_cn, normalize_cn_loose, split_cn_sentences, t2s  # noqa: E402
import pipeline as _pipeline_mod  # noqa: E402
import quote_checker as _quote_mod  # noqa: E402
from security_utils import create_ephemeral_workdir, parse_api_keys  # noqa: E402
import sheets_reader as _sheets_mod  # noqa: E402
import word_counter as _word_counter_mod  # noqa: E402

W = docx_xml_utils.W
NS = docx_xml_utils.NS
XML_SPACE = docx_xml_utils.XML_SPACE

MOVIE_SHD_HEX = "DDEBF7"
MOVIE_SHD_MARK = f"shd:{MOVIE_SHD_HEX}"
MAX_XLSX_ROW_INDEX = 200_000
MAX_XLSX_SPARSE_ROW_GAP = 50_000
MAX_XLSX_COL_INDEX = 1024

_WS_RE = re.compile(r"[\s\u3000\u200b\u200c\ufeff]+")
_CELL_REF_COL_RE = re.compile(r"^([A-Za-z]+)")
_TIMECODE_RE = re.compile(r"^\d{2}:\d{2}:\d{2}[:.]\d{2}$")
_WORD_TOK_RE = re.compile(r"[^\W_]+(?:['’][^\W_]+)*", re.UNICODE)
_EN_WORD_RE = re.compile(r"[A-Za-z0-9]+(?:['’][A-Za-z0-9]+)*")
_PRONOUN_TAG_RE = re.compile(r"\(\s*(?:s|pl)\s*\)", re.IGNORECASE)
_FOOTNOTE_TAG_RE = re.compile(r"\[[a-z]\]", re.IGNORECASE)
_ELLIPSIS_RE = re.compile(r"(?:…+|⋯+|\.{3,}|(?:\.\s+){2,}\.)")

_GSHEET_URL_ID_RE = re.compile(r"/spreadsheets/(?:u/\d+/)?d/([a-zA-Z0-9_-]{15,})")
_GSHEET_URL_GID_RE = re.compile(r"(?:[?#&]|#)gid=(\d+)")
_GDOC_URL_ID_RE = re.compile(r"/document/(?:u/\d+/)?d/([a-zA-Z0-9_-]{15,})")
_GDRIVE_FILE_ID_RE = re.compile(r"/file/(?:u/\d+/)?d/([a-zA-Z0-9_-]{15,})")
_GOOGLE_URL_EXTRACT_RE = re.compile(r"(https?://(?:docs|drive)\.google\.com/\S+)", re.IGNORECASE)

_CITATION_TAIL_RE = re.compile('(?:[\\s\\u3000—\\-―·・]*(?:[（\\(]\\s*(?:摘自|选自|出自|改编自)?\\s*《[^》]+》[^）\\)]*[）\\)]|《[^》]+》|(?:摘自|选自|Excerpted\\s+from|Adapted\\s+from|from)\\s*[:：]?\\s*The\\s+Word[^;\\n]*|\\(\\s*(?:The\\s+Word|Vol\\.|Excerpted\\s+from|Adapted\\s+from)[^)]*\\)))+[\\s\\u3000。.，,；;]*$', re.IGNORECASE)
_PURE_CITATION_LINE_RE = re.compile('^[\\s\\u3000—\\-―·・。.，,；;:：”\\"\'’」』（）\\(\\)]*(?:摘自|选自|出自|改编自|Excerpted\\s+from|Adapted\\s+from|from\\s+)?[\\s\\u3000]*(?:《[^》]*》|The\\s+Word(?:[,\\s]+Vol\\.|\\s+Appears\\s+in\\s+the\\s+Flesh)[^;\\n]*|\\(\\s*(?:The\\s+Word|Vol\\.|Excerpted|Adapted)[^)]*\\))[\\s\\u3000—\\-―·・。.，,；;:：”\\"\'’」』（）\\(\\).]*$', re.IGNORECASE)
_BOOK_CIT_EXTRACT_RE = re.compile(r"《([^》]{2,120})》")
_OUTER_QUOTE_CHARS = "“”\"'‘’「」『』«»„‚"

_INTRODUCER_CN_RE = re.compile('^[\\s\\u3000「『“\\"‘\'，,。；;—\\-]*(?:[^。\\n「『“\\"]{0,24}?)(?:全能神的话|全能神|主耶稣|耶稣基督|耶稣|耶和华神|耶和华|经上|圣经上|经文|使徒保罗|保罗|彼得|约翰|大卫|先知|神的话|神话语|主的话|神|主)[^\\n“”「『\\"。？！：:]{0,16}?(?:说|道|记载|记着说|所说|告诫|教导|应许|预言|警告|启示|回答|问)(?:\\s*[：:,，]\\s*|\\s*(?=[「『“\\"]))')
_PURE_INTRODUCER_CN_LINE_RE = re.compile('^[\\s\\u3000「『“\\"‘\'，,。；;—\\-]*(?:正如|就像|诚如|如)?(?:全能神的话|全能神|主耶稣|耶稣基督|耶稣|耶和华神|耶和华|神的话|神话语|主的话|神|主)[^\\n“”「『\\"。？！：:]{0,12}?(?:说|道|所说)\\s*[：:,，]?\\s*$')
_INTRODUCER_EN_RE = re.compile('^[\\s,;.\\-—\\"“‘\']*(?:As\\s+)?(?:Almighty\\s+God(?:[\'’]s\\s+words?)?|God(?:[\'’]s\\s+words?)?|Christ(?:\\s+of\\s+the\\s+last\\s+days)?|The\\s+Lord\\s+Jesus|Lord\\s+Jesus|Jesus\\s+Christ|Jesus|Jehovah\\s+God|Jehovah|The\\s+Scriptures?|The\\s+Bible|Paul|Peter|John)[^:\\n“”\\"]{0,36}?(?:says?|said|states?|stated|spoke|wrote|prophesied|taught|declares?|declared|warns?|warned|asked)\\s*(?:[,:—\\-]+\\s*|\\s*(?=[\\"“‘\']))', re.IGNORECASE)

_NON_PRIMARY_FILTER_KEYWORDS = tuple(['圣经', 'bible', '图解', '书名', '俗语', '撒但毒素', '词汇表', 'hymn'])

_LIB_CACHE_LOCK = threading.Lock()
_TRI_INDEX_CACHE: Dict[str, Tuple[tuple, Any]] = {}


def normalize_cn_t2s(text: str) -> str:
    return normalize_cn(text)


def normalize_cn_loose_t2s(text: str) -> str:
    return normalize_cn_loose(text)


# ---------------------------------------------------------------------------
# 1B. Direct Google Sheets / Google Docs / Google Drive Word & Excel Resolver
# ---------------------------------------------------------------------------

def is_google_doc_or_sheet_url(text: str) -> bool:
    """Return True if `text` contains a Google Sheets, Google Docs, or Google Drive file link."""
    s = (text or "").strip()
    if not s:
        return False
    m = _GOOGLE_URL_EXTRACT_RE.search(s)
    if not m:
        return False
    u = m.group(1)
    if _GSHEET_URL_ID_RE.search(u) or _GDOC_URL_ID_RE.search(u) or _GDRIVE_FILE_ID_RE.search(u):
        return True
    parsed = urllib.parse.urlparse(u)
    if parsed.hostname and parsed.hostname.lower().endswith("drive.google.com"):
        qs = urllib.parse.parse_qs(parsed.query)
        if qs.get("id", [""])[0]:
            return True
    return False


@dataclass
class ResolvedMovieSource:
    local_path: Path
    display_name: str
    preferred_sheet_name: str = ""
    temp_dir: Optional[str] = None

    def cleanup(self) -> None:
        if self.temp_dir:
            shutil.rmtree(self.temp_dir, ignore_errors=True)
            self.temp_dir = None


def _extract_filename_from_content_disposition(cd_header: str) -> str:
    if not cd_header:
        return ""
    m_utf8 = re.search(r"filename\*\s*=\s*UTF-8''([^;\r\n]+)", cd_header, re.IGNORECASE)
    if m_utf8:
        return urllib.parse.unquote(m_utf8.group(1)).strip().strip("\"'")
    m_plain = re.search(r'filename\s*=\s*"([^"]+)"', cd_header, re.IGNORECASE)
    if not m_plain:
        m_plain = re.search(r"filename\s*=\s*([^;\r\n]+)", cd_header, re.IGNORECASE)
    if m_plain:
        raw = m_plain.group(1).strip().strip("\"'")
        try:
            raw = raw.encode("latin-1").decode("utf-8")
        except Exception:
            pass
        return raw
    return ""


def _detect_ooxml_ext(data: bytes) -> str:
    """Inspect downloaded bytes; return `'.xlsx'`, `'.docx'`, or `''` if not a valid OOXML package."""
    if not data or len(data) < 64 or not data.startswith(b"PK\x03\x04"):
        return ""
    try:
        import io
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            names = set(zf.namelist())
            if "xl/workbook.xml" in names:
                return ".xlsx"
            if "word/document.xml" in names:
                return ".docx"
    except Exception:
        return ""
    return ""


def _try_http_download_ooxml(url: str, token: str = "", timeout: float = 45.0) -> Tuple[bytes, str, int]:
    """Attempt bounded HTTP GET; return `(bytes_if_valid_ooxml_else_empty, filename, http_status)`."""
    headers = {"User-Agent": "Mozilla/5.0 TranslationTools/2.1"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    req = urllib.request.Request(url, headers=headers)
    try:
        status, resp_headers, body = _sheets_mod._http_read_bounded(req, timeout=timeout)
    except urllib.error.HTTPError as he:
        return b"", "", int(he.code)
    except Exception:
        return b"", "", 0

    ext = _detect_ooxml_ext(body)
    fname = _extract_filename_from_content_disposition(resp_headers.get("content-disposition", ""))
    if ext:
        return body, fname, status
    return b"", fname, status


def _download_drive_binary(file_id: str, token: str = "", timeout: float = 45.0) -> Tuple[bytes, str, int]:
    """Download an uploaded `.docx` / `.xlsx` file from Google Drive (via OAuth Drive v3 or public `uc`/`usercontent`)."""
    last_status = 0
    if token:
        # Query Drive v3 metadata first for name & mimeType
        drv_name = ""
        drv_mime = ""
        try:
            meta_req = urllib.request.Request(
                f"https://www.googleapis.com/drive/v3/files/{file_id}?fields=name,mimeType&supportsAllDrives=true",
                headers={"Authorization": f"Bearer {token}"},
            )
            _, _, m_body = _sheets_mod._http_read_bounded(meta_req, timeout=20.0)
            m_json = json.loads(m_body.decode("utf-8"))
            drv_name = str(m_json.get("name") or "")
            drv_mime = str(m_json.get("mimeType") or "")
        except Exception:
            pass

        if drv_mime == "application/vnd.google-apps.document":
            b, fn, st = _try_http_download_ooxml(
                f"https://www.googleapis.com/drive/v3/files/{file_id}/export?mimeType=application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                token=token,
                timeout=timeout,
            )
            if b:
                return b, fn or drv_name, st
        elif drv_mime == "application/vnd.google-apps.spreadsheet":
            b, fn, st = _try_http_download_ooxml(
                f"https://www.googleapis.com/drive/v3/files/{file_id}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                token=token,
                timeout=timeout,
            )
            if b:
                return b, fn or drv_name, st

        b, fn, st = _try_http_download_ooxml(
            f"https://www.googleapis.com/drive/v3/files/{file_id}?alt=media&supportsAllDrives=true",
            token=token,
            timeout=timeout,
        )
        last_status = st or last_status
        if b:
            return b, fn or drv_name, st

    for pub_url in (
        f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t",
        f"https://drive.google.com/uc?export=download&id={file_id}&confirm=t",
    ):
        b, fn, st = _try_http_download_ooxml(pub_url, token="", timeout=timeout)
        last_status = st or last_status
        if b:
            return b, fn, st
    return b"", "", last_status


def _build_xlsx_from_sheets_api_grid(
    spreadsheet_id: str,
    gid: str,
    has_explicit_gid: bool,
    token: str,
    out_xlsx_path: Path,
    timeout: float = 45.0,
) -> Tuple[Path, str, str]:
    """
    Fallback for private Google Sheets when OAuth token only has `spreadsheets.readonly` (no `drive.readonly`):
    Fetches full workbook values + bold formatting via Sheets API v4 and writes a standard `.xlsx`.
    Returns `(out_xlsx_path, doc_title, preferred_sheet_name)`.
    """
    api_url = (
        f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}"
        "?includeGridData=true"
        "&fields=properties.title,sheets(properties(sheetId,title,hidden),data.rowData.values(formattedValue,effectiveFormat.textFormat.bold,textFormatRuns.format.bold))"
    )
    req = urllib.request.Request(api_url, headers={"Authorization": f"Bearer {token}"})
    _, _, raw_bytes = _sheets_mod._http_read_bounded(req, timeout=timeout)
    payload = json.loads(raw_bytes.decode("utf-8"))
    doc_title = str((payload.get("properties") or {}).get("title") or "GoogleSheet").strip()
    preferred_sh = ""
    sheet_specs: List[Dict[str, Any]] = []

    for sh in payload.get("sheets") or []:
        props = sh.get("properties") or {}
        if props.get("hidden"):
            continue
        sh_id = str(props.get("sheetId", ""))
        sh_title = str(props.get("title") or "Sheet1")
        if has_explicit_gid and sh_id == str(gid):
            preferred_sh = sh_title
        grid_list = sh.get("data") or []
        row_data = (grid_list[0].get("rowData") or []) if grid_list else []
        rows_for_writer: List[Tuple[Sequence[Any], Union[int, Sequence[int]]]] = []
        for r_obj in row_data:
            vals_list = r_obj.get("values") or []
            row_texts: List[str] = []
            row_styles: List[int] = []
            for v_obj in vals_list:
                fv = str(v_obj.get("formattedValue") or "")
                eff_b = bool(((v_obj.get("effectiveFormat") or {}).get("textFormat") or {}).get("bold"))
                if not eff_b and fv.strip():
                    runs = v_obj.get("textFormatRuns") or []
                    if runs and all(bool(((rn.get("format") or {}).get("bold"))) for rn in runs):
                        eff_b = True
                row_texts.append(fv)
                row_styles.append(1 if eff_b else 0)
            while row_texts and not row_texts[-1]:
                row_texts.pop()
                row_styles.pop()
            rows_for_writer.append((row_texts, row_styles))
        sheet_specs.append({"name": sh_title, "rows": rows_for_writer, "freeze_top_row": False})

    write_xlsx_workbook(out_xlsx_path, sheet_specs)
    return out_xlsx_path, doc_title, preferred_sh


def _match_gid_sheet_name_in_workbook(
    wb_path: Path,
    spreadsheet_id: str,
    gid: str,
    token: str = "",
) -> Tuple[str, str]:
    """Resolve `(doc_title_if_known, target_sheet_name)` for an explicit `gid` in a downloaded `.xlsx`."""
    if token:
        try:
            meta_url = (
                f"https://sheets.googleapis.com/v4/spreadsheets/{spreadsheet_id}"
                "?fields=properties.title,sheets(properties(sheetId,title))"
            )
            req = urllib.request.Request(meta_url, headers={"Authorization": f"Bearer {token}"})
            _, _, mb = _sheets_mod._http_read_bounded(req, timeout=15.0)
            meta = json.loads(mb.decode("utf-8"))
            d_title = str((meta.get("properties") or {}).get("title") or "").strip()
            for sh in meta.get("sheets") or []:
                pr = sh.get("properties") or {}
                if str(pr.get("sheetId", "")) == str(gid):
                    return d_title, str(pr.get("title") or "")
        except Exception:
            pass

    # Public CSV probe for exact gid tab signature
    try:
        csv_url = f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/export?format=csv&gid={gid}"
        req = urllib.request.Request(csv_url, headers={"User-Agent": "Mozilla/5.0 TranslationTools/2.1"})
        _, hdrs, body = _sheets_mod._http_read_bounded(req, timeout=20.0)
        ctype = hdrs.get("content-type", "").lower()
        if "text/html" not in ctype:
            csv_rows = _sheets_mod.read_csv_rows(body.decode("utf-8-sig", errors="replace"))
            csv_sig = [
                tuple(str(c or "").strip() for c in r[:8] if str(c or "").strip())
                for r in csv_rows[:18]
                if any(str(c or "").strip() for c in r[:8])
            ][:6]
            if csv_sig:
                wb = read_xlsx_workbook(wb_path, include_hidden=False)
                best_name = ""
                best_hits = 0
                for sh in wb["sheets"]:
                    sh_sig = [
                        tuple(str(c.get("value", "") or "").strip() for c in r[:8] if str(c.get("value", "") or "").strip())
                        for r in sh["rows"][:18]
                        if any(str(c.get("value", "") or "").strip() for c in r[:8])
                    ][:6]
                    hits = sum(1 for row_t in csv_sig if row_t in sh_sig)
                    if hits > best_hits:
                        best_hits = hits
                        best_name = sh["name"]
                if best_hits >= 1:
                    return "", best_name
    except Exception:
        pass
    return "", ""


def resolve_movie_source(
    source: Union[str, Path],
    oauth: Optional[_sheets_mod.GoogleOAuthManager] = None,
    log_fn: Optional[Callable[[str], None]] = None,
) -> ResolvedMovieSource:
    """
    Accept either a local `.xlsx`/`.docx` path OR a Google Sheets / Google Docs / Google Drive Word/Excel link.
    Downloads remote documents to an isolated temp directory and returns `ResolvedMovieSource`.
    """
    raw_str = str(source or "").strip().strip("\"'")
    if not raw_str:
        raise ValueError("未提供剧本路径或 Google 链接。")

    if not is_google_doc_or_sheet_url(raw_str):
        p = Path(raw_str).resolve()
        if not p.is_file():
            raise FileNotFoundError(f"找不到本地文件：{p}")
        return ResolvedMovieSource(local_path=p, display_name=p.stem)

    m_url = _GOOGLE_URL_EXTRACT_RE.search(raw_str)
    url = m_url.group(1).strip() if m_url else raw_str
    prefix_title = raw_str[: m_url.start()].strip(" \t|—:-：") if m_url else ""

    token = ""
    if oauth is not None and oauth.is_authorized:
        try:
            token = oauth.get_valid_access_token()
        except Exception:
            token = ""

    tmp_dir = str(create_ephemeral_workdir("movie_gdoc"))
    try:
        m_sheet = _GSHEET_URL_ID_RE.search(url)
        m_doc = _GDOC_URL_ID_RE.search(url)
        m_drv = _GDRIVE_FILE_ID_RE.search(url)
        q_id = urllib.parse.parse_qs(urllib.parse.urlparse(url).query).get("id", [""])[0]

        # 1. Google Sheets URL (native sheet or uploaded .xlsx opened in Sheets)
        if m_sheet:
            sp_id = m_sheet.group(1)
            m_gid = _GSHEET_URL_GID_RE.search(url)
            has_gid = m_gid is not None
            gid = m_gid.group(1) if m_gid else "0"
            if log_fn:
                log_fn(f"🌐 正在读取 Google 表格链接（ID: {sp_id[:10]}...{f', gid={gid}' if has_gid else ''}）...")

            exp_url = f"https://docs.google.com/spreadsheets/d/{sp_id}/export?format=xlsx"
            data, fname, st = (b"", "", 0)
            if token:
                data, fname, st = _try_http_download_ooxml(exp_url, token=token)
            if not data:
                data, fname, st = _try_http_download_ooxml(exp_url, token="")
            if not data:
                data, fname, st = _download_drive_binary(sp_id, token=token)

            if data:
                ext = _detect_ooxml_ext(data) or ".xlsx"
                disp = Path(fname).stem if fname else (prefix_title or "Google表格剧本")
                safe_nm = docx_xml_utils.sanitize_filename_part(disp, fallback="GoogleSheet", max_len=80)
                local_p = Path(tmp_dir) / f"{safe_nm}{ext}"
                local_p.write_bytes(data)
                pref_sh = ""
                if ext == ".xlsx" and has_gid:
                    meta_t, pref_sh = _match_gid_sheet_name_in_workbook(local_p, sp_id, gid, token=token)
                    if meta_t and not fname:
                        disp = meta_t
                if log_fn:
                    log_fn(f"✅ Google 表格下载完成：《{disp}》{f'（定位工作表：{pref_sh}）' if pref_sh else ''}")
                return ResolvedMovieSource(
                    local_path=local_p,
                    display_name=disp,
                    preferred_sheet_name=pref_sh,
                    temp_dir=tmp_dir,
                )

            # Fallback A: OAuth Sheets API v4 GridData (works with spreadsheets.readonly!)
            if token:
                try:
                    local_p = Path(tmp_dir) / "GoogleSheet_API.xlsx"
                    _, doc_title, pref_sh = _build_xlsx_from_sheets_api_grid(
                        sp_id, gid, has_gid, token, local_p
                    )
                    disp = doc_title or prefix_title or "Google表格剧本"
                    if log_fn:
                        log_fn(f"✅ 已通过 Google Sheets OAuth API 读取：《{disp}》{f'（工作表：{pref_sh}）' if pref_sh else ''}")
                    return ResolvedMovieSource(
                        local_path=local_p,
                        display_name=disp,
                        preferred_sheet_name=pref_sh,
                        temp_dir=tmp_dir,
                    )
                except Exception:
                    pass

            # Fallback B: Public single-tab CSV export
            try:
                sh_title, csv_rows = _sheets_mod.fetch_google_sheet_rows(url, oauth=oauth)
                local_p = Path(tmp_dir) / "GoogleSheet_CSV.xlsx"
                write_xlsx_workbook(
                    local_p,
                    [{"name": sh_title or "Script", "rows": [(r, 0) for r in csv_rows], "freeze_top_row": False}],
                )
                disp = prefix_title or "Google表格剧本"
                if log_fn:
                    log_fn(f"✅ 已通过公开 CSV 接口读取 Google 表格（工作表：{sh_title}）")
                return ResolvedMovieSource(
                    local_path=local_p,
                    display_name=disp,
                    preferred_sheet_name=sh_title,
                    temp_dir=tmp_dir,
                )
            except PermissionError:
                raise
            except Exception as ex:
                raise PermissionError(
                    "无法直接访问该 Google 表格：请开启「知道链接的任何人可查看」权限，"
                    "或点击界面上的「🔑 Google 授权」登录有权限的 Google 账号。\n"
                    f"链接：{url}"
                ) from ex

        # 2. Google Docs URL (native Google Doc or uploaded Word .docx opened in Docs)
        if m_doc:
            doc_id = m_doc.group(1)
            if log_fn:
                log_fn(f"🌐 正在读取 Google 文档链接（ID: {doc_id[:10]}...）...")
            exp_url = f"https://docs.google.com/document/d/{doc_id}/export?format=docx"
            data, fname, _ = (b"", "", 0)
            if token:
                data, fname, _ = _try_http_download_ooxml(exp_url, token=token)
            if not data:
                data, fname, _ = _try_http_download_ooxml(exp_url, token="")
            if not data:
                data, fname, _ = _download_drive_binary(doc_id, token=token)
            if not data:
                raise PermissionError(
                    "无法直接访问该 Google 文档（Word）：请将文档共享权限设为「知道链接的任何人可查看」，"
                    "或点击「🔑 Google 授权」重新授权登录有权限的 Google 账号。\n"
                    f"链接：{url}"
                )
            ext = _detect_ooxml_ext(data) or ".docx"
            disp = Path(fname).stem if fname else (prefix_title or "Google文档")
            safe_nm = docx_xml_utils.sanitize_filename_part(disp, fallback="GoogleDoc", max_len=80)
            local_p = Path(tmp_dir) / f"{safe_nm}{ext}"
            local_p.write_bytes(data)
            if log_fn:
                log_fn(f"✅ Google 文档下载完成：《{disp}》({ext})")
            return ResolvedMovieSource(local_path=local_p, display_name=disp, temp_dir=tmp_dir)

        # 3. Google Drive File URL (uploaded Word .docx or Excel .xlsx)
        drv_id = m_drv.group(1) if m_drv else q_id
        if drv_id:
            if log_fn:
                log_fn(f"🌐 正在下载 Google 云端硬盘文件（ID: {drv_id[:10]}...）...")
            data, fname, _ = _download_drive_binary(drv_id, token=token)
            if not data:
                # Also probe Docs/Sheets export in case a native Doc/Sheet was shared via drive.google.com/open?id=
                for probe_u in (
                    f"https://docs.google.com/document/d/{drv_id}/export?format=docx",
                    f"https://docs.google.com/spreadsheets/d/{drv_id}/export?format=xlsx",
                ):
                    if token:
                        data, fname, _ = _try_http_download_ooxml(probe_u, token=token)
                    if not data:
                        data, fname, _ = _try_http_download_ooxml(probe_u, token="")
                    if data:
                        break
            if not data:
                raise PermissionError(
                    "无法下载该 Google 云端硬盘文件（Word/Excel）：请确认链接已开启「知道链接的任何人可查看」，"
                    "或点击「🔑 Google 授权」重新授权登录（需包含云端硬盘只读权限）。\n"
                    f"链接：{url}"
                )
            ext = _detect_ooxml_ext(data)
            if not ext:
                raise ValueError(f"下载的 Google 云端文件不是有效的 Word (.docx) 或 Excel (.xlsx) 格式：{fname or url}")
            disp = Path(fname).stem if fname else (prefix_title or "Google云端文档")
            safe_nm = docx_xml_utils.sanitize_filename_part(disp, fallback="GoogleDriveFile", max_len=80)
            local_p = Path(tmp_dir) / f"{safe_nm}{ext}"
            local_p.write_bytes(data)
            if log_fn:
                log_fn(f"✅ Google 云端文件下载完成：《{disp}》({ext})")
            return ResolvedMovieSource(local_path=local_p, display_name=disp, temp_dir=tmp_dir)

        raise ValueError(f"无法识别该 Google 链接格式：{url}")
    except Exception:
        shutil.rmtree(tmp_dir, ignore_errors=True)
        raise


# ---------------------------------------------------------------------------
# 2. Pure-Stdlib OOXML `.xlsx` Reader (styles/bold, sharedStrings, hidden)
# ---------------------------------------------------------------------------

def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _col_index_to_letter(col_idx_1based: int) -> str:
    res = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _local_name(tag: str) -> str:
    return tag.split("}")[-1] if "}" in tag else tag


def _parse_xlsx_styles_bold(styles_bytes: bytes) -> List[bool]:
    """Return list `xf_idx -> is_bold` from `xl/styles.xml`."""
    try:
        root = docx_xml_utils.parse_safe_openxml_bytes(styles_bytes)
    except Exception:
        return []

    fonts_bold: List[bool] = []
    fonts_el = None
    cell_xfs_el = None
    for ch in root:
        loc = _local_name(ch.tag)
        if loc == "fonts":
            fonts_el = ch
        elif loc == "cellXfs":
            cell_xfs_el = ch

    if fonts_el is not None:
        for f_el in fonts_el:
            if _local_name(f_el.tag) != "font":
                continue
            is_b = False
            for sub in f_el:
                if _local_name(sub.tag) == "b":
                    val = (sub.attrib.get("val") or "1").strip().lower()
                    is_b = val not in ("0", "false", "off", "no")
                    break
            fonts_bold.append(is_b)

    xf_bold: List[bool] = []
    if cell_xfs_el is not None:
        for xf_el in cell_xfs_el:
            if _local_name(xf_el.tag) != "xf":
                continue
            try:
                f_id = int(xf_el.attrib.get("fontId", "0") or 0)
            except ValueError:
                f_id = 0
            xf_bold.append(fonts_bold[f_id] if 0 <= f_id < len(fonts_bold) else False)
    return xf_bold


def _parse_shared_strings_with_bold(ss_bytes: bytes) -> Tuple[List[str], List[bool]]:
    """Parse `xl/sharedStrings.xml`, returning `(texts, rich_bold_flags)`."""
    root = docx_xml_utils.parse_safe_openxml_bytes(ss_bytes)
    texts: List[str] = []
    rich_bold: List[bool] = []
    for si in root:
        if _local_name(si.tag) != "si":
            continue
        runs = [ch for ch in si if _local_name(ch.tag) == "r"]
        if runs:
            parts: List[str] = []
            has_nonempty_run = False
            all_runs_bold = True
            for r_el in runs:
                r_txt = "".join(el.text or "" for el in r_el.iter() if _local_name(el.tag) == "t")
                parts.append(r_txt)
                if r_txt.strip():
                    has_nonempty_run = True
                    rpr = next((sub for sub in r_el if _local_name(sub.tag) == "rPr"), None)
                    r_is_b = False
                    if rpr is not None:
                        b_el = next((sub for sub in rpr if _local_name(sub.tag) == "b"), None)
                        if b_el is not None:
                            val = (b_el.attrib.get("val") or "1").strip().lower()
                            r_is_b = val not in ("0", "false", "off", "no")
                    if not r_is_b:
                        all_runs_bold = False
            texts.append("".join(parts))
            rich_bold.append(bool(has_nonempty_run and all_runs_bold))
        else:
            parts = [el.text or "" for el in si.iter() if _local_name(el.tag) == "t"]
            texts.append("".join(parts))
            rich_bold.append(False)
    return texts, rich_bold


def read_xlsx_workbook(
    xlsx_path: Union[str, Path],
    include_hidden: bool = True,
) -> Dict[str, Any]:
    """
    Read all sheets from an `.xlsx` file using pure Python stdlib.
    Returns `{
        "path": Path,
        "sheets": [
            {
                "name": str,
                "state": "visible" | "hidden" | "veryHidden",
                "rows": [[{"value": str, "is_bold": bool, "style_id": int}, ...], ...],
            },
            ...
        ],
        "sheets_by_name": {lower_name: sheet_dict},
    }`.
    """
    p = Path(xlsx_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到 Excel 文件：{p}")

    with zipfile.ZipFile(p, "r") as zf:
        docx_xml_utils._validate_docx_zip(zf)
        names_set = set(zf.namelist())

        ss_texts: List[str] = []
        ss_bold: List[bool] = []
        if "xl/sharedStrings.xml" in names_set:
            ss_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/sharedStrings.xml")
            ss_texts, ss_bold = _parse_shared_strings_with_bold(ss_bytes)

        xf_bold: List[bool] = []
        if "xl/styles.xml" in names_set:
            st_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/styles.xml")
            xf_bold = _parse_xlsx_styles_bold(st_bytes)

        wb_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/workbook.xml")
        wb_root = docx_xml_utils.parse_safe_openxml_bytes(wb_bytes)

        rels_map: Dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names_set:
            rels_bytes = docx_xml_utils.read_docx_member_bounded(zf, "xl/_rels/workbook.xml.rels")
            rels_root = docx_xml_utils.parse_safe_openxml_bytes(rels_bytes)
            for rel in rels_root:
                if _local_name(rel.tag) == "Relationship":
                    rid = rel.attrib.get("Id", "")
                    tgt = rel.attrib.get("Target", "")
                    if rid and tgt:
                        rels_map[rid] = tgt.lstrip("/")

        sheets_out: List[Dict[str, Any]] = []
        sheets_by_name: Dict[str, Dict[str, Any]] = {}

        for idx_s, sh in enumerate(wb_root.iter()):
            if _local_name(sh.tag) != "sheet":
                continue
            sh_name = sh.attrib.get("name", f"Sheet{idx_s + 1}")
            sh_state = sh.attrib.get("state", "visible") or "visible"
            if not include_hidden and sh_state != "visible":
                continue
            rid = ""
            for k, v in sh.attrib.items():
                if k.endswith("}id") or k == "r:id":
                    rid = v
                    break
            target = rels_map.get(rid, f"worksheets/sheet{idx_s + 1}.xml")
            if not target.startswith("xl/"):
                target = "xl/" + target.lstrip("/")
            if target not in names_set:
                continue

            sh_bytes = docx_xml_utils.read_docx_member_bounded(zf, target)
            sh_root = docx_xml_utils.parse_safe_openxml_bytes(sh_bytes)

            rows_parsed: List[List[Dict[str, Any]]] = []
            sheet_data_el = next((ch for ch in sh_root if _local_name(ch.tag) == "sheetData"), None)
            row_iter = sheet_data_el if sheet_data_el is not None else sh_root.iter()

            last_row_num = 0
            for row_el in row_iter:
                if _local_name(row_el.tag) != "row":
                    continue
                try:
                    r_num = int(row_el.attrib.get("r", "0") or 0)
                except ValueError:
                    r_num = 0
                if r_num > MAX_XLSX_ROW_INDEX or (r_num > last_row_num + 1 and (r_num - last_row_num - 1) > MAX_XLSX_SPARSE_ROW_GAP):
                    raise ValueError(f"Excel 工作表行号稀疏跨度超过安全上限 (r={r_num})")
                if r_num > last_row_num + 1:
                    for _ in range(r_num - last_row_num - 1):
                        rows_parsed.append([])
                if r_num > 0:
                    last_row_num = r_num
                else:
                    last_row_num += 1

                row_cells: Dict[int, Dict[str, Any]] = {}
                max_col = -1
                auto_col = 0
                for c_el in row_el:
                    if _local_name(c_el.tag) != "c":
                        continue
                    ref = c_el.attrib.get("r", "")
                    m_col = _CELL_REF_COL_RE.match(ref)
                    col_idx = _col_letters_to_index(m_col.group(1)) if m_col else auto_col
                    if col_idx > MAX_XLSX_COL_INDEX:
                        raise ValueError(f"Excel 单元格列坐标超过安全上限 ({ref!r})")
                    auto_col = col_idx + 1
                    ctype = c_el.attrib.get("t", "")
                    try:
                        style_id = int(c_el.attrib.get("s", "0") or 0)
                    except ValueError:
                        style_id = 0
                    cell_bold = xf_bold[style_id] if 0 <= style_id < len(xf_bold) else False

                    val_str = ""
                    if ctype == "inlineStr":
                        val_str = "".join(el.text or "" for el in c_el.iter() if _local_name(el.tag) == "t")
                    else:
                        v_el = next((ch for ch in c_el if _local_name(ch.tag) == "v"), None)
                        raw_v = (v_el.text or "") if v_el is not None else ""
                        if ctype == "s":
                            try:
                                s_i = int(raw_v)
                                if 0 <= s_i < len(ss_texts):
                                    val_str = ss_texts[s_i]
                                    if not cell_bold and ss_bold[s_i]:
                                        cell_bold = True
                            except ValueError:
                                val_str = ""
                        elif ctype == "b":
                            val_str = "TRUE" if raw_v == "1" else "FALSE"
                        else:
                            val_str = raw_v

                    row_cells[col_idx] = {
                        "value": val_str,
                        "is_bold": bool(cell_bold),
                        "style_id": style_id,
                    }
                    if col_idx > max_col:
                        max_col = col_idx

                if max_col < 0:
                    rows_parsed.append([])
                else:
                    empty_cell = {"value": "", "is_bold": False, "style_id": 0}
                    rows_parsed.append([row_cells.get(i, empty_cell) for i in range(max_col + 1)])

            sh_obj = {
                "name": sh_name,
                "state": sh_state,
                "rows": rows_parsed,
            }
            sheets_out.append(sh_obj)
            sheets_by_name[sh_name.strip().lower()] = sh_obj

    return {
        "path": p,
        "sheets": sheets_out,
        "sheets_by_name": sheets_by_name,
    }


def _clean_header_token(raw: str) -> str:
    s = (raw or "").splitlines()[0].strip()
    s = re.sub(r"\([^)]*\)|（[^）]*）|\[[^\]]*\]", "", s)
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def _apply_script_col_overrides(
    col_map: Dict[str, int],
    rows: Sequence[Sequence[Dict[str, Any]]],
    hdr_idx: int,
    col_overrides: Optional[Dict[str, str]],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, int]:
    if not col_overrides:
        return col_map
    out = dict(col_map)
    start_i = hdr_idx + 1 if hdr_idx >= 0 else 0
    hdr_row = rows[hdr_idx] if (0 <= hdr_idx < len(rows)) else ()
    for key, raw_ov in col_overrides.items():
        ov = str(raw_ov or "").strip()
        if not ov or ov.lower() in ("auto", "自动", "自动识别"):
            continue
        if re.fullmatch(r"[A-Za-z]{1,3}", ov):
            ov_idx = _col_letters_to_index(ov)
            has_data = any(
                ov_idx < len(r) and bool(str(r[ov_idx].get("value", "") or "").strip())
                for r in rows[start_i:]
            )
            if has_data or key not in out:
                out[key] = ov_idx
            elif log_fn and out.get(key) != ov_idx:
                det_ltr = _col_index_to_letter(out[key] + 1)
                log_fn(f"💡 预设列 {ov.upper()} 在当前工作表中为空，已自动采用表头识别列 {det_ltr}。")
        elif hdr_row:
            want_tok = _clean_header_token(t2s(ov))
            for ci, cell in enumerate(hdr_row):
                ctok = _clean_header_token(t2s(str(cell.get("value", "") or "")))
                if ctok and (ctok == want_tok or want_tok in ctok):
                    out[key] = ci
                    break
    return out


def detect_script_columns(
    rows: Sequence[Sequence[Dict[str, Any]]],
    max_scan_rows: int = 12,
    col_overrides: Optional[Dict[str, str]] = None,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[int, Dict[str, int]]:
    """
    Dynamically detect column indices for `Line`, `In Time`, `Out Time`, `Character`,
    `Chinese`, `English`, `Target Language`, `筛选列` (incl. Traditional headers),
    `Adaptation`, `Notes`, with optional explicit column-letter/header overrides (`E`/`F`/`J`).
    Returns `(header_row_idx, col_map)`. If no header row found, returns `(-1, inferred_map)`.
    """
    alias_rules: List[Tuple[str, Tuple[str, ...]]] = [
        ("line", ("line", "行号", "序号", "no.")),
        ("in_time", ("in time", "intime", "start time", "入点", "开始时间")),
        ("out_time", ("out time", "outtime", "end time", "出点", "结束时间")),
        ("character", ("character", "角色", "人物", "speaker")),
        ("orig_en", ("旧版英文", "原英文", "英文改前", "英文修改前", "old english", "original english", "shortened english")),
        ("orig_cn", ("原中文", "中文改前", "old chinese")),
        ("cn", ("chinese", "中文", "中文原文", "cn")),
        ("en", ("english", "英文", "en")),
        ("target", ("target language", "target lnaguage", "target", "目标语言", "外文", "译文", "外语")),
        ("filter", tuple(['筛选列', '神话圣经筛选列', '神话、圣经筛选列', '筛选', 'filter', 'category'])),
        ("adaptation", ("adaptation", "改编", "改编后", "adapted")),
        ("notes", tuple(['church notes', 'church note', "adaptor's notes", 'notes', 'note', '备注'])),
    ]

    best_hdr_idx = -1
    best_map: Dict[str, int] = {}
    best_hits = 0

    for r_i, row in enumerate(rows[:max_scan_rows]):
        cur_map: Dict[str, int] = {}
        for c_i, cell in enumerate(row):
            raw_v = str(cell.get("value", "") or "").strip()
            if not raw_v:
                continue
            raw_t2s = t2s(raw_v)
            tok = _clean_header_token(raw_t2s)
            raw_low = raw_t2s.lower()
            if not tok:
                continue
            matched_key = ""
            if "筛选" in tok or tok in ("filter", "category"):
                matched_key = "filter"
            else:
                is_aux_hist = any(x in raw_low for x in ("改前", "更新", "update", "shortened", "back-translation", "bt for"))
                for key, aliases in alias_rules:
                    if is_aux_hist and key in ("cn", "en", "target"):
                        continue
                    if tok in aliases or any(tok == al or raw_low.startswith(al + " ") or raw_low.startswith(al + "(") or raw_low.startswith(al + "（") for al in aliases):
                        matched_key = key
                        break
            if matched_key and matched_key not in cur_map:
                cur_map[matched_key] = c_i
        core_hits = sum(1 for k in ("line", "in_time", "out_time", "cn", "en", "target", "filter", "adaptation") if k in cur_map)
        if core_hits >= 2 and core_hits > best_hits:
            best_hits = core_hits
            best_hdr_idx = r_i
            best_map = cur_map

    if best_hdr_idx >= 0:
        return best_hdr_idx, _apply_script_col_overrides(best_map, rows, best_hdr_idx, col_overrides, log_fn=log_fn)

    # Fallback for headerless extract sheets
    for row in rows[:20]:
        if len(row) >= 6:
            c1 = str(row[1].get("value", "") or "").strip()
            c2 = str(row[2].get("value", "") or "").strip()
            if _TIMECODE_RE.match(c1) and _TIMECODE_RE.match(c2):
                inferred = {"line": 0, "in_time": 1, "out_time": 2, "character": 3, "cn": 4, "en": 5}
                if len(row) >= 7:
                    inferred["target"] = 6
                return -1, _apply_script_col_overrides(inferred, rows, -1, col_overrides, log_fn=log_fn)
    return -1, _apply_script_col_overrides({}, rows, -1, col_overrides, log_fn=log_fn)


# ---------------------------------------------------------------------------
# 3. Pure-Stdlib OOXML `.xlsx` Writer
# ---------------------------------------------------------------------------

def _xml_escape_cell(text: str) -> str:
    cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(text or ""))
    return (
        cleaned.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _sanitize_sheet_name(name: str, used: Set[str]) -> str:
    clean = re.sub(r'[:\\/?*\[\]]', "_", (name or "Sheet").strip()) or "Sheet"
    clean = clean[:31]
    base = clean
    idx = 2
    while clean.lower() in used:
        sfx = f"_{idx}"
        clean = base[: 31 - len(sfx)] + sfx
        idx += 1
    used.add(clean.lower())
    return clean


def _build_xlsx_worksheet_xml(
    rows_data: Sequence[Tuple[Sequence[Any], int]],
    col_widths: Sequence[float],
    freeze_top_row: bool = True,
) -> bytes:
    """
    `style_id`:
      0: normal wrapText + top-aligned + thin border
      1: header bold + #E2E8F0 fill
      2: section divider bold + #DBEAFE fill
      3: warning/attention #FEF3C7 fill (amber)
      4: unmatched/error #FEE2E2 fill (red)
      5: ok/matched #DCFCE7 fill (green)
      6: minor change #FEF9C3 fill (yellow)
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
    if col_widths:
        lines.append("<cols>")
        for idx, w in enumerate(col_widths, start=1):
            lines.append(f'<col min="{idx}" max="{idx}" width="{w}" customWidth="1"/>')
        lines.append("</cols>")
    lines.append("<sheetData>")

    for r_i, (cells, st_id) in enumerate(rows_data, start=1):
        lines.append(f'<row r="{r_i}">')
        is_seq_st = isinstance(st_id, (list, tuple))
        for c_i, val in enumerate(cells, start=1):
            c_ref = f"{_col_index_to_letter(c_i)}{r_i}"
            esc = _xml_escape_cell("" if val is None else str(val))
            cell_st = int(st_id[c_i - 1]) if (is_seq_st and c_i - 1 < len(st_id)) else (0 if is_seq_st else int(st_id))
            lines.append(
                f'<c r="{c_ref}" s="{cell_st}" t="inlineStr"><is><t xml:space="preserve">{esc}</t></is></c>'
            )
        lines.append("</row>")

    lines.append("</sheetData></worksheet>")
    return "".join(lines).encode("utf-8")


def write_xlsx_workbook(
    xlsx_path: Union[str, Path],
    sheets: Sequence[Dict[str, Any]],
) -> Path:
    """Write a multi-sheet `.xlsx` file using 100% pure Python stdlib."""
    out_p = Path(xlsx_path).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)
    if not sheets:
        sheets = [{"name": "Sheet1", "rows": [(("说明",), 1), (("无数据",), 0)], "col_widths": (40.0,)}]

    used_names: Set[str] = set()
    sheet_entries: List[Tuple[str, bytes]] = []
    for sh in sheets:
        sname = _sanitize_sheet_name(str(sh.get("name", "Sheet")), used_names)
        sbytes = _build_xlsx_worksheet_xml(
            rows_data=sh.get("rows") or [],
            col_widths=sh.get("col_widths") or (),
            freeze_top_row=bool(sh.get("freeze_top_row", True)),
        )
        sheet_entries.append((sname, sbytes))

    overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ]
    wb_sheets_xml: List[str] = []
    wb_rels_xml: List[str] = []
    for idx, (sname, _) in enumerate(sheet_entries, start=1):
        overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        esc_name = _xml_escape_cell(sname)
        wb_sheets_xml.append(f'<sheet name="{esc_name}" sheetId="{idx}" r:id="rId{idx}"/>')
        wb_rels_xml.append(
            f'<Relationship Id="rId{idx}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
    style_rid = len(sheet_entries) + 1
    wb_rels_xml.append(
        f'<Relationship Id="rId{style_rid}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )

    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(overrides)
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
        '<font><sz val="10.5"/><name val="Microsoft YaHei UI"/></font>'
        '<font><b/><sz val="10.5"/><name val="Microsoft YaHei UI"/></font>'
        "</fonts>"
        '<fills count="8">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDBEAFE"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF9C3"/><bgColor indexed="64"/></patternFill></fill>'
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
        '<cellXfs count="7">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="center" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFill="1" applyAlignment="1" applyBorder="1"><alignment vertical="top" wrapText="1"/></xf>'
        "</cellXfs>"
        "</styleSheet>"
    ).encode("utf-8")

    target_p = out_p
    for attempt in range(1, 20):
        try:
            with zipfile.ZipFile(target_p, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("[Content_Types].xml", ct_xml)
                zf.writestr("_rels/.rels", root_rels)
                zf.writestr("xl/workbook.xml", wb_xml)
                zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
                zf.writestr("xl/styles.xml", styles_xml)
                for idx, (_, sbytes) in enumerate(sheet_entries, start=1):
                    zf.writestr(f"xl/worksheets/sheet{idx}.xml", sbytes)
            return target_p
        except PermissionError:
            target_p = out_p.with_name(f"{out_p.stem}_新{attempt if attempt > 1 else ''}{out_p.suffix}")
    raise PermissionError(f"无法写入 Excel 文件（可能已在 Excel 中打开）：{out_p}")


# ---------------------------------------------------------------------------
# 4. Shared T2S-Aware Bilingual / Trilingual Library Index
# ---------------------------------------------------------------------------

def _build_cn_loose_t2s_with_map(raw_cn: str) -> Tuple[str, List[int]]:
    loose_chars: List[str] = []
    idx_map: List[int] = []
    conv_cn = t2s(raw_cn or "")
    for i, ch_s in enumerate(conv_cn):
        if re.match(r"[\u4e00-\u9fff\u3400-\u4dbfA-Za-z0-9]", ch_s):
            loose_chars.append(ch_s.lower())
            idx_map.append(i)
    return "".join(loose_chars), idx_map


def _parse_single_lib_docx_trilingual(task: Tuple[int, str, str]) -> List[Dict[str, Any]]:
    file_order, rel_posix, abs_path_str = task
    p = Path(abs_path_str)
    stem_disp = _quote_mod._clean_library_article_display_title(p.stem)
    is_vol3_part3 = bool(re.match(r"^3-\d+", p.name.strip()))
    main_vol_rx = re.compile(rf"^(?:{re.escape('话在肉身显现')}|第[一二三四五六七八九十]+卷|卷[一二三四五六七八九十]+)")
    try:
        with zipfile.ZipFile(abs_path_str, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
    except Exception:
        return []

    body = root.find("w:body", NS)
    if body is None:
        return []

    tbl_count = len(body.findall("w:tbl", NS))
    rows_out: List[Dict[str, Any]] = []
    pending_headings: List[str] = []
    section_topic_title = ""
    tbl_seq = 0

    for ch in body:
        loc = _local_name(ch.tag)
        if loc == "p":
            pt = "".join(t.text or "" for t in ch.findall(".//w:t", NS)).strip()
            if pt and len(pt) <= 200:
                pending_headings.append(pt)
                clean_pt = _quote_mod._clean_library_article_display_title(pt)
                if (
                    clean_pt
                    and re.search(r"[\u4e00-\u9fff]", clean_pt)
                    and not re.match(r"^选段\s*\d+$", clean_pt)
                    and not main_vol_rx.match(clean_pt)
                ):
                    section_topic_title = clean_pt
        elif loc == "tbl":
            trs = ch.findall("w:tr", NS)
            r0_cn = ""
            if trs:
                tcs0 = trs[0].findall("w:tc", NS)
                if tcs0:
                    r0_cn = _quote_mod._extract_cell_text_accepted(tcs0[0]).strip()

            if pending_headings and re.search(r"[\u4e00-\u9fff]", pending_headings[-1]):
                art_title = _quote_mod._clean_library_article_display_title(pending_headings[-1])
            elif (
                r0_cn
                and len(r0_cn) <= 90
                and "\n" not in r0_cn
                and "。" not in r0_cn
                and re.search(r"[\u4e00-\u9fff]", r0_cn)
            ):
                art_title = _quote_mod._clean_library_article_display_title(r0_cn)
            elif pending_headings:
                art_title = _quote_mod._clean_library_article_display_title(pending_headings[-1])
            else:
                art_title = stem_disp

            if re.match(r"^选段\s*\d+$", art_title) and section_topic_title and section_topic_title != art_title:
                art_title = f"{section_topic_title} · {art_title}"

            title_keys: Set[str] = set()
            extra_cands = [art_title, stem_disp, section_topic_title] + pending_headings[-2:]
            if is_vol3_part3:
                extra_cands.append("第三部分")
            for cand_t in extra_cands:
                if not cand_t:
                    continue
                nk = _quote_mod._norm_lib_title_key(t2s(cand_t))
                if nk:
                    title_keys.add(nk)
                for sub_t in re.split(r"[・·•>›/]+", cand_t):
                    snk = _quote_mod._norm_lib_title_key(t2s(sub_t))
                    if snk:
                        title_keys.add(snk)

            cur_art_title = art_title
            for r_idx, tr in enumerate(trs):
                tcs = tr.findall("w:tc", NS)
                if len(tcs) < 2:
                    continue
                cn_txt = _quote_mod._extract_cell_text_accepted(tcs[0])
                en_txt = _quote_mod._extract_cell_text_accepted(tcs[1])
                tgt_txt = _quote_mod._extract_cell_text_accepted(tcs[2]) if len(tcs) >= 3 else ""
                cn_loose, loose_map = _build_cn_loose_t2s_with_map(cn_txt)
                if not cn_loose:
                    continue

                if (
                    r_idx == 0
                    and len(trs) >= 2
                    and len(cn_txt.strip()) <= 90
                    and not any(p_ch in cn_txt for p_ch in "。？！；")
                    and _quote_mod._norm_lib_title_key(t2s(cn_txt)) in title_keys
                ):
                    continue

                if tbl_count == 1 and len(trs) > 40 and len(cn_txt.strip()) <= 50 and "。" not in cn_txt and "\n" not in cn_txt.strip():
                    if re.match(r"^(?:第[一二三四五六七八九十百\d]+篇|\d+(?:-\d+)*\s+\S+)", cn_txt.strip()):
                        cur_art_title = _quote_mod._clean_library_article_display_title(cn_txt.strip())

                row_title_keys = set(title_keys)
                rnk = _quote_mod._norm_lib_title_key(t2s(cur_art_title))
                if rnk:
                    row_title_keys.add(rnk)

                en_words_set = frozenset(
                    m.group(0).lower()
                    for m in _EN_WORD_RE.finditer(_FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", en_txt)))
                    if len(m.group(0)) >= 4
                )

                rows_out.append({
                    "para_key": f"{normalize_cn_t2s(cur_art_title)}::{normalize_cn_t2s(cn_txt)}",
                    "sort_key": (file_order, tbl_seq, r_idx),
                    "abs_path": abs_path_str,
                    "rel_path": rel_posix,
                    "tbl_idx": tbl_seq,
                    "row_idx": r_idx,
                    "article_title": cur_art_title or stem_disp,
                    "title_keys": frozenset(row_title_keys),
                    "cn_text": cn_txt,
                    "en_text": en_txt,
                    "target_text": tgt_txt,
                    "cn_t2s": t2s(cn_txt),
                    "cn_loose": cn_loose,
                    "loose_to_raw": loose_map,
                    "en_words_set": en_words_set,
                    "is_trilingual": len(tcs) >= 3 and bool(tgt_txt.strip()),
                })
            pending_headings = []
            tbl_seq += 1

    return rows_out


class TrilingualLibraryIndex:
    """Fast T2S-aware 4-gram + English-anchor index for 2-col CN-EN masters and 3-col trilingual libraries."""

    def __init__(self, rows: List[Dict[str, Any]], file_count: int):
        self.rows = rows
        self.file_count = file_count
        self.gram4_postings: Dict[str, List[int]] = {}
        self.en_word_postings: Dict[str, List[int]] = {}
        self.title_to_rows: Dict[str, List[int]] = {}
        self.has_trilingual = any(r.get("is_trilingual") for r in rows)

        for idx, r in enumerate(rows):
            for tk in r["title_keys"]:
                self.title_to_rows.setdefault(tk, []).append(idx)
            s = r["cn_loose"]
            n = len(s)
            if n >= 4:
                seen_g: Set[str] = set()
                step = 1 if n <= 120 else 2
                for pos in range(0, n - 3, step):
                    g = s[pos : pos + 4]
                    if g not in seen_g:
                        seen_g.add(g)
                        self.gram4_postings.setdefault(g, []).append(idx)
                last_g = s[n - 4 : n]
                if last_g not in seen_g:
                    self.gram4_postings.setdefault(last_g, []).append(idx)
            for ew in r.get("en_words_set", ()):
                self.en_word_postings.setdefault(ew, []).append(idx)

    def retrieve_candidates(
        self,
        query_cn: str,
        en_query: str = "",
        citation_hint: str = "",
        top_k: int = 36,
    ) -> List[Dict[str, Any]]:
        q_loose = normalize_cn_loose_t2s(query_cn)
        cand_scores: Dict[int, float] = {}

        if len(q_loose) >= 4:
            q_grams = {q_loose[i : i + 4] for i in range(len(q_loose) - 3)}
            for g in q_grams:
                plist = self.gram4_postings.get(g)
                if plist:
                    for r_i in plist:
                        cand_scores[r_i] = cand_scores.get(r_i, 0.0) + 1.0

        hint_key = _quote_mod._norm_lib_title_key(t2s(citation_hint)) if citation_hint else ""
        if hint_key:
            for tk, r_list in self.title_to_rows.items():
                if hint_key == tk or (len(hint_key) >= 3 and (hint_key in tk or tk in hint_key)):
                    for r_i in r_list:
                        cand_scores[r_i] = cand_scores.get(r_i, 0.0) + 6.0

        # English anchor supplement / fallback
        if en_query:
            en_clean = _FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", en_query.lower()))
            q_en_words = [m.group(0) for m in _EN_WORD_RE.finditer(en_clean) if len(m.group(0)) >= 4]
            if q_en_words:
                en_hits: Dict[int, int] = {}
                for ew in set(q_en_words):
                    for r_i in self.en_word_postings.get(ew, ()):
                        en_hits[r_i] = en_hits.get(r_i, 0) + 1
                if en_hits:
                    top_en = sorted(en_hits.items(), key=lambda kv: kv[1], reverse=True)[:15]
                    for r_i, cnt in top_en:
                        cand_scores[r_i] = cand_scores.get(r_i, 0.0) + (cnt / max(1, len(set(q_en_words)))) * 8.0

        if not cand_scores:
            if len(q_loose) >= 2:
                return [r for r in self.rows if q_loose in r["cn_loose"]][:top_k]
            return []

        ranked = sorted(cand_scores.items(), key=lambda kv: kv[1], reverse=True)[:top_k]
        return [self.rows[r_i] for r_i, _ in ranked]


def load_trilingual_library_index(
    lib_path: Union[str, Path],
    log_fn: Optional[Callable[[str], None]] = None,
) -> TrilingualLibraryIndex:
    t0 = time.perf_counter()
    lib_p = Path(lib_path).resolve()
    if not lib_p.exists():
        raise FileNotFoundError(f"找不到总库路径：{lib_p}")

    files_meta: List[Tuple[str, str, int, int]] = []
    if lib_p.is_file():
        st = lib_p.stat()
        files_meta.append((lib_p.name, str(lib_p), st.st_mtime_ns, st.st_size))
    else:
        for root_d, dirnames, filenames in os.walk(lib_p):
            dirnames[:] = [
                d for d in sorted(dirnames)
                if not d.startswith(".") and not any(k in d.lower() for k in ("output", "temp", "初筛", *['讲道稿排查神话', '神话摘取', '排查神话']))
            ]
            for fn in sorted(filenames):
                if not fn.lower().endswith(".docx") or _quote_mod._is_generated_quote_artifact(fn):
                    continue
                fp = Path(root_d) / fn
                try:
                    st = fp.stat()
                except OSError:
                    continue
                rel = fp.relative_to(lib_p).as_posix()
                files_meta.append((rel, str(fp.resolve()), st.st_mtime_ns, st.st_size))

    def _nat_key(item: Tuple[str, str, int, int]) -> List[Any]:
        return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", item[0])]

    files_meta.sort(key=_nat_key)
    sig = tuple((rel, mt, sz) for rel, _, mt, sz in files_meta)
    cache_key = os.path.normcase(str(lib_p))

    with _LIB_CACHE_LOCK:
        cached = _TRI_INDEX_CACHE.get(cache_key)
        if cached is not None and cached[0] == sig:
            if log_fn:
                log_fn(
                    f"📚 总库索引命中内存缓存：{cached[1].file_count} 份文档、"
                    f"{len(cached[1].rows)} 个段落（0.00s）"
                )
            return cached[1]

        tasks = [(i, rel, abs_s) for i, (rel, abs_s, _, _) in enumerate(files_meta)]
        all_rows: List[Dict[str, Any]] = []
        if tasks:
            workers = max(1, min(8, len(tasks)))
            if workers == 1:
                parsed = [_parse_single_lib_docx_trilingual(tasks[0])]
            else:
                with ThreadPoolExecutor(max_workers=workers) as ex:
                    parsed = list(ex.map(_parse_single_lib_docx_trilingual, tasks))
            for r_sub in parsed:
                all_rows.extend(r_sub)

        idx_obj = TrilingualLibraryIndex(all_rows, len(files_meta))
        _TRI_INDEX_CACHE[cache_key] = (sig, idx_obj)
        if log_fn:
            log_fn(
                f"📚 总库索引加载完成：{len(files_meta)} 份文档、{len(all_rows)} 个段落"
                f"（耗时 {time.perf_counter() - t0:.2f}s）"
            )
        return idx_obj


def _locate_zh_span_t2s(
    row: Dict[str, Any],
    zh_segment: str,
) -> Optional[Tuple[Tuple[int, int], float]]:
    """Locate `[raw_start, raw_end)` in `row['cn_text']` for `zh_segment` (T2S-normalized)."""
    q_loose = normalize_cn_loose_t2s(zh_segment)
    if len(q_loose) < 3:
        return None
    lib_loose = row["cn_loose"]
    lmap = row["loose_to_raw"]
    raw_cn = row["cn_text"]
    if not lib_loose:
        return None

    # 1. Exact substring in loose T2S
    pos = lib_loose.find(q_loose)
    if pos != -1:
        rs = lmap[pos]
        re_idx = lmap[pos + len(q_loose) - 1] + 1
        rs, re_idx = _quote_mod._expand_span_terminal_punct(raw_cn, rs, re_idx)
        return (rs, re_idx), 1.0

    # 2. Sliding SequenceMatcher over loose T2S
    m_len = len(q_loose)
    n_len = len(lib_loose)
    win = min(n_len, max(m_len + 16, int(m_len * 1.35)))
    step = max(1, m_len // 5)
    offsets = list(range(0, max(1, n_len - win + 1), step))
    if n_len > win and (n_len - win) not in offsets:
        offsets.append(n_len - win)

    best_score = 0.0
    best_span_loose: Optional[Tuple[int, int]] = None
    for w0 in offsets:
        sub = lib_loose[w0 : w0 + win]
        sm = difflib.SequenceMatcher(None, q_loose, sub, autojunk=False)
        blocks = [b for b in sm.get_matching_blocks() if b.size >= 2]
        if not blocks:
            continue
        # Prune accidental tiny edge fragments separated by wide gaps
        while len(blocks) >= 2 and blocks[0].size <= 3 and (blocks[1].b - (blocks[0].b + blocks[0].size)) > 20:
            blocks.pop(0)
        while len(blocks) >= 2 and blocks[-1].size <= 3 and (blocks[-1].b - (blocks[-2].b + blocks[-2].size)) > 20:
            blocks.pop()
        matched = sum(b.size for b in blocks)
        recall = matched / max(1, m_len)
        span_len = max(1, (blocks[-1].b + blocks[-1].size) - blocks[0].b)
        f1 = (2.0 * matched) / (m_len + span_len)
        sc = 0.55 * recall + 0.45 * f1
        if sc > best_score:
            best_score = sc
            best_span_loose = (w0 + blocks[0].b, w0 + blocks[-1].b + blocks[-1].size)

    if best_span_loose is None or best_score < 0.52:
        return None
    ls, le = best_span_loose
    rs = lmap[max(0, min(len(lmap) - 1, ls))]
    re_idx = lmap[max(0, min(len(lmap) - 1, le - 1))] + 1
    rs, re_idx = _quote_mod._expand_span_terminal_punct(raw_cn, rs, re_idx)
    return (rs, re_idx), best_score


def match_block_to_library(
    zh_text: str,
    en_text: str,
    citation_hint: str,
    lib_idx: TrilingualLibraryIndex,
) -> Optional[Dict[str, Any]]:
    """
    Match a script quote block `(zh_text, en_text, citation_hint)` against `lib_idx`,
    supporting T2S Chinese, internal ellipsis `……` split spans, and English-anchor fallback.
    """
    clean_zh = _CITATION_TAIL_RE.sub("", t2s(zh_text or "")).strip()
    clean_zh = _INTRODUCER_CN_RE.sub("", clean_zh).strip().strip(_OUTER_QUOTE_CHARS).strip()
    clean_en = _CITATION_TAIL_RE.sub("", en_text or "").strip()
    clean_en = _INTRODUCER_EN_RE.sub("", clean_en).strip().strip(_OUTER_QUOTE_CHARS).strip()

    if not clean_zh and not clean_en:
        return None

    cands = lib_idx.retrieve_candidates(clean_zh, en_query=clean_en, citation_hint=citation_hint, top_k=36)
    if not cands:
        return None

    hint_key = _quote_mod._norm_lib_title_key(t2s(citation_hint)) if citation_hint else ""
    segs_zh = [s.strip().strip(_OUTER_QUOTE_CHARS).strip() for s in _ELLIPSIS_RE.split(clean_zh) if len(normalize_cn_loose_t2s(s)) >= 4]
    if not segs_zh and clean_zh:
        segs_zh = [clean_zh]

    segs_en = [s.strip().strip(_OUTER_QUOTE_CHARS).strip() for s in _ELLIPSIS_RE.split(clean_en) if s.strip()]
    if not segs_en and clean_en:
        segs_en = [clean_en]

    best_res: Optional[Dict[str, Any]] = None
    best_total_score = -1.0

    for cand in cands:
        zh_spans: List[Tuple[int, int]] = []
        seg_scores: List[float] = []
        for sz in segs_zh:
            loc = _locate_zh_span_t2s(cand, sz)
            if loc is not None:
                zh_spans.append(loc[0])
                seg_scores.append(loc[1])

        cn_sim = (sum(seg_scores) / len(segs_zh)) if segs_zh and seg_scores else 0.0
        en_ov = _quote_mod._en_lexical_overlap(clean_en, cand["en_text"]) if clean_en else 0.0

        # Accept strong Chinese match, OR strong English sequence+lexical anchor fallback
        if cn_sim < 0.50:
            if en_ov < 0.72 or not clean_en:
                continue
            q_en_w = [t[2] for t in _tokenize_unicode_spans(_FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", clean_en)))]
            c_en_w = [t[2] for t in _tokenize_unicode_spans(_FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", cand["en_text"])))]
            if len(q_en_w) < 8 or not c_en_w:
                continue
            sm_en = difflib.SequenceMatcher(None, q_en_w, c_en_w, autojunk=False)
            en_blocks = [b for b in sm_en.get_matching_blocks() if b.size >= 2]
            en_seq_rec = sum(b.size for b in en_blocks) / max(1, len(q_en_w))
            if en_seq_rec < 0.58:
                continue

        title_bonus = 0.0
        if hint_key:
            if hint_key in cand["title_keys"]:
                title_bonus = 0.25
            elif any(len(hint_key) >= 3 and (hint_key in tk or tk in hint_key) for tk in cand["title_keys"]):
                title_bonus = 0.14

        total_score = cn_sim * 0.68 + en_ov * 0.28 + title_bonus
        if total_score > best_total_score:
            best_total_score = total_score

            # Compute used spans for Chinese and English
            if not zh_spans:
                # English-anchor fallback: map proportionally from English span
                en_sp_fb = _quote_mod.locate_en_used_span(
                    cand["en_text"],
                    clean_en,
                    (0, len(cand["cn_text"])),
                    len(cand["cn_text"]),
                    cand["cn_text"],
                )
                n_en_lib = max(1, len(cand["en_text"]))
                n_cn_lib = len(cand["cn_text"])
                r0 = en_sp_fb[0] / n_en_lib
                r1 = en_sp_fb[1] / n_en_lib
                zh_spans = [(max(0, int(round(r0 * n_cn_lib))), min(n_cn_lib, max(1, int(round(r1 * n_cn_lib)))))]

            en_spans: List[Tuple[int, int]] = []
            if len(zh_spans) > 1 and len(segs_en) == len(zh_spans):
                for zs, se in zip(zh_spans, segs_en):
                    es = _quote_mod.locate_en_used_span(
                        cand["en_text"], se, zs, len(cand["cn_text"]), cand["cn_text"]
                    )
                    en_spans.append(es)
            elif len(zh_spans) > 1:
                for zs in zh_spans:
                    es = _quote_mod.locate_en_used_span(
                        cand["en_text"], clean_en, zs, len(cand["cn_text"]), cand["cn_text"]
                    )
                    en_spans.append(es)
            else:
                es = _quote_mod.locate_en_used_span(
                    cand["en_text"], clean_en, zh_spans[0], len(cand["cn_text"]), cand["cn_text"]
                )
                en_spans.append(es)

            merged_zh = _quote_mod._merge_intervals(zh_spans)
            merged_en = _quote_mod._merge_intervals(en_spans)
            best_res = {
                "row": cand,
                "zh_spans": merged_zh,
                "en_spans": merged_en,
                "cn_sim": round(cn_sim, 4),
                "en_overlap": round(en_ov, 4),
                "score": round(total_score, 4),
                "matched_via": "english_fallback" if cn_sim < 0.50 else "chinese_t2s",
            }

    return best_res


def _build_subblock_from_rows(
    parent_blk: Dict[str, Any],
    sub_rows: List[Dict[str, Any]],
    use_adaptation_fallback: bool = True,
) -> Dict[str, Any]:
    merged_cn_raw = _merge_block_lines_cn([r["cn"] for r in sub_rows])
    merged_cn_t2s = _CITATION_TAIL_RE.sub("", t2s(merged_cn_raw)).strip()
    merged_en = _CITATION_TAIL_RE.sub("", _merge_block_lines_space([r["en"] for r in sub_rows])).strip()
    merged_tgt = _merge_block_lines_space(
        [((r["adaptation"] or r["target"]) if use_adaptation_fallback else r["target"]) for r in sub_rows]
    ).strip()
    l0 = sub_rows[0]["line"] or sub_rows[0]["in_time"]
    l1 = sub_rows[-1]["line"] or sub_rows[-1]["out_time"]
    return {
        "block_index": parent_blk.get("block_index", 1),
        "rows": sub_rows,
        "citation_rows": parent_blk.get("citation_rows") or [],
        "citation_hint": parent_blk.get("citation_hint", ""),
        "line_range": f"{l0}-{l1}" if l0 != l1 else l0,
        "time_range": f"{sub_rows[0]['in_time']} ~ {sub_rows[-1]['out_time']}".strip(" ~"),
        "merged_cn_raw": merged_cn_raw,
        "merged_cn_t2s": merged_cn_t2s,
        "merged_en": merged_en,
        "merged_target": merged_tgt,
    }


def _row_belongs_to_cand_loose(row_cn: str, cand_loose: str) -> bool:
    clean_r = _CITATION_TAIL_RE.sub("", t2s(row_cn or "")).strip()
    clean_r = _INTRODUCER_CN_RE.sub("", clean_r).strip().strip(_OUTER_QUOTE_CHARS).strip()
    rl = normalize_cn_loose_t2s(clean_r)
    if len(rl) < 4:
        return True
    if rl in cand_loose:
        return True
    sm = difflib.SequenceMatcher(None, rl, cand_loose, autojunk=False)
    matched = sum(b.size for b in sm.get_matching_blocks() if b.size >= 3)
    return (matched / max(1, len(rl))) >= 0.62


def match_block_to_library_multi(
    blk: Dict[str, Any],
    lib_idx: TrilingualLibraryIndex,
    use_adaptation_fallback: bool = True,
    _depth: int = 0,
) -> List[Tuple[Dict[str, Any], Optional[Dict[str, Any]]]]:
    """
    Match `blk` against `lib_idx`, automatically splitting contiguous quotes that cross
    2 or more consecutive library paragraphs (e.g., Lines 1929-1973 spanning two adjacent paragraphs).
    Returns ordered list of `(sub_blk, match_res_or_None)`.
    """
    m_res = match_block_to_library(
        zh_text=blk["merged_cn_t2s"],
        en_text=blk.get("merged_en", ""),
        citation_hint=blk.get("citation_hint", ""),
        lib_idx=lib_idx,
    )
    if m_res is None or _depth >= 5:
        return [(blk, m_res)]

    cand = m_res["row"]
    cand_loose = cand["cn_loose"]
    rows = blk.get("rows") or []

    # Case 1: Row-based Excel/Google Sheet block
    if len(rows) >= 2:
        in_flags = [_row_belongs_to_cand_loose(r.get("cn", ""), cand_loose) for r in rows]
        true_indices = [i for i, flg in enumerate(in_flags) if flg]
        if true_indices:
            first_in = true_indices[0]
            last_in = true_indices[-1]
            lead_rows = rows[:first_in]
            mid_rows = rows[first_in : last_in + 1]
            tail_rows = rows[last_in + 1 :]
            lead_loose = normalize_cn_loose_t2s("".join(r.get("cn", "") for r in lead_rows))
            tail_loose = normalize_cn_loose_t2s("".join(r.get("cn", "") for r in tail_rows))
            has_lead = len(lead_loose) >= 8
            has_tail = len(tail_loose) >= 8
            if (has_lead or has_tail) and len(mid_rows) < len(rows):
                out_pairs: List[Tuple[Dict[str, Any], Optional[Dict[str, Any]]]] = []
                if has_lead:
                    sub_lead = _build_subblock_from_rows(blk, lead_rows, use_adaptation_fallback=use_adaptation_fallback)
                    out_pairs.extend(
                        match_block_to_library_multi(
                            sub_lead, lib_idx, use_adaptation_fallback=use_adaptation_fallback, _depth=_depth + 1
                        )
                    )
                else:
                    mid_rows = lead_rows + mid_rows
                if not has_tail:
                    mid_rows = mid_rows + tail_rows
                sub_mid = _build_subblock_from_rows(blk, mid_rows, use_adaptation_fallback=use_adaptation_fallback)
                mid_match = match_block_to_library(
                    zh_text=sub_mid["merged_cn_t2s"],
                    en_text=sub_mid.get("merged_en", ""),
                    citation_hint=sub_mid.get("citation_hint", "") or cand.get("article_title", ""),
                    lib_idx=lib_idx,
                )
                out_pairs.append((sub_mid, mid_match or m_res))
                if has_tail:
                    sub_tail = _build_subblock_from_rows(blk, tail_rows, use_adaptation_fallback=use_adaptation_fallback)
                    if not sub_tail.get("citation_hint"):
                        sub_tail["citation_hint"] = cand.get("article_title", "")
                    out_pairs.extend(
                        match_block_to_library_multi(
                            sub_tail, lib_idx, use_adaptation_fallback=use_adaptation_fallback, _depth=_depth + 1
                        )
                    )
                return out_pairs

    # Case 2: Word .docx block (no per-line `rows`) spanning multiple library paragraphs
    if not rows and m_res["cn_sim"] < 0.94:
        sents = _split_sentences_keep_raw(blk["merged_cn_t2s"])
        if len(sents) >= 2:
            s_flags = [_row_belongs_to_cand_loose(s, cand_loose) for s in sents]
            t_idxs = [i for i, flg in enumerate(s_flags) if flg]
            if t_idxs:
                f_i, l_i = t_idxs[0], t_idxs[-1]
                lead_s = "".join(sents[:f_i]).strip()
                mid_s = "".join(sents[f_i : l_i + 1]).strip()
                tail_s = "".join(sents[l_i + 1 :]).strip()
                has_l = len(normalize_cn_loose_t2s(lead_s)) >= 8
                has_t = len(normalize_cn_loose_t2s(tail_s)) >= 8
                if (has_l or has_t) and mid_s:
                    out_doc: List[Tuple[Dict[str, Any], Optional[Dict[str, Any]]]] = []
                    if has_l:
                        b_l = dict(blk, merged_cn_raw=lead_s, merged_cn_t2s=lead_s, merged_en="")
                        out_doc.extend(match_block_to_library_multi(b_l, lib_idx, _depth=_depth + 1))
                    else:
                        mid_s = lead_s + mid_s
                    if not has_t:
                        mid_s = mid_s + tail_s
                    b_m = dict(blk, merged_cn_raw=mid_s, merged_cn_t2s=mid_s)
                    mm = match_block_to_library(mid_s, blk.get("merged_en", ""), blk.get("citation_hint", ""), lib_idx)
                    out_doc.append((b_m, mm or m_res))
                    if has_t:
                        b_t = dict(
                            blk,
                            merged_cn_raw=tail_s,
                            merged_cn_t2s=tail_s,
                            merged_en="",
                            citation_hint=blk.get("citation_hint") or cand.get("article_title", ""),
                        )
                        out_doc.extend(match_block_to_library_multi(b_t, lib_idx, _depth=_depth + 1))
                    return out_doc

    return [(blk, m_res)]


# ---------------------------------------------------------------------------
# 5. Movie Script Extraction & Cross-Referencing
# ---------------------------------------------------------------------------

def _is_citation_only_row(cn_txt: str, en_txt: str, char_txt: str) -> bool:
    cn_s = t2s((cn_txt or "").strip())
    en_s = (en_txt or "").strip()
    ch_s = (char_txt or "").strip().lower()
    if _PURE_CITATION_LINE_RE.match(cn_s) or (not cn_s and _PURE_CITATION_LINE_RE.match(en_s)):
        return True
    if ch_s == "subtitle" and ("摘自" in cn_s or "excerpted" in en_s.lower() or "《话" in cn_s or 'the word' in en_s.lower()):
        return True
    return False


_GENERIC_PRIMARY_FILTER_LABELS = frozenset(["god's word", "god's words", 'gods word', 'gods words', '神话', '神话语', '神的话'])


def _is_non_primary_filter_value(flt_t2s: str, cn_t2s: str = "") -> bool:
    flt_low = (flt_t2s or "").strip().lower()
    if not flt_low:
        return False
    if any(k in flt_low for k in _NON_PRIMARY_FILTER_KEYWORDS):
        return True
    if "诗歌" in flt_low and ('神话诗歌' not in flt_low or "。" not in (cn_t2s or "")):
        return True
    if '经文' in flt_low and '神话' not in flt_low:
        return True
    return False


def _extract_citation_hint_from_text(cn_txt: str, en_txt: str = "", filter_val: str = "") -> str:
    if filter_val:
        f_clean = t2s(filter_val).strip()
        if not _is_non_primary_filter_value(f_clean, t2s(cn_txt or "")):
            first_ln = f_clean.splitlines()[0].strip()
            if first_ln and first_ln.lower() not in _GENERIC_PRIMARY_FILTER_LABELS:
                return first_ln
    m = _BOOK_CIT_EXTRACT_RE.search(t2s(cn_txt or ""))
    if m:
        inner = m.group(1).strip()
        if inner not in ('话在肉身显现', '话・卷一 神的显现与作工'):
            return inner
    return ""


def _build_script_crossref_indices(
    wb: Dict[str, Any],
    preferred_sheet_name: str = "",
    col_overrides: Optional[Dict[str, str]] = None,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any], str]:
    """
    Parse `Script` sheet (including explicit `preferred_sheet_name` from Google Sheets `gid`,
    variants like `Script（副本）`, `Script (Copy)`, `剧本`, or any main script worksheet)
    and build lookup indices by timecode, line, and T2S Chinese.
    """
    script_sh = None
    pref_low = (preferred_sheet_name or "").strip().lower()
    extract_pref_toks = tuple(['gods word', "god's word", 'bible verse', '圣经经文', '神话选段'])
    extract_excl_toks = tuple(['god', '神话', 'bible', '经文', 'hymn', '诗歌'])
    if pref_low and pref_low in wb["sheets_by_name"]:
        cand_sh = wb["sheets_by_name"][pref_low]
        if not any(x in pref_low for x in extract_pref_toks):
            script_sh = cand_sh

    # 1. Exact "script" match first
    if script_sh is None:
        for nm_low, sh in wb["sheets_by_name"].items():
            if nm_low == "script":
                script_sh = sh
                break
    # 2. Prefix / substring match (e.g. `Script（副本）`, `Script_1`, `剧本`) excluding dedicated extract tabs
    if script_sh is None:
        for nm_low, sh in wb["sheets_by_name"].items():
            nm_t2s = t2s(nm_low)
            if any(x in nm_t2s for x in extract_excl_toks):
                continue
            if "script" in nm_t2s or "剧本" in nm_t2s or "分行" in nm_t2s:
                script_sh = sh
                break
    # 3. Structural fallback: pick any sheet whose top rows match script columns (`cn` + `in_time`/`line`/`character`)
    if script_sh is None:
        for sh in wb.get("sheets") or []:
            nm_low = t2s(str(sh.get("name") or "").strip().lower())
            if any(x in nm_low for x in extract_excl_toks):
                continue
            h_i, c_m = detect_script_columns(sh.get("rows") or [], col_overrides=col_overrides)
            if "cn" in c_m and any(k in c_m for k in ("in_time", "line", "character")):
                script_sh = sh
                break
    if script_sh is None:
        return [], {"by_time": {}, "by_in_time": {}, "by_line": {}, "by_cn": {}}, ""

    rows = script_sh["rows"]
    hdr_idx, col_map = detect_script_columns(rows, col_overrides=col_overrides, log_fn=log_fn)
    start_idx = hdr_idx + 1 if hdr_idx >= 0 else 0

    def _get(row: Sequence[Dict[str, Any]], key: str) -> str:
        ci = col_map.get(key)
        if ci is None or ci >= len(row):
            return ""
        return str(row[ci].get("value", "") or "").strip()

    def _is_bold(row: Sequence[Dict[str, Any]], key: str) -> bool:
        ci = col_map.get(key)
        if ci is None or ci >= len(row):
            return False
        return bool(row[ci].get("is_bold", False))

    script_rows: List[Dict[str, Any]] = []
    by_time: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    by_in_time: Dict[str, List[Dict[str, Any]]] = {}
    by_line: Dict[str, List[Dict[str, Any]]] = {}
    by_cn: Dict[str, List[Dict[str, Any]]] = {}

    for r_idx in range(start_idx, len(rows)):
        raw_r = rows[r_idx]
        if not raw_r or not any(str(c.get("value", "") or "").strip() for c in raw_r):
            continue
        line_s = _get(raw_r, "line")
        if line_s.endswith(".0") and line_s[:-2].isdigit():
            line_s = line_s[:-2]
        in_t = _get(raw_r, "in_time")
        out_t = _get(raw_r, "out_time")
        cn = _get(raw_r, "cn")
        en = _get(raw_r, "en")
        tgt = _get(raw_r, "target")
        adapt = _get(raw_r, "adaptation")
        flt = _get(raw_r, "filter")
        char_s = _get(raw_r, "character")
        notes = _get(raw_r, "notes")
        cn_loose = normalize_cn_loose_t2s(cn)

        rec = {
            "row_idx": r_idx,
            "line": line_s,
            "in_time": in_t,
            "out_time": out_t,
            "character": char_s,
            "cn": cn,
            "cn_t2s": t2s(cn),
            "cn_loose": cn_loose,
            "en": en,
            "target": tgt,
            "adaptation": adapt,
            "filter": flt,
            "notes": notes,
            "cn_bold": _is_bold(raw_r, "cn"),
            "en_bold": _is_bold(raw_r, "en"),
        }
        script_rows.append(rec)
        if in_t and out_t:
            by_time.setdefault((in_t, out_t), []).append(rec)
        if in_t:
            by_in_time.setdefault(in_t, []).append(rec)
        if line_s:
            by_line.setdefault(line_s, []).append(rec)
        if cn_loose:
            by_cn.setdefault(cn_loose, []).append(rec)

    return script_rows, {
        "by_time": by_time,
        "by_in_time": by_in_time,
        "by_line": by_line,
        "by_cn": by_cn,
    }, str(script_sh.get("name") or "Script")


def _crossref_row_with_script(
    line_s: str,
    in_t: str,
    out_t: str,
    cn_s: str,
    indices: Dict[str, Any],
) -> Optional[Dict[str, Any]]:
    q_loose = normalize_cn_loose_t2s(cn_s)

    def _pick_best(cands: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
        if not cands:
            return None
        if len(cands) == 1:
            return cands[0]
        if q_loose:
            for c in cands:
                if c["cn_loose"] == q_loose:
                    return c
            return max(
                cands,
                key=lambda c: difflib.SequenceMatcher(None, q_loose, c["cn_loose"], autojunk=False).ratio(),
            )
        return cands[0]

    if in_t and out_t:
        hit = _pick_best(indices["by_time"].get((in_t, out_t), []))
        if hit is not None:
            return hit
    if in_t:
        hit = _pick_best(indices["by_in_time"].get(in_t, []))
        if hit is not None and (not q_loose or difflib.SequenceMatcher(None, q_loose, hit["cn_loose"]).ratio() >= 0.45):
            return hit
    if line_s:
        hit = _pick_best(indices["by_line"].get(line_s, []))
        if hit is not None and (not q_loose or difflib.SequenceMatcher(None, q_loose, hit["cn_loose"]).ratio() >= 0.65):
            return hit
    if q_loose and q_loose in indices["by_cn"]:
        return indices["by_cn"][q_loose][0]
    return None


def _is_book_title_dialogue_only(rows_in_block: Sequence[Dict[str, Any]]) -> bool:
    """Detect single-line dialogue mentioning the primary book title rather than quoting content."""
    if len(rows_in_block) != 1:
        return False
    r = rows_in_block[0]
    flt = t2s(r.get("filter", "")).strip()
    if "书名" in flt:
        return True
    cn = t2s(r.get("cn", "")).strip()
    main_bk = '《话在肉身显现》'
    if main_bk in cn and "摘自" not in cn and not re.search(r"^[「“]", cn):
        return True
    if main_bk in cn and "这本书" in cn and "摘自" not in cn:
        return True
    return False


def _merge_block_lines_cn(lines: Sequence[str]) -> str:
    out_parts: List[str] = []
    for ln in lines:
        s = (ln or "").strip()
        if not s:
            continue
        if out_parts and out_parts[-1][-1].isascii() and out_parts[-1][-1].isalnum() and s[0].isascii() and s[0].isalnum():
            out_parts.append(" " + s)
        else:
            out_parts.append(s)
    return "".join(out_parts)


def _merge_block_lines_space(lines: Sequence[str]) -> str:
    parts = [re.sub(r"\s+", " ", (ln or "").strip()) for ln in lines if (ln or "").strip()]
    return " ".join(parts)


def extract_script_quote_blocks(
    xlsx_path: Union[str, Path],
    skip_book_mention_dialogue: bool = True,
    preferred_sheet_name: str = "",
    col_overrides: Optional[Dict[str, str]] = None,
    use_adaptation_fallback: bool = True,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """
    Extract primary quote blocks from dedicated quote extract sheet (cross-referenced with `Script`),
    or directly from `Script` via `筛选列` / bold / citation attribution when dedicated sheet is missing.
    """
    wb = read_xlsx_workbook(xlsx_path, include_hidden=False)
    script_rows, script_indices, script_sh_name = _build_script_crossref_indices(
        wb, preferred_sheet_name=preferred_sheet_name, col_overrides=col_overrides, log_fn=log_fn
    )

    gw_sheet = None
    pref_low = (preferred_sheet_name or "").strip().lower()
    if pref_low and pref_low in wb["sheets_by_name"] and any(
        k in t2s(pref_low) for k in ['gods word', "god's word", '神话']
    ):
        gw_sheet = wb["sheets_by_name"][pref_low]
    if gw_sheet is None:
        for cand_nm in ['gods words', 'gods word', "god's words", "god's word", '神话', '神話']:
            if cand_nm.lower() in wb["sheets_by_name"]:
                gw_sheet = wb["sheets_by_name"][cand_nm.lower()]
                break
    if gw_sheet is None:
        for nm_low, sh in wb["sheets_by_name"].items():
            if any(k in t2s(nm_low) for k in ['gods word', "god's word", '神话选段']):
                gw_sheet = sh
                break

    # If user explicitly linked a partial revision tab (e.g. `(Line 1430-end)新增改点...`) that is NOT the main `Script`
    # and carries its own rows, avoid pulling out-of-range rows from a full-script extract tab.
    if (
        gw_sheet is not None
        and pref_low
        and script_sh_name.strip().lower() == pref_low
        and pref_low != "script"
        and not pref_low.startswith("script")
        and any(r.get("filter") or r.get("cn_bold") or r.get("en_bold") for r in script_rows)
    ):
        gw_sheet = None

    raw_blocks: List[List[Dict[str, Any]]] = []
    source_sheet_name = ""

    if gw_sheet is not None:
        source_sheet_name = gw_sheet["name"]
        rows = gw_sheet["rows"]
        hdr_idx, col_map = detect_script_columns(rows)
        if not col_map:
            col_map = {"line": 0, "in_time": 1, "out_time": 2, "character": 3, "cn": 4, "en": 5, "target": 6}
        start_idx = hdr_idx + 1 if hdr_idx >= 0 else 0

        cur_blk: List[Dict[str, Any]] = []
        for r_i in range(start_idx, len(rows)):
            raw_r = rows[r_i]
            if not raw_r or not any(str(c.get("value", "") or "").strip() for c in raw_r):
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue

            def _gv(k: str) -> str:
                ci = col_map.get(k)
                return str(raw_r[ci].get("value", "") or "").strip() if (ci is not None and ci < len(raw_r)) else ""

            line_s = _gv("line")
            if line_s.endswith(".0") and line_s[:-2].isdigit():
                line_s = line_s[:-2]
            in_t = _gv("in_time")
            out_t = _gv("out_time")
            char_s = _gv("character")
            cn_s = _gv("cn")
            en_s = _gv("en")
            tgt_s = _gv("target")

            # Skip summary/header banner rows
            if not line_s and not _TIMECODE_RE.match(in_t) and not cn_s:
                continue
            dur_tok = '神话时长'
            if dur_tok in en_s or dur_tok in cn_s:
                continue

            xref = _crossref_row_with_script(line_s, in_t, out_t, cn_s, script_indices)
            eff_line = xref["line"] if (xref and xref.get("line")) else line_s
            eff_cn = xref["cn"] if (xref and xref.get("cn")) else cn_s
            eff_en = xref["en"] if (xref and xref.get("en")) else en_s
            eff_tgt = xref["target"] if (xref and xref.get("target")) else tgt_s
            eff_adapt = xref.get("adaptation", "") if xref else ""
            eff_flt = xref.get("filter", "") if xref else ""
            eff_char = char_s or (xref.get("character", "") if xref else "")

            row_obj = {
                "line": eff_line or line_s,
                "gw_line": line_s,
                "in_time": in_t or (xref.get("in_time", "") if xref else ""),
                "out_time": out_t or (xref.get("out_time", "") if xref else ""),
                "character": eff_char,
                "cn": eff_cn,
                "cn_t2s": t2s(eff_cn),
                "en": eff_en,
                "target": eff_tgt,
                "adaptation": eff_adapt,
                "filter": eff_flt,
                "is_citation": _is_citation_only_row(eff_cn, eff_en, eff_char),
            }

            # Split contiguous blocks if previous ended with closing quote + citation, or next starts new quote after closing quote
            if cur_blk:
                prev = cur_blk[-1]
                prev_cn_clean = t2s(prev["cn"]).strip()
                cur_cn_clean = t2s(row_obj["cn"]).strip()
                prev_closed = prev["is_citation"] or prev_cn_clean.endswith(("」", "”", "）", ")")) and (
                    "摘自" in prev_cn_clean or "《话" in prev_cn_clean
                )
                if prev_closed and not row_obj["is_citation"]:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                elif (
                    not row_obj["is_citation"]
                    and prev_cn_clean.endswith(("」", "”"))
                    and cur_cn_clean.startswith(("「", "“"))
                ):
                    raw_blocks.append(cur_blk)
                    cur_blk = []

            cur_blk.append(row_obj)
            if row_obj["is_citation"]:
                raw_blocks.append(cur_blk)
                cur_blk = []

        if cur_blk:
            raw_blocks.append(cur_blk)

    # Fallback to Script sheet scan if dedicated extract sheet is missing or empty
    if not raw_blocks and script_rows:
        source_sheet_name = script_sh_name or "Script"
        cur_blk = []
        for idx_sr, sr in enumerate(script_rows):
            flt = t2s(sr.get("filter", "")).strip()
            cn_t = sr.get("cn_t2s", "").strip()
            en_s = sr.get("en", "").strip()
            char_low = (sr.get("character") or "").strip().lower()
            is_cit_row = _is_citation_only_row(sr["cn"], sr["en"], sr["character"])

            # Skip non-speech bold movie titles & chapter captions (`Title`, `Caption` without sentence punctuation)
            if char_low in ("title", "caption") and not is_cit_row:
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue

            # Skip bold classic verses immediately followed by a chapter:verse reference row
            if not flt and not is_cit_row:
                is_classic_quote = False
                for look_ahead in range(idx_sr + 1, min(len(script_rows), idx_sr + 4)):
                    nxt_sr = script_rows[look_ahead]
                    nxt_cn = (nxt_sr.get("cn_t2s") or "").strip()
                    nxt_en = (nxt_sr.get("en") or "").strip()
                    nxt_ch = (nxt_sr.get("character") or "").strip().lower()
                    if nxt_ch == "subtitle" and re.search(r"[:：]\s*\d+", nxt_cn + " " + nxt_en) and "《话" not in nxt_cn:
                        is_classic_quote = True
                        break
                    if not (nxt_sr.get("cn_bold") or nxt_sr.get("en_bold")):
                        break
                if is_classic_quote:
                    if cur_blk:
                        raw_blocks.append(cur_blk)
                        cur_blk = []
                    continue

            is_non_primary = _is_non_primary_filter_value(flt, cn_t)
            is_primary_row = (
                (bool(flt) and not is_non_primary)
                or ((sr.get("cn_bold") or sr.get("en_bold")) and not is_non_primary and bool(cn_t or en_s))
                or is_cit_row
                or ('摘自《话在肉身显现》' in cn_t)
                or ('from the word appears in the flesh' in en_s.lower())
                or ('excerpted from the word' in en_s.lower())
            )
            if not is_primary_row:
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue
            row_obj = {
                "line": sr["line"],
                "gw_line": sr["line"],
                "in_time": sr["in_time"],
                "out_time": sr["out_time"],
                "character": sr["character"],
                "cn": sr["cn"],
                "cn_t2s": cn_t,
                "en": sr["en"],
                "target": sr["target"],
                "adaptation": sr["adaptation"],
                "filter": sr["filter"],
                "is_citation": is_cit_row,
            }
            if cur_blk:
                prev = cur_blk[-1]
                prev_cn_clean = t2s(prev["cn"]).strip()
                cur_cn_clean = cn_t
                prev_closed = prev["is_citation"] or (
                    prev_cn_clean.endswith(("」", "”", "）", ")"))
                    and ("摘自" in prev_cn_clean or "《话" in prev_cn_clean)
                )
                if prev_closed and not row_obj["is_citation"]:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                elif (
                    not row_obj["is_citation"]
                    and prev_cn_clean.endswith(("」", "”"))
                    and cur_cn_clean.startswith(("「", "“"))
                ):
                    raw_blocks.append(cur_blk)
                    cur_blk = []
            cur_blk.append(row_obj)
            if row_obj["is_citation"]:
                raw_blocks.append(cur_blk)
                cur_blk = []
        if cur_blk:
            raw_blocks.append(cur_blk)

    blocks_out: List[Dict[str, Any]] = []
    skipped_book_mentions = 0
    for blk in raw_blocks:
        if skip_book_mention_dialogue and _is_book_title_dialogue_only(blk):
            skipped_book_mentions += 1
            continue
        content_rows = [r for r in blk if not r["is_citation"]]
        if not content_rows:
            continue
        cit_rows = [r for r in blk if r["is_citation"]]
        cit_hint = ""
        for r in blk:
            h = _extract_citation_hint_from_text(r["cn"], r["en"], r["filter"])
            if h:
                cit_hint = h
                break

        merged_cn_raw = _merge_block_lines_cn([r["cn"] for r in content_rows])
        merged_cn_t2s = _CITATION_TAIL_RE.sub("", t2s(merged_cn_raw)).strip()
        merged_en = _CITATION_TAIL_RE.sub("", _merge_block_lines_space([r["en"] for r in content_rows])).strip()
        merged_tgt = _merge_block_lines_space(
            [((r["adaptation"] or r["target"]) if use_adaptation_fallback else r["target"]) for r in content_rows]
        ).strip()
        line_start = content_rows[0]["line"] or content_rows[0]["in_time"]
        line_end = content_rows[-1]["line"] or content_rows[-1]["out_time"]
        time_range = f"{content_rows[0]['in_time']} ~ {content_rows[-1]['out_time']}".strip(" ~")

        blocks_out.append({
            "block_index": len(blocks_out) + 1,
            "rows": content_rows,
            "citation_rows": cit_rows,
            "citation_hint": cit_hint,
            "line_range": f"{line_start}-{line_end}" if line_start != line_end else line_start,
            "time_range": time_range,
            "merged_cn_raw": merged_cn_raw,
            "merged_cn_t2s": merged_cn_t2s,
            "merged_en": merged_en,
            "merged_target": merged_tgt,
        })

    return {
        "source_sheet": source_sheet_name,
        "blocks": blocks_out,
        "skipped_book_mentions": skipped_book_mentions,
    }


# ---------------------------------------------------------------------------
# 6. Function 6A — 电影剧本前期排查神话 (Mode A .docx & Mode B .xlsx)
# ---------------------------------------------------------------------------

def _extract_mode_a_docx_blocks(docx_path: Path) -> List[Dict[str, Any]]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        docx_xml_utils._validate_docx_zip(zf)
        xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
    root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
    body = root.find("w:body", NS)
    if body is None:
        return []

    raw_texts: List[str] = []
    tbls = body.findall("w:tbl", NS)
    if tbls:
        for tbl in tbls:
            for tr in tbl.findall("w:tr", NS):
                tcs = tr.findall("w:tc", NS)
                if not tcs:
                    continue
                cn_txt = _quote_mod._extract_cell_text_accepted(tcs[0]).strip()
                en_txt = _quote_mod._extract_cell_text_accepted(tcs[1]).strip() if len(tcs) >= 2 else ""
                if cn_txt:
                    raw_texts.append((cn_txt, en_txt))
    else:
        for p in body.findall("w:p", NS):
            txt = "".join(t.text or "" for t in p.findall(".//w:t", NS)).strip()
            if txt:
                raw_texts.append((txt, ""))

    blocks: List[Dict[str, Any]] = []
    for idx, item in enumerate(raw_texts, start=1):
        cn_txt, en_txt = item if isinstance(item, tuple) else (item, "")
        cn_t = t2s(cn_txt).strip()
        if not cn_t or _PURE_CITATION_LINE_RE.match(cn_t):
            continue
        if len(normalize_cn_loose_t2s(cn_t)) < 6 and "。" not in cn_t:
            continue
        cit_hint = _extract_citation_hint_from_text(cn_t, en_txt)
        clean_cn = _CITATION_TAIL_RE.sub("", cn_t).strip()
        blocks.append({
            "block_index": len(blocks) + 1,
            "line_range": f"段{idx}",
            "time_range": "",
            "citation_hint": cit_hint,
            "merged_cn_raw": cn_txt,
            "merged_cn_t2s": clean_cn,
            "merged_en": en_txt,
            "merged_target": "",
        })
    return blocks


def _make_movie_shaded_cell(
    width_dxa: int,
    full_text: str,
    used_spans: Sequence[Tuple[int, int]],
    is_english: bool = False,
    font_name: str = "",
) -> ET.Element:
    tc = ET.Element(f"{W}tc")
    tcPr = ET.SubElement(tc, f"{W}tcPr")
    ET.SubElement(tcPr, f"{W}tcW", {f"{W}w": str(width_dxa), f"{W}type": "dxa"})
    ET.SubElement(tcPr, f"{W}vAlign", {f"{W}val": "top"})

    lines = full_text.split("\n") if full_text else [""]
    font_ascii = font_name or ("Georgia" if is_english else "宋体")
    base_rPr = ET.Element(f"{W}rPr")
    ET.SubElement(
        base_rPr,
        f"{W}rFonts",
        {f"{W}ascii": font_ascii, f"{W}hAnsi": font_ascii, f"{W}eastAsia": "宋体", f"{W}cs": font_ascii},
    )
    ET.SubElement(base_rPr, f"{W}sz", {f"{W}val": "24"})
    ET.SubElement(base_rPr, f"{W}szCs", {f"{W}val": "24"})

    for line_txt in lines:
        p = ET.SubElement(tc, f"{W}p")
        pPr = ET.SubElement(p, f"{W}pPr")
        ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
        ET.SubElement(
            pPr,
            f"{W}spacing",
            {f"{W}before": "0", f"{W}after": "0", f"{W}line": "400", f"{W}lineRule": "exact"},
        )
        ET.SubElement(pPr, f"{W}ind", {f"{W}firstLine": "480"})
        ET.SubElement(pPr, f"{W}jc", {f"{W}val": "both"})
        if line_txt:
            p.append(docx_xml_utils.make_run(line_txt, base_rPr=base_rPr))

    if used_spans and full_text:
        hl_tuples = [(s, e, MOVIE_SHD_MARK) for s, e in used_spans if e > s]
        if hl_tuples:
            docx_xml_utils.apply_highlights_to_col3_cell(tc, hl_tuples)
    return tc


def _is_full_paragraph_span(full_text: str, spans: Sequence[Tuple[int, int]]) -> bool:
    """Return True if `spans` already covers the entire non-whitespace content of `full_text`."""
    if not full_text or not spans or len(spans) != 1:
        return False
    lead_ws = len(full_text) - len(full_text.lstrip(" \t\r\n\u3000"))
    trail_pos = len(full_text.rstrip(" \t\r\n\u3000"))
    s0, e0 = spans[0]
    return s0 <= lead_ws + 1 and e0 >= trail_pos - 1


def _mark_spans_in_cn(cn_text: str, spans: Sequence[Tuple[int, int]]) -> str:
    """Insert `<SPAN_1>...</SPAN_1>` markers around `spans` in `cn_text` for unambiguous AI alignment."""
    if not spans:
        return cn_text
    parts: List[str] = []
    cur = 0
    for idx, (s, e) in enumerate(spans, start=1):
        s_c = max(cur, min(len(cn_text), s))
        e_c = max(s_c, min(len(cn_text), e))
        if s_c > cur:
            parts.append(cn_text[cur:s_c])
        parts.append(f"<SPAN_{idx}>{cn_text[s_c:e_c]}</SPAN_{idx}>")
        cur = e_c
    if cur < len(cn_text):
        parts.append(cn_text[cur:])
    return "".join(parts)


_MOVIE_AI_SPAN_SCHEMA_EN = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "para_id": {"type": "integer"},
                    "spans": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "span_id": {"type": "integer"},
                                "en_start": {"type": "string"},
                                "en_end": {"type": "string"},
                            },
                            "required": ["span_id", "en_start", "en_end"],
                        },
                    },
                },
                "required": ["para_id", "spans"],
            },
        }
    },
    "required": ["items"],
}

_MOVIE_AI_SPAN_SCHEMA_TRI = {
    "type": "object",
    "properties": {
        "items": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "para_id": {"type": "integer"},
                    "spans": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "span_id": {"type": "integer"},
                                "en_start": {"type": "string"},
                                "en_end": {"type": "string"},
                                "target_start": {"type": "string"},
                                "target_end": {"type": "string"},
                            },
                            "required": ["span_id", "en_start", "en_end", "target_start", "target_end"],
                        },
                    },
                },
                "required": ["para_id", "spans"],
            },
        }
    },
    "required": ["items"],
}


def _resolve_single_ai_span_list(
    full_text: str,
    anchor_pairs: Sequence[Tuple[str, str]],
    zh_spans: Sequence[Tuple[int, int]],
    cn_text: str,
    is_english: bool,
) -> Tuple[Optional[List[Tuple[int, int]]], str]:
    """
    Deterministically resolve AI `(start_snippet, end_snippet)` pairs into monotonic `(s, e)` spans in `full_text`,
    checking exact span count, non-empty bounds, punctuation symmetry, and character-length sanity.
    """
    if not full_text or not full_text.strip():
        return [], ""
    if len(anchor_pairs) != len(zh_spans):
        return None, f"返回区间数量 ({len(anchor_pairs)}) 与中文 SPAN 数量 ({len(zh_spans)}) 不一致"

    out: List[Tuple[int, int]] = []
    cursor = 0
    n = len(full_text)
    for k_idx, ((st_s, ed_s), (zs, ze)) in enumerate(zip(anchor_pairs, zh_spans), start=1):
        st_clean = (st_s or "").strip()
        ed_clean = (ed_s or "").strip()
        if not st_clean or not ed_clean:
            return None, f"SPAN_{k_idx} 的起止片段为空"

        s_pos = _quote_mod._find_anchor_snippet_pos(
            full_text, st_clean, is_end=False, search_from=cursor, is_english=is_english
        )
        if s_pos is None:
            return None, f"SPAN_{k_idx} 的开头片段 {st_clean!r} 未能在原文剩余位置按顺序原样找到"

        e_pos = _quote_mod._find_anchor_snippet_pos(
            full_text, ed_clean, is_end=True, search_from=s_pos, is_english=is_english
        )
        if e_pos is None or e_pos <= s_pos or e_pos > n:
            return None, f"SPAN_{k_idx} 的结尾片段 {ed_clean!r} 未能在开头片段之后原样找到"

        zh_sub = cn_text[zs:ze].strip()
        zh_ends_sent = bool(zh_sub and zh_sub[-1] in "。？！”」』")
        if zh_ends_sent:
            s_exp, e_exp = _quote_mod._expand_span_terminal_punct(full_text, s_pos, e_pos)
        else:
            s_exp, e_exp = s_pos, e_pos
            # Trim accidental trailing comma/semicolon if Chinese sub-clause did not include trailing punctuation
            if zh_sub and zh_sub[-1] not in "，,；;：:。？！":
                while e_exp > s_exp and full_text[e_exp - 1] in ",;，； ":
                    e_exp -= 1

        if is_english:
            zh_len = max(1, len(normalize_cn_loose_t2s(zh_sub)))
            en_len = e_exp - s_exp
            if en_len < max(5, int(zh_len * 1.15)) or en_len > int(zh_len * 11.0) + 90:
                return (
                    None,
                    f"SPAN_{k_idx} 匹配到的英文长度 ({en_len} 字符) 与中文长度 ({zh_len} 字) 比例明显失衡，可能锚点太短发生重名错位，请提供 6~12 个词的唯一起止片段",
                )

        out.append((s_exp, e_exp))
        cursor = e_exp

    return out, ""


def align_movie_shaded_spans_with_ai(
    para_records: List[Dict[str, Any]],
    api_key: Any = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    enable_ai: bool = True,
    align_target: bool = False,
    strict_ai: bool = False,
    task_label: str = "电影剧本排查神话",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Use Gemini AI to align partial Chinese shaded spans (`merged_zh_spans`) in `para_records`
    to 100% semantically matching verbatim spans in `en_text` (and `target_text` when `align_target=True`).

    Follows strict precision guarantee:
      - Full-paragraph records (`zh_span` covers entire `cn_text`) map deterministically to full `en_text`/`target_text`.
      - Partial-paragraph records MUST use AI when `strict_ai=True`; if API Key is missing/disabled or all keys fail,
        raises a friendly `RuntimeError` prompting the user rather than silently outputting misaligned non-AI highlights.
    """
    partial_indices: List[int] = []
    for idx, rec in enumerate(para_records):
        row = rec["row"]
        cn_txt = row.get("cn_text", "")
        en_txt = row.get("en_text", "")
        tgt_txt = row.get("target_text", "") if align_target else ""
        z_spans = rec.get("merged_zh_spans") or []
        if _is_full_paragraph_span(cn_txt, z_spans):
            if en_txt:
                rec["merged_en_spans"] = [(0, len(en_txt))]
            if align_target and tgt_txt:
                rec["merged_target_spans"] = [(0, len(tgt_txt))]
        else:
            if z_spans and (en_txt.strip() or (align_target and tgt_txt.strip())):
                partial_indices.append(idx)

    if not partial_indices:
        return {"partial_count": 0, "ai_aligned": 0}

    pool: Optional[ApiKeyPool] = None
    if enable_ai:
        if isinstance(api_key, ApiKeyPool):
            pool = api_key if len(api_key) > 0 else None
        else:
            parsed_ks = parse_api_keys(api_key)
            if parsed_ks:
                pool = get_shared_key_pool(parsed_ks, rotation_mode=rotation_mode)

    def _fill_local_target_spans() -> None:
        if not align_target:
            return
        for idx in partial_indices:
            rec = para_records[idx]
            if rec.get("merged_target_spans"):
                continue
            row = rec["row"]
            tgt_txt = row.get("target_text", "") or ""
            en_txt = row.get("en_text", "") or ""
            en_spans = rec.get("merged_en_spans") or []
            if not tgt_txt.strip() or not en_spans:
                continue
            local_t_spans: List[Tuple[int, int]] = []
            for es, ee in en_spans:
                ts, te = _locate_target_span_in_lib(tgt_txt, [], (es, ee), max(1, len(en_txt)))
                if te > ts:
                    local_t_spans.append((ts, te))
            if local_t_spans:
                rec["merged_target_spans"] = _quote_mod._merge_intervals(local_t_spans)

    if not enable_ai or pool is None:
        if strict_ai:
            reason = "未在「系统设置」配置有效的 API Key" if enable_ai else "未启用 AI 精准标色开关"
            raise RuntimeError(
                f"【{task_label}】局部选段的中英/外文标色对齐必须使用 AI 才能确保 100% 语义匹配（当前：{reason}）。\n"
                "为避免非 AI 估算导致中英文标色漏句或截断，已停止生成结果；请先在左侧「系统设置」配置可用的 API Key 后重试。"
            )
        _fill_local_target_spans()
        if log_fn:
            log_fn(f"ℹ️ 【{task_label}】当前未配置 API Key 或已关闭 AI 开关，本次使用本地句界对齐完成局部选段标色。")
        return {"partial_count": len(partial_indices), "ai_aligned": 0}

    need_tri = bool(
        align_target and any((para_records[i]["row"].get("target_text") or "").strip() for i in partial_indices)
    )
    active_schema = _MOVIE_AI_SPAN_SCHEMA_TRI if need_tri else _MOVIE_AI_SPAN_SCHEMA_EN

    sys_prompt = (
        f"你是专业的多语种文献双语/三语精准标色对齐专家。现在正在执行【{task_label}】的中英（及外文）底纹标色对齐任务：\n"
        "每个条目给出最新总库中的同一段落：\n"
        "- `cn_marked`：第 1 列完整中文段落，其中实际引用的中文选段已用 `<SPAN_1>...</SPAN_1>`、`<SPAN_2>...</SPAN_2>` 精确标出；\n"
        "- `en_text`：第 2 列最新定稿完整英文段落（可能含 `you(s)`、`you(pl)`、`[a]` 等标记，且句式/分句数量可能与中文不同，例如中文一个分号长句在英文中拆成了多个句号短句，或英文从句语序倒装）；\n"
        + ("- `target_text`：第 3 列完整目标外文段落；\n" if need_tri else "")
        + "\n请你为每个 `<SPAN_k>` 在 `en_text`"
        + ("（及 `target_text`）" if need_tri else "")
        + " 中找出**语义 100% 完全对应**的连续文本区间！\n"
        "【严格对齐准则】：\n"
        "1. **语义首尾严丝合缝，绝不漏句或半句截断**：\n"
        "   - 若中文 `<SPAN_k>` 包含完整的句子（如结尾到 `。`：`所以，我说这事的发生既有前因，也有后续的深远影响。`），对应的英文区间必须完整覆盖该句的全部英文译文直到句末标点（如 `...because this matter has prior causes, and also because it carries far-reaching consequences.`），绝不可在半句处截断，也绝不可把 `<SPAN_k>` 之后未标色的下一句包进来！\n"
        "   - 若中文 `<SPAN_k>` 仅到分句/逗号处为止（例如 `<SPAN_1>因着外部环境严峻复杂，在此地工作的人都承受着巨大的压力与考验</SPAN_1>，所以，这番话是...`，或 `<SPAN_1>这项计划最终要达成的目标到底是什么</SPAN_1>，你们看明白了吗？`），即使英文把修饰语后置（`...subjected to immense pressure and trials because of the harsh environment; thus...`）或把主句前置（`Have you(pl) understood [exactly what goal this plan will ultimately accomplish]?`），你也必须精准框出与中文 `<SPAN_k>` 语义完全对应的那部分完整英文分句/从句，既不能漏掉后置的 `because of the harsh environment`，也不能把未引用的 `Have you(pl) understood` 或 `thus, these words...` 包进来！\n"
        "2. **省略号间隔保持独立**：若同一段有 `<SPAN_1>` 与 `<SPAN_2>` 两处标色，中间未标色的句子在英文中也绝不可标色，必须按顺序分别返回 `span_id=1` 和 `span_id=2`。\n"
        "3. **逐字原样复制起止锚点**：\n"
        "   - `en_start` 必须从 `en_text` 中**一字不差原样复制**该英文区间的开头 6~12 个词（保留 `you(s)`/`you(pl)` 等原文字符，若整个区间不足 12 个词则复制整个区间）；\n"
        "   - `en_end` 必须从 `en_text` 中**一字不差原样复制**该英文区间的结尾 6~12 个词（含末尾标点，若整个区间不足 12 个词则复制整个区间）。"
        + (
            "\n   - `target_start` 与 `target_end` 同样从 `target_text` 中一字不差原样复制对应外文区间的开头与结尾片段（若 `target_text` 为空则填 `\"\"`）。"
            if need_tri
            else ""
        )
    )

    batch_size = 5
    # Paragraphs quoted several times with the same spans (common in 9A/9B, which build one record per matched
    # script block) are sent to AI only once; the resolved spans are copied to every duplicate afterwards.
    dup_followers: Dict[int, List[int]] = {}
    ai_rep_indices: List[int] = []
    rep_by_sig: Dict[Tuple[Any, ...], int] = {}
    for idx in partial_indices:
        rec_s = para_records[idx]
        row_s = rec_s["row"]
        sig = (
            row_s.get("cn_text", "") or "",
            row_s.get("en_text", "") or "",
            (row_s.get("target_text", "") or "") if need_tri else "",
            tuple((int(zs), int(ze)) for zs, ze in (rec_s.get("merged_zh_spans") or [])),
        )
        rep = rep_by_sig.get(sig)
        if rep is None:
            rep_by_sig[sig] = idx
            ai_rep_indices.append(idx)
            dup_followers[idx] = []
        else:
            dup_followers[rep].append(idx)

    # Large key pools: shrink batches (>= 2 paragraphs) so every available worker thread gets a batch.
    potential_workers = compute_adaptive_ai_workers(len(pool), (len(ai_rep_indices) + 1) // 2)
    if potential_workers > 1:
        batch_size = max(2, min(5, -(-len(ai_rep_indices) // potential_workers)))
    batches: List[List[int]] = [
        ai_rep_indices[i : i + batch_size] for i in range(0, len(ai_rep_indices), batch_size)
    ]
    total_batches = len(batches)
    workers = compute_adaptive_ai_workers(len(pool), total_batches)

    io_lock = threading.Lock()
    done_lock = threading.Lock()
    completed_batches = 0
    aligned_paras = 0
    fatal_api_errors: List[str] = []

    def _safe_log(msg: str) -> None:
        if log_fn:
            with io_lock:
                log_fn(msg)

    if log_fn:
        dup_cnt = len(partial_indices) - len(ai_rep_indices)
        dup_hint = f"，其中 {dup_cnt} 个重复段落复用结果" if dup_cnt > 0 else ""
        par_hint = f"，{workers} 线程并发 {total_batches} 批 / 密钥池 {len(pool)} 个 Key" if workers > 1 else ""
        _safe_log(
            f"🤖 启动 AI 精准对齐中英{'/外文' if need_tri else ''}标色边界（共 {len(partial_indices)} 个局部选段段落{dup_hint}{par_hint}，模型 {model}）..."
        )

    def _process_batch(b_rec_indices: List[int]) -> None:
        nonlocal completed_batches, aligned_paras
        pending_ids = list(b_rec_indices)
        feedback_by_id: Dict[int, str] = {}

        for attempt in range(3):
            if not pending_ids:
                break
            payload_items = []
            for pid in pending_ids:
                rec = para_records[pid]
                row = rec["row"]
                cn_txt = row["cn_text"]
                z_spans = rec["merged_zh_spans"]
                item_obj: Dict[str, Any] = {
                    "para_id": pid,
                    "article_title": row.get("article_title", ""),
                    "expected_span_count": len(z_spans),
                    "cn_marked": _mark_spans_in_cn(cn_txt, z_spans),
                    "zh_spans": [
                        {"span_id": k + 1, "cn_exact": cn_txt[zs:ze]}
                        for k, (zs, ze) in enumerate(z_spans)
                    ],
                    "en_text": row.get("en_text", ""),
                }
                if need_tri:
                    item_obj["target_text"] = row.get("target_text", "")
                if pid in feedback_by_id:
                    item_obj["retry_error_feedback"] = feedback_by_id[pid]
                payload_items.append(item_obj)

            user_prompt = json.dumps({"paragraphs": payload_items}, ensure_ascii=False, indent=2)
            if feedback_by_id:
                user_prompt = (
                    "上一次返回的部分起止片段未能在 en_text 中精确匹配，请仔细查看每条的 retry_error_feedback 并从 en_text 原文逐字复制 6~12 个词：\n"
                    + user_prompt
                )

            try:
                resp = call_gemini_json(
                    api_key=pool,
                    model=model,
                    system_instruction=sys_prompt,
                    user_prompt=user_prompt,
                    json_schema=active_schema,
                    api_mode=api_mode,
                    max_retries=4,
                    rotation_mode=rotation_mode,
                    log_fn=_safe_log,
                )
            except Exception as ex:
                err_msg = format_friendly_api_error(ex, total_keys=len(pool))
                with done_lock:
                    fatal_api_errors.append(err_msg)
                return

            returned_map: Dict[int, List[Dict[str, Any]]] = {}
            for it in resp.get("items") or []:
                if isinstance(it, dict) and isinstance(it.get("para_id"), int):
                    sp_arr = sorted(
                        [s for s in (it.get("spans") or []) if isinstance(s, dict)],
                        key=lambda x: int(x.get("span_id", 0)),
                    )
                    returned_map[int(it["para_id"])] = sp_arr

            next_pending: List[int] = []
            for pid in pending_ids:
                rec = para_records[pid]
                row = rec["row"]
                cn_txt = row["cn_text"]
                en_txt = row.get("en_text", "")
                tgt_txt = row.get("target_text", "") if need_tri else ""
                z_spans = rec["merged_zh_spans"]
                sp_arr = returned_map.get(pid)
                if not sp_arr:
                    feedback_by_id[pid] = f"未返回 para_id={pid} 的 spans 结果"
                    next_pending.append(pid)
                    continue

                en_pairs = [(str(x.get("en_start") or ""), str(x.get("en_end") or "")) for x in sp_arr]
                res_en, err_en = _resolve_single_ai_span_list(
                    en_txt, en_pairs, z_spans, cn_txt, is_english=True
                )
                if res_en is None:
                    feedback_by_id[pid] = err_en
                    next_pending.append(pid)
                    continue

                res_tgt: Optional[List[Tuple[int, int]]] = None
                if need_tri and tgt_txt.strip():
                    tgt_pairs = [(str(x.get("target_start") or ""), str(x.get("target_end") or "")) for x in sp_arr]
                    res_tgt, err_tgt = _resolve_single_ai_span_list(
                        tgt_txt, tgt_pairs, z_spans, cn_txt, is_english=False
                    )
                    if res_tgt is None:
                        feedback_by_id[pid] = f"target_text 锚点匹配失败：{err_tgt}"
                        next_pending.append(pid)
                        continue

                rec["merged_en_spans"] = res_en
                if res_tgt is not None:
                    rec["merged_target_spans"] = res_tgt
                followers = dup_followers.get(pid) or []
                for f_idx in followers:
                    para_records[f_idx]["merged_en_spans"] = list(res_en)
                    if res_tgt is not None:
                        para_records[f_idx]["merged_target_spans"] = list(res_tgt)
                with done_lock:
                    aligned_paras += 1 + len(followers)

            pending_ids = next_pending

        if pending_ids and strict_ai:
            unresolved_titles = [para_records[p]["row"].get("article_title", f"段{p}") for p in pending_ids]
            with done_lock:
                fatal_api_errors.append(
                    f"AI 连续 3 次未能精确锁定以下段落的原文锚点：{', '.join(unresolved_titles)}"
                )

        with done_lock:
            completed_batches += 1
            done_b = completed_batches
        if progress_fn:
            pct = 50.0 + (done_b / max(1, total_batches)) * 18.0
            progress_fn(pct, f"🤖 AI 精准对齐标色边界 ({done_b}/{total_batches} 批)...")

    with ThreadPoolExecutor(max_workers=workers) as executor:
        futs = [executor.submit(_process_batch, b) for b in batches]
        for fut in futs:
            fut.result()

    if fatal_api_errors and strict_ai:
        raise RuntimeError(
            f"{fatal_api_errors[0]}\n\n"
            "因剧本局部选段的中英/外文标色必须依赖 AI 才能保证 100% 精准，软件已停止输出不匹配的标色结果；请检查 API Key 或网络后重试。"
        )

    _fill_local_target_spans()
    if fatal_api_errors and log_fn:
        _safe_log(
            f"⚠️ AI 标色对齐部分受限（已完成 {aligned_paras}/{len(partial_indices)} 段：{fatal_api_errors[0]}），其余段落已自动使用本地句界对齐结果。"
        )
    elif log_fn:
        _safe_log(f"✅ AI 标色边界对齐完成：{aligned_paras}/{len(partial_indices)} 个局部选段段落已 100% 精准锁定")
    return {"partial_count": len(partial_indices), "ai_aligned": aligned_paras}


def render_movie_shaded_docx(
    para_records: Sequence[Dict[str, Any]],
    out_path: Path,
    include_target_col: bool = False,
    target_font: str = "",
    doc_title: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    if (doc_title or "").strip():
        # 正文最开头：单独一行、加粗的剧本题目（供零散改点发译者版/无改点版透传）
        body.append(_make_m9b_title_paragraph(doc_title.strip()))

    sorted_records = sorted(para_records, key=lambda rec: rec["row"]["sort_key"])
    grouped: List[Tuple[str, List[Dict[str, Any]]]] = []
    title_idx: Dict[str, int] = {}
    for rec in sorted_records:
        art_t = rec["row"]["article_title"]
        if art_t not in title_idx:
            title_idx[art_t] = len(grouped)
            grouped.append((art_t, []))
        grouped[title_idx[art_t]][1].append(rec)

    has_tri = include_target_col and any(rec["row"].get("target_text") for rec in sorted_records)
    col_w = (3640, 5460, 5460) if has_tri else (5828, 8742)

    for g_i, (art_title, items) in enumerate(grouped):
        body.append(_quote_mod._make_article_heading_paragraph(art_title, space_before=60 if g_i == 0 else 200))
        tbl = _quote_mod._make_bordered_table(col_w)
        for rec in items:
            row = rec["row"]
            tr = ET.SubElement(tbl, f"{W}tr")
            tr.append(
                _make_movie_shaded_cell(
                    width_dxa=col_w[0],
                    full_text=row["cn_text"],
                    used_spans=rec["merged_zh_spans"],
                    is_english=False,
                )
            )
            tr.append(
                _make_movie_shaded_cell(
                    width_dxa=col_w[1],
                    full_text=row["en_text"],
                    used_spans=rec["merged_en_spans"],
                    is_english=True,
                )
            )
            if has_tri:
                tr.append(
                    _make_movie_shaded_cell(
                        width_dxa=col_w[2],
                        full_text=row.get("target_text", ""),
                        used_spans=rec.get("merged_target_spans") or (),
                        is_english=False,
                        font_name=target_font,
                    )
                )
        body.append(tbl)

    if not grouped:
        body.append(_quote_mod._make_article_heading_paragraph("未在所选稿件中匹配到总库引文段落", space_before=60))

    body.append(ET.Element(f"{W}p"))
    _quote_mod._append_landscape_sectpr(body)
    return _quote_mod._write_standard_word_package(out_path, doc_root)


def run_movie_quotes_pipeline(
    script_path: Union[str, Path],
    master_or_lib_path: Union[str, Path],
    output_dir: Union[str, Path],
    mode: str = "auto",
    lang: str = "AUTO",
    run_scattered_rev: bool = False,
    trilingual_lib_dir: Union[str, Path] = "",
    export_trilingual_copy: bool = True,
    api_key: Any = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    enable_ai: bool = True,
    strict_ai: bool = False,
    oauth: Optional[_sheets_mod.GoogleOAuthManager] = None,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Function 6A — 电影剧本前期排查神话:
      - Supports local `.docx`/`.xlsx` files AND direct Google Sheets / Google Docs / Google Drive Word/Excel links!
      - Mode A (`docx`): 已有中文选段 `.docx` -> 匹配中英总库 / 三语总库 -> 输出 `#DDEBF7` 标色底稿
      - Mode B (`xlsx`): 剧本逐行 `.xlsx` / Google Sheet -> 提取引文块 -> T2S 合并 -> 匹配总库 -> 输出 `#DDEBF7` 标色底稿 (+ 可选三语对照稿 & 一键零散改点)
    """
    t0 = time.perf_counter()
    master_p = Path(master_or_lib_path).resolve()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")

    if not master_p.exists():
        raise FileNotFoundError(f"找不到总库路径：{master_p}")

    resolved_src = resolve_movie_source(script_path, oauth=oauth, log_fn=log_fn)
    try:
        inp_p = resolved_src.local_path
        eff_mode = (mode or "auto").strip().lower()
        if eff_mode == "auto":
            eff_mode = "docx" if inp_p.suffix.lower() == ".docx" else "xlsx"

        if progress_fn:
            progress_fn(8.0, "正在解析剧本提取引文选段...")
        if eff_mode == "docx":
            blocks = _extract_mode_a_docx_blocks(inp_p)
            src_sheet = "Word段落"
        else:
            ext_res = extract_script_quote_blocks(
                inp_p,
                preferred_sheet_name=resolved_src.preferred_sheet_name,
                log_fn=log_fn,
            )
            blocks = ext_res["blocks"]
            src_sheet = ext_res["source_sheet"]
        if log_fn:
            log_fn(f"🎬 剧本提取完成（模式 {eff_mode.upper()} / 来源 {src_sheet}）：共提取 {len(blocks)} 处引文段落")

        if progress_fn:
            progress_fn(22.0, "正在加载总库索引...")
        lib_idx = load_trilingual_library_index(master_p, log_fn=log_fn)

        if progress_fn:
            progress_fn(45.0, "正在比对繁简文本并定位总库底纹范围...")
        para_map: Dict[str, Dict[str, Any]] = {}
        matched_blocks: List[Dict[str, Any]] = []
        unmatched_blocks: List[Dict[str, Any]] = []

        for blk in blocks:
            sub_matches = match_block_to_library_multi(blk, lib_idx)
            for sub_blk, m_res in sub_matches:
                if m_res is None:
                    unmatched_blocks.append(sub_blk)
                    if log_fn:
                        log_fn(f"  ⚠️ 未匹配段落 [{sub_blk['line_range']}]：{sub_blk['merged_cn_t2s'][:45]}...")
                    continue

                row = m_res["row"]
                pk = row["para_key"]
                if pk not in para_map:
                    para_map[pk] = {
                        "row": row,
                        "zh_spans": [],
                        "en_spans": [],
                        "blocks": [],
                    }
                para_map[pk]["zh_spans"].extend(m_res["zh_spans"])
                para_map[pk]["en_spans"].extend(m_res["en_spans"])
                para_map[pk]["blocks"].append(sub_blk)
                matched_blocks.append({"block": sub_blk, "match": m_res})

        para_records: List[Dict[str, Any]] = []
        for rec in para_map.values():
            para_records.append({
                "row": rec["row"],
                "merged_zh_spans": _quote_mod._merge_intervals(rec["zh_spans"]),
                "merged_en_spans": _quote_mod._merge_intervals(rec["en_spans"]),
                "merged_target_spans": [],
                "blocks": rec["blocks"],
            })

        if para_records:
            align_movie_shaded_spans_with_ai(
                para_records=para_records,
                api_key=api_key,
                model=model,
                api_mode=api_mode,
                rotation_mode=rotation_mode,
                enable_ai=enable_ai,
                align_target=bool(export_trilingual_copy and lib_idx.has_trilingual),
                strict_ai=strict_ai,
                log_fn=log_fn,
                progress_fn=progress_fn,
            )

        if progress_fn:
            progress_fn(70.0, "正在生成 #DDEBF7 标色中英排查底稿...")

        safe_stem = docx_xml_utils.sanitize_filename_part(
            resolved_src.display_name or inp_p.stem, fallback="MovieScript", max_len=90
        )
        script_title = _resolve_doc_title(resolved_src.display_name, inp_p.stem)
        shaded_cn_en_path = render_movie_shaded_docx(
            para_records=para_records,
            out_path=out_d / f"{safe_stem}_中英神话排查底稿_{eff_date}.docx",
            include_target_col=False,
            doc_title=script_title,
        )
        saved_files: List[str] = [str(shaded_cn_en_path)]

        shaded_tri_path: Optional[Path] = None
        if export_trilingual_copy and lib_idx.has_trilingual:
            shaded_tri_path = render_movie_shaded_docx(
                para_records=para_records,
                out_path=out_d / f"{safe_stem}_三语神话排查底稿_{eff_date}.docx",
                include_target_col=True,
                doc_title=script_title,
            )
            saved_files.append(str(shaded_tri_path))

        unmatched_xlsx_path: Optional[Path] = None
        if unmatched_blocks:
            um_rows: List[Tuple[Sequence[Any], int]] = [
                (("序号", "行号/位置", "时间码", "出处提示", "剧本中文 (T2S)", "剧本英文"), 1)
            ]
            for ui, ub in enumerate(unmatched_blocks, start=1):
                um_rows.append(
                    (
                        (
                            str(ui),
                            ub.get("line_range", ""),
                            ub.get("time_range", ""),
                            ub.get("citation_hint", ""),
                            ub.get("merged_cn_t2s", ""),
                            ub.get("merged_en", ""),
                        ),
                        4,
                    )
                )
            unmatched_xlsx_path = write_xlsx_workbook(
                out_d / f"{safe_stem}_未匹配神话报告_{eff_date}.xlsx",
                [{"name": "未匹配神话清单", "rows": um_rows, "col_widths": (8, 16, 22, 26, 55, 55)}],
            )
            saved_files.append(str(unmatched_xlsx_path))

        scattered_res: Optional[Dict[str, Any]] = None
        eff_tri_dir = Path(trilingual_lib_dir).resolve() if str(trilingual_lib_dir or "").strip() else (
            master_p if (master_p.is_dir() and lib_idx.has_trilingual) else None
        )
        if run_scattered_rev and eff_tri_dir is not None and eff_tri_dir.is_dir() and para_records:
            if progress_fn:
                progress_fn(78.0, "正在一键调用零散改点流水线生成三语改点稿...")
            if log_fn:
                log_fn(f"🔄 正在串联【零散改点一键整理】：三语总库 {eff_tri_dir.name}")
            rev_out_dir = out_d / "零散改点输出"
            scattered_res = _pipeline_mod.run_oneclick_pipeline(
                input_docx=shaded_cn_en_path,
                library_dir=str(eff_tri_dir),
                output_dir=str(rev_out_dir),
                api_key=api_key,
                model=model,
                api_mode=api_mode,
                rotation_mode=rotation_mode,
                lang=lang or "AUTO",
                doc_name=safe_stem,
                dual_outputs=True,
                enable_ai=enable_ai,
                date_str=eff_date,
                log_fn=log_fn,
                progress_fn=progress_fn,
            )
            for sf in scattered_res.get("step2_files") or ():
                if sf and Path(sf).is_file():
                    saved_files.append(str(sf))

        if progress_fn:
            progress_fn(100.0, "6A 电影剧本排查神话完成")
        if log_fn:
            log_fn(
                f"✅ 6A 完成：提取 {len(blocks)} 处，成功匹配 {len(matched_blocks)} 处（合并为 {len(para_records)} 个总库段落），"
                f"未匹配 {len(unmatched_blocks)} 处，耗时 {time.perf_counter() - t0:.2f}s"
            )

        return {
            "mode": eff_mode,
            "total_blocks": len(blocks),
            "matched_blocks": len(matched_blocks),
            "matched_paragraphs": len(para_records),
            "unmatched_blocks": len(unmatched_blocks),
            "shaded_cn_en_path": str(shaded_cn_en_path),
            "shaded_trilingual_path": str(shaded_tri_path) if shaded_tri_path else "",
            "unmatched_report_path": str(unmatched_xlsx_path) if unmatched_xlsx_path else "",
            "scattered_result": scattered_res,
            "saved_files": saved_files,
            "elapsed_sec": round(time.perf_counter() - t0, 2),
        }
    finally:
        resolved_src.cleanup()


# ---------------------------------------------------------------------------
# 7. Function 6B — 电影剧本圣经经文提取与《圣经库》匹配
# ---------------------------------------------------------------------------

_CLASSIC_BOOKS: List[Tuple[str, Tuple[str, ...]]] = [
    (str(code), tuple(aliases)) for code, aliases in [['gen', ['创世记', '创', 'genesis', 'gen']], ['exod', ['出埃及记', '出', 'exodus', 'exod', 'ex']], ['lev', ['利未记', '利', 'leviticus', 'lev']], ['num', ['民数记', '民', 'numbers', 'num']], ['deut', ['申命记', '申', 'deuteronomy', 'deut']], ['josh', ['约书亚记', '书', 'joshua', 'josh']], ['judg', ['士师记', '士', 'judges', 'judg']], ['ruth', ['路得记', '得', 'ruth']], ['1sam', ['撒母耳记上', '撒上', '1samuel', '1sam']], ['2sam', ['撒母耳记下', '撒下', '2samuel', '2sam']], ['1kgs', ['列王纪上', '王上', '1kings', '1kgs']], ['2kgs', ['列王纪下', '王下', '2kings', '2kgs']], ['1chr', ['历代志上', '代上', '1chronicles', '1chr']], ['2chr', ['历代志下', '代下', '2chronicles', '2chr']], ['ezra', ['以斯拉记', '拉', 'ezra']], ['neh', ['尼希米记', '尼', 'nehemiah', 'neh']], ['esth', ['以斯帖记', '斯', 'esther', 'esth']], ['job', ['约伯记', '伯', 'job']], ['ps', ['诗篇', '诗', 'psalms', 'psalm', 'ps']], ['prov', ['箴言', '箴', 'proverbs', 'prov']], ['eccl', ['传道书', '传', 'ecclesiastes', 'eccl']], ['song', ['雅歌', '歌', 'songofsolomon', 'song']], ['isa', ['以赛亚书', '赛', 'isaiah', 'isa']], ['jer', ['耶利米书', '耶', 'jeremiah', 'jer']], ['lam', ['耶利米哀歌', '哀', 'lamentations', 'lam']], ['ezek', ['以西结书', '结', 'ezekiel', 'ezek']], ['dan', ['但以理书', '但', 'daniel', 'dan']], ['hos', ['何西阿书', '何', 'hosea', 'hos']], ['joel', ['约珥书', '珥', 'joel']], ['amos', ['阿摩司书', '摩', 'amos']], ['obad', ['俄巴底亚书', '俄', 'obadiah', 'obad']], ['jonah', ['约拿书', '拿', 'jonah']], ['mic', ['弥迦书', '弥', 'micah', 'mic']], ['nah', ['那鸿书', '鸿', 'nahum', 'nah']], ['hab', ['哈巴谷书', '哈', 'habakkuk', 'hab']], ['zeph', ['西番雅书', '番', 'zephaniah', 'zeph']], ['hag', ['哈该书', '该', 'haggai', 'hag']], ['zech', ['撒迦利亚书', '亚', 'zechariah', 'zech']], ['mal', ['玛拉基书', '玛', 'malachi', 'mal']], ['matt', ['马太福音', '太', 'matthew', 'matt', 'mt']], ['mark', ['马可福音', '可', 'mark', 'mk']], ['luke', ['路加福音', '路', 'luke', 'lk']], ['john', ['约翰福音', '约', 'john', 'jn']], ['acts', ['使徒行传', '徒', 'acts']], ['rom', ['罗马书', '罗', 'romans', 'rom']], ['1cor', ['哥林多前书', '林前', '1corinthians', '1cor']], ['2cor', ['哥林多后书', '林后', '2corinthians', '2cor']], ['gal', ['加拉太书', '加', 'galatians', 'gal']], ['eph', ['以弗所书', '弗', 'ephesians', 'eph']], ['phil', ['腓立比书', '腓', 'philippians', 'phil']], ['col', ['歌罗西书', '西', 'colossians', 'col']], ['1thess', ['帖撒罗尼迦前书', '帖前', '1thessalonians', '1thess']], ['2thess', ['帖撒罗尼迦后书', '帖后', '2thessalonians', '2thess']], ['1tim', ['提摩太前书', '提前', '1timothy', '1tim']], ['2tim', ['提摩太后书', '提后', '2timothy', '2tim']], ['titus', ['提多书', '多', 'titus']], ['phlm', ['腓利门书', '门', 'philemon', 'phlm']], ['heb', ['希伯来书', '来', 'hebrews', 'heb']], ['jas', ['雅各书', '雅', 'james', 'jas']], ['1pet', ['彼得前书', '彼前', '1peter', '1pet']], ['2pet', ['彼得后书', '彼后', '2peter', '2pet']], ['1jn', ['约翰一书', '约一', '1john', '1jn']], ['2jn', ['约翰二书', '约二', '2john', '2jn']], ['3jn', ['约翰三书', '约三', '3john', '3jn']], ['jude', ['犹大书', '犹', 'jude']], ['rev', ['启示录', '启', 'revelation', 'rev']]]
]

_BOOK_ALIAS_TO_CODE: Dict[str, str] = {}
for _bk_code, _bk_aliases in _CLASSIC_BOOKS:
    for _al in _bk_aliases:
        _BOOK_ALIAS_TO_CODE[_al] = _bk_code

_ALL_BOOK_NAMES_SORTED = sorted(_BOOK_ALIAS_TO_CODE.keys(), key=len, reverse=True)
_CLASSIC_REF_PATTERN = re.compile(
    r"("
    + "|".join(re.escape(k) for k in _ALL_BOOK_NAMES_SORTED)
    + r")\s*(\d+)\s*[:：]\s*(\d+)(?:\s*[-–—~～,，]\s*(\d+))?",
    re.IGNORECASE,
)


def parse_classic_reference(text: str) -> Optional[Tuple[str, int, int, int, str]]:
    """Parse `(book_code, chapter, verse_start, verse_end, raw_match)` from text (T2S + EN)."""
    norm_txt = re.sub(r"\s+", " ", t2s(text or "")).strip()
    norm_compact = re.sub(r"(?<=[123])\s+(?=[A-Za-z])", "", norm_txt)
    m = _CLASSIC_REF_PATTERN.search(norm_compact)
    if not m:
        return None
    raw_bk = m.group(1).lower().replace(" ", "")
    bk_code = _BOOK_ALIAS_TO_CODE.get(raw_bk, "")
    if not bk_code:
        return None
    chap = int(m.group(2))
    v_start = int(m.group(3))
    v_end = int(m.group(4)) if m.group(4) else v_start
    if v_end < v_start:
        v_end = v_start
    return bk_code, chap, v_start, v_end, m.group(0).strip()


def _split_sentences_keep_raw(text: str) -> List[str]:
    """Split text into sentence strings keeping original punctuation."""
    s = (text or "").strip()
    if not s:
        return []
    parts = re.split(r"(?<=[。？！?!；;.\n])(?:[”’\"'」』）\)]*\s*)", s)
    return [p.strip() for p in parts if p and p.strip()]


def _strip_introducer_and_quotes(cn_text: str) -> Tuple[str, bool]:
    s = t2s(cn_text or "").strip()
    s = _CITATION_TAIL_RE.sub("", s).strip()
    had_intro = False
    m = _INTRODUCER_CN_RE.match(s)
    if m:
        s = s[m.end():].strip()
        had_intro = True
    s_stripped = s.strip(_OUTER_QUOTE_CHARS).strip()
    if s_stripped != s:
        s = s_stripped
    return s, had_intro


def extract_script_classic_quote_blocks(
    input_path: Union[str, Path],
    preferred_sheet_name: str = "",
) -> List[Dict[str, Any]]:
    """Extract classic quote blocks from dedicated extract sheet, `Script` sheet, or `.docx`."""
    p = Path(input_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到剧本文档：{p}")

    if p.suffix.lower() == ".docx":
        with zipfile.ZipFile(p, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
        blocks: List[Dict[str, Any]] = []
        for idx, para in enumerate(root.findall(".//w:p", NS), start=1):
            txt = "".join(t.text or "" for t in para.findall(".//w:t", NS)).strip()
            if not txt:
                continue
            ref = parse_classic_reference(txt)
            if ref is not None:
                clean_cn = _CLASSIC_REF_PATTERN.sub("", t2s(txt)).strip(" （()）")
                blocks.append({
                    "block_index": len(blocks) + 1,
                    "line_range": f"段{idx}",
                    "time_range": "",
                    "cn_raw": txt,
                    "cn_t2s": clean_cn,
                    "en_raw": "",
                    "target_raw": "",
                    "citation_text": ref[4],
                    "parsed_ref": ref[:4],
                })
        return blocks

    wb = read_xlsx_workbook(p, include_hidden=False)
    _, script_indices, _ = _build_script_crossref_indices(wb, preferred_sheet_name=preferred_sheet_name)
    bv_sheet = None
    pref_low = (preferred_sheet_name or "").strip().lower()
    classic_pref_toks = tuple(['bible', '圣经'])
    if pref_low and pref_low in wb["sheets_by_name"] and any(
        k in t2s(pref_low) for k in classic_pref_toks
    ):
        bv_sheet = wb["sheets_by_name"][pref_low]
    if bv_sheet is None:
        for cand_nm in ['bible verses', 'bible verse', 'bible', '圣经经文', '圣经', '聖經經文', '聖經']:
            if cand_nm.lower() in wb["sheets_by_name"]:
                bv_sheet = wb["sheets_by_name"][cand_nm.lower()]
                break

    raw_blocks: List[List[Dict[str, Any]]] = []
    if bv_sheet is not None:
        rows = bv_sheet["rows"]
        hdr_idx, col_map = detect_script_columns(rows)
        if not col_map:
            col_map = {"line": 0, "in_time": 1, "out_time": 2, "character": 3, "cn": 4, "en": 5, "target": 6}
        start_idx = hdr_idx + 1 if hdr_idx >= 0 else 0
        cur_blk: List[Dict[str, Any]] = []
        for r_i in range(start_idx, len(rows)):
            raw_r = rows[r_i]
            if not raw_r or not any(str(c.get("value", "") or "").strip() for c in raw_r):
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue

            def _gv(k: str) -> str:
                ci = col_map.get(k)
                return str(raw_r[ci].get("value", "") or "").strip() if (ci is not None and ci < len(raw_r)) else ""

            line_s = _gv("line")
            if line_s.endswith(".0") and line_s[:-2].isdigit():
                line_s = line_s[:-2]
            in_t = _gv("in_time")
            out_t = _gv("out_time")
            char_s = _gv("character")
            cn_s = _gv("cn")
            en_s = _gv("en")
            tgt_s = _gv("target")
            if not line_s and not _TIMECODE_RE.match(in_t) and not cn_s:
                continue

            xref = _crossref_row_with_script(line_s, in_t, out_t, cn_s, script_indices)
            eff_cn = xref["cn"] if (xref and xref.get("cn")) else cn_s
            eff_en = xref["en"] if (xref and xref.get("en")) else en_s
            eff_tgt = (xref.get("adaptation") or xref.get("target")) if xref else tgt_s
            ref_info = parse_classic_reference(eff_cn) or parse_classic_reference(eff_en)
            is_cit = bool(ref_info and len(normalize_cn_loose_t2s(eff_cn)) <= 16)

            row_obj = {
                "line": (xref["line"] if xref and xref.get("line") else line_s),
                "in_time": in_t,
                "out_time": out_t,
                "character": char_s,
                "cn": eff_cn,
                "en": eff_en,
                "target": eff_tgt,
                "ref_info": ref_info,
                "is_citation": is_cit,
            }
            cur_blk.append(row_obj)
            if is_cit:
                raw_blocks.append(cur_blk)
                cur_blk = []
        if cur_blk:
            raw_blocks.append(cur_blk)
    else:
        script_rows, _, _ = _build_script_crossref_indices(wb, preferred_sheet_name=preferred_sheet_name)
        cur_blk = []
        for sr in script_rows:
            flt = t2s(sr.get("filter", "")).strip()
            ref_info = parse_classic_reference(sr["cn"]) or parse_classic_reference(sr["en"])
            if not any(k in flt.lower() for k in classic_pref_toks) and ref_info is None:
                if cur_blk:
                    raw_blocks.append(cur_blk)
                    cur_blk = []
                continue
            is_cit = bool(ref_info and len(normalize_cn_loose_t2s(sr["cn"])) <= 16)
            cur_blk.append({
                "line": sr["line"],
                "in_time": sr["in_time"],
                "out_time": sr["out_time"],
                "character": sr["character"],
                "cn": sr["cn"],
                "en": sr["en"],
                "target": sr["adaptation"] or sr["target"],
                "ref_info": ref_info,
                "is_citation": is_cit,
            })
            if is_cit:
                raw_blocks.append(cur_blk)
                cur_blk = []
        if cur_blk:
            raw_blocks.append(cur_blk)

    blocks_out: List[Dict[str, Any]] = []
    for blk in raw_blocks:
        cit_ref = None
        cit_text = ""
        for r in reversed(blk):
            if r.get("ref_info"):
                cit_ref = r["ref_info"][:4]
                cit_text = r["ref_info"][4]
                break
        content_rows = [r for r in blk if not r["is_citation"]]
        if not content_rows:
            content_rows = blk
        merged_cn = _merge_block_lines_cn([r["cn"] for r in content_rows])
        merged_cn_t2s = t2s(merged_cn).strip()
        # Strip inline citation if embedded in last content row
        merged_cn_t2s = re.sub(r"[（\(]\s*" + re.escape(cit_text) + r"\s*[）\)]\s*$", "", merged_cn_t2s).strip() if cit_text else merged_cn_t2s
        merged_en = _merge_block_lines_space([r["en"] for r in content_rows])
        merged_tgt = _merge_block_lines_space([r["target"] for r in content_rows])
        l0 = content_rows[0]["line"] or content_rows[0]["in_time"]
        l1 = blk[-1]["line"] or blk[-1]["out_time"]
        blocks_out.append({
            "block_index": len(blocks_out) + 1,
            "line_range": f"{l0}-{l1}" if l0 != l1 else l0,
            "time_range": f"{content_rows[0]['in_time']} ~ {blk[-1]['out_time']}".strip(" ~"),
            "cn_raw": merged_cn,
            "cn_t2s": merged_cn_t2s,
            "en_raw": merged_en,
            "target_raw": merged_tgt,
            "citation_text": cit_text,
            "parsed_ref": cit_ref,
        })
    return blocks_out


def load_classic_quote_library_entries(quote_lib_path: Union[str, Path]) -> List[Dict[str, Any]]:
    """
    Load user-provided《圣经库》(`.xlsx` or `.docx` 3-col CN/EN/Target or 4-col Ref/CN/EN/Target).
    """
    p = Path(quote_lib_path).resolve()
    if not p.is_file():
        raise FileNotFoundError(f"找不到《圣经库》文件：{p}")

    raw_records: List[Tuple[str, str, str, str]] = []
    ref_hdr_toks = tuple(['ref', 'reference', '出处', '经文出处', '引文出处', '章节', '节', '书卷', 'citation'])
    cn_hdr_toks = tuple(['chinese', '中文', 'cn', '经文', '引文'])
    if p.suffix.lower() == ".docx":
        with zipfile.ZipFile(p, "r") as zf:
            docx_xml_utils._validate_docx_zip(zf)
            xml_bytes = docx_xml_utils.read_docx_member_bounded(zf, "word/document.xml")
        root = docx_xml_utils.parse_safe_openxml_bytes(xml_bytes)
        for tr in root.findall(".//w:tbl/w:tr", NS):
            tcs = tr.findall("w:tc", NS)
            if len(tcs) < 3:
                continue
            cols = [_quote_mod._extract_cell_text_accepted(tc).strip() for tc in tcs]
            if len(cols) >= 4 and parse_classic_reference(cols[0]) is not None:
                raw_records.append((cols[0], cols[1], cols[2], cols[3]))
            else:
                raw_records.append(("", cols[0], cols[1], cols[2]))
    else:
        wb = read_xlsx_workbook(p, include_hidden=False)
        for sh in wb["sheets"]:
            rows = sh["rows"]
            if not rows:
                continue
            hdr_idx, col_map = detect_script_columns(rows)
            # Also detect explicit Ref column if present
            ref_ci = None
            if hdr_idx >= 0:
                for ci, cell in enumerate(rows[hdr_idx]):
                    tok = _clean_header_token(str(cell.get("value", "") or ""))
                    if tok in ref_hdr_toks:
                        ref_ci = ci
                        break
            start_i = hdr_idx + 1 if hdr_idx >= 0 else 0
            for r in rows[start_i:]:
                vals = [str(c.get("value", "") or "").strip() for c in r]
                if not any(vals):
                    continue
                if hdr_idx >= 0 and "cn" in col_map:
                    cn_v = vals[col_map["cn"]] if col_map["cn"] < len(vals) else ""
                    en_v = vals[col_map["en"]] if ("en" in col_map and col_map["en"] < len(vals)) else ""
                    tg_v = vals[col_map["target"]] if ("target" in col_map and col_map["target"] < len(vals)) else ""
                    rf_v = vals[ref_ci] if (ref_ci is not None and ref_ci < len(vals)) else ""
                else:
                    if len(vals) >= 4 and parse_classic_reference(vals[0]) is not None:
                        rf_v, cn_v, en_v, tg_v = vals[0], vals[1], vals[2], vals[3]
                    elif len(vals) >= 3:
                        rf_v, cn_v, en_v, tg_v = "", vals[0], vals[1], vals[2]
                    elif len(vals) == 2:
                        rf_v, cn_v, en_v, tg_v = "", vals[0], "", vals[1]
                    else:
                        continue
                # Skip accidental header text
                if _clean_header_token(cn_v) in cn_hdr_toks:
                    continue
                if cn_v:
                    raw_records.append((rf_v, cn_v, en_v, tg_v))

    entries: List[Dict[str, Any]] = []
    for ref_s, cn_s, en_s, tgt_s in raw_records:
        parsed = parse_classic_reference(ref_s) or parse_classic_reference(cn_s) or parse_classic_reference(en_s)
        cn_clean, _ = _strip_introducer_and_quotes(cn_s)
        entries.append({
            "ref_raw": ref_s or (parsed[4] if parsed else ""),
            "parsed_ref": parsed[:4] if parsed else None,
            "cn_raw": cn_s,
            "cn_t2s": t2s(cn_s),
            "cn_core": cn_clean,
            "cn_loose": normalize_cn_loose_t2s(cn_s),
            "cn_core_loose": normalize_cn_loose_t2s(cn_clean),
            "en_raw": en_s,
            "target_raw": tgt_s,
        })

    # Synthesize contiguous verse-range combinations (2..6 verses) for single-verse entries
    by_book_chap: Dict[Tuple[str, int], List[Dict[str, Any]]] = {}
    for ent in entries:
        pr = ent["parsed_ref"]
        if pr is not None and pr[2] == pr[3]:
            by_book_chap.setdefault((pr[0], pr[1]), []).append(ent)

    synthesized: List[Dict[str, Any]] = []
    for (bk, ch), ch_list in by_book_chap.items():
        ch_list.sort(key=lambda e: e["parsed_ref"][2])
        for i in range(len(ch_list)):
            for span_len in range(2, 7):
                if i + span_len > len(ch_list):
                    break
                sub = ch_list[i : i + span_len]
                # Ensure consecutive verse numbers
                ok_seq = all(sub[k]["parsed_ref"][2] + 1 == sub[k + 1]["parsed_ref"][2] for k in range(len(sub) - 1))
                if not ok_seq:
                    break
                v0 = sub[0]["parsed_ref"][2]
                v1 = sub[-1]["parsed_ref"][2]
                comb_cn = "".join(x["cn_raw"] for x in sub)
                comb_en = " ".join(x["en_raw"] for x in sub if x["en_raw"])
                comb_tg = " ".join(x["target_raw"] for x in sub if x["target_raw"])
                comb_core, _ = _strip_introducer_and_quotes(comb_cn)
                synthesized.append({
                    "ref_raw": f"{bk} {ch}:{v0}-{v1}",
                    "parsed_ref": (bk, ch, v0, v1),
                    "cn_raw": comb_cn,
                    "cn_t2s": t2s(comb_cn),
                    "cn_core": comb_core,
                    "cn_loose": normalize_cn_loose_t2s(comb_cn),
                    "cn_core_loose": normalize_cn_loose_t2s(comb_core),
                    "en_raw": comb_en,
                    "target_raw": comb_tg,
                })

    return entries + synthesized


def _attempt_sentence_extract_quote(
    script_cn_core: str,
    lib_cn: str,
    lib_en: str,
    lib_target: str,
) -> Tuple[str, str, bool, str]:
    """
    When library entry has more sentences/clauses than the script (`库比中文多`),
    attempt unambiguous sentence-level extraction for EN and Target Language.
    Returns `(extracted_en, extracted_target, extracted_ok, note)`.
    """
    q_loose = normalize_cn_loose_t2s(script_cn_core)
    if not q_loose:
        return lib_en, lib_target, False, "未截取（保持全条引文库译文）"

    # Case A: Library has an introducer prefix or extra sentence, and sentences align 1-to-1
    lib_cn_sents = _split_sentences_keep_raw(t2s(lib_cn))
    lib_en_sents = _split_sentences_keep_raw(lib_en)
    lib_tg_sents = _split_sentences_keep_raw(lib_target)

    if len(lib_cn_sents) > 1 and len(lib_cn_sents) == len(lib_en_sents) == len(lib_tg_sents):
        matched_idxs: List[int] = []
        for idx, cs in enumerate(lib_cn_sents):
            cs_core, _ = _strip_introducer_and_quotes(cs)
            cs_l = normalize_cn_loose_t2s(cs_core)
            if not cs_l:
                continue
            if cs_l in q_loose or q_loose in cs_l:
                matched_idxs.append(idx)
            else:
                sim = difflib.SequenceMatcher(None, cs_l, q_loose, autojunk=False).ratio()
                if sim >= 0.78:
                    matched_idxs.append(idx)
        if matched_idxs and len(matched_idxs) < len(lib_cn_sents):
            ext_en = " ".join(lib_en_sents[i] for i in matched_idxs)
            ext_tg = " ".join(lib_tg_sents[i] for i in matched_idxs)
            return ext_en, ext_tg, True, f"已按句号边界精确截取第 {','.join(str(i + 1) for i in matched_idxs)}/{len(lib_cn_sents)} 句"

    # Case B: Single Chinese sentence where library begins with narrative introducer
    lib_core, lib_had_intro = _strip_introducer_and_quotes(lib_cn)
    if lib_had_intro and normalize_cn_loose_t2s(lib_core) == q_loose:
        en_core = _INTRODUCER_EN_RE.sub("", lib_en).strip().strip(_OUTER_QUOTE_CHARS).strip()
        # Strip target introducer up to first colon + quote if unambiguous
        m_tg = re.match(r'^[^:„"“]{2,60}:\s*[„"“]?(.+?)[”"]?\s*$', lib_target.strip())
        if en_core and m_tg:
            return en_core, m_tg.group(1).strip(), True, "已剥离库句首叙述引导语精确截取"

    return lib_en, lib_target, False, "句数/断句无法一对一消歧，已附完整《圣经库》条文供人工复核"


def match_classic_block_to_library(
    blk: Dict[str, Any],
    entries: Sequence[Dict[str, Any]],
    enable_sentence_extract: bool = True,
) -> Dict[str, Any]:
    scr_cn_t2s = blk["cn_t2s"]
    scr_core, scr_had_intro = _strip_introducer_and_quotes(scr_cn_t2s)
    scr_loose = normalize_cn_loose_t2s(scr_cn_t2s)
    scr_core_loose = normalize_cn_loose_t2s(scr_core)
    scr_ref = blk.get("parsed_ref")

    best_entry: Optional[Dict[str, Any]] = None
    best_score = 0.0

    for ent in entries:
        ref_bonus = 0.0
        if scr_ref is not None and ent["parsed_ref"] is not None:
            if scr_ref == ent["parsed_ref"]:
                ref_bonus = 0.45
            elif scr_ref[0] == ent["parsed_ref"][0] and scr_ref[1] == ent["parsed_ref"][1]:
                if not (scr_ref[3] < ent["parsed_ref"][2] or scr_ref[2] > ent["parsed_ref"][3]):
                    ref_bonus = 0.25

        el = ent["cn_core_loose"] or ent["cn_loose"]
        if not el or not scr_core_loose:
            if ref_bonus >= 0.45:
                sc = ref_bonus
            else:
                continue
        else:
            if el == scr_core_loose:
                sim = 1.0
            elif scr_core_loose in el or el in scr_core_loose:
                sim = min(len(scr_core_loose), len(el)) / max(len(scr_core_loose), len(el))
                # Boost containment when ref matches or long overlap
                sim = 0.72 + 0.28 * sim
            else:
                sim = difflib.SequenceMatcher(None, scr_core_loose, el, autojunk=False).ratio()
            sc = sim + ref_bonus

        if sc > best_score:
            best_score = sc
            best_entry = ent

    if best_entry is None or best_score < 0.56:
        return {
            "status": "未找到",
            "entry": None,
            "extracted_en": "",
            "extracted_target": "",
            "note": "《圣经库》中未找到匹配条目",
            "score": round(best_score, 4),
        }

    lib_cn = best_entry["cn_t2s"]
    lib_core = best_entry["cn_core"]
    lib_loose = best_entry["cn_loose"]
    lib_core_loose = best_entry["cn_core_loose"]
    lib_en = best_entry["en_raw"]
    lib_tgt = best_entry["target_raw"]

    scr_sents = split_cn_sentences(scr_core)
    lib_sents = split_cn_sentences(lib_core)

    # Determine exact status
    if normalize_cn_t2s(scr_cn_t2s) == normalize_cn_t2s(lib_cn):
        status = "完全一致"
        ext_en, ext_tgt, note = lib_en, lib_tgt, "中文字句完全一致"
    elif scr_core_loose == lib_core_loose:
        status = "标点或前缀差异"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = "核心字词一致（仅含引语前缀或标点/引号差异）"
    elif (scr_core_loose in lib_core_loose and len(lib_core_loose) > len(scr_core_loose) + 2) or (
        len(lib_sents) > len(scr_sents) and len(scr_core_loose) < len(lib_core_loose)
    ):
        status = "库比中文多"
        if enable_sentence_extract:
            ext_en, ext_tgt, ok_ex, ex_note = _attempt_sentence_extract_quote(scr_core, lib_cn, lib_en, lib_tgt)
            note = f"《圣经库》包含更多字句（库 {len(lib_sents)} 句 vs 剧本 {len(scr_sents)} 句）；{ex_note}"
        else:
            ext_en, ext_tgt = lib_en, lib_tgt
            note = f"《圣经库》包含更多字句（库 {len(lib_sents)} 句 vs 剧本 {len(scr_sents)} 句）"
    elif (lib_core_loose in scr_core_loose and len(scr_core_loose) > len(lib_core_loose) + 2) or (
        len(scr_sents) > len(lib_sents) and len(scr_core_loose) > len(lib_core_loose)
    ):
        status = "库比中文少"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = f"剧本引用多于《圣经库》单条范围（剧本 {len(scr_sents)} 句 vs 库 {len(lib_sents)} 句），需核对漏句"
    elif scr_loose != lib_loose and difflib.SequenceMatcher(None, scr_core_loose, lib_core_loose).ratio() >= 0.88:
        status = "标点或前缀差异"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = "存在前缀、标点或个别虚词差异"
    else:
        status = "库比中文多" if len(lib_core_loose) > len(scr_core_loose) else "库比中文少"
        ext_en, ext_tgt = lib_en, lib_tgt
        note = f"相似度 {best_score:.2f}，请人工核对引文边界"

    return {
        "status": status,
        "entry": best_entry,
        "extracted_en": ext_en,
        "extracted_target": ext_tgt,
        "note": note,
        "score": round(best_score, 4),
    }


def _render_classic_quote_trilingual_docx(
    matched_items: Sequence[Dict[str, Any]],
    out_path: Path,
    target_font: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    col_w = (4368, 5096, 5096)  # 3 columns on Landscape A4 (14560 dxa)

    for idx, item in enumerate(matched_items):
        blk = item["block"]
        res = item["match"]
        ent = res["entry"]
        cit = blk.get("citation_text") or (ent["ref_raw"] if ent else "") or f"引文 #{idx + 1}"
        heading_txt = f"{idx + 1}. {cit}  [{res['status']}]"
        body.append(_quote_mod._make_article_heading_paragraph(heading_txt, space_before=60 if idx == 0 else 160))

        tbl = _quote_mod._make_bordered_table(col_w)
        tr = ET.SubElement(tbl, f"{W}tr")
        cn_disp = ent["cn_raw"] if ent else blk["cn_raw"]
        en_disp = res["extracted_en"] or (ent["en_raw"] if ent else blk["en_raw"])
        tg_disp = res["extracted_target"] or (ent["target_raw"] if ent else blk["target_raw"])
        tr.append(_make_movie_shaded_cell(col_w[0], cn_disp, (), is_english=False))
        tr.append(_make_movie_shaded_cell(col_w[1], en_disp, (), is_english=True))
        tr.append(_make_movie_shaded_cell(col_w[2], tg_disp, (), is_english=False, font_name=target_font))
        body.append(tbl)

    if not matched_items:
        body.append(_quote_mod._make_article_heading_paragraph("未在剧本中检出圣经经文段落", space_before=60))

    body.append(ET.Element(f"{W}p"))
    _quote_mod._append_landscape_sectpr(body)
    return _quote_mod._write_standard_word_package(out_path, doc_root)


def run_movie_classic_quotes_pipeline(
    script_path: Union[str, Path],
    quote_lib_path: Union[str, Path],
    output_dir: Union[str, Path],
    enable_sentence_extract: bool = True,
    oauth: Optional[_sheets_mod.GoogleOAuthManager] = None,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """Function 6B — 电影剧本圣经经文提取与《圣经库》匹配（支持本地文件与 Google 链接，导出 .xlsx 与 三列 .docx）。"""
    t0 = time.perf_counter()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")

    res_script = resolve_movie_source(script_path, oauth=oauth, log_fn=log_fn)
    res_qlib = resolve_movie_source(quote_lib_path, oauth=oauth, log_fn=log_fn)
    try:
        inp_p = res_script.local_path
        lib_p = res_qlib.local_path
        if progress_fn:
            progress_fn(10.0, "正在从剧本提取圣经经文段落...")
        blocks = extract_script_classic_quote_blocks(inp_p, preferred_sheet_name=res_script.preferred_sheet_name)
        if log_fn:
            log_fn(f"📖 电影剧本圣经经文提取完成：共 {len(blocks)} 段")

        if progress_fn:
            progress_fn(30.0, "正在加载目标语种《圣经库》...")
        entries = load_classic_quote_library_entries(lib_p)
        if log_fn:
            log_fn(f"📚 《圣经库》加载完成：共 {len(entries)} 条（含连续节合并条目）")

        if progress_fn:
            progress_fn(55.0, "正在比对圣经经文并检测句数差异...")
        items: List[Dict[str, Any]] = []
        status_counts: Dict[str, int] = {
            "完全一致": 0,
            "标点或前缀差异": 0,
            "库比中文多": 0,
            "库比中文少": 0,
            "未找到": 0,
        }
        for blk in blocks:
            res = match_classic_block_to_library(blk, entries, enable_sentence_extract=enable_sentence_extract)
            st = res["status"]
            status_counts[st] = status_counts.get(st, 0) + 1
            items.append({"block": blk, "match": res})
            if log_fn:
                log_fn(f"  [{blk['line_range']}] {blk.get('citation_text') or '引文'} -> {st}（{res['note']}）")

        if progress_fn:
            progress_fn(80.0, "正在导出圣经匹配 .xlsx 与 3 列 .docx...")
        safe_stem = docx_xml_utils.sanitize_filename_part(
            res_script.display_name or inp_p.stem, fallback="MovieQuotes", max_len=90
        )
        script_disp = res_script.display_name or inp_p.name
        qlib_disp = res_qlib.display_name or lib_p.name
    finally:
        res_script.cleanup()
        res_qlib.cleanup()

    detail_rows: List[Tuple[Sequence[Any], int]] = [
        (
            (
                "序号",
                "行号/时间码",
                "出处",
                "状态标识",
                "剧本中文",
                "引文库中文",
                "引文库英文 (匹配/截取)",
                "引文库外文 (匹配/截取)",
                "引文库完整外文",
                "剧本原英文",
                "剧本原外文",
                "差异与截取说明",
            ),
            1,
        )
    ]
    style_for_status = {
        "完全一致": 5,
        "标点或前缀差异": 6,
        "库比中文多": 3,
        "库比中文少": 3,
        "未找到": 4,
    }
    for idx, it in enumerate(items, start=1):
        blk = it["block"]
        res = it["match"]
        ent = res["entry"]
        st = res["status"]
        detail_rows.append(
            (
                (
                    str(idx),
                    f"{blk['line_range']} ({blk['time_range']})".strip(" ()"),
                    blk.get("citation_text") or (ent["ref_raw"] if ent else ""),
                    st,
                    blk["cn_raw"],
                    ent["cn_raw"] if ent else "",
                    res["extracted_en"],
                    res["extracted_target"],
                    ent["target_raw"] if ent else "",
                    blk["en_raw"],
                    blk["target_raw"],
                    res["note"],
                ),
                style_for_status.get(st, 0),
            )
        )

    summary_rows: List[Tuple[Sequence[Any], int]] = [
        (("统计项目", "数量 / 说明"), 1),
        (("剧本文档", script_disp), 0),
        (("《圣经库》文件", qlib_disp), 0),
        (("提取引文总段数", str(len(blocks))), 0),
        (("完全一致", str(status_counts["完全一致"])), 5),
        (("标点或前缀差异", str(status_counts["标点或前缀差异"])), 6),
        (("库比中文多", str(status_counts["库比中文多"])), 3),
        (("库比中文少", str(status_counts["库比中文少"])), 3),
        (("未找到", str(status_counts["未找到"])), 4 if status_counts["未找到"] > 0 else 5),
    ]

    xlsx_out = write_xlsx_workbook(
        out_d / f"{safe_stem}_圣经匹配_{eff_date}.xlsx",
        [
            {
                "name": "引文匹配明细",
                "rows": detail_rows,
                "col_widths": (7, 22, 18, 16, 38, 38, 42, 42, 42, 36, 36, 38),
            },
            {
                "name": "匹配状态汇总",
                "rows": summary_rows,
                "col_widths": (28, 45),
            },
        ],
    )
    docx_out = _render_classic_quote_trilingual_docx(
        items,
        out_d / f"{safe_stem}_圣经匹配_{eff_date}.docx",
    )

    if progress_fn:
        progress_fn(100.0, "6B 电影剧本圣经匹配完成")
    if log_fn:
        log_fn(
            f"✅ 6B 完成：共 {len(blocks)} 段 | 一致 {status_counts['完全一致']} | 标点/前缀 {status_counts['标点或前缀差异']} | "
            f"库多 {status_counts['库比中文多']} | 库少 {status_counts['库比中文少']} | 未找到 {status_counts['未找到']} "
            f"（耗时 {time.perf_counter() - t0:.2f}s）"
        )

    return {
        "total_blocks": len(blocks),
        "status_counts": status_counts,
        "items": items,
        "xlsx_path": str(xlsx_out),
        "docx_path": str(docx_out),
        "saved_files": [str(xlsx_out), str(docx_out)],
        "elapsed_sec": round(time.perf_counter() - t0, 2),
    }


# ---------------------------------------------------------------------------
# 8. Line-by-Line & Paragraph-by-Paragraph Alignment Helpers (for 9A & 9B)
# ---------------------------------------------------------------------------

def _tokenize_unicode_spans(text: str) -> List[Tuple[int, int, str]]:
    """Tokenize arbitrary Unicode script text into `(start, end, lower_word)` spans."""
    out: List[Tuple[int, int, str]] = []
    for m in _WORD_TOK_RE.finditer(text or ""):
        out.append((m.start(), m.end(), m.group(0).lower().replace("’", "'")))
    return out


def _locate_target_span_in_lib(
    lib_tgt: str,
    script_tgt_lines: Sequence[str],
    en_span: Tuple[int, int],
    lib_en_len: int,
) -> Tuple[int, int]:
    """Locate `[tgt_s, tgt_e)` in `lib_tgt` matching the block's foreign lines (or proportional fallback)."""
    n_t = len(lib_tgt or "")
    if n_t == 0:
        return (0, 0)
    if lib_en_len > 0 and en_span[0] <= 1 and en_span[1] >= lib_en_len - 1:
        return (0, n_t)

    joined_scr = " ".join(ln.strip() for ln in script_tgt_lines if ln and ln.strip())
    q_toks = [t[2] for t in _tokenize_unicode_spans(joined_scr)]
    l_toks = _tokenize_unicode_spans(lib_tgt)
    if q_toks and l_toks:
        l_words = [t[2] for t in l_toks]
        m_len = len(q_toks)
        win = min(len(l_words), max(m_len + 20, int(m_len * 1.35)))
        step = max(1, m_len // 5)
        offsets = list(range(0, max(1, len(l_words) - win + 1), step))
        if len(l_words) > win and (len(l_words) - win) not in offsets:
            offsets.append(len(l_words) - win)

        exp_r0 = (en_span[0] / lib_en_len) if lib_en_len > 0 else 0.0
        exp_r1 = (en_span[1] / lib_en_len) if lib_en_len > 0 else 1.0
        best_sc = 0.0
        best_range: Optional[Tuple[int, int, float]] = None
        for w0 in offsets:
            sub = l_words[w0 : w0 + win]
            sm = difflib.SequenceMatcher(None, q_toks, sub, autojunk=False)
            blocks = _quote_mod._prune_outlier_edge_blocks([b for b in sm.get_matching_blocks() if b.size > 0], max_small_size=2)
            if not blocks:
                continue
            matched = sum(b.size for b in blocks)
            rec = matched / max(1, m_len)
            if rec < 0.40:
                continue
            t_s = w0 + blocks[0].b
            t_e = w0 + blocks[-1].b + blocks[-1].size - 1
            f1 = (2.0 * matched) / (m_len + max(1, t_e - t_s + 1))
            r0 = l_toks[t_s][0] / n_t
            r1 = l_toks[t_e][1] / n_t
            sc = f1 - 0.16 * (abs(r0 - exp_r0) + abs(r1 - exp_r1))
            if sc > best_sc:
                best_sc = sc
                best_range = (t_s, t_e, rec)
        if best_range is not None and best_range[2] >= 0.42:
            s_char = l_toks[best_range[0]][0]
            e_char = l_toks[best_range[1]][1]
            while e_char < n_t and lib_tgt[e_char] in ".?!;:,\"”’»)":
                e_char += 1
            return (s_char, e_char)

    # Proportional sentence fallback
    r0 = max(0.0, min(1.0, en_span[0] / max(1, lib_en_len)))
    r1 = max(r0, min(1.0, en_span[1] / max(1, lib_en_len)))
    sents = [(m.start(), m.end()) for m in re.finditer(r"[^.?!;\n]+[.?!;\"”’]*\s*", lib_tgt)]
    if sents:
        est_a = int(round(r0 * n_t))
        est_b = max(est_a + 1, int(round(r1 * n_t)))
        picked = [sp for sp in sents if sp[1] > est_a and sp[0] < est_b]
        if picked:
            return picked[0][0], picked[-1][1]
    return (int(round(r0 * n_t)), int(round(r1 * n_t)))


def _slice_lib_span_by_lines(
    lib_sub: str,
    script_lines: Sequence[str],
    is_english: bool = True,
) -> List[str]:
    """
    Slice `lib_sub` into `len(script_lines)` monotonic per-line slices aligned to `script_lines`.
    """
    k = len(script_lines)
    if k == 0:
        return []
    if k == 1:
        return [lib_sub.strip()]
    if not lib_sub.strip():
        return [""] * k

    # Build script token stream tagged with line index
    scr_tok_words: List[str] = []
    scr_tok_line: List[int] = []
    for li, ln in enumerate(script_lines):
        clean_ln = _CITATION_TAIL_RE.sub("", ln or "").strip()
        if is_english:
            clean_ln = _FOOTNOTE_TAG_RE.sub("", _PRONOUN_TAG_RE.sub("", clean_ln))
        for _, _, w in _tokenize_unicode_spans(clean_ln):
            scr_tok_words.append(w)
            scr_tok_line.append(li)

    lib_toks = _tokenize_unicode_spans(lib_sub)
    if not scr_tok_words or not lib_toks:
        # Proportional split fallback by character length
        weights = [max(1, len((ln or "").strip())) for ln in script_lines]
        tot_w = sum(weights)
        out: List[str] = []
        pos = 0
        for wi, w in enumerate(weights):
            if wi == k - 1:
                out.append(lib_sub[pos:].strip())
            else:
                tgt_pos = pos + int(round(len(lib_sub) * (w / tot_w)))
                # Snap to whitespace
                while tgt_pos < len(lib_sub) and not lib_sub[tgt_pos].isspace():
                    tgt_pos += 1
                out.append(lib_sub[pos:tgt_pos].strip())
                pos = tgt_pos
        return out

    lib_words = [t[2] for t in lib_toks]
    sm = difflib.SequenceMatcher(None, scr_tok_words, lib_words, autojunk=False)
    line_min_tok: Dict[int, int] = {}
    line_max_tok: Dict[int, int] = {}
    for b in sm.get_matching_blocks():
        if b.size <= 0:
            continue
        for off in range(b.size):
            li = scr_tok_line[b.a + off]
            lj = b.b + off
            if li not in line_min_tok or lj < line_min_tok[li]:
                line_min_tok[li] = lj
            if li not in line_max_tok or lj > line_max_tok[li]:
                line_max_tok[li] = lj

    # Fill boundaries monotonically across all k lines
    starts: List[Optional[int]] = [None] * k
    ends: List[Optional[int]] = [None] * k
    for i in range(k):
        if i in line_min_tok:
            starts[i] = lib_toks[line_min_tok[i]][0]
            e_idx = lib_toks[line_max_tok[i]][1]
            while e_idx < len(lib_sub) and lib_sub[e_idx] in ",.;:?!\"”’')]}、，。；：？！":
                e_idx += 1
            ends[i] = e_idx

    # Enforce monotonic start/end and interpolate missing lines
    starts[0] = 0
    ends[k - 1] = len(lib_sub)
    _SENT_GAP_DELIMS = ".?!;:。？！；：,，—"
    for i in range(k - 1):
        if ends[i] is not None and starts[i + 1] is not None:
            if ends[i] > starts[i + 1]:
                mid = (ends[i] + starts[i + 1]) // 2
                ends[i] = mid
                starts[i + 1] = mid
            elif ends[i] < starts[i + 1]:
                # Split unmatched gap at sentence/clause punctuation rather than dumping next-line start onto line i
                gap_s, gap_e = ends[i], starts[i + 1]
                prev_non_ws = lib_sub[:gap_s].rstrip()
                if prev_non_ws and prev_non_ws[-1] in _SENT_GAP_DELIMS:
                    starts[i + 1] = gap_s
                else:
                    gap_txt = lib_sub[gap_s:gap_e]
                    split_off = -1
                    for g_idx, g_ch in enumerate(gap_txt):
                        if g_ch in _SENT_GAP_DELIMS:
                            end_p = g_idx + 1
                            while end_p < len(gap_txt) and gap_txt[end_p] in "\"”’')]}、，。；：？！":
                                end_p += 1
                            split_off = end_p
                            break
                    if split_off >= 0:
                        ends[i] = gap_s + split_off
                        starts[i + 1] = gap_s + split_off
                    else:
                        ends[i] = gap_e
        elif ends[i] is not None and starts[i + 1] is None:
            starts[i + 1] = ends[i]
        elif ends[i] is None and starts[i + 1] is not None:
            ends[i] = starts[i + 1]

    # Interpolate any remaining None gaps
    i = 0
    while i < k:
        if ends[i] is not None:
            i += 1
            continue
        j = i
        while j < k and ends[j] is None:
            j += 1
        lo = starts[i] if starts[i] is not None else 0
        hi = starts[j + 1] if (j + 1 < k and starts[j + 1] is not None) else len(lib_sub)
        seg_weights = [max(1, len((script_lines[m] or "").strip())) for m in range(i, j + 1)]
        tot_sw = sum(seg_weights)
        cur_p = lo
        for m_off, sw in enumerate(seg_weights):
            idx_m = i + m_off
            starts[idx_m] = cur_p
            if idx_m == j:
                ends[idx_m] = hi
            else:
                nxt_p = cur_p + int(round((hi - lo) * (sw / tot_sw)))
                while nxt_p < hi and not lib_sub[nxt_p].isspace():
                    nxt_p += 1
                ends[idx_m] = min(hi, nxt_p)
                cur_p = ends[idx_m] or cur_p
        i = j + 1

    slices: List[str] = []
    for i in range(k):
        s_i = starts[i] if starts[i] is not None else 0
        e_i = ends[i] if ends[i] is not None else len(lib_sub)
        slices.append(lib_sub[s_i:e_i].strip())
    return slices


_SPEECH_DOUBLE_QUOTES_RE = re.compile(r'[“”„‟«»‹›「」『』"]')
_EDGE_SINGLE_QUOTE_RE = re.compile(
    r"(?<![A-Za-z0-9\u00C0-\u04FF])'(?=[A-Za-z0-9\u00C0-\u04FF\"“„«\s]|$)|(?<![A-Za-z0-9\u00C0-\u04FF])'"
)


def _strip_en_pronoun_tags(text: str) -> str:
    """Remove singular/plural pronoun markers `(s)` / `(pl)` everywhere (including `you(s)'ve`, `You(s),`, `your(pl)`)."""
    return _PRONOUN_TAG_RE.sub("", text or "")


def _strip_speech_quotes_preserve_apostrophe(text: str) -> str:
    """Strip outer/inline dialogue quotation marks (`\"...\"`, `„...“`, `«...»`) while preserving apostrophes (`man's`, `you've`)."""
    s = (text or "").replace("’", "'").replace("‘", "'").replace("‚", "'")
    s = _SPEECH_DOUBLE_QUOTES_RE.sub("", s)
    s = _EDGE_SINGLE_QUOTE_RE.sub("", s)
    # Strip trailing single quote right before sentence punctuation (e.g. `word'.`), unless plural possessive `s'`
    s = re.sub(r"(?<![sS])'(?=[.,;:?!—\-\s]|$)", "", s)
    return s


def _strip_spoken_introducers_for_line(
    cn_line: str,
    scr_en_line: str,
    lib_en_ref: str,
    scr_tgt_line: str,
    lib_tgt_ref: str,
) -> Tuple[str, str]:
    """
    Strip script-added speaker attribution lead-ins
    when they are added by the script dialogue and absent from the library paragraph.
    """
    eff_en = scr_en_line or ""
    eff_tgt = scr_tgt_line or ""
    had_en_intro = False
    m_en = _INTRODUCER_EN_RE.match(eff_en)
    if m_en and not _INTRODUCER_EN_RE.match(lib_en_ref or ""):
        eff_en = eff_en[m_en.end() :].lstrip()
        had_en_intro = True

    cn_t = t2s(cn_line or "").strip()
    had_cn_intro = bool(_INTRODUCER_CN_RE.match(cn_t))
    if (had_cn_intro or had_en_intro) and eff_tgt and lib_tgt_ref:
        m_tg = re.match(
            r'^[\s"“„«\'‘]*[^:：„"“«\n]{2,58}[:：,，]\s*(?=[„"“«「『\'‘]|[A-ZА-ЯЁ\u00C0-\u024F])',
            eff_tgt,
        )
        if m_tg:
            prefix_words = [t[2] for t in _tokenize_unicode_spans(m_tg.group(0))]
            lib_head_words = [t[2] for t in _tokenize_unicode_spans(lib_tgt_ref[: max(80, len(m_tg.group(0)) + 20)])]
            if prefix_words and prefix_words[:2] != lib_head_words[:2]:
                eff_tgt = eff_tgt[m_tg.end() :].lstrip()
    return eff_en, eff_tgt


def _norm_for_line_compare(text: str, is_english: bool = False) -> str:
    s = (text or "").strip()
    if is_english:
        s = _strip_en_pronoun_tags(s)
    else:
        # Even when `is_english` isn't explicitly passed, `(s)`/`(pl)` attached directly to `you`/`your` is always an English pronoun tag
        s = re.sub(r"\b(you(?:r|rs|rself|rselves)?)\s*\(\s*(?:s|pl)\s*\)", r"\1", s, flags=re.IGNORECASE)
    s = _FOOTNOTE_TAG_RE.sub("", s)
    s = _strip_speech_quotes_preserve_apostrophe(s)
    s = s.replace("--", "—").replace("–", "—")
    s = re.sub(r"\s*—\s*", " — ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _norm_words_only(text: str, is_english: bool = False) -> List[str]:
    s = _norm_for_line_compare(text, is_english=is_english)
    return [t[2] for t in _tokenize_unicode_spans(s)]


def _strip_word_edge_quotes(word: str) -> str:
    return (word or "").strip("\"'“”‘’„‚«»‹›")


def _format_word_diff_summary(
    old_txt: str,
    new_txt: str,
    is_english: bool = False,
) -> Tuple[str, float, float]:
    """
    Compute compact word-level diff summary between `old_txt` (script) and `new_txt` (latest library),
    ignoring `you(s)`/`you(pl)` pronoun tags, footnote tags, and dialogue quote wrappers.
    Returns `(diff_summary, similarity_ratio, changed_word_ratio)`.
    """
    old_w = re.findall(r"\S+", _norm_for_line_compare(old_txt, is_english=is_english))
    new_w = re.findall(r"\S+", _norm_for_line_compare(new_txt, is_english=is_english))
    if not old_w and not new_w:
        return "无变动", 1.0, 0.0
    if not old_w:
        return f"[+ {' '.join(new_w)}]", 0.0, 1.0
    if not new_w:
        return f"[- {' '.join(old_w)}]", 0.0, 1.0

    old_cmp = [_strip_word_edge_quotes(w).lower() for w in old_w]
    new_cmp = [_strip_word_edge_quotes(w).lower() for w in new_w]
    sm = difflib.SequenceMatcher(None, old_cmp, new_cmp, autojunk=False)
    ratio = sm.ratio()
    chunks: List[str] = []
    changed_tokens = 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        changed_tokens += max(i2 - i1, j2 - j1)
        if tag == "replace":
            chunks.append(f"[-{' '.join(old_w[i1:i2])} +{' '.join(new_w[j1:j2])}]")
        elif tag == "delete":
            chunks.append(f"[-{' '.join(old_w[i1:i2])}]")
        elif tag == "insert":
            chunks.append(f"[+{' '.join(new_w[j1:j2])}]")

    if not chunks:
        # Case/quote-only diff -> treat as no substantive wording change
        return "无变动", 1.0, 0.0
    chg_ratio = changed_tokens / max(len(old_w), len(new_w), 1)
    summary = " ; ".join(chunks)
    if len(summary) > 300:
        summary = summary[:297] + "..."
    return summary, round(ratio, 4), round(chg_ratio, 4)


# ---------------------------------------------------------------------------
# 9. Function 9A — 排查改编稿神话（行级差异登记）
# ---------------------------------------------------------------------------

def _render_adapted_diff_docx(
    changed_rows: Sequence[Dict[str, Any]],
    out_path: Path,
    target_font: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    body.append(_quote_mod._make_article_heading_paragraph("改编稿神话改动登记表", space_before=40))

    col_w = (900, 1400, 2100, 2540, 2540, 2540, 2540)  # 14560 dxa
    tbl = _quote_mod._make_bordered_table(col_w)

    hdr_tr = ET.SubElement(tbl, f"{W}tr")
    for w_i, h_txt in zip(col_w, ("Line/时间", "篇目与角色", "中文", "剧本英文 vs 最新英文", "英文变动", "剧本外文 vs 最新外文", "处理建议")):
        hdr_tr.append(_quote_mod._make_shaded_cell(w_i, h_txt, (), bold=True, first_line_indent=0, font_sz_half_pt="20", header_fill="E2E8F0"))

    for cr in changed_rows:
        tr = ET.SubElement(tbl, f"{W}tr")
        tr.append(_quote_mod._make_shaded_cell(col_w[0], f"{cr['line']}\n{cr['in_time']}", (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_quote_mod._make_shaded_cell(col_w[1], f"{cr['article_title']}\n[{cr['character']}]", (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_quote_mod._make_shaded_cell(col_w[2], cr["cn"], (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_quote_mod._make_shaded_cell(col_w[3], f"剧本：{cr['script_en']}\n总库：{cr['lib_en']}", (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_quote_mod._make_shaded_cell(col_w[4], cr["en_diff"], (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_make_movie_shaded_cell(col_w[5], f"剧本：{cr['script_tgt']}\n总库：{cr['lib_tgt']}\n变动：{cr['tgt_diff']}", (), font_name=target_font))
        tr.append(_quote_mod._make_shaded_cell(col_w[6], cr["suggestion"], (), first_line_indent=0, font_sz_half_pt="18"))
    body.append(tbl)

    if not changed_rows:
        body.append(_quote_mod._make_article_heading_paragraph("所有神话台词行均与最新三语总库一致，无改动", space_before=120))

    body.append(ET.Element(f"{W}p"))
    _quote_mod._append_landscape_sectpr(body)
    return _quote_mod._write_standard_word_package(out_path, doc_root)


def _is_pure_introducer_row(row: Dict[str, Any]) -> bool:
    cn_raw = t2s(row.get("cn", "") or "").strip()
    if cn_raw and _PURE_INTRODUCER_CN_LINE_RE.match(cn_raw):
        return True
    cn_rem, had_intro = _strip_introducer_and_quotes(cn_raw)
    if had_intro and not cn_rem:
        return True
    en_raw = (row.get("en", "") or "").strip()
    if en_raw:
        m_en = _INTRODUCER_EN_RE.match(en_raw)
        if m_en and not en_raw[m_en.end() :].strip(_OUTER_QUOTE_CHARS + " \t"):
            return True
    return False


def run_adapted_script_diff_pipeline(
    script_path: Union[str, Path],
    library_dir: Union[str, Path],
    output_dir: Union[str, Path],
    cn_col: str = "E",
    en_col: str = "F",
    target_col: str = "J",
    api_key: Any = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    enable_ai: bool = True,
    strict_ai: bool = False,
    oauth: Optional[_sheets_mod.GoogleOAuthManager] = None,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    """
    Function 9A — 排查改编稿神话（行级差异登记）:
      - Supports local `.xlsx`/`.docx` files AND direct Google Sheets / Google Docs / Google Drive links!
      - Defaults to recognizing columns `E` (Chinese), `F` (English), `J` (Target Language) (customizable)
      - Maps contiguous blocks (including multi-paragraph blocks) to latest trilingual library via T2S + English anchor fallback
      - Ignores `you` <-> `you(s)`/`you(pl)`/`you(s)'ve` pronoun markers, speaker introducers, and dialogue quote wrappers
      - Diffs line-by-line, skips identical lines, and outputs `改编稿神话改动登记表.xlsx` & `.docx`
    """
    t0 = time.perf_counter()
    lib_p = Path(library_dir).resolve()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)

    col_overrides = {
        "cn": (cn_col or "").strip(),
        "en": (en_col or "").strip(),
        "target": (target_col or "").strip(),
    }

    eff_date = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")

    resolved_src = resolve_movie_source(script_path, oauth=oauth, log_fn=log_fn)
    try:
        inp_p = resolved_src.local_path
        script_disp_name = resolved_src.display_name or inp_p.name
        m9a_safe_stem = docx_xml_utils.sanitize_filename_part(
            resolved_src.display_name or inp_p.stem, fallback="AdaptedScript", max_len=90
        )
        m9a_doc_title = _resolve_doc_title(resolved_src.display_name, inp_p.stem)
        if progress_fn:
            progress_fn(10.0, "正在提取改编稿神话行（默认识别 E/F/J 列）...")
        if inp_p.suffix.lower() == ".docx":
            raw_doc_blocks = _extract_mode_a_docx_blocks(inp_p)
            blocks = []
            for db in raw_doc_blocks:
                db_copy = dict(db)
                db_copy["rows"] = [{
                    "line": db.get("line_range", ""),
                    "in_time": "",
                    "out_time": "",
                    "character": "",
                    "cn": db.get("merged_cn_raw", ""),
                    "cn_t2s": db.get("merged_cn_t2s", ""),
                    "en": db.get("merged_en", ""),
                    "target": db.get("merged_target", ""),
                    "adaptation": "",
                    "filter": "",
                }]
                blocks.append(db_copy)
            skipped_mentions = 0
        else:
            ext_res = extract_script_quote_blocks(
                inp_p,
                skip_book_mention_dialogue=True,
                preferred_sheet_name=resolved_src.preferred_sheet_name,
                col_overrides=col_overrides,
                use_adaptation_fallback=False,
                log_fn=log_fn,
            )
            blocks = ext_res["blocks"]
            skipped_mentions = ext_res["skipped_book_mentions"]
        if log_fn:
            col_desc = f"中文={col_overrides['cn'] or '自动'}/英文={col_overrides['en'] or '自动'}/外文={col_overrides['target'] or '自动'}"
            log_fn(
                f"🎬 提取改编稿神话块：{len(blocks)} 块（识别列 {col_desc}；已跳过 {skipped_mentions} 条纯书名对白）"
            )
    finally:
        resolved_src.cleanup()

    if progress_fn:
        progress_fn(28.0, "正在加载最新三语总库索引...")
    lib_idx = load_trilingual_library_index(lib_p, log_fn=log_fn)

    if progress_fn:
        progress_fn(52.0, "正在逐块定位段落并逐行比对英文与外文差异...")

    changed_rows: List[Dict[str, Any]] = []
    unmatched_blocks: List[Dict[str, Any]] = []
    total_lines_checked = 0
    identical_lines_skipped = 0

    matched_entries: List[Tuple[Dict[str, Any], Optional[Dict[str, Any]], List[Dict[str, Any]]]] = []
    ai_records: List[Dict[str, Any]] = []
    entry_idx_to_ai_idx: Dict[int, int] = {}

    for blk in blocks:
        sub_matches = match_block_to_library_multi(blk, lib_idx, use_adaptation_fallback=False)
        for sub_blk, m_res in sub_matches:
            rows = list(sub_blk.get("rows") or [])
            # Skip leading pure introducer row so it doesn't skew line alignment
            while len(rows) > 1 and _is_pure_introducer_row(rows[0]):
                rows = rows[1:]
                total_lines_checked += 1
                identical_lines_skipped += 1
            e_idx = len(matched_entries)
            matched_entries.append((sub_blk, m_res, rows))
            if m_res is not None:
                entry_idx_to_ai_idx[e_idx] = len(ai_records)
                ai_records.append({
                    "row": m_res["row"],
                    "merged_zh_spans": list(m_res["zh_spans"]),
                    "merged_en_spans": list(m_res["en_spans"]),
                    "merged_target_spans": [],
                })

    if ai_records and (enable_ai or strict_ai):
        align_movie_shaded_spans_with_ai(
            para_records=ai_records,
            api_key=api_key,
            model=model,
            api_mode=api_mode,
            rotation_mode=rotation_mode,
            enable_ai=enable_ai,
            align_target=bool(lib_idx.has_trilingual),
            strict_ai=strict_ai,
            log_fn=log_fn,
            progress_fn=progress_fn,
        )

    for e_idx, (blk, m_res, rows) in enumerate(matched_entries):
        total_lines_checked += len(rows)

        if m_res is None:
            unmatched_blocks.append(blk)
            for r in rows:
                changed_rows.append({
                    "line": r["line"],
                    "in_time": r["in_time"],
                    "out_time": r["out_time"],
                    "character": r["character"],
                    "article_title": blk.get("citation_hint") or "未匹配",
                    "cn": r["cn"],
                    "script_en": r["en"],
                    "lib_en": "【未在总库匹配到原文】",
                    "en_diff": "未匹配",
                    "script_tgt": r["target"],
                    "lib_tgt": "【未在总库匹配到原文】",
                    "tgt_diff": "未匹配",
                    "suggestion": "改动较大建议整段重摘",
                    "severity": "unmatched",
                })
            continue

        lib_row = m_res["row"]
        ai_rec = ai_records[entry_idx_to_ai_idx[e_idx]]
        eff_en_spans = ai_rec["merged_en_spans"] or m_res["en_spans"]
        lib_en_sub = " ".join(lib_row["en_text"][s:e].strip() for s, e in eff_en_spans if e > s)
        en_s, en_e = eff_en_spans[0][0], eff_en_spans[-1][1]

        raw_script_en_lines = [r["en"] for r in rows]
        raw_script_tgt_lines = [r["target"] for r in rows]

        eff_tgt_spans = ai_rec.get("merged_target_spans") or []
        if eff_tgt_spans and lib_row.get("target_text"):
            lib_tgt_sub = " ".join((lib_row.get("target_text", "") or "")[s:e].strip() for s, e in eff_tgt_spans if e > s)
        else:
            tgt_s, tgt_e = _locate_target_span_in_lib(
                lib_row.get("target_text", ""),
                raw_script_tgt_lines,
                (en_s, en_e),
                len(lib_row["en_text"]),
            )
            lib_tgt_sub = (lib_row.get("target_text", "") or "")[tgt_s:tgt_e]

        # Pre-strip spoken introducers before line slicing & diffing
        cmp_script_en_lines: List[str] = []
        cmp_script_tgt_lines: List[str] = []
        for r_idx_in_blk, r in enumerate(rows):
            s_en_clean, s_tgt_clean = _strip_spoken_introducers_for_line(
                r.get("cn", ""),
                r.get("en", ""),
                lib_en_sub if r_idx_in_blk == 0 else "",
                r.get("target", ""),
                lib_tgt_sub if r_idx_in_blk == 0 else "",
            )
            cmp_script_en_lines.append(s_en_clean)
            cmp_script_tgt_lines.append(s_tgt_clean)

        lib_en_slices = _slice_lib_span_by_lines(lib_en_sub, cmp_script_en_lines, is_english=True)
        lib_tgt_slices = _slice_lib_span_by_lines(lib_tgt_sub, cmp_script_tgt_lines, is_english=False)

        block_diffs_temp: List[Dict[str, Any]] = []
        major_lines_in_block = 0

        for r, raw_en_i, cmp_en_i, lib_en_i, raw_tgt_i, cmp_tgt_i, lib_tgt_i in zip(
            rows,
            raw_script_en_lines,
            cmp_script_en_lines,
            lib_en_slices,
            raw_script_tgt_lines,
            cmp_script_tgt_lines,
            lib_tgt_slices,
        ):
            # Re-verify introducer against the exact per-line slice as well (for mid-block speaker attributions)
            cmp_en_i, cmp_tgt_i = _strip_spoken_introducers_for_line(
                r.get("cn", ""), cmp_en_i, lib_en_i, cmp_tgt_i, lib_tgt_i
            )
            en_diff_str, en_sim, en_chg = _format_word_diff_summary(cmp_en_i, lib_en_i, is_english=True)
            if not raw_tgt_i.strip() and not lib_tgt_i.strip():
                tgt_diff_str, tgt_sim, tgt_chg = "无变动", 1.0, 0.0
            else:
                tgt_diff_str, tgt_sim, tgt_chg = _format_word_diff_summary(cmp_tgt_i, lib_tgt_i, is_english=False)

            if en_diff_str == "无变动" and tgt_diff_str == "无变动":
                identical_lines_skipped += 1
                continue

            is_major = (en_sim < 0.65 or en_chg > 0.40 or (lib_tgt_i and (tgt_sim < 0.65 or tgt_chg > 0.40)))
            if is_major:
                major_lines_in_block += 1

            block_diffs_temp.append({
                "line": r["line"],
                "in_time": r["in_time"],
                "out_time": r["out_time"],
                "character": r["character"],
                "article_title": lib_row["article_title"],
                "cn": r["cn"],
                "script_en": raw_en_i,
                "lib_en": lib_en_i,
                "en_diff": en_diff_str,
                "script_tgt": raw_tgt_i,
                "lib_tgt": lib_tgt_i,
                "tgt_diff": tgt_diff_str,
                "is_major": is_major,
            })

        block_heavy = len(rows) > 0 and (len(block_diffs_temp) / len(rows) > 0.55 or major_lines_in_block >= max(2, len(rows) // 2))
        for item in block_diffs_temp:
            sugg = "改动较大建议整段重摘" if (item["is_major"] or block_heavy) else "行级微调"
            item["suggestion"] = sugg
            item["severity"] = "major" if sugg.startswith("改动较大") else "minor"
            changed_rows.append(item)

    if progress_fn:
        progress_fn(82.0, "正在生成 改编稿神话改动登记表.xlsx 与 .docx...")

    xlsx_rows: List[Tuple[Sequence[Any], int]] = [
        (
            (
                "Line",
                "In Time",
                "Out Time",
                "Character",
                "Chinese",
                "剧本英文",
                "总库最新英文",
                "英文变动",
                "剧本外文",
                "总库最新外文",
                "外文变动",
                "处理建议",
            ),
            1,
        )
    ]
    for cr in changed_rows:
        st_id = 4 if cr["severity"] == "unmatched" else (3 if cr["severity"] == "major" else 6)
        xlsx_rows.append(
            (
                (
                    cr["line"],
                    cr["in_time"],
                    cr["out_time"],
                    cr["character"],
                    cr["cn"],
                    cr["script_en"],
                    cr["lib_en"],
                    cr["en_diff"],
                    cr["script_tgt"],
                    cr["lib_tgt"],
                    cr["tgt_diff"],
                    cr["suggestion"],
                ),
                st_id,
            )
        )

    summary_rows: List[Tuple[Sequence[Any], int]] = [
        (("核查项目", "统计结果"), 1),
        (("剧本文件", script_disp_name), 0),
        (("三语总库目录", lib_p.name), 0),
        (("引文总块数", str(len(blocks))), 0),
        (("总核对行数", str(total_lines_checked)), 0),
        (("跳过完全一致行数", str(identical_lines_skipped)), 5),
        (("登记改动行数", str(len(changed_rows))), 3 if changed_rows else 5),
        (("未匹配引文块数", str(len(unmatched_blocks))), 4 if unmatched_blocks else 5),
    ]

    xlsx_out = write_xlsx_workbook(
        out_d / "改编稿神话改动登记表.xlsx",
        [
            {
                "name": "改编稿神话改动登记表",
                "rows": xlsx_rows,
                "col_widths": (9, 14, 14, 18, 34, 40, 40, 34, 40, 40, 34, 24),
            },
            {
                "name": "汇总统计",
                "rows": summary_rows,
                "col_widths": (28, 46),
            },
        ],
    )
    docx_out = _render_adapted_diff_docx(changed_rows, out_d / "改编稿神话改动登记表.docx")
    saved_files: List[str] = [str(xlsx_out), str(docx_out)]

    # Also export 2-column CN+EN shaded base doc containing ONLY the complete paragraphs used by the adapted script
    shaded_cn_en_path = ""
    try:
        used_9a_map: Dict[Tuple[str, int, int], Dict[str, Any]] = {}
        for rec in ai_records:
            row_i = rec["row"]
            pk_i = _m9b_para_key(row_i)
            agg = used_9a_map.get(pk_i)
            if agg is None:
                agg = {
                    "row": row_i,
                    "merged_zh_spans": [],
                    "merged_en_spans": [],
                    "merged_target_spans": [],
                }
                used_9a_map[pk_i] = agg
            agg["merged_zh_spans"].extend(rec.get("merged_zh_spans") or ())
            agg["merged_en_spans"].extend(rec.get("merged_en_spans") or ())
        if used_9a_map:
            for agg in used_9a_map.values():
                agg["merged_zh_spans"] = _quote_mod._merge_intervals(agg["merged_zh_spans"])
                agg["merged_en_spans"] = _quote_mod._merge_intervals(agg["merged_en_spans"])
            shaded_p = render_movie_shaded_docx(
                list(used_9a_map.values()),
                out_d / f"{m9a_safe_stem}_改编稿中英底稿_标色版_{eff_date}.docx",
                include_target_col=False,
                doc_title=m9a_doc_title,
            )
            shaded_cn_en_path = str(shaded_p)
            saved_files.append(shaded_cn_en_path)
            if log_fn:
                log_fn(f"📄 9A 中英带底色底稿（仅含剧本用到 {len(used_9a_map)} 段）：{shaded_p.name}")
    except Exception as ex_9a_sh:
        if log_fn:
            log_fn(f"⚠️ 9A 中英带底色底稿导出异常（原登记表不受影响）：{ex_9a_sh}")

    if progress_fn:
        progress_fn(100.0, "9A 排查改编稿神话完成")
    if log_fn:
        log_fn(
            f"✅ 9A 完成：核对 {len(blocks)} 块 / {total_lines_checked} 行 | "
            f"跳过一致 {identical_lines_skipped} 行 | 登记改动 {len(changed_rows)} 行（耗时 {time.perf_counter() - t0:.2f}s）"
        )

    return {
        "total_blocks": len(blocks),
        "total_lines_checked": total_lines_checked,
        "identical_lines_skipped": identical_lines_skipped,
        "changed_lines_count": len(changed_rows),
        "unmatched_blocks": len(unmatched_blocks),
        "changed_rows": changed_rows,
        "xlsx_path": str(xlsx_out),
        "docx_path": str(docx_out),
        "shaded_cn_en_docx_path": shaded_cn_en_path,
        "saved_files": saved_files,
        "elapsed_sec": round(time.perf_counter() - t0, 2),
    }


# ---------------------------------------------------------------------------
# 10. Function 9B — 音频稿实质性改点双栏对比
# ---------------------------------------------------------------------------

def _render_audio_substantive_docx(
    diff_items: Sequence[Dict[str, Any]],
    out_path: Path,
    target_font: str = "",
) -> Path:
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    body.append(_quote_mod._make_article_heading_paragraph("音频稿实质性改点双栏对比表（英文组复核用）", space_before=40))

    col_w = (2200, 4180, 4180, 4000)  # 14560 dxa
    tbl = _quote_mod._make_bordered_table(col_w)
    hdr = ET.SubElement(tbl, f"{W}tr")
    for w_i, h_t in zip(col_w, ("序号 / 行号 / 篇目", "音频稿原英文 (Script English)", "总库最新英文 (Latest Library)", "变动摘要 & 对应外文")):
        hdr.append(_quote_mod._make_shaded_cell(w_i, h_t, (), bold=True, first_line_indent=0, font_sz_half_pt="20", header_fill="E2E8F0"))

    for item in diff_items:
        tr = ET.SubElement(tbl, f"{W}tr")
        meta = f"#{item['seq']} | Line {item['line_range']}\n{item['time_range']}\n《{item['article_title']}》\n{item['cn_preview']}"
        tr.append(_quote_mod._make_shaded_cell(col_w[0], meta, (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_quote_mod._make_shaded_cell(col_w[1], item["script_en"], (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_quote_mod._make_shaded_cell(col_w[2], item["lib_en"], (), is_english=True, first_line_indent=0, font_sz_half_pt="18"))
        extra = (
            f"英文变动：{item['en_diff']}\n\n"
            f"剧本外文：{item['script_tgt']}\n"
            f"总库外文：{item['lib_tgt']}\n"
            f"外文变动：{item['tgt_diff']}"
        )
        tr.append(_make_movie_shaded_cell(col_w[3], extra, (), font_name=target_font))
    body.append(tbl)

    if not diff_items:
        body.append(_quote_mod._make_article_heading_paragraph("未检出实质性英文改点（所有段落均与总库一致或仅标点差异）", space_before=120))

    body.append(ET.Element(f"{W}p"))
    _quote_mod._append_landscape_sectpr(body)
    return _quote_mod._write_standard_word_package(out_path, doc_root)


# ---------------------------------------------------------------------------
# 10b. Function 9B+ — 电影用到的中英外段落 / 全部中英底稿标色版 / 对应三语稿
# ---------------------------------------------------------------------------
#
# 颜色体系（严格复用零散改点 `docx_xml_utils.DEFAULT_CONFIG` + 6A 电影排查底纹）：
#   - 电影音频稿用到的总库片段（无论有无改点）：底纹 `#DDEBF7`（6A `MOVIE_SHD_MARK`）
#   - 英文（第 2 列）改句子 / 局部改点（UP）：黄色高亮 `col2_up_highlight` = yellow
#   - 英文（第 2 列）重新翻译 / 整句重译（RV）：青色高亮 `col2_rv_highlight` = cyan
#   - 外文（第 3 列）UP：浅蓝底纹 `col3_up_highlight` = shd:D9EEF7；RV：`col3_rv_highlight` = lightGray
#   - 中文（第 1 列）对应改点句：单下划线 `u:single`（零散改点 all_three 模式）
#   UP / RV 判定：音频稿英文（旧）→ 最新总库英文（新）逐句 diff，复用 `is_strict_rv_sentence`、
#   `promote_dense_sentence_runs_to_cyan`、`should_promote_region_to_cyan`、`bridge_single_unedited_sentence_in_cyan`、
#   `compute_precision_yellow`（黄色精确到改动词组 + ≤3 词间隙桥接）与 `apply_full_sentence_highlight`（青色整句）。

_DXU_CFG: Dict[str, Any] = dict(getattr(docx_xml_utils, "DEFAULT_CONFIG", {}) or {})
M9B_EN_UP_HL = str(_DXU_CFG.get("col2_up_highlight") or "yellow")
M9B_EN_RV_HL = str(_DXU_CFG.get("col2_rv_highlight") or "cyan")
M9B_TGT_UP_MARK = str(_DXU_CFG.get("col3_up_highlight") or "shd:D9EEF7")
M9B_TGT_RV_MARK = str(_DXU_CFG.get("col3_rv_highlight") or "lightGray")
M9B_CN_CHANGE_MARK = "u:single"
M9B_YELLOW_GAP_WORDS = 3

_M9B_KIND_RANK = {"none": 0, "punct": 1, "up": 2, "rv": 3}
_M9B_KIND_LABEL = {
    "none": "无实质改点（电影用到，#DDEBF7 底纹）",
    "punct": "仅标点/大小写差异（#DDEBF7 底纹）",
    "up": "改句子 / 局部改点（英文黄色 UP）",
    "rv": "重新翻译 / 整句重译（英文青色 RV）",
}
_M9B_DST_SENT_RE = re.compile(r"[^。！？!?.\n]+(?:[。！？!?.…]+[」』”’\"')）\]]*)?|[。！？!?.…]+[」』”’\"')）\]]*")


def _m9b_join_spans_with_map(text: str, spans: Sequence[Tuple[int, int]]) -> Tuple[str, List[Tuple[int, int, int]]]:
    """Join `text[s:e].strip()` pieces with single spaces; return `(joined, [(joined_off, orig_off, length), ...])`."""
    parts: List[str] = []
    pieces: List[Tuple[int, int, int]] = []
    pos = 0
    for s, e in spans:
        if e <= s:
            continue
        raw = (text or "")[s:e]
        stripped = raw.strip()
        if not stripped:
            continue
        lead = len(raw) - len(raw.lstrip())
        if parts:
            pos += 1
        pieces.append((pos, s + lead, len(stripped)))
        parts.append(stripped)
        pos += len(stripped)
    return " ".join(parts), pieces


def _m9b_map_joined_span(a: int, b: int, pieces: Sequence[Tuple[int, int, int]]) -> List[Tuple[int, int]]:
    out: List[Tuple[int, int]] = []
    for j0, o0, ln in pieces:
        ov_a = max(a, j0)
        ov_b = min(b, j0 + ln)
        if ov_b > ov_a:
            out.append((o0 + ov_a - j0, o0 + ov_b - j0))
    return out


def _m9b_trim_span(text: str, s: int, e: int) -> Optional[Tuple[int, int]]:
    while s < e and text[s].isspace():
        s += 1
    while e > s and text[e - 1].isspace():
        e -= 1
    return (s, e) if e > s else None


def _m9b_bridge_marks(text: str, marks: Sequence[Tuple[int, int, str]], max_gap_words: int = M9B_YELLOW_GAP_WORDS) -> List[Tuple[int, int, str]]:
    """Merge overlapping same-color marks; bridge yellow gaps of `<= max_gap_words` words (零散改点 8.3 规则)."""
    merged: List[Tuple[int, int, str]] = []
    for s, e, c in sorted(marks, key=lambda x: (x[0], x[1])):
        if merged and merged[-1][2] == c:
            ps, pe, _ = merged[-1]
            gap = text[pe:s] if s > pe else ""
            if s <= pe or not gap.strip() or (
                c == M9B_EN_UP_HL and "\n" not in gap and len(_EN_WORD_RE.findall(gap)) <= max_gap_words
            ):
                merged[-1] = (ps, max(pe, e), c)
                continue
        merged.append((s, e, c))
    return merged


def _classify_audio_en_change(
    old_en: str,
    new_en: str,
    ignore_trivial_punct: bool = True,
) -> Dict[str, Any]:
    """
    Classify script English (old, recorded) -> latest library English (new) exactly like 零散改点:
      returns `{"kind": none|punct|up|rv, "en_marks": [(s, e, yellow|cyan)], "sent_acts": [(s, e, none|yellow|cyan)]}`
      with all offsets inside `new_en`.
    """
    res: Dict[str, Any] = {"kind": "none", "en_marks": [], "sent_acts": []}
    if not (new_en or "").strip() or not (old_en or "").strip():
        return res
    if _norm_for_line_compare(old_en, is_english=True) == _norm_for_line_compare(new_en, is_english=True):
        return res
    if ignore_trivial_punct and _norm_words_only(old_en, is_english=True) == _norm_words_only(new_en, is_english=True):
        res["kind"] = "punct"
        return res

    du = docx_xml_utils
    ops = du.diff_tokens(old_en, new_en)
    sent_op_lists = du.segment_diff_into_sentences(ops)
    items: List[Dict[str, Any]] = []
    for s_ops in sent_op_lists:
        st = du.sentence_unit_stats(s_ops)
        if not st["has_edit"]:
            act = "none"
        elif du.is_strict_rv_sentence(st):
            act = "cyan"
        else:
            act = "yellow"
        if st["has_edit"]:
            s_ratio = float(st.get("change_ratio", 0.0))
            s_cw = max(int(st.get("del_words", 0)), int(st.get("ins_words", 0)))
            if s_cw <= 3 and s_ratio < 0.15 and act == "cyan":
                act = "yellow"
        items.append({**st, "ops": s_ops, "suggested_action": act})

    acts = [it["suggested_action"] for it in items]
    acts = du.promote_dense_sentence_runs_to_cyan(items, acts)
    if du.should_promote_region_to_cyan(items, acts, max_gap_words=M9B_YELLOW_GAP_WORDS):
        acts = ["cyan" if it.get("has_edit") else "none" for it in items]
    acts = du.bridge_single_unedited_sentence_in_cyan(items, acts, is_cn=False)

    toks: List[Tuple[str, str, Optional[str]]] = []
    sent_bounds: List[Tuple[int, int, str]] = []
    new_pos = 0
    idx = 0
    n_items = len(items)
    while idx < n_items:
        if acts[idx] == "cyan":
            c_ops: List[Tuple[str, str]] = []
            while idx < n_items and acts[idx] == "cyan":
                c_ops.extend(items[idx]["ops"])
                idx += 1
            toks.extend(du.apply_full_sentence_highlight(c_ops, M9B_EN_RV_HL))
        else:
            nc_ops: List[Tuple[str, str]] = []
            while idx < n_items and acts[idx] != "cyan":
                it = items[idx]
                if not it.get("has_edit") or acts[idx] == "none":
                    for k, t in it["ops"]:
                        if du.is_pure_pronoun_tag_op(k, t):
                            nc_ops.append((k, t))
                        elif k != "del":
                            nc_ops.append(("eq", t))
                else:
                    nc_ops.extend(it["ops"])
                idx += 1
            for k, t, hl in du.compute_precision_yellow(nc_ops, max_gap_words=M9B_YELLOW_GAP_WORDS):
                toks.append((k, t, M9B_EN_UP_HL if hl == "yellow" else None))

    raw_marks: List[Tuple[int, int, str]] = []
    for k, t, hl in toks:
        if k == "del":
            continue
        if hl and not du.is_pure_pronoun_tag_op(k, t):
            raw_marks.append((new_pos, new_pos + len(t), hl))
        new_pos += len(t)

    s_pos = 0
    for it, act in zip(items, acts):
        s_len = sum(len(t) for k, t in it["ops"] if k != "del")
        tr = _m9b_trim_span(new_en, s_pos, min(len(new_en), s_pos + s_len))
        if tr:
            sent_bounds.append((tr[0], tr[1], act if it.get("has_edit") or act == "cyan" else "none"))
        s_pos += s_len

    marks: List[Tuple[int, int, str]] = []
    for s, e, c in raw_marks:
        tr = _m9b_trim_span(new_en, max(0, s), min(len(new_en), e))
        if tr:
            marks.append((tr[0], tr[1], c))
    marks = _m9b_bridge_marks(new_en, marks)

    # Sentence-level acts must reflect the final rendered colors
    final_sents: List[Tuple[int, int, str]] = []
    for s0, s1, act in sent_bounds:
        cols = {c for (a, b, c) in marks if b > s0 and a < s1}
        if M9B_EN_RV_HL in cols:
            final_sents.append((s0, s1, "cyan"))
        elif M9B_EN_UP_HL in cols:
            final_sents.append((s0, s1, "yellow"))
        else:
            final_sents.append((s0, s1, "none"))

    has_rv = any(c == M9B_EN_RV_HL for _, _, c in marks)
    has_up = any(c == M9B_EN_UP_HL for _, _, c in marks)
    res["kind"] = "rv" if has_rv else ("up" if has_up else "punct")
    res["en_marks"] = marks
    res["sent_acts"] = final_sents
    return res


def _m9b_split_sentences(text: str, ranges: Sequence[Tuple[int, int]]) -> List[Tuple[int, int]]:
    out: List[Tuple[int, int]] = []
    for s, e in ranges:
        if e <= s:
            continue
        sub = (text or "")[s:e]
        for m in _M9B_DST_SENT_RE.finditer(sub):
            tr = _m9b_trim_span(sub, m.start(), m.end())
            if tr and re.search(r"\w", sub[tr[0]:tr[1]]):
                out.append((s + tr[0], s + tr[1]))
            elif tr and out:
                out[-1] = (out[-1][0], s + tr[1])
    return out


def _m9b_project_sentence_acts(
    src_sents: Sequence[Tuple[int, int, str]],
    dst_sents: Sequence[Tuple[int, int]],
) -> List[Tuple[int, int, str]]:
    """Project English sentence acts onto Chinese / foreign sentences (1:1 when counts match, else proportional)."""
    if not dst_sents or not any(a in ("yellow", "cyan") for _, _, a in src_sents):
        return []
    if len(src_sents) == len(dst_sents):
        return _m9b_merge_adjacent_acts(
            [(d0, d1, a) for (_, _, a), (d0, d1) in zip(src_sents, dst_sents) if a in ("yellow", "cyan")]
        )

    src_len = float(sum(max(1, e - s) for s, e, _ in src_sents))
    dst_bounds: List[Tuple[float, float]] = []
    acc = 0.0
    for d0, d1 in dst_sents:
        ln = float(max(1, d1 - d0))
        dst_bounds.append((acc, acc + ln))
        acc += ln
    dst_len = acc
    out_act: List[Optional[str]] = [None] * len(dst_sents)
    cum = 0.0
    for s, e, a in src_sents:
        ln = float(max(1, e - s))
        x0 = cum / src_len * dst_len
        x1 = (cum + ln) / src_len * dst_len
        cum += ln
        if a not in ("yellow", "cyan"):
            continue
        for j, (c0, c1) in enumerate(dst_bounds):
            ov = min(c1, x1) - max(c0, x0)
            if ov <= 0:
                continue
            if ov >= 0.25 * (c1 - c0) or ov >= 0.5 * (x1 - x0):
                out_act[j] = "cyan" if (a == "cyan" or out_act[j] == "cyan") else "yellow"
    return _m9b_merge_adjacent_acts([(d0, d1, a) for (d0, d1), a in zip(dst_sents, out_act) if a])


def _m9b_merge_adjacent_acts(acts: Sequence[Tuple[int, int, str]], max_gap: int = 2) -> List[Tuple[int, int, str]]:
    """Join consecutive same-act sentences separated only by the inter-sentence space (continuous marking)."""
    out: List[Tuple[int, int, str]] = []
    for s, e, a in acts:
        if out and out[-1][2] == a and 0 <= s - out[-1][1] <= max_gap:
            out[-1] = (out[-1][0], e, a)
        else:
            out.append((s, e, a))
    return out


def _m9b_tri_row_finder(tri_idx: Optional["TrilingualLibraryIndex"], same_as_lib: bool) -> Callable[[Dict[str, Any]], Optional[Dict[str, Any]]]:
    """Return `find(lib_row) -> tri_row|None` mapping latest CN-EN paragraphs to 外文三语稿总库 paragraphs."""
    if tri_idx is None:
        return lambda _row: None
    if same_as_lib:
        return lambda row: row if (row.get("target_text") or "").strip() else None

    by_loose: Dict[str, List[Dict[str, Any]]] = {}
    for r in tri_idx.rows:
        if (r.get("target_text") or "").strip():
            by_loose.setdefault(r["cn_loose"], []).append(r)
    cache: Dict[Tuple[str, int, int], Optional[Dict[str, Any]]] = {}

    def _find(row: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        ck = (row.get("abs_path", ""), int(row.get("tbl_idx", 0)), int(row.get("row_idx", 0)))
        if ck in cache:
            return cache[ck]
        hit: Optional[Dict[str, Any]] = None
        cands = by_loose.get(row["cn_loose"])
        if cands:
            if len(cands) == 1:
                hit = cands[0]
            else:
                same_t = [c for c in cands if c["title_keys"] & row["title_keys"]]
                pool = same_t or cands
                hit = max(pool, key=lambda c: _quote_mod._en_lexical_overlap(row.get("en_text", ""), c.get("en_text", "")))
        elif len(row["cn_loose"]) >= 6:
            try:
                m = match_block_to_library(row["cn_text"], row.get("en_text", ""), row.get("article_title", ""), tri_idx)
            except Exception:
                m = None
            if m is not None and m["cn_sim"] >= 0.85 and (m["row"].get("target_text") or "").strip():
                ratio = len(m["row"]["cn_loose"]) / max(1, len(row["cn_loose"]))
                if 0.7 <= ratio <= 1.45:
                    hit = m["row"]
        cache[ck] = hit
        return hit

    return _find


def _m9b_para_key(row: Dict[str, Any]) -> Tuple[str, int, int]:
    return (str(row.get("abs_path", "")), int(row.get("tbl_idx", 0)), int(row.get("row_idx", 0)))


def _m9b_article_key(row: Dict[str, Any]) -> Tuple[str, int, str]:
    return (str(row.get("abs_path", "")), int(row.get("tbl_idx", 0)), str(row.get("article_title", "")))


def _make_m9b_title_paragraph(title_text: str) -> ET.Element:
    """Bold standalone script-title line placed as the very first body paragraph (6A / 9B outputs).

    Prefers the shared `quote_checker._make_doc_title_paragraph` (讲道稿同款：加粗居中 16pt + `SermonDocTitle` 书签，
    pipeline.py 发译者版/无改点版据此透传题目) when available; otherwise builds an equivalent paragraph locally.
    """
    shared_fn = getattr(_quote_mod, "_make_doc_title_paragraph", None)
    if callable(shared_fn):
        try:
            p_shared = shared_fn(title_text)
            if isinstance(p_shared, ET.Element):
                return p_shared
        except Exception:
            pass
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(pPr, f"{W}widowControl", {f"{W}val": "0"})
    ET.SubElement(pPr, f"{W}spacing", {f"{W}before": "0", f"{W}after": "120", f"{W}line": "400", f"{W}lineRule": "exact"})
    ET.SubElement(pPr, f"{W}jc", {f"{W}val": "center"})
    rPr = ET.Element(f"{W}rPr")
    ET.SubElement(rPr, f"{W}rFonts", {f"{W}ascii": "Georgia", f"{W}hAnsi": "Georgia", f"{W}eastAsia": "宋体", f"{W}cs": "Georgia"})
    ET.SubElement(rPr, f"{W}b")
    ET.SubElement(rPr, f"{W}bCs")
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "32"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "32"})
    ET.SubElement(p, f"{W}bookmarkStart", {f"{W}id": "0", f"{W}name": "SermonDocTitle"})
    p.append(docx_xml_utils.make_run(title_text, base_rPr=rPr))
    ET.SubElement(p, f"{W}bookmarkEnd", {f"{W}id": "0"})
    return p


def _resolve_doc_title(display_name: str, fallback: str = "") -> str:
    nm = (display_name or "").strip() or (fallback or "").strip()
    if nm.lower().endswith((".xlsx", ".docx", ".xls", ".doc", ".csv")):
        nm = nm.rsplit(".", 1)[0]
    return nm.strip()


def _make_m9b_legend_paragraph(include_tgt: bool, include_cn: bool = True) -> ET.Element:
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(pPr, f"{W}spacing", {f"{W}before": "0", f"{W}after": "120", f"{W}line": "360", f"{W}lineRule": "exact"})
    rPr = ET.Element(f"{W}rPr")
    ET.SubElement(rPr, f"{W}rFonts", {f"{W}ascii": "Georgia", f"{W}hAnsi": "Georgia", f"{W}eastAsia": "宋体", f"{W}cs": "Georgia"})
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "18"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "18"})
    mk = docx_xml_utils.make_run
    p.append(mk("图例：", base_rPr=rPr))
    p.append(mk("电影音频稿用到（无实质改点）", base_rPr=rPr, shd_fill=MOVIE_SHD_HEX))
    p.append(mk("；英文 ", base_rPr=rPr))
    p.append(mk("改句子（局部改点 UP）", base_rPr=rPr, highlight=M9B_EN_UP_HL))
    p.append(mk("；英文 ", base_rPr=rPr))
    p.append(mk("重新翻译（整句重译 RV）", base_rPr=rPr, highlight=M9B_EN_RV_HL))
    if include_cn:
        p.append(mk("；中文 ", base_rPr=rPr))
        p.append(mk("对应改点句", base_rPr=rPr, inline_style=(None, False, False, "single")))
    if include_tgt:
        up_fill = M9B_TGT_UP_MARK.split(":", 1)[1] if M9B_TGT_UP_MARK.lower().startswith("shd:") else None
        p.append(mk("；外文 ", base_rPr=rPr))
        if up_fill:
            p.append(mk("改句子", base_rPr=rPr, shd_fill=up_fill))
        else:
            p.append(mk("改句子", base_rPr=rPr, highlight=M9B_TGT_UP_MARK))
        p.append(mk(" / ", base_rPr=rPr))
        p.append(mk("重新翻译", base_rPr=rPr, highlight=M9B_TGT_RV_MARK))
    p.append(mk("（颜色规则与零散改点一致）", base_rPr=rPr))
    return p


def _make_m9b_marked_cell(
    width_dxa: int,
    full_text: str,
    used_spans: Sequence[Tuple[int, int]],
    change_marks: Sequence[Tuple[int, int, str]],
    is_english: bool = False,
    font_name: str = "",
) -> ET.Element:
    """6A-style cell: `#DDEBF7` used-span shading, then overlay 零散改点 change marks (highlight / shd / underline)."""
    tc = _make_movie_shaded_cell(width_dxa, full_text, used_spans, is_english=is_english, font_name=font_name)
    if full_text and change_marks:
        rank = {M9B_EN_UP_HL: 0, M9B_TGT_UP_MARK: 0, M9B_CN_CHANGE_MARK: 0, M9B_EN_RV_HL: 1, M9B_TGT_RV_MARK: 1}
        ordered = sorted([(s, e, m) for s, e, m in change_marks if e > s], key=lambda x: rank.get(x[2], 0))
        if ordered:
            docx_xml_utils.apply_highlights_to_col3_cell(tc, ordered)
    return tc


def _m9b_tgt_marks_from_acts(acts: Sequence[Tuple[int, int, str]]) -> List[Tuple[int, int, str]]:
    return [(s, e, M9B_TGT_RV_MARK if a == "cyan" else M9B_TGT_UP_MARK) for s, e, a in acts]


def _m9b_cn_marks_from_acts(acts: Sequence[Tuple[int, int, str]]) -> List[Tuple[int, int, str]]:
    return [(s, e, M9B_CN_CHANGE_MARK) for s, e, _ in acts]


def _build_m9b_paragraph_records(
    usage_records: Sequence[Dict[str, Any]],
    tri_find: Callable[[Dict[str, Any]], Optional[Dict[str, Any]]],
) -> List[Dict[str, Any]]:
    """Aggregate per-block usage into per-library-paragraph records (script order of first appearance)."""
    para_map: Dict[Tuple[str, int, int], Dict[str, Any]] = {}
    for u in usage_records:
        row = u["row"]
        pk = _m9b_para_key(row)
        pr = para_map.get(pk)
        if pr is None:
            tri_row = tri_find(row)
            pr = {
                "row": row,
                "tri_row": tri_row,
                "order": u["order"],
                "zh_spans": [],
                "en_spans": [],
                "tgt_spans": [],
                "en_marks": [],
                "zh_marks": [],
                "tgt_marks": [],
                "kind": "none",
                "line_ranges": [],
                "time_ranges": [],
                "script_tgts": [],
            }
            para_map[pk] = pr
        pr["order"] = min(pr["order"], u["order"])
        pr["zh_spans"].extend(u["zh_spans"])
        pr["en_spans"].extend(u["en_spans"])
        pr["en_marks"].extend(u["en_marks"])
        if _M9B_KIND_RANK.get(u["kind"], 0) > _M9B_KIND_RANK.get(pr["kind"], 0):
            pr["kind"] = u["kind"]
        if u.get("line_range"):
            pr["line_ranges"].append(str(u["line_range"]))
        if u.get("time_range"):
            pr["time_ranges"].append(str(u["time_range"]))
        if u.get("scr_tgt"):
            pr["script_tgts"].append(u["scr_tgt"])

        # Chinese: project English sentence acts onto Chinese sentences inside used zh spans
        if u["sent_acts"]:
            zh_sents = _m9b_split_sentences(row["cn_text"], _quote_mod._merge_intervals(u["zh_spans"]))
            pr["zh_marks"].extend(_m9b_cn_marks_from_acts(_m9b_project_sentence_acts(u["sent_acts"], zh_sents)))

        # Foreign (外文三语稿总库 paragraph)
        tri_row = pr["tri_row"]
        tgt_txt = (tri_row.get("target_text") or "") if tri_row else ""
        if tgt_txt.strip():
            en_len = len(row.get("en_text") or "")
            if tri_row is row and u.get("lib_tgt_spans"):
                t_spans = [tuple(sp) for sp in u["lib_tgt_spans"] if sp[1] > sp[0]]
            else:
                en_rng = (u["en_spans"][0][0], u["en_spans"][-1][1]) if u["en_spans"] else (0, en_len)
                scr_lines = [u["scr_tgt"]] if u.get("scr_tgt") else []
                t_spans = [_locate_target_span_in_lib(tgt_txt, scr_lines, en_rng, en_len)]
            t_spans = [sp for sp in t_spans if sp[1] > sp[0]]
            pr["tgt_spans"].extend(t_spans)
            if u["sent_acts"] and t_spans:
                tgt_sents = _m9b_split_sentences(tgt_txt, _quote_mod._merge_intervals(t_spans))
                pr["tgt_marks"].extend(_m9b_tgt_marks_from_acts(_m9b_project_sentence_acts(u["sent_acts"], tgt_sents)))

    out = sorted(para_map.values(), key=lambda r: r["order"])
    for pr in out:
        pr["zh_spans"] = _quote_mod._merge_intervals(pr["zh_spans"])
        pr["en_spans"] = _quote_mod._merge_intervals(pr["en_spans"])
        pr["tgt_spans"] = _quote_mod._merge_intervals(pr["tgt_spans"])
    return out


def _m9b_tgt_cell_text(pr_or_row_tri: Optional[Dict[str, Any]], tri_mode: str) -> str:
    if pr_or_row_tri is not None and (pr_or_row_tri.get("target_text") or "").strip():
        return pr_or_row_tri["target_text"]
    if tri_mode == "none":
        return "【未提供外文三语稿总库】"
    return "【外文三语稿总库中未匹配到对应段落】"


def _render_m9b_used_paragraphs_docx(
    para_records: Sequence[Dict[str, Any]],
    unmatched_items: Sequence[Dict[str, Any]],
    out_path: Path,
    doc_title: str,
    tri_mode: str,
    target_font: str = "",
) -> Path:
    """文档 1：电影剧本中用到的中英外段落（按剧本出现顺序，含改点颜色）。"""
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    if doc_title:
        body.append(_make_m9b_title_paragraph(doc_title))
    body.append(_quote_mod._make_article_heading_paragraph("电影剧本中用到的中英外段落（按剧本出现顺序）", space_before=40))
    body.append(_make_m9b_legend_paragraph(include_tgt=True))

    col_w = (1960, 3800, 4400, 4400)  # 14560 dxa
    tgt_hdr = "外文（外文三语稿总库）" if tri_mode != "script" else "外文（未提供三语总库，暂列剧本外文）"
    tbl = _quote_mod._make_bordered_table(col_w)
    hdr = ET.SubElement(tbl, f"{W}tr")
    for w_i, h_t in zip(col_w, ("序号 / 剧本行号 / 篇目 / 改点类型", "中文", "英文（最新总库）", tgt_hdr)):
        hdr.append(_quote_mod._make_shaded_cell(w_i, h_t, (), bold=True, first_line_indent=0, font_sz_half_pt="20", header_fill="E2E8F0"))

    for seq, pr in enumerate(para_records, start=1):
        row = pr["row"]
        tr = ET.SubElement(tbl, f"{W}tr")
        meta = (
            f"#{seq} | 行 {', '.join(dict.fromkeys(pr['line_ranges'])) or '-'}\n"
            f"《{row.get('article_title', '')}》\n"
            f"{_M9B_KIND_LABEL.get(pr['kind'], pr['kind'])}"
        )
        tr.append(_quote_mod._make_shaded_cell(col_w[0], meta, (), first_line_indent=0, font_sz_half_pt="18"))
        tr.append(_make_m9b_marked_cell(col_w[1], row["cn_text"], pr["zh_spans"], pr["zh_marks"]))
        tr.append(_make_m9b_marked_cell(col_w[2], row["en_text"], pr["en_spans"], pr["en_marks"], is_english=True))
        if tri_mode == "script":
            scr_t = "\n".join(dict.fromkeys(t for t in pr["script_tgts"] if t)) or "【剧本无外文列】"
            tr.append(_make_movie_shaded_cell(col_w[3], scr_t, (), font_name=target_font))
        else:
            tri_row = pr.get("tri_row")
            tgt_txt = _m9b_tgt_cell_text(tri_row, tri_mode)
            has_t = bool(tri_row is not None and (tri_row.get("target_text") or "").strip())
            tr.append(
                _make_m9b_marked_cell(
                    col_w[3],
                    tgt_txt,
                    pr["tgt_spans"] if has_t else (),
                    pr["tgt_marks"] if has_t else (),
                    font_name=target_font,
                )
            )
    body.append(tbl)
    if not para_records:
        body.append(_quote_mod._make_article_heading_paragraph("未在最新总库中匹配到电影音频稿用到的段落", space_before=120))

    if unmatched_items:
        body.append(_quote_mod._make_article_heading_paragraph(f"未在最新总库匹配到的剧本段落（{len(unmatched_items)} 处，需人工排查）", space_before=240))
        u_w = (1960, 4200, 4200, 4200)
        u_tbl = _quote_mod._make_bordered_table(u_w)
        u_hdr = ET.SubElement(u_tbl, f"{W}tr")
        for w_i, h_t in zip(u_w, ("序号 / 剧本行号", "剧本中文", "剧本英文", "剧本外文")):
            u_hdr.append(_quote_mod._make_shaded_cell(w_i, h_t, (), bold=True, first_line_indent=0, font_sz_half_pt="20", header_fill="E2E8F0"))
        for ui, it in enumerate(unmatched_items, start=1):
            tr = ET.SubElement(u_tbl, f"{W}tr")
            tr.append(_quote_mod._make_shaded_cell(u_w[0], f"#{ui} | 行 {it.get('line_range') or '-'}", (), first_line_indent=0, font_sz_half_pt="18"))
            tr.append(_make_movie_shaded_cell(u_w[1], it.get("cn", ""), ()))
            tr.append(_make_movie_shaded_cell(u_w[2], it.get("en", ""), (), is_english=True))
            tr.append(_make_movie_shaded_cell(u_w[3], it.get("tgt", ""), (), font_name=target_font))
        body.append(u_tbl)

    body.append(ET.Element(f"{W}p"))
    _quote_mod._append_landscape_sectpr(body)
    return _quote_mod._write_standard_word_package(out_path, doc_root)


def _render_m9b_all_paragraphs_docx(
    article_groups: Sequence[Tuple[str, List[Dict[str, Any]]]],
    used_by_key: Dict[Tuple[str, int, int], Dict[str, Any]],
    out_path: Path,
    doc_title: str,
    include_tgt: bool,
    tri_find: Callable[[Dict[str, Any]], Optional[Dict[str, Any]]],
    tri_mode: str,
    target_font: str = "",
) -> Path:
    """文档 2（中英，include_tgt=False）/ 文档 3（中英外，include_tgt=True）：涉及篇目全部段落，电影用到段落按改点标色。"""
    doc_root = ET.Element(f"{W}document")
    body = ET.SubElement(doc_root, f"{W}body")
    if doc_title:
        body.append(_make_m9b_title_paragraph(doc_title))
    body.append(_make_m9b_legend_paragraph(include_tgt=include_tgt))
    col_w = (3640, 5460, 5460) if include_tgt else (5828, 8742)

    for g_i, (art_title, rows) in enumerate(article_groups):
        body.append(_quote_mod._make_article_heading_paragraph(art_title, space_before=60 if g_i == 0 else 200))
        tbl = _quote_mod._make_bordered_table(col_w)
        for row in rows:
            pr = used_by_key.get(_m9b_para_key(row))
            tr = ET.SubElement(tbl, f"{W}tr")
            tr.append(_make_m9b_marked_cell(col_w[0], row["cn_text"], pr["zh_spans"] if pr else (), pr["zh_marks"] if pr else ()))
            tr.append(
                _make_m9b_marked_cell(
                    col_w[1], row["en_text"], pr["en_spans"] if pr else (), pr["en_marks"] if pr else (), is_english=True
                )
            )
            if include_tgt:
                tri_row = pr["tri_row"] if pr else tri_find(row)
                has_t = bool(tri_row is not None and (tri_row.get("target_text") or "").strip())
                tr.append(
                    _make_m9b_marked_cell(
                        col_w[2],
                        _m9b_tgt_cell_text(tri_row, tri_mode),
                        pr["tgt_spans"] if (pr and has_t) else (),
                        pr["tgt_marks"] if (pr and has_t) else (),
                        font_name=target_font,
                    )
                )
        body.append(tbl)

    if not article_groups:
        body.append(_quote_mod._make_article_heading_paragraph("未在最新总库中匹配到电影音频稿涉及的篇目", space_before=60))
    body.append(ET.Element(f"{W}p"))
    _quote_mod._append_landscape_sectpr(body)
    return _quote_mod._write_standard_word_package(out_path, doc_root)


def _resolve_m9b_trilingual_source(
    lib_idx: "TrilingualLibraryIndex",
    lib_p: Path,
    master_trilingual_dir: Union[str, Path],
    log_fn: Optional[Callable[[str], None]] = None,
) -> Tuple[Optional["TrilingualLibraryIndex"], str, bool, Callable[[Dict[str, Any]], Optional[Dict[str, Any]]]]:
    """Load `master_trilingual_dir` once for both 9B main diff (Col J/K) and 9B paragraph Word docs."""
    tri_idx: Optional[TrilingualLibraryIndex] = None
    tri_mode = "none"
    tri_dir_s = str(master_trilingual_dir or "").strip().strip("\"'")
    same_as_lib = False
    if tri_dir_s:
        tri_p = Path(tri_dir_s).resolve()
        if not tri_p.exists():
            if log_fn:
                log_fn(f"⚠️ 外文三语稿总库路径不存在：{tri_p}（对比表外文列与三语段落稿将降级）")
        elif os.path.normcase(str(tri_p)) == os.path.normcase(str(lib_p)):
            if lib_idx.has_trilingual:
                tri_idx = lib_idx
                tri_mode = "master"
                same_as_lib = True
            elif log_fn:
                log_fn("⚠️ 外文三语稿总库中未检测到第 3 列外文，对比表外文列与三语段落稿将降级")
        else:
            tri_idx = load_trilingual_library_index(tri_p, log_fn=log_fn)
            if tri_idx.has_trilingual:
                tri_mode = "master"
                same_as_lib = False
            else:
                if log_fn:
                    log_fn("⚠️ 外文三语稿总库中未检测到第 3 列外文，对比表外文列与三语段落稿将降级")
                tri_idx = None
    if tri_idx is None and lib_idx.has_trilingual:
        tri_idx = lib_idx
        tri_mode = "library"
        same_as_lib = True
        if log_fn:
            log_fn("ℹ️ 未提供外文三语稿总库：最新总库本身含外文列，对比表外文列与三语段落稿改用最新总库外文")
    tri_find = _m9b_tri_row_finder(tri_idx, same_as_lib)
    return tri_idx, tri_mode, same_as_lib, tri_find


def _export_m9b_paragraph_docs(
    usage_records: Sequence[Dict[str, Any]],
    unmatched_items: Sequence[Dict[str, Any]],
    lib_idx: "TrilingualLibraryIndex",
    lib_p: Path,
    master_trilingual_dir: Union[str, Path],
    out_d: Path,
    safe_stem: str,
    doc_title: str,
    eff_date: str,
    log_fn: Optional[Callable[[str], None]] = None,
    tri_resolved: Optional[Tuple[Optional["TrilingualLibraryIndex"], str, bool, Callable[[Dict[str, Any]], Optional[Dict[str, Any]]]]] = None,
) -> Dict[str, Any]:
    """Generate the 2 9B paragraph Word documents containing ONLY the complete paragraphs used in the script."""
    if tri_resolved is not None:
        tri_idx, tri_mode, same_as_lib, tri_find = tri_resolved
    else:
        tri_idx, tri_mode, same_as_lib, tri_find = _resolve_m9b_trilingual_source(
            lib_idx, lib_p, master_trilingual_dir, log_fn=log_fn
        )

    para_records = _build_m9b_paragraph_records(usage_records, tri_find)
    used_by_key = {_m9b_para_key(pr["row"]): pr for pr in para_records}

    # 仅保留剧本中实际用到的全部内容对应的完整段落（不再输出整篇文章未用到的段落），按篇目与原文顺序归类
    involved: Dict[Tuple[str, int, str], int] = {}
    rows_by_art: Dict[Tuple[str, int, str], List[Dict[str, Any]]] = {}
    for pr in para_records:
        r = pr["row"]
        ak = _m9b_article_key(r)
        if ak not in involved:
            involved[ak] = len(involved)
            rows_by_art[ak] = []
        rows_by_art[ak].append(r)
    art_order = sorted(involved.keys(), key=lambda ak: min((r["sort_key"] for r in rows_by_art[ak]), default=(0, 0, 0)))
    article_groups: List[Tuple[str, List[Dict[str, Any]]]] = [
        (ak[2] or Path(ak[0]).stem, sorted(rows_by_art[ak], key=lambda r: r["sort_key"])) for ak in art_order
    ]
    total_rows = sum(len(rs) for _, rs in article_groups)

    out: Dict[str, Any] = {
        "trilingual_source": tri_mode,
        "used_paragraph_count": len(para_records),
        "involved_article_count": len(article_groups),
        "all_paragraph_count": total_rows,
        "kind_counts": {k: sum(1 for pr in para_records if pr["kind"] == k) for k in _M9B_KIND_RANK},
        "tri_matched_count": 0,
        "used_paragraphs_docx_path": "",
        "all_cn_en_docx_path": "",
        "all_trilingual_docx_path": "",
        "paragraph_records": para_records,
    }

    doc_cn_en = _render_m9b_all_paragraphs_docx(
        article_groups,
        used_by_key,
        out_d / f"{safe_stem}_电影用到段落中英底稿_标色版_{eff_date}.docx",
        doc_title=doc_title,
        include_tgt=False,
        tri_find=tri_find,
        tri_mode=tri_mode,
    )
    out["all_cn_en_docx_path"] = str(doc_cn_en)
    if tri_mode != "none":
        out["tri_matched_count"] = sum(
            1 for _, rs in article_groups for r in rs if (tri_find(r) or {}).get("target_text", "").strip()
        )
        doc_tri = _render_m9b_all_paragraphs_docx(
            article_groups,
            used_by_key,
            out_d / f"{safe_stem}_电影用到段落三语稿_标色版_{eff_date}.docx",
            doc_title=doc_title,
            include_tgt=True,
            tri_find=tri_find,
            tri_mode=tri_mode,
        )
        out["all_trilingual_docx_path"] = str(doc_tri)
        if log_fn and out["tri_matched_count"] < total_rows:
            log_fn(f"⚠️ 三语稿：{total_rows - out['tri_matched_count']} / {total_rows} 个段落未在外文三语稿总库中找到对应外文（已在文档中标注）")
    elif log_fn:
        log_fn("⚠️ 未提供「外文三语稿总库」且最新总库无外文列：跳过《电影用到段落三语稿》")
    return out


def run_audio_substantive_diff_pipeline(
    script_path: Union[str, Path],
    library_dir: Union[str, Path],
    output_dir: Union[str, Path],
    ignore_trivial_punct: bool = True,
    api_key: Any = "",
    model: str = "gemini-3.5-flash-lite",
    api_mode: str = "auto",
    rotation_mode: str = "round_robin",
    enable_ai: bool = True,
    strict_ai: bool = False,
    oauth: Optional[_sheets_mod.GoogleOAuthManager] = None,
    date_str: str = "",
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
    master_trilingual_dir: Union[str, Path] = "",
    export_paragraph_docs: bool = True,
) -> Dict[str, Any]:
    """
    Function 9B — 音频稿实质性改点双栏对比:
      - Supports local `.xlsx`/`.docx` files AND direct Google Sheets / Google Docs / Google Drive links!
      - Compares each quote block in recorded script against latest library paragraph-by-paragraph
      - Filters out identical segments (and pronoun `(s)`/`(pl)` tags, speaker introducers, and optionally pure punctuation/quote/case diffs)
      - Exports `音频稿实质性改点对比表.xlsx` & `.docx` ready for English-team substantive review
      - `export_paragraph_docs=True` additionally exports (colors identical to 零散改点 UP yellow / RV cyan):
          1. `<剧本>_电影用到的中英外段落_<date>.docx`（外文取自 `master_trilingual_dir` 外文三语稿总库）
          2. `<剧本>_全部段落中英底稿_标色版_<date>.docx`（涉及篇目全部中英段落，电影用到段落标色）
          3. `<剧本>_全部段落三语稿_标色版_<date>.docx`（与文档 2 一一对应的中英外三列；无外文来源时跳过）
    """
    t0 = time.perf_counter()
    lib_p = Path(library_dir).resolve()
    out_d = Path(output_dir).resolve()
    out_d.mkdir(parents=True, exist_ok=True)
    eff_date = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")

    eff_date = (date_str or "").strip() or datetime.now().strftime("%Y%m%d")

    resolved_src = resolve_movie_source(script_path, oauth=oauth, log_fn=log_fn)
    try:
        inp_p = resolved_src.local_path
        script_disp_name = resolved_src.display_name or inp_p.name
        m9a_safe_stem = docx_xml_utils.sanitize_filename_part(
            resolved_src.display_name or inp_p.stem, fallback="AdaptedScript", max_len=90
        )
        m9a_doc_title = _resolve_doc_title(resolved_src.display_name, inp_p.stem)
        m9b_safe_stem = docx_xml_utils.sanitize_filename_part(
            resolved_src.display_name or inp_p.stem, fallback="AudioScript", max_len=90
        )
        m9b_doc_title = _resolve_doc_title(resolved_src.display_name, inp_p.stem)
        if progress_fn:
            progress_fn(10.0, "正在从音频稿提取引文段落...")
        if inp_p.suffix.lower() == ".docx":
            blocks = _extract_mode_a_docx_blocks(inp_p)
        else:
            ext_res = extract_script_quote_blocks(
                inp_p,
                skip_book_mention_dialogue=True,
                preferred_sheet_name=resolved_src.preferred_sheet_name,
                log_fn=log_fn,
            )
            blocks = ext_res["blocks"]
        if log_fn:
            log_fn(f"🎙️ 音频稿引文段落提取完成：共 {len(blocks)} 段")
    finally:
        resolved_src.cleanup()

    if progress_fn:
        progress_fn(28.0, "正在加载最新总库索引...")
    lib_idx = load_trilingual_library_index(lib_p, log_fn=log_fn)
    tri_resolved = _resolve_m9b_trilingual_source(lib_idx, lib_p, master_trilingual_dir, log_fn=log_fn)
    _tri_idx, _tri_mode, _tri_same_as_lib, _tri_find = tri_resolved

    if progress_fn:
        progress_fn(55.0, "正在逐段对比音频稿与总库最新英文/外文...")

    diff_items: List[Dict[str, Any]] = []
    identical_skipped = 0
    trivial_punct_skipped = 0
    unmatched_count = 0

    matched_audio: List[Tuple[Dict[str, Any], Optional[Dict[str, Any]], str, str]] = []
    ai_audio_recs: List[Dict[str, Any]] = []
    audio_idx_to_ai: Dict[int, int] = {}
    usage_records: List[Dict[str, Any]] = []
    unmatched_para_items: List[Dict[str, Any]] = []
    para_docs_error = ""

    for blk in blocks:
        for sub_blk, m_res in match_block_to_library_multi(blk, lib_idx):
            blk_rows = list(sub_blk.get("rows") or ())
            while len(blk_rows) > 1 and _is_pure_introducer_row(blk_rows[0]):
                blk_rows = blk_rows[1:]
            if blk_rows:
                scr_en = _INTRODUCER_EN_RE.sub(
                    "", _CITATION_TAIL_RE.sub("", _merge_block_lines_space([r["en"] for r in blk_rows])).strip()
                ).strip()
                scr_tgt = _merge_block_lines_space([(r["adaptation"] or r["target"]) for r in blk_rows]).strip()
            else:
                scr_en = _INTRODUCER_EN_RE.sub("", sub_blk.get("merged_en", "")).strip()
                scr_tgt = sub_blk.get("merged_target", "")
            e_i = len(matched_audio)
            matched_audio.append((sub_blk, m_res, scr_en, scr_tgt))
            if m_res is not None:
                audio_idx_to_ai[e_i] = len(ai_audio_recs)
                ai_audio_recs.append({
                    "row": m_res["row"],
                    "merged_zh_spans": list(m_res["zh_spans"]),
                    "merged_en_spans": list(m_res["en_spans"]),
                    "merged_target_spans": [],
                })

    if ai_audio_recs and (enable_ai or strict_ai):
        align_movie_shaded_spans_with_ai(
            para_records=ai_audio_recs,
            api_key=api_key,
            model=model,
            api_mode=api_mode,
            rotation_mode=rotation_mode,
            enable_ai=enable_ai,
            align_target=bool(lib_idx.has_trilingual),
            strict_ai=strict_ai,
            log_fn=log_fn,
            progress_fn=progress_fn,
        )

    for b_i, (blk, m_res, scr_en, scr_tgt) in enumerate(matched_audio):
        if m_res is None:
            unmatched_count += 1
            unmatched_para_items.append({
                "line_range": blk.get("line_range", ""),
                "cn": blk.get("merged_cn_raw") or blk.get("merged_cn_t2s", ""),
                "en": scr_en,
                "tgt": scr_tgt,
            })
            diff_items.append({
                "seq": len(diff_items) + 1,
                "line_range": blk.get("line_range", ""),
                "time_range": blk.get("time_range", ""),
                "article_title": blk.get("citation_hint") or "未匹配",
                "cn_preview": blk["merged_cn_t2s"][:120],
                "cn_full": blk["merged_cn_t2s"],
                "script_en": scr_en,
                "lib_en": "【未在总库匹配到原文】",
                "en_diff": "未匹配",
                "script_tgt": scr_tgt,
                "lib_tgt": "【未在总库匹配到原文】",
                "tgt_diff": "未匹配",
                "review_flag": "未匹配（需人工排查）",
                "severity": "unmatched",
            })
            continue

        lib_row = m_res["row"]
        ai_rec = ai_audio_recs[audio_idx_to_ai[b_i]]
        eff_en_spans = ai_rec["merged_en_spans"] or m_res["en_spans"]
        lib_en_span = " ".join(lib_row["en_text"][s:e].strip() for s, e in eff_en_spans if e > s).strip()
        en_s, en_e = eff_en_spans[0][0], eff_en_spans[-1][1]

        eff_tgt_spans = ai_rec.get("merged_target_spans") or []
        tri_row = _tri_find(lib_row)
        tgt_full_text = (tri_row.get("target_text", "") or "") if tri_row is not None else (lib_row.get("target_text", "") or "")
        if _tri_same_as_lib and eff_tgt_spans and tgt_full_text:
            lib_tgt_span = " ".join(tgt_full_text[s:e].strip() for s, e in eff_tgt_spans if e > s).strip()
        elif tgt_full_text:
            scr_tgt_lines = [scr_tgt] if scr_tgt else []
            tgt_s, tgt_e = _locate_target_span_in_lib(
                tgt_full_text,
                scr_tgt_lines,
                (en_s, en_e),
                len(lib_row["en_text"]),
            )
            lib_tgt_span = tgt_full_text[tgt_s:tgt_e].strip()
        else:
            lib_tgt_span = ""

        scr_en, scr_tgt = _strip_spoken_introducers_for_line(
            blk.get("merged_cn_raw", ""), scr_en, lib_en_span, scr_tgt, lib_tgt_span
        )
        if export_paragraph_docs and not para_docs_error:
            try:
                joined_en, en_pieces = _m9b_join_spans_with_map(lib_row["en_text"], eff_en_spans)
                cls = _classify_audio_en_change(scr_en, joined_en, ignore_trivial_punct=ignore_trivial_punct)
                en_marks_lib: List[Tuple[int, int, str]] = []
                for ms, me, mc in cls["en_marks"]:
                    en_marks_lib.extend((a, b, mc) for a, b in _m9b_map_joined_span(ms, me, en_pieces))
                sent_acts_lib: List[Tuple[int, int, str]] = []
                for ss, se, sa in cls["sent_acts"]:
                    mapped = _m9b_map_joined_span(ss, se, en_pieces)
                    if mapped:
                        sent_acts_lib.append((mapped[0][0], mapped[-1][1], sa))
                usage_records.append({
                    "order": b_i,
                    "row": lib_row,
                    "line_range": blk.get("line_range", ""),
                    "time_range": blk.get("time_range", ""),
                    "zh_spans": list(ai_rec.get("merged_zh_spans") or m_res["zh_spans"]),
                    "en_spans": [tuple(sp) for sp in eff_en_spans if sp[1] > sp[0]],
                    "en_marks": en_marks_lib,
                    "sent_acts": sent_acts_lib,
                    "kind": cls["kind"],
                    "scr_tgt": scr_tgt,
                    "lib_tgt_spans": list(eff_tgt_spans or []),
                })
            except Exception as ex_cls:  # never break the original 9B outputs
                para_docs_error = f"改点分类失败：{ex_cls}"
                if log_fn:
                    log_fn(f"⚠️ 9B 段落文档改点分类异常（原对比表不受影响）：{ex_cls}")
        # Check English equality & substantive difference
        en_exact_norm = _norm_for_line_compare(scr_en, is_english=True) == _norm_for_line_compare(lib_en_span, is_english=True)
        en_words_norm_eq = _norm_words_only(scr_en, is_english=True) == _norm_words_only(lib_en_span, is_english=True)
        tgt_exact_norm = _norm_for_line_compare(scr_tgt, is_english=False) == _norm_for_line_compare(lib_tgt_span, is_english=False)

        if en_exact_norm and (not lib_tgt_span or not scr_tgt or tgt_exact_norm):
            identical_skipped += 1
            continue

        if en_words_norm_eq and ignore_trivial_punct:
            trivial_punct_skipped += 1
            continue

        en_diff_str, en_sim, _ = _format_word_diff_summary(scr_en, lib_en_span, is_english=True)
        if not lib_tgt_span or not scr_tgt:
            tgt_diff_str = "（总库或剧本无对应外文列）"
        elif tgt_exact_norm:
            tgt_diff_str = "无变动"
        else:
            tgt_diff_str, _, _ = _format_word_diff_summary(scr_tgt, lib_tgt_span, is_english=False)
        if en_diff_str == "无变动" and tgt_diff_str in ("无变动", "（总库或剧本无对应外文列）"):
            identical_skipped += 1
            continue

        review_flag = "英文实质性变动（需英文组核定）" if not en_words_norm_eq else "仅标点/外文变动"
        diff_items.append({
            "seq": len(diff_items) + 1,
            "line_range": blk.get("line_range", ""),
            "time_range": blk.get("time_range", ""),
            "article_title": lib_row["article_title"],
            "cn_preview": blk["merged_cn_t2s"][:120],
            "cn_full": blk["merged_cn_t2s"],
            "script_en": scr_en,
            "lib_en": lib_en_span,
            "en_diff": en_diff_str,
            "script_tgt": scr_tgt,
            "lib_tgt": lib_tgt_span,
            "tgt_diff": tgt_diff_str,
            "review_flag": review_flag,
            "severity": "major" if en_sim < 0.78 else "minor",
        })

    if progress_fn:
        progress_fn(82.0, "正在导出 音频稿实质性改点对比表.xlsx 与 .docx...")

    xlsx_rows: List[Tuple[Sequence[Any], int]] = [
        (
            (
                "序号",
                "行号范围",
                "时间码",
                "总库篇目",
                "剧本中文",
                "剧本英文 (音频稿)",
                "总库最新英文",
                "英文变动摘要",
                "剧本外文",
                "总库最新外文",
                "外文变动摘要",
                "复核提示",
            ),
            1,
        )
    ]
    for it in diff_items:
        st_id = 4 if it["severity"] == "unmatched" else (3 if it["severity"] == "major" else 6)
        xlsx_rows.append(
            (
                (
                    str(it["seq"]),
                    it["line_range"],
                    it["time_range"],
                    it["article_title"],
                    it["cn_full"],
                    it["script_en"],
                    it["lib_en"],
                    it["en_diff"],
                    it["script_tgt"],
                    it["lib_tgt"],
                    it["tgt_diff"],
                    it["review_flag"],
                ),
                st_id,
            )
        )

    summary_rows: List[Tuple[Sequence[Any], int]] = [
        (("统计项目", "数量 / 说明"), 1),
        (("音频稿文件", script_disp_name), 0),
        (("最新总库路径", lib_p.name), 0),
        (("引文总段数", str(len(blocks))), 0),
        (("过滤：完全一致段数", str(identical_skipped)), 5),
        (("过滤：仅标点/大小写差异段数", str(trivial_punct_skipped)), 5),
        (("保留：实质性改点段数", str(len(diff_items) - unmatched_count)), 3 if (len(diff_items) - unmatched_count) > 0 else 5),
        (("未匹配总库段数", str(unmatched_count)), 4 if unmatched_count > 0 else 5),
    ]

    xlsx_out = write_xlsx_workbook(
        out_d / "音频稿实质性改点对比表.xlsx",
        [
            {
                "name": "实质性改点双栏对比",
                "rows": xlsx_rows,
                "col_widths": (7, 14, 22, 26, 40, 52, 52, 38, 46, 46, 36, 26),
            },
            {
                "name": "统计汇总",
                "rows": summary_rows,
                "col_widths": (30, 48),
            },
        ],
    )
    docx_out = _render_audio_substantive_docx(diff_items, out_d / "音频稿实质性改点对比表.docx")
    saved_files: List[str] = [str(xlsx_out), str(docx_out)]

    para_docs: Dict[str, Any] = {}
    if export_paragraph_docs and not para_docs_error:
        if progress_fn:
            progress_fn(90.0, "正在导出 电影用到段落中英底稿 / 对应三语稿 Word...")
        try:
            para_docs = _export_m9b_paragraph_docs(
                usage_records=usage_records,
                unmatched_items=unmatched_para_items,
                lib_idx=lib_idx,
                lib_p=lib_p,
                master_trilingual_dir=master_trilingual_dir,
                out_d=out_d,
                safe_stem=m9b_safe_stem,
                doc_title=m9b_doc_title,
                eff_date=eff_date,
                log_fn=log_fn,
                tri_resolved=tri_resolved,
            )
            for k_p in ("all_cn_en_docx_path", "all_trilingual_docx_path"):
                if para_docs.get(k_p):
                    saved_files.append(para_docs[k_p])
            if log_fn:
                kc = para_docs.get("kind_counts", {})
                log_fn(
                    f"📄 9B 用到段落文档：共 {para_docs['used_paragraph_count']} 段（重译 {kc.get('rv', 0)} | 改句 {kc.get('up', 0)} | "
                    f"无改点 {kc.get('none', 0) + kc.get('punct', 0)}），涉及 {para_docs['involved_article_count']} 篇"
                )
                for k_p, lbl in (
                    ("all_cn_en_docx_path", "中英底稿段落（标色版）"),
                    ("all_trilingual_docx_path", "对应三语稿段落（标色版）"),
                ):
                    if para_docs.get(k_p):
                        log_fn(f"  ✅ {lbl}：{Path(para_docs[k_p]).name}")
        except Exception as ex_pd:
            para_docs_error = f"段落文档导出失败：{ex_pd}"
            if log_fn:
                log_fn(f"⚠️ 9B 段落 Word 导出失败（原对比表已正常生成）：{ex_pd}")

    if progress_fn:
        progress_fn(100.0, "9B 音频稿实质性改点对比完成")
    if log_fn:
        log_fn(
            f"✅ 9B 完成：总段 {len(blocks)} | 一致跳过 {identical_skipped} | 纯标点跳过 {trivial_punct_skipped} | "
            f"实质性改点 {len(diff_items)} 段（耗时 {time.perf_counter() - t0:.2f}s）"
        )

    return {
        "total_blocks": len(blocks),
        "identical_skipped": identical_skipped,
        "trivial_punct_skipped": trivial_punct_skipped,
        "substantive_changes_count": len(diff_items) - unmatched_count,
        "unmatched_blocks": unmatched_count,
        "diff_items": diff_items,
        "xlsx_path": str(xlsx_out),
        "docx_path": str(docx_out),
        "used_paragraphs_docx_path": para_docs.get("used_paragraphs_docx_path", ""),
        "all_cn_en_docx_path": para_docs.get("all_cn_en_docx_path", ""),
        "all_trilingual_docx_path": para_docs.get("all_trilingual_docx_path", ""),
        "trilingual_source": para_docs.get("trilingual_source", ""),
        "used_paragraph_count": para_docs.get("used_paragraph_count", 0),
        "involved_article_count": para_docs.get("involved_article_count", 0),
        "all_paragraph_count": para_docs.get("all_paragraph_count", 0),
        "change_kind_counts": para_docs.get("kind_counts", {}),
        "paragraph_docs_error": para_docs_error,
        "saved_files": saved_files,
        "elapsed_sec": round(time.perf_counter() - t0, 2),
    }
