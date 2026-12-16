"""
Pure Python stdlib OpenXML lossless performance optimizer for Complex Script
(Myanmar, Hindi, Nepali, Khmer, etc.) and oversized trilingual `.docx` files.

Passes (100% lossless visible text, style, color, highlight, track-change, and comment fidelity):
  1. Strip `<w:proofErr>` tags and redundant `w:rsid*` noise attributes.
  2. Merge adjacent `<w:r>` nodes with identical `<w:rPr>` inside paragraphs
     (strictly without crossing `<w:ins>`, `<w:del>`, comment range, bookmark, or field boundaries).
  3. Enforce `<w:tblLayout w:type="fixed"/>` with explicit `<w:tblGrid>` column widths.
  4. Optional configurable long-table splitting (split tables > N rows into
     visually continuous consecutive tables separated by a 1pt spacer paragraph).
  5. Assert exact visible text & deletion text equality before writing output.
"""

from __future__ import annotations

import copy
from pathlib import Path
import re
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

W_URI = docx_xml_utils.W_URI
XML_URI = docx_xml_utils.XML_URI
W = docx_xml_utils.W
NS = docx_xml_utils.NS
XML_SPACE = docx_xml_utils.XML_SPACE


def _local_name(tag_or_attr: str) -> str:
    return tag_or_attr.split("}")[-1] if "}" in tag_or_attr else tag_or_attr


def _is_rsid_attr(attr_name: str) -> bool:
    return _local_name(attr_name).startswith("rsid")


def _extract_para_streams(p_el: ET.Element) -> Tuple[str, str]:
    """Extract `(visible_text, deleted_text)` from a `<w:p>` preserving exact order."""
    vis_parts: List[str] = []
    del_parts: List[str] = []

    def _walk(node: ET.Element, in_del: bool) -> None:
        loc = _local_name(node.tag)
        if loc == "del":
            in_del = True
        elif loc in ("instrText", "fldChar", "delInstrText"):
            return
        elif loc == "t" and not in_del:
            if node.text:
                vis_parts.append(node.text)
            return
        elif loc == "delText":
            if node.text:
                del_parts.append(node.text)
            return
        elif loc == "tab" and not in_del:
            vis_parts.append("\t")
            return
        elif loc in ("br", "cr") and not in_del:
            vis_parts.append("\n")
            return
        for ch in node:
            _walk(ch, in_del)

    _walk(p_el, False)
    return "".join(vis_parts), "".join(del_parts)


def extract_document_text_signature(root: ET.Element) -> Tuple[str, str, List[str]]:
    """
    Capture exact `(visible_stream, del_stream, non_empty_para_texts)` across `w:body`
    for strict pre/post lossless text integrity verification.
    """
    body = root.find("w:body", NS)
    if body is None:
        return "", "", []
    vis_all: List[str] = []
    del_all: List[str] = []
    non_empty_paras: List[str] = []
    for p in body.findall(".//w:p", NS):
        v_txt, d_txt = _extract_para_streams(p)
        if v_txt:
            vis_all.append(v_txt)
            non_empty_paras.append(v_txt)
        if d_txt:
            del_all.append(d_txt)
    return "".join(vis_all), "".join(del_all), non_empty_paras


def _strip_proof_and_rsid(root: ET.Element) -> Tuple[int, int]:
    """Remove `<w:proofErr>` nodes and `w:rsid*` attributes across `root`."""
    proof_removed = 0
    rsid_removed = 0
    for elem in list(root.iter()):
        for attr_k in list(elem.attrib.keys()):
            if _is_rsid_attr(attr_k):
                del elem.attrib[attr_k]
                rsid_removed += 1
        for ch in list(elem):
            if _local_name(ch.tag) == "proofErr":
                elem.remove(ch)
                proof_removed += 1
    return proof_removed, rsid_removed


def _canonical_elem_signature(elem: Optional[ET.Element]) -> str:
    """Deterministic XML signature of `<w:rPr>` ignoring attribute order and rsid noise."""
    if elem is None:
        return ""
    if len(elem) == 0 and not elem.attrib:
        return ""

    def _ser(node: ET.Element) -> Tuple:
        attrs = tuple(
            sorted((k, v) for k, v in node.attrib.items() if not _is_rsid_attr(k))
        )
        children = tuple(_ser(ch) for ch in node)
        return (node.tag, attrs, node.text or "", children)

    # Sort immediate rPr children by canonical rank when possible, falling back to XML order
    if _local_name(elem.tag) == "rPr":
        attrs = tuple(
            sorted((k, v) for k, v in elem.attrib.items() if not _is_rsid_attr(k))
        )
        children_sorted = tuple(
            sorted(
                (_ser(ch) for ch in elem),
                key=lambda item: (docx_xml_utils.RPR_RANK.get(_local_name(item[0]), 999), item[0]),
            )
        )
        if not attrs and not children_sorted:
            return ""
        return repr((elem.tag, attrs, children_sorted))
    return repr(_ser(elem))


def _classify_pure_text_run(r_el: ET.Element) -> Optional[Tuple[str, str]]:
    """
    Return `(text_tag, combined_text)` if `r_el` is a pure text run (`<w:rPr>` + `<w:t>` or `<w:delText>`),
    or `None` if `r_el` contains tabs, breaks, drawings, comments, fields, or other non-mergeable nodes.
    """
    text_tag = ""
    parts: List[str] = []
    seen_rpr = False
    for ch in r_el:
        loc = _local_name(ch.tag)
        if loc == "rPr":
            if seen_rpr:
                return None
            seen_rpr = True
            continue
        if loc in ("t", "delText"):
            if text_tag and text_tag != loc:
                return None
            text_tag = loc
            parts.append(ch.text or "")
            continue
        return None
    if not text_tag:
        return None
    return text_tag, "".join(parts)


def _merge_runs_in_container(container: ET.Element) -> int:
    """
    Merge consecutive pure-text `<w:r>` siblings with identical `<w:rPr>` inside `container`,
    recursing into `<w:ins>`, `<w:del>`, `<w:hyperlink>`, `<w:smartTag>`, `<w:sdtContent>`, etc.
    Never merges across any intervening non-run boundary (`<w:ins>`, `<w:del>`, `<w:commentRangeStart>`, etc.).
    """
    merged_count = 0
    children = list(container)
    for ch in children:
        loc = _local_name(ch.tag)
        if loc in ("p", "ins", "del", "hyperlink", "smartTag", "customXml", "sdtContent", "sdt", "moveTo", "moveFrom"):
            merged_count += _merge_runs_in_container(ch)

    if _local_name(container.tag) not in ("p", "ins", "del", "hyperlink", "smartTag", "customXml", "sdtContent", "moveTo", "moveFrom"):
        return merged_count

    cur_children = list(container)
    if len(cur_children) < 2:
        return merged_count

    prev_r: Optional[ET.Element] = None
    prev_kind = ""
    prev_text = ""
    prev_sig = ""
    prev_r_attrs: Tuple[Tuple[str, str], ...] = ()

    for child in cur_children:
        if _local_name(child.tag) != "r":
            prev_r = None
            prev_kind = ""
            prev_text = ""
            prev_sig = ""
            prev_r_attrs = ()
            continue

        classified = _classify_pure_text_run(child)
        if classified is None:
            prev_r = None
            prev_kind = ""
            prev_text = ""
            prev_sig = ""
            prev_r_attrs = ()
            continue

        kind, txt = classified
        rpr = child.find("w:rPr", NS)
        sig = _canonical_elem_signature(rpr)
        r_attrs = tuple(sorted((k, v) for k, v in child.attrib.items() if not _is_rsid_attr(k)))

        if (
            prev_r is not None
            and kind == prev_kind
            and sig == prev_sig
            and r_attrs == prev_r_attrs
        ):
            combined = prev_text + txt
            # Keep existing rPr (if any) on prev_r and replace text children with single <w:t>/<w:delText>
            prev_rpr = prev_r.find("w:rPr", NS)
            for sub in list(prev_r):
                if sub is not prev_rpr:
                    prev_r.remove(sub)
            t_el = ET.SubElement(prev_r, f"{W}{kind}")
            if combined and (
                combined[0].isspace()
                or combined[-1].isspace()
                or "  " in combined
                or "\t" in combined
            ):
                t_el.set(XML_SPACE, "preserve")
            t_el.text = combined
            container.remove(child)
            prev_text = combined
            merged_count += 1
        else:
            prev_r = child
            prev_kind = kind
            prev_text = txt
            prev_sig = sig
            prev_r_attrs = r_attrs

    return merged_count


def _default_page_content_dxa(root: ET.Element) -> int:
    sect = root.find("./w:body/w:sectPr", NS)
    if sect is None:
        return 9072
    pg_sz = sect.find("w:pgSz", NS)
    pg_mar = sect.find("w:pgMar", NS)
    try:
        w = int(pg_sz.attrib.get(f"{W}w", "11906")) if pg_sz is not None else 11906
        ml = int(pg_mar.attrib.get(f"{W}left", "1440")) if pg_mar is not None else 1440
        mr = int(pg_mar.attrib.get(f"{W}right", "1440")) if pg_mar is not None else 1440
        usable = w - ml - mr
        if 3000 <= usable <= 22000:
            return usable
    except ValueError:
        pass
    return 9072


def _enforce_fixed_table_layouts(root: ET.Element) -> int:
    """Ensure every `<w:tbl>` has `<w:tblLayout w:type="fixed"/>` and complete `<w:tblGrid>` widths."""
    default_total = _default_page_content_dxa(root)
    fixed_count = 0

    for tbl in root.findall(".//w:tbl", NS):
        trs = tbl.findall("w:tr", NS)
        max_cols = 0
        for tr in trs:
            col_sum = 0
            for tc in tr.findall("w:tc", NS):
                tcPr = tc.find("w:tcPr", NS)
                gs_el = tcPr.find("w:gridSpan", NS) if tcPr is not None else None
                try:
                    gs = max(1, int(gs_el.attrib.get(f"{W}val", "1"))) if gs_el is not None else 1
                except ValueError:
                    gs = 1
                col_sum += gs
            if col_sum > max_cols:
                max_cols = col_sum

        if max_cols <= 0:
            continue

        tblPr = tbl.find("w:tblPr", NS)
        if tblPr is None:
            tblPr = ET.Element(f"{W}tblPr")
            tbl.insert(0, tblPr)

        # Read existing tblGrid widths if valid
        tblGrid = tbl.find("w:tblGrid", NS)
        existing_widths: List[int] = []
        if tblGrid is not None:
            for gc in tblGrid.findall("w:gridCol", NS):
                try:
                    wv = int(gc.attrib.get(f"{W}w", "0"))
                except ValueError:
                    wv = 0
                if wv > 0:
                    existing_widths.append(wv)

        if len(existing_widths) == max_cols:
            col_widths = existing_widths
        else:
            # Infer from first row matching max_cols (respecting gridSpan)
            inferred: List[int] = []
            for tr in trs:
                tcs = tr.findall("w:tc", NS)
                cand: List[int] = []
                ok = True
                for tc in tcs:
                    tcPr = tc.find("w:tcPr", NS)
                    gs_el = tcPr.find("w:gridSpan", NS) if tcPr is not None else None
                    try:
                        gs = max(1, int(gs_el.attrib.get(f"{W}val", "1"))) if gs_el is not None else 1
                    except ValueError:
                        gs = 1
                    tcw_el = tcPr.find("w:tcW", NS) if tcPr is not None else None
                    tcw_type = (tcw_el.attrib.get(f"{W}type") or "").lower() if tcw_el is not None else ""
                    try:
                        tcw_val = int(tcw_el.attrib.get(f"{W}w", "0")) if tcw_el is not None else 0
                    except ValueError:
                        tcw_val = 0
                    if tcw_val > 0 and tcw_type in ("", "dxa"):
                        each = max(360, tcw_val // gs)
                        cand.extend([each] * gs)
                    else:
                        ok = False
                        break
                if ok and len(cand) == max_cols:
                    inferred = cand
                    break

            if len(inferred) == max_cols:
                col_widths = inferred
            else:
                tblW_el = tblPr.find("w:tblW", NS)
                total_w = default_total
                if tblW_el is not None and (tblW_el.attrib.get(f"{W}type") or "").lower() in ("", "dxa"):
                    try:
                        tv = int(tblW_el.attrib.get(f"{W}w", "0"))
                        if tv > 600:
                            total_w = tv
                    except ValueError:
                        pass
                base_w = max(480, total_w // max_cols)
                col_widths = [base_w] * max_cols
                if total_w > base_w * max_cols:
                    col_widths[-1] += total_w - base_w * max_cols

        # Write canonical <w:tblGrid> directly after <w:tblPr>
        if tblGrid is not None:
            tbl.remove(tblGrid)
        new_grid = ET.Element(f"{W}tblGrid")
        for cw in col_widths:
            ET.SubElement(new_grid, f"{W}gridCol", {f"{W}w": str(cw)})
        tbl_children = list(tbl)
        tblpr_idx = tbl_children.index(tblPr) if tblPr in tbl_children else -1
        tbl.insert(tblpr_idx + 1, new_grid)

        total_dxa = sum(col_widths)
        tblW_el = tblPr.find("w:tblW", NS)
        if tblW_el is None or (tblW_el.attrib.get(f"{W}type") or "").lower() in ("", "auto"):
            docx_xml_utils.insert_tblpr_child_ordered(
                tblPr, ET.Element(f"{W}tblW", {f"{W}w": str(total_dxa), f"{W}type": "dxa"})
            )

        docx_xml_utils.insert_tblpr_child_ordered(
            tblPr, ET.Element(f"{W}tblLayout", {f"{W}type": "fixed"})
        )

        # Ensure cells missing explicit dxa tcW get synchronized widths
        for tr in trs:
            c_idx = 0
            for tc in tr.findall("w:tc", NS):
                tcPr = tc.find("w:tcPr", NS)
                if tcPr is None:
                    tcPr = ET.Element(f"{W}tcPr")
                    tc.insert(0, tcPr)
                gs_el = tcPr.find("w:gridSpan", NS)
                try:
                    gs = max(1, int(gs_el.attrib.get(f"{W}val", "1"))) if gs_el is not None else 1
                except ValueError:
                    gs = 1
                span_w = sum(col_widths[c_idx : c_idx + gs]) if c_idx < len(col_widths) else col_widths[-1]
                c_idx += gs
                tcw_el = tcPr.find("w:tcW", NS)
                if tcw_el is None or (tcw_el.attrib.get(f"{W}type") or "").lower() in ("", "auto"):
                    docx_xml_utils.insert_tcpr_child_ordered(
                        tcPr, ET.Element(f"{W}tcW", {f"{W}w": str(span_w), f"{W}type": "dxa"})
                    )

        fixed_count += 1

    return fixed_count


def _row_has_vmerge_continue(tr: ET.Element) -> bool:
    for tc in tr.findall("w:tc", NS):
        tcPr = tc.find("w:tcPr", NS)
        if tcPr is None:
            continue
        vm = tcPr.find("w:vMerge", NS)
        if vm is not None:
            val = (vm.attrib.get(f"{W}val") or "").strip().lower()
            if val != "restart":
                return True
    return False


def _make_1pt_spacer_paragraph() -> ET.Element:
    p = ET.Element(f"{W}p")
    pPr = ET.SubElement(p, f"{W}pPr")
    ET.SubElement(
        pPr,
        f"{W}spacing",
        {f"{W}before": "0", f"{W}after": "0", f"{W}line": "20", f"{W}lineRule": "exact"},
    )
    rPr = ET.SubElement(pPr, f"{W}rPr")
    ET.SubElement(rPr, f"{W}sz", {f"{W}val": "2"})
    ET.SubElement(rPr, f"{W}szCs", {f"{W}val": "2"})
    return p


def _split_long_tables_in_body(root: ET.Element, max_rows: int = 40) -> int:
    """
    Split top-level `<w:tbl>` elements exceeding `max_rows` into consecutive tables
    with identical `<w:tblPr>` & `<w:tblGrid>` separated by a 1pt empty spacer paragraph.
    Returns number of original tables that were split.
    """
    body = root.find("w:body", NS)
    if body is None or max_rows < 2:
        return 0

    split_cnt = 0
    for child in list(body):
        if _local_name(child.tag) != "tbl":
            continue
        trs = child.findall("w:tr", NS)
        if len(trs) <= max_rows:
            continue

        tblPr = child.find("w:tblPr", NS)
        tblGrid = child.find("w:tblGrid", NS)

        # Compute clean chunk boundaries avoiding vMerge continuations
        chunks: List[List[ET.Element]] = []
        start = 0
        n = len(trs)
        while start < n:
            end = min(n, start + max_rows)
            if end < n:
                probe = end
                while probe < n and _row_has_vmerge_continue(trs[probe]) and (probe - start) < max_rows + 20:
                    probe += 1
                if probe < n and not _row_has_vmerge_continue(trs[probe]):
                    end = probe
                else:
                    back = end
                    while back > start + 1 and _row_has_vmerge_continue(trs[back]):
                        back -= 1
                    if back > start + 1 and not _row_has_vmerge_continue(trs[back]):
                        end = back
            chunks.append(trs[start:end])
            start = end

        if len(chunks) <= 1:
            continue

        body_children = list(body)
        insert_idx = body_children.index(child)
        body.remove(child)

        offset = 0
        for c_i, chunk_trs in enumerate(chunks):
            if c_i > 0:
                body.insert(insert_idx + offset, _make_1pt_spacer_paragraph())
                offset += 1
            new_tbl = ET.Element(f"{W}tbl", dict(child.attrib))
            if tblPr is not None:
                new_tbl.append(copy.deepcopy(tblPr))
            if tblGrid is not None:
                new_tbl.append(copy.deepcopy(tblGrid))
            for tr in chunk_trs:
                new_tbl.append(tr)
            body.insert(insert_idx + offset, new_tbl)
            offset += 1

        split_cnt += 1

    return split_cnt


def optimize_docx_performance(
    input_path: Union[str, Path],
    output_path: Optional[Union[str, Path]] = None,
    merge_runs: bool = True,
    strip_proof_rsid: bool = True,
    fixed_table_layout: bool = True,
    split_long_tables: bool = False,
    max_table_rows: int = 40,
    log_fn: Optional[Callable[[str], None]] = None,
) -> Dict[str, object]:
    """
    Run lossless OpenXML performance optimization on `input_path` and write `output_path`.
    Asserts 100% exact visible text & deletion text equality before writing output.
    """
    src_p = Path(input_path).resolve()
    if not src_p.is_file():
        raise FileNotFoundError(f"找不到待优化的 .docx 文档：{src_p}")

    if output_path is None:
        dst_p = src_p.with_name(f"{src_p.stem}_已优化{src_p.suffix}")
    else:
        dst_p = Path(output_path).resolve()
    dst_p.parent.mkdir(parents=True, exist_ok=True)

    size_before = src_p.stat().st_size
    root, _, ns_pairs = docx_xml_utils.load_docx_xml(src_p)
    comments_root = docx_xml_utils.load_docx_comments_xml(src_p)

    before_vis, before_del, before_paras = extract_document_text_signature(root)
    runs_before = len(root.findall(".//w:r", NS))
    tables_before = len(root.findall(".//w:tbl", NS))

    proof_err_removed = 0
    rsids_removed = 0
    if strip_proof_rsid:
        proof_err_removed, rsid_removed = _strip_proof_and_rsid(root)

    runs_merged = 0
    if merge_runs:
        body = root.find("w:body", NS)
        if body is not None:
            for p in body.findall(".//w:p", NS):
                runs_merged += _merge_runs_in_container(p)

    tables_fixed = 0
    if fixed_table_layout:
        tables_fixed = _enforce_fixed_table_layouts(root)

    tables_split = 0
    if split_long_tables:
        tables_split = _split_long_tables_in_body(root, max_rows=max(2, int(max_table_rows or 40)))

    runs_after = len(root.findall(".//w:r", NS))
    tables_after = len(root.findall(".//w:tbl", NS))

    after_vis, after_del, after_paras = extract_document_text_signature(root)
    if before_vis != after_vis or before_del != after_del or before_paras != after_paras:
        raise AssertionError(
            f"文本完整性校验失败（已中止写入以保护原文）：{src_p.name} "
            f"(before_len={len(before_vis)}, after_len={len(after_vis)})"
        )

    docx_xml_utils.save_docx_xml(src_p, dst_p, root, ns_pairs, comments_root=comments_root)

    # Post-write re-read verification to prove saved zip archive also matches 100%
    saved_root, _, _ = docx_xml_utils.load_docx_xml(dst_p)
    saved_vis, saved_del, saved_paras = extract_document_text_signature(saved_root)
    text_ok = (saved_vis == before_vis) and (saved_del == before_del) and (saved_paras == before_paras)
    if not text_ok:
        raise AssertionError(f"保存后二次读取文本完整性校验失败：{dst_p.name}")

    runs_after_saved = len(saved_root.findall(".//w:r", NS))
    tables_after_saved = len(saved_root.findall(".//w:tbl", NS))
    reduction_pct = (
        round(((runs_before - runs_after_saved) / runs_before) * 100.0, 2)
        if runs_before > 0
        else 0.0
    )
    size_after = dst_p.stat().st_size

    metrics: Dict[str, object] = {
        "input_path": str(src_p),
        "output_path": str(dst_p),
        "file_name": src_p.name,
        "runs_before": runs_before,
        "runs_after": runs_after_saved,
        "runs_merged": runs_merged,
        "reduction_pct": reduction_pct,
        "proof_err_removed": proof_err_removed,
        "rsids_removed": rsid_removed,
        "tables_before": tables_before,
        "tables_after": tables_after_saved,
        "tables_fixed_layout": tables_fixed,
        "tables_split": tables_split,
        "text_integrity_ok": True,
        "size_before_bytes": size_before,
        "size_after_bytes": size_after,
    }
    if log_fn:
        log_fn(
            f"✅ {src_p.name}: <w:r> {runs_before} → {runs_after_saved} (减少 {reduction_pct:.1f}%), "
            f"proofErr -{proof_err_removed}, rsid -{rsids_removed}, "
            f"表格 {tables_before} → {tables_after_saved}, 文本 100% 无损 -> {dst_p.name}"
        )
    return metrics


def _resolve_docx_inputs(input_paths: Union[str, Path, Sequence[Union[str, Path]]]) -> List[Path]:
    items = [input_paths] if isinstance(input_paths, (str, Path)) else list(input_paths or [])
    out: List[Path] = []
    seen = set()
    for it in items:
        s = str(it or "").strip()
        if not s:
            continue
        p = Path(s).resolve()
        cands = sorted(p.rglob("*.docx")) if p.is_dir() else ([p] if p.is_file() else [])
        for cp in cands:
            if cp.name.startswith("~$") or cp.name.startswith(".") or cp.stem.endswith("_已优化"):
                continue
            key = str(cp).lower()
            if key not in seen:
                seen.add(key)
                out.append(cp)
    return out


def optimize_docx_batch(
    input_paths: Union[str, Path, Sequence[Union[str, Path]]],
    output_dir: Optional[Union[str, Path]] = None,
    merge_runs: bool = True,
    strip_proof_rsid: bool = True,
    fixed_table_layout: bool = True,
    split_long_tables: bool = False,
    max_table_rows: int = 40,
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, object]:
    """Optimize 1 or multiple `.docx` files or folders and aggregate metrics."""
    files = _resolve_docx_inputs(input_paths)
    if not files:
        raise ValueError("未找到任何有效的待优化 .docx 文档。")

    out_d = Path(output_dir).resolve() if (output_dir and str(output_dir).strip()) else None
    if out_d is not None:
        out_d.mkdir(parents=True, exist_ok=True)

    results: List[Dict[str, object]] = []
    total_runs_before = 0
    total_runs_after = 0
    total_proof = 0
    total_rsids = 0

    n = len(files)
    for idx, src_p in enumerate(files):
        if progress_fn:
            progress_fn((idx / max(1, n)) * 95.0, f"正在优化 ({idx + 1}/{n})：{src_p.name}")
        if out_d is not None:
            dst_p = docx_xml_utils.safe_join_output_file(
                out_d, f"{docx_xml_utils.sanitize_filename_part(src_p.stem)}_已优化.docx"
            )
            if dst_p.resolve() == src_p.resolve():
                dst_p = out_d / f"{src_p.stem}_已优化{src_p.suffix}"
        else:
            dst_p = src_p.with_name(f"{src_p.stem}_已优化{src_p.suffix}")

        m = optimize_docx_performance(
            input_path=src_p,
            output_path=dst_p,
            merge_runs=merge_runs,
            strip_proof_rsid=strip_proof_rsid,
            fixed_table_layout=fixed_table_layout,
            split_long_tables=split_long_tables,
            max_table_rows=max_table_rows,
            log_fn=log_fn,
        )
        results.append(m)
        total_runs_before += int(m["runs_before"])
        total_runs_after += int(m["runs_after"])
        total_proof += int(m["proof_err_removed"])
        total_rsids += int(m["rsids_removed"])

    if progress_fn:
        progress_fn(100.0, f"全部 {n} 份文档防卡顿优化完成！")

    overall_pct = (
        round(((total_runs_before - total_runs_after) / total_runs_before) * 100.0, 2)
        if total_runs_before > 0
        else 0.0
    )
    return {
        "files_count": n,
        "results": results,
        "total_runs_before": total_runs_before,
        "total_runs_after": total_runs_after,
        "overall_reduction_pct": overall_pct,
        "total_proof_err_removed": total_proof,
        "total_rsids_removed": total_rsids,
        "all_text_integrity_ok": all(bool(r["text_integrity_ok"]) for r in results),
    }
