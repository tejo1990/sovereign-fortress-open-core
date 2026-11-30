"""Zero-Dependency Pure-Python Office & HWP Document Parsers (.xlsx, .docx, .hwpx, .hwp v5, .pptx).

Extracted directly from Sovereign Offline AI Fortress v3.0 (Stages 12-15).
Uses ONLY Python 3.10+ standard library (zipfile, xml.etree.ElementTree, struct, zlib, re, datetime).
"""
from __future__ import annotations

import datetime
import math
import re
import struct
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

SUPPORTED_CUSTOM_IMAGE_EXTENSIONS: Tuple[str, ...] = (
    ".png",
    ".jpg",
    ".jpeg",
    ".bmp",
    ".webp",
)

SUPPORTED_CUSTOM_TEXT_EXTENSIONS: Tuple[str, ...] = (
    ".md",
    ".txt",
    ".csv",
    ".tsv",
    ".json",
    ".xlsx",
    ".docx",
    ".pptx",
    ".hwpx",
    ".hwp",
    ".pdf",
    ".png",
    ".jpg",
    ".jpeg",
    ".bmp",
    ".webp",
    ".py",
    ".yaml",
    ".yml",
    ".ini",
    ".log",
    ".html",
    ".xml",
)


def _excel_col_to_index(col_ref: str) -> int:
    letters = "".join(ch for ch in col_ref.upper() if "A" <= ch <= "Z")
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(0, idx - 1)


def _parse_excel_cell_ref(cell_ref: str) -> Tuple[int, int]:
    """Parses Excel A1 / $AB$12 coordinate string into 0-based (row_idx, col_idx)."""
    m = re.match(r"^\$?([A-Za-z]+)\$?(\d+)$", cell_ref.strip())
    if not m:
        return -1, -1
    col_0 = _excel_col_to_index(m.group(1))
    row_0 = max(0, int(m.group(2)) - 1)
    return row_0, col_0


def _extract_xlsx_rich_text(container_el: Any) -> str:
    """
    Extracts text from SpreadsheetML `<si>` (`sharedStrings.xml`) or `<is>` (`inlineStr`),
    reading `<t>` and `<r>/<t>` while strictly skipping `<rPh>` (phonetic ruby) and `<phoneticPr>`.
    """
    parts: List[str] = []
    for child in container_el:
        ctag = child.tag.split("}")[-1]
        if ctag in ("rPh", "phoneticPr"):
            continue
        if ctag == "t":
            parts.append(child.text or "")
        elif ctag == "r":
            for sub in child:
                if sub.tag.split("}")[-1] == "t":
                    parts.append(sub.text or "")
    return " ".join("".join(parts).split())


def _parse_xlsx_style_kinds(zf: Any, namelist: Any) -> List[str]:
    """
    Parses `xl/styles.xml` `<numFmts>` and `<cellXfs>` to classify cell style indices (`s="..."`)
    into `'PERCENT'`, `'DATE'`, or `'GENERAL'` using only Python stdlib `xml.etree.ElementTree`.
    """
    import xml.etree.ElementTree as ET

    if "xl/styles.xml" not in namelist:
        return []
    try:
        st_root = ET.fromstring(zf.read("xl/styles.xml"))
    except Exception:
        return []

    custom_fmts: Dict[int, str] = {}
    style_kinds: List[str] = []
    for el in st_root:
        etag = el.tag.split("}")[-1]
        if etag == "numFmts":
            for nf in el:
                if nf.tag.split("}")[-1] == "numFmt":
                    try:
                        fid = int(nf.attrib.get("numFmtId", "-1"))
                    except ValueError:
                        continue
                    custom_fmts[fid] = nf.attrib.get("formatCode", "")
        elif etag == "cellXfs":
            for xf in el:
                if xf.tag.split("}")[-1] != "xf":
                    continue
                try:
                    fid = int(xf.attrib.get("numFmtId", "0"))
                except ValueError:
                    fid = 0
                apply_nf = xf.attrib.get("applyNumberFormat", "1")
                if apply_nf in ("0", "false", "False") and fid == 0:
                    style_kinds.append("GENERAL")
                    continue
                if fid in (9, 10):
                    style_kinds.append("PERCENT")
                elif fid in (14, 15, 16, 17, 22):
                    style_kinds.append("DATE")
                elif fid in custom_fmts:
                    fcode = re.sub(r'"[^"]*"|\[[^\]]*\]', "", custom_fmts[fid])
                    if "%" in fcode:
                        style_kinds.append("PERCENT")
                    elif re.search(r"(?:yyyy|yy|mm|dd)", fcode, re.IGNORECASE) and not re.search(r"[#0]", fcode):
                        style_kinds.append("DATE")
                    else:
                        style_kinds.append("GENERAL")
                else:
                    style_kinds.append("GENERAL")
    return style_kinds


def _format_xlsx_numeric_value(fval: float, style_kind: str) -> str:
    """Formats a SpreadsheetML float value cleanly according to its resolved `xl/styles.xml` kind."""
    import datetime as _dt

    if style_kind == "PERCENT":
        pct = round(fval * 100.0, 4)
        if abs(pct - round(pct)) < 1e-7:
            return f"{int(round(pct))}%"
        return f"{pct:.4f}".rstrip("0").rstrip(".") + "%"
    if style_kind == "DATE" and 1.0 <= fval <= 80000.0:
        serial = int(round(fval))
        base = _dt.date(1899, 12, 30) if serial >= 60 else _dt.date(1899, 12, 31)
        d_obj = base + _dt.timedelta(days=serial)
        return f"{d_obj.year}년 {d_obj.month}월 {d_obj.day}일"
    if abs(fval - round(fval)) < 1e-7:
        return str(int(round(fval)))
    return f"{round(fval, 6):.6f}".rstrip("0").rstrip(".")


def _eval_xlsx_simple_formula_fallback(
    formula_str: str,
    num_grid: Dict[Tuple[int, int], float],
) -> Optional[float]:
    """
    Pure-Python AST-safe fallback evaluator for `.xlsx` `<f>` formulas whose cached `<v>` is absent.
    Supports `SUM`, `AVERAGE`, `MIN`, `MAX`, `ROUND`, cell ranges (`D4:D8`), cell refs (`$D$4`),
    and arithmetic (`+`, `-`, `*`, `/`) without ever calling `eval()`.
    """
    import ast as _ast

    expr = formula_str.strip().lstrip("=").strip()
    if not expr:
        return None

    def _expand_range_vals(arg_s: str) -> Optional[List[float]]:
        vals: List[float] = []
        for part in arg_s.split(","):
            tok = part.strip()
            if not tok:
                continue
            if ":" in tok:
                lhs, rhs = tok.split(":", 1)
                r1, c1 = _parse_excel_cell_ref(lhs)
                r2, c2 = _parse_excel_cell_ref(rhs)
                if r1 < 0 or r2 < 0:
                    return None
                for rr in range(min(r1, r2), max(r1, r2) + 1):
                    for cc in range(min(c1, c2), max(c1, c2) + 1):
                        vals.append(num_grid.get((rr, cc), 0.0))
            else:
                rc = _parse_excel_cell_ref(tok)
                if rc[0] >= 0:
                    vals.append(num_grid.get(rc, 0.0))
                else:
                    sub_v = _eval_xlsx_simple_formula_fallback(tok, num_grid)
                    if sub_v is None:
                        return None
                    vals.append(sub_v)
        return vals

    # Iteratively resolve innermost aggregate/ROUND functions (`SUM(...)`, `AVERAGE(...)`, `MIN(...)`, `MAX(...)`, `ROUND(...)`)
    func_pat = re.compile(r"\b(SUM|AVERAGE|MIN|MAX|ROUND)\s*\(([^()]*)\)", re.IGNORECASE)
    for _ in range(8):
        m_fn = func_pat.search(expr)
        if not m_fn:
            break
        fname = m_fn.group(1).upper()
        fargs = m_fn.group(2)
        rep_val: Optional[float] = None
        if fname == "ROUND":
            parts = [p.strip() for p in fargs.split(",")]
            if len(parts) == 2:
                base_v = _eval_xlsx_simple_formula_fallback(parts[0], num_grid)
                dig_v = _eval_xlsx_simple_formula_fallback(parts[1], num_grid)
                if base_v is not None and dig_v is not None:
                    rep_val = round(base_v, int(round(dig_v)))
        else:
            r_vals = _expand_range_vals(fargs)
            if r_vals is not None:
                if fname == "SUM":
                    rep_val = sum(r_vals)
                elif fname == "AVERAGE":
                    rep_val = (sum(r_vals) / len(r_vals)) if r_vals else 0.0
                elif fname == "MIN":
                    rep_val = min(r_vals) if r_vals else 0.0
                elif fname == "MAX":
                    rep_val = max(r_vals) if r_vals else 0.0
        if rep_val is None:
            return None
        expr = expr[: m_fn.start()] + repr(float(rep_val)) + expr[m_fn.end() :]

    # Substitute remaining A1 / $B$4 cell references
    def _sub_cell(m_c: re.Match) -> str:
        rc = _parse_excel_cell_ref(m_c.group(0))
        return repr(float(num_grid.get(rc, 0.0)))

    expr_sub = re.sub(r"\$?[A-Za-z]{1,3}\$?\d+\b", _sub_cell, expr)
    try:
        tree = _ast.parse(expr_sub, mode="eval")
    except Exception:
        return None

    def _walk_num(node: _ast.AST) -> float:
        if isinstance(node, _ast.Expression):
            return _walk_num(node.body)
        if isinstance(node, _ast.Constant) and isinstance(node.value, (int, float)):
            return float(node.value)
        if isinstance(node, _ast.UnaryOp) and isinstance(node.op, (_ast.UAdd, _ast.USub)):
            v = _walk_num(node.operand)
            return v if isinstance(node.op, _ast.UAdd) else -v
        if isinstance(node, _ast.BinOp) and isinstance(node.op, (_ast.Add, _ast.Sub, _ast.Mult, _ast.Div)):
            lv = _walk_num(node.left)
            rv = _walk_num(node.right)
            if isinstance(node.op, _ast.Add):
                return lv + rv
            if isinstance(node.op, _ast.Sub):
                return lv - rv
            if isinstance(node.op, _ast.Mult):
                return lv * rv
            if abs(rv) < 1e-15:
                raise ZeroDivisionError("xlsx div by zero")
            return lv / rv
        raise ValueError("Unsupported AST node")

    try:
        return _walk_num(tree)
    except Exception:
        return None


def _parse_xlsx_file_for_fts5(fpath: Path) -> Tuple[str, str, str]:
    """
    Stage 14 Pure-Python stdlib SpreadsheetML (`.xlsx`) parser using `zipfile` + `xml.etree.ElementTree` + `posixpath`:
      1. Guards against MS Office password-encrypted `.xlsx` (`[MS-CFB]` `EncryptedPackage`) & legacy binary `.xls` (`BIFF8`).
      2. Extracts `xl/sharedStrings.xml` cleanly while skipping `<rPh>` phonetic furigana runs.
      3. Resolves true multi-sheet visual tab order via `xl/workbook.xml` + `xl/_rels/workbook.xml.rels` (skipping `veryHidden`).
      4. Resolves sparse cell coordinates, `<mergeCells>` vertical/horizontal propagation, full-width banner rows, and 2-row compound headers.
      5. Extracts formula cached values (`<f>` + `<v>`, `t="str"`, `t="b"`, `t="e"`), formats `xl/styles.xml` percentages/dates,
         and falls back to an AST-safe pure-Python formula evaluator (`SUM`/`AVERAGE`/`MIN`/`MAX`/`ROUND`/`+-*/`) when `<v>` is absent.
    """
    import posixpath
    import xml.etree.ElementTree as ET
    import zipfile

    lines: List[str] = [f"# [엑셀(.xlsx) 정형 표/단가 데이터] {fpath.name}"]
    tag_tokens: List[str] = ["#엑셀", "#XLSX", "#내역서"]
    title_override = ""

    try:
        raw_head = fpath.read_bytes()[:8]
    except Exception as exc:
        return f"[엑셀 표/단가 데이터] {fpath.name}", f"{lines[0]}\n[엑셀 파일 읽기 오류: {exc}]", "#엑셀 #XLSX"

    if raw_head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        try:
            cfb_streams = _parse_cfb_streams(fpath.read_bytes())
            lower_names = {k.lower() for k in cfb_streams}
        except Exception:
            lower_names = set()
        if "encryptedpackage" in lower_names or "encryptioninfo" in lower_names:
            lines.append(
                "[ERR_XLSX_PASSWORD_ENCRYPTED: 비밀번호로 암호화된 엑셀(.xlsx) 문서입니다. 암호 해제 후 다시 색인해 주세요.]"
            )
        else:
            lines.append(
                "[ERR_XLS_LEGACY_BINARY_FORMAT: 구형 이진 엑셀(.xls BIFF8) 컨테이너입니다. 통합 문서(.xlsx)로 저장 후 색인해 주세요.]"
            )
        return f"[엑셀 표/단가 데이터] {fpath.name}", "\n".join(lines), "#엑셀 #XLSX"

    try:
        with zipfile.ZipFile(fpath, "r") as zf:
            namelist = set(zf.namelist())

            if "docProps/core.xml" in namelist:
                try:
                    c_root = ET.fromstring(zf.read("docProps/core.xml"))
                    for el in c_root.iter():
                        if el.tag.split("}")[-1] == "title" and (el.text or "").strip():
                            title_override = " ".join((el.text or "").split())[:80]
                            lines.append(f"- [문서제목] {title_override}")
                            break
                except Exception:
                    pass

            shared_strings: List[str] = []
            if "xl/sharedStrings.xml" in namelist:
                ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in ss_root:
                    if si.tag.split("}")[-1] == "si":
                        shared_strings.append(_extract_xlsx_rich_text(si))

            style_kinds = _parse_xlsx_style_kinds(zf, namelist)

            # Resolve exact visual worksheet order via xl/workbook.xml + xl/_rels/workbook.xml.rels
            wb_rels: Dict[str, str] = {}
            if "xl/_rels/workbook.xml.rels" in namelist:
                try:
                    rel_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
                    for rel_el in rel_root.iter():
                        if rel_el.tag.split("}")[-1] == "Relationship":
                            rid = rel_el.attrib.get("Id", "").strip()
                            tgt = rel_el.attrib.get("Target", "").strip()
                            if not rid or not tgt:
                                continue
                            if tgt.startswith("/"):
                                norm_p = posixpath.normpath(tgt.lstrip("/"))
                            else:
                                norm_p = posixpath.normpath(posixpath.join("xl", tgt))
                            wb_rels[rid] = norm_p
                except Exception:
                    pass

            ordered_sheets: List[Tuple[str, str]] = []
            seen_sheet_paths: set = set()
            skipped_hidden_paths: set = set()
            if "xl/workbook.xml" in namelist:
                try:
                    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
                    fallback_sheet_files = sorted(
                        (n for n in namelist if n.startswith("xl/worksheets/sheet") and n.endswith(".xml")),
                        key=lambda p: int(re.search(r"sheet(\d+)\.xml$", p).group(1))
                        if re.search(r"sheet(\d+)\.xml$", p)
                        else 9999,
                    )
                    sh_counter = 0
                    for sh in wb_root.iter():
                        if sh.tag.split("}")[-1] != "sheet":
                            continue
                        sname = sh.attrib.get("name", "").strip() or f"Sheet{sh_counter + 1}"
                        state = sh.attrib.get("state", "").strip()
                        rid = ""
                        for attr_k, attr_v in sh.attrib.items():
                            if attr_k == "id" or attr_k.endswith("}id"):
                                rid = attr_v.strip()
                                break
                        resolved_path = wb_rels.get(rid, "")
                        if not resolved_path and sh_counter < len(fallback_sheet_files):
                            resolved_path = fallback_sheet_files[sh_counter]
                        sh_counter += 1
                        if state == "veryHidden":
                            if resolved_path:
                                skipped_hidden_paths.add(resolved_path)
                            continue
                        if resolved_path and resolved_path in namelist and resolved_path not in seen_sheet_paths:
                            ordered_sheets.append((sname, resolved_path))
                            seen_sheet_paths.add(resolved_path)
                except Exception:
                    pass

            # Append any remaining worksheet XML files in natural numeric order (sheet1 .. sheet2 .. sheet10)
            rem_sheets = sorted(
                (
                    n
                    for n in namelist
                    if n.startswith("xl/worksheets/sheet")
                    and n.endswith(".xml")
                    and n not in seen_sheet_paths
                    and n not in skipped_hidden_paths
                ),
                key=lambda p: int(re.search(r"sheet(\d+)\.xml$", p).group(1))
                if re.search(r"sheet(\d+)\.xml$", p)
                else 9999,
            )
            for idx_rem, rem_p in enumerate(rem_sheets, start=len(ordered_sheets) + 1):
                ordered_sheets.append((f"Sheet{idx_rem}", rem_p))

            for sname, sfile in ordered_sheets:
                clean_s = re.sub(r"[^0-9A-Za-z가-힣_]", "", sname)
                if len(clean_s) >= 2 and len(tag_tokens) < 18:
                    tag_tokens.append(f"#{clean_s}")

                ws_root = ET.fromstring(zf.read(sfile))
                raw_cells: Dict[Tuple[int, int], str] = {}
                num_cells: Dict[Tuple[int, int], float] = {}
                pending_formulas: List[Tuple[int, int, str, str]] = []
                merge_ranges: List[Tuple[int, int, int, int]] = []
                max_row = -1
                max_col = -1

                for top_el in ws_root:
                    ttag = top_el.tag.split("}")[-1]
                    if ttag == "sheetData":
                        cur_r = -1
                        for row_el in top_el:
                            if row_el.tag.split("}")[-1] != "row":
                                continue
                            r_attr = row_el.attrib.get("r", "").strip()
                            cur_r = (int(r_attr) - 1) if r_attr.isdigit() else (cur_r + 1)
                            cur_c = -1
                            for c_el in row_el:
                                if c_el.tag.split("}")[-1] != "c":
                                    continue
                                cell_ref = c_el.attrib.get("r", "").strip()
                                if cell_ref:
                                    r_parsed, c_parsed = _parse_excel_cell_ref(cell_ref)
                                    r_use = r_parsed if r_parsed >= 0 else cur_r
                                    c_use = c_parsed if c_parsed >= 0 else (cur_c + 1)
                                else:
                                    r_use = cur_r
                                    c_use = cur_c + 1
                                cur_c = c_use

                                c_type = c_el.attrib.get("t", "").strip()
                                s_attr = c_el.attrib.get("s", "").strip()
                                style_kind = "GENERAL"
                                if s_attr.isdigit():
                                    s_idx_num = int(s_attr)
                                    if 0 <= s_idx_num < len(style_kinds):
                                        style_kind = style_kinds[s_idx_num]

                                f_el = None
                                v_el = None
                                is_el = None
                                for ch in c_el:
                                    ch_t = ch.tag.split("}")[-1]
                                    if ch_t == "f":
                                        f_el = ch
                                    elif ch_t == "v":
                                        v_el = ch
                                    elif ch_t == "is":
                                        is_el = ch

                                raw_v = (v_el.text or "").strip() if v_el is not None else ""
                                formula_txt = (f_el.text or "").strip() if f_el is not None else ""
                                val_str = ""

                                if c_type == "inlineStr":
                                    if is_el is not None:
                                        val_str = _extract_xlsx_rich_text(is_el)
                                    else:
                                        val_str = _extract_xlsx_rich_text(c_el)
                                elif c_type == "s":
                                    if raw_v.isdigit():
                                        si_idx = int(raw_v)
                                        val_str = (
                                            shared_strings[si_idx].strip()
                                            if 0 <= si_idx < len(shared_strings)
                                            else raw_v
                                        )
                                    else:
                                        val_str = raw_v
                                elif c_type == "b":
                                    val_str = "TRUE" if raw_v in ("1", "true", "TRUE") else "FALSE"
                                elif c_type in ("str", "e"):
                                    val_str = " ".join(raw_v.split())
                                else:
                                    if raw_v != "":
                                        try:
                                            f_num = float(raw_v)
                                            num_cells[(r_use, c_use)] = f_num
                                            val_str = _format_xlsx_numeric_value(f_num, style_kind)
                                        except ValueError:
                                            val_str = raw_v
                                    elif formula_txt:
                                        pending_formulas.append((r_use, c_use, formula_txt, style_kind))

                                if val_str or (formula_txt and raw_v == ""):
                                    max_row = max(max_row, r_use)
                                    max_col = max(max_col, c_use)
                                if val_str:
                                    raw_cells[(r_use, c_use)] = val_str
                    elif ttag == "mergeCells":
                        for mc_el in top_el:
                            if mc_el.tag.split("}")[-1] != "mergeCell":
                                continue
                            m_ref = mc_el.attrib.get("ref", "").strip()
                            if ":" not in m_ref:
                                continue
                            lhs, rhs = m_ref.split(":", 1)
                            r1, c1 = _parse_excel_cell_ref(lhs)
                            r2, c2 = _parse_excel_cell_ref(rhs)
                            if r1 >= 0 and r2 >= 0:
                                rr1, rr2 = min(r1, r2), max(r1, r2)
                                cc1, cc2 = min(c1, c2), max(c1, c2)
                                merge_ranges.append((rr1, cc1, rr2, cc2))
                                if (rr1, cc1) in raw_cells:
                                    max_row = max(max_row, rr2)
                                    max_col = max(max_col, cc2)

                # Multi-pass evaluation for formulas whose cached <v> was omitted
                for _ in range(2):
                    progressed = False
                    still_pending: List[Tuple[int, int, str, str]] = []
                    for r_f, c_f, f_expr, st_kind in pending_formulas:
                        ev = _eval_xlsx_simple_formula_fallback(f_expr, num_cells)
                        if ev is not None:
                            num_cells[(r_f, c_f)] = ev
                            raw_cells[(r_f, c_f)] = _format_xlsx_numeric_value(ev, st_kind)
                            progressed = True
                        else:
                            still_pending.append((r_f, c_f, f_expr, st_kind))
                    pending_formulas = still_pending
                    if not progressed:
                        break

                if max_row < 0 or max_col < 0 or not raw_cells:
                    continue

                n_rows = max_row + 1
                n_cols = max_col + 1
                grid: List[List[str]] = [
                    [raw_cells.get((r_i, c_i), "") for c_i in range(n_cols)]
                    for r_i in range(n_rows)
                ]

                # Resolve <mergeCells>: keep full-width single-row banners un-replicated, propagate structural merges
                banner_rows: set = set()
                vertical_header_merges: List[Tuple[int, int, int, int]] = []
                for rr1, cc1, rr2, cc2 in merge_ranges:
                    if rr1 >= n_rows or cc1 >= n_cols:
                        continue
                    anchor_val = grid[rr1][cc1]
                    if not anchor_val:
                        continue
                    outside_nonempty = any(
                        grid[rr1][c_chk]
                        for c_chk in range(n_cols)
                        if c_chk < cc1 or c_chk > cc2
                    )
                    if rr1 == rr2 and (cc2 - cc1 + 1) >= max(3, n_cols - 1) and not outside_nonempty:
                        banner_rows.add(rr1)
                        continue
                    if rr2 > rr1:
                        vertical_header_merges.append((rr1, cc1, rr2, cc2))
                    for rr in range(rr1, min(rr2 + 1, n_rows)):
                        for cc in range(cc1, min(cc2 + 1, n_cols)):
                            if not grid[rr][cc]:
                                grid[rr][cc] = anchor_val

                # Identify leading single-value banner/metadata rows vs true multi-column table header
                nonempty_row_indices = [r_i for r_i in range(n_rows) if any(cell.strip() for cell in grid[r_i])]
                if not nonempty_row_indices:
                    continue

                sheet_banners: List[str] = []
                hdr_pos = 0
                while hdr_pos < len(nonempty_row_indices) - 1:
                    r_cand = nonempty_row_indices[hdr_pos]
                    uniq_vals = list(dict.fromkeys(c.strip() for c in grid[r_cand] if c.strip()))
                    if r_cand in banner_rows or len(uniq_vals) == 1:
                        sheet_banners.append(uniq_vals[0])
                        hdr_pos += 1
                    else:
                        break

                hdr_r = nonempty_row_indices[hdr_pos]
                data_row_indices = nonempty_row_indices[hdr_pos + 1 :]

                # Check if a 2-row merged compound header spans (hdr_r -> hdr_r + 1) while another group header splits
                has_two_row_header = False
                if data_row_indices and data_row_indices[0] == hdr_r + 1:
                    spans_hdr_pair = any(
                        rr1 == hdr_r and rr2 == hdr_r + 1 for rr1, _, rr2, _ in vertical_header_merges
                    )
                    has_horiz_group = any(
                        rr1 == hdr_r and rr2 == hdr_r and cc2 > cc1 for rr1, cc1, rr2, cc2 in merge_ranges
                    )
                    next_row_vals = [c.strip() for c in grid[hdr_r + 1] if c.strip()]
                    next_row_mostly_text = bool(next_row_vals) and sum(
                        1 for v in next_row_vals if not re.match(r"^[\d,.\-%]+$", v)
                    ) >= max(2, len(next_row_vals) - 1)
                    if (spans_hdr_pair or has_horiz_group) and next_row_mostly_text and len(data_row_indices) >= 2:
                        has_two_row_header = True

                if has_two_row_header:
                    sub_r = hdr_r + 1
                    data_row_indices = data_row_indices[1:]
                    headers = []
                    for c_i in range(n_cols):
                        top_h = grid[hdr_r][c_i].strip()
                        sub_h = grid[sub_r][c_i].strip()
                        if top_h and sub_h and top_h != sub_h:
                            headers.append(f"{top_h}({sub_h})")
                        else:
                            headers.append(sub_h or top_h or f"열{c_i + 1}")
                else:
                    headers = [grid[hdr_r][c_i].strip() or f"열{c_i + 1}" for c_i in range(n_cols)]

                # Trim trailing placeholder columns that never appear in headers or data
                last_used_col = n_cols - 1
                while last_used_col > 0 and headers[last_used_col] == f"열{last_used_col + 1}" and all(
                    not grid[r_d][last_used_col].strip() for r_d in data_row_indices
                ):
                    last_used_col -= 1
                headers = headers[: last_used_col + 1]

                for h in headers[:8]:
                    for h_sub in [s for s in re.split(r"[^0-9A-Za-z가-힣_]+", h) if len(s) >= 2]:
                        if len(tag_tokens) < 28:
                            tag_tokens.append(f"#{h_sub}")
                    clean_h = re.sub(r"[^0-9A-Za-z가-힣_]", "", h)
                    if len(clean_h) >= 2 and len(tag_tokens) < 28:
                        tag_tokens.append(f"#{clean_h}")

                lines.append(f"\n## [시트: {sname}] (컬럼: {' | '.join(headers)})")
                for b_txt in sheet_banners:
                    lines.append(f"- [시트개요] {b_txt}")

                out_r_counter = 0
                for r_d in data_row_indices:
                    row_vals = grid[r_d][: len(headers)]
                    if not any(v.strip() for v in row_vals):
                        continue
                    if r_d in banner_rows:
                        b_only = next((v.strip() for v in row_vals if v.strip()), "")
                        if b_only:
                            lines.append(f"- [시트주석] {b_only}")
                        continue
                    pairs: List[str] = []
                    last_pair: Tuple[str, str] = ("", "")
                    for c_i, val in enumerate(row_vals):
                        v_s = val.strip()
                        if not v_s:
                            continue
                        col_label = headers[c_i] if c_i < len(headers) else f"열{c_i + 1}"
                        if (col_label, v_s) != last_pair:
                            pairs.append(f"{col_label}: {v_s}")
                            last_pair = (col_label, v_s)
                        is_item_code = bool(re.match(r"^[A-Za-z]{2,}[-_][A-Za-z0-9_-]*\d+[A-Za-z0-9_-]*$", v_s))
                        if (is_item_code or (c_i <= 2 and not re.match(r"^[\d,.\-%]+$", v_s))) and len(tag_tokens) < 38:
                            if is_item_code and ("-" in v_s or "_" in v_s):
                                tag_tokens.append(f"#{v_s}")
                            clean_v = re.sub(r"[^0-9A-Za-z가-힣_]", "", v_s)
                            if len(clean_v) >= 2:
                                tag_tokens.append(f"#{clean_v}")
                    if pairs:
                        out_r_counter += 1
                        lines.append(f"- [{sname} 행 #{out_r_counter}] " + " | ".join(pairs))
    except Exception as exc:
        lines.append(f"[엑셀 파싱 경고: {exc}]")

    full_txt = "\n".join(lines)
    stem_toks = [t for t in re.split(r"[^0-9A-Za-z가-힣]+", fpath.stem) if len(t) >= 2]
    for tok in [f"#{t}" for t in stem_toks[:8]]:
        if len(tag_tokens) < 22:
            tag_tokens.append(tok)
    tags_str = " ".join(dict.fromkeys(tag_tokens))
    doc_label = f"{title_override} — {fpath.name}" if title_override else fpath.name
    return f"[엑셀 표/단가 데이터] {doc_label}", full_txt, tags_str


def _extract_docx_clean_text(
    root_el: Any,
    footnote_refs: Optional[List[str]] = None,
    endnote_refs: Optional[List[str]] = None,
) -> str:
    """
    Stage 15 WordprocessingML (`.docx`) clean text extractor:
      - Strictly blocks Track-Changes deleted content (`<w:del>`, `<w:delText>`, `<w:moveFrom>`),
        field codes (`<w:instrText>`), phonetic furigana (`<w:rPh>`), and `mc:Fallback` duplicates.
      - Preserves active/inserted text (`<w:t>` inside `<w:r>`, `<w:ins>`, `<w:moveTo>`, `<w:sdtContent>`,
        `<w:hyperlink>`, `<mc:Choice>`), inline tabs/breaks, and `[각주#N]` / `[미주#N]` anchor markers.
    """
    BLOCKED_TAGS = frozenset({"del", "delText", "moveFrom", "instrText", "Fallback", "rPh", "tbl"})
    parts: List[str] = []

    def _walk(node: Any) -> None:
        ntag = node.tag.split("}")[-1]
        if ntag in BLOCKED_TAGS:
            return
        if ntag == "AlternateContent":
            for ch in node:
                if ch.tag.split("}")[-1] == "Choice":
                    _walk(ch)
                    return
            for ch in node:
                if ch.tag.split("}")[-1] == "Fallback":
                    for sub in ch:
                        _walk(sub)
                    return
            return
        if ntag == "t":
            if node.text:
                parts.append(node.text)
            return
        if ntag == "tab":
            parts.append("\t")
            return
        if ntag in ("br", "cr"):
            parts.append("\n")
            return
        if ntag == "noBreakHyphen":
            parts.append("-")
            return
        if ntag == "footnoteReference":
            fid = ""
            for ak, av in node.attrib.items():
                if ak == "id" or ak.endswith("}id"):
                    fid = av.strip()
                    break
            if fid and fid.lstrip("-").isdigit() and int(fid) >= 1:
                parts.append(f"[각주#{fid}]")
                if footnote_refs is not None and fid not in footnote_refs:
                    footnote_refs.append(fid)
            return
        if ntag == "endnoteReference":
            eid = ""
            for ak, av in node.attrib.items():
                if ak == "id" or ak.endswith("}id"):
                    eid = av.strip()
                    break
            if eid and eid.lstrip("-").isdigit() and int(eid) >= 1:
                parts.append(f"[미주#{eid}]")
                if endnote_refs is not None and eid not in endnote_refs:
                    endnote_refs.append(eid)
            return
        for ch in node:
            _walk(ch)

    _walk(root_el)
    lines_norm = [" ".join(seg.split()) for seg in "".join(parts).splitlines()]
    return " ".join(ln for ln in lines_norm if ln).strip()


def _parse_docx_table_cards(
    tbl_el: Any,
    tbl_counter: int,
    footnote_refs: Optional[List[str]] = None,
    endnote_refs: Optional[List[str]] = None,
) -> Tuple[List[str], List[str]]:
    """
    Stage 15 WordprocessingML `<w:tbl>` parser:
      - Skips Track-Changes deleted table rows (`<w:trPr>/<w:del>`).
      - Resolves `<w:gridBefore>`, `<w:gridSpan w:val="N"/>`, `<w:hMerge>`, and `<w:vMerge>`
        (`w:val="restart"` vs `<w:vMerge/>` / `w:val="continue"`) without column index drift.
      - Separates full-width banner rows (`[표개요]`), composes 2-row merged compound headers,
        and emits `- [표#k 행 #r] 헤더: 값` cards + extracted header/entity tag tokens.
    """
    # Each parsed row stores cells positioned on exact grid columns:
    # (text, v_continue, v_restart, h_continue, span_len, start_col)
    raw_row_specs: List[List[Tuple[str, bool, bool, bool, int, int]]] = []
    max_cols = 0

    for tr in tbl_el:
        if tr.tag.split("}")[-1] != "tr":
            continue
        row_deleted = False
        grid_before = 0
        for sub in tr:
            if sub.tag.split("}")[-1] == "trPr":
                for pr_ch in sub:
                    ptag = pr_ch.tag.split("}")[-1]
                    if ptag == "del":
                        row_deleted = True
                    elif ptag == "gridBefore":
                        for ak, av in pr_ch.attrib.items():
                            if (ak == "val" or ak.endswith("}val")) and av.strip().isdigit():
                                grid_before = int(av.strip())
        if row_deleted:
            continue

        col_cursor = grid_before
        cur_specs: List[Tuple[str, bool, bool, bool, int, int]] = []
        for tc in tr:
            if tc.tag.split("}")[-1] != "tc":
                continue
            grid_span = 1
            v_restart = False
            v_continue = False
            h_continue = False
            for sub in tc:
                if sub.tag.split("}")[-1] == "tcPr":
                    for pr_ch in sub:
                        ptag = pr_ch.tag.split("}")[-1]
                        pval = ""
                        for ak, av in pr_ch.attrib.items():
                            if ak == "val" or ak.endswith("}val"):
                                pval = av.strip()
                                break
                        if ptag == "gridSpan" and pval.isdigit():
                            grid_span = max(1, int(pval))
                        elif ptag == "vMerge":
                            if pval == "restart":
                                v_restart = True
                            else:
                                v_continue = True
                        elif ptag == "hMerge":
                            if pval != "restart":
                                h_continue = True
            p_segments: List[str] = []
            for tc_ch in tc:
                ct = tc_ch.tag.split("}")[-1]
                if ct == "p":
                    ptxt = _extract_docx_clean_text(tc_ch, footnote_refs, endnote_refs)
                    if ptxt:
                        p_segments.append(ptxt)
                elif ct in ("sdt", "ins", "moveTo"):
                    ptxt = _extract_docx_clean_text(tc_ch, footnote_refs, endnote_refs)
                    if ptxt:
                        p_segments.append(ptxt)
            cell_txt = " ".join(p_segments).strip()
            cur_specs.append((cell_txt, v_continue, v_restart, h_continue, grid_span, col_cursor))
            col_cursor += grid_span

        if cur_specs:
            max_cols = max(max_cols, col_cursor)
            raw_row_specs.append(cur_specs)

    if not raw_row_specs or max_cols <= 0:
        return [], []

    grid: List[List[str]] = []
    banner_rows: set = set()
    vert_restarts: List[Tuple[int, int]] = []
    horiz_spans: List[Tuple[int, int, int]] = []

    for r_idx, specs in enumerate(raw_row_specs):
        row_arr = [""] * max_cols
        if (
            len(specs) == 1
            and specs[0][5] == 0
            and specs[0][4] >= max(3, max_cols - 1)
            and specs[0][0]
            and not specs[0][1]
        ):
            row_arr[0] = specs[0][0]
            banner_rows.add(r_idx)
            grid.append(row_arr)
            continue

        for cell_txt, v_cont, v_rest, h_cont, g_span, start_c in specs:
            if v_rest:
                vert_restarts.append((r_idx, start_c))
            if g_span > 1:
                horiz_spans.append((r_idx, start_c, start_c + g_span - 1))

            resolved_val = cell_txt
            if h_cont and not resolved_val and start_c > 0:
                resolved_val = row_arr[start_c - 1]
            elif v_cont and not resolved_val and r_idx > 0:
                resolved_val = grid[r_idx - 1][start_c]

            for offset in range(g_span):
                if start_c + offset < max_cols:
                    row_arr[start_c + offset] = resolved_val
        grid.append(row_arr)

    active_rows = [r_i for r_i in range(len(grid)) if any(c.strip() for c in grid[r_i])]
    if not active_rows:
        return [], []

    banners: List[str] = []
    pos = 0
    while pos < len(active_rows) - 1:
        rc = active_rows[pos]
        uniq = list(dict.fromkeys(c.strip() for c in grid[rc] if c.strip()))
        if rc in banner_rows or len(uniq) == 1:
            banners.append(uniq[0])
            pos += 1
        else:
            break

    hdr_r = active_rows[pos]
    data_rows = active_rows[pos + 1 :]

    # Detect 2-row merged compound header (`vMerge="restart"` + `gridSpan > 1` on hdr_r splitting on hdr_r + 1)
    has_two_row_hdr = False
    if data_rows and data_rows[0] == hdr_r + 1 and len(data_rows) >= 2:
        has_v_hdr = any(rr == hdr_r for rr, _ in vert_restarts)
        has_h_hdr = any(rr == hdr_r for rr, _, _ in horiz_spans)
        sub_vals = [c.strip() for c in grid[hdr_r + 1] if c.strip()]
        sub_mostly_text = bool(sub_vals) and sum(
            1 for v in sub_vals if not re.match(r"^[\d,.\-%]+$", v)
        ) >= max(2, len(sub_vals) - 1)
        if (has_v_hdr and has_h_hdr) and sub_mostly_text:
            has_two_row_hdr = True

    if has_two_row_hdr:
        sub_r = hdr_r + 1
        data_rows = data_rows[1:]
        headers = []
        for c_i in range(max_cols):
            top_h = grid[hdr_r][c_i].strip()
            sub_h = grid[sub_r][c_i].strip()
            if top_h and sub_h and top_h != sub_h:
                headers.append(f"{top_h}({sub_h})")
            else:
                headers.append(sub_h or top_h or f"열{c_i + 1}")
    else:
        headers = [grid[hdr_r][c_i].strip() or f"열{c_i + 1}" for c_i in range(max_cols)]

    out_lines = [f"\n### [워드 내장 표 #{tbl_counter}] (컬럼: {' | '.join(headers)})"]
    for b_txt in banners:
        out_lines.append(f"- [표개요] {b_txt}")

    extracted_tags: List[str] = []
    for h_col in headers[:8]:
        for h_sub in [s for s in re.split(r"[^0-9A-Za-z가-힣_]+", h_col) if len(s) >= 2]:
            if len(extracted_tags) < 18:
                extracted_tags.append(f"#{h_sub}")
        clean_h = re.sub(r"[^0-9A-Za-z가-힣_]", "", h_col)
        if len(clean_h) >= 2 and len(extracted_tags) < 18:
            extracted_tags.append(f"#{clean_h}")

    r_out = 0
    for r_d in data_rows:
        if r_d in banner_rows:
            b_note = next((v.strip() for v in grid[r_d] if v.strip()), "")
            if b_note:
                out_lines.append(f"- [표주석] {b_note}")
            continue
        pairs: List[str] = []
        last_kv: Tuple[str, str] = ("", "")
        for c_i, val in enumerate(grid[r_d]):
            v_s = val.strip()
            if not v_s:
                continue
            hdr = headers[c_i] if c_i < len(headers) else f"열{c_i + 1}"
            if (hdr, v_s) != last_kv:
                pairs.append(f"{hdr}: {v_s}")
                last_kv = (hdr, v_s)
            is_item_code = bool(re.match(r"^[A-Za-z]{2,}[-_][A-Za-z0-9_-]*\d+[A-Za-z0-9_-]*$", v_s))
            if (is_item_code or (c_i <= 2 and not re.match(r"^[\d,.\-%]+$", v_s))) and len(extracted_tags) < 28:
                if is_item_code and ("-" in v_s or "_" in v_s):
                    extracted_tags.append(f"#{v_s}")
                clean_v = re.sub(r"[^0-9A-Za-z가-힣_]", "", v_s)
                if len(clean_v) >= 2:
                    extracted_tags.append(f"#{clean_v}")
        if pairs:
            r_out += 1
            out_lines.append(f"- [표#{tbl_counter} 행 #{r_out}] " + " | ".join(pairs))
    return out_lines, extracted_tags


def _parse_docx_notes_xml(xml_bytes: bytes, note_tag_local: str, label_prefix: str) -> List[str]:
    """
    Extracts substantive footnotes (`word/footnotes.xml`, `footnote`) or endnotes (`word/endnotes.xml`, `endnote`),
    skipping separator/continuationSeparator system notes (`id <= 0`) and Track-Changes `<w:del>` text.
    """
    import xml.etree.ElementTree as ET

    try:
        n_root = ET.fromstring(xml_bytes)
    except Exception:
        return []

    note_items: List[Tuple[int, str]] = []
    for el in n_root:
        if el.tag.split("}")[-1] != note_tag_local:
            continue
        n_type = ""
        n_id_str = ""
        for ak, av in el.attrib.items():
            if ak == "type" or ak.endswith("}type"):
                n_type = av.strip()
            elif ak == "id" or ak.endswith("}id"):
                n_id_str = av.strip()
        if n_type in ("separator", "continuationSeparator"):
            continue
        if not (n_id_str.lstrip("-").isdigit() and int(n_id_str) >= 1):
            continue
        n_id = int(n_id_str)
        paras: List[str] = []
        for ch in el:
            ct = ch.tag.split("}")[-1]
            if ct == "p":
                pt = _extract_docx_clean_text(ch)
                if pt:
                    paras.append(pt)
            elif ct == "tbl":
                t_cards, _ = _parse_docx_table_cards(ch, n_id)
                paras.extend(t_cards)
        combined = " ".join(paras).strip()
        if combined:
            note_items.append((n_id, combined))

    note_items.sort(key=lambda x: x[0])
    return [f"- [{label_prefix} #{nid}] {ntxt}" for nid, ntxt in note_items]


def _parse_docx_file_for_fts5(fpath: Path) -> Tuple[str, str, str]:
    """
    Stage 15 Pure-Python stdlib WordprocessingML (`.docx`) parser using `zipfile` + `xml.etree.ElementTree`:
      1. Guards against MS Office password-encrypted `.docx` (`[MS-CFB]` `EncryptedPackage`) & legacy binary `.doc`.
      2. Strips Track-Changes deleted clauses/numbers (`<w:del>`, `<w:delText>`, `<w:moveFrom>`) so redlined
         rejected terms never contaminate contract RAG or numeric premise guards.
      3. Walks `<w:body>` (including `<w:sdt>/<w:sdtContent>` content controls) and reconstructs merged `<w:tbl>`
         tables (`<w:gridBefore>`, `<w:gridSpan>`, `<w:hMerge>`, `<w:vMerge>`) without column index shift.
      4. Appends `word/footnotes.xml` and `word/endnotes.xml` special clauses linked to inline `[각주#N]` / `[미주#N]`.
    """
    import xml.etree.ElementTree as ET
    import zipfile

    lines: List[str] = [f"# [워드(.docx) 문서/계약/규정] {fpath.name}"]
    tag_tokens: List[str] = ["#워드", "#DOCX"]
    title_override = ""

    try:
        raw_head = fpath.read_bytes()[:8]
    except Exception as exc:
        return f"[워드 문서] {fpath.stem}", f"{lines[0]}\n[워드 파일 읽기 오류: {exc}]", "#워드 #DOCX"

    if raw_head == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        try:
            cfb_streams = _parse_cfb_streams(fpath.read_bytes())
            lower_names = {k.lower() for k in cfb_streams}
        except Exception:
            lower_names = set()
        if "encryptedpackage" in lower_names or "encryptioninfo" in lower_names:
            lines.append(
                "[ERR_DOCX_PASSWORD_ENCRYPTED: 비밀번호로 암호화된 워드(.docx) 문서입니다. 암호 해제 후 다시 색인해 주세요.]"
            )
        else:
            lines.append(
                "[ERR_DOC_LEGACY_BINARY_FORMAT: 구형 이진 워드(.doc WordDocument) 포맷입니다. .docx로 저장 후 색인해 주세요.]"
            )
        return f"[워드 문서] {fpath.stem}", "\n".join(lines), "#워드 #DOCX"

    try:
        with zipfile.ZipFile(fpath, "r") as zf:
            namelist = set(zf.namelist())
            if "docProps/core.xml" in namelist:
                try:
                    c_root = ET.fromstring(zf.read("docProps/core.xml"))
                    for el in c_root.iter():
                        if el.tag.split("}")[-1] == "title" and (el.text or "").strip():
                            title_override = " ".join((el.text or "").split())[:80]
                            break
                except Exception:
                    pass

            if "word/document.xml" not in namelist:
                return f"[워드 문서] {title_override or fpath.stem}", "\n".join(lines), "#워드 #DOCX"

            root = ET.fromstring(zf.read("word/document.xml"))
            body = next((el for el in root.iter() if el.tag.split("}")[-1] == "body"), root)

            tbl_counter = 0
            footnote_refs: List[str] = []
            endnote_refs: List[str] = []

            def _walk_body_blocks(container: Any) -> None:
                nonlocal tbl_counter, title_override
                for child in container:
                    tag_name = child.tag.split("}")[-1]
                    if tag_name in ("del", "moveFrom", "sectPr"):
                        continue
                    if tag_name == "AlternateContent":
                        for alt_ch in child:
                            if alt_ch.tag.split("}")[-1] == "Choice":
                                _walk_body_blocks(alt_ch)
                                break
                        continue
                    if tag_name in ("sdt", "sdtContent", "ins", "moveTo", "customXml"):
                        _walk_body_blocks(child)
                        continue
                    if tag_name == "p":
                        para = _extract_docx_clean_text(child, footnote_refs, endnote_refs)
                        if not para:
                            continue
                        if not title_override and len(para) <= 80:
                            title_override = para.lstrip("#").strip()
                        if re.match(r"^(제\s*\d+\s*조|##?\s+|\d+\.\s+)", para) and not para.startswith("#"):
                            lines.append(f"\n## {para}")
                        else:
                            lines.append(para)
                    elif tag_name == "tbl":
                        tbl_counter += 1
                        t_cards, t_tags = _parse_docx_table_cards(
                            child, tbl_counter, footnote_refs, endnote_refs
                        )
                        if t_cards:
                            lines.extend(t_cards)
                        for tt in t_tags:
                            if len(tag_tokens) < 18:
                                tag_tokens.append(tt)

            _walk_body_blocks(body)

            if "word/footnotes.xml" in namelist:
                fn_lines = _parse_docx_notes_xml(zf.read("word/footnotes.xml"), "footnote", "각주")
                if fn_lines:
                    lines.append("\n### [워드 각주(Footnotes) 특약·주석]")
                    lines.extend(fn_lines)

            if "word/endnotes.xml" in namelist:
                en_lines = _parse_docx_notes_xml(zf.read("word/endnotes.xml"), "endnote", "미주")
                if en_lines:
                    lines.append("\n### [워드 미주(Endnotes) 특약·주석]")
                    lines.extend(en_lines)
    except Exception as exc:
        lines.append(f"[워드 파싱 경고: {exc}]")

    full_txt = "\n".join(lines)
    found_hashtags = re.findall(r"#[0-9A-Za-z가-힣_]{2,25}", full_txt[:1500])
    stem_toks = [t for t in re.split(r"[^0-9A-Za-z가-힣]+", fpath.stem) if len(t) >= 2]
    for tok in found_hashtags + [f"#{t}" for t in stem_toks[:8]]:
        if len(tag_tokens) < 18:
            tag_tokens.append(tok)

    tags_str = " ".join(dict.fromkeys(tag_tokens))
    doc_title = f"[워드 문서] {title_override or fpath.stem}"
    return doc_title, full_txt, tags_str


def _extract_hwpx_t_text(t_el: Any) -> str:
    """
    Extracts mixed-content text from an OWPML `<hp:t>` element, preserving inline
    `<hp:fwSpace/>`, `<hp:nbSpace/>`, `<hp:tab/>`, `<hp:lineBreak/>`, and child `.tail` text.
    """
    parts: List[str] = []
    if t_el.text:
        parts.append(t_el.text)
    for ch in t_el:
        ctag = ch.tag.split("}")[-1]
        if ctag in ("fwSpace", "nbSpace"):
            parts.append(" ")
        elif ctag == "tab":
            parts.append("\t")
        elif ctag == "lineBreak":
            parts.append("\n")
        elif ch.text:
            parts.append(ch.text)
        if ch.tail:
            parts.append(ch.tail)
    return "".join(parts)


def _parse_hwpx_file_for_fts5(fpath: Path) -> Tuple[str, str, str]:
    """
    Stage 12 Pure-Python stdlib KS X 6101 OWPML (`.hwpx`) parser using `zipfile` + `xml.etree.ElementTree`.
    Extracts metadata title, ordered `Contents/section*.xml` paragraphs, and nested `<hp:tbl>` tables
    into structured `헤더: 값` RAG cards without any external third-party packages.
    """
    import xml.etree.ElementTree as ET
    import zipfile

    lines: List[str] = [f"# [한글(.hwpx) 공문서/계약서] {fpath.name}"]
    tag_tokens: List[str] = ["#한글문서", "#HWPX"]
    title_override = ""
    tbl_counter = 0

    def _emit_table_rows(tbl_rows: List[List[str]]) -> None:
        nonlocal tbl_counter
        if not tbl_rows:
            return
        tbl_counter += 1
        max_cols = max(len(r) for r in tbl_rows)
        norm_rows = [r + [""] * (max_cols - len(r)) for r in tbl_rows]
        headers = [h or f"열{i + 1}" for i, h in enumerate(norm_rows[0])]
        for h in headers[:8]:
            clean_h = re.sub(r"[^0-9A-Za-z가-힣_]", "", h)
            if len(clean_h) >= 2 and len(tag_tokens) < 18:
                tag_tokens.append(f"#{clean_h}")
        lines.append(f"\n### [한글(.hwpx) 내장 표 #{tbl_counter}] (컬럼: {' | '.join(headers)})")
        if len(norm_rows) == 1:
            single = " | ".join(v for v in norm_rows[0] if v)
            if single:
                lines.append(f"- [표#{tbl_counter} 행 #1] {single}")
            return
        for r_i, r_vals in enumerate(norm_rows[1:], start=1):
            pairs = [
                f"{headers[c_i] if c_i < len(headers) else f'열{c_i + 1}'}: {v}"
                for c_i, v in enumerate(r_vals)
                if v
            ]
            if pairs:
                lines.append(f"- [표#{tbl_counter} 행 #{r_i}] " + " | ".join(pairs))

    def _extract_cell_text_and_subtables(tc_el: Any) -> Tuple[str, List[Any]]:
        cell_paras: List[str] = []
        nested_tbls: List[Any] = []

        def _walk_cell(node: Any) -> None:
            for ch in node:
                ctag = ch.tag.split("}")[-1]
                if ctag == "p":
                    p_parts: List[str] = []

                    def _walk_p(pn: Any) -> None:
                        for sub in pn:
                            stag = sub.tag.split("}")[-1]
                            if stag == "tbl":
                                nested_tbls.append(sub)
                            elif stag == "t":
                                p_parts.append(_extract_hwpx_t_text(sub))
                            else:
                                _walk_p(sub)

                    _walk_p(ch)
                    ptxt = " ".join("".join(p_parts).split())
                    if ptxt:
                        cell_paras.append(ptxt)
                elif ctag == "tbl":
                    nested_tbls.append(ch)
                else:
                    _walk_cell(ch)

        _walk_cell(tc_el)
        return " / ".join(cell_paras), nested_tbls

    def _process_hwpx_table(tbl_el: Any) -> None:
        tbl_rows: List[List[str]] = []
        deferred_subtables: List[Any] = []
        for tr in tbl_el:
            if tr.tag.split("}")[-1] != "tr":
                continue
            indexed_cells: List[Tuple[int, str]] = []
            seq_col = 0
            for tc in tr:
                if tc.tag.split("}")[-1] != "tc":
                    continue
                col_addr = seq_col
                for sub in tc:
                    if sub.tag.split("}")[-1] == "cellAddr":
                        raw_ca = sub.attrib.get("colAddr", "")
                        if raw_ca.isdigit():
                            col_addr = int(raw_ca)
                        break
                c_txt, sub_tbls = _extract_cell_text_and_subtables(tc)
                indexed_cells.append((col_addr, c_txt))
                deferred_subtables.extend(sub_tbls)
                seq_col = max(seq_col + 1, col_addr + 1)
            if indexed_cells:
                indexed_cells.sort(key=lambda item: item[0])
                row_vals = [val for _, val in indexed_cells]
                if any(row_vals):
                    tbl_rows.append(row_vals)
        _emit_table_rows(tbl_rows)
        for stbl in deferred_subtables:
            _process_hwpx_table(stbl)

    def _process_hwpx_paragraph(p_el: Any) -> None:
        nonlocal title_override
        para_parts: List[str] = []
        direct_tables: List[Any] = []

        def _walk_p_root(node: Any) -> None:
            for ch in node:
                ctag = ch.tag.split("}")[-1]
                if ctag == "tbl":
                    direct_tables.append(ch)
                elif ctag == "t":
                    para_parts.append(_extract_hwpx_t_text(ch))
                else:
                    _walk_p_root(ch)

        _walk_p_root(p_el)
        para = "\n".join(ln.strip() for ln in "".join(para_parts).splitlines() if ln.strip()).strip()
        if para:
            first_line = para.splitlines()[0].strip()
            if not title_override and 2 <= len(first_line) <= 80:
                title_override = first_line.lstrip("#").strip()
            if re.match(r"^(제\s*\d+\s*조|##?\s+|\d+\.\s+)", para) and not para.startswith("#"):
                lines.append(f"\n## {para}")
            else:
                lines.append(para)
        for tbl_el in direct_tables:
            _process_hwpx_table(tbl_el)

    try:
        with zipfile.ZipFile(fpath, "r") as zf:
            namelist = set(zf.namelist())
            if "Contents/content.hpf" in namelist:
                try:
                    hpf_root = ET.fromstring(zf.read("Contents/content.hpf"))
                    for el in hpf_root.iter():
                        if el.tag.split("}")[-1] == "title" and (el.text or "").strip():
                            cand_t = (el.text or "").strip()
                            if 2 <= len(cand_t) <= 80:
                                title_override = cand_t
                            break
                except Exception:
                    pass

            sec_files = sorted(
                (n for n in namelist if n.startswith("Contents/section") and n.endswith(".xml")),
                key=lambda s: (
                    int(re.search(r"(\d+)", s).group(1)) if re.search(r"(\d+)", s) else 9999,
                    s,
                ),
            )
            if sec_files:
                for sfile in sec_files:
                    sec_root = ET.fromstring(zf.read(sfile))
                    for child in sec_root:
                        ctag = child.tag.split("}")[-1]
                        if ctag == "p":
                            _process_hwpx_paragraph(child)
                        elif ctag == "tbl":
                            _process_hwpx_table(child)
            elif "Preview/PrvText.txt" in namelist:
                prv = zf.read("Preview/PrvText.txt").decode("utf-8", errors="replace").strip()
                if prv:
                    lines.append(prv)
    except Exception as exc:
        lines.append(f"[HWPX 파싱 경고: {exc}]")

    full_txt = "\n".join(lines)
    found_hashtags = re.findall(r"#[0-9A-Za-z가-힣_]{2,25}", full_txt[:1500])
    stem_toks = [t for t in re.split(r"[^0-9A-Za-z가-힣]+", fpath.stem) if len(t) >= 2]
    for tok in found_hashtags + [f"#{t}" for t in stem_toks[:8]]:
        if len(tag_tokens) < 18:
            tag_tokens.append(tok)

    tags_str = " ".join(dict.fromkeys(tag_tokens))
    doc_title = f"[한글(.hwpx) 문서] {title_override or fpath.stem}"
    return doc_title, full_txt, tags_str


_CFB_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_CFB_MAX_REG_SECT = 0xFFFFFFFA
_CFB_NOSTREAM = 0xFFFFFFFF

# HWP 5.0 Paragraph Text 8-WCHAR (16-byte) inline & extended control codes (Table 6 of HWP 5.0 Spec)
_HWP5_8WCHAR_CONTROLS = frozenset({
    1, 2, 3, 4, 5, 6, 7, 8, 9,
    11, 12, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23,
})


def _parse_cfb_streams(raw_bytes: bytes) -> Dict[str, bytes]:
    """
    Pure-Python stdlib Microsoft Compound File Binary (`[MS-CFB]` / OLE2 v3 & v4) parser.
    Extracts hierarchical stream paths (`FileHeader`, `PrvText`, `BodyText/Section0`, ...)
    handling DIFAT chains, FAT chains, and 64-byte MiniFAT streams (`< 4096 B`) safely.
    """
    if len(raw_bytes) < 512 or raw_bytes[:8] != _CFB_MAGIC:
        raise ValueError("Invalid MS-CFB magic header")

    sector_shift, mini_shift = struct.unpack_from("<HH", raw_bytes, 0x1E)
    if sector_shift not in (9, 12) or mini_shift != 6:
        raise ValueError(f"Unsupported CFB sector shifts: ({sector_shift}, {mini_shift})")

    sector_size = 1 << sector_shift
    mini_sector_size = 1 << mini_shift
    num_fat_sectors = struct.unpack_from("<I", raw_bytes, 0x2C)[0]
    first_dir_sector = struct.unpack_from("<I", raw_bytes, 0x30)[0]
    mini_cutoff = struct.unpack_from("<I", raw_bytes, 0x38)[0] or 4096
    first_minifat_sector = struct.unpack_from("<I", raw_bytes, 0x3C)[0]
    num_minifat_sectors = struct.unpack_from("<I", raw_bytes, 0x40)[0]
    first_difat_sector = struct.unpack_from("<I", raw_bytes, 0x44)[0]
    num_difat_sectors = struct.unpack_from("<I", raw_bytes, 0x48)[0]

    max_sectors = max(0, (len(raw_bytes) - 512) // sector_size)
    entries_per_sec = sector_size // 4

    difat: List[int] = [
        s for s in struct.unpack_from("<109I", raw_bytes, 0x4C) if s <= _CFB_MAX_REG_SECT
    ]
    cur_dif = first_difat_sector
    seen_dif = set()
    for _ in range(min(num_difat_sectors, max_sectors)):
        if cur_dif > _CFB_MAX_REG_SECT or cur_dif >= max_sectors or cur_dif in seen_dif:
            break
        seen_dif.add(cur_dif)
        off = 512 + cur_dif * sector_size
        vals = struct.unpack_from(f"<{entries_per_sec}I", raw_bytes, off)
        difat.extend(s for s in vals[:-1] if s <= _CFB_MAX_REG_SECT)
        cur_dif = vals[-1]

    fat: List[int] = []
    for fat_sec in difat[:num_fat_sectors]:
        if fat_sec >= max_sectors:
            continue
        off = 512 + fat_sec * sector_size
        if off + sector_size <= len(raw_bytes):
            fat.extend(struct.unpack_from(f"<{entries_per_sec}I", raw_bytes, off))

    def _read_fat_chain(start_sec: int, byte_len: Optional[int] = None) -> bytes:
        if start_sec > _CFB_MAX_REG_SECT or byte_len == 0:
            return b""
        chunks: List[bytes] = []
        cur = start_sec
        visited = set()
        total = 0
        while cur <= _CFB_MAX_REG_SECT and cur < max_sectors and cur not in visited:
            visited.add(cur)
            off = 512 + cur * sector_size
            chunk = raw_bytes[off : off + sector_size]
            if not chunk:
                break
            chunks.append(chunk)
            total += len(chunk)
            if byte_len is not None and total >= byte_len:
                break
            cur = fat[cur] if cur < len(fat) else _CFB_NOSTREAM
        joined = b"".join(chunks)
        return joined[:byte_len] if byte_len is not None else joined

    dir_bytes = _read_fat_chain(first_dir_sector)
    n_dirs = len(dir_bytes) // 128
    if n_dirs == 0:
        return {}

    dir_entries: List[Dict[str, Any]] = []
    for idx in range(n_dirs):
        eb = dir_bytes[idx * 128 : (idx + 1) * 128]
        name_cb = struct.unpack_from("<H", eb, 64)[0]
        obj_type = eb[66]
        left_id, right_id, child_id = struct.unpack_from("<III", eb, 68)
        start_sec = struct.unpack_from("<I", eb, 116)[0]
        stream_sz = struct.unpack_from("<Q", eb, 120)[0]
        if sector_size == 512:
            stream_sz &= 0xFFFFFFFF
        raw_nm = eb[: max(0, min(64, name_cb - 2))] if name_cb >= 2 else b""
        name_str = raw_nm.decode("utf-16le", errors="ignore").rstrip("\x00")
        dir_entries.append({
            "name": name_str,
            "type": obj_type,
            "left": left_id,
            "right": right_id,
            "child": child_id,
            "start": start_sec,
            "size": int(stream_sz),
        })

    minifat: List[int] = []
    if num_minifat_sectors > 0 and first_minifat_sector <= _CFB_MAX_REG_SECT:
        mf_bytes = _read_fat_chain(first_minifat_sector)
        mf_cnt = len(mf_bytes) // 4
        if mf_cnt > 0:
            minifat = list(struct.unpack_from(f"<{mf_cnt}I", mf_bytes, 0))

    root_entry = dir_entries[0]
    mini_stream = (
        _read_fat_chain(root_entry["start"], root_entry["size"])
        if root_entry["type"] == 5 and root_entry["size"] > 0
        else b""
    )
    max_mini_sectors = len(mini_stream) // mini_sector_size

    def _read_mini_chain(start_msec: int, byte_len: int) -> bytes:
        if start_msec > _CFB_MAX_REG_SECT or byte_len <= 0 or not mini_stream:
            return b""
        chunks: List[bytes] = []
        cur = start_msec
        visited = set()
        total = 0
        while cur <= _CFB_MAX_REG_SECT and cur < max_mini_sectors and cur not in visited:
            visited.add(cur)
            off = cur * mini_sector_size
            chunk = mini_stream[off : off + mini_sector_size]
            if not chunk:
                break
            chunks.append(chunk)
            total += len(chunk)
            if total >= byte_len:
                break
            cur = minifat[cur] if cur < len(minifat) else _CFB_NOSTREAM
        return b"".join(chunks)[:byte_len]

    streams: Dict[str, bytes] = {}
    visited_nodes = set()

    def _walk_tree(node_id: int, prefix: str) -> None:
        stack: List[int] = []
        cur = node_id
        while stack or (cur != _CFB_NOSTREAM and 0 <= cur < n_dirs and cur not in visited_nodes):
            if cur != _CFB_NOSTREAM and 0 <= cur < n_dirs and cur not in visited_nodes:
                visited_nodes.add(cur)
                stack.append(cur)
                cur = dir_entries[cur]["left"]
            else:
                nid = stack.pop()
                nd = dir_entries[nid]
                nm = nd["name"]
                otype = nd["type"]
                if otype == 1 and nm:
                    _walk_tree(nd["child"], f"{prefix}{nm}/")
                elif otype == 2 and nm:
                    sz = nd["size"]
                    st_data = (
                        _read_mini_chain(nd["start"], sz)
                        if sz < mini_cutoff
                        else _read_fat_chain(nd["start"], sz)
                    )
                    streams[f"{prefix}{nm}"] = st_data
                cur = nd["right"]

    if root_entry["child"] != _CFB_NOSTREAM:
        _walk_tree(root_entry["child"], "")
    return streams


def _decode_hwp5_para_text_wchars(payload: bytes) -> str:
    """
    Decodes an HWP 5.0 `HWPTAG_PARA_TEXT` (`tag_id = 67`) record payload cleanly into UTF-8 `str`,
    stepping +8 WCHARs (16 bytes) over inline/extended binary control descriptors so zero mojibake
    ever enters FTS5, and sanitizing UTF-16 surrogates.
    """
    import zlib  # noqa: F401 (kept close to HWP5 helpers)

    n_wchars = len(payload) // 2
    if n_wchars == 0:
        return ""
    wchars = struct.unpack_from(f"<{n_wchars}H", payload, 0)
    out_chars: List[str] = []
    i = 0
    while i < n_wchars:
        code = wchars[i]
        if code < 32:
            if code in _HWP5_8WCHAR_CONTROLS:
                if code == 9:
                    out_chars.append("\t")
                i += 8
                continue
            if code in (10, 13):
                out_chars.append("\n")
            elif code == 24:
                out_chars.append("-")
            elif code in (30, 31):
                out_chars.append(" ")
            i += 1
        elif 0xD800 <= code <= 0xDBFF:
            if i + 1 < n_wchars and 0xDC00 <= wchars[i + 1] <= 0xDFFF:
                cp = 0x10000 + ((code - 0xD800) << 10) + (wchars[i + 1] - 0xDC00)
                out_chars.append(chr(cp))
                i += 2
            else:
                i += 1
        elif 0xDC00 <= code <= 0xDFFF:
            i += 1
        else:
            out_chars.append(chr(code))
            i += 1
    return "".join(out_chars)


def _parse_hwp5_section_records(sec_bytes: bytes, tbl_start_idx: int = 0) -> Tuple[List[str], int]:
    """
    Walks a decompressed HWP 5.0 `BodyText/Section*` record stream, reconstructing `HWPTAG_TABLE`
    (`tag_id = 77`) + `HWPTAG_LIST_HEADER` (`tag_id = 72`) cells into structured `헤더: 값` cards
    and extracting body paragraphs from `HWPTAG_PARA_TEXT` (`tag_id = 67`).
    """
    records: List[Tuple[int, int, bytes]] = []
    pos = 0
    total_len = len(sec_bytes)
    while pos + 4 <= total_len:
        hdr = struct.unpack_from("<I", sec_bytes, pos)[0]
        pos += 4
        tag_id = hdr & 0x3FF
        level = (hdr >> 10) & 0x3FF
        rec_size = (hdr >> 20) & 0xFFF
        if rec_size == 0xFFF:
            if pos + 4 > total_len:
                break
            rec_size = struct.unpack_from("<I", sec_bytes, pos)[0]
            pos += 4
        if rec_size < 0 or pos + rec_size > total_len:
            break
        records.append((tag_id, level, sec_bytes[pos : pos + rec_size]))
        pos += rec_size

    out_lines: List[str] = []
    tbl_counter = tbl_start_idx
    idx = 0
    n_recs = len(records)

    while idx < n_recs:
        tag_id, tbl_level, payload = records[idx]
        # HWPTAG_TABLE == 0x10 + 61 == 77
        if tag_id == 77 and len(payload) >= 18:
            n_rows, n_cols = struct.unpack_from("<HH", payload, 4)
            if 1 <= n_rows <= 2000 and 1 <= n_cols <= 200 and len(payload) >= 18 + 2 * n_rows:
                row_cell_counts = list(struct.unpack_from(f"<{n_rows}H", payload, 18))
                expected_cells = sum(row_cell_counts)
                collected_cells: List[str] = []
                scan = idx + 1
                while scan < n_recs and len(collected_cells) < expected_cells:
                    s_tag, s_lvl, _ = records[scan]
                    if s_lvl < tbl_level:
                        break
                    # HWPTAG_LIST_HEADER == 0x10 + 56 == 72 marks each table cell header
                    if s_tag == 72 and s_lvl == tbl_level:
                        cell_parts: List[str] = []
                        scan += 1
                        while scan < n_recs:
                            c_tag, c_lvl, c_pay = records[scan]
                            if c_lvl <= tbl_level:
                                break
                            if c_tag == 67:
                                c_txt = " ".join(_decode_hwp5_para_text_wchars(c_pay).split())
                                if c_txt:
                                    cell_parts.append(c_txt)
                            scan += 1
                        collected_cells.append(" / ".join(cell_parts))
                    else:
                        scan += 1

                if collected_cells:
                    tbl_counter += 1
                    tbl_rows: List[List[str]] = []
                    cursor = 0
                    for r_cnt in row_cell_counts:
                        r_slice = collected_cells[cursor : cursor + r_cnt]
                        cursor += r_cnt
                        if r_slice and any(r_slice):
                            tbl_rows.append(r_slice)
                    if tbl_rows:
                        max_c = max(len(r) for r in tbl_rows)
                        norm_rows = [r + [""] * (max_c - len(r)) for r in tbl_rows]
                        headers = [h or f"열{i + 1}" for i, h in enumerate(norm_rows[0])]
                        out_lines.append(
                            f"\n### [한글(.hwp) 내장 표 #{tbl_counter}] (컬럼: {' | '.join(headers)})"
                        )
                        if len(norm_rows) == 1:
                            single = " | ".join(v for v in norm_rows[0] if v)
                            if single:
                                out_lines.append(f"- [표#{tbl_counter} 행 #1] {single}")
                        else:
                            for r_i, r_vals in enumerate(norm_rows[1:], start=1):
                                pairs = [
                                    f"{headers[c_i] if c_i < len(headers) else f'열{c_i + 1}'}: {v}"
                                    for c_i, v in enumerate(r_vals)
                                    if v
                                ]
                                if pairs:
                                    out_lines.append(f"- [표#{tbl_counter} 행 #{r_i}] " + " | ".join(pairs))
                    idx = scan
                    continue

        if tag_id == 67:
            raw_para = _decode_hwp5_para_text_wchars(payload)
            for ln in raw_para.splitlines():
                clean_ln = " ".join(ln.split())
                if not clean_ln:
                    continue
                if re.match(r"^(제\s*\d+\s*조|##?\s+|\d+\.\s+)", clean_ln) and not clean_ln.startswith("#"):
                    out_lines.append(f"\n## {clean_ln}")
                else:
                    out_lines.append(clean_ln)
        idx += 1

    return out_lines, tbl_counter


def _parse_hwp_file_for_fts5(fpath: Path) -> Tuple[str, str, str]:
    """
    Stage 12 Pure-Python stdlib `.hwp` parser supporting:
      1) HWP v5.0 Binary Compound File (`[MS-CFB]` / OLE2 + `zlib` raw deflate `BodyText/Section*` + `PrvText`),
      2) HWPX ZIP container saved with `.hwp` extension (`PK\\x03\\x04`),
      3) HWPML 2.x XML saved with `.hwp` extension (`<?xml` / `<HWPML`).
    Zero external packages required.
    """
    import xml.etree.ElementTree as ET
    import zlib

    raw = fpath.read_bytes()
    if raw[:4] == b"PK\x03\x04":
        return _parse_hwpx_file_for_fts5(fpath)

    head_strip = raw[:128].lstrip()
    if head_strip.startswith((b"<?xml", b"<HWPML", b"\xef\xbb\xbf<?xml")):
        lines_xml: List[str] = [f"# [한글(.hwp HWPML) 공문서/계약서] {fpath.name}"]
        try:
            root = ET.fromstring(raw.decode("utf-8", errors="replace"))
            for ch_el in root.iter():
                if ch_el.tag.split("}")[-1].upper() == "CHAR" and (ch_el.text or "").strip():
                    lines_xml.append((ch_el.text or "").strip())
        except Exception as exc:
            lines_xml.append(f"[HWPML 파싱 경고: {exc}]")
        stem_toks = [t for t in re.split(r"[^0-9A-Za-z가-힣]+", fpath.stem) if len(t) >= 2]
        tags_xml = " ".join(dict.fromkeys(["#한글문서", "#HWP"] + [f"#{t}" for t in stem_toks[:8]]))
        return f"[한글(.hwp) 문서] {fpath.stem}", "\n".join(lines_xml), tags_xml

    lines: List[str] = [f"# [한글(.hwp) 공문서/계약서] {fpath.name}"]
    tag_tokens: List[str] = ["#한글문서", "#HWP"]
    title_override = ""

    try:
        streams = _parse_cfb_streams(raw)
        fh = streams.get("FileHeader", b"")
        flags = struct.unpack_from("<I", fh, 36)[0] if len(fh) >= 40 else 0
        is_compressed = bool(flags & 0x01)
        is_encrypted = bool(flags & 0x02)
        is_distribute = bool(flags & 0x04)

        if is_encrypted:
            lines.append("[암호 설정된 HWP 문서: 비밀번호 해제가 필요합니다 (ERR_HWP_PASSWORD_ENCRYPTED)]")
        else:
            sec_keys = sorted(
                (k for k in streams if k.startswith("BodyText/Section")),
                key=lambda s: (
                    int(re.search(r"(\d+)", s).group(1)) if re.search(r"(\d+)", s) else 9999,
                    s,
                ),
            )
            extracted_body_lines: List[str] = []
            tbl_count = 0
            if sec_keys and not is_distribute:
                for skey in sec_keys:
                    s_raw = streams[skey]
                    if not s_raw:
                        continue
                    if is_compressed:
                        try:
                            s_dec = zlib.decompress(s_raw, -15)
                        except zlib.error:
                            s_dec = zlib.decompress(s_raw)
                    else:
                        s_dec = s_raw
                    sec_lines, tbl_count = _parse_hwp5_section_records(s_dec, tbl_count)
                    extracted_body_lines.extend(sec_lines)

            if extracted_body_lines:
                for bl in extracted_body_lines:
                    cand = bl.lstrip("#").strip()
                    if not title_override and cand and not cand.startswith("[한글(.hwp) 내장 표") and 2 <= len(cand) <= 80:
                        title_override = cand
                lines.extend(extracted_body_lines)
            elif "PrvText" in streams:
                prv_txt = streams["PrvText"].decode("utf-16le", errors="ignore").replace("\x00", "").strip()
                if prv_txt:
                    first_ln = prv_txt.splitlines()[0].strip()
                    if 2 <= len(first_ln) <= 80:
                        title_override = first_ln
                    lines.append(prv_txt)
    except Exception as exc:
        lines.append(f"[HWP 바이너리 파싱 경고: {exc}]")

    full_txt = "\n".join(lines)
    found_hashtags = re.findall(r"#[0-9A-Za-z가-힣_]{2,25}", full_txt[:1500])
    stem_toks = [t for t in re.split(r"[^0-9A-Za-z가-힣]+", fpath.stem) if len(t) >= 2]
    for tok in found_hashtags + [f"#{t}" for t in stem_toks[:8]]:
        if len(tag_tokens) < 18:
            tag_tokens.append(tok)

    tags_str = " ".join(dict.fromkeys(tag_tokens))
    doc_title = f"[한글(.hwp) 문서] {title_override or fpath.stem}"
    return doc_title, full_txt, tags_str


def _extract_pptx_txbody_lines(tx_el: Any) -> List[str]:
    """
    Extracts clean paragraph lines from a DrawingML `<p:txBody>` / `<dgm:t>` element,
    preserving `<a:r>`, `<a:fld>`, `<a:br/>` line breaks, and `<a:tab/>` tabs using stdlib only.
    """
    out_lines: List[str] = []
    for p_el in tx_el:
        if p_el.tag.split("}")[-1] != "p":
            continue
        buf: List[str] = []
        for ch in p_el:
            ctag = ch.tag.split("}")[-1]
            if ctag in ("r", "fld"):
                for sub in ch:
                    if sub.tag.split("}")[-1] == "t" and sub.text:
                        buf.append(sub.text)
            elif ctag == "br":
                buf.append("\n")
            elif ctag == "tab":
                buf.append("\t")
            elif ctag == "t" and ch.text:
                buf.append(ch.text)
        raw_p = "".join(buf)
        for seg in raw_p.splitlines():
            clean_seg = " ".join(seg.split())
            if clean_seg:
                out_lines.append(clean_seg)
    return out_lines


def _parse_pptx_table_rows(tbl_el: Any) -> List[List[str]]:
    """
    Extracts a 2D grid of cell strings from a DrawingML `<a:tbl>` element while preserving
    exact `<a:tblGrid>` column alignment across `gridSpan`/`hMerge` and `rowSpan`/`vMerge` cells.
    """
    raw_grid: List[List[Tuple[str, bool, bool, int]]] = []
    for tr in tbl_el:
        if tr.tag.split("}")[-1] != "tr":
            continue
        row_items: List[Tuple[str, bool, bool, int]] = []
        for tc in tr:
            if tc.tag.split("}")[-1] != "tc":
                continue
            h_merge = tc.attrib.get("hMerge", "0") in ("1", "true")
            v_merge = tc.attrib.get("vMerge", "0") in ("1", "true")
            try:
                grid_span = max(1, int(tc.attrib.get("gridSpan", "1")))
            except ValueError:
                grid_span = 1
            cell_lines: List[str] = []
            for sub in tc:
                if sub.tag.split("}")[-1] == "txBody":
                    cell_lines.extend(_extract_pptx_txbody_lines(sub))
            cell_txt = " / ".join(cell_lines).strip()
            row_items.append((cell_txt, h_merge, v_merge, grid_span))
        if row_items:
            raw_grid.append(row_items)

    if not raw_grid:
        return []

    resolved_rows: List[List[str]] = []
    for r_idx, row_items in enumerate(raw_grid):
        row_vals: List[str] = []
        carry_hdr = ""
        carry_span_left = 0
        for c_idx, (txt, h_merge, v_merge, g_span) in enumerate(row_items):
            val = txt
            if r_idx == 0:
                if not val and (h_merge or carry_span_left > 0) and carry_hdr:
                    val = carry_hdr
                elif val and g_span > 1:
                    carry_hdr = val
                    carry_span_left = g_span - 1
                else:
                    carry_hdr = ""
                    carry_span_left = 0
                if carry_span_left > 0 and txt == "":
                    carry_span_left -= 1
            else:
                if not val and v_merge and resolved_rows and c_idx < len(resolved_rows[-1]):
                    # Propagate vertically merged category/entity cell so row-level RAG retains subject context
                    if c_idx == 0 or len(row_items) <= 4:
                        val = resolved_rows[-1][c_idx]
            row_vals.append(val)
        if any(v for v in row_vals):
            resolved_rows.append(row_vals)
    return resolved_rows


def _parse_pptx_file_for_fts5(fpath: Path) -> Tuple[str, str, str]:
    """
    Stage 13 Zero-Dependency Pure-Python `.pptx` (OOXML PresentationML) parser for FTS5 indexing:
      1) Detects MS-CFB `EncryptedPackage` password-locked `.pptx` cleanly without external libs,
      2) Resolves exact visual presentation slide order via `ppt/presentation.xml` + `.rels`,
      3) Recursively walks `<p:spTree>` / `<p:grpSp>` / `<mc:AlternateContent>` while strictly
         separating `<p:sp>` shape text from `<p:graphicFrame><a:tbl>` tables (0% duplicate cells),
      4) Serializes `<a:tbl>` rows as `- [슬라이드#s 표#k 행 #r] 헤더: 값` compatible with the
         4-Layer Numeric Premise & Row-Swap Contradiction Guard,
      5) Extracts linked speaker notes (`notesSlides/notesSlide*.xml`, filtering `sldNum`/`ftr`)
         and SmartArt diagram text (`diagrams/data*.xml`) per slide.
    """
    import posixpath
    import xml.etree.ElementTree as ET
    import zipfile

    raw_bytes = fpath.read_bytes()
    if len(raw_bytes) >= 8 and raw_bytes[:8] == _CFB_MAGIC:
        try:
            cfb_streams = _parse_cfb_streams(raw_bytes)
            if "EncryptedPackage" in cfb_streams or "EncryptionInfo" in cfb_streams:
                return (
                    f"[파워포인트(.pptx) 문서] {fpath.stem}",
                    f"# [파워포인트(.pptx) 제안서/교안] {fpath.name}\n"
                    "[암호 설정된 PPTX 문서: 비밀번호 해제가 필요합니다 (ERR_PPTX_PASSWORD_ENCRYPTED)]",
                    f"#파워포인트 #PPTX #{re.sub(r'[^0-9A-Za-z가-힣]+', '', fpath.stem)[:16] or '암호문서'}",
                )
        except Exception:
            pass

    lines: List[str] = [f"# [파워포인트(.pptx) 제안서/교안] {fpath.name}"]
    tag_tokens: List[str] = ["#파워포인트", "#PPTX", "#슬라이드"]
    title_override = ""
    global_tbl_counter = 0

    def _norm_rel_target(base_part: str, target_val: str) -> str:
        t_clean = target_val.strip().replace("\\", "/")
        if t_clean.startswith("/"):
            return posixpath.normpath(t_clean.lstrip("/"))
        base_dir = posixpath.dirname(base_part)
        return posixpath.normpath(posixpath.join(base_dir, t_clean))

    try:
        with zipfile.ZipFile(fpath, "r") as zf:
            namelist = set(zf.namelist())

            # 1. Core metadata title (if non-generic)
            if "docProps/core.xml" in namelist:
                try:
                    c_root = ET.fromstring(zf.read("docProps/core.xml"))
                    for el in c_root.iter():
                        if el.tag.split("}")[-1] == "title" and (el.text or "").strip():
                            cand_t = (el.text or "").strip()
                            if cand_t.lower() not in ("파워포인트 프레젠테이션", "powerpoint presentation"):
                                title_override = cand_t[:80]
                                break
                except Exception:
                    pass

            # 2. Resolve exact presentation slide order via ppt/presentation.xml + _rels
            ordered_slide_paths: List[str] = []
            pres_rels_path = "ppt/_rels/presentation.xml.rels"
            pres_xml_path = "ppt/presentation.xml"
            if pres_xml_path in namelist and pres_rels_path in namelist:
                try:
                    rel_map: Dict[str, str] = {}
                    rels_root = ET.fromstring(zf.read(pres_rels_path))
                    for rel_el in rels_root.iter():
                        if rel_el.tag.split("}")[-1] == "Relationship":
                            r_id = rel_el.attrib.get("Id", "")
                            r_tgt = rel_el.attrib.get("Target", "")
                            if r_id and r_tgt:
                                norm_p = _norm_rel_target(pres_xml_path, r_tgt)
                                if norm_p in namelist and norm_p.startswith("ppt/slides/"):
                                    rel_map[r_id] = norm_p
                    pres_root = ET.fromstring(zf.read(pres_xml_path))
                    for sld_id_el in pres_root.iter():
                        if sld_id_el.tag.split("}")[-1] == "sldId":
                            rid_val = next(
                                (
                                    v
                                    for k, v in sld_id_el.attrib.items()
                                    if k.endswith("}id") or k == "r:id"
                                ),
                                "",
                            )
                            if rid_val in rel_map and rel_map[rid_val] not in ordered_slide_paths:
                                ordered_slide_paths.append(rel_map[rid_val])
                except Exception:
                    ordered_slide_paths = []

            if not ordered_slide_paths:
                ordered_slide_paths = sorted(
                    (
                        n
                        for n in namelist
                        if re.match(r"^ppt/slides/slide\d+\.xml$", n)
                    ),
                    key=lambda s: int(re.search(r"(\d+)", s).group(1)),  # type: ignore[union-attr]
                )

            consumed_notes_paths: Set[str] = set()

            for s_idx, s_path in enumerate(ordered_slide_paths, start=1):
                s_root = ET.fromstring(zf.read(s_path))
                slide_titles: List[str] = []
                slide_bullets: List[str] = []
                slide_tables: List[List[List[str]]] = []

                def _walk_shape_container(parent_el: Any) -> None:
                    for ch in parent_el:
                        ltag = ch.tag.split("}")[-1]
                        if ltag == "sp":
                            ph_type = ""
                            for nv in ch:
                                if nv.tag.split("}")[-1] == "nvSpPr":
                                    for nvpr in nv:
                                        if nvpr.tag.split("}")[-1] == "nvPr":
                                            for ph in nvpr:
                                                if ph.tag.split("}")[-1] == "ph":
                                                    ph_type = ph.attrib.get("type", "body")
                            if ph_type in ("sldNum", "dt", "ftr", "hdr"):
                                continue
                            for sub in ch:
                                if sub.tag.split("}")[-1] == "txBody":
                                    p_lines = _extract_pptx_txbody_lines(sub)
                                    if ph_type in ("title", "ctrTitle"):
                                        slide_titles.extend(p_lines)
                                    else:
                                        slide_bullets.extend(p_lines)
                        elif ltag == "graphicFrame":
                            for tbl_el in ch.iter():
                                if tbl_el.tag.split("}")[-1] == "tbl":
                                    parsed_rows = _parse_pptx_table_rows(tbl_el)
                                    if parsed_rows:
                                        slide_tables.append(parsed_rows)
                        elif ltag in ("cSld", "grpSp", "spTree"):
                            _walk_shape_container(ch)
                        elif ltag == "AlternateContent":
                            # Prefer Choice branch only so Fallback doesn't duplicate shapes/tables
                            choice_el = next(
                                (sub for sub in ch if sub.tag.split("}")[-1] == "Choice"),
                                None,
                            )
                            if choice_el is not None:
                                _walk_shape_container(choice_el)

                _walk_shape_container(s_root)

                # Resolve slide-level relationships: notesSlide & SmartArt diagramData
                slide_notes_lines: List[str] = []
                slide_diagram_lines: List[str] = []
                s_rels_path = f"{posixpath.dirname(s_path)}/_rels/{posixpath.basename(s_path)}.rels"
                notes_targets: List[str] = []
                diagram_targets: List[str] = []
                if s_rels_path in namelist:
                    try:
                        sr_root = ET.fromstring(zf.read(s_rels_path))
                        for rel_el in sr_root.iter():
                            if rel_el.tag.split("}")[-1] == "Relationship":
                                r_type = rel_el.attrib.get("Type", "")
                                r_tgt = rel_el.attrib.get("Target", "")
                                if not r_tgt:
                                    continue
                                norm_t = _norm_rel_target(s_path, r_tgt)
                                if norm_t not in namelist:
                                    continue
                                if r_type.endswith("/notesSlide"):
                                    notes_targets.append(norm_t)
                                elif r_type.endswith("/diagramData"):
                                    diagram_targets.append(norm_t)
                    except Exception:
                        pass
                else:
                    m_num = re.search(r"slide(\d+)\.xml$", s_path)
                    if m_num:
                        cand_note = f"ppt/notesSlides/notesSlide{m_num.group(1)}.xml"
                        if cand_note in namelist and cand_note not in consumed_notes_paths:
                            notes_targets.append(cand_note)

                for nt_path in notes_targets:
                    consumed_notes_paths.add(nt_path)
                    try:
                        n_root = ET.fromstring(zf.read(nt_path))
                        for sp in n_root.iter():
                            if sp.tag.split("}")[-1] != "sp":
                                continue
                            n_ph = ""
                            for nv in sp:
                                if nv.tag.split("}")[-1] == "nvSpPr":
                                    for nvpr in nv:
                                        if nvpr.tag.split("}")[-1] == "nvPr":
                                            for ph in nvpr:
                                                if ph.tag.split("}")[-1] == "ph":
                                                    n_ph = ph.attrib.get("type", "body")
                            if n_ph in ("sldNum", "dt", "ftr", "hdr", "sldImg"):
                                continue
                            for sub in sp:
                                if sub.tag.split("}")[-1] == "txBody":
                                    slide_notes_lines.extend(_extract_pptx_txbody_lines(sub))
                    except Exception:
                        pass

                for dg_path in diagram_targets:
                    try:
                        dg_root = ET.fromstring(zf.read(dg_path))
                        for pt in dg_root.iter():
                            if pt.tag.split("}")[-1] == "t" and len(pt) > 0:
                                slide_diagram_lines.extend(_extract_pptx_txbody_lines(pt))
                    except Exception:
                        pass

                if not (slide_titles or slide_bullets or slide_tables or slide_notes_lines or slide_diagram_lines):
                    continue

                s_heading = " — ".join(dict.fromkeys(slide_titles)) if slide_titles else f"슬라이드 {s_idx}"
                if not title_override and slide_titles:
                    title_override = slide_titles[0][:80]

                lines.append(f"\n## [슬라이드 #{s_idx}] {s_heading}")
                for b_ln in slide_bullets:
                    lines.append(f"- {b_ln}")

                for d_ln in dict.fromkeys(slide_diagram_lines):
                    if d_ln not in slide_bullets and d_ln not in slide_titles:
                        lines.append(f"- [도식] {d_ln}")

                for t_rows in slide_tables:
                    global_tbl_counter += 1
                    headers = [h or f"열{i + 1}" for i, h in enumerate(t_rows[0])]
                    for h_col in headers[:6]:
                        clean_h = re.sub(r"[^0-9A-Za-z가-힣_]", "", h_col)
                        if len(clean_h) >= 2 and len(tag_tokens) < 18:
                            tag_tokens.append(f"#{clean_h}")
                    lines.append(
                        f"\n### [PPTX 슬라이드 #{s_idx} 내장 표 #{global_tbl_counter}] "
                        f"(컬럼: {' | '.join(headers)})"
                    )
                    for r_i, r_vals in enumerate(t_rows[1:], start=1):
                        pairs = [
                            f"{headers[c_i] if c_i < len(headers) else f'열{c_i + 1}'}: {v}"
                            for c_i, v in enumerate(r_vals)
                            if v
                        ]
                        if pairs:
                            lines.append(
                                f"- [슬라이드#{s_idx} 표#{global_tbl_counter} 행 #{r_i}] "
                                + " | ".join(pairs)
                            )

                if slide_notes_lines:
                    lines.append(f"\n#### [슬라이드 #{s_idx} 발표자 노트]")
                    for n_ln in slide_notes_lines:
                        lines.append(f"- [발표자노트] {n_ln}")
    except Exception as exc:
        lines.append(f"[PPTX 파싱 경고: {exc}]")

    full_txt = "\n".join(lines)
    found_hashtags = re.findall(r"#[0-9A-Za-z가-힣_]{2,25}", full_txt[:1500])
    stem_toks = [t for t in re.split(r"[^0-9A-Za-z가-힣]+", fpath.stem) if len(t) >= 2]
    for tok in found_hashtags + [f"#{t}" for t in stem_toks[:8]]:
        if len(tag_tokens) < 18:
            tag_tokens.append(tok)

    tags_str = " ".join(dict.fromkeys(tag_tokens))
    doc_title = f"[파워포인트(.pptx) 문서] {title_override or fpath.stem}"
    return doc_title, full_txt, tags_str
