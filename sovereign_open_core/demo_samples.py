#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pure-Python OOXML Demo Sample Generator for Sovereign Offline AI Fortress v3.0
==============================================================================
Generates the 2 public-safe (Layer-A, fictitious companies `(주)테스트발주` /
`(주)테스트수급`) Office files required by the 90-Second Airplane-Mode Live Demo
(`submissions/external_proof_pack/02_90s_Airplane_Mode_Demo_Script.md`) using
ONLY Python standard library (`zipfile`, `xml.sax.saxutils`, `datetime`, `pathlib`)
with ZERO external pip dependencies:

  1. `01_구버전_견적서_v1.xlsx`
     - Merged banner (`A1:G1`), 2-row complex merged header (`A2:A3`, `D2:E2`, ...),
       vertical merged category (`A4:A5`), sharedStrings table, Excel formulas
       (`<f>D4*E4</f><v>42000000</v>` = 4,200만 원), Excel 1900 date serials
       (`46343` = `2026-11-17`), and baseline payment clause (`제3조`, 30일 / 연 15.5%).
  2. `02_수정합의_계약서_v2.docx`
     - Track-Changes deleted old values (`<w:del><w:delText>` for `4,200만원`,
       `2026년 11월 17일`, and deleted table row `DEMO-OLD-999` via `<w:trPr><w:del/>`)
       to prove Stage 15 zero false-positive redline filtering,
     - Confirmed `<w:ins>` price `4,800만원` (`+600만원 / +14.29%`) and delivery
       `2026년 12월 2일` (`+15일 연기`) in a vertically merged Word table (`<w:tbl>`),
     - Statutory toxic clauses (`제2조` 30일 검수/미발급 청구불가, `제3조` 90일 지급기일 &
       연 5% 지연이자, `제4조` 일 0.5% 무제한 지체상금 & 1년 하자담보) to exercise
       Stage 19 Risk Radar (`CRITICAL`) and Stage 21 D-Day Radar (`+10d`, `+60d` alerts),
     - `word/footnotes.xml` footnote `[각주 #1]` special terms for Stage 17 clause delta.
"""

from __future__ import annotations

import argparse
import datetime
import hashlib
import json
from pathlib import Path
from typing import Dict, List, Tuple
from xml.sax.saxutils import escape as xml_escape
import zipfile


def _excel_1900_serial(dt: datetime.date) -> int:
    """Converts a date to Excel 1900-system serial (including Lotus 1-2-3 leap-year offset)."""
    origin = datetime.date(1899, 12, 30)
    return (dt - origin).days


def build_demo_v1_xlsx_bytes() -> bytes:
    """Builds `01_구버전_견적서_v1.xlsx` as valid OOXML SpreadsheetML bytes (pure stdlib)."""
    sst: List[str] = []
    sst_idx: Dict[str, int] = {}

    def _intern(text: str) -> int:
        if text not in sst_idx:
            sst_idx[text] = len(sst)
            sst.append(text)
        return sst_idx[text]

    def _s_cell(ref: str, text: str, style: int = 0) -> str:
        idx = _intern(text)
        s_attr = f' s="{style}"' if style else ""
        return f'<c r="{ref}" t="s"{s_attr}><v>{idx}</v></c>'

    def _n_cell(ref: str, val: int | float, style: int = 0) -> str:
        s_attr = f' s="{style}"' if style else ""
        return f'<c r="{ref}"{s_attr}><v>{val}</v></c>'

    def _f_cell(ref: str, formula: str, cached_val: int | float, style: int = 1) -> str:
        return f'<c r="{ref}" s="{style}"><f>{xml_escape(formula)}</f><v>{cached_val}</v></c>'

    serial_2026_11_17 = _excel_1900_serial(datetime.date(2026, 11, 17))  # 46343

    rows_xml = [
        # Row 1: Full-width merged banner (`A1:G1`) -> parsed as `[시트개요]`
        (
            '<row r="1">'
            + _s_cell(
                "A1",
                "[견적서] (주)테스트발주 산업용 제어반 납품 구버전 견적서 v1 (공급사: (주)테스트수급 | 견적일: 2026-11-10)",
            )
            + "</row>"
        ),
        # Row 2: 2-row merged complex header (top)
        (
            '<row r="2">'
            + _s_cell("A2", "분류")
            + _s_cell("B2", "품목코드")
            + _s_cell("C2", "품목명")
            + _s_cell("D2", "산출내역")
            + _s_cell("F2", "공급가액")
            + _s_cell("G2", "납품기한")
            + "</row>"
        ),
        # Row 3: 2-row merged complex header (sub-headers under D2:E2)
        (
            '<row r="3">'
            + _s_cell("D3", "수량")
            + _s_cell("E3", "단가")
            + "</row>"
        ),
        # Row 4: Primary demo item DEMO-PLC-100 = 2 * 21,000,000 = 42,000,000 (4,200만 원)
        (
            '<row r="4">'
            + _s_cell("A4", "핵심제어설비")
            + _s_cell("B4", "DEMO-PLC-100")
            + _s_cell("C4", "산업용 메인 PLC 제어반")
            + _n_cell("D4", 2)
            + _n_cell("E4", 21000000, style=1)
            + _f_cell("F4", "D4*E4", 42000000, style=1)
            + _n_cell("G4", serial_2026_11_17, style=2)
            + "</row>"
        ),
        # Row 5: Secondary item DEMO-SEN-200 (vertical merge A4:A5 -> 핵심제어설비) = 4 * 2,000,000 = 8,000,000
        (
            '<row r="5">'
            + _s_cell("B5", "DEMO-SEN-200")
            + _s_cell("C5", "RS-485 산업용 센서 모듈")
            + _n_cell("D5", 4)
            + _n_cell("E5", 2000000, style=1)
            + _f_cell("F5", "D5*E5", 8000000, style=1)
            + _n_cell("G5", serial_2026_11_17, style=2)
            + "</row>"
        ),
        # Row 6: Full-width footer clause (`A6:G6`) -> parsed as `제3조 (대금 지급 조건)` for Stage 17 clause delta
        (
            '<row r="6">'
            + _s_cell(
                "A6",
                "제3조 (대금 지급 조건) 구버전 견적 기준 하도급 대금 지급기일은 목적물 수령일로부터 30일 이내 현금 지급하며, 지연이자율은 연 15.5%로 한다.",
            )
            + "</row>"
        ),
    ]

    sheet1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>"
        + "".join(rows_xml)
        + "</sheetData>"
        '<mergeCells count="8">'
        '<mergeCell ref="A1:G1"/>'
        '<mergeCell ref="A2:A3"/>'
        '<mergeCell ref="B2:B3"/>'
        '<mergeCell ref="C2:C3"/>'
        '<mergeCell ref="D2:E2"/>'
        '<mergeCell ref="F2:F3"/>'
        '<mergeCell ref="G2:G3"/>'
        '<mergeCell ref="A4:A5"/>'
        '<mergeCell ref="A6:G6"/>'
        "</mergeCells>"
        "</worksheet>"
    )
    # Fix mergeCells count accurately (9 merged ranges above)
    sheet1_xml = sheet1_xml.replace('<mergeCells count="8">', '<mergeCells count="9">')

    sst_items = "".join(f"<si><t>{xml_escape(s)}</t></si>" for s in sst)
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(sst)}" uniqueCount="{len(sst)}">'
        f"{sst_items}</sst>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="2">'
        '<numFmt numFmtId="164" formatCode="#,##0"/>'
        '<numFmt numFmtId="165" formatCode="yyyy-mm-dd"/>'
        "</numFmts>"
        '<fonts count="1"><font><sz val="11"/><name val="Malgun Gothic"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="단가견적서_v1" sheetId="1" r:id="rId1"/>'
        "</sheets>"
        "</workbook>"
    )

    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )

    import io

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
    return buf.getvalue()


def build_demo_v2_docx_bytes() -> bytes:
    """Builds `02_수정합의_계약서_v2.docx` as valid OOXML WordprocessingML bytes (pure stdlib)."""
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    def _p(inner_xml: str) -> str:
        return f"<w:p>{inner_xml}</w:p>"

    def _r(text: str) -> str:
        return f'<w:r><w:t xml:space="preserve">{xml_escape(text)}</w:t></w:r>'

    def _del(rev_id: int, text: str) -> str:
        return (
            f'<w:del w:id="{rev_id}" w:author="TestReviewer" w:date="2026-11-14T10:00:00Z">'
            f'<w:r><w:delText xml:space="preserve">{xml_escape(text)}</w:delText></w:r>'
            "</w:del>"
        )

    def _ins(rev_id: int, text: str) -> str:
        return (
            f'<w:ins w:id="{rev_id}" w:author="TestReviewer" w:date="2026-11-15T09:00:00Z">'
            f'<w:r><w:t xml:space="preserve">{xml_escape(text)}</w:t></w:r>'
            "</w:ins>"
        )

    def _tc(inner_p_xml: str, vmerge: str = "") -> str:
        vm_xml = ""
        if vmerge == "restart":
            vm_xml = '<w:tcPr><w:vMerge w:val="restart"/></w:tcPr>'
        elif vmerge == "continue":
            vm_xml = "<w:tcPr><w:vMerge/></w:tcPr>"
        return f"<w:tc>{vm_xml}<w:p>{inner_p_xml}</w:p></w:tc>"

    table_xml = (
        "<w:tbl>"
        # Header row
        "<w:tr>"
        + _tc(_r("분류"))
        + _tc(_r("품목코드"))
        + _tc(_r("품목명"))
        + _tc(_r("확정공급단가"))
        + _tc(_r("납품기한"))
        + "</w:tr>"
        # Row 1: DEMO-PLC-100 with redlined deleted 4,200만원 / 2026년 11월 17일 and confirmed 4,800만원 / 2026년 12월 2일
        "<w:tr>"
        + _tc(_r("핵심제어설비"), vmerge="restart")
        + _tc(_r("DEMO-PLC-100"))
        + _tc(_r("산업용 메인 PLC 제어반"))
        + _tc(_del(10, "4,200만원") + _ins(11, "4,800만원"))
        + _tc(_del(12, "2026년 11월 17일") + _ins(13, "2026년 12월 2일"))
        + "</w:tr>"
        # Row 2: DEMO-SEN-200 unchanged price 800만원, shifted delivery 2026년 12월 2일
        "<w:tr>"
        + _tc("", vmerge="continue")
        + _tc(_r("DEMO-SEN-200"))
        + _tc(_r("RS-485 산업용 센서 모듈"))
        + _tc(_r("800만원"))
        + _tc(_r("2026년 12월 2일"))
        + "</w:tr>"
        # Row 3: Track-Changes DELETED row (`<w:trPr><w:del/></w:trPr>`) -> Stage 15 must strip completely
        '<w:tr><w:trPr><w:del w:id="14" w:author="TestReviewer" w:date="2026-11-14T10:30:00Z"/></w:trPr>'
        + _tc(_r("삭제품목"))
        + _tc(_r("DEMO-OLD-999"))
        + _tc(_r("구버전 폐기 제어모듈"))
        + _tc(_r("9,900만원"))
        + _tc(_r("2026년 10월 1일"))
        + "</w:tr>"
        "</w:tbl>"
    )

    body_blocks = [
        _p(_r("[수정 합의 계약서 v2] 산업용 제어반 제작·납품 하도급 계약서 (발주자: (주)테스트발주 / 수급자: (주)테스트수급)")),
        _p(_r("체결일: 2026년 11월 15일")),
        _p(
            _r("제1조 (계약 목적 및 확정 금액) 본 계약의 핵심 품목(DEMO-PLC-100) 공급가액은 ")
            + _del(1, "구버전 4,200만원(납품기한 2026년 11월 17일)")
            + _ins(2, "확정 4,800만원(납품기한 2026년 12월 2일)")
            + _r("으로 합의한다.")
            + '<w:r><w:footnoteReference w:id="1"/></w:r>'
        ),
        table_xml,
        _p(
            _r(
                "제2조 (납품 및 검수 기한) 수급자는 계약 목적물을 2026년 12월 2일까지 납품 완료하며, "
                "발주자의 검수 기간은 목적물 수령일로부터 30일로 하고 검수 확인서 미발급 시 청구 불가하다."
            )
        ),
        _p(
            _r(
                "제3조 (대금 지급 조건) 하도급 대금 지급기일은 목적물 수령일로부터 90일 이내 현금 지급하며, "
                "대금 지급 지연이자율은 연 5%로 한다."
            )
        ),
        _p(
            _r(
                "제4조 (지체상금 및 하자담보) 납기 지연 시 수급자는 계약금액에 대해 1일당 0.5%의 지체상금을 "
                "상한 없음(무제한)으로 배상하며, 하자담보책임 기간은 납품일로부터 1년으로 한다."
            )
        ),
    ]

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}">'
        "<w:body>"
        + "".join(body_blocks)
        + "<w:sectPr/>"
        "</w:body>"
        "</w:document>"
    )

    footnotes_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:footnotes xmlns:w="{W_NS}">'
        '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
        '<w:footnote w:id="1"><w:p>'
        + _r(
            "긴급 공정 단축 합의에 따라 DEMO-PLC-100 확정공급단가를 4,800만원(+600만원, +14.29%)으로 조정하고 "
            "납기를 2026년 12월 2일(+15일 연기)로 변경함."
        )
        + "</w:p></w:footnote>"
        "</w:footnotes>"
    )

    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
        "</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>'
        "</Types>"
    )

    import io

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))
        zf.writestr("word/footnotes.xml", footnotes_xml.encode("utf-8"))
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml.encode("utf-8"))
    return buf.getvalue()


def _canonicalize_zip_bytes(
    raw_zip_bytes: bytes,
    fixed_date_time: Tuple[int, int, int, int, int, int] = (2026, 11, 30, 0, 0, 0),
) -> bytes:
    """Re-packs OOXML ZIP entries in sorted order with deterministic timestamps for stable SHA-256."""
    import io

    src_buf = io.BytesIO(raw_zip_bytes)
    dst_buf = io.BytesIO()
    with zipfile.ZipFile(src_buf, "r") as zin, zipfile.ZipFile(dst_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(zin.namelist()):
            data = zin.read(name)
            zi = zipfile.ZipInfo(filename=name, date_time=fixed_date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o644 << 16
            zout.writestr(zi, data)
    return dst_buf.getvalue()


def build_case2_rev1_pptx_bytes() -> bytes:
    """Builds `01_방산전원모듈_기술규격서_Rev1.pptx` (merged table + hidden speaker notes, pure stdlib)."""
    import io

    P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    def _sp_text(sp_id: int, name: str, lines: List[str], ph_type: str = "") -> str:
        ph_xml = f'<p:ph type="{ph_type}"/>' if ph_type else ""
        paras = "".join(
            f"<a:p><a:r><a:t>{xml_escape(ln)}</a:t></a:r></a:p>" for ln in lines
        )
        return (
            "<p:sp>"
            f'<p:nvSpPr><p:cNvPr id="{sp_id}" name="{xml_escape(name)}"/>'
            f"<p:cNvSpPr/><p:nvPr>{ph_xml}</p:nvPr></p:nvSpPr>"
            "<p:spPr/>"
            f"<p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody>"
            "</p:sp>"
        )

    def _tc(text: str, extra_attrs: str = "") -> str:
        attr_str = f" {extra_attrs}" if extra_attrs else ""
        return (
            f"<a:tc{attr_str}>"
            "<a:txBody><a:bodyPr/><a:lstStyle/>"
            f"<a:p><a:r><a:t>{xml_escape(text)}</a:t></a:r></a:p>"
            "</a:txBody><a:tcPr/>"
            "</a:tc>"
        )

    grid_cols = "".join('<a:gridCol w="1200000"/>' for _ in range(7))
    tbl_rows = (
        '<a:tr h="370840">'
        + _tc("구분")
        + _tc("품목코드")
        + _tc("품목명")
        + _tc("정격출력")
        + _tc("동작온도")
        + _tc("공급단가")
        + _tc("납품예정일")
        + "</a:tr>"
        '<a:tr h="370840">'
        + _tc("전원제어부", 'rowSpan="2"')
        + _tc("DEF-PSU-400")
        + _tc("군용 400Hz 전원모듈")
        + _tc("5kW")
        + _tc("125℃")
        + _tc("6,500만원")
        + _tc("2026-12-10")
        + "</a:tr>"
        '<a:tr h="370840">'
        + _tc("", 'vMerge="1"')
        + _tc("DEF-CON-220")
        + _tc("EMI 차폐 커넥터")
        + _tc("28V")
        + _tc("105℃")
        + _tc("1,200만원")
        + _tc("2026-12-10")
        + "</a:tr>"
    )

    slide1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sld xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        "<p:grpSpPr/>"
        + _sp_text(
            2,
            "Title 1",
            ["[기술규격서 Rev.1] (주)테스트체계 군용 전원모듈 기술규격 및 기준단가표 (공급사: (주)테스트정밀 | 기준일: 2026-11-12)"],
            ph_type="title",
        )
        + "<p:graphicFrame>"
        '<p:nvGraphicFramePr><p:cNvPr id="3" name="SpecTable"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        '<p:xfrm><a:off x="457200" y="1371600"/><a:ext cx="8400000" cy="1800000"/></p:xfrm>'
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        f"<a:tbl><a:tblPr/><a:tblGrid>{grid_cols}</a:tblGrid>{tbl_rows}</a:tbl>"
        "</a:graphicData></a:graphic></p:graphicFrame>"
        "</p:spTree></p:cSld></p:sld>"
    )

    notes1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:notes xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        "<p:grpSpPr/>"
        + _sp_text(
            2,
            "Notes Placeholder",
            [
                "DEF-PSU-400 정격 5kW→7.5kW 및 내열 125℃→155℃ 상향(ECO) 시 군용 방열판·금형 재제작비 1,350만원 추가 발생하며, "
                "전용 금형(취득가 4,200만원)은 수급인 공장 점유 하에 500대 분할 상각 조건임."
            ],
            ph_type="body",
        )
        + "</p:spTree></p:cSld></p:notes>"
    )

    slide2_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:sld xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        "<p:cSld><p:spTree>"
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        "<p:grpSpPr/>"
        + _sp_text(2, "Title 2", ["기본 계약·지식재산권·비밀유지 기준 조건 (Rev.1 기준선)"], ph_type="title")
        + _sp_text(
            3,
            "Clauses 2",
            [
                "제4조 (지식재산권) 수급인이 기존에 보유한 배경기술은 수급인에 귀속하며, 본 과업 신규 성과물은 상호 협의로 정한다.",
                "제5조 (설계변경 및 원가조정) ECO 사양 상향으로 원재료 비중 10% 이상 변동 시 하도급 납품대금 연동제에 따라 단가를 조정한다.",
                "제6조 (비밀유지 및 지체상금) 비밀유지 의무 기간은 3년으로 하며, 납기 지연 시 지체상금은 일 0.1%(상한 10%)로 한다.",
                "제7조 (해지 및 분쟁해결) 계약 해지는 서면 30일 전 통지 및 상호 합의에 의하며 분쟁은 관할 법원 절차에 따른다.",
            ],
            ph_type="body",
        )
        + "</p:spTree></p:cSld></p:sld>"
    )

    slide1_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>'
        "</Relationships>"
    )

    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:presentation xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}">'
        "<p:sldIdLst>"
        '<p:sldId id="256" r:id="rId1"/>'
        '<p:sldId id="257" r:id="rId2"/>'
        "</p:sldIdLst>"
        '<p:sldSz cx="9144000" cy="6858000"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        "</p:presentation>"
    )

    pres_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>'
        "</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        "</Relationships>"
    )

    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        "<dc:title>(주)테스트체계 군용 전원모듈 기술규격서 Rev.1</dc:title>"
        "</cp:coreProperties>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
        '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        '<Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        "</Types>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
        zf.writestr("ppt/presentation.xml", pres_xml.encode("utf-8"))
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels_xml.encode("utf-8"))
        zf.writestr("ppt/slides/slide1.xml", slide1_xml.encode("utf-8"))
        zf.writestr("ppt/slides/_rels/slide1.xml.rels", slide1_rels_xml.encode("utf-8"))
        zf.writestr("ppt/slides/slide2.xml", slide2_xml.encode("utf-8"))
        zf.writestr("ppt/notesSlides/notesSlide1.xml", notes1_xml.encode("utf-8"))
    return _canonicalize_zip_bytes(buf.getvalue())


def build_case2_rev2_eco_xlsx_bytes() -> bytes:
    """Builds `02_ECO_설계변경_원가통보서_Rev2.xlsx` (2 sheets, merged headers, formulas, 5 defense/mfg toxic rules)."""
    import io

    sst: List[str] = []
    sst_idx: Dict[str, int] = {}

    def _intern(text: str) -> int:
        if text not in sst_idx:
            sst_idx[text] = len(sst)
            sst.append(text)
        return sst_idx[text]

    def _s_cell(ref: str, text: str, style: int = 0) -> str:
        idx = _intern(text)
        s_attr = f' s="{style}"' if style else ""
        return f'<c r="{ref}" t="s"{s_attr}><v>{idx}</v></c>'

    def _n_cell(ref: str, val: int | float, style: int = 0) -> str:
        s_attr = f' s="{style}"' if style else ""
        return f'<c r="{ref}"{s_attr}><v>{val}</v></c>'

    def _f_cell(ref: str, formula: str, cached_val: int | float, style: int = 1) -> str:
        return f'<c r="{ref}" s="{style}"><f>{xml_escape(formula)}</f><v>{cached_val}</v></c>'

    serial_2026_12_28 = _excel_1900_serial(datetime.date(2026, 12, 28))  # 46384

    sheet1_rows = [
        '<row r="1">'
        + _s_cell("A1", "[ECO 통보서 Rev.2] (주)테스트체계 군용 전원모듈 설계변경(ECO-2026-04) 내역서 (작성일: 2026-11-20)")
        + "</row>",
        '<row r="2">'
        + _s_cell("A2", "구분")
        + _s_cell("B2", "품목코드")
        + _s_cell("C2", "품목명")
        + _s_cell("D2", "핵심규격")
        + _s_cell("F2", "공급단가")
        + _s_cell("G2", "납품예정일")
        + "</row>",
        '<row r="3">'
        + _s_cell("D3", "정격출력")
        + _s_cell("E3", "동작온도")
        + "</row>",
        '<row r="4">'
        + _s_cell("A4", "전원제어부")
        + _s_cell("B4", "DEF-PSU-400")
        + _s_cell("C4", "군용 400Hz 전원모듈")
        + _s_cell("D4", "7.5kW")
        + _s_cell("E4", "155℃")
        + _f_cell("F4", "15700000*5", 78500000, style=1)
        + _n_cell("G4", serial_2026_12_28, style=2)
        + "</row>",
        '<row r="5">'
        + _s_cell("B5", "DEF-CON-220")
        + _s_cell("C5", "EMI 차폐 커넥터")
        + _s_cell("D5", "28V")
        + _s_cell("E5", "105℃")
        + _f_cell("F5", "2400000*5", 12000000, style=1)
        + _n_cell("G5", serial_2026_12_28, style=2)
        + "</row>",
        '<row r="6">'
        + _s_cell("A6", "제4조 (지식재산권) 본 과업에서 도출된 배경기술·원시코드(Source Code) 및 지식재산권 일체는 발주처에 단독 귀속하며 무상 귀속한다.")
        + "</row>",
        '<row r="7">'
        + _s_cell("A7", "제5조 (설계변경 무상수행) 과업지시서(SOW) 외 ECO 설계변경 및 추가 환경시험 요구사항은 계약금액 증액 없이 무상으로 추가 공급·수행한다.")
        + "</row>",
        '<row r="8">'
        + _s_cell("A8", "제6조 (비밀유지 위약벌) NDA 위반 또는 사양 미달 시 손해배상과 별도로 계약금액의 30%를 위약벌로 즉시 배상한다.")
        + "</row>",
        '<row r="9">'
        + _s_cell("A9", "제7조 (임의해지 및 부제소) 발주처는 사업 변경 시 본 계약을 임의로 해지할 수 있으며 수급인은 민·형사상 일체의 이의를 제기하지 않는다(부제소).")
        + "</row>",
        '<row r="10">'
        + _s_cell("A10", "제8조 (검수 및 하자담보) 발주처의 인수검사 기간은 목적물 수령일로부터 30일로 하며, 하자담보책임 만료일은 2028년 12월 28일로 한다.")
        + "</row>",
    ]

    sheet1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>"
        + "".join(sheet1_rows)
        + "</sheetData>"
        '<mergeCells count="13">'
        '<mergeCell ref="A1:G1"/>'
        '<mergeCell ref="A2:A3"/>'
        '<mergeCell ref="B2:B3"/>'
        '<mergeCell ref="C2:C3"/>'
        '<mergeCell ref="D2:E2"/>'
        '<mergeCell ref="F2:F3"/>'
        '<mergeCell ref="G2:G3"/>'
        '<mergeCell ref="A4:A5"/>'
        '<mergeCell ref="A6:G6"/>'
        '<mergeCell ref="A7:G7"/>'
        '<mergeCell ref="A8:G8"/>'
        '<mergeCell ref="A9:G9"/>'
        '<mergeCell ref="A10:G10"/>'
        "</mergeCells>"
        "</worksheet>"
    )

    sst_items = "".join(f"<si><t>{xml_escape(s)}</t></si>" for s in sst)
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(sst)}" uniqueCount="{len(sst)}">'
        f"{sst_items}</sst>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="2">'
        '<numFmt numFmtId="164" formatCode="#,##0"/>'
        '<numFmt numFmtId="165" formatCode="yyyy-mm-dd"/>'
        "</numFmts>"
        '<fonts count="1"><font><sz val="11"/><name val="Malgun Gothic"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="ECO_변경내역및특약" sheetId="1" r:id="rId1"/>'
        "</sheets>"
        "</workbook>"
    )

    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
    return _canonicalize_zip_bytes(buf.getvalue())


def generate_case2_samples(out_dir: Path) -> Dict[str, object]:
    """Generates both Case 2 Defense/Manufacturing NDA/ECO Office files into `out_dir`."""
    out_dir.mkdir(parents=True, exist_ok=True)
    pptx_path = out_dir / "01_방산전원모듈_기술규격서_Rev1.pptx"
    xlsx_path = out_dir / "02_ECO_설계변경_원가통보서_Rev2.xlsx"

    pptx_bytes = build_case2_rev1_pptx_bytes()
    xlsx_bytes = build_case2_rev2_eco_xlsx_bytes()

    pptx_path.write_bytes(pptx_bytes)
    xlsx_path.write_bytes(xlsx_bytes)

    return {
        "status": "CASE2_SAMPLES_GENERATED",
        "output_dir": str(out_dir.resolve()),
        "files": [
            {
                "filename": pptx_path.name,
                "path": str(pptx_path.resolve()),
                "bytes": len(pptx_bytes),
                "sha256": hashlib.sha256(pptx_bytes).hexdigest(),
            },
            {
                "filename": xlsx_path.name,
                "path": str(xlsx_path.resolve()),
                "bytes": len(xlsx_bytes),
                "sha256": hashlib.sha256(xlsx_bytes).hexdigest(),
            },
        ],
    }


def _canonicalize_hwpx_zip_bytes(
    entries: List[Tuple[str, bytes, bool]],
    fixed_date_time: Tuple[int, int, int, int, int, int] = (2026, 11, 30, 0, 0, 0),
) -> bytes:
    """
    Packs a KS X 6101 OWPML (`.hwpx`) archive with `mimetype` uncompressed (`ZIP_STORED`)
    as the very first entry and all remaining XML parts deterministically sorted & deflated.
    """
    import io

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        for name, data, is_stored in entries:
            zi = zipfile.ZipInfo(filename=name, date_time=fixed_date_time)
            zi.compress_type = zipfile.ZIP_STORED if is_stored else zipfile.ZIP_DEFLATED
            zi.external_attr = 0o644 << 16
            zf.writestr(zi, data)
    return buf.getvalue()


def build_case3_rfp_hwpx_bytes() -> bytes:
    """
    Builds `01_공공AI플랫폼_제안요청서_RFP.hwpx` (Case 3: Public Procurement SW/SI RFP)
    using pure stdlib KS X 6101 OWPML XML:
      - `mimetype` (`ZIP_STORED` first entry) + `Contents/content.hpf` `<opf:title>`,
      - Outer `<hp:tbl>` with `<hp:cellAddr colAddr="..."/>` + inline `<hp:fwSpace/>`/`<hp:lineBreak/>`
        for `PUB-SW-01` (`240,000,000원`, `2027-04-30`) and `PUB-HW-02` (`120,000,000원`, `2027-04-30`),
      - Nested `<hp:tbl>` inside `<hp:tc>` (Korean public RFP nested table trap: staffing grade & monthly rate
        breakdown, extracted losslessly as `[한글(.hwpx) 내장 표 #2]` by Stage 12 `_parse_hwpx_file_for_fts5`),
      - 5 public-procurement toxic clauses (`제10조`~`제14조`) triggering Stage 19 `CRITICAL 100/100`
        (6 rules incl. `HIGH_LIQUIDATED_DAMAGES_CAP` 30% & `DISGUISED_FREELANCER_LABOR_RECLASSIFICATION` 3.3%).
    """
    ns_hp = "http://www.hancom.co.kr/hwpml/2011/paragraph"
    ns_hs = "http://www.hancom.co.kr/hwpml/2011/section"

    def _p(text: str, extra_inner: str = "") -> str:
        return f"<hp:p><hp:run><hp:t>{xml_escape(text)}</hp:t>{extra_inner}</hp:run></hp:p>"

    def _tc(col_idx: int, row_idx: int, text: str, nested_tbl_xml: str = "", use_fwspace: bool = False) -> str:
        if use_fwspace and " " in text:
            t_parts = text.split(" ", 1)
            t_inner = f"{xml_escape(t_parts[0])}<hp:fwSpace/>{xml_escape(t_parts[1])}"
        else:
            t_inner = xml_escape(text)
        return (
            "<hp:tc>"
            f'<hp:cellAddr colAddr="{col_idx}" rowAddr="{row_idx}"/>'
            '<hp:cellSpan colSpan="1" rowSpan="1"/>'
            "<hp:subList>"
            f"<hp:p><hp:run><hp:t>{t_inner}</hp:t></hp:run></hp:p>"
            f"{nested_tbl_xml}"
            "</hp:subList>"
            "</hp:tc>"
        )

    # Nested `<hp:tbl>` inside outer cell (`PUB-SW-01` 과업요건) — staffing & rate breakdown
    nested_rows = [
        ["품목코드", "품목명", "투입인원", "공급가액", "근무형태"],
        ["ROLE-PM-01", "특급 PM (5개월)", "1명", "1,100만원", "정규 상주"],
        ["ROLE-DEV-02", "고급 개발 (5개월)", "2명", "850만원", "정규 상주"],
        ["ROLE-FR-03", "중급 프리랜서 3.3% (5개월)", "3명", "520만원", "09시 출근 고정석 상주"],
    ]
    nested_trs = []
    for r_i, r_vals in enumerate(nested_rows):
        tcs = "".join(_tc(c_i, r_i, v) for c_i, v in enumerate(r_vals))
        nested_trs.append(f"<hp:tr>{tcs}</hp:tr>")
    nested_tbl_xml = (
        f'<hp:p><hp:run><hp:tbl rowCnt="{len(nested_rows)}" colCnt="5">'
        + "".join(nested_trs)
        + "</hp:tbl></hp:run></hp:p>"
    )

    outer_header = ["분류", "품목코드", "품목명", "과업요건", "공급가액", "납품기한"]
    outer_row1_tcs = "".join(
        [
            _tc(0, 1, "SW구축"),
            _tc(1, 1, "PUB-SW-01"),
            _tc(2, 1, "AI 코어·RAG 엔진 구축", use_fwspace=True),
            _tc(3, 1, "온프레미스 RAG·HWPX 파서(상주 6명)", nested_tbl_xml=nested_tbl_xml),
            _tc(4, 1, "240,000,000원"),
            _tc(5, 1, "2027-04-30"),
        ]
    )
    outer_row2_tcs = "".join(
        [
            _tc(0, 2, "인프라"),
            _tc(1, 2, "PUB-HW-02"),
            _tc(2, 2, "국정원 N2SF 보안서버·망연계", use_fwspace=True),
            _tc(3, 2, "64KB 헤더잠금·망연계 장비 2식"),
            _tc(4, 2, "120,000,000원"),
            _tc(5, 2, "2027-04-30"),
        ]
    )
    outer_hdr_tcs = "".join(_tc(c_i, 0, h) for c_i, h in enumerate(outer_header))
    outer_tbl_xml = (
        '<hp:tbl rowCnt="3" colCnt="6">'
        f"<hp:tr>{outer_hdr_tcs}</hp:tr>"
        f"<hp:tr>{outer_row1_tcs}</hp:tr>"
        f"<hp:tr>{outer_row2_tcs}</hp:tr>"
        "</hp:tbl>"
    )

    clauses_xml = "".join(
        [
            _p(
                "제10조 (지체상금): 계약상대자가 납품기한(2027-04-30) 내에 과업을 완료하지 못한 경우 "
                "지체일수 매 1일당 계약금액의 일 0.25%(지체상금률 0.25%)를 지체상금으로 부과하며, "
                "지체상금 총액 상한선은 계약금액의 30%로 한다."
            ),
            _p(
                "제11조 (추가과업 및 하자담보): 과업지시서 외 발주처의 추가 요구사항 및 타 시스템 연동 기능은 "
                "계약금액 증액 없이 무상으로 추가 개발한다. 최종 검수 완료 후 하자담보 기간은 2년으로 한다."
            ),
            _p(
                "제12조 (지식재산권 및 원시코드 귀속): 본 사업 산출물과 수급인의 기존 배경기술 원시코드(소스코드) 및 "
                "지식재산권 일체는 용역계약일반조건 제56조에 불구하고 발주처에 단독 귀속하며 무상 귀속한다."
            ),
            _p(
                "제13조 (투입인력 근무형태): 본 사업에 투입되는 외부 프리랜서(3.3% 사업소득) 3인은 "
                "평일 09시 출근 의무 및 발주처 지정 고정석에 상주하며 발주처 지휘 감독 하에 전속 근무한다."
            ),
            _p(
                "제14조 (물가변동 배제 및 임의해지): 계약체결일 이후 물가변동(ESC)에 따른 계약금액 조정은 일체 배제하며, "
                "발주처 사정에 따라 계약을 일방적으로 해지할 수 있으며 수급인은 민·형사상 일체의 이의를 제기하지 아니한다(부제소 특약)."
            ),
        ]
    )

    section0_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<hs:sec xmlns:hp="{ns_hp}" xmlns:hs="{ns_hs}">'
        + _p("[제안요청서] 공공 AI 통합지식플랫폼 구축사업 RFP (가칭 한국테스트디지털진흥원 | 작성일: 2026-11-25)")
        + "<hp:p><hp:run><hp:t>사업 총 배정예산: 금 3억 6,000만 원(부가세 포함)<hp:lineBreak/>"
          "국정원 국가·공공기관 AI 보안 가이드북(2025.12) 및 N2SF 망분리 기준 준수 — 외부 클라우드 AI 업로드 금지</hp:t></hp:run></hp:p>"
        + outer_tbl_xml
        + clauses_xml
        + "</hs:sec>"
    )

    content_hpf_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<opf:package xmlns:opf="http://www.idpf.org/2007/opf/" version="" unique-identifier="">'
        "<opf:metadata>"
        "<opf:title>[제안요청서] 공공 AI 통합지식플랫폼 구축사업 RFP (한국테스트디지털진흥원)</opf:title>"
        "<opf:language>ko</opf:language>"
        "</opf:metadata>"
        "<opf:manifest>"
        '<opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>'
        '<opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>'
        "</opf:manifest>"
        "<opf:spine><opf:itemref idref=\"section0\" linear=\"yes\"/></opf:spine>"
        "</opf:package>"
    )

    header_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<hh:head xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" version="1.4" secCnt="1"/>'
    )
    version_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" '
        'tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="1" buildNumber="0"/>'
    )
    container_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container">'
        "<ocf:rootfiles>"
        '<ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/>'
        "</ocf:rootfiles>"
        "</ocf:container>"
    )
    prv_text = (
        "[제안요청서] 공공 AI 통합지식플랫폼 구축사업 RFP\n"
        "PUB-SW-01 AI 코어·RAG 엔진 구축 240,000,000원 2027-04-30\n"
        "PUB-HW-02 국정원 N2SF 보안서버·망연계 120,000,000원 2027-04-30\n"
    )

    entries = [
        ("mimetype", b"application/hwp+zip", True),
        ("Contents/content.hpf", content_hpf_xml.encode("utf-8"), False),
        ("Contents/header.xml", header_xml.encode("utf-8"), False),
        ("Contents/section0.xml", section0_xml.encode("utf-8"), False),
        ("META-INF/container.xml", container_xml.encode("utf-8"), False),
        ("Preview/PrvText.txt", prv_text.encode("utf-8"), False),
        ("version.xml", version_xml.encode("utf-8"), False),
    ]
    return _canonicalize_hwpx_zip_bytes(entries)


def build_case3_cost_xlsx_bytes() -> bytes:
    """
    Builds `02_내부_입찰원가산출서_v2.xlsx` (Case 3: Bidder Internal Cost & Legal Counter-Proposal)
    as valid canonical OOXML SpreadsheetML bytes (pure stdlib):
      - 2-row merged complex header (`A2:A3`, `D2:E2` 산출내역 -> 투입량/단가),
      - Live Excel formulas (`<f>D4*E4</f><v>278400000</v>`, `<f>D5*E5</f><v>114000000</v>`) exposing
        `PUB-SW-01` cost overrun (`+3,840만원 / +16.00%`) and `+20일` schedule slip (`2027-05-20`),
      - Clean statutory negotiation clauses (`제10조`~`제14조`, Stage 19 `SAFE 0점` baseline contrasting
        against the `CRITICAL 100점` RFP `.hwpx`).
    """
    import io

    sst: List[str] = []
    sst_idx: Dict[str, int] = {}

    def _intern(text: str) -> int:
        if text not in sst_idx:
            sst_idx[text] = len(sst)
            sst.append(text)
        return sst_idx[text]

    def _s_cell(ref: str, text: str, style: int = 0) -> str:
        idx = _intern(text)
        s_attr = f' s="{style}"' if style else ""
        return f'<c r="{ref}" t="s"{s_attr}><v>{idx}</v></c>'

    def _n_cell(ref: str, val: int | float, style: int = 0) -> str:
        s_attr = f' s="{style}"' if style else ""
        return f'<c r="{ref}"{s_attr}><v>{val}</v></c>'

    def _f_cell(ref: str, formula: str, cached_val: int | float, style: int = 1) -> str:
        return f'<c r="{ref}" s="{style}"><f>{xml_escape(formula)}</f><v>{cached_val}</v></c>'

    serial_2027_05_20 = _excel_1900_serial(datetime.date(2027, 5, 20))  # 46527
    serial_2027_04_30 = _excel_1900_serial(datetime.date(2027, 4, 30))  # 46507

    rows_xml = [
        (
            '<row r="1">'
            + _s_cell(
                "A1",
                "[대외비 입찰원가] (주)테스트시스템즈 공공 AI 통합지식플랫폼 내부 원가산출서 및 법무검토 v2 (작성일: 2026-11-25)",
            )
            + "</row>"
        ),
        (
            '<row r="2">'
            + _s_cell("A2", "분류")
            + _s_cell("B2", "품목코드")
            + _s_cell("C2", "품목명")
            + _s_cell("D2", "산출내역")
            + _s_cell("F2", "공급가액")
            + _s_cell("G2", "납품기한")
            + "</row>"
        ),
        (
            '<row r="3">'
            + _s_cell("D3", "투입량(M/M·식)")
            + _s_cell("E3", "단가(원)")
            + "</row>"
        ),
        (
            '<row r="4">'
            + _s_cell("A4", "SW구축")
            + _s_cell("B4", "PUB-SW-01")
            + _s_cell("C4", "AI 코어·RAG 엔진 구축")
            + _n_cell("D4", 30)
            + _n_cell("E4", 9280000, style=1)
            + _f_cell("F4", "D4*E4", 278400000, style=1)
            + _n_cell("G4", serial_2027_05_20, style=2)
            + "</row>"
        ),
        (
            '<row r="5">'
            + _s_cell("A5", "인프라")
            + _s_cell("B5", "PUB-HW-02")
            + _s_cell("C5", "국정원 N2SF 보안서버·망연계")
            + _n_cell("D5", 2)
            + _n_cell("E5", 57000000, style=1)
            + _f_cell("F5", "D5*E5", 114000000, style=1)
            + _n_cell("G5", serial_2027_04_30, style=2)
            + "</row>"
        ),
        (
            '<row r="6">'
            + _s_cell(
                "A6",
                "제10조 (지체상금 협상안): 국가계약법 시행규칙 제75조 용역 표준 지체상금률 일 0.125% 및 총액 상한선 10% 적용을 발주처에 질의·수정 요청한다.",
            )
            + "</row>"
        ),
        (
            '<row r="7">'
            + _s_cell(
                "A7",
                "제11조 (추가과업 및 검수 기준): 과업지시서(RFP) 범위 외 신규 요구사항은 과업심의위원회를 거쳐 적정 대가를 별도 정산하며, 검수 기간은 납품 후 10일 이내로 명시한다.",
            )
            + "</row>"
        ),
        (
            '<row r="8">'
            + _s_cell(
                "A8",
                "제12조 (지식재산권 공동소유 기준): 용역계약일반조건 제56조에 따라 산출물 지식재산권은 발주기관과 계약상대자가 공동 소유하며, 당사 기존 배경기술 원천권리는 당사에 유보한다.",
            )
            + "</row>"
        ),
        (
            '<row r="9">'
            + _s_cell(
                "A9",
                "제13조 (투입인력 노무 리스크 검토): 상시근로자 3인 외 외부 협력인력 3인 투입 시 실질 6인(5인 상전이) 근로자성 재분류 및 3년 소급 리스크 방지를 위해 산출물 단위 도급 계약과 자율근무로 전환한다.",
            )
            + "</row>"
        ),
        (
            '<row r="10">'
            + _s_cell(
                "A10",
                "제14조 (공공 물가변동 ESC 기준): 국가계약법 시행령 제64조(계약체결 후 90일 경과 및 품목·지수조정률 3% 이상 변동)에 따라 미이행 잔여분 2억 4,000만 원에 대한 물가변동 조정 청구권을 유보한다.",
            )
            + "</row>"
        ),
    ]

    merges = [
        "A1:G1",
        "A2:A3",
        "B2:B3",
        "C2:C3",
        "D2:E2",
        "F2:F3",
        "G2:G3",
        "A6:G6",
        "A7:G7",
        "A8:G8",
        "A9:G9",
        "A10:G10",
    ]
    merge_xml = (
        f'<mergeCells count="{len(merges)}">'
        + "".join(f'<mergeCell ref="{m}"/>' for m in merges)
        + "</mergeCells>"
    )

    sheet1_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>"
        + "".join(rows_xml)
        + "</sheetData>"
        + merge_xml
        + "</worksheet>"
    )

    # Sheet 2: Staffing monthly rate breakdown matching the nested `<hp:tbl>` inside the `.hwpx` RFP
    sheet2_rows = [
        (
            '<row r="1">'
            + _s_cell("A1", "품목코드")
            + _s_cell("B1", "품목명")
            + _s_cell("C1", "투입인원")
            + _s_cell("D1", "공급가액")
            + _s_cell("E1", "근무형태")
            + "</row>"
        ),
        (
            '<row r="2">'
            + _s_cell("A2", "ROLE-PM-01")
            + _s_cell("B2", "특급 PM (5개월)")
            + _s_cell("C2", "1명")
            + _n_cell("D2", 11000000, style=1)
            + _s_cell("E2", "정규 상주")
            + "</row>"
        ),
        (
            '<row r="3">'
            + _s_cell("A3", "ROLE-DEV-02")
            + _s_cell("B3", "고급 개발 (5개월)")
            + _s_cell("C3", "2명")
            + _n_cell("D3", 9200000, style=1)
            + _s_cell("E3", "정규 상주")
            + "</row>"
        ),
        (
            '<row r="4">'
            + _s_cell("A4", "ROLE-FR-03")
            + _s_cell("B4", "중급 프리랜서 3.3% (5개월)")
            + _s_cell("C4", "3명")
            + _n_cell("D4", 6500000, style=1)
            + _s_cell("E4", "도급 산출물 단위 자율근무")
            + "</row>"
        ),
    ]
    sheet2_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        "<sheetData>"
        + "".join(sheet2_rows)
        + "</sheetData>"
        + "</worksheet>"
    )

    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(sst)}" uniqueCount="{len(sst)}">'
        + "".join(f"<si><t>{xml_escape(s)}</t></si>" for s in sst)
        + "</sst>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="2">'
        '<numFmt numFmtId="164" formatCode="#,##0"/>'
        '<numFmt numFmtId="165" formatCode="yyyy-mm-dd"/>'
        "</numFmts>"
        '<fonts count="1"><font><sz val="11"/><name val="Malgun Gothic"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="3">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="입찰원가산출_및_협상안" sheetId="1" r:id="rId1"/>'
        '<sheet name="투입인력_실원가표" sheetId="2" r:id="rId2"/>'
        "</sheets>"
        "</workbook>"
    )

    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
    return _canonicalize_zip_bytes(buf.getvalue())


def generate_case3_samples(out_dir: Path) -> Dict[str, object]:
    """Generates both Case 3 Public Procurement RFP (`.hwpx`) and Internal Cost (`.xlsx`) files."""
    out_dir.mkdir(parents=True, exist_ok=True)
    hwpx_path = out_dir / "01_공공AI플랫폼_제안요청서_RFP.hwpx"
    xlsx_path = out_dir / "02_내부_입찰원가산출서_v2.xlsx"

    hwpx_bytes = build_case3_rfp_hwpx_bytes()
    xlsx_bytes = build_case3_cost_xlsx_bytes()

    hwpx_path.write_bytes(hwpx_bytes)
    xlsx_path.write_bytes(xlsx_bytes)

    return {
        "status": "CASE3_SAMPLES_GENERATED",
        "output_dir": str(out_dir.resolve()),
        "files": [
            {
                "filename": hwpx_path.name,
                "path": str(hwpx_path.resolve()),
                "bytes": len(hwpx_bytes),
                "sha256": hashlib.sha256(hwpx_bytes).hexdigest(),
            },
            {
                "filename": xlsx_path.name,
                "path": str(xlsx_path.resolve()),
                "bytes": len(xlsx_bytes),
                "sha256": hashlib.sha256(xlsx_bytes).hexdigest(),
            },
        ],
    }


def generate_demo_samples(out_dir: Path) -> Dict[str, object]:
    """Generates both demo sample Office files cleanly into `out_dir`."""
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / "01_구버전_견적서_v1.xlsx"
    docx_path = out_dir / "02_수정합의_계약서_v2.docx"

    xlsx_bytes = build_demo_v1_xlsx_bytes()
    docx_bytes = build_demo_v2_docx_bytes()

    xlsx_path.write_bytes(xlsx_bytes)
    docx_path.write_bytes(docx_bytes)

    return {
        "status": "DEMO_SAMPLES_GENERATED",
        "output_dir": str(out_dir.resolve()),
        "files": [
            {
                "filename": xlsx_path.name,
                "path": str(xlsx_path.resolve()),
                "bytes": len(xlsx_bytes),
                "sha256": hashlib.sha256(xlsx_bytes).hexdigest(),
            },
            {
                "filename": docx_path.name,
                "path": str(docx_path.resolve()),
                "bytes": len(docx_bytes),
                "sha256": hashlib.sha256(docx_bytes).hexdigest(),
            },
        ],
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Generate pure-Python OOXML/HWPX demo samples for Case 1 (Subcontract), Case 2 (Defense/Mfg ECO), and Case 3 (Public RFP HWPX)."
    )
    parser.add_argument(
        "--case",
        choices=["1", "2", "3", "all"],
        default="1",
        help="Which case samples to generate (default: 1)",
    )
    parser.add_argument(
        "--out-dir",
        default="./demo_samples",
        help="Target directory for the generated Office files (default: ./demo_samples)",
    )
    args = parser.parse_args()
    out_path = Path(args.out_dir)
    if args.case == "1":
        report = generate_demo_samples(out_path)
    elif args.case == "2":
        report = generate_case2_samples(out_path)
    elif args.case == "3":
        report = generate_case3_samples(out_path)
    else:
        report = {
            "case1": generate_demo_samples(out_path),
            "case2": generate_case2_samples(out_path),
            "case3": generate_case3_samples(out_path),
        }
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
