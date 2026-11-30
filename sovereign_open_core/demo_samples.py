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
        description="Generate pure-Python OOXML demo samples for the 90s Airplane-Mode Live Demo."
    )
    parser.add_argument(
        "--out-dir",
        default="./demo_samples",
        help="Target directory for the 2 demo Office files (default: ./demo_samples)",
    )
    args = parser.parse_args()
    report = generate_demo_samples(Path(args.out_dir))
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
