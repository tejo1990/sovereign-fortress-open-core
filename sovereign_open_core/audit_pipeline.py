"""Deterministic Cross-Format 1:1 Delta Comparator, Statutory Risk Radar, Deadline/.ics & OOXML Exporters.

Extracted directly from Sovereign Offline AI Fortress v3.0 (Stages 17-22).
Uses ONLY Python 3.10+ standard library with deterministic ZIP timestamps for reproducible SHA-256 verification.
"""
from __future__ import annotations

import calendar
import datetime
import hashlib
import io
import json
import math
import re
import time
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple


def canonicalize_ooxml_zip_bytes(
    raw_zip_bytes: bytes,
    fixed_date_time: Tuple[int, int, int, int, int, int] = (2026, 11, 24, 0, 0, 0),
) -> bytes:
    """Re-pack OOXML ZIP entries in sorted order with fixed timestamps for deterministic SHA-256 hashes."""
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

def _canonicalize_table_attr_key(raw_key: str) -> str:
    """
    Maps heterogeneous Korean Office table column headers (e.g. `.xlsx` `공급가액`,
    `.docx` `확정공급단가`, `.hwpx` `납품단가`, `.pptx` `계약단가`) onto canonical attribute keys
    so cross-format 1:1 table comparisons align accurately.
    """
    k = re.sub(r"\s+", "", str(raw_key or "").strip())
    if not k:
        return "기타속성"
    kl = k.lower()
    if any(w in kl for w in ("품목코드", "모델코드", "자재코드", "설비코드", "코드")):
        return "__CODE__"
    if any(w in kl for w in ("품목명", "설비명", "모듈명", "장비명", "항목명", "구역명")) or kl in ("품목", "항목", "설비", "모듈"):
        return "__NAME__"
    if any(w in kl for w in ("설비분류", "설비구분", "설비군", "분류", "카테고리", "구분", "위반등급", "등급")):
        return "__CATEGORY__"
    if any(w in kl for w in ("제조원가", "매입원가", "원가")) and "율" not in kl:
        return "제조원가"
    if any(w in kl for w in ("단가", "공급가액", "합계금액", "계약금액", "총예산액", "예산액", "보증금", "청구액", "금액", "가격", "비용", "수수료")) and not any(
        r in kl for r in ("율", "비율", "%", "퍼센트")
    ):
        return "단가/금액"
    if any(w in kl for w in ("지연이자율", "이자율", "연체이율")):
        return "지연이자율"
    if any(w in kl for w in ("지체상금률", "지체상금", "위약벌", "위약금", "배상액", "할인율", "마진율", "원가율", "요율", "비율")):
        return "위약/비율"
    if any(w in kl for w in ("납품예정일", "납기일", "만료일", "계약일", "일자", "예정일", "납기", "기한", "기간", "응답시간")):
        return "기한/일정"
    if any(w in kl for w in ("수량", "대수", "인원", "식수")):
        return "수량"
    # Strip nested compound prefix like `품목식별(규격)` -> `규격`
    m_paren = re.match(r"^[^()]+\(([^()]+)\)$", k)
    if m_paren:
        inner = m_paren.group(1).strip()
        mapped_inner = _canonicalize_table_attr_key(inner)
        return mapped_inner if mapped_inner != "기타속성" else inner
    return k


def _parse_korean_metric_value(raw_val: str, canonical_attr: str = "") -> Optional[Tuple[float, str]]:
    """
    Normalizes Korean/English monetary (`1억 2,500만원`, `4,200만원`, `42000000`),
    percentage (`연 15.5%`, `일 0.15%`, `300%`), date (`2026년 11월 17일`, `2026-11-17`),
    duration (`10일`, `2시간`, `12개월`, `3년`), and quantity/spec strings into `(float_value, unit_family)`.
    """
    import datetime

    s = str(raw_val or "").strip()
    if not s:
        return None

    # 1. Calendar date (`2026년 11월 17일` or `2026-11-17` or `2026.11.17`)
    m_date = re.search(r"(20\d{2})\s*(?:년|[-./])\s*(\d{1,2})\s*(?:월|[-./])\s*(\d{1,2})\s*일?", s)
    if m_date:
        try:
            dt = datetime.date(int(m_date.group(1)), int(m_date.group(2)), int(m_date.group(3)))
            return (float(dt.toordinal()), "DATE_ORDINAL")
        except ValueError:
            pass

    # 2. Percentage (`%`, `%p`, `퍼센트`, `프로`)
    m_pct = re.search(r"([+-]?\d{1,3}(?:,\d{3})*(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)\s*(?:%p|%|퍼센트|프로)", s)
    if m_pct:
        num_p = float(m_pct.group(1).replace(",", ""))
        unit_p = "PCT_DAILY" if re.search(r"(?:일|매\s*1일|하루|일당)\s*[+-]?\d", s) else "PCT"
        return (num_p, unit_p)

    # 3. Compound or single Korean KRW currency (`1억 2,500만원`, `5,400만원`, `48,000,000원`)
    if re.search(r"(?:억|천만|백만|만\s*원|만원|천\s*원|원\b)", s) and not re.search(r"(?:개월|년|일|시간|명|대|개|식)", s):
        total_krw = 0.0
        matched_krw = False
        s_clean = s.replace(",", "")
        m_eok = re.search(r"(\d+(?:\.\d+)?)\s*억", s_clean)
        if m_eok:
            total_krw += float(m_eok.group(1)) * 100_000_000.0
            matched_krw = True
        s_rem = re.sub(r"\d+(?:\.\d+)?\s*억(?:\s*원)?", " ", s_clean)
        m_man = re.search(r"(\d+(?:\.\d+)?)\s*만", s_rem)
        if m_man:
            total_krw += float(m_man.group(1)) * 10_000.0
            matched_krw = True
            s_rem = re.sub(r"\d+(?:\.\d+)?\s*만(?:\s*원)?", " ", s_rem)
        m_cheon = re.search(r"(\d+(?:\.\d+)?)\s*천(?!\s*만)", s_rem)
        if m_cheon:
            total_krw += float(m_cheon.group(1)) * 1_000.0
            matched_krw = True
            s_rem = re.sub(r"\d+(?:\.\d+)?\s*천(?:\s*원)?", " ", s_rem)
        if not matched_krw:
            m_won = re.search(r"([+-]?\d+(?:\.\d+)?)\s*원", s_clean)
            if m_won:
                total_krw = float(m_won.group(1))
                matched_krw = True
        if matched_krw:
            return (total_krw, "KRW")

    # 4. Duration (`일`, `시간`, `개월`, `년`)
    m_dur = re.search(r"(\d+(?:,\d{3})*(?:\.\d+)?)\s*(개월|시간|년|일)\b", s)
    if m_dur:
        val_d = float(m_dur.group(1).replace(",", ""))
        u_map = {"일": "DAYS", "시간": "HOURS", "개월": "MONTHS", "년": "YEARS"}
        return (val_d, u_map[m_dur.group(2)])

    # 5. Bare numeric cell in money/cost/quantity columns (`42000000` in `.xlsx` `공급가액` or `2` in `수량`)
    s_num_only = s.replace(",", "").strip()
    if re.match(r"^[+-]?\d+(?:\.\d+)?$", s_num_only):
        val_n = float(s_num_only)
        if canonical_attr in ("단가/금액", "제조원가") or abs(val_n) >= 10_000:
            return (val_n, "KRW")
        if canonical_attr == "수량":
            return (val_n, "QTY")
        return (val_n, "NUMBER")

    # 6. Quantity / Engineering unit (`2대`, `3,300kVA`, `155도`)
    m_qty = re.search(r"(\d+(?:,\d{3})*(?:\.\d+)?)\s*(kVA|kW|MW|V|A|Hz|℃|도|대|개|식|명|회|건)", s, re.IGNORECASE)
    if m_qty:
        return (float(m_qty.group(1).replace(",", "")), f"UNIT_{m_qty.group(2).upper()}")

    return None


def _format_metric_delta_display(
    old_val: float,
    new_val: float,
    unit_family: str,
) -> Tuple[float, Optional[float], str]:
    diff = round(new_val - old_val, 6)
    pct_delta: Optional[float] = (
        round(((new_val - old_val) / abs(old_val)) * 100.0, 2) if abs(old_val) > 1e-9 else None
    )
    sign = "+" if diff > 0 else ""
    pct_suffix = f" ({'+' if (pct_delta or 0) > 0 else ''}{pct_delta}%)" if pct_delta is not None else ""

    if unit_family == "KRW":
        abs_d = abs(diff)
        neg = "-" if diff < 0 else ("+" if diff > 0 else "")
        if abs_d >= 100_000_000 and abs_d % 10_000 == 0:
            eok = int(abs_d // 100_000_000)
            rem_man = int((abs_d % 100_000_000) // 10_000)
            disp = f"{neg}{eok}억 {rem_man:,}만원" if rem_man else f"{neg}{eok}억원"
        elif abs_d >= 10_000 and abs_d % 10_000 == 0:
            disp = f"{neg}{int(abs_d // 10_000):,}만원"
        else:
            disp = f"{neg}{int(round(abs_d)):,}원"
        return diff, pct_delta, f"{disp}{pct_suffix}"

    if unit_family in ("PCT", "PCT_DAILY"):
        d_clean = int(diff) if diff == int(diff) else round(diff, 4)
        return diff, pct_delta, f"{sign}{d_clean}%p{pct_suffix}"

    if unit_family == "DATE_ORDINAL":
        day_shift = int(round(diff))
        label = f"+{day_shift}일 연기" if day_shift > 0 else (f"{day_shift}일 단축" if day_shift < 0 else "변동 없음")
        return float(day_shift), None, label

    unit_ko = {"DAYS": "일", "HOURS": "시간", "MONTHS": "개월", "YEARS": "년", "QTY": ""}.get(unit_family, "")
    d_num = int(diff) if diff == int(diff) else round(diff, 4)
    return diff, pct_delta, f"{sign}{d_num}{unit_ko}{pct_suffix}"


def _extract_structured_rows_and_clauses(doc_text: str) -> Tuple[List[Dict[str, object]], List[Dict[str, str]]]:
    """
    Splits a parsed custom/vault document into:
      1) `table_rows`: structured row dicts (`code_id`, `item_name`, `category`, `attrs`, `raw_line`)
      2) `clauses`: keyed clause/footnote/note dicts (`clause_key`, `clause_label`, `body`)
    """
    table_rows: List[Dict[str, object]] = []
    clauses: List[Dict[str, str]] = []
    code_pat = re.compile(r"(?<![A-Za-z0-9])[A-Za-z]{2,}[-_][A-Za-z0-9_-]*\d+[A-Za-z0-9_-]*(?![A-Za-z0-9])")

    for raw_ln in str(doc_text or "").splitlines():
        ln = raw_ln.strip()
        if not ln or ln.startswith("# ") or ln.startswith("[컬럼 목록:"):
            continue

        # 1. Detect structured table row card: `- [... 행 #N] K1: V1 | K2: V2 | ...`
        m_row = re.match(r"^-\s*\[([^\]]*행\s*#\d+[^\]]*)\]\s*(.+)$", ln)
        if m_row and "|" in m_row.group(2):
            row_ctx = m_row.group(1).strip()
            cells_part = m_row.group(2).strip()
            code_id = ""
            item_name = ""
            cat_val = ""
            attrs: Dict[str, Tuple[str, str]] = {}
            first_non_cat_val = ""

            for seg in cells_part.split("|"):
                seg_s = seg.strip()
                if ":" not in seg_s:
                    continue
                rk, rv = seg_s.split(":", 1)
                rk_s, rv_s = rk.strip(), rv.strip()
                if not rv_s:
                    continue
                ck = _canonicalize_table_attr_key(rk_s)
                if ck == "__CODE__":
                    code_id = rv_s.upper()
                elif ck == "__NAME__":
                    item_name = rv_s
                elif ck == "__CATEGORY__":
                    cat_val = rv_s
                else:
                    if not first_non_cat_val and _parse_korean_metric_value(rv_s, ck) is None:
                        first_non_cat_val = rv_s
                    attrs[ck] = (rk_s, rv_s)
                if not code_id:
                    mc = code_pat.search(rv_s)
                    if mc:
                        code_id = mc.group(0).upper()

            if not item_name and first_non_cat_val:
                item_name = first_non_cat_val
            # Skip pure summary rows (`합계`/`총계`) if they have neither item_name nor code_id, or label them `합계`
            if not item_name and cat_val in ("합계", "총계", "소계"):
                item_name = cat_val
            if (code_id or item_name) and attrs:
                table_rows.append(
                    {
                        "row_ctx": row_ctx,
                        "code_id": code_id,
                        "item_name": item_name,
                        "category": cat_val,
                        "attrs": attrs,
                        "raw_line": ln,
                    }
                )
            continue

        # 2. Detect clause / article / footnote / slide note / banner
        clean_ln = re.sub(r"^(?:[-*•]+|#{2,})\s*", "", ln).strip()
        if len(clean_ln) < 4:
            continue
        if clean_ln.startswith(
            (
                "[시트:",
                "[슬라이드 #",
                "[워드 각주(",
                "[워드 미주(",
                "[워드 내장 표",
                "[한글 내장 표",
                "[HWP 내장 표",
                "[슬라이드 표",
                "[내장 표",
            )
        ):
            continue
        # Unwrap `[시트개요]` / `[시트주석]` / `[표개요]` prefix if an explicit `제N조` article follows inside
        unwrapped_ln = re.sub(r"^\[(?:시트개요|시트주석|표개요)\]\s*", "", clean_ln).strip()
        m_art = re.match(r"^(제\s*\d+\s*조(?:\s*의\s*\d+)?)\s*(?:\(([^)]+)\))?\s*(.*)$", unwrapped_ln)
        m_note = re.match(r"^\[(각주\s*#\d+|미주\s*#\d+|발표자\s*노트|시트개요|시트주석|표개요)\]\s*(.*)$", clean_ln)
        if m_art:
            art_no = re.sub(r"\s+", "", m_art.group(1))
            art_title = (m_art.group(2) or "").strip()
            label = f"{art_no} ({art_title})" if art_title else art_no
            clauses.append({"clause_key": art_no, "clause_label": label, "body": unwrapped_ln})
        elif m_note:
            nk = re.sub(r"\s+", "", m_note.group(1))
            clauses.append({"clause_key": nk, "clause_label": f"[{m_note.group(1).strip()}]", "body": clean_ln})
        else:
            head_toks = re.findall(r"[가-힣A-Za-z0-9]{2,}", clean_ln)[:4]
            ckey = "CLAUSE:" + "_".join(head_toks) if head_toks else f"LINE:{len(clauses)+1}"
            clauses.append({"clause_key": ckey, "clause_label": " ".join(head_toks[:3]) or "일반조항", "body": clean_ln})

    return table_rows, clauses


def compare_two_documents_deterministic(
    doc_a_id: str,
    doc_a_title: str,
    doc_a_text: str,
    doc_b_id: str,
    doc_b_title: str,
    doc_b_text: str,
) -> Dict[str, object]:
    """
    Stage 17 Pure-Python Deterministic Multi-Document Cross-Comparator:
      1) 1:1 aligns table items across heterogeneous Office formats (`.hwpx`/`.hwp`/`.pptx`/`.xlsx`/`.docx`)
         by item code (`code_id`) or normalized item name (`item_name`), computing exact KRW/percentage/date/duration
         deltas (`abs_delta`, `pct_delta`, `delta_display`) and risk flags (`PRICE_INCREASE`, `RATE_TOXIC_INCREASE`, etc.).
      2) 1:1 aligns contract articles (`제N조`), footnotes (`[각주 #N]`), and slide notes (`[발표자 노트]`),
         surfacing modified/added/removed clauses and inline numeric shifts.
    """
    t0 = time.perf_counter()
    rows_a, clauses_a = _extract_structured_rows_and_clauses(doc_a_text)
    rows_b, clauses_b = _extract_structured_rows_and_clauses(doc_b_text)

    def _norm_name(nm: str) -> str:
        return re.sub(r"[^0-9a-z가-힣]", "", str(nm or "").lower())

    used_b_indices: set = set()
    matched_pairs: List[Tuple[Optional[Dict[str, object]], Optional[Dict[str, object]]]] = []

    for ra in rows_a:
        ca = str(ra.get("code_id") or "")
        na = _norm_name(str(ra.get("item_name") or ""))
        match_idx = None
        # Pass 1: exact item code match
        if ca:
            for idx_b, rb in enumerate(rows_b):
                if idx_b in used_b_indices:
                    continue
                if str(rb.get("code_id") or "") == ca:
                    match_idx = idx_b
                    break
        # Pass 2: normalized item name match
        if match_idx is None and na:
            for idx_b, rb in enumerate(rows_b):
                if idx_b in used_b_indices:
                    continue
                nb = _norm_name(str(rb.get("item_name") or ""))
                if nb and (na == nb or (len(na) >= 4 and len(nb) >= 4 and (na in nb or nb in na))):
                    match_idx = idx_b
                    break
        if match_idx is not None:
            used_b_indices.add(match_idx)
            matched_pairs.append((ra, rows_b[match_idx]))
        else:
            matched_pairs.append((ra, None))

    for idx_b, rb in enumerate(rows_b):
        if idx_b not in used_b_indices:
            matched_pairs.append((None, rb))

    table_deltas: List[Dict[str, object]] = []
    risk_alerts: List[str] = []
    changed_attr_count = 0
    added_item_count = 0
    removed_item_count = 0
    unchanged_item_count = 0

    for ra, rb in matched_pairs:
        if ra is not None and rb is None:
            removed_item_count += 1
            disp_entity = (
                f"{ra['code_id']} ({ra['item_name']})"
                if ra["code_id"] and ra["item_name"]
                else (str(ra["code_id"]) or str(ra["item_name"]))
            )
            attrs_a: Dict[str, Tuple[str, str]] = ra["attrs"]  # type: ignore[assignment]
            summary_a = ", ".join(f"{orig_k}: {v}" for orig_k, v in attrs_a.values())
            table_deltas.append(
                {
                    "change_type": "REMOVED_ITEM",
                    "entity_key": str(ra["code_id"] or ra["item_name"]),
                    "entity_display": disp_entity,
                    "attribute": "전체 행 삭제",
                    "doc_a_value": summary_a,
                    "doc_b_value": "— (삭제됨)",
                    "delta_display": "🗑️ 수정본에서 제외",
                    "abs_delta": None,
                    "pct_delta": None,
                    "risk_flag": "ITEM_REMOVED",
                }
            )
            continue

        if ra is None and rb is not None:
            added_item_count += 1
            disp_entity = (
                f"{rb['code_id']} ({rb['item_name']})"
                if rb["code_id"] and rb["item_name"]
                else (str(rb["code_id"]) or str(rb["item_name"]))
            )
            attrs_b: Dict[str, Tuple[str, str]] = rb["attrs"]  # type: ignore[assignment]
            summary_b = ", ".join(f"{orig_k}: {v}" for orig_k, v in attrs_b.values())
            table_deltas.append(
                {
                    "change_type": "ADDED_ITEM",
                    "entity_key": str(rb["code_id"] or rb["item_name"]),
                    "entity_display": disp_entity,
                    "attribute": "신규 행 추가",
                    "doc_a_value": "— (없음)",
                    "doc_b_value": summary_b,
                    "delta_display": "🆕 수정본에 신설",
                    "abs_delta": None,
                    "pct_delta": None,
                    "risk_flag": "ITEM_ADDED",
                }
            )
            continue

        assert ra is not None and rb is not None
        code_disp = str(rb.get("code_id") or ra.get("code_id") or "")
        name_disp = str(rb.get("item_name") or ra.get("item_name") or "")
        disp_entity = f"{code_disp} ({name_disp})" if (code_disp and name_disp and code_disp.lower() != name_disp.lower()) else (code_disp or name_disp)
        attrs_a_map: Dict[str, Tuple[str, str]] = ra["attrs"]  # type: ignore[assignment]
        attrs_b_map: Dict[str, Tuple[str, str]] = rb["attrs"]  # type: ignore[assignment]
        all_ckeys = list(dict.fromkeys(list(attrs_a_map.keys()) + list(attrs_b_map.keys())))
        row_had_change = False

        for ck in all_ckeys:
            if ck in attrs_a_map and ck in attrs_b_map:
                orig_ka, va = attrs_a_map[ck]
                orig_kb, vb = attrs_b_map[ck]
                attr_label = orig_kb if orig_ka == orig_kb else f"{ck} ({orig_ka}→{orig_kb})"
                ma = _parse_korean_metric_value(va, ck)
                mb = _parse_korean_metric_value(vb, ck)
                if ma is not None and mb is not None and ma[1] == mb[1]:
                    if abs(mb[0] - ma[0]) <= 1e-6:
                        continue
                    row_had_change = True
                    changed_attr_count += 1
                    abs_d, pct_d, d_disp = _format_metric_delta_display(ma[0], mb[0], ma[1])
                    r_flag = "MODIFIED"
                    if ck in ("단가/금액", "제조원가"):
                        r_flag = "PRICE_INCREASE" if abs_d > 0 else "PRICE_DECREASE"
                        if abs_d > 0 and (pct_d is None or pct_d >= 5.0):
                            risk_alerts.append(f"[단가 인상] {disp_entity} {ck}: {va} → {vb} ({d_disp})")
                    elif ck in ("지연이자율", "위약/비율"):
                        if abs_d > 0:
                            r_flag = "RATE_TOXIC_INCREASE"
                            risk_alerts.append(f"[이율/위약 상향 주의] {disp_entity} {attr_label}: {va} → {vb} ({d_disp})")
                        else:
                            r_flag = "RATE_DECREASE"
                    elif ck == "기한/일정":
                        r_flag = "DEADLINE_CHANGED"
                        if abs_d > 0:
                            risk_alerts.append(f"[일정/기한 연장] {disp_entity} {attr_label}: {va} → {vb} ({d_disp})")
                    table_deltas.append(
                        {
                            "change_type": "MODIFIED_METRIC",
                            "entity_key": code_disp or name_disp,
                            "entity_display": disp_entity,
                            "attribute": attr_label,
                            "doc_a_value": va,
                            "doc_b_value": vb,
                            "delta_display": d_disp,
                            "abs_delta": abs_d,
                            "pct_delta": pct_d,
                            "risk_flag": r_flag,
                        }
                    )
                elif va.strip() != vb.strip():
                    row_had_change = True
                    changed_attr_count += 1
                    table_deltas.append(
                        {
                            "change_type": "MODIFIED_TEXT",
                            "entity_key": code_disp or name_disp,
                            "entity_display": disp_entity,
                            "attribute": attr_label,
                            "doc_a_value": va,
                            "doc_b_value": vb,
                            "delta_display": "문구 변경",
                            "abs_delta": None,
                            "pct_delta": None,
                            "risk_flag": "TEXT_CHANGED",
                        }
                    )

        if not row_had_change:
            unchanged_item_count += 1

    # Align prose clauses / articles / footnotes
    used_cb: set = set()
    clause_deltas: List[Dict[str, object]] = []
    modified_clauses_count = 0
    added_clauses_count = 0
    removed_clauses_count = 0

    def _clause_tokens(txt: str) -> set:
        return {t.lower() for t in re.findall(r"[가-힣A-Za-z]{2,}", txt)}

    def _extract_inline_metrics(txt: str) -> List[Tuple[str, float, str]]:
        out_m: List[Tuple[str, float, str]] = []
        for m in re.finditer(
            r"((?:일|연)?\s*\d+(?:,\d{3})*(?:\.\d+)?\s*(?:%p|%|억\s*\d[\d,]*만\s*원|억\s*원|만\s*원|원|개월|시간|일|년))",
            txt,
        ):
            raw_m = m.group(1).strip()
            pm = _parse_korean_metric_value(raw_m)
            if pm is not None:
                out_m.append((raw_m, pm[0], pm[1]))
        return out_m

    for ca_item in clauses_a:
        ck_a = ca_item["clause_key"]
        body_a = ca_item["body"]
        matched_cb_idx = None
        if not ck_a.startswith(("CLAUSE:", "LINE:")):
            for idx_cb, cb_item in enumerate(clauses_b):
                if idx_cb not in used_cb and cb_item["clause_key"] == ck_a:
                    matched_cb_idx = idx_cb
                    break
        if matched_cb_idx is None:
            toks_a = _clause_tokens(body_a)
            best_j = 0.0
            for idx_cb, cb_item in enumerate(clauses_b):
                if idx_cb in used_cb:
                    continue
                toks_b = _clause_tokens(cb_item["body"])
                if toks_a and toks_b:
                    jac = len(toks_a & toks_b) / max(1, len(toks_a | toks_b))
                    if jac >= 0.42 and jac > best_j:
                        best_j = jac
                        matched_cb_idx = idx_cb
        if matched_cb_idx is None:
            removed_clauses_count += 1
            clause_deltas.append(
                {
                    "change_type": "REMOVED_CLAUSE",
                    "clause_label": ca_item["clause_label"],
                    "doc_a_clause": body_a,
                    "doc_b_clause": "— (삭제됨)",
                    "metric_shifts": [],
                }
            )
        else:
            used_cb.add(matched_cb_idx)
            cb_item = clauses_b[matched_cb_idx]
            body_b = cb_item["body"]
            if re.sub(r"\s+", " ", body_a) == re.sub(r"\s+", " ", body_b):
                continue
            modified_clauses_count += 1
            ma_list = _extract_inline_metrics(body_a)
            mb_list = _extract_inline_metrics(body_b)
            shifts: List[str] = []
            used_mb_m: set = set()
            for raw_ma, val_a, fam_a in ma_list:
                for j_m, (raw_mb, val_b, fam_b) in enumerate(mb_list):
                    if j_m not in used_mb_m and fam_a == fam_b:
                        used_mb_m.add(j_m)
                        if abs(val_b - val_a) > 1e-6:
                            _, _, s_disp = _format_metric_delta_display(val_a, val_b, fam_a)
                            shifts.append(f"{raw_ma} → {raw_mb} ({s_disp})")
                            if any(w in body_b for w in ("지체상금", "위약", "손해배상", "검수", "지연이자")) and val_b > val_a:
                                risk_alerts.append(
                                    f"[조항 수치 상향 주의] {cb_item['clause_label']}: {raw_ma} → {raw_mb} ({s_disp})"
                                )
                        break
            clause_deltas.append(
                {
                    "change_type": "MODIFIED_CLAUSE",
                    "clause_label": cb_item["clause_label"] or ca_item["clause_label"],
                    "doc_a_clause": body_a,
                    "doc_b_clause": body_b,
                    "metric_shifts": shifts,
                }
            )

    for idx_cb, cb_item in enumerate(clauses_b):
        if idx_cb not in used_cb:
            added_clauses_count += 1
            clause_deltas.append(
                {
                    "change_type": "ADDED_CLAUSE",
                    "clause_label": cb_item["clause_label"],
                    "doc_a_clause": "— (신설 조항)",
                    "doc_b_clause": cb_item["body"],
                    "metric_shifts": [],
                }
            )

    md_lines = [
        f"### ⚖️ [결정론적 다중 문서 1:1 대조 리포트] `{doc_a_id}` vs `{doc_b_id}`",
        f"- **기준 문서 (A)**: {doc_a_title} (`{doc_a_id}`)",
        f"- **비교 문서 (B)**: {doc_b_title} (`{doc_b_id}`)",
        f"- **요약**: 표 수치·문구 변경 **{changed_attr_count}건** | 신규 품목 **{added_item_count}건** | 제외 품목 **{removed_item_count}건** | 변경 조항 **{modified_clauses_count}건** | 신설/삭제 조항 **{added_clauses_count + removed_clauses_count}건**",
    ]
    for td in table_deltas[:15]:
        md_lines.append(
            f"  - [{td['entity_display']} · {td['attribute']}] `{td['doc_a_value']}` → `{td['doc_b_value']}` (**{td['delta_display']}**)"
        )
    for cd in clause_deltas[:10]:
        shift_s = f" ({', '.join(cd['metric_shifts'])})" if cd["metric_shifts"] else ""
        md_lines.append(f"  - [{cd['clause_label']} · {cd['change_type']}]{shift_s}: {str(cd['doc_b_clause'])[:140]}")

    return {
        "status": "DOCUMENTS_COMPARED",
        "doc_a": {"doc_id": doc_a_id, "title": doc_a_title, "char_len": len(doc_a_text)},
        "doc_b": {"doc_id": doc_b_id, "title": doc_b_title, "char_len": len(doc_b_text)},
        "summary": {
            "changed_table_attributes_count": changed_attr_count,
            "added_table_items_count": added_item_count,
            "removed_table_items_count": removed_item_count,
            "unchanged_table_items_count": unchanged_item_count,
            "modified_clauses_count": modified_clauses_count,
            "added_clauses_count": added_clauses_count,
            "removed_clauses_count": removed_clauses_count,
            "risk_alerts_count": len(risk_alerts),
        },
        "table_deltas": table_deltas,
        "clause_deltas": clause_deltas,
        "risk_alerts": risk_alerts,
        "markdown_summary": "\n".join(md_lines),
        "elapsed_ms": round((time.perf_counter() - t0) * 1000.0, 2),
    }

def _xml_safe_text(val: object) -> str:
    """
    Strips illegal XML 1.0 control characters (0x00-0x08, 0x0B-0x0C, 0x0E-0x1F)
    and escapes XML special entities (`&`, `<`, `>`, `"`, `'`).
    """
    import html

    raw = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(val if val is not None else ""))
    return html.escape(raw, quote=True)


def _excel_col_letters(col_1based: int) -> str:
    """Converts 1-based column index (`1 -> A`, `27 -> AA`) into SpreadsheetML column letters."""
    idx = max(1, int(col_1based))
    chars: List[str] = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(65 + rem))
    return "".join(reversed(chars))


def _normalize_audit_export_payload(
    req_payload: Dict[str, object],
    target_install_dir: Optional[Path] = None,
    cartridge_path: Optional[Path] = None,
    master_secret: str = "",
    current_machine_hwid: str = "",
    fts_engine: Optional["SovereignSQLiteFTS5Engine"] = None,
    edition: str = "my_own",
) -> Dict[str, object]:
    """
    Normalizes and enriches Stage 18 audit report payload:
    1) Resolves `comparison` from `doc_a_id` & `doc_b_id` if not already supplied,
    2) Resolves `contradiction_guard` and `grounded_sources` via `fts_engine` if `query_text` is provided,
    3) Merges compared `doc_a`/`doc_b` and contradiction ground-truth `DocID`s into canonical `grounded_sources`,
    4) Computes deterministic `net_price_delta_krw` and `payload_sha256`.
    """
    import datetime

    report_title = str(
        req_payload.get("report_title")
        or "Sovereign Fortress v3.0 결정론적 오프라인 계약·견적 감사 보고서"
    ).strip()
    query_text = str(req_payload.get("query_text") or "").strip()
    ai_commentary = str(req_payload.get("ai_audit_commentary") or "").strip()

    comparison = req_payload.get("comparison")
    if not isinstance(comparison, dict) or not comparison:
        doc_a_id = str(req_payload.get("doc_a_id") or "").strip()
        doc_b_id = str(req_payload.get("doc_b_id") or "").strip()
        if doc_a_id and doc_b_id and target_install_dir is not None and cartridge_path is not None:
            comparison = compare_ingested_documents_in_cartridge(
                doc_a_id=doc_a_id,
                doc_b_id=doc_b_id,
                target_install_dir=target_install_dir,
                cartridge_path=cartridge_path,
                master_secret=master_secret,
                current_machine_hwid=current_machine_hwid,
                edition=edition,
            )
        elif req_payload.get("doc_a_text") and req_payload.get("doc_b_text"):
            comparison = compare_two_documents_deterministic(
                doc_a_id=str(req_payload.get("doc_a_id") or "DOC-A"),
                doc_a_title=str(req_payload.get("doc_a_title") or "기준 문서 (A)"),
                doc_a_text=str(req_payload.get("doc_a_text") or ""),
                doc_b_id=str(req_payload.get("doc_b_id") or "DOC-B"),
                doc_b_title=str(req_payload.get("doc_b_title") or "비교 문서 (B)"),
                doc_b_text=str(req_payload.get("doc_b_text") or ""),
            )
        else:
            comparison = {}

    contradiction_guard = (
        req_payload.get("contradiction_guard")
        or req_payload.get("numeric_premise_guard")
    )
    if not isinstance(contradiction_guard, dict):
        contradiction_guard = {}

    raw_sources = (
        req_payload.get("grounded_sources")
        or req_payload.get("top_hits")
        or req_payload.get("citations")
        or []
    )
    if not isinstance(raw_sources, list):
        raw_sources = []

    # Auto-enrich from FTS5 engine if query_text is provided and sources/guard were omitted
    if query_text and fts_engine is not None and cartridge_path is not None and cartridge_path.exists():
        need_search = (not raw_sources) or (not contradiction_guard)
        if need_search:
            hdr_sidecar = Path(f"{cartridge_path}.hdrlock")

            def _run_enrich() -> Tuple[List[Dict[str, object]], Dict[str, object]]:
                sr = fts_engine.search_hybrid(  # type: ignore[union-attr]
                    query_text=query_text,
                    top_k=3,
                    include_rag_digest=True,
                    tier_filter="ALL",
                    enable_neural_query_rewrite=False,
                    enable_semantic_rerank=False,
                )
                hits = list(sr.get("results", []))  # type: ignore[arg-type]
                ng = fts_engine.inspect_numeric_premise_contradictions(query_text, hits)  # type: ignore[union-attr]
                return hits, ng

            if hdr_sidecar.exists() and master_secret and current_machine_hwid:
                with EphemeralHeaderUnlockGuard(cartridge_path, master_secret, current_machine_hwid):
                    fetched_hits, fetched_ng = _run_enrich()
            else:
                fetched_hits, fetched_ng = _run_enrich()
            if not raw_sources:
                raw_sources = fetched_hits
            if not contradiction_guard:
                contradiction_guard = fetched_ng

    doc_a_meta = comparison.get("doc_a") if isinstance(comparison.get("doc_a"), dict) else {}
    doc_b_meta = comparison.get("doc_b") if isinstance(comparison.get("doc_b"), dict) else {}
    table_deltas = list(comparison.get("table_deltas", [])) if isinstance(comparison.get("table_deltas"), list) else []
    clause_deltas = list(comparison.get("clause_deltas", [])) if isinstance(comparison.get("clause_deltas"), list) else []
    risk_alerts = [str(a) for a in comparison.get("risk_alerts", [])] if isinstance(comparison.get("risk_alerts"), list) else []

    mismatches = (
        list(contradiction_guard.get("mismatches", []))
        if isinstance(contradiction_guard.get("mismatches"), list)
        else []
    )

    # Deduplicate grounded sources while guaranteeing compared Doc A / Doc B and mismatch DocIDs appear
    grounded_map: Dict[str, Dict[str, str]] = {}
    for da_obj, role_tag in ((doc_a_meta, "비교 기준문서(A)"), (doc_b_meta, "비교 대상문서(B)")):
        did = str(da_obj.get("doc_id") or "").strip()
        if did and did not in grounded_map:
            grounded_map[did] = {
                "doc_id": did,
                "title": str(da_obj.get("title") or did),
                "domain": f"Stage 17 {role_tag}",
                "excerpt": f"{role_tag} 원본 구조화 레코드 ({da_obj.get('table_rows_count', '-')}행 · {da_obj.get('clauses_count', '-')}조항)",
            }

    for src in raw_sources:
        if not isinstance(src, dict):
            continue
        did = str(src.get("doc_id") or "").strip()
        if not did:
            continue
        excerpt_raw = str(src.get("snippet") or src.get("excerpt") or src.get("digest") or "").strip()
        excerpt_clean = re.sub(r"\s+", " ", excerpt_raw)[:240]
        domain_label = str(src.get("domain") or src.get("tier") or src.get("category") or "내장 지식 금고").strip()
        if did not in grounded_map:
            grounded_map[did] = {
                "doc_id": did,
                "title": str(src.get("title") or did),
                "domain": domain_label,
                "excerpt": excerpt_clean or "결정론적 검색 적중 근거 자산",
            }
        elif excerpt_clean and "원본 구조화 레코드" in grounded_map[did]["excerpt"]:
            grounded_map[did]["excerpt"] = excerpt_clean

    for mm in mismatches:
        if not isinstance(mm, dict):
            continue
        gt_did = str(mm.get("ground_truth_doc_id") or "").strip()
        if gt_did and gt_did not in grounded_map:
            grounded_map[gt_did] = {
                "doc_id": gt_did,
                "title": str(mm.get("ground_truth_title") or gt_did),
                "domain": "모순 감지기 대조 원문",
                "excerpt": str(mm.get("evidence_sentence") or "")[:240],
            }

    # Stage 20: Integrate Stage 19 Multi-Document Statutory & Toxic-Clause Risk Radar
    include_risk_radar = bool(req_payload.get("include_risk_radar", True))
    raw_radar = req_payload.get("risk_radar")
    if (not isinstance(raw_radar, dict) or not isinstance(raw_radar.get("ranked_documents"), list)) and include_risk_radar:
        if isinstance(req_payload.get("documents"), list) or (target_install_dir is not None and cartridge_path is not None):
            radar_filter_ids = req_payload.get("risk_radar_doc_ids")
            raw_radar = scan_custom_documents_risk_radar(
                req_payload={
                    "documents": req_payload.get("documents"),
                    "doc_ids": radar_filter_ids if isinstance(radar_filter_ids, list) else [],
                    "include_system_guides": bool(req_payload.get("include_system_guides", False)),
                },
                target_install_dir=target_install_dir,
                cartridge_path=cartridge_path,
                master_secret=master_secret,
                current_machine_hwid=current_machine_hwid,
                edition=edition,
            )

    risk_radar_documents: List[Dict[str, object]] = []
    risk_radar_findings_flat: List[Dict[str, object]] = []
    if isinstance(raw_radar, dict) and isinstance(raw_radar.get("ranked_documents"), list):
        for idx_rd, rd_item in enumerate(raw_radar.get("ranked_documents", []), start=1):  # type: ignore[arg-type]
            if not isinstance(rd_item, dict):
                continue
            r_did = str(rd_item.get("doc_id") or f"DOC-{idx_rd:02d}").strip()
            r_title = str(rd_item.get("title") or r_did).strip()
            r_grade = str(rd_item.get("risk_grade") or "SAFE").strip().upper()
            try:
                r_score = int(rd_item.get("risk_score") or 0)
            except (TypeError, ValueError):
                r_score = 0
            r_rank = int(rd_item.get("rank") or idx_rd)
            raw_flist = rd_item.get("findings")
            norm_flist: List[Dict[str, object]] = []
            if isinstance(raw_flist, list):
                for f_obj in raw_flist:
                    if not isinstance(f_obj, dict):
                        continue
                    try:
                        f_pts = int(f_obj.get("points") or 0)
                    except (TypeError, ValueError):
                        f_pts = 0
                    f_rec = {
                        "rule_id": str(f_obj.get("rule_id") or "STATUTORY_RULE"),
                        "severity": str(f_obj.get("severity") or r_grade),
                        "points": f_pts,
                        "statute_ref": str(f_obj.get("statute_ref") or "-"),
                        "summary": str(f_obj.get("summary") or "-"),
                        "evidence_excerpt": str(f_obj.get("evidence_excerpt") or "-"),
                    }
                    norm_flist.append(f_rec)
                    risk_radar_findings_flat.append(
                        {
                            "rank": r_rank,
                            "doc_id": r_did,
                            "title": r_title,
                            "risk_grade": r_grade,
                            "doc_risk_score": r_score,
                            **f_rec,
                        }
                    )
            cites = [
                str(c)
                for c in (rd_item.get("top_statutory_citations") or [f["statute_ref"] for f in norm_flist])  # type: ignore[union-attr]
                if str(c).strip()
            ]
            risk_radar_documents.append(
                {
                    "rank": r_rank,
                    "doc_id": r_did,
                    "title": r_title,
                    "risk_grade": r_grade,
                    "risk_score": r_score,
                    "findings_count": len(norm_flist),
                    "top_statutory_citations": cites[:4],
                    "findings": norm_flist,
                }
            )
            if r_score > 0 and r_did and r_did not in grounded_map:
                lead_summary = str(norm_flist[0]["summary"]) if norm_flist else "법령 위반·독소조항 감지"
                grounded_map[r_did] = {
                    "doc_id": r_did,
                    "title": r_title,
                    "domain": "Stage 19·20 법령·독소조항 레이더",
                    "excerpt": f"[{r_grade} {r_score}점] {lead_summary}"[:240],
                }

    risk_radar_summary: Dict[str, int] = {
        "scanned_documents_count": len(risk_radar_documents),
        "flagged_documents_count": sum(1 for r in risk_radar_documents if int(r.get("risk_score") or 0) > 0),  # type: ignore[arg-type]
        "critical_count": sum(1 for r in risk_radar_documents if r.get("risk_grade") == "CRITICAL"),
        "high_count": sum(1 for r in risk_radar_documents if r.get("risk_grade") == "HIGH"),
        "caution_count": sum(1 for r in risk_radar_documents if r.get("risk_grade") == "CAUTION"),
        "safe_count": sum(1 for r in risk_radar_documents if r.get("risk_grade") == "SAFE"),
        "total_findings_count": len(risk_radar_findings_flat),
    }

    # Stage 22: Integrate Stage 21 Multi-Document Contract & Statutory Deadline D-Day Radar
    include_deadline_radar = bool(req_payload.get("include_deadline_radar", True))
    raw_deadlines = req_payload.get("deadline_radar")
    ref_date_arg = str(req_payload.get("reference_date") or "").strip()
    if (
        not isinstance(raw_deadlines, dict)
        or not isinstance(raw_deadlines.get("timeline_events"), list)
    ) and include_deadline_radar:
        if isinstance(req_payload.get("documents"), list) or (target_install_dir is not None and cartridge_path is not None):
            dl_filter_ids = req_payload.get("deadline_radar_doc_ids")
            raw_deadlines = scan_custom_documents_contract_deadlines(
                req_payload={
                    "documents": req_payload.get("documents"),
                    "doc_ids": dl_filter_ids if isinstance(dl_filter_ids, list) else [],
                    "reference_date": ref_date_arg,
                    "include_system_guides": bool(req_payload.get("include_system_guides", False)),
                    "include_ics": False,
                },
                target_install_dir=target_install_dir,
                cartridge_path=cartridge_path,
                master_secret=master_secret,
                current_machine_hwid=current_machine_hwid,
                edition=edition,
            )

    deadline_timeline_events: List[Dict[str, object]] = []
    if isinstance(raw_deadlines, dict) and isinstance(raw_deadlines.get("timeline_events"), list):
        for idx_dl, ev_item in enumerate(raw_deadlines.get("timeline_events", []), start=1):  # type: ignore[arg-type]
            if not isinstance(ev_item, dict):
                continue
            d_did = str(ev_item.get("doc_id") or f"DOC-{idx_dl:02d}").strip()
            d_title = str(ev_item.get("doc_title") or ev_item.get("title") or d_did).strip()
            d_date = str(ev_item.get("deadline_date") or "").strip()
            try:
                d_day_int = int(ev_item.get("d_day") or 0)
            except (TypeError, ValueError):
                d_day_int = 0
            d_lbl = str(
                ev_item.get("d_day_label")
                or (f"D+{abs(d_day_int)}" if d_day_int < 0 else ("D-Day" if d_day_int == 0 else f"D-{d_day_int}"))
            ).strip()
            d_urg = str(ev_item.get("urgency_grade") or "SCHEDULED").strip().upper()
            d_viol = bool(ev_item.get("is_statutory_violation_alert", False))
            d_sum_txt = str(ev_item.get("summary") or "-").strip()
            d_ev_rec: Dict[str, object] = {
                "timeline_rank": int(ev_item.get("timeline_rank") or idx_dl),
                "doc_id": d_did,
                "doc_title": d_title,
                "event_type": str(ev_item.get("event_type") or "CONTRACT_DEADLINE").strip(),
                "event_type_label": str(ev_item.get("event_type_label") or "계약·법정 기한").strip(),
                "deadline_date": d_date,
                "d_day": d_day_int,
                "d_day_label": d_lbl,
                "urgency_grade": d_urg,
                "statute_ref": str(ev_item.get("statute_ref") or "-").strip(),
                "is_statutory_violation_alert": d_viol,
                "window_start_date": str(ev_item.get("window_start_date") or "").strip(),
                "summary": d_sum_txt,
                "evidence": str(ev_item.get("evidence") or "").strip(),
            }
            deadline_timeline_events.append(d_ev_rec)
            if (d_urg in ("OVERDUE", "IMMINENT_7D") or d_viol) and d_did and d_did not in grounded_map:
                grounded_map[d_did] = {
                    "doc_id": d_did,
                    "title": d_title,
                    "domain": "Stage 21·22 계약·법정 기한 레이더",
                    "excerpt": f"[{d_lbl} / {d_date}] {d_sum_txt}"[:240],
                }

    resolved_ref_date = (
        str(raw_deadlines.get("reference_date") or "").strip()
        if isinstance(raw_deadlines, dict)
        else ""
    ) or ref_date_arg or datetime.date.today().isoformat()
    scanned_dl_docs_cnt = (
        int(raw_deadlines.get("scanned_documents_count") or 0)
        if isinstance(raw_deadlines, dict)
        else 0
    )
    deadline_radar_summary: Dict[str, object] = {
        "reference_date": resolved_ref_date,
        "scanned_documents_count": scanned_dl_docs_cnt,
        "documents_with_deadlines_count": len({str(e["doc_id"]) for e in deadline_timeline_events if e.get("doc_id")}),
        "total_deadlines_count": len(deadline_timeline_events),
        "overdue_count": sum(1 for e in deadline_timeline_events if e.get("urgency_grade") == "OVERDUE"),
        "imminent_7d_count": sum(1 for e in deadline_timeline_events if e.get("urgency_grade") == "IMMINENT_7D"),
        "upcoming_30d_count": sum(1 for e in deadline_timeline_events if e.get("urgency_grade") == "UPCOMING_30D"),
        "watch_90d_count": sum(1 for e in deadline_timeline_events if e.get("urgency_grade") == "WATCH_90D"),
        "scheduled_count": sum(1 for e in deadline_timeline_events if e.get("urgency_grade") == "SCHEDULED"),
        "statutory_violation_alerts_count": sum(
            1 for e in deadline_timeline_events if bool(e.get("is_statutory_violation_alert"))
        ),
    }

    grounded_list = list(grounded_map.values())

    # Sum KRW price deltas deterministically
    net_price_delta_krw = 0.0
    for td in table_deltas:
        if isinstance(td, dict) and td.get("risk_flag") in ("PRICE_INCREASE", "PRICE_DECREASE"):
            try:
                net_price_delta_krw += float(td.get("abs_delta") or 0.0)
            except (TypeError, ValueError):
                pass

    generated_at = str(
        req_payload.get("generated_at")
        or datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    )

    canonical_digest_src = json.dumps(
        {
            "title": report_title,
            "doc_a": doc_a_meta.get("doc_id", ""),
            "doc_b": doc_b_meta.get("doc_id", ""),
            "table_deltas": table_deltas,
            "clause_deltas": clause_deltas,
            "risk_alerts": risk_alerts,
            "mismatches": mismatches,
            "risk_radar_documents": [
                {
                    "doc_id": r.get("doc_id", ""),
                    "risk_score": r.get("risk_score", 0),
                    "rules": [f.get("rule_id", "") for f in r.get("findings", [])],  # type: ignore[union-attr]
                }
                for r in risk_radar_documents
            ],
            "deadline_timeline_events": [
                {
                    "doc_id": e.get("doc_id", ""),
                    "type": e.get("event_type", ""),
                    "date": e.get("deadline_date", ""),
                    "viol": bool(e.get("is_statutory_violation_alert", False)),
                }
                for e in deadline_timeline_events
            ],
            "grounded_doc_ids": [g["doc_id"] for g in grounded_list],
        },
        ensure_ascii=False,
        sort_keys=True,
    )
    audit_sha256 = hashlib.sha256(canonical_digest_src.encode("utf-8")).hexdigest()

    return {
        "report_title": report_title,
        "scope_mode": str(req_payload.get("scope_mode") or "").strip().lower(),
        "generated_at": generated_at,
        "query_text": query_text,
        "ai_commentary": ai_commentary,
        "doc_a": doc_a_meta,
        "doc_b": doc_b_meta,
        "table_deltas": table_deltas,
        "clause_deltas": clause_deltas,
        "risk_alerts": risk_alerts,
        "contradiction_guard": contradiction_guard,
        "mismatches": mismatches,
        "risk_radar_summary": risk_radar_summary,
        "risk_radar_documents": risk_radar_documents,
        "risk_radar_findings_flat": risk_radar_findings_flat,
        "deadline_radar_summary": deadline_radar_summary,
        "deadline_timeline_events": deadline_timeline_events,
        "grounded_sources": grounded_list,
        "net_price_delta_krw": round(net_price_delta_krw, 2),
        "audit_sha256": audit_sha256,
    }


def _format_risk_flag_korean(flag: str) -> str:
    mapping = {
        "PRICE_INCREASE": "단가인상 주의",
        "PRICE_DECREASE": "단가인하 절감",
        "RATE_TOXIC_INCREASE": "요율상향 주의",
        "RATE_DECREASE": "요율완화",
        "DEADLINE_CHANGED": "기한일정 변경",
        "ITEM_ADDED": "신규품목 추가",
        "ITEM_REMOVED": "기존품목 제외",
        "MODIFIED": "수치속성 변경",
    }
    return mapping.get(str(flag or "").strip(), str(flag or "변경"))


def export_audit_report_docx_bytes(normalized: Dict[str, object]) -> bytes:
    """
    Stage 18 Pure-Python WordprocessingML (`.docx`, ECMA-376) Audit Report Generator.
    Zero external packages (`zipfile` + deterministic XML assembly only):
    - Landscape A4 layout (`맑은 고딕` default font, styled Navy header tables, risk-tinted rows),
    - Combines Stage 17 1:1 table/clause Deltas, Stage 4/15 contradiction alerts, and Grounded `DocID` ledger,
    - 100% round-trip parseable by `_parse_docx_file_for_fts5` and MS Word / Hancom / LibreOffice.
    """
    import io
    import zipfile

    title = str(normalized.get("report_title") or "오프라인 감사 보고서")
    gen_at = str(normalized.get("generated_at") or "")
    audit_hash = str(normalized.get("audit_sha256") or "")
    query_text = str(normalized.get("query_text") or "")
    ai_commentary = str(normalized.get("ai_commentary") or "")
    doc_a = normalized.get("doc_a") if isinstance(normalized.get("doc_a"), dict) else {}
    doc_b = normalized.get("doc_b") if isinstance(normalized.get("doc_b"), dict) else {}
    t_deltas: List[Dict[str, object]] = list(normalized.get("table_deltas", []))  # type: ignore[arg-type]
    c_deltas: List[Dict[str, object]] = list(normalized.get("clause_deltas", []))  # type: ignore[arg-type]
    r_alerts: List[str] = list(normalized.get("risk_alerts", []))  # type: ignore[arg-type]
    mismatches: List[Dict[str, object]] = list(normalized.get("mismatches", []))  # type: ignore[arg-type]
    r_summary: Dict[str, int] = dict(normalized.get("risk_radar_summary", {}))  # type: ignore[arg-type]
    r_docs: List[Dict[str, object]] = list(normalized.get("risk_radar_documents", []))  # type: ignore[arg-type]
    r_findings_flat: List[Dict[str, object]] = list(normalized.get("risk_radar_findings_flat", []))  # type: ignore[arg-type]
    d_summary: Dict[str, object] = dict(normalized.get("deadline_radar_summary", {}))  # type: ignore[arg-type]
    d_events: List[Dict[str, object]] = list(normalized.get("deadline_timeline_events", []))  # type: ignore[arg-type]
    scope_mode = str(normalized.get("scope_mode") or "").strip().lower()
    sources: List[Dict[str, str]] = list(normalized.get("grounded_sources", []))  # type: ignore[arg-type]
    net_krw = float(normalized.get("net_price_delta_krw") or 0.0)

    def _w_p(
        text: str,
        *,
        bold: bool = False,
        size_half_pt: int = 20,
        color_hex: str = "0F172A",
        fill_hex: str = "",
        left_border_hex: str = "",
        space_before: int = 60,
        space_after: int = 80,
    ) -> str:
        ppr_parts = [f'<w:spacing w:before="{space_before}" w:after="{space_after}"/>']
        if fill_hex:
            ppr_parts.append(f'<w:shd w:val="clear" w:color="auto" w:fill="{fill_hex}"/>')
        if left_border_hex:
            ppr_parts.append(
                f'<w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="{left_border_hex}"/></w:pBdr>'
            )
        rpr_parts = [
            '<w:rFonts w:ascii="Malgun Gothic" w:hAnsi="Malgun Gothic" w:eastAsia="맑은 고딕"/>',
            f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>',
            f'<w:color w:val="{color_hex}"/>',
        ]
        if bold:
            rpr_parts.append("<w:b/>")
        return (
            f"<w:p><w:pPr>{''.join(ppr_parts)}</w:pPr>"
            f"<w:r><w:rPr>{''.join(rpr_parts)}</w:rPr>"
            f'<w:t xml:space="preserve">{_xml_safe_text(text)}</w:t></w:r></w:p>'
        )

    def _w_tbl(headers: List[str], rows: List[Tuple[List[str], str]]) -> str:
        tbl_pr = (
            "<w:tblPr>"
            '<w:tblW w:w="5000" w:type="pct"/>'
            "<w:tblBorders>"
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:left w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:right w:val="single" w:sz="6" w:space="0" w:color="CBD5E1"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
            "</w:tblBorders>"
            '<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="110" w:type="dxa"/>'
            '<w:bottom w:w="80" w:type="dxa"/><w:right w:w="110" w:type="dxa"/></w:tblCellMar>'
            "</w:tblPr>"
        )
        col_w = max(1200, int(15000 // max(1, len(headers))))
        tbl_grid = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{col_w}"/>' for _ in headers) + "</w:tblGrid>"

        hdr_cells = []
        for h in headers:
            hdr_cells.append(
                "<w:tc><w:tcPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"1E293B\"/></w:tcPr>"
                + _w_p(h, bold=True, size_half_pt=19, color_hex="FFFFFF", space_before=30, space_after=30)
                + "</w:tc>"
            )
        tr_list = [f"<w:tr><w:trPr><w:tblHeader/></w:trPr>{''.join(hdr_cells)}</w:tr>"]

        for r_cells, row_fill in rows:
            tc_xml = []
            for idx_c, cell_val in enumerate(r_cells):
                tc_pr = f'<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="{row_fill}"/></w:tcPr>' if row_fill else ""
                tc_xml.append(
                    f"<w:tc>{tc_pr}"
                    + _w_p(
                        cell_val,
                        bold=(idx_c == 0),
                        size_half_pt=18,
                        color_hex="0F172A",
                        space_before=25,
                        space_after=25,
                    )
                    + "</w:tc>"
                )
            tr_list.append(f"<w:tr>{''.join(tc_xml)}</w:tr>")
        return f"<w:tbl>{tbl_pr}{tbl_grid}{''.join(tr_list)}</w:tbl>"

    body_parts: List[str] = []
    body_parts.append(_w_p(title, bold=True, size_half_pt=30, color_hex="0F172A", space_before=0, space_after=100))
    body_parts.append(
        _w_p(
            f"생성 일시: {gen_at} | 무결성 검증 해시(SHA-256): {audit_hash[:16]}... | 엔진: Sovereign Offline Fortress v3.0 (Stage 18·20·22 Pure-Python OOXML)",
            bold=False,
            size_half_pt=17,
            color_hex="475569",
            space_before=0,
            space_after=140,
        )
    )

    pair_str = (
        f"{doc_a.get('doc_id', '-')} ({doc_a.get('title', '-')}) ↔ {doc_b.get('doc_id', '-')} ({doc_b.get('title', '-')})"
        if doc_a or doc_b
        else (
            f"다중 문서 계약·법정 마감일정(D-Day) 점검 모드 (기준일 {d_summary.get('reference_date', '-')} · 일정 {len(d_events)}건)"
            if (scope_mode == "deadlines" or (d_events and not r_docs))
            else (
                f"다중 문서 법령·독소조항 일괄 점검 모드 (스캔 {r_summary.get('scanned_documents_count', 0)}건)"
                if r_docs
                else "단일 질의 모순·근거 감사 모드"
            )
        )
    )
    net_krw_disp = f"{net_krw:+,.0f}원" if net_krw != 0 else "0원 (단가 순변동 없음)"
    meta_rows: List[Tuple[List[str], str]] = [
        (["비교 대상 문서 쌍", pair_str], "F8FAFC"),
        (
            [
                "핵심 감사 집계",
                (
                    f"표 수치·품목 변동 {len(t_deltas)}건 | 조항·각주 변동 {len(c_deltas)}건 | "
                    f"모순·리스크 경보 {len(mismatches) + len(r_alerts)}건 | "
                    f"법령·독소조항 적발 {len(r_findings_flat)}건 (스캔 {r_summary.get('scanned_documents_count', 0)}문서 중 위험 {r_summary.get('flagged_documents_count', 0)}문서) | "
                    f"계약·법정 마감일정 {len(d_events)}건 (경과 {d_summary.get('overdue_count', 0)}·7일임박 {d_summary.get('imminent_7d_count', 0)}·법정위반 {d_summary.get('statutory_violation_alerts_count', 0)}) | "
                    f"근거 DocID {len(sources)}건"
                ),
            ],
            "FFFFFF",
        ),
        (["원화 단가 순증감 합계", net_krw_disp], "F8FAFC"),
    ]
    if query_text:
        meta_rows.append((["감사 대상 질의문", query_text], "FFFFFF"))
    body_parts.append(_w_tbl(["감사 메타데이터 항목", "결정론적 확정 내용"], meta_rows))

    # Section 1: Contradiction & Risk Alerts
    body_parts.append(
        _w_p("제1절 결정론적 모순 감지기 및 리스크 경보 요약", bold=True, size_half_pt=24, color_hex="1E3A8A", space_before=200, space_after=80)
    )
    if not mismatches and not r_alerts:
        body_parts.append(
            _w_p("✅ 감지된 전제 모순 또는 단가·요율 상향 경보가 없습니다.", size_half_pt=19, color_hex="065F46", fill_hex="ECFDF5", left_border_hex="10B981")
        )
    else:
        for mm in mismatches:
            c_type = str(mm.get("contradiction_type") or "NUMERIC_VALUE_CONTRADICTION")
            subj = str(mm.get("subject_entity") or "질문 수치")
            claimed = str(mm.get("query_claimed_display") or "")
            truth = str(mm.get("ground_truth_display") or "")
            gt_id = str(mm.get("ground_truth_doc_id") or "")
            swap_info = mm.get("swap_decoy_row_info")
            swap_suffix = (
                f" (표 행 바꿔치기 적발: '{swap_info.get('other_entity', '')}' 행 수치 혼입)"
                if isinstance(swap_info, dict) and swap_info.get("other_entity")
                else ""
            )
            body_parts.append(
                _w_p(
                    f"🚨 [{c_type}] 대상 '{subj}': 질문 전제({claimed}) ≠ 근거 원문[{gt_id}] 확정치({truth}){swap_suffix}",
                    bold=True,
                    size_half_pt=19,
                    color_hex="9F1239",
                    fill_hex="FFF1F2",
                    left_border_hex="E11D48",
                )
            )
        for ra in r_alerts:
            body_parts.append(
                _w_p(
                    f"⚠️ [신·구 대조 리스크 경보] {ra}",
                    bold=False,
                    size_half_pt=19,
                    color_hex="92400E",
                    fill_hex="FFFBEB",
                    left_border_hex="F59E0B",
                )
            )

    # Section 2: Stage 17 Table 1:1 Delta Table
    body_parts.append(
        _w_p("제2절 품목별 단가·비율·기한 1:1 증감(Delta) 비교표", bold=True, size_half_pt=24, color_hex="1E3A8A", space_before=200, space_after=80)
    )
    if t_deltas:
        td_rows: List[Tuple[List[str], str]] = []
        for td in t_deltas:
            flag = str(td.get("risk_flag") or "MODIFIED")
            fill = ""
            if flag in ("PRICE_INCREASE", "RATE_TOXIC_INCREASE"):
                fill = "FFF1F2"
            elif flag in ("PRICE_DECREASE", "RATE_DECREASE"):
                fill = "ECFDF5"
            elif flag in ("ITEM_REMOVED", "DEADLINE_CHANGED"):
                fill = "FFFBEB"
            elif flag == "ITEM_ADDED":
                fill = "F0F9FF"
            td_rows.append(
                (
                    [
                        str(td.get("entity_display") or td.get("entity_key") or "-"),
                        str(td.get("attribute") or "-"),
                        str(td.get("doc_a_value") or "-"),
                        str(td.get("doc_b_value") or "-"),
                        str(td.get("delta_display") or "-"),
                        _format_risk_flag_korean(flag),
                    ],
                    fill,
                )
            )
        body_parts.append(
            _w_tbl(
                ["품목코드 / 항목", "비교 속성", "기준 문서 (A)", "비교 문서 (B)", "결정론적 증감 (Delta)", "리스크 판정"],
                td_rows,
            )
        )
    else:
        body_parts.append(_w_p("비교 대상 정형 표 증감 내역이 없습니다.", size_half_pt=18, color_hex="64748B"))

    # Section 3: Stage 17 Clause & Footnote Deltas
    body_parts.append(
        _w_p("제3절 계약 조항 및 각주·특약 1:1 변경 대조표", bold=True, size_half_pt=24, color_hex="1E3A8A", space_before=200, space_after=80)
    )
    if c_deltas:
        cd_rows: List[Tuple[List[str], str]] = []
        for cd in c_deltas:
            shifts = cd.get("metric_shifts")
            shift_txt = ", ".join(str(x) for x in shifts) if isinstance(shifts, list) and shifts else "문구 변경/신설"
            ctype = str(cd.get("change_type") or "MODIFIED_CLAUSE")
            c_fill = "FFF1F2" if ctype == "MODIFIED_CLAUSE" and shift_txt != "문구 변경/신설" else "F8FAFC"
            cd_rows.append(
                (
                    [
                        str(cd.get("clause_label") or "-"),
                        ctype,
                        str(cd.get("doc_a_clause") or "— (없음)"),
                        str(cd.get("doc_b_clause") or "— (삭제됨)"),
                        shift_txt,
                    ],
                    c_fill,
                )
            )
        body_parts.append(
            _w_tbl(["조항 / 각주", "변경 구분", "기준 원문 (A)", "수정 원문 (B)", "수치 변화"], cd_rows)
        )
    else:
        body_parts.append(_w_p("변경·신설·삭제된 조항 또는 각주 내역이 없습니다.", size_half_pt=18, color_hex="64748B"))

    # Section 4 (Stage 20): Multi-Document Korean Statutory & Toxic-Clause Full Checklist
    body_parts.append(
        _w_p(
            "제4절 법령 위반·독소조항 전수 점검표 (Stage 19·20 실정법 리스크 레이더)",
            bold=True,
            size_half_pt=24,
            color_hex="1E3A8A",
            space_before=200,
            space_after=80,
        )
    )
    if r_docs:
        scanned_n = int(r_summary.get("scanned_documents_count", len(r_docs)))
        flagged_n = int(r_summary.get("flagged_documents_count", 0))
        crit_n = int(r_summary.get("critical_count", 0))
        high_n = int(r_summary.get("high_count", 0))
        caut_n = int(r_summary.get("caution_count", 0))
        safe_n = int(r_summary.get("safe_count", 0))
        body_parts.append(
            _w_p(
                (
                    f"📡 다중 문서 실정법 전수 점검 요약: 스캔 {scanned_n}문서 | "
                    f"고위험(CRITICAL) {crit_n}건 · 주의(HIGH) {high_n}건 · 경미(CAUTION) {caut_n}건 · 적합(SAFE) {safe_n}건 | "
                    f"총 위반·독소조항 {len(r_findings_flat)}건"
                ),
                bold=True,
                size_half_pt=19,
                color_hex="9F1239" if flagged_n > 0 else "065F46",
                fill_hex="FFF1F2" if flagged_n > 0 else "ECFDF5",
                left_border_hex="E11D48" if flagged_n > 0 else "10B981",
            )
        )
        radar_rows: List[Tuple[List[str], str]] = []
        grade_fill_map = {
            "CRITICAL": "FFF1F2",
            "HIGH": "FFFBEB",
            "CAUTION": "F0F9FF",
            "SAFE": "ECFDF5",
        }
        for r_doc in r_docs:
            r_rank_lbl = f"#{r_doc.get('rank', '-')}"
            r_grade = str(r_doc.get("risk_grade") or "SAFE")
            r_score = int(r_doc.get("risk_score") or 0)
            r_doc_label = f"{r_doc.get('title', '-')} ({r_doc.get('doc_id', '-')})"
            r_fill = grade_fill_map.get(r_grade, "FFFFFF")
            f_items: List[Dict[str, object]] = list(r_doc.get("findings", []))  # type: ignore[arg-type]
            if f_items:
                for f_it in f_items:
                    f_pts = int(f_it.get("points") or 0)
                    f_rule = str(f_it.get("rule_id") or "-")
                    f_statute = str(f_it.get("statute_ref") or "-")
                    f_sum = str(f_it.get("summary") or "-")
                    f_exc = str(f_it.get("evidence_excerpt") or "").strip()
                    detail_txt = f"{f_sum} | 원문 발췌: {f_exc}" if f_exc and f_exc != "-" else f_sum
                    radar_rows.append(
                        (
                            [
                                r_rank_lbl,
                                f"{r_grade} ({r_score}점 / +{f_pts}점)",
                                r_doc_label,
                                f"{f_statute} [{f_rule}]",
                                detail_txt,
                            ],
                            r_fill,
                        )
                    )
            else:
                radar_rows.append(
                    (
                        [
                            r_rank_lbl,
                            "SAFE (0점)",
                            r_doc_label,
                            "위반 없음 [CLEAN_COMPLIANT]",
                            "하도급법·상임법·민법·약관규제법 강행규정 위반 및 독소조항 미검출",
                        ],
                        "ECFDF5",
                    )
                )
        body_parts.append(
            _w_tbl(
                ["순위", "위험등급·점수", "문서명 (DocID)", "적용 법령 조문 [RuleID]", "법령 위반·독소조항 상세 및 원문 근거"],
                radar_rows,
            )
        )
    else:
        body_parts.append(_w_p("스캔 대상 커스텀 계약서·견적서 점검 내역이 없습니다.", size_half_pt=18, color_hex="64748B"))

    # Section 5 (Stage 22): Contract & Statutory Deadlines D-Day Schedule Table
    body_parts.append(
        _w_p(
            "제5절 계약·법정 마감일정표 (Stage 21·22 D-Day 레이더)",
            bold=True,
            size_half_pt=24,
            color_hex="1E3A8A",
            space_before=200,
            space_after=80,
        )
    )
    if d_events:
        d_ref_dt = str(d_summary.get("reference_date") or "-")
        d_ov_n = int(d_summary.get("overdue_count") or 0)
        d_im7_n = int(d_summary.get("imminent_7d_count") or 0)
        d_up30_n = int(d_summary.get("upcoming_30d_count") or 0)
        d_w90_n = int(d_summary.get("watch_90d_count") or 0)
        d_viol_n = int(d_summary.get("statutory_violation_alerts_count") or 0)
        has_urgent_dl = (d_ov_n + d_im7_n + d_viol_n) > 0
        body_parts.append(
            _w_p(
                (
                    f"📅 다중 문서 계약·법정 기한 D-Day 요약 (기준일: {d_ref_dt}): 총 {len(d_events)}건 | "
                    f"기한경과(OVERDUE) {d_ov_n}건 · 7일내 임박(IMMINENT_7D) {d_im7_n}건 · "
                    f"30일내 도래 {d_up30_n}건 · 90일내 예정 {d_w90_n}건 | 법정상한 위반주의 {d_viol_n}건"
                ),
                bold=True,
                size_half_pt=19,
                color_hex="9F1239" if has_urgent_dl else "065F46",
                fill_hex="FFF1F2" if has_urgent_dl else "ECFDF5",
                left_border_hex="E11D48" if has_urgent_dl else "10B981",
            )
        )
        urg_kr_map = {
            "OVERDUE": "기한경과",
            "IMMINENT_7D": "7일내임박",
            "UPCOMING_30D": "30일내도래",
            "WATCH_90D": "90일내예정",
            "SCHEDULED": "예정",
        }
        dl_rows: List[Tuple[List[str], str]] = []
        for idx_dl, ev in enumerate(d_events, start=1):
            urg = str(ev.get("urgency_grade") or "SCHEDULED")
            is_viol = bool(ev.get("is_statutory_violation_alert", False))
            if urg in ("OVERDUE", "IMMINENT_7D") or is_viol:
                dl_fill = "FFF1F2"
            elif urg == "UPCOMING_30D":
                dl_fill = "FFFBEB"
            elif urg == "WATCH_90D":
                dl_fill = "F0F9FF"
            else:
                dl_fill = "ECFDF5"
            urg_kr = urg_kr_map.get(urg, urg)
            viol_tag = " [법정상한위반주의]" if is_viol else ""
            ev_exc = str(ev.get("evidence") or "").strip()
            ev_sum = str(ev.get("summary") or "-")
            ev_detail = f"{ev_sum} | 원문: {ev_exc}" if ev_exc else ev_sum
            dl_rows.append(
                (
                    [
                        f"#{ev.get('timeline_rank', idx_dl)} ({ev.get('d_day_label', '-')})",
                        f"{ev.get('deadline_date', '-')} [{urg_kr}]",
                        f"{ev.get('event_type_label', '-')} | {ev.get('statute_ref', '-')}{viol_tag}",
                        f"{ev.get('doc_title', '-')} ({ev.get('doc_id', '-')})",
                        ev_detail,
                    ],
                    dl_fill,
                )
            )
        body_parts.append(
            _w_tbl(
                ["순번 · D-Day", "마감일 (긴급도)", "기한 유형 · 법정 근거", "대상 문서명 (DocID)", "산출 내역 및 원문 근거"],
                dl_rows,
            )
        )
    else:
        body_parts.append(_w_p("추출된 계약·법정 마감일정(D-Day) 내역이 없습니다.", size_half_pt=18, color_hex="64748B"))

    # Section 6: Grounded DocID Provenance
    body_parts.append(
        _w_p("제6절 감사 근거 출처(DocID) 및 원문 무결성 원장", bold=True, size_half_pt=24, color_hex="1E3A8A", space_before=200, space_after=80)
    )
    if sources:
        src_rows: List[Tuple[List[str], str]] = []
        for idx_s, s_item in enumerate(sources, 1):
            src_rows.append(
                (
                    [
                        f"#{idx_s}",
                        str(s_item.get("doc_id") or "-"),
                        str(s_item.get("title") or "-"),
                        str(s_item.get("domain") or "-"),
                        str(s_item.get("excerpt") or "-"),
                    ],
                    "F8FAFC" if idx_s % 2 == 1 else "FFFFFF",
                )
            )
        body_parts.append(
            _w_tbl(["순번", "근거 출처 DocID", "문서 제목", "계층 / 도메인", "핵심 근거 발췌"], src_rows)
        )
    else:
        body_parts.append(_w_p("등록된 근거 출처(DocID) 목록이 없습니다.", size_half_pt=18, color_hex="64748B"))

    if ai_commentary:
        body_parts.append(
            _w_p("제7절 AI 종합 검토 의견 요약", bold=True, size_half_pt=24, color_hex="1E3A8A", space_before=200, space_after=80)
        )
        for para_ln in ai_commentary.splitlines():
            clean_ln = para_ln.strip()
            if clean_ln:
                body_parts.append(_w_p(clean_ln, size_half_pt=19, color_hex="1E293B", space_before=30, space_after=45))

    sect_pr = (
        "<w:sectPr>"
        '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
        '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/>'
        "</w:sectPr>"
    )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<w:body>{''.join(body_parts)}{sect_pr}</w:body></w:document>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        "</Types>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        "</Relationships>"
    )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="Malgun Gothic" w:hAnsi="Malgun Gothic" w:eastAsia="맑은 고딕"/>'
        '<w:sz w:val="20"/><w:szCs w:val="20"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
        "</w:styles>"
    )
    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
        ' xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f"<dc:title>{_xml_safe_text(title)}</dc:title>"
        "<dc:creator>Sovereign Offline AI Fortress v3.0</dc:creator>"
        f"<dc:description>SHA256:{audit_hash}</dc:description>"
        "</cp:coreProperties>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml.encode("utf-8"))
        zf.writestr("word/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("docProps/core.xml", core_xml.encode("utf-8"))
        zf.writestr("word/document.xml", document_xml.encode("utf-8"))
    return buf.getvalue()


def export_audit_report_xlsx_bytes(normalized: Dict[str, object]) -> bytes:
    """
    Stage 18 Pure-Python SpreadsheetML (`.xlsx`, ECMA-376) Multi-Sheet Audit Workbook Generator.
    Zero external packages (`zipfile` + deterministic `sharedStrings.xml` + `styles.xml` + `<f>SUM(...)</f><v>`):
    - Sheet 1 (`1_감사요약_모순경보`): Merged banner, audit metadata, KPI formula total, contradiction & risk alerts,
    - Sheet 2 (`2_품목단가기한_Delta표`): Item-by-item 1:1 Delta table + numeric KRW delta column + live `SUM(...)` row,
    - Sheet 3 (`3_조항변경_근거출처`): Clause/Footnote 1:1 shifts + Grounded `DocID` provenance ledger.
    """
    import io
    import zipfile

    title = str(normalized.get("report_title") or "오프라인 감사 보고서")
    gen_at = str(normalized.get("generated_at") or "")
    audit_hash = str(normalized.get("audit_sha256") or "")
    query_text = str(normalized.get("query_text") or "")
    doc_a = normalized.get("doc_a") if isinstance(normalized.get("doc_a"), dict) else {}
    doc_b = normalized.get("doc_b") if isinstance(normalized.get("doc_b"), dict) else {}
    t_deltas: List[Dict[str, object]] = list(normalized.get("table_deltas", []))  # type: ignore[arg-type]
    c_deltas: List[Dict[str, object]] = list(normalized.get("clause_deltas", []))  # type: ignore[arg-type]
    r_alerts: List[str] = list(normalized.get("risk_alerts", []))  # type: ignore[arg-type]
    mismatches: List[Dict[str, object]] = list(normalized.get("mismatches", []))  # type: ignore[arg-type]
    r_summary: Dict[str, int] = dict(normalized.get("risk_radar_summary", {}))  # type: ignore[arg-type]
    r_docs: List[Dict[str, object]] = list(normalized.get("risk_radar_documents", []))  # type: ignore[arg-type]
    r_findings_flat: List[Dict[str, object]] = list(normalized.get("risk_radar_findings_flat", []))  # type: ignore[arg-type]
    d_summary: Dict[str, object] = dict(normalized.get("deadline_radar_summary", {}))  # type: ignore[arg-type]
    d_events: List[Dict[str, object]] = list(normalized.get("deadline_timeline_events", []))  # type: ignore[arg-type]
    sources: List[Dict[str, str]] = list(normalized.get("grounded_sources", []))  # type: ignore[arg-type]

    sst_index: Dict[str, int] = {}
    sst_list: List[str] = []
    sst_total_refs = 0

    def _intern_str(val: object) -> int:
        nonlocal sst_total_refs
        s_clean = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(val if val is not None else ""))
        sst_total_refs += 1
        if s_clean in sst_index:
            return sst_index[s_clean]
        idx = len(sst_list)
        sst_index[s_clean] = idx
        sst_list.append(s_clean)
        return idx

    # Style indices in styles.xml cellXfs:
    # 0 = default bordered cell
    # 1 = banner title (bold 13pt navy on soft slate fill #E2E8F0)
    # 2 = table header (bold white on #1E293B)
    # 3 = rose alert / price increase (#FFF1F2)
    # 4 = emerald saving / price decrease (#ECFDF5)
    # 5 = KRW integer format `#,##0` (#F8FAFC)
    # 6 = KRW integer format `#,##0` bold summary (#FEF3C7)
    def _cell_str(row_1b: int, col_1b: int, text: object, style_id: int = 0) -> str:
        ref = f"{_excel_col_letters(col_1b)}{row_1b}"
        s_idx = _intern_str(text)
        return f'<c r="{ref}" s="{style_id}" t="s"><v>{s_idx}</v></c>'

    def _cell_num(row_1b: int, col_1b: int, num_val: float, style_id: int = 5, formula: str = "") -> str:
        ref = f"{_excel_col_letters(col_1b)}{row_1b}"
        v_str = str(int(round(num_val))) if float(num_val).is_integer() else f"{num_val:.4f}".rstrip("0").rstrip(".")
        f_xml = f"<f>{_xml_safe_text(formula)}</f>" if formula else ""
        return f'<c r="{ref}" s="{style_id}">{f_xml}<v>{v_str}</v></c>'

    def _build_worksheet(
        col_widths: List[int],
        rows_xml: List[str],
        merges: List[str],
    ) -> str:
        cols_xml = "<cols>" + "".join(
            f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
            for i, w in enumerate(col_widths, 1)
        ) + "</cols>"
        merge_xml = (
            f'<mergeCells count="{len(merges)}">'
            + "".join(f'<mergeCell ref="{m}"/>' for m in merges)
            + "</mergeCells>"
            if merges
            else ""
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f"{cols_xml}<sheetData>{''.join(rows_xml)}</sheetData>{merge_xml}</worksheet>"
        )

    # ---- Sheet 1: 1_감사요약_모순경보 ----
    s1_rows: List[str] = []
    s1_rows.append(
        '<row r="1">'
        + _cell_str(1, 1, f"{title} (생성: {gen_at})", 1)
        + "".join(_cell_str(1, c, "", 1) for c in range(2, 6))
        + "</row>"
    )
    pair_label = (
        f"{doc_a.get('doc_id', '-')} ↔ {doc_b.get('doc_id', '-')}"
        if doc_a or doc_b
        else "단일 질의 감사"
    )
    s1_rows.append(
        '<row r="2">'
        + _cell_str(2, 1, "감사지표 / 메타항목", 2)
        + _cell_str(2, 2, "상세 설명", 2)
        + _cell_str(2, 3, "검출 건수", 2)
        + _cell_str(2, 4, "무결성 SHA-256 (앞 16자)", 2)
        + _cell_str(2, 5, "검증 질의 / 대상 쌍", 2)
        + "</row>"
    )
    kpi_defs = [
        ("표 수치·속성 변동", "품목별 단가·요율·기한 1:1 변경 건수", sum(1 for d in t_deltas if d.get("change_type") == "MODIFIED_METRIC")),
        ("신규/제외 품목 변동", "수정본에 신규 추가되거나 제외된 품목 건수", sum(1 for d in t_deltas if d.get("change_type") in ("ADDED_ITEM", "REMOVED_ITEM"))),
        ("조항·각주 변경/신설", "본문 제N조 및 각주 특약 변경·신설·삭제 건수", len(c_deltas)),
        ("모순·리스크 경보", "전제 수치 모순·행 바꿔치기·단가상향 경보 건수", len(mismatches) + len(r_alerts)),
        ("법령위반·독소조항 적발", "하도급·상임법·민법·약관 강행규정 위반 항목 건수", len(r_findings_flat)),
        ("감사 근거 출처(DocID)", "교차 검증에 인용된 원본 근거 문서 수", len(sources)),
    ]
    kpi_sum = sum(x[2] for x in kpi_defs)
    for idx_k, (k_name, k_desc, k_cnt) in enumerate(kpi_defs, start=3):
        s1_rows.append(
            f'<row r="{idx_k}">'
            + _cell_str(idx_k, 1, k_name, 0)
            + _cell_str(idx_k, 2, k_desc, 0)
            + _cell_num(idx_k, 3, float(k_cnt), 5)
            + _cell_str(idx_k, 4, audit_hash[:16] if idx_k == 3 else "", 0)
            + _cell_str(idx_k, 5, (query_text or pair_label) if idx_k == 3 else "", 0)
            + "</row>"
        )
    s1_rows.append(
        '<row r="9">'
        + _cell_str(9, 1, "총 감사 점검 포인트 합계", 6)
        + _cell_str(9, 2, "SUM(C3:C8) 자동 집계", 6)
        + _cell_num(9, 3, float(kpi_sum), 6, formula="SUM(C3:C8)")
        + _cell_str(9, 4, "", 6)
        + _cell_str(9, 5, pair_label, 6)
        + "</row>"
    )
    s1_rows.append(
        '<row r="10">'
        + _cell_str(10, 1, "계약·법정 마감일정(D-Day)", 0)
        + _cell_str(10, 2, "기한경과·7일임박·법정상한 위반주의 포함 전체 일정 건수", 0)
        + _cell_num(10, 3, float(len(d_events)), 5)
        + _cell_str(10, 4, f"기준일: {d_summary.get('reference_date', '-')}", 0)
        + _cell_str(
            10,
            5,
            f"경과 {d_summary.get('overdue_count', 0)} · 7일임박 {d_summary.get('imminent_7d_count', 0)} · 법정위반 {d_summary.get('statutory_violation_alerts_count', 0)}",
            0,
        )
        + "</row>"
    )
    r_cursor = 12
    s1_rows.append(
        f'<row r="{r_cursor}">'
        + _cell_str(r_cursor, 1, "경보 구분", 2)
        + _cell_str(r_cursor, 2, "경보 코드", 2)
        + _cell_str(r_cursor, 3, "대상 품목/조항", 2)
        + _cell_str(r_cursor, 4, "결정론적 경보 상세 내역", 2)
        + _cell_str(r_cursor, 5, "근거 출처 DocID", 2)
        + "</row>"
    )
    r_cursor += 1
    if not mismatches and not r_alerts:
        s1_rows.append(
            f'<row r="{r_cursor}">'
            + _cell_str(r_cursor, 1, "정상", 4)
            + _cell_str(r_cursor, 2, "CLEAN_NO_ALERT", 4)
            + _cell_str(r_cursor, 3, "-", 4)
            + _cell_str(r_cursor, 4, "감지된 수치 모순 및 단가·요율 리스크 경보 없음", 4)
            + _cell_str(r_cursor, 5, "-", 4)
            + "</row>"
        )
    else:
        for mm in mismatches:
            c_type = str(mm.get("contradiction_type") or "NUMERIC_VALUE_CONTRADICTION")
            subj = str(mm.get("subject_entity") or "-")
            gt_id = str(mm.get("ground_truth_doc_id") or "-")
            swap_info = mm.get("swap_decoy_row_info")
            swap_txt = (
                f" [행교차 함정: {swap_info.get('other_entity', '')} 수치 혼입]"
                if isinstance(swap_info, dict) and swap_info.get("other_entity")
                else ""
            )
            detail_msg = (
                f"질문 전제({mm.get('query_claimed_display', '')}) ≠ 근거 확정치({mm.get('ground_truth_display', '')}){swap_txt}"
            )
            s1_rows.append(
                f'<row r="{r_cursor}">'
                + _cell_str(r_cursor, 1, "전제모순경보", 3)
                + _cell_str(r_cursor, 2, c_type, 3)
                + _cell_str(r_cursor, 3, subj, 3)
                + _cell_str(r_cursor, 4, detail_msg, 3)
                + _cell_str(r_cursor, 5, gt_id, 3)
                + "</row>"
            )
            r_cursor += 1
        for ra in r_alerts:
            s1_rows.append(
                f'<row r="{r_cursor}">'
                + _cell_str(r_cursor, 1, "신구대조경보", 3)
                + _cell_str(r_cursor, 2, "DELTA_RISK_ALERT", 3)
                + _cell_str(r_cursor, 3, pair_label, 3)
                + _cell_str(r_cursor, 4, ra, 3)
                + _cell_str(r_cursor, 5, str(doc_b.get("doc_id") or "-"), 3)
                + "</row>"
            )
            r_cursor += 1
    sheet1_xml = _build_worksheet([24, 34, 18, 52, 32], s1_rows, ["A1:E1"])

    # ---- Sheet 2: 2_품목단가기한_Delta표 ----
    s2_rows: List[str] = []
    s2_rows.append(
        '<row r="1">'
        + _cell_str(1, 1, f"Stage 17 다중 문서 1:1 품목별 단가·비율·기한 증감(Delta) 대조표 ({pair_label})", 1)
        + "".join(_cell_str(1, c, "", 1) for c in range(2, 9))
        + "</row>"
    )
    s2_headers = [
        "품목코드",
        "품목명/항목",
        "비교속성",
        "기준문서(A)",
        "비교문서(B)",
        "단가순증감액(원)",
        "결정론적증감(Delta)",
        "리스크판정",
    ]
    s2_rows.append(
        '<row r="2">' + "".join(_cell_str(2, ci, h, 2) for ci, h in enumerate(s2_headers, 1)) + "</row>"
    )
    r2 = 3
    krw_sum = 0.0
    if t_deltas:
        for td in t_deltas:
            flag = str(td.get("risk_flag") or "MODIFIED")
            st_row = 3 if flag in ("PRICE_INCREASE", "RATE_TOXIC_INCREASE", "ITEM_REMOVED") else (
                4 if flag in ("PRICE_DECREASE", "RATE_DECREASE") else 0
            )
            krw_delta = 0.0
            if flag in ("PRICE_INCREASE", "PRICE_DECREASE"):
                try:
                    krw_delta = float(td.get("abs_delta") or 0.0)
                except (TypeError, ValueError):
                    krw_delta = 0.0
            krw_sum += krw_delta
            s2_rows.append(
                f'<row r="{r2}">'
                + _cell_str(r2, 1, td.get("entity_key") or "-", st_row)
                + _cell_str(r2, 2, td.get("entity_display") or "-", st_row)
                + _cell_str(r2, 3, td.get("attribute") or "-", st_row)
                + _cell_str(r2, 4, td.get("doc_a_value") or "-", st_row)
                + _cell_str(r2, 5, td.get("doc_b_value") or "-", st_row)
                + _cell_num(r2, 6, krw_delta, 5)
                + _cell_str(r2, 7, td.get("delta_display") or "-", st_row)
                + _cell_str(r2, 8, _format_risk_flag_korean(flag), st_row)
                + "</row>"
            )
            r2 += 1
        last_data_r = r2 - 1
        s2_rows.append(
            f'<row r="{r2}">'
            + _cell_str(r2, 1, "TOTAL-DELTA", 6)
            + _cell_str(r2, 2, "단가 변동 순증감 합계", 6)
            + _cell_str(r2, 3, "단가/금액 합산", 6)
            + _cell_str(r2, 4, str(doc_a.get("doc_id") or "-"), 6)
            + _cell_str(r2, 5, str(doc_b.get("doc_id") or "-"), 6)
            + _cell_num(r2, 6, krw_sum, 6, formula=f"SUM(F3:F{last_data_r})")
            + _cell_str(r2, 7, f"{krw_sum:+,.0f}원", 6)
            + _cell_str(r2, 8, "자동수식검증", 6)
            + "</row>"
        )
    else:
        s2_rows.append(
            '<row r="3">'
            + _cell_str(3, 1, "-", 0)
            + _cell_str(3, 2, "표 비교 내역 없음", 0)
            + _cell_str(3, 3, "-", 0)
            + _cell_str(3, 4, "-", 0)
            + _cell_str(3, 5, "-", 0)
            + _cell_num(3, 6, 0.0, 5)
            + _cell_str(3, 7, "0원", 0)
            + _cell_str(3, 8, "-", 0)
            + "</row>"
        )
    sheet2_xml = _build_worksheet([18, 28, 16, 22, 22, 20, 24, 18], s2_rows, ["A1:H1"])

    # ---- Sheet 3: 3_조항변경_근거출처 ----
    s3_rows: List[str] = []
    s3_rows.append(
        '<row r="1">'
        + _cell_str(1, 1, "계약 조항·각주 1:1 변경 내역 및 감사 근거 출처(DocID) 원장", 1)
        + "".join(_cell_str(1, c, "", 1) for c in range(2, 6))
        + "</row>"
    )
    s3_rows.append(
        '<row r="2">'
        + _cell_str(2, 1, "조항 / 각주", 2)
        + _cell_str(2, 2, "변경구분", 2)
        + _cell_str(2, 3, "기준 원문 (A)", 2)
        + _cell_str(2, 4, "수정 원문 (B)", 2)
        + _cell_str(2, 5, "수치 변화 요약", 2)
        + "</row>"
    )
    r3 = 3
    if c_deltas:
        for cd in c_deltas:
            shifts = cd.get("metric_shifts")
            shift_txt = ", ".join(str(x) for x in shifts) if isinstance(shifts, list) and shifts else "문구 변경"
            s3_rows.append(
                f'<row r="{r3}">'
                + _cell_str(r3, 1, cd.get("clause_label") or "-", 0)
                + _cell_str(r3, 2, cd.get("change_type") or "-", 0)
                + _cell_str(r3, 3, cd.get("doc_a_clause") or "— (없음)", 0)
                + _cell_str(r3, 4, cd.get("doc_b_clause") or "— (삭제됨)", 0)
                + _cell_str(r3, 5, shift_txt, 3 if shift_txt != "문구 변경" else 0)
                + "</row>"
            )
            r3 += 1
    else:
        s3_rows.append(
            f'<row r="{r3}">'
            + _cell_str(r3, 1, "-", 0)
            + _cell_str(r3, 2, "변경 없음", 0)
            + _cell_str(r3, 3, "-", 0)
            + _cell_str(r3, 4, "-", 0)
            + _cell_str(r3, 5, "-", 0)
            + "</row>"
        )
        r3 += 1

    r3 += 1
    s3_rows.append(
        f'<row r="{r3}">'
        + _cell_str(r3, 1, "근거순번", 2)
        + _cell_str(r3, 2, "근거출처 DocID", 2)
        + _cell_str(r3, 3, "문서 제목", 2)
        + _cell_str(r3, 4, "계층 / 도메인", 2)
        + _cell_str(r3, 5, "핵심 근거 발췌", 2)
        + "</row>"
    )
    r3 += 1
    for idx_s, src in enumerate(sources, 1):
        s3_rows.append(
            f'<row r="{r3}">'
            + _cell_str(r3, 1, f"근거 #{idx_s}", 0)
            + _cell_str(r3, 2, src.get("doc_id") or "-", 0)
            + _cell_str(r3, 3, src.get("title") or "-", 0)
            + _cell_str(r3, 4, src.get("domain") or "-", 0)
            + _cell_str(r3, 5, src.get("excerpt") or "-", 0)
            + "</row>"
        )
        r3 += 1
    sheet3_xml = _build_worksheet([18, 32, 38, 24, 54], s3_rows, ["A1:E1"])

    # ---- Sheet 4 (Stage 20): 4_법령위반_독소조항점검표 ----
    s4_rows: List[str] = []
    scanned_n = int(r_summary.get("scanned_documents_count", len(r_docs)))
    flagged_n = int(r_summary.get("flagged_documents_count", 0))
    crit_n = int(r_summary.get("critical_count", 0))
    high_n = int(r_summary.get("high_count", 0))
    safe_n = int(r_summary.get("safe_count", 0))
    s4_rows.append(
        '<row r="1">'
        + _cell_str(
            1,
            1,
            (
                f"Stage 19·20 다중 문서 대한민국 법령 위반·독소조항 전수 점검표 "
                f"(스캔 {scanned_n}문서 · 고위험 {crit_n}건 · 주의 {high_n}건 · 적합 {safe_n}건)"
            ),
            1,
        )
        + "".join(_cell_str(1, c, "", 1) for c in range(2, 10))
        + "</row>"
    )
    s4_headers = [
        "순위",
        "문서ID(DocID)",
        "문서제목",
        "위험등급",
        "문서위험점수",
        "개별위반배점",
        "위반규칙코드(RuleID)",
        "적용대한민국법령조문",
        "법령위반·독소조항상세및원문발췌",
    ]
    s4_rows.append(
        '<row r="2">' + "".join(_cell_str(2, ci, h, 2) for ci, h in enumerate(s4_headers, 1)) + "</row>"
    )
    r4 = 3
    max_doc_score = 0
    sum_finding_pts = 0
    if r_docs:
        for r_doc in r_docs:
            r_rank_lbl = f"#{r_doc.get('rank', '-')}"
            r_did = str(r_doc.get("doc_id") or "-")
            r_dtitle = str(r_doc.get("title") or "-")
            r_grade = str(r_doc.get("risk_grade") or "SAFE")
            r_score = int(r_doc.get("risk_score") or 0)
            if r_score > max_doc_score:
                max_doc_score = r_score
            f_items: List[Dict[str, object]] = list(r_doc.get("findings", []))  # type: ignore[arg-type]
            if f_items:
                st_r4 = 3 if r_grade in ("CRITICAL", "HIGH") else 0
                for f_it in f_items:
                    f_pts = int(f_it.get("points") or 0)
                    sum_finding_pts += f_pts
                    f_exc = str(f_it.get("evidence_excerpt") or "").strip()
                    f_sum = str(f_it.get("summary") or "-")
                    f_detail = f"{f_sum} | 발췌: {f_exc}" if f_exc and f_exc != "-" else f_sum
                    s4_rows.append(
                        f'<row r="{r4}">'
                        + _cell_str(r4, 1, r_rank_lbl, st_r4)
                        + _cell_str(r4, 2, r_did, st_r4)
                        + _cell_str(r4, 3, r_dtitle, st_r4)
                        + _cell_str(r4, 4, r_grade, st_r4)
                        + _cell_num(r4, 5, float(r_score), 5)
                        + _cell_num(r4, 6, float(f_pts), 5)
                        + _cell_str(r4, 7, str(f_it.get("rule_id") or "-"), st_r4)
                        + _cell_str(r4, 8, str(f_it.get("statute_ref") or "-"), st_r4)
                        + _cell_str(r4, 9, f_detail, st_r4)
                        + "</row>"
                    )
                    r4 += 1
            else:
                s4_rows.append(
                    f'<row r="{r4}">'
                    + _cell_str(r4, 1, r_rank_lbl, 4)
                    + _cell_str(r4, 2, r_did, 4)
                    + _cell_str(r4, 3, r_dtitle, 4)
                    + _cell_str(r4, 4, "SAFE", 4)
                    + _cell_num(r4, 5, 0.0, 5)
                    + _cell_num(r4, 6, 0.0, 5)
                    + _cell_str(r4, 7, "CLEAN_COMPLIANT", 4)
                    + _cell_str(r4, 8, "-", 4)
                    + _cell_str(r4, 9, "하도급법·상임법·민법·약관규제법 강행규정 위반 및 독소조항 미검출", 4)
                    + "</row>"
                )
                r4 += 1
        last_r4 = r4 - 1
        overall_grade = "CRITICAL" if crit_n > 0 else ("HIGH" if high_n > 0 else ("CAUTION" if flagged_n > 0 else "SAFE"))
        s4_rows.append(
            f'<row r="{r4}">'
            + _cell_str(r4, 1, "RADAR-TOTAL", 6)
            + _cell_str(r4, 2, f"스캔 {scanned_n}문서 (위험 {flagged_n}문서)", 6)
            + _cell_str(r4, 3, "최고 위험점수(MAX) · 배점총합(SUM)", 6)
            + _cell_str(r4, 4, overall_grade, 6)
            + _cell_num(r4, 5, float(max_doc_score), 6, formula=f"MAX(E3:E{last_r4})")
            + _cell_num(r4, 6, float(sum_finding_pts), 6, formula=f"SUM(F3:F{last_r4})")
            + _cell_str(r4, 7, f"총 {len(r_findings_flat)}건 적발", 6)
            + _cell_str(r4, 8, "자동수식검증", 6)
            + _cell_str(r4, 9, "Stage 19·20 순수 파이썬 결정론 전수 스캔 완료", 6)
            + "</row>"
        )
    else:
        s4_rows.append(
            '<row r="3">'
            + _cell_str(3, 1, "-", 0)
            + _cell_str(3, 2, "스캔 대상 커스텀 문서 없음", 0)
            + _cell_str(3, 3, "-", 0)
            + _cell_str(3, 4, "SAFE", 0)
            + _cell_num(3, 5, 0.0, 5)
            + _cell_num(3, 6, 0.0, 5)
            + _cell_str(3, 7, "-", 0)
            + _cell_str(3, 8, "-", 0)
            + _cell_str(3, 9, "-", 0)
            + "</row>"
        )
    sheet4_xml = _build_worksheet([10, 32, 34, 14, 15, 15, 32, 30, 56], s4_rows, ["A1:I1"])

    # ---- Sheet 5 (Stage 22): 5_계약법정기한_DDay일정표 ----
    s5_rows: List[str] = []
    d_ref = str(d_summary.get("reference_date") or "-")
    d_ov = int(d_summary.get("overdue_count") or 0)
    d_im7 = int(d_summary.get("imminent_7d_count") or 0)
    d_viol = int(d_summary.get("statutory_violation_alerts_count") or 0)
    d_doc_cnt = int(d_summary.get("documents_with_deadlines_count") or 0)
    s5_rows.append(
        '<row r="1">'
        + _cell_str(
            1,
            1,
            (
                f"Stage 21·22 다중 문서 계약·법정 기한 D-Day 마감일정표 "
                f"(기준일: {d_ref} · 총 {len(d_events)}건 · 경과 {d_ov}건 · 7일임박 {d_im7}건 · 법정상한위반 {d_viol}건)"
            ),
            1,
        )
        + "".join(_cell_str(1, c, "", 1) for c in range(2, 12))
        + "</row>"
    )
    s5_headers = [
        "순번",
        "긴급도등급",
        "D-Day표기",
        "잔여일수(일)",
        "마감일",
        "기한유형",
        "법정·계약근거",
        "법정상한위반주의",
        "문서ID(DocID)",
        "문서제목",
        "산출내역및원문발췌",
    ]
    s5_rows.append(
        '<row r="2">' + "".join(_cell_str(2, ci, h, 2) for ci, h in enumerate(s5_headers, 1)) + "</row>"
    )
    r5 = 3
    if d_events:
        min_d_day = int(d_events[0].get("d_day") or 0)
        viol_sum = 0
        for idx_dl, ev in enumerate(d_events, start=1):
            urg = str(ev.get("urgency_grade") or "SCHEDULED")
            is_viol = bool(ev.get("is_statutory_violation_alert", False))
            d_day_val = int(ev.get("d_day") or 0)
            if d_day_val < min_d_day:
                min_d_day = d_day_val
            v_flag_int = 1 if is_viol else 0
            viol_sum += v_flag_int
            st_r5 = 3 if (urg in ("OVERDUE", "IMMINENT_7D") or is_viol) else (4 if urg == "SCHEDULED" else 0)
            ev_exc = str(ev.get("evidence") or "").strip()
            ev_sum = str(ev.get("summary") or "-")
            ev_detail = f"{ev_sum} | 발췌: {ev_exc}" if ev_exc else ev_sum
            s5_rows.append(
                f'<row r="{r5}">'
                + _cell_str(r5, 1, f"#{ev.get('timeline_rank', idx_dl)}", st_r5)
                + _cell_str(r5, 2, urg, st_r5)
                + _cell_str(r5, 3, str(ev.get("d_day_label") or "-"), st_r5)
                + _cell_num(r5, 4, float(d_day_val), 5)
                + _cell_str(r5, 5, str(ev.get("deadline_date") or "-"), st_r5)
                + _cell_str(r5, 6, str(ev.get("event_type_label") or "-"), st_r5)
                + _cell_str(r5, 7, str(ev.get("statute_ref") or "-"), st_r5)
                + _cell_num(r5, 8, float(v_flag_int), 5)
                + _cell_str(r5, 9, str(ev.get("doc_id") or "-"), st_r5)
                + _cell_str(r5, 10, str(ev.get("doc_title") or "-"), st_r5)
                + _cell_str(r5, 11, ev_detail, st_r5)
                + "</row>"
            )
            r5 += 1
        last_r5 = r5 - 1
        s5_rows.append(
            f'<row r="{r5}">'
            + _cell_str(r5, 1, "DEADLINE-TOTAL", 6)
            + _cell_str(r5, 2, f"총 {len(d_events)}건 일정", 6)
            + _cell_str(r5, 3, "최단D-Day(MIN) · 위반합계(SUM)", 6)
            + _cell_num(r5, 4, float(min_d_day), 6, formula=f"MIN(D3:D{last_r5})")
            + _cell_str(r5, 5, d_ref, 6)
            + _cell_str(r5, 6, f"경과 {d_ov}건 / 7일임박 {d_im7}건", 6)
            + _cell_str(r5, 7, "하도급법·상임법·계약만료", 6)
            + _cell_num(r5, 8, float(viol_sum), 6, formula=f"SUM(H3:H{last_r5})")
            + _cell_str(r5, 9, f"{d_doc_cnt}문서 해당", 6)
            + _cell_str(r5, 10, "자동수식검증", 6)
            + _cell_str(r5, 11, "Stage 21·22 순수 파이썬 결정론 D-Day 전수 스캔 완료", 6)
            + "</row>"
        )
    else:
        s5_rows.append(
            '<row r="3">'
            + _cell_str(3, 1, "-", 0)
            + _cell_str(3, 2, "SCHEDULED", 0)
            + _cell_str(3, 3, "-", 0)
            + _cell_num(3, 4, 0.0, 5)
            + _cell_str(3, 5, "-", 0)
            + _cell_str(3, 6, "추출된 계약·법정 마감일정 없음", 0)
            + _cell_str(3, 7, "-", 0)
            + _cell_num(3, 8, 0.0, 5)
            + _cell_str(3, 9, "-", 0)
            + _cell_str(3, 10, "-", 0)
            + _cell_str(3, 11, "-", 0)
            + "</row>"
        )
    sheet5_xml = _build_worksheet([10, 16, 14, 15, 15, 28, 28, 18, 30, 32, 56], s5_rows, ["A1:K1"])

    sst_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{sst_total_refs}" uniqueCount="{len(sst_list)}">'
        + "".join(f'<si><t xml:space="preserve">{_xml_safe_text(s)}</t></si>' for s in sst_list)
        + "</sst>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="1_감사요약_모순경보" sheetId="1" r:id="rId1"/>'
        '<sheet name="2_품목단가기한_Delta표" sheetId="2" r:id="rId2"/>'
        '<sheet name="3_조항변경_근거출처" sheetId="3" r:id="rId3"/>'
        '<sheet name="4_법령위반_독소조항점검표" sheetId="4" r:id="rId4"/>'
        '<sheet name="5_계약법정기한_DDay일정표" sheetId="5" r:id="rId5"/>'
        "</sheets></workbook>"
    )
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>'
        '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet5.xml"/>'
        '<Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        "</Relationships>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="4">'
        '<font><sz val="10"/><color rgb="FF0F172A"/><name val="맑은 고딕"/></font>'
        '<font><b/><sz val="12"/><color rgb="FF0F172A"/><name val="맑은 고딕"/></font>'
        '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="맑은 고딕"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF9F1239"/><name val="맑은 고딕"/></font>'
        "</fonts>"
        '<fills count="7">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF1F2"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border><left style="thin"><color rgb="FFCBD5E1"/></left>'
        '<right style="thin"><color rgb="FFCBD5E1"/></right>'
        '<top style="thin"><color rgb="FFCBD5E1"/></top>'
        '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>'
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="7">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyBorder="1"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/>'
        '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/>'
        '<xf numFmtId="0" fontId="3" fillId="4" borderId="1" applyFont="1" applyFill="1" applyBorder="1"/>'
        '<xf numFmtId="0" fontId="0" fillId="5" borderId="1" applyFill="1" applyBorder="1"/>'
        '<xf numFmtId="3" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyBorder="1"/>'
        '<xf numFmtId="3" fontId="1" fillId="6" borderId="1" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet5.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        "</Types>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml.encode("utf-8"))
        zf.writestr("_rels/.rels", root_rels_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", workbook_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml.encode("utf-8"))
        zf.writestr("xl/styles.xml", styles_xml.encode("utf-8"))
        zf.writestr("xl/sharedStrings.xml", sst_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", sheet1_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet2.xml", sheet2_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet3.xml", sheet3_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet4.xml", sheet4_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet5.xml", sheet5_xml.encode("utf-8"))
    return buf.getvalue()

def _parse_korean_amount_to_krw(expr: str) -> Optional[float]:
    """
    Parses Korean currency phrases (`1억 5,000만원`, `1.5억`, `8,500만원`, `850만`, `90,000,000원`)
    into exact KRW float.
    """
    s = str(expr or "").strip()
    if not s:
        return None
    m_comp = re.search(
        r"(\d+(?:,\d{3})*(?:\.\d+)?)\s*억(?:\s*원)?(?:\s*(\d+(?:,\d{3})*(?:\.\d+)?)\s*만(?:\s*원)?)?",
        s,
    )
    if m_comp:
        eok = float(m_comp.group(1).replace(",", "")) * 100_000_000.0
        man = float(m_comp.group(2).replace(",", "")) * 10_000.0 if m_comp.group(2) else 0.0
        return eok + man
    m_man = re.search(r"(\d+(?:,\d{3})*(?:\.\d+)?)\s*만\s*원?", s)
    if m_man:
        return float(m_man.group(1).replace(",", "")) * 10_000.0
    m_won = re.search(r"(\d{1,3}(?:,\d{3})+|\d{6,})\s*원?", s)
    if m_won:
        return float(m_won.group(1).replace(",", ""))
    return None


def evaluate_document_statutory_and_toxic_risks(
    doc_id: str,
    title: str,
    doc_text: str,
) -> Dict[str, object]:
    """
    Stage 19 deterministic statutory & toxic-clause scanner for a single parsed custom document:
    1) Subcontracting Act (`하도급법 제9조·제13조`): payment > 60 days, delay interest < 15.5% or waived, inspection > 10 days / indefinite hold,
    2) Civil Code (`민법 제398조`): excessive daily liquidated damages (`>= 0.25%/일`), uncapped/excessive cap (`> 20%`), separate punitive `위약벌`,
    3) Commercial Lease Protection Act (`상가건물 임대차보호법 제2조·제10조·제10조의4·제11조·제15조`): regional converted-deposit (`보증금 + 월세×100`) threshold breach (`서울 9억 / 과밀·부산 6.9억 / 광역시·세종·용인·화성·김포 5.4억 / 기타 3.7억`), illegal goodwill/renewal waiver, statutory exclusion zones (large stores/sublease),
    4) Standardized Terms Act (`약관규제법 제6조·제9조·제10조`) & Labor Standards (`근로기준법`): unilateral termination, lawsuit waiver (`부제소`), unpaid scope creep / excessive free warranty (`>= 3년`), full uncompensated IP seizure, disguised 3.3% freelancer.
    """
    raw_text = str(doc_text or "")
    lines = [ln.strip() for ln in raw_text.splitlines() if ln.strip() and not ln.strip().startswith("# ")]
    findings: List[Dict[str, object]] = []
    seen_rules: set[str] = set()

    def _add_finding(
        rule_id: str,
        severity: str,
        points: int,
        statute_ref: str,
        summary: str,
        evidence_line: str,
    ) -> None:
        if rule_id in seen_rules:
            return
        seen_rules.add(rule_id)
        findings.append(
            {
                "rule_id": rule_id,
                "severity": severity,
                "points": int(points),
                "statute_ref": statute_ref,
                "summary": summary,
                "evidence_excerpt": re.sub(r"\s+", " ", evidence_line).strip()[:200],
            }
        )

    has_lease_context = bool(re.search(r"(임대차|입점|매장|점포|월세|차임|권리금)", raw_text))
    has_sw_context = bool(
        re.search(r"(소프트웨어|\bSW\b|제안요청서|\bRFP\b|용역계약|플랫폼|AI|시스템\s*연동)", raw_text, re.I)
    )

    for ln in lines:
        # R1. Subcontract payment > 60 days (`하도급법 제13조 제1항`)
        if re.search(r"(대금|잔금|기성금|기성대가|용역비|납품대금|지급기일|결제기일|어음\s*만기)", ln) and not re.search(
            r"(소멸시효|보존기간|유효기간|비밀유지)", ln
        ):
            for m_d in re.finditer(
                r"(?:수령|검수|납품|준공|세금계산서|청구|발행|만기)[^0-9\n]{0,24}?(\d{2,3})\s*일|(?:지급기일|결제기일|어음\s*만기)\s*[:：]?\s*(\d{2,3})\s*일",
                ln,
            ):
                d_val = int(m_d.group(1) or m_d.group(2))
                if d_val > 60:
                    _add_finding(
                        "SUBCONTRACT_PAYMENT_OVER_60D",
                        "CRITICAL",
                        32,
                        "하도급법 제13조 제1항·제8항",
                        f"대금 지급기일 {d_val}일 약정 — 법정 상한(60일) 초과 구간에 공정위 고시 연 15.5% 지연이자 강행 발생",
                        ln,
                    )
                    break

        # R2. Subcontract delay interest < 15.5% p.a. or waived (`하도급법 제13조 제8항`)
        if re.search(r"(지연이자|연체이자|지연배상금)", ln):
            if re.search(r"(지연이자|연체이자)[^.\n]{0,22}(없음|면제|청구하지|부과하지|지급하지|0\s*%)", ln):
                _add_finding(
                    "SUBCONTRACT_DELAY_INTEREST_WAIVED",
                    "HIGH",
                    24,
                    "하도급법 제13조 제8항",
                    "대금 지급 지연이자 면제·배제 특약 — 하도급법 적격 거래 시 강행규정 위반(연 15.5% 청구 가능)",
                    ln,
                )
            else:
                m_di = re.search(r"(?:지연이자율?|연체이자율?)[^0-9\n]{0,18}(?:연\s*)?(\d+(?:\.\d+)?)\s*%", ln)
                if m_di and "일 " not in ln[max(0, m_di.start() - 6) : m_di.end()]:
                    di_val = float(m_di.group(1))
                    if 0.0 < di_val < 15.5:
                        _add_finding(
                            "SUBCONTRACT_DELAY_INTEREST_UNDER_15_5",
                            "HIGH",
                            20,
                            "하도급법 제13조 제8항",
                            f"지연이자율 연 {di_val:g}% 약정 — 하도급법 적용 거래 시 공정위 고시 이율(연 15.5%) 대비 과소 책정",
                            ln,
                        )

        # R3. Subcontract inspection > 10 days or indefinite hold (`하도급법 제9조 제2항`)
        if re.search(r"(검수|검사|인수검사)", ln):
            if re.search(r"(검수|승인)\s*완료\s*시까지\s*(무기한|잔금\s*지급을?\s*유예|대금.*유예)|검수\s*확인서\s*미발급\s*시\s*청구\s*불가", ln):
                _add_finding(
                    "SUBCONTRACT_INDEFINITE_INSPECTION_HOLD",
                    "CRITICAL",
                    28,
                    "하도급법 제9조 제2항 · 민법 제150조",
                    "발주처 승인·검수 완료 시까지 무기한 대금 유예 독소조항 (납품 통지 후 10일 경과 시 합격 간주)",
                    ln,
                )
            else:
                m_ins = re.search(r"(?:검수|검사|인수검사)\s*(?:기한|기간|완료기한|통지기한)?[^0-9\n]{0,18}?(\d{2,3})\s*일", ln)
                if m_ins:
                    ins_days = int(m_ins.group(1))
                    if ins_days > 10:
                        _add_finding(
                            "SUBCONTRACT_INSPECTION_OVER_10D",
                            "HIGH",
                            20,
                            "하도급법 제9조 제2항",
                            f"검수 기간 {ins_days}일 설정 — 법정 10일 간주검수 기한 초과 (정당한 사유 없는 지연 무효)",
                            ln,
                        )

        # R4. Excessive Liquidated Damages (`민법 제398조 제2항`) & Punitive `위약벌`
        if re.search(r"(지체상금|지체배상금)", ln):
            m_daily = re.search(r"(?:일|1일|매\s*1일|하루)\s*(?:당\s*)?(\d+(?:\.\d+)?)\s*%", ln)
            m_permil = re.search(r"1,?000\s*분의\s*(\d+(?:\.\d+)?)", ln)
            daily_pct = float(m_daily.group(1)) if m_daily else (float(m_permil.group(1)) / 10.0 if m_permil else 0.0)
            if daily_pct >= 0.25:
                sev = "CRITICAL" if daily_pct >= 0.30 else "HIGH"
                pts = 28 if daily_pct >= 0.30 else 20
                _add_finding(
                    "EXCESSIVE_DAILY_LIQUIDATED_DAMAGES",
                    sev,
                    pts,
                    "민법 제398조 제2항 · 국가계약법 시행령 제74조",
                    f"과다 지체상금률 일 {daily_pct:g}% (연 환산 {daily_pct * 365.0:.1f}%, 표준 0.075%~0.15%/일 대비 과중)",
                    ln,
                )
            if re.search(r"(상한\s*없음|한도\s*없음|무제한)", ln):
                _add_finding(
                    "UNCAPPED_LIQUIDATED_DAMAGES",
                    "CRITICAL",
                    28,
                    "민법 제398조 제2항",
                    "지체상금 총액 상한선 미설정(무제한) 독소조항 — 계약금액의 10%~15% 이내 캡(Cap) 명시 필요",
                    ln,
                )
            else:
                m_cap = re.search(r"상한(?:선|액|한도)?[^0-9%\n]{0,16}(\d+(?:\.\d+)?)\s*%", ln)
                if m_cap and float(m_cap.group(1)) >= 20.0:
                    cap_v = float(m_cap.group(1))
                    _add_finding(
                        "HIGH_LIQUIDATED_DAMAGES_CAP",
                        "HIGH",
                        18,
                        "민법 제398조 제2항",
                        f"지체상금 총 상한선 {cap_v:g}% 과다 약정 (실무 표준 10% 내외 권장)",
                        ln,
                    )

        if "위약벌" in ln and re.search(r"(\d{2,3}\s*%|최소\s*\d+\s*억|손해배상과?\s*별도)", ln):
            _add_finding(
                "PUNITIVE_PENALTY_SEPARATE_FROM_DAMAGES",
                "CRITICAL",
                28,
                "민법 제103조 · 제398조 (위약벌 감액 제한 법리)",
                "손해배상예정과 별도 부과되는 징벌적 '위약벌' 조항 — 법원의 직권 감액(제398조)이 제한되어 치명적 배상 노출",
                ln,
            )

        # R5. Commercial Lease illegal waiver or goodwill exclusion zone (`상임법 제10조·제10조의4·제10조의5·제15조`)
        if re.search(r"(권리금|계약갱신요구권|갱신요구권)", ln) and re.search(
            r"(포기|인정하지\s*아니|청구하지\s*아니|주장할\s*수\s*없|일체\s*없음|배제)", ln
        ):
            _add_finding(
                "COMMERCIAL_LEASE_ILLEGAL_RIGHTS_WAIVER",
                "CRITICAL",
                32,
                "상가건물 임대차보호법 제10조 · 제10조의4 · 제15조",
                "권리금 회수기회 또는 10년 계약갱신요구권 사전 포기 특약 — 편면적 강행규정(제15조) 위반으로 당연 무효",
                ln,
            )
        if has_lease_context and re.search(
            r"(백화점|대형마트|복합쇼핑몰|대규모점포|전대차|전차인|국유재산|공유재산)", ln
        ):
            _add_finding(
                "COMMERCIAL_LEASE_GOODWILL_EXCLUSION_ZONE",
                "HIGH",
                24,
                "상가건물 임대차보호법 제10조의5 · 대법원 2021다241473",
                "대규모점포·국공유재산 또는 전대차(전차인) 매장 — 법정 권리금 회수기회 보호가 원천 배제(0원)되는 사각지대",
                ln,
            )

        # R6. Unfair Terms (`약관규제법`) & Scope / IP / Warranty / Labor traps
        if re.search(r"(일방적으로\s*해지|임의로\s*해지할\s*수\s*있으며.*이의|민\s*[·ㆍ]?\s*형사상\s*일체의?\s*이의|부제소)", ln):
            _add_finding(
                "UNILATERAL_TERMINATION_OR_LAWSUIT_WAIVER",
                "CRITICAL",
                26,
                "약관규제법 제9조 · 제14조 (해지권 제한 및 소제기 금지 무효)",
                "발주처 일방 임의해지 면책 또는 민·형사상 부제소(소송 포기) 불공정 독소조항",
                ln,
            )
        if re.search(r"(무상으로?\s*추가\s*(?:개발|과업|공급|지원)|과업지시서\s*외.*무상)", ln):
            _add_finding(
                "UNPAID_SCOPE_CREEP_CLAUSE",
                "HIGH",
                22,
                "하도급법 제4조 · 제12조의3 · 소프트웨어 진흥법 제50조(과업심의위)",
                "과업지시서(SOW) 외 추가 요구사항 무상 수행 강제 부당특약 (공공 SW 사업은 과업심의위원회 심의·대가 조정 필수)",
                ln,
            )
        if re.search(r"(원시\s*코드|소스\s*코드|지식재산권\s*일체|특허권\s*일체).*?(무상\s*귀속|발주처에?\s*단독\s*귀속|전부\s*양도)", ln):
            _add_finding(
                "UNCOMPENSATED_FULL_IP_SEIZURE",
                "HIGH",
                22,
                "하도급법 제12조의3 · 용역계약일반조건 제56조 · 소프트웨어 진흥법 제59조",
                "배경기술·원시코드(Source Code) 및 지식재산권 일체의 발주처 무상 단독 귀속 독소조항 (SW 진흥법 제59조 산출물 활용 보장·공동소유 원칙 위반)",
                ln,
            )
        if re.search(r"3\.3\s*%.*?(출퇴근|근무시간|지휘\s*감독|전속\s*근무)|프리랜서.*?(09시|출근\s*의무|고정\s*석)", ln):
            _add_finding(
                "DISGUISED_FREELANCER_LABOR_RECLASSIFICATION",
                "HIGH",
                22,
                "근로기준법 제2조 · 퇴직급여법 제4조 · 파견법 제5조·제6조의2",
                "3.3% 사업소득 계약이나 출퇴근·지휘감독 명시 — 근로자성 인정 시 퇴직금·주휴수당·4대보험 3년 소급 및 불법파견 직접고용의무 위험",
                ln,
            )
        # R7. Public SW Excessive Defect Warranty > 1 year (`소프트웨어 진흥법 제60조 · 용역계약일반조건 제58조`)
        if has_sw_context:
            m_sw_war = re.search(
                r"하자\s*(?:담보|보수)(?:\s*책임)?\s*기간[^0-9\n]{0,18}(\d{1,2})\s*(년|개월)",
                ln,
            )
            if m_sw_war:
                w_num = int(m_sw_war.group(1))
                w_unit = m_sw_war.group(2)
                is_over_1y = (w_unit == "년" and w_num >= 2) or (w_unit == "개월" and w_num >= 24)
                if is_over_1y:
                    _add_finding(
                        "PUBLIC_SW_EXCESSIVE_WARRANTY_OVER_1Y",
                        "HIGH",
                        18,
                        "소프트웨어 진흥법 제60조 · 용역계약일반조건 제58조",
                        f"공공 SW 하자담보 기간 {w_num}{w_unit} 약정 — 법정 표준(검수·인도일로부터 1년) 초과, 신규 기능 추가는 유상 유지관리 대상",
                        ln,
                    )
        # R8. Public / Subcontract Price-Escalation (ESC) Blanket Exclusion (`국가계약법 제5조·제19조 · 시행령 제64조`)
        if re.search(
            r"물가\s*변동(?:\s*\(ESC\))?[^.\n]{0,36}(?:일체\s*배제|배제하며|조정[^\n.]{0,14}(?:배제|불가|없음|하지\s*아니))",
            ln,
            re.I,
        ):
            _add_finding(
                "PUBLIC_ESC_EXCLUSION_UNFAIR_CLAUSE",
                "HIGH",
                20,
                "국가계약법 제5조(부당특약)·제19조 · 시행령 제64조 (참조: 대법원 2012다74076 전합 · 2023나50434 확정)",
                "물가변동(ESC) 계약금액 조정 일체 배제 특약 — 원칙적 유효(2012다74076 전합)하더라도 발주처 귀책 지연·현저한 불공정 시 부당특약 무효 다툼 대상 (입찰 전 삭제 질의 필수)",
                ln,
            )

    # Whole-document Commercial Lease Converted Deposit (`환산보증금 = 보증금 + 월세×100`) calculation
    if re.search(r"(보증금|임대보증금)", raw_text) and re.search(r"(월세|월\s*차임|월\s*임대료)", raw_text):
        m_dep = re.search(
            r"(?:임대)?보증금\s*(?:금\s*)?[:：]?\s*(\d+(?:,\d{3})*(?:\.\d+)?\s*억(?:\s*원)?(?:\s*\d+(?:,\d{3})*(?:\.\d+)?\s*만(?:\s*원)?)?|\d+(?:,\d{3})*(?:\.\d+)?\s*만\s*원?|\d{1,3}(?:,\d{3})+\s*원?)",
            raw_text,
        )
        m_rent = re.search(
            r"(?:월세|월\s*차임|월\s*임대료)\s*(?:금\s*)?[:：]?\s*(\d+(?:,\d{3})*(?:\.\d+)?\s*만\s*원?|\d{1,3}(?:,\d{3})+\s*원?)",
            raw_text,
        )
        if m_dep and m_rent:
            dep_krw = _parse_korean_amount_to_krw(m_dep.group(1))
            rent_krw = _parse_korean_amount_to_krw(m_rent.group(1))
            if dep_krw is not None and rent_krw is not None and rent_krw > 0:
                conv_dep = dep_krw + (rent_krw * 100.0)
                if "서울" in raw_text:
                    reg_name, cap_krw = "서울특별시", 900_000_000.0
                elif re.search(r"(부산|과밀억제|성남|분당|수원|고양|과천|부천|안양|의정부|하남)", raw_text):
                    reg_name, cap_krw = "과밀억제권역·부산", 690_000_000.0
                elif re.search(r"(인천|대구|광주|대전|울산|광역시|세종|용인|화성|김포|안산|파주)", raw_text):
                    reg_name, cap_krw = "광역시·세종·용인·화성·김포", 540_000_000.0
                else:
                    reg_name, cap_krw = "기타 권역", 370_000_000.0

                if conv_dep > cap_krw:
                    _add_finding(
                        "COMMERCIAL_LEASE_OVER_DEPOSIT_CAP",
                        "HIGH",
                        26,
                        "상가건물 임대차보호법 제2조 · 제11조",
                        (
                            f"환산보증금 {conv_dep / 100_000_000.0:.2f}억 원(보증금 {dep_krw:,.0f}원 + 월세 {rent_krw:,.0f}원×100)이 "
                            f"{reg_name} 기준({cap_krw / 100_000_000.0:g}억 원)을 초과 — 연 5% 임대료 인상 상한 및 우선변제권 배제 주의 "
                            f"(단, 10년 갱신·권리금 보호는 유지)"
                        ),
                        f"{m_dep.group(0)} / {m_rent.group(0)}",
                    )

    findings.sort(key=lambda f: (-int(f["points"]), str(f["rule_id"])))  # type: ignore[arg-type]
    raw_score = sum(int(f["points"]) for f in findings)  # type: ignore[arg-type]
    risk_score = min(100, raw_score)
    has_crit = any(f.get("severity") == "CRITICAL" for f in findings)

    if risk_score >= 55 or (has_crit and risk_score >= 28):
        risk_grade = "CRITICAL"
    elif risk_score >= 20:
        risk_grade = "HIGH"
    elif risk_score > 0:
        risk_grade = "CAUTION"
    else:
        risk_grade = "SAFE"

    citations: List[str] = []
    for f in findings:
        cref = str(f.get("statute_ref") or "")
        if cref and cref not in citations:
            citations.append(cref)

    return {
        "doc_id": doc_id,
        "title": title,
        "risk_score": risk_score,
        "risk_grade": risk_grade,
        "findings_count": len(findings),
        "top_statutory_citations": citations[:4],
        "findings": findings,
    }

_CONTRACT_DATE_TOKEN_RE = re.compile(
    r"(?:(?P<ky>\d{4})\s*년\s*(?P<km>\d{1,2})\s*월\s*(?P<kd>\d{1,2})\s*일)"
    r"|(?:(?<!\d)(?P<iy>\d{4})\s*[-./]\s*(?P<im>\d{1,2})\s*[-./]\s*(?P<id>\d{1,2})(?!\d)\.?)"
)

_DEADLINE_TYPE_LABELS: Dict[str, str] = {
    "DELIVERY_COMPLETION": "납품·인도·준공기일",
    "SUBCONTRACT_INSPECTION_10D": "하도급 10일 간주검수 기한",
    "PUBLIC_INSPECTION_14D": "공공 14일 법정 검사기한",
    "INSPECTION_DEADLINE": "약정 검수기한",
    "CONTRACTUAL_PAYMENT_DUE": "약정 대금지급기한",
    "PAYMENT_DUE_DATE": "약정 대금지급일",
    "PUBLIC_PAYMENT_5BD": "공공 5영업일 대가지급 기한",
    "SUBCONTRACT_PAYMENT_60D": "하도급 60일 법정 지급상한",
    "LEASE_RENEWAL_NOTICE_DEADLINE": "상가 갱신·조건변경 통지마감",
    "RENEWAL_NOTICE_DEADLINE": "자동연장·해지 사전통지 마감",
    "CONTRACT_EXPIRY": "계약·유지보수 만료일",
    "WARRANTY_EXPIRY": "하자담보·무상보증 만료일",
}


def _add_korean_business_days(start_dt: datetime.date, business_days: int) -> datetime.date:
    """Adds N business days skipping Saturday (5) and Sunday (6) per State Contracts Act Decree Art. 58(6)."""
    cur = start_dt
    rem = max(0, int(business_days))
    while rem > 0:
        cur += datetime.timedelta(days=1)
        if cur.weekday() < 5:
            rem -= 1
    return cur


def _shift_calendar_months(dt: datetime.date, delta_months: int) -> datetime.date:
    total_m = (dt.year * 12 + (dt.month - 1)) + int(delta_months)
    ny, nm0 = divmod(total_m, 12)
    nm = nm0 + 1
    nd = min(dt.day, calendar.monthrange(ny, nm)[1])
    return datetime.date(ny, nm, nd)


def _safe_make_contract_date(y: int, m: int, d: int) -> Optional[datetime.date]:
    if not (2000 <= y <= 2099 and 1 <= m <= 12 and 1 <= d <= 31):
        return None
    try:
        return datetime.date(y, m, d)
    except ValueError:
        return None


def _parse_reference_date_iso(raw_ref: Optional[object]) -> datetime.date:
    if isinstance(raw_ref, datetime.date) and not isinstance(raw_ref, datetime.datetime):
        return raw_ref
    s = str(raw_ref or "").strip()
    if s:
        m = _CONTRACT_DATE_TOKEN_RE.search(s)
        if m:
            y = int(m.group("ky") or m.group("iy"))
            mo = int(m.group("km") or m.group("im"))
            da = int(m.group("kd") or m.group("id"))
            dt = _safe_make_contract_date(y, mo, da)
            if dt is not None:
                return dt
        raise ValueError(f"유효하지 않은 기준일 형식입니다('{s}'). YYYY-MM-DD 형식을 사용하세요.")
    return datetime.date.today()


def _classify_deadline_urgency(d_day: int) -> Tuple[str, str]:
    if d_day < 0:
        return "OVERDUE", f"D+{abs(d_day)}"
    if d_day == 0:
        return "IMMINENT_7D", "D-Day"
    if d_day <= 7:
        return "IMMINENT_7D", f"D-{d_day}"
    if d_day <= 30:
        return "UPCOMING_30D", f"D-{d_day}"
    if d_day <= 90:
        return "WATCH_90D", f"D-{d_day}"
    return "SCHEDULED", f"D-{d_day}"


def extract_document_contract_deadlines(
    doc_id: str,
    title: str,
    content: str,
    reference_date: Optional[datetime.date] = None,
) -> Dict[str, object]:
    """
    Stage 21 pure-Python deterministic contract & statutory deadline extractor:
    1) Extracts explicit delivery, inspection, payment, expiry, and warranty dates
       across Korean/ISO date strings and Excel 1900 serial date cells (ignoring start/signing dates),
    2) Derives mandatory statutory deadlines:
       - `하도급법 제9조` 10-day inspection deeming deadline (`D_delivery + 10d`),
       - `하도급법 제13조` 60-day payment ceiling (`D_delivery + 60d`, flagging >60d violations),
       - `상가건물 임대차보호법 제10조·제10조의4` 6m~1m renewal notice cutoff (`D_expiry - 1m`),
       - Contractual prior termination / auto-renewal notice cutoff (`D_expiry - N days/months`).
    """
    ref_dt = reference_date or datetime.date.today()
    clean_text = re.sub(r"\[FTS_INDEX_BAG\][\s\S]*$", "", str(content or "")).strip()
    lines = [ln.strip() for ln in clean_text.splitlines() if ln.strip()]

    events: List[Dict[str, object]] = []
    seen_keys: set = set()
    delivery_anchors: List[Tuple[datetime.date, str, str]] = []
    expiry_anchors: List[Tuple[datetime.date, str]] = []

    def _add_event(
        event_type: str,
        deadline_dt: datetime.date,
        statute_ref: str,
        summary: str,
        evidence: str,
        source_kind: str = "EXPLICIT",
        item_label: str = "",
        is_statutory_violation_alert: bool = False,
        window_start_date: str = "",
    ) -> None:
        dedup_k = (doc_id, event_type, deadline_dt.isoformat(), item_label)
        if dedup_k in seen_keys:
            return
        seen_keys.add(dedup_k)
        d_day = (deadline_dt - ref_dt).days
        urg_grade, d_label = _classify_deadline_urgency(d_day)
        ev_snip = re.sub(r"\s+", " ", evidence).strip()[:160]
        events.append(
            {
                "doc_id": doc_id,
                "doc_title": title,
                "event_type": event_type,
                "event_type_label": _DEADLINE_TYPE_LABELS.get(event_type, event_type),
                "deadline_date": deadline_dt.isoformat(),
                "window_start_date": window_start_date,
                "d_day": d_day,
                "d_day_label": d_label,
                "urgency_grade": urg_grade,
                "source_kind": source_kind,
                "statute_ref": statute_ref,
                "item_label": item_label,
                "is_statutory_violation_alert": is_statutory_violation_alert,
                "summary": summary,
                "evidence": ev_snip,
            }
        )

    range_pat = re.compile(
        r"(?P<d1>(?:\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일)|(?:\d{4}\s*[-./]\s*\d{1,2}\s*[-./]\s*\d{1,2}\.?))"
        r"\s*(?:부터\s*)?(?:~|∼|〜|–|—|\s-\s|부터)\s*"
        r"(?P<d2>(?:\d{4}\s*년\s*\d{1,2}\s*월\s*\d{1,2}\s*일)|(?:\d{4}\s*[-./]\s*\d{1,2}\s*[-./]\s*\d{1,2}\.?))"
        r"(?:\s*까지)?"
    )

    def _parse_single_tok(tok: str) -> Optional[datetime.date]:
        m_t = _CONTRACT_DATE_TOKEN_RE.search(tok)
        if not m_t:
            return None
        y = int(m_t.group("ky") or m_t.group("iy"))
        mo = int(m_t.group("km") or m_t.group("im"))
        da = int(m_t.group("kd") or m_t.group("id"))
        return _safe_make_contract_date(y, mo, da)

    for ln in lines:
        # 1. Structured pipe-delimited table row cards (`- [표#1 행 #2] 품목코드: ... | 납품예정일: ...`)
        if "|" in ln and ":" in ln:
            segs = [s.strip() for s in ln.split("|") if s.strip()]
            row_code, row_name = "", ""
            for sg in segs:
                if ":" not in sg:
                    continue
                k_raw, v_raw = sg.split(":", 1)
                k_clean = re.sub(r"^-\s*\[[^\]]+\]\s*", "", k_raw).strip()
                v_clean = v_raw.strip()
                if re.search(r"품목코드|모델명|코드|ID", k_clean, re.I) and not row_code:
                    row_code = v_clean[:32]
                elif re.search(r"품목명|장비명|설비명|항목명|품명", k_clean) and not row_name:
                    row_name = v_clean[:36]
            item_ctx = " ".join(x for x in (row_code, row_name) if x).strip()

            for sg in segs:
                if ":" not in sg:
                    continue
                k_raw, v_raw = sg.split(":", 1)
                k_clean = re.sub(r"^-\s*\[[^\]]+\]\s*", "", k_raw).strip()
                v_clean = v_raw.strip()
                if re.search(r"시작일|착수일|개시일|작성일|체결일|발행일|견적일", k_clean):
                    continue
                dt_cell = _parse_single_tok(v_clean)
                if dt_cell is None and re.fullmatch(r"\d{5}", v_clean):
                    serial_n = int(v_clean)
                    if 43831 <= serial_n <= 58439 and re.search(
                        r"납품|납기|인도|준공|만료|종료|지급|결제|검수|보증|기한|일자|예정일", k_clean
                    ):
                        dt_cell = datetime.date(1899, 12, 30) + datetime.timedelta(days=serial_n)
                if dt_cell is None:
                    continue

                prefix_lbl = f"[{item_ctx}] " if item_ctx else ""
                if re.search(r"납품|납기|인도|준공|설치완료|공급기한|이행기한|완수", k_clean):
                    _add_event(
                        "DELIVERY_COMPLETION",
                        dt_cell,
                        "계약 납품·준공기한",
                        f"{prefix_lbl}{k_clean}: {dt_cell.isoformat()}",
                        ln,
                        source_kind="EXPLICIT",
                        item_label=item_ctx,
                    )
                    delivery_anchors.append((dt_cell, item_ctx, ln))
                elif re.search(r"검수|검사", k_clean):
                    _add_event(
                        "INSPECTION_DEADLINE",
                        dt_cell,
                        "약정 검수기한",
                        f"{prefix_lbl}{k_clean}: {dt_cell.isoformat()}",
                        ln,
                        source_kind="EXPLICIT",
                        item_label=item_ctx,
                    )
                elif re.search(r"지급|결제|잔금|대금납부", k_clean):
                    _add_event(
                        "PAYMENT_DUE_DATE",
                        dt_cell,
                        "약정 대금지급일",
                        f"{prefix_lbl}{k_clean}: {dt_cell.isoformat()}",
                        ln,
                        source_kind="EXPLICIT",
                        item_label=item_ctx,
                    )
                elif re.search(r"하자|무상보증|보증만료", k_clean):
                    _add_event(
                        "WARRANTY_EXPIRY",
                        dt_cell,
                        "하자담보·보증 만료",
                        f"{prefix_lbl}{k_clean}: {dt_cell.isoformat()}",
                        ln,
                        source_kind="EXPLICIT",
                        item_label=item_ctx,
                    )
                elif re.search(r"만료|종료|유효기간", k_clean):
                    _add_event(
                        "CONTRACT_EXPIRY",
                        dt_cell,
                        "계약·유효기간 만료",
                        f"{prefix_lbl}{k_clean}: {dt_cell.isoformat()}",
                        ln,
                        source_kind="EXPLICIT",
                        item_label=item_ctx,
                    )
                    expiry_anchors.append((dt_cell, ln))
            continue

        # 2. Narrative clauses: first extract date ranges (`start ~ end`) so start date is never mistaken for a deadline
        consumed_spans: List[Tuple[int, int]] = []
        for m_rng in range_pat.finditer(ln):
            d1 = _parse_single_tok(m_rng.group("d1"))
            d2 = _parse_single_tok(m_rng.group("d2"))
            if d1 is not None and d2 is not None and d2 >= d1:
                consumed_spans.append(m_rng.span())
                if re.search(r"하자|무상보증", ln[: m_rng.start() + 12]):
                    _add_event(
                        "WARRANTY_EXPIRY",
                        d2,
                        "하자담보·무상보증 기간 종료",
                        f"보증기간 만료일 ({d1.isoformat()} ~ {d2.isoformat()})",
                        ln,
                        source_kind="EXPLICIT",
                    )
                else:
                    _add_event(
                        "CONTRACT_EXPIRY",
                        d2,
                        "계약·유지보수·임대차 기간 만료",
                        f"계약기간 종료일 ({d1.isoformat()} ~ {d2.isoformat()})",
                        ln,
                        source_kind="EXPLICIT",
                    )
                    expiry_anchors.append((d2, ln))

        clause_m = re.match(r"^(?:-\s*)?(제\s*\d+\s*조(?:\([^)]+\))?|\[각주\s*#\d+\])", ln)
        clause_tag = f"{clause_m.group(1).strip()} " if clause_m else ""

        for m_dt in _CONTRACT_DATE_TOKEN_RE.finditer(ln):
            sp_s, sp_e = m_dt.span()
            if any(cs <= sp_s and sp_e <= ce for cs, ce in consumed_spans):
                continue
            y = int(m_dt.group("ky") or m_dt.group("iy"))
            mo = int(m_dt.group("km") or m_dt.group("im"))
            da = int(m_dt.group("kd") or m_dt.group("id"))
            dt_val = _safe_make_contract_date(y, mo, da)
            if dt_val is None:
                continue

            left_ctx = ln[max(0, sp_s - 42) : sp_s]
            right_ctx = ln[sp_e : min(len(ln), sp_e + 34)]
            near_ctx = left_ctx + " " + right_ctx

            # Skip contract signing / drafting / start dates
            if re.search(r"(?:체결일|작성일|발행일|견적일|개시일|착수일|시작일)\s*[:：]?\s*$", left_ctx):
                continue
            if re.search(r"^\s*(?:에\s*체결|작성함)\b", right_ctx):
                continue

            if re.search(r"통지\s*마감|통보\s*기한|갱신\s*통지", near_ctx):
                _add_event(
                    "RENEWAL_NOTICE_DEADLINE",
                    dt_val,
                    "계약 갱신·해지 사전통지 기한",
                    f"{clause_tag}사전통지 마감일: {dt_val.isoformat()}",
                    ln,
                    source_kind="EXPLICIT",
                )
            elif re.search(r"하자(?:보수|담보)|무상보증", near_ctx):
                _add_event(
                    "WARRANTY_EXPIRY",
                    dt_val,
                    "하자담보·무상보증 만료",
                    f"{clause_tag}하자담보·보증 만료일: {dt_val.isoformat()}",
                    ln,
                    source_kind="EXPLICIT",
                )
            elif re.search(r"만료|종료|까지\s*유효|유효기한", near_ctx):
                _add_event(
                    "CONTRACT_EXPIRY",
                    dt_val,
                    "계약·유효기간 만료",
                    f"{clause_tag}계약만료일: {dt_val.isoformat()}",
                    ln,
                    source_kind="EXPLICIT",
                )
                expiry_anchors.append((dt_val, ln))
            elif re.search(r"검수|검사\s*완료", near_ctx):
                _add_event(
                    "INSPECTION_DEADLINE",
                    dt_val,
                    "약정 검수기한",
                    f"{clause_tag}검수기한: {dt_val.isoformat()}",
                    ln,
                    source_kind="EXPLICIT",
                )
            elif re.search(r"대금|잔금|지급일|결제기일|결제일|완납", near_ctx):
                _add_event(
                    "PAYMENT_DUE_DATE",
                    dt_val,
                    "약정 대금지급일",
                    f"{clause_tag}대금지급일: {dt_val.isoformat()}",
                    ln,
                    source_kind="EXPLICIT",
                )
            elif re.search(r"납품|납기|인도|준공|설치\s*완료|이행\s*완료|완수|공급기한", near_ctx):
                _add_event(
                    "DELIVERY_COMPLETION",
                    dt_val,
                    "계약 납품·준공기한",
                    f"{clause_tag}납품·준공기일: {dt_val.isoformat()}",
                    ln,
                    source_kind="EXPLICIT",
                )
                delivery_anchors.append((dt_val, "", ln))

    # 3. Statutory & Clause-Derived Deadlines
    # 3a. Subcontract / Supply statutory 10-day inspection (`하도급법 제9조`) & 60-day payment (`하도급법 제13조`)
    if delivery_anchors:
        m_insp_days = re.search(
            r"(?:검수|검사)(?:\s*기한|\s*기간)?(?:(?!(?:\)|대금|잔금))[^0-9.\n]){0,20}(\d{1,3})\s*일",
            clean_text,
        )
        contract_insp_days = int(m_insp_days.group(1)) if m_insp_days else None
        indef_insp = bool(re.search(r"검수\s*완료\s*시까지\s*무기한|발주자\s*최종\s*승인\s*시까지", clean_text))

        m_pay_days = re.search(
            r"(?:하도급\s*대금|대금|잔금|지급기일|결제기일)(?:(?!(?:\)|검수|검사))[^0-9.\n]){0,28}(\d{1,3})\s*일",
            clean_text,
        )
        if not m_pay_days:
            m_pay_days = re.search(
                r"(?:목적물\s*수령|수령일|납품일|세금계산서)(?:(?!(?:검수|검사|하며|하고))[^0-9.\n]){0,20}(\d{1,3})\s*일\s*(?:이내|내|후)?[^.\n]{0,18}(?:지급|결제|현금|어음)",
                clean_text,
            )
        contract_pay_days = int(m_pay_days.group(1)) if m_pay_days else None

        # Deduplicate anchors by date (keep primary item label or summarize count)
        grouped_deliv: Dict[datetime.date, Tuple[List[str], str]] = {}
        for d_dt, i_lbl, ev_ln in delivery_anchors:
            if d_dt not in grouped_deliv:
                grouped_deliv[d_dt] = ([i_lbl] if i_lbl else [], ev_ln)
            elif i_lbl and i_lbl not in grouped_deliv[d_dt][0]:
                grouped_deliv[d_dt][0].append(i_lbl)

        for d_dt, (i_lbls, ev_ln) in sorted(grouped_deliv.items(), key=lambda kv: kv[0]):
            lbl_tag = ""
            if len(i_lbls) == 1:
                lbl_tag = f"[{i_lbls[0]}] "
            elif len(i_lbls) > 1:
                lbl_tag = f"[{i_lbls[0]} 외 {len(i_lbls) - 1}건] "

            insp_10_dt = d_dt + datetime.timedelta(days=10)
            insp_violation = indef_insp or (contract_insp_days is not None and contract_insp_days > 10)
            insp_note = ""
            if indef_insp:
                insp_note = " ⚠️[약정 무기한 검수유예 무효 주의 — 법정 10일 경과 시 합격 간주]"
            elif contract_insp_days is not None and contract_insp_days > 10:
                insp_note = f" ⚠️[약정 {contract_insp_days}일 > 법정 10일 초과 주의]"
            _add_event(
                "SUBCONTRACT_INSPECTION_10D",
                insp_10_dt,
                "하도급법 제9조 (10일 간주검수)",
                f"{lbl_tag}납품일({d_dt.isoformat()}) + 10일 법정 검수기한 (무통지 경과 시 합격 간주){insp_note}",
                ev_ln,
                source_kind="STATUTORY_DERIVED",
                item_label=i_lbls[0] if len(i_lbls) == 1 else "",
                is_statutory_violation_alert=insp_violation,
            )

            if contract_pay_days is not None and 0 < contract_pay_days < 60:
                cpay_dt = d_dt + datetime.timedelta(days=contract_pay_days)
                _add_event(
                    "CONTRACTUAL_PAYMENT_DUE",
                    cpay_dt,
                    f"계약 대금지급 조항 (수령 후 {contract_pay_days}일)",
                    f"{lbl_tag}납품일({d_dt.isoformat()}) + 약정 {contract_pay_days}일 대금지급기한",
                    ev_ln,
                    source_kind="CLAUSE_DERIVED",
                    item_label=i_lbls[0] if len(i_lbls) == 1 else "",
                )

            pay_60_dt = d_dt + datetime.timedelta(days=60)
            pay_violation = contract_pay_days is not None and contract_pay_days > 60
            pay_note = (
                f" 🚨[약정 {contract_pay_days}일 > 법정 60일 초과 위반 — 익일부터 연 15.5% 지연이자 가산]"
                if pay_violation
                else " (초과 시 연 15.5% 지연이자 발생)"
            )
            _add_event(
                "SUBCONTRACT_PAYMENT_60D",
                pay_60_dt,
                "하도급법 제13조 (60일 지급상한 · 연 15.5%)",
                f"{lbl_tag}납품일({d_dt.isoformat()}) + 60일 법정 대금지급 상한{pay_note}",
                ev_ln,
                source_kind="STATUTORY_DERIVED",
                item_label=i_lbls[0] if len(i_lbls) == 1 else "",
                is_statutory_violation_alert=pay_violation,
            )

            # 3a-pub. Public Procurement milestones (`국가계약법 시행령 제55조 14일 검사 · 제58조 청구 후 5영업일 지급`)
            if re.search(
                r"(국가계약법|지방계약법|용역계약일반조건|조달청|제안요청서|\bRFP\b|과업심의위원회|공공\s*조달|국정원|N2SF)",
                clean_text,
                re.I,
            ):
                pub_insp_14_dt = d_dt + datetime.timedelta(days=14)
                pub_insp_violation = indef_insp or (
                    contract_insp_days is not None and contract_insp_days > 14
                )
                pub_insp_note = (
                    f" ⚠️[약정 {contract_insp_days}일 > 공공 법정 14일 초과 주의]"
                    if (contract_insp_days is not None and contract_insp_days > 14)
                    else ""
                )
                _add_event(
                    "PUBLIC_INSPECTION_14D",
                    pub_insp_14_dt,
                    "국가계약법 시행령 제55조 (14일 검사)",
                    f"{lbl_tag}이행완료 통지({d_dt.isoformat()}) + 14일 공공 법정 검사 완료기한{pub_insp_note}",
                    ev_ln,
                    source_kind="STATUTORY_DERIVED",
                    item_label=i_lbls[0] if len(i_lbls) == 1 else "",
                    is_statutory_violation_alert=pub_insp_violation,
                )
                pub_pay_5bd_dt = _add_korean_business_days(pub_insp_14_dt, 5)
                _add_event(
                    "PUBLIC_PAYMENT_5BD",
                    pub_pay_5bd_dt,
                    "국가계약법 시행령 제58조 (청구 후 5영업일 지급·토·공휴일 제외)",
                    f"{lbl_tag}공공 검사완료({pub_insp_14_dt.isoformat()}) 후 청구일 기준 5영업일 대가지급 기한 (토·일 제외 산출, 법정공휴일 해당 시 순연)",
                    ev_ln,
                    source_kind="STATUTORY_DERIVED",
                    item_label=i_lbls[0] if len(i_lbls) == 1 else "",
                )

    # 3b. Commercial lease renewal window (`상임법 제10조·제10조의4`: E - 6m .. E - 1m) & contractual prior notice
    if expiry_anchors:
        is_lease = bool(re.search(r"임대차|임차인|보증금|월세|차임|상가|권리금", clean_text))
        m_prior = re.search(
            r"(?:만료|종료)(?:일)?(?:\s*로부터)?\s*(\d{1,3})\s*(개월|일)\s*전[^.\n]{0,48}(?:서면|통지|통보|해지|연장|갱신)",
            clean_text,
        )
        seen_exp = set()
        for exp_dt, exp_ln in expiry_anchors:
            if exp_dt in seen_exp:
                continue
            seen_exp.add(exp_dt)
            lease_cutoff_dt: Optional[datetime.date] = None
            if is_lease:
                open_6m = _shift_calendar_months(exp_dt, -6)
                close_1m = _shift_calendar_months(exp_dt, -1)
                lease_cutoff_dt = close_1m
                _add_event(
                    "LEASE_RENEWAL_NOTICE_DEADLINE",
                    close_1m,
                    "상가임대차법 제10조·제10조의4 (만료 6~1개월 전)",
                    f"상가 계약갱신요구·조건변경 통지 법정 마감일 (통지창: {open_6m.isoformat()} ~ {close_1m.isoformat()}, 만료일 {exp_dt.isoformat()})",
                    exp_ln,
                    source_kind="STATUTORY_DERIVED",
                    window_start_date=open_6m.isoformat(),
                )
            if m_prior:
                p_num = int(m_prior.group(1))
                p_unit = m_prior.group(2)
                prior_dt = (
                    _shift_calendar_months(exp_dt, -p_num)
                    if p_unit == "개월"
                    else (exp_dt - datetime.timedelta(days=p_num))
                )
                if lease_cutoff_dt != prior_dt:
                    _add_event(
                        "RENEWAL_NOTICE_DEADLINE",
                        prior_dt,
                        f"자동연장·해지 사전통지 특약 (만료 {p_num}{p_unit} 전)",
                        f"만료 {p_num}{p_unit} 전 서면 해지·조건변경 통지 마감일 (만료일 {exp_dt.isoformat()})",
                        m_prior.group(0),
                        source_kind="CLAUSE_DERIVED",
                    )

    # 3c. Warranty period offset (`하자보수/담보책임 기간 N년/N개월`) if not already explicit
    if not any(e["event_type"] == "WARRANTY_EXPIRY" for e in events):
        m_war = re.search(r"하자(?:보수|담보)(?:책임)?(?:\s*보증)?\s*기간[^0-9\n]{0,20}(\d{1,2})\s*(년|개월)", clean_text)
        base_anchor = (
            max(dt for dt, _, _ in delivery_anchors)
            if delivery_anchors
            else (max(dt for dt, _ in expiry_anchors) if expiry_anchors else None)
        )
        if m_war and base_anchor is not None:
            w_num = int(m_war.group(1))
            w_months = w_num * 12 if m_war.group(2) == "년" else w_num
            w_dt = _shift_calendar_months(base_anchor, w_months)
            _add_event(
                "WARRANTY_EXPIRY",
                w_dt,
                f"하자담보책임 약정 ({w_num}{m_war.group(2)})",
                f"기준일({base_anchor.isoformat()}) + {w_num}{m_war.group(2)} 하자담보 만료일",
                m_war.group(0),
                source_kind="CLAUSE_DERIVED",
            )

    events.sort(
        key=lambda e: (
            0 if int(e["d_day"]) >= -90 else 1,  # type: ignore[arg-type]
            str(e["deadline_date"]) if int(e["d_day"]) >= -90 else f"{999999 - abs(int(e['d_day'])):06d}",  # type: ignore[arg-type]
            0 if e["is_statutory_violation_alert"] else 1,
            str(e["event_type"]),
        )
    )
    nearest_ev = events[0] if events else None
    return {
        "doc_id": doc_id,
        "title": title,
        "events_count": len(events),
        "overdue_count": sum(1 for e in events if e["urgency_grade"] == "OVERDUE"),
        "imminent_7d_count": sum(1 for e in events if e["urgency_grade"] == "IMMINENT_7D"),
        "upcoming_30d_count": sum(1 for e in events if e["urgency_grade"] == "UPCOMING_30D"),
        "nearest_deadline_date": nearest_ev["deadline_date"] if nearest_ev else None,
        "nearest_d_day_label": nearest_ev["d_day_label"] if nearest_ev else None,
        "events": events,
    }


def _escape_rfc5545_text(val: str) -> str:
    clean = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(val or ""))
    clean = clean.replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
    clean = clean.replace("\r\n", "\\n").replace("\r", "\\n").replace("\n", "\\n")
    return clean


def _fold_rfc5545_line_utf8(line: str, limit_octets: int = 75) -> str:
    """
    RFC 5545 Section 3.1 compliant UTF-8 octet line folder:
    Wraps lines at `<= 75` UTF-8 bytes using CRLF + single SPACE (`\\r\\n `),
    never splitting a multi-byte Korean UTF-8 character across boundaries.
    """
    raw_b = line.encode("utf-8")
    if len(raw_b) <= limit_octets:
        return line
    segments: List[str] = []
    cur_chars: List[str] = []
    cur_bytes = 0
    budget = limit_octets
    for ch in line:
        ch_len = len(ch.encode("utf-8"))
        if cur_chars and (cur_bytes + ch_len > budget):
            segments.append("".join(cur_chars))
            cur_chars = [ch]
            cur_bytes = ch_len
            budget = limit_octets - 1  # account for leading continuation SPACE octet
        else:
            cur_chars.append(ch)
            cur_bytes += ch_len
    if cur_chars:
        segments.append("".join(cur_chars))
    return "\r\n ".join(segments)


def export_contract_deadlines_ics_bytes(
    timeline_events: List[Dict[str, object]],
    reference_date_iso: str,
    audit_sha256: str,
) -> bytes:
    """
    Compiles Stage 21 timeline events into an offline-ready RFC 5545 `.ics` calendar binary
    with deterministic `UID`s, exclusive `DTEND;VALUE=DATE`, and `-P3D`/`-P1D` `VALARM` reminders.
    """
    ref_compact = re.sub(r"[^0-9]", "", reference_date_iso)[:8] or "20260101"
    dtstamp_str = f"{ref_compact}T000000Z"

    raw_lines: List[str] = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Sovereign AI Fortress//Stage 21 Contract Deadline Radar//KO",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH",
        "X-WR-CALNAME:Sovereign 계약·법정기한 레이더",
        "X-WR-TIMEZONE:Asia/Seoul",
        f"X-SOVEREIGN-AUDIT-SHA256:{audit_sha256}",
    ]

    for ev in timeline_events:
        d_iso = str(ev.get("deadline_date") or "")
        m_d = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", d_iso)
        if not m_d:
            continue
        start_dt = datetime.date(int(m_d.group(1)), int(m_d.group(2)), int(m_d.group(3)))
        end_dt = start_dt + datetime.timedelta(days=1)
        dtstart_s = start_dt.strftime("%Y%m%d")
        dtend_s = end_dt.strftime("%Y%m%d")

        doc_id = str(ev.get("doc_id") or "")
        doc_title = str(ev.get("doc_title") or doc_id)
        ev_type = str(ev.get("event_type") or "DEADLINE")
        ev_type_lbl = str(ev.get("event_type_label") or ev_type)
        statute_ref = str(ev.get("statute_ref") or "")
        summary_txt = str(ev.get("summary") or "")
        evidence_txt = str(ev.get("evidence") or "")
        d_day_lbl = str(ev.get("d_day_label") or "")
        urg = str(ev.get("urgency_grade") or "SCHEDULED")
        item_lbl = str(ev.get("item_label") or "")
        is_viol = bool(ev.get("is_statutory_violation_alert"))

        uid_seed = f"{doc_id}|{ev_type}|{d_iso}|{item_lbl}"
        uid_hex = hashlib.sha256(uid_seed.encode("utf-8")).hexdigest()[:24]
        prefix_flag = "🚨[법령주의] " if is_viol else ""
        cal_summary = f"{prefix_flag}[{ev_type_lbl}] {doc_title}"
        if item_lbl:
            cal_summary += f" ({item_lbl})"

        desc_body = (
            f"문서명: {doc_title} ({doc_id})\n"
            f"기한유형: {ev_type_lbl}\n"
            f"법정/계약근거: {statute_ref}\n"
            f"기준일({reference_date_iso}) 대비: {d_day_lbl}\n"
            f"상세내역: {summary_txt}\n"
            f"원문발췌: {evidence_txt}"
        )

        raw_lines.extend(
            [
                "BEGIN:VEVENT",
                f"UID:{uid_hex}@sovereign-fortress.local",
                f"DTSTAMP:{dtstamp_str}",
                f"DTSTART;VALUE=DATE:{dtstart_s}",
                f"DTEND;VALUE=DATE:{dtend_s}",
                f"SUMMARY:{_escape_rfc5545_text(cal_summary)}",
                f"CATEGORIES:{_escape_rfc5545_text(ev_type)},{_escape_rfc5545_text(urg)}",
                f"DESCRIPTION:{_escape_rfc5545_text(desc_body)}",
                "STATUS:CONFIRMED",
                "TRANSP:TRANSPARENT",
                "BEGIN:VALARM",
                "TRIGGER:-P3D",
                "ACTION:DISPLAY",
                f"DESCRIPTION:{_escape_rfc5545_text('[D-3 사전알림] ' + cal_summary)}",
                "END:VALARM",
                "BEGIN:VALARM",
                "TRIGGER:-P1D",
                "ACTION:DISPLAY",
                f"DESCRIPTION:{_escape_rfc5545_text('[D-1 마감임박] ' + cal_summary)}",
                "END:VALARM",
                "END:VEVENT",
            ]
        )

    raw_lines.append("END:VCALENDAR")
    folded_crlf = "\r\n".join(_fold_rfc5545_line_utf8(ln) for ln in raw_lines) + "\r\n"
    return folded_crlf.encode("utf-8")
