"""Stage 10 Deterministic Post-Generation Integrity Verifier & KRW 10x Zero-Drop Guard.

Catches out-of-bounds citations, ungrounded statutory articles, 10x comma/Korean-unit magnitude shifts
(e.g., 78,000,000 -> '78,000만 원' even when raw digits also appear), and rounding drift without external deps.
"""
from __future__ import annotations

import json
import re
import time
from typing import Any, Dict, List, Optional, Tuple

def _extract_explicit_korean_krw_amounts(query_text: str) -> List[float]:
    """Extracts explicit Korean KRW currency amounts (억 / 억 N만 / N천만 / N만) from a user query."""
    if not query_text:
        return []
    found: List[float] = []
    pat = re.compile(
        r"(?P<eok>\d+(?:,\d{3})*(?:\.\d+)?)\s*억(?:\s*원)?"
        r"(?:\s*(?P<eok_cheon>\d+(?:\.\d+)?)\s*천\s*만(?:\s*원)?|\s*(?P<eok_man>\d+(?:,\d{3})*(?:\.\d+)?)\s*만(?:\s*원)?)?"
        r"|(?P<cheon_man>\d+(?:\.\d+)?)\s*천\s*만(?:\s*원)?"
        r"|(?P<man>\d+(?:,\d{3})*(?:\.\d+)?)\s*만(?:\s*원)?"
    )
    for m in pat.finditer(query_text):
        val = 0.0
        if m.group("eok"):
            val = float(m.group("eok").replace(",", "")) * 100_000_000.0
            if m.group("eok_cheon"):
                val += float(m.group("eok_cheon")) * 10_000_000.0
            elif m.group("eok_man"):
                val += float(m.group("eok_man").replace(",", "")) * 10_000.0
        elif m.group("cheon_man"):
            val = float(m.group("cheon_man")) * 10_000_000.0
        elif m.group("man"):
            val = float(m.group("man").replace(",", "")) * 10_000.0
        if val > 0:
            found.append(val)
    return found


def _correct_krw_magnitude_shifts_from_query(
    raw_args: Dict[str, object], query_text: str
) -> Tuple[Dict[str, object], List[Dict[str, object]]]:
    """
    Deterministic 10x / 100x Zero-Drop Guard for small-model (e.g. 4B) L3 JSON autoformalization:
    When an explicit Korean currency amount appears in `query_text` (e.g. `보증금 6억 원` -> 600,000,000)
    and a `*_krw` argument emitted by the LLM is off by an exact power-of-10 shift (`60,000,000`),
    snaps the argument back to the exact unambiguous KRW amount from `query_text`.
    """
    q_amounts = _extract_explicit_korean_krw_amounts(query_text)
    if not q_amounts or not raw_args:
        return dict(raw_args), []

    fixed = dict(raw_args)
    corrections: List[Dict[str, object]] = []
    for k, v in list(fixed.items()):
        if not str(k).lower().endswith("_krw") or isinstance(v, bool) or not isinstance(v, (int, float)):
            continue
        fv = float(v)
        if fv <= 0:
            continue
        if any(abs(fv - qa) / max(1.0, qa) <= 0.01 for qa in q_amounts):
            continue
        shift_matches: List[float] = []
        for mult in (10.0, 100.0, 0.1, 0.01):
            cand = fv * mult
            for qa in q_amounts:
                if abs(cand - qa) / max(1.0, qa) <= 0.001:
                    if not any(abs(qa - prev) <= 1.0 for prev in shift_matches):
                        shift_matches.append(qa)
        if len(shift_matches) == 1:
            target_val = shift_matches[0]
            new_v: object = int(round(target_val)) if isinstance(v, int) or target_val == int(target_val) else target_val
            fixed[k] = new_v
            corrections.append({"field": k, "llm_extracted": v, "corrected_krw": new_v})
    return fixed, corrections

_CITATION_TAG_RE = re.compile(r"\[?\s*근거\s*자산\s*#\s*(\d+)\s*(?:\|[^\]]*)?\]?")
_STATUTE_ARTICLE_RE = re.compile(r"제\s*(\d+)\s*조(?:\s*의\s*(\d+))?")
_KOREAN_NUMBER_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9_#-])([+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?|[+-]?\d+(?:\.\d+)?)\s*(억\s*원|억|만\s*원|만|천\s*원|천|원|%|프로|일|개월|년|배|점)?"
)


def _extract_normalized_articles(text: str) -> List[str]:
    found: List[str] = []
    for main_no, sub_no in _STATUTE_ARTICLE_RE.findall(text or ""):
        art = f"제{int(main_no)}조" + (f"의{int(sub_no)}" if sub_no else "")
        if art not in found:
            found.append(art)
    return found


def _extract_numeric_mentions(text: str) -> List[Tuple[str, float, str]]:
    """
    Returns `(raw_display, scaled_float_value, unit_str)` from Korean/English prose,
    handling comma separators and Korean unit multipliers (`억`, `만`, `천`).
     Strips `[근거 자산 #k]` and `제N조` first so structural indices aren't mistaken for amounts.
    """
    cleaned = _CITATION_TAG_RE.sub(" ", text or "")
    cleaned = _STATUTE_ARTICLE_RE.sub(" ", cleaned)
    # Normalize negative currency notation like '-$105,742.5' / '-₩50,000' so unary minus stays attached to digits.
    cleaned = re.sub(r"([\-−])\s*([$₩€£])\s*(\d)", r"\2-\3", cleaned)
    # Also handle compound Korean currency like '1억 8,000만' or '-10억 5,000만 원' -> 180,000,000
    # Mask matched spans out of `cleaned` so component tokens ('10억', '5,000만') aren't re-emitted as orphan values.
    compound_re = re.compile(r"(-?\d+(?:\.\d+)?)\s*억\s*(\d{1,4}(?:,\d{3})*)\s*만(?:\s*원)?")
    mentions: List[Tuple[str, float, str]] = []
    for m_comp in compound_re.finditer(cleaned):
        raw_eok = float(m_comp.group(1))
        sign = -1.0 if raw_eok < 0.0 else 1.0
        v_eok = abs(raw_eok) * 100_000_000.0
        v_man = float(m_comp.group(2).replace(",", "")) * 10_000.0
        mentions.append((m_comp.group(0).strip(), sign * (v_eok + v_man), "원"))
    cleaned = compound_re.sub(" ", cleaned)

    for m in _KOREAN_NUMBER_TOKEN_RE.finditer(cleaned):
        num_s = m.group(1).replace(",", "")
        unit_s = (m.group(2) or "").replace(" ", "")
        try:
            val = float(num_s)
        except ValueError:
            continue
        scaled = val
        if unit_s in ("억", "억원"):
            scaled = val * 100_000_000.0
        elif unit_s in ("만", "만원"):
            scaled = val * 10_000.0
        elif unit_s in ("천", "천원") and abs(val) < 1000:
            scaled = val * 1_000.0
        mentions.append((m.group(0).strip(), scaled, unit_s))
    return mentions


def _flatten_l3_numeric_outputs(obj: object, prefix: str = "") -> List[Tuple[str, float]]:
    items: List[Tuple[str, float]] = []
    if isinstance(obj, bool) or obj is None:
        return items
    if isinstance(obj, (int, float)):
        fval = float(obj)
        low_p = prefix.lower()
        # Keep non-zero values; skip trivial 1.0 unless meaningful metric suffix
        if abs(fval) > 0.0 and (
            abs(fval) != 1.0
            or any(k in low_p for k in ("rate", "dscr", "ratio", "score", "years", "months", "days", "krw", "pct", "count"))
        ):
            items.append((prefix or "value", fval))
        return items
    if isinstance(obj, dict):
        for k, v in obj.items():
            sub_p = f"{prefix}.{k}" if prefix else str(k)
            items.extend(_flatten_l3_numeric_outputs(v, sub_p))
    elif isinstance(obj, (list, tuple)):
        for idx, v in enumerate(obj[:10]):
            sub_p = f"{prefix}[{idx}]"
            items.extend(_flatten_l3_numeric_outputs(v, sub_p))
    return items


def _numbers_match(a: float, b: float, rel_tol: float = 1.5e-4, abs_tol: float = 0.015) -> bool:
    diff = abs(a - b)
    if diff <= abs_tol:
        return True
    denom = max(abs(a), abs(b), 1.0)
    return (diff / denom) <= rel_tol


def verify_generated_answer_integrity(
    answer_text: str,
    query_text: str = "",
    top_hits: Optional[List[Dict[str, object]]] = None,
    l3_runs: Optional[List[Dict[str, object]]] = None,
    table_scalars: Optional[List[float]] = None,
    deleted_draft_numbers: Optional[List[float]] = None,
) -> Dict[str, object]:
    """
    Stage-10 Deterministic Post-Generation Output Verifier:
      1) Citation index bounds (`[근거 자산 #k]` must satisfy `1 <= k <= len(top_hits)`).
      2) Statute article grounding (`제N조` / `제N조의M` checked against retrieved docs/query/L3 when legal grounding is active).
      3) L3 Python output preservation (detects rounded/corrupted L3 numbers & complete omission of L3 numbers).
    """
    t0 = time.perf_counter()
    clean_ans = re.sub(r"<think>[\s\S]*?</think>", "", answer_text or "", flags=re.I).strip()
    hits_list = list(top_hits or [])
    runs_list = [r for r in (l3_runs or []) if isinstance(r, dict) and "result" in r]

    violations: List[str] = []

    # 1. Citation Index Bounds Check
    cited_indices = sorted({int(x) for x in _CITATION_TAG_RE.findall(clean_ans)})
    max_hit_idx = len(hits_list)
    invalid_indices = [idx for idx in cited_indices if idx < 1 or idx > max_hit_idx]
    if invalid_indices:
        violations.append(
            f"존재하지 않는 근거 자산 번호 인용 감지: {[f'#{i}' for i in invalid_indices]} (제공된 근거 자산 수: {max_hit_idx}건)"
        )

    # 2. Statute Article Hallucination Check
    cited_articles = _extract_normalized_articles(clean_ans)
    grounding_corpus_parts: List[str] = [query_text or ""]
    has_statute_doc = False
    for h in hits_list:
        tier_s = str(h.get("tier", ""))
        did_s = str(h.get("doc_id", ""))
        if "STATUTE" in tier_s or "STATUTE" in did_s:
            has_statute_doc = True
        grounding_corpus_parts.append(str(h.get("title", "")))
        grounding_corpus_parts.append(str(h.get("digest", "")))
        grounding_corpus_parts.append(str(h.get("content", "")))
    for r in runs_list:
        grounding_corpus_parts.append(str(r.get("title", "")))
        grounding_corpus_parts.append(json.dumps(r.get("result", {}), ensure_ascii=False))

    allowed_articles = set(_extract_normalized_articles("\n".join(grounding_corpus_parts)))
    strict_article_check = has_statute_doc or len(allowed_articles) > 0
    verified_articles = [a for a in cited_articles if a in allowed_articles]
    unverified_articles = [a for a in cited_articles if a not in allowed_articles] if strict_article_check else []
    if unverified_articles:
        violations.append(
            f"제공된 근거 원문에 없는 법령 조문 생성 감지: {unverified_articles} (허용 원문 조문: {sorted(allowed_articles)})"
        )

    # 3. L3 Deterministic Numeric Preservation Check
    auth_scalars: List[Tuple[str, float]] = []
    context_known_vals: List[float] = [v for _, v, _ in _extract_numeric_mentions("\n".join(grounding_corpus_parts))]
    for r in runs_list:
        fn_name = str(r.get("func", "l3"))
        for arg_k, v_arg in _flatten_l3_numeric_outputs(r.get("resolved_args", {}), f"{fn_name}.args"):
            context_known_vals.append(v_arg)
            if 0.0 < abs(v_arg) < 1.0:
                context_known_vals.append(v_arg * 100.0)
            if "monthly_rent" in arg_k.lower() or "rent_krw" in arg_k.lower():
                context_known_vals.append(v_arg * 100.0)
                context_known_vals.append(v_arg * 12.0)
        for fpath, fval in _flatten_l3_numeric_outputs(r.get("result", {}), fn_name):
            auth_scalars.append((fpath, fval))

    ans_mentions = _extract_numeric_mentions(clean_ans)
    ans_vals = [v for _, v, _ in ans_mentions]

    verified_l3_fields: List[Dict[str, object]] = []
    unmatched_auth_scalars: List[Tuple[str, float]] = []
    for fpath, fval in auth_scalars:
        candidates = [fval]
        if 0.0 < abs(fval) < 1.0 and any(k in fpath.lower() for k in ("rate", "ratio", "pct", "prob", "share", "margin")):
            candidates.append(fval * 100.0)
        matched = any(_numbers_match(av, cv) for av in ans_vals for cv in candidates)
        if matched:
            verified_l3_fields.append({"field": fpath, "value": fval})
        else:
            unmatched_auth_scalars.append((fpath, fval))

    corrupted_numbers: List[Dict[str, object]] = []
    # Seam #2B: Also extract authoritative document/table scalars when l3_runs is empty (or table_scalars provided)
    doc_auth_scalars: List[Tuple[str, float]] = []
    if table_scalars:
        for i_ts, ts_v in enumerate(table_scalars):
            doc_auth_scalars.append((f"table_scalar[{i_ts}]", float(ts_v)))
    if not runs_list:
        seen_doc_vals: List[float] = [v for _, v in doc_auth_scalars]
        for h_idx, h in enumerate(hits_list, 1):
            h_text = "\n".join([str(h.get("title", "")), str(h.get("digest", "")), str(h.get("content", ""))])
            for raw_d, dval, dunit in _extract_numeric_mentions(h_text):
                if dunit == "년" and 1900.0 <= dval <= 2100.0:
                    continue
                if abs(dval) < 100.0 and not ("." in raw_d and abs(dval) >= 0.05):
                    continue
                if not any(_numbers_match(dval, sv) for sv in seen_doc_vals):
                    seen_doc_vals.append(dval)
                    doc_auth_scalars.append((f"doc#{h_idx}.{raw_d}", dval))

    all_auth_scalars = auth_scalars + doc_auth_scalars
    all_unmatched_auth: List[Tuple[str, float]] = list(unmatched_auth_scalars)
    for fpath, fval in doc_auth_scalars:
        cands = [fval, fval * 100.0] if 0.0 < abs(fval) < 1.0 else [fval]
        if not any(_numbers_match(av, cv) for av in ans_vals for cv in cands):
            all_unmatched_auth.append((fpath, fval))

    # Optional <w:del> deleted draft scalar adoption guard
    if deleted_draft_numbers:
        for raw_disp, aval, _ in ans_mentions:
            if any(_numbers_match(aval, float(dv)) for dv in deleted_draft_numbers) and not any(
                _numbers_match(aval, fv) or (0 < abs(fv) < 1 and _numbers_match(aval, fv * 100.0))
                for _, fv in all_auth_scalars
            ):
                corrupted_numbers.append(
                    {
                        "claimed_display": raw_disp,
                        "claimed_value": aval,
                        "authoritative_field": "deleted_draft_redline",
                        "authoritative_value": all_auth_scalars[0][1] if all_auth_scalars else 0.0,
                        "drift_type": "DELETED_DRAFT_NUMBER_ADOPTED",
                        "relative_drift_pct": 100.0,
                    }
                )
                break

    # Seam #2A & #2B: Full-range numeric drift & 10x shift guard (covers >6% large hallucinations AND non-L3 tables)
    # Run 10x zero-digit shift check unconditionally across all authoritative scalars even when every scalar appeared once,
    # catching hybrid slips like '78,000,000원(78,000만 원)' (V09 audit finding A-03).
    if all_auth_scalars and not corrupted_numbers:
        significant_unmatched = [
            (fp, fv) for fp, fv in all_unmatched_auth
            if abs(fv) >= 100.0 or ("." in str(fv) and abs(fv) >= 0.05)
        ]
        for raw_disp, aval, unit_s in ans_mentions:
            if (abs(aval) < 10.0 and "." not in raw_disp) or (unit_s == "년" and 1900.0 <= aval <= 2100.0):
                continue
            # Skip if it matches ANY authoritative L3/doc value or ANY context/input number
            if any(_numbers_match(aval, fv) or (0 < abs(fv) < 1 and _numbers_match(aval, fv * 100.0)) for _, fv in all_auth_scalars):
                continue
            if any(_numbers_match(aval, kv) for kv in context_known_vals):
                continue
            # 1) Check 10x / 0.1x comma-zero shift error across all authoritative scalars
            matched_err: Optional[Dict[str, object]] = None
            for fpath, auth_v in all_auth_scalars:
                if abs(auth_v) < 100.0 and not ("." in str(auth_v) and abs(auth_v) >= 0.05):
                    continue
                if _numbers_match(aval * 10.0, auth_v) or _numbers_match(aval / 10.0, auth_v):
                    rel_diff = abs(aval - auth_v) / max(abs(auth_v), 1.0)
                    matched_err = {
                        "claimed_display": raw_disp,
                        "claimed_value": aval,
                        "authoritative_field": fpath,
                        "authoritative_value": auth_v,
                        "drift_type": "ZERO_DIGIT_SHIFT_10X",
                        "relative_drift_pct": round(rel_diff * 100.0, 2),
                    }
                    break
            # 2) Check <= 6% rounding drift or > 6% large monetary/rate hallucination against closest unmatched scalar
            if matched_err is None and all_unmatched_auth and significant_unmatched:
                near_fp, near_v = min(significant_unmatched, key=lambda item: abs(aval - item[1]))
                rel_diff = abs(aval - near_v) / max(abs(near_v), 1.0)
                is_monetary_or_rate = (
                    unit_s in ("원", "만원", "만", "억원", "억", "천원", "천", "%", "프로", "배")
                    or abs(aval) >= 10_000.0
                    or (0.05 <= abs(aval) <= 100.0 and "." in raw_disp)
                )
                if 0.00015 < rel_diff <= 0.06:
                    matched_err = {
                        "claimed_display": raw_disp,
                        "claimed_value": aval,
                        "authoritative_field": near_fp,
                        "authoritative_value": near_v,
                        "drift_type": "ROUNDING_OR_ARITHMETIC_DRIFT",
                        "relative_drift_pct": round(rel_diff * 100.0, 2),
                    }
                elif rel_diff > 0.06 and is_monetary_or_rate:
                    matched_err = {
                        "claimed_display": raw_disp,
                        "claimed_value": aval,
                        "authoritative_field": near_fp,
                        "authoritative_value": near_v,
                        "drift_type": "LARGE_NUMERIC_HALLUCINATION",
                        "relative_drift_pct": round(rel_diff * 100.0, 2),
                    }
            if matched_err is not None:
                corrupted_numbers.append(matched_err)
                break

    missing_all_l3_anchors = bool(len(auth_scalars) > 0 and len(verified_l3_fields) == 0)
    if corrupted_numbers:
        first_c = corrupted_numbers[0]
        violations.append(
            f"L3 파이썬 확정 수치 변조/반올림 왜곡 감지: 답변 '{first_c['claimed_display']}' ≠ 실제 {first_c['authoritative_field']}={first_c['authoritative_value']:,}"
        )
    elif missing_all_l3_anchors:
        sample_req = ", ".join(f"{fp}={fv}" for fp, fv in auth_scalars[:3])
        violations.append(f"L3 파이썬 검증 결과 수치가 본문 답변에 단 1개도 인용되지 않음 (필수 반영 후보: {sample_req})")

    passed = len(violations) == 0
    correction_prompt = ""
    if not passed:
        bullet_v = "\n".join(f"- {v}" for v in violations)
        correction_prompt = (
            "[🚨 사후 결정론적 무결성 역검증 위반 감지 — 즉시 교정 작성 지시]\n"
            "직전 초안에서 아래와 같은 수치 변조 또는 무근거 조문/자산 인용이 적발되었습니다:\n"
            f"{bullet_v}\n\n"
            "반드시 제공된 [근거 자산 #1..N] 범위 안의 실제 조문만 인용하고, "
            "[DETERMINISTIC PYTHON VERIFIED RESULT]의 정확한 숫자를 단 1원·1%도 임의 반올림하거나 바꾸지 말고 정정된 최종 답변을 다시 작성하십시오."
        )

    if passed:
        parts_ok: List[str] = []
        if cited_indices:
            parts_ok.append(f"근거인용 {len(cited_indices)}건")
        if verified_articles:
            parts_ok.append(f"법령조문 {len(verified_articles)}건")
        if verified_l3_fields:
            parts_ok.append(f"L3 확정수치 {len(verified_l3_fields)}개 100% 일치")
        detail_str = " · ".join(parts_ok) if parts_ok else "환각·인용오류 0건"
        badge_text = f"🛡️ 사후 무결성 검증 통과 ({detail_str})"
    else:
        badge_text = f"⚠️ 사후 무결성 위반 {len(violations)}건 감지"

    return {
        "status": "POST_VERIFY_PASSED" if passed else "POST_VERIFY_VIOLATION",
        "passed": passed,
        "citation_check": {
            "cited_indices": cited_indices,
            "invalid_indices": invalid_indices,
            "ok": len(invalid_indices) == 0,
        },
        "article_check": {
            "strict_enforced": strict_article_check,
            "cited_articles": cited_articles,
            "verified_articles": verified_articles,
            "unverified_articles": unverified_articles,
            "ok": len(unverified_articles) == 0,
        },
        "l3_numeric_check": {
            "total_authoritative_scalars": len(auth_scalars),
            "verified_fields": verified_l3_fields,
            "corrupted_numbers": corrupted_numbers,
            "missing_all_l3_anchors": missing_all_l3_anchors,
            "ok": (len(corrupted_numbers) == 0 and not missing_all_l3_anchors),
        },
        "violations": violations,
        "correction_prompt": correction_prompt,
        "badge_text": badge_text,
        "elapsed_ms": round((time.perf_counter() - t0) * 1000.0, 2),
    }
