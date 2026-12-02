"""Stage 10 Deterministic Post-Generation Integrity Verifier & KRW 10x Zero-Drop Guard.

Catches out-of-bounds citations, ungrounded statutory articles, 10x comma/Korean-unit magnitude shifts
(e.g., 78,000,000 -> '78,000만 원' even when raw digits also appear), rounding drift, and 7-flag L3
boolean polarity inversions while excluding YYYYMMDD vault document IDs and calendar date tokens,
using Python standard library only.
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


def backfill_c4_manufacturing_args_from_query(
    raw_args: Dict[str, object], query_text: str
) -> Tuple[Dict[str, object], List[Dict[str, object]]]:
    """
    Deterministic Korean NL Parameter Backfill for C4 Subcontract Linkage / ESC L3 Calculators:
    When a small local LLM (e.g. Qwen3-4B) omits explicit scenario parameters in Pass-1 JSON
    autoformalization, recovers `contract_duration_days`, `contract_amount_krw`,
    `raw_material_cost_krw`, and `raw_material_price_change_rate` directly from `query_text`
    without overwriting any non-None field already extracted by the LLM.
    """
    fixed = dict(raw_args or {})
    if not query_text:
        return fixed, []
    backfilled: List[Dict[str, object]] = []

    if "contract_duration_days" not in fixed or fixed.get("contract_duration_days") is None:
        m_cdur = re.search(r"(?:계약\s*기간|거래\s*기간|수\s*[·ㆍ]?\s*위탁\s*기간)[^\d\n]{0,8}(\d{1,4})\s*일", query_text)
        if m_cdur:
            d_dur = int(m_cdur.group(1))
            if 1 <= d_dur <= 3650:
                fixed["contract_duration_days"] = d_dur
                backfilled.append({"field": "contract_duration_days", "nl_extracted": d_dur})

    if "contract_amount_krw" not in fixed or fixed.get("contract_amount_krw") is None:
        m_camt = re.search(
            r"(?:하도급\s*)?(?:계약\s*금액|하도급\s*대금|납품\s*대금|도급\s*금액|공사\s*금액)"
            r"[^\d\n]{0,10}([\d,.]+\s*(?:억(?:\s*[\d,.]+\s*만)?|만|천)?\s*원)",
            query_text,
        )
        if m_camt:
            c_amts = _extract_explicit_korean_krw_amounts(m_camt.group(1))
            if c_amts:
                c_val = int(round(c_amts[0]))
                fixed["contract_amount_krw"] = c_val
                backfilled.append({"field": "contract_amount_krw", "nl_extracted": c_val})

    if "raw_material_cost_krw" not in fixed or fixed.get("raw_material_cost_krw") is None:
        m_rmc = re.search(
            r"(?:주요\s*)?원재료\s*(?:비|비용|금액|원가)"
            r"[^\d\n]{0,10}([\d,.]+\s*(?:억(?:\s*[\d,.]+\s*만)?|만|천)?\s*원)",
            query_text,
        )
        if m_rmc:
            r_amts = _extract_explicit_korean_krw_amounts(m_rmc.group(1))
            if r_amts:
                r_val = int(round(r_amts[0]))
                fixed["raw_material_cost_krw"] = r_val
                backfilled.append({"field": "raw_material_cost_krw", "nl_extracted": r_val})

    if "raw_material_price_change_rate" not in fixed or fixed.get("raw_material_price_change_rate") is None:
        m_rmr = re.search(r"(?:원재료\s*)?(?:가격\s*)?(?:상승률|변동률|인상률)[^\d\n]{0,8}(\d+(?:\.\d+)?)\s*%", query_text)
        if m_rmr:
            r_rate = round(float(m_rmr.group(1)) / 100.0, 6)
            if 0.0 < r_rate <= 5.0:
                fixed["raw_material_price_change_rate"] = r_rate
                backfilled.append({"field": "raw_material_price_change_rate", "nl_extracted": r_rate})

    return fixed, backfilled

_CITATION_TAG_RE = re.compile(r"\[?\s*근거\s*자산\s*#\s*(\d+)\s*(?:\|[^\]]*)?\]?")
_STATUTE_ARTICLE_RE = re.compile(r"제\s*(\d+)\s*조(?:\s*의\s*(\d+))?")
_VAULT_DOC_ID_RE = re.compile(r"\b(?:19|20)\d{6}-[A-Za-z0-9][A-Za-z0-9_-]*")
_CALENDAR_DATE_TOKEN_RE = re.compile(
    r"\b(?:19|20)\d{2}[-./](?:0?[1-9]|1[0-2])[-./](?:0?[1-9]|[12]\d|3[01])\b"
    r"|\b(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(?![0-9]|,\d|\.\d|\s*(?:억|만|천|원|%|프로))"
)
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
    Strips `[근거 자산 #k]`, `제N조`, `YYYYMMDD-*` vault document IDs, and calendar date tokens
    first so structural IDs/dates aren't mistaken for monetary amounts.
    """
    cleaned = _CITATION_TAG_RE.sub(" ", text or "")
    cleaned = _STATUTE_ARTICLE_RE.sub(" ", cleaned)
    cleaned = _VAULT_DOC_ID_RE.sub(" ", cleaned)
    cleaned = _CALENDAR_DATE_TOKEN_RE.sub(" ", cleaned)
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


def _flatten_l3_boolean_outputs(obj: object, prefix: str = "") -> List[Tuple[str, str, bool]]:
    """Extracts `(full_path, leaf_key, bool_value)` tuples from deterministic L3 Python outputs."""
    items: List[Tuple[str, str, bool]] = []
    if isinstance(obj, bool):
        leaf = prefix.rsplit(".", 1)[-1] if prefix else "value"
        items.append((prefix or "value", leaf, obj))
        return items
    if obj is None or isinstance(obj, (int, float, str)):
        return items
    if isinstance(obj, dict):
        for k, v in obj.items():
            sub_p = f"{prefix}.{k}" if prefix else str(k)
            items.extend(_flatten_l3_boolean_outputs(v, sub_p))
    elif isinstance(obj, (list, tuple)):
        for idx, v in enumerate(obj[:10]):
            sub_p = f"{prefix}[{idx}]"
            items.extend(_flatten_l3_boolean_outputs(v, sub_p))
    return items


_L3_BOOL_NEG_TOKEN_RE = re.compile(
    r"(?:적용\s*되지\s*않|적용\s*안\s*[됨됩]|적용\s*받지\s*못|적용\s*불가|적용\s*제외|적용\s*대상\s*아님|"
    r"미적용|배제|해제|면제|불가|없습니다|없음|않습니다|않음|아닙니다|아니며|성립\s*하지\s*않|"
    r"보호\s*되지\s*않|인정\s*되지\s*않|완성\s*되지\s*않|소멸(?!\s*(?:시효|되었)))"
)

_L3_BOOLEAN_POLARITY_RULES: Dict[str, Dict[str, object]] = {
    "rent_5pct_cap_applies": {
        "label": "상가임대차 5% 증액 상한 적용 여부",
        "false_contradiction_re": re.compile(
            r"(?:5%|5\s*퍼센트|임대료\s*증액|차임\s*증액|증액\s*청구)[^\n.!?]{0,28}"
            r"(?:상한|제한)[^\n.!?]{0,16}(?:적용\s*됩|적용\s*받|적용\s*가능|적용\s*대상|적용됨|유지\s*됩|제한\s*됩)"
        ),
        "false_hypothetical_re": re.compile(
            r"(?:이하(?:일|인|라면|의\s*경우|에\s*해당|일\s*때)|초과\s*하지\s*않|미만(?:일|인|라면|일\s*때)|만약|가정하면|원칙적(?:으로|으로는))"
        ),
        "true_contradiction_re": re.compile(
            r"(?:5%|5\s*퍼센트|임대료\s*증액|차임\s*증액)[^\n.!?]{0,28}"
            r"(?:상한|제한)[^\n.!?]{0,18}(?:적용\s*되지\s*않|적용\s*안\s*[됨됩]|적용\s*불가|미적용|배제|해제|적용\s*받지\s*못)"
        ),
        "true_hypothetical_re": re.compile(
            r"(?:초과(?:할|한|하면|하는\s*경우|시)|넘(?:으면|는\s*경우|을\s*때)|만약|가정하면)"
        ),
        "expected_false": "환산보증금 초과로 5% 증액 상한이 적용되지 않음(해제·미적용)",
        "expected_true": "환산보증금 기준 이하로 5% 증액 상한이 적용됨",
    },
    "renewal_right_10yr_active": {
        "label": "10년 계약갱신요구권 인정 여부",
        "false_contradiction_re": re.compile(
            r"(?:10년\s*)?계약\s*갱신\s*요구권[^\n.!?]{0,18}(?:적용\s*됩|인정\s*됩|유지\s*됩|보호\s*됩|행사\s*할\s*수\s*있|가능\s*합)"
        ),
        "false_hypothetical_re": re.compile(r"(?:10년\s*이내|연체\s*없|만약|원칙적)"),
        "true_contradiction_re": re.compile(
            r"(?:10년\s*)?계약\s*갱신\s*요구권[^\n.!?]{0,18}(?:적용\s*되지\s*않|인정\s*되지\s*않|보호\s*되지\s*않|배제|불가|없습니다|소멸|행사\s*할\s*수\s*없)"
        ),
        "true_hypothetical_re": re.compile(r"(?:3기\s*이상|연체|재건축|철거|만약|예외적)"),
        "expected_false": "10년 계약갱신요구권 행사 불가(배제/소멸)",
        "expected_true": "환산보증금 초과 여부와 무관하게 10년 계약갱신요구권 유지·적용됨",
    },
    "goodwill_opportunity_protected": {
        "label": "권리금 회수 기회 보호 여부",
        "false_contradiction_re": re.compile(
            r"권리금(?:\s*회수(?:\s*기회)?)?[^\n.!?]{0,18}(?:보호\s*됩|인정\s*됩|보장\s*됩|적용\s*됩|청구\s*할\s*수\s*있)"
        ),
        "false_hypothetical_re": re.compile(r"(?:일반\s*상가|원칙적|만약|아니라면)"),
        "true_contradiction_re": re.compile(
            r"권리금(?:\s*회수(?:\s*기회)?)?[^\n.!?]{0,18}(?:보호\s*되지\s*않|인정\s*되지\s*않|적용\s*되지\s*않|배제|불가|없습니다|제외)"
        ),
        "true_hypothetical_re": re.compile(r"(?:대규모\s*점포|국공유|전대|3기|연체|만약|예외)"),
        "expected_false": "법정 배제 사유로 권리금 회수 기회 보호 불가",
        "expected_true": "환산보증금 초과 여부와 무관하게 권리금 회수 기회 보호 적용됨",
    },
    "statutory_linkage_mandated_10pct": {
        "label": "납품대금 연동제 강행 적용 여부",
        "false_contradiction_re": re.compile(
            r"납품\s*대금\s*연동제[^\n.!?]{0,20}(?:강행\s*적용\s*됩|의무\s*적용\s*됩|적용\s*됩|대상\s*입)"
        ),
        "false_hypothetical_re": re.compile(r"(?:10%\s*이상|이상인\s*경우|1억\s*원?\s*초과|90일\s*초과|만약)"),
        "true_contradiction_re": re.compile(
            r"납품\s*대금\s*연동제[^\n.!?]{0,20}(?:적용\s*되지\s*않|미적용|대상\s*아님|제외\s*됩|배제)"
        ),
        "true_hypothetical_re": re.compile(r"(?:10%\s*미만|미만인\s*경우|1억\s*원?\s*이하|90일\s*이내|소액|단기|만약)"),
        "expected_false": "주요 원재료 비중 10% 미만 또는 1억 원 이하 소액·90일 이내 단기 예외(하도급법 제3조 제4항·시행령 제3조 제3·4항)로 납품대금 연동제 법정 의무 대상 아님",
        "expected_true": "주요 원재료 비중 10% 이상(하도급대금 1억 원 초과·계약기간 90일 초과)으로 납품대금 연동제 강행 적용(연동배제 특약 무효)",
    },
    "mold_lien_enforceable": {
        "label": "민법 제320조 금형 유치권 성립 여부",
        "false_contradiction_re": re.compile(
            r"(?:금형\s*)?유치권[^\n.!?]{0,18}(?:성립\s*합|행사\s*가능|인정\s*됩|유지\s*됩)"
        ),
        "false_hypothetical_re": re.compile(r"(?:점유(?:를|하고)\s*유지|점유\s*중이라면|만약)"),
        "true_contradiction_re": re.compile(
            r"(?:금형\s*)?유치권[^\n.!?]{0,18}(?:성립\s*하지\s*않|소멸|행사\s*불가|인정\s*되지\s*않|행사\s*할\s*수\s*없)"
        ),
        "true_hypothetical_re": re.compile(r"(?:점유\s*상실|반환하면|점유하지\s*않|만약)"),
        "expected_false": "점유 상실 등으로 금형 유치권 성립 불가(소멸)",
        "expected_true": "적법 점유 유지로 민법 제320조 금형 유치권 성립·행사 가능",
    },
    "lsa_5_or_more_phase_active": {
        "label": "상시근로자 5인 이상 근로기준법 상전이 적용 여부",
        "false_contradiction_re": re.compile(
            r"5인\s*이상[^\n.!?]{0,20}(?:상전이|전면\s*적용\s*됩|해당\s*합)"
        ),
        "false_hypothetical_re": re.compile(r"(?:5인\s*이상(?:일|인)\s*경우|넘으면|만약)"),
        "true_contradiction_re": re.compile(
            r"(?:5인\s*미만[^\n.!?]{0,18}(?:적용\s*됩|유지\s*됩|해당\s*합)|근로기준법[^\n.!?]{0,18}(?:미적용|적용\s*제외))"
        ),
        "true_hypothetical_re": re.compile(r"(?:5인\s*미만(?:일|인)\s*경우|만약)"),
        "expected_false": "상시근로자 5인 미만 사업장으로 5인 이상 전면 적용 미해당",
        "expected_true": "상시근로자 5인 이상 상전이 발동(가산수당 +50% · 연차 · 해고제한 적용)",
    },
    "claim_3yr_prescription_expired": {
        "label": "하도급·공사대금 3년 단기소멸시효 완성 여부",
        "false_contradiction_re": re.compile(
            r"소멸\s*시효[^\n.!?]{0,16}(?:완성\s*되었|만료\s*되었|도과\s*되었|소멸\s*되었)"
        ),
        "false_hypothetical_re": re.compile(r"(?:지나면|경과하면|도과하면|만약)"),
        "true_contradiction_re": re.compile(
            r"소멸\s*시효[^\n.!?]{0,16}(?:완성\s*되지\s*않|남아\s*있|만료\s*되지\s*않)"
        ),
        "true_hypothetical_re": re.compile(r"(?:중단|가압류|재판상\s*청구|만약)"),
        "expected_false": "3년 단기소멸시효 미완성(청구 가능)",
        "expected_true": "3년 단기소멸시효 완성(도과)",
    },
}


def _split_korean_clauses_for_polarity(text: str) -> List[str]:
    """Splits Korean prose into declarative clauses so sentence-level polarity flips are caught cleanly."""
    if not text:
        return []
    raw_lines = [ln.strip() for ln in re.split(r"[\r\n]+", text) if ln.strip()]
    clauses: List[str] = []
    for ln in raw_lines:
        parts = re.split(r"(?<=[.!?])\s+|(?<=다\.)\s*|(?<=요\.)\s*", ln)
        for p in parts:
            ps = p.strip()
            if len(ps) >= 6:
                clauses.append(ps)
    return clauses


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
    q_low_for_l3 = (query_text or "").lower()
    has_q_text_for_l3 = bool(q_low_for_l3.strip())
    ask_mold_l3 = bool(re.search(r"금형|유치권|mold", q_low_for_l3))
    ask_moq_l3 = bool(re.search(r"moq|최소\s*발주|재고", q_low_for_l3))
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
            leaf_low = fpath.rsplit(".", 1)[-1].lower()
            if has_q_text_for_l3 and leaf_low == "unamortized_mold_claim_krw" and not ask_mold_l3:
                context_known_vals.append(fval)
                continue
            if has_q_text_for_l3 and leaf_low == "moq_net_expected_profit_krw" and not ask_moq_l3:
                context_known_vals.append(fval)
                continue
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
                dim_pool = (
                    [
                        item
                        for item in significant_unmatched
                        if not item[0].lower().endswith(("_days", "_months", "_years", "_count"))
                    ]
                    if unit_s in ("%", "프로", "원", "만원", "만", "억원", "억", "천원", "천")
                    else significant_unmatched
                )
                if not dim_pool:
                    continue
                near_fp, near_v = min(dim_pool, key=lambda item: abs(aval - item[1]))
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

    echoed_input_leaves = {
        str(k).lower()
        for r in runs_list
        if isinstance(r.get("resolved_args"), dict)
        for k in r.get("resolved_args", {}).keys()  # type: ignore[union-attr]
    }
    prioritized_nz_scalars = sorted(
        [(fp, fv) for fp, fv in auth_scalars if abs(fv) > 1e-12],
        key=lambda item: 1 if item[0].rsplit(".", 1)[-1].lower() in echoed_input_leaves else 0,
    )
    missing_all_l3_anchors = bool(len(auth_scalars) > 0 and len(verified_l3_fields) == 0)
    if corrupted_numbers:
        first_c = corrupted_numbers[0]
        violations.append(
            f"L3 파이썬 확정 수치 변조/반올림 왜곡 감지: 답변 '{first_c['claimed_display']}' ≠ 실제 {first_c['authoritative_field']}={first_c['authoritative_value']:,}"
        )
    elif missing_all_l3_anchors:
        req_slice = (prioritized_nz_scalars or auth_scalars)[:3]
        sample_req = ", ".join(f"{fp}={fv}" for fp, fv in req_slice)
        violations.append(f"L3 파이썬 검증 결과 수치가 본문 답변에 단 1개도 인용되지 않음 (필수 반영 후보: {sample_req})")

    # 4. L3 Deterministic Boolean Polarity Cross-Verification (Catches sign inversions like
    #    `rent_5pct_cap_applies=False` contradicted by prose claiming '5% 상한이 적용됩니다')
    auth_booleans: List[Tuple[str, str, bool]] = []
    for r in runs_list:
        fn_name = str(r.get("func", "l3"))
        auth_booleans.extend(_flatten_l3_boolean_outputs(r.get("result", {}), fn_name))

    checked_booleans: List[Dict[str, object]] = []
    boolean_contradictions: List[Dict[str, object]] = []
    answer_clauses = _split_korean_clauses_for_polarity(clean_ans)
    for bpath, leaf_key, bval in auth_booleans:
        rule = _L3_BOOLEAN_POLARITY_RULES.get(leaf_key)
        if not rule:
            continue
        checked_booleans.append({"field": bpath, "key": leaf_key, "value": bval})
        if bval is False:
            contra_re = rule["false_contradiction_re"]
            hypo_re = rule["false_hypothetical_re"]
            expected_ko = str(rule["expected_false"])
        else:
            contra_re = rule["true_contradiction_re"]
            hypo_re = rule["true_hypothetical_re"]
            expected_ko = str(rule["expected_true"])
        for clause in answer_clauses:
            m_con = contra_re.search(clause)  # type: ignore[union-attr]
            if not m_con:
                continue
            prefix_ctx = clause[: m_con.start()]
            if hypo_re.search(prefix_ctx):  # type: ignore[union-attr]
                continue
            if bval is False:
                span_tail = clause[m_con.start() : min(len(clause), m_con.end() + 10)]
                if _L3_BOOL_NEG_TOKEN_RE.search(span_tail):
                    continue
            boolean_contradictions.append(
                {
                    "field": bpath,
                    "key": leaf_key,
                    "label": str(rule["label"]),
                    "authoritative_bool": bval,
                    "expected_korean": expected_ko,
                    "contradicting_span": m_con.group(0).strip(),
                    "clause": clause[:160],
                }
            )
            violations.append(
                f"L3 파이썬 불리언 판정 극성 모순 감지: {bpath}={bval} ({expected_ko})인데 "
                f"답변 본문에 '{m_con.group(0).strip()}'로 반대 서술됨"
            )
            break

    passed = len(violations) == 0
    correction_prompt = ""
    if not passed:
        bullet_v = "\n".join(f"- {v}" for v in violations)
        num_fix_lines = ""
        if missing_all_l3_anchors and auth_scalars:
            fmt_anchors: List[str] = []
            for fp, fv in (prioritized_nz_scalars or auth_scalars):
                if abs(fv) <= 1e-12:
                    continue
                leaf = fp.rsplit(".", 1)[-1].lower()
                if leaf.endswith("_krw"):
                    abs_n = abs(fv)
                    sign = "-" if fv < 0 else ""
                    if abs_n >= 100_000_000:
                        eok = int(abs_n // 100_000_000)
                        rem_man = round((abs_n % 100_000_000) / 10_000)
                        ko = f"{sign}{eok}억 {rem_man:,}만 원" if rem_man > 0 else f"{sign}{eok}억 원"
                        fmt_anchors.append(f"  * {fp} = {round(fv):,}원 ({ko})")
                    elif abs_n >= 10_000:
                        fmt_anchors.append(f"  * {fp} = {round(fv):,}원 ({sign}{round(abs_n / 10_000):,}만 원)")
                    else:
                        fmt_anchors.append(f"  * {fp} = {round(fv):,}원")
                elif re.search(r"(?:_share|_ratio|_rate|_prob)$", leaf) and 0.0 < abs(fv) <= 1.0:
                    fmt_anchors.append(f"  * {fp} = {fv} ({fv * 100.0:.2f}%)")
                else:
                    fmt_anchors.append(f"  * {fp} = {fv:g}")
                if len(fmt_anchors) >= 3:
                    break
            if fmt_anchors:
                num_fix_lines = (
                    "\n[필수 인용 핵심 수치 교정 (최소 2종 본문 의무 표기)]\n"
                    + "\n".join(fmt_anchors)
                    + "\n  → 예외·미적용(false) 판정이더라도 위 핵심 비율·금액 수치를 본문에 그대로 표기하십시오.\n"
                )
        bool_fix_lines = ""
        if boolean_contradictions:
            directives = "\n".join(
                f"  * {bc['label']} ({bc['key']}={bc['authoritative_bool']}): 반드시 \"{bc['expected_korean']}\"으로 결론 첫 문장부터 일관되게 명시하고, "
                f"모순 표현('{bc['contradicting_span']}')은 절대 쓰지 마십시오."
                for bc in boolean_contradictions
            )
            bool_fix_lines = f"\n[필수 불리언 결론 교정]\n{directives}\n"
        correction_prompt = (
            "[🚨 사후 결정론적 무결성 역검증 위반 감지 — 즉시 교정 작성 지시]\n"
            "직전 초안에서 아래와 같은 수치 변조·누락·불리언 결론 모순 또는 무근거 조문/자산 인용이 적발되었습니다:\n"
            f"{bullet_v}\n"
            f"{num_fix_lines}"
            f"{bool_fix_lines}\n"
            "반드시 제공된 [근거 자산 #1..N] 범위 안의 실제 조문만 인용하고, "
            "[DETERMINISTIC PYTHON VERIFIED RESULT]의 정확한 숫자와 True/False 판정 방향을 단 1원·1%·1개 결론도 뒤집거나 바꾸지 말고 정정된 최종 답변을 다시 작성하십시오."
        )

    if passed:
        parts_ok: List[str] = []
        if cited_indices:
            parts_ok.append(f"근거인용 {len(cited_indices)}건")
        if verified_articles:
            parts_ok.append(f"법령조문 {len(verified_articles)}건")
        if verified_l3_fields:
            parts_ok.append(f"L3 확정수치 {len(verified_l3_fields)}개 100% 일치")
        if checked_booleans:
            parts_ok.append(f"불리언 판정 {len(checked_booleans)}건 일치")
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
        "l3_boolean_check": {
            "checked_booleans": checked_booleans,
            "contradictions": boolean_contradictions,
            "ok": len(boolean_contradictions) == 0,
        },
        "violations": violations,
        "correction_prompt": correction_prompt,
        "badge_text": badge_text,
        "elapsed_ms": round((time.perf_counter() - t0) * 1000.0, 2),
    }
