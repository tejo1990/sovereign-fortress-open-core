"""Public Layer-A Korean Statutory Deterministic L3 Calculators (Zero External Deps)."""
from __future__ import annotations

from typing import Dict


def evaluate_commercial_lease_threshold(
    region_code: str,
    deposit_krw: int,
    monthly_rent_krw: int,
) -> Dict[str, object]:
    """Korean Commercial Building Lease Protection Act equivalent deposit & protection boundary."""
    thresholds = {
        "SEOUL": 900_000_000,
        "OVERPOPULATED_METRO_OR_BUSAN": 690_000_000,
        "METRO_CITY": 540_000_000,
        "OTHER": 370_000_000,
    }
    key = region_code.upper().strip()
    if key not in thresholds:
        raise ValueError(f"Unsupported region_code: {region_code}")
    eq_dep = int(deposit_krw) + int(monthly_rent_krw) * 100
    cap = thresholds[key]
    within_cap = eq_dep <= cap
    return {
        "region_code": key,
        "deposit_krw": int(deposit_krw),
        "monthly_rent_krw": int(monthly_rent_krw),
        "equivalent_deposit_krw": eq_dep,
        "region_threshold_krw": cap,
        "rent_5pct_cap_applies": within_cap,
        "renewal_right_10yr_active": True,
        "goodwill_opportunity_protected": True,
        "termination_arrears_months": 3,
    }


def evaluate_subcontract_delay_interest(
    contract_amount_krw: int,
    days_after_delivery: int,
    annual_statutory_rate: float = 0.155,
) -> Dict[str, object]:
    """Korean Subcontracting Act Art. 9 (10d deemed inspection) & Art. 13 (60d cap, 15.5% FTC delay interest)."""
    overdue_days = max(0, int(days_after_delivery) - 60)
    delay_interest = round(int(contract_amount_krw) * float(annual_statutory_rate) * (overdue_days / 365.0))
    return {
        "contract_amount_krw": int(contract_amount_krw),
        "statutory_payment_cap_days": 60,
        "deemed_inspection_days": 10,
        "overdue_days": overdue_days,
        "annual_statutory_rate": float(annual_statutory_rate),
        "delay_interest_krw": int(delay_interest),
        "total_claimable_krw": int(contract_amount_krw) + int(delay_interest),
    }


def evaluate_subcontract_linkage_bounds(
    contract_amount_krw: int,
    raw_material_cost_krw: int,
    raw_material_price_change_rate: float,
    contract_duration_days: int = 180,
    agreed_linkage_trigger_rate: float = 0.10,
) -> Dict[str, object]:
    """Korean Subcontracting Act Art. 3(4) & Enforcement Decree Art. 3(3)-(4) delivery-price linkage & <=90d/<=100M exemptions."""
    if int(contract_amount_krw) <= 0:
        raise ValueError("contract_amount_krw must be positive.")
    raw_share = int(raw_material_cost_krw) / float(contract_amount_krw)
    meets_10pct = raw_share >= 0.10
    small_exempt = int(contract_amount_krw) <= 100_000_000
    short_exempt = 0 < int(contract_duration_days) <= 90
    exempt_active = small_exempt or short_exempt
    mandated = meets_10pct and (not exempt_active)
    rate_met = abs(float(raw_material_price_change_rate)) >= min(0.10, float(agreed_linkage_trigger_rate))
    ref_adj = round(int(raw_material_cost_krw) * float(raw_material_price_change_rate)) if (meets_10pct and rate_met) else 0
    warning = ""
    if meets_10pct and exempt_active:
        reasons = []
        if small_exempt:
            reasons.append("하도급대금 1억 원 이하 소액계약(시행령 제3조 제4항)")
        if short_exempt:
            reasons.append("계약기간 90일 이내 단기계약(시행령 제3조 제3항)")
        warning = (
            f"하도급법 제3조 제4항 예외 경고: {' 및 '.join(reasons)}에 해당하여 "
            "납품대금 연동제 법정 의무 적용 제외 대상임 (단, 당사자 합의 연동 가능·의도적 쪼개기 탈법행위 금지)."
        )
    return {
        "contract_amount_krw": int(contract_amount_krw),
        "contract_duration_days": int(contract_duration_days),
        "raw_material_cost_share": round(raw_share, 4),
        "raw_material_share_meets_10pct": meets_10pct,
        "linkage_small_amount_exempt_le_100m": small_exempt,
        "linkage_short_term_exempt_le_90d": short_exempt,
        "linkage_statutory_exemption_active": exempt_active,
        "linkage_exemption_warning": warning,
        "statutory_linkage_mandated_10pct": mandated,
        "private_linkage_triggered": mandated and rate_met,
        "esc_or_linkage_adjustment_krw": ref_adj if (mandated and rate_met) else 0,
        "agreed_linkage_reference_adjustment_krw": ref_adj,
    }
