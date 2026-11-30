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
