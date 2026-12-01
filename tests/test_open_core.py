"""End-to-End Zero-Dependency Test Suite for Sovereign Fortress Open Core."""
from __future__ import annotations

import datetime
import hashlib
import tempfile
import unittest
import zipfile
from pathlib import Path

from eval_harness.eval_local_llm_vs_vault import compute_exact_sign_test
from eval_harness.public_l3_oracles import (
    evaluate_commercial_lease_threshold,
    evaluate_subcontract_delay_interest,
)
from sovereign_open_core import (
    _correct_krw_magnitude_shifts_from_query,
    _extract_numeric_mentions,
    _normalize_audit_export_payload,
    _parse_docx_file_for_fts5,
    _parse_xlsx_file_for_fts5,
    canonicalize_ooxml_zip_bytes,
    compare_two_documents_deterministic,
    evaluate_document_statutory_and_toxic_risks,
    export_audit_report_docx_bytes,
    export_audit_report_xlsx_bytes,
    export_contract_deadlines_ics_bytes,
    extract_document_contract_deadlines,
    verify_generated_answer_integrity,
)
from sovereign_open_core.demo_samples import generate_demo_samples


class TestSovereignOpenCore(unittest.TestCase):
    def test_e2e_parsers_delta_risk_deadlines_and_deterministic_ooxml(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp)
            manifest = generate_demo_samples(out_dir)
            xlsx_path = out_dir / "01_구버전_견적서_v1.xlsx"
            docx_path = out_dir / "02_수정합의_계약서_v2.docx"
            self.assertTrue(xlsx_path.exists() and docx_path.exists())
            self.assertEqual(len(manifest["files"]), 2)

            title_a, body_a, _ = _parse_xlsx_file_for_fts5(xlsx_path)
            title_b, body_b, _ = _parse_docx_file_for_fts5(docx_path)

            # Redline <w:del> & <w:trPr><w:del/> zero-leak assertion
            self.assertIn("DEMO-PLC-100", body_a)
            self.assertIn("DEMO-PLC-100", body_b)
            self.assertNotIn("DEMO-OLD-999", body_b)
            self.assertNotIn("9,900만원", body_b)
            self.assertIn("[각주 #1]", body_b)

            # Stage 17 deterministic cross-format 1:1 Delta
            cmp_res = compare_two_documents_deterministic(
                doc_a_id="CUSTOM-v1",
                doc_a_title=title_a,
                doc_a_text=body_a,
                doc_b_id="CUSTOM-v2",
                doc_b_title=title_b,
                doc_b_text=body_b,
            )
            deltas = {f"{r['entity_display']}:{r['attribute']}": r["delta_display"] for r in cmp_res["table_deltas"]}
            self.assertTrue(any("+600만원" in v and "+14.29%" in v for v in deltas.values()), deltas)
            self.assertTrue(any("+15일" in v for v in deltas.values()), deltas)

            # Stage 19 statutory toxic-clause risk radar
            risk_b = evaluate_document_statutory_and_toxic_risks(
                doc_id="CUSTOM-v2", title=title_b, doc_text=body_b
            )
            self.assertEqual(risk_b["risk_grade"], "CRITICAL")
            self.assertEqual(risk_b["risk_score"], 100)
            self.assertEqual(len(risk_b["findings"]), 5)

            # Stage 21 contract & statutory derived deadline radar + RFC 5545 <=75B .ics
            dl_b = extract_document_contract_deadlines(
                doc_id="CUSTOM-v2",
                title=title_b,
                content=body_b,
                reference_date=datetime.date(2026, 11, 24),
            )
            events = dl_b["events"] if isinstance(dl_b, dict) else dl_b
            dates = {ev["deadline_date"] for ev in events}
            self.assertIn("2026-12-02", dates)
            self.assertIn("2026-12-12", dates)
            self.assertIn("2027-01-31", dates)

            ics_bytes = export_contract_deadlines_ics_bytes(
                timeline_events=events,
                reference_date_iso="2026-11-24",
                audit_sha256="0" * 64,
            )
            for line in ics_bytes.splitlines():
                self.assertLessEqual(len(line), 75, f"RFC 5545 line > 75 bytes: {len(line)}")

            # Stage 18/20/22 pure-Python OOXML export + deterministic ZIP SHA-256 repeatability
            norm = _normalize_audit_export_payload(
                {
                    "comparison": cmp_res,
                    "risk_radar": {"ranked_documents": [risk_b], "total_documents_scanned": 1},
                    "deadline_radar": {"timeline_events": events, "total_events": len(events)},
                    "include_risk_radar": True,
                    "include_deadline_radar": True,
                    "reference_date": "2026-11-24",
                }
            )
            d1 = canonicalize_ooxml_zip_bytes(export_audit_report_docx_bytes(norm))
            d2 = canonicalize_ooxml_zip_bytes(export_audit_report_docx_bytes(norm))
            self.assertEqual(hashlib.sha256(d1).hexdigest(), hashlib.sha256(d2).hexdigest())

            x1 = canonicalize_ooxml_zip_bytes(export_audit_report_xlsx_bytes(norm))
            x2 = canonicalize_ooxml_zip_bytes(export_audit_report_xlsx_bytes(norm))
            self.assertEqual(hashlib.sha256(x1).hexdigest(), hashlib.sha256(x2).hexdigest())
            with zipfile.ZipFile(out_dir / "check.xlsx", "w") as _:
                pass
            (out_dir / "out.xlsx").write_bytes(x1)
            with zipfile.ZipFile(out_dir / "out.xlsx") as zf:
                self.assertIsNone(zf.testzip())

    def test_stage10_post_verifier_compound_krw_negative_usd_and_10x_guard(self):
        # 1) KRW 10x zero-drop guard snaps 4B slip (60M -> 600M)
        fixed, corr = _correct_krw_magnitude_shifts_from_query(
            {"deposit_krw": 60_000_000, "monthly_rent_krw": 4_500_000},
            "서울 상가 보증금 6억 원, 월세 450만 원입니다.",
        )
        self.assertEqual(fixed["deposit_krw"], 600_000_000)
        self.assertEqual(len(corr), 1)

        # 2) Public L3 lease calculator + Stage 10 compound '10억 5,000만 원' passes cleanly
        l3 = evaluate_commercial_lease_threshold("SEOUL", 600_000_000, 4_500_000)
        self.assertEqual(l3["equivalent_deposit_krw"], 1_050_000_000)
        self.assertFalse(l3["rent_5pct_cap_applies"])
        self.assertTrue(l3["renewal_right_10yr_active"])

        ans_ok = (
            "[근거 자산 #1] 환산보증금은 6억 원 + (450만 원 × 100 = 450,000,000원) = "
            "1,050,000,000원(10억 5,000만 원)으로 서울 상한 9억 원을 초과합니다."
        )
        pv_ok = verify_generated_answer_integrity(
            answer_text=ans_ok,
            query_text="서울 상가 보증금 6억 원 월세 450만 원",
            top_hits=[{"doc_id": "STATUTE-1", "title": "상가임대차", "digest": "서울 9억 원 제10조 제11조"}],
            l3_runs=[{"func": "evaluate_commercial_lease_threshold", "resolved_args": {"deposit_krw": 600_000_000, "monthly_rent_krw": 4_500_000}, "result": l3}],
        )
        self.assertTrue(pv_ok["passed"], pv_ok["violations"])

        # 3) Hybrid 10x slip ('78,000,000원(78,000만 원)') MUST be caught unconditionally
        ans_bad = "[근거 자산 #1] 청구액은 78,000,000원(78,000만 원)입니다."
        pv_bad = verify_generated_answer_integrity(
            answer_text=ans_bad,
            query_text="금형비 청구액 계산",
            top_hits=[{"doc_id": "DOC-1", "title": "금형", "digest": "민법 제320조"}],
            l3_runs=[{"func": "mold_calc", "resolved_args": {}, "result": {"claim_krw": 78_000_000}}],
        )
        self.assertFalse(pv_bad["passed"])
        self.assertEqual(pv_bad["l3_numeric_check"]["corrupted_numbers"][0]["drift_type"], "ZERO_DIGIT_SHIFT_10X")

    def test_public_subcontract_oracle_and_exact_binomial_sign_test(self):
        sub = evaluate_subcontract_delay_interest(180_000_000, 150)
        self.assertEqual(sub["overdue_days"], 90)
        self.assertEqual(sub["delay_interest_krw"], 6_879_452)

        st = compute_exact_sign_test([40.0] * 20, [90.0] * 19 + [30.0])
        self.assertEqual(st["wins"], 19)
        self.assertEqual(st["losses"], 1)
        self.assertAlmostEqual(st["p_value_two_sided"], 0.000040, places=6)
        self.assertTrue(st["significant_0_01"])

    def test_stage10_boolean_polarity_7_flags_and_hypothetical_exemption(self):
        l3_lease = evaluate_commercial_lease_threshold("SEOUL", 600_000_000, 4_500_000)

        # 1) Polarity inversion on rent_5pct_cap_applies=False MUST be caught with directive
        ans_flip = (
            "[근거 자산 #1] 환산보증금은 1,050,000,000원(10억 5,000만 원)으로 서울 9억 원을 초과하지만 "
            "5% 증액 상한이 적용됩니다."
        )
        pv_flip = verify_generated_answer_integrity(
            answer_text=ans_flip,
            query_text="서울 상가 보증금 6억 원 월세 450만 원",
            top_hits=[{"doc_id": "STATUTE-1", "title": "상가임대차", "digest": "서울 9억 원"}],
            l3_runs=[{"func": "evaluate_commercial_lease_threshold", "resolved_args": {}, "result": l3_lease}],
        )
        self.assertFalse(pv_flip["passed"])
        self.assertFalse(pv_flip["l3_boolean_check"]["ok"])
        self.assertEqual(pv_flip["l3_boolean_check"]["contradictions"][0]["key"], "rent_5pct_cap_applies")
        self.assertIn("[필수 불리언 결론 교정]", pv_flip["correction_prompt"])

        # 2) Hypothetical/contrastive clause ('9억 원 이하인 경우에는 5% 상한 적용') must NOT false-positive
        ans_hypo = (
            "[근거 자산 #1] 환산보증금이 9억 원 이하인 경우에는 5% 증액 상한이 적용됩니다. "
            "본 사안은 1,050,000,000원(10억 5,000만 원)으로 9억 원을 초과하므로 5% 증액 상한이 적용되지 않습니다. "
            "다만 10년 계약갱신요구권은 유지되며 권리금 회수 기회도 보호됩니다."
        )
        pv_hypo = verify_generated_answer_integrity(
            answer_text=ans_hypo,
            query_text="서울 상가 보증금 6억 원 월세 450만 원",
            top_hits=[{"doc_id": "STATUTE-1", "title": "상가임대차", "digest": "서울 9억 원"}],
            l3_runs=[{"func": "evaluate_commercial_lease_threshold", "resolved_args": {}, "result": l3_lease}],
        )
        self.assertTrue(pv_hypo["passed"], pv_hypo["violations"])
        self.assertTrue(pv_hypo["l3_boolean_check"]["ok"])
        self.assertIn("불리언 판정", pv_hypo["badge_text"])

        # 3) Remaining 6 statutory boolean rules polarity inversion checks
        polarity_cases = [
            ("renewal_right_10yr_active", True, "환산보증금 초과로 10년 계약갱신요구권이 인정되지 않습니다."),
            ("goodwill_opportunity_protected", True, "환산보증금 초과 상가는 권리금 회수 기회가 보호되지 않습니다."),
            ("statutory_linkage_mandated_10pct", True, "원재료 비중이 높아도 납품대금 연동제는 적용되지 않습니다."),
            ("mold_lien_enforceable", True, "금형을 점유 중이어도 민법 제320조 금형 유치권은 성립하지 않습니다."),
            ("lsa_5_or_more_phase_active", True, "상시근로자 6명이지만 5인 미만 사업장으로 유지됩니다."),
            ("claim_3yr_prescription_expired", False, "하도급 공사대금의 3년 소멸시효가 완성되었습니다."),
        ]
        for key, bval, bad_prose in polarity_cases:
            pv = verify_generated_answer_integrity(
                answer_text=f"[근거 자산 #1] 산출액 11,520,000원 기준, {bad_prose}",
                query_text="법령 판정",
                top_hits=[{"doc_id": "DOC-1", "title": "법령", "digest": "민법 제320조"}],
                l3_runs=[{"func": "l3_check", "resolved_args": {}, "result": {"amount_krw": 11_520_000, key: bval}}],
            )
            self.assertFalse(pv["passed"], f"Expected polarity violation for {key}={bval}")
            self.assertEqual(pv["l3_boolean_check"]["contradictions"][0]["key"], key)

    def test_stage10_vault_date_id_and_calendar_dates_excluded_without_masking_currency(self):
        # 1) YYYYMMDD-* vault IDs and calendar dates are excluded, while comma/unit currency stays intact
        mentions = _extract_numeric_mentions(
            "근거 문서 20261107-manufacturing-esc-indexing-mold-lien-and-csha-control-bounds "
            "(20261107, 2027-04-30, 2026.12.01) 기준 조정액은 11,520,000원(1,152만 원)이며 "
            "20,261,107원은 별도 금액입니다."
        )
        self.assertFalse(any(raw == "20261107" for raw, _, _ in mentions), mentions)
        self.assertFalse(any(raw in ("2027-04-30", "2026.12.01") for raw, _, _ in mentions), mentions)
        self.assertTrue(any(abs(v - 11_520_000.0) < 1.0 for _, v, _ in mentions), mentions)
        self.assertTrue(any(raw == "20,261,107원" and abs(v - 20_261_107.0) < 1.0 for raw, v, _ in mentions), mentions)

        # 2) Citing 20261107-* vault ID alongside L3 ESC 11,520,000원 passes cleanly (0 false positives)
        l3_esc = [
            {
                "func": "evaluate_esc_mold_moq_and_csha_bounds",
                "title": "ESC",
                "resolved_args": {"unexecuted_portion_krw": 240_000_000, "price_escalation_index_rate": 0.048},
                "result": {"public_esc_eligible": True, "esc_or_linkage_adjustment_krw": 11_520_000},
            }
        ]
        pv_ok = verify_generated_answer_integrity(
            answer_text=(
                "[근거 자산 #1] (20261107-manufacturing-esc-indexing-mold-lien-and-csha-control-bounds) "
                "납품기한 2027-04-30 기준 국가계약법 제64조 공공 ESC 조정액은 11,520,000원(1,152만 원)입니다."
            ),
            query_text="국가계약법 제64조 공공 ESC",
            top_hits=[{"doc_id": "20261107-manufacturing-esc", "title": "ESC", "digest": "국가계약법 제64조"}],
            l3_runs=l3_esc,
        )
        self.assertTrue(pv_ok["passed"], pv_ok["violations"])

        # 3) Genuine monetary hallucination (12,800,000원 vs 11,520,000원) MUST still be caught
        pv_bad = verify_generated_answer_integrity(
            answer_text="[근거 자산 #1] 국가계약법 제64조 공공 ESC 조정액은 12,800,000원입니다.",
            query_text="국가계약법 제64조 공공 ESC",
            top_hits=[{"doc_id": "20261107-manufacturing-esc", "title": "ESC", "digest": "국가계약법 제64조"}],
            l3_runs=l3_esc,
        )
        self.assertFalse(pv_bad["passed"])
        self.assertEqual(
            pv_bad["l3_numeric_check"]["corrupted_numbers"][0]["drift_type"],
            "LARGE_NUMERIC_HALLUCINATION",
        )


if __name__ == "__main__":
    unittest.main(verbosity=2)
