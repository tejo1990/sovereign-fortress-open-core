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
    evaluate_subcontract_linkage_bounds,
)
from sovereign_open_core import (
    _correct_krw_magnitude_shifts_from_query,
    _extract_numeric_mentions,
    _normalize_audit_export_payload,
    _parse_docx_file_for_fts5,
    _parse_hwpx_file_for_fts5,
    _parse_pptx_file_for_fts5,
    _parse_xlsx_file_for_fts5,
    backfill_c4_manufacturing_args_from_query,
    canonicalize_ooxml_zip_bytes,
    compare_two_documents_deterministic,
    evaluate_document_statutory_and_toxic_risks,
    export_audit_report_docx_bytes,
    export_audit_report_xlsx_bytes,
    export_contract_deadlines_ics_bytes,
    extract_document_contract_deadlines,
    verify_generated_answer_integrity,
)
from sovereign_open_core.demo_samples import (
    generate_case2_samples,
    generate_case3_samples,
    generate_demo_samples,
)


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

    def test_case2_defense_pptx_vmerge_notes_vs_eco_xlsx_e2e(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp)
            manifest = generate_case2_samples(out_dir)
            self.assertEqual(manifest["status"], "CASE2_SAMPLES_GENERATED")
            self.assertEqual(len(manifest["files"]), 2)

            pptx_path = out_dir / "01_방산전원모듈_기술규격서_Rev1.pptx"
            xlsx_path = out_dir / "02_ECO_설계변경_원가통보서_Rev2.xlsx"
            self.assertTrue(pptx_path.exists() and xlsx_path.exists())
            # Canonical ZIP SHA-256 parity with published portfolio samples
            self.assertEqual(hashlib.sha256(pptx_path.read_bytes()).hexdigest()[:12], "107a937bb4d5")
            self.assertEqual(hashlib.sha256(xlsx_path.read_bytes()).hexdigest()[:12], "fd548e66afda")

            title_a, body_a, _ = _parse_pptx_file_for_fts5(pptx_path)
            title_b, body_b, _ = _parse_xlsx_file_for_fts5(xlsx_path)

            # PPTX vMerge merged-cell specs + hidden presenter notesSlide1.xml recovery
            self.assertIn("DEF-PSU-400", body_a)
            self.assertIn("5kW", body_a)
            self.assertIn("125℃", body_a)
            self.assertIn("[발표자노트]", body_a)
            self.assertIn("4,200만원", body_a)
            self.assertIn("78500000", body_b)

            # Stage 17 engineering spec & price/schedule 1:1 Delta
            cmp_res = compare_two_documents_deterministic(
                doc_a_id="CUSTOM-C2-Rev1",
                doc_a_title=title_a,
                doc_a_text=body_a,
                doc_b_id="CUSTOM-C2-Rev2",
                doc_b_title=title_b,
                doc_b_text=body_b,
            )
            delta_vals = [f"{r['entity_display']}:{r['attribute']}={r['delta_display']}" for r in cmp_res["table_deltas"]]
            self.assertTrue(any("DEF-PSU-400" in v and "+1,350만원" in v and "+20.77%" in v for v in delta_vals), delta_vals)
            self.assertTrue(any("DEF-PSU-400" in v and "+18일" in v for v in delta_vals), delta_vals)
            self.assertTrue(any("7.5kW" in str(r["doc_b_value"]) for r in cmp_res["table_deltas"]), cmp_res["table_deltas"])
            self.assertTrue(any("155℃" in str(r["doc_b_value"]) for r in cmp_res["table_deltas"]), cmp_res["table_deltas"])

            # Stage 19 reverse check: Rev.1 SAFE (0) vs Rev.2 CRITICAL (100, 5 rules)
            risk_a = evaluate_document_statutory_and_toxic_risks(doc_id="CUSTOM-C2-Rev1", title=title_a, doc_text=body_a)
            risk_b = evaluate_document_statutory_and_toxic_risks(doc_id="CUSTOM-C2-Rev2", title=title_b, doc_text=body_b)
            self.assertEqual(risk_a["risk_score"], 0)
            self.assertEqual(risk_b["risk_grade"], "CRITICAL")
            self.assertEqual(risk_b["risk_score"], 100)
            self.assertEqual(len(risk_b["findings"]), 5)

            # Stage 21 statutory deadlines + RFC 5545 <=75B .ics + repeatable OOXML exports
            dl_b = extract_document_contract_deadlines(
                doc_id="CUSTOM-C2-Rev2",
                title=title_b,
                content=body_b,
                reference_date=datetime.date(2026, 12, 1),
            )
            events = dl_b["events"] if isinstance(dl_b, dict) else dl_b
            dates = {ev["deadline_date"] for ev in events}
            self.assertIn("2026-12-28", dates)
            self.assertIn("2027-01-07", dates)
            self.assertIn("2027-02-26", dates)
            ics_bytes = export_contract_deadlines_ics_bytes(events, "2026-12-01", "0" * 64)
            for line in ics_bytes.splitlines():
                self.assertLessEqual(len(line), 75)

            norm = _normalize_audit_export_payload(
                {
                    "comparison": cmp_res,
                    "risk_radar": {"ranked_documents": [risk_b, risk_a], "total_documents_scanned": 2},
                    "deadline_radar": {"timeline_events": events, "total_events": len(events)},
                    "include_risk_radar": True,
                    "include_deadline_radar": True,
                    "reference_date": "2026-12-01",
                }
            )
            d1 = canonicalize_ooxml_zip_bytes(export_audit_report_docx_bytes(norm))
            d2 = canonicalize_ooxml_zip_bytes(export_audit_report_docx_bytes(norm))
            self.assertEqual(hashlib.sha256(d1).hexdigest(), hashlib.sha256(d2).hexdigest())

    def test_case3_public_rfp_hwpx_nested_table_vs_cost_xlsx_e2e(self):
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp)
            manifest = generate_case3_samples(out_dir)
            self.assertEqual(manifest["status"], "CASE3_SAMPLES_GENERATED")
            self.assertEqual(len(manifest["files"]), 2)

            hwpx_path = out_dir / "01_공공AI플랫폼_제안요청서_RFP.hwpx"
            xlsx_path = out_dir / "02_내부_입찰원가산출서_v2.xlsx"
            self.assertTrue(hwpx_path.exists() and xlsx_path.exists())
            # Canonical HWPX / XLSX SHA-256 parity with published portfolio samples
            self.assertEqual(hashlib.sha256(hwpx_path.read_bytes()).hexdigest()[:12], "b56e39137c3c")
            self.assertEqual(hashlib.sha256(xlsx_path.read_bytes()).hexdigest()[:12], "86fb4aada07b")

            # KS X 6101 HWPX ZIP spec: mimetype MUST be first entry with ZIP_STORED
            with zipfile.ZipFile(hwpx_path) as zf:
                infos = zf.infolist()
                self.assertIsNone(zf.testzip())
                self.assertEqual(infos[0].filename, "mimetype")
                self.assertEqual(infos[0].compress_type, zipfile.ZIP_STORED)

            title_a, body_a, _ = _parse_hwpx_file_for_fts5(hwpx_path)
            title_b, body_b, _ = _parse_xlsx_file_for_fts5(xlsx_path)

            # Nested <hp:tbl> recursive lifting separates inner staffing table cleanly
            self.assertIn("[한글(.hwpx) 내장 표 #1]", body_a)
            self.assertIn("[한글(.hwpx) 내장 표 #2]", body_a)
            self.assertIn("PUB-SW-01", body_a)
            self.assertIn("ROLE-DEV-02", body_a)
            self.assertIn("ROLE-FR-03", body_a)
            self.assertIn("278400000", body_b)

            # Stage 17 HWPX nested-table <-> 2-sheet XLSX 1:1 Delta (6/6 changes, 0 false adds/removes)
            cmp_res = compare_two_documents_deterministic(
                doc_a_id="CUSTOM-C3-RFP",
                doc_a_title=title_a,
                doc_a_text=body_a,
                doc_b_id="CUSTOM-C3-Cost",
                doc_b_title=title_b,
                doc_b_text=body_b,
            )
            self.assertEqual(len(cmp_res["table_deltas"]), 6)
            self.assertEqual(cmp_res["summary"]["added_table_items_count"], 0)
            self.assertEqual(cmp_res["summary"]["removed_table_items_count"], 0)
            delta_vals = [f"{r['entity_display']}:{r['attribute']}={r['delta_display']}" for r in cmp_res["table_deltas"]]
            self.assertTrue(any("PUB-SW-01" in v and "+3,840만원" in v and "+16.0%" in v for v in delta_vals), delta_vals)
            self.assertTrue(any("PUB-SW-01" in v and "+20일" in v for v in delta_vals), delta_vals)
            self.assertTrue(any("PUB-HW-02" in v and "-600만원" in v for v in delta_vals), delta_vals)
            self.assertTrue(any("ROLE-DEV-02" in v and "+70만원" in v for v in delta_vals), delta_vals)
            self.assertTrue(any("ROLE-FR-03" in v and "+130만원" in v and "+25.0%" in v for v in delta_vals), delta_vals)

            # Stage 19 reverse-symmetry: Client RFP CRITICAL (100, 8 rules incl. SW warranty>1y & ESC exclusion) vs Internal Cost SAFE (0, 0 rules)
            risk_rfp = evaluate_document_statutory_and_toxic_risks(doc_id="CUSTOM-C3-RFP", title=title_a, doc_text=body_a)
            risk_cost = evaluate_document_statutory_and_toxic_risks(doc_id="CUSTOM-C3-Cost", title=title_b, doc_text=body_b)
            self.assertEqual(risk_rfp["risk_grade"], "CRITICAL")
            self.assertEqual(risk_rfp["risk_score"], 100)
            self.assertEqual(len(risk_rfp["findings"]), 8)
            rfp_by_rule = {f["rule_id"]: f for f in risk_rfp["findings"]}
            self.assertIn("소프트웨어 진흥법 제50조", rfp_by_rule["UNPAID_SCOPE_CREEP_CLAUSE"]["statute_ref"])
            self.assertIn("소프트웨어 진흥법 제59조", rfp_by_rule["UNCOMPENSATED_FULL_IP_SEIZURE"]["statute_ref"])
            self.assertIn("파견법 제5조·제6조의2", rfp_by_rule["DISGUISED_FREELANCER_LABOR_RECLASSIFICATION"]["statute_ref"])
            self.assertIn("소프트웨어 진흥법 제60조", rfp_by_rule["PUBLIC_SW_EXCESSIVE_WARRANTY_OVER_1Y"]["statute_ref"])
            self.assertIn("2012다74076", rfp_by_rule["PUBLIC_ESC_EXCLUSION_UNFAIR_CLAUSE"]["statute_ref"])
            self.assertNotIn("2017다276679", rfp_by_rule["PUBLIC_ESC_EXCLUSION_UNFAIR_CLAUSE"]["statute_ref"])
            self.assertEqual(risk_cost["risk_grade"], "SAFE")
            self.assertEqual(risk_cost["risk_score"], 0)
            self.assertEqual(len(risk_cost["findings"]), 0)

            # Stage 21 statutory deadlines (incl. State Contracts Decree Art. 55 14d & Art. 58 5bd) + RFC 5545 <=75B .ics + repeatable 5-sheet XLSX export
            dl_a = extract_document_contract_deadlines(
                doc_id="CUSTOM-C3-RFP",
                title=title_a,
                content=body_a,
                reference_date=datetime.date(2026, 12, 1),
            )
            dl_b = extract_document_contract_deadlines(
                doc_id="CUSTOM-C3-Cost",
                title=title_b,
                content=body_b,
                reference_date=datetime.date(2026, 12, 1),
            )
            ev_all = (dl_a["events"] if isinstance(dl_a, dict) else dl_a) + (dl_b["events"] if isinstance(dl_b, dict) else dl_b)
            dates = {ev["deadline_date"] for ev in ev_all}
            ev_pairs = {(ev["event_type"], ev["deadline_date"]) for ev in ev_all}
            self.assertIn("2027-04-30", dates)
            self.assertIn("2027-05-20", dates)
            self.assertIn("2029-04-30", dates)
            self.assertIn(("PUBLIC_INSPECTION_14D", "2027-05-14"), ev_pairs)
            self.assertIn(("PUBLIC_PAYMENT_5BD", "2027-05-21"), ev_pairs)
            self.assertIn(("PUBLIC_INSPECTION_14D", "2027-06-03"), ev_pairs)
            self.assertIn(("PUBLIC_PAYMENT_5BD", "2027-06-10"), ev_pairs)
            ics_bytes = export_contract_deadlines_ics_bytes(ev_all, "2026-12-01", "0" * 64)
            for line in ics_bytes.splitlines():
                self.assertLessEqual(len(line), 75)

            norm = _normalize_audit_export_payload(
                {
                    "comparison": cmp_res,
                    "risk_radar": {"ranked_documents": [risk_rfp, risk_cost], "total_documents_scanned": 2},
                    "deadline_radar": {"timeline_events": ev_all, "total_events": len(ev_all)},
                    "include_risk_radar": True,
                    "include_deadline_radar": True,
                    "reference_date": "2026-12-01",
                }
            )
            x1 = canonicalize_ooxml_zip_bytes(export_audit_report_xlsx_bytes(norm))
            x2 = canonicalize_ooxml_zip_bytes(export_audit_report_xlsx_bytes(norm))
            self.assertEqual(hashlib.sha256(x1).hexdigest(), hashlib.sha256(x2).hexdigest())

    def test_public_subcontract_linkage_small_amount_and_short_term_exemptions(self):
        # 1) <= 100M KRW small-contract exemption (Subcontracting Act Art. 3(4) & Decree Art. 3(4))
        small = evaluate_subcontract_linkage_bounds(78_500_000, 28_000_000, 0.20, contract_duration_days=180)
        self.assertTrue(small["raw_material_share_meets_10pct"])
        self.assertTrue(small["linkage_small_amount_exempt_le_100m"])
        self.assertFalse(small["statutory_linkage_mandated_10pct"])
        self.assertEqual(small["esc_or_linkage_adjustment_krw"], 0)
        self.assertEqual(small["agreed_linkage_reference_adjustment_krw"], 5_600_000)
        self.assertIn("시행령 제3조 제4항", small["linkage_exemption_warning"])

        # 2) <= 90d short-term exemption (Decree Art. 3(3))
        short = evaluate_subcontract_linkage_bounds(300_000_000, 100_000_000, 0.20, contract_duration_days=90)
        self.assertTrue(short["linkage_short_term_exempt_le_90d"])
        self.assertFalse(short["statutory_linkage_mandated_10pct"])
        self.assertIn("시행령 제3조 제3항", short["linkage_exemption_warning"])

        # 3) > 100M & > 90d standard mandatory linkage
        mand = evaluate_subcontract_linkage_bounds(300_000_000, 100_000_000, 0.20, contract_duration_days=180)
        self.assertTrue(mand["statutory_linkage_mandated_10pct"])
        self.assertTrue(mand["private_linkage_triggered"])
        self.assertEqual(mand["esc_or_linkage_adjustment_krw"], 20_000_000)
        self.assertEqual(mand["linkage_exemption_warning"], "")

    def test_stage10_mold_moq_exclusion_and_c4_nl_parameter_backfill(self):
        # 1) Deterministic C4 NL backfill recovers all 4 fields even when a 4B model emits args={}
        q_link = (
            "하도급 계약금액 7,850만 원, 계약기간 180일, 주요 원재료비 2,800만 원, "
            "원재료 상승률 20%일 때 납품대금 연동제 법정 의무 적용 여부와 1억 원 이하 소액 예외 및 합의 참고 조정액을 판정해 줘"
        )
        filled, notes = backfill_c4_manufacturing_args_from_query({}, q_link)
        self.assertEqual(filled["contract_amount_krw"], 78_500_000)
        self.assertEqual(filled["raw_material_cost_krw"], 28_000_000)
        self.assertAlmostEqual(filled["raw_material_price_change_rate"], 0.2, places=6)
        self.assertEqual(filled["contract_duration_days"], 180)
        self.assertEqual(len(notes), 4)

        # Existing LLM-extracted non-None values must never be overwritten by backfill
        partial, partial_notes = backfill_c4_manufacturing_args_from_query({"contract_amount_krw": 90_000_000}, q_link)
        self.assertEqual(partial["contract_amount_krw"], 90_000_000)
        self.assertEqual(partial["raw_material_cost_krw"], 28_000_000)
        self.assertEqual(len(partial_notes), 3)

        # Backfilled args unpack cleanly into the public C4 L3 oracle
        l3_res = evaluate_subcontract_linkage_bounds(**filled)
        self.assertAlmostEqual(l3_res["raw_material_cost_share"], 0.3567, places=4)
        self.assertEqual(l3_res["agreed_linkage_reference_adjustment_krw"], 5_600_000)
        self.assertTrue(l3_res["linkage_small_amount_exempt_le_100m"])
        self.assertFalse(l3_res["statutory_linkage_mandated_10pct"])

        # 2) Stage 10 excludes unasked mold/MOQ baseline fields on pure linkage queries and formats KRW/ratio directive
        combined_result = dict(l3_res)
        combined_result["unamortized_mold_claim_krw"] = 18_000_000
        combined_result["moq_net_expected_profit_krw"] = -2_875_000
        l3_run = {
            "func": "evaluate_esc_mold_moq_and_csha_bounds",
            "title": "납품대금 연동제·금형·MOQ 결정론적 계산기",
            "resolved_args": filled,
            "result": combined_result,
        }
        pv_omit = verify_generated_answer_integrity(
            answer_text="[근거 자산 #1] 하도급법 제3조 제4항 및 시행령 제3조 제4항에 따라 1억 원 이하 소액계약은 연동제 의무 적용 제외 대상입니다.",
            query_text=q_link,
            top_hits=[{"doc_id": "20261107-manufacturing", "title": "연동제", "digest": "하도급법 제3조 제4항 시행령 제3조 제4항"}],
            l3_runs=[l3_run],
        )
        self.assertFalse(pv_omit["passed"])
        self.assertNotIn("unamortized_mold_claim_krw", pv_omit["violations"][0])
        self.assertNotIn("unamortized_mold_claim_krw", pv_omit["correction_prompt"])
        self.assertNotIn("moq_net_expected_profit_krw", pv_omit["correction_prompt"])
        self.assertIn("[필수 인용 핵심 수치 교정", pv_omit["correction_prompt"])
        self.assertIn("0.3567 (35.67%)", pv_omit["correction_prompt"])
        self.assertIn("5,600,000원 (560만 원)", pv_omit["correction_prompt"])

        # 3) Explicit 금형/유치권 query retains unamortized_mold_claim_krw in Stage 10 requirements
        pv_mold = verify_generated_answer_integrity(
            answer_text="[근거 자산 #1] 민법 제320조 금형 유치권이 성립합니다.",
            query_text="금형 잔존가치 유치권 청구 가능액 계산해 줘",
            top_hits=[{"doc_id": "20261107-manufacturing", "title": "금형", "digest": "민법 제320조 유치권"}],
            l3_runs=[l3_run],
        )
        self.assertFalse(pv_mold["passed"])
        self.assertIn("unamortized_mold_claim_krw", pv_mold["correction_prompt"])

        # 4) Citing both 35.67% and 5,600,000원 alongside statutory exemption passes Stage 10 100%,
        #    even when statutory '10%' and '1억 원' do not appear in query_text/digest (no false collision vs contract_duration_days=180)
        pv_ok = verify_generated_answer_integrity(
            answer_text=(
                "[근거 자산 #1] 주요 원재료 비중은 35.67%(0.3567)로 10% 이상이나, 하도급법 제3조 제4항 및 시행령 제3조 제4항에 따라 "
                "1억 원 이하 소액계약(7,850만 원)은 납품대금 연동제 법정 의무 적용 제외 대상입니다. "
                "당사자 합의 연동 참고 조정액은 5,600,000원(560만 원)입니다."
            ),
            query_text="하도급 계약금액 7,850만 원, 계약기간 180일, 주요 원재료비 2,800만 원, 상승률 20% 연동제",
            top_hits=[{"doc_id": "20261107-manufacturing", "title": "연동제", "digest": "하도급법 제3조 제4항 시행령 제3조 제4항"}],
            l3_runs=[l3_run],
        )
        self.assertTrue(pv_ok["passed"], pv_ok["violations"])

    def test_stage19_risk_radar_scales_linearly_on_large_documents(self):
        import time

        # Non-SW / non-lease base block exercises the former O(N^2) raw_text full-scan worst case
        base_block = (
            "제1조 본 계약은 일반 제조 부품 납품 조건을 규정한다.\n"
            "제2조 납품대금 지급기일은 검수 완료 후 90일로 한다.\n"
            "제3조 지연이자는 지급하지 아니한다.\n"
            "제4조 검수 기간은 납품 통지 후 30일로 정한다.\n"
            "제5조 지체상금은 1일당 0.3%이며 총액 상한 없음으로 한다.\n"
            "제6조 일반 품질 기준 및 포장 사양은 별첨 도면에 따른다.\n"
        ) * 4

        small_doc = base_block * 10
        large_doc = base_block * 50

        # Warm-up regex cache before timing
        ref = evaluate_document_statutory_and_toxic_risks("ref", "ref.docx", base_block)

        t0 = time.perf_counter()
        res_small = evaluate_document_statutory_and_toxic_risks("s", "small.docx", small_doc)
        dt_small = time.perf_counter() - t0

        t1 = time.perf_counter()
        res_large = evaluate_document_statutory_and_toxic_risks("l", "large.docx", large_doc)
        dt_large = time.perf_counter() - t1

        # Exact semantic parity between 1x, 10x, and 50x documents
        self.assertEqual(res_small["risk_score"], ref["risk_score"])
        self.assertEqual(res_large["risk_score"], ref["risk_score"])
        self.assertEqual(res_large["findings_count"], ref["findings_count"])

        # 5x input growth: O(N) stays ~5x whereas O(N^2) explodes to ~25x
        ratio = dt_large / max(dt_small, 1e-6)
        self.assertLess(
            ratio,
            12.0,
            f"Expected linear scaling (<12x for 5x size), got {ratio:.2f}x ({dt_small*1000:.2f}ms -> {dt_large*1000:.2f}ms)",
        )
        self.assertLess(dt_large, 0.25, f"50x scan took {dt_large*1000:.2f}ms (>250ms budget)")

        # Hoisted whole-document context flags must preserve SW warranty and lease exclusion detection
        ctx_doc = (
            "본 문서는 공공 AI 플랫폼 제안요청서 및 백화점 입점 매장 임대차 조건을 포함한다.\n"
            "하자담보책임 기간은 검수일로부터 3년으로 한다.\n"
            "백화점 내 전대차 점포에 대한 권리금은 인정하지 아니한다.\n"
        )
        ctx_res = evaluate_document_statutory_and_toxic_risks("ctx", "ctx.docx", ctx_doc)
        rule_ids = {f["rule_id"] for f in ctx_res["findings"]}
        self.assertIn("PUBLIC_SW_EXCESSIVE_WARRANTY_OVER_1Y", rule_ids)
        self.assertIn("COMMERCIAL_LEASE_GOODWILL_EXCLUSION_ZONE", rule_ids)
        self.assertIn("COMMERCIAL_LEASE_ILLEGAL_RIGHTS_WAIVER", rule_ids)


if __name__ == "__main__":
    unittest.main(verbosity=2)
