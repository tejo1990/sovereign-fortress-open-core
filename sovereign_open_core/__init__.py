"""Sovereign Offline AI Fortress v3.0 — Zero-Dependency Pure-Python Open Core."""
from .parsers import (
    _parse_docx_file_for_fts5,
    _parse_hwp_file_for_fts5,
    _parse_hwpx_file_for_fts5,
    _parse_pptx_file_for_fts5,
    _parse_xlsx_file_for_fts5,
)
from .audit_pipeline import (
    canonicalize_ooxml_zip_bytes,
    compare_two_documents_deterministic,
    evaluate_document_statutory_and_toxic_risks,
    export_audit_report_docx_bytes,
    export_audit_report_xlsx_bytes,
    export_contract_deadlines_ics_bytes,
    extract_document_contract_deadlines,
    _normalize_audit_export_payload,
)
from .post_verifier import (
    _correct_krw_magnitude_shifts_from_query,
    _extract_numeric_mentions,
    backfill_c4_manufacturing_args_from_query,
    verify_generated_answer_integrity,
)
