# Sovereign Offline AI Fortress — Open Core (`0 pip dependencies`)

Pure-Python (`3.10+` standard library only) document parsers, deterministic cross-format 1:1 Delta comparator, Korean statutory toxic-clause & deadline radars, deterministic OOXML/ICS exporters, Stage-10 post-generation numeric/citation verifier, and exact binomial 3-track LLM evaluation harness extracted from **Sovereign Offline AI Fortress v3.0**.

- **Live Architecture Portfolio & Case Study Lab**: [https://tejo1990.github.io/](https://tejo1990.github.io/)
- **External Dependencies (`pip`)**: **`0`** (`zipfile`, `xml.etree.ElementTree`, `struct`, `zlib`, `re`, `math`, `json`, `urllib`)
- **License**: MIT (Layer-A public open core; hardware-bound runtime DRM/private corpus omitted by design)

## Included Modules

| Module | Capabilities |
| :--- | :--- |
| `sovereign_open_core/parsers.py` | Zero-dependency `.xlsx` (merged headers, `<rPh>` ruby stripping, formulas, Excel 1900 dates), `.docx` (WordprocessingML redline-safe `<w:del>` / `<w:trPr><w:del/>` exclusion + `footnotes.xml`), `.hwpx`, `.hwp` v5 (OLE2 CFBF + zlib), and `.pptx` parsers |
| `sovereign_open_core/audit_pipeline.py` | Cross-format 1:1 item-code Delta comparator (Stage 17), Korean Subcontracting/Civil Act toxic-clause Risk Radar (Stage 19), contract & derived statutory D-Day Radar + RFC 5545 `<=75B` UTF-8 `.ics` exporter (Stage 21), and pure-Python `.docx` + 5-Sheet `.xlsx` audit report exporters with canonicalized ZIP timestamps for reproducible SHA-256 hashes (Stages 18/20/22) |
| `sovereign_open_core/post_verifier.py` | Stage-10 deterministic post-generation verifier (`[근거 자산 #k]` bounds, statutory article grounding, compound Korean KRW parsing `10억 5,000만 원`, negative currency `-$` normalization, `YYYYMMDD-*` vault doc ID & calendar date exclusion, 7-flag L3 boolean polarity cross-verification with clause-level hypothetical exemption, and unconditional `ZERO_DIGIT_SHIFT_10X` guard) + KRW 10x input guard |
| `sovereign_open_core/demo_samples.py` | Synthetic public-safe generator creating all 6 Case 1–3 files with canonicalized ZIP timestamps: Case 1 (`.xlsx`/`.docx`), Case 2 Defense/Mfg NDA (`.pptx` `vMerge` + notes / `.xlsx`), and Case 3 Public Procurement RFP (`KS X 6101` `.hwpx` nested `<hp:tbl>` / 2-sheet `.xlsx`) |
| `eval_harness/eval_local_llm_vs_vault.py` | 3-Track local LLM evaluation harness (`Track A` bare vs `Track C` 2-stage loop vs `Track B` L2+L3+Stage-10), `math.comb` exact two-sided binomial sign test, `reasoning_content` / `--no-think` support, and prompt jargon-leakage validator |
| `eval_harness/public_l3_oracles.py` | Sample public Korean statutory deterministic L3 calculators (Commercial Lease Protection Act & Subcontracting Act) |

## Quickstart (Zero `pip install`)

```bash
git clone https://github.com/tejo1990/sovereign-fortress-open-core.git
cd sovereign-fortress-open-core
python -X utf8 -m unittest discover -v
```

Generate synthetic demo documents (virtual corporations only; Case 1, Case 2, Case 3, or `all` 6 files) locally:

```bash
python -X utf8 -m sovereign_open_core.demo_samples --case all --out-dir ./demo_samples
```
