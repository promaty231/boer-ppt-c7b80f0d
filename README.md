# `paper-to-academic-ppt` — Evidence-Grounded Academic Paper-to-PPTX Skill

A reusable Agent Skill that transforms research papers (PDF, TeX, Markdown, or research materials) and concrete presentation constraints (audience, duration, slide count, editable `.pptx` template, or starting deck) into a **narrative-structured, provenance-traceable, fully editable academic presentation** with real PDF/PNG rendered previews and an automated 8-gate grounding & layout audit.

---

## Package Inventory

| Path | Description |
|---|---|
| `SKILL.md` | Agent entry point with YAML frontmatter, step-by-step workflow, grounding rules, and exception matrix. |
| `SUBMISSION.md` | Challenge submission report covering **好任务 / 好作品 / 好效果**. |
| `scripts/extract_paper.py` | Multi-backend paper extractor (PyMuPDF/pypdf/pdftotext + Tesseract OCR fallback), evidence-typed Figure/Table Registry, caption-anchored figure cropper, numeric claim indexer, template/starting-deck OOXML inspector, and `fc-list` font discovery. |
| `scripts/build_pptx.py` | Template-preserving & starting-deck-aware editable `.pptx` generator (`python-pptx` primary engine + pure-stdlib OOXML fallback), plus `evidence_map.{json,md}`, `speaker_notes.md`, and `build_manifest.json`. |
| `scripts/render_and_audit.py` | Headless LibreOffice PDF + PNG renderer and 8-gate quality/grounding/typography/visual auditor. |
| `scripts/package_result.py` | Dynamic `output_contract`-compliant Harbor `result.json` packager & deliverable verifier. |
| `schemas/slide_plan.schema.json` | JSON schema for the intermediate `slide_plan.json`. |
| `schemas/result_contract.schema.json` | JSON schema for `/app/output/result.json`. |
| `templates/outline_*.json` | Reusable narrative outline templates for 5-min lightning, 10-min conference, and 15–20 min seminar talks. |
| `templates/evidence_map_template.csv` | Reusable page-level evidence mapping CSV template. |
| `references/method_and_boundaries.md` | Architecture, 6-direction coverage, and comparison vs. alternatives. |
| `references/quality_rubric.md` | Deterministic 8-gate audit thresholds and severities. |
| `examples/minimal_example.md` | Illustrative minimal input, CLI invocation, `slide_plan.json`, and output structure. |

---

## Dependencies & Runtime Requirements

- **Required**: Python >= 3.9 (standard library only suffices for text sources, OOXML template inspection, fallback `.pptx` building, OOXML auditing, and `result.json` packaging).
- **Recommended (preinstalled in Harbor `environment/resources.yaml`)**:
  - `python-pptx` (full master/layout/theme/placeholder preservation & starting-deck editing)
  - `pymupdf` (`fitz`) or `pypdf` / `pdftotext` (PDF text extraction + vector figure region cropping)
  - `Pillow` (`PIL`) (image aspect-ratio inspection + pixel-level blank/edge-clip checks)
  - `libreoffice` (`soffice`) + `pdftoppm` (real `.pptx` -> `.pdf` -> `.png` rendering)
  - `tesseract` (automatic OCR fallback on scanned PDF pages)
  - `fontconfig` (`fc-list`) (installed font discovery & metric-compatible substitution)

---

## Scope, Limitations & Maintenance

- **In scope**: Paper narrative restructuring, audience/duration/slide-count calibration, template-preserving & starting-deck-adapting `.pptx` construction, figure/table citation alignment, schematic-vs-data classification, numeric/unit grounding audit, separated speaker notes, and PDF/PNG render verification.
- **Out of scope**: Independent scientific critique/peer review, redrawing scientific data plots from raw CSV measurements, or polishing original manuscript prose.
- **Known limitations**:
  - Complex multi-column or rotated PDF figures without clean text captions may require manual crop coordinates (flagged cleanly in `paper_extract.json["anomalies"]`).
  - Password-protected/encrypted PDFs cannot be decrypted; the Skill reports an honest `failed`/`partial` status unless alternate `.tex`/`.md` sources are provided.
  - Pure-stdlib OOXML fallback preserves dimensions, theme colors, and safe fonts when `python-pptx` is absent, while full PowerPoint master-slide/logo inheritance requires `python-pptx`.
- **Version / Maintenance**: `v1.0.0` (2026). All scripts are self-contained UTF-8 Python 3 modules with deterministic CLI interfaces and zero external network dependencies.
