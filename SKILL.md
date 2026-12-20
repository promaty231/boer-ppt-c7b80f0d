---
name: paper-to-academic-ppt
description: Convert a research paper and given audience/duration/slide-count/template constraints into a narrative-structured, evidence-traceable, fully editable academic PPTX presentation with separated speaker notes, page-level provenance mapping, real PDF/PNG rendered previews, and an automated 8-gate grounding and layout audit. Use whenever asked to create or adapt an academic presentation (.pptx) from a paper PDF/TeX/Markdown source or starting deck.
---

# Academic Paper-to-PPT Skill (`paper-to-academic-ppt`)

## Purpose & Core Principle

Transform a continuous research paper into a **discrete, claim-driven, evidence-grounded, editable academic slide deck**—never a paragraph-cut copy of the paper. Every content slide must carry **one testable assertion**, point to **verifiable source evidence** (exact file, page, section, figure/table ID, verbatim numbers/units, evidence type, and attribution), respect the **provided template or starting deck**, carry **separated speaker notes**, and pass **real PDF/PNG rendering + 8-gate automated auditing**.

> **Grounding Rule (Non-Negotiable):** Read the actual input files in `/input` (PDF, TeX, Markdown, CSV, template `.pptx`, starting deck `.pptx`). Never infer or fabricate scientific claims, numbers, units, or figure references from metadata/domain labels or prior knowledge.

---

## Script Locations

When installed by Harbor, scripts live at `/skills/weekly-skill/scripts/`. (If invoked outside Harbor, substitute the directory containing this `SKILL.md`.)

| Script | Role |
|---|---|
| `scripts/extract_paper.py` | Inventories `/input`, parses `case.json` + `task.md`, extracts paper pages/sections/Figure-Table registry (with `schematic` vs `experimental_data` classification)/numeric index/cropped figure PNGs, inspects template/starting-deck layouts & safe zones, and discovers installed fonts via `fc-list`. |
| `scripts/build_pptx.py` | Builds an editable `.pptx` (preserving template masters/layouts/theme/footers or surgically editing a starting deck) via `python-pptx` (with pure-stdlib OOXML fallback), plus `evidence_map.json`, `evidence_map.md`, `speaker_notes.md`, and `build_manifest.json`. |
| `scripts/render_and_audit.py` | Renders `.pptx` -> `.pdf` (LibreOffice headless) -> `previews/*.png` (`pdftoppm` / `pymupdf`) and executes the deterministic **8-Gate Quality & Grounding Audit** (spine, OOXML editability, bounds/collisions/template size, CJK+Latin text overflow, ghost-citation & schematic-as-data detection, numeric/unit grounding, speaker-note anti-duplication, pixel blank/edge-clip checks). |
| `scripts/package_result.py` | Packages `/app/output/result.json`, verifying every deliverable on disk, deriving honest `status`, aggregating `sources`/`uncertainty`/`change_records`, and binding every required key in `case.json`'s `output_contract`. |

---

## Standard End-to-End Workflow (Target: 8–12 Model Turns)

### Step 1 — Grounded Extraction (1 command)

Run `extract_paper.py` first to inspect all actual inputs, template/starting-deck geometry, paper figures/tables/numbers, anomalies, and available fonts/tools:

```bash
python /skills/weekly-skill/scripts/extract_paper.py \
  --case-dir /input \
  --work-dir /app/work
```

Read `/app/work/case_brief.json`, `/app/work/template_spec.json`, and `/app/work/paper_extract.json` (sections, `figures_and_tables`, `extracted_images`, `anomalies`, and full page text).
- Check `task_mode`:
  - `create_from_template`: use `--template <path>` when building.
  - `adapt_starting_deck`: inspect `template_spec.json["starting_deck"]["existing_slides"]` carefully! Audit every existing slide against the actual paper for wrong figure IDs, altered numbers/units, schematic-as-data errors, overflow, or missing notes, then plan surgical `keep` / `edit` / `replace` / `add` / `drop` operations.
  - `create_fresh`: no template provided; use verified installed fonts from `env_info.json`.
- If a PDF figure caption exists without a clean crop (e.g., complex multi-panel or rotated figure), visually inspect the PDF page or crop cleanly with `pymupdf`/`pdftoppm` into `/app/work/figures/`.

### Step 2 — Structural Rewriting into `/app/work/slide_plan.json`

Do **NOT** copy abstract/section paragraphs sequentially onto slides. Rewrite into a **claim-driven narrative spine** calibrated to the case's exact `audience`, `duration_minutes`, `slide_count`, and `language` (see reusable outlines in `templates/outline_*.json` and full schema in `schemas/slide_plan.schema.json`):

1. **Spine Calibration**:
   - Cover Title -> Motivation / Real Problem -> Prior-Work Gap & Research Question -> Core Method Overview -> Method Mechanism/Detail (if slide budget allows) -> Experimental Setup & Conditions -> Main Quantitative Results -> Ablation / Analysis -> Limitations & Boundaries -> Conclusion & Takeaways.
   - Match exact `slide_count` / `[min_slides, max_slides]` and allocate `speaker_notes.time_budget_sec` so the total matches `duration_minutes`.
2. **One Assertion Per Slide**:
   - Every non-title slide MUST have a concise **assertion `action_title`** (1–2 lines stating the scientific takeaway, NEVER generic `"Method"` / `"Results"` / `"实验结果"`).
   - Keep body text scannable: **<= 5 top-level bullets**, **<= 15 words or <= 32 CJK chars per bullet**, **<= 95 words / <= 200 CJK chars per slide**.
3. **Strict Evidence & Figure-Type Grounding**:
   - Every non-title slide MUST populate `evidence_mapping` with `{source_file, page, section, figure_or_table_id, evidence_type, attribution, verbatim_evidence}`.
   - **Exact Figure/Table IDs**: Only cite `Fig. X` / `Table Y` verified in `paper_extract.json["figures_and_tables"]`.
   - **Never conflate schematics with experimental data**: If a figure's caption describes an architecture/pipeline/workflow, tag `evidence_type: "schematic_or_architecture"` (or `"conceptual_diagram_from_text"` for editable `pipeline_steps`), NEVER `"experimental_data"`.
   - **Never misattribute prior work**: Tag baseline/literature numbers as `attribution: "prior_work"` and explicitly label baselines vs. this paper's method on the slide.
   - **Preserve verbatim numbers & units**: Keep exact precision, sign, error bars (`±`), and units (`%`, `pp`, `ms`, `GB`, `p < 0.01`, etc.).
4. **Separated-Channel Speaker Notes**:
   - Structure `speaker_notes` as `{transition, emphasis_and_conditions, time_budget_sec, qa_backup}`.
   - **Do NOT repeat on-slide bullets verbatim.** Use notes for slide-to-slide transitions, experimental conditions/sample sizes/caveats omitted from the slide, and anticipated Q&A answers with exact section/table/page pointers.

### Step 3 — Build Early Editable Deliverable + Companion Artifacts

Run `build_pptx.py` to write `/app/output/presentation.pptx` (or the exact filename required by `case.json`/`task.md`) along with `evidence_map.json`, `evidence_map.md`, `speaker_notes.md`, and `build_manifest.json`:

```bash
python /skills/weekly-skill/scripts/build_pptx.py \
  --plan /app/work/slide_plan.json \
  --output /app/output/presentation.pptx \
  --template-spec /app/work/template_spec.json \
  --evidence-dir /app/output
# Add --template <template_path> if task_mode == create_from_template
# Add --starting-deck <deck_path> if task_mode == adapt_starting_deck
```

### Step 4 — Real Render (PDF + PNG Previews) & 8-Gate Automated Audit

```bash
python /skills/weekly-skill/scripts/render_and_audit.py \
  --pptx /app/output/presentation.pptx \
  --plan /app/work/slide_plan.json \
  --paper-extract /app/work/paper_extract.json \
  --case-brief /app/work/case_brief.json \
  --template-spec /app/work/template_spec.json \
  --output-dir /app/output \
  --audit-out /app/work/audit_report.json
```

### Step 5 — Inspect Audit & Previews, Then Execute Surgical Repair

1. Read `/app/work/audit_report.json`. Fix **every `CRITICAL` finding** and address meaningful `WARNING` findings:
   - `TEXT_OVERFLOW_RISK` / `HIGH_TEXT_DENSITY` / `FOOTER_ZONE_OVERLAP` -> tighten bullets, split long phrases, move details to speaker notes.
   - `SHAPE_COLLISION` / `OUT_OF_BOUNDS` -> switch to balanced split visual layout or shorten title.
   - `GHOST_CITATION` / `SCHEMATIC_AS_DATA` / `UNGROUNDED_NUMBERS` -> verify exact paper text in `paper_extract.json` and correct immediately.
   - `NOTES_DUPLICATE_SLIDE` -> rewrite notes to focus on transition + conditions + Q&A backup.
2. Inspect rendered PNG previews in `/app/output/previews/` (checking visual balance, readable font sizes, uncropped figures, intact template header/footer).
3. Record repairs in `slide_plan.json["change_records"]`, then re-run `build_pptx.py` and `render_and_audit.py` until `CRITICAL == 0`.

### Step 6 — Package Final Harbor `result.json`

```bash
python /skills/weekly-skill/scripts/package_result.py \
  --output-dir /app/output \
  --plan /app/work/slide_plan.json \
  --pptx /app/output/presentation.pptx \
  --case-brief /app/work/case_brief.json \
  --paper-extract /app/work/paper_extract.json \
  --audit-report /app/work/audit_report.json \
  --render-report /app/output/render_report.json \
  --build-manifest /app/output/build_manifest.json
```

Check `unmapped_contract_keys` in the stdout JSON; if the case's `output_contract` specifies custom fields, pass them via `--extra-json /app/work/extra_contract.json` and re-run `package_result.py`.

---

## Exception & Edge-Case Handling Matrix

| Failure / Anomaly | Detection | Required Handling |
|---|---|---|
| **PDF encrypted / password-protected** | `paper_extract.json["anomalies"]` (`encrypted_pdf`) | Never fabricate content. Check if `.tex`/`.md`/`.txt` alternate sources exist in `/input`; if none exist, emit honest `status: "failed"` (or `"partial"`) in `result.json` documenting the encryption block. |
| **Scanned PDF / image-only pages** | `scanned_or_image_page` anomaly | `extract_paper.py` auto-invokes `tesseract` OCR when available; always record OCR usage and possible transcription error in `uncertainty`. |
| **Figure unextractable (vector/composite)** | Missing crop or low quality | Use `pymupdf` caption-region crop or render page at 180 DPI and crop exact figure bounding box. If still unreadable, render an honest editable placeholder citing exact `Fig. X (p. Y)` and log in `uncertainty`. Never fabricate a fake plot. |
| **Formula rendered as image** | `possible_formula_as_image` anomaly | Crop the formula region from the PDF rather than guessing symbols, or summarize the conceptual role accurately and log exact `Eq. (N)` / page in `uncertainty`. |
| **Missing template font** | `template_spec.json["font_resolution"]` (`substituted: true`) | Map to metric-compatible installed font (`Calibri` -> `Carlito`/`Liberation Sans`; CJK -> `Noto Sans CJK SC`/`WenQuanYi Zen Hei`) and record exact substitution in `render_report.json` and `uncertainty`. |
| **Insufficient template placeholders** | `template_spec.json["layouts"]` | Inherit slide master/theme/margins/footer zone safely; place editable text/table/image shapes strictly above `footer_reserved_top_in` without overwriting master logos or page numbers. |
| **Slide count exceeds limit** | `SLIDE_COUNT_OVER` in Gate 1 | Compress deterministically: merge secondary ablations into 1 comparative slide, move deep hyperparameters/proofs to `speaker_notes.qa_backup`, and preserve the core Problem -> Method -> Results -> Limitations spine within the exact budget. |

---

## Output Verification Checklist

Before finishing, verify `/app/output/` contains:
- Editable `.pptx` (matching required filename, valid OOXML, real editable text/tables/notes)
- Rendered `.pdf` + `previews/*.png` (when LibreOffice is available; otherwise honest status in `render_report.json`)
- `evidence_map.json` + `evidence_map.md` (100% content-slide provenance coverage)
- `speaker_notes.md` (separated, timed script)
- `render_report.json` (tool versions, font substitutions, visual checks, audit counts)
- `result.json` (`case_id`, all `output_contract` fields, honest `status`, `sources`, `uncertainty`, `change_records`)
