# Minimal Invocation Example (Illustrative Example Only)

> **Notice:** This document is a **minimal illustrative example** demonstrating the Skill's interface, commands, intermediate `slide_plan.json`, and output structure. It is **not** a formal test case or pre-generated evaluation answer.

---

## 1. Illustrative Input Directory (`/input`)

```text
/input/
├── case.json          # Case metadata, constraints (audience, 5 min, 6 slides), output_contract
├── task.md            # Human-readable task instructions
├── paper.pdf          # Source research paper PDF
└── conf_template.pptx # Conference master/layout template
```

Illustrative `case.json`:
```json
{
  "case_id": "example-demo-001",
  "audience": "Interdisciplinary ML & Systems Conference Session",
  "duration_minutes": 5,
  "min_slides": 5,
  "max_slides": 6,
  "language": "en",
  "paper_path": "paper.pdf",
  "template_path": "conf_template.pptx",
  "output_contract": {
    "required": [
      "case_id",
      "status",
      "deliverables",
      "slide_evidence_map",
      "render_and_version_record",
      "sources",
      "uncertainty",
      "change_records"
    ]
  }
}
```

---

## 2. Step-by-Step Commands

```bash
# Step 1: Extract grounded paper registry, cropped figures, template spec, and fonts
python /skills/weekly-skill/scripts/extract_paper.py \
  --case-dir /input \
  --work-dir /app/work

# Step 2: Author /app/work/slide_plan.json grounded in /app/work/paper_extract.json

# Step 3: Build editable PPTX + companion evidence map & speaker notes
python /skills/weekly-skill/scripts/build_pptx.py \
  --plan /app/work/slide_plan.json \
  --output /app/output/presentation.pptx \
  --template /input/conf_template.pptx \
  --template-spec /app/work/template_spec.json \
  --evidence-dir /app/output

# Step 4: Render PDF + PNG previews and execute the 8-Gate Audit
python /skills/weekly-skill/scripts/render_and_audit.py \
  --pptx /app/output/presentation.pptx \
  --plan /app/work/slide_plan.json \
  --paper-extract /app/work/paper_extract.json \
  --case-brief /app/work/case_brief.json \
  --template-spec /app/work/template_spec.json \
  --output-dir /app/output \
  --audit-out /app/work/audit_report.json

# Step 5: Package verified Harbor result.json
python /skills/weekly-skill/scripts/package_result.py \
  --output-dir /app/output \
  --plan /app/work/slide_plan.json \
  --pptx /app/output/presentation.pptx \
  --case-brief /app/work/case_brief.json \
  --paper-extract /app/work/paper_extract.json \
  --audit-report /app/work/audit_report.json
```

---

## 3. Illustrative `slide_plan.json` Slide Entry (Example Only)

```json
{
  "slide_index": 4,
  "role": "main_results",
  "kicker": "03 | MAIN RESULTS",
  "action_title": "Sparse Routing Cuts Inference Latency by 41.2% With <0.3 pp Accuracy Drop",
  "core_claim": "Proposed router reduces p95 latency from 28.4 ms to 16.7 ms while preserving 91.8% accuracy vs. dense baseline (92.1%).",
  "bullets": [
    {
      "bold_prefix": "Speedup:",
      "text": "p95 latency drops from 28.4 ms (Dense Baseline) to 16.7 ms (-41.2%)."
    },
    {
      "bold_prefix": "Accuracy parity:",
      "text": "91.8% vs. 92.1% dense baseline (-0.3 pp, within ±0.4 pp 95% CI)."
    },
    {
      "bold_prefix": "Memory relief:",
      "text": "Peak GPU VRAM falls from 14.6 GB to 9.2 GB on batch size 32."
    }
  ],
  "visual": {
    "type": "table",
    "headers": ["Method", "Acc (%)", "p95 Latency (ms)", "Peak VRAM (GB)"],
    "rows": [
      ["Dense Baseline (Prior Work)", "92.1", "28.4", "14.6"],
      ["Static Pruning (Prior Work)", "89.4", "19.8", "10.5"],
      ["Ours (Adaptive Sparse Router)", "91.8", "16.7", "9.2"]
    ],
    "highlight_rows": [2],
    "unit_note": "Evaluated on Benchmark-X test split, N=10,000, single A100 GPU",
    "source_ref": "Table 1, p. 6",
    "caption": "Main accuracy-efficiency trade-off vs. prior baselines",
    "evidence_type": "experimental_table"
  },
  "evidence_mapping": [
    {
      "source_file": "paper.pdf",
      "page": 6,
      "section": "Sec. 4.2",
      "figure_or_table_id": "Table 1",
      "evidence_type": "experimental_table",
      "attribution": "this_work",
      "verbatim_evidence": "Ours achieves 91.8% accuracy at 16.7 ms p95 latency and 9.2 GB VRAM vs. Dense Baseline 92.1% / 28.4 ms / 14.6 GB."
    }
  ],
  "speaker_notes": {
    "transition": "Having seen how the lightweight gating module selects active blocks, let us examine whether it actually improves end-to-end latency on real hardware.",
    "emphasis_and_conditions": "Emphasize that latency is measured end-to-end including routing overhead at batch size 32 in FP16, not theoretical FLOPs. Point out that the 0.3 percentage-point difference vs. the dense baseline is statistically indistinguishable under the 5-seed ±0.4 pp confidence interval.",
    "time_budget_sec": 70,
    "qa_backup": "If asked about batch size 1 latency, cite Appendix Table A2 (p. 11): speedup is 29.5% due to kernel launch overhead."
  }
}
```

---

## 4. Illustrative Output Structure (`/app/output`)

```text
/app/output/
├── presentation.pptx        # Fully editable deck preserving template master/layouts/theme
├── presentation.pdf         # Headless LibreOffice exported PDF
├── previews/
│   ├── slide_01.png         # 150-DPI rendered preview of every slide
│   └── ...
├── evidence_map.json        # Machine-readable slide-to-paper provenance map
├── evidence_map.md          # Human-readable traceability matrix
├── speaker_notes.md         # Complete timed presentation script
├── render_report.json       # Tool versions, font resolutions, visual checks, audit counts
├── build_manifest.json      # Builder engine, palette, fonts, and change records
└── result.json              # Harbor output_contract-compliant final manifest
```
