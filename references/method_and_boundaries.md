# Methodology, Six-Direction Coverage, and Comparison Boundaries

## 1. Core Architectural Innovation

Standard LLM-based slide generation treats paper-to-PPT as a single-shot summarization-plus-rendering prompt, which systematically fails on academic rigor, template fidelity, and layout hygiene. This Skill decomposes the problem into a **deterministic, closed-loop 4-stage pipeline**:

```
[Actual /input Files]
        │
        ▼
(1) extract_paper.py ──► Grounded Paper Extract + Evidence-Typed Figure/Table Registry
                         + Cropped Paper Figures + Numeric Index + Template Safe-Zone Spec
                         + System Font Discovery (fc-list)
        │
        ▼
(2) Agent Structural Rewriting ──► /app/work/slide_plan.json
                                   (Assertion Titles, Narrative Spine, Separated Speaker Notes,
                                    Slide-Level Evidence Mapping & Attribution)
        │
        ▼
(3) build_pptx.py ──► Editable .pptx (python-pptx template/starting-deck preservation
                      + stdlib OOXML fallback) + evidence_map.{json,md} + speaker_notes.md
        │
        ▼
(4) render_and_audit.py ──► Real LibreOffice PDF + PNG Previews + 8-Gate Automated Audit
        │                                       │
        └─────── Surgical Repair Pass ◄─────────┘ (fix CRITICAL / WARNING findings)
        │
        ▼
(5) package_result.py ──► Schema-Verified /app/output/result.json (dynamic output_contract)
```

---

## 2. Coverage Across All Six Challenge Breakthrough Directions

1. **论文主线提取 (Narrative Spine Extraction)**:
   - Rewrites linear paper prose into a discrete claim arc calibrated to `audience`, `duration_minutes`, and `slide_count` using reusable outline templates (`templates/outline_lightning_5min.json`, `outline_conference_10min.json`, `outline_seminar_20min.json`).
   - Enforces assertion-style `action_title` per slide; Gate 1 flags empty or generic label titles (`"Results"`, `"方法"`).
2. **页结构与信息分层 (Slide Structure & Information Hierarchy)**:
   - Enforces two-level scannable bullets (`bold_prefix` + concise claim + optional subpoints) paired with structured visuals (`image`, native `table`, `metric_cards`, `pipeline_steps`, `two_column_compare`).
   - Gate 4 enforces CJK+Latin visual-width overflow prediction and density thresholds to block paragraph-pasting.
3. **图表引用与证据保留 (Figure Citation & Evidence Provenance)**:
   - `extract_paper.py` constructs a ground-truth **Figure/Table Registry** with automatic evidence-type classification (`experimental_data`, `schematic_or_architecture`, `qualitative_example`, `experimental_table`, `table_setup_or_metadata`), crops both embedded rasters AND vector-drawn PDF figures anchored to captions, and indexes every quantitative value+unit with page context.
   - Gate 5 & Gate 6 deterministically catch ghost citations (`Fig. 9` when only `Fig. 1–5` exist), schematic-as-data conflation, missing prior-work attribution, and ungrounded or unit-swapped numbers.
4. **讲解逻辑与备注 (Speaker Logic & Separated Notes)**:
   - Enforces four-part structured speaker notes (`transition`, `emphasis_and_conditions`, `time_budget_sec`, `qa_backup`) written directly into PowerPoint's native Notes Pane (`notesSlides`) and exported to `speaker_notes.md`.
   - Gate 7 computes mixed Latin-word + CJK-bigram containment overlap between slide text and speaker notes to catch verbatim bullet duplication.
5. **模板约束与版面适配 (Template Constraints & Layout Adaptation)**:
   - Inspects actual `.pptx` template masters, slide dimensions, layouts, placeholder bounds, theme color schemes (`dk1`/`lt1`/`dk2`/`accent1`..`accent6`), and reserved footer zones.
   - Supports **both** fresh template instantiation (cleaning boilerplate slides without damaging masters/footers) AND surgical starting-deck adaptation (`keep`/`edit`/`replace`/`add`/`drop` with full `change_records`).
   - Handles long titles (auto-fit up to 2 lines), multi-figure side-by-side layouts (`visual` + `visual_secondary`), and large tables (proportional CJK/Latin column widths).
6. **导出渲染与可编辑性 (Export Rendering & Editability)**:
   - Discovers installed fonts via `fc-list` and resolves metric-compatible substitutions (`Calibri` -> `Carlito`/`Liberation Sans`; CJK -> `Noto Sans CJK SC`/`WenQuanYi Zen Hei`) before building.
   - Exports real PDF and 150-DPI PNG previews via headless LibreOffice (`soffice`) + `pdftoppm`/`pymupdf`, verifies OOXML editability (real `<a:t>` runs, native `<a:tbl>` tables, valid media rels), and runs PIL pixel checks for blank slides and edge clipping.

---

## 3. Scope Boundaries & Comparison Against Existing Approaches

| Dimension | Generic Commercial PPT Generators | Manual Academic Workflow | Unassisted Baseline Agent | This Skill (`paper-to-academic-ppt`) |
|---|---|---|---|---|
| **Narrative rewriting** | Summarizes text into marketing templates; loses scientific caveat hierarchy | High quality when expert invests 3–6 hours | Often cuts paper paragraphs sequentially into slides | Enforces claim-driven spine + audience/duration pacing templates |
| **Figure/Table fidelity** | Frequently hallucinates decorative stock graphics or drops figure numbers | Accurate if manually cropped & checked | Prone to ghost citations, schematic-as-data errors, or skipped figures | Automated caption-anchored figure crop + Evidence-Type Registry + Gate 5/6 audit |
| **Template & starting-deck fidelity** | Forces proprietary platform themes; poor enterprise/conference template support | Exact, but tedious manual resizing | Frequently builds blank `Presentation()` ignoring template masters/footers | Preserves actual master/theme/dimensions/footer zones; supports surgical starting-deck editing |
| **Speaker notes** | Often absent or repeats slide bullets verbatim | Often omitted under deadline pressure | Frequently missing or copies slide bullets | Structured 4-part notes + quantitative Gate 7 anti-duplication audit |
| **Cross-machine render stability** | Cloud-only; font drift on export | Manual trial-and-error in PowerPoint/LibreOffice | Rarely checks installed fonts or inspects rendered PNGs | `fc-list` font resolution + headless LibreOffice PDF/PNG + PIL edge/blank audit |
| **Explicit non-goals** | — | — | — | Does **not** perform independent scientific peer review, re-plot raw experimental datasets, or polish original manuscript prose. |
