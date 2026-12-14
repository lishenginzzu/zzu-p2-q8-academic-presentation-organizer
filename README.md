# Academic Presentation Organizer Skill

`academic-presentation-organizer` organizes existing research materials into audience- and duration-calibrated, editable PowerPoint presentations with page-level evidence, structured speaker notes, four-axis Q&A preparation, Backup slides, and real PDF/PNG verification. It is a Skill and text-resource package, not a pre-written answer to an official competition case.

## 1. Package Contents

```text
submission/
├── SKILL.md
├── README.md
├── requirements.txt
├── GITHUB_URL.txt
├── scripts/
│   ├── env_and_input_probe.py       # Environment, input, template and early result checkpoint
│   ├── source_extractor.py          # Evidence text, anchors, figures and table/source extraction
│   ├── plan_validator.py            # Blocking schema/science/pacing/Q&A preflight
│   ├── deck_builder.py              # Editable PPTX build and starting-deck adaptation
│   ├── render_and_audit.py          # Real PDF/PNG rendering and final contract gate
│   ├── contract_utils.py            # Direct-map and schema-like output_contract handling
│   └── presentation_io.py           # Read-only POTX compatibility-copy handling
├── references/
│   ├── audience_profiles.yaml
│   ├── narrative_patterns.yaml
│   ├── evidence_and_claim_rubric.md
│   ├── qa_anticipation_framework.md
│   ├── visual_and_template_rules.md
│   ├── exception_handling_playbook.md
│   └── innovation_and_boundaries.md
├── schemas/presentation_plan.schema.json
├── examples/
│   ├── minimal_example_input.json
│   ├── minimal_example_source.md    # Explicitly synthetic evidence for the example
│   ├── minimal_example_plan.json
│   └── minimal_example_walkthrough.md
└── tests/test_skill_pipeline.py     # 14 synthetic regression tests
```

All submitted resources are UTF-8 text. Runtime PPTX/PDF/PNG outputs are generated outside the Skill package.

## 2. Dependencies and Compatibility

| Component | Role | Failure behavior |
| --- | --- | --- |
| Python `>=3.9` | Required | Stop; no result is fabricated. |
| `python-pptx>=0.6.23` | Editable PPTX build/adaptation | Step 0 requires an honest `partial` path if unavailable. |
| `Pillow>=9.5` | Image sizing and contact sheets | Missing image/contact-sheet support is reported. |
| `pymupdf>=1.23` | Preferred PDF extraction/cropping and PNG fallback | `pdfplumber`/`pypdf` text fallback where possible. |
| `pypdf>=3.17` | PDF fallback and page-count audit | Extraction/render limitations are recorded. |
| `jsonschema>=4.18` | Full JSON-Schema validation | Manual blocking checks remain, but full schema coverage requires this package. |
| `PyYAML>=6` | `resources.yaml` parsing | Text fallback. |
| LibreOffice (`soffice`) | Real PPTX→PDF | No completed status without real previews. |
| Poppler (`pdftoppm`) | PDF→PNG | PyMuPDF fallback. |
| Fontconfig (`fc-list`) | Installed-font verification | Font uncertainty is logged. |

Install declared Python dependencies when the environment permits:

```bash
python3 -m pip install -r requirements.txt
```

The expanded regression suite has been exercised with Python 3.12, `python-pptx` 1.0.2, PyMuPDF 1.26.7, LibreOffice, and Poppler. Always probe the actual evaluation container rather than assuming these versions or tools are present.

## 3. Reproducible Synthetic Example

The following uses only the explicitly synthetic example. It is not an official case, benchmark result, or real study.

```bash
export DEMO_ROOT="$(mktemp -d)"
mkdir -p "$DEMO_ROOT/input" "$DEMO_ROOT/work" "$DEMO_ROOT/output"
cp examples/minimal_example_input.json "$DEMO_ROOT/input/case.json"
cp examples/minimal_example_source.md "$DEMO_ROOT/input/minimal_example_source.md"
cp examples/minimal_example_plan.json "$DEMO_ROOT/work/presentation_plan.json"

python3 scripts/env_and_input_probe.py \
  --input-dir "$DEMO_ROOT/input" --work-dir "$DEMO_ROOT/work" \
  --init-result "$DEMO_ROOT/output/result.json"

python3 scripts/source_extractor.py \
  --input-dir "$DEMO_ROOT/input" --work-dir "$DEMO_ROOT/work"

python3 scripts/plan_validator.py \
  --plan "$DEMO_ROOT/work/presentation_plan.json" \
  --source-index "$DEMO_ROOT/work/source_index.json" \
  --report "$DEMO_ROOT/work/plan_validation_report.json"

python3 scripts/deck_builder.py \
  --plan "$DEMO_ROOT/work/presentation_plan.json" \
  --output "$DEMO_ROOT/output/presentation.pptx" \
  --work-dir "$DEMO_ROOT/work"
# Add --template /path/to/template.pptx or starting_deck.pptx when supplied.

python3 scripts/render_and_audit.py \
  --pptx "$DEMO_ROOT/output/presentation.pptx" \
  --output-dir "$DEMO_ROOT/output" --work-dir "$DEMO_ROOT/work" \
  --result-json "$DEMO_ROOT/output/result.json" \
  --case-json "$DEMO_ROOT/input/case.json"
```

Expected real outputs include `presentation.pptx`, same-page-count `presentation.pdf` and `previews/slide-*.png`, `previews/contact_sheet.png`, `evidence_map.json`, `qa_prep.json`, `speaker_notes.md`, `deck_outline_and_qa.md`, `render_and_change_log.json`, and `result.json`.

Run the regression suite:

```bash
python3 -m unittest discover -s tests -v
```

Tests cover the happy path plus unverified numbers, fixed Backup/QA constraints, actual starting-deck visual modification, genuine POTX, missing templates, malformed PDF isolation, full structured text, stale preview removal, direct-map contracts, and render-failure downgrade. LibreOffice-dependent tests are explicitly skipped when no renderer is installed; dependency skips are reported rather than counted as successful integration tests.

## 4. Method, Architecture & Audience Adaptation Matrix

```mermaid
flowchart LR
    A["Inputs: case.json + PDF/Docs + Template/POTX"] --> B["Step 0: env_and_input_probe.py<br/>(Tools, Fonts, Masters, init result.json)"]
    B --> C["Step 1: source_extractor.py<br/>(Full Text, Anchors, 240 DPI Vector Auto-Crop)"]
    C --> D["Step 2-3: presentation_plan.json + plan_validator.py<br/>(Ledger, Pacing, Non-Dup Notes, 4-Axis Q&A)"]
    D --> E["Step 4: deck_builder.py<br/>(Native Theme/POTX, Charts, Comparison, KPI, Pipeline)"]
    E --> F["Step 5: render_and_audit.py<br/>(PDF/PNG Render, Visual/OOXML/Contract QA)"]
```

| Audience Profile | Core Emphasis | Cut First When Short |
| --- | --- | --- |
| **Lab Meeting (组会)** | Method delta, failure diagnostics, next-step decisions | Broad textbook motivation |
| **Thesis Defense (答辩)** | Research gap, rigor/controls, explicit scope boundaries | Secondary experiments & long proofs (→ Backup) |
| **Grant / Panel Review (评审)** | Significance, effect size vs. strongest baseline, risk mitigation | Low-level implementation minutiae (→ Backup) |
| **Conference Oral (会议)** | 60s hook, visual intuition, headline proof, Conclusions-on-screen | Related-work laundry lists & dense multi-metric tables |
| **Cross-Disciplinary (跨学科)** | Accessible framing, plain-language metric anchors | Niche algebraic derivations |
| **Partner / Industry (合作方)** | BLUF takeaway on Slide 2, cost/latency/readiness trade-offs | Deep algorithmic internals (→ Backup) |

- **Audience and goal planning**: the Agent records prior knowledge, concerns, skepticism, terminology policy, narrative pattern, and checkable report-goal criteria. The supplied YAML profiles guide this reasoning; they are not automatic scientific classifiers.
- **Claim-first evidence ledger**: every non-title slide links claims to file/page anchors. Key numbers are checked at the cited location, with boundary-aware numeric matching. Derived values require an explicit derivation. Unknown source files and unverified key numbers block the build when a source index is available.
- **Fixed constraints**: main allocations plus buffer equal the fixed duration exactly; main/Backup counts and optional total-page cap are independently checked. Backup slides have zero main-talk allocation.
- **Delivery readiness**: speaker scripts are checked for empty content, visible-slide duplication, cross-slide near-duplicates, and aggregate pacing. Four Q&A axes and both hostile probes are mandatory. The final main slide is a conclusion, not a bare thank-you page.
- **Template fidelity**: supplied templates are mandatory rather than silently replaced. Theme colors, native placeholders, installed template fonts, and starting-slide mappings are recorded. Genuine POTX uses a work-only compatibility copy. A modified starting slide runs through the complete visual/citation renderer; kept slides are marked `preserved_original` in the evidence map.
- **Closed-loop verification**: stale PDF/PNG files are removed; PPTX, PDF, and PNG page counts must match. `result.json` is checkpointed before input scanning and finalized only against real artifacts and plan-side completeness gates. PDF extraction has a default 240-second soft budget; truncated or failed sources block `completed`. Use `--no-render-pages` to retain text extraction without expensive figure snapshots, or tune `--max-extraction-seconds` within the overall 900-second limit.

## 5. Exit Status and Partial Delivery

`render_and_audit.py` uses the following operational statuses:

- `0`: real render and all requested completion gates passed.
- `2`: output contract is structurally invalid or an artifact points to a nonexistent path.
- `3`: PDF/PNG rendering, page-count, notes, blank-slide, or OOXML audit failed.
- `4`: plan completeness, source, or unresolved output fields prevent `completed` status.

A partial run retains real artifacts and sets `result.json.status` to `partial` with specific uncertainties. `contract_audit.valid` describes structural JSON/path consistency; `deliverables_ready` additionally requires completed status and render readiness. Do not interpret a valid partial result as a finished presentation.

## 6. Applicability and Limitations

- Best suited to existing papers/materials for academic talks of roughly 3–45 minutes with defined audience, duration, page count, and optional template/starting deck.
- Does not write research papers, conduct open-ended literature review, create new scientific data, or generate raw-data plots as a substitute for source analysis.
- Image-only scanned PDFs require external OCR or manual visual verification; the extractor does not claim OCR capability.
- XLSX extraction reads stored cell values and cached formula results; it does not recalculate formulas. SVG assets must be rendered to PNG before raster insertion.
- New content uses editable OOXML shapes, tables, cards, and images rather than generating new SmartArt or animations. Heavily customized starting decks with sections, custom shows, or internal navigation require an additional PowerPoint navigation check after slide removal/reordering.
- Text fitting and visual audits are heuristics, not a substitute for inspecting the rendered contact sheet and, for high-stakes talks, rehearsing in PowerPoint.

## 7. Maintenance

- Version: **1.1.0**.
- After changing dependencies, run all 14 tests plus the real LibreOffice example, inspect the contact sheet, and verify that the package still contains only UTF-8 text resources.
- Keep `SKILL.md`, the schema, examples, and scripts synchronized. Record unresolved runtime limitations in `uncertainties`; never replace failed execution with claimed success or an invented evaluation score.
- The public repository location supplied for review is recorded in `GITHUB_URL.txt`.
