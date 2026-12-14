# Minimal Synthetic Example Walkthrough

> **Notice**: `example-synthetic-001`, `minimal_example_source.md`, and all numerical claims in the plan are synthetic interface fixtures. They are not an official competition case, benchmark result, real paper, or scientific evidence. The example is used to test exact source anchoring, statistical claim strength, pacing, editable output, and render verification.

## Example Constraints

- Audience: grant/panel review committee.
- Fixed duration: 600 seconds = 540 seconds main-slide allocation + 60 seconds buffer.
- Fixed page budget: 5 main slides + 2 Backup slides.
- Evidence: explicit synthetic Markdown source with figure/table/section anchors.
- Statistical boundary: a non-significant 0.3-point observed F1 difference is not described as proof of equivalence.

## End-to-End Invocation

Run from `submission/`:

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

python3 scripts/render_and_audit.py \
  --pptx "$DEMO_ROOT/output/presentation.pptx" \
  --output-dir "$DEMO_ROOT/output" --work-dir "$DEMO_ROOT/work" \
  --result-json "$DEMO_ROOT/output/result.json" \
  --case-json "$DEMO_ROOT/input/case.json"
```

The supplied plan passes the source, fixed-count, fixed-duration, evidence, Q&A, and pacing gates. Actual PDF/PNG generation still depends on the runtime having LibreOffice plus Poppler or PyMuPDF. A missing renderer produces a partial result and a nonzero audit status rather than a claimed preview.

## Outputs to Inspect

- `presentation.pptx`: 5 main slides ending in conclusions + 2 Backup slides, with editable shapes/tables and structured notes.
- `presentation.pdf`, `previews/slide-*.png`, `previews/contact_sheet.png`: real render, with page counts checked against the PPTX.
- `evidence_map.json`: actual rendered/preserved slide titles, claims, strengths, source anchors, and selection decisions.
- `qa_prep.json`: mechanism, data, controls, and limitations questions, including baseline-fairness and generalization probes.
- `speaker_notes.md`: portable transcript of the notes embedded in the PPTX.
- `deck_outline_and_qa.md`: reviewer-readable structure and evidence summary.
- `render_and_change_log.json`: hashes, fonts, template mode, slide changes, and render diagnostics.
- `result.json`: original contract fields, real paths, source list, uncertainties, change log, and final status.

Successful completion requires `plan_validation_report.json` to pass its content gates, `audit_report.json.render_ready=true`, all six completeness gates true, and `result.json.status="completed"`.
