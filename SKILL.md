---
name: academic-presentation-organizer
description: Organize academic presentations from research papers or materials into audience- and duration-calibrated, evidence-mapped editable PPTX decks with structured speaker notes, 4-axis Q&A preparation, backup slides, and verified PDF/PNG render previews. Trigger whenever the user asks to plan, structure, adapt, or build an academic talk (lab meeting, thesis defense, grant/panel review, conference oral, cross-disciplinary seminar, or partner briefing) under specific audience, time, slide-count, or template constraints.
---

# Academic Presentation Organizer Skill

Convert fixed research materials (PDF papers, text/data notes, figures, and optional `.pptx`/`.potx` templates or starting decks) into a **stage-ready, evidence-traceable, editable academic presentation package** tailored to a fixed **report goal, audience, speaking duration, and slide count**.

- **In scope**: Content selection, narrative architecture, claim-to-evidence binding, master-preserving PPTX build/adaptation, non-duplicated speaker notes, 4-axis Q&A + Backup slides, real PDF/PNG preview rendering, and contract verification.
- **Out of scope**: Paper writing, open-ended literature review, or fabricating missing figures/experimental data. Actual source files always override erroneous metadata/domain labels.

## Runtime Paths & Budget Guardrail
- **Paths**: Skill at `$SKILL_DIR` (`/skills/weekly-skill`); inputs at `/input/case.json`, `task.md`, and `environment/resources.yaml`; scratch at `/app/work`; final deliverables at `/app/output`.
- **Budget (64 requests / 900s / 16384 tokens)**: Finish Steps 0–1 in turns 1–2. Save a valid first-pass `.pptx`, previews, and `result.json` by turn 25–30, then refine visuals and wording.

## 6-Step Deterministic Pipeline

### Step 0 — Probe Environment, Template Masters & Bootstrap `result.json`
```bash
export SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
# Local fallback only; Harbor normally uses /skills/weekly-skill.
[ -f "$SKILL_DIR/SKILL.md" ] || export SKILL_DIR=/app/submission
python3 "$SKILL_DIR/scripts/env_and_input_probe.py" \
  --input-dir /input --work-dir /app/work --init-result /app/output/result.json
```
Read `/input/case.json`, `task.md`, `/app/work/env_probe.json`, and `/app/work/input_manifest.json`. Fix hard constraints: `case_id`, `output_contract`, audience, duration, exact slide count (whether backup slides are excluded or included), language, and template/starting-deck mode.
- **Dependency gate**: If `env_probe.python_modules.pptx.available == false`, do not fabricate a `.pptx`; set `status: "partial"`, record missing `python-pptx` in `uncertainties`, and stop the build path.

### Step 1 — Extract Source Text, Anchors & Auto-Crop Vector/Raster Figures
```bash
python3 "$SKILL_DIR/scripts/source_extractor.py" --input-dir /input --work-dir /app/work
```
Inspect `/app/work/source_index.json` and its `errors`/`warnings`/`truncated` flags. The extractor handles PDF, Markdown/TXT/RST, JSON/YAML, CSV/TSV, XLSX cached cell values, PPTX/POTX slide+note text, and common raster images; `case.json` and `task.md` are constraints, not scientific evidence. Text-document `text` is complete, while `preview` is only a display excerpt. PDF extraction has a default 240-second soft budget (`--max-extraction-seconds`; 0 disables) to reserve build/render time. Any truncation or failed source prevents `completed`; process the remaining pages, or use `--no-render-pages` to skip expensive figure snapshots while retaining text extraction. Both auto-cropped 240 DPI figures (`extracted_assets/cropped_figures/`) and `extracted_images` include `figure_label`, `matched_caption`, `aspect_ratio`, and `recommended_layout` (blank frames and decorative bars are filtered out) — always select figures by matching `figure_label`/`matched_caption` to the slide's claim rather than guessing by filename. For any sub-panel or complex equation needing a custom crop, run:
```bash
python3 "$SKILL_DIR/scripts/source_extractor.py" \
  --crop-pdf /input/<paper.pdf> --page <N> --bbox x0,y0,x1,y1 \
  --crop-out /app/work/extracted_assets/custom.png --dpi 250
```

### Step 2 — Author `/app/work/presentation_plan.json`
Consult `references/audience_profiles.yaml`, `references/narrative_patterns.yaml`, `references/evidence_and_claim_rubric.md`, and `references/qa_anticipation_framework.md` as needed (schema: `schemas/presentation_plan.schema.json`). For 12+ slide decks, write a short `/app/work/make_plan.py` script to generate `presentation_plan.json` cleanly without single-turn token truncation.

Core rules:
1. **Evidence Ledger First (`evidence_ledger`, required)**: List core claims with `claim_id`, `source_ref` (`file#p.N|fig:...|tbl:...|eq:...`), `key_numbers: [{label, value, unit}]`, `evidence_strength` (`L1`–`L4`), `limitation`, and `disposition` (`main`/`backup`/`omit`). Cite `claim_ids` on every content slide and include each cited claim's file/page anchor in that slide's `evidence_refs`. Key numbers are verified at their cited file/page, not against an unrelated global corpus. For a genuinely calculated value, set `derived: true` and write `derivation`; do not label a missing source value as derived.
2. **Audience-Driven Narrative (No Linear Paper Dump)**: Every content slide title MUST be a single-claim action title (never generic `Introduction`/`Method`/`Results`). Use this rapid adaptation matrix (full details in `references/audience_profiles.yaml`):
   - **Lab Meeting (组会)**: Intro ≤15%; lead with delta since last checkpoint, method/protocol details, failure diagnostics & next-week decisions. Cut textbook background first.
   - **Thesis Defense (答辩)**: Explicit research gap + 2–3 contributions, strong controls/stats, honest scope boundaries. Move secondary experiments/proofs to Backup.
   - **Grant/Panel Review (评审)**: Quantified significance up front, effect size vs. strongest baseline, explicit risk mitigation & separation of verified vs. preliminary claims.
   - **Conference Oral (会议)**: 60s problem hook, visual mechanism intuition, 1–2 decisive proofs + key ablation, Conclusions-on-screen. Cut related-work lists first.
   - **Cross-Disciplinary (跨学科)**: 25–35% intuitive context & plain-language metric anchors before equations; cut niche algebra.
   - **Partner/Industry (合作方)**: Executive takeaway on Slide 2 (BLUF), cost/latency/readiness trade-offs, deployment risks & decision ask.
   Record include/compress/backup/omit rationales in `selection_decisions`. When tight on slide count, **cut secondary claims rather than shrinking body text; compress result slides last**.
3. **Rich Stage-Ready Visual Variety Without Clutter**: Avoid repetitive bullet-only decks — match each slide's claim to the strongest native component: real cropped `image` (`figure_focus` ≥ 60% width or `figure_full` for wide figures `aspect_ratio >= 1.65`), native editable `bar_chart` (for quantitative baseline/ablation comparisons), highlighted `table` (`highlight_row` or auto-highlight on `Ours`/`本文`), `comparison_cards` (2-card Prior vs. Ours or Verified vs. Limitations), `kpi_cards` (1–4), `pipeline_steps` (2–5), or `callout`. Use optional `takeaway_banner` selectively on key insight/conclusion slides (never crowd every slide). Do not combine `right_column_bullets` with a non-`none` visual. Every table row must match the header width.
4. **Paced, Non-Duplicated Speaker Notes**: Match `spoken_script` to `allocated_sec` (EN ~125 wpm; ZH ~210 chars/min; reserve 8–12% buffer) and aim for Jaccard overlap with slide bullets `< 0.55` (hard ceiling `< 0.72`).
5. **Conclusions-on-Screen + 4-Axis Q&A**: Final main slide MUST use `section: "conclusion"` and remain on screen during Q&A (never a bare "Thank You"). Provide at least 4 Q&A entries covering `mechanism`, `data`, `controls`, `limitations` (strongly recommended: include **confounder/baseline fairness** and **out-of-distribution generalization** probes), with non-empty answers and valid main/Backup links (`B1..Bk`). Set `planned_backup_slides` to the actual count. For a total-page cap, set both `target_main_slides` and `target_total_slides`, plus `strict_total_includes_backup: true`. Main allocations + buffer must stay within ±15s of the fixed duration (aim for exact match); Backup allocations are zero.
6. **Template Fidelity**: Set `meta.template_mode` (`template_master`, `adapt_starting_deck`, or `clean_fallback`). In `adapt_starting_deck`, map reused pages via 0-based `source_slide_index` + `edit_action` (`keep`/`modify`/`reorder`/`move_to_backup`).

### Step 3 — Validate Plan Before Building
```bash
python3 "$SKILL_DIR/scripts/plan_validator.py" \
  --plan /app/work/presentation_plan.json \
  --source-index /app/work/source_index.json \
  --report /app/work/plan_validation_report.json
```
Fix all blocking `FAIL` errors (exit code 2), `unverified_source_numbers`, and aggregate/per-slide pacing problems before finalization. `deck_builder.py` repeats preflight validation and refuses invalid plans; it does not bypass this gate. A final `completed` status also requires all five plan-side `completeness_6d` gates (research mainline, slide structure, exhibit binding, delivery logic, template constraints) to be true.

### Step 4 — Build / Adapt Editable PPTX & Companion Artifacts
```bash
python3 "$SKILL_DIR/scripts/deck_builder.py" \
  --plan /app/work/presentation_plan.json \
  --output /app/output/presentation.pptx \
  --work-dir /app/work
```
*(Pass `--template /input/<template_or_starting.pptx>` when supplied; match filename to `output_contract` if specified.)*
Preserves master theme colors (`a:clrScheme`), native placeholder geometry (`BODY`/`PICTURE`/`FOOTER`/`SLIDE_NUMBER`), installed template fonts, and anti-overflow font auto-fit (13 pt body floor). Genuine POTX is opened through a compatibility copy in `/app/work`; the original is never modified. A required missing template fails closed instead of silently producing a clean fallback. Emits `presentation.pptx`, `evidence_map.json`, `qa_prep.json`, `speaker_notes.md`, `deck_outline_and_qa.md`, and `/app/work/build_report.json`.

### Step 5 — Render Previews, Audit & Finalize `result.json`
Write `/app/output/result.json` preserving `case_id`, all `output_contract` fields, and honest `status`, `sources`, `uncertainties`, and `change_log`, then run:
```bash
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  --pptx /app/output/presentation.pptx \
  --output-dir /app/output --work-dir /app/work \
  --result-json /app/output/result.json --case-json /input/case.json
```
Inspect `/app/work/audit_report.json` (including `render_ready`, `completeness_6d`, and `visual_audit`) and `previews/contact_sheet.png` (thumbnail readability check). PDF and PNG page counts must both equal the PPTX slide count; stale previews are removed before rendering. The finalizer creates a missing `result.json` when both result/case arguments are supplied, fills only recognized real artifacts, preserves unknown fields for Agent-authored content, and forces `partial` on unresolved outputs. Exit codes: 2 = contract/plan structure failure, 3 = render/OOXML failure, 4 = content or unresolved-output gate prevents completion. Fix real issues and re-run Steps 4–5 once within budget.

## Exception Handling & Self-Check
- See `references/exception_handling_playbook.md` for missing/low-res figures, formula glyph loss, template/font conflicts, missing `python-pptx`, render failure, and timeout checkpointing.
- See `references/innovation_and_boundaries.md` for method boundaries and comparison vs. unassisted baselines.
- **Done criteria**: Verified `presentation.pptx` + real same-page-count `.pdf`/`previews/*.png` + `evidence_map.json` + `qa_prep.json` + `speaker_notes.md` + `deck_outline_and_qa.md` + `render_and_change_log.json` + `result.json` with `status: "completed"`, `contract_audit.valid == true`, `render_ready == true`, and every `completeness_6d` gate true. If any gate cannot be satisfied, keep the real partial outputs and disclose the exact blocker rather than claiming completion.
