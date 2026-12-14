# Methodological Innovations & Explicit Scope Boundaries

This document specifies the mechanisms intended to improve on an unassisted Base Agent and their verification artifacts. Local deterministic tests establish that these mechanisms execute; they do not establish a score improvement. Comparative quality or efficiency gains must come from the platform-controlled Base Agent/Skill Agent runs, which are not pre-filled in this package.

## 1. Failure-Mode Comparison (Base Agent vs. This Skill)

| Failure Mode | Unassisted Workflow Risk | Mechanism in This Skill | Verifiable Artifact |
| --- | --- | --- | --- |
| **Linear paper dumping** | Copies Abstract -> Intro -> Method -> Results as generic headings. | Audience-calibrated narrative arcs (`audience_profiles.yaml`, `narrative_patterns.yaml`) + automated generic-title detector in `plan_validator.py`. | `plan_validation_report.json` |
| **Slide count & pacing mismatch** | Ignores duration/slide ratio or writes scripts wildly mismatched to time. | Quantitative pacing check (EN ~125 wpm / ZH ~210 chars/min + 8–12% buffer + per-slide allocation bounds). | `plan_validation_report.json` |
| **Hallucinated or inconsistent numbers** | Drops units, misreads tables, or contradicts numbers across slides. | Claim-first `evidence_ledger` + forward/reverse coverage + cross-slide conflict detection + source-text number grounding against `source_index.json`. | `evidence_map.json`, `plan_validation_report.json` |
| **Missing vector figures / ugly page dumps** | Extracts only raster images or embeds full-page screenshots. | Automatic 240 DPI vector/hybrid figure cluster cropping (`source_extractor.py`) + exact `--crop-pdf` sub-panel/equation tool. | `/app/work/extracted_assets/cropped_figures/` |
| **Duplicated or missing speaker notes** | Leaves notes empty or copies slide bullets verbatim. | Structured 5-part notes (`[Timing]`, `[Core Takeaway]`, `[Spoken Script]`, `[Transition]`, `[Evidence & Strength]`) + Jaccard overlap check (`< 0.55`). | `.pptx` notes + `plan_validation_report.json` |
| **Broken templates & visual overflow** | Discards template masters, overwrites footers, or overflows text boxes. | Native master/theme color extraction (`a:clrScheme`), native placeholder geometry (`BODY`/`PICTURE`/`FOOTER`/`SLIDE_NUMBER`), in-place `adapt_starting_deck`, and anti-overflow font auto-fit. | `build_report.json`, `render_and_change_log.json` |
| **Unprepared Q&A & bare "Thank You" end** | Ends on "Thank You" with zero objection preparation. | Enforces Conclusions-on-screen + 4-axis Q&A (`mechanism`, `data`, `controls`, `limitations` including confound & generalization probes) linked to Backup slides. | `qa_prep.json`, `deck_outline_and_qa.md` |

## 2. Explicit Scope Boundaries & Limitations

- **Does NOT replace primary research or raw figure creation**: Relies strictly on provided source files; if a figure or metric is absent from inputs, it discloses `[Not reported in source]` rather than inventing data.
- **Scanned image-only PDFs without OCR**: `source_extractor.py` extracts embedded text layers and crops visual regions, but does not run OCR on un-OCRed scanned PDFs.
- **Environment tool dependencies**: Editable `.pptx` generation requires `python-pptx`; real PDF/PNG preview rendering requires LibreOffice (`soffice`) plus `pdftoppm` or `pymupdf`. Missing tools trigger honest `partial` status disclosure rather than fabricated outputs.
- **Complex custom animations / SmartArt**: Intentionally omitted in favor of clean, universally editable OOXML shapes, tables, KPI cards, pipeline steps, and aspect-ratio-safe images.
