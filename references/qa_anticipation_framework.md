# Q&A Anticipation & Backup Slide Framework

Academic talks are often judged more heavily during Q&A than during the prepared monologue. This framework builds a verifiable, evidence-backed Q&A defense directly into the presentation package.

## 1. The Four Mandatory Q&A Axes

Unless the task explicitly restricts Q&A scope, anticipate at least **one high-probability question on each of the four axes** (minimum 4–6 Q&As total, calibrated to audience skepticism):

1. **Mechanism / Theory (`mechanism`)**
   - *Typical probes*: Why does this mechanism work? What assumption breaks first? How does it differ fundamentally from method X?
   - *Required backing*: Core intuition + equation/diagram anchor + ablation or theoretical boundary.
2. **Data / Metrics / Statistical Rigor (`data`)**
   - *Typical probes*: How large is the sample/dataset? Are gains statistically significant? What about variance, outliers, or metric choice?
   - *Required backing*: Exact dataset specs, variance/CI/p-value if reported, or explicit `[Not reported in source]` disclosure.
3. **Controls / Baselines / Alternatives (`controls`)**
   - *Typical probes*: Were baselines tuned fairly? Why not compare against method Y? What happens when component Z is removed?
   - *Required backing*: Baseline protocol fairness, ablation table/figure, or honest scope boundary.
4. **Limitations / Failure Modes / Generalization (`limitations`)**
   - *Typical probes*: Where does the method fail? What is the compute/experimental cost? Does it transfer to domain/condition W?
   - *Required backing*: Failure cases, resource overhead, boundary conditions, and concrete next steps.

> **Mandatory "Two Hostile Probes" Check**: Always ensure at least one question directly challenges **confounders / baseline fairness** (`controls` or `data`) and at least one directly challenges **out-of-distribution generalization / real-world transfer** (`limitations`).

## 2. Structural Rules for Q&A & Backup Slides

- **Keep Conclusions on Screen**: The final main slide MUST be the **Conclusions / Takeaway** slide (never a bare "Thank You" slide). The speaker concludes on this slide and leaves it displayed while taking questions.
- **Dedicated Backup Slides (`B1..Bk`)**: Place 2–6 pre-built Backup slides **after** the Conclusions slide (separated by a clean `Appendix / Backup Slides` marker or clearly tagged `[Backup B1]` in the header/footer).
  - Backup slides do NOT count against the main speaking duration, and must be clearly separated from `main_slide_count` in `presentation_plan.json` and `result.json`.
  - If the task specifies a strict **total** slide limit (including appendix), respect that hard cap and place detailed Q&A evidence in `qa_prep.json` + speaker notes while noting the cap in `selection_decisions`.
- **Cross-Reference Consistency**: Every Q&A entry in `qa_prep` MUST specify:
  - `qa_id`, `axis` (`mechanism` | `data` | `controls` | `limitations`), `likely_question`, `why_audience_asks`
  - `talking_point` (concise 20–40 second spoken answer, consistent with main-deck claim strength)
  - `evidence_refs` (verified source anchors)
  - `evidence_strength` (`L1`–`L4`)
  - `linked_slide_id` (main slide or backup slide `B1..Bk` to jump to)
  - `boundary_note` (what NOT to overclaim if pressed further)
