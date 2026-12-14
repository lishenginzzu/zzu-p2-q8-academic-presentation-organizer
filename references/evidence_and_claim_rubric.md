# Evidence Binding & Claim-Strength Rubric

Every slide in an academic presentation makes a **single central claim** (its action title) backed by **traceable source evidence**. This rubric prevents scientific distortion, overclaiming, and broken citations.

## 1. Four-Level Evidence Strength Taxonomy

Assign one explicit `evidence_strength` tag to every content slide and Q&A response:

| Tag | Meaning | Permitted Claim Verbs | Prohibited Overclaims |
| --- | --- | --- | --- |
| `L1_direct_quantitative` | Directly supported by primary quantitative results, controlled experiments, statistical tests, or formal proofs in the source. | "reduces error by X%", "outperforms B by Y (p<0.01)", "achieves Z under protocol P" | Do not drop test conditions/datasets to imply universal superiority. |
| `L2_corroborated_qualitative` | Supported by consistent qualitative observations, visual comparisons, case studies, or multi-source synthesis. | "illustrates", "shows consistent visual alignment", "corroborates" | Do not attach invented percentages or claim statistical significance. |
| `L3_preliminary_or_scoped` | Supported only under restricted settings (small N, single dataset, unablated pilot, simulation-only, or author-noted assumption). | "suggests", "trends toward under setting S", "preliminary evidence indicates" | Do not state as settled fact or general law. |
| `L4_boundary_or_limitation` | Explicitly documents a failure mode, negative result, scope boundary, missing data, or unresolved uncertainty. | "does not yet validate on...", "degrades when...", "not reported in source" | Never hide or smooth over source limitations. |

## 2. Source Anchor Format

Every factual claim, number, figure, table, or equation on a slide MUST carry at least one machine-checkable anchor in `presentation_plan.json` and `evidence_map.json`:

- **PDF / paper text**: `<filename>#p.<page>` (plus optional `|sec:<section_title>`)
- **Figure**: `<filename>#p.<page>|fig:<Figure_ID>` (e.g., `paper.pdf#p.5|fig:Fig. 3`)
- **Table**: `<filename>#p.<page>|tbl:<Table_ID>` (e.g., `paper.pdf#p.7|tbl:Table 2`)
- **Equation**: `<filename>#p.<page>|eq:<Eq_ID>` (e.g., `paper.pdf#p.3|eq:Eq. (4)`)
- **Structured data / notes**: `<filename>#<json_path_or_line_range>`

## 3. Anti-Fabrication & Fidelity Rules

1. **Exact Number Fidelity**: Never round in a way that flips significance or hides variance. Preserve units, baselines, sample sizes (`n`), and error bars/confidence intervals when present in the source. The validator checks each key number at its cited file/page anchor. A calculated value must carry `derived: true` plus a concise `derivation`; this exception is not permission to invent an unreported measurement. A non-significant difference is not evidence of equivalence unless the source reports an appropriate equivalence test and margin.
2. **Exact Index Fidelity**: Figure, table, equation, and reference numbers on slides and in speaker notes MUST match the original paper's numbering (if you renumber exhibits for the talk, always show the source ID in the footer caption, e.g., `Source: Paper Fig. 3, p. 5`).
3. **Never Trust Misleading Labels Over Files**: If metadata or a domain label contradicts the actual PDF/input materials, trust the actual source files and log the discrepancy under `uncertainties`. Never fabricate domain data to match a wrong label.
4. **Explicit Missing-Data Marking**: If the audience would normally expect a metric (e.g., runtime, p-value, sample size) that is absent from the source, record `[Not reported in source]` in speaker notes and `uncertainties` rather than guessing.
5. **Claim-Exhibit Alignment**: Every figure or table placed on a slide must directly substantiate that slide's action title. If an exhibit is only tangential, move it to a Backup slide or omit it (and log the omission in `selection_decisions`).
