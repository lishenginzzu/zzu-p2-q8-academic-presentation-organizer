# Visual Design, Template Preservation & Speaker Notes Rules

## 1. Template & Starting-Deck Preservation (Mandatory when Provided)

When the case provides an organizer template (`.pptx` / `.potx`) or a starting deck:
1. **Never discard the template master**: Open the provided file directly with `python-pptx` so slide masters, layouts, theme color schemes, logos, and footers stay intact.
2. **Use real slide layouts and placeholders**: Query `env_probe.json` for each layout's index, name, and placeholder geometry (`TITLE`, `BODY`, `SUBTITLE`, `PICTURE`, `FOOTER`, `SLIDE_NUMBER`). Populate real placeholders first; only add supplementary shapes inside safe content margins when a layout lacks a needed slot (e.g., figure caption or two-column visual).
3. **Starting-deck adaptation**: When editing an existing starting deck, preserve compliant slides/masters and log every operation (`kept`, `modified`, `reordered`, `moved_to_backup`, `added`, `removed`) in `change_log`.
4. **Clean fallback**: Only when no template is supplied, build a 16:9 (`13.333 x 7.5 in`) clean academic layout with neutral light background (`#FFFFFF` / `#F8FAFC`), high-contrast slate text (`#1E293B`), one primary accent (`#1D4ED8`), and one secondary muted accent (`#475569`).

## 2. Typography, Density & Layout Hygiene

- **Font safety**: Always check installed fonts from `env_probe.json` (`fc-list`).
  - If the template specifies a font installed in the container, keep it.
  - If a template font is missing in the container, select the closest installed metric-compatible fallback (e.g., `Liberation Sans` / `DejaVu Sans` for Arial/Helvetica/Calibri; `Noto Sans CJK SC` / `WenQuanYi Micro Hei` for Chinese text) and **explicitly log the substitution** in `font_audit` and `uncertainties`.
- **Minimum font sizes**:
  - Action title: `20–26 pt` bold (max 2 lines; never wrap into body area)
  - Section header / callout: `16–20 pt`
  - Body bullets: `14–16 pt` (floor `13 pt` for dense comparison tables)
  - Table cells: `11–13 pt`
  - Source footer / caption: `9–11 pt`
- **Slide density budget**:
  - Max 3–4 bullets per slide; each bullet <= 16 English words or <= 32 Chinese characters.
  - Prefer structured visual splits (left claim/bullets + right figure/table, or top-to-bottom 2-column comparison) over full-width walls of text.
- **Image placement**:
  - Always preserve native aspect ratio (`width/height`) when inserting figures; never distort/stretch.
  - On `figure_focus` slides, allocate **≥ 55–60% of the content area** to the primary figure so data trends and axis labels stay readable from the back of the room (verify readability on `previews/contact_sheet.png` at thumbnail scale).
  - Minimum acceptable resolution for main-stage figures: `>= 600 px` on the longer edge (warn if `< 600 px`, flag critical if `< 300 px`).
- **Fixed-budget overflow rule**: When content overflows a fixed slide count, **cut secondary claims or move them to Backup slides** rather than shrinking body text across every slide; primary result slides are always the last to be compressed.

## 3. Equation & Symbol Integrity

- Check extracted text for Greek letters, subscripts/superscripts, and math operators (`α, β, γ, Δ, λ, σ, ≤, ≥, ±, ×, →, ∑`).
- If an equation contains complex multi-line fractions, matrices, or integrals that risk symbol corruption in plain text, **crop a high-DPI PNG (250–300 DPI) directly from the source PDF page** around that equation and embed it cleanly with a verbatim text fallback in speaker notes.

## 4. Speaker Notes Contract (Non-Duplication Rule)

Every main slide and backup slide MUST have structured speaker notes in `slide.notes_slide.notes_text_frame` with five compact blocks:
1. `[Timing]`: e.g., `60s (Cumulative: 02:30 / 10:00)`
2. `[Core Takeaway]`: One-sentence oral anchor
3. `[Spoken Script]`: Natural spoken delivery (NOT a copy-paste of on-slide bullets; explains *why* the figure/numbers matter and bridges audience prior knowledge; target Jaccard word overlap with slide text `< 0.55`)
4. `[Transition]`: One sentence bridging to the next slide
5. `[Evidence & Q&A Anchor]`: Exact source citation + 1 anticipated micro-question if relevant
