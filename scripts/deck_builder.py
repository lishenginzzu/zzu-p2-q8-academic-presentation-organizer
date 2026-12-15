#!/usr/bin/env python3
"""Step 4: Build or adapt an editable PPTX from presentation_plan.json.

Supports three modes:
  - template_master: Opens provided .pptx/.potx template, preserves masters/layouts/theme,
    removes template sample slides cleanly, and populates real placeholders.
  - adapt_starting_deck: Opens provided starting .pptx, preserves masters & mapped slides
    via source_slide_index, updates content/notes, logs every change.
  - clean_fallback: Creates a crisp 16:9 academic deck using container-verified fonts.

Also emits companion verifiable artifacts:
  - evidence_map.json (per-slide claims, evidence_strength, source anchors, exhibits)
  - qa_prep.json (4-axis Q&A bank linked to slide IDs)
  - build_report.json (template mode, layouts used, font audit, image resolutions, change_log)
"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from plan_validator import validate_plan
from presentation_io import open_presentation


COLOR_BG = RGBColor(0xFF, 0xFF, 0xFF)
COLOR_BAND = RGBColor(0xF8, 0xFA, 0xFC)
COLOR_TEXT = RGBColor(0x1E, 0x29, 0x3B)
COLOR_MUTED = RGBColor(0x64, 0x74, 0x8B)
COLOR_ACCENT = RGBColor(0x1D, 0x4E, 0xD8)
COLOR_BACKUP = RGBColor(0x47, 0x55, 0x69)
COLOR_BORDER = RGBColor(0xCB, 0xD5, 0xE1)
COLOR_CALLOUT_BG = RGBColor(0xEF, 0xF6, 0xFF)
COLOR_TBL_HDR = RGBColor(0x1E, 0x3A, 0x8A)
COLOR_TBL_ALT = RGBColor(0xF1, 0xF5, 0xF9)


def _parse_hex_rgb(hex_str: str) -> RGBColor | None:
    s = hex_str.strip().lstrip("#")
    if len(s) == 6:
        try:
            return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
        except Exception:
            return None
    return None


def extract_template_palette(prs: Presentation) -> dict[str, str]:
    """Extract primary theme colors (dk1, accent1, accent2) from slide master theme XML if present."""
    palette: dict[str, str] = {}
    try:
        from xml.etree import ElementTree as ET
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for rel in prs.slide_masters[0].part.rels.values():
            if "theme" in str(rel.reltype).lower():
                root = ET.fromstring(rel.target_part.blob)
                clr = root.find(".//a:clrScheme", ns)
                if clr is not None:
                    for tag in ("dk1", "dk2", "lt1", "accent1", "accent2"):
                        el = clr.find(f"a:{tag}", ns)
                        if el is not None:
                            srgb = el.find("a:srgbClr", ns)
                            sys_c = el.find("a:sysClr", ns)
                            val = (srgb.attrib.get("val") if srgb is not None else None) or (
                                sys_c.attrib.get("lastClr") if sys_c is not None else None
                            )
                            if val and len(val) == 6:
                                palette[tag] = f"#{val.upper()}"
                break
    except Exception:
        pass
    return palette


def collect_template_font_preferences(prs: Presentation) -> list[str]:
    """Collect theme and existing-content fonts in preservation priority order."""
    preferred: list[str] = []
    try:
        from xml.etree import ElementTree as ET
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for rel in prs.slide_masters[0].part.rels.values():
            if "theme" not in str(rel.reltype).lower():
                continue
            root = ET.fromstring(rel.target_part.blob)
            for path in (".//a:majorFont/a:latin", ".//a:minorFont/a:latin", ".//a:majorFont/a:ea", ".//a:minorFont/a:ea"):
                for element in root.findall(path, ns):
                    face = element.attrib.get("typeface", "").strip()
                    if face and not face.startswith("+"):
                        preferred.append(face)
            break
    except Exception:
        pass

    def visit_shapes(shapes: Any) -> None:
        for shape in shapes:
            frames = []
            if getattr(shape, "has_text_frame", False):
                frames.append(shape.text_frame)
            if getattr(shape, "has_table", False):
                frames.extend(cell.text_frame for row in shape.table.rows for cell in row.cells)
            for frame in frames:
                for para in frame.paragraphs:
                    if para.font.name:
                        preferred.append(para.font.name)
                    for run in para.runs:
                        if run.font.name:
                            preferred.append(run.font.name)
            if hasattr(shape, "shapes"):
                visit_shapes(shape.shapes)

    try:
        for master in prs.slide_masters:
            visit_shapes(master.shapes)
            for layout in master.slide_layouts:
                visit_shapes(layout.shapes)
        for slide in prs.slides:
            visit_shapes(slide.shapes)
    except Exception:
        pass
    return list(dict.fromkeys(face for face in preferred if face))


def detect_safe_font(language: str, preferred_fonts: list[str] | None = None) -> tuple[str, list[str]]:
    """Keep an installed template font, otherwise select a verified safe fallback."""
    audit: list[str] = []
    preferred_fonts = preferred_fonts or []
    fc = shutil.which("fc-list")
    available: set[str] = set()
    if fc:
        try:
            out = subprocess.check_output([fc, ":", "family"], text=True, stderr=subprocess.DEVNULL, timeout=10)
            available = {line.strip().split(",")[0].strip() for line in out.splitlines() if line.strip()}
        except Exception as exc:
            audit.append(f"fc-list query failed: {exc}")

    if language in ("zh", "bilingual"):
        fallback_candidates = [
            "Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei",
            "WenQuanYi Zen Hei", "Source Han Sans SC", "Microsoft YaHei",
            "SimHei", "DejaVu Sans",
        ]
    else:
        fallback_candidates = [
            "Liberation Sans", "DejaVu Sans", "Noto Sans", "Carlito",
            "Calibri", "Arial",
        ]
    candidates = list(dict.fromkeys(preferred_fonts + fallback_candidates))

    if available:
        for cand in candidates:
            if cand in available:
                if cand in preferred_fonts:
                    audit.append(f"Preserved verified template font: {cand}")
                else:
                    audit.append(f"Selected verified installed fallback font: {cand}")
                missing_preferred = [face for face in preferred_fonts if face not in available and face != cand]
                if missing_preferred:
                    audit.append(f"Template fonts not installed for new/modified content: {missing_preferred}; selected {cand}")
                return cand, audit
        for fam in sorted(available):
            if any(k in fam.lower() for k in ("cjk", "noto", "wqy", "dejavu", "liberation")):
                audit.append(f"Fallback to available system font: {fam}")
                return fam, audit

    chosen = (preferred_fonts[0] if preferred_fonts else fallback_candidates[0]) if not available else "DejaVu Sans"
    audit.append(f"Font verification unavailable or unmatched; defaulted to: {chosen}")
    return chosen, audit


def remove_slide(prs: Presentation, slide_index: int) -> None:
    """Safely remove a slide from a Presentation while keeping masters/layouts intact."""
    sldIdLst = prs.slides._sldIdLst
    sldId = list(sldIdLst)[slide_index]
    rId = sldId.rId
    prs.part.drop_rel(rId)
    sldIdLst.remove(sldId)


def pick_best_layout(prs: Presentation, layout_hint: str):
    """Select the closest real slide layout from the template's master."""
    layouts = [layout for master in prs.slide_masters for layout in master.slide_layouts]
    if not layouts:
        raise RuntimeError("Template presentation contains no slide layouts.")

    hint_l = layout_hint.lower()
    # 1. Name-based match first
    name_keywords = {
        "title": ("title slide", "cover", "标题幻灯片", "封面"),
        "section": ("section", "章节"),
        "two_column": ("two content", "comparison", "两栏", "比较"),
        "figure_focus": ("content with caption", "picture with caption", "title and content", "标题和内容"),
        "table": ("title and content", "标题和内容"),
        "content": ("title and content", "标题和内容"),
        "conclusion": ("title and content", "summary", "标题和内容"),
        "backup": ("title and content", "标题和内容"),
    }
    for kw in name_keywords.get(hint_l, ()):
        for lay in layouts:
            if kw in lay.name.lower():
                return lay

    # 2. Placeholder-type match
    if hint_l == "title":
        for lay in layouts:
            types = {ph.placeholder_format.type for ph in lay.placeholders}
            if PP_PLACEHOLDER.CENTER_TITLE in types or PP_PLACEHOLDER.SUBTITLE in types:
                return lay
        return layouts[0]

    for lay in layouts:
        types = {ph.placeholder_format.type for ph in lay.placeholders}
        if PP_PLACEHOLDER.TITLE in types and (PP_PLACEHOLDER.BODY in types or PP_PLACEHOLDER.OBJECT in types):
            return lay

    # 3. Prefer a blank layout if available, else layout 1 or 0
    for lay in layouts:
        if "blank" in lay.name.lower() or "空白" in lay.name.lower():
            return lay
    return layouts[min(1, len(layouts) - 1)]


def set_paragraph_style(para, text: str, font_name: str, font_size_pt: float, bold: bool = False, color: RGBColor = COLOR_TEXT) -> None:
    para.text = text
    para.font.name = font_name
    para.font.size = Pt(font_size_pt)
    para.font.bold = bold
    para.font.color.rgb = color


def _estimate_text_lines(text: str, box_w_in: float, font_pt: float) -> int:
    """Estimate wrapped line count accounting for wider CJK glyphs."""
    if box_w_in <= 0.5 or font_pt <= 0:
        return 1
    # Average Latin char ~0.52*pt, CJK char ~1.0*pt; 1 inch = 72 pt
    usable_pt = max(36.0, (box_w_in - 0.2) * 72.0)
    line_units = 0.0
    lines = 1
    for ch in text:
        if ch == "\n":
            lines += 1
            line_units = 0.0
            continue
        w = font_pt * (1.02 if "\u4e00" <= ch <= "\u9fff" else 0.54)
        if line_units + w > usable_pt:
            lines += 1
            line_units = w
        else:
            line_units += w
    return lines


def add_bullets_to_frame(
    tf,
    bullets: list[str],
    font_name: str,
    font_size_pt: float = 15.0,
    color: RGBColor = COLOR_TEXT,
    box_w_in: float | None = None,
    box_h_in: float | None = None,
    min_pt: float = 13.0,
) -> float:
    """Populate bullets with automatic anti-overflow font sizing when box bounds are given."""
    tf.word_wrap = True
    tf.clear()
    chosen_pt = font_size_pt
    space_after = 8.0
    line_sp = 1.18

    if box_w_in and box_h_in and bullets:
        avail_pt = max(60.0, (box_h_in - 0.15) * 72.0)
        while chosen_pt > min_pt:
            est_h = sum(
                _estimate_text_lines(f"• {b}", box_w_in, chosen_pt) * chosen_pt * line_sp + space_after
                for b in bullets
            )
            if est_h <= avail_pt:
                break
            chosen_pt = round(max(min_pt, chosen_pt - 0.8), 1)
            if chosen_pt <= 13.5:
                space_after = 5.0
                line_sp = 1.12

    for idx, item in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = line_sp
        text = item if item.startswith(("•", "-", "▪")) else f"• {item}"
        set_paragraph_style(p, text, font_name, chosen_pt, bold=False, color=color)
    return chosen_pt


def add_aspect_preserving_image(slide, img_path: Path, box_left: float, box_top: float, box_w: float, box_h: float) -> dict[str, Any]:
    """Insert image inside bounding box (in inches) without distorting aspect ratio."""
    from PIL import Image
    with Image.open(img_path) as im:
        iw, ih = im.size
    img_ratio = iw / float(ih) if ih else 1.0
    box_ratio = box_w / float(box_h) if box_h else 1.0

    if img_ratio >= box_ratio:
        draw_w = box_w
        draw_h = box_w / img_ratio
    else:
        draw_h = box_h
        draw_w = box_h * img_ratio

    left = box_left + (box_w - draw_w) / 2.0
    top = box_top + (box_h - draw_h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(left), Inches(top), width=Inches(draw_w), height=Inches(draw_h))
    return {
        "image_path": str(img_path),
        "native_px": [iw, ih],
        "placed_in": [round(draw_w, 2), round(draw_h, 2)],
        "low_res_warning": max(iw, ih) < 600,
    }


COLOR_TBL_HIGHLIGHT = RGBColor(0xDB, 0xEA, 0xFE)
STRENGTH_COLORS = {
    "L1_direct_quantitative": (RGBColor(0xDC, 0xFC, 0xE7), RGBColor(0x16, 0x65, 0x34), "L1 Direct Quant"),
    "L2_corroborated_qualitative": (RGBColor(0xDB, 0xEA, 0xFE), RGBColor(0x1E, 0x40, 0xAF), "L2 Corroborated"),
    "L3_preliminary_or_scoped": (RGBColor(0xFE, 0xF3, 0xC7), RGBColor(0x92, 0x40, 0x0E), "L3 Scoped/Prelim"),
    "L4_boundary_or_limitation": (RGBColor(0xF1, 0xF5, 0xF9), RGBColor(0x33, 0x41, 0x55), "L4 Boundary/Limit"),
}


def add_evidence_pill(slide, strength: str, slide_w: float, font_name: str) -> None:
    if strength not in STRENGTH_COLORS:
        return
    bg_rgb, fg_rgb, label = STRENGTH_COLORS[strength]
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(slide_w - 2.25), Inches(0.26), Inches(1.65), Inches(0.32))
    pill.fill.solid()
    pill.fill.fore_color.rgb = bg_rgb
    pill.line.color.rgb = fg_rgb
    pill.line.width = Pt(0.75)
    tf = pill.text_frame
    tf.word_wrap = False
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    set_paragraph_style(p, label, font_name, 9.5, bold=True, color=fg_rgb)


def add_styled_table(
    slide,
    headers: list[str],
    rows: list[list[str]],
    left_in: float,
    top_in: float,
    w_in: float,
    h_in: float,
    font_name: str,
    highlight_row: int | None = None,
) -> None:
    ncols = max(1, len(headers) if headers else (len(rows[0]) if rows else 1))
    nrows = (1 if headers else 0) + len(rows)
    if nrows == 0:
        return
    tbl_shape = slide.shapes.add_table(nrows, ncols, Inches(left_in), Inches(top_in), Inches(w_in), Inches(h_in))
    table = tbl_shape.table

    row_offset = 0
    if headers:
        for c, val in enumerate(headers[:ncols]):
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = COLOR_TBL_HDR
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            set_paragraph_style(p, str(val), font_name, 12.0, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        row_offset = 1

    for r_idx, row in enumerate(rows):
        first_cell = str(row[0]).strip().lower() if row else ""
        is_hl = (highlight_row is not None and r_idx == highlight_row) or (
            highlight_row is None and any(k in first_cell for k in ("ours", "proposed", "本文", "本方法"))
        )
        for c in range(ncols):
            val = row[c] if c < len(row) else ""
            cell = table.cell(r_idx + row_offset, c)
            if is_hl:
                cell.fill.solid()
                cell.fill.fore_color.rgb = COLOR_TBL_HIGHLIGHT
            elif r_idx % 2 == 1:
                cell.fill.solid()
                cell.fill.fore_color.rgb = COLOR_TBL_ALT
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c == 0 else PP_ALIGN.CENTER
            set_paragraph_style(p, str(val), font_name, 11.5, bold=(c == 0 or is_hl), color=COLOR_ACCENT if (is_hl and c == 0) else COLOR_TEXT)


def add_kpi_cards(slide, cards: list[dict[str, Any]], left_in: float, top_in: float, w_in: float, h_in: float, font_name: str) -> None:
    """Render 1-4 structured KPI metric cards in a clean grid."""
    items = [c for c in cards if isinstance(c, dict)][:4]
    if not items:
        return
    cols = 1 if len(items) == 1 else 2
    rows = (len(items) + cols - 1) // cols
    gap = 0.18
    cw = (w_in - gap * (cols - 1)) / float(cols)
    ch = min(2.05, (h_in - gap * (rows - 1)) / float(rows))

    for i, card in enumerate(items):
        r, c = divmod(i, cols)
        x = left_in + c * (cw + gap)
        y = top_in + r * (ch + gap)
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(cw), Inches(ch))
        box.fill.solid()
        box.fill.fore_color.rgb = COLOR_BAND
        box.line.color.rgb = COLOR_ACCENT if i == 0 else COLOR_BORDER
        box.line.width = Pt(1.25 if i == 0 else 1.0)
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.14)
        tf.margin_right = Inches(0.14)
        tf.margin_top = Inches(0.10)
        tf.margin_bottom = Inches(0.08)

        p_lbl = tf.paragraphs[0]
        p_lbl.space_after = Pt(4)
        set_paragraph_style(p_lbl, str(card.get("label", "")), font_name, 11.0, bold=True, color=COLOR_MUTED)

        p_val = tf.add_paragraph()
        p_val.space_after = Pt(4)
        val_txt = str(card.get("value", ""))
        if card.get("delta"):
            val_txt = f"{val_txt}  ({card['delta']})"
        set_paragraph_style(p_val, val_txt, font_name, 19.0, bold=True, color=COLOR_ACCENT)

        if card.get("detail"):
            p_det = tf.add_paragraph()
            set_paragraph_style(p_det, str(card["detail"]), font_name, 10.5, bold=False, color=COLOR_TEXT)


def add_pipeline_steps(slide, steps: list[dict[str, Any]], left_in: float, top_in: float, w_in: float, h_in: float, font_name: str) -> None:
    """Render 2-5 stacked numbered method/workflow steps cleanly."""
    items = [st for st in steps if isinstance(st, dict)][:5]
    if not items:
        return
    n = len(items)
    gap = 0.14
    sh = min(1.05, (h_in - gap * (n - 1)) / float(n))
    for i, st in enumerate(items):
        y = top_in + i * (sh + gap)
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left_in), Inches(y), Inches(w_in), Inches(sh))
        box.fill.solid()
        box.fill.fore_color.rgb = COLOR_CALLOUT_BG if i % 2 == 0 else COLOR_BAND
        box.line.color.rgb = COLOR_ACCENT if i == 0 else COLOR_BORDER
        box.line.width = Pt(1.0)
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.14)
        tf.margin_right = Inches(0.14)
        tf.margin_top = Inches(0.06)
        tf.margin_bottom = Inches(0.06)
        step_tag = st.get("step") or f"Step {i + 1}"
        p1 = tf.paragraphs[0]
        p1.space_after = Pt(2)
        set_paragraph_style(p1, f"{step_tag}: {st.get('title', '')}", font_name, 12.5, bold=True, color=COLOR_ACCENT)
        if st.get("detail"):
            p2 = tf.add_paragraph()
            set_paragraph_style(p2, str(st["detail"]), font_name, 10.5, bold=False, color=COLOR_TEXT)


SECTION_LABELS = {
    "context_and_problem": "PROBLEM & GAP",
    "method_and_design": "METHOD",
    "results_and_diagnostics": "KEY RESULTS",
    "limitations_and_next_steps": "BOUNDARIES & NEXT",
    "conclusion": "CONCLUSIONS",
    "backup": "BACKUP",
}

STRENGTH_DISPLAY = {
    "L1_direct_quantitative": "Primary Quantitative",
    "L2_corroborated_qualitative": "Qualitative / Visual",
    "L3_preliminary_or_scoped": "Scoped / Preliminary",
    "L4_boundary_or_limitation": "Boundary / Limitation",
}


def add_section_badge(slide, section: str, font_name: str) -> None:
    label = SECTION_LABELS.get(section)
    if not label:
        return
    tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.14), Inches(2.4), Inches(0.24))
    tb.text_frame.margin_left = Inches(0)
    tb.text_frame.margin_top = Inches(0)
    set_paragraph_style(tb.text_frame.paragraphs[0], label, font_name, 8.5, bold=True, color=COLOR_ACCENT)


def add_bar_chart(slide, visual: dict[str, Any], left_in: float, top_in: float, w_in: float, h_in: float, font_name: str) -> None:
    """Insert a native editable OOXML bar/column chart (zero matplotlib dependency)."""
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

    categories = [str(c) for c in (visual.get("chart_categories") or [])]
    series_list = visual.get("chart_series") or []
    if not categories or not series_list:
        return

    chart_data = CategoryChartData()
    chart_data.categories = categories
    for s in series_list:
        if not isinstance(s, dict):
            continue
        vals = [float(v) for v in (s.get("values") or [])[: len(categories)]]
        if len(vals) < len(categories):
            vals.extend([0.0] * (len(categories) - len(vals)))
        chart_data.add_series(str(s.get("name", "Series")), vals)

    chart_type = XL_CHART_TYPE.BAR_CLUSTERED if visual.get("chart_orientation") == "horizontal" else XL_CHART_TYPE.COLUMN_CLUSTERED
    chart_shape = slide.shapes.add_chart(chart_type, Inches(left_in), Inches(top_in), Inches(w_in), Inches(h_in), chart_data)
    chart = chart_shape.chart
    chart.has_legend = len(series_list) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.font.name = font_name
        chart.legend.font.size = Pt(10)
    if visual.get("chart_title"):
        chart.has_title = True
        chart.chart_title.text_frame.text = str(visual["chart_title"])
        chart.chart_title.text_frame.paragraphs[0].font.name = font_name
        chart.chart_title.text_frame.paragraphs[0].font.size = Pt(12)
        chart.chart_title.text_frame.paragraphs[0].font.bold = True
    try:
        plot = chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.font.size = Pt(9.5)
        plot.data_labels.font.name = font_name
    except Exception:
        pass


def add_comparison_cards(slide, cards: list[dict[str, Any]], left_in: float, top_in: float, w_in: float, h_in: float, font_name: str) -> None:
    """Render 2 side-by-side structured comparison cards (e.g., Prior SOTA vs Ours, or Verified vs Limitations)."""
    items = [c for c in cards if isinstance(c, dict)][:2]
    if not items:
        return
    gap = 0.20
    cw = (w_in - gap * (len(items) - 1)) / float(len(items))
    for i, card in enumerate(items):
        x = left_in + i * (cw + gap)
        is_primary = (i == len(items) - 1) and len(items) == 2
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(top_in), Inches(cw), Inches(h_in))
        box.fill.solid()
        box.fill.fore_color.rgb = COLOR_CALLOUT_BG if is_primary else COLOR_BAND
        box.line.color.rgb = COLOR_ACCENT if is_primary else COLOR_BORDER
        box.line.width = Pt(1.25 if is_primary else 1.0)
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.16)
        tf.margin_right = Inches(0.16)
        tf.margin_top = Inches(0.12)
        tf.margin_bottom = Inches(0.10)
        p_hdr = tf.paragraphs[0]
        p_hdr.space_after = Pt(6)
        set_paragraph_style(p_hdr, str(card.get("heading", f"Option {i + 1}")), font_name, 13.5, bold=True, color=COLOR_ACCENT if is_primary else COLOR_TEXT)
        for pt_txt in (card.get("points") or [])[:5]:
            p = tf.add_paragraph()
            p.space_after = Pt(5)
            p.line_spacing = 1.15
            txt = str(pt_txt)
            txt = txt if txt.startswith(("•", "-", "▪")) else f"• {txt}"
            set_paragraph_style(p, txt, font_name, 12.0, bold=False, color=COLOR_TEXT)


def add_takeaway_banner(slide, text: str, left_in: float, top_in: float, w_in: float, font_name: str) -> None:
    """Render a crisp single-sentence takeaway banner right above the footer."""
    banner = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left_in), Inches(top_in), Inches(w_in), Inches(0.46))
    banner.fill.solid()
    banner.fill.fore_color.rgb = COLOR_CALLOUT_BG
    banner.line.color.rgb = COLOR_ACCENT
    banner.line.width = Pt(0.9)
    tf = banner.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.14)
    tf.margin_right = Inches(0.14)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    p = tf.paragraphs[0]
    set_paragraph_style(p, text[:180], font_name, 11.5, bold=True, color=COLOR_TEXT)


def add_callout_box(slide, text: str, left_in: float, top_in: float, w_in: float, h_in: float, font_name: str) -> None:
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left_in), Inches(top_in), Inches(w_in), Inches(h_in))
    shape.fill.solid()
    shape.fill.fore_color.rgb = COLOR_CALLOUT_BG
    shape.line.color.rgb = COLOR_ACCENT
    shape.line.width = Pt(1.0)
    tf = shape.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.18)
    tf.margin_right = Inches(0.18)
    tf.margin_top = Inches(0.14)
    tf.margin_bottom = Inches(0.14)
    p = tf.paragraphs[0]
    set_paragraph_style(p, text, font_name, 13.0, bold=False, color=COLOR_TEXT)


def backup_display_title(title: str) -> str:
    stripped = title.strip()
    return stripped if stripped.lower().startswith(("backup", "[backup")) else f"[Backup] {stripped}"


def format_speaker_notes(slide_spec: dict[str, Any], cum_sec: int, target_sec: int) -> str:
    notes = slide_spec.get("speaker_notes") or {}
    alloc = int(slide_spec.get("allocated_sec", 0))
    role = slide_spec.get("role", "main")
    refs = ", ".join(slide_spec.get("evidence_refs") or []) or "Framing / Title"
    strength = slide_spec.get("evidence_strength", "N/A_framing")

    if role == "backup":
        timing_line = "[Timing] Backup / Q&A On-Demand Slide (excluded from main speaking budget)"
    else:
        mm_c, ss_c = divmod(cum_sec, 60)
        mm_t, ss_t = divmod(target_sec, 60)
        timing_line = f"[Timing] {alloc}s (Cumulative: {mm_c:02d}:{ss_c:02d} / {mm_t:02d}:{ss_t:02d})"

    lines = [
        timing_line,
        f"[Core Takeaway] {notes.get('core_takeaway', slide_spec.get('single_claim', ''))}",
        f"[Spoken Script] {notes.get('spoken_script', '')}",
        f"[Transition] {notes.get('transition', '')}",
        f"[Evidence & Strength] {strength} | Refs: {refs}",
    ]
    if notes.get("qa_hook"):
        lines.append(f"[Q&A Hook] {notes['qa_hook']}")
    return "\n".join(lines)


def rendered_slide_record(slide_spec: dict[str, Any], slide: Any, visual_type: str, preserved: bool) -> dict[str, Any]:
    actual_title = ""
    if slide.shapes.title and slide.shapes.title.has_text_frame:
        actual_title = slide.shapes.title.text_frame.text.strip()
    planned_title = str(slide_spec.get("title") or "")
    record = {
        "slide_id": slide_spec["slide_id"],
        "role": slide_spec["role"],
        "section": slide_spec["section"],
        "allocated_sec": slide_spec["allocated_sec"],
        "title": actual_title or planned_title,
        "single_claim": slide_spec["single_claim"],
        "evidence_strength": slide_spec["evidence_strength"],
        "claim_ids": slide_spec.get("claim_ids", []),
        "evidence_refs": slide_spec.get("evidence_refs", []),
        "visual_type": visual_type,
        "content_status": "preserved_starting_slide" if preserved else "rendered_from_plan",
        "edit_action": slide_spec.get("edit_action", "create"),
        "source_slide_index": slide_spec.get("source_slide_index"),
    }
    if actual_title and planned_title and actual_title != planned_title:
        record["planned_title"] = planned_title
    return record


def build_deck(plan: dict[str, Any], out_pptx: Path, template_path: Path | None, work_dir: Path | None) -> dict[str, Any]:
    meta = plan["meta"]
    tb = plan["time_budget"]
    slides_spec = plan["slides"]
    lang = meta.get("language", "zh")

    requested_mode = meta.get("template_mode", "clean_fallback")
    mode = requested_mode
    compatibility_log: list[dict[str, Any]] = []
    if template_path:
        if not template_path.exists() or not template_path.is_file():
            raise FileNotFoundError(f"Required template/starting deck does not exist: {template_path}")
        prs = open_presentation(template_path, work_dir or out_pptx.parent, compatibility_log)
        if mode == "clean_fallback":
            mode = "adapt_starting_deck" if len(prs.slides) >= 2 else "template_master"
    else:
        if requested_mode != "clean_fallback":
            raise FileNotFoundError(f"template_mode={requested_mode} requires a real template/starting deck")
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        mode = "clean_fallback"
    template_font_preferences = collect_template_font_preferences(prs) if mode != "clean_fallback" else []
    font_name, font_audit = detect_safe_font(lang, template_font_preferences)
    if template_font_preferences:
        font_audit.append(f"Template font preference order: {template_font_preferences}")
        font_audit.append("Preserved keep/reorder slides retain their original runs; font substitution applies to new/modified content.")

    slide_w = prs.slide_width / 914400.0
    slide_h = prs.slide_height / 914400.0
    is_template = mode in ("template_master", "adapt_starting_deck")

    # Apply template master's real theme colors when available so custom tables/cards match institutional branding
    theme_palette = extract_template_palette(prs) if is_template else {}
    global COLOR_ACCENT, COLOR_TBL_HDR
    orig_accent, orig_tbl_hdr = COLOR_ACCENT, COLOR_TBL_HDR
    if theme_palette.get("accent1"):
        parsed_a1 = _parse_hex_rgb(theme_palette["accent1"])
        if parsed_a1:
            COLOR_ACCENT = parsed_a1
            COLOR_TBL_HDR = parsed_a1
    if theme_palette.get("dk2"):
        parsed_dk2 = _parse_hex_rgb(theme_palette["dk2"])
        if parsed_dk2:
            COLOR_TBL_HDR = parsed_dk2

    change_log: list[dict[str, Any]] = list(compatibility_log)
    adaptation_warnings: list[str] = []
    image_audit: list[dict[str, Any]] = []
    layout_usage: list[dict[str, Any]] = []
    rendered_slide_records: list[dict[str, Any]] = []

    # In template_master mode, clear sample slides from template while keeping masters/layouts
    if mode == "template_master" and len(prs.slides) > 0:
        orig_n = len(prs.slides)
        for i in range(orig_n - 1, -1, -1):
            remove_slide(prs, i)
        change_log.append({
            "action": "clear_template_sample_slides",
            "removed_count": orig_n,
            "note": "Cleared sample slides from template while preserving slide masters and layouts.",
        })

    # In adapt_starting_deck mode, keep existing slides available for in-place reuse.
    # Slides that the plan maps via source_slide_index + edit_action are preserved/edited;
    # unmapped slides are removed only after the plan slides have been built.
    if mode == "adapt_starting_deck" and len(prs.slides) > 0:
        change_log.append({
            "action": "load_starting_deck",
            "original_slide_count": len(prs.slides),
            "note": "Loaded starting deck for in-place adaptation; preserved mapped slides and removed only unmapped slides.",
        })

    sld_id_lst = prs.slides._sldIdLst
    orig_slides = list(prs.slides) if mode == "adapt_starting_deck" else []
    orig_sld_ids = list(sld_id_lst) if mode == "adapt_starting_deck" else []
    consumed_orig: set[int] = set()
    order_sld_ids: list = []

    reuse_actions = {"keep", "modify", "reorder", "move_to_backup"}
    mapped_sources: set[int] = set()
    for spec in slides_spec:
        action = spec.get("edit_action", "create")
        src = spec.get("source_slide_index")
        if action in reuse_actions:
            if mode != "adapt_starting_deck":
                raise ValueError(f"{spec.get('slide_id')}: edit_action={action} requires adapt_starting_deck")
            if not isinstance(src, int) or not 0 <= src < len(orig_slides):
                raise IndexError(f"{spec.get('slide_id')}: source_slide_index {src} is outside the starting deck")
            if src in mapped_sources:
                raise ValueError(f"source_slide_index {src} is mapped more than once; clone it explicitly before reuse")
            mapped_sources.add(src)
        if action == "move_to_backup" and spec.get("role") != "backup":
            raise ValueError(f"{spec.get('slide_id')}: move_to_backup requires role='backup'")

    cum_sec = 0
    target_sec = int(tb.get("target_duration_sec", 600))
    total_main = sum(1 for s in slides_spec if s.get("role") == "main")
    main_idx = 0
    backup_idx = 0

    for s_spec in slides_spec:
        sid = s_spec["slide_id"]
        role = s_spec.get("role", "main")
        section = s_spec.get("section", "context_and_problem")
        hint = s_spec.get("layout_hint", "content")
        title_txt = s_spec.get("title", "")
        bullets = s_spec.get("bullets") or []
        right_bullets = s_spec.get("right_column_bullets") or []
        visual = s_spec.get("visual") or {}
        vis_type = visual.get("type", "none") if isinstance(visual, dict) else "none"

        if role == "main":
            main_idx += 1
            cum_sec += int(s_spec.get("allocated_sec", 0))
            page_tag = f"{main_idx}/{total_main}"
        else:
            backup_idx += 1
            page_tag = f"Backup B{backup_idx}"

        if is_template:
            layout = pick_best_layout(prs, hint)
        else:
            # Blank layout for full clean control in fallback mode
            blank_idx = min(6, len(prs.slide_layouts) - 1)
            layout = prs.slide_layouts[blank_idx]

        # In adapt_starting_deck mode, reuse the mapped starting-deck slide when the plan
        # explicitly points at it (keep/modify/reorder/move_to_backup); otherwise create a
        # fresh slide on the same master. This preserves the researcher's existing content.
        reuse_edit = None
        src_idx = s_spec.get("source_slide_index")
        edit_action = s_spec.get("edit_action", "create")
        if (
            mode == "adapt_starting_deck"
            and isinstance(src_idx, int)
            and 0 <= src_idx < len(orig_slides)
            and edit_action in ("keep", "modify", "reorder", "move_to_backup")
        ):
            reuse_edit = edit_action
            slide = orig_slides[src_idx]
            layout = slide.slide_layout
            consumed_orig.add(src_idx)
            order_sld_ids.append(orig_sld_ids[src_idx])
        else:
            slide = prs.slides.add_slide(layout)
            order_sld_ids.append(list(sld_id_lst)[-1])

        layout_usage.append({
            "slide_id": sid,
            "layout_hint": hint,
            "actual_layout": layout.name,
            "reused_source_slide": src_idx if reuse_edit else None,
            "edit_action": edit_action if reuse_edit else "create",
        })

        # --- Reused starting-deck slide: preserve original content ---
        if reuse_edit in ("keep", "reorder", "move_to_backup"):
            if reuse_edit == "move_to_backup" and slide.shapes.title and slide.shapes.title.has_text_frame:
                cur_title = slide.shapes.title.text_frame.text.strip()
                if cur_title:
                    slide.shapes.title.text_frame.text = backup_display_title(cur_title)
            slide.notes_slide.notes_text_frame.text = format_speaker_notes(s_spec, cum_sec, target_sec)
            record = rendered_slide_record(s_spec, slide, "preserved_original", preserved=True)
            rendered_slide_records.append(record)
            if record.get("planned_title"):
                adaptation_warnings.append(
                    f"{sid}: preserved original title '{record['title']}' instead of planned title '{record['planned_title']}'"
                )
            change_log.append({
                "slide_id": sid,
                "role": role,
                "edit_action": reuse_edit,
                "source_slide_index": src_idx,
                "layout_used": layout.name,
                "note": "Reused existing starting-deck slide; original content preserved.",
            })
            continue

        # modify intentionally flows through the full renderer below so planned
        # visuals, right-column content, citations, numbering, and notes are all applied.

        # Set background & accent bar in clean_fallback mode
        if not is_template:
            bg = slide.background
            bg.fill.solid()
            bg.fill.fore_color.rgb = COLOR_BG
            accent_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(slide_w), Inches(0.10))
            accent_bar.fill.solid()
            accent_bar.fill.fore_color.rgb = COLOR_BACKUP if role == "backup" else COLOR_ACCENT
            accent_bar.line.fill.background()

        # --- TITLE SLIDE ---
        if section == "title" or hint == "title":
            used_title_ph = False
            if is_template and slide.shapes.title:
                slide.shapes.title.text_frame.word_wrap = True
                set_paragraph_style(slide.shapes.title.text_frame.paragraphs[0], title_txt, font_name, 30.0, bold=True, color=COLOR_TEXT)
                used_title_ph = True
            if not used_title_ph:
                tb_title = slide.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(slide_w - 1.6), Inches(1.6))
                tb_title.text_frame.word_wrap = True
                set_paragraph_style(tb_title.text_frame.paragraphs[0], title_txt, font_name, 32.0, bold=True, color=COLOR_TEXT)

            sub_lines = []
            if meta.get("subtitle"):
                sub_lines.append(meta["subtitle"])
            if meta.get("authors_or_source"):
                sub_lines.append(meta["authors_or_source"])
            sub_lines.extend(bullets[:3])
            sub_text = "\n".join(sub_lines)

            used_sub_ph = False
            if is_template:
                for ph in slide.placeholders:
                    if ph.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE:
                        ph.text_frame.word_wrap = True
                        set_paragraph_style(ph.text_frame.paragraphs[0], sub_text, font_name, 16.0, bold=False, color=COLOR_MUTED)
                        used_sub_ph = True
                        break
            if not used_sub_ph and sub_text:
                tb_sub = slide.shapes.add_textbox(Inches(0.8), Inches(3.6), Inches(slide_w - 1.6), Inches(2.2))
                tb_sub.text_frame.word_wrap = True
                for i, line in enumerate(sub_lines):
                    p = tb_sub.text_frame.paragraphs[0] if i == 0 else tb_sub.text_frame.add_paragraph()
                    p.space_after = Pt(6)
                    set_paragraph_style(p, line, font_name, 16.0 if i == 0 else 13.5, bold=(i == 0), color=COLOR_MUTED)

        # --- CONTENT / VISUAL / CONCLUSION / BACKUP SLIDES ---
        else:
            display_title = backup_display_title(title_txt) if role == "backup" else title_txt
            used_title_ph = False
            if is_template and slide.shapes.title:
                slide.shapes.title.text_frame.word_wrap = True
                set_paragraph_style(slide.shapes.title.text_frame.paragraphs[0], display_title, font_name, 22.0, bold=True, color=COLOR_TEXT)
                used_title_ph = True
            if not used_title_ph:
                title_w = (slide_w - 2.95) if (not is_template and s_spec.get("evidence_strength") in STRENGTH_COLORS) else (slide_w - 1.2)
                title_top = 0.34 if not is_template else 0.24
                tb_t = slide.shapes.add_textbox(Inches(0.6), Inches(title_top), Inches(title_w), Inches(0.82))
                tb_t.text_frame.word_wrap = True
                set_paragraph_style(tb_t.text_frame.paragraphs[0], display_title, font_name, 21.0, bold=True, color=COLOR_TEXT)

            # Subtle divider + section breadcrumb + evidence strength pill in clean_fallback mode
            if not is_template:
                add_section_badge(slide, section, font_name)
                add_evidence_pill(slide, s_spec.get("evidence_strength", ""), slide_w, font_name)
                div = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.20), Inches(slide_w - 1.2), Inches(0.02))
                div.fill.solid()
                div.fill.fore_color.rgb = COLOR_BORDER
                div.line.fill.background()

            takeaway_txt = (s_spec.get("takeaway_banner") or "").strip()
            content_top = 1.35
            has_right_panel = (vis_type in ("image", "table", "callout", "kpi_cards", "pipeline_steps", "bar_chart", "comparison_cards")) or bool(right_bullets)

            # Collect body/object/picture placeholders in template mode so native geometry is preserved
            body_phs = []
            pic_ph = None
            footer_ph = None
            slidenum_ph = None
            if is_template:
                for ph in slide.placeholders:
                    ptype = ph.placeholder_format.type
                    if ptype in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
                        body_phs.append(ph)
                    elif ptype == PP_PLACEHOLDER.PICTURE and pic_ph is None:
                        pic_ph = ph
                    elif ptype == PP_PLACEHOLDER.FOOTER and footer_ph is None:
                        footer_ph = ph
                    elif ptype == PP_PLACEHOLDER.SLIDE_NUMBER and slidenum_ph is None:
                        slidenum_ph = ph
            body_ph = body_phs[0] if len(body_phs) >= 1 else None
            right_ph = body_phs[1] if len(body_phs) >= 2 else None

            # Compute footer safe ceiling so content and optional takeaway banner never collide with master footers
            footer_tops = [
                ph.top / 914400.0
                for ph in (footer_ph, slidenum_ph)
                if ph is not None and ph.top is not None
            ]
            footer_limit_y = min(slide_h - 0.52, max(slide_h - 0.90, min(footer_tops) - 0.06)) if footer_tops else (slide_h - 0.52)
            banner_h = 0.44
            banner_top = footer_limit_y - banner_h - 0.04
            max_content_bottom = (banner_top - 0.08) if takeaway_txt else (footer_limit_y - 0.08)

            # Derive safe content box from native template placeholder bounds when available
            if is_template and body_ph is not None and body_ph.left is not None and body_ph.width is not None:
                area_left = max(0.35, body_ph.left / 914400.0)
                area_top = max(0.95, body_ph.top / 914400.0)
                area_w = min(slide_w - area_left - 0.35, max(4.0, body_ph.width / 914400.0))
                raw_h = max(2.4, body_ph.height / 914400.0) if body_ph.height else (max_content_bottom - area_top)
                area_h = max(2.4, min(raw_h, max_content_bottom - area_top))
                if right_ph is not None and right_ph.left is not None and right_ph.width is not None:
                    right_edge = (right_ph.left + right_ph.width) / 914400.0
                    area_w = min(slide_w - area_left - 0.35, max(area_w, right_edge - area_left))
            else:
                area_left = 0.65
                area_top = content_top
                area_w = slide_w - 1.30
                area_h = max(2.4, max_content_bottom - area_top)

            if not has_right_panel:
                if body_ph is not None:
                    bw = (body_ph.width / 914400.0) if body_ph.width else area_w
                    bh = min((body_ph.height / 914400.0) if body_ph.height else area_h, area_h)
                    body_ph.height = Inches(bh)
                    add_bullets_to_frame(body_ph.text_frame, bullets, font_name, 15.5, COLOR_TEXT, box_w_in=bw, box_h_in=bh)
                else:
                    tb_b = slide.shapes.add_textbox(Inches(area_left), Inches(area_top), Inches(area_w), Inches(area_h))
                    add_bullets_to_frame(tb_b.text_frame, bullets, font_name, 15.5, COLOR_TEXT, box_w_in=area_w, box_h_in=area_h)
                for extra_ph in body_phs[1:]:
                    extra_ph._element.getparent().remove(extra_ph._element)
                if pic_ph is not None:
                    pic_ph._element.getparent().remove(pic_ph._element)
            elif hint == "figure_full" and vis_type == "image":
                # Full-width figure occupying ~74% of content height with concise bullets strip underneath
                for extra_ph in body_phs:
                    extra_ph._element.getparent().remove(extra_ph._element)
                if pic_ph is not None:
                    pic_ph._element.getparent().remove(pic_ph._element)
                img_raw = visual.get("image_path") or ""
                img_path = Path(img_raw) if img_raw else None
                caption = visual.get("caption") or ""
                strip_h = 1.05 if bullets else 0.0
                cap_h = 0.34 if caption else 0.0
                fig_h = max(2.2, area_h - strip_h - cap_h - 0.08)
                if img_path and img_path.exists() and img_path.is_file():
                    img_meta = add_aspect_preserving_image(slide, img_path, area_left, area_top, area_w, fig_h)
                    img_meta["slide_id"] = sid
                    image_audit.append(img_meta)
                else:
                    add_callout_box(
                        slide,
                        f"[Figure unavailable in source: {img_raw or 'unspecified'}]\n{caption}",
                        area_left, area_top, area_w, min(2.4, fig_h), font_name,
                    )
                    image_audit.append({"slide_id": sid, "image_path": img_raw, "missing_fallback": True})
                if caption:
                    tb_cap = slide.shapes.add_textbox(Inches(area_left), Inches(area_top + fig_h + 0.02), Inches(area_w), Inches(cap_h))
                    tb_cap.text_frame.word_wrap = True
                    set_paragraph_style(tb_cap.text_frame.paragraphs[0], caption, font_name, 10.0, bold=False, color=COLOR_MUTED)
                if bullets:
                    tb_strip = slide.shapes.add_textbox(Inches(area_left), Inches(area_top + fig_h + cap_h + 0.06), Inches(area_w), Inches(strip_h))
                    add_bullets_to_frame(tb_strip.text_frame, bullets[:3], font_name, 13.5, COLOR_TEXT, box_w_in=area_w, box_h_in=strip_h)
            else:
                if pic_ph is not None and vis_type == "image" and pic_ph.left is not None and pic_ph.width is not None:
                    right_left = pic_ph.left / 914400.0
                    right_w = pic_ph.width / 914400.0
                    right_top = pic_ph.top / 914400.0
                    right_h = max(2.2, min(pic_ph.height / 914400.0, max_content_bottom - right_top))
                    left_w = max(2.8, (right_left - area_left - 0.25) if right_left > area_left + 2.5 else area_w * 0.42)
                    pic_ph._element.getparent().remove(pic_ph._element)
                else:
                    if pic_ph is not None:
                        pic_ph._element.getparent().remove(pic_ph._element)
                    right_top = area_top
                    right_h = area_h
                    if hint == "figure_focus" and vis_type == "image":
                        left_w = (area_w - 0.25) * 0.37
                        right_left = area_left + left_w + 0.25
                        right_w = (area_w - 0.25) * 0.63
                    else:
                        left_w = (area_w - 0.28) * 0.46
                        right_left = area_left + left_w + 0.28
                        right_w = (area_w - 0.28) * 0.54

                if body_ph is not None:
                    body_ph.left = Inches(area_left)
                    body_ph.top = Inches(area_top)
                    body_ph.width = Inches(left_w)
                    body_ph.height = Inches(area_h)
                    add_bullets_to_frame(body_ph.text_frame, bullets, font_name, 14.5, COLOR_TEXT, box_w_in=left_w, box_h_in=area_h)
                else:
                    tb_l = slide.shapes.add_textbox(Inches(area_left), Inches(area_top), Inches(left_w), Inches(area_h))
                    add_bullets_to_frame(tb_l.text_frame, bullets, font_name, 14.5, COLOR_TEXT, box_w_in=left_w, box_h_in=area_h)

                if right_bullets and vis_type == "none":
                    if right_ph is not None:
                        right_ph.left = Inches(right_left)
                        right_ph.top = Inches(right_top)
                        right_ph.width = Inches(right_w)
                        right_ph.height = Inches(right_h)
                        add_bullets_to_frame(right_ph.text_frame, right_bullets, font_name, 14.5, COLOR_TEXT, box_w_in=right_w, box_h_in=right_h)
                    else:
                        tb_r = slide.shapes.add_textbox(Inches(right_left), Inches(right_top), Inches(right_w), Inches(right_h))
                        add_bullets_to_frame(tb_r.text_frame, right_bullets, font_name, 14.5, COLOR_TEXT, box_w_in=right_w, box_h_in=right_h)
                    for extra_ph in body_phs[2:]:
                        extra_ph._element.getparent().remove(extra_ph._element)
                else:
                    for extra_ph in body_phs[1:]:
                        extra_ph._element.getparent().remove(extra_ph._element)
                    if vis_type == "image":
                        img_raw = visual.get("image_path") or ""
                        img_path = Path(img_raw) if img_raw else None
                        caption = visual.get("caption") or ""
                        img_h = right_h - (0.42 if caption else 0.0)
                        if img_path and img_path.exists() and img_path.is_file():
                            img_meta = add_aspect_preserving_image(slide, img_path, right_left, right_top, right_w, img_h)
                            img_meta["slide_id"] = sid
                            image_audit.append(img_meta)
                        else:
                            add_callout_box(
                                slide,
                                f"[Figure unavailable in source: {img_raw or 'unspecified'}]\n{caption}",
                                right_left, right_top, right_w, min(2.4, img_h), font_name,
                            )
                            image_audit.append({"slide_id": sid, "image_path": img_raw, "missing_fallback": True})
                        if caption:
                            tb_cap = slide.shapes.add_textbox(Inches(right_left), Inches(right_top + img_h + 0.04), Inches(right_w), Inches(0.38))
                            tb_cap.text_frame.word_wrap = True
                            set_paragraph_style(tb_cap.text_frame.paragraphs[0], caption, font_name, 10.0, bold=False, color=COLOR_MUTED)
                    elif vis_type == "table":
                        headers = visual.get("table_headers") or []
                        rows = visual.get("table_rows") or []
                        hl_row = visual.get("highlight_row")
                        add_styled_table(slide, headers, rows, right_left, right_top, right_w, min(right_h - 0.4, 4.2), font_name, highlight_row=hl_row)
                        if visual.get("caption"):
                            tb_cap = slide.shapes.add_textbox(Inches(right_left), Inches(right_top + min(right_h - 0.35, 4.3)), Inches(right_w), Inches(0.4))
                            tb_cap.text_frame.word_wrap = True
                            set_paragraph_style(tb_cap.text_frame.paragraphs[0], visual["caption"], font_name, 10.0, bold=False, color=COLOR_MUTED)
                    elif vis_type == "callout":
                        add_callout_box(slide, visual.get("callout_text") or "", right_left, right_top, right_w, min(3.8, right_h), font_name)
                    elif vis_type == "kpi_cards":
                        add_kpi_cards(slide, visual.get("kpi_cards") or [], right_left, right_top, right_w, right_h - 0.35, font_name)
                        if visual.get("caption"):
                            tb_cap = slide.shapes.add_textbox(Inches(right_left), Inches(right_top + right_h - 0.32), Inches(right_w), Inches(0.32))
                            tb_cap.text_frame.word_wrap = True
                            set_paragraph_style(tb_cap.text_frame.paragraphs[0], visual["caption"], font_name, 10.0, bold=False, color=COLOR_MUTED)
                    elif vis_type == "pipeline_steps":
                        add_pipeline_steps(slide, visual.get("pipeline_steps") or [], right_left, right_top, right_w, right_h - 0.35, font_name)
                        if visual.get("caption"):
                            tb_cap = slide.shapes.add_textbox(Inches(right_left), Inches(right_top + right_h - 0.32), Inches(right_w), Inches(0.32))
                            tb_cap.text_frame.word_wrap = True
                            set_paragraph_style(tb_cap.text_frame.paragraphs[0], visual["caption"], font_name, 10.0, bold=False, color=COLOR_MUTED)
                    elif vis_type == "bar_chart":
                        add_bar_chart(slide, visual, right_left, right_top, right_w, right_h - 0.38, font_name)
                        if visual.get("caption"):
                            tb_cap = slide.shapes.add_textbox(Inches(right_left), Inches(right_top + right_h - 0.34), Inches(right_w), Inches(0.34))
                            tb_cap.text_frame.word_wrap = True
                            set_paragraph_style(tb_cap.text_frame.paragraphs[0], visual["caption"], font_name, 10.0, bold=False, color=COLOR_MUTED)
                    elif vis_type == "comparison_cards":
                        add_comparison_cards(slide, visual.get("comparison_cards") or [], right_left, right_top, right_w, right_h - 0.35, font_name)
                        if visual.get("caption"):
                            tb_cap = slide.shapes.add_textbox(Inches(right_left), Inches(right_top + right_h - 0.32), Inches(right_w), Inches(0.32))
                            tb_cap.text_frame.word_wrap = True
                            set_paragraph_style(tb_cap.text_frame.paragraphs[0], visual["caption"], font_name, 10.0, bold=False, color=COLOR_MUTED)

            if takeaway_txt:
                add_takeaway_banner(slide, takeaway_txt, area_left, banner_top, area_w, font_name)

        # --- COMPACT EVIDENCE FOOTER + PAGE NUMBER (human-readable labels, prefer native placeholders) ---
        footer_src = s_spec.get("footer_citation") or ("Source: " + "; ".join(s_spec.get("evidence_refs") or []))
        strength_tag = s_spec.get("evidence_strength", "")
        strength_human = STRENGTH_DISPLAY.get(strength_tag, "")
        footer_line = f"{footer_src}  ·  {strength_human}" if strength_human else footer_src
        used_native_footer = False
        used_native_slidenum = False
        if is_template:
            for ph in slide.placeholders:
                if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER and ph.has_text_frame:
                    ph.text_frame.word_wrap = True
                    set_paragraph_style(ph.text_frame.paragraphs[0], footer_line[:160], font_name, 9.5, bold=False, color=COLOR_MUTED)
                    used_native_footer = True
                elif ph.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER and ph.has_text_frame:
                    set_paragraph_style(ph.text_frame.paragraphs[0], page_tag, font_name, 9.5, bold=True, color=COLOR_MUTED)
                    used_native_slidenum = True

        if not used_native_footer:
            tb_f = slide.shapes.add_textbox(Inches(0.6), Inches(slide_h - 0.46), Inches(slide_w - 2.2), Inches(0.34))
            tb_f.text_frame.word_wrap = True
            set_paragraph_style(tb_f.text_frame.paragraphs[0], footer_line[:160], font_name, 9.5, bold=False, color=COLOR_MUTED)

        if not used_native_slidenum:
            tb_p = slide.shapes.add_textbox(Inches(slide_w - 1.55), Inches(slide_h - 0.46), Inches(1.0), Inches(0.34))
            p_num = tb_p.text_frame.paragraphs[0]
            p_num.alignment = PP_ALIGN.RIGHT
            set_paragraph_style(p_num, page_tag, font_name, 9.5, bold=True, color=COLOR_MUTED)

        # --- STRUCTURED SPEAKER NOTES ---
        notes_tf = slide.notes_slide.notes_text_frame
        notes_tf.text = format_speaker_notes(s_spec, cum_sec, target_sec)
        rendered_slide_records.append(rendered_slide_record(s_spec, slide, vis_type or "none", preserved=False))

        change_log.append({
            "slide_id": sid,
            "role": role,
            "edit_action": s_spec.get("edit_action", "create"),
            "source_slide_index": s_spec.get("source_slide_index"),
            "layout_used": layout.name,
        })

    # Remove starting-deck slides the plan did not reuse, then reorder to exact plan order.
    if mode == "adapt_starting_deck":
        for idx in range(len(orig_slides) - 1, -1, -1):
            if idx not in consumed_orig:
                remove_slide(prs, idx)
        current_ids = list(sld_id_lst)
        for el in current_ids:
            sld_id_lst.remove(el)
        for el in order_sld_ids:
            sld_id_lst.append(el)
        change_log.append({
            "action": "finalize_starting_deck_order",
            "preserved_reused_slides": len(consumed_orig),
            "removed_unmapped_slides": len(orig_slides) - len(consumed_orig),
        })

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))

    # Companion verifiable outputs
    evidence_map = {
        "case_id": plan["case_id"],
        "deck_file": out_pptx.name,
        "evidence_ledger": plan.get("evidence_ledger", []),
        "selection_decisions": plan.get("selection_decisions", []),
        "slides": rendered_slide_records,
    }

    qa_bank = {
        "case_id": plan["case_id"],
        "deck_file": out_pptx.name,
        "audience_profile": plan["audience_analysis"].get("profile_id"),
        "qa_items": plan.get("qa_prep", []),
    }

    COLOR_ACCENT, COLOR_TBL_HDR = orig_accent, orig_tbl_hdr
    missing_assets = [item for item in image_audit if item.get("missing_fallback")]
    build_report = {
        "status": "partial" if missing_assets else "ok",
        "case_id": plan["case_id"],
        "output_pptx": str(out_pptx),
        "template_mode": mode,
        "requested_template_mode": requested_mode,
        "template_path": str(template_path) if template_path else None,
        "theme_palette_extracted": theme_palette,
        "slide_dimensions_in": [round(slide_w, 3), round(slide_h, 3)],
        "total_slides": len(prs.slides),
        "main_slides": total_main,
        "backup_slides": backup_idx,
        "font_used": font_name,
        "template_font_preferences": template_font_preferences,
        "font_audit": font_audit,
        "layout_usage": layout_usage,
        "image_audit": image_audit,
        "adaptation_warnings": adaptation_warnings,
        "change_log": change_log,
    }

    out_dir = out_pptx.parent
    (out_dir / "evidence_map.json").write_text(json.dumps(evidence_map, ensure_ascii=False, indent=2), encoding="utf-8")
    (out_dir / "qa_prep.json").write_text(json.dumps(qa_bank, ensure_ascii=False, indent=2), encoding="utf-8")
    _write_speaker_notes_md(plan, rendered_slide_records, out_dir / "speaker_notes.md")
    _write_executive_handoff_md(plan, out_pptx, out_dir / "deck_outline_and_qa.md")
    if work_dir:
        work_dir.mkdir(parents=True, exist_ok=True)
        (work_dir / "build_report.json").write_text(json.dumps(build_report, ensure_ascii=False, indent=2), encoding="utf-8")
    return build_report


def _write_speaker_notes_md(plan: dict[str, Any], records: list[dict[str, Any]], md_path: Path) -> None:
    """Provide a portable notes transcript in addition to editable PPTX notes."""
    titles = {record["slide_id"]: record.get("title", "") for record in records}
    target_sec = int(plan.get("time_budget", {}).get("target_duration_sec", 600))
    cumulative = 0
    lines = [f"# Speaker Notes: {plan.get('meta', {}).get('title', '')}", ""]
    for spec in plan.get("slides", []):
        if spec.get("role") == "main":
            cumulative += int(spec.get("allocated_sec", 0))
        lines.extend([
            f"## {spec.get('slide_id')}: {titles.get(spec.get('slide_id'), spec.get('title', ''))}",
            "",
            format_speaker_notes(spec, cumulative, target_sec),
            "",
        ])
    md_path.write_text("\n".join(lines), encoding="utf-8")


def _write_executive_handoff_md(plan: dict[str, Any], out_pptx: Path, md_path: Path) -> None:
    """Emit a human- and reviewer-readable Markdown summary of structure, pacing, evidence, selections, and Q&A."""
    meta = plan.get("meta", {})
    aud = plan.get("audience_analysis", {})
    tb = plan.get("time_budget", {})
    lines = [
        f"# Presentation Package Summary: {meta.get('title', out_pptx.stem)}",
        "",
        f"- **Case ID**: `{plan.get('case_id', '')}`",
        f"- **Editable Deck**: `{out_pptx.name}`",
        f"- **Audience**: {aud.get('audience_description', aud.get('profile_id', ''))}",
        f"- **Report Goal**: {meta.get('report_goal', '')}",
        f"- **Time Budget**: {tb.get('target_duration_sec', 0)}s total (buffer: {tb.get('buffer_sec', 0)}s) | "
        f"Main slides: {tb.get('target_main_slides', 0)} | Backup slides: {tb.get('planned_backup_slides', 0)}",
        "",
        "## 0. Audience & Duration Adaptation Rationale",
        "",
        f"- **Audience Profile**: `{aud.get('profile_id', '')}` — {aud.get('prior_knowledge', '')}",
        f"- **Key Audience Concerns**: {'; '.join(aud.get('key_concerns') or [])}",
        f"- **Anticipated Skepticism**: {'; '.join(aud.get('likely_skepticism') or [])}",
        f"- **Terminology Policy**: {aud.get('terminology_policy', '')}",
        f"- **Narrative Pattern**: `{meta.get('narrative_pattern', '')}`",
        "",
        "## 1. Slide-by-Slide Pacing, Visual & Evidence Map",
        "",
        "| Slide | Role | Sec | Action Title | Visual | Evidence Strength | Source Refs |",
        "| --- | --- | ---: | --- | --- | --- | --- |",
    ]
    for s in plan.get("slides", []):
        refs = ", ".join(s.get("evidence_refs") or [])
        title_clean = str(s.get("title", "")).replace("|", "/")
        vis_t = (s.get("visual") or {}).get("type", "none") if isinstance(s.get("visual"), dict) else "none"
        lines.append(
            f"| {s.get('slide_id')} | {s.get('role')} | {s.get('allocated_sec', 0)}s | {title_clean} | `{vis_t}` | {s.get('evidence_strength', '')} | {refs} |"
        )

    ledger = plan.get("evidence_ledger") or []
    if ledger:
        lines.extend([
            "",
            "## 2. Claim-to-Source Evidence Ledger",
            "",
            "| Claim ID | Strength | Disposition | Key Numbers | Source Anchor | Limitation / Scope |",
            "| --- | --- | --- | --- | --- | --- |",
        ])
        for row in ledger:
            nums = ", ".join(
                f"{n.get('label', '')}: {n.get('value', '')}{n.get('unit', '')}".strip(": ")
                for n in (row.get("key_numbers") or [])
            ).replace("|", "/")
            lim = str(row.get("limitation", "")).replace("|", "/")
            lines.append(
                f"| {row.get('claim_id', '')} | {row.get('evidence_strength', '')} | {row.get('disposition', '')} | "
                f"{nums or '—'} | `{row.get('source_ref', '')}` | {lim or '—'} |"
            )

    lines.extend(["", "## 3. Content Selection & Omission Decisions", ""])
    for d in plan.get("selection_decisions", []):
        lines.append(
            f"- **[{d.get('decision')}]** {d.get('source_item', '')} (`{d.get('source_ref', '')}`) -> "
            f"{d.get('target_slide_id') or 'N/A'}: {d.get('rationale', '')}"
        )

    lines.extend(["", "## 4. 4-Axis Q&A Preparation", ""])
    for qa in plan.get("qa_prep", []):
        refs = ", ".join(qa.get("evidence_refs") or [])
        lines.append(
            f"- **{qa.get('qa_id')} [{qa.get('axis')}]** ({qa.get('linked_slide_id')}): *{qa.get('likely_question', '')}*\n"
            f"  - Talking point: {qa.get('talking_point', '')}\n"
            f"  - Evidence ({qa.get('evidence_strength', '')}): `{refs}`"
        )

    if plan.get("uncertainties"):
        lines.extend(["", "## 5. Uncertainties & Scope Boundaries", ""])
        for u in plan["uncertainties"]:
            lines.append(f"- {u}")

    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Build editable PPTX and companion evidence/Q&A artifacts.")
    parser.add_argument("--plan", required=True, help="Path to presentation_plan.json")
    parser.add_argument("--output", required=True, help="Output .pptx path")
    parser.add_argument("--template", default="", help="Optional template or starting .pptx/.potx path")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for build_report.json")
    args = parser.parse_args()

    plan_path = Path(args.plan)
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    work_dir = Path(args.work_dir)

    source_index = None
    source_index_path = work_dir / "source_index.json"
    if source_index_path.exists():
        source_index = json.loads(source_index_path.read_text(encoding="utf-8"))
    validation = validate_plan(plan, source_index)
    if validation["status"] == "FAIL":
        print(json.dumps({"status": "FAIL", "stage": "build_preflight", "validation": validation}, ensure_ascii=False, indent=2))
        return 2

    tmpl = Path(args.template) if args.template else None
    if not tmpl and plan.get("meta", {}).get("template_path"):
        raw_template = Path(plan["meta"]["template_path"])
        if raw_template.is_absolute():
            tmpl = raw_template
        else:
            candidates = (Path.cwd() / raw_template, plan_path.parent / raw_template, Path("/input") / raw_template)
            tmpl = next((candidate for candidate in candidates if candidate.exists()), candidates[0])

    # Resolve relative image paths independently of the caller's current directory.
    for slide in plan.get("slides", []):
        visual = slide.get("visual") or {}
        raw_image = visual.get("image_path") if isinstance(visual, dict) else None
        if raw_image and not Path(raw_image).is_absolute():
            candidates = (plan_path.parent / raw_image, work_dir / raw_image, Path("/app/work") / raw_image, Path("/input") / raw_image)
            resolved = next((candidate for candidate in candidates if candidate.exists()), None)
            if resolved is not None:
                visual["image_path"] = str(resolved)

    report = build_deck(plan, Path(args.output), tmpl, work_dir)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
