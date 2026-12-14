#!/usr/bin/env python3
"""Step 2: Extract structured text, page anchors, figure/table/equation indices, and image assets from input materials.

Supports PDF (via pymupdf/fitz, pdfplumber, or pypdf), Markdown/TXT, JSON/YAML, CSV, and standalone images.
Produces:
  - <work_dir>/source_index.json
  - <work_dir>/extracted_assets/ (extracted images + optional rendered PDF pages for figure cropping)
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import time
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
from typing import Any

FIG_PATTERN = re.compile(r"(?<![A-Za-z0-9_])(?:Fig(?:ure)?\.?\s*\d+[A-Za-z]?|图\s*\d+[A-Za-z]?)(?![A-Za-z0-9_])", re.IGNORECASE)
TBL_PATTERN = re.compile(r"(?<![A-Za-z0-9_])(?:Table\s*\d+[A-Za-z]?|表\s*\d+[A-Za-z]?)(?![A-Za-z0-9_])", re.IGNORECASE)
EQ_PATTERN = re.compile(r"(?<![A-Za-z0-9_])(?:Eq(?:uation)?\.?\s*\(?\d+\)?|式\s*\(?\d+\)?)(?![A-Za-z0-9_])", re.IGNORECASE)
NUM_PATTERN = re.compile(r"(?:[+-]?\d+(?:\.\d+)?\s*(?:%|±\s*\d+(?:\.\d+)?|x|×|ms|s|min|Hz|MHz|GHz|GB|MB|nm|μm|mm|mg|kg|mL|p\s*[<≤=]\s*0\.\d+))")


def detect_anchors(text: str) -> dict[str, list[str]]:
    return {
        "figures": sorted(set(FIG_PATTERN.findall(text))),
        "tables": sorted(set(TBL_PATTERN.findall(text))),
        "equations": sorted(set(EQ_PATTERN.findall(text))),
        "key_numbers_sample": sorted(set(NUM_PATTERN.findall(text)))[:25],
    }


FIG_CAPTION_RE = re.compile(r"^\s*(?:Fig(?:ure)?\.?\s*\d+[A-Za-z]?|图\s*\d+[A-Za-z]?|Table\s*\d+[A-Za-z]?|表\s*\d+[A-Za-z]?)\b[:.\s]?", re.IGNORECASE)


def _merge_rects(rects: list[tuple[float, float, float, float]], pad: float = 22.0) -> list[tuple[float, float, float, float]]:
    """Iteratively merge overlapping or nearby bounding boxes."""
    merged = list(rects)
    changed = True
    while changed:
        changed = False
        out: list[tuple[float, float, float, float]] = []
        used = [False] * len(merged)
        for i, r1 in enumerate(merged):
            if used[i]:
                continue
            x0, y0, x1, y1 = r1
            used[i] = True
            for j in range(i + 1, len(merged)):
                if used[j]:
                    continue
                ax0, ay0, ax1, ay1 = merged[j]
                if not (ax1 + pad < x0 or ax0 - pad > x1 or ay1 + pad < y0 or ay0 - pad > y1):
                    x0 = min(x0, ax0)
                    y0 = min(y0, ay0)
                    x1 = max(x1, ax1)
                    y1 = max(y1, ay1)
                    used[j] = True
                    changed = True
            out.append((x0, y0, x1, y1))
        merged = out
    return merged


def auto_crop_pdf_figures(page: Any, fitz_mod: Any, stem: str, pno: int, crop_dir: Path, max_crops_per_page: int = 3) -> list[dict[str, Any]]:
    """Detect vector drawing / image clusters on a PDF page and crop crisp 240 DPI PNGs."""
    crops: list[dict[str, Any]] = []
    pw, ph = float(page.rect.width), float(page.rect.height)
    if pw <= 0 or ph <= 0:
        return crops

    raw_rects: list[tuple[float, float, float, float]] = []
    # 1. Vector drawing rects (plots, diagrams, charts in LaTeX/IEEE/Nature PDFs)
    try:
        for d in page.get_drawings():
            r = d.get("rect")
            if not r:
                continue
            rw, rh = r.width, r.height
            if rw < 6 and rh < 6:
                continue
            if rw > pw * 0.94 and rh > ph * 0.90:
                continue  # skip full-page background frame
            raw_rects.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))
    except Exception:
        pass

    # 2. Placed image rects
    try:
        for img_info in page.get_images(full=True):
            for r in page.get_image_rects(img_info[0]):
                if r.width >= 40 and r.height >= 40:
                    raw_rects.append((float(r.x0), float(r.y0), float(r.x1), float(r.y1)))
    except Exception:
        pass

    if not raw_rects:
        return crops

    clusters = _merge_rects(raw_rects, pad=24.0)
    # Filter to meaningful figure-sized clusters
    valid = [
        c for c in clusters
        if (c[2] - c[0]) >= 100.0
        and (c[3] - c[1]) >= 70.0
        and ((c[2] - c[0]) * (c[3] - c[1])) <= (pw * ph * 0.85)
    ]
    if not valid:
        return crops

    # Gather caption blocks on this page to label cropped figures
    caption_blocks: list[tuple[tuple[float, float, float, float], str]] = []
    try:
        for b in page.get_text("blocks"):
            btxt = (b[4] or "").strip().replace("\n", " ")
            if FIG_CAPTION_RE.match(btxt):
                caption_blocks.append(((float(b[0]), float(b[1]), float(b[2]), float(b[3])), btxt[:180]))
    except Exception:
        pass

    # Sort largest area first
    valid.sort(key=lambda c: (c[2] - c[0]) * (c[3] - c[1]), reverse=True)
    crop_dir.mkdir(parents=True, exist_ok=True)
    for k, (x0, y0, x1, y1) in enumerate(valid[:max_crops_per_page], start=1):
        cx0 = max(0.0, x0 - 8.0)
        cy0 = max(0.0, y0 - 8.0)
        cx1 = min(pw, x1 + 8.0)
        cy1 = min(ph, y1 + 8.0)
        matched_cap = ""
        best_dist = 80.0
        for (bx0, by0, bx1, by1), cap_txt in caption_blocks:
            # Prefer caption directly below or above the cluster
            v_dist = min(abs(by0 - cy1), abs(cy0 - by1))
            h_overlap = min(cx1, bx1) - max(cx0, bx0)
            if v_dist < best_dist and h_overlap > -40.0:
                best_dist = v_dist
                matched_cap = cap_txt
        try:
            clip = fitz_mod.Rect(cx0, cy0, cx1, cy1)
            pix = page.get_pixmap(dpi=240, clip=clip)
            out_name = f"{stem}_p{pno}_crop{k}.png"
            out_path = crop_dir / out_name
            pix.save(str(out_path))
            crops.append({
                "file": out_name,
                "abs_path": str(out_path),
                "page": pno,
                "width": pix.width,
                "height": pix.height,
                "dpi": 240,
                "bbox_pt": [round(cx0, 1), round(cy0, 1), round(cx1, 1), round(cy1, 1)],
                "matched_caption": matched_cap,
                "low_res_warning": max(pix.width, pix.height) < 600,
            })
        except Exception:
            continue
    return crops


def crop_pdf_region(pdf_path: Path, page_1based: int, bbox_str: str, out_path: Path, dpi: int = 250) -> dict[str, Any]:
    """Crop an exact region from a PDF page (bbox in normalized 0..1 coords OR PDF points)."""
    fitz_mod = None
    try:
        import pymupdf as fitz_mod  # type: ignore
    except Exception:
        import fitz as fitz_mod  # type: ignore

    if page_1based < 1:
        raise ValueError("page must be a 1-based positive integer")
    if dpi <= 0:
        raise ValueError("dpi must be positive")
    vals = [float(x.strip()) for x in bbox_str.split(",")]
    if len(vals) != 4 or not all(math.isfinite(v) for v in vals):
        raise ValueError("bbox must have 4 finite comma-separated numbers: x0,y0,x1,y1")
    if vals[2] <= vals[0] or vals[3] <= vals[1]:
        raise ValueError("bbox must satisfy x1>x0 and y1>y0")
    doc = fitz_mod.open(str(pdf_path))
    if page_1based > len(doc):
        doc.close()
        raise ValueError(f"page {page_1based} exceeds PDF page count")
    page = doc[page_1based - 1]
    pw, ph = float(page.rect.width), float(page.rect.height)
    if all(0.0 <= v <= 1.0 for v in vals):
        x0, y0, x1, y1 = vals[0] * pw, vals[1] * ph, vals[2] * pw, vals[3] * ph
    else:
        x0, y0, x1, y1 = vals
    clip = fitz_mod.Rect(max(0.0, x0), max(0.0, y0), min(pw, x1), min(ph, y1))
    pix = page.get_pixmap(dpi=dpi, clip=clip)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    pix.save(str(out_path))
    doc.close()
    return {"status": "ok", "output": str(out_path), "page": page_1based, "width": pix.width, "height": pix.height, "dpi": dpi}


def _extract_pdf_with_backends(
    pdf_path: Path,
    assets_dir: Path,
    render_figure_pages: bool = True,
    max_render_pages: int = 12,
    deadline_monotonic: float | None = None,
) -> dict[str, Any]:
    record: dict[str, Any] = {
        "file": pdf_path.name,
        "abs_path": str(pdf_path),
        "backend": None,
        "page_count": 0,
        "pages": [],
        "extracted_images": [],
        "cropped_figures": [],
        "rendered_pages": [],
        "warnings": [],
    }

    # Backend 1: PyMuPDF (pymupdf or fitz)
    fitz_mod = None
    try:
        import pymupdf as fitz_mod  # type: ignore
    except Exception:
        try:
            import fitz as fitz_mod  # type: ignore
        except Exception:
            fitz_mod = None

    if fitz_mod is not None:
        record["backend"] = "pymupdf"
        doc = fitz_mod.open(str(pdf_path))
        record["page_count"] = len(doc)
        rendered_count = 0
        stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", pdf_path.stem)

        for idx in range(len(doc)):
            if deadline_monotonic is not None and time.monotonic() >= deadline_monotonic:
                record["truncated"] = True
                record["warnings"].append(
                    f"Extraction stopped at page {idx + 1}/{len(doc)} to preserve the build/render time budget"
                )
                break
            page = doc[idx]
            pno = idx + 1
            text = page.get_text("text") or ""
            anchors = detect_anchors(text)
            garbled = ("cid:" in text) or ("\ufffd" in text)
            if garbled:
                record["warnings"].append(f"p.{pno}: possible symbol/glyph encoding issue detected")

            record["pages"].append({
                "page": pno,
                "char_count": len(text),
                "text": text,
                "anchors": anchors,
                "garbled_glyph_warning": garbled,
            })

            # Extract embedded raster images
            for img_i, img_info in enumerate(page.get_images(full=True)):
                xref = img_info[0]
                try:
                    base = doc.extract_image(xref)
                    w, h = int(base.get("width", 0)), int(base.get("height", 0))
                    if max(w, h) < 120:
                        continue  # skip tiny icons/bullets
                    ext = base.get("ext", "png")
                    out_name = f"{stem}_p{pno}_img{img_i + 1}.{ext}"
                    out_path = assets_dir / out_name
                    out_path.write_bytes(base["image"])
                    record["extracted_images"].append({
                        "file": out_name,
                        "abs_path": str(out_path),
                        "source_pdf": pdf_path.name,
                        "page": pno,
                        "width": w,
                        "height": h,
                        "low_res_warning": max(w, h) < 600,
                        "critical_low_res": max(w, h) < 300,
                    })
                except Exception as exc:
                    record["warnings"].append(f"p.{pno} img{img_i + 1} extract failed: {exc}")

            # Auto-crop vector/hybrid figure clusters at 240 DPI for direct slide embedding
            if render_figure_pages:
                crop_dir = assets_dir / "cropped_figures"
                page_crops = auto_crop_pdf_figures(page, fitz_mod, stem, pno, crop_dir)
                record["cropped_figures"].extend(page_crops)

            # Render page snapshot if it mentions figures/tables/equations (for reliable cropping)
            if render_figure_pages and rendered_count < max_render_pages and (anchors["figures"] or anchors["tables"] or garbled):
                try:
                    pix = page.get_pixmap(dpi=180)
                    out_name = f"{stem}_page_{pno}.png"
                    out_path = assets_dir / out_name
                    pix.save(str(out_path))
                    record["rendered_pages"].append({
                        "file": out_name,
                        "abs_path": str(out_path),
                        "page": pno,
                        "width": pix.width,
                        "height": pix.height,
                        "dpi": 180,
                    })
                    rendered_count += 1
                except Exception as exc:
                    record["warnings"].append(f"p.{pno} render failed: {exc}")
        doc.close()
        return record

    # Backend 2: pdfplumber
    try:
        import pdfplumber  # type: ignore
        record["backend"] = "pdfplumber"
        with pdfplumber.open(str(pdf_path)) as pdf:
            record["page_count"] = len(pdf.pages)
            for idx, page in enumerate(pdf.pages):
                pno = idx + 1
                text = page.extract_text() or ""
                record["pages"].append({
                    "page": pno,
                    "char_count": len(text),
                    "text": text,
                    "anchors": detect_anchors(text),
                    "garbled_glyph_warning": ("cid:" in text) or ("\ufffd" in text),
                })
        return record
    except Exception:
        pass

    # Backend 3: pypdf
    try:
        import pypdf  # type: ignore
        record["backend"] = "pypdf"
        reader = pypdf.PdfReader(str(pdf_path))
        record["page_count"] = len(reader.pages)
        for idx, page in enumerate(reader.pages):
            pno = idx + 1
            text = page.extract_text() or ""
            record["pages"].append({
                "page": pno,
                "char_count": len(text),
                "text": text,
                "anchors": detect_anchors(text),
                "garbled_glyph_warning": ("cid:" in text) or ("\ufffd" in text),
            })
        return record
    except Exception as exc:
        record["backend"] = "none"
        record["warnings"].append(f"No PDF extraction library available: {exc}")
        return record


def extract_pdf(
    pdf_path: Path,
    assets_dir: Path,
    render_figure_pages: bool = True,
    max_render_pages: int = 12,
    deadline_monotonic: float | None = None,
) -> dict[str, Any]:
    """Extract one PDF and degrade to pypdf if the preferred backend crashes."""
    try:
        return _extract_pdf_with_backends(pdf_path, assets_dir, render_figure_pages, max_render_pages, deadline_monotonic)
    except Exception as primary_exc:
        record: dict[str, Any] = {
            "file": pdf_path.name, "abs_path": str(pdf_path), "backend": "none",
            "page_count": 0, "pages": [], "extracted_images": [], "cropped_figures": [],
            "rendered_pages": [], "warnings": [f"Primary PDF backend failed: {primary_exc}"],
        }
        try:
            import pypdf
            reader = pypdf.PdfReader(str(pdf_path))
            record["backend"] = "pypdf_fallback"
            record["page_count"] = len(reader.pages)
            for idx, page in enumerate(reader.pages):
                text = page.extract_text() or ""
                record["pages"].append({
                    "page": idx + 1, "char_count": len(text), "text": text,
                    "anchors": detect_anchors(text),
                    "garbled_glyph_warning": ("cid:" in text) or ("\ufffd" in text),
                })
        except Exception as fallback_exc:
            record["warnings"].append(f"Fallback PDF extraction failed: {fallback_exc}")
        return record


def _presentation_shape_text(shape: Any) -> list[str]:
    chunks: list[str] = []
    if getattr(shape, "has_text_frame", False):
        text = shape.text_frame.text.strip()
        if text:
            chunks.append(text)
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            chunks.append(" | ".join(cell.text.strip() for cell in row.cells))
    if hasattr(shape, "shapes"):
        for child in shape.shapes:
            chunks.extend(_presentation_shape_text(child))
    return chunks


def extract_presentation_text(path: Path, work_dir: Path) -> str:
    """Extract existing slide and note text from starting decks/templates."""
    from presentation_io import open_presentation
    prs = open_presentation(path, work_dir / "source_presentation_compat")
    chunks: list[str] = []
    for idx, slide in enumerate(prs.slides, start=1):
        chunks.append(f"[Slide {idx}]")
        for shape in slide.shapes:
            chunks.extend(_presentation_shape_text(shape))
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                chunks.append(f"[Slide {idx} Notes]\n{notes}")
    return "\n".join(chunks)


def extract_xlsx_text(path: Path) -> str:
    """Read cached XLSX cell values using only the Python standard library."""
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as archive:
        shared: list[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in root.findall("m:si", ns):
                shared.append("".join(node.text or "" for node in item.iter() if node.tag.endswith("}t")))
        output: list[str] = []
        sheet_names = sorted(
            (name for name in archive.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name)),
            key=lambda name: int(re.search(r"(\d+)", Path(name).stem).group(1)),
        )
        for sheet_name in sheet_names:
            output.append(f"[{Path(sheet_name).stem}]")
            root = ET.fromstring(archive.read(sheet_name))
            for row in root.findall(".//m:row", ns):
                values: list[str] = []
                for cell in row.findall("m:c", ns):
                    cell_type = cell.attrib.get("t", "")
                    value_node = cell.find("m:v", ns)
                    inline_node = cell.find("m:is", ns)
                    raw = value_node.text if value_node is not None and value_node.text else ""
                    if cell_type == "s" and raw:
                        try:
                            raw = shared[int(raw)]
                        except Exception:
                            pass
                    elif cell_type == "inlineStr" and inline_node is not None:
                        raw = "".join(node.text or "" for node in inline_node.iter() if node.tag.endswith("}t"))
                    values.append(f"{cell.attrib.get('r', '')}={raw}")
                if values:
                    output.append(" | ".join(values))
        return "\n".join(output)


def inspect_image(img_path: Path) -> dict[str, Any]:
    info: dict[str, Any] = {
        "file": img_path.name,
        "abs_path": str(img_path),
        "size_bytes": img_path.stat().st_size,
        "width": None,
        "height": None,
        "low_res_warning": False,
    }
    try:
        from PIL import Image
        with Image.open(img_path) as im:
            w, h = im.size
            info["width"] = w
            info["height"] = h
            info["mode"] = im.mode
            info["low_res_warning"] = max(w, h) < 600
            info["critical_low_res"] = max(w, h) < 300
    except Exception as exc:
        info["warning"] = str(exc)
    return info


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract structured source evidence and figure assets.")
    parser.add_argument("--input-dir", default="/input", help="Input directory with source files")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory")
    parser.add_argument("--no-render-pages", action="store_true", help="Skip rendering figure-bearing PDF pages")
    parser.add_argument("--max-extraction-seconds", type=float, default=240.0, help="Soft PDF extraction budget across the run; 0 disables")
    parser.add_argument("--crop-pdf", default="", help="Optional single-region crop mode: PDF file path")
    parser.add_argument("--page", type=int, default=1, help="1-based page number for --crop-pdf")
    parser.add_argument("--bbox", default="", help="x0,y0,x1,y1 (normalized 0..1 or PDF points) for --crop-pdf")
    parser.add_argument("--crop-out", default="", help="Output PNG path for --crop-pdf")
    parser.add_argument("--dpi", type=int, default=250, help="DPI for --crop-pdf")
    args = parser.parse_args()

    if args.crop_pdf:
        if not args.bbox or not args.crop_out:
            print(json.dumps({"status": "error", "message": "--crop-pdf requires --bbox and --crop-out"}))
            return 2
        try:
            res = crop_pdf_region(Path(args.crop_pdf), args.page, args.bbox, Path(args.crop_out), dpi=args.dpi)
        except Exception as exc:
            print(json.dumps({"status": "error", "message": str(exc)}, ensure_ascii=False))
            return 2
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    input_dir = Path(args.input_dir)
    work_dir = Path(args.work_dir)
    assets_dir = work_dir / "extracted_assets"
    assets_dir.mkdir(parents=True, exist_ok=True)

    index: dict[str, Any] = {
        "input_dir": str(input_dir),
        "pdfs": [],
        "text_docs": [],
        "standalone_images": [],
        "all_source_files": [],
    }

    if not input_dir.exists():
        print(json.dumps({"status": "error", "message": f"Input dir not found: {input_dir}"}))
        return 1

    index["errors"] = []
    deadline_monotonic = (
        time.monotonic() + args.max_extraction_seconds if args.max_extraction_seconds > 0 else None
    )
    for root, _, filenames in os.walk(input_dir):
        for fname in sorted(filenames):
            fpath = Path(root) / fname
            rel = str(fpath.relative_to(input_dir)).replace("\\", "/")
            # Workflow metadata constrains the deliverable but is not scientific evidence.
            if rel in ("case.json", "task.md") or rel == "environment/resources.yaml":
                continue
            index["all_source_files"].append(rel)
            ext = fpath.suffix.lower()
            try:
                if ext == ".pdf":
                    # Same-named PDFs in different directories receive disjoint asset folders.
                    digest = hashlib.sha256(rel.encode("utf-8")).hexdigest()[:10]
                    safe_stem = re.sub(r"[^A-Za-z0-9_.-]+", "_", Path(rel).stem)
                    pdf_assets = assets_dir / f"{safe_stem}_{digest}"
                    pdf_assets.mkdir(parents=True, exist_ok=True)
                    record = extract_pdf(
                        fpath, pdf_assets, render_figure_pages=not args.no_render_pages,
                        deadline_monotonic=deadline_monotonic,
                    )
                    record["file"] = rel
                    for image in record.get("extracted_images", []):
                        image["source_pdf"] = rel
                    index["pdfs"].append(record)
                elif ext in (".md", ".txt", ".rst", ".csv", ".tsv", ".json", ".yaml", ".yml"):
                    content = fpath.read_text(encoding="utf-8", errors="replace")
                    index["text_docs"].append({
                        "file": rel, "abs_path": str(fpath), "char_count": len(content),
                        "anchors": detect_anchors(content), "text": content, "preview": content[:6000],
                    })
                elif ext == ".xlsx":
                    content = extract_xlsx_text(fpath)
                    index["text_docs"].append({
                        "file": rel, "abs_path": str(fpath), "char_count": len(content),
                        "anchors": detect_anchors(content), "text": content, "preview": content[:6000],
                    })
                elif ext in (".pptx", ".potx"):
                    content = extract_presentation_text(fpath, work_dir)
                    index["text_docs"].append({
                        "file": rel, "abs_path": str(fpath), "char_count": len(content),
                        "anchors": detect_anchors(content), "text": content, "preview": content[:6000],
                    })
                elif ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"):
                    info = inspect_image(fpath)
                    info["file"] = rel
                    index["standalone_images"].append(info)
                elif ext == ".svg":
                    index["standalone_images"].append({
                        "file": rel, "abs_path": str(fpath), "width": None, "height": None,
                        "warning": "SVG source retained; render to PNG before insertion through the raster image pipeline.",
                    })
            except Exception as exc:
                index["errors"].append({"file": rel, "error": str(exc)})

    out_path = work_dir / "source_index.json"
    out_path.write_text(json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8")

    failed_pdfs = [p["file"] for p in index["pdfs"] if p.get("backend") in (None, "none")]
    truncated_pdfs = [p["file"] for p in index["pdfs"] if p.get("truncated")]
    summary = {
        "status": "partial" if index["errors"] or failed_pdfs or truncated_pdfs else "ok",
        "source_index": str(out_path),
        "pdf_count": len(index["pdfs"]),
        "total_pdf_pages": sum(p["page_count"] for p in index["pdfs"]),
        "extracted_images": sum(len(p["extracted_images"]) for p in index["pdfs"]),
        "cropped_figures": sum(len(p.get("cropped_figures", [])) for p in index["pdfs"]),
        "rendered_pdf_pages": sum(len(p["rendered_pages"]) for p in index["pdfs"]),
        "standalone_images": len(index["standalone_images"]),
        "text_docs": len(index["text_docs"]),
        "failed_pdfs": failed_pdfs,
        "truncated_pdfs": truncated_pdfs,
        "max_extraction_seconds": args.max_extraction_seconds,
        "errors": index["errors"],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
