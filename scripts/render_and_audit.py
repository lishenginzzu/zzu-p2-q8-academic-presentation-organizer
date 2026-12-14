#!/usr/bin/env python3
"""Step 5: Render PPTX to real PDF & PNG previews, build contact sheet, and run OOXML + visual + contract QA.

Produces:
  - <output_dir>/<stem>.pdf (via LibreOffice soffice headless)
  - <output_dir>/previews/slide_*.png (via pdftoppm or pymupdf fallback)
  - <output_dir>/previews/contact_sheet.png (via Pillow)
  - <output_dir>/render_and_change_log.json
  - <work_dir>/audit_report.json
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from contract_utils import classify_contract_artifact, contract_descriptors, field_search_text

PLACEHOLDER_LEAK_TOKENS = ("click to add", "lorem ipsum", "todo", "tbd", "insert text here", "单击此处添加")


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def pdf_page_count(path: Path) -> int | None:
    try:
        from pypdf import PdfReader
        return len(PdfReader(str(path)).pages)
    except Exception:
        try:
            import pymupdf
            with pymupdf.open(str(path)) as doc:
                return len(doc)
        except Exception:
            return None


def render_pdf(pptx_path: Path, out_dir: Path) -> dict[str, Any]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {"rendered": False, "pdf_path": None, "reason": "soffice/libreoffice not found in PATH"}

    profile_dir = Path(tempfile.mkdtemp(prefix="lo_profile_"))
    user_install = f"file:///{str(profile_dir).replace(os.sep, '/').lstrip('/')}"
    cmd = [
        soffice,
        "--headless",
        "--nologo",
        "--nofirststartwizard",
        f"-env:UserInstallation={user_install}",
        "--convert-to", "pdf",
        "--outdir", str(out_dir),
        str(pptx_path),
    ]
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    # A stale PDF from an earlier deck must never satisfy the current render check.
    if pdf_path.exists():
        pdf_path.unlink()
    try:
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
        if proc.returncode == 0 and pdf_path.exists() and pdf_path.stat().st_size > 0:
            return {
                "rendered": True,
                "pdf_path": str(pdf_path),
                "size_bytes": pdf_path.stat().st_size,
                "sha256": sha256_file(pdf_path),
                "tool": soffice,
            }
        return {
            "rendered": False,
            "pdf_path": None,
            "returncode": proc.returncode,
            "stderr": proc.stderr[-1000:],
            "stdout": proc.stdout[-500:],
        }
    except Exception as exc:
        return {"rendered": False, "pdf_path": None, "reason": str(exc)}
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)


def slide_png_sort_key(path: Path) -> tuple[int, str]:
    match = re.search(r"(\d+)$", path.stem)
    return (int(match.group(1)) if match else 0, path.name)


def render_pngs_from_pdf(pdf_path: Path, previews_dir: Path, dpi: int = 150) -> dict[str, Any]:
    previews_dir.mkdir(parents=True, exist_ok=True)
    for stale in previews_dir.glob("slide-*.png"):
        stale.unlink()
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = previews_dir / "slide"
        try:
            proc = subprocess.run(
                [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
                capture_output=True, text=True, timeout=120,
            )
            pngs = sorted(previews_dir.glob("slide-*.png"), key=slide_png_sort_key)
            if proc.returncode == 0 and pngs:
                return {"rendered": True, "tool": "pdftoppm", "png_files": [str(p) for p in pngs]}
        except Exception:
            pass

    # Fallback: PyMuPDF; discard any partial Poppler output first.
    for partial in previews_dir.glob("slide-*.png"):
        partial.unlink()
    fitz_mod = None
    try:
        import pymupdf as fitz_mod  # type: ignore
    except Exception:
        try:
            import fitz as fitz_mod  # type: ignore
        except Exception:
            fitz_mod = None

    if fitz_mod is not None:
        try:
            doc = fitz_mod.open(str(pdf_path))
            pngs = []
            for idx, page in enumerate(doc):
                pix = page.get_pixmap(dpi=dpi)
                out = previews_dir / f"slide-{idx + 1:02d}.png"
                pix.save(str(out))
                pngs.append(str(out))
            doc.close()
            return {"rendered": True, "tool": "pymupdf", "png_files": pngs}
        except Exception as exc:
            return {"rendered": False, "tool": "pymupdf", "reason": str(exc), "png_files": []}

    return {"rendered": False, "tool": "none", "reason": "Neither pdftoppm nor pymupdf available", "png_files": []}


def build_contact_sheet(png_paths: list[Path], out_path: Path, cols: int = 3, thumb_w: int = 480) -> dict[str, Any]:
    try:
        from PIL import Image
    except Exception as exc:
        return {"created": False, "reason": f"PIL unavailable: {exc}"}
    if not png_paths:
        return {"created": False, "reason": "No PNGs to tile"}

    thumbs = []
    for p in png_paths:
        with Image.open(p) as im:
            w, h = im.size
            th = max(1, int(thumb_w * h / float(w)))
            thumbs.append(im.convert("RGB").resize((thumb_w, th)))

    cell_h = max(t.height for t in thumbs)
    rows = (len(thumbs) + cols - 1) // cols
    pad = 16
    sheet_w = cols * thumb_w + (cols + 1) * pad
    sheet_h = rows * cell_h + (rows + 1) * pad
    sheet = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    for i, t in enumerate(thumbs):
        r, c = divmod(i, cols)
        sheet.paste(t, (pad + c * (thumb_w + pad), pad + r * (cell_h + pad)))
    sheet.save(str(out_path))
    return {"created": True, "path": str(out_path), "size_px": [sheet_w, sheet_h]}


def iter_shapes_recursive(shapes: Any):
    for shape in shapes:
        yield shape
        if hasattr(shape, "shapes"):
            yield from iter_shapes_recursive(shape.shapes)


def audit_pptx_ooxml(pptx_path: Path) -> dict[str, Any]:
    from pptx import Presentation
    prs = Presentation(str(pptx_path))
    issues: list[str] = []
    warnings: list[str] = []
    fonts_seen: set[str] = set()
    missing_notes = []

    for idx, slide in enumerate(prs.slides, start=1):
        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        if not notes_txt:
            missing_notes.append(idx)

        for shape in iter_shapes_recursive(slide.shapes):
            try:
                if min(shape.left, shape.top) < -18288 or (
                    shape.left + shape.width > prs.slide_width + 18288
                ) or shape.top + shape.height > prs.slide_height + 18288:
                    warnings.append(f"Slide {idx}: shape '{shape.name}' extends beyond slide bounds")
            except Exception:
                pass
            frames = []
            if getattr(shape, "has_text_frame", False):
                frames.append(shape.text_frame)
            if getattr(shape, "has_table", False):
                frames.extend(cell.text_frame for row in shape.table.rows for cell in row.cells)
            for frame in frames:
                full = frame.text.strip().lower()
                for tok in PLACEHOLDER_LEAK_TOKENS:
                    if tok in full:
                        warnings.append(f"Slide {idx}: possible placeholder/draft token '{tok}' found")
                for para in frame.paragraphs:
                    if para.font.name:
                        fonts_seen.add(para.font.name)
                    for run in para.runs:
                        if run.font.name:
                            fonts_seen.add(run.font.name)

    if missing_notes:
        issues.append(f"Slides missing speaker notes: {missing_notes}")

    return {
        "slide_count": len(prs.slides),
        "fonts_referenced": sorted(fonts_seen),
        "missing_notes_slides": missing_notes,
        "issues": issues,
        "warnings": warnings,
    }


def audit_pngs_visual(png_paths: list[Path]) -> list[dict[str, Any]]:
    results = []
    try:
        from PIL import Image
    except Exception:
        return results

    for idx, p in enumerate(png_paths, start=1):
        with Image.open(p) as im:
            rgb = im.convert("RGB")
            w, h = rgb.size
            # Estimate the background as the dominant color rather than the top-left pixel,
            # which is often covered by an intentional accent bar or logo.
            small = rgb.resize((160, 90))
            colors = small.getcolors(maxcolors=small.width * small.height)
            if colors:
                bg = max(colors, key=lambda item: item[0])[1]
            else:
                bg = small.getpixel((small.width // 2, small.height // 2))
            non_bg = 0
            raw = small.tobytes()
            for i in range(0, len(raw), 3):
                px = (raw[i], raw[i + 1], raw[i + 2])
                if sum(abs(px[c] - bg[c]) for c in range(3)) > 25:
                    non_bg += 1
            ink_ratio = round(non_bg / float(small.width * small.height), 4)

            # Check extreme edge clipping on the left/right/bottom edges. The top band is
            # excluded because the intentional accent bar sits flush against the top edge.
            edge_dark = 0
            edge_total = 0
            bar_exclude = max(2, int(round(h * 0.02)))
            step_x = max(1, w // 200)
            step_y = max(1, h // 200)
            for x in range(0, w, step_x):
                for y in (h - 2, h - 1):
                    px = rgb.getpixel((x, y))
                    edge_total += 1
                    if sum(abs(px[c] - bg[c]) for c in range(3)) > 60:
                        edge_dark += 1
            for y in range(bar_exclude, h, step_y):
                for x in (0, 1, w - 2, w - 1):
                    px = rgb.getpixel((x, y))
                    edge_total += 1
                    if sum(abs(px[c] - bg[c]) for c in range(3)) > 60:
                        edge_dark += 1
            edge_ratio = round(edge_dark / float(edge_total), 4) if edge_total else 0.0

            results.append({
                "slide_number": idx,
                "png": p.name,
                "size_px": [w, h],
                "ink_ratio": ink_ratio,
                "blank_warning": ink_ratio < 0.01,
                "crowded_warning": ink_ratio > 0.72,
                "edge_clip_warning": edge_ratio > 0.15,
            })
    return results


def audit_result_contract(result_path: Path, case_path: Path, render_ok: bool = True) -> dict[str, Any]:
    res = json.loads(result_path.read_text(encoding="utf-8"))
    case = json.loads(case_path.read_text(encoding="utf-8"))
    errors: list[str] = []
    warnings: list[str] = []

    expected_id = case.get("case_id") or case.get("id")
    if expected_id and res.get("case_id") != expected_id:
        errors.append(f"case_id mismatch: result has '{res.get('case_id')}', expected '{expected_id}'")

    status = str(res.get("status") or "")
    completed = status == "completed"
    descriptors = contract_descriptors(case.get("output_contract"))
    for key, descriptor in descriptors.items():
        if key not in res:
            errors.append(f"Missing output_contract field in result.json: '{key}'")
            continue
        value = res.get(key)
        if value is None or value == "":
            message = f"Output contract field '{key}' is empty/null"
            (errors if completed else warnings).append(message)
            continue
        artifact = classify_contract_artifact(key, descriptor)
        if artifact and isinstance(value, str):
            candidate = Path(value)
            if not candidate.is_absolute():
                candidate = result_path.parent / candidate
            if not candidate.exists():
                errors.append(f"Contract artifact '{key}' points to a nonexistent path: '{value}'")

    for honesty_field in ("status", "sources", "uncertainties", "change_log"):
        if honesty_field not in res:
            warnings.append(f"Recommended honesty field '{honesty_field}' not present at top level of result.json")
    if completed and not render_ok:
        errors.append("status='completed' is inconsistent with missing/failed PDF or PNG rendering")
    if completed and not res.get("sources"):
        errors.append("status='completed' requires a non-empty sources list")
    if completed and not res.get("change_log"):
        errors.append("status='completed' requires a non-empty change_log")
    if completed and any("final deliverables pending" in str(item).lower() for item in res.get("uncertainties", [])):
        errors.append("status='completed' contradicts the initialization uncertainty")

    return {
        "valid": len(errors) == 0,
        "deliverables_ready": completed and render_ok and len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "contract_fields": list(descriptors),
    }


NON_PATH_TOKENS = (
    "count", "summary", "title", "notes", "score", "status", "text", "items",
    "list", "ratio", "duration", "minutes", "seconds", "audience", "goal",
    "claims", "questions", "rationale", "valid", "passed", "errors", "warnings",
)


def _field_path_hint(field: str, pptx_path: Path, pdf_path: Path | None, out_dir: Path) -> str | None:
    n = field.lower()
    if any(tok in n for tok in NON_PATH_TOKENS):
        return None
    is_path_like = any(tok in n for tok in ("path", "file", "uri", "dir", "artifact", "output", "pptx", "pdf", "png", "preview", "map", "prep", "log"))
    if not is_path_like:
        return None
    if "pptx" in n or "presentation" in n or "deck" in n or "slide" in n:
        return str(pptx_path)
    if "pdf" in n:
        return str(pdf_path) if pdf_path else None
    if "png" in n or "preview" in n or "contact" in n:
        return str(out_dir / "previews")
    if "evidence" in n:
        return str(out_dir / "evidence_map.json")
    if "qa" in n:
        return str(out_dir / "qa_prep.json")
    if "render" in n or "change" in n or "log" in n:
        return str(out_dir / "render_and_change_log.json")
    return None


def finalize_result_json(
    result_path: Path,
    case_path: Path,
    pptx_path: Path,
    pdf_path: Path | None,
    out_dir: Path,
    work_dir: Path,
    ooxml_audit: dict[str, Any],
    render_ready: bool,
) -> dict[str, Any]:
    """Fill known contract artifacts and reconcile status with actual outputs."""
    res: dict[str, Any] = {}
    if result_path.exists():
        try:
            loaded = json.loads(result_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                res = loaded
        except Exception:
            res = {}

    case = json.loads(case_path.read_text(encoding="utf-8"))
    res["case_id"] = case.get("case_id") or case.get("id") or res.get("case_id") or "unknown_case"
    artifacts: dict[str, str | None] = {
        "presentation": str(pptx_path) if pptx_path.exists() else None,
        "pdf": str(pdf_path) if pdf_path and pdf_path.exists() else None,
        "previews": str(out_dir / "previews") if (out_dir / "previews").exists() else None,
        "contact_sheet": str(out_dir / "previews" / "contact_sheet.png") if (out_dir / "previews" / "contact_sheet.png").exists() else None,
        "evidence_map": str(out_dir / "evidence_map.json") if (out_dir / "evidence_map.json").exists() else None,
        "qa_prep": str(out_dir / "qa_prep.json") if (out_dir / "qa_prep.json").exists() else None,
        "speaker_notes": str(out_dir / "speaker_notes.md") if (out_dir / "speaker_notes.md").exists() else None,
        "outline": str(out_dir / "deck_outline_and_qa.md") if (out_dir / "deck_outline_and_qa.md").exists() else None,
        "render_log": str(out_dir / "render_and_change_log.json"),
        "source_index": str(work_dir / "source_index.json") if (work_dir / "source_index.json").exists() else None,
        "plan": str(work_dir / "presentation_plan.json") if (work_dir / "presentation_plan.json").exists() else None,
    }
    descriptors = contract_descriptors(case.get("output_contract"))
    for key, descriptor in descriptors.items():
        if res.get(key) is None or res.get(key) == "":
            artifact_name = classify_contract_artifact(key, descriptor)
            if artifact_name and artifacts.get(artifact_name):
                res[key] = artifacts[artifact_name]

    build_report_path = work_dir / "build_report.json"
    build_report = json.loads(build_report_path.read_text(encoding="utf-8")) if build_report_path.exists() else {}
    plan_val_path = work_dir / "plan_validation_report.json"
    plan_val = json.loads(plan_val_path.read_text(encoding="utf-8")) if plan_val_path.exists() else {}

    if not res.get("sources"):
        source_index_path = work_dir / "source_index.json"
        if source_index_path.exists():
            source_index = json.loads(source_index_path.read_text(encoding="utf-8"))
            res["sources"] = list(source_index.get("all_source_files", []))
        else:
            manifest_path = work_dir / "input_manifest.json"
            if manifest_path.exists():
                manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
                res["sources"] = [
                    f.get("rel_path") for f in manifest.get("files", [])
                    if f.get("rel_path") not in ("case.json", "task.md", "environment/resources.yaml")
                ]

    unc = res.get("uncertainties", [])
    if not isinstance(unc, list):
        unc = [str(unc)]
    unc = [item for item in unc if "final deliverables pending" not in str(item).lower()]
    source_complete = True
    source_index_path = work_dir / "source_index.json"
    if source_index_path.exists():
        try:
            source_index = json.loads(source_index_path.read_text(encoding="utf-8"))
            for pdf in source_index.get("pdfs", []):
                if pdf.get("truncated"):
                    source_complete = False
                    unc.append(f"Source extraction truncated for {pdf.get('file')}; not all pages were searchable.")
                if pdf.get("backend") in (None, "none"):
                    source_complete = False
                    unc.append(f"PDF text extraction failed for {pdf.get('file')}.")
            for error in source_index.get("errors", []):
                source_complete = False
                unc.append(f"Source extraction error for {error.get('file')}: {error.get('error')}")
        except Exception:
            pass
    plan_path = work_dir / "presentation_plan.json"
    if plan_path.exists():
        try:
            plan = json.loads(plan_path.read_text(encoding="utf-8"))
            unc.extend(str(item) for item in plan.get("uncertainties", []))
        except Exception:
            pass
    for image in build_report.get("image_audit", []):
        if image.get("missing_fallback"):
            unc.append(f"Missing figure on {image.get('slide_id')}: {image.get('image_path') or 'unspecified'}")
        elif image.get("low_res_warning"):
            unc.append(f"Low-resolution figure on {image.get('slide_id')}: {image.get('native_px')}")
    unc.extend(str(item) for item in build_report.get("adaptation_warnings", []))
    for entry in build_report.get("font_audit", []):
        if "not installed" in str(entry).lower() or "verification unavailable" in str(entry).lower():
            unc.append(str(entry))
    if not render_ready:
        unc.append("Real PDF/PNG preview set is unavailable, incomplete, or inconsistent with the PPTX slide count.")
    if plan_val.get("status") == "FAIL":
        unc.append("Presentation plan validation failed; see plan_validation_report.json.")
    # Stable de-duplication preserves the most specific first occurrence.
    res["uncertainties"] = list(dict.fromkeys(unc))

    unresolved: list[str] = []
    for key, descriptor in descriptors.items():
        if key in ("case_id", "status", "sources", "uncertainties", "change_log"):
            continue
        value = res.get(key)
        if value is None or value == "":
            unresolved.append(key)
            continue
        artifact_name = classify_contract_artifact(key, descriptor)
        if artifact_name and artifact_name != "render_log" and isinstance(value, str):
            candidate = Path(value)
            if not candidate.is_absolute():
                candidate = result_path.parent / candidate
            if not candidate.exists():
                unresolved.append(key)

    plan_c6d = (plan_val.get("metrics") or {}).get("completeness_6d") or {}
    plan_content_ready = bool(plan_val) and all(
        plan_c6d.get(key) is True
        for key in ("research_mainline", "slide_structure", "exhibit_binding", "delivery_logic", "template_constraints")
    )
    ready = bool(
        render_ready and not ooxml_audit.get("issues") and not unresolved
        and build_report.get("status", "ok") == "ok" and plan_val.get("status") != "FAIL"
        and plan_content_ready and bool(res.get("sources")) and source_complete
    )
    res["status"] = "completed" if ready else "partial"
    if not plan_content_ready:
        res["uncertainties"].append("Plan completeness/pacing/template gates are not all satisfied; see plan_validation_report.json.")
    if unresolved:
        res["uncertainties"].append(f"Unresolved or nonexistent output_contract fields: {', '.join(unresolved)}")

    changes = list(build_report.get("change_log", []))
    changes.append({
        "action": "render_and_contract_audit",
        "render_ready": render_ready,
        "pdf_path": str(pdf_path) if pdf_path else None,
        "unresolved_contract_fields": unresolved,
    })
    res["change_log"] = changes

    result_path.parent.mkdir(parents=True, exist_ok=True)
    result_path.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    return res


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX previews and run OOXML + visual + contract QA.")
    parser.add_argument("--pptx", required=True, help="Path to generated .pptx")
    parser.add_argument("--output-dir", default="/app/output", help="Output directory for PDF/PNG/logs")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for audit_report.json")
    parser.add_argument("--result-json", default="", help="Optional path to result.json for contract verification")
    parser.add_argument("--case-json", default="", help="Optional path to /input/case.json for contract verification")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    out_dir = Path(args.output_dir)
    work_dir = Path(args.work_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)

    ooxml_audit = audit_pptx_ooxml(pptx_path)
    pdf_res = render_pdf(pptx_path, out_dir)
    png_res: dict[str, Any] = {"rendered": False, "png_files": []}
    contact_res: dict[str, Any] = {"created": False}
    visual_audit: list[dict[str, Any]] = []

    if pdf_res.get("rendered") and pdf_res.get("pdf_path"):
        previews_dir = out_dir / "previews"
        png_res = render_pngs_from_pdf(Path(pdf_res["pdf_path"]), previews_dir)
        if png_res.get("rendered"):
            png_paths = [Path(p) for p in png_res["png_files"]]
            visual_audit = audit_pngs_visual(png_paths)
            contact_res = build_contact_sheet(png_paths, previews_dir / "contact_sheet.png")

    pdf_path = Path(pdf_res["pdf_path"]) if pdf_res.get("rendered") and pdf_res.get("pdf_path") else None
    expected_pages = int(ooxml_audit.get("slide_count") or 0)
    actual_pdf_pages = pdf_page_count(pdf_path) if pdf_path else None
    actual_png_pages = len(png_res.get("png_files", []))
    for visual in visual_audit:
        if visual.get("blank_warning"):
            ooxml_audit.setdefault("issues", []).append(f"Rendered slide {visual.get('slide_number')} appears blank")
    render_ready = bool(
        pdf_res.get("rendered") and png_res.get("rendered") and contact_res.get("created")
        and expected_pages > 0 and actual_pdf_pages == expected_pages and actual_png_pages == expected_pages
    )
    if actual_pdf_pages is not None and actual_pdf_pages != expected_pages:
        ooxml_audit.setdefault("issues", []).append(
            f"PDF page count {actual_pdf_pages} does not match PPTX slide count {expected_pages}"
        )
    if actual_png_pages != expected_pages:
        ooxml_audit.setdefault("issues", []).append(
            f"PNG preview count {actual_png_pages} does not match PPTX slide count {expected_pages}"
        )

    contract_audit = None
    finalized_result: dict[str, Any] | None = None
    if args.result_json and args.case_json and Path(args.case_json).exists():
        finalized_result = finalize_result_json(
            Path(args.result_json), Path(args.case_json), pptx_path, pdf_path,
            out_dir, work_dir, ooxml_audit, render_ready,
        )
    elif args.result_json or args.case_json:
        contract_audit = {"valid": False, "deliverables_ready": False, "errors": ["Both --result-json and an existing --case-json are required"], "warnings": []}

    build_report_path = work_dir / "build_report.json"
    build_report = json.loads(build_report_path.read_text(encoding="utf-8")) if build_report_path.exists() else {}
    plan_val_path = work_dir / "plan_validation_report.json"
    plan_val = json.loads(plan_val_path.read_text(encoding="utf-8")) if plan_val_path.exists() else {}
    c6d = dict((plan_val.get("metrics") or {}).get("completeness_6d") or {})
    requested_mode = build_report.get("requested_template_mode", build_report.get("template_mode"))
    template_ok = bool(build_report.get("template_mode")) and (
        requested_mode == "clean_fallback" or bool(build_report.get("template_path"))
    )
    c6d["template_constraints"] = template_ok
    c6d["render_verification"] = render_ready

    render_log = {
        "pptx_file": str(pptx_path),
        "pptx_sha256": sha256_file(pptx_path),
        "template_mode": build_report.get("template_mode"),
        "template_path": build_report.get("template_path"),
        "theme_palette_extracted": build_report.get("theme_palette_extracted", {}),
        "font_used": build_report.get("font_used"),
        "font_audit": build_report.get("font_audit", []),
        "change_log": build_report.get("change_log", []),
        "completeness_6d": c6d,
        "pdf_render": pdf_res,
        "png_render": png_res,
        "expected_slide_count": expected_pages,
        "actual_pdf_page_count": actual_pdf_pages,
        "actual_png_page_count": actual_png_pages,
        "render_ready": render_ready,
        "contact_sheet": contact_res,
    }
    (out_dir / "render_and_change_log.json").write_text(json.dumps(render_log, ensure_ascii=False, indent=2), encoding="utf-8")
    if args.result_json and args.case_json and Path(args.case_json).exists():
        contract_audit = audit_result_contract(Path(args.result_json), Path(args.case_json), render_ready)

    audit_report = {
        "ooxml_audit": ooxml_audit,
        "pdf_rendered": bool(pdf_res.get("rendered")),
        "render_ready": render_ready,
        "expected_slide_count": expected_pages,
        "actual_pdf_page_count": actual_pdf_pages,
        "png_count": actual_png_pages,
        "visual_audit": visual_audit,
        "contract_audit": contract_audit,
        "completeness_6d": c6d,
    }
    (work_dir / "audit_report.json").write_text(json.dumps(audit_report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(audit_report, ensure_ascii=False, indent=2))
    if contract_audit and not contract_audit["valid"]:
        return 2
    if not render_ready or ooxml_audit.get("issues"):
        return 3
    if finalized_result is not None and finalized_result.get("status") != "completed":
        return 4
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
