#!/usr/bin/env python3
"""Step 1: Probe container environment, resources.yaml, input files, case.json contract, and PPTX templates.

Produces:
  - <work_dir>/env_probe.json
  - <work_dir>/input_manifest.json
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from contract_utils import required_contract_fields
from presentation_io import open_presentation


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def check_python_modules() -> dict[str, Any]:
    import importlib.metadata
    import warnings
    modules = ["pptx", "pymupdf", "pdfplumber", "pypdf", "PIL", "yaml", "jsonschema", "matplotlib"]
    results: dict[str, Any] = {}
    for mod in modules:
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                m = __import__(mod)
            ver = None
            try:
                ver = importlib.metadata.version(mod)
            except Exception:
                ver = getattr(m, "__version__", "unknown")
            results[mod] = {"available": True, "version": ver}
        except Exception:
            results[mod] = {"available": False, "version": None}
    return results


def check_cli_tools() -> dict[str, Any]:
    tools = ["soffice", "libreoffice", "pdftoppm", "pdfimages", "fc-list", "gs", "python3"]
    results: dict[str, Any] = {}
    for tool in tools:
        found = shutil.which(tool)
        results[tool] = {"available": bool(found), "path": found}
    return results


def list_installed_fonts() -> dict[str, Any]:
    fc = shutil.which("fc-list")
    if not fc:
        return {"available": False, "cjk_fonts": [], "latin_fonts": [], "sample_count": 0}
    try:
        out = subprocess.check_output([fc, ":", "family"], text=True, stderr=subprocess.DEVNULL, timeout=15)
        families = sorted({line.strip().split(",")[0].strip() for line in out.splitlines() if line.strip()})
        cjk_keywords = ("cjk", "noto sans sc", "noto serif sc", "wenquanyi", "wqy", "source han", "simhei", "simsun", "yahei", "pingfang", "heiti", "songti", "droid sans fallback", "ar pl")
        cjk = [f for f in families if any(k in f.lower() for k in cjk_keywords)]
        latin_pref = [f for f in families if any(k in f.lower() for k in ("dejavu", "liberation", "noto sans", "carlito", "calibri", "arial", "roboto", "ubuntu", "lato"))]
        return {
            "available": True,
            "total_families": len(families),
            "cjk_fonts": cjk[:25],
            "latin_fonts": latin_pref[:25],
        }
    except Exception as exc:
        return {"available": False, "error": str(exc), "cjk_fonts": [], "latin_fonts": []}


def inspect_pptx(path: Path, work_dir: Path | None = None) -> dict[str, Any]:
    info: dict[str, Any] = {"path": str(path), "inspectable": False}
    try:
        from pptx import Presentation
    except Exception as exc:
        info["error"] = f"python-pptx unavailable: {exc}"
        return info

    try:
        prs = open_presentation(path, work_dir)
        w_in = round(prs.slide_width / 914400.0, 3) if prs.slide_width else None
        h_in = round(prs.slide_height / 914400.0, 3) if prs.slide_height else None
        layouts = []
        for idx, layout in enumerate(prs.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                ph_type = str(ph.placeholder_format.type)
                phs.append({
                    "idx": ph.placeholder_format.idx,
                    "type": ph_type,
                    "name": ph.name,
                    "left_in": round(ph.left / 914400.0, 2) if ph.left is not None else None,
                    "top_in": round(ph.top / 914400.0, 2) if ph.top is not None else None,
                    "width_in": round(ph.width / 914400.0, 2) if ph.width is not None else None,
                    "height_in": round(ph.height / 914400.0, 2) if ph.height is not None else None,
                })
            layouts.append({"index": idx, "name": layout.name, "placeholders": phs})

        existing_slides = []
        for s_idx, slide in enumerate(prs.slides):
            title_txt = ""
            if slide.shapes.title and slide.shapes.title.has_text_frame:
                title_txt = slide.shapes.title.text_frame.text.strip().replace("\n", " ")[:120]
            has_notes = False
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                has_notes = bool(slide.notes_slide.notes_text_frame.text.strip())
            existing_slides.append({
                "slide_index": s_idx,
                "layout_name": slide.slide_layout.name if slide.slide_layout else None,
                "title": title_txt,
                "shape_count": len(slide.shapes),
                "has_notes": has_notes,
            })

        info.update({
            "inspectable": True,
            "slide_width_in": w_in,
            "slide_height_in": h_in,
            "aspect_ratio": round(w_in / h_in, 3) if (w_in and h_in) else None,
            "master_count": len(prs.slide_masters),
            "layout_count": len(layouts),
            "layouts": layouts,
            "existing_slide_count": len(existing_slides),
            "existing_slides": existing_slides,
            "suggested_mode": "adapt_starting_deck" if len(existing_slides) >= 2 else "template_master",
        })
    except Exception as exc:
        info["error"] = str(exc)
    return info


def read_resources_yaml(candidates: list[Path]) -> dict[str, Any]:
    for p in candidates:
        if p.exists() and p.is_file():
            raw = p.read_text(encoding="utf-8", errors="replace")
            parsed: Any = None
            try:
                import yaml
                parsed = yaml.safe_load(raw)
            except Exception:
                parsed = raw[:4000]
            return {"found": True, "path": str(p), "content": parsed}
    return {"found": False, "path": None, "content": None}


def classify_file(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".pdf":
        return "pdf"
    if ext in (".pptx", ".potx"):
        return "presentation_template_or_deck"
    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".webp", ".svg"):
        return "image"
    if ext in (".md", ".txt", ".rst"):
        return "text_document"
    if ext in (".json", ".yaml", ".yml"):
        return "structured_config"
    if ext in (".csv", ".tsv", ".xlsx"):
        return "tabular_data"
    return "other"


def init_result_skeleton(case_data: dict[str, Any], out_path: Path, force: bool = False) -> dict[str, Any]:
    """Bootstrap a contract-compliant result.json skeleton on Step 0 so partial/timeout runs still preserve schema."""
    if out_path.exists() and not force:
        return {"initialized": False, "path": str(out_path), "reason": "already_exists"}

    case_id = case_data.get("case_id") or case_data.get("id") or "unknown_case"
    skeleton: dict[str, Any] = {
        "case_id": case_id,
        "status": "in_progress",
        "sources": [],
        "uncertainties": ["Initialized skeleton at Step 0; final deliverables pending."],
        "change_log": [],
    }
    contract = case_data.get("output_contract")
    for k in required_contract_fields(contract):
        if k not in skeleton:
            skeleton[k] = None

    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(skeleton, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"initialized": True, "path": str(out_path), "keys": list(skeleton.keys())}


def main() -> int:
    parser = argparse.ArgumentParser(description="Probe runtime environment and input files.")
    parser.add_argument("--input-dir", default="/input", help="Input directory containing case.json and source files")
    parser.add_argument("--work-dir", default="/app/work", help="Working directory for intermediate files")
    parser.add_argument("--resources-yaml", default="", help="Optional explicit path to environment/resources.yaml")
    parser.add_argument("--init-result", default="", help="Optional output path to bootstrap contract-compliant result.json skeleton")
    parser.add_argument("--force-init-result", action="store_true", help="Overwrite existing result.json when using --init-result")
    args = parser.parse_args()

    input_dir = Path(args.input_dir)
    work_dir = Path(args.work_dir)
    work_dir.mkdir(parents=True, exist_ok=True)

    # Checkpoint the contract before hashing or inspecting potentially large/corrupt inputs.
    case_path = input_dir / "case.json"
    case_data: dict[str, Any] | None = None
    case_json_error: str | None = None
    if case_path.exists():
        try:
            case_data = json.loads(case_path.read_text(encoding="utf-8"))
        except Exception as exc:
            case_json_error = str(exc)
    init_result: dict[str, Any] | None = None
    if args.init_result and case_data is not None:
        init_result = init_result_skeleton(case_data, Path(args.init_result), force=args.force_init_result)

    res_candidates = []
    if args.resources_yaml:
        res_candidates.append(Path(args.resources_yaml))
    res_candidates.extend([
        Path("environment/resources.yaml"),
        Path("/app/environment/resources.yaml"),
        Path("/environment/resources.yaml"),
        input_dir / "environment/resources.yaml",
    ])

    env_probe = {
        "platform": platform.platform(),
        "python_version": sys.version.split()[0],
        "cwd": os.getcwd(),
        "python_modules": check_python_modules(),
        "cli_tools": check_cli_tools(),
        "fonts": list_installed_fonts(),
        "resources_yaml": read_resources_yaml(res_candidates),
    }

    manifest: dict[str, Any] = {
        "input_dir": str(input_dir),
        "exists": input_dir.exists(),
        "case_id": None,
        "output_contract": None,
        "case_json_summary": None,
        "files": [],
        "pptx_inspections": [],
    }

    if input_dir.exists():
        for root, _, filenames in os.walk(input_dir):
            for fname in sorted(filenames):
                fpath = Path(root) / fname
                rel = str(fpath.relative_to(input_dir)).replace("\\", "/")
                ftype = classify_file(fpath)
                entry = {
                    "rel_path": rel,
                    "abs_path": str(fpath),
                    "type": ftype,
                    "size_bytes": fpath.stat().st_size,
                    "sha256": sha256_file(fpath),
                }
                manifest["files"].append(entry)
                if ftype == "presentation_template_or_deck":
                    manifest["pptx_inspections"].append(inspect_pptx(fpath, work_dir / "probe_compat"))

        if case_data is not None:
            manifest["case_id"] = case_data.get("case_id") or case_data.get("id")
            manifest["output_contract"] = case_data.get("output_contract")
            manifest["case_json_summary"] = {
                "top_level_keys": list(case_data.keys()),
                "constraints": {
                    k: case_data[k]
                    for k in case_data
                    if any(tok in k.lower() for tok in ("audience", "duration", "time", "slide", "page", "goal", "template", "language", "topic", "constraint"))
                },
            }
        elif case_json_error:
            manifest["case_json_error"] = case_json_error
        if init_result is not None:
            manifest["init_result"] = init_result

    (work_dir / "env_probe.json").write_text(json.dumps(env_probe, ensure_ascii=False, indent=2), encoding="utf-8")
    (work_dir / "input_manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({
        "status": "ok",
        "env_probe": str(work_dir / "env_probe.json"),
        "input_manifest": str(work_dir / "input_manifest.json"),
        "case_id": manifest["case_id"],
        "file_count": len(manifest["files"]),
        "pptx_count": len(manifest["pptx_inspections"]),
        "has_soffice": env_probe["cli_tools"]["soffice"]["available"] or env_probe["cli_tools"]["libreoffice"]["available"],
        "has_pptx_lib": env_probe["python_modules"]["pptx"]["available"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
