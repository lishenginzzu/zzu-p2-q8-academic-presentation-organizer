#!/usr/bin/env python3
"""Step 3: Validate presentation_plan.json quantitatively & logically before building PPTX.

Checks:
  1. Required schema fields and valid types
  2. Exact slide-count & speaking-time budget compliance
  3. Per-slide spoken-script pacing (EN words/min or ZH chars/min)
  4. Speaker-notes non-duplication (Jaccard overlap vs slide bullets < 0.55)
  5. Anti-linear-dump check (action titles vs generic paper section headings)
  6. Evidence anchoring & source file existence check (when source_index.json is provided)
  7. Conclusions-on-screen rule (no bare 'Thank You' as final main slide)
  8. 4-axis Q&A readiness & valid linked_slide_id cross-references
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any

GENERIC_TITLES = {
    "introduction", "background", "related work", "method", "methods", "methodology",
    "experiments", "experimental setup", "results", "discussion", "conclusion", "conclusions",
    "summary", "thank you", "thanks", "q&a", "questions", "references", "outline", "agenda",
    "引言", "背景", "研究背景", "相关工作", "方法", "研究方法", "实验", "实验设置",
    "结果", "实验结果", "讨论", "结论", "总结", "谢谢", "致谢", "感谢聆听", "目录", "大纲",
}

THANK_YOU_PATTERNS = ("thank you", "thanks for", "谢谢", "致谢", "感谢聆听", "感谢各位")


def tokenize(text: str) -> set[str]:
    if not text:
        return set()
    # Extract English words and individual CJK bigrams/chars for language-agnostic overlap
    en_tokens = re.findall(r"[a-z0-9]+", text.lower())
    cjk_chars = re.findall(r"[\u4e00-\u9fff]", text)
    cjk_bigrams = [cjk_chars[i] + cjk_chars[i + 1] for i in range(len(cjk_chars) - 1)]
    return set(en_tokens) | set(cjk_bigrams if cjk_bigrams else cjk_chars)


def jaccard_overlap(a: str, b: str) -> float:
    ta, tb = tokenize(a), tokenize(b)
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / len(ta | tb)


def estimate_speaking_sec(script: str, lang: str) -> float:
    cjk_count = len(re.findall(r"[\u4e00-\u9fff]", script))
    en_words = len(re.findall(r"[A-Za-z0-9]+(?:['-][A-Za-z0-9]+)*", script))
    if lang == "zh" or (cjk_count > en_words):
        # ~210 CJK chars/min = 3.5 chars/sec; plus English terms at ~2.1 words/sec
        return round(cjk_count / 3.5 + en_words / 2.1, 1)
    # ~125 English words/min = 2.08 words/sec
    return round(en_words / 2.08 + cjk_count / 3.5, 1)


def number_in_text(value: str, text: str) -> bool:
    """Match a numeric token without accepting 31.4 inside an unrelated 131.4."""
    value = str(value).strip()
    if not value:
        return True
    candidates = {value, value.replace(",", "")}
    if value.endswith(".0"):
        candidates.add(value[:-2])
    normalized = text.replace(",", "")
    for candidate in candidates:
        pattern = rf"(?<![\d.]){re.escape(candidate)}(?![\d.])"
        if re.search(pattern, normalized):
            return True
    return False


def source_ref_parts(ref: str) -> tuple[str, int | None]:
    filename = ref.split("#", 1)[0].strip()
    match = re.search(r"#p\.(\d+)(?:\D|$)", ref)
    return filename, int(match.group(1)) if match else None


def schema_validation_errors(plan: dict[str, Any]) -> list[str]:
    """Validate against schemas/presentation_plan.schema.json when jsonschema is available."""
    try:
        import jsonschema
    except Exception:
        return []

    schema_path = Path(__file__).resolve().parent.parent / "schemas" / "presentation_plan.schema.json"
    if not schema_path.exists():
        return []

    try:
        schema = json.loads(schema_path.read_text(encoding="utf-8"))
        validator_cls = jsonschema.validators.validator_for(schema)
        validator_cls.check_schema(schema)
        validator = validator_cls(schema)
        out: list[str] = []
        for err in validator.iter_errors(plan):
            loc = ".".join(str(p) for p in err.path) if err.path else "(root)"
            out.append(f"[schema] {loc}: {err.message}")
        return out
    except Exception:
        return []


def validate_plan(plan: dict[str, Any], source_index: dict[str, Any] | None = None) -> dict[str, Any]:
    errors: list[str] = []
    warnings: list[str] = []
    metrics: dict[str, Any] = {}

    missing_top = []
    for key in ("case_id", "meta", "audience_analysis", "time_budget", "evidence_ledger", "selection_decisions", "slides", "qa_prep"):
        if key not in plan:
            missing_top.append(f"Missing required top-level field: {key}")

    errors.extend(missing_top)
    # Structural violations are blocking: the builder must not emit a deck whose
    # companion map cannot be generated or whose required scientific fields are absent.
    errors.extend(schema_validation_errors(plan))

    if missing_top or not isinstance(plan.get("meta"), dict) or not isinstance(plan.get("time_budget"), dict) or not isinstance(plan.get("slides"), list) or not isinstance(plan.get("qa_prep"), list):
        return {"status": "FAIL", "errors": errors, "warnings": warnings, "metrics": metrics}

    meta = plan["meta"]
    tb = plan["time_budget"]
    slides = plan["slides"]
    qa_prep = plan["qa_prep"]
    ledger = plan.get("evidence_ledger") or []
    lang = meta.get("language", "zh")

    main_slides = [s for s in slides if s.get("role") == "main"]
    backup_slides = [s for s in slides if s.get("role") == "backup"]
    slide_id_list = [s.get("slide_id") for s in slides]
    slide_ids = set(slide_id_list)
    if len(slide_id_list) != len(slide_ids):
        duplicates = sorted({str(sid) for sid in slide_id_list if slide_id_list.count(sid) > 1})
        errors.append(f"Duplicate slide_id values: {duplicates}")
    if not ledger:
        errors.append("evidence_ledger must contain at least one source-bound claim")

    # 0. Build evidence ledger index
    ledger_by_id: dict[str, dict[str, Any]] = {}
    for row in ledger:
        cid = row.get("claim_id")
        if not cid:
            errors.append("evidence_ledger entry missing claim_id")
            continue
        if cid in ledger_by_id:
            errors.append(f"Duplicate claim_id in evidence_ledger: '{cid}'")
        ledger_by_id[cid] = row
        if not row.get("source_ref"):
            errors.append(f"evidence_ledger '{cid}' missing source_ref")

    # 1. Fixed slide-count checks. target_total_slides disambiguates a total cap
    # from target_main_slides; the legacy fallback retains the original convention.
    target_main = int(tb.get("target_main_slides", len(main_slides)))
    planned_backups = int(tb.get("planned_backup_slides", len(backup_slides)))
    strict_count = bool(tb.get("strict_slide_count", True))
    strict_total_incl = bool(tb.get("strict_total_includes_backup", False))
    if strict_total_incl:
        target_total = int(tb.get("target_total_slides", target_main))
        if len(slides) != target_total:
            errors.append(f"Strict total slide count mismatch: planned {len(slides)} vs target {target_total}")
        if "target_total_slides" in tb and len(main_slides) != target_main:
            errors.append(f"Strict main slide count mismatch: planned {len(main_slides)} vs target {target_main}")
    elif strict_count and len(main_slides) != target_main:
        errors.append(f"Strict main slide count mismatch: planned {len(main_slides)} vs target {target_main}")
    elif abs(len(main_slides) - target_main) > 1:
        warnings.append(f"Main slide count ({len(main_slides)}) differs from target ({target_main})")
    if len(backup_slides) != planned_backups:
        errors.append(f"Backup slide count mismatch: planned {len(backup_slides)} vs declared {planned_backups}")

    # 2. Fixed duration and pacing checks. Backup slides carry zero main-talk time.
    target_sec = int(tb.get("target_duration_sec", 600))
    buffer_sec = int(tb.get("buffer_sec", 0))
    allocated_main_sec = sum(int(s.get("allocated_sec", 0)) for s in main_slides)
    total_with_buffer = allocated_main_sec + buffer_sec
    if abs(total_with_buffer - target_sec) > 15:
        errors.append(
            f"Duration mismatch: main allocated ({allocated_main_sec}s) + buffer ({buffer_sec}s) = "
            f"{total_with_buffer}s vs fixed target {target_sec}s (tolerance ±15s)"
        )
    elif total_with_buffer != target_sec:
        warnings.append(
            f"Minor duration drift: main allocated ({allocated_main_sec}s) + buffer ({buffer_sec}s) = "
            f"{total_with_buffer}s vs target {target_sec}s (within ±15s tolerance)"
        )
    if allocated_main_sec <= 0:
        errors.append("Main-slide speaking allocation must be greater than zero")
    if any(int(s.get("allocated_sec", 0)) != 0 for s in backup_slides):
        errors.append("Backup slides must use allocated_sec=0 and remain outside the main speaking budget")

    # 3. Source file set and file/page-local text for anti-fabrication verification.
    known_files: set[str] = set()
    source_text_by_file: dict[str, str] = {}
    source_pages: dict[str, dict[int, str]] = {}
    if source_index:
        for f in source_index.get("all_source_files", []):
            known_files.add(Path(f).name)
            known_files.add(f)
        for pdf in source_index.get("pdfs", []):
            filename = str(pdf.get("file") or "")
            keys = {filename, Path(filename).name}
            page_map = source_pages.setdefault(filename, {})
            chunks = []
            for pg in pdf.get("pages", []):
                text = pg.get("text") or ""
                chunks.append(text)
                try:
                    page_map[int(pg.get("page"))] = text
                except Exception:
                    continue
            for key in keys:
                if key:
                    source_pages[key] = page_map
                    source_text_by_file[key] = "\n".join(chunks)
        for td in source_index.get("text_docs", []):
            filename = str(td.get("file") or "")
            text = td.get("text") if td.get("text") is not None else td.get("preview") or ""
            for key in {filename, Path(filename).name}:
                if key:
                    source_text_by_file[key] = str(text)

    def text_for_ref(ref: str) -> str:
        filename, page = source_ref_parts(ref)
        if page is not None and filename in source_pages:
            return source_pages[filename].get(page, "")
        return source_text_by_file.get(filename, source_text_by_file.get(Path(filename).name, ""))

    # 4. Per-slide checks
    section_time: dict[str, int] = {}
    est_spoken_total = 0.0
    slide_diagnostics = []
    spoken_scripts: list[tuple[str, str]] = []
    cited_claim_ids: set[str] = set()
    label_values_seen: dict[str, set[str]] = {}

    for s in slides:
        sid = s.get("slide_id", "UNKNOWN")
        role = s.get("role", "main")
        sec = s.get("section", "unknown")
        alloc = int(s.get("allocated_sec", 0))
        title = (s.get("title") or "").strip()
        bullets = s.get("bullets") or []
        right_bullets = s.get("right_column_bullets") or []
        notes = s.get("speaker_notes") or {}
        script = (notes.get("spoken_script") or "").strip()
        refs = s.get("evidence_refs") or []
        cids = s.get("claim_ids") or []

        if role == "main":
            section_time[sec] = section_time.get(sec, 0) + alloc
            if alloc < 15 or alloc > 210:
                warnings.append(f"{sid}: allocated_sec={alloc}s is outside recommended 15-210s per slide")

        # Generic title check (anti-linear-dump)
        norm_title = re.sub(r"^\d+[\.\)\s]+", "", title).strip().lower()
        if sec not in ("title", "backup") and norm_title in GENERIC_TITLES:
            errors.append(f"{sid}: generic section title '{title}' — rewrite as an action claim")

        # Density and visual-payload integrity checks
        if len(bullets) > 4:
            warnings.append(f"{sid}: {len(bullets)} bullets exceeds recommended max (4)")
        vis = s.get("visual") or {}
        if not isinstance(vis, dict):
            vis = {}
        vis_type = vis.get("type", "none")
        if right_bullets and vis_type not in (None, "none"):
            errors.append(f"{sid}: right_column_bullets would be dropped when visual.type={vis_type}; move them to bullets or Backup")
        if vis_type == "image" and not vis.get("image_path"):
            errors.append(f"{sid}: image visual requires image_path")
        if vis_type == "table":
            headers = vis.get("table_headers") or []
            rows = vis.get("table_rows") or []
            if headers and any(len(row) != len(headers) for row in rows):
                errors.append(f"{sid}: every table row must have exactly {len(headers)} cells")
        if vis_type == "kpi_cards" and len(vis.get("kpi_cards") or []) > 4:
            errors.append(f"{sid}: kpi_cards supports at most 4 items; move secondary metrics to Backup")
        if vis_type == "pipeline_steps" and not 2 <= len(vis.get("pipeline_steps") or []) <= 5:
            errors.append(f"{sid}: pipeline_steps requires 2-5 items")
        if vis_type == "bar_chart" and (not vis.get("chart_categories") or not vis.get("chart_series")):
            errors.append(f"{sid}: bar_chart requires non-empty chart_categories and chart_series")
        if vis_type == "comparison_cards" and not 1 <= len(vis.get("comparison_cards") or []) <= 2:
            errors.append(f"{sid}: comparison_cards requires 1-2 items")

        kpi_text = " ".join(
            f"{c.get('label', '')} {c.get('value', '')} {c.get('delta', '')} {c.get('detail', '')}"
            for c in (vis.get("kpi_cards") or []) if isinstance(c, dict)
        )
        steps_text = " ".join(
            f"{st.get('title', '')} {st.get('detail', '')}"
            for st in (vis.get("pipeline_steps") or []) if isinstance(st, dict)
        )
        chart_text = " ".join(
            [str(vis.get("chart_title", ""))]
            + [str(c) for c in (vis.get("chart_categories") or [])]
            + [
                f"{sr.get('name', '')} {' '.join(str(v) for v in (sr.get('values') or []))}"
                for sr in (vis.get("chart_series") or []) if isinstance(sr, dict)
            ]
        )
        comp_text = " ".join(
            f"{cc.get('heading', '')} {' '.join(str(p) for p in (cc.get('points') or []))}"
            for cc in (vis.get("comparison_cards") or []) if isinstance(cc, dict)
        )
        vis_parts = [
            vis.get("caption", ""), vis.get("callout_text", ""), s.get("takeaway_banner", ""),
            kpi_text, steps_text, chart_text, comp_text,
            " ".join(vis.get("table_headers") or []),
            " ".join(" ".join(str(x) for x in r) for r in (vis.get("table_rows") or [])),
        ]
        slide_visible_text = " ".join(
            [title, s.get("single_claim", ""), " ".join(bullets), " ".join(right_bullets)] + vis_parts
        )
        slide_full_text = slide_visible_text + " " + script

        # Evidence anchoring and reverse ledger coverage
        if sec != "title" and not refs:
            errors.append(f"{sid}: missing evidence_refs for non-title slide")
        if known_files:
            for ref in refs:
                fname = source_ref_parts(ref)[0]
                if fname and fname not in known_files and Path(fname).name not in known_files:
                    errors.append(f"{sid}: evidence_ref '{ref}' file not found in source_index")

        if sec != "title" and not cids:
            errors.append(f"{sid}: non-title slide has no claim_ids linked to evidence_ledger")
        for cid in cids:
            if cid not in ledger_by_id:
                errors.append(f"{sid}: references unknown claim_id '{cid}' not in evidence_ledger")
                continue
            cited_claim_ids.add(cid)
            row = ledger_by_id[cid]
            row_ref = row.get("source_ref", "")
            if source_index and row_ref and not any(source_ref_parts(ref) == source_ref_parts(row_ref) for ref in refs):
                errors.append(f"{sid}: evidence_refs do not include cited claim '{cid}' source anchor '{row_ref}'")
            for num in row.get("key_numbers") or []:
                val_str = str(num.get("value", "")).strip()
                lbl = str(num.get("label", "")).strip().lower()
                unit = str(num.get("unit", "")).strip()
                if val_str and not number_in_text(val_str, slide_full_text):
                    warnings.append(f"{sid}: ledger claim '{cid}' key number '{val_str}{unit}' ({lbl}) not found on slide or notes")
                if lbl and val_str:
                    label_values_seen.setdefault(f"{lbl} | {row_ref}", set()).add(f"{val_str}{unit}")

        # Speaker notes check
        if not script:
            errors.append(f"{sid}: speaker_notes.spoken_script is empty")
        else:
            est_sec = estimate_speaking_sec(script, lang)
            if role == "main":
                est_spoken_total += est_sec
                if alloc > 0 and abs(est_sec - alloc) > max(20, alloc * 0.45):
                    warnings.append(
                        f"{sid}: spoken script est ~{est_sec}s vs allocated {alloc}s (adjust script length or pacing)"
                    )
            overlap = round(jaccard_overlap(slide_visible_text, script), 3)
            if overlap >= 0.72 and sec != "title":
                errors.append(f"{sid}: speaker notes nearly duplicate visible slide text ({overlap} >= 0.72)")
            elif overlap >= 0.55 and sec != "title":
                warnings.append(f"{sid}: speaker notes overlap with visible slide content is elevated ({overlap} >= 0.55); prefer spoken elaboration")
            spoken_scripts.append((str(sid), script))

            slide_diagnostics.append({
                "slide_id": sid,
                "role": role,
                "allocated_sec": alloc,
                "estimated_spoken_sec": est_sec,
                "notes_slide_overlap": overlap,
                "evidence_ref_count": len(refs),
            })

    for i, (sid_a, script_a) in enumerate(spoken_scripts):
        for sid_b, script_b in spoken_scripts[i + 1:]:
            cross_overlap = jaccard_overlap(script_a, script_b)
            if cross_overlap >= 0.80:
                errors.append(f"{sid_a}/{sid_b}: speaker scripts are near-duplicates (Jaccard {cross_overlap:.3f} >= 0.80)")

    speaking_ratio = (est_spoken_total / allocated_main_sec) if allocated_main_sec else 0.0
    if allocated_main_sec and not 0.55 <= speaking_ratio <= 1.25:
        warnings.append(
            f"Aggregate spoken script estimate {est_spoken_total:.1f}s is only {speaking_ratio:.0%} "
            f"of the {allocated_main_sec}s main-slide allocation; rehearse and resize scripts"
        )

    # 4b. Forward ledger coverage, cross-slide consistency & source-grounded number check
    orphan_claims = []
    conflicting_numbers = []
    unverified_source_numbers = []
    if ledger_by_id:
        for cid, row in ledger_by_id.items():
            if row.get("disposition") in ("main", "backup") and cid not in cited_claim_ids:
                orphan_claims.append(cid)
                errors.append(f"evidence_ledger claim '{cid}' (disposition={row.get('disposition')}) is never cited by any slide")
            row_ref = row.get("source_ref", "")
            if source_index is not None:
                fname = source_ref_parts(row_ref)[0]
                if fname and fname not in known_files and Path(fname).name not in known_files:
                    errors.append(f"evidence_ledger '{cid}' source_ref file not found in source_index: '{row_ref}'")
                ref_text = text_for_ref(row_ref)
                for num in row.get("key_numbers") or []:
                    val_str = str(num.get("value", "")).strip()
                    if not val_str:
                        continue
                    if num.get("derived") or num.get("derivation"):
                        if not num.get("derivation"):
                            warnings.append(f"evidence_ledger '{cid}' derived number '{val_str}' should explain its derivation")
                        continue
                    if not ref_text or not number_in_text(val_str, ref_text):
                        item = {"claim_id": cid, "label": num.get("label", ""), "value": val_str, "unit": num.get("unit", ""), "source_ref": row_ref}
                        unverified_source_numbers.append(item)
                        warnings.append(
                            f"evidence_ledger '{cid}' key number '{val_str}{num.get('unit', '')}' ({num.get('label', '')}) "
                            f"not found at its cited source anchor '{row_ref}' — verify against source or set derived=true"
                        )
        for scoped_label, vals in label_values_seen.items():
            if len(vals) > 1:
                label = scoped_label.split(" | ", 1)[0]
                conflicting_numbers.append({"label": scoped_label, "values": sorted(vals)})
                errors.append(f"Conflicting values for metric '{label}' at the same source anchor: {sorted(vals)}")

    # 5. Conclusions-on-screen check
    if main_slides:
        last_main = main_slides[-1]
        last_title_l = (last_main.get("title") or "").lower()
        if any(p in last_title_l for p in THANK_YOU_PATTERNS):
            errors.append(
                f"{last_main.get('slide_id')}: final main slide appears to be a bare 'Thank You' slide; "
                "keep Conclusions/Takeaway slide on screen during Q&A instead."
            )

    # 6. Q&A 4-axis coverage, two hostile probes, and cross-reference integrity.
    covered_axes = set()
    qa_ids: set[str] = set()
    fairness_probe = False
    generalization_probe = False
    for qa in qa_prep:
        qid = qa.get("qa_id", "QA?")
        axis = qa.get("axis")
        if qid in qa_ids:
            errors.append(f"Duplicate qa_id: '{qid}'")
        qa_ids.add(qid)
        if axis:
            covered_axes.add(axis)
        for required_text in ("likely_question", "talking_point", "linked_slide_id"):
            if not str(qa.get(required_text) or "").strip():
                errors.append(f"{qid}: {required_text} must be non-empty")
        refs = qa.get("evidence_refs") or []
        if not refs:
            errors.append(f"{qid}: Q&A entry missing evidence_refs")
        if known_files:
            for ref in refs:
                fname = source_ref_parts(ref)[0]
                if fname and fname not in known_files and Path(fname).name not in known_files:
                    errors.append(f"{qid}: evidence_ref '{ref}' file not found in source_index")
        linked = qa.get("linked_slide_id")
        if linked and linked not in slide_ids:
            errors.append(f"{qid}: linked_slide_id '{linked}' does not exist in slides")
        probe_text = " ".join(str(qa.get(k) or "") for k in ("likely_question", "why_audience_asks", "talking_point")).lower()
        if axis in ("controls", "data") and any(t in probe_text for t in (
            "baseline", "fair", "confound", "equal compute", "ablation", "control", "cohort", "sample", "statist", "bias",
            "对照", "公平", "混杂", "消融", "样本", "偏差", "统计"
        )):
            fairness_probe = True
        if axis == "limitations" and any(t in probe_text for t in (
            "generaliz", "out-of-distribution", "transfer", "real-world", "deployment", "clinical", "robust", "domain", "scal", "external", "failure",
            "泛化", "分布外", "迁移", "临床", "部署", "鲁棒", "外部", "边界", "失效"
        )):
            generalization_probe = True

    missing_axes = sorted({"mechanism", "data", "controls", "limitations"} - covered_axes)
    if missing_axes:
        errors.append(f"Q&A prep does not cover mandatory axes: {', '.join(missing_axes)}")
    if not fairness_probe:
        warnings.append("Q&A prep should include an explicit confounder/baseline-fairness/control probe")
    if not generalization_probe:
        warnings.append("Q&A prep should include an explicit out-of-distribution/generalization/boundary probe")

    decisions = plan.get("selection_decisions") or []
    if not decisions:
        errors.append("selection_decisions must record at least one include/compress/backup/omit rationale")
    for idx, decision in enumerate(decisions, start=1):
        target = decision.get("target_slide_id")
        action = decision.get("decision")
        if action != "omit" and not target:
            errors.append(f"selection_decisions[{idx}]: non-omit decision requires target_slide_id")
        if target and target not in slide_ids:
            errors.append(f"selection_decisions[{idx}]: unknown target_slide_id '{target}'")
        ref = decision.get("source_ref")
        if ref and known_files:
            fname = source_ref_parts(ref)[0]
            if fname and fname not in known_files and Path(fname).name not in known_files:
                errors.append(f"selection_decisions[{idx}]: source_ref '{ref}' file not found in source_index")

    if main_slides and main_slides[-1].get("section") != "conclusion":
        errors.append(f"{main_slides[-1].get('slide_id')}: final main slide must use section='conclusion'")

    sections_present = {s.get("section") for s in main_slides}
    exhibits_used = sum(
        1 for s in slides
        if isinstance(s.get("visual"), dict) and s["visual"].get("type") not in (None, "none")
    )
    completeness_6d = {
        "research_mainline": all(
            section in sections_present
            for section in ("context_and_problem", "method_and_design", "results_and_diagnostics", "conclusion")
        ),
        "slide_structure": not any(
            token in e.lower() for e in errors for token in ("slide count", "duration", "backup slide")
        ),
        "exhibit_binding": exhibits_used >= 1 and not any("evidence_ref" in e for e in errors),
        "delivery_logic": (
            not any("spoken" in e.lower() or "speaker" in e.lower() or "thank you" in e.lower() for e in errors)
            and len(covered_axes) == 4
            and 0.45 <= speaking_ratio <= 1.35
        ),
        "template_constraints": bool(meta.get("template_mode")),
        "render_verification": "pending_render",
    }

    metrics = {
        "main_slide_count": len(main_slides),
        "backup_slide_count": len(backup_slides),
        "target_duration_sec": target_sec,
        "allocated_main_sec": allocated_main_sec,
        "buffer_sec": buffer_sec,
        "estimated_spoken_main_sec": round(est_spoken_total, 1),
        "estimated_to_allocated_speaking_ratio": round(speaking_ratio, 3),
        "fairness_hostile_probe": fairness_probe,
        "generalization_hostile_probe": generalization_probe,
        "section_time_ratios": {
            k: round(v / allocated_main_sec, 3) for k, v in section_time.items()
        } if allocated_main_sec > 0 else {},
        "qa_count": len(qa_prep),
        "qa_axes_covered": sorted(covered_axes),
        "ledger_claim_count": len(ledger_by_id),
        "ledger_claims_cited": len(cited_claim_ids),
        "orphan_claims": orphan_claims,
        "conflicting_numbers": conflicting_numbers,
        "unverified_source_numbers": unverified_source_numbers,
        "completeness_6d": completeness_6d,
        "slide_diagnostics": slide_diagnostics,
    }

    status = "FAIL" if errors else ("WARN" if warnings else "PASS")
    return {"status": status, "errors": errors, "warnings": warnings, "metrics": metrics}


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate presentation_plan.json before building PPTX.")
    parser.add_argument("--plan", required=True, help="Path to presentation_plan.json")
    parser.add_argument("--source-index", default="", help="Optional path to source_index.json")
    parser.add_argument("--report", default="", help="Optional output path for plan_validation_report.json")
    args = parser.parse_args()

    plan_path = Path(args.plan)
    plan = json.loads(plan_path.read_text(encoding="utf-8"))

    source_index = None
    if args.source_index:
        source_path = Path(args.source_index)
        if not source_path.exists():
            parser.error(f"--source-index does not exist: {source_path}")
        source_index = json.loads(source_path.read_text(encoding="utf-8"))

    report = validate_plan(plan, source_index)
    if args.report:
        report_path = Path(args.report)
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 2 if report["status"] == "FAIL" else 0


if __name__ == "__main__":
    raise SystemExit(main())
