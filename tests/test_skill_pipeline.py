#!/usr/bin/env python3
"""Self-contained unit tests for the academic-presentation-organizer Skill pipeline.

Uses purely synthetic temporary data (never official competition cases).
Run via:
    python3 -m unittest discover -s tests -v
"""

from __future__ import annotations

import copy
import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_ROOT / "scripts"
EXAMPLE_INPUT = SKILL_ROOT / "examples" / "minimal_example_input.json"
EXAMPLE_PLAN = SKILL_ROOT / "examples" / "minimal_example_plan.json"
EXAMPLE_SOURCE = SKILL_ROOT / "examples" / "minimal_example_source.md"


class TestSkillPipeline(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.base = Path(self.tmp.name)
        self.inp = self.base / "input"
        self.wrk = self.base / "work"
        self.out = self.base / "output"
        for d in (self.inp, self.wrk, self.out):
            d.mkdir(parents=True, exist_ok=True)
        (self.inp / "case.json").write_text(EXAMPLE_INPUT.read_text(encoding="utf-8"), encoding="utf-8")

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_01_env_probe_and_init_result_skeleton(self) -> None:
        res_path = self.out / "result.json"
        proc = subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "env_and_input_probe.py"),
                "--input-dir", str(self.inp),
                "--work-dir", str(self.wrk),
                "--init-result", str(res_path),
            ],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertTrue((self.wrk / "env_probe.json").exists())
        self.assertTrue((self.wrk / "input_manifest.json").exists())
        self.assertTrue(res_path.exists())

        skeleton = json.loads(res_path.read_text(encoding="utf-8"))
        self.assertEqual(skeleton["case_id"], "example-synthetic-001")
        self.assertEqual(skeleton["status"], "in_progress")
        for req_key in ("presentation_path", "pdf_preview_path", "evidence_map_path", "qa_prep_path", "sources", "uncertainties"):
            self.assertIn(req_key, skeleton)

    def test_02_plan_validator_passes_synthetic_example(self) -> None:
        report_path = self.wrk / "plan_validation_report.json"
        proc = subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "plan_validator.py"),
                "--plan", str(EXAMPLE_PLAN),
                "--report", str(report_path),
            ],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        report = json.loads(report_path.read_text(encoding="utf-8"))
        self.assertEqual(report["errors"], [])
        self.assertEqual(report["metrics"]["ledger_claim_count"], 6)
        self.assertEqual(report["metrics"]["ledger_claims_cited"], 6)
        self.assertEqual(report["metrics"]["orphan_claims"], [])
        self.assertEqual(report["metrics"]["conflicting_numbers"], [])

    def test_03_plan_validator_catches_orphan_claim_and_conflict_and_thankyou(self) -> None:
        plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        # 1) Add an uncited main claim -> orphan error
        plan["evidence_ledger"].append({
            "claim_id": "C_ORPHAN",
            "statement": "Uncited synthetic claim",
            "source_ref": "example_paper.pdf#p.2",
            "key_numbers": [],
            "evidence_strength": "L2_corroborated_qualitative",
            "disposition": "main",
        })
        # 2) Add a conflicting number for the same metric label across two cited claims
        plan["evidence_ledger"][0]["key_numbers"].append({"label": "dense_peak_vram", "value": "99.9", "unit": "GB"})
        # 3) Replace final main slide title with bare Thank You
        plan["slides"][4]["title"] = "Thank You"

        bad_plan_path = self.wrk / "bad_plan.json"
        bad_plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "plan_validator.py"), "--plan", str(bad_plan_path)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 2)
        report = json.loads(proc.stdout)
        self.assertEqual(report["status"], "FAIL")
        joined = "\n".join(report["errors"])
        self.assertIn("C_ORPHAN", joined)
        self.assertIn("Conflicting values for metric 'dense_peak_vram'", joined)
        self.assertIn("Thank You", joined)

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"), "LibreOffice required for real render audit")
    def test_04_deck_builder_and_ooxml_contract_audit(self) -> None:
        try:
            from pptx import Presentation
        except ImportError:
            self.skipTest("python-pptx not installed")

        # Create a synthetic master template with a sample slide
        tmpl_path = self.inp / "template.pptx"
        prs = Presentation()
        s0 = prs.slides.add_slide(prs.slide_layouts[0])
        s0.shapes.title.text = "Sample Template Cover"
        prs.save(str(tmpl_path))

        validation_proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "plan_validator.py"), "--plan", str(EXAMPLE_PLAN),
             "--report", str(self.wrk / "plan_validation_report.json")],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(validation_proc.returncode, 0, validation_proc.stdout + validation_proc.stderr)

        out_pptx = self.out / "presentation.pptx"
        proc = subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "deck_builder.py"),
                "--plan", str(EXAMPLE_PLAN),
                "--template", str(tmpl_path),
                "--output", str(out_pptx),
                "--work-dir", str(self.wrk),
            ],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertTrue(out_pptx.exists())
        self.assertTrue((self.out / "evidence_map.json").exists())
        self.assertTrue((self.out / "qa_prep.json").exists())

        ev_map = json.loads((self.out / "evidence_map.json").read_text(encoding="utf-8"))
        self.assertEqual(len(ev_map["evidence_ledger"]), 6)

        # Write contract-compliant result.json and verify via render_and_audit.py
        result_path = self.out / "result.json"
        result_data = {
            "case_id": "example-synthetic-001",
            "status": "completed",
            "presentation_path": str(out_pptx),
            "pdf_preview_path": str(self.out / "presentation.pdf"),
            "evidence_map_path": str(self.out / "evidence_map.json"),
            "qa_prep_path": str(self.out / "qa_prep.json"),
            "sources": ["minimal_example_source.md"],
            "uncertainties": ["Synthetic unittest run"],
        }
        result_path.write_text(json.dumps(result_data, indent=2), encoding="utf-8")

        audit_proc = subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "render_and_audit.py"),
                "--pptx", str(out_pptx),
                "--output-dir", str(self.out),
                "--work-dir", str(self.wrk),
                "--result-json", str(result_path),
                "--case-json", str(self.inp / "case.json"),
            ],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(audit_proc.returncode, 0, audit_proc.stderr)
        audit = json.loads((self.wrk / "audit_report.json").read_text(encoding="utf-8"))
        self.assertEqual(audit["ooxml_audit"]["slide_count"], 7)
        self.assertEqual(audit["ooxml_audit"]["missing_notes_slides"], [])
        self.assertTrue(audit["contract_audit"]["valid"])
        self.assertTrue(audit["render_ready"])
        self.assertEqual(audit["png_count"], 7)
        self.assertTrue((self.out / "presentation.pdf").stat().st_size > 0)
        self.assertTrue((self.out / "speaker_notes.md").exists())
        finalized = json.loads(result_path.read_text(encoding="utf-8"))
        self.assertEqual(finalized["status"], "completed")
        self.assertTrue(finalized["change_log"])
        self.assertTrue((self.out / "deck_outline_and_qa.md").exists())

    def test_05_source_extractor_auto_crops_vector_figure_and_custom_crop(self) -> None:
        try:
            import pymupdf
        except ImportError:
            self.skipTest("pymupdf not installed")

        pdf_path = self.inp / "vector_demo.pdf"
        doc = pymupdf.open()
        page = doc.new_page(width=595, height=842)
        # Draw a synthetic vector plot cluster + caption
        page.draw_rect(pymupdf.Rect(72, 100, 480, 320), color=(0.1, 0.2, 0.7), width=1.5)
        page.draw_line((100, 290), (450, 140), color=(0.8, 0.1, 0.1), width=2.0)
        page.insert_text((72, 345), "Fig. 1: Vector throughput vs. context length (31.4 GB dense vs 18.2 GB sparse).")
        doc.save(str(pdf_path))
        doc.close()

        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "source_extractor.py"), "--input-dir", str(self.inp), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        idx = json.loads((self.wrk / "source_index.json").read_text(encoding="utf-8"))
        self.assertEqual(len(idx["pdfs"]), 1)
        crops = idx["pdfs"][0]["cropped_figures"]
        self.assertGreaterEqual(len(crops), 1)
        self.assertTrue(Path(crops[0]["abs_path"]).exists())
        self.assertIn("Fig. 1", crops[0]["matched_caption"])

        # Test explicit --crop-pdf with normalized 0..1 coordinates
        custom_out = self.wrk / "custom_crop.png"
        cproc = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "source_extractor.py"),
                "--crop-pdf", str(pdf_path), "--page", "1",
                "--bbox", "0.1,0.1,0.85,0.45", "--crop-out", str(custom_out), "--dpi", "200",
            ],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(cproc.returncode, 0, cproc.stderr)
        self.assertTrue(custom_out.exists())

        limited_work = self.base / "limited_work"
        limited = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "source_extractor.py"), "--input-dir", str(self.inp),
             "--work-dir", str(limited_work), "--max-extraction-seconds", "0.000001"],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(limited.returncode, 0, limited.stdout + limited.stderr)
        limited_summary = json.loads(limited.stdout)
        self.assertEqual(limited_summary["status"], "partial")
        self.assertTrue(limited_summary["truncated_pdfs"])

    def test_06_plan_validator_flags_unverified_source_number(self) -> None:
        src_idx = {
            "all_source_files": ["minimal_example_source.md"],
            "pdfs": [],
            "text_docs": [{"file": "minimal_example_source.md", "text": EXAMPLE_SOURCE.read_text(encoding="utf-8")}],
        }
        src_path = self.wrk / "source_index.json"
        src_path.write_text(json.dumps(src_idx), encoding="utf-8")

        plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        plan["evidence_ledger"][0]["key_numbers"].append({"label": "hallucinated_metric", "value": "99.77", "unit": "%"})
        p_path = self.wrk / "plan_unverified.json"
        p_path.write_text(json.dumps(plan), encoding="utf-8")

        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "plan_validator.py"), "--plan", str(p_path), "--source-index", str(src_path)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        rep = json.loads(proc.stdout)
        self.assertEqual(rep["status"], "WARN")
        unver = [u["value"] for u in rep["metrics"]["unverified_source_numbers"]]
        self.assertIn("99.77", unver)

    def test_07_deck_builder_kpi_pipeline_and_adapt_starting_deck(self) -> None:
        try:
            from pptx import Presentation
        except ImportError:
            self.skipTest("python-pptx not installed")

        # 1. Test kpi_cards & pipeline_steps in clean_fallback
        plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        plan["slides"][1]["visual"] = {
            "type": "kpi_cards",
            "kpi_cards": [
                {"label": "Peak VRAM", "value": "18.2 GB", "delta": "-42%", "detail": "Fits single 24 GB GPU"},
                {"label": "Biomed F1", "value": "84.1", "delta": "p=0.41", "detail": "Parity with dense"},
            ],
        }
        plan["slides"][2]["visual"] = {
            "type": "pipeline_steps",
            "pipeline_steps": [
                {"step": "Stage 1", "title": "Block Scorer", "detail": "Ranks 128-token blocks"},
                {"step": "Stage 2", "title": "Entity Guard", "detail": "Retains rare clinical mentions"},
            ],
        }
        plan["slides"][2]["right_column_bullets"] = []
        p_rich = self.wrk / "plan_rich.json"
        p_rich.write_text(json.dumps(plan), encoding="utf-8")
        out_rich = self.out / "rich.pptx"
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "deck_builder.py"), "--plan", str(p_rich), "--output", str(out_rich), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertTrue(out_rich.exists())

        # 2. Test adapt_starting_deck in-place preservation (keep + modify + drop unmapped)
        start_deck = self.inp / "starting.pptx"
        prs = Presentation()
        s0 = prs.slides.add_slide(prs.slide_layouts[0])
        s0.shapes.title.text = "Original Cover Title"
        s1 = prs.slides.add_slide(prs.slide_layouts[1])
        s1.shapes.title.text = "Original Slide 2"
        s2 = prs.slides.add_slide(prs.slide_layouts[1])
        s2.shapes.title.text = "Unused Slide To Drop"
        prs.save(str(start_deck))

        plan["meta"]["template_mode"] = "adapt_starting_deck"
        plan["slides"][0]["source_slide_index"] = 0
        plan["slides"][0]["edit_action"] = "keep"
        plan["slides"][1]["source_slide_index"] = 1
        plan["slides"][1]["edit_action"] = "modify"
        p_adapt = self.wrk / "plan_adapt.json"
        p_adapt.write_text(json.dumps(plan), encoding="utf-8")
        out_adapt = self.out / "adapted.pptx"
        proc2 = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "deck_builder.py"), "--plan", str(p_adapt), "--template", str(start_deck), "--output", str(out_adapt), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc2.returncode, 0, proc2.stderr)
        adapted = Presentation(str(out_adapt))
        self.assertEqual(len(adapted.slides), 7)
        self.assertEqual(adapted.slides[0].shapes.title.text, "Original Cover Title")
        self.assertEqual(adapted.slides[1].shapes.title.text, plan["slides"][1]["title"])
        modified_text = "\n".join(
            shape.text for shape in adapted.slides[1].shapes
            if getattr(shape, "has_text_frame", False)
        )
        self.assertIn("Peak VRAM", modified_text)
        adapted_map = json.loads((self.out / "evidence_map.json").read_text(encoding="utf-8"))
        self.assertEqual(adapted_map["slides"][0]["visual_type"], "preserved_original")
        self.assertEqual(adapted_map["slides"][1]["visual_type"], "kpi_cards")


    def test_08_strict_backup_axes_ids_and_selection_targets(self) -> None:
        mutations = []
        backup_plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        backup_plan["time_budget"]["planned_backup_slides"] = 3
        mutations.append(backup_plan)
        axes_plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        axes_plan["qa_prep"] = [qa for qa in axes_plan["qa_prep"] if qa["axis"] != "limitations"]
        mutations.append(axes_plan)
        duplicate_plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        duplicate_plan["slides"][1]["slide_id"] = duplicate_plan["slides"][0]["slide_id"]
        mutations.append(duplicate_plan)
        target_plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        target_plan["selection_decisions"][0]["target_slide_id"] = "DOES_NOT_EXIST"
        mutations.append(target_plan)

        for idx, plan in enumerate(mutations):
            path = self.wrk / f"invalid_{idx}.json"
            path.write_text(json.dumps(plan), encoding="utf-8")
            proc = subprocess.run(
                [sys.executable, str(SCRIPTS_DIR / "plan_validator.py"), "--plan", str(path)],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(proc.returncode, 2, f"mutation {idx} was not rejected")

    def test_09_real_potx_template_compatibility(self) -> None:
        try:
            from pptx import Presentation
        except ImportError:
            self.skipTest("python-pptx not installed")
        pptx_path = self.inp / "base.pptx"
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[0])
        prs.save(str(pptx_path))
        potx_path = self.inp / "real_template.potx"
        old_type = b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
        new_type = b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
        with zipfile.ZipFile(pptx_path, "r") as source, zipfile.ZipFile(potx_path, "w") as target:
            for info in source.infolist():
                data = source.read(info.filename)
                if info.filename == "[Content_Types].xml":
                    data = data.replace(old_type, new_type)
                target.writestr(info, data)

        plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        plan["meta"]["template_mode"] = "template_master"
        plan_path = self.wrk / "potx_plan.json"
        plan_path.write_text(json.dumps(plan), encoding="utf-8")
        output = self.out / "from_potx.pptx"
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "deck_builder.py"), "--plan", str(plan_path),
             "--template", str(potx_path), "--output", str(output), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        self.assertTrue(output.exists())
        report = json.loads((self.wrk / "build_report.json").read_text(encoding="utf-8"))
        self.assertEqual(report["template_mode"], "template_master")
        self.assertTrue(any(c["action"] == "potx_content_type_compatibility_copy" for c in report["change_log"]))

    def test_10_required_missing_template_fails_closed(self) -> None:
        plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        plan["meta"]["template_mode"] = "template_master"
        path = self.wrk / "missing_template_plan.json"
        path.write_text(json.dumps(plan), encoding="utf-8")
        output = self.out / "should_not_exist.pptx"
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "deck_builder.py"), "--plan", str(path),
             "--output", str(output), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertNotEqual(proc.returncode, 0)
        self.assertFalse(output.exists())
        self.assertIn("requires a real template", proc.stderr)

    def test_11_structured_sources_full_text_and_bad_pdf_isolation(self) -> None:
        (self.inp / "facts.json").write_text(json.dumps({"result": "987.65%", "label": "synthetic"}), encoding="utf-8")
        long_text = "x" * 6500 + "\nterminal_metric=123.45"
        (self.inp / "notes.md").write_text(long_text, encoding="utf-8")
        (self.inp / "broken.pdf").write_bytes(b"not a valid pdf")
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "source_extractor.py"),
             "--input-dir", str(self.inp), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        summary = json.loads(proc.stdout)
        self.assertEqual(summary["status"], "partial")
        index = json.loads((self.wrk / "source_index.json").read_text(encoding="utf-8"))
        self.assertNotIn("case.json", index["all_source_files"])
        docs = {doc["file"]: doc for doc in index["text_docs"]}
        self.assertIn("facts.json", docs)
        self.assertEqual(docs["notes.md"]["text"], long_text)
        self.assertGreater(len(docs["notes.md"]["text"]), 6000)
        self.assertEqual(index["pdfs"][0]["backend"], "none")

    def test_12_stale_png_previews_are_removed(self) -> None:
        try:
            import pymupdf
        except ImportError:
            self.skipTest("pymupdf not installed")
        spec = importlib.util.spec_from_file_location("q8_render_audit", SCRIPTS_DIR / "render_and_audit.py")
        module = importlib.util.module_from_spec(spec)
        assert spec and spec.loader
        sys.path.insert(0, str(SCRIPTS_DIR))
        try:
            spec.loader.exec_module(module)
        finally:
            sys.path.pop(0)
        pdf_path = self.wrk / "pages.pdf"
        for page_count in (3, 1):
            doc = pymupdf.open()
            for _ in range(page_count):
                doc.new_page(width=200, height=100)
            doc.save(str(pdf_path))
            doc.close()
            result = module.render_pngs_from_pdf(pdf_path, self.out / "previews", dpi=40)
            self.assertTrue(result["rendered"])
            self.assertEqual(len(result["png_files"]), page_count)
            self.assertEqual(len(list((self.out / "previews").glob("slide-*.png"))), page_count)

    def test_13_render_failure_downgrades_preauthored_completed(self) -> None:
        result_path = self.out / "result.json"
        probe = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "env_and_input_probe.py"), "--input-dir", str(self.inp),
             "--work-dir", str(self.wrk), "--init-result", str(result_path)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(probe.returncode, 0, probe.stderr)
        validate = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "plan_validator.py"), "--plan", str(EXAMPLE_PLAN),
             "--report", str(self.wrk / "plan_validation_report.json")],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(validate.returncode, 0, validate.stdout)
        pptx_path = self.out / "presentation.pptx"
        build = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "deck_builder.py"), "--plan", str(EXAMPLE_PLAN),
             "--output", str(pptx_path), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(build.returncode, 0, build.stdout + build.stderr)
        result = json.loads(result_path.read_text(encoding="utf-8"))
        result["status"] = "completed"
        result_path.write_text(json.dumps(result), encoding="utf-8")
        env = dict(os.environ)
        env["PATH"] = ""
        audit = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "render_and_audit.py"), "--pptx", str(pptx_path),
             "--output-dir", str(self.out), "--work-dir", str(self.wrk),
             "--result-json", str(result_path), "--case-json", str(self.inp / "case.json")],
            capture_output=True, text=True, check=False, env=env,
        )
        self.assertEqual(audit.returncode, 3, audit.stdout + audit.stderr)
        final = json.loads(result_path.read_text(encoding="utf-8"))
        self.assertEqual(final["status"], "partial")
        self.assertTrue(any("preview" in str(item).lower() for item in final["uncertainties"]))

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"), "LibreOffice required for direct-contract render")
    def test_14_direct_map_contract_and_speaker_notes(self) -> None:
        case = json.loads(EXAMPLE_INPUT.read_text(encoding="utf-8"))
        case["output_contract"] = {
            "case_id": "案例标识",
            "status": "状态",
            "slides": "可编辑 PPTX 文件路径",
            "speaker_notes_path": "讲稿文件",
            "evidence_map": "证据映射 JSON",
            "qa_file": "问答准备 JSON",
            "sources": "来源",
            "uncertainties": "不确定性",
        }
        (self.inp / "case.json").write_text(json.dumps(case, ensure_ascii=False), encoding="utf-8")
        (self.inp / "minimal_example_source.md").write_text(EXAMPLE_SOURCE.read_text(encoding="utf-8"), encoding="utf-8")
        result_path = self.out / "result.json"
        subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "env_and_input_probe.py"), "--input-dir", str(self.inp),
             "--work-dir", str(self.wrk), "--init-result", str(result_path)],
            capture_output=True, text=True, check=True,
        )
        validate = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "plan_validator.py"), "--plan", str(EXAMPLE_PLAN),
             "--report", str(self.wrk / "plan_validation_report.json")],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(validate.returncode, 0, validate.stdout)
        pptx_path = self.out / "presentation.pptx"
        build = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "deck_builder.py"), "--plan", str(EXAMPLE_PLAN),
             "--output", str(pptx_path), "--work-dir", str(self.wrk)],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(build.returncode, 0, build.stdout + build.stderr)
        audit = subprocess.run(
            [sys.executable, str(SCRIPTS_DIR / "render_and_audit.py"), "--pptx", str(pptx_path),
             "--output-dir", str(self.out), "--work-dir", str(self.wrk),
             "--result-json", str(result_path), "--case-json", str(self.inp / "case.json")],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(audit.returncode, 0, audit.stdout + audit.stderr)
        final = json.loads(result_path.read_text(encoding="utf-8"))
        self.assertEqual(final["status"], "completed")
        self.assertTrue(Path(final["slides"]).exists())
        self.assertTrue(Path(final["speaker_notes_path"]).exists())
        self.assertTrue(Path(final["evidence_map"]).exists())
        self.assertTrue(Path(final["qa_file"]).exists())

    def test_15_v6_native_bar_chart_comparison_cards_figure_full_and_clean_labels(self) -> None:
        try:
            from pptx import Presentation
            from PIL import Image
        except ImportError:
            self.skipTest("python-pptx or Pillow not installed")

        img_path = self.wrk / "full_fig.png"
        Image.new("RGB", (960, 540), (210, 228, 248)).save(img_path)

        plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        # Slide 2: native editable bar_chart + takeaway_banner
        plan["slides"][1]["visual"] = {
            "type": "bar_chart",
            "chart_title": "Peak VRAM at 32k Context (GB)",
            "chart_categories": ["Dense", "INT8 KV", "Ours"],
            "chart_series": [{"name": "Peak VRAM (GB)", "values": [31.4, 22.6, 18.2]}],
            "caption": "Table 1 & Table 3 memory comparison",
        }
        plan["slides"][1]["takeaway_banner"] = "Key Takeaway: Dense 32k attention exceeds 24 GB GPUs; sparse routing cuts VRAM to 18.2 GB."
        # Slide 3: figure_full full-width image layout
        plan["slides"][2]["layout_hint"] = "figure_full"
        plan["slides"][2]["visual"] = {
            "type": "image",
            "image_path": str(img_path),
            "caption": "Fig. 2: Two-stage entity-aware routing architecture.",
        }
        plan["slides"][2]["right_column_bullets"] = []
        # Slide 5: comparison_cards (Verified vs Limitations)
        plan["slides"][4]["visual"] = {
            "type": "comparison_cards",
            "comparison_cards": [
                {"heading": "Verified Benchmark Gains", "points": ["42.0% lower peak VRAM (18.2 GB)", "84.1 F1 vs 84.4 dense (p=0.41)"]},
                {"heading": "Explicit Scope Boundaries", "points": ["Retrospective English benchmarks only", "Prospective clinical audit pending"]},
            ],
        }

        plan_path = self.wrk / "v6_plan.json"
        plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
        out_pptx = self.out / "v6_deck.pptx"
        proc = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "deck_builder.py"),
                "--plan", str(plan_path),
                "--output", str(out_pptx),
                "--work-dir", str(self.wrk),
            ],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        prs = Presentation(str(out_pptx))
        self.assertEqual(len(prs.slides), 7)
        # Verify native OOXML chart exists on Slide 2
        self.assertTrue(any(getattr(sh, "has_chart", False) for sh in prs.slides[1].shapes))
        # Verify raw machine enum 'L1_direct_quantitative' is NOT printed on slide footers
        all_slide_text = "\n".join(
            sh.text_frame.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame
        )
        self.assertNotIn("L1_direct_quantitative", all_slide_text)
        self.assertIn("Primary Quantitative", all_slide_text)
        # Verify Audience & Duration Adaptation Rationale & Evidence Ledger appear in deck_outline_and_qa.md
        handoff_md = (self.out / "deck_outline_and_qa.md").read_text(encoding="utf-8")
        self.assertIn("Audience & Duration Adaptation Rationale", handoff_md)
        self.assertIn("Claim-to-Source Evidence Ledger", handoff_md)

    def test_16_v7_template_takeaway_zero_overlap_and_caption_binding(self):
        from pptx import Presentation

        # 1. Build a real template PPTX (using default master with Title + Body placeholders)
        tmpl_path = self.inp / "master_template.pptx"
        tmpl_prs = Presentation()
        tmpl_prs.save(str(tmpl_path))

        plan = json.loads(EXAMPLE_PLAN.read_text(encoding="utf-8"))
        plan["meta"]["template_mode"] = "template_master"
        plan["slides"][1]["takeaway_banner"] = "Takeaway: Sparse routing cuts VRAM 42.0% without F1 drop."
        plan["slides"][2]["takeaway_banner"] = "Takeaway: Two-stage entity routing preserves clinical anchors."
        plan_path = self.wrk / "v7_tmpl_plan.json"
        plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
        out_pptx = self.out / "v7_tmpl_deck.pptx"

        proc = subprocess.run(
            [
                sys.executable, str(SCRIPTS_DIR / "deck_builder.py"),
                "--plan", str(plan_path),
                "--output", str(out_pptx),
                "--template", str(tmpl_path),
                "--work-dir", str(self.wrk),
            ],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
        prs = Presentation(str(out_pptx))
        # Verify on slides 2 and 3 that takeaway banner does NOT vertically overlap any content shape above it
        for idx in (1, 2):
            sl = prs.slides[idx]
            banners = [sh for sh in sl.shapes if sh.has_text_frame and "Takeaway:" in sh.text_frame.text]
            self.assertEqual(len(banners), 1, f"Slide {idx+1} missing takeaway banner")
            b_top = banners[0].top
            for sh in sl.shapes:
                if sh is banners[0] or not sh.has_text_frame:
                    continue
                txt = (sh.text_frame.text or "").strip()
                if not txt or txt.startswith("Source:") or txt.endswith("/ 5"):
                    continue
                if sh.top < b_top:
                    self.assertLessEqual(
                        sh.top + sh.height, b_top + 10000,
                        f"Slide {idx+1} shape overlaps takeaway banner: bottom={sh.top+sh.height} > banner_top={b_top}",
                    )


if __name__ == "__main__":
    unittest.main()
