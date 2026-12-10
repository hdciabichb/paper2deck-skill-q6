#!/usr/bin/env python3
"""Focused regression tests for the P0 fixes. Uses only stdlib unless noted."""
import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS))
import pptx_minimal
import pptx_verify
import fit_audit
import layout_budget as LB


class RegressionTests(unittest.TestCase):
    def test_minimal_cli_missing_args_is_nonzero(self):
        proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_minimal.py")],
                              capture_output=True, text=True)
        self.assertEqual(proc.returncode, 2)
        self.assertIn("usage:", proc.stderr.lower())

    def test_pdf_extract_writes_text_and_page_render(self):
        try:
            import fitz
        except Exception:
            self.skipTest("PyMuPDF not installed")
        with tempfile.TemporaryDirectory() as td:
            pdf = Path(td) / "sample.pdf"
            doc = fitz.open()
            page = doc.new_page()
            page.insert_text((72, 72), "Figure 1. Vector-only sample diagram.")
            page.draw_rect(fitz.Rect(70, 100, 240, 180), color=(0, 0, 1), width=2)
            doc.save(str(pdf))
            doc.close()
            outdir = Path(td) / "extract"
            proc = subprocess.run([sys.executable, str(SCRIPTS / "extract_pdf.py"),
                                   str(pdf), "--outdir", str(outdir), "--page-render"],
                                  capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
            self.assertTrue((outdir / "paper_text.txt").is_file())
            self.assertIn("Figure 1", (outdir / "paper_text.txt").read_text(encoding="utf-8"))
            manifest = json.loads((outdir / "manifest.json").read_text(encoding="utf-8"))
            self.assertEqual(manifest["tool"], "pymupdf")
            self.assertTrue(any(x.get("figure_mode") == "page_render"
                                for x in manifest["pages_meta"][0]["images"]))

    def test_missing_paper_is_incomplete_not_pass(self):
        with tempfile.TemporaryDirectory() as td:
            deck = Path(td) / "deck.json"
            evidence = Path(td) / "evidence.jsonl"
            report = Path(td) / "report.json"
            deck.write_text(json.dumps({"slides": [{"no": 1, "title": "A result",
                "bullets": ["A supported finding"], "notes": "This is a sufficiently long note to pass the notes length check."}]}), encoding="utf-8")
            evidence.write_text(json.dumps({"slide_no": 1, "type": "fact", "locator": "p.1",
                "quote": "A supported finding"}) + "\n", encoding="utf-8")
            proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_verify.py"), "PLAN",
                str(deck), "--paper", str(Path(td) / "missing-paper.txt"),
                "--evidence", str(evidence), "--out", str(report)],
                capture_output=True, text=True)
            self.assertEqual(proc.returncode, 2)
            data = json.loads(report.read_text(encoding="utf-8"))
            self.assertEqual(data["summary"]["verdict"], "incomplete")
            self.assertEqual(data["quote_gate"]["status"], "not_found")

    def test_template_merge_preserves_master_and_notes(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            spec = json.loads((ROOT / "examples" / "minimal_deck.json").read_text(encoding="utf-8"))
            template = td / "template.pptx"
            output = td / "merged.pptx"
            pptx_minimal.build(spec, str(template))
            result = pptx_minimal.build(spec, str(output), str(template))
            self.assertTrue(result["template_applied"])
            self.assertTrue(result["template_merge"]["notes_embedded"])
            with zipfile.ZipFile(output) as z:
                self.assertIsNone(z.testzip())
                self.assertIn("ppt/slideMasters/slideMaster1.xml", z.namelist())
                self.assertIn("ppt/notesMasters/notesMaster1.xml", z.namelist())
                self.assertIn("ppt/notesSlides/notesSlide1.xml", z.namelist())
                self.assertIn("ppt/slides/slide2.xml", z.namelist())
            raw_slides = fit_audit.collect_raw(str(output))
            self.assertEqual(len(raw_slides), 2)
            self.assertTrue(raw_slides[0]["has_notes"])

    def test_invalid_quote_fails_gate(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            deck = td / "deck.json"
            evidence = td / "evidence.jsonl"
            paper = td / "paper.txt"
            report = td / "report.json"
            deck.write_text(json.dumps({"slides": [{"no": 1, "title": "Result",
                "bullets": ["A finding"], "notes": "This note is long enough to pass the notes length check."}]}), encoding="utf-8")
            evidence.write_text(json.dumps({"slide_no": 1, "type": "fact", "locator": "p.1",
                "quote": "A fabricated finding"}) + "\n", encoding="utf-8")
            paper.write_text("The paper describes a different finding.", encoding="utf-8")
            proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_verify.py"), "PLAN",
                str(deck), "--paper", str(paper), "--evidence", str(evidence), "--out", str(report)],
                capture_output=True, text=True)
            self.assertEqual(proc.returncode, 1)
            data = json.loads(report.read_text(encoding="utf-8"))
            self.assertEqual(data["summary"]["verdict"], "fail")
            self.assertGreater(data["quote_gate"]["fail"], 0)

    def test_raw_verifier_collects_geometry_boxes(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            spec = json.loads((ROOT / "examples" / "minimal_deck.json").read_text(encoding="utf-8"))
            pptx = td / "deck.pptx"
            pptx_minimal.build(spec, str(pptx))
            slides = pptx_verify.raw_parse(str(pptx))
            self.assertEqual(len(slides), 2)
            self.assertTrue(slides[0]["boxes_in"])
            self.assertTrue(all(len(box) == 4 for box in slides[0]["boxes_in"]))

    def test_gain_does_not_invent_baseline(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            result = td / "result.json"
            paper = td / "paper.txt"
            result.write_text(json.dumps({"deliverable": {"slides": [{"no": 1,
                "title": "A supported result", "bullets": ["A supported result"],
                "evidence": [{"quote": "A supported result"}]}]}}), encoding="utf-8")
            paper.write_text("A supported result appears in the paper.", encoding="utf-8")
            proc = subprocess.run([sys.executable, str(SCRIPTS / "gain_evidence.py"),
                "--result", str(result), "--paper", str(paper)],
                capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, proc.stderr)
            data = json.loads(proc.stdout)
            self.assertEqual(data["baseline_comparison"]["status"], "not_measured")
            self.assertIsNone(data["baseline_comparison"]["reduction_rate_proxy"])

    # ---- review pass D regressions ----

    def test_layout_budget_measures_lines_and_shrinks(self):
        self.assertGreater(LB.measure_lines("a" * 100, 10.0, 18), 1)
        b = LB.budget_slide({"bullets": ["x" * 200] * 6}, 11.5, 5.1)
        self.assertIn(b["action"], ("shrunk", "trim"))
        if b["action"] == "shrunk":
            self.assertLess(b["font_pt"], 18)
        self.assertEqual(b["lines_total"] > 0, True)

    def test_layout_budget_detects_long_title(self):
        t = LB.budget_title({"title": "T" * 160}, 12.0, 28)
        self.assertGreater(t["lines"], 2)
        self.assertFalse(t["fits"])

    def test_page_count_gate(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            deck = td / "deck.json"
            evidence = td / "evidence.jsonl"
            paper = td / "paper.txt"
            report = td / "report.json"
            deck.write_text(json.dumps({"slides": [
                {"no": 1, "title": "One", "bullets": ["A finding"],
                 "notes": "This note is long enough to pass the notes length check."},
                {"no": 2, "title": "Two", "bullets": ["A finding"],
                 "notes": "This note is long enough to pass the notes length check."}]}),
                encoding="utf-8")
            evidence.write_text("".join(
                json.dumps({"slide_no": n, "type": "fact", "locator": "p.1",
                            "quote": "A finding"}) + "\n" for n in (1, 2)), encoding="utf-8")
            paper.write_text("A finding is reported in the paper.", encoding="utf-8")
            proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_verify.py"), "PLAN",
                str(deck), "--paper", str(paper), "--evidence", str(evidence),
                "--max-slides", "1", "--out", str(report)], capture_output=True, text=True)
            self.assertEqual(proc.returncode, 1, proc.stdout + proc.stderr)
            data = json.loads(report.read_text(encoding="utf-8"))
            self.assertTrue(data["page_count_gate"]["exceeded"])
            self.assertEqual(data["summary"]["verdict"], "fail")

    def test_pythonpptx_template_keeps_placeholder_geometry(self):
        try:
            from pptx import Presentation  # noqa: F401
            from pptx.util import Inches  # noqa: F401
        except Exception:
            self.skipTest("python-pptx not installed")
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            # 4:3 template with a Title-and-Content sample page
            prs = Presentation()
            prs.slide_width = Inches(10)
            prs.slide_height = Inches(7.5)
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "sample to remove"
            template = td / "template.pptx"
            prs.save(str(template))
            spec = json.loads((ROOT / "examples" / "minimal_deck.json").read_text(encoding="utf-8"))
            out = td / "out.pptx"
            proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_build.py"),
                str(ROOT / "examples" / "minimal_deck.json"), str(out), str(template),
                "--log", str(td / "layout_log.json")], capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
            import zipfile
            from xml.etree import ElementTree as ET
            with zipfile.ZipFile(out) as z:
                root = ET.fromstring(z.read("ppt/slides/slide2.xml"))
            P = "http://schemas.openxmlformats.org/presentationml/2006/main"
            A = "http://schemas.openxmlformats.org/drawingml/2006/main"
            for sp in root.findall(".//{%s}sp" % P):
                ph = sp.find(".//{%s}ph" % P)
                if ph is None:
                    continue
                # placeholders must keep inheriting geometry (no xfrm override)
                self.assertIsNone(sp.find("{%s}spPr/{%s}xfrm" % (P, A)))
            # template sample slide must be gone
            checked = Presentation(str(out))
            self.assertEqual(len(checked.slides), len(spec["slides"]))

    def test_figure_table_gate_catches_missing_reference(self):
        deck = {"slides": [
            {"no": 1, "title": "Intro", "figure_ref": "Figure 3",
             "bullets": ["See Table 1 for the setup."], "notes": "n"},
        ]}
        paper = "Figure 1 shows the setup. Table 1 lists reagents. Equation 2 is the rate law."
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            paper_path = td / "paper.txt"
            paper_path.write_text(paper, encoding="utf-8")
            gate = pptx_verify.check_figure_table_gate(deck, str(paper_path))
            self.assertEqual(gate["status"], "enforced")
            self.assertIn(["figure", "3"], gate["missing_in_paper"])
            self.assertEqual(gate["fail"], 1)
            # 修正引用后应通过
            deck["slides"][0]["figure_ref"] = "Figure 1"
            gate2 = pptx_verify.check_figure_table_gate(deck, str(paper_path))
            self.assertEqual(gate2["fail"], 0)
            self.assertEqual(gate2["missing_in_paper"], [])

    def test_layout_name_matching_avoids_title_false_positive(self):
        import pptx_build
        cat = [{"name": "Title Slide", "placeholders": [{"type": "ctrTitle"}]},
               {"name": "Title and Content", "placeholders": [{"type": "title"}, {"type": "body"}]},
               {"name": "Two Content", "placeholders": [{"type": "title"}, {"type": "body"}]}]
        self.assertEqual(pptx_build._pick_template_layout(cat, "title")["name"], "Title Slide")
        self.assertEqual(pptx_build._pick_template_layout(cat, "bullets")["name"], "Title and Content")
        self.assertEqual(pptx_build._pick_template_layout(cat, "two-col")["name"], "Two Content")

    # ---- review pass E: 真实论文上暴露的缺陷 ----
    def test_quote_gate_tolerates_pdf_hyphenation(self):
        """双栏 PDF 的软连字符不得让如实引文被判成编造。"""
        paper = ("Epidemiological studies pre- dict that more than one-third of patients "
                 "will be over 60 years old. Moreover, immunosenes- cence and frailty limit "
                 "the use of immunosuppressive therapies.")
        quote = ("Epidemiological studies predict that more than one-third of patients "
                 "will be over 60 years old")
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "paper.txt"
            path.write_text(paper, encoding="utf-8")
            gate = pptx_verify.check_quote_gate(
                [{"slide_no": 1, "type": "quote", "locator": "p.2", "quote": quote}], str(path))
            self.assertEqual(gate["fail"], 0, gate["fails"])
            self.assertEqual(gate["match_modes"].get("hyphen_insensitive"), 1)

    def test_quote_gate_still_catches_wording_change(self):
        """容忍排版噪声不等于放过改写：把 for 写成 of 必须被抓。"""
        paper = "The length of the colon was shortened, highlighting the role of Tregs here."
        quote = "highlighting the role for Tregs here"
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "paper.txt"
            path.write_text(paper, encoding="utf-8")
            gate = pptx_verify.check_quote_gate(
                [{"slide_no": 1, "type": "quote", "locator": "p.1", "quote": quote}], str(path))
            self.assertEqual(gate["fail"], 1)

    def test_quote_gate_allows_elided_inline_citation_and_ellipsis(self):
        paper = ("Ast was encapsulated inside the NGs, achieving over 80% loading "
                 "efficiency (Figure S9A ). The PDI values were within 0.3 (Figure S9B ).")
        with tempfile.TemporaryDirectory() as td:
            path = Path(td) / "paper.txt"
            path.write_text(paper, encoding="utf-8")
            rows = [
                {"slide_no": 1, "type": "data", "locator": "p.5",
                 "quote": "Ast was encapsulated inside the NGs, achieving over 80% loading efficiency"},
                {"slide_no": 1, "type": "data", "locator": "p.5",
                 "quote": "achieving over 80% loading efficiency … The PDI values were within 0.3"},
            ]
            gate = pptx_verify.check_quote_gate(rows, str(path))
            self.assertEqual(gate["fail"], 0, gate["fails"])

    def test_plan_gate_flags_figure_layout_with_bullets(self):
        """figure 版式再放要点必然压图，必须在构建前判 fail。"""
        deck = {"slides": [{"no": 1, "layout": "figure", "title": "T",
                            "bullets": ["b1"], "figure": {"path": "x.png", "caption": "c"},
                            "notes": "This note is long enough to satisfy the notes length check."}]}
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            deck_path = td / "deck.json"
            deck_path.write_text(json.dumps(deck), encoding="utf-8")
            paper = td / "paper.txt"
            paper.write_text("Some paper text with Figure 1 inside.", encoding="utf-8")
            evidence = td / "ev.jsonl"
            evidence.write_text(json.dumps({"slide_no": 1, "type": "fact", "locator": "p.1",
                                            "quote": "Some paper text"}) + "\n", encoding="utf-8")
            report = td / "report.json"
            proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_verify.py"), "PLAN",
                                   str(deck_path), "--paper", str(paper), "--evidence", str(evidence),
                                   "--out", str(report)], capture_output=True, text=True)
            self.assertEqual(proc.returncode, 1)
            data = json.loads(report.read_text(encoding="utf-8"))
            issues = " ".join(i for p in data["page_hygiene"] for i in p["issues"])
            self.assertIn("figure_with_bullets", issues)

    def test_geometry_check_detects_text_over_picture(self):
        shapes = [{"name": "figure", "kind": "picture", "box": [1, 1, 5, 4], "chars": 0, "min_pt": 0},
                  {"name": "body", "kind": "textbox", "box": [1, 1.5, 4, 2], "chars": 40, "min_pt": 18}]
        geo = pptx_verify.check_geometry(shapes, 13.333, 7.5)
        self.assertEqual(len(geo["overlaps"]), 1)
        self.assertEqual(geo["overlaps"][0]["severity"], "fail")
        self.assertEqual(geo["issues"], 1)

    def test_minimal_bullets_get_hanging_indent(self):
        """标准库路径的项目符号必须带 marL/indent，否则符号压字、换行不对齐。"""
        spec = json.loads((ROOT / "examples" / "minimal_deck.json").read_text(encoding="utf-8"))
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "deck.pptx"
            pptx_minimal.build(spec, str(out))
            with zipfile.ZipFile(out) as z:
                xml = z.read("ppt/slides/slide2.xml").decode("utf-8")
            self.assertIn('marL="228600"', xml)
            self.assertIn('indent="-228600"', xml)

    def test_minimal_table_header_has_contrast_fill(self):
        spec = {"deck_meta": {}, "slides": [{"no": 1, "layout": "table", "title": "T",
                "table": {"rows": [["h1", "h2"], ["a", "b"]]}, "notes": "n" * 60}]}
        with tempfile.TemporaryDirectory() as td:
            out = Path(td) / "deck.pptx"
            pptx_minimal.build(spec, str(out))
            with zipfile.ZipFile(out) as z:
                xml = z.read("ppt/slides/slide1.xml").decode("utf-8")
            self.assertIn('srgbClr val="FFFFFF"', xml)  # 表头白字
            self.assertIn("<a:solidFill><a:srgbClr val=", xml)  # 表头有底色

    def test_layout_budget_grows_sparse_page(self):
        sparse = {"bullets": ["短要点一", "短要点二"]}
        dense = {"bullets": ["这是一个相当长的要点" * 12 for _ in range(5)]}
        pt_sparse, ratio_sparse = LB.grow_to_fill(sparse, 11.5, 5.1, 18)
        pt_dense, _ = LB.grow_to_fill(dense, 11.5, 5.1, 18)
        self.assertGreater(pt_sparse, 18)
        self.assertLessEqual(pt_sparse, 24)
        self.assertLess(ratio_sparse, 0.8)
        self.assertEqual(pt_dense, 18)  # 密页不放大

    def test_4x3_table_columns_scale_with_frame(self):
        """非 16:9 模板下表格列宽必须跟着表框缩放，否则表格冲出右边界。"""
        try:
            from pptx import Presentation
            from pptx.util import Inches
        except Exception:
            self.skipTest("python-pptx not installed")
        from xml.etree import ElementTree as ET
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            tpl = td / "tpl43.pptx"
            prs = Presentation()
            prs.slide_width = Inches(10.0)
            prs.slide_height = Inches(7.5)
            prs.save(str(tpl))
            spec = {"deck_meta": {}, "slides": [{"no": 1, "layout": "table", "title": "T",
                    "table": {"rows": [["a", "b", "c", "d"], ["1", "2", "3", "4"]]},
                    "notes": "n" * 60}]}
            deck = td / "deck.json"
            deck.write_text(json.dumps(spec), encoding="utf-8")
            out = td / "out.pptx"
            proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_build.py"),
                                   str(deck), str(out), str(tpl)],
                                  capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
            with zipfile.ZipFile(out) as z:
                root = ET.fromstring(z.read("ppt/slides/slide1.xml"))
            A = "http://schemas.openxmlformats.org/drawingml/2006/main"
            frame = root.find(".//{%s}graphicFrame" % "http://schemas.openxmlformats.org/presentationml/2006/main")
            ext = frame.find(".//{%s}ext" % A)
            cols = [int(c.get("w")) for c in root.iter("{%s}gridCol" % A)]
            self.assertLessEqual(sum(cols), int(ext.get("cx")) + 1000)

    def test_assemble_result_preserves_contract_fields(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            case = td / "case.json"
            case.write_text(json.dumps({"case_id": "c1", "output_contract": {
                "case_id": None, "status": "processing", "deliverable": None,
                "template": None, "gates": None, "verification": None,
                "render": None, "degrade_chain": None, "uncertainty": None,
                "changelog": None, "vendor_extra": None}}), encoding="utf-8")
            deck = td / "deck.json"
            deck.write_text(json.dumps({"slides": [{"no": 1, "title": "T", "bullets": ["b"],
                                                    "notes": "n"}]}), encoding="utf-8")
            ev = td / "ev.jsonl"
            ev.write_text(json.dumps({"slide_no": 1, "type": "fact", "locator": "p.1",
                                      "quote": "q"}) + "\n", encoding="utf-8")
            pptx = td / "deck.pptx"
            pptx.write_bytes(b"PK\x03\x04placeholder")
            out = td / "result.json"
            proc = subprocess.run([sys.executable, str(SCRIPTS / "assemble_result.py"),
                                   "--case", str(case), "--deck", str(deck), "--evidence", str(ev),
                                   "--pptx", str(pptx), "--out", str(out)],
                                  capture_output=True, text=True)
            self.assertEqual(proc.returncode, 0, proc.stdout + proc.stderr)
            data = json.loads(out.read_text(encoding="utf-8"))
            for key in ["case_id", "status", "deliverable", "template", "gates",
                        "verification", "render", "degrade_chain", "uncertainty",
                        "changelog", "vendor_extra"]:
                self.assertIn(key, data)
            self.assertEqual(data["case_id"], "c1")
            self.assertEqual(data["skill_evidence"]["contract_missing"], [])
            self.assertEqual(data["deliverable"]["slide_count"], 1)

    def test_figure_path_resolves_relative_to_plan_and_fails_loudly(self):
        """图片路径必须相对 plan 解析；缺失必须抛错而不是静默丢图。"""
        import tempfile
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            plans = td / "plans"
            figures = plans / "extracted" / "figures"
            figures.mkdir(parents=True)
            img = figures / "f.png"
            img.write_bytes(b"\x89PNG\r\n\x1a\n" + b"\x00" * 32)
            plan = plans / "deck.json"
            self.assertEqual(pptx_minimal.resolve_asset("extracted/figures/f.png",
                                                        str(plans)), str(img))
            with self.assertRaises(FileNotFoundError) as ctx:
                pptx_minimal.resolve_asset("extracted/figures/missing.png", str(plans))
            self.assertIn("tried", str(ctx.exception))

            # 两条构建引擎对缺失图片都必须失败，不能产出"少一张图"的 deck。
            plan.write_text(json.dumps({"title": "T", "deck_meta": {},
                                        "slides": [{"no": 1, "layout": "figure",
                                                    "title": "t",
                                                    "figure": {"path": "extracted/figures/missing.png"}}]}),
                            encoding="utf-8")
            proc = subprocess.run([sys.executable, str(SCRIPTS / "pptx_minimal.py"),
                                   str(plan), str(td / "out.pptx")],
                                  capture_output=True, text=True)
            self.assertNotEqual(proc.returncode, 0)
            self.assertIn("asset not found", proc.stderr)
            proc2 = subprocess.run([sys.executable, str(SCRIPTS / "pptx_build.py"),
                                    str(plan), str(td / "out2.pptx")],
                                   capture_output=True, text=True)
            self.assertNotEqual(proc2.returncode, 0)
            self.assertIn("asset not found", proc2.stderr)


if __name__ == "__main__":
    unittest.main(verbosity=2)
