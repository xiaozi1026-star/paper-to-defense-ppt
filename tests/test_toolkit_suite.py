#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "pymupdf>=1.24.0",
#   "python-docx>=1.1.0",
#   "python-pptx>=1.0.2",
#   "Pillow>=10.0.0",
#   "PyYAML>=6.0",
#   "XlsxWriter>=3.0.0",
#   "skia-pathops>=0.9.2",
#   "uharfbuzz>=0.50.0",
#   "lxml>=5.0.0",
#   "fonttools>=4.0.0",
# ]
# ///
"""Adversarial & End-to-End Integration Test Suite for `defense_deck_toolkit.py` (v1.0.0).

Zero-config execution via uv:
    uv run tests/test_toolkit_suite.py
"""

from __future__ import annotations

import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
TOOLKIT = REPO_ROOT / "scripts" / "defense_deck_toolkit.py"


def _run_cli(args: list[str], env_extra: dict[str, str] | None = None) -> subprocess.CompletedProcess[str]:
    env = os.environ.copy()
    if env_extra:
        env.update(env_extra)
    return subprocess.run(
        [sys.executable, str(TOOLKIT), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        env=env,
    )


class TestDefenseDeckToolkitV1(unittest.TestCase):
    def test_01_ensure_engines_local_git_sha_and_list_presets(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            fake_pm = Path(tmp) / "fake_ppt_master"
            (fake_pm / "scripts").mkdir(parents=True)
            (fake_pm / "scripts" / "svg_to_pptx.py").write_text("# stub\n", encoding="utf-8")

            fake_fs = Path(tmp) / "fake_frontend_slides"
            fake_fs.mkdir(parents=True)
            (fake_fs / "STYLE_PRESETS.md").write_text(
                "## Swiss Editorial Grid\nClean layout using #0F172A and #E2E8F0.\n",
                encoding="utf-8",
            )

            eng_json = Path(tmp) / "engines.json"
            proc = _run_cli(
                ["ensure-engines", "--engines", "ppt-master,frontend-slides", "--no-install", "--output", str(eng_json)],
                env_extra={"PPT_MASTER_DIR": str(fake_pm), "FRONTEND_SLIDES_DIR": str(fake_fs)},
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            data = json.loads(eng_json.read_text(encoding="utf-8"))
            self.assertTrue(data["passed"])
            self.assertEqual(data["engines"]["ppt-master"]["actual_local_sha"], "untracked_directory")
            self.assertIsNone(data["engines"]["ppt-master"]["matches_pinned_sha"])

            pre_json = Path(tmp) / "presets.json"
            proc_pre = _run_cli(
                ["list-presets", "--no-install", "--output", str(pre_json)],
                env_extra={"FRONTEND_SLIDES_DIR": str(fake_fs)},
            )
            self.assertEqual(proc_pre.returncode, 0, msg=proc_pre.stderr)
            pdata = json.loads(pre_json.read_text(encoding="utf-8"))
            self.assertEqual(len(pdata["frontend_slides_presets"]), 1)

    def test_02_typography_blocks_descendant_css_xml_tail_scale_and_pill_gaming(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            svg_dir = Path(tmp) / "svg_output"
            svg_dir.mkdir()

            # Case A: Descendant CSS selector `.card text { font-size: 11px; }`
            svg_desc = svg_dir / "01_descendant_css.svg"
            svg_desc.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                "<style>.card text { font-size: 11px; }</style>"
                '<text x="60" y="90" font-size="34">Action Title</text>'
                '<g class="card"><text x="60" y="200">Tiny text via descendant CSS selector</text></g>'
                "</svg>",
                encoding="utf-8",
            )
            self.assertEqual(
                _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(Path(tmp) / "a.json")]).returncode,
                1,
            )
            svg_desc.unlink()

            # Case B: XML `child.tail` after `<tspan>`
            svg_tail = svg_dir / "01_xml_tail.svg"
            svg_tail.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                '<text x="60" y="90" font-size="34">Action Title</text>'
                '<text x="60" y="200" font-size="11"><tspan font-size="22">Prefix:</tspan>'
                "紧跟在闭合tspan后面的长段正文必须在XML-tail检查中被精准拦截</text>"
                "</svg>",
                encoding="utf-8",
            )
            self.assertEqual(
                _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(Path(tmp) / "b.json")]).returncode,
                1,
            )
            svg_tail.unlink()

            # Case C: `<g transform="scale(0.5)">` shrinking 22px -> 11px
            svg_scale = svg_dir / "01_scaled.svg"
            svg_scale.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                '<text x="60" y="90" font-size="34">Action Title</text>'
                '<g transform="scale(0.5)"><text x="120" y="400" font-size="22">Shrunk to 11px effective</text></g>'
                "</svg>",
                encoding="utf-8",
            )
            self.assertEqual(
                _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(Path(tmp) / "c.json")]).returncode,
                1,
            )
            svg_scale.unlink()

            # Case D: Pill-tag gaming vs long 15px body
            svg_game = svg_dir / "01_pill_game.svg"
            pills = "".join(f'<text x="{60 + i * 40}" y="150" font-size="22">A</text>' for i in range(6))
            long_body = "这是一段故意写成十五像素但字数非常多的正文段落用来验证字符加权中位数防绕过能力" * 2
            svg_game.write_text(
                f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                f'<text x="60" y="90" font-size="34">标题</text>{pills}'
                f'<text x="60" y="240" font-size="15">{long_body}</text></svg>',
                encoding="utf-8",
            )
            self.assertEqual(
                _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(Path(tmp) / "d.json")]).returncode,
                1,
            )

    def test_03_html_engine_pre_compile_typography_gate_parity(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            bad_html = Path(tmp) / "bad_deck.html"
            bad_html.write_text(
                "<!DOCTYPE html><html><head><style>.card p { font-size: 16px; }</style></head>"
                '<body><section class="slide" data-pptx-slide><h1>Title</h1>'
                '<div class="card"><p>Tiny 8pt equivalent text in HTML deck</p></div></section></body></html>',
                encoding="utf-8",
            )
            rep_bad = Path(tmp) / "html_bad_rep.json"
            proc_bad = _run_cli(
                [
                    "compile-deck",
                    "--engine",
                    "html",
                    "--html-input",
                    str(bad_html),
                    "--output",
                    str(Path(tmp) / "out.pptx"),
                    "--report",
                    str(rep_bad),
                ]
            )
            self.assertEqual(proc_bad.returncode, 1)
            rep_data = json.loads(rep_bad.read_text(encoding="utf-8"))
            self.assertEqual(rep_data["stage"], "pre_compile_html_typography_gate")

            good_html = Path(tmp) / "good_deck.html"
            good_html.write_text(
                "<!DOCTYPE html><html><head><style>"
                "h1 { font-size: 52px; } .card p { font-size: 30px; } footer { font-size: 22px; }"
                "</style></head><body>"
                '<section class="slide" data-pptx-slide><h1>Sparse Routing Cuts Tail Latency by 34%</h1>'
                '<div class="card"><p>Maintains mAP = 84.3% under identical FLOPs</p></div>'
                "<footer>Source: Table 2</footer></section></body></html>",
                encoding="utf-8",
            )
            typo_ok = Path(tmp) / "html_ok.json"
            proc_ok = _run_cli(["audit-typography", "--html-input", str(good_html), "--output", str(typo_ok)])
            self.assertEqual(proc_ok.returncode, 0, msg=proc_ok.stderr)

    def test_04_extract_pdf_raster_and_vector_with_axis_label_absorption(self) -> None:
        from PIL import Image
        import pymupdf

        with tempfile.TemporaryDirectory() as tmp:
            img_buf = io.BytesIO()
            Image.new("RGB", (300, 160), color=(20, 80, 140)).save(img_buf, format="PNG")

            pdf_file = Path(tmp) / "latex_style_paper.pdf"
            doc = pymupdf.open()
            page = doc.new_page(width=595, height=842)
            page.insert_text((50, 50), "Vector architecture plot using sparse_kv_router and computeHaloAttn.")
            # 1. Embedded raster figure
            page.insert_image(pymupdf.Rect(50, 75, 350, 235), stream=img_buf.getvalue())
            # 2. Pure vector plot at y=[340..500] + exterior X-axis label at y=518 + Figure caption at y=555
            shape = page.new_shape()
            shape.draw_rect(pymupdf.Rect(80, 340, 420, 500))
            shape.draw_line((100, 480), (400, 360))
            shape.finish(color=(0.1, 0.2, 0.5), width=1.8)
            shape.commit()
            page.insert_text((210, 518), "Sequence Length (tokens)", fontsize=10)
            page.insert_text((80, 560), "Figure 2: Latency scaling across sequence lengths.", fontsize=10)
            doc.save(str(pdf_file))
            doc.close()

            out_dir = Path(tmp) / "extracted"
            manifest_json = Path(tmp) / "manifest.json"
            proc = _run_cli(
                [
                    "extract-pdf-manifest",
                    "--pdf",
                    str(pdf_file),
                    "--pages",
                    "1",
                    "--min-figure-px",
                    "100",
                    "--out-dir",
                    str(out_dir),
                    "--output",
                    str(manifest_json),
                ]
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            man = json.loads(manifest_json.read_text(encoding="utf-8"))
            self.assertEqual(man["lossless_embedded_figure_count"], 1)
            self.assertGreaterEqual(man["vector_figure_count"], 1)
            bbox = man["vector_figures"][0]["bbox_pt"]
            # Bbox bottom `y1` must expand past 518 to include X-axis label, while stopping well before y=560 caption!
            self.assertGreater(bbox[3], 518.0)
            self.assertLess(bbox[3], 552.0)

    def test_05_directional_pct_multicolumn_latex_and_pdf_table_row_swap(self) -> None:
        from pptx import Presentation
        from pptx.util import Inches
        import pymupdf

        with tempfile.TemporaryDirectory() as tmp:
            # Part 1: LaTeX with `\multicolumn{2}` header + directional RMSE check
            main_tex = Path(tmp) / "main.tex"
            sub_tex = Path(tmp) / "experiments.tex"
            sub_tex.write_text(
                r"Trained for 25 epochs across $n = 2{,}480$ scans." + "\n"
                r"\begin{tabular}{lcc}" + "\n"
                r"\toprule" + "\n"
                r"Method & \multicolumn{2}{c}{mAP / RMSE} \\" + "\n"
                r"\midrule" + "\n"
                r"Baseline & 0.781 & 0.312 \\" + "\n"
                r"Ours & 0.8432 & 0.194 \\" + "\n"
                r"\bottomrule" + "\n"
                r"\end{tabular}",
                encoding="utf-8",
            )
            main_tex.write_text(r"\section{Experiments}\input{experiments}", encoding="utf-8")

            # `RMSE = 0.25` must NOT match `"25 epochs"`
            bad_rmse_md = Path(tmp) / "bad_rmse.md"
            bad_rmse_md.write_text("Our method achieves RMSE = 0.25 on n = 2,480 scans.", encoding="utf-8")
            self.assertEqual(
                _run_cli(
                    [
                        "audit-consistency",
                        "--ground-truth",
                        str(main_tex),
                        "--script-docx",
                        str(bad_rmse_md),
                        "--output",
                        str(Path(tmp) / "rep_a.json"),
                    ]
                ).returncode,
                1,
            )

            # Part 2: Pure `.pdf` Ground Truth with grid table (`page.find_tables()`) catching row swap!
            gt_pdf = Path(tmp) / "paper_only.pdf"
            doc = pymupdf.open()
            p = doc.new_page(width=595, height=842)
            sh = p.new_shape()
            # Draw a 3x2 grid table at x=[80, 220, 360], y=[100, 130, 160, 190]
            for y in (100, 130, 160, 190):
                sh.draw_line((80, y), (360, y))
            for x in (80, 220, 360):
                sh.draw_line((x, 100), (x, 190))
            sh.finish(color=(0, 0, 0), width=1.0)
            sh.commit()
            p.insert_text((90, 120), "Method", fontsize=11)
            p.insert_text((230, 120), "mAP (%)", fontsize=11)
            p.insert_text((90, 150), "Baseline", fontsize=11)
            p.insert_text((230, 150), "78.1", fontsize=11)
            p.insert_text((90, 180), "Ours", fontsize=11)
            p.insert_text((230, 180), "84.3", fontsize=11)
            doc.save(str(gt_pdf))
            doc.close()

            pptx_swap = Path(tmp) / "swap_pdf.pptx"
            prs = Presentation()
            sl = prs.slides.add_slide(prs.slide_layouts[5])
            tbl = sl.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(5), Inches(1.5)).table
            tbl.cell(0, 0).text, tbl.cell(0, 1).text = "Method", "mAP (%)"
            tbl.cell(1, 0).text, tbl.cell(1, 1).text = "Ours", "78.1"
            prs.save(str(pptx_swap))

            rep_pdf_swap = Path(tmp) / "rep_pdf_swap.json"
            proc_swap = _run_cli(
                [
                    "audit-consistency",
                    "--ground-truth",
                    str(gt_pdf),
                    "--pptx",
                    str(pptx_swap),
                    "--output",
                    str(rep_pdf_swap),
                ]
            )
            self.assertEqual(proc_swap.returncode, 1)
            self.assertEqual(len(json.loads(rep_pdf_swap.read_text(encoding="utf-8"))["row_attribution_swaps"]), 1)

    def test_06_p0_template_mode_end_to_end_ooxml_graft_preserves_school_banner(self) -> None:
        chk = _run_cli(
            ["ensure-engines", "--engines", "ppt-master", "--no-install", "--output", os.devnull]
        )
        if chk.returncode != 0 and not shutil.which("git"):
            self.skipTest("ppt-master not cached locally and git unavailable")

        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.util import Inches

        with tempfile.TemporaryDirectory() as tmp:
            tpl_pptx = Path(tmp) / "school_master.pptx"
            prs = Presentation()
            prs.slide_width = Inches(13.333)
            prs.slide_height = Inches(7.5)
            sl = prs.slides.add_slide(prs.slide_layouts[5])
            banner = sl.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.85)
            )
            banner.text = "OFFICIAL_UNIVERSITY_BANNER_CREST"
            prs.save(str(tpl_pptx))

            # 1. Initialize project with `--template`
            init_json = Path(tmp) / "init_tpl.json"
            proc_init = _run_cli(
                [
                    "init-project",
                    "--name",
                    "tpl_demo",
                    "--dir",
                    str(tmp),
                    "--template",
                    str(tpl_pptx),
                    "--output",
                    str(init_json),
                ]
            )
            self.assertEqual(proc_init.returncode, 0, msg=proc_init.stderr)
            proj_dir = Path(json.loads(init_json.read_text(encoding="utf-8"))["project_dir"])
            shutil.copyfile(proj_dir / "primitives" / "slide_skeleton.svg", proj_dir / "svg_output" / "01_main.svg")

            # 2. Run `compile-deck` WITHOUT repeating `--template` (tests persistence + OOXML Master/Banner graft!)
            out_pptx = Path(tmp) / "grafted_final.pptx"
            comp_json = Path(tmp) / "grafted_comp.json"
            proc_comp = _run_cli(
                [
                    "compile-deck",
                    "--engine",
                    "svg",
                    "--project-dir",
                    str(proj_dir),
                    "--structure-qa-only",
                    "--output",
                    str(out_pptx),
                    "--report",
                    str(comp_json),
                ]
            )
            self.assertEqual(proc_comp.returncode, 0, msg=proc_comp.stderr)

            # 3. Verify final `.pptx` contains BOTH the official school banner AND the compiled SVG content (incl. GroupShapes)!
            final_prs = Presentation(str(out_pptx))
            self.assertEqual(len(final_prs.slides), 1)

            def _walk_texts(shps):
                for s in shps:
                    if getattr(s, "has_text_frame", False) and s.text_frame.text:
                        yield s.text_frame.text
                    if hasattr(s, "shapes"):
                        yield from _walk_texts(s.shapes)

            all_slide_text = "\n".join(_walk_texts(final_prs.slides[0].shapes))
            self.assertIn("OFFICIAL_UNIVERSITY_BANNER_CREST", all_slide_text)
            self.assertIn("Module Header (24px = 18pt)", all_slide_text)

    def test_07_end_to_end_svg_compile_deck_with_ssot_notes(self) -> None:
        chk = _run_cli(
            ["ensure-engines", "--engines", "ppt-master", "--no-install", "--output", os.devnull]
        )
        if chk.returncode != 0 and not shutil.which("git"):
            self.skipTest("ppt-master not cached locally and git unavailable")

        with tempfile.TemporaryDirectory() as tmp:
            init_json = Path(tmp) / "init.json"
            proc_init = _run_cli(
                [
                    "init-project",
                    "--name",
                    "e2e_demo",
                    "--dir",
                    str(tmp),
                    "--palette",
                    "academic-navy",
                    "--output",
                    str(init_json),
                ]
            )
            self.assertEqual(proc_init.returncode, 0, msg=proc_init.stderr)
            proj_dir = Path(json.loads(init_json.read_text(encoding="utf-8"))["project_dir"])
            shutil.copyfile(proj_dir / "primitives" / "slide_skeleton.svg", proj_dir / "svg_output" / "01_intro.svg")

            ssot_md = Path(tmp) / "ssot_script.md"
            ssot_md.write_text(
                "# E2E Talk\n\n## Part I: Slides\n\n### P01 | Intro (30s)\n"
                "> [Gesture at header] Welcome to our end-to-end verified presentation.\n",
                encoding="utf-8",
            )
            out_pptx = Path(tmp) / "e2e_out.pptx"
            out_docx = Path(tmp) / "e2e_script.docx"
            comp_json = Path(tmp) / "compile.json"

            proc_comp = _run_cli(
                [
                    "compile-deck",
                    "--engine",
                    "svg",
                    "--project-dir",
                    str(proj_dir),
                    "--script-md",
                    str(ssot_md),
                    "--script-docx",
                    str(out_docx),
                    "--structure-qa-only",
                    "--output",
                    str(out_pptx),
                    "--report",
                    str(comp_json),
                ]
            )
            self.assertEqual(proc_comp.returncode, 0, msg=proc_comp.stderr)
            from pptx import Presentation

            prs = Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 1)
            note_txt = prs.slides[0].notes_slide.notes_text_frame.text
            self.assertIn("Welcome to our end-to-end verified presentation.", note_txt)
            self.assertNotIn("Gesture at header", note_txt)

    def test_08_end_to_end_html_engine_compile_with_ssot_notes_and_qa(self) -> None:
        chk = _run_cli(
            ["ensure-engines", "--engines", "html-to-pptx", "--no-install", "--output", os.devnull]
        )
        if chk.returncode != 0:
            self.skipTest("html-to-pptx not cached locally")
        try:
            import playwright  # noqa: F401
        except ImportError:
            self.skipTest("playwright not installed in test runner")

        with tempfile.TemporaryDirectory() as tmp:
            deck_html = Path(tmp) / "deck.html"
            deck_html.write_text(
                "<!DOCTYPE html><html><head><style>"
                "body { margin: 0; font-family: Arial, sans-serif; }"
                "section.slide { width: 1920px; height: 1080px; position: relative; background: #F8FAFC; overflow: hidden; }"
                "h1 { font-size: 54px; color: #0F172A; margin: 60px 80px 30px 80px; }"
                ".card { margin: 20px 80px; padding: 36px; background: #FFFFFF; border: 2px solid #E2E8F0; border-radius: 16px; }"
                ".card p { font-size: 32px; color: #334155; }"
                "</style></head><body>"
                '<section class="slide" data-pptx-slide>'
                "<h1>HTML Engine End-to-End Parity Verification</h1>"
                '<div class="card"><p>Editable native textbox with full gate and QA parity.</p></div>'
                "</section></body></html>",
                encoding="utf-8",
            )
            ssot_md = Path(tmp) / "html_script.md"
            ssot_md.write_text(
                "# HTML Talk\n\n## Part I: Main\n\n### P01 | Slide 1 (30s)\n"
                "> [Point at card] Spoken note injected into HTML-compiled PPTX.\n",
                encoding="utf-8",
            )
            out_pptx = Path(tmp) / "html_out.pptx"
            comp_json = Path(tmp) / "html_compile.json"

            proc = _run_cli(
                [
                    "compile-deck",
                    "--engine",
                    "html",
                    "--html-input",
                    str(deck_html),
                    "--script-md",
                    str(ssot_md),
                    "--structure-qa-only",
                    "--output",
                    str(out_pptx),
                    "--report",
                    str(comp_json),
                ]
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            comp_data = json.loads(comp_json.read_text(encoding="utf-8"))
            self.assertTrue(comp_data["passed"])
            self.assertIn("visual_qa", comp_data["post_tasks"])

            from pptx import Presentation

            prs = Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 1)
            self.assertIn("Spoken note injected into HTML-compiled PPTX.", prs.slides[0].notes_slide.notes_text_frame.text)

    def test_09_legacy_4_3_template_scaling_and_deep_chart_xlsx_clone(self) -> None:
        from pptx import Presentation
        from pptx.chart.data import CategoryChartData
        from pptx.enum.chart import XL_CHART_TYPE
        from pptx.util import Inches

        sys.path.insert(0, str(REPO_ROOT / "scripts"))
        import defense_deck_toolkit as dtk  # type: ignore

        with tempfile.TemporaryDirectory() as tmp:
            # 1. Create a 4:3 legacy institutional template (10 x 7.5 inches)
            tpl_43 = Path(tmp) / "legacy_43.pptx"
            prs_tpl = Presentation()
            prs_tpl.slide_width = Inches(10.0)
            prs_tpl.slide_height = Inches(7.5)
            prs_tpl.slides.add_slide(prs_tpl.slide_layouts[5])
            prs_tpl.save(str(tpl_43))

            meta = dtk._extract_pptx_theme_and_safe_zone(tpl_43)
            self.assertEqual(meta["detected_format"], "ppt43")
            self.assertEqual(meta["canvas_width_px"], 960)
            self.assertIn("aspect_ratio_notice", meta)

            # 2. Create a 16:9 source deck with a native PowerPoint Chart + embedded .xlsx part near right edge
            src_169 = Path(tmp) / "src_chart_169.pptx"
            prs_src = Presentation()
            prs_src.slide_width = Inches(13.333)
            prs_src.slide_height = Inches(7.5)
            sl_src = prs_src.slides.add_slide(prs_src.slide_layouts[5])
            cd = CategoryChartData()
            cd.categories = ["Dense", "Ours"]
            cd.add_series("mAP", (78.1, 84.3))
            sl_src.shapes.add_chart(
                XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.5), Inches(1.5), Inches(6.2), Inches(4.5), cd
            )
            prs_src.save(str(src_169))

            # 3. Graft onto 4:3 template: verify proportional EMU scaling + deep-cloned independent Chart & XLSX parts
            out_graft = Path(tmp) / "grafted_43_chart.pptx"
            dtk._graft_compiled_deck_onto_template(src_169, tpl_43, out_graft)

            prs_out = Presentation(str(out_graft))
            self.assertEqual(prs_out.slide_width, Inches(10.0))
            chart_shapes = [s for s in prs_out.slides[0].shapes if getattr(s, "has_chart", False)]
            self.assertEqual(len(chart_shapes), 1)
            c_shp = chart_shapes[0]
            # Must fit inside 10-inch 4:3 width after proportional EMU scaling!
            self.assertLessEqual(c_shp.left + c_shp.width, prs_out.slide_width)

            # Verify chart part and embedded .xlsx part were minted inside `prs_out.part.package`
            pkg_uris = {str(p.partname) for p in prs_out.part.package.iter_parts()}
            self.assertTrue(any("chart_graft" in u for u in pkg_uris))
            self.assertTrue(any("_graft" in u and u.endswith(".xlsx") for u in pkg_uris))


if __name__ == "__main__":
    unittest.main()
