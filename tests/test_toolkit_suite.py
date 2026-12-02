#!/usr/bin/env python3
"""Unit & End-to-End Integration Test Suite for `defense_deck_toolkit.py` (v0.2)."""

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


class TestDefenseDeckToolkitV2(unittest.TestCase):
    def test_01_ensure_engines_and_list_presets(self) -> None:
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
            self.assertIn("pinned_sha", data["engines"]["ppt-master"])

            pre_json = Path(tmp) / "presets.json"
            proc_pre = _run_cli(
                ["list-presets", "--no-install", "--output", str(pre_json)],
                env_extra={"FRONTEND_SLIDES_DIR": str(fake_fs)},
            )
            self.assertEqual(proc_pre.returncode, 0, msg=proc_pre.stderr)
            pdata = json.loads(pre_json.read_text(encoding="utf-8"))
            self.assertEqual(len(pdata["frontend_slides_presets"]), 1)
            self.assertIn("academic-navy", pdata["builtin_academic_palettes"])

    def test_02_typography_blocks_css_style_transform_scale_and_pill_gaming(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            svg_dir = Path(tmp) / "svg_output"
            svg_dir.mkdir()

            # Case A: CSS `<style>` tiny font must be caught
            svg_css = svg_dir / "01_css_tiny.svg"
            svg_css.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                "<style>.micro { font-size: 11px; }</style>"
                '<text x="60" y="90" font-size="34">Action Title</text>'
                '<text x="60" y="200" class="micro">Hidden micro text via CSS class</text>'
                "</svg>",
                encoding="utf-8",
            )
            out_a = Path(tmp) / "a.json"
            self.assertEqual(
                _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(out_a)]).returncode,
                1,
            )
            svg_css.unlink()

            # Case B: Ancestor `<g transform="scale(0.5)">` shrinking 22px -> 11px must be caught
            svg_scale = svg_dir / "01_scaled.svg"
            svg_scale.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                '<text x="60" y="90" font-size="34">Action Title</text>'
                '<g transform="scale(0.5)"><text x="120" y="400" font-size="22">Shrunk to 11px effective</text></g>'
                "</svg>",
                encoding="utf-8",
            )
            out_b = Path(tmp) / "b.json"
            self.assertEqual(
                _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(out_b)]).returncode,
                1,
            )
            svg_scale.unlink()

            # Case C: Pill-tag gaming (five 1-char 22px badges + one 100-char 15px paragraph -> char-weighted median = 15px < 18px)
            svg_game = svg_dir / "01_pill_game.svg"
            pills = "".join(f'<text x="{60 + i * 40}" y="150" font-size="22">A</text>' for i in range(6))
            long_body = "这是一段故意写成十五像素但字数非常多的正文段落用来测试字符加权中位数能否识破短标签作弊行为" * 2
            svg_game.write_text(
                f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                f'<text x="60" y="90" font-size="34">标题</text>{pills}'
                f'<text x="60" y="240" font-size="15">{long_body}</text></svg>',
                encoding="utf-8",
            )
            out_c = Path(tmp) / "c.json"
            self.assertEqual(
                _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(out_c)]).returncode,
                1,
            )
            svg_game.unlink()

            # Case D: Valid projection-grade slide passes
            svg_ok = svg_dir / "01_valid.svg"
            svg_ok.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                '<text x="60" y="90" font-size="34">Sparse Routing Cuts Tail Latency by 34% Under Equal FLOPs</text>'
                '<text x="60" y="200" font-size="24">Module 1: Dynamic Token Dispatch</text>'
                '<text x="60" y="250" font-size="19">Maintains mAP = 84.3% across edge batches</text>'
                '<text x="60" y="690" font-size="15">Source: Table 2 Ablation Benchmark</text>'
                "</svg>",
                encoding="utf-8",
            )
            out_d = Path(tmp) / "d.json"
            proc_d = _run_cli(["audit-typography", "--svg-dir", str(svg_dir), "--output", str(out_d)])
            self.assertEqual(proc_d.returncode, 0, msg=proc_d.stderr)

    def test_03_extract_pdf_lossless_figures_and_technical_identifiers(self) -> None:
        from PIL import Image
        import pymupdf

        with tempfile.TemporaryDirectory() as tmp:
            img_buf = io.BytesIO()
            Image.new("RGB", (320, 200), color=(20, 80, 140)).save(img_buf, format="PNG")

            pdf_file = Path(tmp) / "sample_paper.pdf"
            doc = pymupdf.open()
            page = doc.new_page(width=595, height=842)
            page.insert_text(
                (50, 80),
                "The study shows significant results across university groups using sparse_kv_router and computeHaloAttn.",
            )
            page.insert_image(pymupdf.Rect(50, 120, 370, 320), stream=img_buf.getvalue())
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
            top_ids = man["pages"][0]["top_identifiers"][:2]
            self.assertIn("sparse_kv_router", top_ids)
            self.assertIn("computeHaloAttn", top_ids)

    def test_04_ssot_sync_script_single_source_derivation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            proj = Path(tmp) / "proj"
            (proj / "svg_output").mkdir(parents=True)
            (proj / "svg_output" / "01_cover.svg").write_text("<svg/>", encoding="utf-8")
            (proj / "svg_output" / "02_method.svg").write_text("<svg/>", encoding="utf-8")

            ssot_md = Path(tmp) / "speech_script.md"
            ssot_md.write_text(
                "# Defense Script\n\n"
                "## Part I: Main Script\n\n"
                "### P01 | Opening (25s)\n"
                "> **【Smile and scan the committee】**\n"
                "> Good morning, today I present our **sparse routing** architecture.\n\n"
                "### P02 | Method (45s)\n"
                "> [Point to Figure 2 diagram] Our kernel achieves **mAP = 84.3%**.\n\n"
                "## Part II: Committee Q&A Playbook\n\n"
                "### Q1: Overhead\n"
                "- Secret Q&A content that must NOT leak into Slide 2 speaker notes.\n",
                encoding="utf-8",
            )
            out_docx = Path(tmp) / "lectern.docx"
            rep_json = Path(tmp) / "sync.json"

            proc = _run_cli(
                [
                    "sync-script",
                    "--input",
                    str(ssot_md),
                    "--project-dir",
                    str(proj),
                    "--output-docx",
                    str(out_docx),
                    "--report",
                    str(rep_json),
                ]
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            note_01 = (proj / "notes" / "01_cover.md").read_text(encoding="utf-8")
            note_02 = (proj / "notes" / "02_method.md").read_text(encoding="utf-8")
            self.assertIn("Good morning, today I present our sparse routing architecture.", note_01)
            self.assertNotIn("Smile and scan", note_01)
            self.assertNotIn("Secret Q&A", note_02)
            self.assertTrue(out_docx.is_file())

    def test_05_latex_input_rounding_equivalence_and_blocking_mismatch(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            main_tex = Path(tmp) / "main.tex"
            sub_tex = Path(tmp) / "experiments.tex"
            sub_tex.write_text(
                r"Across $n = 2{,}480$ validation scans, our model achieves mAP = 0.8432 and HR = 0.741.",
                encoding="utf-8",
            )
            main_tex.write_text(r"\section{Intro}\input{experiments}", encoding="utf-8")

            # Valid deck script using comma formatting & 1-decimal percentage rounding (0.8432 -> 84.3%)
            good_script = Path(tmp) / "good_script.md"
            good_script.write_text(
                "On the validation cohort (n = 2,480), we reach mAP = 84.3% with HR = 0.74.",
                encoding="utf-8",
            )
            rep_ok = Path(tmp) / "cons_ok.json"
            proc_ok = _run_cli(
                [
                    "audit-consistency",
                    "--ground-truth",
                    str(main_tex),
                    "--script-docx",
                    str(good_script),
                    "--output",
                    str(rep_ok),
                ]
            )
            self.assertEqual(proc_ok.returncode, 0, msg=proc_ok.stderr)

            # Hallucinated sample size `n = 9,999` MUST fail with exit code 1
            bad_script = Path(tmp) / "bad_script.md"
            bad_script.write_text("On n = 9,999 samples, we reach mAP = 95.8%.", encoding="utf-8")
            rep_bad = Path(tmp) / "cons_bad.json"
            proc_bad = _run_cli(
                [
                    "audit-consistency",
                    "--ground-truth",
                    str(main_tex),
                    "--script-docx",
                    str(bad_script),
                    "--output",
                    str(rep_bad),
                ]
            )
            self.assertEqual(proc_bad.returncode, 1)
            bad_data = json.loads(rep_bad.read_text(encoding="utf-8"))
            self.assertFalse(bad_data["passed"])
            self.assertGreaterEqual(len(bad_data["mismatched_metric_or_sample_anchors"]), 1)

    def test_06_end_to_end_init_and_compile_deck_with_ssot_notes(self) -> None:
        # Check if ppt-master is available locally for live end-to-end compilation test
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
            skeleton = proj_dir / "primitives" / "slide_skeleton.svg"
            self.assertTrue(skeleton.is_file())

            # Copy shared skeleton primitive into svg_output/01_intro.svg
            shutil.copyfile(skeleton, proj_dir / "svg_output" / "01_intro.svg")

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
            self.assertTrue(out_pptx.is_file())
            self.assertTrue(out_docx.is_file())

            from pptx import Presentation

            prs = Presentation(str(out_pptx))
            self.assertEqual(len(prs.slides), 1)
            note_txt = prs.slides[0].notes_slide.notes_text_frame.text
            self.assertIn("Welcome to our end-to-end verified presentation.", note_txt)
            self.assertNotIn("Gesture at header", note_txt)

    def test_07_import_official_pptx_template(self) -> None:
        chk = _run_cli(
            ["ensure-engines", "--engines", "ppt-master", "--no-install", "--output", os.devnull]
        )
        if chk.returncode != 0 and not shutil.which("git"):
            self.skipTest("ppt-master not cached locally and git unavailable")

        from pptx import Presentation

        with tempfile.TemporaryDirectory() as tmp:
            tpl_pptx = Path(tmp) / "university_template.pptx"
            prs = Presentation()
            slide = prs.slides.add_slide(prs.slide_layouts[0])
            if slide.shapes.title:
                slide.shapes.title.text = "Official Master Template"
            prs.save(str(tpl_pptx))

            tpl_ws = Path(tmp) / "tpl_ws"
            tpl_json = Path(tmp) / "tpl_summary.json"
            proc = _run_cli(
                [
                    "import-template",
                    "--pptx",
                    str(tpl_pptx),
                    "--workspace-dir",
                    str(tpl_ws),
                    "--output",
                    str(tpl_json),
                ]
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            summary = json.loads(tpl_json.read_text(encoding="utf-8"))
            self.assertGreater(len(summary["layout_names"]), 0)
            self.assertTrue(summary["ppt_master_import_passed"])


if __name__ == "__main__":
    unittest.main()
