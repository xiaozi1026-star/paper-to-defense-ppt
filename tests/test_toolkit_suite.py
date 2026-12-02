#!/usr/bin/env python3
"""Unit test suite for `defense_deck_toolkit.py`."""

from __future__ import annotations

import json
import os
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


class TestDefenseDeckToolkit(unittest.TestCase):
    def test_01_ensure_engines_env_override(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            fake_pm = Path(tmp) / "fake_ppt_master"
            (fake_pm / "scripts").mkdir(parents=True)
            (fake_pm / "scripts" / "svg_to_pptx.py").write_text("# stub\n", encoding="utf-8")
            out_json = Path(tmp) / "engines.json"

            proc = _run_cli(
                ["ensure-engines", "--engines", "ppt-master", "--no-install", "--output", str(out_json)],
                env_extra={"PPT_MASTER_DIR": str(fake_pm)},
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            data = json.loads(out_json.read_text(encoding="utf-8"))
            self.assertTrue(data["passed"])
            self.assertEqual(data["engines"]["ppt-master"]["status"], "found_local")

    def test_02_typography_gate_blocks_squinty_fonts_and_passes_valid(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            svg_dir = Path(tmp) / "svg_output"
            svg_dir.mkdir()

            bad_svg = svg_dir / "01_squinty.svg"
            bad_svg.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                '<text x="60" y="90" font-size="34">核心结论断言标题</text>'
                '<text x="60" y="200" font-size="11">这里写了11px小字转成PPT只有8.25pt完全看不清</text>'
                "</svg>",
                encoding="utf-8",
            )
            out_bad = Path(tmp) / "bad_typo.json"
            proc_bad = _run_cli(
                [
                    "audit-typography",
                    "--svg-dir",
                    str(svg_dir),
                    "--min-body-px",
                    "18",
                    "--min-footer-px",
                    "14",
                    "--max-chars",
                    "380",
                    "--output",
                    str(out_bad),
                ]
            )
            self.assertEqual(proc_bad.returncode, 1)
            rep_bad = json.loads(out_bad.read_text(encoding="utf-8"))
            self.assertFalse(rep_bad["passed"])
            self.assertGreaterEqual(rep_bad["total_violations"], 1)

            bad_svg.unlink()
            good_svg = svg_dir / "01_clean.svg"
            good_svg.write_text(
                '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">'
                '<text x="60" y="90" font-size="34">工具变量识别确认处理效应在1%水平显著</text>'
                '<text x="60" y="210" font-size="24">模块一：双工具变量一阶段检验</text>'
                '<text x="60" y="260" font-size="19">一阶段 F = 42.8 · 排除弱工具变量偏误</text>'
                '<text x="60" y="692" font-size="15">Source: Main Empirical Sample, N = 1,240</text>'
                "</svg>",
                encoding="utf-8",
            )
            out_good = Path(tmp) / "good_typo.json"
            proc_good = _run_cli(
                [
                    "audit-typography",
                    "--svg-dir",
                    str(svg_dir),
                    "--min-body-px",
                    "18",
                    "--min-footer-px",
                    "14",
                    "--max-chars",
                    "380",
                    "--output",
                    str(out_good),
                ]
            )
            self.assertEqual(proc_good.returncode, 0, msg=proc_good.stderr)
            rep_good = json.loads(out_good.read_text(encoding="utf-8"))
            self.assertTrue(rep_good["passed"])

    def test_03_export_script_docx_and_4way_consistency(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            gt_md = Path(tmp) / "master_paper.md"
            gt_md.write_text(
                "本研究基于 N = 1,240 份微观样本，采用留一法工具变量回归，核心系数为 0.084（p < 0.01）。"
                "前期基础数据由课题组共同采集，实证建模与初稿由第一作者独立完成；论文在国际学术年会分论坛作口头报告。",
                encoding="utf-8",
            )

            script_md = Path(tmp) / "speech.md"
            script_md.write_text(
                "# 答辩逐字稿\n\n"
                "## 一、正片讲稿\n\n"
                "### P01｜核心结论（40秒）\n"
                "> **【手势指向屏幕右侧回归表，语速沉稳】**\n"
                "> 各位老师好，基于 **N = 1,240** 份样本，核心估计系数为 **0.084**。前期基础数据由课题组共同采集，建模由我独立完成，并在国际学术年会分论坛汇报。\n",
                encoding="utf-8",
            )
            out_docx = Path(tmp) / "speech.docx"
            exp_rep = Path(tmp) / "export_rep.json"

            proc_exp = _run_cli(
                [
                    "export-script-docx",
                    "--input",
                    str(script_md),
                    "--output",
                    str(out_docx),
                    "--report",
                    str(exp_rep),
                ]
            )
            self.assertEqual(proc_exp.returncode, 0, msg=proc_exp.stderr)
            self.assertTrue(out_docx.is_file())
            exp_data = json.loads(exp_rep.read_text(encoding="utf-8"))
            self.assertGreater(exp_data["total_cjk_chars_excl_cues"], 30)

            cons_rep = Path(tmp) / "cons.json"
            proc_cons = _run_cli(
                [
                    "audit-consistency",
                    "--ground-truth",
                    str(gt_md),
                    "--script-docx",
                    str(out_docx),
                    "--forbid",
                    "未核实夸大词",
                    "--require",
                    "国际学术年会,独立完成",
                    "--output",
                    str(cons_rep),
                ]
            )
            self.assertEqual(proc_cons.returncode, 0, msg=proc_cons.stderr)
            cons_data = json.loads(cons_rep.read_text(encoding="utf-8"))
            self.assertTrue(cons_data["passed"])
            self.assertEqual(cons_data["sample_sizes_not_in_ground_truth_note"], [])


if __name__ == "__main__":
    unittest.main()
