#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "pymupdf>=1.24.0",
#   "python-docx>=1.1.0",
#   "python-pptx>=0.6.23",
#   "Pillow>=10.0.0",
#   "PyYAML>=6.0",
#   "XlsxWriter>=3.0.0",
#   "skia-pathops>=0.9.2",
#   "uharfbuzz>=0.50.0",
# ]
# ///
"""Unified Orchestrator, Pinned Open-Source Engine Bootstrapper & QA CLI for `paper-to-defense-ppt` (v0.2).

Standing on upstream open-source engines (pinned to verified Git commit SHAs by default):
  - `hugohe3/ppt-master` (MIT): SVG -> native DrawingML/OMML, `.pptx` template import, vector PDF figure extraction
  - `Hasasasa/claude-skill-html-to-pptx` (MIT): HTML5/CSS Flexbox & Grid -> editable `.pptx` + side-by-side audit
  - `zarazhangrui/frontend-slides` (MIT): Curated non-AI-slop editorial & academic visual style presets

Subcommands:
  1. ensure-engines       : Discover local engines or fetch pinned commit SHAs in parallel.
  2. list-presets         : Parse `frontend-slides/STYLE_PRESETS.md` into structured aesthetic presets.
  3. import-template      : Wrap `ppt-master` template importer + extract `.pptx` Master theme colors & dimensions.
  4. init-project         : Initialize a 16:9 project + generate shared `design_tokens.json` & SVG primitives.
  5. extract-pdf-manifest : Losslessly extract embedded figures + delegate vector/table extraction to `pdf_to_md.py`
                            + scan code/identifier fingerprints per page.
  6. sync-script          : Single-Source-of-Truth (SSOT) compiler — from ONE `speech_script.md`, strip stage cues
                            & Q&A to generate `notes/total.md` (or inject into `.pptx`) AND export printable `.docx`.
  7. audit-typography     : CSS `<style>` + ancestor `transform="scale(...)"` + character-weighted median legibility gate.
  8. compile-deck         : Dual-engine (`--engine svg|html`) + optional `--template <school.pptx>` + SSOT script sync
                            + parallel pre-gates + parallel post-build `visual-qa`.
  9. visual-qa            : Windows PowerPoint COM or LibreOffice+PyMuPDF rasterizer + 2x3 contact sheets + bounds check.
 10. export-script-docx   : Standalone Markdown speech script -> lectern-ready A4 `.docx` compiler.
 11. audit-consistency    : Multi-disciplinary (STEM/BioMed/Econ) LaTeX-aware & rounding-aware 4-way truth gate.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import glob
import json
import math
import os
import platform
import re
import shutil
import subprocess
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

# Verified upstream MIT open-source commits for reproducible supply-chain safety
ENGINE_SPECS: dict[str, dict[str, Any]] = {
    "ppt-master": {
        "repo": "https://github.com/hugohe3/ppt-master.git",
        "pinned_sha": "9211269e4028135b95f3c7fe0c1665b1bb688ce8",
        "license": "MIT",
        "env_var": "PPT_MASTER_DIR",
        "marker": "scripts/svg_to_pptx.py",
        "alt_marker": "skills/ppt-master/scripts/svg_to_pptx.py",
        "local_dir_names": ["ppt-master"],
        "description": "SVG -> Native DrawingML/OMML, template roundtrip & vector PDF figure extraction",
    },
    "html-to-pptx": {
        "repo": "https://github.com/Hasasasa/claude-skill-html-to-pptx.git",
        "pinned_sha": "17c1dbb76e958543dc2741a7d50ca374354f33b7",
        "license": "MIT",
        "env_var": "HTML_TO_PPTX_DIR",
        "marker": "convert.py",
        "alt_marker": "convert.py",
        "local_dir_names": ["html-to-editable-pptx", "claude-skill-html-to-pptx", "html-to-pptx"],
        "description": "HTML5 Flexbox/Grid -> Editable PPTX with Chromium/PowerPoint side-by-side audit",
    },
    "frontend-slides": {
        "repo": "https://github.com/zarazhangrui/frontend-slides.git",
        "pinned_sha": "9906a34d640d2111f724544cbc50f7f130569ae1",
        "license": "MIT",
        "env_var": "FRONTEND_SLIDES_DIR",
        "marker": "STYLE_PRESETS.md",
        "alt_marker": "STYLE_PRESETS.md",
        "local_dir_names": ["frontend-slides"],
        "description": "Curated Swiss / Editorial anti-AI-slop slide visual presets",
    },
}

ACADEMIC_PALETTES: dict[str, dict[str, str]] = {
    "academic-navy": {
        "name": "Deep Academic Navy & Sky (STEM / CS / Engineering / Medicine)",
        "canvas_bg": "#F8FAFC",
        "card_bg": "#FFFFFF",
        "card_border": "#E2E8F0",
        "primary": "#0B2545",
        "secondary": "#0284C7",
        "secondary_tint": "#E0F2FE",
        "accent": "#D97706",
        "accent_tint": "#FEF3C7",
        "body_text": "#334155",
        "footer_text": "#64748B",
    },
    "forest-amber": {
        "name": "Forest Pine & Harvest Amber (Ecology / Agriculture / Sustainability / Bio)",
        "canvas_bg": "#FAF8F4",
        "card_bg": "#FFFFFF",
        "card_border": "#E4E0D6",
        "primary": "#1B4332",
        "secondary": "#2D6A4F",
        "secondary_tint": "#E8F3EE",
        "accent": "#B45309",
        "accent_tint": "#FEF3C7",
        "body_text": "#1E293B",
        "footer_text": "#64748B",
    },
    "warm-terracotta": {
        "name": "Warm Ivory & Editorial Terracotta (Economics / Humanities / Social Science)",
        "canvas_bg": "#F9F7F2",
        "card_bg": "#FFFFFF",
        "card_border": "#DEDAD0",
        "primary": "#18181B",
        "secondary": "#991B1B",
        "secondary_tint": "#FEE2E2",
        "accent": "#166534",
        "accent_tint": "#DCFCE7",
        "body_text": "#27272A",
        "footer_text": "#71717A",
    },
}

ENGLISH_PROSE_STOPWORDS: set[str] = {
    "the", "and", "for", "with", "from", "that", "this", "are", "was", "were", "have", "has",
    "had", "not", "but", "all", "can", "will", "may", "more", "most", "other", "into", "over",
    "than", "then", "also", "both", "each", "only", "between", "through", "during", "before",
    "after", "above", "below", "under", "while", "where", "when", "which", "their", "there",
    "these", "those", "such", "using", "used", "based", "study", "paper", "results", "result",
    "table", "figure", "fig", "section", "method", "methods", "data", "analysis", "value",
    "values", "model", "models", "high", "low", "higher", "lower", "significant", "effect",
    "effects", "level", "levels", "group", "groups", "total", "mean", "average", "number",
    "across", "within", "among", "however", "therefore", "thus", "show", "shows", "shown",
    "university", "department", "school", "college", "institute", "journal", "review",
}


def _load_pymupdf():
    try:
        import pymupdf  # type: ignore

        return pymupdf
    except ImportError:
        import fitz  # type: ignore

        return fitz


def _write_json(path: str | Path, payload: dict[str, Any]) -> Path:
    out_path = Path(path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return out_path


def _default_cache_root() -> Path:
    env_cache = os.environ.get("PAPER_TO_DEFENSE_PPT_CACHE", "").strip()
    if env_cache:
        return Path(env_cache).expanduser().resolve()
    return (Path.home() / ".cache" / "paper-to-defense-ppt" / "engines").resolve()


def _resolve_engine_root(candidate: Path, spec: dict[str, Any]) -> Path | None:
    if not candidate.is_dir():
        return None
    marker = spec["marker"]
    alt_marker = spec["alt_marker"]
    if (candidate / marker).exists():
        return candidate.resolve()
    if alt_marker != marker and (candidate / alt_marker).exists():
        nested = (candidate / alt_marker).parent
        while nested != candidate and nested.name != "ppt-master":
            nested = nested.parent
        if (nested / marker).exists():
            return nested.resolve()
    return None


def _select_engine_python(engine_root: Path) -> str:
    """Prefer engine-local `.venv` or shared `.ppt-studio/.venv` if available, else current `sys.executable`."""
    candidates: list[Path] = []
    for base in (engine_root, Path.home() / ".ppt-studio"):
        if platform.system() == "Windows":
            candidates.append(base / ".venv" / "Scripts" / "python.exe")
        else:
            candidates.append(base / ".venv" / "bin" / "python")
    for c in candidates:
        if c.is_file():
            return str(c)
    return sys.executable


def _run_py_script(
    script_path: Path,
    script_args: list[str],
    cwd: Path | None = None,
    engine_root: Path | None = None,
) -> tuple[int, str, str]:
    py_bin = _select_engine_python(engine_root) if engine_root else sys.executable
    cmd = [py_bin, str(script_path), *script_args]
    proc = subprocess.run(
        cmd,
        cwd=str(cwd) if cwd else None,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    return proc.returncode, proc.stdout.strip(), proc.stderr.strip()


def discover_or_bootstrap_engine(
    engine_key: str,
    auto_install: bool = True,
    cache_root: Path | None = None,
    allow_unpinned_head: bool = False,
) -> dict[str, Any]:
    """Locate an upstream engine locally, or fetch & verify its pinned Git commit SHA."""
    if engine_key not in ENGINE_SPECS:
        raise ValueError(f"Unknown engine '{engine_key}'. Valid choices: {list(ENGINE_SPECS)}")
    spec = ENGINE_SPECS[engine_key]
    home = Path.home()
    c_root = cache_root or _default_cache_root()

    search_candidates: list[Path] = []
    env_val = os.environ.get(spec["env_var"], "").strip()
    if env_val:
        search_candidates.append(Path(env_val).expanduser())

    for dname in spec["local_dir_names"]:
        search_candidates.extend(
            [
                home / ".ppt-studio" / "engines" / dname,
                c_root / dname,
                home / ".claude" / "skills" / dname,
                home / ".agents" / "skills" / dname,
                home / ".gemini" / "config" / "skills" / dname,
            ]
        )

    for cand in search_candidates:
        resolved = _resolve_engine_root(cand, spec)
        if resolved is not None:
            return {
                "engine": engine_key,
                "status": "found_local",
                "root": str(resolved),
                "repo": spec["repo"],
                "pinned_sha": spec["pinned_sha"],
                "license": spec["license"],
            }

    if not auto_install:
        return {
            "engine": engine_key,
            "status": "missing",
            "root": "",
            "repo": spec["repo"],
            "pinned_sha": spec["pinned_sha"],
            "license": spec["license"],
        }

    if not shutil.which("git"):
        raise RuntimeError(
            f"Engine '{engine_key}' not found locally and `git` is not on PATH to fetch {spec['repo']}."
        )

    dest = c_root / spec["local_dir_names"][0]
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists():
        shutil.rmtree(dest, ignore_errors=True)
    dest.mkdir(parents=True, exist_ok=True)

    pinned_sha = spec["pinned_sha"]
    if not allow_unpinned_head and pinned_sha:
        subprocess.run(["git", "init"], cwd=str(dest), capture_output=True, text=True, check=True)
        subprocess.run(
            ["git", "remote", "add", "origin", spec["repo"]],
            cwd=str(dest),
            capture_output=True,
            text=True,
            check=True,
        )
        fetch_proc = subprocess.run(
            ["git", "fetch", "--depth", "1", "origin", pinned_sha],
            cwd=str(dest),
            capture_output=True,
            text=True,
            timeout=180,
        )
        if fetch_proc.returncode != 0:
            raise RuntimeError(
                f"Failed to fetch pinned commit {pinned_sha} from {spec['repo']}: {fetch_proc.stderr.strip()}"
            )
        subprocess.run(
            ["git", "checkout", "--detach", "FETCH_HEAD"],
            cwd=str(dest),
            capture_output=True,
            text=True,
            check=True,
        )
        head_sha = subprocess.check_output(
            ["git", "rev-parse", "HEAD"], cwd=str(dest), text=True
        ).strip()
        if head_sha != pinned_sha:
            raise RuntimeError(f"Integrity mismatch for {engine_key}: expected {pinned_sha}, got {head_sha}")
    else:
        proc = subprocess.run(
            ["git", "clone", "--depth", "1", spec["repo"], str(dest)],
            capture_output=True,
            text=True,
            timeout=180,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"Failed to clone {spec['repo']}: {proc.stderr.strip()}")
        head_sha = subprocess.check_output(
            ["git", "rev-parse", "HEAD"], cwd=str(dest), text=True
        ).strip()

    resolved = _resolve_engine_root(dest, spec)
    if resolved is None:
        raise RuntimeError(
            f"Fetched {spec['repo']} into {dest}, but expected marker '{spec['marker']}' was not found."
        )

    return {
        "engine": engine_key,
        "status": "fetched_pinned" if not allow_unpinned_head else "cloned_head",
        "checked_out_sha": head_sha,
        "root": str(resolved),
        "repo": spec["repo"],
        "pinned_sha": pinned_sha,
        "license": spec["license"],
    }


# ---------------------------------------------------------------------------
# Subcommand 1: ensure-engines
# ---------------------------------------------------------------------------
def cmd_ensure_engines(args: argparse.Namespace) -> int:
    requested = [e.strip() for e in args.engines.split(",") if e.strip()]
    if "all" in requested:
        requested = list(ENGINE_SPECS.keys())

    cache_root = Path(args.cache_dir).expanduser().resolve() if args.cache_dir else _default_cache_root()
    results: dict[str, Any] = {}
    errors: list[str] = []

    with ThreadPoolExecutor(max_workers=max(1, len(requested))) as pool:
        fut_map = {
            pool.submit(
                discover_or_bootstrap_engine,
                key,
                not args.no_install,
                cache_root,
                args.allow_latest,
            ): key
            for key in requested
        }
        for fut in as_completed(fut_map):
            key = fut_map[fut]
            try:
                info = fut.result()
                if key == "ppt-master" and info["root"]:
                    pm_root = Path(info["root"])
                    guard = pm_root / "scripts" / "attribution_guard.py"
                    if guard.is_file():
                        rc, _, err = _run_py_script(guard, [], engine_root=pm_root)
                        info["attribution_guard_passed"] = rc == 0
                        if rc != 0:
                            errors.append(f"ppt-master attribution_guard failed: {err}")
                results[key] = info
                if info["status"] == "missing":
                    errors.append(f"Engine '{key}' is missing (run without --no-install to auto-fetch pinned SHA).")
            except Exception as exc:
                errors.append(f"{key}: {exc}")
                results[key] = {"engine": key, "status": "error", "error": str(exc)}

    payload = {
        "passed": len(errors) == 0,
        "python_executable": sys.executable,
        "cache_root": str(cache_root),
        "engines": results,
        "errors": errors,
    }
    out_file = _write_json(args.output, payload)
    if errors:
        print(f"Engine check failed ({len(errors)} error(s)). Details written to: {out_file}", file=sys.stderr)
        return 1
    print(f"Success! Ready engines: {', '.join(requested)}. Manifest written to: {out_file}")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 2: list-presets (Wires `zarazhangrui/frontend-slides` + built-in palettes)
# ---------------------------------------------------------------------------
def cmd_list_presets(args: argparse.Namespace) -> int:
    presets: list[dict[str, Any]] = []
    fs_status = "skipped"
    try:
        fs_info = discover_or_bootstrap_engine("frontend-slides", auto_install=not args.no_install)
        fs_status = fs_info["status"]
        if fs_info["root"]:
            preset_md = Path(fs_info["root"]) / "STYLE_PRESETS.md"
            if preset_md.is_file():
                raw = preset_md.read_text(encoding="utf-8")
                for block in re.split(r"\n(?=##+\s+)", raw):
                    lines = block.strip().splitlines()
                    if not lines or not lines[0].startswith("#"):
                        continue
                    heading = re.sub(r"^#+\s*", "", lines[0]).strip()
                    hexes = sorted(set(re.findall(r"#[0-9A-Fa-f]{6}\b", block)))
                    if hexes:
                        presets.append(
                            {
                                "title": heading,
                                "hex_colors": hexes[:10],
                                "preview": " ".join(lines[1:4]).strip()[:240],
                            }
                        )
    except Exception as exc:
        fs_status = f"unavailable ({exc})"

    payload = {
        "frontend_slides_status": fs_status,
        "builtin_academic_palettes": ACADEMIC_PALETTES,
        "frontend_slides_presets": presets,
    }
    out_file = _write_json(args.output, payload)
    print(
        f"Success! Extracted {len(ACADEMIC_PALETTES)} built-in academic palettes and "
        f"{len(presets)} `frontend-slides` style presets to: {out_file}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 3: import-template (Wires `ppt-master` pptx_template_import.py)
# ---------------------------------------------------------------------------
def _extract_pptx_theme_summary(pptx_path: Path) -> dict[str, Any]:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    sw_in = round((prs.slide_width or 12192000) / 914400.0, 3)
    sh_in = round((prs.slide_height or 6858000) / 914400.0, 3)
    layout_names = [ly.name for ly in prs.slide_layouts]

    # Parse theme XML hex colors from slide master part
    theme_hexes: list[str] = []
    try:
        for rel in prs.slide_master.part.rels.values():
            if "theme" in rel.reltype:
                xml_bytes = rel.target_part.blob.decode("utf-8", errors="ignore")
                found = re.findall(r'val="([0-9A-Fa-f]{6})"', xml_bytes)
                for h in found:
                    hx = f"#{h.upper()}"
                    if hx not in theme_hexes:
                        theme_hexes.append(hx)
    except Exception:
        pass

    return {
        "source_template": str(pptx_path.resolve()),
        "slide_width_inches": sw_in,
        "slide_height_inches": sh_in,
        "slide_count": len(prs.slides),
        "layout_names": layout_names,
        "theme_hex_colors": theme_hexes[:12],
    }


def import_template_internal(template_pptx: Path, out_workspace: Path) -> dict[str, Any]:
    summary = _extract_pptx_theme_summary(template_pptx)
    pm_info = discover_or_bootstrap_engine("ppt-master", auto_install=True)
    pm_root = Path(pm_info["root"])
    importer = pm_root / "scripts" / "pptx_template_import.py"

    out_workspace.parent.mkdir(parents=True, exist_ok=True)
    rc, out, err = _run_py_script(
        importer,
        [str(template_pptx.resolve()), "-o", str(out_workspace.resolve()), "--inheritance-mode", "both"],
        engine_root=pm_root,
    )
    summary["ppt_master_import_passed"] = rc == 0
    summary["template_workspace"] = str(out_workspace.resolve())
    if rc != 0:
        summary["import_warning"] = err or out
    return summary


def cmd_import_template(args: argparse.Namespace) -> int:
    tpl_path = Path(args.pptx).resolve()
    if not tpl_path.is_file():
        print(f"Error: Template .pptx not found: {tpl_path}", file=sys.stderr)
        return 1
    ws_dir = (
        Path(args.workspace_dir).resolve()
        if args.workspace_dir
        else (tpl_path.parent / f"{tpl_path.stem}_template_ws").resolve()
    )
    try:
        summary = import_template_internal(tpl_path, ws_dir)
    except Exception as exc:
        print(f"Error importing template: {exc}", file=sys.stderr)
        return 1

    out_file = _write_json(args.output, summary)
    print(f"Success! Imported official .pptx template into '{ws_dir}' (summary: {out_file})")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 4: init-project (Initializes project + Shared SVG Component Primitives)
# ---------------------------------------------------------------------------
def _write_shared_primitives(project_dir: Path, palette_key: str) -> Path:
    """Write locked `design_tokens.json` and canonical `slide_skeleton.svg` for parallel subagents."""
    pal = ACADEMIC_PALETTES.get(palette_key, ACADEMIC_PALETTES["academic-navy"])
    prim_dir = project_dir / "primitives"
    prim_dir.mkdir(parents=True, exist_ok=True)

    tokens = {
        "canvas": {"width": 1280, "height": 720, "px_to_pt_factor": 0.75},
        "safe_zone": {"x_min": 56, "x_max": 1224, "y_header_bottom": 116, "y_content_top": 134, "y_footer_top": 668},
        "typography_px": {
            "cover_title": 46,
            "action_title": 34,
            "section_kicker": 17,
            "card_header": 24,
            "card_body": 19,
            "hero_metric": 38,
            "axis_badge": 17,
            "footer": 15,
        },
        "geometry": {"card_rx": 10, "card_stroke_width": 1.2, "pill_rx": 15, "accent_bar_width": 6},
        "palette_key": palette_key,
        "palette": pal,
    }
    tokens_path = prim_dir / "design_tokens.json"
    tokens_path.write_text(json.dumps(tokens, ensure_ascii=False, indent=2), encoding="utf-8")

    skeleton_svg = f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720" width="1280" height="720" lang="zh-CN" data-pptx-page-role="content" font-family="Microsoft YaHei, PingFang SC, Segoe UI, Arial, sans-serif">
  <rect id="bg" data-pptx-role="background" x="0" y="0" width="1280" height="720" fill="{pal['canvas_bg']}"/>
  <rect id="top-bar" data-pptx-role="decoration" x="0" y="0" width="1280" height="5" fill="{pal['primary']}"/>

  <g id="header" data-pptx-bounds="56 20 1168 98">
    <rect x="56" y="25" width="5" height="20" rx="2.5" fill="{pal['accent']}"/>
    <text x="70" y="42" font-size="17" font-weight="bold" fill="{pal['accent']}">01 · SECTION KICKER</text>
    <text x="56" y="92" font-size="34" font-weight="bold" fill="{pal['primary']}">Concise Assertion Stating the Primary Slide Takeaway</text>
    <line x1="56" y1="114" x2="1224" y2="114" stroke="{pal['card_border']}" stroke-width="1.5"/>
  </g>

  <g id="evidence-card-example" data-pptx-bounds="56 136 568 510">
    <rect x="56" y="136" width="568" height="240" rx="10" fill="{pal['card_bg']}" stroke="{pal['card_border']}" stroke-width="1.2"/>
    <rect x="56" y="136" width="6" height="240" rx="3" fill="{pal['secondary']}"/>
    <text x="80" y="182" font-size="24" font-weight="bold" fill="{pal['primary']}">Module Header (24px = 18pt)</text>
    <text x="80" y="222" font-size="19" fill="{pal['body_text']}">Concise 3-second visual anchor phrase (19px = 14.25pt)</text>
  </g>

  <g id="footer" data-pptx-bounds="56 668 1168 38">
    <line x1="56" y1="668" x2="1224" y2="668" stroke="{pal['card_border']}" stroke-width="1"/>
    <text x="56" y="695" font-size="15" fill="{pal['footer_text']}">Source: Ground-Truth Study Exhibit / Dataset Anchor</text>
    <text x="1224" y="695" text-anchor="end" font-size="17" font-weight="bold" fill="{pal['primary']}">01 / 14</text>
  </g>
</svg>
"""
    (prim_dir / "slide_skeleton.svg").write_text(skeleton_svg, encoding="utf-8")
    return tokens_path


def cmd_init_project(args: argparse.Namespace) -> int:
    try:
        pm_info = discover_or_bootstrap_engine("ppt-master", auto_install=True)
    except Exception as exc:
        print(f"Error bootstrapping ppt-master: {exc}", file=sys.stderr)
        return 1

    pm_root = Path(pm_info["root"])
    proj_mgr = pm_root / "scripts" / "project_manager.py"
    base_dir = Path(args.dir).resolve()
    base_dir.mkdir(parents=True, exist_ok=True)

    rc, out, err = _run_py_script(
        proj_mgr,
        ["init", args.name, "--dir", str(base_dir), "--format", args.format, "--quick-generate"],
        engine_root=pm_root,
    )
    if rc != 0:
        print(f"Error initializing project via ppt-master: {err or out}", file=sys.stderr)
        return 1

    created = sorted(
        base_dir.glob(f"{args.name}*"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    project_dir = created[0].resolve() if created else base_dir
    tokens_file = _write_shared_primitives(project_dir, args.palette)

    template_info: dict[str, Any] | None = None
    if args.template:
        tpl_path = Path(args.template).resolve()
        if not tpl_path.is_file():
            print(f"Error: Template file not found: {tpl_path}", file=sys.stderr)
            return 1
        tpl_ws = project_dir / "_imported_template_ws"
        template_info = import_template_internal(tpl_path, tpl_ws)
        apply_script = pm_root / "scripts" / "apply_template.py"
        if apply_script.is_file() and template_info.get("ppt_master_import_passed"):
            _run_py_script(
                apply_script,
                [str(project_dir), "--root", str(tpl_ws), "--skip-validation"],
                engine_root=pm_root,
            )

    payload = {
        "passed": True,
        "engine": pm_info,
        "project_dir": str(project_dir),
        "design_tokens_file": str(tokens_file),
        "palette": args.palette,
        "template_imported": template_info,
        "format": args.format,
    }
    out_file = _write_json(args.output, payload)
    print(f"Success! Initialized slide project & shared primitives at '{project_dir}' (report: {out_file})")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 5: extract-pdf-manifest (Embedded Figures + `pdf_to_md.py` + Code Identifiers)
# ---------------------------------------------------------------------------
def _parse_page_spec(spec: str, total_pages: int) -> list[int]:
    spec_clean = spec.strip().lower()
    if spec_clean == "all":
        return list(range(1, total_pages + 1))
    pages: set[int] = set()
    for part in spec_clean.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            start_s, end_s = part.split("-", 1)
            start, end = int(start_s), int(end_s)
            if start < 1 or end > total_pages or start > end:
                raise ValueError(f"Page range '{part}' out of bounds (1..{total_pages}).")
            pages.update(range(start, end + 1))
        else:
            p = int(part)
            if p < 1 or p > total_pages:
                raise ValueError(f"Page '{p}' out of bounds (1..{total_pages}).")
            pages.add(p)
    return sorted(pages)


def _extract_technical_identifiers(raw_text: str, limit: int = 30) -> list[str]:
    """Prioritize technical identifiers (snake_case, camelCase, digits, ALL_CAPS) over generic prose."""
    candidates = re.findall(r"\b[A-Za-z_][A-Za-z0-9_.-]{2,28}\b", raw_text)
    scored: list[tuple[int, int, str]] = []
    seen: set[str] = set()
    for idx, tok in enumerate(candidates):
        clean_tok = tok.strip(".-")
        low = clean_tok.lower()
        if len(clean_tok) < 3 or low in ENGLISH_PROSE_STOPWORDS or low in seen:
            continue
        seen.add(low)
        score = 0
        if "_" in clean_tok:
            score += 4
        if re.search(r"[a-z][A-Z]", clean_tok):
            score += 3
        if re.search(r"\d", clean_tok):
            score += 3
        if clean_tok.isupper() and len(clean_tok) <= 10:
            score += 2
        scored.append((-score, idx, clean_tok))

    scored.sort()
    return [item[2] for item in scored[:limit]]


def cmd_extract_pdf_manifest(args: argparse.Namespace) -> int:
    pdf_path = Path(args.pdf).resolve()
    if not pdf_path.is_file():
        print(f"Error: PDF file not found: {pdf_path}", file=sys.stderr)
        return 1

    pymupdf = _load_pymupdf()
    out_dir = Path(args.out_dir).resolve()
    pages_dir = out_dir / "pages"
    figs_dir = out_dir / "embedded_figures"
    pages_dir.mkdir(parents=True, exist_ok=True)
    figs_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(str(pdf_path))
    try:
        pages = _parse_page_spec(args.pages, len(doc))
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    records: list[dict[str, Any]] = []
    extracted_figures: list[dict[str, Any]] = []
    seen_xrefs: set[int] = set()
    zoom = args.dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)

    for pno in pages:
        page = doc[pno - 1]
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_name = f"{pdf_path.stem}_p{pno:03d}.png"
        img_path = pages_dir / img_name
        pix.save(str(img_path))

        # Losslessly extract embedded raster figures >= min_figure_px
        page_figs: list[str] = []
        for img_idx, img_info in enumerate(page.get_images(full=True), start=1):
            xref = img_info[0]
            if xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)
            try:
                base_img = doc.extract_image(xref)
                w, h = int(base_img.get("width", 0)), int(base_img.get("height", 0))
                if w < args.min_figure_px or h < args.min_figure_px:
                    continue
                ext = base_img.get("ext", "png")
                fig_file = figs_dir / f"{pdf_path.stem}_p{pno:03d}_fig{img_idx:02d}.{ext}"
                fig_file.write_bytes(base_img["image"])
                page_figs.append(str(fig_file))
                extracted_figures.append(
                    {"page": pno, "path": str(fig_file), "width": w, "height": h, "ext": ext}
                )
            except Exception:
                pass

        raw_text = page.get_text("text") or ""
        clean_text = re.sub(r"\s+", " ", raw_text).strip()
        identifiers = _extract_technical_identifiers(raw_text)

        records.append(
            {
                "page_number": pno,
                "rendered_page": str(img_path),
                "extracted_figures": page_figs,
                "width_px": pix.width,
                "height_px": pix.height,
                "char_count": len(clean_text),
                "top_identifiers": identifiers,
                "text_preview": clean_text[:600],
            }
        )

    doc.close()

    # Optional: Stand on `ppt-master`'s `pdf_to_md.py --render-vector-figures` for vector plots & Markdown tables
    structured_md_path = ""
    if args.extract_tables_and_vectors:
        try:
            pm_info = discover_or_bootstrap_engine("ppt-master", auto_install=False)
            if pm_info["root"]:
                pm_root = Path(pm_info["root"])
                pdf2md = pm_root / "scripts" / "source_to_md" / "pdf_to_md.py"
                if pdf2md.is_file():
                    md_out = out_dir / f"{pdf_path.stem}_structured.md"
                    rc, _, _ = _run_py_script(
                        pdf2md,
                        [
                            str(pdf_path),
                            "-o",
                            str(md_out),
                            "--images",
                            "filtered",
                            "--render-vector-figures",
                            "--vector-figure-dpi",
                            str(args.dpi),
                        ],
                        engine_root=pm_root,
                    )
                    if rc == 0 and md_out.is_file():
                        structured_md_path = str(md_out)
        except Exception:
            pass

    manifest = {
        "source_pdf": str(pdf_path),
        "dpi": args.dpi,
        "extracted_page_count": len(records),
        "lossless_embedded_figure_count": len(extracted_figures),
        "structured_markdown_with_tables_and_vectors": structured_md_path,
        "embedded_figures": extracted_figures,
        "pages": records,
    }
    out_file = _write_json(args.output, manifest)
    print(
        f"Success! Rendered {len(records)} page(s), extracted {len(extracted_figures)} lossless figure(s), "
        f"wrote manifest: {out_file}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 6 & 10: SSOT Speech Script Parser, PPT Notes Sync & DOCX Compiler
# ---------------------------------------------------------------------------
def parse_ssot_speech_script(md_path: Path, svg_dir: Path | None = None) -> list[dict[str, str]]:
    """Extract clean teleprompter speaker notes per slide from a single master `speech_script.md`."""
    lines = md_path.read_text(encoding="utf-8").splitlines()
    svg_stems: list[str] = []
    if svg_dir and svg_dir.is_dir():
        svg_stems = [Path(p).stem for p in sorted(glob.glob(str(svg_dir / "*.svg")))]

    slides_notes: list[dict[str, str]] = []
    cur_slide_idx: int | None = None
    cur_explicit_stem: str = ""
    cur_title: str = ""
    cur_lines: list[str] = []
    in_qa_section = False

    def flush_slide() -> None:
        nonlocal cur_slide_idx, cur_explicit_stem, cur_title, cur_lines
        if cur_slide_idx is None:
            return
        stem = cur_explicit_stem
        if not stem and svg_stems and 1 <= cur_slide_idx <= len(svg_stems):
            stem = svg_stems[cur_slide_idx - 1]
        elif not stem:
            stem = f"{cur_slide_idx:02d}_slide"
        clean_note = "\n".join(ln for ln in cur_lines if ln.strip()).strip()
        slides_notes.append(
            {
                "slide_number": str(cur_slide_idx),
                "stem": stem,
                "heading": cur_title,
                "clean_note": clean_note,
            }
        )
        cur_slide_idx = None
        cur_explicit_stem = ""
        cur_title = ""
        cur_lines = []

    for raw in lines:
        s = raw.strip()
        if re.match(r"^##\s+.*(Q&A|质询|追问|问答)", s, flags=re.IGNORECASE):
            flush_slide()
            in_qa_section = True
            continue
        if in_qa_section:
            continue

        # Match slide headings like `### P01 | Cover`, `## Slide 02: ...`, `### 备询页 P15 | ...`
        m_slide = re.match(
            r"^#{2,3}\s+(?:备询页\s*|Appendix\s*|Backup\s*)?(?:P|Slide\s*)(\d{1,2})\b(.*)$",
            s,
            flags=re.IGNORECASE,
        )
        if m_slide:
            flush_slide()
            cur_slide_idx = int(m_slide.group(1))
            tail = m_slide.group(2)
            m_comment = re.search(r"<!--\s*slide:\s*([A-Za-z0-9_.-]+)\s*-->", tail)
            if m_comment:
                cur_explicit_stem = Path(m_comment.group(1)).stem
                tail = re.sub(r"<!--.*?-->", "", tail)
            cur_title = tail.lstrip("｜|:-— ").strip()
            continue

        if cur_slide_idx is None:
            continue
        if s.startswith(">"):
            s = re.sub(r"^>+\s*", "", s).strip()
        if not s or s == "---":
            continue

        stripped_bold = re.sub(r"^\*\*(.*)\*\*$", r"\1", s).strip()
        if re.match(r"^(\[[^\]]+\]|【[^】]+】)$", stripped_bold):
            continue

        # Strip inline stage cues `[...]` / `【...】` and Markdown bold `**`
        clean_line = re.sub(r"(\[[^\]]{2,80}\]|【[^】]{2,80}】)", "", s)
        clean_line = re.sub(r"\*\*(.*?)\*\*", r"\1", clean_line).strip()
        if clean_line:
            cur_lines.append(clean_line)

    flush_slide()
    return slides_notes


def write_ppt_master_notes_from_ssot(slides_notes: list[dict[str, str]], project_dir: Path) -> Path:
    notes_dir = project_dir / "notes"
    notes_dir.mkdir(parents=True, exist_ok=True)
    blocks: list[str] = []
    for item in slides_notes:
        blocks.append(f"# {item['stem']}\n\n{item['clean_note']}\n")
        (notes_dir / f"{item['stem']}.md").write_text(item["clean_note"] + "\n", encoding="utf-8")
    total_md = notes_dir / "total.md"
    total_md.write_text("\n---\n\n".join(blocks), encoding="utf-8")
    return total_md


def inject_notes_into_pptx(pptx_path: Path, slides_notes: list[dict[str, str]]) -> int:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    note_by_num = {int(item["slide_number"]): item["clean_note"] for item in slides_notes}
    injected = 0
    for idx, slide in enumerate(prs.slides, start=1):
        if idx in note_by_num and note_by_num[idx]:
            notes_slide = slide.notes_slide
            if notes_slide.notes_text_frame is not None:
                notes_slide.notes_text_frame.text = note_by_num[idx]
                injected += 1
    prs.save(str(pptx_path))
    return injected


def _set_east_asia_font(run: Any, font_name: str) -> None:
    from docx.oxml.ns import qn  # type: ignore

    run.font.name = font_name
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.get_or_add_rFonts()
    r_fonts.set(qn("w:eastAsia"), font_name)


def _append_formatted_runs(
    para: Any,
    text: str,
    base_pt: float,
    color_rgb: tuple[int, int, int],
    font_name: str,
    italic: bool = False,
) -> None:
    from docx.shared import Pt, RGBColor  # type: ignore

    tokens = re.split(r"(\*\*.*?\*\*|\[[^\]]{2,80}\]|【[^】]{2,80}】)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            inner = tok[2:-2]
            if (inner.startswith("【") and inner.endswith("】")) or (inner.startswith("[") and inner.endswith("]")):
                run = para.add_run(inner)
                run.bold = True
                run.italic = True
                run.font.size = Pt(max(base_pt - 1.5, 10.0))
                run.font.color.rgb = RGBColor(140, 88, 21)
                _set_east_asia_font(run, font_name)
            else:
                run = para.add_run(inner)
                run.bold = True
                run.italic = italic
                run.font.size = Pt(base_pt)
                run.font.color.rgb = RGBColor(*color_rgb)
                _set_east_asia_font(run, font_name)
        elif (tok.startswith("[") and tok.endswith("]")) or (tok.startswith("【") and tok.endswith("】")):
            run = para.add_run(tok)
            run.bold = False
            run.italic = True
            run.font.size = Pt(max(base_pt - 1.5, 10.0))
            run.font.color.rgb = RGBColor(140, 88, 21)
            _set_east_asia_font(run, font_name)
        else:
            run = para.add_run(tok)
            run.italic = italic
            run.font.size = Pt(base_pt)
            run.font.color.rgb = RGBColor(*color_rgb)
            _set_east_asia_font(run, font_name)


def run_export_script_docx_internal(
    in_path: Path,
    out_docx: Path,
    font_name: str = "Microsoft YaHei",
    cpm: float = 195.0,
    wpm: float = 130.0,
) -> dict[str, Any]:
    import docx  # type: ignore
    from docx.enum.text import WD_ALIGN_PARAGRAPH  # type: ignore
    from docx.shared import Cm, Pt, RGBColor  # type: ignore

    lines = in_path.read_text(encoding="utf-8").splitlines()
    doc = docx.Document()

    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.2)
        section.right_margin = Cm(2.2)

    h2_count = 0
    spoken_cjk = 0
    spoken_en_words = 0
    table_buffer: list[list[str]] = []

    def flush_table() -> None:
        nonlocal table_buffer
        if not table_buffer:
            return
        rows = [r for r in table_buffer if not all(re.match(r"^:?-{2,}:?$", c) for c in r)]
        table_buffer = []
        if not rows:
            return
        ncols = max(len(r) for r in rows)
        tbl = doc.add_table(rows=len(rows), cols=ncols)
        tbl.style = "Table Grid"
        for r_idx, row_vals in enumerate(rows):
            for c_idx in range(ncols):
                val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                cell_p = tbl.cell(r_idx, c_idx).paragraphs[0]
                cell_p.paragraph_format.space_before = Pt(2)
                cell_p.paragraph_format.space_after = Pt(2)
                clean_val = re.sub(r"\*\*(.*?)\*\*", r"\1", val)
                run = cell_p.add_run(clean_val)
                run.bold = r_idx == 0
                run.font.size = Pt(10.5)
                run.font.color.rgb = RGBColor(15, 23, 42) if r_idx == 0 else RGBColor(51, 65, 85)
                _set_east_asia_font(run, font_name)

    for raw in lines:
        s = raw.strip()
        s = re.sub(r"<!--.*?-->", "", s).strip()
        if s.startswith("|") and s.endswith("|"):
            cells = [c.strip() for c in s.strip("|").split("|")]
            table_buffer.append(cells)
            continue
        flush_table()

        if s.startswith(">"):
            s = re.sub(r"^>+\s*", "", s).strip()
        if not s or s == "---":
            continue

        stripped_cue = re.sub(r"^\*\*(.*)\*\*$", r"\1", s).strip()
        is_pure_cue = bool(re.match(r"^(\[[^\]]+\]|【[^】]+】)$", stripped_cue))

        if s.startswith("# "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(10)
            run = p.add_run(s[2:].strip())
            run.bold = True
            run.font.size = Pt(17)
            run.font.color.rgb = RGBColor(15, 23, 42)
            _set_east_asia_font(run, font_name)
        elif s.startswith("## "):
            h2_count += 1
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            run = p.add_run(s[3:].strip())
            run.bold = True
            run.font.size = Pt(13.5)
            run.font.color.rgb = RGBColor(15, 23, 42)
            _set_east_asia_font(run, font_name)
        elif s.startswith("### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            run = p.add_run(s[4:].strip())
            run.bold = True
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(140, 88, 21)
            _set_east_asia_font(run, font_name)
        elif is_pure_cue:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            _append_formatted_runs(p, s, 10.5, (140, 88, 21), font_name, italic=True)
        elif re.match(r"^([-*]|\d+\.)\s+", s):
            body = re.sub(r"^([-*]|\d+\.)\s+", "• ", s)
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.5)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.4
            _append_formatted_runs(p, body, 11.5, (30, 41, 59), font_name)
            clean_body = re.sub(r"(\[[^\]]*\]|【[^】]*】)", "", body)
            spoken_cjk += len(re.findall(r"[\u4e00-\u9fff]", clean_body))
            spoken_en_words += len(re.findall(r"\b[A-Za-z0-9'-]+\b", clean_body))
        else:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.line_spacing = 1.5
            _append_formatted_runs(p, s, 12.0, (24, 24, 27), font_name)
            clean_s = re.sub(r"(\[[^\]]*\]|【[^】]*】)", "", s)
            spoken_cjk += len(re.findall(r"[\u4e00-\u9fff]", clean_s))
            spoken_en_words += len(re.findall(r"\b[A-Za-z0-9'-]+\b", clean_s))

    flush_table()
    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_docx))

    est_minutes = round((spoken_cjk / float(cpm)) + (spoken_en_words / float(wpm)), 2)
    return {
        "input_markdown": str(in_path.resolve()),
        "output_docx": str(out_docx.resolve()),
        "section_h2_count": h2_count,
        "total_cjk_chars_excl_cues": spoken_cjk,
        "total_english_words_excl_cues": spoken_en_words,
        "cpm_rate": cpm,
        "wpm_rate": wpm,
        "estimated_total_minutes": est_minutes,
    }


def cmd_sync_script(args: argparse.Namespace) -> int:
    md_path = Path(args.input).resolve()
    if not md_path.is_file():
        print(f"Error: SSOT speech script not found: {md_path}", file=sys.stderr)
        return 1

    proj_dir = Path(args.project_dir).resolve() if args.project_dir else None
    svg_dir = (proj_dir / "svg_output") if proj_dir and (proj_dir / "svg_output").is_dir() else None
    slides_notes = parse_ssot_speech_script(md_path, svg_dir=svg_dir)

    total_md_written = ""
    if proj_dir:
        total_md = write_ppt_master_notes_from_ssot(slides_notes, proj_dir)
        total_md_written = str(total_md)

    pptx_injected = 0
    if args.pptx:
        pptx_p = Path(args.pptx).resolve()
        if pptx_p.is_file():
            pptx_injected = inject_notes_into_pptx(pptx_p, slides_notes)

    docx_info: dict[str, Any] | None = None
    if args.output_docx:
        docx_info = run_export_script_docx_internal(
            in_path=md_path,
            out_docx=Path(args.output_docx),
            font_name=args.font,
            cpm=args.cpm,
            wpm=args.wpm,
        )

    payload = {
        "ssot_markdown": str(md_path),
        "parsed_slide_notes_count": len(slides_notes),
        "ppt_master_notes_total_md": total_md_written,
        "pptx_slides_injected": pptx_injected,
        "docx_export": docx_info,
    }
    rep = _write_json(args.report, payload)
    print(
        f"Success! Synced {len(slides_notes)} slide note(s) from single source '{md_path.name}' "
        f"(report: {rep})"
    )
    return 0


def cmd_export_script_docx(args: argparse.Namespace) -> int:
    in_path = Path(args.input)
    if not in_path.is_file():
        print(f"Error: Input Markdown script not found: {in_path}", file=sys.stderr)
        return 1
    report_payload = run_export_script_docx_internal(
        in_path=in_path,
        out_docx=Path(args.output),
        font_name=args.font,
        cpm=args.cpm,
        wpm=args.wpm,
    )
    report_file = _write_json(args.report, report_payload)
    print(f"Success! Exported printable script DOCX to '{args.output}' (report: {report_file})")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 7: audit-typography (CSS `<style>` + `transform="scale"` + Char-Weighted Median)
# ---------------------------------------------------------------------------
def _parse_svg_css_font_sizes(root: ET.Element) -> dict[str, float]:
    """Extract `.class` and `tag` font-size rules from `<style>` blocks inside an SVG."""
    css_sizes: dict[str, float] = {}
    for elem in root.iter():
        if elem.tag.split("}")[-1] == "style" and elem.text:
            for rule in re.finditer(r"([^{}]+)\{([^{}]+)\}", elem.text):
                selectors_raw, body = rule.group(1), rule.group(2)
                m_fs = re.search(r"font-size\s*:\s*([0-9.]+)\s*(px|pt)?", body)
                if not m_fs:
                    continue
                val = float(m_fs.group(1))
                if m_fs.group(2) == "pt":
                    val = val / 0.75
                for sel in selectors_raw.split(","):
                    sel_clean = sel.strip()
                    if sel_clean:
                        css_sizes[sel_clean] = val
    return css_sizes


def _parse_transform_scale(transform_attr: str) -> float:
    """Compute multiplicative geometric scale factor from SVG `scale(...)` and `matrix(...)`."""
    if not transform_attr:
        return 1.0
    scale = 1.0
    for m in re.finditer(r"scale\(\s*([+-]?[0-9.]+)(?:[\s,]+([+-]?[0-9.]+))?\s*\)", transform_attr):
        sx = abs(float(m.group(1)))
        sy = abs(float(m.group(2))) if m.group(2) is not None else sx
        scale *= math.sqrt(sx * sy)
    for m in re.finditer(
        r"matrix\(\s*([+-]?[0-9.]+)[\s,]+([+-]?[0-9.]+)[\s,]+([+-]?[0-9.]+)[\s,]+([+-]?[0-9.]+)",
        transform_attr,
    ):
        a, b, c, d = float(m.group(1)), float(m.group(2)), float(m.group(3)), float(m.group(4))
        sx = math.hypot(a, b)
        sy = math.hypot(c, d)
        if sx > 0 and sy > 0:
            scale *= math.sqrt(sx * sy)
    return scale


def _extract_font_px(
    elem: ET.Element,
    css_sizes: dict[str, float],
    inherited_px: float | None = None,
) -> float | None:
    # Priority: inline style > presentation attribute > CSS #id > CSS .class > CSS tag > inherited
    style = elem.attrib.get("style", "")
    if "font-size" in style:
        m = re.search(r"font-size\s*:\s*([0-9.]+)\s*(px|pt)?", style)
        if m:
            val = float(m.group(1))
            return (val / 0.75) if m.group(2) == "pt" else val

    fs = elem.attrib.get("font-size")
    if fs:
        m = re.search(r"([0-9.]+)\s*(px|pt)?", fs)
        if m:
            val = float(m.group(1))
            return (val / 0.75) if m.group(2) == "pt" else val

    el_id = elem.attrib.get("id", "").strip()
    if el_id and f"#{el_id}" in css_sizes:
        return css_sizes[f"#{el_id}"]

    classes = elem.attrib.get("class", "").split()
    for cls in classes:
        if f".{cls}" in css_sizes:
            return css_sizes[f".{cls}"]

    tag = elem.tag.split("}")[-1]
    if tag in css_sizes:
        return css_sizes[tag]

    return inherited_px


def _is_sub_or_superscript(elem: ET.Element) -> bool:
    if elem.attrib.get("baseline-shift"):
        return True
    dy = elem.attrib.get("dy", "").strip()
    if dy and dy not in ("0", "0px") and "x" not in elem.attrib:
        return True
    return False


def _weighted_median(pairs: list[tuple[float, int]]) -> float:
    """Compute character-count-weighted median font size so long tiny paragraphs cannot hide behind short pills."""
    filtered = [(val, max(1, w)) for val, w in pairs if w > 0]
    if not filtered:
        return 0.0
    filtered.sort(key=lambda x: x[0])
    total_w = sum(w for _, w in filtered)
    half = total_w / 2.0
    cum = 0
    for val, w in filtered:
        cum += w
        if cum >= half:
            return round(val, 2)
    return round(filtered[-1][0], 2)


def run_typography_audit_internal(
    svg_dir: Path,
    min_body_px: float = 18.0,
    min_footer_px: float = 14.0,
    max_chars: int = 380,
) -> dict[str, Any]:
    svg_files = sorted(glob.glob(str(svg_dir / "*.svg")))
    if not svg_files:
        raise FileNotFoundError(f"No .svg files found in {svg_dir}")

    slide_reports: list[dict[str, Any]] = []
    total_violations = 0

    for svg_file in svg_files:
        p = Path(svg_file)
        root = ET.parse(p).getroot()
        css_sizes = _parse_svg_css_font_sizes(root)
        root_fs = _extract_font_px(root, css_sizes, 16.0)
        root_scale = _parse_transform_scale(root.attrib.get("transform", ""))

        weighted_sizes: list[tuple[float, int]] = []
        cjk_chars = 0
        ascii_words = 0
        violations: list[dict[str, Any]] = []

        def walk(node: ET.Element, parent_fs: float | None, parent_scale: float, is_root: bool = False) -> None:
            nonlocal cjk_chars, ascii_words
            cur_fs = _extract_font_px(node, css_sizes, parent_fs)
            cur_scale = parent_scale if is_root else parent_scale * _parse_transform_scale(node.attrib.get("transform", ""))
            eff_fs = round(cur_fs * cur_scale, 2) if cur_fs is not None else None
            tag = node.tag.split("}")[-1]

            if tag in ("text", "tspan"):
                own_text = (node.text or "").strip()
                if own_text:
                    cjk_chars += len(re.findall(r"[\u4e00-\u9fff]", own_text))
                    ascii_words += len(re.findall(r"[A-Za-z0-9_.-]+", own_text))

                for child in node:
                    tail = (child.tail or "").strip()
                    if tail:
                        cjk_chars += len(re.findall(r"[\u4e00-\u9fff]", tail))
                        ascii_words += len(re.findall(r"[A-Za-z0-9_.-]+", tail))

                # Measure effective character weight on leaf segments
                visible_own = re.sub(r"\s+", "", own_text)
                if visible_own and eff_fs is not None and not (tag == "tspan" and _is_sub_or_superscript(node)):
                    weighted_sizes.append((eff_fs, len(visible_own)))
                    if eff_fs < min_footer_px:
                        violations.append(
                            {
                                "type": "below_absolute_floor",
                                "element": tag,
                                "effective_font_px": eff_fs,
                                "ppt_pt": round(eff_fs * 0.75, 2),
                                "min_required_px": min_footer_px,
                                "snippet": own_text[:45],
                            }
                        )
                elif tag == "text" and not visible_own:
                    # `<text>` whose text lives entirely inside child `<tspan>`s: check if any child lacks own font-size
                    full_str = "".join(node.itertext()).strip()
                    if full_str and eff_fs is not None and len(node) == 0:
                        weighted_sizes.append((eff_fs, len(re.sub(r"\s+", "", full_str))))

            for child in node:
                walk(child, cur_fs, cur_scale, False)

        walk(root, root_fs, root_scale, True)

        raw_vals = [v for v, _ in weighted_sizes]
        min_px = min(raw_vals) if raw_vals else 0.0
        max_px = max(raw_vals) if raw_vals else 0.0
        char_weighted_median_px = _weighted_median(weighted_sizes)
        page_role = root.attrib.get("data-pptx-page-role", "").lower()
        is_backup = any(k in p.stem.lower() for k in ("backup", "appendix")) or page_role in ("appendix", "backup")
        effective_body_floor = max(min_footer_px, min_body_px - 1.0) if is_backup else min_body_px

        if weighted_sizes and char_weighted_median_px < effective_body_floor:
            violations.append(
                {
                    "type": "char_weighted_median_too_small",
                    "char_weighted_median_px": char_weighted_median_px,
                    "median_ppt_pt": round(char_weighted_median_px * 0.75, 2),
                    "min_body_px": effective_body_floor,
                    "is_backup_slide": is_backup,
                }
            )

        if cjk_chars > max_chars:
            violations.append(
                {
                    "type": "slide_cjk_density_exceeded",
                    "cjk_chars": cjk_chars,
                    "max_chars": max_chars,
                }
            )

        total_violations += len(violations)
        slide_reports.append(
            {
                "slide": p.name,
                "passed": len(violations) == 0,
                "measured_segment_count": len(weighted_sizes),
                "min_effective_px": min_px,
                "min_ppt_pt": round(min_px * 0.75, 2),
                "char_weighted_median_px": char_weighted_median_px,
                "char_weighted_median_ppt_pt": round(char_weighted_median_px * 0.75, 2),
                "max_effective_px": max_px,
                "max_ppt_pt": round(max_px * 0.75, 2),
                "cjk_chars": cjk_chars,
                "ascii_words": ascii_words,
                "violations": violations,
            }
        )

    return {
        "passed": total_violations == 0,
        "svg_dir": str(svg_dir.resolve()),
        "slide_count": len(slide_reports),
        "thresholds": {
            "min_body_px_char_weighted": min_body_px,
            "min_footer_px_absolute": min_footer_px,
            "max_cjk_chars": max_chars,
            "px_to_pt_factor": 0.75,
        },
        "total_violations": total_violations,
        "slides": slide_reports,
    }


def cmd_audit_typography(args: argparse.Namespace) -> int:
    try:
        summary = run_typography_audit_internal(
            Path(args.svg_dir),
            min_body_px=args.min_body_px,
            min_footer_px=args.min_footer_px,
            max_chars=args.max_chars,
        )
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    out_file = _write_json(args.output, summary)
    if summary["passed"]:
        print(f"Success! All {summary['slide_count']} SVG slide(s) passed char-weighted typography audit. Report: {out_file}")
        return 0
    print(
        f"Audit failed: {summary['total_violations']} typography violation(s) across {summary['slide_count']} slide(s). See: {out_file}",
        file=sys.stderr,
    )
    return 1


# ---------------------------------------------------------------------------
# Subcommand 9: visual-qa
# ---------------------------------------------------------------------------
def _export_slides_via_powerpoint_com(pptx_path: Path, slides_dir: Path, width: int, height: int) -> list[Path]:
    import pythoncom  # type: ignore
    import win32com.client  # type: ignore

    slides_dir.mkdir(parents=True, exist_ok=True)
    pythoncom.CoInitialize()
    try:
        app = win32com.client.GetActiveObject("PowerPoint.Application")
        owns_app = False
    except Exception:
        app = win32com.client.Dispatch("PowerPoint.Application")
        owns_app = True

    exported: list[Path] = []
    try:
        pres = app.Presentations.Open(str(pptx_path.resolve()), True, False, False)
        try:
            for idx, slide in enumerate(pres.Slides, start=1):
                out_png = slides_dir / f"slide_{idx:02d}.png"
                slide.Export(str(out_png.resolve()), "PNG", width, height)
                exported.append(out_png)
        finally:
            pres.Close()
    finally:
        if owns_app:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
    return exported


def _export_slides_via_libreoffice(pptx_path: Path, slides_dir: Path, width: int) -> list[Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError(
            "Neither Windows PowerPoint COM nor LibreOffice (`soffice`) is available for slide rasterization."
        )
    slides_dir.mkdir(parents=True, exist_ok=True)
    proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(slides_dir), str(pptx_path.resolve())],
        capture_output=True,
        text=True,
        timeout=180,
    )
    pdf_out = slides_dir / f"{pptx_path.stem}.pdf"
    if proc.returncode != 0 or not pdf_out.is_file():
        raise RuntimeError(f"LibreOffice PDF conversion failed: {proc.stderr.strip()}")

    pymupdf = _load_pymupdf()
    doc = pymupdf.open(str(pdf_out))
    exported: list[Path] = []
    for idx, page in enumerate(doc, start=1):
        zoom = width / max(page.rect.width, 1.0)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
        out_png = slides_dir / f"slide_{idx:02d}.png"
        pix.save(str(out_png))
        exported.append(out_png)
    doc.close()
    return exported


def _inspect_pptx_structure(pptx_path: Path) -> dict[str, Any]:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    sw = prs.slide_width or 12192000
    sh = prs.slide_height or 6858000
    tol_x = int(sw * 0.03)
    tol_y = int(sh * 0.03)

    slides_report: list[dict[str, Any]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        text_boxes = 0
        total_chars = 0
        warnings: list[str] = []
        for shape in slide.shapes:
            left = getattr(shape, "left", 0) or 0
            top = getattr(shape, "top", 0) or 0
            w = getattr(shape, "width", 0) or 0
            h = getattr(shape, "height", 0) or 0
            if left < -tol_x or top < -tol_y or (left + w) > (sw + tol_x) or (top + h) > (sh + tol_y):
                warnings.append(
                    f"Shape '{shape.name}' bounds exceed canvas: "
                    f"left={left/sw:.2f}W, top={top/sh:.2f}H, right={(left+w)/sw:.2f}W, bottom={(top+h)/sh:.2f}H"
                )
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                text_boxes += 1
                total_chars += len(shape.text_frame.text.strip())
        slides_report.append(
            {
                "slide": idx,
                "shapes_total": len(slide.shapes),
                "editable_text_shapes": text_boxes,
                "char_count": total_chars,
                "warnings": warnings,
            }
        )
    return {
        "file": str(pptx_path.resolve()),
        "slide_count": len(prs.slides),
        "slide_width_emu": int(sw),
        "slide_height_emu": int(sh),
        "slides": slides_report,
    }


def _build_contact_sheets(png_paths: list[Path], out_dir: Path, cols: int = 2, rows_per_sheet: int = 3) -> list[Path]:
    from PIL import Image, ImageDraw, ImageFont  # type: ignore

    if not png_paths:
        return []
    thumb_w, thumb_h = 960, 540
    pad = 24
    header_h = 36
    per_sheet = cols * rows_per_sheet
    sheets: list[Path] = []

    font = ImageFont.load_default()
    for font_cand in (
        "C:/Windows/Fonts/msyhbd.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    ):
        if Path(font_cand).is_file():
            try:
                font = ImageFont.truetype(font_cand, 20)
                break
            except Exception:
                pass

    for s_idx in range(math.ceil(len(png_paths) / per_sheet)):
        batch = png_paths[s_idx * per_sheet : (s_idx + 1) * per_sheet]
        actual_rows = math.ceil(len(batch) / cols)
        canvas_w = pad + cols * (thumb_w + pad)
        canvas_h = pad + actual_rows * (thumb_h + header_h + pad)
        canvas = Image.new("RGB", (canvas_w, canvas_h), (241, 245, 249))
        draw = ImageDraw.Draw(canvas)

        for i, p in enumerate(batch):
            global_num = s_idx * per_sheet + i + 1
            r, c = divmod(i, cols)
            x = pad + c * (thumb_w + pad)
            y = pad + r * (thumb_h + header_h + pad)
            draw.text((x + 4, y + 4), f"Slide {global_num:02d} — {p.name}", fill=(15, 23, 42), font=font)
            im = Image.open(p).convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
            canvas.paste(im, (x, y + header_h))
            draw.rectangle([x - 1, y + header_h - 1, x + thumb_w, y + header_h + thumb_h], outline=(148, 163, 184), width=2)

        sheet_path = out_dir / f"contact_sheet_{s_idx + 1:02d}.png"
        canvas.save(sheet_path)
        sheets.append(sheet_path)
    return sheets


def run_visual_qa_internal(
    pptx_path: Path,
    out_dir: Path,
    width: int = 1920,
    height: int = 1080,
    cols: int = 2,
    structure_only: bool = False,
) -> dict[str, Any]:
    slides_dir = out_dir / "slides"
    out_dir.mkdir(parents=True, exist_ok=True)
    report = _inspect_pptx_structure(pptx_path)

    renderer_used = "structure_only"
    pngs: list[Path] = []
    if not structure_only:
        if platform.system() == "Windows":
            try:
                pngs = _export_slides_via_powerpoint_com(pptx_path, slides_dir, width, height)
                renderer_used = "windows_powerpoint_com"
            except Exception:
                pngs = _export_slides_via_libreoffice(pptx_path, slides_dir, width)
                renderer_used = "libreoffice_pymupdf"
        else:
            pngs = _export_slides_via_libreoffice(pptx_path, slides_dir, width)
            renderer_used = "libreoffice_pymupdf"

    sheets = _build_contact_sheets(pngs, out_dir, cols=cols) if pngs else []
    total_warn = sum(len(sl["warnings"]) for sl in report["slides"])
    report["renderer"] = renderer_used
    report["structural_warning_count"] = total_warn
    report["rendered_slides"] = [str(p) for p in pngs]
    report["contact_sheets"] = [str(s) for s in sheets]
    report["passed"] = total_warn == 0
    return report


def cmd_visual_qa(args: argparse.Namespace) -> int:
    pptx_path = Path(args.pptx).resolve()
    if not pptx_path.is_file():
        print(f"Error: PPTX file not found: {pptx_path}", file=sys.stderr)
        return 1
    out_dir = Path(args.out_dir).resolve() if args.out_dir else (pptx_path.parent / f"{pptx_path.stem}_qa").resolve()
    try:
        report = run_visual_qa_internal(
            pptx_path,
            out_dir,
            width=args.width,
            height=args.height,
            cols=args.cols,
            structure_only=args.structure_only,
        )
    except Exception as exc:
        print(f"Visual QA failed: {exc}", file=sys.stderr)
        return 1

    out_file = _write_json(args.output or (out_dir / "qa_report.json"), report)
    if not report["passed"]:
        print(
            f"Visual QA completed with {report['structural_warning_count']} structural warning(s). See: {out_file}",
            file=sys.stderr,
        )
        return 1
    print(
        f"Success! Inspected {report['slide_count']} slide(s) via {report['renderer']} "
        f"({len(report['contact_sheets'])} contact sheet(s)). Report: {out_file}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 8: compile-deck (Dual Engine `svg`|`html` + SSOT Script + `--template`)
# ---------------------------------------------------------------------------
def cmd_compile_deck(args: argparse.Namespace) -> int:
    out_pptx = Path(args.output).resolve()
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    slides_notes: list[dict[str, str]] = []

    if args.engine == "html":
        if not args.html_input:
            print("Error: `--html-input <deck.html>` is required when `--engine html` is selected.", file=sys.stderr)
            return 1
        html_path = Path(args.html_input).resolve()
        if not html_path.is_file():
            print(f"Error: HTML input not found: {html_path}", file=sys.stderr)
            return 1

        try:
            ht_info = discover_or_bootstrap_engine("html-to-pptx", auto_install=True)
        except Exception as exc:
            print(f"Error bootstrapping html-to-pptx: {exc}", file=sys.stderr)
            return 1

        ht_root = Path(ht_info["root"])
        conv_py = ht_root / "convert.py"
        conv_args = [str(html_path), "--out", str(out_pptx), "--no-embed-fonts"]
        if not args.visual_qa:
            conv_args.append("--no-visual-audit")
        rc, out, err = _run_py_script(conv_py, conv_args, engine_root=ht_root)
        if rc != 0 or not out_pptx.is_file():
            print(f"Error converting HTML via html-to-pptx: {err or out}", file=sys.stderr)
            return 1

        if args.script_md and Path(args.script_md).is_file():
            slides_notes = parse_ssot_speech_script(Path(args.script_md))
            inject_notes_into_pptx(out_pptx, slides_notes)

        docx_res = None
        if args.script_md and args.script_docx and Path(args.script_md).is_file():
            docx_res = run_export_script_docx_internal(Path(args.script_md), Path(args.script_docx))

        payload = {
            "passed": True,
            "engine_mode": "html",
            "engine": ht_info,
            "output_pptx": str(out_pptx),
            "ssot_notes_injected": len(slides_notes),
            "script_docx": docx_res,
        }
        rep = _write_json(args.report, payload)
        print(f"Success! Compiled HTML deck via `html-to-pptx` -> '{out_pptx}'. Report: {rep}")
        return 0

    # Default `--engine svg` (`hugohe3/ppt-master`)
    if not args.project_dir:
        print("Error: `--project-dir` is required when `--engine svg` is selected.", file=sys.stderr)
        return 1
    project_dir = Path(args.project_dir).resolve()
    svg_dir = project_dir / "svg_output"
    if not svg_dir.is_dir():
        print(f"Error: Expected SVG directory not found: {svg_dir}", file=sys.stderr)
        return 1

    try:
        pm_info = discover_or_bootstrap_engine("ppt-master", auto_install=True)
    except Exception as exc:
        print(f"Error bootstrapping ppt-master: {exc}", file=sys.stderr)
        return 1

    pm_root = Path(pm_info["root"])
    pm_scripts = pm_root / "scripts"

    # Optional official university `.pptx` template import & inheritance
    template_summary: dict[str, Any] | None = None
    has_template = bool(args.template) or (project_dir / "templates").is_dir()
    if args.template:
        tpl_file = Path(args.template).resolve()
        if not tpl_file.is_file():
            print(f"Error: Template .pptx not found: {tpl_file}", file=sys.stderr)
            return 1
        tpl_ws = project_dir / "_imported_template_ws"
        template_summary = import_template_internal(tpl_file, tpl_ws)
        if (pm_scripts / "apply_template.py").is_file() and template_summary.get("ppt_master_import_passed"):
            _run_py_script(
                pm_scripts / "apply_template.py",
                [str(project_dir), "--root", str(tpl_ws), "--skip-validation"],
                engine_root=pm_root,
            )

    # SSOT Speech Script Sync: derive `notes/total.md` & per-slide `.md` automatically from `speech_script.md`
    if args.script_md and Path(args.script_md).is_file():
        slides_notes = parse_ssot_speech_script(Path(args.script_md), svg_dir=svg_dir)
        if slides_notes:
            write_ppt_master_notes_from_ssot(slides_notes, project_dir)

    notes_total = project_dir / "notes" / "total.md"
    has_notes = notes_total.is_file()
    if has_notes and not slides_notes and (pm_scripts / "total_md_split.py").is_file():
        rc, out, err = _run_py_script(pm_scripts / "total_md_split.py", [str(project_dir)], engine_root=pm_root)
        if rc != 0:
            print(f"Error splitting notes/total.md: {err or out}", file=sys.stderr)
            return 1

    if (pm_scripts / "compact_svg_styles.py").is_file():
        _run_py_script(pm_scripts / "compact_svg_styles.py", [str(svg_dir), "--inplace"], engine_root=pm_root)

    # Parallel pre-gates: `ppt-master` SVG geometry checker + our char-weighted typography gate
    with ThreadPoolExecutor(max_workers=2) as pool:
        fut_geom = pool.submit(
            _run_py_script,
            pm_scripts / "svg_quality_checker.py",
            [str(project_dir), "--quick-generate", "--canonical-authoring", "--stage", "final", "--json"],
            None,
            pm_root,
        )
        fut_typo = pool.submit(
            run_typography_audit_internal,
            svg_dir,
            args.min_body_px,
            args.min_footer_px,
            args.max_chars,
        )
        geom_rc, geom_out, geom_err = fut_geom.result()
        typo_summary = fut_typo.result()

    if geom_rc != 0 or not typo_summary["passed"]:
        fail_payload = {
            "passed": False,
            "stage": "pre_compile_gates",
            "svg_quality_checker_rc": geom_rc,
            "svg_quality_checker_stdout": geom_out,
            "svg_quality_checker_stderr": geom_err,
            "typography_audit": typo_summary,
        }
        rep = _write_json(args.report, fail_payload)
        print(f"Pre-compile quality gates failed. Details written to: {rep}", file=sys.stderr)
        return 1

    # Native compilation via `svg_to_pptx.py`
    compile_args = [str(project_dir), "--quick-generate", "--native-charts-and-tables", "-o", str(out_pptx)]
    if has_template and (project_dir / "templates").is_dir():
        compile_args.extend(["--pptx-structure", "template"])
    if has_notes:
        compile_args.append("--with-notes")

    c_rc, c_out, c_err = _run_py_script(pm_scripts / "svg_to_pptx.py", compile_args, engine_root=pm_root)
    if c_rc != 0 or not out_pptx.is_file():
        print(f"Error compiling PPTX via svg_to_pptx.py: {c_err or c_out}", file=sys.stderr)
        return 1

    # Fallback direct notes injection if SSOT notes were parsed by slide number
    if slides_notes:
        inject_notes_into_pptx(out_pptx, slides_notes)

    # Parallel post-tasks (`visual-qa` + `export-script-docx`)
    post_results: dict[str, Any] = {}
    post_errors: list[str] = []
    with ThreadPoolExecutor(max_workers=2) as pool:
        futures: dict[Any, str] = {}
        if args.visual_qa or args.structure_qa_only:
            qa_dir = (out_pptx.parent / f"{out_pptx.stem}_qa").resolve()
            futures[
                pool.submit(
                    run_visual_qa_internal,
                    out_pptx,
                    qa_dir,
                    1920,
                    1080,
                    2,
                    args.structure_qa_only,
                )
            ] = "visual_qa"
        if args.script_md and args.script_docx and Path(args.script_md).is_file():
            futures[
                pool.submit(run_export_script_docx_internal, Path(args.script_md), Path(args.script_docx))
            ] = "script_docx"

        for fut in as_completed(futures):
            label = futures[fut]
            try:
                res = fut.result()
                post_results[label] = res
                if label == "visual_qa" and not res.get("passed", True):
                    post_errors.append(f"Visual QA reported {res['structural_warning_count']} warning(s).")
            except Exception as exc:
                post_errors.append(f"{label}: {exc}")
                post_results[label] = {"error": str(exc)}

    final_payload = {
        "passed": len(post_errors) == 0,
        "engine_mode": "svg",
        "engine": pm_info,
        "template_applied": template_summary,
        "output_pptx": str(out_pptx),
        "notes_embedded": has_notes or bool(slides_notes),
        "ssot_slide_notes_synced": len(slides_notes),
        "typography_audit_passed": typo_summary["passed"],
        "slide_count": typo_summary["slide_count"],
        "post_tasks": post_results,
        "errors": post_errors,
    }
    rep = _write_json(args.report, final_payload)
    if post_errors:
        print(f"Compiled PPTX, but post-task reported issues: {post_errors}. Report: {rep}", file=sys.stderr)
        return 1
    print(f"Success! Compiled native editable PPTX '{out_pptx}' ({typo_summary['slide_count']} slides). Report: {rep}")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 11: audit-consistency (LaTeX `\input`, Rounding Equivalence & Blocking Anchor Check)
# ---------------------------------------------------------------------------
def _read_tex_recursive(tex_path: Path, visited: set[Path] | None = None) -> str:
    if visited is None:
        visited = set()
    resolved = tex_path.resolve()
    if resolved in visited or not resolved.is_file():
        return ""
    visited.add(resolved)
    raw = resolved.read_text(encoding="utf-8", errors="ignore")
    # Strip LaTeX comments
    raw = re.sub(r"(?<!\\)%.*", "", raw)

    def _expand(match: re.Match[str]) -> str:
        sub_rel = match.group(1).strip()
        cand = (resolved.parent / sub_rel).with_suffix(".tex") if not sub_rel.endswith(".tex") else (resolved.parent / sub_rel)
        return "\n" + _read_tex_recursive(cand, visited) + "\n"

    expanded = re.sub(r"\\(?:input|include)\{([^}]+)\}", _expand, raw)
    # Normalize LaTeX thousand separators like `1{,}240` or `1\,240` -> `1,240`
    expanded = re.sub(r"(\d)\{,\}(\d{3})", r"\1,\2", expanded)
    expanded = re.sub(r"(\d)\\[,;](\d{3})", r"\1,\2", expanded)
    return expanded


def _read_doc_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".tex":
        return _read_tex_recursive(path)
    if ext == ".docx":
        import docx  # type: ignore

        d = docx.Document(str(path))
        chunks = [p.text for p in d.paragraphs if p.text.strip()]
        for t in d.tables:
            for row in t.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        chunks.append(cell.text.strip())
        return "\n".join(chunks)
    if ext == ".pdf":
        pymupdf = _load_pymupdf()
        doc = pymupdf.open(str(path))
        chunks = [page.get_text("text") for page in doc]
        doc.close()
        return "\n".join(chunks)
    return path.read_text(encoding="utf-8")


def _read_pptx_carriers(pptx_path: Path) -> tuple[dict[str, str], dict[str, str]]:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    slides_map: dict[str, str] = {}
    notes_map: dict[str, str] = {}
    for idx, slide in enumerate(prs.slides, start=1):
        key = f"slide_{idx:02d}"
        s_chunks: list[str] = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                txt = shape.text_frame.text.strip()
                if txt:
                    s_chunks.append(txt)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        txt = cell.text.strip()
                        if txt:
                            s_chunks.append(txt)
        slides_map[key] = "\n".join(s_chunks)

        n_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            n_txt = slide.notes_slide.notes_text_frame.text.strip()
        notes_map[key] = n_txt
    return slides_map, notes_map


def _build_numeric_equivalence_set(gt_text: str) -> tuple[set[str], list[float]]:
    """Build exact string set + numeric float list supporting rounding & decimal<->percentage equivalence."""
    normalized = re.sub(r"(\d),(?=\d{3}\b)", r"\1", gt_text)
    raw_nums = re.findall(r"\b\d+(?:\.\d+)?\b", normalized)
    exact_set: set[str] = set(raw_nums)
    floats: list[float] = []
    for tok in raw_nums:
        try:
            v = float(tok)
            floats.append(v)
            # Register standard 1..3 decimal roundings and percentage equivalents (e.g. 0.0843 -> 8.43, 8.4, 0.084)
            for dec in (1, 2, 3, 4):
                exact_set.add(f"{v:.{dec}f}")
                if 0 < v < 1:
                    exact_set.add(f"{v * 100:.{dec}f}")
                    exact_set.add(str(round(v * 100, dec)))
        except ValueError:
            pass
    return exact_set, floats


def _number_matches_gt(num_str: str, is_percent: bool, gt_exact: set[str], gt_floats: list[float]) -> bool:
    clean = num_str.replace(",", "")
    if clean in gt_exact:
        return True
    try:
        val = float(clean)
    except ValueError:
        return False
    # Check tolerance for spoken/table rounding (half-unit in last decimal place)
    decimals = len(clean.split(".")[1]) if "." in clean else 0
    tol = 0.51 * (10 ** (-decimals)) if decimals > 0 else 0.0
    candidates = [val, val / 100.0] if is_percent else [val, val * 100.0]
    for cand in candidates:
        for gv in gt_floats:
            if abs(cand - gv) <= (tol if cand == val else tol / 100.0):
                return True
    return False


def cmd_audit_consistency(args: argparse.Namespace) -> int:
    gt_path = Path(args.ground_truth).resolve()
    if not gt_path.is_file():
        print(f"Error: Ground-truth file not found: {gt_path}", file=sys.stderr)
        return 1

    gt_text = _read_doc_text(gt_path)
    carriers: dict[str, dict[str, str]] = {"ground_truth": {gt_path.name: gt_text}}

    if args.svg_dir:
        svg_dir = Path(args.svg_dir)
        svg_map: dict[str, str] = {}
        for f in sorted(glob.glob(str(svg_dir / "*.svg"))):
            p = Path(f)
            root = ET.parse(p).getroot()
            svg_map[p.name] = " ".join(t.strip() for t in root.itertext() if t.strip())
        carriers["svg_slides"] = svg_map

    if args.pptx:
        pptx_path = Path(args.pptx)
        if not pptx_path.is_file():
            print(f"Error: PPTX file not found: {pptx_path}", file=sys.stderr)
            return 1
        s_map, n_map = _read_pptx_carriers(pptx_path)
        carriers["pptx_slides"] = s_map
        carriers["pptx_notes"] = n_map

    if args.script_docx:
        sc_path = Path(args.script_docx)
        if not sc_path.is_file():
            print(f"Error: Script file not found: {sc_path}", file=sys.stderr)
            return 1
        carriers["speech_script"] = {sc_path.name: _read_doc_text(sc_path)}

    forbid_terms = [t.strip() for t in (args.forbid or "").split(",") if t.strip()]
    require_terms = [t.strip() for t in (args.require or "").split(",") if t.strip()]

    forbidden_hits: list[dict[str, Any]] = []
    for term in forbid_terms:
        for c_name, units in carriers.items():
            for u_name, txt in units.items():
                if term in txt:
                    forbidden_hits.append({"term": term, "carrier": c_name, "unit": u_name})

    presentation_blob = "\n".join(
        txt for c_name, units in carriers.items() if c_name != "ground_truth" for txt in units.values()
    )
    missing_required = [term for term in require_terms if term not in presentation_blob]

    gt_exact, gt_floats = _build_numeric_equivalence_set(gt_text)

    # Cross-disciplinary labeled metric & sample anchors: CS/ML, BioMed, Engineering, Quantitative Social Science
    anchor_pattern = re.compile(
        r"\b(N|n|mAP|F1|BLEU|ROUGE|NDCG|AUROC|AUC|Acc|Accuracy|HR|OR|RR|RMSE|MAE)\s*(?:=|≈|:)\s*([0-9,]+(?:\.[0-9]+)?)\s*(%)?",
        flags=re.IGNORECASE,
    )
    verified_anchors: list[str] = []
    mismatched_anchors: list[dict[str, str]] = []
    seen_anchors: set[tuple[str, str, str]] = set()

    for m in anchor_pattern.finditer(presentation_blob):
        metric, val_str, pct = m.group(1), m.group(2), m.group(3) or ""
        key = (metric.upper(), val_str, pct)
        if key in seen_anchors:
            continue
        seen_anchors.add(key)
        if _number_matches_gt(val_str, bool(pct), gt_exact, gt_floats):
            verified_anchors.append(f"{metric}={val_str}{pct}")
        else:
            mismatched_anchors.append({"metric": metric, "value": f"{val_str}{pct}"})

    pres_decimals = sorted(set(re.findall(r"\b\d+\.\d{3,4}\b", presentation_blob)))
    unmatched_decimals = [
        d for d in pres_decimals if not _number_matches_gt(d, False, gt_exact, gt_floats)
    ]

    anchor_gate_ok = len(mismatched_anchors) == 0 or args.allow_external_benchmarks
    passed = (len(forbidden_hits) == 0) and (len(missing_required) == 0) and anchor_gate_ok

    report = {
        "passed": passed,
        "ground_truth": str(gt_path),
        "carriers_checked": {k: len(v) for k, v in carriers.items()},
        "forbidden_terms_checked": forbid_terms,
        "forbidden_hits": forbidden_hits,
        "required_terms_checked": require_terms,
        "missing_required_terms": missing_required,
        "verified_metric_and_sample_anchors": verified_anchors,
        "mismatched_metric_or_sample_anchors": mismatched_anchors,
        "unmatched_high_precision_decimals_advisory": unmatched_decimals,
    }
    out_file = _write_json(args.output, report)
    if passed:
        print(
            f"Success! 4-way consistency audit passed ({len(verified_anchors)} metric/sample anchor(s) verified, "
            f"0 mismatches). Report: {out_file}"
        )
        return 0
    print(
        f"Consistency audit FAILED: forbidden={len(forbidden_hits)}, missing={missing_required}, "
        f"mismatched_anchors={mismatched_anchors}. See: {out_file}",
        file=sys.stderr,
    )
    return 1


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="defense_deck_toolkit",
        description="Unified Orchestrator, Pinned Open-Source Engine Bootstrapper & QA CLI for paper-to-defense-ppt.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_eng = sub.add_parser("ensure-engines", help="Discover local engines or fetch pinned upstream commit SHAs.")
    p_eng.add_argument(
        "--engines",
        default="ppt-master",
        help="Comma-separated engines ('ppt-master,html-to-pptx,frontend-slides' or 'all').",
    )
    p_eng.add_argument("--cache-dir", default="", help="Optional cache directory for fetched engines.")
    p_eng.add_argument("--no-install", action="store_true", help="Check local discovery only; do not fetch.")
    p_eng.add_argument("--allow-latest", action="store_true", help="Allow floating HEAD instead of pinned commit SHA.")
    p_eng.add_argument("--output", required=True, help="Path to output JSON engine manifest.")
    p_eng.set_defaults(func=cmd_ensure_engines)

    p_pre = sub.add_parser("list-presets", help="Extract curated academic palettes & frontend-slides style presets.")
    p_pre.add_argument("--no-install", action="store_true", help="Do not auto-fetch frontend-slides if missing.")
    p_pre.add_argument("--output", required=True, help="Output JSON preset catalog path.")
    p_pre.set_defaults(func=cmd_list_presets)

    p_tpl = sub.add_parser("import-template", help="Import an official institutional .pptx template & theme colors.")
    p_tpl.add_argument("--pptx", required=True, help="Path to official institutional .pptx template.")
    p_tpl.add_argument("--workspace-dir", default="", help="Output directory for imported template workspace.")
    p_tpl.add_argument("--output", required=True, help="Output JSON template summary path.")
    p_tpl.set_defaults(func=cmd_import_template)

    p_init = sub.add_parser("init-project", help="Initialize a 16:9 project + shared SVG primitives & design tokens.")
    p_init.add_argument("--name", required=True, help="Project folder base name.")
    p_init.add_argument("--dir", required=True, help="Parent directory for the slide project.")
    p_init.add_argument("--format", default="ppt169", help="Slide format (default: ppt169).")
    p_init.add_argument(
        "--palette",
        choices=list(ACADEMIC_PALETTES.keys()),
        default="academic-navy",
        help="Locked palette written to primitives/design_tokens.json.",
    )
    p_init.add_argument("--template", default="", help="Optional institutional .pptx template to import & apply.")
    p_init.add_argument("--output", required=True, help="Path to output JSON init report.")
    p_init.set_defaults(func=cmd_init_project)

    p_pdf = sub.add_parser("extract-pdf-manifest", help="Extract lossless figures + vector/tables + code identifiers.")
    p_pdf.add_argument("--pdf", required=True, help="Path to input PDF.")
    p_pdf.add_argument("--pages", required=True, help="1-based page spec, e.g. '1-3,12-15' or 'all'.")
    p_pdf.add_argument("--dpi", type=int, default=220, help="Render DPI (default: 220).")
    p_pdf.add_argument("--min-figure-px", type=int, default=120, help="Min width/height px for embedded figure extraction.")
    p_pdf.add_argument(
        "--extract-tables-and-vectors",
        action="store_true",
        help="Also run ppt-master's pdf_to_md.py --render-vector-figures to extract vector plots & Markdown tables.",
    )
    p_pdf.add_argument("--out-dir", required=True, help="Directory to save rendered pages & extracted figures.")
    p_pdf.add_argument("--output", required=True, help="Path to output JSON manifest.")
    p_pdf.set_defaults(func=cmd_extract_pdf_manifest)

    p_sync = sub.add_parser("sync-script", help="Derive PPT speaker notes & printable .docx from one SSOT speech_script.md.")
    p_sync.add_argument("--input", required=True, help="Single-source-of-truth Markdown speech script.")
    p_sync.add_argument("--project-dir", default="", help="Optional ppt-master project dir to write notes/total.md.")
    p_sync.add_argument("--pptx", default="", help="Optional .pptx file to inject clean speaker notes directly.")
    p_sync.add_argument("--output-docx", default="", help="Optional output path for printable .docx script.")
    p_sync.add_argument("--font", default="Microsoft YaHei", help="Primary DOCX font family.")
    p_sync.add_argument("--cpm", type=float, default=195.0, help="Net Chinese chars per minute.")
    p_sync.add_argument("--wpm", type=float, default=130.0, help="Net English words per minute.")
    p_sync.add_argument("--report", required=True, help="Output JSON sync report.")
    p_sync.set_defaults(func=cmd_sync_script)

    p_typo = sub.add_parser("audit-typography", help="Audit CSS/transform-aware char-weighted SVG font sizes.")
    p_typo.add_argument("--svg-dir", required=True, help="Directory containing 1280x720 SVGs.")
    p_typo.add_argument("--min-body-px", type=float, default=18.0, help="Min char-weighted median px per slide.")
    p_typo.add_argument("--min-footer-px", type=float, default=14.0, help="Hard floor px for any text segment.")
    p_typo.add_argument("--max-chars", type=int, default=380, help="Max CJK characters per slide.")
    p_typo.add_argument("--output", required=True, help="Path to output JSON typography audit report.")
    p_typo.set_defaults(func=cmd_audit_typography)

    p_comp = sub.add_parser("compile-deck", help="Compile SVG (`ppt-master`) or HTML (`html-to-pptx`) + SSOT notes + QA.")
    p_comp.add_argument("--engine", choices=["svg", "html"], default="svg", help="Compilation backend ('svg' or 'html').")
    p_comp.add_argument("--project-dir", default="", help="ppt-master project directory (for --engine svg).")
    p_comp.add_argument("--html-input", default="", help="Input .html slide deck (for --engine html).")
    p_comp.add_argument("--template", default="", help="Optional institutional .pptx template (for --engine svg).")
    p_comp.add_argument("--output", required=True, help="Output .pptx file path.")
    p_comp.add_argument("--report", required=True, help="Output JSON compilation & QA summary.")
    p_comp.add_argument("--min-body-px", type=float, default=18.0, help="Min char-weighted median px per slide.")
    p_comp.add_argument("--min-footer-px", type=float, default=14.0, help="Hard floor px for any text segment.")
    p_comp.add_argument("--max-chars", type=int, default=380, help="Max CJK characters per slide.")
    p_comp.add_argument("--visual-qa", action="store_true", help="Run full raster visual QA & contact sheets.")
    p_comp.add_argument("--structure-qa-only", action="store_true", help="Run structural bounds QA without COM/LibreOffice.")
    p_comp.add_argument("--script-md", default="", help="SSOT Markdown speech script (auto-syncs PPT notes!).")
    p_comp.add_argument("--script-docx", default="", help="Optional output .docx path for lectern script.")
    p_comp.set_defaults(func=cmd_compile_deck)

    p_vqa = sub.add_parser("visual-qa", help="Render PPTX slides + contact sheets + structural bounds report.")
    p_vqa.add_argument("--pptx", required=True, help="Input .pptx file.")
    p_vqa.add_argument("--out-dir", default="", help="Output QA directory (default: <deck>_qa).")
    p_vqa.add_argument("--width", type=int, default=1920, help="Rendered PNG width.")
    p_vqa.add_argument("--height", type=int, default=1080, help="Rendered PNG height.")
    p_vqa.add_argument("--cols", type=int, default=2, help="Columns per contact sheet.")
    p_vqa.add_argument("--structure-only", action="store_true", help="Inspect EMU bounds without rasterizing.")
    p_vqa.add_argument("--output", default="", help="Optional explicit path for qa_report.json.")
    p_vqa.set_defaults(func=cmd_visual_qa)

    p_docx = sub.add_parser("export-script-docx", help="Convert Markdown speech script into printable .docx.")
    p_docx.add_argument("--input", required=True, help="Input Markdown verbatim speech script.")
    p_docx.add_argument("--output", required=True, help="Output .docx file path.")
    p_docx.add_argument("--report", required=True, help="Output JSON export summary path.")
    p_docx.add_argument("--font", default="Microsoft YaHei", help="Primary document font family.")
    p_docx.add_argument("--cpm", type=float, default=195.0, help="Net Chinese chars per minute.")
    p_docx.add_argument("--wpm", type=float, default=130.0, help="Net English words per minute.")
    p_docx.set_defaults(func=cmd_export_script_docx)

    p_cons = sub.add_parser("audit-consistency", help="Audit terminology & multi-disciplinary metric anchors across 4 carriers.")
    p_cons.add_argument("--ground-truth", required=True, help="Master .docx, .pdf, .tex, or .md ground-truth file.")
    p_cons.add_argument("--svg-dir", default="", help="Optional SVG directory.")
    p_cons.add_argument("--pptx", default="", help="Optional compiled .pptx deck.")
    p_cons.add_argument("--script-docx", default="", help="Optional .docx or .md speech script.")
    p_cons.add_argument("--forbid", default="", help="Comma-separated project-specific forbidden terms.")
    p_cons.add_argument("--require", default="", help="Comma-separated project-specific required terms.")
    p_cons.add_argument(
        "--allow-external-benchmarks",
        action="store_true",
        help="Do not fail exit code if deck cites external benchmark numbers absent from ground truth.",
    )
    p_cons.add_argument("--output", required=True, help="Path to output JSON consistency report.")
    p_cons.set_defaults(func=cmd_audit_consistency)

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
