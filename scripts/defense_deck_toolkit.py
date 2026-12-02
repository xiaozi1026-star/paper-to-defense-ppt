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
"""Unified Orchestrator, Pinned Open-Source Engine Bootstrapper & QA CLI for `paper-to-defense-ppt` (v1.1.0).

Standing on upstream open-source giants (pinned to verified Git commit SHAs by default):
  - `hugohe3/ppt-master` (MIT): SVG -> native DrawingML/OMML, `.pptx` template import, vector PDF/table extraction
  - `Hasasasa/claude-skill-html-to-pptx` (MIT): HTML5/CSS Flexbox & Grid -> editable `.pptx` + side-by-side audit
  - `zarazhangrui/frontend-slides` (MIT): Curated non-AI-slop editorial & academic visual style presets
  - `PyMuPDF` (`cluster_drawings` + XObject extraction): Native LaTeX vector plot & lossless raster figure extractor

Subcommands:
  1. ensure-engines       : Discover local engines (verifying real Git HEAD) or fetch pinned commit SHAs in parallel.
  2. list-presets         : Parse `frontend-slides/STYLE_PRESETS.md` into structured aesthetic presets.
  3. import-template      : Wrap `ppt-master` template importer + compute Master safe-zone & theme colors.
  4. init-project         : Initialize a 16:9 project + generate shared `design_tokens.json` & adaptive
                            (opaque or transparent template-safe) `slide_skeleton.svg`.
  5. extract-pdf-manifest : Extract BOTH lossless raster XObjects AND LaTeX vector figures (`cluster_drawings`)
                            + optional `pdf_to_md.py` Markdown tables + technical identifier fingerprints.
  6. sync-script          : Single-Source-of-Truth (SSOT) compiler — derive clean PPT speaker notes & `.docx` script.
  7. audit-typography     : Descendant CSS (`style`) + `transform="scale"` + XML `tail` + char-weighted median gate
                            (supports both `1280x720` SVG directories and `1920x1080` HTML slide decks).
  8. compile-deck         : Dual-engine (`--engine svg|html`) with full pre/post gate parity, `--template` inheritance,
                            SSOT script sync, and parallel `visual-qa`.
  9. visual-qa            : Windows PowerPoint COM or LibreOffice+PyMuPDF rasterizer + 2x3 contact sheets + bounds check.
 10. export-script-docx   : Standalone Markdown speech script -> lectern-ready A4 `.docx` compiler.
 11. audit-consistency    : Directional-percentage, LaTeX-aware, 2D table-cell & row-attribution truth gate.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import glob
from html.parser import HTMLParser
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

ENGINE_SPECS: dict[str, dict[str, Any]] = {
    "ppt-master": {
        "repo": "https://github.com/hugohe3/ppt-master.git",
        "pinned_sha": "9211269e4028135b95f3c7fe0c1665b1bb688ce8",
        "license": "MIT",
        "env_var": "PPT_MASTER_DIR",
        "marker": "scripts/svg_to_pptx.py",
        "alt_marker": "skills/ppt-master/scripts/svg_to_pptx.py",
        "local_dir_names": ["ppt-master"],
        "required_imports": ["pptx", "yaml", "xlsxwriter"],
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
        "required_imports": ["playwright", "lxml", "fontTools", "pptx"],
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
        "required_imports": [],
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


def _inspect_local_git_sha(directory: Path) -> str | None:
    """Return actual `git rev-parse HEAD` if `directory` (or an ancestor) is a Git repository, else None."""
    if not shutil.which("git"):
        return None
    cur = directory.resolve()
    for parent in [cur, *cur.parents]:
        if (parent / ".git").exists():
            proc = subprocess.run(
                ["git", "-C", str(parent), "rev-parse", "HEAD"],
                capture_output=True,
                text=True,
            )
            if proc.returncode == 0:
                return proc.stdout.strip()
            break
    return None


def _python_has_imports(py_bin: str, modules: list[str]) -> bool:
    if not modules:
        return True
    stmt = "; ".join(f"import {m}" for m in modules)
    proc = subprocess.run([py_bin, "-c", stmt], capture_output=True, text=True)
    return proc.returncode == 0


def _build_engine_cmd(
    script_path: Path,
    script_args: list[str],
    engine_root: Path | None = None,
    required_imports: list[str] | None = None,
) -> list[str]:
    """Select an interpreter capable of running `script_path`, falling back to `uv run --with-requirements`."""
    reqs = required_imports or []
    candidates: list[str] = []
    if engine_root:
        for base in (engine_root, Path.home() / ".ppt-studio"):
            venv_py = (
                base / ".venv" / "Scripts" / "python.exe"
                if platform.system() == "Windows"
                else base / ".venv" / "bin" / "python"
            )
            if venv_py.is_file():
                candidates.append(str(venv_py))
    candidates.append(sys.executable)

    for py_bin in candidates:
        if _python_has_imports(py_bin, reqs):
            return [py_bin, str(script_path), *script_args]

    # Stand on `uv` if installed and engine provides `requirements.txt`
    uv_bin = shutil.which("uv")
    req_txt = (engine_root / "requirements.txt") if engine_root else None
    if uv_bin and req_txt and req_txt.is_file():
        return [uv_bin, "run", "--with-requirements", str(req_txt), "python", str(script_path), *script_args]

    return [candidates[0], str(script_path), *script_args]


def _run_py_script(
    script_path: Path,
    script_args: list[str],
    cwd: Path | None = None,
    engine_root: Path | None = None,
    required_imports: list[str] | None = None,
) -> tuple[int, str, str]:
    cmd = _build_engine_cmd(script_path, script_args, engine_root=engine_root, required_imports=required_imports)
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
    """Locate an upstream engine locally (inspecting real Git HEAD), or fetch & verify its pinned SHA."""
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
            actual_sha = _inspect_local_git_sha(resolved)
            info: dict[str, Any] = {
                "engine": engine_key,
                "status": "found_local",
                "root": str(resolved),
                "repo": spec["repo"],
                "expected_pinned_sha": spec["pinned_sha"],
                "actual_local_sha": actual_sha or "untracked_directory",
                "matches_pinned_sha": (actual_sha == spec["pinned_sha"]) if actual_sha else None,
                "license": spec["license"],
            }
            if actual_sha and actual_sha != spec["pinned_sha"]:
                info["compatibility_note"] = (
                    f"Local engine HEAD ({actual_sha[:10]}) differs from verified SHA ({spec['pinned_sha'][:10]})."
                )
            return info

    if not auto_install:
        return {
            "engine": engine_key,
            "status": "missing",
            "root": "",
            "repo": spec["repo"],
            "expected_pinned_sha": spec["pinned_sha"],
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
        head_sha = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=str(dest), text=True).strip()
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
        head_sha = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=str(dest), text=True).strip()

    resolved = _resolve_engine_root(dest, spec)
    if resolved is None:
        raise RuntimeError(
            f"Fetched {spec['repo']} into {dest}, but expected marker '{spec['marker']}' was not found."
        )

    return {
        "engine": engine_key,
        "status": "fetched_pinned" if not allow_unpinned_head else "cloned_head",
        "actual_local_sha": head_sha,
        "expected_pinned_sha": pinned_sha,
        "matches_pinned_sha": head_sha == pinned_sha,
        "root": str(resolved),
        "repo": spec["repo"],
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
# Subcommand 2: list-presets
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
# Subcommand 3: import-template (Computes Master Safe Zone + Strict `rc` Check)
# ---------------------------------------------------------------------------
def _extract_pptx_theme_and_safe_zone(pptx_path: Path) -> dict[str, Any]:
    """Inspect official `.pptx` Slide Master & Layouts to extract theme colors and non-occluding safe_zone."""
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    sw = float(prs.slide_width or 12192000)
    sh = float(prs.slide_height or 6858000)
    sw_in = round(sw / 914400.0, 3)
    sh_in = round(sh / 914400.0, 3)
    aspect_ratio = round(sw / max(sh, 1.0), 3)
    is_legacy_4_3 = abs(aspect_ratio - (4.0 / 3.0)) < 0.09
    detected_format = "ppt43" if is_legacy_4_3 else "ppt169"
    canvas_w_px = 960 if is_legacy_4_3 else 1280
    layout_names = [ly.name for ly in prs.slide_layouts]

    # Scan decorative (non-placeholder) master, layout & sample template slide shapes near top/bottom
    top_banner_px = 20
    bottom_footer_px = 668
    candidate_shapes = list(prs.slide_master.shapes)
    for idx, ly in enumerate(prs.slide_layouts):
        if idx >= 4:
            break
        candidate_shapes.extend(ly.shapes)
    for idx, sl in enumerate(prs.slides):
        if idx >= 3:
            break
        candidate_shapes.extend(sl.shapes)

    for shape in candidate_shapes:
        if getattr(shape, "is_placeholder", False):
            continue
        top_720 = ((getattr(shape, "top", 0) or 0) / sh) * 720.0
        h_720 = ((getattr(shape, "height", 0) or 0) / sh) * 720.0
        bot_720 = top_720 + h_720
        # Ignore full-bleed background shapes covering >70% height
        if h_720 > 500:
            continue
        if top_720 < 120 and bot_720 > top_banner_px:
            top_banner_px = min(150, int(math.ceil(bot_720 + 8)))
        elif bot_720 > 600 and top_720 < bottom_footer_px:
            bottom_footer_px = max(580, int(math.floor(top_720 - 8)))

    theme_hexes: list[str] = []
    try:
        for rel in prs.slide_master.part.rels.values():
            if "theme" in rel.reltype:
                xml_bytes = rel.target_part.blob.decode("utf-8", errors="ignore")
                for h in re.findall(r'val="([0-9A-Fa-f]{6})"', xml_bytes):
                    hx = f"#{h.upper()}"
                    if hx not in theme_hexes:
                        theme_hexes.append(hx)
    except Exception:
        pass

    y_header_bottom = max(116, top_banner_px + 86)
    result_summary: dict[str, Any] = {
        "source_template": str(pptx_path.resolve()),
        "slide_width_inches": sw_in,
        "slide_height_inches": sh_in,
        "aspect_ratio": aspect_ratio,
        "detected_format": detected_format,
        "canvas_width_px": canvas_w_px,
        "canvas_height_px": 720,
        "slide_count": len(prs.slides),
        "layout_names": layout_names,
        "theme_hex_colors": theme_hexes[:12],
        "recommended_safe_zone_720p": {
            "x_min": 48 if is_legacy_4_3 else 56,
            "x_max": (canvas_w_px - 48) if is_legacy_4_3 else 1224,
            "master_top_reserved_px": top_banner_px,
            "y_header_bottom": y_header_bottom,
            "y_content_top": y_header_bottom + 16,
            "y_footer_top": bottom_footer_px,
        },
    }
    if is_legacy_4_3:
        result_summary["aspect_ratio_notice"] = (
            "Detected 4:3 legacy institutional template (~10x7.5 in). Canvas auto-switched to 960x720 (`ppt43`)."
        )
    return result_summary


def import_template_internal(template_pptx: Path, out_workspace: Path) -> dict[str, Any]:
    summary = _extract_pptx_theme_and_safe_zone(template_pptx)
    pm_info = discover_or_bootstrap_engine("ppt-master", auto_install=True)
    pm_root = Path(pm_info["root"])
    importer = pm_root / "scripts" / "pptx_template_import.py"

    out_workspace.parent.mkdir(parents=True, exist_ok=True)
    rc, out, err = _run_py_script(
        importer,
        [str(template_pptx.resolve()), "-o", str(out_workspace.resolve()), "--inheritance-mode", "both"],
        engine_root=pm_root,
        required_imports=ENGINE_SPECS["ppt-master"]["required_imports"],
    )
    if rc != 0:
        raise RuntimeError(f"pptx_template_import.py failed (exit {rc}): {err or out}")
    summary["ppt_master_import_passed"] = True
    summary["template_workspace"] = str(out_workspace.resolve())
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
# Subcommand 4: init-project (Adaptive Transparent vs. Opaque Skeleton Primitives)
# ---------------------------------------------------------------------------
def _write_shared_primitives(
    project_dir: Path,
    palette_key: str,
    template_summary: dict[str, Any] | None = None,
) -> Path:
    """Write `design_tokens.json` & `slide_skeleton.svg` (transparent & safe-zone-shifted when a template is active)."""
    pal = dict(ACADEMIC_PALETTES.get(palette_key, ACADEMIC_PALETTES["academic-navy"]))
    template_mode = template_summary is not None

    if template_mode and template_summary:
        # Adopt dark primary color from official template theme if present
        non_white = [
            c for c in template_summary.get("theme_hex_colors", [])
            if c.upper() not in ("#FFFFFF", "#000000", "#F8FAFC")
        ]
        if non_white:
            pal["primary"] = non_white[0]
        safe_zone = template_summary["recommended_safe_zone_720p"]
    else:
        safe_zone = {
            "x_min": 56,
            "x_max": 1224,
            "master_top_reserved_px": 0,
            "y_header_bottom": 116,
            "y_content_top": 136,
            "y_footer_top": 668,
        }

    canvas_w = int(template_summary.get("canvas_width_px", 1280)) if template_summary else 1280
    x_min = int(safe_zone.get("x_min", 56))
    x_max = int(safe_zone.get("x_max", canvas_w - 56))
    inner_w = x_max - x_min
    card_w = min(568, inner_w)

    prim_dir = project_dir / "primitives"
    prim_dir.mkdir(parents=True, exist_ok=True)

    tokens = {
        "template_overlay_mode": template_mode,
        "template_pptx": template_summary.get("source_template", "") if template_summary else "",
        "canvas": {"width": canvas_w, "height": 720, "px_to_pt_factor": 0.75},
        "safe_zone": safe_zone,
        "typography_px": {
            "cover_title": 46,
            "action_title": 32 if canvas_w < 1100 else 34,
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

    y_top = safe_zone["master_top_reserved_px"] + 12 if template_mode else 20
    y_kicker = y_top + 22
    y_title = y_top + 72
    y_div = y_top + 94
    y_card = max(safe_zone["y_content_top"], y_top + 110)
    y_foot = safe_zone["y_footer_top"]
    title_fs = 32 if canvas_w < 1100 else 34
    title_sample = "Concise Slide Takeaway Claim" if canvas_w < 1100 else "Concise Assertion Stating the Primary Slide Takeaway"

    bg_layer = (
        "  <!-- Template overlay mode: background intentionally transparent so official Slide Master remains visible -->"
        if template_mode
        else (
            f'  <rect id="bg" data-pptx-role="background" x="0" y="0" width="{canvas_w}" height="720" fill="{pal["canvas_bg"]}"/>\n'
            f'  <rect id="top-bar" data-pptx-role="decoration" x="0" y="0" width="{canvas_w}" height="5" fill="{pal["primary"]}"/>'
        )
    )

    skeleton_svg = f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {canvas_w} 720" width="{canvas_w}" height="720" lang="zh-CN" data-pptx-page-role="content" data-template-overlay="{str(template_mode).lower()}" font-family="Microsoft YaHei, PingFang SC, Segoe UI, Arial, sans-serif">
{bg_layer}

  <g id="header" data-pptx-bounds="{x_min} {y_top} {inner_w} 98">
    <rect x="{x_min}" y="{y_kicker - 17}" width="5" height="20" rx="2.5" fill="{pal['accent']}"/>
    <text x="{x_min + 14}" y="{y_kicker}" font-size="17" font-weight="bold" fill="{pal['accent']}">01 · SECTION KICKER</text>
    <text x="{x_min}" y="{y_title}" font-size="{title_fs}" font-weight="bold" fill="{pal['primary']}">{title_sample}</text>
    <line x1="{x_min}" y1="{y_div}" x2="{x_max}" y2="{y_div}" stroke="{pal['card_border']}" stroke-width="1.5"/>
  </g>

  <g id="evidence-card-example" data-pptx-bounds="{x_min} {y_card} {card_w} 240">
    <rect x="{x_min}" y="{y_card}" width="{card_w}" height="220" rx="10" fill="{pal['card_bg']}" stroke="{pal['card_border']}" stroke-width="1.2"/>
    <rect x="{x_min}" y="{y_card}" width="6" height="220" rx="3" fill="{pal['secondary']}"/>
    <text x="{x_min + 24}" y="{y_card + 46}" font-size="24" font-weight="bold" fill="{pal['primary']}">Module Header (24px = 18pt)</text>
    <text x="{x_min + 24}" y="{y_card + 86}" font-size="19" fill="{pal['body_text']}">Concise 3-second visual anchor (19px = 14pt)</text>
  </g>

  <g id="footer" data-pptx-bounds="{x_min} {y_foot} {inner_w} 36">
    <text x="{x_min}" y="{y_foot + 24}" font-size="15" fill="{pal['footer_text']}">Source: Ground-Truth Study Exhibit / Dataset Anchor</text>
    <text x="{x_max}" y="{y_foot + 24}" text-anchor="end" font-size="17" font-weight="bold" fill="{pal['primary']}">01 / 14</text>
  </g>
</svg>
"""
    (prim_dir / "slide_skeleton.svg").write_text(skeleton_svg, encoding="utf-8")
    return tokens_path


def _graft_compiled_deck_onto_template(compiled_pptx: Path, template_pptx: Path, out_pptx: Path) -> dict[str, Any]:
    """Graft compiled transparent-overlay native shapes & notes onto `<template_pptx>`'s real OOXML Slide Master.

    Preserves 100% of the official `.pptx` Slide Master, Theme, Master/Layout logos, AND any top/bottom
    non-placeholder banner shapes placed on the template's sample slide, while remapping image/hyperlink rIds.
    """
    import copy
    import io
    import posixpath
    from pptx import Presentation  # type: ignore
    from pptx.opc.package import Part, XmlPart  # type: ignore
    from pptx.opc.packuri import PackURI  # type: ignore

    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    base_prs = Presentation(str(template_pptx))
    src_prs = Presentation(str(compiled_pptx))
    dst_sw = float(base_prs.slide_width or 12192000)
    dst_sh = float(base_prs.slide_height or 6858000)
    src_sw = float(src_prs.slide_width or 12192000)
    src_sh = float(src_prs.slide_height or 6858000)
    scale_x = dst_sw / max(src_sw, 1.0)
    scale_y = dst_sh / max(src_sh, 1.0)
    needs_emu_scale = abs(scale_x - 1.0) > 0.01 or abs(scale_y - 1.0) > 0.01
    sh = dst_sh

    # 1. Capture any non-placeholder top/bottom banner shapes placed directly on sample slide 1 of the template
    sample_chrome_els: list[tuple[Any, Any]] = []
    if len(base_prs.slides) > 0:
        sample_sl = base_prs.slides[0]
        for shp in sample_sl.shapes:
            if getattr(shp, "is_placeholder", False):
                continue
            top_720 = ((getattr(shp, "top", 0) or 0) / sh) * 720.0
            h_720 = ((getattr(shp, "height", 0) or 0) / sh) * 720.0
            bot_720 = top_720 + h_720
            if h_720 <= 500 and (top_720 < 125 or bot_720 > 595):
                sample_chrome_els.append((copy.deepcopy(shp._element), sample_sl.part))

    # 2. Pick cleanest layout (prefer 'blank' or layout with fewest placeholders)
    chosen_layout = base_prs.slide_layouts[0]
    best_ph_count = 999
    for ly in base_prs.slide_layouts:
        ph_cnt = len(ly.placeholders)
        if "blank" in (ly.name or "").lower() or "空白" in (ly.name or ""):
            chosen_layout = ly
            break
        if ph_cnt < best_ph_count:
            best_ph_count = ph_cnt
            chosen_layout = ly

    # 3. Drop sample slides from `base_prs` while keeping SlideMaster, SlideLayouts & Theme intact
    sld_id_lst = base_prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        r_id = sld_id.get(f"{{{R_NS}}}id") or getattr(sld_id, "rId", "")
        if r_id:
            try:
                base_prs.part.drop_rel(r_id)
            except Exception:
                pass
        sld_id_lst.remove(sld_id)

    used_partnames: set[str] = {str(p.partname) for p in base_prs.part.package.iter_parts()}
    mint_counter = [1]

    def _mint_packuri(src_partname: str) -> Any:
        dirname, basename = posixpath.split(str(src_partname))
        stem, ext = posixpath.splitext(basename)
        stem_base = re.sub(r"\d+$", "", stem) or "part"
        while True:
            cand = f"{dirname}/{stem_base}_graft{mint_counter[0]}{ext}"
            mint_counter[0] += 1
            if cand not in used_partnames:
                used_partnames.add(cand)
                return PackURI(cand)

    def _deep_clone_opc_part(src_target_part: Any, dst_package: Any) -> Any:
        """Recursively deep-clone private OPC parts (e.g., `ChartPart` XML + embedded `.xlsx` blobs)
        into `dst_package` so zero cross-package references leak!
        """
        new_uri = _mint_packuri(str(src_target_part.partname))
        if isinstance(src_target_part, XmlPart):
            cloned_part = XmlPart.load(new_uri, src_target_part.content_type, dst_package, src_target_part.blob)
            rid_map: dict[str, str] = {}
            for old_crid, crel in src_target_part.rels.items():
                if crel.is_external:
                    new_crid = cloned_part.relate_to(crel.target_ref, crel.reltype, is_external=True)
                elif "image" in crel.reltype:
                    sub_img_uri = _mint_packuri(str(crel.target_part.partname))
                    sub_img = Part(sub_img_uri, crel.target_part.content_type, dst_package, bytes(crel.target_part.blob))
                    new_crid = cloned_part.relate_to(sub_img, crel.reltype)
                else:
                    cloned_sub = _deep_clone_opc_part(crel.target_part, dst_package)
                    new_crid = cloned_part.relate_to(cloned_sub, crel.reltype)
                rid_map[old_crid] = new_crid

            if rid_map:
                for sub_node in cloned_part._element.iter():
                    for ak, av in list(sub_node.attrib.items()):
                        if ak.startswith(f"{{{R_NS}}}") and av in rid_map:
                            sub_node.set(ak, rid_map[av])
            return cloned_part

        return Part(new_uri, src_target_part.content_type, dst_package, bytes(src_target_part.blob))

    def _scale_top_level_xfrm(el_copy: Any) -> None:
        """Proportionally scale top-level shape `xfrm` coordinates when grafting 16:9 onto 4:3 (or custom) Masters."""
        if not needs_emu_scale:
            return
        # Scale only the outer shape/group/graphicFrame `xfrm` (`p:spPr/a:xfrm`, `p:grpSpPr/a:xfrm`, `p:xfrm`)
        for child in el_copy:
            tag_local = child.tag.split("}")[-1]
            xfrms = [child] if tag_local == "xfrm" else [sub for sub in child if sub.tag.split("}")[-1] == "xfrm"]
            for xfrm in xfrms:
                for geom in xfrm:
                    gt = geom.tag.split("}")[-1]
                    if gt == "off":
                        if "x" in geom.attrib:
                            geom.set("x", str(int(round(int(geom.attrib["x"]) * scale_x))))
                        if "y" in geom.attrib:
                            geom.set("y", str(int(round(int(geom.attrib["y"]) * scale_y))))
                    elif gt == "ext":
                        if "cx" in geom.attrib:
                            geom.set("cx", str(int(round(int(geom.attrib["cx"]) * scale_x))))
                        if "cy" in geom.attrib:
                            geom.set("cy", str(int(round(int(geom.attrib["cy"]) * scale_y))))

    def _clone_element_with_rels(
        el_copy: Any, src_part: Any, dst_part: Any, next_id_box: list[int], apply_scale: bool = False
    ) -> Any:
        if apply_scale:
            _scale_top_level_xfrm(el_copy)
        # Re-assign unique cNvPr shape ids on destination slide
        for cnv in el_copy.iter():
            if cnv.tag.endswith("}cNvPr") and "id" in cnv.attrib:
                cnv.set("id", str(next_id_box[0]))
                next_id_box[0] += 1

        # Remap all `r:embed`, `r:link`, `r:id` relationship attributes (deep-cloning private parts!)
        for node in el_copy.iter():
            for attr_k, old_rid in list(node.attrib.items()):
                if not attr_k.startswith(f"{{{R_NS}}}") or not old_rid:
                    continue
                if old_rid not in src_part.rels:
                    continue
                rel = src_part.rels[old_rid]
                if rel.is_external:
                    new_rid = dst_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
                    node.set(attr_k, new_rid)
                elif "image" in rel.reltype:
                    _, new_rid = dst_part.get_or_add_image_part(io.BytesIO(rel.target_part.blob))
                    node.set(attr_k, new_rid)
                else:
                    cloned_target = _deep_clone_opc_part(rel.target_part, dst_part.package)
                    new_rid = dst_part.relate_to(cloned_target, rel.reltype)
                    node.set(attr_k, new_rid)
        return el_copy

    grafted_count = 0
    for src_slide in src_prs.slides:
        dst_slide = base_prs.slides.add_slide(chosen_layout)
        # Remove empty layout placeholders so 'Click to add title' boxes do not appear underneath
        for ph in list(dst_slide.placeholders):
            ph._element.getparent().remove(ph._element)

        sp_tree = dst_slide.shapes._spTree
        next_id = [100]

        # Layer 1 (Bottom): Any sample-slide banner/footer chrome from the university template
        for chrome_el, chrome_part in sample_chrome_els:
            cloned_chrome = _clone_element_with_rels(copy.deepcopy(chrome_el), chrome_part, dst_slide.part, next_id)
            sp_tree.append(cloned_chrome)

        # Layer 2 (Top): Compiled native DrawingML shapes, connectors, tables, charts & OMML equations
        for src_shp in src_slide.shapes:
            cloned_shp = _clone_element_with_rels(
                copy.deepcopy(src_shp._element), src_slide.part, dst_slide.part, next_id, apply_scale=True
            )
            sp_tree.append(cloned_shp)

        if src_slide.has_notes_slide and src_slide.notes_slide.notes_text_frame:
            n_txt = src_slide.notes_slide.notes_text_frame.text
            if n_txt:
                dst_slide.notes_slide.notes_text_frame.text = n_txt
        grafted_count += 1

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    base_prs.save(str(out_pptx))
    return {
        "grafted_slide_count": grafted_count,
        "preserved_sample_chrome_shapes": len(sample_chrome_els),
        "layout_used": chosen_layout.name,
    }


def _stage_template_workspace_strict(pm_root: Path, project_dir: Path, imp_ws: Path) -> Path:
    """Materialize an imported `.pptx` workspace via `ppt-master/scripts/mirror_template_materialize.py`
    (checking `rc != 0` strictly!) and stage extracted images/icons & master SVG backdrop into `project_dir`.
    """
    materializer = pm_root / "scripts" / "mirror_template_materialize.py"
    if not materializer.is_file():
        raise RuntimeError(f"Expected mirror_template_materialize.py not found in {pm_root / 'scripts'}")

    mat_ws = project_dir / "_materialized_template_ws"
    if mat_ws.exists():
        shutil.rmtree(mat_ws, ignore_errors=True)

    rc, out, err = _run_py_script(
        materializer,
        [str(imp_ws.resolve()), str(mat_ws.resolve())],
        engine_root=pm_root,
        required_imports=ENGINE_SPECS["ppt-master"]["required_imports"],
    )
    if rc != 0:
        raise RuntimeError(f"mirror_template_materialize.py failed (exit {rc}): {err or out}")

    for asset_sub in ("images", "icons"):
        src_assets = mat_ws / asset_sub
        if src_assets.is_dir():
            dst_assets = project_dir / asset_sub
            dst_assets.mkdir(parents=True, exist_ok=True)
            for item in src_assets.iterdir():
                if item.is_file():
                    shutil.copy2(item, dst_assets / item.name)

    backdrop_dir = project_dir / "primitives" / "template_backdrop"
    backdrop_dir.mkdir(parents=True, exist_ok=True)
    for svg_src in sorted((imp_ws / "authoring-svg").glob("master_*.svg")):
        shutil.copy2(svg_src, backdrop_dir / svg_src.name)
    for svg_src in sorted((imp_ws / "authoring-svg-flat").glob("*.svg"))[:3]:
        shutil.copy2(svg_src, backdrop_dir / f"template_{svg_src.name}")
    return mat_ws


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

    chosen_format = args.format
    if args.template and chosen_format == "ppt169":
        tpl_pre = Path(args.template).resolve()
        if tpl_pre.is_file():
            try:
                pre_sum = _extract_pptx_theme_and_safe_zone(tpl_pre)
                if pre_sum.get("detected_format") == "ppt43":
                    chosen_format = "ppt43"
            except Exception:
                pass

    rc, out, err = _run_py_script(
        proj_mgr,
        ["init", args.name, "--dir", str(base_dir), "--format", chosen_format, "--quick-generate"],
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

    template_info: dict[str, Any] | None = None
    if args.template:
        tpl_path = Path(args.template).resolve()
        if not tpl_path.is_file():
            print(f"Error: Template file not found: {tpl_path}", file=sys.stderr)
            return 1
        try:
            tpl_ws = project_dir / "_imported_template_ws"
            template_info = import_template_internal(tpl_path, tpl_ws)
            mat_ws = _stage_template_workspace_strict(pm_root, project_dir, tpl_ws)
            template_info["materialized_workspace"] = str(mat_ws)
        except Exception as exc:
            print(f"Error importing/materializing official template: {exc}", file=sys.stderr)
            return 1

    tokens_file = _write_shared_primitives(project_dir, args.palette, template_summary=template_info)
    payload = {
        "passed": True,
        "engine": pm_info,
        "project_dir": str(project_dir),
        "design_tokens_file": str(tokens_file),
        "template_overlay_mode": template_info is not None,
        "palette": args.palette,
        "template_imported": template_info,
        "format": args.format,
    }
    out_file = _write_json(args.output, payload)
    print(f"Success! Initialized slide project & shared primitives at '{project_dir}' (report: {out_file})")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 5: extract-pdf-manifest (Raster XObjects + Native Vector `cluster_drawings` + Loud `pdf_to_md.py`)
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


def _extract_page_vector_figures(
    pymupdf: Any,
    page: Any,
    pno: int,
    stem: str,
    vec_dir: Path,
    dpi: int,
    min_pt_size: float = 72.0,
) -> list[dict[str, Any]]:
    """Stand on PyMuPDF's `page.cluster_drawings()` + adjacent axis-label text absorption (`get_text('blocks')`)!"""
    if not hasattr(page, "cluster_drawings"):
        return []
    try:
        clusters = page.cluster_drawings(x_tolerance=12, y_tolerance=12)
    except Exception:
        return []

    pw, ph = float(page.rect.width), float(page.rect.height)
    # Extract text blocks `(x0, y0, x1, y1, text, block_no, block_type)` to absorb Matplotlib/TikZ axis labels
    raw_blocks = page.get_text("blocks") or []
    caption_re = re.compile(r"^\s*(Figure|Fig\.|Table|Scheme|Algorithm|图\s*\d|表\s*\d)\b", flags=re.IGNORECASE)
    axis_label_blocks: list[Any] = []
    for blk in raw_blocks:
        if len(blk) >= 7 and blk[6] != 0:
            continue
        b_txt = re.sub(r"\s+", " ", str(blk[4])).strip()
        if not b_txt or len(b_txt) > 90 or caption_re.match(b_txt):
            continue
        br = pymupdf.Rect(blk[:4])
        if br.width < pw * 0.85 and br.height < 48.0:
            axis_label_blocks.append(br)

    zoom = max(dpi, 220) / 72.0
    mat = pymupdf.Matrix(zoom, zoom)
    saved: list[dict[str, Any]] = []

    for c_idx, rect in enumerate(clusters, start=1):
        r = pymupdf.Rect(rect)
        if r.width < min_pt_size or r.height < min_pt_size * 0.7:
            continue
        if r.width > pw * 0.95 and r.height > ph * 0.92:
            continue

        # Iteratively absorb adjacent short axis titles, tick numbers & legends within 28pt halo
        merged = pymupdf.Rect(r)
        for _ in range(2):
            halo = pymupdf.Rect(
                max(0.0, merged.x0 - 28.0),
                max(0.0, merged.y0 - 20.0),
                min(pw, merged.x1 + 24.0),
                min(ph, merged.y1 + 28.0),
            )
            for br in axis_label_blocks:
                if halo.intersects(br):
                    merged |= br

        padded = pymupdf.Rect(
            max(0.0, merged.x0 - 8.0),
            max(0.0, merged.y0 - 8.0),
            min(pw, merged.x1 + 8.0),
            min(ph, merged.y1 + 8.0),
        )
        pix = page.get_pixmap(matrix=mat, clip=padded, alpha=False)
        out_path = vec_dir / f"{stem}_p{pno:03d}_vec{c_idx:02d}.png"
        pix.save(str(out_path))
        saved.append(
            {
                "page": pno,
                "path": str(out_path),
                "width_px": pix.width,
                "height_px": pix.height,
                "bbox_pt": [round(padded.x0, 1), round(padded.y0, 1), round(padded.x1, 1), round(padded.y1, 1)],
            }
        )
    return saved


def cmd_extract_pdf_manifest(args: argparse.Namespace) -> int:
    pdf_path = Path(args.pdf).resolve()
    if not pdf_path.is_file():
        print(f"Error: PDF file not found: {pdf_path}", file=sys.stderr)
        return 1

    pymupdf = _load_pymupdf()
    out_dir = Path(args.out_dir).resolve()
    pages_dir = out_dir / "pages"
    figs_dir = out_dir / "embedded_figures"
    vec_dir = out_dir / "vector_figures"
    pages_dir.mkdir(parents=True, exist_ok=True)
    figs_dir.mkdir(parents=True, exist_ok=True)
    vec_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(str(pdf_path))
    try:
        pages = _parse_page_spec(args.pages, len(doc))
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    records: list[dict[str, Any]] = []
    extracted_raster_figures: list[dict[str, Any]] = []
    extracted_vector_figures: list[dict[str, Any]] = []
    seen_xrefs: set[int] = set()
    zoom = args.dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)

    for pno in pages:
        page = doc[pno - 1]
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_path = pages_dir / f"{pdf_path.stem}_p{pno:03d}.png"
        pix.save(str(img_path))

        # 1. Lossless raster XObjects (PNG/JPEG)
        page_raster_figs: list[str] = []
        for img_idx, img_info in enumerate(page.get_images(full=True), start=1):
            xref = img_info[0]
            if xref in seen_xrefs:
                continue
            seen_xrefs.add(xref)
            base_img = doc.extract_image(xref)
            w, h = int(base_img.get("width", 0)), int(base_img.get("height", 0))
            if w < args.min_figure_px or h < args.min_figure_px:
                continue
            ext = base_img.get("ext", "png")
            fig_file = figs_dir / f"{pdf_path.stem}_p{pno:03d}_fig{img_idx:02d}.{ext}"
            fig_file.write_bytes(base_img["image"])
            page_raster_figs.append(str(fig_file))
            extracted_raster_figures.append(
                {"page": pno, "path": str(fig_file), "width": w, "height": h, "ext": ext}
            )

        # 2. Native LaTeX / TikZ / Matplotlib vector drawings via `page.cluster_drawings()`
        page_vec_records = _extract_page_vector_figures(
            pymupdf, page, pno, pdf_path.stem, vec_dir, dpi=args.dpi
        )
        extracted_vector_figures.extend(page_vec_records)

        raw_text = page.get_text("text") or ""
        clean_text = re.sub(r"\s+", " ", raw_text).strip()
        identifiers = _extract_technical_identifiers(raw_text)

        records.append(
            {
                "page_number": pno,
                "rendered_page": str(img_path),
                "extracted_raster_figures": page_raster_figs,
                "extracted_vector_figures": [v["path"] for v in page_vec_records],
                "width_px": pix.width,
                "height_px": pix.height,
                "char_count": len(clean_text),
                "top_identifiers": identifiers,
                "text_preview": clean_text[:600],
            }
        )

    doc.close()

    # 3. Optional full-document Markdown table + vector extraction via `ppt-master/scripts/source_to_md/pdf_to_md.py`
    structured_md_path = ""
    if args.extract_tables_and_vectors:
        try:
            pm_info = discover_or_bootstrap_engine("ppt-master", auto_install=not args.no_install)
        except Exception as exc:
            print(f"Error bootstrapping ppt-master for --extract-tables-and-vectors: {exc}", file=sys.stderr)
            return 1
        if not pm_info["root"]:
            print(
                "Error: `--extract-tables-and-vectors` requires `ppt-master`, which is not installed locally.",
                file=sys.stderr,
            )
            return 1
        pm_root = Path(pm_info["root"])
        pdf2md = pm_root / "scripts" / "source_to_md" / "pdf_to_md.py"
        md_out = out_dir / f"{pdf_path.stem}_structured.md"
        rc, out, err = _run_py_script(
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
        if rc != 0 or not md_out.is_file():
            print(f"Error running pdf_to_md.py (exit {rc}): {err or out}", file=sys.stderr)
            return 1
        structured_md_path = str(md_out)

    manifest = {
        "source_pdf": str(pdf_path),
        "dpi": args.dpi,
        "extracted_page_count": len(records),
        "lossless_embedded_figure_count": len(extracted_raster_figures),
        "vector_figure_count": len(extracted_vector_figures),
        "structured_markdown_with_tables_and_vectors": structured_md_path,
        "embedded_figures": extracted_raster_figures,
        "vector_figures": extracted_vector_figures,
        "pages": records,
    }
    out_file = _write_json(args.output, manifest)
    print(
        f"Success! Rendered {len(records)} page(s), extracted {len(extracted_raster_figures)} raster + "
        f"{len(extracted_vector_figures)} vector figure(s). Manifest: {out_file}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 6 & 10: SSOT Speech Script Parser, PPT Notes Sync & DOCX Compiler
# ---------------------------------------------------------------------------
def parse_ssot_speech_script(md_path: Path, svg_dir: Path | None = None) -> list[dict[str, str]]:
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
    print(f"Success! Synced {len(slides_notes)} slide note(s) from single source '{md_path.name}' (report: {rep})")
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
# Subcommand 7: Descendant-CSS, `transform="scale"`, XML `tail` & HTML Typography Gate
# ---------------------------------------------------------------------------
def _parse_css_rules_with_specificity(css_text: str, pt_to_px_factor: float = 1.0 / 0.75) -> list[dict[str, Any]]:
    """Parse CSS rules supporting descendant/child chains (e.g. `.card text`, `#hero .sub tspan`)."""
    rules: list[dict[str, Any]] = []
    clean_css = re.sub(r"/\*.*?\*/", "", css_text, flags=re.DOTALL)
    for order_idx, match in enumerate(re.finditer(r"([^{}]+)\{([^{}]+)\}", clean_css)):
        selectors_raw, body = match.group(1), match.group(2)
        m_fs = re.search(r"font-size\s*:\s*([0-9.]+)\s*(px|pt|rem|em)?", body)
        if not m_fs:
            continue
        val = float(m_fs.group(1))
        unit = (m_fs.group(2) or "px").lower()
        if unit == "pt":
            val = val * pt_to_px_factor
        elif unit in ("rem", "em"):
            val = val * 16.0

        for sel in selectors_raw.split(","):
            tokens = [t for t in re.split(r"[\s>+]+", sel.strip()) if t]
            if not tokens:
                continue
            spec_id = sum(t.count("#") for t in tokens)
            spec_cls = sum(t.count(".") for t in tokens)
            spec_tag = sum(1 for t in tokens if not t.startswith(("#", ".")))
            rules.append(
                {
                    "chain": tokens,
                    "specificity": (spec_id, spec_cls, spec_tag, order_idx),
                    "font_px": val,
                }
            )
    return rules


def _compound_selector_matches(sel_token: str, node_sig: tuple[str, str, set[str]]) -> bool:
    """Match a compound selector like `g.card#main` against `(tag, id, classes)`."""
    tag, el_id, classes = node_sig
    m_tag = re.match(r"^([A-Za-z0-9_-]+)", sel_token)
    if m_tag and m_tag.group(1) != "*" and m_tag.group(1).lower() != tag.lower():
        return False
    for req_id in re.findall(r"#([A-Za-z0-9_-]+)", sel_token):
        if req_id != el_id:
            return False
    for req_cls in re.findall(r"\.([A-Za-z0-9_-]+)", sel_token):
        if req_cls not in classes:
            return False
    return True


def _match_css_chain(chain: list[str], lineage: list[tuple[str, str, set[str]]]) -> bool:
    """Return True if `chain` matches `lineage` (`lineage[-1]` is the target element)."""
    if not chain or not lineage:
        return False
    if not _compound_selector_matches(chain[-1], lineage[-1]):
        return False
    anc_idx = len(lineage) - 2
    for tok in reversed(chain[:-1]):
        while anc_idx >= 0 and not _compound_selector_matches(tok, lineage[anc_idx]):
            anc_idx -= 1
        if anc_idx < 0:
            return False
        anc_idx -= 1
    return True


def _resolve_css_font_px(
    lineage: list[tuple[str, str, set[str]]],
    css_rules: list[dict[str, Any]],
) -> float | None:
    best_spec: tuple[int, int, int, int] | None = None
    best_px: float | None = None
    for rule in css_rules:
        if _match_css_chain(rule["chain"], lineage):
            if best_spec is None or rule["specificity"] >= best_spec:
                best_spec = rule["specificity"]
                best_px = rule["font_px"]
    return best_px


def _parse_transform_scale(transform_attr: str) -> float:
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


def _extract_element_font_px(
    attrs: dict[str, str],
    lineage: list[tuple[str, str, set[str]]],
    css_rules: list[dict[str, Any]],
    inherited_px: float | None,
    pt_to_px_factor: float = 1.0 / 0.75,
) -> float | None:
    style = attrs.get("style", "")
    if "font-size" in style:
        m = re.search(r"font-size\s*:\s*([0-9.]+)\s*(px|pt|rem|em)?", style)
        if m:
            val = float(m.group(1))
            u = (m.group(2) or "px").lower()
            if u == "pt":
                return val * pt_to_px_factor
            if u in ("rem", "em"):
                return val * (inherited_px or 16.0)
            return val

    fs = attrs.get("font-size")
    if fs:
        m = re.search(r"([0-9.]+)\s*(px|pt)?", fs)
        if m:
            val = float(m.group(1))
            return (val * pt_to_px_factor) if (m.group(2) == "pt") else val

    css_val = _resolve_css_font_px(lineage, css_rules)
    if css_val is not None:
        return css_val
    return inherited_px


def _is_sub_or_superscript(elem: ET.Element) -> bool:
    if elem.attrib.get("baseline-shift"):
        return True
    dy = elem.attrib.get("dy", "").strip()
    if dy and dy not in ("0", "0px") and "x" not in elem.attrib:
        return True
    return False


def _weighted_median(pairs: list[tuple[float, int]]) -> float:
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
        style_chunks = [
            el.text for el in root.iter() if el.tag.split("}")[-1] == "style" and el.text
        ]
        css_rules = _parse_css_rules_with_specificity("\n".join(style_chunks), pt_to_px_factor=1.0 / 0.75)

        weighted_sizes: list[tuple[float, int]] = []
        cjk_chars = 0
        ascii_words = 0
        violations: list[dict[str, Any]] = []

        def record_segment(text_str: str, eff_fs: float | None, elem_label: str, exempt_sub: bool = False) -> None:
            nonlocal cjk_chars, ascii_words
            s_clean = text_str.strip()
            if not s_clean:
                return
            cjk_chars += len(re.findall(r"[\u4e00-\u9fff]", s_clean))
            ascii_words += len(re.findall(r"[A-Za-z0-9_.-]+", s_clean))
            visible = re.sub(r"\s+", "", s_clean)
            if visible and eff_fs is not None and not exempt_sub:
                weighted_sizes.append((eff_fs, len(visible)))
                if eff_fs < min_footer_px:
                    violations.append(
                        {
                            "type": "below_absolute_floor",
                            "element": elem_label,
                            "effective_font_px": eff_fs,
                            "ppt_pt": round(eff_fs * 0.75, 2),
                            "min_required_px": min_footer_px,
                            "snippet": s_clean[:45],
                        }
                    )

        def walk(
            node: ET.Element,
            lineage: list[tuple[str, str, set[str]]],
            parent_fs: float | None,
            parent_scale: float,
        ) -> None:
            tag = node.tag.split("}")[-1]
            sig = (tag, node.attrib.get("id", "").strip(), set(node.attrib.get("class", "").split()))
            cur_lineage = [*lineage, sig]
            cur_fs = _extract_element_font_px(node.attrib, cur_lineage, css_rules, parent_fs)
            cur_scale = parent_scale * _parse_transform_scale(node.attrib.get("transform", ""))
            eff_fs = round(cur_fs * cur_scale, 2) if cur_fs is not None else None

            if tag in ("text", "tspan"):
                is_sub = tag == "tspan" and _is_sub_or_superscript(node)
                if node.text:
                    record_segment(node.text, eff_fs, tag, exempt_sub=is_sub)

            for child in node:
                walk(child, cur_lineage, cur_fs, cur_scale)
                # CRITICAL FIX: Measure XML `child.tail` under the parent (`node`) font-size & scale!
                if tag in ("text", "tspan") and child.tail:
                    record_segment(child.tail, eff_fs, f"{tag}>tail", exempt_sub=False)

        walk(root, [], 16.0, 1.0)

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
        "mode": "svg_1280x720",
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


class _HtmlDeckDOMBuilder(HTMLParser):
    """Lightweight HTML slide DOM parser for `1920x1080` HTML decks (`1920px -> 960pt`, factor `0.5`)."""

    VOID_TAGS = {"meta", "link", "img", "br", "hr", "input", "source", "col"}

    def __init__(self) -> None:
        super().__init__()
        self.root = ET.Element("document")
        self.stack: list[ET.Element] = [self.root]

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attrib = {k: (v or "") for k, v in attrs}
        el = ET.SubElement(self.stack[-1], tag.lower(), attrib)
        if tag.lower() not in self.VOID_TAGS:
            self.stack.append(el)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        for idx in range(len(self.stack) - 1, 0, -1):
            if self.stack[idx].tag == t:
                del self.stack[idx:]
                break

    def handle_data(self, data: str) -> None:
        parent = self.stack[-1]
        if len(parent) == 0:
            parent.text = (parent.text or "") + data
        else:
            parent[-1].tail = (parent[-1].tail or "") + data


def run_html_typography_audit_internal(
    html_path: Path,
    min_body_pt: float = 13.5,
    min_footer_pt: float = 10.5,
    max_chars: int = 380,
) -> dict[str, Any]:
    """Enforce identical `pt` legibility & CJK density floors on `1920x1080` HTML decks (`px * 0.5 = pt`)."""
    raw_html = html_path.read_text(encoding="utf-8")
    builder = _HtmlDeckDOMBuilder()
    builder.feed(raw_html)
    doc_root = builder.root

    style_chunks = [el.text for el in doc_root.iter("style") if el.text]
    # On 1920x1080 HTML canvas mapped to 960pt PPT, 1pt = 2.0 HTML px
    css_rules = _parse_css_rules_with_specificity("\n".join(style_chunks), pt_to_px_factor=2.0)

    slides: list[ET.Element] = []
    for el in doc_root.iter():
        classes = set(el.attrib.get("class", "").split())
        if "data-pptx-slide" in el.attrib or "slide" in classes:
            slides.append(el)
    if not slides:
        body_el = doc_root.find(".//body")
        slides = [body_el] if body_el is not None else [doc_root]

    min_body_html_px = min_body_pt * 2.0
    min_footer_html_px = min_footer_pt * 2.0
    slide_reports: list[dict[str, Any]] = []
    total_violations = 0

    for idx, slide_el in enumerate(slides, start=1):
        weighted_sizes: list[tuple[float, int]] = []
        cjk_chars = 0
        violations: list[dict[str, Any]] = []

        def walk_html(
            node: ET.Element,
            lineage: list[tuple[str, str, set[str]]],
            parent_fs: float,
            parent_scale: float,
        ) -> None:
            nonlocal cjk_chars
            if node.tag in ("script", "style"):
                return
            sig = (node.tag, node.attrib.get("id", "").strip(), set(node.attrib.get("class", "").split()))
            cur_lineage = [*lineage, sig]
            cur_fs = _extract_element_font_px(
                node.attrib, cur_lineage, css_rules, parent_fs, pt_to_px_factor=2.0
            ) or parent_fs
            cur_scale = parent_scale * _parse_transform_scale(node.attrib.get("style", ""))
            eff_px = round(cur_fs * cur_scale, 2)
            exempt_sub = node.tag in ("sub", "sup")

            def rec(txt: str) -> None:
                nonlocal cjk_chars
                s = txt.strip()
                if not s:
                    return
                cjk_chars += len(re.findall(r"[\u4e00-\u9fff]", s))
                vis = re.sub(r"\s+", "", s)
                if vis and not exempt_sub:
                    weighted_sizes.append((eff_px, len(vis)))
                    if eff_px < min_footer_html_px:
                        violations.append(
                            {
                                "type": "below_absolute_floor_html",
                                "tag": node.tag,
                                "effective_html_px": eff_px,
                                "ppt_pt": round(eff_px * 0.5, 2),
                                "min_required_pt": min_footer_pt,
                                "snippet": s[:45],
                            }
                        )

            if node.text:
                rec(node.text)
            for ch in node:
                walk_html(ch, cur_lineage, cur_fs, cur_scale)
                if ch.tail:
                    rec(ch.tail)

        walk_html(slide_el, [], 28.0, 1.0)
        med_px = _weighted_median(weighted_sizes)
        slide_id = slide_el.attrib.get("id", f"slide_{idx:02d}")
        is_backup = any(k in slide_id.lower() for k in ("backup", "appendix"))
        eff_body_px = (min_body_html_px - 2.0) if is_backup else min_body_html_px

        if weighted_sizes and med_px < eff_body_px:
            violations.append(
                {
                    "type": "char_weighted_median_too_small_html",
                    "char_weighted_median_html_px": med_px,
                    "median_ppt_pt": round(med_px * 0.5, 2),
                    "min_body_pt": round(eff_body_px * 0.5, 2),
                }
            )
        if cjk_chars > max_chars:
            violations.append({"type": "slide_cjk_density_exceeded", "cjk_chars": cjk_chars, "max_chars": max_chars})

        total_violations += len(violations)
        slide_reports.append(
            {
                "slide": slide_id,
                "passed": len(violations) == 0,
                "char_weighted_median_ppt_pt": round(med_px * 0.5, 2),
                "cjk_chars": cjk_chars,
                "violations": violations,
            }
        )

    return {
        "passed": total_violations == 0,
        "mode": "html_1920x1080",
        "html_file": str(html_path.resolve()),
        "slide_count": len(slide_reports),
        "total_violations": total_violations,
        "slides": slide_reports,
    }


def cmd_audit_typography(args: argparse.Namespace) -> int:
    try:
        if args.html_input:
            summary = run_html_typography_audit_internal(
                Path(args.html_input),
                min_body_pt=args.min_body_px * 0.75,
                min_footer_pt=args.min_footer_px * 0.75,
                max_chars=args.max_chars,
            )
        elif args.svg_dir:
            summary = run_typography_audit_internal(
                Path(args.svg_dir),
                min_body_px=args.min_body_px,
                min_footer_px=args.min_footer_px,
                max_chars=args.max_chars,
            )
        else:
            print("Error: Provide either `--svg-dir` or `--html-input`.", file=sys.stderr)
            return 1
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    out_file = _write_json(args.output, summary)
    if summary["passed"]:
        print(f"Success! All {summary['slide_count']} slide(s) passed typography audit ({summary['mode']}). Report: {out_file}")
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


def _iter_all_shapes(shapes_container: Any):
    """Recursively yield all shapes on a slide, descending into `GroupShape`s (`p:grpSp`)."""
    for shp in shapes_container:
        yield shp
        if hasattr(shp, "shapes"):
            yield from _iter_all_shapes(shp.shapes)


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
        all_shps = list(_iter_all_shapes(slide.shapes))
        for shape in all_shps:
            if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
                text_boxes += 1
                total_chars += len(shape.text_frame.text.strip())
        slides_report.append(
            {
                "slide": idx,
                "shapes_total": len(all_shps),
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
# Subcommand 8: compile-deck (Unified Gate & Post-Task Parity for BOTH `svg` and `html`)
# ---------------------------------------------------------------------------
def cmd_compile_deck(args: argparse.Namespace) -> int:
    out_pptx = Path(args.output).resolve()
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    slides_notes: list[dict[str, str]] = []
    engine_info: dict[str, Any] = {}
    typo_summary: dict[str, Any] = {}
    template_summary: dict[str, Any] | None = None
    has_notes = False

    if args.engine == "html":
        if not args.html_input:
            print("Error: `--html-input <deck.html>` is required when `--engine html` is selected.", file=sys.stderr)
            return 1
        html_path = Path(args.html_input).resolve()
        if not html_path.is_file():
            print(f"Error: HTML input not found: {html_path}", file=sys.stderr)
            return 1

        # 1. Pre-compile HTML Typography & CJK Density Gate (NO gate bypass!)
        typo_summary = run_html_typography_audit_internal(
            html_path,
            min_body_pt=args.min_body_px * 0.75,
            min_footer_pt=args.min_footer_px * 0.75,
            max_chars=args.max_chars,
        )
        if not typo_summary["passed"]:
            rep = _write_json(
                args.report,
                {"passed": False, "stage": "pre_compile_html_typography_gate", "typography_audit": typo_summary},
            )
            print(f"HTML pre-compile typography gate failed. Details written to: {rep}", file=sys.stderr)
            return 1

        # 2. Discover/bootstrap `html-to-pptx` & run `convert.py` (with `uv --with-requirements` fallback)
        try:
            engine_info = discover_or_bootstrap_engine("html-to-pptx", auto_install=True)
        except Exception as exc:
            print(f"Error bootstrapping html-to-pptx: {exc}", file=sys.stderr)
            return 1

        ht_root = Path(engine_info["root"])
        conv_py = ht_root / "convert.py"
        conv_args = [str(html_path), "--out", str(out_pptx), "--no-embed-fonts"]
        if not args.visual_qa:
            conv_args.append("--no-visual-audit")
        rc, out, err = _run_py_script(
            conv_py,
            conv_args,
            engine_root=ht_root,
            required_imports=ENGINE_SPECS["html-to-pptx"]["required_imports"],
        )
        if rc != 0 or not out_pptx.is_file():
            hint = (
                " (Hint: ensure Playwright Chromium is installed via `playwright install chromium`)"
                if "Executable doesn't exist" in (err + out)
                else ""
            )
            print(f"Error converting HTML via html-to-pptx: {err or out}{hint}", file=sys.stderr)
            return 1

        if args.script_md and Path(args.script_md).is_file():
            slides_notes = parse_ssot_speech_script(Path(args.script_md))
            if slides_notes:
                inject_notes_into_pptx(out_pptx, slides_notes)
                has_notes = True

    else:
        # `--engine svg` (`hugohe3/ppt-master`)
        if not args.project_dir:
            print("Error: `--project-dir` is required when `--engine svg` is selected.", file=sys.stderr)
            return 1
        project_dir = Path(args.project_dir).resolve()
        svg_dir = project_dir / "svg_output"
        if not svg_dir.is_dir():
            print(f"Error: Expected SVG directory not found: {svg_dir}", file=sys.stderr)
            return 1

        try:
            engine_info = discover_or_bootstrap_engine("ppt-master", auto_install=True)
        except Exception as exc:
            print(f"Error bootstrapping ppt-master: {exc}", file=sys.stderr)
            return 1

        pm_root = Path(engine_info["root"])
        pm_scripts = pm_root / "scripts"

        # Auto-recover `--template` saved by `init-project` in `primitives/design_tokens.json` if omitted here
        resolved_tpl_str = args.template.strip()
        if not resolved_tpl_str:
            tokens_cand = project_dir / "primitives" / "design_tokens.json"
            if tokens_cand.is_file():
                try:
                    tok_obj = json.loads(tokens_cand.read_text(encoding="utf-8"))
                    if tok_obj.get("template_pptx"):
                        resolved_tpl_str = str(tok_obj["template_pptx"])
                except Exception:
                    pass

        resolved_tpl_file: Path | None = None
        if resolved_tpl_str:
            resolved_tpl_file = Path(resolved_tpl_str).resolve()
            if not resolved_tpl_file.is_file():
                print(f"Error: Template .pptx not found: {resolved_tpl_file}", file=sys.stderr)
                return 1
            try:
                tpl_ws = project_dir / "_imported_template_ws"
                template_summary = import_template_internal(resolved_tpl_file, tpl_ws)
                mat_ws = _stage_template_workspace_strict(pm_root, project_dir, tpl_ws)
                template_summary["materialized_workspace"] = str(mat_ws)
            except Exception as exc:
                print(f"Error importing/materializing official template: {exc}", file=sys.stderr)
                return 1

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

        raw_pptx = (out_pptx.parent / f"{out_pptx.stem}._raw_svg.pptx") if resolved_tpl_file else out_pptx
        compile_args = [str(project_dir), "--quick-generate", "--native-charts-and-tables", "-o", str(raw_pptx)]
        if has_notes:
            compile_args.append("--with-notes")

        c_rc, c_out, c_err = _run_py_script(
            pm_scripts / "svg_to_pptx.py",
            compile_args,
            engine_root=pm_root,
            required_imports=ENGINE_SPECS["ppt-master"]["required_imports"],
        )
        if c_rc != 0 or not raw_pptx.is_file():
            print(f"Error compiling PPTX via svg_to_pptx.py: {c_err or c_out}", file=sys.stderr)
            return 1

        if resolved_tpl_file:
            try:
                graft_info = _graft_compiled_deck_onto_template(raw_pptx, resolved_tpl_file, out_pptx)
                if template_summary is not None:
                    template_summary["ooxml_graft"] = graft_info
            finally:
                if raw_pptx.is_file() and raw_pptx != out_pptx:
                    raw_pptx.unlink(missing_ok=True)

        if slides_notes:
            inject_notes_into_pptx(out_pptx, slides_notes)
            has_notes = True

    # Shared Parallel Post-Compile Pipeline (Runs for BOTH `--engine svg` and `--engine html`!)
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
        "engine_mode": args.engine,
        "engine": engine_info,
        "template_applied": template_summary,
        "output_pptx": str(out_pptx),
        "notes_embedded": has_notes,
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
# Subcommand 11: audit-consistency (Directional %, 2D Table Cells & Row-Attribution Anti-Swap)
# ---------------------------------------------------------------------------
def _read_tex_recursive(tex_path: Path, visited: set[Path] | None = None) -> str:
    if visited is None:
        visited = set()
    resolved = tex_path.resolve()
    if resolved in visited or not resolved.is_file():
        return ""
    visited.add(resolved)
    raw = resolved.read_text(encoding="utf-8", errors="ignore")
    raw = re.sub(r"(?<!\\)%.*", "", raw)

    def _expand(match: re.Match[str]) -> str:
        sub_rel = match.group(1).strip()
        cand = (
            (resolved.parent / sub_rel).with_suffix(".tex")
            if not sub_rel.endswith(".tex")
            else (resolved.parent / sub_rel)
        )
        return "\n" + _read_tex_recursive(cand, visited) + "\n"

    expanded = re.sub(r"\\(?:input|include)\{([^}]+)\}", _expand, raw)
    expanded = re.sub(r"(\d)\{,\}(\d{3})", r"\1,\2", expanded)
    expanded = re.sub(r"(\d)\\[,;](\d{3})", r"\1,\2", expanded)
    return expanded


def _extract_tables_from_markdown(text: str, source_name: str) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    cur: list[list[str]] = []
    for raw in text.splitlines():
        s = raw.strip()
        if s.startswith("|") and s.endswith("|"):
            cells = [re.sub(r"\*\*(.*?)\*\*", r"\1", c.strip()) for c in s.strip("|").split("|")]
            if not all(re.match(r"^:?-{2,}:?$", c) for c in cells):
                cur.append(cells)
        else:
            if len(cur) >= 2:
                tables.append({"source": source_name, "headers": cur[0], "rows": cur[1:]})
            cur = []
    if len(cur) >= 2:
        tables.append({"source": source_name, "headers": cur[0], "rows": cur[1:]})
    return tables


def _expand_latex_multicolumns(row_str: str) -> str:
    """Expand `\\multicolumn{k}{align}{label}` into `k` '&'-separated cells so column indices stay aligned."""
    pattern = re.compile(r"\\multicolumn\{(\d+)\}\{[^}]*\}\{([^{}]*)\}")
    while True:
        m = pattern.search(row_str)
        if not m:
            break
        span = max(1, int(m.group(1)))
        label = m.group(2).strip()
        replacement = " & ".join([label] * span)
        row_str = row_str[: m.start()] + replacement + row_str[m.end() :]
    return row_str


def _extract_tables_from_latex(tex_text: str, source_name: str) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    for m in re.finditer(r"\\begin\{tabular\*?\}\{[^}]*\}(.*?)\\end\{tabular\*?\}", tex_text, flags=re.DOTALL):
        body = re.sub(r"\\(?:toprule|midrule|bottomrule|hline|cmidrule(?:\([^)]*\))?\{[^}]*\}|cline\{[^}]*\})", "", m.group(1))
        rows: list[list[str]] = []
        for raw_row in body.split(r"\\"):
            expanded_r = _expand_latex_multicolumns(raw_row)
            clean_r = re.sub(r"\\(?:textbf|textit|underline|mathrm)\{([^}]*)\}", r"\1", expanded_r)
            clean_r = clean_r.replace("$", "").strip()
            if not clean_r or "&" not in clean_r:
                continue
            rows.append([c.strip() for c in clean_r.split("&")])
        if len(rows) >= 2:
            tables.append({"source": source_name, "headers": rows[0], "rows": rows[1:]})
    return tables


def _read_doc_text_and_tables(path: Path) -> tuple[str, list[dict[str, Any]]]:
    ext = path.suffix.lower()
    if ext == ".tex":
        txt = _read_tex_recursive(path)
        return txt, _extract_tables_from_latex(txt, path.name)
    if ext == ".docx":
        import docx  # type: ignore

        d = docx.Document(str(path))
        chunks = [p.text for p in d.paragraphs if p.text.strip()]
        tables: list[dict[str, Any]] = []
        for t_idx, t in enumerate(d.tables, start=1):
            t_rows: list[list[str]] = []
            for row in t.rows:
                vals = [cell.text.strip() for cell in row.cells]
                t_rows.append(vals)
                chunks.extend(v for v in vals if v)
            if len(t_rows) >= 2:
                tables.append({"source": f"{path.name}#table{t_idx}", "headers": t_rows[0], "rows": t_rows[1:]})
        return "\n".join(chunks), tables
    if ext == ".pdf":
        pymupdf = _load_pymupdf()
        doc = pymupdf.open(str(path))
        chunks: list[str] = []
        pdf_tables: list[dict[str, Any]] = []
        for p_idx, page in enumerate(doc, start=1):
            chunks.append(page.get_text("text"))
            if hasattr(page, "find_tables"):
                try:
                    tf = page.find_tables()
                    for t_idx, tab in enumerate(tf.tables, start=1):
                        extracted = tab.extract() or []
                        cleaned_rows = [
                            [re.sub(r"\s+", " ", (c or "")).strip() for c in row]
                            for row in extracted
                            if any((c or "").strip() for c in row)
                        ]
                        if len(cleaned_rows) >= 2:
                            pdf_tables.append(
                                {
                                    "source": f"{path.name}#p{p_idx}_table{t_idx}",
                                    "headers": cleaned_rows[0],
                                    "rows": cleaned_rows[1:],
                                }
                            )
                except Exception:
                    pass
        doc.close()
        return "\n".join(chunks), pdf_tables
    txt = path.read_text(encoding="utf-8")
    return txt, _extract_tables_from_markdown(txt, path.name)


def _read_pptx_carriers_and_tables(pptx_path: Path) -> tuple[dict[str, str], dict[str, str], list[dict[str, Any]]]:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    slides_map: dict[str, str] = {}
    notes_map: dict[str, str] = {}
    tables: list[dict[str, Any]] = []

    for idx, slide in enumerate(prs.slides, start=1):
        key = f"slide_{idx:02d}"
        s_chunks: list[str] = []
        for shape in _iter_all_shapes(slide.shapes):
            if getattr(shape, "has_text_frame", False):
                txt = shape.text_frame.text.strip()
                if txt:
                    s_chunks.append(txt)
            if getattr(shape, "has_table", False):
                t_rows: list[list[str]] = []
                for row in shape.table.rows:
                    vals = [cell.text.strip() for cell in row.cells]
                    t_rows.append(vals)
                    s_chunks.extend(v for v in vals if v)
                if len(t_rows) >= 2:
                    tables.append({"source": f"{key}_table", "headers": t_rows[0], "rows": t_rows[1:]})
        slides_map[key] = "\n".join(s_chunks)

        n_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            n_txt = slide.notes_slide.notes_text_frame.text.strip()
        notes_map[key] = n_txt
    return slides_map, notes_map, tables


def _build_numeric_equivalence_set(gt_text: str) -> tuple[set[str], list[float]]:
    """Build exact string set + raw float list from Ground Truth."""
    normalized = re.sub(r"(\d),(?=\d{3}\b)", r"\1", gt_text)
    raw_nums = re.findall(r"\b\d+(?:\.\d+)?\b", normalized)
    exact_set: set[str] = set(raw_nums)
    floats: list[float] = []
    for tok in raw_nums:
        try:
            v = float(tok)
            floats.append(v)
            for dec in (1, 2, 3, 4):
                exact_set.add(f"{v:.{dec}f}")
        except ValueError:
            pass
    return exact_set, floats


def _number_matches_gt(num_str: str, is_percent: bool, gt_exact: set[str], gt_floats: list[float]) -> bool:
    """CRITICAL FIX: Strictly directional percentage matching!
    - When `is_percent=True` (e.g. `84.3%` or column `mAP (%)`), match against `84.3` OR `0.843` (`val / 100`).
    - When `is_percent=False` (e.g. `RMSE = 0.25`), match ONLY `0.25` — NEVER `0.25 * 100 = 25`!
    """
    clean = num_str.replace(",", "")
    if clean in gt_exact:
        return True
    try:
        val = float(clean)
    except ValueError:
        return False

    decimals = len(clean.split(".")[1]) if "." in clean else 0
    tol = 0.51 * (10 ** (-decimals)) if decimals > 0 else 0.0

    for gv in gt_floats:
        if abs(val - gv) <= tol:
            return True
        if is_percent and 0.0 < gv <= 1.0:
            if abs((val / 100.0) - gv) <= (tol / 100.0 if tol > 0 else 0.0051):
                return True
    return False


def _normalize_row_label(label: str) -> str:
    return re.sub(r"[\s*_`()-]+", "", label.lower())


def _audit_presentation_tables(
    pres_tables: list[dict[str, Any]],
    gt_tables: list[dict[str, Any]],
    gt_exact: set[str],
    gt_floats: list[float],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Verify 2D presentation table cells against Ground Truth & detect cross-row attribution swaps."""
    pct_col_re = re.compile(r"(%|pct|percent|acc|map|f1|auc|auroc|ndcg|bleu|rouge|rate)", flags=re.IGNORECASE)

    # Index Ground Truth row numbers by normalized row label
    gt_row_index: dict[str, list[float]] = {}
    for tbl in gt_tables:
        for r in tbl["rows"]:
            if not r or not r[0].strip():
                continue
            r_key = _normalize_row_label(r[0])
            if not r_key:
                continue
            nums: list[float] = []
            for cell in r[1:]:
                for tok in re.findall(r"\b\d+(?:\.\d+)?\b", cell.replace(",", "")):
                    try:
                        nums.append(float(tok))
                    except ValueError:
                        pass
            if nums:
                gt_row_index.setdefault(r_key, []).extend(nums)

    mismatched_cells: list[dict[str, Any]] = []
    row_swaps: list[dict[str, Any]] = []

    for tbl in pres_tables:
        headers = tbl["headers"]
        for r in tbl["rows"]:
            if not r:
                continue
            row_label = r[0].strip()
            r_key = _normalize_row_label(row_label)
            for c_idx in range(1, len(r)):
                cell_txt = r[c_idx].strip()
                col_hdr = headers[c_idx] if c_idx < len(headers) else ""
                is_pct_col = bool(pct_col_re.search(col_hdr)) or ("%" in cell_txt)

                for m_num in re.finditer(r"\b(\d+(?:\.\d+)?)\s*(%)?", cell_txt.replace(",", "")):
                    val_s = m_num.group(1)
                    has_pct = is_pct_col or bool(m_num.group(2))
                    # Skip trivial small integers (ranks 1, 2, 3) unless decimal
                    if "." not in val_s and int(val_s) < 10:
                        continue

                    if not _number_matches_gt(val_s, has_pct, gt_exact, gt_floats):
                        mismatched_cells.append(
                            {
                                "table": tbl["source"],
                                "row": row_label,
                                "column": col_hdr,
                                "value": val_s + ("%" if m_num.group(2) else ""),
                            }
                        )
                        continue

                    # Row-attribution check: if `r_key` exists in GT tables, verify `val_s` belongs to `r_key`
                    # rather than being copied from a competing baseline row!
                    if r_key and r_key in gt_row_index:
                        own_floats = gt_row_index[r_key]
                        if not _number_matches_gt(val_s, has_pct, set(), own_floats):
                            other_rows = [
                                ok for ok, ofloats in gt_row_index.items()
                                if ok != r_key and _number_matches_gt(val_s, has_pct, set(), ofloats)
                            ]
                            if other_rows:
                                row_swaps.append(
                                    {
                                        "table": tbl["source"],
                                        "claimed_row": row_label,
                                        "column": col_hdr,
                                        "value": val_s,
                                        "actually_belongs_to_gt_row": other_rows[0],
                                    }
                                )

    return mismatched_cells, row_swaps


def cmd_audit_consistency(args: argparse.Namespace) -> int:
    gt_path = Path(args.ground_truth).resolve()
    if not gt_path.is_file():
        print(f"Error: Ground-truth file not found: {gt_path}", file=sys.stderr)
        return 1

    gt_text, gt_tables = _read_doc_text_and_tables(gt_path)
    carriers: dict[str, dict[str, str]] = {"ground_truth": {gt_path.name: gt_text}}
    pres_tables: list[dict[str, Any]] = []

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
        s_map, n_map, p_tables = _read_pptx_carriers_and_tables(pptx_path)
        carriers["pptx_slides"] = s_map
        carriers["pptx_notes"] = n_map
        pres_tables.extend(p_tables)

    if args.script_docx:
        sc_path = Path(args.script_docx)
        if not sc_path.is_file():
            print(f"Error: Script file not found: {sc_path}", file=sys.stderr)
            return 1
        sc_txt, sc_tables = _read_doc_text_and_tables(sc_path)
        carriers["speech_script"] = {sc_path.name: sc_txt}
        pres_tables.extend(sc_tables)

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

    pct_metric_names = {"MAP", "F1", "BLEU", "ROUGE", "NDCG", "AUROC", "AUC", "ACC", "ACCURACY"}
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
        # Treat explicit `%` OR conventionally percentage-reported ML metrics (>1.0 like `F1 = 79.4`) as percent-capable
        is_pct = bool(pct) or (metric.upper() in pct_metric_names and float(val_str.replace(",", "")) > 1.0)
        if _number_matches_gt(val_str, is_pct, gt_exact, gt_floats):
            verified_anchors.append(f"{metric}={val_str}{pct}")
        else:
            mismatched_anchors.append({"metric": metric, "value": f"{val_str}{pct}"})

    mismatched_table_cells, row_swaps = _audit_presentation_tables(
        pres_tables, gt_tables, gt_exact, gt_floats
    )

    pres_decimals = sorted(set(re.findall(r"\b\d+\.\d{3,4}\b", presentation_blob)))
    unmatched_decimals = [
        d for d in pres_decimals if not _number_matches_gt(d, False, gt_exact, gt_floats)
    ]

    numeric_ok = (
        len(mismatched_anchors) == 0
        and len(mismatched_table_cells) == 0
        and len(row_swaps) == 0
    ) or args.allow_external_benchmarks
    passed = (len(forbidden_hits) == 0) and (len(missing_required) == 0) and numeric_ok

    report = {
        "passed": passed,
        "ground_truth": str(gt_path),
        "carriers_checked": {k: len(v) for k, v in carriers.items()},
        "tables_audited_count": len(pres_tables),
        "forbidden_terms_checked": forbid_terms,
        "forbidden_hits": forbidden_hits,
        "required_terms_checked": require_terms,
        "missing_required_terms": missing_required,
        "verified_metric_and_sample_anchors": verified_anchors,
        "mismatched_metric_or_sample_anchors": mismatched_anchors,
        "mismatched_table_cells": mismatched_table_cells,
        "row_attribution_swaps": row_swaps,
        "unmatched_high_precision_decimals_advisory": unmatched_decimals,
    }
    out_file = _write_json(args.output, report)
    if passed:
        print(
            f"Success! 4-way consistency audit passed ({len(verified_anchors)} anchor(s) & "
            f"{len(pres_tables)} table(s) verified). Report: {out_file}"
        )
        return 0
    print(
        f"Consistency audit FAILED: forbidden={len(forbidden_hits)}, missing={missing_required}, "
        f"mismatched_anchors={mismatched_anchors}, table_errors={len(mismatched_table_cells)}, "
        f"row_swaps={len(row_swaps)}. See: {out_file}",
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

    p_tpl = sub.add_parser("import-template", help="Import an official institutional .pptx template & safe zone.")
    p_tpl.add_argument("--pptx", required=True, help="Path to official institutional .pptx template.")
    p_tpl.add_argument("--workspace-dir", default="", help="Output directory for imported template workspace.")
    p_tpl.add_argument("--output", required=True, help="Output JSON template summary path.")
    p_tpl.set_defaults(func=cmd_import_template)

    p_init = sub.add_parser("init-project", help="Initialize a 16:9 project + adaptive SVG primitives & design tokens.")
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

    p_pdf = sub.add_parser("extract-pdf-manifest", help="Extract raster + vector figures + optional tables + identifiers.")
    p_pdf.add_argument("--pdf", required=True, help="Path to input PDF.")
    p_pdf.add_argument("--pages", required=True, help="1-based page spec, e.g. '1-3,12-15' or 'all'.")
    p_pdf.add_argument("--dpi", type=int, default=220, help="Render DPI (default: 220).")
    p_pdf.add_argument("--min-figure-px", type=int, default=120, help="Min width/height px for raster figure extraction.")
    p_pdf.add_argument(
        "--extract-tables-and-vectors",
        action="store_true",
        help="Also run ppt-master's pdf_to_md.py --render-vector-figures to extract Markdown tables & assets.",
    )
    p_pdf.add_argument("--no-install", action="store_true", help="Do not auto-fetch ppt-master if missing.")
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

    p_typo = sub.add_parser("audit-typography", help="Audit descendant-CSS, scale & XML-tail font sizes (SVG or HTML).")
    p_typo.add_argument("--svg-dir", default="", help="Directory containing 1280x720 SVGs.")
    p_typo.add_argument("--html-input", default="", help="Optional 1920x1080 HTML slide deck to audit.")
    p_typo.add_argument("--min-body-px", type=float, default=18.0, help="Min char-weighted median SVG px (18px = 13.5pt).")
    p_typo.add_argument("--min-footer-px", type=float, default=14.0, help="Hard floor SVG px (14px = 10.5pt).")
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
    p_comp.add_argument("--min-body-px", type=float, default=18.0, help="Min char-weighted median SVG px.")
    p_comp.add_argument("--min-footer-px", type=float, default=14.0, help="Hard floor SVG px.")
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

    p_cons = sub.add_parser("audit-consistency", help="Audit terminology, tables & metric anchors across 4 carriers.")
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
