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
# ]
# ///
"""Unified Orchestrator, Open-Source Engine Bootstrapper & QA CLI for `paper-to-defense-ppt`.

Subcommands:
  1. ensure-engines       : Auto-discover or shallow-clone upstream MIT engines in parallel
                            (`hugohe3/ppt-master`, `Hasasasa/claude-skill-html-to-pptx`, `zarazhangrui/frontend-slides`).
  2. init-project         : Auto-bootstrap `ppt-master` and initialize a canonical 16:9 slide project.
  3. compile-deck         : End-to-end automated pipeline with parallel pre-gates (`svg_quality_checker` +
                            `audit-typography`), native `.pptx` compilation (`svg_to_pptx --with-notes`),
                            and parallel post-tasks (`visual-qa` + `export-script-docx`).
  4. visual-qa            : Cross-platform slide rasterizer (Windows PowerPoint COM or LibreOffice+PyMuPDF)
                            + 2x3 contact-sheet stitcher + off-canvas structural bounds inspector.
  5. extract-pdf-manifest : Render high-DPI PDF pages + dump per-page code/variable identifiers.
  6. audit-typography     : Enforce 1280x720 SVG -> PPT (`px * 0.75 = pt`) font-size floors & CJK caps.
  7. export-script-docx   : Convert Markdown verbatim speech script + Q&A playbook into printable A4 `.docx`.
  8. audit-consistency    : Cross-check dynamic disciplinary terms & statistical anchors across 4 carriers.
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
import statistics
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

# Upstream MIT open-source engines orchestrated on demand
ENGINE_SPECS: dict[str, dict[str, Any]] = {
    "ppt-master": {
        "repo": "https://github.com/hugohe3/ppt-master.git",
        "license": "MIT",
        "env_var": "PPT_MASTER_DIR",
        "marker": "scripts/svg_to_pptx.py",
        "alt_marker": "skills/ppt-master/scripts/svg_to_pptx.py",
        "local_dir_names": ["ppt-master"],
        "description": "SVG -> 100% Native PowerPoint DrawingML, OMML formulas & Speaker Notes",
    },
    "html-to-pptx": {
        "repo": "https://github.com/Hasasasa/claude-skill-html-to-pptx.git",
        "license": "MIT",
        "env_var": "HTML_TO_PPTX_DIR",
        "marker": "convert.py",
        "alt_marker": "convert.py",
        "local_dir_names": ["html-to-editable-pptx", "claude-skill-html-to-pptx", "html-to-pptx"],
        "description": "HTML5 Flexbox/Grid -> Editable PPTX with Chromium/PowerPoint side-by-side audit",
    },
    "frontend-slides": {
        "repo": "https://github.com/zarazhangrui/frontend-slides.git",
        "license": "MIT",
        "env_var": "FRONTEND_SLIDES_DIR",
        "marker": "STYLE_PRESETS.md",
        "alt_marker": "STYLE_PRESETS.md",
        "local_dir_names": ["frontend-slides"],
        "description": "Curated Swiss / Editorial anti-AI-slop slide visual presets",
    },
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
    env_cache = os.environ.get("ACADEMIC_PPT_CACHE_DIR", "").strip()
    if env_cache:
        return Path(env_cache).expanduser().resolve()
    return (Path.home() / ".cache" / "paper-to-defense-ppt" / "engines").resolve()


def _resolve_engine_root(candidate: Path, spec: dict[str, Any]) -> Path | None:
    """Return the directory whose relative `marker` exists (handles flat vs nested skill layouts)."""
    if not candidate.is_dir():
        return None
    marker = spec["marker"]
    alt_marker = spec["alt_marker"]
    if (candidate / marker).exists():
        return candidate.resolve()
    if alt_marker != marker and (candidate / alt_marker).exists():
        # e.g., upstream repo nests `skills/ppt-master/scripts/svg_to_pptx.py`
        nested = (candidate / alt_marker).parent
        while nested != candidate and nested.name != "ppt-master":
            nested = nested.parent
        if (nested / marker).exists():
            return nested.resolve()
    return None


def discover_or_bootstrap_engine(
    engine_key: str,
    auto_install: bool = True,
    cache_root: Path | None = None,
) -> dict[str, Any]:
    """Locate an upstream open-source engine locally, or shallow-clone it automatically if missing."""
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
                "license": spec["license"],
            }

    if not auto_install:
        return {
            "engine": engine_key,
            "status": "missing",
            "root": "",
            "repo": spec["repo"],
            "license": spec["license"],
        }

    if not shutil.which("git"):
        raise RuntimeError(
            f"Engine '{engine_key}' not found locally and `git` is not on PATH to clone {spec['repo']}."
        )

    dest = c_root / spec["local_dir_names"][0]
    dest.parent.mkdir(parents=True, exist_ok=True)
    if dest.exists():
        shutil.rmtree(dest, ignore_errors=True)

    proc = subprocess.run(
        ["git", "clone", "--depth", "1", spec["repo"], str(dest)],
        capture_output=True,
        text=True,
        timeout=180,
    )
    if proc.returncode != 0:
        raise RuntimeError(
            f"Failed to auto-clone {spec['repo']} (exit {proc.returncode}): {proc.stderr.strip()}"
        )

    resolved = _resolve_engine_root(dest, spec)
    if resolved is None:
        raise RuntimeError(
            f"Cloned {spec['repo']} into {dest}, but expected marker '{spec['marker']}' was not found."
        )

    return {
        "engine": engine_key,
        "status": "auto_cloned",
        "root": str(resolved),
        "repo": spec["repo"],
        "license": spec["license"],
    }


def _run_py_script(script_path: Path, script_args: list[str], cwd: Path | None = None) -> tuple[int, str, str]:
    cmd = [sys.executable, str(script_path), *script_args]
    proc = subprocess.run(
        cmd,
        cwd=str(cwd) if cwd else None,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
    )
    return proc.returncode, proc.stdout.strip(), proc.stderr.strip()


# ---------------------------------------------------------------------------
# Subcommand 1: ensure-engines (Parallel Discovery / Auto-Clone)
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
            pool.submit(discover_or_bootstrap_engine, key, not args.no_install, cache_root): key
            for key in requested
        }
        for fut in as_completed(fut_map):
            key = fut_map[fut]
            try:
                info = fut.result()
                # Verify attribution guard for ppt-master if present
                if key == "ppt-master" and info["root"]:
                    guard = Path(info["root"]) / "scripts" / "attribution_guard.py"
                    if guard.is_file():
                        rc, _, err = _run_py_script(guard, [])
                        info["attribution_guard_passed"] = rc == 0
                        if rc != 0:
                            errors.append(f"ppt-master attribution_guard failed: {err}")
                results[key] = info
                if info["status"] == "missing":
                    errors.append(f"Engine '{key}' is missing (run without --no-install to auto-clone).")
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
# Subcommand 2: init-project (Wraps `ppt-master` project_manager.py)
# ---------------------------------------------------------------------------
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
    )
    if rc != 0:
        print(f"Error initializing project via ppt-master: {err or out}", file=sys.stderr)
        return 1

    created = sorted(
        base_dir.glob(f"{args.name}*"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    project_dir = str(created[0].resolve()) if created else str(base_dir)
    payload = {
        "passed": True,
        "engine": pm_info,
        "project_dir": project_dir,
        "format": args.format,
        "stdout": out,
    }
    out_file = _write_json(args.output, payload)
    print(f"Success! Initialized slide project at '{project_dir}' (report: {out_file})")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 4: visual-qa (Windows PowerPoint COM + Cross-Platform Fallback)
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


def run_visual_qa_internal(pptx_path: Path, out_dir: Path, width: int = 1920, height: int = 1080, cols: int = 2) -> dict[str, Any]:
    slides_dir = out_dir / "slides"
    out_dir.mkdir(parents=True, exist_ok=True)
    report = _inspect_pptx_structure(pptx_path)

    renderer_used = "none"
    pngs: list[Path] = []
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

    sheets = _build_contact_sheets(pngs, out_dir, cols=cols)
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
        report = run_visual_qa_internal(pptx_path, out_dir, width=args.width, height=args.height, cols=args.cols)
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
        f"Success! Rendered {len(report['rendered_slides'])} slide(s) via {report['renderer']} "
        f"({len(report['contact_sheets'])} contact sheet(s)). Report: {out_file}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 5: extract-pdf-manifest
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


def cmd_extract_pdf_manifest(args: argparse.Namespace) -> int:
    pdf_path = Path(args.pdf)
    if not pdf_path.is_file():
        print(f"Error: PDF file not found: {pdf_path}", file=sys.stderr)
        return 1

    pymupdf = _load_pymupdf()
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(str(pdf_path))
    try:
        pages = _parse_page_spec(args.pages, len(doc))
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    stop_tokens = {
        "the", "and", "for", "with", "from", "that", "this", "are", "was", "were",
        "table", "figure", "yes", "not", "all", "std", "err", "obs", "model",
    }
    records: list[dict[str, Any]] = []
    zoom = args.dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)

    for pno in pages:
        page = doc[pno - 1]
        pix = page.get_pixmap(matrix=mat, alpha=False)
        img_name = f"{pdf_path.stem}_p{pno:03d}.png"
        img_path = out_dir / img_name
        pix.save(str(img_path))

        raw_text = page.get_text("text") or ""
        clean_text = re.sub(r"\s+", " ", raw_text).strip()
        raw_tokens = re.findall(r"\b[A-Za-z_][A-Za-z0-9_]{2,24}\b", raw_text)
        identifiers: list[str] = []
        seen: set[str] = set()
        for tok in raw_tokens:
            low = tok.lower()
            if low in stop_tokens or low in seen:
                continue
            seen.add(low)
            identifiers.append(tok)
            if len(identifiers) >= 30:
                break

        records.append(
            {
                "page_number": pno,
                "rendered_image": str(img_path.resolve()),
                "width_px": pix.width,
                "height_px": pix.height,
                "embedded_image_count": len(page.get_images(full=True)),
                "char_count": len(clean_text),
                "top_identifiers": identifiers,
                "text_preview": clean_text[:600],
            }
        )

    doc.close()
    manifest = {
        "source_pdf": str(pdf_path.resolve()),
        "dpi": args.dpi,
        "extracted_page_count": len(records),
        "pages": records,
    }
    out_file = _write_json(args.output, manifest)
    print(f"Success! Rendered {len(records)} page(s) to '{out_dir}' and wrote manifest: {out_file}")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 6: audit-typography
# ---------------------------------------------------------------------------
def _extract_font_px(elem: ET.Element, inherited_px: float | None = None) -> float | None:
    fs = elem.attrib.get("font-size")
    style = elem.attrib.get("style", "")
    if not fs and "font-size" in style:
        m = re.search(r"font-size\s*:\s*([0-9.]+)", style)
        if m:
            fs = m.group(1)
    if fs:
        cleaned = re.sub(r"[^0-9.]", "", fs)
        if cleaned:
            return float(cleaned)
    return inherited_px


def _is_sub_or_superscript(elem: ET.Element) -> bool:
    if elem.attrib.get("baseline-shift"):
        return True
    dy = elem.attrib.get("dy", "").strip()
    if dy and dy not in ("0", "0px") and "x" not in elem.attrib:
        return True
    return False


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
        root_fs = _extract_font_px(root, None)

        text_sizes: list[float] = []
        cjk_chars = 0
        ascii_words = 0
        violations: list[dict[str, Any]] = []

        def walk(node: ET.Element, parent_fs: float | None) -> None:
            nonlocal cjk_chars, ascii_words
            cur_fs = _extract_font_px(node, parent_fs)
            tag = node.tag.split("}")[-1]

            if tag in ("text", "tspan"):
                full_str = "".join(node.itertext()).strip() if tag == "text" else (node.text or "").strip()
                own_text = (node.text or "").strip()
                if own_text:
                    cjk_chars += len(re.findall(r"[\u4e00-\u9fff]", own_text))
                    ascii_words += len(re.findall(r"[A-Za-z0-9_.-]+", own_text))

                for child in node:
                    tail = (child.tail or "").strip()
                    if tail:
                        cjk_chars += len(re.findall(r"[\u4e00-\u9fff]", tail))
                        ascii_words += len(re.findall(r"[A-Za-z0-9_.-]+", tail))

                if tag == "text" and full_str and cur_fs is not None:
                    text_sizes.append(cur_fs)
                    if cur_fs < min_footer_px:
                        violations.append(
                            {
                                "type": "below_absolute_floor",
                                "element": "text",
                                "font_px": cur_fs,
                                "ppt_pt": round(cur_fs * 0.75, 2),
                                "min_required_px": min_footer_px,
                                "snippet": full_str[:40],
                            }
                        )
                elif tag == "tspan" and own_text and cur_fs is not None and not _is_sub_or_superscript(node):
                    if cur_fs < min_footer_px:
                        violations.append(
                            {
                                "type": "below_absolute_floor",
                                "element": "tspan",
                                "font_px": cur_fs,
                                "ppt_pt": round(cur_fs * 0.75, 2),
                                "min_required_px": min_footer_px,
                                "snippet": own_text[:40],
                            }
                        )

            for child in node:
                walk(child, cur_fs)

        walk(root, root_fs)

        min_px = min(text_sizes) if text_sizes else 0.0
        max_px = max(text_sizes) if text_sizes else 0.0
        median_px = round(statistics.median(text_sizes), 2) if text_sizes else 0.0
        page_role = root.attrib.get("data-pptx-page-role", "").lower()
        is_backup = any(k in p.stem.lower() for k in ("backup", "appendix")) or page_role in ("appendix", "backup")
        effective_body_floor = max(min_footer_px, min_body_px - 1.0) if is_backup else min_body_px

        if text_sizes and median_px < effective_body_floor:
            violations.append(
                {
                    "type": "median_body_too_small",
                    "median_px": median_px,
                    "median_ppt_pt": round(median_px * 0.75, 2),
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
                "text_node_count": len(text_sizes),
                "min_px": min_px,
                "min_ppt_pt": round(min_px * 0.75, 2),
                "median_px": median_px,
                "median_ppt_pt": round(median_px * 0.75, 2),
                "max_px": max_px,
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
            "min_body_px": min_body_px,
            "min_footer_px": min_footer_px,
            "max_chars": max_chars,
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
        print(f"Success! All {summary['slide_count']} SVG slide(s) passed typography audit. Report: {out_file}")
        return 0
    print(
        f"Audit failed: {summary['total_violations']} typography violation(s) across {summary['slide_count']} slide(s). See: {out_file}",
        file=sys.stderr,
    )
    return 1


# ---------------------------------------------------------------------------
# Subcommand 7: export-script-docx
# ---------------------------------------------------------------------------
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
# Subcommand 3: compile-deck (Automated `ppt-master` + Parallel Gates)
# ---------------------------------------------------------------------------
def cmd_compile_deck(args: argparse.Namespace) -> int:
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

    pm_scripts = Path(pm_info["root"]) / "scripts"
    notes_total = project_dir / "notes" / "total.md"
    has_notes = notes_total.is_file()

    # Step A: Split speaker notes & compact SVG styles
    if has_notes and (pm_scripts / "total_md_split.py").is_file():
        rc, out, err = _run_py_script(pm_scripts / "total_md_split.py", [str(project_dir)])
        if rc != 0:
            print(f"Error splitting notes/total.md: {err or out}", file=sys.stderr)
            return 1

    if (pm_scripts / "compact_svg_styles.py").is_file():
        _run_py_script(pm_scripts / "compact_svg_styles.py", [str(svg_dir), "--inplace"])

    # Step B: Run `ppt-master` SVG geometry checker + our projection typography gate IN PARALLEL
    with ThreadPoolExecutor(max_workers=2) as pool:
        fut_geom = pool.submit(
            _run_py_script,
            pm_scripts / "svg_quality_checker.py",
            [str(project_dir), "--quick-generate", "--canonical-authoring", "--stage", "final", "--json"],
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
            "svg_quality_checker_stderr": geom_err,
            "typography_audit": typo_summary,
        }
        rep = _write_json(args.report, fail_payload)
        print(f"Pre-compile quality gates failed. Details written to: {rep}", file=sys.stderr)
        return 1

    # Step C: Compile 100% native DrawingML + OMML equations + Speaker Notes `.pptx`
    out_pptx = Path(args.output).resolve()
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    compile_args = [str(project_dir), "--quick-generate", "--native-charts-and-tables", "-o", str(out_pptx)]
    if has_notes:
        compile_args.append("--with-notes")

    c_rc, c_out, c_err = _run_py_script(pm_scripts / "svg_to_pptx.py", compile_args)
    if c_rc != 0 or not out_pptx.is_file():
        print(f"Error compiling PPTX via svg_to_pptx.py: {c_err or c_out}", file=sys.stderr)
        return 1

    # Step D: Optional post-build tasks IN PARALLEL (`visual-qa` + `export-script-docx`)
    post_results: dict[str, Any] = {}
    post_errors: list[str] = []
    with ThreadPoolExecutor(max_workers=2) as pool:
        futures: dict[Any, str] = {}
        if args.visual_qa:
            qa_dir = (out_pptx.parent / f"{out_pptx.stem}_qa").resolve()
            futures[pool.submit(run_visual_qa_internal, out_pptx, qa_dir)] = "visual_qa"
        if args.script_md and args.script_docx:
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
        "engine": pm_info,
        "output_pptx": str(out_pptx),
        "notes_embedded": has_notes,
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
# Subcommand 8: audit-consistency
# ---------------------------------------------------------------------------
def _read_doc_text(path: Path) -> str:
    ext = path.suffix.lower()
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


def cmd_audit_consistency(args: argparse.Namespace) -> int:
    gt_path = Path(args.ground_truth)
    if not gt_path.is_file():
        print(f"Error: Ground-truth file not found: {gt_path}", file=sys.stderr)
        return 1

    gt_text = _read_doc_text(gt_path)
    carriers: dict[str, dict[str, str]] = {
        "ground_truth": {gt_path.name: gt_text},
    }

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
        txt
        for c_name, units in carriers.items()
        if c_name != "ground_truth"
        for txt in units.values()
    )
    missing_required = [term for term in require_terms if term not in presentation_blob]

    gt_numbers = set(re.findall(r"\d+(?:\.\d+)?", gt_text.replace(",", "")))
    pres_sample_tokens = sorted(
        set(re.findall(r"N\s*=\s*([0-9,]{2,7})", presentation_blob, flags=re.IGNORECASE))
    )
    unmatched_sample_sizes = [
        tok for tok in pres_sample_tokens if tok.replace(",", "") not in gt_numbers
    ]

    pres_decimals = sorted(set(re.findall(r"\b\d+\.\d{3,4}\b", presentation_blob)))
    unmatched_decimals = [d for d in pres_decimals if d not in gt_numbers]

    passed = (len(forbidden_hits) == 0) and (len(missing_required) == 0)
    report = {
        "passed": passed,
        "ground_truth": str(gt_path.resolve()),
        "carriers_checked": {k: len(v) for k, v in carriers.items()},
        "forbidden_terms_checked": forbid_terms,
        "forbidden_hits": forbidden_hits,
        "required_terms_checked": require_terms,
        "missing_required_terms": missing_required,
        "sample_sizes_in_deck": pres_sample_tokens,
        "sample_sizes_not_in_ground_truth_note": unmatched_sample_sizes,
        "three_plus_decimal_numbers_not_exact_in_ground_truth_note": unmatched_decimals,
    }
    out_file = _write_json(args.output, report)
    if passed:
        print(f"Success! 4-way consistency audit passed (0 forbidden hits, all required phrases present). Report: {out_file}")
        return 0
    print(
        f"Consistency audit failed: forbidden_hits={len(forbidden_hits)}, missing_required={missing_required}. See: {out_file}",
        file=sys.stderr,
    )
    return 1


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="defense_deck_toolkit",
        description="Unified Orchestrator, Open-Source Engine Bootstrapper & QA CLI for paper-to-defense-ppt.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_eng = sub.add_parser("ensure-engines", help="Auto-discover or parallel-clone upstream MIT slide engines.")
    p_eng.add_argument(
        "--engines",
        default="ppt-master",
        help="Comma-separated engines ('ppt-master,html-to-pptx,frontend-slides' or 'all').",
    )
    p_eng.add_argument("--cache-dir", default="", help="Optional cache directory for auto-cloned engines.")
    p_eng.add_argument("--no-install", action="store_true", help="Check local discovery only; do not git clone.")
    p_eng.add_argument("--output", required=True, help="Path to output JSON engine manifest.")
    p_eng.set_defaults(func=cmd_ensure_engines)

    p_init = sub.add_parser("init-project", help="Auto-bootstrap ppt-master and initialize a 16:9 slide project.")
    p_init.add_argument("--name", required=True, help="Project folder base name.")
    p_init.add_argument("--dir", required=True, help="Parent directory for the slide project.")
    p_init.add_argument("--format", default="ppt169", help="Slide format (default: ppt169).")
    p_init.add_argument("--output", required=True, help="Path to output JSON init report.")
    p_init.set_defaults(func=cmd_init_project)

    p_comp = sub.add_parser("compile-deck", help="Run parallel pre-gates + ppt-master native PPTX build + post-QA.")
    p_comp.add_argument("--project-dir", required=True, help="Path to the ppt-master project folder.")
    p_comp.add_argument("--output", required=True, help="Output .pptx file path.")
    p_comp.add_argument("--report", required=True, help="Output JSON compilation & QA summary.")
    p_comp.add_argument("--min-body-px", type=float, default=18.0, help="Minimum median <text> px per slide.")
    p_comp.add_argument("--min-footer-px", type=float, default=14.0, help="Hard floor px for any <text>.")
    p_comp.add_argument("--max-chars", type=int, default=380, help="Max CJK characters per slide.")
    p_comp.add_argument("--visual-qa", action="store_true", help="Run visual rasterization & contact sheets post-build.")
    p_comp.add_argument("--script-md", default="", help="Optional Markdown speech script to compile in parallel.")
    p_comp.add_argument("--script-docx", default="", help="Optional output .docx path for the speech script.")
    p_comp.set_defaults(func=cmd_compile_deck)

    p_vqa = sub.add_parser("visual-qa", help="Render PPTX slides + contact sheets + structural bounds report.")
    p_vqa.add_argument("--pptx", required=True, help="Input .pptx file.")
    p_vqa.add_argument("--out-dir", default="", help="Output QA directory (default: <deck>_qa).")
    p_vqa.add_argument("--width", type=int, default=1920, help="Rendered PNG width (default: 1920).")
    p_vqa.add_argument("--height", type=int, default=1080, help="Rendered PNG height (default: 1080).")
    p_vqa.add_argument("--cols", type=int, default=2, help="Columns per contact sheet (default: 2).")
    p_vqa.add_argument("--output", default="", help="Optional explicit path for qa_report.json.")
    p_vqa.set_defaults(func=cmd_visual_qa)

    p_pdf = sub.add_parser("extract-pdf-manifest", help="Render PDF pages + dump identifier manifest.")
    p_pdf.add_argument("--pdf", required=True, help="Path to input PDF.")
    p_pdf.add_argument("--pages", required=True, help="1-based page spec, e.g. '1-3,12-15' or 'all'.")
    p_pdf.add_argument("--dpi", type=int, required=True, help="Render DPI (e.g. 250).")
    p_pdf.add_argument("--out-dir", required=True, help="Directory to save rendered PNGs.")
    p_pdf.add_argument("--output", required=True, help="Path to output JSON manifest.")
    p_pdf.set_defaults(func=cmd_extract_pdf_manifest)

    p_typo = sub.add_parser("audit-typography", help="Audit SVG projection font sizes & CJK density.")
    p_typo.add_argument("--svg-dir", required=True, help="Directory containing canonical 1280x720 SVGs.")
    p_typo.add_argument("--min-body-px", type=float, required=True, help="Minimum median <text> px per slide (e.g. 18).")
    p_typo.add_argument("--min-footer-px", type=float, required=True, help="Hard floor px for any <text> (e.g. 14).")
    p_typo.add_argument("--max-chars", type=int, required=True, help="Max CJK characters per slide (e.g. 380).")
    p_typo.add_argument("--output", required=True, help="Path to output JSON typography audit report.")
    p_typo.set_defaults(func=cmd_audit_typography)

    p_docx = sub.add_parser("export-script-docx", help="Convert Markdown speech script into printable .docx.")
    p_docx.add_argument("--input", required=True, help="Input Markdown verbatim speech script.")
    p_docx.add_argument("--output", required=True, help="Output .docx file path.")
    p_docx.add_argument("--report", required=True, help="Output JSON export summary path.")
    p_docx.add_argument("--font", default="Microsoft YaHei", help="Primary document font family.")
    p_docx.add_argument("--cpm", type=float, default=195.0, help="Net Chinese chars per minute (default: 195).")
    p_docx.add_argument("--wpm", type=float, default=130.0, help="Net English words per minute (default: 130).")
    p_docx.set_defaults(func=cmd_export_script_docx)

    p_cons = sub.add_parser("audit-consistency", help="Audit terminology & numbers across doc/SVG/PPTX/script.")
    p_cons.add_argument("--ground-truth", required=True, help="Master .docx or .pdf ground-truth file.")
    p_cons.add_argument("--svg-dir", default="", help="Optional SVG directory.")
    p_cons.add_argument("--pptx", default="", help="Optional compiled .pptx deck.")
    p_cons.add_argument("--script-docx", default="", help="Optional .docx or .md speech script.")
    p_cons.add_argument("--forbid", default="", help="Comma-separated project-specific forbidden terms.")
    p_cons.add_argument("--require", default="", help="Comma-separated project-specific required terms.")
    p_cons.add_argument("--output", required=True, help="Path to output JSON consistency report.")
    p_cons.set_defaults(func=cmd_audit_consistency)

    return parser


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
