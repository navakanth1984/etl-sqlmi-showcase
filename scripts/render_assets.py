"""Render high-DPI PNG assets (all 13 inline SVGs + 14 presentation slides) into .export_tmp/."""
from __future__ import annotations

import argparse
import json
import math
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import pymupdf

ROOT = Path(__file__).resolve().parents[1]
CHROME = Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe")
SVG_SOURCES = ("index.html", "presentation.html", "workflows.html")
SVG_RE = re.compile(r"<svg\b[^>]*>.*?</svg>", re.DOTALL | re.IGNORECASE)
VIEWBOX_RE = re.compile(r'viewBox\s*=\s*["\']([^"\']+)["\']', re.IGNORECASE)


def _extract_svgs(root: Path) -> list[tuple[str, int, int, str]]:
    items: list[tuple[str, int, int, str]] = []
    for filename in SVG_SOURCES:
        html = (root / filename).read_text(encoding="utf-8")
        stem = Path(filename).stem
        for idx, match in enumerate(SVG_RE.finditer(html), 1):
            svg = match.group(0)
            vb_match = VIEWBOX_RE.search(svg)
            if vb_match:
                parts = vb_match.group(1).replace(",", " ").split()
                w, h = math.ceil(float(parts[2])), math.ceil(float(parts[3]))
            else:
                w, h = 1000, 320
            # Ensure SVG fills its sized container cleanly without clipping.
            svg = re.sub(r"<svg\b", '<svg style="width:100%;height:100%;display:block"', svg, count=1, flags=re.I)
            items.append((f"{stem}_{idx}.png", w, h, svg))
    return items


def render_svgs(root: Path, out_dir: Path, dpi: int = 300) -> list[dict]:
    """Render every inline SVG across index, presentation, and workflows to 300-DPI PNG."""
    out_dir.mkdir(parents=True, exist_ok=True)
    items = _extract_svgs(root)
    if not items:
        return []
    pad = 16
    page_css = []
    blocks = []
    for idx, (fname, w, h, svg) in enumerate(items, 1):
        pw, ph = w + 2 * pad, h + 2 * pad
        page_css.append(
            f"@page p{idx} {{ size: {pw}px {ph}px; margin: 0; }}\n"
            f".p{idx} {{ page: p{idx}; width: {pw}px; height: {ph}px; padding: {pad}px; background: #0d1526; }}"
        )
        blocks.append(f'<div class="svg-page p{idx}">{svg}</div>')

    doc_html = (
        "<!DOCTYPE html><html><head><meta charset='utf-8'><style>"
        "* { margin: 0; padding: 0; box-sizing: border-box; -webkit-print-color-adjust: exact; print-color-adjust: exact; }\n"
        "body { background: #0d1526; font-family: Inter, 'Segoe UI', system-ui, sans-serif; }\n"
        ".svg-page + .svg-page { break-before: page; }\n"
        + "\n".join(page_css)
        + "</style></head><body>"
        + "\n".join(blocks)
        + "</body></html>"
    )

    manifest = []
    with tempfile.TemporaryDirectory() as td:
        tmp_html = Path(td) / "svgs.html"
        tmp_pdf = Path(td) / "svgs.pdf"
        tmp_html.write_text(doc_html, encoding="utf-8")
        subprocess.run(
            [
                str(CHROME),
                "--headless=new",
                "--disable-gpu",
                "--no-pdf-header-footer",
                f"--print-to-pdf={tmp_pdf}",
                tmp_html.as_uri(),
            ],
            check=True,
            capture_output=True,
            text=True,
        )
        with pymupdf.open(tmp_pdf) as pdf:
            if len(pdf) != len(items):
                raise RuntimeError(f"Expected {len(items)} SVG PDF pages, got {len(pdf)}")
            for page, (fname, _, _, _) in zip(pdf, items):
                pix = page.get_pixmap(dpi=dpi, alpha=False)
                target = out_dir / fname
                pix.save(str(target))
                manifest.append({"file": fname, "path": str(target), "width": pix.width, "height": pix.height})
    return manifest


def render_slides(pdf_path: Path, out_dir: Path, dpi: int = 300) -> list[dict]:
    """Rasterize every page of etl-sqlmi-presentation.pdf to 300-DPI PNG."""
    out_dir.mkdir(parents=True, exist_ok=True)
    if not pdf_path.exists():
        raise FileNotFoundError(f"Presentation PDF not found: {pdf_path}")
    manifest = []
    with pymupdf.open(pdf_path) as pdf:
        for idx, page in enumerate(pdf, 1):
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            fname = f"slide_{idx:02d}.png"
            target = out_dir / fname
            pix.save(str(target))
            manifest.append({"slide": idx, "file": fname, "path": str(target), "width": pix.width, "height": pix.height})
    return manifest


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Render 300-DPI SVG and slide PNGs into .export_tmp/")
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--dpi", type=int, default=300)
    parser.add_argument("--svgs-only", action="store_true")
    args = parser.parse_args(argv)

    root = args.root.resolve()
    tmp_dir = root / ".export_tmp"
    tmp_dir.mkdir(parents=True, exist_ok=True)

    svgs = render_svgs(root, tmp_dir / "svgs", dpi=args.dpi)
    slides = []
    pres_pdf = root / "exports" / "etl-sqlmi-presentation.pdf"
    if not args.svgs_only and pres_pdf.exists():
        slides = render_slides(pres_pdf, tmp_dir / "slides", dpi=args.dpi)

    manifest = {"svgs": svgs, "slides": slides}
    (tmp_dir / "manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    print(f"OK: rendered {len(svgs)} SVGs and {len(slides)} slides at {args.dpi} DPI into {tmp_dir}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
