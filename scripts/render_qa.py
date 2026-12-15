# -*- coding: utf-8 -*-
"""
Render a .pptx deck to per-slide PNGs for visual QA.
- On Windows: uses Microsoft PowerPoint COM for exact STKaiti (华文楷体) glyph metrics.
- Fallback (Linux/macOS or no PowerPoint): uses LibreOffice `soffice --headless --convert-to pdf`.

Usage:
    python scripts/render_qa.py deck.pptx ./qa_png --dpi 150
    python scripts/render_qa.py deck.pptx ./qa_png --pages 1,3,12
"""

import argparse
import platform
import shutil
import subprocess
import sys
from pathlib import Path
import pymupdf


def export_pdf_windows_ppt(pptx_path: Path, pdf_path: Path) -> bool:
    if platform.system() != "Windows":
        return False
    ps_script = (
        f'$app = New-Object -ComObject PowerPoint.Application; '
        f'$pres = $app.Presentations.Open("{pptx_path}", $true, $false, $false); '
        f'$pres.SaveAs("{pdf_path}", 32); '
        f'$pres.Close(); $app.Quit()'
    )
    res = subprocess.run(
        ["powershell", "-NoProfile", "-Command", ps_script],
        capture_output=True, text=True
    )
    return res.returncode == 0 and pdf_path.exists()


def export_pdf_libreoffice(pptx_path: Path, out_dir: Path) -> Path:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("Neither PowerPoint COM nor LibreOffice `soffice` is available.")
    res = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        capture_output=True, text=True
    )
    if res.returncode != 0:
        raise RuntimeError(f"LibreOffice export failed: {res.stderr}")
    return out_dir / (pptx_path.stem + ".pdf")


def render_pptx_to_pngs(pptx_path: Path, out_dir: Path, dpi: int = 150, pages=None):
    pptx_path = pptx_path.resolve()
    out_dir = out_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / (pptx_path.stem + ".pdf")

    if not export_pdf_windows_ppt(pptx_path, pdf_path):
        pdf_path = export_pdf_libreoffice(pptx_path, out_dir)

    doc = pymupdf.open(str(pdf_path))
    total = len(doc)
    target_pages = pages if pages else list(range(1, total + 1))
    rendered = []
    for p in target_pages:
        if 1 <= p <= total:
            out_png = out_dir / f"slide_{p:02d}.png"
            doc[p - 1].get_pixmap(dpi=dpi).save(str(out_png))
            rendered.append(out_png)
    doc.close()
    print(f"Rendered {len(rendered)} / {total} slides -> {out_dir}")
    return rendered


def main():
    ap = argparse.ArgumentParser(description="Export PPTX to PDF and render per-slide QA PNGs.")
    ap.add_argument("pptx", help="Input .pptx path")
    ap.add_argument("out_dir", help="Output PNG directory")
    ap.add_argument("--dpi", type=int, default=150, help="Render DPI (default 150)")
    ap.add_argument("--pages", default="", help="Optional comma-separated 1-based page numbers, e.g. 1,5,12")
    args = ap.parse_args()
    pages = [int(x.strip()) for x in args.pages.split(",") if x.strip()] if args.pages else None
    render_pptx_to_pngs(Path(args.pptx), Path(args.out_dir), dpi=args.dpi, pages=pages)


if __name__ == "__main__":
    main()
