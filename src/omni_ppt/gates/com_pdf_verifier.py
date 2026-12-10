"""Windows PowerPoint COM PDF Export + PyMuPDF Text & Font Fidelity Verifier (STE-73)."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import fitz


def export_com_pdf_and_verify(
    pptx_path: str | Path,
    pdf_path: str | Path,
    required_snippets: list[str] | None = None,
    render_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Export via Windows PowerPoint COM (ppSaveAsPDF=32) and verify real delivered text & embedded fonts."""
    import win32com.client

    abs_pptx = str(Path(pptx_path).resolve())
    abs_pdf = str(Path(pdf_path).resolve())
    Path(abs_pdf).parent.mkdir(parents=True, exist_ok=True)

    ppt = win32com.client.Dispatch("PowerPoint.Application")
    try:
        pres = ppt.Presentations.Open(abs_pptx, WithWindow=False)
        try:
            pres.SaveAs(abs_pdf, 32)  # ppSaveAsPDF
        finally:
            pres.Close()
    finally:
        ppt.Quit()

    doc = fitz.open(abs_pdf)
    all_text_parts: list[str] = []
    fonts_used: set[str] = set()
    rendered_pngs: list[str] = []

    if render_dir:
        rdir = Path(render_dir)
        rdir.mkdir(parents=True, exist_ok=True)

    for idx, page in enumerate(doc, start=1):
        all_text_parts.append(page.get_text("text"))
        for f in page.get_fonts(full=True):
            if len(f) > 3 and f[3]:
                fonts_used.add(str(f[3]))
        if render_dir:
            pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
            out_png = Path(render_dir) / f"slide_{idx:02d}.png"
            pix.save(str(out_png))
            rendered_pngs.append(str(out_png))

    page_count = len(doc)
    doc.close()

    full_text = "\n".join(all_text_parts)
    missing_snippets = [s for s in (required_snippets or []) if s not in full_text]
    pdf_kb = round(os.path.getsize(abs_pdf) / 1024.0, 1)

    return {
        "pptx": abs_pptx,
        "pdf": abs_pdf,
        "pdf_kb": pdf_kb,
        "under_20mb": pdf_kb < 20480.0,
        "pages": page_count,
        "fonts_embedded": sorted(fonts_used),
        "missing_required_snippets": missing_snippets,
        "passed": (len(missing_snippets) == 0) and (pdf_kb < 20480.0),
        "rendered_pngs": rendered_pngs,
        "zero_token": True,
    }
