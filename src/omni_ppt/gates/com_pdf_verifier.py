"""Windows PowerPoint COM PDF Export + PyMuPDF Text, Font & Line-Overlap Verifier (STE-73)."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import fitz


def detect_pdf_text_overlaps(pdf_path: str | Path, min_overlap_pt: float = 4.0) -> list[dict[str, Any]]:
    """Detect real rendered text-line collisions (e.g., chart axis label vs legend overlap) in a PDF (0 tokens)."""
    doc = fitz.open(str(pdf_path))
    overlaps: list[dict[str, Any]] = []
    for p_idx, page in enumerate(doc, start=1):
        lines: list[tuple[tuple[float, float, float, float], str]] = []
        d = page.get_text("dict")
        for blk in d.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                txt = "".join(sp.get("text", "") for sp in ln.get("spans", [])).strip()
                if txt:
                    lines.append((tuple(ln["bbox"]), txt))

        for i in range(len(lines)):
            ax1, ay1, ax2, ay2 = lines[i][0]
            for j in range(i + 1, len(lines)):
                bx1, by1, bx2, by2 = lines[j][0]
                ox = min(ax2, bx2) - max(ax1, bx1)
                oy = min(ay2, by2) - max(ay1, by1)
                if ox >= min_overlap_pt and oy >= min_overlap_pt:
                    overlaps.append({
                        "page": p_idx,
                        "overlap_x_pt": round(ox, 2),
                        "overlap_y_pt": round(oy, 2),
                        "text_a": lines[i][1][:40],
                        "text_b": lines[j][1][:40],
                    })
    doc.close()
    return overlaps


def export_com_pdf_and_verify(
    pptx_path: str | Path,
    pdf_path: str | Path,
    required_snippets: list[str] | None = None,
    render_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Export via Windows PowerPoint COM (ppSaveAsPDF=32) and verify delivered text, fonts, and zero overlaps."""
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
        Path(render_dir).mkdir(parents=True, exist_ok=True)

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

    overlaps = detect_pdf_text_overlaps(abs_pdf)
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
        "text_overlaps": overlaps,
        "passed": (len(missing_snippets) == 0) and (len(overlaps) == 0) and (pdf_kb < 20480.0),
        "rendered_pngs": rendered_pngs,
        "zero_token": True,
    }
