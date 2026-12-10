"""Windows PowerPoint COM Export + Visual QA Contact Sheet Generator."""

from __future__ import annotations

import math
import os
import sys

import fitz
from PIL import Image
import win32com.client


def export_and_qa(pptx_path: str, pdf_path: str, qa_png_path: str, cols: int = 3) -> None:
    abs_pptx = os.path.abspath(pptx_path)
    abs_pdf = os.path.abspath(pdf_path)
    os.makedirs(os.path.dirname(abs_pdf), exist_ok=True)
    os.makedirs(os.path.dirname(os.path.abspath(qa_png_path)), exist_ok=True)

    ppt = win32com.client.Dispatch("PowerPoint.Application")
    try:
        pres = ppt.Presentations.Open(abs_pptx, WithWindow=False)
        try:
            pres.SaveAs(abs_pdf, 32)  # ppSaveAsPDF
        finally:
            pres.Close()
    finally:
        ppt.Quit()

    pdf_kb = os.path.getsize(abs_pdf) / 1024.0
    doc = fitz.open(abs_pdf)
    thumbs = []
    for page in doc:
        pix = page.get_pixmap(matrix=fitz.Matrix(0.5, 0.5), alpha=False)
        thumbs.append(Image.frombytes("RGB", [pix.width, pix.height], pix.samples))
    doc.close()

    if not thumbs:
        raise RuntimeError("No slides rendered from exported PDF.")

    w, h = thumbs[0].size
    rows = math.ceil(len(thumbs) / cols)
    grid = Image.new("RGB", (w * cols, h * rows), (12, 14, 24))
    for i, im in enumerate(thumbs):
        grid.paste(im, ((i % cols) * w, (i // cols) * h))
    grid.save(qa_png_path)

    print(f"PDF Exported: {abs_pdf} ({pdf_kb:.1f} KB, {len(thumbs)} slides)")
    print(f"QA Grid Saved: {os.path.abspath(qa_png_path)} ({w*cols}x{h*rows}px)")


if __name__ == "__main__":
    if len(sys.argv) != 4:
        print("Usage: pptx_qa_win.py <input.pptx> <output.pdf> <qa_grid.png>")
        sys.exit(1)
    export_and_qa(sys.argv[1], sys.argv[2], sys.argv[3])
