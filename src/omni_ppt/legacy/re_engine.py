"""PDF-to-PPTX Clean-Room Reverse Engineering Engine.

Extracts:
1. Clean Background + Vector Layer via Content Stream filtering (strips BT..ET text
   and extracted foreground image Do operators).
2. Live Foreground Image Components with SMask alpha-channel reconstruction.
3. Font & Encoding Resolution (subset prefix stripping, CMap/CID health check,
   and system font mapping).
4. Native Editable PPTX Text Boxes at exact EMU coordinates.
"""

from __future__ import annotations

import io
import os
import re
from dataclasses import dataclass, field
from typing import Any

import cv2
import fitz  # PyMuPDF
import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Emu, Pt

PT_TO_EMU = 12700

# Map PDF subsetted font names to Windows/Office-compatible font families & weights
FONT_MAP: dict[str, tuple[str, bool]] = {
    "Paperlogy-1Thin": ("Paperlogy 1 Thin", False),
    "Paperlogy-2ExtraLight": ("Paperlogy 2 ExtraLight", False),
    "Paperlogy-3Light": ("Paperlogy 3 Light", False),
    "Paperlogy-4Regular": ("Paperlogy 4 Regular", False),
    "Paperlogy-5Medium": ("Paperlogy 5 Medium", False),
    "Paperlogy-6SemiBold": ("Paperlogy 6 SemiBold", True),
    "Paperlogy-7Bold": ("Paperlogy 7 Bold", True),
    "Paperlogy-8ExtraBold": ("Paperlogy 8 ExtraBold", True),
    "Paperlogy-9Black": ("Paperlogy 9 Black", True),
    "Pretendard-Light": ("Pretendard Light", False),
    "Pretendard-Regular": ("Pretendard", False),
    "Pretendard-Bold": ("Pretendard", True),
    "KoPubWorldDotumMedium": ("KoPubDotum Light", False),
    "Batang": ("Batang", False),
}


@dataclass
class PageStats:
    page_num: int
    total_chars: int = 0
    cid_errors: int = 0
    images_extracted: int = 0
    smasks_merged: int = 0
    vector_components: int = 0
    text_boxes_created: int = 0
    raw_spans_count: int = 0
    fonts_used: set[str] = field(default_factory=set)


def strip_subset_prefix(font_name: str) -> str:
    """Remove 6-letter PDF font subset tag (e.g. 'BCDGEE+Paperlogy-8ExtraBold')."""
    return re.sub(r"^[A-Z]{6}\+", "", font_name)


def resolve_font(pdf_font_name: str) -> tuple[str, bool]:
    """Resolve PDF font name to (Windows font family, is_bold)."""
    clean = strip_subset_prefix(pdf_font_name)
    if clean in FONT_MAP:
        return FONT_MAP[clean]
    if "Paperlogy" in clean:
        is_bold = any(w in clean for w in ("Bold", "Black", "SemiBold", "ExtraBold"))
        return ("Paperlogy", is_bold)
    if "Pretendard" in clean:
        return ("Malgun Gothic", "Bold" in clean)
    return ("Malgun Gothic", "Bold" in clean)


def int_color_to_rgb(color_int: int) -> tuple[int, int, int]:
    """Convert PyMuPDF 24-bit integer color to (R, G, B)."""
    r = (color_int >> 16) & 0xFF
    g = (color_int >> 8) & 0xFF
    b = color_int & 0xFF
    return (r, g, b)


def is_on_slide(bbox: tuple[float, float, float, float], w: float, h: float) -> bool:
    """Return True if bbox intersects the visible slide canvas [0, 0, w, h]."""
    x0, y0, x1, y1 = bbox
    return not (x1 <= 0 or x0 >= w or y1 <= 0 or y0 >= h)


def _strip_content_stream(stream_bytes: bytes, fg_image_names: set[str]) -> bytes:
    """Remove BT..ET text blocks and foreground image Do calls from a PDF content stream."""
    # Remove BT ... ET blocks (handles multiline text operators safely)
    cleaned = re.sub(rb"\bBT\b[\s\S]*?\bET\b", b"", stream_bytes)
    # Remove foreground image XObject invocations: /Name Do
    for name in fg_image_names:
        escaped = re.escape(name.encode("latin1"))
        cleaned = re.sub(rb"/" + escaped + rb"\s+Do\b", b"", cleaned)
    return cleaned


def _render_stream_filtered(
    pdf_path: str, page_idx: int, strip_names: set[str], dpi: int = 144
) -> np.ndarray:
    """Render page with BT..ET text and specified /Name Do operators removed."""
    tmp = fitz.open(pdf_path)
    pg = tmp[page_idx]
    pg.clean_contents()
    for cx in pg.get_contents():
        raw = tmp.xref_stream(cx)
        if raw:
            tmp.update_stream(cx, _strip_content_stream(raw, strip_names))
    for item in tmp.get_page_xobjects(page_idx):
        xx = item[0]
        if tmp.xref_is_stream(xx) and "/Subtype /Form" in tmp.xref_object(xx):
            raw = tmp.xref_stream(xx)
            if raw:
                tmp.update_stream(xx, _strip_content_stream(raw, strip_names))
    zoom = dpi / 72.0
    pix = pg.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3).copy()
    tmp.close()
    return arr


def extract_foreground_images(
    doc: fitz.Document,
    page: fitz.Page,
    pdf_path: str,
    out_dir: str,
    page_idx: int,
) -> tuple[list[dict[str, Any]], set[str], int]:
    """Extract live foreground images with SMask + Difference-Matting alpha recovery.

    Returns:
        (image_components, fg_xobject_names_to_strip, smasks_merged_count)
    """
    w_pt, h_pt = page.rect.width, page.rect.height
    slide_area = w_pt * h_pt
    components: list[dict[str, Any]] = []
    fg_names: set[str] = set()
    smasks_merged = 0

    dpi = 144  # 2x scale (1920x1080)
    scale = dpi / 72.0
    no_text_arr = _render_stream_filtered(pdf_path, page_idx, set(), dpi=dpi)

    # Map xref -> (smask_xref, xobject_name)
    xref_meta: dict[int, tuple[int, str]] = {}
    for img in page.get_images(full=True):
        xref, smask, _, _, _, _, _, name, *_ = img
        xref_meta[xref] = (smask, name)

    # Iterate in exact PDF Z-order (get_image_info order) so overlapping layers stack correctly
    seen_rects: set[tuple[int, int, int, int, int]] = set()
    for info in page.get_image_info(xrefs=True):
        xref = info["xref"]
        if xref <= 0 or xref not in xref_meta:
            continue
        smask, name = xref_meta[xref]
        bbox = tuple(info["bbox"])
        x0, y0, x1, y1 = bbox
        if not is_on_slide(bbox, w_pt, h_pt):
            continue
        area = max(0.0, x1 - x0) * max(0.0, y1 - y0)
        if area >= 0.85 * slide_area:
            continue

        key = (xref, round(x0), round(y0), round(x1), round(y1))
        if key in seen_rects:
            continue
        seen_rects.add(key)

        try:
            # 1. Visibility & Difference-Matting check against page without this XObject
            cx0 = max(0, int(round(x0 * scale)))
            cy0 = max(0, int(round(y0 * scale)))
            cx1 = min(no_text_arr.shape[1], int(round(x1 * scale)))
            cy1 = min(no_text_arr.shape[0], int(round(y1 * scale)))
            if cx1 <= cx0 + 2 or cy1 <= cy0 + 2:
                continue

            without_arr = _render_stream_filtered(
                pdf_path, page_idx, {name} if name else set(), dpi=dpi
            )
            crop_with = no_text_arr[cy0:cy1, cx0:cx1]
            crop_without = without_arr[cy0:cy1, cx0:cx1]
            diff = np.max(
                np.abs(crop_with.astype(np.int16) - crop_without.astype(np.int16)),
                axis=2,
            )
            # If removing this image changes < 0.5% of pixels, it is occluded/invisible
            if float(np.mean(diff > 8)) < 0.005:
                continue

            # 2. Extract raw bitmap (+ SMask if present)
            base_info = doc.extract_image(xref)
            pix = fitz.Pixmap(base_info["image"])
            if smask != 0:
                mask_info = doc.extract_image(smask)
                mask_pix = fitz.Pixmap(mask_info["image"])
                if pix.colorspace and pix.colorspace.n != 3:
                    pix = fitz.Pixmap(fitz.csRGB, pix)
                if mask_pix.colorspace and mask_pix.colorspace.n != 1:
                    mask_pix = fitz.Pixmap(fitz.csGRAY, mask_pix)
                pix = fitz.Pixmap(pix, mask_pix)
                smasks_merged += 1
            elif pix.colorspace and pix.colorspace.n > 3:
                pix = fitz.Pixmap(fitz.csRGB, pix)

            # Check if PDF applied a clipping path or blend mode that alters raw bitmap
            pil_mode = "RGBA" if pix.alpha else "RGB"
            raw_pil = Image.frombytes(pil_mode, [pix.width, pix.height], pix.samples)
            raw_np = np.array(raw_pil.resize((cx1 - cx0, cy1 - cy0), Image.Resampling.BILINEAR))

            use_diff_matte = False
            if pix.alpha:
                alpha_mask = raw_np[:, :, 3] > 180
                if alpha_mask.any():
                    mae = float(np.mean(np.abs(raw_np[:, :, :3][alpha_mask].astype(np.float32) - crop_with[alpha_mask].astype(np.float32))))
                    if mae > 38.0:
                        use_diff_matte = True
            else:
                mae = float(np.mean(np.abs(raw_np.astype(np.float32) - crop_with.astype(np.float32))))
                if mae > 28.0:
                    use_diff_matte = True

            img_path = os.path.join(out_dir, f"p{page_idx+1:02d}_img_{xref}_{len(components)}.png")
            if use_diff_matte:
                # Build exact clipped RGBA component via morphological contour fill on diff mask
                mask_bin = (diff > 6).astype(np.uint8) * 255
                kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
                mask_closed = cv2.morphologyEx(mask_bin, cv2.MORPH_CLOSE, kernel)
                contours, _ = cv2.findContours(mask_closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
                alpha_ch = np.zeros_like(mask_bin)
                if contours:
                    cv2.drawContours(alpha_ch, contours, -1, 255, thickness=cv2.FILLED)
                else:
                    alpha_ch[:] = 255
                rgba = np.dstack([crop_with, alpha_ch])
                Image.fromarray(rgba, mode="RGBA").save(img_path)
                bbox = (cx0 / scale, cy0 / scale, cx1 / scale, cy1 / scale)
            else:
                pix.save(img_path)

            components.append(
                {
                    "path": img_path,
                    "bbox": bbox,
                    "xref": xref,
                    "has_alpha": (smask != 0) or use_diff_matte,
                }
            )
            if name:
                fg_names.add(name)
        except Exception:
            continue

    return components, fg_names, smasks_merged


def render_clean_background(
    pdf_path: str,
    page_idx: int,
    fg_names: set[str],
    out_path: str,
    dpi: int = 192,
) -> None:
    """Render page background + vectors with all text (BT..ET) and foreground images stripped."""
    temp_doc = fitz.open(pdf_path)
    page = temp_doc[page_idx]
    page.clean_contents()
    for content_xref in page.get_contents():
        raw = temp_doc.xref_stream(content_xref)
        if raw:
            temp_doc.update_stream(content_xref, _strip_content_stream(raw, fg_names))

    # Also strip BT..ET inside Form XObjects referenced by this page
    for item in temp_doc.get_page_xobjects(page_idx):
        xobj_xref = item[0]
        if temp_doc.xref_is_stream(xobj_xref):
            xobj_str = temp_doc.xref_object(xobj_xref)
            if "/Subtype /Form" in xobj_str:
                raw = temp_doc.xref_stream(xobj_xref)
                if raw:
                    temp_doc.update_stream(xobj_xref, _strip_content_stream(raw, fg_names))

    zoom = dpi / 72.0
    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
    pix.save(out_path)
    temp_doc.close()


def extract_text_spans(page: fitz.Page) -> list[dict[str, Any]]:
    """Extract visible on-slide text spans with font, size, color, and bbox."""
    w_pt, h_pt = page.rect.width, page.rect.height
    spans_out: list[dict[str, Any]] = []

    # Pre-render page at 1x (960x540) to detect invisible/outlined text color mismatches
    pix = page.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

    td = page.get_text("dict")
    for block in td.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                text = span.get("text", "")
                if not text.strip():
                    continue
                bbox = tuple(span["bbox"])
                if not is_on_slide(bbox, w_pt, h_pt):
                    continue

                rgb = int_color_to_rgb(span.get("color", 0))
                # If PDF reports pure black (0,0,0) on a tiny/outlined glyph (like page number),
                # sample brightest pixel inside bbox if background is dark.
                if rgb == (0, 0, 0):
                    x0, y0, x1, y1 = [max(0, int(v)) for v in bbox]
                    x1 = min(pix.width, max(x0 + 1, x1))
                    y1 = min(pix.height, max(y0 + 1, y1))
                    crop = img.crop((x0, y0, x1, y1))
                    extrema = crop.getextrema()
                    bright = (extrema[0][1], extrema[1][1], extrema[2][1])
                    if sum(bright) > 300:
                        rgb = bright

                font_family, is_bold = resolve_font(span.get("font", ""))
                spans_out.append(
                    {
                        "text": text,
                        "bbox": bbox,
                        "font": font_family,
                        "raw_font": strip_subset_prefix(span.get("font", "")),
                        "bold": is_bold,
                        "size": span.get("size", 12.0),
                        "rgb": rgb,
                    }
                )
    return spans_out


def group_spans_into_lines(spans: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Merge adjacent same-line spans (e.g. mixed-color sentences) into multi-run text boxes."""
    if not spans:
        return []
    ordered = sorted(spans, key=lambda s: (round(s["bbox"][1] / 4.0), s["bbox"][0]))
    groups: list[list[dict[str, Any]]] = []
    for sp in ordered:
        placed = False
        sx0, sy0, sx1, sy1 = sp["bbox"]
        for grp in groups:
            last = grp[-1]
            lx0, ly0, lx1, ly1 = last["bbox"]
            # Same horizontal line and close enough to be part of one sentence/phrase
            max_sz = max(sp["size"], last["size"])
            if abs(sy0 - ly0) <= max(4.0, max_sz * 0.25) and -4.0 <= (sx0 - lx1) <= max_sz * 0.75:
                grp.append(sp)
                placed = True
                break
        if not placed:
            groups.append([sp])

    merged_lines: list[dict[str, Any]] = []
    for grp in groups:
        x0 = min(s["bbox"][0] for s in grp)
        y0 = min(s["bbox"][1] for s in grp)
        x1 = max(s["bbox"][2] for s in grp)
        y1 = max(s["bbox"][3] for s in grp)
        runs: list[dict[str, Any]] = []
        for idx, s in enumerate(grp):
            txt = s["text"]
            if idx > 0:
                gap = s["bbox"][0] - grp[idx - 1]["bbox"][2]
                prev_txt = grp[idx - 1]["text"]
                if gap > s["size"] * 0.22 and not prev_txt.endswith(" ") and not txt.startswith(" "):
                    txt = " " + txt
            runs.append(
                {
                    "text": txt,
                    "font": s["font"],
                    "bold": s["bold"],
                    "size": s["size"],
                    "rgb": s["rgb"],
                }
            )
        merged_lines.append({"bbox": (x0, y0, x1, y1), "runs": runs})
    return merged_lines


def extract_vector_components(
    page: fitz.Page,
    bg_arr: np.ndarray,
    out_dir: str,
    page_idx: int,
    fg_img_bboxes: list[tuple[float, float, float, float]],
    dpi: int = 192,
) -> tuple[list[dict[str, Any]], np.ndarray]:
    """Cluster vector drawings into movable RGBA icon/shape components and inpaint bg_arr."""
    w_pt, h_pt = page.rect.width, page.rect.height
    slide_area = w_pt * h_pt
    scale = dpi / 72.0
    drawings = page.get_drawings()

    rects: list[tuple[float, float, float, float]] = []
    for d in drawings:
        r = d["rect"]
        bbox = (r.x0, r.y0, r.x1, r.y1)
        if not is_on_slide(bbox, w_pt, h_pt):
            continue
        # Skip off-canvas or full-slide background rects
        area = max(0.0, r.width) * max(0.0, r.height)
        if area >= 0.70 * slide_area:
            continue
        # Skip tiny bottom page-number glyph outlines
        if r.y0 > h_pt - 30 and r.width < 20 and r.height < 20:
            continue
        # Skip drawings inside already-extracted foreground image bboxes
        cx, cy = (r.x0 + r.x1) / 2.0, (r.y0 + r.y1) / 2.0
        if any(ix0 <= cx <= ix1 and iy0 <= cy <= iy1 for (ix0, iy0, ix1, iy1) in fg_img_bboxes):
            continue
        rects.append(bbox)

    if not rects:
        return [], bg_arr

    # Union-Find spatial clustering (merge vector strokes within 6pt of each other)
    n = len(rects)
    parent = list(range(n))

    def find(x: int) -> int:
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a: int, b: int) -> None:
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[ra] = rb

    pad = 6.0
    for i in range(n):
        ax0, ay0, ax1, ay1 = rects[i]
        for j in range(i + 1, n):
            bx0, by0, bx1, by1 = rects[j]
            if not (ax1 + pad < bx0 or bx1 + pad < ax0 or ay1 + pad < by0 or by1 + pad < ay0):
                union(i, j)

    clusters: dict[int, list[tuple[float, float, float, float]]] = {}
    for i in range(n):
        clusters.setdefault(find(i), []).append(rects[i])

    vec_components: list[dict[str, Any]] = []
    bg_cleaned = bg_arr.copy()
    bh, bw = bg_cleaned.shape[:2]

    for cid, items in clusters.items():
        x0 = max(0.0, min(b[0] for b in items) - 2.0)
        y0 = max(0.0, min(b[1] for b in items) - 2.0)
        x1 = min(w_pt, max(b[2] for b in items) + 2.0)
        y1 = min(h_pt, max(b[3] for b in items) + 2.0)
        cw, ch = x1 - x0, y1 - y0
        # Focus on distinct icons/badges/bars (skip huge layout frames > 55% of slide)
        if cw < 10 or ch < 10 or (cw * ch) >= 0.45 * slide_area:
            continue

        px0, py0 = max(0, int(round(x0 * scale))), max(0, int(round(y0 * scale)))
        px1, py1 = min(bw, int(round(x1 * scale))), min(bh, int(round(y1 * scale)))
        if px1 <= px0 + 4 or py1 <= py0 + 4:
            continue

        crop = bg_arr[py0:py1, px0:px1]
        # Estimate local background color from 1px outer border of the crop
        border_pixels = np.concatenate(
            [crop[0, :], crop[-1, :], crop[:, 0], crop[:, -1]], axis=0
        )
        bg_color = np.median(border_pixels, axis=0)
        dist = np.max(np.abs(crop.astype(np.float32) - bg_color.astype(np.float32)), axis=2)
        if float(np.mean(dist > 18)) < 0.03:
            continue

        # Alpha matte from distance to local border color
        alpha = np.clip((dist - 10.0) * (255.0 / 24.0), 0, 255).astype(np.uint8)
        rgba = np.dstack([crop, alpha])
        vpath = os.path.join(out_dir, f"p{page_idx+1:02d}_vec_{len(vec_components)}.png")
        Image.fromarray(rgba, mode="RGBA").save(vpath)

        # Cleanly inpaint the extracted vector icon out of bg_cleaned
        inpaint_mask = np.zeros((bh, bw), dtype=np.uint8)
        inpaint_mask[py0:py1, px0:px1] = (alpha > 20).astype(np.uint8) * 255
        kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))
        inpaint_mask[py0:py1, px0:px1] = cv2.dilate(inpaint_mask[py0:py1, px0:px1], kernel)
        bg_cleaned = cv2.inpaint(bg_cleaned, inpaint_mask, 3, cv2.INPAINT_TELEA)

        vec_components.append({"path": vpath, "bbox": (x0, y0, x1, y1)})

    return vec_components, bg_cleaned


def convert_pdf_to_pptx(
    pdf_path: str,
    pptx_path: str,
    assets_dir: str,
    mode: str = "re",
) -> list[PageStats]:
    """Convert PDF to editable PPTX.

    Args:
        mode: 'naive' (raw image + text without background separation) or
              're' (full Content-Stream background separation + SMask + font resolution).
    """
    os.makedirs(assets_dir, exist_ok=True)
    os.makedirs(os.path.dirname(pptx_path), exist_ok=True)

    doc = fitz.open(pdf_path)
    w_pt, h_pt = doc[0].rect.width, doc[0].rect.height

    prs = Presentation()
    prs.slide_width = Emu(round(w_pt * PT_TO_EMU))
    prs.slide_height = Emu(round(h_pt * PT_TO_EMU))
    blank_layout = prs.slide_layouts[6]

    stats_list: list[PageStats] = []

    for idx, page in enumerate(doc):
        slide = prs.slides.add_slide(blank_layout)
        st = PageStats(page_num=idx + 1)

        if mode == "re":
            fg_imgs, fg_names, smasks_merged = extract_foreground_images(
                doc, page, pdf_path, assets_dir, idx
            )
            st.images_extracted = len(fg_imgs)
            st.smasks_merged = smasks_merged

            bg_path = os.path.join(assets_dir, f"p{idx+1:02d}_bg.png")
            render_clean_background(pdf_path, idx, fg_names, bg_path, dpi=192)

            # Extract vector icon/shape clusters as movable RGBA components & inpaint bg
            bg_pil = Image.open(bg_path).convert("RGB")
            fg_bboxes = [im["bbox"] for im in fg_imgs]
            vec_imgs, bg_cleaned_arr = extract_vector_components(
                page, np.array(bg_pil), assets_dir, idx, fg_bboxes, dpi=192
            )
            st.vector_components = len(vec_imgs)
            if vec_imgs:
                Image.fromarray(bg_cleaned_arr, mode="RGB").save(bg_path)

            slide.shapes.add_picture(
                bg_path, Emu(0), Emu(0), prs.slide_width, prs.slide_height
            )

            for vc in vec_imgs:
                x0, y0, x1, y1 = vc["bbox"]
                slide.shapes.add_picture(
                    vc["path"],
                    Emu(round(x0 * PT_TO_EMU)),
                    Emu(round(y0 * PT_TO_EMU)),
                    Emu(round((x1 - x0) * PT_TO_EMU)),
                    Emu(round((y1 - y0) * PT_TO_EMU)),
                )

            for im in fg_imgs:
                x0, y0, x1, y1 = im["bbox"]
                slide.shapes.add_picture(
                    im["path"],
                    Emu(round(x0 * PT_TO_EMU)),
                    Emu(round(y0 * PT_TO_EMU)),
                    Emu(round((x1 - x0) * PT_TO_EMU)),
                    Emu(round((y1 - y0) * PT_TO_EMU)),
                )
        else:
            # Naive mode: raw images without SMask or background render
            for info in page.get_image_info(xrefs=True):
                xref = info["xref"]
                if xref <= 0:
                    continue
                bbox = info["bbox"]
                if not is_on_slide(bbox, w_pt, h_pt):
                    continue
                raw = doc.extract_image(xref)
                p = os.path.join(assets_dir, f"naive_p{idx+1:02d}_{xref}.{raw['ext']}")
                with open(p, "wb") as f:
                    f.write(raw["image"])
                x0, y0, x1, y1 = bbox
                slide.shapes.add_picture(
                    p,
                    Emu(round(x0 * PT_TO_EMU)),
                    Emu(round(y0 * PT_TO_EMU)),
                    Emu(round((x1 - x0) * PT_TO_EMU)),
                    Emu(round((y1 - y0) * PT_TO_EMU)),
                )
                st.images_extracted += 1

        # Add editable native text boxes (grouped into multi-run same-line paragraphs)
        raw_spans = extract_text_spans(page)
        st.raw_spans_count = len(raw_spans)
        for sp in raw_spans:
            st.total_chars += len(sp["text"])
            st.cid_errors += len(re.findall(r"\(cid:\d+\)|\ufffd", sp["text"]))
            st.fonts_used.add(sp["raw_font"])

        lines = group_spans_into_lines(raw_spans)
        for ln in lines:
            x0, y0, x1, y1 = ln["bbox"]
            width_emu = Emu(round(((x1 - x0) + 10.0) * PT_TO_EMU))
            height_emu = Emu(round(((y1 - y0) + 2.0) * PT_TO_EMU))
            tb = slide.shapes.add_textbox(
                Emu(round(x0 * PT_TO_EMU)),
                Emu(round(y0 * PT_TO_EMU)),
                width_emu,
                height_emu,
            )
            tf = tb.text_frame
            tf.word_wrap = False
            tf.margin_left = Emu(0)
            tf.margin_right = Emu(0)
            tf.margin_top = Emu(0)
            tf.margin_bottom = Emu(0)
            tf.vertical_anchor = MSO_ANCHOR.TOP

            p = tf.paragraphs[0]
            for r_info in ln["runs"]:
                run = p.add_run()
                run.text = r_info["text"]
                run.font.name = r_info["font"]
                run.font.size = Pt(r_info["size"])
                run.font.bold = r_info["bold"]
                run.font.color.rgb = RGBColor(*r_info["rgb"])
            st.text_boxes_created += 1

        stats_list.append(st)

    prs.save(pptx_path)
    doc.close()
    return stats_list
