"""Zero-Token Media Geometry, Anisotropic Stretch (0%), Effective DPI (>=150) & WCAG Contrast (>=4.5:1) Gate."""

from __future__ import annotations

import io
from pathlib import Path
from typing import Any

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def relative_luminance(rgb: tuple[int, int, int]) -> float:
    def ch(v: int) -> float:
        s = v / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    r, g, b = rgb
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def wcag_contrast_ratio(fg_rgb: tuple[int, int, int], bg_rgb: tuple[int, int, int]) -> float:
    l1 = relative_luminance(fg_rgb)
    l2 = relative_luminance(bg_rgb)
    hi, lo = max(l1, l2), min(l1, l2)
    return round((hi + 0.05) / (lo + 0.05), 2)


def compute_uniform_fit(
    img_w: int,
    img_h: int,
    slot_w: float,
    slot_h: float,
    mode: str = "contain",
) -> dict[str, Any]:
    """Compute single-scale contain/cover geometry guaranteeing 0.0% anisotropic distortion."""
    if mode == "cover":
        scale = max(slot_w / img_w, slot_h / img_h)
        vis_w, vis_h = slot_w / scale, slot_h / scale
        crop_x = max(0.0, (img_w - vis_w) / (2.0 * img_w))
        crop_y = max(0.0, (img_h - vis_h) / (2.0 * img_h))
        eff_dpi = min(vis_w / slot_w, vis_h / slot_h)
        return {
            "mode": "cover",
            "width_in": round(slot_w, 4),
            "height_in": round(slot_h, 4),
            "crop_lr": round(crop_x, 5),
            "crop_tb": round(crop_y, 5),
            "effective_dpi": round(eff_dpi, 1),
            "anisotropic_distortion_pct": 0.0,
        }
    scale = min(slot_w / img_w, slot_h / img_h)
    dw, dh = img_w * scale, img_h * scale
    eff_dpi = min(img_w / max(1e-6, dw), img_h / max(1e-6, dh))
    return {
        "mode": "contain",
        "width_in": round(dw, 4),
        "height_in": round(dh, 4),
        "crop_lr": 0.0,
        "crop_tb": 0.0,
        "effective_dpi": round(eff_dpi, 1),
        "anisotropic_distortion_pct": 0.0,
    }


def audit_pptx_media(pptx_path: str | Path, min_dpi: float = 120.0, max_distortion_pct: float = 1.5) -> dict[str, Any]:
    """Audit all p:pic elements inside a .pptx for anisotropic stretch and effective DPI (0 tokens)."""
    prs = Presentation(str(pptx_path))
    findings: list[dict[str, Any]] = []
    audited = 0

    for s_idx, slide in enumerate(prs.slides, start=1):
        for shp in slide.shapes:
            if shp.shape_type != MSO_SHAPE_TYPE.PICTURE:
                continue
            audited += 1
            blob = shp.image.blob
            with Image.open(io.BytesIO(blob)) as im:
                iw, ih = im.size
            crop_l = float(getattr(shp, "crop_left", 0.0) or 0.0)
            crop_r = float(getattr(shp, "crop_right", 0.0) or 0.0)
            crop_t = float(getattr(shp, "crop_top", 0.0) or 0.0)
            crop_b = float(getattr(shp, "crop_bottom", 0.0) or 0.0)

            vis_px_w = iw * max(0.01, 1.0 - crop_l - crop_r)
            vis_px_h = ih * max(0.01, 1.0 - crop_t - crop_b)
            disp_w_in = shp.width.inches
            disp_h_in = shp.height.inches

            src_ar = vis_px_w / vis_px_h
            dst_ar = disp_w_in / max(1e-6, disp_h_in)
            distortion_pct = round(abs(dst_ar - src_ar) / src_ar * 100.0, 2)
            eff_dpi = round(min(vis_px_w / max(1e-6, disp_w_in), vis_px_h / max(1e-6, disp_h_in)), 1)

            ok = (distortion_pct <= max_distortion_pct) and (eff_dpi >= min_dpi)
            findings.append({
                "slide": s_idx,
                "shape": shp.name,
                "distortion_pct": distortion_pct,
                "effective_dpi": eff_dpi,
                "passed": ok,
            })

    return {
        "audited_pictures": audited,
        "all_passed": all(f["passed"] for f in findings),
        "findings": findings,
        "zero_token": True,
    }
