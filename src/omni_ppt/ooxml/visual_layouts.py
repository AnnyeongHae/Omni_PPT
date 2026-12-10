"""v1.2.0 Visual Craft Layouts: full_bleed_hero (a:gradFill scrim), cutout_feature, and device_mockup."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Callable

from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from omni_ppt.gates.media_gate import compute_uniform_fit
from omni_ppt.ooxml.native_showcase_builder import (
    ACCENT,
    BORDER,
    CARD_BG,
    INK,
    MUTED,
    NAVY,
    NS_A,
    TEAL,
    _add_native_bullet,
    _set_cjk_font,
)

WHITE = RGBColor(255, 255, 255)
SOFT_LIGHT = RGBColor(225, 232, 242)


def _apply_horizontal_scrim_gradfill(shape: Any, hex_rgb: str = "14213D", left_alpha_pct: int = 92, right_alpha_pct: int = 12) -> None:
    """Inject native OOXML a:gradFill scrim (opaque left -> translucent right) for guaranteed text contrast."""
    sp_pr = shape._element.spPr
    for tag in ("solidFill", "noFill", "gradFill"):
        old = sp_pr.find(f"{{{NS_A}}}{tag}")
        if old is not None:
            sp_pr.remove(old)

    grad = etree.Element(f"{{{NS_A}}}gradFill")
    gs_lst = etree.SubElement(grad, f"{{{NS_A}}}gsLst")
    for pos, alpha_pct in [("0", left_alpha_pct), ("55000", max(35, left_alpha_pct - 25)), ("100000", right_alpha_pct)]:
        gs = etree.SubElement(gs_lst, f"{{{NS_A}}}gs", pos=pos)
        srgb = etree.SubElement(gs, f"{{{NS_A}}}srgbClr", val=hex_rgb)
        etree.SubElement(srgb, f"{{{NS_A}}}alpha", val=str(alpha_pct * 1000))
    etree.SubElement(grad, f"{{{NS_A}}}lin", ang="0", scaled="1")

    # Insert gradFill strictly right after prstGeom (before a:ln) per OOXML CT_ShapeProperties schema order
    prst = sp_pr.find(f"{{{NS_A}}}prstGeom")
    if prst is not None:
        sp_pr.insert(list(sp_pr).index(prst) + 1, grad)
    else:
        sp_pr.append(grad)


def _place_picture_uniform(slide: Any, img_path: Path, x: float, y: float, w: float, h: float, mode: str = "contain") -> None:
    if not img_path.exists():
        return
    with Image.open(img_path) as im:
        iw, ih = im.size
    fit = compute_uniform_fit(iw, ih, w, h, mode=mode)
    dx = x + (w - fit["width_in"]) / 2.0
    dy = y + (h - fit["height_in"]) / 2.0
    pic = slide.shapes.add_picture(str(img_path), Inches(dx), Inches(dy), width=Inches(fit["width_in"]), height=Inches(fit["height_in"]))
    if mode == "cover":
        pic.crop_left = fit["crop_lr"]
        pic.crop_right = fit["crop_lr"]
        pic.crop_top = fit["crop_tb"]
        pic.crop_bottom = fit["crop_tb"]


def render_full_bleed_hero(slide: Any, blk: dict[str, Any], R: Callable[[str], str]) -> None:
    """Full-bleed cover image -> native a:gradFill scrim -> crisp white editorial typography."""
    # Remove default top title placeholder text so full-bleed controls the entire canvas cleanly
    for shp in list(slide.shapes):
        if shp.is_placeholder and shp.has_text_frame:
            shp.text_frame.text = ""
        elif shp.has_text_frame and "Slide " not in shp.text_frame.text:
            shp.text_frame.text = ""

    img_path = Path(blk["image_path"])
    _place_picture_uniform(slide, img_path, 0.0, 0.0, 13.333, 7.5, mode="cover")

    scrim = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(13.333), Inches(7.5))
    scrim.line.fill.background()
    _apply_horizontal_scrim_gradfill(scrim, hex_rgb="14213D", left_alpha_pct=94, right_alpha_pct=18)

    tb = slide.shapes.add_textbox(Inches(0.85), Inches(1.55), Inches(6.8), Inches(4.6))
    tb.text_frame.word_wrap = True
    rk = tb.text_frame.paragraphs[0].add_run()
    rk.text = R(blk.get("kicker", "FULL-BLEED HERO  ·  NATIVE a:gradFill SCRIM"))
    _set_cjk_font(rk, 12, bold=True, color=RGBColor(240, 148, 108))

    p1 = tb.text_frame.add_paragraph()
    p1.space_before = Pt(14)
    rh = p1.add_run()
    rh.text = R(blk["headline"])
    _set_cjk_font(rh, 30, bold=True, color=WHITE)

    p2 = tb.text_frame.add_paragraph()
    p2.space_before = Pt(16)
    rb = p2.add_run()
    rb.text = R(blk["body"])
    _set_cjk_font(rb, 15, bold=False, color=SOFT_LIGHT)

    if blk.get("source"):
        p3 = tb.text_frame.add_paragraph()
        p3.space_before = Pt(22)
        rs = p3.add_run()
        rs.text = f"Verified: {R(blk['source'])}"
        _set_cjk_font(rs, 11, bold=True, color=RGBColor(168, 224, 226))


def render_cutout_feature(slide: Any, blk: dict[str, Any], R: Callable[[str], str]) -> None:
    """Dark navy editorial canvas showcasing a transparent RGBA cutout PNG with zero bounding box."""
    panel = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(1.62), Inches(11.9), Inches(5.12))
    panel.adjustments[0] = 0.04
    panel.fill.solid()
    panel.fill.fore_color.rgb = NAVY
    panel.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(1.15), Inches(1.95), Inches(5.35), Inches(4.45))
    tb.text_frame.word_wrap = True
    rh = tb.text_frame.paragraphs[0].add_run()
    rh.text = R(blk["headline"])
    _set_cjk_font(rh, 20, bold=True, color=WHITE)

    for item in blk.get("bullets", []):
        bp = tb.text_frame.add_paragraph()
        bp.space_before = Pt(14)
        _add_native_bullet(bp)
        rl = bp.add_run()
        rl.text = R(item.get("lead", ""))
        _set_cjk_font(rl, 13, bold=True, color=RGBColor(240, 148, 108))
        rb = bp.add_run()
        rb.text = R(item.get("body", ""))
        _set_cjk_font(rb, 13, bold=False, color=SOFT_LIGHT)

    _place_picture_uniform(slide, Path(blk["cutout_path"]), 6.85, 1.85, 5.45, 4.65, mode="contain")


def render_device_mockup(slide: Any, blk: dict[str, Any], R: Callable[[str], str]) -> None:
    """Native DrawingML browser/device frame with replaceable screen slot (0% stretch) + right narrative."""
    # Outer chassis
    frame = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.7), Inches(1.68), Inches(7.2), Inches(4.95))
    frame.adjustments[0] = 0.04
    frame.fill.solid()
    frame.fill.fore_color.rgb = RGBColor(28, 36, 48)
    frame.line.color.rgb = RGBColor(70, 82, 98)
    frame.line.width = Pt(1.5)

    # Top browser dots
    for i, dot_rgb in enumerate([(235, 95, 87), (245, 189, 68), (97, 197, 84)]):
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.95 + i * 0.22), Inches(1.84), Inches(0.12), Inches(0.12))
        dot.fill.solid()
        dot.fill.fore_color.rgb = RGBColor(*dot_rgb)
        dot.line.fill.background()

    # Replaceable screen slot
    screen_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.88), Inches(2.08), Inches(6.84), Inches(4.36))
    screen_bg.fill.solid()
    screen_bg.fill.fore_color.rgb = CARD_BG
    screen_bg.line.fill.background()
    _place_picture_uniform(slide, Path(blk["screen_image"]), 0.92, 2.12, 6.76, 4.28, mode="contain")

    # Right narrative column
    tb = slide.shapes.add_textbox(Inches(8.25), Inches(1.82), Inches(4.35), Inches(4.75))
    tb.text_frame.word_wrap = True
    rh = tb.text_frame.paragraphs[0].add_run()
    rh.text = R(blk["headline"])
    _set_cjk_font(rh, 18, bold=True, color=NAVY)
    for item in blk.get("bullets", []):
        bp = tb.text_frame.add_paragraph()
        bp.space_before = Pt(13)
        _add_native_bullet(bp)
        rl = bp.add_run()
        rl.text = R(item.get("lead", ""))
        _set_cjk_font(rl, 13, bold=True, color=TEAL)
        rb = bp.add_run()
        rb.text = R(item.get("body", ""))
        _set_cjk_font(rb, 13, bold=False, color=INK)
