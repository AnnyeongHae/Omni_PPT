"""12-Column Asymmetric Bento Grid + Native SVG Icons (a:custGeom) + Real CJK Font Metrics Solver (v1.3.0)."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Callable

from PIL import ImageFont
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from omni_ppt.media.asset_pool import AssetPool
from omni_ppt.ooxml.native_showcase_builder import (
    BORDER,
    CARD_BG,
    INK,
    NAVY,
    SOFT_TINT,
    _set_cjk_font,
)
from omni_ppt.ooxml.svg2ooxml import BUILTIN_SVG_ICONS, add_svg_as_native_drawingml

WHITE = RGBColor(255, 255, 255)


def measure_cjk_text_height_pt(text: str, font_size_pt: float, box_width_in: float, line_spacing: float = 1.35) -> dict[str, Any]:
    """Measure real CJK/Latin wrapped line count & height using system Malgun Gothic font metrics (0 tokens)."""
    px_per_pt = 96.0 / 72.0
    max_px = box_width_in * 96.0
    font_px = max(8, int(round(font_size_pt * px_per_pt)))

    font: Any = None
    windir = os.environ.get("WINDIR")
    if windir:
        fonts_dir = Path(windir) / "Fonts"
        for fname in ("malgun.ttf", "malgunbd.ttf"):
            cand = fonts_dir / fname
            if cand.exists():
                font = ImageFont.truetype(str(cand), font_px)
                break

    lines = 0
    for para in text.split("\n"):
        if not para:
            lines += 1
            continue
        cur_w = 0.0
        lines += 1
        for ch in para:
            ch_w = float(font.getlength(ch)) if font is not None else (font_px * (1.0 if ord(ch) > 127 else 0.55))
            if cur_w + ch_w > max_px and cur_w > 0:
                lines += 1
                cur_w = ch_w
            else:
                cur_w += ch_w

    total_height_pt = round(lines * font_size_pt * line_spacing, 1)
    return {"lines": lines, "height_pt": total_height_pt, "height_in": round(total_height_pt / 72.0, 3), "zero_token": True}


def render_bento_grid(slide: Any, blk: dict[str, Any], R: Callable[[str], str]) -> None:
    """Render an asymmetric 12-column Bento grid where hero items span wider columns and embed native SVG vectors."""
    grid_x, grid_w, gap = 0.7, 11.9, 0.22
    col_unit = (grid_w - gap * 11) / 12.0

    rows = blk.get("rows", [])
    cur_y = 1.65
    total_h = 5.08
    row_gap = 0.22
    row_h = (total_h - row_gap * max(0, len(rows) - 1)) / max(1, len(rows))

    for row in rows:
        cur_col = 0
        for cell in row:
            span = int(cell.get("col_span", 4))
            cx = grid_x + cur_col * (col_unit + gap)
            cw = span * col_unit + (span - 1) * gap
            cur_col += span

            dark = bool(cell.get("dark", False))
            card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(cur_y), Inches(cw), Inches(row_h))
            card.adjustments[0] = 0.06
            card.fill.solid()
            card.fill.fore_color.rgb = NAVY if dark else (SOFT_TINT if cell.get("tint") else CARD_BG)
            if dark:
                card.line.fill.background()
            else:
                card.line.color.rgb = BORDER
                card.line.width = Pt(1.0)

            icon_key = cell.get("icon", "shield")
            if isinstance(icon_key, str) and icon_key.startswith("iconify:"):
                pool = AssetPool()
                svg_xml = pool.fetch_iconify_svg(icon_key.split("iconify:", 1)[1])["svg_xml"]
            elif isinstance(icon_key, str) and icon_key.startswith("simpleicons:"):
                pool = AssetPool()
                svg_xml = pool.fetch_simple_icon_svg(icon_key.split("simpleicons:", 1)[1])["svg_xml"]
            else:
                svg_xml = BUILTIN_SVG_ICONS.get(icon_key, BUILTIN_SVG_ICONS["shield"])
            add_svg_as_native_drawingml(
                slide,
                svg_xml,
                x_in=cx + 0.24,
                y_in=cur_y + 0.22,
                w_in=0.38,
                h_in=0.38,
                color_mode=cell.get("icon_color_mode", "theme"),
                theme_color=cell.get("theme_color", "accent1"),
                brand_hex=cell.get("brand_hex", "C85A32"),
                require_vector=True,
            )

            tb = slide.shapes.add_textbox(Inches(cx + 0.24), Inches(cur_y + 0.70), Inches(cw - 0.48), Inches(row_h - 0.85))
            tb.text_frame.word_wrap = True
            r0 = tb.text_frame.paragraphs[0].add_run()
            r0.text = R(cell["title"])
            _set_cjk_font(r0, 15 if span >= 6 else 13, bold=True, color=WHITE if dark else NAVY)

            if cell.get("body"):
                body_text = R(cell["body"])
                body_pt = 13.0 if span >= 6 else 12.0
                metrics = measure_cjk_text_height_pt(body_text, body_pt, cw - 0.52)
                if metrics["height_in"] > (row_h - 1.20) and body_pt > 11.0:
                    body_pt = 11.0
                p1 = tb.text_frame.add_paragraph()
                p1.space_before = Pt(8)
                r1 = p1.add_run()
                r1.text = body_text
                _set_cjk_font(r1, body_pt, bold=False, color=RGBColor(218, 226, 238) if dark else INK)

        cur_y += row_h + row_gap
