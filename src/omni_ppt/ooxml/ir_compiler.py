"""Canonical DeckIR v1 -> 100% Native Editable OOXML Compiler (incl. Mermaid-to-DrawingML)."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from omni_ppt.ir.claim_ledger import Claim, ClaimLedger
from omni_ppt.ir.deck_ir import load_deck_ir, validate_deck_ir
from omni_ppt.ooxml.native_showcase_builder import (
    ACCENT,
    BG_WARM,
    BORDER,
    CARD_BG,
    INK,
    MUTED,
    NAVY,
    NS_A,
    SOFT_TINT,
    TEAL,
    _add_card,
    _add_native_bullet,
    _new_slide,
    _set_cjk_font,
)

from omni_ppt.ooxml.bento_layout import render_bento_grid
from omni_ppt.ooxml.visual_layouts import render_cutout_feature, render_device_mockup, render_full_bleed_hero

MERMAID_NODE_RE = re.compile(r"([A-Za-z0-9_]+)\[([^\]]+)\]")
MERMAID_EDGE_RE = re.compile(r"([A-Za-z0-9_]+)(?:\[[^\]]+\])?\s*-->\s*(?=([A-Za-z0-9_]+))")


def parse_mermaid_flowchart(mermaid_src: str) -> tuple[list[tuple[str, str]], list[tuple[str, str]]]:
    """Parse Mermaid flowchart nodes & edges deterministically (0 tokens)."""
    nodes: dict[str, str] = {}
    order: list[str] = []
    for nid, label in MERMAID_NODE_RE.findall(mermaid_src):
        if nid not in nodes:
            order.append(nid)
        nodes[nid] = label.replace("\\n", "\n").strip()

    edges: list[tuple[str, str]] = []
    for src, dst in MERMAID_EDGE_RE.findall(mermaid_src):
        if src not in nodes:
            nodes[src] = src
            order.append(src)
        if dst not in nodes:
            nodes[dst] = dst
            order.append(dst)
        edges.append((src, dst))

    return [(nid, nodes[nid]) for nid in order], edges


def _render_mermaid_flow(slide: Any, mermaid_src: str, y_top: float = 2.15, height: float = 3.15) -> None:
    nodes, edges = parse_mermaid_flowchart(mermaid_src)
    if not nodes:
        return
    n = len(nodes)
    total_w = 11.9
    gap = 0.42
    box_w = (total_w - gap * (n - 1)) / n
    palette = [NAVY, TEAL, ACCENT, NAVY, TEAL]
    positions: dict[str, tuple[float, float]] = {}

    for i, (nid, label) in enumerate(nodes):
        x = 0.7 + i * (box_w + gap)
        col = palette[i % len(palette)]
        card = _add_card(slide, x, y_top, box_w, height, CARD_BG)
        card.line.color.rgb = col
        card.line.width = Pt(1.8)

        hdr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x + 0.16), Inches(y_top + 0.18), Inches(box_w - 0.32), Inches(0.42))
        hdr.adjustments[0] = 0.15
        hdr.fill.solid()
        hdr.fill.fore_color.rgb = col
        hdr.line.fill.background()
        hp = hdr.text_frame.paragraphs[0]
        hp.alignment = PP_ALIGN.CENTER
        hr = hp.add_run()
        hr.text = f"NODE {i + 1}"
        _set_cjk_font(hr, 11, bold=True, color=RGBColor(255, 255, 255))

        lines = label.split("\n")
        tb = slide.shapes.add_textbox(Inches(x + 0.16), Inches(y_top + 0.75), Inches(box_w - 0.32), Inches(height - 0.90))
        tb.text_frame.word_wrap = True
        p0 = tb.text_frame.paragraphs[0]
        r0 = p0.add_run()
        r0.text = lines[0]
        _set_cjk_font(r0, 14, bold=True, color=NAVY)
        if len(lines) > 1:
            p1 = tb.text_frame.add_paragraph()
            p1.space_before = Pt(8)
            r1 = p1.add_run()
            r1.text = "\n".join(lines[1:])
            _set_cjk_font(r1, 12, bold=False, color=INK)
        positions[nid] = (x, x + box_w)

    cy = y_top + height / 2.0
    for src, dst in edges:
        if src in positions and dst in positions:
            x1 = positions[src][1] + 0.03
            x2 = positions[dst][0] - 0.03
            if x2 > x1:
                conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(cy), Inches(x2), Inches(cy))
                conn.line.color.rgb = ACCENT
                conn.line.width = Pt(2.25)
                ln = conn.line._get_or_add_ln()
                tail = etree.SubElement(ln, f"{{{NS_A}}}tailEnd")
                tail.set("type", "triangle")
                tail.set("w", "med")
                tail.set("len", "med")


def compile_deck_ir(ir_or_path: dict[str, Any] | str | Path, output_pptx: str | Path) -> dict[str, Any]:
    """Compile a validated DeckIR v1 spec into a 100% native editable .pptx (0 tokens)."""
    ir = load_deck_ir(ir_or_path) if isinstance(ir_or_path, (str, Path)) else ir_or_path
    val = validate_deck_ir(ir)
    if not val["valid"]:
        raise ValueError(f"DeckIR validation failed: {val['errors']}")

    claims = [
        Claim(
            claim_id=str(c["claim_id"]),
            value=float(c["value"]),
            unit=str(c.get("unit", "")),
            period=str(c.get("period", "")),
            source=str(c.get("source", "")),
            status=str(c.get("status", "verified")),
        )
        for c in ir.get("claims", [])
    ]
    ledger = ClaimLedger(claims)
    R = ledger.render_tokens

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slides_spec = ir["slides"]
    total = len(slides_spec)

    for idx, sl in enumerate(slides_spec, start=1):
        slide = _new_slide(
            prs,
            R(sl["title"]),
            R(sl.get("kicker", ir["meta"]["title"].upper())),
            idx,
            R(sl["speaker_notes"]),
        )
        # Update footer page total dynamically
        for shp in slide.shapes:
            if shp.has_text_frame and "Slide " in shp.text_frame.text:
                for p in shp.text_frame.paragraphs:
                    for r in p.runs:
                        if "/ 6" in r.text:
                            r.text = r.text.replace("/ 6", f"/ {total}")
                        if "v0.2.0" in r.text:
                            r.text = r.text.replace("v0.2.0", "v1.1.0")
                        if r.font.size and r.font.size.pt < 11.0:
                            r.font.size = Pt(11.0)

        for blk in sl["blocks"]:
            btype = blk["type"]
            if btype == "rich_text":
                _add_card(slide, 0.7, 1.65, 11.9, 2.95, CARD_BG)
                tb = slide.shapes.add_textbox(Inches(1.05), Inches(1.92), Inches(11.2), Inches(2.45))
                tb.text_frame.word_wrap = True
                p0 = tb.text_frame.paragraphs[0]
                for seg in blk["segments"]:
                    r = p0.add_run()
                    r.text = R(seg["text"])
                    col = ACCENT if seg.get("accent") else (NAVY if seg.get("bold") else INK)
                    _set_cjk_font(r, float(seg.get("size_pt", 20)), bold=bool(seg.get("bold")), color=col)
                if blk.get("subtitle"):
                    p1 = tb.text_frame.add_paragraph()
                    p1.space_before = Pt(14)
                    rs = p1.add_run()
                    rs.text = R(blk["subtitle"])
                    _set_cjk_font(rs, 14, bold=False, color=MUTED)

            elif btype == "kpi_group":
                items = blk["items"]
                grp = slide.shapes.add_group_shape()
                w = (11.9 - 0.35 * (len(items) - 1)) / len(items)
                y = float(blk.get("y_in", 4.95))
                for i, it in enumerate(items):
                    bx = 0.7 + i * (w + 0.35)
                    c = grp.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(bx), Inches(y), Inches(w), Inches(1.75))
                    c.adjustments[0] = 0.08
                    c.fill.solid()
                    c.fill.fore_color.rgb = SOFT_TINT
                    c.line.color.rgb = BORDER
                    bt = grp.shapes.add_textbox(Inches(bx + 0.22), Inches(y + 0.16), Inches(w - 0.44), Inches(1.42))
                    bt.text_frame.word_wrap = True
                    r0 = bt.text_frame.paragraphs[0].add_run()
                    r0.text = R(it["label"])
                    _set_cjk_font(r0, 12, bold=True, color=TEAL)
                    r1 = bt.text_frame.add_paragraph().add_run()
                    r1.text = R(it["value"])
                    _set_cjk_font(r1, 22, bold=True, color=NAVY)
                    r2 = bt.text_frame.add_paragraph().add_run()
                    r2.text = R(it.get("sub", ""))
                    _set_cjk_font(r2, 11, bold=False, color=MUTED)

            elif btype == "table":
                headers = [R(h) for h in blk["headers"]]
                rows = [[R(cell) for cell in row] for row in blk["rows"]]
                all_rows = [headers] + rows
                tbl_shp = slide.shapes.add_table(len(all_rows), len(headers), Inches(0.7), Inches(1.65), Inches(11.9), Inches(5.05))
                tbl = tbl_shp.table
                for r_i, row in enumerate(all_rows):
                    for c_i, text in enumerate(row):
                        cell = tbl.cell(r_i, c_i)
                        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = NAVY if r_i == 0 else (CARD_BG if r_i % 2 == 1 else SOFT_TINT)
                        cell.text = ""
                        r = cell.text_frame.paragraphs[0].add_run()
                        r.text = text
                        _set_cjk_font(r, 12 if r_i > 0 else 13, bold=(r_i == 0 or c_i == 0), color=RGBColor(255, 255, 255) if r_i == 0 else INK)

            elif btype == "chart":
                cdata = CategoryChartData()
                cdata.categories = [R(c) for c in blk["categories"]]
                for ser in blk["series"]:
                    cdata.add_series(R(ser["name"]), tuple(ser["values"]))
                cshp = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.7), Inches(1.68), Inches(7.45), Inches(4.95), cdata)
                # Fix Astra-detected 14.6pt bottom legend vs x-axis overlap: disable redundant single-series legend, place multi-series on TOP
                if len(blk["series"]) <= 1:
                    cshp.chart.has_legend = False
                else:
                    cshp.chart.has_legend = True
                    cshp.chart.legend.position = XL_LEGEND_POSITION.TOP
                    cshp.chart.legend.include_in_layout = False
                cshp.chart.value_axis.maximum_scale = float(blk.get("y_max", 100.0))
                cshp.chart.value_axis.minimum_scale = float(blk.get("y_min", 0.0))
                cshp.chart.series[0].format.fill.solid()
                cshp.chart.series[0].format.fill.fore_color.rgb = TEAL
                if blk.get("side_bullets"):
                    _add_card(slide, 8.45, 1.68, 4.15, 4.95, CARD_BG)
                    tb = slide.shapes.add_textbox(Inches(8.75), Inches(1.92), Inches(3.55), Inches(4.45))
                    tb.text_frame.word_wrap = True
                    rh = tb.text_frame.paragraphs[0].add_run()
                    rh.text = R(blk.get("side_title", "핵심 요약"))
                    _set_cjk_font(rh, 16, bold=True, color=NAVY)
                    for item in blk["side_bullets"]:
                        bp = tb.text_frame.add_paragraph()
                        bp.space_before = Pt(12)
                        _add_native_bullet(bp)
                        rl = bp.add_run()
                        rl.text = R(item["lead"])
                        _set_cjk_font(rl, 13, bold=True, color=ACCENT)
                        rb = bp.add_run()
                        rb.text = R(item["body"])
                        _set_cjk_font(rb, 13, bold=False, color=INK)

            elif btype == "mermaid_flow":
                _render_mermaid_flow(slide, R(blk["mermaid"]))
                if blk.get("caption"):
                    _add_card(slide, 0.7, 5.68, 11.9, 1.0, SOFT_TINT)
                    cb = slide.shapes.add_textbox(Inches(1.0), Inches(5.92), Inches(11.3), Inches(0.55))
                    rc = cb.text_frame.paragraphs[0].add_run()
                    rc.text = R(blk["caption"])
                    _set_cjk_font(rc, 13, bold=True, color=NAVY)

            elif btype == "bullets":
                _add_card(slide, 0.7, 1.68, 11.9, 5.05, CARD_BG)
                tb = slide.shapes.add_textbox(Inches(1.05), Inches(1.95), Inches(11.2), Inches(4.55))
                tb.text_frame.word_wrap = True
                if blk.get("heading"):
                    rh = tb.text_frame.paragraphs[0].add_run()
                    rh.text = R(blk["heading"])
                    _set_cjk_font(rh, 16, bold=True, color=NAVY)
                for idx_b, item in enumerate(blk.get("items", [])):
                    bp = tb.text_frame.paragraphs[0] if (idx_b == 0 and not blk.get("heading")) else tb.text_frame.add_paragraph()
                    if idx_b > 0 or blk.get("heading"):
                        bp.space_before = Pt(12)
                    _add_native_bullet(bp)
                    if isinstance(item, dict):
                        rl = bp.add_run()
                        rl.text = R(item.get("lead", ""))
                        _set_cjk_font(rl, 14, bold=True, color=ACCENT)
                        rb = bp.add_run()
                        rb.text = R(item.get("body", ""))
                        _set_cjk_font(rb, 14, bold=False, color=INK)
                    else:
                        rb = bp.add_run()
                        rb.text = R(str(item))
                        _set_cjk_font(rb, 14, bold=False, color=INK)

            elif btype == "two_col_bullets":
                for col_idx, col_spec in enumerate(blk.get("columns", [])[:2]):
                    cx = 0.7 if col_idx == 0 else 6.85
                    _add_card(slide, cx, 1.68, 5.75, 5.05, CARD_BG)
                    tb = slide.shapes.add_textbox(Inches(cx + 0.30), Inches(1.95), Inches(5.15), Inches(4.55))
                    tb.text_frame.word_wrap = True
                    rh = tb.text_frame.paragraphs[0].add_run()
                    rh.text = R(col_spec.get("heading", ""))
                    _set_cjk_font(rh, 16, bold=True, color=TEAL if col_idx == 0 else ACCENT)
                    for item in col_spec.get("items", []):
                        bp = tb.text_frame.add_paragraph()
                        bp.space_before = Pt(12)
                        _add_native_bullet(bp)
                        rl = bp.add_run()
                        rl.text = R(item.get("lead", ""))
                        _set_cjk_font(rl, 13, bold=True, color=NAVY)
                        rb = bp.add_run()
                        rb.text = R(item.get("body", ""))
                        _set_cjk_font(rb, 13, bold=False, color=INK)

            elif btype == "editorial_split":
                # Asymmetric Editorial Layout: Left conclusion + evidence text (4.9"), Right aspect-locked visual (6.7") + caption
                tb = slide.shapes.add_textbox(Inches(0.7), Inches(1.75), Inches(4.85), Inches(4.85))
                tb.text_frame.word_wrap = True
                p0 = tb.text_frame.paragraphs[0]
                r0 = p0.add_run()
                r0.text = R(blk["headline"])
                _set_cjk_font(r0, 21, bold=True, color=NAVY)

                p1 = tb.text_frame.add_paragraph()
                p1.space_before = Pt(16)
                r1 = p1.add_run()
                r1.text = R(blk["body"])
                _set_cjk_font(r1, 14, bold=False, color=INK)

                if blk.get("source"):
                    p2 = tb.text_frame.add_paragraph()
                    p2.space_before = Pt(18)
                    r2 = p2.add_run()
                    r2.text = f"Source: {R(blk['source'])}"
                    _set_cjk_font(r2, 11, bold=True, color=TEAL)

                img_path = Path(blk["image_path"])
                if img_path.exists():
                    from PIL import Image as _PILImage

                    with _PILImage.open(img_path) as im:
                        iw, ih = im.size
                    slot_x, slot_y, slot_w, slot_h = 5.95, 1.72, 6.65, 4.45
                    scale = min(slot_w / iw, slot_h / ih)  # Single uniform scale -> 0% anisotropic distortion
                    dw, dh = iw * scale, ih * scale
                    dx = slot_x + (slot_w - dw) / 2.0
                    dy = slot_y + (slot_h - dh) / 2.0
                    slide.shapes.add_picture(str(img_path), Inches(dx), Inches(dy), width=Inches(dw), height=Inches(dh))
                    if blk.get("caption"):
                        cap = slide.shapes.add_textbox(Inches(slot_x), Inches(6.24), Inches(slot_w), Inches(0.42))
                        rc = cap.text_frame.paragraphs[0].add_run()
                        rc.text = R(blk["caption"])
                        _set_cjk_font(rc, 11, bold=False, color=MUTED)

            elif btype == "full_bleed_hero":
                render_full_bleed_hero(slide, blk, R)

            elif btype == "cutout_feature":
                render_cutout_feature(slide, blk, R)

            elif btype == "device_mockup":
                render_device_mockup(slide, blk, R)

            elif btype == "bento_grid":
                render_bento_grid(slide, blk, R)

            elif btype == "cta_banner":
                _add_card(slide, 0.7, float(blk.get("y_in", 4.85)), 11.9, 1.85, NAVY)
                tb = slide.shapes.add_textbox(Inches(1.05), Inches(float(blk.get("y_in", 4.85)) + 0.25), Inches(11.2), Inches(1.35))
                tb.text_frame.word_wrap = True
                r0 = tb.text_frame.paragraphs[0].add_run()
                r0.text = R(blk["headline"])
                _set_cjk_font(r0, 17, bold=True, color=RGBColor(255, 255, 255))
                p1 = tb.text_frame.add_paragraph()
                p1.space_before = Pt(10)
                r1 = p1.add_run()
                r1.text = R(blk["subline"])
                _set_cjk_font(r1, 13, bold=False, color=RGBColor(210, 220, 235))

    out = Path(output_pptx)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return {"output": str(out), "slides": total, "zero_token": True, "validation": val}
