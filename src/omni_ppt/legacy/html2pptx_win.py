"""html2pptx_win.py: Compile 960x540 HTML/CSS slides into native editable PPTX.

Uses Playwright Chromium to compute exact Flexbox/Grid layout coordinates and
converts shapes, images, and text nodes into native python-pptx DrawingML objects.
"""

from __future__ import annotations

import os
import re
import sys
from urllib.parse import unquote, urlparse

from playwright.sync_api import sync_playwright
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Pt

PT_TO_EMU = 12700  # 1px in 960x540 HTML == 1pt in 960x540 PPTX (13.333" x 7.5")

EXTRACT_JS = r"""
() => {
  const slides = Array.from(document.querySelectorAll('.slide'));
  const parseRawRgba = (str) => {
    if (!str || str === 'transparent') return null;
    const m = str.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/);
    if (!m) return null;
    const a = m[4] !== undefined ? parseFloat(m[4]) : 1.0;
    if (a < 0.02) return null;
    return [parseInt(m[1]), parseInt(m[2]), parseInt(m[3]), a];
  };

  return slides.map((slideEl) => {
    const sRect = slideEl.getBoundingClientRect();
    const sStyle = getComputedStyle(slideEl);
    const rawBg = parseRawRgba(sStyle.backgroundColor);
    const slideBg = rawBg ? [rawBg[0], rawBg[1], rawBg[2]] : [10, 13, 24];

    const parseRgba = (str) => {
      const raw = parseRawRgba(str);
      if (!raw) return null;
      const [r, g, b, a] = raw;
      if (a >= 0.98) return [r, g, b, 1.0];
      // Alpha composite against slide background
      const cr = Math.round(r * a + slideBg[0] * (1 - a));
      const cg = Math.round(g * a + slideBg[1] * (1 - a));
      const cb = Math.round(b * a + slideBg[2] * (1 - a));
      return [cr, cg, cb, 1.0];
    };

    const items = [];

    const walk = (el) => {
      if (el !== slideEl) {
        const rect = el.getBoundingClientRect();
        if (rect.width <= 0 || rect.height <= 0) return;
        const st = getComputedStyle(el);
        const x = rect.left - sRect.left;
        const y = rect.top - sRect.top;
        const w = rect.width;
        const h = rect.height;

        if (el.tagName === 'IMG') {
          items.push({ type: 'image', src: el.src, x, y, w, h });
          return;
        }

        const bg = parseRgba(st.backgroundColor);
        const bw = parseFloat(st.borderTopWidth) || 0;
        const bc = bw > 0 ? parseRgba(st.borderTopColor) : null;
        const br = parseFloat(st.borderTopLeftRadius) || 0;
        if (bg || bc) {
          items.push({ type: 'box', x, y, w, h, bg, bc, bw, br });
        }

        // Extract text nodes cleanly
        const inlineTags = new Set(['SPAN', 'STRONG', 'B', 'EM', 'I', 'U', 'CODE', 'BR', 'A', 'SMALL', 'SUB', 'SUP']);
        const nonInlineChildren = Array.from(el.children).filter(c => !inlineTags.has(c.tagName));
        const text = (el.innerText || '').trim();

        const isTextTag = ['H1','H2','H3','H4','H5','H6','P','LI','TD','TH','BUTTON','LABEL','CAPTION','FIGCAPTION','BLOCKQUOTE'].includes(el.tagName);
        const isCustomTextBlock = el.classList.contains('text-block') || el.classList.contains('c-quote') || el.classList.contains('main-title') || el.classList.contains('cover-hero-title');

        const shouldExtractAsTextBlock = text && (
          el.children.length === 0 ||
          (nonInlineChildren.length === 0 && (isTextTag || isCustomTextBlock))
        );

        if (shouldExtractAsTextBlock) {
          const color = parseRgba(st.color) || [255, 255, 255, 1];
          const fontSize = parseFloat(st.fontSize) || 14;
          const fontWeight = parseInt(st.fontWeight) || 400;
          const fontFamily = (st.fontFamily || 'Malgun Gothic').split(',')[0].replace(/['"]/g, '').trim();
          const padL = parseFloat(st.paddingLeft) || 0;
          const padR = parseFloat(st.paddingRight) || 0;
          const padT = parseFloat(st.paddingTop) || 0;
          const padB = parseFloat(st.paddingBottom) || 0;
          items.push({
            type: 'text',
            text,
            x: x + padL,
            y: y + padT,
            w: Math.max(10, w - padL - padR),
            h: Math.max(10, h - padT - padB),
            color,
            fontSize,
            bold: fontWeight >= 600,
            fontFamily,
            align: st.textAlign || 'left',
          });
          return;
        }
      }
      for (const ch of el.children) walk(ch);
    };
    walk(slideEl);
    return {
      width: sRect.width || 960,
      height: sRect.height || 540,
      bg: parseRgba(sStyle.backgroundColor) || [0, 0, 30, 1],
      items,
    };
  });
}
"""


def px(v: float) -> Emu:
    return Emu(round(v * PT_TO_EMU))


def resolve_local_src(src: str, html_dir: str) -> str | None:
    if src.startswith("file:///"):
        p = unquote(urlparse(src).path)
        if os.name == "nt" and p.startswith("/") and len(p) > 2 and p[2] == ":":
            p = p[1:]
        return p if os.path.exists(p) else None
    p = os.path.join(html_dir, src)
    return p if os.path.exists(p) else None


def html_to_pptx(html_path: str, pptx_path: str) -> None:
    abs_html = os.path.abspath(html_path)
    html_dir = os.path.dirname(abs_html)
    file_url = "file:///" + abs_html.replace("\\", "/")

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1200, "height": 800})
        page.goto(file_url, wait_until="networkidle")
        slides_data = page.evaluate(EXTRACT_JS)
        browser.close()

    if not slides_data:
        raise RuntimeError("No elements with class '.slide' found in HTML.")

    prs = Presentation()
    prs.slide_width = px(slides_data[0]["width"])
    prs.slide_height = px(slides_data[0]["height"])
    blank = prs.slide_layouts[6]

    align_map = {
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
        "justify": PP_ALIGN.JUSTIFY,
    }

    for sd in slides_data:
        slide = prs.slides.add_slide(blank)
        # Slide background
        bg_fill = slide.background.fill
        bg_fill.solid()
        bg_fill.fore_color.rgb = RGBColor(*sd["bg"][:3])

        for item in sd["items"]:
            kind = item["type"]
            if kind == "box":
                is_round = item["br"] > 2
                shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if is_round else MSO_SHAPE.RECTANGLE
                shp = slide.shapes.add_shape(shape_type, px(item["x"]), px(item["y"]), px(item["w"]), px(item["h"]))
                if is_round:
                    min_dim = max(1.0, min(item["w"], item["h"]))
                    shp.adjustments[0] = min(0.5, item["br"] / min_dim)
                if item["bg"]:
                    shp.fill.solid()
                    shp.fill.fore_color.rgb = RGBColor(*item["bg"][:3])
                else:
                    shp.fill.background()
                if item["bc"]:
                    shp.line.color.rgb = RGBColor(*item["bc"][:3])
                    shp.line.width = Pt(max(0.75, item["bw"]))
                else:
                    shp.line.fill.background()

            elif kind == "image":
                img_path = resolve_local_src(item["src"], html_dir)
                if img_path:
                    slide.shapes.add_picture(img_path, px(item["x"]), px(item["y"]), px(item["w"]), px(item["h"]))

            elif kind == "text":
                tb = slide.shapes.add_textbox(px(item["x"]), px(item["y"]), px(item["w"] + 4), px(item["h"] + 2))
                tf = tb.text_frame
                tf.word_wrap = True
                tf.margin_left = px(1)
                tf.margin_right = px(1)
                tf.margin_top = px(0)
                tf.margin_bottom = px(0)
                tf.vertical_anchor = MSO_ANCHOR.TOP
                para = tf.paragraphs[0]
                para.alignment = align_map.get(item["align"], PP_ALIGN.LEFT)
                run = para.add_run()
                run.text = item["text"]
                run.font.name = item["fontFamily"]
                run.font.size = Pt(item["fontSize"] * 0.75)  # CSS px -> pt
                run.font.bold = item["bold"]
                run.font.color.rgb = RGBColor(*item["color"][:3])

    os.makedirs(os.path.dirname(os.path.abspath(pptx_path)), exist_ok=True)
    prs.save(pptx_path)
    print(f"Compiled {len(slides_data)} HTML slides -> {pptx_path}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Usage: html2pptx_win.py <input.html> <output.pptx>")
        sys.exit(1)
    html_to_pptx(sys.argv[1], sys.argv[2])
