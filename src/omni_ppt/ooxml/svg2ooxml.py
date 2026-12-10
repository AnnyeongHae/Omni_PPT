"""Zero-Token SVG-to-DrawingML (p:sp / a:custGeom / a:pathLst) Native Vector Compiler (v1.3.0)."""

from __future__ import annotations

import re
from typing import Any

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
UNSUPPORTED_SVG_TAGS = {"filter", "mask", "feGaussianBlur", "text"}
TOKEN_RE = re.compile(r"[A-Za-z]|[-+]?(?:\d*\.\d+|\d+)(?:[eE][-+]?\d+)?")


def _nums(tokens: list[str], idx: int, count: int) -> list[float] | None:
    if idx + count > len(tokens):
        return None
    out: list[float] = []
    for k in range(count):
        if tokens[idx + k].isalpha():
            return None
        out.append(float(tokens[idx + k]))
    return out


def _parse_svg_path_to_a_path(d_str: str, vb_w: float, vb_h: float, scale: int = 1000) -> etree._Element:
    """Convert real-world SVG path commands (M, L, H, V, C, S, Q, T, A, Z) into native DrawingML <a:path>."""
    tokens = TOKEN_RE.findall(d_str)
    a_path = etree.Element(f"{{{NS_A}}}path", w=str(int(vb_w * scale)), h=str(int(vb_h * scale)))
    i = 0
    cx, cy = 0.0, 0.0
    sx, sy = 0.0, 0.0
    cmd = ""
    while i < len(tokens):
        tok = tokens[i]
        if tok.isalpha():
            cmd = tok
            i += 1
            if cmd in ("Z", "z"):
                etree.SubElement(a_path, f"{{{NS_A}}}close")
                cx, cy = sx, sy
            continue

        if cmd in ("M", "m", "L", "l", "T", "t"):
            vals = _nums(tokens, i, 2)
            if not vals:
                i += 1
                continue
            i += 2
            x, y = vals
            cx, cy = (cx + x, cy + y) if cmd.islower() else (x, y)
            if cmd in ("M", "m"):
                sx, sy = cx, cy
            tag = "moveTo" if cmd in ("M", "m") else "lnTo"
            el = etree.SubElement(a_path, f"{{{NS_A}}}{tag}")
            etree.SubElement(el, f"{{{NS_A}}}pt", x=str(int(round(cx * scale))), y=str(int(round(cy * scale))))
            if cmd == "M":
                cmd = "L"
            elif cmd == "m":
                cmd = "l"
        elif cmd in ("H", "h"):
            vals = _nums(tokens, i, 1)
            if not vals:
                i += 1
                continue
            i += 1
            cx = cx + vals[0] if cmd == "h" else vals[0]
            el = etree.SubElement(a_path, f"{{{NS_A}}}lnTo")
            etree.SubElement(el, f"{{{NS_A}}}pt", x=str(int(round(cx * scale))), y=str(int(round(cy * scale))))
        elif cmd in ("V", "v"):
            vals = _nums(tokens, i, 1)
            if not vals:
                i += 1
                continue
            i += 1
            cy = cy + vals[0] if cmd == "v" else vals[0]
            el = etree.SubElement(a_path, f"{{{NS_A}}}lnTo")
            etree.SubElement(el, f"{{{NS_A}}}pt", x=str(int(round(cx * scale))), y=str(int(round(cy * scale))))
        elif cmd in ("C", "c"):
            vals = _nums(tokens, i, 6)
            if not vals:
                i += 1
                continue
            i += 6
            x1, y1, x2, y2, x3, y3 = vals
            if cmd == "c":
                x1, y1, x2, y2, x3, y3 = cx + x1, cy + y1, cx + x2, cy + y2, cx + x3, cy + y3
            cx, cy = x3, y3
            el = etree.SubElement(a_path, f"{{{NS_A}}}cubicBezTo")
            for px, py in ((x1, y1), (x2, y2), (x3, y3)):
                etree.SubElement(el, f"{{{NS_A}}}pt", x=str(int(round(px * scale))), y=str(int(round(py * scale))))
        elif cmd in ("S", "s", "Q", "q"):
            vals = _nums(tokens, i, 4)
            if not vals:
                i += 1
                continue
            i += 4
            x1, y1, x2, y2 = vals
            if cmd.islower():
                x1, y1, x2, y2 = cx + x1, cy + y1, cx + x2, cy + y2
            cx, cy = x2, y2
            el = etree.SubElement(a_path, f"{{{NS_A}}}quadBezTo")
            for px, py in ((x1, y1), (x2, y2)):
                etree.SubElement(el, f"{{{NS_A}}}pt", x=str(int(round(px * scale))), y=str(int(round(py * scale))))
        elif cmd in ("A", "a"):
            vals = _nums(tokens, i, 7)
            if not vals:
                i += 1
                continue
            i += 7
            ex, ey = vals[5], vals[6]
            cx, cy = (cx + ex, cy + ey) if cmd == "a" else (ex, ey)
            el = etree.SubElement(a_path, f"{{{NS_A}}}lnTo")
            etree.SubElement(el, f"{{{NS_A}}}pt", x=str(int(round(cx * scale))), y=str(int(round(cy * scale))))
        else:
            i += 1
    return a_path


def add_svg_as_native_drawingml(
    slide: Any,
    svg_xml: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    color_mode: str = "theme",
    theme_color: str = "accent1",
    brand_hex: str = "C85A32",
    require_vector: bool = True,
) -> dict[str, Any]:
    """Compile an SVG icon/pictogram into native PowerPoint a:custGeom vector shape(s) (0 tokens)."""
    root = etree.fromstring(svg_xml.encode("utf-8"))
    for el in root.iter():
        lname = etree.QName(el).localname
        if lname in UNSUPPORTED_SVG_TAGS:
            if require_vector:
                raise ValueError(f"SVG contains unsupported tag <{lname}> on require_vector=True slot.")
            return {"compiled": False, "editability": "raster_fallback", "reason": f"unsupported_tag:{lname}"}

    vb = root.get("viewBox", "0 0 24 24").replace(",", " ").split()
    vb_w = float(vb[2]) if len(vb) == 4 else 24.0
    vb_h = float(vb[3]) if len(vb) == 4 else 24.0

    paths_d: list[str] = []
    for el in root.iter():
        lname = etree.QName(el).localname
        if lname == "path" and el.get("d"):
            paths_d.append(el.get("d"))
        elif lname == "polygon" and el.get("points"):
            pts = el.get("points").replace(",", " ").split()
            if len(pts) >= 4:
                pairs = [f"{pts[k]} {pts[k+1]}" for k in range(0, len(pts) - 1, 2)]
                paths_d.append("M " + " L ".join(pairs) + " Z")
        elif lname == "rect":
            rx, ry = float(el.get("x", 0)), float(el.get("y", 0))
            rw, rh = float(el.get("width", vb_w)), float(el.get("height", vb_h))
            paths_d.append(f"M {rx} {ry} H {rx + rw} V {ry + rh} H {rx} Z")

    if not paths_d:
        raise ValueError("No convertible vector paths found in SVG.")

    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    sp_pr = shp._element.spPr

    # Replace prstGeom with native custGeom/pathLst
    prst = sp_pr.find(f"{{{NS_A}}}prstGeom")
    idx_geom = list(sp_pr).index(prst) if prst is not None else 1
    if prst is not None:
        sp_pr.remove(prst)

    cust = etree.Element(f"{{{NS_A}}}custGeom")
    etree.SubElement(cust, f"{{{NS_A}}}avLst")
    etree.SubElement(cust, f"{{{NS_A}}}gdLst")
    etree.SubElement(cust, f"{{{NS_A}}}ahLst")
    etree.SubElement(cust, f"{{{NS_A}}}cxnLst")
    etree.SubElement(cust, f"{{{NS_A}}}rect", l="l", t="t", r="r", b="b")
    path_lst = etree.SubElement(cust, f"{{{NS_A}}}pathLst")
    for d in paths_d:
        path_lst.append(_parse_svg_path_to_a_path(d, vb_w, vb_h))
    sp_pr.insert(idx_geom, cust)

    # Apply theme schemeClr (recolorable on theme swap) or brand-locked srgbClr
    for tag in ("solidFill", "noFill", "gradFill"):
        old = sp_pr.find(f"{{{NS_A}}}{tag}")
        if old is not None:
            sp_pr.remove(old)
    fill = etree.Element(f"{{{NS_A}}}solidFill")
    if color_mode == "brand_locked":
        etree.SubElement(fill, f"{{{NS_A}}}srgbClr", val=brand_hex.lstrip("#").upper())
    else:
        etree.SubElement(fill, f"{{{NS_A}}}schemeClr", val=theme_color)
    sp_pr.insert(idx_geom + 1, fill)
    shp.line.fill.background()

    return {
        "compiled": True,
        "editability": "native_shape_path",
        "path_count": len(paths_d),
        "color_mode": color_mode,
        "zero_token": True,
    }


BUILTIN_SVG_ICONS: dict[str, str] = {
    "shield": '<svg viewBox="0 0 24 24"><path d="M12 2 L20 5 V11 L12 22 L4 11 V5 Z"/></svg>',
    "bolt": '<svg viewBox="0 0 24 24"><polygon points="13,2 3,14 11,14 10,22 21,10 13,10"/></svg>',
    "layers": '<svg viewBox="0 0 24 24"><polygon points="12,2 22,7 12,12 2,7"/><polygon points="2,12 12,17 22,12 12,15"/><polygon points="2,16 12,21 22,16 12,19"/></svg>',
    "diamond": '<svg viewBox="0 0 24 24"><polygon points="12,2 22,12 12,22 2,12"/></svg>',
}
