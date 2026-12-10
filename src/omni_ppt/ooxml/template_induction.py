"""PPTAgent-Style Zero-Token Template Induction & Starter Deck Builder (STE-11..18)."""

from __future__ import annotations

import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _classify_slide_function(slide: Any, idx: int, total: int) -> str:
    has_tbl = any(s.has_table for s in slide.shapes)
    has_chart = any(s.has_chart for s in slide.shapes)
    sp_tree = slide.shapes._spTree
    cxn_count = len(sp_tree.findall(f".//{{{NS_P}}}cxnSp"))
    if idx == 1:
        return "cover"
    if has_chart:
        return "data_chart"
    if has_tbl:
        return "comparison"
    if cxn_count >= 2:
        return "process_flow"
    if idx == total:
        return "cta"
    return "exec_summary"


def _extract_theme_tokens(pptx_path: Path) -> dict[str, Any]:
    colors: dict[str, str] = {}
    fonts: dict[str, str] = {}
    with zipfile.ZipFile(pptx_path, "r") as zf:
        theme_files = [n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml")]
        if not theme_files:
            return {"colors": colors, "fonts": fonts}
        root = etree.fromstring(zf.read(theme_files[0]))
        clr_scheme = root.find(f".//{{{NS_A}}}clrScheme")
        if clr_scheme is not None:
            for child in clr_scheme:
                tag = etree.QName(child).localname
                srgb = child.find(f"{{{NS_A}}}srgbClr")
                sys_clr = child.find(f"{{{NS_A}}}sysClr")
                if srgb is not None and srgb.get("val"):
                    colors[tag] = f"#{srgb.get('val')}"
                elif sys_clr is not None and sys_clr.get("lastClr"):
                    colors[tag] = f"#{sys_clr.get('lastClr')}"
        font_scheme = root.find(f".//{{{NS_A}}}fontScheme")
        if font_scheme is not None:
            for scope in ("majorFont", "minorFont"):
                el = font_scheme.find(f"{{{NS_A}}}{scope}")
                if el is not None:
                    lat = el.find(f"{{{NS_A}}}latin")
                    ea = el.find(f"{{{NS_A}}}ea")
                    if lat is not None and lat.get("typeface"):
                        fonts[f"{scope}_latin"] = lat.get("typeface")
                    if ea is not None and ea.get("typeface"):
                        fonts[f"{scope}_ea"] = ea.get("typeface")
    return {"colors": colors, "fonts": fonts}


def induce_template_manifest(pptx_path: str | Path) -> dict[str, Any]:
    """Extract functional slide types, slot capacities, layouts, and theme tokens from any .pptx/.potx (0-token)."""
    path = Path(pptx_path)
    prs = Presentation(str(path))
    theme = _extract_theme_tokens(path)

    layouts = [
        {"index": i, "name": ly.name, "placeholders": len(ly.placeholders)}
        for i, ly in enumerate(prs.slide_layouts)
    ]

    slides_profile: list[dict[str, Any]] = []
    total = len(prs.slides)
    for idx, slide in enumerate(prs.slides, start=1):
        func_type = _classify_slide_function(slide, idx, total)
        text_chars = sum(len(s.text_frame.text.strip()) for s in slide.shapes if s.has_text_frame)
        text_slots = sum(1 for s in slide.shapes if s.has_text_frame and s.text_frame.text.strip())
        tables = sum(1 for s in slide.shapes if s.has_table)
        charts = sum(1 for s in slide.shapes if s.has_chart)
        connectors = len(slide.shapes._spTree.findall(f".//{{{NS_P}}}cxnSp"))
        slides_profile.append({
            "slide_index": idx,
            "functional_type": func_type,
            "layout_name": slide.slide_layout.name,
            "text_slots": text_slots,
            "char_capacity_estimate": max(60, int(text_chars * 1.15)),
            "native_tables": tables,
            "native_charts": charts,
            "native_connectors": connectors,
            "has_speaker_notes": slide.has_notes_slide and bool(slide.notes_slide.notes_text_frame.text.strip()),
        })

    return {
        "source": str(path),
        "zero_token": True,
        "slide_size_in": [round(prs.slide_width.inches, 3), round(prs.slide_height.inches, 3)],
        "theme": theme,
        "available_layouts": layouts,
        "induced_slides": slides_profile,
    }


def match_ir_to_template(manifest: dict[str, Any], desired_slide_types: list[str]) -> list[dict[str, Any]]:
    """Map requested DeckIR slide_types to best-matching reference slides in the induced template manifest."""
    induced = manifest.get("induced_slides", [])
    mappings: list[dict[str, Any]] = []
    for req_type in desired_slide_types:
        exact = [s for s in induced if s["functional_type"] == req_type]
        chosen = exact[0] if exact else (induced[0] if induced else None)
        mappings.append({
            "requested_type": req_type,
            "matched_slide_index": chosen["slide_index"] if chosen else None,
            "matched_type": chosen["functional_type"] if chosen else None,
            "exact_match": bool(exact),
        })
    return mappings
