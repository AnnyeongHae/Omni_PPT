"""Zero-Token 12-Dimension Native PowerPoint Capability Utilization Profiler."""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
HANGUL_RE = re.compile(r"[\uac00-\ud7a3]")


def profile_capabilities(pptx_path: str | Path) -> dict[str, Any]:
    """Quantify how much of PowerPoint's native OOXML capability surface a deck actually uses (0-100%)."""
    path = Path(pptx_path)
    prs = Presentation(str(path))

    slides_count = max(1, len(prs.slides))
    non_blank_layouts = 0
    theme_color_refs = 0
    hangul_runs = 0
    ea_declared_runs = 0
    multi_run_paragraphs = 0
    native_bullets = 0
    native_tables = 0
    native_charts = 0
    native_connectors = 0
    native_groups = 0
    notes_slides = 0
    pictures_count = 0

    for slide in prs.slides:
        if slide.slide_layout.name.lower() != "blank":
            non_blank_layouts += 1
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            notes_slides += 1

        sp_tree = slide.shapes._spTree
        native_connectors += len(sp_tree.findall(f".//{{{NS_P}}}cxnSp"))
        native_groups += len(sp_tree.findall(f".//{{{NS_P}}}grpSp"))
        theme_color_refs += len(sp_tree.findall(f".//{{{NS_A}}}schemeClr"))
        native_bullets += len(sp_tree.findall(f".//{{{NS_A}}}buChar")) + len(
            sp_tree.findall(f".//{{{NS_A}}}buAutoNum")
        )

        for shp in slide.shapes:
            if shp.has_table:
                native_tables += 1
            if shp.has_chart:
                native_charts += 1
            if shp.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                pictures_count += 1
            if shp.has_text_frame:
                for p in shp.text_frame.paragraphs:
                    non_empty = [r for r in p.runs if r.text.strip()]
                    if len(non_empty) >= 2:
                        multi_run_paragraphs += 1
                    for r in non_empty:
                        if HANGUL_RE.search(r.text):
                            hangul_runs += 1
                            rpr = r._r.find(f"{{{NS_A}}}rPr")
                            ea = rpr.find(f"{{{NS_A}}}ea") if rpr is not None else None
                            if ea is not None and ea.get("typeface"):
                                ea_declared_runs += 1

    # Check ZIP package for embedded xlsx (live chart data) & clean rels
    embedded_xlsx = 0
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                embedded_xlsx += 1

    ea_ratio = (ea_declared_runs / hangul_runs) if hangul_runs > 0 else 1.0
    layout_ratio = non_blank_layouts / slides_count
    notes_ratio = notes_slides / slides_count

    dimensions: dict[str, dict[str, Any]] = {
        "01_slide_masters_layouts": {"used": non_blank_layouts > 0, "score_pct": round(min(1.0, layout_ratio) * 100, 1), "count": non_blank_layouts},
        "02_theme_scheme_colors": {"used": theme_color_refs > 0, "score_pct": 100.0 if theme_color_refs >= 3 else round(theme_color_refs / 3 * 100, 1), "count": theme_color_refs},
        "03_cjk_ea_typography": {"used": ea_declared_runs > 0, "score_pct": round(ea_ratio * 100, 1), "count": f"{ea_declared_runs}/{hangul_runs}"},
        "04_rich_text_multi_run": {"used": multi_run_paragraphs > 0, "score_pct": 100.0 if multi_run_paragraphs >= 3 else round(multi_run_paragraphs / 3 * 100, 1), "count": multi_run_paragraphs},
        "05_native_bullets_lists": {"used": native_bullets > 0, "score_pct": 100.0 if native_bullets >= 3 else round(native_bullets / 3 * 100, 1), "count": native_bullets},
        "06_native_tables_atbl": {"used": native_tables > 0, "score_pct": 100.0 if native_tables >= 1 else 0.0, "count": native_tables},
        "07_native_charts_cchart": {"used": native_charts > 0, "score_pct": 100.0 if (native_charts >= 1 and embedded_xlsx >= 1) else (50.0 if native_charts >= 1 else 0.0), "count": f"{native_charts} charts / {embedded_xlsx} xlsx"},
        "08_native_connectors_cxnsp": {"used": native_connectors > 0, "score_pct": 100.0 if native_connectors >= 2 else round(native_connectors / 2 * 100, 1), "count": native_connectors},
        "09_native_groups_grpsp": {"used": native_groups > 0, "score_pct": 100.0 if native_groups >= 1 else 0.0, "count": max(0, native_groups)},
        "10_speaker_notes": {"used": notes_slides > 0, "score_pct": round(min(1.0, notes_ratio) * 100, 1), "count": f"{notes_slides}/{slides_count}"},
        "11_visual_media_or_hierarchy": {"used": pictures_count > 0 or native_connectors > 0, "score_pct": 100.0 if pictures_count > 0 else (50.0 if native_connectors > 0 else 0.0), "count": f"{pictures_count} pics / {native_connectors} cxn"},
        "12_editable_embedded_data": {"used": embedded_xlsx > 0 or native_tables > 0, "score_pct": 100.0 if (embedded_xlsx > 0 and native_tables > 0) else (50.0 if (embedded_xlsx > 0 or native_tables > 0) else 0.0), "count": embedded_xlsx + native_tables},
    }

    overall_pct = round(sum(d["score_pct"] for d in dimensions.values()) / len(dimensions), 1)
    active_dims = sum(1 for d in dimensions.values() if d["used"])

    return {
        "target": str(path),
        "zero_token": True,
        "slides": len(prs.slides),
        "active_dimensions": f"{active_dims}/{len(dimensions)}",
        "overall_capability_utilization_pct": overall_pct,
        "dimensions": dimensions,
    }
