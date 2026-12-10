"""Zero-Token Surgical OOXML Patcher (XPath text, a:ea font, and chart value patching)."""

from __future__ import annotations

import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}


def surgical_patch_pptx(
    input_pptx: str | Path,
    output_pptx: str | Path,
    text_replacements: dict[str, str] | None = None,
    enforce_ea_font: str | None = None,
    chart_value_patches: dict[str, list[float]] | None = None,
) -> dict[str, Any]:
    """Mutate XML nodes surgically inside a .pptx archive without touching masters, themes, or animations."""
    src = Path(input_pptx)
    dst = Path(output_pptx)
    text_replacements = text_replacements or {}
    chart_value_patches = chart_value_patches or {}

    stats = {"text_nodes_patched": 0, "ea_fonts_injected": 0, "chart_values_patched": 0}

    with tempfile.TemporaryDirectory(prefix="omnippt_patch_") as tmp:
        work = Path(tmp)
        with zipfile.ZipFile(src, "r") as zf:
            zf.extractall(work)

        # 1. Patch slide text nodes and a:ea East Asian font declarations
        slides_dir = work / "ppt" / "slides"
        if slides_dir.exists():
            for slide_xml in sorted(slides_dir.glob("slide*.xml")):
                tree = etree.parse(str(slide_xml))
                root = tree.getroot()
                modified = False

                if text_replacements:
                    for t_node in root.xpath(".//a:t", namespaces=NS):
                        if t_node.text:
                            new_text = t_node.text
                            for old, new in text_replacements.items():
                                if old in new_text:
                                    new_text = new_text.replace(old, new)
                            if new_text != t_node.text:
                                t_node.text = new_text
                                stats["text_nodes_patched"] += 1
                                modified = True

                if enforce_ea_font:
                    for r_node in root.xpath(".//a:r", namespaces=NS):
                        rpr = r_node.find(f"{{{NS['a']}}}rPr")
                        if rpr is None:
                            rpr = etree.Element(f"{{{NS['a']}}}rPr")
                            r_node.insert(0, rpr)
                        ea = rpr.find(f"{{{NS['a']}}}ea")
                        if ea is None:
                            ea = etree.SubElement(rpr, f"{{{NS['a']}}}ea")
                            ea.set("typeface", enforce_ea_font)
                            stats["ea_fonts_injected"] += 1
                            modified = True
                        elif not ea.get("typeface"):
                            ea.set("typeface", enforce_ea_font)
                            stats["ea_fonts_injected"] += 1
                            modified = True

                if modified:
                    tree.write(str(slide_xml), xml_declaration=True, encoding="UTF-8")

        # 2. Patch chart cached numeric values (c:v) AND linked embedded .xlsx atomically
        charts_dir = work / "ppt" / "charts"
        if charts_dir.exists() and chart_value_patches:
            import re as _re

            ns_x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            cell_ref_re = _re.compile(r"!(?:\$?)([A-Z]+)(?:\$?)(\d+):(?:\$?)([A-Z]+)(?:\$?)(\d+)")
            for chart_name, new_vals in chart_value_patches.items():
                c_path = charts_dir / chart_name
                if not c_path.exists():
                    continue
                tree = etree.parse(str(c_path))
                v_nodes = tree.getroot().xpath(".//c:val//c:numCache//c:pt/c:v", namespaces=NS)
                if len(new_vals) != len(v_nodes):
                    raise ValueError(f"Chart patch length mismatch for {chart_name}: {len(new_vals)} != {len(v_nodes)}")
                for node, val in zip(v_nodes, new_vals):
                    node.text = str(val)
                    stats["chart_values_patched"] += 1
                tree.write(str(c_path), xml_declaration=True, encoding="UTF-8")

                # Sync linked embedded .xlsx workbook cells in the same transaction
                f_nodes = tree.getroot().xpath(".//c:val//c:numRef/c:f", namespaces=NS)
                rels_path = charts_dir / "_rels" / f"{chart_name}.rels"
                if f_nodes and f_nodes[0].text and rels_path.exists():
                    m = cell_ref_re.search(f_nodes[0].text)
                    rroot = etree.parse(str(rels_path)).getroot()
                    xlsx_file = None
                    for rel in rroot:
                        tgt = rel.get("Target", "")
                        if tgt.endswith(".xlsx"):
                            cand = (charts_dir / tgt).resolve()
                            if cand.exists():
                                xlsx_file = cand
                                break
                    if m and xlsx_file and m.group(1) == m.group(3):
                        col, r1 = m.group(1), int(m.group(2))
                        with tempfile.TemporaryDirectory(prefix="omnippt_xlsx_") as xtmp:
                            xdir = Path(xtmp)
                            with zipfile.ZipFile(xlsx_file, "r") as xzf:
                                xzf.extractall(xdir)
                            sxml = xdir / "xl" / "worksheets" / "sheet1.xml"
                            if sxml.exists():
                                stree = etree.parse(str(sxml))
                                for idx, val in enumerate(new_vals):
                                    addr = f"{col}{r1 + idx}"
                                    for c_el in stree.getroot().findall(f".//{{{ns_x}}}c[@r='{addr}']"):
                                        v_el = c_el.find(f"{{{ns_x}}}v")
                                        if v_el is not None:
                                            v_el.text = str(val)
                                stree.write(str(sxml), xml_declaration=True, encoding="UTF-8")
                                with zipfile.ZipFile(xlsx_file, "w", zipfile.ZIP_DEFLATED) as xzout:
                                    for fp in sorted(xdir.rglob("*")):
                                        if fp.is_file():
                                            xzout.write(fp, fp.relative_to(xdir).as_posix())

        dst.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for file_path in sorted(work.rglob("*")):
                if file_path.is_file():
                    rel = file_path.relative_to(work).as_posix()
                    zout.write(file_path, rel)

    return {"input": str(src), "output": str(dst), "zero_token": True, **stats}
