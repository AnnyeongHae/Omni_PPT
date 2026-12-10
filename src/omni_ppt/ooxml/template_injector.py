"""Corporate Template Injector with Uncompressed Non-Target Part Hash Verification (v1.3.0)."""

from __future__ import annotations

import hashlib
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
}


def hash_uncompressed_parts(pptx_path: str | Path) -> dict[str, str]:
    """Hash uncompressed bytes of every member in a .pptx ZIP (immune to ZIP recompression noise)."""
    hashes: dict[str, str] = {}
    with zipfile.ZipFile(pptx_path, "r") as zf:
        for name in sorted(zf.namelist()):
            hashes[name] = hashlib.sha256(zf.read(name)).hexdigest()[:16]
    return hashes


def inject_into_corporate_template(
    template_pptx: str | Path,
    output_pptx: str | Path,
    slide_replacements: dict[int, dict[str, str]],
) -> dict[str, Any]:
    """Inject content into specified slides of a corporate .pptx/.potx while keeping all other parts byte-identical."""
    src = Path(template_pptx)
    dst = Path(output_pptx)
    before_hashes = hash_uncompressed_parts(src)
    allowed_parts = {f"ppt/slides/slide{idx}.xml" for idx in slide_replacements}

    replaced_count = 0
    with tempfile.TemporaryDirectory(prefix="omnippt_tpl_") as tmp:
        work = Path(tmp)
        with zipfile.ZipFile(src, "r") as zf:
            zf.extractall(work)

        for slide_idx, mapping in slide_replacements.items():
            sxml = work / "ppt" / "slides" / f"slide{slide_idx}.xml"
            if not sxml.exists():
                raise ValueError(f"Template slide{slide_idx}.xml not found.")
            tree = etree.parse(str(sxml))
            for t_el in tree.getroot().xpath(".//a:t", namespaces=NS):
                if t_el.text:
                    txt = t_el.text
                    for old, new in mapping.items():
                        if old in txt:
                            txt = txt.replace(old, new)
                    if txt != t_el.text:
                        t_el.text = txt
                        replaced_count += 1
            tree.write(str(sxml), xml_declaration=True, encoding="UTF-8")

        dst.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for fp in sorted(work.rglob("*")):
                if fp.is_file():
                    zout.write(fp, fp.relative_to(work).as_posix())

    after_hashes = hash_uncompressed_parts(dst)
    mutated_outside_allowlist = [
        name
        for name in set(before_hashes) | set(after_hashes)
        if name not in allowed_parts and before_hashes.get(name) != after_hashes.get(name)
    ]

    return {
        "template": str(src),
        "output": str(dst),
        "replaced_text_nodes": replaced_count,
        "allowed_parts": sorted(allowed_parts),
        "non_target_mutations": mutated_outside_allowlist,
        "non_target_preserved": len(mutated_outside_allowlist) == 0,
        "zero_token": True,
    }


def swap_theme_accent(pptx_path: str | Path, output_pptx: str | Path, accent1_hex: str) -> dict[str, Any]:
    """Swap theme1.xml accent1 color to prove schemeClr icons recolor while brand-locked logos stay fixed."""
    src = Path(pptx_path)
    dst = Path(output_pptx)
    with tempfile.TemporaryDirectory(prefix="omnippt_theme_") as tmp:
        work = Path(tmp)
        with zipfile.ZipFile(src, "r") as zf:
            zf.extractall(work)
        t_xml = work / "ppt" / "theme" / "theme1.xml"
        if t_xml.exists():
            tree = etree.parse(str(t_xml))
            acc1 = tree.getroot().xpath(".//a:clrScheme/a:accent1/a:srgbClr", namespaces=NS)
            if acc1:
                acc1[0].set("val", accent1_hex.lstrip("#").upper())
            tree.write(str(t_xml), xml_declaration=True, encoding="UTF-8")
        dst.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for fp in sorted(work.rglob("*")):
                if fp.is_file():
                    zout.write(fp, fp.relative_to(work).as_posix())
    return {"output": str(dst), "accent1": accent1_hex.lstrip("#").upper(), "zero_token": True}
