"""OOXML Unpack / Validate / Repack Utility for PPTX files."""

from __future__ import annotations

import os
import sys
import zipfile
from lxml import etree


def unpack_pptx(pptx_path: str, out_dir: str) -> None:
    os.makedirs(out_dir, exist_ok=True)
    with zipfile.ZipFile(pptx_path, "r") as zf:
        zf.extractall(out_dir)
    # Pretty-print XML files for easy diffing & editing
    for root, _, files in os.walk(out_dir):
        for fn in files:
            if fn.endswith((".xml", ".rels")):
                p = os.path.join(root, fn)
                try:
                    tree = etree.parse(p)
                    tree.write(p, xml_declaration=True, encoding="UTF-8", pretty_print=True)
                except Exception:
                    pass
    print(f"Unpacked {pptx_path} -> {out_dir}")


def validate_unpacked(in_dir: str) -> bool:
    errors: list[str] = []
    ct_path = os.path.join(in_dir, "[Content_Types].xml")
    if not os.path.exists(ct_path):
        errors.append("Missing [Content_Types].xml")

    for root, _, files in os.walk(in_dir):
        for fn in files:
            if fn.endswith((".xml", ".rels")):
                p = os.path.join(root, fn)
                try:
                    etree.parse(p)
                except Exception as exc:
                    errors.append(f"XML syntax error in {os.path.relpath(p, in_dir)}: {exc}")

    if errors:
        print("VALIDATION FAILED:")
        for e in errors:
            print("  -", e)
        return False
    print(f"VALIDATION PASSED: {in_dir}")
    return True


def repack_pptx(in_dir: str, pptx_path: str) -> None:
    if not validate_unpacked(in_dir):
        sys.exit(1)
    os.makedirs(os.path.dirname(os.path.abspath(pptx_path)), exist_ok=True)
    with zipfile.ZipFile(pptx_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(in_dir):
            for fn in files:
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, in_dir).replace("\\", "/")
                zf.write(full, rel)
    print(f"Repacked {in_dir} -> {pptx_path} ({os.path.getsize(pptx_path) / 1024:.1f} KB)")


def main() -> None:
    if len(sys.argv) < 3:
        print("Usage: ooxml_tool.py <unpack|validate|repack> <arg1> [arg2]")
        sys.exit(1)
    cmd = sys.argv[1].lower()
    if cmd == "unpack" and len(sys.argv) == 4:
        unpack_pptx(sys.argv[2], sys.argv[3])
    elif cmd == "validate" and len(sys.argv) == 3:
        sys.exit(0 if validate_unpacked(sys.argv[2]) else 1)
    elif cmd == "repack" and len(sys.argv) == 4:
        repack_pptx(sys.argv[2], sys.argv[3])
    else:
        print("Invalid arguments.")
        sys.exit(1)


if __name__ == "__main__":
    main()
