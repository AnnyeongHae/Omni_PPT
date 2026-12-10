"""Zero-Token Deterministic Verification Gate (L1 Integrity, L2 Geometry, L3 CJK/Audience/Editability)."""

from __future__ import annotations

import io
import os
import re
import time
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation

NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
HANGUL_RE = re.compile(r"[\uac00-\ud7a3]")

AUDIENCE_PROFILES: dict[str, dict[str, Any]] = {
    "senior": {
        "min_font_pt": 14.0,
        "max_textboxes_per_slide": 12,
        "forbidden_terms": [r"\.py\b", r"\bAPI\b", r"\bOOXML\b", r"\bDOM\b", r"\bJSON\b", r"\bYAML\b"],
    },
    "executive": {
        "min_font_pt": 11.0,
        "max_textboxes_per_slide": 18,
        "forbidden_terms": [r"\.py\b", r"\bDOM\b"],
    },
    "technical": {
        "min_font_pt": 10.0,
        "max_textboxes_per_slide": 24,
        "forbidden_terms": [],
    },
}

AI_SLOP_PATTERNS: list[str] = [
    r"혁신적인\s*패러다임",
    r"시너지\s*극대화",
    r"전방위적\s*최적화",
    r"holistically\s+cultivate",
    r"value-led",
    r"catalyzing\s+transformative\s+excellence",
]


@dataclass
class Defect:
    layer: str
    rule_id: str
    severity: str  # critical | high | medium
    slide_index: int | None
    message: str


@dataclass
class GateReport:
    target: str
    audience: str
    passed: bool
    elapsed_ms: float
    zero_token: bool = True
    scores: dict[str, float] = field(default_factory=dict)
    total_score_0_80: float = 0.0
    stats: dict[str, Any] = field(default_factory=dict)
    defects: list[Defect] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        data = asdict(self)
        return data


def _check_l1_package_integrity(pptx_path: Path, defects: list[Defect]) -> float:
    score = 15.0
    if not pptx_path.exists():
        defects.append(Defect("L1", "PKG_MISSING", "critical", None, f"File not found: {pptx_path.name}"))
        return 0.0
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            names = set(zf.namelist())
            if "[Content_Types].xml" not in names:
                defects.append(Defect("L1", "MISSING_CONTENT_TYPES", "critical", None, "Missing [Content_Types].xml"))
                score -= 10.0
            for name in names:
                if name.endswith((".xml", ".rels")):
                    try:
                        root = etree.fromstring(zf.read(name))
                    except Exception as exc:
                        defects.append(Defect("L1", "XML_SYNTAX", "critical", None, f"Broken XML in {name}: {exc}"))
                        score -= 5.0
                        continue
                    if name.endswith(".rels"):
                        base_dir = Path(name).parent.parent
                        for rel in root:
                            if rel.get("TargetMode") == "External":
                                continue
                            target = rel.get("Target", "")
                            if not target or target.startswith("#"):
                                continue
                            resolved = os.path.normpath(str(base_dir / target)).replace("\\", "/").lstrip("./")
                            if resolved.startswith("/"):
                                resolved = resolved[1:]
                            if resolved not in names:
                                defects.append(
                                    Defect("L1", "BROKEN_REL_TARGET", "critical", None, f"{name} -> missing {resolved}")
                                )
                                score -= 5.0
    except zipfile.BadZipFile:
        defects.append(Defect("L1", "BAD_ZIP", "critical", None, "Invalid PPTX zip archive"))
        return 0.0
    score -= _check_chart_xlsx_consistency(pptx_path, defects)
    return max(0.0, score)


def _check_chart_xlsx_consistency(pptx_path: Path, defects: list[Defect]) -> float:
    """Verify chart XML cached numeric values match embedded .xlsx cells (catches 999 vs 18 drift)."""
    penalty = 0.0
    cell_ref_re = re.compile(r"!(?:\$?)([A-Z]+)(?:\$?)(\d+):(?:\$?)([A-Z]+)(?:\$?)(\d+)")
    with zipfile.ZipFile(pptx_path, "r") as zf:
        names = set(zf.namelist())
        for cname in sorted(n for n in names if n.startswith("ppt/charts/chart") and n.endswith(".xml")):
            croot = etree.fromstring(zf.read(cname))
            rels_name = f"ppt/charts/_rels/{Path(cname).name}.rels"
            if rels_name not in names:
                continue
            rroot = etree.fromstring(zf.read(rels_name))
            xlsx_path = None
            for rel in rroot:
                tgt = rel.get("Target", "")
                if tgt.endswith(".xlsx"):
                    resolved = os.path.normpath(str(Path("ppt/charts") / tgt)).replace("\\", "/")
                    if resolved in names:
                        xlsx_path = resolved
                        break
            if not xlsx_path:
                continue
            with zipfile.ZipFile(io.BytesIO(zf.read(xlsx_path)), "r") as xzf:
                if "xl/worksheets/sheet1.xml" not in xzf.namelist():
                    continue
                sroot = etree.fromstring(xzf.read("xl/worksheets/sheet1.xml"))
            sheet_vals: dict[str, str] = {}
            for c_el in sroot.findall(f".//{{{NS_X}}}c"):
                ref = c_el.get("r")
                v_el = c_el.find(f"{{{NS_X}}}v")
                if ref and v_el is not None and v_el.text is not None:
                    sheet_vals[ref] = v_el.text.strip()

            for ser in croot.findall(f".//{{{NS_C}}}ser"):
                f_el = ser.find(f".//{{{NS_C}}}val//{{{NS_C}}}numRef/{{{NS_C}}}f")
                if f_el is None or not f_el.text:
                    continue
                m = cell_ref_re.search(f_el.text)
                if not m:
                    continue
                col1, r1, col2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
                if col1 != col2:
                    continue
                pts = ser.findall(f".//{{{NS_C}}}val//{{{NS_C}}}numCache/{{{NS_C}}}pt")
                for pt in pts:
                    idx = int(pt.get("idx", "0"))
                    v_el = pt.find(f"{{{NS_C}}}v")
                    if v_el is None or v_el.text is None:
                        continue
                    cell_addr = f"{col1}{r1 + idx}"
                    if cell_addr in sheet_vals:
                        try:
                            if abs(float(v_el.text) - float(sheet_vals[cell_addr])) > 1e-6:
                                defects.append(
                                    Defect(
                                        "L1",
                                        "CHART_XLSX_MISMATCH",
                                        "critical",
                                        None,
                                        f"{cname} cache={v_el.text} != {xlsx_path} {cell_addr}={sheet_vals[cell_addr]}",
                                    )
                                )
                                penalty += 10.0
                        except ValueError:
                            pass
    return penalty


def _iou(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> float:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    inter = max(0, ix2 - ix1) * max(0, iy2 - iy1)
    if inter <= 0:
        return 0.0
    area_a = max(1, (ax2 - ax1) * (ay2 - ay1))
    area_b = max(1, (bx2 - bx1) * (by2 - by1))
    return inter / float(area_a + area_b - inter)


def evaluate_pptx(pptx_path: str | Path, audience: str = "executive") -> GateReport:
    t0 = time.perf_counter()
    path = Path(pptx_path)
    profile = AUDIENCE_PROFILES.get(audience, AUDIENCE_PROFILES["executive"])
    defects: list[Defect] = []

    l1_score = _check_l1_package_integrity(path, defects)
    if l1_score == 0.0:
        elapsed = (time.perf_counter() - t0) * 1000.0
        return GateReport(str(path), audience, False, round(elapsed, 2), True, {"L1_integrity": 0.0}, 0.0, {}, defects)

    prs = Presentation(str(path))
    sw, sh = int(prs.slide_width), int(prs.slide_height)

    l2_score = 25.0
    edit_score = 20.0
    aud_score = 20.0

    total_runs = 0
    hangul_runs = 0
    missing_ea_runs = 0
    native_tables = 0
    native_charts = 0
    notes_count = 0
    non_blank_layouts = 0

    for idx, slide in enumerate(prs.slides, start=1):
        if slide.slide_layout.name.lower() != "blank":
            non_blank_layouts += 1
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
            notes_count += 1

        text_boxes: list[tuple[int, int, int, int]] = []
        for shp in slide.shapes:
            if shp.has_table:
                native_tables += 1
            if shp.has_chart:
                native_charts += 1

            x1, y1 = int(shp.left), int(shp.top)
            x2, y2 = x1 + int(shp.width), y1 + int(shp.height)
            has_text = shp.has_text_frame and bool(shp.text_frame.text.strip())

            # L2: Boundary clipping on content objects
            if has_text or shp.has_table or shp.has_chart:
                if x1 < 0 or y1 < 0 or x2 > sw or y2 > sh:
                    defects.append(
                        Defect(
                            "L2",
                            "OBJECT_OUTSIDE_SLIDE",
                            "critical",
                            idx,
                            f"Content object '{shp.name}' exceeds slide bounds ({x1},{y1},{x2},{y2}) vs ({sw},{sh})",
                        )
                    )
                    l2_score -= 6.0

            if has_text:
                text_boxes.append((x1, y1, x2, y2))
                full_text = shp.text_frame.text
                for pat in profile["forbidden_terms"]:
                    if re.search(pat, full_text, re.IGNORECASE):
                        defects.append(
                            Defect("L3", "FORBIDDEN_JARGON", "high", idx, f"Forbidden term matching '{pat}' in '{shp.name}'")
                        )
                        aud_score -= 5.0
                for pat in AI_SLOP_PATTERNS:
                    if re.search(pat, full_text, re.IGNORECASE):
                        defects.append(Defect("L3", "AI_SLOP", "medium", idx, f"AI slop phrase matching '{pat}'"))
                        aud_score -= 3.0

                for para in shp.text_frame.paragraphs:
                    for run in para.runs:
                        txt = run.text.strip()
                        if not txt:
                            continue
                        total_runs += 1
                        if run.font.size is not None:
                            pt = run.font.size.pt
                            if pt < profile["min_font_pt"]:
                                defects.append(
                                    Defect(
                                        "L3",
                                        "FONT_TOO_SMALL",
                                        "high",
                                        idx,
                                        f"Font size {pt:.1f}pt < {profile['min_font_pt']}pt ({audience})",
                                    )
                                )
                                aud_score -= 2.0
                        if HANGUL_RE.search(txt):
                            hangul_runs += 1
                            rpr = run._r.find(f"{{{NS_A}}}rPr")
                            ea = rpr.find(f"{{{NS_A}}}ea") if rpr is not None else None
                            if ea is None or not ea.get("typeface"):
                                missing_ea_runs += 1

        # L2: Textbox density & overlap (IoU)
        if len(text_boxes) > profile["max_textboxes_per_slide"]:
            defects.append(
                Defect(
                    "L3",
                    "COGNITIVE_OVERLOAD",
                    "high",
                    idx,
                    f"{len(text_boxes)} textboxes > max {profile['max_textboxes_per_slide']} ({audience})",
                )
            )
            aud_score -= 4.0

        for i in range(len(text_boxes)):
            for j in range(i + 1, len(text_boxes)):
                ov = _iou(text_boxes[i], text_boxes[j])
                if ov > 0.05:
                    defects.append(Defect("L2", "TEXT_OVERLAP", "high", idx, f"Text overlap IoU={ov:.2f}"))
                    l2_score -= 3.0

    if hangul_runs > 0 and missing_ea_runs > 0:
        defects.append(
            Defect(
                "L3",
                "MISSING_CJK_EA_FONT",
                "high",
                None,
                f"{missing_ea_runs}/{hangul_runs} Hangul runs missing a:ea East Asian typeface declaration",
            )
        )
        l2_score -= 5.0

    slide_count = max(1, len(prs.slides))
    if notes_count == 0:
        edit_score -= 4.0
    if non_blank_layouts == 0:
        edit_score -= 4.0
    if native_tables == 0 and native_charts == 0:
        edit_score -= 4.0

    scores = {
        "L1_integrity_15": round(max(0.0, l1_score), 2),
        "L2_L3_geometry_cjk_25": round(max(0.0, l2_score), 2),
        "editability_20": round(max(0.0, edit_score), 2),
        "audience_evidence_20": round(max(0.0, aud_score), 2),
    }
    total_0_80 = round(sum(scores.values()), 2)
    has_blocking = any(d.severity in ("critical", "high") for d in defects)
    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)

    return GateReport(
        target=str(path),
        audience=audience,
        passed=not has_blocking,
        elapsed_ms=elapsed_ms,
        zero_token=True,
        scores=scores,
        total_score_0_80=total_0_80,
        stats={
            "slides": len(prs.slides),
            "total_runs": total_runs,
            "hangul_runs": hangul_runs,
            "missing_ea_runs": missing_ea_runs,
            "native_tables": native_tables,
            "native_charts": native_charts,
            "notes_slides": notes_count,
        },
        defects=defects,
    )
