"""OmniPPT-Bench Zero-Token Mutation & Baseline Evaluator."""

from __future__ import annotations

import tempfile
from pathlib import Path
from typing import Any

from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt

from omni_ppt.gates.zero_token_gate import NS_A, evaluate_pptx


def _set_ea_font(run: Any, typeface: str) -> None:
    rpr = run._r.get_or_add_rPr()
    ea = rpr.find(f"{{{NS_A}}}ea")
    if ea is None:
        ea = etree.SubElement(rpr, f"{{{NS_A}}}ea")
    ea.set("typeface", typeface)


def _build_clean_senior_deck(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[5])  # Title Only (non-blank)
    if slide.shapes.title:
        slide.shapes.title.text = ""
    tb = slide.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(11.5), Inches(1.2))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = "쉽게 이해하는 매장 홍보 안내"
    run.font.name = "Malgun Gothic"
    run.font.size = Pt(28)
    _set_ea_font(run, "Malgun Gothic")

    tbl_shape = slide.shapes.add_table(2, 2, Inches(0.8), Inches(2.2), Inches(10.0), Inches(2.0))
    for r_idx, row_vals in enumerate([("항목", "결과"), ("클릭 단가", "400원에서 150원으로 절감")]):
        for c_idx, val in enumerate(row_vals):
            cell = tbl_shape.table.cell(r_idx, c_idx)
            cell.text = ""
            r = cell.text_frame.paragraphs[0].add_run()
            r.text = val
            r.font.name = "Malgun Gothic"
            r.font.size = Pt(16)
            _set_ea_font(r, "Malgun Gothic")

    slide.notes_slide.notes_text_frame.text = "발표자 노트: 핵심 수치의 출처와 기준 기간을 함께 설명합니다."
    prs.save(str(path))


def _build_mutated_clipped_footer(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(7.8), Inches(10.0), Inches(0.5))  # Outside 7.5"
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = "경계 밖으로 잘리는 바닥글"
    r.font.size = Pt(14)
    _set_ea_font(r, "Malgun Gothic")
    prs.save(str(path))


def _build_mutated_jargon_slop(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(10.0), Inches(1.5))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = "build_app.py API로 혁신적인 패러다임 시너지 극대화 달성"
    r.font.size = Pt(10)
    _set_ea_font(r, "Malgun Gothic")
    prs.save(str(path))


def _build_mutated_missing_ea(path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.0), Inches(10.0), Inches(1.0))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text = "한글 폰트 a:ea 선언이 누락된 슬라이드"
    r.font.name = "Paperlogy"
    r.font.size = Pt(18)
    prs.save(str(path))


def run_mutation_suite() -> dict[str, Any]:
    """Run 1 clean positive case + 3 adversarial mutation cases with 0 tokens."""
    with tempfile.TemporaryDirectory(prefix="omnippt_bench_") as tmp:
        root = Path(tmp)
        clean_p = root / "clean_senior.pptx"
        m1_p = root / "D1_clipped_footer.pptx"
        m2_p = root / "D2_jargon_slop.pptx"
        m3_p = root / "D3_missing_ea.pptx"

        _build_clean_senior_deck(clean_p)
        _build_mutated_clipped_footer(m1_p)
        _build_mutated_jargon_slop(m2_p)
        _build_mutated_missing_ea(m3_p)

        clean_rep = evaluate_pptx(clean_p, audience="senior")
        m1_rep = evaluate_pptx(m1_p, audience="senior")
        m2_rep = evaluate_pptx(m2_p, audience="senior")
        m3_rep = evaluate_pptx(m3_p, audience="senior")

        cases = [
            {
                "id": "A2_clean_senior_baseline",
                "expected_pass": True,
                "actual_pass": clean_rep.passed,
                "score_0_80": clean_rep.total_score_0_80,
                "elapsed_ms": clean_rep.elapsed_ms,
                "rule_ids": [d.rule_id for d in clean_rep.defects],
            },
            {
                "id": "D1_clipped_footer",
                "expected_pass": False,
                "expected_rule": "OBJECT_OUTSIDE_SLIDE",
                "actual_pass": m1_rep.passed,
                "detected": any(d.rule_id == "OBJECT_OUTSIDE_SLIDE" for d in m1_rep.defects),
                "elapsed_ms": m1_rep.elapsed_ms,
                "rule_ids": [d.rule_id for d in m1_rep.defects],
            },
            {
                "id": "D2_jargon_and_slop",
                "expected_pass": False,
                "expected_rule": "FORBIDDEN_JARGON",
                "actual_pass": m2_rep.passed,
                "detected": any(d.rule_id == "FORBIDDEN_JARGON" for d in m2_rep.defects)
                and any(d.rule_id == "AI_SLOP" for d in m2_rep.defects),
                "elapsed_ms": m2_rep.elapsed_ms,
                "rule_ids": [d.rule_id for d in m2_rep.defects],
            },
            {
                "id": "D3_missing_cjk_ea_font",
                "expected_pass": False,
                "expected_rule": "MISSING_CJK_EA_FONT",
                "actual_pass": m3_rep.passed,
                "detected": any(d.rule_id == "MISSING_CJK_EA_FONT" for d in m3_rep.defects),
                "elapsed_ms": m3_rep.elapsed_ms,
                "rule_ids": [d.rule_id for d in m3_rep.defects],
            },
        ]

        mutation_cases = [c for c in cases if not c["expected_pass"]]
        detected_count = sum(1 for c in mutation_cases if c.get("detected"))
        recall = round(100.0 * detected_count / max(1, len(mutation_cases)), 2)

        return {
            "suite": "OmniPPT-Bench Zero-Token Core",
            "zero_token": True,
            "clean_passed": clean_rep.passed,
            "clean_score_0_80": clean_rep.total_score_0_80,
            "mutation_recall_pct": recall,
            "all_assertions_ok": clean_rep.passed and recall == 100.0,
            "cases": cases,
        }
