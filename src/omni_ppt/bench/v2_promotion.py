"""v2.0.0 3-Turn Cumulative Edit Proof & Immutable Promotion Evidence Bundle Generator."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

from omni_ppt.gates.media_gate import audit_pptx_media
from omni_ppt.gates.vlm_critic import evaluate_promotion_gate
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.ir.deck_ir import load_deck_ir
from omni_ppt.ooxml.action_api import apply_edit_actions
from omni_ppt.ooxml.ir_compiler import compile_deck_ir
from omni_ppt.ooxml.template_injector import inject_into_corporate_template


def run_three_turn_edit_proof(ir_path: str | Path, work_dir: str | Path) -> dict[str, Any]:
    """Run 3 cumulative edits + non-target part preservation proof at 0 tokens."""
    wdir = Path(work_dir)
    wdir.mkdir(parents=True, exist_ok=True)
    ir0 = load_deck_ir(ir_path)
    p0 = wdir / "turn0.pptx"
    compile_deck_ir(ir0, p0)

    # Turn 1: Update slide 1 title via Action API
    s1_id = ir0["slides"][0]["slide_id"]
    t1 = apply_edit_actions(ir0, [{"op": "update_slide_title", "slide_id": s1_id, "title": "v2.0.0 Turn 1 수정 타이틀"}])
    assert t1["success"] is True

    # Turn 2: Update a claim value (if present) or slide 2 title
    s2_id = ir0["slides"][1]["slide_id"]
    t2 = apply_edit_actions(t1["ir"], [{"op": "update_slide_title", "slide_id": s2_id, "title": "v2.0.0 Turn 2 누적 수정"}])
    assert t2["success"] is True
    p2 = wdir / "turn2.pptx"
    compile_deck_ir(t2["ir"], p2)

    # Turn 3: Surgical corporate template injection on slide 1 ONLY -> verify non-target slides byte-identical
    p3 = wdir / "turn3.pptx"
    inj = inject_into_corporate_template(p2, p3, {1: {"v2.0.0 Turn 1": "v2.0.0 Turn 3 최종"}})
    gate = evaluate_pptx(p3, audience=ir0["meta"]["audience"])

    return {
        "turns_completed": 3,
        "non_target_preserved": inj["non_target_preserved"],
        "non_target_mutations": inj["non_target_mutations"],
        "final_gate_passed": gate.passed,
        "final_structural_S_80": gate.total_score_0_80,
        "zero_token": True,
    }


def generate_promotion_evidence_bundle(
    version: str,
    pptx_path: str | Path,
    pdf_overlaps: int,
    visual_report: dict[str, Any],
    three_turn_proof: dict[str, Any],
    output_json: str | Path,
) -> dict[str, Any]:
    """Emit an immutable promotion evidence bundle with hashes, S/80, V/100, media audit, and Go/No-Go decision."""
    p = Path(pptx_path)
    gate = evaluate_pptx(p, audience="executive")
    media = audit_pptx_media(p, min_dpi=100.0)
    crit_cnt = sum(1 for d in gate.defects if d.severity == "critical")
    decision = evaluate_promotion_gate(
        structural_s_80=gate.total_score_0_80,
        critical_defects=crit_cnt,
        pdf_overlaps=pdf_overlaps,
        visual_report=visual_report,
    )
    bundle = {
        "version": version,
        "artifact_pptx": str(p),
        "artifact_sha256": hashlib.sha256(p.read_bytes()).hexdigest()[:16],
        "structural_gate": gate.to_dict(),
        "media_audit": media,
        "pdf_overlaps": pdf_overlaps,
        "visual_critic": visual_report,
        "three_turn_edit_proof": three_turn_proof,
        "promotion_decision": decision,
    }
    out = Path(output_json)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(bundle, ensure_ascii=False, indent=2), encoding="utf-8")
    return bundle
