"""v2.0.0 Promotion Tests: S=80/V=40 No-Go Enforcement, VLM Budget Hold, 3-Turn Proof & Evidence Bundle."""

from pathlib import Path

from omni_ppt.bench.v2_promotion import generate_promotion_evidence_bundle, run_three_turn_edit_proof
from omni_ppt.gates.vlm_critic import SlideVisualScore, VisualCriticGate, evaluate_promotion_gate
from omni_ppt.ooxml.ir_compiler import compile_deck_ir


def test_v20_nogo_when_structural_perfect_but_visual_poor(tmp_path: Path) -> None:
    """Astra Golden Law: S=80/80 + V=40/100 MUST be NO_GO."""
    critic = VisualCriticGate(tmp_path / "vlm_cache.json", max_budget_usd=0.20)
    poor_scores = [
        SlideVisualScore("s01", 10, 10, 8, 6, 6, ["claim_missing"], "flat ugly box"),
        SlideVisualScore("s02", 10, 10, 8, 6, 6, [], "low visual hierarchy"),
    ]
    vrep = critic.evaluate_deck_scores(poor_scores, "rhash1", "bhash1")
    assert vrep["mean_V_100"] == 40.0

    decision = evaluate_promotion_gate(structural_s_80=80.0, critical_defects=0, pdf_overlaps=0, visual_report=vrep)
    assert decision["decision"] == "NO_GO"
    assert decision["passed"] is False
    assert any("mean_V" in r for r in decision["blocking_reasons"])


def test_v20_budget_exhaustion_marks_unevaluated_and_blocks_promotion(tmp_path: Path) -> None:
    critic = VisualCriticGate(tmp_path / "vlm_cache.json", max_budget_usd=0.02)
    scores = [SlideVisualScore("s01", 23, 24, 18, 13, 13, [])]
    vrep = critic.evaluate_deck_scores(scores, "rhash_over", "bhash_over", est_call_cost_usd=0.05)
    assert vrep["status"] == "unevaluated"
    assert vrep["promotion_blocked"] is True

    decision = evaluate_promotion_gate(80.0, 0, 0, vrep)
    assert decision["decision"] == "NO_GO"


def test_v20_three_turn_edit_and_promotion_evidence_bundle(tmp_path: Path) -> None:
    # 1. Run 3-turn cumulative edit proof on v1.1 editorial IR (offline deterministic)
    proof = run_three_turn_edit_proof("examples/omni_ppt_v1.1_editorial.yaml", tmp_path / "turns")
    assert proof["turns_completed"] == 3
    assert proof["non_target_preserved"] is True
    assert proof["final_gate_passed"] is True

    # 2. Generate immutable promotion evidence bundle with passing S=80 & V>=85
    pptx_p = tmp_path / "candidate.pptx"
    compile_deck_ir("examples/omni_ppt_v1.1_editorial.yaml", pptx_p)
    critic = VisualCriticGate(tmp_path / "vlm_cache.json", max_budget_usd=0.50)
    strong_scores = [
        SlideVisualScore("s01", 23, 24, 18, 14, 13, []),
        SlideVisualScore("s02", 22, 23, 17, 13, 13, []),
    ]
    vrep = critic.evaluate_deck_scores(strong_scores, "rhash_ok", "bhash_ok")
    assert vrep["cache_hit"] is False
    # Second call with same hashes -> 0-cost cache hit
    vrep2 = critic.evaluate_deck_scores(strong_scores, "rhash_ok", "bhash_ok")
    assert vrep2["cache_hit"] is True

    bundle_path = tmp_path / "promotion_evidence_bundle.json"
    bundle = generate_promotion_evidence_bundle("2.0.0", pptx_p, 0, vrep, proof, bundle_path)
    assert bundle_path.exists()
    assert bundle["promotion_decision"]["decision"] == "GO"
    assert bundle["promotion_decision"]["passed"] is True
