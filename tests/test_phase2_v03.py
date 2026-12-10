"""Phase 2 Tests: DeckIR v1, Mermaid-to-DrawingML, Template Induction, and 3-Tier Model Router."""

from pathlib import Path

from omni_ppt.gates.capability_profiler import profile_capabilities
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.ir.deck_ir import load_deck_ir, validate_deck_ir
from omni_ppt.ooxml.ir_compiler import compile_deck_ir, parse_mermaid_flowchart
from omni_ppt.ooxml.template_induction import induce_template_manifest, match_ir_to_template
from omni_ppt.router.model_router import ModelRouter


def test_deck_ir_compile_100_percent_capabilities_and_zero_defects(tmp_path: Path) -> None:
    ir_path = Path("examples/omni_ppt_v0.3_ir.yaml")
    ir = load_deck_ir(ir_path)
    val = validate_deck_ir(ir)
    assert val["valid"] is True

    out_pptx = tmp_path / "compiled.pptx"
    compile_deck_ir(ir_path, out_pptx)

    gate = evaluate_pptx(out_pptx, audience="technical")
    assert gate.passed is True
    assert gate.total_score_0_80 == 80.0
    assert gate.defects == []

    prof = profile_capabilities(out_pptx)
    assert prof["active_dimensions"] == "12/12"
    assert prof["overall_capability_utilization_pct"] >= 95.0  # 0 pics -> 50% on media dim (no Goodhart inflation)


def test_mermaid_flowchart_parser() -> None:
    nodes, edges = parse_mermaid_flowchart("flowchart LR\n A[Start] --> B[Build] --> C[Verify]")
    assert [n[0] for n in nodes] == ["A", "B", "C"]
    assert edges == [("A", "B"), ("B", "C")]


def test_template_induction_and_matching(tmp_path: Path) -> None:
    out_pptx = tmp_path / "ref.pptx"
    compile_deck_ir("examples/omni_ppt_v0.3_ir.yaml", out_pptx)
    manifest = induce_template_manifest(out_pptx)
    assert manifest["zero_token"] is True
    assert len(manifest["induced_slides"]) == 5
    types = [s["functional_type"] for s in manifest["induced_slides"]]
    assert "cover" in types and "process_flow" in types and "data_chart" in types and "comparison" in types

    matched = match_ir_to_template(manifest, ["cover", "process_flow", "data_chart"])
    assert all(m["exact_match"] for m in matched)


def test_three_tier_model_router_budget_enforcement() -> None:
    router = ModelRouter()
    assert router.route("validate_ir")["tier"] == "TIER_3_LOCAL"
    assert router.route("compile_ooxml")["tokens"] == 0
    assert router.route("architect_deck_scqa")["allowed"] is True
    assert router.route("architect_deck_scqa")["allowed"] is False  # Max 1 per deck
    assert router.route("rewrite_slide_copy", slide_id="s01")["allowed"] is True
    assert router.route("rewrite_slide_copy", slide_id="s01")["allowed"] is False  # Max 1 per slide
    tel = router.telemetry()
    assert tel["tier1_calls"] == 1
    assert tel["tier2_calls"] == 1
    assert tel["zero_token_calls"] == 2
