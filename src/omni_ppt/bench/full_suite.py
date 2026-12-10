"""OmniPPT-Bench v1.0.0 — 20-Scenario 4-Track Zero-Token Full Regression Suite (STE-91..95)."""

from __future__ import annotations

import tempfile
import time
from pathlib import Path
from typing import Any

from omni_ppt.bench.runner import run_mutation_suite
from omni_ppt.cache.dag_cache import SlideDAGCache
from omni_ppt.gates.capability_profiler import profile_capabilities
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.ir.claim_ledger import Claim, ClaimLedger
from omni_ppt.ir.deck_ir import load_deck_ir, validate_deck_ir
from omni_ppt.ooxml.action_api import apply_edit_actions
from omni_ppt.ooxml.ir_compiler import compile_deck_ir, parse_mermaid_flowchart
from omni_ppt.ooxml.native_showcase_builder import build_showcase_deck
from omni_ppt.ooxml.omni_export import export_handout_and_qa
from omni_ppt.ooxml.surgical_patcher import surgical_patch_pptx
from omni_ppt.ooxml.template_induction import induce_template_manifest, match_ir_to_template
from omni_ppt.router.model_router import ModelRouter


def run_full_20_suite(ir_yaml_path: str | Path = "examples/omni_ppt_v0.3_ir.yaml") -> dict[str, Any]:
    """Execute all 20 scenarios across Tracks A, B, C, and D at 0 LLM tokens."""
    t0 = time.perf_counter()
    results: list[dict[str, Any]] = []

    def rec(sid: str, track: str, passed: bool, detail: str) -> None:
        results.append({"id": sid, "track": track, "passed": bool(passed), "detail": detail})

    with tempfile.TemporaryDirectory(prefix="omnippt_v10_bench_") as tmp:
        root = Path(tmp)
        ir_src = Path(ir_yaml_path)
        ir = load_deck_ir(ir_src)

        # ── Track A: Native Synthesis (5 scenarios) ──
        show_p = root / "a1_showcase.pptx"
        build_showcase_deck(show_p)
        g_a1 = evaluate_pptx(show_p, audience="technical")
        p_a1 = profile_capabilities(show_p)
        rec("A1_showcase_6slide", "A", g_a1.passed and p_a1["overall_capability_utilization_pct"] == 100.0, f"gate={g_a1.total_score_0_80}/80, cap={p_a1['overall_capability_utilization_pct']}%")

        ir_p = root / "a2_deckir.pptx"
        compile_deck_ir(ir, ir_p)
        g_a2 = evaluate_pptx(ir_p, audience="technical")
        p_a2 = profile_capabilities(ir_p)
        rec("A2_deckir_5slide", "A", g_a2.passed and p_a2["overall_capability_utilization_pct"] == 100.0, f"gate={g_a2.total_score_0_80}/80, cap={p_a2['overall_capability_utilization_pct']}%")

        mut = run_mutation_suite()
        rec("A3_clean_senior_accessible", "A", mut["clean_passed"] and mut["clean_score_0_80"] == 80.0, f"score={mut['clean_score_0_80']}/80")

        nodes, edges = parse_mermaid_flowchart("flowchart LR\n A[In] --> B[Induce] --> C[Compile] --> D[Gate]")
        rec("A4_mermaid_4node_chain", "A", len(nodes) == 4 and len(edges) == 3, f"nodes={len(nodes)}, edges={len(edges)}")

        handout_p = root / "a5_handout.md"
        exp = export_handout_and_qa(ir, handout_p)
        rec("A5_handout_omni_export", "A", handout_p.exists() and exp["slides"] == 5 and exp["claims"] == 3, f"slides={exp['slides']}, claims={exp['claims']}")

        # ── Track B: Template Induction & Multi-Turn Manipulation (5 scenarios) ──
        manifest = induce_template_manifest(ir_p)
        rec("B1_template_induction", "B", len(manifest["induced_slides"]) == 5 and bool(manifest["theme"]["colors"]), f"slides={len(manifest['induced_slides'])}")

        matched = match_ir_to_template(manifest, ["cover", "process_flow", "data_chart", "comparison"])
        rec("B2_ir_template_matching", "B", all(m["exact_match"] for m in matched), f"exact={sum(1 for m in matched if m['exact_match'])}/4")

        patched_p = root / "b3_patched.pptx"
        pres = surgical_patch_pptx(ir_p, patched_p, text_replacements={"v0.3.0": "v1.0.0"}, enforce_ea_font="Malgun Gothic")
        g_b3 = evaluate_pptx(patched_p, audience="technical")
        rec("B3_surgical_text_patch", "B", pres["text_nodes_patched"] >= 1 and g_b3.passed, f"patched={pres['text_nodes_patched']}, gate={g_b3.passed}")

        act_ok = apply_edit_actions(ir, [{"op": "update_slide_title", "slide_id": "s01_cover", "title": "v1.0.0 업데이트된 타이틀"}])
        rec("B4_multiturn_action_edit", "B", act_ok["success"] and not act_ok["rolled_back"], f"applied={act_ok.get('applied_actions')}")

        act_bad = apply_edit_actions(ir, [{"op": "update_slide_title", "slide_id": "s01_cover", "title": ""}])
        rec("B5_multiturn_auto_rollback", "B", (not act_bad["success"]) and act_bad["rolled_back"], "rolled_back=True")

        # ── Track C: CJK, Fact-Lock, DAG Cache & Routing (5 scenarios) ──
        rec("C1_cjk_100pct_ea", "C", g_a1.stats["missing_ea_runs"] == 0 and g_a2.stats["missing_ea_runs"] == 0, "missing_ea=0")

        ledger = ClaimLedger([Claim("b", 400.0, "원", "before", "src"), Claim("a", 150.0, "원", "after", "src")])
        m_ok = ledger.verify_pct_change("b", "a", 62.5)
        rec("C2_claim_math_pass", "C", m_ok["passed"], f"expected={m_ok['expected_pct']}%")

        cache = SlideDAGCache(root / "dag_cache.json")
        cache.plan_rebuild(ir)  # warm cache
        plan_noop = cache.plan_rebuild(ir)
        ir_1edit = apply_edit_actions(ir, [{"op": "update_slide_title", "slide_id": "s04_table", "title": "수정된 4번 슬라이드"}])["ir"]
        plan_1edit = cache.plan_rebuild(ir_1edit)
        rec("C3_dag_cache_single_slide_hit", "C", plan_noop["noop_build"] and plan_1edit["cache_hit_ratio_pct"] == 80.0 and plan_1edit["invalidated_slides"] == ["s04_table"], f"noop=100%, 1edit_hit={plan_1edit['cache_hit_ratio_pct']}%")

        ir_claim_edit = apply_edit_actions(ir_1edit, [{"op": "update_claim_value", "claim_id": "ste_v03", "value": 97}])["ir"]
        plan_cascade = cache.plan_rebuild(ir_claim_edit)
        rec("C4_dag_cache_claim_cascade", "C", "s01_cover" in plan_cascade["invalidated_slides"] and len(plan_cascade["cache_hits"]) == 4, f"invalidated={plan_cascade['invalidated_slides']}")

        router = ModelRouter()
        r1 = router.route("compile_ooxml")
        r2 = router.route("architect_deck_scqa")
        r3 = router.route("architect_deck_scqa")
        rec("C5_router_budget_circuit_breaker", "C", r1["tokens"] == 0 and r2["allowed"] and (not r3["allowed"]), f"telemetry={router.telemetry()}")

        # ── Track D: Adversarial Mutation Suite (5 negative scenarios, 100% Recall) ──
        mut_map = {c["id"]: c for c in mut["cases"]}
        rec("D1_clipped_footer", "D", mut_map["D1_clipped_footer"]["detected"], "detected OBJECT_OUTSIDE_SLIDE")
        rec("D2_jargon_and_slop", "D", mut_map["D2_jargon_and_slop"]["detected"], "detected FORBIDDEN_JARGON+AI_SLOP")
        rec("D3_missing_cjk_ea_font", "D", mut_map["D3_missing_cjk_ea_font"]["detected"], "detected MISSING_CJK_EA_FONT")

        m_bad = ledger.verify_pct_change("b", "a", 50.0)
        rec("D4_broken_claim_math", "D", not m_bad["passed"], "rejected 50.0% vs 62.5%")

        bad_ir = validate_deck_ir({"meta": {"title": "bad"}, "slides": []})
        rec("D5_invalid_deck_ir_rejected", "D", not bad_ir["valid"], f"errors={len(bad_ir['errors'])}")

    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
    passed_count = sum(1 for r in results if r["passed"])
    track_d = [r for r in results if r["track"] == "D"]
    mut_recall = round(100.0 * sum(1 for r in track_d if r["passed"]) / max(1, len(track_d)), 2)

    return {
        "suite": "OmniPPT-Bench v1.0.0 Full 20-Scenario Suite",
        "zero_token": True,
        "total_scenarios": len(results),
        "passed_scenarios": passed_count,
        "pass_rate_pct": round(100.0 * passed_count / max(1, len(results)), 1),
        "mutation_recall_pct": mut_recall,
        "elapsed_ms": elapsed_ms,
        "all_passed": passed_count == len(results),
        "results": results,
    }
