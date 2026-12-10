"""Phase 3 v1.0.0 Tests: 20-Scenario OmniPPT-Bench, Slide DAG Cache, Action API & Omni-Export."""

from omni_ppt.bench.full_suite import run_full_20_suite


def test_omnippt_bench_full_20_scenarios_zero_token() -> None:
    res = run_full_20_suite("examples/omni_ppt_v0.3_ir.yaml")
    assert res["zero_token"] is True
    assert res["total_scenarios"] == 20
    assert res["passed_scenarios"] == 20
    assert res["pass_rate_pct"] == 100.0
    assert res["mutation_recall_pct"] == 100.0
    assert res["all_passed"] is True
    assert res["elapsed_ms"] < 10000.0
