"""Unit tests for Omni_PPT Zero-Token Gate and Mutation Suite."""

from omni_ppt.bench.runner import run_mutation_suite


def test_zero_token_mutation_suite_100_percent_recall() -> None:
    res = run_mutation_suite()
    assert res["zero_token"] is True
    assert res["clean_passed"] is True
    assert res["clean_score_0_80"] >= 75.0
    assert res["mutation_recall_pct"] == 100.0
    assert res["all_assertions_ok"] is True
