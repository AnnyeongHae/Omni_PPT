"""Phase 1 Core Tests: Capability Profiler (100%), Surgical OOXML Patcher, Claim Ledger, Native Showcase."""

from pathlib import Path

from omni_ppt.gates.capability_profiler import profile_capabilities
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.ir.claim_ledger import Claim, ClaimLedger
from omni_ppt.ooxml.native_showcase_builder import build_showcase_deck
from omni_ppt.ooxml.surgical_patcher import surgical_patch_pptx


def test_native_showcase_100_percent_capabilities_and_zero_defects(tmp_path: Path) -> None:
    out = tmp_path / "showcase.pptx"
    res = build_showcase_deck(out)
    assert res["slides"] == 6
    assert res["math_verified"]["passed"] is True

    gate = evaluate_pptx(out, audience="technical")
    assert gate.passed is True
    assert gate.total_score_0_80 == 80.0
    assert gate.defects == []

    prof = profile_capabilities(out)
    assert prof["active_dimensions"] == "12/12"
    assert prof["overall_capability_utilization_pct"] >= 95.0  # 0 pics -> 50% on media dim (no Goodhart inflation)


def test_surgical_ooxml_patcher_preserves_integrity(tmp_path: Path) -> None:
    src = tmp_path / "src.pptx"
    dst = tmp_path / "patched.pptx"
    build_showcase_deck(src)

    patch_res = surgical_patch_pptx(
        src,
        dst,
        text_replacements={"v0.2.0": "v0.2.1"},
        enforce_ea_font="Malgun Gothic",
    )
    assert patch_res["text_nodes_patched"] >= 1
    gate = evaluate_pptx(dst, audience="technical")
    assert gate.passed is True
    assert gate.total_score_0_80 == 80.0


def test_claim_ledger_math_detection() -> None:
    ledger = ClaimLedger([
        Claim("b", 400.0, "원", "before", "csv"),
        Claim("a", 150.0, "원", "after", "csv"),
    ])
    assert ledger.verify_pct_change("b", "a", 62.5)["passed"] is True
    assert ledger.verify_pct_change("b", "a", 50.0)["passed"] is False
