"""3-Tier Cost-Bounded Model Router & Budget Circuit Breaker (STE-81..87)."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

ZERO_TOKEN_TASKS = {
    "validate_ir",
    "induce_template",
    "compile_ooxml",
    "surgical_patch",
    "verify_gate_l1_l3",
    "profile_capabilities",
    "verify_com_pdf",
    "claim_math_check",
    "mutation_bench",
}
TIER2_SLIDE_TASKS = {"rewrite_slide_copy", "generate_speaker_notes", "targeted_slide_repair"}
TIER1_ARCHITECT_TASKS = {"architect_deck_scqa", "resolve_evidence_conflict"}


@dataclass
class RouteBudget:
    max_tier1_calls_per_deck: int = 1
    max_tier2_calls_per_slide: int = 1
    max_repair_strikes: int = 2
    tier1_used: int = 0
    tier2_used_by_slide: dict[str, int] = field(default_factory=dict)
    zero_token_calls: int = 0


class ModelRouter:
    """Enforce Zero-Token First routing and hard call ceilings for Tier 1 (Astra) and Tier 2 (Sol)."""

    def __init__(self, budget: RouteBudget | None = None) -> None:
        self.budget = budget or RouteBudget()

    def route(self, task: str, slide_id: str | None = None) -> dict[str, Any]:
        if task in ZERO_TOKEN_TASKS:
            self.budget.zero_token_calls += 1
            return {"task": task, "tier": "TIER_3_LOCAL", "model": "local-python-deterministic", "allowed": True, "tokens": 0}

        if task in TIER2_SLIDE_TASKS:
            sid = slide_id or "_global"
            used = self.budget.tier2_used_by_slide.get(sid, 0)
            if used >= self.budget.max_tier2_calls_per_slide:
                return {"task": task, "tier": "TIER_2_SPECIALIST", "model": "gpt-6.2-sol", "allowed": False, "reason": "slide_budget_exceeded"}
            self.budget.tier2_used_by_slide[sid] = used + 1
            return {"task": task, "tier": "TIER_2_SPECIALIST", "model": "gpt-6.2-sol", "allowed": True, "slide_id": sid}

        if task in TIER1_ARCHITECT_TASKS:
            if self.budget.tier1_used >= self.budget.max_tier1_calls_per_deck:
                return {"task": task, "tier": "TIER_1_ARCHITECT", "model": "gpt-6.2-astra", "allowed": False, "reason": "deck_tier1_budget_exceeded"}
            self.budget.tier1_used += 1
            return {"task": task, "tier": "TIER_1_ARCHITECT", "model": "gpt-6.2-astra", "allowed": True}

        return {"task": task, "tier": "UNKNOWN", "model": None, "allowed": False, "reason": "unregistered_task"}

    def telemetry(self) -> dict[str, Any]:
        total_llm = self.budget.tier1_used + sum(self.budget.tier2_used_by_slide.values())
        total_all = total_llm + self.budget.zero_token_calls
        zt_ratio = round(100.0 * self.budget.zero_token_calls / max(1, total_all), 1)
        return {
            "zero_token_calls": self.budget.zero_token_calls,
            "tier1_calls": self.budget.tier1_used,
            "tier2_calls": sum(self.budget.tier2_used_by_slide.values()),
            "zero_token_ratio_pct": zt_ratio,
        }
