"""2-Stage Cost-Bounded VLM Visual Critic Gate & S/80 + V/100 Promotion Judge (v2.0.0)."""

from __future__ import annotations

import hashlib
import json
import math
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class SlideVisualScore:
    slide_id: str
    info_hierarchy_25: float
    readability_contrast_25: float
    visual_evidence_fit_20: float
    whitespace_alignment_15: float
    deck_rhythm_consistency_15: float
    unread_claims: list[str]
    fix_rationale: str = ""

    @property
    def total_v100(self) -> float:
        return round(
            self.info_hierarchy_25
            + self.readability_contrast_25
            + self.visual_evidence_fit_20
            + self.whitespace_alignment_15
            + self.deck_rhythm_consistency_15,
            2,
        )


def compute_p10(values: list[float]) -> float:
    if not values:
        return 0.0
    s = sorted(values)
    idx = max(0, math.floor(0.10 * (len(s) - 1)))
    return round(s[idx], 2)


class VisualCriticGate:
    """Cost-bounded 2-stage critic with render-hash caching and hard S/80 + V/100 separation."""

    def __init__(self, cache_path: str | Path, max_budget_usd: float = 0.50, max_repair_strikes: int = 2) -> None:
        self.cache_path = Path(cache_path)
        self.max_budget_usd = max_budget_usd
        self.max_repair_strikes = max_repair_strikes
        self.spent_usd = 0.0
        self.cache: dict[str, Any] = self._load()

    def _load(self) -> dict[str, Any]:
        if self.cache_path.exists():
            return json.loads(self.cache_path.read_text(encoding="utf-8"))
        return {"critiques": {}}

    def _save(self) -> None:
        self.cache_path.parent.mkdir(parents=True, exist_ok=True)
        self.cache_path.write_text(json.dumps(self.cache, ensure_ascii=False, indent=2), encoding="utf-8")

    def make_cache_key(self, render_hash: str, brief_hash: str, judge_model: str, rubric_version: str = "v2.0") -> str:
        raw = f"{render_hash}:{brief_hash}:{judge_model}:{rubric_version}".encode("utf-8")
        return hashlib.sha256(raw).hexdigest()[:16]

    def evaluate_deck_scores(
        self,
        slide_scores: list[SlideVisualScore],
        render_hash: str,
        brief_hash: str,
        judge_model: str = "vlm-critic-v2",
        est_call_cost_usd: float = 0.04,
    ) -> dict[str, Any]:
        key = self.make_cache_key(render_hash, brief_hash, judge_model)
        if key in self.cache["critiques"]:
            return {"cache_hit": True, **self.cache["critiques"][key]}

        if self.spent_usd + est_call_cost_usd > self.max_budget_usd:
            return {
                "status": "unevaluated",
                "reason": "vlm_budget_exhausted",
                "promotion_blocked": True,
                "spent_usd": self.spent_usd,
            }

        self.spent_usd = round(self.spent_usd + est_call_cost_usd, 4)
        totals = [s.total_v100 for s in slide_scores]
        mean_v = round(sum(totals) / max(1, len(totals)), 2)
        p10_v = compute_p10(totals)
        flagged = [s.slide_id for s in slide_scores if s.total_v100 < 75.0 or bool(s.unread_claims)]

        result = {
            "status": "evaluated",
            "judge_model": judge_model,
            "mean_V_100": mean_v,
            "P10_V_100": p10_v,
            "flagged_slides": flagged,
            "slide_count": len(slide_scores),
            "cost_usd": est_call_cost_usd,
            "slides": [asdict(s) | {"total_v100": s.total_v100} for s in slide_scores],
        }
        self.cache["critiques"][key] = result
        self._save()
        return {"cache_hit": False, **result}


def evaluate_promotion_gate(
    structural_s_80: float,
    critical_defects: int,
    pdf_overlaps: int,
    visual_report: dict[str, Any],
    min_s: float = 76.0,
    min_v_mean: float = 85.0,
    min_v_p10: float = 75.0,
) -> dict[str, Any]:
    """Enforce hard Go/No-Go rule: S=80/80 + V=40/100 is ALWAYS No-Go; unevaluated VLM is ALWAYS No-Go."""
    reasons: list[str] = []
    if structural_s_80 < min_s:
        reasons.append(f"structural_S={structural_s_80} < {min_s}")
    if critical_defects > 0:
        reasons.append(f"critical_defects={critical_defects} > 0")
    if pdf_overlaps > 0:
        reasons.append(f"pdf_overlaps={pdf_overlaps} > 0")
    if visual_report.get("status") != "evaluated":
        reasons.append(f"visual_status={visual_report.get('status')} (promotion held)")
    else:
        if visual_report.get("mean_V_100", 0.0) < min_v_mean:
            reasons.append(f"mean_V={visual_report.get('mean_V_100')} < {min_v_mean}")
        if visual_report.get("P10_V_100", 0.0) < min_v_p10:
            reasons.append(f"P10_V={visual_report.get('P10_V_100')} < {min_v_p10}")

    return {
        "decision": "GO" if not reasons else "NO_GO",
        "passed": len(reasons) == 0,
        "structural_S_80": structural_s_80,
        "mean_V_100": visual_report.get("mean_V_100"),
        "P10_V_100": visual_report.get("P10_V_100"),
        "blocking_reasons": reasons,
    }
