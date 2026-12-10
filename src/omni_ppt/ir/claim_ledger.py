"""Zero-Token Claim Ledger & Deterministic Arithmetic Consistency Verifier (STE-51..54)."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any


@dataclass(frozen=True)
class Claim:
    claim_id: str
    value: float
    unit: str
    period: str
    source: str
    status: str = "verified"  # verified | estimated | pending


class ClaimLedger:
    def __init__(self, claims: list[Claim]) -> None:
        self._claims = {c.claim_id: c for c in claims}

    def get(self, claim_id: str) -> Claim:
        return self._claims[claim_id]

    def verify_pct_change(self, before_id: str, after_id: str, claimed_pct: float, tol: float = 0.2) -> dict[str, Any]:
        b = self.get(before_id).value
        a = self.get(after_id).value
        actual_pct = round(abs(a - b) / abs(b) * 100.0, 2) if b != 0 else 0.0
        ok = abs(actual_pct - claimed_pct) <= tol
        return {
            "before_id": before_id,
            "after_id": after_id,
            "expected_pct": actual_pct,
            "claimed_pct": claimed_pct,
            "passed": ok,
            "zero_token": True,
        }

    def render_tokens(self, text: str) -> str:
        out = text
        for cid, claim in self._claims.items():
            token = f"{{{{claim:{cid}}}}}"
            if token in out:
                formatted = f"{claim.value:g}{claim.unit}"
                out = out.replace(token, formatted)
        return out
