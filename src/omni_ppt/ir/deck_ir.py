"""Canonical DeckIR v1 Schema & Zero-Token Validator (STE-01..09)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import yaml

from omni_ppt.ir.claim_ledger import Claim, ClaimLedger

VALID_SLIDE_TYPES = {
    "cover",
    "agenda",
    "exec_summary",
    "problem",
    "comparison",
    "process_flow",
    "data_chart",
    "evidence_gallery",
    "roadmap",
    "cta",
}
VALID_BLOCK_TYPES = {
    "rich_text",
    "bullets",
    "kpi_group",
    "table",
    "chart",
    "mermaid_flow",
    "two_col_bullets",
    "editorial_split",
    "full_bleed_hero",
    "cutout_feature",
    "device_mockup",
    "bento_grid",
    "cta_banner",
}


def load_deck_ir(path: str | Path) -> dict[str, Any]:
    p = Path(path)
    data = yaml.safe_load(p.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("DeckIR root must be a YAML/JSON mapping.")
    return data


def validate_deck_ir(ir: dict[str, Any]) -> dict[str, Any]:
    """Deterministically validate DeckIR v1 structure, claims, and arithmetic at 0 tokens."""
    errors: list[str] = []
    meta = ir.get("meta")
    if not isinstance(meta, dict):
        errors.append("Missing required 'meta' mapping.")
    else:
        for req in ("title", "audience", "decision_question"):
            if not meta.get(req):
                errors.append(f"meta.{req} is required.")

    claims_raw = ir.get("claims", [])
    claims: list[Claim] = []
    for c in claims_raw:
        try:
            claims.append(
                Claim(
                    claim_id=str(c["claim_id"]),
                    value=float(c["value"]),
                    unit=str(c.get("unit", "")),
                    period=str(c.get("period", "")),
                    source=str(c.get("source", "")),
                    status=str(c.get("status", "verified")),
                )
            )
        except Exception as exc:
            errors.append(f"Invalid claim entry: {exc}")

    ledger = ClaimLedger(claims)
    for chk in ir.get("math_checks", []):
        res = ledger.verify_pct_change(chk["before_id"], chk["after_id"], float(chk["claimed_pct"]))
        if not res["passed"]:
            errors.append(
                f"Math mismatch for {chk['before_id']}->{chk['after_id']}: "
                f"expected {res['expected_pct']}%, claimed {res['claimed_pct']}%"
            )

    slides = ir.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append("DeckIR must contain a non-empty 'slides' list.")
    else:
        seen_ids: set[str] = set()
        for i, sl in enumerate(slides, start=1):
            sid = sl.get("slide_id")
            if not sid or sid in seen_ids:
                errors.append(f"Slide {i}: missing or duplicate slide_id '{sid}'.")
            else:
                seen_ids.add(sid)
            stype = sl.get("slide_type")
            if stype not in VALID_SLIDE_TYPES:
                errors.append(f"Slide {sid}: invalid slide_type '{stype}'.")
            if not sl.get("title"):
                errors.append(f"Slide {sid}: missing action title.")
            if not sl.get("speaker_notes"):
                errors.append(f"Slide {sid}: missing speaker_notes.")
            blocks = sl.get("blocks", [])
            if not blocks:
                errors.append(f"Slide {sid}: must have at least one block.")
            for blk in blocks:
                btype = blk.get("type")
                if btype not in VALID_BLOCK_TYPES:
                    errors.append(f"Slide {sid}: unsupported block type '{btype}'.")

    return {
        "valid": len(errors) == 0,
        "slides": len(slides) if isinstance(slides, list) else 0,
        "claims": len(claims),
        "errors": errors,
        "zero_token": True,
    }
