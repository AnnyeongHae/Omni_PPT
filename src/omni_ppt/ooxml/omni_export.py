"""Omni-Export: Speaker Notes, Executive Handout & Q&A Grounding Pack (STE-97..98)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from omni_ppt.ir.claim_ledger import Claim, ClaimLedger
from omni_ppt.ir.deck_ir import load_deck_ir


def export_handout_and_qa(ir_or_path: dict[str, Any] | str | Path, out_md: str | Path) -> dict[str, Any]:
    """Generate a grounded presenter handout + Q&A cheat sheet from a DeckIR (0 tokens)."""
    ir = load_deck_ir(ir_or_path) if isinstance(ir_or_path, (str, Path)) else ir_or_path
    claims = [
        Claim(
            claim_id=str(c["claim_id"]),
            value=float(c["value"]),
            unit=str(c.get("unit", "")),
            period=str(c.get("period", "")),
            source=str(c.get("source", "")),
            status=str(c.get("status", "verified")),
        )
        for c in ir.get("claims", [])
    ]
    ledger = ClaimLedger(claims)
    R = ledger.render_tokens

    meta = ir["meta"]
    lines = [
        f"# {meta['title']} — Presenter Handout & Q&A Pack",
        "",
        f"- **Target Audience**: `{meta['audience']}`",
        f"- **Core Decision Question**: {meta['decision_question']}",
        "",
        "## Slide-by-Slide Speaker Notes",
    ]
    for i, sl in enumerate(ir["slides"], start=1):
        lines.append(f"### Slide {i}: {R(sl['title'])} (`{sl['slide_id']}`)")
        lines.append(f"- **Type**: `{sl['slide_type']}`")
        lines.append(f"- **Notes**: {R(sl['speaker_notes'])}")
        lines.append("")

    if claims:
        lines.append("## Verified Claim Ledger (Q&A Grounding)")
        lines.append("| Claim ID | Value | Period | Source | Status |")
        lines.append("| :--- | :--- | :--- | :--- | :--- |")
        for c in claims:
            lines.append(f"| `{c.claim_id}` | {c.value:g}{c.unit} | {c.period} | {c.source} | {c.status} |")

    out = Path(out_md)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return {"output": str(out), "slides": len(ir["slides"]), "claims": len(claims), "zero_token": True}
