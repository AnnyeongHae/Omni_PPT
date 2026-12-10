"""Multi-Turn Declarative Action Patch API with Transactional Rollback & Diff (STE-41..42, 46..47)."""

from __future__ import annotations

import copy
from typing import Any

from omni_ppt.ir.deck_ir import validate_deck_ir


def apply_edit_actions(ir: dict[str, Any], actions: list[dict[str, Any]]) -> dict[str, Any]:
    """Apply multi-turn edit actions transactionally; auto-rollback if DeckIR validation fails (0 tokens)."""
    snapshot = copy.deepcopy(ir)
    mutated = copy.deepcopy(ir)
    applied: list[str] = []

    try:
        for act in actions:
            op = act["op"]
            if op == "update_slide_title":
                sid = act["slide_id"]
                found = False
                for sl in mutated["slides"]:
                    if sl["slide_id"] == sid:
                        sl["title"] = act["title"]
                        applied.append(f"update_slide_title:{sid}")
                        found = True
                        break
                if not found:
                    raise ValueError(f"Target slide_id not found: {sid}")
            elif op == "update_claim_value":
                cid = act["claim_id"]
                found = False
                for cl in mutated.get("claims", []):
                    if cl["claim_id"] == cid:
                        cl["value"] = float(act["value"])
                        applied.append(f"update_claim_value:{cid}")
                        found = True
                        break
                if not found:
                    raise ValueError(f"Target claim_id not found: {cid}")
            elif op == "delete_slide":
                sid = act["slide_id"]
                before_n = len(mutated["slides"])
                mutated["slides"] = [s for s in mutated["slides"] if s["slide_id"] != sid]
                if len(mutated["slides"]) == before_n:
                    raise ValueError(f"Target slide_id not found for delete: {sid}")
                applied.append(f"delete_slide:{sid}")
            elif op == "reorder_slides":
                order = act["order"]
                existing_ids = [s["slide_id"] for s in mutated["slides"]]
                if len(order) != len(existing_ids) or set(order) != set(existing_ids):
                    raise ValueError("reorder_slides requires an exact permutation of existing slide IDs.")
                by_id = {s["slide_id"]: s for s in mutated["slides"]}
                mutated["slides"] = [by_id[sid] for sid in order]
                applied.append("reorder_slides")
            elif op == "insert_slide":
                idx = int(act.get("index", len(mutated["slides"])))
                mutated["slides"].insert(idx, act["slide"])
                applied.append(f"insert_slide:{act['slide'].get('slide_id')}")
            else:
                raise ValueError(f"Unsupported action op: {op}")

        val = validate_deck_ir(mutated)
        if not val["valid"]:
            return {
                "success": False,
                "rolled_back": True,
                "errors": val["errors"],
                "ir": snapshot,
                "zero_token": True,
            }
        return {
            "success": True,
            "rolled_back": False,
            "applied_actions": applied,
            "ir": mutated,
            "zero_token": True,
        }
    except Exception as exc:
        return {
            "success": False,
            "rolled_back": True,
            "errors": [str(exc)],
            "ir": snapshot,
            "zero_token": True,
        }
