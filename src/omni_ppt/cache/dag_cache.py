"""Slide-Level Dependency DAG & Incremental Build Cache (STE-43..45)."""

from __future__ import annotations

import hashlib
import json
import re
from pathlib import Path
from typing import Any

CLAIM_TOKEN_RE = re.compile(r"\{\{claim:([a-zA-Z0-9_]+)\}\}")


def _sha256(obj: Any) -> str:
    payload = json.dumps(obj, sort_keys=True, ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(payload).hexdigest()[:16]


def extract_referenced_claims(slide_spec: dict[str, Any]) -> list[str]:
    raw = json.dumps(slide_spec, ensure_ascii=False)
    return sorted(set(CLAIM_TOKEN_RE.findall(raw)))


class SlideDAGCache:
    """Tracks per-slide content + referenced claim hashes for O(1) incremental rebuilds (0 tokens)."""

    def __init__(self, cache_path: str | Path) -> None:
        self.path = Path(cache_path)
        self.state: dict[str, Any] = self._load()

    def _load(self) -> dict[str, Any]:
        if self.path.exists():
            return json.loads(self.path.read_text(encoding="utf-8"))
        return {"slides": {}}

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(json.dumps(self.state, ensure_ascii=False, indent=2), encoding="utf-8")

    def plan_rebuild(self, ir: dict[str, Any], compiler_version: str = "1.1.0") -> dict[str, Any]:
        claims_map = {str(c["claim_id"]): c for c in ir.get("claims", [])}
        cached_slides = self.state.get("slides", {})
        slides_list = ir.get("slides", [])
        total_count = len(slides_list)
        meta_theme = ir.get("meta", {}).get("theme", "default")

        hits: list[str] = []
        invalidated: list[str] = []
        new_hashes: dict[str, dict[str, Any]] = {}

        for idx, sl in enumerate(slides_list, start=1):
            sid = str(sl["slide_id"])
            ref_claims = extract_referenced_claims(sl)
            dep_claims = {cid: claims_map.get(cid) for cid in ref_claims}
            composite_hash = _sha256({
                "slide": sl,
                "claims": dep_claims,
                "slide_index": idx,
                "total_slides": total_count,
                "theme": meta_theme,
                "compiler_version": compiler_version,
            })
            new_hashes[sid] = {"hash": composite_hash, "referenced_claims": ref_claims, "slide_index": idx}

            prev = cached_slides.get(sid)
            if prev and prev.get("hash") == composite_hash:
                hits.append(sid)
            else:
                invalidated.append(sid)

        total = max(1, len(ir.get("slides", [])))
        hit_ratio = round(100.0 * len(hits) / total, 1)

        self.state["slides"] = new_hashes
        self.save()

        return {
            "total_slides": len(ir.get("slides", [])),
            "cache_hits": hits,
            "invalidated_slides": invalidated,
            "cache_hit_ratio_pct": hit_ratio,
            "noop_build": len(invalidated) == 0,
            "zero_token": True,
        }
