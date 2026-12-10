"""Media Asset Pipeline: DeckStyleLock, Request-Key Dedup Cache & Cost Ledger (v1.1.0)."""

from __future__ import annotations

import hashlib
import json
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any


@dataclass(frozen=True)
class DeckStyleLock:
    style_version: str
    palette_hex: list[str]
    lighting: str
    texture: str
    negative_prompt: str = "no text, no letters, no numbers, no watermark, no logos"

    def style_hash(self) -> str:
        raw = json.dumps(asdict(self), sort_keys=True, ensure_ascii=False).encode("utf-8")
        return hashlib.sha256(raw).hexdigest()[:12]


class ImageAssetLedger:
    """Prevents duplicate generation billing and enforces per-deck cost & rights governance (0 tokens)."""

    def __init__(self, ledger_path: str | Path, max_budget_usd: float = 1.0) -> None:
        self.path = Path(ledger_path)
        self.max_budget_usd = max_budget_usd
        self.data: dict[str, Any] = self._load()

    def _load(self) -> dict[str, Any]:
        if self.path.exists():
            return json.loads(self.path.read_text(encoding="utf-8"))
        return {"total_spent_usd": 0.0, "entries": {}}

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.path.write_text(json.dumps(self.data, ensure_ascii=False, indent=2), encoding="utf-8")

    def make_request_key(self, prompt: str, style: DeckStyleLock, model: str, size: str, seed: int | None = None) -> str:
        norm = " ".join(prompt.strip().lower().split())
        payload = {"prompt": norm, "style": style.style_hash(), "model": model, "size": size, "seed": seed}
        return hashlib.sha256(json.dumps(payload, sort_keys=True).encode("utf-8")).hexdigest()[:16]

    def reserve_or_hit(
        self,
        prompt: str,
        style: DeckStyleLock,
        model: str,
        size: str,
        est_cost_usd: float,
        seed: int | None = None,
    ) -> dict[str, Any]:
        req_key = self.make_request_key(prompt, style, model, size, seed)
        if req_key in self.data["entries"]:
            entry = self.data["entries"][req_key]
            return {"cache_hit": True, "request_key": req_key, "asset_path": entry["asset_path"], "cost_usd": 0.0}

        if self.data["total_spent_usd"] + est_cost_usd > self.max_budget_usd:
            return {"cache_hit": False, "allowed": False, "reason": "image_budget_exceeded", "request_key": req_key}

        return {"cache_hit": False, "allowed": True, "request_key": req_key, "reserved_usd": est_cost_usd}

    def settle(
        self,
        request_key: str,
        asset_path: str,
        actual_cost_usd: float,
        rights_status: str = "approved_generated",
    ) -> dict[str, Any]:
        if request_key in self.data["entries"]:
            return {"settled": False, "reason": "already_settled_no_double_billing", "request_key": request_key}
        self.data["total_spent_usd"] = round(self.data["total_spent_usd"] + actual_cost_usd, 4)
        self.data["entries"][request_key] = {
            "asset_path": asset_path,
            "cost_usd": actual_cost_usd,
            "rights_status": rights_status,
        }
        self.save()
        return {"settled": True, "request_key": request_key, "total_spent_usd": self.data["total_spent_usd"]}
