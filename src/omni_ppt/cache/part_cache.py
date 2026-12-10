"""Real Binary OOXML Slide Part Cache with Atomic Commit (v1.3.0)."""

from __future__ import annotations

import hashlib
import json
import zipfile
from pathlib import Path
from typing import Any


class BinaryPartCache:
    """Stores compiled ppt/slides/slideN.xml payloads keyed by composite slide hash and commits atomically."""

    def __init__(self, cache_dir: str | Path) -> None:
        self.dir = Path(cache_dir)
        self.index_path = self.dir / "part_index.json"
        self.index: dict[str, Any] = self._load()

    def _load(self) -> dict[str, Any]:
        if self.index_path.exists():
            return json.loads(self.index_path.read_text(encoding="utf-8"))
        return {"parts": {}}

    def _commit_atomic(self) -> None:
        self.dir.mkdir(parents=True, exist_ok=True)
        tmp = self.index_path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.index, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(self.index_path)

    def sync_from_pptx(self, pptx_path: str | Path, slide_keys: list[str]) -> dict[str, Any]:
        """Compare slide XML parts against cached binaries; report reused vs rebuilt counts and commit atomically."""
        reused: list[str] = []
        rebuilt: list[str] = []
        self.dir.mkdir(parents=True, exist_ok=True)

        with zipfile.ZipFile(pptx_path, "r") as zf:
            for idx, skey in enumerate(slide_keys, start=1):
                part_name = f"ppt/slides/slide{idx}.xml"
                if part_name not in zf.namelist():
                    continue
                xml_bytes = zf.read(part_name)
                b_hash = hashlib.sha256(xml_bytes).hexdigest()[:16]
                prev = self.index["parts"].get(skey)
                if prev and prev.get("bytes_hash") == b_hash:
                    reused.append(skey)
                else:
                    rebuilt.append(skey)
                    part_file = self.dir / f"{skey}_{b_hash}.xml"
                    part_file.write_bytes(xml_bytes)
                    self.index["parts"][skey] = {"bytes_hash": b_hash, "file": part_file.name, "slide_index": idx}

        self._commit_atomic()
        total = max(1, len(slide_keys))
        return {
            "reused_parts": reused,
            "rebuilt_parts": rebuilt,
            "part_reuse_ratio_pct": round(100.0 * len(reused) / total, 1),
            "zero_token": True,
        }
