"""Omni_PPT Unified Free Vector & Image Asset Pool (Iconify, Simple Icons, Pixabay, Unsplash, Wikimedia)."""

from __future__ import annotations

import hashlib
import json
import os
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

USER_AGENT = "Omni_PPT/1.3.0 (+https://github.com/AnnyeongHae/Omni_PPT)"


def _http_get_bytes(url: str, headers: dict[str, str] | None = None, timeout: float = 10.0) -> bytes:
    hdrs = {"User-Agent": USER_AGENT}
    if headers:
        hdrs.update(headers)
    req = urllib.request.Request(url, headers=hdrs)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


class AssetPool:
    """Zero-token local-first Asset Pool with SHA-256 caching and rights/attribution manifest."""

    def __init__(self, pool_dir: str | Path = "asset_pool_cache") -> None:
        self.dir = Path(pool_dir)
        self.manifest_path = self.dir / "rights_manifest.json"
        self.manifest: dict[str, Any] = self._load_manifest()

    def _load_manifest(self) -> dict[str, Any]:
        if self.manifest_path.exists():
            return json.loads(self.manifest_path.read_text(encoding="utf-8"))
        return {"assets": {}}

    def _save_manifest(self) -> None:
        self.dir.mkdir(parents=True, exist_ok=True)
        tmp = self.manifest_path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.manifest, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(self.manifest_path)

    def stats(self) -> dict[str, Any]:
        assets = self.manifest.get("assets", {})
        by_provider: dict[str, int] = {}
        for item in assets.values():
            p = item.get("provider", "unknown")
            by_provider[p] = by_provider.get(p, 0) + 1
        return {"pool_dir": str(self.dir), "total_cached_assets": len(assets), "by_provider": by_provider, "zero_token": True}

    def search_iconify(self, query: str, limit: int = 8) -> list[str]:
        """Search 200,000+ open-source SVG icons via Keyless Iconify REST API."""
        q = urllib.parse.urlencode({"query": query, "limit": limit})
        data = json.loads(_http_get_bytes(f"https://api.iconify.design/search?{q}").decode("utf-8"))
        return list(data.get("icons", []))

    def fetch_iconify_svg(self, icon_id: str) -> dict[str, Any]:
        """Fetch an SVG icon (e.g. 'mdi:shield-check' or 'lucide:layers') and cache locally with rights metadata."""
        if ":" not in icon_id:
            raise ValueError("icon_id must use 'prefix:name' format (e.g. 'lucide:layers').")
        prefix, name = icon_id.split(":", 1)
        key = f"iconify:{prefix}:{name}"
        cached = self.manifest["assets"].get(key)
        if cached and Path(cached["local_path"]).exists():
            return {"cache_hit": True, **cached, "svg_xml": Path(cached["local_path"]).read_text(encoding="utf-8")}

        url = f"https://api.iconify.design/{urllib.parse.quote(prefix)}/{urllib.parse.quote(name)}.svg"
        svg_bytes = _http_get_bytes(url)
        svg_text = svg_bytes.decode("utf-8")

        out_file = self.dir / "icons" / f"{prefix}_{name}.svg"
        out_file.parent.mkdir(parents=True, exist_ok=True)
        out_file.write_text(svg_text, encoding="utf-8")

        entry = {
            "asset_key": key,
            "provider": "iconify",
            "media_type": "svg_vector",
            "source_url": url,
            "local_path": str(out_file),
            "sha256": hashlib.sha256(svg_bytes).hexdigest()[:16],
            "license": f"open-source ({prefix} set, MIT/ISC/Apache)",
            "attribution": f"Iconify ({prefix}:{name})",
        }
        self.manifest["assets"][key] = entry
        self._save_manifest()
        return {"cache_hit": False, **entry, "svg_xml": svg_text}

    def fetch_simple_icon_svg(self, slug: str) -> dict[str, Any]:
        """Fetch a CC0 brand logo SVG from Simple Icons CDN (keyless)."""
        slug_clean = slug.strip().lower()
        key = f"simpleicons:{slug_clean}"
        cached = self.manifest["assets"].get(key)
        if cached and Path(cached["local_path"]).exists():
            return {"cache_hit": True, **cached, "svg_xml": Path(cached["local_path"]).read_text(encoding="utf-8")}

        url = f"https://cdn.simpleicons.org/{urllib.parse.quote(slug_clean)}"
        svg_bytes = _http_get_bytes(url)
        svg_text = svg_bytes.decode("utf-8")

        out_file = self.dir / "logos" / f"{slug_clean}.svg"
        out_file.parent.mkdir(parents=True, exist_ok=True)
        out_file.write_text(svg_text, encoding="utf-8")

        entry = {
            "asset_key": key,
            "provider": "simple_icons",
            "media_type": "svg_logo",
            "source_url": url,
            "local_path": str(out_file),
            "sha256": hashlib.sha256(svg_bytes).hexdigest()[:16],
            "license": "CC0-1.0",
            "attribution": f"Simple Icons ({slug_clean})",
        }
        self.manifest["assets"][key] = entry
        self._save_manifest()
        return {"cache_hit": False, **entry, "svg_xml": svg_text}

    def search_pixabay(self, query: str, image_type: str = "all", per_page: int = 5) -> dict[str, Any]:
        """Search Pixabay photos/illustrations/vectors using PIXABAY_API_KEY env var."""
        api_key = os.environ.get("PIXABAY_API_KEY", "").strip()
        if not api_key:
            return {"configured": False, "provider": "pixabay", "reason": "PIXABAY_API_KEY not set", "hits": []}
        q = urllib.parse.urlencode({"key": api_key, "q": query, "image_type": image_type, "per_page": per_page})
        data = json.loads(_http_get_bytes(f"https://pixabay.com/api/?{q}").decode("utf-8"))
        hits = [
            {
                "id": h["id"],
                "tags": h.get("tags", ""),
                "url": h.get("largeImageURL"),
                "width": h.get("imageWidth"),
                "height": h.get("imageHeight"),
                "license": "Pixabay Content License (Commercial Free)",
                "attribution": f"Pixabay / {h.get('user', 'contributor')}",
            }
            for h in data.get("hits", [])
        ]
        return {"configured": True, "provider": "pixabay", "hits": hits}

    def search_unsplash(self, query: str, orientation: str = "landscape", per_page: int = 5) -> dict[str, Any]:
        """Search Unsplash editorial photography using UNSPLASH_ACCESS_KEY env var."""
        api_key = os.environ.get("UNSPLASH_ACCESS_KEY", "").strip()
        if not api_key:
            return {"configured": False, "provider": "unsplash", "reason": "UNSPLASH_ACCESS_KEY not set", "hits": []}
        q = urllib.parse.urlencode({"query": query, "orientation": orientation, "per_page": per_page})
        data = json.loads(
            _http_get_bytes(
                f"https://api.unsplash.com/search/photos?{q}",
                headers={"Authorization": f"Client-ID {api_key}"},
            ).decode("utf-8")
        )
        hits = [
            {
                "id": h["id"],
                "url": h["urls"].get("regular"),
                "width": h.get("width"),
                "height": h.get("height"),
                "license": "Unsplash License (Commercial Free)",
                "attribution": f"Photo by {h['user']['name']} on Unsplash",
            }
            for h in data.get("results", [])
        ]
        return {"configured": True, "provider": "unsplash", "hits": hits}
