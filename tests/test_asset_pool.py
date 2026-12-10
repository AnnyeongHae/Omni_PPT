"""Tests for Omni_PPT Unified Asset Pool (local cache hit, rights manifest, env-gated stock adapters, svg2ooxml bridge)."""

from pathlib import Path

from pptx import Presentation

from omni_ppt.media.asset_pool import AssetPool
from omni_ppt.ooxml.svg2ooxml import add_svg_as_native_drawingml


def test_asset_pool_local_cache_and_svg2ooxml_bridge(tmp_path: Path) -> None:
    pool = AssetPool(tmp_path / "pool")
    # Seed a cached icon to test deterministic offline cache-hit + svg2ooxml compilation
    svg_file = tmp_path / "pool" / "icons" / "mdi_shield-check.svg"
    svg_file.parent.mkdir(parents=True, exist_ok=True)
    svg_xml = '<svg viewBox="0 0 24 24"><path d="M12 2 L20 5 V11 L12 22 L4 11 V5 Z"/></svg>'
    svg_file.write_text(svg_xml, encoding="utf-8")
    pool.manifest["assets"]["iconify:mdi:shield-check"] = {
        "asset_key": "iconify:mdi:shield-check",
        "provider": "iconify",
        "media_type": "svg_vector",
        "source_url": "https://api.iconify.design/mdi/shield-check.svg",
        "local_path": str(svg_file),
        "sha256": "deadbeef12345678",
        "license": "Apache-2.0",
        "attribution": "Iconify (mdi:shield-check)",
    }
    pool._save_manifest()

    res = pool.fetch_iconify_svg("mdi:shield-check")
    assert res["cache_hit"] is True
    assert res["license"] == "Apache-2.0"

    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    comp = add_svg_as_native_drawingml(sl, res["svg_xml"], 1.0, 1.0, 0.5, 0.5, color_mode="theme")
    assert comp["compiled"] is True and comp["editability"] == "native_shape_path"


def test_asset_pool_stock_adapters_graceful_without_api_keys(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.delenv("PIXABAY_API_KEY", raising=False)
    monkeypatch.delenv("UNSPLASH_ACCESS_KEY", raising=False)
    pool = AssetPool(tmp_path / "pool")
    assert pool.search_pixabay("architecture")["configured"] is False
    assert pool.search_unsplash("architecture")["configured"] is False
    assert pool.stats()["zero_token"] is True
