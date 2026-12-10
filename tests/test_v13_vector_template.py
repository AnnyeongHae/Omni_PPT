"""v1.3.0 Tests: SVG->a:custGeom, Theme Swap vs Brand Lock, Corporate Template Uncompressed Hash & Binary Part Cache."""

from pathlib import Path
import zipfile

import pytest
from pptx import Presentation

from omni_ppt.cache.part_cache import BinaryPartCache
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.ooxml.bento_layout import measure_cjk_text_height_pt
from omni_ppt.ooxml.ir_compiler import compile_deck_ir
from omni_ppt.ooxml.svg2ooxml import add_svg_as_native_drawingml
from omni_ppt.ooxml.template_injector import inject_into_corporate_template, swap_theme_accent


def test_svg2ooxml_native_custgeom_theme_vs_brand_and_filter_rejection(tmp_path: Path) -> None:
    out_pptx = tmp_path / "bento.pptx"
    compile_deck_ir("examples/omni_ppt_v1.3_vector_bento.yaml", out_pptx)

    gate = evaluate_pptx(out_pptx, audience="executive")
    assert gate.passed is True

    with zipfile.ZipFile(out_pptx, "r") as zf:
        s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
    assert "custGeom" in s1 and "pathLst" in s1
    assert 'schemeClr val="accent1"' in s1
    assert 'srgbClr val="C85A32"' in s1  # brand-locked icon preserved

    # Swap theme accent1 -> verify theme1.xml changes while brand-locked icon RGB stays untouched
    swapped = tmp_path / "bento_theme2.pptx"
    swap_theme_accent(out_pptx, swapped, "00AA55")
    with zipfile.ZipFile(swapped, "r") as zf:
        t1 = zf.read("ppt/theme/theme1.xml").decode("utf-8")
        s1_after = zf.read("ppt/slides/slide1.xml").decode("utf-8")
    assert 'srgbClr val="00AA55"' in t1
    assert 'srgbClr val="C85A32"' in s1_after

    # Unsupported <filter> on require_vector=True MUST raise
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    bad_svg = '<svg viewBox="0 0 24 24"><filter id="f"/><path d="M0 0 L10 10 Z"/></svg>'
    with pytest.raises(ValueError, match="unsupported tag"):
        add_svg_as_native_drawingml(sl, bad_svg, 1, 1, 1, 1, require_vector=True)


def test_corporate_template_injection_preserves_all_non_target_uncompressed_bytes(tmp_path: Path) -> None:
    tpl = tmp_path / "corp_template.pptx"
    compile_deck_ir("examples/omni_ppt_v1.1_editorial.yaml", tpl)

    injected = tmp_path / "corp_injected.pptx"
    res = inject_into_corporate_template(tpl, injected, {1: {"데이터 무결성": "기업 템플릿 무손실"}})
    assert res["replaced_text_nodes"] >= 1
    assert res["non_target_preserved"] is True
    assert res["non_target_mutations"] == []
    assert evaluate_pptx(injected, audience="executive").passed is True


def test_binary_part_cache_and_cjk_metrics(tmp_path: Path) -> None:
    p1 = tmp_path / "d1.pptx"
    compile_deck_ir("examples/omni_ppt_v1.1_editorial.yaml", p1)

    cache = BinaryPartCache(tmp_path / "part_cache")
    r1 = cache.sync_from_pptx(p1, ["s1", "s2", "s3", "s4"])
    assert r1["part_reuse_ratio_pct"] == 0.0

    # Inject slide 1 only -> slides 2, 3, 4 must hit binary cache (75% reuse)
    p2 = tmp_path / "d2.pptx"
    inject_into_corporate_template(p1, p2, {1: {"에디토리얼": "업데이트됨"}})
    r2 = cache.sync_from_pptx(p2, ["s1", "s2", "s3", "s4"])
    assert r2["part_reuse_ratio_pct"] == 75.0
    assert r2["rebuilt_parts"] == ["s1"]

    m = measure_cjk_text_height_pt("한글과 English가 섞인 긴 문장의 줄바꿈 높이를 실측합니다.", 13.0, 2.5)
    assert m["lines"] >= 2 and m["height_pt"] > 20.0
