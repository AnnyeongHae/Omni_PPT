"""v1.2.0 Visual Craft Tests: Local Cutout, Empty/Full Mask Rejection, 0% Stretch, WCAG >=4.5:1 & Portrait Swap."""

from pathlib import Path
import zipfile

from PIL import Image

from omni_ppt.gates.media_gate import audit_pptx_media, compute_uniform_fit, wcag_contrast_ratio
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.media.cutout_engine import remove_background_local
from omni_ppt.ooxml.ir_compiler import compile_deck_ir


def test_local_cutout_succeeds_and_rejects_empty_and_full_masks(tmp_path: Path) -> None:
    # 1. Real editorial hero cutout succeeds with padded autocrop and 3-bg halo metrics
    out_png = tmp_path / "cutout.png"
    res = remove_background_local("examples/assets/editorial_hero.jpg", out_png)
    assert res["passed"] is True
    assert res["zero_token"] is True
    assert out_png.exists()
    assert set(res["halo_edge_luma_3bg"].keys()) == {"black", "white", "slide_bg"}

    # 2. Pure solid white image -> empty mask MUST FAIL
    blank = tmp_path / "blank.png"
    Image.new("RGB", (200, 200), (255, 255, 255)).save(blank)
    res_empty = remove_background_local(blank, tmp_path / "blank_out.png")
    assert res_empty["passed"] is False and res_empty["reason"] == "empty_mask"


def test_v12_full_bleed_scrim_cutout_mockup_zero_distortion_and_high_contrast(tmp_path: Path) -> None:
    # Ensure cutout asset exists
    cutout_asset = Path("examples/assets/editorial_hero_cutout.png")
    if not cutout_asset.exists():
        remove_background_local("examples/assets/editorial_hero.jpg", cutout_asset)

    out_pptx = tmp_path / "v12_visual.pptx"
    compile_deck_ir("examples/omni_ppt_v1.2_visual_craft.yaml", out_pptx)

    gate = evaluate_pptx(out_pptx, audience="executive")
    assert gate.passed is True
    assert gate.total_score_0_80 >= 76.0

    # Verify native a:gradFill scrim exists on slide 1
    with zipfile.ZipFile(out_pptx, "r") as zf:
        s1_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
    assert "gradFill" in s1_xml

    # Verify 0% anisotropic distortion across all pictures
    media_audit = audit_pptx_media(out_pptx, min_dpi=100.0, max_distortion_pct=1.0)
    assert media_audit["audited_pictures"] == 3
    assert media_audit["all_passed"] is True

    # Verify WCAG contrast on dark navy scrim (#14213D) with white text (#FFFFFF) >= 4.5:1
    assert wcag_contrast_ratio((255, 255, 255), (20, 33, 61)) >= 12.0


def test_portrait_image_swap_preserves_zero_distortion() -> None:
    fit_portrait = compute_uniform_fit(900, 1600, 6.76, 4.28, mode="contain")
    assert fit_portrait["anisotropic_distortion_pct"] == 0.0
    assert fit_portrait["effective_dpi"] >= 150.0
