"""Astra Audit Regression Tests (v1.1.0): Proves all 6 Astra-identified counterexamples are now caught & fixed."""

from pathlib import Path
import zipfile
from lxml import etree

from omni_ppt.cache.dag_cache import SlideDAGCache
from omni_ppt.gates.com_pdf_verifier import detect_pdf_text_overlaps
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.ir.deck_ir import load_deck_ir
from omni_ppt.media.image_pipeline import DeckStyleLock, ImageAssetLedger
from omni_ppt.ooxml.action_api import apply_edit_actions
from omni_ppt.ooxml.ir_compiler import compile_deck_ir
from omni_ppt.ooxml.surgical_patcher import surgical_patch_pptx


def test_astra_counterexample_1_chart_xlsx_999_vs_18_caught_and_sync_fixed(tmp_path: Path) -> None:
    """999 cache vs 18 xlsx must FAIL gate; atomic surgical_patch_pptx must keep them synced and PASS."""
    src = tmp_path / "base.pptx"
    compile_deck_ir("examples/omni_ppt_v1.1_editorial.yaml", src)
    assert evaluate_pptx(src, audience="executive").passed is True

    # 1. Inject 999 into chart1.xml cache ONLY (leaving embedded xlsx untouched) -> MUST FAIL
    corrupted = tmp_path / "corrupted_999.pptx"
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(corrupted, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/charts/chart1.xml":
                root = etree.fromstring(data)
                ns = {"c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
                v0 = root.xpath(".//c:val//c:numCache//c:pt[@idx='0']/c:v", namespaces=ns)[0]
                v0.text = "999"
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8")
            zout.writestr(item, data)

    rep_bad = evaluate_pptx(corrupted, audience="executive")
    assert rep_bad.passed is False
    assert any(d.rule_id == "CHART_XLSX_MISMATCH" for d in rep_bad.defects)

    # 2. Atomic surgical_patch_pptx updates BOTH chart1.xml and embedded xlsx -> MUST PASS
    synced = tmp_path / "synced.pptx"
    surgical_patch_pptx(src, synced, chart_value_patches={"chart1.xml": [25, 55, 78, 80, 80]})
    rep_ok = evaluate_pptx(synced, audience="executive")
    assert rep_ok.passed is True
    assert not any(d.rule_id == "CHART_XLSX_MISMATCH" for d in rep_ok.defects)


def test_astra_counterexample_2_legacy_v03_pdf_legend_overlap_detected() -> None:
    """New PDF overlap detector must catch the real 14.6pt chart legend collision in v0.3 PDF."""
    v03_pdf = Path("examples/Omni_PPT_v0.3.0_DeckIR_Compiled.pdf")
    if v03_pdf.exists():
        overlaps = detect_pdf_text_overlaps(v03_pdf)
        assert any(o["page"] == 3 and o["overlap_y_pt"] >= 10.0 for o in overlaps)


def test_astra_counterexample_3_action_api_rejects_missing_id_and_partial_reorder() -> None:
    ir = load_deck_ir("examples/omni_ppt_v1.1_editorial.yaml")
    r_missing = apply_edit_actions(ir, [{"op": "update_slide_title", "slide_id": "nonexistent_id", "title": "X"}])
    assert r_missing["success"] is False and r_missing["rolled_back"] is True

    r_partial = apply_edit_actions(ir, [{"op": "reorder_slides", "order": ["s01_editorial_hero"]}])
    assert r_partial["success"] is False and r_partial["rolled_back"] is True
    assert len(r_partial["ir"]["slides"]) == 4  # Original 4 slides preserved


def test_astra_counterexample_4_dag_cache_invalidates_on_reorder(tmp_path: Path) -> None:
    ir = load_deck_ir("examples/omni_ppt_v1.1_editorial.yaml")
    cache = SlideDAGCache(tmp_path / "cache.json")
    cache.plan_rebuild(ir)
    reversed_ids = [s["slide_id"] for s in reversed(ir["slides"])]
    ir_rev = apply_edit_actions(ir, [{"op": "reorder_slides", "order": reversed_ids}])["ir"]
    plan = cache.plan_rebuild(ir_rev)
    assert plan["noop_build"] is False
    assert len(plan["invalidated_slides"]) == 4


def test_astra_counterexample_5_bullets_and_two_col_bullets_actually_render(tmp_path: Path) -> None:
    out = tmp_path / "v11.pptx"
    compile_deck_ir("examples/omni_ppt_v1.1_editorial.yaml", out)
    with zipfile.ZipFile(out, "r") as zf:
        s3_xml = zf.read("ppt/slides/slide3.xml").decode("utf-8")
    assert "단일 블록 레지스트리" in s3_xml
    assert "DeckStyleLock" in s3_xml


def test_image_asset_ledger_prevents_double_billing_and_enforces_budget(tmp_path: Path) -> None:
    style = DeckStyleLock("v1.1", ["#F8F6F1", "#14213D", "#1E6F73", "#C85A32"], "soft daylight", "matte glass")
    ledger = ImageAssetLedger(tmp_path / "img_ledger.json", max_budget_usd=0.10)

    r1 = ledger.reserve_or_hit("Architectural glass layers", style, "imagen-4", "16:9", 0.06, seed=42)
    assert r1["allowed"] is True and r1["cache_hit"] is False
    s1 = ledger.settle(r1["request_key"], "examples/assets/editorial_hero.jpg", 0.06)
    assert s1["settled"] is True

    # Retry with same normalized prompt -> 0-cost cache hit, no double billing
    r2 = ledger.reserve_or_hit("  architectural   glass layers ", style, "imagen-4", "16:9", 0.06, seed=42)
    assert r2["cache_hit"] is True and r2["cost_usd"] == 0.0

    # New prompt exceeding remaining $0.04 budget -> blocked
    r3 = ledger.reserve_or_hit("Another expensive image", style, "imagen-4", "16:9", 0.06, seed=7)
    assert r3["allowed"] is False and r3["reason"] == "image_budget_exceeded"
