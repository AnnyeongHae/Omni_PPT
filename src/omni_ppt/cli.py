"""Omni_PPT CLI entrypoint (Zero-Token First)."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from omni_ppt.bench.full_suite import run_full_20_suite
from omni_ppt.bench.runner import run_mutation_suite
from omni_ppt.gates.capability_profiler import profile_capabilities
from omni_ppt.gates.zero_token_gate import evaluate_pptx
from omni_ppt.media.asset_pool import AssetPool
from omni_ppt.ooxml.ir_compiler import compile_deck_ir
from omni_ppt.ooxml.native_showcase_builder import build_showcase_deck
from omni_ppt.ooxml.omni_export import export_handout_and_qa
from omni_ppt.ooxml.surgical_patcher import surgical_patch_pptx
from omni_ppt.ooxml.template_induction import induce_template_manifest


def _find_registry() -> Path:
    here = Path(__file__).resolve()
    for parent in [here.parent.parent.parent, Path.cwd()]:
        cand = parent / "harness" / "champion_registry.json"
        if cand.exists():
            return cand
    return Path.cwd() / "harness" / "champion_registry.json"


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="omni-ppt", description="Omni_PPT Zero-Token Automation & Verification CLI")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_verify = sub.add_parser("verify", help="Run L1-L3 Zero-Token Verification Gate on a .pptx file")
    p_verify.add_argument("pptx", help="Path to target .pptx file")
    p_verify.add_argument("--audience", default="executive", choices=["senior", "executive", "technical"])

    p_prof = sub.add_parser("profile", help="Quantify 12-dimension native PowerPoint capability utilization (%)")
    p_prof.add_argument("pptx", help="Path to target .pptx file")

    p_show = sub.add_parser("showcase", help="Generate the 6-slide Native Capabilities Showcase .pptx (0-token)")
    p_show.add_argument("--out", default="examples/Omni_PPT_v0.2.0_Capabilities_Showcase.pptx")

    p_patch = sub.add_parser("patch", help="Surgically patch text or a:ea font inside an existing .pptx (0-token)")
    p_patch.add_argument("input_pptx")
    p_patch.add_argument("output_pptx")
    p_patch.add_argument("--ea-font", default=None)

    p_compile = sub.add_parser("compile", help="Compile a DeckIR v1 YAML/JSON file into native .pptx (0-token)")
    p_compile.add_argument("ir_yaml")
    p_compile.add_argument("--out", default="examples/Omni_PPT_v0.3.0_DeckIR_Compiled.pptx")

    p_induce = sub.add_parser("induce", help="Induce PPTAgent-style TemplateManifest JSON from an existing .pptx")
    p_induce.add_argument("pptx")

    p_exp = sub.add_parser("export-notes", help="Export grounded Presenter Handout & Q&A Markdown from DeckIR")
    p_exp.add_argument("ir_yaml")
    p_exp.add_argument("--out", default="examples/Omni_PPT_Handout_QA.md")

    p_ficon = sub.add_parser("fetch-icon", help="Fetch a free SVG icon from Iconify (e.g. mdi:shield-check) into Asset Pool")
    p_ficon.add_argument("icon_id")
    p_ficon.add_argument("--pool", default="asset_pool_cache")

    p_sicon = sub.add_parser("search-icons", help="Search 200,000+ free SVG icons via Iconify API (0-token)")
    p_sicon.add_argument("query")
    p_sicon.add_argument("--limit", type=int, default=8)

    sub.add_parser("bench", help="Run OmniPPT-Bench Zero-Token Mutation & Baseline Suite")
    sub.add_parser("bench-full", help="Run OmniPPT-Bench v1.0.0 Full 20-Scenario Regression Suite (0-token)")
    sub.add_parser("champion", help="Show active Champion version and STE100 promotion roadmap")

    args = parser.parse_args(argv)

    if args.cmd == "verify":
        report = evaluate_pptx(args.pptx, audience=args.audience)
        print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
        return 0 if report.passed else 1

    if args.cmd == "profile":
        print(json.dumps(profile_capabilities(args.pptx), ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "showcase":
        print(json.dumps(build_showcase_deck(args.out), ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "patch":
        res = surgical_patch_pptx(args.input_pptx, args.output_pptx, enforce_ea_font=args.ea_font)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "compile":
        res = compile_deck_ir(args.ir_yaml, args.out)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "induce":
        res = induce_template_manifest(args.pptx)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "export-notes":
        res = export_handout_and_qa(args.ir_yaml, args.out)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "fetch-icon":
        pool = AssetPool(args.pool)
        res = pool.fetch_iconify_svg(args.icon_id)
        out = {k: v for k, v in res.items() if k != "svg_xml"}
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "search-icons":
        pool = AssetPool()
        print(json.dumps({"query": args.query, "icons": pool.search_iconify(args.query, args.limit)}, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "bench":
        res = run_mutation_suite()
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["all_assertions_ok"] else 1

    if args.cmd == "bench-full":
        res = run_full_20_suite()
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["all_passed"] else 1

    if args.cmd == "champion":
        reg = _find_registry()
        print(reg.read_text(encoding="utf-8"))
        return 0

    return 1


if __name__ == "__main__":
    sys.exit(main())
