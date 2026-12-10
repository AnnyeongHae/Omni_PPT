# Omni_PPT

> **Zero-Token First, SOTA-Targeting PowerPoint Automation, Surgical OOXML Manipulation & Verification Engine**
>
> *From brittle HTML-to-box scripts to a deterministic, template-preserving, fact-locked Presentation Operating System.*

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](pyproject.toml)
[![Champion](https://img.shields.io/badge/Champion-v2.0.0%20(Visual%20Craft%20OS)-emerald.svg)](harness/champion_registry.json)
[![OmniPPT-Bench](https://img.shields.io/badge/OmniPPT--Bench-20%2F20%20PASS%20(0--Token)-brightgreen.svg)](BENCHMARKS.md)
[![Native Capability](https://img.shields.io/badge/Native%20OOXML%20Coverage-100%25%20(12%2F12)-blue.svg)](examples/Omni_PPT_v0.2.0_Capabilities_Showcase.pptx)
[![Zero-Token Gate](https://img.shields.io/badge/Zero--Token%20Gate-100%25%20Mutation%20Recall-success.svg)](BENCHMARKS.md)

---

## Why Omni_PPT?

Most AI slide generators optimize for a single screenshot and fail in real enterprise or editorial workflows:
- **Flattened Objects**: Blank slides filled with raw rectangles and single-run textboxes — no native tables (`a:tbl`), native charts (`c:chart`), connectors, slide masters, or speaker notes.
- **Zero Manipulation**: Re-generating an entire deck on every minor edit breaks corporate `.potx` themes and wastes tokens.
- **Silent Rendering Loss**: Textboxes overflow outside the 540pt canvas or lose East Asian (`a:ea`) fonts in PowerPoint PDF export while scripts still exit `0`.
- **Unverified Numbers & AI Slop**: Hardcoded KPIs drift from source data and verbose AI clichés degrade readability.

**Omni_PPT** is engineered to surpass both academic SOTA (*PPTAgent*, *AutoPresent*, *SlideGen*, *DECKBench*, *PresentAgent-2*) and industry runtimes by enforcing three architectural laws:
1. **Zero-Token First**: Package integrity, `.rels` validation, geometry/IoU clipping, CJK `a:ea` font checks, audience/AI-slop linting, math verification, and surgical OOXML patching run deterministically in local Python at **0 LLM tokens**.
2. **Dual-Track Synthesis & Surgical Manipulation**: Canonical `DeckIR` for native compilation + PPTAgent-style Template Induction & XPath surgical patching for existing `.pptx`/`.potx` decks.
3. **Champion-Driven Evolution (STE100)**: Every version promotion requires measurable gains on `OmniPPT-Bench`, zero regressions, and 100% adversarial mutation recall.

---

## Target Architecture

```mermaid
flowchart TD
    IN["Inputs: Docs / Data / Prompt / Existing .pptx or .potx"] --> ROUTER{"Task Router"}

    ROUTER -->|"Track 1: From-Scratch"| IR["Canonical DeckIR (YAML/JSON)\nSCQA + Audience Profile + Fact-Locked Claims"]
    ROUTER -->|"Track 2: Template / Multi-Turn Edit"| IND["Template Induction Engine\nSlide Functional Types + Slot Schema + Theme Tokens"]

    IR --> PLAN["3-Tier Model Router\nTier 1 Architect (<=1x/deck) | Tier 2 Copy (<=1x/slide) | Tier 3 Local (0-Token)"]
    IND --> PLAN

    PLAN --> COMP["Native OOXML Compiler\nMaster/Layout + a:tbl + c:chart + mermaid2pptx + svg2ooxml + a:ea CJK"]
    PLAN --> PATCH["Surgical OOXML Patcher\nlxml/XPath + .rels Integrity + Master Preservation"]

    COMP --> CACHE["Slide-Level DAG Cache"]
    PATCH --> CACHE

    CACHE --> GATE["4-Layer Verification Gate (0-Token First)\nL1 Package/.rels -> L2 Geometry/IoU -> L3 CJK/COM PDF -> L4 High-Res VLM Rubric"]
    GATE -->|"Fail"| REPAIR["Targeted Slide Repair (Max 2 Strikes)"]
    REPAIR --> CACHE
    GATE -->|"Pass"| OUT["Editable .pptx + Verified .pdf + Audit JSON"]
```

---

## Champion Evolution Roadmap (STE100)

Full benchmark specification is in [BENCHMARKS.md](BENCHMARKS.md) and active champion state is tracked in [harness/champion_registry.json](harness/champion_registry.json).

| Champion Version | Stage | STE100 Target | Key Capabilities |
| :--- | :--- | :---: | :--- |
| **`v0.1.0`** | Bootstrap | **26 / 100** | Standalone repo, `agent-harness` governance, L1–L3 Zero-Token Gate, Adversarial Mutation Bench (100% recall) |
| **`v0.2.0`** | Phase 1 — Gate & Surgical Core | **52 / 100** | 12-Dim Capability Profiler (16.7% → 100.0%), Windows COM PDF verifier, XPath surgical OOXML patcher, Claim Ledger |
| **`v0.3.0`** | Phase 2 — Native & Induction | **83 / 100** | Canonical `DeckIR v1` YAML compiler, Mermaid-to-DrawingML (`p:cxnSp`), PPTAgent-style Template Induction, 3-Tier Cost-Bounded Model Router |
| **`v1.0.0`** | Phase 3 — Core PPT OS Complete | **97 / 100** *(hist.)* | Multi-turn Action API, Slide DAG cache, Omni-Export, 20-scenario 0-Token `OmniPPT-Bench` |
| **`v1.1.0`** | Visual Craft 1 — Astra Fixes & Editorial | **S=80/80 Exec** | Atomic Chart↔XLSX sync (`999 vs 18` caught), PDF legend overlap gate (`0 overlaps`), Action/DAG hardening, `DeckStyleLock` image ledger, `editorial_split` |
| **`v1.2.0`** | Visual Craft 2 — Cutout & Full-Bleed | **0% Stretch, 15.8:1** | Local 0-Token Cutout (`rembg`/NumPy fallback) + padded autocrop + 3-bg halo audit, Full-Bleed + native `a:gradFill` scrim, `device_mockup` |
| **`v1.3.0`** | Visual Craft 3 — SVG Vector & Templates | **100% Native Vector** | `svg2ooxml` (`a:custGeom` + `a:schemeClr`), 12-col `bento_grid`, corporate template byte-hash preservation, real binary part cache |
| **`v2.0.0`** *(Active)* | Visual Craft 4 — Full OS & VLM Gate | **S=80/80 + VLM Go/No-Go** | **Live Keyless Iconify (200k+ SVG) -> `a:custGeom` Bento, 2-Stage Cost-Bounded VLM Critic (`S=80, V=40 -> No-Go`), 3-turn cumulative edit proof, immutable promotion evidence bundle** |

---

## Quick Start

```bash
# Install in editable mode
pip install -e ".[dev]"

# 1. Inspect active Champion version & promotion policy (0 tokens)
omni-ppt champion

# 2. Run Zero-Token Adversarial Mutation Benchmark (0 tokens)
omni-ppt bench

# 3. Verify any .pptx against L1-L3 Zero-Token Gate (0 tokens)
omni-ppt verify path/to/deck.pptx --audience senior

# 4. Search & fetch 200,000+ free SVG icons into local Asset Pool (keyless, 0 tokens)
omni-ppt search-icons analytics
omni-ppt fetch-icon mdi:shield-check

# 5. Run unit test suite
pytest
```

---

## Repository Structure

```text
Omni_PPT/
├── harness/
│   └── champion_registry.json      # Champion SSOT & promotion gates
├── src/omni_ppt/
│   ├── cli.py                      # Unified CLI (verify / bench / champion)
│   ├── gates/zero_token_gate.py    # L1 Integrity + L2 Geometry/IoU + L3 CJK/Audience/Editability
│   ├── bench/runner.py             # OmniPPT-Bench synthetic & mutation runner
│   ├── ir/                         # Canonical DeckIR (Phase 2)
│   ├── ooxml/                      # Native compiler & surgical XPath patcher (Phase 1-2)
│   └── legacy/                     # v0.0 baseline reference scripts
├── tests/                          # Automated pytest verification
├── BENCHMARKS.md                   # OmniPPT-Bench 4-Track & 100-Point scoring spec
└── LICENSE                         # MIT
```
