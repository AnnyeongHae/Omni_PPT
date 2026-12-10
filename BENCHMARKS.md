# OmniPPT-Bench Specification

`OmniPPT-Bench` is the quantitative evaluation suite governing every Champion promotion in **Omni_PPT**. It combines **80 points of deterministic, 0-token verification** with **20 points of cost/latency/VLM coherence evaluation**, plus mandatory **100% adversarial mutation recall**.

---

## 1. Test Targets (4 Tracks × 12 Core Scenarios → 20-Deck Suite)

### Track A — Native Synthesis (From-Scratch Generation)
| ID | Target Scenario | Key Assertions |
| :--- | :--- | :--- |
| `A1_exec_brief` | Executive 5-slide brief | Native `a:tbl` + `c:chart`, action titles, source footers, `notesSlides` |
| `A2_senior_accessible` | Senior / non-technical 6-slide guide | Font `>=14pt`, `<=12` textboxes/slide, 0 forbidden jargon, 0 AI slop |
| `A3_tech_arch` | Technical architecture 6-slide deck | Native Mermaid flow (`p:sp` + `p:cxnSp`), multi-run rich text |

### Track B — Template Induction & Surgical Manipulation
| ID | Target Scenario | Key Assertions |
| :--- | :--- | :--- |
| `B1_master_preserve` | Corporate `.potx` injection | Slide masters, theme colors, animations 100% preserved |
| `B2_surgical_chart_sync` | Embedded chart data refresh | Chart visual style intact; `c:v` & embedded `.xlsx` updated via XPath |
| `B3_multiturn_patch` | DECKBench-style 3-turn edit | Non-target slides bit-identical (hash preserved); cache hit `>=90%` |

### Track C — CJK Typography & Evidence Stress
| ID | Target Scenario | Key Assertions |
| :--- | :--- | :--- |
| `C1_cjk_typography` | Mixed Korean/English dense text | 100% `a:ea` declaration; 0 font fallbacks in Windows PowerPoint COM PDF |
| `C2_fact_lock_math` | CSV/JSON → Claim Ledger binding | 0-token arithmetic match 100%; cross-slide contradiction count `== 0` |
| `C3_aspect_media` | Ultra-wide & portrait screenshots | Aspect ratio distortion `<=3%`; resolution `>=100 DPI` |

### Track D — Adversarial Mutation Suite (Negative Fixtures, Recall = 100% Mandatory)
| ID | Injected Defect | Required Gate Outcome |
| :--- | :--- | :--- |
| `D1_clipped_footer` | Textbox placed beyond 540pt canvas | **FAIL** with `OBJECT_OUTSIDE_SLIDE` |
| `D2_jargon_and_slop` | `.py`, `API`, AI clichés, `10pt` font in `senior` profile | **FAIL** with `FORBIDDEN_JARGON` + `AI_SLOP` + `FONT_TOO_SMALL` |
| `D3_missing_cjk_ea_font` | Hangul run without `a:ea` typeface | **FAIL** with `MISSING_CJK_EA_FONT` |

---

## 2. Quantitative Scoring Rubric (`OmniPPT-Score`: 100 Points)

| Category | Max Points | Token Cost | Measurement Method |
| :--- | :---: | :---: | :--- |
| **1. Package & OOXML Integrity (L1)** | 15 | **0 tokens** | ZIP validity, XML syntax, `[Content_Types].xml`, `.rels` target resolution |
| **2. Geometry & Render Fidelity (L2–L3)** | 25 | **0 tokens** | Slide boundary clipping, text IoU (`<=0.05`), CJK `a:ea` coverage, COM PDF text/font check |
| **3. Native Editability (Object Model)** | 20 | **0 tokens** | Native `a:tbl`, `c:chart`, `notesSlides`, non-blank layouts, multi-run rich text |
| **4. Evidence & Audience Compliance** | 20 | **0 tokens** | Audience font/density limits, forbidden jargon, Anti-Slop, Claim Ledger math |
| **5. Cost, Latency & VLM Coherence (L4)** | 20 | Bounded | Zero-token gate ratio (`>=80%`), L1–L3 latency (`<10s`), cache hit rate, PPTEval rubric |
| **Total** | **100** | **>=80% 0-Token** | Deterministic JSON report per build |

---

## 3. Champion Promotion Gate

A candidate version is promoted in `harness/champion_registry.json` **only if all conditions pass**:
1. `OmniPPT-Score >= active_champion + 5` (or milestone target met).
2. `Regressions == 0` across all previously passing tracks.
3. `Mutation_Recall == 100.0%` on Track D.
4. `L1–L3 Execution Latency < 10.0s` per 10-slide deck with **0 LLM tokens**.
