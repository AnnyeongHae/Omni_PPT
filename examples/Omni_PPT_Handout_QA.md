# Omni_PPT v0.3.0 — DeckIR & Mermaid Native Compilation — Presenter Handout & Q&A Pack

- **Target Audience**: `technical`
- **Core Decision Question**: Champion v0.3.0 엔진을 표준 PPT 자동화 컴파일러로 채택할 것인가?

## Slide-by-Slide Speaker Notes
### Slide 1: DeckIR YAML에서 100% 네이티브 PowerPoint로 직결 컴파일 (`s01_cover`)
- **Type**: `cover`
- **Notes**: 표지: 단일 DeckIR YAML 선언으로 네이티브 표, 차트, Mermaid 플로우를 0-토큰으로 컴파일합니다.

### Slide 2: Mermaid 문법을 편집 가능한 네이티브 도형·커넥터로 자동 컴파일 (`s02_mermaid`)
- **Type**: `process_flow`
- **Notes**: 슬라이드 2: Mermaid flowchart LR 문법을 파싱해 래스터 이미지가 아닌 네이티브 도형과 화살표 커넥터로 생성했습니다.

### Slide 3: Champion 단계별 STE100 성숙도 추이 (v0.3.0 = 83점 달성) (`s03_chart`)
- **Type**: `data_chart`
- **Notes**: 슬라이드 3: DeckIR에서 직접 컴파일된 임베디드 Excel 기반 네이티브 막대 차트입니다.

### Slide 4: 역할별 3-Tier 모델 라우팅으로 LLM 토큰 비용 80% 이상 절감 (`s04_table`)
- **Type**: `comparison`
- **Notes**: 슬라이드 4: 결정론적 작업을 로컬 0-토큰으로 내리고 LLM 호출 상한을 코드로 강제합니다.

### Slide 5: v1.0.0: 멀티턴 편집 캐시 & 20종 회귀 벤치마크로 SOTA 초월 (`s05_cta`)
- **Type**: `cta`
- **Notes**: 슬라이드 5: 다음 단계인 v1.0.0에서는 슬라이드 단위 DAG 증분 캐시와 20종 회귀 벤치마크를 완성합니다.

## Verified Claim Ledger (Q&A Grounding)
| Claim ID | Value | Period | Source | Status |
| :--- | :--- | :--- | :--- | :--- |
| `legacy_cap` | 16.7% | v0.0 | Capability Profiler | verified |
| `v03_cap` | 100% | v0.3.0 | Capability Profiler | verified |
| `ste_v03` | 83점 | 2026-12 | Champion Registry | verified |
