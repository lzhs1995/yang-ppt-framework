# Changelog

All notable changes to `yang-ppt-framework` will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.1.0] - 2026-11-30

### Added
- **Initial Open-Source Release (`v0.1.0`)**: Distilled academic framework diagramming thinking and native PowerPoint "box-and-line" (`一框一线`) engineering workflow from real-world social science / demography research group revision histories using the 6-step `nuwa-skill` methodology.
- **Two-Layer Decoupled Architecture (`SKILL.md`)**:
  - **Layer 1 — Tool-Agnostic Diagramming & Review Thinking**: Epistemological framing, figure-vs-table triage, cross-scale granularity conservation, and method-lane alignment (applicable to text outlines, Mermaid, SVG, Draw.io, and peer review).
  - **Layer 2 — Native PowerPoint Physical Craft**: Monochrome publication rules (`99.1% noFill`, `#FFFFFF` line-masking labels, SimSun + Times New Roman), reverse-scaled typography for A4 layout (`22pt` / `16pt` body, `24pt` section banners, `18pt` embedded captions), negative-coordinate vertical canvas extension, true topological `stCxn`/`endCxn` connectors, and `2×` high-DPI EMF embedding into Word.
- **Cognitive & Empirical Components**:
  - 7 operational disciplines (`怎么用我`), 8 actionable moves (`招式`), 5 mental models (`心智模型`) with cross-domain evidence and failure conditions, 9 rapid heuristics (`启发式`), 4 dispelled misconceptions (`常见误读`), and 3 unresolved structural tensions (`内在张力`).
  - `references/casebook.md`: 14 empirical case cards (`C01`–`C14`, including 42.9% failure/cost/pruning cases) with exact provenance.
  - `references/voice.md`: 11 categorized verbatim and diagram-translation samples (`V01`–`V11`).
  - `references/research/` & `references/sources/corpus-index.md`: Complete 6-track research drafts, sealed holdout benchmark (`holdout.md`), and SHA-256 ledger of 14 primary archive artifacts.
- **Editable Native PPTX Example (`examples/demo_yang_framework.pptx`)**: Zero-bitmap, 100% native OpenXML shapes and topological connectors built and validated via `officecli`.
- **Independent Two-Arm Blind Evaluation (`FIDELITY.md`)**: Achieved **95/100 (Grade A)** in three-agent blind testing (`arm-skill` vs `arm-bare` judged by `blind-judge` with pre-locked scores) and **15/15** zero-warning pass on `quality_check.py`.
