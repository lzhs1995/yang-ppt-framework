# Changelog

All notable changes to `yang-ppt-framework` will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [0.2.0-draft] - 2026-12-01

### Added
- **Multi-Project, Multi-Genre Corpus Distillation (`25` non-holdout projects, `82` deduplicated diagram evolution chains)**: Expanded empirical coverage from `1` major grant project (`[P18]`) to `25` non-holdout projects (`[P01]`–`[P07]`, `[P09]`–`[P18]`, `[P20]`–`[P21]`, `[P24]`–`[P28]`, `[P30]`), spanning `53` `.pptx` files (`783` slides, `29,992` native shapes `p:sp`, `8,287` native connectors `p:cxnSp`) and paired manuscripts.
- **Step-1 Genre & Topology Dispatcher (`第一步：文体与图类分流器`) in `SKILL.md`**: Routes tasks before setting box budgets, aspect ratios, colors, font sizes, and method lanes across mutually-exclusive `82` chains: (1) journal article mechanism & theory review figures (`G1`, `n=5` core chains / `n=16` total), (2) academic monograph 4-tier book systems (`G3a+G3b`, `n=29` core chains; `36` items including `[P05]` early/split drafts), (3) grant/report frameworks (`G4a+G4b+G4c`, `n=23` chains / `n=21` across 4 core sub-tiers), and (4) English Coleman's boat (`G2`, `n=1`, low sample), special sociological topologies (`G5`, `n=7`: intergenerational/cumulative axes `n=2`, lifecycle rings `n=1`, 5-generation kinship grid `n=1`, classic book trees `n=3`), plus livelihood & presentation frameworks (`G6`, `n=6`).
- **Anti-Overbuilding Discipline & Pre-Delivery 8-Point Quantitative Checklist**: Grounded in slide `批注（推定）` and manuscript pairings (`[P06/F07/S1]` → `[P06/F05/S2]` removing unsupported multi-actor blocks, `[P20/F02/S2]` → `[P20/F02/S3]` stripping awkward macro-theory boxes for `[P20/F03]`, and `[P18/F13/S1]` → `[P18/F04/S17]` removing policy slogans from the master roadmap).
- **Expanded Empirical Reference Library**:
  - `references/casebook.md`: Expanded from `14` to `24` case cards (`C01`–`C24`), adding `10` cross-genre evolution, subtraction, monograph proof-pruning, SmartArt-failure, and special-topology cases (`C15`–`C24`) and backfilling `[P18/F04]` anchors on `C01`–`C14` (including off-canvas left-wing workbench correction on `C05` `[P18/F07/S20]`).
  - `references/voice.md`: Expanded to `7` categories and `18` verbatim/translation/annotation samples (`V01`–`V18`).
  - `references/sources/corpus-index.md` & `references/fact_claims.jsonl`: Updated to index all `25` non-holdout projects and map factual statements to verified IDs.

### Changed
- **Narrowed `v0.1` Single-Project Rules**: Restricted the `99–156 sp` vertical long-scroll canvas, `22pt` body text, top-banner research question, and full-height right-side `研究方法` swimlane to **Tier 3① Major Grant Full-Page Roadmaps** (`n=6` chains in `[P18/F04]`), resolving the cross-genre overfitting observed in `v0.1.1` cross-project testing (`22/40` vs bare `24/40`).
- **Calibrated Epistemological, Provenance & Privacy Guardrails**:
  - Separated native connectors (`p:cxnSp`) from shape-based lines/arrows/braces (`p:sp`); documented dual-track media embedding (`.emf` for grants/articles vs cropped `.png` in monograph clean proofs `[P30/F03]`) and functional colors (`#0070C0`/`#FAFFDA`/`#00B0F0`/`#9E0848`) in 5-page topic proposals and closing reports (`[P04/F02/S1]`, `[P06/F05/S1]`).
  - Explicitly labeled every induced rule with `(归纳，适用文体：…，去重样本数：n=…)` and marked `1–2` sample sub-genres as `样本少`; labeled slide review boxes as `批注（推定）` with `unknown` author, anonymized metadata accounts (`账号01`, `账号05`, etc.), clarified `revision` as cumulative Office save count across shared templates (`2013-03-18T00:06:45Z`, `2022-04-23T08:16:13Z`), marked timestamps in UTC, and updated `调研时间` to `2026-12-01`.

## [0.1.1] - 2026-12-01

### Changed
- **Repositioned** as the author's (Ruipeng Lu) method of drawing framework figures for Prof. Yang Juhua; it does not represent Prof. Yang's own views. New trigger phrases (「用我给杨老师画图的方法」「按给杨老师交图的标准审图」).
- **Provenance purification**: an independent session that never saw the earlier draft checked 3,212 statements against the 13 primary project files and the archive checklist (2,444 verified, 96 wrong, 482 untraceable, 33 labeled inference, 157 unlabeled inference). Runtime files (`SKILL.md`, `casebook.md`, `voice.md`) were rewritten: wrong values corrected, untraceable details removed (e.g. the "7-hour blind format test", clipboard import path, intermediate file sizes, a "160-box hard cap"), induced rules and interpretations labeled as such, combined quotes marked as paraphrase. Research drafts keep their original text with per-line review annotations.
- `officecli` and `nuwa-skill` are now described as present-day tooling, not as part of the 2022–2023 project history.
- The five mental models are labeled **candidates (v0.1, single project)**; README and SKILL state that all evidence comes from one project.
- Revision account names and a third-party name taken from document metadata were replaced with neutral labels.
- `holdout.md`: H2/H3 answer requirements rewritten in neutral wording (the old prompts leaked the answer structure); H3 height corrected to 58.32 cm; scoring rubrics labeled as test design.

### Added
- Heuristic **单关系小图不加码** (small single-relation figures stay small), with evidence from non-holdout slides only.
- `FIDELITY.md` v0.1.1 section: re-evaluation of H1–H3 with a different answer model and a different judge model.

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
