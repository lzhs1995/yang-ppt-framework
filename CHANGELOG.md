# Changelog

All notable changes to `yang-ppt-framework` will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.1.0] - 2026-12-15

- 新增第 0 步学术关系判别、图表分工、按稿次保护作者原意、`references/empirical-econometric-motifs.md` 实证图法页及独立精简提示 `references/lean.md`。
- 明确实际 Word 版心与裁切策略、三类连接线角色、可复现统计图与人工自由路径逐对象核验，并结合跨模型未见题双盲回归校准分层字数清晰区（`≤340`）、强制有向双端绑定语义箭头及左右防裁切/紧框余量。
- 修正专著案例中全书总构架（1 幅）与章导言图（9 幅）分类；全量 502 条事实台账历史正文回指存档，新增 `scripts/check_claims.py` 与 `tests/test_claims.py` 取代旧模板机检。
- 配合工程层 `academic-ooxml-figure` 完成真实 PowerPoint/Word 宿主演练与跨模型未见题盲评回归（12 对首稿通过率 `11/12`、0 学术错误；原稿与验收册回读见 `references/golden-2026-nsfc-finals.md`）。

## [1.0.0] - 2026-12-11

### 新增
- **2026 重大标书全流程定标与终稿黄金基准（`references/golden-2026-nsfc-finals.md`）**：固化 `[P31]` `6` 页整页技术路线图（`27.00 × 32.40 cm`）与 `13` 页章内机制图（`27.00 × 16.20 cm`）实测参数指纹，确立面向 `14.80 cm` Word 版心的 **`{18.7, 16.4}pt` 两级字号、全 `#000000` 纯黑、`宋体 + Times New Roman`** 铁律及局部次级标题降级（`16.4pt` 粗体）规则。
- **不缩字号纵向压扁三板斧与五套「以图代文」原生母题（`C25–C27`）**：沉淀拉满 `26.8 cm` 横向利用、`lIns/tIns/rIns/bIns=0` 零内边距及 `spc="-20"~"-185"` 负字距消行技巧（实测压减 Word 占高 `32.8%–43.0%`）；建立天平翘板、同心嵌套、三环韦恩、上链下框与总分剪影前后呼应母题，并明确“原版简练方法栏不动”纠偏原则。
- **`12-05` 终稿微雕与隔字符四级规范（`C28`）**：系统化沉淀并列空格清零改紧贴 `·`、**跨行并列行尾补 `·`**、生命历程开放起止 `- … +`、`⇄` 拆独立小框、删碎分隔线、`“十五五”` 加中文双引号及五维固定词序。
- **实战案例 `C25`–`C28` 与手册第五章**：在 `references/casebook.md` 追加 `4` 张重大闭环案例卡，全量 `C01–C28` 纳入 `SKILL.md` 案例索引；在 `docs/WORD_TO_PPTX_PLAYBOOK.md` 新增第五章，并与通用工程底座技能 `academic-ooxml-figure`（含原生组件库与 Word 100% 尺度门禁脚本）协同闭环。

### 变更
- **重构精简 `SKILL.md` 提升真实出图可执行性**：归档旧版至 `references/SKILL-v0.2.md`，削减过度扮演套话与冗余锚点密度，在文体分流器首列推出 `G4b-2026` 与 `G4c-2026` 实战首选档位，彻底解决旧版参数难直接适配 `14.80 cm` Word 打印版面的问题。

## [0.2.0] - 2026-12-01

### 新增
- **多项目多文体实证语料扩展（`25` 个非封存项目、`82` 条去重框图演化链）**：语料范围由 `v0.1` 的单一重大投标书项目 `[P18]` 扩充至 `25` 个非封存项目（`[P01]`–`[P07]`、`[P09]`–`[P18]`、`[P20]`–`[P21]`、`[P24]`–`[P28]`、`[P30]`），实测覆盖 `53` 份 `.pptx`（`783` 页幻灯片、`29,992` 个原生形状 `p:sp`、`8,287` 条原生连接符 `p:cxnSp` `[P01/F02/S1]`、`[P18/F04/S17]`）与 `15` 份含图文稿的 `212` 项内嵌媒体（保留 `205` 条图文复用比对记录）；跨文件同源归并名册见 `references/sources/corpus-index.md` 第三节。
- **`SKILL.md`「第一步：文体与图类分流器」（归纳，覆盖 `6` 大上位类别 `G1`–`G6`、含 `9` 个互斥子类共 `82` 条去重演化链）**：动笔前先按文体判别框数预算、宽高比、配色、字号与是否设右侧方法栏——① `G1` 中文期刊与专题论文机制/综述图（`n=16` `[P20/F02/S3]`、`[P24/F02/S4]`）；② `G2` 英文跨层无框斜线机制图（`n=1` `[P13/F03/S1]`，样本少）；③ `G3` 学术专著体系框图（`n=29`：`G3a` 全书总构架与章导言图 `n=13` `[P25/F06/S1]`，`G3b` 章内概念/分类/专题小图 `n=16` `[P30/F02/S1]`）；④ `G4` 课题与报告框架图（`n=23`：`G4a` 结项报告与 `5` 页重大选题框图 `n=8` `[P04/F02/S1]`、`[P06/F05/S1]`，`G4b` 重大标书整页竖卷路线图 `n=6` `[P18/F04/S17]` 单项目样本少，`G4c` 重大标书章内局部横图 `n=9` `[P18/F04/S5]` 单项目样本少）；⑤ `G5` 多元特殊几何拓扑图（`n=7`：三代阶梯轴与跨期极性弧 `n=2` `[P01/F02/S1]`、`[P10/F02/S1]`，圆环/扇区周期图 `n=1` `[P03/F03/S1]`，经典著述目录分类树 `n=3` `[P15/F02/S1]`、`[P17/F02/S1]`，五代亲属正交网格 `n=1` `[P26/F02/S3]`，部分亚类样本少）；⑥ `G6` 汇报课件内嵌总分框图与生计图（`n=6` `[P27/F02/S1]`、`[P28/F03/S2]`）。
- **反过度建造纪律与出图前八项量化自检清单（归纳）**：依据幻灯片原页「批注（推定）」与配对定稿（如 `[P06/F07/S1]` → `[P06/F05/S2]` 砍除无正文依托的四主体模块、`[P20/F02/S2]` → `[P20/F02/S3]` 剥离悬挂理论背景框入稿 `[P20/F03]`、`[P18/F13/S1]` → `[P18/F04/S17]` 移除总图四项工程口号），确立紧贴原文信息量做减法与版心字号折算核验清单。
- **实证参考库与溯源底座扩充**：
  - `references/casebook.md`：由 `14` 张扩充至 `24` 张实证案例卡（`C01`–`C24`），新增跨文体瘦身、专著清样删图、SmartArt 解组反例与特殊拓扑精修案例（`C15`–`C24`），并为 `C01`–`C14` 补齐 `[P18]` 事实锚点与左翼停靠区校订 `[P18/F07/S20]`。
  - `references/voice.md`：扩充至 `7` 类场景、`18` 组图面词组与审改记录样本（`V01`–`V18`）。
  - `references/sources/corpus-index.md` 与 `references/fact_claims.jsonl`：建立 `25` 个非封存项目的 `107` 个文件台账、`82` 条去重演化链名册与逐行事实编号映射。

### 变更
- **收窄 `v0.1` 单项目高密度规则（归纳）**：将 `99–156 sp` 纵向破界长卷、`22pt` 主框字号与右侧等高贯通「研究方法」泳道收窄为 `G4b` 重大投标书整页路线图专属（`n=6` `[P18/F04/S17]`、`[P18/F04/S22]`–`[P18/F04/S26]`，单项目样本少），纠正 `v0.1.1` 跨文体盲评基线（核对点 `22/40` 对裸答 `24/40`）暴露的单项目规则外推偏差。
- **校准物理图元口径、入稿载体与溯源合规边界**：
  - 区分原生连接符 `p:cxnSp` 与形状图元 `p:sp`（括号/箭头块）（归纳）；记录申报书与论文 `.emf` 矢量入稿 `[P18/F05]`、`[P20/F03]` 与托育专著出版清样 `29` 幅裁剪 `.png` 入稿（`n=1` `[P30/F03]`，样本少），以及 `5` 页选题表与结项总图的 `#0070C0`/`#FAFFDA`/`#00B0F0`/`#9E0848` 功能色（`n=2` `[P04/F02/S1]`、`[P06/F05/S1]`，样本少）。
  - 规则句统一标明「归纳、适用文体与去重样本数」，`1–2` 个样本的亚类标明「样本少」；画布审改文字框统一标「批注（推定）」且作者记 `unknown`；元数据账号采用化名（`账号01`、`账号05` 等）并清除第三方姓名；说明 `revision` 为共享底板谱系（如 `2013-03-18T00:06:45Z`、`2022-04-23T08:16:13Z` UTC）的累计保存计数；区分 Office 保存截止日（`2024-12-24` UTC `[P30/F02]`、`[P30/F05]`）与清样 PDF 时间戳（`2025-01-13T12:42:49Z` UTC `[P30/F04]`），更新调研时间为 `2026-12-01`。
- **采用纯删减精简版 `SKILL.md`（`29,879 B`）作为 `0.2.0` 正式主干并公开跨项目双模型盲评档案**：基于阶段 5 封存题双模型盲评实证（详见 `FIDELITY.md`「v0.2 跨项目复评」），将核心 `SKILL.md` 从 `82,198 B` 纯删减收敛至 `29,879 B`（约 `12.6K` token，保留完整 `references/casebook.md` 与 `references/voice.md` 供按需读取），消除全量提示词稀释及内部事实编号外泄现象；全仓事实编号映射经门审核对判错 `0`，未删减全量稿留存于 `v0.2-draft` 分支备查。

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
