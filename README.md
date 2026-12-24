# yang-ppt-framework · 我给杨老师画图的方法（多文体学术框架构图与 PPT「一框一线」Agent Skill）

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)
[![Version: v1.1.0](https://img.shields.io/badge/Version-v1.1.0-000000.svg)](CHANGELOG.md)　｜　方法层与 `academic-ooxml-figure` 工程层协同，已完成真实 PowerPoint/Word 宿主核验与跨模型未见题配对盲评。

[![Agents: Claude Code | Codex | Gemini CLI](https://img.shields.io/badge/Agents-Claude_Code_%7C_Codex_%7C_Gemini_CLI-6f42c1)](#快速安装--quick-install)

> A reader-first method for editable research figures. Identify the research claims and their scope, then test the diagram in the target document.
>
> 从给杨老师绘图的实践中归纳。先确定读者能否辨认关系、范围与观测单位，再按文体规划可编辑结构。这里记录绘图者的经验，不能代表审图人发言。
>
> **v0.2 语料覆盖 `25` 个非封存项目**（`[P01]`–`[P07]`、`[P09]`–`[P18]`、`[P20]`–`[P21]`、`[P24]`–`[P28]`、`[P30]`，共 `53` 份 `.pptx`、`783` 页幻灯片、`29,992` 个原生形状 `p:sp` 与 `8,287` 条原生连接符 `p:cxnSp` `[P01/F02/S1]`、`[P18/F04/S17]`；按 `6` 大上位类别 `G1`–`G6`、含 `9` 个互斥子类做跨文件同源去重后为 **`82` 条独立框图演化链**，名册见 `references/sources/corpus-index.md` 第三节），针对性校准了 `v0.1` 单一重大投标书规则跨文体过拟合的局限（归纳）。

---

[看案例 C02 的两版图稿怎么改](https://www.youtube.com/watch?v=Vth0ChlOHFw)：卢瑞鹏执笔的课题图把「经验分析」改为「经验论证」，视频另用 officecli 生成的公开 PPT 示例，展示一条连接符如何绑定两个框。

[Compare the two versions of case C02](https://www.youtube.com/watch?v=Vth0ChlOHFw) to see why “empirical analysis” became “empirical argument” in the project diagram Ruipeng Lu drew, then inspect a connector in a separate PowerPoint example made with officecli.

## 先完成一次审图

1. 准备正文、作者认可的旧图和目标 Word 栏宽。试用“用一框一线画出下文相互竞争的两种解释，注明哪些章节检验中介，并列出移至表格的明细”。
2. 在 [SKILL.md](SKILL.md) 先核对读者问题，再按 [实证图法页](references/empirical-econometric-motifs.md) 对照关系、方向、证据和作用范围。预期看到竞争分支并列，调节线指向具体路径。
3. 对照 [操作手册](docs/WORD_TO_PPTX_PLAYBOOK.md) 和工程层生成原生 PPT。保存重开，拖动关键节点，再到目标 Word 的插图位置复核实际尺寸、题注与修订显示。以文档实物和核验记录为准。

[精简提示](references/lean.md) 可单独用于同模型配对。与完整提示组使用相同原文、工具和预算，分开上下文，按模型记录关键错误、首稿可用性和返工时间。以往文本评估不验证候选版出图质量。

## 文体分类的历史样本（v0.2）

在社会科学论文、专著与课题写作中，AI 辅助画图常犯两类极端错误：要么落入「彩色渐变圆角框 + 微软雅黑小字 + 底部万金油方法条 + 模糊位图截图」的通用美工腔；要么把重大课题投标书的「百框三纵栏竖卷」机械搬进单篇期刊论文或专著小图，造成严重过度建造。

`yang-ppt-framework v0.2` 在双层解耦架构之上，增设覆盖 **`6` 大上位类别（`G1`–`G6`，含 `9` 个互斥子类，共 `82` 条去重演化链）**的**「文体与图类分流器」**与**「反过度建造（Anti-Overbuilding）纪律」**（归纳）：

| 文体上位类别与互斥子类（去重演化链数） | 代表锚点 | 实测规模预算 | 版面比例、配色与方法栏规则（视文体而定 · 归纳） |
|---|---|---|---|
| **`G1` 中文期刊与专题论文机制/综述图**（互斥链 `n=16`） | `[P20/F02/S3]`、`[P24/F02/S4]`、`[P09/F02/S1]`、`[P12/F03/S2]` | 有字框中位 `21`（常见 `14–32`），总 `sp` 中位 `31.5`（定稿常见 `9–61`） | （归纳）横向扁宽（宽高比中位 `1.68`），默认 `noFill` 黑白框 + `16–22pt` 宋体；**无右侧方法泳道、无顶栏设问**，剥离悬挂生硬的宏大理论背景框，多分支用 `leftBrace` 降噪 |
| **`G3` 学术专著体系框图**（`G3a=13` + `G3b=16`，互斥链 `n=29`；连 `[P05]` 早期过程母本共 `36` 项） | `[P05]`、`[P25/F06/S1]`、`[P25/F06/S9]`、`[P30/F02/S1]` | 总构架 `55–70 sp`、章导言 `29–75 sp`、专题机制中位 `29 sp`、概念小图中位 `8 sp`（`4–29 sp`） | （归纳）定稿以黑白 `noFill` + `20pt` 宋体为主，`29` 条主干链均无方法栏，图题外置 Word 正文；托育专著出版清样（清样项目 `n=1` `[P30/F03]`，样本少）删去全书总构架 `1` 幅与第 `2`–`10` 章导言图 `9` 幅共 `10` 幅，全书 `29` 幅插图皆以裁剪 `.png` 交付 |
| **`G4` 课题申报 / 选题表 / 结项框架图**（`G4a=8` + `G4b=6` + `G4c=9`，互斥链 `n=23`） | `[P18/F04/S17]`、`[P18/F04/S5]`、`[P04/F02/S1]`、`[P06/F05/S1]` | ①`G4b` 重大标书竖卷 `99–156 sp`（有字框 `67–111`）；②`G4c` 标书章内核心横图 `14–26 sp`；③`G4a` 单页选题/结项总图 `90–109 sp`；④`G4a` 汇报分章图 `21–53 sp` | （归纳）①`G4b` 重大标书竖卷（`n=6`，单项目，样本少）纯黑白、`22pt`、右设等高方法泳道；②`G4c` 章内横图（`16–20pt`）无方法栏；③`G4a` `5`页选题表与结项总图（`n=2`，样本少）采用 `#0070C0`/`#FAFFDA`/`#00B0F0`/`#9E0848` 功能色 + `16pt` + `leftBrace` 方法列 |
| **`G2` 英文跨层、`G5` 多元特殊拓扑与 `G6` 汇报生计框图**（`G2=1` + `G5=7` + `G6=6`，与上三行互斥合计 `82` 链） | `[P13/F03/S1]`、`[P01/F02/S1]`、`[P03/F03/S1]`、`[P15/F02/S1]`、`[P26/F02/S3]`、`[P28/F03/S2]` | `6–53 sp` | （归纳）`G2` 英文科尔曼之船无框斜线（`n=1`，样本少）；`G5` 三代阶梯轴与跨期弧极性图（`n=2`，样本少）、圆环径向/扇区生命周期（`n=1`，样本少）、五代亲属网格（`n=1`，样本少）、经典著述合叶/叠括号分类树（`n=3`）；`G6` 生计五边形与汇报总分框图（`n=6`） |

### 核心组件一览
- 核心技能按读者任务、文体和实际载体依次分流。历史画布尺寸仅为对应项目的案例。
- 国社科参考文档见 `references/golden-2026-nsfc-finals.md`，明确区分预测、验收册实插与最终 Word 入稿。
- `references/casebook.md` 包含 C01–C28。后四项属于同一项目的后续经验。
- **7 类场景 18 组原话与审改记录样本（`references/voice.md`，`V01`–`V18`）**：按 `references/voice.md` 结构收录图面四字格词组、幻灯片原页批注（推定）、Word 审稿批注与修订手迹及统稿交接记录。
- **全量事实溯源底座（`references/sources/corpus-index.md` & `references/fact_claims.jsonl`）**：索引全部 `25` 个非封存项目的 `107` 个文件与 `82` 条去重演化链名册，并将技能陈述逐条映射至事实库主键。
- **可编辑示例（`examples/demo_yang_framework.pptx`）**：用 `officecli` 生成的零位图原生形状与连接符示例。

---

## 快速安装 | Quick Install

在隔离工作区试用候选版时，显式加载当前目录的 `SKILL.md` 与配套工程版，并核对所读路径与摘要。下列是新环境安装公开仓库的历史方式，远端版本可能不同。已有入口先核对来源，避免覆盖。

```bash
# 1. 克隆仓库到共享 skills 目录
mkdir -p ~/.agents/skills
git clone https://github.com/lzhs1995/yang-ppt-framework.git ~/.agents/skills/yang-ppt-framework

# 2. 按需软链接挂载到 Claude Code / Codex / Gemini CLI
mkdir -p ~/.claude/skills ~/.codex/skills ~/.gemini/skills
ln -s ~/.agents/skills/yang-ppt-framework ~/.claude/skills/yang-ppt-framework
ln -s ~/.agents/skills/yang-ppt-framework ~/.codex/skills/yang-ppt-framework
ln -s ~/.agents/skills/yang-ppt-framework ~/.gemini/skills/yang-ppt-framework
```

> 仅做结构与审图时可独立使用方法层。工程校验与 Word 验收册还需安装工程技能及其声明的依赖，包括 [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)。

---

## 典型调用口令示例 | Usage Examples

本 Skill 不在一般性对话中自动触发，当提到**「用我给杨老师画图的方法」「一框一线」「按给杨老师交图的标准怎么看」「切换到 yang-ppt-framework」**时激活（以下提示词为合成示例，不取自封存项目）：

### 1. 期刊论文理论机制图（防百框过度建造 + Word 单栏缩印适配）
```text
切换到 yang-ppt-framework。下面是我们投中文社科期刊的理论分析初稿（约 2500 字，含制度环境、
家庭资源禀赋与生育意愿三层逻辑）。请先过文体分流器，控制在 20–30 个有字框以内，
判断顶层宽泛社会学理论要不要进图，给出左大括号与点划虚框降噪方案及 Word 版心字号折算。
```

### 2. 学术专著跨阶段统稿审图（章导言图取舍 + 分类树防撞线）
```text
按给杨老师交图的标准怎么看这套书稿配图（yang-ppt-framework）：我们一部 10 章学术专著准备从
结项申报稿改成出版社付印清样，目前每章开头都有一张 50 框的「本章内容框架图」，第 7 章还有一张
用 SmartArt 拆开后字号缩到 8pt 的跨国政策分类树。请给出统稿裁图、图号顺移与合叶重绘方案。
```

### 3. 课题总体框架反过度建造瘦身（5 页选题短表 vs 80 页重大标书）
```text
用我给杨老师画图的方法审这张课题框架图：这是一份 5 页选题推荐表的总体框架图，我塞进了 190 个框，
左下角画了「政府、企业、社会、社区」四个支持主体，顶部横排了「全局性、全程性、系统性」却没对准下方模块，
画布外还停着半页旧草稿。请按相应课题档位逐刀做减法并给出重排方案。
```

### 4. 用 officecli 直出原生可编辑 `.pptx`（含特殊拓扑或机制框图）
```text
调用 yang-ppt-framework 双层规程配合 officecli，为论文《双职工家庭育儿时间配置与支持机制研究》
生成一份原生可编辑的白底黑线宋体「一框一线」机制图 mechanism.pptx：单形状一体成框、全页解组、
框间连接符双端绑定，调节线明确目标路径，装饰线另列。运行结构验证并核验实际编辑与入稿。
```

---

## 目录结构 | Repository Structure

```text
yang-ppt-framework/
├── SKILL.md                           # 主入口，研究关系、图表分工及真实交付
├── FIDELITY.md                        # 双臂盲评与溯源复核历史档案（v0.1.0 自评、v0.1.1 复评与 v0.2 跨项目双模型盲评）
├── README.md                          # 工作树说明及试用入口
├── CHANGELOG.md                       # 版本演进日志
├── LICENSE                            # MIT 开源许可证
├── scripts/check_claims.py            # 定位、漏登和事实编号核查
├── tests/test_claims.py               # 空白处理、错位、误改与漏登回归
├── examples/
│   └── demo_yang_framework.pptx       # 用 officecli 生成的原生「一框一线」可编辑示例 PPTX
└── references/
    ├── casebook.md                    # C01–C28
    ├── empirical-econometric-motifs.md # 实证图法与工程交接示例
    ├── lean.md                        # 单独加载的精简组
    ├── golden-2026-nsfc-finals.md       # 国社科两套原稿与验收册尺寸
    ├── SKILL-v0.2.md                   # 冻结的历史正文
    ├── voice.md                       # 7 类场景 18 段图面词组、批注（推定）与修订手迹样本（V01–V18）
    ├── fact_claims.jsonl              # 技能文件事实陈述与事实库 ID 逐条映射清单
    ├── sources/
    │   └── corpus-index.md            # v0.2 实际使用的 25 个非封存项目与 82 条去重演化链索引
    └── research/                      # 内部历史档案，不随运行包分发
```

## 仓库核验

```bash
python3 -B scripts/check_claims.py
python3 -B -m unittest discover -s tests -v
```

常规检查逐条比对相对路径、行号、去首尾空白原句和引用格式。历史正文指向 `references/SKILL-v0.2.md`。维护者可另传 `--facts <distill_filtered目录>` 核对历史对象编号，传 `--finals <经授权的国社科原件目录>` 回读两套原稿及既有验收册。未提供原料的检查明确列出未运行环节。句义与证据是否吻合仍需审读。只读运行包无需包含台账、原件与测试。


## 保真度盲评与跨项目演进 | Fidelity Benchmark

- **为什么从 `v0.1.1` 升级到 `v0.2`**：`v0.1.1` 的规则全部提炼自单一重大投标书项目 `[P18]`。在项目内封存题复评中，带技能组以 `3/6`（细节分 `17.0/30`）优于裸答组 `1/6`（细节分 `9.0/30`，详见 [`FIDELITY.md`](FIDELITY.md)）；但在随后的跨项目多文体封存盲评基线中，`v0.1.1` 带技能组核对点得分为 `22/40`、裸答组为 `24/40`，独立评委 `20` 次判断里仅 `3` 次认为带技能更接近作者做法、`16` 次认为裸答更接近——原因正是单项目归纳出的「百框竖版 + 方法泳道」规则被误推到了期刊论文、专著小图与特殊拓扑上。
- **`v0.2` 的校准路径（归纳）**：基于 `25` 个非封存项目（按 `6` 大上位类别 `G1`–`G6`、含 `9` 个互斥子类归并共 `82` 条去重演化链，见 `references/sources/corpus-index.md` 第三节）的实测事实库，将百框竖卷与右侧方法泳道收窄回 `G4b` 重大标书路线图档位（`n=6` `[P18/F04]`，样本少），新增文体分流器、反过度建造纪律、专著四级体量与清样删图（`n=1` `[P30/F03]`，样本少）、短表功能色及多元特殊拓扑规制，并对定量陈述建立事实编号映射。
- **`v0.2.0` 跨项目双模型盲评与精简定版**：在 5 个整项目封存题上，全仓带事实编号陈述经门审核对**判错 `0`、泄题命中 `0`**；在 `GPT-6-Astra` 上精简版 `v0.2-lean`（`29,879 B`，约 `12.6K` token）以 `13:7` 胜裸答（吻合均分 `4.65:3.75`）并消除了全量版内部编号外泄，而在高推理档 `GPT-6.2-Astra` 上三版技能仍弱于裸答（精简版 `4:16`），完整双模型对评数据与局限说明公开于 [`FIDELITY.md`](FIDELITY.md)。

自 v1.1.0 起，使用 `scripts/check_claims.py` 和 `tests/test_claims.py` 替代旧人物技能模板机检 `huashu-nuwa/quality_check.py`。
- **`v1.1.0` 实证验证与跨模型未见题配对盲评（2026-12-15 正式版）**：经真实 Microsoft PowerPoint 节点拖拽（12 节点横移/22 语义边跟随、调节线纵移重投影误差 `≤1e-6 cm`）与真实 Word 回读核验（10 项尺寸误差 `≤0.0015 cm`、`svgBlip` 残留治理）后，进一步在 5 篇外部未见实证论文与 1 篇跨章迁移题上开展跨模型（`Gemini-4-Neon-Medium` × `GPT-6.3-Astra`）匿名双盲对比，并针对初版暴露的 `officecli` 驻留响应、强模型过压丢细节及无箭头括弧化问题完成三项微补丁回归；全集 12 对首稿通过率由 `v1.0` 的 `4/12` 提升至 `11/12`（总错 `23 → 1`，学术错误 `0`；注：返修工时为盲评员估算而非人工秒表实测，小样本结论不可泛化为所有模型无条件占优）。

---

## 实战手册 | End-to-End Playbook

- **[从 Word 课题申报书到原生「一框一线」PPTX 及人机协同精修实战手册（`docs/WORD_TO_PPTX_PLAYBOOK.md`）](docs/WORD_TO_PPTX_PLAYBOOK.md)**：涵盖新课题申报书 `.docx` 到可编辑 `.pptx` 再回嵌 Word 的四步标准流、3 套分档位直出提示词模板（`G4b` / `G4c`·`G1` / `G4a`），以及针对画布红字批注、Word 批注/修订与口头反馈的人机协同迭代修改规程。

---

## 致谢 | Credits & Acknowledgements

- **[alchaincyf/nuwa-skill（花叔 · 女娲 Skill 造人术）](https://github.com/alchaincyf/nuwa-skill)**：提供了认知框架蒸馏、先验对比、封存盲评、「更新与升级」增量迭代工作流与 `quality_check.py` 质检工具。
- **[iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)**：提供了直接操控 OpenXML 原生 `shape` / `connector` / `table` 节点并执行结构校验的命令行基础设施。
- **杨菊华老师及课题组同仁**：感谢杨老师在长期论文、专著与课题打磨中的审图指导。仓库不含原始业务文档；所有第三方协作账号均已做化名脱敏处理，幻灯片未署名审改框统一按「批注（推定）」标注。

## License

Released under the [MIT License](LICENSE). Copyright (c) 2026 Ruipeng Lu.
