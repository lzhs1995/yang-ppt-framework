<div align="center">

<img src="assets/logo.svg" alt="yang-ppt-framework 标志：两个框由一条连接线相连" width="80">

# yang-ppt-framework · 我给杨老师画图的方法

**按文体给社科研究框架图定框数预算、删掉过度建造，再用 PowerPoint 原生「一框一线」画成可编辑的图。**

**An agent skill for drawing social-science framework diagrams by genre: set a box budget, cut overbuilt structure, then build native, editable PowerPoint box-and-line figures.**

[![Release v1.1.0](https://img.shields.io/badge/release-v1.1.0-2ea44f)](https://github.com/lzhs1995/yang-ppt-framework/releases/tag/v1.1.0)
[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)
[![Agent skill: SKILL.md](https://img.shields.io/badge/agent_skill-SKILL.md-6f42c1)](SKILL.md)
![.pptx output: OfficeCLI](https://img.shields.io/badge/.pptx_output-OfficeCLI-555)

[看视频 Demo](#demo) · [功能 Features](#features) · [架构 Architecture](#architecture) · [快速安装 Install](#quick-install) · [不做什么 Boundaries](#boundaries) · [自检 Check](#check) · [相关项目 Related](#related-projects) · [更新日志 Changelog](#changelog) · [引用 Citation](#citation) · [Star History](#star-history)

<img src="assets/hero.svg" alt="示意图：左侧按文体分流，G1 期刊机制图有字框中位数 21，G3 专著概念小图形状中位数 8，G4b 重大标书整页竖图 99–156 个形状；右侧两个 p:sp 框由一条 p:cxnSp 原生连接符相连" width="900">

</div>

> A reader-first method for editable research figures. Identify the research claims and their scope, then test the diagram in the target document.
>
> 从给杨老师绘图的实践中归纳。先确定读者能否辨认关系、范围与观测单位，再按文体规划可编辑结构。这里记录绘图者的经验，不能代表审图人发言。
>
> **v0.2 语料覆盖 `25` 个非封存项目**（`[P01]`–`[P07]`、`[P09]`–`[P18]`、`[P20]`–`[P21]`、`[P24]`–`[P28]`、`[P30]`，共 `53` 份 `.pptx`、`783` 页幻灯片、`29,992` 个原生形状 `p:sp` 与 `8,287` 条原生连接符 `p:cxnSp` `[P01/F02/S1]`、`[P18/F04/S17]`；按 `6` 大上位类别 `G1`–`G6`、含 `9` 个互斥子类做跨文件同源去重后为 **`82` 条独立框图演化链**，名册见 `references/sources/corpus-index.md` 第三节），针对性校准了 `v0.1` 单一重大投标书规则跨文体过拟合的局限（归纳）。

<a id="demo"></a>

## 视频 | Demo

<a href="https://www.youtube.com/watch?v=Vth0ChlOHFw"><img src="https://i.ytimg.com/vi/Vth0ChlOHFw/maxresdefault.jpg" alt="一张研究架构图怎么改稿？从关系追问到 PPT 一框一线" width="560"></a>
<br><sub>一张研究架构图怎么改稿？从关系追问到 PPT 一框一线 · Revising a Research Diagram（1:20）· 英文 / 繁体中文字幕</sub>

[看案例 C02 的两版图稿怎么改](https://www.youtube.com/watch?v=Vth0ChlOHFw)：卢瑞鹏执笔的课题图把「经验分析」改为「经验论证」，视频另用 officecli 生成的公开 PPT 示例，展示一条连接符如何绑定两个框。

[Compare the two versions of case C02](https://www.youtube.com/watch?v=Vth0ChlOHFw) to see why “empirical analysis” became “empirical argument” in the project diagram Ruipeng Lu drew, then inspect a connector in a separate PowerPoint example made with officecli.

**动手试一次。** 打开[连接点修正版](examples/Yang-connections.pptx)，另存副本。沿左栏箭头从「提出问题」看到「经验论证」，再把首行中栏的研究问题换成自己的。左栏保留阶段名。

**Try it.** Save a copy of the [example with corrected connection points](examples/Yang-connections.pptx). Follow the arrow down the left column, then edit the research question in the top middle box.

## 先完成一次审图（v1.1.0 工作流）

1. 准备正文、作者认可的旧图和目标 Word 栏宽。试用“用一框一线画出下文相互竞争的两种解释，注明哪些章节检验中介，并列出移至表格的明细”。
2. 在 [SKILL.md](SKILL.md) 先核对读者问题，再按 [实证图法页](references/empirical-econometric-motifs.md) 对照关系、方向、证据和作用范围。预期看到竞争分支并列，调节线指向具体路径。
3. 对照 [操作手册](docs/WORD_TO_PPTX_PLAYBOOK.md) 和工程层生成原生 PPT。保存重开，拖动关键节点，再到目标 Word 的插图位置复核实际尺寸、题注与修订显示。以文档实物和核验记录为准。

[精简提示](references/lean.md) 可单独用于同模型配对。与完整提示组使用相同原文、工具和预算，分开上下文，按模型记录关键错误、首稿可用性和返工时间。

## 为什么用 | Why use it

| 没有它 | 有了它 |
|---|---|
| AI 画图落入通用美工腔：彩色渐变圆角框、微软雅黑小字、底部万金油方法条、模糊位图截图。 | 按文体定版面：`G1` 期刊机制图默认 `noFill` 黑白框加 `16–22pt` 宋体，不设右侧方法泳道。 |
| 把重大课题投标书的「百框三纵栏竖卷」搬进单篇期刊论文或专著小图。 | 动笔前先过「文体与图类分流器」定框数预算：`G1` 有字框中位 `21`，百框竖卷与方法泳道只留给 `G4b` 重大标书。 |
| 图是截图或位图，改一个字就得整张重做。 | 用 PowerPoint 原生形状 `p:sp` 与双端绑定的连接符 `p:cxnSp` 落地，单形状一体成框；`.pptx` 直出的图可以在 PowerPoint 里直接改。 |

## 文体分类的历史样本（v0.2）与核心组件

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

<a id="features"></a>

## 功能 | Features

<p align="center"><img src="assets/features-overview.png" width="100%" alt="图 1。PowerPoint 中的 C02 初稿和定稿对照，中栏由「经验分析」改为「经验论证」，右下是可编辑的连接符示例。"></p>

图 1 由三张 PowerPoint 窗口截图合成。先看左下角初稿，再对照上方的定稿。两页按[公开案例 C02 的摘录](references/casebook.md)重建，右下角另用[可编辑示例](examples/Yang-connections.pptx)演示连接符。视频保留了 [`078e00c` 版](https://github.com/lzhs1995/yang-ppt-framework/commit/078e00c921496ad5f4e6a55b16dda91a2a194e1a)的[原始示例](examples/demo_yang_framework.pptx)。

1. **改稿前后对照。** 案例卡把过程稿和定稿放在一起读。案例 C02 初稿第 4 页中列写「经验分析」，定稿第 10 页改成与「理论论证」对仗的「经验论证」（[`references/casebook.md`](references/casebook.md)）。
2. **删去讲义式脚手架。** 同一案例的定稿删去左列「（Why）」「（What）」「（How）」三处英文括注。
3. **按论证结构排版。** 定稿改用三列横向阶梯：左列认识阶段，中列论证性质，右列子课题。
4. **从图上追出承接关系。** 沿中列的「经验论证」往右读，能找到共同承接它的子课题二、三、四。
5. **原生可编辑的 PPTX。** [`examples/Yang-connections.pptx`](examples/Yang-connections.pptx) 基于 officecli 生成的原稿校正连接点，有 25 个 `p:sp` 形状和 15 根 `p:cxnSp` 连接符，没有位图和组合，在 PowerPoint 里能逐框修改。
6. **连接符两端绑在框上。** 示例里从「提出问题」到「经验论证」的连接符，在 `slide1.xml` 里起点是 `stCxn id="100003"`，终点是 `endCxn id="100006"`。[修正版](examples/Yang-connections.pptx) 保留两个框的 ID，把连接符 `100023` 的起点调到上框底边，终点仍在下框顶边。在右下角的 PowerPoint 窗口中，箭头只出现在两个框之间。

图里没有拍到的：

- **文体与图类分流器。** [`SKILL.md`](SKILL.md) 第一步按 `G1`–`G6` 六类、9 个互斥子类，先定框数预算、宽高比、字号和是否设方法栏。例如 `G1` 期刊机制图有字框中位 `21`，百框竖卷只留给 `G4b` 重大标书。
- **反过度建造。** 按原文真实信息量设框，清单和数据先剥进表格或统计图。
- **Word 转 PPTX 实战手册。** [`docs/WORD_TO_PPTX_PLAYBOOK.md`](docs/WORD_TO_PPTX_PLAYBOOK.md) 分四步：读 `.docx` 并分流，按版心净宽折算字号，用 `officecli batch` 建形状和连接符并校验，导出 `.emf` 回嵌 Word。

<a id="architecture"></a>

## 架构 | Architecture

<p align="center"><a href="assets/architecture.svg"><img src="assets/architecture.png" width="100%" alt="图 2：yang-ppt-framework 结构。左列是 SKILL.md 的文体与图类分流器、第①层通用构图思维、第②层 PPT 物理落地和公开示例 PPTX；中列是按需读取的 references/casebook.md、voice.md 与 sources/corpus-index.md；右列是 Word 转 PPTX 实战手册、外部的 OfficeCLI、原生 .pptx 和回嵌后的 Word"></a></p>

图 2 按 `main` 上的文件绘制，每个方框都是仓库里的真实文件或外部程序。实线表示调用或写入，虚线表示读取。仓库没有常驻服务。

- **构图与审图（1 → 2，4–6）。** Agent 读 `SKILL.md`，先过分流器定档位，再按第①层给出构图方案或审图意见。遇到具体问题时，按需读 `references/` 里的案例卡、原话与审改样本和语料索引。
- **直出 `.pptx`（3、7 → 9 → 10）。** 需要可编辑的 PPT 时，第②层给出画布、字号、字体和连接符规则，Agent 按实战手册调用 OfficeCLI 写入原生形状和连接符，再用 `officecli validate` 检查。
- **回嵌 Word（10 → 11）。** 定稿在 PowerPoint 里导出为 `.emf`，再用 `officecli add --type image` 插回 `.docx` 的目标段落，宽度对齐版心，图题与图同页。
- **公开示例（8）。** 视频演示了 `examples/demo_yang_framework.pptx`。图 1 的第 5、6 项使用校正过连接点的 `examples/Yang-connections.pptx`。

---

<a id="quick-install"></a>

## 快速安装 | Quick Install

**交给 agent | Ask your agent**（先在对话里附上要改的图）

> 把 https://github.com/lzhs1995/yang-ppt-framework 克隆到 `~/.agents/skills/yang-ppt-framework`，读它的 SKILL.md，然后告诉我这张图属于 `G1`–`G6` 哪一类、框数预算是多少。

**手动安装 | Manual install**

可装进 **Claude Code**、**Codex CLI**、**Gemini CLI / Antigravity** 的 skills 目录，或多端共享的 `~/.agents/skills/` 目录（也可直接从 [v1.1.0 Release](https://github.com/lzhs1995/yang-ppt-framework/releases/tag/v1.1.0) 下载含双技能的 `dual-skills-v1.1.0-portable.zip` 便携净包）：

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

`ln -sfn` 会替换同名的已有链接，执行前先看一下这三个目录里有没有同名技能。客户端是否实际加载了技能，要在各客户端里确认。

> 仅做结构与审图时可独立使用方法层。工程校验与 Word 100% 尺度验收册还需配合工程层技能 `academic-ooxml-figure`（已随 [v1.1.0 Release 便携包](https://github.com/lzhs1995/yang-ppt-framework/releases/tag/v1.1.0) 一并发布）及其声明的依赖，包括 [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)。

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

<a id="boundaries"></a>

## 不做什么 | Boundaries

- 按设计不在一般性对话中自动触发，只在提到上面的口令时激活。
- 不代表杨菊华老师本人的观点；记录的是执笔人的画法与审改响应规律。
- 仓库不含原始业务文档；第三方协作账号均已化名，未署名的审改框标为「批注（推定）」。
- 只用第①层（构图、审图、Mermaid/SVG）不需要 OfficeCLI；直出 `.pptx` 需要另装 OfficeCLI，本仓不附带。
- 技能不是在所有模型上都更好：在 `GPT-6.2-Astra`（高推理档）上，三版技能仍弱于裸答（精简版 `4:16`），见 [`FIDELITY.md`](FIDELITY.md)。
- 部分版面规则来自很少的样本，表中标了「样本少」（如 `G4b` 重大标书 `n=6`、专著清样 `n=1`）。

---

## 目录结构 | Repository Structure

```text
yang-ppt-framework/
├── SKILL.md                           # 主入口，研究关系、图表分工及真实交付
├── FIDELITY.md                        # 双臂盲评与溯源复核历史档案（v0.1.0 自评、v0.1.1 复评与 v0.2 跨项目双模型盲评）
├── README.md                          # 工作树说明及试用入口
├── CHANGELOG.md                       # 版本演进日志
├── LICENSE                            # MIT 开源许可证
├── NOTICE                             # 第三方软件与图像来源说明
├── CITATION.cff                       # 标准软件引用元数据
├── .gitignore                         # Git 忽略规则
├── scripts/check_claims.py            # 定位、漏登和事实编号核查
├── tests/test_claims.py               # 空白处理、错位、误改与漏登回归
├── docs/
│   └── WORD_TO_PPTX_PLAYBOOK.md       # 从 Word 课题申报书到原生「一框一线」PPTX 的实战手册
├── examples/
│   ├── demo_yang_framework.pptx       # 视频使用的 OfficeCLI 原始示例
│   └── Yang-connections.pptx          # 图 1 右下窗口所用的连接点修正版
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
- **`v0.2.0` 跨项目双模型盲评与精简定版**：在 5 个整项目封存题上，技能正文和 references 里 `593` 条带事实编号的陈述经门审核对**判错 `0`**，门审对技能仓库跑泄题检查**命中 `0`**；在 `GPT-6-Astra` 上精简版 `v0.2-lean`（`29,879 B`，约 `12.6K` token）以 `13:7` 胜裸答（吻合均分 `4.65:3.75`）并消除了全量版内部编号外泄，而在高推理档 `GPT-6.2-Astra` 上三版技能仍弱于裸答（精简版 `4:16`），完整双模型对评数据与局限说明公开于 [`FIDELITY.md`](FIDELITY.md)。

- **`v1.1.0` 实证验证与跨模型未见题配对盲评（2026-12-15 正式版）**：经真实 Microsoft PowerPoint 节点拖拽（12 节点横移/22 语义边跟随、调节线纵移重投影误差 `≤1e-6 cm`）与真实 Word 回读核验（10 项尺寸误差 `≤0.0015 cm`、`svgBlip` 残留治理）后，进一步在 5 篇外部未见实证论文与 1 篇跨章迁移题上开展跨模型（`Gemini-4-Neon-Medium` × `GPT-6.3-Astra`）匿名双盲对比，并针对初版暴露的 `officecli` 驻留响应、强模型过压丢细节及无箭头括弧化问题完成三项微补丁回归；全集 12 对首稿通过率由 `v1.0` 的 `4/12` 提升至 `11/12`（总错 `23 → 1`，学术错误 `0`；注：返修工时为盲评员估算而非人工秒表实测，小样本结论不可泛化为所有模型无条件占优）。

<a id="check"></a>

## 自检 | Check

自 `v1.1.0` 起，本仓使用内置的 `scripts/check_claims.py` 和 `tests/test_claims.py`（取代旧 `v0.2` 时期人物技能模板机检 `huashu-nuwa/quality_check.py`）逐条校验全部 502 条事实锚点与手册规范：

```bash
python3 -B scripts/check_claims.py
python3 -B -m unittest discover -s tests -v
```

> 历史记录：`v0.2.0`（`fb883d7`）曾于 2026-12-05 运行 `huashu-nuwa/scripts/quality_check.py ./`，退出码 `0`（3 项常规提示）。

---

## 实战手册 | End-to-End Playbook

- **[从 Word 课题申报书到原生「一框一线」PPTX 及人机协同精修实战手册（`docs/WORD_TO_PPTX_PLAYBOOK.md`）](docs/WORD_TO_PPTX_PLAYBOOK.md)**：涵盖新课题申报书 `.docx` 到可编辑 `.pptx` 再回嵌 Word 的四步标准流、3 套分档位直出提示词模板（`G4b` / `G4c`·`G1` / `G4a`），以及针对画布红字批注、Word 批注/修订与口头反馈的人机协同迭代修改规程。

---

<a id="related-projects"></a>

## 相关项目 | Related projects

<p align="center"><a href="assets/related-projects.svg"><img src="assets/related-projects.png" width="100%" alt="图 3：yang-ppt-framework 与相关项目。iOfficeAI/OfficeCLI 是直出 .pptx 时调用的可选依赖，alchaincyf/nuwa-skill 是蒸馏与盲评流程的方法来源；本仓不是 fork，没有复制这些项目的代码或文件"></a></p>

图 3 与下表的星数、许可证和最近提交于 2026-12-09 00:48（台北时间）用 GitHub API 查询，最近提交指默认分支最新提交的时间。本仓不是 fork（GitHub `fork` 字段为 false），没有复制下列项目的代码或文件。

| 项目 | 关系 | 许可证 | ★ / 最近提交 | 共同点 | 差异 |
| --- | --- | --- | --- | --- | --- |
| [iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) | 可选运行依赖（第②层与实战手册） | Apache-2.0 | 33,844 / 2026-12-08 | 本仓的示例 PPTX 和手册里的命令都用它写原生形状和两端绑定的连接符 | OfficeCLI 是通用的 Office 文档命令行工具。本仓决定画什么（文体档位、框数、排布），再把形状和连接符交给它写；本仓不附带 OfficeCLI |
| [alchaincyf/nuwa-skill](https://github.com/alchaincyf/nuwa-skill) | 方法来源 | MIT | 40,014 / 2026-12-08 | 本仓按它的「更新与升级」流程整理，招式、案例、常见误读的结构和封存盲评（`FIDELITY.md`）沿用它的方法；自检用它的 `quality_check.py` | nuwa-skill 是把任意人物的做法蒸馏成技能的通用工具。本仓是其中一份具体技能，内容来自作者自己的图稿和审改记录 |

核对来源：[OfficeCLI 的 connector 分派](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Handlers/Pptx/PowerPointHandler.Add.cs#L77) 与[两端绑定](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Handlers/Pptx/PowerPointHandler.Add.Misc.cs#L214-L223) · [nuwa-skill 的「更新与升级」](https://github.com/alchaincyf/nuwa-skill/blob/d9ae8e58dfbe42584b7d06684361ddd0061adafb/SKILL.md#L210-L216) 与 [quality_check.py 用法](https://github.com/alchaincyf/nuwa-skill/blob/d9ae8e58dfbe42584b7d06684361ddd0061adafb/SKILL.md#L68) · 本仓 [实战手册 Step 3](docs/WORD_TO_PPTX_PLAYBOOK.md)。

同作者的其他项目：

- [thesis-refiner](https://github.com/lzhs1995/thesis-refiner)：以证据追溯精炼实证论文，用 NotebookLM 审阅冻结的 PDF 并在本地核验；也能从已核版本派生答辩幻灯片。
- [officecli-word-revision](https://github.com/lzhs1995/officecli-word-revision)：学术 Word 修订、论文格式检查与 Zotero 域保留。
- [academic-llm-wiki](https://github.com/lzhs1995/academic-llm-wiki)：多个 agent 共用的 Obsidian 研究知识库，附引用与链接校验器。
- [RUC-thesisdown](https://github.com/lzhs1995/RUC-thesisdown)：规划中的人大 bookdown 论文模板，尚无模板源码。

---

## 致谢 | Credits & Acknowledgements

- **[alchaincyf/nuwa-skill（花叔 · 女娲 Skill 造人术）](https://github.com/alchaincyf/nuwa-skill)**：提供了认知框架蒸馏、先验对比、封存盲评、「更新与升级」增量迭代工作流与 `quality_check.py` 质检工具。
- **[iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)**：提供了直接操控 OpenXML 原生 `shape` / `connector` / `table` 节点并执行结构校验的命令行基础设施。
- **杨菊华老师及课题组同仁**：感谢杨老师在长期论文、专著与课题打磨中的审图指导。仓库不含原始业务文档；所有第三方协作账号均已做化名脱敏处理，幻灯片未署名审改框统一按「批注（推定）」标注。

<a id="changelog"></a>

## 更新日志 | Changelog

| 版本 / Version | 改动 / Changes | 发布日期 / Release Date |
| --- | --- | --- |
| [1.1.0](https://github.com/lzhs1995/yang-ppt-framework/releases/tag/v1.1.0) | 实证图法页（`empirical-econometric-motifs.md`）、精简对照页（`lean.md`）、502 锚点内置校验器、真实 PowerPoint/Word 宿主演练与跨模型未见题双盲回归（12 对首稿通过率 11/12，附双技能便携净包）。 / Empirical econometric motifs, lean prompt, 502-anchor claim verifier, real PowerPoint/Word host verification, and cross-model unseen blind regression. | 2026-12-15 |
| [1.0.0](https://github.com/lzhs1995/yang-ppt-framework/releases/tag/v1.0.0) | 2026 重大标书 `27.0cm / Word 14.8cm` 逆向定标、五套原生以图代文母题、纵向压扁三板斧与 `12-05` 隔字符微雕规范（`C25–C28`）。 / 2026 NSFC 27.0cm/Word-14.8cm calibration, 5 native visual-echo motifs, vertical flattening, and 12-05 typography rules. | 2026-12-11 |
| [0.2.0](https://github.com/lzhs1995/yang-ppt-framework/releases/tag/v0.2.0) | 25 项目多文体语料（82 条去重框图演化链、`G1`–`G6` 分流器）、反过度建造纪律与精简版 `SKILL.md`（29,879 B）。 / 25-project multi-genre corpus (82 deduplicated diagram chains, G1–G6 dispatcher), anti-overbuilding discipline and lean `SKILL.md`. | 2026-12-01 |

完整记录见 [CHANGELOG.md](CHANGELOG.md) 与 [Releases](https://github.com/lzhs1995/yang-ppt-framework/releases)（Full history: [CHANGELOG.md](CHANGELOG.md) and [Releases](https://github.com/lzhs1995/yang-ppt-framework/releases)）。

<a id="citation"></a>

## 引用 | Citation

如果 yang-ppt-framework 对已发表的研究有帮助，请引用（If yang-ppt-framework contributes to published work, please cite it）：

```text
Lu, R. (2026). yang-ppt-framework (Version 1.1.0) [Computer software]. https://github.com/lzhs1995/yang-ppt-framework
```

```bibtex
@software{Lu_yang-ppt-framework_2026,
author = {Lu, Ruipeng},
license = {MIT},
month = dec,
title = {{yang-ppt-framework}},
url = {https://github.com/lzhs1995/yang-ppt-framework},
version = {1.1.0},
year = {2026}
}
```

GitHub 仓库侧栏的「Cite this repository」按钮会根据 [CITATION.cff](CITATION.cff) 给出相同的 APA 与 BibTeX 条目。

<a id="star-history"></a>

## Star History

[![Star History Chart](https://api.star-history.com/svg?repos=lzhs1995/yang-ppt-framework&type=Date)](https://star-history.com/#lzhs1995/yang-ppt-framework&Date)

## License

Released under the [MIT License](LICENSE). Copyright (c) 2026 Ruipeng Lu. See [NOTICE](NOTICE) for third-party software and image sources.
