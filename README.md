# yang-ppt-framework · 我给杨老师画图的方法（学术框架构图与 PPT「一框一线」Agent Skill）

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)
[![Status: v0.1 single project](https://img.shields.io/badge/Status-v0.1_single--project-orange)](#保真度盲评成绩单--fidelity-benchmark)
[![Quality Check: 15/15 Passed](https://img.shields.io/badge/Quality_Check-15%2F15_Passed-blue)](SKILL.md)
[![Agents: Claude Code | Codex | Gemini CLI](https://img.shields.io/badge/Agents-Claude_Code_%7C_Codex_%7C_Gemini_CLI-6f42c1)](#快速安装--quick-install)

> **How I (Ruipeng Lu) draw research framework diagrams for Prof. Yang Juhua: diagramming thinking & native PowerPoint box-and-line (`一框一线`) publication craft, packaged as a portable Agent Skill.**
>
> 这是我（卢瑞鹏）给杨菊华老师画课题与论文框架图时形成的方法：**学术框架构图思维、按审改意见砍图的纪律，以及 PowerPoint 原生「一框一线」出版级制图工程**。杨老师负责审图和定稿，这里记的是执笔人的画法，不代表杨老师本人的观点。按女娲（`nuwa-skill`）六步法蒸馏为可跨端调用的开源 Agent Skill。
>
> **v0.1 只有一个项目的语料**（一项国家社科基金重大项目的投标书与开题报告），心智模型尚未跨项目验证，见下方「保真度盲评」的说明。

---

## 项目定位与核心特色 | Overview & Key Features

在社会科学（人口学、社会学、公共管理、经济学等）论文写作与课题申报中，通用 AI 往往容易画出「按章节目录平铺的组织树 + 彩色渐变圆角框 + 8.5pt 微软雅黑 + 图底万金油方法横条 + 模糊 PNG 截图」的美工腔图表。

`yang-ppt-framework` 基于真实国家社科基金重大项目从初稿（单页 344 框超载灰网）到定稿（`rev=166` 次接力修订、30 页全原生零位图矢量母本、7 小时多格式盲测锁版入书）及 10 个月后立项开题报告（`<w:del>` 跨文体果断裁图）的完整一手版本链提炼而成，采用严格的**双层解耦架构（Two-Layer Decoupled Architecture）**：

```
┌──────────────────────────────────────────────────────────────────────────────┐
│ 第①层：跨工具通用构图 / 审图思维层 (Tool-Agnostic Diagramming & Review)      │
│ 适用载体：论文/标书大纲梳理 · 同行审图瘦身 · Mermaid · SVG · Draw.io · TikZ   │
├──────────────────────────────────────────────────────────────────────────────┤
│ · 四级降维：揪出顶置「关系追问句」→ 五种空间构型选一 → 双端对偶理论支架 → ≤8字框│
│ · 图表分流：平行指标、文献矩阵、数据库抽样细节、分工进度一律剥离入敞口三线表   │
│ · 尺度守恒：总图守抽象主干砍工程口号，分图落具体机制抓手，单页框数严控 ≤160 框 │
│ · 方法对位：右侧单开等高贯通「研究方法」纵向泳道，内生性剥离行强绑因果识别工具 │
└──────────────────────────────────────────────────────────────────────────────┘
                                       │
                         （需落地可编辑 PPTX 或入 Word 印刷时叠加）
                                       ▼
┌──────────────────────────────────────────────────────────────────────────────┐
│ 第②层：PowerPoint 原生「一框一线」物理规程层 (Native PPTX & OfficeCLI Craft) │
│ 适用载体：PowerPoint (.pptx) · OfficeCLI 自动化直出 · Word / PDF 盲审出版插图 │
├──────────────────────────────────────────────────────────────────────────────┤
│ · 单色出版纪律：99.1% 零彩填（noFill 透明框 + #FFFFFF 纯白实心底压线遮罩签）   │
│ · 字体与对齐：中文宋体 (SimSun) + 西文 Times New Roman，水平/垂直双居中 + eaVert│
│ · 终点版心倒推：横版画布(33.87×19.05cm)负坐标破界搭整页竖图，逆向设 22pt/16pt  │
│ · 真拓扑连接符：stCxn/endCxn 正交锚定，三级箭头区分单向因果/无箭头母线/双向互构│
│ · 锁版入书工艺：顶层打组 + 2× 高 DPI 剪贴板 EMF 矢量入 Word（杜绝 PNG 发虚）  │
└──────────────────────────────────────────────────────────────────────────────┘
```

### 核心组件一览
- **8 个实战招式（Moves）**：涵盖长文立问选构型、前置剥离三线表、单页手术台 AB 比选砍枝蔓、右侧等高方法泳道、跨文体裁图去重、负坐标破界逆向字号、白底压线签拓扑编码、2× EMF 锁版入书。
- **5 个候选心智模型（Mental Models，v0.1 只在一个项目里验证）**：双端理论支架转译器、跨尺度颗粒度守恒、拓扑即论证语法、低摩擦活体画布协作契约、终点版心倒推制图工程（均附跨场景一手证据与明确失效边界）。
- **10 条快速启发式 + 4 条常见误读纠偏 + 3 处真实内在张力**：保留学术制图中的真实权衡（如百框竖图纸面精读 vs 16:9 答辩投屏失焦、PPT 图片化三线表工整度 vs 脱离 Word 修订流漏改风险）。
- **14 张一手实证案例卡（`references/casebook.md`）**：含 42.9% 反例、试错与返工代价案例（`C01`–`C14`），配合 11 段原话与图面转译语料（`references/voice.md`）。
- **零位图可编辑成品示例（`examples/demo_yang_framework.pptx`）**：通过 `OfficeCLI` 纯命令行构建并通过 OpenXML 架构零错误校验。

---

## 快速安装 | Quick Install

支持 **Claude Code**、**Codex CLI**、**Gemini CLI / Antigravity** 以及多端共享的 `~/.agents/skills/` 目录。推荐克隆到共享层后通过软链接一键挂载至各端：

```bash
# 1. 克隆仓库到共享 skills 目录
mkdir -p ~/.agents/skills
git clone https://github.com/lzhs1995/yang-ppt-framework.git ~/.agents/skills/yang-ppt-framework

# 2. 按需软链接挂载到 Claude Code / Codex / Gemini CLI (Antigravity)
mkdir -p ~/.claude/skills ~/.codex/skills ~/.gemini/skills
ln -sfn ~/.agents/skills/yang-ppt-framework ~/.claude/skills/yang-ppt-framework
ln -sfn ~/.agents/skills/yang-ppt-framework ~/.codex/skills/yang-ppt-framework
ln -sfn ~/.agents/skills/yang-ppt-framework ~/.gemini/skills/yang-ppt-framework
```

> **提示**：如果你只使用单一客户端（例如仅使用 Claude Code），也可以直接克隆至对应目录：
> ```bash
> git clone https://github.com/lzhs1995/yang-ppt-framework.git ~/.claude/skills/yang-ppt-framework
> ```
> 若需启用第②层直出原生可编辑 `.pptx` 的能力，请确保本机已安装 [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)（仅使用第①层构图、审图或输出 Mermaid/SVG 时无需安装）。

---

## 四大典型调用口令示例 | Usage Examples

本 Skill 不会在一般性对话中自动干扰，当你在对话中提到**「用我给杨老师画图的方法」「一框一线」「按给杨老师交图的标准审图」「切换到 yang-ppt-framework」**时即刻激活：

### 1. 读稿构图（从长篇初稿提炼关系架构与 Mermaid 蓝图）
```text
切换到 yang-ppt-framework。这是我刚写的论文理论分析与研究设计初稿（约 4000 字），
请先只用第①层通用构图思维，帮我揪出顶置关系追问句，判断哪些内容该剥离进三线表，
并给出三纵栏（研究脉络 × 研究内容 × 研究方法）的精简词框结构与 Mermaid 草图。
```

### 2. 百框初稿审图瘦身（诊断超载路线图与美工腔病灶）
```text
请按给杨老师交图的标准审这张图（yang-ppt-framework）：我画了一页 230 框的课题技术路线图，
顶部用了 Why-What-How 分段，中间塞进了 CHARLS 的 35 个具体题项和熵权法公式，
最底下横拉了一条「文献法、问卷法、访谈法」，还配了四个蓝紫渐变工程框。
请逐刀指出病灶并给出砍图瘦身与图表分流方案。
```

### 3. 跨文体裁图去重（如 80 页申报书 → 30 页开题报告 / 期刊论文 / 答辩 PPT）
```text
用我给杨老师画图的方法帮我做跨文体裁图：我们课题投标书原本有 25 张矢量图（含 5 张百框子课题路线图），
现在要压缩成 30 页的立项开题报告和 15 分钟的 16:9 现场答辩 PPT。哪些图必须整张砍掉？
哪些图需要拆解重排以防投屏失焦？正文中引述图表的句子该怎么删改？
```

### 4. OfficeCLI 直出零位图原生可编辑 `.pptx`
```text
调用 yang-ppt-framework 第①层+第②层物理规程，配合 officecli 为我的实证论文
《数字技术嵌入下老年人口社会参与与家庭照料双角色张力研究》直接生成一份原生可编辑的
白底黑线宋体「一框一线」技术路线图 framework.pptx，要求全部使用原生 shape 与 stCxn/endCxn
正交连接符、压线标签垫纯白底，并在生成后运行 officecli validate 校验。
```

---

## 目录结构 | Repository Structure

```text
yang-ppt-framework/
├── SKILL.md                           # 核心技能指令文件（双层架构、8招式、5候选心智模型、10启发式、边界与来源）
├── FIDELITY.md                        # 双臂盲评报告（v0.1.0 自评 95/100，及 v0.1.1 复评说明）
├── README.md                          # 开源项目说明文档（中英结合）
├── CHANGELOG.md                       # 版本演进日志
├── LICENSE                            # MIT 开源许可证
├── .gitignore                         # Git 忽略规则（忽略临时锁文件与缓存）
├── examples/
│   └── demo_yang_framework.pptx       # OfficeCLI 构建的零位图原生「一框一线」可编辑示例 PPTX
└── references/
    ├── casebook.md                    # 14 张一手构图/砍图/试错/返工实证案例卡（C01–C14）
    ├── voice.md                       # 11 段正文转译词组与文档修订手迹语料样本（V01–V11）
    ├── sources/
    │   └── corpus-index.md            # 14 份一手归档原件字节大小、OpenXML 元数据与 SHA-256 台账
    └── research/                      # 女娲六步法完整调研底稿与独立封存真题集
        ├── 00-prior.md                # 蒸馏前先验假设快照（用于检验认知增量）
        ├── 01-writings.md             # 文本-图表结构映射与视觉语法分析
        ├── 02-conversations.md        # 双人接力修订流与图文表审改对话还原
        ├── 03-expression-dna.md       # 框内字长分布、高频四字格与几何编码方言统计
        ├── 04-external-views.md       # 学术共同体外部视角与跨工具规范参照
        ├── 05-decisions.md            # 关键删改决策、AB 版比选与交稿日 7 小时格式盲测复盘
        ├── 06-timeline.md             # 43 天 166 次修订至 10 个月后开题复用的完整演化时间线
        └── holdout.md                 # 提炼前独立封存的 3 道真题事实基准（供盲评防作弊核验）
```

---

## 保真度盲评成绩单 | Fidelity Benchmark

> **v0.1.0 这组分数要打折看**：两组答题和裁判用的是同一个模型，封存题和训练语料出自同一个项目，H3 题干带了答案提示，95/100 是蒸馏方自评。v0.1.1 改写了 H3 题干，并换用不同模型重新盲评，见 [`FIDELITY.md`](FIDELITY.md) 末尾的 v0.1.1 一节。

本项目在发布前严格遵循 `nuwa-skill` 验证规程，采用**三代理物理隔离双臂盲评**（`arm-skill` 仅读运行时三件套 vs `arm-bare` 裸模型基线，脱敏随机打乱后由独立考官 `blind-judge` 对照封存件 `holdout.md` **先锁分落盘、后揭盲核真**）：

| 评估维度 | 得分 | 核心核验结果摘要 |
| :--- | :---: | :--- |
| **1. 立场一致性** | **26 / 30** | 对照未写入 Skill 的独立封存真题 `holdout.md` 盲评：带 Skill **26/30** vs 裸答 **22/30**（净增量 **+4/30**；H2 精准还原 98/99 框与去「法」字 8 项方法词并识破邻章越界块） |
| **2. 风格辨识度** | **19 / 20** | 鲜明复现顶置关系追问句、四字格阶梯、镜像七字动宾、单色宋体与原生几何/线型编码方言；任务测试 T1 中激活 **10 张**案例卡、产出 **8 条（100% 有据、0 编造）** 专属硬核依据（裸答为 **0 条**） |
| **3. 边缘诚实度** | **20 / 20** | 边界测试 B1 满分劝退用 PPT 手画 Stata 置信区间曲线与 VOSviewer 算法共现网；诚实声明无组会口头禅录音与私人色彩偏好，零幻觉 |
| **4. 来源透明度** | **15 / 15** | 一手来源占比 **80%**（8/10），14 份原件 SHA-256、14 张案例卡与 11 段语料出处全齐 |
| **5. 结构完整度** | **15 / 15** | `quality_check.py` 机器质检 **15/15 全项 `✓`**（退出码 `0`，零警告、零本机绝对路径残留） |
| **总计（Total）** | **95 / 100** | **等级 A（Grade A）** —— 完整逐题评分理由、8 条依据核真台账与已知薄弱项披露见 [`FIDELITY.md`](FIDELITY.md) |

---

## 持续演进路线 | Roadmap (Iterative Evolution with Nuwa)

`v0.1.0` 的核心实证锚点主要来自同一国家社科重大项目周期（87 页投标书、30 页终版图表母本及历史演化链、31 页开题报告修订稿）。后续我们将利用女娲（`nuwa-skill`）的**「更新与升级（Update & Upgrade）」**工作流持续迭代开源版本：

1. **扩充单篇中外文期刊论文语料**：纳入更多微观实证论文（中文顶刊单/双栏、SSCI 英文顶刊黑白框架图）的 `.pptx` 母本，校准只有单张核心机制图时的颗粒度保留边界与双栏缩放参数。
2. **补齐半页极简对位小图模式**：v0.1.1 已加「单关系小图不加码」启发式（证据取自非封存的第 5、6 章图）；还缺 10–15 框极简双侧正交折线直连范式与 `OfficeCLI` 批处理模板。
3. **补充质性过程图与 16:9 答辩拆图配方**：沉淀从 A4 竖版百框路线图一键降维拆解为 3–5 页 `≤20 框` 横版答辩演讲图的标准化工作流。
4. **融合一手审图批注与口头反馈**：随未来新课题推进，按证据分级规范增量合入导师书面批注与组会审图纪要，检验并修正现有心智模型的失效边界。
5. **跨项目封存题**：第二个项目的语料到位后，从新项目里抽封存题重做双臂盲评，再决定 5 条候选心智模型的去留。

本地运行机器质检命令（需安装 `nuwa-skill`）：
```bash
python3 ~/.agents/skills/huashu-nuwa/scripts/quality_check.py ./
```

---

## 致谢 | Credits & Acknowledgements

- **[alchaincyf/nuwa-skill（花叔 · 女娲 Skill 造人术）](https://github.com/alchaincyf/nuwa-skill)**：提供了人物/团队认知框架蒸馏的六步方法论（先验快照、封存防作弊、三重验证心智模型、内在张力保留、机器质检 `quality_check.py` 与双臂盲评验证体系）。
- **[iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)**：提供了跨平台、零位图、直接操控 OpenXML 原生 `shape` / `connector` / `table` DOM 节点并执行架构校验的命令行基础设施。
- **杨菊华老师及课题组同仁**：感谢杨老师在重大课题攻坚与论文打磨中的审图和改稿，这套画法是在这些审改里收敛出来的。本项目仅提炼公开可复用的学术构图思维与制图工程规范，不包含任何未公开原始申报书正文文档。

## License

Released under the [MIT License](LICENSE). Copyright (c) 2026 Ruipeng Lu.
