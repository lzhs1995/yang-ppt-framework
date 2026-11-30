# yang-ppt-framework · 我给杨老师画图的方法（学术框架构图与 PPT「一框一线」Agent Skill）

[![License: MIT](https://img.shields.io/badge/License-MIT-black.svg)](LICENSE)
[![Status: v0.1 single project](https://img.shields.io/badge/Status-v0.1_single--project-orange)](#保真度盲评成绩单--fidelity-benchmark)
[![Quality Check: 15/15 Passed](https://img.shields.io/badge/Quality_Check-15%2F15_Passed-blue)](SKILL.md)
[![Agents: Claude Code | Codex | Gemini CLI](https://img.shields.io/badge/Agents-Claude_Code_%7C_Codex_%7C_Gemini_CLI-6f42c1)](#快速安装--quick-install)

> **How I (Ruipeng Lu) draw research framework diagrams for Prof. Yang Juhua: diagramming thinking & native PowerPoint box-and-line (`一框一线`) publication craft, packaged as a portable Agent Skill.**
>
> 这是我（卢瑞鹏）给杨菊华老师画课题与论文框架图时形成的方法：**学术框架构图思维、按审改意见砍图的纪律，以及 PowerPoint 原生「一框一线」出版级制图工程**。杨老师负责审图和定稿，这里记的是执笔人的画法，不代表杨老师本人的观点。按女娲（`nuwa-skill`）六步法整理成可跨端调用的开源 Agent Skill。
>
> **v0.1 只有一个项目的语料**（一项国家社科基金重大项目的投标书与开题报告），心智模型尚未跨项目验证，见下方「保真度盲评」的说明。

---

## 项目定位与核心特色 | Overview & Key Features

在社会科学论文写作与课题申报中，常见的框架图问题是：按章节目录平铺成组织树、用彩色渐变框和小字号、把研究方法压成图底一行、用模糊的 PNG 截图入书。

`yang-ppt-framework` 取材于一项国家社科基金重大项目的完整版本链：早期初稿单页最多 344 个形状，终版 30 页图稿没有一张位图（`media=0`），交稿前测试过多种图像格式后定为 2×高DPI EMF 入书，10 个月后的开题报告又用删除修订裁掉了重复的关系图。技能分两层：

| 层 | 适用载体 | 做法（括号内为终版 PPT 实测） |
|---|---|---|
| ① 跨工具通用构图 / 审图思维层 | 大纲梳理、同行审图、Mermaid、SVG、Draw.io、TikZ | 先立顶部“关系追问句”，再选空间构型（我归纳为五种），再搭对偶理论支架，框内用短词（有字形状中位数 5 字） |
| | | 平行指标、文献述评、抽样细节、分工进度多半移进敞口三线表 |
| | | 总图留结构主干、去掉工程口号，分图落具体抓手（终版整页路线图在 99–156 个形状之间） |
| | | 右侧设与中栏逐行对位的“研究方法”泳道，内生性剥离行列出识别方法 |
| ② PowerPoint 原生「一框一线」物理层 | PowerPoint（.pptx）、Word / PDF 插图；可选用 `officecli` 生成文件 | 单色：87.4% 的形状无填充，加上白底和默认无填充，无彩色的占 99.1% |
| | | 字体：东亚字体以宋体/SimSun 为主，西文多为 Times New Roman；`eaVert` 竖排 |
| | | 不改 33.87×19.05cm 宽屏画布，向画布外延伸画整页竖图；22pt 正文占显式字号的 53.2% |
| | | 连接线两端绑定形状（210/261 根），端头分单向、无箭头、双向 |
| | | 顶层打组后以 2×高DPI EMF 放入 Word |

上表里“多半”“我归纳为”之外的规则，都是从这一个项目的图稿归纳出来的建议，不是课题组成文的规范。

### 核心组件一览
- **8 个招式**：长文立问选构型、前置剥离三线表、单页比选砍枝蔓、右侧等高方法泳道、跨文体裁图去重、向画布外延伸画竖图并倒推字号、白底压线签与连接线、2× EMF 入书。
- **5 个候选心智模型（v0.1 只在一个项目里找到证据）**：双端理论支架转译器、跨尺度颗粒度守恒、拓扑即论证语法、低摩擦活体画布协作契约、终点版心倒推制图工程，每个都附证据与失效条件。
- **10 条快速启发式、4 条常见误读、3 处内在张力**：例如百框竖图适合纸面精读、投屏会看不清；PPT 图片化三线表版面工整，但脱离了 Word 修订流。
- **14 张案例卡（`references/casebook.md`，`C01`–`C14`）**：其中 6 张记录反例、试错与返工代价；另有 11 段原话与图面词组样本（`references/voice.md`）。
- **可编辑示例（`examples/demo_yang_framework.pptx`）**：用 `officecli` 生成的原生形状示例，不是当年的图稿。
- **溯源复核（v0.1.1）**：一个没读过旧版的独立会话把技能里 3,212 条陈述逐条对照原件，判错的已订正，查不到的已删除或标注，结果见 `FIDELITY.md`。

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

本 Skill 不会在一般性对话中自动干扰，当你在对话中提到**「用我给杨老师画图的方法」「一框一线」「按给杨老师交图的标准审图」「切换到 yang-ppt-framework」**时即刻激活。下面的提示词都是新编示例，题目和数字不来自项目材料：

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

### 4. 用 officecli 生成原生可编辑 `.pptx`（可选的当代工具实现）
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
├── SKILL.md                           # 核心技能文件（双层架构、8 招式、5 候选心智模型、10 启发式、边界与来源）
├── FIDELITY.md                        # 双臂盲评与溯源复核记录（v0.1.0 自评与 v0.1.1 复评）
├── README.md                          # 开源项目说明文档（中英结合）
├── CHANGELOG.md                       # 版本演进日志
├── LICENSE                            # MIT 开源许可证
├── .gitignore                         # Git 忽略规则（忽略临时锁文件与缓存）
├── examples/
│   └── demo_yang_framework.pptx       # 用 officecli 生成的原生「一框一线」可编辑示例 PPTX
└── references/
    ├── casebook.md                    # 14 张构图/砍图/试错/返工案例卡（C01–C14）
    ├── voice.md                       # 11 段图面词组与修订记录样本（V01–V11）
    ├── sources/
    │   └── corpus-index.md            # 13 件项目原件与 1 份归档清单的字节数、元数据与 SHA-256（前16位）台账
    └── research/                      # v0.1.0 调研底稿（v0.1.1 已逐行加溯源复核注）与封存真题集
        ├── 00-prior.md                # 蒸馏前先验假设快照（用于检验认知增量）
        ├── 01-writings.md             # 文本-图表结构映射与视觉语法分析
        ├── 02-conversations.md        # 修订记录与图文表审改还原
        ├── 03-expression-dna.md       # 框内字长分布、高频四字格与几何编码方言统计
        ├── 04-external-views.md       # 学术共同体外部视角与跨工具规范参照
        ├── 05-decisions.md            # 关键删改决策、AB 版比选与交稿前格式测试复盘
        ├── 06-timeline.md             # 从初稿到定稿再到开题复用的演化时间线
        └── holdout.md                 # 提炼前封存的 3 道考题与事实基准（供盲评核验）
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
- **杨菊华老师及课题组同仁**：感谢杨老师在重大课题攻坚与论文打磨中的审图和改稿，这套画法是在这些审改里收敛出来的。仓库不含投标书和开题报告原件；封存题里引用了少量正文片段作为测试输入（按 40 字窗口计约占投标书全文的 0.9%）。

## License

Released under the [MIT License](LICENSE). Copyright (c) 2026 Ruipeng Lu.
