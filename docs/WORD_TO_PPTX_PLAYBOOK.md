# 从 Word 课题申报书到原生可编辑「一框一线」PPTX 及人机协同精修实战手册

> **End-to-End Word-to-PPTX Playbook & Human-in-the-Loop Iterative Revision Guide (`yang-ppt-framework` + `officecli`)**
>
> 本手册面向两个核心实战问题：
> 1. **从零成图**：拿到一份全新的课题申报书（`.docx` / `.doc`）或论文初稿时，如何调度 `yang-ppt-framework` 配合 `officecli`，让 AI Agent 生成既紧扣原文论证逻辑、又延续成熟视觉规范的原生可编辑「一框一线」`.pptx`（纯 `p:sp` 形状 + `p:cxnSp` 连接符，零位图、零 SmartArt 碎片），并高质量回嵌 Word；
> 2. **人机精修**：初版 `.pptx` 生成后，面对幻灯片画布红字批注、Word 审稿批注/修订留痕（`<w:ins>` / `<w:del>`）或微信/口头改图意见，如何零破坏、可追溯地完成多轮迭代修改。

---

## 零、开始前先确认读图任务

按稿次、图题和用途定位正文与原图，标出作者认可的用词、分组、留白和禁改项。写一句读者看图后应该能回答的问题。逐条列出关系起点、目标、类别、证据、方向和作用范围。详见 `references/empirical-econometric-motifs.md`。

以下命令只针对新文件或另存的工作副本。修订记录、备选页与交付稿分开，保留原件。

### 1. 工具与格式准备

- `yang-ppt-framework` 判断学术关系和图表分工。需要实际出图时配合 `academic-ooxml-figure`，并按其说明配置验证和渲染依赖。另附 OfficeCLI 样例。
- **旧版二进制 `.doc` 预处理**：若原始申报书为早期 `.doc` 二进制格式，先在 Microsoft Word 中另存为 `.docx`，或通过命令行无损转换后再交由 `officecli` 解析：
  ```bash
  soffice --headless --convert-to docx proposal.doc
  ```
- **长会话驻留刷新原则**：`officecli` 默认启用内存驻留加速；在将 `.pptx` 或 `.docx` 交给外部程序（PowerPoint、Word、PDF 导出器或 Git 提交）读取前，务必执行一次 `officecli close <file>`（或 `officecli save <file>`）确保改动完整落盘。

### 2. 四条全局护栏（基于 v0.2 跨项目盲评实证校准）

1. **原文结构忠实度优先于预设模板参数**：框图骨架严格服从申报书正文真实写出的章节层次、核心概念与传导方向；**原文未写的模块（如未提及的研究方法栏、泛化「政府/企业/社会/社区」四主体套话、政策工程口号、双向反馈回路或悬空宏大理论顶帽）一律不加**。
2. 框间语义线建立起止绑定。调节边检查来源及目标路径，避开无关路径。分隔线、括号和装饰边查遮挡。新绘图优先用可编辑预设形状，登记获准自由路径及统计图片来源。
3. 先查实际节、分栏、表格内宽、段落缩进和导出范围。验收册宽度要与实际插入处一致。
4. **洁净交付纪律**：图面词条、构图说明与批处理脚本中禁止输出任何技能库内部溯源编号或未填完的草稿占位符。

---

## 一、新课题申报书 `.docx` → 原生 `.pptx` → 回嵌 Word 四步标准流

### Step 1：精读 `.docx` 原文 → 文体分流 → 图表剥离 → 四级抽词压缩

#### 1.1 定向读取申报书大纲、版心与目标章节正文

不要把数万字申报书盲目全量塞入单次提示词，先用 `officecli` 摸清文档结构与版面尺寸，再按段落区间精准提取「研究内容 / 总体框架 / 研究思路与技术路线」章节：

```bash
DOCX="proposal.docx"

# 1. 读取标题树、段落/表格/图片统计与文档级页面边距
officecli view "$DOCX" outline
officecli view "$DOCX" stats
officecli get "$DOCX" /

# 2. 若文档含多节混排（如横版大图节），核查各节页宽与页边距
officecli query "$DOCX" section

# 3. 按大纲定位的起止段落号精读核心章节原文
officecli view "$DOCX" text --start 40 --end 160
```

#### 1.2 过「文体与图类分流器」锁定框数预算与拓扑档位

根据申报书篇幅体量及当前插图承担的论证角色，在动笔前先从下表锁定档位，严禁把百框竖卷模板跨档硬套到章内局部小图或短篇申报表上：

| 目标档位 | 适用场景判别 | 有字框与总形状预算 | 包络尺寸与配色字号规范 | 方法泳道与结构准则 |
|---|---|---|---|---|
| **G4b 重大标书整页路线图** | 总课题与分课题 | 依据正文分层 | 国社科参考画布 27.00 × 32.40 cm，18.7 / 16.4 pt | 保留简练方法栏，分图与主图呼应 |
| **`G4a` 5页选题表 / 一般课题单页总图** | 5 页重大选题推荐表、一般/重点课题单页总体框架图、结项总报告总图（另含汇报分章子图） | 单页总图有字框 `66–81`（总 `sp` `90–109`）；分章子图有字框 `20–50`（总 `sp` `21–53`） | 总图近方微竖（宽约 `27.80cm` × 高 `24.41–28.11cm`）；支持汇报功能色（深蓝标题底 `#0070C0`、浅黄列头 `#FAFFDA`、亮蓝虚框 `#00B0F0`、暗红重点 `#9E0848`）或黑白单色；主框 `16pt`、栏头 `20–24pt` 宋体 | 若原文含方法设计，右侧用 `leftBrace` 括接方法列；5 页短表因正文无法展开，允许总图承担较完整的模块与思路交代 |
| **G4c 章内横图** | 概念、机制和关系 | 只保留本页主张 | 国社科参考画布 27.00 × 16.20 cm，18.7 / 16.4 pt。密集时间轴另核 16 / 14 pt 例外 | 不擅加方法栏 |
| **G1 论文图** | 理论、实证设计或样本分流 | 依据问题和版面 | 按论文插入位置重算 | 竞争分支并列，调节指向路径。样本标出求交键、时点、分流和单位 |

#### 1.3 执行「进表 / 进统计图 / 进框图」三向剥离

在提取框图节点前，先将不适合进框图的内容剥离出去，防止框线图沦为臃肿的文字仓库：
- **剥入 Word 原生表或前置明细表**：既有文献流派优缺点对比、拟使用的微观抽样调查数据库清单（含年份与样本量）、具体测量指标体系、质性访谈提纲、子课题成员分工与年度进度表（频繁改动的管理分工表建议直接用 Word 原生三线表维护，避免做成 PPT 图片后脱离修订流引发漏改）。
- **交由统计与计量软件原图出图**：回归系数森林图、交互项置信区间曲线（归 Stata / R）、文献关键词共现聚类网络（归 VOSviewer / CiteSpace）。
- **留在 PPT「一框一线」主图**：核心概念内涵结构、认识论推进阶梯、自变量—中介机制—因变量传导链条、子课题结构咬合关系以及与难点逐行绑定的识别策略短词。

#### 1.4 执行「四级抽词压缩」严守字面一致性

中文有字框词长中位数宜控在 **`4–6` 字**，并与正文各级标题保持逐字一致（避免正文写「文化交际」、图内误写「文化交融」）：
1. **一级维度框 / 结果框**：直接取正文章节标题或子课题标准名称；
2. **二级要素框**：提取段首中心句总括词，整理成结构对称的偏正或动宾短词（如「理论论证 / 经验论证」「供给现状 V.S 需求变化」）；
3. **三级机制框**：删去正文排比句中的「首先、其次、最后」序数词、程度副词与统计百分比，提纯核心名词或动宾词组；常规研究方法统一去掉冗余「法」字（写「文本分析 · 文献计量 · 内容分析 · 专家咨询」，仅保留「工具变量法」「倾向值匹配」「Heckman选择模型」「AHP法」「Delphi法」等专名）；
4. **四级末端细目合叶**：末端 `5–7` 个无下级分支的平行政策抓手、制度条目或国别细项，合并装入**单个多行 `roundRect`** 并配 `1` 枚 `leftBrace` 统括，不拆成一串零碎小矩形。

---

### Step 2：动笔前锁定节点-连接符蓝图与 Word 版心 $W_{\text{doc}}$ 逆向折算

#### 2.1 计算 Word 版心净宽 $W_{\text{doc}}$

页面净宽只是上限。还要查分栏、装订线、表格内边距和段落缩进。

$$W_{\text{doc}} = \text{pageWidth} - \text{marginLeft} - \text{marginRight}$$

- 例如国社科参考位置 14.80 cm。若论文实测为 14.50 cm，则按 14.50 cm 单独预测。手动指定与模板冲突时先核差异。缺模板只列假定。

#### 2.2 按实际输出区域计算字号与高度

记录画布宽、裁切区域宽、文档有效栏宽和实际插入宽。

`有效字号 = 源字号 × 实际插入宽 / 实际导出区域宽`。整页输出用画布宽，紧裁输出用裁切区域在 PPT 上的等效宽。

字号和占高依据出版要求。先减少重复、利用留白和调整行列，再看实际字形与打印效果。
- 保留画布比例时，紧裁后的实际插入宽为目标宽度乘以裁切宽占画布宽的比例。窄图建议保留占宽。
- 明确要求紧裁铺满时，实际插入宽为有效栏宽。检查放大后是否符合版面。
- 两种策略均按实际插入宽乘以最终图像高宽比估高。保存后读取 `wp:extent`，每厘米 360000 EMU。偏差超过 0.05 cm 时复查，此试验值不能替代目检。

#### 2.3 几何排布预检清单（写入 JSON 蓝图前逐项打钩）

- [ ] **反过度建造复核**：蓝图里的每一个框和每一条泳道，都能在申报书原文中找到明确文字对应；
- [ ] **窄竖条防横溢**：同层横向并列维度达 `5` 项以上时，改用宽 `1.00–1.45cm` 的 `textDirection=eaVert` 东亚竖排窄框（密集处可将相邻窄框 `y` 坐标上下错开 `0.20–0.38cm`）；
- [ ] **名实垂直同列**：顶部若横排「全局性、全程性、系统性」等总括特性词，其横坐标中心须逐一垂直对准下方所统摄的对应模块中心；
- [ ] **不断线压字遮罩**：双向箭头中段若需标注互动动词（如「回应与解释」「提供理论和经验支撑」），单独放置一枚 `fill=#FFFFFF`、`line=none` 的无边框纯白底 `rect` 压在连接符上方，不在连接符上直接填字。

---

### Step 3：用 `officecli batch` 构建原生单形状节点与双端连接符并校验

#### 3.1 以国社科章内图为例初始化画布

```bash
PPTX="proposal_framework.pptx"

officecli create "$PPTX"
officecli set "$PPTX" / --prop slideWidth=27cm --prop slideHeight=16.2cm
officecli add "$PPTX" / --type slide --prop layout=Blank --prop background=#FFFFFF
```

> 整页路线图把画布高度改为 32.4 cm。所有对象置于实际页面内，禁止越界延展。投影和窄栏另算。

#### 3.2 编写原子批处理脚本 `blueprint.json` 并一键构建

`officecli batch` 默认具备**全量原子性（Atomic Rollback）**：任一元素属性或路径有误，整批操作自动回滚，不会在幻灯片中留下残缺节点。注意两条关键语法：
1. 每个节点显式指定唯一 `name`（如 `st1`、`m_core`、`brace_1`），便于后续连接符绑定与增量修补；
2. `connector` 的 `from` 与 `to` **必须写完整幻灯片路径**（如 `"/slide[1]/shape[@name=st1]"`），不能简写为裸 `"@name=st1"`。

以下 `blueprint.json` 演示命令语法与框间挂载。按目标字体和图题复核，论文图建议将图题移至 Word。

```json
[
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "s_origin",
      "geometry": "roundRect",
      "x": "1.8cm",
      "y": "6.6cm",
      "width": "3.6cm",
      "height": "1.6cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1pt",
      "lineDash": "solid",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "18.7pt",
      "bold": "true",
      "color": "#000000",
      "align": "center",
      "valign": "middle",
      "margin": "0.1cm",
      "text": "问题提出"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "env_dim",
      "geometry": "roundRect",
      "x": "7.0cm",
      "y": "2.6cm",
      "width": "8.4cm",
      "height": "9.6cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1pt",
      "lineDash": "dashDot",
      "text": ""
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "env_tag",
      "geometry": "rect",
      "x": "7.6cm",
      "y": "2.1cm",
      "width": "4.2cm",
      "height": "0.9cm",
      "fill": "#FFFFFF",
      "line": "#000000",
      "lineWidth": "1pt",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "16.4pt",
      "bold": "true",
      "color": "#000000",
      "align": "center",
      "valign": "middle",
      "text": "多维结构转型"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "v_d1",
      "geometry": "rect",
      "x": "7.8cm",
      "y": "3.6cm",
      "width": "1.3cm",
      "height": "7.6cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1pt",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "16.4pt",
      "color": "#000000",
      "textDirection": "eaVert",
      "align": "center",
      "valign": "middle",
      "text": "制度供给维度"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "v_d2",
      "geometry": "rect",
      "x": "9.6cm",
      "y": "3.6cm",
      "width": "1.3cm",
      "height": "7.6cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1pt",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "16.4pt",
      "color": "#000000",
      "textDirection": "eaVert",
      "align": "center",
      "valign": "middle",
      "text": "资源配置维度"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "m_sub1",
      "geometry": "rect",
      "x": "11.4cm",
      "y": "4.2cm",
      "width": "3.4cm",
      "height": "1.4cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1pt",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "16.4pt",
      "color": "#000000",
      "align": "center",
      "valign": "middle",
      "text": "理论论证"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "m_sub2",
      "geometry": "rect",
      "x": "11.4cm",
      "y": "9.2cm",
      "width": "3.4cm",
      "height": "1.4cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1pt",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "16.4pt",
      "color": "#000000",
      "align": "center",
      "valign": "middle",
      "text": "经验论证"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "brace_collect",
      "geometry": "rightBrace",
      "x": "15.8cm",
      "y": "4.0cm",
      "width": "0.9cm",
      "height": "6.8cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1pt",
      "text": ""
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "s_target",
      "geometry": "flowChartTerminator",
      "x": "20.2cm",
      "y": "6.5cm",
      "width": "5.2cm",
      "height": "1.8cm",
      "fill": "none",
      "line": "#000000",
      "lineWidth": "1.25pt",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "18.7pt",
      "bold": "true",
      "color": "#000000",
      "align": "center",
      "valign": "middle",
      "text": "支持体系构建"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "connector",
    "props": {
      "name": "c_origin_env",
      "shape": "straight",
      "from": "/slide[1]/shape[@name=s_origin]",
      "to": "/slide[1]/shape[@name=env_dim]",
      "fromSide": "right",
      "toSide": "left",
      "lineWidth": "1.25pt",
      "color": "#000000",
      "headEnd": "none",
      "tailEnd": "triangle"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "connector",
    "props": {
      "name": "c_sub1_sub2",
      "shape": "elbow",
      "from": "/slide[1]/shape[@name=m_sub1]",
      "to": "/slide[1]/shape[@name=m_sub2]",
      "fromSide": "bottom",
      "toSide": "top",
      "lineWidth": "1pt",
      "color": "#000000",
      "headEnd": "triangle",
      "tailEnd": "triangle"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "connector",
    "props": {
      "name": "c_brace_target",
      "shape": "straight",
      "from": "/slide[1]/shape[@name=brace_collect]",
      "to": "/slide[1]/shape[@name=s_target]",
      "fromSide": "right",
      "toSide": "left",
      "lineWidth": "1.25pt",
      "color": "#000000",
      "headEnd": "none",
      "tailEnd": "triangle"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "mask_bi",
      "geometry": "rect",
      "x": "11.5cm",
      "y": "6.95cm",
      "width": "3.2cm",
      "height": "0.85cm",
      "fill": "#FFFFFF",
      "line": "none",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "16.4pt",
      "color": "#000000",
      "align": "center",
      "valign": "middle",
      "text": "互证与校准"
    }
  },
  {
    "command": "add",
    "parent": "/slide[1]",
    "type": "shape",
    "props": {
      "name": "fig_caption",
      "geometry": "rect",
      "x": "3.5cm",
      "y": "14.2cm",
      "width": "20.2cm",
      "height": "1.1cm",
      "fill": "none",
      "line": "none",
      "font": "Times New Roman",
      "font.latin": "Times New Roman",
      "font.ea": "宋体",
      "size": "18.7pt",
      "bold": "true",
      "color": "#000000",
      "align": "center",
      "valign": "middle",
      "text": "图1 总体研究框架与论证逻辑示意图"
    }
  }
]
```

执行批处理构建并运行四联自检（OpenXML Schema 校验 + 格式隐患扫描 + 统计核对 + 视觉快照审查）：

```bash
# 1. 原子写入全部形状与连接符
officecli batch "$PPTX" --input blueprint.json --json

# 2. Schema 合法性与版式问题扫描
officecli validate "$PPTX"
officecli view "$PPTX" issues
officecli view "$PPTX" stats

# 3. 导出静态 HTML / PNG / SVG 视觉审查（注意 svg 模式输出至标准输出，需重定向）
officecli view "$PPTX" html -o preview.html
officecli view "$PPTX" screenshot --page 1 -o preview_s1.png
officecli view "$PPTX" svg --page 1 > preview_s1.svg

# 4. 框间语义线核查 startShape 与 endShape。其他连接按角色另核。
officecli get "$PPTX" '/slide[1]' --depth 1
officecli close "$PPTX"
```

**复核连接点。** 上面的蓝图生成独立示例。核对 [连接点修正版](../examples/Yang-connections.pptx) 时，在 `ppt/slides/slide1.xml` 中同时看形状 ID 和连接点索引 `idx`。连接符 `100023` 从上框 `100003` 的底边（`idx=2`）连到下框 `100006` 的顶边（`idx=0`）。其他形状按各自的连接点核对。

用 LibreOffice 预览，放大左栏检查箭头是否穿过文字。要检查移动后的连接，在 PowerPoint 中另存副本，轻移「提出问题」框，保存并重开，查看两端是否仍贴着框边。

---

### Step 4：导出矢量 `.emf` 回嵌 Word `.docx` 并锁死图题分页

#### 4.1 导出高清晰度矢量图元文件（`.emf`）

- **课题申报书与期刊论文主用 `.emf` 矢量入稿**：放大后线条锐利、PDF 内图面文字可全文检索。
  - 若为 `G4b` 百框竖卷巨图，导出 `.emf` 前先在交付副本上将全页顶层元素打为一个总组（PowerPoint 全选组合，或用 `officecli add "$PPTX" '/slide[1]' --type group --prop shapes=1,2,3` 按顶层序号或路径成组），再导出高分辨率 `.emf`（Windows PowerPoint「另存为图片 → 增强型 Windows 元文件 `.emf`」；学术专著进入出版社付印清样阶段时，可按印前要求统一导出高分辨率裁剪 `.png`）。

#### 4.2 回嵌 `.docx` 并消除「图题跨页分离」与「双图题重复」隐患

向 Word 嵌入框图时，严格区分**内嵌图题模式**与**外置图题模式**，切勿两边同时写图题，并务必锁死段落同页属性：

1. **模式 A（PPT 画布底部已内嵌 `18pt` 图题，重大课题标书常用）**：
   - Word 正文引图段删繁就简，仅保留「本课题的研究思路请见图X。」（不要把图面左栏四阶段名称再用引号长句复述一遍）；
   - 插入图片段后，**不再在 Word 正文重复添加外置图题段**。
2. **模式 B（PPT 画布不写图题、由 Word 段落承载图题，论文与专著常用）**：
   - 给承载图片的段落设置 `keepNext=true`（与下一段同页，防止图片留在页底、图题掉到下页页首），给紧随其后的图题段设置 `keepLines=true`：

```bash
DOCX="proposal.docx"

# 1. 在目标引图段（例如 /body/p[42]）后新建居中图片段，开启 keepNext=true 锁死下接图题
officecli add "$DOCX" /body --type paragraph --after '/body/p[42]' \
  --prop align=center --prop keepNext=true --prop spaceBefore=6pt --prop spaceAfter=2pt

# 2. 以下针对已确认要在 14.8 cm 栏位铺满的图，窄图按 Step 2 另算。
officecli add "$DOCX" '/body/p[43]' --type image \
  --prop src=fig1_framework.emf --prop width=14.8cm --prop alt="图1 总体研究框架图"

# 3. 紧接图片段添加 Word 外置图题段
officecli add "$DOCX" /body --type paragraph --after '/body/p[43]' \
  --prop text="图1 总体研究框架图" --prop align=center \
  --prop font.ea=宋体 --prop font.latin="Times New Roman" --prop size=10.5pt \
  --prop bold=true --prop keepLines=true --prop spaceAfter=8pt

# 4. 校验文档结构并刷盘释放
officecli validate "$DOCX"
officecli view "$DOCX" issues
officecli close "$DOCX"
```

保存重开 Word 工作副本。核对图片稿次、图题、表题和邻接正文，在修订显示与另存后接受修订两种状态分别查看。含 `w:pPr/w:rPr/w:del` 的段末若跨样式合并，检查合并链。保留同样式正常修订。

---

## 二、新建课题申报书直出 `.pptx` 即拷即用提示词模板（3 套）

> 模板以原文为准，参数按实际目标核对。所有模板还需通过第五节的交付核验。

### 模板 ①：80+ 页重大课题投标书 · 整页竖卷总体/子课题技术路线图（`G4b`）

```text
切换到 yang-ppt-framework，并配合 officecli 为申报书《{proposal.docx}》中的「{目标章节，如：二、总体研究思路与技术路线 / 子课题二技术路线}」绘制一份原生可编辑的「一框一线」整页竖版路线图 `{roadmap_g4b.pptx}`。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下四步执行并交付：
1. 精读与剥离：用 `officecli view` 和 `officecli get` 读取《{proposal.docx}》大纲、版心净宽 W_doc 与目标章节全文。先把数据库清单、具体变量指标、访谈提纲与成员分工剥离为表格建议，只将核心研究阶段、概念维度、因果剥离机制与正文明确写到的研究方法纳入路线图；执行四级抽词压缩（中文框词长聚焦 4–6 字，常规方法去掉冗余“法”字，词条与正文小标题逐字一致）。
2. 国社科版式参考为 27.00 × 32.40 cm，主次字号 18.7 / 16.4 pt。按实际栏位核算图题与总高度。简练的方法栏保留。框数由正文决定。
3. 以原生节点和框间双端绑定线构建，检查作用域、调节落点和装饰遮挡。
4. 双重校验交付：依次运行 `officecli validate "{roadmap_g4b.pptx}"`、`officecli view "{roadmap_g4b.pptx}" issues`、`officecli view "{roadmap_g4b.pptx}" stats` 与 `officecli view "{roadmap_g4b.pptx}" html -o preview_g4b.html` 自检，确认零报错、零画布外残留废框后执行 `officecli close "{roadmap_g4b.pptx}"`，输出生成文件的路径、W_doc 缩放核算表与图文剥离说明。
```

### 模板 ②：申报书章内局部横图 / 因果机制与概念关系图（`G4c` / `G1`）

```text
切换到 yang-ppt-framework，并配合 officecli 为文稿《{proposal.docx}》中的「{目标小节，如：核心概念界定 / 五个子课题内在逻辑关系 / 第X节理论分析机制}」绘制一份原生可编辑的横向「一框一线」框图 `{mechanism_g4c.pptx}`。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下规程执行并交付：
1. 先定位原文和目标 Word 栏宽，逐条核对关系、证据与适用章节。不添加悬空理论框或无依据的方法栏。
2. 国社科章内图参考画布 27.00 × 16.20 cm，字号 18.7 / 16.4 pt。论文按实际栏宽另算。并列项和竞争假设用对等分支。调节箭头指向指定路径。交互项才用乘号。
3. 构建可编辑对象，按角色检查连接线，复核几何、术语与题注，核验 PowerPoint 拖动及 Word 实插。
```

### 模板 ③：5 页选题推荐表 / 一般课题与结项报告单页总框架图（`G4a`）

```text
切换到 yang-ppt-framework，并配合 officecli 为短篇课题文档《{topic_table.docx}》（如 5 页选题推荐表 / 一般课题申报书 / 结项总报告）绘制一份单页总体研究框架图 `{framework_g4a.pptx}`。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下规程执行并交付：
1. 精读短表与抽取对称词条：用 `officecli` 读取《{topic_table.docx}》全文与版心净宽 W_doc。针对短篇文档“以单张总图承载核心框架与思路”的特点，按 `G4a` 单页总图档位规划（有字框 66–81 个，总形状 90–109 个；若原文结构本就精简则按实际信息量收紧，绝不凑框数），将分节长句提纯为 4–6 字对称短词，末端 5–7 项平行政策细目合并入单个多行 `roundRect` 配 `leftBrace`。
2. 近方包络与名实对位：包络控在约 27.8cm × 24.4–28.1cm 近方比例；主框设 16pt、列头 20pt、总标题 24pt 宋体 + Times New Roman（核验缩入 Word 版心后 `pt_eff >= 8.5pt`）。配色按 `{课题汇报功能色：深蓝顶标 #0070C0 + 浅黄列头 #FAFFDA + 亮蓝虚框 #00B0F0 + 暗红重点词 #9E0848 / 纯黑白单色印刷版}` 执行；若顶部横排抽象总括特性词，其横坐标必须逐一垂直对准下方所统摄的子模块；横向并列拥挤处启用 1.0–1.45cm 宽 `eaVert` 窄竖框上下错位 0.20–0.38cm 排布；仅当原文写明研究方法时在右侧用 `leftBrace` 括接方法列。
3. 原子构建与清场校验：用 `officecli batch` 构建单形状节点与双端绑定连接符，运行 `officecli validate "{framework_g4a.pptx}"`、`officecli view "{framework_g4a.pptx}" issues` 与 `officecli view "{framework_g4a.pptx}" html -o preview_g4a.html` 自检，确认画布外零停靠废框、Pictures=0 后执行 `officecli close "{framework_g4a.pptx}"` 交付。
```

---

## 三、人机协同迭代修改 `.pptx` 实战指南（三大高频返修场景）

先在有版本号的工作副本改稿。核对旧页和修订页差异，再导出仅含拟交付页的版本。

### 场景 1：审图人在 PPTX 画布直接添加红字 / 文本框批注

**典型表现**：审图人打开 `.pptx`，直接在原图旁侧或病灶节点上方拉出红色文字框（`#FF0000`）或普通说明框（例如：「这个观念词我无法单独改动，请放到框内」「中间两列太挤，连线缩短」「因果箭头方向反了」「多元支持主体部分不要」「另外再做一页去掉顶层三大理论框的图看看」）。

**标准五步演进操作流**：

1. **全量摸底幻灯片结构、红字批注框与旧组合状态**：
   ```bash
   PPTX="proposal_framework.pptx"

   # 列出 S1 全部顶层元素坐标、文本、颜色与连接符挂载端点
   officecli get "$PPTX" '/slide[1]' --depth 1

   # 定向筛查所有红字批注框与组合框
   officecli query "$PPTX" 'shape[color=#FF0000]'
   officecli query "$PPTX" 'group'
   ```
2. **保留 `S1` 原批注页不动，用 `--from` 克隆 `S2` / `S3` 梯度比选页**：
   **铁律：永远保留带人类原始批注的 `/slide[1]` 作为卷首基准档案**，克隆出 `/slide[2]`（方案 A）与 `/slide[3]`（方案 B，如「折线版 vs 大括号归拢版」或「含理论顶框版 vs 纯净机制版」）供审图人同屏拍板：
   ```bash
   officecli add "$PPTX" / --from '/slide[1]'   # 克隆得到 /slide[2]
   officecli add "$PPTX" / --from '/slide[1]'   # 按需克隆得到 /slide[3]
   ```
3. **在改版页解组锁死元素（`grpSp=0`）并移除克隆过来的红字批注框**：
   ```bash
   # 若旧图含 group 组合导致文字锁死无法单选，先解组还原为幻灯片绝对坐标
   officecli set "$PPTX" '/slide[2]/group[1]' --prop ungroup=true

   # 在 S2 上删去克隆过来的红字审改说明框（S1 原件仍完整保留该批注）
   officecli remove "$PPTX" '/slide[2]/shape[@id=100005]'
   ```
4. **按稳定 `@id=` 或 `@name=` 精准实施外科手术**：
   - **无框死文字改独立实线框**：
     ```bash
     officecli set "$PPTX" '/slide[2]/shape[@id=100012]' \
       --prop geometry=roundRect --prop fill=none --prop line=#000000 --prop lineWidth=1pt
     ```
   - **确认方向并重绑框间连接线**。只有原文或作者修订明确要求时才反转方向。
     ```bash
     officecli set "$PPTX" '/slide[2]/connector[@id=100028]' \
       --prop from='/slide[2]/shape[@id=100014]' --prop to='/slide[2]/shape[@id=100011]' \
       --prop fromSide=right --prop toSide=left
     ```
   - **顶排总括特性词垂直对位纠偏**：读取下层各业务模块的横坐标中心 $x_c = x + w/2$，用 `officecli set` 调整顶排特性词顺序与 `x` 值，做到上下「名实同列」。
5. **多页并排缩略图核验**：
   ```bash
   officecli validate "$PPTX"
   officecli view "$PPTX" screenshot --page 1-3 --grid 3 -o compare_variants.png
   officecli close "$PPTX"
   ```

---

### 场景 2：审图人在 Word `.docx` 添加审稿批注或 `<w:ins>` / `<w:del>` 修订留痕

**典型表现**：合作者或导师直接在申报书/论文 `.docx` 上开启修订模式改了各级标题、删掉了某段冗余方法报菜名或某张重复配图，或用批注提问：「图3中的“文化交融”是否应与第一节标题一致改为“文化交际”？」「全文统一为“家庭支持政策体系”，注意词序区别」。

**标准四步文图同步流**：

1. **自动抓取全部未解决批注与插入/删除修订**：
   ```bash
   DOCX="proposal_revised.docx"

   # 列出所有未标为已解决的审稿批注及其锚定段落路径（anchoredTo）
   officecli query "$DOCX" 'comment[done=false]'

   # 列出所有修订插入（w:ins）与修订删除（w:del）词条及所在段落（revision.nativePath）
   officecli query "$DOCX" 'revision[revision.type=ins]'
   officecli query "$DOCX" 'revision[revision.type=del]'
   ```
2. **回读锚定段落与最新标题树，锁死定稿标准词**：
   ```bash
   officecli get "$DOCX" '/body/p[@paraId=1A2B3C4D]' --depth 2
   officecli view "$DOCX" outline
   ```
3. **在工作副本中同步词条与结构**
   原页保留作对照，修改克隆页并核验每个词条和箭头。
   ```bash
   officecli add "$PPTX" / --from '/slide[1]'
   officecli set "$PPTX" '/slide[2]' --find "文化交融" --replace "文化交际"
   officecli set "$PPTX" '/slide[2]' --find "家庭政策支持体系" --replace "家庭支持政策体系"
   ```
4. **回更 `.emf` 与顺移图号**：若 `.docx` 中 `<w:del>` 删除了某张重复结构图，同步更新主干 PPT 图题框中的 `图X-Y` 编号、重导 `.emf` 替换 Word 旧图，并核查正文所有「见图X」引用编号无错位。

---

### 场景 3：响应口头 / 微信指令（「中间太挤 / 进 Word 字太小 / 砍掉某模块」）

面对口头或微信发来的简短直觉反馈，按下列**几何诊断动作 + 删改收口四联检**精准落地：

#### 1. 中间拥挤或插入后字太小

- 核查实际插入宽度、紧裁策略、过长文本与非必要列，先找出引入问题的步骤。
- **第二步四招腾空间**：
  1. 重复信息移表。减少宽度浪费，调整空白，避免调节线穿越其他路径。
  2. **过宽单列改双行折行**：把占宽过大的次要列（如单行 8 字横框）改为两行窄框，把省出的横向与纵向余量让给拥挤的核心中列；
  3. **局部双列子网格**：当某一母类分支单独膨胀到 `8–9` 个并列框（其余分支仅 `2–3` 框）时，将该分支排成紧凑局部双列子网格防纵向冲出画布底边；若后续奉命把该分支拆成独立专题图，纵向空间充裕后立即恢复标准等宽单列；
  4. 核对导出后的有效字号、实际插入尺寸及各项关系范围。

#### 2. 「砍掉某模块 / 删掉某国案例 / 精简某分支」——必过「删改收口四联检」

每次从图上删减模块或改名后，在运行 `officecli validate` 前逐项执行以下四道清扫，杜绝「改出新硬伤」：

| 联检项 | 高发事故原型 | `officecli` 排查与清扫动作 |
|---|---|---|
| **① 父框统称数字联动** | 子分支删去 1 个国家或 1 个维度后，上游总括框仍写着「共选取9个国家」「四大机制」，出现「写九列八」数字失配 | 运行 `officecli query "$PPTX" 'shape:contains("个")'` 及检索「两/三/四/五/六/七/八/九」，将父框统称数字与现存子节点数严格对齐 |
| **② 失偶对偶词清理** | 按意见整组砍掉「支持主体（政府/企业/社会/社区）」后，原配对端仍残留孤立的「支持客体」标签，语义悬空 | 检查被删概念是否存在「主体/客体」「供给/需求」「内生/外生」配对签，对失偶标签执行 `officecli remove` 或改写为自足名词 |
| **③ 孤立标点与半成品占位符清零** | 修改带引号的模块名后，画布上遗留两个独立的左右引号小框（`“` / `”`），或角落残留草稿期未填完的 `功能（……）` | 运行 `officecli get "$PPTX" '/slide[2]' --depth 1` 逐行扫视短文本形状与 `officecli query "$PPTX" 'shape:contains("……")'`，删净孤立标点框与残余省略号 |
| **④ 画布外残留和图片** | 备份框或意外图片会改变裁切尺寸 | 按该页真实宽高检查边界，保留获准统计图，移除无关停靠框 |

收口校验命令：

```bash
officecli validate "$PPTX"
officecli view "$PPTX" issues
officecli view "$PPTX" stats
officecli view "$PPTX" html -o preview_cleaned.html
officecli close "$PPTX"
```

---

## 四、人机协同迭代修改即拷即用提示词模板（3 套）

### 修订模板 A：响应 PPTX 画布红字 / 文本框批注（保留 `S1` + 克隆多档方案）

```text
切换到 yang-ppt-framework，配合 officecli 审读并修改 `{framework.pptx}`。审图人已在第 1 页画布上直接添加了红字/文本框修改意见。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下步骤执行：
1. 用 `officecli get "{framework.pptx}" '/slide[1]' --depth 1` 与 `officecli query "{framework.pptx}" 'shape[color=#FF0000]'` 完整提取第 1 页所有批注内容及其指向的节点/连接符，先列出逐条修改清单。
2. 保持 `/slide[1]` 原批注页一字不动作为基准留档！用 `officecli add "{framework.pptx}" / --from '/slide[1]'` 克隆出 `/slide[2]`（若批注涉及“另做一个简版/去理论框版”或“折线 vs 大括号对比”，再克隆 `/slide[3]` 做梯度方案）。
3. 在修订页移除已处理的批注，未决意见另记录。按角色检查连接。
4. 清扫交付副本，检查源稿与目标 Word 版面，再验证实际拖动、重开和题注。
```

### 修订模板 B：响应 Word `.docx` 批注与 `<w:ins>` / `<w:del>` 修订同步改图

```text
切换到 yang-ppt-framework，配合 officecli 将审校稿《{proposal_revised.docx}》中的 Word 批注与修订留痕同步更新至主干框图 `{framework.pptx}`。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下步骤执行：
1. 对《{proposal_revised.docx}》运行 `officecli query "{proposal_revised.docx}" 'comment[done=false]'`、`officecli query "{proposal_revised.docx}" 'revision[revision.type=ins]'`、`officecli query "{proposal_revised.docx}" 'revision[revision.type=del]'` 及 `officecli view "{proposal_revised.docx}" outline`，定位所有涉及章节标题改名、核心术语统一、方法删减或配图增删的修订点。
2. 按稿次配对，在工作副本克隆对应图页，按已确认修订更新图中术语与章际关系。
3. 执行「删改收口四联检」，运行 `officecli validate "{framework.pptx}"` 与 `officecli view "{framework.pptx}" issues` 确认零错误后刷盘 `officecli close "{framework.pptx}"`，并给出需同步替换回《{proposal_revised.docx}》的图片清单、防图题跨页（`keepNext=true`）设置建议及正文引图编号核对表。
```

### 修订模板 C：响应口头 / 微信反馈瘦身排挤（「中间太挤 / 字太小 / 砍模块」）

```text
切换到 yang-ppt-framework，配合 officecli 修改 `{framework.pptx}` 的第 `{N}` 页。刚收到的审图反馈如下：
「{在此粘贴微信或口头反馈原话，例如：中间两列太挤了，复制到 Word 里字太小看不清；另外把左下角四个支持主体砍掉，精简一下交叉箭头}」

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下步骤执行：
1. 保留原第 `{N}` 页不动，用 `officecli add "{framework.pptx}" / --from '/slide[{N}]'` 克隆新页实施修改。
2. 重复明细移表。保留限定词、分组与单位。检查框间语义线、调节线和分隔线，按实际导出策略核算有效字号。
3. 复核总数、配对术语、遗留标点、越界对象以及所有获准图片的用途与重建来源。
4. 运行 `officecli validate "{framework.pptx}"`、`officecli view "{framework.pptx}" issues` 与 `officecli view "{framework.pptx}" html -o revised_preview.html` 核验通过后执行 `officecli close "{framework.pptx}"`，汇报前后外接尺寸 `W_union`、连接符数量变化与等效字号提升结果。
```

---

## 五、交付前按真实稿件验收

> 结构验证、生成验收册、实际入稿和人工复述分别记录。列出未核验项。

### 1. 核对画布、目标宽度和字号

以下为国社科参考起点。紧裁和实际占宽影响字号，按第二步复算。
- 整页图约 27.00 × 32.40 cm，另为图题预留空间。
- 章内图约 27.00 × 16.20 cm。检查是否挤压正文，窄统计图保留占宽。
- **字号与纯黑规制**：仅保留 **`18.7 pt`**（锚点/主标题，入 Word 等效 `10.25 pt`）和 **`16.4 pt`**（正文与节点，等效 `8.99 pt`）两档；高密时间轴特例允许 `16.0 / 14.0 pt + spc=-150`；全页锁定 `宋体 + Times New Roman`、纯黑 `#000000`、`noFill`（仅压线签填 `#FFFFFF`）；密排子容器标题可从 `18.7pt` 粗体降为 **`16.4pt` 粗体**防抢主重。

### 2. 「不缩字号、以宽换高」纵向压扁三步法

1. **横向拉满边界**：将最外侧框推至 `x ∈ [0.05, 26.90] cm`，尽量消除因框窄产生的 `3–4` 行折行；
2. **四向内边距归零**：在 `<a:bodyPr>` 显式设置 `lIns="0" tIns="0" rIns="0" bIns="0"`；
3. **施加负字距 `spc`**：在 `<a:rPr>` 设置 `spc="-20"` 至 `"-185"` 压缩行内字符间距、合并折行，实测可降高 **`32.8%–43.0%`**。

### 3. `12-05` 终稿微雕与自动化 Word 门禁

以下国社科专名和符号仅适用于该项目。
- **隔字符**：并列短语紧贴 `·` 分隔（超宽通栏横幅除外）、`｜` 表定位、`×` 表耦合、`→` 表微传导；**同一框内并列词折行时，上一行尾必挂 `·`**；生命历程起止加 `- … +`；
- **专名与符号**：所有 `十五五` 必加中文双引号 **`“十五五”`** 并微加宽文本框 `0.45 cm`；复杂符号 `⇄` 拆成独立小框免撑乱宋体行距；删去多余短分隔线；
- 下例中 `FIGURE_SKILL` 为配套工程目录，14.80 只适用于已核目标宽度。需要时按工程版说明使用 `--from-docx` 或附加 `--policy`。

```bash
python3 "$FIGURE_SKILL/scripts/pptx_word_gate.py" deliverable.pptx --word-width-cm 14.80 --out-dir ./gate_out --render-word-proof
```

验证缺失时列为未核验。阅读报告中的错误、提示与例外。用 PowerPoint 副本改字、拖动、保存重开并查连接跟随。用 Word 副本核对实插、图题分页、相邻表格和修订显示。遮住图题让读者复述开头的问题，记录未决歧义。
