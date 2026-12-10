# 从 Word 课题申报书到原生可编辑「一框一线」PPTX 及人机协同精修实战手册

> **End-to-End Word-to-PPTX Playbook & Human-in-the-Loop Iterative Revision Guide (`yang-ppt-framework` + `officecli`)**
>
> 本手册面向两个核心实战问题：
> 1. **从零成图**：拿到一份全新的课题申报书（`.docx` / `.doc`）或论文初稿时，如何调度 `yang-ppt-framework` 配合 `officecli`，让 AI Agent 生成既紧扣原文论证逻辑、又延续成熟视觉规范的原生可编辑「一框一线」`.pptx`（纯 `p:sp` 形状 + `p:cxnSp` 连接符，零位图、零 SmartArt 碎片），并高质量回嵌 Word；
> 2. **人机精修**：初版 `.pptx` 生成后，面对幻灯片画布红字批注、Word 审稿批注/修订留痕（`<w:ins>` / `<w:del>`）或微信/口头改图意见，如何零破坏、可追溯地完成多轮迭代修改。

---

## 零、前置准备与四条全局护栏

### 1. 工具与格式准备

- **技能与 CLI 依赖**：确保当前 Agent 已挂载 `yang-ppt-framework`（负责构图分流、减法纪律与物理参数折算）与 `officecli`（负责 `.docx` / `.pptx` 原生 OpenXML 读写与结构校验，可通过 `officecli --version` 验证）。
- **旧版二进制 `.doc` 预处理**：若原始申报书为早期 `.doc` 二进制格式，先在 Microsoft Word 中另存为 `.docx`，或通过命令行无损转换后再交由 `officecli` 解析：
  ```bash
  soffice --headless --convert-to docx proposal.doc
  ```
- **长会话驻留刷新原则**：`officecli` 默认启用内存驻留加速；在将 `.pptx` 或 `.docx` 交给外部程序（PowerPoint、Word、PDF 导出器或 Git 提交）读取前，务必执行一次 `officecli close <file>`（或 `officecli save <file>`）确保改动完整落盘。

### 2. 四条全局护栏（基于 v0.2 跨项目盲评实证校准）

1. **原文结构忠实度优先于预设模板参数**：框图骨架严格服从申报书正文真实写出的章节层次、核心概念与传导方向；**原文未写的模块（如未提及的研究方法栏、泛化「政府/企业/社会/社区」四主体套话、政策工程口号、双向反馈回路或悬空宏大理论顶帽）一律不加**。
2. **真原生「一框一线」工程底线**：所有概念节点用单个原生几何形状 `p:sp`（`rect`、`roundRect`、`flowChartTerminator`、`ellipse`）一体成框承载文字，常规交付页保持全页解组（`grpSp=0`）；所有时序/因果传导用原生连接符 `p:cxnSp`（`elbow` 即 `bentConnector3`、`straight` 即 `straightConnector1`、`curve` 即 `curvedConnector3`）双端绑定起止框，**连接符自身带字数恒为 `0`**；无时序分类归拢优先采用 `p:sp` 中的 `leftBrace`、`rightBrace`、`leftBracket`、`bracketPair` 替代多对多交叉箭头。
3. **终点版心反推字号与包络宽度**：动笔前先读取 Word 版心净宽 $W_{\text{doc}}$，按逆向缩放公式锁定 PPT 内容外接总宽 $W_{\text{union}}$ 与字号 $\text{pt}_{\text{ppt}}$，确保缩印入稿后的等效字号 $\text{pt}_{\text{eff}} \ge 8.5\text{pt}$，单页显式字号控制在 `3` 档以内。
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
| **`G4b` 重大标书整页竖卷路线图** | 80+ 页重大课题投标书的「总体研究思路与技术路线图」或各子课题整页路线图 | 有字框 `67–111`（总 `sp` `99–156`） | 纵向破界竖卷（宽 `38.65–41.87cm` × 高 `44.63–60.48cm`）；纯黑白 `noFill`；主框 `22pt`、中栏分节横幅 `24pt`（`21.05×1.15cm`）、底嵌图题 `18pt` 宋体 | 仅在原文明确交代各阶段方法时，于右侧设等高贯通「研究方法」泳道（宽 `3.70–5.30cm`），逐行对位中栏研究难点 |
| **`G4a` 5页选题表 / 一般课题单页总图** | 5 页重大选题推荐表、一般/重点课题单页总体框架图、结项总报告总图（另含汇报分章子图） | 单页总图有字框 `66–81`（总 `sp` `90–109`）；分章子图有字框 `20–50`（总 `sp` `21–53`） | 总图近方微竖（宽约 `27.80cm` × 高 `24.41–28.11cm`）；支持汇报功能色（深蓝标题底 `#0070C0`、浅黄列头 `#FAFFDA`、亮蓝虚框 `#00B0F0`、暗红重点 `#9E0848`）或黑白单色；主框 `16pt`、栏头 `20–24pt` 宋体 | 若原文含方法设计，右侧用 `leftBrace` 括接方法列；5 页短表因正文无法展开，允许总图承担较完整的模块与思路交代 |
| **`G4c` 标书章内局部横图** | 申报书章内「核心概念多维释义图」「认识论递进阶梯图」「子课题咬合闭环图」 | 有字框 `12–22`（总 `sp` `14–26`） | 扁平横版（宽 `24.71–34.73cm`）；纯黑白 `noFill`；显式字号 `16–20pt` 宋体（底嵌 `18pt` 图题） | **不设左右阶段栏与右侧方法泳道**；聚焦单一命题的概念拆解或子课题逻辑关系 |
| **`G1` 因果机制图与理论综述图** | 期刊论文或申报书理论推演节的「多维因果机制图」「多流派文献映射图」 | 有字框中位 `21`（常见 `14–32`，总 `sp` 定稿常见 `9–61`） | 横向扁宽（常见宽 `21.52–28.10cm`，宽高比约 `1.68`）；默认黑白 `noFill` + `16–22pt` 宋体 | **无右侧方法泳道、无顶栏设问句**；剥离悬挂生硬的宽泛理论背景框，多支汇聚用 `leftBrace` + `dashDot` 虚框降噪 |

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

由 Step 1 `officecli get "$DOCX" /` 读取的页面宽度与左右页边距计算插图可用净宽：

$$W_{\text{doc}} = \text{pageWidth} - \text{marginLeft} - \text{marginRight}$$

- 标准中文 A4 竖版单栏（页宽 `21.00cm`，左右页边距 `3.18cm` 或 `3.00cm`）：$W_{\text{doc}} \approx 14.64\text{–}15.00\text{cm}$（窄边距开题或报告页可扩至 `16.29cm`）。

#### 2.2 逆向折算 PPT 字号 $\text{pt}_{\text{ppt}}$ 与包络上限 $W_{\text{union}}$

PPT 图稿导出后按版心等比缩印进 Word，读者看到的真实字号为：

$$\text{pt}_{\text{eff}} = \text{pt}_{\text{ppt}} \times \frac{W_{\text{doc}}}{W_{\text{union}}}$$

**硬性可读底线**：主框文字缩印后 $\text{pt}_{\text{eff}} \ge 8.5\text{pt}$（推荐落在 `8.5–11.5pt` 舒适区），且单页显式字号档位不超过 `3` 档：
- **章内局部横图 / 论文机制图（`G4c` / `G1`）**：将内容外接总宽 $W_{\text{union}}$ 控在 `21.5–28.0cm`；按 $W_{\text{doc}} = 14.8\text{cm}$ 计，缩放比为 `0.53–0.69`，主框设 **`18pt` 或 `20pt` 宋体**（辅框 `16pt`），缩印后等效 `9.5–12.4pt`。
- **5 页选题表 / 一般课题总图（`G4a`）**：$W_{\text{union}} \approx 27.8\text{cm}$，缩放比约 `0.53`，主框设 **`16pt` 宋体**、列头 `20pt`、顶标 `24pt`，缩印后主框等效约 `8.5pt`。
- **重大标书整页竖卷（`G4b`）**：$W_{\text{union}} \approx 38.7\text{–}41.9\text{cm}$，缩放比约 `0.35–0.39`，主框须逆向放大至 **`22pt` 宋体**、中栏分节横幅 **`24pt`**、底嵌图题 `18pt`（若缩入 `16.29cm` 宽版心，`22pt` 等效 `8.56pt`；若缩入 `14.65cm` 常规版心，尽量将包络总宽收紧至 `38.5cm` 以内）。

#### 2.3 几何排布预检清单（写入 JSON 蓝图前逐项打钩）

- [ ] **反过度建造复核**：蓝图里的每一个框和每一条泳道，都能在申报书原文中找到明确文字对应；
- [ ] **窄竖条防横溢**：同层横向并列维度达 `5` 项以上时，改用宽 `1.00–1.45cm` 的 `textDirection=eaVert` 东亚竖排窄框（密集处可将相邻窄框 `y` 坐标上下错开 `0.20–0.38cm`）；
- [ ] **名实垂直同列**：顶部若横排「全局性、全程性、系统性」等总括特性词，其横坐标中心须逐一垂直对准下方所统摄的对应模块中心；
- [ ] **不断线压字遮罩**：双向箭头中段若需标注互动动词（如「回应与解释」「提供理论和经验支撑」），单独放置一枚 `fill=#FFFFFF`、`line=none` 的无边框纯白底 `rect` 压在连接符上方，不在连接符上直接填字。

---

### Step 3：用 `officecli batch` 构建原生单形状节点与双端连接符并校验

#### 3.1 初始化标准宽屏画布（`33.87 × 19.05 cm`）

```bash
PPTX="proposal_framework.pptx"

officecli create "$PPTX"
officecli set "$PPTX" / --prop slideWidth=33.87cm --prop slideHeight=19.05cm
officecli add "$PPTX" / --type slide --prop layout=Blank --prop background=#FFFFFF
```

> **竖卷坐标说明**：绘制 `G4b` 百框竖卷时，`officecli` 支持直接在 `33.87×19.05cm` 标准宽屏上向负坐标或下界延展（如 `y=-18cm` 至 `y=40cm`），也支持用 `slideWidth=42cm --prop slideHeight=60cm` 设为全包络可视画布。

#### 3.2 编写原子批处理脚本 `blueprint.json` 并一键构建

`officecli batch` 默认具备**全量原子性（Atomic Rollback）**：任一元素属性或路径有误，整批操作自动回滚，不会在幻灯片中留下残缺节点。注意两条关键语法：
1. 每个节点显式指定唯一 `name`（如 `st1`、`m_core`、`brace_1`），便于后续连接符绑定与增量修补；
2. `connector` 的 `from` 与 `to` **必须写完整幻灯片路径**（如 `"/slide[1]/shape[@name=st1]"`），不能简写为裸 `"@name=st1"`。

下面是一份可直接运行的章内研究框架图最小完整 `blueprint.json` 示例（覆盖单形状实线框、`dashDot` 点划虚框容器、`eaVert` 竖排窄框、`rightBrace` 大括号、`#FFFFFF` 白底无框压线签、底嵌 `18pt` 图题及双端挂载 `elbow` / `straight` 连接符）：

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
      "size": "18pt",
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
      "size": "16pt",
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
      "size": "16pt",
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
      "size": "16pt",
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
      "size": "16pt",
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
      "size": "16pt",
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
      "size": "18pt",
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
      "size": "14pt",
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
      "size": "18pt",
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

# 4. 核查全部连接符均已双端挂载（均带 startShape 与 endShape）并落盘释放驻留
officecli get "$PPTX" '/slide[1]' --depth 1
officecli close "$PPTX"
```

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

# 2. 嵌入矢量 .emf（宽度严格对齐 Step 2 测算的版心净宽 W_doc，如 14.8cm）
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

---

## 二、新建课题申报书直出 `.pptx` 即拷即用提示词模板（3 套）

> **v0.2 盲评实证提示**：在跨项目双模型盲评中发现，若提示词未显式声明「原文优先于模板参数」，高推理模型或长上下文会话容易受重大标书重型样例牵引，给短小章节强加研究方法泳道或工程口号，或将技能内部编号带入输出。以下三套模板均已内置经实证校准的反过度建造护栏，复制后仅需替换花括号 `{...}` 中的文件路径与目标章节即可直接运行。

### 模板 ①：80+ 页重大课题投标书 · 整页竖卷总体/子课题技术路线图（`G4b`）

```text
切换到 yang-ppt-framework，并配合 officecli 为申报书《{proposal.docx}》中的「{目标章节，如：二、总体研究思路与技术路线 / 子课题二技术路线}」绘制一份原生可编辑的「一框一线」整页竖版路线图 `{roadmap_g4b.pptx}`。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下四步执行并交付：
1. 精读与剥离：用 `officecli view` 和 `officecli get` 读取《{proposal.docx}》大纲、版心净宽 W_doc 与目标章节全文。先把数据库清单、具体变量指标、访谈提纲与成员分工剥离为表格建议，只将核心研究阶段、概念维度、因果剥离机制与正文明确写到的研究方法纳入路线图；执行四级抽词压缩（中文框词长聚焦 4–6 字，常规方法去掉冗余“法”字，词条与正文小标题逐字一致）。
2. 锁定 G4b 蓝图与逆向字号：按 G4b 重大标书竖卷规制控制规模（有字框约 67–111 个，总形状 99–156 个，严禁突破 160 框上限）；包络宽控在 38.65–41.87cm、高 44.63–60.48cm；纯黑白无彩填（`fill=none`）；主框 22pt、中栏分节横幅 24pt（21.05×1.15cm）、底嵌图题 18pt（宋体 + Times New Roman），并按 `pt_eff = pt_ppt * (W_doc / W_union)` 验算缩印等效字号。仅当原文明确写出各阶段方法时，在右侧设等高贯通「研究方法」泳道（宽 3.70–5.30cm）并与中栏难点逐行同高对位；同层并列达 5 项以上处改用 1.0–1.45cm 宽 `textDirection=eaVert` 竖排窄框。
3. 原子构建原生一框一线：通过 `officecli batch` 生成全部单形状 `p:sp` 节点与双端挂载（`from`/`to` 指向明确 `@name=`）的 `elbow`/`straight` 原生连接符 `p:cxnSp`（连接符自身零文字；双向互动注记用 `fill=#FFFFFF, line=none` 白底遮罩框压线；无时序归拢用 `leftBrace`/`rightBrace` 或 `dashDot` 虚框容器）；全程零位图、零 SmartArt。
4. 双重校验交付：依次运行 `officecli validate "{roadmap_g4b.pptx}"`、`officecli view "{roadmap_g4b.pptx}" issues`、`officecli view "{roadmap_g4b.pptx}" stats` 与 `officecli view "{roadmap_g4b.pptx}" html -o preview_g4b.html` 自检，确认零报错、零画布外残留废框后执行 `officecli close "{roadmap_g4b.pptx}"`，输出生成文件的路径、W_doc 缩放核算表与图文剥离说明。
```

### 模板 ②：申报书章内局部横图 / 因果机制与概念关系图（`G4c` / `G1`）

```text
切换到 yang-ppt-framework，并配合 officecli 为文稿《{proposal.docx}》中的「{目标小节，如：核心概念界定 / 五个子课题内在逻辑关系 / 第X节理论分析机制}」绘制一份原生可编辑的横向「一框一线」框图 `{mechanism_g4c.pptx}`。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下规程执行并交付：
1. 档位锁定与减法筛查：用 `officecli` 读取《{proposal.docx}》版心净宽 W_doc 与目标小节原文。按章内局部横图 `G4c`（有字框 12–22 个，总形状 14–26 个）或单节因果机制图 `G1`（有字框常见 14–32 个）严控体量，切忌套用百框竖版三泳道模板——不设左右阶段栏与右侧方法泳道，不强加顶栏设问句，剔除正文中具体百分比数字；若顶层宽泛背景理论在具体机制中悬挂生硬，在第 1 页输出剥离悬空理论框的纯净版，按需在第 2 页附带含理论框备选版。
2. 版心折算与拓扑降噪：画布采用 33.87×19.05cm 宽屏，内容包络总宽 W_union 控在 21.5–30.0cm 内，主框设 18–20pt（辅框 16pt）宋体 + Times New Roman，确保缩入 Word 单栏版心后 `pt_eff >= 9.0pt` 且全页显式字号不超过 3 档。每个节点单形状一体成框、全页解组（`grpSp=0`，黑白 `fill=none` + `1pt` 实线）；遇到 3 支以上并列子维度汇向下游或纯概念拆解时，用 `leftBrace`/`rightBrace`/`bracketPair` 或 `dashDot` 点划线虚框替代多对多交叉箭头。
3. 原子构建与校验：用 `officecli batch` 一次性写入节点与双端绑定的 `elbow`/`straight` 连接符（连接符零文字），运行 `officecli validate "{mechanism_g4c.pptx}"`、`officecli view "{mechanism_g4c.pptx}" issues` 与 `officecli view "{mechanism_g4c.pptx}" screenshot --page 1 -o preview_mech.png` 核验无重叠、无断线、零位图后执行 `officecli close "{mechanism_g4c.pptx}"` 交付。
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

初版 `.pptx` 交付审阅后，人类审图意见通常从**幻灯片画布批注**、**Word 批注/修订留痕**或**口头/微信指令**三条渠道返回。严禁每次返修推倒重画或拆出孤立临时文件，统一在**单一主干 `.pptx`** 内按下列规程无损演进。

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
   - **翻转因果流向并重绑双端连接符**：平移目标框横坐标后，直接修改连接符 `from` 与 `to`（或删掉碎折线改补 `leftBrace` + 单箭头）：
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
3. **在主干 `.pptx` 原位插页同步词条与拓扑（禁拆临时小补丁包）**：
   不要把单页拆出去另建临时补丁 `.pptx`（极易在截稿合并时漏合修改）！直接在主干 `.pptx` 克隆新页并执行精确词条替换或分支增删：
   ```bash
   officecli add "$PPTX" / --from '/slide[1]'
   officecli set "$PPTX" '/slide[2]' --find "文化交融" --replace "文化交际"
   officecli set "$PPTX" '/slide[2]' --find "家庭政策支持体系" --replace "家庭支持政策体系"
   ```
4. **回更 `.emf` 与顺移图号**：若 `.docx` 中 `<w:del>` 删除了某张重复结构图，同步更新主干 PPT 图题框中的 `图X-Y` 编号、重导 `.emf` 替换 Word 旧图，并核查正文所有「见图X」引用编号无错位。

---

### 场景 3：响应口头 / 微信指令（「中间太挤 / 进 Word 字太小 / 砍掉某模块」）

面对口头或微信发来的简短直觉反馈，按下列**几何诊断动作 + 删改收口四联检**精准落地：

#### 1. 「框图中间太挤 / 复制进 Word 里字太小」——先缩连接符压 $W_{\text{union}}$，再核 $\text{pt}_{\text{eff}} \ge 8.5\text{pt}$

- **第一步查真因**：运行 `officecli get "$PPTX" '/slide[2]' --depth 1 --json`，计算所有元素的外接总宽 $W_{\text{union}} = \max(x + \text{width}) - \min(x)$。缩进 Word 字小的头号元凶往往不是 PPT 字号小，而是**水平连接符拉得过长**（或画布外遗留停靠框把 $W_{\text{union}}$ 撑大到了 `32cm+` 乃至 `80cm+`），导致缩放比 $W_{\text{doc}} / W_{\text{union}}$ 暴跌。
- **第二步四招腾空间**：
  1. **优先缩短全部水平连接符与列间距**：将右侧各列整体左移，把 $W_{\text{union}}$ 压缩 `20%–30%`（例如从 `30.2cm` 压至 `23.5cm`，入 `15.0cm` Word 版心的缩放比即从 `0.497` 跃升至 `0.638`，`18pt` 文字等效字号直接从 `8.9pt` 升至 `11.5pt`）；
  2. **过宽单列改双行折行**：把占宽过大的次要列（如单行 8 字横框）改为两行窄框，把省出的横向与纵向余量让给拥挤的核心中列；
  3. **局部双列子网格**：当某一母类分支单独膨胀到 `8–9` 个并列框（其余分支仅 `2–3` 框）时，将该分支排成紧凑局部双列子网格防纵向冲出画布底边；若后续奉命把该分支拆成独立专题图，纵向空间充裕后立即恢复标准等宽单列；
  4. **复算底线**：修改后再次核算 $\text{pt}_{\text{eff}} = \text{pt}_{\text{ppt}} \times (W_{\text{doc}} / W_{\text{union}}) \ge 8.5\text{pt}$。

#### 2. 「砍掉某模块 / 删掉某国案例 / 精简某分支」——必过「删改收口四联检」

每次从图上删减模块或改名后，在运行 `officecli validate` 前逐项执行以下四道清扫，杜绝「改出新硬伤」：

| 联检项 | 高发事故原型 | `officecli` 排查与清扫动作 |
|---|---|---|
| **① 父框统称数字联动** | 子分支删去 1 个国家或 1 个维度后，上游总括框仍写着「共选取9个国家」「四大机制」，出现「写九列八」数字失配 | 运行 `officecli query "$PPTX" 'shape:contains("个")'` 及检索「两/三/四/五/六/七/八/九」，将父框统称数字与现存子节点数严格对齐 |
| **② 失偶对偶词清理** | 按意见整组砍掉「支持主体（政府/企业/社会/社区）」后，原配对端仍残留孤立的「支持客体」标签，语义悬空 | 检查被删概念是否存在「主体/客体」「供给/需求」「内生/外生」配对签，对失偶标签执行 `officecli remove` 或改写为自足名词 |
| **③ 孤立标点与半成品占位符清零** | 修改带引号的模块名后，画布上遗留两个独立的左右引号小框（`“` / `”`），或角落残留草稿期未填完的 `功能（……）` | 运行 `officecli get "$PPTX" '/slide[2]' --depth 1` 逐行扫视短文本形状与 `officecli query "$PPTX" 'shape:contains("……")'`，删净孤立标点框与残余省略号 |
| **④ 画布外停靠区与误粘位图清场** | 改图时把旧模块拖到画布外 `x < 0cm` 或 `x > 33.87cm` 暂存忘删，或误粘极小杂点位图，导出 `.emf` 时外接宽被撑至百厘米级，Word 内字缩成 `2pt` 灰点 | 核查所有形状坐标均在目标包络内，移除全部画布外备份框；运行 `officecli view "$PPTX" stats` 确认 **`Pictures: 0`** |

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
3. 在 `/slide[2]`（及 `/slide[3]`）上将旧组合执行 `ungroup=true`（确保 `grpSp=0`），删除克隆过来的红字批注框，按稳定 `@id=` 精准调整形状框线、因果箭头流向与上下层横坐标对位，保持全部连接符双端真挂载且零文字。
4. 执行「删改收口四联检」（核查父框统称数字、失偶对偶词、孤立标点/占位符、画布外停靠框与 `Pictures: 0`），重算 Word 版心（按 `{14.8cm}` 计）缩印等效字号 `pt_eff >= 8.5pt`，通过 `officecli validate "{framework.pptx}"` 与 `officecli view "{framework.pptx}" screenshot --page 1-2 --grid 2 -o diff_check.png` 视觉自检后执行 `officecli close "{framework.pptx}"` 交付。
```

### 修订模板 B：响应 Word `.docx` 批注与 `<w:ins>` / `<w:del>` 修订同步改图

```text
切换到 yang-ppt-framework，配合 officecli 将审校稿《{proposal_revised.docx}》中的 Word 批注与修订留痕同步更新至主干框图 `{framework.pptx}`。

【最高优先级护栏】
原文结构忠实度优先于预设模板参数，原文未写的模块（如未提及的研究方法栏、四主体套话、政策口号）一律不加，禁止输出内部溯源编号。

请严格按以下步骤执行：
1. 对《{proposal_revised.docx}》运行 `officecli query "{proposal_revised.docx}" 'comment[done=false]'`、`officecli query "{proposal_revised.docx}" 'revision[revision.type=ins]'`、`officecli query "{proposal_revised.docx}" 'revision[revision.type=del]'` 及 `officecli view "{proposal_revised.docx}" outline`，定位所有涉及章节标题改名、核心术语统一、方法删减或配图增删的修订点。
2. 严禁新建孤立临时补丁 PPTX！直接在主干 `{framework.pptx}` 中克隆对应原图页生成新修订页，将图内各级维度词、机制词与图题编号同修订后的 Word 正文逐字对齐。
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
2. 优先缩短列间水平连接符并收窄内容外接总宽 `W_union`，将过宽次要列改为双行折行或 `1.0–1.45cm` 宽 `eaVert` 竖排窄框，用 `leftBrace` 大括号或 `dashDot` 点划虚框替代 3 支以上交叉连接符；按目标 Word 版心净宽 `{14.8cm}` 核算并确保修改后主框 `pt_eff = pt_ppt * (W_doc / W_union) >= 8.5pt`。
3. 针对被砍除或合并的模块，逐项执行「删改收口四联检」：① 联动修正上游父框统称数字；② 清理失去配对的失偶词；③ 清空残留孤立引号框与未填完省略号；④ 清空画布外侧全部停靠旧框并确认 `Pictures: 0`。
4. 运行 `officecli validate "{framework.pptx}"`、`officecli view "{framework.pptx}" issues` 与 `officecli view "{framework.pptx}" html -o revised_preview.html` 核验通过后执行 `officecli close "{framework.pptx}"`，汇报前后外接尺寸 `W_union`、连接符数量变化与等效字号提升结果。
```

---

## 五、2026 重大标书实战升级：`27.0cm` 双档字号、不缩字号压扁与 `12-05` 终稿门禁

> 基于 `2026-12` 重大申报书全流程实战与杨老师口头审定终稿沉淀，**正式取代旧版 `41.87×60.48cm` 超宽画布起草做法**，并全面配合工程同伴技能 `academic-ooxml-figure` 执行标准化交付。

### 1. 画布锁定 `27.00 cm` 与严守两级字号（告别缩放字盲）

在常见中文 A4 申报书表格（净宽 **`14.80 cm`**）中，直接锁定 PPT 画布宽 **`27.00 cm`**（固定缩放比 `0.5481`）：
- **整页路线图**：画布 **`27.00 × 32.40 cm`**，入表高 `17.26–17.48 cm`，加图题恰好独占 `1` 页 A4；
- **章内横图**：画布 **`27.00 × 16.20 cm`**，内容包络高控在 `7.1–12.6 cm`，入表高 **`3.9–6.9 cm`**（严守不超半页纸红线）；
- **字号与纯黑规制**：仅保留 **`18.7 pt`**（锚点/主标题，入 Word 等效 `10.25 pt`）和 **`16.4 pt`**（正文与节点，等效 `8.99 pt`）两档；高密时间轴特例允许 `16.0 / 14.0 pt + spc=-150`；全页锁定 `宋体 + Times New Roman`、纯黑 `#000000`、`noFill`（仅压线签填 `#FFFFFF`）；密排子容器标题可从 `18.7pt` 粗体降为 **`16.4pt` 粗体**防抢主重。

### 2. 「不缩字号、以宽换高」纵向压扁三步法

1. **横向拉满边界**：将最外侧框推至 `x ∈ [0.05, 26.90] cm`，尽量消除因框窄产生的 `3–4` 行折行；
2. **四向内边距归零**：在 `<a:bodyPr>` 显式设置 `lIns="0" tIns="0" rIns="0" bIns="0"`；
3. **施加负字距 `spc`**：在 `<a:rPr>` 设置 `spc="-20"` 至 `"-185"` 压缩行内字符间距、合并折行，实测可降高 **`32.8%–43.0%`**。

### 3. `12-05` 终稿微雕与自动化 Word 门禁

交稿前须全部核对四项细则，再运行 `academic-ooxml-figure` 的门禁脚本生成真实 `14.80 cm` Word 验收册：
- **隔字符**：并列短语紧贴 `·` 分隔（超宽通栏横幅除外）、`｜` 表定位、`×` 表耦合、`→` 表微传导；**同一框内并列词折行时，上一行尾必挂 `·`**；生命历程起止加 `- … +`；
- **专名与符号**：所有 `十五五` 必加中文双引号 **`“十五五”`** 并微加宽文本框 `0.45 cm`；复杂符号 `⇄` 拆成独立小框免撑乱宋体行距；删去多余短分隔线；
- **一键门禁校验**：

```bash
python3 scripts/pptx_word_gate.py deliverable.pptx --out-dir ./gate_out --render-word-proof
```

确认输出 `officecli validate` 零报错、`Pictures=0`、`custGeom=0`、无残留 `#FF0000` 批注框且 Word `@14.80 cm` 验收册版面清爽后，方可视为可交导师/排版定稿。
